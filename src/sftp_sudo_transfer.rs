use super::*;

const SOURCE_TREE_END: &[u8] = b"AMIGAFM_TREE_END\0";

#[derive(PartialEq, Eq)]
pub(super) struct SourceTree(HashMap<Vec<u8>, SourceEntry>);

#[derive(PartialEq, Eq)]
struct SourceEntry {
    metadata: Vec<u8>,
    link_target: Vec<u8>,
}

impl SourceTree {
    fn read_hex(output: &str) -> io::Result<Self> {
        let invalid = || io::Error::other("Serwer nie potwierdził pełnego stanu źródła");
        let bytes = decode_complete_listing(output, SOURCE_TREE_END).ok_or_else(invalid)?;
        let payload = bytes
            .strip_suffix(b"\0")
            .ok_or_else(invalid)?;
        let mut fields = payload.split(|&byte| byte == 0);
        let mut entries = HashMap::new();
        while let Some(path) = fields.next() {
            let metadata = fields
                .next()
                .filter(|field| !field.is_empty())
                .ok_or_else(invalid)?;
            let link_target = fields.next().ok_or_else(invalid)?;
            let entry = SourceEntry {
                metadata: metadata.to_vec(),
                link_target: link_target.to_vec(),
            };
            if entries.insert(path.to_vec(), entry).is_some() {
                return Err(invalid());
            }
        }
        if !entries.contains_key(b"".as_slice()) {
            return Err(invalid());
        }
        Ok(Self(entries))
    }

    fn check_cross_location_links(&self, source: &Path) -> io::Result<()> {
        if let Some((path, _)) = self.0.iter()
            .filter(|(_, entry)| entry.metadata.ends_with(b":l"))
            .min_by_key(|(path, _)| *path)
        {
            let link = if path.is_empty() {
                source.to_path_buf()
            } else {
                remote_child_path(source, &String::from_utf8_lossy(path))
            };
            return Err(transfer_io::remote_move_link(&link));
        }
        Ok(())
    }
}

pub(super) fn decode_complete_listing(output: &str, end: &[u8]) -> Option<Vec<u8>> {
    let mut bytes = Vec::new();
    for token in output.split_ascii_whitespace() {
        let [high, low] = token.as_bytes() else {
            return None;
        };
        let high = decode_hex_nibble(*high).ok()?;
        let low = decode_hex_nibble(*low).ok()?;
        bytes.push((high << 4) | low);
    }
    if !bytes.ends_with(end) {
        return None;
    }
    bytes.truncate(bytes.len() - end.len());
    Some(bytes)
}

pub(super) fn capture_source_tree(
    remote: &RemoteLocation,
    source: &Path,
    cancel: &Arc<AtomicBool>,
) -> io::Result<SourceTree> {
    let tree = SudoTransfer::new(&remote.resource, cancel).source_tree(source)?;
    tree.check_cross_location_links(source)?;
    Ok(tree)
}

pub(super) fn remove_copied_source(
    remote: &RemoteLocation,
    source: &Path,
    destination: &Path,
    expected: &SourceTree,
    progress: &mut ProgressReporter,
) -> io::Result<()> {
    SudoTransfer::new(&remote.resource, &progress.cancel_flag).finish_copy(source, destination, expected, progress)
}

pub(super) fn copy_local_to_remote(
    remote: &RemoteLocation,
    source: &Path,
    destination: &Path,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let mut transfer = SudoTransfer::new(&remote.resource, &progress.cancel_flag);
    let previous = transfer.identity(destination)?;
    let approved = match confirm_destination(destination, previous, progress)? {
        DestinationChoice::Write(approved) => approved,
        DestinationChoice::Finish(result) => return Ok(result),
    };
    let workspace = transfer.workspace(destination, progress)?;
    let incoming = remote_child_path(&workspace, "payload");
    let backup = remote_child_path(&workspace, "previous");
    let result = progress.publish_copy(|progress| match transfer.copy_payload(source, &incoming, destination, progress) {
        Ok(OperationResult::Done) if progress.is_canceled() => Ok(OperationResult::Canceled),
        Ok(OperationResult::Done) => {
            progress.update("Zapisywanie pozycji w miejscu docelowym.", None, Some(destination));
            transfer
                .publish(&incoming, destination, &backup, approved.as_deref())
                .map(|()| OperationResult::Done)
        }
        result => result,
    });
    transfer.clean_workspace(&workspace, &backup, progress);
    result
}

pub(super) fn move_on_server(
    remote: &RemoteLocation,
    source: &Path,
    destination: &Path,
    summary: ItemCounts,
    progress: &mut ProgressReporter,
) -> io::Result<OperationResult> {
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    let mut transfer = SudoTransfer::new(&remote.resource, &progress.cancel_flag);
    let original = transfer.identity(source)?.ok_or_else(|| {
        io::Error::new(
            io::ErrorKind::NotFound,
            "Pozycja źródłowa zniknęła z serwera",
        )
    })?;
    let previous = transfer.identity(destination)?;
    if previous.as_deref() == Some(original.as_str()) {
        return Ok(OperationResult::Skipped);
    }
    let approved = match confirm_destination(destination, previous, progress)? {
        DestinationChoice::Write(approved) => approved,
        DestinationChoice::Finish(result) => return Ok(result),
    };
    progress.update("Przenoszenie elementu.", Some(source), Some(destination));
    let same_mount = transfer.parent_mount(source)? == transfer.parent_mount(destination)?;
    if progress.is_canceled() {
        return Ok(OperationResult::Canceled);
    }
    transfer.check_source(source, &original)?;
    let result = if same_mount && approved.is_none() {
        transfer.rename_new(source, destination)?;
        OperationResult::Done
    } else {
        let workspace = transfer.workspace(destination, progress)?;
        let backup = remote_child_path(&workspace, "previous");
        let result = if progress.is_canceled() {
            Ok(OperationResult::Canceled)
        } else if same_mount {
            transfer
                .publish(source, destination, &backup, approved.as_deref())
                .map(|()| OperationResult::Done)
        } else {
            let payload = remote_child_path(&workspace, "payload");
            transfer.move_across_mounts(
                source,
                destination,
                &payload,
                &backup,
                approved.as_deref(),
                progress,
            )
        };
        transfer.clean_workspace(&workspace, &backup, progress);
        result?
    };
    if result == OperationResult::Done {
        progress.add_counts(
            summary,
            "Element przeniesiony.",
            Some(source),
            Some(destination),
        );
    }
    Ok(result)
}

pub(super) fn rename(remote: &RemoteLocation, source: &Path, destination: &Path) -> io::Result<()> {
    if source == destination {
        return Ok(());
    }
    // Its window waits for the result, so it keeps the short limit.
    let mut transfer = SudoTransfer::new(&remote.resource, &Arc::default());
    transfer.long_commands = false;
    transfer.rename_new(source, destination)
}

enum DestinationChoice {
    Write(Option<String>),
    Finish(OperationResult),
}

fn confirm_destination(
    destination: &Path,
    previous: Option<String>,
    progress: &mut ProgressReporter,
) -> io::Result<DestinationChoice> {
    let Some(existing) = &previous else {
        return Ok(DestinationChoice::Write(None));
    };
    let (is_folder, version) = existing_version(existing);
    let source = progress.local_transfer_source.as_deref()
        .and_then(|path| transfer_io::cloud_move::local_version("Źródło", path));
    let details = source.into_iter().chain([version]).collect();
    match progress.ask_server_conflict(destination, is_folder, details)? {
        ConflictChoice::Replace if !is_folder => Ok(DestinationChoice::Write(previous)),
        ConflictChoice::Skip => Ok(DestinationChoice::Finish(OperationResult::Skipped)),
        ConflictChoice::Cancel => Ok(DestinationChoice::Finish(OperationResult::Canceled)),
        ConflictChoice::Replace | ConflictChoice::Merge | ConflictChoice::KeepBoth => {
            Err(transfer_merge::unexpected_conflict_choice())
        }
    }
}

/// Reads the type, size and date from the identity printed by `stat`.
fn existing_version(identity: &str) -> (bool, String) {
    let mut fields = identity.splitn(5, ':').skip(2);
    let mode = fields.next().and_then(|mode| u32::from_str_radix(mode, 16).ok()).unwrap_or(0);
    let size = fields.next().and_then(|size| size.parse().ok()).unwrap_or(0);
    let date = fields.next().and_then(|date| date.get(..16)).map(str::to_owned);
    let is_folder = mode & 0xF000 == 0x4000;
    (is_folder, transfer_io::cloud_move::version("Na serwerze", is_folder, size, date))
}

#[test]
fn an_existing_version_is_read_from_the_stat_identity() {
    let (is_folder, version) = existing_version("2049:77:81a4:1536:2026-12-28 10:15:00.000000000 +0100");
    assert!(!is_folder);
    assert!(version.starts_with("Na serwerze, ") && version.contains("2026-12-28 10:15"), "{version}");
    assert!(existing_version("2049:78:41ed:4096:2026-12-28 10:15:00.000000000 +0100").0);
}

struct SudoTransfer<'a> {
    resource: &'a NetworkResource,
    client: Option<RemoteClient>,
    long_commands: bool,
    cancel: Arc<AtomicBool>,
    // Commands that the server may still be running after cancellation.
    running: Vec<RunningCommand>,
    // After cancellation the server did not answer a quick command either.
    stuck: bool,
}

impl Drop for SudoTransfer<'_> {
    fn drop(&mut self) {
        self.disconnect();
    }
}

impl<'a> SudoTransfer<'a> {
    fn new(resource: &'a NetworkResource, cancel: &Arc<AtomicBool>) -> Self {
        Self {
            resource,
            client: None,
            long_commands: true,
            cancel: cancel.clone(),
            running: Vec::new(),
            stuck: false,
        }
    }

    fn client(&mut self) -> io::Result<&mut RemoteClient> {
        if self.client.is_none() {
            self.client = Some(connect_remote_client(self.resource)?);
        }
        Ok(self.client.as_mut().expect("connected SFTP client"))
    }

    fn disconnect(&mut self) {
        if let Some(mut client) = self.client.take() {
            client.disconnect();
        }
    }

    /// Runs a quick command. It may leave the server in need of a next step, so after
    /// cancellation it still gets a moment to give its answer.
    fn exec(&mut self, command: String) -> io::Result<(u32, String)> {
        self.exec_with_grace(command, SSH_CANCEL_GRACE)
    }

    fn exec_with_grace(&mut self, command: String, grace: Duration) -> io::Result<(u32, String)> {
        if self.stuck {
            return Err(io::ErrorKind::Interrupted.into());
        }
        // A lost connection is opened again by the next command. An ambiguous change is not retried.
        match exec_until_canceled(self.client.take(), self.resource, command, &self.cancel, grace) {
            Ok((client, result)) => {
                self.client = client;
                result
            }
            Err(running) => {
                self.running.push(running);
                self.stuck = !grace.is_zero();
                Err(io::ErrorKind::Interrupted.into())
            }
        }
    }

    fn sudo(&mut self, command: &str) -> io::Result<String> {
        exec_sftp_sudo_command_with(self.resource, command, |command| {
            self.exec(if self.long_commands { with_pulse(command) } else { command.to_owned() })
        })
    }

    /// Runs a command whose time depends on the amount of data. Canceling ends the wait at once.
    fn long_sudo(&mut self, command: &str) -> io::Result<String> {
        exec_sftp_sudo_command_with(self.resource, command, |command| {
            ensure_not_canceled(&self.cancel)?;
            self.exec_with_grace(with_pulse(command), Duration::ZERO)
        })
    }

    fn workspace(
        &mut self,
        destination: &Path,
        progress: &mut ProgressReporter,
    ) -> io::Result<PathBuf> {
        let workspace = transfer_io::remote_staging_path(destination)?;
        let parent = remote_parent_path(destination)
            .ok_or_else(|| io::Error::other("Brak folderu docelowego"))?;
        if let Err(error) = self.sudo(&format!(
            "mkdir -p -- {} && mkdir -m 700 -- {}",
            quoted(&parent),
            quoted(&workspace)
        )) {
            if !self.identity(&workspace).is_ok_and(|value| value.is_none()) {
                progress.record_remote_staging_path(&workspace);
            }
            return Err(error);
        }
        Ok(workspace)
    }

    fn clean_workspace(
        &mut self,
        workspace: &Path,
        backup: &Path,
        progress: &mut ProgressReporter,
    ) {
        if self.running.is_empty() && self.remove_workspace(workspace, backup) {
            return;
        }
        progress.record_remote_staging_path(workspace);
        if self.running.is_empty() {
            return;
        }
        let running = std::mem::take(&mut self.running);
        let (resource, workspace, backup) = (self.resource.clone(), workspace.to_owned(), backup.to_owned());
        let _ = thread::Builder::new().spawn(move || {
            // After a lost connection it is not known whether the command has ended.
            if running.into_iter().all(|command| command.recv().is_ok_and(|(_, result)| result.is_ok())) {
                SudoTransfer::new(&resource, &Arc::default()).remove_workspace(&workspace, &backup);
            }
        });
    }

    fn remove_workspace(&mut self, workspace: &Path, backup: &Path) -> bool {
        self.identity(backup).is_ok_and(|value| value.is_none()) && self.remove_privileged(workspace).is_ok()
    }

    fn parent_mount(&mut self, path: &Path) -> io::Result<String> {
        let parent =
            remote_parent_path(path).ok_or_else(|| io::Error::other("Brak folderu nadrzędnego"))?;
        let output = self.sudo(&format!(
            "stat -L --printf 'AMIGAFM:%d:%m\\0' -- {}",
            quoted(&parent)
        ))?;
        output
            .split_once("AMIGAFM:")
            .and_then(|(_, value)| value.split_once('\0'))
            .map(|(value, _)| value.to_owned())
            .ok_or_else(|| io::Error::other("Serwer nie potwierdził systemu plików folderu"))
    }

    fn check_source(&mut self, source: &Path, expected: &str) -> io::Result<()> {
        if self.identity(source)?.as_deref() != Some(expected) {
            return Err(io::Error::other(
                "Pozycja źródłowa zmieniła się na serwerze",
            ));
        }
        Ok(())
    }

    fn source_tree(&mut self, path: &Path) -> io::Result<SourceTree> {
        if !remote_shell_path(path).starts_with('/') {
            return Err(io::Error::other("Wymagana jest pełna ścieżka źródła na serwerze"));
        }
        // The SSH client decodes each packet separately. ASCII keeps path bytes intact.
        // The trailing marker distinguishes a complete listing from a failed find command.
        let command = format!(
            "{{ LC_ALL=C find -P {} -printf '%P\\0%D:%i:%m:%s:%T@:%y\\0%l\\0' && printf 'AMIGAFM_TREE_END\\0'; }} | od -An -v -tx1",
            quoted(path),
        );
        SourceTree::read_hex(&self.long_sudo(&command)?)
    }

    fn check_source_tree(&mut self, source: &Path, expected: &SourceTree) -> io::Result<()> {
        if &self.source_tree(source)? != expected {
            return Err(io::Error::other("Zawartość źródła zmieniła się na serwerze"));
        }
        Ok(())
    }

    fn move_across_mounts(
        &mut self,
        source: &Path,
        destination: &Path,
        payload: &Path,
        backup: &Path,
        approved: Option<&str>,
        progress: &mut ProgressReporter,
    ) -> io::Result<OperationResult> {
        progress.update(
            "Serwer przygotowuje kopię do przeniesienia.",
            Some(source),
            Some(destination),
        );
        let original = self.source_tree(source)?;
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        self.long_sudo(&format!(
            "cp -a -T -- {} {}",
            quoted(source),
            quoted(payload)
        ))?;
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        self.check_source_tree(source, &original)?;
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        self.publish(payload, destination, backup, approved)?;
        self.finish_copy(source, destination, &original, progress)?;
        Ok(OperationResult::Done)
    }

    fn finish_copy(
        &mut self,
        source: &Path,
        destination: &Path,
        expected: &SourceTree,
        progress: &mut ProgressReporter,
    ) -> io::Result<()> {
        self.remove_moved_source(source, expected, progress)
            .map_err(|error| {
                progress.partial_move_destination = Some(destination.to_path_buf());
                let message = "Zapisano kopię docelową. Nie potwierdzono usunięcia źródła.";
                if is_sftp_retry_error(&error) {
                    io::Error::other(message)
                } else {
                    io::Error::other(format!("{message} {error}"))
                }
            })
    }

    fn remove_moved_source(
        &mut self,
        source: &Path,
        original: &SourceTree,
        progress: &mut ProgressReporter,
    ) -> io::Result<()> {
        self.check_source_tree(source, original)?;
        if progress.is_canceled() {
            return Err(io::Error::other("Anulowano usuwanie źródła"));
        }
        let workspace = self.workspace(source, progress)?;
        let moved = remote_child_path(&workspace, "source");
        let result = (|| {
            self.rename_new(source, &moved)?;
            let verified = self.check_source_tree(&moved, original).and_then(|()| {
                if progress.is_canceled() {
                    Err(io::Error::other("Anulowano usuwanie źródła"))
                } else {
                    Ok(())
                }
            });
            if let Err(error) = verified {
                self.rename_new(&moved, source)?;
                return Err(error);
            }
            // The source is already hidden, so a canceled removal still has time to refuse sudo and try su.
            exec_sftp_sudo_command_with(
                self.resource,
                &format!("rm -rf --one-file-system -- {}", quoted(&moved)),
                |command| self.exec_with_grace(with_pulse(command), SSH_CLEANUP_GRACE),
            )?;
            Ok(())
        })();
        self.clean_workspace(&workspace, &moved, progress);
        result
    }

    fn copy_payload(
        &mut self,
        source: &Path,
        target: &Path,
        destination: &Path,
        progress: &mut ProgressReporter,
    ) -> io::Result<OperationResult> {
        if progress.is_canceled() {
            return Ok(OperationResult::Canceled);
        }
        let metadata = fs::symlink_metadata(source)?;
        if metadata.is_file() || metadata.file_type().is_symlink() {
            progress.update("Kopiowanie pliku.", Some(source), Some(destination));
            let input = fs::File::open(source)?;
            let metadata = input.metadata()?;
            let size = metadata.len();
            let upload = self.prepare_upload()?;
            let result = self.upload_to_stage(&upload, target, input, &metadata, progress);
            if !self
                .exec(format!("rm -f -- {}", quoted(&upload)))
                .is_ok_and(|(status, _)| status == 0)
            {
                progress.record_remote_staging_path(&upload);
            }
            match result {
                Ok(()) => {
                    progress.add_counts(
                        ItemCounts {
                            bytes: size,
                            files: 1,
                            directories: 0,
                        },
                        "Plik przygotowany do zapisu.",
                        Some(source),
                        Some(destination),
                    );
                    return Ok(OperationResult::Done);
                }
                Err(error) if progress.is_canceled() || is_canceled_io_error(&error) => {
                    return Ok(OperationResult::Canceled);
                }
                Err(error) => return Err(error),
            }
        }

        if metadata.is_dir() {
            progress.update("Przygotowanie katalogu.", Some(source), Some(destination));
            self.sudo(&format!("mkdir -- {}", quoted(target)))?;
            progress.add_counts(
                ItemCounts {
                    directories: 1,
                    ..ItemCounts::default()
                },
                "Przygotowano katalog roboczy.",
                Some(source),
                Some(destination),
            );
            for child in fs::read_dir(source)? {
                let child = child?;
                let name = child.file_name();
                let name = name.to_string_lossy();
                let outcome = self.copy_payload(
                    &child.path(),
                    &remote_child_path(target, &name),
                    &remote_child_path(destination, &name),
                    progress,
                ).inspect_err(|_| progress.note_failure(&child.path()))?;
                if outcome != OperationResult::Done {
                    return Ok(outcome);
                }
            }
            return Ok(OperationResult::Done);
        }

        Err(io::Error::new(
            io::ErrorKind::Unsupported,
            "Typ elementu nie obsługuje kopiowania",
        ))
    }

    fn prepare_upload(&mut self) -> io::Result<PathBuf> {
        let (status, output) = self.exec("mktemp".to_owned())?;
        let path = output.trim();
        if status != 0 || !path.starts_with('/') || path.contains(['\n', '\r', '\0']) {
            return Err(io::Error::other(
                "Nie udało się przygotować pliku roboczego na serwerze",
            ));
        }
        Ok(PathBuf::from(path))
    }

    fn upload_to_stage(
        &mut self,
        upload: &Path,
        target: &Path,
        input: fs::File,
        metadata: &fs::Metadata,
        progress: &ProgressReporter,
    ) -> io::Result<()> {
        let bytes = self.client()?.create_file(
            upload,
            &remote_metadata_from_local(metadata),
            Box::new(progress.meter(input)),
        );
        if bytes.is_err() {
            self.disconnect();
        }
        if bytes? != metadata.len() {
            return Err(io::Error::other(
                "Rozmiar przesłanego pliku różni się od rozmiaru źródła",
            ));
        }
        if progress.is_canceled() {
            return Err(io::Error::new(
                io::ErrorKind::Interrupted,
                "anulowano transfer",
            ));
        }
        self.long_sudo(&format!(
            "cp -P -T -- {} {}",
            quoted(upload),
            quoted(target)
        ))?;
        let target = quoted(target);
        let size = self.sudo(&format!(
            "if [ -f {target} ] && [ ! -L {target} ]; then stat -c 'AMIGAFM:%s' -- {target}; fi",
        ))?;
        if marker(&size).and_then(|value| value.parse::<u64>().ok()) != Some(metadata.len()) {
            return Err(io::Error::other(
                "Serwer nie potwierdził rozmiaru przygotowanego pliku",
            ));
        }
        Ok(())
    }

    fn publish(
        &mut self,
        incoming: &Path,
        destination: &Path,
        backup: &Path,
        approved: Option<&str>,
    ) -> io::Result<()> {
        let Some(approved) = approved else {
            return self.rename_new(incoming, destination);
        };
        let changed =
            || io::Error::other("Pozycja na serwerze zmieniła się od czasu potwierdzenia");
        if self.identity(destination)?.as_deref() != Some(approved) {
            return Err(changed());
        }
        self.rename_new(destination, backup)?;
        let result = self.identity(backup).and_then(|state| {
            if state.as_deref() == Some(approved) {
                self.rename_new(incoming, destination)
            } else {
                Err(changed())
            }
        });
        if let Err(error) = result {
            if let Err(rollback) = self.rename_new(backup, destination) {
                return Err(io::Error::other(format!(
                    "Nie potwierdzono zapisu nowej wersji. {error}. Sprawdź kopię poprzedniej pozycji pod {}. {rollback}",
                    remote_shell_path(backup),
                )));
            }
            return Err(error);
        }
        let _ = self.remove_privileged(backup);
        Ok(())
    }

    fn identity(&mut self, path: &Path) -> io::Result<Option<String>> {
        let path = quoted(path);
        let output = self.sudo(
            &format!(
                "if [ -e {path} ] || [ -L {path} ]; then stat -c 'AMIGAFM:%d:%i:%f:%s:%y' -- {path}; else printf 'AMIGAFM:missing\\n'; fi",
            ),
        )?;
        match marker(&output) {
            Some("missing") => Ok(None),
            Some(token) if !token.is_empty() => Ok(Some(token.to_owned())),
            _ => Err(io::Error::other("Serwer nie potwierdził stanu pozycji")),
        }
    }

    fn rename_new(&mut self, source: &Path, destination: &Path) -> io::Result<()> {
        let outcome = self.sudo(&format!(
            "mv -n -T -- {} {}",
            quoted(source),
            quoted(destination)
        ));
        let source_remains = self.identity(source);
        let destination_exists = self.identity(destination);
        if source_remains.as_ref().is_ok_and(Option::is_some)
            && destination_exists.as_ref().is_ok_and(Option::is_some)
        {
            return Err(io::Error::new(
                io::ErrorKind::AlreadyExists,
                "Serwer zachował istniejącą pozycję docelową",
            ));
        }
        if [outcome.as_ref().err(), source_remains.as_ref().err(), destination_exists.as_ref().err()]
            .into_iter().flatten().any(is_canceled_io_error)
        {
            // Not a plain cancellation: the item may already be under the other name.
            return Err(io::Error::other(format!(
                "Serwer nie potwierdził, czy przeniósł {} do {}",
                remote_shell_path(source), remote_shell_path(destination),
            )));
        }
        outcome?;
        if source_remains?.is_some() || destination_exists?.is_none() {
            return Err(io::Error::other("Serwer nie potwierdził zmiany nazwy"));
        }
        Ok(())
    }

    fn remove_privileged(&mut self, path: &Path) -> io::Result<()> {
        exec_sftp_sudo_command_with(self.resource, &format!("rm -rf -- {}", quoted(path)), |command| {
            self.exec_with_grace(with_pulse(command), SSH_CLEANUP_GRACE)
        })
        .map(|_| ())
    }
}

fn marker(output: &str) -> Option<&str> {
    output
        .lines()
        .find_map(|line| line.strip_prefix("AMIGAFM:"))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn encoded(bytes: &[u8]) -> String {
        bytes.iter().map(|byte| format!("{byte:02x} ")).collect()
    }

    #[test]
    fn source_tree_compares_raw_names_and_rejects_an_incomplete_listing() {
        let root = b"\0root-metadata\0\0";
        let child = b"child\n\xff\0child-metadata\0\0";
        let listing = [root.as_slice(), child.as_slice(), SOURCE_TREE_END].concat();
        let reverse = [child.as_slice(), root.as_slice(), SOURCE_TREE_END].concat();
        let original = SourceTree::read_hex(&encoded(&listing)).unwrap();
        assert!(original == SourceTree::read_hex(&encoded(&reverse)).unwrap());
        assert!(original.0.contains_key(b"child\n\xff".as_slice()));
        assert!(SourceTree::read_hex(&encoded(root)).is_err());
        let duplicate = [root.as_slice(), root.as_slice(), SOURCE_TREE_END].concat();
        assert!(SourceTree::read_hex(&encoded(&duplicate)).is_err());
    }

    #[test]
    fn cross_location_move_refuses_links_in_a_privileged_source_tree() {
        let root = b"\0device:folder:d\0\0";
        let file = b"pod/plik.txt\0device:file:f\0\0";
        let link = b"pod/odsylacz\0device:symlink:l\0/inny-folder\0";
        let source = Path::new("/Wybrany folder");
        let regular = [root.as_slice(), file.as_slice(), SOURCE_TREE_END].concat();
        SourceTree::read_hex(&encoded(&regular)).unwrap().check_cross_location_links(source).unwrap();
        let linked = [root.as_slice(), file.as_slice(), link.as_slice(), SOURCE_TREE_END].concat();
        let error = SourceTree::read_hex(&encoded(&linked)).unwrap()
            .check_cross_location_links(source).unwrap_err();
        assert_eq!(error.kind(), io::ErrorKind::Unsupported);
        assert!(error.to_string().contains("„odsylacz”"));
    }
}

fn quoted(path: &Path) -> String {
    shell_quote_posix(&remote_shell_path(path))
}
