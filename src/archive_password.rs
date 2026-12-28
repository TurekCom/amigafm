use super::*;
use std::sync::PoisonError;

// Passwords of the archives that are open now. They exist only in memory and reach 7-Zip
// through its standard input, so they are not visible in the list of processes.
static PASSWORDS: Mutex<Vec<(PathBuf, String)>> = Mutex::new(Vec::new());

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(super) enum Problem {
    Needed,
    Wrong,
    // 7-Zip cannot tell a wrong password from damaged encrypted data.
    WrongOrDamaged,
}

impl std::fmt::Display for Problem {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(match self {
            Self::Needed => "Archiwum jest chronione hasłem",
            Self::Wrong => "Hasło do archiwum jest nieprawidłowe",
            Self::WrongOrDamaged => "Hasło jest nieprawidłowe albo archiwum jest uszkodzone",
        })
    }
}

impl std::error::Error for Problem {}

pub(super) fn problem(error: &io::Error) -> Option<Problem> {
    error.get_ref()?.downcast_ref::<Problem>().copied()
}

// An archive being written does not exist yet, so its folder has to identify it.
fn key(path: &Path) -> PathBuf {
    let resolved = fs::canonicalize(path).or_else(|error| match (path.parent(), path.file_name()) {
        (Some(folder), Some(name)) => fs::canonicalize(folder).map(|folder| folder.join(name)),
        _ => Err(error),
    });
    PathBuf::from(resolved.as_deref().unwrap_or(path).to_string_lossy().to_lowercase())
}

fn passwords() -> std::sync::MutexGuard<'static, Vec<(PathBuf, String)>> {
    PASSWORDS.lock().unwrap_or_else(PoisonError::into_inner)
}

fn find(key: &Path) -> Option<String> {
    passwords().iter().find(|(known, _)| known == key).map(|(_, password)| password.clone())
}

fn remember_key(key: PathBuf, password: String) {
    let mut passwords = passwords();
    passwords.retain(|(known, _)| *known != key);
    passwords.push((key, password));
}

pub(super) fn is_known(archive: &Path) -> bool {
    !passwords().is_empty() && find(&key(archive)).is_some()
}

pub(super) fn remember(archive: &Path, password: String) {
    remember_key(key(archive), password);
}

pub(super) fn forget(archive: &Path) {
    if !passwords().is_empty() {
        let key = key(archive);
        passwords().retain(|(known, _)| *known != key);
    }
}

/// A password kept only while 7-Zip writes or checks one file.
pub(super) struct Lent(PathBuf);

impl Drop for Lent {
    fn drop(&mut self) {
        passwords().retain(|(known, _)| *known != self.0);
    }
}

pub(super) fn lend(output: &Path, password: &str) -> Lent {
    let key = key(output);
    remember_key(key.clone(), password.to_owned());
    Lent(key)
}

/// A changed copy of a protected archive opens with the same password.
pub(super) fn share(archive: &Path, copy: &Path) -> Option<Lent> {
    if passwords().is_empty() {
        return None;
    }
    find(&key(archive)).map(|password| lend(copy, &password))
}

/// Forgets passwords given for archives that no panel shows.
pub(super) struct ForgetLater(pub(super) Vec<PathBuf>);

impl Drop for ForgetLater {
    fn drop(&mut self) {
        self.0.iter().for_each(|archive| forget(archive));
    }
}

/// The input for 7-Zip when the archive named in its command has a known password.
/// Opening and saving an archive can each ask for it.
pub(super) fn input_for(command: &Command) -> Option<String> {
    if passwords().is_empty() {
        return None;
    }
    let archive = command.get_args().skip_while(|argument| *argument != "--").nth(1)?;
    find(&key(Path::new(archive))).map(|password| format!("{password}\n{password}\n"))
}

/// Turns the English report of 7-Zip into a plain sentence where the cause is known.
pub(super) fn explain(stderr: &str, stdout: &str) -> Option<io::Error> {
    // Without a password 7-Zip reads the end of its input and stops this way.
    if stderr.lines().any(|line| line.trim() == "Break signaled") {
        return Some(io::Error::other(Problem::Needed));
    }
    if stderr.lines().any(|line| line.starts_with("ERROR: Wrong password")) {
        return Some(io::Error::other(Problem::Wrong));
    }
    if stderr.lines().any(|line| line.contains("Wrong password?")) {
        return Some(io::Error::other(Problem::WrongOrDamaged));
    }
    let named = |text: &str, prefix: &str| text.lines().find_map(|line| line.trim().strip_prefix(prefix))
        .map(|rest| display_name(Path::new(rest.split(" : ").next().unwrap_or(rest).trim())));
    if stderr.contains("Cannot open the file as") {
        let name = named(stderr, "ERROR: ")?;
        return Some(io::Error::other(format!(
            "Nie można otworzyć archiwum {name}. Plik jest uszkodzony albo nie jest archiwum"
        )));
    }
    let archive = ["Listing archive: ", "Extracting archive: ", "Testing archive: "].iter()
        .find_map(|prefix| named(stdout, prefix)).map_or("Archiwum".to_owned(), |name| format!("Archiwum {name}"));
    if let Some(name) = named(stderr, "ERROR: Data Error : ").or_else(|| named(stderr, "ERROR: CRC Failed : ")) {
        return Some(io::Error::other(format!("{archive} jest uszkodzone. Nie można odczytać pliku {name}")));
    }
    if stderr.contains("Unexpected end of archive")
        || (stderr.trim().is_empty() && stdout.lines().any(|line| line.trim().starts_with("Errors: ")))
    {
        return Some(io::Error::other(format!("{archive} jest uszkodzone lub niepełne")));
    }
    None
}

/// Tries the password on the encrypted file that takes the least work to read.
pub(super) fn check(archive: &Path, cancel: &AtomicBool) -> io::Result<()> {
    let items = parse_archive_list_with_cancel(archive, Some(cancel))?;
    // A file in a solid block needs everything before it in that block.
    let mut blocks = HashMap::<u32, u64>::new();
    let cheapest = items.iter().filter(|item| !item.is_dir).filter_map(|item| {
        let size = item.size.unwrap_or(u64::MAX);
        let cost = match item.solid_block {
            Some(block) => {
                let total = blocks.entry(block).or_default();
                *total = total.saturating_add(size);
                *total
            }
            None => size,
        };
        (item.encrypted && size > 0).then_some((cost, item))
    }).min_by_key(|(cost, _)| *cost);
    let Some((_, item)) = cheapest else { return Ok(()); };
    let mut command = seven_zip_command()?;
    command.args(["t", "-spd", "-ssc", "--"]).arg(archive).arg(archive_inner_to_7z_arg(&item.path));
    checked_7z_output(run_cancelable_7z(&mut command, cancel, None, |_| {})?).map(drop)
}

impl AppState {
    /// Asks for the password of an archive. False means that the user gave up.
    pub(super) unsafe fn ask_archive_password(&mut self, archive: &Path, problem: Problem) -> bool {
        let field = format!("Hasło do {}", display_name(archive));
        let reason = match problem {
            Problem::Needed => None,
            Problem::Wrong => Some("Hasło jest nieprawidłowe. Wpisz je jeszcze raz."),
            Problem::WrongOrDamaged => Some("Hasło jest nieprawidłowe albo archiwum jest uszkodzone. Wpisz hasło jeszcze raz."),
        };
        match show_password_dialog(self.hwnd, "Archiwum chronione hasłem", &field, Some(&self.nvda), reason) {
            Some(password) => {
                remember(archive, password);
                true
            }
            None => {
                forget(archive);
                false
            }
        }
    }

    /// Makes sure that encrypted files can be read before an operation starts.
    pub(super) unsafe fn unlock_archive(&mut self, archive: &Path, encrypted: bool) -> bool {
        if !encrypted || is_known(archive) {
            return true;
        }
        let mut problem = Problem::Needed;
        while self.ask_archive_password(archive, problem) {
            let path = archive.to_path_buf();
            let checked = run_read_only_worker(
                self.hwnd, "Sprawdzanie hasła", vec![display_name(archive)], &self.nvda, move |cancel| check(&path, cancel),
            );
            match checked {
                Ok(Some(Ok(()))) => return true,
                Ok(Some(Err(error))) if let Some(next) = self::problem(&error) => problem = next,
                Ok(None) => {
                    forget(archive);
                    return false;
                }
                Ok(Some(Err(error))) | Err(error) => {
                    forget(archive);
                    self.report_error(error);
                    return false;
                }
            }
        }
        self.notify("anulowano");
        false
    }

    /// The same for items of the archive shown in a panel; no items mean all of it.
    pub(super) unsafe fn unlock_panel_items(&mut self, panel: usize, items: &[PathBuf]) -> bool {
        let PanelLocation::Archive(archive) = &self.panels[panel].location else { return true; };
        let archive = archive.archive_path.clone();
        let encrypted = self.panels[panel].archive_listing.is_encrypted(&archive, items);
        self.unlock_archive(&archive, encrypted)
    }

    pub(super) fn shows_archive_file(&self, archive: &Path) -> bool {
        self.panels.iter().any(|panel| {
            matches!(&panel.location, PanelLocation::Archive(shown) if shown.archive_path == archive)
        })
    }

    /// Opens a protected archive after asking for its password, or returns to where the panel was.
    pub(super) unsafe fn unlock_loading_panel(&mut self, index: usize, problem: Problem) {
        let PanelLocation::Archive(archive) = &self.panels[index].location else { return; };
        let archive = archive.archive_path.clone();
        let generation = self.panels[index].load_generation;
        let accepted = self.ask_archive_password(&archive, problem);
        let panel = &mut self.panels[index];
        if panel.load_generation != generation {
            return;
        }
        if accepted {
            let (selected, name) = (panel.pending_select.take(), panel.pending_location_name.take());
            self.request_panel_entries(index, selected, false, name);
            return;
        }
        panel.loading = false;
        panel.pending_location_name = None;
        let elsewhere = |visit: &panel_navigation::Visit| !matches!(visit.location(),
            PanelLocation::Archive(shown) if shown.archive_path == archive);
        if let Some(previous) = panel.history.cancel_failed_step().or_else(|| panel.history.current()).filter(elsewhere) {
            self.return_to_visit(index, previous);
        } else {
            let folder = archive.parent().unwrap_or(Path::new(".")).to_path_buf();
            panel.last_filesystem_path = folder.clone();
            panel.location = PanelLocation::Filesystem(folder);
            self.start_panel_load(index, Some(archive));
        }
        self.notify_result("anulowano");
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reports_of_7_zip_become_plain_sentences() {
        let said = |stderr: &str, stdout: &str| explain(stderr, stdout).map(|error| (problem(&error), error.to_string()));
        assert_eq!(said("\r\n\r\nBreak signaled\r\n", "Enter password").unwrap().0, Some(Problem::Needed));
        assert_eq!(said("ERROR: Wrong password : a.txt", "").unwrap().0, Some(Problem::Wrong));
        // The same words appear when the password is right and the data is damaged.
        for unclear in ["ERROR: D:\\a\\x.7z : Cannot open encrypted archive. Wrong password?",
            "ERROR: Data Error in encrypted file. Wrong password? : a.txt", "ERROR: CRC Failed in encrypted file. Wrong password? : a.txt"]
        {
            assert_eq!(said(unclear, "").unwrap(),
                (Some(Problem::WrongOrDamaged), "Hasło jest nieprawidłowe albo archiwum jest uszkodzone".into()), "{unclear}");
        }
        let damaged = "ERROR: D:\\a\\Losowe.bin.7z : D:\\a\\Losowe.bin.7z\r\nOpen ERROR: Cannot open the file as [7z] archive\r\n\r\nERRORS:\r\nIs not archive\r\n";
        assert_eq!(said(damaged, "").unwrap(),
            (None, "Nie można otworzyć archiwum Losowe.bin.7z. Plik jest uszkodzony albo nie jest archiwum".into()));
        assert_eq!(said("ERROR: Data Error : s\\a.txt", "\r\nExtracting archive: D:\\a\\x.7z\r\n--\r\n").unwrap().1,
            "Archiwum x.7z jest uszkodzone. Nie można odczytać pliku a.txt");
        assert_eq!(said("", "\r\nListing archive: D:\\a\\x.zip\r\n\r\nPath = a.txt\r\n\r\nErrors: 1\r\n").unwrap().1,
            "Archiwum x.zip jest uszkodzone lub niepełne");
        assert!(said("ERROR: Unsupported Method : a.txt", "").is_none());
        assert!(said("ERROR: Data Error : Wrong password.txt", "").unwrap().0.is_none());
    }

    #[test]
    fn a_password_belongs_to_one_archive_and_does_not_outlive_its_loan() {
        let dir = tempfile::tempdir().unwrap();
        let (archive, copy) = (dir.path().join("A.7z"), dir.path().join("work.7z"));
        fs::write(&archive, b"").unwrap();
        let command = |path: &Path| {
            let mut command = Command::new("7z.exe");
            command.args(["l", "--"]).arg(path).creation_flags(CREATE_NO_WINDOW_FLAG);
            command
        };
        remember(&archive, "tajne".into());
        assert_eq!(input_for(&command(&dir.path().join("a.7Z"))).unwrap(), "tajne\ntajne\n");
        assert!(input_for(&command(&copy)).is_none());
        let shared = share(&archive, &copy).unwrap();
        // The copy did not exist when the password was shared.
        fs::write(&copy, b"").unwrap();
        assert!(input_for(&command(&fs::canonicalize(&copy).unwrap())).is_some());
        drop(shared);
        assert!(!is_known(&copy) && is_known(&archive));
        drop(ForgetLater(vec![archive.clone()]));
        assert!(!is_known(&archive) && share(&archive, &copy).is_none());
    }

    fn pack(root: &Path, name: &str, format: ArchiveFormat, password: &str) -> PathBuf {
        let (events, _) = mpsc::channel();
        let (_, conflicts) = mpsc::channel();
        let mut progress = ProgressReporter::new(events, null_mut(), Arc::new(AtomicBool::new(false)), "próba",
            ItemCounts::default(), conflicts);
        let options = ArchiveCreateOptions {
            format, name: String::new(), compression_level: 1, encrypted: true, encryption: "AES-256".into(),
            password: password.into(), volume_size: String::new(),
        };
        let archive = root.join(name);
        let sources = [root.join("Dane")];
        create_archive_with_7z_progress(&archive, &sources, &options, ItemCounts::default(), &mut progress).unwrap();
        archive
    }

    fn sources(root: &Path) {
        fs::create_dir(root.join("Dane")).unwrap();
        fs::write(root.join("Dane").join("duży.txt"), vec![b'd'; 100_000]).unwrap();
        fs::write(root.join("Dane").join("mały.txt"), b"tajne dane").unwrap();
        fs::write(root.join("nowy.txt"), b"nowe").unwrap();
    }

    #[test]
    #[ignore = "wymaga 7-Zip"]
    fn protected_archives_open_change_and_stay_protected() {
        let dir = tempfile::tempdir().unwrap();
        let root = dir.path();
        sources(root);
        let cancel = AtomicBool::new(false);
        // 7-Zip accepts only plain characters in ZIP passwords.
        for (name, format, password) in [("a.7z", Some(ArchiveFormat::SevenZip), " żółć \"a\\ "),
            ("a.zip", Some(ArchiveFormat::Zip), " x \"y\\ "), ("jawne nazwy.7z", None, "hasło")]
        {
            let archive = match format {
                Some(format) => pack(root, name, format, password),
                // Other programs leave the names visible.
                None => {
                    let output = seven_zip_command().unwrap().current_dir(root).args(["a", "-phasło", "--", name, "Dane"]).output().unwrap();
                    checked_7z_output(output).unwrap();
                    root.join(name)
                }
            };
            assert!(!is_known(&archive));
            let hidden_names = format == Some(ArchiveFormat::SevenZip);
            // Only ZIP keeps a check of the password itself.
            let wrong = Some(if format == Some(ArchiveFormat::Zip) { Problem::Wrong } else { Problem::WrongOrDamaged });
            let small = Path::new("Dane/mały.txt");
            let output = root.join("kopia.txt");
            let read = || read_7z_item_prefix(&archive, small, Some(10), 100, &cancel);
            assert_eq!(problem(&read().unwrap_err()), Some(Problem::Needed));
            assert_eq!(check(&archive, &cancel).map_err(|error| problem(&error)), Err(Some(Problem::Needed)));
            assert_eq!(parse_archive_list(&archive).is_err(), hidden_names);

            remember(&archive, "złe".into());
            assert_eq!(check(&archive, &cancel).map_err(|error| problem(&error)), Err(wrong));
            assert_eq!(problem(&extract_archive_copy(&archive, small, Some(10), &output, &cancel).unwrap_err()), wrong);
            assert!(!output.exists());

            remember(&archive, password.into());
            check(&archive, &cancel).unwrap();
            assert_eq!(read().unwrap(), b"tajne dane");
            extract_archive_copy(&archive, small, Some(10), &output, &cancel).unwrap();
            assert_eq!(fs::read(&output).unwrap(), b"tajne dane");
            fs::remove_file(&output).unwrap();

            // Changes keep both the names and the new files protected.
            let location = ArchiveLocation { archive_path: archive.clone(), inside_path: "Dane".into() };
            archive_edit::create_archive_folder(&location, "Pusty", &cancel).unwrap();
            archive_incoming::add_without_history(&ArchiveLocation::root(archive.clone()), &[root.join("nowy.txt")], root, &cancel)
                .unwrap();
            archive_edit::rename_archive_member(&location, small, "inny.txt", &cancel).unwrap();
            archive_edit::delete_archive_members(&location, &["Dane/duży.txt".into()], &cancel).unwrap();
            let items = parse_archive_list(&archive).unwrap();
            let files: Vec<_> = items.iter().filter(|item| !item.is_dir).collect();
            assert_eq!(files.len(), 2);
            assert!(files.iter().all(|item| item.encrypted), "{name}");
            assert_eq!(read_7z_item_prefix(&archive, Path::new("Dane/inny.txt"), Some(10), 100, &cancel).unwrap(), b"tajne dane");
            assert_eq!(read_7z_item_prefix(&archive, Path::new("nowy.txt"), Some(4), 100, &cancel).unwrap(), b"nowe");
            forget(&archive);
            assert_eq!(parse_archive_list(&archive).is_err(), hidden_names, "{name}");
        }
        let mut other = seven_zip_command().unwrap();
        other.args(["l", "--"]).arg(root.join("a.7z"));
        assert!(input_for(&other).is_none());
    }
}
