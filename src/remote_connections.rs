use super::*;

/// Connections kept open between the items of one transfer.
#[derive(Default)]
pub(super) struct RemoteConnections {
    open: Vec<(NetworkResource, RemoteClient)>,
    pub(super) listings: Listings,
}

/// Listings of the folders being joined, read once instead of once for each file inside.
#[derive(Default)]
pub(super) struct Listings {
    pub(super) source: Option<Listing>,
    pub(super) target: Option<Listing>,
}

pub(super) struct Listing {
    folder: PathBuf,
    entries: HashMap<std::ffi::OsString, RemoteFile>,
}

impl Listing {
    pub(super) fn new(folder: &Path, entries: &[RemoteFile]) -> Self {
        let entries = entries.iter().filter_map(|entry| Some((entry.path().file_name()?.to_owned(), entry.clone()))).collect();
        Self { folder: folder.to_path_buf(), entries }
    }

    fn covers(&self, path: &Path) -> bool {
        remote_parent_path(path).is_some_and(|parent| parent == self.folder)
    }

    pub(super) fn entries(&self) -> impl Iterator<Item = &RemoteFile> { self.entries.values() }
}

impl Listings {
    pub(super) fn source_entry(&self, path: &Path) -> Option<&RemoteFile> {
        self.source.as_ref().filter(|listing| listing.covers(path))?.entries.get(path.file_name()?)
    }

    /// The outer option is empty when the folder of this path was not listed.
    pub(super) fn target_entry(&self, path: &Path) -> Option<Option<&RemoteFile>> {
        self.target.as_ref().filter(|listing| listing.covers(path)).map(|listing| listing.entries.get(path.file_name()?))
    }

    /// After a write the saved entry is not known until the server is asked about it.
    pub(super) fn forget_target(&mut self, path: &Path) {
        if let (Some(listing), Some(name)) = (&mut self.target, path.file_name()) {
            listing.entries.remove(name);
        }
    }
}

impl RemoteConnections {
    pub(super) fn take(&mut self, resource: &NetworkResource) -> io::Result<RemoteClient> {
        if let Some(index) = self.open.iter().position(|(saved, _)| saved == resource) {
            let (_, mut client) = self.open.swap_remove(index);
            // The server may have closed an idle session, for example during a conflict
            // question, and SFTP would then report the destination as missing. One short
            // query settles it. WebDAV would list the root folder, and its HTTP client
            // reconnects on its own.
            if matches!(client, RemoteClient::WebDav(..)) || client.stat(Path::new("/")).is_ok() {
                return Ok(client);
            }
        }
        connect_remote_client(resource)
    }

    /// Keeps the connection only after a finished step. An interrupted one can leave
    /// an unread reply, which the next command would take for its own.
    pub(super) fn give_back(&mut self, resource: &NetworkResource, mut client: RemoteClient, finished: bool) {
        if finished {
            self.open.push((resource.clone(), client));
        } else {
            client.disconnect();
        }
    }

    pub(super) fn close(&mut self) {
        for (_, mut client) in self.open.drain(..) {
            // An idle FTP session may be dead, and QUIT would wait for its reply.
            if !matches!(client, RemoteClient::Ftp(_)) {
                client.disconnect();
            }
        }
    }
}

impl Drop for RemoteConnections {
    fn drop(&mut self) {
        self.close();
    }
}

/// A canceled or failed item closes its connection.
pub(super) fn item_finished(result: &io::Result<OperationResult>) -> bool {
    matches!(result, Ok(OperationResult::Done | OperationResult::Skipped))
}
