use super::*;

/// Connections kept open between the items of one transfer.
#[derive(Default)]
pub(super) struct RemoteConnections(Vec<(NetworkResource, RemoteClient)>);

impl RemoteConnections {
    pub(super) fn take(&mut self, resource: &NetworkResource) -> io::Result<RemoteClient> {
        if let Some(index) = self.0.iter().position(|(saved, _)| saved == resource) {
            let (_, mut client) = self.0.swap_remove(index);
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
            self.0.push((resource.clone(), client));
        } else {
            client.disconnect();
        }
    }

    pub(super) fn close(&mut self) {
        for (_, mut client) in self.0.drain(..) {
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
