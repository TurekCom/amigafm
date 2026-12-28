//! Looks up one FTP name without downloading the listing of its folder.
//! Many servers leave names starting with a dot out of the listing.
use super::*;
use suppaftp::FtpError;

enum Lookup {
    Missing,
    File(u64),
    Folder,
    /// The server does not answer such questions.
    Unknown,
}

fn is_hidden(path: &Path) -> bool {
    path.file_name().is_some_and(|name| name.to_string_lossy().starts_with('.'))
}

fn look_up(client: &mut FtpFs, path: &Path) -> io::Result<Lookup> {
    let connection = client.stream()
        .ok_or_else(|| io::Error::new(io::ErrorKind::NotConnected, "Brak połączenia FTP."))?;
    let name = remote_shell_path(path);
    let supported = match connection.size(&name) {
        Ok(size) => return Ok(Lookup::File(size as u64)),
        Err(FtpError::UnexpectedResponse(reply)) => reply.status.code() == 550,
        Err(FtpError::BadResponse) => false,
        Err(error) => return Err(ftp_transfer_error(error)),
    };
    // SIZE refuses a folder and a missing name in the same way.
    let current = connection.pwd().map_err(ftp_transfer_error)?;
    match connection.cwd(&name) {
        Ok(()) => {}
        Err(FtpError::UnexpectedResponse(reply)) if reply.status.code() >= 400 => {
            return Ok(if supported { Lookup::Missing } else { Lookup::Unknown });
        }
        Err(FtpError::UnexpectedResponse(_)) => {}
        Err(error) => return Err(ftp_transfer_error(error)),
    }
    connection.cwd(&current).map_err(ftp_transfer_error)?;
    Ok(Lookup::Folder)
}

/// Finds a name that the listing may leave out. The date stays unknown.
pub(super) fn hidden_entry(client: &mut FtpFs, path: &Path) -> io::Result<Option<RemoteFile>> {
    if !is_hidden(path) {
        return Ok(None);
    }
    let metadata = match look_up(client, path)? {
        Lookup::Missing => return Ok(None),
        Lookup::File(size) => RemoteMetadata::default().file_type(RemoteFileType::File).size(size),
        Lookup::Folder => RemoteMetadata::default().file_type(RemoteFileType::Directory),
        Lookup::Unknown => return Err(io::Error::other(format!(
            "Serwer ukrywa nazwy zaczynające się od kropki i nie pozwala sprawdzić, czy „{}” już istnieje. Pozycji nie zapisano.",
            display_name(path),
        ))),
    };
    Ok(Some(RemoteFile { path: path.to_path_buf(), metadata }))
}

/// Checks a name that was free in an earlier listing.
pub(super) fn is_taken(client: &mut RemoteClient, path: &Path) -> io::Result<bool> {
    let RemoteClient::Ftp(ftp) = client else { return client.exists(path); };
    match look_up(ftp, path)? {
        Lookup::Missing => Ok(false),
        Lookup::File(_) | Lookup::Folder => Ok(true),
        Lookup::Unknown => client.exists(path),
    }
}

/// Reads the size and date of an ordinary file. None means that the server needs a listing.
pub(super) fn file_version(client: &mut RemoteClient, path: &Path) -> io::Result<Option<RemoteMetadata>> {
    match client {
        RemoteClient::Sftp(_) => client.stat(path).map(|file| file.is_file().then(|| file.metadata().clone())),
        RemoteClient::Ftp(ftp) => {
            let Some(connection) = ftp.stream() else { return Ok(None); };
            let name = remote_shell_path(path);
            match (connection.size(&name), connection.mdtm(&name)) {
                (Ok(size), Ok(date)) => {
                    let seconds = date.and_utc().timestamp().try_into().unwrap_or(0);
                    Ok(Some(RemoteMetadata::default().file_type(RemoteFileType::File)
                        .size(size as u64).modified(UNIX_EPOCH + Duration::from_secs(seconds))))
                }
                (Err(error @ FtpError::ConnectionError(_)), _) | (_, Err(error @ FtpError::ConnectionError(_))) =>
                    Err(ftp_transfer_error(error)),
                _ => Ok(None),
            }
        }
        _ => Ok(None),
    }
}
