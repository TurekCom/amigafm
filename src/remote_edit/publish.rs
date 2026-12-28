use super::{DocumentEndpoint, LocalPathState, NetworkResource, ensure_http_success, fingerprint};
use crate::{
    HttpSession, confirm_webdav_change, file_apps, remote_child_path, remote_parent_path,
    remote_shell_path, reqwest_error_to_io, transfer_io::remote_staging_path,
};
use reqwest::header::{IF_MATCH, IF_NONE_MATCH};
use reqwest::{Method, StatusCode};
use std::fs::OpenOptions;
use std::io::{self, Read, Seek};
use std::os::windows::fs::OpenOptionsExt;
use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicBool, Ordering};
use url::Url;
use windows_sys::Win32::Storage::FileSystem::{FILE_SHARE_DELETE, FILE_SHARE_READ};

pub(super) fn suggested_name(original: &Path) -> String {
    let stem = original
        .file_stem()
        .and_then(|part| part.to_str())
        .unwrap_or("Dokument");
    let mut name = format!("{stem} (moja kopia)");
    if let Some(extension) = original.extension().and_then(|part| part.to_str()) {
        name.push('.');
        name.push_str(extension);
    }
    name
}

pub(super) fn copy_path(original: &Path, name: &str) -> io::Result<PathBuf> {
    file_apps::validate_filename(name).map_err(io::Error::other)?;
    let folder = remote_parent_path(original)
        .ok_or_else(|| io::Error::other("Brak folderu oryginalnego pliku"))?;
    let source_name = original.file_name().unwrap_or_default().to_string_lossy();
    if source_name.to_lowercase() == name.to_lowercase() {
        return Err(io::Error::other("Podaj inną nazwę niż nazwa oryginału"));
    }
    Ok(remote_child_path(&folder, name))
}

/// Returns the digest of the content that was sent.
pub(super) fn save_copy(
    resource: NetworkResource,
    original: &Path,
    destination: &Path,
    working_copy: &Path,
    cancel: &AtomicBool,
) -> io::Result<String> {
    let endpoint = DocumentEndpoint::new(resource, original)?;
    let expected = destination
        .file_name()
        .and_then(|name| name.to_str())
        .ok_or_else(|| io::Error::other("Brak nazwy docelowej"))?;
    if copy_path(original, expected)? != destination {
        return Err(io::Error::other("Kopia musi trafić do folderu oryginału"));
    }
    let http = &endpoint.http;
    let destination_url = http.url_for_path(destination, false)?;
    check_cancel(cancel)?;
    check_destination(http, &destination_url)?;

    let source_state = LocalPathState::regular_file(working_copy)?
        .ok_or_else(|| io::Error::other("Kopia robocza jest niedostępna"))?;
    let mut file = OpenOptions::new()
        .read(true)
        .share_mode(FILE_SHARE_READ | FILE_SHARE_DELETE)
        .open(working_copy)?;
    if LocalPathState::regular_file(working_copy)?.as_ref() != Some(&source_state) {
        return Err(io::Error::other(
            "Kopia robocza jest zapisywana. Ponów po zakończeniu zapisu.",
        ));
    }
    let expected = fingerprint(
        CancelableRead {
            file: &mut file,
            cancel,
        },
        io::sink(),
    )?;
    file.rewind()?;
    check_cancel(cancel)?;

    let temporary = remote_staging_path(destination)?;
    let staged_url = http.url_for_path(&temporary, false)?;
    let response = http
        .request_builder(Method::PUT, staged_url.clone())
        .header(IF_NONE_MATCH, "*")
        .timeout(super::upload_limit(expected.size))
        .body(reqwest::blocking::Body::sized(file, expected.size))
        .send()
        .map_err(|error| staging_error(reqwest_error_to_io(error), &temporary))?;
    if response.status() == StatusCode::PRECONDITION_FAILED {
        return Err(io::Error::other(
            "Serwer nie udostępnił wolnej nazwy roboczej. Ponów zapis.",
        ));
    }
    let mut tag = super::response_tag(&response);
    confirm_webdav_change(response, "Serwer WebDAV nie potwierdził przyjęcia kopii")
        .map_err(|error| staging_error(error, &temporary))?;

    let result = (|| {
        check_cancel(cancel)?;
        let response = endpoint.download_at(&staged_url)?;
        let read_tag = super::response_tag(&response);
        if tag
            .as_ref()
            .zip(read_tag.as_ref())
            .is_some_and(|(written, read)| written != read)
        {
            return Err(io::Error::other(
                "Plik roboczy na serwerze zmienił się przed publikacją.",
            ));
        }
        let staged = fingerprint(
            CancelableRead {
                file: response,
                cancel,
            },
            io::sink(),
        )?;
        if staged.digest != expected.digest || staged.size != expected.size {
            return Err(io::Error::other(
                "Kopia robocza na serwerze ma inną zawartość. Wstrzymano publikację.",
            ));
        }
        tag = read_tag.or(tag.take());
        let validator = tag.as_deref().ok_or_else(|| {
            io::Error::other(
                "Serwer nie podał znacznika wersji pliku roboczego. Wstrzymano publikację.",
            )
        })?;
        check_cancel(cancel)?;
        match http.move_without_overwrite_if_match(&temporary, destination, Some(validator)) {
            Ok(()) => Ok(()),
            Err(error) if error.kind() == io::ErrorKind::AlreadyExists => {
                match check_destination(http, &destination_url) {
                    Err(collision) if collision.kind() == io::ErrorKind::AlreadyExists => {
                        Err(collision)
                    }
                    _ => Err(io::Error::new(
                        io::ErrorKind::AlreadyExists,
                        "Serwer wstrzymał publikację. Nazwa mogła zostać zajęta albo plik roboczy się zmienił. Podaj inną nazwę lub ponów zapis.",
                    )),
                }
            }
            Err(error) => {
                // A server can complete MOVE even if the answer never arrives.
                let published = endpoint
                    .download_at(&destination_url)
                    .and_then(|response| fingerprint(response, io::sink()));
                if published.is_ok_and(|bytes| {
                    bytes.digest == expected.digest && bytes.size == expected.size
                }) {
                    Ok(())
                } else {
                    Err(io::Error::other(format!(
                        "Nie można potwierdzić zapisu pod osobną nazwą. {error}"
                    )))
                }
            }
        }
    })();

    // On confirmed MOVE the server has already removed the working name.
    // Otherwise only remove our staging revision. Keep a recoverable path
    // when the server does not provide a validator or disconnects.
    match result {
        Err(error)
            if !tag
                .as_deref()
                .is_some_and(|tag| cleanup(http, staged_url, tag)) =>
        {
            Err(staging_error(error, &temporary))
        }
        result => result.map(|()| expected.digest),
    }
}

fn check_destination(http: &HttpSession, url: &Url) -> io::Result<()> {
    let request = |method| {
        http.request_builder(method, url.clone())
            .send()
            .map_err(reqwest_error_to_io)
    };
    let response = request(Method::HEAD)?;
    let response = if matches!(
        response.status(),
        StatusCode::METHOD_NOT_ALLOWED | StatusCode::NOT_IMPLEMENTED
    ) {
        request(Method::GET)?
    } else {
        response
    };
    match response.status() {
        StatusCode::NOT_FOUND => Ok(()),
        status if status.is_success() => Err(name_exists()),
        _ => ensure_http_success(response).map(|_| ()),
    }
}

fn name_exists() -> io::Error {
    io::Error::new(
        io::ErrorKind::AlreadyExists,
        "Na serwerze istnieje już plik lub folder o tej nazwie. Podaj inną nazwę.",
    )
}

fn cleanup(http: &HttpSession, url: Url, tag: &str) -> bool {
    http.request_builder(Method::DELETE, url)
        .header(IF_MATCH, tag)
        .send()
        .is_ok_and(|response| {
            matches!(
                response.status(),
                StatusCode::NO_CONTENT | StatusCode::OK | StatusCode::NOT_FOUND
            )
        })
}

fn staging_error(error: io::Error, temporary: &Path) -> io::Error {
    let kind = if error.kind() == io::ErrorKind::Interrupted {
        io::ErrorKind::Other
    } else {
        error.kind()
    };
    io::Error::new(
        kind,
        format!(
            "{error} Nie można potwierdzić usunięcia pliku roboczego z serwera. Ścieżka: {}.",
            remote_shell_path(temporary)
        ),
    )
}

fn check_cancel(cancel: &AtomicBool) -> io::Result<()> {
    if cancel.load(Ordering::Relaxed) {
        Err(io::ErrorKind::Interrupted.into())
    } else {
        Ok(())
    }
}

struct CancelableRead<'a, T> {
    file: T,
    cancel: &'a AtomicBool,
}

impl<T: Read> Read for CancelableRead<'_, T> {
    fn read(&mut self, buffer: &mut [u8]) -> io::Result<usize> {
        check_cancel(self.cancel)?;
        self.file.read(buffer)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_conflicting_copy_keeps_its_extension_and_uses_a_different_sibling_name() {
        let original = Path::new("/protokoly/Żółć %20.docx");
        let suggested = suggested_name(original);
        assert_eq!(suggested, "Żółć %20 (moja kopia).docx");
        assert_eq!(
            copy_path(original, &suggested).unwrap(),
            Path::new("/protokoly/Żółć %20 (moja kopia).docx")
        );
        for invalid in [
            "Żółć %20.docx",
            "ŻÓŁĆ %20.DOCX",
            "../drugi.docx",
            "folder\\plik",
            "NUL",
            ".",
        ] {
            assert!(copy_path(original, invalid).is_err(), "{invalid}");
        }
        assert_eq!(
            copy_path(Path::new("/Raport.txt"), "Raport 2.txt").unwrap(),
            Path::new("/Raport 2.txt")
        );
    }
}
