use super::*;

fn port() -> Option<u16> {
    std::env::var("AMIGAFM_UPDATE_TEST_PORT")
        .ok()
        .map(|value| value.parse().expect("port lokalnej próby aktualizacji"))
}

pub(super) fn configure_client(
    builder: reqwest::ClientBuilder,
) -> Result<reqwest::ClientBuilder, Error> {
    if port().is_none() {
        return Ok(builder);
    }
    let cert_path = std::env::var_os("AMIGAFM_UPDATE_TEST_CERT").ok_or(Error::InvalidMetadata)?;
    let pem = fs::read(cert_path).map_err(Error::File)?;
    let certificate = reqwest::Certificate::from_pem(&pem).map_err(|_| Error::InvalidMetadata)?;
    Ok(builder.no_proxy().add_root_certificate(certificate))
}

pub(super) fn local_url(url: &str) -> Option<Url> {
    let port = port()?;
    let mut url = Url::parse(url).expect("kanoniczny adres żądania aktualizacji");
    url.set_host(Some("127.0.0.1")).unwrap();
    url.set_port(Some(port)).unwrap();
    Some(url)
}

pub(super) fn installer_verb(path: &Path) -> io::Result<&'static str> {
    assert!(port().is_some(), "wymagany lokalny serwer aktualizacji");
    let marker_program = std::env::var_os("AMIGAFM_UPDATE_TEST_INSTALLER")
        .ok_or_else(|| io::Error::other("brak programu testowego instalatora"))?;
    assert!(
        fs::read(path)? == fs::read(marker_program)?,
        "w próbie wolno uruchomić wyłącznie przygotowany program testowy"
    );
    if let Some(cancel_flag) = std::env::var_os("AMIGAFM_UPDATE_TEST_CANCEL_LAUNCH") {
        match fs::remove_file(cancel_flag) {
            Ok(()) => return Err(io::Error::from_raw_os_error(ERROR_CANCELLED as i32)),
            Err(error) if error.kind() == io::ErrorKind::NotFound => {}
            Err(error) => return Err(error),
        }
    }
    Ok("open")
}

#[test]
#[ignore = "uruchamiany przez odizolowaną próbę okien z serwerem HTTPS"]
fn windows_update_ui() {
    assert!(
        port().is_some(),
        "wymagany serwer do próby w osobnym pulpicie"
    );
    crate::run().expect("uruchomienie okna z aktualizatorem");
}
