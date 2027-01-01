use super::*;
use std::io::{BufRead, BufReader};
use std::net::TcpListener;

#[test]
#[ignore = "wymaga 7-Zip"]
fn archive_copy_distinguishes_case_empty_members_and_unavailable_output() {
    let root = unique_temp_file_path("AmigaFmTests", "archive-copy").unwrap();
    fs::create_dir(&root).unwrap();
    let source = root.join("Źródło.zip");
    let mut archive = zip::ZipWriter::new(fs::File::create(&source).unwrap());
    for (name, data) in [
        ("Dokumenty/Próba.md", b"upper".as_slice()),
        ("Dokumenty/próba.md", b"lower".as_slice()),
        ("Dokumenty/pusty.md", b"".as_slice()),
        ("Dźwięki/Próba.wav", b"preview bytes".as_slice()),
    ] {
        archive.start_file(name, zip::write::SimpleFileOptions::default()).unwrap();
        archive.write_all(data).unwrap();
    }
    archive.finish().unwrap();
    let before = fs::read(&source).unwrap();
    let canceled = AtomicBool::new(false);
    let output = root.join("Kopia.md");
    let first = Path::new("Dokumenty/Próba.md");
    extract_archive_copy(&source, first, Some(5), &output, &canceled).unwrap();
    assert_eq!(fs::read(&output).unwrap(), b"upper");
    let second = Path::new("Dokumenty/próba.md");
    let refusal = extract_archive_copy(&source, second, Some(5), &output, &canceled).unwrap_err();
    assert_eq!(refusal.kind(), io::ErrorKind::AlreadyExists);
    assert_eq!(fs::read(&output).unwrap(), b"upper");
    let empty = root.join("Pusty.md");
    extract_archive_copy(&source, Path::new("Dokumenty/pusty.md"), Some(0), &empty, &canceled).unwrap();
    assert_eq!(fs::metadata(&empty).unwrap().len(), 0);
    let missing = root.join("Brak.md");
    assert!(extract_archive_copy(&source, Path::new("Dokumenty/brak.md"), Some(0), &missing, &canceled).is_err());
    assert!(!missing.exists());
    let preview = MediaPreviewSource::Archive {
        archive: source.clone(),
        path: PathBuf::from("Dźwięki/Próba.wav"),
        name: "Próba.wav".to_owned(),
        size: Some(13),
    };
    let prepared = prepare_media_preview_source(&preview, Arc::new(AtomicBool::new(false))).unwrap();
    let PreparedMediaPreview::File(file) = prepared else {
        panic!("Nagranie z archiwum powinno mieć tymczasową kopię");
    };
    assert!(file.temporary);
    assert_eq!(file.path.extension(), Some(OsStr::new("wav")));
    assert_eq!(fs::read(&file.path).unwrap(), b"preview bytes");
    let path = file.path.clone();
    drop(file);
    assert!(!path.exists());
    assert!(matches!(prepare_media_preview_source(&preview, Arc::new(AtomicBool::new(true))),
        Err(error) if error.kind() == io::ErrorKind::Interrupted));
    canceled.store(true, Ordering::Release);
    let error = extract_archive_copy(&source, second, Some(5), &missing, &canceled).unwrap_err();
    assert_eq!(error.kind(), io::ErrorKind::Interrupted);
    assert!(!missing.exists());
    assert_eq!(fs::read(&source).unwrap(), before);
    for file in [source, output, empty] {
        fs::remove_file(file).unwrap();
    }
    fs::remove_dir(root).unwrap();
}

#[test]
fn repeated_dialog_confirmation_does_not_consume_navigation() {
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_DOWN, VK_ESCAPE, VK_RETURN};

    let mut message: MSG = unsafe { std::mem::zeroed() };
    for key in [VK_RETURN, VK_ESCAPE] {
        message.wParam = WPARAM::from(key);
        message.lParam = 1;
        assert!(!is_repeated_dialog_action(&message));
        message.lParam |= 1 << 30;
        assert!(is_repeated_dialog_action(&message));
    }
    message.wParam = WPARAM::from(VK_DOWN);
    assert!(!is_repeated_dialog_action(&message));
}

fn loopback_resource(protocol: NetworkProtocol) -> NetworkResource {
    let variable = format!("AMIGAFM_TEST_{}", protocol.label().to_ascii_uppercase());
    let host =
        std::env::var(&variable).unwrap_or_else(|_| panic!("missing local fixture {variable}"));
    let address: SocketAddr = host.parse().expect("local fixture address");
    assert!(address.ip().is_loopback() && address.port() != 0);
    NetworkResource {
        host,
        protocol,
        username: std::env::var("AMIGAFM_TEST_SSH_USER").unwrap_or_else(|_| "amigafm-lab".into()),
        password: "local-fixture".into(),
        ssh_key: std::env::var("AMIGAFM_TEST_SSH_KEY").unwrap_or_default(),
        ..Default::default()
    }
}

fn network_transfer_progress(
    conflict: Option<ConflictChoice>,
    bytes: u64,
) -> (ProgressReporter, ItemCounts) {
    let (sender, answers) = mpsc::channel();
    if let Some(choice) = conflict {
        sender.send(choice).unwrap();
    }
    let (events, _receiver) = mpsc::channel();
    let summary = ItemCounts {
        bytes,
        files: 1,
        directories: 0,
    };
    let progress = ProgressReporter::new(
        events,
        null_mut(),
        Arc::new(AtomicBool::new(false)),
        "kopiowanie",
        summary,
        answers,
    );
    (progress, summary)
}

struct SudoTransferFixture {
    remote: RemoteLocation,
    local_source: PathBuf,
    server: PathBuf,
    server_target: PathBuf,
}

impl SudoTransferFixture {
    fn new(name: &str) -> Self {
        let resource = loopback_resource(NetworkProtocol::Sftp);
        assert_eq!(std::env::var("AMIGAFM_TEST_SFTP_SUDO").as_deref(), Ok("1"));
        let server = PathBuf::from(std::env::var_os("AMIGAFM_TEST_SFTP_FS").unwrap());
        assert_eq!(server.file_name().unwrap(), "SFTP");
        let run = server.parent().unwrap();
        assert!(
            run.file_name()
                .unwrap()
                .to_string_lossy()
                .starts_with("run-")
        );
        let folder = server.join("sudo-tests").join(name);
        fs::create_dir_all(&folder).unwrap();
        let file_name = "Wersja użytkownika O'Brian";
        let server_target = folder.join(file_name);
        let remote_target =
            remote_child_path(&PathBuf::from(format!("/sudo-tests/{name}")), file_name);
        let local_source = run.join(name);
        Self {
            remote: RemoteLocation {
                original_resource: resource.clone(),
                resource,
                path: remote_target,
                sftp_privilege_mode: SftpPrivilegeMode::Sudo,
            },
            local_source,
            server,
            server_target,
        }
    }

    fn replace(&self) -> (io::Result<OperationResult>, ProgressReporter) {
        let summary = summarize_path(&self.local_source).unwrap();
        let (mut progress, _) =
            network_transfer_progress(Some(ConflictChoice::Replace), summary.bytes);
        let result = unsafe {
            copy_local_to_remote_with_sftp_fallback(
                &self.remote,
                None,
                &self.local_source,
                &self.remote.path,
                summary,
                &mut progress,
            )
        };
        (result, progress)
    }

    fn mark(&self, name: &str, data: &[u8]) {
        fs::write(self.server.parent().unwrap().join(name), data).unwrap();
    }

    fn move_server_source(
        &self,
        source: &Path,
        choice: ConflictChoice,
    ) -> (io::Result<OperationResult>, ProgressReporter) {
        let (mut progress, summary) = network_transfer_progress(Some(choice), 10);
        let result = unsafe {
            move_remote_with_sftp_fallback(
                &self.remote,
                None,
                source,
                &self.remote.path,
                summary,
                &mut progress,
                &mut None,
            )
        };
        (result, progress)
    }

    fn assert_clean(&self, progress: &ProgressReporter) {
        assert!(progress.remote_staging_paths.is_empty());
        assert_eq!(
            fs::read_dir(self.server_target.parent().unwrap())
                .unwrap()
                .count(),
            1
        );
        assert_eq!(fs::read_dir(self.server.join("tmp")).unwrap().count(), 0);
    }
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo i zrywaniem przesyłania"]
fn sudo_sftp_disconnect_preserves_old_destination() {
    const SIZE: usize = 8 * 1024 * 1024;
    let fixture = SudoTransferFixture::new("przerwany plik");
    let data = vec![47; SIZE];
    fs::write(&fixture.local_source, &data).unwrap();
    fs::write(&fixture.server_target, b"poprzedni plik").unwrap();
    fixture.mark(
        "disconnect-privileged-sftp-upload",
        remote_shell_path(&fixture.remote.path).as_bytes(),
    );
    let (result, progress) = fixture.replace();
    assert!(
        result.is_err(),
        "disconnected upload must not report success"
    );
    let evidence = fixture
        .server
        .parent()
        .unwrap()
        .join("privileged-sftp-replacement-before-disconnect");
    assert_eq!(fs::read(evidence).unwrap(), b"poprzedni plik");
    assert_eq!(fs::read(&fixture.server_target).unwrap(), b"poprzedni plik");
    assert_eq!(fs::read(&fixture.local_source).unwrap(), data);
    fixture.assert_clean(&progress);

    let (result, progress) = fixture.replace();
    assert!(matches!(result.unwrap(), OperationResult::Done));
    assert_eq!(fs::read(&fixture.server_target).unwrap(), data);
    fixture.assert_clean(&progress);
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo"]
fn sudo_sftp_joins_a_folder_and_never_replaces_it() {
    let fixture = SudoTransferFixture::new("przerwany folder");
    let nested = fixture.local_source.join("podfolder");
    fs::create_dir_all(&nested).unwrap();
    fs::write(nested.join("nowy.md"), b"new data").unwrap();
    fs::create_dir(&fixture.server_target).unwrap();
    let old = fixture.server_target.join("poprzedni.md");
    fs::write(&old, b"old data").unwrap();
    let (result, progress) = fixture.replace();
    assert!(result.is_err());
    assert_eq!(fs::read(&old).unwrap(), b"old data");
    assert_eq!(fs::read_dir(&fixture.server_target).unwrap().count(), 1);
    fixture.assert_clean(&progress);

    fixture.mark("fail-next-sudo-stage-copy", b"");
    let state = Mutex::default();
    let place = transfer_merge::Place::Remote(&fixture.remote, None);
    let (result, progress) = join_folders(transfer_merge::Place::Local, place, false, &fixture.local_source,
        &fixture.remote.path, &state, &[ConflictChoice::Merge]);
    let error = result.err().expect("interrupted copy");
    assert!(error.to_string().contains("fixture interrupted"), "{error}");
    fixture.assert_clean(&progress);
    // The retry remembers the consent.
    let (result, progress) = join_folders(transfer_merge::Place::Local, place, false, &fixture.local_source,
        &fixture.remote.path, &state, &[]);
    assert!(matches!(result.unwrap(), transfer_merge::Outcome::Joined(transfer_merge::Joined::Complete)));
    assert_eq!(fs::read(&old).unwrap(), b"old data");
    assert_eq!(
        fs::read(fixture.server_target.join("podfolder/nowy.md")).unwrap(),
        b"new data"
    );
    fixture.assert_clean(&progress);
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo"]
fn sudo_sftp_restores_previous_destination_if_publication_is_rejected() {
    let fixture = SudoTransferFixture::new("odrzucony zapis");
    fs::write(&fixture.local_source, b"new data").unwrap();
    fs::write(&fixture.server_target, b"old data").unwrap();
    fixture.mark("reject-sudo-publish", b"");
    let (result, progress) = fixture.replace();
    let error = result.err().expect("rejected copy");
    assert!(
        error.to_string().contains("fixture rejected publication"),
        "{error}"
    );
    assert_eq!(fs::read(&fixture.server_target).unwrap(), b"old data");
    fixture.assert_clean(&progress);
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo"]
fn sudo_sftp_retains_old_copy_if_another_writer_wins() {
    let fixture = SudoTransferFixture::new("równoległy zapis");
    fs::write(&fixture.local_source, b"new data").unwrap();
    fs::write(&fixture.server_target, b"old data").unwrap();
    fixture.mark("collide-on-sudo-publish", b"other writer");
    let (result, progress) = fixture.replace();
    let error = result.err().expect("destination changed").to_string();
    assert_eq!(
        fs::read(&fixture.server_target).unwrap(),
        b"other writer",
        "{error}"
    );
    let [retained] = progress.remote_staging_paths.as_slice() else {
        panic!("expected a single retained backup in the operation details");
    };
    assert!(error.contains(&format!("{retained}/previous")));
    let backup = fixture
        .server
        .join(retained.trim_start_matches('/'))
        .join("previous");
    assert_eq!(fs::read(backup).unwrap(), b"old data");
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo"]
fn sudo_sftp_same_mount_move_requires_consent_and_replaces_the_expected_item() {
    let fixture = SudoTransferFixture::new("przenoszenie na woluminie");
    let name = "Źródło SFTP";
    let source = remote_child_path(&remote_parent_path(&fixture.remote.path).unwrap(), name);
    let server_source = fixture.server_target.with_file_name(name);
    fs::write(&server_source, b"payload").unwrap();
    let original = fixture.server_target.clone();
    fs::write(&original, b"old data").unwrap();
    for (choice, expected) in [
        (ConflictChoice::Skip, OperationResult::Skipped),
        (ConflictChoice::Cancel, OperationResult::Canceled),
    ] {
        let (result, progress) = fixture.move_server_source(&source, choice);
        assert!(result.unwrap() == expected);
        assert_eq!(fs::read(&server_source).unwrap(), b"payload");
        assert_eq!(fs::read(&original).unwrap(), b"old data");
        assert!(progress.remote_staging_paths.is_empty());
    }
    let (result, progress) = fixture.move_server_source(&source, ConflictChoice::Replace);
    assert!(matches!(result.unwrap(), OperationResult::Done));
    assert_eq!(fs::read(&fixture.server_target).unwrap(), b"payload");
    assert!(!server_source.try_exists().unwrap());
    assert!(progress.remote_staging_paths.is_empty());
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo"]
fn sudo_sftp_rename_never_moves_the_source_inside_a_conflicting_directory() {
    let fixture = SudoTransferFixture::new("zmiana nazwy SFTP");
    let name = "Źródło SFTP";
    let source = remote_child_path(&remote_parent_path(&fixture.remote.path).unwrap(), name);
    let server_source = fixture.server_target.with_file_name(name);
    fs::write(&server_source, b"source").unwrap();
    fs::create_dir(&fixture.server_target).unwrap();
    let result = remote_rename(&fixture.remote, &source, &fixture.remote.path, &AtomicBool::new(false));
    assert_eq!(result.unwrap_err().kind(), io::ErrorKind::AlreadyExists);
    assert_eq!(fs::read(&server_source).unwrap(), b"source");
    assert_eq!(fs::read_dir(&fixture.server_target).unwrap().count(), 0);
}

fn sudo_sftp_source_on_other_mount(
    fixture: &SudoTransferFixture,
    source_name: &str,
) -> (PathBuf, PathBuf) {
    let path = format!("/sudo-tests/inny wolumin/próba/{source_name}");
    let server_source = fixture.server.join(path.trim_start_matches('/'));
    fs::create_dir_all(server_source.parent().unwrap()).unwrap();
    (PathBuf::from(path), server_source)
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo i drugiego woluminu"]
fn sudo_sftp_move_across_mounts_keeps_the_source_until_it_publishes_all_data() {
    let fixture = SudoTransferFixture::new("przenoszenie między woluminami");
    let (source, server_source) =
        sudo_sftp_source_on_other_mount(&fixture, "folder do przeniesienia");
    fs::create_dir(&server_source).unwrap();
    fs::write(server_source.join("pełna treść"), b"new data").unwrap();
    fs::write(&fixture.server_target, b"old data").unwrap();
    fixture.mark("fail-next-sudo-stage-copy", b"");
    let (result, progress) = fixture.move_server_source(&source, ConflictChoice::Replace);
    let error = result.err().expect("interrupted server copy");
    assert!(error.to_string().contains("fixture interrupted"), "{error}");
    assert_eq!(fs::read(&fixture.server_target).unwrap(), b"old data");
    assert_eq!(
        fs::read(server_source.join("pełna treść")).unwrap(),
        b"new data"
    );
    assert!(progress.remote_staging_paths.is_empty());
    assert_eq!(
        fs::read_dir(fixture.server_target.parent().unwrap())
            .unwrap()
            .count(),
        1
    );

    let (result, progress) = fixture.move_server_source(&source, ConflictChoice::Replace);
    assert!(matches!(result.unwrap(), OperationResult::Done));
    assert!(!server_source.try_exists().unwrap());
    assert_eq!(
        fs::read(fixture.server_target.join("pełna treść")).unwrap(),
        b"new data"
    );
    assert!(progress.remote_staging_paths.is_empty());
}

#[test]
fn sudo_directory_listing_preserves_names_and_rejects_an_incomplete_listing() {
    let listing = [
        "D\0".as_bytes(), "0\0Katalog\0".as_bytes(),
        "F\0".as_bytes(), "18\0  Zażółć\tnazwa.txt\n\0".as_bytes(),
        "L\0".as_bytes(), "0\0Uszkodzone dowiązanie\0".as_bytes(),
    ].concat();
    let hex = |bytes: &[u8]| bytes.iter().map(|byte| format!("{byte:02x} ")).collect::<String>();
    let root = Path::new("/źródło");
    let complete = [listing.as_slice(), SUDO_DIRECTORY_END].concat();
    let rows = parse_sudo_directory(root, &hex(&complete)).unwrap();
    assert_eq!(rows[0].name, "Katalog");
    assert_eq!(rows[1].name, "  Zażółć\tnazwa.txt\n");
    assert_eq!(rows[1].path, remote_child_path(root, &rows[1].name));
    assert_eq!(rows[1].size, 18);
    assert!(rows[2].kind == SudoItemKind::DanglingLink);
    assert!(parse_sudo_directory(root, &hex(&listing)).is_err());
    let invalid = [b"F\0".as_slice(), b"12\0x\\y\0", SUDO_DIRECTORY_END].concat();
    assert!(parse_sudo_directory(root, &hex(&invalid)).is_err());
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo i drugiego woluminu"]
fn sudo_sftp_canceling_a_slow_server_copy_returns_at_once_and_cleans_up_later() {
    let fixture = SudoTransferFixture::new("anulowane przenoszenie");
    let (source, server_source) = sudo_sftp_source_on_other_mount(&fixture, "wolny plik");
    fs::write(&server_source, b"source").unwrap();
    fs::write(&fixture.server_target, b"old data").unwrap();
    let marker = fixture.server.parent().unwrap().join("slow-next-sudo-stage-copy");
    // Cancels as soon as the server has started the copy.
    let cancel_when_started = |progress: &ProgressReporter| {
        let (marker, cancel) = (marker.clone(), progress.cancel_flag.clone());
        thread::spawn(move || {
            while marker.exists() { thread::sleep(Duration::from_millis(20)); }
            cancel.store(true, Ordering::Relaxed);
            Instant::now()
        })
    };

    fixture.mark("slow-next-sudo-stage-copy", b"");
    let (mut progress, summary) = network_transfer_progress(Some(ConflictChoice::Replace), 10);
    let canceled = cancel_when_started(&progress);
    let result = unsafe {
        move_remote_with_sftp_fallback(
            &fixture.remote, None, &source, &fixture.remote.path, summary, &mut progress, &mut None,
        )
    };
    assert!(canceled.join().unwrap().elapsed() < Duration::from_secs(1));
    assert!(is_canceled_io_error(&result.err().expect("canceled move")));
    assert_eq!(fs::read(&server_source).unwrap(), b"source");
    assert_eq!(fs::read(&fixture.server_target).unwrap(), b"old data");
    assert_eq!(progress.remote_staging_paths.len(), 1);

    fixture.mark("slow-next-sudo-stage-copy", b"");
    let (mut progress, _) = network_transfer_progress(None, 10);
    let canceled = cancel_when_started(&progress);
    let remote = RemoteLocation { path: source.clone(), ..fixture.remote.clone() };
    let result = download_sftp_file_via_sudo_to_temp(&remote, &source, &mut progress);
    assert!(canceled.join().unwrap().elapsed() < Duration::from_secs(1));
    assert!(is_canceled_io_error(&result.unwrap_err()));

    // The copies end on the server after a few seconds and their working files disappear.
    let start = Instant::now();
    let left = || {
        fs::read_dir(fixture.server_target.parent().unwrap()).unwrap().count() - 1
            + fs::read_dir(fixture.server.join("tmp")).unwrap().count()
    };
    assert!(left() > 0);
    while left() > 0 {
        assert!(start.elapsed() < Duration::from_secs(20), "{} left", left());
        thread::sleep(Duration::from_millis(100));
    }
    assert_eq!(fs::read(&server_source).unwrap(), b"source");
    assert_eq!(fs::read(&fixture.server_target).unwrap(), b"old data");
}

#[test]
#[ignore = "wymaga odizolowanego SFTP z sudo i symulacją dwóch woluminów"]
fn sudo_sftp_move_across_mounts_preserves_a_file_changed_inside_the_source_folder() {
    let fixture = SudoTransferFixture::new("zmieniona zawartość folderu");
    let (source, server_source) =
        sudo_sftp_source_on_other_mount(&fixture, "przenoszony folder");
    let child = "Zagnieżdżona treść.txt";
    fs::create_dir(&server_source).unwrap();
    fs::write(server_source.join(child), b"original source").unwrap();
    fixture.mark(
        "change-source-after-sudo-publish",
        remote_shell_path(&remote_child_path(&source, child)).as_bytes(),
    );

    let (result, progress) = fixture.move_server_source(&source, ConflictChoice::Replace);
    assert_eq!(
        fs::read(fixture.server_target.join(child)).unwrap(),
        b"original source"
    );
    assert!(
        server_source.join(child).is_file(),
        "the source folder was removed after its file changed"
    );
    assert_eq!(
        fs::read(server_source.join(child)).unwrap(),
        b"server source changed since the copy"
    );
    let error = result
        .err()
        .expect("the move published a copy and kept the changed source");
    assert!(error.to_string().contains("Zapisano kopię docelową"), "{error}");
    assert_eq!(
        progress.partial_move_destination.as_deref(),
        Some(fixture.remote.path.as_path())
    );
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo i drugiego woluminu"]
fn sudo_sftp_move_across_mounts_preserves_source_changed_during_publication() {
    let fixture = SudoTransferFixture::new("źródło zmienione podczas zapisu");
    let (source, server_source) =
        sudo_sftp_source_on_other_mount(&fixture, "plik do przeniesienia");
    fs::write(&server_source, b"original source").unwrap();
    fixture.mark(
        "change-source-after-sudo-publish",
        remote_shell_path(&source).as_bytes(),
    );
    let (result, _) = fixture.move_server_source(&source, ConflictChoice::Replace);
    let error = result.err().expect("new source must remain on the server");
    assert!(
        error.to_string().contains("Zapisano kopię docelową"),
        "{error}"
    );
    assert_eq!(
        fs::read(&fixture.server_target).unwrap(),
        b"original source"
    );
    assert_eq!(
        fs::read(&server_source).unwrap(),
        b"server source changed since the copy"
    );
}

/// A minimal FTP server with a single root folder. It records every command.
pub(super) struct FtpFixture {
    resource: NetworkResource,
    pub(super) files: Arc<Mutex<HashMap<String, Vec<u8>>>>,
    commands: Arc<Mutex<Vec<String>>>,
    connections: Arc<Mutex<Vec<TcpStream>>>,
    // Set by the server before it confirms the first removed file.
    removed: Arc<AtomicBool>,
}

impl FtpFixture {
    pub(super) fn new(supports_size: bool) -> Self {
        let server = TcpListener::bind("127.0.0.1:0").unwrap();
        let host = server.local_addr().unwrap().to_string();
        let files = Arc::new(Mutex::new(HashMap::new()));
        let commands = Arc::new(Mutex::new(Vec::new()));
        let connections = Arc::new(Mutex::new(Vec::new()));
        let removed = Arc::new(AtomicBool::new(false));
        let state = (files.clone(), commands.clone(), removed.clone());
        let opened = connections.clone();
        thread::spawn(move || {
            for connection in server.incoming() {
                let (files, commands, removed) = state.clone();
                let connection = connection.unwrap();
                opened.lock().unwrap().push(connection.try_clone().unwrap());
                thread::spawn(move || Self::serve(connection, supports_size, &files, &commands, &removed));
            }
        });
        let resource = NetworkResource {
            host,
            protocol: NetworkProtocol::Ftp,
            anonymous: true,
            ..Default::default()
        };
        Self { resource, files, commands, connections, removed }
    }

    fn serve(
        mut control: TcpStream,
        supports_size: bool,
        files: &Mutex<HashMap<String, Vec<u8>>>,
        commands: &Mutex<Vec<String>>,
        removed: &AtomicBool,
    ) {
        let mut passive = None;
        let mut renamed = String::new();
        control.write_all(b"220 ready\r\n").unwrap();
        for line in BufReader::new(control.try_clone().unwrap()).lines() {
            let Ok(line) = line else { return };
            let (command, argument) = line.split_once(' ').unwrap_or((&line, ""));
            let name = argument.rsplit('/').next().unwrap().to_string();
            commands.lock().unwrap().push(command.to_string());
            let reply = match command {
                "USER" => "331 password".to_string(),
                "PASS" => "230 welcome".into(),
                "TYPE" => "200 binary".into(),
                "PWD" => "257 \"/\"".into(),
                "PASV" => {
                    let data = TcpListener::bind("127.0.0.1:0").unwrap();
                    let port = data.local_addr().unwrap().port();
                    passive = Some(data);
                    format!("227 Entering Passive Mode (127,0,0,1,{},{})", port >> 8, port & 255)
                }
                "LIST" | "RETR" | "STOR" => {
                    control.write_all(b"150 data\r\n").unwrap();
                    let (mut data, _) = passive.take().unwrap().accept().unwrap();
                    match command {
                        "LIST" => {
                            // Like many servers, it leaves out names starting with a dot.
                            for (name, content) in files.lock().unwrap().iter().filter(|(name, _)| !name.starts_with('.')) {
                                write!(data, "-rw-r--r-- 1 u g {} Jan 01 2020 {name}\r\n", content.len()).unwrap();
                            }
                        }
                        "RETR" => data.write_all(&files.lock().unwrap()[&name]).unwrap(),
                        _ => {
                            let mut content = Vec::new();
                            data.read_to_end(&mut content).unwrap();
                            files.lock().unwrap().insert(name, content);
                        }
                    }
                    "226 done".into()
                }
                "SIZE" if supports_size => files.lock().unwrap().get(&name)
                    .map_or("550 no such file".into(), |content| format!("213 {}", content.len())),
                "MDTM" if supports_size => "213 20200101000000".into(),
                "CWD" => if argument == "/" { "250 changed" } else { "550 no such folder" }.into(),
                "MKD" => "257 \"/\" created".into(),
                "RMD" => "250 removed".into(),
                "RNFR" => {
                    renamed = name;
                    "350 ready".into()
                }
                "RNTO" => {
                    let mut files = files.lock().unwrap();
                    let content = files.remove(&renamed).unwrap();
                    files.insert(name, content);
                    "250 renamed".into()
                }
                "DELE" => {
                    files.lock().unwrap().remove(&name).unwrap();
                    removed.store(true, Ordering::Relaxed);
                    "250 deleted".into()
                }
                "QUIT" => "221 bye".into(),
                _ => "502 unsupported".into(),
            };
            if control.write_all(format!("{reply}\r\n").as_bytes()).is_err() {
                return;
            }
        }
    }

    fn drop_connections(&self) {
        for connection in self.connections.lock().unwrap().drain(..) {
            connection.shutdown(std::net::Shutdown::Both).unwrap();
        }
    }

    pub(super) fn location(&self) -> RemoteLocation {
        RemoteLocation {
            resource: self.resource.clone(),
            original_resource: self.resource.clone(),
            path: PathBuf::from("/"),
            sftp_privilege_mode: SftpPrivilegeMode::Normal,
        }
    }

    pub(super) fn count(&self, command: &str) -> usize {
        self.commands.lock().unwrap().iter().filter(|name| *name == command).count()
    }
}

/// Joins folders the way the transfer window does, for every direction that uses a server.
fn join_folders(
    source_place: transfer_merge::Place,
    destination_place: transfer_merge::Place,
    move_mode: bool,
    source: &Path,
    destination: &Path,
    state: &Mutex<transfer_merge::MergeState>,
    choices: &[ConflictChoice],
) -> (io::Result<transfer_merge::Outcome>, ProgressReporter) {
    use transfer_merge::Place;
    let (mut progress, _events) = transfer_merge::tests::reporter(choices);
    let counts = ItemCounts { files: 1, directories: 1, bytes: 1 };
    let result = transfer_merge::Job { source: source_place, destination: destination_place, move_mode, state }
        .run(source, destination, counts, &mut progress, &mut |source, destination, counts, progress| unsafe {
            match (source_place, destination_place) {
                (Place::Local, Place::Remote(remote, fallback)) =>
                    copy_local_to_remote_with_sftp_fallback(remote, fallback, source, destination, counts, progress),
                (Place::Remote(remote, fallback), Place::Local) =>
                    copy_remote_to_local_with_sftp_fallback(remote, fallback, source, destination, counts, progress),
                (Place::Remote(remote, fallback), Place::Remote(..)) =>
                    move_remote_with_sftp_fallback(remote, fallback, source, destination, counts, progress, &mut None),
                (Place::Local, Place::Local) => unreachable!(),
            }
        });
    (result, progress)
}

fn check_joined_server_folders(remote: &RemoteLocation, server: &Path, root: &Path) {
    use transfer_merge::{Joined, Outcome, Place};
    let local = unique_temp_file_path("AmigaFmTests", "server-merge").unwrap();
    let path = |name: &str| name.split('/').fold(root.to_path_buf(), |path, name| remote_child_path(&path, name));
    let write = |file: PathBuf, text: &str| {
        fs::create_dir_all(file.parent().unwrap()).unwrap();
        fs::write(file, text).unwrap();
    };
    let text = |file: PathBuf| fs::read_to_string(file).unwrap();
    let place = Place::Remote(remote, None);
    let complete = |result: io::Result<Outcome>| assert!(matches!(result.unwrap(), Outcome::Joined(Joined::Complete)));

    write(local.join("nowy"), "new");
    write(local.join("sub/zajęty"), "new");
    write(server.join("Cel/zostaje"), "old");
    write(server.join("Cel/sub/zajęty"), "old");
    write(server.join("Cel/sub/zostaje"), "old");
    let (result, _) = join_folders(Place::Local, place, false, &local, &path("Cel"), &Mutex::default(),
        &[ConflictChoice::Merge, ConflictChoice::Replace]);
    complete(result);
    for (name, content) in [("nowy", "new"), ("zostaje", "old"), ("sub/zajęty", "new"), ("sub/zostaje", "old")] {
        assert_eq!(text(server.join("Cel").join(name)), content);
    }

    // A move on the server leaves a skipped file and its folder in the source.
    write(server.join("Inny/sub/zajęty"), "moved");
    write(server.join("Inny/sub/drugi"), "moved");
    let state = Mutex::default();
    let (result, _) = join_folders(place, place, true, &path("Inny"), &path("Cel"), &state,
        &[ConflictChoice::Merge, ConflictChoice::Skip]);
    assert!(matches!(result.unwrap(), Outcome::Joined(Joined::Skipped)));
    assert_eq!(text(server.join("Cel/sub/zajęty")), "new");
    assert_eq!(text(server.join("Cel/sub/drugi")), "moved");
    assert_eq!(text(server.join("Inny/sub/zajęty")), "moved");
    let (result, _) = join_folders(place, place, true, &path("Inny"), &path("Cel"), &Mutex::default(),
        &[ConflictChoice::Merge, ConflictChoice::Replace]);
    complete(result);
    assert_eq!(text(server.join("Cel/sub/zajęty")), "moved");
    assert!(!server.join("Inny").exists());
    assert_eq!(text(server.join("Cel/sub/zostaje")), "old");

    // A file never takes the place of a folder on the server.
    write(server.join("Cel/nowy pakiet/cenny"), "old");
    write(local.join("nowy pakiet"), "file");
    fs::remove_dir_all(local.join("sub")).unwrap();
    fs::remove_file(local.join("nowy")).unwrap();
    let (result, _) = join_folders(Place::Local, place, false, &local, &path("Cel"), &Mutex::default(),
        &[ConflictChoice::Merge, ConflictChoice::Replace]);
    assert!(result.is_err());
    assert_eq!(text(server.join("Cel/nowy pakiet/cenny")), "old");
    fs::remove_file(local.join("nowy pakiet")).unwrap();

    write(local.join("tylko lokalnie"), "old");
    let (result, _) = join_folders(place, Place::Local, false, &path("Cel"), &local, &Mutex::default(), &[ConflictChoice::Merge]);
    complete(result);
    assert_eq!(text(local.join("tylko lokalnie")), "old");
    assert_eq!(text(local.join("sub/drugi")), "moved");
    fs::remove_dir_all(local).unwrap();
}

#[test]
#[ignore = "wymaga serwerów SFTP i FTP z danymi testowymi na pętli lokalnej"]
fn loopback_servers_join_folders() {
    for (protocol, variable) in [(NetworkProtocol::Sftp, "AMIGAFM_TEST_SFTP_FS"), (NetworkProtocol::Ftp, "AMIGAFM_TEST_FTP_FS")] {
        let resource = loopback_resource(protocol);
        let server = PathBuf::from(std::env::var_os(variable).unwrap()).join("laczenie");
        let remote = RemoteLocation {
            original_resource: resource.clone(), resource, path: "/".into(), sftp_privilege_mode: SftpPrivilegeMode::Normal,
        };
        check_joined_server_folders(&remote, &server, Path::new("/laczenie"));
    }
}

#[test]
#[ignore = "wymaga odizolowanego serwera SSH z symulacją sudo"]
fn sudo_sftp_joins_folders_in_every_direction() {
    let fixture = SudoTransferFixture::new("laczenie sudo");
    let counted = fixture.server_target.parent().unwrap().join("Liczone").join("głębiej 'x'");
    fs::create_dir_all(&counted).unwrap();
    fs::write(counted.join("a b"), b"123").unwrap();
    fs::write(counted.join("c"), b"45").unwrap();
    let canceled = AtomicBool::new(false);
    let counts = summarize_sudo_path_with_cancel(&fixture.remote, Path::new("/sudo-tests/laczenie sudo/Liczone"), &canceled).unwrap();
    assert_eq!((counts.files, counts.directories, counts.bytes), (2, 2, 5));
    let missing = summarize_sudo_path_with_cancel(&fixture.remote, Path::new("/sudo-tests/laczenie sudo/Brak"), &canceled);
    assert_eq!(missing.err().unwrap().kind(), io::ErrorKind::NotFound);
    check_joined_server_folders(&fixture.remote, fixture.server_target.parent().unwrap(), Path::new("/sudo-tests/laczenie sudo"));
}

#[test]
fn a_server_conflict_describes_both_versions_and_a_skip_changes_nothing() {
    let server = FtpFixture::new(true);
    server.files.lock().unwrap().insert("plan.txt".into(), b"old".to_vec());
    let local = unique_temp_file_path("AmigaFmTests", "server-conflict").unwrap();
    fs::write(&local, b"newer").unwrap();
    let mut client = connect_remote_client(&server.resource).unwrap();
    let (mut progress, events) = transfer_merge::tests::reporter(&[ConflictChoice::Skip]);
    progress.local_transfer_source = Some(local.clone());
    let counts = summarize_path(&local).unwrap();
    let result = unsafe {
        copy_local_to_remote_with_client(&mut client, &local, Path::new("/plan.txt"), counts, &mut progress)
    };
    assert!(result.unwrap() == OperationResult::Skipped);
    assert_eq!(server.files.lock().unwrap()["plan.txt"], b"old");
    let details = events.try_iter().find_map(|event| match event {
        ProgressEvent::Conflict { backup: ConflictBackup::Server, details, can_keep_both: false, .. } => Some(details),
        _ => None,
    }).expect("expected a server conflict");
    assert!(details[0].starts_with("Źródło, 5 B, "), "{details:?}");
    assert!(details[1].starts_with("Na serwerze, 3 B, 1 stycznia 2020"), "{details:?}");

    let remote = RemoteLocation {
        original_resource: server.resource.clone(), resource: server.resource.clone(), path: "/".into(),
        sftp_privilege_mode: SftpPrivilegeMode::Normal,
    };
    let place = transfer_merge::Place::Remote(&remote, None);
    for target in ["/plan.txt", "/plan.txt/plan.txt"] {
        let (result, _) = join_folders(place, place, true, Path::new("/plan.txt"), Path::new(target), &Mutex::default(), &[]);
        assert!(result.err().unwrap().to_string().starts_with("Nie można kopiować ani przenosić pozycji na nią samą"));
    }
    fs::remove_file(local).unwrap();
}

#[test]
fn joining_does_not_overwrite_a_file_hidden_by_the_ftp_server() {
    let local = unique_temp_file_path("AmigaFmTests", "ftp-hidden").unwrap();
    fs::create_dir(&local).unwrap();
    fs::write(local.join(".htaccess"), b"newer").unwrap();
    for (supports_size, choice, expected) in [
        (true, ConflictChoice::Skip, &b"old"[..]), (true, ConflictChoice::Replace, b"newer"), (false, ConflictChoice::Replace, b"old"),
    ] {
        let server = FtpFixture::new(supports_size);
        server.files.lock().unwrap().insert(".htaccess".into(), b"old".to_vec());
        let remote = server.location();
        let choices = [ConflictChoice::Merge, choice];
        let (result, _) = join_folders(transfer_merge::Place::Local, transfer_merge::Place::Remote(&remote, None), false,
            &local, Path::new("/"), &Mutex::default(), &choices);
        assert_eq!(result.is_ok(), supports_size, "{:?}", result.err());
        if let Err(error) = result {
            assert!(error.to_string().contains("czy „.htaccess” już istnieje"), "{error}");
        }
        assert_eq!(server.files.lock().unwrap()[".htaccess"], expected);
    }
    fs::remove_dir_all(local).unwrap();
}

#[test]
fn joining_lists_each_ftp_folder_once() {
    use transfer_merge::Place;
    let local = unique_temp_file_path("AmigaFmTests", "ftp-listings").unwrap();
    fs::create_dir(&local).unwrap();
    for n in 0..20 {
        fs::write(local.join(format!("{n}")), b"12345").unwrap();
    }
    let server = FtpFixture::new(true);
    let remote = server.location();
    let place = Place::Remote(&remote, None);
    let (result, _) = join_folders(Place::Local, place, false, &local, Path::new("/"), &Mutex::default(), &[ConflictChoice::Merge]);
    assert!(result.is_ok());
    assert_eq!((server.files.lock().unwrap().len(), server.count("LIST")), (20, 1));

    // Every step of a move between a server and a disk, except the removal of the folder.
    fs::remove_dir_all(&local).unwrap();
    fs::create_dir(&local).unwrap();
    let state = Mutex::default();
    let (mut progress, _events) = transfer_merge::tests::reporter(&[ConflictChoice::Merge]);
    let counts = ItemCounts { files: 20, directories: 1, bytes: 100 };
    let result = transfer_merge::Job { source: place, destination: Place::Local, move_mode: false, state: &state }
        .run(Path::new("/"), &local, counts, &mut progress, &mut |source, destination, counts, progress| {
            let before = transfer_io::MoveSourceSnapshot::capture_remote(&remote, source, &mut progress.connections, &progress.cancel_flag)?;
            let result = unsafe { copy_remote_to_local_with_sftp_fallback(&remote, None, source, destination, counts, progress) }?;
            finish_remote_move_from_copy(&remote, source, destination, &before, progress)?;
            Ok(result)
        });
    assert!(result.is_ok());
    assert_eq!((server.files.lock().unwrap().len(), server.count("LIST")), (0, 2));
    assert_eq!(fs::read_dir(&local).unwrap().count(), 20);
    fs::remove_dir_all(local).unwrap();
}

#[test]
fn sudo_counts_come_from_one_complete_answer() {
    let path = Path::new("/dane");
    let counts = parse_sudo_counts(path, "D 0\nF 10\nJ 0\nF 5\nAMIGAFM_END\n").unwrap();
    assert_eq!((counts.files, counts.directories, counts.bytes), (3, 1, 15));
    assert!(parse_sudo_counts(path, "D 0\nF 10\n").is_err());
    assert!(parse_sudo_counts(path, "find: refused\nAMIGAFM_END").is_err());
    assert_eq!(parse_sudo_counts(path, "M 0\nAMIGAFM_END").err().unwrap().kind(), io::ErrorKind::NotFound);
}

#[test]
fn ftp_upload_is_confirmed_without_listing_the_folder_when_the_server_reports_size() {
    for (supports_size, listings) in [(true, 0), (false, 1)] {
        let server = FtpFixture::new(supports_size);
        let mut client = connect_remote_client(&server.resource).unwrap();
        let metadata = RemoteMetadata { size: 5, ..Default::default() };
        let sent = client.create_file(Path::new("/plik.bin"), &metadata, Box::new(&b"12345"[..])).unwrap();
        assert_eq!((sent, server.count("SIZE"), server.count("LIST")), (5, 1, listings));
        client.disconnect();
    }
}

#[test]
fn ftp_move_source_reads_each_folder_listing_once() {
    let server = FtpFixture::new(true);
    for name in ["a", "b", "c"] {
        server.files.lock().unwrap().insert(name.into(), name.into());
    }
    let location = server.location();
    let source = transfer_io::RemoteMoveSource::capture(&location, Path::new("/"), &mut Default::default(), &AtomicBool::new(false)).unwrap();
    assert_eq!(server.count("LIST"), 1);
    server.files.lock().unwrap().insert("c".into(), b"longer".to_vec());
    assert!(source != transfer_io::RemoteMoveSource::capture(&location, Path::new("/"), &mut Default::default(), &AtomicBool::new(false)).unwrap());
}

#[test]
fn transfer_reuses_the_connection_and_replaces_a_dropped_one() {
    let server = FtpFixture::new(true);
    let location = server.location();
    let folder = unique_temp_file_path("AmigaFmTests", "reused-connection").unwrap();
    fs::create_dir(&folder).unwrap();
    let (mut progress, summary) = network_transfer_progress(None, 5);
    let upload = |name: &str, progress: &mut ProgressReporter| {
        let local = folder.join(name);
        fs::write(&local, b"12345").unwrap();
        unsafe {
            copy_local_to_remote_with_sftp_fallback(
                &location, None, &local, &remote_child_path(Path::new("/"), name), summary, progress,
            )
        }
    };
    for name in ["a", "b", "c"] {
        assert!(upload(name, &mut progress).unwrap() == OperationResult::Done);
    }
    let received = folder.join("odebrany");
    let copied = unsafe {
        copy_remote_to_local_with_sftp_fallback(
            &location, None, Path::new("/a"), &received, summary, &mut progress,
        )
    };
    assert!(copied.unwrap() == OperationResult::Done);
    assert_eq!(fs::read(&received).unwrap(), b"12345");
    assert_eq!(server.count("USER"), 1);

    server.drop_connections();
    assert!(upload("d", &mut progress).unwrap() == OperationResult::Done);
    assert_eq!(server.count("USER"), 2);

    progress.cancel_flag.store(true, Ordering::Relaxed);
    assert!(upload("e", &mut progress).unwrap() == OperationResult::Canceled);
    progress.cancel_flag.store(false, Ordering::Relaxed);
    assert!(upload("e", &mut progress).unwrap() == OperationResult::Done);
    assert_eq!(server.count("USER"), 3);

    progress.finish("", String::new(), WorkerOutcome::Success);
    // Only the canceled step says goodbye. An idle session is simply closed.
    assert_eq!(server.count("QUIT"), 1);
    assert_eq!(server.files.lock().unwrap().len(), 5);
    fs::remove_dir_all(folder).unwrap();
}

#[test]
fn canceled_server_deletion_stops_between_files_and_keeps_what_was_removed() {
    let server = FtpFixture::new(true);
    let targets = ["a", "b", "c"].map(|name| {
        server.files.lock().unwrap().insert(name.into(), name.into());
        (remote_child_path(Path::new("/"), name), Some(EntryKind::File))
    });
    let mut deleted = PermanentDeletion::default();
    let mut delete = |cancel: &AtomicBool| {
        let result = remote_delete_targets_with_sftp_fallback(&server.location(), None, &targets, &mut deleted, cancel);
        (result, deleted.clone())
    };
    let (result, partial) = delete(&server.removed);
    assert!(is_canceled_io_error(&result.unwrap_err()));
    assert!(partial.changed && !partial.uncertain);
    assert_eq!(partial.removed, HashSet::from([targets[0].0.clone()]));
    assert_eq!(server.files.lock().unwrap().len(), 2);
    let (result, complete) = delete(&AtomicBool::new(false));
    result.unwrap();
    assert_eq!(complete.removed.len(), 3);
    assert_eq!(server.count("DELE"), 3);
}

#[test]
fn canceled_server_rename_changes_nothing_after_connecting() {
    let server = FtpFixture::new(true);
    server.files.lock().unwrap().insert("a".into(), b"a".to_vec());
    let rename = |canceled| remote_rename(
        &server.location(), Path::new("/a"), Path::new("/b"), &AtomicBool::new(canceled),
    );
    assert!(is_canceled_io_error(&rename(true).unwrap_err()));
    assert_eq!((server.count("USER"), server.count("RNFR")), (1, 0));
    rename(false).unwrap();
    assert!(server.files.lock().unwrap().contains_key("b"));
}

#[test]
fn opening_a_remote_file_does_not_list_it_as_a_folder() {
    let server = FtpFixture::new(true);
    server.files.lock().unwrap().insert("plik.txt".into(), b"tresc".to_vec());
    let found = inspect_remote_target(&server.location(), Path::new("/plik.txt"), false).unwrap();
    assert!(!found.directory);
    assert_eq!(server.count("LIST"), 1);

    let folder = unique_temp_file_path("AmigaFmTests", "remote-open").unwrap();
    fs::create_dir(&folder).unwrap();
    let staged = folder.join("plik.txt");
    let (mut progress, _) = network_transfer_progress(None, 0);
    download_remote_application_payload(
        &server.location(), found.client, Path::new("/plik.txt"), &staged, &staged,
        &AtomicBool::new(false), &mut progress,
    ).unwrap();
    assert_eq!(fs::read(&staged).unwrap(), b"tresc");
    assert_eq!(server.count("USER"), 1);
    fs::remove_dir_all(folder).unwrap();
}

#[test]
fn a_file_check_that_cannot_log_in_connects_only_once() {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let remote = NetworkResource {
        host: server.local_addr().unwrap().to_string(),
        protocol: NetworkProtocol::Ftp,
        ..Default::default()
    }.as_remote_location().unwrap();
    server.set_nonblocking(true).unwrap();
    let done = Arc::new(AtomicBool::new(false));
    let stop = done.clone();
    let fixture = thread::spawn(move || {
        let mut connections = 0;
        loop {
            // Read the flag first, so that a connection made before it is still counted.
            let last = stop.load(Ordering::Acquire);
            while server.accept().is_ok() {
                connections += 1;
            }
            if last {
                return connections;
            }
            thread::sleep(Duration::from_millis(5));
        }
    });
    assert!(inspect_remote_target(&remote, Path::new("/plik.txt"), false).is_err());
    done.store(true, Ordering::Release);
    assert_eq!(fixture.join().unwrap(), 1);
}

// Answers each request with the given status and body, then returns the request lines.
pub(super) fn webdav_replies(replies: Vec<(&'static str, String)>) -> (NetworkResource, thread::JoinHandle<Vec<String>>) {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let host = format!("http://{}", server.local_addr().unwrap());
    let fixture = thread::spawn(move || {
        replies.into_iter().map(|(status, body)| {
            let (mut socket, _) = server.accept().unwrap();
            let mut reader = BufReader::new(socket.try_clone().unwrap());
            let mut request = String::new();
            reader.read_line(&mut request).unwrap();
            let (mut line, mut size) = (String::new(), 0);
            while reader.read_line(&mut line).unwrap() > 2 {
                if let Some((name, value)) = line.split_once(':') && name.eq_ignore_ascii_case("content-length") {
                    size = value.trim().parse().unwrap();
                }
                line.clear();
            }
            reader.read_exact(&mut vec![0; size]).unwrap();
            write!(socket, "HTTP/1.1 {status}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n{body}", body.len()).unwrap();
            request.trim_end().trim_end_matches(" HTTP/1.1").to_owned()
        }).collect()
    });
    (NetworkResource { host, protocol: NetworkProtocol::WebDav, ..Default::default() }, fixture)
}

// Serves one unchanged document and returns the login sent with each request.
pub(super) fn requests_with_login(count: usize) -> (NetworkResource, thread::JoinHandle<Vec<String>>) {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let host = format!("http://{}", server.local_addr().unwrap());
    let fixture = thread::spawn(move || {
        (0..count).map(|_| {
            let (mut socket, _) = server.accept().unwrap();
            let mut reader = BufReader::new(socket.try_clone().unwrap());
            let (mut line, mut login) = (String::new(), String::new());
            while reader.read_line(&mut line).unwrap() > 2 {
                if let Some((_, value)) = line.split_once("Basic ") {
                    login = value.trim().to_owned();
                }
                line.clear();
            }
            let _ = write!(socket, "HTTP/1.1 200 OK\r\nETag: \"1\"\r\nContent-Length: 1\r\nConnection: close\r\n\r\nx");
            login
        }).collect()
    });
    (NetworkResource { host, protocol: NetworkProtocol::WebDav, ..Default::default() }, fixture)
}

pub(super) fn webdav_listing(href: &str) -> (&'static str, String) {
    ("207 Multi-Status", format!(
        "<?xml version=\"1.0\"?><D:multistatus xmlns:D=\"DAV:\"><D:response><D:href>{href}</D:href><D:propstat><D:prop><D:getcontentlength>5</D:getcontentlength></D:prop><D:status>HTTP/1.1 200 OK</D:status></D:propstat></D:response></D:multistatus>"
    ))
}

#[test]
fn server_refusals_and_lost_connections_name_the_reason() {
    let shown = |mut resource: NetworkResource, username: &str| {
        resource.username = username.to_owned();
        let error = read_remote_entries(&resource.as_remote_location().unwrap()).err().unwrap();
        error_text::for_display(error.to_string())
    };
    for (status, username, reason) in [
        ("401 Unauthorized", "jan", "nie przyjął nazwy użytkownika lub hasła"),
        ("401 Unauthorized", "", "wymaga zalogowania"),
        ("403 Forbidden", "jan", "odmówił dostępu do tego"),
    ] {
        let (resource, server) = webdav_replies(vec![(status, String::new()), (status, String::new())]);
        let text = shown(resource, username);
        assert!(text.contains(reason), "{text}");
        assert_eq!(server.join().unwrap(), ["PROPFIND /", "PROPFIND /"]);
    }

    let closed = TcpListener::bind("127.0.0.1:0").unwrap().local_addr().unwrap();
    for protocol in [NetworkProtocol::WebDav, NetworkProtocol::Ftp, NetworkProtocol::Sftp, NetworkProtocol::Http] {
        let text = shown(NetworkResource { host: closed.to_string(), protocol, ..Default::default() }, "jan");
        assert!(text.starts_with("Nie udało się połączyć z serwerem. "), "{}: {text}", protocol.label());
        assert!(!text.contains("error") && !text.contains("url"), "{text}");
    }

    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let host = server.local_addr().unwrap().to_string();
    let fixture = thread::spawn(move || {
        let (mut socket, _) = server.accept().unwrap();
        let mut reader = BufReader::new(socket.try_clone().unwrap());
        for answer in ["220 ready", "331 password", "530 Login incorrect."] {
            write!(socket, "{answer}\r\n").unwrap();
            let _ = reader.read_line(&mut String::new());
        }
    });
    let text = shown(NetworkResource { host, protocol: NetworkProtocol::Ftp, ..Default::default() }, "jan");
    assert_eq!(text, "Logowanie nie powiodło się. Sprawdź nazwę użytkownika i hasło. Odpowiedź serwera: Login incorrect.");
    fixture.join().unwrap();
}

#[test]
fn closing_the_program_mentions_only_unsent_webdav_changes() {
    assert_eq!(exit_question(&[]), ["Czy zamknąć program?"]);
    let lines = exit_question(&["plan.docx".to_owned(), "b.txt".to_owned()]);
    assert!(lines[1].contains("plan.docx, b.txt") && lines.len() == 3);
}

#[test]
fn webdav_file_is_not_a_folder_even_when_its_listing_succeeds() {
    let (resource, server) = webdav_replies(vec![webdav_listing("/plik.txt")]);
    let remote = resource.as_remote_location().unwrap();
    assert!(!inspect_remote_target(&remote, Path::new("/plik.txt"), false).unwrap().directory);
    assert_eq!(server.join().unwrap(), ["PROPFIND /plik.txt"]);
}

#[test]
fn http_listing_rejects_a_recording_before_reading_its_body() {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let address = server.local_addr().unwrap();
    let fixture = thread::spawn(move || {
        let (mut socket, _) = server.accept().unwrap();
        let mut reader = BufReader::new(socket.try_clone().unwrap());
        let mut line = String::new();
        while reader.read_line(&mut line).unwrap() > 2 {
            line.clear();
        }
        // The body never comes, so reading it would only end with an error.
        write!(socket, "HTTP/1.1 200 OK\r\nContent-Type: audio/mpeg\r\nContent-Length: 1000\r\n\r\n").unwrap();
    });
    let mut session = HttpSession::new(NetworkResource {
        host: format!("http://{address}"),
        protocol: NetworkProtocol::Http,
        anonymous: true,
        ..Default::default()
    }).unwrap();
    let error = session.list_dir(Path::new("/nagranie.mp3")).unwrap_err();
    assert!(error.to_string().contains("nie zwrócił listingu HTML"), "{error}");
    fixture.join().unwrap();
}

fn round_trip_to_loopback(protocol: NetworkProtocol) {
    let resource = loopback_resource(protocol);
    let mut client = connect_remote_client(&resource).expect("connect to loopback fixture");
    let folder = unique_temp_file_path("AmigaFmTests", "network-round-trip").unwrap();
    fs::create_dir(&folder).unwrap();
    let local = folder.join("wejście.bin");
    let received = folder.join("wynik.bin");
    let server_folder = Path::new("/próby transferu");
    let remote = remote_child_path(server_folder, "Zażółć próbę.bin");
    let renamed = remote_child_path(server_folder, "Zmieniony plik.bin");
    let first = vec![19; 128 * 1024];
    let mut replacement = vec![31; 5 * 1024 * 1024];
    replacement[4 * 1024 * 1024..].fill(42);

    client
        .create_dir(server_folder)
        .expect("create remote folder");
    fs::write(&local, &first).unwrap();
    let (mut progress, summary) = network_transfer_progress(None, first.len() as u64);
    assert!(matches!(
        unsafe {
            copy_local_to_remote_with_client(&mut client, &local, &remote, summary, &mut progress)
        }
        .expect("copy original to remote"),
        OperationResult::Done
    ));
    assert!(client.list_dir(server_folder).unwrap().iter().any(|entry| {
        entry.name() == "Zażółć próbę.bin" && entry.metadata().size == first.len() as u64
    }));

    fs::write(&local, &replacement).unwrap();
    let (mut progress, summary) =
        network_transfer_progress(Some(ConflictChoice::Replace), replacement.len() as u64);
    assert!(matches!(
        unsafe {
            copy_local_to_remote_with_client(&mut client, &local, &remote, summary, &mut progress)
        }
        .expect("replace remote target"),
        OperationResult::Done
    ));

    let (mut progress, summary) = network_transfer_progress(None, replacement.len() as u64);
    assert!(matches!(
        unsafe { move_remote_with_client(&mut client, &remote, &renamed, summary, &mut progress) }
            .expect("move on server"),
        OperationResult::Done
    ));
    assert!(!client.exists(&remote).unwrap());

    fs::write(&received, &first).unwrap();
    let (mut progress, summary) =
        network_transfer_progress(Some(ConflictChoice::Replace), replacement.len() as u64);
    assert!(matches!(
        unsafe {
            copy_remote_to_local_with_client(
                &mut client,
                &renamed,
                &received,
                summary,
                &mut progress,
            )
        }
        .expect("copy from remote and replace local target"),
        OperationResult::Done
    ));
    assert_eq!(fs::read(&received).unwrap(), replacement);
    assert_eq!(client.list_dir(server_folder).unwrap().len(), 1);
    client.remove_file(&renamed).unwrap();
    client.remove_dir(server_folder).unwrap();
    client.disconnect();
    fs::remove_dir_all(folder).unwrap();
}

#[test]
#[ignore = "wymaga serwera FTP z danymi testowymi na pętli lokalnej"]
fn loopback_ftp_round_trip() {
    round_trip_to_loopback(NetworkProtocol::Ftp);
}

#[test]
#[ignore = "wymaga serwera FTP z podporządkowanym katalogiem na pętli lokalnej"]
fn loopback_ftp_keeps_source_and_previous_target_on_short_or_unconfirmed_upload() {
    let share = PathBuf::from(std::env::var_os("AMIGAFM_TEST_FTP_FS").expect("FTP fixture folder"));
    assert_eq!(share.file_name().unwrap(), "FTP");
    let name = "Próba niepełnego zapisu.txt";
    let target = remote_child_path(Path::new("/"), name);
    let server_file = share.join(name);
    let old_data = b"zawartosc sprzed operacji";
    let new_data = b"nowa zawartosc testowa";
    let local = unique_temp_file_path("AmigaFmTests", "ftp-confirmation").unwrap();
    fs::write(&local, new_data).unwrap();
    fs::write(&server_file, old_data).unwrap();

    for marker in [".truncate-next-upload", ".silence-next-ack"] {
        let marker_path = share.join(marker);
        fs::write(&marker_path, b"").unwrap();
        let mut client = connect_remote_client(&loopback_resource(NetworkProtocol::Ftp)).unwrap();
        let (mut progress, summary) =
            network_transfer_progress(Some(ConflictChoice::Replace), new_data.len() as u64);
        let start = Instant::now();
        let result = unsafe {
            copy_local_to_remote_with_client(&mut client, &local, &target, summary, &mut progress)
        };
        let Err(error) = result else { panic!("FTP accepted an unconfirmed upload"); };
        if marker == ".truncate-next-upload" {
            assert_eq!(error.kind(), io::ErrorKind::InvalidData);
            assert!(error.to_string().contains("Kopia jest niepełna"));
        } else {
            assert!(start.elapsed() >= FTP_IO_TIMEOUT.saturating_sub(Duration::from_secs(2)));
            assert!(start.elapsed() < FTP_IO_TIMEOUT + Duration::from_secs(12));
        }
        client.disconnect();
        assert_eq!(fs::read(&server_file).unwrap(), old_data);
        assert_eq!(fs::read(&local).unwrap(), new_data);
        assert!(!marker_path.exists());
        assert!(!fs::read_dir(&share).unwrap().any(|entry| {
            entry.unwrap().file_name().to_string_lossy().starts_with("amigafm-transfer-")
        }));
    }

    fs::remove_file(local).unwrap();
    fs::remove_file(server_file).unwrap();
}

#[test]
#[ignore = "wymaga serwera SSH z poleceniami powłoki na pętli lokalnej"]
fn loopback_ssh_command_survives_silence_and_an_idle_session_stays_usable() {
    let resource = loopback_resource(NetworkProtocol::Sftp);
    let pause = SSH_IDLE_LIMIT + Duration::from_secs(3);
    let command = format!("sleep {}; echo ok", pause.as_secs());
    let (code, output) =
        exec_long_remote_command(&resource, &command, &AtomicBool::new(false)).unwrap();
    assert_eq!((code, output.trim()), (0, "ok"));

    let (code, output) = exec_long_remote_command(&resource, "printf 'a b\\n'; echo \"żółć O'Brian\"; exit 3", &AtomicBool::new(false)).unwrap();
    assert_eq!((code, output.as_str()), (3, "a b\nżółć O'Brian\n"));

    let error = exec_remote_command(&resource, &command).unwrap_err();
    assert_eq!(error.kind(), io::ErrorKind::ConnectionAborted);
    assert!(!is_sftp_retry_error(&error));

    let mut client = connect_remote_client(&resource).unwrap();
    for wait in [pause, Duration::ZERO] {
        assert_eq!(client.exec("echo ok").unwrap().1.trim(), "ok");
        assert!(client.stat(Path::new("/")).unwrap().is_dir());
        thread::sleep(wait);
    }
    client.disconnect();
}

#[test]
#[ignore = "wymaga serwera SSH z poleceniami powłoki na pętli lokalnej"]
fn loopback_ssh_canceling_a_long_command_returns_at_once() {
    let resource = loopback_resource(NetworkProtocol::Sftp);
    let cancel = Arc::new(AtomicBool::new(false));
    let press = cancel.clone();
    let start = Instant::now();
    thread::spawn(move || {
        thread::sleep(Duration::from_secs(2));
        press.store(true, Ordering::Relaxed);
    });
    let error = exec_long_remote_command(&resource, "sleep 30", &cancel).unwrap_err();
    assert!(is_canceled_io_error(&error) && !is_sftp_retry_error(&error));
    assert!(start.elapsed() < Duration::from_secs(3), "{:?}", start.elapsed());

    // A quick command that began just before cancellation still gives its answer.
    let quick = exec_until_canceled(None, &resource, "sleep 1; echo ok".into(), &cancel, SSH_CANCEL_GRACE);
    assert_eq!(quick.ok().unwrap().1.unwrap().1.trim(), "ok");

    let start = Instant::now();
    let running = exec_until_canceled(None, &resource, "sleep 6; echo ok".into(), &cancel, SSH_CLEANUP_GRACE).err().unwrap();
    assert!(start.elapsed() < SSH_CLEANUP_GRACE + Duration::from_secs(1));
    // The command itself runs to its end, so cleaning up can wait for it.
    assert_eq!(running.recv().unwrap().1.unwrap().1.trim(), "ok");
}

#[test]
#[ignore = "wymaga serwera SSH z poleceniami powłoki na pętli lokalnej"]
fn loopback_ssh_lost_connection_ends_a_long_command_soon() {
    let mut resource = loopback_resource(NetworkProtocol::Sftp);
    let server = resource.host.clone();
    let listener = std::net::TcpListener::bind("127.0.0.1:0").unwrap();
    resource.host = listener.local_addr().unwrap().to_string();
    // Longer than the limit, so the session lives until then only thanks to the pulse.
    let cut = Instant::now() + SSH_IDLE_LIMIT + SSH_PULSE;
    thread::spawn(move || {
        let client = listener.accept().unwrap().0;
        let server = TcpStream::connect(server).unwrap();
        let pass = |mut from: TcpStream, mut to: TcpStream| {
            thread::spawn(move || {
                let mut buffer = [0; 16 * 1024];
                while let Ok(count) = from.read(&mut buffer) {
                    // Both ends stay open and hear nothing more, like after a dropped network.
                    if count == 0 || Instant::now() >= cut { break; }
                    to.write_all(&buffer[..count]).unwrap();
                }
                thread::sleep(Duration::from_secs(60));
            });
        };
        pass(client.try_clone().unwrap(), server.try_clone().unwrap());
        pass(server, client);
    });
    let error = exec_long_remote_command(&resource, "sleep 40", &AtomicBool::new(false)).unwrap_err();
    assert_eq!(error.kind(), io::ErrorKind::ConnectionAborted);
    let late = Instant::now().checked_duration_since(cut).expect("the connection was given up too early");
    assert!(late < SSH_IDLE_LIMIT + SSH_PULSE, "{late:?}");
}

#[test]
#[ignore = "wymaga serwera SFTP z danymi testowymi na pętli lokalnej"]
fn loopback_sftp_round_trip() {
    round_trip_to_loopback(NetworkProtocol::Sftp);
}

#[test]
#[ignore = "wymaga odizolowanego zapisywalnego serwera SFTP ze spowolnionymi zapisami"]
fn loopback_sftp_cancel_keeps_partial_upload_out_of_the_destination() {
    interrupted_loopback_upload(SftpInterruption::Cancel);
}

#[test]
#[ignore = "wymaga testowego serwera SFTP umożliwiającego zerwanie połączenia podczas zapisu"]
fn loopback_sftp_disconnect_preserves_source_and_accepts_a_retry() {
    interrupted_loopback_upload(SftpInterruption::Disconnect);
}

#[test]
#[ignore = "wymaga odizolowanego zapisywalnego serwera SFTP ze spowolnionymi zapisami"]
fn loopback_sftp_conflict_created_during_upload_is_not_overwritten() {
    interrupted_loopback_upload(SftpInterruption::Collision);
}

#[derive(Clone, Copy)]
enum SftpInterruption {
    Cancel,
    Disconnect,
    Collision,
}

fn interrupted_loopback_upload(interruption: SftpInterruption) {
    const SIZE: usize = 8 * 1024 * 1024;
    let resource = loopback_resource(NetworkProtocol::Sftp);
    let mut client = connect_remote_client(&resource).unwrap();
    let fixture =
        PathBuf::from(std::env::var_os("AMIGAFM_TEST_SFTP_FS").expect("SFTP fixture folder"));
    assert_eq!(fixture.file_name().unwrap(), "SFTP");
    assert!(
        fixture
            .parent()
            .unwrap()
            .file_name()
            .unwrap()
            .to_string_lossy()
            .starts_with("run-")
    );
    let local = unique_temp_file_path("AmigaFmTests", "interrupted-upload").unwrap();
    fs::create_dir(&local).unwrap();
    let file = local.join("źródło.bin");
    fs::write(&file, vec![23; SIZE]).unwrap();
    let remote_folder = match interruption {
        SftpInterruption::Cancel => "próba anulowania",
        SftpInterruption::Disconnect => "próba zerwania",
        SftpInterruption::Collision => "próba równoległego zapisu",
    };
    let remote_root = remote_child_path(Path::new("/"), remote_folder);
    client.create_dir(&remote_root).unwrap();
    let target = remote_child_path(&remote_root, "docelowy folder");
    let target_on_server = fixture.join(remote_folder).join("docelowy folder");
    let competing_file = target_on_server.join("równoległy zapis.bin");
    let disconnect_marker = fixture.parent().unwrap().join("disconnect-sftp-upload");
    let (mut progress, _) = network_transfer_progress(None, SIZE as u64);
    let cancel = progress.cancel_flag.clone();
    let normal_destination = target_on_server.clone();
    let observer = thread::spawn(move || {
        let parent = normal_destination.parent().unwrap();
        let deadline = Instant::now() + Duration::from_secs(8);
        while Instant::now() < deadline {
            let paths = fs::read_dir(parent).unwrap();
            for entry in paths.flatten() {
                let path = entry.path();
                let file = path.join("źródło.bin");
                if let Ok(metadata) = fs::metadata(&file)
                    && ((SIZE / 2) as u64..SIZE as u64).contains(&metadata.len())
                {
                    let published_early = normal_destination.try_exists().unwrap();
                    match interruption {
                        SftpInterruption::Cancel => cancel.store(true, Ordering::Relaxed),
                        SftpInterruption::Disconnect => fs::write(&disconnect_marker, []).unwrap(),
                        SftpInterruption::Collision => {
                            fs::create_dir(&normal_destination).unwrap();
                            fs::write(&competing_file, b"other writer").unwrap();
                        }
                    }
                    return Some((published_early, metadata.len()));
                }
            }
            thread::sleep(Duration::from_millis(5));
        }
        cancel.store(true, Ordering::Relaxed);
        None
    });
    let outcome = unsafe {
        copy_local_to_remote_with_client(
            &mut client,
            &local,
            &target,
            summarize_path(&local).unwrap(),
            &mut progress,
        )
    };
    let (published_early, written) = observer
        .join()
        .unwrap()
        .expect("observed bytes on the server before signaling cancel");
    assert!(
        !published_early,
        "the destination was visible before the transfer finished ({written} bytes)"
    );
    assert_eq!(fs::metadata(&file).unwrap().len(), SIZE as u64);
    let (retry_choice, count_after_retry) = match interruption {
        SftpInterruption::Cancel => {
            assert!(matches!(outcome.unwrap(), OperationResult::Canceled));
            assert!(!client.exists(&target).unwrap());
            assert!(client.list_dir(&remote_root).unwrap().is_empty());
            (None, 1)
        }
        SftpInterruption::Disconnect => {
            assert!(outcome.is_err());
            assert_eq!(progress.remote_staging_paths.len(), 1);
            client.disconnect();
            client = connect_remote_client(&resource).unwrap();
            assert!(!client.exists(&target).unwrap());
            let entries = client.list_dir(&remote_root).unwrap();
            assert_eq!(entries.len(), 1);
            assert_eq!(
                remote_shell_path(entries[0].path()),
                progress.remote_staging_paths[0]
            );
            (None, 2)
        }
        SftpInterruption::Collision => {
            let Err(error) = outcome else {
                panic!("a new destination must stop publication")
            };
            assert_eq!(error.kind(), io::ErrorKind::AlreadyExists);
            assert_eq!(client.list_dir(&remote_root).unwrap().len(), 1);
            let (mut skip, _) = network_transfer_progress(Some(ConflictChoice::Skip), SIZE as u64);
            assert!(matches!(
                unsafe {
                    copy_local_to_remote_with_client(
                        &mut client,
                        &local,
                        &target,
                        summarize_path(&local).unwrap(),
                        &mut skip,
                    )
                }
                .unwrap(),
                OperationResult::Skipped
            ));
            assert_eq!(
                fs::read(target_on_server.join("równoległy zapis.bin")).unwrap(),
                b"other writer"
            );
            // The folder of the other writer is joined, not replaced.
            let location = RemoteLocation {
                resource: resource.clone(), original_resource: resource.clone(), path: target.clone(),
                sftp_privilege_mode: SftpPrivilegeMode::Normal,
            };
            let (joined, _) = join_folders(transfer_merge::Place::Local, transfer_merge::Place::Remote(&location, None), false,
                &local, &target, &Mutex::default(), &[ConflictChoice::Merge]);
            assert!(matches!(joined.unwrap(), transfer_merge::Outcome::Joined(transfer_merge::Joined::Complete)));
            assert_eq!(fs::read(target_on_server.join("równoległy zapis.bin")).unwrap(), b"other writer");
            assert_eq!(fs::read(target_on_server.join("źródło.bin")).unwrap(), fs::read(&file).unwrap());
            remove_existing_remote_with_client(&mut client, &target).unwrap();
            (None, 1)
        }
    };

    let (mut retry, _) = network_transfer_progress(retry_choice, SIZE as u64);
    assert!(matches!(
        unsafe {
            copy_local_to_remote_with_client(
                &mut client,
                &local,
                &target,
                summarize_path(&local).unwrap(),
                &mut retry,
            )
        }
        .unwrap(),
        OperationResult::Done
    ));
    assert_eq!(
        fs::read(target_on_server.join("źródło.bin")).unwrap(),
        fs::read(&file).unwrap()
    );
    assert_eq!(
        client.list_dir(&remote_root).unwrap().len(),
        count_after_retry
    );
    remove_existing_remote_with_client(&mut client, &remote_root).unwrap();
    client.disconnect();
    fs::remove_dir_all(local).unwrap();
}

#[test]
#[ignore = "wymaga zapisywalnego serwera NFSv3 w pamięci na pętli lokalnej"]
fn loopback_nfs_round_trip() {
    round_trip_to_loopback(NetworkProtocol::Nfs);
}

#[test]
#[ignore = "wymaga specjalnego katalogu prób na istniejącym lokalnym udziale SMB"]
fn loopback_smb_round_trip() {
    let folder = PathBuf::from(std::env::var_os("AMIGAFM_TEST_SMB").expect("local SMB fixture"));
    let fixture_name = folder.file_name().unwrap().to_string_lossy();
    assert!(fixture_name.starts_with("run-"));
    assert!(folder.is_dir());
    let directory = folder.to_str().unwrap().strip_prefix("C:\\").unwrap();
    let resource = NetworkResource {
        host: "127.0.0.1".into(),
        protocol: NetworkProtocol::Smb,
        default_directory: format!("C$/{}/SMB", directory.replace('\\', "/")),
        ..Default::default()
    };
    let smb = resource.smb_filesystem_path().unwrap();
    assert!(smb.is_dir());
    let source = folder.join("Wejście SMB.bin");
    let target = smb.join("Zażółć plik.bin");
    let returned = folder.join("Wynik SMB.bin");
    let data = b"Dane testowe SMB".repeat(32_768);
    let bytes = data.len() as u64;
    fs::write(&source, &data).unwrap();
    let (mut progress, _) = network_transfer_progress(None, bytes);
    assert!(matches!(
        unsafe { copy_item(&source, &target, target.parent().unwrap(), summarize_path(&source).unwrap(), &mut progress) }.unwrap().0,
        OperationResult::Done,
    ));
    let entries = read_filesystem_entries(&smb, false, &AtomicBool::new(false)).unwrap();
    assert!(
        entries
            .iter()
            .any(|entry| entry.path.as_deref() == Some(target.as_path()))
    );

    fs::write(&returned, b"poprzednia zawartosc").unwrap();
    let (mut progress, summary) = network_transfer_progress(Some(ConflictChoice::Replace), bytes);
    assert!(matches!(
        unsafe { move_item(&target, &returned, summary, &mut progress, None) }.unwrap(),
        OperationResult::Done,
    ));
    assert!(!target.try_exists().unwrap());
    assert_eq!(fs::read(&returned).unwrap(), data);
    assert!(source.try_exists().unwrap());
    fs::remove_file(source).unwrap();
    fs::remove_file(returned).unwrap();
}

#[test]
#[ignore = "wymaga odrębnych serwerów FTP i SFTP na pętli lokalnej"]
fn loopback_copy_between_sftp_and_ftp() {
    let root = PathBuf::from("/");
    let source = remote_child_path(&root, "Źródło.bin");
    let target = remote_child_path(&root, "Cel.bin");
    let source_resource = loopback_resource(NetworkProtocol::Sftp);
    let target_resource = loopback_resource(NetworkProtocol::Ftp);
    let location = |resource: &NetworkResource| RemoteLocation {
        resource: resource.clone(),
        original_resource: resource.clone(),
        path: root.clone(),
        sftp_privilege_mode: SftpPrivilegeMode::Normal,
    };
    let source_location = location(&source_resource);
    let target_location = location(&target_resource);
    let mut source_client = connect_remote_client(&source_resource).unwrap();
    let mut target_client = connect_remote_client(&target_resource).unwrap();
    let data = b"Dane do przeslania miedzy dwoma serwerami".repeat(16_384);
    let size = data.len() as u64;
    let metadata = RemoteMetadata {
        size,
        ..Default::default()
    };
    assert_eq!(
        source_client
            .create_file(&source, &metadata, Box::new(io::Cursor::new(data.clone())))
            .unwrap(),
        size
    );

    let (mut progress, summary) = network_transfer_progress(None, size);
    let result = unsafe {
        copy_remote_to_remote_with_sftp_fallback(
            &source_location,
            &target_location,
            None,
            None,
            &source,
            &target,
            summary,
            &mut progress,
        )
    }
    .unwrap();
    assert!(matches!(result, OperationResult::Done));
    assert!(source_client.exists(&source).unwrap());

    let folder = unique_temp_file_path("AmigaFmTests", "network-bridge").unwrap();
    fs::create_dir(&folder).unwrap();
    let downloaded = folder.join("wynik.bin");
    assert_eq!(
        target_client
            .download_to(&target, Box::new(fs::File::create(&downloaded).unwrap()))
            .unwrap(),
        size
    );
    assert_eq!(fs::read(&downloaded).unwrap(), data);
    source_client.remove_file(&source).unwrap();
    target_client.remove_file(&target).unwrap();
    source_client.disconnect();
    target_client.disconnect();
    fs::remove_dir_all(folder).unwrap();
}

#[test]
#[ignore = "wymaga serwera SFTP na pętli lokalnej"]
fn remote_clipboard_download_preserves_the_original_and_stages_the_expected_name() {
    let resource = loopback_resource(NetworkProtocol::Sftp);
    let location = RemoteLocation {
        resource: resource.clone(),
        original_resource: resource.clone(),
        path: PathBuf::from("/"),
        sftp_privilege_mode: SftpPrivilegeMode::Normal,
    };
    let name = "Schowek Ż %20.txt";
    let source = remote_child_path(Path::new("/"), name);
    let data = b"fixture data for the clipboard";
    let mut client = connect_remote_client(&resource).unwrap();
    let metadata = RemoteMetadata { size: data.len() as u64, ..Default::default() };
    client.create_file(&source, &metadata, Box::new(io::Cursor::new(data))).unwrap();

    let staging = RemoteClipboardStaging::new(std::slice::from_ref(&source)).unwrap();
    let destination = &staging.paths[0];
    let (mut progress, summary) = network_transfer_progress(None, data.len() as u64);
    let copied = unsafe {
        copy_remote_to_local_with_sftp_fallback(&location, None, &source, destination, summary, &mut progress)
    }.unwrap();
    assert!(copied == OperationResult::Done);
    assert_eq!(destination.file_name().unwrap(), name);
    assert_eq!(fs::read(destination).unwrap(), data);
    assert!(client.exists(&source).unwrap());

    let directory = staging.directory.clone();
    drop(staging);
    assert!(!directory.exists());
    client.remove_file(&source).unwrap();
    client.disconnect();
}

#[test]
#[ignore = "wymaga serwera SFTP na pętli lokalnej"]
fn loopback_remote_move_source_records_nested_changes() {
    let resource = loopback_resource(NetworkProtocol::Sftp);
    let source = remote_child_path(Path::new("/"), "Stan przenoszonego folderu");
    let child = remote_child_path(&source, "Plik źródłowy.bin");
    let location = RemoteLocation {
        resource: resource.clone(),
        original_resource: resource.clone(),
        path: PathBuf::from("/"),
        sftp_privilege_mode: SftpPrivilegeMode::Normal,
    };
    let mut client = connect_remote_client(&resource).unwrap();
    client.create_dir(&source).unwrap();
    let write = |client: &mut RemoteClient, data: &'static [u8]| {
        let metadata = RemoteMetadata { size: data.len() as u64, ..Default::default() };
        client.create_file(&child, &metadata, Box::new(io::Cursor::new(data))).unwrap();
    };
    write(&mut client, b"pierwotne dane");
    let before = transfer_io::RemoteMoveSource::capture(&location, &source, &mut Default::default(), &AtomicBool::new(false)).unwrap();
    assert!(transfer_io::RemoteMoveSource::capture(&location, &source, &mut Default::default(), &AtomicBool::new(false)).unwrap() == before);
    write(&mut client, b"zmieniona i dluzsza zawartosc");
    assert!(transfer_io::RemoteMoveSource::capture(&location, &source, &mut Default::default(), &AtomicBool::new(false)).unwrap() != before);
    client.remove_file(&child).unwrap();
    client.remove_dir(&source).unwrap();
    client.disconnect();
}

#[test]
#[ignore = "wymaga serwera SFTP na pętli lokalnej, który pozwala tworzyć dowiązania"]
fn loopback_sftp_copy_follows_file_links_and_refuses_folder_links() {
    let resource = loopback_resource(NetworkProtocol::Sftp);
    let server = PathBuf::from(std::env::var_os("AMIGAFM_TEST_SFTP_FS").unwrap()).join("dowiązania");
    fs::create_dir_all(server.join("folder")).unwrap();
    fs::write(server.join("plik.txt"), b"tresc").unwrap();
    std::os::windows::fs::symlink_file("plik.txt", server.join("do pliku")).unwrap();
    std::os::windows::fs::symlink_dir("folder", server.join("do folderu")).unwrap();
    std::os::windows::fs::symlink_file("brak", server.join("uszkodzone")).unwrap();
    let local = unique_temp_file_path("AmigaFmTests", "sftp-links").unwrap();
    fs::create_dir(&local).unwrap();
    let mut client = connect_remote_client(&resource).unwrap();
    for (name, expected) in [
        ("plik.txt", None),
        ("do pliku", None),
        ("do folderu", Some(io::ErrorKind::Unsupported)),
        ("uszkodzone", Some(io::ErrorKind::InvalidData)),
    ] {
        let source = remote_child_path(Path::new("/dowiązania"), name);
        let (mut progress, summary) = network_transfer_progress(None, 5);
        let result = unsafe {
            copy_remote_to_local_with_client(&mut client, &source, &local.join(name), summary, &mut progress)
        };
        assert_eq!(result.as_ref().err().map(io::Error::kind), expected, "{name}");
        if expected.is_none() {
            assert_eq!(fs::read(local.join(name)).unwrap(), b"tresc");
        }
    }
    client.disconnect();
    fs::remove_dir_all(local).unwrap();
    fs::remove_dir_all(server).unwrap();
}

#[test]
#[ignore = "wymaga odizolowanych serwerów FTP i SFTP na pętli lokalnej"]
fn loopback_remote_move_removes_a_verified_nested_source_after_copy() {
    for protocol in [NetworkProtocol::Ftp, NetworkProtocol::Sftp] {
        let resource = loopback_resource(protocol);
        let source = remote_child_path(Path::new("/"), "Zweryfikowany folder źródłowy");
        let nested = remote_child_path(&source, "Podfolder");
        let incoming = remote_child_path(&nested, "Próba %20.bin");
        let location = RemoteLocation {
            resource: resource.clone(),
            original_resource: resource.clone(),
            path: PathBuf::from("/"),
            sftp_privilege_mode: SftpPrivilegeMode::Normal,
        };
        let mut client = connect_remote_client(&resource).unwrap();
        let payload = b"verified source folder";
        client.create_dir(&source).unwrap();
        client.create_dir(&nested).unwrap();
        let metadata = RemoteMetadata { size: payload.len() as u64, ..Default::default() };
        client.create_file(&incoming, &metadata, Box::new(&payload[..])).unwrap();
        let expected = transfer_io::MoveSourceSnapshot::capture(Some(&location), &source).unwrap();
        let destination = unique_temp_file_path("AmigaFmTests", "verified-remote-move").unwrap();
        let (mut progress, _) = network_transfer_progress(None, payload.len() as u64);

        assert!(matches!(unsafe {
            copy_remote_to_local_with_client(
                &mut client, &source, &destination, ItemCounts::default(), &mut progress,
            )
        }.unwrap(), OperationResult::Done));
        finish_remote_move_from_copy(&location, &source, &destination, &expected, &mut progress).unwrap();
        assert_eq!(fs::read(destination.join("Podfolder/Próba %20.bin")).unwrap(), payload);
        assert!(!client.exists(&source).unwrap());
        assert!(progress.remote_staging_paths.is_empty());
        client.disconnect();
        fs::remove_dir_all(destination).unwrap();
    }
}

#[test]
#[ignore = "wymaga odizolowanego jawnego FTPS oraz lokalnego CA w AMIGAFM_TEST_FTPS_CA"]
fn loopback_ftps_finishes_consecutive_uploads() {
    let resource = loopback_resource(NetworkProtocol::Ftps);
    let address: SocketAddr = resource.host.parse().unwrap();
    let ca_path = std::env::var_os("AMIGAFM_TEST_FTPS_CA").expect("FTPS fixture CA");
    let ca = suppaftp::native_tls::Certificate::from_pem(&fs::read(ca_path).unwrap()).unwrap();
    let connector = suppaftp::native_tls::TlsConnector::builder()
        .disable_built_in_roots(true)
        .add_root_certificate(ca)
        .build()
        .unwrap();
    let mut connection = suppaftp::NativeTlsFtpStream::connect_timeout(address, FTP_IO_TIMEOUT)
        .unwrap()
        .passive_stream_builder(connect_ftp_data_socket)
        .into_secure(
            suppaftp::NativeTlsConnector::from(connector),
            &address.ip().to_string(),
        )
        .unwrap();
    set_ftp_socket_timeout(connection.get_ref()).unwrap();
    connection.login(&resource.username, &resource.password).unwrap();
    connection.transfer_type(suppaftp::types::FileType::Binary).unwrap();

    let name = "Próba zamknięcia FTPS.bin";
    for size in [128 * 1024, 5 * 1024 * 1024] {
        let data = (0..size).map(|offset| (offset % 251) as u8).collect::<Vec<_>>();
        let count = send_ftp_payload(&mut connection, Path::new(name), &data[..], size as u64)
            .expect("FTPS confirmed the upload");
        assert_eq!(count, size as u64);
        let mut received = Vec::new();
        let mut stream = connection.retr_as_stream(name).unwrap();
        stream.read_to_end(&mut received).unwrap();
        connection.finalize_retr_stream(stream).unwrap();
        assert_eq!(received, data);
    }
    connection.rm(name).unwrap();
    connection.quit().unwrap();
}

#[test]
#[ignore = "wymaga serwera FTPS z niezaufanym certyfikatem na pętli lokalnej"]
fn loopback_ftps_rejects_untrusted_certificate() {
    let resource = loopback_resource(NetworkProtocol::Ftps);
    let address: SocketAddr = resource.host.parse().unwrap();
    assert!(probe_ftps("127.0.0.1", address.port()));
    let ftp: SocketAddr = loopback_resource(NetworkProtocol::Ftp)
        .host
        .parse()
        .unwrap();
    assert!(!probe_ftps("127.0.0.1", ftp.port()));
    match connect_remote_client(&resource) {
        Ok(_) => panic!("FTPS accepted an untrusted certificate"),
        Err(error) => {
            let message = error.to_string().to_lowercase();
            assert!(
                message.contains("cert") || message.contains("0x80090325"),
                "{error}"
            );
        }
    }
}

#[test]
#[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
fn archive_preview_reads_only_the_requested_item_without_writing_files() {
    let temp = unique_temp_file_path("AmigaFmTests", "archive-text-preview").unwrap();
    let source = temp.join("source");
    let name = "@Żółć.md";
    fs::create_dir_all(source.join("Podfolder")).unwrap();
    fs::write(source.join(name), "Tekst z archiwum").unwrap();
    fs::write(source.join("Pusty.txt"), b"").unwrap();
    fs::write(source.join("Podfolder").join(name), vec![b'Z'; 512 * 1024]).unwrap();
    let cancel = AtomicBool::new(false);
    for (archive_type, extension) in [("-tzip", "zip"), ("-t7z", "7z")] {
        let archive = temp.join(format!("Podgląd.{extension}"));
        let mut command = seven_zip_command().unwrap();
        command.current_dir(&source).args(["a", archive_type, "--"]).arg(&archive)
            .args([name, "Pusty.txt", "Podfolder"]);
        checked_7z_output(command.output().unwrap()).unwrap();
        let before = fs::read(&archive).unwrap();
        assert_eq!(read_7z_item_prefix(&archive, Path::new(name), Some(16), 256, &cancel).unwrap(), b"Tekst z archiwum");
        assert!(read_7z_item_prefix(&archive, Path::new("Pusty.txt"), Some(0), 256, &cancel).unwrap().is_empty());
        let nested = Path::new("Podfolder").join(name);
        assert_eq!(read_7z_item_prefix(&archive, &nested, Some(512 * 1024), 256 * 1024, &cancel).unwrap(), vec![b'Z'; 256 * 1024 + 1]);
        assert!(read_7z_item_prefix(&archive, Path::new("Brak.md"), Some(16), 256, &cancel).is_err());
        let canceled = AtomicBool::new(true);
        assert_eq!(read_7z_item_prefix(&archive, &nested, None, 256, &canceled).unwrap_err().kind(), io::ErrorKind::Interrupted);
        assert_eq!(fs::read(&archive).unwrap(), before);
        assert_eq!(fs::read_dir(&temp).unwrap().count(), if extension == "zip" { 2 } else { 3 });
    }
    fs::remove_dir_all(temp).unwrap();
}

#[test]
#[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
fn archive_folders_are_created_with_exact_paths_and_leave_failed_edits_unchanged() {
    let root = unique_temp_file_path("AmigaFmTests", "archive-folder-update").unwrap();
    let source = root.join("source");
    let parent = Path::new("Rozdział");
    let input = source.join(parent);
    fs::create_dir_all(&input).unwrap();
    fs::write(input.join("Zażółć.txt"), b"keep original bytes").unwrap();
    let cancel = AtomicBool::new(false);
    for extension in ["zip", "7z", "tar", "wim"] {
        let path = root.join(format!("próba.{extension}"));
        let archive = ArchiveLocation::root(path.clone());
        add_files_to_archive(&archive, std::slice::from_ref(&input), &source, &cancel).unwrap();
        archive_edit::create_archive_folder(&archive, "@Folder w korzeniu", &cancel).unwrap();
        let archive = ArchiveLocation { archive_path: path.clone(), inside_path: parent.to_owned() };
        archive_edit::create_archive_folder(&archive, "Pusta Łódź", &cancel).unwrap();
        let items = parse_archive_list(&path).unwrap();
        assert!(items.iter().any(|item| item.path == Path::new("@Folder w korzeniu") && item.is_dir));
        assert!(items.iter().any(|item| item.path == Path::new("Rozdział/Pusta Łódź") && item.is_dir));
        assert!(!items.iter().any(|item| item.path == Path::new("Pusta Łódź")));
        assert_eq!(read_7z_item_prefix(&path, Path::new("Rozdział/Zażółć.txt"), Some(19), 128, &cancel).unwrap(),
            b"keep original bytes", "{extension}");
        let bytes = fs::read(&path).unwrap();
        for name in ["PUSTA ŁÓDŹ", "ZAŻÓŁĆ.TXT"] {
            assert_eq!(archive_edit::create_archive_folder(&archive, name, &cancel).err().unwrap().kind(),
                io::ErrorKind::AlreadyExists);
        }
        let stale = ArchiveLocation { archive_path: path.clone(), inside_path: PathBuf::from("Usunięty rodzic") };
        assert!(archive_edit::create_archive_folder(&stale, "Nie powstanie", &cancel).is_err());
        assert_eq!(archive_edit::create_archive_folder(&archive, "Anulowany", &AtomicBool::new(true)).err().unwrap().kind(),
            io::ErrorKind::Interrupted);
        assert_eq!(fs::read(&path).unwrap(), bytes);
    }
    let path = root.join("zmienione.zip");
    let moved = root.join("archiwum użytkownika.zip");
    fs::write(&path, b"original").unwrap();
    assert!(stage_archive_update(&path, &cancel, |original, output| {
        fs::write(output, b"staged")?;
        fs::rename(original.unwrap(), &moved)
    }).is_err());
    assert!(!path.exists());
    assert_eq!(fs::read(&moved).unwrap(), b"original");
    fs::remove_dir_all(root).unwrap();
}

#[test]
#[ignore = "wymaga 7z.exe w PATH, uruchamiany osobno z kompilacją kandydata"]
fn zip_round_trip_uses_staging_and_keeps_unrelated_files() {
    let root = unique_temp_file_path("AmigaFmTests", "zip-round-trip").unwrap();
    let source = root.join("source");
    let extracted = root.join("output");
    fs::create_dir_all(&source).unwrap();
    fs::create_dir_all(&extracted).unwrap();
    let input = source.join("Zażółć.txt");
    fs::write(&input, b"archive test").unwrap();
    fs::write(extracted.join("istniejacy.txt"), b"keep me").unwrap();
    let archive = root.join("sample.zip");
    add_files_to_archive(
        &ArchiveLocation::root(archive.clone()),
        &[input],
        &source,
        &AtomicBool::new(false),
    ).unwrap();
    let rows = read_archive_entries(
        &ArchiveLocation::root(archive.clone()), &archive_listing::Cache::default(), &AtomicBool::new(false),
    ).unwrap();
    let archived_path = rows
        .iter()
        .find(|row| row.name == "Zażółć.txt")
        .and_then(|row| row.path.clone())
        .expect("the listed name must match the Unicode path inside the ZIP");
    let (_response, responses) = mpsc::channel();
    let (events, _receiver) = mpsc::channel();
    let summary = ItemCounts {
        files: 1,
        directories: 0,
        bytes: 12,
    };
    let mut progress = ProgressReporter::new(
        events,
        null_mut(),
        Arc::new(AtomicBool::new(false)),
        "Wypakowywanie",
        summary,
        responses,
    );
    let job = ArchiveExtractJob {
        archive_path: archive,
        items: vec![archived_path],
        destination: extracted.clone(),
    };
    let mut tally = transfer_io::ExtractionTally::default();
    extract_archive_items_to_dir_progress(
        &job,
        ItemCounts::default(),
        summary,
        &mut progress,
        &mut tally,
    )
    .unwrap();
    assert_eq!((tally.saved, tally.skipped), (1, 0));
    assert_eq!(
        fs::read(extracted.join("Zażółć.txt")).unwrap(),
        b"archive test"
    );
    assert_eq!(
        fs::read(extracted.join("istniejacy.txt")).unwrap(),
        b"keep me"
    );
    assert_eq!(fs::read_dir(&extracted).unwrap().count(), 2);
    fs::remove_dir_all(root).unwrap();
}

#[test]
#[ignore = "tworzy 10 000 plików w tymczasowym katalogu testowym"]
fn large_directory_listing_and_search() {
    let root = unique_temp_file_path("AmigaFmTests", "large-directory").unwrap();
    fs::create_dir(&root).unwrap();
    let result = (|| -> io::Result<_> {
        for i in (0..10000).rev() {
            let prefix = if i % 100 == 0 { "hit" } else { "item" };
            fs::File::create(root.join(format!("{prefix}-{i:05}.txt")))?;
        }
        let cancel = AtomicBool::new(false);
        let start = Instant::now();
        let mut rows = read_filesystem_entries(&root, false, &cancel)?;
        PanelSort::default().apply(&mut rows);
        let listing = start.elapsed();
        let search = wide_search::SearchDefinition {
            pattern: "re:^hit-".into(), roots: vec![root.clone()], recursive: true,
        };
        let query = search_pattern::Pattern::filename(&search.pattern)?;
        let start = Instant::now();
        let matches = search.scan(&query, false, &cancel).0;
        eprintln!(
            "10 000 wpisów: odczyt i sortowanie {listing:?}, wyszukanie 100 nazw {:?}",
            start.elapsed()
        );
        Ok((
            rows.len(),
            rows.windows(2).all(|pair| pair[0].name <= pair[1].name),
            matches.len(),
        ))
    })();
    fs::remove_dir_all(&root).unwrap();
    assert_eq!(result.unwrap(), (10000, true, 100));
}

#[test]
fn recursive_search_filters_before_listing_and_observes_cancellation() {
    let root = unique_temp_file_path("AmigaFmTests", "search-fixture").unwrap();
    let nested = root.join("sub");
    fs::create_dir_all(&nested).unwrap();
    let result = (|| -> io::Result<_> {
        fs::write(root.join("tone.wav"), b"12")?;
        fs::write(nested.join("tone.WAV"), b"123456")?;
        fs::write(nested.join("other.txt"), b"x")?;
        let mut search = wide_search::SearchDefinition {
            pattern: r"re:(?i)^tone\.wav$".into(), roots: vec![root.clone()], recursive: false,
        };
        let query = search_pattern::Pattern::filename(&search.pattern)?;
        let cancel = AtomicBool::new(false);
        let here = search.scan(&query, false, &cancel).0.len();
        search.recursive = true;
        let mut matches = search.scan(&query, false, &cancel).0;
        PanelSort {
            by: SortBy::Size,
            descending: true,
            folders_first: false,
        }
        .apply(&mut matches);
        cancel.store(true, Ordering::Relaxed);
        Ok((
            here,
            matches,
            search.scan(&query, false, &cancel).0.len(),
        ))
    })();
    fs::remove_dir_all(&root).unwrap();
    let (here, matches, after_cancel) = result.unwrap();
    assert_eq!((here, matches.len(), after_cancel), (1, 2, 0));
    assert_eq!(
        (matches[0].size_bytes, matches[1].size_bytes),
        (Some(6), Some(2))
    );

    let mut panel = PanelModel::new("Lewy", PanelLocation::Filesystem(root.clone()), root.clone(), false).unwrap();
    panel.begin_search(wide_search::SearchDefinition {
        pattern: "tone".into(), roots: vec![root.clone()], recursive: true,
    }, search_pattern::Pattern::filename("tone").unwrap());
    let options = ViewOptions { announce_collection_folder: true, ..ViewOptions::default() };
    let folder = panel.result_folder(&matches[0], options);
    assert_eq!(folder, Some(root.join("sub").as_path()));
    let path_label = format!("folder {}", root.join("sub").display());
    assert!(matches[0].accessible_label(true, options, folder).contains(&path_label));
    assert!(matches[0].visual_label(false, options, folder).contains(&path_label));
    assert_eq!(panel.result_folder(&matches[1], options), Some(root.as_path()));
    assert!(panel.result_folder(&matches[0], ViewOptions::default()).is_none());
    panel.search_state = None;
    assert!(panel.result_folder(&matches[0], options).is_none());
}

#[test]
fn http_to_webdav_reports_both_legs_and_commits_the_file_once() {
    const SIZE: usize = 2 * 1024 * 1024 + 1;
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let addr = server.local_addr().unwrap();
    let fixture = thread::spawn(move || {
        let mut uploaded_path = None;
        for connection in server.incoming() {
            let mut socket = connection.unwrap();
            socket
                .set_read_timeout(Some(Duration::from_secs(8)))
                .unwrap();
            let mut input = BufReader::new(socket.try_clone().unwrap());
            let mut line = String::new();
            input.read_line(&mut line).unwrap();
            let mut request = line.split_whitespace();
            let method = request.next().unwrap().to_string();
            let path = request.next().unwrap().to_string();
            let mut length = 0;
            let mut destination = None;
            let mut overwrite = None;
            loop {
                line.clear();
                if input.read_line(&mut line).unwrap() == 0 || line == "\r\n" {
                    break;
                }
                if let Some((key, value)) = line.split_once(':') {
                    if key.eq_ignore_ascii_case("content-length") {
                        length = value.trim().parse::<usize>().unwrap();
                    } else if key.eq_ignore_ascii_case("destination") {
                        destination = Some(value.trim().to_string());
                    } else if key.eq_ignore_ascii_case("overwrite") {
                        overwrite = Some(value.trim().to_string());
                    }
                }
            }
            match method.as_str() {
                "HEAD" | "GET" => {
                    if path != "/source.bin" {
                        assert_eq!(method, "HEAD");
                        assert_eq!(uploaded_path.as_deref(), Some(path.as_str()));
                    }
                    write!(
                        socket,
                        "HTTP/1.1 200 OK\r\nContent-Length: {SIZE}\r\nConnection: close\r\n\r\n"
                    )
                    .unwrap();
                    if method == "GET" {
                        socket.write_all(&vec![19; SIZE]).unwrap();
                    }
                }
                "PUT" => {
                    assert!(uploaded_path.is_none());
                    assert!(path.starts_with("/amigafm-transfer-") && path.ends_with(".part"));
                    assert_eq!(length, SIZE);
                    let mut data = vec![0; SIZE];
                    input.read_exact(&mut data).unwrap();
                    assert!(data.iter().all(|n| *n == 19));
                    uploaded_path = Some(path);
                    socket.write_all(b"HTTP/1.1 201 Created\r\nContent-Length: 0\r\nConnection: close\r\n\r\n").unwrap();
                }
                "MOVE" => {
                    assert_eq!(uploaded_path.as_deref(), Some(path.as_str()));
                    assert_eq!(destination, Some(format!("http://{addr}/target.bin")));
                    assert_eq!(overwrite.as_deref(), Some("F"));
                    socket.write_all(b"HTTP/1.1 201 Created\r\nContent-Length: 0\r\nConnection: close\r\n\r\n").unwrap();
                    return;
                }
                _ => {
                    socket.write_all(b"HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n").unwrap();
                }
            }
        }
    });
    let mut resource = NetworkResource {
        host: format!("http://{addr}"),
        protocol: NetworkProtocol::Http,
        anonymous: true,
        ..Default::default()
    };
    let mut source = connect_remote_client(&resource).unwrap();
    resource.protocol = NetworkProtocol::WebDav;
    let mut target = connect_remote_client(&resource).unwrap();
    let total = ItemCounts {
        bytes: SIZE as u64,
        files: 1,
        directories: 0,
    };
    let (sender, events) = mpsc::channel();
    let (_answer, answers) = mpsc::channel();
    let mut reporter = ProgressReporter::new(
        sender,
        null_mut(),
        Arc::new(AtomicBool::new(false)),
        "kopiowanie",
        total,
        answers,
    );
    let result = unsafe {
        copy_remote_to_remote_with_clients(
            &mut source,
            &mut target,
            Path::new("/source.bin"),
            Path::new("/target.bin"),
            total,
            &mut reporter,
        )
    }
    .unwrap();
    assert!(matches!(result, OperationResult::Done));
    fixture.join().unwrap();
    assert_eq!(
        (reporter.processed.files, reporter.processed.bytes),
        (1, SIZE as u64)
    );
    reporter.force_update();
    let milestones: Vec<_> = events
        .try_iter()
        .filter_map(|ev| match ev {
            ProgressEvent::Measured(_, value) => value,
            _ => None,
        })
        .collect();
    assert!(
        milestones.windows(2).all(|pair| pair[0] <= pair[1]),
        "{milestones:?}"
    );
    assert!(
        milestones.iter().any(|v| (1..50).contains(v)),
        "{milestones:?}"
    );
    assert!(
        milestones.iter().any(|v| (51..100).contains(v)),
        "{milestones:?}"
    );
    assert_eq!(milestones.last(), Some(&100));
}

#[test]
fn webdav_checks_the_size_of_the_staged_file_after_put_succeeds() {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let address = server.local_addr().unwrap();
    let fixture = thread::spawn(move || {
        for (expected, response) in [
            ("PUT", "201 Created\r\nContent-Length: 0"),
            ("HEAD", "200 OK\r\nContent-Length: 3"),
        ] {
            let (mut socket, _) = server.accept().unwrap();
            socket.set_read_timeout(Some(Duration::from_secs(8))).unwrap();
            let mut reader = BufReader::new(socket.try_clone().unwrap());
            let mut line = String::new();
            reader.read_line(&mut line).unwrap();
            assert_eq!(line, format!("{expected} /staged.bin HTTP/1.1\r\n"));
            loop {
                line.clear();
                if reader.read_line(&mut line).unwrap() == 0 || line == "\r\n" {
                    break;
                }
            }
            if expected == "PUT" {
                let mut data = [0; 5];
                reader.read_exact(&mut data).unwrap();
                assert_eq!(&data, b"12345");
            }
            write!(socket, "HTTP/1.1 {response}\r\nConnection: close\r\n\r\n").unwrap();
        }
    });
    let session = HttpSession::new(NetworkResource {
        host: format!("http://{address}"),
        protocol: NetworkProtocol::WebDav,
        anonymous: true,
        ..Default::default()
    }).unwrap();
    let result = session.put(Path::new("/staged.bin"), 5, Box::new(&b"12345"[..]));
    let error = result.unwrap_err();
    assert_eq!(error.kind(), io::ErrorKind::InvalidData);
    assert!(error.to_string().contains("WebDAV zapisał 3 z 5 bajtów"));
    fixture.join().unwrap();
}

#[test]
fn webdav_refuses_a_late_conflict_and_reports_a_partial_move_as_failure() {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let address = server.local_addr().unwrap();
    let fixture = thread::spawn(move || {
        for status in ["412 Precondition Failed", "207 Multi-Status", "202 Accepted"] {
            let (mut socket, _) = server.accept().unwrap();
            socket
                .set_read_timeout(Some(Duration::from_secs(8)))
                .unwrap();
            let mut reader = BufReader::new(socket.try_clone().unwrap());
            let mut request = String::new();
            loop {
                let mut line = String::new();
                if reader.read_line(&mut line).unwrap() == 0 || line == "\r\n" {
                    break;
                }
                request.push_str(&line);
            }
            let request = request.to_ascii_lowercase();
            assert!(request.starts_with("move /staged.bin http/1.1\r\n"));
            assert!(request.contains("\r\noverwrite: f\r\n"));
            assert!(request.contains(&format!("\r\ndestination: http://{address}/target.bin\r\n")));
            write!(
                socket,
                "HTTP/1.1 {status}\r\nContent-Length: 0\r\nConnection: close\r\n\r\n"
            )
            .unwrap();
        }
    });
    let session = HttpSession::new(NetworkResource {
        host: format!("http://{address}"),
        protocol: NetworkProtocol::WebDav,
        anonymous: true,
        ..Default::default()
    })
    .unwrap();
    let publish =
        || session.move_without_overwrite(Path::new("/staged.bin"), Path::new("/target.bin"));
    assert_eq!(publish().unwrap_err().kind(), io::ErrorKind::AlreadyExists);
    assert!(
        publish()
            .unwrap_err()
            .to_string()
            .contains("częściowy wynik")
    );
    assert!(publish().unwrap_err().to_string().contains("nie potwierdził przeniesienia"));
    fixture.join().unwrap();
}

#[test]
fn webdav_undo_uses_the_recorded_strong_version_and_refuses_a_late_conflict() {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let address = server.local_addr().unwrap();
    let fixture = thread::spawn(move || {
        for (method, path, status, tag) in [
            ("HEAD", "/old%2520.txt", "200 OK", Some("\"v1\"")),
            ("MOVE", "/old%2520.txt", "201 Created", None),
            ("HEAD", "/new%2520.txt", "200 OK", Some("\"v1\"")),
            ("MOVE", "/new%2520.txt", "412 Precondition Failed", None),
            ("MOVE", "/new%2520.txt", "204 No Content", None),
        ] {
            let (mut socket, _) = server.accept().unwrap();
            socket.set_read_timeout(Some(Duration::from_secs(8))).unwrap();
            let mut reader = BufReader::new(socket.try_clone().unwrap());
            let mut request = String::new();
            loop {
                let mut line = String::new();
                if reader.read_line(&mut line).unwrap() == 0 || line == "\r\n" {
                    break;
                }
                request.push_str(&line);
            }
            assert!(request.starts_with(&format!("{method} {path} HTTP/1.1\r\n")));
            if method == "MOVE" {
                let request = request.to_ascii_lowercase();
                let destination = if path.starts_with("/old") { "/new%2520.txt" } else { "/old%2520.txt" };
                assert!(request.contains(&format!("\r\ndestination: http://{address}{destination}\r\n")));
                assert!(request.contains("\r\noverwrite: f\r\n"));
                assert!(request.contains("\r\nif-match: \"v1\"\r\n"));
            }
            write!(socket, "HTTP/1.1 {status}\r\nContent-Length: 0\r\nConnection: close\r\n").unwrap();
            if let Some(tag) = tag {
                write!(socket, "ETag: {tag}\r\n").unwrap();
            }
            write!(socket, "\r\n").unwrap();
        }
    });
    let resource = NetworkResource {
        host: format!("http://{address}"),
        protocol: NetworkProtocol::WebDav,
        anonymous: true,
        ..Default::default()
    };
    let session = HttpSession::new(resource.clone()).unwrap();
    let (mut progress, _) = network_transfer_progress(None, 0);
    let receipt = file_undo::WebDavRelocation::apply(
        &session, &resource, Path::new("/old%20.txt"), Path::new("/new%20.txt"), &progress.cancel_flag,
    ).unwrap().expect("matching strong validators are sufficient to retain the undo");
    let file_undo::UndoStep::WebDav(step) = receipt else { panic!("expected server relocation"); };
    let error = step.restore(&mut progress).err().unwrap();
    assert_eq!(error.kind(), io::ErrorKind::AlreadyExists);
    assert!(error.to_string().contains("/old%20.txt"));
    assert!(matches!(step.restore(&mut progress).unwrap(), OperationResult::Done));
    fixture.join().unwrap();
}

#[test]
fn webdav_distinguishes_confirmed_delete_from_pending_partial_and_lost_responses() {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let address = server.local_addr().unwrap();
    let fixture = thread::spawn(move || {
        for (request_path, status) in [
            ("/folder/plik%2520.bin", Some("204 No Content")),
            ("/folder/", Some("202 Accepted")),
            ("/folder/", Some("207 Multi-Status")),
            ("/folder/", Some("403 Forbidden")),
            ("/folder/", None),
        ] {
            let (mut socket, _) = server.accept().unwrap();
            socket.set_read_timeout(Some(Duration::from_secs(8))).unwrap();
            let mut reader = BufReader::new(socket.try_clone().unwrap());
            let mut line = String::new();
            reader.read_line(&mut line).unwrap();
            assert_eq!(line, format!("DELETE {request_path} HTTP/1.1\r\n"));
            loop {
                line.clear();
                if reader.read_line(&mut line).unwrap() == 0 || line == "\r\n" {
                    break;
                }
            }
            if let Some(status) = status {
                write!(socket, "HTTP/1.1 {status}\r\nContent-Length: 0\r\nConnection: close\r\n\r\n").unwrap();
            }
        }
    });
    let session = HttpSession::new(NetworkResource {
        host: format!("http://{address}"),
        protocol: NetworkProtocol::WebDav,
        anonymous: true,
        ..Default::default()
    }).unwrap();
    session.remove_webdav_item(Path::new("/folder/plik%20.bin"), false).unwrap();
    let delete_folder = || session.remove_webdav_item(Path::new("/folder"), true).unwrap_err();
    assert!(delete_folder().to_string().contains("jeszcze nie potwierdził"));
    assert!(delete_folder().to_string().contains("częściowy wynik"));
    assert_eq!(delete_folder().kind(), io::ErrorKind::PermissionDenied);
    let error = delete_folder();
    fixture.join().unwrap();

    let (mut progress, _) = network_transfer_progress(None, 0);
    let destination = Path::new("zapisana kopia");
    let incomplete = incomplete_remote_move(destination, &mut progress, error);
    assert_eq!(progress.partial_move_destination.as_deref(), Some(destination));
    assert!(incomplete.to_string().contains("Nie potwierdzono usunięcia źródła"));
    let denied = incomplete_remote_move(destination, &mut progress, io::Error::from(io::ErrorKind::PermissionDenied));
    let options = ProgressDialogOptions::file_transfer();
    assert!(!options.closes_for_sftp_retry(&WorkerOutcome::Error(denied.to_string())));
}

#[test]
fn interrupted_remote_download_preserves_an_existing_windows_file() {
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let addr = server.local_addr().unwrap();
    server.set_nonblocking(true).unwrap();
    let fixture = thread::spawn(move || {
        let deadline = Instant::now() + Duration::from_secs(8);
        while Instant::now() < deadline {
            let mut socket = match server.accept() {
                Ok((socket, _)) => socket,
                Err(error) if error.kind() == io::ErrorKind::WouldBlock => {
                    thread::sleep(Duration::from_millis(5));
                    continue;
                }
                Err(error) => panic!("test server failed: {error}"),
            };
            // Winsock can inherit nonblocking mode from the listener.
            socket.set_nonblocking(false).unwrap();
            socket
                .set_read_timeout(Some(Duration::from_secs(8)))
                .unwrap();
            let mut input = BufReader::new(socket.try_clone().unwrap());
            let mut first_line = String::new();
            input.read_line(&mut first_line).unwrap();
            let mut header = String::new();
            loop {
                header.clear();
                if input.read_line(&mut header).unwrap() == 0 || header == "\r\n" {
                    break;
                }
            }
            socket
                .write_all(b"HTTP/1.1 200 OK\r\nContent-Length: 8192\r\nConnection: close\r\n\r\n")
                .unwrap();
            if first_line.starts_with("GET ") {
                socket.write_all(b"partial payload").unwrap();
                return true;
            }
        }
        false
    });
    let resource = NetworkResource {
        host: format!("http://{addr}"),
        protocol: NetworkProtocol::Http,
        anonymous: true,
        ..Default::default()
    };
    let folder = unique_temp_file_path("AmigaFmTests", "interrupted-http").unwrap();
    fs::create_dir(&folder).unwrap();
    let local = folder.join("plik.bin");
    fs::write(&local, b"zachowaj stara wersje").unwrap();
    let mut source = connect_remote_client(&resource).unwrap();
    let (answer, answers) = mpsc::channel();
    answer.send(ConflictChoice::Replace).unwrap();
    let (sender, _events) = mpsc::channel();
    let total = ItemCounts {
        bytes: 8192,
        files: 1,
        directories: 0,
    };
    let mut reporter = ProgressReporter::new(
        sender,
        null_mut(),
        Arc::new(AtomicBool::new(false)),
        "kopiowanie",
        total,
        answers,
    );
    let result = unsafe {
        copy_remote_to_local_with_client(
            &mut source,
            Path::new("/plik.bin"),
            &local,
            total,
            &mut reporter,
        )
    };
    assert!(result.is_err());
    assert!(fixture.join().unwrap());
    assert_eq!(fs::read(&local).unwrap(), b"zachowaj stara wersje");
    assert_eq!(fs::read_dir(&folder).unwrap().count(), 1);
    fs::remove_dir_all(folder).unwrap();
}

#[test]
fn item_based_progress_and_cancel_follow_the_same_contract() {
    assert!(progress_io::copy_sized(&b"short"[..], io::sink(), 20).is_err());
    assert_eq!(progress_io::copy_sized(&b""[..], io::sink(), 0).unwrap(), 0);
    let total = ItemCounts {
        files: 100,
        ..Default::default()
    };
    assert_eq!(
        progress_io::percent(
            ItemCounts {
                files: 19,
                ..Default::default()
            },
            total
        ),
        Some(19)
    );
    assert_eq!(progress_io::percent(total, ItemCounts::default()), None);
    let (sender, _events) = mpsc::channel();
    let reporter = ProgressReporter::new(
        sender,
        null_mut(),
        Arc::new(AtomicBool::new(true)),
        "kopiowanie",
        total,
        mpsc::channel().1,
    );
    let mut meter = reporter.meter(io::Cursor::new([1u8; 100]));
    assert!(meter.read(&mut [0; 10]).is_err());
    assert_eq!(
        meter.write(&[0; 10]).unwrap_err().kind(),
        io::ErrorKind::Other
    );
}

#[test]
fn transfer_status_starts_with_the_pending_step_and_reports_bytes_before_publication() {
    for options in [ProgressDialogOptions::file_transfer(), ProgressDialogOptions::preparation()] {
        assert!(options.details_on_request && options.defer_open && options.auto_close_on_cancel);
    }
    let (mut progress, _) = network_transfer_progress(None, 100);
    progress.report_saved_counts = true;
    let file = Path::new("Dokumenty").join("Łódź.mp3");
    progress.update("Sprawdzam foldery źródłowe i docelowe.", None, None);
    progress.last_sent = Instant::now();
    progress.update("Otwieram plik źródłowy.", Some(&file), None);
    assert_eq!(progress.last_lines[0], "Otwieram plik źródłowy.");
    assert!(progress.last_lines[1].contains("Łódź.mp3"));
    assert!(progress.last_lines[1].starts_with("Plik 1 z "));
    assert!(!progress.last_lines.iter().any(|line| line.contains("0 z ") || line.contains("Procent")));
    progress.add_counts(ItemCounts { bytes: 42, ..Default::default() }, "Kopiuję.", Some(&file), None);
    progress.force_update();
    assert!(progress.last_lines.iter().any(|line| line.contains("42%")));
    assert!(!progress.last_lines.iter().any(|line| line.contains("0 z 0")));
    assert_eq!(progress.measurements().saved.files, 0);
}

#[test]
#[ignore = "Tworzy okno postępu wyłącznie na oddzielnym pulpicie testowym"]
fn escape_during_transfer_on_private_desktop() {
    use windows_sys::Win32::System::StationsAndDesktops::{
        CloseDesktop, CreateDesktopW, SetThreadDesktop, DESKTOP_CREATEMENU,
        DESKTOP_CREATEWINDOW, DESKTOP_READOBJECTS, DESKTOP_WRITEOBJECTS,
    };
    use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_ESCAPE;
    use windows_sys::Win32::UI::WindowsAndMessaging::GetDlgItem;
    unsafe {
        let desktop = CreateDesktopW(
            wide(&format!("AmigaTransfer{}", std::process::id())).as_ptr(),
            null(), null(), 0, DESKTOP_CREATEWINDOW | DESKTOP_CREATEMENU
                | DESKTOP_READOBJECTS | DESKTOP_WRITEOBJECTS, null(),
        );
        assert!(!desktop.is_null());
        let id = desktop as usize;
        let result = thread::spawn(move || {
            assert_ne!(SetThreadDesktop(id as _), 0);
            register_class(PROGRESS_DIALOG_CLASS, Some(progress_dialog_proc)).unwrap();
            let owner = CreateWindowExW(
                0, wide("STATIC").as_ptr(), wide("Test").as_ptr(), WS_OVERLAPPEDWINDOW,
                0, 0, 400, 200, null_mut(), null_mut(), GetModuleHandleW(null()), null_mut(),
            );
            assert!(!owner.is_null());
            ShowWindow(owner, SW_SHOW);
            SetFocus(owner);
            for early in [true, false] {
                let root = owner as usize;
                let result = run_progress_dialog(
                    owner, "Przenoszenie", vec!["Plik 1 z 15".into()], None,
                    ProgressDialogOptions::file_transfer(), move |hwnd, sender, flag, _| {
                        if !early { thread::sleep(Duration::from_millis(950)); }
                        let target = if early { root as HWND } else { GetDlgItem(hwnd, ID_DIALOG_CANCEL) };
                        PostMessageW(target, WM_KEYDOWN, VK_ESCAPE as usize, 1);
                        let start = Instant::now();
                        while !flag.load(Ordering::Acquire) && start.elapsed() < Duration::from_secs(2) {
                            thread::sleep(Duration::from_millis(10));
                        }
                        let outcome = if flag.load(Ordering::Acquire) {
                            WorkerOutcome::Canceled
                        } else { WorkerOutcome::Success };
                        let _ = sender.send(ProgressEvent::Finished {
                            lines: vec!["Wynik".into()], speech: String::new(), outcome,
                        });
                        PostMessageW(hwnd, WM_PROGRESS_EVENT, 0, 0);
                    }
                ).unwrap();
                assert!(result == WorkerOutcome::Canceled);
                assert_eq!(GetFocus(), owner);
            }
            DestroyWindow(owner);
        }).join();
        assert_ne!(CloseDesktop(desktop), 0);
        result.unwrap();
    }
}
