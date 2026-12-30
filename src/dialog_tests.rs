use super::*;
use windows_sys::Win32::System::Threading::GetCurrentThreadId;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_ESCAPE, VK_RETURN, VK_UP};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    BM_CLICK, CB_SHOWDROPDOWN, EnumThreadWindows, GUITHREADINFO, GetDlgItem, GetGUIThreadInfo,
    GetParent, GetWindow, GW_CHILD, GW_HWNDNEXT,
    LB_GETTEXT,
};

unsafe extern "system" fn first_window(hwnd: HWND, found: LPARAM) -> i32 {
    *(found as *mut HWND) = hwnd;
    0
}

fn wait_for(what: &str, mut ready: impl FnMut() -> bool) {
    let deadline = Instant::now() + Duration::from_secs(10);
    while !ready() {
        assert!(Instant::now() < deadline, "{what}");
        thread::sleep(Duration::from_millis(10));
    }
}

unsafe fn focus_of(thread: u32) -> HWND {
    let mut info: GUITHREADINFO = std::mem::zeroed();
    info.cbSize = std::mem::size_of::<GUITHREADINFO>() as u32;
    GetGUIThreadInfo(thread, &mut info);
    info.hwndFocus
}

struct Form {
    window: HWND,
    thread: u32,
}

impl Form {
    fn control(&self, id: i32) -> HWND {
        unsafe { GetDlgItem(self.window, id) }
    }

    fn type_into(&self, id: i32, text: &str) {
        unsafe { SetWindowTextW(self.control(id), wide(text).as_ptr()) };
    }

    fn focus_after(&self, id: i32) {
        unsafe { SendMessageW(self.window, WM_DIALOG_NAVIGATE, 0, self.control(id) as LPARAM) };
    }

    fn focus_before(&self, id: i32) {
        unsafe { SendMessageW(self.window, WM_DIALOG_NAVIGATE, 1, self.control(id) as LPARAM) };
    }

    fn press(&self, key: u16) {
        unsafe { PostMessageW(focus_of(self.thread), WM_KEYDOWN, usize::from(key), 1) };
    }

    fn wait_focus(&self, id: i32) {
        wait_for("focus on the expected control", || unsafe { focus_of(self.thread) == self.control(id) });
    }

    fn first_line(&self) -> String {
        unsafe {
            let list = self.control(ID_DIALOG_INFO);
            // The dialog can put a longer line here between asking for the length and the text.
            let mut text = vec![0u16; 4096];
            let length = SendMessageW(list, LB_GETTEXT, 0, text.as_mut_ptr() as LPARAM).max(0) as usize;
            String::from_utf16_lossy(&text[..length])
        }
    }

    fn wait_line(&self, expected: &str) {
        wait_for(expected, || self.first_line().contains(expected));
    }
}

// The next dialog opened by the same thread after this one has closed.
fn next_dialog(earlier: &Form, first_focus: i32) -> Form {
    let mut form = Form { window: null_mut(), thread: earlier.thread };
    wait_for("another dialog", || unsafe {
        EnumThreadWindows(form.thread, Some(first_window), (&mut form.window as *mut HWND) as LPARAM);
        let first = form.control(first_focus);
        form.window != earlier.window && !first.is_null() && focus_of(form.thread) == first
    });
    form
}

// Runs a dialog in its own thread and drives it with the keys its message loop receives.
fn drive<T: Send + 'static>(first_focus: i32, open: impl FnOnce() -> T + Send + 'static, steps: impl FnOnce(&Form)) -> T {
    let (ready, launched) = mpsc::channel();
    let dialog = thread::spawn(move || {
        ready.send(unsafe { GetCurrentThreadId() }).unwrap();
        open()
    });
    let thread = launched.recv().unwrap();
    let mut form = Form { window: null_mut(), thread };
    wait_for("an open dialog", || unsafe {
        EnumThreadWindows(thread, Some(first_window), (&mut form.window as *mut HWND) as LPARAM);
        let first = form.control(first_focus);
        !first.is_null() && focus_of(thread) == first
    });
    steps(&form);
    wait_for("a closed dialog", || dialog.is_finished());
    dialog.join().unwrap()
}

#[test]
fn password_field_hides_the_text_and_says_why_it_asks_again() {
    let accepted = drive(ID_DIALOG_EDIT, || unsafe {
        let _ = register_class(INPUT_DIALOG_CLASS, Some(input_dialog_proc));
        show_password_dialog(null_mut(), "Logowanie", "Hasło:", None, Some("Poprzednie zostało odrzucone."))
    }, |form| {
        assert_ne!(unsafe { SendMessageW(form.control(ID_DIALOG_EDIT), 0x00D2, 0, 0) }, 0); // EM_GETPASSWORDCHAR
        assert_eq!(form.first_line(), "Poprzednie zostało odrzucone.");
        // Enter also confirms from the instructions.
        form.focus_before(ID_DIALOG_EDIT);
        form.wait_focus(ID_DIALOG_INFO);
        form.press(VK_RETURN);
    });
    assert!(accepted.is_some());
}

#[test]
fn permission_boxes_and_typed_mode_describe_the_same_rights() {
    let read_write = [true, true, false, true, false, false, true, false, false];
    assert_eq!(permissions_in_mode("0644"), read_write);
    assert_eq!(permissions_in_mode("4644"), read_write);
    for text in ["", "64", "999", "abc"] {
        assert_eq!(permissions_in_mode(text), [false; 9]);
    }
    assert_eq!(mode_for_permissions(read_write, "755"), "0644");
    assert_eq!(mode_for_permissions(read_write, "4755"), "4644");
    // Clearing the last box must not send chmod 0000.
    assert_eq!(mode_for_permissions([false; 9], ""), "");
    assert_eq!(mode_for_permissions([false; 9], "0400"), "");
    assert_eq!(normalize_unix_mode_input("0000"), Ok(Some("0000".to_owned())));

    let change = drive(ID_DIALOG_INFO, || unsafe {
        let _ = register_class(SFTP_PERMISSIONS_DIALOG_CLASS, Some(sftp_permissions_dialog_proc));
        show_sftp_permissions_dialog(null_mut(), vec!["Opis".to_owned()])
    }, |form| {
        let checked = |id| unsafe { is_button_checked(form.control(id)) };
        let click = |id| unsafe { SendMessageW(form.control(id), BM_CLICK, 0, 0) };
        let mode = || unsafe { read_window_text(form.control(ID_PERM_MODE)) };
        click(ID_PERM_GROUP_WRITE);
        assert_eq!(mode(), "0020");
        click(ID_PERM_GROUP_WRITE);
        assert_eq!(mode(), "");
        form.type_into(ID_PERM_MODE, "4644");
        assert!(checked(ID_PERM_OWNER_READ) && checked(ID_PERM_OWNER_WRITE) && checked(ID_PERM_OTHER_READ));
        assert!(!checked(ID_PERM_OWNER_EXECUTE) && !checked(ID_PERM_GROUP_WRITE));
        click(ID_PERM_GROUP_WRITE);
        assert_eq!(mode(), "4664");
        // Enter on a box would toggle it.
        form.focus_before(ID_PERM_MODE);
        form.wait_focus(ID_DIALOG_INFO);
        form.press(VK_RETURN);
    }).unwrap();
    assert_eq!(change.mode.as_deref(), Some("4664"));
    assert!(change.owner.is_none() && !change.recursive);
}

#[test]
fn archive_form_stays_open_until_its_name_and_password_make_sense() {
    let folder = tempfile::tempdir().unwrap();
    let taken = folder.path().join("Projekt.7z");
    fs::write(&taken, b"previous").unwrap();
    fs::write(folder.path().join("Części.zip.001"), b"part").unwrap();
    assert!(archive_name_error(&taken, false).unwrap().contains("Projekt.7z"));
    assert!(archive_name_error(&folder.path().join("Części.zip"), true).is_some());
    assert!(archive_name_error(&folder.path().join("Wolne.7z"), true).is_none());

    let base = folder.path().to_path_buf();
    let options = drive(ID_ARCHIVE_TYPE, move || unsafe {
        let _ = register_class(ARCHIVE_CREATE_DIALOG_CLASS, Some(archive_create_dialog_proc));
        show_archive_create_dialog(null_mut(), &base, "Projekt.7z", false, None)
    }, |form| {
        // The closed list of formats confirms the form too.
        form.press(VK_RETURN);
        form.wait_line("Nazwa Projekt.7z jest zajęta");
        form.wait_focus(ID_ARCHIVE_NAME);
        form.type_into(ID_ARCHIVE_NAME, "Wolne");
        form.type_into(ID_ARCHIVE_PASSWORD, "x");
        form.press(VK_RETURN);
        form.wait_line("Zaznacz Szyfruj archiwum");
        form.wait_focus(ID_ARCHIVE_ENCRYPTED);
        assert_eq!(unsafe { read_window_text(form.control(ID_ARCHIVE_NAME)) }, "Wolne");
        form.type_into(ID_ARCHIVE_PASSWORD, "");
        unsafe { SendMessageW(form.control(ID_ARCHIVE_ENCRYPTED), BM_CLICK, 0, 0) };
        form.press(VK_RETURN);
        form.wait_line("Podaj hasło");
        form.wait_focus(ID_ARCHIVE_PASSWORD);
        form.type_into(ID_ARCHIVE_PASSWORD, "x");
        form.press(VK_RETURN);
    }).unwrap();
    assert!(options.name == "Wolne" && options.encrypted && !options.password.is_empty());
    assert_eq!(fs::read(&taken).unwrap(), b"previous");
}

#[test]
fn connection_form_handles_enter_an_open_list_and_a_listed_server() {
    let open = |initial: NetworkResource, taken| move || unsafe {
        let _ = register_class(NETWORK_DIALOG_CLASS, Some(network_dialog_proc));
        show_network_connection_dialog(null_mut(), "Test", "Zapisz", Some(initial), taken)
    };
    let listed = NetworkResource { host: "serwer.test".to_owned(), ..Default::default() };
    let taken = vec![listed.stable_key()];
    let saved = drive(ID_NET_PROTOCOL, open(listed.clone(), taken), |form| {
        assert_eq!(unsafe { read_window_text(form.control(ID_DIALOG_OK)) }, "Zapisz");
        let combo = form.control(ID_NET_PROTOCOL);
        let selected = || unsafe { SendMessageW(combo, CB_GETCURSEL, 0, 0) };
        let dropped = || unsafe { SendMessageW(combo, CB_GETDROPPEDSTATE, 0, 0) != 0 };
        let before = selected();
        unsafe { SendMessageW(combo, CB_SHOWDROPDOWN, 1, 0) };
        wait_for("an open list", dropped);
        form.press(VK_UP);
        wait_for("another highlighted type", || selected() != before);
        form.press(VK_ESCAPE);
        wait_for("a closed list", || !dropped());
        wait_for("the previous type", || selected() == before);
        form.press(VK_RETURN);
        form.wait_line("jest już na liście");
        form.wait_focus(ID_NET_HOST);
        form.type_into(ID_NET_HOST, "inny.test");
        form.press(VK_RETURN);
    }).unwrap();
    assert_eq!(saved.host, "inny.test");
    assert!(saved.protocol == listed.protocol);

    let canceled = drive(ID_NET_PROTOCOL, open(listed, Vec::new()), |form| {
        form.focus_after(ID_DIALOG_OK);
        form.wait_focus(ID_DIALOG_CANCEL);
        form.press(VK_RETURN);
    });
    assert!(canceled.is_none());
}

#[test]
fn login_typed_for_a_found_server_is_used_with_its_address() {
    for (protocol, port, secure, address) in [
        (NetworkProtocol::Sftp, 22, false, "nas.local"),
        (NetworkProtocol::Sftp, 2222, false, "nas.local:2222"),
        (NetworkProtocol::Ftp, 2121, false, "nas.local:2121"),
        (NetworkProtocol::Ftps, 990, false, "nas.local"),
        (NetworkProtocol::Ftps, 2121, false, "nas.local:2121"),
        (NetworkProtocol::WebDav, 443, false, "nas.local:443"),
        (NetworkProtocol::WebDav, 80, false, "nas.local"),
        (NetworkProtocol::WebDav, 8080, false, "nas.local:8080"),
        (NetworkProtocol::WebDav, 443, true, "https://nas.local"),
        (NetworkProtocol::WebDav, 5006, true, "https://nas.local:5006"),
        (NetworkProtocol::Smb, 4450, false, "nas.local"),
        (NetworkProtocol::Nfs, 2049, false, "nas.local"),
    ] {
        assert_eq!(discovered_address(protocol, "nas.local", port, secure), address);
    }
    let found = DiscoveredServer {
        host: discovered_address(NetworkProtocol::WebDav, "nas.local", 5006, true),
        resolved_name: Some("nas.local".to_owned()),
        protocol: NetworkProtocol::WebDav,
        default_directory: String::new(),
        detail: None,
    }.to_resource_template();
    let saved = drive(ID_NET_PROTOCOL, move || unsafe {
        let _ = register_class(NETWORK_DIALOG_CLASS, Some(network_dialog_proc));
        show_network_connection_dialog(null_mut(), "Test", "Dodaj", Some(found), Vec::new())
    }, |form| {
        form.type_into(ID_NET_USERNAME, "jan");
        form.type_into(ID_NET_PASSWORD, "x");
        form.press(VK_RETURN);
    }).unwrap();
    assert!(!saved.anonymous && saved.username == "jan" && saved.host == "https://nas.local:5006");
    assert_eq!(normalize_http_base_url(&saved).unwrap().as_str(), "https://nas.local:5006/");
}

#[test]
fn network_form_fields_have_different_access_keys() {
    drive(ID_NET_PROTOCOL, || unsafe {
        let _ = register_class(NETWORK_DIALOG_CLASS, Some(network_dialog_proc));
        let _ = show_network_connection_dialog(null_mut(), "Połączenie", "Dodaj", None, Vec::new());
    }, |form| {
        let mut keys = Vec::new();
        unsafe {
            let mut control = GetWindow(form.window, GW_CHILD);
            while !control.is_null() {
                let text = read_window_text(control).to_lowercase();
                keys.extend(text.split_once('&').and_then(|(_, rest)| rest.chars().next()));
                control = GetWindow(control, GW_HWNDNEXT);
            }
        }
        keys.sort_unstable();
        let count = keys.len();
        keys.dedup();
        assert!(count >= 7 && keys.len() == count, "{keys:?}");
        form.press(VK_ESCAPE);
    });
}

#[test]
fn enter_on_cancel_does_not_add_a_found_server() {
    let chosen = |cancel: bool| drive(ID_NET_DISCOVERY_LIST, || unsafe {
        let _ = register_class(DISCOVERY_DIALOG_CLASS, Some(discovery_dialog_proc));
        show_discovery_dialog(null_mut(), vec![DiscoveredServer {
            host: "127.0.0.1".to_owned(),
            resolved_name: None,
            protocol: NetworkProtocol::Sftp,
            default_directory: "/".to_owned(),
            detail: None,
        }], None).is_some()
    }, |form| {
        if cancel {
            form.focus_after(ID_NET_DISCOVERY_ADD);
            form.wait_focus(ID_DIALOG_CANCEL);
        }
        form.press(VK_RETURN);
    });
    assert!(!chosen(true));
    assert!(chosen(false));
}

#[test]
fn search_form_shows_the_reason_first_and_confirms_from_its_instructions() {
    let result = drive(ID_DIALOG_EDIT, || unsafe {
        let _ = register_class(SEARCH_DIALOG_CLASS, Some(search_dialog_proc));
        show_search_dialog(null_mut(), None, &[], "*.txt", &mut true, Some("Wpisz nazwę."))
    }, |form| {
        assert_eq!(form.first_line(), "Wpisz nazwę.");
        form.focus_before(ID_DIALOG_EDIT);
        form.wait_focus(ID_DIALOG_INFO);
        form.press(VK_RETURN);
    });
    assert!(matches!(result, Some(SearchDialogResult::Search { pattern, recursive: true }) if pattern == "*.txt"));
}

#[test]
#[ignore = "wymaga 7-Zip"]
fn protected_archive_asks_until_the_password_fits_and_escape_returns_to_its_folder() {
    let folder = tempfile::tempdir().unwrap();
    fs::write(folder.path().join("tajne.txt"), b"tajne").unwrap();
    let archive = folder.path().join("Sejf.7z");
    let output = Command::new(seven_zip_executable().unwrap()).current_dir(folder.path())
        .args(["a", "-pdobre", "-mhe=on", "Sejf.7z", "tajne.txt"]).creation_flags(CREATE_NO_WINDOW_FLAG).output().unwrap();
    assert!(output.status.success());
    let open = |archive: PathBuf, before: Option<PathBuf>| move || unsafe {
        let _ = register_class(INPUT_DIALOG_CLASS, Some(input_dialog_proc));
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let parent = CreateWindowExW(0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 800, 600,
            null_mut(), null_mut(), GetModuleHandleW(null()), null());
        app.hwnd = parent;
        app.create_controls().unwrap();
        for location in before.map(PanelLocation::Filesystem).into_iter()
            .chain([PanelLocation::Archive(ArchiveLocation::root(archive.clone()))])
        {
            app.panels[0].location = location;
            app.start_panel_load(0, None);
            while app.panels[0].loading {
                app.process_panel_load_messages();
                thread::sleep(Duration::from_millis(1));
            }
        }
        let known = archive_password::is_known(&archive);
        let names: Vec<_> = app.panels[0].entries.iter().map(|entry| entry.name.clone()).collect();
        let selected = app.panels[0].selected_entry().unwrap().name.clone();
        let inside = matches!(app.panels[0].location, PanelLocation::Archive(_));
        // Leaving the archive forgets its password.
        app.panels[0].location = PanelLocation::Drives;
        app.start_panel_load(0, None);
        let forgotten = !archive_password::is_known(&archive);
        DestroyWindow(parent);
        DeleteObject(app.font as _);
        DeleteObject(app.background_brush as _);
        (inside, known, forgotten, names, selected)
    };
    let (inside, known, forgotten, names, _) = drive(ID_DIALOG_EDIT, open(archive.clone(), None), |form| {
        form.type_into(ID_DIALOG_EDIT, "złe");
        form.press(VK_RETURN);
        let again = next_dialog(form, ID_DIALOG_EDIT);
        again.wait_line("Hasło jest nieprawidłowe");
        assert_eq!(unsafe { read_window_text(again.control(ID_DIALOG_EDIT)) }, "");
        again.type_into(ID_DIALOG_EDIT, "dobre");
        again.press(VK_RETURN);
    });
    assert!(inside && known && forgotten);
    assert!(names.contains(&"tajne.txt".to_owned()));

    let (inside, known, _, _, selected) = drive(ID_DIALOG_EDIT, open(archive.clone(), None), |form| form.press(VK_ESCAPE));
    assert!(!inside && !known);
    assert_eq!(selected, "Sejf.7z");

    // Opened from another place, for example from favorites, it returns there.
    let elsewhere = tempfile::tempdir().unwrap();
    fs::write(elsewhere.path().join("inny.txt"), b"").unwrap();
    let before = Some(elsewhere.path().to_path_buf());
    let (inside, known, _, names, _) = drive(ID_DIALOG_EDIT, open(archive, before), |form| form.press(VK_ESCAPE));
    assert!(!inside && !known);
    assert!(names.contains(&"inny.txt".to_owned()) && !names.contains(&"Sejf.7z".to_owned()), "{names:?}");
}

// Answers the dialogs that open one after another with these texts.
fn answer_in_turn(answers: Vec<&'static str>, open: impl FnOnce() + Send + 'static) -> Vec<(String, String)> {
    let (ready, launched) = mpsc::channel();
    let dialog = thread::spawn(move || {
        ready.send(unsafe { GetCurrentThreadId() }).unwrap();
        open();
    });
    let thread = launched.recv().unwrap();
    let mut previous: HWND = null_mut();
    let shown = answers.into_iter().map(|answer| {
        let mut form = Form { window: null_mut(), thread };
        wait_for("the next dialog", || unsafe {
            form.window = null_mut();
            let focus = focus_of(thread);
            if !focus.is_null() {
                form.window = GetParent(focus);
            }
            form.window != previous && !form.window.is_null() && focus == form.control(ID_DIALOG_EDIT)
        });
        previous = form.window;
        let before = (form.first_line(), unsafe { read_window_text(form.control(ID_DIALOG_EDIT)) });
        form.type_into(ID_DIALOG_EDIT, answer);
        form.press(VK_RETURN);
        before
    }).collect();
    dialog.join().unwrap();
    shown
}

#[test]
fn a_rejected_name_or_pattern_returns_with_the_text_and_the_reason() {
    let folder = tempfile::tempdir().unwrap();
    let root = folder.path().to_path_buf();
    fs::write(root.join("stary.txt"), "").unwrap();
    fs::write(root.join("zajęty.txt"), "").unwrap();
    let base = root.clone();
    let shown = answer_in_turn(vec!["zajęty.txt", "a?b", "nowy.txt", "nowy.txt", "Folder", "re:(", "*.TXT"], move || unsafe {
        let _ = register_class(INPUT_DIALOG_CLASS, Some(input_dialog_proc));
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        assert_eq!(app.rename_path_with_dialog(&base.join("stary.txt"), "stary.txt", None), Some(base.join("nowy.txt")));
        app.panels[0].location = PanelLocation::Filesystem(base.clone());
        app.create_folder(0);
        app.panels[0].entries = vec![PanelEntry {
            name: "nowy.txt".into(), path: Some(base.join("nowy.txt")), kind: EntryKind::File, ..PanelEntry::loading()
        }];
        app.mark_by_name_pattern(0);
        assert!(app.panels[0].marked.contains(&base.join("nowy.txt")));
        app.panels[0].load_cancel.cancel();
    });
    assert_eq!(shown[0].1, "stary.txt");
    assert_eq!(shown[1], (NAME_TAKEN.into(), "zajęty.txt".into()));
    assert!(shown[2].0.contains("poprawnymi znakami"));
    assert_eq!(shown[2].1, "a?b");
    assert_eq!(shown[4], (NAME_TAKEN.into(), "nowy.txt".into()));
    assert!(root.join("Folder").is_dir());
    assert_eq!(shown[6].1, "re:(");
    assert_ne!(shown[6].0, shown[5].0);
}

#[test]
fn a_wrong_path_returns_with_the_reason() {
    let folder = tempfile::tempdir().unwrap();
    let missing = folder.path().join("brak").display().to_string();
    let target = folder.path().display().to_string();
    let answers = vec![&*Box::leak(missing.clone().into_boxed_str()), &*Box::leak(target.into_boxed_str())];
    let shown = answer_in_turn(answers, || unsafe {
        let _ = register_class(INPUT_DIALOG_CLASS, Some(input_dialog_proc));
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.go_to_path(0);
        app.panels[0].load_cancel.cancel();
    });
    assert!(shown[1].0.starts_with("Nie można odczytać ścieżki."), "{}", shown[1].0);
    assert_eq!(shown[1].1, missing);
}

#[test]
fn a_message_waits_for_the_window_that_would_cut_it_off() {
    let mut app = AppState::with_settings(AppSettings::default()).unwrap();
    app.notify_in_next_window("Usunięto wpis z historii.");
    assert_eq!(app.status_line, "Usunięto wpis z historii.");
    assert_eq!(app.take_window_speech().as_deref(), Some("Usunięto wpis z historii."));
    assert_eq!(app.take_window_speech(), None);
    app.notify("Skopiowano");
    assert_eq!(app.take_window_speech().as_deref(), Some("Skopiowano"));
    app.window_speech = Instant::now().checked_sub(WINDOW_SPEECH_LIMIT).map(|at| ("Dawno".into(), at));
    assert_eq!(app.take_window_speech(), None);
}

#[test]
fn an_installer_closes_the_program_without_a_question_unless_a_dialog_is_open() {
    use windows_sys::Win32::UI::WindowsAndMessaging::IsWindow;
    unsafe {
        let window = CreateWindowExW(0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 1, 1, null_mut(), null_mut(), null_mut(), null());
        let ask = |message, ending| main_window_proc(window, message, ending, ENDSESSION_CLOSEAPP as LPARAM);
        EnableWindow(window, 0);
        assert_eq!(ask(WM_QUERYENDSESSION, 0), 0);
        ask(WM_ENDSESSION, 1);
        assert_ne!(IsWindow(window), 0);
        EnableWindow(window, 1);
        assert_eq!(ask(WM_QUERYENDSESSION, 0), 1);
        ask(WM_ENDSESSION, 0);
        assert_ne!(IsWindow(window), 0);
        ask(WM_ENDSESSION, 1);
        assert_eq!(IsWindow(window), 0);
    }
}
