use super::*;
const BOTH: Options = Options {
    source: None,
    remove: false,
};
const LEFT: Options = Options {
    source: Some(0),
    remove: false,
};
const RIGHT: Options = Options {
    source: Some(1),
    remove: false,
};
const MIRROR: Options = Options {
    source: Some(0),
    remove: true,
};
const TWO_DELETE: Options = Options {
    source: None,
    remove: true,
};
struct Sample {
    _dir: tempfile::TempDir,
    pair: Pair,
}
impl Sample {
    fn new() -> Self {
        let dir = tempfile::tempdir().unwrap();
        let roots = ["Lewy folder", "Prawy folder"].map(|s| dir.path().join(s));
        for r in &roots {
            fs::create_dir(r).unwrap();
        }
        let store = dir.path().join("Wersje");
        Self {
            _dir: dir,
            pair: Pair { roots, store },
        }
    }
    fn path(&self, s: usize, p: &str) -> PathBuf {
        self.pair.roots[s].join(p)
    }
    fn write(&self, s: usize, p: &str, bytes: &str) {
        let target = self.path(s, p);
        assert!(target.starts_with(&self.pair.roots[s]));
        fs::create_dir_all(target.parent().unwrap()).unwrap();
        fs::write(target, bytes).unwrap();
    }
    fn read(&self, s: usize, p: &str) -> String {
        fs::read_to_string(self.path(s, p)).unwrap()
    }
    fn preview(&self, o: Options) -> Plan {
        Plan::scan(self.pair.clone(), o, &Work::default()).unwrap()
    }
    fn exec(&self, o: Options) -> disk::Report {
        success(&self.preview(o))
    }
    fn baseline(&self) {
        self.write(0, "x", "abc");
        self.write(1, "x", "abc");
        self.exec(BOTH);
    }
}
fn success(p: &Plan) -> disk::Report {
    let r = disk::execute(p, &Work::default());
    assert!(r.lines[0].starts_with("Zakończono"), "{:?}", r.lines);
    assert_eq!(r.completed, p.totals().count());
    r
}
#[test]
fn preview_never_writes_and_both_directions_include_empty_dirs() {
    let s = Sample::new();
    s.write(0, "pod\\źródło", "tu");
    s.write(1, "z prawej", "tam");
    fs::create_dir(s.path(1, "pusty")).unwrap();
    let p = s.preview(BOTH);
    assert_eq!(p.totals().count(), 4);
    assert!(!s.pair.store.exists());
    assert!(!s.path(1, "pod").exists());
    success(&p);
    assert_eq!(s.read(1, "pod\\źródło"), "tu");
    assert_eq!(s.read(0, "z prawej"), "tam");
    assert!(s.path(0, "pusty").is_dir());
    assert!(s.preview(BOTH).rows.is_empty());
}
#[test]
fn unilateral_update_never_removes_extras() {
    for (i, o) in [LEFT, RIGHT].into_iter().enumerate() {
        let s = Sample::new();
        s.write(i, "x", "nowy");
        s.write(1 - i, "y", "pozostaje");
        s.exec(o);
        assert_eq!(s.read(1 - i, "x"), "nowy");
        assert_eq!(s.read(1 - i, "y"), "pozostaje");
        assert!(!s.path(i, "y").exists());
    }
}
#[test]
fn first_collision_and_concurrent_changes_require_a_choice() {
    let s = Sample::new();
    s.write(0, "x", "abc");
    s.write(1, "x", "def");
    let mut p = s.preview(BOTH);
    assert_eq!(p.totals().conflict, 1);
    assert!(!p.actionable());
    p.rows[0].action = Copy(0);
    let r = success(&p);
    assert_eq!(s.read(1, "x"), "abc");
    assert_eq!(
        fs::read_to_string(r.recovery.unwrap().join("Prawy\\x")).unwrap(),
        "def"
    );
    s.write(0, "x", "111");
    s.write(1, "x", "222");
    let p = s.preview(BOTH);
    assert_eq!(p.rows[0].action, Skip);
    assert_eq!(p.rows[0].choices, vec![Copy(0), Copy(1)]);
    assert_eq!(s.preview(LEFT).rows[0].choices, vec![Copy(0)]);
}
#[test]
fn one_change_wins_regardless_of_panel_order_or_dates() {
    let mut s = Sample::new();
    s.baseline();
    s.write(1, "x", "XYZ");
    assert_eq!(s.preview(LEFT).totals().conflict, 1);
    s.pair.roots.swap(0, 1);
    assert_eq!(s.preview(BOTH).rows[0].action, Copy(0));
    s.exec(BOTH);
    assert_eq!(s.read(1, "x"), "XYZ");
}
#[test]
fn mirror_removes_leaf_before_parent_with_recovery() {
    let s = Sample::new();
    s.write(1, "tylko\\pod\\x", "abc");
    let p = s.preview(MIRROR);
    assert_eq!(p.totals().deleted, 3);
    let r = success(&p);
    assert!(!s.path(1, "tylko").exists());
    assert_eq!(
        fs::read_to_string(r.recovery.unwrap().join("Prawy\\tylko\\pod\\x")).unwrap(),
        "abc"
    );
}
#[test]
fn opt_in_two_way_deletion_uses_history_and_detects_edit_delete() {
    let s = Sample::new();
    s.baseline();
    fs::remove_file(s.path(0, "x")).unwrap();
    assert_eq!(s.preview(BOTH).rows[0].action, Copy(1));
    assert_eq!(s.preview(TWO_DELETE).rows[0].action, Remove(1));
    s.write(1, "x", "changed");
    assert_eq!(s.preview(TWO_DELETE).totals().conflict, 1);
    assert_eq!(s.preview(MIRROR).totals().conflict, 1);
    s.write(1, "x", "abc");
    s.exec(TWO_DELETE);
    assert!(!s.path(1, "x").exists());
    s.write(1, "x", "abc");
    assert_eq!(s.preview(TWO_DELETE).rows[0].action, Copy(1));
}
#[test]
fn no_write_on_stale_plan_or_cancel() {
    let s = Sample::new();
    s.baseline();
    s.write(0, "x", "xyz");
    let p = s.preview(BOTH);
    s.write(1, "x", "123");
    let r = disk::execute(&p, &Work::default());
    assert_eq!(r.completed, 0);
    assert!(r.lines[0].contains(CHANGED), "{:?}", r.lines);
    assert_eq!(r.lines[0].matches("Porównaj ponownie.").count(), 1);
    assert!(r.lines[0].contains("Nie zaktualizowano historii."));
    let w = Work::default();
    w.cancel.store(true, Ordering::Release);
    assert!(Plan::scan(s.pair.clone(), BOTH, &w).is_err());
    assert!(disk::execute(&p, &w).lines[0].contains("Anulowano"));
    assert_eq!(s.read(1, "x"), "123");
}
#[test]
fn file_folder_collision_protects_subtree() {
    let s = Sample::new();
    s.write(0, "a", "file");
    s.write(1, "a\\b", "other");
    let p = s.preview(MIRROR);
    assert_eq!(p.rows.len(), 1);
    assert_eq!(p.rows[0].action, Skip);
}
#[test]
fn same_disk_space_combines_both_targets_and_recovery() {
    let t = Totals {
        bytes: [100, 80, 40],
        ..Totals::default()
    };
    assert!(!t.fits([(1, 1_048_776); 3]));
    assert!(t.fits([(1, 1_048_796); 3]));
    assert!(t.fits([(1, 1_048_776), (2, 1_048_776), (3, 1_048_776)]));
}

#[test]
fn cloud_placeholder_and_blocked_subtree_never_authorize_deletions() {
    use windows_sys::Win32::Storage::FileSystem::{
        FILE_ATTRIBUTE_NORMAL, FILE_ATTRIBUTE_OFFLINE, SetFileAttributesW,
    };
    let s = Sample::new();
    s.write(0, "chmura", "nie czytaj");
    s.write(0, "inne", "tak");
    s.write(1, "chmura\\dane", "zachowaj");
    s.write(1, "nadmiar", "ważne");
    let path = crate::path_wide(&s.path(0, "chmura"));
    assert_ne!(
        unsafe { SetFileAttributesW(path.as_ptr(), FILE_ATTRIBUTE_OFFLINE) },
        0
    );
    let p = s.preview(MIRROR);
    assert!(p.snap.blocked());
    assert_eq!(p.totals().deleted, 0);
    assert!(p.rows.iter().any(|r| r.reason.contains("chmurze")));
    success(&p);
    assert_eq!(s.read(1, "inne"), "tak");
    assert_eq!(s.read(1, "nadmiar"), "ważne");
    assert_eq!(s.read(1, "chmura\\dane"), "zachowaj");
    assert_ne!(
        unsafe { SetFileAttributesW(path.as_ptr(), FILE_ATTRIBUTE_NORMAL) },
        0
    );
}
#[test]
fn busy_file_and_retry() {
    use std::os::windows::fs::OpenOptionsExt;
    let s = Sample::new();
    s.write(0, "dane.txt", "locked");
    let lock = fs::OpenOptions::new()
        .write(true)
        .share_mode(0)
        .open(s.path(0, "dane.txt"))
        .unwrap();
    let p = s.preview(LEFT);
    assert!(p.snap.blocked());
    assert_eq!(p.totals().count(), 0);
    drop(lock);
    s.exec(LEFT);
    assert_eq!(s.read(1, "dane.txt"), "locked");
}
#[test]
fn named_stream_change_is_detected_and_old_version_is_preserved() {
    let s = Sample::new();
    s.write(0, "dane.txt", "abc");
    s.write(0, "dane.txt:Proba", "one");
    s.exec(BOTH);
    assert_eq!(s.read(1, "dane.txt:Proba"), "one");
    s.write(0, "dane.txt:Proba", "two");
    let r = s.exec(BOTH);
    assert_eq!(s.read(1, "dane.txt:Proba"), "two");
    assert_eq!(
        fs::read_to_string(r.recovery.unwrap().join("Prawy\\dane.txt:Proba")).unwrap(),
        "one"
    );
}
#[test]
fn reject_overlaps_and_corrupt_state() {
    let mut s = Sample::new();
    let original = s.pair.clone();
    s.pair.roots[1] = s.path(0, "pod");
    fs::create_dir(s.pair.roots[1].clone()).unwrap();
    assert!(Plan::scan(s.pair.clone(), BOTH, &Work::default()).is_err());
    s.pair.roots[1] = s.pair.roots[0].clone();
    assert!(Plan::scan(s.pair.clone(), BOTH, &Work::default()).is_err());
    s.pair = original;
    s.baseline();
    let p = s.preview(BOTH);
    fs::write(&p.snap.statefile, "{").unwrap();
    assert!(Plan::scan(s.pair.clone(), TWO_DELETE, &Work::default()).is_err());
}
#[test]
fn removed_tree_with_new_child_is_protected() {
    let s = Sample::new();
    s.write(0, "a\\x", "abc");
    s.exec(BOTH);
    fs::remove_file(s.path(0, "a\\x")).unwrap();
    fs::remove_dir(s.path(0, "a")).unwrap();
    s.write(1, "a\\nowy", "new");
    let p = s.preview(TWO_DELETE);
    assert_eq!(p.totals().count(), 0);
    s.exec(BOTH);
    assert_eq!(s.read(0, "a\\nowy"), "new");
}

#[test]
fn cancel_during_second_copy_preserves_first_and_retry_only_plans_rest() {
    let s = Sample::new();
    s.write(0, "a", "1");
    s.write(0, "b", "2");
    let p = s.preview(LEFT);
    let work = Work {
        stop_on: Some("2 z 2.".into()),
        ..Default::default()
    };
    let r = disk::execute(&p, &work);
    assert_eq!(r.completed, 1);
    assert!(r.lines[0].starts_with("Anulowano"));
    assert!(!p.snap.statefile.exists());
    assert_eq!(s.read(1, "a"), "1");
    assert!(!s.path(1, "b").exists());
    let p = s.preview(LEFT);
    assert_eq!(p.totals().copies, 1);
    success(&p);
    assert_eq!(s.read(1, "b"), "2");
}
#[test]
#[ignore = "wymaga odizolowanego złącza testowego"]
fn junction_cycle_protected() {
    let base = PathBuf::from(std::env::var_os("AMIGA_SYNC_JUNCTION").unwrap());
    assert!(base.ends_with("petla-test"));
    let pair = Pair {
        roots: [base.join("L"), base.join("P")],
        store: base.join("historia"),
    };
    let p = Plan::scan(pair, MIRROR, &Work::default()).unwrap();
    assert!(p.snap.blocked());
    assert_eq!(p.totals().count(), 0);
    assert!(p.rows.iter().any(|r| r.reason.contains("łącze")));
}
#[test]
fn case_mismatch_does_not_authorize_overwriting() {
    let s = Sample::new();
    s.write(0, "Plik", "abc");
    s.write(1, "plik", "def");
    let p = s.preview(MIRROR);
    assert_eq!(p.totals().count(), 0);
}

#[test]
fn reverse_mirror_and_two_way_unchanged_folder_removal() {
    let s = Sample::new();
    s.write(0, "pod\\stary", "zachowaj");
    s.write(1, "nowszy", "nowy");
    s.exec(Options {
        source: Some(1),
        remove: true,
    });
    assert!(!s.path(0, "pod").exists());
    assert_eq!(s.read(0, "nowszy"), "nowy");
    s.write(1, "katalog\\plik", "1");
    s.exec(BOTH);
    fs::remove_file(s.path(1, "katalog\\plik")).unwrap();
    fs::remove_dir(s.path(1, "katalog")).unwrap();
    let p = s.preview(TWO_DELETE);
    assert_eq!(p.totals().deleted, 2);
    success(&p);
    assert!(!s.path(0, "katalog").exists());
}
#[test]
fn no_free_space_disables_execution_in_preview() {
    let s = Sample::new();
    s.write(0, "x", "abc");
    let mut p = s.preview(LEFT);
    p.snap.free[1].1 = 1;
    assert!(!p.actionable());
    assert!(p.summary().contains("Brak miejsca"));
}
#[test]
fn protect_existing_destinations_if_late_file_or_changed_parent() {
    let s = Sample::new();
    s.write(0, "pod\\x", "new");
    fs::create_dir(s.path(1, "pod")).unwrap();
    let p = s.preview(LEFT);
    s.write(1, "pod\\x", "late");
    let r = disk::execute(&p, &Work::default());
    assert_eq!(r.completed, 0);
    assert_eq!(s.read(1, "pod\\x"), "late");
    let p = s.preview(MIRROR);
    fs::rename(s.path(1, "pod"), s.path(1, "stary")).unwrap();
    s.write(1, "pod\\x", "late");
    let r = disk::execute(&p, &Work::default());
    assert!(r.lines[0].contains(CHANGED));
}

#[test]
fn sharing_keeps_ctrl_s_and_respects_custom_bindings() {
    use crate::{
        Modifiers as M, PanelAction as A,
        shortcut_bindings::{Bindings, KeyChord},
    };
    let mut keys = Bindings::default();
    let key = b'S' as u16;
    let sync = KeyChord::new(key, M::CONTROL_SHIFT);
    assert_eq!(keys.action_for_key(key, M::CONTROL), Some(A::WindowsShare));
    assert_eq!(
        keys.action_for_key(key, M::CONTROL_SHIFT),
        Some(A::FolderSync)
    );
    keys.replace(A::WindowsShare, vec![sync]);
    let keys = keys.from_saved_layout(2);
    assert_eq!(
        keys.action_for_key(key, M::CONTROL_SHIFT),
        Some(A::WindowsShare)
    );
    assert_eq!(keys.labels(A::FolderSync), "");
    assert_eq!(keys.labels(A::WindowsShare), "Ctrl+Shift+S");
}
#[test]
fn omit_one_delete_protects_parent_but_not_siblings() {
    let s = Sample::new();
    s.write(1, "folder\\a", "A");
    s.write(1, "folder\\b", "B");
    let mut p = s.preview(MIRROR);
    let pos = p
        .rows
        .iter()
        .position(|r| r.path == Path::new("folder\\a"))
        .unwrap();
    p.choose(pos, None);
    assert_eq!(p.totals().deleted, 1);
    assert_eq!(p.omission(&p.rows[pos]), Some("Uwzględnij ponownie"));
    p.choose(pos, None);
    assert_eq!(p.totals().deleted, 3);
    p.choose(pos, None);
    let r = success(&p);
    assert_eq!(s.read(1, "folder\\a"), "A");
    assert!(!s.path(1, "folder\\b").exists());
    assert_eq!(
        fs::read_to_string(r.recovery.unwrap().join("Prawy\\folder\\b")).unwrap(),
        "B"
    );
}
#[test]
fn omit_whole_tree_is_reversible_and_never_acts_on_nested_files() {
    for o in [LEFT, MIRROR] {
        let s = Sample::new();
        let i = usize::from(o.remove);
        s.write(i, "folder\\a", "A");
        s.write(i, "folder\\pod\\b", "B");
        s.write(0, "obok", "obok");
        let mut p = s.preview(o);
        let dir = p
            .rows
            .iter()
            .position(|r| r.path == Path::new("folder"))
            .unwrap();
        assert_eq!(p.omission(&p.rows[dir]), Some("Pomiń cały folder"));
        p.choose(dir, None);
        assert_eq!(p.totals().count(), 1);
        let child = p
            .rows
            .iter()
            .position(|r| r.path == Path::new("folder\\a"))
            .unwrap();
        assert_eq!(p.omission(&p.rows[child]), None);
        p.choose(child, None);
        assert_eq!(p.totals().count(), 1);
        p.choose(dir, None);
        assert_eq!(p.totals().count(), 5);
        p.choose(dir, None);
        success(&p);
        assert_eq!(s.read(i, "folder\\pod\\b"), "B");
        assert!(!s.path(1 - i, "folder").exists());
        assert_eq!(s.read(1, "obok"), "obok");
    }
}
#[test]
fn skipped_updates_are_not_recorded_as_agreed() {
    let s = Sample::new();
    s.baseline();
    s.write(0, "x", "edycja");
    s.write(0, "nowy", "nowy");
    let mut p = s.preview(BOTH);
    let i = p
        .rows
        .iter()
        .position(|r| r.path == Path::new("x"))
        .unwrap();
    p.choose(i, None);
    success(&p);
    assert_eq!(s.read(1, "x"), "abc");
    assert_eq!(s.preview(BOTH).rows[0].action, Copy(0));
    s.write(1, "x", "inna");
    assert_eq!(s.preview(BOTH).totals().conflict, 1);
}
#[test]
fn empty_source_warns_and_read_only_file_remains_untouched() {
    use windows_sys::Win32::Storage::FileSystem::{
        FILE_ATTRIBUTE_NORMAL, FILE_ATTRIBUTE_READONLY, SetFileAttributesW,
    };
    let s = Sample::new();
    s.write(1, "x", "abc");
    s.write(1, "y", "y");
    let path = crate::path_wide(&s.path(1, "x"));
    assert_ne!(
        unsafe { SetFileAttributesW(path.as_ptr(), FILE_ATTRIBUTE_READONLY) },
        0
    );
    let p = s.preview(MIRROR);
    assert_eq!(p.totals().deleted, 1);
    assert!(p.summary().contains("Źródło jest puste"));
    assert!(p.rows[0].reason.contains("tylko do odczytu"));
    success(&p);
    assert_eq!(s.read(1, "x"), "abc");
    assert_ne!(
        unsafe { SetFileAttributesW(path.as_ptr(), FILE_ATTRIBUTE_NORMAL) },
        0
    );
}
#[test]
fn check_result_detects_changes_to_equal_items_and_unplanned_creation() {
    let s = Sample::new();
    s.baseline();
    let p = s.preview(BOTH);
    s.write(0, "x", "zastąpiono");
    s.write(1, "x", "zastąpiono");
    let after = s.preview(BOTH);
    assert!(disk::verify_result(&p, &after.snap).is_err());
    s.write(1, "poza planem", "Test");
    let late = s.preview(BOTH);
    assert!(disk::verify_result(&after, &late.snap).is_err());
}
#[test]
fn recovered_history_ignores_absent_paths_outside_inaccessible_branch() {
    use std::os::windows::fs::OpenOptionsExt;
    let s = Sample::new();
    s.baseline();
    for i in 0..2 {
        fs::remove_file(s.path(i, "x")).unwrap();
    }
    s.write(0, "zajęty", "a");
    s.write(0, "y", "y");
    let _locked = fs::OpenOptions::new()
        .write(true)
        .share_mode(0)
        .open(s.path(0, "zajęty"))
        .unwrap();
    s.exec(BOTH);
    s.write(0, "x", "abc");
    assert!(!s.preview(BOTH).snap.history.contains_key(Path::new("x")));
}
#[test]
fn denied_recovery_does_not_remove_or_overwrite() {
    let s = Sample::new();
    s.baseline();
    s.write(0, "x", "nowy");
    fs::write(s.pair.store.join("Odzyskiwanie"), "plik").unwrap();
    let p = s.preview(LEFT);
    let report = disk::execute(&p, &Work::default());
    assert!(report.lines[0].contains("Wstrzymano"));
    assert_eq!(report.completed, 0);
    assert_eq!(s.read(1, "x"), "abc");
    assert_eq!(s.preview(BOTH).rows[0].action, Copy(0));
}
#[test]
fn full_check_handles_plan_spanning_multiple_pages_and_special_names() {
    let s = Sample::new();
    for i in 0..171 {
        s.write(i % 2, &format!("Plik & uwagi {i:03}.txt"), "A");
    }
    let mut p = s.preview(BOTH);
    assert_eq!(p.rows.len(), 171);
    p.choose(162, None);
    assert_eq!(p.totals().count(), 170);
    success(&p);
    let p = s.preview(BOTH);
    assert_eq!(p.common.len(), 170);
    assert_eq!(p.rows.len(), 1);
    assert_eq!(p.rows[0].path, Path::new("Plik & uwagi 162.txt"));
}

#[test]
#[ignore = "tylko na odizolowanym pulpicie testowym"]
fn native_keyboard_dispatch_focus_uia_plan_cancel_commit_and_reopen() {
    use crate::{AppSettings, NvdaController, PanelAction, PanelLocation, wide};
    use std::{ptr::null_mut, thread, time::Duration};
    use windows::Win32::{
        System::Com::*,
        UI::Accessibility::{CUIAutomation, IUIAutomation},
    };
    use windows_sys::Win32::{
        Foundation::HWND,
        UI::{Input::KeyboardAndMouse::*, WindowsAndMessaging::*},
    };
    assert!(
        std::env::var("AMIGA_SYNC_ISOLATED_DESKTOP")
            .unwrap()
            .starts_with("AmigaSyncTest")
    );
    let s = Sample::new();
    s.write(0, "Wersja.txt", "L");
    s.write(1, "Wersja.txt", "P");
    s.write(0, "Nowy.txt", "test");
    #[track_caller]
    unsafe fn wait_for(mut condition: impl FnMut() -> bool) {
        for _ in 0..180 {
            if condition() {
                return;
            }
            thread::sleep(Duration::from_millis(30));
        }
        panic!("przekroczono czas oczekiwania na kontrolkę")
    }
    unsafe fn text(h: HWND) -> String {
        let mut b = [0u16; 2048];
        let n = GetWindowTextW(h, b.as_mut_ptr(), 2048);
        String::from_utf16_lossy(&b[..n as usize])
    }
    unsafe {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        app.nvda = NvdaController::silent();
        let owner = CreateWindowExW(
            0,
            wide("STATIC").as_ptr(),
            wide("Panel").as_ptr(),
            WS_OVERLAPPEDWINDOW,
            0,
            0,
            300,
            200,
            null_mut(),
            null_mut(),
            windows_sys::Win32::System::LibraryLoader::GetModuleHandleW(null_mut()),
            null_mut(),
        );
        assert!(!owner.is_null());
        ShowWindow(owner, SW_SHOW);
        app.hwnd = owner;
        for i in 0..2 {
            app.panels[i].list_hwnd = owner;
            app.panels[i].location = PanelLocation::Filesystem(s.pair.roots[i].clone());
            app.panels[i].loading = false;
        }
        for n in 0..4 {
            SetFocus(owner);
            let root = owner as usize;
            let handle = thread::spawn(move || {
                let owner = root as HWND;
                wait_for(|| {
                    let h = GetLastActivePopup(owner);
                    h != owner && !h.is_null() && IsWindowVisible(h) != 0
                });
                let h = GetLastActivePopup(owner);
                struct Guard(HWND);
                impl Drop for Guard {
                    fn drop(&mut self) {
                        unsafe {
                            let popup = GetLastActivePopup(GetWindow(self.0, GW_OWNER));
                            if popup != self.0 {
                                PostMessageW(popup, WM_COMMAND, IDNO as usize, 0);
                            }
                            PostMessageW(self.0, WM_CLOSE, 0, 0);
                        }
                    }
                }
                let close = Guard(h);
                let ctrl = |id| GetDlgItem(h, id);
                let focus = || {
                    let mut info: GUITHREADINFO = std::mem::zeroed();
                    info.cbSize = size_of_val(&info) as u32;
                    GetGUIThreadInfo(GetWindowThreadProcessId(h, null_mut()), &mut info);
                    info.hwndFocus
                };
                let key = |key: u16| {
                    PostMessageW(focus(), WM_KEYDOWN, key as usize, 0);
                    thread::sleep(Duration::from_millis(95));
                };
                let click = |id| {
                    PostMessageW(ctrl(id), 0xf5, 0, 0);
                    thread::sleep(Duration::from_millis(95));
                };
                wait_for(|| focus() == ctrl(10));
                assert_eq!(text(h), NAME);
                assert_eq!(SendMessageW(ctrl(10), LB_GETCURSEL, 0, 0), 0);
                assert_eq!(SendMessageW(ctrl(10), LB_GETCOUNT, 0, 0), 3);
                assert_eq!(SendMessageW(ctrl(11), crate::BM_GETCHECK, 0, 0), 0);
                assert_eq!(IsWindowEnabled(ctrl(16)), 0);
                key(VK_DOWN);
                assert_eq!(SendMessageW(ctrl(10), LB_GETCURSEL, 0, 0), 1);
                assert!(text(ctrl(11)).contains("ustro"));
                key(VK_TAB);
                assert_eq!(focus(), ctrl(12));
                if n < 2 {
                    key(VK_ESCAPE);
                    return;
                }
                let _ = CoInitializeEx(None, COINIT_MULTITHREADED).ok();
                let ui: IUIAutomation =
                    CoCreateInstance(&CUIAutomation, None, CLSCTX_INPROC_SERVER).unwrap();
                let el = |id| {
                    ui.ElementFromHandle(windows::Win32::Foundation::HWND(ctrl(id)))
                        .unwrap()
                };
                let first = |id| {
                    let walker = ui.ControlViewWalker().unwrap();
                    let mut child = walker.GetFirstChildElement(&el(id)).unwrap();
                    while child.CurrentControlType().unwrap()
                        != windows::Win32::UI::Accessibility::UIA_ListItemControlTypeId
                    {
                        child = walker.GetNextSiblingElement(&child).unwrap();
                    }
                    let name = child.CurrentName().unwrap().to_string();
                    println!("UIA lista {id} – {name}");
                    name
                };
                assert_eq!(el(10).CurrentName().unwrap().to_string(), "Kierunek");
                assert_eq!(first(10), "Dwustronnie");
                key(VK_TAB);
                assert_eq!(focus(), ctrl(11));
                key(VK_TAB);
                assert_eq!(focus(), ctrl(1));
                key(VK_RETURN);
                wait_for(|| focus() == ctrl(14));
                assert_eq!(text(ctrl(43)).replace('&', ""), "Plan i wyniki");
                assert!(
                    el(14)
                        .CurrentName()
                        .unwrap()
                        .to_string()
                        .contains("Plan i wyniki")
                );
                assert!(first(14).starts_with("Konflikt, pomiń – Wersja.txt"));
                key(VK_DOWN);
                assert!(text(ctrl(15)).contains("Nowy.txt"));
                assert_eq!(el(19).CurrentName().unwrap().to_string(), "Pomiń pozycję");
                click(19);
                assert_eq!(focus(), ctrl(14));
                assert!(text(ctrl(15)).contains("Pominięto na życzenie"));
                assert_eq!(
                    el(19).CurrentName().unwrap().to_string(),
                    "Uwzględnij ponownie"
                );
                assert_eq!(IsWindowEnabled(ctrl(16)), 0);
                click(19);
                assert_ne!(IsWindowEnabled(ctrl(16)), 0);
                assert_eq!(focus(), ctrl(14));
                key(VK_UP);
                assert!(text(ctrl(15)).contains("Wersja.txt"));
                key(VK_RETURN);
                assert_eq!(focus(), ctrl(15));
                key(VK_TAB);
                assert_eq!(focus(), ctrl(17));
                key(VK_RETURN);
                assert_eq!(focus(), ctrl(14));
                assert!(first(14).starts_with("Zastąp plik z lewego do prawego"));
                assert_ne!(IsWindowEnabled(ctrl(16)), 0);
                click(16);
                let popup = GetLastActivePopup(owner);
                assert_ne!(popup, h);
                assert_eq!(focus(), GetDlgItem(popup, IDNO));
                if n == 2 {
                    assert!(!GetDlgItem(popup, IDCANCEL).is_null());
                    key(VK_ESCAPE);
                    wait_for(|| focus() == ctrl(14));
                    key(VK_ESCAPE);
                } else {
                    PostMessageW(popup, WM_COMMAND, IDYES as usize, 0);
                    wait_for(|| text(ctrl(13)).starts_with("Zakończono"));
                    assert!(text(ctrl(13)).contains("Poprzednie wersje"));
                    assert!(first(14).starts_with("Zakończono"));
                    assert_eq!(IsWindowEnabled(ctrl(16)), 0);
                    click(1);
                    wait_for(|| text(ctrl(13)).contains("Zgodne 2."));
                    assert_ne!(IsWindowEnabled(ctrl(22)), 0);
                    assert_eq!(
                        el(22).CurrentName().unwrap().to_string(),
                        "Otwórz kopie w panelu"
                    );
                    click(22);
                }
                drop(close);
            });
            if n < 2 {
                app.active_panel = n;
                let action = app
                    .shortcut_action(b'S' as u16, crate::Modifiers::CONTROL_SHIFT)
                    .unwrap();
                assert_eq!(action, PanelAction::FolderSync);
                assert_eq!(
                    app.shortcut_action(b'S' as u16, crate::Modifiers::CONTROL),
                    Some(PanelAction::WindowsShare)
                );
                app.handle_panel_action(n, action);
            } else {
                let saved = dialog::show(owner, s.pair.clone(), &app.nvda).unwrap();
                assert_eq!(saved.changed, n == 3);
                if n == 3 {
                    let backup = saved.open.unwrap();
                    assert!(backup.starts_with(s.pair.store.join("Odzyskiwanie")));
                    assert_eq!(
                        fs::read_to_string(backup.join("Prawy\\Wersja.txt")).unwrap(),
                        "P"
                    );
                } else {
                    assert!(saved.open.is_none())
                }
            }
            handle.join().unwrap();
            assert_eq!(GetFocus(), owner);
            assert_eq!(s.read(1, "Wersja.txt"), if n == 3 { "L" } else { "P" });
        }
        DestroyWindow(owner);
        app.hwnd = null_mut();
        windows_sys::Win32::Graphics::Gdi::DeleteObject(app.font as _);
        windows_sys::Win32::Graphics::Gdi::DeleteObject(app.background_brush as _);
    }
}
