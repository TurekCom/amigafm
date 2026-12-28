use super::*;
use super::search_pattern::Pattern;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_DOWN, VK_ESCAPE, VK_RETURN, VK_TAB};
use windows_sys::Win32::UI::WindowsAndMessaging::{
    ES_AUTOHSCROLL, KillTimer, SW_SHOWNOACTIVATE, SetTimer,
};

const FILTER_LABEL_HEIGHT: i32 = 21;
const FILTER_EDIT_HEIGHT: i32 = 27;
pub(super) const FILTER_HEIGHT: i32 = FILTER_LABEL_HEIGHT + FILTER_EDIT_HEIGHT + 5;
pub(super) const FILTER_TIMER_START: usize = 401;
const LARGE_FILTER: usize = 1500;
const FILTER_UPDATE_DELAY: Duration = Duration::from_millis(45);
pub(super) const HIDDEN_MARKS_MESSAGE: &str = "Wyczyść filtr lub zaznacz widoczne pozycje";

#[derive(Default)]
pub(super) struct PanelFilter {
    query: String,
    preset_label: Option<String>,
    pattern: Option<io::Result<Pattern>>,
    visible: Vec<usize>,
    previous_query: Option<(String, Option<String>)>,
    location: Option<PanelLocation>,
    prior_selection: Option<FilterSelection>,
    editing_selection: Option<FilterSelection>,
    pending_update: Option<Instant>,
}

#[derive(Clone)]
struct FilterSelection {
    kind: EntryKind,
    path: Option<PathBuf>,
    name: String,
}

impl FilterSelection {
    fn for_entry(entry: &PanelEntry) -> Self {
        Self {
            kind: entry.kind,
            path: entry.path.clone(),
            name: entry.name.clone(),
        }
    }

    fn index_in(&self, entries: &[PanelEntry]) -> Option<usize> {
        entries.iter().position(|entry| {
            if self.path.is_some() {
                entry.path == self.path
            } else {
                entry.kind == self.kind && entry.name == self.name
            }
        })
    }
}

impl PanelFilter {
    pub(super) fn follow_local_moves(&mut self, changes: &file_undo::Changes) {
        if let Some(location) = &mut self.location {
            if matches!(location, PanelLocation::Remote(_)) { return; }
            location.follow_local_moves(changes);
        }
        for selection in [&mut self.prior_selection, &mut self.editing_selection].into_iter().flatten() {
            if let Some(path) = &mut selection.path {
                changes.follow_moves(path);
            }
        }
    }

    pub fn active(&self) -> bool {
        !self.query.trim().is_empty()
    }

    pub fn editing(&self) -> bool {
        self.previous_query.is_some()
    }

    pub fn field_visible(&self) -> bool {
        self.active() || self.editing()
    }

    pub(super) fn set_query(&mut self, query: String) {
        self.preset_label = None;
        let text = query.trim();
        self.pattern = if text.is_empty() {
            None
        } else {
            Some(Pattern::file_filter(text))
        };
        self.query = query;
    }

    fn error(&self) -> Option<&io::Error> {
        self.pattern.as_ref().and_then(|result| result.as_ref().err())
    }

    pub fn rebuild(&mut self, entries: &[PanelEntry]) {
        self.visible.clear();
        self.append(entries, 0);
    }

    fn hides(&self, name: &str, kind: EntryKind) -> bool {
        match &self.pattern {
            None => false,
            Some(Ok(query)) => self.preset_label.is_some() && kind != EntryKind::File || !query.matches(name),
            Some(Err(_)) => true,
        }
    }

    pub fn append(&mut self, entries: &[PanelEntry], start: usize) {
        if let Some(Ok(query)) = &self.pattern {
            self.visible
                .extend(
                    entries
                        .iter()
                        .enumerate()
                        .skip(start)
                        .filter_map(|(index, entry)| {
                            (!matches!(
                                entry.kind,
                                EntryKind::Loading
                                    | EntryKind::SearchLoading
                                    | EntryKind::SearchEmpty
                                    | EntryKind::EmptyFolder
                            ) && (self.preset_label.is_none() || entry.kind == EntryKind::File)
                                && query.matches(&entry.name))
                            .then_some(index)
                        }),
                );
        }
    }

    pub fn len(&self, full_len: usize) -> usize {
        if self.active() {
            self.visible.len()
        } else {
            full_len
        }
    }

    pub fn entry_index(&self, row: usize, full_len: usize) -> Option<usize> {
        if self.active() {
            self.visible.get(row).copied()
        } else {
            (row < full_len).then_some(row)
        }
    }

    pub fn row_index(&self, entry: usize, full_len: usize) -> Option<usize> {
        if self.active() {
            self.visible.binary_search(&entry).ok()
        } else {
            (entry < full_len).then_some(entry)
        }
    }

    pub fn indices(&self, full_len: usize) -> impl Iterator<Item = usize> + '_ {
        (0..self.len(full_len)).filter_map(move |row| self.entry_index(row, full_len))
    }

}

impl AppState {
    pub(super) unsafe fn create_filter_controls(
        &mut self,
        panel_index: usize,
    ) -> Result<(), String> {
        let panel = &mut self.panels[panel_index];
        let instance = GetModuleHandleW(null());
        panel.filter_label_hwnd = CreateWindowExW(
            0,
            wide("STATIC").as_ptr(),
            wide("").as_ptr(),
            WS_CHILD,
            0,
            0,
            0,
            0,
            self.hwnd,
            null_mut(),
            instance,
            null_mut(),
        );
        panel.filter_hwnd = CreateWindowExW(
            WS_EX_CLIENTEDGE,
            wide("EDIT").as_ptr(),
            wide("").as_ptr(),
            WS_CHILD | WS_TABSTOP | ES_AUTOHSCROLL as u32,
            0,
            0,
            0,
            0,
            self.hwnd,
            (IDC_FILTER_LEFT + panel_index as i32) as HMENU,
            instance,
            null_mut(),
        );
        if panel.filter_label_hwnd.is_null() || panel.filter_hwnd.is_null() {
            return Err(last_error_message(
                "nie udało się utworzyć pola filtrowania",
            ));
        }
        for control in [panel.filter_label_hwnd, panel.filter_hwnd] {
            SendMessageW(control, 0x0030, self.font as WPARAM, 1);
        }
        SetWindowSubclass(
            panel.filter_hwnd,
            Some(filter_edit_proc),
            panel_index + 1,
            panel_index,
        );
        Ok(())
    }

    pub(super) unsafe fn layout_filter(
        &self,
        panel_index: usize,
        left: i32,
        top: i32,
        width: i32,
    ) -> i32 {
        let panel = &self.panels[panel_index];
        let shown = panel.filter.field_visible();
        let preset = panel.filter.preset_label.as_deref().filter(|_| !panel.filter.editing());
        let show_edit = shown && preset.is_none();
        if shown {
            let panel_name = if panel_index == 0 { "lewy panel" } else { "prawy panel" };
            let label = preset.map_or_else(|| format!("Filtruj {panel_name}"), |name| format!("Filtr, {panel_name} — {name}"));
            SetWindowTextW(panel.filter_label_hwnd, wide(&label).as_ptr());
            ShowWindow(panel.filter_label_hwnd, SW_SHOWNOACTIVATE);
            ShowWindow(panel.filter_hwnd, if show_edit { SW_SHOWNOACTIVATE } else { SW_HIDE });
            MoveWindow(
                panel.filter_label_hwnd,
                left,
                top,
                width,
                FILTER_LABEL_HEIGHT,
                1,
            );
            if show_edit {
                MoveWindow(panel.filter_hwnd, left, top + FILTER_LABEL_HEIGHT, width, FILTER_EDIT_HEIGHT, 1);
                FILTER_HEIGHT
            } else {
                FILTER_LABEL_HEIGHT + 5
            }
        } else {
            ShowWindow(panel.filter_hwnd, SW_HIDE);
            ShowWindow(panel.filter_label_hwnd, SW_HIDE);
            if windows_sys::Win32::UI::WindowsAndMessaging::GetWindowTextLengthW(panel.filter_label_hwnd) != 0 {
                SetWindowTextW(panel.filter_label_hwnd, wide("").as_ptr());
            }
            0
        }
    }

    pub(super) unsafe fn begin_filter_session(&mut self, panel_index: usize) {
        self.activate_panel(panel_index, false);
        let panel = &mut self.panels[panel_index];
        if !panel.filter.editing() {
            let selection = panel.selected_entry().map(FilterSelection::for_entry);
            if !panel.filter.active() {
                panel.filter.prior_selection = selection.clone();
            }
            panel.filter.editing_selection = selection;
            panel.filter.location = Some(panel.location.clone());
            panel.filter.previous_query = Some((panel.filter.query.clone(), panel.filter.preset_label.clone()));
        }
    }

    pub(super) unsafe fn edit_panel_filter(&mut self, panel_index: usize) {
        self.begin_filter_session(panel_index);
        let edit = self.panels[panel_index].filter_hwnd;
        self.layout();
        SetFocus(edit);
        SendMessageW(edit, EM_SETSEL, 0, -1);
    }

    pub(super) unsafe fn apply_filter_preset(&mut self, panel_index: usize, query: String, label: String) {
        self.begin_filter_session(panel_index);
        KillTimer(self.hwnd, FILTER_TIMER_START + panel_index);
        let panel = &mut self.panels[panel_index];
        panel.filter.previous_query = None;
        panel.filter.pending_update = None;
        panel.filter.editing_selection = None;
        panel.filter.set_query(query);
        panel.filter.preset_label = Some(label);
        SetWindowTextW(panel.filter_hwnd, wide(&panel.filter.query).as_ptr());
        self.rebuild_panel(panel_index);
        self.layout();
        self.focus_panel(panel_index, false);
        self.notify_non_interrupting(self.panel_filter_status(panel_index));
        self.update_media_preview_for_focus();
    }

    pub(super) unsafe fn update_panel_filter_text(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        if !panel.filter.editing() {
            return;
        }
        if panel.entries.len() >= LARGE_FILTER {
            let waiting = panel.filter.pending_update.replace(Instant::now() + FILTER_UPDATE_DELAY).is_some();
            if waiting || self.schedule_filter_update(panel_index, FILTER_UPDATE_DELAY) {
                return;
            }
        }
        self.apply_pending_filter_text(panel_index);
    }

    pub(super) unsafe fn update_filter_after_typing(&mut self, panel_index: usize) {
        let Some(deadline) = self.panels[panel_index].filter.pending_update else {
            return;
        };
        let remaining = deadline.saturating_duration_since(Instant::now());
        if !remaining.is_zero() && self.schedule_filter_update(panel_index, remaining) {
            return;
        }
        self.apply_pending_filter_text(panel_index);
    }

    fn schedule_filter_update(&self, panel_index: usize, delay: Duration) -> bool {
        let hwnd = self.hwnd as usize;
        thread::Builder::new().spawn(move || {
            thread::sleep(delay);
            unsafe { PostMessageW(hwnd as HWND, WM_UPDATE_PANEL_FILTER, panel_index, 0) };
        }).is_ok()
    }

    pub(super) unsafe fn apply_pending_filter_text(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        panel.filter.pending_update = None;
        if !panel.filter.editing() {
            return;
        }
        let next = read_window_text(panel.filter_hwnd);
        if next == panel.filter.query {
            return;
        }
        if panel.filter.query.trim() == next.trim() {
            panel.filter.query = next;
            return;
        }
        panel.filter.set_query(next);
        self.restore_filter_anchor_if_clear(panel_index);
        self.rebuild_panel(panel_index);
        self.set_status(self.panel_filter_status(panel_index));
        SetTimer(self.hwnd, FILTER_TIMER_START + panel_index, 280, None);
        self.update_media_preview_for_focus();
    }

    pub(super) unsafe fn announce_filter_after_typing(&mut self, panel_index: usize) {
        KillTimer(self.hwnd, FILTER_TIMER_START + panel_index);
        let panel = &self.panels[panel_index];
        if panel.filter.editing() && GetFocus() == panel.filter_hwnd {
            self.notify_non_interrupting(self.panel_filter_status(panel_index));
        }
    }

    pub(super) unsafe fn finish_panel_filter(&mut self, panel_index: usize, accept: bool) {
        if accept && self.panels[panel_index].filter.pending_update.is_some() {
            self.apply_pending_filter_text(panel_index);
        }
        KillTimer(self.hwnd, FILTER_TIMER_START + panel_index);
        let panel = &mut self.panels[panel_index];
        panel.filter.pending_update = None;
        let Some(previous) = panel.filter.previous_query.take() else {
            return;
        };
        if accept && panel.filter.active() && panel.filter.len(panel.entries.len()) == 0 {
            let message = panel.filter.error().map_or_else(
                || "Brak wyników. Zmień filtr lub naciśnij Escape.".to_owned(),
                |error| format!("{error} Zmień filtr lub naciśnij Escape."),
            );
            panel.filter.previous_query = Some(previous);
            self.notify(message);
            return;
        }
        if !accept {
            if let Some(index) = panel
                .filter
                .editing_selection
                .as_ref()
                .and_then(|saved| saved.index_in(&panel.entries))
            {
                panel.selected = index;
            }
            panel.filter.set_query(previous.0);
            panel.filter.preset_label = previous.1;
            SetWindowTextW(panel.filter_hwnd, wide(&panel.filter.query).as_ptr());
        }
        panel.filter.editing_selection = None;
        self.restore_filter_anchor_if_clear(panel_index);
        if !accept {
            self.rebuild_panel(panel_index);
        }
        self.layout();
        self.focus_panel(panel_index, false);
        self.notify_non_interrupting(self.panel_filter_status(panel_index));
    }

    pub(super) unsafe fn clear_panel_filter(&mut self, panel_index: usize) {
        KillTimer(self.hwnd, FILTER_TIMER_START + panel_index);
        let panel = &mut self.panels[panel_index];
        panel.filter.previous_query = None;
        panel.filter.pending_update = None;
        panel.filter.editing_selection = None;
        panel.filter.set_query(String::new());
        SetWindowTextW(panel.filter_hwnd, wide("").as_ptr());
        self.restore_filter_anchor_if_clear(panel_index);
        self.rebuild_panel(panel_index);
        self.layout();
        self.focus_panel(panel_index, false);
        self.announce_selection();
    }

    pub(super) unsafe fn reset_filter_on_navigation(&mut self, panel_index: usize) {
        let panel = &self.panels[panel_index];
        if panel.filter.location.as_ref().is_some_and(|location| *location != panel.location) {
            self.reset_panel_filter(panel_index);
        }
    }

    pub(super) unsafe fn reset_panel_filter(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        if panel.filter.field_visible() {
            KillTimer(self.hwnd, FILTER_TIMER_START + panel_index);
            panel.filter = PanelFilter::default();
            SetWindowTextW(panel.filter_hwnd, wide("").as_ptr());
            self.layout();
        }
    }

    // A created or renamed item has to stay under the cursor, so a filter that
    // would hide it is removed.
    pub(super) unsafe fn clear_filter_hiding(&mut self, panel_index: usize, name: &str, kind: EntryKind) -> bool {
        if !self.panels[panel_index].filter.hides(name, kind) {
            return false;
        }
        self.reset_panel_filter(panel_index);
        self.rebuild_panel(panel_index);
        true
    }

    pub(super) unsafe fn clear_filter_hiding_rename(&mut self, panel_index: usize, source: &Path, destination: &Path) -> bool {
        let kind = self.panels[panel_index].entries.iter()
            .find(|entry| entry.path.as_deref() == Some(source)).map(|entry| entry.kind);
        kind.is_some_and(|kind| self.clear_filter_hiding(panel_index, &display_name(destination), kind))
    }

    // The cursor already reads the name, so only a removed filter needs the full message.
    pub(super) fn notify_named_item(&mut self, message: String, filter_cleared: bool) {
        if filter_cleared {
            self.notify_result(format!("{message}. Filtr wyczyszczony."));
        } else {
            self.notify_non_interrupting(message);
        }
    }

    fn restore_filter_anchor_if_clear(&mut self, panel_index: usize) {
        let panel = &mut self.panels[panel_index];
        if !panel.filter.active() {
            if let Some(index) = panel
                .filter
                .prior_selection
                .as_ref()
                .and_then(|saved| saved.index_in(&panel.entries))
            {
                panel.selected = index;
            }
            if !panel.filter.editing() {
                panel.filter.prior_selection = None;
                panel.filter.location = None;
            }
        }
    }

    fn panel_filter_status(&self, panel_index: usize) -> String {
        let panel = &self.panels[panel_index];
        if let Some(error) = panel.filter.error() {
            return error.to_string();
        }
        if !panel.filter.active() {
            return "Filtr wyczyszczony".to_string();
        }
        let displayed = panel.filter.len(panel.entries.len());
        let visible_marked = panel
            .visible_entries()
            .filter_map(|entry| entry.path.as_ref())
            .filter(|path| panel.marked.contains(*path))
            .collect::<HashSet<_>>()
            .len();
        let hidden = panel.marked.len().saturating_sub(visible_marked);
        let status = if let Some(label) = &panel.filter.preset_label {
            if displayed == 0 { format!("{label}. Brak wyników") } else { label.clone() }
        } else if displayed == 0 {
            "Brak wyników".to_string()
        } else {
            pluralized_elements(displayed)
        };
        if hidden == 0 {
            status
        } else {
            format!("{status}. Ukryte zaznaczenia: {hidden}")
        }
    }
}

unsafe extern "system" fn filter_edit_proc(
    hwnd: HWND,
    message: u32,
    wparam: WPARAM,
    lparam: LPARAM,
    subclass_id: usize,
    index: usize,
) -> LRESULT {
    if message == WM_KEYDOWN {
        let finish = match (wparam as u16, panel_key_modifiers()) {
            (VK_RETURN | VK_DOWN | VK_TAB, Modifiers::NONE) | (VK_TAB, Modifiers::SHIFT) => {
                Some(true)
            }
            (VK_ESCAPE, Modifiers::NONE) => Some(false),
            _ => None,
        };
        if let Some(accept) = finish {
            let owner = windows_sys::Win32::UI::WindowsAndMessaging::GetParent(hwnd);
            PostMessageW(
                owner,
                WM_FINISH_PANEL_FILTER,
                usize::from(accept),
                index as LPARAM,
            );
            return 0;
        }
    } else if message == WM_NCDESTROY {
        RemoveWindowSubclass(hwnd, Some(filter_edit_proc), subclass_id);
    }
    DefSubclassProc(hwnd, message, wparam, lparam)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn file(name: &str) -> PanelEntry {
        let mut entry = PanelEntry::loading();
        entry.name = name.to_string();
        entry.kind = EntryKind::File;
        entry.path = Some(PathBuf::from(name));
        entry
    }

    #[test]
    fn automatic_refresh_preserves_filter_cursor_and_hidden_marks() {
        let root = PathBuf::from(r"C:\Dokumenty");
        let mut panel = PanelModel::new("Test", PanelLocation::Filesystem(root.clone()), root, false).unwrap();
        let view = ViewOptions::default();
        let mut rows = vec![file("b.txt"), file("c.txt"), file("hidden.wav")];
        panel.filter.set_query("txt".into());
        panel.replace_local_rows(rows.clone(), view);
        panel.selected = 1;
        panel.marked.extend(["b.txt", "hidden.wav"].map(PathBuf::from));
        rows.insert(0, file("a.txt"));
        assert_eq!(panel.replace_local_rows(rows.clone(), view), (0, 0, 1));
        assert_eq!(panel.selected_entry().unwrap().name, "b.txt");
        assert_eq!(panel.marked.len(), 2);
        rows[1].size_bytes = Some(42);
        let (start, end, _) = panel.replace_local_rows(rows.clone(), view);
        assert_eq!(start, end);
        assert_eq!(panel.selected_entry().unwrap().size_bytes, Some(42));
        rows.remove(1);
        panel.replace_local_rows(rows, view);
        assert_eq!(panel.selected_entry().unwrap().name, "c.txt");
        assert_eq!(panel.marked, HashSet::from([PathBuf::from("hidden.wav")]));
        assert_eq!(panel.filter.query, "txt");
        assert_eq!(panel.visible_entries().count(), 2);
    }

    #[test]
    fn native_panel_and_filter_keep_separate_accessibility_labels() {
        use windows_sys::Win32::UI::WindowsAndMessaging::{GW_HWNDPREV, GetWindow, GetWindowTextLengthW};

        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        unsafe {
            let parent = CreateWindowExW(
                0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 800, 600,
                null_mut(), null_mut(), GetModuleHandleW(null()), null(),
            );
            assert!(!parent.is_null());
            app.hwnd = parent;
            app.create_controls().unwrap();
            for index in 0..2 {
                let panel = &app.panels[index];
                assert_eq!(GetWindow(panel.list_hwnd, GW_HWNDPREV), panel.label_hwnd);
                assert_eq!(GetWindow(panel.filter_hwnd, GW_HWNDPREV), panel.filter_label_hwnd);
                let filter_label = panel.filter_label_hwnd;
                assert_eq!(GetWindowTextLengthW(filter_label), 0);
                app.panels[index].filter.previous_query = Some((String::new(), None));
                app.layout();
                assert!(GetWindowTextLengthW(filter_label) > 0);
                app.panels[index].filter.previous_query = None;
                app.layout();
                assert_eq!(GetWindowTextLengthW(filter_label), 0);
            }
            DestroyWindow(parent);
        }
    }

    #[test]
    fn projection_keeps_model_order_and_accepts_chunks() {
        let entries = [
            file("Żółty most"),
            file("Biały most"),
            file("ŻÓŁTY dom"),
            PanelEntry::loading(),
        ];
        let mut filter = PanelFilter::default();
        filter.set_query("żółty".into());
        filter.rebuild(&entries[..2]);
        filter.append(&entries, 2);
        assert_eq!(
            filter.indices(entries.len()).collect::<Vec<_>>(),
            vec![0, 2]
        );
        assert_eq!(filter.row_index(2, entries.len()), Some(1));
        assert_eq!(filter.row_index(1, entries.len()), None);
        filter.set_query("biały".into());
        filter.rebuild(&entries);
        assert_eq!(filter.entry_index(0, entries.len()), Some(1));
    }

    #[test]
    fn a_filter_is_cleared_only_for_a_new_item_it_would_hide() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        unsafe {
            let parent = CreateWindowExW(
                0, wide("STATIC").as_ptr(), null(), 0, 0, 0, 800, 600,
                null_mut(), null_mut(), GetModuleHandleW(null()), null(),
            );
            assert!(!parent.is_null());
            app.hwnd = parent;
            app.create_controls().unwrap();
            app.panels[0].entries = vec![file("jeden.txt"), file("kadr.png")];
            let filter = |app: &mut AppState, query: &str, preset: Option<&str>| {
                let panel = &mut app.panels[0];
                panel.filter.set_query(query.into());
                panel.filter.preset_label = preset.map(str::to_owned);
                panel.filter.rebuild(&panel.entries);
            };
            assert!(!app.clear_filter_hiding(0, "Nowy", EntryKind::Directory));
            filter(&mut app, "txt", None);
            assert!(!app.clear_filter_hiding(0, "dwa.txt", EntryKind::File));
            assert!(app.panels[0].filter.active());
            assert!(!app.clear_filter_hiding_rename(0, Path::new("jeden.txt"), Path::new("trzy.txt")));
            assert!(app.clear_filter_hiding_rename(0, Path::new("jeden.txt"), Path::new("jeden.md")));
            assert!(!app.panels[0].filter.active());
            assert_eq!(app.panels[0].visible_entries().count(), 2);
            // A preset lists files only, so it hides every folder.
            filter(&mut app, "txt", Some("Dokumenty"));
            assert!(app.clear_filter_hiding(0, "txt", EntryKind::Directory));
            assert!(!app.panels[0].filter.active());
            app.notify_named_item("utworzono katalog txt".into(), true);
            assert_eq!(app.status_line, "utworzono katalog txt. Filtr wyczyszczony.");
            DestroyWindow(parent);
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn filter_count_and_folder_count_are_independent() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let panel = &mut app.panels[0];
        panel.location = PanelLocation::Filesystem(PathBuf::from(r"C:\Dokumenty"));
        let mut parent = file("..");
        parent.kind = EntryKind::Parent;
        panel.entries = vec![parent, file("jeden.txt"), file("dwa.txt"), file("kadr.png")];
        let enable_count = ViewOptions { announce_folder_item_count: true, ..ViewOptions::default() };
        assert_eq!(panel.folder_count_announcement(ViewOptions::default()), None);
        assert_eq!(panel.folder_count_announcement(enable_count).as_deref(), Some("3 elementy"));

        panel.filter.set_query("txt".into());
        panel.filter.preset_label = Some("Dokumenty".into());
        panel.filter.rebuild(&panel.entries);
        assert_eq!(panel.folder_count_announcement(ViewOptions::default()), None);
        assert_eq!(panel.folder_count_announcement(enable_count).as_deref(), Some("2 elementy"));
        assert_eq!(app.panel_filter_status(0), "Dokumenty");
        app.panels[0].filter.set_query("flac".into());
        app.panels[0].filter.preset_label = Some("Audio".into());
        app.panels[0].filter.rebuild(&app.panels[0].entries);
        assert_eq!(app.panel_filter_status(0), "Audio. Brak wyników");
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn file_operations_never_pick_a_hidden_mark_or_fall_back_to_the_cursor() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let panel = &mut app.panels[0];
        panel.entries = vec![file("jeden.txt"), file("dwa.md")];
        panel.selected = 0;
        panel.marked.insert(PathBuf::from("dwa.md"));
        panel.filter.set_query("txt".into());
        panel.filter.rebuild(&panel.entries);
        assert_eq!(
            app.current_targets(0),
            Err(HIDDEN_MARKS_MESSAGE.into())
        );
        for action in [PanelAction::Copy, PanelAction::Move, PanelAction::CopyPath, PanelAction::SystemContextMenu] {
            assert_eq!(app.action_unavailable(0, action), Some(HIDDEN_MARKS_MESSAGE));
        }
        assert_eq!(
            app.action_unavailable(0, PanelAction::UnmarkAll),
            Some("Brak widocznych zaznaczeń. Wyczyść filtr, aby je zobaczyć")
        );
        app.panels[0].marked.insert(PathBuf::from("jeden.txt"));
        assert_eq!(
            app.current_targets(0).unwrap(),
            vec![PathBuf::from("jeden.txt")]
        );
        assert!(app.panels[0].marked.contains(&PathBuf::from("dwa.md")));
        assert_eq!(
            app.current_targets(1),
            Err("wybierz plik lub katalog".into())
        );

        let panel = &mut app.panels[0];
        panel.filter.set_query("nieznana nazwa".into());
        panel.filter.rebuild(&panel.entries);
        for action in [PanelAction::MarkAll, PanelAction::InvertMarks, PanelAction::MarkByName, PanelAction::MarkByExtension] {
            assert_eq!(app.action_unavailable(0, action), Some("Brak pozycji do zaznaczenia"));
        }
        for action in [PanelAction::SelectFirst, PanelAction::SelectLast] {
            assert_eq!(app.action_unavailable(0, action), Some("Lista jest pusta"));
        }
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }

    #[test]
    fn shortcut_help_uses_assignments_and_escape_does_not_clear_filters() {
        let mut app = AppState::with_settings(AppSettings::default()).unwrap();
        let panel = &mut app.panels[0];
        panel.location = PanelLocation::Filesystem(PathBuf::from(r"C:\Próba"));
        let mut directory = file("Folder.pdf");
        directory.kind = EntryKind::Directory;
        panel.entries = vec![file("jeden.PDF"), directory, file("dwa.pdf.bak")];
        panel.filter.set_query(r"re:\.pdf\z".into());
        panel.filter.preset_label = Some("Pliki .pdf".into());
        panel.filter.rebuild(&panel.entries);
        panel.selected = 0;
        assert_eq!(panel.filter.indices(panel.entries.len()).collect::<Vec<_>>(), vec![0]);
        assert_eq!(app.shortcut_action(b'5' as u16, Modifiers::ALT_SHIFT), Some(PanelAction::QuickFilterSlot(5)));
        assert_eq!(app.shortcut_action(b'0' as u16, Modifiers::ALT_SHIFT), Some(PanelAction::ClearPanelFilter));
        assert_eq!(app.action_unavailable(0, PanelAction::QuickFilterSlot(5)), None);
        assert!(app.action_unavailable(0, PanelAction::QuickFilterSlot(6)).is_some());
        assert_eq!(app.action_unavailable(0, PanelAction::ExitSearch), Some("Ten panel nie pokazuje wyników wyszukiwania"));
        assert!(app.menu_command_available(0, IDM_QUICK_FILTERS));
        assert!(app.menu_command_available(0, IDM_CLEAR_PANEL_FILTER));
        assert!(!app.menu_command_available(1, IDM_CLEAR_PANEL_FILTER));
        unsafe {
            DeleteObject(app.font as _);
            DeleteObject(app.background_brush as _);
        }
    }
}
