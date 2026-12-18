//! Native checkboxes, not a stringified application model. Changes are made
//! to the parent's draft only. The profile is saved by the original dialog.
use super::*;
use crate::detail_order::{CAPACITY, SCOPES, Scope};
use windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_UP;

pub(super) const GROUP_LABEL: &str = "Miejsce odczytu";
const GROUP: u16 = 3860;
const FIRST: u16 = 3861;
const RESET: u16 = 3871;
pub(super) const RESTORE_GROUP: u32 = WM_APP + 43;
const HINT: &str = "Spacja zmienia zaznaczenie. Alt ze strzałką w górę lub w dół przesuwa pole. Enter zapisuje, Escape anuluje zmiany.";
#[derive(Default)]
pub(super) struct ReadingPage {
    pub(super) group: HWND,
    label: HWND,
    hint: HWND,
    boxes: [HWND; CAPACITY],
    reset: HWND,
    before_drop: Option<usize>,
}
impl ReadingPage {
    pub(super) unsafe fn create(
        &mut self,
        control: &impl Fn(&str, &str, u16, u32, [i32; 4]) -> HWND,
    ) -> bool {
        self.label = control("STATIC", GROUP_LABEL, 0, WS_GROUP, [26, 49, 696, 18]);
        self.group = control(
            "COMBOBOX",
            "",
            GROUP,
            WS_TABSTOP | WS_VSCROLL | CBS_DROPDOWNLIST as u32,
            [26, 70, 696, 232],
        );
        for scope in SCOPES {
            if SendMessageW(
                self.group,
                CB_ADDSTRING,
                0,
                wide(scope.label()).as_ptr() as LPARAM,
            ) < 0
            {
                return false;
            }
        }
        SendMessageW(self.group, CB_SETCURSEL, 0, 0);
        self.hint = control("STATIC", HINT, 0, 0, [26, 99, 696, 36]);
        for (i, handle) in self.boxes.iter_mut().enumerate() {
            *handle = control(
                "BUTTON",
                "",
                FIRST + i as u16,
                WS_TABSTOP | BS_AUTOCHECKBOX as u32,
                [26, 135 + i as i32 * 24, 690, 23],
            );
        }
        self.reset = control(
            "BUTTON",
            "Przywróć ustawienia tego miejsca",
            RESET,
            WS_TABSTOP | BS_PUSHBUTTON as u32,
            [26, 382, 390, 30],
        );
        self.boxes
            .iter()
            .chain([&self.group, &self.label, &self.hint, &self.reset])
            .all(|h| !h.is_null())
    }
    unsafe fn scope(&self) -> Scope {
        SCOPES
            .get(SendMessageW(self.group, CB_GETCURSEL, 0, 0) as usize)
            .copied()
            .unwrap_or(Scope::File)
    }
    pub(super) unsafe fn tab_order(&self, order: &mut Vec<HWND>) {
        order.push(self.group);
        order.extend_from_slice(&self.boxes[..self.scope().fields().len()]);
        order.push(self.reset);
    }
    pub(super) unsafe fn render(&self, view: ViewOptions, visible: bool) {
        let vis = if visible { SW_SHOW } else { SW_HIDE };
        for h in [self.label, self.group, self.hint, self.reset] {
            ShowWindow(h, vis);
        }
        let scope = self.scope();
        let n = scope.fields().len();
        for (i, &h) in self.boxes.iter().enumerate() {
            if !visible || i >= n {
                ShowWindow(h, SW_HIDE);
                continue;
            }
            let field = view.detail_field(scope, i);
            let name = format!("{}, {} z {n}", field.label(scope), i + 1);
            SetWindowTextW(h, wide(&name).as_ptr());
            SendMessageW(h, BM_SETCHECK, usize::from(view.reads(scope, field)), 0);
            ShowWindow(h, SW_SHOW);
        }
    }
}

impl Dialog<'_> {
    pub(super) unsafe fn read_checks(&mut self) {
        self.draft.update_checks(
            self.checks
                .map(|hwnd| SendMessageW(hwnd, BM_GETCHECK, 0, 0) == BST_CHECKED as isize),
        );
    }
    unsafe fn sync_checks(&self) {
        for (handle, value) in self.checks.iter().zip(self.draft.checks()) {
            SendMessageW(*handle, BM_SETCHECK, usize::from(value), 0);
        }
    }
    pub(super) unsafe fn restore_reading_group(&self, index: usize) {
        SendMessageW(self.reading.group, CB_SETCURSEL, index, 0);
        self.reading
            .render(self.draft.view, self.page == READING_PAGE);
    }
    pub(super) unsafe fn reading_event(&mut self, hwnd: HWND, id: u16, code: u16) -> bool {
        if self.page != READING_PAGE {
            return false;
        }
        let current = self.reading.scope();
        match id {
            GROUP => match code {
                c if c == CBN_DROPDOWN as u16 => self.reading.before_drop = Some(current as usize),
                c if c == CBN_SELENDCANCEL as u16 => {
                    if let Some(at) = self.reading.before_drop.take() {
                        PostMessageW(hwnd, RESTORE_GROUP, at, 0);
                    }
                }
                c if c == CBN_CLOSEUP as u16 => self.reading.before_drop = None,
                c if c == CBN_SELCHANGE as u16 => self.reading.render(self.draft.view, true),
                _ => {}
            },
            RESET if code == BN_CLICKED as u16 => {
                self.draft.view.reset_scope(current);
                self.sync_checks();
                self.reading.render(self.draft.view, true);
                SetFocus(self.reading.group);
                self.nvda
                    .speak_non_interrupting("Przywrócono kolejność i wybór pól.");
            }
            n if (FIRST..RESET).contains(&n) && code == BN_CLICKED as u16 => {
                let at = usize::from(n - FIRST);
                if at < current.fields().len() {
                    let field = self.draft.view.detail_field(current, at);
                    let on = SendMessageW(self.reading.boxes[at], BM_GETCHECK, 0, 0)
                        == BST_CHECKED as isize;
                    if !on
                        && matches!(current, Scope::File | Scope::Directory)
                        && current
                            .fields()
                            .iter()
                            .all(|&f| f == field || !self.draft.view.reads(current, f))
                    {
                        SendMessageW(self.reading.boxes[at], BM_SETCHECK, 1, 0);
                        self.nvda
                            .speak_non_interrupting("Pozostaw przynajmniej jedno pole.");
                    } else {
                        self.draft.view.set_field(current, field, on);
                        self.sync_checks();
                    }
                }
            }
            _ => return false,
        }
        true
    }
    pub(super) unsafe fn reading_key(&mut self, focused: HWND, key: u16, mods: Modifiers) -> bool {
        if self.page != READING_PAGE {
            return false;
        }
        if focused == self.reading.group
            && mods == Modifiers::NONE
            && matches!(key, VK_RETURN | VK_ESCAPE)
        {
            if SendMessageW(focused, CB_GETDROPPEDSTATE, 0, 0) != 0 {
                if key == VK_RETURN {
                    return false;
                }
                let old = self.reading.before_drop.take();
                SendMessageW(focused, CB_SHOWDROPDOWN, 0, 0);
                if let Some(at) = old {
                    self.restore_reading_group(at);
                }
                return true;
            }
            if key == VK_RETURN {
                SendMessageW(focused, CB_SHOWDROPDOWN, 1, 0);
                return true;
            }
            return false;
        }
        if let Some(pos) = self.reading.boxes.iter().position(|&h| h == focused) {
            if key == VK_RETURN && mods == Modifiers::NONE {
                self.event = SAVE;
                return true;
            }
            if mods.alt && !mods.shift && !mods.control && matches!(key, VK_UP | VK_DOWN) {
                let scope = self.reading.scope();
                let next = if key == VK_UP {
                    pos.saturating_sub(1)
                } else {
                    (pos + 1).min(scope.fields().len() - 1)
                };
                if pos != next {
                    self.draft.view.move_field(scope, pos, next);
                    self.reading.render(self.draft.view, true);
                    SetFocus(self.reading.boxes[next]);
                }
                return true;
            }
        }
        false
    }
}
