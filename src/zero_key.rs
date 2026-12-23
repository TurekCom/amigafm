//! Some keyboard layouts swallow the top-row zero after Ctrl+Shift.
//! Check only while those modifiers are held in a foreground file list.
//! Return a normal panel key so help, custom bindings and availability still apply.
use super::*;
use std::sync::atomic::AtomicUsize;
use windows_sys::Win32::UI::{
    Input::KeyboardAndMouse::{GetAsyncKeyState, IsWindowEnabled, VK_LWIN, VK_RWIN},
    WindowsAndMessaging::{WM_KEYUP, WM_SYSKEYDOWN, WM_SYSKEYUP, WM_TIMER},
};

const ZERO: u16 = b'0' as u16;

// The timer belongs to the window thread, not to a window.
static TIMER: AtomicUsize = AtomicUsize::new(0);

// The main loop consumes its own ticks. A tick is dispatched here only from the
// loop of a dialog opened with Ctrl+Shift, where nobody needs the timer.
unsafe extern "system" fn stop_in_dialog(_: HWND, _: u32, id: usize, _: u32) {
    KillTimer(null_mut(), id);
    let _ = TIMER.compare_exchange(id, 0, Ordering::Relaxed, Ordering::Relaxed);
}

#[derive(Default)]
pub(super) struct ZeroKey {
    held: bool,
}

impl ZeroKey {
    fn edge(&mut self, down: bool, eligible: bool) -> bool {
        let was_held = std::mem::replace(&mut self.held, down);
        down && !was_held && eligible
    }

    unsafe fn stop(&mut self) {
        let timer = TIMER.swap(0, Ordering::Relaxed);
        if timer != 0 {
            KillTimer(null_mut(), timer);
        }
    }

    pub(super) unsafe fn filter(&mut self, hwnd: HWND, msg: &mut MSG) -> bool {
        let timer = TIMER.load(Ordering::Relaxed);
        let tick =
            timer != 0 && msg.hwnd.is_null() && msg.message == WM_TIMER && msg.wParam == timer;
        let key = msg.wParam as u16;
        if !tick
            && matches!(
                msg.message,
                WM_KEYDOWN | WM_SYSKEYDOWN | WM_KEYUP | WM_SYSKEYUP
            )
        {
            let down = matches!(msg.message, WM_KEYDOWN | WM_SYSKEYDOWN);
            if key == ZERO {
                let fresh = self.edge(down, true);
                return down && !fresh && panel_key_modifiers() == Modifiers::CONTROL_SHIFT;
            }
            if !matches!(key, VK_CONTROL | VK_SHIFT) {
                return false;
            }
        } else if !tick {
            return false;
        }
        let focused = GetFocus();
        let active = GetForegroundWindow() == hwnd
            && IsWindowEnabled(hwnd) != 0
            && app_state_mut(hwnd).is_some_and(|app| {
                app.panels.iter().any(|panel| panel.list_hwnd == focused)
                    && app.shortcut_action(ZERO, Modifiers::CONTROL_SHIFT)
                        == Some(PanelAction::FavoriteSlot(0))
            });
        let mods = panel_key_modifiers();
        if !active || !mods.control || !mods.shift {
            self.stop();
            return tick;
        }
        if !tick {
            if timer == 0 {
                self.held = GetKeyState(i32::from(ZERO)) < 0;
                TIMER.store(
                    SetTimer(null_mut(), 0, 20, Some(stop_in_dialog)),
                    Ordering::Relaxed,
                );
            }
            return false;
        }
        let pressed = |vk: u16| GetAsyncKeyState(i32::from(vk)) < 0;
        if !pressed(VK_CONTROL) || !pressed(VK_SHIFT) {
            self.stop();
            return true;
        }
        let eligible = mods == Modifiers::CONTROL_SHIFT
            && !pressed(VK_MENU)
            && !pressed(VK_LWIN)
            && !pressed(VK_RWIN);
        if !self.edge(pressed(ZERO), eligible) {
            return true;
        }
        msg.hwnd = focused;
        msg.message = WM_KEYDOWN;
        msg.wParam = usize::from(ZERO);
        msg.lParam = 1;
        false
    }
}

impl Drop for ZeroKey {
    fn drop(&mut self) {
        unsafe { self.stop() }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn one_press_even_when_both_routes_deliver_zero() {
        for first in [true, false] {
            let mut keys = ZeroKey::default();
            assert!(keys.edge(true, true));
            assert!(!keys.edge(true, first));
            assert!(!keys.edge(true, true));
            assert!(!keys.edge(false, true));
            assert!(keys.edge(true, true));
        }
    }

    #[test]
    fn releasing_alt_after_assignment_does_not_open_the_favorite() {
        let mut keys = ZeroKey::default();
        assert!(!keys.edge(true, false));
        assert!(!keys.edge(true, true));
        assert!(!keys.edge(false, false));
        assert!(keys.edge(true, true));
    }

    #[test]
    fn zero_uses_the_same_chord_as_the_favorites_menu_and_help() {
        let mut bindings = shortcut_bindings::Bindings::default();
        let open = PanelAction::FavoriteSlot(0);
        let assign = PanelAction::AssignFavoriteSlot(0);
        let chord = Modifiers::CONTROL_SHIFT;
        assert_eq!(favorites::SLOT_ORDER[9], 0);
        assert_eq!(favorites::slot_key(0), ZERO);
        assert_eq!(bindings.action_for_key(ZERO, chord), Some(open));
        assert_eq!(
            bindings.action_for_key(ZERO, Modifiers::CONTROL_SHIFT_ALT),
            Some(assign)
        );
        assert!(bindings.bindings().any(|(a, k, label)| a == open
            && k == shortcut_bindings::KeyChord::new(ZERO, chord)
            && label == "Ctrl+Shift+0"));
        bindings.replace(open, Vec::new());
        assert_eq!(bindings.action_for_key(ZERO, chord), None);
    }
}
