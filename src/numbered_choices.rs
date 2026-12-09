use super::Modifiers;
use windows_sys::Win32::Foundation::HWND;
use windows_sys::Win32::UI::Input::KeyboardAndMouse::{VK_NUMPAD1, VK_NUMPAD9};
use windows_sys::Win32::UI::WindowsAndMessaging::{GW_OWNER, GetWindow, WM_CHAR, WM_KEYDOWN};

pub(super) unsafe fn owner_app(mut window: HWND) -> Option<&'static mut super::AppState> {
    while !window.is_null() {
        if let Some(app) = super::app_state_mut(window) {
            return Some(app);
        }
        window = GetWindow(window, GW_OWNER);
    }
    None
}

pub(super) unsafe fn requires_enter(owner: HWND) -> bool {
    owner_app(owner)
        .is_some_and(|app| app.view_options.confirm_numbered_choice_with_enter)
}

pub(super) fn index_for_dialog_message(message: u32, key: usize, modifiers: Modifiers) -> Option<usize> {
    let key = u16::try_from(key).ok()?;
    match message {
        WM_KEYDOWN => index_for_key(key, modifiers),
        // Text input is already translated. A modifier's current state can come
        // from the previous keystroke when a reader sends a character separately.
        WM_CHAR if (u16::from(b'1')..=u16::from(b'9')).contains(&key) => index_for_key(key, Modifiers::NONE),
        _ => None,
    }
}

pub(super) fn index_for_key(key: u16, modifiers: Modifiers) -> Option<usize> {
    if modifiers != Modifiers::NONE {
        return None;
    }
    if (u16::from(b'1')..=u16::from(b'9')).contains(&key) {
        Some(usize::from(key - u16::from(b'1')))
    } else if (VK_NUMPAD1..=VK_NUMPAD9).contains(&key) {
        Some(usize::from(key - VK_NUMPAD1))
    } else {
        None
    }
}

pub(super) fn label(index: usize, name: &str) -> String {
    if index < 9 {
        format!("{}. {name}", index + 1)
    } else {
        name.to_owned()
    }
}

pub(super) fn instruction(count: usize, require_enter: bool) -> String {
    let choose = match count.min(9) {
        0 => return String::new(),
        1 => "Naciśnij cyfrę 1, aby wybrać opcję.".to_owned(),
        last => format!("Wybierz opcję cyfrą od 1 do {last}."),
    };
    if require_enter {
        format!("{choose} Enter zatwierdza. Escape anuluje.")
    } else {
        format!("{choose} Naciśnięcie cyfry od razu wykonuje wybór. Escape anuluje.")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_unmodified_digits_one_through_nine_select_a_choice() {
        for offset in 0..9 {
            let key = u16::from(b'1') + offset;
            assert_eq!(
                index_for_key(key, Modifiers::NONE),
                Some(usize::from(offset))
            );
            assert_eq!(
                index_for_key(VK_NUMPAD1 + offset, Modifiers::NONE),
                Some(usize::from(offset))
            );
            for modifier in [
                Modifiers::CONTROL,
                Modifiers::ALT,
                Modifiers::SHIFT,
                Modifiers::CONTROL_SHIFT_ALT,
            ] {
                assert_eq!(index_for_key(key, modifier), None);
            }
        }
        assert_eq!(index_for_key(u16::from(b'0'), Modifiers::NONE), None);
        assert_eq!(index_for_key(u16::from(b'A'), Modifiers::NONE), None);
        assert_eq!(label(2, "EdSharp"), "3. EdSharp");
        assert_eq!(label(9, "EdSharp"), "EdSharp");
    }

    #[test]
    fn a_digit_delivered_as_text_selects_the_same_choice_as_a_virtual_key() {
        assert_eq!(index_for_dialog_message(WM_CHAR, usize::from(b'2'), Modifiers::NONE), Some(1));
        assert_eq!(index_for_dialog_message(WM_CHAR, usize::from(b'2'), Modifiers::CONTROL_SHIFT), Some(1));
        assert_eq!(index_for_dialog_message(WM_CHAR, usize::from(b'!'), Modifiers::SHIFT), None);
        assert_eq!(index_for_dialog_message(WM_KEYDOWN, usize::from(b'2'), Modifiers::CONTROL_SHIFT), None);
        assert_eq!(index_for_dialog_message(WM_CHAR, usize::from(VK_NUMPAD1), Modifiers::NONE), None);
        assert_eq!(index_for_dialog_message(WM_KEYDOWN, usize::from(VK_NUMPAD1), Modifiers::NONE), Some(0));
    }

    #[test]
    fn numbered_help_matches_the_confirmation_setting() {
        assert!(instruction(2, false).contains("od razu wykonuje wybór"));
        assert!(!instruction(2, false).contains("Enter zatwierdza"));
        assert!(instruction(2, true).contains("Enter zatwierdza"));
    }
}
