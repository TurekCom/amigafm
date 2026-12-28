use std::collections::BTreeMap;

use windows_sys::Win32::UI::Input::KeyboardAndMouse::{
    VK_APPS, VK_BACK, VK_DELETE, VK_DOWN, VK_END, VK_ESCAPE, VK_F1, VK_F4, VK_F10, VK_F24, VK_HOME,
    VK_INSERT, VK_LEFT, VK_NEXT, VK_OEM_COMMA, VK_OEM_MINUS, VK_OEM_PERIOD, VK_OEM_PLUS, VK_PRIOR, VK_RETURN, VK_RIGHT, VK_SPACE, VK_TAB,
    VK_UP,
};

use super::{Deserialize, Modifiers, PanelAction, Serialize, panel_commands};

pub(super) const LAYOUT_VERSION: u32 = 2;

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
pub(super) struct KeyChord {
    key: u16,
    modifiers: Modifiers,
}

impl KeyChord {
    pub const fn new(key: u16, modifiers: Modifiers) -> Self {
        Self { key, modifiers }
    }

    fn key_name(self) -> Option<String> {
        let name = match self.key {
            VK_APPS => "Menu kontekstowe",
            VK_BACK => "Backspace",
            VK_DELETE => "Delete",
            VK_DOWN => "strzałka w dół",
            VK_END => "End",
            VK_ESCAPE => "Escape",
            VK_HOME => "Home",
            VK_INSERT => "Insert",
            VK_LEFT => "strzałka w lewo",
            VK_NEXT => "Page Down",
            VK_OEM_COMMA => "przecinek",
            VK_OEM_MINUS => "minus",
            VK_OEM_PERIOD => "kropka",
            VK_OEM_PLUS => "równa się",
            VK_PRIOR => "Page Up",
            VK_RETURN => "Enter",
            VK_RIGHT => "strzałka w prawo",
            VK_SPACE => "Spacja",
            VK_TAB => "Tab",
            VK_UP => "strzałka w górę",
            VK_F1..=VK_F24 => return Some(format!("F{}", self.key - VK_F1 + 1)),
            0x30..=0x39 | 0x41..=0x5a => {
                return char::from_u32(u32::from(self.key)).map(|ch| ch.to_string());
            }
            _ => return None,
        };
        Some(name.to_string())
    }

    pub fn label(self) -> Option<String> {
        let mut parts = Vec::new();
        if self.modifiers.control {
            parts.push("Ctrl");
        } else if self.modifiers.alt {
            parts.push("Alt");
        }
        if self.modifiers.shift {
            parts.push("Shift");
        }
        if self.modifiers.control && self.modifiers.alt {
            parts.push("lewy Alt");
        }
        let key = self.key_name()?;
        parts.push(&key);
        Some(parts.join("+"))
    }

    pub fn can_assign(self) -> bool {
        let mods = self.modifiers;
        if self.key_name().is_none()
            || matches!(self.key, VK_ESCAPE | VK_TAB | VK_INSERT)
            || self == Self::new(VK_F4, Modifiers::ALT)
            || self == Self::new(VK_F10, Modifiers::NONE)
            || (!mods.control && !mods.shift && mods.alt && (0x30..=0x39).contains(&self.key))
            || (mods == Modifiers::ALT && (0x41..=0x5a).contains(&self.key))
        {
            return false;
        }
        (VK_F1..=VK_F24).contains(&self.key)
            || self.key == VK_DELETE
            || mods.control
            || mods.alt
            || (mods.shift && self.key == VK_RETURN)
    }
}

#[derive(Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(transparent)]
pub(super) struct Bindings(BTreeMap<u16, Vec<KeyChord>>);

fn id(action: PanelAction) -> u16 {
    action.as_wparam() as u16
}

pub(super) fn editable(action: PanelAction) -> bool {
    !matches!(
        action,
        PanelAction::Open
            | PanelAction::Up
            | PanelAction::SwitchPanel
            | PanelAction::ToggleMark
            | PanelAction::ExtendSelection(_)
            | PanelAction::ExtendToEdge(_)
            | PanelAction::SelectFirst
            | PanelAction::SelectLast
            | PanelAction::SelectPage(_)
            | PanelAction::ExitSearch
    )
}

pub(super) fn actions() -> impl Iterator<Item = PanelAction> {
    let mut ids = std::collections::HashSet::new();
    panel_commands::menu_actions()
        .chain(panel_commands::default_bindings().map(|(action, _, _)| action))
        .filter(move |&action| ids.insert(id(action)))
}

impl Bindings {
    pub fn from_saved_layout(mut self, version: u32) -> Self {
        if version == 0
            && !self.0.contains_key(&id(PanelAction::DeletePermanently))
            && let Some(chords) = self.0.get_mut(&id(PanelAction::Delete))
        {
            let shift_delete = KeyChord::new(VK_DELETE, Modifiers::SHIFT);
            let permanent = chords.contains(&shift_delete);
            chords.retain(|&chord| chord != shift_delete);
            if !permanent {
                self.0.insert(id(PanelAction::DeletePermanently), Vec::new());
            }
        }
        if version < 2 {
            use super::cloud_folders::Provider;
            for provider in [Provider::OneDrive, Provider::GoogleDrive, Provider::ICloudDrive] {
                if self.has_override(PanelAction::GoToCloud(provider)) {
                    // This user already customized the old cloud shortcut. Keep its explicit layout.
                    self.0.entry(id(PanelAction::CloudWindowsMenu(provider))).or_default();
                }
            }
        }
        self.normalized()
    }

    pub fn default_chords(action: PanelAction) -> Vec<KeyChord> {
        panel_commands::default_bindings()
            .filter_map(|(candidate, chord, _)| (candidate == action).then_some(chord))
            .collect()
    }

    pub fn chord_limit(action: PanelAction) -> usize {
        if action == PanelAction::Delete { 2 } else { Self::default_chords(action).len().max(1) }
    }

    /// The keys of a command after changing one of them. The place after the last one adds a key.
    pub fn with_changed_chord(&self, action: PanelAction, place: usize, chord: KeyChord) -> Vec<KeyChord> {
        let mut chords = self.chords(action);
        match chords.get_mut(place) {
            Some(old) => *old = chord,
            None => chords.push(chord),
        }
        chords
    }

    pub fn chords(&self, action: PanelAction) -> Vec<KeyChord> {
        self.0
            .get(&id(action))
            .cloned()
            .unwrap_or_else(|| Self::default_chords(action))
    }

    pub fn bindings(&self) -> impl Iterator<Item = (PanelAction, KeyChord, String)> + '_ {
        panel_commands::default_bindings()
            .filter(|(action, _, _)| !self.0.contains_key(&id(*action)))
            .map(|(action, chord, label)| (action, chord, label.to_string()))
            .chain(self.0.iter().flat_map(|(&key, chords)| {
                let action = PanelAction::from_wparam(usize::from(key));
                chords
                    .iter()
                    .filter_map(move |&chord| Some((action?, chord, chord.label()?)))
            }))
    }

    pub fn labels(&self, action: PanelAction) -> String {
        if let Some(chords) = self.0.get(&id(action)) {
            chords
                .iter()
                .filter_map(|&chord| chord.label())
                .collect::<Vec<_>>()
                .join(", ")
        } else {
            panel_commands::default_bindings()
                .filter_map(|(candidate, _, label)| (candidate == action).then_some(label))
                .collect::<Vec<_>>()
                .join(", ")
        }
    }

    pub fn action_for_key(&self, key: u16, modifiers: Modifiers) -> Option<PanelAction> {
        let chord = KeyChord::new(key, modifiers);
        self.0
            .iter()
            .find_map(|(&id, chords)| {
                if chords.contains(&chord) {
                    PanelAction::from_wparam(usize::from(id))
                } else {
                    None
                }
            })
            .or_else(|| {
                panel_commands::default_bindings().find_map(|(action, candidate, _)| {
                    (candidate == chord && !self.0.contains_key(&id(action))).then_some(action)
                })
            })
    }

    pub fn has_override(&self, action: PanelAction) -> bool {
        self.0.contains_key(&id(action))
    }

    pub fn conflicts(&self, action: PanelAction, chords: &[KeyChord]) -> Vec<PanelAction> {
        actions()
            .filter(|&other| {
                other != action
                    && self
                        .chords(other)
                        .iter()
                        .any(|chord| chords.contains(chord))
            })
            .collect()
    }

    pub fn replace(&mut self, action: PanelAction, chords: Vec<KeyChord>) {
        for other in self.conflicts(action, &chords) {
            let mut retained = self.chords(other);
            retained.retain(|chord| !chords.contains(chord));
            self.set(other, retained);
        }
        self.set(action, chords);
    }

    fn set(&mut self, action: PanelAction, chords: Vec<KeyChord>) {
        if chords == Self::default_chords(action) {
            self.0.remove(&id(action));
        } else {
            self.0.insert(id(action), chords);
        }
    }

    pub fn normalized(mut self) -> Self {
        self.0.retain(|&id, chords| {
            let Some(action) =
                PanelAction::from_wparam(usize::from(id)).filter(|&action| editable(action))
            else {
                return false;
            };
            let defaults = Self::default_chords(action);
            actions().any(|known| known == action)
                && chords.len() <= Self::chord_limit(action)
                && chords
                    .iter()
                    .all(|&chord| chord.can_assign() || defaults.contains(&chord))
        });
        let mut fixed = Self::default();
        for (id, chords) in self.0 {
            let Some(action) = PanelAction::from_wparam(usize::from(id)) else {
                continue;
            };
            if fixed.conflicts(action, &chords).into_iter().all(editable) {
                fixed.replace(action, chords);
            }
        }
        fixed
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn changing_one_key_keeps_the_other_keys_of_the_command() {
        let action = PanelAction::NewFolder;
        let [first, second] = Bindings::default_chords(action)[..] else { panic!("two default keys") };
        let custom = KeyChord::new(u16::from(b'Q'), Modifiers::CONTROL_SHIFT);
        let mut bindings = Bindings::default();
        assert_eq!(bindings.with_changed_chord(action, 1, custom), [first, custom]);
        bindings.replace(action, bindings.with_changed_chord(action, 0, custom));
        let saved: Bindings = serde_json::from_str(&serde_json::to_string(&bindings).unwrap()).unwrap();
        let bindings = saved.from_saved_layout(LAYOUT_VERSION);
        assert_eq!(bindings.chords(action), [custom, second]);
        assert_eq!(bindings.action_for_key(second.key, second.modifiers), Some(action));
        assert_eq!(bindings.action_for_key(first.key, first.modifiers), None);

        // A removed key leaves room for a new one, which older versions also accept.
        let mut bindings = bindings;
        bindings.replace(action, vec![second]);
        assert_eq!(bindings.with_changed_chord(action, 1, custom), [second, custom]);
        assert_eq!(Bindings::chord_limit(action), 2);
    }

    #[test]
    fn search_keeps_the_primary_binding_and_removes_the_retired_duplicate() {
        let retired_search_id = 84;
        let primary = KeyChord::new(u16::from(b'F'), Modifiers::CONTROL);
        let obsolete = KeyChord::new(u16::from(b'F'), Modifiers::CONTROL_SHIFT);
        let custom = KeyChord::new(u16::from(b'Q'), Modifiers::CONTROL_SHIFT);
        let saved = Bindings(BTreeMap::from([(retired_search_id, vec![obsolete])]));
        let restored = saved.from_saved_layout(LAYOUT_VERSION);
        assert_eq!(restored.chords(PanelAction::Search), [primary]);
        assert_eq!(restored.action_for_key(obsolete.key, obsolete.modifiers), None);
        let saved = Bindings(BTreeMap::from([
            (id(PanelAction::Search), vec![custom]),
            (retired_search_id, vec![obsolete]),
        ]));
        let restored = saved.from_saved_layout(LAYOUT_VERSION);
        assert_eq!(restored.chords(PanelAction::Search), [custom]);
        assert_eq!(restored.action_for_key(custom.key, custom.modifiers), Some(PanelAction::Search));
    }

    #[test]
    fn cloud_key_migration_keeps_explicit_overrides_and_new_default_pairs() {
        use super::super::cloud_folders::Provider;
        let folder = PanelAction::GoToCloud(Provider::ICloudDrive);
        let menu = PanelAction::CloudWindowsMenu(Provider::ICloudDrive);
        let letter = u16::from(b'I');
        let new_folder = KeyChord::new(letter, Modifiers::CONTROL);
        let old_folder = KeyChord::new(letter, Modifiers::CONTROL_SHIFT);
        let custom = KeyChord::new(u16::from(b'W'), Modifiers::CONTROL);
        let defaults = Bindings::default().from_saved_layout(1);
        assert_eq!(defaults.action_for_key(letter, Modifiers::CONTROL), Some(folder));
        assert_eq!(defaults.action_for_key(letter, Modifiers::CONTROL_SHIFT), Some(menu));
        for override_keys in [vec![old_folder], vec![custom], Vec::new()] {
            let saved = Bindings(BTreeMap::from([(id(folder), override_keys.clone())]));
            let migrated = saved.from_saved_layout(1);
            assert_eq!(migrated.chords(folder), override_keys);
            assert!(migrated.chords(menu).is_empty());
        }
        let saved = Bindings(BTreeMap::from([(id(PanelAction::Search), vec![new_folder]), (id(menu), vec![custom])]));
        let migrated = saved.from_saved_layout(1);
        assert_eq!(migrated.chords(PanelAction::Search), vec![new_folder]);
        assert_eq!(migrated.chords(menu), vec![custom]);
        assert!(migrated.chords(folder).is_empty());
    }

    #[test]
    fn deletion_layout_restores_legacy_custom_keys_and_separates_shift_delete() {
        let shift = KeyChord::new(VK_DELETE, Modifiers::SHIFT);
        let custom = KeyChord::new(u16::from(b'G'), Modifiers::CONTROL);
        let legacy = Bindings(BTreeMap::from([(
            id(PanelAction::Delete),
            vec![custom, shift],
        )]))
        .from_saved_layout(0);
        assert_eq!(legacy.chords(PanelAction::Delete), vec![custom]);
        let shortcuts = vec![shift, KeyChord::new(windows_sys::Win32::UI::Input::KeyboardAndMouse::VK_F8, Modifiers::SHIFT)];
        assert_eq!(legacy.chords(PanelAction::DeletePermanently), shortcuts);
        assert_eq!(
            legacy.action_for_key(VK_DELETE, Modifiers::SHIFT),
            Some(PanelAction::DeletePermanently)
        );

        let legacy_disabled = Bindings(BTreeMap::from([(id(PanelAction::Delete), Vec::new())]));
        let migrated = legacy_disabled.clone().from_saved_layout(0);
        assert!(migrated.chords(PanelAction::Delete).is_empty());
        assert!(migrated.chords(PanelAction::DeletePermanently).is_empty());
        assert_eq!(
            legacy_disabled
                .from_saved_layout(LAYOUT_VERSION)
                .chords(PanelAction::DeletePermanently),
            shortcuts
        );
    }

    #[test]
    fn reassigning_a_chord_keeps_other_aliases_of_the_conflicting_action() {
        let mut bindings = Bindings::default();
        let refresh = KeyChord::new(u16::from(b'R'), Modifiers::CONTROL);
        assert_eq!(
            bindings.conflicts(PanelAction::Search, &[refresh]),
            vec![PanelAction::Refresh]
        );
        bindings.replace(PanelAction::Search, vec![refresh]);
        assert_eq!(bindings.labels(PanelAction::Search), "Ctrl+R");
        assert_eq!(bindings.labels(PanelAction::Refresh), "F12");
        assert_eq!(
            bindings.action_for_key(u16::from(b'R'), Modifiers::CONTROL),
            Some(PanelAction::Search)
        );
        assert_eq!(
            bindings.action_for_key(u16::from(b'F'), Modifiers::CONTROL),
            None
        );
        let settings = serde_json::to_string(&bindings).unwrap();
        let restored: Bindings = serde_json::from_str(&settings).unwrap();
        let restored = restored.normalized();
        assert_eq!(restored.labels(PanelAction::Search), "Ctrl+R");
        assert_eq!(restored.labels(PanelAction::Refresh), "F12");
    }

    #[test]
    fn removing_or_restoring_shortcuts_updates_lookup_and_menu_caption() {
        let mut bindings = Bindings::default();
        bindings.replace(PanelAction::Refresh, Vec::new());
        assert_eq!(panel_commands::REFRESH.menu_caption(&bindings), "Odśwież");
        assert!(
            bindings
                .action_for_key(u16::from(b'R'), Modifiers::CONTROL)
                .is_none()
        );
        bindings.replace(
            PanelAction::Refresh,
            Bindings::default_chords(PanelAction::Refresh),
        );
        assert_eq!(
            panel_commands::REFRESH.menu_caption(&bindings),
            "Odśwież\tCtrl+R, F12"
        );
    }

    #[test]
    fn capture_preserves_native_input_and_dialog_shortcuts() {
        for reserved in [
            KeyChord::new(VK_TAB, Modifiers::CONTROL),
            KeyChord::new(VK_ESCAPE, Modifiers::NONE),
            KeyChord::new(VK_F4, Modifiers::ALT),
            KeyChord::new(u16::from(b'P'), Modifiers::ALT),
            KeyChord::new(u16::from(b'L'), Modifiers::SHIFT),
        ] {
            assert!(!reserved.can_assign());
        }
        assert!(KeyChord::new(VK_F4, Modifiers::SHIFT).can_assign());
        assert!(KeyChord::new(u16::from(b'C'), Modifiers::ALT_SHIFT).can_assign());
        assert!(!KeyChord::new(VK_OEM_COMMA, Modifiers::NONE).can_assign());
    }

    #[test]
    fn control_comma_survives_custom_assignment_and_restoring_defaults() {
        let mut bindings = Bindings::default();
        let settings = PanelAction::Preferences;
        let comma = KeyChord::new(VK_OEM_COMMA, Modifiers::CONTROL);
        assert!(comma.can_assign());
        assert_eq!(comma.label().as_deref(), Some("Ctrl+przecinek"));
        assert_eq!(
            bindings.action_for_key(VK_OEM_COMMA, Modifiers::CONTROL),
            Some(settings)
        );

        bindings.replace(PanelAction::Search, vec![comma]);
        let saved = serde_json::to_string(&bindings).unwrap();
        let mut loaded = serde_json::from_str::<Bindings>(&saved)
            .unwrap()
            .normalized();
        assert_eq!(loaded.labels(settings), "");
        assert_eq!(loaded.labels(PanelAction::Search), "Ctrl+przecinek");

        loaded.replace(settings, Bindings::default_chords(settings));
        assert_eq!(
            loaded.action_for_key(VK_OEM_COMMA, Modifiers::CONTROL),
            Some(settings)
        );
        assert_eq!(loaded.labels(settings), "Ctrl+przecinek");
    }
}
