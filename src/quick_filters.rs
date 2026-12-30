use super::command_picker::{self, Entry, Mode, Target};
use super::search_pattern::Pattern;
use super::*;

#[derive(Clone, Copy, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
enum BuiltIn {
    Documents,
    Audio,
    Images,
    Applications,
    CurrentExtension,
}

impl BuiltIn {
    const ALL: [Self; 5] = [
        Self::Documents,
        Self::Audio,
        Self::Images,
        Self::Applications,
        Self::CurrentExtension,
    ];

    fn name(self) -> &'static str {
        match self {
            Self::Documents => "Dokumenty",
            Self::Audio => "Audio",
            Self::Images => "Obrazy",
            Self::Applications => "Aplikacje",
            Self::CurrentExtension => "Rozszerzenie pliku pod kursorem",
        }
    }

    fn extensions(self) -> &'static [&'static str] {
        match self {
            Self::Documents => &[
                "txt", "md", "markdown", "log", "pdf", "doc", "docx", "odt", "rtf", "epub", "html",
                "htm", "xhtml", "xls", "xlsx", "ods", "csv", "tsv", "ppt", "pptx", "odp",
            ],
            Self::Audio => &[
                "mp3", "wav", "flac", "m4a", "aac", "ogg", "oga", "opus", "wma", "aiff", "aif",
                "alac", "ape", "wv", "mpa", "mp2", "mpga", "mpe", "mka", "mid", "midi", "ac3",
                "amr", "dsf", "dff",
            ],
            Self::Images => &[
                "jpg", "jpeg", "png", "webp", "gif", "heic", "heif", "avif", "bmp", "tif", "tiff",
                "ico", "jxl", "svg", "dng", "cr2", "cr3", "nef", "arw",
            ],
            Self::Applications => &[
                "exe",
                "com",
                "msi",
                "msp",
                "msix",
                "msixbundle",
                "appx",
                "appxbundle",
            ],
            Self::CurrentExtension => &[],
        }
    }
}

#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(tag = "type", rename_all = "snake_case")]
enum Filter {
    BuiltIn { kind: BuiltIn },
    Custom { name: String, query: String },
}

impl Filter {
    fn name(&self) -> &str {
        match self {
            Self::BuiltIn { kind } => kind.name(),
            Self::Custom { name, .. } => name,
        }
    }

    fn prepare(&self, panel: &PanelModel) -> Result<(String, String), &'static str> {
        if !matches!(
            panel.location,
            PanelLocation::Filesystem(_) | PanelLocation::Remote(_) | PanelLocation::Archive(_)
        ) {
            return Err(
                "Otwórz folder, wyniki wyszukiwania lub archiwum, aby zastosować filtr plików",
            );
        }
        self.prepare_for_file(panel.selected_entry()
            .filter(|entry| entry.kind == EntryKind::File)
            .map(|entry| Path::new(&entry.name)))
    }

    fn prepare_for_file(&self, file: Option<&Path>) -> Result<(String, String), &'static str> {
        match self {
            Self::BuiltIn {
                kind: BuiltIn::CurrentExtension,
            } => {
                let extension = file
                    .and_then(Path::extension)
                    .and_then(OsStr::to_str)
                    .filter(|extension| !extension.is_empty())
                    .ok_or("Wskaż plik z rozszerzeniem")?;
                Ok((
                    extensions_query(&[extension]),
                    format!("Pliki .{}", extension.to_lowercase()),
                ))
            }
            Self::BuiltIn { kind } => {
                Ok((extensions_query(kind.extensions()), kind.name().to_owned()))
            }
            Self::Custom { name, query } => Ok((query.clone(), name.clone())),
        }
    }
}

fn extensions_query(extensions: &[&str]) -> String {
    let escaped = extensions
        .iter()
        .map(|extension| regex::escape(extension))
        .collect::<Vec<_>>();
    format!(r"re:\.(?:{})\z", escaped.join("|"))
}

pub(super) struct ActiveFilter {
    pub(super) label: String,
    pub(super) pattern: Pattern,
}

pub(super) enum FilterSelection {
    Apply(ActiveFilter),
    Clear,
}

impl ActiveFilter {
    fn for_file(filter: &Filter, path: Option<&Path>) -> Result<Self, String> {
        let (query, label) = filter.prepare_for_file(path)?;
        let pattern = Pattern::file_filter(&query).map_err(|error| error.to_string())?;
        Ok(Self { label, pattern })
    }
}

#[derive(Clone, Debug, Eq, PartialEq, Serialize, Deserialize)]
#[serde(transparent)]
pub(super) struct Slots([Option<Filter>; 9]);

impl Default for Slots {
    fn default() -> Self {
        Self(std::array::from_fn(|index| {
            BuiltIn::ALL
                .get(index)
                .map(|&kind| Filter::BuiltIn { kind })
        }))
    }
}

impl Slots {
    fn get(&self, digit: u8) -> Option<&Filter> {
        self.0.get(usize::from(digit.checked_sub(1)?))?.as_ref()
    }

    pub(super) fn label(&self, digit: u8) -> Option<&str> {
        self.get(digit).map(Filter::name)
    }

    pub(super) fn active_filter(&self, digit: u8, path: Option<&Path>) -> Result<ActiveFilter, String> {
        let filter = self.get(digit).ok_or("Do tej cyfry brak przypisanego filtru")?;
        ActiveFilter::for_file(filter, path)
    }

    fn choice_rows(
        &self,
        catalog: &[Filter],
        bindings: &shortcut_bindings::Bindings,
        available: impl Fn(&Filter) -> bool,
    ) -> Vec<Entry> {
        catalog.iter().enumerate().filter(|(_, filter)| available(filter)).map(|(index, filter)| {
            let keys = self.0.iter().position(|stored| stored.as_ref() == Some(filter))
                .map(|slot| bindings.labels(PanelAction::QuickFilterSlot(slot as u8 + 1)))
                .unwrap_or_default();
            let name = filter.name();
            let label = if keys.is_empty() { name.to_owned() } else { format!("{name}, {keys}") };
            choice(index, label)
        }).collect()
    }

    fn assign(&mut self, index: usize, filter: Option<Filter>) {
        let source = filter.as_ref().and_then(|value| {
            self.0
                .iter()
                .position(|stored| stored.as_ref() == Some(value))
        });
        if let Some(source) = source {
            self.0.swap(index, source);
        } else {
            self.0[index] = filter;
        }
    }

    // A custom filter exists only in its digit, so replacing it there deletes it.
    fn custom_lost_by(&self, index: usize, filter: Option<&Filter>) -> Option<&str> {
        let current = self.0[index].as_ref().filter(|current| matches!(current, Filter::Custom { .. }))?;
        let mut after = self.clone();
        after.assign(index, filter.cloned());
        (!after.0.contains(&Some(current.clone()))).then(|| current.name())
    }

    fn catalog(&self) -> Vec<Filter> {
        BuiltIn::ALL
            .iter()
            .map(|&kind| Filter::BuiltIn { kind })
            .chain(
                self.0
                    .iter()
                    .flatten()
                    .filter(|item| matches!(item, Filter::Custom { .. }))
                    .cloned(),
            )
            .collect()
    }

    pub(super) fn validated(mut self) -> Self {
        for index in 0..self.0.len() {
            let invalid = match self.0[index].as_ref() {
                Some(Filter::Custom { name, query }) => {
                    name.trim().is_empty()
                        || query.trim().is_empty()
                        || Pattern::file_filter(query).is_err()
                }
                _ => false,
            };
            if invalid || (self.0[index].is_some() && self.0[..index].contains(&self.0[index])) {
                self.0[index] = None;
            }
        }
        self
    }
}

impl AppState {
    pub(super) unsafe fn choose_file_result_filter(&mut self, path: Option<&Path>, active: bool, mode: Mode) -> Option<FilterSelection> {
        let mut preferred = None;
        loop {
            let slots = &self.settings.quick_filters;
            let catalog = slots.catalog();
            let mut rows = slots.choice_rows(&catalog, &self.settings.keyboard_shortcuts, |filter| filter.prepare_for_file(path).is_ok());
            let clear = catalog.len();
            let manage = clear + 1;
            if active { rows.push(choice(clear, "Wyczyść aktywny filtr")); }
            rows.push(choice(manage, "Zmień przypisania cyfr…"));
            let index = self.choose_quick_filter(mode, &rows, preferred)?;
            if index == manage {
                self.manage_filter_digits();
                preferred = Some(Target::Choice(self.settings.quick_filters.catalog().len() + 1));
            } else if index == clear {
                return Some(FilterSelection::Clear);
            } else {
                return match ActiveFilter::for_file(catalog.get(index)?, path) {
                    Ok(filter) => Some(FilterSelection::Apply(filter)),
                    Err(error) => { self.report_error(error); None }
                };
            }
        }
    }

    pub(super) fn quick_filter_unavailable(&self, panel: usize, digit: u8) -> Option<&'static str> {
        let Some(filter) = self.settings.quick_filters.get(digit) else {
            return Some("Do tej cyfry brak przypisanego filtru");
        };
        let panel = &self.panels[panel];
        if !matches!(
            panel.location,
            PanelLocation::Filesystem(_) | PanelLocation::Remote(_) | PanelLocation::Archive(_)
        ) {
            return Some(
                "Otwórz folder, wyniki wyszukiwania lub archiwum, aby zastosować filtr plików",
            );
        }
        if matches!(
            filter,
            Filter::BuiltIn {
                kind: BuiltIn::CurrentExtension
            }
        ) {
            return filter.prepare(panel).err();
        }
        None
    }

    pub(super) unsafe fn apply_quick_filter_slot(&mut self, panel: usize, digit: u8) {
        if let Some(filter) = self.settings.quick_filters.get(digit).cloned() {
            self.use_quick_filter(panel, &filter);
        }
    }

    unsafe fn use_quick_filter(&mut self, panel: usize, filter: &Filter) {
        match filter.prepare(&self.panels[panel]) {
            Ok((query, label)) => self.apply_filter_preset(panel, query, label),
            Err(message) => self.notify(message),
        }
    }

    pub(super) unsafe fn show_quick_filters(&mut self, panel: usize) {
        let mut preferred = None;
        loop {
            let catalog = self.settings.quick_filters.catalog();
            let mut rows = self.settings.quick_filters.choice_rows(
                &catalog, &self.settings.keyboard_shortcuts,
                |filter| filter.prepare(&self.panels[panel]).is_ok(),
            );
            if self.panels[panel].filter.active() {
                rows.push(choice(catalog.len(), "Wyczyść aktywny filtr"));
            }
            let manage = catalog.len() + 1;
            rows.push(choice(manage, "Zmień przypisania cyfr…"));
            let Some(index) = self.choose_quick_filter(Mode::QuickFilters, &rows, preferred) else {
                return;
            };
            if index == manage {
                self.manage_filter_digits();
                preferred = Some(Target::Choice(
                    self.settings.quick_filters.catalog().len() + 1,
                ));
            } else if index == catalog.len() {
                self.clear_panel_filter(panel);
                return;
            } else if let Some(filter) = catalog.get(index) {
                self.use_quick_filter(panel, filter);
                return;
            }
        }
    }

    unsafe fn manage_filter_digits(&mut self) {
        let mut preferred = None;
        loop {
            let slots = &self.settings.quick_filters;
            let rows: Vec<_> = (0..slots.0.len())
                .map(|index| {
                    let digit = index as u8 + 1;
                    choice(
                        index,
                        format!(
                            "Cyfra {digit}, {}",
                            slots.label(digit).unwrap_or("brak filtru")
                        ),
                    )
                })
                .collect();
            let Some(slot) = self.choose_quick_filter(Mode::QuickFilterDigits, &rows, preferred)
            else {
                return;
            };
            preferred = Some(Target::Choice(slot));
            let catalog = self.settings.quick_filters.catalog();
            let mut rows: Vec<_> = catalog
                .iter()
                .enumerate()
                .map(|(index, filter)| choice(index, filter.name()))
                .collect();
            let custom = rows.len();
            rows.push(choice(custom, "Własny filtr…"));
            rows.push(choice(custom + 1, "Usuń przypisanie cyfry"));
            let current = catalog
                .iter()
                .position(|filter| self.settings.quick_filters.0[slot].as_ref() == Some(filter));
            let Some(index) = self.choose_quick_filter(
                Mode::QuickFilterAssignment,
                &rows,
                current.map(Target::Choice),
            ) else {
                continue;
            };
            let filter = if index == custom {
                let Some(filter) = self.new_custom_filter(slot) else {
                    continue;
                };
                Some(filter)
            } else {
                catalog.get(index).cloned()
            };
            if index != custom
                && let Some(name) = self.settings.quick_filters.custom_lost_by(slot, filter.as_ref())
                && !confirm_yes_no(
                    self.hwnd,
                    "Usuń własny filtr",
                    format!("Własny filtr „{name}” jest zapisany tylko pod cyfrą {}. Ta zmiana usunie go razem ze wzorcem. Usunąć filtr?", slot + 1),
                    &self.nvda,
                )
            {
                continue;
            }
            let previous = self.settings.quick_filters.clone();
            self.settings.quick_filters.assign(slot, filter);
            if let Err(error) = self.save_settings() {
                self.settings.quick_filters = previous;
                self.report_error(error);
            } else {
                let digit = slot as u8 + 1;
                let label = self
                    .settings
                    .quick_filters
                    .label(digit)
                    .unwrap_or("brak filtru");
                self.notify_in_next_window(format!("Cyfra {digit}, {label}"));
            }
        }
    }

    unsafe fn new_custom_filter(&mut self, slot: usize) -> Option<Filter> {
        let previous = self.settings.quick_filters.0[slot].as_ref();
        let (initial_name, initial_query) = if let Some(Filter::Custom { name, query }) = previous {
            (name.as_str(), query.as_str())
        } else {
            ("", "")
        };
        let mut reason = None;
        let name = loop {
            let name = show_input_dialog_again(
                self.hwnd,
                InputDialogLabels {
                    title: "Własny filtr", field: "Nazwa filtru", instructions: None, accept: "OK", cancel: "Anuluj",
                },
                initial_name,
                Some(&self.nvda),
                reason,
            )?;
            if !name.trim().is_empty() {
                break name;
            }
            reason = Some("Wpisz nazwę filtru.");
        };
        let mut initial = initial_query.to_owned();
        let mut reason = None;
        loop {
            let query = show_input_dialog_again(
                self.hwnd,
                InputDialogLabels {
                    title: "Własny filtr",
                    field: "Wzorzec filtru",
                    instructions: Some(search_pattern::HINT),
                    accept: "&Zapisz",
                    cancel: "&Anuluj",
                },
                &initial,
                Some(&self.nvda),
                reason,
            )?;
            let query = query.trim().to_owned();
            if !query.is_empty()
                && Pattern::file_filter(&query).is_ok()
            {
                return Some(Filter::Custom {
                    name: name.trim().to_owned(),
                    query,
                });
            }
            initial = query;
            reason = Some("Wpisz poprawną nazwę, maskę lub wyrażenie regularne.");
        }
    }

    unsafe fn choose_quick_filter(
        &mut self,
        mode: Mode,
        rows: &[Entry],
        preferred: Option<Target>,
    ) -> Option<usize> {
        let announcement = self.take_window_speech();
        match command_picker::show_again_at(self.hwnd, mode, rows, preferred, &self.nvda, announcement.as_deref()) {
            Ok(Some(Target::Choice(index))) => Some(index),
            Ok(_) => None,
            Err(error) => {
                self.report_error(error);
                None
            }
        }
    }
}

fn choice(index: usize, label: impl Into<String>) -> Entry {
    Entry {
        target: Target::Choice(index),
        label: label.into(),
        search_name: None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reassignment_swaps_occupied_digits_and_survives_reload() {
        let mut slots = Slots::default();
        assert_eq!(slots.label(1), Some("Dokumenty"));
        assert_eq!(slots.label(5), Some("Rozszerzenie pliku pod kursorem"));
        assert_eq!(slots.label(6), None);
        let audio = slots.get(2).cloned();
        slots.assign(0, audio);
        assert_eq!(slots.label(1), Some("Audio"));
        assert_eq!(slots.label(2), Some("Dokumenty"));
        slots.assign(
            5,
            Some(Filter::Custom {
                name: "Moje notatki".into(),
                query: "*.md".into(),
            }),
        );
        assert_eq!(slots.custom_lost_by(5, None), Some("Moje notatki"));
        let unassigned = Filter::BuiltIn { kind: BuiltIn::CurrentExtension };
        let assigned = slots.get(1).cloned();
        assert_eq!(slots.custom_lost_by(5, assigned.as_ref()), None);
        assert_eq!(slots.custom_lost_by(5, slots.get(6)), None);
        assert_eq!(slots.custom_lost_by(4, None), None);
        slots.assign(4, None);
        assert_eq!(slots.custom_lost_by(5, Some(&unassigned)), Some("Moje notatki"));
        assert_eq!(slots.label(5), None);
        let serialized = serde_json::to_string(&slots).unwrap();
        let loaded: Slots = serde_json::from_str(&serialized).unwrap();
        assert_eq!(loaded.validated(), slots);
        let old_settings: PersistedAppSettings = serde_json::from_str("{}").unwrap();
        assert_eq!(old_settings.into_runtime().quick_filters, Slots::default());
    }

    #[test]
    fn extension_patterns_are_exact_case_insensitive_and_escape_literals() {
        let query = extensions_query(&["pdf", "m+d"]);
        let pattern = Pattern::file_filter(&query).unwrap();
        assert!(pattern.matches("Instrukcja.PDF"));
        assert!(pattern.matches("Notatka.M+D"));
        assert!(!pattern.matches("Instrukcja.pdf.bak"));
        assert!(!pattern.matches("Instrukcja.mmd"));
    }
}
