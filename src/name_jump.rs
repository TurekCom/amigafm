use std::time::{Duration, Instant};

const TYPING_INTERVAL: Duration = Duration::from_millis(900);
pub(super) const FOCUS_DELAY_MS: u32 = 100;
pub(super) const TIMER_START: usize = 403;
pub(super) const PICKER_HELP: &str = "Na liście wpisz początek nazwy lub inicjały. Alt+S przechodzi do pola filtrowania.";

#[derive(Default)]
pub(super) struct NameJump {
    query: String,
    matched: Option<usize>,
    matched_continuous_query: bool,
    previous: Option<(String, usize)>,
    last_key_at: Option<Instant>,
    pending_index: Option<usize>,
}

impl NameJump {
    pub fn reset(&mut self) {
        *self = Self::default();
    }

    pub fn pending_index(&self) -> Option<usize> {
        self.pending_index
    }

    pub fn set_pending_index(&mut self, index: Option<usize>) {
        self.pending_index = index;
    }

    pub fn take_pending_index(&mut self) -> Option<usize> {
        self.pending_index.take()
    }

    pub fn focus_delay(&self, now: Instant) -> Option<Duration> {
        self.pending_index?;
        let last = self.last_key_at?;
        Some(
            Duration::from_millis(u64::from(FOCUS_DELAY_MS))
                .saturating_sub(now.duration_since(last)),
        )
    }

    pub fn unique_match<'a>(
        &self,
        names: impl Iterator<Item = (usize, (&'a str, &'a str))>,
    ) -> Option<usize> {
        let matched = self.matched.filter(|_| self.matched_continuous_query)?;
        let allow_initials = self.query.chars().nth(1).is_some();
        let another_match = names.filter(|(index, _)| *index != matched).any(|(_, (name, words))| {
            name_starts_with(name, &self.query) || (allow_initials && initials_start_with(words, &self.query))
        });
        (!another_match).then_some(matched)
    }

    fn start_new_query(&mut self) {
        let query = std::mem::take(&mut self.query);
        self.previous = self.matched.take().map(|index| (query, index));
    }

    pub fn advance<'a>(
        &mut self,
        len: usize,
        selected: usize,
        now: Instant,
        ch: char,
        names: impl Fn(usize) -> Option<(&'a str, &'a str)>,
    ) -> Option<usize> {
        self.matched_continuous_query = false;
        if len == 0 {
            self.reset();
            return None;
        }

        let key: String = ch.to_lowercase().collect();
        if self
            .last_key_at
            .is_none_or(|last| now.duration_since(last) > TYPING_INTERVAL)
            || (self.query == key && {
                let repeated = format!("{key}{key}");
                !(0..len)
                    .filter_map(&names)
                    .any(|(name, words)| {
                        name_starts_with(name, &repeated) || initials_start_with(words, &repeated)
                    })
            })
        {
            self.start_new_query();
        }
        self.last_key_at = Some(now);

        let previous_len = self.query.len();
        self.query.push_str(&key);
        let repeat_from = if let Some((previous, index)) = &self.previous {
            if self.query == *previous {
                Some(*index)
            } else if selected == *index && previous.starts_with(&self.query) {
                // Keep the current match while the user is retyping its query.
                return None;
            } else {
                self.previous = None;
                None
            }
        } else {
            None
        };

        let start = if let Some(index) = repeat_from {
            index + 1
        } else if previous_len > 0 {
            selected
        } else {
            selected + 1
        };
        let allow_initials = self.query.chars().nth(1).is_some();
        let mut first_initials = None;
        let mut found = None;
        for offset in 0..len {
            let index = (start + offset) % len;
            let Some((name, initial_words)) = names(index) else {
                continue;
            };
            if name_starts_with(name, &self.query) {
                found = Some(index);
                break;
            }
            if allow_initials && initials_start_with(initial_words, &self.query) {
                if repeat_from.is_some() {
                    found = Some(index);
                    break;
                }
                first_initials.get_or_insert(index);
            }
        }
        let mut found = found.or(first_initials);
        self.matched_continuous_query = found.is_some();

        if found.is_none()
            && previous_len > 0
            && self.matched.is_some()
            && self.query.starts_with(&key)
        {
            // NMNM can start the next NM as soon as NMN has no matches.
            self.query.truncate(previous_len);
            self.start_new_query();
            self.query = key;
            return None;
        }
        if found.is_none() && previous_len > 0 {
            // An unmatched continuation can also be the start of a different name.
            self.query = key;
            self.previous = None;
            found = (0..len)
                .map(|offset| (selected + 1 + offset) % len)
                .find(|&index| names(index).is_some_and(|(name, _)| name_starts_with(name, &self.query)));
        }
        self.matched = found;
        found
    }
}

pub(super) fn name_and_initial_words(name: &str, file: bool) -> (&str, &str) {
    let words = if file {
        std::path::Path::new(name).file_stem().and_then(|stem| stem.to_str()).unwrap_or(name)
    } else {
        name
    };
    (name, words)
}

fn starts_with(mut chars: impl Iterator<Item = char>, query: &str) -> bool {
    query.chars().all(|ch| chars.next() == Some(ch))
}

fn name_starts_with(name: &str, query: &str) -> bool {
    starts_with(name.chars().flat_map(char::to_lowercase), query)
}

fn initials_start_with(name: &str, query: &str) -> bool {
    let initials = name
        .split(|ch: char| !ch.is_alphanumeric())
        .filter_map(|word| word.chars().next())
        .flat_map(char::to_lowercase);
    starts_with(initials, query)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn matches_a_prefix_before_initials_and_accepts_polish_characters() {
        let names = [
            "Przykład",
            "Nazwa Odtwarzacza",
            "Notacja matematyczna",
            "Żółty most",
        ];
        let now = Instant::now();
        let mut jump = NameJump::default();
        let find = |i| Some((names[i], names[i]));
        assert_eq!(jump.advance(names.len(), 0, now, 'N', find), Some(1));
        assert_eq!(jump.advance(names.len(), 1, now, 'O', find), Some(2));
        assert_eq!(jump.advance(names.len(), 2, now, 't', find), Some(2));
        assert_eq!(
            jump.advance(names.len(), 2, now + TYPING_INTERVAL * 2, 'ż', find),
            Some(3)
        );
    }

    #[test]
    fn an_unmatched_second_letter_immediately_starts_a_new_prefix() {
        let names = ["Gałęcki", "Nagrałem plik", "Nowy dokument"];
        let now = Instant::now();
        let mut jump = NameJump::default();
        let find = |i| Some((names[i], names[i]));
        assert_eq!(jump.advance(names.len(), 2, now, 'g', find), Some(0));
        assert_eq!(jump.advance(names.len(), 0, now, 'n', find), Some(1));
        assert_eq!(jump.advance(names.len(), 1, now, 'o', find), Some(2));
    }

    #[test]
    fn initials_take_priority_over_a_single_letter_fallback() {
        let names = ["Gałęcki", "Nagrałem plik", "Gotowe nagrania"];
        let now = Instant::now();
        let mut jump = NameJump::default();
        let find = |i| Some((names[i], names[i]));
        assert_eq!(jump.advance(names.len(), 2, now, 'g', find), Some(0));
        assert_eq!(jump.advance(names.len(), 0, now, 'n', find), Some(2));
    }

    #[test]
    fn repeating_initials_cycles_in_list_order_immediately_or_after_a_pause() {
        let names = [
            "Inny plik",
            "Notacja matematyczna",
            "Najlepsza_matematyka",
            "Nowa muzyka",
        ];
        let now = Instant::now();
        let mut jump = NameJump::default();
        let find = |i| Some((names[i], names[i]));
        assert_eq!(jump.advance(names.len(), 0, now, 'N', find), Some(1));
        assert_eq!(jump.advance(names.len(), 1, now, 'M', find), Some(1));
        assert_eq!(jump.advance(names.len(), 1, now, 'N', find), None);
        assert_eq!(jump.advance(names.len(), 1, now, 'M', find), Some(2));
        let later = now + TYPING_INTERVAL * 2;
        assert_eq!(jump.advance(names.len(), 2, later, 'n', find), None);
        assert_eq!(jump.advance(names.len(), 2, later, 'm', find), Some(3));
        assert_eq!(jump.advance(names.len(), 3, later, 'n', find), None);
        assert_eq!(jump.advance(names.len(), 3, later, 'm', find), Some(1));
    }

    #[test]
    fn repeated_initials_can_start_with_the_same_letter() {
        let names = ["Inny plik", "Mapa drogowa", "Mapa miasta", "Matematyka maturzysty"];
        let now = Instant::now();
        let mut jump = NameJump::default();
        let find = |i| Some((names[i], names[i]));
        assert_eq!(jump.advance(names.len(), 0, now, 'm', find), Some(1));
        assert_eq!(jump.advance(names.len(), 1, now, 'm', find), Some(2));
        assert_eq!(jump.advance(names.len(), 2, now, 'm', find), None);
        assert_eq!(jump.advance(names.len(), 2, now, 'm', find), Some(3));
        assert_eq!(jump.advance(names.len(), 3, now, 'm', find), None);
        assert_eq!(jump.advance(names.len(), 3, now, 'm', find), Some(2));
    }

    #[test]
    fn cycles_a_single_letter_and_ignores_file_extensions_as_initials() {
        let names = [
            ("Inny", "Inny"),
            ("Notatka.md", "Notatka"),
            ("Nauka.md", "Nauka"),
        ];
        let now = Instant::now();
        let mut jump = NameJump::default();
        let find = |i| Some(names[i]);
        assert_eq!(jump.advance(names.len(), 0, now, 'n', find), Some(1));
        assert_eq!(jump.advance(names.len(), 1, now, 'n', find), Some(2));
        assert_eq!(jump.advance(names.len(), 2, now, 'm', find), None);
        jump.reset();
        assert_eq!(jump.advance(0, 0, now, 'n', find), None);
    }

    #[test]
    fn a_letter_cycles_while_a_longer_prefix_can_resolve_a_unique_match() {
        let names = ["Archiwum", "Ekonomia", "Ewidencje"];
        let find = |row| Some((names[row], names[row]));
        let visible = || names.into_iter().map(|name| (name, name)).enumerate();
        let now = Instant::now();
        let mut jump = NameJump::default();
        assert_eq!(jump.advance(names.len(), 0, now, 'E', find), Some(1));
        assert_eq!(jump.unique_match(visible()), None);
        assert_eq!(jump.advance(names.len(), 1, now, 'e', find), Some(2));
        assert_eq!(jump.unique_match(visible()), None);
        assert_eq!(jump.advance(names.len(), 2, now, 'w', find), Some(2));
        assert_eq!(jump.unique_match(visible()), Some(2));

        jump.reset();
        assert_eq!(jump.advance(1, 0, now, 'a', find), Some(0));
        assert_eq!(jump.unique_match(visible().take(1)), Some(0));
    }

    #[test]
    fn automatic_selection_requires_the_typed_sequence_to_resolve_to_one_row() {
        let names = ["Egzamin", "Ewidencje", "Etaty wiosenne"];
        let find = |row| Some((names[row], names[row]));
        let visible = || names.into_iter().map(|name| (name, name)).enumerate();
        let now = Instant::now();
        let mut jump = NameJump::default();
        assert_eq!(jump.advance(names.len(), 0, now, 'e', find), Some(1));
        assert_eq!(jump.advance(names.len(), 1, now, 'w', find), Some(1));
        assert_eq!(jump.unique_match(visible()), None);
        assert_eq!(jump.advance(names.len(), 1, now, 'i', find), Some(1));
        assert_eq!(jump.unique_match(visible()), Some(1));

        assert_eq!(jump.advance(names.len(), 1, now, 'x', find), None);
        assert_eq!(jump.unique_match(visible()), None);

        jump.reset();
        let names = ["Gałęcki", "Ekonomia"];
        let find = |row| Some((names[row], names[row]));
        assert_eq!(jump.advance(names.len(), 1, now, 'g', find), Some(0));
        assert_eq!(jump.advance(names.len(), 0, now, 'e', find), Some(1));
        assert_eq!(jump.unique_match(names.into_iter().map(|name| (name, name)).enumerate()), None);
    }

    #[test]
    fn a_following_key_postpones_focusing_the_pending_match() {
        let mut jump = NameJump::default();
        let now = Instant::now();
        let find = |_| Some(("Notacja matematyczna", "Notacja matematyczna"));
        let delay = Duration::from_millis(u64::from(FOCUS_DELAY_MS));
        jump.advance(1, 0, now, 'n', find);
        jump.set_pending_index(Some(0));
        let second = now + Duration::from_millis(60);
        jump.advance(1, 0, second, 'm', find);
        assert_eq!(jump.focus_delay(now + delay), Some(second - now));
        assert_eq!(
            jump.focus_delay(second + delay),
            Some(Duration::ZERO)
        );
        assert_eq!(jump.take_pending_index(), Some(0));
        assert_eq!(jump.focus_delay(second + delay), None);
        jump.set_pending_index(Some(0));
        jump.reset();
        assert_eq!(jump.focus_delay(second + delay), None);
    }
}
