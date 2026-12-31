//! Synchronization of two Windows panel directories. A preview is immutable
//! except for explicit exclusions and choices on conflicting files. No writes during preview.
mod dialog;
mod disk;
#[cfg(test)]
mod tests;

use super::{AppState, format_bytes, format_filetime_label, ntfs_streams, transfer_io};
use sha2::{Digest, Sha256};
use std::{
    collections::{BTreeMap, BTreeSet},
    fs, io,
    path::{Path, PathBuf},
    sync::{
        Arc, Mutex,
        atomic::{AtomicBool, Ordering},
    },
};

pub(super) const NAME: &str = "Synchronizuj foldery";
pub(super) const HELP: &str = "Synchronizuj foldery obu paneli. Porównaj całe drzewa według treści, wybierz kierunek i sprawdź plan. Domyślnie bez usuwania. Wybierz wersję przy konflikcie lub pomiń pozycję albo cały podfolder. Escape przerywa pracę. Po zapisie możesz otworzyć kopie w panelu. Ponowne porównanie tworzy nowy plan.";
const CHANGED: &str = "Zawartość lub położenie folderów zmieniły się.";
const DIR: &str = "folder";
const SIDES: [&str; 2] = ["Lewy", "Prawy"];
const MODES: [&str; 3] = ["Dwustronnie", "Z lewego do prawego", "Z prawego do lewego"];
fn error(s: impl Into<String>) -> io::Error {
    io::Error::other(s.into())
}
fn normalized(p: &Path) -> PathBuf {
    PathBuf::from(p.to_string_lossy().to_lowercase())
}
fn overlaps(a: &Path, b: &Path) -> bool {
    let (a, b) = (normalized(a), normalized(b));
    a.starts_with(&b) || b.starts_with(&a)
}
impl AppState {
    pub(super) fn sync_unavailable(&self) -> Option<&'static str> {
        if self
            .panels
            .iter()
            .any(|p| p.loading || p.is_search_active() || p.current_dir().is_none())
        {
            return Some("Otwórz dwa foldery Windows i poczekaj na wczytanie obu paneli.");
        }
        if self
            .panels
            .iter()
            .any(|p| p.filter.active() || p.filter.editing())
        {
            return Some("Wyczyść filtry obu paneli. Synchronizacja obejmuje całe foldery.");
        }
        let [a, b] = self.panels.each_ref().map(|p| p.current_dir().unwrap());
        if !disk::local_path(a) || !disk::local_path(b) {
            return Some("Wybierz foldery na dyskach lokalnych.");
        }
        if overlaps(a, b) {
            return Some("Wybierz różne foldery, jeden poza drugim.");
        }
        None
    }
    pub(super) unsafe fn synchronize_folders(&mut self, active: usize) {
        let roots = self
            .panels
            .each_ref()
            .map(|p| p.current_dir_owned().unwrap());
        let Some(local) = std::env::var_os("LOCALAPPDATA") else {
            self.notify("Brak folderu lokalnego do przechowywania poprzednich wersji.");
            return;
        };
        let pair = Pair {
            roots,
            store: PathBuf::from(local)
                .join("AmigaFmNative")
                .join("Synchronizacja"),
        };
        match dialog::show(self.hwnd, pair, &self.nvda) {
            Ok(out) => {
                if out.changed {
                    for i in 0..2 {
                        if i == active && out.open.is_some() {
                            continue;
                        }
                        let item = self.panels[i].selected_entry().and_then(|e| e.path.clone());
                        let _ = self.refresh_panel_after_mutation(i, item);
                    }
                }
                if let Some(dir) = out.open {
                    self.open_local_location(active, dir, None);
                    return;
                }
            }
            Err(e) => self.report_error(e.to_string()),
        }
        self.focus_panel(active, false);
    }
}
#[derive(Clone, Default)]
struct Work {
    #[cfg(test)]
    stop_on: Option<String>,
    cancel: Arc<AtomicBool>,
    status: Arc<Mutex<String>>,
}
impl Work {
    fn check(&self) -> io::Result<()> {
        if self.cancel.load(Ordering::Acquire) {
            Err(io::Error::new(io::ErrorKind::Interrupted, "Anulowano"))
        } else {
            Ok(())
        }
    }
    fn note(&self, s: String) {
        #[cfg(test)]
        if self.stop_on.as_ref().is_some_and(|x| s.starts_with(x)) {
            self.cancel.store(true, Ordering::Release);
        }
        if let Ok(mut status) = self.status.lock() {
            *status = s;
        }
    }
}
#[derive(Clone)]
struct Pair {
    roots: [PathBuf; 2],
    store: PathBuf,
}
#[derive(Clone, Copy, PartialEq, Eq)]
struct Options {
    source: Option<usize>,
    remove: bool,
}
impl Options {
    fn label(self) -> String {
        let direction = MODES[self.source.map_or(0, |i| i + 1)];
        let policy = match (self.remove, self.source) {
            (false, _) => "bez usuwania",
            (true, None) => "przenoś usunięcia od ostatniej synchronizacji",
            (true, Some(_)) => "lustro, usuń nadmiarowe pozycje w celu",
        };
        format!("{direction}, {policy}")
    }
}
type Identity = (u32, u64, u64);
#[derive(Clone, PartialEq, Eq)]
struct Node {
    key: String,
    size: u64,
    modified: u64,
    id: Identity,
    read_only: bool,
}
impl Node {
    fn dir(&self) -> bool {
        self.key == DIR
    }
    fn label(&self) -> String {
        if self.dir() {
            return "folder".into();
        }
        format!(
            "{}, {}{}",
            format_bytes(self.size),
            format_filetime_label(self.modified).unwrap_or_else(|| "brak daty".into()),
            if self.read_only {
                ", tylko do odczytu"
            } else {
                ""
            }
        )
    }
}
#[derive(Default, PartialEq, Eq)]
struct Tree {
    nodes: BTreeMap<PathBuf, Node>,
    blocked: BTreeMap<PathBuf, String>,
}
type History = BTreeMap<PathBuf, String>;
#[derive(PartialEq, Eq)]
struct Snapshot {
    trees: [Tree; 2],
    history: History,
    statefile: PathBuf,
    free: [(u32, u64); 3],
}
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Action {
    Copy(usize),
    Remove(usize),
    Skip,
}
use Action::*;
#[derive(Clone)]
struct Row {
    path: PathBuf,
    action: Action,
    proposal: Action,
    reason: String,
    choices: Vec<Action>,
}
struct Plan {
    pair: Pair,
    options: Options,
    snap: Snapshot,
    rows: Vec<Row>,
    common: History,
    excluded: BTreeSet<PathBuf>,
    incomplete: bool,
}
impl Snapshot {
    fn at(&self, p: &Path) -> [Option<&Node>; 2] {
        self.trees.each_ref().map(|t| t.nodes.get(p))
    }
    fn blocked(&self) -> bool {
        self.trees.iter().any(|t| !t.blocked.is_empty())
    }
    fn compare(&self, p: &Path, o: Options) -> (Action, &'static str, Vec<Action>) {
        let base = self.history.get(p);
        let at = self.at(p);
        if let [Some(a), Some(b)] = at {
            if a.dir() != b.dir() {
                return (
                    Skip,
                    "Plik i folder o tej samej nazwie. Zmień nazwę jednej pozycji.",
                    vec![],
                );
            }
            let allowed = |s| o.source.is_none_or(|src| src == s);
            for s in 0..2 {
                if allowed(s) && base == Some(&at[1 - s].unwrap().key) {
                    return (Copy(s), "Zmieniono tylko źródło.", vec![]);
                }
            }
            let reason = match base {
                None => "Różne wersje bez wspólnej historii.",
                Some(k) if k == &a.key || k == &b.key => "Zmieniono wersję w celu.",
                _ => "Obie strony zmieniły się od ostatniej synchronizacji.",
            };
            return (
                Skip,
                reason,
                (0..2).filter(|s| allowed(*s)).map(Copy).collect(),
            );
        }
        let s = usize::from(at[0].is_none());
        let n = at[s].unwrap();
        let changed = base.is_some_and(|k| k != &n.key);
        if o.source == Some(1 - s) {
            if !o.remove {
                return (Skip, "Tylko w celu. Usuwanie wyłączone.", vec![]);
            }
            if changed {
                return (
                    Skip,
                    "Wersję w celu zmieniono po synchronizacji.",
                    vec![Remove(s)],
                );
            }
            return (Remove(s), "Nadmiarowa pozycja w celu lustra.", vec![]);
        }
        if base.is_some() && changed {
            let mut choices = vec![Copy(s)];
            if o.source.is_none() && o.remove {
                choices.push(Remove(s))
            }
            return (
                Skip,
                "Z jednej strony usunięto, z drugiej zmieniono.",
                choices,
            );
        }
        if base.is_some() && o.source.is_none() && o.remove {
            return (Remove(s), "Usunięto po drugiej stronie.", vec![]);
        }
        (
            Copy(s),
            if base.is_some() {
                "Odtwórz brakującą kopię."
            } else {
                "Nowa pozycja."
            },
            vec![],
        )
    }
}

impl Plan {
    fn scan(pair: Pair, options: Options, work: &Work) -> io::Result<Self> {
        let snap = disk::snapshot(&pair, work)?;
        let mut rows = Vec::new();
        let mut common = History::new();
        let mut blocked = BTreeMap::new();
        let mut all = BTreeSet::new();
        let mut casing = BTreeMap::new();
        for (i, t) in snap.trees.iter().enumerate() {
            for p in t
                .nodes
                .keys()
                .chain(t.blocked.keys())
                .filter(|p| !p.as_os_str().is_empty())
            {
                let lower = normalized(p);
                if let Some(other) = casing.insert(lower.clone(), p)
                    && other != p
                {
                    blocked.insert(
                        lower.clone(),
                        "Różna pisownia nazw. Sprawdź wielkość liter.".to_string(),
                    );
                }
                if let Some(reason) = t.blocked.get(p) {
                    blocked.insert(lower, format!("{} panel. {reason}", SIDES[i]));
                }
                all.insert(p.clone());
            }
        }
        let mut prevent_deletes = snap.blocked() || !blocked.is_empty();
        for p in all {
            work.check()?;
            let key = normalized(&p);
            if key.ancestors().skip(1).any(|a| blocked.contains_key(a)) {
                continue;
            }
            if let Some(reason) = blocked.get(&key) {
                rows.push(Row {
                    path: p,
                    proposal: Skip,
                    action: Skip,
                    reason: reason.clone(),
                    choices: vec![],
                });
                continue;
            }
            let [a, b] = snap.at(&p);
            if let (Some(a), Some(b)) = (a, b) {
                if a.key == b.key {
                    common.insert(p, a.key.clone());
                    continue;
                }
                if a.dir() != b.dir() {
                    blocked.insert(key.clone(), String::new());
                    prevent_deletes = true;
                }
            }
            let (mut action, mut reason, mut choices) = snap.compare(&p, options);
            let writable = |op: Action| {
                let side = match op {
                    Copy(i) => 1 - i,
                    Remove(i) => i,
                    Skip => return true,
                };
                ![a, b][side].is_some_and(|node| node.read_only)
            };
            let before = choices.len();
            choices.retain(|op| writable(*op));
            if !writable(action) || (before > 0 && choices.is_empty()) {
                action = Skip;
                reason = "Plik docelowy jest tylko do odczytu. Pozostawiono go bez zmian.";
            }
            if (a.or(b).is_some_and(Node::dir) && action == Skip) && !choices.is_empty() {
                blocked.insert(key.clone(), String::new());
                prevent_deletes = true;
                rows.push(Row {
                    path: p,
                    proposal: Skip,
                    action: Skip,
                    reason:
                        "Zmieniono typ pozycji i usunięto jej odpowiednik. Sprawdź folder osobno."
                            .into(),
                    choices: vec![],
                });
                continue;
            }
            rows.push(Row {
                path: p,
                proposal: Skip,
                action,
                reason: reason.into(),
                choices,
            });
        }
        // A missing parent must never cause new descendants to disappear, nor
        // should a copy create a parent that the plan is about to remove.
        let mut removed_dirs = BTreeSet::new();
        let mut unsafe_dirs = BTreeSet::new();
        for r in &rows {
            if let Remove(i) = r.action
                && snap.at(&r.path)[i].is_some_and(Node::dir)
            {
                removed_dirs.insert(r.path.clone());
            } else if !matches!(r.action, Remove(_)) {
                for dir in r
                    .path
                    .ancestors()
                    .skip(1)
                    .filter(|d| removed_dirs.contains(*d))
                {
                    unsafe_dirs.insert(dir.to_owned());
                }
            }
        }
        for r in &mut rows {
            if r.path.ancestors().any(|a| unsafe_dirs.contains(a)) {
                r.action = Skip;
                r.choices.clear();
                r.reason="Usunięty folder zawiera nowe lub zmienione dane. Sprawdź go osobno lub porównaj bez usuwania.".into();
            }
            if prevent_deletes {
                r.choices.retain(|a| !matches!(a, Remove(_)));
                if matches!(r.action, Remove(_)) {
                    r.action = Skip;
                    r.reason = "Usuwanie wstrzymane. Niepełne porównanie.".into();
                }
            }
        }
        for r in &mut rows {
            r.proposal = r.action;
        }
        // Place unresolved conflicts first for keyboard review. Execution is ordered separately.
        rows.sort_by_key(|r| {
            if !r.choices.is_empty() {
                0
            } else if r.action == Skip {
                1
            } else {
                2
            }
        });
        Ok(Self {
            pair,
            options,
            snap,
            rows,
            common,
            excluded: BTreeSet::new(),
            incomplete: prevent_deletes,
        })
    }
    fn parent_excluded(&self, r: &Row) -> bool {
        r.path
            .ancestors()
            .skip(1)
            .any(|p| self.excluded.contains(p))
    }
    fn omission(&self, r: &Row) -> Option<&'static str> {
        if self.parent_excluded(r) {
            return None;
        }
        if self.excluded.contains(&r.path) {
            return Some("Uwzględnij ponownie");
        }
        if !r.choices.is_empty() {
            return Some("Pomiń konflikt");
        }
        if r.action == Skip {
            return None;
        }
        if self.snap.at(&r.path).iter().flatten().any(|n| n.dir()) {
            Some("Pomiń cały folder")
        } else {
            Some("Pomiń pozycję")
        }
    }
    fn choose(&mut self, idx: usize, button: Option<usize>) {
        let Some(row) = self.rows.get(idx) else {
            return;
        };
        if self.parent_excluded(row) {
            return;
        }
        if !row.choices.is_empty() {
            let next = match button {
                Some(n) => match row.choices.get(n) {
                    Some(a) => *a,
                    None => return,
                },
                None => Skip,
            };
            self.rows[idx].action = next;
            return;
        }
        if button.is_some() || self.omission(row).is_none() {
            return;
        }
        if !self.excluded.remove(&row.path) {
            self.excluded.insert(row.path.clone());
        }
        // Omitting a folder suppresses all dependent operations, including
        // earlier conflict decisions. Omitting a child protects its ancestors
        // from deletion without preventing independent siblings from running.
        let mut keep = BTreeSet::new();
        for r in &mut self.rows {
            if r.path.ancestors().any(|p| self.excluded.contains(p)) {
                r.action = Skip;
                keep.extend(r.path.ancestors().skip(1).map(Path::to_owned));
            } else if r.proposal != Skip {
                r.action = r.proposal;
            }
        }
        for r in &mut self.rows {
            if matches!(r.action, Remove(_)) && keep.contains(&r.path) {
                r.action = Skip;
            }
        }
    }
    fn verb(&self, r: &Row, action: Action) -> String {
        match action {
            Skip if self.parent_excluded(r) => "Pominięto razem z folderem".into(),
            Skip if self.excluded.contains(&r.path) => "Pominięto na życzenie".into(),
            Skip if matches!(r.proposal, Remove(_)) => {
                "Zostaw folder z pominiętą zawartością".into()
            }
            Skip if !r.choices.is_empty() => "Konflikt, pomiń".into(),
            Skip => "Pomiń".into(),
            Remove(i) => format!("Usuń po {} i zachowaj kopię", ["lewej", "prawej"][i]),
            Copy(i) => {
                let at = self.snap.at(&r.path);
                let dir = at[i].is_some_and(Node::dir);
                let op = if dir {
                    "Utwórz folder"
                } else if at[1 - i].is_some() {
                    "Zastąp plik"
                } else {
                    "Kopiuj plik"
                };
                format!(
                    "{op} z {} do {}",
                    ["lewego", "prawego"][i],
                    ["prawego", "lewego"][i]
                )
            }
        }
    }
    fn line(&self, r: &Row) -> String {
        format!(
            "{} – {}. {}",
            self.verb(r, r.action),
            r.path.display(),
            r.reason
        )
    }
    fn details(&self, r: &Row) -> String {
        let mut lines = vec![self.line(r)];
        for (s, n) in self.snap.at(&r.path).iter().enumerate() {
            let text = n.map(Node::label).unwrap_or_else(|| {
                if self.snap.trees[s].blocked.contains_key(&r.path) {
                    "brak dostępu"
                } else {
                    "brak"
                }
                .into()
            });
            lines.push(format!("{} panel – {text}", SIDES[s]));
        }
        lines.join("\r\n")
    }
    fn totals(&self) -> Totals {
        let mut t = Totals::default();
        for r in &self.rows {
            let side = match r.action {
                Skip => {
                    t.skip += 1;
                    if !r.choices.is_empty() {
                        t.conflict += 1
                    };
                    continue;
                }
                Copy(i) => {
                    let n = self.snap.at(&r.path)[i].unwrap();
                    t.bytes[1 - i] = t.bytes[1 - i].saturating_add(n.size);
                    if n.dir() {
                        t.folders += 1
                    } else {
                        t.copies += 1
                    }
                    if self.snap.at(&r.path)[1 - i].is_some() {
                        t.replaced += 1;
                    }
                    1 - i
                }
                Remove(i) => {
                    t.deleted += 1;
                    i
                }
            };
            if let Some(n) = self.snap.at(&r.path)[side] {
                t.bytes[2] = t.bytes[2].saturating_add(n.size);
            }
        }
        t
    }
    fn summary(&self) -> String {
        let t = self.totals();
        let mut text = format!(
            "{}. Pliki do skopiowania {}, w tym zastąpienia {}. Nowe foldery {}. Usunięcia {}. Pominięcia {}, w tym konflikty {}. Zgodne {}.",
            self.options.label(),
            t.copies,
            t.replaced,
            t.folders,
            t.deleted,
            t.skip,
            t.conflict,
            self.common.len()
        );
        for (i, label) in ["Lewy", "Prawy", "Odzyskiwanie"].iter().enumerate() {
            text.push_str(&format!(
                " {label} – potrzeba {}, wolne {}.",
                format_bytes(t.bytes[i]),
                format_bytes(self.snap.free[i].1)
            ));
        }
        if t.count() == 0 && t.skip == 0 {
            text.push_str(if self.common == self.snap.history {
                " Foldery są zgodne."
            } else {
                " Foldery są zgodne. Zapisz zgodny stan, aby rozpoznawać późniejsze zmiany."
            });
        }
        if self.incomplete {
            text.push_str(" Niepełne porównanie. Usuwanie wstrzymane.")
        }
        if t.deleted != 0 && self.empty_source() {
            text.push_str(" Uwaga! Źródło jest puste.");
        }
        if !t.fits(self.snap.free) {
            text.push_str(" Brak miejsca wraz z rezerwą. Zwolnij miejsce i porównaj ponownie.")
        }
        text
    }
    fn empty_source(&self) -> bool {
        self.options
            .source
            .is_some_and(|i| self.snap.trees[i].nodes.len() == 1)
    }
    fn actionable(&self) -> bool {
        let t = self.totals();
        t.fits(self.snap.free)
            && (t.count() != 0
                || self
                    .common
                    .iter()
                    .any(|(p, k)| self.snap.history.get(p) != Some(k))
                || (self.rows.is_empty() && self.common != self.snap.history))
    }
}
#[derive(Default)]
struct Totals {
    copies: usize,
    replaced: usize,
    folders: usize,
    deleted: usize,
    skip: usize,
    conflict: usize,
    bytes: [u64; 3],
}
impl Totals {
    fn count(&self) -> usize {
        self.copies + self.folders + self.deleted
    }
    fn fits(&self, free: [(u32, u64); 3]) -> bool {
        free.iter().enumerate().all(|(i, (vol, avail))| {
            let need: u128 = self
                .bytes
                .iter()
                .zip(free)
                .filter(|(_, f)| f.0 == *vol)
                .map(|(n, _)| *n as u128)
                .sum();
            (i != 2 && need == 0) || need + 1_048_576 <= *avail as u128
        })
    }
}
