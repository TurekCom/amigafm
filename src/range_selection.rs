use std::collections::HashSet;
use std::path::{Path, PathBuf};

pub(super) struct RangeSelection {
    pub(super) anchor: usize,
    added: HashSet<PathBuf>,
}

pub(super) fn adjacent_row(row: usize, len: usize, forward: bool) -> Option<usize> {
    let next = if forward { row.checked_add(1)? } else { row.checked_sub(1)? };
    (next < len).then_some(next)
}

pub(super) fn nearest_marked(
    row: usize, len: usize, forward: bool, marked: impl Fn(usize) -> bool,
) -> Option<usize> {
    std::iter::successors(adjacent_row(row, len, forward), |&i| adjacent_row(i, len, forward))
        .find(|&i| marked(i))
}

pub(super) fn extend<'a>(
    range: &mut Option<RangeSelection>,
    marks: &mut HashSet<PathBuf>,
    row: usize,
    next: usize,
    path_at: impl Fn(usize) -> Option<&'a Path>,
) -> [Option<usize>; 2] {
    let first = range.is_none();
    let range = range.get_or_insert_with(|| RangeSelection { anchor: row, added: HashSet::new() });
    let mut add = |row| {
        let path = path_at(row)?;
        if marks.contains(path) {
            return None;
        }
        marks.insert(path.to_owned());
        range.added.insert(path.to_owned());
        Some(row)
    };
    let initial = first.then(|| add(row)).flatten();
    let changed = if next.abs_diff(range.anchor) > row.abs_diff(range.anchor) {
        add(next)
    } else {
        path_at(row).filter(|path| range.added.remove(*path) && marks.remove(*path)).map(|_| row)
    };
    [initial, changed]
}

// Walk the same range as consecutive Shift+Arrow steps, including a change
// of direction across the anchor. Redraw only after the marks are complete.
pub(super) fn extend_to<'a>(
    range: &mut Option<RangeSelection>,
    marks: &mut HashSet<PathBuf>,
    mut row: usize,
    end: usize,
    path_at: impl Fn(usize) -> Option<&'a Path>,
) -> Vec<usize> {
    let mut changed = Vec::new();
    while row != end {
        let next = if row < end { row + 1 } else { row - 1 };
        changed.extend(extend(range, marks, row, next, &path_at).into_iter().flatten());
        row = next;
    }
    changed
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn opposite_edges_keep_the_anchor_and_skip_non_file_rows() {
        let mut range = None;
        let mut marks = HashSet::from([PathBuf::from("B"), PathBuf::from("Hidden")]);
        let paths = [None, Some("A"), Some("B"), Some("C"), None, Some("D"), Some("E")];
        let at = |i: usize| paths[i].map(Path::new);
        assert_eq!(extend_to(&mut range, &mut marks, 3, 0, at), vec![3, 1]);
        assert_eq!(extend_to(&mut range, &mut marks, 0, 6, at), vec![1, 5, 6]);
        assert_eq!(marks, HashSet::from(["B".into(), "C".into(), "D".into(), "E".into(), "Hidden".into()]));
        assert_eq!(extend_to(&mut range, &mut marks, 6, 5, at), vec![6]);
        assert_eq!(extend_to(&mut range, &mut marks, 5, 5, at), Vec::<usize>::new());
    }

    #[test]
    fn reversing_a_range_preserves_individually_marked_and_hidden_items() {
        let mut range = None;
        let mut marks = HashSet::from([PathBuf::from("B"), PathBuf::from("Poza filtrem")]);
        let paths = [None, Some("A"), Some("B"), Some("C"), Some("D")];
        let path_at = |row: usize| paths[row].map(Path::new);
        assert_eq!(extend(&mut range, &mut marks, 1, 2, path_at), [Some(1), None]);
        assert_eq!(extend(&mut range, &mut marks, 2, 3, path_at), [None, Some(3)]);
        assert!(marks.contains(Path::new("C")));
        assert_eq!(extend(&mut range, &mut marks, 3, 2, path_at), [None, Some(3)]);
        assert_eq!(extend(&mut range, &mut marks, 2, 1, path_at), [None, None]);
        assert_eq!(extend(&mut range, &mut marks, 1, 0, path_at), [None, None]);
        assert_eq!(marks, HashSet::from(["A".into(), "B".into(), "Poza filtrem".into()]));
    }
}
