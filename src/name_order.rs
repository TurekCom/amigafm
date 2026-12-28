//! The order of names in Windows Explorer: numbers by value and letters by the user's alphabet.

use windows_sys::Win32::Globalization::{
    LCMAP_SORTKEY, LCMapStringEx, NORM_IGNORECASE, SORT_DIGITSASNUMBERS,
};

/// Equal names in this order, such as "a" and "A", are told apart by the name itself.
#[derive(Clone, Debug, Eq, Ord, PartialEq, PartialOrd)]
pub(super) struct NameKey(Vec<u8>, String);

pub(super) fn name_key(name: &str) -> NameKey {
    key_in(std::ptr::null(), name)
}

// Gives the same order as StrCmpLogicalW, but calls Windows once for each name
// instead of once for each comparison.
fn key_in(locale: *const u16, name: &str) -> NameKey {
    let text: Vec<u16> = name.encode_utf16().collect();
    let mut key = vec![0; text.len() * 4 + 16];
    let map = |key: &mut [u8]| unsafe {
        // For a sort key the length of the output is in bytes.
        LCMapStringEx(locale, LCMAP_SORTKEY | NORM_IGNORECASE | SORT_DIGITSASNUMBERS,
            text.as_ptr(), text.len() as i32, key.as_mut_ptr().cast(), key.len() as i32,
            std::ptr::null(), std::ptr::null(), 0)
    };
    let mut length = map(&mut key);
    if length == 0 && !text.is_empty() {
        length = map(&mut []);
        key.resize(length.max(0) as usize, 0);
        length = map(&mut key);
    }
    key.truncate(length.max(0) as usize);
    if key.is_empty() {
        key = name.to_lowercase().into_bytes();
    }
    key.shrink_to_fit();
    NameKey(key, name.to_owned())
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows_sys::Win32::UI::Shell::StrCmpLogicalW;

    fn sorted(mut names: Vec<String>) -> Vec<String> {
        let polish = super::super::wide("pl-PL");
        names.sort_by_cached_key(|name| key_in(polish.as_ptr(), name));
        names
    }

    #[test]
    fn numbers_and_polish_letters_are_in_their_places() {
        let expected = ["Album", "Ćma", "Lustro", "Łódź", "Mama", "Rozdział 1", "Rozdział 2", "Rozdział 10",
            "Sok", "Śnieg", "Zebra", "Źrebak", "Żaba"].map(String::from).to_vec();
        let mut names = expected.clone();
        names.sort();
        assert_ne!(names, expected);
        assert_eq!(sorted(names), expected);
    }

    #[test]
    fn order_is_the_same_as_in_explorer_and_never_depends_on_the_input() {
        let names = ["a", "A", "ą", "a (2).txt", "a (10).txt", "a.txt", "a-b", "ab", "a_b", "a'b", "001", "01", "1", "1a",
            "v1.9", "v1.10", "", "!x", "-x", ".git", "日本", "🙂", "99999999999999999999999", "100000000000000000000000"];
        for left in names {
            for right in names {
                let (a, b) = (super::super::wide(left), super::super::wide(right));
                let explorer = unsafe { StrCmpLogicalW(a.as_ptr(), b.as_ptr()) }.cmp(&0);
                assert_eq!(name_key(left).0.cmp(&name_key(right).0), explorer, "{left} {right}");
                assert_eq!(name_key(left).cmp(&name_key(right)).is_eq(), left == right);
            }
        }
        let mut reversed: Vec<_> = names.map(String::from).to_vec();
        let ordered = sorted(reversed.clone());
        reversed.reverse();
        assert_eq!(sorted(reversed), ordered);
        let long = "Ż".repeat(5000);
        assert!(name_key(&long).0.len() > 5000);
    }

    #[test]
    #[ignore = "measurement"]
    fn sorting_50_000_names() {
        let names: Vec<_> = (0..50_000u64).map(|n| format!("Nagranie Łódź {} rozdział {}.mp3", n * 7919 % 50_000, n)).collect();
        for round in 0..3 {
            let (mut old, mut new) = (names.clone(), names.clone());
            let start = std::time::Instant::now();
            old.sort_by_cached_key(|name| name.to_lowercase());
            let before = start.elapsed();
            let start = std::time::Instant::now();
            new.sort_by_cached_key(|name| name_key(name));
            println!("{round}: {before:?} -> {:?}, key {} B", start.elapsed(), name_key(&names[0]).0.len());
        }
    }
}
