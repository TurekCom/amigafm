// Error texts are matched elsewhere, for example to ask for sudo or administrator
// rights, so they are only made readable here, right before they are shown or spoken.
const SERVER_ERRORS: [(&str, &str); 14] = [
    ("directory already exists", "Folder o tej nazwie już istnieje"),
    ("no such file or directory", "Nie ma takiego pliku lub folderu"),
    ("directory is not empty", "Folder nie jest pusty"),
    ("not enough permissions", "Brak uprawnień"),
    ("authentication failed", "Logowanie nie powiodło się"),
    ("connection error", "Nie udało się połączyć z serwerem"),
    ("not connected yet", "Brak połączenia z serwerem"),
    ("failed to create file", "Nie udało się utworzyć pliku"),
    ("failed to open file", "Nie udało się otworzyć pliku"),
    ("failed to remove file", "Nie udało się usunąć pliku"),
    ("could not stat file", "Nie udało się odczytać danych pliku"),
    ("unsupported feature", "Serwer nie obsługuje tej operacji"),
    ("protocol error", "Błąd protokołu serwera"),
    ("SSL error", "Błąd szyfrowanego połączenia"),
];

pub(super) fn for_display(message: impl Into<String>) -> String {
    let mut text = message.into();
    let mut from = 0;
    while let Some(start) = text[from..].find(" (os error ").map(|at| from + at) {
        let digits = start + " (os error ".len();
        let end = digits + text[digits..].bytes().take_while(|b| *b == b'-' || b.is_ascii_digit()).count();
        if end == digits || !text[end..].starts_with(')') {
            from = digits;
            continue;
        }
        // The system text already ends with a full stop, and so may the sentence around it.
        let doubled = text[..start].ends_with('.') && text[end + 1..].starts_with('.');
        text.replace_range(start..end + 1 + usize::from(doubled), "");
        from = start;
    }
    for (original, translated) in SERVER_ERRORS {
        // Only a whole error counts, alone or after our own introduction.
        let found = text.match_indices(original).map(|(at, _)| at).find(|&at| {
            let (before, after) = (&text[..at], &text[at + original.len()..]);
            (before.is_empty() || before.ends_with(": ") || before.ends_with(". "))
                && (after.is_empty() || after.starts_with(" (") || after.starts_with('.'))
        });
        if let Some(at) = found {
            text.replace_range(at..at + original.len(), translated);
            break;
        }
    }
    text
}

#[cfg(test)]
mod tests {
    use super::for_display;

    #[test]
    fn shown_errors_lose_system_codes_and_known_server_errors_are_polish() {
        for (text, shown) in [
            ("Odmowa dostępu. (os error 5)", "Odmowa dostępu."),
            ("Nie zapisano. Brak pliku. (os error 2). Zapisano 3 z 5.", "Nie zapisano. Brak pliku. Zapisano 3 z 5."),
            ("A (os error 5) i B (os error -3)", "A i B"),
            ("Plik (os error abc) żółty", "Plik (os error abc) żółty"),
            ("directory already exists (550 Nowy)", "Folder o tej nazwie już istnieje (550 Nowy)"),
            ("no such file or directory", "Nie ma takiego pliku lub folderu"),
            ("Błąd: protocol error (x)", "Błąd: Błąd protokołu serwera (x)"),
            ("Nie zapisano protocol error", "Nie zapisano protocol error"),
            ("protocol errors happen", "protocol errors happen"),
            ("Failure 4", "Failure 4"),
        ] {
            assert_eq!(for_display(text), shown);
        }
    }
}
