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

// Library details that hide the reason, with the opening parenthesis kept by some of them.
const CONNECTION_ERRORS: [(&str, &str); 6] = [
    ("error trying to connect: operation timed out", "Serwer nie odpowiedział na czas"),
    ("error trying to connect: tcp connect error: ", "Nie udało się połączyć z serwerem. "),
    ("error trying to connect: dns error: ", "Nie udało się ustalić adresu serwera. Sprawdź nazwę serwera i połączenie z siecią. "),
    ("error trying to connect: ", "Nie udało się połączyć z serwerem. "),
    ("operation timed out", "Serwer nie odpowiedział na czas"),
    ("", "Połączenie z serwerem zostało przerwane. "),
];

/// Finds an error at the start of the text or after our own introduction.
fn find_error(text: &str, error: &str) -> Option<usize> {
    text.match_indices(error).map(|(at, _)| at).find(|&at| {
        let before = &text[..at];
        before.is_empty() || before.ends_with(": ") || before.ends_with(". ")
    })
}

/// Splits "details) rest" at the parenthesis that closes the details.
fn split_details(text: &str) -> Option<(&str, &str)> {
    let mut depth = 0;
    for (at, character) in text.char_indices() {
        match character {
            '(' => depth += 1,
            ')' if depth == 0 => return Some((&text[..at], &text[at + 1..])),
            ')' => depth -= 1,
            _ => {}
        }
    }
    None
}

fn replace_details(text: &str, error: &str, describe: impl FnOnce(&str) -> Option<String>) -> Option<String> {
    let start = find_error(text, error)?;
    let (details, rest) = split_details(&text[start + error.len()..])?;
    let shown = describe(details)?;
    // The details can already end with a full stop.
    let rest = if shown.ends_with('.') { rest.strip_prefix('.').unwrap_or(rest) } else { rest };
    Some(format!("{}{shown}{rest}", &text[..start]))
}

fn failed_request(text: &str) -> Option<String> {
    const REQUEST: &str = "error sending request for url (";
    let start = find_error(text, REQUEST)?;
    let details = text[start..].split_once("): ")?.1;
    let (known, shown) = CONNECTION_ERRORS.iter().find(|(known, _)| details.starts_with(known))?;
    Some(format!("{}{shown}{}", &text[..start], &details[known.len()..]))
}

fn plain_reason(text: &str) -> Option<String> {
    failed_request(text)
        .or_else(|| replace_details(text, "protocol error (", |details| {
            if details.to_lowercase().contains("permission denied") {
                Some("Brak uprawnień".to_owned())
            } else {
                failed_request(details)
            }
        }))
        .or_else(|| replace_details(text, "authentication failed (", |details| {
            const CHECK: &str = "Logowanie nie powiodło się. Sprawdź nazwę użytkownika i hasło.";
            if details == "password authentication failed" {
                return Some(CHECK.to_owned());
            }
            let answer = details.strip_prefix("Invalid response: [530] ")?.trim();
            Some(format!("{CHECK} Odpowiedź serwera: {}", answer.strip_prefix("530 ").unwrap_or(answer)))
        }))
        .or_else(|| replace_details(text, "connection error (", |details| {
            let reason = details.strip_prefix("Connection error: ").or_else(|| {
                details.strip_prefix("SSH connection failed: ")?.split_once("message: \"")?.1.split_once('"').map(|parts| parts.0)
            })?;
            Some(format!("Nie udało się połączyć z serwerem. {reason}"))
        }))
}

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
    if let Some(plain) = plain_reason(&text) {
        return plain;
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
            (
                "protocol error (error sending request for url (http://nas/a(1)/): error trying to connect: tcp connect error: Host odmawia. (os error 10061))",
                "Nie udało się połączyć z serwerem. Host odmawia.",
            ),
            (
                "Zapis czeka. error sending request for url (https://nas/): error trying to connect: dns error: Nieznany host. (os error 11001) Kopia robocza: C:\\a",
                "Zapis czeka. Nie udało się ustalić adresu serwera. Sprawdź nazwę serwera i połączenie z siecią. Nieznany host. Kopia robocza: C:\\a",
            ),
            ("error sending request for url (https://nas/): operation timed out", "Serwer nie odpowiedział na czas"),
            ("protocol error (Could not read directory: Permission denied: Permission denied)", "Brak uprawnień"),
            ("Błąd: protocol error (Invalid response: [550] 550 Permission denied). Dalej.", "Błąd: Brak uprawnień. Dalej."),
            (
                "authentication failed (password authentication failed)",
                "Logowanie nie powiodło się. Sprawdź nazwę użytkownika i hasło.",
            ),
            (
                "connection error (SSH connection failed: IO(Os { code: 10061, kind: ConnectionRefused, message: \"Host odmawia.\" }))",
                "Nie udało się połączyć z serwerem. Host odmawia.",
            ),
        ] {
            assert_eq!(for_display(text), shown);
        }
    }
}
