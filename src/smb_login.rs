use super::{DialogButton, ID_DIALOG_CANCEL, ID_DIALOG_YES, NetworkProtocol, NetworkResource, wide};
use std::io;
use windows_sys::Win32::NetworkManagement::WNet::{
    CONNECT_TEMPORARY, NETRESOURCEW, RESOURCETYPE_ANY, WNetAddConnection2W,
};

/// The login from the connection form for one share. It has no Debug, so the password
/// cannot reach a message by accident.
pub(super) struct Login {
    server: String,
    share: Option<String>,
    username: String,
    password: String,
}

#[derive(Debug, PartialEq, Eq)]
pub(super) enum Refusal {
    /// Windows keeps one account per server, and it already uses another one.
    OtherAccount,
    /// The form has no password, and Windows does not know one for this user.
    NoPassword,
    Error(String),
}

impl Login {
    /// Without a user name Windows signs in on its own, as before.
    pub(super) fn from_form(resource: &NetworkResource) -> Option<Self> {
        let username = resource.username.trim();
        if resource.protocol != NetworkProtocol::Smb || resource.anonymous || username.is_empty() {
            return None;
        }
        let share = resource
            .default_directory
            .trim()
            .split(['/', '\\'])
            .find(|part| !part.is_empty())
            .map(str::to_owned);
        Some(Self {
            server: resource.normalized_host(),
            share,
            username: username.to_owned(),
            password: resource.password.clone(),
        })
    }

    /// Without a share name only the server itself is known, and IPC$ signs in to it.
    fn target(&self) -> String {
        format!("\\\\{}\\{}", self.server, self.share.as_deref().unwrap_or("IPC$"))
    }

    pub(super) fn connect(&self) -> Result<(), Refusal> {
        self.connect_with(add_connection)
    }

    fn connect_with(&self, add: impl FnOnce(&str, &str, Option<&str>) -> u32) -> Result<(), Refusal> {
        // An empty field means the password Windows has for this user, not an empty password.
        let password = Some(self.password.as_str()).filter(|password| !password.is_empty());
        match add(&self.target(), &self.username, password) {
            0 => Ok(()),
            1219 => Err(Refusal::OtherAccount),
            86 | 1326 if password.is_none() => Err(Refusal::NoPassword),
            code => Err(Refusal::Error(self.explain(code))),
        }
    }

    fn explain(&self, code: u32) -> String {
        let server = &self.server;
        match code {
            86 | 1326 | 2202 => {
                format!("Serwer {server} nie przyjął nazwy użytkownika lub hasła. Sprawdź dane połączenia.")
            }
            5 => match &self.share {
                Some(share) => format!("Użytkownik {} nie ma dostępu do udziału {share} na serwerze {server}.", self.username),
                None => format!("Użytkownik {} nie ma dostępu do serwera {server}.", self.username),
            },
            51 | 53 | 64 | 121 | 1203 | 1231 | 1232 | 1225 | 1460 => {
                format!("Nie udało się połączyć z serwerem {server}. Sprawdź adres oraz to, czy serwer jest włączony.")
            }
            67 => match &self.share {
                Some(share) => format!("Windows nie widzi udziału {share} na serwerze {server}. Sprawdź nazwę udziału i adres serwera."),
                None => format!("Windows nie widzi serwera {server}. Sprawdź adres serwera."),
            },
            code => format!("Windows nie zalogował się na serwerze {server}. {}", io::Error::from_raw_os_error(code as i32)),
        }
    }

    fn no_password_question(&self) -> Vec<String> {
        vec![
            format!("Połączenie nie ma hasła, a serwer {} nie przyjął logowania jako {}.", self.server, self.username),
            "Możesz otworzyć zasób na koncie, które wybierze Windows. Aby zalogować się jako ten użytkownik, wpisz hasło w danych połączenia.".to_owned(),
        ]
    }

    fn other_account_question(&self) -> Vec<String> {
        vec![
            format!("Windows jest już połączony z serwerem {} na innym koncie i nie pozwala zalogować się drugi raz jako {}.", self.server, self.username),
            "Możesz otworzyć zasób na obecnym koncie. Aby użyć danych z tego połączenia, najpierw odłącz w Windows otwarte udziały i dyski sieciowe tego serwera.".to_owned(),
        ]
    }
}

/// Makes a connection without a drive letter. Windows forgets it after signing out.
fn add_connection(target: &str, username: &str, password: Option<&str>) -> u32 {
    let mut target = wide(target);
    let (username, password) = (wide(username), password.map(wide));
    unsafe {
        let mut resource: NETRESOURCEW = std::mem::zeroed();
        resource.dwType = RESOURCETYPE_ANY;
        resource.lpRemoteName = target.as_mut_ptr();
        let password = password.as_ref().map_or(std::ptr::null(), |password| password.as_ptr());
        WNetAddConnection2W(&resource, password, username.as_ptr(), CONNECT_TEMPORARY)
    }
}

impl super::AppState {
    /// Signs in to a Windows share with the data from the form. False means: do not open it.
    pub(super) unsafe fn sign_in_to_share(&mut self, resource: &NetworkResource) -> bool {
        let Some(login) = Login::from_form(resource) else {
            return true;
        };
        let result = super::run_read_only_worker(
            self.hwnd,
            "Logowanie do serwera",
            vec![format!("Logowanie do serwera {}.", login.server)],
            &self.nvda,
            move |_| {
                let result = login.connect();
                (login, result)
            },
        );
        match result {
            Ok(Some((_, Ok(())))) => true,
            Ok(Some((login, Err(refusal @ (Refusal::OtherAccount | Refusal::NoPassword))))) => {
                let (question, open) = if refusal == Refusal::OtherAccount {
                    (login.other_account_question(), "&Otwórz na obecnym koncie")
                } else {
                    (login.no_password_question(), "&Otwórz na koncie z Windows")
                };
                super::show_choice_prompt(
                    self.hwnd,
                    "Logowanie do serwera",
                    question,
                    vec![
                        DialogButton { id: ID_DIALOG_YES, label: open, is_default: true },
                        DialogButton { id: ID_DIALOG_CANCEL, label: "&Anuluj", is_default: false },
                    ],
                    Some(&self.nvda),
                ) == ID_DIALOG_YES
            }
            Ok(Some((_, Err(Refusal::Error(message))))) => {
                self.report_error(message);
                false
            }
            Ok(None) => false,
            Err(error) => {
                self.report_error(error);
                false
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn form(directory: &str) -> NetworkResource {
        NetworkResource {
            protocol: NetworkProtocol::Smb,
            host: "nas".to_owned(),
            username: " FIRMA\\jan ".to_owned(),
            password: "taj ne".to_owned(),
            default_directory: directory.to_owned(),
            ..Default::default()
        }
    }

    #[test]
    fn the_form_login_goes_to_the_share_and_not_to_a_folder_in_it() {
        for (directory, target) in [
            ("dane", "\\\\nas\\dane"),
            ("/dane/2026/plany", "\\\\nas\\dane"),
            ("dane\\2026", "\\\\nas\\dane"),
            ("", "\\\\nas\\IPC$"),
        ] {
            let login = Login::from_form(&form(directory)).unwrap();
            let result = login.connect_with(|share, username, password| {
                assert_eq!((share, username, password), (target, "FIRMA\\jan", Some("taj ne")));
                0
            });
            assert_eq!(result, Ok(()));
        }
        // Windows looks for its own password of this user, and the user hears when it fails.
        let login = Login::from_form(&NetworkResource { password: String::new(), ..form("dane") }).unwrap();
        let result = login.connect_with(|_, username, password| {
            assert_eq!((username, password), ("FIRMA\\jan", None));
            1326
        });
        assert_eq!(result, Err(Refusal::NoPassword));
        assert!(login.no_password_question()[0].contains("jako FIRMA\\jan"));
        // Windows signs in on its own when the form has no user.
        assert!(Login::from_form(&NetworkResource { username: " ".to_owned(), ..form("dane") }).is_none());
        assert!(Login::from_form(&NetworkResource { anonymous: true, ..form("dane") }).is_none());
        assert!(Login::from_form(&NetworkResource { protocol: NetworkProtocol::Sftp, ..form("dane") }).is_none());
    }

    #[test]
    fn a_refused_login_says_why_and_never_shows_the_password() {
        for (directory, code, reason) in [
            ("dane", 1326, "nie przyjął nazwy użytkownika lub hasła"),
            ("dane", 86, "nie przyjął nazwy użytkownika lub hasła"),
            ("dane", 5, "nie ma dostępu do udziału dane"),
            ("dane", 53, "Nie udało się połączyć z serwerem nas"),
            ("dane", 67, "nie widzi udziału dane"),
            ("", 67, "nie widzi serwera nas"),
            ("dane", 1909, "Windows nie zalogował się na serwerze nas. "),
        ] {
            let login = Login::from_form(&form(directory)).unwrap();
            let Err(Refusal::Error(text)) = login.connect_with(|_, _, _| code) else { panic!("{code}") };
            assert!(text.contains(reason), "{text}");
            assert!(!text.contains("taj ne") && !text.contains("IPC$"), "{text}");
        }
        let login = Login::from_form(&form("dane")).unwrap();
        assert_eq!(login.connect_with(|_, _, _| 1219), Err(Refusal::OtherAccount));
        assert!(!login.other_account_question().concat().contains("taj ne"));
    }
}
