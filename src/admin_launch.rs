use super::{AppState, EntryKind, PanelLocation, partitions, path_wide, wide};
use std::{
    ffi::{OsStr, OsString},
    io,
    os::windows::ffi::{OsStrExt, OsStringExt},
    path::Path,
    ptr::null,
};
use windows_sys::Win32::{
    Foundation::{ERROR_CANCELLED, ERROR_ELEVATION_REQUIRED, ERROR_NO_ASSOCIATION, HWND},
    UI::{
        Shell::{
            IsUserAnAdmin, SEE_MASK_FLAG_NO_UI, SEE_MASK_NOASYNC, SHELLEXECUTEINFOW,
            ShellExecuteExW,
        },
        WindowsAndMessaging::SW_SHOW,
    },
};

pub(super) fn elevated() -> bool {
    unsafe { IsUserAnAdmin() != 0 }
}

pub(super) fn cancelled(error: &io::Error) -> bool {
    error.raw_os_error() == Some(ERROR_CANCELLED as i32)
}

pub(super) fn no_association(error: &io::Error) -> bool {
    error.raw_os_error() == Some(ERROR_NO_ASSOCIATION as i32)
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
enum Program {
    Exe,
    Msi,
}

fn program(path: &Path) -> Option<Program> {
    if !path.is_absolute() {
        return None;
    }
    let ext = path.extension()?;
    if ext.eq_ignore_ascii_case("exe") {
        Some(Program::Exe)
    } else if ext.eq_ignore_ascii_case("msi") {
        Some(Program::Msi)
    } else {
        None
    }
}

// Quote a single Windows filename argument, including a root directory's trailing backslash.
fn path_argument(option: &str, path: &Path) -> io::Result<OsString> {
    let mut args: Vec<u16> = format!("{option} \"").encode_utf16().collect();
    let path: Vec<u16> = path.as_os_str().encode_wide().collect();
    if path.iter().any(|&c| c == 0 || c == u16::from(b'"')) {
        return Err(io::Error::new(
            io::ErrorKind::InvalidInput,
            "Nieprawidłowa ścieżka",
        ));
    }
    args.extend_from_slice(&path);
    args.extend(path.iter().rev().take_while(|&&c| c == u16::from(b'\\')));
    args.push(u16::from(b'"'));
    Ok(OsString::from_wide(&args))
}

fn shell(owner: HWND, verb: &str, file: &Path, args: Option<&OsStr>) -> io::Result<()> {
    let _com = unsafe { super::ComApartment::new()? };
    let verb = wide(verb);
    let target = path_wide(file);
    let args = args.map(|s| s.encode_wide().chain(Some(0)).collect::<Vec<_>>());
    let mut info = SHELLEXECUTEINFOW {
        cbSize: size_of::<SHELLEXECUTEINFOW>() as u32,
        hwnd: owner,
        fMask: SEE_MASK_FLAG_NO_UI | SEE_MASK_NOASYNC,
        lpFile: target.as_ptr(),
        lpVerb: verb.as_ptr(),
        lpParameters: args.as_ref().map_or(null(), |a| a.as_ptr()),
        nShow: SW_SHOW,
        ..unsafe { std::mem::zeroed() }
    };
    if unsafe { ShellExecuteExW(&mut info) } != 0 {
        Ok(())
    } else {
        Err(io::Error::last_os_error())
    }
}

pub(super) fn run_program(owner: HWND, path: &Path) -> io::Result<()> {
    match program(path) {
        Some(Program::Exe) => shell(owner, "runas", path, None),
        Some(Program::Msi) => {
            let installer = partitions::system_tool("msiexec.exe")?;
            shell(
                owner,
                "runas",
                Path::new(installer.get_program()),
                Some(&path_argument("/i", path)?),
            )
        }
        None => Err(io::Error::new(
            io::ErrorKind::InvalidInput,
            "Wybierz program EXE lub instalator MSI",
        )),
    }
}

#[derive(Debug, Eq, PartialEq)]
pub(super) enum Opened {
    Shortcut,
    Chooser,
}

/// Opens the shortcut file itself, because only Windows knows its arguments and folder.
/// When its target has no program, asks for one for the target.
pub(super) fn open_shortcut(
    shortcut: &Path,
    target: Option<&Path>,
    open: impl FnOnce(&Path) -> io::Result<()>,
    choose: impl FnOnce(&Path) -> io::Result<()>,
) -> io::Result<Opened> {
    match (open(shortcut), target) {
        (Err(error), Some(target)) if no_association(&error) => choose(target).map(|()| Opened::Chooser),
        (result, _) => result.map(|()| Opened::Shortcut),
    }
}

pub(super) fn open(owner: HWND, target: &Path) -> io::Result<()> {
    match shell(owner, "open", target, None) {
        Err(e)
            if e.raw_os_error() == Some(ERROR_ELEVATION_REQUIRED as i32)
                && program(target).is_some()
                && !elevated() =>
        {
            run_program(owner, target)
        }
        result => result,
    }
}

pub(super) fn launch_app(owner: HWND, args: Option<&OsStr>) -> io::Result<()> {
    shell(owner, "runas", &std::env::current_exe()?, args)
}

impl AppState {
    pub(super) fn admin_program(&self, index: usize) -> Option<&Path> {
        let panel = &self.panels[index];
        if !matches!(
            panel.location,
            PanelLocation::Filesystem(_) | PanelLocation::FavoriteFiles
        ) {
            return None;
        }
        let entry = panel.selected_entry()?;
        let path = entry.path.as_deref()?;
        if entry.kind != EntryKind::File
            || (!panel.marked.is_empty()
                && (panel.marked.len() != 1 || !panel.marked.contains(path)))
        {
            return None;
        }
        program(path).map(|_| path)
    }

    pub(super) fn report_launch(&mut self, result: io::Result<()>) {
        match result {
            Ok(()) => (),
            Err(error) if cancelled(&error) => {
                self.notify("Anulowano żądanie uprawnień administratora")
            }
            Err(error) => self.report_error(format!("Nie udało się uruchomić programu: {error}")),
        }
    }

    pub(super) unsafe fn offer_admin_folder(&mut self, index: usize, cause: &io::Error) -> bool {
        if self.active_panel != index
            || elevated()
            || self.panels[index].is_search_active()
            || !(cause.kind() == io::ErrorKind::PermissionDenied
                || matches!(cause.raw_os_error(), Some(740 | 1314)))
        {
            return false;
        }
        let (detail, args) = match &self.panels[index].location {
            PanelLocation::Filesystem(path) if super::file_details::is_local_volume(path) => {
                let Ok(args) = path_argument("--browse-folder", path) else {
                    return false;
                };
                (format!("Folder: {}", path.display()), args)
            }
            PanelLocation::Partition(_)
            | PanelLocation::PartitionList(super::partition_browser::List::Disks) => (
                "W nowym oknie wybierz partycję z listy.".into(),
                OsString::from("--partition-list"),
            ),
            _ => return false,
        };
        if self.confirm_elevated_operation(
            "Otwórz nowe okno Amiga FM jako administrator",
            vec![detail],
        ) {
            let result = launch_app(self.hwnd, Some(&args));
            self.report_launch(result);
        }
        true
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn elevation_only_for_explicit_program_types() {
        assert_eq!(program(Path::new(r"C:\setup.MsI")), Some(Program::Msi));
        assert_eq!(program(Path::new(r"C:\apps\tool.EXE")), Some(Program::Exe));
        for path in [
            "relative.exe",
            r"C:\x.exe.lnk",
            r"C:\script.cmd",
            r"C:\track.mp3",
        ] {
            assert_eq!(program(Path::new(path)), None);
        }
    }

    #[test]
    fn shortcut_is_opened_itself_and_only_a_missing_program_opens_the_chooser() {
        use std::cell::RefCell;
        let shortcut = Path::new(r"C:\Pulpit\Plan.lnk");
        let target = Path::new(r"C:\Dane\plan.nieznany");
        let run = |target: Option<&Path>, code: Option<u32>| {
            let calls = RefCell::new(Vec::new());
            let result = open_shortcut(shortcut, target, |path| {
                calls.borrow_mut().push(path.to_owned());
                code.map_or(Ok(()), |code| Err(io::Error::from_raw_os_error(code as i32)))
            }, |path| {
                calls.borrow_mut().push(path.to_owned());
                Ok(())
            });
            (result.map_err(|error| error.raw_os_error().unwrap() as u32), calls.into_inner())
        };
        let own = vec![shortcut.to_owned()];
        assert_eq!(run(Some(target), None), (Ok(Opened::Shortcut), own.clone()));
        assert_eq!(run(Some(target), Some(ERROR_NO_ASSOCIATION)),
            (Ok(Opened::Chooser), vec![shortcut.to_owned(), target.to_owned()]));
        for code in [2, 5, 53, ERROR_CANCELLED] {
            assert_eq!(run(Some(target), Some(code)), (Err(code), own.clone()));
        }
        // A shortcut to a Windows app has no file to choose a program for.
        assert_eq!(run(None, Some(ERROR_NO_ASSOCIATION)), (Err(ERROR_NO_ASSOCIATION), own));
    }

    #[test]
    fn paths_are_single_arguments_not_switches() {
        assert_eq!(
            path_argument("/i", Path::new(r"C:\my setup.msi")).unwrap(),
            OsStr::new(r#"/i "C:\my setup.msi""#)
        );
        assert_eq!(
            path_argument("--browse-folder", Path::new("C:\\")).unwrap(),
            OsStr::new(r#"--browse-folder "C:\\""#)
        );
        assert!(path_argument("/i", Path::new("a\"b")).is_err());
        assert!(!no_association(&io::Error::from_raw_os_error(1223)));
    }
}
