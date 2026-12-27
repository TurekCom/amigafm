use lofty::{
    config::WriteOptions,
    file::TaggedFile,
    prelude::{Accessor, TagExt, TaggedFileExt},
    tag::Tag,
};
use sha2::{Digest, Sha256};
use std::{
    fs::{self, OpenOptions},
    os::windows::{
        ffi::OsStrExt,
        fs::{MetadataExt, OpenOptionsExt},
        process::CommandExt,
    },
    path::{Path, PathBuf},
    process::Command,
    ptr::null,
};
use windows_sys::Win32::Storage::FileSystem::ReplaceFileW;
pub const NAME: &str = "Edytuj tagi…";
pub const KEY: &str = "Ctrl+E";
pub const HELP:&str="Zmień tytuł, wykonawcę i album. Delete czyści zaznaczony tekst. Enter zapisuje, Escape anuluje. Przed zapisem program sprawdza zgodność dźwięku.";
pub type Fields = [String; 3];
type R<T> = Result<T, &'static str>;
const READ: &str = "Nie można odczytać tego pliku. Sprawdź dostęp i pobierz plik z chmury na dysk.";
const WRITE: &str =
    "Nie udało się zapisać tagów. Sprawdź uprawnienia, wolne miejsce lub zatrzymaj odtwarzanie.";
const CHANGED: &str = "Plik zmienił się w czasie edycji. Otwórz edytor ponownie.";
const VERIFY: &str =
    "Nie udało się potwierdzić zgodności dźwięku lub tagów. Oryginał pozostał bez zmian.";
fn wide(s: &std::ffi::OsStr) -> Vec<u16> {
    s.encode_wide().chain([0]).collect()
}
fn ff() -> PathBuf {
    std::env::current_exe()
        .ok()
        .and_then(|p| p.parent().map(|d| d.join(r"tools\ffmpeg\ffmpeg.exe")))
        .filter(|p| p.is_file())
        .unwrap_or_else(|| PathBuf::from(r"C:\Program Files\Amiga FM\tools\ffmpeg\ffmpeg.exe"))
}
pub fn supported(p: &Path) -> bool {
    p.is_absolute()
        && !p.as_os_str().to_string_lossy().starts_with(r"\\")
        && p.extension()
            .and_then(|s| s.to_str())
            .is_some_and(|s| ["mp3", "flac"].iter().any(|e| s.eq_ignore_ascii_case(e)))
}
fn check(p: &Path) -> R<(u64, u64)> {
    if !supported(p) {
        return Err(READ);
    }
    let m = fs::symlink_metadata(p).map_err(|_| READ)?;
    if !m.is_file() || m.file_attributes() & (0x1000 | 0x40000 | 0x400000 | 0x400) != 0 {
        return Err(READ);
    }
    if m.permissions().readonly() {
        return Err("Plik jest tylko do odczytu.");
    }
    Ok((m.len(), m.last_write_time()))
}
fn parse(p: &Path) -> R<TaggedFile> {
    let f = lofty::read_from_path(p).map_err(|_| READ)?;
    let ext = p.extension().and_then(|v| v.to_str()).unwrap_or_default();
    if !matches!(
        (ext.to_ascii_lowercase().as_str(), f.file_type()),
        ("flac", lofty::file::FileType::Flac) | ("mp3", lofty::file::FileType::Mpeg)
    ) {
        return Err(READ);
    }
    Ok(f)
}
fn fields(f: &TaggedFile) -> Fields {
    let mut out = Fields::default();
    for tag in f.primary_tag().into_iter().chain(f.tags()) {
        for (dst, s) in out.iter_mut().zip([tag.title(), tag.artist(), tag.album()]) {
            if dst.is_empty() {
                if let Some(s) = s {
                    *dst = s.into_owned()
                }
            }
        }
    }
    out
}
struct Document {
    path: PathBuf,
    stamp: (u64, u64),
    values: Fields,
}
impl Document {
    fn open(path: PathBuf) -> R<Self> {
        let stamp = check(&path)?;
        let values = fields(&parse(&path)?);
        if check(&path)? != stamp {
            return Err(CHANGED);
        }
        Ok(Self {
            path,
            stamp,
            values,
        })
    }
}
fn digest(p: &Path) -> R<Vec<u8>> {
    let result = Command::new(ff())
        .creation_flags(0x08000000)
        .args([
            "-nostdin",
            "-v",
            "error",
            "-xerror",
            "-protocol_whitelist",
            "file",
            "-f",
            if p.extension().unwrap().eq_ignore_ascii_case("mp3") {
                "mp3"
            } else {
                "flac"
            },
            "-i",
        ])
        .arg(p)
        .args([
            "-map", "0:a", "-c:a", "copy", "-f", "hash", "-hash", "sha256", "-",
        ])
        .output()
        .map_err(|_| VERIFY)?;
    if !result.status.success()
        || !result.stdout.starts_with(b"SHA256=")
        || result.stdout.len() < 71
        || result.stdout.starts_with(b"SHA256=e3b0c44298fc1c14")
    {
        return Err(VERIFY);
    }
    Ok(result.stdout)
}
fn hash(p: &Path) -> R<Vec<u8>> {
    let mut data = fs::File::open(p).map_err(|_| READ)?;
    let mut h = Sha256::new();
    std::io::copy(&mut data, &mut h).map_err(|_| READ)?;
    Ok(h.finalize().to_vec())
}
struct Temp(PathBuf);
impl Drop for Temp {
    fn drop(&mut self) {
        let _ = fs::remove_file(&self.0);
    }
}
fn rewrite(p: &Path, values: &Fields, clear: bool) -> R<()> {
    let mut f = parse(p)?;
    let old = fields(&f);
    let primary = f.primary_tag_type();
    let pics = |f: &TaggedFile| {
        f.tags()
            .iter()
            .flat_map(|t| t.pictures())
            .map(|x| Sha256::digest(x.data()))
            .collect::<Vec<_>>()
    };
    let artwork = pics(&f);
    if !clear && f.primary_tag().is_none() {
        f.insert_tag(Tag::new(primary));
    }
    for t in f.tags().iter().map(Tag::tag_type).collect::<Vec<_>>() {
        if clear {
            t.remove_from_path(p, WriteOptions::default())
                .map_err(|_| WRITE)?;
            continue;
        }
        let tag = f.tag_mut(t).ok_or(READ)?;
        let mut dirty = false;
        for (i, s) in values.iter().enumerate() {
            if t != primary && !s.is_empty() {
                continue;
            }
            if old[i] == *s {
                continue;
            }
            dirty = true;
            match (i, s.is_empty()) {
                (0, true) => tag.remove_title(),
                (0, false) => tag.set_title(s.clone()),
                (1, true) => tag.remove_artist(),
                (1, false) => tag.set_artist(s.clone()),
                (_, true) => tag.remove_album(),
                (_, false) => tag.set_album(s.clone()),
            }
        }
        if dirty {
            tag.save_to_path(p, WriteOptions::default())
                .map_err(|_| WRITE)?;
        }
    }
    let after = parse(p)?;
    if clear {
        if after
            .tags()
            .iter()
            .any(|t| !t.is_empty() || !t.pictures().is_empty())
        {
            return Err(VERIFY);
        }
    } else if fields(&after) != *values || pics(&after) != artwork {
        return Err(VERIFY);
    }
    Ok(())
}
fn save(doc: &Document, values: Fields, clear: bool) -> R<Fields> {
    let p = &doc.path;
    if check(p)? != doc.stamp {
        return Err(CHANGED);
    }
    if !clear && values == doc.values {
        return Ok(values);
    }
    let id = format!(
        "{}-{}",
        std::process::id(),
        std::time::SystemTime::now()
            .duration_since(std::time::UNIX_EPOCH)
            .map_err(|_| WRITE)?
            .as_nanos()
    );
    let tmp = p.with_file_name(format!(
        ".tagi-{id}.{}",
        p.extension().unwrap().to_string_lossy()
    ));
    let mut source = OpenOptions::new()
        .read(true)
        .share_mode(1 | 4)
        .open(p)
        .map_err(|_| READ)?;
    let mut out = OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(&tmp)
        .map_err(|_| WRITE)?;
    let guard = Temp(tmp.clone());
    std::io::copy(&mut source, &mut out).map_err(|_| WRITE)?;
    drop(out);
    let original = hash(&tmp)?;
    if fields(&parse(&tmp)?) != doc.values {
        return Err(CHANGED);
    }
    let sound = digest(&tmp)?;
    rewrite(&tmp, &values, clear)?;
    if digest(&tmp)? != sound {
        return Err(VERIFY);
    }
    OpenOptions::new()
        .write(true)
        .open(&tmp)
        .and_then(|f| f.sync_all())
        .map_err(|_| WRITE)?;
    if check(p)? != doc.stamp || hash(p)? != original {
        return Err(CHANGED);
    }
    drop(source);
    if unsafe {
        ReplaceFileW(
            wide(p.as_os_str()).as_ptr(),
            wide(tmp.as_os_str()).as_ptr(),
            null(),
            0,
            null(),
            null(),
        )
    } == 0
    {
        return Err(WRITE);
    }
    drop(guard);
    Ok(if clear { Fields::default() } else { values })
}
use std::{
    ptr::null_mut,
    sync::mpsc::{channel, Receiver, TryRecvError},
};
use windows_sys::Win32::{
    Foundation::*,
    System::LibraryLoader::GetModuleHandleW,
    UI::{Input::KeyboardAndMouse::*, WindowsAndMessaging::*},
};
fn w(s: &str) -> Vec<u16> {
    s.encode_utf16().chain([0]).collect()
}
fn template() -> Vec<u32> {
    let mut t = Vec::<u16>::new();
    let d = |t: &mut Vec<u16>, x: u32| t.extend([x as u16, (x >> 16) as u16]);
    d(
        &mut t,
        WS_POPUP
            | WS_CAPTION
            | WS_SYSMENU
            | DS_MODALFRAME as u32
            | DS_SETFONT as u32
            | DS_CENTER as u32,
    );
    d(&mut t, 0);
    t.extend([10, 0, 0, 305, 129, 0, 0]);
    t.extend(w("Edytuj tagi"));
    t.push(10);
    t.extend(w("Segoe UI"));
    let mut ctrl =
        |id: u16, class: u16, text: &str, x: u16, y: u16, width: u16, h: u16, style: u32| {
            if t.len() % 2 != 0 {
                t.push(0)
            }
            d(&mut t, WS_CHILD | WS_VISIBLE | style);
            d(&mut t, 0);
            t.extend([x, y, width, h, id, 0xffff, class]);
            t.extend(w(text));
            t.push(0)
        };
    for (i, s) in ["&Tytuł", "&Wykonawca", "&Album"].iter().enumerate() {
        let y = 8 + 22 * i as u16;
        ctrl(30 + i as u16, 0x82, s, 7, y + 2, 61, 14, 0);
        ctrl(
            10 + i as u16,
            0x81,
            "",
            70,
            y,
            227,
            16,
            WS_TABSTOP | ES_AUTOHSCROLL as u32,
        )
    }
    ctrl(20, 0x82, "Odczytywanie tagów…", 7, 75, 290, 21, 0);
    ctrl(
        1,
        0x80,
        "&Zapisz",
        7,
        102,
        62,
        18,
        WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
    );
    ctrl(2, 0x80, "Anuluj", 75, 102, 62, 18, WS_TABSTOP);
    ctrl(
        3,
        0x80,
        "&Usuń wszystkie tagi…",
        143,
        102,
        154,
        18,
        WS_TABSTOP,
    );
    if t.len() % 2 != 0 {
        t.push(0)
    }
    t.chunks_exact(2)
        .map(|p| p[0] as u32 | ((p[1] as u32) << 16))
        .collect()
}
enum Reply {
    Loaded(R<Document>),
    Saved(R<Fields>),
}
struct Session {
    doc: Option<Document>,
    rx: Option<Receiver<Reply>>,
    saved: Option<Fields>,
}
unsafe fn busy(h: HWND, yes: bool) {
    for id in [10, 11, 12, 1, 2, 3] {
        EnableWindow(GetDlgItem(h, id), (!yes) as i32);
    }
    if !yes {
        SetFocus(GetDlgItem(h, 10));
        PostMessageW(GetDlgItem(h, 10), 0xb1, 0, -1);
    }
}
unsafe fn text(h: HWND, id: i32) -> String {
    let mut v = vec![0; GetWindowTextLengthW(GetDlgItem(h, id)) as usize + 1];
    let n = GetDlgItemTextW(h, id, v.as_mut_ptr(), v.len() as i32);
    String::from_utf16_lossy(&v[..n as usize])
}
unsafe extern "system" fn proc(h: HWND, m: u32, wp: usize, lp: isize) -> isize {
    if m == WM_INITDIALOG {
        SetWindowLongPtrW(h, GWLP_USERDATA, lp);
        busy(h, true);
        if SetTimer(h, 1, 35, None) == 0 {
            EndDialog(h, -1);
        }
        return 0;
    }
    if !matches!(m, WM_CLOSE | WM_TIMER | WM_COMMAND) {
        return 0;
    }
    let ptr = GetWindowLongPtrW(h, GWLP_USERDATA) as *mut Session;
    if ptr.is_null() {
        return 0;
    }
    if m == WM_TIMER {
        if let Some(rx) = &(*ptr).rx {
            let reply = match rx.try_recv() {
                Err(TryRecvError::Empty) => return 1,
                Err(_) => Reply::Loaded(Err("Nie udało się dokończyć operacji.")),
                Ok(r) => r,
            };
            (*ptr).rx = None;
            KillTimer(h, 1);
            match reply {
                Reply::Loaded(Ok(doc)) => {
                    for (i, s) in doc.values.iter().enumerate() {
                        SetDlgItemTextW(h, 10 + i as i32, w(s).as_ptr());
                    }
                    (*ptr).doc = Some(doc);
                    SetDlgItemTextW(h, 20, w("").as_ptr());
                    busy(h, false);
                }
                Reply::Saved(Ok(values)) => {
                    (*ptr).saved = Some(values);
                    EndDialog(h, 1);
                }
                Reply::Loaded(Err(e)) | Reply::Saved(Err(e)) => {
                    MessageBoxW(
                        h,
                        w(e).as_ptr(),
                        w("Edycja tagów").as_ptr(),
                        MB_OK | MB_ICONWARNING,
                    );
                    EndDialog(h, 2);
                }
            }
        }
        return 1;
    }
    if (*ptr).rx.is_some() {
        return 1;
    }
    if m == WM_CLOSE || wp as u16 == 2 {
        EndDialog(h, 2);
        return 1;
    }
    if wp >> 16 != 0 || !matches!(wp as u16, 1 | 3) {
        return 0;
    }
    let clear = wp as u16 == 3;
    if clear
        && MessageBoxW(
            h,
            w("Usunąć wszystkie tagi, w tym okładkę i pozostałe opisy?").as_ptr(),
            w("Usuń wszystkie tagi").as_ptr(),
            MB_YESNO | MB_DEFBUTTON2 | MB_ICONWARNING,
        ) != IDYES
    {
        return 1;
    }
    let Some(doc) = (*ptr).doc.take() else {
        return 1;
    };
    let values = std::array::from_fn(|i| text(h, i as i32 + 10));
    if !clear && values == doc.values {
        EndDialog(h, 2);
        return 1;
    }
    if SetTimer(h, 1, 35, None) == 0 {
        (*ptr).doc = Some(doc);
        MessageBoxW(
            h,
            w(WRITE).as_ptr(),
            w("Edycja tagów").as_ptr(),
            MB_OK | MB_ICONWARNING,
        );
        return 1;
    }
    busy(h, true);
    SetDlgItemTextW(h, 20, w("Sprawdzanie dźwięku i zapis…").as_ptr());
    let (tx, rx) = channel();
    (*ptr).rx = Some(rx);
    let _ = std::thread::Builder::new().spawn(move || {
        let _ = tx.send(Reply::Saved(save(&doc, values, clear)));
    });
    1
}
/// # Safety
/// Owner must be a live window on this GUI thread.
pub unsafe fn edit(owner: HWND, path: PathBuf) -> Option<Fields> {
    let before = GetFocus();
    let (tx, rx) = channel();
    let _ = std::thread::Builder::new().spawn(move || {
        let _ = tx.send(Reply::Loaded(Document::open(path)));
    });
    let mut session = Session {
        doc: None,
        rx: Some(rx),
        saved: None,
    };
    let tpl = template();
    let result = DialogBoxIndirectParamW(
        GetModuleHandleW(null()),
        tpl.as_ptr().cast(),
        owner,
        Some(proc),
        &mut session as *mut Session as isize,
    );
    if result < 0 {
        MessageBoxW(
            owner,
            w("Nie można otworzyć edytora.").as_ptr(),
            w("Edycja tagów").as_ptr(),
            MB_ICONWARNING,
        );
    }
    if before != null_mut() && IsWindow(before) != 0 {
        SetFocus(before);
    }
    session.saved
}

#[cfg(test)]
mod tests {
    use super::*;
    fn sample(ext: &str) -> PathBuf {
        let dir = std::env::temp_dir().join(format!(
            "amc-tags-{}-{}-{}",
            std::process::id(),
            ext,
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        fs::create_dir(&dir).unwrap();
        let p = dir.join(format!("Próba ą.{ext}"));
        let mut cmd = Command::new(ff());
        cmd.creation_flags(0x08000000).args([
            "-nostdin",
            "-v",
            "error",
            "-f",
            "lavfi",
            "-i",
            "sine=frequency=777:duration=1",
            "-metadata",
            "title=Próba",
            "-metadata",
            "artist=Muzyk",
            "-metadata",
            "album=Płyta",
            "-metadata",
            "genre=Jazz",
        ]);
        if ext == "mp3" {
            cmd.args(["-write_id3v1", "1"]);
        }
        assert!(cmd.arg(&p).status().unwrap().success());
        p
    }
    #[test]
    fn roundtrip() {
        for ext in ["mp3", "flac"] {
            let p = sample(ext);
            let audio = digest(&p).unwrap();
            let doc = Document::open(p.clone()).unwrap();
            assert_eq!(doc.values, ["Próba", "Muzyk", "Płyta"]);
            let vals = ["Żółta łódź".to_string(), "".into(), "ABC".into()];
            assert_eq!(save(&doc, vals.clone(), false), Ok(vals.clone()));
            let f = parse(&p).unwrap();
            assert_eq!(fields(&f), vals);
            assert_eq!(f.primary_tag().unwrap().genre().unwrap(), "Jazz");
            assert_eq!(digest(&p).unwrap(), audio);
            assert_eq!(fs::read_dir(p.parent().unwrap()).unwrap().count(), 1);
            assert!(save(&doc, vals, true).is_err());
            let doc = Document::open(p.clone()).unwrap();
            assert_eq!(save(&doc, Fields::default(), true), Ok(Fields::default()));
            assert_eq!(fields(&parse(&p).unwrap()), Fields::default());
            assert_eq!(fs::read_dir(p.parent().unwrap()).unwrap().count(), 1);
            assert_eq!(digest(&p).unwrap(), audio);
        }
    }
    #[test]
    fn timer_runs_only_while_waiting_for_a_result() {
        let (tx, rx) = channel();
        let mut session = Session {
            doc: None,
            rx: Some(rx),
            saved: None,
        };
        let state: *mut Session = &mut session;
        let tpl = template();
        unsafe {
            let h = CreateDialogIndirectParamW(
                GetModuleHandleW(null()),
                tpl.as_ptr().cast(),
                null_mut(),
                Some(proc),
                state as isize,
            );
            assert!(!h.is_null());
            assert_ne!(KillTimer(h, 1), 0);
            assert_ne!(SetTimer(h, 1, 35, None), 0);
            let _ = tx.send(Reply::Loaded(Ok(Document {
                path: PathBuf::from("missing.mp3"),
                stamp: (0, 0),
                values: ["Próba".into(), String::new(), String::new()],
            })));
            SendMessageW(h, WM_TIMER, 1, 0);
            assert_eq!(text(h, 10), "Próba");
            assert_eq!(KillTimer(h, 1), 0);
            SetDlgItemTextW(h, 10, w("Zmiana").as_ptr());
            SendMessageW(h, WM_COMMAND, 1, 0);
            assert!((*state).rx.is_some());
            assert_ne!(KillTimer(h, 1), 0);
            DestroyWindow(h);
        }
    }
    #[test]
    fn guard() {
        assert!(!supported(Path::new("https://example.org/a.mp3")));
        assert!(!supported(Path::new(r"\\server\share\a.mp3")));
        assert!(!supported(Path::new(r"D:\a.wav")));
    }
}
