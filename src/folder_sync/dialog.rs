use super::*;
use crate::{NvdaController, wide};
use std::sync::mpsc;
use windows_sys::Win32::{
    Foundation::*,
    System::LibraryLoader::GetModuleHandleW,
    UI::{Input::KeyboardAndMouse::*, WindowsAndMessaging::*},
};
const MODE: i32 = 10;
const REMOVE: i32 = 11;
const PAIR: i32 = 12;
const STATUS: i32 = 13;
const ITEMS: i32 = 14;
const DETAILS: i32 = 15;
const RUN: i32 = 16;
const FIRST: i32 = 17;
const SECOND: i32 = 18;
const OMIT: i32 = 19;
const PREV: i32 = 20;
const NEXT: i32 = 21;
const BACKUPS: i32 = 22;
const PAGE: usize = 160;
const POLICY: &str = "Porównanie obejmuje oba foldery, także pliki ukryte i puste podfoldery. Zaznaczenie nie ogranicza zakresu. Porównanie sprawdza treść. Zapis wymaga potwierdzenia.";
const HINT: &str = "Kierunek odnosi się do stałych paneli. Domyślnie brakujące pliki są uzupełniane. Włącz usuwanie tylko świadomie. Lustro usuwa nadmiar w celu, a tryb dwustronny przenosi znane usunięcia. Poprzednie wersje trafiają do lokalnego folderu odzyskiwania.\r\n\r\nNa liście planu strzałkami wybierz konflikt. Przejdź do szczegółów i przycisku wyboru wersji. Nierozstrzygnięte pozycje zostaną pominięte. Przy innych operacjach wybierz Pomiń pozycję lub Pomiń cały folder. Uwzględnij ponownie przywraca propozycję do planu. Pominięcie pliku chroni też jego folder przed usunięciem.\r\n\r\nWykonanie obejmuje wszystkie strony planu. Amiga sprawdzi wynik przed zapisem historii pary. Przycisk Otwórz kopie w panelu zamyka okno i przechodzi do kopii odzyskiwania, gdy są dostępne. Escape zatrzymuje dalsze działania. Ponowne porównanie odrzuca decyzje i czyta foldery od nowa.";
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
    t.extend([0, 0, 0, 416, 330, 0, 0]);
    t.extend(wide(NAME));
    t.push(9);
    t.extend(wide("Segoe UI"));
    let mut count = 0;
    let mut add =
        |id: i32, class: u16, title: &str, x: u16, y: u16, width: u16, height: u16, style: u32| {
            count += 1;
            if t.len() % 2 != 0 {
                t.push(0)
            }
            d(&mut t, WS_CHILD | WS_VISIBLE | style);
            d(&mut t, 0);
            t.extend([x, y, width, height, id as u16, 0xffff, class]);
            t.extend(wide(title));
            t.push(0);
        };
    let list =
        WS_TABSTOP | WS_BORDER | WS_VSCROLL | LBS_NOTIFY as u32 | LBS_NOINTEGRALHEIGHT as u32;
    let read = WS_TABSTOP
        | WS_BORDER
        | WS_VSCROLL
        | ES_MULTILINE as u32
        | ES_READONLY as u32
        | ES_AUTOVSCROLL as u32;
    add(40, 0x82, "&Kierunek", 7, 5, 135, 11, 0);
    add(MODE, 0x83, "", 7, 17, 139, 38, list);
    add(41, 0x82, "&Foldery obu paneli", 152, 5, 255, 11, 0);
    add(PAIR, 0x81, "", 152, 17, 256, 38, read);
    add(
        REMOVE,
        0x80,
        "",
        7,
        58,
        307,
        18,
        WS_TABSTOP | BS_AUTOCHECKBOX as u32,
    );
    add(
        1,
        0x80,
        "&Porównaj",
        319,
        58,
        89,
        18,
        WS_TABSTOP | BS_DEFPUSHBUTTON as u32,
    );
    add(42, 0x82, "Pod&sumowanie i postęp", 7, 80, 401, 11, 0);
    add(STATUS, 0x81, "", 7, 92, 401, 42, read);
    add(43, 0x82, "Plan i wy&niki", 7, 138, 209, 12, 0);
    add(ITEMS, 0x83, "", 7, 151, 401, 57, list | WS_HSCROLL);
    add(
        PREV,
        0x80,
        "Poprzednia strona",
        221,
        135,
        92,
        15,
        WS_TABSTOP,
    );
    add(NEXT, 0x80, "Następna strona", 317, 135, 91, 15, WS_TABSTOP);
    add(44, 0x82, "S&zczegóły pozycji", 7, 212, 400, 11, 0);
    add(DETAILS, 0x81, "", 7, 225, 401, 47, read);
    add(
        FIRST,
        0x80,
        "&Wybierz lewą wersję",
        7,
        277,
        142,
        18,
        WS_TABSTOP,
    );
    add(
        SECOND,
        0x80,
        "Wybierz p&rawą wersję",
        153,
        277,
        150,
        18,
        WS_TABSTOP,
    );
    add(OMIT, 0x80, "Po&miń konflikt", 307, 277, 101, 18, WS_TABSTOP);
    add(RUN, 0x80, "Wykonaj plan…", 7, 303, 108, 19, WS_TABSTOP);
    add(
        BACKUPS,
        0x80,
        "&Otwórz kopie w panelu",
        119,
        303,
        120,
        19,
        WS_TABSTOP,
    );
    add(9, 0x80, "Pomoc", 243, 303, 70, 19, WS_TABSTOP);
    add(2, 0x80, "Zamknij", 317, 303, 91, 19, WS_TABSTOP);
    t[4] = count;
    if t.len() % 2 != 0 {
        t.push(0)
    }
    t.chunks_exact(2)
        .map(|p| p[0] as u32 | ((p[1] as u32) << 16))
        .collect()
}
enum ResultPage {
    Plan(Plan),
    Report(disk::Report),
}
pub(super) struct Outcome {
    pub changed: bool,
    pub open: Option<PathBuf>,
}
struct Session {
    backup: Option<PathBuf>,
    pair: Pair,
    nvda: NvdaController,
    work: Work,
    rx: Option<mpsc::Receiver<io::Result<ResultPage>>>,
    page: Option<ResultPage>,
    offset: usize,
    touched: bool,
    last: String,
}
unsafe fn put(h: HWND, id: i32, text: &str) {
    SetDlgItemTextW(h, id, wide(text).as_ptr());
}
unsafe fn enable(h: HWND, id: i32, on: bool) {
    EnableWindow(GetDlgItem(h, id), on as i32);
}
unsafe fn focus(h: HWND, id: i32) {
    SendMessageW(h, WM_NEXTDLGCTL, GetDlgItem(h, id) as usize, 1);
}
unsafe fn send(h: HWND, id: i32, m: u32, v: usize) -> isize {
    SendDlgItemMessageW(h, id, m, v, 0)
}
unsafe fn options(h: HWND) -> Options {
    let n = send(h, MODE, LB_GETCURSEL, 0);
    Options {
        source: if n == 1 || n == 2 {
            Some((n - 1) as usize)
        } else {
            None
        },
        remove: send(h, REMOVE, crate::BM_GETCHECK, 0) == 1,
    }
}
unsafe fn add_text(h: HWND, id: i32, line: &str) {
    SendDlgItemMessageW(h, id, LB_ADDSTRING, 0, wide(line).as_ptr() as isize);
}
impl Session {
    fn count(&self) -> usize {
        match &self.page {
            Some(ResultPage::Plan(p)) => p.rows.len(),
            Some(ResultPage::Report(r)) => r.lines.len(),
            None => 0,
        }
    }
    unsafe fn selected(&self, h: HWND) -> Option<usize> {
        let index = usize::try_from(send(h, ITEMS, LB_GETCURSEL, 0)).ok()? + self.offset;
        (index < self.count()).then_some(index)
    }
    unsafe fn details(&self, h: HWND) {
        let idx = self.selected(h);
        let mut buttons = [
            "Wybierz lewą wersję".to_string(),
            "Wybierz prawą wersję".to_string(),
        ];
        let mut len = 0;
        let mut omit = None;
        let details = match (&self.page, idx) {
            (Some(ResultPage::Plan(p)), Some(i)) => {
                let r = &p.rows[i];
                omit = p.omission(r);
                if !p.parent_excluded(r) {
                    len = r.choices.len();
                    for (j, a) in r.choices.iter().enumerate() {
                        buttons[j] = p.verb(r, *a);
                    }
                }
                p.details(r)
            }
            (Some(ResultPage::Report(r)), Some(i)) => r.lines[i].clone(),
            _ => String::new(),
        };
        put(h, DETAILS, &details);
        for (j, id) in [FIRST, SECOND].into_iter().enumerate() {
            put(h, id, &buttons[j]);
            enable(h, id, len > j);
        }
        put(h, OMIT, omit.unwrap_or("Pomiń pozycję"));
        enable(h, OMIT, omit.is_some());
        enable(h, DETAILS, idx.is_some());
    }
    unsafe fn render(&self, h: HWND, index: usize) {
        let count = self.count();
        let end = (self.offset + PAGE).min(count);
        let mut valid = true;
        send(h, ITEMS, WM_SETREDRAW, 0);
        send(h, ITEMS, LB_RESETCONTENT, 0);
        for n in self.offset..end {
            let text = match &self.page {
                Some(ResultPage::Plan(p)) => p.line(&p.rows[n]),
                Some(ResultPage::Report(r)) => r.lines[n].clone(),
                None => break,
            };
            if SendDlgItemMessageW(h, ITEMS, LB_ADDSTRING, 0, wide(&text).as_ptr() as isize) < 0 {
                valid = false;
                break;
            }
        }
        send(h, ITEMS, LB_SETHORIZONTALEXTENT, 2800);
        send(h, ITEMS, LB_SETCURSEL, index.saturating_sub(self.offset));
        send(h, ITEMS, WM_SETREDRAW, 1);
        windows_sys::Win32::Graphics::Gdi::InvalidateRect(
            GetDlgItem(h, ITEMS),
            std::ptr::null(),
            1,
        );
        enable(h, ITEMS, count > 0);
        enable(h, PREV, self.offset != 0);
        enable(h, NEXT, end < count);
        let page = if count > PAGE {
            format!(
                ", strona {} z {}",
                self.offset / PAGE + 1,
                count.div_ceil(PAGE)
            )
        } else {
            String::new()
        };
        put(h, 43, &format!("Plan i wy&niki{page}"));
        let mut run = false;
        let status = match &self.page {
            Some(ResultPage::Plan(p)) => {
                run = valid && p.actionable();
                if !valid {
                    "Nie można wyświetlić planu. Porównaj ponownie.".into()
                } else {
                    p.summary()
                }
            }
            Some(ResultPage::Report(r)) => r
                .lines
                .iter()
                .take(1 + usize::from(r.recovery.is_some()))
                .cloned()
                .collect::<Vec<_>>()
                .join("\r\n"),
            None => POLICY.into(),
        };
        put(h, STATUS, &status);
        enable(h, RUN, run);
        enable(h, BACKUPS, self.backup.is_some());
        put(
            h,
            RUN,
            if matches!(&self.page,Some(ResultPage::Plan(p)) if p.totals().count()==0) {
                "Zapisz zgodny stan…"
            } else {
                "Wykonaj plan…"
            },
        );
        self.details(h);
    }

    unsafe fn reset(&mut self, h: HWND) {
        self.page = None;
        self.offset = 0;
        put(
            h,
            REMOVE,
            if options(h).source.is_some() {
                "L&ustro – usuń także nadmiarowe pozycje w celu"
            } else {
                "Przenoś &usunięcia od ostatniej synchronizacji"
            },
        );
        self.render(h, 0);
    }
    unsafe fn start(&mut self, h: HWND, execute: bool) {
        let o = options(h);
        if execute {
            let Some(ResultPage::Plan(p)) = &self.page else {
                return;
            };
            if !p.actionable() || o != p.options || IsWindowEnabled(GetDlgItem(h, RUN)) == 0 {
                return;
            }
            let mut question = format!(
                "{}\r\n\r\nLewy – {}\r\nPrawy – {}\r\n\r\n{}",
                p.summary(),
                self.pair.roots[0].display(),
                self.pair.roots[1].display(),
                "Plan obejmuje wszystkie strony. Zastępowane i usuwane dane trafią do lokalnego folderu odzyskiwania. Aplikacja chmury może przekazać zmiany na inne urządzenia. Po przerwaniu wykonane operacje pozostaną."
            );
            if p.totals().deleted != 0 {
                if p.empty_source() {
                    question.push_str("\r\n\r\nUwaga! Źródło jest puste. Lustro może usunąć całą zawartość folderu docelowego.")
                } else {
                    question.push_str("\r\n\r\nUwaga! Plan zawiera usuwanie.")
                }
            }
            question.push_str("\r\n\r\nWykonać plan i zapisać zgodny stan?");
            if MessageBoxW(
                h,
                wide(&question).as_ptr(),
                wide("Potwierdź synchronizację").as_ptr(),
                MB_YESNOCANCEL | MB_DEFBUTTON2 | MB_ICONWARNING,
            ) != IDYES
            {
                focus(h, if self.count() > 0 { ITEMS } else { RUN });
                return;
            }
            self.touched = true;
        }
        let page = self.page.take();
        self.offset = 0;
        self.render(h, 0);
        self.work = Work::default();
        let w = self.work.clone();
        let pair = self.pair.clone();
        self.last = if execute {
            "Ponowna kontrola przed zapisem. Escape zatrzymuje."
        } else {
            "Porównywanie. Escape zatrzymuje."
        }
        .to_string();
        put(h, STATUS, &self.last);
        let (tx, rx) = mpsc::channel();
        if SetTimer(h, 51, 150, None) == 0
            || std::thread::Builder::new()
                .name("folder-sync".into())
                .spawn(move || {
                    use windows_sys::Win32::System::Threading::{
                        GetCurrentThread, SetThreadPriority, THREAD_PRIORITY_BELOW_NORMAL,
                    };
                    SetThreadPriority(GetCurrentThread(), THREAD_PRIORITY_BELOW_NORMAL);
                    let result = if execute {
                        let Some(ResultPage::Plan(p)) = page else {
                            return;
                        };
                        Ok(ResultPage::Report(disk::execute(&p, &w)))
                    } else {
                        crate::transfer_wait::interruptible(&w.cancel, || Plan::scan(pair, o, &w))
                            .map(ResultPage::Plan)
                    };
                    let _ = tx.send(result);
                })
                .is_err()
        {
            KillTimer(h, 51);
            put(h, STATUS, "Nie można rozpocząć pracy. Porównaj ponownie.");
            focus(h, STATUS);
            return;
        }
        self.rx = Some(rx);
        put(h, 2, "Zatrzymaj");
        focus(h, 2);
        for id in [MODE, REMOVE, 1, 9, BACKUPS] {
            enable(h, id, false)
        }
        self.nvda.speak_non_interrupting(&self.last);
    }
    unsafe fn finish(&mut self, h: HWND) {
        let Some(rx) = &self.rx else { return };
        let out = match rx.try_recv() {
            Err(mpsc::TryRecvError::Empty) => {
                if !self.work.cancel.load(Ordering::Acquire)
                    && let Ok(msg) = self.work.status.try_lock()
                    && !msg.is_empty()
                    && *msg != self.last
                {
                    self.last = msg.clone();
                    put(h, STATUS, &msg);
                }
                return;
            }
            Err(_) => Err(error(
                "Nie udało się dokończyć pracy. Sprawdź foldery i porównaj ponownie.",
            )),
            Ok(x) => x,
        };
        KillTimer(h, 51);
        self.rx = None;
        for id in [MODE, REMOVE, 1, 9] {
            enable(h, id, true)
        }
        enable(h, BACKUPS, self.backup.is_some());
        put(h, 1, "&Porównaj ponownie");
        put(h, 2, "Zamknij");
        let summary = match out {
            Ok(page) => {
                let text = match &page {
                    ResultPage::Plan(p) => p.summary(),
                    ResultPage::Report(r) => r.lines[0].clone(),
                };
                if let ResultPage::Report(r) = &page
                    && let Some(path) = &r.recovery
                {
                    self.backup = Some(path.clone());
                }
                self.page = Some(page);
                self.render(h, 0);
                text
            }
            Err(e) => {
                let text = if self.work.cancel.load(Ordering::Acquire) {
                    "Anulowano porównanie. Możesz porównać ponownie.".into()
                } else {
                    format!("Nie utworzono planu. {e}")
                };
                put(h, STATUS, &text);
                text
            }
        };
        focus(h, if self.count() > 0 { ITEMS } else { STATUS });
        self.nvda.speak_non_interrupting(&summary);
        self.nvda.braille_message(&summary);
    }
    unsafe fn decide(&mut self, h: HWND, id: i32) {
        let Some(idx) = self.selected(h) else { return };
        let Some(ResultPage::Plan(p)) = &mut self.page else {
            return;
        };
        p.choose(
            idx,
            if id == OMIT {
                None
            } else {
                Some((id - FIRST) as usize)
            },
        );
        self.render(h, idx);
        focus(h, ITEMS);
    }
}
unsafe extern "system" fn proc(h: HWND, msg: u32, wp: usize, lp: isize) -> isize {
    if msg == WM_INITDIALOG {
        SetWindowLongPtrW(h, GWLP_USERDATA, lp);
        let session = &mut *(lp as *mut Session);
        for mode in MODES {
            add_text(h, MODE, mode);
        }
        send(h, MODE, LB_SETCURSEL, 0);
        put(
            h,
            PAIR,
            &format!(
                "Lewy – {}\r\nPrawy – {}",
                session.pair.roots[0].display(),
                session.pair.roots[1].display()
            ),
        );
        session.reset(h);
        SetFocus(GetDlgItem(h, MODE));
        return 0;
    }
    if !matches!(msg, WM_CLOSE | WM_COMMAND | WM_TIMER | WM_HELP) {
        return 0;
    }
    let id = (wp & 0xffff) as i32;
    let code = (wp >> 16) as u32;
    if msg == WM_COMMAND && !(code == 0 || code == LBN_SELCHANGE && matches!(id, MODE | ITEMS)) {
        return 0;
    }
    let ptr = GetWindowLongPtrW(h, GWLP_USERDATA) as *mut Session;
    if ptr.is_null() {
        return 0;
    }
    let s = &mut *ptr;
    if msg == WM_TIMER {
        if wp == 51 {
            s.finish(h);
            return 1;
        }
        return 0;
    }
    if msg == WM_CLOSE || msg == WM_COMMAND && id == 2 {
        if s.rx.is_some() {
            s.work.cancel.store(true, Ordering::Release);
            put(h, STATUS, "Zatrzymywanie. Poczekaj na wynik.");
            s.nvda
                .speak_non_interrupting("Zatrzymywanie. Poczekaj na wynik.");
        } else {
            EndDialog(h, 2);
        }
        return 1;
    }
    if s.rx.is_some() {
        return 1;
    }
    if msg == WM_HELP || id == 9 {
        MessageBoxW(h, wide(HINT).as_ptr(), wide(NAME).as_ptr(), MB_OK);
        return 1;
    }
    match id {
        MODE => {
            send(h, REMOVE, crate::BM_SETCHECK, 0);
            s.reset(h);
        }
        REMOVE => s.reset(h),
        1 if GetFocus() == GetDlgItem(h, ITEMS) => focus(h, DETAILS),
        1 => s.start(h, false),
        RUN => s.start(h, true),
        BACKUPS if s.backup.is_some() => {
            if s.backup
                .as_ref()
                .is_some_and(|p| disk::recovery_accessible(p))
            {
                EndDialog(h, 3);
            } else {
                s.backup = None;
                focus(h, 1);
                enable(h, BACKUPS, false);
                MessageBoxW(
                    h,
                    wide("Nie można otworzyć folderu kopii.").as_ptr(),
                    wide(NAME).as_ptr(),
                    MB_OK | MB_ICONWARNING,
                );
            }
        }
        FIRST | SECOND | OMIT => s.decide(h, id),
        ITEMS => s.details(h),
        PREV | NEXT => {
            let offset = if id == PREV {
                s.offset.saturating_sub(PAGE)
            } else {
                s.offset + PAGE
            };
            if offset < s.count() {
                s.offset = offset;
                s.render(h, offset);
                focus(h, ITEMS);
            }
        }
        _ => return 0,
    }
    1
}
pub(super) unsafe fn show(owner: HWND, pair: Pair, nvda: &NvdaController) -> io::Result<Outcome> {
    let before = GetFocus();
    let base = pair.store.join("Odzyskiwanie");
    let backup = disk::recovery_accessible(&base).then_some(base);
    let mut session = Session {
        backup,
        pair,
        nvda: nvda.clone(),
        rx: None,
        work: Work::default(),
        offset: 0,
        touched: false,
        page: None,
        last: String::new(),
    };
    let tpl = template();
    let rc = DialogBoxIndirectParamW(
        GetModuleHandleW(std::ptr::null()),
        tpl.as_ptr().cast(),
        owner,
        Some(proc),
        &mut session as *mut Session as isize,
    );
    if !before.is_null() && IsWindow(before) != 0 {
        SetFocus(before);
    }
    if rc < 0 {
        Err(error("Nie można otworzyć okna synchronizacji."))
    } else {
        Ok(Outcome {
            changed: session.touched,
            open: if rc == 3 { session.backup } else { None },
        })
    }
}
