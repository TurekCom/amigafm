use super::*;
use crate::path_wide;
use std::fs::{File, OpenOptions};
use std::io::{Read, Seek, Write};
use std::os::windows::{
    ffi::OsStrExt,
    fs::{MetadataExt, OpenOptionsExt},
    io::AsRawHandle,
};
use tempfile::{Builder, TempPath};
use windows_sys::Win32::Foundation::GENERIC_READ;
use windows_sys::Win32::Storage::FileSystem::*;

const OFFLINE: u32 =
    FILE_ATTRIBUTE_OFFLINE | FILE_ATTRIBUTE_RECALL_ON_OPEN | FILE_ATTRIBUTE_RECALL_ON_DATA_ACCESS;
const FLAGS: u32 =
    FILE_FLAG_OPEN_REPARSE_POINT | FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OPEN_NO_RECALL;
const OFFLINE_MSG: &str = "Element tylko w chmurze lub niedostępny lokalnie. Udostępnij go na tym urządzeniu.";
const LINK_MSG: &str = "Pominięto łącze lub punkt montowania.";
const LOCKED: &str = "Plik zajęty lub brak uprawnień. Zamknij plik.";

pub(super) fn local_path(p: &Path) -> bool {
    p.is_absolute()
        && matches!(p.components().next(),Some(std::path::Component::Prefix(x)) if matches!(x.kind(),std::path::Prefix::Disk(_)))
        && p.components()
            .all(|c| !matches!(c, std::path::Component::ParentDir))
}
fn location(p: &Path) -> io::Result<()> {
    if !local_path(p) || p.to_str().is_none() {
        return Err(error("Wybierz folder na dysku lokalnym."));
    }
    let drive = p.ancestors().last().ok_or_else(|| error(CHANGED))?;
    if !matches!(
        unsafe { GetDriveTypeW(path_wide(drive).as_ptr()) },
        2 | 3 | 6
    ) {
        return Err(error("Obsługiwane są lokalne dyski zapisywalne."));
    }
    Ok(())
}
fn attrs(flags: u32) -> io::Result<()> {
    if flags & OFFLINE != 0 {
        return Err(error(OFFLINE_MSG));
    }
    if flags & FILE_ATTRIBUTE_ENCRYPTED != 0 {
        return Err(error("Pominięto zaszyfrowany element."));
    }
    Ok(())
}
fn info(file: &File) -> io::Result<BY_HANDLE_FILE_INFORMATION> {
    let mut i = unsafe { std::mem::zeroed() };
    if unsafe { GetFileInformationByHandle(file.as_raw_handle(), &mut i) } == 0 {
        return Err(io::Error::last_os_error());
    }
    attrs(i.dwFileAttributes)?;
    Ok(i)
}
fn identity(i: &BY_HANDLE_FILE_INFORMATION) -> io::Result<Identity> {
    let id = ((i.nFileIndexHigh as u64) << 32) | i.nFileIndexLow as u64;
    if id == 0 {
        return Err(error("Nie można rozpoznać tożsamości pozycji."));
    }
    let time = i.ftCreationTime;
    Ok((
        i.dwVolumeSerialNumber,
        id,
        ((time.dwHighDateTime as u64) << 32) | time.dwLowDateTime as u64,
    ))
}
fn metadata(p: &Path, pin: bool) -> io::Result<File> {
    let m = fs::symlink_metadata(p)?;
    attrs(m.file_attributes())?;
    let share = FILE_SHARE_READ | FILE_SHARE_WRITE | if pin { 0 } else { FILE_SHARE_DELETE };
    let f = OpenOptions::new()
        .access_mode(FILE_READ_ATTRIBUTES)
        .share_mode(share)
        .custom_flags(FLAGS)
        .open(p)?;
    let i = info(&f)?;
    if i.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT != 0
        && !transfer_io::cloud_move::cloud_handle(&f)?
    {
        return Err(error(LINK_MSG));
    }
    Ok(f)
}
// When creating recovery paths, verify and hold each component before
// creating the next one. Never follow a redirected recovery subdirectory.
fn pin_path(p: &Path) -> io::Result<Vec<File>> {
    pin_chain(p, false)
}
fn pin_chain(p: &Path, create: bool) -> io::Result<Vec<File>> {
    let mut chain = Vec::new();
    for dir in p.ancestors().collect::<Vec<_>>().into_iter().rev() {
        if create && !transfer_io::path_exists(dir)? {
            fs::create_dir(dir)?;
        }
        let f = metadata(dir, true)?;
        if create && f.metadata()?.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0 {
            return Err(error(
                "Miejsce przechowywania kopii jest przekierowane. Nie można tam bezpiecznie zapisać danych.",
            ));
        }
        if !f.metadata()?.is_dir() {
            return Err(error(CHANGED));
        }
        chain.push(f);
    }
    Ok(chain)
}
pub(super) fn recovery_accessible(p: &Path) -> bool {
    location(p).is_ok()
        && pin_path(p).is_ok_and(|chain| {
            chain.iter().all(|f| {
                f.metadata()
                    .is_ok_and(|m| m.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT == 0)
            })
        })
}
fn nearest(p: &Path) -> io::Result<&Path> {
    for dir in p.ancestors() {
        if transfer_io::path_exists(dir)? {
            return Ok(dir);
        }
    }
    Err(error(CHANGED))
}
fn space(p: &Path) -> io::Result<(u32, u64)> {
    let mut free = 0;
    if unsafe {
        GetDiskFreeSpaceExW(
            path_wide(p).as_ptr(),
            &mut free,
            std::ptr::null_mut(),
            std::ptr::null_mut(),
        )
    } == 0
    {
        return Err(error("Nie można sprawdzić wolnego miejsca."));
    }
    Ok((info(&metadata(p, false)?)?.dwVolumeSerialNumber, free))
}
fn readable(e: &io::Error) -> String {
    match e.raw_os_error() {
        Some(5 | 32 | 33) => LOCKED.into(),
        Some(112 | 39) => "Za mało wolnego miejsca.".into(),
        Some(2 | 3) => CHANGED.into(),
        _ => e.to_string(),
    }
}
fn digest(h: &mut Sha256, f: &mut File, work: &Work) -> io::Result<u64> {
    let n = f.metadata()?.len();
    h.update(n.to_le_bytes());
    let mut buf = vec![0u8; 256 * 1024];
    let mut read = 0;
    loop {
        work.check()?;
        let got = f.read(&mut buf)?;
        if got == 0 {
            break;
        }
        h.update(&buf[..got]);
        read += got as u64;
    }
    if read != n {
        return Err(error(CHANGED));
    }
    Ok(n)
}
// Keep the exact file and all its data streams open against writers while
// copying or archiving it. Only a locked, revalidated target gets DELETE access.
struct OpenNode {
    node: Node,
    file: File,
    streams: Vec<(ntfs_streams::NamedStream, File)>,
}
fn inspect(p: &Path, change: bool, work: &Work) -> io::Result<OpenNode> {
    work.check()?;
    let meta = metadata(p, false)?;
    let before = info(&meta)?;
    let id = identity(&before)?;
    let dir = before.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY != 0;
    if change && !dir && before.dwFileAttributes & FILE_ATTRIBUTE_READONLY != 0 {
        return Err(error("Plik tylko do odczytu."));
    }
    let file = if dir && !change {
        meta
    } else {
        let mode = (if dir {
            FILE_READ_ATTRIBUTES
        } else {
            GENERIC_READ
        }) | if change { DELETE } else { 0 };
        OpenOptions::new()
            .access_mode(mode)
            .share_mode(FILE_SHARE_READ)
            .custom_flags(if dir {
                FLAGS
            } else {
                FILE_FLAG_OPEN_NO_RECALL | FILE_FLAG_SEQUENTIAL_SCAN
            })
            .open(p)?
    };
    let i = info(&file)?;
    if identity(&i)? != id {
        return Err(error(CHANGED));
    }
    let list = ntfs_streams::inventory(&file)?;
    let mut streams = Vec::new();
    let mut file = file;
    let (key, size) = if dir {
        if !list.is_empty() {
            return Err(error(
                "Folder ma dodatkowe strumienie danych. Sprawdź go osobno.",
            ));
        }
        (DIR.to_owned(), 0)
    } else {
        let mut h = Sha256::new();
        let mut bytes = digest(&mut h, &mut file, work)?;
        for stream in &list {
            let path = stream.path(p);
            let name = path
                .as_os_str()
                .encode_wide()
                .skip(p.as_os_str().encode_wide().count())
                .collect::<Vec<_>>();
            h.update((name.len() as u64).to_le_bytes());
            for ch in name {
                h.update(ch.to_le_bytes())
            }
            let mut reader = OpenOptions::new()
                .read(true)
                .share_mode(FILE_SHARE_READ | FILE_SHARE_DELETE)
                .custom_flags(FILE_FLAG_OPEN_NO_RECALL)
                .open(&path)?;
            bytes = bytes.saturating_add(digest(&mut h, &mut reader, work)?);
            streams.push((stream.clone(), reader));
        }
        if list != ntfs_streams::inventory(&file)? {
            return Err(error(CHANGED));
        }
        (format!("{:x}", h.finalize()), bytes)
    };
    let modified = file.metadata()?.last_write_time();
    let read_only = !dir && before.dwFileAttributes & FILE_ATTRIBUTE_READONLY != 0;
    Ok(OpenNode {
        node: Node {
            id,
            key,
            size,
            modified,
            read_only,
        },
        file,
        streams,
    })
}
fn walk(root: &Path, side: usize, work: &Work) -> io::Result<Tree> {
    let mut tree = Tree::default();
    let mut pending = vec![PathBuf::new()];
    let mut visited = BTreeSet::new();
    while let Some(p) = pending.pop() {
        work.check()?;
        let full = root.join(&p);
        work.note(format!(
            "Porównywanie. {} panel. Pozycji {}. {}",
            SIDES[side],
            tree.nodes.len(),
            p.display()
        ));
        let read = (|| -> io::Result<Node> {
            if p.to_str().is_none()
                || p.file_name().is_some_and(|s| {
                    s.to_string_lossy().ends_with([' ', '.'])
                        || s.to_string_lossy().starts_with(".amiga-sync-")
                })
            {
                return Err(error(
                    "Nietypowa nazwa lub pozostałość po przerwanym zapisie. Sprawdź osobno.",
                ));
            }
            // Children were enumerated earlier. Refuse a parent switched to a link
            // or another directory between enumeration and this read.
            let mut guards = Vec::new();
            for parent in p
                .ancestors()
                .skip(1)
                .filter(|a| !a.as_os_str().is_empty())
                .collect::<Vec<_>>()
                .into_iter()
                .rev()
            {
                let f = metadata(&root.join(parent), true)?;
                let expected = tree.nodes.get(parent).ok_or_else(|| error(CHANGED))?;
                if identity(&info(&f)?)? != expected.id {
                    return Err(error(CHANGED));
                }
                guards.push(f);
            }
            let n = inspect(&full, false, work)?.node;
            if n.dir() {
                if !visited.insert(n.id) {
                    return Err(error("Powtórzony folder. Możliwa pętla."));
                }
                let _lock = metadata(&full, true)?;
                if identity(&info(&_lock)?)? != n.id {
                    return Err(error(CHANGED));
                }
                let mut children = Vec::new();
                for child in fs::read_dir(&full)? {
                    work.check()?;
                    let child = child?;
                    let key = p.join(child.file_name());
                    // RECALL_ON_OPEN can be reported only in the directory listing.
                    match child.metadata().and_then(|m| attrs(m.file_attributes())) {
                        Err(e) => {
                            tree.blocked.insert(key, readable(&e));
                        }
                        Ok(()) => children.push(key),
                    }
                }
                pending.extend(children);
            }
            Ok(n)
        })();
        work.check()?;
        match read {
            Ok(n) => {
                tree.nodes.insert(p, n);
            }
            Err(e) if p.as_os_str().is_empty() => {
                return Err(error(format!("{} panel. {}", SIDES[side], readable(&e))));
            }
            Err(e) => {
                tree.blocked.insert(p, readable(&e));
            }
        }
    }
    Ok(tree)
}

fn pair_key(roots: &[PathBuf; 2], ids: [Identity; 2]) -> String {
    let mut keys = [
        (normalized(&roots[0]), ids[0]),
        (normalized(&roots[1]), ids[1]),
    ];
    keys.sort();
    let raw = serde_json::to_vec(&keys).expect("sprawdzone nazwy folderów");
    format!("{:x}.json", Sha256::digest(raw))
}
fn history(file: &Path) -> io::Result<History> {
    if !transfer_io::path_exists(file)? {
        return Ok(History::new());
    }
    let f = metadata(file, true)?;
    if f.metadata()?.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0
        || f.metadata()?.len() > 128 * 1024 * 1024
    {
        return Err(error("Nie można bezpiecznie odczytać historii pary."));
    }
    serde_json::from_reader(io::BufReader::new(File::open(file)?))
        .map_err(|_| error("Nie można odczytać historii pary. Synchronizacja wstrzymana."))
}
pub(super) fn snapshot(pair: &Pair, work: &Work) -> io::Result<Snapshot> {
    let _mode = transfer_io::cloud_move::visible_metadata();
    work.check()?;
    let [a, b] = &pair.roots;
    let store = &pair.store;
    for p in [a, b, store] {
        location(p)?;
    }
    if overlaps(a, b) || overlaps(a, store) || overlaps(b, store) {
        return Err(error(
            "Wybierz osobne foldery poza miejscem zapisu historii i kopii.",
        ));
    }
    let left = pin_path(a).map_err(|e| error(format!("Lewy panel. {}", readable(&e))))?;
    let right = pin_path(b).map_err(|e| error(format!("Prawy panel. {}", readable(&e))))?;
    let store_parent = nearest(store)?;
    let storage = pin_path(store_parent)?;
    if storage.iter().any(|f| {
        f.metadata().map_or(true, |m| {
            m.file_attributes() & FILE_ATTRIBUTE_REPARSE_POINT != 0
        })
    }) {
        return Err(error(
            "Miejsce przechowywania kopii jest przekierowane. Wymagany jest lokalny folder odzyskiwania.",
        ));
    }
    let ids = |chain: &[File]| {
        chain
            .iter()
            .map(|f| identity(&info(f)?))
            .collect::<io::Result<Vec<_>>>()
    };
    let l = ids(&left)?;
    let r = ids(&right)?;
    let s = ids(&storage)?;
    let roots = [*l.last().unwrap(), *r.last().unwrap()];
    if r.contains(&roots[0])
        || l.contains(&roots[1])
        || roots.iter().any(|id| s.contains(id))
        || (store_parent == store
            && (l.contains(s.last().unwrap()) || r.contains(s.last().unwrap())))
    {
        return Err(error(
            "Folder jest częścią drugiego drzewa lub miejsca odzyskiwania.",
        ));
    }
    let statefile = store.join(pair_key(&pair.roots, roots));
    let history = history(&statefile)?;
    let trees = [walk(a, 0, work)?, walk(b, 1, work)?];
    let free = [space(a)?, space(b)?, space(store_parent)?];
    Ok(Snapshot {
        trees,
        history,
        statefile,
        free,
    })
}

fn write_stream(src: &mut File, target: &Path, work: &Work) -> io::Result<File> {
    src.rewind()?;
    let mut out = OpenOptions::new()
        .create_new(true)
        .write(true)
        .open(target)?;
    let mut buf = vec![0; 256 * 1024];
    loop {
        work.check()?;
        let n = src.read(&mut buf)?;
        if n == 0 {
            break;
        }
        out.write_all(&buf[..n])?;
    }
    out.sync_all()?;
    Ok(out)
}
fn temp(parent: &Path) -> io::Result<TempPath> {
    let temp = Builder::new()
        .prefix(".amiga-sync-")
        .suffix(".tmp")
        .tempfile_in(parent)?
        .into_temp_path();
    Ok(temp)
}
fn stage(source: &mut OpenNode, parent: &Path, work: &Work) -> io::Result<TempPath> {
    let (mut output, part) = Builder::new()
        .prefix(".amiga-sync-")
        .suffix(".tmp")
        .tempfile_in(parent)?
        .into_parts();
    source.file.rewind()?;
    let mut buffer = vec![0; 256 * 1024];
    loop {
        work.check()?;
        let n = source.file.read(&mut buffer)?;
        if n == 0 {
            break;
        }
        output.write_all(&buffer[..n])?;
    }
    for (stream, reader) in &mut source.streams {
        write_stream(reader, &stream.path(&part), work)?;
    }
    output.set_modified(source.file.metadata()?.modified()?)?;
    output.sync_all()?;
    drop(output);
    if inspect(&part, false, work)?.node.key != source.node.key {
        return Err(error("Kontrola zapisanej kopii nie powiodła się."));
    }
    Ok(part)
}
fn dispose(file: &File) -> io::Result<()> {
    let d = FILE_DISPOSITION_INFO { DeleteFile: 1 };
    if unsafe {
        SetFileInformationByHandle(
            file.as_raw_handle(),
            FileDispositionInfo,
            (&d as *const FILE_DISPOSITION_INFO).cast(),
            size_of_val(&d) as u32,
        )
    } == 0
    {
        return Err(io::Error::last_os_error());
    }
    Ok(())
}
fn persist(part: TempPath, to: &Path) -> io::Result<()> {
    part.persist_noclobber(to).map_err(|e| e.error)
}
fn save_history(state: &Path, data: &History) -> io::Result<()> {
    let mut out = Builder::new()
        .prefix(".amiga-sync-")
        .tempfile_in(state.parent().unwrap())?;
    {
        let mut writer = io::BufWriter::new(&mut out);
        serde_json::to_writer(&mut writer, &data)?;
        writer.flush()?;
    }
    if out.as_file().metadata()?.len() > 128 * 1024 * 1024 {
        return Err(error("Historia tej pary jest zbyt duża."));
    }
    out.as_file().sync_all()?;
    out.persist(state).map_err(|e| e.error)?;
    Ok(())
}
#[derive(Default)]
pub(super) struct Report {
    pub lines: Vec<String>,
    pub recovery: Option<PathBuf>,
    pub completed: usize,
}
impl Report {
    fn preserve(
        &mut self,
        store: &Path,
        side: usize,
        relative: &Path,
        old: &mut OpenNode,
        work: &Work,
    ) -> io::Result<(Vec<File>, Option<OpenNode>)> {
        if self.recovery.is_none() {
            let folder = store.join("Odzyskiwanie");
            let _guard = pin_chain(&folder, true)?;
            let when = crate::format_system_time_label(std::time::SystemTime::now())
                .unwrap_or_default()
                .replace(':', "-");
            self.recovery = Some(
                Builder::new()
                    .prefix(&format!("{when} - "))
                    .tempdir_in(&folder)?
                    .keep(),
            );
        }
        let backup = self
            .recovery
            .as_ref()
            .unwrap()
            .join(SIDES[side])
            .join(relative);
        let parent = backup.parent().unwrap();
        if old.node.dir() {
            return Ok((pin_chain(&backup, true)?, None));
        }
        let guard = pin_chain(parent, true)?;
        persist(stage(old, parent, work)?, &backup)?;
        // Keep the published recovery copy pinned until the old file
        // has been safely replaced or removed.
        let saved = inspect(&backup, false, work)?;
        if saved.node.key != old.node.key {
            return Err(error(
                "Kopia do odzyskiwania różni się od oryginału. Nie zmieniono pliku.",
            ));
        }
        Ok((guard, Some(saved)))
    }
}

// Pin every existing ancestor in both trees. A missing child is not
// evidence of deletion when the parent can't be proven to be the same.
type Created = BTreeMap<(usize, PathBuf), Identity>;
fn parents(plan: &Plan, side: usize, p: &Path, new: &Created) -> io::Result<Vec<File>> {
    let mut locks = Vec::new();
    for dir in p.ancestors().skip(1).collect::<Vec<_>>().into_iter().rev() {
        let full = plan.pair.roots[side].join(dir);
        let id = plan.snap.trees[side]
            .nodes
            .get(dir)
            .map(|n| n.id)
            .or_else(|| new.get(&(side, dir.to_owned())).copied());
        if let Some(id) = id {
            let f = metadata(&full, true)?;
            if identity(&info(&f)?)? != id || !f.metadata()?.is_dir() {
                return Err(error(CHANGED));
            }
            locks.push(f);
        } else if transfer_io::path_exists(&full)? {
            return Err(error(CHANGED));
        } else {
            break;
        }
    }
    Ok(locks)
}
fn unchanged(open: &OpenNode) -> io::Result<()> {
    if identity(&info(&open.file)?)? != open.node.id
        || (!open.node.dir()
            && (open.file.metadata()?.last_write_time() != open.node.modified
                || ntfs_streams::inventory(&open.file)?
                    != open
                        .streams
                        .iter()
                        .map(|(s, _)| s.clone())
                        .collect::<Vec<_>>()))
    {
        return Err(error(CHANGED));
    }
    Ok(())
}
fn apply(
    plan: &Plan,
    row: &Row,
    new: &mut Created,
    report: &mut Report,
    work: &Work,
) -> io::Result<()> {
    let p = &row.path;
    let (to, remove) = match row.action {
        Copy(i) => (1 - i, false),
        Remove(i) => (i, true),
        Skip => return Ok(()),
    };
    let from = 1 - to;
    let _source_dirs = parents(plan, from, p, new)?;
    let dest_dirs = parents(plan, to, p, new)?;
    let paths = plan.pair.roots.each_ref().map(|base| base.join(p));
    let expected = plan.snap.at(p);
    let dst = &paths[to];
    let parent = dst.parent().ok_or_else(|| error(CHANGED))?;
    let open = |s: usize| -> io::Result<Option<OpenNode>> {
        if let Some(n) = expected[s] {
            let item = inspect(&paths[s], s == to, work)?;
            if item.node.id != n.id || (!n.dir() && &item.node != n) || item.node.key != n.key {
                return Err(error(CHANGED));
            }
            Ok(Some(item))
        } else if transfer_io::path_exists(&paths[s])? {
            Err(error(CHANGED))
        } else {
            Ok(None)
        }
    };
    let mut src = open(from)?;
    let mut old = open(to)?;
    if let Some(file) = &mut src
        && file.node.dir()
    {
        work.check()?;
        fs::create_dir(dst)?;
        new.insert((to, p.clone()), identity(&info(&metadata(dst, true)?)?)?);
        return Ok(());
    }
    let incoming = src.as_mut().map(|f| stage(f, parent, work)).transpose()?;
    let _saved = if let Some(prev) = &mut old {
        let protected = report.preserve(&plan.pair.store, to, p, prev, work)?;
        unchanged(prev)?;
        Some(protected)
    } else {
        None
    };
    work.check()?;
    if remove {
        if transfer_io::path_exists(&paths[from])? {
            return Err(error(CHANGED));
        }
        let prev = old.as_ref().ok_or_else(|| error(CHANGED))?;
        // Never recurse on deletion. Windows rejects a non-empty directory.
        if prev.node.dir()
            && (!ntfs_streams::inventory(&prev.file)?.is_empty()
                || fs::read_dir(dst)?.next().is_some())
        {
            return Err(error(CHANGED));
        }
        return dispose(&prev.file);
    }
    let incoming = incoming.ok_or_else(|| error(CHANGED))?;
    unchanged(src.as_ref().ok_or_else(|| error(CHANGED))?)?;
    if let Some(prev) = old {
        let folder = dest_dirs.last().ok_or_else(|| error(CHANGED))?;
        let hold = temp(parent)?;
        let name = hold.file_name().unwrap().to_owned();
        hold.close()?;
        transfer_io::rename_undo_handle(&prev.file, folder, &name)?;
        // This short critical section is never cancelled halfway.
        if let Err(e) = persist(incoming, dst) {
            if transfer_io::rename_undo_handle(&prev.file, folder, dst.file_name().unwrap())
                .is_err()
            {
                return Err(error(format!(
                    "Nie można przywrócić nazwy. Poprzedni plik pozostał także pod nazwą {}.",
                    name.to_string_lossy()
                )));
            }
            return Err(e);
        }
        dispose(&prev.file).map_err(|_| {
            error(format!(
                "Zapisano plik. Dodatkowa poprzednia wersja pozostała pod nazwą {}.",
                name.to_string_lossy()
            ))
        })?;
    } else {
        persist(incoming, dst)?;
    }
    Ok(())
}
// Check the resulting contents against the user's plan, not just against
// each other. A concurrent change can affect even an initially equal file.
pub(super) fn verify_result(plan: &Plan, after: &Snapshot) -> io::Result<()> {
    let before = &plan.snap;
    if before.statefile != after.statefile || before.history != after.history {
        return Err(error(CHANGED));
    }
    let mut expected = before.trees.each_ref().map(|t| {
        t.nodes
            .iter()
            .map(|(path, node)| (path, node.key.as_str()))
            .collect::<BTreeMap<_, _>>()
    });
    for r in &plan.rows {
        match r.action {
            Copy(i) => {
                expected[1 - i].insert(&r.path, before.at(&r.path)[i].unwrap().key.as_str());
            }
            Remove(i) => {
                expected[i].remove(&r.path);
            }
            Skip => {}
        }
    }
    for (s, nodes) in expected.iter().enumerate() {
        let actual = &after.trees[s];
        if actual.blocked != before.trees[s].blocked {
            return Err(error(format!(
                "{} panel. Zmieniła się dostępność części danych.",
                SIDES[s]
            )));
        }
        for (&p, &key) in nodes {
            if actual.nodes.get(p).is_none_or(|n| n.key != key) {
                return Err(error(format!(
                    "{} panel. Inna zawartość po wykonaniu planu – {}.",
                    SIDES[s],
                    p.display()
                )));
            }
        }
        if let Some(p) = actual.nodes.keys().find(|p| !nodes.contains_key(*p)) {
            return Err(error(format!(
                "{} panel. Nieoczekiwana pozycja – {}.",
                SIDES[s],
                p.display()
            )));
        }
    }
    Ok(())
}
fn run(plan: &Plan, work: &Work, report: &mut Report) -> io::Result<()> {
    let _mode = transfer_io::cloud_move::visible_metadata();
    work.check()?;
    let pair = &plan.pair;
    let _left = pin_path(&pair.roots[0])?;
    let _right = pin_path(&pair.roots[1])?;
    let _storage = pin_chain(&pair.store, true)?;
    let _lock = OpenOptions::new()
        .create(true)
        .truncate(false)
        .write(true)
        .share_mode(0)
        .custom_flags(FLAGS)
        .open(pair.store.join("blokada"))
        .map_err(|_| {
            error("Inna synchronizacja jest w toku lub brak dostępu do folderu historii.")
        })?;
    let now = crate::transfer_wait::interruptible(&work.cancel, || snapshot(pair, work))?;
    if now.statefile != plan.snap.statefile
        || now.history != plan.snap.history
        || now.trees != plan.snap.trees
    {
        return Err(error(CHANGED));
    }
    if !plan.totals().fits(now.free) {
        return Err(error(
            "Brak miejsca wraz z rezerwą. Zwolnij miejsce.",
        ));
    }
    drop(now);
    let mut history = plan.snap.history.clone();
    // An unrelated unavailable branch must not leave a deletion marker
    // for paths that disappeared from both sides in a complete branch.
    history.retain(|p, _| {
        plan.snap
            .trees
            .iter()
            .any(|t| t.nodes.contains_key(p) || p.ancestors().any(|a| t.blocked.contains_key(a)))
    });
    history.extend(plan.common.clone());
    let mut tasks: Vec<_> = plan.rows.iter().filter(|r| r.action != Skip).collect();
    tasks.sort_by_key(|r| {
        let depth = r.path.components().count();
        if matches!(r.action, Remove(_)) {
            (1, usize::MAX - depth)
        } else {
            (0, depth)
        }
    });
    let count = tasks.len();
    let mut new = Created::new();
    for (idx, r) in tasks.into_iter().enumerate() {
        work.check()?;
        let line = format!("{} – {}", plan.verb(r, r.action), r.path.display());
        work.note(format!("{} z {count}. {line}", idx + 1));
        apply(plan, r, &mut new, report, work)
            .map_err(|e| error(format!("{line}. {}", readable(&e))))?;
        report.completed += 1;
        report.lines.push(format!("Wykonano. {line}"));
        match r.action {
            Copy(s) => {
                history.insert(
                    r.path.clone(),
                    plan.snap.at(&r.path)[s].unwrap().key.clone(),
                );
            }
            Remove(_) => {
                history.remove(&r.path);
            }
            Skip => {}
        }
    }
    work.check()?;
    if count != 0 {
        work.note("Kontrola po zapisie.".into());
        let verified = crate::transfer_wait::interruptible(&work.cancel, || snapshot(pair, work))?;
        verify_result(plan, &verified)?;
    }
    work.check()?;
    save_history(&plan.snap.statefile, &history)
        .map_err(|e| error(format!("Nie udało się zapisać historii. {}", readable(&e))))?;
    Ok(())
}
pub(super) fn execute(plan: &Plan, work: &Work) -> Report {
    let mut report = Report::default();
    let t = plan.totals();
    let result = run(plan, work, &mut report);
    let status = match result {
        Ok(()) if t.skip == 0 => "Zakończono. Zapisano zgodny stan.".to_string(),
        Ok(()) => "Zakończono z pominięciami.".to_string(),
        Err(e) => {
            let reason = if work.cancel.load(Ordering::Acquire) {
                "Anulowano.".into()
            } else {
                format!("Wstrzymano. {}", readable(&e))
            };
            format!("{reason} Nie zaktualizowano historii. Porównaj ponownie.")
        }
    };
    report.lines.insert(
        0,
        format!(
            "{status} Wykonano {} z {}. Pominięto {}.",
            report.completed,
            t.count(),
            t.skip
        ),
    );
    if let Some(dir) = &report.recovery {
        report.lines.insert(1,format!("Poprzednie wersje – {}. Skopiuj wybrane pozycje z podfolderu odpowiedniego panelu.",dir.display()));
    }
    report.lines.extend(
        plan.rows
            .iter()
            .filter(|r| r.action == Skip)
            .map(|r| plan.line(r)),
    );
    report
}
