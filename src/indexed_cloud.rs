use super::*;
use std::collections::VecDeque;
use std::os::windows::fs::MetadataExt;

const MAX_DIRS: usize = 1600;
const MAX_ENTRIES: usize = 40000;
const PER_ROOT: Duration = Duration::from_secs(4);

fn excluded(key: &str, scope: &Scope, excluded: &[String]) -> bool {
    if excluded.iter().any(|base| {
        key == base
            || key
                .strip_prefix(base)
                .is_some_and(|tail| tail.starts_with('/'))
    }) {
        return true;
    }
    scope.omit_work_files
        && (key.split('/').any(|part| {
            matches!(
                part,
                ".venv" | "__pycache__" | ".pytest_cache" | ".ruff_cache" | ".mypy_cache"
            )
        }) || key.contains("/.git/objects")
            || key.contains("/target/debug/.fingerprint")
            || key.contains("/target/release/.fingerprint")
            || (key.contains("/codex/") && (key.ends_with("/work") || key.contains("/work/"))))
}

fn unix_time(ticks: u64) -> u64 {
    (ticks / 10_000_000).saturating_sub(11_644_473_600)
}

fn collect(
    root: PathBuf,
    scope: &Scope,
    canceled: &AtomicBool,
    deadline: Instant,
) -> Vec<IndexedFile> {
    let excluded_paths: Vec<_> = scope
        .excluded_folders
        .iter()
        .map(|p| folder_key(p))
        .collect();
    let mut pending = VecDeque::from([root]);
    let mut found = Vec::new();
    let mut count = 0;
    for _ in 0..MAX_DIRS {
        let Some(dir) = pending.pop_front() else {
            break;
        };
        if canceled.load(Ordering::Relaxed) || Instant::now() >= deadline {
            break;
        }
        if excluded(&folder_key(&dir), scope, &excluded_paths) {
            continue;
        }
        let Ok(entries) = std::fs::read_dir(&dir) else {
            continue;
        };
        let mut children = Vec::new();
        for entry in entries.flatten() {
            if count >= MAX_ENTRIES
                || canceled.load(Ordering::Relaxed)
                || Instant::now() >= deadline
            {
                return found;
            }
            count += 1;
            // Windows DirEntry carries the directory enumeration data. Do not open file contents.
            let Ok(meta) = entry.metadata() else { continue };
            let attrs = meta.file_attributes();
            if meta.file_type().is_symlink()
                || (!scope.show_hidden
                    && attrs & (FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM) != 0)
            {
                continue;
            }
            let path = entry.path();
            let modified = unix_time(meta.last_write_time());
            let created = unix_time(meta.creation_time());
            if meta.is_dir() {
                children.push((std::cmp::Reverse(modified.max(created)), path));
            } else if meta.is_file()
                && modified.max(created) > 0
                && !excluded(&folder_key(&path), scope, &excluded_paths)
            {
                found.push(IndexedFile {
                    path,
                    created,
                    modified,
                    attributes: attrs,
                });
            }
        }
        children.sort_unstable();
        pending.extend(children.into_iter().map(|(_, p)| p));
        if found.len() > LIMIT * 4 {
            trim(&mut found);
        }
    }
    trim(&mut found);
    found
}

fn trim(files: &mut Vec<IndexedFile>) {
    files.sort_unstable_by(|a, b| {
        b.timestamp()
            .cmp(&a.timestamp())
            .then_with(|| a.path.cmp(&b.path))
    });
    let mut seen = HashSet::new();
    files.retain(|file| seen.insert(folder_key(&file.path)));
    files.truncate(LIMIT);
}

pub(super) fn query(
    scope: &Scope,
    cancel: &std::sync::Arc<AtomicBool>,
) -> io::Result<Vec<IndexedFile>> {
    if scope.cloud_roots.is_empty() {
        return query_index(scope, cancel);
    }
    let deadline = Instant::now() + PER_ROOT;
    let (tx, rx) = mpsc::channel();
    for root in scope.cloud_roots.iter().take(16) {
        let (root, cancel, scope, tx) = (root.clone(), cancel.clone(), scope.clone(), tx.clone());
        let _ = thread::Builder::new().spawn(move || {
            let rows = collect(root, &scope, &cancel, deadline);
            let _ = tx.send(rows);
        });
    }
    drop(tx);
    let local = query_index(scope, cancel);
    let mut rows = Vec::new();
    while !cancel.load(Ordering::Relaxed) {
        let remaining =
            (deadline + Duration::from_millis(300)).saturating_duration_since(Instant::now());
        match rx.recv_timeout(remaining.min(Duration::from_millis(50))) {
            Ok(batch) => rows.extend(batch),
            Err(mpsc::RecvTimeoutError::Timeout) if !remaining.is_zero() => continue,
            Err(_) => break,
        }
    }
    match local {
        Ok(local) => rows.extend(local),
        Err(error) if rows.is_empty() => return Err(error),
        Err(_) => (),
    }
    trim(&mut rows);
    Ok(rows)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn cloud_merge_preserves_newest_and_deduplicates_before_limit() {
        let row = |path: &str, n| IndexedFile {
            path: path.into(),
            created: 1,
            modified: n,
            attributes: 32,
        };
        let mut rows = vec![
            row(r"G:\Music\A.mp3", 9),
            row(r"g:\music\a.mp3", 11),
            row(r"D:\file.txt", 10),
        ];
        trim(&mut rows);
        assert_eq!(rows.len(), 2);
        assert_eq!(rows[0].timestamp(), 11);
    }
    #[test]
    fn metadata_scan_excludes_configured_and_cache_subtrees_and_cancels() {
        let dir = std::env::temp_dir().join(format!(
            "amiga-cloud-test-{}-{}",
            std::process::id(),
            std::time::SystemTime::now()
                .duration_since(std::time::UNIX_EPOCH)
                .unwrap()
                .as_nanos()
        ));
        for name in ["shared/album", "shared/skip", "shared/.venv"] {
            std::fs::create_dir_all(dir.join(name)).unwrap();
            std::fs::write(dir.join(name).join("song.mp3"), b"").unwrap();
        }
        let scope = Scope {
            omit_work_files: true,
            excluded_folders: vec![dir.join("shared/skip")],
            ..Default::default()
        };
        let stop = AtomicBool::new(false);
        let rows = collect(dir.clone(), &scope, &stop, Instant::now() + PER_ROOT);
        assert_eq!(rows.len(), 1);
        assert!(rows[0].path.ends_with("album/song.mp3"));
        stop.store(true, Ordering::Relaxed);
        assert!(collect(dir.clone(), &scope, &stop, Instant::now() + PER_ROOT).is_empty());
        for name in ["shared/album", "shared/skip", "shared/.venv"] {
            std::fs::remove_file(dir.join(name).join("song.mp3")).unwrap();
            std::fs::remove_dir(dir.join(name)).unwrap();
        }
        std::fs::remove_dir(dir.join("shared")).unwrap();
        std::fs::remove_dir(dir).unwrap();
    }
}
