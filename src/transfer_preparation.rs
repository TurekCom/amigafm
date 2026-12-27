use super::*;

pub(super) struct TransferSources {
    pub(super) counts: ItemCounts,
    pub(super) items: Vec<(PathBuf, ItemCounts, bool)>,
    pub(super) sftp_fallback: Option<RemoteLocation>,
}

struct SourceBatch {
    summaries: Vec<(PathBuf, ItemCounts)>,
    error: Option<io::Error>,
}

fn summarize_sources(
    targets: Vec<PathBuf>,
    remote: Option<&RemoteLocation>,
    canceled: &AtomicBool,
) -> SourceBatch {
    let mut summaries = Vec::with_capacity(targets.len());
    for path in targets {
        let summary = match remote {
            Some(remote) => summarize_remote_path_with_cancel(remote, &path, canceled),
            None => summarize_path_with_cancel(&path, canceled),
        };
        match summary {
            Ok(summary) => summaries.push((path, summary)),
            Err(error) => return SourceBatch { summaries, error: Some(error) },
        }
    }
    SourceBatch { summaries, error: None }
}

impl AppState {
    pub(super) unsafe fn prepare_transfer_sources(
        &mut self,
        targets: &[PathBuf],
        source_remote: Option<&RemoteLocation>,
    ) -> Option<TransferSources> {
        let mut prepared = TransferSources {
            counts: ItemCounts::default(),
            items: Vec::with_capacity(targets.len()),
            sftp_fallback: None,
        };
        while prepared.items.len() < targets.len() {
            let pending = &targets[prepared.items.len()..];
            let SourceBatch { summaries, error } = self.read_source_batch(pending, source_remote)?;
            for (path, summary) in summaries {
                prepared.counts.add(summary);
                prepared.items.push((path, summary, false));
            }
            if let Some(error) = error {
                let fallback = if is_sftp_retry_error(&error) {
                    prepared.sftp_fallback.clone().or_else(|| {
                        source_remote.and_then(|remote| self.next_sftp_retry_remote(remote, &error.to_string()))
                    })
                } else {
                    None
                };
                let Some(fallback) = fallback else {
                    self.report_error(error);
                    return None;
                };
                let path = &targets[prepared.items.len()];
                let mut retry = self.read_source_batch(std::slice::from_ref(path), Some(&fallback))?;
                if let Some(error) = retry.error {
                    if is_sftp_retry_error(&error)
                        && let Some(candidate) = self.next_sftp_retry_remote(&fallback, &error.to_string())
                    {
                        prepared.sftp_fallback = Some(candidate);
                        continue;
                    }
                    self.report_error(error);
                    return None;
                }
                let (path, summary) = retry.summaries.pop()?;
                prepared.counts.add(summary);
                prepared.items.push((path, summary, true));
                prepared.sftp_fallback = Some(fallback);
            }
        }
        Some(prepared)
    }

    unsafe fn read_source_batch(
        &mut self,
        paths: &[PathBuf],
        remote: Option<&RemoteLocation>,
    ) -> Option<SourceBatch> {
        let lines = vec![format!("Elementy: {}", summarize_targets(paths))];
        let paths = paths.to_vec();
        let remote = remote.cloned();
        match run_read_only_worker(
            self.hwnd,
            "Sprawdzanie źródła transferu",
            lines,
            &self.nvda,
            move |canceled| summarize_sources(paths, remote.as_ref(), canceled),
        ) {
            Ok(batch) => batch,
            Err(error) => {
                self.report_error(error);
                None
            }
        }
    }

    /// Returns None when the user cancels or after an error has been reported.
    pub(super) unsafe fn count_local_items(&mut self, title: &str, targets: &[PathBuf]) -> Option<ItemCounts> {
        let lines = vec![format!("Elementy: {}", summarize_targets(targets))];
        let targets = targets.to_vec();
        match run_read_only_worker(self.hwnd, title, lines, &self.nvda, move |canceled| {
            let mut counts = ItemCounts::default();
            for target in &targets {
                counts.add(summarize_path_with_cancel(target, canceled)?);
            }
            Ok::<_, io::Error>(counts)
        }) {
            Ok(Some(Ok(counts))) => Some(counts),
            Ok(None) => None,
            Ok(Some(Err(error))) | Err(error) => {
                self.report_error(error);
                None
            }
        }
    }

    pub(super) unsafe fn check_local_transfer_targets(&mut self, sources: &[PathBuf], destination: &Path) -> bool {
        let sources = sources.to_vec();
        let lines = vec![destination.display().to_string()];
        let destination = destination.to_path_buf();
        match run_read_only_worker(
            self.hwnd,
            "Sprawdzanie celu transferu",
            lines,
            &self.nvda,
            move |canceled| {
                for source in sources {
                    if canceled.load(Ordering::Relaxed) {
                        break;
                    }
                    transfer_io::validate_local_destination(&source, &destination)?;
                }
                Ok::<_, String>(())
            },
        ) {
            Ok(Some(Ok(()))) => true,
            Ok(Some(Err(message))) => {
                self.notify(message);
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

    #[test]
    fn interrupted_preparation_stops_before_reading_the_source() {
        let paths = vec![PathBuf::from("missing-source-for-cancellation-test")];
        let summary = summarize_sources(paths, None, &AtomicBool::new(true));
        assert!(summary.summaries.is_empty());
        assert_eq!(summary.error.unwrap().kind(), io::ErrorKind::Interrupted);
    }

    #[test]
    fn listing_summary_nested_empty_unicode_and_cancel() {
        let root = unique_temp_file_path("AmigaFmTests", "listing-summary").unwrap();
        fs::create_dir(&root).unwrap();
        let sub = root.join("żółć");
        fs::create_dir(&sub).unwrap();
        fs::create_dir(sub.join("empty")).unwrap();
        fs::write(root.join("zero"), []).unwrap();
        fs::write(sub.join("a"), b"abc").unwrap();
        fs::hard_link(sub.join("a"), root.join("second")).unwrap();
        let counts = summarize_path(&root).unwrap();
        assert_eq!((counts.files, counts.directories, counts.bytes), (3, 3, 6));
        let flag = AtomicBool::new(false);
        let mut seen = 0;
        walk_filesystem_entries(&root, true, true, &flag, |_, _| {
            seen += 1;
            flag.store(true, Ordering::Relaxed);
            true
        }, |_, e| panic!("{e}")).unwrap();
        assert_eq!(seen, 1);
        assert!(read_filesystem_entries(&root, true, &flag).unwrap().is_empty());
        assert_eq!(summarize_path(&root.join("missing")).err().unwrap().kind(), io::ErrorKind::NotFound);
        fs::remove_dir_all(root).unwrap();
    }

    #[test]
    #[ignore = "manual timing on a temporary directory"]
    fn listing_summary_timing() {
        fn baseline(path: &Path, canceled: &AtomicBool) -> io::Result<ItemCounts> {
            check_summary_canceled(canceled)?;
            let metadata = fs::symlink_metadata(path)?;
            if metadata.file_type().is_symlink() || metadata.is_file() {
                return Ok(ItemCounts {
                    files: 1,
                    directories: 0,
                    bytes: metadata.len(),
                });
            }
            if metadata.is_dir() {
                check_summary_canceled(canceled)?;
                let mut counts = ItemCounts {
                    files: 0,
                    directories: 1,
                    bytes: 0,
                };
                for child in fs::read_dir(path)? {
                    counts.add(baseline(&child?.path(), canceled)?);
                }
                return Ok(counts);
            }
            Ok(ItemCounts::default())
        }


        let root = unique_temp_file_path("AmigaFmTests", "listing-timing").unwrap();
        fs::create_dir(&root).unwrap();
        for n in 0..3000 {
            fs::write(root.join(format!("plik-{n}.txt")), b"abc").unwrap();
        }
        let cancel = AtomicBool::new(false);
        let mut samples = [Vec::new(), Vec::new()];
        for round in 0..10 {
            for i in [round % 2, 1 - round % 2] {
                let start = std::time::Instant::now();
                let c = if i == 0 { baseline(&root, &cancel) } else { summarize_path(&root) }.unwrap();
                let elapsed = start.elapsed().as_micros();
                assert_eq!((c.files, c.directories, c.bytes), (3000, 1, 9000));
                if round > 0 { samples[i].push(elapsed); }
            }
        }
        for times in &mut samples { times.sort_unstable(); }
        println!("microseconds, old then new {samples:?}");
        fs::remove_dir_all(root).unwrap();
    }
}
