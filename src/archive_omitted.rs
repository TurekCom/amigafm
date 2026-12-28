use super::*;

/// What 7-Zip left out of an archive that it otherwise finished (exit code 1).
#[derive(Debug, Default, PartialEq, Eq)]
pub(super) struct Omitted {
    // The path and the reason given by Windows.
    items: Vec<(PathBuf, String)>,
    // A warning in another form.
    other: String,
}

impl Omitted {
    /// Accepts a finished archive, also with warnings; other results are errors.
    pub(super) fn read(output: &Output) -> io::Result<Self> {
        if output.status.code() != Some(1) {
            return check_7z_status(output).map(|()| Self::default());
        }
        // A killed process also ends with 1. Warnings about missing files come before packing,
        // so only the size reported at the end shows that the archive is complete.
        let stderr = String::from_utf8_lossy(&output.stderr);
        let finished = String::from_utf8_lossy(&output.stdout).lines().any(|line| line.starts_with("Archive size: "));
        if !finished || !stderr.lines().any(|line| line.starts_with("WARNING: ")) {
            return Err(io::Error::other("7-Zip przerwał pracę, zanim ukończył archiwum"));
        }
        Ok(Self::parse(&stderr))
    }

    // Each warning is a line with the reason followed by a line with the path.
    fn parse(stderr: &str) -> Self {
        let mut omitted = Self::default();
        let mut lines = stderr.lines().map(str::trim).filter(|line| !line.is_empty()).peekable();
        while let Some(line) = lines.next() {
            let reason = line.strip_prefix("WARNING: ");
            if let Some((reason, path)) = reason.zip(lines.next_if(|next| !next.starts_with("WARNING: "))) {
                if !omitted.items.iter().any(|(known, _)| known == Path::new(path)) {
                    omitted.items.push((path.into(), reason.to_owned()));
                }
            } else {
                omitted.other.push_str(if omitted.other.is_empty() { "" } else { " " });
                omitted.other.push_str(line);
            }
        }
        omitted
    }

    pub(super) fn is_empty(&self) -> bool {
        self.items.is_empty() && self.other.is_empty()
    }

    pub(super) fn summary(&self) -> String {
        if self.items.is_empty() {
            "Archiwum utworzono, ale 7-Zip zgłosił ostrzeżenie".to_owned()
        } else {
            format!("Archiwum utworzono, ale pominięto {}", pluralized_elements(self.items.len()))
        }
    }

    pub(super) fn lines(&self, archive: &Path, folder: &Path) -> Vec<String> {
        let mut lines = vec![format!("{}.", self.summary()), format!("Archiwum: {}", display_name(archive))];
        lines.extend(self.items.iter().map(|(path, reason)| {
            format!("Pominięto: {}. {reason}", path.strip_prefix(folder).unwrap_or(path).display())
        }));
        if !self.other.is_empty() {
            lines.push(self.other.clone());
        }
        lines
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::os::windows::fs::OpenOptionsExt;

    #[test]
    fn warnings_name_every_omitted_item_once() {
        let locked = "Proces nie może uzyskać dostępu do pliku.";
        let omitted = Omitted::parse(&format!("\r\nWARNING: {locked}\r\nD:\\Dane\\pod\\b.txt\r\n\r\n\r\nWARNING: Brak pliku.\r\nD:\\Dane\\c.txt\r\n\r\nWARNING: {locked}\r\nD:\\Dane\\pod\\b.txt\r\n"));
        assert_eq!(omitted.summary(), "Archiwum utworzono, ale pominięto 2 elementy");
        assert_eq!(omitted.lines(Path::new("D:\\a.7z"), Path::new("D:\\Dane")), [
            "Archiwum utworzono, ale pominięto 2 elementy.".to_owned(), "Archiwum: a.7z".to_owned(),
            format!("Pominięto: pod\\b.txt. {locked}"), "Pominięto: c.txt. Brak pliku.".to_owned(),
        ]);
        assert_eq!(Omitted::parse("WARNING: Coś innego").summary(), "Archiwum utworzono, ale 7-Zip zgłosił ostrzeżenie");
    }

    #[test]
    fn an_interrupted_7_zip_is_not_taken_for_one_that_finished_with_warnings() {
        use std::os::windows::process::ExitStatusExt;
        let read = |stdout: &str, stderr: &str| Omitted::read(&Output {
            status: std::process::ExitStatus::from_raw(1), stdout: stdout.into(), stderr: stderr.into(),
        });
        let warning = "\r\nWARNING: Brak pliku.\r\nD:\\c.txt\r\n";
        for (stdout, stderr) in [("", ""), ("Creating archive: a.7z\r\n", warning), ("Archive size: 128 bytes\r\n", "")] {
            assert_eq!(read(stdout, stderr).unwrap_err().to_string(), "7-Zip przerwał pracę, zanim ukończył archiwum");
        }
        assert_eq!(read("Creating archive: a.7z\r\nArchive size: 128 bytes\r\n", warning).unwrap().items.len(), 1);
    }

    #[test]
    #[ignore = "wymaga 7-Zip"]
    fn a_killed_7_zip_leaves_no_archive() {
        let dir = tempfile::tempdir().unwrap();
        let (source, output) = (dir.path().join("Dane.bin"), dir.path().join("Dane.7z"));
        fs::write(&source, (0..40_000_000u32).map(|n| (n.wrapping_mul(2_654_435_761) >> 13) as u8).collect::<Vec<_>>()).unwrap();
        let missing = dir.path().join("brak.txt");
        let mut child = seven_zip_command().unwrap().args(["a", "-mx=9", "--"]).arg(&output).arg(&source).arg(&missing).spawn().unwrap();
        let start = Instant::now();
        while !output.exists() && !output.with_added_extension("tmp").exists() {
            assert!(start.elapsed() < Duration::from_secs(20) && child.try_wait().unwrap().is_none());
            thread::sleep(Duration::from_millis(1));
        }
        child.kill().unwrap();
        let killed = child.wait_with_output().unwrap();
        assert_eq!(killed.status.code(), Some(1));
        let error = discard_unfinished_archive(&output, false, Omitted::read(&killed).unwrap_err());
        assert_eq!(error.to_string(), "7-Zip przerwał pracę, zanim ukończył archiwum");
        assert!(!output.exists() && source.exists());
    }

    #[test]
    #[ignore = "wymaga 7-Zip"]
    fn a_locked_file_is_left_out_by_name_and_a_failed_archive_is_removed() {
        let dir = tempfile::tempdir().unwrap();
        let source = dir.path().join("Dane");
        fs::create_dir(&source).unwrap();
        fs::write(source.join("a.txt"), b"wolny").unwrap();
        let busy = source.join("zajęty.txt");
        fs::write(&busy, b"dane").unwrap();
        let held = fs::File::options().read(true).share_mode(0).open(&busy).unwrap();
        let pack = |target: &Path, format: ArchiveFormat, volume_size: &str, output: &Path| {
            let (events, _) = mpsc::channel();
            let (_, conflicts) = mpsc::channel();
            let mut progress = ProgressReporter::new(events, null_mut(), Arc::new(AtomicBool::new(false)), "próba",
                ItemCounts::default(), conflicts);
            let options = ArchiveCreateOptions {
                format, name: String::new(), compression_level: 1, encrypted: false, encryption: String::new(),
                password: String::new(), volume_size: volume_size.into(),
            };
            create_archive_with_7z_progress(output, &[target.to_path_buf()], &options, ItemCounts::default(), &mut progress)
        };
        for (format, volume_size) in [(ArchiveFormat::SevenZip, ""), (ArchiveFormat::Zip, ""), (ArchiveFormat::Zip, "100k"),
            (ArchiveFormat::Tar, ""), (ArchiveFormat::Wim, ""), (ArchiveFormat::TarGz, "")]
        {
            let output = dir.path().join(format!("Kopia{volume_size}.{}", format.extension()));
            let omitted = pack(&source, format, volume_size, &output).unwrap();
            assert_eq!(omitted.items.iter().map(|(path, _)| path).collect::<Vec<_>>(), [&busy], "{format:?}");
            assert!(omitted.lines(&output, dir.path())[2].starts_with("Pominięto: Dane\\zajęty.txt. "));
            let written = if volume_size.is_empty() { output } else { output.with_added_extension("001") };
            if format == ArchiveFormat::TarGz {
                run_7z_checked(["t".as_ref(), "--".as_ref(), written.as_os_str()]).unwrap();
            } else {
                let files: Vec<_> = parse_archive_list(&written).unwrap().into_iter().filter(|item| !item.is_dir)
                    .map(|item| display_name(&item.path)).collect();
                assert!(files.contains(&"a.txt".to_owned()) && !files.contains(&"zajęty.txt".to_owned()), "{format:?} {files:?}");
            }
        }

        // This format cannot hold an archive without its only file, so 7-Zip fails.
        let output = dir.path().join("Kopia.gz");
        assert!(pack(&busy, ArchiveFormat::Gzip, "", &output).is_err());
        assert!(!output.exists());
        drop(held);
        assert!(pack(&busy, ArchiveFormat::Gzip, "", &output).unwrap().is_empty());
        assert!(output.exists() && pack(&source, ArchiveFormat::Zip, "", &dir.path().join("Cała.zip")).unwrap().is_empty());
    }
}
