use super::*;
use std::io::{BufRead, BufReader};
use std::net::TcpListener;

#[test]
#[ignore = "tworzy 10 000 plików w tymczasowym katalogu testowym"]
fn large_directory_listing_and_search() {
    let root = unique_temp_file_path("AmigaFmTests", "large-directory").unwrap();
    fs::create_dir(&root).unwrap();
    let result = (|| -> io::Result<_> {
        for i in (0..10000).rev() {
            let prefix = if i % 100 == 0 { "hit" } else { "item" };
            fs::File::create(root.join(format!("{prefix}-{i:05}.txt")))?;
        }
        let cancel = AtomicBool::new(false);
        let start = Instant::now();
        let mut rows = read_filesystem_entries(&root, None, &cancel)?;
        PanelSort::default().apply(&mut rows);
        let listing = start.elapsed();
        let query = SearchState {
            pattern: "^hit-".into(),
            recursive: true,
        };
        let start = Instant::now();
        let matches = read_filesystem_entries(&root, Some(&query), &cancel)?;
        eprintln!(
            "10 000 wpisów: odczyt i sortowanie {listing:?}, wyszukanie 100 nazw {:?}",
            start.elapsed()
        );
        Ok((
            rows.len(),
            rows.windows(2).all(|pair| pair[0].name <= pair[1].name),
            matches.len(),
        ))
    })();
    fs::remove_dir_all(&root).unwrap();
    assert_eq!(result.unwrap(), (10000, true, 100));
}

#[test]
fn recursive_search_filters_before_listing_and_observes_cancellation() {
    let root = unique_temp_file_path("AmigaFmTests", "search-fixture").unwrap();
    let nested = root.join("sub");
    fs::create_dir_all(&nested).unwrap();
    let result = (|| -> io::Result<_> {
        fs::write(root.join("tone.wav"), b"12")?;
        fs::write(nested.join("tone.WAV"), b"123456")?;
        fs::write(nested.join("other.txt"), b"x")?;
        let mut query = SearchState {
            pattern: r"(?i)^tone\.wav$".into(),
            recursive: false,
        };
        let cancel = AtomicBool::new(false);
        let here = read_filesystem_entries(&root, Some(&query), &cancel)?.len();
        query.recursive = true;
        let mut matches = read_filesystem_entries(&root, Some(&query), &cancel)?;
        PanelSort {
            by: SortBy::Size,
            descending: true,
            folders_first: false,
        }
        .apply(&mut matches);
        cancel.store(true, Ordering::Relaxed);
        Ok((
            here,
            matches,
            read_filesystem_entries(&root, Some(&query), &cancel)?.len(),
        ))
    })();
    fs::remove_dir_all(&root).unwrap();
    let (here, matches, after_cancel) = result.unwrap();
    assert_eq!((here, matches.len(), after_cancel), (1, 2, 0));
    assert_eq!(
        (matches[0].size_bytes, matches[1].size_bytes),
        (Some(6), Some(2))
    );
}

#[test]
fn http_to_webdav_reports_both_legs_and_commits_the_file_once() {
    const SIZE: usize = 2 * 1024 * 1024 + 1;
    let server = TcpListener::bind("127.0.0.1:0").unwrap();
    let addr = server.local_addr().unwrap();
    let fixture = thread::spawn(move || {
        for connection in server.incoming() {
            let mut socket = connection.unwrap();
            socket
                .set_read_timeout(Some(Duration::from_secs(8)))
                .unwrap();
            let mut input = BufReader::new(socket.try_clone().unwrap());
            let mut line = String::new();
            input.read_line(&mut line).unwrap();
            let method = line.split_whitespace().next().unwrap().to_string();
            let mut length = 0;
            loop {
                line.clear();
                if input.read_line(&mut line).unwrap() == 0 || line == "\r\n" {
                    break;
                }
                if let Some((key, value)) = line.split_once(':') {
                    if key.eq_ignore_ascii_case("content-length") {
                        length = value.trim().parse::<usize>().unwrap();
                    }
                }
            }
            match method.as_str() {
                "HEAD" | "GET" => {
                    write!(
                        socket,
                        "HTTP/1.1 200 OK\r\nContent-Length: {SIZE}\r\nConnection: close\r\n\r\n"
                    )
                    .unwrap();
                    if method == "GET" {
                        socket.write_all(&vec![19; SIZE]).unwrap();
                    }
                }
                "PUT" => {
                    assert_eq!(length, SIZE);
                    let mut data = vec![0; SIZE];
                    input.read_exact(&mut data).unwrap();
                    assert!(data.iter().all(|n| *n == 19));
                    socket.write_all(b"HTTP/1.1 201 Created\r\nContent-Length: 0\r\nConnection: close\r\n\r\n").unwrap();
                    return;
                }
                _ => {
                    socket.write_all(b"HTTP/1.1 404 Not Found\r\nContent-Length: 0\r\nConnection: close\r\n\r\n").unwrap();
                }
            }
        }
    });
    let mut resource = NetworkResource {
        host: format!("http://{addr}"),
        protocol: NetworkProtocol::Http,
        anonymous: true,
        ..Default::default()
    };
    let mut source = connect_remote_client(&resource).unwrap();
    resource.protocol = NetworkProtocol::WebDav;
    let mut target = connect_remote_client(&resource).unwrap();
    let total = ItemCounts {
        bytes: SIZE as u64,
        files: 1,
        directories: 0,
    };
    let (sender, events) = mpsc::channel();
    let (_answer, answers) = mpsc::channel();
    let mut reporter = ProgressReporter::new(
        sender,
        null_mut(),
        Arc::new(AtomicBool::new(false)),
        "kopiowanie",
        total,
        answers,
    );
    let result = unsafe {
        copy_remote_to_remote_with_clients(
            &mut source,
            &mut target,
            Path::new("/source.bin"),
            Path::new("/target.bin"),
            total,
            &mut reporter,
        )
    }
    .unwrap();
    assert!(matches!(result, OperationResult::Done));
    fixture.join().unwrap();
    assert_eq!(
        (reporter.processed.files, reporter.processed.bytes),
        (1, SIZE as u64)
    );
    reporter.force_update();
    let milestones: Vec<_> = events
        .try_iter()
        .filter_map(|ev| match ev {
            ProgressEvent::Measured(_, value) => value,
            _ => None,
        })
        .collect();
    assert!(
        milestones.windows(2).all(|pair| pair[0] <= pair[1]),
        "{milestones:?}"
    );
    assert!(
        milestones.iter().any(|v| (1..50).contains(v)),
        "{milestones:?}"
    );
    assert!(
        milestones.iter().any(|v| (51..100).contains(v)),
        "{milestones:?}"
    );
    assert_eq!(milestones.last(), Some(&100));
}

#[test]
fn item_based_progress_and_cancel_follow_the_same_contract() {
    assert!(progress_io::copy_sized(&b"short"[..], io::sink(), 20).is_err());
    assert_eq!(progress_io::copy_sized(&b""[..], io::sink(), 0).unwrap(), 0);
    let total = ItemCounts {
        files: 100,
        ..Default::default()
    };
    assert_eq!(
        progress_io::percent(
            ItemCounts {
                files: 19,
                ..Default::default()
            },
            total
        ),
        Some(19)
    );
    assert_eq!(progress_io::percent(total, ItemCounts::default()), None);
    let (sender, _events) = mpsc::channel();
    let reporter = ProgressReporter::new(
        sender,
        null_mut(),
        Arc::new(AtomicBool::new(true)),
        "kopiowanie",
        total,
        mpsc::channel().1,
    );
    let mut meter = reporter.meter(io::Cursor::new([1u8; 100]));
    assert!(meter.read(&mut [0; 10]).is_err());
    assert_eq!(
        meter.write(&[0; 10]).unwrap_err().kind(),
        io::ErrorKind::Other
    );
}
