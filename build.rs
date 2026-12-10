use std::env;
use std::ffi::OsStr;
use std::fs;
use std::io::{self, Write};
use std::path::{Path, PathBuf};

fn copy_runtime_library(source: &Path, destination: &Path) -> io::Result<()> {
    let bytes = fs::read(source)?;
    match fs::read(destination) {
        Ok(existing) if existing == bytes => return Ok(()),
        Ok(_) => {}
        Err(error) if error.kind() == io::ErrorKind::NotFound => {}
        Err(error) => return Err(error),
    }

    let staged = destination.with_extension(format!("dll.{}.tmp", std::process::id()));
    let mut file = fs::OpenOptions::new()
        .write(true)
        .create_new(true)
        .open(&staged)?;
    let written = file.write_all(&bytes).and_then(|_| file.sync_all());
    drop(file);
    let result = written.and_then(|_| fs::rename(&staged, destination));
    if result.is_err() {
        let _ = fs::remove_file(staged);
    }
    result
}

fn main() {
    println!("cargo:rerun-if-env-changed=AMIGAFM_BUILD_LABEL");
    println!("cargo:rerun-if-changed=x64/nvdaControllerClient.dll");
    println!("cargo:rerun-if-changed=x64");

    let manifest_dir = PathBuf::from(env::var("CARGO_MANIFEST_DIR").expect("missing manifest dir"));
    let x64_dir = manifest_dir.join("x64");
    let source_dll = x64_dir.join("nvdaControllerClient.dll");
    if !source_dll.exists() {
        return;
    }

    let out_dir = PathBuf::from(env::var("OUT_DIR").expect("missing out dir"));
    let profile_dir = out_dir
        .ancestors()
        .find(|path| path.file_name() == Some(OsStr::new("build")))
        .and_then(|path| path.parent())
        .expect("failed to locate target profile directory");
    let target_dll = profile_dir.join("nvdaControllerClient.dll");

    copy_runtime_library(&source_dll, &target_dll)
        .expect("could not copy NVDA Controller Client to the build output");

    if let Ok(entries) = fs::read_dir(&x64_dir) {
        for entry in entries.flatten() {
            let path = entry.path();
            let Some(name) = path.file_name().and_then(|name| name.to_str()) else {
                continue;
            };
            let lower = name.to_ascii_lowercase();
            if lower.starts_with("bass") && lower.ends_with(".dll") {
                copy_runtime_library(&path, &profile_dir.join(name))
                    .unwrap_or_else(|error| panic!("could not copy {}: {error}", path.display()));
            }
        }
    }
}
