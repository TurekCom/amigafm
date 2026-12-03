use std::io;
use std::mem::{size_of, zeroed};
use std::os::windows::ffi::OsStrExt;
use std::os::windows::io::{AsRawHandle, FromRawHandle, OwnedHandle};
use std::ptr::{null, null_mut};

use windows_sys::Win32::System::JobObjects::*;
use windows_sys::Win32::System::Threading::*;

pub(super) struct Player(OwnedHandle);

#[cfg(test)]
mod tests {
    use super::*;
    use std::{
        fs, thread,
        time::{Duration, Instant},
    };
    use windows_sys::Win32::Foundation::{WAIT_OBJECT_0, WAIT_TIMEOUT};

    #[test]
    fn stopping_preview_also_stops_a_launcher_child() {
        let id_file =
            super::super::unique_temp_file_path("AmigaFmTests", "preview-child.pid").unwrap();
        let path = id_file.to_str().unwrap().replace('\'', "''");
        let script = format!(
            "$p = Start-Process -FilePath powershell.exe -ArgumentList '-NoProfile','-Command','Start-Sleep 30' -PassThru -WindowStyle Hidden; [IO.File]::WriteAllText('{path}', $p.Id.ToString())"
        );
        let player = Player::spawn(
            "powershell.exe",
            &["-NoProfile", "-NonInteractive", "-Command", &script],
        )
        .unwrap();
        let start = Instant::now();
        let id = loop {
            if let Some(id) = fs::read_to_string(&id_file)
                .ok()
                .and_then(|s| s.trim().parse::<u32>().ok())
            {
                break id;
            }
            assert!(
                start.elapsed() < Duration::from_secs(12),
                "launcher did not start its child"
            );
            thread::sleep(Duration::from_millis(50));
        };
        fs::remove_file(id_file).unwrap();
        let child = unsafe { OpenProcess(PROCESS_SYNCHRONIZE, 0, id) };
        assert!(!child.is_null());
        let child = unsafe { OwnedHandle::from_raw_handle(child) };
        assert!(!player.finished());
        assert_eq!(
            unsafe { WaitForSingleObject(child.as_raw_handle(), 0) },
            WAIT_TIMEOUT
        );
        drop(player);
        assert_eq!(
            unsafe { WaitForSingleObject(child.as_raw_handle(), 5000) },
            WAIT_OBJECT_0
        );
    }
}

fn quote(arg: &str) -> String {
    let mut result = String::from("\"");
    let mut slashes = 0;
    for ch in arg.chars() {
        if ch == '\\' {
            slashes += 1;
        } else {
            let count = if ch == '"' { 2 * slashes + 1 } else { slashes };
            result.extend(std::iter::repeat_n('\\', count));
            result.push(ch);
            slashes = 0;
        }
    }
    result.extend(std::iter::repeat_n('\\', slashes * 2));
    result.push('"');
    result
}

impl Player {
    pub(super) fn spawn(name: &str, args: &[&str]) -> io::Result<Self> {
        let exe = std::env::split_paths(&std::env::var_os("PATH").unwrap_or_default())
            .filter(|dir| dir.is_absolute())
            .map(|dir| dir.join(name))
            .find(|file| file.is_file())
            .ok_or_else(|| io::Error::new(io::ErrorKind::NotFound, name.to_owned()))?;
        let filename: Vec<u16> = exe.as_os_str().encode_wide().chain([0]).collect();
        let mut line = super::wide(
            &std::iter::once(name)
                .chain(args.iter().copied())
                .map(quote)
                .collect::<Vec<_>>()
                .join(" "),
        );
        unsafe {
            let job = CreateJobObjectW(null(), null());
            if job.is_null() {
                return Err(io::Error::last_os_error());
            }
            let job = OwnedHandle::from_raw_handle(job);
            let mut limits: JOBOBJECT_EXTENDED_LIMIT_INFORMATION = zeroed();
            limits.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE;
            if SetInformationJobObject(
                job.as_raw_handle(),
                JobObjectExtendedLimitInformation,
                (&raw const limits).cast(),
                size_of_val(&limits) as u32,
            ) == 0
            {
                return Err(io::Error::last_os_error());
            }
            let mut startup: STARTUPINFOW = zeroed();
            startup.cb = size_of::<STARTUPINFOW>() as u32;
            let mut info: PROCESS_INFORMATION = zeroed();
            // Assign before the launcher gets a chance to spawn the actual decoder.
            if CreateProcessW(
                filename.as_ptr(),
                line.as_mut_ptr(),
                null(),
                null(),
                0,
                CREATE_NO_WINDOW | CREATE_SUSPENDED,
                null(),
                null(),
                &startup,
                &mut info,
            ) == 0
            {
                return Err(io::Error::last_os_error());
            }
            let process = OwnedHandle::from_raw_handle(info.hProcess);
            let thread = OwnedHandle::from_raw_handle(info.hThread);
            if AssignProcessToJobObject(job.as_raw_handle(), process.as_raw_handle()) == 0
                || ResumeThread(thread.as_raw_handle()) == u32::MAX
            {
                let error = io::Error::last_os_error();
                TerminateProcess(process.as_raw_handle(), 1);
                return Err(error);
            }
            Ok(Self(job))
        }
    }

    pub(super) fn finished(&self) -> bool {
        unsafe {
            let mut info: JOBOBJECT_BASIC_ACCOUNTING_INFORMATION = zeroed();
            QueryInformationJobObject(
                self.0.as_raw_handle(),
                JobObjectBasicAccountingInformation,
                (&raw mut info).cast(),
                size_of_val(&info) as u32,
                null_mut(),
            ) != 0
                && info.ActiveProcesses == 0
        }
    }
}
