//! Interrupt a pending synchronous read or staging write on this worker only.
//! The watcher has joined before publication, source removal or recovery.
use std::io;
use std::sync::{
    atomic::{AtomicBool, Ordering},
    mpsc,
};
use std::time::Duration;
use windows_sys::Win32::{
    Foundation::CloseHandle,
    System::{
        IO::CancelSynchronousIo,
        Threading::{GetCurrentThreadId, OpenThread, THREAD_TERMINATE},
    },
};

pub(crate) fn interruptible<T>(
    cancel: &AtomicBool,
    work: impl FnOnce() -> io::Result<T>,
) -> io::Result<T> {
    if cancel.load(Ordering::Acquire) {
        return Err(io::ErrorKind::Interrupted.into());
    }
    let id = unsafe { GetCurrentThreadId() };
    let result = std::thread::scope(|scope| {
        let (stop, watch) = mpsc::channel::<()>();
        let _watcher = std::thread::Builder::new()
            .name("file-io-cancel".into())
            .spawn_scoped(scope, move || {
                while let Err(mpsc::RecvTimeoutError::Timeout) =
                    watch.recv_timeout(Duration::from_millis(60))
                {
                    if cancel.load(Ordering::Acquire) {
                        // CancelSynchronousIo requires this access right. Never terminate the thread.
                        unsafe {
                            let thread = OpenThread(THREAD_TERMINATE, 0, id);
                            if !thread.is_null() {
                                CancelSynchronousIo(thread);
                                CloseHandle(thread);
                            }
                        }
                    }
                }
            })?;
        let result = work();
        drop(stop);
        result
    });
    match result {
        Err(e) if e.raw_os_error() == Some(995) && cancel.load(Ordering::Acquire) => {
            Err(io::ErrorKind::Interrupted.into())
        }
        other => other,
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::io::Read;
    use std::time::Instant;

    #[test]
    fn cancels_a_blocked_first_read_and_leaves_the_worker_usable() {
        let cancel = AtomicBool::new(false);
        let (mut input, output) = std::io::pipe().unwrap();
        let start = Instant::now();
        std::thread::scope(|scope| {
            let (done, wait) = mpsc::channel::<()>();
            let flag = &cancel;
            scope.spawn(move || {
                std::thread::sleep(Duration::from_millis(100));
                flag.store(true, Ordering::Release);
                let _ = wait.recv_timeout(Duration::from_secs(4));
                drop(output);
            });
            let result = interruptible(&cancel, || input.read(&mut [0u8]));
            drop(done);
            assert_eq!(result.unwrap_err().kind(), io::ErrorKind::Interrupted);
            assert!(start.elapsed() < Duration::from_secs(3));
        });
        assert!(interruptible(&cancel, || -> io::Result<()> { panic!() }).is_err());
        cancel.store(false, Ordering::Release);
        assert!(interruptible(&cancel, || Ok(())).is_ok());
    }
}
