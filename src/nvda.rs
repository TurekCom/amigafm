use std::env;
use std::path::{Path, PathBuf};
use std::sync::Arc;

use libloading::Library;

type NvdaTestIfRunning = unsafe extern "system" fn() -> u32;
type NvdaSpeakText = unsafe extern "system" fn(*const u16) -> u32;
type NvdaCancelSpeech = unsafe extern "system" fn() -> u32;

#[derive(Clone)]
pub struct NvdaController {
    client: Option<Arc<NvdaClient>>,
}

struct NvdaClient {
    _library: Library,
    test_if_running: NvdaTestIfRunning,
    speak_text: NvdaSpeakText,
    cancel_speech: NvdaCancelSpeech,
    braille_message: Option<NvdaSpeakText>,
}

impl NvdaController {
    #[cfg(test)]
    pub(super) fn silent() -> Self {
        Self { client: None }
    }

    pub fn new() -> Self {
        Self {
            client: Self::candidate_paths()
                .iter()
                .find_map(|path| NvdaClient::load_from_path(path))
                .map(Arc::new),
        }
    }

    pub fn is_available(&self) -> bool {
        self.running_client().is_some()
    }

    pub fn speak(&self, text: &str) {
        self.speak_with_priority(text, true);
    }

    pub fn speak_non_interrupting(&self, text: &str) {
        self.speak_with_priority(text, false);
    }

    pub fn braille_message(&self, text: &str) {
        let Some(send) = self.running_client().and_then(|client| client.braille_message) else {
            return;
        };
        let text: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
        unsafe { let _ = send(text.as_ptr()); }
    }

    fn running_client(&self) -> Option<&NvdaClient> {
        self.client
            .as_deref()
            .filter(|client| unsafe { (client.test_if_running)() == 0 })
    }

    fn speak_with_priority(&self, text: &str, interrupt: bool) {
        let Some(client) = self.running_client() else {
            return;
        };

        let wide_text: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
        unsafe {
            if interrupt {
                let _ = (client.cancel_speech)();
            }
            let _ = (client.speak_text)(wide_text.as_ptr());
        }
    }

    fn candidate_paths() -> Vec<PathBuf> {
        let mut paths = Vec::new();
        if let Ok(exe_path) = env::current_exe()
            && let Some(exe_dir) = exe_path.parent()
        {
            paths.push(exe_dir.join("nvdaControllerClient.dll"));
            paths.push(exe_dir.join("x64").join("nvdaControllerClient.dll"));
        }
        paths
    }
}

impl NvdaClient {
    fn load_from_path(dll_path: &Path) -> Option<Self> {
        if !dll_path.exists() {
            return None;
        }

        let library = unsafe { Library::new(dll_path) }.ok()?;
        let test_if_running: NvdaTestIfRunning =
            unsafe { *library.get(b"nvdaController_testIfRunning\0").ok()? };
        let speak_text: NvdaSpeakText =
            unsafe { *library.get(b"nvdaController_speakText\0").ok()? };
        let cancel_speech: NvdaCancelSpeech =
            unsafe { *library.get(b"nvdaController_cancelSpeech\0").ok()? };
        let braille_message = unsafe { library.get::<NvdaSpeakText>(b"nvdaController_brailleMessage\0") }
            .ok().map(|symbol| *symbol);

        Some(Self {
            _library: library,
            test_if_running,
            speak_text,
            cancel_speech,
            braille_message,
        })
    }
}
