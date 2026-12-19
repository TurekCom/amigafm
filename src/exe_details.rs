use std::ffi::c_void;
use std::fs::{File, OpenOptions};
use std::io::{self, Seek};
use std::os::windows::fs::OpenOptionsExt;
use std::os::windows::io::AsRawHandle;
use std::path::Path;
use std::ptr::{null, null_mut};
use std::sync::atomic::{AtomicBool, Ordering};

use windows_sys::Win32::Foundation::{
    CERT_E_CHAINING, CERT_E_EXPIRED, CERT_E_REVOKED, CERT_E_UNTRUSTEDROOT, CRYPT_E_NOT_FOUND,
    ERROR_NO_MORE_ITEMS, ERROR_NOT_FOUND, GetLastError, HANDLE, INVALID_HANDLE_VALUE, SetLastError,
    TRUST_E_BAD_DIGEST, TRUST_E_EXPLICIT_DISTRUST, TRUST_E_NOSIGNATURE,
    TRUST_E_SUBJECT_NOT_TRUSTED,
};
use windows_sys::Win32::Globalization::GetUserDefaultUILanguage;
use windows_sys::Win32::Security::Cryptography::{
    CERT_NAME_SIMPLE_DISPLAY_TYPE,
    Catalog::{
        CATALOG_INFO, CryptCATAdminAcquireContext2, CryptCATAdminCalcHashFromFileHandle2,
        CryptCATAdminEnumCatalogFromHash, CryptCATAdminReleaseCatalogContext,
        CryptCATAdminReleaseContext, CryptCATCatalogInfoFromContext,
    },
    CertGetNameStringW,
};
use windows_sys::Win32::Security::WinTrust::{
    DRIVER_ACTION_VERIFY, WINTRUST_ACTION_GENERIC_VERIFY_V2, WINTRUST_CATALOG_INFO, WINTRUST_DATA,
    WINTRUST_DATA_0, WINTRUST_FILE_INFO, WTD_CACHE_ONLY_URL_RETRIEVAL, WTD_CHOICE_CATALOG,
    WTD_CHOICE_FILE, WTD_DISABLE_MD2_MD4, WTD_REVOCATION_CHECK_NONE, WTD_REVOKE_NONE,
    WTD_STATEACTION_CLOSE, WTD_STATEACTION_VERIFY, WTD_UI_NONE, WTHelperGetProvCertFromChain,
    WTHelperGetProvSignerFromChain, WTHelperProvDataFromStateData, WinVerifyTrust,
};
use windows_sys::Win32::Storage::FileSystem::{
    FILE_FLAG_OPEN_NO_RECALL, FILE_SHARE_READ, GetFileVersionInfoSizeW, GetFileVersionInfoW,
    VerQueryValueW,
};

use super::{path_wide, wide};

pub(super) fn is_executable(path: &Path) -> bool {
    path.extension()
        .is_some_and(|extension| extension.eq_ignore_ascii_case("exe"))
}

pub(super) fn inspect(path: &Path, cancelled: &AtomicBool) -> String {
    // Keep a read handle without write/delete sharing while reading the version and signature.
    let Ok(mut file) = OpenOptions::new()
        .read(true)
        .share_mode(FILE_SHARE_READ)
        .custom_flags(FILE_FLAG_OPEN_NO_RECALL)
        .open(path)
    else {
        return "Odczyt metadanych i podpisu pliku jest teraz niedostępny.".into();
    };
    let path = path_wide(path);
    let company = company_name(&path);
    if cancelled.load(Ordering::Relaxed) {
        return String::new();
    }
    let mut embedded = WINTRUST_FILE_INFO {
        cbStruct: size_of::<WINTRUST_FILE_INFO>() as u32,
        pcwszFilePath: path.as_ptr(),
        hFile: file.as_raw_handle(),
        pgKnownSubject: null_mut(),
    };
    let result = verify(
        WTD_CHOICE_FILE,
        WINTRUST_DATA_0 {
            pFile: &mut embedded,
        },
    );
    let signature = if result.status == TRUST_E_NOSIGNATURE {
        match catalog_signature(&path, &mut file, cancelled) {
            Ok(Some(result)) => signed_label("Podpis katalogowy Windows", result),
            Ok(None) => "Brak podpisu Authenticode.".into(),
            Err(_) => "Nie udało się sprawdzić podpisu w katalogach Windows.".into(),
        }
    } else if result.status == 0
        || result.signer.is_some()
        || signature_problem(result.status).is_some()
    {
        signed_label("Podpis osadzony", result)
    } else {
        "Nie udało się sprawdzić podpisu Authenticode.".into()
    };
    if let Some(company) = company {
        format!("Firma w metadanych pliku, {company}. {signature}")
    } else {
        signature
    }
}

struct TrustResult {
    status: i32,
    signer: Option<String>,
}

fn signature_problem(status: i32) -> Option<&'static str> {
    match status {
        TRUST_E_BAD_DIGEST => {
            Some("Podpis nieprawidłowy. Zawartość pliku różni się od podpisanej.")
        }
        TRUST_E_EXPLICIT_DISTRUST => Some("Windows jawnie odrzuca zaufanie do podpisu."),
        CERT_E_UNTRUSTEDROOT | CERT_E_CHAINING | TRUST_E_SUBJECT_NOT_TRUSTED => {
            Some("Windows nie potwierdził zaufania do podpisu na podstawie lokalnych danych.")
        }
        CERT_E_REVOKED => Some("Certyfikat podpisu został unieważniony."),
        CERT_E_EXPIRED => Some("Certyfikat podpisu wygasł albo jest jeszcze nieważny."),
        _ => None,
    }
}

fn signed_label(kind: &str, result: TrustResult) -> String {
    let status = if result.status == 0 {
        "Podpis prawidłowy według lokalnych danych Windows."
    } else {
        signature_problem(result.status).unwrap_or("Nie udało się potwierdzić podpisu.")
    };
    let signer = result
        .signer
        .map_or_else(String::new, |name| format!(" Podpisujący, {name}."));
    format!("{kind}.{signer} {status}")
}

fn verify(choice: u32, target: WINTRUST_DATA_0) -> TrustResult {
    let mut policy = WINTRUST_ACTION_GENERIC_VERIFY_V2;
    let mut data = WINTRUST_DATA {
        cbStruct: size_of::<WINTRUST_DATA>() as u32,
        pPolicyCallbackData: null_mut(),
        pSIPClientData: null_mut(),
        dwUIChoice: WTD_UI_NONE,
        fdwRevocationChecks: WTD_REVOKE_NONE,
        dwUnionChoice: choice,
        Anonymous: target,
        dwStateAction: WTD_STATEACTION_VERIFY,
        hWVTStateData: null_mut(),
        pwszURLReference: null_mut(),
        dwProvFlags: WTD_CACHE_ONLY_URL_RETRIEVAL | WTD_REVOCATION_CHECK_NONE | WTD_DISABLE_MD2_MD4,
        dwUIContext: 0,
        pSignatureSettings: null_mut(),
    };
    unsafe {
        let status = WinVerifyTrust(
            INVALID_HANDLE_VALUE,
            &mut policy,
            (&mut data as *mut WINTRUST_DATA).cast(),
        );
        let signer = signer_name(data.hWVTStateData);
        if !data.hWVTStateData.is_null() {
            data.dwStateAction = WTD_STATEACTION_CLOSE;
            WinVerifyTrust(
                INVALID_HANDLE_VALUE,
                &mut policy,
                (&mut data as *mut WINTRUST_DATA).cast(),
            );
        }
        TrustResult { status, signer }
    }
}

unsafe fn signer_name(state: HANDLE) -> Option<String> {
    if state.is_null() {
        return None;
    }
    let provider = WTHelperProvDataFromStateData(state).as_mut()?;
    let signer = WTHelperGetProvSignerFromChain(provider, 0, 0, 0).as_mut()?;
    let cert = WTHelperGetProvCertFromChain(signer, 0).as_ref()?.pCert;
    if cert.is_null() {
        return None;
    }
    let mut text = [0; 1024];
    let length = CertGetNameStringW(
        cert,
        CERT_NAME_SIMPLE_DISPLAY_TYPE,
        0,
        null(),
        text.as_mut_ptr(),
        text.len() as u32,
    );
    if length <= 1 || length as usize >= text.len() {
        return None;
    }
    readable_name(&text[..length as usize])
}

fn catalog_signature(
    path: &[u16],
    file: &mut File,
    cancelled: &AtomicBool,
) -> io::Result<Option<TrustResult>> {
    let mut failed = None;
    let mut lookup_error = None;
    for algorithm in ["SHA256", "SHA1"] {
        if cancelled.load(Ordering::Relaxed) {
            return Ok(None);
        }
        match lookup_catalogs(path, file, algorithm, cancelled) {
            Ok(Some(result)) if result.status == 0 => return Ok(Some(result)),
            Ok(Some(result)) => {
                failed.get_or_insert(result);
            }
            Ok(None) => {}
            Err(error) => {
                lookup_error.get_or_insert(error);
            }
        }
    }
    match (failed, lookup_error) {
        (None, Some(error)) => Err(error),
        (result, _) => Ok(result),
    }
}

struct CatalogLookup {
    admin: isize,
    current: isize,
}

impl Drop for CatalogLookup {
    fn drop(&mut self) {
        unsafe {
            if self.current != 0 {
                CryptCATAdminReleaseCatalogContext(self.admin, self.current, 0);
            }
            CryptCATAdminReleaseContext(self.admin, 0);
        }
    }
}

fn lookup_catalogs(
    path: &[u16],
    file: &mut File,
    algorithm: &str,
    cancelled: &AtomicBool,
) -> io::Result<Option<TrustResult>> {
    let mut admin = 0;
    if unsafe {
        CryptCATAdminAcquireContext2(
            &mut admin,
            &DRIVER_ACTION_VERIFY,
            wide(algorithm).as_ptr(),
            null(),
            0,
        )
    } == 0
    {
        return Err(io::Error::last_os_error());
    }
    let mut lookup = CatalogLookup { admin, current: 0 };
    file.rewind()?;
    let handle = file.as_raw_handle();
    let mut hash = [0u8; 64];
    let mut bytes = hash.len() as u32;
    if unsafe {
        CryptCATAdminCalcHashFromFileHandle2(admin, handle, &mut bytes, hash.as_mut_ptr(), 0)
    } == 0
    {
        return Err(io::Error::last_os_error());
    }
    if bytes == 0 || bytes as usize > hash.len() {
        return Err(io::Error::other(
            "Windows zwrócił nieprawidłowy rozmiar skrótu pliku.",
        ));
    }
    let tag = wide(
        &hash[..bytes as usize]
            .iter()
            .map(|byte| format!("{byte:02X}"))
            .collect::<String>(),
    );
    let mut failed = None;
    while !cancelled.load(Ordering::Relaxed) {
        // Advancing the enumeration consumes the preceding catalog handle.
        let mut previous = lookup.current;
        let context = if previous == 0 {
            null_mut()
        } else {
            &mut previous
        };
        unsafe { SetLastError(0) };
        lookup.current =
            unsafe { CryptCATAdminEnumCatalogFromHash(admin, hash.as_ptr(), bytes, 0, context) };
        if lookup.current == 0 {
            let error = unsafe { GetLastError() };
            if failed.is_none()
                && !matches!(error, 0 | ERROR_NOT_FOUND | ERROR_NO_MORE_ITEMS)
                && error != CRYPT_E_NOT_FOUND as u32
            {
                return Err(io::Error::from_raw_os_error(error as i32));
            }
            break;
        }
        let mut catalog = CATALOG_INFO {
            cbStruct: size_of::<CATALOG_INFO>() as u32,
            wszCatalogFile: [0; 260],
        };
        if unsafe { CryptCATCatalogInfoFromContext(lookup.current, &mut catalog, 0) } == 0 {
            return Err(io::Error::last_os_error());
        }
        file.rewind()?;
        let mut member = WINTRUST_CATALOG_INFO {
            cbStruct: size_of::<WINTRUST_CATALOG_INFO>() as u32,
            dwCatalogVersion: 0,
            pcwszCatalogFilePath: catalog.wszCatalogFile.as_ptr(),
            pcwszMemberTag: tag.as_ptr(),
            pcwszMemberFilePath: path.as_ptr(),
            hMemberFile: handle,
            pbCalculatedFileHash: hash.as_mut_ptr(),
            cbCalculatedFileHash: bytes,
            pcCatalogContext: null_mut(),
            hCatAdmin: admin,
        };
        let result = verify(
            WTD_CHOICE_CATALOG,
            WINTRUST_DATA_0 {
                pCatalog: &mut member,
            },
        );
        if result.status == 0 {
            return Ok(Some(result));
        }
        failed.get_or_insert(result);
    }
    Ok(failed)
}

fn version_info(path: &[u16]) -> Option<Vec<u32>> {
    let bytes = unsafe { GetFileVersionInfoSizeW(path.as_ptr(), null_mut()) };
    if bytes == 0 || bytes > 1024 * 1024 {
        return None;
    }
    let mut storage = vec![0u32; (bytes as usize).div_ceil(size_of::<u32>())];
    if unsafe { GetFileVersionInfoW(path.as_ptr(), 0, bytes, storage.as_mut_ptr().cast()) } == 0 {
        return None;
    }
    Some(storage)
}

pub(super) fn verified_bass_version(path: &Path, file: &File, name: &str) -> Option<u64> {
    let path = path_wide(path);
    let mut embedded = WINTRUST_FILE_INFO {
        cbStruct: size_of::<WINTRUST_FILE_INFO>() as u32,
        pcwszFilePath: path.as_ptr(),
        hFile: file.as_raw_handle(),
        pgKnownSubject: null_mut(),
    };
    let result = verify(WTD_CHOICE_FILE, WINTRUST_DATA_0 { pFile: &mut embedded });
    if result.status != 0 || result.signer.as_deref() != Some("Un4seen Developments Ltd") {
        return None;
    }
    let storage = version_info(&path)?;
    if !version_string(&storage, "FileDescription")?.eq_ignore_ascii_case(name) {
        return None;
    }
    // VS_FIXEDFILEINFO stores the version as two DWORDs, high word first.
    let fields = version_words(&storage, r"\", true)?;
    let [0x04bd, 0xfeef, _, _, 4, 2, build, patch, ..] = fields else { return None };
    Some((2u64 << 48) | (4u64 << 32) | (u64::from(*patch) << 16) | u64::from(*build))
}

fn company_name(path: &[u16]) -> Option<String> {
    version_string(&version_info(path)?, "CompanyName")
}

fn version_string(storage: &[u32], field: &str) -> Option<String> {
    let locale = unsafe { GetUserDefaultUILanguage() };
    let mut translations: Vec<_> = version_words(storage, r"\VarFileInfo\Translation", true)
        .unwrap_or_default()
        .chunks_exact(2)
        .map(|pair| (pair[0], pair[1]))
        .collect();
    translations.sort_by_key(|&(lang, _)| lang != locale);
    translations
        .into_iter()
        .chain([(0x0409, 0x04b0), (0x0409, 0x04e4)])
        .find_map(|(lang, page)| {
            let key = format!(r"\StringFileInfo\{lang:04X}{page:04X}\{field}");
            readable_name(version_words(storage, &key, false)?)
        })
}

fn version_words<'a>(block: &'a [u32], key: &str, byte_length: bool) -> Option<&'a [u16]> {
    let mut value: *mut c_void = null_mut();
    let mut length = 0;
    if unsafe {
        VerQueryValueW(
            block.as_ptr().cast(),
            wide(key).as_ptr(),
            &mut value,
            &mut length,
        )
    } == 0
    {
        return None;
    }
    let start = (value as usize).checked_sub(block.as_ptr() as usize)?;
    let words = if byte_length {
        length as usize / size_of::<u16>()
    } else {
        length as usize
    };
    let end = start.checked_add(words.checked_mul(size_of::<u16>())?)?;
    if start % align_of::<u16>() != 0 || end > size_of_val(block) {
        return None;
    }
    // The returned range is aligned and belongs to the live version buffer.
    Some(unsafe { std::slice::from_raw_parts(value.cast::<u16>(), words) })
}

fn readable_name(text: &[u16]) -> Option<String> {
    let end = text
        .iter()
        .position(|&unit| unit == 0)
        .unwrap_or(text.len());
    let name = String::from_utf16_lossy(&text[..end]);
    let name = name.split_whitespace().collect::<Vec<_>>().join(" ");
    let name: String = name
        .chars()
        .filter(|ch| {
            !ch.is_control() && !matches!(ch, '\u{202a}'..='\u{202e}' | '\u{2066}'..='\u{2069}')
        })
        .take(180)
        .collect();
    (!name.trim().is_empty()).then_some(name)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn signature_result_keeps_the_signer_and_status_separate() {
        let invalid = TrustResult {
            status: TRUST_E_BAD_DIGEST,
            signer: Some("Wydawca próbny".into()),
        };
        assert_eq!(
            signed_label("Podpis osadzony", invalid),
            "Podpis osadzony. Podpisujący, Wydawca próbny. Podpis nieprawidłowy. Zawartość pliku różni się od podpisanej."
        );
        let trusted = TrustResult {
            status: 0,
            signer: None,
        };
        assert_eq!(
            signed_label("Podpis katalogowy Windows", trusted),
            "Podpis katalogowy Windows. Podpis prawidłowy według lokalnych danych Windows."
        );
    }

    #[test]
    fn metadata_names_are_plain_text_with_a_pronounceable_length() {
        let text = " Przykład\tSp.\u{202e} z o.o.\0ignoruj resztę"
            .encode_utf16()
            .collect::<Vec<_>>();
        assert_eq!(readable_name(&text).as_deref(), Some("Przykład Sp. z o.o."));
        assert!(readable_name(&[0x202e, 0x2068, 0]).is_none());
        assert_eq!(readable_name(&[u16::from(b'x'); 512]).unwrap().len(), 180);
    }
}
