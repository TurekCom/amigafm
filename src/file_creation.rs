use std::os::windows::{ffi::OsStrExt, io::{AsRawHandle, FromRawHandle}};
use std::{ffi::OsStr, fs, io, mem::size_of, path::Path, ptr::{null, null_mut}};

use windows_sys::Wdk::Foundation::OBJECT_ATTRIBUTES;
use windows_sys::Wdk::Storage::FileSystem::{
    FILE_CREATE, FILE_DIRECTORY_FILE, FILE_NON_DIRECTORY_FILE, FILE_SYNCHRONOUS_IO_NONALERT, NtCreateFile,
};
use windows_sys::Win32::Foundation::{RtlNtStatusToDosError, UNICODE_STRING};
use windows_sys::Win32::Storage::FileSystem::{FILE_ATTRIBUTE_NORMAL, FILE_READ_ATTRIBUTES, FILE_SHARE_READ, SYNCHRONIZE};
use windows_sys::Win32::System::Kernel::OBJ_CASE_INSENSITIVE;
use windows_sys::Win32::System::WindowsProgramming::FILE_CREATED;

use super::file_undo::{CopyStep, CreatedStep, UndoStep};
use super::transfer_io::{LocalPathState, open_undo_parent};

#[derive(Clone, Copy)]
pub(super) enum Item {
    Folder,
    TextFile,
}

pub(super) fn create(path: &Path, item: Item) -> io::Result<Option<UndoStep>> {
    if let Some((parent, name)) = path.parent().zip(path.file_name())
        && name.to_str().is_some_and(|name| super::file_apps::validate_filename(name).is_ok())
        && let Some(parent_state) = CopyStep::capture_parent(path)
    {
        match open_undo_parent(parent, &parent_state) {
            Ok(parent) => match create_at(&parent, name, item) {
                Ok(handle) => {
                    let state = handle.as_ref().and_then(|file| LocalPathState::read_handle(file).ok());
                    return Ok(state.filter(LocalPathState::supports_undo)
                        .map(|state| UndoStep::Created(CreatedStep::new(path.to_path_buf(), parent_state, state))));
                }
                Err(error) if error.kind() == io::ErrorKind::AlreadyExists => return Err(error),
                Err(_) => {}
            },
            Err(error) if error.raw_os_error().is_none() => return Err(error),
            Err(_) => {}
        }
    }

    // On filesystems without stable handles, preserve ordinary creation and leave no undo entry.
    match item {
        Item::Folder => fs::create_dir(path)?,
        Item::TextFile => { fs::OpenOptions::new().write(true).create_new(true).open(path)?; }
    }
    Ok(None)
}

fn create_at(parent: &fs::File, name: &OsStr, item: Item) -> io::Result<Option<fs::File>> {
    let mut name: Vec<_> = name.encode_wide().collect();
    let byte_length = u16::try_from(name.len() * size_of::<u16>())
        .map_err(|_| io::Error::new(io::ErrorKind::InvalidInput, "Zbyt długa nazwa"))?;
    let name = UNICODE_STRING { Length: byte_length, MaximumLength: byte_length, Buffer: name.as_mut_ptr() };
    let attributes = OBJECT_ATTRIBUTES {
        Length: size_of::<OBJECT_ATTRIBUTES>() as u32,
        RootDirectory: parent.as_raw_handle(),
        ObjectName: &name,
        Attributes: OBJ_CASE_INSENSITIVE as u32,
        SecurityDescriptor: null(),
        SecurityQualityOfService: null(),
    };
    let entry_type = match item {
        Item::Folder => FILE_DIRECTORY_FILE,
        Item::TextFile => FILE_NON_DIRECTORY_FILE,
    };
    // FILE_CREATE and the returned handle bind the undo entry to the object we created,
    // even if another process replaces the path as soon as the handle is closed.
    let mut result = unsafe { std::mem::zeroed() };
    let mut handle = null_mut();
    let status = unsafe {
        NtCreateFile(&mut handle, FILE_READ_ATTRIBUTES | SYNCHRONIZE, &attributes, &mut result,
            null(), FILE_ATTRIBUTE_NORMAL, FILE_SHARE_READ, FILE_CREATE,
            entry_type | FILE_SYNCHRONOUS_IO_NONALERT, null(), 0)
    };
    if status < 0 {
        return Err(io::Error::from_raw_os_error(unsafe { RtlNtStatusToDosError(status) } as i32));
    }
    if handle.is_null() {
        return Ok(None);
    }
    let file = unsafe { fs::File::from_raw_handle(handle) };
    Ok((result.Information == FILE_CREATED as usize).then_some(file))
}
