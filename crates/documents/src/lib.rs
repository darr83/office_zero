//! Document files on disk.
//!
//! This is the layer the desktop shell calls: it takes paths, applies the
//! rules for which formats open, and reports problems in words a user can act
//! on. Parsing lives in `oz-opc` and `oz-ooxml`; safe writing in `oz-storage`.

use std::fs;
use std::io;
use std::path::Path;
use std::time::UNIX_EPOCH;

use oz_ooxml::{blank, inspect, DocumentKind, InspectError, PackageInfo};
use oz_opc::{OpcError, Package};
use oz_storage::atomic_write;
use serde::Serialize;

pub mod writer;

/// Largest file, on disk, that will be read into memory.
pub const MAX_FILE_SIZE: u64 = 1024 * 1024 * 1024;

/// Legacy binary formats, opened in future through the optional converter.
const CONVERTER_EXTENSIONS: &[&str] = &["doc", "dot", "xls", "xlt", "ppt", "pot", "pps"];
/// Formats on the roadmap that cannot be opened yet.
const PLANNED_EXTENSIONS: &[&str] = &[
    "odt", "ods", "odp", "rtf", "txt", "html", "htm", "csv", "tsv", "pdf",
];

/// A document file and what it contains.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FileInfo {
    pub path: String,
    pub name: String,
    /// Size on disk, in bytes.
    pub size: u64,
    /// Last modified time in milliseconds since the Unix epoch, when known.
    pub modified_ms: Option<u64>,
    pub info: PackageInfo,
}

/// Why a document operation failed. The codes match the interface's `EngineErrorCode`.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Serialize)]
#[serde(rename_all = "kebab-case")]
pub enum ErrorCode {
    NotFound,
    UnsupportedFormat,
    NeedsConverter,
    InvalidFile,
    TooLarge,
    Io,
}

/// An error with a message that is safe and useful to show as it is.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
pub struct DocumentError {
    pub code: ErrorCode,
    pub message: String,
}

impl DocumentError {
    pub(crate) fn new(code: ErrorCode, message: impl Into<String>) -> Self {
        DocumentError {
            code,
            message: message.into(),
        }
    }
}

impl std::fmt::Display for DocumentError {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        f.write_str(&self.message)
    }
}

impl std::error::Error for DocumentError {}

/// Opens a file far enough to say what it is and what it contains.
pub fn inspect_file(path: &Path) -> Result<FileInfo, DocumentError> {
    let name = display_name(path);
    let extension = extension_of(path);

    if CONVERTER_EXTENSIONS.contains(&extension.as_str()) {
        return Err(DocumentError::new(
            ErrorCode::NeedsConverter,
            format!(
                "{name} is in an older format. Opening .{extension} files needs the optional converter, which is not available yet."
            ),
        ));
    }
    if PLANNED_EXTENSIONS.contains(&extension.as_str()) {
        return Err(DocumentError::new(
            ErrorCode::UnsupportedFormat,
            format!("Office Zero cannot open .{extension} files yet, so {name} was not opened."),
        ));
    }

    let metadata = fs::metadata(path).map_err(|error| read_error(&name, &error))?;
    if metadata.is_dir() {
        return Err(DocumentError::new(
            ErrorCode::UnsupportedFormat,
            format!("{name} is a folder, not a document."),
        ));
    }
    if metadata.len() > MAX_FILE_SIZE {
        return Err(DocumentError::new(
            ErrorCode::TooLarge,
            format!("{name} is larger than 1 GB, which is more than Office Zero opens."),
        ));
    }

    let bytes = fs::read(path).map_err(|error| read_error(&name, &error))?;
    if bytes.starts_with(&OLE_SIGNATURE) {
        return Err(DocumentError::new(
            ErrorCode::UnsupportedFormat,
            format!("{name} is password-protected or in an older format, which Office Zero cannot open yet."),
        ));
    }
    let package = Package::from_bytes(&bytes).map_err(|error| package_error(&name, &error))?;
    let info = inspect(&package).map_err(|error| match error {
        InspectError::Package(inner) => package_error(&name, &inner),
        InspectError::NoMainDocument | InspectError::UnknownKind(_) => DocumentError::new(
            ErrorCode::UnsupportedFormat,
            format!("{name} is not a Word, Excel or PowerPoint file."),
        ),
    })?;

    Ok(FileInfo {
        path: path.to_string_lossy().into_owned(),
        name,
        size: metadata.len(),
        modified_ms: metadata
            .modified()
            .ok()
            .and_then(|time| time.duration_since(UNIX_EPOCH).ok())
            .map(|elapsed| elapsed.as_millis() as u64),
        info,
    })
}

/// Writes a new blank document of the given kind to `path`, replacing any file there.
pub fn create_blank(kind: DocumentKind, path: &Path) -> Result<FileInfo, DocumentError> {
    let name = display_name(path);
    let bytes = blank::create(kind)
        .and_then(|package| package.to_bytes())
        .map_err(|error| package_error(&name, &error))?;
    atomic_write(path, &bytes).map_err(|error| write_error(&name, &error))?;
    inspect_file(path)
}

/// Writes a byte-for-byte copy of `source` to `destination`.
///
/// The source is checked first, so a damaged file is reported rather than
/// copied. Saving a file over itself changes nothing.
pub fn save_copy(source: &Path, destination: &Path) -> Result<FileInfo, DocumentError> {
    inspect_file(source)?;
    if same_file(source, destination) {
        return inspect_file(source);
    }
    let source_name = display_name(source);
    let bytes = fs::read(source).map_err(|error| read_error(&source_name, &error))?;
    let destination_name = display_name(destination);
    atomic_write(destination, &bytes).map_err(|error| write_error(&destination_name, &error))?;
    inspect_file(destination)
}

fn same_file(a: &Path, b: &Path) -> bool {
    match (fs::canonicalize(a), fs::canonicalize(b)) {
        (Ok(a), Ok(b)) => a == b,
        _ => false,
    }
}

pub(crate) fn display_name(path: &Path) -> String {
    path.file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_else(|| path.to_string_lossy().into_owned())
}

fn extension_of(path: &Path) -> String {
    path.extension()
        .map(|extension| extension.to_string_lossy().to_ascii_lowercase())
        .unwrap_or_default()
}

pub(crate) fn read_error(name: &str, error: &io::Error) -> DocumentError {
    match error.kind() {
        io::ErrorKind::NotFound => DocumentError::new(
            ErrorCode::NotFound,
            format!("{name} could not be found. It may have been moved, renamed or deleted."),
        ),
        io::ErrorKind::PermissionDenied => DocumentError::new(
            ErrorCode::Io,
            format!("{name} could not be opened because you do not have permission to read it, or another program has it locked."),
        ),
        _ => DocumentError::new(
            ErrorCode::Io,
            format!("{name} could not be read. {error}"),
        ),
    }
}

pub(crate) fn write_error(name: &str, error: &io::Error) -> DocumentError {
    match error.kind() {
        io::ErrorKind::PermissionDenied => DocumentError::new(
            ErrorCode::Io,
            format!("{name} could not be saved because the folder or file is read-only, or another program has the file open."),
        ),
        io::ErrorKind::NotFound => DocumentError::new(
            ErrorCode::Io,
            format!("{name} could not be saved because its folder no longer exists."),
        ),
        _ => DocumentError::new(
            ErrorCode::Io,
            format!("{name} could not be saved. {error}"),
        ),
    }
}

pub(crate) fn package_error(name: &str, error: &OpcError) -> DocumentError {
    match error {
        OpcError::TooManyEntries { .. }
        | OpcError::PartTooLarge { .. }
        | OpcError::PackageTooLarge { .. }
        | OpcError::SuspiciousCompression { .. } => DocumentError::new(
            ErrorCode::TooLarge,
            format!("{name} was not opened because it expands to more than Office Zero's safety limits allow."),
        ),
        OpcError::Encrypted(_) => DocumentError::new(
            ErrorCode::UnsupportedFormat,
            format!("{name} is password-protected, which Office Zero cannot open yet."),
        ),
        OpcError::Io(inner) => read_error(name, inner),
        _ => DocumentError::new(
            ErrorCode::InvalidFile,
            format!("{name} is damaged or is not a Word, Excel or PowerPoint file, so it was not opened."),
        ),
    }
}

/// The first bytes of an OLE compound file. A password-protected .docx, .xlsx
/// or .pptx is one of these rather than a zip.
const OLE_SIGNATURE: [u8; 8] = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

#[cfg(test)]
mod tests {
    use super::*;

    fn dir() -> tempfile::TempDir {
        tempfile::tempdir().expect("tempdir")
    }

    #[test]
    fn creates_each_kind_and_reads_it_back() {
        let dir = dir();
        for (kind, file) in [
            (DocumentKind::Writer, "Document 1.docx"),
            (DocumentKind::Sheets, "Spreadsheet 1.xlsx"),
            (DocumentKind::Slides, "Presentation 1.pptx"),
        ] {
            let path = dir.path().join(file);
            let created = create_blank(kind, &path).expect("creates");
            assert_eq!(created.info.kind, kind);
            assert_eq!(created.name, file);
            assert!(created.size > 0);
            assert!(created.modified_ms.is_some());
            assert_eq!(inspect_file(&path).expect("inspects"), created);
        }
    }

    #[test]
    fn save_copy_is_byte_for_byte() {
        let dir = dir();
        let source = dir.path().join("a.docx");
        let copy = dir.path().join("b.docx");
        create_blank(DocumentKind::Writer, &source).expect("creates");
        let info = save_copy(&source, &copy).expect("copies");
        assert_eq!(info.name, "b.docx");
        assert_eq!(
            fs::read(&source).expect("reads"),
            fs::read(&copy).expect("reads")
        );
    }

    #[test]
    fn saving_over_itself_changes_nothing() {
        let dir = dir();
        let source = dir.path().join("a.xlsx");
        create_blank(DocumentKind::Sheets, &source).expect("creates");
        let before = fs::read(&source).expect("reads");
        save_copy(&source, &source).expect("no-op");
        assert_eq!(before, fs::read(&source).expect("reads"));
    }

    #[test]
    fn a_damaged_source_is_never_copied() {
        let dir = dir();
        let source = dir.path().join("broken.docx");
        let copy = dir.path().join("copy.docx");
        fs::write(&source, b"this is not a zip").expect("writes");
        let error = save_copy(&source, &copy).expect_err("refuses");
        assert_eq!(error.code, ErrorCode::InvalidFile);
        assert!(!copy.exists());
    }

    #[test]
    fn explains_each_kind_of_failure() {
        let dir = dir();
        let code = |name: &str| {
            inspect_file(&dir.path().join(name))
                .expect_err("fails")
                .code
        };
        assert_eq!(code("missing.docx"), ErrorCode::NotFound);
        assert_eq!(code("old.DOC"), ErrorCode::NeedsConverter);
        assert_eq!(code("notes.odt"), ErrorCode::UnsupportedFormat);

        fs::write(dir.path().join("fake.pptx"), b"hello").expect("writes");
        assert_eq!(code("fake.pptx"), ErrorCode::InvalidFile);

        let mut ole = OLE_SIGNATURE.to_vec();
        ole.extend_from_slice(&[0; 64]);
        fs::write(dir.path().join("locked.docx"), ole).expect("writes");
        assert_eq!(code("locked.docx"), ErrorCode::UnsupportedFormat);

        fs::create_dir(dir.path().join("folder.docx")).expect("mkdir");
        assert_eq!(code("folder.docx"), ErrorCode::UnsupportedFormat);
    }

    #[test]
    fn messages_name_the_file_and_never_show_raw_internals() {
        let dir = dir();
        fs::write(dir.path().join("fake.xlsx"), b"hello").expect("writes");
        let error = inspect_file(&dir.path().join("fake.xlsx")).expect_err("fails");
        assert!(error.message.starts_with("fake.xlsx"));
        assert!(!error.message.contains("zip"));
        assert!(!error.message.contains(&*dir.path().to_string_lossy()));
    }

    #[test]
    fn a_wrong_extension_does_not_fool_it() {
        let dir = dir();
        let path = dir.path().join("really-a-workbook.docx");
        let bytes = blank::workbook()
            .and_then(|package| package.to_bytes())
            .expect("creates");
        fs::write(&path, bytes).expect("writes");
        assert_eq!(
            inspect_file(&path).expect("inspects").info.kind,
            DocumentKind::Sheets
        );
    }

    #[test]
    fn errors_serialise_with_the_codes_the_interface_expects() {
        let error = DocumentError::new(ErrorCode::NeedsConverter, "m");
        let json = serde_json::to_value(&error).expect("serialises");
        assert_eq!(json["code"], "needs-converter");
        assert_eq!(json["message"], "m");
    }
}
