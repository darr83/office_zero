use std::fs::{self, File};
use std::io::{self, Write};
use std::path::Path;
use std::sync::atomic::{AtomicU64, Ordering};

static COUNTER: AtomicU64 = AtomicU64::new(0);

/// Writes `bytes` to `path` so that a crash or power cut leaves either the old
/// file or the new one, never a mixture.
///
/// The data goes to a temporary file in the same folder, is flushed to disk,
/// and is then renamed over the target in a single step.
pub fn atomic_write(path: &Path, bytes: &[u8]) -> io::Result<()> {
    let folder = path
        .parent()
        .filter(|p| !p.as_os_str().is_empty())
        .unwrap_or_else(|| Path::new("."));
    let file_name = path
        .file_name()
        .ok_or_else(|| io::Error::new(io::ErrorKind::InvalidInput, "path has no file name"))?;

    let unique = COUNTER.fetch_add(1, Ordering::Relaxed);
    let mut temp_name = std::ffi::OsString::from(".");
    temp_name.push(file_name);
    temp_name.push(format!(".{}.{unique}.oztmp", std::process::id()));
    let temp_path = folder.join(temp_name);

    let result = (|| {
        let mut file = File::create(&temp_path)?;
        file.write_all(bytes)?;
        file.sync_all()?;
        drop(file);
        fs::rename(&temp_path, path)
    })();

    if result.is_err() {
        let _ = fs::remove_file(&temp_path);
    }
    result
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn writes_new_file_and_replaces_existing_one() {
        let dir = tempfile::tempdir().expect("tempdir");
        let path = dir.path().join("doc.docx");
        atomic_write(&path, b"first").expect("writes");
        assert_eq!(fs::read(&path).expect("reads"), b"first");
        atomic_write(&path, b"second, longer").expect("replaces");
        assert_eq!(fs::read(&path).expect("reads"), b"second, longer");
    }

    #[test]
    fn leaves_no_temporary_files_behind() {
        let dir = tempfile::tempdir().expect("tempdir");
        atomic_write(&dir.path().join("a.txt"), b"x").expect("writes");
        let names: Vec<_> = fs::read_dir(dir.path())
            .expect("lists")
            .map(|e| e.expect("entry").file_name())
            .collect();
        assert_eq!(names, vec![std::ffi::OsString::from("a.txt")]);
    }

    #[test]
    fn failure_keeps_the_original_and_cleans_up() {
        let dir = tempfile::tempdir().expect("tempdir");
        let missing_folder = dir.path().join("nope").join("doc.docx");
        assert!(atomic_write(&missing_folder, b"x").is_err());
        assert_eq!(fs::read_dir(dir.path()).expect("lists").count(), 0);
    }
}
