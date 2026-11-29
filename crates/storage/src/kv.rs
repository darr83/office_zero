use std::fs;
use std::io;
use std::path::{Path, PathBuf};

use thiserror::Error;

use crate::atomic_write;

#[derive(Debug, Error)]
pub enum KvError {
    #[error("`{0}` is not a valid storage key")]
    InvalidKey(String),
    #[error(transparent)]
    Io(#[from] io::Error),
}

/// A folder of small text values, one file per key, each written atomically.
///
/// Used for preferences, the recent-files list and session recovery state.
/// Keys are restricted to lower-case letters, digits, `-` and `.` so a key can
/// never name a path outside the folder.
#[derive(Debug, Clone)]
pub struct KvStore {
    folder: PathBuf,
}

const EXTENSION: &str = "json";

impl KvStore {
    pub fn new(folder: impl Into<PathBuf>) -> Self {
        KvStore {
            folder: folder.into(),
        }
    }

    pub fn folder(&self) -> &Path {
        &self.folder
    }

    pub fn read(&self, key: &str) -> Result<Option<String>, KvError> {
        match fs::read_to_string(self.path_of(key)?) {
            Ok(value) => Ok(Some(value)),
            Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(None),
            Err(error) => Err(error.into()),
        }
    }

    pub fn write(&self, key: &str, value: &str) -> Result<(), KvError> {
        let path = self.path_of(key)?;
        fs::create_dir_all(&self.folder)?;
        atomic_write(&path, value.as_bytes())?;
        Ok(())
    }

    pub fn remove(&self, key: &str) -> Result<(), KvError> {
        match fs::remove_file(self.path_of(key)?) {
            Ok(()) => Ok(()),
            Err(error) if error.kind() == io::ErrorKind::NotFound => Ok(()),
            Err(error) => Err(error.into()),
        }
    }

    /// Keys that start with `prefix`, sorted.
    pub fn list(&self, prefix: &str) -> Result<Vec<String>, KvError> {
        if !prefix.is_empty() {
            check_key(prefix)?;
        }
        let entries = match fs::read_dir(&self.folder) {
            Ok(entries) => entries,
            Err(error) if error.kind() == io::ErrorKind::NotFound => return Ok(Vec::new()),
            Err(error) => return Err(error.into()),
        };
        let mut keys = Vec::new();
        for entry in entries {
            let path = entry?.path();
            if path.extension().and_then(|e| e.to_str()) != Some(EXTENSION) {
                continue;
            }
            if let Some(key) = path.file_stem().and_then(|s| s.to_str()) {
                if key.starts_with(prefix) && check_key(key).is_ok() {
                    keys.push(key.to_string());
                }
            }
        }
        keys.sort();
        Ok(keys)
    }

    fn path_of(&self, key: &str) -> Result<PathBuf, KvError> {
        check_key(key)?;
        Ok(self.folder.join(format!("{key}.{EXTENSION}")))
    }
}

fn check_key(key: &str) -> Result<(), KvError> {
    let valid = !key.is_empty()
        && key.len() <= 64
        && !key.starts_with('.')
        && !key.contains("..")
        && key
            .bytes()
            .all(|b| b.is_ascii_lowercase() || b.is_ascii_digit() || b == b'-' || b == b'.');
    if valid {
        Ok(())
    } else {
        Err(KvError::InvalidKey(key.to_string()))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn values_round_trip_and_can_be_removed() {
        let dir = tempfile::tempdir().expect("tempdir");
        let store = KvStore::new(dir.path().join("state"));
        assert_eq!(store.read("preferences").expect("reads"), None);
        store
            .write("preferences", "{\"theme\":\"dark\"}")
            .expect("writes");
        assert_eq!(
            store.read("preferences").expect("reads").as_deref(),
            Some("{\"theme\":\"dark\"}")
        );
        store.remove("preferences").expect("removes");
        store.remove("preferences").expect("removing twice is fine");
        assert_eq!(store.read("preferences").expect("reads"), None);
    }

    #[test]
    fn list_filters_by_prefix() {
        let dir = tempfile::tempdir().expect("tempdir");
        let store = KvStore::new(dir.path());
        for key in ["session.main", "session.doc-2", "recent"] {
            store.write(key, "{}").expect("writes");
        }
        assert_eq!(
            store.list("session.").expect("lists"),
            vec!["session.doc-2", "session.main"]
        );
        assert_eq!(store.list("").expect("lists").len(), 3);
        assert!(KvStore::new(dir.path().join("missing"))
            .list("")
            .expect("lists")
            .is_empty());
    }

    #[test]
    fn keys_cannot_escape_the_folder() {
        let dir = tempfile::tempdir().expect("tempdir");
        let store = KvStore::new(dir.path());
        for key in ["../secret", "a/b", "A", "", ".hidden", "a..b", "c:\\x"] {
            assert!(
                matches!(store.write(key, "x"), Err(KvError::InvalidKey(_))),
                "{key} should be refused"
            );
        }
    }
}
