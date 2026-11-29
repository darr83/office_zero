//! Working out which files the app was asked to open.

use std::path::{Path, PathBuf};

/// Picks the file paths out of a command line.
///
/// `args` is everything after the program name. Options (anything starting
/// with `-`) are ignored, relative paths are resolved against `cwd`, and
/// duplicates are dropped. Whether each file can really be opened is decided
/// later, when the interface asks the document core to inspect it.
pub fn paths_from_args<I, S>(args: I, cwd: &Path) -> Vec<String>
where
    I: IntoIterator<Item = S>,
    S: AsRef<str>,
{
    let mut paths: Vec<String> = Vec::new();
    for arg in args {
        let arg = arg.as_ref();
        if arg.is_empty() || arg.starts_with('-') {
            continue;
        }
        let path = PathBuf::from(arg);
        let absolute = if path.is_absolute() {
            path
        } else {
            cwd.join(path)
        };
        let text = absolute.to_string_lossy().into_owned();
        if !paths.contains(&text) {
            paths.push(text);
        }
    }
    paths
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_files_and_skips_options() {
        let cwd = std::env::temp_dir();
        let absolute = cwd.join("Budget 2026.xlsx").to_string_lossy().into_owned();
        let found = paths_from_args(["--flag", "", absolute.as_str(), "-x"], &cwd);
        assert_eq!(found, vec![absolute]);
    }

    #[test]
    fn resolves_relative_paths_and_drops_duplicates() {
        let cwd = std::env::temp_dir();
        let expected = cwd.join("notes.docx").to_string_lossy().into_owned();
        let found = paths_from_args(["notes.docx", "notes.docx"], &cwd);
        assert_eq!(found, vec![expected]);
    }
}
