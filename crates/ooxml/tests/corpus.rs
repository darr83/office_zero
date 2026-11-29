//! The compatibility corpus runner.
//!
//! For every file listed in `tests/corpus/manifest.json` this opens the
//! package, checks it is identified as the application the manifest says,
//! writes it back untouched and reads that back. Every part must come through
//! with the same name, in the same order, with the same bytes and the same
//! compression. That is the lossless round-trip rule, enforced on real files.
//!
//! Later phases add to this: a scripted edit followed by a comparison of
//! rendered pages, and for spreadsheets a comparison of every computed value
//! against the value stored in the file.

use std::fs;
use std::path::PathBuf;

use oz_ooxml::{inspect, DocumentKind};
use oz_opc::Package;
use serde::Deserialize;

#[derive(Deserialize)]
struct Manifest {
    files: Vec<Entry>,
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Entry {
    path: String,
    kind: DocumentKind,
    producer: String,
    #[serde(default)]
    has_macros: bool,
}

fn corpus_dir() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tests/corpus")
}

#[test]
fn every_corpus_file_round_trips_without_losing_anything() {
    let dir = corpus_dir();
    let manifest: Manifest = serde_json::from_slice(
        &fs::read(dir.join("manifest.json")).expect("tests/corpus/manifest.json exists"),
    )
    .expect("manifest.json is valid");
    assert!(!manifest.files.is_empty(), "the corpus is empty");

    for entry in &manifest.files {
        let label = format!("{} (made by {})", entry.path, entry.producer);
        let original = fs::read(dir.join(&entry.path))
            .unwrap_or_else(|error| panic!("{label}: cannot read: {error}"));
        let package = Package::from_bytes(&original)
            .unwrap_or_else(|error| panic!("{label}: cannot open: {error}"));

        let info = inspect(&package).unwrap_or_else(|error| panic!("{label}: {error}"));
        assert_eq!(info.kind, entry.kind, "{label}: wrong application");
        assert_eq!(info.has_macros, entry.has_macros, "{label}: macro flag");

        let saved = package
            .to_bytes()
            .unwrap_or_else(|error| panic!("{label}: cannot save: {error}"));
        let reopened = Package::from_bytes(&saved)
            .unwrap_or_else(|error| panic!("{label}: cannot reopen: {error}"));

        assert_eq!(
            package.parts().len(),
            reopened.parts().len(),
            "{label}: part count changed"
        );
        for (before, after) in package.parts().iter().zip(reopened.parts()) {
            assert_eq!(before.name, after.name, "{label}: part order changed");
            assert_eq!(
                before.compression, after.compression,
                "{label}: {} compression changed",
                before.name
            );
            assert!(
                before.data == after.data,
                "{label}: {} content changed",
                before.name
            );
        }
    }
}

#[test]
fn every_file_in_the_corpus_folder_is_listed() {
    let dir = corpus_dir();
    let manifest: Manifest =
        serde_json::from_slice(&fs::read(dir.join("manifest.json")).expect("manifest exists"))
            .expect("manifest.json is valid");
    let listed: Vec<&str> = manifest
        .files
        .iter()
        .map(|entry| entry.path.as_str())
        .collect();

    let mut pending = vec![dir.clone()];
    while let Some(folder) = pending.pop() {
        for item in fs::read_dir(&folder).expect("folder is readable") {
            let path = item.expect("entry").path();
            if path.is_dir() {
                pending.push(path);
                continue;
            }
            let relative = path
                .strip_prefix(&dir)
                .expect("inside the corpus")
                .to_string_lossy()
                .replace('\\', "/");
            let is_document = ["docx", "xlsx", "pptx", "docm", "xlsm", "pptm"]
                .iter()
                .any(|extension| relative.ends_with(&format!(".{extension}")));
            if is_document {
                assert!(
                    listed.contains(&relative.as_str()),
                    "{relative} is in tests/corpus but not in manifest.json"
                );
            }
        }
    }
}
