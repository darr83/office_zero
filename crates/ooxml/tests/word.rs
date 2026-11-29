//! Writer round trips on the corpus: read every .docx into the model, save
//! it back in different ways and check nothing is lost.

use std::fs;
use std::path::PathBuf;

use oz_ooxml::word::{self, Block, SaveRequest, SaveState};
use oz_opc::Package;

fn corpus() -> Vec<(String, Vec<u8>)> {
    let dir = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tests/corpus");
    let manifest: serde_json::Value =
        serde_json::from_slice(&fs::read(dir.join("manifest.json")).expect("manifest"))
            .expect("json");
    manifest["files"]
        .as_array()
        .expect("files")
        .iter()
        .filter(|f| f["kind"] == "writer")
        .map(|f| {
            let path = f["path"].as_str().expect("path").to_string();
            let bytes = fs::read(dir.join(&path)).expect("reads");
            (path, bytes)
        })
        .collect()
}

/// Joins neighbouring text with the same formatting, which a save is free to do.
fn merge_runs(blocks: &mut [Block]) {
    fn merge(inlines: &mut Vec<word::Inline>) {
        let mut out: Vec<word::Inline> = Vec::new();
        for inline in inlines.drain(..) {
            if let (
                Some(word::Inline::Text {
                    text: a,
                    rpr: ra,
                    ra: aa,
                }),
                word::Inline::Text {
                    text: b,
                    rpr: rb,
                    ra: ab,
                },
            ) = (out.last_mut(), &inline)
            {
                if ra == rb && aa == ab {
                    a.push_str(b);
                    continue;
                }
            }
            let mut inline = inline;
            if let word::Inline::Link(link) = &mut inline {
                merge(&mut link.content);
            }
            out.push(inline);
        }
        *inlines = out;
    }
    for block in blocks {
        match block {
            Block::P(p) => {
                merge(&mut p.content);
                // A save puts properties into the order the schema asks for,
                // which some programs do not.
                p.ppr.sort_by(|a, b| a.n.cmp(&b.n));
            }
            Block::Table(t) => {
                for row in &mut t.rows {
                    for cell in &mut row.cells {
                        merge_runs(&mut cell.blocks);
                    }
                }
            }
            Block::Sdt(s) => merge_runs(&mut s.blocks),
            _ => {}
        }
    }
}

fn strip_src(blocks: &mut [Block]) {
    for block in blocks {
        match block {
            Block::P(p) => p.src = None,
            Block::Table(t) => t.src = None,
            Block::Sdt(s) => s.src = None,
            Block::Opaque(o) => o.src = None,
            Block::Verbatim { .. } => {}
        }
    }
}

#[test]
fn every_docx_reads_and_survives_json() {
    for (path, bytes) in corpus() {
        let package = Package::from_bytes(&bytes).expect("package");
        let document = word::read(&package).unwrap_or_else(|e| panic!("{path}: {e}"));
        assert!(!document.body.is_empty(), "{path} has content");
        let json = serde_json::to_string(&document).expect("serialises");
        let back: word::WordDocument = serde_json::from_str(&json).expect("deserialises");
        assert_eq!(back, document, "{path}: the model survives JSON");
    }
}

#[test]
fn saving_unchanged_blocks_keeps_the_document_part_identical() {
    for (path, bytes) in corpus() {
        let mut package = Package::from_bytes(&bytes).expect("package");
        let original = package.clone();
        let document = word::read(&package).expect("reads");
        let mut state = SaveState::new(&package).expect("state");
        let request = SaveRequest {
            body: document.body.clone(),
            section: document.section.clone(),
            new_lists: Vec::new(),
        };
        word::save(&mut package, &mut state, &request).expect("saves");
        for (before, after) in original.parts().iter().zip(package.parts()) {
            assert_eq!(before.name, after.name, "{path}");
            assert!(before.data == after.data, "{path}: {} changed", before.name);
        }
        assert_eq!(original.parts().len(), package.parts().len(), "{path}");
    }
}

#[test]
fn rewriting_every_block_gives_back_the_same_model() {
    for (path, bytes) in corpus() {
        let mut package = Package::from_bytes(&bytes).expect("package");
        let mut document = word::read(&package).expect("reads");
        let mut state = SaveState::new(&package).expect("state");
        strip_src(&mut document.body);
        merge_runs(&mut document.body);
        let request = SaveRequest {
            body: document.body.clone(),
            section: document.section.clone(),
            new_lists: Vec::new(),
        };
        word::save(&mut package, &mut state, &request).expect("saves");
        let bytes = package.to_bytes().expect("writes");
        let reread = Package::from_bytes(&bytes).expect("reads back");
        let mut again = word::read(&reread).expect("parses back");
        strip_src(&mut again.body);
        merge_runs(&mut again.body);
        assert_eq!(again.body.len(), document.body.len(), "{path}");
        for (a, b) in document.body.iter().zip(&again.body) {
            assert_eq!(a, b, "{path}: a block changed in the rewrite");
        }
        assert_eq!(again.section, document.section, "{path}");
        let out = std::env::temp_dir().join(format!("oz-rewrite-{}", path.replace('/', "-")));
        fs::write(&out, bytes).expect("writes temp");
    }
}
