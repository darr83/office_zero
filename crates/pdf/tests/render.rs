//! Draws a small display list and checks the PDF with an independent reader
//! when one is installed (Poppler's pdftotext).

use std::process::Command;

use oz_pdf::{render, DisplayList, FontLibrary};

fn library() -> FontLibrary {
    let dir = std::path::PathBuf::from(env!("CARGO_MANIFEST_DIR"))
        .join("../../apps/desktop/public/fonts");
    let mut fonts = Vec::new();
    if let Ok(entries) = std::fs::read_dir(&dir) {
        for entry in entries.flatten() {
            if entry.path().extension().is_some_and(|e| e == "ttf") {
                fonts.push(std::fs::read(entry.path()).expect("font"));
            }
        }
    }
    assert!(!fonts.is_empty(), "bundled fonts are in {}", dir.display());
    FontLibrary::new(fonts, false)
}

#[test]
fn draws_text_where_it_was_asked_to() {
    let list: DisplayList = serde_json::from_str(
        r##"{
        "title": "Test",
        "fonts": [{"families": ["Calibri", "Carlito"], "weight": 400}, {"families": ["Carlito"], "weight": 700, "italic": true}],
        "pages": [
            {"width": 794, "height": 1123, "items": [
                {"k": "text", "x": 96, "y": 120, "s": 14.67, "f": 0, "c": "#000000", "t": "Hello"},
                {"k": "text", "x": 140, "y": 120, "s": 14.67, "f": 1, "c": "#1f4e79", "t": "world café"},
                {"k": "rect", "x": 96, "y": 200, "w": 100, "h": 20, "c": "#ffff00"},
                {"k": "line", "x1": 96, "y1": 240, "x2": 400, "y2": 240, "w": 1, "c": "#000"},
                {"k": "link", "x": 96, "y": 100, "w": 40, "h": 20, "url": "https://example.org"},
                {"k": "image", "x": 96, "y": 300, "w": 50, "h": 50, "src": "missing"}
            ]},
            {"width": 1123, "height": 794, "items": [
                {"k": "text", "x": 96, "y": 96, "s": 16, "f": 0, "c": "#000", "t": "Second page"}
            ]}
        ]
    }"##,
    )
    .expect("list");
    let pdf = render(&list, &library(), &|_| None).expect("renders");
    assert!(pdf.starts_with(b"%PDF-"));
    let path = std::env::temp_dir().join("oz-pdf-test.pdf");
    std::fs::write(&path, &pdf).expect("writes");

    let Ok(output) = Command::new("pdftotext")
        .args(["-bbox"])
        .arg(&path)
        .arg("-")
        .output()
    else {
        eprintln!("pdftotext is not installed; skipping the independent check");
        return;
    };
    let text = String::from_utf8_lossy(&output.stdout);
    assert!(text.contains(">Hello<"), "{text}");
    assert!(text.contains(">café<"), "{text}");
    assert!(text.contains(">Second<"), "{text}");
    // "Hello" sits on a baseline 120 px (90 pt) from the top of a 842 pt page.
    let line = text.lines().find(|l| l.contains(">Hello<")).expect("hello");
    let attr = |name: &str| -> f32 {
        let start = line.find(&format!("{name}=\"")).expect("attr") + name.len() + 2;
        line[start..]
            .split('"')
            .next()
            .expect("value")
            .parse()
            .expect("number")
    };
    assert!((attr("xMin") - 72.0).abs() < 1.0, "{line}");
    assert!(attr("yMax") > 85.0 && attr("yMax") < 95.0, "{line}");
    assert!(
        text.contains("width=\"842."),
        "the second page is landscape: {text}"
    );
}
