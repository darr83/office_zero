//! Writes Office Zero's three blank documents into a folder.
//!
//!   cargo run -p oz-ooxml --example blank -- tests/corpus/office-zero
//!
//! Used to refresh the copies in the compatibility corpus, and handy for
//! checking by hand that Word, Excel and PowerPoint open them cleanly.

use std::path::PathBuf;

use oz_ooxml::{blank, DocumentKind};

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let folder = PathBuf::from(
        std::env::args()
            .nth(1)
            .ok_or("usage: blank <output folder>")?,
    );
    std::fs::create_dir_all(&folder)?;
    for (kind, name) in [
        (DocumentKind::Writer, "blank"),
        (DocumentKind::Sheets, "blank"),
        (DocumentKind::Slides, "blank"),
    ] {
        let path = folder.join(format!("{name}.{}", kind.extension()));
        std::fs::write(&path, blank::create(kind)?.to_bytes()?)?;
        println!("wrote {}", path.display());
    }
    Ok(())
}
