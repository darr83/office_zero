//! Prints the document model the editor receives for a Word file, as JSON,
//! with the file's pictures in base64. Used to make the browser preview's
//! test fixtures:
//!
//!     cargo run -p oz-ooxml --example dump_word -- file.docx > model.json
//!
//! With no file it prints the model of Office Zero's blank document.

fn base64(bytes: &[u8]) -> String {
    const TABLE: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity(bytes.len().div_ceil(3) * 4);
    for chunk in bytes.chunks(3) {
        let b = [
            chunk[0],
            *chunk.get(1).unwrap_or(&0),
            *chunk.get(2).unwrap_or(&0),
        ];
        let n = (u32::from(b[0]) << 16) | (u32::from(b[1]) << 8) | u32::from(b[2]);
        for i in 0..4 {
            if i <= chunk.len() {
                out.push(TABLE[((n >> (18 - 6 * i)) & 63) as usize] as char);
            } else {
                out.push('=');
            }
        }
    }
    out
}

fn main() {
    let package = match std::env::args().nth(1) {
        Some(path) => oz_opc::Package::from_bytes(&std::fs::read(path).expect("reads the file"))
            .expect("opens the package"),
        None => oz_ooxml::blank::document().expect("makes the blank document"),
    };
    let document = oz_ooxml::word::read(&package).expect("reads the document");
    let media: serde_json::Map<String, serde_json::Value> = package
        .parts()
        .iter()
        .filter(|part| part.name.starts_with("word/media/"))
        .map(|part| {
            (
                part.name.clone(),
                serde_json::Value::String(base64(&part.data)),
            )
        })
        .collect();
    let out = serde_json::json!({ "document": document, "media": media });
    println!("{out}");
}
