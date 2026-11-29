//! Writer documents: open a .docx for editing, save edits, and export PDF.

use std::fs;
use std::path::Path;

use oz_ooxml::word::{self, PendingMedia, SaveRequest, SaveState, WordDocument, WordError};
use oz_ooxml::{blank, DocumentKind};
use oz_opc::Package;
use oz_storage::atomic_write;
use serde::Serialize;

use crate::{
    display_name, inspect_file, package_error, read_error, write_error, DocumentError, ErrorCode,
    FileInfo,
};

/// Largest picture accepted for insertion.
pub const MAX_IMAGE_SIZE: u64 = 50 * 1024 * 1024;

/// A document open for editing: the whole package in memory, plus what the
/// saves so far have added to it.
pub struct WriterSession {
    package: Package,
    state: SaveState,
    next_media: u32,
}

/// A picture added to a session, ready to place in the document.
#[derive(Debug, Clone, PartialEq, Eq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct AddedImage {
    pub key: String,
    pub content_type: String,
    /// Size in pixels.
    pub width: u32,
    pub height: u32,
}

impl WriterSession {
    fn from_package(package: Package, name: &str) -> Result<(Self, WordDocument), DocumentError> {
        let document = word::read(&package).map_err(|error| word_error(name, &error))?;
        let state = SaveState::new(&package).map_err(|error| word_error(name, &error))?;
        Ok((
            WriterSession {
                package,
                state,
                next_media: 1,
            },
            document,
        ))
    }

    /// Opens a Word file for editing.
    pub fn open(path: &Path) -> Result<(Self, FileInfo, WordDocument), DocumentError> {
        let info = inspect_file(path)?;
        let name = display_name(path);
        if info.info.kind != DocumentKind::Writer {
            return Err(DocumentError::new(
                ErrorCode::UnsupportedFormat,
                format!("{name} is not a Word document."),
            ));
        }
        let bytes = fs::read(path).map_err(|error| read_error(&name, &error))?;
        let package = Package::from_bytes(&bytes).map_err(|error| package_error(&name, &error))?;
        let (session, document) = Self::from_package(package, &name)?;
        Ok((session, info, document))
    }

    /// Starts a new blank document that has not been saved yet.
    pub fn blank() -> Result<(Self, WordDocument), DocumentError> {
        let package =
            blank::document().map_err(|error| package_error("The new document", &error))?;
        Self::from_package(package, "The new document")
    }

    /// The bytes of a picture: a part of the package, or a picture added in
    /// this session.
    pub fn media(&self, name: &str) -> Option<Vec<u8>> {
        if let Some(pending) = self.state.media.get(name) {
            return Some(pending.data.clone());
        }
        let part = self.package.part(name)?;
        // Only pictures, never other parts of the document.
        let lower = part.name.to_ascii_lowercase();
        let is_media = lower.contains("/media/")
            || self
                .package
                .content_type_of(&part.name)
                .is_some_and(|t| t.starts_with("image/"));
        is_media.then(|| part.data.clone())
    }

    /// Adds a picture from a file, checking that it really is one.
    pub fn add_image_file(&mut self, path: &Path) -> Result<AddedImage, DocumentError> {
        let name = display_name(path);
        let metadata = fs::metadata(path).map_err(|error| read_error(&name, &error))?;
        if metadata.len() > MAX_IMAGE_SIZE {
            return Err(DocumentError::new(
                ErrorCode::TooLarge,
                format!("{name} is larger than 50 MB, which is more than Office Zero adds to a document."),
            ));
        }
        let bytes = fs::read(path).map_err(|error| read_error(&name, &error))?;
        self.add_image(bytes, &name)
    }

    /// Adds a picture from bytes, such as one pasted into the document.
    pub fn add_image(&mut self, bytes: Vec<u8>, name: &str) -> Result<AddedImage, DocumentError> {
        let Some(found) = image_info(&bytes) else {
            return Err(DocumentError::new(
                ErrorCode::UnsupportedFormat,
                format!("{name} is not a picture Office Zero can add. Use a PNG, JPEG, GIF or BMP file."),
            ));
        };
        let key = format!("new-media-{}", self.next_media);
        self.next_media += 1;
        self.state.media.insert(
            key.clone(),
            PendingMedia {
                data: bytes,
                content_type: found.content_type.to_string(),
                extension: found.extension.to_string(),
                saved: None,
            },
        );
        Ok(AddedImage {
            key,
            content_type: found.content_type.to_string(),
            width: found.width,
            height: found.height,
        })
    }

    /// Applies the edits and writes the document to `path`, atomically.
    pub fn save(&mut self, request: &SaveRequest, path: &Path) -> Result<FileInfo, DocumentError> {
        let name = display_name(path);
        let mut package = self.package.clone();
        let mut state = self.state.clone();
        word::save(&mut package, &mut state, request).map_err(|error| word_error(&name, &error))?;
        let bytes = package
            .to_bytes()
            .map_err(|error| package_error(&name, &error))?;
        // Check the result reads back before it replaces anything on disk.
        let check = Package::from_bytes(&bytes).map_err(|error| package_error(&name, &error))?;
        word::read(&check).map_err(|error| word_error(&name, &error))?;
        atomic_write(path, &bytes).map_err(|error| write_error(&name, &error))?;
        self.package = package;
        self.state = state;
        inspect_file(path)
    }
}

fn word_error(name: &str, error: &WordError) -> DocumentError {
    match error {
        WordError::Strict => DocumentError::new(
            ErrorCode::UnsupportedFormat,
            format!("{name} is saved in Strict Open XML, which Office Zero cannot edit yet. Save it from Word as a normal Word document to edit it here."),
        ),
        WordError::NoDocument => DocumentError::new(
            ErrorCode::InvalidFile,
            format!("{name} is damaged: it has no document inside."),
        ),
        WordError::Xml(..) => DocumentError::new(
            ErrorCode::InvalidFile,
            format!("{name} is damaged, so it was not opened."),
        ),
        WordError::Request(_) => DocumentError::new(
            ErrorCode::Io,
            format!("{name} could not be saved because of a problem in Office Zero. Nothing was changed on disk."),
        ),
        WordError::Package(inner) => package_error(name, inner),
    }
}

struct ImageFormat {
    content_type: &'static str,
    extension: &'static str,
    width: u32,
    height: u32,
}

/// Identifies a picture by its content and reads its size in pixels.
fn image_info(bytes: &[u8]) -> Option<ImageFormat> {
    let be16 = |at: usize| {
        bytes
            .get(at..at + 2)
            .map(|b| u16::from_be_bytes([b[0], b[1]]) as u32)
    };
    let be32 = |at: usize| {
        bytes
            .get(at..at + 4)
            .map(|b| u32::from_be_bytes([b[0], b[1], b[2], b[3]]))
    };
    let le16 = |at: usize| {
        bytes
            .get(at..at + 2)
            .map(|b| u16::from_le_bytes([b[0], b[1]]) as u32)
    };
    let le32 = |at: usize| {
        bytes
            .get(at..at + 4)
            .map(|b| i32::from_le_bytes([b[0], b[1], b[2], b[3]]).unsigned_abs())
    };
    let (content_type, extension, width, height) = match bytes {
        [0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A, ..] => {
            ("image/png", "png", be32(16)?, be32(20)?)
        }
        [b'G', b'I', b'F', b'8', ..] => ("image/gif", "gif", le16(6)?, le16(8)?),
        [b'B', b'M', ..] => ("image/bmp", "bmp", le32(18)?, le32(22)?),
        [0xFF, 0xD8, ..] => {
            // Walk the segments to the first frame header.
            let mut at = 2;
            loop {
                if *bytes.get(at)? != 0xFF {
                    return None;
                }
                let marker = *bytes.get(at + 1)?;
                if marker == 0xD8 || marker == 0x01 || (0xD0..=0xD7).contains(&marker) {
                    at += 2;
                    continue;
                }
                let length = be16(at + 2)? as usize;
                if matches!(marker, 0xC0..=0xC3 | 0xC5..=0xC7 | 0xC9..=0xCB | 0xCD..=0xCF) {
                    break ("image/jpeg", "jpeg", be16(at + 7)?, be16(at + 5)?);
                }
                at += 2 + length;
            }
        }
        _ => return None,
    };
    if width == 0 || height == 0 || width > 100_000 || height > 100_000 {
        return None;
    }
    Some(ImageFormat {
        content_type,
        extension,
        width,
        height,
    })
}

/// Writes a PDF made by `oz-pdf` to `path`, atomically.
pub fn write_pdf(bytes: &[u8], path: &Path) -> Result<(), DocumentError> {
    let name = display_name(path);
    atomic_write(path, bytes).map_err(|error| write_error(&name, &error))
}

#[cfg(test)]
mod tests {
    use super::*;
    use oz_ooxml::word::{Block, Image, Inline};

    fn png(width: u32, height: u32) -> Vec<u8> {
        let mut bytes = vec![
            0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, b'I', b'H', b'D', b'R',
        ];
        bytes.extend_from_slice(&width.to_be_bytes());
        bytes.extend_from_slice(&height.to_be_bytes());
        bytes.extend_from_slice(&[8, 6, 0, 0, 0]);
        bytes
    }

    #[test]
    fn recognises_pictures_by_content() {
        let info = image_info(&png(640, 480)).expect("png");
        assert_eq!(
            (info.content_type, info.width, info.height),
            ("image/png", 640, 480)
        );
        let gif = [b'G', b'I', b'F', b'8', b'9', b'a', 10, 0, 20, 0];
        assert_eq!(
            image_info(&gif).map(|i| (i.width, i.height)),
            Some((10, 20))
        );
        let jpeg = [
            0xFF, 0xD8, 0xFF, 0xE0, 0, 4, 0, 0, 0xFF, 0xC0, 0, 11, 8, 0, 30, 0, 40, 3,
        ];
        assert_eq!(
            image_info(&jpeg).map(|i| (i.width, i.height)),
            Some((40, 30))
        );
        assert!(image_info(b"<svg xmlns='http://www.w3.org/2000/svg'/>").is_none());
        assert!(image_info(b"MZ executable").is_none());
    }

    #[test]
    fn a_blank_document_with_text_and_a_picture_saves_and_reads_back() {
        let dir = tempfile::tempdir().expect("tempdir");
        let (mut session, document) = WriterSession::blank().expect("blank");
        assert_eq!(document.body.len(), 1);
        let image = session.add_image(png(100, 50), "dot.png").expect("adds");
        let request = SaveRequest {
            body: vec![Block::P(word::Paragraph {
                src: None,
                attrs: vec![],
                ppr: vec![],
                content: vec![
                    Inline::Text {
                        text: "Hello\tworld".into(),
                        rpr: vec![word::El::new("w:b")],
                        ra: vec![],
                    },
                    Inline::Image(Image {
                        rid: None,
                        media: Some(image.key.clone()),
                        part: None,
                        cx: 952500,
                        cy: 476250,
                        xml: None,
                        descr: "A dot".into(),
                        anchor: false,
                        rpr: vec![],
                        ra: vec![],
                    }),
                ],
            })],
            section: document.section.clone(),
            new_lists: vec![],
        };
        let path = dir.path().join("out.docx");
        session.save(&request, &path).expect("saves");
        // A second save must not add the picture twice.
        session.save(&request, &path).expect("saves again");
        let (_, _, reread) = WriterSession::open(&path).expect("opens");
        let Block::P(p) = &reread.body[0] else {
            panic!("paragraph")
        };
        assert!(matches!(&p.content[0], Inline::Text { text, .. } if text == "Hello\tworld"));
        let Inline::Image(image) = &p.content[1] else {
            panic!("image")
        };
        assert_eq!((image.cx, image.cy), (952500, 476250));
        let package = Package::from_bytes(&fs::read(&path).expect("reads")).expect("package");
        let media: Vec<_> = package
            .parts()
            .iter()
            .filter(|p| p.name.starts_with("word/media/"))
            .collect();
        assert_eq!(media.len(), 1);
    }
}
