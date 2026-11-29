use std::collections::HashSet;
use std::io::{Cursor, Read, Write};

use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

use crate::{ContentTypes, OpcError, Relationship, CONTENT_TYPES_PART, ROOT_RELS_PART};

/// Safety limits applied while a package is read.
///
/// Office files are a common attack route, so nothing is unpacked before its
/// declared size has been checked, and nothing is trusted to stay within it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct Limits {
    /// Most entries a package may hold.
    pub max_entries: usize,
    /// Largest single part, uncompressed, in bytes.
    pub max_part_size: u64,
    /// Largest whole package, uncompressed, in bytes.
    pub max_total_size: u64,
    /// Highest compression ratio allowed for a part larger than 1 MiB.
    pub max_ratio: u64,
}

impl Default for Limits {
    fn default() -> Self {
        Limits {
            max_entries: 20_000,
            max_part_size: 512 * 1024 * 1024,
            max_total_size: 1024 * 1024 * 1024,
            max_ratio: 1_000,
        }
    }
}

/// How a part was stored in the zip, kept so a save does not change it.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum Compression {
    Stored,
    Deflated,
}

/// One entry of the package, exactly as found.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Part {
    /// Name inside the zip, without a leading slash, for example `word/document.xml`.
    pub name: String,
    pub data: Vec<u8>,
    pub compression: Compression,
}

/// A whole package held in memory, parts in their original order.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Package {
    parts: Vec<Part>,
    content_types: ContentTypes,
}

impl Package {
    /// Reads and validates a package with the default [`Limits`].
    pub fn from_bytes(bytes: &[u8]) -> Result<Self, OpcError> {
        Self::from_bytes_with(bytes, &Limits::default())
    }

    /// Reads and validates a package.
    pub fn from_bytes_with(bytes: &[u8], limits: &Limits) -> Result<Self, OpcError> {
        let mut archive =
            ZipArchive::new(Cursor::new(bytes)).map_err(|e| OpcError::NotAZip(e.to_string()))?;
        if archive.len() > limits.max_entries {
            return Err(OpcError::TooManyEntries {
                found: archive.len(),
                limit: limits.max_entries,
            });
        }

        let mut parts = Vec::with_capacity(archive.len());
        let mut seen = HashSet::with_capacity(archive.len());
        let mut total: u64 = 0;

        for index in 0..archive.len() {
            let mut entry = archive
                .by_index(index)
                .map_err(|e| OpcError::NotAZip(e.to_string()))?;
            let name = entry
                .name()
                .map_err(|e| OpcError::NotAZip(e.to_string()))?
                .into_owned();
            if entry.is_dir() {
                // Directory entries carry no content and OPC does not use them.
                continue;
            }
            check_part_name(&name)?;
            if entry.encrypted() {
                return Err(OpcError::Encrypted(name));
            }
            if !seen.insert(name.to_ascii_lowercase()) {
                return Err(OpcError::DuplicatePart(name));
            }

            let declared = entry.size();
            if declared > limits.max_part_size {
                return Err(OpcError::PartTooLarge {
                    name,
                    size: declared,
                    limit: limits.max_part_size,
                });
            }
            let compressed = entry.compressed_size().max(1);
            let ratio = declared / compressed;
            if declared > 1024 * 1024 && ratio > limits.max_ratio {
                return Err(OpcError::SuspiciousCompression { name, ratio });
            }
            total = total.saturating_add(declared);
            if total > limits.max_total_size {
                return Err(OpcError::PackageTooLarge {
                    limit: limits.max_total_size,
                });
            }

            let compression = match entry.compression() {
                CompressionMethod::Stored => Compression::Stored,
                _ => Compression::Deflated,
            };

            // Never read past the declared size, whatever the stream then yields.
            let mut data = Vec::with_capacity(declared as usize);
            let read = (&mut entry).take(declared + 1).read_to_end(&mut data)?;
            if read as u64 > declared {
                return Err(OpcError::PartTooLarge {
                    name,
                    size: read as u64,
                    limit: declared,
                });
            }
            parts.push(Part {
                name,
                data,
                compression,
            });
        }

        let content_types = parts
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(CONTENT_TYPES_PART))
            .ok_or_else(|| OpcError::MissingPart(CONTENT_TYPES_PART.to_string()))
            .and_then(|p| ContentTypes::parse(&p.data))?;

        Ok(Package {
            parts,
            content_types,
        })
    }

    /// Builds a package from parts, for files Office Zero creates itself.
    pub fn from_parts(parts: Vec<Part>) -> Result<Self, OpcError> {
        let mut seen = HashSet::with_capacity(parts.len());
        for part in &parts {
            check_part_name(&part.name)?;
            if !seen.insert(part.name.to_ascii_lowercase()) {
                return Err(OpcError::DuplicatePart(part.name.clone()));
            }
        }
        let content_types = parts
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(CONTENT_TYPES_PART))
            .ok_or_else(|| OpcError::MissingPart(CONTENT_TYPES_PART.to_string()))
            .and_then(|p| ContentTypes::parse(&p.data))?;
        Ok(Package {
            parts,
            content_types,
        })
    }

    /// Writes the package back to zip bytes, every part unchanged and in order.
    pub fn to_bytes(&self) -> Result<Vec<u8>, OpcError> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for part in &self.parts {
            let method = match part.compression {
                Compression::Stored => CompressionMethod::Stored,
                Compression::Deflated => CompressionMethod::Deflated,
            };
            let options = SimpleFileOptions::default().compression_method(method);
            writer
                .start_file(part.name.as_str(), options)
                .map_err(|e| OpcError::Write(e.to_string()))?;
            writer.write_all(&part.data)?;
        }
        let cursor = writer
            .finish()
            .map_err(|e| OpcError::Write(e.to_string()))?;
        Ok(cursor.into_inner())
    }

    /// Replaces the bytes of an existing part, keeping its place and compression.
    ///
    /// Returns `false` if there is no such part. Replacing the content-types
    /// part re-reads it.
    pub fn replace_part(&mut self, name: &str, data: Vec<u8>) -> Result<bool, OpcError> {
        let wanted = name.trim_start_matches('/');
        let Some(part) = self
            .parts
            .iter_mut()
            .find(|p| p.name.eq_ignore_ascii_case(wanted))
        else {
            return Ok(false);
        };
        if part.name.eq_ignore_ascii_case(CONTENT_TYPES_PART) {
            self.content_types = ContentTypes::parse(&data)?;
        }
        part.data = data;
        Ok(true)
    }

    /// Adds a new part at the end of the package.
    pub fn add_part(&mut self, part: Part) -> Result<(), OpcError> {
        check_part_name(&part.name)?;
        if self.part(&part.name).is_some() {
            return Err(OpcError::DuplicatePart(part.name));
        }
        if part.name.eq_ignore_ascii_case(CONTENT_TYPES_PART) {
            self.content_types = ContentTypes::parse(&part.data)?;
        }
        self.parts.push(part);
        Ok(())
    }

    /// All parts, in the order they appear in the file.
    pub fn parts(&self) -> &[Part] {
        &self.parts
    }

    /// Finds a part by name, ignoring case and any leading slash.
    pub fn part(&self, name: &str) -> Option<&Part> {
        let wanted = name.trim_start_matches('/');
        self.parts
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(wanted))
    }

    pub fn content_types(&self) -> &ContentTypes {
        &self.content_types
    }

    /// Content type of a part, if the package declares one.
    pub fn content_type_of(&self, part_name: &str) -> Option<&str> {
        self.content_types.content_type_of(part_name)
    }

    /// Sum of every part's uncompressed size.
    pub fn total_size(&self) -> u64 {
        self.parts.iter().map(|p| p.data.len() as u64).sum()
    }

    /// Relationships owned by a part. Pass `""` for the package itself.
    ///
    /// A part with no `.rels` part simply has no relationships.
    pub fn relationships(&self, source_part: &str) -> Result<Vec<Relationship>, OpcError> {
        let rels_name = rels_part_name(source_part);
        match self.part(&rels_name) {
            Some(part) => Relationship::parse_all(&rels_name, &part.data),
            None => Ok(Vec::new()),
        }
    }

    /// Names of every `.rels` part in the package.
    pub fn relationship_parts(&self) -> impl Iterator<Item = &Part> {
        self.parts
            .iter()
            .filter(|p| p.name.to_ascii_lowercase().ends_with(".rels"))
    }
}

/// Name of the `.rels` part that belongs to `source_part` (`""` for the package).
pub fn rels_part_name(source_part: &str) -> String {
    let source = source_part.trim_start_matches('/');
    if source.is_empty() {
        return ROOT_RELS_PART.to_string();
    }
    match source.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{source}.rels"),
    }
}

/// Rejects names that could escape the package or confuse a file system.
fn check_part_name(name: &str) -> Result<(), OpcError> {
    let unsafe_name = || OpcError::UnsafePartName(name.to_string());
    if name.is_empty() || name.len() > 1024 {
        return Err(unsafe_name());
    }
    if name.starts_with('/') || name.contains('\\') || name.contains('\0') || name.contains(':') {
        return Err(unsafe_name());
    }
    if name
        .split('/')
        .any(|segment| segment.is_empty() || segment == "." || segment == "..")
    {
        return Err(unsafe_name());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;

    const TYPES: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>"#;

    fn zip_of(entries: &[(&str, &[u8], CompressionMethod)]) -> Vec<u8> {
        let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
        for (name, data, method) in entries {
            let options = SimpleFileOptions::default().compression_method(*method);
            writer.start_file(*name, options).expect("start");
            writer.write_all(data).expect("write");
        }
        writer.finish().expect("finish").into_inner()
    }

    #[test]
    fn round_trip_keeps_every_part_order_and_compression() {
        let unknown: Vec<u8> = (0..=255).cycle().take(5000).collect();
        let bytes = zip_of(&[
            (CONTENT_TYPES_PART, TYPES, CompressionMethod::Deflated),
            ("customXml/item1.xml", b"<a/>", CompressionMethod::Deflated),
            ("word/media/blob.bin", &unknown, CompressionMethod::Stored),
            ("word/vbaProject.bin", &unknown, CompressionMethod::Deflated),
        ]);
        let first = Package::from_bytes(&bytes).expect("reads");
        let second = Package::from_bytes(&first.to_bytes().expect("writes")).expect("reads again");
        assert_eq!(first, second);
        assert_eq!(second.parts()[2].name, "word/media/blob.bin");
        assert_eq!(second.parts()[2].compression, Compression::Stored);
        assert_eq!(second.parts()[2].data, unknown);
    }

    #[test]
    fn not_a_zip_is_rejected() {
        assert!(matches!(
            Package::from_bytes(b"plain text, not a package"),
            Err(OpcError::NotAZip(_))
        ));
    }

    #[test]
    fn content_types_part_is_required() {
        let bytes = zip_of(&[("word/document.xml", b"<a/>", CompressionMethod::Deflated)]);
        assert!(matches!(
            Package::from_bytes(&bytes),
            Err(OpcError::MissingPart(_))
        ));
    }

    #[test]
    fn path_traversal_names_are_rejected() {
        for name in ["../evil.xml", "word/../../evil.xml", "C:evil", "a\\b.xml"] {
            assert!(
                matches!(check_part_name(name), Err(OpcError::UnsafePartName(_))),
                "{name} should be refused"
            );
        }
        assert!(check_part_name("word/document.xml").is_ok());
        assert!(check_part_name("[Content_Types].xml").is_ok());
    }

    #[test]
    fn duplicate_names_differing_only_by_case_are_rejected() {
        let parts = vec![
            Part {
                name: CONTENT_TYPES_PART.into(),
                data: TYPES.to_vec(),
                compression: Compression::Deflated,
            },
            Part {
                name: "word/document.xml".into(),
                data: vec![],
                compression: Compression::Deflated,
            },
            Part {
                name: "Word/Document.xml".into(),
                data: vec![],
                compression: Compression::Deflated,
            },
        ];
        assert!(matches!(
            Package::from_parts(parts),
            Err(OpcError::DuplicatePart(_))
        ));
    }

    #[test]
    fn limits_stop_oversized_and_bomb_like_packages() {
        let zeros = vec![0u8; 4 * 1024 * 1024];
        let bytes = zip_of(&[
            (CONTENT_TYPES_PART, TYPES, CompressionMethod::Deflated),
            ("big.xml", &zeros, CompressionMethod::Deflated),
        ]);

        let small_part = Limits {
            max_part_size: 1024,
            ..Limits::default()
        };
        assert!(matches!(
            Package::from_bytes_with(&bytes, &small_part),
            Err(OpcError::PartTooLarge { .. })
        ));

        let small_total = Limits {
            max_total_size: 1024 * 1024,
            max_ratio: u64::MAX,
            ..Limits::default()
        };
        assert!(matches!(
            Package::from_bytes_with(&bytes, &small_total),
            Err(OpcError::PackageTooLarge { .. })
        ));

        let strict_ratio = Limits {
            max_ratio: 10,
            ..Limits::default()
        };
        assert!(matches!(
            Package::from_bytes_with(&bytes, &strict_ratio),
            Err(OpcError::SuspiciousCompression { .. })
        ));

        let few_entries = Limits {
            max_entries: 1,
            ..Limits::default()
        };
        assert!(matches!(
            Package::from_bytes_with(&bytes, &few_entries),
            Err(OpcError::TooManyEntries { .. })
        ));

        let relaxed = Limits {
            max_ratio: u64::MAX,
            ..Limits::default()
        };
        assert!(Package::from_bytes_with(&bytes, &relaxed).is_ok());
    }

    #[test]
    fn rels_part_names_follow_the_convention() {
        assert_eq!(rels_part_name(""), "_rels/.rels");
        assert_eq!(
            rels_part_name("word/document.xml"),
            "word/_rels/document.xml.rels"
        );
        assert_eq!(rels_part_name("/top.xml"), "_rels/top.xml.rels");
    }
}
