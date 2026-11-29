use oz_opc::{OpcError, Package, TargetMode};
use serde::{Deserialize, Serialize};
use thiserror::Error;

/// Which Office Zero application opens a package.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "lowercase")]
pub enum DocumentKind {
    Writer,
    Sheets,
    Slides,
}

impl DocumentKind {
    /// The file extension Office Zero saves this kind with, without the dot.
    pub fn extension(self) -> &'static str {
        match self {
            DocumentKind::Writer => "docx",
            DocumentKind::Sheets => "xlsx",
            DocumentKind::Slides => "pptx",
        }
    }
}

/// What a package contains, gathered without interpreting any document content.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PackageInfo {
    pub kind: DocumentKind,
    /// Name of the main document part, for example `word/document.xml`.
    pub main_part: String,
    pub main_content_type: String,
    pub part_count: usize,
    /// Uncompressed size of all parts, in bytes.
    pub total_size: u64,
    /// The package carries a VBA project. Office Zero never runs macros.
    pub has_macros: bool,
    /// The package is a template rather than a document.
    pub is_template: bool,
    /// Links to outside content other than plain hyperlinks (linked images,
    /// external workbooks, OLE links). Never followed automatically.
    pub external_links: usize,
    pub hyperlinks: usize,
    /// The package carries digital signatures, which any edit would invalidate.
    pub has_signatures: bool,
}

#[derive(Debug, Error)]
pub enum InspectError {
    #[error(transparent)]
    Package(#[from] OpcError),
    #[error("the package does not say which part is its main document")]
    NoMainDocument,
    #[error("the main document has type `{0}`, which is not a Word, Excel or PowerPoint document")]
    UnknownKind(String),
}

const OFFICE_DOCUMENT_SUFFIX: &str = "/officeDocument";
const HYPERLINK_SUFFIX: &str = "/hyperlink";

/// Works out what a package is and what it contains.
pub fn inspect(package: &Package) -> Result<PackageInfo, InspectError> {
    let main_part = package
        .relationships("")?
        .iter()
        .filter(|rel| rel.rel_type.ends_with(OFFICE_DOCUMENT_SUFFIX))
        .find_map(|rel| rel.resolve(""))
        .filter(|name| package.part(name).is_some())
        .ok_or(InspectError::NoMainDocument)?;

    let main_content_type = package
        .content_type_of(&main_part)
        .ok_or(InspectError::NoMainDocument)?
        .to_string();
    let kind = kind_of(&main_content_type)
        .ok_or_else(|| InspectError::UnknownKind(main_content_type.clone()))?;

    let mut external_links = 0;
    let mut hyperlinks = 0;
    for rels in package.relationship_parts() {
        for rel in oz_opc::Relationship::parse_all(&rels.name, &rels.data)? {
            if rel.mode != TargetMode::External {
                continue;
            }
            if rel.rel_type.ends_with(HYPERLINK_SUFFIX) {
                hyperlinks += 1;
            } else {
                external_links += 1;
            }
        }
    }

    let lower_type = main_content_type.to_ascii_lowercase();
    let has_macros = lower_type.contains("macroenabled")
        || package
            .parts()
            .iter()
            .any(|part| part.name.to_ascii_lowercase().ends_with("vbaproject.bin"));
    let has_signatures = package.parts().iter().any(|part| {
        part.name
            .to_ascii_lowercase()
            .starts_with("_xmlsignatures/")
    });

    Ok(PackageInfo {
        kind,
        main_part,
        is_template: lower_type.contains("template"),
        main_content_type,
        part_count: package.parts().len(),
        total_size: package.total_size(),
        has_macros,
        external_links,
        hyperlinks,
        has_signatures,
    })
}

fn kind_of(content_type: &str) -> Option<DocumentKind> {
    let lower = content_type.to_ascii_lowercase();
    if lower.contains("wordprocessingml") || lower.contains("ms-word") {
        Some(DocumentKind::Writer)
    } else if lower.contains("spreadsheetml") || lower.contains("ms-excel") {
        Some(DocumentKind::Sheets)
    } else if lower.contains("presentationml") || lower.contains("ms-powerpoint") {
        Some(DocumentKind::Slides)
    } else {
        None
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use oz_opc::{Compression, Part};

    fn part(name: &str, data: &str) -> Part {
        Part {
            name: name.to_string(),
            data: data.as_bytes().to_vec(),
            compression: Compression::Deflated,
        }
    }

    fn macro_workbook() -> Package {
        Package::from_parts(vec![
            part(
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.ms-excel.sheet.macroEnabled.main+xml"/></Types>"#,
            ),
            part(
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>"#,
            ),
            part("xl/workbook.xml", "<workbook/>"),
            part(
                "xl/_rels/workbook.xml.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="file:///C:/other.xlsx" TargetMode="External"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></Relationships>"#,
            ),
            part("xl/vbaProject.bin", "not really vba"),
            part("_xmlsignatures/sig1.xml", "<Signature/>"),
        ])
        .expect("valid package")
    }

    #[test]
    fn flags_macros_links_and_signatures() {
        let info = inspect(&macro_workbook()).expect("inspects");
        assert_eq!(info.kind, DocumentKind::Sheets);
        assert_eq!(info.main_part, "xl/workbook.xml");
        assert!(info.has_macros);
        assert!(info.has_signatures);
        assert!(!info.is_template);
        assert_eq!(info.external_links, 1);
        assert_eq!(info.hyperlinks, 1);
        assert_eq!(info.part_count, 6);
    }

    #[test]
    fn a_package_without_a_main_document_is_refused() {
        let package = Package::from_parts(vec![part(
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>"#,
        )])
        .expect("valid package");
        assert!(matches!(
            inspect(&package),
            Err(InspectError::NoMainDocument)
        ));
    }

    #[test]
    fn a_non_office_package_is_refused() {
        let package = Package::from_parts(vec![
            part(
                "[Content_Types].xml",
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/vnd.ms-visio.drawing.main+xml"/></Types>"#,
            ),
            part(
                "_rels/.rels",
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.microsoft.com/visio/2010/relationships/officeDocument" Target="visio/document.xml"/></Relationships>"#,
            ),
            part("visio/document.xml", "<VisioDocument/>"),
        ])
        .expect("valid package");
        assert!(matches!(
            inspect(&package),
            Err(InspectError::UnknownKind(_))
        ));
    }

    #[test]
    fn info_serialises_in_camel_case_for_the_interface() {
        let info = inspect(&macro_workbook()).expect("inspects");
        let json = serde_json::to_value(&info).expect("serialises");
        assert_eq!(json["kind"], "sheets");
        assert_eq!(json["hasMacros"], true);
        assert_eq!(json["partCount"], 6);
    }
}
