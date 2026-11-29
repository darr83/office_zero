use std::collections::HashMap;

use crate::{xml, OpcError, CONTENT_TYPES_PART};

/// The parsed `[Content_Types].xml` table.
///
/// Part names are matched case-insensitively, as the OPC specification requires.
#[derive(Debug, Clone, Default, PartialEq, Eq)]
pub struct ContentTypes {
    defaults: HashMap<String, String>,
    overrides: HashMap<String, String>,
}

impl ContentTypes {
    /// Parses the content-types part.
    pub fn parse(bytes: &[u8]) -> Result<Self, OpcError> {
        let mut table = ContentTypes::default();
        xml::for_each_element(CONTENT_TYPES_PART, bytes, |element| {
            let Some(content_type) = element.attribute("ContentType") else {
                return;
            };
            match element.name {
                "Default" => {
                    if let Some(extension) = element.attribute("Extension") {
                        table
                            .defaults
                            .insert(extension.to_ascii_lowercase(), content_type.to_string());
                    }
                }
                "Override" => {
                    if let Some(part_name) = element.attribute("PartName") {
                        table
                            .overrides
                            .insert(normalise(part_name), content_type.to_string());
                    }
                }
                _ => {}
            }
        })?;
        Ok(table)
    }

    /// Returns the content type of a part, by override first and then by extension.
    pub fn content_type_of(&self, part_name: &str) -> Option<&str> {
        let key = normalise(part_name);
        if let Some(found) = self.overrides.get(&key) {
            return Some(found);
        }
        let extension = key.rsplit('/').next()?.rsplit_once('.')?.1;
        self.defaults.get(extension).map(String::as_str)
    }
}

fn normalise(part_name: &str) -> String {
    part_name.trim_start_matches('/').to_ascii_lowercase()
}

#[cfg(test)]
mod tests {
    use super::*;

    const XML: &[u8] = br#"<?xml version="1.0" encoding="UTF-8"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="XML" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/main+xml"/>
</Types>"#;

    #[test]
    fn override_wins_over_default() {
        let table = ContentTypes::parse(XML).expect("parses");
        assert_eq!(
            table.content_type_of("word/document.xml"),
            Some("application/main+xml")
        );
        assert_eq!(
            table.content_type_of("/Word/Document.XML"),
            Some("application/main+xml")
        );
    }

    #[test]
    fn default_applies_by_extension_whatever_the_case() {
        let table = ContentTypes::parse(XML).expect("parses");
        assert_eq!(
            table.content_type_of("word/styles.xml"),
            Some("application/xml")
        );
        assert_eq!(table.content_type_of("media/image1.png"), None);
        assert_eq!(table.content_type_of("no-extension"), None);
    }

    #[test]
    fn broken_xml_is_reported() {
        assert!(ContentTypes::parse(b"<Types><Default Extension=></Types>").is_err());
    }
}
