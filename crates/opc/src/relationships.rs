use crate::{xml, OpcError};

/// Whether a relationship points inside the package or out to the world.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum TargetMode {
    Internal,
    External,
}

/// One `<Relationship>` entry of a `.rels` part.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct Relationship {
    pub id: String,
    pub rel_type: String,
    pub target: String,
    pub mode: TargetMode,
}

impl Relationship {
    /// Parses every relationship in a `.rels` part. `part_name` is only used in errors.
    pub fn parse_all(part_name: &str, bytes: &[u8]) -> Result<Vec<Relationship>, OpcError> {
        let mut found = Vec::new();
        xml::for_each_element(part_name, bytes, |element| {
            if element.name != "Relationship" {
                return;
            }
            let text = |name: &str| element.attribute(name).unwrap_or_default().to_string();
            let external = element
                .attribute("TargetMode")
                .is_some_and(|mode| mode.eq_ignore_ascii_case("External"));
            found.push(Relationship {
                id: text("Id"),
                rel_type: text("Type"),
                target: text("Target"),
                mode: if external {
                    TargetMode::External
                } else {
                    TargetMode::Internal
                },
            });
        })?;
        Ok(found)
    }

    /// Resolves an internal target against the part that owns the relationship.
    ///
    /// Returns `None` for external targets and for targets that try to climb
    /// out of the package.
    pub fn resolve(&self, source_part: &str) -> Option<String> {
        if self.mode == TargetMode::External {
            return None;
        }
        let mut segments: Vec<&str> = if self.target.starts_with('/') {
            Vec::new()
        } else {
            let mut base: Vec<&str> = source_part.split('/').collect();
            base.pop();
            base
        };
        for segment in self.target.split('/') {
            match segment {
                "" | "." => {}
                ".." => {
                    segments.pop()?;
                }
                other => segments.push(other),
            }
        }
        Some(segments.join("/"))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn rel(target: &str, mode: TargetMode) -> Relationship {
        Relationship {
            id: "rId1".into(),
            rel_type: "t".into(),
            target: target.into(),
            mode,
        }
    }

    #[test]
    fn parses_internal_and_external() {
        let xml = br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="a" Target="word/document.xml"/>
<Relationship Id="rId2" Type="b" Target="https://example.com/?a=1&amp;b=2" TargetMode="External"/>
</Relationships>"#;
        let rels = Relationship::parse_all("_rels/.rels", xml).expect("parses");
        assert_eq!(rels.len(), 2);
        assert_eq!(rels[0].mode, TargetMode::Internal);
        assert_eq!(rels[1].mode, TargetMode::External);
        assert_eq!(rels[1].target, "https://example.com/?a=1&b=2");
    }

    #[test]
    fn resolves_relative_and_absolute_targets() {
        let internal = TargetMode::Internal;
        assert_eq!(
            rel("word/document.xml", internal).resolve(""),
            Some("word/document.xml".into())
        );
        assert_eq!(
            rel("../media/a.png", internal).resolve("word/document.xml"),
            Some("media/a.png".into())
        );
        assert_eq!(
            rel("/xl/workbook.xml", internal).resolve("anything/here.xml"),
            Some("xl/workbook.xml".into())
        );
    }

    #[test]
    fn refuses_to_leave_the_package() {
        assert_eq!(
            rel("../../etc/passwd", TargetMode::Internal).resolve("word/document.xml"),
            None
        );
        assert_eq!(
            rel("https://example.com", TargetMode::External).resolve(""),
            None
        );
    }
}
