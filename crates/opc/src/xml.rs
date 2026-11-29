//! The one place that touches the XML parser, so the rest of the crate reads
//! elements and attributes without caring how they are tokenised.
//!
//! Custom entities are never expanded: only the five predefined XML entities
//! are resolved, which rules out entity-expansion attacks.

use std::borrow::Cow;

use quick_xml::events::Event;
use quick_xml::{Reader, XmlVersion};

use crate::OpcError;

/// An element's local name and its attributes, keyed by local attribute name.
pub struct Element<'a> {
    pub name: &'a str,
    pub attributes: Vec<(String, String)>,
}

impl Element<'_> {
    pub fn attribute(&self, name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.as_str())
    }
}

/// Decodes a part to text. OPC allows UTF-8 and UTF-16, each with or without a BOM.
pub fn decode<'a>(part_name: &str, bytes: &'a [u8]) -> Result<Cow<'a, str>, OpcError> {
    let invalid = |reason: &str| OpcError::InvalidXml {
        name: part_name.to_string(),
        reason: reason.to_string(),
    };
    let utf16 = |bytes: &[u8], big_endian: bool| {
        if !bytes.len().is_multiple_of(2) {
            return Err(invalid("UTF-16 text has an odd number of bytes"));
        }
        let units: Vec<u16> = bytes
            .as_chunks::<2>()
            .0
            .iter()
            .map(|pair| {
                if big_endian {
                    u16::from_be_bytes(*pair)
                } else {
                    u16::from_le_bytes(*pair)
                }
            })
            .collect();
        String::from_utf16(&units)
            .map(Cow::Owned)
            .map_err(|_| invalid("text is not valid UTF-16"))
    };
    match bytes {
        [0xEF, 0xBB, 0xBF, rest @ ..] => std::str::from_utf8(rest)
            .map(Cow::Borrowed)
            .map_err(|_| invalid("text is not valid UTF-8")),
        [0xFF, 0xFE, rest @ ..] => utf16(rest, false),
        [0xFE, 0xFF, rest @ ..] => utf16(rest, true),
        _ => std::str::from_utf8(bytes)
            .map(Cow::Borrowed)
            .map_err(|_| invalid("text is not valid UTF-8")),
    }
}

/// Calls `visit` for every element start in the part, in document order.
pub fn for_each_element(
    part_name: &str,
    bytes: &[u8],
    mut visit: impl FnMut(Element<'_>),
) -> Result<(), OpcError> {
    let invalid = |reason: String| OpcError::InvalidXml {
        name: part_name.to_string(),
        reason,
    };
    let text = decode(part_name, bytes)?;
    let mut reader = Reader::from_str(&text);
    loop {
        let event = reader.read_event().map_err(|e| invalid(e.to_string()))?;
        match event {
            Event::Start(ref start) | Event::Empty(ref start) => {
                let mut attributes = Vec::new();
                for attribute in start.attributes() {
                    let attribute = attribute.map_err(|e| invalid(e.to_string()))?;
                    let value = attribute
                        .normalized_value(XmlVersion::Implicit1_0)
                        .map_err(|e| invalid(e.to_string()))?
                        .into_owned();
                    let key = attribute.key.local_name();
                    let key: &str = key.as_ref();
                    attributes.push((key.to_string(), value));
                }
                let local = start.local_name();
                visit(Element {
                    name: local.as_ref(),
                    attributes,
                });
            }
            Event::Eof => return Ok(()),
            _ => {}
        }
    }
}

/// Checks that a part is well-formed XML from start to end.
pub fn check_well_formed(part_name: &str, bytes: &[u8]) -> Result<(), OpcError> {
    for_each_element(part_name, bytes, |_| {})
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn decodes_utf8_with_bom_and_utf16() {
        assert_eq!(decode("p", b"\xEF\xBB\xBF<a/>").expect("utf8"), "<a/>");
        let le: Vec<u8> = [0xFF, 0xFE]
            .into_iter()
            .chain("<a/>".encode_utf16().flat_map(u16::to_le_bytes))
            .collect();
        assert_eq!(decode("p", &le).expect("utf16le"), "<a/>");
        let be: Vec<u8> = [0xFE, 0xFF]
            .into_iter()
            .chain("<a/>".encode_utf16().flat_map(u16::to_be_bytes))
            .collect();
        assert_eq!(decode("p", &be).expect("utf16be"), "<a/>");
        assert!(decode("p", &[0xC3, 0x28]).is_err());
    }

    #[test]
    fn custom_entities_are_not_expanded() {
        let bomb = br#"<?xml version="1.0"?><!DOCTYPE a [<!ENTITY x "xxxxxxxxxx">]><a b="&x;"/>"#;
        assert!(check_well_formed("p", bomb).is_err());
    }

    #[test]
    fn mismatched_tags_are_reported() {
        assert!(check_well_formed("p", b"<a><b></a>").is_err());
        assert!(check_well_formed("p", b"<a><b/></a>").is_ok());
    }
}
