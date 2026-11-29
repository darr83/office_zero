//! A small XML tree that remembers where every element came from.
//!
//! WordprocessingML is read into this tree once. Each element keeps the byte
//! range it occupied in the original text, so anything Office Zero does not
//! understand can be written back exactly as it was found. Element and
//! attribute names are also given a canonical prefix (`w:`, `r:`, `a:` and so
//! on) worked out from the namespace declarations, so the rest of the code
//! never depends on which prefixes a producer chose.
//!
//! Only the five predefined entities and character references are expanded.
//! A document type declaration is refused, which rules out entity expansion
//! attacks.

use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;

/// Deepest nesting accepted. Real documents stay far below this.
const MAX_DEPTH: usize = 256;

/// Namespaces with the prefix Office Zero always uses for them.
pub const KNOWN_NAMESPACES: &[(&str, &str)] = &[
    (
        "w",
        "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    ),
    (
        "r",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    ),
    (
        "wp",
        "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    ),
    ("a", "http://schemas.openxmlformats.org/drawingml/2006/main"),
    (
        "pic",
        "http://schemas.openxmlformats.org/drawingml/2006/picture",
    ),
    (
        "mc",
        "http://schemas.openxmlformats.org/markup-compatibility/2006",
    ),
    (
        "m",
        "http://schemas.openxmlformats.org/officeDocument/2006/math",
    ),
    ("v", "urn:schemas-microsoft-com:vml"),
    ("o", "urn:schemas-microsoft-com:office:office"),
    ("w10", "urn:schemas-microsoft-com:office:word"),
    (
        "w14",
        "http://schemas.microsoft.com/office/word/2010/wordml",
    ),
    (
        "w15",
        "http://schemas.microsoft.com/office/word/2012/wordml",
    ),
    (
        "wp14",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing",
    ),
    (
        "wps",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    ),
    (
        "wpg",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup",
    ),
    (
        "wpc",
        "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas",
    ),
    (
        "c",
        "http://schemas.openxmlformats.org/drawingml/2006/chart",
    ),
    (
        "dgm",
        "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    ),
    ("xml", "http://www.w3.org/XML/1998/namespace"),
];

/// The WordprocessingML namespace used by ISO 29500 Strict documents.
pub const STRICT_W: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

#[derive(Debug, Clone, PartialEq, Eq)]
pub enum XChild {
    El(XNode),
    Text(String),
}

#[derive(Debug, Clone, PartialEq, Eq)]
pub struct XNode {
    /// Name as written in the file.
    pub raw_name: String,
    /// Name with the canonical prefix, for example `w:p`.
    pub name: String,
    /// Attributes with canonical names and unescaped values. Namespace
    /// declarations are not included.
    pub attrs: Vec<(String, String)>,
    /// Namespace declarations made on this element, as `(prefix, uri)`.
    /// The default namespace has an empty prefix.
    pub ns_decls: Vec<(String, String)>,
    pub children: Vec<XChild>,
    /// Byte range of the whole element in the source text.
    pub start: usize,
    pub end: usize,
    /// Byte offset just after the start tag.
    pub head_end: usize,
    /// Byte offset of the end tag (equal to `end` for an empty element).
    pub tail_start: usize,
}

impl XNode {
    pub fn attr(&self, name: &str) -> Option<&str> {
        self.attrs
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.as_str())
    }

    pub fn elements(&self) -> impl Iterator<Item = &XNode> {
        self.children.iter().filter_map(|child| match child {
            XChild::El(node) => Some(node),
            XChild::Text(_) => None,
        })
    }

    pub fn child(&self, name: &str) -> Option<&XNode> {
        self.elements().find(|node| node.name == name)
    }

    /// Every descendant element, depth first.
    pub fn descendants(&self) -> Vec<&XNode> {
        let mut found = Vec::new();
        let mut stack: Vec<&XNode> = self.elements().collect();
        stack.reverse();
        while let Some(node) = stack.pop() {
            found.push(node);
            let mut children: Vec<&XNode> = node.elements().collect();
            children.reverse();
            stack.extend(children);
        }
        found
    }

    /// All text inside, in order.
    pub fn text(&self) -> String {
        let mut out = String::new();
        collect_text(self, &mut out);
        out
    }
}

fn collect_text(node: &XNode, out: &mut String) {
    for child in &node.children {
        match child {
            XChild::Text(text) => out.push_str(text),
            XChild::El(inner) => collect_text(inner, out),
        }
    }
}

/// A parsed part: the source text and its root element.
#[derive(Debug, Clone)]
pub struct XDoc {
    pub source: String,
    pub root: XNode,
}

impl XDoc {
    /// The original text of an element, exactly as it was in the file.
    pub fn raw(&self, node: &XNode) -> &str {
        &self.source[node.start..node.end]
    }

    /// The original text of an element, with namespace declarations from its
    /// ancestors (other than the root) copied onto it, so it can be moved to
    /// another place in the same part and still mean the same thing.
    pub fn raw_portable(&self, node: &XNode, ancestors: &[&XNode]) -> String {
        let raw = self.raw(node);
        let mut extra = String::new();
        for ancestor in ancestors.iter().skip(1) {
            for (prefix, uri) in &ancestor.ns_decls {
                let declared_here = node.ns_decls.iter().any(|(p, _)| p == prefix)
                    || extra.contains(&format!(" xmlns:{prefix}="));
                if !declared_here {
                    let attr = if prefix.is_empty() {
                        "xmlns".to_string()
                    } else {
                        format!("xmlns:{prefix}")
                    };
                    extra.push_str(&format!(" {attr}=\"{}\"", escape_attr(uri)));
                }
            }
        }
        if extra.is_empty() {
            return raw.to_string();
        }
        let name_end = 1 + node.raw_name.len();
        format!("{}{}{}", &raw[..name_end], extra, &raw[name_end..])
    }
}

/// Parses XML text into a tree.
pub fn parse(source: String) -> Result<XDoc, String> {
    let root = parse_tree(&source)?;
    Ok(XDoc { source, root })
}

struct Open {
    node: XNode,
    /// Namespace bindings in scope after this element's declarations.
    scope_len: usize,
}

fn parse_tree(source: &str) -> Result<XNode, String> {
    let mut reader = Reader::from_str(source);
    reader.config_mut().check_end_names = true;
    // Prefix bindings in scope, innermost last.
    let mut scope: Vec<(String, String)> = Vec::new();
    let mut stack: Vec<Open> = Vec::new();
    let mut root: Option<XNode> = None;

    loop {
        let position = reader.buffer_position() as usize;
        let event = reader.read_event().map_err(|e| e.to_string())?;
        let after = reader.buffer_position() as usize;
        match event {
            Event::Start(ref start) | Event::Empty(ref start) => {
                if root.is_some() {
                    return Err("content after the root element".into());
                }
                if stack.len() >= MAX_DEPTH {
                    return Err("elements are nested too deeply".into());
                }
                let empty = matches!(event, Event::Empty(_));
                let scope_before = scope.len();
                let node = start_node(start, &mut scope, position, after)?;
                if empty {
                    let mut node = node;
                    node.end = after;
                    node.tail_start = after;
                    scope.truncate(scope_before);
                    attach(&mut stack, &mut root, node);
                } else {
                    stack.push(Open {
                        node,
                        scope_len: scope_before,
                    });
                }
            }
            Event::End(_) => {
                let Some(open) = stack.pop() else {
                    return Err("unexpected end tag".into());
                };
                scope.truncate(open.scope_len);
                let mut node = open.node;
                node.tail_start = position;
                node.end = after;
                attach(&mut stack, &mut root, node);
            }
            Event::Text(text) => {
                if let Some(open) = stack.last_mut() {
                    push_text(&mut open.node, &text.xml10_content());
                }
            }
            Event::CData(data) => {
                if let Some(open) = stack.last_mut() {
                    let text = data.into_inner().into_owned();
                    push_text(&mut open.node, &text);
                }
            }
            Event::GeneralRef(reference) => {
                let Some(open) = stack.last_mut() else {
                    continue;
                };
                if reference.is_char_ref() {
                    let ch = reference
                        .resolve_char_ref()
                        .map_err(|e| e.to_string())?
                        .ok_or("bad character reference")?;
                    push_text(&mut open.node, ch.encode_utf8(&mut [0; 4]));
                } else {
                    let name = reference.xml10_content();
                    let resolved = quick_xml::escape::resolve_predefined_entity(&name)
                        .ok_or_else(|| format!("unknown entity &{name};"))?;
                    push_text(&mut open.node, resolved);
                }
            }
            Event::DocType(_) => return Err("document type declarations are not allowed".into()),
            Event::Eof => break,
            Event::Comment(_) | Event::Decl(_) | Event::PI(_) => {}
        }
    }
    if !stack.is_empty() {
        return Err("the part ends before its elements are closed".into());
    }
    root.ok_or_else(|| "the part has no root element".into())
}

fn push_text(node: &mut XNode, text: &str) {
    if let Some(XChild::Text(existing)) = node.children.last_mut() {
        existing.push_str(text);
    } else {
        node.children.push(XChild::Text(text.to_string()));
    }
}

fn attach(stack: &mut [Open], root: &mut Option<XNode>, node: XNode) {
    match stack.last_mut() {
        Some(parent) => parent.node.children.push(XChild::El(node)),
        None => *root = Some(node),
    }
}

fn start_node(
    start: &BytesStart<'_>,
    scope: &mut Vec<(String, String)>,
    position: usize,
    after: usize,
) -> Result<XNode, String> {
    let raw_name = start.name().as_ref().to_string();
    let mut ns_decls = Vec::new();
    let mut plain = Vec::new();
    for attribute in start.attributes() {
        let attribute = attribute.map_err(|e| e.to_string())?;
        let key = attribute.key.as_ref().to_string();
        let value = attribute
            .normalized_value(quick_xml::XmlVersion::Implicit1_0)
            .map_err(|e| e.to_string())?
            .into_owned();
        if key == "xmlns" {
            ns_decls.push((String::new(), value));
        } else if let Some(prefix) = key.strip_prefix("xmlns:") {
            ns_decls.push((prefix.to_string(), value));
        } else {
            plain.push((key, value));
        }
    }
    scope.extend(ns_decls.iter().cloned());
    let name = canonical(&raw_name, scope, true);
    let attrs = plain
        .into_iter()
        .map(|(key, value)| (canonical(&key, scope, false), value))
        .collect();
    Ok(XNode {
        raw_name,
        name,
        attrs,
        ns_decls,
        children: Vec::new(),
        start: position,
        end: after,
        head_end: after,
        tail_start: after,
    })
}

/// Rewrites a qualified name to use the canonical prefix for its namespace.
fn canonical(name: &str, scope: &[(String, String)], is_element: bool) -> String {
    let (prefix, local) = match name.split_once(':') {
        Some((prefix, local)) => (prefix, local),
        None => {
            // Unprefixed attributes have no namespace; unprefixed elements
            // take the default namespace.
            if !is_element {
                return name.to_string();
            }
            ("", name)
        }
    };
    if prefix == "xml" {
        return format!("xml:{local}");
    }
    let uri = scope
        .iter()
        .rev()
        .find(|(p, _)| p == prefix)
        .map(|(_, uri)| uri.as_str());
    match uri.and_then(canonical_prefix) {
        Some(known) => format!("{known}:{local}"),
        None => name.to_string(),
    }
}

pub fn canonical_prefix(uri: &str) -> Option<&'static str> {
    KNOWN_NAMESPACES
        .iter()
        .find(|(_, known)| *known == uri)
        .map(|(prefix, _)| *prefix)
}

pub fn namespace_of(prefix: &str) -> Option<&'static str> {
    KNOWN_NAMESPACES
        .iter()
        .find(|(known, _)| *known == prefix)
        .map(|(_, uri)| *uri)
}

/// Escapes text for use inside an element.
pub fn escape_text(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            // Characters XML 1.0 cannot carry are dropped.
            c if (c as u32) < 0x20 && c != '\t' && c != '\n' && c != '\r' => {}
            c => out.push(c),
        }
    }
    out
}

/// Escapes text for use inside a double-quoted attribute.
pub fn escape_attr(text: &str) -> String {
    let mut out = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\t' => out.push_str("&#9;"),
            '\n' => out.push_str("&#10;"),
            '\r' => out.push_str("&#13;"),
            c if (c as u32) < 0x20 => {}
            c => out.push(c),
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn keeps_spans_and_canonical_names() {
        let source = r#"<?xml version="1.0"?><x:document xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><x:body><x:p x:rsidR="00A1"><x:r><x:t>a &amp; b&#33;</x:t></x:r></x:p></x:body></x:document>"#;
        let doc = parse(source.to_string()).expect("parses");
        assert_eq!(doc.root.name, "w:document");
        let body = doc.root.child("w:body").expect("body");
        let p = body.child("w:p").expect("p");
        assert_eq!(p.attr("w:rsidR"), Some("00A1"));
        assert_eq!(p.text(), "a & b!");
        assert!(doc.raw(p).starts_with("<x:p x:rsidR"));
        assert!(doc.raw(p).ends_with("</x:p>"));
    }

    #[test]
    fn refuses_doctype_and_unknown_entities() {
        assert!(parse("<!DOCTYPE a [<!ENTITY x \"y\">]><a>&x;</a>".into()).is_err());
        assert!(parse("<a>&x;</a>".into()).is_err());
        assert!(parse("<a><b></a>".into()).is_err());
    }

    #[test]
    fn portable_raw_copies_ancestor_declarations() {
        let source = r#"<root xmlns:w="urn:w"><w:p xmlns:q="urn:q"><q:thing/></w:p></root>"#;
        let doc = parse(source.to_string()).expect("parses");
        let p = doc.root.child("w:p").expect("p");
        let thing = p.elements().next().expect("thing");
        let raw = doc.raw_portable(thing, &[&doc.root, p]);
        assert_eq!(raw, r#"<q:thing xmlns:q="urn:q"/>"#);
    }

    #[test]
    fn deep_nesting_is_refused() {
        let deep = "<a>".repeat(300) + &"</a>".repeat(300);
        assert!(parse(deep).is_err());
    }
}
