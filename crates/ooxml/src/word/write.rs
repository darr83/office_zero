//! Writing an edited [`WordDocument`] back into its package.
//!
//! Only the main document part is rewritten. Blocks the user did not change
//! are copied from the opened file byte for byte. Everything else in the
//! package stays as it was, except for additions: new pictures, new links,
//! new lists and built-in styles the document now uses. Nothing is removed.

use std::collections::{BTreeSet, HashMap, HashSet};

use oz_opc::{rels_part_name, Compression, Package, Part, CONTENT_TYPES_PART};

use super::dom::{self, escape_attr, escape_text, XDoc, XNode};
use super::library;
use super::model::*;
use super::read::{self, REL_HYPERLINK, REL_IMAGE, REL_NUMBERING, REL_STYLES};
use super::WordError;

const CT_NUMBERING: &str =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml";
const CT_STYLES: &str = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml";

/// A picture added in this session.
#[derive(Debug, Clone)]
pub struct PendingMedia {
    pub data: Vec<u8>,
    pub content_type: String,
    pub extension: String,
    /// Where it went on a previous save: part name and relationship id.
    pub saved: Option<(String, String)>,
}

/// What a writing session remembers between saves.
///
/// Blocks are copied from the file as it was opened (`base`), which never
/// changes. Additions made by one save are remembered so the next save reuses
/// them instead of adding them again.
#[derive(Debug, Clone)]
pub struct SaveState {
    main: String,
    base: XDoc,
    base_blocks: HashMap<u32, Block>,
    base_section: Vec<El>,
    list_map: HashMap<i64, i64>,
    link_rels: HashMap<String, String>,
    pub media: HashMap<String, PendingMedia>,
}

impl SaveState {
    /// Remembers the package as opened.
    pub fn new(package: &Package) -> Result<Self, WordError> {
        let main = read::main_part(package)?;
        let base = read::parse_part(package, &main)?;
        let document = read::read(package)?;
        let mut base_blocks = HashMap::new();
        for block in document.body {
            let src = match &block {
                Block::P(p) => p.src,
                Block::Table(t) => t.src,
                Block::Sdt(s) => s.src,
                Block::Opaque(o) => o.src,
                Block::Verbatim { .. } => None,
            };
            if let Some(src) = src {
                base_blocks.insert(src, block);
            }
        }
        Ok(SaveState {
            main,
            base,
            base_blocks,
            base_section: document.section,
            list_map: HashMap::new(),
            link_rels: HashMap::new(),
            media: HashMap::new(),
        })
    }

    fn base_body(&self) -> Option<&XNode> {
        self.base.root.child("w:body")
    }

    fn base_child(&self, src: u32) -> Option<&XNode> {
        self.base_body()?.elements().nth(src as usize)
    }
}

/// Applies a save request to the package.
pub fn save(
    package: &mut Package,
    state: &mut SaveState,
    request: &SaveRequest,
) -> Result<(), WordError> {
    let main = state.main.clone();
    let mut rels = RelsEditor::load(package, &main)?;
    let mut types = TypesEditor::load(package)?;

    let mut body = request.body.clone();
    apply_lists(
        package,
        state,
        &mut rels,
        &mut types,
        &request.new_lists,
        &mut body,
    )?;
    // Only blocks that changed can bring in a style the file lacks: a file that
    // already refers to a style it does not define is left as it was.
    let changed: Vec<Block> = body
        .iter()
        .filter(|block| {
            let src = match block {
                Block::P(p) => p.src,
                Block::Table(t) => t.src,
                Block::Sdt(s) => s.src,
                Block::Opaque(o) => o.src,
                Block::Verbatim { .. } => return false,
            };
            !src.is_some_and(|src| state.base_blocks.get(&src) == Some(*block))
        })
        .cloned()
        .collect();
    add_missing_styles(package, &main, &mut rels, &mut types, &changed)?;

    let mut writer = Writer {
        state,
        rels: &mut rels,
        types: &mut types,
        new_parts: Vec::new(),
        next_drawing_id: 0,
    };
    writer.next_drawing_id = max_drawing_id(&writer.state.base) + 1;
    let xml = writer.document(&body, &request.section)?;
    let new_parts = std::mem::take(&mut writer.new_parts);

    dom::parse(xml.clone()).map_err(|reason| {
        WordError::Xml(
            main.clone(),
            format!("Office Zero wrote XML it cannot read back: {reason}"),
        )
    })?;

    package.replace_part(&main, xml.into_bytes())?;
    for part in new_parts {
        package.add_part(part)?;
    }
    rels.store(package)?;
    types.store(package)?;
    Ok(())
}

struct Writer<'a> {
    state: &'a mut SaveState,
    rels: &'a mut RelsEditor,
    types: &'a mut TypesEditor,
    new_parts: Vec<Part>,
    next_drawing_id: u64,
}

impl Writer<'_> {
    fn document(&mut self, body: &[Block], section: &[El]) -> Result<String, WordError> {
        let base = self.state.base.clone();
        let root = &base.root;
        let body_node = root.child("w:body").ok_or_else(|| {
            WordError::Xml(self.state.main.clone(), "there is no document body".into())
        })?;
        let mut blocks = String::with_capacity(base.source.len() + 1024);
        for block in body {
            self.block(block, &mut blocks, true)?;
        }
        let mut out = String::with_capacity(blocks.len() + 4096);
        out.push_str(&root_start_tag(&base, &blocks));
        out.push_str(&base.source[root.head_end..body_node.start]);
        out.push_str(&base.source[body_node.start..body_node.head_end]);
        out.push_str(&blocks);
        let original_section = body_node.child("w:sectPr");
        match original_section {
            Some(node) if section == self.state.base_section.as_slice() => {
                out.push_str(base.raw(node))
            }
            _ => {
                let attrs = original_section
                    .map(|n| n.attrs.clone())
                    .unwrap_or_default();
                write_container("w:sectPr", &attrs, section, &mut out);
            }
        }
        out.push_str(&format!("</{}>", body_node.raw_name));
        out.push_str(&base.source[body_node.end..]);
        Ok(out)
    }

    fn block(&mut self, block: &Block, out: &mut String, top: bool) -> Result<(), WordError> {
        let src = match block {
            Block::Verbatim { src } => Some(*src),
            Block::P(p) if top => p
                .src
                .filter(|s| self.state.base_blocks.get(s) == Some(block)),
            Block::Table(t) if top => t
                .src
                .filter(|s| self.state.base_blocks.get(s) == Some(block)),
            Block::Sdt(s) if top => s
                .src
                .filter(|src| self.state.base_blocks.get(src) == Some(block)),
            Block::Opaque(o) if top => o
                .src
                .filter(|s| self.state.base_blocks.get(s) == Some(block)),
            _ => None,
        };
        if let Some(src) = src {
            let node = self.state.base_child(src).ok_or_else(|| {
                WordError::Request(format!("block {src} is not in the opened document"))
            })?;
            let body = self.state.base_body().expect("body exists");
            out.push_str(
                &self
                    .state
                    .base
                    .raw_portable(node, &[&self.state.base.root, body]),
            );
            return Ok(());
        }
        match block {
            Block::Verbatim { .. } => unreachable!("handled above"),
            Block::P(p) => self.paragraph(p, out),
            Block::Table(t) => self.table(t, out)?,
            Block::Sdt(s) => {
                out.push_str(&s.head);
                for inner in &s.blocks {
                    self.block(inner, out, false)?;
                }
                out.push_str(&s.tail);
            }
            Block::Opaque(o) => out.push_str(&o.xml),
        }
        Ok(())
    }

    fn paragraph(&mut self, p: &Paragraph, out: &mut String) {
        out.push_str("<w:p");
        write_attrs(&p.attrs, out);
        out.push('>');
        if !p.ppr.is_empty() {
            write_container("w:pPr", &[], &p.ppr, out);
        }
        self.inlines(&p.content, out);
        out.push_str("</w:p>");
    }

    fn inlines(&mut self, inlines: &[Inline], out: &mut String) {
        let mut run: Option<OpenRun> = None;
        for inline in inlines {
            let piece = match inline {
                Inline::Text { text, rpr, ra } => Some((rpr, ra, RunChild::Text(text.clone()))),
                Inline::Break { br, rpr, ra } => Some((rpr, ra, RunChild::Break(br.clone()))),
                Inline::Image(image) => {
                    let xml = self.image(image);
                    Some((&image.rpr, &image.ra, RunChild::Xml(xml)))
                }
                _ => None,
            };
            match piece {
                Some((rpr, ra, child)) => match &mut run {
                    Some(open) if &open.rpr == rpr && &open.ra == ra => open.children.push(child),
                    _ => {
                        if let Some(open) = run.take() {
                            open.write(out);
                        }
                        run = Some(OpenRun {
                            rpr: rpr.clone(),
                            ra: ra.clone(),
                            children: vec![child],
                        });
                    }
                },
                None => {
                    if let Some(open) = run.take() {
                        open.write(out);
                    }
                    match inline {
                        Inline::Opaque { xml, .. } => out.push_str(xml),
                        Inline::Link(link) => self.link(link, out),
                        _ => unreachable!("runs are handled above"),
                    }
                }
            }
        }
        if let Some(open) = run.take() {
            open.write(out);
        }
    }

    fn link(&mut self, link: &Link, out: &mut String) {
        let mut attrs = link.attrs.clone();
        let existing = attrs
            .iter()
            .find(|(k, _)| k == "r:id")
            .and_then(|(_, id)| self.rels.target_of(id));
        if let Some(url) = &link.url {
            let keep = existing.as_deref() == Some(url.as_str());
            if !keep {
                let id = match self.state.link_rels.get(url) {
                    Some(id) => id.clone(),
                    None => {
                        let id = self.rels.add(REL_HYPERLINK, url, true);
                        self.state.link_rels.insert(url.clone(), id.clone());
                        id
                    }
                };
                attrs.retain(|(k, _)| k != "r:id");
                attrs.insert(0, ("r:id".into(), id));
            }
        }
        out.push_str("<w:hyperlink");
        write_attrs(&attrs, out);
        out.push('>');
        self.inlines(&link.content, out);
        out.push_str("</w:hyperlink>");
    }

    /// The `w:drawing` XML for a picture.
    fn image(&mut self, image: &Image) -> String {
        if let (Some(xml), Some(_)) = (&image.xml, &image.rid) {
            return resize_drawing(xml, image.cx, image.cy);
        }
        let Some(key) = &image.media else {
            return String::new();
        };
        let Some(media) = self.state.media.get(key).cloned() else {
            return String::new();
        };
        let rid = match &media.saved {
            Some((_, rid)) => rid.clone(),
            None => {
                let mut n = 1;
                let part = loop {
                    let candidate = format!("word/media/oz-image{n}.{}", media.extension);
                    let taken = self.rels.package_has(&candidate)
                        || self
                            .new_parts
                            .iter()
                            .any(|p| p.name.eq_ignore_ascii_case(&candidate));
                    if !taken {
                        break candidate;
                    }
                    n += 1;
                };
                let target = part.trim_start_matches("word/").to_string();
                let rid = self.rels.add(REL_IMAGE, &target, false);
                self.types
                    .ensure_default(&media.extension, &media.content_type);
                self.new_parts.push(Part {
                    name: part.clone(),
                    data: media.data.clone(),
                    compression: Compression::Stored,
                });
                if let Some(entry) = self.state.media.get_mut(key) {
                    entry.saved = Some((part, rid.clone()));
                }
                rid
            }
        };
        let id = self.next_drawing_id;
        self.next_drawing_id += 1;
        let descr = escape_attr(&image.descr);
        let (cx, cy) = (image.cx.max(1), image.cy.max(1));
        format!(
            concat!(
                r#"<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>"#,
                r#"<wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="{id}" name="Picture {id}" descr="{descr}"/>"#,
                r#"<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr>"#,
                r#"<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
                r#"<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="Picture {id}"/><pic:cNvPicPr/></pic:nvPicPr>"#,
                r#"<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>"#,
                r#"<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>"#,
                r#"</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"#
            ),
            cx = cx,
            cy = cy,
            id = id,
            descr = descr,
            rid = rid
        )
    }

    fn table(&mut self, table: &Table, out: &mut String) -> Result<(), WordError> {
        out.push_str("<w:tbl");
        write_attrs(&table.attrs, out);
        out.push('>');
        write_container("w:tblPr", &[], &table.tblpr, out);
        out.push_str("<w:tblGrid>");
        for width in &table.grid {
            out.push_str(&format!(r#"<w:gridCol w:w="{width}"/>"#));
        }
        out.push_str("</w:tblGrid>");

        let columns = table.grid.len();
        // For each grid column, the cell above still covering it: (rows left, cell).
        let mut covering: Vec<Option<(u32, &Cell)>> = vec![None; columns];
        for row in &table.rows {
            out.push_str("<w:tr");
            write_attrs(&row.attrs, out);
            out.push('>');
            if let Some(ex) = &row.tblpr_ex {
                write_container("w:tblPrEx", &[], ex, out);
            }
            if !row.trpr.is_empty() {
                write_container("w:trPr", &[], &row.trpr, out);
            }
            let mut cells = row.cells.iter();
            let mut column = 0;
            while column < columns {
                if let Some((left, origin)) = covering[column] {
                    let span = origin.colspan.max(1) as usize;
                    let mut tcpr = origin.tcpr.clone();
                    if span > 1 {
                        tcpr.push(attr_el("w:gridSpan", "w:val", &span.to_string()));
                    }
                    tcpr.push(El::new("w:vMerge"));
                    out.push_str("<w:tc>");
                    write_container("w:tcPr", &[], &tcpr, out);
                    out.push_str("<w:p/></w:tc>");
                    for slot in covering.iter_mut().skip(column).take(span) {
                        *slot = if left > 1 {
                            Some((left - 1, origin))
                        } else {
                            None
                        };
                    }
                    column += span;
                    continue;
                }
                let Some(cell) = cells.next() else {
                    // A short row: fill it so Word sees a whole grid.
                    out.push_str("<w:tc><w:p/></w:tc>");
                    column += 1;
                    continue;
                };
                let span = (cell.colspan.max(1) as usize).min(columns - column);
                let mut tcpr = cell.tcpr.clone();
                if span > 1 {
                    tcpr.push(attr_el("w:gridSpan", "w:val", &span.to_string()));
                }
                if cell.rowspan > 1 {
                    tcpr.push(attr_el("w:vMerge", "w:val", "restart"));
                    for slot in covering.iter_mut().skip(column).take(span) {
                        *slot = Some((cell.rowspan - 1, cell));
                    }
                }
                out.push_str("<w:tc");
                write_attrs(&cell.attrs, out);
                out.push('>');
                if !tcpr.is_empty() {
                    write_container("w:tcPr", &[], &tcpr, out);
                }
                for block in &cell.blocks {
                    self.block(block, out, false)?;
                }
                if !matches!(cell.blocks.last(), Some(Block::P(_))) {
                    out.push_str("<w:p/>");
                }
                out.push_str("</w:tc>");
                column += span;
            }
            out.push_str("</w:tr>");
        }
        out.push_str("</w:tbl>");
        Ok(())
    }
}

struct OpenRun {
    rpr: Vec<El>,
    ra: Attrs,
    children: Vec<RunChild>,
}

enum RunChild {
    Text(String),
    Break(Attrs),
    Xml(String),
}

impl OpenRun {
    fn write(self, out: &mut String) {
        out.push_str("<w:r");
        write_attrs(&self.ra, out);
        out.push('>');
        if !self.rpr.is_empty() {
            write_container("w:rPr", &[], &self.rpr, out);
        }
        for child in self.children {
            match child {
                RunChild::Text(text) => write_text(&text, out),
                RunChild::Break(attrs) => {
                    out.push_str("<w:br");
                    write_attrs(&attrs, out);
                    out.push_str("/>");
                }
                RunChild::Xml(xml) => out.push_str(&xml),
            }
        }
        out.push_str("</w:r>");
    }
}

fn write_text(text: &str, out: &mut String) {
    let mut plain = String::new();
    let flush = |plain: &mut String, out: &mut String| {
        if plain.is_empty() {
            return;
        }
        let preserve = plain.starts_with(char::is_whitespace)
            || plain.ends_with(char::is_whitespace)
            || plain.contains("  ");
        out.push_str(if preserve {
            r#"<w:t xml:space="preserve">"#
        } else {
            "<w:t>"
        });
        out.push_str(&escape_text(plain));
        out.push_str("</w:t>");
        plain.clear();
    };
    for ch in text.chars() {
        let tag = match ch {
            '\t' => "<w:tab/>",
            '\u{2011}' => "<w:noBreakHyphen/>",
            '\u{00AD}' => "<w:softHyphen/>",
            '\n' => "<w:br/>",
            _ => {
                plain.push(ch);
                continue;
            }
        };
        flush(&mut plain, out);
        out.push_str(tag);
    }
    flush(&mut plain, out);
}

fn attr_el(name: &str, attr: &str, value: &str) -> El {
    El {
        n: name.into(),
        a: vec![(attr.into(), value.into())],
        c: Vec::new(),
    }
}

fn write_attrs(attrs: &[(String, String)], out: &mut String) {
    for (key, value) in attrs {
        out.push(' ');
        out.push_str(key);
        out.push_str("=\"");
        out.push_str(&escape_attr(value));
        out.push('"');
    }
}

/// Writes `<name attrs>children</name>`, with the children in schema order.
fn write_container(name: &str, attrs: &[(String, String)], children: &[El], out: &mut String) {
    out.push('<');
    out.push_str(name);
    write_attrs(attrs, out);
    if children.is_empty() {
        out.push_str("/>");
        return;
    }
    out.push('>');
    for child in sorted(name, children) {
        write_el(child, out);
    }
    out.push_str("</");
    out.push_str(name);
    out.push('>');
}

fn write_el(el: &El, out: &mut String) {
    write_container(&el.n, &el.a, &el.c, out);
}

/// Children in the order the schema requires, where Office Zero knows it.
fn sorted<'a>(parent: &str, children: &'a [El]) -> Vec<&'a El> {
    let Some(order) = schema_order(parent) else {
        return children.iter().collect();
    };
    let mut keyed: Vec<(f64, usize, &El)> = Vec::with_capacity(children.len());
    let mut last = -1.0;
    for (index, el) in children.iter().enumerate() {
        let key = match order.iter().position(|known| *known == el.n) {
            Some(position) => position as f64,
            None => last + 0.001,
        };
        last = key;
        keyed.push((key, index, el));
    }
    keyed.sort_by(|a, b| a.0.total_cmp(&b.0).then(a.1.cmp(&b.1)));
    keyed.into_iter().map(|(_, _, el)| el).collect()
}

fn schema_order(parent: &str) -> Option<&'static [&'static str]> {
    Some(match parent {
        "w:pPr" => &[
            "w:pStyle",
            "w:keepNext",
            "w:keepLines",
            "w:pageBreakBefore",
            "w:framePr",
            "w:widowControl",
            "w:numPr",
            "w:suppressLineNumbers",
            "w:pBdr",
            "w:shd",
            "w:tabs",
            "w:suppressAutoHyphens",
            "w:kinsoku",
            "w:wordWrap",
            "w:overflowPunct",
            "w:topLinePunct",
            "w:autoSpaceDE",
            "w:autoSpaceDN",
            "w:bidi",
            "w:adjustRightInd",
            "w:snapToGrid",
            "w:spacing",
            "w:ind",
            "w:contextualSpacing",
            "w:mirrorIndents",
            "w:suppressOverlap",
            "w:jc",
            "w:textDirection",
            "w:textAlignment",
            "w:textboxTightWrap",
            "w:outlineLvl",
            "w:divId",
            "w:cnfStyle",
            "w:rPr",
            "w:sectPr",
            "w:pPrChange",
        ],
        "w:rPr" => &[
            "w:ins",
            "w:del",
            "w:moveFrom",
            "w:moveTo",
            "w:rStyle",
            "w:rFonts",
            "w:b",
            "w:bCs",
            "w:i",
            "w:iCs",
            "w:caps",
            "w:smallCaps",
            "w:strike",
            "w:dstrike",
            "w:outline",
            "w:shadow",
            "w:emboss",
            "w:imprint",
            "w:noProof",
            "w:snapToGrid",
            "w:vanish",
            "w:webHidden",
            "w:color",
            "w:spacing",
            "w:w",
            "w:kern",
            "w:position",
            "w:sz",
            "w:szCs",
            "w:highlight",
            "w:u",
            "w:effect",
            "w:bdr",
            "w:shd",
            "w:fitText",
            "w:vertAlign",
            "w:rtl",
            "w:cs",
            "w:em",
            "w:lang",
            "w:eastAsianLayout",
            "w:specVanish",
            "w:oMath",
            "w:rPrChange",
        ],
        "w:sectPr" => &[
            "w:headerReference",
            "w:footerReference",
            "w:footnotePr",
            "w:endnotePr",
            "w:type",
            "w:pgSz",
            "w:pgMar",
            "w:paperSrc",
            "w:pgBorders",
            "w:lnNumType",
            "w:pgNumType",
            "w:cols",
            "w:formProt",
            "w:vAlign",
            "w:noEndnote",
            "w:titlePg",
            "w:textDirection",
            "w:bidi",
            "w:rtlGutter",
            "w:docGrid",
            "w:printerSettings",
            "w:sectPrChange",
        ],
        "w:tblPr" => &[
            "w:tblStyle",
            "w:tblpPr",
            "w:tblOverlap",
            "w:bidiVisual",
            "w:tblStyleRowBandSize",
            "w:tblStyleColBandSize",
            "w:tblW",
            "w:jc",
            "w:tblCellSpacing",
            "w:tblInd",
            "w:tblBorders",
            "w:shd",
            "w:tblLayout",
            "w:tblCellMar",
            "w:tblLook",
            "w:tblCaption",
            "w:tblDescription",
            "w:tblPrChange",
        ],
        "w:tcPr" => &[
            "w:cnfStyle",
            "w:tcW",
            "w:gridSpan",
            "w:hMerge",
            "w:vMerge",
            "w:tcBorders",
            "w:shd",
            "w:noWrap",
            "w:tcMar",
            "w:textDirection",
            "w:tcFitText",
            "w:vAlign",
            "w:hideMark",
            "w:headers",
            "w:cellIns",
            "w:cellDel",
            "w:cellMerge",
            "w:tcPrChange",
        ],
        "w:pBdr" => &[
            "w:top",
            "w:left",
            "w:bottom",
            "w:right",
            "w:between",
            "w:bar",
        ],
        "w:tblBorders" | "w:tcBorders" => &[
            "w:top",
            "w:left",
            "w:start",
            "w:bottom",
            "w:right",
            "w:end",
            "w:insideH",
            "w:insideV",
            "w:tl2br",
            "w:tr2bl",
        ],
        "w:tblCellMar" | "w:tcMar" => {
            &["w:top", "w:left", "w:start", "w:bottom", "w:right", "w:end"]
        }
        "w:numPr" => &["w:ilvl", "w:numId", "w:numberingChange", "w:ins"],
        _ => return None,
    })
}

/// The root start tag, with any namespace declarations the writer needs added.
fn root_start_tag(doc: &XDoc, body: &str) -> String {
    let root = &doc.root;
    let head = &doc.source[..root.head_end];
    let mut missing = String::new();
    for prefix in ["w", "r", "wp"] {
        let used = body.contains(&format!("<{prefix}:")) || body.contains(&format!(" {prefix}:"));
        if used && !root.ns_decls.iter().any(|(p, _)| p == prefix) {
            let uri = dom::namespace_of(prefix).unwrap_or_default();
            missing.push_str(&format!(" xmlns:{prefix}=\"{uri}\""));
        }
    }
    if missing.is_empty() {
        return head.to_string();
    }
    let close = head.len() - 1;
    format!("{}{}{}", &head[..close], missing, &head[close..])
}

fn max_drawing_id(doc: &XDoc) -> u64 {
    doc.root
        .descendants()
        .into_iter()
        .filter(|n| n.name == "wp:docPr")
        .filter_map(|n| n.attr("id").and_then(|id| id.parse::<u64>().ok()))
        .max()
        .unwrap_or(0)
}

/// Changes the size recorded in a picture's drawing XML.
fn resize_drawing(xml: &str, cx: i64, cy: i64) -> String {
    let mut out = xml.to_string();
    for local in [":extent ", ":ext "] {
        let mut from = 0;
        while let Some(found) = out[from..].find(local) {
            let start = from + found;
            let Some(tag_start) = out[..start].rfind('<') else {
                break;
            };
            let Some(tag_len) = out[start..].find('>') else {
                break;
            };
            let tag_end = start + tag_len;
            let tag = &out[tag_start..tag_end];
            // Only the element whose local name matches exactly, with a size.
            if tag.contains(" cx=\"") && tag.contains(" cy=\"") {
                let rewritten =
                    set_attr(&set_attr(tag, "cx", &cx.to_string()), "cy", &cy.to_string());
                out.replace_range(tag_start..tag_end, &rewritten);
                from = tag_start + rewritten.len();
            } else {
                from = tag_end;
            }
        }
    }
    out
}

fn set_attr(tag: &str, name: &str, value: &str) -> String {
    let needle = format!(" {name}=\"");
    match tag.find(&needle) {
        Some(at) => {
            let value_start = at + needle.len();
            let value_end = value_start + tag[value_start..].find('"').unwrap_or(0);
            format!("{}{}{}", &tag[..value_start], value, &tag[value_end..])
        }
        None => tag.to_string(),
    }
}

/// Edits a `.rels` part by adding entries, leaving existing ones as they are.
struct RelsEditor {
    part: String,
    existing: HashMap<String, (String, String)>,
    package_parts: HashSet<String>,
    added: Vec<(String, String, String, bool)>,
    original: Option<Vec<u8>>,
}

impl RelsEditor {
    fn load(package: &Package, source: &str) -> Result<Self, WordError> {
        let part = rels_part_name(source);
        let existing = package
            .relationships(source)?
            .into_iter()
            .map(|rel| (rel.id, (rel.rel_type, rel.target)))
            .collect();
        Ok(RelsEditor {
            original: package.part(&part).map(|p| p.data.clone()),
            part,
            existing,
            package_parts: package
                .parts()
                .iter()
                .map(|p| p.name.to_ascii_lowercase())
                .collect(),
            added: Vec::new(),
        })
    }

    fn package_has(&self, name: &str) -> bool {
        self.package_parts.contains(&name.to_ascii_lowercase())
    }

    fn target_of(&self, id: &str) -> Option<String> {
        self.existing
            .get(id)
            .map(|(_, target)| target.clone())
            .or_else(|| self.added.iter().find(|a| a.0 == id).map(|a| a.2.clone()))
    }

    fn has_type(&self, rel_type: &str) -> bool {
        self.existing.values().any(|(t, _)| t == rel_type)
            || self.added.iter().any(|a| a.1 == rel_type)
    }

    fn add(&mut self, rel_type: &str, target: &str, external: bool) -> String {
        let mut n = self.existing.len() + self.added.len() + 1;
        loop {
            let id = format!("rId{n}");
            if !self.existing.contains_key(&id) && !self.added.iter().any(|a| a.0 == id) {
                self.added
                    .push((id.clone(), rel_type.into(), target.into(), external));
                return id;
            }
            n += 1;
        }
    }

    fn store(&mut self, package: &mut Package) -> Result<(), WordError> {
        if self.added.is_empty() {
            return Ok(());
        }
        let mut entries = String::new();
        for (id, rel_type, target, external) in self.added.drain(..) {
            entries.push_str(&format!(
                r#"<Relationship Id="{}" Type="{}" Target="{}"{}/>"#,
                escape_attr(&id),
                escape_attr(&rel_type),
                escape_attr(&target),
                if external {
                    r#" TargetMode="External""#
                } else {
                    ""
                }
            ));
            self.existing.insert(id, (rel_type, target));
        }
        let xml = match &self.original {
            Some(bytes) => insert_before_root_end(&String::from_utf8_lossy(bytes), &entries),
            None => format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{entries}</Relationships>"#
            ),
        };
        let bytes = xml.into_bytes();
        if self.original.is_some() {
            package.replace_part(&self.part, bytes.clone())?;
        } else {
            package.add_part(Part {
                name: self.part.clone(),
                data: bytes.clone(),
                compression: Compression::Deflated,
            })?;
        }
        self.original = Some(bytes);
        Ok(())
    }
}

/// Edits `[Content_Types].xml` by adding entries.
struct TypesEditor {
    original: String,
    defaults: BTreeSet<String>,
    overrides: BTreeSet<String>,
    added: String,
}

impl TypesEditor {
    fn load(package: &Package) -> Result<Self, WordError> {
        let part = package.part(CONTENT_TYPES_PART).ok_or_else(|| {
            WordError::Xml(CONTENT_TYPES_PART.into(), "the part is missing".into())
        })?;
        let original = String::from_utf8_lossy(&part.data).into_owned();
        let parsed = dom::parse(original.clone())
            .map_err(|r| WordError::Xml(CONTENT_TYPES_PART.into(), r))?;
        let mut defaults = BTreeSet::new();
        let mut overrides = BTreeSet::new();
        for el in parsed.root.elements() {
            if el.raw_name.ends_with("Default") {
                if let Some(ext) = el.attr("Extension") {
                    defaults.insert(ext.to_ascii_lowercase());
                }
            } else if el.raw_name.ends_with("Override") {
                if let Some(name) = el.attr("PartName") {
                    overrides.insert(name.to_ascii_lowercase());
                }
            }
        }
        Ok(TypesEditor {
            original,
            defaults,
            overrides,
            added: String::new(),
        })
    }

    fn ensure_default(&mut self, extension: &str, content_type: &str) {
        let ext = extension.to_ascii_lowercase();
        if self.defaults.insert(ext.clone()) {
            self.added.push_str(&format!(
                r#"<Default Extension="{}" ContentType="{}"/>"#,
                escape_attr(&ext),
                escape_attr(content_type)
            ));
        }
    }

    fn ensure_override(&mut self, part: &str, content_type: &str) {
        let name = format!("/{}", part.trim_start_matches('/'));
        if self.overrides.insert(name.to_ascii_lowercase()) {
            self.added.push_str(&format!(
                r#"<Override PartName="{}" ContentType="{}"/>"#,
                escape_attr(&name),
                escape_attr(content_type)
            ));
        }
    }

    fn store(&mut self, package: &mut Package) -> Result<(), WordError> {
        if self.added.is_empty() {
            return Ok(());
        }
        self.original = insert_before_root_end(&self.original, &self.added);
        self.added.clear();
        package.replace_part(CONTENT_TYPES_PART, self.original.clone().into_bytes())?;
        Ok(())
    }
}

fn insert_before_root_end(xml: &str, addition: &str) -> String {
    match xml.rfind("</") {
        Some(at) => format!("{}{}{}", &xml[..at], addition, &xml[at..]),
        None => xml.to_string(),
    }
}

/// Gives lists added in the editor real numbering definitions.
fn apply_lists(
    package: &mut Package,
    state: &mut SaveState,
    rels: &mut RelsEditor,
    types: &mut TypesEditor,
    new_lists: &[NewList],
    body: &mut [Block],
) -> Result<(), WordError> {
    let pending: Vec<&NewList> = new_lists
        .iter()
        .filter(|list| !state.list_map.contains_key(&list.placeholder))
        .collect();
    if !pending.is_empty() {
        let main = state.main.clone();
        let existing_part = package
            .relationships(&main)?
            .iter()
            .find(|rel| rel.rel_type == REL_NUMBERING)
            .and_then(|rel| rel.resolve(&main))
            .filter(|name| package.part(name).is_some());
        let (part, source) = match existing_part {
            Some(name) => {
                let doc = read::parse_part(package, &name)?;
                (name, doc.source)
            }
            None => {
                let name = "word/numbering.xml".to_string();
                rels.add(REL_NUMBERING, "numbering.xml", false);
                types.ensure_override(&name, CT_NUMBERING);
                (
                    name,
                    r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"></w:numbering>"#
                        .to_string(),
                )
            }
        };
        let doc = dom::parse(source.clone()).map_err(|r| WordError::Xml(part.clone(), r))?;
        let mut max_abstract = -1;
        let mut max_num = 0;
        let mut first_num = None;
        let mut cleanup = None;
        for el in doc.root.elements() {
            match el.name.as_str() {
                "w:abstractNum" => {
                    if let Some(id) = el
                        .attr("w:abstractNumId")
                        .and_then(|v| v.parse::<i64>().ok())
                    {
                        max_abstract = max_abstract.max(id);
                    }
                }
                "w:num" => {
                    first_num.get_or_insert(el.start);
                    if let Some(id) = el.attr("w:numId").and_then(|v| v.parse::<i64>().ok()) {
                        max_num = max_num.max(id);
                    }
                }
                "w:numIdMacAtCleanup" => cleanup = Some(el.start),
                _ => {}
            }
        }
        let root_end = doc.root.tail_start;
        let mut abstracts = String::new();
        let mut nums = String::new();
        let mut kinds: HashMap<String, i64> = HashMap::new();
        for list in pending {
            let kind = if list.kind == "decimal" {
                "decimal"
            } else {
                "bullet"
            };
            let abstract_id = *kinds.entry(kind.to_string()).or_insert_with(|| {
                max_abstract += 1;
                abstracts.push_str(&abstract_num_xml(max_abstract, kind));
                max_abstract
            });
            max_num += 1;
            nums.push_str(&format!(
                r#"<w:num w:numId="{max_num}"><w:abstractNumId w:val="{abstract_id}"/>"#
            ));
            if kind == "decimal" {
                nums.push_str(
                    r#"<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>"#,
                );
            }
            nums.push_str("</w:num>");
            state.list_map.insert(list.placeholder, max_num);
        }
        let num_at = cleanup.unwrap_or(root_end);
        let abstract_at = first_num.unwrap_or(num_at);
        let mut xml = source;
        xml.insert_str(num_at, &nums);
        xml.insert_str(abstract_at, &abstracts);
        if package.part(&part).is_some() {
            package.replace_part(&part, xml.into_bytes())?;
        } else {
            package.add_part(Part {
                name: part,
                data: xml.into_bytes(),
                compression: Compression::Deflated,
            })?;
        }
    }
    if !state.list_map.is_empty() {
        for block in body.iter_mut() {
            renumber(block, &state.list_map);
        }
    }
    Ok(())
}

fn renumber(block: &mut Block, map: &HashMap<i64, i64>) {
    match block {
        Block::P(p) => {
            if let Some(num_pr) = p.ppr.iter_mut().find(|el| el.n == "w:numPr") {
                for child in num_pr.c.iter_mut().filter(|c| c.n == "w:numId") {
                    for (key, value) in child.a.iter_mut() {
                        if key == "w:val" {
                            if let Some(real) = value.parse::<i64>().ok().and_then(|v| map.get(&v))
                            {
                                *value = real.to_string();
                            }
                        }
                    }
                }
            }
        }
        Block::Table(t) => {
            for row in &mut t.rows {
                for cell in &mut row.cells {
                    for inner in &mut cell.blocks {
                        renumber(inner, map);
                    }
                }
            }
        }
        Block::Sdt(s) => {
            for inner in &mut s.blocks {
                renumber(inner, map);
            }
        }
        _ => {}
    }
}

fn abstract_num_xml(id: i64, kind: &str) -> String {
    let mut xml = format!(
        r#"<w:abstractNum w:abstractNumId="{id}"><w:multiLevelType w:val="hybridMultilevel"/>"#
    );
    for level in 0..9 {
        let left = 720 * (level + 1);
        let (fmt, text) = if kind == "decimal" {
            let fmt = ["decimal", "lowerLetter", "lowerRoman"][level as usize % 3];
            (fmt, format!("%{}.", level + 1))
        } else {
            (
                "bullet",
                ["\u{2022}", "\u{25E6}", "\u{25AA}"][level as usize % 3].to_string(),
            )
        };
        xml.push_str(&format!(
            r#"<w:lvl w:ilvl="{level}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr></w:lvl>"#
        ));
    }
    xml.push_str("</w:abstractNum>");
    xml
}

/// Adds built-in styles the document now uses but does not define.
fn add_missing_styles(
    package: &mut Package,
    main: &str,
    rels: &mut RelsEditor,
    types: &mut TypesEditor,
    body: &[Block],
) -> Result<(), WordError> {
    let mut used = BTreeSet::new();
    for block in body {
        collect_styles(block, &mut used);
    }
    if used.is_empty() {
        return Ok(());
    }
    let part = package
        .relationships(main)?
        .iter()
        .find(|rel| rel.rel_type == REL_STYLES)
        .and_then(|rel| rel.resolve(main))
        .filter(|name| package.part(name).is_some());
    let (part, source, defined) = match part {
        Some(name) => {
            let doc = read::parse_part(package, &name)?;
            let defined: HashSet<String> = doc
                .root
                .elements()
                .filter(|el| el.name == "w:style")
                .filter_map(|el| el.attr("w:styleId").map(str::to_string))
                .collect();
            (name, Some(doc.source), defined)
        }
        None => ("word/styles.xml".to_string(), None, HashSet::new()),
    };
    let mut addition = String::new();
    let mut added = HashSet::new();
    for id in &used {
        if defined.contains(id) {
            continue;
        }
        for xml in library::with_bases(id) {
            let style_id = xml
                .split("w:styleId=\"")
                .nth(1)
                .and_then(|rest| rest.split('"').next())
                .unwrap_or_default()
                .to_string();
            if !defined.contains(&style_id) && added.insert(style_id) {
                addition.push_str(xml);
            }
        }
    }
    if addition.is_empty() {
        return Ok(());
    }
    match source {
        Some(source) => {
            package.replace_part(
                &part,
                insert_before_root_end(&source, &addition).into_bytes(),
            )?;
        }
        None => {
            if !rels.has_type(REL_STYLES) {
                rels.add(REL_STYLES, "styles.xml", false);
            }
            types.ensure_override(&part, CT_STYLES);
            let xml = format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{addition}</w:styles>"#
            );
            package.add_part(Part {
                name: part,
                data: xml.into_bytes(),
                compression: Compression::Deflated,
            })?;
        }
    }
    Ok(())
}

fn collect_styles(block: &Block, used: &mut BTreeSet<String>) {
    let val = |props: &[El], name: &str| {
        find(props, name)
            .and_then(|el| el.attr("w:val"))
            .map(str::to_string)
    };
    match block {
        Block::P(p) => {
            used.extend(val(&p.ppr, "w:pStyle"));
            collect_inline_styles(&p.content, used);
        }
        Block::Table(t) => {
            used.extend(val(&t.tblpr, "w:tblStyle"));
            for row in &t.rows {
                for cell in &row.cells {
                    for inner in &cell.blocks {
                        collect_styles(inner, used);
                    }
                }
            }
        }
        Block::Sdt(s) => {
            for inner in &s.blocks {
                collect_styles(inner, used);
            }
        }
        _ => {}
    }
}

fn collect_inline_styles(inlines: &[Inline], used: &mut BTreeSet<String>) {
    for inline in inlines {
        match inline {
            Inline::Text { rpr, .. } | Inline::Break { rpr, .. } => {
                used.extend(
                    find(rpr, "w:rStyle")
                        .and_then(|el| el.attr("w:val"))
                        .map(str::to_string),
                );
            }
            Inline::Link(link) => collect_inline_styles(&link.content, used),
            _ => {}
        }
    }
}
