//! Reading a Word package into the [`WordDocument`] model.

use std::collections::{BTreeSet, HashMap};

use oz_opc::{Package, Relationship, TargetMode};

use super::dom::{self, XDoc, XNode, STRICT_W};
use super::model::*;
use super::WordError;

pub const REL_OFFICE_DOCUMENT: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
pub const REL_STYLES: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles";
pub const REL_NUMBERING: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering";
pub const REL_THEME: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";
pub const REL_SETTINGS: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
pub const REL_HEADER: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
pub const REL_FOOTER: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
pub const REL_IMAGE: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
pub const REL_HYPERLINK: &str =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

pub const NS_PIC_URI: &str = "http://schemas.openxmlformats.org/drawingml/2006/picture";

/// The main document part of a Word package.
pub fn main_part(package: &Package) -> Result<String, WordError> {
    let rels = package.relationships("")?;
    rels.iter()
        .find(|rel| rel.rel_type == REL_OFFICE_DOCUMENT)
        .and_then(|rel| rel.resolve(""))
        .filter(|name| package.part(name).is_some())
        .ok_or(WordError::NoDocument)
}

/// Relationships of a part, by id.
pub fn rels_by_id(
    package: &Package,
    part: &str,
) -> Result<HashMap<String, Relationship>, WordError> {
    Ok(package
        .relationships(part)?
        .into_iter()
        .map(|rel| (rel.id.clone(), rel))
        .collect())
}

/// Parses a part of the package as XML.
pub fn parse_part(package: &Package, name: &str) -> Result<XDoc, WordError> {
    let part = package
        .part(name)
        .ok_or_else(|| WordError::Xml(name.to_string(), "the part is missing".into()))?;
    let text = oz_opc::xml::decode(name, &part.data)?.into_owned();
    dom::parse(text).map_err(|reason| WordError::Xml(name.to_string(), reason))
}

fn related_part(
    package: &Package,
    main: &str,
    rel_type: &str,
) -> Result<Option<String>, WordError> {
    Ok(package
        .relationships(main)?
        .iter()
        .find(|rel| rel.rel_type == rel_type)
        .and_then(|rel| rel.resolve(main))
        .filter(|name| package.part(name).is_some()))
}

/// Reads the whole document.
pub fn read(package: &Package) -> Result<WordDocument, WordError> {
    let main = main_part(package)?;
    let doc = parse_part(package, &main)?;
    check_namespace(&doc.root)?;
    let rels = rels_by_id(package, &main)?;
    let mut features = BTreeSet::new();

    let body_node = doc
        .root
        .child("w:body")
        .ok_or_else(|| WordError::Xml(main.clone(), "there is no document body".into()))?;
    let mut ctx = Ctx {
        doc: &doc,
        rels: &rels,
        part: &main,
        features: &mut features,
    };
    let mut body = Vec::new();
    let mut section = Vec::new();
    let ancestors = [&doc.root, body_node];
    for (index, node) in body_node.elements().enumerate() {
        if node.name == "w:sectPr" {
            section = props(node);
            continue;
        }
        if let Some(block) = ctx.block(node, &ancestors, Some(index as u32)) {
            body.push(block);
        }
    }

    let mut styles = match related_part(package, &main, REL_STYLES)? {
        Some(name) => read_styles(&parse_part(package, &name)?),
        None => Styles::default(),
    };
    if let Ok(library) = dom::parse(super::library::as_styles_part()) {
        for mut style in read_styles(&library).styles {
            if !styles.styles.iter().any(|known| known.id == style.id) {
                style.in_file = false;
                styles.styles.push(style);
            }
        }
    }
    let numbering = match related_part(package, &main, REL_NUMBERING)? {
        Some(name) => read_numbering(&parse_part(package, &name)?),
        None => Numbering::default(),
    };
    let (major_font, minor_font) = match related_part(package, &main, REL_THEME)? {
        Some(name) => read_theme_fonts(&parse_part(package, &name)?),
        None => (None, None),
    };
    let mut default_tab = 720;
    let mut even_and_odd_headers = false;
    if let Some(name) = related_part(package, &main, REL_SETTINGS)? {
        let settings = parse_part(package, &name)?;
        if let Some(value) = settings
            .root
            .child("w:defaultTabStop")
            .and_then(|el| el.attr("w:val"))
            .and_then(|v| v.parse::<i64>().ok())
            .filter(|v| *v > 0)
        {
            default_tab = value;
        }
        even_and_odd_headers = settings
            .root
            .child("w:evenAndOddHeaders")
            .is_some_and(|el| on_off(el.attr("w:val")));
    }

    let mut headers = Vec::new();
    let mut footers = Vec::new();
    let mut ordered: Vec<&Relationship> = rels.values().collect();
    ordered.sort_by(|a, b| a.id.cmp(&b.id));
    for rel in ordered {
        let target = if rel.rel_type == REL_HEADER {
            &mut headers
        } else if rel.rel_type == REL_FOOTER {
            &mut footers
        } else {
            continue;
        };
        let Some(name) = rel.resolve(&main).filter(|n| package.part(n).is_some()) else {
            continue;
        };
        let sub = parse_part(package, &name)?;
        let sub_rels = rels_by_id(package, &name)?;
        let mut sub_ctx = Ctx {
            doc: &sub,
            rels: &sub_rels,
            part: &name,
            features: &mut features,
        };
        let ancestors = [&sub.root];
        let blocks = sub
            .root
            .elements()
            .filter_map(|node| sub_ctx.block(node, &ancestors, None))
            .collect();
        target.push(SubDocument {
            rid: rel.id.clone(),
            part: name,
            blocks,
        });
    }

    let all_sections =
        std::iter::once(section.as_slice()).chain(body.iter().filter_map(|b| match b {
            Block::P(p) => find(&p.ppr, "w:sectPr").map(|s| s.c.as_slice()),
            _ => None,
        }));
    for sect in all_sections {
        if find(sect, "w:cols")
            .and_then(|cols| cols.attr("w:num"))
            .and_then(|n| n.parse::<i64>().ok())
            .is_some_and(|n| n > 1)
        {
            features.insert(Feature::Columns);
        }
    }
    if package
        .parts()
        .iter()
        .any(|part| part.name.to_ascii_lowercase().ends_with("vbaproject.bin"))
    {
        features.insert(Feature::Macros);
    }

    Ok(WordDocument {
        body,
        section,
        styles,
        numbering,
        headers,
        footers,
        major_font,
        minor_font,
        default_tab,
        even_and_odd_headers,
        features: features.into_iter().collect(),
    })
}

fn check_namespace(root: &XNode) -> Result<(), WordError> {
    if root.ns_decls.iter().any(|(_, uri)| uri == STRICT_W) {
        return Err(WordError::Strict);
    }
    if root.name != "w:document" {
        return Err(WordError::Xml(
            "document".into(),
            format!("the root element is {}, not w:document", root.raw_name),
        ));
    }
    Ok(())
}

/// A `w:val`-style on/off value. A missing value means on.
pub fn on_off(value: Option<&str>) -> bool {
    !matches!(value, Some("0" | "false" | "off" | "none"))
}

/// Converts an element's child elements to property trees, dropping text.
pub fn props(node: &XNode) -> Vec<El> {
    node.elements().map(to_el).collect()
}

fn to_el(node: &XNode) -> El {
    El {
        n: node.name.clone(),
        a: node.attrs.clone(),
        c: props(node),
    }
}

struct Ctx<'a> {
    doc: &'a XDoc,
    rels: &'a HashMap<String, Relationship>,
    part: &'a str,
    features: &'a mut BTreeSet<Feature>,
}

impl Ctx<'_> {
    fn raw(&self, node: &XNode, ancestors: &[&XNode]) -> String {
        self.doc.raw_portable(node, ancestors)
    }

    fn block(&mut self, node: &XNode, ancestors: &[&XNode], src: Option<u32>) -> Option<Block> {
        let here = [ancestors, &[node]].concat();
        match node.name.as_str() {
            "w:p" => Some(Block::P(self.paragraph(node, ancestors, src))),
            "w:tbl" => Some(match self.table(node, &here) {
                Some(mut table) => {
                    table.src = src;
                    Block::Table(table)
                }
                None => Block::Opaque(OpaqueBlock {
                    src,
                    xml: self.raw(node, ancestors),
                    text: visible_text(node),
                    kind: "table".into(),
                }),
            }),
            "w:sdt" => {
                self.features.insert(Feature::ContentControls);
                let content = node.child("w:sdtContent");
                match content {
                    Some(content)
                        if content.head_end < content.end
                            && content.tail_start > content.head_end =>
                    {
                        let inner = [here.as_slice(), &[content]].concat();
                        let blocks = content
                            .elements()
                            .filter_map(|child| self.block(child, &inner, None))
                            .collect();
                        Some(Block::Sdt(SdtBlock {
                            src,
                            head: portable_head(self.doc, node, content, ancestors),
                            tail: self.doc.source[content.tail_start..node.end].to_string(),
                            blocks,
                        }))
                    }
                    _ => Some(Block::Opaque(OpaqueBlock {
                        src,
                        xml: self.raw(node, ancestors),
                        text: visible_text(node),
                        kind: "content-control".into(),
                    })),
                }
            }
            "w:sectPr" => None,
            other => {
                let kind = match other {
                    "w:bookmarkStart"
                    | "w:bookmarkEnd"
                    | "w:proofErr"
                    | "w:permStart"
                    | "w:permEnd"
                    | "w:commentRangeStart"
                    | "w:commentRangeEnd"
                    | "w:moveFromRangeStart"
                    | "w:moveFromRangeEnd"
                    | "w:moveToRangeStart"
                    | "w:moveToRangeEnd" => "marker",
                    "w:ins" | "w:del" | "w:moveFrom" | "w:moveTo" => {
                        self.features.insert(Feature::TrackedChanges);
                        "tracked-change"
                    }
                    "w:altChunk" => {
                        self.features.insert(Feature::EmbeddedObjects);
                        "embedded"
                    }
                    "m:oMathPara" | "m:oMath" => {
                        self.features.insert(Feature::Equations);
                        "equation"
                    }
                    _ => "unknown",
                };
                let text = if other == "w:del" || other == "w:moveFrom" {
                    String::new()
                } else {
                    visible_text(node)
                };
                Some(Block::Opaque(OpaqueBlock {
                    src,
                    xml: self.raw(node, ancestors),
                    text,
                    kind: kind.into(),
                }))
            }
        }
    }

    fn paragraph(&mut self, node: &XNode, ancestors: &[&XNode], src: Option<u32>) -> Paragraph {
        let here = [ancestors, &[node]].concat();
        let ppr = node.child("w:pPr").map(props).unwrap_or_default();
        let children: Vec<&XNode> = node.elements().filter(|n| n.name != "w:pPr").collect();
        Paragraph {
            src,
            attrs: node.attrs.clone(),
            ppr,
            content: self.inlines(&children, &here),
        }
    }

    fn inlines(&mut self, nodes: &[&XNode], ancestors: &[&XNode]) -> Vec<Inline> {
        let mut out = Vec::new();
        let mut index = 0;
        while index < nodes.len() {
            let node = nodes[index];
            if node.name == "w:r" && field_char(node) == Some("begin") {
                if let Some(end) = field_end(nodes, index) {
                    out.push(self.collapsed_field(&nodes[index..=end], ancestors));
                    index = end + 1;
                    continue;
                }
            }
            self.inline(node, ancestors, &mut out);
            index += 1;
        }
        out
    }

    fn collapsed_field(&mut self, nodes: &[&XNode], ancestors: &[&XNode]) -> Inline {
        let xml: String = nodes.iter().map(|n| self.raw(n, ancestors)).collect();
        let mut instr = String::new();
        let mut text = String::new();
        let mut depth = 0;
        let mut in_result = false;
        for node in nodes {
            for el in node.descendants() {
                match el.name.as_str() {
                    "w:fldChar" => match el.attr("w:fldCharType") {
                        Some("begin") => depth += 1,
                        Some("separate") if depth == 1 => in_result = true,
                        Some("end") => {
                            depth -= 1;
                            if depth == 0 {
                                in_result = false;
                            }
                        }
                        _ => {}
                    },
                    "w:instrText" if depth == 1 => instr.push_str(&el.text()),
                    "w:t" if in_result => text.push_str(&el.text()),
                    "w:tab" if in_result => text.push('\t'),
                    _ => {}
                }
            }
        }
        Inline::Opaque {
            xml,
            text,
            kind: "field".into(),
            instr: Some(instr.trim().to_string()),
            cx: None,
            cy: None,
        }
    }

    fn inline(&mut self, node: &XNode, ancestors: &[&XNode], out: &mut Vec<Inline>) {
        let here = [ancestors, &[node]].concat();
        let opaque = |ctx: &Self, kind: &str, text: String, instr: Option<String>| Inline::Opaque {
            xml: ctx.raw(node, ancestors),
            text,
            kind: kind.into(),
            instr,
            cx: None,
            cy: None,
        };
        match node.name.as_str() {
            "w:r" => self.run(node, ancestors, out),
            "w:hyperlink" => {
                let children: Vec<&XNode> = node.elements().collect();
                let url = node
                    .attr("r:id")
                    .and_then(|id| self.rels.get(id))
                    .filter(|rel| rel.mode == TargetMode::External)
                    .map(|rel| rel.target.clone());
                out.push(Inline::Link(Link {
                    attrs: node.attrs.clone(),
                    url,
                    content: self.inlines(&children, &here),
                }));
            }
            "w:bookmarkStart"
            | "w:bookmarkEnd"
            | "w:proofErr"
            | "w:permStart"
            | "w:permEnd"
            | "w:commentRangeStart"
            | "w:commentRangeEnd"
            | "w:moveFromRangeStart"
            | "w:moveFromRangeEnd"
            | "w:moveToRangeStart"
            | "w:moveToRangeEnd" => {
                if node.name.starts_with("w:comment") {
                    self.features.insert(Feature::Comments);
                }
                out.push(opaque(self, "marker", String::new(), None));
            }
            "w:fldSimple" => {
                let instr = node.attr("w:instr").map(|s| s.trim().to_string());
                out.push(opaque(self, "field", visible_text(node), instr));
            }
            "w:sdt" => {
                self.features.insert(Feature::ContentControls);
                out.push(opaque(self, "content-control", visible_text(node), None));
            }
            "w:ins" | "w:moveTo" => {
                self.features.insert(Feature::TrackedChanges);
                out.push(opaque(self, "insertion", visible_text(node), None));
            }
            "w:del" | "w:moveFrom" => {
                self.features.insert(Feature::TrackedChanges);
                out.push(opaque(self, "deletion", String::new(), None));
            }
            "m:oMath" | "m:oMathPara" => {
                self.features.insert(Feature::Equations);
                out.push(opaque(self, "equation", visible_text(node), None));
            }
            _ => out.push(opaque(self, "unknown", visible_text(node), None)),
        }
    }

    fn run(&mut self, run: &XNode, ancestors: &[&XNode], out: &mut Vec<Inline>) {
        let here = [ancestors, &[run]].concat();
        let rpr_node = run.child("w:rPr");
        let rpr = rpr_node.map(props).unwrap_or_default();
        let ra = run.attrs.clone();
        let mut text = String::new();
        let flush = |text: &mut String, out: &mut Vec<Inline>| {
            if !text.is_empty() {
                out.push(Inline::Text {
                    text: std::mem::take(text),
                    rpr: rpr.clone(),
                    ra: ra.clone(),
                });
            }
        };
        for child in run.elements() {
            match child.name.as_str() {
                "w:rPr" | "w:lastRenderedPageBreak" => {}
                "w:t" => text.push_str(&child.text()),
                "w:tab" => text.push('\t'),
                "w:noBreakHyphen" => text.push('\u{2011}'),
                "w:softHyphen" => text.push('\u{00AD}'),
                "w:br" | "w:cr" => {
                    flush(&mut text, out);
                    out.push(Inline::Break {
                        br: child.attrs.clone(),
                        rpr: rpr.clone(),
                        ra: ra.clone(),
                    });
                }
                "w:drawing" => {
                    flush(&mut text, out);
                    match self.picture(child, &here) {
                        Some(mut image) => {
                            image.rpr = rpr.clone();
                            image.ra = ra.clone();
                            out.push(Inline::Image(image));
                        }
                        None => out.push(self.run_piece(run, rpr_node, child, ancestors)),
                    }
                }
                _ => {
                    flush(&mut text, out);
                    out.push(self.run_piece(run, rpr_node, child, ancestors));
                }
            }
        }
        flush(&mut text, out);
    }

    /// One child of a run, kept as XML inside a run of its own.
    fn run_piece(
        &mut self,
        run: &XNode,
        rpr: Option<&XNode>,
        child: &XNode,
        ancestors: &[&XNode],
    ) -> Inline {
        let here = [ancestors, &[run]].concat();
        let head = &self.doc.source[run.start..run.head_end];
        let head = match head.strip_suffix("/>") {
            Some(open) => format!("{open}>"),
            None => head.to_string(),
        };
        let mut xml = head;
        if let Some(rpr) = rpr {
            xml.push_str(&self.raw(rpr, &here));
        }
        xml.push_str(&self.raw(child, &here));
        xml.push_str(&format!("</{}>", run.raw_name));

        let (mut cx, mut cy) = (None, None);
        let mut text = String::new();
        let mut instr = None;
        let kind = match child.name.as_str() {
            "w:fldChar" | "w:instrText" => "field-part",
            "w:footnoteReference" => {
                self.features.insert(Feature::Footnotes);
                instr = child.attr("w:id").map(str::to_string);
                "footnote"
            }
            "w:endnoteReference" => {
                self.features.insert(Feature::Footnotes);
                instr = child.attr("w:id").map(str::to_string);
                "endnote"
            }
            "w:footnoteRef" | "w:endnoteRef" => "note-mark",
            "w:commentReference" => {
                self.features.insert(Feature::Comments);
                "comment"
            }
            "w:sym" => {
                if let Some(ch) = child
                    .attr("w:char")
                    .and_then(|hex| u32::from_str_radix(hex, 16).ok())
                    .map(|code| {
                        if (0xF000..=0xF0FF).contains(&code) {
                            code - 0xF000
                        } else {
                            code
                        }
                    })
                    .and_then(char::from_u32)
                {
                    text.push(ch);
                }
                "symbol"
            }
            "w:ptab" => {
                text.push('\t');
                "tab"
            }
            "w:delText" | "w:delInstrText" => "deletion",
            "w:drawing" | "mc:AlternateContent" | "w:pict" | "w:object" => {
                let (kind, size) = drawing_kind(child);
                if let Some((w, h)) = size {
                    cx = Some(w);
                    cy = Some(h);
                }
                match kind {
                    "chart" => self.features.insert(Feature::Charts),
                    "text-box" => self.features.insert(Feature::TextBoxes),
                    "object" => self.features.insert(Feature::EmbeddedObjects),
                    _ => self.features.insert(Feature::Shapes),
                };
                kind
            }
            _ => {
                text = visible_text(child);
                "unknown"
            }
        };
        Inline::Opaque {
            xml,
            text,
            kind: kind.into(),
            instr,
            cx,
            cy,
        }
    }

    fn picture(&mut self, drawing: &XNode, ancestors: &[&XNode]) -> Option<Image> {
        let container = drawing.elements().next()?;
        let anchor = match container.name.as_str() {
            "wp:inline" => false,
            "wp:anchor" => true,
            _ => return None,
        };
        let data = container.child("a:graphic")?.child("a:graphicData")?;
        if data.attr("uri") != Some(NS_PIC_URI) {
            return None;
        }
        let pic = data.child("pic:pic")?;
        let blip = pic.child("pic:blipFill")?.child("a:blip")?;
        let rid = blip.attr("r:embed")?.to_string();
        let rel = self.rels.get(&rid)?;
        let part = rel.resolve(self.part)?;
        let extent = container.child("wp:extent")?;
        let cx = extent.attr("cx")?.parse().ok()?;
        let cy = extent.attr("cy")?.parse().ok()?;
        let descr = container
            .child("wp:docPr")
            .and_then(|pr| pr.attr("descr"))
            .unwrap_or_default()
            .to_string();
        if anchor {
            self.features.insert(Feature::FloatingPictures);
        }
        Some(Image {
            rid: Some(rid),
            media: None,
            part: Some(part),
            cx,
            cy,
            xml: Some(self.raw(drawing, ancestors)),
            descr,
            anchor,
            rpr: Vec::new(),
            ra: Vec::new(),
        })
    }

    fn table(&mut self, node: &XNode, here: &[&XNode]) -> Option<Table> {
        let mut tblpr = Vec::new();
        let mut grid = Vec::new();
        let mut rows: Vec<Row> = Vec::new();
        // Grid column where each cell of the previous rows starts, to place vertical merges.
        let mut placed: Vec<Vec<(usize, usize)>> = Vec::new();
        for child in node.elements() {
            match child.name.as_str() {
                "w:tblPr" => tblpr = props(child),
                "w:tblGrid" => {
                    for col in child.elements() {
                        if col.name == "w:gridCol" {
                            grid.push(col.attr("w:w").and_then(|w| w.parse().ok()).unwrap_or(0));
                        } else {
                            return None;
                        }
                    }
                }
                "w:tr" => {
                    let row_here = [here, &[child]].concat();
                    let mut row = Row {
                        attrs: child.attrs.clone(),
                        trpr: Vec::new(),
                        tblpr_ex: None,
                        cells: Vec::new(),
                    };
                    let mut column = 0usize;
                    let mut starts = Vec::new();
                    for item in child.elements() {
                        match item.name.as_str() {
                            "w:trPr" => {
                                row.trpr = props(item);
                                if find(&row.trpr, "w:gridBefore").is_some()
                                    || find(&row.trpr, "w:gridAfter").is_some()
                                {
                                    return None;
                                }
                            }
                            "w:tblPrEx" => row.tblpr_ex = Some(props(item)),
                            "w:tc" => {
                                let cell_here = [row_here.as_slice(), &[item]].concat();
                                let mut tcpr = item.child("w:tcPr").map(props).unwrap_or_default();
                                let span: usize = find(&tcpr, "w:gridSpan")
                                    .and_then(|el| el.attr("w:val"))
                                    .and_then(|v| v.parse().ok())
                                    .filter(|v| *v >= 1)
                                    .unwrap_or(1);
                                let merge = find(&tcpr, "w:vMerge")
                                    .map(|el| el.attr("w:val").unwrap_or("continue").to_string());
                                tcpr.retain(|el| el.n != "w:gridSpan" && el.n != "w:vMerge");
                                if merge.as_deref() == Some("continue") {
                                    // Find the cell above that starts at this column and extend it.
                                    let mut found = false;
                                    let row_count = rows.len();
                                    for (row_index, row_starts) in placed.iter().enumerate().rev() {
                                        if let Some(cell_index) =
                                            row_starts.iter().position(|(start, width)| {
                                                *start == column && *width == span
                                            })
                                        {
                                            let cell = &mut rows[row_index].cells[cell_index];
                                            if row_index + cell.rowspan as usize == row_count {
                                                cell.rowspan += 1;
                                                found = true;
                                            }
                                            break;
                                        }
                                    }
                                    if !found {
                                        return None;
                                    }
                                    column += span;
                                    continue;
                                }
                                let blocks = item
                                    .elements()
                                    .filter(|n| n.name != "w:tcPr")
                                    .filter_map(|n| self.block(n, &cell_here, None))
                                    .collect();
                                starts.push((column, span));
                                row.cells.push(Cell {
                                    attrs: item.attrs.clone(),
                                    tcpr,
                                    colspan: span as u32,
                                    rowspan: 1,
                                    blocks,
                                });
                                column += span;
                            }
                            _ => return None,
                        }
                    }
                    if column != grid.len() || row.cells.is_empty() {
                        return None;
                    }
                    placed.push(starts);
                    rows.push(row);
                }
                _ => return None,
            }
        }
        if rows.is_empty() || grid.is_empty() {
            return None;
        }
        Some(Table {
            src: None,
            attrs: node.attrs.clone(),
            tblpr,
            grid,
            rows,
        })
    }
}

/// The XML of a container element up to and including the start of its content.
fn portable_head(doc: &XDoc, node: &XNode, content: &XNode, ancestors: &[&XNode]) -> String {
    let whole = doc.raw_portable(node, ancestors);
    let added = whole.len() - (node.end - node.start);
    let cut = content.head_end - node.start + added;
    whole[..cut].to_string()
}

fn field_char(run: &XNode) -> Option<&str> {
    run.elements()
        .find(|el| el.name == "w:fldChar")
        .and_then(|el| el.attr("w:fldCharType"))
}

/// Index of the run that closes the field begun at `start`, if it is in the same list.
fn field_end(nodes: &[&XNode], start: usize) -> Option<usize> {
    let mut depth = 0;
    for (index, node) in nodes.iter().enumerate().skip(start) {
        match node.name.as_str() {
            "w:r" => {
                for el in node.elements() {
                    if el.name == "w:fldChar" {
                        match el.attr("w:fldCharType") {
                            Some("begin") => depth += 1,
                            Some("end") => {
                                depth -= 1;
                                if depth == 0 {
                                    return Some(index);
                                }
                            }
                            _ => {}
                        }
                    }
                }
            }
            "w:bookmarkStart" | "w:bookmarkEnd" | "w:proofErr" | "w:hyperlink" => {}
            _ => return None,
        }
    }
    None
}

/// What a drawing that is not a picture holds, and its size in EMU.
fn drawing_kind(node: &XNode) -> (&'static str, Option<(i64, i64)>) {
    let mut size = None;
    let mut kind = "shape";
    for el in node.descendants() {
        match el.name.as_str() {
            "wp:extent" if size.is_none() => {
                if let (Some(cx), Some(cy)) = (
                    el.attr("cx").and_then(|v| v.parse().ok()),
                    el.attr("cy").and_then(|v| v.parse().ok()),
                ) {
                    size = Some((cx, cy));
                }
            }
            "a:graphicData" => match el.attr("uri").unwrap_or_default() {
                uri if uri.contains("/chart") => kind = "chart",
                uri if uri.contains("/diagram") => kind = "smartart",
                _ => {}
            },
            "wps:txbx" | "v:textbox" if kind == "shape" => kind = "text-box",
            "o:OLEObject" => kind = "object",
            _ => {}
        }
    }
    if node.name == "w:object" {
        kind = "object";
    }
    (kind, size)
}

/// The text a reader would see: `w:t` and `m:t` content, with tabs.
pub fn visible_text(node: &XNode) -> String {
    let mut out = String::new();
    visit_text(node, &mut out);
    out
}

fn visit_text(node: &XNode, out: &mut String) {
    for el in node.elements() {
        match el.name.as_str() {
            "w:t" | "m:t" => out.push_str(&el.text()),
            "w:tab" | "w:ptab" => out.push('\t'),
            "w:br" | "w:cr" => out.push('\n'),
            "w:p" if !out.is_empty() && !out.ends_with('\n') => {
                out.push('\n');
                visit_text(el, out);
            }
            "w:del" | "w:moveFrom" | "w:instrText" | "w:delText" | "mc:Fallback" => {}
            _ => visit_text(el, out),
        }
    }
}

pub fn read_styles(doc: &XDoc) -> Styles {
    let root = &doc.root;
    let defaults = root.child("w:docDefaults");
    let default_rpr = defaults
        .and_then(|d| d.child("w:rPrDefault"))
        .and_then(|d| d.child("w:rPr"))
        .map(props)
        .unwrap_or_default();
    let default_ppr = defaults
        .and_then(|d| d.child("w:pPrDefault"))
        .and_then(|d| d.child("w:pPr"))
        .map(props)
        .unwrap_or_default();
    let styles = root
        .elements()
        .filter(|el| el.name == "w:style")
        .filter_map(|el| {
            let id = el.attr("w:styleId")?.to_string();
            let val = |name: &str| {
                el.child(name)
                    .and_then(|c| c.attr("w:val"))
                    .map(str::to_string)
            };
            Some(Style {
                name: val("w:name").unwrap_or_else(|| id.clone()),
                id,
                kind: el.attr("w:type").unwrap_or("paragraph").to_string(),
                based_on: val("w:basedOn"),
                next: val("w:next"),
                is_default: on_off_attr(el.attr("w:default")),
                quick: el.child("w:qFormat").is_some(),
                hidden: el.child("w:hidden").is_some() || el.child("w:semiHidden").is_some(),
                priority: val("w:uiPriority").and_then(|v| v.parse().ok()),
                ppr: el.child("w:pPr").map(props).unwrap_or_default(),
                rpr: el.child("w:rPr").map(props).unwrap_or_default(),
                tblpr: el.child("w:tblPr").map(props).unwrap_or_default(),
                tcpr: el.child("w:tcPr").map(props).unwrap_or_default(),
                in_file: true,
            })
        })
        .collect();
    Styles {
        default_ppr,
        default_rpr,
        styles,
    }
}

fn on_off_attr(value: Option<&str>) -> bool {
    matches!(value, Some("1" | "true" | "on"))
}

fn read_level(el: &XNode) -> Option<Level> {
    let val = |name: &str| {
        el.child(name)
            .and_then(|c| c.attr("w:val"))
            .map(str::to_string)
    };
    Some(Level {
        ilvl: el.attr("w:ilvl")?.parse().ok()?,
        start: val("w:start").and_then(|v| v.parse().ok()).unwrap_or(1),
        fmt: val("w:numFmt").unwrap_or_else(|| "decimal".into()),
        text: val("w:lvlText").unwrap_or_default(),
        jc: val("w:lvlJc"),
        ppr: el.child("w:pPr").map(props).unwrap_or_default(),
        rpr: el.child("w:rPr").map(props).unwrap_or_default(),
    })
}

fn read_numbering(doc: &XDoc) -> Numbering {
    let mut numbering = Numbering::default();
    for el in doc.root.elements() {
        match el.name.as_str() {
            "w:abstractNum" => {
                if let Some(id) = el.attr("w:abstractNumId").and_then(|v| v.parse().ok()) {
                    numbering.abstracts.push(AbstractNum {
                        id,
                        levels: el
                            .elements()
                            .filter(|l| l.name == "w:lvl")
                            .filter_map(read_level)
                            .collect(),
                    });
                }
            }
            "w:num" => {
                let id = el.attr("w:numId").and_then(|v| v.parse().ok());
                let abstract_id = el
                    .child("w:abstractNumId")
                    .and_then(|a| a.attr("w:val"))
                    .and_then(|v| v.parse().ok());
                if let (Some(id), Some(abstract_id)) = (id, abstract_id) {
                    let overrides = el
                        .elements()
                        .filter(|o| o.name == "w:lvlOverride")
                        .filter_map(|o| {
                            Some(LevelOverride {
                                ilvl: o.attr("w:ilvl")?.parse().ok()?,
                                start: o
                                    .child("w:startOverride")
                                    .and_then(|s| s.attr("w:val"))
                                    .and_then(|v| v.parse().ok()),
                                level: o.child("w:lvl").and_then(read_level),
                            })
                        })
                        .collect();
                    numbering.nums.push(Num {
                        id,
                        abstract_id,
                        overrides,
                    });
                }
            }
            _ => {}
        }
    }
    numbering
}

fn read_theme_fonts(doc: &XDoc) -> (Option<String>, Option<String>) {
    let scheme = doc
        .root
        .child("a:themeElements")
        .and_then(|t| t.child("a:fontScheme"));
    let font = |name: &str| {
        scheme
            .and_then(|s| s.child(name))
            .and_then(|f| f.child("a:latin"))
            .and_then(|l| l.attr("typeface"))
            .filter(|t| !t.is_empty())
            .map(str::to_string)
    };
    (font("a:majorFont"), font("a:minorFont"))
}
