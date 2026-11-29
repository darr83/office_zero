//! The Writer document model shared with the interface.
//!
//! It is deliberately close to WordprocessingML. Properties Office Zero edits
//! (alignment, indents, bold and so on) live in the same generic element
//! trees ([`El`]) as everything else, so a property the editor does not know
//! about is carried through an edit untouched. Content the editor cannot show
//! at all travels as [`Inline::Opaque`] or [`Block::Opaque`], holding the
//! original XML.
//!
//! Every value is a string or an integer, never a float, so a model that comes
//! back from the interface unchanged compares equal to the one that was sent.

use serde::{Deserialize, Serialize};

/// Attributes in their original order: `(name, value)`.
pub type Attrs = Vec<(String, String)>;

/// An element made only of attributes and child elements, such as a
/// paragraph's properties. Names use the canonical prefixes (`w:jc`).
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct El {
    pub n: String,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub a: Attrs,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub c: Vec<El>,
}

impl El {
    pub fn new(name: &str) -> Self {
        El {
            n: name.to_string(),
            a: Vec::new(),
            c: Vec::new(),
        }
    }

    pub fn attr(&self, name: &str) -> Option<&str> {
        self.a
            .iter()
            .find(|(key, _)| key == name)
            .map(|(_, value)| value.as_str())
    }

    pub fn child(&self, name: &str) -> Option<&El> {
        self.c.iter().find(|el| el.n == name)
    }
}

pub fn find<'a>(props: &'a [El], name: &str) -> Option<&'a El> {
    props.iter().find(|el| el.n == name)
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "t", rename_all = "camelCase")]
pub enum Block {
    P(Paragraph),
    Table(Table),
    /// A block content control (`w:sdt`) whose content is ordinary blocks.
    Sdt(SdtBlock),
    /// Content Office Zero keeps but cannot show or edit.
    Opaque(OpaqueBlock),
    /// Only in a save request: the top-level block at `src` in the opened
    /// file, unchanged, to be written back byte for byte.
    Verbatim {
        src: u32,
    },
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Paragraph {
    /// Position among the body's children in the opened file, for top-level blocks.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub src: Option<u32>,
    /// Attributes of `w:p` (revision ids, paragraph ids).
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub attrs: Attrs,
    /// Children of `w:pPr`, including a section break's `w:sectPr`.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub ppr: Vec<El>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub content: Vec<Inline>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Table {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub src: Option<u32>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub attrs: Attrs,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tblpr: Vec<El>,
    /// Column widths from `w:tblGrid`, in twentieths of a point.
    #[serde(default)]
    pub grid: Vec<i64>,
    pub rows: Vec<Row>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Row {
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub attrs: Attrs,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub trpr: Vec<El>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub tblpr_ex: Option<Vec<El>>,
    pub cells: Vec<Cell>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Cell {
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub attrs: Attrs,
    /// Children of `w:tcPr` other than `w:gridSpan` and `w:vMerge`.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tcpr: Vec<El>,
    /// Grid columns this cell spans.
    pub colspan: u32,
    /// Rows this cell spans. Cells covered by a vertical merge are not listed.
    pub rowspan: u32,
    pub blocks: Vec<Block>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SdtBlock {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub src: Option<u32>,
    /// The original XML from `<w:sdt>` up to and including `<w:sdtContent>`.
    pub head: String,
    /// The original XML from `</w:sdtContent>` to `</w:sdt>`.
    pub tail: String,
    pub blocks: Vec<Block>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct OpaqueBlock {
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub src: Option<u32>,
    pub xml: String,
    /// Text to show in its place, if any.
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub text: String,
    /// What it is, for the label shown to the user.
    pub kind: String,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "t", rename_all = "camelCase")]
pub enum Inline {
    /// Text from one run. Tabs are `\t`, non-breaking hyphens U+2011 and soft
    /// hyphens U+00AD.
    Text {
        text: String,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        rpr: Vec<El>,
        /// Attributes of the `w:r` it came from.
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        ra: Attrs,
    },
    /// A `w:br`: a line break, or a page or column break.
    Break {
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        br: Attrs,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        rpr: Vec<El>,
        #[serde(default, skip_serializing_if = "Vec::is_empty")]
        ra: Attrs,
    },
    Image(Image),
    Link(Link),
    /// Inline content kept as XML: fields, bookmarks, comments, tracked
    /// changes, equations, shapes and anything else not edited.
    Opaque {
        xml: String,
        #[serde(default, skip_serializing_if = "String::is_empty")]
        text: String,
        kind: String,
        /// Field instruction, for fields.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        instr: Option<String>,
        /// Size of a drawing, in EMU, so a placeholder of the right size can be shown.
        #[serde(default, skip_serializing_if = "Option::is_none")]
        cx: Option<i64>,
        #[serde(default, skip_serializing_if = "Option::is_none")]
        cy: Option<i64>,
    },
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Image {
    /// Relationship id of the picture, for pictures from the file.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub rid: Option<String>,
    /// Key of a picture added in this session, not yet in the file.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub media: Option<String>,
    /// The package part holding the picture, for display.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub part: Option<String>,
    /// Size in EMU (914,400 per inch).
    pub cx: i64,
    pub cy: i64,
    /// The original `w:drawing` XML, for pictures from the file.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub xml: Option<String>,
    #[serde(default, skip_serializing_if = "String::is_empty")]
    pub descr: String,
    /// True for a floating picture (`wp:anchor`), which is shown in line.
    #[serde(default)]
    pub anchor: bool,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub rpr: Vec<El>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub ra: Attrs,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Link {
    /// Attributes of `w:hyperlink`, including `r:id` and `w:anchor`.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub attrs: Attrs,
    /// The web address, when the link points outside the document. A link
    /// whose `attrs` has no `r:id` gets a new relationship for this address.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub url: Option<String>,
    pub content: Vec<Inline>,
}

/// A paragraph or character style, for display and the style gallery.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Style {
    pub id: String,
    pub name: String,
    /// `paragraph`, `character`, `table` or `numbering`.
    pub kind: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub based_on: Option<String>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub next: Option<String>,
    #[serde(default)]
    pub is_default: bool,
    /// Shown in the gallery (`w:qFormat`).
    #[serde(default)]
    pub quick: bool,
    #[serde(default)]
    pub hidden: bool,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub priority: Option<i64>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub ppr: Vec<El>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub rpr: Vec<El>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tblpr: Vec<El>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tcpr: Vec<El>,
    /// False for a built-in style Office Zero can add to the file when used.
    #[serde(default = "yes")]
    pub in_file: bool,
}

fn yes() -> bool {
    true
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Styles {
    #[serde(default)]
    pub default_ppr: Vec<El>,
    #[serde(default)]
    pub default_rpr: Vec<El>,
    pub styles: Vec<Style>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Level {
    pub ilvl: i64,
    pub start: i64,
    /// `decimal`, `bullet`, `lowerLetter` and so on.
    pub fmt: String,
    pub text: String,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub jc: Option<String>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub ppr: Vec<El>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub rpr: Vec<El>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct AbstractNum {
    pub id: i64,
    pub levels: Vec<Level>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LevelOverride {
    pub ilvl: i64,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub start: Option<i64>,
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub level: Option<Level>,
}

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Num {
    pub id: i64,
    pub abstract_id: i64,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub overrides: Vec<LevelOverride>,
}

#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Numbering {
    pub abstracts: Vec<AbstractNum>,
    pub nums: Vec<Num>,
}

/// A header or footer, for display.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SubDocument {
    /// Relationship id used by `w:headerReference` and `w:footerReference`.
    pub rid: String,
    pub part: String,
    pub blocks: Vec<Block>,
}

/// Everything the Writer interface needs to show and edit a document.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct WordDocument {
    pub body: Vec<Block>,
    /// Children of the body's final `w:sectPr`: the last section's page setup.
    pub section: Vec<El>,
    pub styles: Styles,
    pub numbering: Numbering,
    pub headers: Vec<SubDocument>,
    pub footers: Vec<SubDocument>,
    pub major_font: Option<String>,
    pub minor_font: Option<String>,
    /// Default tab stop interval, in twentieths of a point.
    pub default_tab: i64,
    pub even_and_odd_headers: bool,
    /// Things in the file that are kept but not shown or not editable.
    pub features: Vec<Feature>,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord, Serialize, Deserialize)]
#[serde(rename_all = "kebab-case")]
pub enum Feature {
    TrackedChanges,
    Comments,
    Footnotes,
    ContentControls,
    Equations,
    Shapes,
    Charts,
    FloatingPictures,
    Columns,
    Macros,
    TextBoxes,
    EmbeddedObjects,
}

/// A list Office Zero adds to the file on save.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NewList {
    /// The negative `w:numId` the interface used for it.
    pub placeholder: i64,
    /// `bullet` or `decimal`.
    pub kind: String,
}

/// What the interface sends to save a document.
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SaveRequest {
    pub body: Vec<Block>,
    pub section: Vec<El>,
    #[serde(default)]
    pub new_lists: Vec<NewList>,
}
