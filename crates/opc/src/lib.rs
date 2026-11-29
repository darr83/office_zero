//! Open Packaging Conventions (OPC) packages.
//!
//! An OOXML file (.docx, .xlsx, .pptx) is a zip archive of "parts" plus a
//! content-types table and relationship parts. This crate reads a package into
//! memory exactly as found, validates it against hostile input, and writes it
//! back so that every part survives byte for byte.
//!
//! Nothing in here interprets a part's meaning; that belongs to `oz-ooxml`.

mod content_types;
mod error;
mod package;
mod relationships;
pub mod xml;

pub use content_types::ContentTypes;
pub use error::OpcError;
pub use package::{rels_part_name, Compression, Limits, Package, Part};
pub use relationships::{Relationship, TargetMode};

/// Name of the content-types part every package must contain.
pub const CONTENT_TYPES_PART: &str = "[Content_Types].xml";
/// Name of the package-level relationships part.
pub const ROOT_RELS_PART: &str = "_rels/.rels";
