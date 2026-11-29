//! Office Open XML on top of `oz-opc`.
//!
//! Phase 1 scope: tell which application a package belongs to, report what it
//! contains without interpreting it, and create valid blank documents. Reading
//! and editing the document content itself starts in Phase 2.

pub mod blank;
mod inspect;

pub use inspect::{inspect, DocumentKind, InspectError, PackageInfo};
pub mod word;
