//! WordprocessingML: reading a .docx into the Writer model and saving edits back.

pub mod dom;
pub mod library;
pub mod model;
mod read;
mod write;

pub use model::*;
pub use read::{main_part, read, REL_IMAGE};
pub use write::{save, PendingMedia, SaveState};

use oz_opc::OpcError;

#[derive(Debug, thiserror::Error)]
pub enum WordError {
    #[error("the package has no main document")]
    NoDocument,
    #[error("the document uses Strict Open XML")]
    Strict,
    #[error("{0} is not valid XML: {1}")]
    Xml(String, String),
    #[error("the save request is not valid: {0}")]
    Request(String),
    #[error(transparent)]
    Package(#[from] OpcError),
}
