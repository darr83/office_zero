use thiserror::Error;

/// Everything that can go wrong while reading or writing a package.
#[derive(Debug, Error)]
pub enum OpcError {
    #[error("the file is not a zip package: {0}")]
    NotAZip(String),
    #[error("the package has {found} entries, more than the limit of {limit}")]
    TooManyEntries { found: usize, limit: usize },
    #[error("part `{name}` is {size} bytes, more than the limit of {limit}")]
    PartTooLarge { name: String, size: u64, limit: u64 },
    #[error("the package expands to more than the limit of {limit} bytes")]
    PackageTooLarge { limit: u64 },
    #[error("part `{name}` expands {ratio} times, which looks like a zip bomb")]
    SuspiciousCompression { name: String, ratio: u64 },
    #[error("part name `{0}` is not allowed")]
    UnsafePartName(String),
    #[error("part `{0}` appears more than once")]
    DuplicatePart(String),
    #[error("part `{0}` is encrypted, which is not supported")]
    Encrypted(String),
    #[error("the package has no `{0}` part")]
    MissingPart(String),
    #[error("part `{name}` is not valid XML: {reason}")]
    InvalidXml { name: String, reason: String },
    #[error("could not read the package: {0}")]
    Io(#[from] std::io::Error),
    #[error("could not write the package: {0}")]
    Write(String),
}
