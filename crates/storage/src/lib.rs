//! Local storage that never leaves a half-written file behind.

mod atomic;
mod kv;

pub use atomic::atomic_write;
pub use kv::{KvError, KvStore};
