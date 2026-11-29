//! The commands the interface can call. Each is a thin wrapper: the work is
//! done by the `oz-documents` and `oz-storage` crates, which are tested on
//! their own.

use std::path::{Path, PathBuf};
use std::sync::atomic::{AtomicU32, Ordering};
use std::sync::Mutex;

use oz_documents::{DocumentError, ErrorCode, FileInfo};
use oz_ooxml::DocumentKind;
use oz_storage::{KvError, KvStore};
use serde::Serialize;
use tauri::{AppHandle, Manager, State, WebviewUrl, WebviewWindow, WebviewWindowBuilder};

/// The label of the first window.
pub const MAIN_WINDOW: &str = "main";

/// Files the app was started with, waiting for the main window to ask for them.
#[derive(Default)]
pub struct LaunchPaths(pub Mutex<Vec<String>>);

/// Numbers document windows so each gets a label of its own.
#[derive(Default)]
pub struct WindowCounter(pub AtomicU32);

/// An error in the shape the interface expects: a code and a message to show.
#[derive(Debug, Serialize)]
pub struct CommandError {
    pub(crate) code: ErrorCode,
    pub(crate) message: String,
}

impl From<DocumentError> for CommandError {
    fn from(error: DocumentError) -> Self {
        CommandError {
            code: error.code,
            message: error.message,
        }
    }
}

impl CommandError {
    pub(crate) fn io(message: impl Into<String>) -> Self {
        CommandError {
            code: ErrorCode::Io,
            message: message.into(),
        }
    }
}

impl From<KvError> for CommandError {
    fn from(error: KvError) -> Self {
        CommandError::io(format!("Office Zero could not save its settings. {error}"))
    }
}

fn store(app: &AppHandle) -> Result<KvStore, CommandError> {
    let folder = app
        .path()
        .app_data_dir()
        .map_err(|error| CommandError::io(format!("No settings folder is available. {error}")))?;
    Ok(KvStore::new(folder.join("state")))
}

#[tauri::command(async)]
pub fn inspect_file(path: String) -> Result<FileInfo, CommandError> {
    Ok(oz_documents::inspect_file(Path::new(&path))?)
}

#[tauri::command(async)]
pub fn create_blank(kind: DocumentKind, path: String) -> Result<FileInfo, CommandError> {
    Ok(oz_documents::create_blank(kind, Path::new(&path))?)
}

#[tauri::command(async)]
pub fn save_copy(source: String, destination: String) -> Result<FileInfo, CommandError> {
    Ok(oz_documents::save_copy(
        Path::new(&source),
        Path::new(&destination),
    )?)
}

#[tauri::command(async)]
pub fn paths_exist(paths: Vec<String>) -> Vec<bool> {
    paths
        .iter()
        .map(|path| PathBuf::from(path).is_file())
        .collect()
}

#[tauri::command(async)]
pub fn kv_read(app: AppHandle, key: String) -> Result<Option<String>, CommandError> {
    Ok(store(&app)?.read(&key)?)
}

#[tauri::command(async)]
pub fn kv_write(app: AppHandle, key: String, value: String) -> Result<(), CommandError> {
    Ok(store(&app)?.write(&key, &value)?)
}

#[tauri::command(async)]
pub fn kv_remove(app: AppHandle, key: String) -> Result<(), CommandError> {
    Ok(store(&app)?.remove(&key)?)
}

#[tauri::command(async)]
pub fn kv_list(app: AppHandle, prefix: String) -> Result<Vec<String>, CommandError> {
    Ok(store(&app)?.list(&prefix)?)
}

/// Hands the main window the files the app was started with, once.
#[tauri::command]
pub fn take_launch_paths(window: WebviewWindow, pending: State<'_, LaunchPaths>) -> Vec<String> {
    if window.label() != MAIN_WINDOW {
        return Vec::new();
    }
    match pending.0.lock() {
        Ok(mut paths) => std::mem::take(&mut *paths),
        Err(_) => Vec::new(),
    }
}

/// Opens another window. `query` is the launch request the new window starts with.
///
/// This must be an async command: creating a window from a synchronous
/// command deadlocks on Windows.
#[tauri::command]
pub async fn open_window(
    app: AppHandle,
    counter: State<'_, WindowCounter>,
    query: String,
) -> Result<(), CommandError> {
    let safe = query.len() <= 8192
        && query
            .bytes()
            .all(|b| b.is_ascii_alphanumeric() || b"=&%+-_.~*".contains(&b));
    if !safe {
        return Err(CommandError::io("The new window could not be opened."));
    }
    let number = counter.0.fetch_add(1, Ordering::Relaxed) + 1;
    let label = format!("doc-{number}");
    build_window(&app, &label, &format!("index.html?{query}")).map_err(|error| {
        CommandError::io(format!("The new window could not be opened. {error}"))
    })?;
    Ok(())
}

/// Creates a window with the settings every Office Zero window shares.
pub fn build_window(app: &AppHandle, label: &str, url: &str) -> tauri::Result<WebviewWindow> {
    WebviewWindowBuilder::new(app, label, WebviewUrl::App(url.into()))
        .title("Office Zero")
        .inner_size(1280.0, 800.0)
        .min_inner_size(760.0, 520.0)
        .decorations(false)
        .center()
        .build()
}
