//! Writer commands: documents open for editing live here, in memory, between
//! calls. Each is known to the interface by a number (its handle).

use std::collections::HashMap;
use std::path::Path;
use std::sync::atomic::{AtomicU32, Ordering};
use std::sync::{Arc, Mutex, OnceLock};

use oz_documents::writer::{write_pdf, AddedImage, WriterSession};
use oz_documents::{ErrorCode, FileInfo};
use oz_ooxml::word::{SaveRequest, WordDocument};
use oz_pdf::{DisplayList, FontLibrary};
use serde::Serialize;
use tauri::ipc::{InvokeBody, Request, Response};
use tauri::{AppHandle, State};

use crate::commands::CommandError;

/// Fonts that ship with Office Zero, in `public/fonts`.
const BUNDLED_FONTS: &[&str] = &[
    "Carlito-Regular.ttf",
    "Carlito-Bold.ttf",
    "Carlito-Italic.ttf",
    "Carlito-BoldItalic.ttf",
    "Caladea-Regular.ttf",
    "Caladea-Bold.ttf",
    "Caladea-Italic.ttf",
    "Caladea-BoldItalic.ttf",
    "LiberationSans-Regular.ttf",
    "LiberationSans-Bold.ttf",
    "LiberationSans-Italic.ttf",
    "LiberationSans-BoldItalic.ttf",
    "LiberationSerif-Regular.ttf",
    "LiberationSerif-Bold.ttf",
    "LiberationSerif-Italic.ttf",
    "LiberationSerif-BoldItalic.ttf",
    "LiberationMono-Regular.ttf",
    "LiberationMono-Bold.ttf",
    "LiberationMono-Italic.ttf",
    "LiberationMono-BoldItalic.ttf",
];

#[derive(Default)]
pub struct WriterSessions {
    next: AtomicU32,
    open: Mutex<HashMap<u32, Arc<Mutex<WriterSession>>>>,
}

impl WriterSessions {
    fn insert(&self, session: WriterSession) -> Result<u32, CommandError> {
        let handle = self.next.fetch_add(1, Ordering::Relaxed) + 1;
        self.open
            .lock()
            .map_err(|_| CommandError::io("Office Zero could not open the document."))?
            .insert(handle, Arc::new(Mutex::new(session)));
        Ok(handle)
    }

    fn get(&self, handle: u32) -> Result<Arc<Mutex<WriterSession>>, CommandError> {
        self.open
            .lock()
            .ok()
            .and_then(|open| open.get(&handle).cloned())
            .ok_or_else(|| CommandError::io("This document is no longer open."))
    }
}

fn locked(
    session: &Mutex<WriterSession>,
) -> Result<std::sync::MutexGuard<'_, WriterSession>, CommandError> {
    session.lock().map_err(|_| {
        CommandError::io("This document is no longer available because of an earlier problem.")
    })
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct OpenedWriter {
    handle: u32,
    file: Option<FileInfo>,
    document: WordDocument,
}

#[tauri::command(async)]
pub fn writer_open(
    sessions: State<'_, WriterSessions>,
    path: String,
) -> Result<OpenedWriter, CommandError> {
    let (session, file, document) = WriterSession::open(Path::new(&path))?;
    Ok(OpenedWriter {
        handle: sessions.insert(session)?,
        file: Some(file),
        document,
    })
}

#[tauri::command(async)]
pub fn writer_new(sessions: State<'_, WriterSessions>) -> Result<OpenedWriter, CommandError> {
    let (session, document) = WriterSession::blank()?;
    Ok(OpenedWriter {
        handle: sessions.insert(session)?,
        file: None,
        document,
    })
}

#[tauri::command(async)]
pub fn writer_close(sessions: State<'_, WriterSessions>, handle: u32) {
    if let Ok(mut open) = sessions.open.lock() {
        open.remove(&handle);
    }
}

/// The bytes of a picture in the document, for display.
#[tauri::command(async)]
pub fn writer_media(
    sessions: State<'_, WriterSessions>,
    handle: u32,
    name: String,
) -> Result<Response, CommandError> {
    let session = sessions.get(handle)?;
    let bytes = locked(&session)?
        .media(&name)
        .ok_or_else(|| CommandError::io("A picture in this document could not be found."))?;
    Ok(Response::new(bytes))
}

#[tauri::command(async)]
pub fn writer_add_image(
    sessions: State<'_, WriterSessions>,
    handle: u32,
    path: String,
) -> Result<AddedImage, CommandError> {
    let session = sessions.get(handle)?;
    let added = locked(&session)?.add_image_file(Path::new(&path))?;
    Ok(added)
}

/// Adds a picture sent as raw bytes, such as one pasted from another program.
/// The document handle travels in the `x-handle` header.
#[tauri::command(async)]
pub fn writer_add_image_data(
    sessions: State<'_, WriterSessions>,
    request: Request<'_>,
) -> Result<AddedImage, CommandError> {
    let handle: u32 = request
        .headers()
        .get("x-handle")
        .and_then(|value| value.to_str().ok())
        .and_then(|value| value.parse().ok())
        .ok_or_else(|| CommandError::io("The picture could not be added."))?;
    let InvokeBody::Raw(bytes) = request.body() else {
        return Err(CommandError::io("The picture could not be added."));
    };
    let session = sessions.get(handle)?;
    let added = locked(&session)?.add_image(bytes.clone(), "The pasted picture")?;
    Ok(added)
}

#[tauri::command(async)]
pub fn writer_save(
    sessions: State<'_, WriterSessions>,
    handle: u32,
    request: SaveRequest,
    path: String,
) -> Result<FileInfo, CommandError> {
    let session = sessions.get(handle)?;
    let info = locked(&session)?.save(&request, Path::new(&path))?;
    Ok(info)
}

fn font_library(app: &AppHandle) -> &'static FontLibrary {
    // The library is built once and lives as long as the app.
    static LIBRARY: OnceLock<FontLibrary> = OnceLock::new();
    LIBRARY.get_or_init(|| {
        let resolver = app.asset_resolver();
        let dev_folder = Path::new(env!("CARGO_MANIFEST_DIR")).join("../public/fonts");
        let fonts = BUNDLED_FONTS
            .iter()
            .filter_map(|name| {
                resolver
                    .get(format!("fonts/{name}"))
                    .map(|asset| asset.bytes)
                    .or_else(|| std::fs::read(dev_folder.join(name)).ok())
            })
            .collect();
        FontLibrary::new(fonts, true)
    })
}

/// Draws the pages the interface laid out into a PDF file.
#[tauri::command(async)]
pub fn writer_export_pdf(
    app: AppHandle,
    sessions: State<'_, WriterSessions>,
    handle: u32,
    list: DisplayList,
    path: String,
) -> Result<(), CommandError> {
    let session = sessions.get(handle)?;
    let fonts = font_library(&app);
    let bytes = {
        let session = locked(&session)?;
        oz_pdf::render(&list, fonts, &|key| session.media(key)).map_err(|error| CommandError {
            code: ErrorCode::Io,
            message: format!("The PDF could not be made. {error}"),
        })?
    };
    write_pdf(&bytes, Path::new(&path))?;
    Ok(())
}
