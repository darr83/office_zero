//! The Office Zero desktop shell.
//!
//! This crate is deliberately thin. It owns the windows, hands files from the
//! operating system to the interface, and exposes the document core as
//! commands. Everything about documents themselves lives in `crates/`.

mod commands;
mod launch;
mod writer;

use std::sync::Mutex;

use tauri::{AppHandle, Emitter, Manager};

use commands::{LaunchPaths, WindowCounter, MAIN_WINDOW};

/// Event sent to a window when the app is asked to open files while running.
const OPEN_PATHS_EVENT: &str = "office-zero://open-paths";

/// Brings a window to the front, restoring it if it was minimised.
fn focus(window: &tauri::WebviewWindow) {
    let _ = window.unminimize();
    let _ = window.show();
    let _ = window.set_focus();
}

/// Handles a second launch: the files it was given open in the running app.
fn on_second_instance(app: &AppHandle, args: Vec<String>, cwd: String) {
    let paths = launch::paths_from_args(args.iter().skip(1), std::path::Path::new(&cwd));
    let window = app
        .get_webview_window(MAIN_WINDOW)
        .or_else(|| app.webview_windows().into_values().next());

    match window {
        Some(window) => {
            focus(&window);
            if !paths.is_empty() {
                let _ = app.emit_to(window.label(), OPEN_PATHS_EVENT, paths);
            }
        }
        // Every window has been closed but the process is still winding down.
        None => {
            if let Ok(mut pending) = app.state::<LaunchPaths>().0.lock() {
                pending.extend(paths);
            }
            let _ = commands::build_window(app, MAIN_WINDOW, "index.html");
        }
    }
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    let launch_paths = std::env::current_dir()
        .map(|cwd| launch::paths_from_args(std::env::args().skip(1), &cwd))
        .unwrap_or_default();

    tauri::Builder::default()
        // Must be the first plugin, so a second launch exits before doing anything else.
        .plugin(tauri_plugin_single_instance::init(on_second_instance))
        .plugin(tauri_plugin_dialog::init())
        .manage(LaunchPaths(Mutex::new(launch_paths)))
        .manage(WindowCounter::default())
        .manage(writer::WriterSessions::default())
        .invoke_handler(tauri::generate_handler![
            commands::inspect_file,
            commands::create_blank,
            commands::save_copy,
            commands::paths_exist,
            commands::kv_read,
            commands::kv_write,
            commands::kv_remove,
            commands::kv_list,
            commands::take_launch_paths,
            commands::open_window,
            writer::writer_open,
            writer::writer_new,
            writer::writer_close,
            writer::writer_media,
            writer::writer_add_image,
            writer::writer_add_image_data,
            writer::writer_save,
            writer::writer_export_pdf,
        ])
        .run(tauri::generate_context!())
        .expect("Office Zero could not start");
}
