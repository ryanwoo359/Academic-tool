//! UCSF Tool - desktop shell (macOS and Windows).
//!
//! The whole app (frontend/, built into frontend/dist) runs in the window: files
//! are read, scored, cleaned and written there with ExcelJS. This shell only adds
//! what a web page can't do on its own:
//!
//! - `save_file`: the page hands over a finished file (raw bytes, with its name in the
//!   `x-file-name` header). It's written straight into the export folder chosen on the
//!   Settings page, or, when none is set (or it has gone missing), wherever the user
//!   picks in the Save dialog. An existing file is never replaced.
//! - `get_export_folder` / `choose_export_folder` / `clear_export_folder`: that folder,
//!   kept in settings.json in the app's config folder.
//!
//! `--self-test` checks the app's pages are bundled, prints SELF-TEST OK / SELF-TEST FAILED
//! and exits with 0 / 1 (used by the build scripts).

#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::path::{Path, PathBuf};

use serde_json::{json, Value};
use tauri::ipc::{InvokeBody, Request};
use tauri::{AppHandle, Manager};
use tauri_plugin_dialog::DialogExt;

// --------------------------------------------------------------------------
// Saving files
// --------------------------------------------------------------------------
fn default_save_dir(app: &AppHandle) -> Option<PathBuf> {
    let paths = app.path();
    paths
        .download_dir()
        .ok()
        .filter(|d| d.is_dir())
        .or_else(|| paths.home_dir().ok())
}

/// `dir/name`, or `dir/name (2).xlsx`, `(3)`... when that file already exists, so nothing is overwritten.
fn unique_path(dir: &Path, name: &str, exists: impl Fn(&Path) -> bool) -> PathBuf {
    let first = dir.join(name);
    if !exists(&first) {
        return first;
    }
    let (stem, ext) = match name.rfind('.') {
        Some(i) if i > 0 => (&name[..i], &name[i..]),
        _ => (name, ""),
    };
    (2..)
        .map(|n| dir.join(format!("{stem} ({n}){ext}")))
        .find(|p| !exists(p))
        .expect("an unused name")
}

/// Undo the page's encodeURIComponent (the name can have any characters; a header can't).
fn percent_decode(text: &str) -> String {
    let bytes = text.as_bytes();
    let mut out = Vec::with_capacity(bytes.len());
    let mut i = 0;
    while i < bytes.len() {
        let hex = |b: u8| (b as char).to_digit(16);
        match (bytes[i], bytes.get(i + 1).and_then(|b| hex(*b)), bytes.get(i + 2).and_then(|b| hex(*b))) {
            (b'%', Some(hi), Some(lo)) => {
                out.push((hi * 16 + lo) as u8);
                i += 3;
            }
            (b, _, _) => {
                out.push(b);
                i += 1;
            }
        }
    }
    String::from_utf8_lossy(&out).into_owned()
}

/// A file name that is safe on macOS and Windows: no folders, no characters Windows refuses.
fn safe_file_name(name: &str) -> String {
    let cleaned: String = name
        .chars()
        .map(|c| if c.is_control() || "/\\:*?\"<>|".contains(c) { '_' } else { c })
        .collect();
    let cleaned = cleaned.trim().trim_matches('.').trim();
    if cleaned.is_empty() {
        "download.xlsx".into()
    } else {
        cleaned.into()
    }
}

fn saved(target: &Path, body: &[u8], extra: Value) -> Value {
    match std::fs::write(target, body) {
        Ok(()) => {
            let mut out = json!({
                "saved": target.display().to_string(),
                "name": target.file_name().map(|n| n.to_string_lossy().into_owned()).unwrap_or_default(),
            });
            if let (Some(out), Some(extra)) = (out.as_object_mut(), extra.as_object()) {
                out.extend(extra.clone());
            }
            out
        }
        Err(e) => json!({ "error": format!("Could not save the file: {e}") }),
    }
}

fn save_file_blocking(app: &AppHandle, name: &str, body: &[u8]) -> Value {
    // An export folder is set: save straight into it, no dialog.
    let folder = export_folder(app);
    if let Some(dir) = folder.as_ref().filter(|d| d.is_dir()) {
        let target = unique_path(dir, name, |p| p.exists());
        return saved(&target, body, json!({ "folder": dir.display().to_string() }));
    }

    let mut dialog = app
        .dialog()
        .file()
        .set_title("Save")
        .set_file_name(name)
        .add_filter("Excel Workbook", &["xlsx"]);
    if let Some(window) = app.get_webview_window("main") {
        dialog = dialog.set_parent(&window);
    }
    if let Some(dir) = default_save_dir(app) {
        dialog = dialog.set_directory(dir);
    }
    let Some(chosen) = dialog.blocking_save_file() else {
        return json!({ "cancelled": true });
    };
    let Ok(mut target) = chosen.into_path() else {
        return json!({ "error": "Could not save the file." });
    };
    if !target.extension().is_some_and(|e| e.eq_ignore_ascii_case("xlsx")) {
        target.set_extension("xlsx");
    }
    // Tell the page when the export folder was set but couldn't be used.
    let extra = match folder {
        Some(missing) => json!({ "missingFolder": missing.display().to_string() }),
        None => json!({}),
    };
    saved(&target, body, extra)
}

/// Called by the page (frontend/src/desktop.ts) with the file's bytes and its name in the
/// `x-file-name` header. Returns {saved, name, folder?, missingFolder?} | {cancelled: true} | {error}.
#[tauri::command]
async fn save_file(app: AppHandle, request: Request<'_>) -> Result<Value, String> {
    let InvokeBody::Raw(body) = request.body() else {
        return Ok(json!({ "error": "Could not save the file." }));
    };
    let name = request
        .headers()
        .get("x-file-name")
        .and_then(|v| v.to_str().ok())
        .map(percent_decode)
        .map(|n| safe_file_name(&n))
        .unwrap_or_else(|| "download.xlsx".into());
    let body = body.clone();
    // The dialog waits for the user, so keep it off the main thread.
    Ok(tauri::async_runtime::spawn_blocking(move || save_file_blocking(&app, &name, &body))
        .await
        .unwrap_or_else(|_| json!({ "error": "Could not save the file." })))
}

// --------------------------------------------------------------------------
// Export folder (Settings page)
// --------------------------------------------------------------------------
const EXPORT_FOLDER_KEY: &str = "exportFolder";

fn settings_file(app: &AppHandle) -> Option<PathBuf> {
    app.path().app_config_dir().ok().map(|d| d.join("settings.json"))
}

fn read_settings(app: &AppHandle) -> Value {
    settings_file(app)
        .and_then(|f| std::fs::read_to_string(f).ok())
        .and_then(|text| serde_json::from_str::<Value>(&text).ok())
        .filter(Value::is_object)
        .unwrap_or_else(|| json!({}))
}

fn write_settings(app: &AppHandle, settings: &Value) -> Result<(), String> {
    let file = settings_file(app).ok_or("The app's settings folder couldn't be found.")?;
    if let Some(dir) = file.parent() {
        std::fs::create_dir_all(dir).map_err(|e| e.to_string())?;
    }
    let text = serde_json::to_string_pretty(settings).map_err(|e| e.to_string())?;
    std::fs::write(file, text).map_err(|e| e.to_string())
}

fn folder_from_settings(settings: &Value) -> Option<PathBuf> {
    settings
        .get(EXPORT_FOLDER_KEY)
        .and_then(Value::as_str)
        .filter(|s| !s.trim().is_empty())
        .map(PathBuf::from)
}

fn export_folder(app: &AppHandle) -> Option<PathBuf> {
    folder_from_settings(&read_settings(app))
}

fn set_export_folder(app: &AppHandle, folder: Option<&Path>) -> Result<(), String> {
    let mut settings = read_settings(app);
    if let Some(map) = settings.as_object_mut() {
        match folder {
            Some(f) => map.insert(EXPORT_FOLDER_KEY.into(), json!(f.display().to_string())),
            None => map.remove(EXPORT_FOLDER_KEY),
        };
    }
    write_settings(app, &settings)
}

fn folder_status(app: &AppHandle) -> Value {
    match export_folder(app) {
        Some(f) => json!({ "folder": f.display().to_string(), "available": f.is_dir() }),
        None => json!({ "folder": null, "available": false }),
    }
}

/// The export folder for the Settings page: {folder: path | null, available: bool}.
#[tauri::command]
fn get_export_folder(app: AppHandle) -> Value {
    folder_status(&app)
}

fn choose_export_folder_blocking(app: &AppHandle) -> Value {
    let mut dialog = app.dialog().file().set_title("Choose an export folder");
    if let Some(window) = app.get_webview_window("main") {
        dialog = dialog.set_parent(&window);
    }
    if let Some(dir) = export_folder(app).filter(|d| d.is_dir()).or_else(|| default_save_dir(app)) {
        dialog = dialog.set_directory(dir);
    }
    let Some(chosen) = dialog.blocking_pick_folder() else {
        return json!({ "cancelled": true });
    };
    let Ok(folder) = chosen.into_path() else {
        return json!({ "error": "That folder can't be used." });
    };
    match set_export_folder(app, Some(&folder)) {
        Ok(()) => folder_status(app),
        Err(e) => json!({ "error": format!("Could not save the setting: {e}") }),
    }
}

/// Shows a folder picker and remembers the choice. Returns the new status, {cancelled} or {error}.
#[tauri::command]
async fn choose_export_folder(app: AppHandle) -> Value {
    tauri::async_runtime::spawn_blocking(move || choose_export_folder_blocking(&app))
        .await
        .unwrap_or_else(|_| json!({ "error": "Could not open the folder picker." }))
}

/// Forgets the export folder, so every download asks where to save again.
#[tauri::command]
fn clear_export_folder(app: AppHandle) -> Value {
    match set_export_folder(&app, None) {
        Ok(()) => folder_status(&app),
        Err(e) => json!({ "error": format!("Could not save the setting: {e}") }),
    }
}

// --------------------------------------------------------------------------
// Self-test: are the app's pages bundled?
// --------------------------------------------------------------------------
fn self_test(app: &AppHandle) -> i32 {
    let resolver = app.asset_resolver();
    let text = |path: &str| resolver.get(path.to_string()).map(|a| String::from_utf8_lossy(&a.bytes).into_owned());
    let mut problems = Vec::new();
    match text("index.html") {
        None => problems.push("index.html is missing".to_string()),
        Some(page) => {
            if !page.contains("id=\"root\"") {
                problems.push("index.html has no app".into());
            }
            // the app's script: <script type="module" crossorigin src="./assets/index-....js">
            let script = page
                .split("src=\"")
                .skip(1)
                .filter_map(|s| s.split('"').next())
                .find(|s| s.ends_with(".js"))
                .map(|s| s.trim_start_matches("./").trim_start_matches('/').to_string());
            match script.and_then(|s| text(&s)) {
                None => problems.push("the app's script is missing".into()),
                Some(js) => {
                    for expect in ["Q13 Pts", "Point biserial", "save_file", "choose_export_folder"] {
                        if !js.contains(expect) {
                            problems.push(format!("the app's script is missing {expect:?}"));
                        }
                    }
                }
            }
        }
    }
    for logo in ["logo-light-mode.png", "logo-dark-mode.png"] {
        if text(logo).is_none() {
            problems.push(format!("{logo} is missing"));
        }
    }
    if problems.is_empty() {
        println!("SELF-TEST OK");
        0
    } else {
        println!("SELF-TEST FAILED: {}", problems.join("; "));
        1
    }
}

// --------------------------------------------------------------------------
// App
// --------------------------------------------------------------------------
fn main() {
    let testing = std::env::args().any(|a| a == "--self-test");

    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .invoke_handler(tauri::generate_handler![
            save_file,
            get_export_folder,
            choose_export_folder,
            clear_export_folder
        ])
        .setup(move |app| {
            if testing {
                std::process::exit(self_test(app.handle()));
            }
            Ok(())
        })
        .run(tauri::generate_context!())
        .expect("error while starting UCSF Tool");
}

#[cfg(test)]
mod tests {
    use super::{folder_from_settings, percent_decode, safe_file_name, unique_path};
    use serde_json::json;
    use std::path::{Path, PathBuf};

    #[test]
    fn never_overwrites_an_existing_file() {
        let dir = Path::new("/exports");
        let taken = |names: &'static [&'static str]| move |p: &Path| names.iter().any(|n| p == dir.join(n));
        assert_eq!(unique_path(dir, "quiz.xlsx", taken(&[])), dir.join("quiz.xlsx"));
        assert_eq!(unique_path(dir, "quiz.xlsx", taken(&["quiz.xlsx"])), dir.join("quiz (2).xlsx"));
        assert_eq!(
            unique_path(dir, "quiz.xlsx", taken(&["quiz.xlsx", "quiz (2).xlsx"])),
            dir.join("quiz (3).xlsx")
        );
        assert_eq!(unique_path(dir, "notes", taken(&["notes"])), dir.join("notes (2)"));
    }

    #[test]
    fn reads_the_export_folder_setting() {
        assert_eq!(folder_from_settings(&json!({"exportFolder": "/Users/a/Exams"})), Some(PathBuf::from("/Users/a/Exams")));
        assert_eq!(folder_from_settings(&json!({"exportFolder": "  "})), None);
        assert_eq!(folder_from_settings(&json!({"exportFolder": null})), None);
        assert_eq!(folder_from_settings(&json!({})), None);
    }

    #[test]
    fn reads_the_file_name_from_the_page() {
        assert_eq!(percent_decode("quiz_analyzed.xlsx"), "quiz_analyzed.xlsx");
        assert_eq!(percent_decode("Unit%203%20%E2%80%93%20caf%C3%A9.xlsx"), "Unit 3 – café.xlsx");
        assert_eq!(percent_decode("100%"), "100%");
        assert_eq!(safe_file_name("a/b\\c:d*e?.xlsx"), "a_b_c_d_e_.xlsx");
        assert_eq!(safe_file_name("../x.xlsx"), "_x.xlsx");
        assert_eq!(safe_file_name("  "), "download.xlsx");
    }
}
