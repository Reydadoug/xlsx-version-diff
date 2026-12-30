// All diffing happens in the renderer (SheetJS + fast-diff); the Rust side
// only hosts the webview. The app is fully offline and has no backend logic.
#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    tauri::Builder::default()
        .run(tauri::generate_context!())
        .expect("error while running XLSX Version Diff");
}
