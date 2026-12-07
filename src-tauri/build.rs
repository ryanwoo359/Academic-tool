fn main() {
    // The app icon is built into the program: rebuild whenever it changes
    // (otherwise `npx tauri dev` keeps showing the old one).
    println!("cargo:rerun-if-changed=icons");
    println!("cargo:rerun-if-changed=tauri.conf.json");
    // Declaring the app's commands creates an "allow-<command>" permission for each,
    // which capabilities/default.json grants to the app's pages.
    tauri_build::try_build(
        tauri_build::Attributes::new().app_manifest(tauri_build::AppManifest::new().commands(&[
            "save_file",
            "get_export_folder",
            "choose_export_folder",
            "clear_export_folder",
        ])),
    )
    .expect("failed to run tauri-build");
}
