#![cfg(all(windows, target_vendor = "win7", feature = "cli"))]

#[test]
fn win7_executable_has_no_known_newer_loader_imports() {
    let checker = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("verify-win7.ps1");
    let architecture = if cfg!(target_pointer_width = "64") {
        "x64"
    } else {
        "x86"
    };
    let shell = std::env::var_os("WIN7_BUILD_POWERSHELL").unwrap_or_else(|| "pwsh".into());
    let result = std::process::Command::new(shell)
        .args(["-NoProfile", "-NonInteractive", "-File"])
        .arg(checker)
        .args(["-Executable", env!("CARGO_BIN_EXE_excel-summary-rust")])
        .args(["-Architecture", architecture])
        .output()
        .unwrap();
    assert!(
        result.status.success(),
        "{}{}",
        String::from_utf8_lossy(&result.stdout),
        String::from_utf8_lossy(&result.stderr)
    );
}
