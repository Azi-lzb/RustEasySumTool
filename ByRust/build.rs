fn main() {
    if std::env::var("CARGO_CFG_TARGET_OS").as_deref() == Ok("windows")
        && std::env::var_os("CARGO_FEATURE_CLI").is_some()
    {
        let mut resource = winresource::WindowsResource::new();
        resource
            .set("ProductName", "Rust-Summary")
            .set("FileDescription", "Rust-Summary")
            .set("InternalName", "Rust-Summary")
            .set("OriginalFilename", "Rust-Summary.exe")
            .set("FileVersion", env!("CARGO_PKG_VERSION"))
            .set("ProductVersion", env!("CARGO_PKG_VERSION"));
        if std::env::var("PROFILE").as_deref() == Ok("release") {
            // Keep the release executable as a normal-integrity process.
            // Opening files through Explorer must not require administrator
            // privileges.
            resource.set_manifest(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <assemblyIdentity version="1.0.0.0" processorArchitecture="*" name="ExcelSummaryRust" type="win32"/>
  <description>Excel template summary tool</description>
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v3">
    <security>
      <requestedPrivileges>
        <requestedExecutionLevel level="asInvoker" uiAccess="false"/>
      </requestedPrivileges>
    </security>
  </trustInfo>
  <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1">
    <application>
      <supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}"/>
    </application>
  </compatibility>
</assembly>
"#,
            );
        }
        resource
            .compile()
            .expect("compile Windows version resource");
    }
}
