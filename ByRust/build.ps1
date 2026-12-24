param(
    [switch]$SkipChecks,
    [switch]$Windows7,
    [ValidateSet('x64','x86')][string]$Architecture = 'x64',
    [string]$Windows7Toolchain = 'nightly-2026-11-29'
)
$ErrorActionPreference = 'Stop'
$rustProject = $PSScriptRoot
$projectRoot = Split-Path -Parent $rustProject
$localTools = Join-Path $projectRoot '.build/rust-tools'
if (-not (Get-Command cargo -ErrorAction SilentlyContinue)) {
    $localCargo = Join-Path $localTools 'cargo/bin'
    if (-not (Test-Path -LiteralPath (Join-Path $localCargo 'cargo.exe'))) { throw '请安装Rust stable及MSVC C++工具链，再执行本脚本。' }
    $env:RUSTUP_HOME = Join-Path $localTools 'rustup'
    $env:CARGO_HOME = Join-Path $localTools 'cargo'
    $env:PATH = $localCargo + ';' + $env:PATH
}
$manifest = Join-Path $rustProject 'Cargo.toml'
if (-not $Windows7 -and $Architecture -ne 'x64') { throw 'Architecture仅用于Windows7兼容包。' }
$buildArguments = @('build','--release','--locked','--manifest-path',$manifest)
$cargoToolchain = @()
$variant = ''
$target = ''
if ($Windows7) {
    # Win7 std and getrandom select their legacy APIs from the target vendor.
    # Keep the nightly pinned: this Tier 3 target has no prebuilt standard library.
    $target = if ($Architecture -eq 'x64') { 'x86_64-win7-windows-msvc' } else { 'i686-win7-windows-msvc' }
    $cargoToolchain = @("+$Windows7Toolchain")
    $buildArguments += @('--target',$target,'-Z','build-std=std,panic_unwind')
    $variant = "_Win7_$Architecture"
}
if (-not $SkipChecks) {
    & cargo fmt --manifest-path $manifest --check
    if ($LASTEXITCODE -ne 0) { throw 'Rust格式检查失败。' }
    & cargo clippy --manifest-path $manifest --all-targets --locked -- -D warnings
    if ($LASTEXITCODE -ne 0) { throw 'Rust静态检查失败。' }
    if (-not $Windows7) {
        & cargo test --manifest-path $manifest --locked
        if ($LASTEXITCODE -ne 0) { throw 'Rust测试失败。' }
    }
}
$originalFlags = $env:RUSTFLAGS
$originalShell = $env:WIN7_BUILD_POWERSHELL
try {
    if ($Windows7) {
        # Static CRT avoids requiring a separately installed modern VC++ runtime.
        $env:RUSTFLAGS = "$originalFlags -C target-feature=+crt-static".Trim()
        $env:WIN7_BUILD_POWERSHELL = (Get-Process -Id $PID).Path
        if (-not $SkipChecks) {
            & cargo @cargoToolchain test --release --locked --manifest-path $manifest --target $target -Z build-std=std,panic_unwind
            if ($LASTEXITCODE -ne 0) { throw 'Windows7目标测试失败。' }
        }
    }
    & cargo @cargoToolchain @buildArguments
    if ($LASTEXITCODE -ne 0) { throw 'Rust发行版编译失败。Windows7构建需先安装指定nightly和rust-src组件。' }
} finally {
    $env:RUSTFLAGS = $originalFlags
    $env:WIN7_BUILD_POWERSHELL = $originalShell
}
$metadata = & cargo metadata --format-version 1 --no-deps --manifest-path $manifest | ConvertFrom-Json
if ($LASTEXITCODE -ne 0) { throw '无法读取Cargo元数据。' }
$version = $metadata.packages[0].version
$distribution = Join-Path $projectRoot 'dist'
New-Item -ItemType Directory -Path $distribution -Force | Out-Null
$compiled = if ($Windows7) { Join-Path $metadata.target_directory "$target/release/excel-summary-rust.exe" } else { Join-Path $metadata.target_directory 'release/excel-summary-rust.exe' }
if ($Windows7) {
    & (Join-Path $rustProject 'verify-win7.ps1') -Executable $compiled -Architecture $Architecture
    if (-not $?) { throw 'Windows7导入检查失败。' }
}
$executable = Join-Path $distribution "Excel 模板汇总工具_Rust${variant}_v$version.exe"
Copy-Item -LiteralPath $compiled -Destination $executable -Force
Copy-Item -LiteralPath (Join-Path $projectRoot 'config.xlsx') -Destination (Join-Path $distribution 'config.xlsx') -Force
$manual = Join-Path $projectRoot '使用说明.docx'
if (-not (Test-Path -LiteralPath $manual)) { throw '缺少使用说明.docx，请将Word使用说明放在项目根目录。' }
$manualOutput = Join-Path $distribution '使用说明.docx'
Copy-Item -LiteralPath $manual -Destination $manualOutput -Force
$zipPath = Join-Path $distribution "Excel 模板汇总工具_Rust${variant}.zip"
Compress-Archive -LiteralPath @($executable,(Join-Path $distribution 'config.xlsx'),$manualOutput) -DestinationPath $zipPath -Force
Write-Host "已打包 $executable"
Write-Host "压缩包 $zipPath"
