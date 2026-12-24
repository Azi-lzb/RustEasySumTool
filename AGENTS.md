# 项目开发约定

- **活跃实现是 Rust**：目录 `ByRust/`。后续新功能、BUG 修复、测试和发布都只维护 Rust 版。
- **Python 版已冻结**：v0.6.5 的完整快照在 `backup/python-v0.6.5-20261224/` 与同名 ZIP（`backup/` 已被 `.gitignore` 忽略，仅作本地备份）。除非用户明确要求恢复或修改 Python，否则不要改动根目录的 `app.py`、`summary_tool/`、`build.py`、Python `tests/`、`requirements*.txt` 或 `*.bat`，也不要重新打包 Python 版。
- 根目录的 Python 源码暂时保留作历史参考；`ByRust/tests/parity.py` 等跨语言对照脚本属于旧版验证工具，不构成继续维护 Python 的理由。
- Rust 改完后的最低验证：`cargo fmt --check`、`cargo clippy --all-targets --locked -- -D warnings`、`cargo test --locked`。发布产物由 `ByRust/build.ps1` 或等价的 `cargo build --release --locked` 打包到 `dist/`。
- Rust 当前版本见 `ByRust/Cargo.toml`；修改行为后同步递增 `ByRust/Cargo.toml` 与 `ByRust/Cargo.lock` 的版本。
