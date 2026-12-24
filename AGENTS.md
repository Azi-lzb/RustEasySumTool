# 项目开发约定

- **活跃实现是 Rust**：目录 `ByRust/`。后续新功能、BUG 修复、测试和发布都只维护 Rust 版。
- **Python 版已冻结**：只把现有源码留在仓库中作历史参考，不再修改、维护、打包或发布 Python 版。`backup/python-v0.6.5-20261224/` 与同名 ZIP 是本地备份（`backup/` 已被 `.gitignore` 忽略）；已发布的历史 Release 保留，但以后新的 GitHub Release 只放 Rust 资产，不再上传 Python。除非用户明确要求恢复或修改 Python，否则不要改动根目录的 `app.py`、`summary_tool/`、`build.py`、Python `tests/`、`requirements*.txt` 或 `*.bat`。
- **Git 推送与 Release 需用户明确要求**：默认只专注 Rust 功能实现和本地验证。除非用户明确说“推送 / push / 建 Release / 发版”，不要自动执行 `git push`、创建或更新 GitHub Release、上传资产。用户未要求发布时，也不要把普通迭代自动升级为发版流程。
- 根目录的 Python 源码暂时保留作历史参考；`ByRust/tests/parity.py` 等跨语言对照脚本属于旧版验证工具，不构成继续维护 Python 的理由。
- Rust 改完后的最低验证：`cargo fmt --check`、`cargo clippy --all-targets --locked -- -D warnings`、`cargo test --locked`。发布产物由 `ByRust/build.ps1` 或等价的 `cargo build --release --locked` 打包到 `dist/`。
- Rust 当前版本见 `ByRust/Cargo.toml`；修改行为后同步递增 `ByRust/Cargo.toml` 与 `ByRust/Cargo.lock` 的版本。
