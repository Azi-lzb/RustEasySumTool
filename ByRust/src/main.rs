use clap::Parser;
use excel_summary::model::{Issue, Severity, code_label};
use excel_summary::{
    AggregationRequest, AggregationResult, Aggregator, RunControl, default_output_path,
};
use std::{
    cell::Cell,
    collections::{BTreeMap, BTreeSet},
    io::{self, IsTerminal, Write},
    path::{Path, PathBuf},
    sync::{
        Arc,
        atomic::{AtomicBool, Ordering},
    },
    time::{Instant, SystemTime},
};

#[derive(Parser)]
#[command(
    name = "Rust-Summary",
    version,
    about = "Summarize Excel workbooks using template formulas"
)]
struct Arguments {
    #[arg(long)]
    template: Option<PathBuf>,
    #[arg(long,num_args=0..)]
    sources: Vec<PathBuf>,
    #[arg(long)]
    output: Option<PathBuf>,
    #[arg(long)]
    config: Option<PathBuf>,
    /// 读取源文件的并行工作线程数：0=自动（最多16），1=单线程，可显式指定更大值。
    #[arg(long, value_name = "线程数", default_value_t = 0)]
    threads: usize,
    /// Emit a machine-readable result/error on stdout; progress goes to stderr.
    #[arg(long)]
    json: bool,
    #[arg(long, hide = true)]
    check_dialogs: bool,
}
fn format_span(seconds: f64) -> String {
    if !seconds.is_finite() || seconds < 0.0 {
        return "--".into();
    }
    if seconds < 60.0 {
        return format!("{seconds:.0}秒");
    }
    let total = seconds.round() as u64;
    format!("{}分{:02}秒", total / 60, total % 60)
}

/// Conservative terminal column width: printable ASCII is one column and
/// every other printable character is treated as two. Over-estimating is safe
/// for padding (replacing a shorter line with spaces never wraps past the
/// terminal width cap) and prevents CJK leftovers after a `\r` clear.
fn char_width(character: char) -> usize {
    let code = character as u32;
    if character.is_control()
        || code == 0x200B
        || (0x0300..=0x036F).contains(&code)
        || (0x1AB0..=0x1AFF).contains(&code)
        || (0x1DC0..=0x1DFF).contains(&code)
        || (0x20D0..=0x20FF).contains(&code)
        || (0xFE00..=0xFE0F).contains(&code)
        || (0xFE20..=0xFE2F).contains(&code)
    {
        0
    } else if character.is_ascii() {
        1
    } else {
        2
    }
}

fn display_width(text: &str) -> usize {
    text.chars().map(char_width).sum()
}

/// Turn the engine's per-file progress message into just the filename for
/// the live line. The live line already carries done/total itself.
fn progress_detail(message: &str) -> String {
    let cleaned = message.replace(['\r', '\n'], " ");
    if let Some(rest) = cleaned.strip_prefix("已检查 ")
        && let Some(position) = rest.rfind('（')
    {
        return rest[..position].to_string();
    }
    cleaned
}

fn clip_tail_width(text: &str, limit: usize) -> String {
    if display_width(text) <= limit {
        return text.to_string();
    }
    let ellipsis = '…';
    let ellipsis_width = char_width(ellipsis);
    let mut remaining = limit.saturating_sub(ellipsis_width);
    let mut kept = Vec::new();
    for character in text.chars().rev() {
        let width = char_width(character);
        if width > remaining {
            break;
        }
        remaining -= width;
        kept.push(character);
    }
    kept.reverse();
    let mut result = String::from("…");
    result.extend(kept);
    if display_width(&result) > limit {
        String::new()
    } else {
        result
    }
}

#[cfg(windows)]
fn terminal_columns() -> Option<usize> {
    use std::os::windows::io::AsRawHandle;

    #[repr(C)]
    struct Coord {
        x: i16,
        y: i16,
    }
    #[repr(C)]
    struct SmallRect {
        left: i16,
        top: i16,
        right: i16,
        bottom: i16,
    }
    #[repr(C)]
    struct ConsoleScreenBufferInfo {
        size: Coord,
        cursor: Coord,
        attributes: u16,
        window: SmallRect,
        maximum_window_size: Coord,
    }
    #[link(name = "kernel32")]
    unsafe extern "system" {
        fn GetConsoleScreenBufferInfo(
            handle: *mut core::ffi::c_void,
            info: *mut ConsoleScreenBufferInfo,
        ) -> i32;
    }
    let mut info = std::mem::MaybeUninit::<ConsoleScreenBufferInfo>::uninit();
    let ok = unsafe { GetConsoleScreenBufferInfo(io::stderr().as_raw_handle(), info.as_mut_ptr()) };
    if ok == 0 {
        return None;
    }
    let info = unsafe { info.assume_init() };
    let columns = i32::from(info.window.right) - i32::from(info.window.left) + 1;
    (columns > 0).then_some(columns as usize)
}

#[cfg(not(windows))]
fn terminal_columns() -> Option<usize> {
    std::env::var("COLUMNS").ok()?.parse().ok()
}

/// In an interactive console the same line is refreshed in place so a large
/// batch shows continuous movement without flooding thousands of lines.
struct ProgressDisplay {
    tty: bool,
    started: Instant,
    line_width: Cell<usize>,
    columns: usize,
}

impl ProgressDisplay {
    fn new() -> Self {
        Self {
            tty: io::stderr().is_terminal(),
            started: Instant::now(),
            line_width: Cell::new(0),
            columns: terminal_columns().unwrap_or(100).clamp(40, 200),
        }
    }

    fn report(&self, done: usize, total: usize, message: &str) {
        let mut stderr = io::stderr().lock();
        if !self.tty {
            let _ = writeln!(stderr, "{message}");
            let _ = stderr.flush();
            return;
        }
        if done > 0 && done < total {
            // `total` includes the final save step internally; the reading
            // progress shown to users only counts source workbooks.
            let work_total = total.saturating_sub(1).max(1);
            let elapsed = self.started.elapsed().as_secs_f64().max(0.001);
            let rate = done as f64 / elapsed;
            let remaining = work_total.saturating_sub(done) as f64 / rate.max(f64::MIN_POSITIVE);
            let percent = (done * 100 / work_total).min(100);
            let prefix = format!(
                "进度 {done}/{work_total}（{percent}%） | 已用 {} | {rate:.1} 份/秒 | 剩余约 {} | ",
                format_span(elapsed),
                format_span(remaining),
            );
            let available = self.columns.saturating_sub(display_width(&prefix));
            let detail = if done >= work_total && message.starts_with("已检查") {
                clip_tail_width("所有来源已读取", available.saturating_sub(1))
            } else {
                clip_tail_width(&progress_detail(message), available.saturating_sub(1))
            };
            let line = format!("{prefix}{detail}");
            let width = display_width(&line);
            let previous = self.line_width.replace(width);
            let _ = write!(stderr, "\r{line}");
            if previous > width {
                let _ = write!(stderr, "{}", " ".repeat(previous - width));
            }
            let _ = stderr.flush();
            return;
        }
        // Keep the final speed/progress line visible above the completion or
        // error summary instead of erasing it.
        if self.line_width.replace(0) > 0 {
            let _ = writeln!(stderr);
        }
        let _ = writeln!(stderr, "{message}");
        let _ = stderr.flush();
    }

    /// Finish the live progress line with a newline before an early error
    /// report, while keeping the speed line visible to the user.
    fn finish_line(&self) {
        if !self.tty {
            return;
        }
        if self.line_width.replace(0) > 0 {
            let mut stderr = io::stderr().lock();
            let _ = writeln!(stderr);
            let _ = stderr.flush();
        }
    }
}

fn print_source_reconciliation(result: &AggregationResult) {
    let locks = result
        .issues
        .iter()
        .filter(|issue| issue.code == "lock_file")
        .count();
    let skipped = result
        .selected_source_count
        .saturating_sub(result.source_count);
    let mut summary = format!(
        "来源文件 {} 份（已选择 {} 份，参与汇总 {} 份",
        result.source_count, result.selected_source_count, result.source_count
    );
    if skipped > 0 {
        summary.push_str(&format!(
            "，跳过 {} 份：其中~$临时锁文件 {} 份",
            skipped, locks
        ));
        let other = skipped.saturating_sub(locks);
        if other > 0 {
            summary.push_str(&format!("、其他 {} 份", other));
        }
    }
    summary.push_str("）。");
    println!("{summary}");
    if locks > 0 {
        for issue in &result.issues {
            if issue.code == "lock_file" {
                println!(
                    "  已跳过（Excel 临时锁文件，未参与计算）：{}",
                    issue.source_file
                );
            }
        }
        println!("  锁文件明细同时写入结果文件的“运行日志”页。");
    }
}

fn split_cell(cell: &str) -> Option<(String, u32)> {
    let split = cell.find(|character: char| character.is_ascii_digit())?;
    let (column, row) = cell.split_at(split);
    if column.is_empty()
        || !column
            .chars()
            .all(|character| character.is_ascii_alphabetic())
        || row.is_empty()
    {
        return None;
    }
    Some((column.to_ascii_uppercase(), row.parse().ok()?))
}

/// "A1", "A2", … "A103" -> "A1:A103". Multiple columns are listed separately.
fn compress_cells<'a>(cells: impl IntoIterator<Item = &'a str>) -> String {
    let mut by_column: BTreeMap<String, Vec<u32>> = BTreeMap::new();
    let mut unparsed = Vec::new();
    for cell in cells {
        match split_cell(cell) {
            Some((column, row)) => by_column.entry(column).or_default().push(row),
            None => unparsed.push(cell.to_string()),
        }
    }
    let mut columns = by_column.into_iter().collect::<Vec<_>>();
    columns.sort_by(|(left, _), (right, _)| left.len().cmp(&right.len()).then(left.cmp(right)));
    let mut parts = Vec::new();
    for (column, mut rows) in columns {
        rows.sort_unstable();
        rows.dedup();
        let mut index = 0;
        while index < rows.len() {
            let start = rows[index];
            let mut end = start;
            while index + 1 < rows.len() && rows[index + 1] == end + 1 {
                index += 1;
                end = rows[index];
            }
            if start == end {
                parts.push(format!("{column}{start}"));
            } else {
                parts.push(format!("{column}{start}:{column}{end}"));
            }
            index += 1;
        }
    }
    unparsed.sort();
    unparsed.dedup();
    parts.extend(unparsed);
    parts.join(", ")
}

fn compress_references<'a>(references: impl IntoIterator<Item = (&'a str, &'a str)>) -> String {
    let mut by_sheet: BTreeMap<&str, Vec<&str>> = BTreeMap::new();
    for (sheet, cell) in references {
        if !cell.is_empty() {
            by_sheet.entry(sheet).or_default().push(cell);
        }
    }
    by_sheet
        .into_iter()
        .map(|(sheet, cells)| {
            let compressed = compress_cells(cells);
            if sheet.is_empty() {
                compressed
            } else {
                format!("{sheet}!{compressed}")
            }
        })
        .collect::<Vec<_>>()
        .join("；")
}

fn display_file_name(file: &str) -> String {
    Path::new(file)
        .file_name()
        .unwrap_or_default()
        .to_string_lossy()
        .into_owned()
}

/// Console report grouped by diagnostic type first, then by the affected
/// workbook / worksheet / cells. Nothing is hidden from the full JSON list.
fn format_categorized_findings(items: &[&Issue]) -> String {
    let mut kinds: Vec<(&str, Vec<&Issue>)> = Vec::new();
    for &issue in items {
        if let Some((_, group)) = kinds.iter_mut().find(|(code, _)| *code == issue.code) {
            group.push(issue);
        } else {
            kinds.push((issue.code.as_str(), vec![issue]));
        }
    }
    let mut report = String::new();
    for (code, group) in kinds {
        let label = code_label(code);
        if code == "missing_sheet" {
            let mut missing: BTreeMap<String, BTreeSet<String>> = BTreeMap::new();
            for issue in &group {
                let file = if issue.source_file.is_empty() {
                    "（未知工作簿）".to_string()
                } else {
                    display_file_name(&issue.source_file)
                };
                missing
                    .entry(file)
                    .or_default()
                    .insert(issue.source_sheet.clone());
            }
            report.push_str(&format!("【{label}】涉及 {} 份工作簿\n", missing.len()));
            for (file, sheets) in missing {
                let names = sheets
                    .into_iter()
                    .filter(|sheet| !sheet.is_empty())
                    .map(|sheet| format!("“{sheet}”"))
                    .collect::<Vec<_>>()
                    .join("、");
                if names.is_empty() {
                    report.push_str(&format!("  {file}：缺少模板所需工作表\n"));
                } else {
                    report.push_str(&format!("  {file}：缺少工作表{names}\n"));
                }
            }
            continue;
        }
        let workbooks = group
            .iter()
            .filter(|issue| !issue.source_file.is_empty())
            .map(|issue| issue.source_file.as_str())
            .collect::<BTreeSet<_>>();
        if workbooks.is_empty() {
            report.push_str(&format!("【{label}】共 {} 处\n", group.len()));
        } else {
            report.push_str(&format!(
                "【{label}】共 {} 处，涉及 {} 份工作簿\n",
                group.len(),
                workbooks.len()
            ));
        }
        let mut source_groups: Vec<(&str, &str, &str, Vec<&Issue>)> = Vec::new();
        let mut template_groups: Vec<(&str, Vec<&Issue>)> = Vec::new();
        for issue in &group {
            if issue.source_file.is_empty() {
                let message = issue.message.as_str();
                if let Some((_, found)) = template_groups
                    .iter_mut()
                    .find(|(seen, _)| *seen == message)
                {
                    found.push(issue);
                } else {
                    template_groups.push((message, vec![issue]));
                }
                continue;
            }
            let key = (
                issue.source_file.as_str(),
                issue.source_sheet.as_str(),
                issue.message.as_str(),
            );
            if let Some((_, _, _, found)) = source_groups
                .iter_mut()
                .find(|(file, sheet, message, _)| (*file, *sheet, *message) == key)
            {
                found.push(issue);
            } else {
                source_groups.push((key.0, key.1, key.2, vec![issue]));
            }
        }
        for (file, sheet, message, found) in source_groups {
            let cells = compress_cells(found.iter().map(|issue| issue.source_cell.as_str()));
            let mut location = display_file_name(file);
            if !sheet.is_empty() {
                location.push_str(&format!(" 的 {sheet}"));
            }
            if !cells.is_empty() {
                location.push_str(&format!("：{cells}"));
            }
            report.push_str(&format!("  {location} —— {message}\n"));
        }
        for (message, found) in template_groups {
            let compressed = compress_references(
                found
                    .iter()
                    .map(|issue| (issue.template_sheet.as_str(), issue.template_cell.as_str())),
            );
            let location = if compressed.is_empty() {
                "模板".to_string()
            } else {
                format!("模板 {compressed}")
            };
            report.push_str(&format!("  {location} —— {message}\n"));
        }
    }
    report
}

/// Compact console report: failures grouped by error type, then located by
/// workbook, worksheet, compressed cells and reason.
fn format_error_report(issues: &[Issue]) -> String {
    let errors = issues
        .iter()
        .filter(|issue| issue.severity == Severity::Error)
        .collect::<Vec<_>>();
    format_categorized_findings(&errors)
}

/// Non-fatal warnings use the same type → workbook/sheet/cell locator as
/// errors. Detailed rules remain in the result workbook's 运行日志 sheet.
fn format_warning_summary(issues: &[Issue]) -> String {
    let warnings = issues
        .iter()
        .filter(|issue| issue.severity == Severity::Warning)
        .collect::<Vec<_>>();
    if warnings.is_empty() {
        return String::new();
    }
    let files = warnings
        .iter()
        .filter(|issue| !issue.source_file.is_empty())
        .map(|issue| issue.source_file.as_str())
        .collect::<BTreeSet<_>>();
    let file_part = if files.is_empty() {
        String::new()
    } else {
        format!("（涉及 {} 份来源文件）", files.len())
    };
    let mut report = format!(
        "⚠ 有 {} 条提醒{file_part}，不影响汇总生成，但请留意：\n",
        warnings.len()
    );
    report.push_str(&format_categorized_findings(&warnings));
    report.push_str("  以上为分组定位摘要；完整说明见结果文件“运行日志”页。\n");
    report
}

fn format_error_summary(checked: usize, issues: &[Issue]) -> Option<String> {
    let errors = issues
        .iter()
        .filter(|issue| issue.severity == Severity::Error)
        .collect::<Vec<_>>();
    if errors.is_empty() {
        return None;
    }
    let books = errors
        .iter()
        .filter(|issue| !issue.source_file.is_empty())
        .map(|issue| issue.source_file.as_str())
        .collect::<BTreeSet<_>>();
    if books.is_empty() {
        return None;
    }
    let kinds = errors
        .iter()
        .map(|issue| issue.code.as_str())
        .collect::<BTreeSet<_>>();
    Some(format!(
        "共检查 {checked} 份工作簿，发现 {} 项错误，涉及 {} 个错误类型、{} 份工作簿；未生成汇总结果。",
        errors.len(),
        kinds.len(),
        books.len()
    ))
}

fn execute(request: AggregationRequest, json: bool, cancel: &AtomicBool, threads: usize) -> bool {
    cancel.store(false, Ordering::Relaxed);
    let display = ProgressDisplay::new();
    let progress = |done: usize, total: usize, message: &str| {
        display.report(done, total, message);
    };
    let aggregator = Aggregator::default().with_threads(threads);
    let result = aggregator.aggregate(
        &request,
        &RunControl {
            cancel: Some(cancel),
            progress: Some(&progress),
        },
    );
    // An early error returns without the engine's final completion report, so
    // finish the live speed line with a newline before printing the summary.
    display.finish_line();
    if json {
        let payload = match &result {
            Ok(result) => serde_json::json!({"ok":true,"result":result}),
            Err(error) => serde_json::json!({"ok":false,"error":error}),
        };
        println!(
            "{}",
            serde_json::to_string(&payload).expect("serializable aggregation result")
        );
    } else {
        match &result {
            Ok(result) => {
                println!("已生成：{}", result.output_path.display());
                print_source_reconciliation(result);
                print!("{}", format_warning_summary(&result.issues));
                println!("汇总指令 {} 个。", result.rule_count);
            }
            Err(error) => {
                let checked = request
                    .source_paths
                    .iter()
                    .filter(|path| {
                        !path
                            .file_name()
                            .is_some_and(|name| name.to_string_lossy().starts_with("~$"))
                    })
                    .count();
                match format_error_summary(checked, &error.issues) {
                    Some(summary) => eprintln!("{summary}"),
                    None => eprintln!("{}", error.message),
                }
                eprint!("{}", format_error_report(&error.issues));
            }
        }
    }
    result.is_ok()
}
const OUTPUT_DIRECTORY_NAME: &str = "输出";
const RECENT_STATE_FILE: &str = ".最近输出.txt";

fn executable_directory() -> PathBuf {
    std::env::current_exe()
        .ok()
        .and_then(|path| path.parent().map(|parent| parent.to_path_buf()))
        .unwrap_or_default()
}

fn default_output_directory() -> PathBuf {
    executable_directory().join(OUTPUT_DIRECTORY_NAME)
}

fn ensure_output_directory(output_directory: &Path) -> bool {
    match std::fs::create_dir_all(output_directory) {
        Ok(()) => true,
        Err(error) => {
            eprintln!(
                "无法创建输出文件夹：{}（{error}）",
                output_directory.display()
            );
            false
        }
    }
}

/// Persist the newest generated workbook as a filename relative to 输出 so
/// moving the whole program folder keeps the recent-file menu working.
fn remember_recent_output(output_directory: &Path, output_path: &Path) -> io::Result<()> {
    std::fs::create_dir_all(output_directory)?;
    let name = output_path
        .file_name()
        .ok_or_else(|| io::Error::new(io::ErrorKind::InvalidInput, "输出文件没有可记录的文件名"))?;
    std::fs::write(
        output_directory.join(RECENT_STATE_FILE),
        name.to_string_lossy().as_bytes(),
    )
}

fn latest_output_file(output_directory: &Path) -> Option<PathBuf> {
    if let Ok(saved) = std::fs::read_to_string(output_directory.join(RECENT_STATE_FILE)) {
        let name = saved.trim();
        if !name.is_empty() {
            let candidate = output_directory.join(name);
            if candidate.is_file() {
                return Some(candidate);
            }
        }
    }
    // Fallback when the state file is missing or its target was deleted:
    // pick the most recently modified .xlsx file in the output directory.
    let mut candidates = std::fs::read_dir(output_directory)
        .ok()?
        .filter_map(std::result::Result::ok)
        .filter_map(|entry| {
            let path = entry.path();
            let name = entry.file_name();
            let name = name.to_string_lossy();
            if !path.is_file()
                || path
                    .extension()
                    .is_none_or(|extension| !extension.eq_ignore_ascii_case("xlsx"))
                || name.starts_with("~$")
            {
                return None;
            }
            let modified = entry
                .metadata()
                .and_then(|metadata| metadata.modified())
                .unwrap_or(SystemTime::UNIX_EPOCH);
            Some((modified, path))
        })
        .collect::<Vec<_>>();
    candidates.sort_by_key(|entry| std::cmp::Reverse(entry.0));
    candidates.into_iter().next().map(|(_, path)| path)
}

#[cfg(windows)]
fn open_in_shell(path: &Path) -> bool {
    if !path.exists() {
        eprintln!("要打开的文件或文件夹不存在：{}", path.display());
        return false;
    }
    // The executable must not inherit the restrictive ACEs that some
    // workspaces add to files built inside them: launching Explorer from such
    // a binary fails with STATUS_DLL_INIT_FAILED (0xC0000142). The distributed
    // exe is therefore given normal inherited permissions at packaging time;
    // opening a file or folder needs no administrator rights.
    launch_explorer(path)
}

#[cfg(windows)]
fn launch_explorer(path: &Path) -> bool {
    match std::process::Command::new("explorer.exe")
        .arg(path)
        .status()
    {
        Ok(status) => explorer_status_is_success(status.code()),
        Err(error) => {
            eprintln!("无法启动系统打开器：{error}");
            false
        }
    }
}

fn explorer_status_is_success(code: Option<i32>) -> bool {
    matches!(code, Some(0 | 1))
}

#[cfg(not(windows))]
fn open_in_shell(path: &Path) -> bool {
    let opener = if cfg!(target_os = "macos") {
        "open"
    } else {
        "xdg-open"
    };
    std::process::Command::new(opener)
        .arg(path)
        .status()
        .is_ok_and(|status| status.success())
}

fn open_output_folder(output_directory: &Path) -> bool {
    if !ensure_output_directory(output_directory) {
        return false;
    }
    if open_in_shell(output_directory) {
        println!("已打开输出文件夹：{}", output_directory.display());
        true
    } else {
        eprintln!("无法打开输出文件夹：{}", output_directory.display());
        false
    }
}

fn open_recent_output(output_directory: &Path) -> bool {
    if !ensure_output_directory(output_directory) {
        return false;
    }
    match latest_output_file(output_directory) {
        Some(path) => {
            if open_in_shell(&path) {
                println!("已打开最近输出文件：{}", path.display());
                true
            } else {
                eprintln!("无法打开最近输出文件：{}", path.display());
                false
            }
        }
        None => {
            println!(
                "还没有最近输出文件，请先选择 1 按模板公式汇总。输出文件夹：{}",
                output_directory.display()
            );
            false
        }
    }
}

fn choose(config: Option<PathBuf>, output_directory: &Path) -> Option<AggregationRequest> {
    let directory = executable_directory();
    let template = rfd::FileDialog::new()
        .set_title("选择汇总模板")
        .set_directory(&directory)
        .add_filter("Excel工作簿", &["xlsx"])
        .pick_file()?;
    println!("模板：{}", template.display());
    let sources = rfd::FileDialog::new()
        .set_title("选择来源工作簿（可多选）")
        .set_directory(template.parent().unwrap_or(&directory))
        .add_filter("Excel工作簿", &["xlsx"])
        .pick_files()?;
    println!("已选择{}份来源文件。", sources.len());
    Some(AggregationRequest {
        output_path: default_output_path(&template, output_directory),
        template_path: template,
        source_paths: sources,
        config_path: config,
    })
}
fn main() -> std::process::ExitCode {
    let args = Arguments::parse();
    let cancel = Arc::new(AtomicBool::new(false));
    let signal = Arc::clone(&cancel);
    if let Err(error) = ctrlc::set_handler(move || {
        signal.store(true, Ordering::Relaxed);
    }) {
        eprintln!("无法设置取消处理：{error}");
    }
    if args.check_dialogs {
        let _ = rfd::FileDialog::new()
            .set_title("文件对话框检查")
            .add_filter("Excel工作簿", &["xlsx"]);
        println!("本机文件对话框入口构建成功。");
        return std::process::ExitCode::SUCCESS;
    }
    if args.template.is_some() || !args.sources.is_empty() || args.output.is_some() {
        let (Some(template), Some(output)) = (args.template, args.output) else {
            eprintln!("批处理需要同时提供--template、--sources和--output。");
            return std::process::ExitCode::from(2);
        };
        return std::process::ExitCode::from(
            if execute(
                AggregationRequest {
                    template_path: template,
                    source_paths: args.sources,
                    output_path: output,
                    config_path: args.config,
                },
                args.json,
                &cancel,
                args.threads,
            ) {
                0
            } else {
                1
            },
        );
    }
    let output_directory = default_output_directory();
    if !ensure_output_directory(&output_directory) {
        return std::process::ExitCode::from(1);
    }
    loop {
        println!(
            "\nRust-Summary v{}\n1. 按模板公式汇总\n2. 打开最近输出文件\n3. 打开输出文件夹\n0. 退出\n输出文件夹：{}",
            env!("CARGO_PKG_VERSION"),
            output_directory.display()
        );
        let _ = io::stdout().flush();
        let mut selection = String::new();
        if io::stdin().read_line(&mut selection).unwrap_or(0) == 0 {
            break;
        }
        match selection.trim() {
            "1" => {
                if let Some(request) = choose(args.config.clone(), &output_directory) {
                    let output_path = request.output_path.clone();
                    if execute(request, false, &cancel, args.threads)
                        && let Err(error) = remember_recent_output(&output_directory, &output_path)
                    {
                        eprintln!("提醒：无法记录最近输出文件：{error}");
                    }
                } else {
                    println!("已取消选择。");
                }
            }
            "2" => {
                open_recent_output(&output_directory);
            }
            "3" => {
                open_output_folder(&output_directory);
            }
            "0" => break,
            _ => println!("请输入0、1、2或3。"),
        }
    }
    std::process::ExitCode::SUCCESS
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn display_width_counts_cjk_and_fullwidth_punctuation_as_two_columns() {
        assert_eq!(display_width("汇总完成。"), 10);
        assert_eq!(display_width("进度 1/10（50%）"), 4 + 1 + 4 + 7);
        assert_eq!(display_width("abc 123"), 7);
    }

    #[test]
    fn live_detail_uses_only_the_filename_from_per_file_message() {
        assert_eq!(
            progress_detail("已检查 某机构_2025年1月.xlsx（1/2000）。"),
            "某机构_2025年1月.xlsx"
        );
        assert_eq!(
            progress_detail("计算完成，正在生成独立结果文件……"),
            "计算完成，正在生成独立结果文件……"
        );
    }

    #[test]
    fn clipped_detail_never_exceeds_available_columns() {
        let text = "一个非常非常非常长的机构文件名_2025年1月.xlsx";
        for limit in [2, 5, 10, 18, 30] {
            let clipped = clip_tail_width(text, limit);
            assert!(display_width(&clipped) <= limit, "{limit}: {clipped}");
        }
        let clipped = clip_tail_width(text, 20);
        assert!(clipped.starts_with('…'));
        assert!(text.ends_with(clipped.trim_start_matches('…')));
        assert_eq!(clip_tail_width("短名.xlsx", 20), "短名.xlsx");
    }

    #[test]
    fn cell_ranges_are_compressed_per_column() {
        assert_eq!(
            compress_cells(["A3", "A1", "A2", "B2", "B4"]),
            "A1:A3, B2, B4"
        );
        assert_eq!(compress_cells(["A1", "A2"]), "A1:A2");
    }

    fn error_issue(
        code: &str,
        message: &str,
        file: &str,
        sheet: &str,
        cell: &str,
        template_sheet: &str,
        template_cell: &str,
    ) -> Issue {
        Issue {
            severity: Severity::Error,
            code: code.into(),
            message: message.into(),
            source_file: file.into(),
            source_sheet: sheet.into(),
            source_cell: cell.into(),
            template_sheet: template_sheet.into(),
            template_cell: template_cell.into(),
        }
    }

    #[test]
    fn repeated_errors_of_one_workbook_sheet_and_kind_are_shown_once() {
        let issues = (1..=103)
            .map(|row| {
                error_issue(
                    "missing_sheet",
                    "找不到工作表，不能按空白0处理。",
                    r"C:\数据\错误案例_01_缺少工作表.xlsx",
                    "业务明细",
                    &format!("A{row}"),
                    "业务明细",
                    &format!("L{row}"),
                )
            })
            .collect::<Vec<_>>();
        let report = format_error_report(&issues);
        assert_eq!(
            report,
            "【缺少工作表】涉及 1 份工作簿\n  错误案例_01_缺少工作表.xlsx：缺少工作表“业务明细”\n"
        );
        assert!(!report.contains("missing_sheet"));
        assert!(!report.contains("×103"));
    }

    #[test]
    fn different_error_kinds_and_workbooks_stay_separate_but_compact() {
        let first = error_issue(
            "missing_sheet",
            "找不到工作表，不能按空白0处理。",
            r"C:\数据\甲.xlsx",
            "业务明细",
            "A1",
            "业务明细",
            "L1",
        );
        let second = error_issue(
            "missing_sheet",
            "找不到工作表，不能按空白0处理。",
            r"C:\数据\甲.xlsx",
            "业务明细",
            "A2",
            "业务明细",
            "L2",
        );
        let third = error_issue(
            "invalid_number",
            "布尔值不是金额或利率，请填写数字。",
            r"C:\数据\乙.xlsx",
            "业务明细",
            "A1",
            "业务明细",
            "L1",
        );
        let fifth = error_issue(
            "invalid_number",
            "不支持的数值类型，请检查是否引用到了日期、表头或非有限数值。",
            r"C:\数据\甲.xlsx",
            "业务明细",
            "A2",
            "业务明细",
            "L2",
        );
        let fourth = Issue {
            severity: Severity::Error,
            code: "invalid_rule".into(),
            message: "规则格式错误".into(),
            template_sheet: "业务明细".into(),
            template_cell: "Z9".into(),
            ..Issue::default()
        };
        let warning = Issue::new(Severity::Warning, "text_as_zero", "不应出现在失败报告");
        let report = format_error_report(&[first, second, third, fourth, fifth, warning]);
        assert_eq!(report.matches("【缺少工作表】").count(), 1);
        assert_eq!(report.matches("【数值无效】").count(), 1);
        assert_eq!(report.matches("【模板指令无效】").count(), 1);
        assert!(
            report.contains("【缺少工作表】涉及 1 份工作簿\n  甲.xlsx：缺少工作表“业务明细”\n")
        );
        assert!(report.contains("【数值无效】共 2 处，涉及 2 份工作簿\n"));
        assert!(
            report.contains("  乙.xlsx 的 业务明细：A1 —— 布尔值不是金额或利率，请填写数字。\n")
        );
        assert!(report.contains("  甲.xlsx 的 业务明细：A2 —— 不支持的数值类型，请检查是否引用到了日期、表头或非有限数值。\n"));
        assert!(report.contains("【模板指令无效】共 1 处\n  模板 业务明细!Z9 —— 规则格式错误\n"));
        assert!(!report.contains("text_as_zero"));
        assert!(!report.contains("missing_sheet"));
        assert!(!report.contains("invalid_number"));
        assert!(!report.contains("invalid_rule"));
    }

    #[test]
    fn success_summary_alerts_warnings_without_dumping_details() {
        let mut text = Issue::new(Severity::Warning, "text_as_zero", "原值：非数字文本");
        text.source_file = r"C:\数据\警告案例_07.xlsx".into();
        text.source_sheet = "业务明细".into();
        text.source_cell = "A1".into();
        let mut blank = Issue::new(Severity::Warning, "blank_rate_with_weight", "利率空白按0%");
        blank.source_file = r"C:\数据\警告案例_07.xlsx".into();
        blank.source_sheet = "业务明细".into();
        blank.source_cell = "A1".into();
        let mut another_blank =
            Issue::new(Severity::Warning, "blank_rate_with_weight", "利率空白按0%");
        another_blank.source_file = r"C:\数据\乙.xlsx".into();
        another_blank.source_sheet = "业务明细".into();
        another_blank.source_cell = "B2".into();
        let mut duplicate = Issue::new(
            Severity::Warning,
            "duplicate_source",
            "与已选文件为同一物理文件，仍参与计算",
        );
        duplicate.source_file = r"C:\数据\警告案例_09.xlsx".into();
        let info = Issue::new(Severity::Info, "template_formula_ignored", "普通公式");
        let report = format_warning_summary(&[text, blank, another_blank, duplicate, info]);
        assert!(report.contains("4 条提醒"));
        assert!(report.contains("涉及 3 份来源文件"));
        assert!(report.contains("【非数值文字按0处理】共 1 处，涉及 1 份工作簿\n"));
        assert!(report.contains("  警告案例_07.xlsx 的 业务明细：A1 —— 原值：非数字文本\n"));
        assert!(report.contains("【利率空白按0%】共 2 处，涉及 2 份工作簿\n"));
        assert!(report.contains("  警告案例_07.xlsx 的 业务明细：A1 —— 利率空白按0%\n"));
        assert!(report.contains("  乙.xlsx 的 业务明细：B2 —— 利率空白按0%\n"));
        assert!(report.contains("【重复来源】共 1 处，涉及 1 份工作簿\n"));
        assert!(report.contains("  警告案例_09.xlsx —— 与已选文件为同一物理文件，仍参与计算\n"));
        assert!(report.contains("运行日志”页"));
        // Raw codes never appear.
        assert!(!report.contains("duplicate_source"));
        assert!(!report.contains("blank_rate_with_weight"));
        assert!(!report.contains("text_as_zero"));
    }

    #[test]
    fn error_summary_counts_checked_workbooks_error_types_and_failed_workbooks() {
        let issues = vec![
            error_issue(
                "missing_sheet",
                "找不到工作表，不能按空白0处理。",
                r"C:\数据\甲.xlsx",
                "业务明细",
                "A1",
                "业务明细",
                "L1",
            ),
            error_issue(
                "missing_sheet",
                "找不到工作表，不能按空白0处理。",
                r"C:\数据\甲.xlsx",
                "业务明细",
                "A2",
                "业务明细",
                "L2",
            ),
            error_issue(
                "invalid_number",
                "布尔值不是金额或利率，请填写数字。",
                r"C:\数据\乙.xlsx",
                "业务明细",
                "A1",
                "业务明细",
                "L1",
            ),
            error_issue(
                "invalid_number",
                "不支持的数值类型，请检查是否引用到了日期、表头或非有限数值。",
                r"C:\数据\甲.xlsx",
                "业务明细",
                "A3",
                "业务明细",
                "L3",
            ),
            Issue::new(Severity::Warning, "text_as_zero", "warning is not an error"),
        ];
        assert_eq!(
            format_error_summary(2009, &issues).as_deref(),
            Some(
                "共检查 2009 份工作簿，发现 4 项错误，涉及 2 个错误类型、2 份工作簿；未生成汇总结果。"
            )
        );
        let warning_only = [Issue::new(Severity::Warning, "text_as_zero", "warning")];
        assert_eq!(format_error_summary(2009, &warning_only), None);
        let template_only = [Issue {
            severity: Severity::Error,
            code: "invalid_rule".into(),
            message: "模板规则错误".into(),
            ..Issue::default()
        }];
        assert_eq!(format_error_summary(2009, &template_only), None);
    }

    #[test]
    fn output_directory_is_created_and_recent_result_is_remembered_by_filename() {
        let root = tempfile::tempdir().unwrap();
        let output_directory = root.path().join(OUTPUT_DIRECTORY_NAME);
        assert!(ensure_output_directory(&output_directory));
        assert!(output_directory.is_dir());
        assert_eq!(latest_output_file(&output_directory), None);

        let result = output_directory.join("模板_汇总_20261225_090000_000001.xlsx");
        std::fs::write(&result, b"generated result").unwrap();
        remember_recent_output(&output_directory, &result).unwrap();
        assert_eq!(
            std::fs::read_to_string(output_directory.join(RECENT_STATE_FILE)).unwrap(),
            "模板_汇总_20261225_090000_000001.xlsx"
        );
        assert_eq!(latest_output_file(&output_directory), Some(result));
    }

    #[test]
    fn missing_recent_target_falls_back_to_latest_existing_xlsx_and_ignores_lock_files() {
        let root = tempfile::tempdir().unwrap();
        let output_directory = root.path().join(OUTPUT_DIRECTORY_NAME);
        ensure_output_directory(&output_directory);
        let report = output_directory.join("已有的_汇总_结果.xlsx");
        std::fs::write(&report, b"existing report").unwrap();
        std::fs::write(output_directory.join("~$锁文件.xlsx"), b"lock").unwrap();
        std::fs::write(
            output_directory.join(RECENT_STATE_FILE),
            "已经被删除的结果.xlsx",
        )
        .unwrap();
        assert_eq!(latest_output_file(&output_directory), Some(report));
    }

    #[test]
    fn explorer_exit_codes_zero_and_one_are_both_success() {
        assert!(explorer_status_is_success(Some(0)));
        assert!(explorer_status_is_success(Some(1)));
        assert!(!explorer_status_is_success(Some(2)));
        assert!(!explorer_status_is_success(Some(-1)));
        assert!(!explorer_status_is_success(None));
    }
}
