use clap::Parser;
use excel_summary::{
    AggregationRequest, AggregationResult, Aggregator, RunControl, default_output_path,
};
use std::{
    cell::Cell,
    io::{self, IsTerminal, Write},
    path::PathBuf,
    sync::{
        Arc,
        atomic::{AtomicBool, Ordering},
    },
    time::Instant,
};

#[derive(Parser)]
#[command(
    name = "Excel 模板汇总工具 Rust",
    version,
    about = "按模板中的汇总指令，合并多份Excel工作簿"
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

fn short_message(message: &str) -> String {
    const LIMIT: usize = 44;
    let cleaned = message.replace(['\r', '\n'], " ");
    let count = cleaned.chars().count();
    if count <= LIMIT {
        cleaned
    } else {
        format!(
            "…{}",
            cleaned.chars().skip(count - LIMIT + 1).collect::<String>()
        )
    }
}

/// In an interactive console the same line is refreshed in place so a large
/// batch shows continuous movement without flooding thousands of lines.
struct ProgressDisplay {
    tty: bool,
    started: Instant,
    line_width: Cell<usize>,
}

impl ProgressDisplay {
    fn new() -> Self {
        Self {
            tty: io::stderr().is_terminal(),
            started: Instant::now(),
            line_width: Cell::new(0),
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
            let elapsed = self.started.elapsed().as_secs_f64().max(0.001);
            let rate = done as f64 / elapsed;
            let remaining = (total - done) as f64 / rate.max(f64::MIN_POSITIVE);
            let percent = done * 100 / total;
            let line = format!(
                "读取进度 {done}/{total}（{percent}%） | 已用 {} | {rate:.1} 份/秒 | 剩余约 {} | {}",
                format_span(elapsed),
                format_span(remaining),
                short_message(message)
            );
            let width = line.chars().count();
            let previous = self.line_width.replace(width);
            let _ = write!(stderr, "\r{line}");
            if previous > width {
                let _ = write!(stderr, "{}", " ".repeat(previous - width));
            }
            let _ = stderr.flush();
            return;
        }
        let previous = self.line_width.replace(0);
        if previous > 0 {
            let _ = write!(stderr, "\r{}\r", " ".repeat(previous));
        }
        let _ = writeln!(stderr, "{message}");
        let _ = stderr.flush();
    }
}

fn print_source_reconciliation(result: &AggregationResult) {
    let duplicates = result
        .issues
        .iter()
        .filter(|issue| issue.code == "duplicate_source")
        .count();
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
    if duplicates > 0 {
        println!(
            "  ⚠ 检测到 {duplicates} 份重复来源：默认未自动去重，重复项已全部计入本次汇总。请核对后自行移除并重新运行。"
        );
        for issue in &result.issues {
            if issue.code == "duplicate_source" {
                println!("    重复来源：{}", issue.source_file);
                println!("      {}", issue.message);
            }
        }
        println!("    重复明细同时写入结果文件的“运行日志”页。");
    }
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
                println!("汇总指令 {} 个。", result.rule_count);
            }
            Err(error) => {
                eprintln!("{}", error.message);
                for issue in error
                    .issues
                    .iter()
                    .filter(|issue| issue.severity == excel_summary::model::Severity::Error)
                {
                    eprintln!(
                        "[{}] 模板 {}!{} 源 {} {}!{}：{}",
                        issue.code,
                        issue.template_sheet,
                        issue.template_cell,
                        issue.source_file,
                        issue.source_sheet,
                        issue.source_cell,
                        issue.message
                    );
                }
            }
        }
    }
    result.is_ok()
}
fn choose(config: Option<PathBuf>) -> Option<AggregationRequest> {
    let directory = std::env::current_exe()
        .ok()
        .and_then(|path| path.parent().map(|parent| parent.to_path_buf()))
        .unwrap_or_default();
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
    let output_directory = rfd::FileDialog::new()
        .set_title("选择结果保存目录")
        .set_directory(&directory)
        .pick_folder()?;
    Some(AggregationRequest {
        output_path: default_output_path(&template, &output_directory),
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
    loop {
        println!(
            "\nExcel 模板汇总工具 Rust v{}\n1. 按模板公式汇总\n2. 退出",
            env!("CARGO_PKG_VERSION")
        );
        let _ = io::stdout().flush();
        let mut selection = String::new();
        if io::stdin().read_line(&mut selection).unwrap_or(0) == 0 {
            break;
        }
        match selection.trim() {
            "1" => {
                if let Some(request) = choose(args.config.clone()) {
                    execute(request, false, &cancel, args.threads);
                } else {
                    println!("已取消选择。");
                }
            }
            "2" => break,
            _ => println!("请输入1或2。"),
        }
    }
    std::process::ExitCode::SUCCESS
}
