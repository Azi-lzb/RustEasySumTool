#![cfg(feature = "cli")]

use std::{
    io::Write,
    path::Path,
    process::{Command, Stdio},
};

fn workbook(path: &Path, instructions: bool, zero_total_weight: bool) {
    let mut book = umya_spreadsheet::new_file();
    let sheet = book.sheet_mut(0).unwrap();
    sheet.set_name("业务明细");
    if instructions {
        sheet.cell_mut("D7").set_value_string("WAVG(A7,B7)");
        sheet.cell_mut("F7").set_value_string("WAVG(A7,C7)");
    } else {
        sheet
            .cell_mut("B7")
            .set_value_number(if zero_total_weight { -1 } else { 1 });
        sheet.cell_mut("C7").set_value_number(2);
    }
    umya_spreadsheet::writer::xlsx::write(&book, path).unwrap();
}

#[test]
fn successful_cli_summarizes_warnings_and_points_to_run_log() {
    let directory = tempfile::tempdir().unwrap();
    let template = directory.path().join("template.xlsx");
    let source = directory.path().join("source.xlsx");
    let output = directory.path().join("result.xlsx");
    workbook(&template, true, false);
    workbook(&source, false, false);
    let completed = Command::new(env!("CARGO_BIN_EXE_Rust-Summary"))
        .arg("--template")
        .arg(&template)
        .arg("--sources")
        .arg(&source)
        .arg("--output")
        .arg(&output)
        .output()
        .unwrap();
    assert!(
        completed.status.success(),
        "{}",
        String::from_utf8_lossy(&completed.stderr)
    );
    let terminal = format!(
        "{}{}",
        String::from_utf8_lossy(&completed.stdout),
        String::from_utf8_lossy(&completed.stderr)
    );
    // The success message is printed once by the CLI, not once by the engine too.
    assert_eq!(
        String::from_utf8_lossy(&completed.stdout)
            .matches(&output.display().to_string())
            .count(),
        1
    );
    assert!(!String::from_utf8_lossy(&completed.stderr).contains("汇总完成："));
    assert!(!terminal.contains("业务明细!D7"));
    assert!(!terminal.contains("业务明细!F7"));
    assert!(terminal.contains("2 条提醒"));
    assert!(terminal.contains("涉及 1 份来源文件"));
    assert!(terminal.contains("【利率空白按0%】共 2 处，涉及 1 份工作簿"));
    assert!(terminal.contains("source.xlsx 的 业务明细：A7 —— 利率空白按0%，权重仍进入分母。"));
    assert_eq!(terminal.matches("权重仍进入分母").count(), 1);
    assert!(!terminal.contains("blank_rate_with_weight"));
    assert!(terminal.contains("运行日志”页"));
    let result = umya_spreadsheet::reader::xlsx::read(&output).unwrap();
    let log = result.sheet_by_name("运行日志").unwrap();
    let warnings = (1..=log.highest_row())
        .filter(|row| log.value((3, *row)) == "提醒")
        .collect::<Vec<_>>();
    assert_eq!(warnings.len(), 2);
    for (row, coordinate) in warnings.iter().zip(["D7", "F7"]) {
        assert!(log.value((4, *row)).contains(coordinate));
        assert!(log.value((6, *row)).contains("利率空白"));
        assert!(log.value((6, *row)).contains("权重仍进入分母"));
    }
}

#[test]
fn failed_cli_prints_errors_without_warning_dump() {
    let directory = tempfile::tempdir().unwrap();
    let template = directory.path().join("template.xlsx");
    let first = directory.path().join("first.xlsx");
    let second = directory.path().join("second.xlsx");
    let output = directory.path().join("result.xlsx");
    workbook(&template, true, false);
    workbook(&first, false, false);
    workbook(&second, false, true);
    let mut bad = umya_spreadsheet::reader::xlsx::read(&second).unwrap();
    bad.sheet_mut(0).unwrap().set_name("缺少需要的工作表");
    umya_spreadsheet::writer::xlsx::write(&bad, &second).unwrap();
    let completed = Command::new(env!("CARGO_BIN_EXE_Rust-Summary"))
        .arg("--template")
        .arg(&template)
        .arg("--sources")
        .arg(&first)
        .arg(&second)
        .arg("--output")
        .arg(&output)
        .output()
        .unwrap();
    assert!(!completed.status.success());
    let terminal = format!(
        "{}{}",
        String::from_utf8_lossy(&completed.stdout),
        String::from_utf8_lossy(&completed.stderr)
    );
    assert!(terminal.contains("缺少工作表"));
    assert!(!terminal.contains("missing_sheet"));
    assert!(terminal.contains("【缺少工作表】涉及 1 份工作簿"));
    assert!(terminal.contains("second.xlsx：缺少工作表“业务明细”"));
    assert!(terminal.contains("共检查 2 份工作簿，发现"));
    assert!(terminal.contains("个错误类型、1 份工作簿；未生成汇总结果。"));
    assert!(!terminal.contains("业务明细!A7"));
    assert!(!terminal.contains("利率空白"));
    assert!(!terminal.contains("负权重"));
    assert!(!terminal.contains("blank_rate_with_weight"));
    assert!(!output.exists());
}

#[test]
fn interactive_menu_lists_new_open_options_and_zero_exits() {
    let mut child = Command::new(env!("CARGO_BIN_EXE_Rust-Summary"))
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .unwrap();
    child.stdin.take().unwrap().write_all(b"0\n").unwrap();
    let completed = child.wait_with_output().unwrap();
    assert!(completed.status.success());
    let stdout = String::from_utf8_lossy(&completed.stdout);
    for expected in [
        "Rust-Summary",
        "1. 按模板公式汇总",
        "2. 打开最近输出文件",
        "3. 打开输出文件夹",
        "0. 退出",
        "输出文件夹：",
    ] {
        assert!(
            stdout.contains(expected),
            "missing menu text: {expected}\n{stdout}"
        );
    }
    assert!(!stdout.contains("2. 退出"));
    let exe_directory = Path::new(env!("CARGO_BIN_EXE_Rust-Summary"))
        .parent()
        .unwrap();
    assert!(exe_directory.join("输出").is_dir());
}
