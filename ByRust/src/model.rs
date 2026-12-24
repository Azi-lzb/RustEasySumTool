use serde::{Deserialize, Serialize};
use std::collections::BTreeMap;
use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, Ordering};

#[derive(Clone, Copy, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "lowercase")]
pub enum Severity {
    #[default]
    Info,
    Warning,
    Error,
}

#[derive(Clone, Debug, Default, Deserialize, PartialEq, Serialize)]
pub struct Issue {
    pub severity: Severity,
    pub code: String,
    pub message: String,
    pub source_file: String,
    pub source_sheet: String,
    pub source_cell: String,
    pub template_sheet: String,
    pub template_cell: String,
}

impl Issue {
    pub fn new(severity: Severity, code: &str, message: impl Into<String>) -> Self {
        Self {
            severity,
            code: code.into(),
            message: message.into(),
            ..Self::default()
        }
    }

    pub fn at_template(mut self, sheet: &str, cell: &str) -> Self {
        self.template_sheet = sheet.into();
        self.template_cell = cell.into();
        self
    }
}

/// Human-facing Chinese label for a built-in diagnostic code. Machine-readable
/// JSON keeps the stable `code` value; console summaries and run-log labels use
/// this mapping instead of raw identifiers such as `text_as_zero`. Unknown or
/// custom codes pass through unchanged.
pub fn code_label(code: &str) -> &str {
    match code {
        "invalid_rule" => "模板指令无效",
        "template_excel_error" => "模板含Excel错误值",
        "missing_sheet" => "缺少工作表",
        "excel_error" => "Excel错误值",
        "formula_cache_missing" => "公式缺少缓存",
        "read_failed" => "读取工作表失败",
        "invalid_number" => "数值无效",
        "source_changed" => "源文件发生变化",
        "open_failed" => "文件无法打开",
        "numeric_range" => "数值超出范围",
        "invalid_result_source" => "结果来源索引无效",
        "text_as_zero" => "非数值文字按0处理",
        "blank_rate_with_weight" => "利率空白按0%",
        "negative_weight" => "负权重",
        "zero_weight" => "权重合计为0",
        "no_weight_data" => "无可用权重数据",
        "zero_denominator" => "分母为0",
        "empty_ratio" => "比率结果留空",
        "no_sources" => "缺少来源文件",
        "no_valid_values" => "无有效极值",
        "source_comment_full" => "批注空间不足",
        "duplicate_source" => "重复来源",
        "lock_file" => "临时锁文件",
        "template_formula_ignored" => "模板普通公式已保留",
        "result_source" => "结果来源",
        "result_source_note" => "结果来源说明",
        _ => code,
    }
}

#[derive(Clone, Debug, Deserialize, Serialize)]
pub struct AggregationError {
    pub message: String,
    pub issues: Vec<Issue>,
    pub cancelled: bool,
}

impl AggregationError {
    pub fn new(message: impl Into<String>) -> Self {
        Self {
            message: message.into(),
            issues: Vec::new(),
            cancelled: false,
        }
    }

    pub fn with_issues(message: impl Into<String>, issues: Vec<Issue>) -> Self {
        Self {
            message: message.into(),
            issues,
            cancelled: false,
        }
    }
}

impl std::fmt::Display for AggregationError {
    fn fmt(&self, formatter: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        formatter.write_str(&self.message)
    }
}

impl std::error::Error for AggregationError {}

pub type Result<T> = std::result::Result<T, AggregationError>;

#[derive(Clone, Debug, Deserialize, Serialize)]
pub struct AggregationRequest {
    pub template_path: PathBuf,
    pub source_paths: Vec<PathBuf>,
    pub output_path: PathBuf,
    pub config_path: Option<PathBuf>,
}

#[derive(Clone, Debug, Deserialize, Serialize)]
pub struct AggregationResult {
    pub output_path: PathBuf,
    /// Number of source paths supplied by the caller, before lock-file or
    /// duplicate filtering. `source_count` is the number actually aggregated.
    pub selected_source_count: usize,
    pub source_count: usize,
    pub source_sheet_count: usize,
    pub template_sheet_count: usize,
    pub rule_count: usize,
    pub sum_rule_count: usize,
    pub avg_rule_count: usize,
    pub wavg_rule_count: usize,
    pub function_counts: BTreeMap<String, usize>,
    pub function_bindings: BTreeMap<String, String>,
    pub config_path: Option<PathBuf>,
    pub issues: Vec<Issue>,
    pub duration_seconds: f64,
}

impl AggregationResult {
    pub fn warning_count(&self) -> usize {
        self.issues
            .iter()
            .filter(|issue| issue.severity == Severity::Warning)
            .count()
    }
}

pub type ProgressCallback<'a> = &'a dyn Fn(usize, usize, &str);

pub(crate) fn ensure_not_cancelled(cancel: Option<&AtomicBool>) -> Result<()> {
    if cancel.is_some_and(|flag| flag.load(Ordering::Relaxed)) {
        return Err(AggregationError {
            message: "已取消汇总，没有发布结果文件。".into(),
            issues: Vec::new(),
            cancelled: true,
        });
    }
    Ok(())
}

#[derive(Default)]
pub struct RunControl<'a> {
    pub cancel: Option<&'a AtomicBool>,
    pub progress: Option<ProgressCallback<'a>>,
}

impl RunControl<'_> {
    pub(crate) fn check(&self) -> Result<()> {
        ensure_not_cancelled(self.cancel)
    }

    pub(crate) fn report(&self, done: usize, total: usize, message: &str) {
        if let Some(progress) = self.progress {
            progress(done, total, message);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn built_in_diagnostic_codes_have_chinese_labels() {
        let codes = [
            "invalid_rule",
            "template_excel_error",
            "missing_sheet",
            "excel_error",
            "formula_cache_missing",
            "read_failed",
            "invalid_number",
            "source_changed",
            "open_failed",
            "numeric_range",
            "invalid_result_source",
            "text_as_zero",
            "blank_rate_with_weight",
            "negative_weight",
            "zero_weight",
            "no_weight_data",
            "zero_denominator",
            "empty_ratio",
            "no_sources",
            "no_valid_values",
            "source_comment_full",
            "duplicate_source",
            "lock_file",
            "template_formula_ignored",
            "result_source",
            "result_source_note",
        ];
        for code in codes {
            let label = code_label(code);
            assert_ne!(label, code, "{code} has no Chinese label");
            assert!(!label.is_ascii(), "{code}: {label}");
        }
        assert_eq!(code_label("custom_code"), "custom_code");
    }
}
