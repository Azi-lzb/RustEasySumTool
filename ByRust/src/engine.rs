use crate::{
    configuration::load_configuration,
    functions::{Calculator, FunctionRegistry, FunctionSpec, Notice},
    model::*,
    numbers::excel_number,
    package::*,
    preserve, provenance,
    reader::{SourceWorkbook, fold},
    reports,
    rules::{Reference, TemplateRule, is_alias, parse_rule},
};
use chrono::Local;
use std::{
    collections::{BTreeMap, BTreeSet, HashMap},
    path::{Path, PathBuf},
    sync::{
        atomic::{AtomicBool, AtomicUsize, Ordering},
        mpsc,
    },
    time::{Instant, SystemTime},
};

#[derive(Clone, Default)]
pub struct Aggregator {
    pub registry: FunctionRegistry,
    /// Number of source-reading worker threads. `0` selects an automatic
    /// value capped at sixteen; `1` forces the original sequential path.
    pub threads: usize,
}
impl Aggregator {
    pub fn with_threads(mut self, threads: usize) -> Self {
        self.threads = threads;
        self
    }
}
pub fn default_output_path(template: &Path, directory: &Path) -> PathBuf {
    directory.join(format!(
        "{}_汇总_{}.xlsx",
        template.file_stem().unwrap_or_default().to_string_lossy(),
        Local::now().format("%Y%m%d_%H%M%S_%6f")
    ))
}
fn absolute(path: &Path) -> Result<PathBuf> {
    let expanded = if let Ok(home) = std::env::var("USERPROFILE") {
        if path == Path::new("~") {
            PathBuf::from(home)
        } else if path.to_string_lossy().starts_with("~/")
            || path.to_string_lossy().starts_with("~\\")
        {
            PathBuf::from(home).join(&path.to_string_lossy()[2..])
        } else {
            path.into()
        }
    } else {
        path.into()
    };
    if expanded.exists() {
        dunce::canonicalize(expanded).map_err(failure)
    } else {
        std::path::absolute(expanded).map_err(failure)
    }
}
fn same(left: &Path, right: &Path) -> bool {
    if path_identity(left) == path_identity(right) {
        return true;
    }
    // `same_file` may report a false positive on filesystems whose truncated
    // file index collides. Distinct files almost never share both exact size
    // and modification time; hard links always do.
    let (Ok(left_meta), Ok(right_meta)) = (std::fs::metadata(left), std::fs::metadata(right))
    else {
        return false;
    };
    if left_meta.len() != right_meta.len() {
        return false;
    }
    let (Ok(left_modified), Ok(right_modified)) = (left_meta.modified(), right_meta.modified())
    else {
        return false;
    };
    left_modified == right_modified && same_file::is_same_file(left, right).unwrap_or(false)
}

/// Physical identity used to de-duplicate aliases (including hard links) in
/// O(1) expected time per selected file instead of opening every earlier file.
type PhysicalKey = (same_file::Handle, u64, SystemTime);
fn physical_key(path: &Path) -> Option<PhysicalKey> {
    let metadata = std::fs::metadata(path).ok()?;
    let modified = metadata.modified().ok()?;
    let handle = same_file::Handle::from_path(path).ok()?;
    Some((handle, metadata.len(), modified))
}
fn path_identity(path: &Path) -> String {
    if cfg!(windows) {
        path.to_string_lossy().to_lowercase()
    } else {
        path.to_string_lossy().into_owned()
    }
}
fn xlsx(path: &Path) -> bool {
    path.extension()
        .is_some_and(|extension| extension.eq_ignore_ascii_case("xlsx"))
}
fn fingerprint(path: &Path) -> Result<(u64, SystemTime)> {
    let metadata = std::fs::metadata(path).map_err(failure)?;
    Ok((metadata.len(), metadata.modified().map_err(failure)?))
}
pub(crate) fn template_safety(package: &Package) -> Result<()> {
    for (name, bytes) in package {
        let lower = name.to_lowercase();
        let drawing = lower.starts_with("xl/drawings/") && lower.ends_with(".xml");
        let empty = drawing
            && std::str::from_utf8(bytes)
                .ok()
                .and_then(|text| document(text).ok())
                .is_some_and(|doc| {
                    doc.root_element().has_tag_name((
                        "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
                        "wsDr",
                    )) && !doc.root_element().children().any(|node| node.is_element())
                });
        if [
            "xl/media/",
            "xl/charts/",
            "xl/activex/",
            "xl/ctrlprops/",
            "_xmlsignatures/",
        ]
        .iter()
        .any(|prefix| lower.starts_with(prefix))
            || lower == "xl/vbaproject.bin"
            || (drawing && !empty)
        {
            return Err(failure(
                "模板包含图片、图表、绘图、控件、宏或签名。当前版本仅支持单元格表样，为避免另存时丢失这些对象，本次未处理。请使用不含这些对象的模板。",
            ));
        }
    }
    Ok(())
}
fn read_rules(
    workbook: &umya_spreadsheet::Workbook,
    bindings: &BTreeMap<String, String>,
    registry: &FunctionRegistry,
) -> Result<Vec<TemplateRule>> {
    let mut rules = Vec::new();
    let mut issues = Vec::new();
    for sheet in workbook.sheet_collection() {
        for cell in sheet.cells_sorted() {
            let coordinate = cell.coordinate().get_coordinate();
            let value = cell.value().into_owned();
            if cell.cell_value().is_formula() {
                continue;
            }
            if cell.cell_value().data_type() == "e" {
                issues.push(
                    Issue::new(
                        Severity::Error,
                        "template_excel_error",
                        format!("模板含有Excel错误值：{value}"),
                    )
                    .at_template(sheet.name(), &coordinate),
                );
                continue;
            }
            if sheet.name() == "运行日志" {
                continue;
            }
            match parse_rule(&value, sheet.name(), &coordinate, bindings, registry) {
                Ok(Some(rule)) => rules.push(rule),
                Ok(None) => (),
                Err(message) => issues.push(
                    Issue::new(Severity::Error, "invalid_rule", message)
                        .at_template(sheet.name(), &coordinate),
                ),
            }
        }
    }
    if !issues.is_empty() {
        return Err(AggregationError::with_issues(
            "模板规则校验失败，请修正指定位置后重试。",
            issues,
        ));
    }
    if rules.is_empty() {
        return Err(failure(
            "模板中没有汇总指令，请使用不带等号的直接算法名称或FUN_编号别名。",
        ));
    }
    Ok(rules)
}
fn notice_issue(
    notice: Notice,
    rule: &TemplateRule,
    source: Option<&Path>,
    references: &[Reference],
) -> Result<Issue> {
    let reference = notice
        .parameter_index
        .map(|index| {
            references.get(index).ok_or_else(|| {
                failure(format!(
                    "计算函数{}返回了无效的提醒参数位置。",
                    rule.operation
                ))
            })
        })
        .transpose()?;
    let mut issue = Issue::new(notice.severity, &notice.code, notice.message)
        .at_template(&rule.sheet, &rule.coordinate);
    if let Some(source) = source {
        issue.source_file = source.display().to_string();
        if let Some(reference) = reference {
            issue.source_sheet = reference.sheet.clone();
            issue.source_cell = reference.coordinate.clone();
        }
    }
    Ok(issue)
}
fn error_count(issues: &[Issue]) -> usize {
    issues
        .iter()
        .filter(|issue| issue.severity == Severity::Error)
        .count()
}

struct SourceReport {
    index: usize,
    issues: Vec<Issue>,
    state: Option<(u64, SystemTime)>,
    sheet_count: usize,
    cancelled: bool,
}

struct WorkerOutcome {
    calculators: Vec<Box<dyn Calculator>>,
    reports: Vec<SourceReport>,
    cancelled: bool,
}

/// Read one source workbook into a caller-owned set of partial calculators.
/// The function is shared by the sequential path and by each worker thread.
fn inspect_source(
    index: usize,
    source: &Path,
    rules: &[TemplateRule],
    definitions: &[&FunctionSpec],
    calculators: &mut [Box<dyn Calculator>],
    cancel: Option<&AtomicBool>,
) -> SourceReport {
    let mut report = SourceReport {
        index,
        issues: Vec::new(),
        state: None,
        sheet_count: 0,
        cancelled: false,
    };
    let mut seen_errors = BTreeSet::new();
    let mut seen_text = BTreeSet::new();
    let read = (|| -> Result<()> {
        ensure_not_cancelled(cancel)?;
        let state = fingerprint(source)?;
        report.state = Some(state);
        let mut reader = SourceWorkbook::open(source)?;
        for ((rule, specification), calculator) in
            rules.iter().zip(definitions).zip(calculators.iter_mut())
        {
            ensure_not_cancelled(cancel)?;
            calculator.begin_source(index);
            let mut consume = |references: Vec<Reference>| -> Result<bool> {
                ensure_not_cancelled(cancel)?;
                let values = references
                    .iter()
                    .map(|reference| reader.get(reference))
                    .collect::<std::result::Result<Vec<_>, _>>();
                match values {
                    Ok(values) => {
                        for (reference, number) in references.iter().zip(&values) {
                            if let Some(text) = &number.coerced_text
                                && seen_text
                                    .insert((fold(&reference.sheet), reference.coordinate.clone()))
                            {
                                let mut issue = Issue::new(
                                    Severity::Warning,
                                    "text_as_zero",
                                    format!(
                                        "非数值文字按空白0处理，COUNT不计数、MAX/MIN忽略。原值：{}",
                                        text.chars().take(100).collect::<String>()
                                    ),
                                )
                                .at_template(&rule.sheet, &rule.coordinate);
                                issue.source_file = source.display().to_string();
                                issue.source_sheet = reference.sheet.clone();
                                issue.source_cell = reference.coordinate.clone();
                                report.issues.push(issue);
                            }
                        }
                        for notice in calculator.add(&values) {
                            report.issues.push(notice_issue(
                                notice,
                                rule,
                                Some(source),
                                &references,
                            )?);
                        }
                        Ok(true)
                    }
                    Err(error) => {
                        if seen_errors.insert((
                            error.code.clone(),
                            fold(&error.sheet),
                            error.cell.clone(),
                        )) {
                            let mut issue = Issue::new(Severity::Error, &error.code, error.message)
                                .at_template(&rule.sheet, &rule.coordinate);
                            issue.source_file = source.display().to_string();
                            issue.source_sheet = error.sheet;
                            issue.source_cell = error.cell;
                            report.issues.push(issue);
                        }
                        Ok(false)
                    }
                }
            };
            if specification.variadic {
                'parameters: for reference in &rule.references {
                    for cell in reference.cells() {
                        if !consume(vec![cell])? {
                            break 'parameters;
                        }
                    }
                }
            } else {
                let mut iterators = rule
                    .references
                    .iter()
                    .map(Reference::cells)
                    .collect::<Vec<_>>();
                loop {
                    let row = iterators
                        .iter_mut()
                        .map(Iterator::next)
                        .collect::<Option<Vec<_>>>();
                    let Some(row) = row else {
                        break;
                    };
                    if !consume(row)? {
                        break;
                    }
                }
            }
        }
        report.sheet_count = reader.read_sheet_count();
        drop(reader);
        if fingerprint(source)? != state {
            report.issues.push(Issue::new(
                Severity::Error,
                "source_changed",
                "读取期间源文件发生变化，请关闭编辑后重试。",
            ));
            if let Some(issue) = report.issues.last_mut() {
                issue.source_file = source.display().to_string();
            }
        }
        Ok(())
    })();
    match read {
        Ok(()) => {}
        Err(error) if error.cancelled => report.cancelled = true,
        Err(error) => {
            let mut issue = Issue::new(
                Severity::Error,
                "open_failed",
                format!("源文件处理失败：{error}"),
            );
            issue.source_file = source.display().to_string();
            report.issues.push(issue);
        }
    }
    report
}

impl Aggregator {
    pub fn aggregate(
        &self,
        request: &AggregationRequest,
        control: &RunControl<'_>,
    ) -> Result<AggregationResult> {
        let started = Instant::now();
        let stamp = Local::now().format("%Y-%m-%d %H:%M:%S").to_string();
        let template = absolute(&request.template_path)?;
        let output = absolute(&request.output_path)?;
        let mut issues = Vec::new();
        if !xlsx(&template) || !template.is_file() {
            return Err(failure("请选择实际存在的.xlsx模板文件。"));
        }
        if !xlsx(&output) {
            return Err(failure("结果文件扩展名必须为.xlsx。"));
        }
        if same(&template, &output) {
            return Err(failure("输出路径不能与模板相同，模板不会被覆盖。"));
        }
        if output.exists() {
            return Err(failure("输出文件已经存在，请换一个文件名。"));
        }
        if output
            .parent()
            .is_some_and(|parent| parent.exists() && !parent.is_dir())
        {
            return Err(failure("输出目录不是一个文件夹。"));
        }
        let mut sources: Vec<PathBuf> = Vec::new();
        let mut known_paths: HashMap<String, PathBuf> = HashMap::new();
        let mut known_files: HashMap<PhysicalKey, PathBuf> = HashMap::new();
        for candidate in &request.source_paths {
            let path = absolute(candidate)?;
            if same(&path, &template) {
                return Err(failure("模板不能同时作为待汇总源文件。"));
            }
            if same(&path, &output) {
                return Err(failure("输出路径不能与源文件相同。"));
            }
            if path
                .file_name()
                .is_some_and(|name| name.to_string_lossy().starts_with("~$"))
            {
                let mut issue = Issue::new(Severity::Info, "lock_file", "Excel临时锁文件已忽略。");
                issue.source_file = path.display().to_string();
                issues.push(issue);
                continue;
            }
            if !xlsx(&path) || !path.is_file() {
                return Err(failure(format!(
                    "源文件不存在或不是.xlsx：{}",
                    path.display()
                )));
            }
            let identity = path_identity(&path);
            let physical = physical_key(&path);
            // Detect duplicates for a visible warning, but keep every valid
            // selection: no source is removed automatically by default.
            let existing = physical
                .as_ref()
                .and_then(|key| known_files.get(key).cloned())
                .or_else(|| {
                    physical
                        .is_none()
                        .then(|| known_paths.get(&identity).cloned())
                        .flatten()
                });
            if let Some(existing) = existing {
                let message = format!(
                    "检测到重复来源（与已选文件为同一物理文件）；默认未自动去重，本次仍参与计算，请核对后自行移除。已存在：{}。",
                    existing.display()
                );
                let mut issue = Issue::new(Severity::Warning, "duplicate_source", message);
                issue.source_file = path.display().to_string();
                issues.push(issue);
            } else {
                known_paths.insert(identity, path.clone());
                if let Some(key) = physical {
                    known_files.insert(key, path.clone());
                }
            }
            sources.push(path);
        }
        if sources.is_empty() {
            return Err(failure("请至少选择一份有效的.xlsx源工作簿。"));
        }
        control.check()?;
        let config = load_configuration(request.config_path.as_deref(), &self.registry)?;
        let template_state = fingerprint(&template)?;
        let original = read_package(&template)?;
        template_safety(&original)?;
        let mut workbook = umya_spreadsheet::reader::xlsx::read(&template)
            .map_err(|error| failure(format!("模板打开失败：{error}")))?;
        let rules = read_rules(&workbook, &config.bindings, &self.registry)?;
        for sheet in workbook.sheet_collection() {
            for cell in sheet
                .cells_sorted()
                .into_iter()
                .filter(|cell| cell.cell_value().is_formula())
            {
                issues.push(
                    Issue::new(
                        Severity::Info,
                        "template_formula_ignored",
                        "模板中的普通Excel公式已保留，不作为工具指令执行；打开结果后由Excel重算。",
                    )
                    .at_template(sheet.name(), &cell.coordinate().get_coordinate()),
                );
            }
        }
        let template_sheet_count = workbook
            .sheet_collection()
            .iter()
            .filter(|sheet| sheet.name() != "运行日志")
            .count();
        let definitions = rules
            .iter()
            .map(|rule| self.registry.get(&rule.operation).unwrap())
            .collect::<Vec<_>>();
        let mut calculators: Vec<Box<dyn Calculator>> =
            definitions.iter().map(|spec| (spec.factory)()).collect();
        let mut source_states = BTreeMap::new();
        let mut source_sheet_count = 0;
        let all_mergeable = definitions.iter().all(|spec| spec.mergeable);
        let automatic_threads = std::thread::available_parallelism()
            .map(std::num::NonZeroUsize::get)
            .unwrap_or(1)
            .clamp(1, 16);
        let requested_threads = if self.threads == 0 {
            automatic_threads
        } else {
            self.threads.max(1)
        };
        let worker_count = if all_mergeable {
            requested_threads.min(sources.len()).max(1)
        } else {
            1
        };
        let duplicate_warnings = issues
            .iter()
            .filter(|issue| issue.code == "duplicate_source")
            .count();
        let duplicate_note = if duplicate_warnings > 0 {
            format!(
                "注意：检测到{duplicate_warnings}份重复来源，默认未去重，仍全部参与计算，请核对后自行移除。"
            )
        } else {
            String::new()
        };
        control.report(
            0,
            sources.len() + 1,
            &format!(
                "已识别{}个汇总指令，开始读取{}份源文件（{}个工作线程）。{duplicate_note}",
                rules.len(),
                sources.len(),
                worker_count
            ),
        );
        if worker_count == 1 {
            for (index, source) in sources.iter().enumerate() {
                let report = inspect_source(
                    index,
                    source,
                    &rules,
                    &definitions,
                    &mut calculators,
                    control.cancel,
                );
                control.check()?;
                issues.extend(report.issues);
                if let Some(state) = report.state {
                    source_states.insert(source.clone(), state);
                }
                source_sheet_count += report.sheet_count;
                control.report(
                    index + 1,
                    sources.len() + 1,
                    &format!(
                        "已检查 {}（{}/{}）。",
                        source.file_name().unwrap_or_default().to_string_lossy(),
                        index + 1,
                        sources.len()
                    ),
                );
            }
        } else {
            let next = AtomicUsize::new(0);
            let definition_slice: &[&FunctionSpec] = definitions.as_slice();
            let rule_slice: &[TemplateRule] = rules.as_slice();
            let source_slice: &[PathBuf] = sources.as_slice();
            let (sender, receiver) = mpsc::channel::<(usize, String)>();
            let mut outcomes: Vec<WorkerOutcome> = Vec::with_capacity(worker_count);
            let mut worker_panicked = false;
            std::thread::scope(|scope| {
                let mut handles = Vec::with_capacity(worker_count);
                for _ in 0..worker_count {
                    let sender = sender.clone();
                    let next = &next;
                    let cancel = control.cancel;
                    handles.push(scope.spawn(move || -> WorkerOutcome {
                        let mut local: Vec<Box<dyn Calculator>> = definition_slice
                            .iter()
                            .map(|spec| (spec.factory)())
                            .collect();
                        let mut reports = Vec::new();
                        let mut cancelled = false;
                        loop {
                            if ensure_not_cancelled(cancel).is_err() {
                                cancelled = true;
                                break;
                            }
                            let index = next.fetch_add(1, Ordering::Relaxed);
                            if index >= source_slice.len() {
                                break;
                            }
                            let report = inspect_source(
                                index,
                                &source_slice[index],
                                rule_slice,
                                definition_slice,
                                &mut local,
                                cancel,
                            );
                            if report.cancelled {
                                cancelled = true;
                                reports.push(report);
                                break;
                            }
                            let name = source_slice[index]
                                .file_name()
                                .unwrap_or_default()
                                .to_string_lossy()
                                .into_owned();
                            let _ = sender.send((index, name));
                            reports.push(report);
                        }
                        WorkerOutcome {
                            calculators: local,
                            reports,
                            cancelled,
                        }
                    }));
                }
                drop(sender);
                let mut completed = 0usize;
                while let Ok((_index, name)) = receiver.recv() {
                    completed += 1;
                    control.report(
                        completed,
                        source_slice.len() + 1,
                        &format!("已检查 {}（{}/{}）。", name, completed, source_slice.len()),
                    );
                }
                for handle in handles {
                    match handle.join() {
                        Ok(outcome) => outcomes.push(outcome),
                        Err(_) => worker_panicked = true,
                    }
                }
            });
            if worker_panicked {
                return Err(failure("并行读取工作线程异常终止，未生成汇总结果。"));
            }
            if outcomes.iter().any(|outcome| outcome.cancelled) {
                return Err(AggregationError {
                    message: "已取消汇总，没有发布结果文件。".into(),
                    issues: Vec::new(),
                    cancelled: true,
                });
            }
            control.check()?;
            let mut merged: Option<Vec<Box<dyn Calculator>>> = None;
            let mut reports_by_index = BTreeMap::new();
            for outcome in outcomes {
                let WorkerOutcome {
                    calculators: partial,
                    reports,
                    ..
                } = outcome;
                for report in reports {
                    reports_by_index.insert(report.index, report);
                }
                if let Some(base) = merged.as_mut() {
                    for ((calculator, partial), definition) in
                        base.iter_mut().zip(&partial).zip(&definitions)
                    {
                        if !calculator.merge_from(partial.as_ref()) {
                            return Err(failure(format!(
                                "内部错误：算法 {} 不支持并行合并。",
                                definition.name
                            )));
                        }
                    }
                } else {
                    merged = Some(partial);
                }
            }
            calculators = merged.ok_or_else(|| failure("内部错误：并行读取未返回计算结果。"))?;
            for (index, report) in reports_by_index {
                issues.extend(report.issues);
                if let Some(state) = report.state {
                    source_states.insert(sources[index].clone(), state);
                }
                source_sheet_count += report.sheet_count;
            }
        }
        if error_count(&issues) > 0 {
            return Err(AggregationError::with_issues(
                format!("发现{}项错误，未生成汇总结果。", error_count(&issues)),
                issues,
            ));
        }
        let mut values = BTreeMap::new();
        let mut comment_sheets = BTreeSet::new();
        for (rule, calculator) in rules.iter().zip(calculators) {
            control.check()?;
            let calculated = calculator.finish(sources.len());
            for notice in calculated.notices.clone() {
                issues.push(notice_issue(notice, rule, None, &rule.references)?);
            }
            let value = if calculated.is_blank {
                None
            } else {
                Some(excel_number(&calculated.value).map_err(|message| {
                    AggregationError::with_issues(
                        "计算结果超出Excel数值范围。",
                        vec![
                            Issue::new(Severity::Error, "numeric_range", message)
                                .at_template(&rule.sheet, &rule.coordinate),
                        ],
                    )
                })?)
            };
            let sheet = workbook.sheet_by_name_mut(&rule.sheet).map_err(failure)?;
            let cell = sheet.cell_mut(rule.coordinate.as_str());
            if let Some(number) = value {
                cell.set_value_number(number);
            } else {
                cell.set_value_string("");
            }
            values.insert((rule.sheet.clone(), rule.coordinate.clone()), value);
            let (notices, changed) = provenance::append(sheet, rule, &calculated, &sources)?;
            issues.extend(notices);
            if changed {
                comment_sheets.insert(rule.sheet.clone());
            }
        }
        if error_count(&issues) > 0 {
            return Err(AggregationError::with_issues(
                format!(
                    "最终计算发现{}项错误，未生成汇总结果。",
                    error_count(&issues)
                ),
                issues,
            ));
        }
        control.check()?;
        let mut counts = BTreeMap::new();
        let mut bindings = BTreeMap::new();
        for rule in &rules {
            *counts.entry(rule.operation.clone()).or_insert(0) += 1;
            if is_alias(&rule.function_name) {
                bindings.insert(rule.function_name.clone(), rule.operation.clone());
            }
        }
        let mut result = AggregationResult {
            output_path: output.clone(),
            selected_source_count: request.source_paths.len(),
            source_count: sources.len(),
            source_sheet_count,
            template_sheet_count,
            rule_count: rules.len(),
            sum_rule_count: *counts.get("SUM").unwrap_or(&0),
            avg_rule_count: *counts.get("AVG").unwrap_or(&0),
            wavg_rule_count: *counts.get("WAVG").unwrap_or(&0),
            function_counts: counts,
            function_bindings: bindings,
            config_path: config.path,
            issues,
            duration_seconds: started.elapsed().as_secs_f64(),
        };
        let log_start = reports::append_run_log(
            &mut workbook,
            &template,
            &sources,
            &stamp,
            &result,
            &self.registry,
        )?;
        control.report(
            sources.len(),
            sources.len() + 1,
            "计算完成，正在生成独立结果文件……",
        );
        let parent = output.parent().ok_or_else(|| failure("无效输出路径"))?;
        std::fs::create_dir_all(parent).map_err(failure)?;
        let intermediate = tempfile::Builder::new()
            .prefix(".汇总umya_")
            .suffix(".xlsx")
            .tempfile_in(parent)
            .map_err(failure)?;
        umya_spreadsheet::writer::xlsx::write(&workbook, intermediate.path())
            .map_err(|error| failure(format!("结果保存失败：{error}")))?;
        let generated = read_package(intermediate.path())?;
        let merged = preserve::merge(original, generated, &values, &comment_sheets, log_start)?;
        let temporary = tempfile::Builder::new()
            .prefix(".汇总临时_")
            .suffix(".xlsx")
            .tempfile_in(parent)
            .map_err(failure)?;
        save_package(&merged, temporary.path())?;
        read_package(temporary.path())?;
        control.check()?;
        if fingerprint(&template)? != template_state {
            return Err(failure("汇总期间模板发生变化，请保存好模板后重新运行。"));
        }
        for (source, state) in source_states {
            if fingerprint(&source)? != state {
                return Err(failure(format!(
                    "汇总期间源文件发生变化，请重新运行：{}",
                    source.display()
                )));
            }
        }
        temporary
            .persist_noclobber(&output)
            .map_err(|error| failure(format!("结果发布失败，不覆盖现有文件：{}", error.error)))?;
        result.duration_seconds = started.elapsed().as_secs_f64();
        control.report(
            sources.len() + 1,
            sources.len() + 1,
            &format!("汇总完成：{}", output.display()),
        );
        Ok(result)
    }
}

/// Aggregate with the built-in eight algorithms. Configuration is snapshotted per call.
pub fn aggregate(
    request: &AggregationRequest,
    control: &RunControl<'_>,
) -> Result<AggregationResult> {
    Aggregator::default().aggregate(request, control)
}
