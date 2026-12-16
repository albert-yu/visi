use js_sys::{Array, Object, Reflect};
use serde::{Deserialize, Serialize};
use visi_engine::core::chart::ChartType;
use visi_engine::core::diff::{
    AxisDiff, CellDiff, CellDiffKind, CellRange, CellSnapshot, ChartSnapshot, DefinedNameSnapshot,
    DiffOptions, DiffSummary, ObjectChangeKind, ObjectDiff, PivotSnapshot, PivotSourceSnapshot,
    PropertyChange, SetChange, SetChangeKind, SheetDiff, SheetDiffStatus, TableSnapshot,
    TextDiffHunk, TextDiffLine, TextDiffLineKind, VbaModuleDiff, WorkbookDiff,
};
use visi_engine::core::{
    BorderSide, CellAlignment, CellBorders, CellComment, CellHyperlink, CellStyle,
    ConditionalFormatRule, DataValidationRule, MergedCellRange, PivotAggregation, PivotField,
    PivotFilterField, PivotValueField, VbaModuleKind, parse_range_ref,
};
use wasm_bindgen::prelude::*;

use crate::errors::{WasmResult, invalid_argument};
use crate::value::result_to_js;
use crate::workbook::{RangeSelector, to_js_value};

fn default_true() -> bool {
    true
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct JsDiffOptions {
    pub sheets: Option<Vec<String>>,
    #[serde(alias = "sheet_pair")]
    pub sheet_pair: Option<(String, String)>,
    pub range: Option<RangeSelector>,
    #[serde(alias = "compare_values", default = "default_true")]
    pub compare_values: bool,
    #[serde(alias = "compare_formulas", default = "default_true")]
    pub compare_formulas: bool,
    #[serde(alias = "compare_styles", default)]
    pub compare_styles: bool,
    #[serde(alias = "compare_layout", default)]
    pub compare_layout: bool,
    #[serde(alias = "compare_objects", default = "default_true")]
    pub compare_objects: bool,
    #[serde(alias = "float_tolerance")]
    pub float_tolerance: Option<f64>,
    #[serde(alias = "ignore_case", default)]
    pub ignore_case: bool,
    #[serde(alias = "ignore_whitespace", default)]
    pub ignore_whitespace: bool,
    #[serde(alias = "max_cell_diffs")]
    pub max_cell_diffs: Option<usize>,
}

impl Default for JsDiffOptions {
    fn default() -> Self {
        Self {
            sheets: None,
            sheet_pair: None,
            range: None,
            compare_values: true,
            compare_formulas: true,
            compare_styles: false,
            compare_layout: false,
            compare_objects: true,
            float_tolerance: None,
            ignore_case: false,
            ignore_whitespace: false,
            max_cell_diffs: None,
        }
    }
}

pub fn build_diff_options(opts: JsDiffOptions) -> WasmResult<DiffOptions> {
    if opts.sheets.is_some() && opts.sheet_pair.is_some() {
        return Err(invalid_argument(
            "pass either sheets or sheetPair, not both",
        ));
    }
    if let Some(tol) = opts.float_tolerance
        && (!tol.is_finite() || tol < 0.0)
    {
        return Err(invalid_argument(format!(
            "floatTolerance must be a finite non-negative number, got {tol}"
        )));
    }

    let mut sheets = opts.sheets;
    let resolved_range = match opts.range {
        Some(RangeSelector::Bounds((sr, sc, er, ec))) => {
            if sr > er || sc > ec {
                return Err(invalid_argument("range end must not precede its start"));
            }
            Some(CellRange::new(sr, sc, er, ec))
        }
        Some(RangeSelector::A1(s)) => {
            let (sheet_prefix, sr, sc, er, ec) = parse_range_ref(&s).map_err(invalid_argument)?;
            if let Some(sheet_name) = sheet_prefix
                && sheets.is_none()
                && opts.sheet_pair.is_none()
            {
                sheets = Some(vec![sheet_name]);
            }
            Some(CellRange::new(sr, sc, er, ec))
        }
        None => None,
    };

    Ok(DiffOptions {
        sheets,
        sheet_pair: opts.sheet_pair,
        range: resolved_range,
        compare_values: opts.compare_values,
        compare_formulas: opts.compare_formulas,
        compare_styles: opts.compare_styles,
        compare_layout: opts.compare_layout,
        compare_objects: opts.compare_objects,
        float_tolerance: opts.float_tolerance,
        ignore_case: opts.ignore_case,
        ignore_whitespace: opts.ignore_whitespace,
        max_cell_diffs: opts.max_cell_diffs,
    })
}

fn object_change_kind_str(kind: ObjectChangeKind) -> &'static str {
    match kind {
        ObjectChangeKind::Added => "added",
        ObjectChangeKind::Removed => "removed",
        ObjectChangeKind::Modified => "modified",
    }
}

fn set_change_kind_str(kind: SetChangeKind) -> &'static str {
    match kind {
        SetChangeKind::Added => "added",
        SetChangeKind::Removed => "removed",
    }
}

fn cell_diff_kind_str(kind: CellDiffKind) -> &'static str {
    match kind {
        CellDiffKind::Added => "added",
        CellDiffKind::Removed => "removed",
        CellDiffKind::Modified => "modified",
        CellDiffKind::StyleOnly => "style_only",
    }
}

fn sheet_diff_status_str(status: SheetDiffStatus) -> &'static str {
    match status {
        SheetDiffStatus::Added => "added",
        SheetDiffStatus::Removed => "removed",
        SheetDiffStatus::Modified => "modified",
        SheetDiffStatus::Reordered => "reordered",
    }
}

fn text_diff_line_kind_str(kind: TextDiffLineKind) -> &'static str {
    match kind {
        TextDiffLineKind::Context => "context",
        TextDiffLineKind::Added => "added",
        TextDiffLineKind::Removed => "removed",
    }
}

fn chart_type_str(ct: &ChartType) -> &'static str {
    match ct {
        ChartType::Column => "column",
        ChartType::Bar => "bar",
        ChartType::Line => "line",
        ChartType::Pie => "pie",
        ChartType::Scatter => "scatter",
        ChartType::Area => "area",
    }
}

fn pivot_agg_str(agg: PivotAggregation) -> &'static str {
    match agg {
        PivotAggregation::Sum => "sum",
        PivotAggregation::Count => "count",
        PivotAggregation::CountNumbers => "count-numbers",
        PivotAggregation::Average => "average",
        PivotAggregation::Max => "max",
        PivotAggregation::Min => "min",
    }
}

fn vba_module_kind_str(kind: VbaModuleKind) -> &'static str {
    match kind {
        VbaModuleKind::Standard => "standard",
        VbaModuleKind::Class => "class",
        VbaModuleKind::Document => "document",
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsPropertyChange {
    field: String,
    before: Option<String>,
    after: Option<String>,
}

impl From<&PropertyChange> for JsPropertyChange {
    fn from(c: &PropertyChange) -> Self {
        Self {
            field: c.field.clone(),
            before: c.before.clone(),
            after: c.after.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsBorderSide {
    style: &'static str,
    color: Option<String>,
}

impl From<&BorderSide> for JsBorderSide {
    fn from(s: &BorderSide) -> Self {
        Self {
            style: s.style.as_ooxml(),
            color: s.color.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsCellBorders {
    left: Option<JsBorderSide>,
    right: Option<JsBorderSide>,
    top: Option<JsBorderSide>,
    bottom: Option<JsBorderSide>,
    diagonal: Option<JsBorderSide>,
    diagonal_up: bool,
    diagonal_down: bool,
}

impl From<&CellBorders> for JsCellBorders {
    fn from(b: &CellBorders) -> Self {
        Self {
            left: b.left.as_ref().map(JsBorderSide::from),
            right: b.right.as_ref().map(JsBorderSide::from),
            top: b.top.as_ref().map(JsBorderSide::from),
            bottom: b.bottom.as_ref().map(JsBorderSide::from),
            diagonal: b.diagonal.as_ref().map(JsBorderSide::from),
            diagonal_up: b.diagonal_up,
            diagonal_down: b.diagonal_down,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsCellAlignment {
    horizontal: Option<&'static str>,
    vertical: Option<&'static str>,
    wrap_text: Option<bool>,
    text_rotation: Option<u32>,
    indent: Option<u32>,
    shrink_to_fit: Option<bool>,
}

impl From<&CellAlignment> for JsCellAlignment {
    fn from(a: &CellAlignment) -> Self {
        Self {
            horizontal: a.horizontal.map(|h| h.as_ooxml()),
            vertical: a.vertical.map(|v| v.as_ooxml()),
            wrap_text: a.wrap_text,
            text_rotation: a.text_rotation,
            indent: a.indent,
            shrink_to_fit: a.shrink_to_fit,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsDiffCellStyle {
    font_color: Option<String>,
    bg_color: Option<String>,
    bold: Option<bool>,
    italic: Option<bool>,
    underline: Option<bool>,
    strikethrough: Option<bool>,
    font_family: Option<String>,
    font_size: Option<f64>,
    num_format: Option<String>,
    fill_pattern: Option<&'static str>,
    borders: Option<JsCellBorders>,
    alignment: Option<JsCellAlignment>,
}

impl From<&CellStyle> for JsDiffCellStyle {
    fn from(s: &CellStyle) -> Self {
        Self {
            font_color: s.font_color.clone(),
            bg_color: s.bg_color.clone(),
            bold: s.bold,
            italic: s.italic,
            underline: s.underline,
            strikethrough: s.strikethrough,
            font_family: s.font_family.clone(),
            font_size: s.font_size,
            num_format: s.num_format.clone(),
            fill_pattern: s.fill_pattern.map(|p| p.as_ooxml()),
            borders: s.borders.as_ref().map(JsCellBorders::from),
            alignment: s.alignment.as_ref().map(JsCellAlignment::from),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsObjectDiff<T: Serialize> {
    name: String,
    kind: &'static str,
    before: Option<T>,
    after: Option<T>,
    changes: Vec<JsPropertyChange>,
}

fn convert_object_diff<'a, T, U>(diff: &'a ObjectDiff<T>) -> JsObjectDiff<U>
where
    U: Serialize + From<&'a T>,
{
    JsObjectDiff {
        name: diff.name.clone(),
        kind: object_change_kind_str(diff.kind),
        before: diff.before.as_ref().map(U::from),
        after: diff.after.as_ref().map(U::from),
        changes: diff.changes.iter().map(JsPropertyChange::from).collect(),
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsDefinedNameSnapshot {
    name: String,
    formula: String,
    scope_sheet: Option<String>,
    hidden: bool,
    comment: Option<String>,
}

impl From<&DefinedNameSnapshot> for JsDefinedNameSnapshot {
    fn from(dn: &DefinedNameSnapshot) -> Self {
        Self {
            name: dn.name.clone(),
            formula: dn.formula.clone(),
            scope_sheet: dn.scope_sheet.clone(),
            hidden: dn.hidden,
            comment: dn.comment.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsTableSnapshot {
    name: String,
    sheet: String,
    start_row: usize,
    start_col: usize,
    end_row: usize,
    end_col: usize,
    has_header_row: bool,
    has_totals_row: bool,
    has_insert_row: bool,
    columns: Vec<String>,
    style_name: Option<String>,
}

impl From<&TableSnapshot> for JsTableSnapshot {
    fn from(t: &TableSnapshot) -> Self {
        Self {
            name: t.name.clone(),
            sheet: t.sheet.clone(),
            start_row: t.start_row,
            start_col: t.start_col,
            end_row: t.end_row,
            end_col: t.end_col,
            has_header_row: t.has_header_row,
            has_totals_row: t.has_totals_row,
            has_insert_row: t.has_insert_row,
            columns: t.columns.clone(),
            style_name: t.style_name.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsChartSnapshot {
    name: String,
    chart_type: &'static str,
    data_range: String,
    title: Option<String>,
    xlabel: Option<String>,
    ylabel: Option<String>,
    show_legend: bool,
    anchor_row: usize,
    anchor_col: usize,
}

impl From<&ChartSnapshot> for JsChartSnapshot {
    fn from(c: &ChartSnapshot) -> Self {
        Self {
            name: c.name.clone(),
            chart_type: chart_type_str(&c.chart_type),
            data_range: c.data_range.clone(),
            title: c.title.clone(),
            xlabel: c.xlabel.clone(),
            ylabel: c.ylabel.clone(),
            show_legend: c.show_legend,
            anchor_row: c.anchor_row,
            anchor_col: c.anchor_col,
        }
    }
}

#[derive(Serialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
enum JsPivotSourceSnapshot {
    #[serde(rename_all = "camelCase")]
    Table { name: String },
    #[serde(rename_all = "camelCase")]
    Range {
        sheet: Option<String>,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
    },
}

impl From<&PivotSourceSnapshot> for JsPivotSourceSnapshot {
    fn from(src: &PivotSourceSnapshot) -> Self {
        match src {
            PivotSourceSnapshot::Table { name } => Self::Table { name: name.clone() },
            PivotSourceSnapshot::Range {
                sheet,
                start_row,
                start_col,
                end_row,
                end_col,
            } => Self::Range {
                sheet: sheet.clone(),
                start_row: *start_row,
                start_col: *start_col,
                end_row: *end_row,
                end_col: *end_col,
            },
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsPivotField {
    column: String,
    subtotal: bool,
}

impl From<&PivotField> for JsPivotField {
    fn from(f: &PivotField) -> Self {
        Self {
            column: f.column.clone(),
            subtotal: f.subtotal,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsPivotValueField {
    column: String,
    aggregation: &'static str,
    custom_name: Option<String>,
}

impl From<&PivotValueField> for JsPivotValueField {
    fn from(f: &PivotValueField) -> Self {
        Self {
            column: f.column.clone(),
            aggregation: pivot_agg_str(f.aggregation),
            custom_name: f.custom_name.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsPivotFilterField {
    column: String,
    selected_values: Option<Vec<String>>,
    multiple_selection: bool,
}

impl From<&PivotFilterField> for JsPivotFilterField {
    fn from(f: &PivotFilterField) -> Self {
        Self {
            column: f.column.clone(),
            selected_values: f.selected_values.clone(),
            multiple_selection: f.multiple_selection,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsPivotSnapshot {
    name: String,
    source: JsPivotSourceSnapshot,
    dest_sheet: Option<String>,
    dest_row: usize,
    dest_col: usize,
    row_fields: Vec<JsPivotField>,
    col_fields: Vec<JsPivotField>,
    value_fields: Vec<JsPivotValueField>,
    filter_fields: Vec<JsPivotFilterField>,
    grand_totals_row: bool,
    grand_totals_col: bool,
}

impl From<&PivotSnapshot> for JsPivotSnapshot {
    fn from(p: &PivotSnapshot) -> Self {
        Self {
            name: p.name.clone(),
            source: JsPivotSourceSnapshot::from(&p.source),
            dest_sheet: p.dest_sheet.clone(),
            dest_row: p.dest_row,
            dest_col: p.dest_col,
            row_fields: p.row_fields.iter().map(JsPivotField::from).collect(),
            col_fields: p.col_fields.iter().map(JsPivotField::from).collect(),
            value_fields: p.value_fields.iter().map(JsPivotValueField::from).collect(),
            filter_fields: p
                .filter_fields
                .iter()
                .map(JsPivotFilterField::from)
                .collect(),
            grand_totals_row: p.grand_totals_row,
            grand_totals_col: p.grand_totals_col,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsMergedCellRange {
    start_row: usize,
    start_col: usize,
    end_row: usize,
    end_col: usize,
}

impl From<&MergedCellRange> for JsMergedCellRange {
    fn from(m: &MergedCellRange) -> Self {
        Self {
            start_row: m.start_row,
            start_col: m.start_col,
            end_row: m.end_row,
            end_col: m.end_col,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsMergedCellChange {
    kind: &'static str,
    item: JsMergedCellRange,
}

impl From<&SetChange<MergedCellRange>> for JsMergedCellChange {
    fn from(c: &SetChange<MergedCellRange>) -> Self {
        Self {
            kind: set_change_kind_str(c.kind),
            item: JsMergedCellRange::from(&c.item),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsCellComment {
    row: usize,
    col: usize,
    author: String,
    text: String,
}

impl From<&CellComment> for JsCellComment {
    fn from(c: &CellComment) -> Self {
        Self {
            row: c.row,
            col: c.col,
            author: c.author.clone(),
            text: c.text.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsCellHyperlink {
    start_row: usize,
    start_col: usize,
    end_row: usize,
    end_col: usize,
    target: Option<String>,
    location: Option<String>,
    display: Option<String>,
    tooltip: Option<String>,
}

impl From<&CellHyperlink> for JsCellHyperlink {
    fn from(h: &CellHyperlink) -> Self {
        Self {
            start_row: h.start_row,
            start_col: h.start_col,
            end_row: h.end_row,
            end_col: h.end_col,
            target: h.target.clone(),
            location: h.location.clone(),
            display: h.display.clone(),
            tooltip: h.tooltip.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsDataValidationRule {
    sqref: String,
    kind: &'static str,
    operator: Option<&'static str>,
    allow_blank: bool,
    formula1: Option<String>,
    formula2: Option<String>,
    prompt_title: Option<String>,
    prompt: Option<String>,
    error_title: Option<String>,
    error: Option<String>,
    show_input_message: bool,
    show_error_message: bool,
}

impl From<&DataValidationRule> for JsDataValidationRule {
    fn from(dv: &DataValidationRule) -> Self {
        Self {
            sqref: dv.sqref.clone(),
            kind: dv.kind.as_ooxml(),
            operator: dv.operator.map(|o| o.as_ooxml()),
            allow_blank: dv.allow_blank,
            formula1: dv.formula1.clone(),
            formula2: dv.formula2.clone(),
            prompt_title: dv.prompt_title.clone(),
            prompt: dv.prompt.clone(),
            error_title: dv.error_title.clone(),
            error: dv.error.clone(),
            show_input_message: dv.show_input_message,
            show_error_message: dv.show_error_message,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsConditionalFormatRule {
    sqref: String,
    rule_type: String,
    operator: Option<String>,
    priority: u32,
    stop_if_true: bool,
    formulas: Vec<String>,
    style: Option<JsDiffCellStyle>,
}

impl From<&ConditionalFormatRule> for JsConditionalFormatRule {
    fn from(cf: &ConditionalFormatRule) -> Self {
        Self {
            sqref: cf.sqref.clone(),
            rule_type: cf.rule_type.clone(),
            operator: cf.operator.clone(),
            priority: cf.priority,
            stop_if_true: cf.stop_if_true,
            formulas: cf.formulas.clone(),
            style: cf.style.as_ref().map(JsDiffCellStyle::from),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsAxisDiff {
    index: usize,
    before_size: Option<f64>,
    after_size: Option<f64>,
    before_hidden: bool,
    after_hidden: bool,
}

impl From<&AxisDiff> for JsAxisDiff {
    fn from(a: &AxisDiff) -> Self {
        Self {
            index: a.index,
            before_size: a.before_size,
            after_size: a.after_size,
            before_hidden: a.before_hidden,
            after_hidden: a.after_hidden,
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsTextDiffLine {
    kind: &'static str,
    text: String,
}

impl From<&TextDiffLine> for JsTextDiffLine {
    fn from(l: &TextDiffLine) -> Self {
        Self {
            kind: text_diff_line_kind_str(l.kind),
            text: l.text.clone(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsTextDiffHunk {
    before_start: usize,
    before_count: usize,
    after_start: usize,
    after_count: usize,
    lines: Vec<JsTextDiffLine>,
}

impl From<&TextDiffHunk> for JsTextDiffHunk {
    fn from(h: &TextDiffHunk) -> Self {
        Self {
            before_start: h.before_start,
            before_count: h.before_count,
            after_start: h.after_start,
            after_count: h.after_count,
            lines: h.lines.iter().map(JsTextDiffLine::from).collect(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsVbaModuleDiff {
    name: String,
    kind: &'static str,
    before_kind: Option<&'static str>,
    after_kind: Option<&'static str>,
    before_bound_sheet: Option<String>,
    after_bound_sheet: Option<String>,
    source_hunks: Vec<JsTextDiffHunk>,
}

impl From<&VbaModuleDiff> for JsVbaModuleDiff {
    fn from(m: &VbaModuleDiff) -> Self {
        Self {
            name: m.name.clone(),
            kind: object_change_kind_str(m.kind),
            before_kind: m.before_kind.map(vba_module_kind_str),
            after_kind: m.after_kind.map(vba_module_kind_str),
            before_bound_sheet: m.before_bound_sheet.clone(),
            after_bound_sheet: m.after_bound_sheet.clone(),
            source_hunks: m.source_hunks.iter().map(JsTextDiffHunk::from).collect(),
        }
    }
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
struct JsDiffSummary {
    sheets_added: usize,
    sheets_removed: usize,
    sheets_modified: usize,
    sheets_reordered: usize,
    cells_added: usize,
    cells_removed: usize,
    cells_modified: usize,
    cells_style_only: usize,
    total_cell_changes: usize,
    tables_changed: usize,
    charts_changed: usize,
    pivot_tables_changed: usize,
    defined_names_changed: usize,
    comments_changed: usize,
    hyperlinks_changed: usize,
    data_validations_changed: usize,
    conditional_formats_changed: usize,
    vba_modules_changed: usize,
    total_object_changes: usize,
    layout_changes: usize,
    property_changes: usize,
}

impl From<&DiffSummary> for JsDiffSummary {
    fn from(s: &DiffSummary) -> Self {
        Self {
            sheets_added: s.sheets_added,
            sheets_removed: s.sheets_removed,
            sheets_modified: s.sheets_modified,
            sheets_reordered: s.sheets_reordered,
            cells_added: s.cells_added,
            cells_removed: s.cells_removed,
            cells_modified: s.cells_modified,
            cells_style_only: s.cells_style_only,
            total_cell_changes: s.total_cell_changes,
            tables_changed: s.tables_changed,
            charts_changed: s.charts_changed,
            pivot_tables_changed: s.pivot_tables_changed,
            defined_names_changed: s.defined_names_changed,
            comments_changed: s.comments_changed,
            hyperlinks_changed: s.hyperlinks_changed,
            data_validations_changed: s.data_validations_changed,
            conditional_formats_changed: s.conditional_formats_changed,
            vba_modules_changed: s.vba_modules_changed,
            total_object_changes: s.total_object_changes(),
            layout_changes: s.layout_changes,
            property_changes: s.property_changes,
        }
    }
}

fn set_prop(obj: &Object, key: &str, val: &JsValue) {
    let _ = Reflect::set(obj, &JsValue::from_str(key), val);
}

fn opt_str_js(val: Option<&str>) -> JsValue {
    match val {
        Some(s) => JsValue::from_str(s),
        None => JsValue::NULL,
    }
}

fn opt_usize_js(val: Option<usize>) -> JsValue {
    match val {
        Some(n) => JsValue::from_f64(n as f64),
        None => JsValue::NULL,
    }
}

fn opt_dims_js(val: Option<(usize, usize)>) -> JsValue {
    match val {
        Some((r, c)) => {
            let arr = Array::new_with_length(2);
            arr.set(0, JsValue::from_f64(r as f64));
            arr.set(1, JsValue::from_f64(c as f64));
            arr.into()
        }
        None => JsValue::NULL,
    }
}

fn cell_snapshot_to_js(snap: &CellSnapshot) -> WasmResult<JsValue> {
    let obj = Object::new();
    set_prop(&obj, "raw", &JsValue::from_str(&snap.raw));
    set_prop(&obj, "formula", &opt_str_js(snap.formula.as_deref()));
    set_prop(&obj, "value", &result_to_js(&snap.value));
    set_prop(&obj, "display", &JsValue::from_str(&snap.display));
    set_prop(
        &obj,
        "cellType",
        &JsValue::from_str(snap.cell_type.as_str()),
    );
    let style_val = match &snap.style {
        Some(s) => to_js_value(&JsDiffCellStyle::from(s))?,
        None => JsValue::NULL,
    };
    set_prop(&obj, "style", &style_val);
    Ok(obj.into())
}

fn cell_diff_to_js(cell: &CellDiff) -> WasmResult<JsValue> {
    let obj = Object::new();
    set_prop(&obj, "cell", &JsValue::from_str(&cell.a1_ref()));
    set_prop(&obj, "row", &JsValue::from_f64(cell.row as f64));
    set_prop(&obj, "col", &JsValue::from_f64(cell.col as f64));
    set_prop(
        &obj,
        "kind",
        &JsValue::from_str(cell_diff_kind_str(cell.kind)),
    );
    set_prop(
        &obj,
        "valueChanged",
        &JsValue::from_bool(cell.value_changed),
    );
    set_prop(
        &obj,
        "formulaChanged",
        &JsValue::from_bool(cell.formula_changed),
    );
    set_prop(&obj, "typeChanged", &JsValue::from_bool(cell.type_changed));
    set_prop(
        &obj,
        "styleChanged",
        &JsValue::from_bool(cell.style_changed),
    );
    let before = match &cell.before {
        Some(b) => cell_snapshot_to_js(b)?,
        None => JsValue::NULL,
    };
    let after = match &cell.after {
        Some(a) => cell_snapshot_to_js(a)?,
        None => JsValue::NULL,
    };
    set_prop(&obj, "before", &before);
    set_prop(&obj, "after", &after);
    let style_changes: Vec<JsPropertyChange> = cell
        .style_changes
        .iter()
        .map(JsPropertyChange::from)
        .collect();
    set_prop(&obj, "styleChanges", &to_js_value(&style_changes)?);
    Ok(obj.into())
}

fn sheet_diff_to_js(sheet: &SheetDiff) -> WasmResult<JsValue> {
    let obj = Object::new();
    set_prop(&obj, "name", &JsValue::from_str(&sheet.name));
    set_prop(
        &obj,
        "beforeName",
        &opt_str_js(sheet.before_name.as_deref()),
    );
    set_prop(&obj, "afterName", &opt_str_js(sheet.after_name.as_deref()));
    set_prop(
        &obj,
        "status",
        &JsValue::from_str(sheet_diff_status_str(sheet.status)),
    );
    set_prop(&obj, "beforeIndex", &opt_usize_js(sheet.before_index));
    set_prop(&obj, "afterIndex", &opt_usize_js(sheet.after_index));
    set_prop(
        &obj,
        "beforeDimensions",
        &opt_dims_js(sheet.before_dimensions),
    );
    set_prop(
        &obj,
        "afterDimensions",
        &opt_dims_js(sheet.after_dimensions),
    );
    let metadata_changes: Vec<JsPropertyChange> = sheet
        .metadata_changes
        .iter()
        .map(JsPropertyChange::from)
        .collect();
    set_prop(&obj, "metadataChanges", &to_js_value(&metadata_changes)?);

    let cells = Array::new_with_length(sheet.cells.len() as u32);
    for (idx, c) in sheet.cells.iter().enumerate() {
        cells.set(idx as u32, cell_diff_to_js(c)?);
    }
    set_prop(&obj, "cells", &cells.into());
    set_prop(
        &obj,
        "totalCellChanges",
        &JsValue::from_f64(sheet.total_cell_changes as f64),
    );
    set_prop(
        &obj,
        "cellsTruncated",
        &JsValue::from_bool(sheet.cells_truncated),
    );

    let tables: Vec<JsObjectDiff<JsTableSnapshot>> =
        sheet.tables.iter().map(convert_object_diff).collect();
    set_prop(&obj, "tables", &to_js_value(&tables)?);

    let merged_cells: Vec<JsMergedCellChange> = sheet
        .merged_cells
        .iter()
        .map(JsMergedCellChange::from)
        .collect();
    set_prop(&obj, "mergedCells", &to_js_value(&merged_cells)?);

    let comments: Vec<JsObjectDiff<JsCellComment>> =
        sheet.comments.iter().map(convert_object_diff).collect();
    set_prop(&obj, "comments", &to_js_value(&comments)?);

    let hyperlinks: Vec<JsObjectDiff<JsCellHyperlink>> =
        sheet.hyperlinks.iter().map(convert_object_diff).collect();
    set_prop(&obj, "hyperlinks", &to_js_value(&hyperlinks)?);

    let data_validations: Vec<JsObjectDiff<JsDataValidationRule>> = sheet
        .data_validations
        .iter()
        .map(convert_object_diff)
        .collect();
    set_prop(&obj, "dataValidations", &to_js_value(&data_validations)?);

    let conditional_formats: Vec<JsObjectDiff<JsConditionalFormatRule>> = sheet
        .conditional_formats
        .iter()
        .map(convert_object_diff)
        .collect();
    set_prop(
        &obj,
        "conditionalFormats",
        &to_js_value(&conditional_formats)?,
    );

    let row_changes: Vec<JsAxisDiff> = sheet.row_changes.iter().map(JsAxisDiff::from).collect();
    set_prop(&obj, "rowChanges", &to_js_value(&row_changes)?);

    let col_changes: Vec<JsAxisDiff> = sheet.col_changes.iter().map(JsAxisDiff::from).collect();
    set_prop(&obj, "colChanges", &to_js_value(&col_changes)?);

    Ok(obj.into())
}

pub fn workbook_diff_to_js(diff: &WorkbookDiff) -> WasmResult<JsValue> {
    let obj = Object::new();
    set_prop(&obj, "hasChanges", &JsValue::from_bool(diff.has_changes()));

    let summary = diff.summary();
    set_prop(
        &obj,
        "summary",
        &to_js_value(&JsDiffSummary::from(&summary))?,
    );

    let workbook_properties: Vec<JsPropertyChange> = diff
        .workbook_properties
        .iter()
        .map(JsPropertyChange::from)
        .collect();
    set_prop(
        &obj,
        "workbookProperties",
        &to_js_value(&workbook_properties)?,
    );

    let sheets = Array::new_with_length(diff.sheets.len() as u32);
    for (idx, s) in diff.sheets.iter().enumerate() {
        sheets.set(idx as u32, sheet_diff_to_js(s)?);
    }
    set_prop(&obj, "sheets", &sheets.into());

    let defined_names: Vec<JsObjectDiff<JsDefinedNameSnapshot>> =
        diff.defined_names.iter().map(convert_object_diff).collect();
    set_prop(&obj, "definedNames", &to_js_value(&defined_names)?);

    let charts: Vec<JsObjectDiff<JsChartSnapshot>> =
        diff.charts.iter().map(convert_object_diff).collect();
    set_prop(&obj, "charts", &to_js_value(&charts)?);

    let pivot_tables: Vec<JsObjectDiff<JsPivotSnapshot>> =
        diff.pivot_tables.iter().map(convert_object_diff).collect();
    set_prop(&obj, "pivotTables", &to_js_value(&pivot_tables)?);

    let vba_modules: Vec<JsVbaModuleDiff> =
        diff.vba_modules.iter().map(JsVbaModuleDiff::from).collect();
    set_prop(&obj, "vbaModules", &to_js_value(&vba_modules)?);

    Ok(obj.into())
}
