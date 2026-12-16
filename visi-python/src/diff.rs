use pyo3::prelude::*;
use pyo3::types::{PyDict, PyList};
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

use crate::errors::invalid_argument;
use crate::value::result_to_py;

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

pub fn parse_range_arg(range: &Bound<'_, PyAny>) -> PyResult<(Option<String>, CellRange)> {
    if let Ok(range_str) = range.extract::<String>() {
        let (sheet, sr, sc, er, ec) = parse_range_ref(&range_str).map_err(invalid_argument)?;
        return Ok((sheet, CellRange::new(sr, sc, er, ec)));
    }
    if let Ok((sr, sc, er, ec)) = range.extract::<(usize, usize, usize, usize)>() {
        if sr > er || sc > ec {
            return Err(invalid_argument("range end must not precede its start"));
        }
        return Ok((None, CellRange::new(sr, sc, er, ec)));
    }
    Err(invalid_argument(
        "range must be a 4-tuple (start_row, start_col, end_row, end_col) or an A1 range string",
    ))
}

#[allow(clippy::too_many_arguments)]
pub fn build_diff_options(
    mut sheets: Option<Vec<String>>,
    sheet_pair: Option<(String, String)>,
    range: Option<&Bound<'_, PyAny>>,
    compare_values: bool,
    compare_formulas: bool,
    compare_styles: bool,
    compare_layout: bool,
    compare_objects: bool,
    float_tolerance: Option<f64>,
    ignore_case: bool,
    ignore_whitespace: bool,
    max_cell_diffs: Option<usize>,
) -> PyResult<DiffOptions> {
    if sheets.is_some() && sheet_pair.is_some() {
        return Err(invalid_argument(
            "pass either sheets or sheet_pair, not both",
        ));
    }
    if let Some(tol) = float_tolerance
        && (!tol.is_finite() || tol < 0.0)
    {
        return Err(invalid_argument(format!(
            "float_tolerance must be a finite non-negative number, got {tol}"
        )));
    }
    let resolved_range = match range {
        Some(obj) => {
            let (sheet_prefix, cell_range) = parse_range_arg(obj)?;
            if let Some(sheet_name) = sheet_prefix
                && sheets.is_none()
                && sheet_pair.is_none()
            {
                sheets = Some(vec![sheet_name]);
            }
            Some(cell_range)
        }
        None => None,
    };

    Ok(DiffOptions {
        sheets,
        sheet_pair,
        range: resolved_range,
        compare_values,
        compare_formulas,
        compare_styles,
        compare_layout,
        compare_objects,
        float_tolerance,
        ignore_case,
        ignore_whitespace,
        max_cell_diffs,
    })
}

fn property_change_to_py<'py>(
    py: Python<'py>,
    change: &PropertyChange,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("field", &change.field)?;
    d.set_item("before", &change.before)?;
    d.set_item("after", &change.after)?;
    Ok(d)
}

fn property_changes_to_py<'py>(
    py: Python<'py>,
    changes: &[PropertyChange],
) -> PyResult<Bound<'py, PyList>> {
    let list = PyList::empty(py);
    for c in changes {
        list.append(property_change_to_py(py, c)?)?;
    }
    Ok(list)
}

fn border_side_to_py<'py>(py: Python<'py>, side: &BorderSide) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("style", side.style.as_ooxml())?;
    d.set_item("color", &side.color)?;
    Ok(d)
}

fn opt_border_side_to_py<'py>(
    py: Python<'py>,
    side: Option<&BorderSide>,
) -> PyResult<Bound<'py, PyAny>> {
    match side {
        Some(s) => Ok(border_side_to_py(py, s)?.into_any()),
        None => Ok(py.None().into_bound(py)),
    }
}

fn cell_borders_to_py<'py>(py: Python<'py>, borders: &CellBorders) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("left", opt_border_side_to_py(py, borders.left.as_ref())?)?;
    d.set_item("right", opt_border_side_to_py(py, borders.right.as_ref())?)?;
    d.set_item("top", opt_border_side_to_py(py, borders.top.as_ref())?)?;
    d.set_item(
        "bottom",
        opt_border_side_to_py(py, borders.bottom.as_ref())?,
    )?;
    d.set_item(
        "diagonal",
        opt_border_side_to_py(py, borders.diagonal.as_ref())?,
    )?;
    d.set_item("diagonal_up", borders.diagonal_up)?;
    d.set_item("diagonal_down", borders.diagonal_down)?;
    Ok(d)
}

fn cell_alignment_to_py<'py>(
    py: Python<'py>,
    align: &CellAlignment,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("horizontal", align.horizontal.map(|h| h.as_ooxml()))?;
    d.set_item("vertical", align.vertical.map(|v| v.as_ooxml()))?;
    d.set_item("wrap_text", align.wrap_text)?;
    d.set_item("text_rotation", align.text_rotation)?;
    d.set_item("indent", align.indent)?;
    d.set_item("shrink_to_fit", align.shrink_to_fit)?;
    Ok(d)
}

fn cell_style_to_py<'py>(py: Python<'py>, style: &CellStyle) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("font_color", &style.font_color)?;
    d.set_item("bg_color", &style.bg_color)?;
    d.set_item("bold", style.bold)?;
    d.set_item("italic", style.italic)?;
    d.set_item("underline", style.underline)?;
    d.set_item("strikethrough", style.strikethrough)?;
    d.set_item("font_family", &style.font_family)?;
    d.set_item("font_size", style.font_size)?;
    d.set_item("num_format", &style.num_format)?;
    d.set_item("fill_pattern", style.fill_pattern.map(|p| p.as_ooxml()))?;
    match &style.borders {
        Some(b) => d.set_item("borders", cell_borders_to_py(py, b)?)?,
        None => d.set_item("borders", py.None())?,
    }
    match &style.alignment {
        Some(a) => d.set_item("alignment", cell_alignment_to_py(py, a)?)?,
        None => d.set_item("alignment", py.None())?,
    }
    Ok(d)
}

fn cell_snapshot_to_py<'py>(py: Python<'py>, snap: &CellSnapshot) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("raw", &snap.raw)?;
    d.set_item("formula", &snap.formula)?;
    d.set_item("value", result_to_py(py, &snap.value)?)?;
    d.set_item("display", &snap.display)?;
    d.set_item("cell_type", snap.cell_type.as_str())?;
    match &snap.style {
        Some(s) => d.set_item("style", cell_style_to_py(py, s)?)?,
        None => d.set_item("style", py.None())?,
    }
    Ok(d)
}

fn cell_diff_to_py<'py>(py: Python<'py>, cell: &CellDiff) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("cell", cell.a1_ref())?;
    d.set_item("row", cell.row)?;
    d.set_item("col", cell.col)?;
    d.set_item("kind", cell_diff_kind_str(cell.kind))?;
    d.set_item("value_changed", cell.value_changed)?;
    d.set_item("formula_changed", cell.formula_changed)?;
    d.set_item("type_changed", cell.type_changed)?;
    d.set_item("style_changed", cell.style_changed)?;
    match &cell.before {
        Some(b) => d.set_item("before", cell_snapshot_to_py(py, b)?)?,
        None => d.set_item("before", py.None())?,
    }
    match &cell.after {
        Some(a) => d.set_item("after", cell_snapshot_to_py(py, a)?)?,
        None => d.set_item("after", py.None())?,
    }
    d.set_item(
        "style_changes",
        property_changes_to_py(py, &cell.style_changes)?,
    )?;
    Ok(d)
}

fn object_diff_to_py<'py, T, F>(
    py: Python<'py>,
    diff: &ObjectDiff<T>,
    convert: F,
) -> PyResult<Bound<'py, PyDict>>
where
    F: Fn(Python<'py>, &T) -> PyResult<Bound<'py, PyDict>>,
{
    let d = PyDict::new(py);
    d.set_item("name", &diff.name)?;
    d.set_item("kind", object_change_kind_str(diff.kind))?;
    match &diff.before {
        Some(b) => d.set_item("before", convert(py, b)?)?,
        None => d.set_item("before", py.None())?,
    }
    match &diff.after {
        Some(a) => d.set_item("after", convert(py, a)?)?,
        None => d.set_item("after", py.None())?,
    }
    d.set_item("changes", property_changes_to_py(py, &diff.changes)?)?;
    Ok(d)
}

fn object_diffs_to_py<'py, T, F>(
    py: Python<'py>,
    items: &[ObjectDiff<T>],
    convert: F,
) -> PyResult<Bound<'py, PyList>>
where
    F: Fn(Python<'py>, &T) -> PyResult<Bound<'py, PyDict>> + Copy,
{
    let list = PyList::empty(py);
    for item in items {
        list.append(object_diff_to_py(py, item, convert)?)?;
    }
    Ok(list)
}

fn defined_name_snapshot_to_py<'py>(
    py: Python<'py>,
    dn: &DefinedNameSnapshot,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &dn.name)?;
    d.set_item("formula", &dn.formula)?;
    d.set_item("scope_sheet", &dn.scope_sheet)?;
    d.set_item("hidden", dn.hidden)?;
    d.set_item("comment", &dn.comment)?;
    Ok(d)
}

fn table_snapshot_to_py<'py>(py: Python<'py>, t: &TableSnapshot) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &t.name)?;
    d.set_item("sheet", &t.sheet)?;
    d.set_item("start_row", t.start_row)?;
    d.set_item("start_col", t.start_col)?;
    d.set_item("end_row", t.end_row)?;
    d.set_item("end_col", t.end_col)?;
    d.set_item("has_header_row", t.has_header_row)?;
    d.set_item("has_totals_row", t.has_totals_row)?;
    d.set_item("has_insert_row", t.has_insert_row)?;
    d.set_item("columns", &t.columns)?;
    d.set_item("style_name", &t.style_name)?;
    Ok(d)
}

fn chart_snapshot_to_py<'py>(py: Python<'py>, c: &ChartSnapshot) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &c.name)?;
    d.set_item("chart_type", chart_type_str(&c.chart_type))?;
    d.set_item("data_range", &c.data_range)?;
    d.set_item("title", &c.title)?;
    d.set_item("xlabel", &c.xlabel)?;
    d.set_item("ylabel", &c.ylabel)?;
    d.set_item("show_legend", c.show_legend)?;
    d.set_item("anchor_row", c.anchor_row)?;
    d.set_item("anchor_col", c.anchor_col)?;
    Ok(d)
}

fn pivot_source_snapshot_to_py<'py>(
    py: Python<'py>,
    src: &PivotSourceSnapshot,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    match src {
        PivotSourceSnapshot::Table { name } => {
            d.set_item("kind", "table")?;
            d.set_item("name", name)?;
        }
        PivotSourceSnapshot::Range {
            sheet,
            start_row,
            start_col,
            end_row,
            end_col,
        } => {
            d.set_item("kind", "range")?;
            d.set_item("sheet", sheet)?;
            d.set_item("start_row", *start_row)?;
            d.set_item("start_col", *start_col)?;
            d.set_item("end_row", *end_row)?;
            d.set_item("end_col", *end_col)?;
        }
    }
    Ok(d)
}

fn pivot_field_to_py<'py>(py: Python<'py>, f: &PivotField) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("column", &f.column)?;
    d.set_item("subtotal", f.subtotal)?;
    Ok(d)
}

fn pivot_value_field_to_py<'py>(
    py: Python<'py>,
    f: &PivotValueField,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("column", &f.column)?;
    d.set_item("aggregation", pivot_agg_str(f.aggregation))?;
    d.set_item("custom_name", &f.custom_name)?;
    Ok(d)
}

fn pivot_filter_field_to_py<'py>(
    py: Python<'py>,
    f: &PivotFilterField,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("column", &f.column)?;
    d.set_item("selected_values", &f.selected_values)?;
    d.set_item("multiple_selection", f.multiple_selection)?;
    Ok(d)
}

fn pivot_snapshot_to_py<'py>(py: Python<'py>, p: &PivotSnapshot) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &p.name)?;
    d.set_item("source", pivot_source_snapshot_to_py(py, &p.source)?)?;
    d.set_item("dest_sheet", &p.dest_sheet)?;
    d.set_item("dest_row", p.dest_row)?;
    d.set_item("dest_col", p.dest_col)?;

    let row_fields = PyList::empty(py);
    for f in &p.row_fields {
        row_fields.append(pivot_field_to_py(py, f)?)?;
    }
    d.set_item("row_fields", row_fields)?;

    let col_fields = PyList::empty(py);
    for f in &p.col_fields {
        col_fields.append(pivot_field_to_py(py, f)?)?;
    }
    d.set_item("col_fields", col_fields)?;

    let value_fields = PyList::empty(py);
    for f in &p.value_fields {
        value_fields.append(pivot_value_field_to_py(py, f)?)?;
    }
    d.set_item("value_fields", value_fields)?;

    let filter_fields = PyList::empty(py);
    for f in &p.filter_fields {
        filter_fields.append(pivot_filter_field_to_py(py, f)?)?;
    }
    d.set_item("filter_fields", filter_fields)?;

    d.set_item("grand_totals_row", p.grand_totals_row)?;
    d.set_item("grand_totals_col", p.grand_totals_col)?;
    Ok(d)
}

fn merged_cell_range_to_py<'py>(
    py: Python<'py>,
    m: &MergedCellRange,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("start_row", m.start_row)?;
    d.set_item("start_col", m.start_col)?;
    d.set_item("end_row", m.end_row)?;
    d.set_item("end_col", m.end_col)?;
    Ok(d)
}

fn merged_cell_change_to_py<'py>(
    py: Python<'py>,
    change: &SetChange<MergedCellRange>,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("kind", set_change_kind_str(change.kind))?;
    d.set_item("item", merged_cell_range_to_py(py, &change.item)?)?;
    Ok(d)
}

fn cell_comment_to_py<'py>(py: Python<'py>, c: &CellComment) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("row", c.row)?;
    d.set_item("col", c.col)?;
    d.set_item("author", &c.author)?;
    d.set_item("text", &c.text)?;
    Ok(d)
}

fn cell_hyperlink_to_py<'py>(py: Python<'py>, h: &CellHyperlink) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("start_row", h.start_row)?;
    d.set_item("start_col", h.start_col)?;
    d.set_item("end_row", h.end_row)?;
    d.set_item("end_col", h.end_col)?;
    d.set_item("target", &h.target)?;
    d.set_item("location", &h.location)?;
    d.set_item("display", &h.display)?;
    d.set_item("tooltip", &h.tooltip)?;
    Ok(d)
}

fn data_validation_to_py<'py>(
    py: Python<'py>,
    dv: &DataValidationRule,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("sqref", &dv.sqref)?;
    d.set_item("kind", dv.kind.as_ooxml())?;
    d.set_item("operator", dv.operator.map(|o| o.as_ooxml()))?;
    d.set_item("allow_blank", dv.allow_blank)?;
    d.set_item("formula1", &dv.formula1)?;
    d.set_item("formula2", &dv.formula2)?;
    d.set_item("prompt_title", &dv.prompt_title)?;
    d.set_item("prompt", &dv.prompt)?;
    d.set_item("error_title", &dv.error_title)?;
    d.set_item("error", &dv.error)?;
    d.set_item("show_input_message", dv.show_input_message)?;
    d.set_item("show_error_message", dv.show_error_message)?;
    Ok(d)
}

fn conditional_format_to_py<'py>(
    py: Python<'py>,
    cf: &ConditionalFormatRule,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("sqref", &cf.sqref)?;
    d.set_item("rule_type", &cf.rule_type)?;
    d.set_item("operator", &cf.operator)?;
    d.set_item("priority", cf.priority)?;
    d.set_item("stop_if_true", cf.stop_if_true)?;
    d.set_item("formulas", &cf.formulas)?;
    match &cf.style {
        Some(s) => d.set_item("style", cell_style_to_py(py, s)?)?,
        None => d.set_item("style", py.None())?,
    }
    Ok(d)
}

fn axis_diff_to_py<'py>(py: Python<'py>, a: &AxisDiff) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("index", a.index)?;
    d.set_item("before_size", a.before_size)?;
    d.set_item("after_size", a.after_size)?;
    d.set_item("before_hidden", a.before_hidden)?;
    d.set_item("after_hidden", a.after_hidden)?;
    Ok(d)
}

fn text_diff_line_to_py<'py>(py: Python<'py>, line: &TextDiffLine) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("kind", text_diff_line_kind_str(line.kind))?;
    d.set_item("text", &line.text)?;
    Ok(d)
}

fn text_diff_hunk_to_py<'py>(py: Python<'py>, hunk: &TextDiffHunk) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("before_start", hunk.before_start)?;
    d.set_item("before_count", hunk.before_count)?;
    d.set_item("after_start", hunk.after_start)?;
    d.set_item("after_count", hunk.after_count)?;
    let lines = PyList::empty(py);
    for line in &hunk.lines {
        lines.append(text_diff_line_to_py(py, line)?)?;
    }
    d.set_item("lines", lines)?;
    Ok(d)
}

fn vba_module_diff_to_py<'py>(py: Python<'py>, m: &VbaModuleDiff) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &m.name)?;
    d.set_item("kind", object_change_kind_str(m.kind))?;
    d.set_item("before_kind", m.before_kind.map(vba_module_kind_str))?;
    d.set_item("after_kind", m.after_kind.map(vba_module_kind_str))?;
    d.set_item("before_bound_sheet", &m.before_bound_sheet)?;
    d.set_item("after_bound_sheet", &m.after_bound_sheet)?;
    let hunks = PyList::empty(py);
    for h in &m.source_hunks {
        hunks.append(text_diff_hunk_to_py(py, h)?)?;
    }
    d.set_item("source_hunks", hunks)?;
    Ok(d)
}

fn sheet_diff_to_py<'py>(py: Python<'py>, sheet: &SheetDiff) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("name", &sheet.name)?;
    d.set_item("before_name", &sheet.before_name)?;
    d.set_item("after_name", &sheet.after_name)?;
    d.set_item("status", sheet_diff_status_str(sheet.status))?;
    d.set_item("before_index", sheet.before_index)?;
    d.set_item("after_index", sheet.after_index)?;
    d.set_item("before_dimensions", sheet.before_dimensions)?;
    d.set_item("after_dimensions", sheet.after_dimensions)?;
    d.set_item(
        "metadata_changes",
        property_changes_to_py(py, &sheet.metadata_changes)?,
    )?;

    let cells = PyList::empty(py);
    for c in &sheet.cells {
        cells.append(cell_diff_to_py(py, c)?)?;
    }
    d.set_item("cells", cells)?;
    d.set_item("total_cell_changes", sheet.total_cell_changes)?;
    d.set_item("cells_truncated", sheet.cells_truncated)?;
    d.set_item(
        "tables",
        object_diffs_to_py(py, &sheet.tables, table_snapshot_to_py)?,
    )?;

    let merged = PyList::empty(py);
    for m in &sheet.merged_cells {
        merged.append(merged_cell_change_to_py(py, m)?)?;
    }
    d.set_item("merged_cells", merged)?;

    d.set_item(
        "comments",
        object_diffs_to_py(py, &sheet.comments, cell_comment_to_py)?,
    )?;
    d.set_item(
        "hyperlinks",
        object_diffs_to_py(py, &sheet.hyperlinks, cell_hyperlink_to_py)?,
    )?;
    d.set_item(
        "data_validations",
        object_diffs_to_py(py, &sheet.data_validations, data_validation_to_py)?,
    )?;
    d.set_item(
        "conditional_formats",
        object_diffs_to_py(py, &sheet.conditional_formats, conditional_format_to_py)?,
    )?;

    let rows = PyList::empty(py);
    for r in &sheet.row_changes {
        rows.append(axis_diff_to_py(py, r)?)?;
    }
    d.set_item("row_changes", rows)?;

    let cols = PyList::empty(py);
    for c in &sheet.col_changes {
        cols.append(axis_diff_to_py(py, c)?)?;
    }
    d.set_item("col_changes", cols)?;

    Ok(d)
}

fn summary_to_py<'py>(py: Python<'py>, s: &DiffSummary) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("sheets_added", s.sheets_added)?;
    d.set_item("sheets_removed", s.sheets_removed)?;
    d.set_item("sheets_modified", s.sheets_modified)?;
    d.set_item("sheets_reordered", s.sheets_reordered)?;
    d.set_item("cells_added", s.cells_added)?;
    d.set_item("cells_removed", s.cells_removed)?;
    d.set_item("cells_modified", s.cells_modified)?;
    d.set_item("cells_style_only", s.cells_style_only)?;
    d.set_item("total_cell_changes", s.total_cell_changes)?;
    d.set_item("tables_changed", s.tables_changed)?;
    d.set_item("charts_changed", s.charts_changed)?;
    d.set_item("pivot_tables_changed", s.pivot_tables_changed)?;
    d.set_item("defined_names_changed", s.defined_names_changed)?;
    d.set_item("comments_changed", s.comments_changed)?;
    d.set_item("hyperlinks_changed", s.hyperlinks_changed)?;
    d.set_item("data_validations_changed", s.data_validations_changed)?;
    d.set_item("conditional_formats_changed", s.conditional_formats_changed)?;
    d.set_item("vba_modules_changed", s.vba_modules_changed)?;
    d.set_item("total_object_changes", s.total_object_changes())?;
    d.set_item("layout_changes", s.layout_changes)?;
    d.set_item("property_changes", s.property_changes)?;
    Ok(d)
}

pub fn workbook_diff_to_py<'py>(
    py: Python<'py>,
    diff: &WorkbookDiff,
) -> PyResult<Bound<'py, PyDict>> {
    let d = PyDict::new(py);
    d.set_item("has_changes", diff.has_changes())?;
    d.set_item("summary", summary_to_py(py, &diff.summary())?)?;
    d.set_item(
        "workbook_properties",
        property_changes_to_py(py, &diff.workbook_properties)?,
    )?;

    let sheets = PyList::empty(py);
    for sheet in &diff.sheets {
        sheets.append(sheet_diff_to_py(py, sheet)?)?;
    }
    d.set_item("sheets", sheets)?;

    d.set_item(
        "defined_names",
        object_diffs_to_py(py, &diff.defined_names, defined_name_snapshot_to_py)?,
    )?;
    d.set_item(
        "charts",
        object_diffs_to_py(py, &diff.charts, chart_snapshot_to_py)?,
    )?;
    d.set_item(
        "pivot_tables",
        object_diffs_to_py(py, &diff.pivot_tables, pivot_snapshot_to_py)?,
    )?;

    let vba = PyList::empty(py);
    for m in &diff.vba_modules {
        vba.append(vba_module_diff_to_py(py, m)?)?;
    }
    d.set_item("vba_modules", vba)?;

    Ok(d)
}
