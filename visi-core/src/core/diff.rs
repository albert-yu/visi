use std::collections::{HashMap, HashSet};

use serde::{Deserialize, Serialize};

use crate::core::chart::{Chart, ChartType};
use crate::core::engine::{
    CellComment, CellHyperlink, CellRef, CellType, ConditionalFormatRule, DataValidationRule,
    MergedCellRange, ResultData, Sheet, SheetVisibility,
};
use crate::core::parser::col_idx_to_letters;
use crate::core::pivot::{PivotField, PivotFilterField, PivotSource, PivotTable, PivotValueField};
use crate::core::style::CellStyle;
use crate::core::table::ExcelTable;
use crate::core::vba::{VbaModule, VbaModuleKind};
use crate::core::workbook::{DefinedName, WorkbookManager};

#[doc = "Zero-based inclusive rectangular cell range used to restrict diffs."]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
pub struct CellRange {
    #[doc = "Topmost row index, 0-based."]
    pub start_row: usize,
    #[doc = "Leftmost column index, 0-based."]
    pub start_col: usize,
    #[doc = "Bottommost row index, 0-based inclusive."]
    pub end_row: usize,
    #[doc = "Rightmost column index, 0-based inclusive."]
    pub end_col: usize,
}

impl CellRange {
    #[doc = "Creates a normalized inclusive cell range."]
    pub fn new(start_row: usize, start_col: usize, end_row: usize, end_col: usize) -> Self {
        Self {
            start_row: start_row.min(end_row),
            start_col: start_col.min(end_col),
            end_row: start_row.max(end_row),
            end_col: start_col.max(end_col),
        }
    }
}

#[doc = "Configuration controlling how two workbooks or sheets are compared."]
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct DiffOptions {
    #[doc = "Optional list of sheet names (matched case-insensitively) to include."]
    #[serde(default)]
    pub sheets: Option<Vec<String>>,
    #[doc = "Optional explicit (before_sheet, after_sheet) pair for cross-sheet comparison."]
    #[serde(default)]
    pub sheet_pair: Option<(String, String)>,
    #[doc = "Optional cell range restricting cell comparisons."]
    #[serde(default)]
    pub range: Option<CellRange>,
    #[doc = "Compare evaluated cell values and types."]
    pub compare_values: bool,
    #[doc = "Compare formula source text."]
    pub compare_formulas: bool,
    #[doc = "Compare cell formatting styles."]
    pub compare_styles: bool,
    #[doc = "Compare row heights, column widths, hidden axes, merged cells, and freeze panes."]
    pub compare_layout: bool,
    #[doc = "Compare workbook and sheet objects (tables, charts, pivots, names, comments, hyperlinks, validations, conditional formats, VBA)."]
    pub compare_objects: bool,
    #[doc = "Optional absolute epsilon tolerance for numeric comparisons."]
    #[serde(default)]
    pub float_tolerance: Option<f64>,
    #[doc = "Compare text values case-insensitively."]
    pub ignore_case: bool,
    #[doc = "Trim leading and trailing whitespace when comparing text values."]
    pub ignore_whitespace: bool,
    #[doc = "Optional cap on detailed cell diffs recorded per sheet."]
    #[serde(default)]
    pub max_cell_diffs: Option<usize>,
}

impl Default for DiffOptions {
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

#[doc = "A single named attribute change between before and after states."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct PropertyChange {
    #[doc = "Name of the property that changed."]
    pub field: String,
    #[doc = "Formatted value before the change, if present."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before: Option<String>,
    #[doc = "Formatted value after the change, if present."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after: Option<String>,
}

#[doc = "Classification of a change to a named workbook or sheet object."]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum ObjectChangeKind {
    #[doc = "Object exists only in the after workbook."]
    Added,
    #[doc = "Object exists only in the before workbook."]
    Removed,
    #[doc = "Object exists in both workbooks with differing properties."]
    Modified,
}

fn option_none<T>() -> Option<T> {
    None
}

#[doc = "Diff record for a named workbook or sheet object."]
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(bound(deserialize = "T: Deserialize<'de>"))]
pub struct ObjectDiff<T> {
    #[doc = "Identifier or coordinate label for the object."]
    pub name: String,
    #[doc = "Whether the object was added, removed, or modified."]
    pub kind: ObjectChangeKind,
    #[doc = "Object snapshot before the change."]
    #[serde(default = "option_none", skip_serializing_if = "Option::is_none")]
    pub before: Option<T>,
    #[doc = "Object snapshot after the change."]
    #[serde(default = "option_none", skip_serializing_if = "Option::is_none")]
    pub after: Option<T>,
    #[doc = "Field-level property differences when modified."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub changes: Vec<PropertyChange>,
}

#[doc = "Classification of a set-membership change."]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum SetChangeKind {
    #[doc = "Item was added."]
    Added,
    #[doc = "Item was removed."]
    Removed,
}

#[doc = "A set-membership change for an unordered collection item."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct SetChange<T> {
    #[doc = "Whether the item was added or removed."]
    pub kind: SetChangeKind,
    #[doc = "The added or removed item."]
    pub item: T,
}

#[doc = "Row height or column width/visibility difference."]
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct AxisDiff {
    #[doc = "Zero-based row or column index."]
    pub index: usize,
    #[doc = "Custom height/width before the change."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_size: Option<f64>,
    #[doc = "Custom height/width after the change."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after_size: Option<f64>,
    #[doc = "Whether the row/column was hidden before the change."]
    pub before_hidden: bool,
    #[doc = "Whether the row/column is hidden after the change."]
    pub after_hidden: bool,
}

#[doc = "Classification of a single cell difference."]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum CellDiffKind {
    #[doc = "Cell was blank before and now has content."]
    Added,
    #[doc = "Cell had content before and is now blank."]
    Removed,
    #[doc = "Cell value, formula, or type changed."]
    Modified,
    #[doc = "Cell content was unchanged and only formatting changed."]
    StyleOnly,
}

#[doc = "Captured state of a single cell for diff reporting."]
#[derive(Debug, Clone, Serialize, Deserialize)]
pub struct CellSnapshot {
    #[doc = "Raw cell input string or formula."]
    pub raw: String,
    #[doc = "Formula text when the cell contains a formula."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub formula: Option<String>,
    #[doc = "Evaluated or cached result value."]
    pub value: ResultData,
    #[doc = "Formatted display string."]
    pub display: String,
    #[doc = "Intrinsic cell data type."]
    pub cell_type: CellType,
    #[doc = "Cell style when style comparison is enabled."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style: Option<CellStyle>,
}

impl PartialEq for CellSnapshot {
    fn eq(&self, other: &Self) -> bool {
        self.raw == other.raw
            && self.formula == other.formula
            && self.value.exact_eq(&other.value)
            && self.display == other.display
            && self.cell_type == other.cell_type
            && self.style == other.style
    }
}

#[doc = "Difference recorded for a single cell coordinate."]
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct CellDiff {
    #[doc = "Zero-based row index."]
    pub row: usize,
    #[doc = "Zero-based column index."]
    pub col: usize,
    #[doc = "High-level classification of the cell change."]
    pub kind: CellDiffKind,
    #[doc = "Whether the evaluated cell value changed."]
    pub value_changed: bool,
    #[doc = "Whether the formula source text changed."]
    pub formula_changed: bool,
    #[doc = "Whether the intrinsic cell data type changed."]
    pub type_changed: bool,
    #[doc = "Whether cell formatting attributes changed."]
    pub style_changed: bool,
    #[doc = "Cell snapshot before the change."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before: Option<CellSnapshot>,
    #[doc = "Cell snapshot after the change."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after: Option<CellSnapshot>,
    #[doc = "Field-level style attribute changes."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub style_changes: Vec<PropertyChange>,
}

impl CellDiff {
    #[doc = "Returns the 1-based A1 coordinate string for this cell."]
    pub fn a1_ref(&self) -> String {
        format!("{}{}", col_idx_to_letters(self.col), self.row + 1)
    }
}

#[doc = "Normalized defined name snapshot with resolved sheet scope name."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct DefinedNameSnapshot {
    #[doc = "Defined name identifier."]
    pub name: String,
    #[doc = "Formula or reference expression."]
    pub formula: String,
    #[doc = "Owning sheet name for sheet-scoped names, or None for workbook scope."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub scope_sheet: Option<String>,
    #[doc = "Whether the defined name is hidden."]
    pub hidden: bool,
    #[doc = "Optional comment attached to the defined name."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub comment: Option<String>,
}

#[doc = "Normalized Excel Table snapshot excluding ephemeral internal IDs."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TableSnapshot {
    #[doc = "Table name."]
    pub name: String,
    #[doc = "Worksheet name containing the table."]
    pub sheet: String,
    #[doc = "Topmost row, 0-based."]
    pub start_row: usize,
    #[doc = "Leftmost column, 0-based."]
    pub start_col: usize,
    #[doc = "Bottommost row, 0-based inclusive."]
    pub end_row: usize,
    #[doc = "Rightmost column, 0-based inclusive."]
    pub end_col: usize,
    #[doc = "Whether the first row is a header row."]
    pub has_header_row: bool,
    #[doc = "Whether the last row is a totals row."]
    pub has_totals_row: bool,
    #[doc = "Whether the table is on its insert-row placeholder."]
    pub has_insert_row: bool,
    #[doc = "Column header names."]
    pub columns: Vec<String>,
    #[doc = "Optional table visual style theme name."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub style_name: Option<String>,
}

#[doc = "Normalized chart snapshot excluding ephemeral internal IDs."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct ChartSnapshot {
    #[doc = "Chart display name."]
    pub name: String,
    #[doc = "Chart type."]
    pub chart_type: ChartType,
    #[doc = "Source range in A1 notation."]
    pub data_range: String,
    #[doc = "Optional chart title."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub title: Option<String>,
    #[doc = "Optional X-axis label."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub xlabel: Option<String>,
    #[doc = "Optional Y-axis label."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub ylabel: Option<String>,
    #[doc = "Whether the legend is displayed."]
    pub show_legend: bool,
    #[doc = "Anchor row, 0-based."]
    pub anchor_row: usize,
    #[doc = "Anchor column, 0-based."]
    pub anchor_col: usize,
}

#[doc = "Normalized pivot table data source with resolved sheet name."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "snake_case")]
pub enum PivotSourceSnapshot {
    #[doc = "Pivot source backed by an Excel Table."]
    Table {
        #[doc = "Name of the backing Excel Table."]
        name: String,
    },
    #[doc = "Pivot source backed by a worksheet range."]
    Range {
        #[doc = "Resolved sheet name containing the range."]
        #[serde(default, skip_serializing_if = "Option::is_none")]
        sheet: Option<String>,
        #[doc = "Topmost row, 0-based."]
        start_row: usize,
        #[doc = "Leftmost column, 0-based."]
        start_col: usize,
        #[doc = "Bottommost row, 0-based inclusive."]
        end_row: usize,
        #[doc = "Rightmost column, 0-based inclusive."]
        end_col: usize,
    },
}

#[doc = "Normalized pivot table snapshot excluding ephemeral internal IDs."]
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct PivotSnapshot {
    #[doc = "Pivot table display name."]
    pub name: String,
    #[doc = "Normalized data source."]
    pub source: PivotSourceSnapshot,
    #[doc = "Resolved destination worksheet name."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub dest_sheet: Option<String>,
    #[doc = "Destination top-left row, 0-based."]
    pub dest_row: usize,
    #[doc = "Destination top-left column, 0-based."]
    pub dest_col: usize,
    #[doc = "Row grouping fields."]
    pub row_fields: Vec<PivotField>,
    #[doc = "Column grouping fields."]
    pub col_fields: Vec<PivotField>,
    #[doc = "Value aggregation fields."]
    pub value_fields: Vec<PivotValueField>,
    #[doc = "Report filter fields."]
    pub filter_fields: Vec<PivotFilterField>,
    #[doc = "Whether row grand totals are enabled."]
    pub grand_totals_row: bool,
    #[doc = "Whether column grand totals are enabled."]
    pub grand_totals_col: bool,
}

#[doc = "Line classification within a unified text diff hunk."]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum TextDiffLineKind {
    #[doc = "Unchanged context line."]
    Context,
    #[doc = "Line present only in the after text."]
    Added,
    #[doc = "Line present only in the before text."]
    Removed,
}

#[doc = "Single line within a unified text diff hunk."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TextDiffLine {
    #[doc = "Whether this line is context, added, or removed."]
    pub kind: TextDiffLineKind,
    #[doc = "Line content without trailing newline."]
    pub text: String,
}

#[doc = "Unified diff hunk for multi-line source text such as VBA modules."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct TextDiffHunk {
    #[doc = "1-based starting line in the before text."]
    pub before_start: usize,
    #[doc = "Number of before lines covered by this hunk."]
    pub before_count: usize,
    #[doc = "1-based starting line in the after text."]
    pub after_start: usize,
    #[doc = "Number of after lines covered by this hunk."]
    pub after_count: usize,
    #[doc = "Lines in this hunk."]
    pub lines: Vec<TextDiffLine>,
}

#[doc = "Diff record for a VBA module."]
#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct VbaModuleDiff {
    #[doc = "VBA module name."]
    pub name: String,
    #[doc = "Whether the module was added, removed, or modified."]
    pub kind: ObjectChangeKind,
    #[doc = "Module kind before the change."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_kind: Option<VbaModuleKind>,
    #[doc = "Module kind after the change."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after_kind: Option<VbaModuleKind>,
    #[doc = "Bound worksheet name before the change for document modules."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_bound_sheet: Option<String>,
    #[doc = "Bound worksheet name after the change for document modules."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after_bound_sheet: Option<String>,
    #[doc = "Unified source diff hunks."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub source_hunks: Vec<TextDiffHunk>,
}

#[doc = "Lifecycle status of a worksheet in a workbook diff."]
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, Serialize, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum SheetDiffStatus {
    #[doc = "Sheet exists only in the after workbook."]
    Added,
    #[doc = "Sheet exists only in the before workbook."]
    Removed,
    #[doc = "Sheet exists in both workbooks and has cell, metadata, layout, or object changes."]
    Modified,
    #[doc = "Sheet content is identical but its relative tab position moved."]
    Reordered,
}

#[doc = "Structured diff for a single worksheet."]
#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
pub struct SheetDiff {
    #[doc = "Primary sheet display name."]
    pub name: String,
    #[doc = "Sheet name in the before workbook, if present."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_name: Option<String>,
    #[doc = "Sheet name in the after workbook, if present."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after_name: Option<String>,
    #[doc = "Status of the sheet in the diff."]
    pub status: SheetDiffStatus,
    #[doc = "Zero-based sheet index in the before workbook."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_index: Option<usize>,
    #[doc = "Zero-based sheet index in the after workbook."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after_index: Option<usize>,
    #[doc = "Used (rows, cols) dimensions in the before workbook."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub before_dimensions: Option<(usize, usize)>,
    #[doc = "Used (rows, cols) dimensions in the after workbook."]
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub after_dimensions: Option<(usize, usize)>,
    #[doc = "Worksheet metadata differences (name casing, visibility, freeze pane, date1904)."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub metadata_changes: Vec<PropertyChange>,
    #[doc = "Cell-level differences in row-major order."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub cells: Vec<CellDiff>,
    #[doc = "Total number of changed cells on this sheet, even when truncated."]
    pub total_cell_changes: usize,
    #[doc = "Whether the cell list was truncated by DiffOptions::max_cell_diffs."]
    pub cells_truncated: bool,
    #[doc = "Excel Table differences on this sheet."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub tables: Vec<ObjectDiff<TableSnapshot>>,
    #[doc = "Merged cell range additions and removals."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub merged_cells: Vec<SetChange<MergedCellRange>>,
    #[doc = "Cell comment differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub comments: Vec<ObjectDiff<CellComment>>,
    #[doc = "Worksheet hyperlink differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub hyperlinks: Vec<ObjectDiff<CellHyperlink>>,
    #[doc = "Data validation rule differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub data_validations: Vec<ObjectDiff<DataValidationRule>>,
    #[doc = "Conditional formatting rule differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub conditional_formats: Vec<ObjectDiff<ConditionalFormatRule>>,
    #[doc = "Row height and visibility differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub row_changes: Vec<AxisDiff>,
    #[doc = "Column width and visibility differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub col_changes: Vec<AxisDiff>,
}

impl SheetDiff {
    #[doc = "Returns whether this sheet entry represents any difference."]
    pub fn has_changes(&self) -> bool {
        matches!(
            self.status,
            SheetDiffStatus::Added | SheetDiffStatus::Removed | SheetDiffStatus::Reordered
        ) || self.has_content_changes()
    }

    fn has_content_changes(&self) -> bool {
        !self.metadata_changes.is_empty()
            || self.total_cell_changes > 0
            || !self.tables.is_empty()
            || !self.merged_cells.is_empty()
            || !self.comments.is_empty()
            || !self.hyperlinks.is_empty()
            || !self.data_validations.is_empty()
            || !self.conditional_formats.is_empty()
            || !self.row_changes.is_empty()
            || !self.col_changes.is_empty()
    }
}

#[doc = "Aggregate counts across a WorkbookDiff."]
#[derive(Debug, Clone, Default, PartialEq, Eq, Serialize, Deserialize)]
pub struct DiffSummary {
    #[doc = "Number of worksheets added."]
    pub sheets_added: usize,
    #[doc = "Number of worksheets removed."]
    pub sheets_removed: usize,
    #[doc = "Number of worksheets with content, metadata, or object changes."]
    pub sheets_modified: usize,
    #[doc = "Number of worksheets moved without content changes."]
    pub sheets_reordered: usize,
    #[doc = "Number of added cells across modified sheets."]
    pub cells_added: usize,
    #[doc = "Number of removed cells across modified sheets."]
    pub cells_removed: usize,
    #[doc = "Number of modified cells across modified sheets."]
    pub cells_modified: usize,
    #[doc = "Number of style-only cell changes across modified sheets."]
    pub cells_style_only: usize,
    #[doc = "Total cell changes including any truncated entries."]
    pub total_cell_changes: usize,
    #[doc = "Number of table changes."]
    pub tables_changed: usize,
    #[doc = "Number of chart changes."]
    pub charts_changed: usize,
    #[doc = "Number of pivot table changes."]
    pub pivot_tables_changed: usize,
    #[doc = "Number of defined name changes."]
    pub defined_names_changed: usize,
    #[doc = "Number of comment changes."]
    pub comments_changed: usize,
    #[doc = "Number of hyperlink changes."]
    pub hyperlinks_changed: usize,
    #[doc = "Number of data validation changes."]
    pub data_validations_changed: usize,
    #[doc = "Number of conditional formatting changes."]
    pub conditional_formats_changed: usize,
    #[doc = "Number of VBA module changes."]
    pub vba_modules_changed: usize,
    #[doc = "Number of layout changes (merged cells, row/column dimensions/visibility)."]
    pub layout_changes: usize,
    #[doc = "Number of workbook and sheet metadata property changes."]
    pub property_changes: usize,
}

impl DiffSummary {
    #[doc = "Returns the total number of changed workbook and sheet objects."]
    pub fn total_object_changes(&self) -> usize {
        self.tables_changed
            + self.charts_changed
            + self.pivot_tables_changed
            + self.defined_names_changed
            + self.comments_changed
            + self.hyperlinks_changed
            + self.data_validations_changed
            + self.conditional_formats_changed
            + self.vba_modules_changed
    }
}

#[doc = "Complete structured difference between two workbooks."]
#[derive(Debug, Clone, Default, PartialEq, Serialize, Deserialize)]
pub struct WorkbookDiff {
    #[doc = "Workbook-level property changes such as date1904."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub workbook_properties: Vec<PropertyChange>,
    #[doc = "Per-sheet diff entries for added, removed, modified, or reordered sheets."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub sheets: Vec<SheetDiff>,
    #[doc = "Defined name differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub defined_names: Vec<ObjectDiff<DefinedNameSnapshot>>,
    #[doc = "Chart differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub charts: Vec<ObjectDiff<ChartSnapshot>>,
    #[doc = "Pivot table differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub pivot_tables: Vec<ObjectDiff<PivotSnapshot>>,
    #[doc = "VBA module differences."]
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub vba_modules: Vec<VbaModuleDiff>,
}

impl WorkbookDiff {
    #[doc = "Returns whether any difference was found between the two workbooks."]
    pub fn has_changes(&self) -> bool {
        !self.workbook_properties.is_empty()
            || !self.sheets.is_empty()
            || !self.defined_names.is_empty()
            || !self.charts.is_empty()
            || !self.pivot_tables.is_empty()
            || !self.vba_modules.is_empty()
    }

    #[doc = "Computes aggregate change counts across the workbook diff."]
    pub fn summary(&self) -> DiffSummary {
        let mut s = DiffSummary {
            charts_changed: self.charts.len(),
            pivot_tables_changed: self.pivot_tables.len(),
            defined_names_changed: self.defined_names.len(),
            vba_modules_changed: self.vba_modules.len(),
            property_changes: self.workbook_properties.len(),
            ..Default::default()
        };

        for sheet in &self.sheets {
            match sheet.status {
                SheetDiffStatus::Added => s.sheets_added += 1,
                SheetDiffStatus::Removed => s.sheets_removed += 1,
                SheetDiffStatus::Modified => s.sheets_modified += 1,
                SheetDiffStatus::Reordered => s.sheets_reordered += 1,
            }
            s.total_cell_changes += sheet.total_cell_changes;
            for cell in &sheet.cells {
                match cell.kind {
                    CellDiffKind::Added => s.cells_added += 1,
                    CellDiffKind::Removed => s.cells_removed += 1,
                    CellDiffKind::Modified => s.cells_modified += 1,
                    CellDiffKind::StyleOnly => s.cells_style_only += 1,
                }
            }
            s.tables_changed += sheet.tables.len();
            s.comments_changed += sheet.comments.len();
            s.hyperlinks_changed += sheet.hyperlinks.len();
            s.data_validations_changed += sheet.data_validations.len();
            s.conditional_formats_changed += sheet.conditional_formats.len();
            s.layout_changes +=
                sheet.merged_cells.len() + sheet.row_changes.len() + sheet.col_changes.len();
            s.property_changes += sheet.metadata_changes.len();
        }

        s
    }
}

#[doc = "Computes a structured diff between two workbooks."]
pub fn diff_workbooks(
    before: &WorkbookManager,
    after: &WorkbookManager,
    options: &DiffOptions,
) -> WorkbookDiff {
    if let Some((ref before_name, ref after_name)) = options.sheet_pair {
        return diff_sheet_pair(before, after, before_name, after_name, options);
    }

    let mut diff = WorkbookDiff::default();
    let sheet_scoped = options.sheets.is_some();

    if !sheet_scoped && before.date1904 != after.date1904 {
        diff.workbook_properties.push(PropertyChange {
            field: "date1904".to_string(),
            before: Some(before.date1904.to_string()),
            after: Some(after.date1904.to_string()),
        });
    }

    let sheet_filter: Option<HashSet<String>> = options
        .sheets
        .as_ref()
        .map(|list| list.iter().map(|s| s.to_ascii_lowercase()).collect());

    let matches_filter = |name: &str| -> bool {
        match &sheet_filter {
            Some(set) => set.contains(&name.to_ascii_lowercase()),
            None => true,
        }
    };

    let mut after_by_lower: HashMap<String, usize> = HashMap::new();
    for (idx, sheet) in after.sheets.iter().enumerate() {
        after_by_lower
            .entry(sheet.name.to_ascii_lowercase())
            .or_insert(idx);
    }

    let mut surviving_after_indices: Vec<(usize, usize)> = Vec::new();
    let mut matched_after: HashSet<usize> = HashSet::new();

    for (b_idx, b_sheet) in before.sheets.iter().enumerate() {
        if !matches_filter(&b_sheet.name) {
            continue;
        }
        let key = b_sheet.name.to_ascii_lowercase();
        if let Some(&a_idx) = after_by_lower.get(&key) {
            surviving_after_indices.push((b_idx, a_idx));
            matched_after.insert(a_idx);
        }
    }

    let in_lis = compute_lis_positions(&surviving_after_indices);
    let mut reordered_before: HashSet<usize> = HashSet::new();
    if !sheet_scoped {
        for (pos, &(b_idx, _)) in surviving_after_indices.iter().enumerate() {
            if !in_lis.contains(&pos) {
                reordered_before.insert(b_idx);
            }
        }
    }

    for (b_idx, b_sheet) in before.sheets.iter().enumerate() {
        if !matches_filter(&b_sheet.name) {
            continue;
        }
        let key = b_sheet.name.to_ascii_lowercase();
        if let Some(&a_idx) = after_by_lower.get(&key) {
            let a_sheet = &after.sheets[a_idx];
            let mut sheet_diff =
                diff_sheets_inner(b_sheet, a_sheet, Some(b_idx), Some(a_idx), options, true);
            let is_reordered = reordered_before.contains(&b_idx);
            if sheet_diff.has_content_changes() {
                sheet_diff.status = SheetDiffStatus::Modified;
                diff.sheets.push(sheet_diff);
            } else if is_reordered {
                sheet_diff.status = SheetDiffStatus::Reordered;
                diff.sheets.push(sheet_diff);
            }
        } else {
            let dims = effective_dimensions(b_sheet);
            diff.sheets.push(SheetDiff {
                name: b_sheet.name.clone(),
                before_name: Some(b_sheet.name.clone()),
                after_name: None,
                status: SheetDiffStatus::Removed,
                before_index: Some(b_idx),
                after_index: None,
                before_dimensions: Some(dims),
                after_dimensions: None,
                metadata_changes: Vec::new(),
                cells: Vec::new(),
                total_cell_changes: 0,
                cells_truncated: false,
                tables: Vec::new(),
                merged_cells: Vec::new(),
                comments: Vec::new(),
                hyperlinks: Vec::new(),
                data_validations: Vec::new(),
                conditional_formats: Vec::new(),
                row_changes: Vec::new(),
                col_changes: Vec::new(),
            });
        }
    }

    for (a_idx, a_sheet) in after.sheets.iter().enumerate() {
        if matched_after.contains(&a_idx) || !matches_filter(&a_sheet.name) {
            continue;
        }
        let dims = effective_dimensions(a_sheet);
        diff.sheets.push(SheetDiff {
            name: a_sheet.name.clone(),
            before_name: None,
            after_name: Some(a_sheet.name.clone()),
            status: SheetDiffStatus::Added,
            before_index: None,
            after_index: Some(a_idx),
            before_dimensions: None,
            after_dimensions: Some(dims),
            metadata_changes: Vec::new(),
            cells: Vec::new(),
            total_cell_changes: 0,
            cells_truncated: false,
            tables: Vec::new(),
            merged_cells: Vec::new(),
            comments: Vec::new(),
            hyperlinks: Vec::new(),
            data_validations: Vec::new(),
            conditional_formats: Vec::new(),
            row_changes: Vec::new(),
            col_changes: Vec::new(),
        });
    }

    if options.compare_objects && !sheet_scoped {
        diff.defined_names = diff_defined_names(before, after);
        diff.charts = diff_charts(&before.charts, &after.charts);
        diff.pivot_tables = diff_pivots(before, after);
        diff.vba_modules = diff_vba_projects(before, after);
    }

    diff
}

#[doc = "Computes a structured diff between two individual worksheets."]
pub fn diff_sheets(before: &Sheet, after: &Sheet, options: &DiffOptions) -> SheetDiff {
    diff_sheets_inner(before, after, None, None, options, false)
}

fn diff_sheet_pair(
    before: &WorkbookManager,
    after: &WorkbookManager,
    before_name: &str,
    after_name: &str,
    options: &DiffOptions,
) -> WorkbookDiff {
    let mut diff = WorkbookDiff::default();
    let b_found = before
        .sheets
        .iter()
        .enumerate()
        .find(|(_, s)| s.name.eq_ignore_ascii_case(before_name));
    let a_found = after
        .sheets
        .iter()
        .enumerate()
        .find(|(_, s)| s.name.eq_ignore_ascii_case(after_name));

    match (b_found, a_found) {
        (Some((b_idx, b_sheet)), Some((a_idx, a_sheet))) => {
            let mut sheet_diff =
                diff_sheets_inner(b_sheet, a_sheet, Some(b_idx), Some(a_idx), options, false);
            sheet_diff.name = if b_sheet.name == a_sheet.name {
                b_sheet.name.clone()
            } else {
                format!("{} -> {}", b_sheet.name, a_sheet.name)
            };
            if sheet_diff.has_content_changes() {
                sheet_diff.status = SheetDiffStatus::Modified;
                diff.sheets.push(sheet_diff);
            }
        }
        (Some((b_idx, b_sheet)), None) => {
            let dims = effective_dimensions(b_sheet);
            diff.sheets.push(SheetDiff {
                name: b_sheet.name.clone(),
                before_name: Some(b_sheet.name.clone()),
                after_name: None,
                status: SheetDiffStatus::Removed,
                before_index: Some(b_idx),
                after_index: None,
                before_dimensions: Some(dims),
                after_dimensions: None,
                metadata_changes: Vec::new(),
                cells: Vec::new(),
                total_cell_changes: 0,
                cells_truncated: false,
                tables: Vec::new(),
                merged_cells: Vec::new(),
                comments: Vec::new(),
                hyperlinks: Vec::new(),
                data_validations: Vec::new(),
                conditional_formats: Vec::new(),
                row_changes: Vec::new(),
                col_changes: Vec::new(),
            });
        }
        (None, Some((a_idx, a_sheet))) => {
            let dims = effective_dimensions(a_sheet);
            diff.sheets.push(SheetDiff {
                name: a_sheet.name.clone(),
                before_name: None,
                after_name: Some(a_sheet.name.clone()),
                status: SheetDiffStatus::Added,
                before_index: None,
                after_index: Some(a_idx),
                before_dimensions: None,
                after_dimensions: Some(dims),
                metadata_changes: Vec::new(),
                cells: Vec::new(),
                total_cell_changes: 0,
                cells_truncated: false,
                tables: Vec::new(),
                merged_cells: Vec::new(),
                comments: Vec::new(),
                hyperlinks: Vec::new(),
                data_validations: Vec::new(),
                conditional_formats: Vec::new(),
                row_changes: Vec::new(),
                col_changes: Vec::new(),
            });
        }
        (None, None) => {}
    }

    diff
}

fn diff_sheets_inner(
    before: &Sheet,
    after: &Sheet,
    before_index: Option<usize>,
    after_index: Option<usize>,
    options: &DiffOptions,
    check_name_casing: bool,
) -> SheetDiff {
    let mut metadata_changes = Vec::new();

    if check_name_casing && before.name != after.name {
        metadata_changes.push(PropertyChange {
            field: "name".to_string(),
            before: Some(before.name.clone()),
            after: Some(after.name.clone()),
        });
    }
    if before.visibility != after.visibility {
        metadata_changes.push(PropertyChange {
            field: "visibility".to_string(),
            before: Some(format_visibility(before.visibility).to_string()),
            after: Some(format_visibility(after.visibility).to_string()),
        });
    }
    if before.date1904 != after.date1904 {
        metadata_changes.push(PropertyChange {
            field: "date1904".to_string(),
            before: Some(before.date1904.to_string()),
            after: Some(after.date1904.to_string()),
        });
    }
    if options.compare_layout && before.freeze_pane != after.freeze_pane {
        metadata_changes.push(PropertyChange {
            field: "freeze_pane".to_string(),
            before: before
                .freeze_pane
                .map(|fp| format!("rows={}, cols={}", fp.rows, fp.cols)),
            after: after
                .freeze_pane
                .map(|fp| format!("rows={}, cols={}", fp.rows, fp.cols)),
        });
    }

    let before_dims = effective_dimensions(before);
    let after_dims = effective_dimensions(after);

    let (cells, total_cell_changes, cells_truncated) = diff_cells(before, after, options);

    let (tables, comments, hyperlinks, data_validations, conditional_formats) =
        if options.compare_objects {
            (
                diff_tables(&before.name, &before.tables, &after.name, &after.tables),
                diff_comments(&before.comments, &after.comments),
                diff_hyperlinks(&before.hyperlinks, &after.hyperlinks),
                diff_data_validations(&before.data_validations, &after.data_validations),
                diff_conditional_formats(&before.conditional_formats, &after.conditional_formats),
            )
        } else {
            (Vec::new(), Vec::new(), Vec::new(), Vec::new(), Vec::new())
        };

    let (merged_cells, row_changes, col_changes) = if options.compare_layout {
        (
            diff_merged_cells(&before.merged_cells, &after.merged_cells),
            diff_rows(before, after, options),
            diff_cols(before, after, options),
        )
    } else {
        (Vec::new(), Vec::new(), Vec::new())
    };

    SheetDiff {
        name: after.name.clone(),
        before_name: Some(before.name.clone()),
        after_name: Some(after.name.clone()),
        status: SheetDiffStatus::Modified,
        before_index,
        after_index,
        before_dimensions: Some(before_dims),
        after_dimensions: Some(after_dims),
        metadata_changes,
        cells,
        total_cell_changes,
        cells_truncated,
        tables,
        merged_cells,
        comments,
        hyperlinks,
        data_validations,
        conditional_formats,
        row_changes,
        col_changes,
    }
}

fn effective_dimensions(sheet: &Sheet) -> (usize, usize) {
    let mut max_row = 0usize;
    let mut max_col = 0usize;
    for (c, col) in sheet.columns().iter().enumerate() {
        for r in 0..col.len() {
            let src = col.src(r).unwrap_or("");
            let val = col.value(r).unwrap_or(ResultData::None);
            let ct = col.cell_type(r).unwrap_or(CellType::Empty);
            let has_data =
                !src.is_empty() || !matches!(val, ResultData::None) || ct != CellType::Empty;
            if has_data {
                if r + 1 > max_row {
                    max_row = r + 1;
                }
                if c + 1 > max_col {
                    max_col = c + 1;
                }
            }
        }
    }
    (max_row, max_col)
}

fn diff_cells(
    before: &Sheet,
    after: &Sheet,
    options: &DiffOptions,
) -> (Vec<CellDiff>, usize, bool) {
    let max_rows = before.row_count().max(after.row_count());
    let max_cols = before.col_count().max(after.col_count());

    let (start_row, start_col, end_row_excl, end_col_excl) = match options.range {
        Some(range) => (
            range.start_row,
            range.start_col,
            (range.end_row + 1).min(max_rows.max(range.end_row + 1)),
            (range.end_col + 1).min(max_cols.max(range.end_col + 1)),
        ),
        None => (0, 0, max_rows, max_cols),
    };

    let bound_rows = end_row_excl.min(max_rows);
    let bound_cols = end_col_excl.min(max_cols);

    let mut diffs = Vec::new();
    let mut total_changes = 0usize;
    let mut truncated = false;

    for row in start_row..bound_rows {
        for col in start_col..bound_cols {
            if let Some(cell_diff) = compare_cell(before, after, row, col, options) {
                total_changes += 1;
                if let Some(limit) = options.max_cell_diffs {
                    if diffs.len() < limit {
                        diffs.push(cell_diff);
                    } else {
                        truncated = true;
                    }
                } else {
                    diffs.push(cell_diff);
                }
            }
        }
    }

    (diffs, total_changes, truncated)
}

fn compare_cell(
    before: &Sheet,
    after: &Sheet,
    row: usize,
    col: usize,
    options: &DiffOptions,
) -> Option<CellDiff> {
    let b_col = before.columns().get(col);
    let a_col = after.columns().get(col);

    let b_raw = b_col.and_then(|c| c.src(row)).unwrap_or("");
    let a_raw = a_col.and_then(|c| c.src(row)).unwrap_or("");

    let b_val = b_col.and_then(|c| c.value(row)).unwrap_or(ResultData::None);
    let a_val = a_col.and_then(|c| c.value(row)).unwrap_or(ResultData::None);

    let b_type = b_col
        .and_then(|c| c.cell_type(row))
        .unwrap_or(CellType::Empty);
    let a_type = a_col
        .and_then(|c| c.cell_type(row))
        .unwrap_or(CellType::Empty);

    let b_style = if options.compare_styles {
        before.get_cell_style(row, col).filter(|s| !s.is_empty())
    } else {
        None
    };
    let a_style = if options.compare_styles {
        after.get_cell_style(row, col).filter(|s| !s.is_empty())
    } else {
        None
    };

    let b_data_empty =
        b_raw.is_empty() && matches!(b_val, ResultData::None) && b_type == CellType::Empty;
    let a_data_empty =
        a_raw.is_empty() && matches!(a_val, ResultData::None) && a_type == CellType::Empty;

    if b_data_empty && a_data_empty && b_style.is_none() && a_style.is_none() {
        return None;
    }

    let style_changes = if options.compare_styles {
        diff_cell_styles(b_style, a_style, options)
    } else {
        Vec::new()
    };
    let style_changed = !style_changes.is_empty();

    if b_data_empty && a_data_empty {
        if !style_changed {
            return None;
        }
        let cell_ref = CellRef::new(row, col);
        return Some(CellDiff {
            row,
            col,
            kind: CellDiffKind::StyleOnly,
            value_changed: false,
            formula_changed: false,
            type_changed: false,
            style_changed: true,
            before: b_style
                .map(|_| build_snapshot(before, &cell_ref, b_raw, b_val, b_type, b_style)),
            after: a_style.map(|_| build_snapshot(after, &cell_ref, a_raw, a_val, a_type, a_style)),
            style_changes,
        });
    }

    if b_data_empty {
        let cell_ref = CellRef::new(row, col);
        let a_formula = a_raw.starts_with('=');
        return Some(CellDiff {
            row,
            col,
            kind: CellDiffKind::Added,
            value_changed: options.compare_values,
            formula_changed: options.compare_formulas && a_formula,
            type_changed: options.compare_values && a_type != CellType::Empty,
            style_changed,
            before: b_style
                .map(|_| build_snapshot(before, &cell_ref, b_raw, b_val, b_type, b_style)),
            after: Some(build_snapshot(
                after, &cell_ref, a_raw, a_val, a_type, a_style,
            )),
            style_changes,
        });
    }

    if a_data_empty {
        let cell_ref = CellRef::new(row, col);
        let b_formula = b_raw.starts_with('=');
        return Some(CellDiff {
            row,
            col,
            kind: CellDiffKind::Removed,
            value_changed: options.compare_values,
            formula_changed: options.compare_formulas && b_formula,
            type_changed: options.compare_values && b_type != CellType::Empty,
            style_changed,
            before: Some(build_snapshot(
                before, &cell_ref, b_raw, b_val, b_type, b_style,
            )),
            after: a_style.map(|_| build_snapshot(after, &cell_ref, a_raw, a_val, a_type, a_style)),
            style_changes,
        });
    }

    let b_formula = b_raw.starts_with('=').then_some(b_raw);
    let a_formula = a_raw.starts_with('=').then_some(a_raw);

    let formula_changed = if !options.compare_formulas {
        false
    } else if b_formula.is_some() || a_formula.is_some() {
        b_formula != a_formula
    } else if !options.compare_values {
        !strings_equal(b_raw, a_raw, options)
    } else {
        false
    };

    let value_changed = if !options.compare_values {
        false
    } else {
        !cell_values_equal(&b_val, &a_val, b_raw, a_raw, options)
    };

    let type_changed = if !options.compare_values {
        false
    } else {
        !cell_types_equivalent(b_type, a_type)
    };

    if !formula_changed && !value_changed && !type_changed && !style_changed {
        return None;
    }

    let kind = if formula_changed || value_changed || type_changed {
        CellDiffKind::Modified
    } else {
        CellDiffKind::StyleOnly
    };

    let cell_ref = CellRef::new(row, col);
    Some(CellDiff {
        row,
        col,
        kind,
        value_changed,
        formula_changed,
        type_changed,
        style_changed,
        before: Some(build_snapshot(
            before, &cell_ref, b_raw, b_val, b_type, b_style,
        )),
        after: Some(build_snapshot(
            after, &cell_ref, a_raw, a_val, a_type, a_style,
        )),
        style_changes,
    })
}

fn build_snapshot(
    sheet: &Sheet,
    cell_ref: &CellRef,
    raw: &str,
    value: ResultData,
    cell_type: CellType,
    style: Option<&CellStyle>,
) -> CellSnapshot {
    let display_str = sheet.get_display_string(cell_ref);
    let display = if display_str.is_empty() && !raw.is_empty() && !raw.starts_with('=') {
        raw.to_string()
    } else {
        display_str
    };
    CellSnapshot {
        raw: raw.to_string(),
        formula: raw.starts_with('=').then(|| raw.to_string()),
        value,
        display,
        cell_type,
        style: style.cloned(),
    }
}

fn cell_types_equivalent(a: CellType, b: CellType) -> bool {
    a == b
        || matches!(
            (a, b),
            (CellType::Int, CellType::Float) | (CellType::Float, CellType::Int)
        )
}

fn floats_equal(a: f64, b: f64, tolerance: Option<f64>) -> bool {
    if a.is_nan() && b.is_nan() {
        return true;
    }
    if a == b {
        return true;
    }
    if let Some(eps) = tolerance
        && a.is_finite()
        && b.is_finite()
    {
        return (a - b).abs() <= eps.abs();
    }
    false
}

fn strings_equal(a: &str, b: &str, options: &DiffOptions) -> bool {
    let a = if options.ignore_whitespace {
        a.trim()
    } else {
        a
    };
    let b = if options.ignore_whitespace {
        b.trim()
    } else {
        b
    };
    if options.ignore_case {
        a.to_lowercase() == b.to_lowercase()
    } else {
        a == b
    }
}

fn result_data_equal(a: &ResultData, b: &ResultData, options: &DiffOptions) -> bool {
    match (a, b) {
        (ResultData::None, ResultData::None) => true,
        (ResultData::Boolean(x), ResultData::Boolean(y)) => x == y,
        (ResultData::Integer(x), ResultData::Integer(y)) => {
            x == y || floats_equal(*x as f64, *y as f64, options.float_tolerance)
        }
        (ResultData::Float(x), ResultData::Float(y)) => {
            floats_equal(*x, *y, options.float_tolerance)
        }
        (ResultData::Integer(x), ResultData::Float(y)) => {
            floats_equal(*x as f64, *y, options.float_tolerance)
        }
        (ResultData::Float(x), ResultData::Integer(y)) => {
            floats_equal(*x, *y as f64, options.float_tolerance)
        }
        (ResultData::String(x), ResultData::String(y)) => strings_equal(x, y, options),
        (ResultData::Error(x), ResultData::Error(y)) => x.eq_ignore_ascii_case(y),
        (ResultData::List(x), ResultData::List(y)) => {
            x.len() == y.len()
                && x.iter()
                    .zip(y.iter())
                    .all(|(xi, yi)| result_data_equal(xi, yi, options))
        }
        (ResultData::Dict(x), ResultData::Dict(y)) => {
            x.len() == y.len()
                && x.iter().zip(y.iter()).all(|((k1, v1), (k2, v2))| {
                    result_data_equal(k1, k2, options) && result_data_equal(v1, v2, options)
                })
        }
        _ => false,
    }
}

fn cell_values_equal(
    b_val: &ResultData,
    a_val: &ResultData,
    b_raw: &str,
    a_raw: &str,
    options: &DiffOptions,
) -> bool {
    if matches!(b_val, ResultData::None)
        && matches!(a_val, ResultData::None)
        && !b_raw.starts_with('=')
        && !a_raw.starts_with('=')
    {
        return strings_equal(b_raw, a_raw, options);
    }
    result_data_equal(b_val, a_val, options)
}

fn diff_cell_styles(
    before: Option<&CellStyle>,
    after: Option<&CellStyle>,
    options: &DiffOptions,
) -> Vec<PropertyChange> {
    let empty = CellStyle::new();
    let b = before.unwrap_or(&empty);
    let a = after.unwrap_or(&empty);
    let mut changes = Vec::new();

    push_opt_str_change(&mut changes, "font_color", &b.font_color, &a.font_color);
    push_opt_str_change(&mut changes, "bg_color", &b.bg_color, &a.bg_color);
    push_opt_display_change(&mut changes, "bold", &b.bold, &a.bold);
    push_opt_display_change(&mut changes, "italic", &b.italic, &a.italic);
    push_opt_display_change(&mut changes, "underline", &b.underline, &a.underline);
    push_opt_display_change(
        &mut changes,
        "strikethrough",
        &b.strikethrough,
        &a.strikethrough,
    );
    push_opt_str_change(&mut changes, "font_family", &b.font_family, &a.font_family);
    if !opt_floats_equal(b.font_size, a.font_size, options.float_tolerance) {
        changes.push(PropertyChange {
            field: "font_size".to_string(),
            before: b.font_size.map(|v| v.to_string()),
            after: a.font_size.map(|v| v.to_string()),
        });
    }
    push_opt_str_change(&mut changes, "num_format", &b.num_format, &a.num_format);
    if b.fill_pattern != a.fill_pattern {
        changes.push(PropertyChange {
            field: "fill_pattern".to_string(),
            before: b.fill_pattern.map(|p| p.as_ooxml().to_string()),
            after: a.fill_pattern.map(|p| p.as_ooxml().to_string()),
        });
    }
    let b_borders = b.borders.as_ref().filter(|x| !x.is_empty());
    let a_borders = a.borders.as_ref().filter(|x| !x.is_empty());
    if b_borders != a_borders {
        changes.push(PropertyChange {
            field: "borders".to_string(),
            before: b_borders.map(|x| format!("{x:?}")),
            after: a_borders.map(|x| format!("{x:?}")),
        });
    }
    let b_align = b.alignment.as_ref().filter(|x| !x.is_empty());
    let a_align = a.alignment.as_ref().filter(|x| !x.is_empty());
    if b_align != a_align {
        changes.push(PropertyChange {
            field: "alignment".to_string(),
            before: b_align.map(|x| format!("{x:?}")),
            after: a_align.map(|x| format!("{x:?}")),
        });
    }

    changes
}

fn opt_floats_equal(a: Option<f64>, b: Option<f64>, tolerance: Option<f64>) -> bool {
    match (a, b) {
        (None, None) => true,
        (Some(x), Some(y)) => floats_equal(x, y, tolerance),
        _ => false,
    }
}

fn push_opt_str_change(
    changes: &mut Vec<PropertyChange>,
    field: &str,
    before: &Option<String>,
    after: &Option<String>,
) {
    if before != after {
        changes.push(PropertyChange {
            field: field.to_string(),
            before: before.clone(),
            after: after.clone(),
        });
    }
}

fn push_opt_display_change<T: PartialEq + ToString>(
    changes: &mut Vec<PropertyChange>,
    field: &str,
    before: &Option<T>,
    after: &Option<T>,
) {
    if before != after {
        changes.push(PropertyChange {
            field: field.to_string(),
            before: before.as_ref().map(ToString::to_string),
            after: after.as_ref().map(ToString::to_string),
        });
    }
}

fn format_visibility(v: SheetVisibility) -> &'static str {
    match v {
        SheetVisibility::Visible => "visible",
        SheetVisibility::Hidden => "hidden",
        SheetVisibility::VeryHidden => "veryHidden",
    }
}

fn diff_rows(before: &Sheet, after: &Sheet, options: &DiffOptions) -> Vec<AxisDiff> {
    let max_rows = before.row_count().max(after.row_count());
    let mut out = Vec::new();
    for r in 0..max_rows {
        let b_h = before.get_row_height(r);
        let a_h = after.get_row_height(r);
        let b_hid = before.is_row_hidden(r);
        let a_hid = after.is_row_hidden(r);
        if !opt_floats_equal(b_h, a_h, options.float_tolerance) || b_hid != a_hid {
            out.push(AxisDiff {
                index: r,
                before_size: b_h,
                after_size: a_h,
                before_hidden: b_hid,
                after_hidden: a_hid,
            });
        }
    }
    out
}

fn diff_cols(before: &Sheet, after: &Sheet, options: &DiffOptions) -> Vec<AxisDiff> {
    let max_cols = before.col_count().max(after.col_count());
    let mut out = Vec::new();
    for c in 0..max_cols {
        let b_w = before.get_column_width(c);
        let a_w = after.get_column_width(c);
        let b_hid = before.is_column_hidden(c);
        let a_hid = after.is_column_hidden(c);
        if !opt_floats_equal(b_w, a_w, options.float_tolerance) || b_hid != a_hid {
            out.push(AxisDiff {
                index: c,
                before_size: b_w,
                after_size: a_w,
                before_hidden: b_hid,
                after_hidden: a_hid,
            });
        }
    }
    out
}

fn diff_merged_cells(
    before: &[MergedCellRange],
    after: &[MergedCellRange],
) -> Vec<SetChange<MergedCellRange>> {
    let b_set: HashSet<MergedCellRange> = before.iter().copied().collect();
    let a_set: HashSet<MergedCellRange> = after.iter().copied().collect();
    let mut out = Vec::new();

    for m in before {
        if !a_set.contains(m) {
            out.push(SetChange {
                kind: SetChangeKind::Removed,
                item: *m,
            });
        }
    }
    for m in after {
        if !b_set.contains(m) {
            out.push(SetChange {
                kind: SetChangeKind::Added,
                item: *m,
            });
        }
    }
    out.sort_by_key(|c| {
        (
            c.item.start_row,
            c.item.start_col,
            c.item.end_row,
            c.item.end_col,
        )
    });
    out
}

fn table_snapshot(sheet_name: &str, t: &ExcelTable) -> TableSnapshot {
    TableSnapshot {
        name: t.name.clone(),
        sheet: sheet_name.to_string(),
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

fn format_a1_range(start_row: usize, start_col: usize, end_row: usize, end_col: usize) -> String {
    format!(
        "{}{}:{}{}",
        col_idx_to_letters(start_col),
        start_row + 1,
        col_idx_to_letters(end_col),
        end_row + 1
    )
}

fn diff_tables(
    before_sheet: &str,
    before: &[ExcelTable],
    after_sheet: &str,
    after: &[ExcelTable],
) -> Vec<ObjectDiff<TableSnapshot>> {
    let mut after_map: HashMap<String, &ExcelTable> = HashMap::new();
    for t in after {
        after_map.insert(t.name.to_ascii_lowercase(), t);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for bt in before {
        let key = bt.name.to_ascii_lowercase();
        let b_snap = table_snapshot(before_sheet, bt);
        if let Some(at) = after_map.get(&key) {
            seen.insert(key);
            let a_snap = table_snapshot(after_sheet, at);
            let mut changes = Vec::new();
            let b_rng = format_a1_range(
                b_snap.start_row,
                b_snap.start_col,
                b_snap.end_row,
                b_snap.end_col,
            );
            let a_rng = format_a1_range(
                a_snap.start_row,
                a_snap.start_col,
                a_snap.end_row,
                a_snap.end_col,
            );
            if b_rng != a_rng {
                changes.push(PropertyChange {
                    field: "range".to_string(),
                    before: Some(b_rng),
                    after: Some(a_rng),
                });
            }
            if b_snap.columns != a_snap.columns {
                changes.push(PropertyChange {
                    field: "columns".to_string(),
                    before: Some(format!("{:?}", b_snap.columns)),
                    after: Some(format!("{:?}", a_snap.columns)),
                });
            }
            if b_snap.has_header_row != a_snap.has_header_row {
                changes.push(PropertyChange {
                    field: "has_header_row".to_string(),
                    before: Some(b_snap.has_header_row.to_string()),
                    after: Some(a_snap.has_header_row.to_string()),
                });
            }
            if b_snap.has_totals_row != a_snap.has_totals_row {
                changes.push(PropertyChange {
                    field: "has_totals_row".to_string(),
                    before: Some(b_snap.has_totals_row.to_string()),
                    after: Some(a_snap.has_totals_row.to_string()),
                });
            }
            if b_snap.has_insert_row != a_snap.has_insert_row {
                changes.push(PropertyChange {
                    field: "has_insert_row".to_string(),
                    before: Some(b_snap.has_insert_row.to_string()),
                    after: Some(a_snap.has_insert_row.to_string()),
                });
            }
            push_opt_str_change(
                &mut changes,
                "style_name",
                &b_snap.style_name,
                &a_snap.style_name,
            );
            if !changes.is_empty() {
                out.push(ObjectDiff {
                    name: a_snap.name.clone(),
                    kind: ObjectChangeKind::Modified,
                    before: Some(b_snap),
                    after: Some(a_snap),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: b_snap.name.clone(),
                kind: ObjectChangeKind::Removed,
                before: Some(b_snap),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for at in after {
        let key = at.name.to_ascii_lowercase();
        if !seen.contains(&key) {
            let a_snap = table_snapshot(after_sheet, at);
            out.push(ObjectDiff {
                name: a_snap.name.clone(),
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(a_snap),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn diff_comments(before: &[CellComment], after: &[CellComment]) -> Vec<ObjectDiff<CellComment>> {
    let mut after_map: HashMap<(usize, usize), &CellComment> = HashMap::new();
    for c in after {
        after_map.insert((c.row, c.col), c);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for bc in before {
        let key = (bc.row, bc.col);
        let label = format!("{}{}", col_idx_to_letters(bc.col), bc.row + 1);
        if let Some(ac) = after_map.get(&key) {
            seen.insert(key);
            if bc != *ac {
                let mut changes = Vec::new();
                if bc.author != ac.author {
                    changes.push(PropertyChange {
                        field: "author".to_string(),
                        before: Some(bc.author.clone()),
                        after: Some(ac.author.clone()),
                    });
                }
                if bc.text != ac.text {
                    changes.push(PropertyChange {
                        field: "text".to_string(),
                        before: Some(bc.text.clone()),
                        after: Some(ac.text.clone()),
                    });
                }
                out.push(ObjectDiff {
                    name: label,
                    kind: ObjectChangeKind::Modified,
                    before: Some(bc.clone()),
                    after: Some((*ac).clone()),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: label,
                kind: ObjectChangeKind::Removed,
                before: Some(bc.clone()),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for ac in after {
        let key = (ac.row, ac.col);
        if !seen.contains(&key) {
            let label = format!("{}{}", col_idx_to_letters(ac.col), ac.row + 1);
            out.push(ObjectDiff {
                name: label,
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(ac.clone()),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn diff_hyperlinks(
    before: &[CellHyperlink],
    after: &[CellHyperlink],
) -> Vec<ObjectDiff<CellHyperlink>> {
    let mut after_map: HashMap<(usize, usize, usize, usize), &CellHyperlink> = HashMap::new();
    for h in after {
        after_map.insert((h.start_row, h.start_col, h.end_row, h.end_col), h);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    let label_for = |h: &CellHyperlink| -> String {
        if h.start_row == h.end_row && h.start_col == h.end_col {
            format!("{}{}", col_idx_to_letters(h.start_col), h.start_row + 1)
        } else {
            format_a1_range(h.start_row, h.start_col, h.end_row, h.end_col)
        }
    };

    for bh in before {
        let key = (bh.start_row, bh.start_col, bh.end_row, bh.end_col);
        let label = label_for(bh);
        if let Some(ah) = after_map.get(&key) {
            seen.insert(key);
            if bh != *ah {
                let mut changes = Vec::new();
                push_opt_str_change(&mut changes, "target", &bh.target, &ah.target);
                push_opt_str_change(&mut changes, "location", &bh.location, &ah.location);
                push_opt_str_change(&mut changes, "display", &bh.display, &ah.display);
                push_opt_str_change(&mut changes, "tooltip", &bh.tooltip, &ah.tooltip);
                out.push(ObjectDiff {
                    name: label,
                    kind: ObjectChangeKind::Modified,
                    before: Some(bh.clone()),
                    after: Some((*ah).clone()),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: label,
                kind: ObjectChangeKind::Removed,
                before: Some(bh.clone()),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for ah in after {
        let key = (ah.start_row, ah.start_col, ah.end_row, ah.end_col);
        if !seen.contains(&key) {
            out.push(ObjectDiff {
                name: label_for(ah),
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(ah.clone()),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn diff_data_validations(
    before: &[DataValidationRule],
    after: &[DataValidationRule],
) -> Vec<ObjectDiff<DataValidationRule>> {
    let mut after_map: HashMap<String, &DataValidationRule> = HashMap::new();
    for dv in after {
        after_map.insert(dv.sqref.clone(), dv);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for bdv in before {
        if let Some(adv) = after_map.get(&bdv.sqref) {
            seen.insert(bdv.sqref.clone());
            if bdv != *adv {
                let mut changes = Vec::new();
                if bdv.kind != adv.kind {
                    changes.push(PropertyChange {
                        field: "kind".to_string(),
                        before: Some(bdv.kind.as_ooxml().to_string()),
                        after: Some(adv.kind.as_ooxml().to_string()),
                    });
                }
                if bdv.operator != adv.operator {
                    changes.push(PropertyChange {
                        field: "operator".to_string(),
                        before: bdv.operator.map(|o| o.as_ooxml().to_string()),
                        after: adv.operator.map(|o| o.as_ooxml().to_string()),
                    });
                }
                push_opt_str_change(&mut changes, "formula1", &bdv.formula1, &adv.formula1);
                push_opt_str_change(&mut changes, "formula2", &bdv.formula2, &adv.formula2);
                if bdv.allow_blank != adv.allow_blank {
                    changes.push(PropertyChange {
                        field: "allow_blank".to_string(),
                        before: Some(bdv.allow_blank.to_string()),
                        after: Some(adv.allow_blank.to_string()),
                    });
                }
                out.push(ObjectDiff {
                    name: bdv.sqref.clone(),
                    kind: ObjectChangeKind::Modified,
                    before: Some(bdv.clone()),
                    after: Some((*adv).clone()),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: bdv.sqref.clone(),
                kind: ObjectChangeKind::Removed,
                before: Some(bdv.clone()),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for adv in after {
        if !seen.contains(&adv.sqref) {
            out.push(ObjectDiff {
                name: adv.sqref.clone(),
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(adv.clone()),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn diff_conditional_formats(
    before: &[ConditionalFormatRule],
    after: &[ConditionalFormatRule],
) -> Vec<ObjectDiff<ConditionalFormatRule>> {
    let key_of = |cf: &ConditionalFormatRule| -> (String, String, u32) {
        (cf.sqref.clone(), cf.rule_type.clone(), cf.priority)
    };
    let mut after_map: HashMap<(String, String, u32), &ConditionalFormatRule> = HashMap::new();
    for cf in after {
        after_map.insert(key_of(cf), cf);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for bcf in before {
        let key = key_of(bcf);
        let label = format!("{} ({})", bcf.sqref, bcf.rule_type);
        if let Some(acf) = after_map.get(&key) {
            seen.insert(key);
            if bcf != *acf {
                let mut changes = Vec::new();
                push_opt_str_change(&mut changes, "operator", &bcf.operator, &acf.operator);
                if bcf.stop_if_true != acf.stop_if_true {
                    changes.push(PropertyChange {
                        field: "stop_if_true".to_string(),
                        before: Some(bcf.stop_if_true.to_string()),
                        after: Some(acf.stop_if_true.to_string()),
                    });
                }
                if bcf.formulas != acf.formulas {
                    changes.push(PropertyChange {
                        field: "formulas".to_string(),
                        before: Some(format!("{:?}", bcf.formulas)),
                        after: Some(format!("{:?}", acf.formulas)),
                    });
                }
                if bcf.style != acf.style {
                    changes.push(PropertyChange {
                        field: "style".to_string(),
                        before: bcf.style.as_ref().map(|s| format!("{s:?}")),
                        after: acf.style.as_ref().map(|s| format!("{s:?}")),
                    });
                }
                out.push(ObjectDiff {
                    name: label,
                    kind: ObjectChangeKind::Modified,
                    before: Some(bcf.clone()),
                    after: Some((*acf).clone()),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: label,
                kind: ObjectChangeKind::Removed,
                before: Some(bcf.clone()),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for acf in after {
        let key = key_of(acf);
        if !seen.contains(&key) {
            let label = format!("{} ({})", acf.sqref, acf.rule_type);
            out.push(ObjectDiff {
                name: label,
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(acf.clone()),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn defined_name_snapshot(wb: &WorkbookManager, dn: &DefinedName) -> DefinedNameSnapshot {
    let scope_sheet = dn
        .local_sheet_id
        .and_then(|idx| wb.sheets.get(idx))
        .map(|s| s.name.clone());
    DefinedNameSnapshot {
        name: dn.name.clone(),
        formula: dn.formula.clone(),
        scope_sheet,
        hidden: dn.hidden,
        comment: dn.comment.clone(),
    }
}

fn diff_defined_names(
    before: &WorkbookManager,
    after: &WorkbookManager,
) -> Vec<ObjectDiff<DefinedNameSnapshot>> {
    let key_of = |snap: &DefinedNameSnapshot| -> (String, Option<String>) {
        (
            snap.name.to_ascii_lowercase(),
            snap.scope_sheet.as_ref().map(|s| s.to_ascii_lowercase()),
        )
    };
    let label_of = |snap: &DefinedNameSnapshot| -> String {
        match &snap.scope_sheet {
            Some(s) => format!("{s}!{}", snap.name),
            None => snap.name.clone(),
        }
    };

    let b_snaps: Vec<DefinedNameSnapshot> = before
        .defined_names
        .iter()
        .map(|dn| defined_name_snapshot(before, dn))
        .collect();
    let a_snaps: Vec<DefinedNameSnapshot> = after
        .defined_names
        .iter()
        .map(|dn| defined_name_snapshot(after, dn))
        .collect();

    let mut after_map: HashMap<(String, Option<String>), &DefinedNameSnapshot> = HashMap::new();
    for a in &a_snaps {
        after_map.insert(key_of(a), a);
    }

    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for b in &b_snaps {
        let key = key_of(b);
        if let Some(&a) = after_map.get(&key) {
            seen.insert(key);
            if b != a {
                let mut changes = Vec::new();
                if b.formula != a.formula {
                    changes.push(PropertyChange {
                        field: "formula".to_string(),
                        before: Some(b.formula.clone()),
                        after: Some(a.formula.clone()),
                    });
                }
                if b.hidden != a.hidden {
                    changes.push(PropertyChange {
                        field: "hidden".to_string(),
                        before: Some(b.hidden.to_string()),
                        after: Some(a.hidden.to_string()),
                    });
                }
                push_opt_str_change(&mut changes, "comment", &b.comment, &a.comment);
                out.push(ObjectDiff {
                    name: label_of(a),
                    kind: ObjectChangeKind::Modified,
                    before: Some(b.clone()),
                    after: Some(a.clone()),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: label_of(b),
                kind: ObjectChangeKind::Removed,
                before: Some(b.clone()),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for a in &a_snaps {
        let key = key_of(a);
        if !seen.contains(&key) {
            out.push(ObjectDiff {
                name: label_of(a),
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(a.clone()),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn chart_snapshot(c: &Chart) -> ChartSnapshot {
    ChartSnapshot {
        name: c.name.clone(),
        chart_type: c.chart_type.clone(),
        data_range: c.data_range.clone(),
        title: c.title.clone(),
        xlabel: c.xlabel.clone(),
        ylabel: c.ylabel.clone(),
        show_legend: c.show_legend,
        anchor_row: c.anchor_row,
        anchor_col: c.anchor_col,
    }
}

fn diff_charts(before: &[Chart], after: &[Chart]) -> Vec<ObjectDiff<ChartSnapshot>> {
    let mut after_map: HashMap<String, &Chart> = HashMap::new();
    for c in after {
        after_map.insert(c.name.to_ascii_lowercase(), c);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for bc in before {
        let key = bc.name.to_ascii_lowercase();
        let b_snap = chart_snapshot(bc);
        if let Some(ac) = after_map.get(&key) {
            seen.insert(key);
            let a_snap = chart_snapshot(ac);
            if b_snap != a_snap {
                let mut changes = Vec::new();
                if b_snap.chart_type != a_snap.chart_type {
                    changes.push(PropertyChange {
                        field: "chart_type".to_string(),
                        before: Some(format!("{:?}", b_snap.chart_type)),
                        after: Some(format!("{:?}", a_snap.chart_type)),
                    });
                }
                if b_snap.data_range != a_snap.data_range {
                    changes.push(PropertyChange {
                        field: "data_range".to_string(),
                        before: Some(b_snap.data_range.clone()),
                        after: Some(a_snap.data_range.clone()),
                    });
                }
                push_opt_str_change(&mut changes, "title", &b_snap.title, &a_snap.title);
                push_opt_str_change(&mut changes, "xlabel", &b_snap.xlabel, &a_snap.xlabel);
                push_opt_str_change(&mut changes, "ylabel", &b_snap.ylabel, &a_snap.ylabel);
                if b_snap.show_legend != a_snap.show_legend {
                    changes.push(PropertyChange {
                        field: "show_legend".to_string(),
                        before: Some(b_snap.show_legend.to_string()),
                        after: Some(a_snap.show_legend.to_string()),
                    });
                }
                if b_snap.anchor_row != a_snap.anchor_row || b_snap.anchor_col != a_snap.anchor_col
                {
                    changes.push(PropertyChange {
                        field: "anchor".to_string(),
                        before: Some(format!(
                            "{}{}",
                            col_idx_to_letters(b_snap.anchor_col),
                            b_snap.anchor_row + 1
                        )),
                        after: Some(format!(
                            "{}{}",
                            col_idx_to_letters(a_snap.anchor_col),
                            a_snap.anchor_row + 1
                        )),
                    });
                }
                out.push(ObjectDiff {
                    name: a_snap.name.clone(),
                    kind: ObjectChangeKind::Modified,
                    before: Some(b_snap),
                    after: Some(a_snap),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: b_snap.name.clone(),
                kind: ObjectChangeKind::Removed,
                before: Some(b_snap),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for ac in after {
        let key = ac.name.to_ascii_lowercase();
        if !seen.contains(&key) {
            let a_snap = chart_snapshot(ac);
            out.push(ObjectDiff {
                name: a_snap.name.clone(),
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(a_snap),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn sheet_name_by_id(wb: &WorkbookManager, sheet_id: u64) -> Option<String> {
    wb.sheets
        .iter()
        .find(|s| s.id == sheet_id)
        .map(|s| s.name.clone())
}

fn pivot_snapshot(wb: &WorkbookManager, p: &PivotTable) -> PivotSnapshot {
    let source = match &p.source {
        PivotSource::Table { name } => PivotSourceSnapshot::Table { name: name.clone() },
        PivotSource::Range {
            sheet_id,
            start_row,
            start_col,
            end_row,
            end_col,
        } => PivotSourceSnapshot::Range {
            sheet: sheet_name_by_id(wb, *sheet_id),
            start_row: *start_row,
            start_col: *start_col,
            end_row: *end_row,
            end_col: *end_col,
        },
    };
    PivotSnapshot {
        name: p.name.clone(),
        source,
        dest_sheet: sheet_name_by_id(wb, p.dest_sheet_id),
        dest_row: p.dest_row,
        dest_col: p.dest_col,
        row_fields: p.row_fields.clone(),
        col_fields: p.col_fields.clone(),
        value_fields: p.value_fields.clone(),
        filter_fields: p.filter_fields.clone(),
        grand_totals_row: p.grand_totals_row,
        grand_totals_col: p.grand_totals_col,
    }
}

fn diff_pivots(
    before: &WorkbookManager,
    after: &WorkbookManager,
) -> Vec<ObjectDiff<PivotSnapshot>> {
    let mut after_map: HashMap<String, &PivotTable> = HashMap::new();
    for p in &after.pivot_tables {
        after_map.insert(p.name.to_ascii_lowercase(), p);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for bp in &before.pivot_tables {
        let key = bp.name.to_ascii_lowercase();
        let b_snap = pivot_snapshot(before, bp);
        if let Some(ap) = after_map.get(&key) {
            seen.insert(key);
            let a_snap = pivot_snapshot(after, ap);
            if b_snap != a_snap {
                let mut changes = Vec::new();
                if b_snap.source != a_snap.source {
                    changes.push(PropertyChange {
                        field: "source".to_string(),
                        before: Some(format!("{:?}", b_snap.source)),
                        after: Some(format!("{:?}", a_snap.source)),
                    });
                }
                if b_snap.dest_sheet != a_snap.dest_sheet
                    || b_snap.dest_row != a_snap.dest_row
                    || b_snap.dest_col != a_snap.dest_col
                {
                    let b_dest = format!(
                        "{}!{}{}",
                        b_snap.dest_sheet.as_deref().unwrap_or("?"),
                        col_idx_to_letters(b_snap.dest_col),
                        b_snap.dest_row + 1
                    );
                    let a_dest = format!(
                        "{}!{}{}",
                        a_snap.dest_sheet.as_deref().unwrap_or("?"),
                        col_idx_to_letters(a_snap.dest_col),
                        a_snap.dest_row + 1
                    );
                    changes.push(PropertyChange {
                        field: "destination".to_string(),
                        before: Some(b_dest),
                        after: Some(a_dest),
                    });
                }
                if b_snap.row_fields != a_snap.row_fields {
                    changes.push(PropertyChange {
                        field: "row_fields".to_string(),
                        before: Some(format!("{:?}", b_snap.row_fields)),
                        after: Some(format!("{:?}", a_snap.row_fields)),
                    });
                }
                if b_snap.col_fields != a_snap.col_fields {
                    changes.push(PropertyChange {
                        field: "col_fields".to_string(),
                        before: Some(format!("{:?}", b_snap.col_fields)),
                        after: Some(format!("{:?}", a_snap.col_fields)),
                    });
                }
                if b_snap.value_fields != a_snap.value_fields {
                    changes.push(PropertyChange {
                        field: "value_fields".to_string(),
                        before: Some(format!("{:?}", b_snap.value_fields)),
                        after: Some(format!("{:?}", a_snap.value_fields)),
                    });
                }
                if b_snap.filter_fields != a_snap.filter_fields {
                    changes.push(PropertyChange {
                        field: "filter_fields".to_string(),
                        before: Some(format!("{:?}", b_snap.filter_fields)),
                        after: Some(format!("{:?}", a_snap.filter_fields)),
                    });
                }
                if b_snap.grand_totals_row != a_snap.grand_totals_row {
                    changes.push(PropertyChange {
                        field: "grand_totals_row".to_string(),
                        before: Some(b_snap.grand_totals_row.to_string()),
                        after: Some(a_snap.grand_totals_row.to_string()),
                    });
                }
                if b_snap.grand_totals_col != a_snap.grand_totals_col {
                    changes.push(PropertyChange {
                        field: "grand_totals_col".to_string(),
                        before: Some(b_snap.grand_totals_col.to_string()),
                        after: Some(a_snap.grand_totals_col.to_string()),
                    });
                }
                out.push(ObjectDiff {
                    name: a_snap.name.clone(),
                    kind: ObjectChangeKind::Modified,
                    before: Some(b_snap),
                    after: Some(a_snap),
                    changes,
                });
            }
        } else {
            out.push(ObjectDiff {
                name: b_snap.name.clone(),
                kind: ObjectChangeKind::Removed,
                before: Some(b_snap),
                after: None,
                changes: Vec::new(),
            });
        }
    }

    for ap in &after.pivot_tables {
        let key = ap.name.to_ascii_lowercase();
        if !seen.contains(&key) {
            let a_snap = pivot_snapshot(after, ap);
            out.push(ObjectDiff {
                name: a_snap.name.clone(),
                kind: ObjectChangeKind::Added,
                before: None,
                after: Some(a_snap),
                changes: Vec::new(),
            });
        }
    }

    out
}

fn diff_vba_projects(before: &WorkbookManager, after: &WorkbookManager) -> Vec<VbaModuleDiff> {
    let b_mods: &[VbaModule] = before
        .vba_project
        .as_ref()
        .map(|p| p.modules.as_slice())
        .unwrap_or(&[]);
    let a_mods: &[VbaModule] = after
        .vba_project
        .as_ref()
        .map(|p| p.modules.as_slice())
        .unwrap_or(&[]);

    let mut after_map: HashMap<String, &VbaModule> = HashMap::new();
    for m in a_mods {
        after_map.insert(m.name.to_ascii_lowercase(), m);
    }
    let mut seen = HashSet::new();
    let mut out = Vec::new();

    for bm in b_mods {
        let key = bm.name.to_ascii_lowercase();
        let b_bound = bm
            .bound_sheet_id
            .and_then(|id| sheet_name_by_id(before, id));
        if let Some(am) = after_map.get(&key) {
            seen.insert(key);
            let a_bound = am.bound_sheet_id.and_then(|id| sheet_name_by_id(after, id));
            let hunks = diff_text_lines(&bm.source, &am.source, 3);
            if bm.kind != am.kind || b_bound != a_bound || !hunks.is_empty() {
                out.push(VbaModuleDiff {
                    name: am.name.clone(),
                    kind: ObjectChangeKind::Modified,
                    before_kind: Some(bm.kind),
                    after_kind: Some(am.kind),
                    before_bound_sheet: b_bound,
                    after_bound_sheet: a_bound,
                    source_hunks: hunks,
                });
            }
        } else {
            let hunks = diff_text_lines(&bm.source, "", 3);
            out.push(VbaModuleDiff {
                name: bm.name.clone(),
                kind: ObjectChangeKind::Removed,
                before_kind: Some(bm.kind),
                after_kind: None,
                before_bound_sheet: b_bound,
                after_bound_sheet: None,
                source_hunks: hunks,
            });
        }
    }

    for am in a_mods {
        let key = am.name.to_ascii_lowercase();
        if !seen.contains(&key) {
            let a_bound = am.bound_sheet_id.and_then(|id| sheet_name_by_id(after, id));
            let hunks = diff_text_lines("", &am.source, 3);
            out.push(VbaModuleDiff {
                name: am.name.clone(),
                kind: ObjectChangeKind::Added,
                before_kind: None,
                after_kind: Some(am.kind),
                before_bound_sheet: None,
                after_bound_sheet: a_bound,
                source_hunks: hunks,
            });
        }
    }

    out
}

fn compute_lis_positions(pairs: &[(usize, usize)]) -> HashSet<usize> {
    let n = pairs.len();
    if n == 0 {
        return HashSet::new();
    }
    let mut tails: Vec<usize> = Vec::new();
    let mut prev: Vec<Option<usize>> = vec![None; n];

    for (i, &(_, a_idx)) in pairs.iter().enumerate() {
        let pos = tails.partition_point(|&tail_i| pairs[tail_i].1 < a_idx);
        if pos > 0 {
            prev[i] = Some(tails[pos - 1]);
        }
        if pos == tails.len() {
            tails.push(i);
        } else {
            tails[pos] = i;
        }
    }

    let mut result = HashSet::new();
    let mut cur = tails.last().copied();
    while let Some(idx) = cur {
        result.insert(idx);
        cur = prev[idx];
    }
    result
}

fn diff_text_lines(before: &str, after: &str, context: usize) -> Vec<TextDiffHunk> {
    let b_lines: Vec<&str> = before.lines().collect();
    let a_lines: Vec<&str> = after.lines().collect();

    if b_lines == a_lines {
        return Vec::new();
    }

    let ops = compute_line_ops(&b_lines, &a_lines);
    group_into_hunks(&ops, context)
}

#[derive(Clone)]
enum LineOp<'a> {
    Equal(&'a str),
    Remove(&'a str),
    Add(&'a str),
}

fn compute_line_ops<'a>(before: &[&'a str], after: &[&'a str]) -> Vec<LineOp<'a>> {
    let mut prefix = 0usize;
    while prefix < before.len() && prefix < after.len() && before[prefix] == after[prefix] {
        prefix += 1;
    }

    let mut suffix = 0usize;
    while suffix < (before.len() - prefix)
        && suffix < (after.len() - prefix)
        && before[before.len() - 1 - suffix] == after[after.len() - 1 - suffix]
    {
        suffix += 1;
    }

    let b_mid = &before[prefix..before.len() - suffix];
    let a_mid = &after[prefix..after.len() - suffix];

    let mut ops = Vec::with_capacity(before.len() + after.len());
    for &line in &before[..prefix] {
        ops.push(LineOp::Equal(line));
    }

    const MAX_DP_CELLS: usize = 2_000_000;
    let m = b_mid.len();
    let n = a_mid.len();

    if m == 0 {
        for &line in a_mid {
            ops.push(LineOp::Add(line));
        }
    } else if n == 0 {
        for &line in b_mid {
            ops.push(LineOp::Remove(line));
        }
    } else if m.saturating_mul(n) > MAX_DP_CELLS {
        for &line in b_mid {
            ops.push(LineOp::Remove(line));
        }
        for &line in a_mid {
            ops.push(LineOp::Add(line));
        }
    } else {
        let stride = n + 1;
        let mut dp = vec![0u32; (m + 1) * stride];
        for i in (0..m).rev() {
            for j in (0..n).rev() {
                dp[i * stride + j] = if b_mid[i] == a_mid[j] {
                    dp[(i + 1) * stride + (j + 1)] + 1
                } else {
                    dp[(i + 1) * stride + j].max(dp[i * stride + (j + 1)])
                };
            }
        }
        let mut i = 0;
        let mut j = 0;
        while i < m && j < n {
            if b_mid[i] == a_mid[j] {
                ops.push(LineOp::Equal(b_mid[i]));
                i += 1;
                j += 1;
            } else if dp[(i + 1) * stride + j] >= dp[i * stride + (j + 1)] {
                ops.push(LineOp::Remove(b_mid[i]));
                i += 1;
            } else {
                ops.push(LineOp::Add(a_mid[j]));
                j += 1;
            }
        }
        while i < m {
            ops.push(LineOp::Remove(b_mid[i]));
            i += 1;
        }
        while j < n {
            ops.push(LineOp::Add(a_mid[j]));
            j += 1;
        }
    }

    for &line in &before[before.len() - suffix..] {
        ops.push(LineOp::Equal(line));
    }

    ops
}

fn group_into_hunks(ops: &[LineOp<'_>], context: usize) -> Vec<TextDiffHunk> {
    let mut change_indices: Vec<usize> = Vec::new();
    for (idx, op) in ops.iter().enumerate() {
        if !matches!(op, LineOp::Equal(_)) {
            change_indices.push(idx);
        }
    }
    if change_indices.is_empty() {
        return Vec::new();
    }

    let mut ranges: Vec<(usize, usize)> = Vec::new();
    for idx in change_indices {
        let start = idx.saturating_sub(context);
        let end = (idx + context + 1).min(ops.len());
        if let Some(last) = ranges.last_mut()
            && start <= last.1
        {
            last.1 = last.1.max(end);
        } else {
            ranges.push((start, end));
        }
    }

    let mut before_pos = vec![0usize; ops.len() + 1];
    let mut after_pos = vec![0usize; ops.len() + 1];
    for (i, op) in ops.iter().enumerate() {
        before_pos[i + 1] = before_pos[i] + usize::from(!matches!(op, LineOp::Add(_)));
        after_pos[i + 1] = after_pos[i] + usize::from(!matches!(op, LineOp::Remove(_)));
    }

    let mut hunks = Vec::with_capacity(ranges.len());
    for (start, end) in ranges {
        let before_count = before_pos[end] - before_pos[start];
        let after_count = after_pos[end] - after_pos[start];
        let before_start = if before_count == 0 {
            before_pos[start]
        } else {
            before_pos[start] + 1
        };
        let after_start = if after_count == 0 {
            after_pos[start]
        } else {
            after_pos[start] + 1
        };
        let lines = ops[start..end]
            .iter()
            .map(|op| match op {
                LineOp::Equal(s) => TextDiffLine {
                    kind: TextDiffLineKind::Context,
                    text: (*s).to_string(),
                },
                LineOp::Remove(s) => TextDiffLine {
                    kind: TextDiffLineKind::Removed,
                    text: (*s).to_string(),
                },
                LineOp::Add(s) => TextDiffLine {
                    kind: TextDiffLineKind::Added,
                    text: (*s).to_string(),
                },
            })
            .collect();
        hunks.push(TextDiffHunk {
            before_start,
            before_count,
            after_start,
            after_count,
            lines,
        });
    }

    hunks
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::core::engine::{DataValidationKind, DataValidationOperator, FreezePane, SheetInit};
    use crate::core::pivot::PivotAggregation;
    use crate::core::style::{
        BorderSide, BorderStyle, CellAlignment, CellBorders, HorizontalAlignment,
    };
    use crate::core::vba::VbaProject;

    fn wb_with_sheet(name: &str, rows: usize, cols: usize) -> WorkbookManager {
        let mut wb = WorkbookManager::default();
        wb.sheets.push(Sheet::new(SheetInit {
            id: None,
            name: Some(name.to_string()),
            rows,
            cols,
        }));
        wb
    }

    #[test]
    fn identical_workbooks_with_different_grid_sizes_and_ids_have_no_diff() {
        let mut a = wb_with_sheet("Sheet1", 10, 5);
        let mut b = wb_with_sheet("Sheet1", 40, 12);
        a.set_cell(0, 0, 0, "10".to_string());
        a.set_cell(0, 0, 1, "=A1*2".to_string());
        b.set_cell(0, 0, 0, "10".to_string());
        b.set_cell(0, 0, 1, "=A1*2".to_string());
        a.evaluate().unwrap();
        b.evaluate().unwrap();

        assert_ne!(a.sheets[0].id, b.sheets[0].id);
        let diff = a.diff(&b, &DiffOptions::default());
        assert!(!diff.has_changes());
        assert_eq!(diff.summary(), DiffSummary::default());
    }

    #[test]
    fn cell_add_remove_modify_formula_and_cascading_value() {
        let mut a = wb_with_sheet("Data", 5, 5);
        a.set_cell(0, 0, 0, "10".to_string());
        a.set_cell(0, 0, 1, "=A1*2".to_string());
        a.set_cell(0, 0, 2, "=A1+10".to_string());
        a.set_cell(0, 0, 3, "RemoveMe".to_string());
        a.evaluate().unwrap();

        let mut b = wb_with_sheet("Data", 5, 5);
        b.set_cell(0, 0, 0, "15".to_string());
        b.set_cell(0, 0, 1, "=A1*2".to_string());
        b.set_cell(0, 0, 2, "=A1+5".to_string());
        b.set_cell(0, 0, 4, "Added".to_string());
        b.evaluate().unwrap();

        let diff = a.diff(&b, &DiffOptions::default());
        assert!(diff.has_changes());
        assert_eq!(diff.sheets.len(), 1);
        let sheet = &diff.sheets[0];
        assert_eq!(sheet.status, SheetDiffStatus::Modified);
        assert_eq!(sheet.cells.len(), 5);

        let a1 = &sheet.cells[0];
        assert_eq!(a1.a1_ref(), "A1");
        assert_eq!(a1.kind, CellDiffKind::Modified);
        assert!(a1.value_changed);
        assert!(!a1.formula_changed);

        let b1 = &sheet.cells[1];
        assert_eq!(b1.a1_ref(), "B1");
        assert_eq!(b1.kind, CellDiffKind::Modified);
        assert!(b1.value_changed);
        assert!(!b1.formula_changed);

        let c1 = &sheet.cells[2];
        assert_eq!(c1.a1_ref(), "C1");
        assert_eq!(c1.kind, CellDiffKind::Modified);
        assert!(c1.formula_changed);
        assert!(!c1.value_changed);

        let d1 = &sheet.cells[3];
        assert_eq!(d1.a1_ref(), "D1");
        assert_eq!(d1.kind, CellDiffKind::Removed);

        let e1 = &sheet.cells[4];
        assert_eq!(e1.a1_ref(), "E1");
        assert_eq!(e1.kind, CellDiffKind::Added);

        let summary = diff.summary();
        assert_eq!(summary.sheets_modified, 1);
        assert_eq!(summary.cells_added, 1);
        assert_eq!(summary.cells_removed, 1);
        assert_eq!(summary.cells_modified, 3);
        assert_eq!(summary.total_cell_changes, 5);
    }

    #[test]
    fn values_only_and_formulas_only_modes() {
        let mut a = wb_with_sheet("Sheet1", 4, 4);
        a.set_cell(0, 0, 0, "10".to_string());
        a.set_cell(0, 0, 1, "=A1*2".to_string());
        a.set_cell(0, 1, 0, "=10+5".to_string());
        a.evaluate().unwrap();

        let mut b = wb_with_sheet("Sheet1", 4, 4);
        b.set_cell(0, 0, 0, "20".to_string());
        b.set_cell(0, 0, 1, "=A1*2".to_string());
        b.set_cell(0, 1, 0, "=7+8".to_string());
        b.evaluate().unwrap();

        let val_opts = DiffOptions {
            compare_formulas: false,
            ..Default::default()
        };
        let val_diff = a.diff(&b, &val_opts);
        assert_eq!(val_diff.sheets[0].cells.len(), 2);
        assert_eq!(val_diff.sheets[0].cells[0].a1_ref(), "A1");
        assert_eq!(val_diff.sheets[0].cells[1].a1_ref(), "B1");

        let form_opts = DiffOptions {
            compare_values: false,
            ..Default::default()
        };
        let form_diff = a.diff(&b, &form_opts);
        assert_eq!(form_diff.sheets[0].cells.len(), 2);
        assert_eq!(form_diff.sheets[0].cells[0].a1_ref(), "A1");
        assert_eq!(form_diff.sheets[0].cells[1].a1_ref(), "A2");
    }

    #[test]
    fn tolerance_case_whitespace_and_truncation_options() {
        let mut a = wb_with_sheet("Sheet1", 10, 4);
        a.set_cell(0, 0, 0, "1.00001".to_string());
        a.set_cell(0, 1, 0, "  Hello ".to_string());
        a.set_cell(0, 2, 0, "a".to_string());
        a.set_cell(0, 3, 0, "b".to_string());
        a.set_cell(0, 4, 0, "c".to_string());
        a.evaluate().unwrap();

        let mut b = wb_with_sheet("Sheet1", 10, 4);
        b.set_cell(0, 0, 0, "1.00002".to_string());
        b.set_cell(0, 1, 0, "hello".to_string());
        b.set_cell(0, 2, 0, "x".to_string());
        b.set_cell(0, 3, 0, "y".to_string());
        b.set_cell(0, 4, 0, "z".to_string());
        b.evaluate().unwrap();

        let opts = DiffOptions {
            float_tolerance: Some(1e-4),
            ignore_case: true,
            ignore_whitespace: true,
            max_cell_diffs: Some(2),
            ..Default::default()
        };
        let diff = a.diff(&b, &opts);
        assert_eq!(diff.sheets.len(), 1);
        let s = &diff.sheets[0];
        assert_eq!(s.cells.len(), 2);
        assert_eq!(s.total_cell_changes, 3);
        assert!(s.cells_truncated);
        assert_eq!(s.cells[0].a1_ref(), "A3");
        assert_eq!(s.cells[1].a1_ref(), "A4");
    }

    #[test]
    fn style_and_layout_diffs_are_opt_in() {
        let mut a = wb_with_sheet("Sheet1", 5, 5);
        a.set_cell(0, 0, 0, "Title".to_string());
        a.evaluate().unwrap();

        let mut b = wb_with_sheet("Sheet1", 5, 5);
        b.set_cell(0, 0, 0, "Title".to_string());
        b.sheets[0].set_cell_style(
            0,
            0,
            CellStyle {
                bold: Some(true),
                bg_color: Some("#FFFF00".to_string()),
                borders: Some(CellBorders {
                    bottom: Some(BorderSide {
                        style: BorderStyle::Thin,
                        color: Some("#000000".to_string()),
                    }),
                    ..Default::default()
                }),
                alignment: Some(CellAlignment {
                    horizontal: Some(HorizontalAlignment::Center),
                    ..Default::default()
                }),
                ..Default::default()
            },
        );
        b.sheets[0].set_cell_style(
            2,
            2,
            CellStyle {
                bg_color: Some("#00FF00".to_string()),
                ..Default::default()
            },
        );
        b.sheets[0].set_row_height(0, Some(24.0));
        b.sheets[0].set_column_hidden(1, true);
        b.sheets[0].add_merged_cells(MergedCellRange {
            start_row: 0,
            start_col: 0,
            end_row: 0,
            end_col: 2,
        });
        b.sheets[0].freeze_pane = Some(FreezePane { rows: 1, cols: 0 });
        b.evaluate().unwrap();

        assert!(!a.diff(&b, &DiffOptions::default()).has_changes());

        let styled = a.diff(
            &b,
            &DiffOptions {
                compare_styles: true,
                compare_layout: true,
                ..Default::default()
            },
        );
        assert!(styled.has_changes());
        let s = &styled.sheets[0];
        assert_eq!(s.cells.len(), 2);
        assert_eq!(s.cells[0].kind, CellDiffKind::StyleOnly);
        assert_eq!(s.cells[0].a1_ref(), "A1");
        assert!(s.cells[0].style_changes.len() >= 4);
        assert_eq!(s.cells[1].kind, CellDiffKind::StyleOnly);
        assert_eq!(s.cells[1].a1_ref(), "C3");
        assert_eq!(s.merged_cells.len(), 1);
        assert_eq!(s.row_changes.len(), 1);
        assert_eq!(s.col_changes.len(), 1);
        assert_eq!(s.metadata_changes.len(), 1);
    }

    #[test]
    fn sheet_lifecycle_added_removed_reordered_and_pair_diff() {
        let mut a = wb_with_sheet("Alpha", 3, 3);
        a.add_sheet("Beta").unwrap();
        a.add_sheet("Gamma").unwrap();
        a.add_sheet("Legacy").unwrap();
        a.set_cell(0, 0, 0, "1".to_string());
        a.set_cell(1, 0, 0, "2".to_string());
        a.evaluate().unwrap();

        let mut b = wb_with_sheet("Beta", 3, 3);
        b.add_sheet("Alpha").unwrap();
        b.add_sheet("Gamma").unwrap();
        b.add_sheet("NewTab").unwrap();
        b.set_cell(0, 0, 0, "2".to_string());
        b.set_cell(1, 0, 0, "1".to_string());
        b.evaluate().unwrap();

        let diff = a.diff(&b, &DiffOptions::default());
        let statuses: HashMap<&str, SheetDiffStatus> = diff
            .sheets
            .iter()
            .map(|s| (s.name.as_str(), s.status))
            .collect();
        assert_eq!(statuses.get("Legacy"), Some(&SheetDiffStatus::Removed));
        assert_eq!(statuses.get("NewTab"), Some(&SheetDiffStatus::Added));
        assert_eq!(
            statuses
                .values()
                .filter(|&&v| v == SheetDiffStatus::Reordered)
                .count(),
            1
        );

        let pair_diff = a.diff(
            &a,
            &DiffOptions {
                sheet_pair: Some(("Alpha".to_string(), "Beta".to_string())),
                ..Default::default()
            },
        );
        assert_eq!(pair_diff.sheets.len(), 1);
        assert_eq!(pair_diff.sheets[0].name, "Alpha -> Beta");
        assert_eq!(pair_diff.sheets[0].cells.len(), 1);
        assert_eq!(pair_diff.sheets[0].cells[0].a1_ref(), "A1");
    }

    #[test]
    fn workbook_and_sheet_objects_and_vba_hunks_diff_cleanly() {
        let mut a = wb_with_sheet("Sheet1", 6, 4);
        a.set_cell(0, 0, 0, "Region".to_string());
        a.set_cell(0, 0, 1, "Sales".to_string());
        a.set_cell(0, 1, 0, "East".to_string());
        a.set_cell(0, 1, 1, "100".to_string());
        a.add_table(Some("Sheet1"), "SalesTbl", 0, 0, 1, 1, true, false)
            .unwrap();
        a.charts.push(Chart {
            id: 1,
            name: "RevChart".to_string(),
            chart_type: ChartType::Column,
            data_range: "Sheet1!A1:B2".to_string(),
            title: Some("Old Title".to_string()),
            xlabel: None,
            ylabel: None,
            show_legend: true,
            anchor_row: 0,
            anchor_col: 3,
        });
        a.pivot_tables.push(PivotTable {
            id: 1,
            name: "SalesPivot".to_string(),
            source: PivotSource::Range {
                sheet_id: a.sheets[0].id,
                start_row: 0,
                start_col: 0,
                end_row: 1,
                end_col: 1,
            },
            dest_sheet_id: a.sheets[0].id,
            dest_row: 3,
            dest_col: 0,
            row_fields: vec![PivotField::new("Region")],
            col_fields: Vec::new(),
            value_fields: vec![PivotValueField::new("Sales", PivotAggregation::Sum)],
            filter_fields: Vec::new(),
            grand_totals_row: true,
            grand_totals_col: true,
            last_output_end_row: None,
            last_output_end_col: None,
        });
        a.defined_names.push(DefinedName {
            name: "TaxRate".to_string(),
            formula: "0.05".to_string(),
            local_sheet_id: None,
            hidden: false,
            comment: None,
        });
        a.sheets[0].comments.push(CellComment {
            row: 0,
            col: 0,
            author: "Alice".to_string(),
            text: "Check".to_string(),
        });
        a.sheets[0].hyperlinks.push(CellHyperlink {
            start_row: 1,
            start_col: 0,
            end_row: 1,
            end_col: 0,
            target: Some("https://example.com/a".to_string()),
            location: None,
            display: None,
            tooltip: None,
        });
        a.sheets[0].data_validations.push(DataValidationRule {
            sqref: "B2:B5".to_string(),
            kind: DataValidationKind::Whole,
            operator: Some(DataValidationOperator::GreaterThan),
            formula1: Some("0".to_string()),
            ..Default::default()
        });
        a.sheets[0].conditional_formats.push(ConditionalFormatRule {
            sqref: "B2:B5".to_string(),
            rule_type: "cellIs".to_string(),
            operator: Some("greaterThan".to_string()),
            priority: 1,
            stop_if_true: false,
            formulas: vec!["50".to_string()],
            style: None,
        });
        let mut vba_a = VbaProject::new_empty();
        vba_a.modules.push(VbaModule {
            name: "Module1".to_string(),
            kind: VbaModuleKind::Standard,
            source: "Sub Run()\n    Dim x As Long\n    x = 1\nEnd Sub\n".to_string(),
            bound_sheet_id: None,
            prefix_bytes: Vec::new(),
            module_cookie: 0xFFFF,
            cached_compressed_source: None,
        });
        a.vba_project = Some(vba_a);
        a.evaluate().unwrap();

        let mut b = wb_with_sheet("Sheet1", 6, 4);
        b.set_cell(0, 0, 0, "Region".to_string());
        b.set_cell(0, 0, 1, "Sales".to_string());
        b.set_cell(0, 1, 0, "East".to_string());
        b.set_cell(0, 1, 1, "100".to_string());
        b.add_table(Some("Sheet1"), "SalesTbl", 0, 0, 2, 1, true, false)
            .unwrap();
        b.charts.push(Chart {
            id: 999,
            name: "RevChart".to_string(),
            chart_type: ChartType::Column,
            data_range: "Sheet1!A1:B2".to_string(),
            title: Some("New Title".to_string()),
            xlabel: None,
            ylabel: None,
            show_legend: true,
            anchor_row: 0,
            anchor_col: 3,
        });
        b.pivot_tables.push(PivotTable {
            id: 999,
            name: "SalesPivot".to_string(),
            source: PivotSource::Range {
                sheet_id: b.sheets[0].id,
                start_row: 0,
                start_col: 0,
                end_row: 1,
                end_col: 1,
            },
            dest_sheet_id: b.sheets[0].id,
            dest_row: 3,
            dest_col: 0,
            row_fields: vec![PivotField::new("Region")],
            col_fields: Vec::new(),
            value_fields: vec![PivotValueField::new("Sales", PivotAggregation::Sum)],
            filter_fields: Vec::new(),
            grand_totals_row: true,
            grand_totals_col: true,
            last_output_end_row: None,
            last_output_end_col: None,
        });
        b.defined_names.push(DefinedName {
            name: "TaxRate".to_string(),
            formula: "0.08".to_string(),
            local_sheet_id: None,
            hidden: false,
            comment: None,
        });
        b.sheets[0].comments.push(CellComment {
            row: 0,
            col: 0,
            author: "Alice".to_string(),
            text: "Updated".to_string(),
        });
        b.sheets[0].hyperlinks.push(CellHyperlink {
            start_row: 1,
            start_col: 0,
            end_row: 1,
            end_col: 0,
            target: Some("https://example.com/b".to_string()),
            location: None,
            display: None,
            tooltip: None,
        });
        b.sheets[0].data_validations.push(DataValidationRule {
            sqref: "B2:B5".to_string(),
            kind: DataValidationKind::Whole,
            operator: Some(DataValidationOperator::GreaterThan),
            formula1: Some("10".to_string()),
            ..Default::default()
        });
        b.sheets[0].conditional_formats.push(ConditionalFormatRule {
            sqref: "B2:B5".to_string(),
            rule_type: "cellIs".to_string(),
            operator: Some("greaterThan".to_string()),
            priority: 1,
            stop_if_true: false,
            formulas: vec!["100".to_string()],
            style: None,
        });
        let mut vba_b = VbaProject::new_empty();
        vba_b.modules.push(VbaModule {
            name: "Module1".to_string(),
            kind: VbaModuleKind::Standard,
            source: "Sub Run()\n    Dim x As Long\n    x = 2\nEnd Sub\n".to_string(),
            bound_sheet_id: None,
            prefix_bytes: Vec::new(),
            module_cookie: 0xFFFF,
            cached_compressed_source: None,
        });
        b.vba_project = Some(vba_b);
        b.evaluate().unwrap();

        let diff = a.diff(&b, &DiffOptions::default());
        assert!(diff.pivot_tables.is_empty());
        assert_eq!(diff.charts.len(), 1);
        assert_eq!(diff.defined_names.len(), 1);
        assert_eq!(diff.vba_modules.len(), 1);
        assert_eq!(diff.vba_modules[0].source_hunks.len(), 1);
        let sheet = &diff.sheets[0];
        assert_eq!(sheet.tables.len(), 1);
        assert_eq!(sheet.comments.len(), 1);
        assert_eq!(sheet.hyperlinks.len(), 1);
        assert_eq!(sheet.data_validations.len(), 1);
        assert_eq!(sheet.conditional_formats.len(), 1);

        let serialized = serde_json::to_string(&diff).unwrap();
        let roundtripped: WorkbookDiff = serde_json::from_str(&serialized).unwrap();
        assert_eq!(diff, roundtripped);

        let cells_only = a.diff(
            &b,
            &DiffOptions {
                compare_objects: false,
                ..Default::default()
            },
        );
        assert!(!cells_only.has_changes());
    }

    #[test]
    fn range_and_sheet_filters_scope_diff() {
        let mut a = wb_with_sheet("First", 5, 5);
        a.add_sheet("Second").unwrap();
        a.set_cell(0, 0, 0, "1".to_string());
        a.set_cell(0, 4, 4, "9".to_string());
        a.set_cell(1, 0, 0, "x".to_string());
        a.evaluate().unwrap();

        let mut b = wb_with_sheet("First", 5, 5);
        b.add_sheet("Second").unwrap();
        b.set_cell(0, 0, 0, "2".to_string());
        b.set_cell(0, 4, 4, "99".to_string());
        b.set_cell(1, 0, 0, "y".to_string());
        b.evaluate().unwrap();

        let diff = a.diff(
            &b,
            &DiffOptions {
                sheets: Some(vec!["first".to_string()]),
                range: Some(CellRange::new(0, 0, 1, 1)),
                ..Default::default()
            },
        );
        assert_eq!(diff.sheets.len(), 1);
        assert_eq!(diff.sheets[0].name, "First");
        assert_eq!(diff.sheets[0].cells.len(), 1);
        assert_eq!(diff.sheets[0].cells[0].a1_ref(), "A1");
    }
}
