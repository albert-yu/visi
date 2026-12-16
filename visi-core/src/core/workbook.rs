#![allow(missing_docs)]
use crate::core::csv_import::parse_csv_sheet;
use crate::core::excel::{WorkbookFormat, detect_workbook_format};
use crate::core::formula::CompiledFormula;
use crate::core::grid_edit::{Axis, GridEdit};
use crate::core::locale::Locale;
use crate::core::parser::col_idx_to_letters;
use crate::core::xlsb::{export_xlsb_data, import_xlsb_with_source};
use crate::core::xlsx::import_xlsx_with_source;
use crate::core::{
    ExcelTable, PivotAggregation, PivotArea, PivotField, PivotFilterField, PivotGrid, PivotSource,
    PivotTable, PivotValueField, VbaModule, VbaModuleKind, VbaProject,
    chart::{Chart, ChartType},
    compute_pivot,
    engine::{CellRef, Context, DataColumn, Dependency, ResultData, Sheet, generate_unique_id},
    validate_vba_module_name,
};
use crate::{Error, ObjectKind};
use std::collections::hash_map::DefaultHasher;
use std::collections::{HashMap, HashSet};
use std::hash::{Hash, Hasher};
use std::io::{Cursor, Seek, Write};
#[cfg(not(target_arch = "wasm32"))]
use std::ops::{Deref, DerefMut};
#[cfg(not(target_arch = "wasm32"))]
use std::path::{Path, PathBuf};

fn resize_table_columns(
    table: &mut ExcelTable,
    new_start_col: usize,
    new_end_col: usize,
    edit: &GridEdit,
) {
    if edit.insert {
        if edit.at > table.start_col && edit.at <= table.end_col {
            let offset = (edit.at - table.start_col).min(table.columns.len());
            for _ in 0..edit.count {
                table.columns.insert(offset, String::new());
            }
        }
    } else {
        let first = edit.at.max(table.start_col);
        let last = (edit.at + edit.count).min(table.end_col + 1);
        if first < last {
            let lo = (first - table.start_col).min(table.columns.len());
            let hi = (last - table.start_col).min(table.columns.len());
            table.columns.drain(lo..hi);
        }
    }
    table
        .columns
        .resize(new_end_col - new_start_col + 1, String::new());
}

pub struct SheetSummary {
    pub name: String,

    pub row_count: usize,

    pub col_count: usize,

    pub formula_count: usize,
}

pub struct WorkbookSummary {
    pub file_name: String,

    pub sheet_count: usize,

    pub chart_count: usize,

    pub sheets: Vec<SheetSummary>,
}

#[doc = "A workbook- or sheet-scoped defined name per ECMA-376 §18.2.5."]
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct DefinedName {
    #[doc = "Name identifier (matched case-insensitively in formulas)."]
    pub name: String,
    #[doc = "Formula or reference expression without a leading `=`."]
    pub formula: String,
    #[doc = "Zero-based sheet index for sheet-scoped names, or `None` for workbook scope."]
    #[serde(default)]
    pub local_sheet_id: Option<usize>,
    #[doc = "Whether this defined name is hidden in Excel's Name Manager."]
    #[serde(default)]
    pub hidden: bool,
    #[doc = "Optional comment attached to the defined name."]
    #[serde(default)]
    pub comment: Option<String>,
}

#[doc = "Summary of an incremental workbook write."]
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct IncrementalWriteReport {
    #[doc = "The package format written."]
    pub format: WorkbookFormat,
    #[doc = "Whether a full package export was required instead of a surgical patch."]
    pub full_rewrite: bool,
    #[doc = "Package part paths modified in place during this write."]
    pub modified_parts: Vec<String>,
    #[doc = "Package part paths newly added during this write."]
    pub added_parts: Vec<String>,
    #[doc = "Package part paths removed during this write."]
    pub removed_parts: Vec<String>,
}

impl IncrementalWriteReport {
    #[doc = "Returns whether any package parts were written or rewritten."]
    pub fn has_changes(&self) -> bool {
        self.full_rewrite
            || !self.modified_parts.is_empty()
            || !self.added_parts.is_empty()
            || !self.removed_parts.is_empty()
    }

    #[doc = "Returns the total number of modified, added, and removed package parts."]
    pub fn changed_part_count(&self) -> usize {
        self.modified_parts.len() + self.added_parts.len() + self.removed_parts.len()
    }
}

#[doc = "Changed cell coordinates on a single worksheet."]
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct SheetChangedCells {
    #[doc = "Name of the worksheet."]
    pub sheet: String,
    #[doc = "Sorted 0-based (row, col) coordinates whose evaluated value or type changed."]
    pub cells: Vec<(usize, usize)>,
}

#[doc = "Summary of a workbook evaluation pass."]
#[derive(Debug, Clone, PartialEq, Eq, serde::Serialize, serde::Deserialize)]
pub struct EvalReport {
    #[doc = "Whether a full workbook recalculation was performed."]
    pub full_recalc: bool,
    #[doc = "Total number of cell evaluations executed."]
    pub evaluated_cells: usize,
    #[doc = "Changed cells grouped by worksheet."]
    pub changed_cells: Vec<SheetChangedCells>,
}

impl EvalReport {
    #[doc = "Returns whether any cell's evaluated value or type changed."]
    pub fn has_changes(&self) -> bool {
        self.changed_cells.iter().any(|s| !s.cells.is_empty())
    }

    #[doc = "Returns the total number of changed cells across all worksheets."]
    pub fn changed_cell_count(&self) -> usize {
        self.changed_cells.iter().map(|s| s.cells.len()).sum()
    }
}

pub(crate) enum SourcePackage {
    Xlsx(crate::core::xlsx::patch::OoxmlSourceState),
    Xlsb(crate::core::xlsb::patch::XlsbSourceState),
}

#[derive(Default)]
pub(crate) struct CalcState {
    graph_initialized: bool,
    last_fingerprint: Option<u64>,
    remote_cell_deps: HashMap<(String, CellRef), HashSet<(u64, CellRef)>>,
    remote_col_deps: HashMap<(String, usize), HashSet<(u64, CellRef)>>,
    col_count_dependents: HashSet<(u64, CellRef)>,
    last_col_counts: Vec<(u64, usize)>,
    last_eval_count: usize,
}

impl CalcState {
    fn clear(&mut self) {
        self.graph_initialized = false;
        self.last_fingerprint = None;
        self.remote_cell_deps.clear();
        self.remote_col_deps.clear();
        self.col_count_dependents.clear();
        self.last_col_counts.clear();
    }

    fn apply_col_count_updates(&mut self, dependent_sheet_id: u64, updates: Vec<(CellRef, bool)>) {
        for (cell, depends) in updates {
            if depends {
                self.col_count_dependents.insert((dependent_sheet_id, cell));
            } else {
                self.col_count_dependents
                    .remove(&(dependent_sheet_id, cell));
            }
        }
    }

    fn apply_remote_diff(
        &mut self,
        dependent_sheet_id: u64,
        ops: Vec<crate::core::engine::sheet::RemoteDepOp>,
    ) {
        use crate::core::engine::sheet::RemoteDepOp;
        for op in ops {
            match op {
                RemoteDepOp::Remove(dep, cell) => match dep {
                    Dependency::Remote {
                        sheet,
                        cell: provider_cell,
                    } => {
                        let key = (sheet.to_ascii_lowercase(), provider_cell);
                        if let Some(set) = self.remote_cell_deps.get_mut(&key) {
                            set.remove(&(dependent_sheet_id, cell));
                            if set.is_empty() {
                                self.remote_cell_deps.remove(&key);
                            }
                        }
                    }
                    Dependency::RemoteColumn { sheet, col } => {
                        let key = (sheet.to_ascii_lowercase(), col);
                        if let Some(set) = self.remote_col_deps.get_mut(&key) {
                            set.remove(&(dependent_sheet_id, cell));
                            if set.is_empty() {
                                self.remote_col_deps.remove(&key);
                            }
                        }
                    }
                    Dependency::Local(_) | Dependency::LocalColumn(_) => {}
                },
                RemoteDepOp::Add(dep, cell) => match dep {
                    Dependency::Remote {
                        sheet,
                        cell: provider_cell,
                    } => {
                        let key = (sheet.to_ascii_lowercase(), provider_cell);
                        self.remote_cell_deps
                            .entry(key)
                            .or_default()
                            .insert((dependent_sheet_id, cell));
                    }
                    Dependency::RemoteColumn { sheet, col } => {
                        let key = (sheet.to_ascii_lowercase(), col);
                        self.remote_col_deps
                            .entry(key)
                            .or_default()
                            .insert((dependent_sheet_id, cell));
                    }
                    Dependency::Local(_) | Dependency::LocalColumn(_) => {}
                },
            }
        }
    }

    fn collect_dependents(
        &self,
        provider_sheet_lower: &str,
        updated_cells: &HashSet<CellRef>,
    ) -> Vec<(u64, CellRef)> {
        let mut out = Vec::new();
        let mut seen_cols: HashSet<usize> = HashSet::new();
        for &cell in updated_cells {
            if let Some(deps) = self
                .remote_cell_deps
                .get(&(provider_sheet_lower.to_string(), cell))
            {
                out.extend(deps.iter().copied());
            }
            if seen_cols.insert(cell.col)
                && let Some(deps) = self
                    .remote_col_deps
                    .get(&(provider_sheet_lower.to_string(), cell.col))
            {
                out.extend(deps.iter().copied());
            }
        }
        out
    }
}

struct PropagationState {
    changed_initial_by_sheet: Vec<HashMap<CellRef, (ResultData, crate::core::CellType)>>,
    eval_seq: u64,
    cell_eval_seq: Vec<HashMap<CellRef, u64>>,
    sheet_change_seq: Vec<u64>,
}

impl PropagationState {
    fn new(sheet_count: usize) -> Self {
        Self {
            changed_initial_by_sheet: vec![HashMap::new(); sheet_count],
            eval_seq: 0,
            cell_eval_seq: vec![HashMap::new(); sheet_count],
            sheet_change_seq: vec![0; sheet_count],
        }
    }
}

#[derive(Default)]
pub struct WorkbookManager {
    pub sheets: Vec<Sheet>,

    pub charts: Vec<Chart>,

    pub pivot_tables: Vec<PivotTable>,

    pub vba_project: Option<VbaProject>,

    pub defined_names: Vec<DefinedName>,

    pub locale: Locale,

    pub date1904: bool,

    pub(crate) source_package: Option<SourcePackage>,

    pub(crate) calc_state: CalcState,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash, PartialOrd, Ord)]
struct CircularNode {
    sheet: usize,
    row: usize,
    col: usize,
}

struct CircularSearch<'a> {
    adjacency: &'a HashMap<CircularNode, Vec<CircularNode>>,
    next_index: usize,
    indices: HashMap<CircularNode, usize>,
    lowlinks: HashMap<CircularNode, usize>,
    stack: Vec<CircularNode>,
    on_stack: HashSet<CircularNode>,
    components: Vec<Vec<CircularNode>>,
}

impl<'a> CircularSearch<'a> {
    fn new(adjacency: &'a HashMap<CircularNode, Vec<CircularNode>>) -> Self {
        Self {
            adjacency,
            next_index: 0,
            indices: HashMap::new(),
            lowlinks: HashMap::new(),
            stack: Vec::new(),
            on_stack: HashSet::new(),
            components: Vec::new(),
        }
    }

    fn visit(&mut self, node: CircularNode) {
        self.indices.insert(node, self.next_index);
        self.lowlinks.insert(node, self.next_index);
        self.next_index += 1;
        self.stack.push(node);
        self.on_stack.insert(node);

        if let Some(edges) = self.adjacency.get(&node) {
            for next in edges {
                if !self.indices.contains_key(next) {
                    self.visit(*next);
                    if let (Some(node_lowlink), Some(next_lowlink)) = (
                        self.lowlinks.get(&node).copied(),
                        self.lowlinks.get(next).copied(),
                    ) {
                        self.lowlinks.insert(node, node_lowlink.min(next_lowlink));
                    }
                } else if self.on_stack.contains(next)
                    && let (Some(node_lowlink), Some(next_index)) = (
                        self.lowlinks.get(&node).copied(),
                        self.indices.get(next).copied(),
                    )
                {
                    self.lowlinks.insert(node, node_lowlink.min(next_index));
                }
            }
        }

        if self.lowlinks.get(&node) == self.indices.get(&node) {
            let mut component = Vec::new();
            while let Some(member) = self.stack.pop() {
                self.on_stack.remove(&member);
                component.push(member);
                if member == node {
                    break;
                }
            }
            component.sort();
            let self_cycle = component.len() == 1
                && self
                    .adjacency
                    .get(&component[0])
                    .is_some_and(|edges| edges.contains(&component[0]));
            if component.len() > 1 || self_cycle {
                self.components.push(component);
            }
        }
    }

    fn finish(mut self) -> Vec<Vec<CircularNode>> {
        let mut nodes: Vec<CircularNode> = self.adjacency.keys().copied().collect();
        nodes.sort();

        for node in nodes {
            if !self.indices.contains_key(&node) {
                self.visit(node);
            }
        }

        self.components.sort();
        self.components
    }
}

fn find_circular_components(
    adjacency: &HashMap<CircularNode, Vec<CircularNode>>,
) -> Vec<Vec<CircularNode>> {
    CircularSearch::new(adjacency).finish()
}

fn pivot_label_literal(text: &str) -> String {
    if text.is_empty() {
        String::new()
    } else if text.starts_with('=')
        || text.parse::<f64>().is_ok()
        || text.eq_ignore_ascii_case("true")
        || text.eq_ignore_ascii_case("false")
    {
        format!("\"{}\"", text)
    } else {
        text.to_string()
    }
}

fn pivot_value_literal(v: &ResultData) -> String {
    match v {
        ResultData::Error(e) => e.clone(),
        other => other.to_string(),
    }
}

fn remove_pivot_field(fields: &mut Vec<PivotField>, column: &str) -> bool {
    let before = fields.len();
    fields.retain(|f| !f.column.eq_ignore_ascii_case(column));
    before != fields.len()
}

impl WorkbookManager {
    pub fn load_bytes(buffer: &[u8]) -> crate::Result<Self> {
        let ((imported_sheets, charts, pivot_tables, vba_project), defined_names, source_package) =
            match detect_workbook_format(buffer)? {
                WorkbookFormat::Xlsx => {
                    let (data, defined_names, source) = import_xlsx_with_source(buffer)?;
                    (data, defined_names, Some(SourcePackage::Xlsx(source)))
                }
                WorkbookFormat::Xlsb => {
                    let (data, source) = import_xlsb_with_source(buffer)?;
                    (data, Vec::new(), Some(SourcePackage::Xlsb(source)))
                }
            };

        let locale = Locale::default();
        let mut sheets: Vec<Sheet> = imported_sheets.into_iter().map(|it| it.sheet).collect();
        let date1904 = sheets.first().is_some_and(|s| s.date1904);
        for sheet in &mut sheets {
            sheet.locale = locale.clone();
        }
        Ok(Self {
            sheets,
            charts,
            pivot_tables,
            vba_project,
            defined_names,
            locale,
            date1904,
            source_package,
            calc_state: CalcState::default(),
        })
    }

    pub fn add_defined_name(&mut self, defined_name: DefinedName) {
        if let Some(existing) = self.defined_names.iter_mut().find(|d| {
            d.name.eq_ignore_ascii_case(&defined_name.name)
                && d.local_sheet_id == defined_name.local_sheet_id
        }) {
            *existing = defined_name;
        } else {
            self.defined_names.push(defined_name);
        }
    }

    pub fn remove_defined_name(&mut self, name: &str, local_sheet_id: Option<usize>) -> bool {
        let before = self.defined_names.len();
        self.defined_names
            .retain(|d| !(d.name.eq_ignore_ascii_case(name) && d.local_sheet_id == local_sheet_id));
        self.defined_names.len() != before
    }

    fn validate_xlsb_export(&self) -> crate::Result<()> {
        if !self.charts.is_empty() {
            return Err(Error::Xlsb(
                "charts are not supported in XLSB output".to_string(),
            ));
        }
        if !self.pivot_tables.is_empty() {
            return Err(Error::Xlsb(
                "pivot tables are not supported in XLSB output".to_string(),
            ));
        }
        if self.vba_project.is_some() {
            return Err(Error::Xlsb(
                "VBA projects are not supported in XLSB output".to_string(),
            ));
        }
        if self.sheets.iter().any(|sheet| !sheet.tables.is_empty()) {
            return Err(Error::Xlsb(
                "Excel tables are not supported in XLSB output".to_string(),
            ));
        }
        Ok(())
    }

    pub fn save_bytes(&self) -> crate::Result<Vec<u8>> {
        self.save_bytes_as(WorkbookFormat::Xlsx)
    }

    pub fn save_bytes_as(&self, format: WorkbookFormat) -> crate::Result<Vec<u8>> {
        match format {
            WorkbookFormat::Xlsx => {
                if let Some(SourcePackage::Xlsx(ref source)) = self.source_package
                    && source.can_patch_surgically(&self.sheets)
                {
                    return source
                        .patch_to_bytes(
                            &self.sheets,
                            &self.charts,
                            &self.pivot_tables,
                            self.vba_project.as_ref(),
                            &self.defined_names,
                        )
                        .map_err(Error::Xlsx);
                }
                crate::core::xlsx::export_xlsx_data_with_defined_names(
                    &self.sheets,
                    &self.charts,
                    &self.pivot_tables,
                    self.vba_project.as_ref(),
                    &self.defined_names,
                )
            }
            WorkbookFormat::Xlsb => {
                self.validate_xlsb_export()?;
                if let Some(SourcePackage::Xlsb(ref source)) = self.source_package
                    && source.can_patch_surgically(&self.sheets)
                {
                    return source.patch_to_bytes(&self.sheets).map_err(Error::Xlsb);
                }
                export_xlsb_data(&self.sheets)
            }
        }
    }

    pub fn has_incremental_baseline(&self) -> bool {
        self.source_package.is_some()
    }

    pub fn baseline_format(&self) -> Option<WorkbookFormat> {
        match self.source_package.as_ref()? {
            SourcePackage::Xlsx(_) => Some(WorkbookFormat::Xlsx),
            SourcePackage::Xlsb(_) => Some(WorkbookFormat::Xlsb),
        }
    }

    pub fn has_pending_changes(&self) -> bool {
        match self.source_package.as_ref() {
            None => true,
            Some(SourcePackage::Xlsx(source)) => source.has_pending_changes(
                &self.sheets,
                &self.charts,
                &self.pivot_tables,
                self.vba_project.as_ref(),
                &self.defined_names,
            ),
            Some(SourcePackage::Xlsb(source)) => source.has_pending_changes(&self.sheets),
        }
    }

    pub fn write_incremental<W: Write + Seek>(
        &mut self,
        writer: W,
        format: WorkbookFormat,
    ) -> crate::Result<IncrementalWriteReport> {
        match format {
            WorkbookFormat::Xlsx => {
                if let Some(SourcePackage::Xlsx(ref mut source)) = self.source_package
                    && source.can_patch_surgically(&self.sheets)
                {
                    let diff = source
                        .apply_patch(
                            &self.sheets,
                            &self.charts,
                            &self.pivot_tables,
                            self.vba_project.as_ref(),
                            &self.defined_names,
                        )
                        .map_err(Error::Xlsx)?;
                    source.write_to(writer).map_err(Error::Xlsx)?;
                    return Ok(IncrementalWriteReport {
                        format,
                        full_rewrite: false,
                        modified_parts: diff.modified,
                        added_parts: diff.added,
                        removed_parts: diff.removed,
                    });
                }
                let bytes = crate::core::xlsx::export_xlsx_data_with_defined_names(
                    &self.sheets,
                    &self.charts,
                    &self.pivot_tables,
                    self.vba_project.as_ref(),
                    &self.defined_names,
                )?;
                let source = crate::core::xlsx::capture_source_state_from_bytes(
                    &bytes,
                    &self.sheets,
                    &self.charts,
                    &self.pivot_tables,
                    self.vba_project.as_ref(),
                )?;
                let mut writer = writer;
                writer.write_all(&bytes)?;
                self.source_package = Some(SourcePackage::Xlsx(source));
                Ok(IncrementalWriteReport {
                    format,
                    full_rewrite: true,
                    modified_parts: Vec::new(),
                    added_parts: Vec::new(),
                    removed_parts: Vec::new(),
                })
            }
            WorkbookFormat::Xlsb => {
                self.validate_xlsb_export()?;
                if let Some(SourcePackage::Xlsb(ref mut source)) = self.source_package
                    && source.can_patch_surgically(&self.sheets)
                {
                    let diff = source.apply_patch(&self.sheets).map_err(Error::Xlsb)?;
                    source.write_to(writer).map_err(Error::Xlsb)?;
                    return Ok(IncrementalWriteReport {
                        format,
                        full_rewrite: false,
                        modified_parts: diff.modified,
                        added_parts: diff.added,
                        removed_parts: diff.removed,
                    });
                }
                let pkg = crate::core::xlsb::export_xlsb_package(&self.sheets)?;
                let source = crate::core::xlsb::patch::XlsbSourceState::capture(pkg, &self.sheets)
                    .map_err(Error::Xlsb)?;
                source.write_to(writer).map_err(Error::Xlsb)?;
                self.source_package = Some(SourcePackage::Xlsb(source));
                Ok(IncrementalWriteReport {
                    format,
                    full_rewrite: true,
                    modified_parts: Vec::new(),
                    added_parts: Vec::new(),
                    removed_parts: Vec::new(),
                })
            }
        }
    }

    pub fn save_incremental_bytes(
        &mut self,
        format: WorkbookFormat,
    ) -> crate::Result<(Vec<u8>, IncrementalWriteReport)> {
        let mut cursor = Cursor::new(Vec::new());
        let report = self.write_incremental(&mut cursor, format)?;
        Ok((cursor.into_inner(), report))
    }

    #[cfg(not(target_arch = "wasm32"))]
    pub fn load_path(path: impl AsRef<Path>) -> crate::Result<Self> {
        let bytes = std::fs::read(path.as_ref())?;
        Self::load_bytes(&bytes)
    }

    #[cfg(not(target_arch = "wasm32"))]
    pub fn save_incremental_to_path(
        &mut self,
        path: impl AsRef<Path>,
    ) -> crate::Result<IncrementalWriteReport> {
        let path = path.as_ref();
        let format = WorkbookFormat::from_path(path).ok_or_else(|| {
            Error::InvalidArgument(format!(
                "cannot infer workbook format from '{}'; use a .xlsx, .xlsm, or .xlsb extension",
                path.display()
            ))
        })?;
        let (bytes, report) = self.save_incremental_bytes(format)?;
        if let Some(parent) = path.parent()
            && !parent.as_os_str().is_empty()
        {
            std::fs::create_dir_all(parent)?;
        }
        std::fs::write(path, bytes)?;
        Ok(report)
    }

    pub fn from_csv_bytes(buffer: &[u8], sheet_name: &str) -> crate::Result<Self> {
        let locale = Locale::default();
        let sheet = parse_csv_sheet(buffer, sheet_name, None, &locale)?;
        Ok(Self {
            sheets: vec![sheet],
            charts: Vec::new(),
            pivot_tables: Vec::new(),
            vba_project: None,
            defined_names: Vec::new(),
            locale,
            date1904: false,
            source_package: None,
            calc_state: CalcState::default(),
        })
    }

    pub fn import_csv_bytes(
        &mut self,
        buffer: &[u8],
        sheet_name: &str,
        replace_existing: bool,
    ) -> crate::Result<usize> {
        let existing = self
            .sheets
            .iter()
            .position(|sheet| sheet.name.eq_ignore_ascii_case(sheet_name));

        match (existing, replace_existing) {
            (Some(_), false) => Err(Error::AlreadyExists {
                kind: ObjectKind::Sheet,
                name: sheet_name.to_string(),
            }),
            (None, true) => Err(Error::not_found_among(
                ObjectKind::Sheet,
                sheet_name.to_string(),
                self.sheets.iter().map(|sheet| sheet.name.clone()).collect(),
            )),
            (Some(index), true) => {
                let name = self.sheets[index].name.clone();
                let id = self.sheets[index].id;
                self.sheets[index] = parse_csv_sheet(buffer, &name, Some(id), &self.locale)?;
                self.calc_state.clear();
                Ok(index)
            }
            (None, false) => {
                let sheet = parse_csv_sheet(buffer, sheet_name, None, &self.locale)?;
                self.sheets.push(sheet);
                Ok(self.sheets.len() - 1)
            }
        }
    }

    pub fn new_empty() -> crate::Result<Self> {
        let locale = Locale::default();
        let mut wb = Self {
            sheets: Vec::new(),
            charts: Vec::new(),
            pivot_tables: Vec::new(),
            vba_project: None,
            defined_names: Vec::new(),
            locale,
            date1904: false,
            source_package: None,
            calc_state: CalcState::default(),
        };
        wb.add_sheet("Sheet1")?;
        Ok(wb)
    }

    pub fn set_locale(&mut self, locale: Locale) {
        self.locale = locale.clone();
        for sheet in &mut self.sheets {
            sheet.locale = locale.clone();
        }
    }

    pub fn detect_circular_references(&self) -> Vec<Vec<String>> {
        let mut formula_nodes = Vec::new();
        let mut formula_set = HashSet::new();
        let mut formulas_by_column: HashMap<(usize, usize), Vec<CircularNode>> = HashMap::new();

        for (sheet_idx, sheet) in self.sheets.iter().enumerate() {
            for col in 0..sheet.col_count() {
                for row in 0..sheet.row_count() {
                    let cell = CellRef::new(row, col);
                    if sheet.get_src(&cell).is_some_and(|src| src.starts_with('=')) {
                        let node = CircularNode {
                            sheet: sheet_idx,
                            row,
                            col,
                        };
                        formula_nodes.push(node);
                        formula_set.insert(node);
                        formulas_by_column
                            .entry((sheet_idx, col))
                            .or_default()
                            .push(node);
                    }
                }
            }
        }

        for nodes in formulas_by_column.values_mut() {
            nodes.sort();
        }

        let sheet_indices_by_name: HashMap<String, usize> = self
            .sheets
            .iter()
            .enumerate()
            .map(|(idx, sheet)| (sheet.name.to_lowercase(), idx))
            .collect();
        let mut adjacency: HashMap<CircularNode, Vec<CircularNode>> = formula_nodes
            .iter()
            .copied()
            .map(|node| (node, Vec::new()))
            .collect();

        for node in &formula_nodes {
            let deps = self.formula_dependencies(*node);
            let mut edges = Vec::new();

            for dep in deps {
                match dep {
                    Dependency::Local(cell) => {
                        let candidate = CircularNode {
                            sheet: node.sheet,
                            row: cell.row,
                            col: cell.col,
                        };
                        if formula_set.contains(&candidate) {
                            edges.push(candidate);
                        }
                    }
                    Dependency::Remote { sheet, cell } => {
                        if let Some(sheet_idx) = sheet_indices_by_name.get(&sheet.to_lowercase()) {
                            let candidate = CircularNode {
                                sheet: *sheet_idx,
                                row: cell.row,
                                col: cell.col,
                            };
                            if formula_set.contains(&candidate) {
                                edges.push(candidate);
                            }
                        }
                    }
                    Dependency::LocalColumn(col) => {
                        if let Some(nodes) = formulas_by_column.get(&(node.sheet, col)) {
                            edges.extend(nodes.iter().copied());
                        }
                    }
                    Dependency::RemoteColumn { sheet, col } => {
                        if let Some(sheet_idx) = sheet_indices_by_name.get(&sheet.to_lowercase())
                            && let Some(nodes) = formulas_by_column.get(&(*sheet_idx, col))
                        {
                            edges.extend(nodes.iter().copied());
                        }
                    }
                }
            }

            edges.sort();
            edges.dedup();
            if let Some(slot) = adjacency.get_mut(node) {
                *slot = edges;
            }
        }

        find_circular_components(&adjacency)
            .into_iter()
            .map(|cycle| {
                cycle
                    .into_iter()
                    .map(|node| self.circular_node_label(node))
                    .collect()
            })
            .collect()
    }

    fn formula_dependencies(&self, node: CircularNode) -> Vec<Dependency> {
        let Some(sheet) = self.sheets.get(node.sheet) else {
            return Vec::new();
        };
        let cell = CellRef::new(node.row, node.col);
        let Some(src) = sheet.get_src(&cell) else {
            return Vec::new();
        };

        let mut context = Context::new();
        for (idx, other_sheet) in self.sheets.iter().enumerate() {
            if idx != node.sheet {
                context.add_table(other_sheet.name.clone(), other_sheet);
            }
        }
        context.pivot_tables = &self.pivot_tables;
        context.defined_names = &self.defined_names;
        context.sheet_order = self.sheets.iter().map(|sheet| sheet.name.clone()).collect();

        let sheets_for_compilation = sheet.get_all_sheets_for_compilation(Some(&context));
        let compiled = crate::core::parser::compile_formula(src, &sheets_for_compilation);
        let eval_src = crate::core::parser::serialize_formula(&compiled, &sheets_for_compilation);
        sheet
            .eval_with_row(&eval_src, Some(&context), Some(node.row), Some(node.col))
            .map(|(_, deps)| deps)
            .unwrap_or_default()
    }

    fn circular_node_label(&self, node: CircularNode) -> String {
        let sheet_name = self
            .sheets
            .get(node.sheet)
            .map(|sheet| sheet.name.as_str())
            .unwrap_or("");
        format!(
            "{}!{}{}",
            sheet_name,
            crate::core::parser::col_idx_to_letters(node.col),
            node.row + 1
        )
    }

    pub fn evaluate(&mut self) -> crate::Result<()> {
        self.evaluate_inner(false, false)?;
        Ok(())
    }

    pub fn evaluate_full(&mut self) -> crate::Result<()> {
        self.evaluate_inner(false, true)?;
        Ok(())
    }

    pub fn evaluate_with_macros(&mut self) -> crate::Result<()> {
        self.evaluate_inner(true, false)?;
        Ok(())
    }

    pub fn evaluate_with_macros_full(&mut self) -> crate::Result<()> {
        self.evaluate_inner(true, true)?;
        Ok(())
    }

    pub fn evaluate_incremental(&mut self) -> crate::Result<EvalReport> {
        self.evaluate_inner(false, false)
    }

    pub fn evaluate_incremental_with_macros(&mut self) -> crate::Result<EvalReport> {
        self.evaluate_inner(true, false)
    }

    pub fn invalidate_calc_cache(&mut self) {
        self.calc_state.clear();
    }

    pub fn referenced_vba_udfs(&self) -> Vec<String> {
        let Some(project) = self.vba_project.as_ref() else {
            return Vec::new();
        };
        let udfs = crate::core::vba::public_udf_names(project);
        if udfs.is_empty() {
            return Vec::new();
        }
        let udf_upper: std::collections::HashMap<String, String> = udfs
            .into_iter()
            .map(|n| (n.to_ascii_uppercase(), n))
            .collect();
        let mut found: std::collections::BTreeSet<String> = std::collections::BTreeSet::new();
        for sheet in &self.sheets {
            for r in 0..sheet.row_count() {
                for c in 0..sheet.col_count() {
                    if let Some(src) = sheet.get_src(&CellRef::new(r, c))
                        && let Some(body) = src.strip_prefix('=')
                        && let Ok(ast) = crate::core::parser::parse_excel_formula(body)
                    {
                        collect_called_udfs(&ast, &udf_upper, &mut found);
                    }
                }
            }
        }
        found.into_iter().collect()
    }

    fn calc_fingerprint(&self, enable_macros: bool) -> u64 {
        let mut h = DefaultHasher::new();
        enable_macros.hash(&mut h);
        self.date1904.hash(&mut h);
        self.locale.code.hash(&mut h);
        format!("{:?}", self.locale.date_order).hash(&mut h);
        self.locale.primary_date_sep.hash(&mut h);
        self.locale.lcid.hash(&mut h);
        self.locale.two_digit_year_pivot.hash(&mut h);
        self.locale.default_year.hash(&mut h);

        self.sheets.len().hash(&mut h);
        for sheet in &self.sheets {
            sheet.id.hash(&mut h);
            sheet.name.hash(&mut h);
            sheet.date1904.hash(&mut h);
            sheet.structural_epoch.hash(&mut h);
            sheet.tables.len().hash(&mut h);
            for t in &sheet.tables {
                t.id.hash(&mut h);
                t.name.hash(&mut h);
                t.sheet_id.hash(&mut h);
                t.start_row.hash(&mut h);
                t.start_col.hash(&mut h);
                t.end_row.hash(&mut h);
                t.end_col.hash(&mut h);
                t.has_header_row.hash(&mut h);
                t.has_totals_row.hash(&mut h);
                t.has_insert_row.hash(&mut h);
                t.columns.hash(&mut h);
            }
        }

        self.defined_names.len().hash(&mut h);
        for dn in &self.defined_names {
            dn.name.hash(&mut h);
            dn.formula.hash(&mut h);
            dn.local_sheet_id.hash(&mut h);
        }

        self.pivot_tables.len().hash(&mut h);
        for pt in &self.pivot_tables {
            pt.id.hash(&mut h);
            pt.name.hash(&mut h);
            pt.dest_sheet_id.hash(&mut h);
            pt.dest_row.hash(&mut h);
            pt.dest_col.hash(&mut h);
            pt.grand_totals_row.hash(&mut h);
            pt.grand_totals_col.hash(&mut h);
            pt.last_output_end_row.hash(&mut h);
            pt.last_output_end_col.hash(&mut h);
            format!("{:?}", pt.source).hash(&mut h);
            pt.row_fields.len().hash(&mut h);
            for f in &pt.row_fields {
                f.column.hash(&mut h);
                f.subtotal.hash(&mut h);
            }
            pt.col_fields.len().hash(&mut h);
            for f in &pt.col_fields {
                f.column.hash(&mut h);
                f.subtotal.hash(&mut h);
            }
            pt.value_fields.len().hash(&mut h);
            for f in &pt.value_fields {
                f.column.hash(&mut h);
                format!("{:?}", f.aggregation).hash(&mut h);
                f.custom_name.hash(&mut h);
            }
            pt.filter_fields.len().hash(&mut h);
            for f in &pt.filter_fields {
                f.column.hash(&mut h);
                f.selected_values.hash(&mut h);
                f.multiple_selection.hash(&mut h);
            }
        }

        if enable_macros && let Some(vba) = &self.vba_project {
            vba.modules.len().hash(&mut h);
            for m in &vba.modules {
                m.name.hash(&mut h);
                format!("{:?}", m.kind).hash(&mut h);
                m.source.hash(&mut h);
                m.bound_sheet_id.hash(&mut h);
            }
        }

        h.finish()
    }

    fn propagate_dirty_sheets(
        &mut self,
        enable_macros: bool,
        sheet_order: &[String],
        sheet_id_to_idx: &HashMap<u64, usize>,
        prop: &mut PropagationState,
    ) {
        let max_passes = (self.sheets.len() * 4).max(16);

        for _pass in 0..max_passes {
            let mut any_committed = false;
            for i in 0..self.sheets.len() {
                if !self.sheets[i].has_dirty_cells() {
                    continue;
                }
                any_committed = true;

                let sheet_id = self.sheets[i].id;
                let sheet_name_lower = self.sheets[i].name.to_ascii_lowercase();
                let vba_ref = if enable_macros {
                    self.vba_project.as_ref()
                } else {
                    None
                };

                let details = {
                    let (left, right) = self.sheets.split_at_mut(i);
                    let (target_sheet, right_tail) = right.split_first_mut().unwrap();

                    let mut context = Context::new();
                    for s in left.iter() {
                        context.add_table(s.name.clone(), s);
                    }
                    for s in right_tail.iter() {
                        context.add_table(s.name.clone(), s);
                    }
                    context.pivot_tables = &self.pivot_tables;
                    context.defined_names = &self.defined_names;
                    context.sheet_order = sheet_order.to_vec();
                    context.vba_project = vba_ref;

                    target_sheet.commit_with_details(Some(&context))
                };

                if let Ok(details) = details {
                    prop.eval_seq += 1;
                    let seq = prop.eval_seq;
                    for &cell in &details.updated_cells {
                        prop.cell_eval_seq[i].insert(cell, seq);
                    }
                    if !details.changed_initial.is_empty() || !details.propagated_cells.is_empty() {
                        prop.sheet_change_seq[i] = seq;
                    }
                    self.calc_state.last_eval_count += details.eval_count;
                    for (cell, snapshot) in details.changed_initial {
                        prop.changed_initial_by_sheet[i]
                            .entry(cell)
                            .or_insert(snapshot);
                    }
                    self.calc_state
                        .apply_remote_diff(sheet_id, details.remote_dep_ops);
                    self.calc_state
                        .apply_col_count_updates(sheet_id, details.col_count_dep_updates);
                    let dependents = self
                        .calc_state
                        .collect_dependents(&sheet_name_lower, &details.propagated_cells);
                    for (dep_sheet_id, dep_cell) in dependents {
                        if let Some(&dep_idx) = sheet_id_to_idx.get(&dep_sheet_id)
                            && dep_idx != i
                        {
                            self.sheets[dep_idx].mark_cell_dirty(dep_cell);
                        }
                    }
                }
            }

            if !any_committed || !self.sheets.iter().any(|s| s.has_dirty_cells()) {
                break;
            }
        }
    }

    fn evaluate_inner(
        &mut self,
        enable_macros: bool,
        force_full: bool,
    ) -> crate::Result<EvalReport> {
        if self.sheets.is_empty() {
            self.calc_state.clear();
            return Ok(EvalReport {
                full_recalc: force_full,
                evaluated_cells: 0,
                changed_cells: Vec::new(),
            });
        }

        let fingerprint = self.calc_fingerprint(enable_macros);
        let needs_full = force_full
            || !self.calc_state.graph_initialized
            || self.calc_state.last_fingerprint != Some(fingerprint);

        let sheet_order: Vec<String> = self.sheets.iter().map(|s| s.name.clone()).collect();
        let sheet_id_to_idx: HashMap<u64, usize> = self
            .sheets
            .iter()
            .enumerate()
            .map(|(idx, s)| (s.id, idx))
            .collect();
        let mut prop = PropagationState::new(self.sheets.len());

        self.calc_state.last_eval_count = 0;

        if needs_full {
            self.calc_state.clear();
            for sheet in &mut self.sheets {
                sheet.prune_out_of_bounds_dependencies();
                sheet.mark_all_dirty();
            }
            self.propagate_dirty_sheets(enable_macros, &sheet_order, &sheet_id_to_idx, &mut prop);
        } else {
            let current_col_counts: Vec<(u64, usize)> =
                self.sheets.iter().map(|s| (s.id, s.col_count())).collect();
            if current_col_counts != self.calc_state.last_col_counts
                && !self.calc_state.col_count_dependents.is_empty()
            {
                let deps: Vec<(u64, CellRef)> = self
                    .calc_state
                    .col_count_dependents
                    .iter()
                    .copied()
                    .collect();
                for (dep_sheet_id, dep_cell) in deps {
                    if let Some(&dep_idx) = sheet_id_to_idx.get(&dep_sheet_id) {
                        self.sheets[dep_idx].mark_cell_dirty(dep_cell);
                    }
                }
            }
            if self.sheets.iter().any(|s| s.has_dirty_cells()) {
                self.propagate_dirty_sheets(
                    enable_macros,
                    &sheet_order,
                    &sheet_id_to_idx,
                    &mut prop,
                );
            }
        }

        if self.sheets.iter().any(|s| !s.volatile_cells.is_empty()) {
            let mut any_volatile_marked = false;
            for i in 0..self.sheets.len() {
                if self.sheets[i].volatile_cells.is_empty() {
                    continue;
                }
                let latest_other_change = prop
                    .sheet_change_seq
                    .iter()
                    .enumerate()
                    .filter(|&(j, _)| j != i)
                    .map(|(_, &s)| s)
                    .max()
                    .unwrap_or(0);
                let eval_map = &prop.cell_eval_seq[i];
                if self.sheets[i].mark_volatile_dirty_where(|cell| match eval_map.get(&cell) {
                    None => true,
                    Some(&seq) => enable_macros && seq < latest_other_change,
                }) {
                    any_volatile_marked = true;
                }
            }
            if any_volatile_marked {
                self.propagate_dirty_sheets(
                    enable_macros,
                    &sheet_order,
                    &sheet_id_to_idx,
                    &mut prop,
                );
            }
        }

        self.calc_state.graph_initialized = true;
        self.calc_state.last_fingerprint = Some(self.calc_fingerprint(enable_macros));
        self.calc_state.last_col_counts =
            self.sheets.iter().map(|s| (s.id, s.col_count())).collect();

        let mut changed_cells = Vec::new();
        for (idx, initial_map) in prop.changed_initial_by_sheet.into_iter().enumerate() {
            let sheet = &self.sheets[idx];
            let mut cells: Vec<(usize, usize)> = initial_map
                .into_iter()
                .filter_map(|(cell, (init_val, init_type))| {
                    let final_val = sheet.get_result_data(&cell);
                    let final_type = sheet.get_cell_type(&cell);
                    if !init_val.exact_eq(&final_val) || init_type != final_type {
                        Some((cell.row, cell.col))
                    } else {
                        None
                    }
                })
                .collect();
            if !cells.is_empty() {
                cells.sort_unstable();
                changed_cells.push(SheetChangedCells {
                    sheet: sheet.name.clone(),
                    cells,
                });
            }
        }

        Ok(EvalReport {
            full_recalc: needs_full,
            evaluated_cells: self.calc_state.last_eval_count,
            changed_cells,
        })
    }

    pub(crate) fn call_worksheet_function(
        &self,
        name: &str,
        args: &[crate::core::parser::Expr],
    ) -> Result<ResultData, crate::core::EngineError> {
        let Some(host) = self.sheets.first() else {
            return Err(crate::core::EngineError::EvalError(
                crate::core::EvalError::UnknownFunction("no worksheets".to_string()),
            ));
        };
        let mut context = Context::new();
        for s in &self.sheets {
            context.add_table(s.name.clone(), s);
        }
        context.pivot_tables = &self.pivot_tables;
        context.defined_names = &self.defined_names;
        context.sheet_order = self.sheets.iter().map(|s| s.name.clone()).collect();
        host.call_worksheet_function(name, args, Some(&context))
    }

    pub fn find_sheet_index(&self, name_opt: Option<&str>) -> crate::Result<usize> {
        if self.sheets.is_empty() {
            return Err(Error::EmptyWorkbook);
        }

        match name_opt {
            Some(name) => {
                if let Some(idx) = self
                    .sheets
                    .iter()
                    .position(|s| s.name.eq_ignore_ascii_case(name))
                {
                    Ok(idx)
                } else {
                    let available: Vec<String> =
                        self.sheets.iter().map(|s| s.name.clone()).collect();
                    Err(Error::not_found_among(
                        ObjectKind::Sheet,
                        name.to_string(),
                        available,
                    ))
                }
            }
            None => Ok(0),
        }
    }

    pub fn get_summary(&self, file_name: &str) -> WorkbookSummary {
        let sheet_summaries = self
            .sheets
            .iter()
            .map(|sheet| {
                let row_count = sheet.row_count();
                let col_count = sheet.col_count();
                let mut formula_count = 0;

                for col in &sheet.columns {
                    for src in &col.src {
                        if src.starts_with('=') {
                            formula_count += 1;
                        }
                    }
                }

                SheetSummary {
                    name: sheet.name.clone(),
                    row_count,
                    col_count,
                    formula_count,
                }
            })
            .collect();

        WorkbookSummary {
            file_name: file_name.to_string(),
            sheet_count: self.sheets.len(),
            chart_count: self.charts.len(),
            sheets: sheet_summaries,
        }
    }

    pub fn diff(
        &self,
        other: &WorkbookManager,
        options: &crate::core::diff::DiffOptions,
    ) -> crate::core::diff::WorkbookDiff {
        crate::core::diff::diff_workbooks(self, other, options)
    }

    pub fn ensure_capacity(&mut self, sheet_idx: usize, target_row: usize, target_col: usize) {
        if sheet_idx >= self.sheets.len() {
            return;
        }
        self.sheets[sheet_idx].ensure_capacity(target_row, target_col);
    }

    pub fn set_cell_style(
        &mut self,
        sheet_name: Option<&str>,
        row: usize,
        col: usize,
        style: crate::core::CellStyle,
    ) -> crate::Result<()> {
        let sheet_idx = self.find_sheet_index(sheet_name)?;
        self.sheets[sheet_idx].update_cell_style(row, col, |s| s.merge(&style));
        Ok(())
    }

    pub fn set_range_style(
        &mut self,
        sheet_name: Option<&str>,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
        style: crate::core::CellStyle,
    ) -> crate::Result<()> {
        if end_row < start_row || end_col < start_col {
            return Err(Error::InvalidRange(
                "range end must not precede its start".to_string(),
            ));
        }
        let sheet_idx = self.find_sheet_index(sheet_name)?;
        for r in start_row..=end_row {
            for c in start_col..=end_col {
                self.sheets[sheet_idx].update_cell_style(r, c, |s| s.merge(&style));
            }
        }
        Ok(())
    }

    pub fn get_cell_style(
        &self,
        sheet_name: Option<&str>,
        row: usize,
        col: usize,
    ) -> crate::Result<Option<crate::core::CellStyle>> {
        let sheet_idx = self.find_sheet_index(sheet_name)?;
        Ok(self.sheets[sheet_idx].get_cell_style(row, col).cloned())
    }

    pub fn set_table_style(&mut self, table_name: &str, style_name: &str) -> crate::Result<()> {
        for sheet in &mut self.sheets {
            for table in &mut sheet.tables {
                if table.name.eq_ignore_ascii_case(table_name) {
                    table.set_style_name(Some(style_name.to_string()));
                    return Ok(());
                }
            }
        }
        Err(Error::not_found(ObjectKind::Table, table_name.to_string()))
    }

    pub fn get_table_style(&self, table_name: &str) -> crate::Result<Option<String>> {
        for sheet in &self.sheets {
            for table in &sheet.tables {
                if table.name.eq_ignore_ascii_case(table_name) {
                    return Ok(table.style_name.clone());
                }
            }
        }
        Err(Error::not_found(ObjectKind::Table, table_name.to_string()))
    }

    pub fn set_cell(&mut self, sheet_idx: usize, row: usize, col: usize, value: String) {
        self.ensure_capacity(sheet_idx, row, col);
        let sheet = &mut self.sheets[sheet_idx];
        sheet.set_cell_src(row, col, value);
    }

    pub fn set_cell_with_type(
        &mut self,
        sheet_idx: usize,
        row: usize,
        col: usize,
        value: String,
        cell_type: crate::core::CellType,
    ) {
        self.ensure_capacity(sheet_idx, row, col);
        let sheet = &mut self.sheets[sheet_idx];
        sheet.set_cell_with_type(row, col, value, cell_type);
    }

    pub fn set_cell_type(
        &mut self,
        sheet_idx: usize,
        row: usize,
        col: usize,
        cell_type: crate::core::CellType,
    ) {
        self.ensure_capacity(sheet_idx, row, col);
        let sheet = &mut self.sheets[sheet_idx];
        sheet.set_cell_type(row, col, cell_type);
    }

    pub fn get_cell_type(&self, sheet_idx: usize, row: usize, col: usize) -> crate::core::CellType {
        if let Some(sheet) = self.sheets.get(sheet_idx) {
            sheet.get_cell_type(&crate::core::CellRef::new(row, col))
        } else {
            crate::core::CellType::Empty
        }
    }

    pub fn insert_row(&mut self, sheet_idx: usize, row_idx: usize) -> crate::Result<()> {
        let sheet = &self.sheets[sheet_idx];
        let at = row_idx.min(sheet.row_count());
        let edit = GridEdit::insert_row(sheet.id, at);
        self.apply_grid_edit(edit, &[], |wb| wb.sheets[sheet_idx].insert_row(at));
        self.evaluate()
    }

    pub fn delete_row(&mut self, sheet_idx: usize, row_idx: usize) -> crate::Result<()> {
        let sheet = &self.sheets[sheet_idx];
        if row_idx >= sheet.row_count() {
            return Err(Error::OutOfBounds {
                what: "row",
                index: row_idx,
                len: sheet.row_count(),
            });
        }
        let edit = GridEdit::delete_row(sheet.id, row_idx);
        self.apply_grid_edit(edit, &[], |wb| wb.sheets[sheet_idx].delete_row(row_idx));
        self.evaluate()
    }

    pub fn insert_col(&mut self, sheet_idx: usize, col_idx: usize) -> crate::Result<()> {
        let sheet = &self.sheets[sheet_idx];
        let at = col_idx.min(sheet.col_count());
        let edit = GridEdit::insert_col(sheet.id, at);
        self.apply_grid_edit(edit, &[], |wb| wb.sheets[sheet_idx].insert_col(at));
        self.evaluate()
    }

    pub fn delete_col(&mut self, sheet_idx: usize, col_idx: usize) -> crate::Result<()> {
        let sheet = &self.sheets[sheet_idx];
        if col_idx >= sheet.col_count() {
            return Err(Error::OutOfBounds {
                what: "column",
                index: col_idx,
                len: sheet.col_count(),
            });
        }
        let deleted_col_ids = vec![sheet.columns()[col_idx].id];
        let edit = GridEdit::delete_col(sheet.id, col_idx);
        self.apply_grid_edit(edit, &deleted_col_ids, |wb| {
            wb.sheets[sheet_idx].delete_col(col_idx)
        });
        self.evaluate()
    }

    pub fn insert_cells_shift_down(
        &mut self,
        sheet_idx: usize,
        row: usize,
        first_col: usize,
        last_col: usize,
        count: usize,
    ) -> crate::Result<()> {
        let sheet = &self.sheets[sheet_idx];
        let edit = GridEdit::band_rows(sheet.id, row, count, first_col, last_col, true);
        self.apply_grid_edit(edit, &[], |wb| {
            wb.sheets[sheet_idx].insert_cells_shift_down(row, first_col, last_col, count)
        });
        self.evaluate()
    }

    pub fn delete_cells_shift_up(
        &mut self,
        sheet_idx: usize,
        row: usize,
        first_col: usize,
        last_col: usize,
        count: usize,
    ) -> crate::Result<()> {
        let sheet = &self.sheets[sheet_idx];
        let edit = GridEdit::band_rows(sheet.id, row, count, first_col, last_col, false);
        self.apply_grid_edit(edit, &[], |wb| {
            wb.sheets[sheet_idx].delete_cells_shift_up(row, first_col, last_col, count)
        });
        self.evaluate()
    }

    fn apply_grid_edit(
        &mut self,
        edit: GridEdit,
        deleted_col_ids: &[u64],
        apply: impl FnOnce(&mut Self),
    ) {
        let mut shifted: Vec<(usize, usize, usize, CompiledFormula)> = Vec::new();
        for (sheet_idx, sheet) in self.sheets.iter().enumerate() {
            for (col_idx, column) in sheet.columns().iter().enumerate() {
                for row_idx in 0..column.len() {
                    let Some(src) = column.src(row_idx).filter(|s| s.starts_with('=')) else {
                        continue;
                    };
                    let compiled = crate::core::parser::compile_formula(src, &self.sheets);
                    if let Some(next) =
                        crate::core::grid_edit::shift_formula(&compiled, &edit, deleted_col_ids)
                    {
                        shifted.push((sheet_idx, col_idx, row_idx, next));
                    }
                }
            }
        }

        apply(self);
        self.shift_table_and_pivot_ranges(&edit);

        for (sheet_idx, col_idx, row_idx, compiled) in shifted {
            let Some((row, col)) = self.moved_cell(&edit, sheet_idx, row_idx, col_idx) else {
                continue;
            };
            let text = crate::core::parser::serialize_formula(&compiled, &self.sheets);
            self.sheets[sheet_idx].set_cell_src(row, col, text);
        }
    }

    fn moved_cell(
        &self,
        edit: &GridEdit,
        sheet_idx: usize,
        row: usize,
        col: usize,
    ) -> Option<(usize, usize)> {
        if self.sheets[sheet_idx].id != edit.sheet_id || !edit.covers_columns(col, col) {
            return Some((row, col));
        }
        let moved = |index: usize| {
            crate::core::grid_edit::shift_point(index, edit.at, edit.count, edit.insert)
        };
        match edit.axis {
            Axis::Row => Some((moved(row)?, col)),
            Axis::Col => Some((row, moved(col)?)),
        }
    }

    fn shift_table_and_pivot_ranges(&mut self, edit: &GridEdit) {
        use crate::core::grid_edit::{shift_point, shift_rect};

        for sheet in &mut self.sheets {
            if sheet.id != edit.sheet_id {
                continue;
            }
            sheet.tables.retain_mut(|table| {
                if !edit.covers_columns(table.start_col, table.end_col) {
                    return true;
                }
                match shift_rect(
                    edit,
                    table.start_row,
                    table.start_col,
                    table.end_row,
                    table.end_col,
                ) {
                    Some((r0, c0, r1, c1)) => {
                        if edit.axis == Axis::Col {
                            resize_table_columns(table, c0, c1, edit);
                        }
                        table.start_row = r0;
                        table.start_col = c0;
                        table.end_row = r1;
                        table.end_col = c1;
                        true
                    }
                    None => false,
                }
            });
        }

        for pivot in &mut self.pivot_tables {
            if let PivotSource::Range {
                sheet_id,
                start_row,
                start_col,
                end_row,
                end_col,
            } = &mut pivot.source
                && *sheet_id == edit.sheet_id
                && edit.covers_columns(*start_col, *end_col)
                && let Some((r0, c0, r1, c1)) =
                    shift_rect(edit, *start_row, *start_col, *end_row, *end_col)
            {
                *start_row = r0;
                *start_col = c0;
                *end_row = r1;
                *end_col = c1;
            }

            if pivot.dest_sheet_id == edit.sheet_id
                && edit.covers_columns(pivot.dest_col, pivot.dest_col)
            {
                match edit.axis {
                    Axis::Row => {
                        pivot.dest_row =
                            shift_point(pivot.dest_row, edit.at, edit.count, edit.insert)
                                .unwrap_or(edit.at);
                    }
                    Axis::Col => {
                        pivot.dest_col =
                            shift_point(pivot.dest_col, edit.at, edit.count, edit.insert)
                                .unwrap_or(edit.at);
                    }
                }
                pivot.last_output_end_row = None;
                pivot.last_output_end_col = None;
            }
        }
    }

    pub fn add_sheet(&mut self, name: &str) -> crate::Result<()> {
        if self
            .sheets
            .iter()
            .any(|s| s.name.eq_ignore_ascii_case(name))
        {
            return Err(Error::AlreadyExists {
                kind: ObjectKind::Sheet,
                name: name.to_string(),
            });
        }

        let mut columns = Vec::new();
        for col_idx in 0..5 {
            let mut col = DataColumn::new(10);
            col.id = generate_unique_id();
            col.name = col_idx_to_letters(col_idx);
            columns.push(col);
        }

        let new_sheet = Sheet {
            id: generate_unique_id(),
            name: name.to_string(),
            columns,
            row_heights: vec![None; 10],
            hidden_rows: vec![false; 10],
            merged_cells: Vec::new(),
            visibility: crate::core::SheetVisibility::Visible,
            freeze_pane: None,
            date1904: self.date1904,
            array_formulas: Vec::new(),
            comments: Vec::new(),
            hyperlinks: Vec::new(),
            data_validations: Vec::new(),
            conditional_formats: Vec::new(),
            tables: Vec::new(),
            dependencies: std::collections::HashMap::new(),
            dependencies_rev: std::collections::HashMap::new(),
            volatile_cells: std::collections::HashSet::new(),
            structural_epoch: 0,
            uncommitted_actions: Vec::new(),
            locale: self.locale.clone(),
        };

        self.sheets.push(new_sheet);
        Ok(())
    }

    pub fn delete_sheet(&mut self, name: &str) -> crate::Result<()> {
        let idx = self.find_sheet_index(Some(name))?;
        if self.sheets.len() <= 1 {
            return Err(Error::LastSheetInWorkbook);
        }
        self.sheets.remove(idx);
        Ok(())
    }

    pub fn rename_sheet(&mut self, old_name: &str, new_name: &str) -> crate::Result<()> {
        let idx = self.find_sheet_index(Some(old_name))?;
        if self
            .sheets
            .iter()
            .enumerate()
            .any(|(i, s)| i != idx && s.name.eq_ignore_ascii_case(new_name))
        {
            return Err(Error::NameTaken {
                kind: ObjectKind::Sheet,
                name: new_name.to_string(),
            });
        }
        self.sheets[idx].name = new_name.to_string();
        Ok(())
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_chart(
        &mut self,
        sheet_name: &str,
        chart_type: ChartType,
        range: String,
        title: Option<String>,
        anchor: Option<(usize, usize)>,
    ) -> crate::Result<u64> {
        let _ = self.find_sheet_index(Some(sheet_name))?;
        let id = generate_unique_id();
        let name = format!("Chart {}", self.charts.len() + 1);
        let (anchor_row, anchor_col) = anchor.unwrap_or((0, 0));

        let chart = Chart {
            id,
            name,
            chart_type,
            data_range: range,
            title,
            xlabel: None,
            ylabel: None,
            show_legend: true,
            anchor_row,
            anchor_col,
        };

        self.charts.push(chart);
        Ok(id)
    }

    #[allow(clippy::too_many_arguments)]
    pub fn edit_chart(
        &mut self,
        id: u64,
        name: Option<String>,
        chart_type: Option<ChartType>,
        data_range: Option<String>,
        title: Option<Option<String>>,
        xlabel: Option<Option<String>>,
        ylabel: Option<Option<String>>,
        show_legend: Option<bool>,
        anchor: Option<(usize, usize)>,
    ) -> crate::Result<()> {
        let chart = self
            .charts
            .iter_mut()
            .find(|c| c.id == id)
            .ok_or_else(|| Error::not_found(ObjectKind::Chart, id.to_string()))?;
        if let Some(name) = name {
            chart.name = name;
        }
        if let Some(chart_type) = chart_type {
            chart.chart_type = chart_type;
        }
        if let Some(data_range) = data_range {
            chart.data_range = data_range;
        }
        if let Some(title) = title {
            chart.title = title;
        }
        if let Some(xlabel) = xlabel {
            chart.xlabel = xlabel;
        }
        if let Some(ylabel) = ylabel {
            chart.ylabel = ylabel;
        }
        if let Some(show_legend) = show_legend {
            chart.show_legend = show_legend;
        }
        if let Some((anchor_row, anchor_col)) = anchor {
            chart.anchor_row = anchor_row;
            chart.anchor_col = anchor_col;
        }
        Ok(())
    }

    pub fn has_vba_project(&self) -> bool {
        self.vba_project.is_some()
    }

    pub fn list_vba_modules(&self) -> Vec<&VbaModule> {
        self.vba_project
            .as_ref()
            .map(|p| p.modules.iter().collect())
            .unwrap_or_default()
    }

    pub fn ensure_vba_project(&mut self) -> crate::Result<()> {
        if self.vba_project.is_some() {
            return Ok(());
        }
        self.vba_project = Some(VbaProject::new_empty());
        Ok(())
    }

    pub fn add_vba_module(
        &mut self,
        name: String,
        kind: VbaModuleKind,
        source: String,
        bound_sheet_id: Option<u64>,
    ) -> crate::Result<()> {
        validate_vba_module_name(&name).map_err(|reason| Error::InvalidName {
            kind: ObjectKind::VbaModule,
            name: name.clone(),
            reason,
        })?;
        let is_this_workbook = kind == VbaModuleKind::Document && name == "ThisWorkbook";
        if kind == VbaModuleKind::Document && !is_this_workbook {
            let sheet_id = bound_sheet_id
                .ok_or_else(|| Error::Vba("document modules require a bound sheet".to_string()))?;
            if !self.sheets.iter().any(|s| s.id == sheet_id) {
                return Err(Error::not_found(ObjectKind::Sheet, sheet_id.to_string()));
            }
        }
        self.ensure_vba_project()?;
        let project = self.vba_project.as_mut().unwrap();
        if project.module_name_taken(&name) {
            return Err(Error::AlreadyExists {
                kind: ObjectKind::VbaModule,
                name: name.to_string(),
            });
        }
        if kind == VbaModuleKind::Document
            && bound_sheet_id.is_some()
            && project
                .modules
                .iter()
                .any(|m| m.kind == VbaModuleKind::Document && m.bound_sheet_id == bound_sheet_id)
        {
            return Err(Error::DocumentModuleExists);
        }
        let prefix_bytes = project
            .modules
            .first()
            .map(|m| m.prefix_bytes.clone())
            .unwrap_or_else(|| project.seed_prefix_bytes.clone());
        let module_cookie = project
            .modules
            .first()
            .map(|m| m.module_cookie)
            .unwrap_or(project.seed_module_cookie);
        let stored_bound_sheet_id = if kind == VbaModuleKind::Document && !is_this_workbook {
            bound_sheet_id
        } else {
            None
        };
        project.modules.push(VbaModule {
            name,
            kind,
            source,
            bound_sheet_id: stored_bound_sheet_id,
            prefix_bytes,
            module_cookie,
            cached_compressed_source: None,
        });
        Ok(())
    }

    pub fn remove_vba_module(&mut self, name: &str) -> crate::Result<()> {
        let project = self
            .vba_project
            .as_mut()
            .ok_or_else(|| Error::Vba("workbook has no VBA project".to_string()))?;
        let before = project.modules.len();
        project
            .modules
            .retain(|m| !m.name.eq_ignore_ascii_case(name));
        if project.modules.len() == before {
            return Err(Error::not_found(ObjectKind::VbaModule, name.to_string()));
        }
        Ok(())
    }

    pub fn rename_vba_module(&mut self, old_name: &str, new_name: &str) -> crate::Result<()> {
        validate_vba_module_name(new_name).map_err(|reason| Error::InvalidName {
            kind: ObjectKind::VbaModule,
            name: new_name.to_string(),
            reason,
        })?;
        let project = self
            .vba_project
            .as_mut()
            .ok_or_else(|| Error::Vba("workbook has no VBA project".to_string()))?;
        if !old_name.eq_ignore_ascii_case(new_name) && project.module_name_taken(new_name) {
            return Err(Error::AlreadyExists {
                kind: ObjectKind::VbaModule,
                name: new_name.to_string(),
            });
        }
        let module = project
            .find_module_mut(old_name)
            .ok_or_else(|| Error::not_found(ObjectKind::VbaModule, old_name))?;
        module.name = new_name.to_string();
        Ok(())
    }

    pub fn set_vba_module_source(&mut self, name: &str, source: String) -> crate::Result<()> {
        let project = self
            .vba_project
            .as_mut()
            .ok_or_else(|| Error::Vba("workbook has no VBA project".to_string()))?;
        let module = project
            .find_module_mut(name)
            .ok_or_else(|| Error::not_found(ObjectKind::VbaModule, name))?;
        module.source = source;
        module.cached_compressed_source = None;
        Ok(())
    }

    pub fn delete_chart(&mut self, id: u64) -> crate::Result<()> {
        if let Some(pos) = self.charts.iter().position(|c| c.id == id) {
            self.charts.remove(pos);
            Ok(())
        } else {
            Err(Error::not_found(ObjectKind::Chart, id.to_string()))
        }
    }

    pub fn find_table(&self, name: &str) -> Option<(&Sheet, &ExcelTable)> {
        self.sheets
            .iter()
            .find_map(|s| s.find_table(name).map(|t| (s, t)))
    }

    pub fn list_tables(&self) -> Vec<(&str, &ExcelTable)> {
        self.sheets
            .iter()
            .flat_map(|s| s.tables.iter().map(move |t| (s.name.as_str(), t)))
            .collect()
    }

    fn find_table_sheet_index(&self, name: &str) -> crate::Result<usize> {
        self.sheets
            .iter()
            .position(|s| s.find_table(name).is_some())
            .ok_or_else(|| Error::not_found(ObjectKind::Table, name))
    }

    fn table_name_taken(&self, name: &str) -> bool {
        self.sheets
            .iter()
            .any(|s| s.tables.iter().any(|t| t.name.eq_ignore_ascii_case(name)))
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_table(
        &mut self,
        sheet_name: Option<&str>,
        name: &str,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
        has_header_row: bool,
        has_totals_row: bool,
    ) -> crate::Result<u64> {
        if self.table_name_taken(name) {
            return Err(Error::AlreadyExists {
                kind: ObjectKind::Table,
                name: name.to_string(),
            });
        }
        let idx = self.find_sheet_index(sheet_name)?;
        self.sheets[idx]
            .add_table(
                name.to_string(),
                start_row,
                start_col,
                end_row,
                end_col,
                has_header_row,
                has_totals_row,
            )
            .map_err(Error::InvalidArgument)
    }

    pub fn delete_table(&mut self, name: &str) -> crate::Result<()> {
        let idx = self.find_table_sheet_index(name)?;
        self.sheets[idx]
            .delete_table_by_name(name)
            .map_err(Error::InvalidArgument)
    }

    pub fn rename_table(&mut self, old_name: &str, new_name: &str) -> crate::Result<()> {
        if !old_name.eq_ignore_ascii_case(new_name) && self.table_name_taken(new_name) {
            return Err(Error::NameTaken {
                kind: ObjectKind::Table,
                name: new_name.to_string(),
            });
        }
        let idx = self.find_table_sheet_index(old_name)?;
        self.sheets[idx]
            .rename_table(old_name, new_name)
            .map_err(Error::InvalidArgument)?;
        self.rewrite_table_references(old_name, Some(new_name), None);
        self.evaluate()
    }

    fn rewrite_table_references(
        &mut self,
        table_name: &str,
        new_table_name: Option<&str>,
        col_rename: Option<(&str, &str)>,
    ) {
        for sheet in &mut self.sheets {
            for col_idx in 0..sheet.columns.len() {
                let row_count = sheet.columns[col_idx].src.len();
                for row_idx in 0..row_count {
                    let src = sheet.columns[col_idx].src[row_idx].clone();
                    if let Some(new_src) = crate::core::parser::rewrite_structured_table_reference(
                        &src,
                        table_name,
                        new_table_name,
                        col_rename,
                    ) {
                        sheet.set_cell_src(row_idx, col_idx, new_src);
                    }
                }
            }
        }
    }

    pub fn resize_table(
        &mut self,
        name: &str,
        new_end_row: usize,
        new_end_col: usize,
    ) -> crate::Result<()> {
        let idx = self.find_table_sheet_index(name)?;
        self.sheets[idx]
            .resize_table(name, new_end_row, new_end_col)
            .map_err(Error::InvalidArgument)
    }

    pub fn rename_table_column(
        &mut self,
        table_name: &str,
        col_index: usize,
        new_name: &str,
    ) -> crate::Result<()> {
        let idx = self.find_table_sheet_index(table_name)?;
        let old_col_name = self.sheets[idx]
            .find_table(table_name)
            .and_then(|t| t.columns.get(col_index).cloned())
            .ok_or_else(|| {
                Error::InvalidArgument(format!(
                    "column index {col_index} out of bounds for table '{table_name}'"
                ))
            })?;
        self.sheets[idx]
            .rename_table_column(table_name, col_index, new_name)
            .map_err(Error::InvalidArgument)?;
        self.rewrite_table_references(table_name, None, Some((&old_col_name, new_name)));
        self.evaluate()
    }

    pub fn find_pivot_table(&self, name: &str) -> Option<&PivotTable> {
        self.pivot_tables
            .iter()
            .find(|p| p.name.eq_ignore_ascii_case(name))
    }

    fn find_pivot_table_index(&self, name: &str) -> crate::Result<usize> {
        self.pivot_tables
            .iter()
            .position(|p| p.name.eq_ignore_ascii_case(name))
            .ok_or_else(|| Error::not_found(ObjectKind::PivotTable, name))
    }

    pub fn list_pivot_tables(&self) -> &[PivotTable] {
        &self.pivot_tables
    }

    fn pivot_table_name_taken(&self, name: &str) -> bool {
        self.pivot_tables
            .iter()
            .any(|p| p.name.eq_ignore_ascii_case(name))
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_pivot_table_from_table(
        &mut self,
        name: &str,
        source_table_name: &str,
        dest_sheet_name: Option<&str>,
        dest_row: usize,
        dest_col: usize,
        grand_totals_row: bool,
        grand_totals_col: bool,
    ) -> crate::Result<u64> {
        if self.pivot_table_name_taken(name) {
            return Err(Error::AlreadyExists {
                kind: ObjectKind::PivotTable,
                name: name.to_string(),
            });
        }
        self.find_table(source_table_name)
            .ok_or_else(|| Error::not_found(ObjectKind::Table, source_table_name))?;
        let dest_idx = self.find_sheet_index(dest_sheet_name)?;
        let id = generate_unique_id();
        self.pivot_tables.push(PivotTable {
            id,
            name: name.to_string(),
            source: PivotSource::Table {
                name: source_table_name.to_string(),
            },
            dest_sheet_id: self.sheets[dest_idx].id,
            dest_row,
            dest_col,
            row_fields: Vec::new(),
            col_fields: Vec::new(),
            value_fields: Vec::new(),
            filter_fields: Vec::new(),
            grand_totals_row,
            grand_totals_col,
            last_output_end_row: None,
            last_output_end_col: None,
        });
        self.refresh_pivot_table(name)?;
        Ok(id)
    }

    #[allow(clippy::too_many_arguments)]
    pub fn add_pivot_table_from_range(
        &mut self,
        name: &str,
        source_sheet_name: Option<&str>,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
        dest_sheet_name: Option<&str>,
        dest_row: usize,
        dest_col: usize,
        grand_totals_row: bool,
        grand_totals_col: bool,
    ) -> crate::Result<u64> {
        if self.pivot_table_name_taken(name) {
            return Err(Error::AlreadyExists {
                kind: ObjectKind::PivotTable,
                name: name.to_string(),
            });
        }
        let src_idx = self.find_sheet_index(source_sheet_name)?;
        let dest_idx = self.find_sheet_index(dest_sheet_name)?;
        let id = generate_unique_id();
        self.pivot_tables.push(PivotTable {
            id,
            name: name.to_string(),
            source: PivotSource::Range {
                sheet_id: self.sheets[src_idx].id,
                start_row,
                start_col,
                end_row,
                end_col,
            },
            dest_sheet_id: self.sheets[dest_idx].id,
            dest_row,
            dest_col,
            row_fields: Vec::new(),
            col_fields: Vec::new(),
            value_fields: Vec::new(),
            filter_fields: Vec::new(),
            grand_totals_row,
            grand_totals_col,
            last_output_end_row: None,
            last_output_end_col: None,
        });
        self.refresh_pivot_table(name)?;
        Ok(id)
    }

    pub fn delete_pivot_table(&mut self, name: &str) -> crate::Result<()> {
        let idx = self.find_pivot_table_index(name)?;
        let pivot = self.pivot_tables.remove(idx);
        if let (Some(end_row), Some(end_col)) =
            (pivot.last_output_end_row, pivot.last_output_end_col)
            && let Some(sheet_idx) = self.sheets.iter().position(|s| s.id == pivot.dest_sheet_id)
        {
            self.clear_range(sheet_idx, pivot.dest_row, pivot.dest_col, end_row, end_col);
        }
        Ok(())
    }

    pub fn rename_pivot_table(&mut self, old_name: &str, new_name: &str) -> crate::Result<()> {
        if !old_name.eq_ignore_ascii_case(new_name) && self.pivot_table_name_taken(new_name) {
            return Err(Error::NameTaken {
                kind: ObjectKind::PivotTable,
                name: new_name.to_string(),
            });
        }
        let idx = self.find_pivot_table_index(old_name)?;
        self.pivot_tables[idx].name = new_name.to_string();
        Ok(())
    }

    pub fn add_pivot_field(
        &mut self,
        pivot_name: &str,
        area: PivotArea,
        column: &str,
        aggregation: Option<PivotAggregation>,
    ) -> crate::Result<()> {
        let idx = self.find_pivot_table_index(pivot_name)?;
        if !matches!(area, PivotArea::Value) {
            let pivot = &mut self.pivot_tables[idx];
            remove_pivot_field(&mut pivot.row_fields, column);
            remove_pivot_field(&mut pivot.col_fields, column);
            pivot
                .filter_fields
                .retain(|f| !f.column.eq_ignore_ascii_case(column));
        }
        match area {
            PivotArea::Row => self.pivot_tables[idx]
                .row_fields
                .push(PivotField::new(column)),
            PivotArea::Column => self.pivot_tables[idx]
                .col_fields
                .push(PivotField::new(column)),
            PivotArea::Value => {
                let agg = aggregation.unwrap_or(PivotAggregation::Sum);
                self.pivot_tables[idx]
                    .value_fields
                    .push(PivotValueField::new(column, agg));
            }
            PivotArea::Filter => self.pivot_tables[idx]
                .filter_fields
                .push(PivotFilterField::new(column)),
        }
        self.refresh_pivot_table(pivot_name)
    }

    pub fn remove_pivot_field(
        &mut self,
        pivot_name: &str,
        area: PivotArea,
        column: &str,
    ) -> crate::Result<()> {
        let idx = self.find_pivot_table_index(pivot_name)?;
        let removed = match area {
            PivotArea::Row => remove_pivot_field(&mut self.pivot_tables[idx].row_fields, column),
            PivotArea::Column => remove_pivot_field(&mut self.pivot_tables[idx].col_fields, column),
            PivotArea::Value => {
                let before = self.pivot_tables[idx].value_fields.len();
                self.pivot_tables[idx]
                    .value_fields
                    .retain(|f| !f.column.eq_ignore_ascii_case(column));
                before != self.pivot_tables[idx].value_fields.len()
            }
            PivotArea::Filter => {
                let before = self.pivot_tables[idx].filter_fields.len();
                self.pivot_tables[idx]
                    .filter_fields
                    .retain(|f| !f.column.eq_ignore_ascii_case(column));
                before != self.pivot_tables[idx].filter_fields.len()
            }
        };
        if !removed {
            return Err(Error::not_found(
                ObjectKind::PivotField,
                format!("{column}' in pivot table '{pivot_name}"),
            ));
        }
        self.refresh_pivot_table(pivot_name)
    }

    pub fn set_pivot_filter(
        &mut self,
        pivot_name: &str,
        column: &str,
        values: Option<Vec<String>>,
    ) -> crate::Result<()> {
        let idx = self.find_pivot_table_index(pivot_name)?;
        let field = self.pivot_tables[idx]
            .filter_fields
            .iter_mut()
            .find(|f| f.column.eq_ignore_ascii_case(column))
            .ok_or_else(|| {
                Error::not_found(
                    ObjectKind::PivotField,
                    format!("{column}' on pivot table '{pivot_name}"),
                )
            })?;
        field.selected_values = values;
        self.refresh_pivot_table(pivot_name)
    }

    pub fn refresh_pivot_table(&mut self, pivot_name: &str) -> crate::Result<()> {
        self.calc_state.clear();
        let idx = self.find_pivot_table_index(pivot_name)?;
        let pivot = self.pivot_tables[idx].clone();
        let dest_idx = self
            .sheets
            .iter()
            .position(|s| s.id == pivot.dest_sheet_id)
            .ok_or_else(|| {
                Error::InvalidArgument(
                    "pivot table's destination sheet no longer exists".to_string(),
                )
            })?;

        let grid: Option<PivotGrid> = if pivot.value_fields.is_empty() {
            None
        } else {
            let sheet_refs: Vec<&Sheet> = self.sheets.iter().collect();
            Some(compute_pivot(&sheet_refs, &pivot).map_err(Error::InvalidArgument)?)
        };

        if let (Some(old_end_row), Some(old_end_col)) =
            (pivot.last_output_end_row, pivot.last_output_end_col)
        {
            self.clear_range(
                dest_idx,
                pivot.dest_row,
                pivot.dest_col,
                old_end_row,
                old_end_col,
            );
        }

        let new_bounds = grid.as_ref().map(|grid| {
            let height = grid.height();
            let width = grid.width.max(1);
            self.ensure_capacity(
                dest_idx,
                pivot.dest_row + height.saturating_sub(1),
                pivot.dest_col + width.saturating_sub(1),
            );

            let mut r = pivot.dest_row;
            for (name, state) in &grid.filter_rows {
                self.set_cell(dest_idx, r, pivot.dest_col, pivot_label_literal(name));
                self.set_cell(dest_idx, r, pivot.dest_col + 1, pivot_label_literal(state));
                r += 1;
            }
            if !grid.filter_rows.is_empty() {
                r += 1;
            }
            for header in &grid.header_rows {
                for (c, text) in header.iter().enumerate() {
                    self.set_cell(dest_idx, r, pivot.dest_col + c, pivot_label_literal(text));
                }
                r += 1;
            }
            for body in &grid.body_rows {
                for (c, label) in body.row_labels.iter().enumerate() {
                    self.set_cell(dest_idx, r, pivot.dest_col + c, pivot_label_literal(label));
                }
                for (c, val) in body.values.iter().enumerate() {
                    self.set_cell(
                        dest_idx,
                        r,
                        pivot.dest_col + body.row_labels.len() + c,
                        pivot_value_literal(val),
                    );
                }
                r += 1;
            }
            (
                pivot.dest_row + height.saturating_sub(1),
                pivot.dest_col + width.saturating_sub(1),
            )
        });

        self.pivot_tables[idx].last_output_end_row = new_bounds.map(|(r, _)| r);
        self.pivot_tables[idx].last_output_end_col = new_bounds.map(|(_, c)| c);
        self.evaluate()
    }

    fn clear_range(
        &mut self,
        sheet_idx: usize,
        start_row: usize,
        start_col: usize,
        end_row: usize,
        end_col: usize,
    ) {
        if sheet_idx >= self.sheets.len() {
            return;
        }
        let (row_count, col_count) = {
            let s = &self.sheets[sheet_idx];
            (s.row_count(), s.col_count())
        };
        if row_count == 0 || col_count == 0 {
            return;
        }
        for r in start_row..=end_row.min(row_count - 1) {
            for c in start_col..=end_col.min(col_count - 1) {
                self.sheets[sheet_idx].set_cell_src(r, c, String::new());
            }
        }
    }
}

fn collect_called_udfs(
    expr: &crate::core::parser::Expr,
    udf_upper: &std::collections::HashMap<String, String>,
    out: &mut std::collections::BTreeSet<String>,
) {
    use crate::core::parser::Expr;
    match expr {
        Expr::FunctionCall { name, args } => {
            if let Some(orig) = udf_upper.get(&name.to_ascii_uppercase()) {
                out.insert(orig.clone());
            }
            for a in args {
                collect_called_udfs(a, udf_upper, out);
            }
        }
        Expr::BinaryOp { left, right, .. } => {
            collect_called_udfs(left, udf_upper, out);
            collect_called_udfs(right, udf_upper, out);
        }
        Expr::UnaryOp { expr, .. } => collect_called_udfs(expr, udf_upper, out),
        Expr::List(items) => {
            for item in items {
                collect_called_udfs(item, udf_upper, out);
            }
        }
        _ => {}
    }
}

#[cfg(not(target_arch = "wasm32"))]
#[doc = "File-backed workbook session supporting incremental flushes to `.xlsx`, `.xlsm`, and `.xlsb`."]
pub struct IncrementalFile {
    path: PathBuf,
    format: WorkbookFormat,
    workbook: WorkbookManager,
    synced_to_path: bool,
}

#[cfg(not(target_arch = "wasm32"))]
impl IncrementalFile {
    #[doc = "Opens an existing workbook file and captures its baseline for incremental writes."]
    pub fn open(path: impl AsRef<Path>) -> crate::Result<Self> {
        let path = path.as_ref().to_path_buf();
        let format = WorkbookFormat::from_path(&path).ok_or_else(|| {
            Error::InvalidArgument(format!(
                "cannot infer workbook format from '{}'; use a .xlsx, .xlsm, or .xlsb extension",
                path.display()
            ))
        })?;
        let workbook = WorkbookManager::load_path(&path)?;
        Ok(Self {
            path,
            format,
            workbook,
            synced_to_path: true,
        })
    }

    #[doc = "Creates a new empty workbook session bound to a target file path."]
    pub fn create(path: impl AsRef<Path>) -> crate::Result<Self> {
        let path = path.as_ref().to_path_buf();
        let format = WorkbookFormat::from_path(&path).ok_or_else(|| {
            Error::InvalidArgument(format!(
                "cannot infer workbook format from '{}'; use a .xlsx, .xlsm, or .xlsb extension",
                path.display()
            ))
        })?;
        let workbook = WorkbookManager::new_empty()?;
        Ok(Self {
            path,
            format,
            workbook,
            synced_to_path: false,
        })
    }

    #[doc = "Opens the file if it exists, or creates a new empty workbook session bound to the path."]
    pub fn open_or_create(path: impl AsRef<Path>) -> crate::Result<Self> {
        if path.as_ref().exists() {
            Self::open(path)
        } else {
            Self::create(path)
        }
    }

    #[doc = "Returns the bound file path."]
    pub fn path(&self) -> &Path {
        &self.path
    }

    #[doc = "Returns the target workbook format inferred from the bound file path."]
    pub fn format(&self) -> WorkbookFormat {
        self.format
    }

    #[doc = "Returns a shared reference to the underlying workbook."]
    pub fn workbook(&self) -> &WorkbookManager {
        &self.workbook
    }

    #[doc = "Returns a mutable reference to the underlying workbook."]
    pub fn workbook_mut(&mut self) -> &mut WorkbookManager {
        &mut self.workbook
    }

    #[doc = "Returns whether there are unflushed changes for the bound file."]
    pub fn has_pending_changes(&self) -> bool {
        !self.synced_to_path
            || self.workbook.baseline_format() != Some(self.format)
            || self.workbook.has_pending_changes()
    }

    #[doc = "Flushes pending changes incrementally to the bound file path, skipping I/O when clean."]
    pub fn flush(&mut self) -> crate::Result<IncrementalWriteReport> {
        if !self.has_pending_changes() {
            return Ok(IncrementalWriteReport {
                format: self.format,
                full_rewrite: false,
                modified_parts: Vec::new(),
                added_parts: Vec::new(),
                removed_parts: Vec::new(),
            });
        }
        let report = self.workbook.save_incremental_to_path(&self.path)?;
        self.synced_to_path = true;
        Ok(report)
    }

    #[doc = "Consumes the session and returns the underlying workbook."]
    pub fn into_inner(self) -> WorkbookManager {
        self.workbook
    }
}

#[cfg(not(target_arch = "wasm32"))]
impl Deref for IncrementalFile {
    type Target = WorkbookManager;

    fn deref(&self) -> &Self::Target {
        &self.workbook
    }
}

#[cfg(not(target_arch = "wasm32"))]
impl DerefMut for IncrementalFile {
    fn deref_mut(&mut self) -> &mut Self::Target {
        &mut self.workbook
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn circular_node(sheet: usize, row: usize, col: usize) -> CircularNode {
        CircularNode { sheet, row, col }
    }

    fn workbook_with_sheets(names: &[&str]) -> WorkbookManager {
        let mut wb = WorkbookManager::default();
        for name in names {
            wb.add_sheet(name).unwrap();
        }
        wb
    }

    #[test]
    fn find_circular_components_reports_only_self_and_multi_node_cycles() {
        let a = circular_node(0, 0, 0);
        let b = circular_node(0, 0, 1);
        let c = circular_node(0, 0, 2);
        let d = circular_node(0, 1, 0);
        let e = circular_node(0, 1, 1);
        let f = circular_node(0, 1, 2);
        let adjacency = HashMap::from([
            (a, vec![b]),
            (b, vec![c]),
            (c, vec![a]),
            (d, vec![d]),
            (e, vec![f]),
            (f, Vec::new()),
        ]);

        let components = find_circular_components(&adjacency);
        assert_eq!(components, vec![vec![a, b, c], vec![d]]);
    }

    #[test]
    fn detect_circular_references_returns_empty_for_acyclic_formulas() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "=B1+1".to_string());
        wb.set_cell(0, 0, 1, "=C1+1".to_string());
        wb.set_cell(0, 0, 2, "3".to_string());

        assert!(wb.detect_circular_references().is_empty());
    }

    #[test]
    fn detect_circular_references_reports_self_reference() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "=A1+1".to_string());

        assert_eq!(wb.detect_circular_references(), vec![vec!["Sheet1!A1"]]);
    }

    #[test]
    fn detect_circular_references_reports_whole_column_self_cycle() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "=SUM(A:A)".to_string());

        assert_eq!(wb.detect_circular_references(), vec![vec!["Sheet1!A1"]]);
    }

    #[test]
    fn detect_circular_references_reports_remote_whole_column_cycle() {
        let mut wb = workbook_with_sheets(&["First", "Second"]);
        wb.set_cell(0, 0, 0, "=SUM(Second!A:A)".to_string());
        wb.set_cell(1, 0, 0, "=SUM(First!A:A)".to_string());

        assert_eq!(
            wb.detect_circular_references(),
            vec![vec!["First!A1", "Second!A1"]]
        );
    }

    #[test]
    fn from_csv_bytes_creates_a_single_named_sheet() {
        let mut wb = WorkbookManager::from_csv_bytes(b"value,double\n21,=A2*2\n", "Data").unwrap();
        wb.evaluate().unwrap();

        assert_eq!(wb.sheets.len(), 1);
        assert_eq!(wb.sheets[0].name, "Data");
        assert_eq!(
            wb.sheets[0]
                .get_result_data(&CellRef::new(1, 1))
                .to_string(),
            "42"
        );
    }

    #[test]
    fn import_csv_bytes_appends_and_replaces_sheets() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        let appended = wb
            .import_csv_bytes(b"name,value\nWidget,10\n", "Data", false)
            .unwrap();
        let original_id = wb.sheets[appended].id;

        assert_eq!(appended, 1);
        assert_eq!(wb.sheets.len(), 2);
        assert!(matches!(
            wb.import_csv_bytes(b"replacement\n", "Data", false),
            Err(Error::AlreadyExists {
                kind: ObjectKind::Sheet,
                ..
            })
        ));

        let replaced = wb
            .import_csv_bytes(b"replacement\n99\n", "data", true)
            .unwrap();

        assert_eq!(replaced, appended);
        assert_eq!(wb.sheets.len(), 2);
        assert_eq!(wb.sheets[replaced].id, original_id);
        assert_eq!(wb.sheets[replaced].name, "Data");
        assert_eq!(
            wb.sheets[replaced].get_src(&CellRef::new(1, 0)).unwrap(),
            "99"
        );
    }

    #[test]
    fn replacing_a_missing_csv_sheet_fails() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        assert!(matches!(
            wb.import_csv_bytes(b"value\n1\n", "Missing", true),
            Err(Error::NotFound {
                kind: ObjectKind::Sheet,
                ..
            })
        ));
    }

    #[test]
    fn incremental_xlsx_advances_baseline_and_patches_only_dirty_sheets() {
        let mut wb = workbook_with_sheets(&["Alpha", "Beta"]);
        wb.set_cell(0, 0, 0, "10".to_string());
        wb.set_cell(1, 0, 0, "20".to_string());
        assert!(!wb.has_incremental_baseline());
        assert!(wb.has_pending_changes());

        let (bytes1, report1) = wb.save_incremental_bytes(WorkbookFormat::Xlsx).unwrap();
        assert!(report1.full_rewrite);
        assert!(report1.has_changes());
        assert_eq!(wb.baseline_format(), Some(WorkbookFormat::Xlsx));
        assert!(!wb.has_pending_changes());
        assert!(!bytes1.is_empty());

        let (_, report_noop) = wb.save_incremental_bytes(WorkbookFormat::Xlsx).unwrap();
        assert!(!report_noop.full_rewrite);
        assert!(!report_noop.has_changes());
        assert_eq!(report_noop.changed_part_count(), 0);

        wb.set_cell(1, 0, 0, "25".to_string());
        assert!(wb.has_pending_changes());
        let (_, report2) = wb.save_incremental_bytes(WorkbookFormat::Xlsx).unwrap();
        assert!(!report2.full_rewrite);
        assert!(
            report2
                .modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet2.xml")
        );
        assert!(
            !report2
                .modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet1.xml")
        );
        assert!(!wb.has_pending_changes());

        wb.set_cell(0, 1, 0, "hello".to_string());
        let (bytes3, report3) = wb.save_incremental_bytes(WorkbookFormat::Xlsx).unwrap();
        assert!(!report3.full_rewrite);
        assert!(
            report3
                .modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet1.xml")
        );
        assert!(
            !report3
                .modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet2.xml")
        );

        let reloaded = WorkbookManager::load_bytes(&bytes3).unwrap();
        assert_eq!(
            reloaded.sheets[0].get_src(&CellRef::new(0, 0)).unwrap(),
            "10"
        );
        assert_eq!(
            reloaded.sheets[0].get_src(&CellRef::new(1, 0)).unwrap(),
            "hello"
        );
        assert_eq!(
            reloaded.sheets[1].get_src(&CellRef::new(0, 0)).unwrap(),
            "25"
        );
    }

    #[test]
    fn incremental_xlsb_patches_only_dirty_sheets_and_topology() {
        let mut wb = workbook_with_sheets(&["First", "Second"]);
        wb.set_cell(0, 0, 0, "100".to_string());
        wb.set_cell(0, 1, 0, "kept".to_string());
        wb.set_cell(1, 0, 0, "200".to_string());
        wb.evaluate().unwrap();

        let (_, report1) = wb.save_incremental_bytes(WorkbookFormat::Xlsb).unwrap();
        assert!(report1.full_rewrite);
        assert_eq!(wb.baseline_format(), Some(WorkbookFormat::Xlsb));
        assert!(!wb.has_pending_changes());

        let (_, report_noop) = wb.save_incremental_bytes(WorkbookFormat::Xlsb).unwrap();
        assert!(!report_noop.full_rewrite);
        assert!(!report_noop.has_changes());

        wb.set_cell(1, 0, 0, "250".to_string());
        wb.set_cell(1, 1, 0, "added_str".to_string());
        wb.evaluate().unwrap();
        let (_, report2) = wb.save_incremental_bytes(WorkbookFormat::Xlsb).unwrap();
        assert!(!report2.full_rewrite);
        assert!(
            report2
                .modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet2.bin")
        );
        assert!(
            report2
                .modified_parts
                .iter()
                .any(|p| p == "xl/sharedStrings.bin")
        );
        assert!(
            !report2
                .modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet1.bin")
        );
        assert!(
            !report2
                .modified_parts
                .iter()
                .any(|p| p == "xl/workbook.bin")
        );

        wb.add_sheet("Third").unwrap();
        wb.set_cell(2, 0, 0, "300".to_string());
        wb.evaluate().unwrap();
        let (_, report3) = wb.save_incremental_bytes(WorkbookFormat::Xlsb).unwrap();
        assert!(!report3.full_rewrite);
        assert!(
            report3
                .added_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet3.bin")
        );
        assert!(
            report3
                .modified_parts
                .iter()
                .any(|p| p == "xl/workbook.bin")
        );

        wb.rename_sheet("First", "RenamedFirst").unwrap();
        wb.delete_sheet("Second").unwrap();
        let (bytes4, report4) = wb.save_incremental_bytes(WorkbookFormat::Xlsb).unwrap();
        assert!(!report4.full_rewrite);
        assert!(
            report4
                .removed_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet2.bin")
        );
        assert!(
            report4
                .modified_parts
                .iter()
                .any(|p| p == "xl/workbook.bin")
        );

        let reloaded = WorkbookManager::load_bytes(&bytes4).unwrap();
        assert_eq!(reloaded.sheets.len(), 2);
        assert_eq!(reloaded.sheets[0].name, "RenamedFirst");
        assert_eq!(reloaded.sheets[1].name, "Third");
        assert_eq!(
            reloaded.sheets[0].get_src(&CellRef::new(0, 0)).unwrap(),
            "100"
        );
        assert_eq!(
            reloaded.sheets[0].get_src(&CellRef::new(1, 0)).unwrap(),
            "kept"
        );
        assert_eq!(
            reloaded.sheets[1].get_src(&CellRef::new(0, 0)).unwrap(),
            "300"
        );
        assert_eq!(reloaded.baseline_format(), Some(WorkbookFormat::Xlsb));
        assert!(!reloaded.has_pending_changes());
    }

    #[test]
    fn incremental_xlsm_preserves_vba_without_rewriting_vba_part() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "1".to_string());
        wb.add_vba_module(
            "Mod1".to_string(),
            VbaModuleKind::Standard,
            "Sub Hello()\nEnd Sub\n".to_string(),
            None,
        )
        .unwrap();

        let (_, report1) = wb.save_incremental_bytes(WorkbookFormat::Xlsx).unwrap();
        assert!(report1.full_rewrite);

        wb.set_cell(0, 0, 0, "2".to_string());
        let (bytes2, report2) = wb.save_incremental_bytes(WorkbookFormat::Xlsx).unwrap();
        assert!(!report2.full_rewrite);
        assert!(
            report2
                .modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet1.xml")
        );
        assert!(
            !report2
                .modified_parts
                .iter()
                .any(|p| p.contains("vbaProject"))
        );

        let reloaded = WorkbookManager::load_bytes(&bytes2).unwrap();
        assert_eq!(
            reloaded.sheets[0].get_src(&CellRef::new(0, 0)).unwrap(),
            "2"
        );
        assert!(reloaded.vba_project.is_some());
    }

    #[test]
    fn incremental_cross_format_switch_rebuilds_baseline() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "42".to_string());
        wb.evaluate().unwrap();

        let (_, r1) = wb.save_incremental_bytes(WorkbookFormat::Xlsx).unwrap();
        assert!(r1.full_rewrite);
        assert_eq!(wb.baseline_format(), Some(WorkbookFormat::Xlsx));

        let (_, r2) = wb.save_incremental_bytes(WorkbookFormat::Xlsb).unwrap();
        assert!(r2.full_rewrite);
        assert_eq!(wb.baseline_format(), Some(WorkbookFormat::Xlsb));

        wb.set_cell(0, 1, 0, "99".to_string());
        wb.evaluate().unwrap();
        let (_, r3) = wb.save_incremental_bytes(WorkbookFormat::Xlsb).unwrap();
        assert!(!r3.full_rewrite);
        assert!(
            r3.modified_parts
                .iter()
                .any(|p| p == "xl/worksheets/sheet1.bin")
        );
    }

    #[cfg(not(target_arch = "wasm32"))]
    #[test]
    fn incremental_file_session_supports_xlsx_xlsm_and_xlsb() {
        let dir =
            std::env::temp_dir().join(format!("visi_incremental_test_{}", generate_unique_id()));
        std::fs::create_dir_all(&dir).unwrap();

        for ext in ["xlsx", "xlsm", "xlsb"] {
            let path = dir.join(format!("book.{ext}"));
            let mut file = IncrementalFile::create(&path).unwrap();
            assert!(file.has_pending_changes());
            file.set_cell(0, 0, 0, "10".to_string());
            if ext == "xlsm" {
                file.add_vba_module(
                    "Mod1".to_string(),
                    VbaModuleKind::Standard,
                    "Sub Ping()\nEnd Sub\n".to_string(),
                    None,
                )
                .unwrap();
            }
            file.evaluate().unwrap();

            let r1 = file.flush().unwrap();
            assert!(r1.full_rewrite);
            assert!(!file.has_pending_changes());

            let r_noop = file.flush().unwrap();
            assert!(!r_noop.full_rewrite);
            assert!(!r_noop.has_changes());

            file.set_cell(0, 0, 0, "20".to_string());
            file.evaluate().unwrap();
            assert!(file.has_pending_changes());

            let r2 = file.flush().unwrap();
            assert!(!r2.full_rewrite);
            assert!(r2.has_changes());
            assert!(!file.has_pending_changes());

            let mut reopened = IncrementalFile::open(&path).unwrap();
            assert!(!reopened.has_pending_changes());
            assert_eq!(
                reopened.sheets[0].get_src(&CellRef::new(0, 0)).unwrap(),
                "20"
            );
            reopened.set_cell(0, 1, 0, "30".to_string());
            reopened.evaluate().unwrap();
            let r3 = reopened.flush().unwrap();
            assert!(!r3.full_rewrite);
            assert!(r3.has_changes());

            let final_wb = WorkbookManager::load_path(&path).unwrap();
            assert_eq!(
                final_wb.sheets[0].get_src(&CellRef::new(1, 0)).unwrap(),
                "30"
            );
        }

        let _ = std::fs::remove_dir_all(&dir);
    }

    fn assert_matches_full_eval(wb: &mut WorkbookManager) {
        let mut snapshot = Vec::new();
        for (s_idx, sheet) in wb.sheets.iter().enumerate() {
            for r in 0..sheet.row_count() {
                for c in 0..sheet.col_count() {
                    let cell = CellRef::new(r, c);
                    snapshot.push((
                        s_idx,
                        cell,
                        format!("{:?}", sheet.get_result_data(&cell)),
                        sheet.get_cell_type(&cell),
                    ));
                }
            }
        }
        wb.evaluate_full().unwrap();
        for (s_idx, cell, expected_val, expected_type) in snapshot {
            assert_eq!(
                format!("{:?}", wb.sheets[s_idx].get_result_data(&cell)),
                expected_val,
                "value mismatch at sheet {s_idx} cell {cell:?}"
            );
            assert_eq!(
                wb.sheets[s_idx].get_cell_type(&cell),
                expected_type,
                "type mismatch at sheet {s_idx} cell {cell:?}"
            );
        }
    }

    fn assert_cell_f64(wb: &WorkbookManager, sheet: usize, row: usize, col: usize, expected: f64) {
        let actual = match wb.sheets[sheet].get_result_data(&CellRef::new(row, col)) {
            ResultData::Float(v) => v,
            ResultData::Integer(v) => v as f64,
            other => panic!("expected numeric value at ({sheet}, {row}, {col}), got {other:?}"),
        };
        assert!(
            (actual - expected).abs() < 1e-9,
            "expected {expected} at ({sheet}, {row}, {col}), got {actual}"
        );
    }

    #[test]
    fn incremental_eval_propagates_deep_reverse_cross_sheet_chain() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("S2").unwrap();
        wb.add_sheet("S3").unwrap();
        wb.add_sheet("S4").unwrap();
        wb.add_sheet("S5").unwrap();

        wb.set_cell(0, 0, 0, "=S2!A1+1".to_string());
        wb.set_cell(1, 0, 0, "=S3!A1+1".to_string());
        wb.set_cell(2, 0, 0, "=S4!A1+1".to_string());
        wb.set_cell(3, 0, 0, "=S5!A1+1".to_string());
        wb.set_cell(4, 0, 0, "10".to_string());

        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 0, 0, 14.0);
        assert!(wb.calc_state.graph_initialized);

        wb.set_cell(4, 0, 0, "100".to_string());
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 0, 0, 104.0);
        assert_matches_full_eval(&mut wb);
    }

    #[test]
    fn incremental_eval_propagates_remote_column_and_3d_refs() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("S2").unwrap();
        wb.add_sheet("S3").unwrap();
        wb.add_sheet("Summary").unwrap();

        wb.set_cell(0, 0, 0, "5".to_string());
        wb.set_cell(1, 0, 0, "10".to_string());
        wb.set_cell(1, 1, 0, "15".to_string());
        wb.set_cell(2, 0, 0, "20".to_string());

        wb.set_cell(3, 0, 0, "=SUM(S2!A:A)".to_string());
        wb.set_cell(3, 1, 0, "=SUM(Sheet1:S3!A1)".to_string());

        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 3, 0, 0, 25.0);
        assert_cell_f64(&wb, 3, 1, 0, 35.0);

        wb.set_cell(1, 2, 0, "7".to_string());
        wb.set_cell(1, 0, 0, "30".to_string());
        wb.evaluate().unwrap();

        assert_cell_f64(&wb, 3, 0, 0, 52.0);
        assert_cell_f64(&wb, 3, 1, 0, 55.0);
        assert_matches_full_eval(&mut wb);
    }

    #[test]
    fn incremental_eval_recomputes_volatile_indirect_and_rand() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Data").unwrap();

        wb.set_cell(0, 0, 0, "=SUM(INDIRECT(\"Data!A1:A2\"))".to_string());
        wb.set_cell(0, 1, 0, "=RAND()".to_string());
        wb.set_cell(1, 0, 0, "10".to_string());
        wb.set_cell(1, 1, 0, "20".to_string());
        wb.set_cell(1, 2, 0, "=Sheet1!A2*2".to_string());

        wb.evaluate().unwrap();
        assert!(wb.sheets[0].volatile_cells.contains(&CellRef::new(0, 0)));
        assert!(wb.sheets[0].volatile_cells.contains(&CellRef::new(1, 0)));
        assert_cell_f64(&wb, 0, 0, 0, 30.0);

        wb.set_cell(1, 1, 0, "50".to_string());
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 0, 0, 60.0);

        let rand_val = match wb.sheets[0].get_result_data(&CellRef::new(1, 0)) {
            ResultData::Float(v) => v,
            other => panic!("expected float from RAND(), got {other:?}"),
        };
        let doubled = match wb.sheets[1].get_result_data(&CellRef::new(2, 0)) {
            ResultData::Float(v) => v,
            other => panic!("expected float from Sheet1!A2*2, got {other:?}"),
        };
        assert!((doubled - rand_val * 2.0).abs() < 1e-12);
    }

    #[test]
    fn incremental_eval_invalidates_on_defined_names_and_structural_edits() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_defined_name(DefinedName {
            name: "TaxRate".to_string(),
            formula: "=0.1".to_string(),
            local_sheet_id: None,
            hidden: false,
            comment: None,
        });
        wb.set_cell(0, 0, 0, "100".to_string());
        wb.set_cell(0, 1, 0, "=A1*TaxRate".to_string());
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 1, 0, 10.0);

        wb.add_defined_name(DefinedName {
            name: "TaxRate".to_string(),
            formula: "=0.25".to_string(),
            local_sheet_id: None,
            hidden: false,
            comment: None,
        });
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 1, 0, 25.0);

        wb.insert_row(0, 0).unwrap();
        assert_matches_full_eval(&mut wb);
    }

    #[test]
    fn incremental_eval_works_after_xlsx_reload_and_handles_cross_sheet_cycle() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Sheet2").unwrap();
        wb.set_cell(0, 0, 0, "7".to_string());
        wb.set_cell(1, 0, 0, "=Sheet1!A1*3".to_string());
        wb.evaluate().unwrap();

        let bytes = wb.save_bytes().unwrap();
        let mut reloaded = WorkbookManager::load_bytes(&bytes).unwrap();
        assert!(!reloaded.calc_state.graph_initialized);
        reloaded.evaluate().unwrap();
        assert!(reloaded.calc_state.graph_initialized);
        assert_cell_f64(&reloaded, 1, 0, 0, 21.0);

        reloaded.set_cell(0, 0, 0, "11".to_string());
        reloaded.evaluate().unwrap();
        assert_cell_f64(&reloaded, 1, 0, 0, 33.0);

        reloaded.set_cell(0, 0, 0, "=Sheet2!A1+1".to_string());
        reloaded.set_cell(1, 0, 0, "=Sheet1!A1+1".to_string());
        reloaded.evaluate().unwrap();
    }

    #[test]
    fn incremental_eval_asymmetric_diamond_evaluates_each_cell_once() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "1".to_string());
        wb.set_cell(0, 0, 1, "=A1+1".to_string());
        wb.set_cell(0, 0, 2, "=B1+1".to_string());
        wb.set_cell(0, 0, 3, "=A1+C1".to_string());
        wb.set_cell(0, 0, 4, "=D1+B1".to_string());
        wb.evaluate().unwrap();

        wb.set_cell(0, 0, 0, "10".to_string());
        wb.evaluate().unwrap();
        assert_eq!(wb.calc_state.last_eval_count, 5);
        assert_cell_f64(&wb, 0, 0, 3, 22.0);
        assert_cell_f64(&wb, 0, 0, 4, 33.0);
        assert_matches_full_eval(&mut wb);

        wb.evaluate().unwrap();
        assert_eq!(wb.calc_state.last_eval_count, 0);
    }

    #[test]
    fn incremental_eval_short_circuits_unchanged_local_and_remote_dependents() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Sheet2").unwrap();
        wb.set_cell(0, 0, 0, "10".to_string());
        wb.set_cell(0, 0, 1, "=IF(A1>0, \"OK\", \"BAD\")".to_string());
        wb.set_cell(0, 0, 2, "=LEN(B1)".to_string());
        wb.set_cell(0, 0, 3, "=C1*10".to_string());
        wb.set_cell(1, 0, 0, "=Sheet1!B1 & \"!\"".to_string());
        wb.evaluate().unwrap();

        wb.set_cell(0, 0, 0, "20".to_string());
        wb.evaluate().unwrap();
        assert_eq!(wb.calc_state.last_eval_count, 2);
        assert_eq!(wb.sheets[1].get_display_string(&CellRef::new(0, 0)), "OK!");

        wb.set_cell(0, 0, 0, "-5".to_string());
        wb.evaluate().unwrap();
        assert_eq!(wb.calc_state.last_eval_count, 5);
        assert_cell_f64(&wb, 0, 0, 3, 30.0);
        assert_eq!(wb.sheets[1].get_display_string(&CellRef::new(0, 0)), "BAD!");
        assert_matches_full_eval(&mut wb);
    }

    #[test]
    fn incremental_eval_propagates_formulatext_when_source_changes_with_same_value() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Sheet2").unwrap();
        wb.set_cell(0, 0, 0, "=1+1".to_string());
        wb.set_cell(1, 0, 0, "=FORMULATEXT(Sheet1!A1)".to_string());
        wb.evaluate().unwrap();
        assert_eq!(wb.sheets[1].get_display_string(&CellRef::new(0, 0)), "=1+1");

        wb.set_cell(0, 0, 0, "=2+0".to_string());
        wb.evaluate().unwrap();
        assert_eq!(wb.sheets[1].get_display_string(&CellRef::new(0, 0)), "=2+0");
    }

    #[test]
    fn incremental_eval_report_tracks_changed_cells_and_invalidation() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Sheet2").unwrap();
        wb.set_cell(0, 0, 0, "10".to_string());
        wb.set_cell(0, 0, 1, "=A1*2".to_string());
        wb.set_cell(1, 0, 0, "=Sheet1!B1+5".to_string());

        let r1 = wb.evaluate_incremental().unwrap();
        assert!(r1.full_recalc);
        assert!(r1.has_changes());
        assert!(r1.changed_cell_count() >= 3);

        let r_noop = wb.evaluate_incremental().unwrap();
        assert!(!r_noop.full_recalc);
        assert_eq!(r_noop.evaluated_cells, 0);
        assert!(!r_noop.has_changes());
        assert_eq!(r_noop.changed_cell_count(), 0);

        wb.set_cell(0, 0, 0, "15".to_string());
        let r2 = wb.evaluate_incremental().unwrap();
        assert!(!r2.full_recalc);
        assert_eq!(r2.evaluated_cells, 3);
        assert_eq!(r2.changed_cell_count(), 3);
        assert_eq!(
            r2.changed_cells,
            vec![
                SheetChangedCells {
                    sheet: "Sheet1".to_string(),
                    cells: vec![(0, 0), (0, 1)],
                },
                SheetChangedCells {
                    sheet: "Sheet2".to_string(),
                    cells: vec![(0, 0)],
                },
            ]
        );

        wb.invalidate_calc_cache();
        let r3 = wb.evaluate_incremental().unwrap();
        assert!(r3.full_recalc);
        assert!(!r3.has_changes());
    }

    #[test]
    fn incremental_eval_matches_full_across_sheet_rename_delete_locale_and_xlsb() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Data").unwrap();
        wb.set_cell(1, 0, 0, "12".to_string());
        wb.set_cell(0, 0, 0, "=Data!A1*4".to_string());
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 0, 0, 48.0);

        wb.rename_sheet("Data", "Inputs").unwrap();
        wb.set_cell(1, 0, 0, "15".to_string());
        wb.evaluate().unwrap();
        assert_matches_full_eval(&mut wb);

        wb.set_locale(Locale::de_de());
        wb.set_cell(0, 1, 0, "22.06.2026".to_string());
        let r_loc = wb.evaluate_incremental().unwrap();
        assert!(r_loc.full_recalc);
        assert_matches_full_eval(&mut wb);

        let mut xlsb_wb = WorkbookManager::new_empty().unwrap();
        xlsb_wb.set_cell(0, 0, 0, "5".to_string());
        xlsb_wb.set_cell(0, 0, 1, "=A1+10".to_string());
        xlsb_wb.evaluate().unwrap();
        let xlsb_bytes = xlsb_wb.save_bytes_as(WorkbookFormat::Xlsb).unwrap();

        let mut loaded = WorkbookManager::load_bytes(&xlsb_bytes).unwrap();
        let r_cold = loaded.evaluate_incremental().unwrap();
        assert!(r_cold.full_recalc);
        assert_cell_f64(&loaded, 0, 0, 1, 15.0);

        loaded.set_cell(0, 0, 0, "9".to_string());
        let r_inc = loaded.evaluate_incremental().unwrap();
        assert!(!r_inc.full_recalc);
        assert_eq!(r_inc.evaluated_cells, 2);
        assert_cell_f64(&loaded, 0, 0, 1, 19.0);
        assert_matches_full_eval(&mut loaded);
    }

    #[test]
    fn incremental_eval_recomputes_vba_udfs_when_macros_enabled() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_vba_module(
            "ModUdf".to_string(),
            VbaModuleKind::Standard,
            "Public Function Triple(x)\nTriple = x * 3\nEnd Function\n".to_string(),
            None,
        )
        .unwrap();
        wb.set_cell(0, 0, 0, "7".to_string());
        wb.set_cell(0, 1, 0, "=Triple(A1)".to_string());

        let r1 = wb.evaluate_incremental_with_macros().unwrap();
        assert!(r1.full_recalc);
        assert_cell_f64(&wb, 0, 1, 0, 21.0);
        assert!(wb.sheets[0].volatile_cells.contains(&CellRef::new(1, 0)));

        wb.set_cell(0, 0, 0, "9".to_string());
        let r2 = wb.evaluate_incremental_with_macros().unwrap();
        assert!(!r2.full_recalc);
        assert_cell_f64(&wb, 0, 1, 0, 27.0);
    }

    #[test]
    fn incremental_eval_drains_initial_dirty_set_for_convergent_cycles() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "10".to_string());
        wb.set_cell(0, 1, 0, "=SUM(A:A)".to_string());
        let r1 = wb.evaluate_incremental().unwrap();
        assert_cell_f64(&wb, 0, 1, 0, 10.0);
        let sheet_cells = wb.sheets[0].row_count() * wb.sheets[0].col_count();
        assert!(r1.evaluated_cells <= sheet_cells + 5);

        wb.set_cell(0, 0, 0, "25".to_string());
        let r_inc = wb.evaluate_incremental().unwrap();
        assert!(!r_inc.full_recalc);
        assert_cell_f64(&wb, 0, 1, 0, 25.0);
        assert!(r_inc.evaluated_cells <= 3);

        let mut wb2 = WorkbookManager::new_empty().unwrap();
        wb2.set_cell(0, 0, 0, "=B1".to_string());
        wb2.set_cell(0, 0, 1, "=A1".to_string());
        let r2 = wb2.evaluate_incremental().unwrap();
        assert_cell_f64(&wb2, 0, 0, 0, 0.0);
        assert_cell_f64(&wb2, 0, 0, 1, 0.0);
        let sheet_cells2 = wb2.sheets[0].row_count() * wb2.sheets[0].col_count();
        assert!(r2.evaluated_cells <= sheet_cells2 + 5);
    }

    #[test]
    fn incremental_eval_handles_fanout_exceeding_10k_dependents() {
        let count = 10_200usize;
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.sheets[0].ensure_capacity(count - 1, 1);
        wb.sheets[0].columns[0].src[0] = "5".to_string();
        for r in 0..count {
            wb.sheets[0].columns[1].src[r] = "=A1+1".to_string();
        }
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, count - 1, 1, 6.0);

        wb.set_cell(0, 0, 0, "42".to_string());
        let r = wb.evaluate_incremental().unwrap();
        assert!(!r.full_recalc);
        assert_eq!(r.evaluated_cells, count + 1);
        assert_cell_f64(&wb, 0, 0, 1, 43.0);
        assert_cell_f64(&wb, 0, count - 1, 1, 43.0);
    }

    #[test]
    fn incremental_eval_tracks_getpivotdata_source_cells_and_pivot_field_mutations() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Report").unwrap();
        wb.set_cell(0, 0, 0, "Region".to_string());
        wb.set_cell(0, 0, 1, "Amount".to_string());
        wb.set_cell(0, 1, 0, "East".to_string());
        wb.set_cell(0, 1, 1, "10".to_string());
        wb.set_cell(0, 2, 0, "East".to_string());
        wb.set_cell(0, 2, 1, "20".to_string());
        wb.evaluate().unwrap();

        wb.add_pivot_table_from_range(
            "P1",
            Some("Sheet1"),
            0,
            0,
            2,
            1,
            Some("Report"),
            0,
            0,
            true,
            true,
        )
        .unwrap();
        wb.add_pivot_field("P1", PivotArea::Row, "Region", None)
            .unwrap();
        wb.add_pivot_field(
            "P1",
            PivotArea::Value,
            "Amount",
            Some(PivotAggregation::Sum),
        )
        .unwrap();

        wb.set_cell(
            1,
            10,
            0,
            "=GETPIVOTDATA(\"Amount\", A1, \"Region\", \"East\")".to_string(),
        );
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 1, 10, 0, 30.0);

        wb.set_cell(0, 1, 1, "50".to_string());
        let r_src = wb.evaluate_incremental().unwrap();
        assert!(!r_src.full_recalc);
        assert_cell_f64(&wb, 1, 10, 0, 70.0);
        assert_matches_full_eval(&mut wb);

        wb.pivot_tables[0].value_fields[0].aggregation = PivotAggregation::Average;
        let r_mut = wb.evaluate_incremental().unwrap();
        assert!(r_mut.full_recalc);
        assert_cell_f64(&wb, 1, 10, 0, 35.0);
        assert_matches_full_eval(&mut wb);
    }

    #[test]
    fn incremental_eval_avoids_volatile_double_eval_and_tracks_indirect_chains() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_vba_module(
            "ModUdf".to_string(),
            VbaModuleKind::Standard,
            "Public Function Triple(x)\nTriple = x * 3\nEnd Function\n".to_string(),
            None,
        )
        .unwrap();
        wb.set_cell(0, 0, 0, "7".to_string());
        wb.set_cell(0, 1, 0, "=Triple(A1)".to_string());

        let r1 = wb.evaluate_incremental_with_macros().unwrap();
        let sheet_cells = wb.sheets[0].row_count() * wb.sheets[0].col_count();
        assert_eq!(r1.evaluated_cells, sheet_cells);

        wb.set_cell(0, 0, 0, "9".to_string());
        let r2 = wb.evaluate_incremental_with_macros().unwrap();
        assert!(!r2.full_recalc);
        assert_eq!(r2.evaluated_cells, 2);
        assert_cell_f64(&wb, 0, 1, 0, 27.0);

        let mut wb_chain = WorkbookManager::new_empty().unwrap();
        wb_chain.add_sheet("S2").unwrap();
        wb_chain.add_sheet("S3").unwrap();
        wb_chain.set_cell(0, 0, 0, "=SUM(INDIRECT(\"S2!A1:A2\"))".to_string());
        wb_chain.set_cell(1, 0, 0, "=SUM(INDIRECT(\"S3!A1:A2\"))".to_string());
        wb_chain.set_cell(2, 0, 0, "10".to_string());
        wb_chain.set_cell(2, 1, 0, "5".to_string());

        wb_chain.evaluate().unwrap();
        assert_cell_f64(&wb_chain, 0, 0, 0, 15.0);

        wb_chain.set_cell(2, 0, 0, "20".to_string());
        let r_chain = wb_chain.evaluate_incremental().unwrap();
        assert!(!r_chain.full_recalc);
        assert_eq!(r_chain.evaluated_cells, 3);
        assert_cell_f64(&wb_chain, 0, 0, 0, 25.0);
        assert_matches_full_eval(&mut wb_chain);
    }

    #[test]
    fn incremental_eval_clears_stale_deps_on_delete_and_extend() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Other").unwrap();
        wb.set_cell(1, 0, 0, "5".to_string());
        wb.set_cell(0, 0, 0, "10".to_string());
        wb.set_cell(0, 1, 0, "=A1*2".to_string());
        let last_row = wb.sheets[0].row_count() - 1;
        wb.set_cell(0, last_row, 0, "=A2+Other!A1".to_string());
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, last_row, 0, 25.0);

        wb.delete_row(0, last_row).unwrap();
        let rows_after = wb.sheets[0].row_count();
        assert!(
            wb.sheets[0]
                .dependencies_rev
                .keys()
                .all(|c| c.row < rows_after)
        );
        assert!(
            wb.sheets[0]
                .dependencies
                .values()
                .flatten()
                .all(|c| c.row < rows_after)
        );
        assert!(
            !wb.calc_state
                .remote_cell_deps
                .values()
                .flatten()
                .any(|&(_, c)| c.row >= rows_after)
        );

        wb.sheets[0].extend(crate::core::Direction::Up);
        let r_ext = wb.evaluate_incremental().unwrap();
        assert!(r_ext.full_recalc);
        assert_matches_full_eval(&mut wb);
    }

    #[test]
    fn incremental_eval_does_not_leak_phantom_remote_deps_within_same_commit() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Other").unwrap();
        wb.set_cell(1, 0, 0, "5".to_string());
        wb.set_cell(0, 0, 0, "=IF(B1=0, Other!A1, 99)".to_string());
        wb.set_cell(0, 0, 1, "1".to_string());

        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 0, 0, 99.0);
        assert!(wb.calc_state.remote_cell_deps.is_empty());

        wb.set_cell(1, 0, 0, "50".to_string());
        let r = wb.evaluate_incremental().unwrap();
        assert!(!r.full_recalc);
        assert_eq!(r.evaluated_cells, 1);
        assert_cell_f64(&wb, 0, 0, 0, 99.0);
    }

    #[test]
    fn incremental_eval_report_excludes_cells_that_oscillate_back_to_original_value() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Sheet2").unwrap();
        wb.set_cell(0, 0, 0, "10".to_string());
        wb.set_cell(0, 0, 1, "=A1-Sheet2!A1".to_string());
        wb.set_cell(1, 0, 0, "=Sheet1!A1".to_string());
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 0, 1, 0.0);

        wb.set_cell(0, 0, 0, "20".to_string());
        let r = wb.evaluate_incremental().unwrap();
        assert!(!r.full_recalc);
        assert_cell_f64(&wb, 0, 0, 1, 0.0);
        assert_eq!(
            r.changed_cells,
            vec![
                SheetChangedCells {
                    sheet: "Sheet1".to_string(),
                    cells: vec![(0, 0)],
                },
                SheetChangedCells {
                    sheet: "Sheet2".to_string(),
                    cells: vec![(0, 0)],
                },
            ]
        );
    }

    #[test]
    fn incremental_eval_avoids_full_recalc_on_column_append_and_updates_whole_row_refs() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.set_cell(0, 0, 0, "10".to_string());
        wb.set_cell(0, 0, 1, "=A1*2".to_string());
        wb.evaluate().unwrap();

        let new_col = wb.sheets[0].col_count() + 2;
        wb.set_cell(0, 0, new_col, "5".to_string());
        let r_append = wb.evaluate_incremental().unwrap();
        assert!(!r_append.full_recalc);
        assert_eq!(r_append.evaluated_cells, 1);

        wb.add_sheet("Summary").unwrap();
        wb.set_cell(0, 1, 0, "=SUM(1:1)".to_string());
        wb.set_cell(1, 0, 0, "=SUM(Sheet1!1:1)".to_string());
        wb.evaluate().unwrap();
        assert_cell_f64(&wb, 0, 1, 0, 35.0);
        assert_cell_f64(&wb, 1, 0, 0, 35.0);

        let wider_col = wb.sheets[0].col_count() + 3;
        wb.set_cell(0, 0, wider_col, "100".to_string());
        let r_row = wb.evaluate_incremental().unwrap();
        assert!(!r_row.full_recalc);
        assert!(r_row.evaluated_cells <= 4);
        assert_cell_f64(&wb, 0, 1, 0, 135.0);
        assert_cell_f64(&wb, 1, 0, 0, 135.0);
        assert_matches_full_eval(&mut wb);
    }

    #[test]
    #[ignore]
    fn bench_incremental_vs_full_eval_10k_cells() {
        let rows = 5000usize;
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.add_sheet("Summary").unwrap();
        for r in 0..rows {
            wb.set_cell(0, r, 0, ((r + 1) as i64).to_string());
            wb.set_cell(0, r, 1, format!("=A{}*2", r + 1));
        }
        wb.set_cell(1, 0, 0, "=SUM(Sheet1!B1:B5000)".to_string());

        let t_cold = web_time::Instant::now();
        let r_cold = wb.evaluate_incremental().unwrap();
        let cold_dur = t_cold.elapsed();
        assert!(r_cold.full_recalc);

        let t_full = web_time::Instant::now();
        wb.evaluate_full().unwrap();
        let full_dur = t_full.elapsed();

        let iters = 20u32;
        let t_inc = web_time::Instant::now();
        for k in 0..iters {
            wb.set_cell(0, 0, 0, ((k + 10) as i64).to_string());
            let r = wb.evaluate_incremental().unwrap();
            assert!(!r.full_recalc);
            assert_eq!(r.evaluated_cells, 3);
        }
        let inc_avg = t_inc.elapsed() / iters;

        println!(
            "10k-cell workbook: cold={cold_dur:?}, full={full_dur:?}, incremental_avg={inc_avg:?}, speedup={:.1}x",
            full_dur.as_secs_f64() / inc_avg.as_secs_f64().max(1e-9)
        );
    }
}
