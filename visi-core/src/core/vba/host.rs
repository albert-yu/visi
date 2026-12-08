use std::collections::HashMap;

use crate::core::engine::{CellRef, ResultData, Sheet};
use crate::core::grid_edit::{Axis, GridEdit, shift_span};
use crate::core::{CellStyle, ExcelTable, PivotTable};

use super::color;
use crate::core::parser::{Expr as FExpr, col_idx_to_letters};
use crate::core::workbook::WorkbookManager;

use super::value::{VResult, VarArray, Variant, VbaError, format_number};

pub const MAX_ROWS: u32 = 1_048_576;

pub const MAX_COLS: u32 = 16_384;

const MAX_ALLOCATED_CELLS: u64 = 4_000_000;

#[derive(Debug, Clone, Copy, PartialEq)]
pub enum ObjRef {
    Nothing,
    Application,
    WorksheetFunction,
    Workbook,
    Worksheets,
    Worksheet(u64),
    ListObjects(u64),
    ListObject(u64),
    ListColumns(u64),
    ListColumn(u64, u32),
    ListRows(u64),
    ListRow(u64, u32),
    PivotTables(u64),
    PivotTable(u64),
    PivotFields(u64),
    PivotField(u64, u32),
    Interior(u64),
    Font(u64),
    Range(u64),
    Names,
    Name(usize),
    UserClass(u64),
    Collection(u64),
    Dictionary(u64),
    RegExp(u64),
    RegExpMatches(u64),
    RegExpMatch(u64, usize),
    RegExpSubMatches(u64, usize),
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub enum RangeState {
    Live(RangeRef),
    Dead,
}

#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub struct RangeRef {
    pub sheet_id: u64,
    pub row: u32,
    pub col: u32,
    pub height: u32,
    pub width: u32,
}

impl RangeRef {
    pub fn is_single(&self) -> bool {
        self.height == 1 && self.width == 1
    }

    pub fn count(&self) -> u64 {
        self.height as u64 * self.width as u64
    }
}

impl ObjRef {
    pub fn type_name(&self) -> &'static str {
        match self {
            ObjRef::Nothing => "Nothing",
            ObjRef::Application => "Application",
            ObjRef::WorksheetFunction => "WorksheetFunction",
            ObjRef::Workbook => "Workbook",
            ObjRef::Worksheets => "Sheets",
            ObjRef::Worksheet(_) => "Worksheet",
            ObjRef::Range(_) => "Range",
            ObjRef::Names => "Names",
            ObjRef::Name(_) => "Name",
            ObjRef::Interior(_) => "Interior",
            ObjRef::Font(_) => "Font",
            ObjRef::ListObjects(_) => "ListObjects",
            ObjRef::ListObject(_) => "ListObject",
            ObjRef::ListColumns(_) => "ListColumns",
            ObjRef::ListColumn(..) => "ListColumn",
            ObjRef::ListRows(_) => "ListRows",
            ObjRef::ListRow(..) => "ListRow",
            ObjRef::PivotTables(_) => "PivotTables",
            ObjRef::PivotTable(_) => "PivotTable",
            ObjRef::PivotFields(_) => "PivotFields",
            ObjRef::PivotField(..) => "PivotField",
            ObjRef::UserClass(_) => "Object",
            ObjRef::Collection(_) => "Collection",
            ObjRef::Dictionary(_) => "Dictionary",
            ObjRef::RegExp(_) => "IRegExp2",
            ObjRef::RegExpMatches(_) => "IMatchCollection2",
            ObjRef::RegExpMatch(..) => "IMatch2",
            ObjRef::RegExpSubMatches(..) => "ISubMatches",
        }
    }

    pub fn same_object(&self, other: &ObjRef) -> bool {
        match (self, other) {
            (ObjRef::Nothing, ObjRef::Nothing)
            | (ObjRef::Application, ObjRef::Application)
            | (ObjRef::WorksheetFunction, ObjRef::WorksheetFunction)
            | (ObjRef::Workbook, ObjRef::Workbook)
            | (ObjRef::Worksheets, ObjRef::Worksheets) => true,
            (ObjRef::Worksheet(a), ObjRef::Worksheet(b)) => a == b,
            (ObjRef::Range(a), ObjRef::Range(b)) => a == b,
            (ObjRef::Names, ObjRef::Names) => true,
            (ObjRef::Name(a), ObjRef::Name(b)) => a == b,
            (ObjRef::UserClass(a), ObjRef::UserClass(b)) => a == b,
            (ObjRef::Collection(a), ObjRef::Collection(b)) => a == b,
            (ObjRef::Dictionary(a), ObjRef::Dictionary(b)) => a == b,
            (ObjRef::RegExp(a), ObjRef::RegExp(b)) => a == b,
            (ObjRef::RegExpMatches(a), ObjRef::RegExpMatches(b)) => a == b,
            (ObjRef::RegExpMatch(a, i), ObjRef::RegExpMatch(b, j))
            | (ObjRef::RegExpSubMatches(a, i), ObjRef::RegExpSubMatches(b, j)) => a == b && i == j,
            (ObjRef::Interior(a), ObjRef::Interior(b)) => a == b,
            (ObjRef::Font(a), ObjRef::Font(b)) => a == b,
            (ObjRef::ListObjects(a), ObjRef::ListObjects(b))
            | (ObjRef::ListObject(a), ObjRef::ListObject(b))
            | (ObjRef::ListColumns(a), ObjRef::ListColumns(b))
            | (ObjRef::ListRows(a), ObjRef::ListRows(b)) => a == b,
            (ObjRef::ListColumn(a, i), ObjRef::ListColumn(b, j))
            | (ObjRef::ListRow(a, i), ObjRef::ListRow(b, j))
            | (ObjRef::PivotField(a, i), ObjRef::PivotField(b, j)) => a == b && i == j,
            (ObjRef::PivotTables(a), ObjRef::PivotTables(b))
            | (ObjRef::PivotTable(a), ObjRef::PivotTable(b))
            | (ObjRef::PivotFields(a), ObjRef::PivotFields(b)) => a == b,
            _ => false,
        }
    }
}

pub fn is_host_name(name: &str) -> bool {
    matches!(
        name.to_ascii_lowercase().as_str(),
        "thisworkbook"
            | "activeworkbook"
            | "activesheet"
            | "activecell"
            | "application"
            | "worksheets"
            | "sheets"
            | "range"
            | "cells"
            | "rows"
            | "columns"
            | "names"
            | "evaluate"
            | "intersect"
            | "union"
    )
}

fn unsupported(what: &str) -> VbaError {
    VbaError::new(
        438,
        format!("Object doesn't support this property or method: {what}"),
    )
}

const ALL_PAGES: &str = "(All)";

fn app_defined(message: impl Into<String>) -> VbaError {
    VbaError::new(1004, message.into())
}

fn dead_range(member: &str) -> VbaError {
    VbaError::new(1004, format!("Method '{member}' of object 'Range' failed"))
}

pub struct Host<'w> {
    wb: &'w mut WorkbookManager,

    stale: bool,

    mutated: bool,

    ranges: HashMap<u64, RangeState>,

    next_token: u64,

    active_sheet: u64,

    pub enable_events: bool,

    pub screen_updating: bool,

    pub display_alerts: bool,

    pub calculation: i32,

    pub pending_cell_changes: Vec<RangeRef>,

    pub pending_calculate_sheets: Vec<u64>,
}

impl<'w> Host<'w> {
    pub fn new(wb: &'w mut WorkbookManager) -> VResult<Self> {
        let active_sheet = wb
            .sheets
            .first()
            .map(|s| s.id)
            .ok_or_else(|| app_defined("The workbook has no worksheets"))?;
        Ok(Self {
            wb,
            stale: false,
            mutated: false,
            ranges: HashMap::new(),
            next_token: 1,
            active_sheet,
            enable_events: true,
            screen_updating: true,
            display_alerts: true,
            calculation: -4105,
            pending_cell_changes: Vec::new(),
            pending_calculate_sheets: Vec::new(),
        })
    }

    pub fn mutated(&self) -> bool {
        self.mutated
    }

    pub fn finish(&mut self) {
        self.recalculate();
    }

    fn recalculate(&mut self) {
        if self.stale {
            let _ = self.wb.evaluate();
            self.stale = false;
            if self.enable_events {
                for s in &self.wb.sheets {
                    self.pending_calculate_sheets.push(s.id);
                }
            }
        }
    }

    fn sheet_index(&self, id: u64) -> VResult<usize> {
        self.wb
            .sheets
            .iter()
            .position(|s| s.id == id)
            .ok_or_else(VbaError::subscript)
    }

    fn sheet(&self, id: u64) -> VResult<&Sheet> {
        Ok(&self.wb.sheets[self.sheet_index(id)?])
    }

    pub fn new_range(
        &mut self,
        sheet_id: u64,
        row: u32,
        col: u32,
        height: u32,
        width: u32,
    ) -> ObjRef {
        self.next_token += 1;
        self.ranges.insert(
            self.next_token,
            RangeState::Live(RangeRef {
                sheet_id,
                row,
                col,
                height,
                width,
            }),
        );
        ObjRef::Range(self.next_token)
    }

    fn range(&self, token: u64, name: &str) -> VResult<RangeRef> {
        match self.ranges.get(&token).copied() {
            Some(RangeState::Live(r)) => Ok(r),
            Some(RangeState::Dead) => Err(dead_range(name)),
            None => Err(dead_range(name)),
        }
    }

    pub fn global(&mut self, name: &str) -> Option<ObjRef> {
        Some(match name.to_ascii_lowercase().as_str() {
            "thisworkbook" | "activeworkbook" => ObjRef::Workbook,
            "activesheet" => ObjRef::Worksheet(self.active_sheet),
            "activecell" => self.new_range(self.active_sheet, 0, 0, 1, 1),
            "application" => ObjRef::Application,
            "worksheets" | "sheets" => ObjRef::Worksheets,
            "names" => ObjRef::Names,
            _ => return None,
        })
    }

    pub fn global_call(&mut self, name: &str, args: &[Variant]) -> Option<VResult<Variant>> {
        let lower = name.to_ascii_lowercase();
        match lower.as_str() {
            "range" | "cells" | "rows" | "columns" => {
                let obj = ObjRef::Worksheet(self.active_sheet);
                Some(self.get_member(&obj, &lower, args))
            }
            "worksheets" | "sheets" => Some(self.call_object(&ObjRef::Worksheets, args)),
            "names" => Some(self.names_member("item", args)),
            "evaluate" | "intersect" | "union" => Some(self.application_member(&lower, args)),
            _ => None,
        }
    }

    pub fn get_member(&mut self, obj: &ObjRef, name: &str, args: &[Variant]) -> VResult<Variant> {
        match obj {
            ObjRef::Nothing => Err(VbaError::new(
                91,
                format!("Object variable or With block variable not set: .{name}"),
            )),
            ObjRef::Application => self.application_member(name, args),
            ObjRef::WorksheetFunction => self.worksheet_function(name, args, true),
            ObjRef::Workbook => self.workbook_member(name, args),
            ObjRef::Worksheets => self.worksheets_member(name, args),
            ObjRef::Worksheet(id) => self.worksheet_member(*id, name, args),
            ObjRef::Range(token) => self.range_member(*token, name, args),
            ObjRef::Names => self.names_member(name, args),
            ObjRef::Name(idx) => self.name_member(*idx, name),
            ObjRef::Interior(token) => self.interior_member(*token, name),
            ObjRef::Font(token) => self.font_member(*token, name),
            ObjRef::ListObjects(sheet_id) => self.list_objects_member(*sheet_id, name, args),
            ObjRef::ListObject(id) => self.list_object_member(*id, name, args),
            ObjRef::ListColumns(id) => self.list_columns_member(*id, name, args),
            ObjRef::ListColumn(id, idx) => self.list_column_member(*id, *idx, name),
            ObjRef::ListRows(id) => self.list_rows_member(*id, name, args),
            ObjRef::ListRow(id, idx) => self.list_row_member(*id, *idx, name),
            ObjRef::PivotTables(sheet_id) => self.pivot_tables_member(*sheet_id, name, args),
            ObjRef::PivotTable(id) => self.pivot_table_member(*id, name, args),
            ObjRef::PivotFields(id) => self.pivot_fields_member(*id, name, args),
            ObjRef::PivotField(id, idx) => self.pivot_field_member(*id, *idx, name),
            ObjRef::UserClass(_)
            | ObjRef::Collection(_)
            | ObjRef::Dictionary(_)
            | ObjRef::RegExp(_)
            | ObjRef::RegExpMatches(_)
            | ObjRef::RegExpMatch(..)
            | ObjRef::RegExpSubMatches(..) => Err(unsupported("non-host object member access")),
        }
    }

    pub fn set_member(
        &mut self,
        obj: &ObjRef,
        name: &str,
        args: &[Variant],
        value: &Variant,
    ) -> VResult<()> {
        match (obj, name.to_ascii_lowercase().as_str()) {
            (ObjRef::Application, "enableevents") => {
                self.enable_events = value.to_bool()?;
                Ok(())
            }
            (ObjRef::Application, "screenupdating") => {
                self.screen_updating = value.to_bool()?;
                Ok(())
            }
            (ObjRef::Application, "displayalerts") => {
                self.display_alerts = value.to_bool()?;
                Ok(())
            }
            (ObjRef::Application, "calculation") => {
                self.calculation = long_arg(value)?;
                Ok(())
            }
            (ObjRef::Workbook, "date1904") => {
                self.wb.date1904 = value.to_bool()?;
                self.mutated = true;
                Ok(())
            }
            (ObjRef::Worksheet(id), "visible") => {
                let idx = self.sheet_index(*id)?;
                let v = long_arg(value)?;
                self.wb.sheets[idx].visibility = match v {
                    0 => crate::core::SheetVisibility::Hidden,
                    2 => crate::core::SheetVisibility::VeryHidden,
                    _ => crate::core::SheetVisibility::Visible,
                };
                self.mutated = true;
                Ok(())
            }
            (ObjRef::ListObject(id), "name") => {
                let (_, t) = self.table(*id)?;
                let new_name = value.to_vba_string()?;
                self.wb
                    .rename_table(&t.name, &new_name)
                    .map_err(|e| app_defined(e.to_string()))?;
                self.mutated = true;
                self.stale = false;
                Ok(())
            }
            (ObjRef::ListObject(id), "showtotals") => {
                let (sheet_idx, t) = self.table(*id)?;
                let on = value.to_bool()?;
                if on == t.has_totals_row {
                    return Ok(());
                }
                if on {
                    self.wb
                        .insert_cells_shift_down(
                            sheet_idx,
                            t.end_row + 1,
                            t.start_col,
                            t.end_col,
                            1,
                        )
                        .map_err(|e| app_defined(e.to_string()))?;
                } else {
                    self.wb
                        .delete_cells_shift_up(sheet_idx, t.end_row, t.start_col, t.end_col, 1)
                        .map_err(|e| app_defined(e.to_string()))?;
                }
                let (sheet_idx, _) = self.table(*id)?;
                if let Some(table) = self.wb.sheets[sheet_idx]
                    .tables
                    .iter_mut()
                    .find(|t| t.id == *id)
                {
                    table.has_totals_row = on;
                    table.end_row = if on {
                        t.end_row + 1
                    } else {
                        t.end_row.saturating_sub(1)
                    };
                }
                self.mutated = true;
                self.stale = false;
                Ok(())
            }
            (ObjRef::ListColumn(id, idx), "name") => {
                let (_, t) = self.table(*id)?;
                let new_name = value.to_vba_string()?;
                self.wb
                    .rename_table_column(&t.name, *idx as usize, &new_name)
                    .map_err(|e| app_defined(e.to_string()))?;
                self.mutated = true;
                self.stale = false;
                Ok(())
            }
            (ObjRef::PivotField(id, idx), "currentpage") => {
                let (_, p) = self.pivot(*id)?;
                let columns = self.pivot_source_columns(&p)?;
                let column = columns
                    .get(*idx as usize)
                    .cloned()
                    .ok_or_else(|| app_defined("Unable to set the CurrentPage property"))?;
                if !p
                    .filter_fields
                    .iter()
                    .any(|f| f.column.eq_ignore_ascii_case(&column))
                {
                    return Err(app_defined("Unable to set the CurrentPage property"));
                }
                let wanted = value.to_vba_string()?;
                let selection = if wanted == ALL_PAGES {
                    None
                } else {
                    if !self.pivot_field_has_item(&p, &column, &wanted)? {
                        return Err(app_defined(
                            "Unable to set the CurrentPage property of the PivotField class",
                        ));
                    }
                    Some(vec![wanted])
                };
                self.wb
                    .set_pivot_filter(&p.name, &column, selection)
                    .map_err(|e| app_defined(e.to_string()))?;
                if let Some(pivot) = self.wb.pivot_tables.iter_mut().find(|t| t.id == *id)
                    && let Some(f) = pivot
                        .filter_fields
                        .iter_mut()
                        .find(|f| f.column.eq_ignore_ascii_case(&column))
                {
                    f.multiple_selection = false;
                }
                self.wb
                    .refresh_pivot_table(&p.name)
                    .map_err(|e| app_defined(e.to_string()))?;
                self.mutated = true;
                self.stale = false;
                Ok(())
            }
            (ObjRef::Interior(_) | ObjRef::Font(_), _) => {
                if !args.is_empty() {
                    return Err(unsupported(&format!(
                        "{}.{name} with arguments",
                        obj.type_name()
                    )));
                }
                self.style_set(obj, name, value)
            }
            (ObjRef::Range(token), "numberformat") => {
                let r = self.range(*token, name)?;
                let format = value.to_vba_string()?;
                let stored =
                    (!format.eq_ignore_ascii_case(color::GENERAL_FORMAT)).then_some(format);
                self.style_write(r, move |s| s.num_format = stored.clone())
            }
            (ObjRef::Range(token), "value" | "value2" | "formula") => {
                if !args.is_empty() {
                    return Err(unsupported(&format!("Range.{name} with arguments")));
                }
                let r = self.range(*token, name)?;
                self.write_range(r, value)
            }
            (ObjRef::Worksheet(id), "name") => {
                let new_name = value.to_vba_string()?;
                let idx = self.sheet_index(*id)?;
                let old = self.wb.sheets[idx].name.clone();
                if old == new_name {
                    return Ok(());
                }
                self.wb
                    .rename_sheet(&old, &new_name)
                    .map_err(|e| app_defined(e.to_string()))?;
                self.mutated = true;
                self.stale = true;
                Ok(())
            }
            (ObjRef::Nothing, _) => Err(VbaError::new(
                91,
                format!("Object variable or With block variable not set: .{name}"),
            )),
            _ => Err(unsupported(&format!("{}.{name} =", obj.type_name()))),
        }
    }

    pub fn call_object(&mut self, obj: &ObjRef, args: &[Variant]) -> VResult<Variant> {
        match obj {
            ObjRef::Worksheets => {
                let key = args.first().ok_or_else(VbaError::subscript)?;
                Ok(Variant::Object(self.worksheet_by_key(key)?))
            }
            ObjRef::Range(token) => {
                let r = self.range(*token, "Item")?;
                self.range_index(r, args)
            }
            ObjRef::ListObjects(sheet_id) => {
                let key = args.first().ok_or_else(VbaError::subscript)?;
                Ok(Variant::Object(self.table_by_key(*sheet_id, key)?))
            }
            ObjRef::ListColumns(id) => {
                let key = args.first().ok_or_else(VbaError::subscript)?;
                Ok(Variant::Object(self.list_column_by_key(*id, key)?))
            }
            ObjRef::ListRows(id) => {
                let key = args.first().ok_or_else(VbaError::subscript)?;
                Ok(Variant::Object(self.list_row_by_index(*id, key)?))
            }
            ObjRef::PivotTables(sheet_id) => {
                let key = args
                    .first()
                    .ok_or_else(|| app_defined("PivotTables needs a key"))?;
                Ok(Variant::Object(self.pivot_by_key(*sheet_id, key)?))
            }
            ObjRef::PivotFields(id) => {
                let key = args
                    .first()
                    .ok_or_else(|| app_defined("PivotFields needs a key"))?;
                Ok(Variant::Object(self.pivot_field_by_key(*id, key)?))
            }
            _ => Err(unsupported(&format!("calling a {}", obj.type_name()))),
        }
    }

    pub fn default_value(&mut self, obj: &ObjRef) -> VResult<Variant> {
        match obj {
            ObjRef::Range(token) => {
                let r = self.range(*token, "Value")?;
                self.read_range(r, false)
            }
            ObjRef::Nothing => Err(VbaError::new(
                91,
                "Object variable or With block variable not set",
            )),
            other => Err(unsupported(&format!(
                "using a {} as a value",
                other.type_name()
            ))),
        }
    }

    pub fn assign_default(&mut self, obj: &ObjRef, value: &Variant) -> VResult<()> {
        match obj {
            ObjRef::Range(token) => {
                let r = self.range(*token, "Value")?;
                self.write_range(r, value)
            }
            other => Err(unsupported(&format!(
                "assigning to a {}",
                other.type_name()
            ))),
        }
    }

    pub fn iterate(&mut self, obj: &ObjRef) -> VResult<Vec<Variant>> {
        match obj {
            ObjRef::Range(token) => {
                let r = self.range(*token, "Item")?;
                if r.count() > MAX_ALLOCATED_CELLS {
                    return Err(VbaError::new(
                        7,
                        "Out of memory: For Each over a range this large",
                    ));
                }
                let mut out = Vec::with_capacity(r.count() as usize);
                for dr in 0..r.height {
                    for dc in 0..r.width {
                        out.push(Variant::Object(self.new_range(
                            r.sheet_id,
                            r.row + dr,
                            r.col + dc,
                            1,
                            1,
                        )));
                    }
                }
                Ok(out)
            }
            ObjRef::Worksheets => Ok(self
                .wb
                .sheets
                .iter()
                .map(|s| Variant::Object(ObjRef::Worksheet(s.id)))
                .collect()),
            other => Err(unsupported(&format!(
                "For Each over a {}",
                other.type_name()
            ))),
        }
    }

    fn workbook_member(&mut self, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "worksheets" | "sheets" => {
                if args.is_empty() {
                    Ok(Variant::Object(ObjRef::Worksheets))
                } else {
                    self.call_object(&ObjRef::Worksheets, args)
                }
            }
            "activesheet" => Ok(Variant::Object(ObjRef::Worksheet(self.active_sheet))),
            "names" => {
                if args.is_empty() {
                    Ok(Variant::Object(ObjRef::Names))
                } else {
                    self.names_member("item", args)
                }
            }
            "date1904" => Ok(Variant::Boolean(self.wb.date1904)),
            "application" => Ok(Variant::Object(ObjRef::Application)),
            "calculate" => {
                self.stale = true;
                self.recalculate();
                Ok(Variant::Empty)
            }
            "name" => Ok(Variant::Str("Book1".to_string())),
            "save" => Ok(Variant::Empty),
            _ => Err(unsupported(&format!("Workbook.{name}"))),
        }
    }

    fn worksheets_member(&mut self, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "count" => Ok(Variant::Long(self.wb.sheets.len() as i32)),
            "item" => self.call_object(&ObjRef::Worksheets, args),
            "add" => {
                let mut idx = self.wb.sheets.len() + 1;
                let mut new_name = format!("Sheet{idx}");
                while self
                    .wb
                    .sheets
                    .iter()
                    .any(|s| s.name.eq_ignore_ascii_case(&new_name))
                {
                    idx += 1;
                    new_name = format!("Sheet{idx}");
                }
                self.wb
                    .add_sheet(&new_name)
                    .map_err(|e| app_defined(e.to_string()))?;
                let id = self.wb.sheets.last().ok_or_else(VbaError::subscript)?.id;
                self.active_sheet = id;
                self.mutated = true;
                Ok(Variant::Object(ObjRef::Worksheet(id)))
            }
            _ => Err(unsupported(&format!("Sheets.{name}"))),
        }
    }

    fn worksheet_by_key(&mut self, key: &Variant) -> VResult<ObjRef> {
        if let Variant::Str(name) = key {
            return self
                .wb
                .sheets
                .iter()
                .find(|s| s.name.eq_ignore_ascii_case(name))
                .map(|s| ObjRef::Worksheet(s.id))
                .ok_or_else(VbaError::subscript);
        }
        let idx = key.to_f64()?;
        if idx < 1.0 || idx > self.wb.sheets.len() as f64 {
            return Err(VbaError::subscript());
        }
        Ok(ObjRef::Worksheet(self.wb.sheets[idx as usize - 1].id))
    }

    fn worksheet_member(&mut self, id: u64, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "name" => Ok(Variant::Str(self.sheet(id)?.name.clone())),
            "index" => Ok(Variant::Long(self.sheet_index(id)? as i32 + 1)),
            "visible" => {
                let st = self.sheet(id)?.visibility;
                let code = match st {
                    crate::core::SheetVisibility::Visible => -1,
                    crate::core::SheetVisibility::Hidden => 0,
                    crate::core::SheetVisibility::VeryHidden => 2,
                };
                Ok(Variant::Long(code))
            }
            "activate" | "select" => {
                let _ = self.sheet_index(id)?;
                self.active_sheet = id;
                Ok(Variant::Empty)
            }
            "parent" => Ok(Variant::Object(ObjRef::Workbook)),
            "application" => Ok(Variant::Object(ObjRef::Application)),
            "calculate" => {
                self.stale = true;
                self.recalculate();
                Ok(Variant::Empty)
            }
            "usedrange" => {
                let sheet = self.sheet(id)?;
                let mut min_r = u32::MAX;
                let mut max_r = 0u32;
                let mut min_c = u32::MAX;
                let mut max_c = 0u32;
                for r in 0..sheet.row_count() {
                    for c in 0..sheet.col_count() {
                        let cell = CellRef::new(r, c);
                        let non_empty = sheet.get_src(&cell).is_some_and(|s| !s.is_empty())
                            || !matches!(sheet.get_result_data(&cell), ResultData::None);
                        if non_empty {
                            min_r = min_r.min(r as u32);
                            max_r = max_r.max(r as u32);
                            min_c = min_c.min(c as u32);
                            max_c = max_c.max(c as u32);
                        }
                    }
                }
                if min_r == u32::MAX {
                    Ok(Variant::Object(self.new_range(id, 0, 0, 1, 1)))
                } else {
                    Ok(Variant::Object(self.new_range(
                        id,
                        min_r,
                        min_c,
                        max_r - min_r + 1,
                        max_c - min_c + 1,
                    )))
                }
            }
            "range" => {
                let obj = self.resolve_range_args(id, args)?;
                Ok(Variant::Object(obj))
            }
            "cells" => {
                let whole = self.new_range(id, 0, 0, MAX_ROWS, MAX_COLS);
                if args.is_empty() {
                    return Ok(Variant::Object(whole));
                }
                self.call_object(&whole, args)
            }
            "listobjects" => {
                if args.is_empty() {
                    return Ok(Variant::Object(ObjRef::ListObjects(id)));
                }
                self.call_object(&ObjRef::ListObjects(id), args)
            }
            "pivottables" => {
                if args.is_empty() {
                    return Ok(Variant::Object(ObjRef::PivotTables(id)));
                }
                self.call_object(&ObjRef::PivotTables(id), args)
            }
            "rows" => {
                let (at, count) = band_args(args, MAX_ROWS, parse_row)?;
                Ok(Variant::Object(self.new_range(id, at, 0, count, MAX_COLS)))
            }
            "columns" => {
                let (at, count) = band_args(args, MAX_COLS, parse_col)?;
                Ok(Variant::Object(self.new_range(id, 0, at, MAX_ROWS, count)))
            }
            _ => Err(unsupported(&format!("Worksheet.{name}"))),
        }
    }

    fn resolve_range_args(&mut self, sheet_id: u64, args: &[Variant]) -> VResult<ObjRef> {
        let first = args.first().ok_or_else(VbaError::invalid_call)?;
        if args.len() >= 2 {
            let a = self.corner(first)?;
            let b = self.corner(&args[1])?;
            let (row, col) = (a.0.min(b.0), a.1.min(b.1));
            let (row2, col2) = (a.0.max(b.0), a.1.max(b.1));
            return Ok(self.new_range(sheet_id, row, col, row2 - row + 1, col2 - col + 1));
        }
        match first {
            Variant::Object(ObjRef::Range(token)) => {
                let r = self.range(*token, "Range")?;
                Ok(self.new_range(sheet_id, r.row, r.col, r.height, r.width))
            }
            other => {
                let text = other.to_vba_string()?;
                let (row, col, height, width) = parse_address(&text).ok_or_else(|| {
                    app_defined(format!("Method 'Range' of object failed: {text}"))
                })?;
                Ok(self.new_range(sheet_id, row, col, height, width))
            }
        }
    }

    fn corner(&self, v: &Variant) -> VResult<(u32, u32)> {
        match v {
            Variant::Object(ObjRef::Range(token)) => {
                let r = self.range(*token, "Range")?;
                Ok((r.row, r.col))
            }
            other => {
                let text = other.to_vba_string()?;
                let (row, col, _, _) = parse_address(&text).ok_or_else(|| {
                    app_defined(format!("Method 'Range' of object failed: {text}"))
                })?;
                Ok((row, col))
            }
        }
    }

    fn range_member(&mut self, token: u64, name: &str, args: &[Variant]) -> VResult<Variant> {
        let r = self.range(token, name)?;
        match name.to_ascii_lowercase().as_str() {
            "value" => self.read_range(r, false),
            "value2" => self.read_range(r, true),
            "formula" => self.read_formula(r),
            "text" => {
                self.recalculate();
                let sheet = self.sheet(r.sheet_id)?;
                let cell = CellRef::new(r.row as usize, r.col as usize);
                Ok(Variant::Str(match sheet.get_result_data(&cell) {
                    ResultData::Error(e) => e,
                    _ => sheet.get_display_string(&cell),
                }))
            }
            "row" => Ok(Variant::Long(r.row as i32 + 1)),
            "column" => Ok(Variant::Long(r.col as i32 + 1)),
            "count" => {
                let n = r.count();
                if n > i32::MAX as u64 {
                    return Err(VbaError::overflow());
                }
                Ok(Variant::Long(n as i32))
            }
            "address" => {
                let row_abs = match args.first() {
                    Some(v) => v.to_bool()?,
                    None => true,
                };
                let col_abs = match args.get(1) {
                    Some(v) => v.to_bool()?,
                    None => true,
                };
                Ok(Variant::Str(format_address(&r, row_abs, col_abs)))
            }
            "offset" => {
                let dr = int_arg(args, 0)?;
                let dc = int_arg(args, 1)?;
                let row = i64::from(r.row) + dr;
                let col = i64::from(r.col) + dc;
                if row < 0
                    || col < 0
                    || row + i64::from(r.height) > i64::from(MAX_ROWS)
                    || col + i64::from(r.width) > i64::from(MAX_COLS)
                {
                    return Err(app_defined("Offset moves the range off the worksheet"));
                }
                Ok(Variant::Object(self.new_range(
                    r.sheet_id, row as u32, col as u32, r.height, r.width,
                )))
            }
            "resize" => {
                let height = match args.first() {
                    Some(v) if !v.is_empty() => positive_dim(v)?,
                    _ => r.height,
                };
                let width = match args.get(1) {
                    Some(v) if !v.is_empty() => positive_dim(v)?,
                    _ => r.width,
                };
                if u64::from(r.row) + u64::from(height) > u64::from(MAX_ROWS)
                    || u64::from(r.col) + u64::from(width) > u64::from(MAX_COLS)
                {
                    return Err(app_defined("Resize extends the range off the worksheet"));
                }
                Ok(Variant::Object(
                    self.new_range(r.sheet_id, r.row, r.col, height, width),
                ))
            }
            "cells" => {
                if args.is_empty() {
                    return Ok(Variant::Object(
                        self.new_range(r.sheet_id, r.row, r.col, r.height, r.width),
                    ));
                }
                self.range_index(r, args)
            }
            "listobject" => Ok(Variant::Object(
                self.table_at(r.sheet_id, r.row, r.col)
                    .map(ObjRef::ListObject)
                    .unwrap_or(ObjRef::Nothing),
            )),
            "interior" => Ok(Variant::Object(ObjRef::Interior(token))),
            "font" => Ok(Variant::Object(ObjRef::Font(token))),
            "numberformat" => self.style_fold(
                r,
                Variant::Null,
                |s| {
                    s.and_then(|s| s.num_format.clone())
                        .unwrap_or_else(|| color::GENERAL_FORMAT.to_string())
                },
                Variant::Str,
            ),
            "entirerow" => Ok(Variant::Object(
                self.new_range(r.sheet_id, r.row, 0, r.height, MAX_COLS),
            )),
            "entirecolumn" => Ok(Variant::Object(
                self.new_range(r.sheet_id, 0, r.col, MAX_ROWS, r.width),
            )),
            "insert" | "delete" => {
                self.structural_edit(r, name.eq_ignore_ascii_case("insert"), name)?;
                Ok(Variant::Empty)
            }
            "parent" | "worksheet" => Ok(Variant::Object(ObjRef::Worksheet(r.sheet_id))),
            "application" => Ok(Variant::Object(ObjRef::Application)),
            "item" => self.range_index(r, args),
            "rows" => {
                if args.is_empty() {
                    Ok(Variant::Object(
                        self.new_range(r.sheet_id, r.row, r.col, r.height, r.width),
                    ))
                } else {
                    let row_idx = int_arg(args, 0)?;
                    if row_idx < 1 {
                        return Err(app_defined("Invalid row index"));
                    }
                    let target_row = r.row + (row_idx as u32 - 1);
                    Ok(Variant::Object(
                        self.new_range(r.sheet_id, target_row, r.col, 1, r.width),
                    ))
                }
            }
            "columns" => {
                if args.is_empty() {
                    Ok(Variant::Object(
                        self.new_range(r.sheet_id, r.row, r.col, r.height, r.width),
                    ))
                } else {
                    let col_idx = int_arg(args, 0)?;
                    if col_idx < 1 {
                        return Err(app_defined("Invalid column index"));
                    }
                    let target_col = r.col + (col_idx as u32 - 1);
                    Ok(Variant::Object(
                        self.new_range(r.sheet_id, r.row, target_col, r.height, 1),
                    ))
                }
            }
            "hasformula" => {
                let sheet = self.sheet(r.sheet_id)?;
                let mut first: Option<bool> = None;
                for dr in 0..r.height {
                    for dc in 0..r.width {
                        let cell = CellRef::new((r.row + dr) as usize, (r.col + dc) as usize);
                        let is_f = sheet.get_src(&cell).is_some_and(|s| s.starts_with('='));
                        match first {
                            None => first = Some(is_f),
                            Some(prev) if prev != is_f => return Ok(Variant::Null),
                            _ => {}
                        }
                    }
                }
                Ok(Variant::Boolean(first.unwrap_or(false)))
            }
            "clear" | "clearcontents" => {
                let clear_style = name.eq_ignore_ascii_case("clear");
                let sheet_idx = self.sheet_index(r.sheet_id)?;
                for dr in 0..r.height {
                    for dc in 0..r.width {
                        let row = (r.row + dr) as usize;
                        let col = (r.col + dc) as usize;
                        self.wb.sheets[sheet_idx].set_cell_src(row, col, String::new());
                        if clear_style {
                            self.wb.sheets[sheet_idx]
                                .update_cell_style(row, col, |s| *s = CellStyle::default());
                        }
                    }
                }
                self.mutated = true;
                self.stale = true;
                Ok(Variant::Empty)
            }
            "clearformats" => {
                let sheet_idx = self.sheet_index(r.sheet_id)?;
                for dr in 0..r.height {
                    for dc in 0..r.width {
                        self.wb.sheets[sheet_idx].update_cell_style(
                            (r.row + dr) as usize,
                            (r.col + dc) as usize,
                            |s| *s = CellStyle::default(),
                        );
                    }
                }
                self.mutated = true;
                Ok(Variant::Empty)
            }
            "copy" => {
                if let Some(Variant::Object(ObjRef::Range(dst_tok))) = args.first() {
                    let dst = self.range(*dst_tok, "Copy")?;
                    let src_idx = self.sheet_index(r.sheet_id)?;
                    let dst_idx = self.sheet_index(dst.sheet_id)?;
                    let mut cells = Vec::with_capacity((r.height * r.width) as usize);
                    for dr in 0..r.height {
                        for dc in 0..r.width {
                            let sr = (r.row + dr) as usize;
                            let sc = (r.col + dc) as usize;
                            let raw = self.wb.sheets[src_idx]
                                .get_src(&CellRef::new(sr, sc))
                                .cloned()
                                .unwrap_or_default();
                            let style = self.wb.sheets[src_idx].get_cell_style(sr, sc).cloned();
                            cells.push((dr, dc, raw, style));
                        }
                    }
                    let max_tr = (dst.row + r.height).saturating_sub(1) as usize;
                    let max_tc = (dst.col + r.width).saturating_sub(1) as usize;
                    self.wb.sheets[dst_idx].ensure_capacity(max_tr, max_tc);
                    for (dr, dc, raw, style) in cells {
                        let tr = (dst.row + dr) as usize;
                        let tc = (dst.col + dc) as usize;
                        self.wb.sheets[dst_idx].set_cell_src(tr, tc, raw);
                        if let Some(st) = style {
                            self.wb.sheets[dst_idx].update_cell_style(tr, tc, |s| *s = st.clone());
                        }
                    }
                    self.mutated = true;
                    self.stale = true;
                }
                Ok(Variant::Empty)
            }
            "end" => {
                let dir = args
                    .first()
                    .map(long_arg)
                    .transpose()?
                    .ok_or_else(VbaError::invalid_call)?;
                let (tr, tc) = self.range_end(r.sheet_id, r.row, r.col, dir)?;
                Ok(Variant::Object(self.new_range(r.sheet_id, tr, tc, 1, 1)))
            }
            "currentregion" => {
                let (r0, c0, h, w) = self.current_region(r.sheet_id, r.row, r.col)?;
                Ok(Variant::Object(self.new_range(r.sheet_id, r0, c0, h, w)))
            }
            "calculate" => {
                self.stale = true;
                self.recalculate();
                Ok(Variant::Empty)
            }
            _ => Err(unsupported(&format!("Range.{name}"))),
        }
    }

    fn table(&self, id: u64) -> VResult<(usize, ExcelTable)> {
        self.wb
            .sheets
            .iter()
            .enumerate()
            .find_map(|(i, sheet)| {
                sheet
                    .tables
                    .iter()
                    .find(|t| t.id == id)
                    .map(|t| (i, t.clone()))
            })
            .ok_or_else(VbaError::subscript)
    }

    fn table_at(&self, sheet_id: u64, row: u32, col: u32) -> Option<u64> {
        let (row, col) = (row as usize, col as usize);
        self.wb
            .sheets
            .iter()
            .find(|s| s.id == sheet_id)?
            .tables
            .iter()
            .find(|t| {
                (t.start_row..=t.end_row).contains(&row) && (t.start_col..=t.end_col).contains(&col)
            })
            .map(|t| t.id)
    }

    fn table_by_key(&mut self, sheet_id: u64, key: &Variant) -> VResult<ObjRef> {
        let sheet = self.sheet(sheet_id)?;
        let table = match key {
            Variant::Str(name) => sheet
                .tables
                .iter()
                .find(|t| t.name.eq_ignore_ascii_case(name)),
            other => {
                let n = other.to_f64()?;
                let idx = crate::core::vba::value::bankers_round(n) as i64;
                if idx < 1 {
                    return Err(VbaError::subscript());
                }
                sheet.tables.get(idx as usize - 1)
            }
        };
        table
            .map(|t| ObjRef::ListObject(t.id))
            .ok_or_else(VbaError::subscript)
    }

    fn list_objects_member(
        &mut self,
        sheet_id: u64,
        name: &str,
        args: &[Variant],
    ) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "count" => Ok(Variant::Long(self.sheet(sheet_id)?.tables.len() as i32)),
            "item" => self.call_object(&ObjRef::ListObjects(sheet_id), args),
            _ => Err(unsupported(&format!("ListObjects.{name}"))),
        }
    }

    fn table_part(&mut self, t: &ExcelTable, rows: Option<(usize, usize)>) -> Variant {
        match rows {
            Some((first, last)) if first <= last => Variant::Object(self.new_range(
                t.sheet_id,
                first as u32,
                t.start_col as u32,
                (last - first + 1) as u32,
                t.col_count() as u32,
            )),
            _ => Variant::Object(ObjRef::Nothing),
        }
    }

    fn list_object_member(&mut self, id: u64, name: &str, args: &[Variant]) -> VResult<Variant> {
        let (_, t) = self.table(id)?;
        match name.to_ascii_lowercase().as_str() {
            "name" => Ok(Variant::Str(t.name.clone())),
            "range" => Ok(self.table_part(&t, Some((t.start_row, t.end_row)))),
            "headerrowrange" => {
                let rows = t.header_row().map(|r| (r, r));
                Ok(self.table_part(&t, rows))
            }
            "databodyrange" => {
                let rows = (t.data_row_count() > 0).then(|| (t.data_start_row(), t.data_end_row()));
                Ok(self.table_part(&t, rows))
            }
            "totalsrowrange" => {
                let rows = t.totals_row().map(|r| (r, r));
                Ok(self.table_part(&t, rows))
            }
            "showtotals" => Ok(Variant::Boolean(t.has_totals_row)),
            "showheaders" => Ok(Variant::Boolean(t.has_header_row)),
            "listcolumns" => {
                if args.is_empty() {
                    return Ok(Variant::Object(ObjRef::ListColumns(id)));
                }
                self.call_object(&ObjRef::ListColumns(id), args)
            }
            "listrows" => {
                if args.is_empty() {
                    return Ok(Variant::Object(ObjRef::ListRows(id)));
                }
                self.call_object(&ObjRef::ListRows(id), args)
            }
            _ => Err(unsupported(&format!("ListObject.{name}"))),
        }
    }

    fn list_columns_member(&mut self, id: u64, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "count" => Ok(Variant::Long(self.table(id)?.1.col_count() as i32)),
            "item" => self.call_object(&ObjRef::ListColumns(id), args),
            _ => Err(unsupported(&format!("ListColumns.{name}"))),
        }
    }

    fn list_column_by_key(&mut self, id: u64, key: &Variant) -> VResult<ObjRef> {
        let (_, t) = self.table(id)?;
        let idx = match key {
            Variant::Str(name) => t.local_column_index(name).ok_or_else(VbaError::subscript)?,
            other => {
                let n = crate::core::vba::value::bankers_round(other.to_f64()?) as i64;
                if n < 1 || n as usize > t.col_count() {
                    return Err(VbaError::subscript());
                }
                n as usize - 1
            }
        };
        Ok(ObjRef::ListColumn(id, idx as u32))
    }

    fn list_column_member(&mut self, id: u64, idx: u32, name: &str) -> VResult<Variant> {
        let (_, t) = self.table(id)?;
        let idx = idx as usize;
        if idx >= t.col_count() {
            return Err(VbaError::subscript());
        }
        let col = (t.start_col + idx) as u32;
        match name.to_ascii_lowercase().as_str() {
            "name" => Ok(Variant::Str(
                t.columns.get(idx).cloned().unwrap_or_default(),
            )),
            "index" => Ok(Variant::Long(idx as i32 + 1)),
            "range" => Ok(Variant::Object(self.new_range(
                t.sheet_id,
                t.start_row as u32,
                col,
                t.row_count() as u32,
                1,
            ))),
            "databodyrange" => {
                if t.data_row_count() == 0 {
                    return Ok(Variant::Object(ObjRef::Nothing));
                }
                Ok(Variant::Object(self.new_range(
                    t.sheet_id,
                    t.data_start_row() as u32,
                    col,
                    t.data_row_count() as u32,
                    1,
                )))
            }
            _ => Err(unsupported(&format!("ListColumn.{name}"))),
        }
    }

    fn list_rows_member(&mut self, id: u64, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "count" => Ok(Variant::Long(self.table(id)?.1.data_row_count() as i32)),
            "item" => self.call_object(&ObjRef::ListRows(id), args),
            "add" => self.list_rows_add(id, args),
            _ => Err(unsupported(&format!("ListRows.{name}"))),
        }
    }

    fn list_row_by_index(&mut self, id: u64, key: &Variant) -> VResult<ObjRef> {
        let (_, t) = self.table(id)?;
        let n = crate::core::vba::value::bankers_round(key.to_f64()?) as i64;
        if n < 1 || n as usize > t.data_row_count() {
            return Err(VbaError::subscript());
        }
        Ok(ObjRef::ListRow(id, n as u32 - 1))
    }

    fn list_row_member(&mut self, id: u64, idx: u32, name: &str) -> VResult<Variant> {
        let (sheet_idx, t) = self.table(id)?;
        if idx as usize >= t.data_row_count() {
            return Err(VbaError::subscript());
        }
        let row = t.data_start_row() + idx as usize;
        match name.to_ascii_lowercase().as_str() {
            "index" => Ok(Variant::Long(idx as i32 + 1)),
            "range" => Ok(Variant::Object(self.new_range(
                t.sheet_id,
                row as u32,
                t.start_col as u32,
                1,
                t.col_count() as u32,
            ))),
            "delete" => {
                self.wb
                    .delete_cells_shift_up(sheet_idx, row, t.start_col, t.end_col, 1)
                    .map_err(|e| app_defined(e.to_string()))?;
                self.resize_table_rows(id, t.end_row, -1)?;
                self.mutated = true;
                self.stale = false;
                Ok(Variant::Empty)
            }
            _ => Err(unsupported(&format!("ListRow.{name}"))),
        }
    }

    fn list_rows_add(&mut self, id: u64, args: &[Variant]) -> VResult<Variant> {
        let (sheet_idx, t) = self.table(id)?;
        let position = match args.first().filter(|v| !v.is_empty()) {
            Some(v) => {
                let n = crate::core::vba::value::bankers_round(v.to_f64()?) as i64;
                if n < 1 || n as usize > t.data_row_count() + 1 {
                    return Err(VbaError::subscript());
                }
                n as usize - 1
            }
            None => t.data_row_count(),
        };

        if t.has_insert_row {
            if let Some(table) = self.wb.sheets[sheet_idx]
                .tables
                .iter_mut()
                .find(|t| t.id == id)
            {
                table.has_insert_row = false;
            }
        } else {
            let row = t.data_start_row() + position;
            self.wb
                .insert_cells_shift_down(sheet_idx, row, t.start_col, t.end_col, 1)
                .map_err(|e| app_defined(e.to_string()))?;
            self.resize_table_rows(id, t.end_row, 1)?;
        }
        self.mutated = true;
        self.stale = false;
        Ok(Variant::Object(ObjRef::ListRow(id, position as u32)))
    }

    fn resize_table_rows(&mut self, id: u64, old_end_row: usize, delta: isize) -> VResult<()> {
        let (sheet_idx, _) = self.table(id)?;
        let Some(table) = self.wb.sheets[sheet_idx]
            .tables
            .iter_mut()
            .find(|t| t.id == id)
        else {
            return Err(VbaError::subscript());
        };
        table.end_row = old_end_row.saturating_add_signed(delta);
        if delta < 0 && table.data_row_count() == 0 && !table.has_insert_row {
            table.end_row = old_end_row;
            table.has_insert_row = true;
        }
        Ok(())
    }

    fn pivot_field_has_item(&self, p: &PivotTable, column: &str, wanted: &str) -> VResult<bool> {
        let sheets: Vec<&Sheet> = self.wb.sheets.iter().collect();
        let (src, names, cols, rows) =
            crate::core::pivot::resolve_source(&sheets, &p.source).map_err(app_defined)?;
        let idx = crate::core::pivot::column_index(&names, column).map_err(app_defined)?;
        Ok(rows.iter().any(|&r| {
            crate::core::pivot::group_key(&src.get_result_data(&CellRef::new(r, cols[idx])))
                .eq_ignore_ascii_case(wanted)
        }))
    }

    fn pivot(&self, id: u64) -> VResult<(usize, PivotTable)> {
        self.wb
            .pivot_tables
            .iter()
            .position(|p| p.id == id)
            .map(|i| (i, self.wb.pivot_tables[i].clone()))
            .ok_or_else(|| app_defined("The pivot table no longer exists"))
    }

    fn pivot_source_columns(&self, pivot: &PivotTable) -> VResult<Vec<String>> {
        let sheets: Vec<&Sheet> = self.wb.sheets.iter().collect();
        crate::core::pivot::resolve_source(&sheets, &pivot.source)
            .map(|(_, names, _, _)| names)
            .map_err(app_defined)
    }

    fn pivot_by_key(&mut self, sheet_id: u64, key: &Variant) -> VResult<ObjRef> {
        let on_sheet: Vec<&PivotTable> = self
            .wb
            .pivot_tables
            .iter()
            .filter(|p| p.dest_sheet_id == sheet_id)
            .collect();
        let found = match key {
            Variant::Str(name) => on_sheet.iter().find(|p| p.name.eq_ignore_ascii_case(name)),
            other => {
                let n = crate::core::vba::value::bankers_round(other.to_f64()?) as i64;
                if n < 1 {
                    return Err(app_defined("PivotTables index must be 1 or more"));
                }
                on_sheet.get(n as usize - 1)
            }
        };
        found
            .map(|p| ObjRef::PivotTable(p.id))
            .ok_or_else(|| app_defined("Unable to get the PivotTables property"))
    }

    fn pivot_tables_member(
        &mut self,
        sheet_id: u64,
        name: &str,
        args: &[Variant],
    ) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "count" => Ok(Variant::Long(
                self.wb
                    .pivot_tables
                    .iter()
                    .filter(|p| p.dest_sheet_id == sheet_id)
                    .count() as i32,
            )),
            "item" => self.call_object(&ObjRef::PivotTables(sheet_id), args),
            _ => Err(unsupported(&format!("PivotTables.{name}"))),
        }
    }

    fn pivot_table_member(&mut self, id: u64, name: &str, args: &[Variant]) -> VResult<Variant> {
        let (_, p) = self.pivot(id)?;
        match name.to_ascii_lowercase().as_str() {
            "name" => Ok(Variant::Str(p.name.clone())),
            "refreshtable" => {
                self.wb
                    .refresh_pivot_table(&p.name)
                    .map_err(|e| app_defined(e.to_string()))?;
                self.mutated = true;
                self.stale = false;
                Ok(Variant::Boolean(true))
            }
            "pivotfields" => {
                if args.is_empty() {
                    return Ok(Variant::Object(ObjRef::PivotFields(id)));
                }
                self.call_object(&ObjRef::PivotFields(id), args)
            }
            "tablerange1" | "tablerange2" => {
                let (end_row, end_col) = self.pivot_extent(&p)?;
                let with_pages = name.eq_ignore_ascii_case("tablerange2");
                let offset = if with_pages || p.filter_fields.is_empty() {
                    0
                } else {
                    p.filter_fields.len() + 1
                };
                let top = p.dest_row + offset;
                if top > end_row {
                    return Err(app_defined("The pivot table has no output yet"));
                }
                Ok(Variant::Object(self.new_range(
                    p.dest_sheet_id,
                    top as u32,
                    p.dest_col as u32,
                    (end_row - top + 1) as u32,
                    (end_col - p.dest_col + 1) as u32,
                )))
            }
            _ => Err(unsupported(&format!("PivotTable.{name}"))),
        }
    }

    fn pivot_extent(&self, p: &PivotTable) -> VResult<(usize, usize)> {
        if let (Some(r), Some(c)) = (p.last_output_end_row, p.last_output_end_col) {
            return Ok((r, c));
        }
        let sheets: Vec<&Sheet> = self.wb.sheets.iter().collect();
        let grid = crate::core::pivot::compute_pivot(&sheets, p).map_err(app_defined)?;
        let rows = grid.filter_rows.len()
            + usize::from(!grid.filter_rows.is_empty())
            + grid.header_rows.len()
            + grid.body_rows.len();
        Ok((
            p.dest_row + rows.saturating_sub(1),
            p.dest_col + grid.width.saturating_sub(1),
        ))
    }

    fn pivot_fields_member(&mut self, id: u64, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "count" => {
                let (_, p) = self.pivot(id)?;
                Ok(Variant::Long(self.pivot_source_columns(&p)?.len() as i32))
            }
            "item" => self.call_object(&ObjRef::PivotFields(id), args),
            _ => Err(unsupported(&format!("PivotFields.{name}"))),
        }
    }

    fn pivot_field_by_key(&mut self, id: u64, key: &Variant) -> VResult<ObjRef> {
        let (_, p) = self.pivot(id)?;
        let columns = self.pivot_source_columns(&p)?;
        let idx = match key {
            Variant::Str(name) => columns
                .iter()
                .position(|c| c.eq_ignore_ascii_case(name))
                .ok_or_else(|| app_defined("Unable to get the PivotFields property"))?,
            other => {
                let n = crate::core::vba::value::bankers_round(other.to_f64()?) as i64;
                if n < 1 || n as usize > columns.len() {
                    return Err(app_defined("Unable to get the PivotFields property"));
                }
                n as usize - 1
            }
        };
        Ok(ObjRef::PivotField(id, idx as u32))
    }

    fn pivot_field_member(&mut self, id: u64, idx: u32, name: &str) -> VResult<Variant> {
        let (_, p) = self.pivot(id)?;
        let columns = self.pivot_source_columns(&p)?;
        let column = columns
            .get(idx as usize)
            .cloned()
            .ok_or_else(|| app_defined("Unable to get the PivotFields property"))?;
        let matches = |c: &String| c.eq_ignore_ascii_case(&column);
        match name.to_ascii_lowercase().as_str() {
            "name" => Ok(Variant::Str(column)),
            "orientation" => Ok(Variant::Long(
                if p.row_fields.iter().any(|f| matches(&f.column)) {
                    1
                } else if p.col_fields.iter().any(|f| matches(&f.column)) {
                    2
                } else if p.filter_fields.iter().any(|f| matches(&f.column)) {
                    3
                } else {
                    0
                },
            )),
            "currentpage" => {
                let field = p
                    .filter_fields
                    .iter()
                    .find(|f| matches(&f.column))
                    .ok_or_else(|| app_defined("Unable to get the CurrentPage property"))?;
                Ok(Variant::Str(match &field.selected_values {
                    Some(values) if values.len() == 1 => values[0].clone(),
                    _ => ALL_PAGES.to_string(),
                }))
            }
            _ => Err(unsupported(&format!("PivotField.{name}"))),
        }
    }

    fn style_fold<T: PartialEq>(
        &mut self,
        r: RangeRef,
        mixed: Variant,
        read: impl Fn(Option<&CellStyle>) -> T,
        wrap: impl Fn(T) -> Variant,
    ) -> VResult<Variant> {
        let sheet = self.sheet(r.sheet_id)?;
        let mut seen: Option<T> = None;
        for row in r.row..r.row.saturating_add(r.height).min(MAX_ROWS) {
            for col in r.col..r.col.saturating_add(r.width).min(MAX_COLS) {
                let value = read(sheet.get_cell_style(row as usize, col as usize));
                match &seen {
                    None => seen = Some(value),
                    Some(first) if *first == value => {}
                    Some(_) => return Ok(mixed),
                }
            }
        }
        Ok(seen.map(wrap).unwrap_or(Variant::Empty))
    }

    fn style_write(&mut self, r: RangeRef, edit: impl Fn(&mut CellStyle)) -> VResult<()> {
        if r.count() > MAX_ALLOCATED_CELLS {
            return Err(VbaError::new(7, "Out of memory: range too large to style"));
        }
        let idx = self.sheet_index(r.sheet_id)?;
        let sheet = &mut self.wb.sheets[idx];
        for row in r.row..r.row.saturating_add(r.height).min(MAX_ROWS) {
            for col in r.col..r.col.saturating_add(r.width).min(MAX_COLS) {
                sheet.update_cell_style(row as usize, col as usize, &edit);
            }
        }
        self.mutated = true;
        Ok(())
    }

    fn interior_member(&mut self, token: u64, name: &str) -> VResult<Variant> {
        let r = self.range(token, name)?;
        match name.to_ascii_lowercase().as_str() {
            "color" => self.style_fold(r, Variant::Double(0.0), color::interior_color, |c| {
                Variant::Double(f64::from(c))
            }),
            "colorindex" => self.style_fold(
                r,
                Variant::Null,
                |s| {
                    s.and_then(|s| s.bg_color.as_deref())
                        .and_then(color::nearest_color_index)
                        .unwrap_or(color::COLOR_INDEX_NONE)
                },
                Variant::Long,
            ),
            _ => Err(unsupported(&format!("Interior.{name}"))),
        }
    }

    fn font_member(&mut self, token: u64, name: &str) -> VResult<Variant> {
        let r = self.range(token, name)?;
        match name.to_ascii_lowercase().as_str() {
            "bold" => self.style_fold(
                r,
                Variant::Null,
                |s| s.and_then(|s| s.bold).unwrap_or(false),
                Variant::Boolean,
            ),
            "italic" => self.style_fold(
                r,
                Variant::Null,
                |s| s.and_then(|s| s.italic).unwrap_or(false),
                Variant::Boolean,
            ),
            "size" => self.style_fold(
                r,
                Variant::Null,
                |s| {
                    s.and_then(|s| s.font_size)
                        .unwrap_or(color::DEFAULT_FONT_SIZE)
                        .to_bits()
                },
                |bits| Variant::Double(f64::from_bits(bits)),
            ),
            "name" => self.style_fold(
                r,
                Variant::Null,
                |s| {
                    s.and_then(|s| s.font_family.clone())
                        .unwrap_or_else(|| color::DEFAULT_FONT_NAME.to_string())
                },
                Variant::Str,
            ),
            "color" => self.style_fold(r, Variant::Null, color::font_color, |c| {
                Variant::Double(f64::from(c))
            }),
            "colorindex" => self.style_fold(
                r,
                Variant::Null,
                |s| {
                    s.and_then(|s| s.font_color.as_deref())
                        .and_then(color::nearest_color_index)
                        .unwrap_or(color::FONT_COLOR_INDEX_AUTOMATIC)
                },
                Variant::Long,
            ),
            _ => Err(unsupported(&format!("Font.{name}"))),
        }
    }

    fn style_set(&mut self, obj: &ObjRef, name: &str, value: &Variant) -> VResult<()> {
        let (token, on_font) = match obj {
            ObjRef::Interior(t) => (*t, false),
            ObjRef::Font(t) => (*t, true),
            _ => unreachable!("style_set is only reached for Interior and Font"),
        };
        let r = self.range(token, name)?;
        let lower = name.to_ascii_lowercase();

        if lower == "color" {
            let hex = color::bgr_to_hex(long_arg(value)?);
            return self.style_write(r, move |s| {
                if on_font {
                    s.font_color = Some(hex.clone());
                } else {
                    s.bg_color = Some(hex.clone());
                }
            });
        }
        if lower == "colorindex" {
            let index = long_arg(value)?;
            let hex = if index == color::COLOR_INDEX_NONE {
                None
            } else {
                let slot = usize::try_from(index)
                    .ok()
                    .filter(|i| (1..=color::COLOR_INDEX_PALETTE.len()).contains(i))
                    .ok_or_else(|| app_defined("ColorIndex is out of range"))?;
                Some(color::COLOR_INDEX_PALETTE[slot - 1].to_string())
            };
            return self.style_write(r, move |s| {
                if on_font {
                    s.font_color = hex.clone();
                } else {
                    s.bg_color = hex.clone();
                }
            });
        }
        if !on_font {
            return Err(unsupported(&format!("Interior.{name}")));
        }
        match lower.as_str() {
            "bold" => {
                let on = value.to_bool()?;
                self.style_write(r, move |s| s.bold = Some(on))
            }
            "italic" => {
                let on = value.to_bool()?;
                self.style_write(r, move |s| s.italic = Some(on))
            }
            "underline" => {
                let on = value.to_bool()?;
                self.style_write(r, move |s| s.underline = Some(on))
            }
            "size" => {
                let size = value.to_f64()?;
                if !size.is_finite() || size <= 0.0 {
                    return Err(app_defined("Font.Size must be a positive number"));
                }
                self.style_write(r, move |s| s.font_size = Some(size))
            }
            "name" => {
                let family = value.to_vba_string()?;
                self.style_write(r, move |s| s.font_family = Some(family.clone()))
            }
            _ => Err(unsupported(&format!("Font.{name}"))),
        }
    }

    fn structural_edit(&mut self, r: RangeRef, insert: bool, member: &str) -> VResult<()> {
        let (axis, at, count) = if r.width == MAX_COLS {
            (Axis::Row, r.row, r.height)
        } else if r.height == MAX_ROWS {
            (Axis::Col, r.col, r.width)
        } else {
            return Err(unsupported(&format!(
                "Range.{member} on a range that is not a whole row or column"
            )));
        };

        let sheet_idx = self.sheet_index(r.sheet_id)?;
        let (rows, cols) = {
            let sheet = &self.wb.sheets[sheet_idx];
            (sheet.row_count(), sheet.col_count())
        };

        let grid_count = if insert {
            let added = u64::from(count)
                * match axis {
                    Axis::Row => cols as u64,
                    Axis::Col => rows as u64,
                };
            if added > MAX_ALLOCATED_CELLS {
                return Err(VbaError::new(
                    7,
                    format!("Out of memory: Range.{member} would allocate {added} cells"),
                ));
            }
            count
        } else {
            let allocated = match axis {
                Axis::Row => rows as u32,
                Axis::Col => cols as u32,
            };
            count.min(allocated.saturating_sub(at))
        };

        for _ in 0..grid_count {
            let done = match (axis, insert) {
                (Axis::Row, true) => self.wb.insert_row(sheet_idx, at as usize),
                (Axis::Row, false) => self.wb.delete_row(sheet_idx, at as usize),
                (Axis::Col, true) => self.wb.insert_col(sheet_idx, at as usize),
                (Axis::Col, false) => self.wb.delete_col(sheet_idx, at as usize),
            };
            if done.is_err() {
                break;
            }
        }

        self.shift_ranges(&GridEdit {
            sheet_id: r.sheet_id,
            axis,
            at: at as usize,
            count: count as usize,
            insert,
            band: None,
        });

        self.mutated = true;
        self.stale = false;
        Ok(())
    }

    fn shift_ranges(&mut self, edit: &GridEdit) {
        for state in self.ranges.values_mut() {
            let RangeState::Live(r) = state else {
                continue;
            };
            if r.sheet_id != edit.sheet_id {
                continue;
            }
            let (start, len) = match edit.axis {
                Axis::Row => (r.row, r.height),
                Axis::Col => (r.col, r.width),
            };
            let unbounded = match edit.axis {
                Axis::Row => r.height == MAX_ROWS,
                Axis::Col => r.width == MAX_COLS,
            };
            if unbounded {
                continue;
            }
            let end = start as usize + len as usize - 1;
            match shift_span(start as usize, end, edit.at, edit.count, edit.insert) {
                Some((new_start, new_end)) => {
                    let new_len = (new_end - new_start + 1) as u32;
                    match edit.axis {
                        Axis::Row => {
                            r.row = new_start as u32;
                            r.height = new_len;
                        }
                        Axis::Col => {
                            r.col = new_start as u32;
                            r.width = new_len;
                        }
                    }
                }
                None => *state = RangeState::Dead,
            }
        }
    }

    fn range_index(&mut self, r: RangeRef, args: &[Variant]) -> VResult<Variant> {
        let row = int_arg(args, 0)?;
        let col = if args.len() > 1 { int_arg(args, 1)? } else { 1 };
        if row < 1 || col < 1 {
            return Err(VbaError::subscript());
        }
        let row = i64::from(r.row) + row - 1;
        let col = i64::from(r.col) + col - 1;
        if row >= i64::from(MAX_ROWS) || col >= i64::from(MAX_COLS) {
            return Err(VbaError::subscript());
        }
        Ok(Variant::Object(
            self.new_range(r.sheet_id, row as u32, col as u32, 1, 1),
        ))
    }

    fn read_range(&mut self, r: RangeRef, value2: bool) -> VResult<Variant> {
        self.recalculate();
        if r.is_single() {
            let sheet = self.sheet(r.sheet_id)?;
            return Ok(cell_value(sheet, r.row, r.col, value2));
        }
        if r.count() > MAX_ALLOCATED_CELLS {
            return Err(VbaError::new(7, "Out of memory: range too large to read"));
        }
        let sheet = self.sheet(r.sheet_id)?;
        let mut values = Vec::with_capacity(r.count() as usize);
        for dr in 0..r.height {
            for dc in 0..r.width {
                values.push(cell_value(sheet, r.row + dr, r.col + dc, value2));
            }
        }
        Ok(Variant::Array(std::rc::Rc::new(VarArray::new_2d_1based(
            r.height as usize,
            r.width as usize,
            values,
        ))))
    }

    fn read_formula(&mut self, r: RangeRef) -> VResult<Variant> {
        self.recalculate();
        let sheet = self.sheet(r.sheet_id)?;
        if r.is_single() {
            return Ok(Variant::Str(cell_formula(sheet, r.row, r.col)));
        }
        if r.count() > MAX_ALLOCATED_CELLS {
            return Err(VbaError::new(7, "Out of memory: range too large to read"));
        }
        let mut values = Vec::with_capacity(r.count() as usize);
        for dr in 0..r.height {
            for dc in 0..r.width {
                values.push(Variant::Str(cell_formula(sheet, r.row + dr, r.col + dc)));
            }
        }
        Ok(Variant::Array(std::rc::Rc::new(VarArray::new_2d_1based(
            r.height as usize,
            r.width as usize,
            values,
        ))))
    }

    fn write_range(&mut self, r: RangeRef, value: &Variant) -> VResult<()> {
        let value = match value {
            Variant::Object(o) => {
                let o = *o;
                &self.default_value(&o)?
            }
            other => other,
        };
        if let Variant::Array(arr) = value
            && !r.is_single()
            && arr.dims.len() == 2
        {
            let last_row = u64::from(r.row) + u64::from(r.height) - 1;
            let last_col = u64::from(r.col) + u64::from(r.width) - 1;
            if (last_row + 1) * (last_col + 1) > MAX_ALLOCATED_CELLS {
                return Err(VbaError::new(
                    7,
                    format!(
                        "Out of memory: writing {} would allocate more than {} cells",
                        format_address(&r, true, true),
                        MAX_ALLOCATED_CELLS
                    ),
                ));
            }
            let (r_lo, r_hi) = arr.dims[0];
            let (c_lo, c_hi) = arr.dims[1];
            let sheet_idx = self.sheet_index(r.sheet_id)?;
            self.wb.sheets[sheet_idx].ensure_capacity(last_row as usize, last_col as usize);
            for dr in 0..r.height {
                for dc in 0..r.width {
                    let ai = r_lo + dr as i32;
                    let aj = c_lo + dc as i32;
                    let cell_val = if ai <= r_hi && aj <= c_hi {
                        arr.get_nd(&[ai, aj])?
                    } else {
                        Variant::ErrValue(2042)
                    };
                    let src = cell_src(&cell_val)?;
                    self.wb.sheets[sheet_idx].set_cell_src(
                        (r.row + dr) as usize,
                        (r.col + dc) as usize,
                        src,
                    );
                }
            }
            self.mutated = true;
            self.stale = true;
            if self.enable_events {
                self.pending_cell_changes.push(r);
            }
            return Ok(());
        }
        let scalar = match value {
            Variant::Array(a) => {
                let lo0 = a.dims.first().map(|d| d.0).unwrap_or(1);
                if a.dims.len() == 2 {
                    let lo1 = a.dims[1].0;
                    a.get_nd(&[lo0, lo1])?
                } else {
                    a.get_nd(&[lo0])?
                }
            }
            other => other.clone(),
        };
        let src = cell_src(&scalar)?;
        let date_format = match &scalar {
            Variant::Date(serial) => Some(if serial.fract() == 0.0 {
                "m/d/yy"
            } else {
                "m/d/yy h:mm"
            }),
            _ => None,
        };

        let last_row = u64::from(r.row) + u64::from(r.height) - 1;
        let last_col = u64::from(r.col) + u64::from(r.width) - 1;
        if (last_row + 1) * (last_col + 1) > MAX_ALLOCATED_CELLS {
            return Err(VbaError::new(
                7,
                format!(
                    "Out of memory: writing {} would allocate more than {} cells",
                    format_address(&r, true, true),
                    MAX_ALLOCATED_CELLS
                ),
            ));
        }

        let idx = self.sheet_index(r.sheet_id)?;
        let sheet = &mut self.wb.sheets[idx];
        sheet.ensure_capacity(last_row as usize, last_col as usize);
        for dr in 0..r.height {
            for dc in 0..r.width {
                let (row, col) = ((r.row + dr) as usize, (r.col + dc) as usize);
                sheet.set_cell_src(row, col, src.clone());
                if let Some(code) = date_format {
                    sheet.update_cell_style(row, col, |s| {
                        s.num_format = Some(code.to_string());
                    });
                }
            }
        }
        self.mutated = true;
        self.stale = true;
        if self.enable_events {
            self.pending_cell_changes.push(r);
        }
        Ok(())
    }

    fn application_member(&mut self, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "worksheetfunction" => return Ok(Variant::Object(ObjRef::WorksheetFunction)),
            "enableevents" => return Ok(Variant::Boolean(self.enable_events)),
            "screenupdating" => return Ok(Variant::Boolean(self.screen_updating)),
            "displayalerts" => return Ok(Variant::Boolean(self.display_alerts)),
            "calculation" => return Ok(Variant::Long(self.calculation)),
            "activesheet" => return Ok(Variant::Object(ObjRef::Worksheet(self.active_sheet))),
            "activeworkbook" | "thisworkbook" => return Ok(Variant::Object(ObjRef::Workbook)),
            "worksheets" | "sheets" => return Ok(Variant::Object(ObjRef::Worksheets)),
            "name" => return Ok(Variant::Str("Microsoft Excel".to_string())),
            "version" => return Ok(Variant::Str("16.0".to_string())),
            "volatile" => return Ok(Variant::Empty),
            "calculate" => {
                self.stale = true;
                self.recalculate();
                return Ok(Variant::Empty);
            }
            "evaluate" => {
                let formula = args
                    .first()
                    .ok_or_else(VbaError::invalid_call)?
                    .to_vba_string()?;
                return self.evaluate_formula_str(&formula);
            }
            "intersect" => return self.intersect_ranges(args),
            "union" => return self.union_ranges(args),
            _ => {}
        }
        self.worksheet_function(name, args, false)
    }

    fn evaluate_formula_str(&mut self, formula: &str) -> VResult<Variant> {
        let stripped = formula.trim().strip_prefix('=').unwrap_or(formula.trim());
        if let Some((row, col, height, width)) = parse_address(stripped) {
            return Ok(Variant::Object(self.new_range(
                self.active_sheet,
                row,
                col,
                height,
                width,
            )));
        }
        let _ = self.wb.evaluate();
        self.stale = false;
        let parsed = crate::core::parser::parse_excel_formula(stripped)
            .map_err(|_| app_defined(format!("Cannot evaluate formula: {formula}")))?;
        let sheet_idx = self.sheet_index(self.active_sheet)?;
        let mut ctx = crate::core::engine::Context::new();
        for s in &self.wb.sheets {
            ctx.add_table(s.name.clone(), s);
        }
        ctx.pivot_tables = &self.wb.pivot_tables;
        ctx.defined_names = &self.wb.defined_names;
        ctx.sheet_order = self.wb.sheets.iter().map(|s| s.name.clone()).collect();
        match self.wb.sheets[sheet_idx].evaluate_parsed_expr(&parsed, Some(&ctx)) {
            Ok(res) => Ok(result_to_variant(&res)),
            Err(_) => Ok(Variant::ErrValue(2015)),
        }
    }

    fn intersect_ranges(&mut self, args: &[Variant]) -> VResult<Variant> {
        if args.len() < 2 {
            return Err(VbaError::invalid_call());
        }
        let mut cur: Option<RangeRef> = None;
        for arg in args {
            let Variant::Object(ObjRef::Range(tok)) = arg else {
                return Err(VbaError::type_mismatch());
            };
            let r = self.range(*tok, "Intersect")?;
            match cur {
                None => cur = Some(r),
                Some(acc) => {
                    if acc.sheet_id != r.sheet_id {
                        return Ok(Variant::Object(ObjRef::Nothing));
                    }
                    let r0 = acc.row.max(r.row);
                    let c0 = acc.col.max(r.col);
                    let r1 = (acc.row + acc.height).min(r.row + r.height);
                    let c1 = (acc.col + acc.width).min(r.col + r.width);
                    if r0 >= r1 || c0 >= c1 {
                        return Ok(Variant::Object(ObjRef::Nothing));
                    }
                    cur = Some(RangeRef {
                        sheet_id: acc.sheet_id,
                        row: r0,
                        col: c0,
                        height: r1 - r0,
                        width: c1 - c0,
                    });
                }
            }
        }
        let r = cur.unwrap();
        Ok(Variant::Object(
            self.new_range(r.sheet_id, r.row, r.col, r.height, r.width),
        ))
    }

    fn union_ranges(&mut self, args: &[Variant]) -> VResult<Variant> {
        if args.len() < 2 {
            return Err(VbaError::invalid_call());
        }
        let mut cur: Option<RangeRef> = None;
        for arg in args {
            let Variant::Object(ObjRef::Range(tok)) = arg else {
                return Err(VbaError::type_mismatch());
            };
            let r = self.range(*tok, "Union")?;
            match cur {
                None => cur = Some(r),
                Some(acc) => {
                    if acc.sheet_id != r.sheet_id {
                        return Err(app_defined(
                            "Method 'Union' of object '_Application' failed",
                        ));
                    }
                    let r0 = acc.row.min(r.row);
                    let c0 = acc.col.min(r.col);
                    let r1 = (acc.row + acc.height).max(r.row + r.height);
                    let c1 = (acc.col + acc.width).max(r.col + r.width);
                    cur = Some(RangeRef {
                        sheet_id: acc.sheet_id,
                        row: r0,
                        col: c0,
                        height: r1 - r0,
                        width: c1 - c0,
                    });
                }
            }
        }
        let r = cur.unwrap();
        Ok(Variant::Object(
            self.new_range(r.sheet_id, r.row, r.col, r.height, r.width),
        ))
    }

    fn names_member(&mut self, name: &str, args: &[Variant]) -> VResult<Variant> {
        match name.to_ascii_lowercase().as_str() {
            "count" => Ok(Variant::Long(self.wb.defined_names.len() as i32)),
            "item" => {
                let key = args.first().ok_or_else(VbaError::invalid_call)?;
                let idx = if let Variant::Str(n) = key {
                    self.wb
                        .defined_names
                        .iter()
                        .position(|d| d.name.eq_ignore_ascii_case(n))
                        .ok_or_else(|| app_defined("Application-defined or object-defined error"))?
                } else {
                    let i = crate::core::vba::value::bankers_round(key.to_f64()?) as i64;
                    if i < 1 || (i as usize) > self.wb.defined_names.len() {
                        return Err(VbaError::subscript());
                    }
                    i as usize - 1
                };
                Ok(Variant::Object(ObjRef::Name(idx)))
            }
            "add" => {
                let n = args
                    .first()
                    .ok_or_else(VbaError::invalid_call)?
                    .to_vba_string()?;
                let refers_to = args
                    .get(1)
                    .ok_or_else(VbaError::invalid_call)?
                    .to_vba_string()?;
                self.wb.add_defined_name(crate::core::DefinedName {
                    name: n.clone(),
                    formula: refers_to,
                    local_sheet_id: None,
                    comment: None,
                    hidden: false,
                });
                let idx = self
                    .wb
                    .defined_names
                    .iter()
                    .position(|d| d.name.eq_ignore_ascii_case(&n))
                    .unwrap_or(0);
                self.mutated = true;
                Ok(Variant::Object(ObjRef::Name(idx)))
            }
            _ => Err(unsupported(&format!("Names.{name}"))),
        }
    }

    fn name_member(&mut self, idx: usize, name: &str) -> VResult<Variant> {
        let dn = self
            .wb
            .defined_names
            .get(idx)
            .cloned()
            .ok_or_else(VbaError::subscript)?;
        match name.to_ascii_lowercase().as_str() {
            "name" => Ok(Variant::Str(dn.name)),
            "refersto" | "value" => Ok(Variant::Str(dn.formula)),
            "delete" => {
                self.wb.defined_names.remove(idx);
                self.mutated = true;
                Ok(Variant::Empty)
            }
            _ => Err(unsupported(&format!("Name.{name}"))),
        }
    }

    fn cell_non_empty(&self, sheet: &Sheet, row: u32, col: u32) -> bool {
        let cr = CellRef::new(row as usize, col as usize);
        sheet.get_src(&cr).is_some_and(|s| !s.is_empty())
            || !matches!(sheet.get_result_data(&cr), ResultData::None)
    }

    fn range_end(&self, sheet_id: u64, row: u32, col: u32, dir: i32) -> VResult<(u32, u32)> {
        let sheet = self.sheet(sheet_id)?;
        let (dr, dc): (i32, i32) = match dir {
            -4162 => (-1, 0),
            -4121 => (1, 0),
            -4159 => (0, -1),
            -4161 => (0, 1),
            _ => return Err(app_defined("Invalid direction for Range.End")),
        };
        let max_r = (sheet.row_count() as u32).max(row + 1);
        let max_c = (sheet.col_count() as u32).max(col + 1);
        let cur_non_empty = self.cell_non_empty(sheet, row, col);
        let step = |r: u32, c: u32| -> Option<(u32, u32)> {
            let nr = r as i64 + i64::from(dr);
            let nc = c as i64 + i64::from(dc);
            if nr < 0 || nc < 0 || nr >= i64::from(MAX_ROWS) || nc >= i64::from(MAX_COLS) {
                None
            } else {
                Some((nr as u32, nc as u32))
            }
        };
        let Some((mut r, mut c)) = step(row, col) else {
            return Ok((row, col));
        };
        if cur_non_empty && self.cell_non_empty(sheet, r, c) {
            while let Some((nr, nc)) = step(r, c) {
                if nr >= max_r || nc >= max_c || !self.cell_non_empty(sheet, nr, nc) {
                    break;
                }
                r = nr;
                c = nc;
            }
            return Ok((r, c));
        }
        loop {
            if self.cell_non_empty(sheet, r, c) {
                return Ok((r, c));
            }
            let Some((nr, nc)) = step(r, c) else {
                return Ok((r, c));
            };
            if (dr > 0 && nr >= max_r) || (dc > 0 && nc >= max_c) {
                return Ok((
                    if dr > 0 { MAX_ROWS - 1 } else { r },
                    if dc > 0 { MAX_COLS - 1 } else { c },
                ));
            }
            r = nr;
            c = nc;
        }
    }

    fn current_region(&self, sheet_id: u64, row: u32, col: u32) -> VResult<(u32, u32, u32, u32)> {
        let sheet = self.sheet(sheet_id)?;
        let max_r = sheet.row_count() as u32;
        let max_c = sheet.col_count() as u32;
        if row >= max_r || col >= max_c {
            return Ok((row, col, 1, 1));
        }
        let mut r0 = row;
        let mut r1 = row;
        let mut c0 = col;
        let mut c1 = col;
        loop {
            let mut grew = false;
            if r0 > 0 && (c0..=c1).any(|c| self.cell_non_empty(sheet, r0 - 1, c)) {
                r0 -= 1;
                grew = true;
            }
            if r1 + 1 < max_r && (c0..=c1).any(|c| self.cell_non_empty(sheet, r1 + 1, c)) {
                r1 += 1;
                grew = true;
            }
            if c0 > 0 && (r0..=r1).any(|r| self.cell_non_empty(sheet, r, c0 - 1)) {
                c0 -= 1;
                grew = true;
            }
            if c1 + 1 < max_c && (r0..=r1).any(|r| self.cell_non_empty(sheet, r, c1 + 1)) {
                c1 += 1;
                grew = true;
            }
            if !grew {
                break;
            }
        }
        Ok((r0, c0, r1 - r0 + 1, c1 - c0 + 1))
    }

    fn worksheet_function(
        &mut self,
        name: &str,
        args: &[Variant],
        raises: bool,
    ) -> VResult<Variant> {
        let upper = name.to_uppercase();
        self.recalculate();

        let mut exprs = Vec::with_capacity(args.len());
        for a in args {
            if let Some(n) = a.error_number() {
                return self.function_failure(raises, name, error_text(n));
            }
            exprs.push(self.arg_expr(a)?);
        }

        match self.wb.call_worksheet_function(&upper, &exprs) {
            Ok(ResultData::Error(e)) => self.function_failure(raises, name, &e),
            Ok(value) => Ok(result_to_variant(&value)),
            Err(_) => Err(unsupported(&format!("WorksheetFunction.{name}"))),
        }
    }

    fn function_failure(&self, raises: bool, name: &str, error: &str) -> VResult<Variant> {
        if raises {
            Err(app_defined(format!(
                "Unable to get the {name} property of the WorksheetFunction class: {error}"
            )))
        } else {
            Ok(Variant::ErrValue(error_code(error)))
        }
    }

    fn arg_expr(&mut self, v: &Variant) -> VResult<FExpr> {
        Ok(match v {
            Variant::Object(ObjRef::Range(token)) => {
                let r = self.range(*token, "Value")?;
                let sheet = self.sheet(r.sheet_id)?.name.clone();
                FExpr::RangeRef {
                    sheet: Some(sheet),
                    start_row: r.row as usize,
                    start_col: r.col as usize,
                    end_row: (r.row + r.height - 1) as usize,
                    end_col: (r.col + r.width - 1) as usize,
                    start_row_abs: true,
                    start_col_abs: true,
                    end_row_abs: true,
                    end_col_abs: true,
                }
            }
            Variant::Object(o) => {
                return Err(unsupported(&format!(
                    "a {} as a worksheet function argument",
                    o.type_name()
                )));
            }
            Variant::Array(a) => FExpr::List(
                a.values
                    .iter()
                    .map(scalar_expr)
                    .collect::<VResult<Vec<_>>>()?,
            ),
            other => scalar_expr(other)?,
        })
    }
}

fn scalar_expr(v: &Variant) -> VResult<FExpr> {
    Ok(match v {
        Variant::Boolean(b) => FExpr::Boolean(*b),
        Variant::Str(s) => FExpr::String(s.clone()),
        Variant::Empty | Variant::Null => FExpr::Number(0.0),
        other => FExpr::Number(other.to_f64()?),
    })
}

fn int_arg(args: &[Variant], i: usize) -> VResult<i64> {
    let v = args.get(i).cloned().unwrap_or(Variant::Empty);
    let f = v.to_f64()?;
    if !f.is_finite() || f.abs() > i64::MAX as f64 {
        return Err(VbaError::overflow());
    }
    Ok(crate::core::vba::value::bankers_round(f) as i64)
}

fn long_arg(v: &Variant) -> VResult<i32> {
    let n = int_arg(std::slice::from_ref(v), 0)?;
    i32::try_from(n).map_err(|_| VbaError::overflow())
}

fn positive_dim(v: &Variant) -> VResult<u32> {
    let f = crate::core::vba::value::bankers_round(v.to_f64()?);
    if f < 1.0 || f > f64::from(MAX_ROWS) {
        return Err(app_defined("Resize dimension must be at least 1"));
    }
    Ok(f as u32)
}

fn band_args(
    args: &[Variant],
    axis_len: u32,
    parse_one: fn(&str) -> Option<u32>,
) -> VResult<(u32, u32)> {
    let Some(arg) = args.first().filter(|v| !v.is_empty()) else {
        return Ok((0, axis_len));
    };
    if let Variant::Str(text) = arg {
        let text = text.trim();
        let (first, last) = match text.split_once(':') {
            Some((a, b)) => (
                parse_one(a.trim()).ok_or_else(VbaError::subscript)?,
                parse_one(b.trim()).ok_or_else(VbaError::subscript)?,
            ),
            None => {
                let one = parse_one(text).ok_or_else(VbaError::subscript)?;
                (one, one)
            }
        };
        let (lo, hi) = (first.min(last), first.max(last));
        if hi >= axis_len {
            return Err(VbaError::subscript());
        }
        return Ok((lo, hi - lo + 1));
    }
    let n = int_arg(args, 0)?;
    if n < 1 || n > i64::from(axis_len) {
        return Err(VbaError::subscript());
    }
    Ok((n as u32 - 1, 1))
}

fn format_address(r: &RangeRef, row_abs: bool, col_abs: bool) -> String {
    let rd = if row_abs { "$" } else { "" };
    let cd = if col_abs { "$" } else { "" };
    let (r1, r2) = (r.row + 1, r.row + r.height);
    let (c1, c2) = (r.col, r.col + r.width - 1);
    if r.width == MAX_COLS {
        return format!("{rd}{r1}:{rd}{r2}");
    }
    if r.height == MAX_ROWS {
        return format!(
            "{cd}{}:{cd}{}",
            col_idx_to_letters(c1 as usize),
            col_idx_to_letters(c2 as usize)
        );
    }
    let start = format!("{cd}{}{rd}{r1}", col_idx_to_letters(c1 as usize));
    if r.is_single() {
        return start;
    }
    format!("{start}:{cd}{}{rd}{r2}", col_idx_to_letters(c2 as usize))
}

fn parse_address(text: &str) -> Option<(u32, u32, u32, u32)> {
    let text = text.trim();
    if text.is_empty() {
        return None;
    }
    let (a, b) = match text.split_once(':') {
        Some((a, b)) => (a, Some(b)),
        None => (text, None),
    };
    if let Some(b) = b
        && let (Some(c1), Some(c2)) = (parse_col(a), parse_col(b))
    {
        let (lo, hi) = (c1.min(c2), c1.max(c2));
        return Some((0, lo, MAX_ROWS, hi - lo + 1));
    }
    if let Some(b) = b
        && let (Some(r1), Some(r2)) = (parse_row(a), parse_row(b))
    {
        let (lo, hi) = (r1.min(r2), r1.max(r2));
        return Some((lo, 0, hi - lo + 1, MAX_COLS));
    }
    let (r1, c1) = parse_cell(a)?;
    let Some(b) = b else {
        return Some((r1, c1, 1, 1));
    };
    let (r2, c2) = parse_cell(b)?;
    let (rlo, rhi) = (r1.min(r2), r1.max(r2));
    let (clo, chi) = (c1.min(c2), c1.max(c2));
    Some((rlo, clo, rhi - rlo + 1, chi - clo + 1))
}

fn parse_cell(s: &str) -> Option<(u32, u32)> {
    let s = s.trim().trim_start_matches('$');
    let split = s.find(|c: char| c.is_ascii_digit())?;
    let (letters, rest) = s.split_at(split);
    let col = parse_col(letters)?;
    let row = parse_row(rest)?;
    Some((row, col))
}

fn parse_col(s: &str) -> Option<u32> {
    let s = s.trim().trim_start_matches('$');
    if s.is_empty() || s.len() > 3 || !s.chars().all(|c| c.is_ascii_alphabetic()) {
        return None;
    }
    let mut col: u32 = 0;
    for c in s.chars() {
        col = col * 26 + (c.to_ascii_uppercase() as u32 - 'A' as u32 + 1);
    }
    if col == 0 || col > MAX_COLS {
        return None;
    }
    Some(col - 1)
}

fn parse_row(s: &str) -> Option<u32> {
    let s = s.trim().trim_start_matches('$');
    if s.is_empty() || !s.chars().all(|c| c.is_ascii_digit()) {
        return None;
    }
    let row: u32 = s.parse().ok()?;
    if row == 0 || row > MAX_ROWS {
        return None;
    }
    Some(row - 1)
}

fn cell_value(sheet: &Sheet, row: u32, col: u32, value2: bool) -> Variant {
    let cell = CellRef::new(row as usize, col as usize);
    let is_date = !value2
        && sheet
            .get_cell_style(row as usize, col as usize)
            .and_then(|s| s.num_format.as_deref())
            .is_some_and(crate::core::date::is_date_code);
    match sheet.get_result_data(&cell) {
        ResultData::None => Variant::Empty,
        ResultData::Boolean(b) => Variant::Boolean(b),
        ResultData::Integer(i) if is_date && i >= 0 => Variant::Date(i as f64),
        ResultData::Integer(i) => Variant::Double(i as f64),
        ResultData::Float(f) if is_date && f >= 0.0 => Variant::Date(f),
        ResultData::Float(f) => Variant::Double(f),
        ResultData::String(s) => Variant::Str(s),
        ResultData::Error(e) => Variant::ErrValue(error_code(&e)),
        other => Variant::Str(other.to_string()),
    }
}

fn cell_formula(sheet: &Sheet, row: u32, col: u32) -> String {
    let cell = CellRef::new(row as usize, col as usize);
    let src = sheet.get_src_str(&cell);
    if src.starts_with('=') {
        return src;
    }
    if let Some(inner) = src.strip_prefix('"').and_then(|s| s.strip_suffix('"')) {
        return inner.to_string();
    }
    src
}

fn cell_src(v: &Variant) -> VResult<String> {
    Ok(match v {
        Variant::Empty | Variant::Null => String::new(),
        Variant::Boolean(b) => if *b { "TRUE" } else { "FALSE" }.to_string(),
        Variant::Str(s) => match s.trim().parse::<f64>() {
            Ok(f) if f.is_finite() => format_number(f),
            _ => s.clone(),
        },
        Variant::ErrValue(n) => error_text(*n).to_string(),
        Variant::Object(_) | Variant::Array(_) | Variant::Udt(_) | Variant::Missing => {
            return Err(VbaError::type_mismatch());
        }
        other => {
            let f = other.to_f64()?;
            if !f.is_finite() {
                "#NUM!".to_string()
            } else {
                format_number(f)
            }
        }
    })
}

fn result_to_variant(v: &ResultData) -> Variant {
    match v {
        ResultData::None => Variant::Empty,
        ResultData::Boolean(b) => Variant::Boolean(*b),
        ResultData::Integer(i) => Variant::Double(*i as f64),
        ResultData::Float(f) => Variant::Double(*f),
        ResultData::String(s) => Variant::Str(s.clone()),
        ResultData::Error(e) => Variant::ErrValue(error_code(e)),
        other => Variant::Str(other.to_string()),
    }
}

const ERROR_CODES: &[(&str, i32)] = &[
    ("#NULL!", 2000),
    ("#DIV/0!", 2007),
    ("#VALUE!", 2015),
    ("#REF!", 2023),
    ("#NAME?", 2029),
    ("#NUM!", 2036),
    ("#N/A", 2042),
];

fn error_code(text: &str) -> i32 {
    ERROR_CODES
        .iter()
        .find(|(s, _)| text.starts_with(s))
        .map(|(_, n)| *n)
        .unwrap_or(2015)
}

fn error_text(code: i32) -> &'static str {
    ERROR_CODES
        .iter()
        .find(|(_, n)| *n == code)
        .map(|(s, _)| *s)
        .unwrap_or("#VALUE!")
}

#[cfg(test)]
mod tests {
    use crate::core::engine::{Sheet, SheetInit};
    use crate::core::workbook::WorkbookManager;

    fn fixture() -> WorkbookManager {
        let mut wb = WorkbookManager {
            sheets: vec![
                Sheet::new(SheetInit {
                    name: Some("Sheet1".to_string()),
                    rows: 6,
                    cols: 8,
                    ..Default::default()
                }),
                Sheet::new(SheetInit {
                    name: Some("Sheet2".to_string()),
                    rows: 4,
                    cols: 4,
                    ..Default::default()
                }),
            ],
            charts: Vec::new(),
            pivot_tables: Vec::new(),
            vba_project: None,
            defined_names: Vec::new(),
            locale: crate::core::locale::Locale::default(),
            date1904: false,
            source_package: None,
            calc_state: Default::default(),
        };
        let s = &mut wb.sheets[0];
        for (row, (a, b)) in [(1, 10), (2, 20), (3, 30)].into_iter().enumerate() {
            s.set_cell_src(row, 0, a.to_string());
            s.set_cell_src(row, 1, b.to_string());
        }
        s.set_cell_src(0, 2, "46195".to_string());
        s.set_cell_src(1, 2, "46195.5".to_string());
        for row in 0..2 {
            s.update_cell_style(row, 2, |st| st.num_format = Some("m/d/yy".to_string()));
        }
        s.set_cell_src(0, 3, "=A1*2".to_string());
        s.set_cell_src(1, 3, "\"hi\"".to_string());
        s.set_cell_src(0, 4, "TRUE".to_string());
        s.set_cell_src(0, 5, "=1/0".to_string());
        wb.evaluate().unwrap();
        wb
    }

    fn probe(setup_and_expr: &str) -> String {
        let (setup, expr) = match setup_and_expr.rsplit_once("::") {
            Some((s, e)) => (s.replace("\\n", "\n    "), e.to_string()),
            None => (String::new(), setup_and_expr.to_string()),
        };
        let source = format!(
            "Attribute VB_Name = \"H\"\n\
             Function Gen()\n    \
             Dim ws As Worksheet, wb As Workbook\n    \
             Set wb = ThisWorkbook\n    \
             Set ws = wb.Worksheets(\"Sheet1\")\n    \
             Dim v, s, c\n    \
             {setup}\n    \
             Gen = {expr}\nEnd Function\n"
        );
        let mut wb = fixture();
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "H".to_string(),
            crate::core::VbaModuleKind::Standard,
            source,
            None,
        )
        .unwrap();
        match wb.run_macro(Some("H"), "Gen", &[]) {
            Ok(out) => format!("{}|{}", out.type_name, out.value.unwrap_or_default()),
            Err(crate::Error::VbaRuntime { number, .. }) => format!("ERR|{number}"),
            Err(e) => format!("FAIL|{e}"),
        }
    }

    #[test]
    fn objects_report_the_type_names_excel_reports() {
        assert_eq!(probe("TypeName(wb)"), "String|Workbook");
        assert_eq!(probe("TypeName(ws)"), "String|Worksheet");
        assert_eq!(probe("TypeName(ws.Range(\"A1\"))"), "String|Range");
        assert_eq!(probe("TypeName(ws.Range(\"A1:B2\"))"), "String|Range");
        assert_eq!(probe("TypeName(ws.Cells)"), "String|Range");
        assert_eq!(probe("TypeName(wb.Worksheets)"), "String|Sheets");
        assert_eq!(probe("TypeName(wb.Sheets)"), "String|Sheets");
        assert_eq!(probe("TypeName(wb.Worksheets(1))"), "String|Worksheet");
    }

    #[test]
    fn addresses_and_shape() {
        assert_eq!(probe("ws.Range(\"A1\").Address"), "String|$A$1");
        assert_eq!(probe("ws.Range(\"A1:B2\").Address"), "String|$A$1:$B$2");
        assert_eq!(probe("ws.Range(\"A1\").Address(False, False)"), "String|A1");
        assert_eq!(probe("ws.Cells(2, 3).Address"), "String|$C$2");
        assert_eq!(
            probe("ws.Range(\"A1\", \"B2\").Address"),
            "String|$A$1:$B$2"
        );
        assert_eq!(
            probe("ws.Range(ws.Cells(1, 1), ws.Cells(2, 2)).Address"),
            "String|$A$1:$B$2"
        );
        assert_eq!(
            probe("ws.Range(\"B2\").Offset(1, 1).Address"),
            "String|$C$3"
        );
        assert_eq!(
            probe("ws.Range(\"B2\").Offset(-1, 0).Address"),
            "String|$B$1"
        );
        assert_eq!(
            probe("ws.Range(\"A1:B2\").Resize(3, 1).Address"),
            "String|$A$1:$A$3"
        );
        assert_eq!(probe("ws.Cells.Address"), "String|$1:$1048576");
        assert_eq!(probe("CStr(ws.Range(\"A1:B2\").Count)"), "String|4");
        assert_eq!(probe("TypeName(ws.Range(\"A1:B2\").Count)"), "String|Long");
        assert_eq!(
            probe("ws.Range(\"A1\").Row & \",\" & ws.Range(\"B2\").Column"),
            "String|1,2"
        );
        assert_eq!(
            probe("ws.Range(\"B2:C4\").Row & \",\" & ws.Range(\"B2:C4\").Column"),
            "String|2,2"
        );
    }

    #[test]
    fn a_whole_sheet_count_overflows_a_long_exactly_as_in_excel() {
        assert_eq!(probe("CStr(ws.Cells.Count)"), "ERR|6");
    }

    #[test]
    fn range_errors_are_the_numbers_excel_reports() {
        assert_eq!(probe("ws.Range(\"nope!!\").Address"), "ERR|1004");
        assert_eq!(probe("ws.Range(\"\").Address"), "ERR|1004");
        assert_eq!(probe("ws.Range(\"A1\").Offset(-1, 0).Address"), "ERR|1004");
        assert_eq!(probe("ws.Range(\"A1\").Resize(0, 1).Address"), "ERR|1004");
        assert_eq!(probe("wb.Worksheets(\"nope\").Name"), "ERR|9");
        assert_eq!(probe("wb.Worksheets(5).Name"), "ERR|9");
    }

    #[test]
    fn for_each_over_a_range_is_row_major() {
        assert_eq!(
            probe(
                "For Each c In ws.Range(\"A1:B2\")\\n s = s & c.Address(False, False) & \" \"\\nNext :: s"
            ),
            "String|A1 B1 A2 B2 "
        );
        assert_eq!(
            probe("For Each c In wb.Worksheets\\n s = s & c.Name & \" \"\\nNext :: s"),
            "String|Sheet1 Sheet2 "
        );
    }

    #[test]
    fn a_numeric_cell_always_reads_back_as_a_double() {
        assert_eq!(probe("TypeName(ws.Range(\"A1\").Value)"), "String|Double");
        assert_eq!(probe("CStr(ws.Range(\"A1\").Value)"), "String|1");
        assert_eq!(probe("TypeName(ws.Range(\"D1\").Value)"), "String|Double");
        assert_eq!(probe("CStr(ws.Range(\"D1\").Value)"), "String|2");
        assert_eq!(probe("TypeName(ws.Range(\"D2\").Value)"), "String|String");
        assert_eq!(probe("TypeName(ws.Range(\"E1\").Value)"), "String|Boolean");
        assert_eq!(probe("TypeName(ws.Range(\"E2\").Value)"), "String|Empty");
        assert_eq!(probe("CStr(ws.Range(\"E2\").Value)"), "String|");
    }

    #[test]
    fn a_date_formatted_cell_reads_as_date_through_value_and_double_through_value2() {
        assert_eq!(probe("TypeName(ws.Range(\"C1\").Value)"), "String|Date");
        assert_eq!(probe("CStr(ws.Range(\"C1\").Value)"), "String|6/22/26");
        assert_eq!(probe("TypeName(ws.Range(\"C1\").Value2)"), "String|Double");
        assert_eq!(probe("CStr(ws.Range(\"C1\").Value2)"), "String|46195");
        assert_eq!(probe("TypeName(ws.Range(\"C2\").Value)"), "String|Date");
        assert_eq!(
            probe("CStr(ws.Range(\"C2\").Value)"),
            "String|6/22/26 12:00:00 PM"
        );
        assert_eq!(probe("CStr(ws.Range(\"C2\").Value2)"), "String|46195.5");
    }

    #[test]
    fn formula_and_text_read_the_source_and_the_rendering() {
        assert_eq!(probe("ws.Range(\"D1\").Formula"), "String|=A1*2");
        assert_eq!(probe("ws.Range(\"D2\").Formula"), "String|hi");
        assert_eq!(probe("ws.Range(\"E2\").Formula"), "String|");
        assert_eq!(probe("ws.Range(\"C1\").Text"), "String|6/22/26");
        assert_eq!(probe("ws.Range(\"A1\").Text"), "String|1");
        assert_eq!(probe("ws.Range(\"F1\").Text"), "String|#DIV/0!");
    }

    #[test]
    fn an_error_in_a_cell_reads_back_as_an_error_variant() {
        assert_eq!(probe("TypeName(ws.Range(\"F1\").Value)"), "String|Error");
        assert_eq!(probe("CStr(CLng(ws.Range(\"F1\").Value))"), "String|2007");
        assert_eq!(
            probe("CStr(IsError(ws.Range(\"F1\").Value))"),
            "String|True"
        );
        assert_eq!(probe("v = ws.Range(\"F1\").Value :: CStr(v + 1)"), "ERR|13");
    }

    #[test]
    fn a_multi_cell_value_read_is_a_two_dimensional_array() {
        assert_eq!(
            probe("v = ws.Range(\"A1:A3\").Value :: TypeName(v)"),
            "String|Variant()"
        );
        assert_eq!(
            probe("v = ws.Range(\"A1:A3\").Value :: CStr(v(2, 1))"),
            "String|2"
        );
        assert_eq!(
            probe(
                "v = ws.Range(\"A1:A3\").Value :: CStr(UBound(v, 1)) & \",\" & CStr(UBound(v, 2))"
            ),
            "String|3,1"
        );
        assert_eq!(
            probe("v = ws.Range(\"A1:A3\") :: TypeName(v)"),
            "String|Variant()"
        );
        assert_eq!(probe("v = ws.Range(\"A1:B2\").Value :: CStr(v)"), "ERR|13");
        assert_eq!(
            probe("v = ws.Range(\"A1\").Value :: TypeName(v)"),
            "String|Double"
        );
    }

    #[test]
    fn is_compares_object_identity_not_coordinates() {
        assert_eq!(
            probe("CStr(ws.Range(\"A1\") Is ws.Range(\"A1\"))"),
            "String|False"
        );
        assert_eq!(probe("CStr(ws Is wb.Worksheets(1))"), "String|True");
        assert_eq!(probe("CStr(ws Is wb.Worksheets(2))"), "String|False");
        assert_eq!(probe("CStr(ws Is Nothing)"), "String|False");
        assert_eq!(
            probe("Dim r As Range :: Set r = ws.Range(\"A1\") :: CStr(r Is r)"),
            "String|True"
        );
        assert_eq!(
            probe(
                "Dim r As Range, q As Range :: Set r = ws.Range(\"A1\") :: Set q = r :: CStr(q Is r)"
            ),
            "String|True"
        );
        assert_eq!(
            probe("Dim r As Range :: Set r = ws.Range(\"A1\") :: CStr(r Is ws.Range(\"A1\"))"),
            "String|False"
        );
    }

    #[test]
    fn an_unset_object_variable_is_nothing() {
        assert_eq!(probe("Dim r As Range :: TypeName(r)"), "String|Nothing");
        assert_eq!(probe("Dim r As Range :: CStr(r Is Nothing)"), "String|True");
    }

    #[test]
    fn with_binds_the_object_not_its_value() {
        assert_eq!(
            probe("With ws.Range(\"A2\")\\n s = CStr(.Value) & \"/\" & .Address\\nEnd With :: s"),
            "String|2/$A$2"
        );
    }

    #[test]
    fn worksheet_function_bridges_onto_the_formula_library() {
        assert_eq!(
            probe("CStr(Application.WorksheetFunction.Sum(ws.Range(\"A1:A3\")))"),
            "String|6"
        );
        assert_eq!(
            probe("TypeName(Application.WorksheetFunction.Sum(ws.Range(\"A1:A3\")))"),
            "String|Double"
        );
        assert_eq!(
            probe("CStr(Application.WorksheetFunction.Sum(\"1\", 2))"),
            "String|3"
        );
        assert_eq!(
            probe("CStr(Application.WorksheetFunction.Sum(ws.Range(\"D2\")))"),
            "String|0"
        );
        assert_eq!(
            probe("CStr(Application.WorksheetFunction.Sum(ws.Range(\"E1\")))"),
            "String|0"
        );
        assert_eq!(
            probe("CStr(Application.WorksheetFunction.Sum(ws.Range(\"C1\")))"),
            "String|46195"
        );
        assert_eq!(
            probe("Application.WorksheetFunction.Text(ws.Range(\"C1\").Value, \"yyyy-mm-dd\")"),
            "String|2026-06-22"
        );
        assert_eq!(
            probe("CStr(Application.WorksheetFunction.Sum(ws.Range(\"A1\"), 5))"),
            "String|6"
        );
        assert_eq!(
            probe("v = ws.Range(\"A1:A3\").Value :: CStr(Application.WorksheetFunction.Sum(v))"),
            "String|6"
        );
        assert_eq!(
            probe("CStr(Application.Sum(ws.Range(\"A1:A3\")))"),
            "String|6"
        );
    }

    #[test]
    fn worksheet_function_raises_where_application_returns_an_error() {
        assert_eq!(
            probe(
                "CStr(Application.WorksheetFunction.VLookup(\"zzz\", ws.Range(\"A1:B3\"), 2, False))"
            ),
            "ERR|1004"
        );
        assert_eq!(
            probe("TypeName(Application.VLookup(\"zzz\", ws.Range(\"A1:B3\"), 2, False))"),
            "String|Error"
        );
        assert_eq!(
            probe("CStr(IsError(Application.VLookup(\"zzz\", ws.Range(\"A1:B3\"), 2, False)))"),
            "String|True"
        );
        assert_eq!(
            probe(
                "v = Application.VLookup(\"zzz\", ws.Range(\"A1:B3\"), 2, False) :: CStr(CLng(v))"
            ),
            "String|2042"
        );
        assert_eq!(
            probe("CStr(Application.WorksheetFunction.Sum(ws.Range(\"F1\")))"),
            "ERR|1004"
        );
    }

    #[test]
    fn unqualified_range_and_cells_resolve_against_the_active_sheet() {
        assert_eq!(
            probe("Range(\"A1\").Address & \"/\" & Cells(2, 2).Address"),
            "String|$A$1/$B$2"
        );
        assert_eq!(probe("CStr(Range(\"A2\").Value)"), "String|2");
    }

    #[test]
    fn worksheets_are_reachable_by_name_index_and_count() {
        assert_eq!(probe("CStr(wb.Worksheets.Count)"), "String|2");
        assert_eq!(probe("wb.Worksheets(1).Name"), "String|Sheet1");
        assert_eq!(
            probe("CStr(wb.Worksheets(\"SHEET1\").Name)"),
            "String|Sheet1"
        );
        assert_eq!(
            probe("wb.Worksheets(\"Sheet1\").Range(\"B3\").Address"),
            "String|$B$3"
        );
    }

    #[test]
    fn a_write_is_visible_to_the_next_read() {
        assert_eq!(
            probe("ws.Range(\"G1\").Value = 5 :: CStr(ws.Range(\"G1\").Value)"),
            "String|5"
        );
        assert_eq!(
            probe("ws.Range(\"G2\") = 7 :: CStr(ws.Range(\"G2\").Value)"),
            "String|7"
        );
        assert_eq!(
            probe("ws.Range(\"G3:H4\").Value = 3 :: CStr(ws.Range(\"H4\").Value)"),
            "String|3"
        );
        assert_eq!(
            probe(
                "ws.Range(\"G5\").Value = ws.Range(\"A1:A3\").Value :: TypeName(ws.Range(\"G5\").Value) & \"|\" & CStr(ws.Range(\"G5\").Value)"
            ),
            "String|Double|1"
        );
    }

    #[test]
    fn a_write_recalculates_before_the_next_read_that_could_see_it() {
        assert_eq!(
            probe("ws.Range(\"A1\").Value = 5 :: CStr(ws.Range(\"D1\").Value)"),
            "String|10"
        );
        assert_eq!(
            probe(
                "ws.Range(\"G1\").Value = 5\\nws.Range(\"G2\").Formula = \"=G1*2\" :: CStr(ws.Range(\"G2\").Value)"
            ),
            "String|10"
        );
    }

    #[test]
    fn writing_a_string_parses_it_the_way_typing_it_would() {
        assert_eq!(
            probe(
                "ws.Range(\"G4\").Value = \"=1+2\" :: ws.Range(\"G4\").Formula & \"|\" & CStr(ws.Range(\"G4\").Value)"
            ),
            "String|=1+2|3"
        );
        assert_eq!(
            probe(
                "ws.Range(\"G6\").Value = \"6/22/2026\" :: TypeName(ws.Range(\"G6\").Value) & \"|\" & CStr(ws.Range(\"G6\").Value2)"
            ),
            "String|Date|46195"
        );
        assert_eq!(
            probe(
                "ws.Range(\"G7\").Value = \"hello\" :: TypeName(ws.Range(\"G7\").Value) & \"|\" & ws.Range(\"G7\").Formula"
            ),
            "String|String|hello"
        );
    }

    #[test]
    fn writing_a_date_writes_the_notation_too() {
        assert_eq!(
            probe(
                "ws.Range(\"G8\").Value = #6/22/2026# :: TypeName(ws.Range(\"G8\").Value) & \"|\" & ws.Range(\"G8\").Text"
            ),
            "String|Date|6/22/26"
        );
    }

    #[test]
    fn writing_whitespace_padded_numeric_text_stores_a_number() {
        assert_eq!(
            probe(
                "ws.Range(\"H5\").Value = \"  3  \" :: TypeName(ws.Range(\"H5\").Value) & \"|\" & CStr(ws.Range(\"H5\").Value) & \"|\" & ws.Range(\"H5\").Formula"
            ),
            "String|Double|3|3"
        );
        assert_eq!(
            probe(
                "ws.Range(\"H7\").Value = \"01\" :: TypeName(ws.Range(\"H7\").Value) & \"|\" & CStr(ws.Range(\"H7\").Value) & \"|\" & ws.Range(\"H7\").Formula"
            ),
            "String|Double|1|1"
        );
        assert_eq!(
            probe("ws.Range(\"H6\").Value = \"  x  \" :: TypeName(ws.Range(\"H6\").Value)"),
            "String|String"
        );
    }

    #[test]
    fn writing_numeric_values_formats_cell_source_like_excel() {
        assert_eq!(
            probe(
                "ws.Range(\"H8\").Value = (1 / 715) :: CStr(ws.Range(\"H8\").Value) & \"|\" & ws.Range(\"H8\").Formula"
            ),
            "String|0.0013986013986014|0.0013986013986014"
        );
        assert_eq!(
            probe(
                "ws.Range(\"H9\").Value = (13108 / 3) :: CStr(ws.Range(\"H9\").Value) & \"|\" & ws.Range(\"H9\").Formula"
            ),
            "String|4369.33333333333|4369.33333333333"
        );
    }

    #[test]
    fn overflowing_pow_raises_before_a_cell_write() {
        assert_eq!(
            probe(
                "v = 1000\nws.Range(\"G9\").Value = (-2.5 ^ v) :: TypeName(ws.Range(\"G9\").Value)"
            ),
            "ERR|6"
        );
        assert_eq!(
            probe(
                "ws.Range(\"H1\").Value = \"#N/A\" :: TypeName(ws.Range(\"H1\").Value) & \"|\" & ws.Range(\"H1\").Formula"
            ),
            "String|Error|#N/A"
        );
        assert_eq!(
            probe(
                "ws.Range(\"H2\").Value = CVErr(2036) :: TypeName(ws.Range(\"H2\").Value) & \"|\" & ws.Range(\"H2\").Formula"
            ),
            "String|Error|#NUM!"
        );
    }

    #[test]
    fn a_sheet_can_be_renamed_and_the_rename_is_visible() {
        assert_eq!(
            probe("wb.Worksheets(2).Name = \"Renamed\" :: wb.Worksheets(2).Name"),
            "String|Renamed"
        );
    }

    #[test]
    fn a_run_that_only_reads_does_not_report_a_mutation() {
        let mut wb = fixture();
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "M".to_string(),
            crate::core::VbaModuleKind::Standard,
            "Attribute VB_Name = \"M\"\n\
             Function Reads()\n    Reads = ThisWorkbook.Worksheets(1).Range(\"A1\").Value\nEnd Function\n\
             Sub Writes()\n    ThisWorkbook.Worksheets(1).Range(\"Z1\").Value = 1\nEnd Sub\n"
                .to_string(),
            None,
        )
        .unwrap();
        assert!(!wb.run_macro(None, "Reads", &[]).unwrap().mutated);
        assert!(wb.run_macro(None, "Writes", &[]).unwrap().mutated);
    }

    #[test]
    fn a_macro_that_raises_after_writing_still_leaves_the_write() {
        let mut wb = fixture();
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "M".to_string(),
            crate::core::VbaModuleKind::Standard,
            "Attribute VB_Name = \"M\"\n\
             Sub Half()\n    \
             ThisWorkbook.Worksheets(1).Range(\"Z1\").Value = 42\n    \
             Err.Raise 5\nEnd Sub\n"
                .to_string(),
            None,
        )
        .unwrap();
        assert!(wb.run_macro(None, "Half", &[]).is_err());
        assert_eq!(
            wb.sheets[0].get_display_string(&crate::core::CellRef::new(0, 25)),
            "42"
        );
    }

    #[test]
    fn a_missing_module_or_procedure_is_reported_rather_than_guessed() {
        let mut wb = fixture();
        assert!(wb.run_macro(None, "Nope", &[]).is_err());
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "M".to_string(),
            crate::core::VbaModuleKind::Standard,
            "Attribute VB_Name = \"M\"\nSub Only()\nEnd Sub\n".to_string(),
            None,
        )
        .unwrap();
        assert!(wb.run_macro(Some("Missing"), "Only", &[]).is_err());
        assert!(wb.run_macro(None, "NotDeclared", &[]).is_err());
        assert!(wb.run_macro(Some("M"), "Only", &[]).is_ok());
    }

    #[test]
    fn a_write_far_outside_the_sheet_is_refused_rather_than_allocated() {
        assert_eq!(probe("ws.Range(\"XFD1048576\").Value = 1 :: \"\""), "ERR|7");
        assert_eq!(probe("CStr(ws.Range(\"A1000000\").Value)"), "String|");
    }

    #[test]
    fn out_of_scope_members_still_name_themselves() {
        for case in [
            "wb.PivotTables(1).Name",
            "ws.Range(\"A1:B2\").Sort",
            "ws.Range(\"A1:B2\").Find(\"x\")",
            "ws.Range(\"A1\").Interior.Pattern",
            "ws.Range(\"A1\").Font.Strikethrough",
            "ws.Range(\"A1\").Borders",
        ] {
            assert_eq!(probe(case), "ERR|438", "{case}");
        }
    }

    fn tracking_fixture() -> WorkbookManager {
        let mut wb = WorkbookManager {
            sheets: vec![
                Sheet::new(SheetInit {
                    name: Some("Sheet1".to_string()),
                    rows: 10,
                    cols: 3,
                    ..Default::default()
                }),
                Sheet::new(SheetInit {
                    name: Some("Sheet2".to_string()),
                    rows: 4,
                    cols: 4,
                    ..Default::default()
                }),
            ],
            charts: Vec::new(),
            pivot_tables: Vec::new(),
            vba_project: None,
            defined_names: Vec::new(),
            locale: crate::core::locale::Locale::default(),
            date1904: false,
            source_package: None,
            calc_state: Default::default(),
        };
        let s = &mut wb.sheets[0];
        for row in 0..10 {
            s.set_cell_src(row, 0, (row + 1).to_string());
            s.set_cell_src(row, 1, (101 + row).to_string());
            s.set_cell_src(row, 2, (201 + row).to_string());
        }
        wb.evaluate().unwrap();
        wb
    }

    fn tracking_probe(setup_and_expr: &str) -> String {
        let (setup, expr) = match setup_and_expr.rsplit_once("::") {
            Some((s, e)) => (s.replace("\\n", "\n    "), e.to_string()),
            None => (String::new(), setup_and_expr.to_string()),
        };
        let source = format!(
            "Attribute VB_Name = \"H\"\n\
             Function Gen()\n    \
             Dim ws As Worksheet, wb As Workbook\n    \
             Set wb = ThisWorkbook\n    \
             Set ws = wb.Worksheets(\"Sheet1\")\n    \
             Dim r As Range, q As Range, s\n    \
             {setup}\n    \
             Gen = {expr}\nEnd Function\n"
        );
        let mut wb = tracking_fixture();
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "H".to_string(),
            crate::core::VbaModuleKind::Standard,
            source,
            None,
        )
        .unwrap();
        match wb.run_macro(Some("H"), "Gen", &[]) {
            Ok(out) => format!("{}|{}", out.type_name, out.value.unwrap_or_default()),
            Err(crate::Error::VbaRuntime { number, .. }) => format!("ERR|{number}"),
            Err(e) => format!("FAIL|{e}"),
        }
    }

    #[test]
    fn a_held_range_follows_a_row_inserted_above_it() {
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(1).Insert :: r.Address"#),
            "String|$A$6"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(1).Insert :: CStr(r.Value)"#),
            "String|5"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(9).Insert :: r.Address"#),
            "String|$A$5"
        );
    }

    #[test]
    fn inserting_at_a_held_spans_first_row_moves_it_and_inserting_inside_grows_it() {
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5:A7") :: ws.Rows(5).Insert :: r.Address"#),
            "String|$A$6:$A$8"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5:A7") :: ws.Rows(6).Insert :: r.Address"#),
            "String|$A$5:$A$8"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5:A7") :: ws.Rows(8).Insert :: r.Address"#),
            "String|$A$5:$A$7"
        );
    }

    #[test]
    fn deleting_rows_moves_and_shrinks_a_held_range() {
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(1).Delete :: r.Address"#),
            "String|$A$4"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5:A7") :: ws.Rows(6).Delete :: r.Address"#),
            "String|$A$5:$A$6"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5:A7") :: ws.Rows(5).Delete :: r.Address"#),
            "String|$A$5:$A$6"
        );
    }

    #[test]
    fn a_range_whose_cells_are_all_deleted_is_dead_but_not_nothing() {
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(5).Delete :: CStr(r Is Nothing)"#),
            "String|False"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(5).Delete :: TypeName(r)"#),
            "String|Range"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(5).Delete :: r.Address"#),
            "ERR|1004"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5") :: ws.Rows(5).Delete :: CStr(r.Value)"#),
            "ERR|1004"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5:A7") :: ws.Rows("5:7").Delete :: r.Address"#),
            "ERR|1004"
        );
    }

    #[test]
    fn a_held_range_tracks_column_edits_on_the_column_axis() {
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("C5") :: ws.Columns(1).Insert :: r.Address"#),
            "String|$D$5"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("A5:C5") :: ws.Columns(2).Insert :: r.Address"#),
            "String|$A$5:$D$5"
        );
        assert_eq!(
            tracking_probe(r#"Set r = ws.Range("C5") :: ws.Columns(3).Delete :: r.Address"#),
            "ERR|1004"
        );
    }

    #[test]
    fn an_edit_on_another_sheet_leaves_a_held_range_alone() {
        assert_eq!(
            tracking_probe(
                r#"Set r = ws.Range("A5") :: wb.Worksheets("Sheet2").Rows(1).Insert :: r.Address"#
            ),
            "String|$A$5"
        );
    }

    #[test]
    fn every_copy_of_a_range_tracks_the_edit_and_stays_the_same_object() {
        assert_eq!(
            tracking_probe(
                r#"Set r = ws.Range("A5") :: Set q = r :: ws.Rows(1).Insert :: CStr(q Is r) & "/" & q.Address"#
            ),
            "String|True/$A$6"
        );
        assert_eq!(
            tracking_probe(
                r#"Set r = ws.Range("A5") :: Set q = r :: ws.Rows(1).Insert :: r.Address & "/" & q.Address"#
            ),
            "String|$A$6/$A$6"
        );
    }

    #[test]
    fn rows_columns_and_entire_row_are_whole_band_ranges() {
        assert_eq!(tracking_probe("ws.Rows(3).Address"), "String|$3:$3");
        assert_eq!(tracking_probe("ws.Columns(3).Address"), "String|$C:$C");
        assert_eq!(tracking_probe("TypeName(ws.Rows(3))"), "String|Range");
        assert_eq!(
            tracking_probe(r#"ws.Range("B5").EntireRow.Address"#),
            "String|$5:$5"
        );
        assert_eq!(
            tracking_probe(r#"ws.Range("B5").EntireColumn.Address"#),
            "String|$B:$B"
        );
    }

    #[test]
    fn an_edit_spelled_through_entire_row_does_the_same_thing() {
        assert_eq!(
            tracking_probe(
                r#"Set r = ws.Range("A5") :: ws.Range("A1").EntireRow.Insert :: r.Address"#
            ),
            "String|$A$6"
        );
        assert_eq!(
            tracking_probe(
                r#"Set r = ws.Range("C5") :: ws.Range("A1").EntireColumn.Insert :: r.Address"#
            ),
            "String|$D$5"
        );
        assert_eq!(
            tracking_probe(
                r#"Set r = ws.Range("A5") :: ws.Range("A5").EntireRow.Delete :: r.Address"#
            ),
            "ERR|1004"
        );
    }

    #[test]
    fn a_partial_range_insert_is_refused_rather_than_guessed_at() {
        assert_eq!(
            tracking_probe(r#"ws.Range("A2:A3").Insert :: "unreachable""#),
            "ERR|438"
        );
    }

    #[test]
    fn a_structural_edit_from_a_macro_shifts_the_formulas_too() {
        assert_eq!(
            tracking_probe(
                r#"ws.Range("E1").Formula = "=A5" :: ws.Rows(1).Insert :: ws.Range("E2").Formula"#
            ),
            "String|=A6"
        );
    }

    #[test]
    fn rgb_is_a_builtin_returning_the_long_excel_returns() {
        assert_eq!(probe("CStr(RGB(255, 0, 0))"), "String|255");
        assert_eq!(probe("CStr(RGB(0, 255, 0))"), "String|65280");
        assert_eq!(probe("CStr(RGB(0, 0, 255))"), "String|16711680");
        assert_eq!(probe("CStr(RGB(1, 2, 3))"), "String|197121");
        assert_eq!(probe("TypeName(RGB(1, 2, 3))"), "String|Long");
        assert_eq!(probe("CStr(RGB(300, 0, 0))"), "String|255");
        assert_eq!(probe("CStr(RGB(-1, 0, 0))"), "ERR|5");
    }

    #[test]
    fn interior_color_is_bgr_so_ff0000_is_blue() {
        assert_eq!(
            probe(
                r#"ws.Range("G2").Interior.Color = &HFF0000 :: CStr(ws.Range("G2").Interior.Color)"#
            ),
            "String|16711680"
        );
        assert_eq!(
            probe(
                r#"ws.Range("G1").Interior.Color = RGB(255, 0, 0) :: CStr(ws.Range("G1").Interior.Color)"#
            ),
            "String|255"
        );
        let mut wb = fixture();
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "H".to_string(),
            crate::core::VbaModuleKind::Standard,
            "Attribute VB_Name = \"H\"\nSub Go()\n    \
             ThisWorkbook.Worksheets(\"Sheet1\").Range(\"G1\").Interior.Color = &HFF0000\n    \
             ThisWorkbook.Worksheets(\"Sheet1\").Range(\"G2\").Interior.Color = RGB(255, 0, 0)\n\
             End Sub\n"
                .to_string(),
            None,
        )
        .unwrap();
        wb.run_macro(Some("H"), "Go", &[]).unwrap();
        assert_eq!(
            wb.sheets[0]
                .get_cell_style(0, 6)
                .unwrap()
                .bg_color
                .as_deref(),
            Some("#0000FF"),
            "&HFF0000 must store as blue"
        );
        assert_eq!(
            wb.sheets[0]
                .get_cell_style(1, 6)
                .unwrap()
                .bg_color
                .as_deref(),
            Some("#FF0000"),
            "RGB(255,0,0) must store as red"
        );
    }

    #[test]
    fn an_unstyled_cell_reports_excels_style_defaults() {
        assert_eq!(
            probe(r#"TypeName(ws.Range("A1").Interior)"#),
            "String|Interior"
        );
        assert_eq!(probe(r#"TypeName(ws.Range("A1").Font)"#), "String|Font");
        assert_eq!(
            probe(r#"CStr(ws.Range("A1").Interior.Color)"#),
            "String|16777215"
        );
        assert_eq!(
            probe(r#"CStr(ws.Range("A1").Interior.ColorIndex)"#),
            "String|-4142"
        );
        assert_eq!(probe(r#"CStr(ws.Range("A1").Font.Bold)"#), "String|False");
        assert_eq!(probe(r#"CStr(ws.Range("A1").Font.Italic)"#), "String|False");
        assert_eq!(probe(r#"CStr(ws.Range("A1").Font.Size)"#), "String|11");
        assert_eq!(
            probe(r#"TypeName(ws.Range("A1").Font.Size)"#),
            "String|Double"
        );
        assert_eq!(probe(r#"ws.Range("A1").Font.Name"#), "String|Calibri");
        assert_eq!(probe(r#"CStr(ws.Range("A1").Font.Color)"#), "String|0");
        assert_eq!(probe(r#"CStr(ws.Range("A1").Font.ColorIndex)"#), "String|1");
        assert_eq!(probe(r#"ws.Range("A1").NumberFormat"#), "String|General");
    }

    #[test]
    fn font_attributes_round_trip() {
        assert_eq!(
            probe(r#"ws.Range("H1").Font.Bold = True :: CStr(ws.Range("H1").Font.Bold)"#),
            "String|True"
        );
        assert_eq!(
            probe(r#"ws.Range("H2").Font.Italic = True :: CStr(ws.Range("H2").Font.Italic)"#),
            "String|True"
        );
        assert_eq!(
            probe(r#"ws.Range("H3").Font.Size = 14 :: CStr(ws.Range("H3").Font.Size)"#),
            "String|14"
        );
        assert_eq!(
            probe(r#"ws.Range("M1").Font.Size = 10.5 :: CStr(ws.Range("M1").Font.Size)"#),
            "String|10.5"
        );
        assert_eq!(
            probe(r#"ws.Range("H4").Font.Name = "Courier New" :: ws.Range("H4").Font.Name"#),
            "String|Courier New"
        );
        assert_eq!(
            probe(
                r#"ws.Range("H5").Font.Color = RGB(0, 0, 255) :: CStr(ws.Range("H5").Font.Color)"#
            ),
            "String|16711680"
        );
    }

    #[test]
    fn color_index_is_the_palette_excel_reported() {
        assert_eq!(
            probe(
                r#"ws.Range("G4").Interior.Color = RGB(255, 0, 0) :: CStr(ws.Range("G4").Interior.ColorIndex)"#
            ),
            "String|3"
        );
        assert_eq!(
            probe(
                r#"ws.Range("G5").Interior.ColorIndex = 3 :: CStr(ws.Range("G5").Interior.Color)"#
            ),
            "String|255"
        );
        assert_eq!(
            probe(
                r#"ws.Range("G7").Interior.Color = RGB(250, 10, 10) :: CStr(ws.Range("G7").Interior.ColorIndex)"#
            ),
            "String|3"
        );
        assert_eq!(
            probe(
                r#"ws.Range("G8").Interior.Color = RGB(10, 200, 10) :: CStr(ws.Range("G8").Interior.ColorIndex)"#
            ),
            "String|4"
        );
        assert_eq!(
            probe(
                r#"ws.Range("G9").Interior.Color = RGB(1, 2, 3) :: CStr(ws.Range("G9").Interior.ColorIndex)"#
            ),
            "String|1"
        );
        assert_eq!(
            probe(
                "ws.Range(\"G6\").Interior.Color = RGB(255, 0, 0)\\n\
                 ws.Range(\"G6\").Interior.ColorIndex = -4142 :: CStr(ws.Range(\"G6\").Interior.Color)"
            ),
            "String|16777215"
        );
    }

    #[test]
    fn a_mixed_range_reads_null_except_interior_color_which_reads_zero() {
        assert_eq!(
            probe(
                r#"ws.Range("K1").Font.Bold = True :: CStr(IsNull(ws.Range("K1:K2").Font.Bold))"#
            ),
            "String|True"
        );
        assert_eq!(
            probe(r#"ws.Range("Q1").Font.Size = 14 :: TypeName(ws.Range("Q1:Q2").Font.Size)"#),
            "String|Null"
        );
        assert_eq!(
            probe(
                r#"ws.Range("R1").Font.Name = "Courier New" :: TypeName(ws.Range("R1:R2").Font.Name)"#
            ),
            "String|Null"
        );
        assert_eq!(
            probe(
                r#"ws.Range("S1").NumberFormat = "m/d/yy" :: TypeName(ws.Range("S1:S2").NumberFormat)"#
            ),
            "String|Null"
        );
        assert_eq!(
            probe(
                r#"ws.Range("L1").Interior.Color = RGB(255, 0, 0) :: CStr(ws.Range("L1:L2").Interior.Color)"#
            ),
            "String|0"
        );
        assert_eq!(
            probe(
                "ws.Range(\"N1\").Interior.Color = RGB(255, 0, 0)\\n\
                 ws.Range(\"N2\").Interior.Color = RGB(255, 0, 0) :: CStr(ws.Range(\"N1:N2\").Interior.Color)"
            ),
            "String|255"
        );
    }

    #[test]
    fn a_style_written_over_a_range_reaches_every_cell() {
        assert_eq!(
            probe(
                r#"ws.Range("J1:J3").Interior.Color = RGB(0, 255, 0) :: CStr(ws.Range("J3").Interior.Color)"#
            ),
            "String|65280"
        );
        assert_eq!(
            probe(r#"ws.Range("J1:J3").Font.Bold = True :: CStr(ws.Range("J2").Font.Bold)"#),
            "String|True"
        );
    }

    #[test]
    fn number_format_changes_the_rendering_and_leaves_the_serial_alone() {
        assert_eq!(
            probe(
                "ws.Range(\"I1\").Value = 46195\\n\
                 ws.Range(\"I1\").NumberFormat = \"m/d/yy\" :: ws.Range(\"I1\").Text"
            ),
            "String|6/22/26"
        );
        assert_eq!(
            probe(
                "ws.Range(\"C1\").NumberFormat = \"General\" :: \
                 CStr(ws.Range(\"C1\").Value2) & \"|\" & TypeName(ws.Range(\"C1\").Value)"
            ),
            "String|46195|Double"
        );
        assert_eq!(
            probe(
                "ws.Range(\"I2\").Value = 46195\\n\
                 ws.Range(\"I2\").NumberFormat = \"m/d/yy\"\\n\
                 ws.Range(\"I2\").NumberFormat = \"General\" :: \
                 ws.Range(\"I2\").Text & \"|\" & CStr(ws.Range(\"I2\").Value2)"
            ),
            "String|46195|46195"
        );
    }

    #[test]
    fn a_styled_range_tracks_a_structural_edit_like_any_other() {
        assert_eq!(
            tracking_probe(
                r#"Set r = ws.Range("A5") :: r.Interior.Color = RGB(255, 0, 0)\nws.Rows(1).Insert :: r.Address & "/" & CStr(r.Interior.Color)"#
            ),
            "String|$A$6/255"
        );
    }

    fn table_fixture() -> WorkbookManager {
        let mut wb = WorkbookManager {
            sheets: vec![Sheet::new(SheetInit {
                name: Some("Sheet1".to_string()),
                rows: 10,
                cols: 6,
                ..Default::default()
            })],
            charts: Vec::new(),
            pivot_tables: Vec::new(),
            vba_project: None,
            defined_names: Vec::new(),
            locale: crate::core::locale::Locale::default(),
            date1904: false,
            source_package: None,
            calc_state: Default::default(),
        };
        let rows: [[&str; 3]; 4] = [
            ["Region", "Product", "Amount"],
            ["East", "Widget", "10"],
            ["West", "Gadget", "20"],
            ["North", "Widget", "30"],
        ];
        for (r, row) in rows.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                wb.sheets[0].set_cell_src(r, c, v.to_string());
            }
        }
        wb.sheets[0].set_cell_src(7, 0, "Key".to_string());
        wb.sheets[0].set_cell_src(7, 1, "Val".to_string());
        wb.sheets[0].set_cell_src(8, 0, "k".to_string());
        wb.sheets[0].set_cell_src(8, 1, "1".to_string());
        wb.sheets[0].set_cell_src(0, 4, "=SUM(Sales[Amount])".to_string());
        wb.evaluate().unwrap();
        wb.add_table(None, "Sales", 0, 0, 3, 2, true, false)
            .unwrap();
        wb.add_table(None, "Other", 7, 0, 8, 1, true, false)
            .unwrap();
        wb.evaluate().unwrap();
        wb
    }

    fn table_probe(setup_and_expr: &str) -> String {
        let (setup, expr) = match setup_and_expr.rsplit_once("::") {
            Some((s, e)) => (s.replace("\\n", "\n    "), e.to_string()),
            None => (String::new(), setup_and_expr.to_string()),
        };
        let source = format!(
            "Attribute VB_Name = \"H\"\n\
             Function Gen()\n    \
             Dim ws As Worksheet, wb As Workbook\n    \
             Set wb = ThisWorkbook\n    \
             Set ws = wb.Worksheets(\"Sheet1\")\n    \
             Dim lo, v, s\n    \
             {setup}\n    \
             Gen = {expr}\nEnd Function\n"
        );
        let mut wb = table_fixture();
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "H".to_string(),
            crate::core::VbaModuleKind::Standard,
            source,
            None,
        )
        .unwrap();
        match wb.run_macro(Some("H"), "Gen", &[]) {
            Ok(out) => format!("{}|{}", out.type_name, out.value.unwrap_or_default()),
            Err(crate::Error::VbaRuntime { number, .. }) => format!("ERR|{number}"),
            Err(e) => format!("FAIL|{e}"),
        }
    }

    #[test]
    fn table_objects_report_the_type_names_excel_reports() {
        assert_eq!(
            table_probe("TypeName(ws.ListObjects)"),
            "String|ListObjects"
        );
        assert_eq!(
            table_probe("TypeName(ws.ListObjects(1))"),
            "String|ListObject"
        );
        assert_eq!(
            table_probe(r#"TypeName(ws.ListObjects("Sales"))"#),
            "String|ListObject"
        );
        assert_eq!(
            table_probe("TypeName(ws.ListObjects(1).ListColumns)"),
            "String|ListColumns"
        );
        assert_eq!(
            table_probe("TypeName(ws.ListObjects(1).ListRows)"),
            "String|ListRows"
        );
        assert_eq!(table_probe("CStr(ws.ListObjects.Count)"), "String|2");
        assert_eq!(table_probe("ws.ListObjects(1).Name"), "String|Sales");
    }

    #[test]
    fn a_tables_ranges_are_the_ones_excel_reports() {
        assert_eq!(
            table_probe("ws.ListObjects(1).Range.Address"),
            "String|$A$1:$C$4"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).HeaderRowRange.Address"),
            "String|$A$1:$C$1"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).DataBodyRange.Address"),
            "String|$A$2:$C$4"
        );
        assert_eq!(
            table_probe("TypeName(ws.ListObjects(1).TotalsRowRange)"),
            "String|Nothing"
        );
        assert_eq!(
            table_probe("CStr(ws.ListObjects(1).ShowTotals)"),
            "String|False"
        );
        assert_eq!(
            table_probe("CStr(ws.ListObjects(1).ShowHeaders)"),
            "String|True"
        );
    }

    #[test]
    fn table_columns_and_rows_address_what_excel_addresses() {
        assert_eq!(
            table_probe("CStr(ws.ListObjects(1).ListColumns.Count)"),
            "String|3"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).ListColumns(1).Name"),
            "String|Region"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).ListColumns(3).Name"),
            "String|Amount"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).ListColumns(3).Range.Address"),
            "String|$C$1:$C$4"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).ListColumns(3).DataBodyRange.Address"),
            "String|$C$2:$C$4"
        );
        assert_eq!(
            table_probe(r#"ws.ListObjects(1).ListColumns("Amount").Range.Address"#),
            "String|$C$1:$C$4"
        );
        assert_eq!(
            table_probe("CStr(ws.ListObjects(1).ListColumns(3).Index)"),
            "String|3"
        );
        assert_eq!(
            table_probe("CStr(ws.ListObjects(1).ListRows.Count)"),
            "String|3"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).ListRows(1).Range.Address"),
            "String|$A$2:$C$2"
        );
    }

    #[test]
    fn a_range_knows_which_table_it_is_in() {
        assert_eq!(
            table_probe(r#"TypeName(ws.Range("A2").ListObject)"#),
            "String|ListObject"
        );
        assert_eq!(
            table_probe(r#"ws.Range("A2").ListObject.Name"#),
            "String|Sales"
        );
        assert_eq!(
            table_probe(r#"TypeName(ws.Range("G1").ListObject)"#),
            "String|Nothing"
        );
    }

    #[test]
    fn a_missing_table_is_error_9_not_1004() {
        assert_eq!(table_probe(r#"ws.ListObjects("nope").Name"#), "ERR|9");
        assert_eq!(table_probe("ws.ListObjects(5).Name"), "ERR|9");
        assert_eq!(
            table_probe("ws.ListObjects(1).ListColumns(9).Name"),
            "ERR|9"
        );
        assert_eq!(
            table_probe("ws.ListObjects(1).ListRows(9).Range.Address"),
            "ERR|9"
        );
    }

    #[test]
    fn renaming_a_table_cascades_into_formula_text() {
        assert_eq!(
            table_probe(
                r#"ws.ListObjects(1).Name = "Revenue" :: ws.ListObjects(1).Name & "|" & ws.Range("E1").Formula"#
            ),
            "String|Revenue|=SUM(Revenue[Amount])"
        );
        assert_eq!(
            table_probe(r#"ws.ListObjects(1).Name = "Other" :: "unreachable""#),
            "ERR|1004"
        );
        assert_eq!(
            table_probe(
                r#"ws.ListObjects(1).ListColumns(3).Name = "Total" :: ws.ListObjects(1).ListColumns(3).Name & "|" & ws.Range("E1").Formula"#
            ),
            "String|Total|=SUM(Sales[Total])"
        );
    }

    #[test]
    fn list_rows_add_grows_the_table_and_returns_the_new_row() {
        assert_eq!(
            table_probe(
                "Set lo = ws.ListObjects(1)\\nlo.ListRows.Add :: lo.Range.Address & \"|\" & CStr(lo.ListRows.Count)"
            ),
            "String|$A$1:$C$5|4"
        );
        assert_eq!(
            table_probe("Set lo = ws.ListObjects(1)\\nSet v = lo.ListRows.Add :: TypeName(v)"),
            "String|ListRow"
        );
        assert_eq!(
            table_probe("Set v = ws.ListObjects(1).ListRows.Add :: v.Range.Address"),
            "String|$A$5:$C$5"
        );
        assert_eq!(
            table_probe(
                r#"Set v = ws.ListObjects(1).ListRows.Add(1) :: v.Range.Address & "/" & CStr(ws.Range("A2").Value)"#
            ),
            "String|$A$2:$C$2/"
        );
    }

    #[test]
    fn adding_a_table_row_shifts_only_the_tables_own_columns() {
        assert_eq!(
            table_probe(
                "ws.Range(\"A8\").Value = \"BELOW\"\\n\
                 ws.Range(\"E2\").Value = \"BESIDE\"\\n\
                 ws.ListObjects(1).ListRows.Add :: \
                 CStr(ws.Range(\"A9\").Value) & \"/\" & CStr(ws.Range(\"E2\").Value)"
            ),
            "String|BELOW/BESIDE"
        );
    }

    #[test]
    fn a_table_with_no_data_rows_has_no_data_body_range() {
        assert_eq!(
            table_probe(
                r#"ws.ListObjects("Other").ListRows(1).Delete :: TypeName(ws.ListObjects("Other").DataBodyRange)"#
            ),
            "String|Nothing"
        );
        assert_eq!(
            table_probe(
                r#"ws.ListObjects("Other").ListRows(1).Delete :: CStr(ws.ListObjects("Other").DataBodyRange Is Nothing)"#
            ),
            "String|True"
        );
        assert_eq!(
            table_probe(
                r#"ws.ListObjects("Other").ListRows(1).Delete :: CStr(ws.ListObjects("Other").ListRows.Count)"#
            ),
            "String|0"
        );
        assert_eq!(
            table_probe(
                r#"ws.ListObjects("Other").ListRows(1).Delete :: ws.ListObjects("Other").Range.Address"#
            ),
            "String|$A$8:$B$9"
        );
        assert_eq!(
            table_probe(
                r#"ws.ListObjects("Other").ListRows(1).Delete :: ws.ListObjects("Other").HeaderRowRange.Address"#
            ),
            "String|$A$8:$B$8"
        );
        assert_eq!(
            table_probe(
                r#"ws.ListObjects("Other").ListRows(1).Delete :: CStr(ws.ListObjects("Other").ListColumns.Count)"#
            ),
            "String|2"
        );
        assert_eq!(
            table_probe(
                r#"ws.ListObjects("Other").ListRows(1).Delete :: TypeName(ws.ListObjects("Other").ListColumns(1).DataBodyRange)"#
            ),
            "String|Nothing"
        );
        assert_eq!(
            table_probe(
                "ws.ListObjects(\"Other\").ListRows(1).Delete\\n\
                 Set lo = ws.ListObjects(\"Other\")\\n\
                 lo.ListRows.Add :: lo.Range.Address & \"|\" & lo.DataBodyRange.Address"
            ),
            "String|$A$8:$B$9|$A$9:$B$9"
        );
    }

    #[test]
    fn show_totals_adds_a_row_to_the_table() {
        assert_eq!(
            table_probe(
                "Set lo = ws.ListObjects(1)\\nlo.ShowTotals = True :: \
                 lo.Range.Address & \"|\" & lo.TotalsRowRange.Address"
            ),
            "String|$A$1:$C$5|$A$5:$C$5"
        );
    }

    #[test]
    fn writing_through_a_table_range_reaches_the_cells() {
        assert_eq!(
            table_probe(
                r#"ws.ListObjects(1).DataBodyRange.Cells(1, 3).Value = 999 :: CStr(ws.Range("C2").Value)"#
            ),
            "String|999"
        );
    }

    fn pivot_fixture() -> WorkbookManager {
        use crate::core::pivot::{PivotAggregation, PivotArea};
        let mut wb = WorkbookManager {
            sheets: vec![Sheet::new(SheetInit {
                name: Some("Sheet1".to_string()),
                rows: 8,
                cols: 8,
                ..Default::default()
            })],
            charts: Vec::new(),
            pivot_tables: Vec::new(),
            vba_project: None,
            defined_names: Vec::new(),
            locale: crate::core::locale::Locale::default(),
            date1904: false,
            source_package: None,
            calc_state: Default::default(),
        };
        let rows: [[&str; 3]; 7] = [
            ["Region", "Product", "Amount"],
            ["East", "Widget", "10"],
            ["East", "Gadget", "5"],
            ["West", "Widget", "30"],
            ["West", "Gadget", "40"],
            ["North", "Doohickey", "7"],
            ["North", "Widget", "3"],
        ];
        for (r, row) in rows.iter().enumerate() {
            for (c, v) in row.iter().enumerate() {
                wb.sheets[0].set_cell_src(r, c, v.to_string());
            }
        }
        wb.evaluate().unwrap();
        wb.add_pivot_table_from_range("P1", None, 0, 0, 6, 2, None, 0, 5, true, true)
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
        wb.add_pivot_field("P1", PivotArea::Filter, "Product", None)
            .unwrap();
        wb.refresh_pivot_table("P1").unwrap();
        wb
    }

    fn pivot_probe(setup_and_expr: &str) -> String {
        let (setup, expr) = match setup_and_expr.rsplit_once("::") {
            Some((s, e)) => (s.replace("\\n", "\n    "), e.to_string()),
            None => (String::new(), setup_and_expr.to_string()),
        };
        let source = format!(
            "Attribute VB_Name = \"H\"\n\
             Function Gen()\n    \
             Dim ws As Worksheet, wb As Workbook, pt As PivotTable\n    \
             Set wb = ThisWorkbook\n    \
             Set ws = wb.Worksheets(\"Sheet1\")\n    \
             Set pt = ws.PivotTables(\"P1\")\n    \
             Dim v, s\n    \
             {setup}\n    \
             Gen = {expr}\nEnd Function\n"
        );
        let mut wb = pivot_fixture();
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "H".to_string(),
            crate::core::VbaModuleKind::Standard,
            source,
            None,
        )
        .unwrap();
        match wb.run_macro(Some("H"), "Gen", &[]) {
            Ok(out) => format!("{}|{}", out.type_name, out.value.unwrap_or_default()),
            Err(crate::Error::VbaRuntime { number, .. }) => format!("ERR|{number}"),
            Err(e) => format!("FAIL|{e}"),
        }
    }

    #[test]
    fn pivot_objects_report_the_type_names_excel_reports() {
        assert_eq!(
            pivot_probe("TypeName(ws.PivotTables)"),
            "String|PivotTables"
        );
        assert_eq!(
            pivot_probe("TypeName(ws.PivotTables(1))"),
            "String|PivotTable"
        );
        assert_eq!(
            pivot_probe(r#"TypeName(ws.PivotTables("P1"))"#),
            "String|PivotTable"
        );
        assert_eq!(
            pivot_probe(r#"TypeName(pt.PivotFields("Product"))"#),
            "String|PivotField"
        );
        assert_eq!(pivot_probe("CStr(ws.PivotTables.Count)"), "String|1");
        assert_eq!(pivot_probe("pt.Name"), "String|P1");
        assert_eq!(pivot_probe("CStr(pt.PivotFields.Count)"), "String|3");
    }

    #[test]
    fn a_missing_pivot_is_1004_not_the_9_a_missing_table_gives() {
        assert_eq!(pivot_probe(r#"ws.PivotTables("nope").Name"#), "ERR|1004");
        assert_eq!(pivot_probe("ws.PivotTables(5).Name"), "ERR|1004");
        assert_eq!(
            pivot_probe(r#"pt.PivotFields("nope").Orientation"#),
            "ERR|1004"
        );
    }

    #[test]
    fn orientation_is_the_area_and_a_data_field_reports_hidden() {
        assert_eq!(
            pivot_probe(r#"CStr(pt.PivotFields("Region").Orientation)"#),
            "String|1"
        );
        assert_eq!(
            pivot_probe(r#"CStr(pt.PivotFields("Product").Orientation)"#),
            "String|3"
        );
        assert_eq!(
            pivot_probe(r#"CStr(pt.PivotFields("Amount").Orientation)"#),
            "String|0"
        );
    }

    #[test]
    fn current_page_reads_all_until_exactly_one_item_is_selected() {
        assert_eq!(
            pivot_probe(r#"pt.PivotFields("Product").CurrentPage"#),
            "String|(All)"
        );
        assert_eq!(
            pivot_probe(
                r#"pt.PivotFields("Product").CurrentPage = "Widget" :: pt.PivotFields("Product").CurrentPage"#
            ),
            "String|Widget"
        );
        assert_eq!(
            pivot_probe(r#"pt.PivotFields("Region").CurrentPage"#),
            "ERR|1004"
        );
        assert_eq!(
            pivot_probe(r#"pt.PivotFields("Product").CurrentPage = "Nonesuch" :: "unreachable""#),
            "ERR|1004"
        );
    }

    #[test]
    fn setting_current_page_rerenders_without_an_explicit_refresh() {
        assert_eq!(
            pivot_probe(
                r#"pt.PivotFields("Product").CurrentPage = "Widget" :: CStr(ws.Range("G5").Value)"#
            ),
            "String|3"
        );
        assert_eq!(
            pivot_probe(
                "pt.PivotFields(\"Product\").CurrentPage = \"Widget\"\\n\
                 pt.RefreshTable :: CStr(ws.Range(\"G5\").Value)"
            ),
            "String|3"
        );
        assert_eq!(
            pivot_probe(
                r#"pt.PivotFields("Product").CurrentPage = "Widget" :: CStr(ws.Range("G1").Value)"#
            ),
            "String|Widget"
        );
        assert_eq!(
            pivot_probe(
                "pt.PivotFields(\"Product\").CurrentPage = \"Widget\"\\n\
                 pt.PivotFields(\"Product\").CurrentPage = \"(All)\" :: \
                 pt.PivotFields(\"Product\").CurrentPage & \"/\" & CStr(ws.Range(\"G5\").Value)"
            ),
            "String|(All)/10"
        );
    }

    #[test]
    fn refresh_table_returns_true() {
        assert_eq!(pivot_probe("TypeName(pt.RefreshTable)"), "String|Boolean");
        assert_eq!(pivot_probe("CStr(pt.RefreshTable)"), "String|True");
    }

    #[test]
    fn table_range_1_is_the_grid_and_2_includes_the_page_rows() {
        assert_eq!(pivot_probe("pt.TableRange1.Address"), "String|$F$3:$G$7");
        assert_eq!(pivot_probe("pt.TableRange2.Address"), "String|$F$1:$G$7");
    }

    #[test]
    fn phase4_excel_object_model_range_end_currentregion_copy_intersect_union_names_evaluate() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.sheets[0].set_cell_src(0, 0, "10".to_string());
        wb.sheets[0].set_cell_src(1, 0, "20".to_string());
        wb.sheets[0].set_cell_src(2, 0, "30".to_string());
        wb.sheets[0].set_cell_src(0, 1, "=A1*2".to_string());
        wb.ensure_vba_project().unwrap();

        let src = "\
Attribute VB_Name = \"M\"
Function RunOM()
    Dim lastCell As Range
    Set lastCell = Range(\"A1\").End(xlDown)
    Dim reg As Range
    Set reg = Range(\"A1\").CurrentRegion
    Dim used As Range
    Set used = ActiveSheet.UsedRange
    Dim inter As Range
    Set inter = Application.Intersect(Range(\"A1:B3\"), Range(\"B2:C4\"))
    Dim uni As Range
    Set uni = Application.Union(Range(\"A1\"), Range(\"C3\"))
    Dim ev
    ev = Application.Evaluate(\"SUM(A1:A3)\")
    Names.Add \"TaxRate\", \"=0.15\"
    Range(\"A1:A2\").Copy Range(\"D1\")
    Dim arr(1 To 2, 1 To 2)
    arr(1, 1) = 1: arr(1, 2) = 2
    arr(2, 1) = 3: arr(2, 2) = 4
    Range(\"F1:G2\").Value = arr
    Dim hf As Boolean
    hf = Range(\"B1\").HasFormula
    Range(\"D2\").ClearContents
    Dim ws2 As Worksheet
    Set ws2 = Worksheets.Add
    RunOM = lastCell.Row & \"|\" & reg.Address & \"|\" & used.Address & \"|\" & inter.Address & \"|\" & uni.Address & \"|\" & ev & \"|\" & Names(\"TaxRate\").RefersTo & \"|\" & Worksheets(\"Sheet1\").Range(\"G2\").Value & \"|\" & hf & \"|\" & Worksheets.Count & \"|\" & ws2.Index
End Function
";
        wb.add_vba_module(
            "M".to_string(),
            crate::core::VbaModuleKind::Standard,
            src.to_string(),
            None,
        )
        .unwrap();
        let out = wb.run_macro(Some("M"), "RunOM", &[]).unwrap();
        assert_eq!(
            out.value.as_deref(),
            Some("3|$A$1:$B$3|$A$1:$B$3|$B$2:$B$3|$A$1:$C$3|60|=0.15|4|True|2|2")
        );
    }

    #[test]
    fn phase4_opt_in_worksheet_vba_udfs() {
        let mut wb = WorkbookManager::new_empty().unwrap();
        wb.sheets[0].set_cell_src(0, 0, "7".to_string());
        wb.sheets[0].set_cell_src(0, 1, "=DoublePlusOne(A1)".to_string());
        wb.ensure_vba_project().unwrap();
        wb.add_vba_module(
            "Udfs".to_string(),
            crate::core::VbaModuleKind::Standard,
            "Attribute VB_Name = \"Udfs\"\nPublic Function DoublePlusOne(x As Double) As Double\n    DoublePlusOne = x * 2 + 1\nEnd Function\n".to_string(),
            None,
        )
        .unwrap();

        assert_eq!(wb.referenced_vba_udfs(), vec!["DoublePlusOne".to_string()]);

        wb.evaluate().unwrap();
        assert!(
            wb.sheets[0]
                .get_display_string(&crate::core::CellRef::new(0, 1))
                .contains("Unknown function")
        );

        wb.evaluate_with_macros().unwrap();
        assert_eq!(
            wb.sheets[0].get_display_string(&crate::core::CellRef::new(0, 1)),
            "15"
        );
    }
}
