use std::ffi::OsStr;
use std::fs;
use std::process::Command;
use std::time::{SystemTime, UNIX_EPOCH};
use visi::cli::{
    ChartSubcommands, Cli, ColSubcommands, Commands, MacroSubcommands, PivotSubcommands,
    RowSubcommands,
};
use visi::engine::{WorkbookFile, WorkbookManager};

fn try_parse<'a>(args: &'a [&'a str]) -> Result<Cli, usage::Error<'static, 'a>> {
    let os_strs: Vec<&OsStr> = args.iter().copied().map(OsStr::new).collect();
    Cli::try_parse_from(&os_strs)
}

#[test]
fn test_import_command_parses_append_and_replace_options() {
    let cli = try_parse(&[
        "visi",
        "import",
        "data.csv",
        "--into",
        "book.xlsx",
        "--sheet",
        "Data",
        "--replace",
        "--in-place",
    ])
    .expect("should parse import command");
    let Commands::Import(args) = cli.command else {
        panic!("expected Commands::Import");
    };
    assert_eq!(args.file, "data.csv");
    assert_eq!(args.into.as_deref(), Some("book.xlsx"));
    assert_eq!(args.sheet.as_deref(), Some("Data"));
    assert!(args.replace);
    assert!(args.in_place);
}

#[test]
fn test_import_output_and_in_place_are_mutually_exclusive() {
    assert!(
        try_parse(&[
            "visi",
            "import",
            "data.csv",
            "--output",
            "book.xlsx",
            "--in-place",
        ])
        .is_err()
    );
}

#[test]
fn test_import_replace_and_in_place_require_into() {
    assert!(try_parse(&["visi", "import", "data.csv", "--replace"]).is_err());
    assert!(try_parse(&["visi", "import", "data.csv", "--in-place"]).is_err());
}

#[test]
fn test_import_command_creates_and_replaces_a_workbook() {
    let suffix = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap()
        .as_nanos();
    let temp_dir = std::env::temp_dir().join(format!("visi_csv_import_{suffix}"));
    fs::create_dir_all(&temp_dir).unwrap();
    let csv_path = temp_dir.join("data.csv");
    let replacement_path = temp_dir.join("replacement.csv");
    let workbook_path = temp_dir.join("book.xlsx");
    fs::write(&csv_path, "value,double\n21,=A2*2\n").unwrap();

    let output = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "import",
            csv_path.to_str().unwrap(),
            "--sheet",
            "Data",
            "--output",
            workbook_path.to_str().unwrap(),
            "--quiet",
        ])
        .output()
        .unwrap();
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );

    let mut wb = WorkbookManager::load_file(workbook_path.to_str().unwrap()).unwrap();
    wb.evaluate().unwrap();
    assert_eq!(wb.sheets.len(), 1);
    assert_eq!(wb.sheets[0].name, "Data");
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(1, 1))
            .to_string(),
        "42"
    );

    fs::write(&replacement_path, "replacement\n99\n").unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "import",
            replacement_path.to_str().unwrap(),
            "--into",
            workbook_path.to_str().unwrap(),
            "--sheet",
            "Data",
            "--replace",
            "--in-place",
            "--quiet",
        ])
        .output()
        .unwrap();
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );

    let wb = WorkbookManager::load_file(workbook_path.to_str().unwrap()).unwrap();
    assert_eq!(wb.sheets.len(), 1);
    assert_eq!(
        wb.sheets[0]
            .get_src(&visi_core::core::CellRef::new(1, 0))
            .unwrap(),
        "99"
    );

    fs::remove_dir_all(temp_dir).unwrap();
}

#[test]
fn test_check_command_parses_cell_target() {
    let cli = try_parse(&[
        "visi",
        "check",
        "data.xlsx",
        "--sheet",
        "Sheet1",
        "--cell",
        "A1",
        "--json",
        "--no-eval",
    ])
    .expect("should parse check command");
    let Commands::Check(args) = cli.command else {
        panic!("expected Commands::Check");
    };
    assert_eq!(args.file, "data.xlsx");
    assert_eq!(args.sheet.as_deref(), Some("Sheet1"));
    assert_eq!(args.cell.as_deref(), Some("A1"));
    assert!(args.json);
    assert!(!args.eval);
}

#[test]
fn test_check_cell_and_range_are_mutually_exclusive() {
    assert!(
        try_parse(&[
            "visi",
            "check",
            "data.xlsx",
            "--cell",
            "A1",
            "--range",
            "A1:B2",
        ])
        .is_err()
    );
}

#[test]
fn test_row_and_col_positions_parse_index_or_label() {
    let cli = try_parse(&[
        "visi",
        "row",
        "insert",
        "data.xlsx",
        "--sheet",
        "Sheet1",
        "--index",
        "1",
        "-i",
    ])
    .expect("should parse row index");
    let Commands::Row(row_args) = cli.command else {
        panic!("expected Commands::Row");
    };
    let RowSubcommands::Insert(row_insert_args) = row_args.command else {
        panic!("expected RowSubcommands::Insert");
    };
    assert_eq!(row_insert_args.index, Some(1));
    assert_eq!(row_insert_args.label, None);

    let cli = try_parse(&[
        "visi",
        "col",
        "delete",
        "data.xlsx",
        "--sheet",
        "Sheet1",
        "--label",
        "C",
        "-i",
    ])
    .expect("should parse column label");
    let Commands::Col(col_args) = cli.command else {
        panic!("expected Commands::Col");
    };
    let ColSubcommands::Delete(col_delete_args) = col_args.command else {
        panic!("expected ColSubcommands::Delete");
    };
    assert_eq!(col_delete_args.index, None);
    assert_eq!(col_delete_args.label.as_deref(), Some("C"));
}

#[test]
fn test_row_and_col_positions_reject_index_and_label_together() {
    assert!(
        try_parse(&[
            "visi",
            "row",
            "insert",
            "data.xlsx",
            "--index",
            "1",
            "--label",
            "2",
        ])
        .is_err()
    );
    assert!(
        try_parse(&[
            "visi",
            "col",
            "delete",
            "data.xlsx",
            "--index",
            "1",
            "--label",
            "B",
        ])
        .is_err()
    );
}

#[test]
fn test_col_index_requires_a_zero_based_number() {
    assert!(try_parse(&["visi", "col", "insert", "data.xlsx", "--index", "B"]).is_err());
}

#[test]
fn test_chart_edit_parses_setters_and_clear_flags() {
    let cli = try_parse(&[
        "visi",
        "chart",
        "edit",
        "data.xlsx",
        "--id",
        "5",
        "--name",
        "New",
        "--chart-type",
        "bar",
        "--range",
        "Sheet1!A1:C5",
        "--title",
        "T",
        "--xlabel",
        "X",
        "--show-legend",
        "--anchor",
        "D5",
        "-i",
    ])
    .expect("should parse a full chart edit invocation");

    let Commands::Chart(chart_args) = cli.command else {
        panic!("expected Commands::Chart");
    };
    let ChartSubcommands::Edit(edit_args) = chart_args.command else {
        panic!("expected ChartSubcommands::Edit");
    };
    assert_eq!(edit_args.id, 5);
    assert_eq!(edit_args.name.as_deref(), Some("New"));
    assert_eq!(edit_args.range.as_deref(), Some("Sheet1!A1:C5"));
    assert_eq!(edit_args.title.as_deref(), Some("T"));
    assert_eq!(edit_args.xlabel.as_deref(), Some("X"));
    assert!(edit_args.show_legend);
    assert_eq!(edit_args.anchor.as_deref(), Some("D5"));
    assert!(edit_args.in_place);
}

#[test]
fn test_chart_edit_title_and_clear_title_are_mutually_exclusive() {
    let result = try_parse(&[
        "visi",
        "chart",
        "edit",
        "data.xlsx",
        "--id",
        "5",
        "--title",
        "T",
        "--clear-title",
    ]);
    assert!(result.is_err());
}

#[test]
fn test_chart_edit_show_legend_and_hide_legend_are_mutually_exclusive() {
    let result = try_parse(&[
        "visi",
        "chart",
        "edit",
        "data.xlsx",
        "--id",
        "5",
        "--show-legend",
        "--hide-legend",
    ]);
    assert!(result.is_err());
}

#[test]
fn test_pivot_filter_values_accepts_leading_hyphen_values() {
    let cli = try_parse(&[
        "visi",
        "pivot",
        "filter",
        "data.xlsx",
        "--name",
        "P1",
        "--column",
        "Num",
        "--values",
        "-7,3,12",
    ])
    .expect("should accept hyphen-leading filter values");

    let Commands::Pivot(pivot_args) = cli.command else {
        panic!("expected Commands::Pivot");
    };
    let PivotSubcommands::Filter(filter_args) = pivot_args.command else {
        panic!("expected PivotSubcommands::Filter");
    };
    assert_eq!(filter_args.values, vec!["-7", "3", "12"]);
}

#[test]
fn test_workbook_create_and_formula_evaluation() {
    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_formulas_eval.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut initial_sheet = visi_core::core::Sheet::new(visi_core::core::SheetInit {
        id: None,
        name: Some("Sheet1".to_string()),
        rows: 3,
        cols: 2,
    });

    initial_sheet.set_cell_src(0, 0, "10".to_string());
    initial_sheet.set_cell_src(1, 0, "20".to_string());
    initial_sheet.set_cell_src(0, 1, "=A1 + A2".to_string());
    initial_sheet.set_cell_src(1, 1, "=SUM(A1:A2)".to_string());

    let bytes = visi_core::export_xlsx_data(&[initial_sheet], &[], &[], None).unwrap();
    fs::write(&file_path, bytes).unwrap();

    let mut wb = WorkbookManager::load_file(file_str).unwrap();
    wb.evaluate().unwrap();

    let sheet = &wb.sheets[0];
    let b1_val = sheet.get_result_data(&visi_core::core::CellRef::new(0, 1));
    let b2_val = sheet.get_result_data(&visi_core::core::CellRef::new(1, 1));

    assert_eq!(b1_val.to_string(), "30");
    assert_eq!(b2_val.to_string(), "30");

    wb.set_cell(0, 0, 0, "50".to_string());
    wb.evaluate().unwrap();

    let b1_val_updated = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 1));
    let b2_val_updated = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(1, 1));

    assert_eq!(b1_val_updated.to_string(), "70");
    assert_eq!(b2_val_updated.to_string(), "70");

    let out_path = temp_dir.join("output_eval.xlsx");
    wb.save_file(out_path.to_str().unwrap()).unwrap();
    assert!(out_path.exists());
    let _ = fs::remove_file(file_path);
    let _ = fs::remove_file(out_path);
}

#[test]
fn test_workbook_table_crud_and_evaluation() {
    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_table_crud.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    wb.set_cell(0, 0, 0, "Name".to_string());
    wb.set_cell(0, 0, 1, "Amount".to_string());
    wb.set_cell(0, 1, 0, "Widget".to_string());
    wb.set_cell(0, 1, 1, "10".to_string());
    wb.set_cell(0, 2, 0, "Gadget".to_string());
    wb.set_cell(0, 2, 1, "20".to_string());
    wb.evaluate().unwrap();

    let table_id = wb
        .add_table(None, "Sales", 0, 0, 2, 1, true, false)
        .unwrap();
    assert!(wb.find_table("Sales").is_some());
    assert_eq!(wb.list_tables().len(), 1);

    wb.set_cell(0, 0, 2, "=SUM(Sales[Amount])".to_string());
    wb.evaluate().unwrap();
    let total = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 2));
    assert_eq!(total.to_string(), "30");

    wb.rename_table_column("Sales", 1, "Total").unwrap();
    assert_eq!(
        wb.find_table("Sales").unwrap().1.columns,
        vec!["Name", "Total"]
    );
    let src_after_col_rename = wb.sheets[0]
        .get_src(&visi_core::core::CellRef::new(0, 2))
        .cloned();
    assert_eq!(src_after_col_rename.as_deref(), Some("=SUM(Sales[Total])"));
    let total_after_col_rename = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 2));
    assert_eq!(total_after_col_rename.to_string(), "30");

    wb.rename_table("Sales", "Revenue").unwrap();
    assert!(wb.find_table("Sales").is_none());
    assert!(wb.find_table("Revenue").is_some());

    let src_after_rename = wb.sheets[0]
        .get_src(&visi_core::core::CellRef::new(0, 2))
        .cloned();
    assert_eq!(src_after_rename.as_deref(), Some("=SUM(Revenue[Total])"));
    let total_after_rename = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 2));
    assert_eq!(total_after_rename.to_string(), "30");

    wb.save_file(file_str).unwrap();
    let mut reloaded = WorkbookManager::load_file(file_str).unwrap();
    assert_eq!(reloaded.list_tables().len(), 1);
    let (sheet, table) = reloaded.find_table("Revenue").unwrap();
    assert_eq!(sheet.name, "Sheet1");
    assert_eq!(table.columns, vec!["Name", "Total"]);

    reloaded.evaluate().unwrap();
    let total_after_reload =
        reloaded.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 2));
    assert_eq!(total_after_reload.to_string(), "30");

    reloaded.delete_table("Revenue").unwrap();
    assert!(reloaded.list_tables().is_empty());

    let _ = table_id;
    let _ = fs::remove_file(file_path);
}

#[test]
fn test_workbook_vba_crud_and_roundtrip() {
    use visi_core::core::VbaModuleKind;

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_vba_crud.xlsm");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    assert!(!wb.has_vba_project());
    assert!(wb.list_vba_modules().is_empty());

    wb.add_vba_module(
        "Module1".to_string(),
        VbaModuleKind::Standard,
        "Attribute VB_Name = \"Module1\"\r\nSub Foo()\r\nEnd Sub\r\n".to_string(),
        None,
    )
    .unwrap();
    assert!(wb.has_vba_project());
    assert_eq!(wb.list_vba_modules().len(), 1);

    assert!(
        wb.add_vba_module(
            "module1".to_string(),
            VbaModuleKind::Standard,
            String::new(),
            None,
        )
        .is_err()
    );

    let sheet1_id = wb.sheets[0].id;
    wb.add_vba_module(
        "Sheet1".to_string(),
        VbaModuleKind::Document,
        "Attribute VB_Name = \"Sheet1\"\r\n".to_string(),
        Some(sheet1_id),
    )
    .unwrap();
    assert_eq!(wb.list_vba_modules().len(), 2);

    wb.rename_vba_module("Module1", "Helpers").unwrap();
    assert!(
        wb.vba_project
            .as_ref()
            .unwrap()
            .find_module("Module1")
            .is_none()
    );
    assert!(
        wb.vba_project
            .as_ref()
            .unwrap()
            .find_module("Helpers")
            .is_some()
    );

    wb.set_vba_module_source(
        "Helpers",
        "Attribute VB_Name = \"Helpers\"\r\nSub Bar()\r\nEnd Sub\r\n".to_string(),
    )
    .unwrap();
    assert_eq!(
        wb.vba_project
            .as_ref()
            .unwrap()
            .find_module("Helpers")
            .unwrap()
            .source,
        "Attribute VB_Name = \"Helpers\"\r\nSub Bar()\r\nEnd Sub\r\n"
    );

    wb.save_file(file_str).unwrap();
    let reloaded = WorkbookManager::load_file(file_str).unwrap();
    let project = reloaded
        .vba_project
        .as_ref()
        .expect("vba project should survive reload");
    assert_eq!(project.modules.len(), 2);

    let helpers = project
        .find_module("Helpers")
        .expect("Helpers module should survive reload");
    assert_eq!(helpers.kind, VbaModuleKind::Standard);
    assert_eq!(
        helpers.source,
        "Attribute VB_Name = \"Helpers\"\r\nSub Bar()\r\nEnd Sub\r\n"
    );

    let sheet1_module = project
        .find_module("Sheet1")
        .expect("Sheet1 document module should survive reload");
    assert_eq!(sheet1_module.kind, VbaModuleKind::Document);
    let reloaded_sheet1_id = reloaded.sheets[0].id;
    assert_eq!(sheet1_module.bound_sheet_id, Some(reloaded_sheet1_id));

    let mut reloaded = reloaded;
    reloaded.remove_vba_module("Helpers").unwrap();
    assert_eq!(reloaded.list_vba_modules().len(), 1);
    assert!(
        reloaded
            .vba_project
            .as_ref()
            .unwrap()
            .find_module("Sheet1")
            .is_some()
    );

    reloaded.save_file(file_str).unwrap();
    let final_reload = WorkbookManager::load_file(file_str).unwrap();
    assert_eq!(final_reload.list_vba_modules().len(), 1);

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_workbook_vba_this_workbook_module_needs_no_sheet_binding() {
    use visi_core::core::VbaModuleKind;

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_vba_this_workbook.xlsm");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();

    wb.add_vba_module(
        "ThisWorkbook".to_string(),
        VbaModuleKind::Document,
        "Attribute VB_Name = \"ThisWorkbook\"\r\n".to_string(),
        None,
    )
    .unwrap();
    assert_eq!(
        wb.vba_project
            .as_ref()
            .unwrap()
            .find_module("ThisWorkbook")
            .unwrap()
            .bound_sheet_id,
        None
    );

    let sheet1_id = wb.sheets[0].id;
    wb.add_vba_module(
        "Sheet1".to_string(),
        VbaModuleKind::Document,
        "Attribute VB_Name = \"Sheet1\"\r\n".to_string(),
        Some(sheet1_id),
    )
    .unwrap();
    assert_eq!(
        wb.vba_project
            .as_ref()
            .unwrap()
            .find_module("Sheet1")
            .unwrap()
            .bound_sheet_id,
        Some(sheet1_id)
    );

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_workbook_pivot_crud_and_computation() {
    use visi_core::core::{PivotAggregation, PivotArea};

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_pivot_crud.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    let data = [
        ["Region", "Product", "Amount"],
        ["East", "Widget", "10"],
        ["East", "Gadget", "5"],
        ["West", "Widget", "30"],
        ["West", "Gadget", "40"],
    ];
    for (r, row) in data.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_cell(0, r, c, v.to_string());
        }
    }
    wb.evaluate().unwrap();
    wb.add_table(None, "Sales", 0, 0, 4, 2, true, false)
        .unwrap();

    let pivot_id = wb
        .add_pivot_table_from_table("SalesPivot", "Sales", None, 0, 4, true, true)
        .unwrap();
    assert!(wb.find_pivot_table("SalesPivot").is_some());

    wb.add_pivot_field("SalesPivot", PivotArea::Row, "Region", None)
        .unwrap();
    wb.add_pivot_field(
        "SalesPivot",
        PivotArea::Value,
        "Amount",
        Some(PivotAggregation::Sum),
    )
    .unwrap();

    let east = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(1, 5));
    let west = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(2, 5));
    let grand_total = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(3, 5));
    assert_eq!(east.to_string(), "15");
    assert_eq!(west.to_string(), "70");
    assert_eq!(grand_total.to_string(), "85");

    wb.save_file(file_str).unwrap();
    let mut reloaded = WorkbookManager::load_file(file_str).unwrap();
    let reloaded_pivot = reloaded.find_pivot_table("SalesPivot").unwrap().clone();
    assert_eq!(reloaded_pivot.row_fields.len(), 1);
    assert_eq!(reloaded_pivot.row_fields[0].column, "Region");
    assert_eq!(reloaded_pivot.value_fields.len(), 1);
    assert_eq!(reloaded_pivot.value_fields[0].column, "Amount");

    reloaded
        .add_pivot_field(
            "SalesPivot",
            PivotArea::Value,
            "Amount",
            Some(PivotAggregation::Count),
        )
        .unwrap();
    let east_count = reloaded.sheets[0].get_result_data(&visi_core::core::CellRef::new(2, 6));
    assert_eq!(east_count.to_string(), "2");

    reloaded.delete_pivot_table("SalesPivot").unwrap();
    assert!(reloaded.find_pivot_table("SalesPivot").is_none());

    let _ = pivot_id;
    let _ = fs::remove_file(file_path);
}

#[test]
fn test_getpivotdata_formula_resolves_against_rendered_pivot() {
    use visi_core::core::{PivotAggregation, PivotArea};

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_getpivotdata.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    let data = [
        ["Region", "Product", "Amount"],
        ["East", "Widget", "10"],
        ["East", "Gadget", "5"],
        ["West", "Widget", "30"],
        ["West", "Gadget", "40"],
    ];
    for (r, row) in data.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_cell(0, r, c, v.to_string());
        }
    }
    wb.evaluate().unwrap();
    wb.add_table(None, "Sales", 0, 0, 4, 2, true, false)
        .unwrap();

    wb.add_pivot_table_from_table("SalesPivot", "Sales", None, 0, 4, true, true)
        .unwrap();
    wb.add_pivot_field("SalesPivot", PivotArea::Row, "Region", None)
        .unwrap();
    wb.add_pivot_field(
        "SalesPivot",
        PivotArea::Value,
        "Amount",
        Some(PivotAggregation::Sum),
    )
    .unwrap();

    wb.set_cell(
        0,
        0,
        8,
        "=GETPIVOTDATA(\"Amount\", F2, \"Region\", \"East\")".to_string(),
    );
    wb.set_cell(0, 1, 8, "=GETPIVOTDATA(\"Amount\", F2)".to_string());
    wb.set_cell(
        0,
        2,
        8,
        "=GETPIVOTDATA(\"Amount\", F2, \"Region\", \"North\")".to_string(),
    );
    wb.evaluate().unwrap();

    let east = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 8));
    assert_eq!(east.to_string(), "15");

    let grand_total = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(1, 8));
    assert_eq!(grand_total.to_string(), "85");

    let bad_item = wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(2, 8));
    assert!(matches!(bad_item, visi_core::core::ResultData::Error(ref e) if e == "#REF!"));

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_workbook_chart_edit_and_round_trip() {
    use visi_core::core::chart::ChartType;

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_chart_edit.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    let data = [["Cat1", "10"], ["Cat2", "20"], ["Cat3", "30"]];
    for (r, row) in data.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_cell(0, r, c, v.to_string());
        }
    }
    wb.evaluate().unwrap();

    let chart_id = wb
        .add_chart(
            "Sheet1",
            ChartType::Line,
            "Sheet1!A1:B3".to_string(),
            Some("Orig".to_string()),
            Some((3, 1)),
        )
        .unwrap();

    wb.edit_chart(
        chart_id,
        Some("Renamed".to_string()),
        Some(ChartType::Bar),
        Some("Sheet1!A1:B3".to_string()),
        Some(Some("New Title".to_string())),
        Some(Some("X".to_string())),
        None,
        Some(false),
        Some((5, 2)),
    )
    .unwrap();

    {
        let chart = wb.charts.iter().find(|c| c.id == chart_id).unwrap();
        assert_eq!(chart.name, "Renamed");
        assert_eq!(chart.chart_type, ChartType::Bar);
        assert_eq!(chart.title, Some("New Title".to_string()));
        assert_eq!(chart.xlabel, Some("X".to_string()));
        assert_eq!(chart.ylabel, None);
        assert!(!chart.show_legend);
        assert_eq!((chart.anchor_row, chart.anchor_col), (5, 2));
    }

    wb.edit_chart(
        chart_id,
        None,
        None,
        None,
        Some(None),
        None,
        None,
        None,
        None,
    )
    .unwrap();
    assert_eq!(
        wb.charts.iter().find(|c| c.id == chart_id).unwrap().title,
        None
    );

    wb.save_file(file_str).unwrap();
    let reloaded = WorkbookManager::load_file(file_str).unwrap();
    assert_eq!(reloaded.charts.len(), 1);
    let reloaded_chart = &reloaded.charts[0];
    assert_eq!(reloaded_chart.chart_type, ChartType::Bar);
    assert_eq!(reloaded_chart.data_range, "Sheet1!A1:B3");
    assert_eq!(reloaded_chart.title, None);
    assert_eq!(reloaded_chart.xlabel, Some("X".to_string()));
    assert!(!reloaded_chart.show_legend);
    assert_eq!(
        (reloaded_chart.anchor_row, reloaded_chart.anchor_col),
        (5, 2)
    );

    let mut wb2 = reloaded;
    assert!(
        wb2.edit_chart(
            999999,
            Some("X".into()),
            None,
            None,
            None,
            None,
            None,
            None,
            None
        )
        .is_err()
    );

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_pivot_field_area_reassignment_evicts_from_previous_area() {
    use visi_core::core::{PivotAggregation, PivotArea};

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_pivot_field_area_reassignment.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    let data = [
        ["Region", "Product", "Amount"],
        ["East", "Widget", "10"],
        ["East", "Gadget", "5"],
        ["West", "Widget", "30"],
        ["West", "Gadget", "40"],
    ];
    for (r, row) in data.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_cell(0, r, c, v.to_string());
        }
    }
    wb.evaluate().unwrap();
    wb.add_table(None, "Sales", 0, 0, 4, 2, true, false)
        .unwrap();
    wb.add_pivot_table_from_table("SalesPivot", "Sales", None, 0, 4, true, true)
        .unwrap();

    wb.add_pivot_field("SalesPivot", PivotArea::Column, "Region", None)
        .unwrap();
    wb.add_pivot_field(
        "SalesPivot",
        PivotArea::Value,
        "Amount",
        Some(PivotAggregation::Sum),
    )
    .unwrap();
    wb.add_pivot_field("SalesPivot", PivotArea::Filter, "Region", None)
        .unwrap();

    let pivot = wb.find_pivot_table("SalesPivot").unwrap();
    assert!(pivot.col_fields.is_empty());
    assert_eq!(pivot.filter_fields.len(), 1);
    assert_eq!(pivot.filter_fields[0].column, "Region");

    wb.add_pivot_field(
        "SalesPivot",
        PivotArea::Value,
        "Amount",
        Some(PivotAggregation::Average),
    )
    .unwrap();
    wb.add_pivot_field("SalesPivot", PivotArea::Row, "Product", None)
        .unwrap();
    let pivot = wb.find_pivot_table("SalesPivot").unwrap();
    assert_eq!(pivot.value_fields.len(), 2);
    assert_eq!(pivot.row_fields.len(), 1);

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_pivot_filter_field_materializes_as_header_row_above_grid() {
    use visi_core::core::{CellRef, PivotAggregation, PivotArea};

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_pivot_filter_header_row.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    let data = [
        ["Region", "Product", "Amount"],
        ["East", "Widget", "10"],
        ["East", "Gadget", "5"],
        ["West", "Widget", "30"],
        ["West", "Gadget", "40"],
    ];
    for (r, row) in data.iter().enumerate() {
        for (c, v) in row.iter().enumerate() {
            wb.set_cell(0, r, c, v.to_string());
        }
    }
    wb.evaluate().unwrap();
    wb.add_table(None, "Sales", 0, 0, 4, 2, true, false)
        .unwrap();

    wb.add_pivot_table_from_table("SalesPivot", "Sales", None, 0, 4, true, true)
        .unwrap();
    wb.add_pivot_field("SalesPivot", PivotArea::Row, "Region", None)
        .unwrap();
    wb.add_pivot_field(
        "SalesPivot",
        PivotArea::Value,
        "Amount",
        Some(PivotAggregation::Sum),
    )
    .unwrap();
    wb.add_pivot_field("SalesPivot", PivotArea::Filter, "Product", None)
        .unwrap();

    assert_eq!(
        wb.sheets[0]
            .get_result_data(&CellRef::new(0, 4))
            .to_string(),
        "Product"
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&CellRef::new(0, 5))
            .to_string(),
        "(All)"
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&CellRef::new(1, 4))
            .to_string(),
        ""
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&CellRef::new(2, 4))
            .to_string(),
        "Row Labels"
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&CellRef::new(3, 4))
            .to_string(),
        "East"
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&CellRef::new(3, 5))
            .to_string(),
        "15"
    );

    wb.set_pivot_filter("SalesPivot", "Product", Some(vec!["Widget".to_string()]))
        .unwrap();
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&CellRef::new(0, 5))
            .to_string(),
        "(Multiple Items)"
    );

    wb.save_file(file_str).unwrap();
    let reloaded = WorkbookManager::load_file(file_str).unwrap();
    let reloaded_pivot = reloaded.find_pivot_table("SalesPivot").unwrap();
    assert_eq!(reloaded_pivot.dest_row, 0);
    assert_eq!(reloaded_pivot.dest_col, 4);

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_sheet_function_reports_real_ordinal_across_workbook_manager_evaluate() {
    let mut wb = WorkbookManager::default();
    wb.add_sheet("First").unwrap();
    wb.add_sheet("Second").unwrap();
    wb.add_sheet("Third").unwrap();

    wb.sheets[0].set_cell_src(0, 0, "=SHEET()".to_string());
    wb.sheets[2].set_cell_src(0, 0, "=SHEET()".to_string());
    wb.sheets[0].set_cell_src(0, 1, "=SHEET(Third!A1)".to_string());

    wb.evaluate().unwrap();

    assert_eq!(
        wb.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(0, 0))
            .to_string(),
        "1"
    );
    assert_eq!(
        wb.sheets[2]
            .get_result_data(&visi_core::core::CellRef::new(0, 0))
            .to_string(),
        "3"
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(0, 1))
            .to_string(),
        "3"
    );
}

#[test]
fn test_evaluate_resolves_a_two_hop_cross_sheet_dependency_chain() {
    let mut wb = WorkbookManager::default();
    wb.add_sheet("First").unwrap();
    wb.add_sheet("Second").unwrap();

    wb.sheets[0].set_cell_src(0, 0, "10".to_string());
    wb.sheets[0].set_cell_src(0, 1, "=A1*2".to_string());
    wb.sheets[1].set_cell_src(0, 0, "=First!B1+1".to_string());
    wb.sheets[0].set_cell_src(0, 2, "=Second!A1*3".to_string());

    wb.evaluate().unwrap();

    assert_eq!(
        wb.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(0, 1))
            .to_string(),
        "20"
    );
    assert_eq!(
        wb.sheets[1]
            .get_result_data(&visi_core::core::CellRef::new(0, 0))
            .to_string(),
        "21"
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(0, 2))
            .to_string(),
        "63"
    );
}

#[test]
fn test_detect_circular_references_reports_local_cycle_cells() {
    let mut wb = WorkbookManager::default();
    wb.add_sheet("s").unwrap();
    wb.sheets[0].set_cell_src(0, 0, "=B1+1".to_string());
    wb.sheets[0].set_cell_src(0, 1, "=C1+1".to_string());
    wb.sheets[0].set_cell_src(0, 2, "=A1+1".to_string());

    let cycles = wb.detect_circular_references();
    assert_eq!(cycles, vec![vec!["s!A1", "s!B1", "s!C1"]]);
}

#[test]
fn test_detect_circular_references_reports_cross_sheet_cycle_cells() {
    let mut wb = WorkbookManager::default();
    wb.add_sheet("First").unwrap();
    wb.add_sheet("Second").unwrap();
    wb.sheets[0].set_cell_src(0, 0, "=Second!A1+1".to_string());
    wb.sheets[1].set_cell_src(0, 0, "=First!A1+1".to_string());

    let cycles = wb.detect_circular_references();
    assert_eq!(cycles, vec![vec!["First!A1", "Second!A1"]]);
}

#[test]
fn test_cross_sheet_circular_reference_terminates_without_hanging() {
    let mut wb = WorkbookManager::default();
    wb.add_sheet("First").unwrap();
    wb.add_sheet("Second").unwrap();
    wb.sheets[0].set_cell_src(0, 0, "=Second!A1+1".to_string());
    wb.sheets[1].set_cell_src(0, 0, "=First!A1+1".to_string());

    let start = std::time::Instant::now();
    wb.evaluate().unwrap();
    assert!(
        start.elapsed().as_secs() < 5,
        "a cross-sheet cycle must not hang"
    );

    for (sheet_idx, label) in [(0, "First!A1"), (1, "Second!A1")] {
        match wb.sheets[sheet_idx].get_result_data(&visi_core::core::CellRef::new(0, 0)) {
            visi_core::core::ResultData::Float(f) => assert!(f.is_finite(), "{label} not finite"),
            visi_core::core::ResultData::Integer(_) => {}
            other => panic!("expected a finite numeric result for {label}, got {other:?}"),
        }
    }
}

#[test]
fn test_cell_style_setting_and_xlsx_round_trip() {
    use visi_core::core::CellStyle;

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_cell_styles.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();

    wb.set_cell(0, 0, 0, "Styled Header".to_string());
    wb.set_cell_style(
        None,
        0,
        0,
        CellStyle {
            font_color: Some("#FF0000".to_string()),
            bg_color: Some("#FFFF00".to_string()),
            bold: Some(true),
            italic: Some(true),
            font_family: Some("Arial".to_string()),
            font_size: Some(14.0),
            ..Default::default()
        },
    )
    .unwrap();

    wb.set_range_style(
        None,
        0,
        1,
        2,
        1,
        CellStyle {
            bold: Some(true),
            font_color: Some("blue".to_string()),
            ..Default::default()
        },
    )
    .unwrap();

    let style_a1 = wb.get_cell_style(None, 0, 0).unwrap().unwrap();
    assert_eq!(style_a1.font_color, Some("#FF0000".to_string()));
    assert_eq!(style_a1.bg_color, Some("#FFFF00".to_string()));
    assert_eq!(style_a1.bold, Some(true));
    assert_eq!(style_a1.italic, Some(true));
    assert_eq!(style_a1.font_family, Some("Arial".to_string()));
    assert_eq!(style_a1.font_size, Some(14.0));

    let style_b2 = wb.get_cell_style(None, 1, 1).unwrap().unwrap();
    assert_eq!(style_b2.bold, Some(true));
    assert_eq!(style_b2.font_color, Some("blue".to_string()));

    wb.save_file(file_str).unwrap();

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_style_cell_ref_sheet_prefix_overrides_sheet_flag() {
    use visi_core::core::CellStyle;

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_style_sheet_prefix.xlsx");
    let file_str = file_path.to_str().unwrap();
    let _ = fs::remove_file(&file_path);

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();
    wb.add_sheet("Sheet2").unwrap();

    let (specified_sheet, row, col) = visi::utils::parse_cell_ref("Sheet2!C3").unwrap();
    assert_eq!(specified_sheet.as_deref(), Some("Sheet2"));
    assert_eq!((row, col), (2, 2));
    let sheet = specified_sheet.as_deref().or(Some("Sheet1"));

    wb.set_cell_style(
        sheet,
        row,
        col,
        CellStyle {
            bold: Some(true),
            ..Default::default()
        },
    )
    .unwrap();

    assert_eq!(
        wb.get_cell_style(Some("Sheet2"), 2, 2).unwrap(),
        Some(CellStyle {
            bold: Some(true),
            ..Default::default()
        })
    );
    assert_eq!(wb.get_cell_style(Some("Sheet1"), 2, 2).unwrap(), None);

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_table_style_theme_setting_and_xlsx_round_trip() {
    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_table_style.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::load_file_or_create(file_str).unwrap();

    wb.set_cell(0, 0, 0, "ID".to_string());
    wb.set_cell(0, 0, 1, "Name".to_string());
    wb.set_cell(0, 1, 0, "1".to_string());
    wb.set_cell(0, 1, 1, "Alice".to_string());

    wb.add_table(None, "SalesTable", 0, 0, 1, 1, true, false)
        .unwrap();
    wb.set_table_style("SalesTable", "TableStyleMedium9")
        .unwrap();

    assert_eq!(
        wb.get_table_style("SalesTable").unwrap(),
        Some("TableStyleMedium9".to_string())
    );

    wb.save_file(file_str).unwrap();
    let reloaded = WorkbookManager::load_file(file_str).unwrap();

    assert_eq!(
        reloaded.get_table_style("SalesTable").unwrap(),
        Some("TableStyleMedium9".to_string())
    );

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_vba_syntax_check_through_a_real_roundtrip() {
    use visi_core::core::{VbaModuleKind, check_syntax};

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_vba_check.xlsm");
    let file_str = file_path.to_str().unwrap();

    let good = "Attribute VB_Name = \"Good\"\n\
                Public Sub Alpha()\n    Dim x As Long\n    x = -2 ^ 2\nEnd Sub\n\
                Public Function Beta() As String\n    Beta = \"b\"\nEnd Function\n";
    let bad = "Attribute VB_Name = \"Bad\"\n\
               Public Sub Broken()\n    If x Then\nEnd Sub\n";

    let mut wb = WorkbookManager::new_empty().unwrap();
    wb.add_vba_module(
        "Good".to_string(),
        VbaModuleKind::Standard,
        good.to_string(),
        None,
    )
    .unwrap();
    wb.add_vba_module(
        "Bad".to_string(),
        VbaModuleKind::Standard,
        bad.to_string(),
        None,
    )
    .unwrap();
    wb.save_file(file_str).unwrap();

    let reloaded = WorkbookManager::load_file(file_str).unwrap();
    let modules = reloaded.list_vba_modules();
    assert_eq!(modules.len(), 2);

    let good_mod = modules.iter().find(|m| m.name == "Good").unwrap();
    let syntax = good_mod.check_syntax().expect("valid module should parse");
    assert_eq!(syntax.procedures, vec!["Alpha", "Beta"]);

    let bad_mod = modules.iter().find(|m| m.name == "Bad").unwrap();
    match bad_mod.check_syntax() {
        Err(visi_core::Error::VbaSyntax {
            module,
            line,
            column,
            ..
        }) => {
            assert_eq!(module.as_deref(), Some("Bad"));
            assert_eq!(line, 3);
            assert!(column >= 1);
        }
        other => panic!("expected a syntax error, got {other:?}"),
    }

    assert!(check_syntax(good).is_ok());
    match check_syntax(bad) {
        Err(visi_core::Error::VbaSyntax { module, .. }) => assert!(module.is_none()),
        other => panic!("expected a syntax error, got {other:?}"),
    }

    let _ = fs::remove_file(file_path);
}

#[test]
fn test_vba_macro_run_reads_and_writes_a_real_workbook() {
    use visi_core::core::{CellRef, VbaModuleKind};

    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_vba_run.xlsm");
    let out_path = temp_dir.join("test_vba_run_out.xlsm");
    let (file_str, out_str) = (file_path.to_str().unwrap(), out_path.to_str().unwrap());

    let source = "Attribute VB_Name = \"Demo\"\n\
        Public Function Total() As Variant\n\
        \x20   Dim ws As Worksheet\n\
        \x20   Set ws = ThisWorkbook.Worksheets(\"Sheet1\")\n\
        \x20   Dim c As Range, running As Double\n\
        \x20   For Each c In ws.Range(\"A1:A3\")\n\
        \x20       running = running + c.Value\n\
        \x20   Next c\n\
        \x20   ws.Range(\"C1\").Value = running\n\
        \x20   ws.Range(\"C2\").Formula = \"=C1*2\"\n\
        \x20   Total = ws.Range(\"C2\").Value\n\
        End Function\n\
        Public Function JustLooks() As Variant\n\
        \x20   JustLooks = ThisWorkbook.Worksheets.Count\n\
        End Function\n";

    let mut wb = WorkbookManager::new_empty().unwrap();
    for (row, v) in [1, 2, 3].into_iter().enumerate() {
        wb.set_cell(0, row, 0, v.to_string());
    }
    wb.evaluate().unwrap();
    wb.add_vba_module(
        "Demo".to_string(),
        VbaModuleKind::Standard,
        source.to_string(),
        None,
    )
    .unwrap();
    wb.save_file(file_str).unwrap();

    let mut reloaded = WorkbookManager::load_file(file_str).unwrap();

    let looked = reloaded.run_macro(None, "JustLooks", &[]).unwrap();
    assert_eq!(looked.value.as_deref(), Some("1"));
    assert!(!looked.mutated);

    let total = reloaded.run_macro(None, "Total", &[]).unwrap();
    assert_eq!(total.value.as_deref(), Some("12"));
    assert!(total.mutated);

    reloaded.save_file(out_str).unwrap();
    let saved = WorkbookManager::load_file(out_str).unwrap();
    assert_eq!(saved.sheets[0].get_display_string(&CellRef::new(0, 2)), "6");
    assert_eq!(
        saved.sheets[0].get_display_string(&CellRef::new(1, 2)),
        "12"
    );

    let _ = fs::remove_file(file_path);
    let _ = fs::remove_file(out_path);
}

#[test]
fn test_eval_parses_detect_cycles() {
    let cli = try_parse(&["visi", "eval", "book.xlsx", "--detect-cycles", "--print"])
        .expect("should parse cycle detection flag");

    let Commands::Eval(eval_args) = cli.command else {
        panic!("expected Commands::Eval");
    };
    assert!(eval_args.detect_cycles);
    assert!(eval_args.print);
}

#[test]
fn test_macro_run_parses_output_and_in_place() {
    let cli = try_parse(&[
        "visi",
        "macro",
        "run",
        "book.xlsm",
        "--name",
        "Go",
        "--module",
        "M",
        "-a",
        "1",
        "-a",
        "two",
        "--output",
        "done.xlsm",
        "--json",
    ])
    .expect("should parse a macro run with a write target");

    let Commands::Macro(macro_args) = cli.command else {
        panic!("expected Commands::Macro");
    };
    let MacroSubcommands::Run(run_args) = macro_args.command else {
        panic!("expected MacroSubcommands::Run");
    };
    assert_eq!(run_args.name, "Go");
    assert_eq!(run_args.module.as_deref(), Some("M"));
    assert_eq!(run_args.args, vec!["1", "two"]);
    assert_eq!(run_args.output.as_deref(), Some("done.xlsm"));
    assert!(!run_args.in_place);
    assert!(run_args.json);

    assert!(
        try_parse(&[
            "visi",
            "macro",
            "run",
            "book.xlsm",
            "--name",
            "Go",
            "--output",
            "a.xlsm",
            "-i",
        ])
        .is_err()
    );
}

fn workbook_from(
    name: &str,
    cells: &[(usize, usize, &str)],
    rows: usize,
    cols: usize,
) -> WorkbookManager {
    let mut sheet = visi_core::core::Sheet::new(visi_core::core::SheetInit {
        id: None,
        name: Some("Sheet1".to_string()),
        rows,
        cols,
    });
    for (row, col, src) in cells {
        sheet.set_cell_src(*row, *col, (*src).to_string());
    }
    let bytes = visi_core::export_xlsx_data(&[sheet], &[], &[], None).unwrap();
    let path = std::env::temp_dir().join(name);
    fs::write(&path, bytes).unwrap();
    let wb = WorkbookManager::load_file(path.to_str().unwrap()).unwrap();
    let _ = fs::remove_file(&path);
    wb
}

fn cell_src(wb: &WorkbookManager, sheet: usize, row: usize, col: usize) -> String {
    wb.sheets[sheet].columns()[col]
        .src(row)
        .unwrap_or_default()
        .to_string()
}

fn cell_value(wb: &WorkbookManager, sheet: usize, row: usize, col: usize) -> String {
    wb.sheets[sheet]
        .get_result_data(&visi_core::core::CellRef::new(row, col))
        .to_string()
}

#[test]
fn test_insert_row_shifts_references_the_way_excel_does() {
    let mut wb = workbook_from(
        "test_insert_row_shift.xlsx",
        &[
            (0, 0, "1"),
            (1, 0, "2"),
            (2, 0, "3"),
            (0, 2, "=A3"),
            (1, 2, "=SUM(A1:A3)"),
            (2, 2, "=SUM(A3:A4)"),
            (3, 2, "=$A$3*10"),
        ],
        4,
        3,
    );
    wb.evaluate().unwrap();

    wb.insert_row(0, 0).unwrap();

    assert_eq!(cell_src(&wb, 0, 1, 2), "=A4");
    assert_eq!(cell_src(&wb, 0, 2, 2), "=SUM(A2:A4)");
    assert_eq!(cell_src(&wb, 0, 3, 2), "=SUM(A4:A5)");
    assert_eq!(cell_src(&wb, 0, 4, 2), "=$A$4*10");

    assert_eq!(cell_value(&wb, 0, 1, 2), "3");
    assert_eq!(cell_value(&wb, 0, 2, 2), "6");
    assert_eq!(cell_value(&wb, 0, 4, 2), "30");
}

#[test]
fn test_insert_row_inside_a_range_grows_it_instead_of_moving_it() {
    let mut wb = workbook_from(
        "test_insert_row_grows.xlsx",
        &[(0, 0, "1"), (1, 0, "2"), (2, 0, "3"), (0, 2, "=SUM(A1:A3)")],
        3,
        3,
    );
    wb.evaluate().unwrap();

    wb.insert_row(0, 1).unwrap();
    assert_eq!(cell_src(&wb, 0, 0, 2), "=SUM(A1:A4)");
    assert_eq!(cell_value(&wb, 0, 0, 2), "6");
}

#[test]
fn test_delete_row_breaks_only_the_reference_that_pointed_at_it() {
    let mut wb = workbook_from(
        "test_delete_row_ref.xlsx",
        &[
            (0, 0, "1"),
            (1, 0, "2"),
            (2, 0, "3"),
            (0, 2, "=A3"),
            (1, 2, "=SUM(A1:A3)"),
            (2, 2, "=A3+1"),
        ],
        3,
        3,
    );
    wb.evaluate().unwrap();

    wb.delete_row(0, 2).unwrap();

    assert_eq!(cell_src(&wb, 0, 0, 2), "=#REF!");
    assert_eq!(cell_value(&wb, 0, 0, 2), "Error: #REF!");
    assert_eq!(cell_src(&wb, 0, 1, 2), "=SUM(A1:A2)");
    assert_eq!(cell_value(&wb, 0, 1, 2), "3");
    assert_eq!(wb.sheets[0].row_count(), 2);
}

#[test]
fn test_a_ref_error_survives_an_xlsx_round_trip() {
    let mut wb = workbook_from(
        "test_ref_error_roundtrip.xlsx",
        &[(2, 0, "3"), (0, 2, "=A3"), (1, 2, "=A3+1")],
        3,
        3,
    );
    wb.evaluate().unwrap();
    wb.delete_row(0, 2).unwrap();

    let out = std::env::temp_dir().join("test_ref_error_roundtrip_out.xlsx");
    wb.save_file(out.to_str().unwrap()).unwrap();
    let mut reloaded = WorkbookManager::load_file(out.to_str().unwrap()).unwrap();
    reloaded.evaluate().unwrap();
    let _ = fs::remove_file(&out);

    assert_eq!(cell_src(&reloaded, 0, 0, 2), "=#REF!");
    assert_eq!(cell_value(&reloaded, 0, 0, 2), "Error: #REF!");
    assert_eq!(cell_value(&reloaded, 0, 1, 2), "Error: #REF!");
}

#[test]
fn test_column_edits_shift_references_including_whole_column_ones() {
    let mut wb = workbook_from(
        "test_col_shift.xlsx",
        &[
            (0, 0, "1"),
            (0, 1, "2"),
            (0, 2, "3"),
            (0, 4, "=C1"),
            (1, 4, "=SUM(A1:C1)"),
            (2, 4, "=SUM(B:B)"),
        ],
        3,
        5,
    );
    wb.evaluate().unwrap();

    wb.insert_col(0, 1).unwrap();
    assert_eq!(cell_src(&wb, 0, 0, 5), "=D1");
    assert_eq!(cell_src(&wb, 0, 1, 5), "=SUM(A1:D1)");
    assert_eq!(cell_src(&wb, 0, 2, 5), "=SUM(C:C)");
    assert_eq!(cell_value(&wb, 0, 2, 5), "2");
}

#[test]
fn test_delete_column_breaks_the_references_that_named_it() {
    let mut wb = workbook_from(
        "test_col_delete.xlsx",
        &[
            (0, 0, "1"),
            (0, 1, "2"),
            (0, 2, "3"),
            (0, 4, "=B1"),
            (1, 4, "=SUM(A1:C1)"),
            (2, 4, "=SUM(B:B)"),
        ],
        3,
        5,
    );
    wb.evaluate().unwrap();

    wb.delete_col(0, 1).unwrap();
    assert_eq!(cell_src(&wb, 0, 0, 3), "=#REF!");
    assert_eq!(cell_src(&wb, 0, 1, 3), "=SUM(A1:B1)");
    assert_eq!(cell_src(&wb, 0, 2, 3), "=SUM(#REF!)");
    assert_eq!(cell_value(&wb, 0, 2, 3), "Error: #REF!");
}

#[test]
fn test_a_structural_edit_shifts_references_from_other_sheets_only() {
    let mut sheet1 = visi_core::core::Sheet::new(visi_core::core::SheetInit {
        id: None,
        name: Some("Sheet1".to_string()),
        rows: 6,
        cols: 1,
    });
    sheet1.set_cell_src(0, 0, "=Data!A3".to_string());
    sheet1.set_cell_src(1, 0, "=SUM(Data!A1:A3)".to_string());
    sheet1.set_cell_src(2, 0, "=SUM(Sheet1!A5:A6)".to_string());

    let mut data = visi_core::core::Sheet::new(visi_core::core::SheetInit {
        id: None,
        name: Some("Data".to_string()),
        rows: 3,
        cols: 1,
    });
    data.set_cell_src(0, 0, "10".to_string());
    data.set_cell_src(1, 0, "20".to_string());
    data.set_cell_src(2, 0, "30".to_string());

    let bytes = visi_core::export_xlsx_data(&[sheet1, data], &[], &[], None).unwrap();
    let path = std::env::temp_dir().join("test_cross_sheet_shift.xlsx");
    fs::write(&path, bytes).unwrap();
    let mut wb = WorkbookManager::load_file(path.to_str().unwrap()).unwrap();
    let _ = fs::remove_file(&path);
    wb.evaluate().unwrap();
    assert_eq!(cell_value(&wb, 0, 0, 0), "30");

    let data_idx = wb.sheets.iter().position(|s| s.name == "Data").unwrap();
    wb.insert_row(data_idx, 0).unwrap();

    assert_eq!(cell_src(&wb, 0, 0, 0), "=Data!A4");
    assert_eq!(cell_src(&wb, 0, 1, 0), "=SUM(Data!A2:A4)");
    assert_eq!(cell_src(&wb, 0, 2, 0), "=SUM(Sheet1!A5:A6)");
    assert_eq!(cell_value(&wb, 0, 0, 0), "30");
    assert_eq!(cell_value(&wb, 0, 1, 0), "60");
}

#[test]
fn test_a_table_extent_follows_a_structural_edit() {
    let mut wb = workbook_from(
        "test_table_extent_shift.xlsx",
        &[
            (0, 0, "Region"),
            (0, 1, "Amount"),
            (1, 0, "East"),
            (1, 1, "10"),
            (2, 0, "West"),
            (2, 1, "20"),
            (3, 0, "North"),
            (3, 1, "30"),
            (0, 3, "=SUM(Sales[Amount])"),
        ],
        4,
        4,
    );
    wb.add_table(None, "Sales", 0, 0, 3, 1, true, false)
        .unwrap();
    wb.evaluate().unwrap();
    assert_eq!(cell_value(&wb, 0, 0, 3), "60");

    wb.insert_row(0, 2).unwrap();
    let table = wb.sheets[0].find_table("Sales").unwrap();
    assert_eq!((table.start_row, table.end_row), (0, 4));
    assert_eq!(cell_value(&wb, 0, 0, 3), "60");

    wb.insert_col(0, 1).unwrap();
    let table = wb.sheets[0].find_table("Sales").unwrap();
    assert_eq!((table.start_col, table.end_col), (0, 2));
    assert_eq!(table.columns.len(), 3);
    assert_eq!(table.columns[0], "Region");
    assert_eq!(table.columns[2], "Amount");
    assert_eq!(cell_value(&wb, 0, 0, 4), "60");
}

#[test]
fn test_deleting_every_row_of_a_table_removes_the_table() {
    let mut wb = workbook_from(
        "test_table_fully_deleted.xlsx",
        &[(2, 0, "Region"), (2, 1, "Amount")],
        3,
        2,
    );
    wb.add_table(None, "Solo", 2, 0, 2, 1, true, false).unwrap();
    wb.delete_row(0, 2).unwrap();
    assert!(wb.sheets[0].find_table("Solo").is_none());
}

#[test]
fn test_a_pivot_source_range_and_destination_follow_a_structural_edit() {
    use visi_core::core::{PivotAggregation, PivotArea, PivotSource};

    let mut wb = workbook_from(
        "test_pivot_range_shift.xlsx",
        &[
            (0, 0, "Region"),
            (0, 1, "Amount"),
            (1, 0, "East"),
            (1, 1, "10"),
            (2, 0, "West"),
            (2, 1, "20"),
            (3, 0, "East"),
            (3, 1, "30"),
        ],
        4,
        6,
    );
    wb.evaluate().unwrap();
    wb.add_pivot_table_from_range("P1", None, 0, 0, 3, 1, None, 0, 4, true, true)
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
    wb.refresh_pivot_table("P1").unwrap();
    assert_eq!(cell_value(&wb, 0, 1, 5), "40");

    wb.insert_row(0, 0).unwrap();

    let pivot = wb.find_pivot_table("P1").unwrap();
    let PivotSource::Range {
        start_row, end_row, ..
    } = pivot.source
    else {
        panic!("expected a range source");
    };
    assert_eq!((start_row, end_row), (1, 4));
    assert_eq!(pivot.dest_row, 1);

    wb.refresh_pivot_table("P1").unwrap();
    assert_eq!(cell_value(&wb, 0, 2, 5), "40");
    assert_eq!(cell_value(&wb, 0, 3, 5), "20");
}

#[test]
fn test_a_whole_column_range_does_not_overflow_on_a_row_edit() {
    let mut wb = workbook_from(
        "test_unbounded_range_shift.xlsx",
        &[(0, 0, "1"), (0, 1, "2"), (0, 2, "3"), (0, 4, "=SUM(A:C)")],
        2,
        5,
    );
    wb.evaluate().unwrap();
    assert_eq!(cell_value(&wb, 0, 0, 4), "6");

    wb.insert_row(0, 0).unwrap();
    assert_eq!(cell_src(&wb, 0, 1, 4), "=SUM(A:C)");
    assert_eq!(cell_value(&wb, 0, 1, 4), "6");
    wb.delete_row(0, 0).unwrap();
    assert_eq!(cell_src(&wb, 0, 0, 4), "=SUM(A:C)");

    wb.insert_col(0, 0).unwrap();
    assert_eq!(cell_src(&wb, 0, 0, 5), "=SUM(B:D)");
    assert_eq!(cell_value(&wb, 0, 0, 5), "6");
}

#[test]
fn test_band_insert_moves_only_the_bands_own_columns() {
    let mut wb = workbook_from(
        "test_band_insert_moves.xlsx",
        &[(0, 0, "1"), (1, 0, "2"), (7, 0, "BELOW"), (1, 4, "BESIDE")],
        9,
        6,
    );
    wb.evaluate().unwrap();

    wb.insert_cells_shift_down(0, 4, 0, 2, 1).unwrap();

    assert_eq!(cell_value(&wb, 0, 8, 0), "BELOW");
    assert_eq!(cell_value(&wb, 0, 7, 0), "");
    assert_eq!(cell_value(&wb, 0, 1, 4), "BESIDE");
    let lengths: Vec<usize> = wb.sheets[0].columns().iter().map(|c| c.len()).collect();
    assert!(
        lengths.windows(2).all(|w| w[0] == w[1]),
        "columns desynced: {lengths:?}"
    );
}

#[test]
fn test_band_insert_shifts_formulas_only_inside_the_band() {
    let mut wb = workbook_from(
        "test_band_insert_formulas.xlsx",
        &[
            (4, 0, "5"),
            (4, 4, "50"),
            (0, 7, "=A5"),
            (1, 7, "=E5"),
            (2, 7, "=SUM(A5:A6)"),
            (3, 7, "=SUM(A5:E5)"),
            (4, 7, "=SUM(A1:A6)"),
        ],
        10,
        8,
    );
    wb.evaluate().unwrap();

    wb.insert_cells_shift_down(0, 1, 0, 2, 1).unwrap();

    assert_eq!(cell_src(&wb, 0, 0, 7), "=A6");
    assert_eq!(cell_src(&wb, 0, 1, 7), "=E5");
    assert_eq!(cell_src(&wb, 0, 2, 7), "=SUM(A6:A7)");
    assert_eq!(cell_src(&wb, 0, 3, 7), "=SUM(A5:E5)");
    assert_eq!(cell_src(&wb, 0, 4, 7), "=SUM(A1:A7)");
}

#[test]
fn test_band_delete_is_the_inverse_of_band_insert() {
    let mut wb = workbook_from(
        "test_band_delete.xlsx",
        &[(0, 0, "a"), (1, 0, "b"), (2, 0, "c"), (1, 4, "BESIDE")],
        5,
        6,
    );
    wb.evaluate().unwrap();

    wb.delete_cells_shift_up(0, 0, 0, 2, 1).unwrap();

    assert_eq!(cell_value(&wb, 0, 0, 0), "b");
    assert_eq!(cell_value(&wb, 0, 1, 0), "c");
    assert_eq!(cell_value(&wb, 0, 1, 4), "BESIDE");
    let lengths: Vec<usize> = wb.sheets[0].columns().iter().map(|c| c.len()).collect();
    assert!(
        lengths.windows(2).all(|w| w[0] == w[1]),
        "columns desynced: {lengths:?}"
    );
}

#[test]
fn test_a_band_insert_keeps_styles_with_their_cells() {
    let mut wb = workbook_from(
        "test_band_insert_styles.xlsx",
        &[(3, 0, "styled"), (3, 4, "beside")],
        6,
        6,
    );
    wb.sheets[0].update_cell_style(3, 0, |s| s.bold = Some(true));
    wb.sheets[0].update_cell_style(3, 4, |s| s.italic = Some(true));
    wb.evaluate().unwrap();

    wb.insert_cells_shift_down(0, 1, 0, 2, 1).unwrap();

    assert_eq!(cell_value(&wb, 0, 4, 0), "styled");
    assert_eq!(
        wb.sheets[0].get_cell_style(4, 0).and_then(|s| s.bold),
        Some(true)
    );
    assert!(wb.sheets[0].get_cell_style(3, 0).is_none());
    assert_eq!(
        wb.sheets[0].get_cell_style(3, 4).and_then(|s| s.italic),
        Some(true)
    );
}

#[test]
fn test_a_band_insert_grows_a_table_it_passes_through() {
    let mut wb = workbook_from(
        "test_band_insert_table.xlsx",
        &[
            (0, 0, "Region"),
            (0, 1, "Amount"),
            (1, 0, "East"),
            (1, 1, "10"),
            (2, 0, "West"),
            (2, 1, "20"),
            (0, 4, "=SUM(Sales[Amount])"),
        ],
        6,
        6,
    );
    wb.add_table(None, "Sales", 0, 0, 2, 1, true, false)
        .unwrap();
    wb.evaluate().unwrap();
    assert_eq!(cell_value(&wb, 0, 0, 4), "30");

    wb.insert_cells_shift_down(0, 2, 0, 1, 1).unwrap();
    let table = wb.sheets[0].find_table("Sales").unwrap();
    assert_eq!((table.start_row, table.end_row), (0, 3));
    assert_eq!(cell_value(&wb, 0, 0, 4), "30");
}

#[test]
fn test_a_band_insert_outside_a_tables_columns_leaves_it_alone() {
    let mut wb = workbook_from(
        "test_band_insert_other_table.xlsx",
        &[
            (0, 3, "Region"),
            (0, 4, "Amount"),
            (1, 3, "East"),
            (1, 4, "10"),
        ],
        6,
        6,
    );
    wb.add_table(None, "Side", 0, 3, 1, 4, true, false).unwrap();
    wb.evaluate().unwrap();

    wb.insert_cells_shift_down(0, 0, 0, 2, 1).unwrap();
    let table = wb.sheets[0].find_table("Side").unwrap();
    assert_eq!((table.start_row, table.end_row), (0, 1));
    assert_eq!((table.start_col, table.end_col), (3, 4));
}

#[test]
fn test_cli_set_cell_type_flag_parsing() {
    let cli = try_parse(&[
        "visi",
        "set",
        "data.xlsx",
        "--cell",
        "A1",
        "--value",
        "12345",
        "--type",
        "string",
        "-i",
    ])
    .expect("should parse set with --type string");

    let Commands::Set(set_args) = cli.command else {
        panic!("expected Commands::Set");
    };
    assert_eq!(set_args.cell, vec!["A1"]);
    assert_eq!(set_args.value, vec!["12345"]);
    assert_eq!(set_args.cell_type, Some(visi::cli::CellTypeArg::String));

    let cli_alias = try_parse(&[
        "visi",
        "set",
        "data.xlsx",
        "--cell",
        "B2",
        "--cell-type",
        "float",
        "-i",
    ])
    .expect("should parse set with --cell-type alias");

    let Commands::Set(set_args2) = cli_alias.command else {
        panic!("expected Commands::Set");
    };
    assert_eq!(set_args2.cell, vec!["B2"]);
    assert_eq!(set_args2.cell_type, Some(visi::cli::CellTypeArg::Float));
}

#[test]
fn test_workbook_set_cell_type_and_roundtrip() {
    let temp_dir = std::env::temp_dir();
    let file_path = temp_dir.join("test_cell_type_roundtrip.xlsx");
    let file_str = file_path.to_str().unwrap();

    let mut wb = WorkbookManager::new_empty().unwrap();
    wb.set_cell_with_type(
        0,
        0,
        0,
        "12345".to_string(),
        visi_core::core::CellType::String,
    );
    wb.set_cell(0, 0, 1, "12345".to_string());
    wb.set_cell_with_type(0, 0, 2, "TRUE".to_string(), visi_core::core::CellType::Bool);
    wb.set_cell(0, 0, 3, "999".to_string());
    wb.set_cell_type(0, 0, 3, visi_core::core::CellType::String);

    wb.evaluate().unwrap();

    assert_eq!(wb.get_cell_type(0, 0, 0), visi_core::core::CellType::String);
    assert!(matches!(
        wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 0)),
        visi_core::core::ResultData::String(ref s) if s == "12345"
    ));

    assert!(matches!(
        wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 1)),
        visi_core::core::ResultData::Integer(12345)
    ));

    assert_eq!(wb.get_cell_type(0, 0, 3), visi_core::core::CellType::String);
    assert!(matches!(
        wb.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 3)),
        visi_core::core::ResultData::String(ref s) if s == "999"
    ));

    wb.save_file(file_str).unwrap();

    let loaded = WorkbookManager::load_file(file_str).unwrap();
    assert_eq!(
        loaded.get_cell_type(0, 0, 0),
        visi_core::core::CellType::String
    );
    assert!(matches!(
        loaded.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 0)),
        visi_core::core::ResultData::String(ref s) if s == "12345"
    ));
    assert!(matches!(
        loaded.sheets[0].get_result_data(&visi_core::core::CellRef::new(0, 1)),
        visi_core::core::ResultData::Integer(12345) | visi_core::core::ResultData::Float(_)
    ));

    let _ = fs::remove_file(&file_path);
}

#[test]
fn test_workbook_file_infers_xlsb_output_format() {
    let suffix = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap()
        .as_nanos();
    let path = std::env::temp_dir().join(format!("visi_format_{suffix}.xlsb"));
    let mut workbook = WorkbookManager::new_empty().unwrap();
    workbook.set_cell(0, 0, 0, "5".to_string());
    workbook.set_cell(0, 0, 1, "=A1+7".to_string());
    workbook.evaluate().unwrap();
    workbook.save_file(path.to_str().unwrap()).unwrap();
    let loaded = WorkbookManager::load_file(path.to_str().unwrap()).unwrap();
    assert_eq!(
        loaded.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(0, 1))
            .to_string(),
        "12"
    );
    fs::remove_file(path).unwrap();
}

#[test]
fn test_cli_global_locale_flag_parses() {
    let cli = try_parse(&["visi", "--locale", "de-DE", "eval", "data.xlsx"])
        .expect("should parse global --locale flag");
    assert_eq!(cli.locale.as_deref(), Some("de-DE"));
}

#[test]
fn test_cli_workbook_locale_date_evaluation() {
    let mut wb = WorkbookManager::new_empty().unwrap();
    wb.set_locale(visi_core::core::Locale::de_de());
    wb.set_cell(0, 0, 0, "22.06.2026".to_string());
    wb.set_cell(0, 0, 1, "=A1+1".to_string());
    wb.evaluate().unwrap();

    assert_eq!(
        wb.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(0, 0))
            .to_string(),
        "46195"
    );
    assert_eq!(
        wb.sheets[0]
            .get_result_data(&visi_core::core::CellRef::new(0, 1))
            .to_string(),
        "46196"
    );
}

#[test]
fn test_diff_command_parses_options_and_enforces_conflicts() {
    let cli = try_parse(&[
        "visi",
        "diff",
        "before.xlsx",
        "after.xlsx",
        "--format",
        "table",
        "--styles",
        "--layout",
        "--tolerance",
        "0.001",
        "--ignore-case",
        "--ignore-whitespace",
        "--max-changes",
        "25",
        "--label-before",
        "old",
        "--label-after",
        "new",
        "--color",
        "never",
        "--exit-code",
    ])
    .expect("should parse diff command");
    let Commands::Diff(args) = cli.command else {
        panic!("expected Commands::Diff");
    };
    assert_eq!(args.files, vec!["before.xlsx", "after.xlsx"]);
    assert_eq!(args.format, Some(visi::cli::DiffFormat::Table));
    assert!(args.styles);
    assert!(args.layout);
    assert_eq!(args.tolerance, Some(0.001));
    assert!(args.ignore_case);
    assert!(args.ignore_whitespace);
    assert_eq!(args.max_changes, Some(25));
    assert_eq!(args.label_before.as_deref(), Some("old"));
    assert_eq!(args.label_after.as_deref(), Some("new"));
    assert_eq!(args.color, visi::cli::ColorChoice::Never);
    assert!(args.exit_code);
    assert!(args.eval);

    assert!(
        try_parse(&[
            "visi", "diff", "a.xlsx", "b.xlsx", "--format", "text", "--json"
        ])
        .is_err()
    );
    assert!(
        try_parse(&[
            "visi",
            "diff",
            "a.xlsx",
            "b.xlsx",
            "--values-only",
            "--formulas-only"
        ])
        .is_err()
    );
    assert!(
        try_parse(&[
            "visi",
            "diff",
            "a.xlsx",
            "b.xlsx",
            "--sheet",
            "S1",
            "--before-sheet",
            "S1",
            "--after-sheet",
            "S2"
        ])
        .is_err()
    );
    assert!(try_parse(&["visi", "diff", "a.xlsx", "b.xlsx", "--before-sheet", "S1"]).is_err());
    assert!(try_parse(&["visi", "diff", "a.xlsx", "--git", "--rev", "HEAD"]).is_err());
}

fn make_temp_dir(prefix: &str) -> std::path::PathBuf {
    let suffix = SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap()
        .as_nanos();
    let dir = std::env::temp_dir().join(format!("{prefix}_{}_{suffix}", std::process::id()));
    fs::create_dir_all(&dir).unwrap();
    dir
}

#[test]
fn test_diff_cli_formats_filters_exit_code_and_color() {
    let dir = make_temp_dir("visi_diff_cli");
    let before_path = dir.join("before.xlsx");
    let after_path = dir.join("after.xlsx");
    let after_xlsb = dir.join("after.xlsb");

    let mut wb_a = WorkbookManager::new_empty().unwrap();
    wb_a.set_cell(0, 0, 0, "10".to_string());
    wb_a.set_cell(0, 0, 1, "=A1*2".to_string());
    wb_a.set_cell(0, 1, 0, "=10+5".to_string());
    wb_a.evaluate().unwrap();
    wb_a.save_file(before_path.to_str().unwrap()).unwrap();

    let identical = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            before_path.to_str().unwrap(),
            "--exit-code",
        ])
        .output()
        .unwrap();
    assert!(identical.status.success());
    assert_eq!(
        String::from_utf8_lossy(&identical.stdout).trim(),
        "No differences found."
    );

    let quiet_identical = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "--quiet",
            "diff",
            before_path.to_str().unwrap(),
            before_path.to_str().unwrap(),
        ])
        .output()
        .unwrap();
    assert!(quiet_identical.status.success());
    assert!(quiet_identical.stdout.is_empty());

    let mut wb_b = WorkbookManager::new_empty().unwrap();
    wb_b.set_cell(0, 0, 0, "20".to_string());
    wb_b.set_cell(0, 0, 1, "=A1*2".to_string());
    wb_b.set_cell(0, 1, 0, "=7+8".to_string());
    wb_b.set_cell(0, 2, 0, "Added".to_string());
    wb_b.evaluate().unwrap();
    wb_b.save_file(after_xlsb.to_str().unwrap()).unwrap();
    wb_b.sheets[0].set_cell_style(
        0,
        0,
        visi_core::core::CellStyle {
            bold: Some(true),
            ..Default::default()
        },
    );
    wb_b.save_file(after_path.to_str().unwrap()).unwrap();

    let text_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            after_path.to_str().unwrap(),
            "--label-before",
            "v1.xlsx",
            "--label-after",
            "v2.xlsx",
            "--color",
            "never",
            "--exit-code",
        ])
        .output()
        .unwrap();
    assert_eq!(text_out.status.code(), Some(1));
    let text_stdout = String::from_utf8_lossy(&text_out.stdout);
    assert!(text_stdout.contains("--- v1.xlsx"));
    assert!(text_stdout.contains("+++ v2.xlsx"));
    assert!(text_stdout.contains("A1"));
    assert!(text_stdout.contains("B1"));
    assert!(text_stdout.contains("A2"));
    assert!(text_stdout.contains("A3"));
    assert!(!text_stdout.contains("\x1b["));

    let color_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            after_path.to_str().unwrap(),
            "--color",
            "always",
        ])
        .output()
        .unwrap();
    assert!(color_out.status.success());
    assert!(String::from_utf8_lossy(&color_out.stdout).contains("\x1b["));

    let table_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            after_path.to_str().unwrap(),
            "--format",
            "table",
            "--color",
            "never",
        ])
        .output()
        .unwrap();
    assert!(table_out.status.success());
    let table_stdout = String::from_utf8_lossy(&table_out.stdout);
    assert!(table_stdout.contains("| Cell"));
    assert!(table_stdout.contains("| A1"));

    let summary_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            after_path.to_str().unwrap(),
            "--format",
            "summary",
            "--color",
            "never",
        ])
        .output()
        .unwrap();
    assert!(summary_out.status.success());
    let summary_stdout = String::from_utf8_lossy(&summary_out.stdout);
    assert!(summary_stdout.contains("Sheets:"));
    assert!(summary_stdout.contains("Sheet1"));

    let json_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            after_path.to_str().unwrap(),
            "--json",
            "--styles",
        ])
        .output()
        .unwrap();
    assert!(json_out.status.success());
    let parsed: serde_json::Value = serde_json::from_slice(&json_out.stdout).unwrap();
    assert_eq!(parsed["has_changes"], serde_json::json!(true));
    assert_eq!(
        parsed["sheets"][0]["cells"][0]["cell"],
        serde_json::json!("A1")
    );
    assert_eq!(parsed["sheets"][0]["cells"][0]["row"], serde_json::json!(1));
    assert_eq!(
        parsed["sheets"][0]["cells"][0]["col"],
        serde_json::json!("A")
    );
    assert_eq!(
        parsed["sheets"][0]["cells"][0]["style_changed"],
        serde_json::json!(true)
    );

    let values_only_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            after_path.to_str().unwrap(),
            "--values-only",
            "--json",
        ])
        .output()
        .unwrap();
    let v_parsed: serde_json::Value = serde_json::from_slice(&values_only_out.stdout).unwrap();
    let v_cells: Vec<&str> = v_parsed["sheets"][0]["cells"]
        .as_array()
        .unwrap()
        .iter()
        .map(|c| c["cell"].as_str().unwrap())
        .collect();
    assert_eq!(v_cells, vec!["A1", "B1", "A3"]);

    let cross_fmt = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            before_path.to_str().unwrap(),
            after_xlsb.to_str().unwrap(),
            "--json",
        ])
        .output()
        .unwrap();
    assert!(cross_fmt.status.success());
    let cf_parsed: serde_json::Value = serde_json::from_slice(&cross_fmt.stdout).unwrap();
    assert_eq!(cf_parsed["has_changes"], serde_json::json!(true));

    let null_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args(["diff", "/dev/null", after_path.to_str().unwrap(), "--json"])
        .output()
        .unwrap();
    assert!(null_out.status.success());
    let null_parsed: serde_json::Value = serde_json::from_slice(&null_out.stdout).unwrap();
    assert_eq!(null_parsed["summary"]["sheets_added"], serde_json::json!(1));

    let both_stdin = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args(["diff", "-", "-"])
        .output()
        .unwrap();
    assert_eq!(both_stdin.status.code(), Some(1));

    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn test_diff_cli_stdin_and_cross_sheet_comparison() {
    let dir = make_temp_dir("visi_diff_stdin");
    let path_a = dir.join("a.xlsx");
    let path_b = dir.join("b.xlsx");

    let mut wb = WorkbookManager::new_empty().unwrap();
    wb.set_cell(0, 0, 0, "100".to_string());
    wb.add_sheet("Q2").unwrap();
    wb.set_cell(1, 0, 0, "250".to_string());
    wb.evaluate().unwrap();
    wb.save_file(path_a.to_str().unwrap()).unwrap();

    let mut wb_b = WorkbookManager::new_empty().unwrap();
    wb_b.set_cell(0, 0, 0, "999".to_string());
    wb_b.evaluate().unwrap();
    wb_b.save_file(path_b.to_str().unwrap()).unwrap();

    let pair_out = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            path_a.to_str().unwrap(),
            path_a.to_str().unwrap(),
            "--before-sheet",
            "Sheet1",
            "--after-sheet",
            "Q2",
            "--json",
        ])
        .output()
        .unwrap();
    assert!(pair_out.status.success());
    let pair_json: serde_json::Value = serde_json::from_slice(&pair_out.stdout).unwrap();
    assert_eq!(
        pair_json["sheets"][0]["name"],
        serde_json::json!("Sheet1 -> Q2")
    );
    assert_eq!(
        pair_json["sheets"][0]["cells"][0]["cell"],
        serde_json::json!("A1")
    );

    let bytes = fs::read(&path_a).unwrap();
    let mut child = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args(["diff", "-", path_b.to_str().unwrap(), "--json"])
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .spawn()
        .unwrap();
    use std::io::Write;
    child.stdin.as_mut().unwrap().write_all(&bytes).unwrap();
    let stdin_out = child.wait_with_output().unwrap();
    assert!(stdin_out.status.success());
    let stdin_json: serde_json::Value = serde_json::from_slice(&stdin_out.stdout).unwrap();
    assert_eq!(stdin_json["has_changes"], serde_json::json!(true));
    assert_eq!(
        stdin_json["sheets"][0]["cells"][0]["cell"],
        serde_json::json!("A1")
    );

    let _ = fs::remove_dir_all(&dir);
}

#[test]
fn test_diff_cli_git_external_driver_and_rev_modes() {
    if Command::new("git").arg("--version").output().is_err() {
        return;
    }

    let dir = make_temp_dir("visi_diff_git");
    let run_git_ok = |args: &[&str]| {
        let out = Command::new("git")
            .current_dir(&dir)
            .args(args)
            .output()
            .unwrap();
        assert!(
            out.status.success(),
            "git {:?} failed: {}",
            args,
            String::from_utf8_lossy(&out.stderr)
        );
    };

    run_git_ok(&["init", "-b", "main"]);
    run_git_ok(&["config", "user.email", "test@example.com"]);
    run_git_ok(&["config", "user.name", "Test User"]);

    fs::write(dir.join("README.txt"), "init\n").unwrap();
    run_git_ok(&["add", "README.txt"]);
    run_git_ok(&["commit", "-m", "initial commit without xlsx"]);

    let book = dir.join("budget.xlsx");
    let mut wb1 = WorkbookManager::new_empty().unwrap();
    wb1.set_cell(0, 0, 0, "100".to_string());
    wb1.set_cell(0, 0, 1, "=A1*2".to_string());
    wb1.evaluate().unwrap();
    wb1.save_file(book.to_str().unwrap()).unwrap();
    run_git_ok(&["add", "budget.xlsx"]);
    run_git_ok(&["commit", "-m", "add budget v1"]);

    let mut wb2 = WorkbookManager::new_empty().unwrap();
    wb2.set_cell(0, 0, 0, "150".to_string());
    wb2.set_cell(0, 0, 1, "=A1*2".to_string());
    wb2.evaluate().unwrap();
    wb2.save_file(book.to_str().unwrap()).unwrap();
    run_git_ok(&["add", "budget.xlsx"]);
    run_git_ok(&["commit", "-m", "update budget v2"]);

    let mut wb3 = WorkbookManager::new_empty().unwrap();
    wb3.set_cell(0, 0, 0, "200".to_string());
    wb3.set_cell(0, 0, 1, "=A1*2".to_string());
    wb3.evaluate().unwrap();
    wb3.save_file(book.to_str().unwrap()).unwrap();

    let rev_wt = Command::new(env!("CARGO_BIN_EXE_visi"))
        .current_dir(&dir)
        .args(["diff", "budget.xlsx", "--rev", "HEAD", "--json"])
        .output()
        .unwrap();
    assert!(
        rev_wt.status.success(),
        "stderr: {}",
        String::from_utf8_lossy(&rev_wt.stderr)
    );
    let rev_wt_json: serde_json::Value = serde_json::from_slice(&rev_wt.stdout).unwrap();
    assert_eq!(rev_wt_json["has_changes"], serde_json::json!(true));
    assert_eq!(
        rev_wt_json["sheets"][0]["cells"][0]["after"]["display"],
        serde_json::json!("200")
    );

    let rev_range = Command::new(env!("CARGO_BIN_EXE_visi"))
        .current_dir(&dir)
        .args(["diff", "budget.xlsx", "--rev", "HEAD~1..HEAD", "--json"])
        .output()
        .unwrap();
    assert!(rev_range.status.success());
    let rev_range_json: serde_json::Value = serde_json::from_slice(&rev_range.stdout).unwrap();
    assert_eq!(
        rev_range_json["sheets"][0]["cells"][0]["before"]["display"],
        serde_json::json!("100")
    );
    assert_eq!(
        rev_range_json["sheets"][0]["cells"][0]["after"]["display"],
        serde_json::json!("150")
    );

    let rev_added = Command::new(env!("CARGO_BIN_EXE_visi"))
        .current_dir(&dir)
        .args(["diff", "budget.xlsx", "--rev", "HEAD~2..HEAD~1", "--json"])
        .output()
        .unwrap();
    assert!(rev_added.status.success());
    let rev_added_json: serde_json::Value = serde_json::from_slice(&rev_added.stdout).unwrap();
    assert_eq!(
        rev_added_json["summary"]["sheets_added"],
        serde_json::json!(1)
    );

    let bad_rev = Command::new(env!("CARGO_BIN_EXE_visi"))
        .current_dir(&dir)
        .args(["diff", "budget.xlsx", "--rev", "nonexistent-rev-xyz"])
        .output()
        .unwrap();
    assert_eq!(bad_rev.status.code(), Some(1));

    let driver_7arg = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            "--git",
            "--color",
            "never",
            "budget.xlsx",
            "/dev/null",
            "0000000",
            "000000",
            book.to_str().unwrap(),
            "1111111",
            "100644",
        ])
        .output()
        .unwrap();
    assert!(driver_7arg.status.success());
    let driver_stdout = String::from_utf8_lossy(&driver_7arg.stdout);
    assert!(driver_stdout.contains("--- /dev/null"));
    assert!(driver_stdout.contains("+++ b/budget.xlsx"));
    assert!(driver_stdout.contains("added"));

    let driver_rename = Command::new(env!("CARGO_BIN_EXE_visi"))
        .args([
            "diff",
            "--git",
            "--color",
            "never",
            "old.xlsx",
            book.to_str().unwrap(),
            "1111111",
            "100644",
            book.to_str().unwrap(),
            "2222222",
            "100644",
            "new.xlsx",
            "similarity index 100%",
        ])
        .output()
        .unwrap();
    assert!(driver_rename.status.success());

    fs::write(dir.join(".gitattributes"), "*.xlsx diff=visi\n").unwrap();
    let visi_bin = env!("CARGO_BIN_EXE_visi");
    let git_diff_cmd = format!("\"{visi_bin}\" diff --git --color never");
    let real_git = Command::new("git")
        .current_dir(&dir)
        .args([
            "-c",
            &format!("diff.visi.command={git_diff_cmd}"),
            "diff",
            "HEAD",
            "--",
            "budget.xlsx",
        ])
        .output()
        .unwrap();
    assert!(
        real_git.status.success(),
        "real git diff failed: {}",
        String::from_utf8_lossy(&real_git.stderr)
    );
    let real_git_stdout = String::from_utf8_lossy(&real_git.stdout);
    assert!(real_git_stdout.contains("--- a/budget.xlsx"));
    assert!(real_git_stdout.contains("+++ b/budget.xlsx"));
    assert!(real_git_stdout.contains("A1"));
    assert!(real_git_stdout.contains("150 -> 200"));

    let _ = fs::remove_dir_all(&dir);
}
