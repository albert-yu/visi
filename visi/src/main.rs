use serde_json::json;
use std::io::IsTerminal;
use visi::cli::{
    CellTypeArg, ChartArgs, ChartSubcommands, ChartTypeArg, CheckArgs, Cli, ColArgs,
    ColSubcommands, Commands, DiffArgs, DiffFormat, EvalArgs, ExportArgs, ExportFormat, ImportArgs,
    InfoArgs, MacroArgs, MacroCheckArgs, MacroRunArgs, MacroSubcommands, OutputFormat, PivotAggArg,
    PivotAreaArg, PivotArgs, PivotSubcommands, ReadArgs, RowArgs, RowSubcommands, SetArgs,
    SheetArgs, SheetSubcommands, StyleArgs, StyleCellArgs, StyleSubcommands, StyleTableArgs,
    TableArgs, TableSubcommands, VbaModuleKindArg,
};
use visi::diff::{render_diff, resolve_color, resolve_diff_inputs};
use visi::engine::{WorkbookFile, WorkbookManager};
use visi::format::{get_cell_display_val, render_grid};
use visi::utils::{
    EXIT_DIFF_FOUND, EXIT_ENGINE_ERROR, EXIT_IO_ERROR, EXIT_USAGE_ERROR, col_idx_to_letters,
    col_letters_to_idx, exit_with_error, parse_cell_ref, parse_range_ref, parse_row_spec,
};
use visi_core::core::chart::ChartType;
use visi_core::core::typecheck::{FormulaDiagnosticKind, FormulaDiagnosticSeverity, check_formula};
use visi_core::core::{Context, PivotAggregation, PivotArea, VbaModuleKind, value_field_labels};

fn resolve_locale(cli_locale: Option<&str>) -> Option<visi_core::core::Locale> {
    if let Some(loc_str) = cli_locale {
        let loc = visi_core::core::Locale::from_code(loc_str).unwrap_or_else(|| {
            exit_with_error(format!("Unrecognized locale '{loc_str}'"), EXIT_USAGE_ERROR);
        });
        return Some(loc);
    }
    for var in ["VISI_LOCALE", "LC_ALL", "LC_TIME", "LANG"] {
        if let Ok(val) = std::env::var(var)
            && let Some(loc) = visi_core::core::Locale::from_code(&val)
        {
            return Some(loc);
        }
    }
    None
}

fn main() {
    let cli = Cli::parse();
    let quiet = cli.quiet;
    let locale = resolve_locale(cli.locale.as_deref());

    match cli.command {
        Commands::Info(args) => handle_info(args),
        Commands::Read(args) => handle_read(args, locale),
        Commands::Set(args) => handle_set(args, quiet, locale),
        Commands::Eval(args) => handle_eval(args, quiet, locale),
        Commands::Check(args) => handle_check(args, quiet, locale),
        Commands::Sheet(args) => handle_sheet(args, quiet),
        Commands::Row(args) => handle_row(args, quiet),
        Commands::Col(args) => handle_col(args, quiet),
        Commands::Chart(args) => handle_chart(args, quiet),
        Commands::Table(args) => handle_table(args, quiet),
        Commands::Pivot(args) => handle_pivot(args, quiet),
        Commands::Macro(args) => handle_macro(args, quiet),
        Commands::Style(args) => handle_style(args, quiet),
        Commands::Import(args) => handle_import(args, quiet, locale),
        Commands::Export(args) => handle_export(args),
        Commands::Diff(args) => handle_diff(args, quiet, locale),
    }
}

fn resolve_output_path(output: Option<String>, in_place: bool, input_file: &str) -> String {
    if in_place {
        if input_file == "-" {
            exit_with_error(
                "Cannot use --in-place (-i) when reading from stdin (-)",
                EXIT_USAGE_ERROR,
            );
        }
        input_file.to_string()
    } else if let Some(out) = output {
        out
    } else {
        exit_with_error(
            "Must specify output path with --output <PATH> or use --in-place (-i) to save changes",
            EXIT_USAGE_ERROR,
        );
    }
}

fn handle_info(args: InfoArgs) {
    let wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });

    let summary = wb.get_summary(&args.file);

    if args.json {
        let val = json!({
            "file": summary.file_name,
            "sheets_count": summary.sheet_count,
            "charts_count": summary.chart_count,
            "sheets": summary.sheets.iter().map(|s| json!({
                "name": s.name,
                "rows": s.row_count,
                "cols": s.col_count,
                "formulas": s.formula_count
            })).collect::<Vec<_>>()
        });
        println!("{}", serde_json::to_string_pretty(&val).unwrap());
    } else {
        println!("Workbook: {}", summary.file_name);
        println!("Sheets: {}", summary.sheet_count);
        println!("Charts: {}", summary.chart_count);
        println!();
        println!(
            "{:<20} {:<12} {:<10}",
            "Sheet Name", "Dimensions", "Formulas"
        );
        println!("{}", "-".repeat(45));
        for sheet in &summary.sheets {
            let dims = format!("{}x{}", sheet.row_count, sheet.col_count);
            println!(
                "{:<20} {:<12} {:<10}",
                sheet.name, dims, sheet.formula_count
            );
        }
    }
}

fn handle_read(args: ReadArgs, locale: Option<visi_core::core::Locale>) {
    let mut wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });
    if let Some(loc) = locale {
        wb.set_locale(loc);
    }

    if args.eval {
        wb.evaluate().unwrap_or_else(|e| {
            exit_with_error(
                format!("Formula evaluation failed: {}", e),
                EXIT_ENGINE_ERROR,
            );
        });
    }

    let mut sheet_name_opt = args.sheet.clone();
    let mut target_cell = None;
    let mut target_range = None;

    if let Some(ref c_str) = args.cell {
        let (s_name, row, col) = parse_cell_ref(c_str).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });
        if s_name.is_some() {
            sheet_name_opt = s_name;
        }
        target_cell = Some((row, col));
    } else if let Some(ref r_str) = args.range {
        let (s_name, s_row, s_col, e_row, e_col) = parse_range_ref(r_str).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });
        if s_name.is_some() {
            sheet_name_opt = s_name;
        }
        target_range = Some((s_row, s_col, e_row, e_col));
    }

    let sheet_idx = wb
        .find_sheet_index(sheet_name_opt.as_deref())
        .unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });

    let sheet = &wb.sheets[sheet_idx];

    if let Some((row, col)) = target_cell {
        let val_str = get_cell_display_val(sheet, row, col, args.raw);
        if args.format == OutputFormat::Json {
            let raw_src = sheet
                .get_src(&visi_core::core::CellRef::new(row, col))
                .cloned()
                .unwrap_or_default();
            let cell_type = sheet.get_cell_type(&visi_core::core::CellRef::new(row, col));
            let type_str = cell_type.as_str();
            let json_out = json!({
                "sheet": sheet.name,
                "cell": format!("{}{}", col_idx_to_letters(col), row + 1),
                "row": row + 1,
                "col": col_idx_to_letters(col),
                "value": val_str,
                "type": type_str,
                "formula": if raw_src.starts_with('=') { Some(raw_src) } else { None }
            });
            println!("{}", serde_json::to_string_pretty(&json_out).unwrap());
        } else {
            println!("{}", val_str);
        }
        return;
    }

    let (min_row, min_col, max_row, max_col) = match target_range {
        Some(range) => range,
        None => (
            0,
            0,
            sheet.row_count().saturating_sub(1),
            sheet.col_count().saturating_sub(1),
        ),
    };

    let rendered = render_grid(
        sheet,
        min_row,
        min_col,
        max_row,
        max_col,
        args.raw,
        args.headers,
        args.format,
    );
    print!("{}", rendered);
}

fn cell_type_arg_to_cell_type(arg: CellTypeArg) -> visi_core::core::CellType {
    match arg {
        CellTypeArg::Empty => visi_core::core::CellType::Empty,
        CellTypeArg::Int => visi_core::core::CellType::Int,
        CellTypeArg::Float => visi_core::core::CellType::Float,
        CellTypeArg::String => visi_core::core::CellType::String,
        CellTypeArg::Bool => visi_core::core::CellType::Bool,
        CellTypeArg::DateTime => visi_core::core::CellType::DateTime,
        CellTypeArg::DateTimeIso => visi_core::core::CellType::DateTimeIso,
        CellTypeArg::DurationIso => visi_core::core::CellType::DurationIso,
        CellTypeArg::Error => visi_core::core::CellType::Error,
    }
}

fn handle_set(args: SetArgs, quiet: bool, locale: Option<visi_core::core::Locale>) {
    let mut wb = WorkbookManager::load_file_or_create(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });
    if let Some(loc) = locale {
        wb.set_locale(loc);
    }

    let default_sheet_idx = wb
        .find_sheet_index(args.sheet.as_deref())
        .unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });

    let mut updates: Vec<(usize, usize, usize, String)> = Vec::new();

    for (cell_str, val_str) in args.cell.iter().zip(args.value.iter()) {
        let (s_name, row, col) = parse_cell_ref(cell_str).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });
        let sheet_idx = match s_name {
            Some(name) => wb.find_sheet_index(Some(&name)).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            }),
            None => default_sheet_idx,
        };
        updates.push((sheet_idx, row, col, val_str.clone()));
    }

    for pair in &args.set_pairs {
        let parts: Vec<&str> = pair.splitn(2, '=').collect();
        if parts.len() != 2 {
            exit_with_error(
                format!(
                    "Invalid --set pair '{}', expected format CELL=VALUE (e.g. A1=100)",
                    pair
                ),
                EXIT_USAGE_ERROR,
            );
        }
        let cell_str = parts[0];
        let val_str = parts[1];

        let (s_name, row, col) = parse_cell_ref(cell_str).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });
        let sheet_idx = match s_name {
            Some(name) => wb.find_sheet_index(Some(&name)).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            }),
            None => default_sheet_idx,
        };
        updates.push((sheet_idx, row, col, val_str.to_string()));
    }

    let mut type_only_cells: Vec<(usize, usize, usize)> = Vec::new();
    if args.value.len() < args.cell.len() {
        for cell_str in &args.cell[args.value.len()..] {
            let (s_name, row, col) = parse_cell_ref(cell_str).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
            let sheet_idx = match s_name {
                Some(name) => wb.find_sheet_index(Some(&name)).unwrap_or_else(|e| {
                    exit_with_error(e, EXIT_USAGE_ERROR);
                }),
                None => default_sheet_idx,
            };
            type_only_cells.push((sheet_idx, row, col));
        }
    }

    let style = visi_core::core::CellStyle {
        font_color: args.font_color,
        bg_color: args.bg_color,
        bold: if args.bold { Some(true) } else { None },
        italic: if args.italic { Some(true) } else { None },
        underline: if args.underline { Some(true) } else { None },
        font_family: args.font_family,
        font_size: args.font_size,
        num_format: args.num_format,
        ..Default::default()
    };

    if updates.is_empty() && type_only_cells.is_empty() {
        exit_with_error(
            "Must specify cell assignment using --cell <CELL> --value <VALUE> or --set <CELL=VALUE>",
            EXIT_USAGE_ERROR,
        );
    }

    if updates.is_empty() && args.cell_type.is_none() && style.is_empty() {
        exit_with_error(
            "Must specify --value, --set, --type, or formatting options for specified cell(s)",
            EXIT_USAGE_ERROR,
        );
    }

    let explicit_type = args.cell_type.map(cell_type_arg_to_cell_type);

    for (s_idx, row, col, val) in &updates {
        if let Some(ct) = explicit_type {
            wb.set_cell_with_type(*s_idx, *row, *col, val.clone(), ct);
        } else {
            wb.set_cell(*s_idx, *row, *col, val.clone());
        }
    }

    if let Some(ct) = explicit_type {
        for (s_idx, row, col) in &type_only_cells {
            wb.set_cell_type(*s_idx, *row, *col, ct);
        }
    }

    if !style.is_empty() {
        for (s_idx, row, col, _) in &updates {
            wb.sheets[*s_idx].update_cell_style(*row, *col, |s| s.merge(&style));
        }
        for (s_idx, row, col) in &type_only_cells {
            wb.sheets[*s_idx].update_cell_style(*row, *col, |s| s.merge(&style));
        }
    }

    if args.eval {
        wb.evaluate().unwrap_or_else(|e| {
            exit_with_error(
                format!("Formula evaluation failed: {}", e),
                EXIT_ENGINE_ERROR,
            );
        });
    }

    let save_path = resolve_output_path(args.output, args.in_place, &args.file);
    wb.save_file(&save_path).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });

    let total_updated = updates.len() + type_only_cells.len();
    if !quiet {
        eprintln!(
            "Successfully updated {} cell(s) and saved to '{}'.",
            total_updated, save_path
        );
    }
}

fn build_workbook_context(wb: &WorkbookManager) -> Context<'_> {
    let mut context = Context::new();
    for sheet in &wb.sheets {
        context.add_table(sheet.name.clone(), sheet);
    }
    context.pivot_tables = &wb.pivot_tables;
    context.sheet_order = wb.sheets.iter().map(|sheet| sheet.name.clone()).collect();
    context
}

fn formula_diagnostic_severity_str(severity: &FormulaDiagnosticSeverity) -> &'static str {
    match severity {
        FormulaDiagnosticSeverity::Error => "error",
        FormulaDiagnosticSeverity::Warning => "warning",
    }
}

fn formula_diagnostic_kind_str(kind: &FormulaDiagnosticKind) -> &'static str {
    match kind {
        FormulaDiagnosticKind::Syntax => "syntax",
        FormulaDiagnosticKind::Reference => "reference",
        FormulaDiagnosticKind::Function => "function",
        FormulaDiagnosticKind::Type => "type",
    }
}

fn format_circular_dependencies(cycles: &[Vec<String>]) -> String {
    let mut msg = if cycles.len() == 1 {
        "Circular dependency detected".to_string()
    } else {
        format!("Circular dependencies detected: {} groups", cycles.len())
    };

    for cycle in cycles {
        if cycle.is_empty() {
            continue;
        }
        msg.push_str("\n  ");
        msg.push_str(&cycle.join(", "));
    }

    msg
}

fn handle_check(args: CheckArgs, quiet: bool, locale: Option<visi_core::core::Locale>) {
    let mut wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });
    if let Some(loc) = locale {
        wb.set_locale(loc);
    }

    if args.eval {
        wb.evaluate().unwrap_or_else(|e| {
            exit_with_error(
                format!("Formula evaluation failed: {}", e),
                EXIT_ENGINE_ERROR,
            );
        });
    }

    let mut sheet_name_opt = args.sheet.clone();
    let mut target_cell = None;
    let mut target_range = None;

    if let Some(ref c_str) = args.cell {
        let (s_name, row, col) = parse_cell_ref(c_str).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });
        if s_name.is_some() {
            sheet_name_opt = s_name;
        }
        target_cell = Some((row, col));
    } else if let Some(ref r_str) = args.range {
        let (s_name, s_row, s_col, e_row, e_col) = parse_range_ref(r_str).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });
        if s_name.is_some() {
            sheet_name_opt = s_name;
        }
        target_range = Some((s_row, s_col, e_row, e_col));
    }

    let sheet_indices: Vec<usize> =
        if target_cell.is_some() || target_range.is_some() || sheet_name_opt.is_some() {
            vec![
                wb.find_sheet_index(sheet_name_opt.as_deref())
                    .unwrap_or_else(|e| {
                        exit_with_error(e, EXIT_USAGE_ERROR);
                    }),
            ]
        } else {
            (0..wb.sheets.len()).collect()
        };

    let context = build_workbook_context(&wb);
    let mut rendered = Vec::new();
    let mut json_diags = Vec::new();
    let mut error_count = 0usize;
    let mut warning_count = 0usize;

    for sheet_idx in sheet_indices {
        let sheet = &wb.sheets[sheet_idx];
        let (min_row, min_col, max_row, max_col) = if let Some((row, col)) = target_cell {
            (row, col, row, col)
        } else if let Some((s_row, s_col, e_row, e_col)) = target_range {
            (s_row, s_col, e_row, e_col)
        } else {
            (
                0,
                0,
                sheet.row_count().saturating_sub(1),
                sheet.col_count().saturating_sub(1),
            )
        };
        for row in min_row..=max_row.min(sheet.row_count().saturating_sub(1)) {
            for col in min_col..=max_col.min(sheet.col_count().saturating_sub(1)) {
                let cell = visi_core::core::CellRef::new(row, col);
                let src = sheet.get_src(&cell).cloned().unwrap_or_default();
                if !src.starts_with('=') {
                    continue;
                }
                let diagnostics = check_formula(&src, sheet, Some(&context), Some(row), Some(col));
                for diagnostic in diagnostics {
                    let severity = formula_diagnostic_severity_str(&diagnostic.severity);
                    let kind = formula_diagnostic_kind_str(&diagnostic.kind);
                    match diagnostic.severity {
                        FormulaDiagnosticSeverity::Error => error_count += 1,
                        FormulaDiagnosticSeverity::Warning => warning_count += 1,
                    }
                    let cell_label = format!("{}{}", col_idx_to_letters(col), row + 1);
                    rendered.push(format!(
                        "{}!{}: {}[{}]: {}",
                        sheet.name, cell_label, severity, kind, diagnostic.message
                    ));
                    json_diags.push(json!({
                        "sheet": sheet.name,
                        "cell": cell_label,
                        "row": row + 1,
                        "col": col_idx_to_letters(col),
                        "severity": severity,
                        "kind": kind,
                        "message": diagnostic.message,
                        "formula": src,
                    }));
                }
            }
        }
    }

    if args.json {
        println!(
            "{}",
            serde_json::to_string_pretty(&json!({
                "error_count": error_count,
                "warning_count": warning_count,
                "diagnostics": json_diags,
            }))
            .unwrap()
        );
    } else if rendered.is_empty() {
        if !quiet {
            println!("No formula type diagnostics found.");
        }
    } else {
        for line in rendered {
            println!("{}", line);
        }
    }

    if error_count > 0 {
        std::process::exit(EXIT_ENGINE_ERROR);
    }
}

fn handle_eval(args: EvalArgs, quiet: bool, locale: Option<visi_core::core::Locale>) {
    let mut wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });
    if let Some(loc) = locale {
        wb.set_locale(loc);
    }

    if args.enable_macros && args.no_macros {
        exit_with_error(
            "Cannot specify both --enable-macros and --no-macros",
            EXIT_USAGE_ERROR,
        );
    }

    if args.detect_cycles {
        let cycles = wb.detect_circular_references();
        if !cycles.is_empty() {
            exit_with_error(format_circular_dependencies(&cycles), EXIT_ENGINE_ERROR);
        }
    }

    let mut run_macros = args.enable_macros;
    if !args.enable_macros && !args.no_macros {
        let udfs = wb.referenced_vba_udfs();
        if !udfs.is_empty() {
            let names = udfs.join(", ");
            if std::io::stdin().is_terminal() && std::io::stderr().is_terminal() && !quiet {
                eprint!(
                    "Workbook calls VBA UDF(s) ({names}). Enable macro execution for this run? [y/N] "
                );
                let _ = std::io::Write::flush(&mut std::io::stderr());
                let mut answer = String::new();
                if std::io::stdin().read_line(&mut answer).is_ok() {
                    let trimmed = answer.trim();
                    if trimmed.eq_ignore_ascii_case("y") || trimmed.eq_ignore_ascii_case("yes") {
                        run_macros = true;
                    }
                }
            } else if !quiet {
                eprintln!(
                    "Note: Workbook calls VBA UDF(s) ({names}); pass --enable-macros to evaluate them."
                );
            }
        }
    }

    let eval_res = if run_macros {
        wb.evaluate_with_macros()
    } else {
        wb.evaluate()
    };
    eval_res.unwrap_or_else(|e| {
        exit_with_error(
            format!("Formula evaluation failed: {}", e),
            EXIT_ENGINE_ERROR,
        );
    });

    if args.print {
        let sheet_idx = wb
            .find_sheet_index(args.sheet.as_deref())
            .unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
        let sheet = &wb.sheets[sheet_idx];
        let rendered = render_grid(
            sheet,
            0,
            0,
            sheet.row_count().saturating_sub(1),
            sheet.col_count().saturating_sub(1),
            false,
            false,
            args.format,
        );
        print!("{}", rendered);
    }

    if args.in_place || args.output.is_some() {
        let save_path = resolve_output_path(args.output, args.in_place, &args.file);
        wb.save_file(&save_path).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_IO_ERROR);
        });
        if !quiet {
            eprintln!(
                "Successfully evaluated workbook and saved to '{}'.",
                save_path
            );
        }
    } else if !args.print {
        exit_with_error(
            "Must specify --output <PATH>, --in-place (-i), or --print (-p)",
            EXIT_USAGE_ERROR,
        );
    }
}

fn handle_sheet(args: SheetArgs, quiet: bool) {
    match args.command {
        SheetSubcommands::List(list_args) => {
            let wb = WorkbookManager::load_file(&list_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            let summary = wb.get_summary(&list_args.file);
            if list_args.json {
                let json_val = json!(
                    summary
                        .sheets
                        .iter()
                        .map(|s| json!({
                            "name": s.name,
                            "rows": s.row_count,
                            "cols": s.col_count,
                            "formulas": s.formula_count
                        }))
                        .collect::<Vec<_>>()
                );
                println!("{}", serde_json::to_string_pretty(&json_val).unwrap());
            } else {
                for s in &summary.sheets {
                    println!(
                        "{}\t{}x{}\t{} formulas",
                        s.name, s.row_count, s.col_count, s.formula_count
                    );
                }
            }
        }
        SheetSubcommands::Add(add_args) => {
            let mut wb = WorkbookManager::load_file(&add_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            wb.add_sheet(&add_args.name).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
            let save_path = resolve_output_path(add_args.output, add_args.in_place, &add_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Added sheet '{}' and saved to '{}'.",
                    add_args.name, save_path
                );
            }
        }
        SheetSubcommands::Delete(del_args) => {
            let mut wb = WorkbookManager::load_file(&del_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            wb.delete_sheet(&del_args.name).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
            let save_path = resolve_output_path(del_args.output, del_args.in_place, &del_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Deleted sheet '{}' and saved to '{}'.",
                    del_args.name, save_path
                );
            }
        }
        SheetSubcommands::Rename(ren_args) => {
            let mut wb = WorkbookManager::load_file(&ren_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            wb.rename_sheet(&ren_args.old, &ren_args.new)
                .unwrap_or_else(|e| {
                    exit_with_error(e, EXIT_USAGE_ERROR);
                });
            let save_path = resolve_output_path(ren_args.output, ren_args.in_place, &ren_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Renamed sheet '{}' -> '{}' and saved to '{}'.",
                    ren_args.old, ren_args.new, save_path
                );
            }
        }
    }
}

fn resolve_row_arg(index: Option<usize>, label: Option<usize>) -> (usize, String) {
    match (index, label) {
        (Some(index), None) => (index, format!("index {index}")),
        (None, Some(label)) => {
            let row_idx = parse_row_spec(&label.to_string()).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
            (row_idx, format!("label {label}"))
        }
        _ => exit_with_error(
            "Specify exactly one of --index or --label",
            EXIT_USAGE_ERROR,
        ),
    }
}

fn resolve_col_arg(index: Option<usize>, label: Option<String>) -> (usize, String) {
    match (index, label) {
        (Some(index), None) => (index, format!("index {index}")),
        (None, Some(label)) => {
            let col_idx = col_letters_to_idx(&label).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
            (col_idx, format!("label {label}"))
        }
        _ => exit_with_error(
            "Specify exactly one of --index or --label",
            EXIT_USAGE_ERROR,
        ),
    }
}

fn handle_row(args: RowArgs, quiet: bool) {
    match args.command {
        RowSubcommands::Insert(row_args) => {
            let mut wb = WorkbookManager::load_file(&row_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            let sheet_idx = wb
                .find_sheet_index(row_args.sheet.as_deref())
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let (row_idx, position) = resolve_row_arg(row_args.index, row_args.label);

            wb.insert_row(sheet_idx, row_idx).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_ENGINE_ERROR);
            });

            let save_path = resolve_output_path(row_args.output, row_args.in_place, &row_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!("Inserted row at {position} and saved to '{save_path}'.");
            }
        }
        RowSubcommands::Delete(row_args) => {
            let mut wb = WorkbookManager::load_file(&row_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            let sheet_idx = wb
                .find_sheet_index(row_args.sheet.as_deref())
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let (row_idx, position) = resolve_row_arg(row_args.index, row_args.label);

            wb.delete_row(sheet_idx, row_idx).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_ENGINE_ERROR);
            });

            let save_path = resolve_output_path(row_args.output, row_args.in_place, &row_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!("Deleted row at {position} and saved to '{save_path}'.");
            }
        }
    }
}

fn handle_col(args: ColArgs, quiet: bool) {
    match args.command {
        ColSubcommands::Insert(col_args) => {
            let mut wb = WorkbookManager::load_file(&col_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            let sheet_idx = wb
                .find_sheet_index(col_args.sheet.as_deref())
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let (col_idx, position) = resolve_col_arg(col_args.index, col_args.label);

            wb.insert_col(sheet_idx, col_idx).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_ENGINE_ERROR);
            });

            let save_path = resolve_output_path(col_args.output, col_args.in_place, &col_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!("Inserted column at {position} and saved to '{save_path}'.");
            }
        }
        ColSubcommands::Delete(col_args) => {
            let mut wb = WorkbookManager::load_file(&col_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            let sheet_idx = wb
                .find_sheet_index(col_args.sheet.as_deref())
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let (col_idx, position) = resolve_col_arg(col_args.index, col_args.label);

            wb.delete_col(sheet_idx, col_idx).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_ENGINE_ERROR);
            });

            let save_path = resolve_output_path(col_args.output, col_args.in_place, &col_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!("Deleted column at {position} and saved to '{save_path}'.");
            }
        }
    }
}

fn handle_chart(args: ChartArgs, quiet: bool) {
    match args.command {
        ChartSubcommands::List(list_args) => {
            let wb = WorkbookManager::load_file(&list_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            if list_args.json {
                let json_charts = json!(
                    wb.charts
                        .iter()
                        .map(|c| json!({
                            "id": c.id,
                            "name": c.name,
                            "type": format!("{:?}", c.chart_type),
                            "data_range": c.data_range,
                            "title": c.title,
                            "anchor": format!(
                                "{}{}",
                                col_idx_to_letters(c.anchor_col),
                                c.anchor_row + 1
                            )
                        }))
                        .collect::<Vec<_>>()
                );
                println!("{}", serde_json::to_string_pretty(&json_charts).unwrap());
            } else {
                if wb.charts.is_empty() {
                    println!("No charts found in workbook.");
                    return;
                }
                println!(
                    "{:<12} {:<15} {:<10} {:<20} {:<20} {:<8}",
                    "ID", "Name", "Type", "Range", "Title", "Anchor"
                );
                println!("{}", "-".repeat(85));
                for c in &wb.charts {
                    let title = c.title.as_deref().unwrap_or("-");
                    let anchor =
                        format!("{}{}", col_idx_to_letters(c.anchor_col), c.anchor_row + 1);
                    println!(
                        "{:<12} {:<15} {:<10?} {:<20} {:<20} {:<8}",
                        c.id, c.name, c.chart_type, c.data_range, title, anchor
                    );
                }
            }
        }
        ChartSubcommands::Add(add_args) => {
            let mut wb = WorkbookManager::load_file(&add_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let sheet_name = match add_args.sheet {
                Some(name) => name,
                None => {
                    let s_idx = wb
                        .find_sheet_index(None)
                        .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
                    wb.sheets[s_idx].name.clone()
                }
            };

            let c_type = chart_type_arg_to_chart_type(add_args.chart_type);
            let anchor = add_args
                .anchor
                .as_deref()
                .map(parse_chart_anchor)
                .transpose()
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let chart_id = wb
                .add_chart(&sheet_name, c_type, add_args.range, add_args.title, anchor)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path = resolve_output_path(add_args.output, add_args.in_place, &add_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Added chart (ID {}) and saved to '{}'.",
                    chart_id, save_path
                );
            }
        }
        ChartSubcommands::Edit(edit_args) => {
            let mut wb = WorkbookManager::load_file(&edit_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let title = if edit_args.clear_title {
                Some(None)
            } else {
                edit_args.title.map(Some)
            };
            let xlabel = if edit_args.clear_xlabel {
                Some(None)
            } else {
                edit_args.xlabel.map(Some)
            };
            let ylabel = if edit_args.clear_ylabel {
                Some(None)
            } else {
                edit_args.ylabel.map(Some)
            };
            let show_legend = if edit_args.show_legend {
                Some(true)
            } else if edit_args.hide_legend {
                Some(false)
            } else {
                None
            };
            let chart_type = edit_args.chart_type.map(chart_type_arg_to_chart_type);
            let anchor = edit_args
                .anchor
                .as_deref()
                .map(parse_chart_anchor)
                .transpose()
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            if edit_args.name.is_none()
                && chart_type.is_none()
                && edit_args.range.is_none()
                && title.is_none()
                && xlabel.is_none()
                && ylabel.is_none()
                && show_legend.is_none()
                && anchor.is_none()
            {
                exit_with_error(
                    "Must specify at least one field to edit (--name, --chart-type, --range, --title/--clear-title, --xlabel/--clear-xlabel, --ylabel/--clear-ylabel, --show-legend/--hide-legend, --anchor)",
                    EXIT_USAGE_ERROR,
                );
            }

            wb.edit_chart(
                edit_args.id,
                edit_args.name,
                chart_type,
                edit_args.range,
                title,
                xlabel,
                ylabel,
                show_legend,
                anchor,
            )
            .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let save_path =
                resolve_output_path(edit_args.output, edit_args.in_place, &edit_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Edited chart ID {} and saved to '{}'.",
                    edit_args.id, save_path
                );
            }
        }
        ChartSubcommands::Delete(del_args) => {
            let mut wb = WorkbookManager::load_file(&del_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            wb.delete_chart(del_args.id).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });

            let save_path = resolve_output_path(del_args.output, del_args.in_place, &del_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Deleted chart ID {} and saved to '{}'.",
                    del_args.id, save_path
                );
            }
        }
    }
}

fn resolve_table_column_index(
    table: &visi_core::core::ExcelTable,
    spec: &str,
) -> Result<usize, String> {
    let trimmed = spec.trim();
    if let Ok(n) = trimmed.parse::<usize>() {
        if n == 0 || n > table.columns.len() {
            return Err(format!(
                "Column index {} out of bounds (table '{}' has {} columns)",
                n,
                table.name,
                table.columns.len()
            ));
        }
        return Ok(n - 1);
    }
    table.local_column_index(trimmed).ok_or_else(|| {
        format!(
            "Column '{}' not found in table '{}' (columns: {})",
            spec,
            table.name,
            table.columns.join(", ")
        )
    })
}

fn handle_table(args: TableArgs, quiet: bool) {
    match args.command {
        TableSubcommands::List(list_args) => {
            let wb = WorkbookManager::load_file(&list_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            let tables = wb.list_tables();

            if list_args.json {
                let json_tables = json!(
                    tables
                        .iter()
                        .map(|(sheet_name, t)| json!({
                            "name": t.name,
                            "sheet": sheet_name,
                            "range": format!(
                                "{}{}:{}{}",
                                col_idx_to_letters(t.start_col), t.start_row + 1,
                                col_idx_to_letters(t.end_col), t.end_row + 1
                            ),
                            "columns": t.columns,
                            "has_header_row": t.has_header_row,
                            "has_totals_row": t.has_totals_row
                        }))
                        .collect::<Vec<_>>()
                );
                println!("{}", serde_json::to_string_pretty(&json_tables).unwrap());
            } else {
                if tables.is_empty() {
                    println!("No tables found in workbook.");
                    return;
                }
                println!(
                    "{:<15} {:<15} {:<12} {:<8} {:<8} Columns",
                    "Name", "Sheet", "Range", "Header", "Totals"
                );
                println!("{}", "-".repeat(90));
                for (sheet_name, t) in &tables {
                    let range = format!(
                        "{}{}:{}{}",
                        col_idx_to_letters(t.start_col),
                        t.start_row + 1,
                        col_idx_to_letters(t.end_col),
                        t.end_row + 1
                    );
                    println!(
                        "{:<15} {:<15} {:<12} {:<8} {:<8} {}",
                        t.name,
                        sheet_name,
                        range,
                        t.has_header_row,
                        t.has_totals_row,
                        t.columns.join(", ")
                    );
                }
            }
        }
        TableSubcommands::Add(add_args) => {
            let mut wb = WorkbookManager::load_file(&add_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let (range_sheet, start_row, start_col, end_row, end_col) =
                parse_range_ref(&add_args.range)
                    .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let sheet_name = match add_args.sheet.or(range_sheet) {
                Some(name) => name,
                None => {
                    let s_idx = wb
                        .find_sheet_index(None)
                        .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
                    wb.sheets[s_idx].name.clone()
                }
            };

            let table_id = wb
                .add_table(
                    Some(&sheet_name),
                    &add_args.name,
                    start_row,
                    start_col,
                    end_row,
                    end_col,
                    !add_args.no_header_row,
                    add_args.totals_row,
                )
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            if let Some(style_name) = &add_args.style {
                wb.set_table_style(&add_args.name, style_name)
                    .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));
            }

            let save_path = resolve_output_path(add_args.output, add_args.in_place, &add_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Added table '{}' (ID {}) on sheet '{}' and saved to '{}'.",
                    add_args.name, table_id, sheet_name, save_path
                );
            }
        }
        TableSubcommands::Delete(del_args) => {
            let mut wb = WorkbookManager::load_file(&del_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            wb.delete_table(&del_args.name).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
            let save_path = resolve_output_path(del_args.output, del_args.in_place, &del_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Deleted table '{}' and saved to '{}'.",
                    del_args.name, save_path
                );
            }
        }
        TableSubcommands::Rename(ren_args) => {
            let mut wb = WorkbookManager::load_file(&ren_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            wb.rename_table(&ren_args.old, &ren_args.new)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
            let save_path = resolve_output_path(ren_args.output, ren_args.in_place, &ren_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Renamed table '{}' -> '{}' and saved to '{}'.",
                    ren_args.old, ren_args.new, save_path
                );
            }
        }
        TableSubcommands::Resize(resize_args) => {
            let mut wb = WorkbookManager::load_file(&resize_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let (_, start_row, start_col, end_row, end_col) = parse_range_ref(&resize_args.range)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let (_, existing) = wb.find_table(&resize_args.name).unwrap_or_else(|| {
                exit_with_error(
                    format!("Table '{}' not found", resize_args.name),
                    EXIT_USAGE_ERROR,
                )
            });
            if (start_row, start_col) != (existing.start_row, existing.start_col) {
                exit_with_error(
                    format!(
                        "Cannot move a table's top-left corner (table '{}' starts at {}{}); \
                         specify a range with the same starting cell",
                        resize_args.name,
                        col_idx_to_letters(existing.start_col),
                        existing.start_row + 1
                    ),
                    EXIT_USAGE_ERROR,
                );
            }

            wb.resize_table(&resize_args.name, end_row, end_col)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path =
                resolve_output_path(resize_args.output, resize_args.in_place, &resize_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Resized table '{}' and saved to '{}'.",
                    resize_args.name, save_path
                );
            }
        }
        TableSubcommands::RenameColumn(rc_args) => {
            let mut wb = WorkbookManager::load_file(&rc_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let (_, table) = wb.find_table(&rc_args.name).unwrap_or_else(|| {
                exit_with_error(
                    format!("Table '{}' not found", rc_args.name),
                    EXIT_USAGE_ERROR,
                )
            });
            let col_index = resolve_table_column_index(table, &rc_args.column)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            wb.rename_table_column(&rc_args.name, col_index, &rc_args.new_name)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

            let save_path = resolve_output_path(rc_args.output, rc_args.in_place, &rc_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Renamed column '{}' -> '{}' in table '{}' and saved to '{}'.",
                    rc_args.column, rc_args.new_name, rc_args.name, save_path
                );
            }
        }
        TableSubcommands::Style(table_args) => {
            handle_style_table(table_args, quiet);
        }
    }
}

fn handle_style(args: StyleArgs, quiet: bool) {
    match args.command {
        StyleSubcommands::Cell(cell_args) => handle_style_cell(cell_args, quiet),
        StyleSubcommands::Table(table_args) => handle_style_table(table_args, quiet),
    }
}

fn handle_style_cell(args: StyleCellArgs, quiet: bool) {
    let mut wb = WorkbookManager::load_file_or_create(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });

    let style = visi_core::core::CellStyle {
        font_color: args.font_color,
        bg_color: args.bg_color,
        bold: if args.bold { Some(true) } else { None },
        italic: if args.italic { Some(true) } else { None },
        underline: if args.underline { Some(true) } else { None },
        font_family: args.font_family,
        font_size: args.font_size,
        num_format: args.num_format,
        ..Default::default()
    };

    if style.is_empty() {
        exit_with_error(
            "Must specify at least one style attribute (--font-color, --bg-color, --bold, --italic, --underline, --font-family, --font-size, --num-format)",
            EXIT_USAGE_ERROR,
        );
    }

    if let Some(cell_str) = &args.cell {
        let (specified_sheet, row, col) =
            parse_cell_ref(cell_str).unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
        let sheet = specified_sheet.as_deref().or(args.sheet.as_deref());
        wb.set_cell_style(sheet, row, col, style)
            .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
    } else if let Some(range_str) = &args.range {
        let (specified_sheet, start_row, start_col, end_row, end_col) =
            parse_range_ref(range_str).unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
        let sheet = specified_sheet.as_deref().or(args.sheet.as_deref());
        wb.set_range_style(sheet, start_row, start_col, end_row, end_col, style)
            .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
    } else {
        exit_with_error(
            "Must specify target cell with --cell <A1> or range with --range <A1:B10>",
            EXIT_USAGE_ERROR,
        );
    }

    let save_path = resolve_output_path(args.output, args.in_place, &args.file);
    wb.save_file(&save_path).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });

    if !quiet {
        eprintln!("Successfully updated cell style -> {}", save_path);
    }
}

fn handle_style_table(args: StyleTableArgs, quiet: bool) {
    let mut wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });

    wb.set_table_style(&args.name, &args.style)
        .unwrap_or_else(|e| {
            exit_with_error(e, EXIT_ENGINE_ERROR);
        });

    let save_path = resolve_output_path(args.output, args.in_place, &args.file);
    wb.save_file(&save_path).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });

    if !quiet {
        eprintln!(
            "Successfully updated Excel Table '{}' style to '{}' -> {}",
            args.name, args.style, save_path
        );
    }
}

fn chart_type_arg_to_chart_type(chart_type: ChartTypeArg) -> ChartType {
    match chart_type {
        ChartTypeArg::Line => ChartType::Line,
        ChartTypeArg::Bar => ChartType::Bar,
        ChartTypeArg::Column => ChartType::Column,
        ChartTypeArg::Pie => ChartType::Pie,
        ChartTypeArg::Scatter => ChartType::Scatter,
        ChartTypeArg::Area => ChartType::Area,
    }
}

fn parse_chart_anchor(spec: &str) -> Result<(usize, usize), String> {
    let (sheet, row, col) = parse_cell_ref(spec)?;
    if sheet.is_some() {
        return Err(format!(
            "Anchor '{}' must be a plain cell reference without a sheet prefix (e.g. D5)",
            spec
        ));
    }
    Ok((row, col))
}

fn pivot_area_arg_to_area(area: PivotAreaArg) -> PivotArea {
    match area {
        PivotAreaArg::Row => PivotArea::Row,
        PivotAreaArg::Column => PivotArea::Column,
        PivotAreaArg::Value => PivotArea::Value,
        PivotAreaArg::Filter => PivotArea::Filter,
    }
}

fn pivot_agg_arg_to_aggregation(agg: PivotAggArg) -> PivotAggregation {
    match agg {
        PivotAggArg::Sum => PivotAggregation::Sum,
        PivotAggArg::Count => PivotAggregation::Count,
        PivotAggArg::CountNumbers => PivotAggregation::CountNumbers,
        PivotAggArg::Average => PivotAggregation::Average,
        PivotAggArg::Max => PivotAggregation::Max,
        PivotAggArg::Min => PivotAggregation::Min,
    }
}

fn handle_pivot(args: PivotArgs, quiet: bool) {
    match args.command {
        PivotSubcommands::List(list_args) => {
            let wb = WorkbookManager::load_file(&list_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            let pivots = wb.list_pivot_tables();

            if list_args.json {
                let json_pivots = json!(
                    pivots
                        .iter()
                        .map(|p| json!({
                            "id": p.id,
                            "name": p.name,
                            "row_fields": p.row_fields.iter().map(|f| &f.column).collect::<Vec<_>>(),
                            "col_fields": p.col_fields.iter().map(|f| &f.column).collect::<Vec<_>>(),
                            "value_fields": value_field_labels(&p.value_fields),
                            "filter_fields": p.filter_fields.iter().map(|f| &f.column).collect::<Vec<_>>(),
                        }))
                        .collect::<Vec<_>>()
                );
                println!("{}", serde_json::to_string_pretty(&json_pivots).unwrap());
            } else {
                if pivots.is_empty() {
                    println!("No pivot tables found in workbook.");
                    return;
                }
                println!(
                    "{:<15} {:<20} {:<20} {:<20} Filters",
                    "Name", "Rows", "Columns", "Values"
                );
                println!("{}", "-".repeat(90));
                for p in pivots {
                    println!(
                        "{:<15} {:<20} {:<20} {:<20} {}",
                        p.name,
                        p.row_fields
                            .iter()
                            .map(|f| f.column.as_str())
                            .collect::<Vec<_>>()
                            .join(", "),
                        p.col_fields
                            .iter()
                            .map(|f| f.column.as_str())
                            .collect::<Vec<_>>()
                            .join(", "),
                        value_field_labels(&p.value_fields).join(", "),
                        p.filter_fields
                            .iter()
                            .map(|f| f.column.as_str())
                            .collect::<Vec<_>>()
                            .join(", "),
                    );
                }
            }
        }
        PivotSubcommands::Create(add_args) => {
            let mut wb = WorkbookManager::load_file(&add_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let (dest_sheet_from_cell, dest_row, dest_col) = parse_cell_ref(&add_args.dest)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
            let dest_sheet = add_args.dest_sheet.clone().or(dest_sheet_from_cell);

            let pivot_id = match (&add_args.source_table, &add_args.source_range) {
                (Some(table_name), None) => wb
                    .add_pivot_table_from_table(
                        &add_args.name,
                        table_name,
                        dest_sheet.as_deref(),
                        dest_row,
                        dest_col,
                        !add_args.no_grand_totals_row,
                        !add_args.no_grand_totals_col,
                    )
                    .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR)),
                (None, Some(range)) => {
                    let (range_sheet, start_row, start_col, end_row, end_col) =
                        parse_range_ref(range)
                            .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
                    let source_sheet = add_args.source_sheet.clone().or(range_sheet);
                    wb.add_pivot_table_from_range(
                        &add_args.name,
                        source_sheet.as_deref(),
                        start_row,
                        start_col,
                        end_row,
                        end_col,
                        dest_sheet.as_deref(),
                        dest_row,
                        dest_col,
                        !add_args.no_grand_totals_row,
                        !add_args.no_grand_totals_col,
                    )
                    .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR))
                }
                (Some(_), Some(_)) => exit_with_error(
                    "Specify only one of --source-table or --source-range, not both",
                    EXIT_USAGE_ERROR,
                ),
                (None, None) => exit_with_error(
                    "Must specify a source using --source-table <NAME> or --source-range <RANGE>",
                    EXIT_USAGE_ERROR,
                ),
            };

            let save_path = resolve_output_path(add_args.output, add_args.in_place, &add_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Created pivot table '{}' (ID {}) and saved to '{}'.",
                    add_args.name, pivot_id, save_path
                );
            }
        }
        PivotSubcommands::Delete(del_args) => {
            let mut wb = WorkbookManager::load_file(&del_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            wb.delete_pivot_table(&del_args.name).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_USAGE_ERROR);
            });
            let save_path = resolve_output_path(del_args.output, del_args.in_place, &del_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Deleted pivot table '{}' and saved to '{}'.",
                    del_args.name, save_path
                );
            }
        }
        PivotSubcommands::Rename(ren_args) => {
            let mut wb = WorkbookManager::load_file(&ren_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            wb.rename_pivot_table(&ren_args.old, &ren_args.new)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
            let save_path = resolve_output_path(ren_args.output, ren_args.in_place, &ren_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Renamed pivot table '{}' -> '{}' and saved to '{}'.",
                    ren_args.old, ren_args.new, save_path
                );
            }
        }
        PivotSubcommands::Refresh(refresh_args) => {
            let mut wb = WorkbookManager::load_file(&refresh_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let names: Vec<String> = if refresh_args.all {
                wb.list_pivot_tables()
                    .iter()
                    .map(|p| p.name.clone())
                    .collect()
            } else if let Some(name) = &refresh_args.name {
                vec![name.clone()]
            } else {
                exit_with_error("Must specify --name <NAME> or --all", EXIT_USAGE_ERROR)
            };

            for name in &names {
                wb.refresh_pivot_table(name).unwrap_or_else(|e| {
                    exit_with_error(e, EXIT_ENGINE_ERROR);
                });
            }

            let save_path = resolve_output_path(
                refresh_args.output,
                refresh_args.in_place,
                &refresh_args.file,
            );
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Refreshed {} pivot table(s) and saved to '{}'.",
                    names.len(),
                    save_path
                );
            }
        }
        PivotSubcommands::AddField(field_args) => {
            let mut wb = WorkbookManager::load_file(&field_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let area = pivot_area_arg_to_area(field_args.area);
            let agg = field_args.agg.map(pivot_agg_arg_to_aggregation);
            wb.add_pivot_field(&field_args.name, area, &field_args.column, agg)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let pivot_idx = wb
                .pivot_tables
                .iter()
                .position(|p| p.name.eq_ignore_ascii_case(&field_args.name));
            let mut needs_refresh = false;
            if let Some(pivot) = pivot_idx {
                if field_args.no_subtotal {
                    let pt = &mut wb.pivot_tables[pivot];
                    if let Some(pf) = pt
                        .row_fields
                        .iter_mut()
                        .chain(pt.col_fields.iter_mut())
                        .rev()
                        .find(|f| f.column.eq_ignore_ascii_case(&field_args.column))
                    {
                        pf.subtotal = false;
                        needs_refresh = true;
                    }
                }
                if let Some(label) = field_args.label.clone()
                    && let Some(vf) = wb.pivot_tables[pivot]
                        .value_fields
                        .iter_mut()
                        .rev()
                        .find(|f| f.column.eq_ignore_ascii_case(&field_args.column))
                {
                    vf.custom_name = Some(label);
                    needs_refresh = true;
                }
            }
            if needs_refresh {
                wb.refresh_pivot_table(&field_args.name)
                    .unwrap_or_else(|e| {
                        exit_with_error(e, EXIT_ENGINE_ERROR);
                    });
            }

            let save_path =
                resolve_output_path(field_args.output, field_args.in_place, &field_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Added field '{}' to pivot table '{}' and saved to '{}'.",
                    field_args.column, field_args.name, save_path
                );
            }
        }
        PivotSubcommands::RemoveField(field_args) => {
            let mut wb = WorkbookManager::load_file(&field_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let area = pivot_area_arg_to_area(field_args.area);
            wb.remove_pivot_field(&field_args.name, area, &field_args.column)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path =
                resolve_output_path(field_args.output, field_args.in_place, &field_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Removed field '{}' from pivot table '{}' and saved to '{}'.",
                    field_args.column, field_args.name, save_path
                );
            }
        }
        PivotSubcommands::Filter(filter_args) => {
            let mut wb = WorkbookManager::load_file(&filter_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let values = if filter_args.clear {
                None
            } else if filter_args.values.is_empty() {
                exit_with_error(
                    "Must specify --values <V1,V2,...> or --clear",
                    EXIT_USAGE_ERROR,
                )
            } else {
                Some(filter_args.values.clone())
            };

            wb.set_pivot_filter(&filter_args.name, &filter_args.column, values)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path =
                resolve_output_path(filter_args.output, filter_args.in_place, &filter_args.file);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Updated filter '{}' on pivot table '{}' and saved to '{}'.",
                    filter_args.column, filter_args.name, save_path
                );
            }
        }
    }
}

fn resolve_macro_source(source: Option<String>, source_file: Option<String>) -> String {
    match (source, source_file) {
        (Some(s), None) => s,
        (None, Some(path)) => std::fs::read_to_string(&path).unwrap_or_else(|e| {
            exit_with_error(format!("Failed to read '{}': {}", path, e), EXIT_IO_ERROR)
        }),
        (None, None) => exit_with_error(
            "Must specify module source with --source <TEXT> or --source-file <PATH>",
            EXIT_USAGE_ERROR,
        ),
        (Some(_), Some(_)) => {
            unreachable!("usage enforces --source/--source-file are mutually exclusive")
        }
    }
}

fn require_xlsm_extension(path: &str) {
    if !path.to_ascii_lowercase().ends_with(".xlsm") {
        exit_with_error(
            format!(
                "Macro-enabled workbooks must be saved with a .xlsm extension (got '{}')",
                path
            ),
            EXIT_USAGE_ERROR,
        );
    }
}

struct MacroCheckResult {
    module: String,
    procedures: Vec<String>,
    error: Option<visi_core::Error>,
}

fn handle_macro_check(args: MacroCheckArgs, quiet: bool) {
    let results = if is_vba_source_path(&args.file) {
        let source = read_source_argument(&args.file);
        let module = args
            .name
            .clone()
            .unwrap_or_else(|| default_module_label(&args.file));
        let checked = if args.partial {
            visi_core::core::check_syntax_partial(&source)
        } else {
            visi_core::core::check_syntax(&source)
        };
        let (procedures, error) = match checked {
            Ok(syntax) => (syntax.procedures, None),
            Err(e) => (Vec::new(), Some(name_syntax_error(e, &module))),
        };
        vec![MacroCheckResult {
            module,
            procedures,
            error,
        }]
    } else {
        let wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_IO_ERROR);
        });
        let modules = wb.list_vba_modules();
        let selected: Vec<_> = match &args.name {
            Some(name) => {
                let found: Vec<_> = modules
                    .iter()
                    .filter(|m| m.name.eq_ignore_ascii_case(name))
                    .collect();
                if found.is_empty() {
                    exit_with_error(
                        format!(
                            "VBA module '{}' not found. Available modules: {}",
                            name,
                            if modules.is_empty() {
                                "(none)".to_string()
                            } else {
                                modules
                                    .iter()
                                    .map(|m| m.name.as_str())
                                    .collect::<Vec<_>>()
                                    .join(", ")
                            }
                        ),
                        EXIT_USAGE_ERROR,
                    );
                }
                found.into_iter().copied().collect()
            }
            None => modules.clone(),
        };

        if selected.is_empty() && !args.json && !quiet {
            eprintln!("No VBA modules found in workbook.");
        }

        let checked = wb
            .vba_project
            .as_ref()
            .map(|p| {
                if args.partial {
                    p.check_modules_partial()
                } else {
                    p.check_modules()
                }
            })
            .unwrap_or_default();
        selected
            .iter()
            .map(|m| {
                let result = checked
                    .iter()
                    .find(|(name, _)| name.eq_ignore_ascii_case(&m.name))
                    .map(|(_, r)| r.clone());
                match result.unwrap_or_else(|| m.check_syntax()) {
                    Ok(syntax) => MacroCheckResult {
                        module: m.name.clone(),
                        procedures: syntax.procedures,
                        error: None,
                    },
                    Err(e) => MacroCheckResult {
                        module: m.name.clone(),
                        procedures: Vec::new(),
                        error: Some(e),
                    },
                }
            })
            .collect()
    };

    let failed = results.iter().filter(|r| r.error.is_some()).count();

    if args.json {
        let val = json!(
            results
                .iter()
                .map(|r| {
                    let error = r.error.as_ref().map(|e| match e {
                        visi_core::Error::VbaSyntax {
                            message,
                            line,
                            column,
                            ..
                        } => json!({ "message": message, "line": line, "column": column }),
                        other => json!({ "message": other.to_string() }),
                    });
                    json!({
                        "module": r.module,
                        "ok": r.error.is_none(),
                        "procedures": r.procedures,
                        "error": error,
                    })
                })
                .collect::<Vec<_>>()
        );
        println!("{}", serde_json::to_string_pretty(&val).unwrap());
    } else {
        for r in &results {
            match &r.error {
                Some(e) => eprintln!("{e}"),
                None if !quiet => println!(
                    "{}: OK ({} procedure{})",
                    r.module,
                    r.procedures.len(),
                    if r.procedures.len() == 1 { "" } else { "s" }
                ),
                None => {}
            }
        }
        if failed > 0 && !quiet {
            eprintln!(
                "{} of {} module{} failed to parse.",
                failed,
                results.len(),
                if results.len() == 1 { "" } else { "s" }
            );
        }
    }

    if failed > 0 {
        std::process::exit(EXIT_ENGINE_ERROR);
    }
}

fn is_vba_source_path(path: &str) -> bool {
    let lower = path.to_ascii_lowercase();
    !(lower.ends_with(".xlsx") || lower.ends_with(".xlsm") || lower.ends_with(".xlsb"))
}

fn read_source_argument(path: &str) -> String {
    if path == "-" {
        let mut buf = String::new();
        std::io::Read::read_to_string(&mut std::io::stdin(), &mut buf).unwrap_or_else(|e| {
            exit_with_error(format!("Failed to read stdin: {}", e), EXIT_IO_ERROR)
        });
        buf
    } else {
        std::fs::read_to_string(path).unwrap_or_else(|e| {
            exit_with_error(format!("Failed to read '{}': {}", path, e), EXIT_IO_ERROR)
        })
    }
}

fn default_module_label(path: &str) -> String {
    if path == "-" {
        return "<stdin>".to_string();
    }
    std::path::Path::new(path)
        .file_name()
        .map(|s| s.to_string_lossy().into_owned())
        .unwrap_or_else(|| path.to_string())
}

fn name_syntax_error(e: visi_core::Error, module: &str) -> visi_core::Error {
    match e {
        visi_core::Error::VbaSyntax {
            message,
            line,
            column,
            ..
        } => visi_core::Error::VbaSyntax {
            message,
            module: Some(module.to_string()),
            line,
            column,
        },
        other => other,
    }
}

fn handle_macro_run(args: MacroRunArgs, _quiet: bool) {
    let arg_refs: Vec<&str> = args.args.iter().map(|s| s.as_str()).collect();

    eprintln!(
        "Running VBA procedure '{}' from '{}'.",
        args.name, args.file
    );

    if is_vba_source_path(&args.file) {
        if args.output.is_some() || args.in_place {
            exit_with_error(
                "--output/--in-place need a workbook to write; running a .bas file has none",
                EXIT_USAGE_ERROR,
            );
        }
        let source = read_source_argument(&args.file);
        match visi_core::core::run_macro(&source, &args.name, &arg_refs) {
            Ok(out) => report_macro_run(&args, &out, None),
            Err(e) => exit_with_error(e, EXIT_ENGINE_ERROR),
        }
        return;
    }

    let mut wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });
    let outcome = wb
        .run_macro(args.module.as_deref(), &args.name, &arg_refs)
        .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

    let save_path = if args.output.is_some() || args.in_place {
        let path = resolve_output_path(args.output.clone(), args.in_place, &args.file);
        require_xlsm_extension(&path);
        wb.save_file(&path).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_IO_ERROR);
        });
        Some(path)
    } else {
        if outcome.mutated {
            exit_with_error(
                "The macro changed the workbook, but no output was given. \
                 Re-run with --output <PATH> or --in-place (-i) to keep the changes.",
                EXIT_USAGE_ERROR,
            );
        }
        None
    };

    report_macro_run(&args, &outcome, save_path.as_deref());
}

fn report_macro_run(args: &MacroRunArgs, out: &visi_core::core::RunOutcome, saved: Option<&str>) {
    if args.json {
        println!(
            "{}",
            serde_json::to_string_pretty(&json!({
                "procedure": args.name,
                "type": out.type_name,
                "value": out.value,
                "mutated": out.mutated,
                "saved": saved,
            }))
            .unwrap()
        );
    } else if let Some(v) = &out.value {
        println!("{v}");
    }
    if let Some(path) = saved {
        eprintln!("Saved to '{path}'.");
    }
}

fn handle_macro(args: MacroArgs, quiet: bool) {
    match args.command {
        MacroSubcommands::List(list_args) => {
            let wb = WorkbookManager::load_file(&list_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let modules = wb.list_vba_modules();
            if list_args.json {
                let json_modules = json!(
                    modules
                        .iter()
                        .map(|m| json!({
                            "name": m.name,
                            "kind": format!("{:?}", m.kind),
                            "source_lines": m.source.lines().count(),
                        }))
                        .collect::<Vec<_>>()
                );
                println!("{}", serde_json::to_string_pretty(&json_modules).unwrap());
            } else {
                if modules.is_empty() {
                    println!("No VBA modules found in workbook.");
                    return;
                }
                println!("{:<25} {:<12} {:<10}", "Name", "Kind", "Lines");
                println!("{}", "-".repeat(47));
                for m in &modules {
                    println!(
                        "{:<25} {:<12?} {:<10}",
                        m.name,
                        m.kind,
                        m.source.lines().count()
                    );
                }
            }
        }
        MacroSubcommands::Add(add_args) => {
            let mut wb = WorkbookManager::load_file(&add_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let kind = match add_args.kind {
                VbaModuleKindArg::Standard => VbaModuleKind::Standard,
                VbaModuleKindArg::Class => VbaModuleKind::Class,
                VbaModuleKindArg::Document => VbaModuleKind::Document,
            };
            let bound_sheet_id = match (&kind, &add_args.sheet) {
                (VbaModuleKind::Document, Some(sheet_name)) => {
                    let idx = wb
                        .find_sheet_index(Some(sheet_name))
                        .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));
                    Some(wb.sheets[idx].id)
                }
                (VbaModuleKind::Document, None) if add_args.name == "ThisWorkbook" => None,
                (VbaModuleKind::Document, None) => {
                    exit_with_error("--kind document requires --sheet", EXIT_USAGE_ERROR)
                }
                _ => None,
            };
            let source = resolve_macro_source(add_args.source, add_args.source_file);

            wb.add_vba_module(add_args.name.clone(), kind, source, bound_sheet_id)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path = resolve_output_path(add_args.output, add_args.in_place, &add_args.file);
            require_xlsm_extension(&save_path);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Added module '{}' and saved to '{}'.",
                    add_args.name, save_path
                );
            }
        }
        MacroSubcommands::Remove(remove_args) => {
            let mut wb = WorkbookManager::load_file(&remove_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            wb.remove_vba_module(&remove_args.name)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path =
                resolve_output_path(remove_args.output, remove_args.in_place, &remove_args.file);
            require_xlsm_extension(&save_path);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Removed module '{}' and saved to '{}'.",
                    remove_args.name, save_path
                );
            }
        }
        MacroSubcommands::Rename(rename_args) => {
            let mut wb = WorkbookManager::load_file(&rename_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            wb.rename_vba_module(&rename_args.old, &rename_args.new)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path =
                resolve_output_path(rename_args.output, rename_args.in_place, &rename_args.file);
            require_xlsm_extension(&save_path);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Renamed module '{}' to '{}' and saved to '{}'.",
                    rename_args.old, rename_args.new, save_path
                );
            }
        }
        MacroSubcommands::Check(check_args) => handle_macro_check(check_args, quiet),
        MacroSubcommands::Run(run_args) => handle_macro_run(run_args, quiet),
        MacroSubcommands::SetSource(set_source_args) => {
            let mut wb = WorkbookManager::load_file(&set_source_args.file).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });

            let source = resolve_macro_source(set_source_args.source, set_source_args.source_file);
            wb.set_vba_module_source(&set_source_args.name, source)
                .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));

            let save_path = resolve_output_path(
                set_source_args.output,
                set_source_args.in_place,
                &set_source_args.file,
            );
            require_xlsm_extension(&save_path);
            wb.save_file(&save_path).unwrap_or_else(|e| {
                exit_with_error(e, EXIT_IO_ERROR);
            });
            if !quiet {
                eprintln!(
                    "Updated source of module '{}' and saved to '{}'.",
                    set_source_args.name, save_path
                );
            }
        }
    }
}

fn read_binary_input(path: &str) -> Result<Vec<u8>, String> {
    if path == "-" {
        let mut bytes = Vec::new();
        std::io::Read::read_to_end(&mut std::io::stdin(), &mut bytes)
            .map_err(|e| format!("Failed to read stdin: {e}"))?;
        Ok(bytes)
    } else {
        std::fs::read(path).map_err(|e| format!("Failed to read '{path}': {e}"))
    }
}

fn default_csv_sheet_name(path: &str) -> String {
    if path == "-" {
        return "Sheet1".to_string();
    }

    let raw = std::path::Path::new(path)
        .file_stem()
        .map(|stem| stem.to_string_lossy())
        .filter(|stem| !stem.is_empty())
        .unwrap_or_else(|| "Sheet1".into());
    let name: String = raw
        .chars()
        .map(|ch| match ch {
            '[' | ']' | ':' | '*' | '?' | '/' | '\\' => '_',
            _ => ch,
        })
        .take(31)
        .collect();

    if name.is_empty() {
        "Sheet1".to_string()
    } else {
        name
    }
}

fn handle_import(args: ImportArgs, quiet: bool, locale: Option<visi_core::core::Locale>) {
    if args.file == "-" && args.into.as_deref() == Some("-") {
        exit_with_error(
            "CSV input and --into cannot both read from stdin (-)",
            EXIT_USAGE_ERROR,
        );
    }
    if args.in_place && args.into.is_none() {
        exit_with_error(
            "--in-place requires --into <XLSX>; use --output <PATH> for a new workbook",
            EXIT_USAGE_ERROR,
        );
    }
    if args.replace && args.into.is_none() {
        exit_with_error("--replace requires --into <XLSX>", EXIT_USAGE_ERROR);
    }

    let csv_bytes =
        read_binary_input(&args.file).unwrap_or_else(|e| exit_with_error(e, EXIT_IO_ERROR));
    let requested_sheet_name = args
        .sheet
        .unwrap_or_else(|| default_csv_sheet_name(&args.file));

    let (mut wb, sheet_idx, save_path, action) = if let Some(into) = args.into {
        let mut wb =
            WorkbookManager::load_file(&into).unwrap_or_else(|e| exit_with_error(e, EXIT_IO_ERROR));
        let sheet_idx = wb
            .import_csv_bytes(&csv_bytes, &requested_sheet_name, args.replace)
            .unwrap_or_else(|e| exit_with_error(e, EXIT_ENGINE_ERROR));
        let save_path = resolve_output_path(args.output, args.in_place, &into);
        let action = if args.replace { "Replaced" } else { "Added" };
        (wb, sheet_idx, save_path, action)
    } else {
        let wb = WorkbookManager::from_csv_bytes(&csv_bytes, &requested_sheet_name)
            .unwrap_or_else(|e| exit_with_error(e, EXIT_IO_ERROR));
        let save_path = resolve_output_path(args.output, false, &args.file);
        (wb, 0, save_path, "Imported")
    };

    if let Some(loc) = locale {
        wb.set_locale(loc);
    }
    wb.evaluate().unwrap_or_else(|e| {
        exit_with_error(format!("Formula evaluation failed: {e}"), EXIT_ENGINE_ERROR)
    });
    let sheet_name = wb.sheets[sheet_idx].name.clone();
    wb.save_file(&save_path)
        .unwrap_or_else(|e| exit_with_error(e, EXIT_IO_ERROR));

    if !quiet {
        eprintln!(
            "{action} CSV '{}' as sheet '{}' and saved to '{}'.",
            args.file, sheet_name, save_path
        );
    }
}

fn handle_export(args: ExportArgs) {
    let mut wb = WorkbookManager::load_file(&args.file).unwrap_or_else(|e| {
        exit_with_error(e, EXIT_IO_ERROR);
    });

    if args.eval {
        wb.evaluate().unwrap_or_else(|e| {
            exit_with_error(
                format!("Formula evaluation failed: {}", e),
                EXIT_ENGINE_ERROR,
            );
        });
    }

    let sheet_idx = wb
        .find_sheet_index(args.sheet.as_deref())
        .unwrap_or_else(|e| exit_with_error(e, EXIT_USAGE_ERROR));

    let sheet = &wb.sheets[sheet_idx];

    let out_format = match args.format {
        ExportFormat::Csv => OutputFormat::Csv,
        ExportFormat::Tsv => OutputFormat::Tsv,
        ExportFormat::Json => OutputFormat::Json,
    };

    let rendered = render_grid(
        sheet,
        0,
        0,
        sheet.row_count().saturating_sub(1),
        sheet.col_count().saturating_sub(1),
        false,
        false,
        out_format,
    );

    if let Some(ref out_path) = args.output {
        std::fs::write(out_path, rendered).unwrap_or_else(|e| {
            exit_with_error(
                format!("Failed to write export file '{}': {}", out_path, e),
                EXIT_IO_ERROR,
            );
        });
    } else {
        print!("{}", rendered);
    }
}

fn handle_diff(args: DiffArgs, quiet: bool, locale: Option<visi_core::core::Locale>) {
    if let Some(tol) = args.tolerance
        && (!tol.is_finite() || tol < 0.0)
    {
        exit_with_error(
            format!("--tolerance must be a finite non-negative number, got '{tol}'"),
            EXIT_USAGE_ERROR,
        );
    }

    let mut inputs = resolve_diff_inputs(&args).unwrap_or_else(|(msg, code)| {
        exit_with_error(msg, code);
    });

    if let Some(loc) = locale {
        inputs.before.set_locale(loc.clone());
        inputs.after.set_locale(loc);
    }

    if args.eval && !args.formulas_only {
        if !inputs.before.sheets.is_empty() {
            inputs.before.evaluate().unwrap_or_else(|e| {
                exit_with_error(
                    format!(
                        "Formula evaluation failed for '{}': {}",
                        inputs.before_label, e
                    ),
                    EXIT_ENGINE_ERROR,
                );
            });
        }
        if !inputs.after.sheets.is_empty() {
            inputs.after.evaluate().unwrap_or_else(|e| {
                exit_with_error(
                    format!(
                        "Formula evaluation failed for '{}': {}",
                        inputs.after_label, e
                    ),
                    EXIT_ENGINE_ERROR,
                );
            });
        }
    }

    let mut sheets_filter = if args.sheet.is_empty() {
        None
    } else {
        Some(args.sheet.clone())
    };
    let sheet_pair = match (args.before_sheet.clone(), args.after_sheet.clone()) {
        (Some(b), Some(a)) => Some((b, a)),
        _ => None,
    };

    let range = args.range.as_ref().map(|r_str| {
        let (s_name, sr, sc, er, ec) = parse_range_ref(r_str).unwrap_or_else(|e| {
            exit_with_error(e, EXIT_USAGE_ERROR);
        });
        if let Some(name) = s_name
            && sheets_filter.is_none()
            && sheet_pair.is_none()
        {
            sheets_filter = Some(vec![name]);
        }
        visi_core::core::diff::CellRange::new(sr, sc, er, ec)
    });

    let options = visi_core::core::diff::DiffOptions {
        sheets: sheets_filter,
        sheet_pair,
        range,
        compare_values: !args.formulas_only,
        compare_formulas: !args.values_only,
        compare_styles: args.styles || args.all,
        compare_layout: args.layout || args.all,
        compare_objects: !args.cells_only,
        float_tolerance: args.tolerance,
        ignore_case: args.ignore_case,
        ignore_whitespace: args.ignore_whitespace,
        max_cell_diffs: args.max_changes,
    };

    let diff = inputs.before.diff(&inputs.after, &options);
    let format = if args.json {
        DiffFormat::Json
    } else {
        args.format.unwrap_or(DiffFormat::Text)
    };
    let color = format != DiffFormat::Json && resolve_color(args.color);
    let rendered = render_diff(
        &diff,
        &inputs.before_label,
        &inputs.after_label,
        format,
        color,
        quiet,
    );
    print!("{rendered}");

    if args.exit_code && diff.has_changes() {
        std::process::exit(EXIT_DIFF_FOUND);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn format_circular_dependencies_formats_single_group() {
        let cycles = vec![vec!["Sheet1!A1".to_string(), "Sheet1!B1".to_string()]];

        assert_eq!(
            format_circular_dependencies(&cycles),
            "Circular dependency detected\n  Sheet1!A1, Sheet1!B1"
        );
    }

    #[test]
    fn format_circular_dependencies_formats_multiple_groups() {
        let cycles = vec![
            vec!["Sheet1!A1".to_string()],
            vec!["Sheet2!B2".to_string(), "Sheet2!C2".to_string()],
        ];

        assert_eq!(
            format_circular_dependencies(&cycles),
            "Circular dependencies detected: 2 groups\n  Sheet1!A1\n  Sheet2!B2, Sheet2!C2"
        );
    }
}
