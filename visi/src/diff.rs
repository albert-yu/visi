use std::io::IsTerminal;
use std::path::{Path, PathBuf};
use std::process::Command;

use serde_json::{Value, json};
use visi_core::core::diff::{
    AxisDiff, CellDiff, CellDiffKind, CellSnapshot, ObjectChangeKind, ObjectDiff, PropertyChange,
    SetChangeKind, SheetDiff, SheetDiffStatus, TextDiffLineKind, VbaModuleDiff, WorkbookDiff,
};
use visi_core::core::engine::ResultData;

use crate::cli::{ColorChoice, DiffArgs, DiffFormat};
use crate::engine::{WorkbookFile, WorkbookManager};
use crate::utils::{EXIT_IO_ERROR, EXIT_USAGE_ERROR, col_idx_to_letters};

pub struct DiffInputs {
    pub before: WorkbookManager,
    pub after: WorkbookManager,
    pub before_label: String,
    pub after_label: String,
}

fn is_null_device(path: &str) -> bool {
    path == "/dev/null" || (cfg!(windows) && path.eq_ignore_ascii_case("NUL"))
}

fn load_workbook_or_null(path: &str) -> Result<WorkbookManager, String> {
    if is_null_device(path) {
        Ok(WorkbookManager::default())
    } else {
        WorkbookManager::load_file(path)
    }
}

pub fn resolve_diff_inputs(args: &DiffArgs) -> Result<DiffInputs, (String, i32)> {
    if args.git {
        return resolve_git_external_diff(args);
    }
    if let Some(ref rev_spec) = args.rev {
        return resolve_git_rev_diff(args, rev_spec);
    }

    if args.files.len() != 2 {
        return Err((
            format!(
                "Expected 2 workbook paths (<BEFORE> <AFTER>), got {}. Use --rev <SPEC> with 1 file or --git for git external diff.",
                args.files.len()
            ),
            EXIT_USAGE_ERROR,
        ));
    }

    let before_path = &args.files[0];
    let after_path = &args.files[1];
    if before_path == "-" && after_path == "-" {
        return Err((
            "Cannot read both <BEFORE> and <AFTER> from stdin ('-')".to_string(),
            EXIT_USAGE_ERROR,
        ));
    }

    let before = load_workbook_or_null(before_path).map_err(|e| (e, EXIT_IO_ERROR))?;
    let after = load_workbook_or_null(after_path).map_err(|e| (e, EXIT_IO_ERROR))?;

    Ok(DiffInputs {
        before,
        after,
        before_label: args
            .label_before
            .clone()
            .unwrap_or_else(|| before_path.clone()),
        after_label: args
            .label_after
            .clone()
            .unwrap_or_else(|| after_path.clone()),
    })
}

fn resolve_git_external_diff(args: &DiffArgs) -> Result<DiffInputs, (String, i32)> {
    if !(7..=9).contains(&args.files.len()) {
        return Err((
            format!(
                "Git external diff mode (--git) expects 7 to 9 positional arguments (<path> <old-file> <old-hex> <old-mode> <new-file> <new-hex> <new-mode> [<rename-to> <rename-meta>]), got {}",
                args.files.len()
            ),
            EXIT_USAGE_ERROR,
        ));
    }

    let path = &args.files[0];
    let old_file = &args.files[1];
    let new_file = &args.files[4];
    let rename_to = args.files.get(7).map(String::as_str).unwrap_or(path);

    let before = load_workbook_or_null(old_file).map_err(|e| (e, EXIT_IO_ERROR))?;
    let after = load_workbook_or_null(new_file).map_err(|e| (e, EXIT_IO_ERROR))?;

    let default_before = if is_null_device(old_file) {
        "/dev/null".to_string()
    } else {
        format!("a/{path}")
    };
    let default_after = if is_null_device(new_file) {
        "/dev/null".to_string()
    } else {
        format!("b/{rename_to}")
    };

    Ok(DiffInputs {
        before,
        after,
        before_label: args.label_before.clone().unwrap_or(default_before),
        after_label: args.label_after.clone().unwrap_or(default_after),
    })
}

fn run_git(dir: &Path, args: &[&str]) -> Result<std::process::Output, (String, i32)> {
    Command::new("git")
        .arg("-C")
        .arg(dir)
        .args(args)
        .output()
        .map_err(|e| (format!("Failed to execute git: {e}"), EXIT_IO_ERROR))
}

fn resolve_git_repo_and_relpath(file_str: &str) -> Result<(PathBuf, String), (String, i32)> {
    let raw_path = Path::new(file_str);
    let abs_path = if raw_path.is_absolute() {
        raw_path.to_path_buf()
    } else {
        std::env::current_dir()
            .map_err(|e| {
                (
                    format!("Failed to determine working directory: {e}"),
                    EXIT_IO_ERROR,
                )
            })?
            .join(raw_path)
    };

    let probe_dir = if abs_path.is_dir() {
        abs_path.clone()
    } else {
        abs_path
            .parent()
            .filter(|p| p.exists())
            .map(Path::to_path_buf)
            .unwrap_or_else(|| std::env::current_dir().unwrap_or_else(|_| PathBuf::from(".")))
    };

    let top_out = run_git(&probe_dir, &["rev-parse", "--show-toplevel"])?;
    if !top_out.status.success() {
        let stderr = String::from_utf8_lossy(&top_out.stderr).trim().to_string();
        return Err((
            format!("'{}' is not inside a git repository ({stderr})", file_str),
            EXIT_IO_ERROR,
        ));
    }
    let repo_root_raw = String::from_utf8_lossy(&top_out.stdout).trim().to_string();
    let repo_root =
        std::fs::canonicalize(&repo_root_raw).unwrap_or_else(|_| PathBuf::from(&repo_root_raw));

    let canonical_file = if abs_path.exists() {
        std::fs::canonicalize(&abs_path).unwrap_or_else(|_| abs_path.clone())
    } else if let (Some(parent), Some(name)) = (abs_path.parent(), abs_path.file_name()) {
        std::fs::canonicalize(parent)
            .map(|p| p.join(name))
            .unwrap_or_else(|_| abs_path.clone())
    } else {
        abs_path.clone()
    };

    let rel = canonical_file.strip_prefix(&repo_root).map_err(|_| {
        (
            format!(
                "File '{}' is outside git repository '{}'",
                file_str,
                repo_root.display()
            ),
            EXIT_USAGE_ERROR,
        )
    })?;

    let rel_str = rel
        .components()
        .map(|c| c.as_os_str().to_string_lossy())
        .collect::<Vec<_>>()
        .join("/");

    Ok((repo_root, rel_str))
}

fn verify_git_rev(repo_root: &Path, rev: &str) -> Result<(), (String, i32)> {
    let target = format!("{rev}^{{tree}}");
    let out = run_git(repo_root, &["rev-parse", "--verify", "--quiet", &target])?;
    if !out.status.success() {
        return Err((format!("Invalid git revision '{rev}'"), EXIT_USAGE_ERROR));
    }
    Ok(())
}

fn git_load_revision(
    repo_root: &Path,
    rev: &str,
    rel_path: &str,
) -> Result<(WorkbookManager, bool), (String, i32)> {
    verify_git_rev(repo_root, rev)?;
    let obj_spec = format!("{rev}:{rel_path}");
    let exists_out = run_git(repo_root, &["cat-file", "-e", &obj_spec])?;
    if !exists_out.status.success() {
        return Ok((WorkbookManager::default(), false));
    }
    let show_out = run_git(repo_root, &["show", &obj_spec])?;
    if !show_out.status.success() {
        let stderr = String::from_utf8_lossy(&show_out.stderr).trim().to_string();
        return Err((
            format!("Failed to read '{obj_spec}' from git: {stderr}"),
            EXIT_IO_ERROR,
        ));
    }
    let wb = WorkbookManager::load_bytes(&show_out.stdout)
        .map_err(|e| (format!("Failed to load '{obj_spec}': {e}"), EXIT_IO_ERROR))?;
    Ok((wb, true))
}

fn resolve_git_rev_diff(args: &DiffArgs, rev_spec: &str) -> Result<DiffInputs, (String, i32)> {
    if args.files.len() != 1 {
        return Err((
            format!(
                "--rev requires exactly 1 workbook file path, got {}",
                args.files.len()
            ),
            EXIT_USAGE_ERROR,
        ));
    }
    let file_str = &args.files[0];
    if file_str == "-" {
        return Err((
            "Cannot use stdin ('-') with --rev".to_string(),
            EXIT_USAGE_ERROR,
        ));
    }

    let (repo_root, rel_path) = resolve_git_repo_and_relpath(file_str)?;

    if let Some((left_raw, right_raw)) = rev_spec.split_once("...") {
        let left = if left_raw.is_empty() {
            "HEAD"
        } else {
            left_raw
        };
        let right = if right_raw.is_empty() {
            "HEAD"
        } else {
            right_raw
        };
        verify_git_rev(&repo_root, left)?;
        verify_git_rev(&repo_root, right)?;
        let mb_out = run_git(&repo_root, &["merge-base", left, right])?;
        if !mb_out.status.success() {
            let stderr = String::from_utf8_lossy(&mb_out.stderr).trim().to_string();
            return Err((
                format!("Failed to find merge-base for '{left}...{right}': {stderr}"),
                EXIT_IO_ERROR,
            ));
        }
        let base_sha = String::from_utf8_lossy(&mb_out.stdout).trim().to_string();
        let (before, b_exists) = git_load_revision(&repo_root, &base_sha, &rel_path)?;
        let (after, a_exists) = git_load_revision(&repo_root, right, &rel_path)?;
        if !b_exists && !a_exists {
            return Err((
                format!(
                    "File '{}' was not found in merge-base({}) or '{}'",
                    rel_path, rev_spec, right
                ),
                EXIT_IO_ERROR,
            ));
        }
        let default_before = format!("{file_str} ({left}...{right} base)");
        let default_after = format!("{file_str} ({right})");
        return Ok(DiffInputs {
            before,
            after,
            before_label: args.label_before.clone().unwrap_or(default_before),
            after_label: args.label_after.clone().unwrap_or(default_after),
        });
    }

    if let Some((left_raw, right_raw)) = rev_spec.split_once("..") {
        let left = if left_raw.is_empty() {
            "HEAD"
        } else {
            left_raw
        };
        let right = if right_raw.is_empty() {
            "HEAD"
        } else {
            right_raw
        };
        let (before, b_exists) = git_load_revision(&repo_root, left, &rel_path)?;
        let (after, a_exists) = git_load_revision(&repo_root, right, &rel_path)?;
        if !b_exists && !a_exists {
            return Err((
                format!(
                    "File '{}' was not found in revisions '{}' or '{}'",
                    rel_path, left, right
                ),
                EXIT_IO_ERROR,
            ));
        }
        let default_before = format!("{file_str} ({left})");
        let default_after = format!("{file_str} ({right})");
        return Ok(DiffInputs {
            before,
            after,
            before_label: args.label_before.clone().unwrap_or(default_before),
            after_label: args.label_after.clone().unwrap_or(default_after),
        });
    }

    let (before, b_exists) = git_load_revision(&repo_root, rev_spec, &rel_path)?;
    let (after, a_exists) = if Path::new(file_str).exists() {
        let wb = WorkbookManager::load_file(file_str).map_err(|e| (e, EXIT_IO_ERROR))?;
        (wb, true)
    } else if b_exists {
        (WorkbookManager::default(), false)
    } else {
        return Err((
            format!(
                "File '{}' was not found in revision '{}' or the working tree",
                file_str, rev_spec
            ),
            EXIT_IO_ERROR,
        ));
    };

    let default_before = if b_exists {
        format!("{file_str} ({rev_spec})")
    } else {
        "/dev/null".to_string()
    };
    let default_after = if a_exists {
        format!("{file_str} (working tree)")
    } else {
        "/dev/null".to_string()
    };

    Ok(DiffInputs {
        before,
        after,
        before_label: args.label_before.clone().unwrap_or(default_before),
        after_label: args.label_after.clone().unwrap_or(default_after),
    })
}

pub fn resolve_color(choice: ColorChoice) -> bool {
    match choice {
        ColorChoice::Always => true,
        ColorChoice::Never => false,
        ColorChoice::Auto => {
            if std::env::var_os("NO_COLOR").is_some_and(|v| !v.is_empty()) {
                return false;
            }
            if std::env::var_os("CLICOLOR_FORCE").is_some_and(|v| !v.is_empty() && v != "0") {
                return true;
            }
            std::io::stdout().is_terminal()
        }
    }
}

struct Palette {
    enabled: bool,
}

impl Palette {
    fn new(enabled: bool) -> Self {
        Self { enabled }
    }

    fn paint(&self, code: &str, text: &str) -> String {
        if self.enabled {
            format!("\x1b[{code}m{text}\x1b[0m")
        } else {
            text.to_string()
        }
    }

    fn red(&self, text: &str) -> String {
        self.paint("31", text)
    }

    fn green(&self, text: &str) -> String {
        self.paint("32", text)
    }

    fn yellow(&self, text: &str) -> String {
        self.paint("33", text)
    }

    fn cyan(&self, text: &str) -> String {
        self.paint("36", text)
    }

    fn bold(&self, text: &str) -> String {
        self.paint("1", text)
    }

    fn dim(&self, text: &str) -> String {
        self.paint("2", text)
    }
}

pub fn render_diff(
    diff: &WorkbookDiff,
    before_label: &str,
    after_label: &str,
    format: DiffFormat,
    color: bool,
    quiet: bool,
) -> String {
    match format {
        DiffFormat::Json => render_json(diff, before_label, after_label),
        DiffFormat::Text => render_text(diff, before_label, after_label, color, quiet),
        DiffFormat::Table => render_table(diff, before_label, after_label, color, quiet),
        DiffFormat::Summary => render_summary(diff, before_label, after_label, color, quiet),
    }
}

fn format_snapshot_compact(snap: &CellSnapshot) -> String {
    if let Some(ref formula) = snap.formula {
        if snap.display.is_empty() || snap.display == *formula {
            formula.clone()
        } else {
            format!("{formula} ({})", snap.display)
        }
    } else if matches!(snap.value, ResultData::String(_)) {
        format!("\"{}\"", snap.display)
    } else if snap.display.is_empty() {
        snap.raw.clone()
    } else {
        snap.display.clone()
    }
}

fn format_cell_tags(cell: &CellDiff) -> String {
    let mut tags = Vec::new();
    if cell.formula_changed {
        tags.push("formula");
    }
    if cell.value_changed {
        tags.push("value");
    }
    if cell.type_changed {
        tags.push("type");
    }
    if cell.style_changed {
        tags.push("style");
    }
    if tags.is_empty() {
        String::new()
    } else {
        format!("[{}]", tags.join(", "))
    }
}

fn format_property_changes(changes: &[PropertyChange]) -> String {
    changes
        .iter()
        .map(|c| {
            let b = c.before.as_deref().unwrap_or("none");
            let a = c.after.as_deref().unwrap_or("none");
            format!("{} {b} -> {a}", c.field)
        })
        .collect::<Vec<_>>()
        .join(", ")
}

fn format_a1_range(sr: usize, sc: usize, er: usize, ec: usize) -> String {
    format!(
        "{}{}:{}{}",
        col_idx_to_letters(sc),
        sr + 1,
        col_idx_to_letters(ec),
        er + 1
    )
}

fn format_axis_diff(prefix: &str, label: &str, d: &AxisDiff) -> String {
    let mut parts = Vec::new();
    if d.before_size != d.after_size {
        let b = d
            .before_size
            .map(|v| format!("{v}"))
            .unwrap_or_else(|| "default".to_string());
        let a = d
            .after_size
            .map(|v| format!("{v}"))
            .unwrap_or_else(|| "default".to_string());
        parts.push(format!("size {b} -> {a}"));
    }
    if d.before_hidden != d.after_hidden {
        parts.push(format!("hidden {} -> {}", d.before_hidden, d.after_hidden));
    }
    format!("{prefix} {label}: {}", parts.join(", "))
}

fn object_symbol(kind: ObjectChangeKind, pal: &Palette) -> String {
    match kind {
        ObjectChangeKind::Added => pal.green("+"),
        ObjectChangeKind::Removed => pal.red("-"),
        ObjectChangeKind::Modified => pal.yellow("~"),
    }
}

fn render_object_line<T>(noun: &str, obj: &ObjectDiff<T>, pal: &Palette) -> String {
    let sym = object_symbol(obj.kind, pal);
    match obj.kind {
        ObjectChangeKind::Added => format!("  {sym} {noun} \"{}\" (added)", obj.name),
        ObjectChangeKind::Removed => format!("  {sym} {noun} \"{}\" (removed)", obj.name),
        ObjectChangeKind::Modified => {
            let details = format_property_changes(&obj.changes);
            if details.is_empty() {
                format!("  {sym} {noun} \"{}\" (modified)", obj.name)
            } else {
                format!("  {sym} {noun} \"{}\": {details}", obj.name)
            }
        }
    }
}

fn render_vba_module(vba: &VbaModuleDiff, pal: &Palette, out: &mut String) {
    let sym = object_symbol(vba.kind, pal);
    let kind_label = vba
        .after_kind
        .or(vba.before_kind)
        .map(|k| format!(" ({k:?})"))
        .unwrap_or_default();
    let status = match vba.kind {
        ObjectChangeKind::Added => "added",
        ObjectChangeKind::Removed => "removed",
        ObjectChangeKind::Modified => "modified",
    };
    out.push_str(&format!(
        "  {sym} macro \"{}\"{kind_label} ({status})\n",
        vba.name
    ));
    if vba.before_kind != vba.after_kind && vba.kind == ObjectChangeKind::Modified {
        out.push_str(&format!(
            "    kind {:?} -> {:?}\n",
            vba.before_kind, vba.after_kind
        ));
    }
    if vba.before_bound_sheet != vba.after_bound_sheet && vba.kind == ObjectChangeKind::Modified {
        out.push_str(&format!(
            "    bound_sheet {} -> {}\n",
            vba.before_bound_sheet.as_deref().unwrap_or("none"),
            vba.after_bound_sheet.as_deref().unwrap_or("none")
        ));
    }
    for hunk in &vba.source_hunks {
        let header = format!(
            "@@ -{},{} +{},{} @@",
            hunk.before_start, hunk.before_count, hunk.after_start, hunk.after_count
        );
        out.push_str(&format!("    {}\n", pal.cyan(&header)));
        for line in &hunk.lines {
            let rendered = match line.kind {
                TextDiffLineKind::Context => format!(" {}", line.text),
                TextDiffLineKind::Added => pal.green(&format!("+{}", line.text)),
                TextDiffLineKind::Removed => pal.red(&format!("-{}", line.text)),
            };
            out.push_str(&format!("    {rendered}\n"));
        }
    }
}

fn render_text(
    diff: &WorkbookDiff,
    before_label: &str,
    after_label: &str,
    color: bool,
    quiet: bool,
) -> String {
    if !diff.has_changes() {
        return if quiet {
            String::new()
        } else {
            "No differences found.\n".to_string()
        };
    }

    let pal = Palette::new(color);
    let mut out = String::new();

    out.push_str(&format!("{}\n", pal.red(&format!("--- {before_label}"))));
    out.push_str(&format!("{}\n", pal.green(&format!("+++ {after_label}"))));

    if !diff.workbook_properties.is_empty() {
        out.push('\n');
        out.push_str(&format!("{}\n", pal.bold("Workbook properties:")));
        for prop in &diff.workbook_properties {
            let b = prop.before.as_deref().unwrap_or("none");
            let a = prop.after.as_deref().unwrap_or("none");
            out.push_str(&format!(
                "  {} {}: {b} -> {a}\n",
                pal.yellow("~"),
                prop.field
            ));
        }
    }

    for sheet in &diff.sheets {
        out.push('\n');
        match sheet.status {
            SheetDiffStatus::Added => {
                let (r, c) = sheet.after_dimensions.unwrap_or((0, 0));
                out.push_str(&format!(
                    "{}\n",
                    pal.green(&format!(
                        "Sheet \"{}\" (added: {r} rows x {c} cols)",
                        sheet.name
                    ))
                ));
            }
            SheetDiffStatus::Removed => {
                let (r, c) = sheet.before_dimensions.unwrap_or((0, 0));
                out.push_str(&format!(
                    "{}\n",
                    pal.red(&format!(
                        "Sheet \"{}\" (removed: {r} rows x {c} cols)",
                        sheet.name
                    ))
                ));
            }
            SheetDiffStatus::Reordered => {
                let b_idx = sheet.before_index.map(|i| i + 1).unwrap_or(0);
                let a_idx = sheet.after_index.map(|i| i + 1).unwrap_or(0);
                out.push_str(&format!(
                    "{}\n",
                    pal.cyan(&format!(
                        "Sheet \"{}\" (reordered: tab #{b_idx} -> #{a_idx})",
                        sheet.name
                    ))
                ));
            }
            SheetDiffStatus::Modified => {
                let mut counts = Vec::new();
                if sheet.total_cell_changes > 0 {
                    counts.push(format!("{} cell(s)", sheet.total_cell_changes));
                }
                if !sheet.tables.is_empty() {
                    counts.push(format!("{} table(s)", sheet.tables.len()));
                }
                if !sheet.comments.is_empty() {
                    counts.push(format!("{} comment(s)", sheet.comments.len()));
                }
                if !sheet.hyperlinks.is_empty() {
                    counts.push(format!("{} hyperlink(s)", sheet.hyperlinks.len()));
                }
                if !sheet.data_validations.is_empty() {
                    counts.push(format!("{} validation(s)", sheet.data_validations.len()));
                }
                if !sheet.conditional_formats.is_empty() {
                    counts.push(format!(
                        "{} conditional format(s)",
                        sheet.conditional_formats.len()
                    ));
                }
                let layout_n =
                    sheet.merged_cells.len() + sheet.row_changes.len() + sheet.col_changes.len();
                if layout_n > 0 {
                    counts.push(format!("{layout_n} layout"));
                }
                if !sheet.metadata_changes.is_empty() {
                    counts.push(format!("{} metadata", sheet.metadata_changes.len()));
                }
                let header = format!("Sheet \"{}\" (modified: {})", sheet.name, counts.join(", "));
                out.push_str(&format!("{}\n", pal.cyan(&pal.bold(&header))));

                for prop in &sheet.metadata_changes {
                    let b = prop.before.as_deref().unwrap_or("none");
                    let a = prop.after.as_deref().unwrap_or("none");
                    out.push_str(&format!(
                        "  {} {}: {b} -> {a}\n",
                        pal.yellow("~"),
                        prop.field
                    ));
                }

                for cell in &sheet.cells {
                    let coord = cell.a1_ref();
                    match cell.kind {
                        CellDiffKind::Added => {
                            let val = cell
                                .after
                                .as_ref()
                                .map(format_snapshot_compact)
                                .unwrap_or_default();
                            out.push_str(&format!(
                                "  {} {:<6} {}\n",
                                pal.green("+"),
                                coord,
                                pal.green(&val)
                            ));
                        }
                        CellDiffKind::Removed => {
                            let val = cell
                                .before
                                .as_ref()
                                .map(format_snapshot_compact)
                                .unwrap_or_default();
                            out.push_str(&format!(
                                "  {} {:<6} {}\n",
                                pal.red("-"),
                                coord,
                                pal.red(&val)
                            ));
                        }
                        CellDiffKind::Modified => {
                            let b_val = cell
                                .before
                                .as_ref()
                                .map(format_snapshot_compact)
                                .unwrap_or_default();
                            let a_val = cell
                                .after
                                .as_ref()
                                .map(format_snapshot_compact)
                                .unwrap_or_default();
                            let tags = format_cell_tags(cell);
                            let tag_suffix = if tags.is_empty() {
                                String::new()
                            } else {
                                format!("  {}", pal.dim(&tags))
                            };
                            out.push_str(&format!(
                                "  {} {:<6} {} -> {}{}\n",
                                pal.yellow("~"),
                                coord,
                                pal.red(&b_val),
                                pal.green(&a_val),
                                tag_suffix
                            ));
                            if !cell.style_changes.is_empty() {
                                out.push_str(&format!(
                                    "           {}\n",
                                    pal.dim(&format!(
                                        "style: {}",
                                        format_property_changes(&cell.style_changes)
                                    ))
                                ));
                            }
                        }
                        CellDiffKind::StyleOnly => {
                            let details = format_property_changes(&cell.style_changes);
                            out.push_str(&format!(
                                "  {} {:<6} {}\n",
                                pal.yellow("~"),
                                coord,
                                pal.dim(&format!("[style: {details}]"))
                            ));
                        }
                    }
                }

                if sheet.cells_truncated {
                    let omitted = sheet.total_cell_changes.saturating_sub(sheet.cells.len());
                    out.push_str(&format!(
                        "  {}\n",
                        pal.dim(&format!("... {omitted} more cell change(s) omitted"))
                    ));
                }

                for t in &sheet.tables {
                    out.push_str(&format!("{}\n", render_object_line("table", t, &pal)));
                }
                for m in &sheet.merged_cells {
                    let rng = format_a1_range(
                        m.item.start_row,
                        m.item.start_col,
                        m.item.end_row,
                        m.item.end_col,
                    );
                    let (sym, label) = match m.kind {
                        SetChangeKind::Added => (pal.green("+"), "added"),
                        SetChangeKind::Removed => (pal.red("-"), "removed"),
                    };
                    out.push_str(&format!("  {sym} merged_cells {rng} ({label})\n"));
                }
                for c in &sheet.comments {
                    out.push_str(&format!("{}\n", render_object_line("comment", c, &pal)));
                }
                for h in &sheet.hyperlinks {
                    out.push_str(&format!("{}\n", render_object_line("hyperlink", h, &pal)));
                }
                for dv in &sheet.data_validations {
                    out.push_str(&format!(
                        "{}\n",
                        render_object_line("data_validation", dv, &pal)
                    ));
                }
                for cf in &sheet.conditional_formats {
                    out.push_str(&format!(
                        "{}\n",
                        render_object_line("conditional_format", cf, &pal)
                    ));
                }
                for r in &sheet.row_changes {
                    let line = format_axis_diff("row", &(r.index + 1).to_string(), r);
                    out.push_str(&format!("  {} {line}\n", pal.yellow("~")));
                }
                for c in &sheet.col_changes {
                    let line = format_axis_diff("col", &col_idx_to_letters(c.index), c);
                    out.push_str(&format!("  {} {line}\n", pal.yellow("~")));
                }
            }
        }
    }

    let has_wb_objects = !diff.defined_names.is_empty()
        || !diff.charts.is_empty()
        || !diff.pivot_tables.is_empty()
        || !diff.vba_modules.is_empty();
    if has_wb_objects {
        out.push('\n');
        out.push_str(&format!("{}\n", pal.bold("Workbook objects:")));
        for dn in &diff.defined_names {
            out.push_str(&format!(
                "{}\n",
                render_object_line("defined_name", dn, &pal)
            ));
        }
        for ch in &diff.charts {
            out.push_str(&format!("{}\n", render_object_line("chart", ch, &pal)));
        }
        for pv in &diff.pivot_tables {
            out.push_str(&format!("{}\n", render_object_line("pivot", pv, &pal)));
        }
        for vba in &diff.vba_modules {
            render_vba_module(vba, &pal, &mut out);
        }
    }

    let summary = diff.summary();
    out.push('\n');
    out.push_str(&format_summary_footer(&summary, &pal));
    out.push('\n');
    out
}

fn format_summary_footer(summary: &visi_core::core::diff::DiffSummary, pal: &Palette) -> String {
    let mut parts = Vec::new();
    let mut sheet_parts = Vec::new();
    if summary.sheets_added > 0 {
        sheet_parts.push(format!("{} added", summary.sheets_added));
    }
    if summary.sheets_removed > 0 {
        sheet_parts.push(format!("{} removed", summary.sheets_removed));
    }
    if summary.sheets_modified > 0 {
        sheet_parts.push(format!("{} modified", summary.sheets_modified));
    }
    if summary.sheets_reordered > 0 {
        sheet_parts.push(format!("{} reordered", summary.sheets_reordered));
    }
    if !sheet_parts.is_empty() {
        parts.push(format!("sheets: {}", sheet_parts.join(", ")));
    }
    if summary.total_cell_changes > 0 {
        parts.push(format!(
            "cells: {} (+{} -{} ~{}{})",
            summary.total_cell_changes,
            summary.cells_added,
            summary.cells_removed,
            summary.cells_modified,
            if summary.cells_style_only > 0 {
                format!(" {} style", summary.cells_style_only)
            } else {
                String::new()
            }
        ));
    }
    let obj_total = summary.total_object_changes();
    if obj_total > 0 {
        parts.push(format!("objects: {obj_total}"));
    }
    if summary.layout_changes > 0 {
        parts.push(format!("layout: {}", summary.layout_changes));
    }
    if summary.property_changes > 0 {
        parts.push(format!("properties: {}", summary.property_changes));
    }
    pal.dim(&format!("Summary: {}", parts.join("; ")))
}

fn render_ascii_box_table(headers: &[&str], rows: &[Vec<String>]) -> String {
    let mut widths: Vec<usize> = headers.iter().map(|h| h.chars().count()).collect();
    for row in rows {
        for (i, cell) in row.iter().enumerate() {
            if i < widths.len() {
                widths[i] = widths[i].max(cell.chars().count());
            }
        }
    }

    let make_sep = || {
        let mut s = String::from("+");
        for w in &widths {
            s.push_str(&"-".repeat(*w + 2));
            s.push('+');
        }
        s.push('\n');
        s
    };

    let mut out = String::new();
    out.push_str(&make_sep());
    out.push('|');
    for (i, h) in headers.iter().enumerate() {
        out.push_str(&format!(" {:<width$} |", h, width = widths[i]));
    }
    out.push('\n');
    out.push_str(&make_sep());
    for row in rows {
        out.push('|');
        for (i, cell) in row.iter().enumerate() {
            if i < widths.len() {
                out.push_str(&format!(" {:<width$} |", cell, width = widths[i]));
            }
        }
        out.push('\n');
    }
    out.push_str(&make_sep());
    out
}

fn render_table(
    diff: &WorkbookDiff,
    before_label: &str,
    after_label: &str,
    color: bool,
    quiet: bool,
) -> String {
    if !diff.has_changes() {
        return if quiet {
            String::new()
        } else {
            "No differences found.\n".to_string()
        };
    }

    let pal = Palette::new(color);
    let mut out = String::new();
    out.push_str(&format!("Before: {before_label}\n"));
    out.push_str(&format!("After:  {after_label}\n"));

    for sheet in &diff.sheets {
        out.push('\n');
        match sheet.status {
            SheetDiffStatus::Added => {
                let (r, c) = sheet.after_dimensions.unwrap_or((0, 0));
                out.push_str(&format!(
                    "{}\n",
                    pal.green(&format!("Sheet: {} (added, {r}x{c})", sheet.name))
                ));
            }
            SheetDiffStatus::Removed => {
                let (r, c) = sheet.before_dimensions.unwrap_or((0, 0));
                out.push_str(&format!(
                    "{}\n",
                    pal.red(&format!("Sheet: {} (removed, {r}x{c})", sheet.name))
                ));
            }
            SheetDiffStatus::Reordered => {
                let b_idx = sheet.before_index.map(|i| i + 1).unwrap_or(0);
                let a_idx = sheet.after_index.map(|i| i + 1).unwrap_or(0);
                out.push_str(&format!(
                    "{}\n",
                    pal.cyan(&format!(
                        "Sheet: {} (reordered, #{b_idx} -> #{a_idx})",
                        sheet.name
                    ))
                ));
            }
            SheetDiffStatus::Modified => {
                out.push_str(&format!(
                    "{}\n",
                    pal.cyan(&pal.bold(&format!("Sheet: {}", sheet.name)))
                ));
                if !sheet.cells.is_empty() {
                    let rows: Vec<Vec<String>> = sheet
                        .cells
                        .iter()
                        .map(|cell| {
                            let change = match cell.kind {
                                CellDiffKind::Added => "+",
                                CellDiffKind::Removed => "-",
                                CellDiffKind::Modified | CellDiffKind::StyleOnly => "~",
                            };
                            let before_val = cell
                                .before
                                .as_ref()
                                .map(format_snapshot_compact)
                                .unwrap_or_default();
                            let after_val = cell
                                .after
                                .as_ref()
                                .map(format_snapshot_compact)
                                .unwrap_or_default();
                            let details = match cell.kind {
                                CellDiffKind::Added => "added".to_string(),
                                CellDiffKind::Removed => "removed".to_string(),
                                CellDiffKind::StyleOnly => {
                                    format_property_changes(&cell.style_changes)
                                }
                                CellDiffKind::Modified => {
                                    let mut parts = Vec::new();
                                    if cell.formula_changed {
                                        parts.push("formula".to_string());
                                    }
                                    if cell.value_changed {
                                        parts.push("value".to_string());
                                    }
                                    if cell.type_changed {
                                        parts.push("type".to_string());
                                    }
                                    if cell.style_changed {
                                        parts.push(format!(
                                            "style({})",
                                            format_property_changes(&cell.style_changes)
                                        ));
                                    }
                                    parts.join(", ")
                                }
                            };
                            vec![
                                cell.a1_ref(),
                                change.to_string(),
                                before_val,
                                after_val,
                                details,
                            ]
                        })
                        .collect();
                    out.push_str(&render_ascii_box_table(
                        &["Cell", "Change", "Before", "After", "Details"],
                        &rows,
                    ));
                    if sheet.cells_truncated {
                        let omitted = sheet.total_cell_changes.saturating_sub(sheet.cells.len());
                        out.push_str(&format!("... {omitted} more cell change(s) omitted\n"));
                    }
                }

                let mut obj_rows: Vec<Vec<String>> = Vec::new();
                for p in &sheet.metadata_changes {
                    obj_rows.push(vec![
                        "metadata".to_string(),
                        p.field.clone(),
                        "~".to_string(),
                        format!(
                            "{} -> {}",
                            p.before.as_deref().unwrap_or("none"),
                            p.after.as_deref().unwrap_or("none")
                        ),
                    ]);
                }
                push_object_rows(&mut obj_rows, "table", &sheet.tables);
                push_object_rows(&mut obj_rows, "comment", &sheet.comments);
                push_object_rows(&mut obj_rows, "hyperlink", &sheet.hyperlinks);
                push_object_rows(&mut obj_rows, "validation", &sheet.data_validations);
                push_object_rows(&mut obj_rows, "cond_format", &sheet.conditional_formats);
                for m in &sheet.merged_cells {
                    obj_rows.push(vec![
                        "merged".to_string(),
                        format_a1_range(
                            m.item.start_row,
                            m.item.start_col,
                            m.item.end_row,
                            m.item.end_col,
                        ),
                        match m.kind {
                            SetChangeKind::Added => "+".to_string(),
                            SetChangeKind::Removed => "-".to_string(),
                        },
                        String::new(),
                    ]);
                }
                for r in &sheet.row_changes {
                    obj_rows.push(vec![
                        "row".to_string(),
                        (r.index + 1).to_string(),
                        "~".to_string(),
                        format_axis_diff("row", &(r.index + 1).to_string(), r),
                    ]);
                }
                for c in &sheet.col_changes {
                    let col_lbl = col_idx_to_letters(c.index);
                    obj_rows.push(vec![
                        "col".to_string(),
                        col_lbl.clone(),
                        "~".to_string(),
                        format_axis_diff("col", &col_lbl, c),
                    ]);
                }
                if !obj_rows.is_empty() {
                    out.push_str(&render_ascii_box_table(
                        &["Kind", "Target", "Change", "Details"],
                        &obj_rows,
                    ));
                }
            }
        }
    }

    let mut wb_rows: Vec<Vec<String>> = Vec::new();
    for p in &diff.workbook_properties {
        wb_rows.push(vec![
            "property".to_string(),
            p.field.clone(),
            "~".to_string(),
            format!(
                "{} -> {}",
                p.before.as_deref().unwrap_or("none"),
                p.after.as_deref().unwrap_or("none")
            ),
        ]);
    }
    push_object_rows(&mut wb_rows, "defined_name", &diff.defined_names);
    push_object_rows(&mut wb_rows, "chart", &diff.charts);
    push_object_rows(&mut wb_rows, "pivot", &diff.pivot_tables);
    for vba in &diff.vba_modules {
        wb_rows.push(vec![
            "macro".to_string(),
            vba.name.clone(),
            match vba.kind {
                ObjectChangeKind::Added => "+".to_string(),
                ObjectChangeKind::Removed => "-".to_string(),
                ObjectChangeKind::Modified => "~".to_string(),
            },
            format!("{} hunk(s)", vba.source_hunks.len()),
        ]);
    }
    if !wb_rows.is_empty() {
        out.push('\n');
        out.push_str(&format!("{}\n", pal.bold("Workbook objects:")));
        out.push_str(&render_ascii_box_table(
            &["Kind", "Name", "Change", "Details"],
            &wb_rows,
        ));
    }

    out
}

fn push_object_rows<T>(rows: &mut Vec<Vec<String>>, kind_label: &str, items: &[ObjectDiff<T>]) {
    for item in items {
        let sym = match item.kind {
            ObjectChangeKind::Added => "+",
            ObjectChangeKind::Removed => "-",
            ObjectChangeKind::Modified => "~",
        };
        let details = match item.kind {
            ObjectChangeKind::Added => "added".to_string(),
            ObjectChangeKind::Removed => "removed".to_string(),
            ObjectChangeKind::Modified => format_property_changes(&item.changes),
        };
        rows.push(vec![
            kind_label.to_string(),
            item.name.clone(),
            sym.to_string(),
            details,
        ]);
    }
}

fn render_summary(
    diff: &WorkbookDiff,
    before_label: &str,
    after_label: &str,
    color: bool,
    quiet: bool,
) -> String {
    if !diff.has_changes() {
        return if quiet {
            String::new()
        } else {
            "No differences found.\n".to_string()
        };
    }

    let pal = Palette::new(color);
    let summary = diff.summary();
    let mut out = String::new();
    out.push_str(&format!("{before_label} -> {after_label}\n"));
    out.push_str(&format!(
        "Sheets: {} {} {} ({} reordered)\n",
        pal.green(&format!("+{}", summary.sheets_added)),
        pal.red(&format!("-{}", summary.sheets_removed)),
        pal.yellow(&format!("~{}", summary.sheets_modified)),
        summary.sheets_reordered
    ));

    for sheet in &diff.sheets {
        match sheet.status {
            SheetDiffStatus::Added => {
                let (r, c) = sheet.after_dimensions.unwrap_or((0, 0));
                out.push_str(&format!(
                    "  {:<20} {}\n",
                    sheet.name,
                    pal.green(&format!("added ({r}x{c})"))
                ));
            }
            SheetDiffStatus::Removed => {
                let (r, c) = sheet.before_dimensions.unwrap_or((0, 0));
                out.push_str(&format!(
                    "  {:<20} {}\n",
                    sheet.name,
                    pal.red(&format!("removed ({r}x{c})"))
                ));
            }
            SheetDiffStatus::Reordered => {
                let b_idx = sheet.before_index.map(|i| i + 1).unwrap_or(0);
                let a_idx = sheet.after_index.map(|i| i + 1).unwrap_or(0);
                out.push_str(&format!(
                    "  {:<20} {}\n",
                    sheet.name,
                    pal.cyan(&format!("reordered (#{b_idx} -> #{a_idx})"))
                ));
            }
            SheetDiffStatus::Modified => {
                let mut added = 0usize;
                let mut removed = 0usize;
                let mut modified = 0usize;
                let mut style_only = 0usize;
                for c in &sheet.cells {
                    match c.kind {
                        CellDiffKind::Added => added += 1,
                        CellDiffKind::Removed => removed += 1,
                        CellDiffKind::Modified => modified += 1,
                        CellDiffKind::StyleOnly => style_only += 1,
                    }
                }
                let mut parts = Vec::new();
                if sheet.total_cell_changes > 0 {
                    let mut cell_str = format!("+{added} -{removed} ~{modified}");
                    if style_only > 0 {
                        cell_str.push_str(&format!(" ({style_only} style)"));
                    }
                    if sheet.cells_truncated {
                        cell_str.push_str(&format!(" [{} total]", sheet.total_cell_changes));
                    }
                    parts.push(format!("{cell_str} cells"));
                }
                if !sheet.tables.is_empty() {
                    parts.push(format!("~{} table(s)", sheet.tables.len()));
                }
                if !sheet.comments.is_empty() {
                    parts.push(format!("~{} comment(s)", sheet.comments.len()));
                }
                if !sheet.hyperlinks.is_empty() {
                    parts.push(format!("~{} hyperlink(s)", sheet.hyperlinks.len()));
                }
                if !sheet.data_validations.is_empty() {
                    parts.push(format!("~{} validation(s)", sheet.data_validations.len()));
                }
                if !sheet.conditional_formats.is_empty() {
                    parts.push(format!(
                        "~{} cond_format(s)",
                        sheet.conditional_formats.len()
                    ));
                }
                let layout_n =
                    sheet.merged_cells.len() + sheet.row_changes.len() + sheet.col_changes.len();
                if layout_n > 0 {
                    parts.push(format!("~{layout_n} layout"));
                }
                if !sheet.metadata_changes.is_empty() {
                    parts.push(format!("~{} metadata", sheet.metadata_changes.len()));
                }
                out.push_str(&format!("  {:<20} {}\n", sheet.name, parts.join(", ")));
            }
        }
    }

    let mut obj_parts = Vec::new();
    if summary.defined_names_changed > 0 {
        obj_parts.push(format!("{} defined name(s)", summary.defined_names_changed));
    }
    if summary.charts_changed > 0 {
        obj_parts.push(format!("{} chart(s)", summary.charts_changed));
    }
    if summary.pivot_tables_changed > 0 {
        obj_parts.push(format!("{} pivot(s)", summary.pivot_tables_changed));
    }
    if summary.vba_modules_changed > 0 {
        obj_parts.push(format!("{} macro(s)", summary.vba_modules_changed));
    }
    if !obj_parts.is_empty() {
        out.push_str(&format!("Objects: {}\n", obj_parts.join(", ")));
    }
    if !diff.workbook_properties.is_empty() {
        out.push_str(&format!(
            "Workbook properties: {}\n",
            format_property_changes(&diff.workbook_properties)
        ));
    }

    out
}

fn sheet_to_json(sheet: &SheetDiff) -> Value {
    let cells: Vec<Value> = sheet
        .cells
        .iter()
        .map(|cell| {
            json!({
                "cell": cell.a1_ref(),
                "row": cell.row + 1,
                "col": col_idx_to_letters(cell.col),
                "kind": cell.kind,
                "value_changed": cell.value_changed,
                "formula_changed": cell.formula_changed,
                "type_changed": cell.type_changed,
                "style_changed": cell.style_changed,
                "before": cell.before,
                "after": cell.after,
                "style_changes": cell.style_changes,
            })
        })
        .collect();

    let row_changes: Vec<Value> = sheet
        .row_changes
        .iter()
        .map(|r| {
            json!({
                "row": r.index + 1,
                "before_size": r.before_size,
                "after_size": r.after_size,
                "before_hidden": r.before_hidden,
                "after_hidden": r.after_hidden,
            })
        })
        .collect();

    let col_changes: Vec<Value> = sheet
        .col_changes
        .iter()
        .map(|c| {
            json!({
                "col": col_idx_to_letters(c.index),
                "before_size": c.before_size,
                "after_size": c.after_size,
                "before_hidden": c.before_hidden,
                "after_hidden": c.after_hidden,
            })
        })
        .collect();

    json!({
        "name": sheet.name,
        "before_name": sheet.before_name,
        "after_name": sheet.after_name,
        "status": sheet.status,
        "before_index": sheet.before_index.map(|i| i + 1),
        "after_index": sheet.after_index.map(|i| i + 1),
        "before_dimensions": sheet.before_dimensions,
        "after_dimensions": sheet.after_dimensions,
        "metadata_changes": sheet.metadata_changes,
        "cells": cells,
        "total_cell_changes": sheet.total_cell_changes,
        "cells_truncated": sheet.cells_truncated,
        "tables": sheet.tables,
        "merged_cells": sheet.merged_cells,
        "comments": sheet.comments,
        "hyperlinks": sheet.hyperlinks,
        "data_validations": sheet.data_validations,
        "conditional_formats": sheet.conditional_formats,
        "row_changes": row_changes,
        "col_changes": col_changes,
    })
}

fn render_json(diff: &WorkbookDiff, before_label: &str, after_label: &str) -> String {
    let summary = diff.summary();
    let sheets: Vec<Value> = diff.sheets.iter().map(sheet_to_json).collect();
    let payload = json!({
        "before": before_label,
        "after": after_label,
        "has_changes": diff.has_changes(),
        "summary": summary,
        "workbook_properties": diff.workbook_properties,
        "sheets": sheets,
        "defined_names": diff.defined_names,
        "charts": diff.charts,
        "pivot_tables": diff.pivot_tables,
        "vba_modules": diff.vba_modules,
    });
    let mut s = serde_json::to_string_pretty(&payload).unwrap_or_else(|_| "{}".to_string());
    s.push('\n');
    s
}
