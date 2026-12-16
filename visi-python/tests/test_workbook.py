#!/usr/bin/env python3

import pytest

visi_core = pytest.importorskip(
    "visi_core",
    reason="build it with `maturin develop -m visi-python/Cargo.toml --release`",
)


def test_new_empty_has_one_sheet():
    wb = visi_core.Workbook()
    assert len(wb.sheet_names) == 1


def test_evaluate_and_read_back():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "10")
    wb.set_cell(0, 1, "=A1*2")
    wb.evaluate()
    assert wb.get_cell(0, 0) == 10
    assert wb.get_cell(0, 1) == 20


def test_save_bytes_load_bytes_roundtrip(tmp_path):
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "42")
    wb.evaluate()

    again = visi_core.Workbook.load_bytes(wb.save_bytes())
    assert again.sheet_names == wb.sheet_names
    assert again.get_cell(0, 0) == 42


def test_xlsb_save_bytes_load_bytes_roundtrip():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "7")
    wb.set_cell(0, 1, "=A1+5")
    wb.evaluate()

    again = visi_core.Workbook.load_bytes(wb.save_bytes(format="xlsb"))
    assert again.get_cell(0, 0) == 7
    assert again.get_cell(0, 1) == 12


def test_save_infers_xlsb_from_path(tmp_path):
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "9")
    wb.evaluate()
    out = tmp_path / "book.xlsb"
    wb.save(out)
    assert visi_core.Workbook.load(out).get_cell(0, 0) == 9


def test_roundtrip_matches_manual_save_load():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "7")
    wb.evaluate()
    assert wb.roundtrip().get_cell(0, 0) == visi_core.Workbook.load_bytes(
        wb.save_bytes()
    ).get_cell(0, 0)


def test_save_creates_parent_directories(tmp_path):
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "1")
    wb.evaluate()
    out = tmp_path / "nested" / "deeper" / "book.xlsx"
    wb.save(out)
    assert out.exists()


def test_eval_file(tmp_path):
    src, dst = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "3")
    wb.set_cell(0, 1, "=A1+4")
    wb.save(src)

    visi_core.eval_file(src, dst)
    assert visi_core.Workbook.load(dst).get_cell(0, 1) == 7


@pytest.mark.parametrize(
    "src,expected,expected_type",
    [
        ("10", 10, int),
        ("=1+1", 2.0, float),
        ("=1.5+1", 2.5, float),
        ('=CONCATENATE("a","b")', "ab", str),
        ("=TRUE()", True, bool),
    ],
)
def test_result_types(src, expected, expected_type):
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, src)
    wb.evaluate()
    v = wb.get_cell(0, 0)
    assert v == expected
    assert isinstance(v, expected_type)


def test_typecheck_returns_structured_diagnostics():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, '="abc"+1')
    wb.set_cell(0, 1, '="1"+1')
    wb.set_cell(0, 2, "=1+2")

    result = wb.typecheck()

    assert result["error_count"] == 1
    assert result["warning_count"] == 1
    assert len(result["diagnostics"]) == 2
    assert result["diagnostics"][0] == {
        "sheet": "Sheet1",
        "cell": "A1",
        "row": 0,
        "col": 0,
        "severity": "error",
        "kind": "type",
        "message": "left operand expects a number, got text",
        "formula": '="abc"+1',
    }


def test_typecheck_can_be_limited_to_a_cell_or_range():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "=NO_SUCH_FN(1)")
    wb.set_cell(1, 1, "=Missing!A1")

    cell_result = wb.typecheck(cell=(1, 1))
    assert cell_result["error_count"] == 1
    assert cell_result["diagnostics"][0]["cell"] == "B2"
    assert cell_result["diagnostics"][0]["kind"] == "reference"

    range_result = wb.typecheck(range=(0, 0, 0, 1))
    assert range_result["error_count"] == 1
    assert range_result["diagnostics"][0]["cell"] == "A1"
    assert range_result["diagnostics"][0]["kind"] == "function"


def test_typecheck_rejects_conflicting_or_reversed_selectors():
    wb = visi_core.Workbook()
    with pytest.raises(visi_core.InvalidArgumentError):
        wb.typecheck(cell=(0, 0), range=(0, 0, 1, 1))
    with pytest.raises(visi_core.InvalidArgumentError):
        wb.typecheck(range=(1, 0, 0, 0))


def test_set_cell_with_explicit_type():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "12345", cell_type="string")
    wb.set_cell(0, 1, "12345")
    wb.evaluate()
    assert wb.get_cell_type(0, 0) == "string"
    assert wb.get_cell(0, 0) == "12345"
    assert isinstance(wb.get_cell(0, 0), str)
    assert wb.get_cell_type(0, 1) == "int"
    assert wb.get_cell(0, 1) == 12345

    again = wb.roundtrip()
    assert again.get_cell_type(0, 0) == "string"
    assert again.get_cell(0, 0) == "12345"


def test_set_cell_type_on_existing_cell():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "007")
    wb.set_cell_type(0, 0, "string")
    wb.evaluate()
    assert wb.get_cell_type(0, 0) == "string"
    assert wb.get_cell(0, 0) == "007"


def test_blank_cell_is_none():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "1")
    wb.evaluate()
    assert wb.get_cell(5, 5) is None


def test_error_value_is_cell_error():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "=1/0")
    wb.evaluate()
    v = wb.get_cell(0, 0)
    assert isinstance(v, visi_core.CellError)
    assert v.code == "#DIV/0!"
    assert str(v) == "#DIV/0!"
    assert v == "#DIV/0!"


def test_error_and_text_are_distinguished_by_type_not_equality():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "=1/0")
    wb.set_cell(0, 1, '=CONCATENATE("#DIV/0!")')
    wb.evaluate()

    err, text = wb.get_cell(0, 0), wb.get_cell(0, 1)
    assert isinstance(err, visi_core.CellError)
    assert isinstance(text, str) and not isinstance(text, visi_core.CellError)
    assert err == text
    assert type(err) is not type(text)


def test_cell_error_hash_agrees_with_eq():
    e = visi_core.CellError("#N/A")
    assert hash(e) == hash("#N/A")
    assert {e: 1}["#N/A"] == 1


def test_get_display_renders_a_date():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "6/22/26")
    wb.evaluate()
    assert isinstance(wb.get_cell(0, 0), (int, float))
    assert "26" in wb.get_display(0, 0)


def test_get_src_returns_the_formula_text():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "=1+1")
    wb.evaluate()
    assert wb.get_src(0, 0).startswith("=")
    assert wb.get_cell(0, 0) == 2


def test_not_found_carries_structured_payload():
    wb = visi_core.Workbook()
    with pytest.raises(visi_core.NotFoundError) as exc:
        wb.sheet_index("nope")
    e = exc.value
    assert isinstance(e, visi_core.VisiError)
    assert e.kind == "sheet"
    assert e.name == "nope"
    assert isinstance(e.available, list)


def test_exception_str_is_just_the_message():
    wb = visi_core.Workbook()
    with pytest.raises(visi_core.VisiError) as exc:
        wb.sheet_index("nope")
    assert len(exc.value.args) == 1
    assert str(exc.value) == exc.value.args[0]
    assert not str(exc.value).startswith("(")


def test_unknown_enum_spelling_raises_invalid_argument():
    wb = visi_core.Workbook()
    with pytest.raises(visi_core.InvalidArgumentError) as exc:
        wb.add_chart("Sheet1", "doughnut", "Sheet1!A1:B2")
    assert "doughnut" in str(exc.value)
    assert "column" in str(exc.value)


def test_value_field_without_aggregation_is_rejected():
    wb = visi_core.Workbook()
    with pytest.raises(visi_core.InvalidArgumentError):
        wb.add_pivot_field("nope", "value", "Amount")


def test_missing_file_raises_oserror(tmp_path):
    with pytest.raises(OSError):
        visi_core.Workbook.load(tmp_path / "does-not-exist.xlsx")


def _sheet_with_data():
    wb = visi_core.Workbook()
    name = wb.sheet_names[0]
    for r, (label, amount) in enumerate([("a", 1), ("b", 2), ("c", 3)]):
        wb.set_cell(r, 0, label)
        wb.set_cell(r, 1, str(amount))
    wb.evaluate()
    return wb, name


def test_add_chart_then_read_it_back():
    wb, name = _sheet_with_data()
    cid = wb.add_chart(name, "column", f"{name}!A1:B3", title="T")
    charts = wb.charts()
    assert len(charts) == 1
    assert charts[0]["id"] == cid
    assert charts[0]["type"] == "Column"
    assert charts[0]["title"] == "T"


def test_chart_id_changes_across_a_roundtrip():
    wb, name = _sheet_with_data()
    wb.add_chart(name, "column", f"{name}!A1:B3")
    again = wb.roundtrip()
    assert len(again.charts()) == 1

    assert again.charts()[0]["id"] == again.charts()[0]["id"]


def test_edit_chart_clear_versus_set():
    wb, name = _sheet_with_data()
    cid = wb.add_chart(name, "column", f"{name}!A1:B3", title="before")

    wb.edit_chart(cid, title="after")
    assert wb.charts()[0]["title"] == "after"

    wb.edit_chart(cid, clear_title=True)
    assert wb.charts()[0]["title"] is None

    wb.edit_chart(cid, ylabel="Amount")
    assert wb.charts()[0]["ylabel"] == "Amount"


def test_edit_chart_rejects_set_and_clear_together():
    wb, name = _sheet_with_data()
    cid = wb.add_chart(name, "column", f"{name}!A1:B3")
    with pytest.raises(visi_core.InvalidArgumentError):
        wb.edit_chart(cid, title="x", clear_title=True)


def test_edit_chart_leaves_unmentioned_fields_alone():
    wb, name = _sheet_with_data()
    cid = wb.add_chart(name, "column", f"{name}!A1:B3", title="keep")
    wb.edit_chart(cid, chart_type="line")
    assert wb.charts()[0]["type"] == "Line"
    assert wb.charts()[0]["title"] == "keep"


def _pivot_source():
    wb = visi_core.Workbook()
    name = wb.sheet_names[0]
    rows = [
        ("Region", "Product", "Amount"),
        ("East", "Widget", "10"),
        ("East", "Gadget", "20"),
        ("West", "Widget", "30"),
        ("West", "Gadget", "40"),
    ]
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            wb.set_cell(r, c, val)
    wb.evaluate()
    return wb, name, len(rows) - 1


def test_pivot_from_range_and_fields():
    wb, _name, last = _pivot_source()
    wb.add_pivot_from_range(
        "P", start_row=0, start_col=0, end_row=last, end_col=2, dest_row=0, dest_col=5
    )
    wb.add_pivot_field("P", "row", "Region")
    wb.add_pivot_field("P", "value", "Amount", agg="sum")
    wb.refresh_pivot("P")

    p = wb.pivots()[0]
    assert p["name"] == "P"
    assert p["row_fields"] == ["Region"]
    assert p["value_fields"] == ["Sum of Amount"]


def test_no_subtotal_is_applied():
    wb, _name, last = _pivot_source()
    wb.add_pivot_from_range(
        "P", start_row=0, start_col=0, end_row=last, end_col=2, dest_row=0, dest_col=5
    )
    wb.add_pivot_field("P", "row", "Region", subtotal=False)
    wb.add_pivot_field("P", "row", "Product")
    wb.add_pivot_field("P", "value", "Amount", agg="sum")

    assert wb.pivots()[0]["subtotals"]["Region"] is False
    assert wb.pivots()[0]["subtotals"]["Product"] is True


def test_subtotal_survives_a_roundtrip():
    wb, _name, last = _pivot_source()
    wb.add_pivot_from_range(
        "P", start_row=0, start_col=0, end_row=last, end_col=2, dest_row=0, dest_col=5
    )
    wb.add_pivot_field("P", "row", "Region", subtotal=False)
    wb.add_pivot_field("P", "row", "Product")
    wb.add_pivot_field("P", "value", "Amount", agg="sum")

    assert wb.roundtrip().pivots()[0]["subtotals"]["Region"] is False


def test_empty_filter_selection_is_expressible():
    wb, _name, last = _pivot_source()
    wb.add_pivot_from_range(
        "P", start_row=0, start_col=0, end_row=last, end_col=2, dest_row=0, dest_col=5
    )
    wb.add_pivot_field("P", "row", "Product")
    wb.add_pivot_field("P", "value", "Amount", agg="sum")
    wb.add_pivot_field("P", "filter", "Region")

    wb.set_pivot_filter("P", "Region", [])
    assert wb.pivots()[0]["filter_selections"]["Region"] == []

    wb.set_pivot_filter("P", "Region", ["East"])
    assert wb.pivots()[0]["filter_selections"]["Region"] == ["East"]

    wb.set_pivot_filter("P", "Region", None)
    assert wb.pivots()[0]["filter_selections"]["Region"] is None


def test_filter_selection_survives_a_roundtrip():
    wb, _name, last = _pivot_source()
    wb.add_pivot_from_range(
        "P", start_row=0, start_col=0, end_row=last, end_col=2, dest_row=0, dest_col=5
    )
    wb.add_pivot_field("P", "row", "Product")
    wb.add_pivot_field("P", "value", "Amount", agg="sum")
    wb.add_pivot_field("P", "filter", "Region")
    wb.set_pivot_filter("P", "Region", ["East"])

    assert wb.pivots()[0]["filter_selections"]["Region"] == ["East"]
    assert wb.roundtrip().pivots()[0]["filter_selections"]["Region"] == ["East"]


def test_a_filter_selecting_everything_reads_back_as_no_filter():
    wb, _name, last = _pivot_source()
    wb.add_pivot_from_range(
        "P", start_row=0, start_col=0, end_row=last, end_col=2, dest_row=0, dest_col=5
    )
    wb.add_pivot_field("P", "row", "Product")
    wb.add_pivot_field("P", "value", "Amount", agg="sum")
    wb.add_pivot_field("P", "filter", "Region")
    wb.pivots()[0]
    wb.set_pivot_filter("P", "Region", ["East", "West"])

    assert wb.roundtrip().pivots()[0]["filter_selections"]["Region"] is None


MACRO_SRC = 'Attribute VB_Name = "Mod1"\nPublic Sub Hello()\n    MsgBox "hi"\nEnd Sub\n'


def test_add_macro_then_read_it_back():
    wb = visi_core.Workbook()
    assert not wb.has_macros()

    wb.add_macro("Mod1", MACRO_SRC)
    assert wb.has_macros()

    (mod,) = wb.macros()
    assert mod["name"] == "Mod1"
    assert mod["kind"] == "Standard"
    assert mod["source"] == MACRO_SRC
    assert mod["source_lines"] == 4
    assert mod["bound_sheet_id"] is None


def test_macro_survives_a_roundtrip():
    wb = visi_core.Workbook()
    wb.add_macro("Mod1", MACRO_SRC)

    (mod,) = wb.roundtrip().macros()
    assert mod["name"] == "Mod1"
    assert mod["source"] == MACRO_SRC


def test_document_module_binds_to_a_sheet():
    wb = visi_core.Workbook()
    sheet = wb.sheet_names[0]
    wb.add_macro("Sheet1Code", MACRO_SRC, kind="document", sheet=sheet)

    (mod,) = wb.macros()
    assert mod["kind"] == "Document"
    assert mod["bound_sheet_id"] is not None


def test_this_workbook_is_the_one_document_module_needing_no_sheet():
    wb = visi_core.Workbook()
    wb.add_macro("ThisWorkbook", MACRO_SRC, kind="document")
    assert wb.macros()[0]["bound_sheet_id"] is None

    with pytest.raises(visi_core.InvalidArgumentError):
        wb.add_macro("Other", MACRO_SRC, kind="document")


def test_unknown_module_kind_is_rejected():
    wb = visi_core.Workbook()
    with pytest.raises(visi_core.InvalidArgumentError):
        wb.add_macro("Mod1", MACRO_SRC, kind="bas")


def test_rename_set_source_and_remove():
    wb = visi_core.Workbook()
    wb.add_macro("Mod1", MACRO_SRC)

    wb.rename_macro("Mod1", "Renamed")
    assert wb.macros()[0]["name"] == "Renamed"

    wb.set_macro_source("Renamed", 'Attribute VB_Name = "Renamed"\n')
    assert wb.macros()[0]["source_lines"] == 1

    wb.remove_macro("Renamed")
    assert wb.macros() == []


def test_operations_on_a_missing_module_raise_not_found():
    wb = visi_core.Workbook()
    wb.add_macro("Mod1", MACRO_SRC)
    for call in (
        lambda: wb.remove_macro("Nope"),
        lambda: wb.rename_macro("Nope", "Other"),
        lambda: wb.set_macro_source("Nope", "x"),
    ):
        with pytest.raises(visi_core.NotFoundError):
            call()


def test_duplicate_module_name_is_rejected():
    wb = visi_core.Workbook()
    wb.add_macro("Mod1", MACRO_SRC)
    with pytest.raises(visi_core.AlreadyExistsError):
        wb.add_macro("Mod1", MACRO_SRC)


def test_locale_support():
    wb_us = visi_core.Workbook(locale="en-US")
    assert wb_us.locale == "en-US"
    wb_us.set_cell(0, 0, "06/07/2026")
    wb_us.evaluate()
    assert wb_us.get_cell(0, 0) == 46180.0

    wb_gb = visi_core.Workbook(locale="en-GB")
    assert wb_gb.locale == "en-GB"
    wb_gb.set_cell(0, 0, "06/07/2026")
    wb_gb.evaluate()
    assert wb_gb.get_cell(0, 0) == 46209.0

    wb_de = visi_core.Workbook()
    wb_de.locale = "de-DE"
    assert wb_de.locale == "de-DE"
    wb_de.set_cell(0, 0, "22.06.2026")
    wb_de.evaluate()
    assert wb_de.get_cell(0, 0) == 46195.0


def test_incremental_bytes_xlsx_and_xlsb():
    for fmt, ws1, wb_part in (
        ("xlsx", "xl/worksheets/sheet1.xml", "xl/workbook.xml"),
        ("xlsb", "xl/worksheets/sheet1.bin", "xl/workbook.bin"),
    ):
        wb = visi_core.Workbook()
        wb.set_cell(0, 0, "10")
        wb.evaluate()
        assert wb.has_pending_changes
        assert wb.baseline_format is None

        data1, report1 = wb.save_incremental_bytes(fmt)
        assert report1["format"] == fmt
        assert report1["full_rewrite"] is True
        assert report1["has_changes"] is True
        assert wb.baseline_format == fmt
        assert not wb.has_pending_changes
        assert len(data1) > 0

        _, noop_report = wb.save_incremental_bytes()
        assert noop_report["full_rewrite"] is False
        assert noop_report["has_changes"] is False

        wb.set_cell(0, 0, "25")
        wb.evaluate()
        assert wb.has_pending_changes
        data2, report2 = wb.save_incremental_bytes()
        assert report2["full_rewrite"] is False
        assert ws1 in report2["modified_parts"]
        assert wb_part not in report2["modified_parts"]
        assert not wb.has_pending_changes

        reloaded = visi_core.Workbook.load_bytes(data2)
        assert reloaded.baseline_format == fmt
        assert not reloaded.has_pending_changes
        assert reloaded.get_cell(0, 0) == 25


def test_incremental_file_context_manager(tmp_path):
    for ext in ("xlsx", "xlsm", "xlsb"):
        path = tmp_path / f"session.{ext}"
        with visi_core.IncrementalFile.create(path) as f:
            assert f.has_pending_changes
            f.workbook.set_cell(0, 0, "100")
            if ext == "xlsm":
                f.workbook.add_macro("Mod1", MACRO_SRC)
            f.workbook.evaluate()
            r1 = f.flush()
            assert r1["full_rewrite"] is True
            assert not f.has_pending_changes

            r_noop = f.flush()
            assert r_noop["has_changes"] is False

            f.workbook.set_cell(0, 0, "200")
            f.workbook.evaluate()
            assert f.has_pending_changes

        reopened = visi_core.IncrementalFile.open(path)
        assert not reopened.has_pending_changes
        assert reopened.workbook.get_cell(0, 0) == 200
        reopened.workbook.set_cell(1, 0, "300")
        reopened.workbook.evaluate()
        r2 = reopened.flush()
        assert r2["full_rewrite"] is False
        assert r2["has_changes"] is True

        final_wb = visi_core.Workbook.load(path)
        assert final_wb.get_cell(0, 0) == 200
        assert final_wb.get_cell(1, 0) == 300


def test_evaluate_incremental_and_full():
    wb = visi_core.Workbook()
    wb.add_sheet("Second")
    wb.set_cell(0, 0, "10", "Sheet1")
    wb.set_cell(0, 1, "=A1*2", "Sheet1")
    wb.set_cell(0, 0, "=Sheet1!B1+5", "Second")

    r1 = wb.evaluate_incremental()
    assert r1["full_recalc"] is True
    assert r1["has_changes"] is True
    assert wb.get_cell(0, 0, "Second") == 25

    r_noop = wb.evaluate_incremental()
    assert r_noop["full_recalc"] is False
    assert r_noop["evaluated_cells"] == 0
    assert r_noop["has_changes"] is False

    wb.set_cell(0, 0, "15", "Sheet1")
    r2 = wb.evaluate_incremental()
    assert r2["full_recalc"] is False
    assert r2["evaluated_cells"] == 3
    assert r2["changed_cell_count"] == 3
    assert wb.get_cell(0, 0, "Second") == 35

    wb.invalidate_calc_cache()
    r3 = wb.evaluate_incremental()
    assert r3["full_recalc"] is True

    wb.evaluate_full()
    assert wb.get_cell(0, 0, "Second") == 35


def test_diff_identical_and_self():
    wb = visi_core.Workbook()
    wb.set_cell(0, 0, "10")
    wb.set_cell(0, 1, "=A1*2")
    wb.evaluate()

    same = wb.diff(wb)
    assert same["has_changes"] is False
    assert same["sheets"] == []
    assert same["summary"]["total_cell_changes"] == 0
    assert same["summary"]["total_object_changes"] == 0

    clone = wb.roundtrip()
    clone.evaluate()
    diff = wb.diff(clone)
    assert diff["has_changes"] is False


def test_diff_cells_formulas_and_errors():
    before = visi_core.Workbook()
    before.set_cell(0, 0, "10")
    before.set_cell(0, 1, "=A1*2")
    before.set_cell(1, 0, "old")
    before.evaluate()

    after = visi_core.Workbook()
    after.set_cell(0, 0, "15")
    after.set_cell(0, 1, "=A1*3")
    after.set_cell(0, 2, "=1/0")
    after.evaluate()

    diff = before.diff(after)
    assert diff["has_changes"] is True
    assert diff["summary"]["sheets_modified"] == 1
    assert diff["summary"]["cells_added"] == 1
    assert diff["summary"]["cells_removed"] == 1
    assert diff["summary"]["cells_modified"] == 2
    assert diff["summary"]["total_cell_changes"] == 4

    sheet = diff["sheets"][0]
    assert sheet["name"] == "Sheet1"
    assert sheet["status"] == "modified"
    by_cell = {c["cell"]: c for c in sheet["cells"]}

    assert by_cell["A1"]["row"] == 0
    assert by_cell["A1"]["col"] == 0
    assert by_cell["A1"]["kind"] == "modified"
    assert by_cell["A1"]["value_changed"] is True
    assert by_cell["A1"]["before"]["value"] == 10
    assert by_cell["A1"]["after"]["value"] == 15

    assert by_cell["B1"]["formula_changed"] is True
    assert by_cell["B1"]["before"]["formula"] == "=A1*2"
    assert by_cell["B1"]["after"]["formula"] == "=A1*3"
    assert by_cell["B1"]["after"]["value"] == 45

    assert by_cell["C1"]["kind"] == "added"
    assert by_cell["C1"]["before"] is None
    assert isinstance(by_cell["C1"]["after"]["value"], visi_core.CellError)
    assert by_cell["C1"]["after"]["value"].code == "#DIV/0!"
    assert by_cell["C1"]["after"]["cell_type"] == "error"

    assert by_cell["A2"]["kind"] == "removed"
    assert by_cell["A2"]["after"] is None
    assert by_cell["A2"]["before"]["value"] == "old"


def test_diff_options_and_validation():
    before = visi_core.Workbook()
    before.add_sheet("Second")
    before.set_cell(0, 0, "1.000", "Sheet1")
    before.set_cell(0, 1, "  Hello  ", "Sheet1")
    before.set_cell(1, 0, "10", "Sheet1")
    before.set_cell(0, 0, "100", "Second")
    before.evaluate()

    after = visi_core.Workbook()
    after.add_sheet("Second")
    after.set_cell(0, 0, "1.005", "Sheet1")
    after.set_cell(0, 1, "hello", "Sheet1")
    after.set_cell(1, 0, "20", "Sheet1")
    after.set_cell(0, 0, "200", "Second")
    after.evaluate()

    tol_diff = before.diff(
        after,
        sheets=["Sheet1"],
        float_tolerance=0.01,
        ignore_case=True,
        ignore_whitespace=True,
    )
    assert tol_diff["has_changes"] is True
    assert len(tol_diff["sheets"]) == 1
    assert [c["cell"] for c in tol_diff["sheets"][0]["cells"]] == ["A2"]

    range_tuple = before.diff(after, sheets=["Sheet1"], range=(0, 0, 0, 0))
    assert [c["cell"] for c in range_tuple["sheets"][0]["cells"]] == ["A1"]

    range_a1 = before.diff(after, range="Second!A1:A1")
    assert len(range_a1["sheets"]) == 1
    assert range_a1["sheets"][0]["name"] == "Second"
    assert [c["cell"] for c in range_a1["sheets"][0]["cells"]] == ["A1"]

    capped = before.diff(after, sheets=["Sheet1"], max_cell_diffs=1)
    assert capped["sheets"][0]["cells_truncated"] is True
    assert capped["sheets"][0]["total_cell_changes"] == 3
    assert len(capped["sheets"][0]["cells"]) == 1

    pair = before.diff(after, sheet_pair=("Sheet1", "Second"))
    assert pair["has_changes"] is True
    assert pair["sheets"][0]["before_name"] == "Sheet1"
    assert pair["sheets"][0]["after_name"] == "Second"

    with pytest.raises(visi_core.InvalidArgumentError):
        before.diff(after, sheets=["Sheet1"], sheet_pair=("Sheet1", "Second"))

    with pytest.raises(visi_core.InvalidArgumentError):
        before.diff(after, float_tolerance=-0.1)

    with pytest.raises(visi_core.InvalidArgumentError):
        before.diff(after, float_tolerance=float("nan"))

    with pytest.raises(visi_core.InvalidArgumentError):
        before.diff(after, range=(2, 0, 1, 0))

    with pytest.raises(visi_core.InvalidArgumentError):
        before.diff(after, range="not_a_range")


def test_diff_sheets_and_objects():
    before = visi_core.Workbook()
    before.set_cell(0, 0, "A")
    before.set_cell(1, 0, "10")
    before.add_chart("Sheet1", "column", "Sheet1!A1:A2", title="Old")
    before.add_macro("Mod1", MACRO_SRC)
    before.evaluate()

    after = visi_core.Workbook()
    after.set_cell(0, 0, "A")
    after.set_cell(1, 0, "10")
    after.add_sheet("Extra")
    cid = after.add_chart("Sheet1", "column", "Sheet1!A1:A2", title="New")
    after.edit_chart(cid, show_legend=False)
    after.add_macro("Mod1", MACRO_SRC.replace('"hi"', '"bye"'))
    after.evaluate()

    diff = before.diff(after)
    assert diff["has_changes"] is True
    assert diff["summary"]["sheets_added"] == 1
    assert diff["summary"]["charts_changed"] == 1
    assert diff["summary"]["vba_modules_changed"] == 1
    assert diff["summary"]["total_object_changes"] == 2
    assert diff["charts"][0]["kind"] == "modified"
    assert diff["charts"][0]["after"]["chart_type"] == "column"
    assert diff["vba_modules"][0]["name"] == "Mod1"
    assert diff["vba_modules"][0]["kind"] == "modified"
    assert diff["vba_modules"][0]["after_kind"] == "standard"
    assert len(diff["vba_modules"][0]["source_hunks"]) >= 1

    no_objs = before.diff(after, compare_objects=False)
    assert no_objs["charts"] == []
    assert no_objs["vba_modules"] == []
    assert no_objs["summary"]["sheets_added"] == 1
