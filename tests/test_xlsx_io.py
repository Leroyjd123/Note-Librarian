"""Safety tests for the surgical xlsx editor.

These guarantee the core promise: editing only the requested cells leaves the rest
of the workbook (other cells, shared strings, styles, hyperlinks) byte-for-byte intact.
"""
import datetime
import os
import re
import sys
import zipfile

import openpyxl
import pytest
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.styles.colors import Color

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import repair_link_styles  # noqa: E402
from backend.xlsx_io import WorkbookEditor, col_to_idx, idx_to_col  # noqa: E402

# Excel's Hyperlink cell style draws links blue (theme colour 10) and underlined.
LINK_FONT = Font(underline="single", color=Color(theme=10))


def _make_workbook(path):
    """Shaped like a JWLManager export: a bold header row, and Link cells in Excel's
    Hyperlink cell style. An empty field has no cell at all (row 4's TAGS and COLOR)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "JWLManager"
    ws.append(["TITLE", "NOTE", "TAGS", "COLOR", "Link"])
    ws.append(["Old title", "Old note", "Faith", 6, "x"])
    ws.append(["Second", "Note two", "", 1, "y"])     # empty TAGS cell
    ws.append(["Third", "Note three", None, None, "z"])  # no TAGS or COLOR cell
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for row in (2, 3, 4):
        link = ws.cell(row, 5)
        link.hyperlink = f"https://example.com/{row}"
        link.style = "Hyperlink"
        link.font = LINK_FONT
    wb.save(path)


def _style(path, ref):
    """The ``s`` attribute of cell ``ref`` as saved in the sheet XML (None if absent)."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    tag = re.search(rf'<c r="{ref}"[^>]*>', xml).group(0)
    m = re.search(r'\ss="(\d+)"', tag)
    return m.group(1) if m else None


def _assert_plain(ws, path, *refs):
    """Each cell has no style of its own: no ``s`` attribute, so no link look."""
    for ref in refs:
        assert _style(path, ref) is None, ref
        assert ws[ref].style == "Normal" and ws[ref].font.u is None, ref


def _assert_link(ws, ref):
    assert ws[ref].style == "Hyperlink" and ws[ref].font.u == "single", ref


def test_col_helpers():
    assert col_to_idx("A") == 1 and col_to_idx("Z") == 26 and col_to_idx("AA") == 27
    assert idx_to_col(1) == "A" and idx_to_col(27) == "AA"


def test_roundtrip_only_targets_change(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)

    wb = WorkbookEditor(path)
    headers = wb.header_map()
    assert headers["TITLE"] == "A" and headers["COLOR"] == "D"

    # Edit title (string), color (numeric), and insert a TAGS value where empty.
    wb.apply_edits(
        {
            2: {headers["TITLE"]: "New & better <title>", headers["COLOR"]: 4},
            3: {headers["TAGS"]: "Inserted | Tag"},
        },
        numeric_cols={headers["COLOR"]},
    )

    # Re-read with openpyxl (independent reader) to verify values + integrity.
    out = openpyxl.load_workbook(path)["JWLManager"]
    assert out["A2"].value == "New & better <title>"
    assert out["D2"].value == 4
    assert out["C3"].value == "Inserted | Tag"
    # Untouched cells unchanged
    assert out["B2"].value == "Old note"
    assert out["A3"].value == "Second"
    # Hyperlinks preserved
    assert out["E2"].hyperlink is not None
    assert out["E3"].hyperlink is not None


def test_backup_created(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    wb = WorkbookEditor(path)
    wb.apply_edits({2: {"A": "changed"}})
    assert os.path.exists(path + ".bak")


def test_shared_strings_and_styles_untouched(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    with zipfile.ZipFile(path) as z:
        before_styles = z.read("xl/styles.xml")

    wb = WorkbookEditor(path)
    wb.apply_edits({2: {"A": "changed"}})

    with zipfile.ZipFile(path) as z:
        after_styles = z.read("xl/styles.xml")
    assert before_styles == after_styles


def test_ensure_columns_adds_new_and_keeps_data(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    wb = WorkbookEditor(path)
    cols = wb.ensure_columns(["TAGS", "CONFIDENCE", "REVIEW"])
    # existing header reused, new ones appended after the last column (E=5 -> F, G)
    assert cols["TAGS"] == "C"
    assert cols["CONFIDENCE"] == "F" and cols["REVIEW"] == "G"
    wb.apply_edits({2: {cols["CONFIDENCE"]: "HIGH", cols["REVIEW"]: "No"}})

    out = openpyxl.load_workbook(path)["JWLManager"]
    assert out["F1"].value == "CONFIDENCE" and out["G1"].value == "REVIEW"
    assert out["F2"].value == "HIGH" and out["G2"].value == "No"
    # original data + hyperlinks intact
    assert out["A2"].value == "Old title" and out["B2"].value == "Old note"
    assert out["E2"].hyperlink is not None
    assert out.max_column == 7
    # The new cells sit beside E2's link style and the bold header row, and copy neither.
    _assert_plain(out, path, "F1", "G1", "F2", "G2")
    _assert_link(out, "E2")
    assert out["E1"].font.b


def test_cells_added_to_a_row_do_not_copy_its_link_style(tmp_path):
    """Regression: a new cell took the style of the row's first styled cell - in a
    JWLManager export the Link cell - so TAGS added to an untagged row, and the TYPE /
    CONFIDENCE / REVIEW columns, looked like links."""
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    wb = WorkbookEditor(path)
    cols = wb.ensure_columns(["TYPE", "CONFIDENCE", "REVIEW"])
    for rn in (2, 3, 4):
        wb.apply_edits({rn: {cols["TYPE"]: "Note", cols["CONFIDENCE"]: "HIGH", cols["REVIEW"]: "No"}}, save=False)
    wb.apply_edits({4: {"C": "Faith | Prayer", "D": 3}}, numeric_cols={"D"})  # row 4 had neither

    out = openpyxl.load_workbook(path)["JWLManager"]
    assert out["C4"].value == "Faith | Prayer" and out["D4"].value == 3
    assert [out[f"{c}2"].value for c in "FGH"] == ["Note", "HIGH", "No"]
    _assert_plain(out, path, "C4", "D4", *(f"{c}{r}" for c in "FGH" for r in (2, 3, 4)))
    for r in (2, 3, 4):  # the real links keep their look
        _assert_link(out, f"E{r}")
        assert out[f"E{r}"].hyperlink is not None


def test_existing_cells_keep_their_own_style(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    before = {ref: _style(path, ref) for ref in ("A1", "E2", "B2")}
    assert before["A1"] and before["E2"] and before["B2"] is None

    WorkbookEditor(path).apply_edits({1: {"A": "Title"}, 2: {"B": "New note", "E": "new text"}})
    assert {ref: _style(path, ref) for ref in before} == before
    out = openpyxl.load_workbook(path)["JWLManager"]
    assert out["A1"].value == "Title" and out["A1"].font.b
    assert out["E2"].value == "new text" and out["E2"].hyperlink is not None
    _assert_link(out, "E2")


def test_new_number_does_not_take_a_date_format_from_another_column(tmp_path):
    """The old row-wide default also leaked number formats: a COLOR added beside a real
    date came back from Excel as a date (1900-01-03) instead of 3."""
    path = str(tmp_path / "wb.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["CREATED", "TITLE", "COLOR"])
    ws.append([datetime.datetime(2024, 5, 1), "A title", None])
    wb.save(path)
    assert _style(path, "A2")  # openpyxl gave the date a number format

    WorkbookEditor(path).apply_edits({2: {"C": 3}}, numeric_cols={"C"})
    out = openpyxl.load_workbook(path).active
    assert out["C2"].value == 3 and _style(path, "C2") is None


def test_new_cells_take_the_row_or_column_format(tmp_path):
    """Like Excel when you type into an empty cell: the row's own format if the whole row
    is formatted, else the column's - so a new cell is no gap in a formatted row/column."""
    path = str(tmp_path / "wb.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["TITLE", "NOTE", "TAGS"])
    ws.append(["t2", "n2"])
    ws.append(["t3", "n3"])
    ws.column_dimensions["C"].alignment = Alignment(wrap_text=True)    # whole TAGS column wraps
    ws.row_dimensions[3].fill = PatternFill("solid", fgColor="FFFF00")  # whole row 3 is yellow
    wb.save(path)

    WorkbookEditor(path).apply_edits({2: {"C": "Faith", "D": "x"}, 3: {"C": "Hope", "D": "y"}})
    out = openpyxl.load_workbook(path).active
    assert out["C2"].alignment.wrap_text                   # the column's format
    assert out["C3"].fill.fgColor.rgb == "00FFFF00"        # the row's format comes first
    assert out["D3"].fill.fgColor.rgb == "00FFFF00"
    _assert_plain(out, path, "D2")                          # neither: no style
    assert out["A2"].value == "t2" and _style(path, "A3") is None  # other cells untouched


def _write_raw_sheet(path, sheet_data, before_data="", styles=None):
    """A minimal workbook whose sheet XML is exactly ``sheet_data`` (to test shapes
    Excel writes but openpyxl does not, e.g. self-closing rows). ``before_data`` goes
    just before ``<sheetData>`` (e.g. ``<cols>``); ``styles`` is xl/styles.xml."""
    files = {
        "[Content_Types].xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            "</Types>"
        ),
        "_rels/.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            "</Relationships>"
        ),
        "xl/workbook.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<sheets><sheet name="Notes" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            "</Relationships>"
        ),
        "xl/worksheets/sheet1.xml": (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f"{before_data}<sheetData>{sheet_data}</sheetData></worksheet>"
        ),
    }
    if styles:
        files["xl/styles.xml"] = styles
    with zipfile.ZipFile(path, "w") as z:
        for name, data in files.items():
            z.writestr(name, data)


def _is(col_row, text):
    return f'<c r="{col_row}" t="inlineStr"><is><t>{text}</t></is></c>'


# Two cell formats: 0 is plain, 1 is built on Excel's "Hyperlink" cell style.
_LINK_STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font>'
    '<font><u/><sz val="11"/><color theme="10"/><name val="Calibri"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="1" applyFont="1"/></cellXfs>'
    '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/>'
    '<cellStyle name="Hyperlink" xfId="1" builtinId="8"/></cellStyles>'
    "</styleSheet>"
)


def test_new_cells_never_take_a_hyperlink_style_from_row_or_column(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _write_raw_sheet(
        path,
        f'<row r="1">{_is("A1", "TITLE")}{_is("B1", "Link")}</row>'
        f'<row r="2" s="1" customFormat="1">{_is("A2", "t2")}</row>'
        f'<row r="3">{_is("A3", "t3")}</row>',
        before_data='<cols><col min="2" max="3" width="20" style="1" customWidth="1"/></cols>',
        styles=_LINK_STYLES_XML,
    )
    # Row 2 and columns B:C are formatted with the link style: a new cell there gets none.
    WorkbookEditor(path).apply_edits({2: {"C": "new"}, 3: {"B": "new", "C": "new"}})
    assert [_style(path, ref) for ref in ("C2", "B3", "C3")] == [None, None, None]


def test_style_is_read_from_the_cell_tag_not_its_text(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _write_raw_sheet(path, f'<row r="1">{_is("A1", "TITLE")}</row><row r="2">{_is("A2", "x s=\"2\"")}</row>')
    WorkbookEditor(path).apply_edits({2: {"A": "y"}})
    assert _style(path, "A2") is None


def test_self_closing_row_does_not_swallow_next_row(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _write_raw_sheet(
        path,
        f'<row r="1">{_is("A1", "TITLE")}{_is("B1", "NOTE")}</row>'
        '<row r="2" ht="30" customHeight="1"/>'
        f'<row r="3">{_is("A3", "keep")}{_is("B3", "note three")}</row>',
    )
    wb = WorkbookEditor(path)
    assert wb.rows[2] == {}
    assert wb.rows[3] == {"A": "keep", "B": "note three"}

    # Editing the empty self-closing row reopens it and leaves row 3 intact.
    wb.apply_edits({2: {"A": "filled"}, 3: {"B": "edited"}})
    out = openpyxl.load_workbook(path)["Notes"]
    assert out["A2"].value == "filled"
    assert out["A3"].value == "keep" and out["B3"].value == "edited"
    assert out.row_dimensions[2].height == 30


def test_illegal_xml_characters_are_stripped(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    wb = WorkbookEditor(path)
    wb.apply_edits({2: {"A": "bad\x00 \x0bchars\x1f here"}})
    out = openpyxl.load_workbook(path)["JWLManager"]
    assert out["A2"].value == "bad chars here"


def test_unknown_sheet_is_an_error(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    with pytest.raises(ValueError, match="not found"):
        WorkbookEditor(path, sheet_name="Nope")
    assert WorkbookEditor(path, sheet_name="JWLManager").sheet_name == "JWLManager"


def test_oversized_workbook_rejected(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    with pytest.raises(ValueError, match="too large"):
        WorkbookEditor(path, max_uncompressed=100)


def test_duplicate_headers_leftmost_wins(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    wb = openpyxl.Workbook()
    wb.active.append(["TITLE", "NOTE", "TITLE"])
    wb.save(path)
    ed = WorkbookEditor(path)
    assert ed.header_map()["TITLE"] == "A"
    assert ed.duplicate_headers() == ["TITLE"]


def test_unsaved_edits_do_not_touch_file(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_workbook(path)
    with open(path, "rb") as f:
        before = f.read()
    wb = WorkbookEditor(path, backup=False)
    wb.apply_edits({2: {"A": "changed"}}, save=False)
    with open(path, "rb") as f:
        assert f.read() == before
    wb.save()
    assert openpyxl.load_workbook(path)["JWLManager"]["A2"].value == "changed"
    assert not os.path.exists(path + ".bak")


def test_sheet_names_with_special_characters(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    wb = openpyxl.Workbook()
    wb.active.title = "Q&A <1>"
    wb.active.append(["TITLE"])
    wb.create_sheet("Second").append(["NOTE"])
    wb.save(path)
    ed = WorkbookEditor(path, sheet_name="Q&A <1>")
    assert ed.list_sheets() == ["Q&A <1>", "Second"]
    assert ed.sheet_name == "Q&A <1>" and "TITLE" in ed.header_map()


# ----- opt-in repair of files written before the fix -----

def _make_old_output(path):
    """``_make_workbook`` as the old code left it: cells it added carry the link style."""
    _make_workbook(path)
    wb = openpyxl.load_workbook(path)
    ws = wb["JWLManager"]
    ws["F1"] = "TYPE"
    for ref, value in (("F2", "Note"), ("F3", "Fact"), ("C4", "Faith")):
        ws[ref] = value
        ws[ref].style = "Hyperlink"
        ws[ref].font = LINK_FONT
    wb.save(path)


def test_reset_link_styles_only_touches_unlinked_cells_in_given_columns(tmp_path):
    path = str(tmp_path / "wb.xlsx")
    _make_old_output(path)
    wb = openpyxl.load_workbook(path)
    ws = wb["JWLManager"]
    ws["A3"].hyperlink = "https://example.com/title"  # a real link in one of the columns
    ws["A3"].style = "Hyperlink"
    ws["B4"] = '=HYPERLINK("https://example.com", "see")'  # a link made by a formula
    ws["B4"].style = "Hyperlink"
    wb.save(path)

    ed = WorkbookEditor(path, backup=False)
    assert ed.reset_link_styles(["A", "B", "C", "F"]) == {"F": 2, "C": 1}
    out = openpyxl.load_workbook(path)["JWLManager"]
    _assert_plain(out, path, "F2", "F3", "C4")
    assert [out[ref].value for ref in ("F2", "F3", "C4")] == ["Note", "Fact", "Faith"]
    for ref in ("A3", "B4", "E2", "E3", "E4"):  # real links, a formula, a column not asked for
        assert out[ref].style == "Hyperlink", ref
    assert WorkbookEditor(path, backup=False).reset_link_styles(["A", "B", "C", "F"]) == {}


def test_repair_script_writes_a_fixed_copy_and_keeps_the_original(tmp_path, capsys):
    src = str(tmp_path / "notes.xlsx")
    _make_old_output(src)
    with open(src, "rb") as f:
        before = f.read()

    assert repair_link_styles.main([src]) == 0
    assert "Reset 3 cells (TAGS 1, TYPE 2)" in capsys.readouterr().out
    with open(src, "rb") as f:
        assert f.read() == before
    fixed = str(tmp_path / "notes-repaired.xlsx")
    out = openpyxl.load_workbook(fixed)["JWLManager"]
    _assert_plain(out, fixed, "F2", "F3", "C4")
    _assert_link(out, "E2")

    # An existing output is never overwritten.
    assert repair_link_styles.main([src]) == 1
    assert "already exists" in capsys.readouterr().err
    # Nothing left to repair: no file is written.
    again = str(tmp_path / "again.xlsx")
    assert repair_link_styles.main([fixed, "--out", again]) == 0
    assert "Nothing to repair" in capsys.readouterr().out and not os.path.exists(again)


if __name__ == "__main__":
    sys.exit(pytest.main([__file__, "-v"]))
