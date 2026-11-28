import hashlib

import pytest
from openpyxl import Workbook
from openpyxl.worksheet.filters import AutoFilter, FilterColumn
from openpyxl.worksheet.table import Table, TableStyleInfo

from excel_sheet_splitter.core.workbooks import (
    MergedRangeInfo,
    WorksheetAdvancedInfo,
    WorksheetInspector,
)


def _save(workbook, path):
    workbook.save(path)
    workbook.close()


def _sha256(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(8192), b""):
            digest.update(chunk)
    return digest.hexdigest()


def test_inspects_table_metadata_and_column_names(tmp_path):
    path = tmp_path / "table.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(["Participant ID", "Full Name"])
    worksheet.append([101, "Ada"])
    table = Table(displayName="Participants", ref="A1:B2")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    worksheet.add_table(table)
    _save(workbook, path)

    result = WorksheetInspector().inspect_advanced(path)[0]
    assert result.name == "Sheet"
    assert len(result.tables) == 1
    info = result.tables[0]
    assert info.name == "Participants"
    assert info.reference == "A1:B2"
    assert info.column_names == ("Participant ID", "Full Name")
    assert info.header_row_count == 1
    assert info.totals_row_count == 0


def test_inspects_multiple_tables_on_one_worksheet(tmp_path):
    path = tmp_path / "multiple_tables.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(["A", "B"])
    worksheet.append([1, 2])
    worksheet.append([None, None])
    worksheet.append(["C", "D"])
    worksheet.append([3, 4])
    worksheet.add_table(Table(displayName="FirstTable", ref="A1:B2"))
    worksheet.add_table(Table(displayName="SecondTable", ref="A4:B5"))
    _save(workbook, path)
    result = WorksheetInspector().inspect_advanced(path)[0]
    assert [table.name for table in result.tables] == ["FirstTable", "SecondTable"]


def test_inspects_merged_ranges_and_anchor_coordinates(tmp_path):
    path = tmp_path / "merged.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["B2"] = "Merged title"
    worksheet.merge_cells("B2:D3")
    worksheet.merge_cells("A5:A6")
    _save(workbook, path)
    result = WorksheetInspector().inspect_advanced(path)[0]
    assert result.merged_ranges == (
        MergedRangeInfo("A5:A6", "A5"),
        MergedRangeInfo("B2:D3", "B2"),
    )


def test_distinguishes_worksheet_and_table_filters(tmp_path):
    path = tmp_path / "filters.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.append(["Name", "Age"])
    worksheet.append(["Ada", 36])
    worksheet.auto_filter.ref = "A1:B2"
    worksheet.auto_filter.filterColumn = [FilterColumn(colId=1)]
    worksheet["D1"] = "Department"\n    worksheet["E1"] = "Manager"\n    table = Table(displayName="People", ref="D1:E2")
    table.autoFilter = AutoFilter(ref="D1:E2")
    table.autoFilter.filterColumn = [FilterColumn(colId=0)]
    worksheet.add_table(table)
    _save(workbook, path)

    result = WorksheetInspector().inspect_advanced(path)[0]
    assert result.auto_filter is not None
    assert result.auto_filter.scope == "worksheet"
    assert result.auto_filter.reference == "A1:B2"
    assert result.auto_filter.filter_column_ids == (1,)
    assert len(result.table_filters) == 1
    assert result.table_filters[0].scope == "table"
    assert result.table_filters[0].table_name == "People"
    assert result.table_filters[0].reference == "D1:E2"
    assert result.table_filters[0].filter_column_ids == (0,)


def test_inspects_formula_expressions(tmp_path):
    path = tmp_path / "formulas.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = 10
    worksheet["B1"] = "=A1*2"
    worksheet["C3"] = '=IF(B1>10,"large","small")'
    _save(workbook, path)
    result = WorksheetInspector().inspect_advanced(path)[0]
    assert [(item.coordinate, item.formula) for item in result.formulas] == [
        ("B1", "=A1*2"),
        ("C3", '=IF(B1>10,"large","small")'),
    ]


def test_empty_worksheet_returns_empty_advanced_metadata(tmp_path):
    path = tmp_path / "empty.xlsx"
    _save(Workbook(), path)
    assert WorksheetInspector().inspect_advanced(path) == (
        WorksheetAdvancedInfo(
            name="Sheet",
            tables=(),
            merged_ranges=(),
            auto_filter=None,
            table_filters=(),
            formulas=(),
        ),
    )


def test_advanced_inspection_handles_sparse_worksheet(tmp_path):
    path = tmp_path / "sparse.xlsx"
    workbook = Workbook()
    workbook.active["XFD1048576"] = "=1+1"
    _save(workbook, path)
    result = WorksheetInspector().inspect_advanced(path)[0]
    assert [(item.coordinate, item.formula) for item in result.formulas] == [
        ("XFD1048576", "=1+1")
    ]


def test_advanced_inspection_does_not_modify_source_workbook(tmp_path):
    path = tmp_path / "unchanged.xlsx"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet["A1"] = "Value"
    worksheet["B1"] = "=1+1"
    worksheet.merge_cells("D1:E1")
    _save(workbook, path)
    before = _sha256(path)
    WorksheetInspector().inspect_advanced(path)
    assert _sha256(path) == before


@pytest.mark.parametrize("extension", [".xlsx", ".xlsm"])
def test_advanced_inspection_supports_both_workbook_extensions(tmp_path, extension):
    path = tmp_path / f"advanced{extension}"
    workbook = Workbook()
    workbook.active["A1"] = "=1+1"
    _save(workbook, path)
    result = WorksheetInspector().inspect_advanced(path)
    assert result[0].formulas[0].formula == "=1+1"
