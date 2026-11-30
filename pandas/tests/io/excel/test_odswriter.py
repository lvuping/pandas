from datetime import (
    date,
    datetime,
)
import re
import uuid

import pytest

import pandas as pd
import pandas._testing as tm

from pandas.io.excel import ExcelWriter

odf = pytest.importorskip("odf")


@pytest.fixture
def ext():
    return ".ods"


@pytest.fixture
def tmp_excel(ext, tmp_path):
    tmp = tmp_path / f"{uuid.uuid4()}{ext}"
    tmp.touch()
    return str(tmp)


def test_write_append_mode_raises(tmp_excel):
    msg = "Append mode is not supported with odf!"

    with pytest.raises(ValueError, match=msg):
        ExcelWriter(tmp_excel, engine="odf", mode="a")


@pytest.mark.parametrize("engine_kwargs", [None, {"kwarg": 1}])
def test_engine_kwargs(tmp_excel, engine_kwargs):
    # GH 42286
    # GH 43445
    # test for error: OpenDocumentSpreadsheet does not accept any arguments
    if engine_kwargs is not None:
        error = re.escape(
            "OpenDocumentSpreadsheet() got an unexpected keyword argument 'kwarg'"
        )
        with pytest.raises(
            TypeError,
            match=error,
        ):
            ExcelWriter(tmp_excel, engine="odf", engine_kwargs=engine_kwargs)
    else:
        with ExcelWriter(tmp_excel, engine="odf", engine_kwargs=engine_kwargs) as _:
            pass


def test_book_and_sheets_consistent(tmp_excel):
    # GH#45687 - Ensure sheets is updated if user modifies book
    with ExcelWriter(tmp_excel) as writer:
        assert writer.sheets == {}
        table = odf.table.Table(name="test_name")
        writer.book.spreadsheet.addElement(table)
        assert writer.sheets == {"test_name": table}


@pytest.mark.parametrize(
    ["value", "cell_value_type", "cell_value_attribute", "cell_value"],
    argvalues=[
        (True, "boolean", "boolean-value", "true"),
        ("test string", "string", "string-value", "test string"),
        (1, "float", "value", "1"),
        (1.5, "float", "value", "1.5"),
        (
            datetime(2010, 10, 10, 10, 10, 10),
            "date",
            "date-value",
            "2010-10-10T10:10:10",
        ),
        (date(2010, 10, 10), "date", "date-value", "2010-10-10"),
    ],
)
def test_cell_value_type(
    tmp_excel, value, cell_value_type, cell_value_attribute, cell_value
):
    # GH#54994 ODS: cell attributes should follow specification
    # http://docs.oasis-open.org/office/v1.2/os/OpenDocument-v1.2-os-part1.html#refTable13
    from odf.namespaces import OFFICENS
    from odf.table import (
        TableCell,
        TableRow,
    )

    table_cell_name = TableCell().qname

    pd.DataFrame([[value]]).to_excel(tmp_excel, header=False, index=False)

    with pd.ExcelFile(tmp_excel) as wb:
        sheet = wb._reader.get_sheet_by_index(0)
        sheet_rows = sheet.getElementsByType(TableRow)
        sheet_cells = [
            x
            for x in sheet_rows[0].childNodes
            if hasattr(x, "qname") and x.qname == table_cell_name
        ]

        cell = sheet_cells[0]
        assert cell.attributes.get((OFFICENS, "value-type")) == cell_value_type
        assert cell.attributes.get((OFFICENS, cell_value_attribute)) == cell_value


def test_cell_value_with_line_break(tmp_excel):
    # GH#55728 a newline is written as a <text:line-break/> element, since a
    # newline in the paragraph text itself is collapsed by ODF consumers
    from odf.table import (
        TableCell,
        TableRow,
    )
    from odf.text import (
        LineBreak,
        P,
    )

    table_cell_name = TableCell().qname

    pd.DataFrame([["line1\nline2"]]).to_excel(tmp_excel, header=False, index=False)

    with pd.ExcelFile(tmp_excel) as wb:
        sheet = wb._reader.get_sheet_by_index(0)
        sheet_rows = sheet.getElementsByType(TableRow)
        sheet_cells = [
            x
            for x in sheet_rows[0].childNodes
            if hasattr(x, "qname") and x.qname == table_cell_name
        ]

        paragraphs = sheet_cells[0].getElementsByType(P)
        assert len(paragraphs) == 1
        assert len(paragraphs[0].getElementsByType(LineBreak)) == 1
        assert "\n" not in str(paragraphs[0])


def test_line_break_round_trip(tmp_excel):
    # GH#55728 writing and reading back preserves the line breaks
    expected = pd.DataFrame({"a": ["line1\nline2", "no break", "a\nb\nc"]})

    expected.to_excel(tmp_excel, index=False)
    result = pd.read_excel(tmp_excel)

    tm.assert_frame_equal(result, expected)


def test_ods_merged_cells(tmp_excel):
    # GH#49779
    from odf.opendocument import load
    from odf.table import (
        CoveredTableCell,
        TableCell,
        TableRow,
    )

    index = pd.MultiIndex.from_product([["a", "b"], [1, 2]])
    columns = pd.MultiIndex.from_tuples([("x", 1), ("x", 2), ("y", 1)])
    frame = pd.DataFrame(0, index=index, columns=columns)
    frame.to_excel(tmp_excel, startrow=1, startcol=2, merge_cells=True)

    sheet = load(tmp_excel).spreadsheet
    rows = sheet.getElementsByType(TableRow)
    cells = {
        (r, c): cell
        for r, row in enumerate(rows)
        for c, cell in enumerate(row.childNodes)
    }
    origins = {
        str(cell): (r, c)
        for (r, c), cell in cells.items()
        if cell.qname == TableCell().qname and str(cell) in {"a", "b", "x"}
    }
    assert set(origins) == {"a", "b", "x"}
    for name, (height, width) in {"a": (2, 1), "b": (2, 1), "x": (1, 2)}.items():
        r, c = origins[name]
        assert cells[r, c].getAttribute("numberrowsspanned") == str(height)
        assert cells[r, c].getAttribute("numbercolumnsspanned") == str(width)
        assert cells[r + height - 1, c + width - 1].qname == CoveredTableCell().qname
