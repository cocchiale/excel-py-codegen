from dataclasses import dataclass
from typing import Any, Callable

from openpyxl import Workbook


WorkbookBuilder = Callable[[], Workbook]


@dataclass(frozen=True)
class WorkbookCase:
    name: str
    build_workbook: WorkbookBuilder
    input_cells: dict[str, list[str]]
    output_cells: dict[str, list[str]]
    input_values: dict[str, dict[str, Any]]
    expected_outputs: dict[str, dict[str, Any]]


def build_arithmetic_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["C1"] = "=A1+B1"
    ws["C2"] = "=A1-B1"
    ws["C3"] = "=A1*B1"
    ws["C4"] = "=A1/B1"
    ws["C5"] = "=A1^2"
    ws["C6"] = "=10%"
    ws["C7"] = "=$A$1+$B$1"
    ws["C8"] = "=A1>=B1"
    ws["C9"] = "=A1<>B1"

    return wb


def build_aggregation_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["B1"] = "=SUM(A1:A3)"
    ws["B2"] = "=AVERAGE(A1:A3)"
    ws["B3"] = "=MAX(A1:A3)"
    ws["B4"] = "=MIN(A1:A3)"
    ws["B5"] = "=COUNT(A1:A4)"
    ws["B6"] = "=SUM(A1:A4)"

    return wb


def build_logic_text_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["C1"] = '=IF(A1>2,"YES","NO")'
    ws["C2"] = "=AND(A1>0,A1<10)"
    ws["C3"] = "=OR(A1<0,A1=5)"
    ws["C4"] = "=NOT(A1=5)"
    ws["C5"] = "=LEN(B1)"
    ws["C6"] = '=CONCAT(B1,"-",A1)'
    ws["C7"] = '=CONCATENATE(B1,"-",A1)'
    ws["C8"] = "=LEFT(B1,2)"
    ws["C9"] = "=RIGHT(B1,3)"
    ws["C10"] = "=MID(B1,2,3)"
    ws["C11"] = '=B1&"-"&"X"'

    return wb


def build_math_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["B1"] = "=ROUND(A1,1)"
    ws["B2"] = "=ROUNDUP(A1,1)"
    ws["B3"] = "=ROUNDDOWN(A1,1)"
    ws["B4"] = "=TRUNC(A1,1)"
    ws["B5"] = "=MOD(10,3)"
    ws["B6"] = "=POWER(3,2)"
    ws["B7"] = "=SQRT(25)"

    return wb


def build_cross_sheet_workbook() -> Workbook:
    wb = Workbook()
    inputs = wb.active
    inputs.title = "Inputs"
    calc = wb.create_sheet("Calc")

    calc["A1"] = "=Inputs!A1+Inputs!B1"
    calc["A2"] = "=SUM(Inputs!A1:Inputs!B1)"
    calc["A3"] = '=IF(Inputs!A1>Inputs!B1,"A","B")'

    return wb


def build_lazy_error_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["B1"] = '=IF(A1>0,"SAFE",1/0)'
    ws["B2"] = '=IF(A1<0,1/0,"SAFE")'
    ws["B3"] = '=IFERROR(A1/0,"DIV ERROR")'
    ws["B4"] = '=IFERROR(A1+2,"NO ERROR")'

    return wb


def build_local_separator_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["B1"] = "=SUM(A1;A2;A3)"
    ws["B2"] = '=IF(A1>A2;"A";"B")'

    return wb


def build_lookup_2d_range_workbook() -> Workbook:
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"

    ws["A1"] = "code"
    ws["B1"] = "value"
    ws["A2"] = "A"
    ws["B2"] = 10
    ws["A3"] = "B"
    ws["B3"] = 20
    ws["A4"] = "C"
    ws["B4"] = 30
    ws["D1"] = '=VLOOKUP(C1,A2:B4,2,TRUE)'
    ws["D2"] = "=INDEX(A2:B4,2,2)"

    return wb


WORKBOOK_CASES = [
    WorkbookCase(
        name="arithmetic_and_references",
        build_workbook=build_arithmetic_workbook,
        input_cells={"Sheet1": ["A1", "B1"]},
        output_cells={"Sheet1": ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9"]},
        input_values={"Sheet1": {"A1": 10, "B1": 4}},
        expected_outputs={
            "Sheet1": {
                "C1": 14,
                "C2": 6,
                "C3": 40,
                "C4": 2.5,
                "C5": 100,
                "C6": 0.1,
                "C7": 14,
                "C8": True,
                "C9": True,
            }
        },
    ),
    WorkbookCase(
        name="aggregation_flat_ranges",
        build_workbook=build_aggregation_workbook,
        input_cells={"Sheet1": ["A1", "A2", "A3"]},
        output_cells={"Sheet1": ["B1", "B2", "B3", "B4", "B5", "B6"]},
        input_values={"Sheet1": {"A1": 2, "A2": 4, "A3": 6}},
        expected_outputs={
            "Sheet1": {
                "B1": 12,
                "B2": 4,
                "B3": 6,
                "B4": 2,
                "B5": 3,
                "B6": 12,
            }
        },
    ),
    WorkbookCase(
        name="logic_and_text",
        build_workbook=build_logic_text_workbook,
        input_cells={"Sheet1": ["A1", "B1"]},
        output_cells={
            "Sheet1": ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8", "C9", "C10", "C11"]
        },
        input_values={"Sheet1": {"A1": 5, "B1": "ABCDE"}},
        expected_outputs={
            "Sheet1": {
                "C1": "YES",
                "C2": True,
                "C3": True,
                "C4": False,
                "C5": 5,
                "C6": "ABCDE-5",
                "C7": "ABCDE-5",
                "C8": "AB",
                "C9": "CDE",
                "C10": "BCD",
                "C11": "ABCDE-X",
            }
        },
    ),
    WorkbookCase(
        name="math_functions",
        build_workbook=build_math_workbook,
        input_cells={"Sheet1": ["A1"]},
        output_cells={"Sheet1": ["B1", "B2", "B3", "B4", "B5", "B6", "B7"]},
        input_values={"Sheet1": {"A1": 2.66}},
        expected_outputs={
            "Sheet1": {
                "B1": 2.7,
                "B2": 2.7,
                "B3": 2.6,
                "B4": 2.6,
                "B5": 1,
                "B6": 9,
                "B7": 5,
            }
        },
    ),
    WorkbookCase(
        name="simple_cross_sheet_references",
        build_workbook=build_cross_sheet_workbook,
        input_cells={"Inputs": ["A1", "B1"]},
        output_cells={"Calc": ["A1", "A2", "A3"]},
        input_values={"Inputs": {"A1": 7, "B1": 3}},
        expected_outputs={"Calc": {"A1": 10, "A2": 10, "A3": "A"}},
    ),
    WorkbookCase(
        name="lazy_if_and_iferror",
        build_workbook=build_lazy_error_workbook,
        input_cells={"Sheet1": ["A1"]},
        output_cells={"Sheet1": ["B1", "B2", "B3", "B4"]},
        input_values={"Sheet1": {"A1": 5}},
        expected_outputs={
            "Sheet1": {
                "B1": "SAFE",
                "B2": "SAFE",
                "B3": "DIV ERROR",
                "B4": 7,
            }
        },
    ),
    WorkbookCase(
        name="localized_argument_separators",
        build_workbook=build_local_separator_workbook,
        input_cells={"Sheet1": ["A1", "A2", "A3"]},
        output_cells={"Sheet1": ["B1", "B2"]},
        input_values={"Sheet1": {"A1": 3, "A2": 2, "A3": 1}},
        expected_outputs={"Sheet1": {"B1": 6, "B2": "A"}},
    ),
    WorkbookCase(
        name="lookup_with_2d_ranges",
        build_workbook=build_lookup_2d_range_workbook,
        input_cells={"Sheet1": ["C1"]},
        output_cells={"Sheet1": ["D1", "D2"]},
        input_values={"Sheet1": {"C1": "B"}},
        expected_outputs={"Sheet1": {"D1": 20, "D2": 20}},
    ),
]
