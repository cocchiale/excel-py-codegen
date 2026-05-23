import os
import tempfile
from importlib.util import module_from_spec, spec_from_file_location

from openpyxl import Workbook

from excel_py_codegen.codegen import generate_python_code


def import_generated_module(path):
    spec = spec_from_file_location("calculated_function", path)
    module = module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def create_test_excel(path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws["C1"] = "=SUM(A1,B1)"
    ws["D1"] = "=AVERAGE(A1,B1)"
    ws["E1"] = "=IF(D1=3,\"YES\",\"NO\")"
    # ws["F1"] = "=IFERROR(A1/0, \"NUM ERROR\")"
    ws["G1"] = "=MAX(A1,B1)"
    ws["G2"] = "=MIN(A1,B1)"
    ws["H1"] = "=COUNT(A1,B1,Z9)"
    ws["I1"] = "=LEN(E1)"
    ws["J1"] = "=CONCAT(E1,\"_CONCAT\")"
    ws["J2"] = "=CONCATENATE(E1,\"_CONCAT\")"
    ws["K1"] = "=LEFT(E1,1)"
    ws["K2"] = "=RIGHT(E1,2)"
    ws["K3"] = "=MID(E1,1,2)"
    # ws["L1"] = "=VLOOKUP(5;A1:D10;2;FALSE)"
    # ws["L2"] = "=HLOOKUP(5;A1:D10;2;FALSE)"
    ws["M1"] = "=ROUND(2.66,1)"
    ws["M2"] = "=ROUNDUP(2.66,1)"
    ws["M3"] = "=ROUNDDOWN(2.66,1)"
    ws["M4"] = "=TRUNC(2.66,1)"
    ws["N1"] = "=MOD(4,2)"
    ws["O1"] = "=POWER(C1,2)"
    ws["O2"] = "=SQRT(25)"

    wb.save(path)


def test_generated_excel_function_end_to_end():
    with tempfile.TemporaryDirectory() as tmpdir:
        excel_path = os.path.join(tmpdir, "test.xlsx")
        py_path = os.path.join(tmpdir, "calculated_function.py")

        create_test_excel(excel_path)

        input_cells = {"Sheet1": ["A1", "B1"]}
        # "F1",
        output_cells = {"Sheet1": ["C1","D1","E1","G1","G2","H1","I1","J1","J2","K1","K2","K3","M1","M2","M3","M4","N1","O1","O2",]}


        generate_python_code(excel_path, input_cells, output_cells, file_name=py_path)

        mod = import_generated_module(py_path)

        inputs = {
            "Sheet1": {"A1": 2, "B1": 4}
        }
        result = mod.calculate_excel(inputs)
        print(result)

        assert result["Sheet1"]["C1"] == 6
        assert result["Sheet1"]["D1"] == 3
        assert result["Sheet1"]["E1"] == "YES"
        # assert result["Sheet1"]["F1"] == "NUM ERROR"
        assert result["Sheet1"]["G1"] == 4
        assert result["Sheet1"]["G2"] == 2
        assert result["Sheet1"]["H1"] == 2
        assert result["Sheet1"]["I1"] == 3
        assert result["Sheet1"]["J1"] == "YES_CONCAT"
        assert result["Sheet1"]["J2"] == "YES_CONCAT"
        assert result["Sheet1"]["K1"] == "Y"
        assert result["Sheet1"]["K2"] == "ES"
        assert result["Sheet1"]["K3"] == "YE"
        assert result["Sheet1"]["M1"] == 2.7
        assert result["Sheet1"]["M2"] == 2.7
        assert result["Sheet1"]["M3"] == 2.6
        assert result["Sheet1"]["M4"] == 2.6
        assert result["Sheet1"]["N1"] == 0
        assert result["Sheet1"]["O1"] == 36
        assert result["Sheet1"]["O2"] == 5


def test_generated_static_workbook_has_no_empty_runtime_import():
    with tempfile.TemporaryDirectory() as tmpdir:
        excel_path = os.path.join(tmpdir, "static.xlsx")
        py_path = os.path.join(tmpdir, "calculated_function.py")

        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws["A1"] = 3
        wb.save(excel_path)

        generate_python_code(excel_path, {}, {"Sheet1": ["A1"]}, file_name=py_path)

        generated_code = open(py_path, encoding="utf-8").read()
        assert "from excel_py_codegen.runtime.xl_functions import" not in generated_code

        mod = import_generated_module(py_path)
        assert mod.calculate_excel({}) == {"Sheet1": {"A1": 3}}
