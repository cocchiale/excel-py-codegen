import contextlib
import io
import logging
import sys
import tempfile
from importlib.util import module_from_spec, spec_from_file_location
from pathlib import Path

from openpyxl import Workbook

from excel_py_codegen.codegen import generate_python_code


def import_generated_module(path: Path):
    spec = spec_from_file_location("quickstart_generated", path)
    module = module_from_spec(spec)
    sys.modules["quickstart_generated"] = module
    spec.loader.exec_module(module)
    return module


def create_workbook(path: Path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Quote"

    ws["C1"] = "=A1+B1"
    ws["C2"] = "=IF(C1>100,\"high\",\"standard\")"
    ws["C3"] = "=ROUND(C1*0.22,2)"

    wb.save(path)


def main():
    logging.getLogger().setLevel(logging.WARNING)

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        workbook_path = tmpdir_path / "quote.xlsx"
        generated_path = tmpdir_path / "quote_generated.py"

        create_workbook(workbook_path)

        with contextlib.redirect_stdout(io.StringIO()):
            generate_python_code(
                workbook_path,
                input_cells={"Quote": ["A1", "B1"]},
                output_cells={"Quote": ["C1", "C2", "C3"]},
                file_name=generated_path,
            )

        generated = import_generated_module(generated_path)
        result = generated.calculate_excel({"Quote": {"A1": 80, "B1": 35}})
        print(result)


if __name__ == "__main__":
    main()
