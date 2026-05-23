import sys
from importlib.util import module_from_spec, spec_from_file_location

import pytest

from excel_py_codegen.codegen import generate_python_code
from tests.workbook_cases import WORKBOOK_CASES, WorkbookCase


def import_generated_module(path):
    module_name = f"generated_{path.stem}"
    spec = spec_from_file_location(module_name, path)
    module = module_from_spec(spec)
    sys.modules[module_name] = module
    spec.loader.exec_module(module)
    return module


@pytest.mark.parametrize("case", WORKBOOK_CASES, ids=lambda case: case.name)
def test_supported_excel_workbook_contract(case: WorkbookCase, tmp_path):
    workbook_path = tmp_path / f"{case.name}.xlsx"
    generated_path = tmp_path / f"{case.name}_generated.py"

    workbook = case.build_workbook()
    workbook.save(workbook_path)

    generate_python_code(
        workbook_path,
        case.input_cells,
        case.output_cells,
        file_name=generated_path,
    )

    generated = import_generated_module(generated_path)
    actual_outputs = generated.calculate_excel(case.input_values)

    assert actual_outputs == case.expected_outputs
