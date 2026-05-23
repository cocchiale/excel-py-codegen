import re
import logging

import openpyxl

from excel_py_codegen.dependency_graph import detect_cycles, sort_dependencies
from excel_py_codegen.exceptions import DependencyCycleError
from excel_py_codegen.parser import token_to_python
from excel_py_codegen.utils import get_from_ref, parse_sheet_cell, sheet_cell_maker

logging.basicConfig(
    format='%(asctime)s %(levelname)s: %(message)s',
    level=logging.INFO,
    datefmt='%Y-%m-%d %H:%M:%S'
)

def generate_python_code(excel_file, input_cells, output_cells, file_name="calculated_function.py"):
    """
    Generates an autonomous Python function that replicates calculations from an Excel file, 
    including support for absolute references, ranges, and unions.
    """
    
    logging.info('Start program')
    # Load the Excel workbook
    wb = openpyxl.load_workbook(excel_file, data_only=False)
    
    python_functions_set = set()  # functions used at least one time

    # Dictionaries to store dependencies and calculations per sheet
    dependencies_per_sheet = {}
    calculations_per_sheet = {}
    global_dependencies = {}  # Global dictionary for all dependencies
    global_calculations = {}  # Global dictionary for all calculations
    
    # Dict to mark all cells that are in at least one dependency
    cells_used = {}

    # Analyze each sheet
    for sheet_name in wb.sheetnames:
        sheet = wb[sheet_name]

        dependencies_per_sheet[sheet_name] = {}
        dependencies = dependencies_per_sheet[sheet_name]
        if sheet_name not in calculations_per_sheet:
            calculations_per_sheet[sheet_name] = {}
        calculations = calculations_per_sheet[sheet_name]

        # Analyze all cells in the sheet
        for row in sheet.iter_rows():
            for cell in row:
                curr_coordinate = cell.coordinate 

                if cell.value and isinstance(cell.value, str) and cell.value.startswith('='):
                    # print(sheet_name + curr_coordinate)
                    formula, dependencies[curr_coordinate] = token_to_python(cell.value, sheet_name, python_functions_set)
                    calculations[curr_coordinate] = formula

                elif cell.value is not None:
                    # Cells with static values
                    calculations[curr_coordinate] = repr(cell.value)
                    dependencies[curr_coordinate] = []

                sheet_cell = sheet_cell_maker(sheet_name, curr_coordinate)
                if curr_coordinate in calculations:
                    global_calculations[sheet_cell] = calculations[curr_coordinate]
                if curr_coordinate in dependencies:
                    global_dependencies[sheet_cell] = []

        # Checking for cycles in dependencies
        if detect_cycles(dependencies_per_sheet[sheet_name]):
            raise DependencyCycleError(f"Cycle detected in sheet: {sheet_name}")
        
        # Process the dependencies
        for cell, refs in dependencies.items():
            for ref in refs:
                ref, sheet_ref = get_from_ref(ref, sheet_name)
                ref_sheet_cell = sheet_cell_maker(sheet_ref, ref)
                # Ensure all referenced cells are initialized
                if ref_sheet_cell not in global_calculations:
                    global_calculations[ref_sheet_cell] = "None"  # Default value for uninitialized cells
                
                global_dependencies[sheet_cell_maker(sheet_name, cell)]\
                    .append(ref_sheet_cell)
                cells_used[ref_sheet_cell] = True
    logging.info('Analysis end')

    def find_used_inputs(output_cells_set, dependencies_graph):
        used = set()
        stack = list(output_cells_set)

        while stack:
            current = stack.pop()
            if current in used:
                continue
            used.add(current)
            for dep in dependencies_graph.get(current, []):
                stack.append(dep)
        
        return used

    # Set of all output cells like 'Sheet!Cell'
    output_sheet_cells = {
        sheet_cell_maker(sheet, cell)
        for sheet, cells in output_cells.items()
        for cell in cells
    }

    # Cells actually needed to calculate the outputs
    necessary_cells = find_used_inputs(output_sheet_cells, global_dependencies)

    filtered_input_cells = {
        sheet: [cell for cell in cells if sheet_cell_maker(sheet, cell) in necessary_cells]
        for sheet, cells in input_cells.items()
    }

    # Generate Python code
    if python_functions_set:
        python_code = (
            f"from excel_py_codegen.runtime.xl_functions import "
            f"{', '.join(sorted(python_functions_set))}\n\n"
        )
    else:
        python_code = ""

    python_code += "def calculate_excel(input_values):\n"
    python_code += "    \"\"\"Generated function to calculate values from a given Excel file.\"\"\"\n\n"
    python_code += "    output = {}\n\n"
    
    python_code += "    calcs = {}\n\n"

    python_code += "    # Input variables\n"
    for sheet_name in wb.sheetnames:
        if sheet_name in filtered_input_cells:
            for cell in filtered_input_cells[sheet_name]:
                var = sheet_cell_maker(sheet_name, cell)
                python_code += (
                    f"    calcs['{var}'] = input_values['{sheet_name}']['{cell}']\n"
                )
    python_code += "\n"
    logging.info('Inputs end')

    python_code += "    # Calculations\n"
    # List of all variables (for replacements)
    output_var_names = {
        sheet_cell_maker(s, c)
        for s, cells in output_cells.items()
        for c in cells
    }
    all_vars = sorted(
        set(cells_used.keys()).union(output_var_names),
        key=len, reverse=True
    )
    logging.info('Calcs sorted')

    # Precompilazione
    compiled_vars = [
        (re.compile(rf"\b{re.escape(var)}\b"), f"calcs['{var}']")
        for var in all_vars
    ]

    python_lines = []

    # print(input_cells)
    # print(necessary_cells)
    # print(filtered_input_cells)

    for sheet_cell in sort_dependencies(global_dependencies):
        sheet_name, cell = parse_sheet_cell(sheet_cell)
        
        # Ignore inputs
        if sheet_name in input_cells and cell in input_cells[sheet_name]:
            continue
        # Ignore not used and outputs
        if sheet_cell not in necessary_cells:
            continue

        expr = global_calculations[sheet_cell]
        # Replace every var with calcs['…']
        for pattern, repl in compiled_vars:
            expr = pattern.sub(repl, expr)

        python_lines.append(f"    calcs['{sheet_cell}'] = {expr}")

    python_code += '\n'.join(python_lines)
    python_code += "\n\n"
    logging.info('Calcs end')

    # Outputs
    for sheet_name in wb.sheetnames:
        if sheet_name in output_cells:
            python_code += f"    # Outputs for sheet {sheet_name}\n"
            python_code += f"    output['{sheet_name}'] = {{\n"
            for cell in output_cells[sheet_name]:
                var = sheet_cell_maker(sheet_name, cell)
                python_code += f"        '{cell}': calcs['{var}'],\n"
            python_code += "    }\n\n"

    python_code += "    return output\n"
    logging.info('Outputs end')

    # print(python_code)

    # Write the generated code to a file
    with open(file_name, "w", encoding='utf-8') as file:
        file.write(python_code)

    print(f"Generated function saved in {file_name}")
    logging.info('Generation end')
