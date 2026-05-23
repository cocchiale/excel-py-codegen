import re

from excel_py_codegen.globals import sheet_regex

def sheet_cell_maker(sheet_name, cell):
    sheet_name = re.sub(r'\W+', '_', sheet_name)  # Sostituisce tutto ciò che non è alfanumerico con "_"
    return f"{sheet_name}__{cell}"

def parse_sheet_cell(sheet_cell):
    parts = sheet_cell.rsplit('__', 1)
    if len(parts) == 2:
        sheet_name, cell = parts
        return sheet_name, cell
    else:
        raise ValueError("The string is not in the format 'sheet_name_cell'")

def get_from_ref(ref, sheet_name):
    sheet_match = re.match(sheet_regex, ref)
    sheet_ref = sheet_name
    if sheet_match and len(sheet_match.group(0)):
        sheet_ref = sheet_match.group(0)
        ref = ref.replace(sheet_ref, '')
        sheet_ref = sheet_ref.replace('!', '')

    return ref, sheet_ref
