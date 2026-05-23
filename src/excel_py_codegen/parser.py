import re
from openpyxl.formula import Tokenizer

from excel_py_codegen.exceptions import ExcelFunctionMissingError
from excel_py_codegen.globals import excel_functions_hs, sheet_regex
from excel_py_codegen.utils import sheet_cell_maker

def token_to_python(formula: str, sheet_name: str, python_functions_set: set):
    # print(formula + "\n", "\n".join("%12s%11s%9s" % (t.value, t.type, t.subtype) for t in Tokenizer(formula).items))

    formula = unescape_excel_string_literals(formula) # Remove '""' (used to escape ") but not empty strings
    formula = clean_formula_xlfn(formula)

    dependencies = []
    res = ''
    tokenizer_items = list(Tokenizer(formula).items)  # Convert the generator to a list for indexed access

    index = 0
    in_array = False  # Tracking whether we are inside an array context
    current_array_depth = 0  # To keep track of the depth of nested arrays

    while index < len(tokenizer_items):
        token = tokenizer_items[index]
        val, type_curr, subtype = token.value, token.type, token.subtype

        # Argument separators always have type 'SEP' and can have one of two
        # subtypes: 'ARG', 'ROW'. 'ARG' is used for the ',' token, when used to
        # delimit either function arguments or array elements. 'ROW' is used for
        # the ';' token, which is always used to delimit rows in an array
        # literal.
        if type_curr == 'SEP':
            if in_array:
                if subtype == 'ARG':
                    res += ', '  # Columns in a row
                elif subtype == 'ROW':
                    res += '],['  # End of row, start a new row
                else:
                    raise Exception(f'SEP subtype not managed inside array: {subtype}')
            else:
                res += ','
            
        # No subtype specified, values could be '(' and ')'
        elif type_curr == 'PAREN':
            res += val

        # Subtypes could be 'OPEN' or 'CLOSE'
        elif type_curr == 'FUNC':
            if subtype == 'OPEN':
                val = val.replace('(', '')
                py_func = excel_functions_hs.get(val)
                if not py_func:
                    print(formula + "\n", "\n".join("%12s%11s%9s" % (t.value, t.type, t.subtype) for t in Tokenizer(formula).items))
                    raise ExcelFunctionMissingError('Function not managed: ' + val)
                res += py_func + '('
                python_functions_set.add(py_func)
            elif subtype == 'CLOSE':
                res += val
            else:
                raise Exception('FUNC subtype not managed: ' + subtype)

        elif type_curr == 'OPERAND':
            # Literal operands are always of type 'OPERAND' and can be of subtype
            # 'TEXT' (for text strings), 'NUMBER' (for all numeric types), 'LOGICAL'
            # (for TRUE and FALSE), 'ERROR' (for literal error values), or 'RANGE'
            # (for all range references).
            if subtype == 'RANGE':
                # !!!TODO possono essere anche nomi di range (NamedRange, Table1[Column])
                val_clean = val.replace('$', '')
                # Check if the next token is a WHITE-SPACE followed by another token
                if index + 2 < len(tokenizer_items) and tokenizer_items[index + 1].type == 'WHITE-SPACE':
                    next_token = tokenizer_items[index + 1]
                    next_next_token = tokenizer_items[index + 2]

                    # Combine current RANGE, the space, and the next token
                    val_range = val_clean
                    val_space = next_token.value
                    val_next = next_next_token.value 
                    if next_next_token.type == 'OPERAND' and next_next_token.subtype == 'RANGE':
                        val_next = val_next.replace('$', '')
                    curr_intersection = val_range + val_space + val_next

                    # Construct references_obj for the RANGE
                    references_obj = {
                        "references": [],
                        "ranges": [],
                        "unions": [],
                        "intersections": [curr_intersection]
                    }

                    if is_range(val_range): 
                        references_obj['ranges'].append(val_range)
                    else:
                        references_obj['references'].append(val_range)
                        
                    if is_range(val_next): 
                        references_obj['ranges'].append(val_next)
                    else:
                        references_obj['references'].append(val_next)

                    # Translate the formula for the RANGE and add to result
                    translated = translate_formula(curr_intersection, references_obj, sheet_name, dependencies)
                    res += translated

                    # Skip the next two tokens (space and next token)
                    index += 2
                else:
                    # Handle RANGE normally
                    references_obj = {
                        "references": [val_clean] if ':' not in val_clean else [],
                        "ranges": [val_clean] if ':' in val_clean else [],
                        "unions": [],
                        "intersections": []
                    }
                    res += translate_formula(val_clean, references_obj, sheet_name, dependencies)

            elif subtype in ['TEXT', 'NUMBER']:
                res += val
            elif subtype == 'LOGICAL':
                # TRUE, FALSE
                res += val.capitalize()
            elif subtype == 'ERROR': # !!!TODO
                # #NULL! #DIV/0! #VALUE! #REF! #NAME? #NUM! #N/A #GETTING_DATA
                raise Exception('OPERAND subtype ERROR found: ' + subtype)
            else:
                raise Exception('OPERAND subtype not managed: ' + subtype)

        # No subtype specified
        elif type_curr == 'OPERATOR-INFIX':
            if val == '&':
                res += '+'
            elif val == '=':
                res += '=='
            elif val == '<>':
                res += '!='
            elif val == '^':
                res += '**'
            elif val in ['+', '-', '*', '/', '<=', '>=', '<', '>']:
                res += val
            else:
               print('OPERATOR-INFIX value not managed: ' + val)
               res += val

        # No subtype specified, values could be '+' and '-'
        elif type_curr == 'OPERATOR-PREFIX':
            if val in ['+', '-']:
                res += val
            else:
               print('OPERATOR-PREFIX value not managed: ' + val)
               res += val

        # No subtype specified, only val is '%'
        elif type_curr == 'OPERATOR-POSTFIX':
            if val == '%':
                res += '/100'
            else:
               print('OPERATOR-POSTFIX value not managed: ' + val)
               res += val

        # No subtype specified
        elif type_curr == 'WHITE-SPACE':
            res += val

        # No subtype specified
        # Could be mono or multi-dimensional        
        elif type_curr == 'ARRAY':
            if subtype == 'START':
                python_functions_set.add('np')
                # Must use NumPy for operation element-wise, like array * 2 which multiply each element by two
                # python native repeat the list
                res += 'np.array([' * (current_array_depth + 1)  # Opening array with depth tracking
                in_array = True
                current_array_depth += 1  # Increase depth of array
            elif subtype == 'STOP':
                res += '])' * current_array_depth  # Closing array at all levels of depth
                in_array = False
                current_array_depth -= 1  # Decrease depth of array
            else:
                raise Exception(f'ARRAY subtype not managed: {subtype}')

        # No subtype specified
        # Value is the entire formula, if it does not start with '=' (should never happen)
        elif type_curr == 'LITERAL':
            res += val

        else:
            raise Exception('Token not managed: ' + ("%12s%11s%9s" % (token.value, token.type, token.subtype)))

        index += 1

    res = rewrite_lazy_functions(res, python_functions_set)
    return res, dependencies


def rewrite_lazy_functions(expr: str, python_functions_set: set):
    """
    Rewrites Excel functions that must not eagerly evaluate all branches.

    Python evaluates function arguments before entering a function call. Excel
    does not do that for important cases such as IF branches and IFERROR's
    fallback. The parser first emits ordinary function-like expressions, then
    this pass rewrites the lazy functions into Python expressions that preserve
    that behavior.
    """
    rewritten = _rewrite_lazy_calls(expr)
    if rewritten != expr:
        python_functions_set.discard("xl_if")
    return rewritten


def _rewrite_lazy_calls(expr: str):
    result = []
    index = 0

    while index < len(expr):
        call_name = _lazy_call_at(expr, index)
        if not call_name:
            result.append(expr[index])
            index += 1
            continue

        args_start = index + len(call_name) + 1
        args_end = _find_matching_paren(expr, args_start - 1)
        args = [
            _rewrite_lazy_calls(arg.strip())
            for arg in _split_top_level_args(expr[args_start:args_end])
        ]

        if call_name == "xl_if":
            false_arg = args[2] if len(args) > 2 else '""'
            result.append(f"(({args[1]}) if ({args[0]}) else ({false_arg}))")
        elif call_name == "xl_iferror":
            result.append(f"xl_iferror(lambda: ({args[0]}), lambda: ({args[1]}))")
        else:
            result.append(expr[index:args_end + 1])

        index = args_end + 1

    return "".join(result)


def _lazy_call_at(expr: str, index: int):
    for call_name in ("xl_iferror", "xl_if"):
        if expr.startswith(f"{call_name}(", index):
            return call_name
    return None


def _find_matching_paren(expr: str, open_index: int):
    depth = 0
    in_string = False
    index = open_index

    while index < len(expr):
        char = expr[index]
        if char == '"':
            in_string = not in_string
        elif not in_string:
            if char == '(':
                depth += 1
            elif char == ')':
                depth -= 1
                if depth == 0:
                    return index
        index += 1

    raise ValueError(f"Unmatched parenthesis in expression: {expr}")


def _split_top_level_args(args_expr: str):
    args = []
    start = 0
    paren_depth = 0
    bracket_depth = 0
    in_string = False

    for index, char in enumerate(args_expr):
        if char == '"':
            in_string = not in_string
        elif not in_string:
            if char == '(':
                paren_depth += 1
            elif char == ')':
                paren_depth -= 1
            elif char == '[':
                bracket_depth += 1
            elif char == ']':
                bracket_depth -= 1
            elif char == ',' and paren_depth == 0 and bracket_depth == 0:
                args.append(args_expr[start:index])
                start = index + 1

    args.append(args_expr[start:])
    return args

def unescape_excel_string_literals(formula: str):
    """
    This helper function processes matched string literals.
    In Excel formulas, string literals are enclosed in double quotes,
    and a double quote inside a string is represented as two double quotes ("").
    This function converts those double double-quotes into a single double-quote.

    Args:
        formula (str): The original formula.

    Returns:
        str: Formula cleaned.
    """
    
    def unescape_quotes(match):
        inner = match.group(1)
        unescaped = inner.replace('""', '"') 
        return f'"{unescaped}"'

    # Replace only literal strings
    formula = re.sub(r'"(.*?)"', unescape_quotes, formula)
    return formula

def clean_formula_xlfn(formula: str):
    """
    When Microsoft introduced modern functions in Excel they started adding them under an 
    internal namespace called _xlfn., which stands for Excel Function Namespace.
    So when openpyxl reads an .xlsx file and finds formulas that are not in the "classic" 
    set, it displays them with _xlfn. in front, like _xlfn.CONCAT

    Args:
        formula (str): The original formula.

    Returns:
        str: Formula cleaned.
    """

    parts = re.split(r'(".*?")', formula)  # split formula and maintains texts
    for i in range(len(parts)):
        if not parts[i].startswith('"'):
            parts[i] = parts[i].replace('_xlfn.', '')  # doesn't clean occurences in texts
    return ''.join(parts)

def translate_formula(formula, references_obj, sheet_name, dependencies_curr):
    """
    Translates Excel references into Python-compatible references using a predefined object of references.

    Args:
        formula (str): The original formula.
        references_obj (dict): Object containing arrays of identified references (cells, ranges, unions, intersections).
        sheet_name (str): Current sheet name.

    Returns:
        str: Formula translated into Python syntax.
    """

    def get_sheet(sheet_name, reference):
        sheet_initial = sheet_name
        sheet_match = re.match(sheet_regex, reference)
        curr_sheet = None
        
        if sheet_match and len(sheet_match.group(0)):
            curr_sheet = sheet_match.group(0)
            sheet_name = curr_sheet.replace('!', '')
        else:
            sheet_name = sheet_initial

        return sheet_name, curr_sheet
    
    def process_reference_core(reference, sheet_name, dependencies_curr):
        sheet_name, curr_sheet = get_sheet(sheet_name, reference)

        reference_with_sheet = reference  # salva l'originale per sostituzione dopo

        if ":" in reference: # Range (e.g., A1:B10)
            dependencies_curr += expand_excel_range_to_string(reference, None)
            return expand_excel_range_to_string(reference, sheet_name, as_matrix=True), reference_with_sheet
        else:
            dependencies_curr.append(reference)
            if curr_sheet:
                reference = reference.replace(curr_sheet, '')
            return sheet_cell_maker(sheet_name, reference.replace('$', '')), reference_with_sheet


    # Helper function to process individual references
    def process_reference(reference, sheet_name, formula, dependencies_curr):
        res, reference = process_reference_core(reference, sheet_name, dependencies_curr)
        if type(res) == list:
            res = ",".join(res)

        formula = re.sub(rf'\b{re.escape(reference)}\b', res, formula)
        return formula

    def process_union(reference, sheet_name, formula, dependencies_curr):
        sub_references = reference.split(",")
        for sub_ref in sub_references: 
            formula = process_reference(sub_ref, sheet_name, formula, dependencies_curr)

        return formula

    # Process intersection references specifically
    def process_intersection(intersection, sheet_name, formula, dependencies_curr):
        # Split the intersection (e.g., "A1:A10 A5:B5" → ["A1:A10", "A5:B5"])
        intersect_parts = intersection.split(" ")

        res = None
        for part in intersect_parts:
            temp, part = process_reference_core(part, sheet_name, dependencies_curr)
            temp = temp if isinstance(temp, list) else [temp]
            temp_set = set(temp)  # Convert to set for intersection
            res = temp_set if res is None else res & temp_set

        # Convert the result back to a list and join for the formula
        res = list(res) if res is not None else []
        formula = re.sub(rf'\b{re.escape(intersection)}\b', ",".join(res), formula)
        return formula

    if "intersections" in references_obj:
        for intersection in sorted(references_obj["intersections"], key=len, reverse=True):  # Sort to avoid conflicts
            formula = process_intersection(intersection, sheet_name, formula, dependencies_curr)
            
    if "unions" in references_obj:
        for union in sorted(references_obj["unions"], key=len, reverse=True):  # Sort to avoid conflicts
            formula = process_union(union, sheet_name, formula, dependencies_curr)

    # Process all types of references in the references_obj
    for ref_type in ["ranges", "references"]:
        if ref_type in references_obj:
            for reference in sorted(references_obj[ref_type], key=len, reverse=True):  # Sort to avoid conflicts
                formula = process_reference(reference, sheet_name, formula, dependencies_curr)

    return formula

def is_range(s: str):
    return ':' in s

def expand_excel_range_to_string(range_str, sheet_name, as_matrix=False):
    """
    Expands an Excel range (e.g., 'A1:B10' or '$A$1:$B$10') 
    and returns a string containing all the cells involved, separated by commas.
    
    Parameters:
        range_str (str): The range in Excel format.
        
    Returns:
        str: A string of all cells in the range separated by commas.
    """
    # Remove absolute reference symbols ($)
    range_str = range_str.replace('$', '')
    sheet_initial = sheet_name

    sheet_match = re.match(sheet_regex, range_str)
    if sheet_match and sheet_match.group(0):
        curr_sheet = sheet_match.group(0)
        sheet_name = curr_sheet.replace('!', '')
        range_str = range_str.replace(curr_sheet, '')
    else: sheet_name = sheet_initial

    # Check the validity of the range
    match = re.match(r'^([A-Z]+)(\d+):([A-Z]+)(\d+)$', range_str)
    if not match:
        raise ValueError(f"Invalid range: '{range_str}'")

    # Extract the range boundaries
    col_start, row_start, col_end, row_end = match.groups()
    row_start, row_end = int(row_start), int(row_end)

    # Convert column letters to numbers
    def col_to_num(col):
        num = 0
        for c in col:
            num = num * 26 + (ord(c.upper()) - ord('A') + 1)
        return num

    # Convert numbers to column letters
    def num_to_col(num):
        col = ''
        while num > 0:
            num, remainder = divmod(num - 1, 26)
            col = chr(remainder + ord('A')) + col
        return col

    # Calculate column numbers
    col_start_num = col_to_num(col_start)
    col_end_num = col_to_num(col_end)

    rows = []
    for row_num in range(row_start, row_end + 1):
        row = []
        for col_num in range(col_start_num, col_end_num + 1):
            _cell = f"{num_to_col(col_num)}{row_num}"
            res = _cell
            if sheet_name and sheet_initial: res = sheet_cell_maker(sheet_name, _cell)
            elif sheet_name and not sheet_initial: res = f"{sheet_name}!{_cell}"
            row.append(res)
        rows.append(row)

    if as_matrix:
        return "[" + ",".join("[" + ",".join(row) + "]" for row in rows) + "]"

    return [cell for row in rows for cell in row]
