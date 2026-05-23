from excel_py_codegen.runtime.xl_functions import xl_round


def calculate_excel(input_values):
    """Generated function to calculate values from a given Excel file."""

    output = {}

    calcs = {}

    # Input variables
    calcs['Quote__A1'] = input_values['Quote']['A1']
    calcs['Quote__B1'] = input_values['Quote']['B1']

    # Calculations
    calcs['Quote__C1'] = calcs['Quote__A1']+calcs['Quote__B1']
    calcs['Quote__C2'] = ("high" if calcs['Quote__C1']>100 else "standard")
    calcs['Quote__C3'] = xl_round(calcs['Quote__C1']*0.22,2)

    # Outputs for sheet Quote
    output['Quote'] = {
        'C1': calcs['Quote__C1'],
        'C2': calcs['Quote__C2'],
        'C3': calcs['Quote__C3'],
    }

    return output
