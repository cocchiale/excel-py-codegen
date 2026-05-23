import pytest

from excel_py_codegen.exceptions import ExcelFunctionMissingError
from excel_py_codegen.parser import token_to_python

def test_right_formula():
  parsed, deps = token_to_python('=ROUNDUP(AVERAGE(LEN(CONCAT("raa"; "vgcxvz"));B6:D6;Foglio1!C8:E8;Foglio1!C4);2)', "Foglio2", set())

  res_parsed = 'xl_roundup(xl_average(xl_len(xl_concat("raa", "vgcxvz")),[[Foglio2__B6,Foglio2__C6,Foglio2__D6]],[[Foglio1__C8,Foglio1__D8,Foglio1__E8]],Foglio1__C4),2)'
  res_deps = ['B6', 'C6', 'D6', 'Foglio1!C8', 'Foglio1!D8', 'Foglio1!E8', 'Foglio1!C4']
  assert parsed == res_parsed and check_arrays(deps, res_deps)

def test_wrong_formula():
    with pytest.raises(ExcelFunctionMissingError):
      token_to_python('=UNMANAGEDFUNCTION("a", "b")', "Foglio2", set())

def check_arrays(arr1, arr2):
  if len(arr1) != len(arr2):
    return False
  
  for (i, val) in enumerate(arr1):
    if arr2[i] != val:
      return False
    
  return True
