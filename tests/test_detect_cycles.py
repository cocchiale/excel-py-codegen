from excel_py_codegen.dependency_graph import detect_cycles

def test_without_cycle():
    deps = {'A1': ['B1'], 'B1': ['C1'], 'C1': []}
    assert not detect_cycles(deps)

def test_with_cycle():
    deps_with_cycle = {'A1': ['B1'], 'B1': ['C1'], 'C1': ['A1']}
    assert detect_cycles(deps_with_cycle)
