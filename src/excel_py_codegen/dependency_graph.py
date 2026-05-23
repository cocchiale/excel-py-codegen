def detect_cycles(dependencies):
    """
    Detects cycles in the dependency graph.
    
    Args:
        dependencies (dict): A dictionary with cells as keys and their dependent cells as values.
        
    Returns:
        bool: True if a cycle is detected, False otherwise.
    """
    visited = set()
    rec_stack = set()

    def dfs(cell):
        if cell in rec_stack:
            return True  # Cycle detected
        if cell in visited:
            return False
        
        visited.add(cell)
        rec_stack.add(cell)
        
        for neighbor in dependencies.get(cell, []):
            if dfs(neighbor):
                return True
        
        rec_stack.remove(cell)
        return False

    # Check for cycles in each cell's dependencies
    for cell in dependencies:
        if dfs(cell):
            return True
    return False

def sort_dependencies(dependencies):
    """
    Sorts cells based on their dependencies using topological sorting.
    Args:
        dependencies (dict): Dependency dictionary {cell: [dependencies]}.
    Returns:
        list: Order of cells for calculation.
    """
    order = []
    visited = set()

    def visit(cell):
        if cell not in visited:
            visited.add(cell)
            for dep in dependencies.get(cell, []):
                visit(dep)
            order.append(cell)

    for cell in dependencies:
        visit(cell)

    return order

