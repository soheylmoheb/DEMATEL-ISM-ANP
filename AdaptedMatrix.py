import openpyxl

def transitive_closure(matrix):
    """Return transitive closure (adapted matrix) using Warshall's algorithm."""
    n = len(matrix)
    # Work on a copy to avoid modifying original
    closure = [row[:] for row in matrix]
    for k in range(n):
        for i in range(n):
            if closure[i][k] == 1:
                for j in range(n):
                    if closure[k][j] == 1:
                        closure[i][j] = 1
    return closure

def read_initial_matrix(worksheet, top_left='B2', n_rows=10, n_cols=10):
    """Read a square matrix from worksheet."""
    start_row = int(top_left[1:])  # e.g., 'B2' -> 2
    start_col = ord(top_left[0]) - ord('A') + 1
    matrix = []
    for r in range(start_row, start_row + n_rows):
        row = []
        for c in range(start_col, start_col + n_cols):
            val = worksheet.cell(row=r, column=c).value
            row.append(1 if val == 1 else 0)  # ensure binary
        matrix.append(row)
    return matrix

def write_matrix(worksheet, matrix, top_left='B15'):
    """Write matrix to worksheet starting at top_left."""
    start_row = int(top_left[1:])
    start_col = ord(top_left[0]) - ord('A') + 1
    for i, row in enumerate(matrix):
        for j, val in enumerate(row):
            worksheet.cell(row=start_row + i, column=start_col + j, value=val)

def main(excel_path, sheet_name, input_range='B2', output_range='B15', n=10):
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[sheet_name]
    
    # Read initial matrix
    initial = read_initial_matrix(ws, input_range, n, n)
    
    # Compute adapted matrix (transitive closure)
    adapted = transitive_closure(initial)
    
    # Write below
    write_matrix(ws, adapted, output_range)
    
    wb.save(excel_path)
    print(f"Adapted matrix written to {output_range} in {excel_path}")

# Example usage:
if __name__ == "__main__":
    # Adjust file path, sheet name, and ranges as needed
    main("your_file.xlsx", "Sheet1", input_range="B2", output_range="B15", n=10)
