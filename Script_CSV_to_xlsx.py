import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

# Entradas / Salidas
csv_file = "Bare Metal Servers for VPC.csv"
excel_file = "Bare Metal Servers for VPC_output.xlsx"

# 1. Leer CSV con pandas
df = pd.read_csv(csv_file)

# 2. Guardar a Excel
df.to_excel(excel_file, index=False, sheet_name="Data")

# 3. Abrir con openpyxl para formatear
wb = load_workbook(excel_file)
ws = wb["Data"]

# 4. Crear una tabla con estilo
end_col = get_column_letter(ws.max_column)
end_row = ws.max_row
table_ref = f"A1:{end_col}{end_row}"

table = Table(displayName="Table1", ref=table_ref)

# Estilo de tabla
style = TableStyleInfo(
    name="TableStyleMedium9",
    showFirstColumn=False,
    showLastColumn=False,
    showRowStripes=True,
    showColumnStripes=False
)
table.tableStyleInfo = style
ws.add_table(table)

# 5. Ajustar ancho de columnas automáticamente
for col in ws.columns:
    max_length = 0
    column = col[0].column_letter
    for cell in col:
        try:
            if cell.value:
                max_length = max(max_length, len(str(cell.value)))
        except:
            pass
    adjusted_width = (max_length + 2)
    ws.column_dimensions[column].width = adjusted_width

# Guardar cambios
wb.save(excel_file)

print(f"✅ Archivo convertido y guardado en {excel_file}")
