from openpyxl import load_workbook

# Cargar archivo
wb = load_workbook("PESOS GALLINAS.xlsx")
ws = wb.active

# Configuración
fila_inicio = 16274
ultima_fila = ws.max_row
ultima_columna = 6  # FECHA, LOTE, GALPON, CORRAL, PESO, EDAD

# Almacena los últimos valores conocidos, uno por columna
ultima_fila_valida = ['n/a'] * ultima_columna

for fila_actual in range(fila_inicio, ultima_fila + 1):
    for col in range(1, ultima_columna + 1):
        celda = ws.cell(row=fila_actual, column=col).value

        # Limpiar espacios si es texto
        if isinstance(celda, str):
            celda = celda.strip()

        # Si la celda está vacía o es 'n/a' o espacios
        if celda in [None, '', 'n/a']:
            # Usar último valor válido
            ws.cell(row=fila_actual, column=col).value = ultima_fila_valida[col - 1]
        else:
            # Actualizar último valor válido
            ultima_fila_valida[col - 1] = celda

# Guardar el archivo modificado
wb.save("archivo_modificado.xlsx")
print("✅ Archivo generado correctamente como 'archivo_modificado.xlsx'")
