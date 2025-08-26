import xml.etree.ElementTree as ET
import csv
from openpyxl import Workbook

# Arquivo de entrada (XML) e saída (Excel)
xml_file = "[ARQUIVO DE ENTRADA].xml"
csv_file = "[ARQUIVO DE SAIDA].csv"
xlsx_file = "[ARQUIVO DE SAIDA].xlsx"

context = ET.iterparse(xml_file, events=("end",))
headers = []
rows = []

# CONVERSÃO DE XML PARA CSV
for event, elem in context:
    if elem.tag == "[NÓ PRINCIPAL]":  # <-- alterar para o nome da tag principal
        row_data = {}
        for child in elem:
            row_data[child.tag] = child.text
        
        # Atualiza cabeçalhos se forem novos
        for key in row_data.keys():
            if key not in headers:
                headers.append(key)
        
        rows.append(row_data)
        elem.clear()  # liberação de memória

with open(csv_file, "w", newline="", encoding="utf-8") as f:
    writer = csv.DictWriter(f, fieldnames=headers, delimiter="[SEPARADOR]")
    writer.writeheader()
    writer.writerows(rows)

print(f"Arquivo CSV gerado: {csv_file}")

# --- CONVERTENDO CSV EM XLSX ---
wb = Workbook()
ws = wb.active

# Cabeçalhos
ws.append(headers)

# Linhas
for row in rows:
    ws.append([row.get(h, "") for h in headers])

wb.save(xlsx_file)
print(f"Arquivo Excel gerado: {xlsx_file}")
