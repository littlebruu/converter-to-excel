import pandas as pd

csv_file = "[ARQUIVO DE ENTRADA].csv"
xlsx_file = "[ARQUIVO DE SAIDA].xlsx"

df = pd.read_csv(csv_file, sep="[SEPARADOR]")

df.to_excel(xlsx_file, index=False)

print(f"Arquivo Excel gerado: {xlsx_file}")
