import pandas as pd
import re
import unicodedata
import os

# === FUNÇÃO DE NORMALIZAÇÃO SIMPLIFICADA ===
def normalize_title_simple(text):
    """
    Remove todos os espaços e caracteres especiais e transforma em maiúsculas.
    """
    if not text or not isinstance(text, str):
        return ""
    # Remove acentos
    text = unicodedata.normalize("NFD", text)
    text = "".join(c for c in text if unicodedata.category(c) != "Mn")
    # Remove tudo que não é letra ou número
    text = re.sub(r'[^a-zA-Z0-9]', '', text)
    # Maiúsculas
    text = text.upper()
    return text

# === CONFIGURAÇÃO ===
arquivo_entrada = "entrada.xlsx"   # ou .xls
aba = "Sheet1"
coluna_title = "title"
arquivo_saida = "saida_sem_duplicados.xlsx"

# Determina engine correta baseado na extensão do arquivo
ext = os.path.splitext(arquivo_entrada)[1].lower()
if ext == ".xls":
    engine = "xlrd"
elif ext == ".xlsx":
    engine = "openpyxl"
else:
    raise ValueError("Formato de arquivo não suportado. Use .xls ou .xlsx")

# === LEITURA DO ARQUIVO ===
df = pd.read_excel(arquivo_entrada, sheet_name=aba, engine=engine)

# === NORMALIZAÇÃO ===
df["__norm__"] = df[coluna_title].fillna("").apply(normalize_title_simple)

# === REMOÇÃO DE DUPLICADOS ===
df_unico = df.drop_duplicates(subset="__norm__").drop(columns="__norm__")

# === LOG DE RESULTADOS ===
duplicados_removidos = len(df) - len(df_unico)
print(f"✅ {duplicados_removidos} duplicados removidos.")
print(f"✅ Planilha salva em {arquivo_saida} sem duplicados.")

# === SALVAMENTO ===
df_unico.to_excel(arquivo_saida, index=False)
