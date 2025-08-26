import pandas as pd
import re
import unicodedata

def normalize_text(text):
    if not text or not isinstance(text, str):
        return ""
    # Remove acentos
    text = unicodedata.normalize("NFD", text)
    text = "".join(c for c in text if unicodedata.category(c) != "Mn")
    # Minúsculas
    text = text.lower()
    # Substitui qualquer caractere não alfanumérico por espaço
    text = re.sub(r'[^a-z0-9]+', ' ', text)
    # Remove múltiplos espaços e espaços no início/fim
    text = re.sub(r'\s+', ' ', text).strip()
    return text

# === CONFIGURAÇÃO ===
arquivo_entrada = "entrada.xlsx"   # planilha completa do Parsifal
aba = "Sheet1"
coluna_title = "title"              # coluna usada para normalização/comparação
arquivo_saida = "saida_sem_duplicados.xlsx"

# === PROCESSO ===
df = pd.read_excel(arquivo_entrada, sheet_name=aba)

# Normaliza apenas a coluna Title
df["__normalizado__"] = df[coluna_title].apply(normalize_text)

# Remove duplicados baseado na versão normalizada de Title
df_unico = df.drop_duplicates(subset=["__normalizado__"]).drop(columns="__normalizado__")

# Salva com todas as colunas originais
df_unico.to_excel(arquivo_saida, index=False)

print(f"✅ Planilha salva em {arquivo_saida} sem duplicados.")
