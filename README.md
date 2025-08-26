# Remove Duplicados em Planilha (Excel)

Este projeto contém um script Python para remover registros duplicados de uma planilha Excel,
considerando como duplicados até mesmo registros que diferem apenas por espaços extras.

## Como funciona
1. Lê a planilha `entrada.xlsx` (substitua pelo nome do seu arquivo).
2. Normaliza os textos: remove espaços extras, coloca em minúsculas.
3. Remove duplicados com base na coluna especificada.
4. Salva o resultado em `saida_sem_duplicados.xlsx`.

## Requisitos
- Python 3.x
- Pandas
- openpyxl

Para instalar dependências:
```bash
pip install pandas openpyxl
```

## Como usar
1. Coloque sua planilha no mesmo diretório do script e renomeie para `entrada.xlsx`.
2. Abra o arquivo `remove_duplicados.py` e ajuste:
   - `aba` → Nome da aba onde estão os dados.
   - `coluna` → Nome da coluna com os textos a verificar.
3. Execute:
```bash
python remove_duplicados.py
```
4. O resultado estará em `saida_sem_duplicados.xlsx`.
