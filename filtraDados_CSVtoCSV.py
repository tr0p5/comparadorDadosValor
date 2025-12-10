import pandas as pd
from datetime import datetime, timedelta
import numpy as np
import os

BANCO_FILE = 'Extrato_Banco_filtrado.csv'
BRITECH_FILE = 'Extrato_Britech_convertido.csv'
OUTPUT_FILE = 'output.csv'
OUTPUT_FILE_FILTERED = 'output_filtered.csv'

df_Britech = pd.read_csv(BRITECH_FILE)
df_Banco = pd.read_csv(BANCO_FILE)

# Adiciona nova coluna para divisão: Valor Bruto / QUANTIDADE
# Manipule divisão por zero ou NaN
df_Britech['Divisao'] = np.where(
    df_Britech['QUANTIDADE'] != 0,
    df_Britech['VALOR BRUTO'] / df_Britech['QUANTIDADE'],
    np.nan
)

# Colunas a adicionar do banco
df_Britech['codigo_fromBanco'] = np.nan
df_Britech['codigo_fromBanco'] = df_Britech['codigo_fromBanco'].astype('object')
df_Britech['PuAtual_fromBanco'] = np.nan

# Para cada linha no Britech, encontre a melhor correspondência no Banco
for idx, britech_row in df_Britech.iterrows():
    quantity_britech = britech_row['QUANTIDADE']
    date_britech_str = britech_row['DATA OPERAÇÃO']
    date_britech = pd.to_datetime(date_britech_str, errors='coerce')
    candidates = []
    for banco_idx, banco_row in df_Banco.iterrows():
        if banco_row['Qtd.'] == quantity_britech:
            date_banco_str = banco_row['Aplicação']
            date_banco = pd.to_datetime(date_banco_str, errors='coerce')
            if pd.notna(date_britech) and pd.notna(date_banco):
                date_diff = abs((date_britech - date_banco).days)
            else:
                date_diff = float('inf')
            if date_diff <= 180:
                # Pontuação: diferença menor é melhor, use date_diff como pontuação (menor é melhor)
                score = date_diff
                candidates.append((score, banco_idx, banco_row))
    if candidates:
        # Ordene pela pontuação em ordem crescente, escolha o melhor (menor pontuação)
        best_candidate = sorted(candidates, key=lambda x: x[0])[0]
        best_banco_row = best_candidate[2]
        df_Britech.at[idx, 'codigo_fromBanco'] = best_banco_row['Código']
        df_Britech.at[idx, 'PuAtual_fromBanco'] = best_banco_row['PU Atual']


# Adicione coluna de flag: True se diferença absoluta entre PuAtual_fromBanco e Divisao > 1e-6 (ex.: para detecção de incompatibilidade), senão False
df_Britech['flag_diff'] = abs(df_Britech['PuAtual_fromBanco'] - df_Britech['Divisao']) > 1e-6

# Filtre apenas as linhas onde flag_diff é True
df_filtered = df_Britech[df_Britech['flag_diff'] == True]

df_filtered.to_csv(OUTPUT_FILE_FILTERED, index=False)
df_Britech.to_csv(OUTPUT_FILE, index=False)

print(f"Saída salva em {OUTPUT_FILE_FILTERED}")