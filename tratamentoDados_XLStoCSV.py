import pandas as pd
import openpyxl
import re
from openpyxl.utils import column_index_from_string
from datetime import datetime, timedelta

# Função para converter datas serial do Excel do Banco
def excel_date_to_date(value):
    if pd.isna(value):
        return None
    if isinstance(value, datetime):
        return value
    try:
        serial = float(value)
        base = datetime(1899, 12, 30)
        return base + timedelta(days=serial)
    except ValueError:
        return None

# Função para converter datas string variadas
def parse_date(date_str):
    if pd.isna(date_str):
        return None
    try:
        return datetime.strptime(date_str, '%d/%m/%Y')
    except ValueError:
        try:
            return datetime.strptime(date_str, '%Y-%m-%d')
        except ValueError:
            return None

def xlsBanco_para_csv(arquivo_xls, arquivo_csv):
    df = pd.read_excel(arquivo_xls, header=None)
    # Remove linhas totalmente vazias
    df = df.dropna(axis=0, how='all')
    df.reset_index(drop=True, inplace=True)
    
    # Encontrar a linha que contém "RENDA FIXA" para focar na seção relevante
    pattern_renda = re.compile(r"renda fixa", re.IGNORECASE)
    renda_row = None
    for idx, row in df.iterrows():
        for col, value in enumerate(row):
            if isinstance(value, str) and pattern_renda.search(value):
                renda_row = idx
                break
        if renda_row is not None:
            break
    
    if renda_row is None:
        raise Exception("Seção 'RENDA FIXA' não encontrada.")
    header_row = renda_row + 1
    
    # Encontrar a coluna de "Valor Bruto" na linha de header
    pattern = re.compile(r"valor.*bruto", re.IGNORECASE)
    valor_bruto_col = None
    for col, value in enumerate(df.iloc[header_row]):
        if isinstance(value, str) and pattern.search(value):
            valor_bruto_col = col
            break
    
    if valor_bruto_col is None:
        raise Exception("Nenhuma coluna contendo 'Valor Bruto' encontrada na seção RENDA FIXA.")
    
    # Definir o header
    df.columns = df.iloc[header_row].fillna('').astype(str)
    
    # Manter apenas as linhas de dados a partir da linha após o header
    df = df.iloc[header_row + 1:]
    df.reset_index(drop=True, inplace=True)
    
    # Remove linhas totalmente vazias novamente
    df = df.dropna(axis=0, how='all')
    
    # Remove linhas contendo palvra "total" em qualquer coluna
    df_str = df.astype(str).apply(lambda col: col.str.lower())
    df = df[~df_str.apply(lambda row: row.str.contains("total").any(), axis=1)]
    
    # Procurar coluna que contenha "valor bruto" nos headers
    colunas_valor = [c for c in df.columns if pattern.search(c)]
    if not colunas_valor:
        raise Exception("Nenhuma coluna contendo 'Valor Bruto' encontrada após definir headers.")
    coluna_valor = colunas_valor[0]
    
    # Converter a coluna para numérico e filtrar linhas com valor bruto válido (não nulo e != 0)
    df[coluna_valor] = pd.to_numeric(df[coluna_valor], errors='coerce')
    df = df[df[coluna_valor].notna() & (df[coluna_valor] != 0)]
        
    # Aplicar conversão de datas
    date_columns = ['Aplicação', 'Emissão', 'Vcto.']
    for col in date_columns:
        if col in df.columns:
            df[col] = df[col].apply(excel_date_to_date)

    # Remove colunas totalmente vazias
    df = df.dropna(axis=1, how='all')
    
    df.to_csv(arquivo_csv, index=False, encoding="utf-8-sig")
    print(f"CSV gerado com sucesso: {arquivo_csv}\nColuna utilizada como Valor Bruto: {coluna_valor}")

xlsBanco_para_csv("Extrato_Banco.xlsx", "Extrato_Banco_filtrado.csv")



def xlsBritech_para_csv(input_file, output_file):
    wb = openpyxl.load_workbook(input_file, data_only=True)
    ws = wb.active

    # detectar colunas escoindidas para melhorar leitura
    hidden_letters = []
    for col_letter, dim in ws.column_dimensions.items():
        try:
            is_hidden = bool(getattr(dim, "hidden", False))
            width_zero = (getattr(dim, "width", None) == 0)
            outline_collapsed = False
            # alguns atributos podem não existir, tentamos proteger com getattr
            outline_level = getattr(dim, "outline_level", 0) or 0
            collapsed = getattr(dim, "collapsed", False)
            if outline_level > 0 and collapsed:
                outline_collapsed = True

            if is_hidden or width_zero or outline_collapsed:
                hidden_letters.append(col_letter)
        except Exception:
            # não falhar por causa de uma coluna estranha
            continue

    df = pd.read_excel(input_file, skiprows=4)

    # converte letras detectadas em nomes de colunas no DataFrame (por posição)
    cols_to_drop_by_name = []
    for letter in hidden_letters:
        try:
            idx0 = column_index_from_string(letter) - 1  # converter para índice 0-based
            if 0 <= idx0 < len(df.columns):
                cols_to_drop_by_name.append(df.columns[idx0])
        except Exception:
            continue

    # também detecta colunas totalmente vazias (ou só com strings vazias) e marca para remoção
    empty_cols = []
    for col in df.columns:
        # considera vazio se todas as entradas são NaN ou strings vazias/espacos
        col_series = df[col].astype(object)
        all_nan = col_series.isna().all()
        all_empty_str = False
        try:
            all_empty_str = col_series.dropna().astype(str).str.strip().eq("").all() if not col_series.dropna().empty else False
        except Exception:
            all_empty_str = False

        if all_nan or all_empty_str:
            empty_cols.append(col)

    # compoe lista final de colunas para remover
    final_drop = sorted(set(cols_to_drop_by_name + empty_cols))
    if final_drop:
        df = df.drop(columns=final_drop, errors="ignore")

    # remover a última linha (total)
    if len(df) > 0:
        df = df.iloc[:-1]

    for col in ["DATA VENCIMENTO", "DATA OPERAÇÃO", "DATA EMISSÃO"]:
        if col in df.columns:
            df[col] = df[col].apply(
                lambda x: parse_date(str(x)) if pd.notna(x) else None
            )

    df.to_csv(output_file, index=False, encoding="utf-8-sig")

    print(f"CSV gerado com sucesso: {output_file}")

xlsBritech_para_csv("Extrato_Britech.xlsx", "Extrato_Britech_convertido.csv")