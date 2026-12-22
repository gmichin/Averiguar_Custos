import os
import re
import shutil
import tempfile
import unicodedata
from datetime import datetime
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook

# ================================================================ caminhos
csv_path    = r"C:\Users\win11\VOG\AD - Documentos\Custos Médios\2026\Dezembro\ev221226.csv"
xlsx_path   = r"Z:\hor\arquivos\mario\CONTROLE DE NOTAS ATUALIZADO ATUAL.xlsx"
output_path = str(Path.home() / "Downloads" / "Averiguar_Custos (EV x NOTA).xlsx")

# ================================================================ dicionários
produtos_especiais_originais = {
    '700': 22.34,
    '845': 11.15, '809': 9.3, '1452': 11.15, '1428': 11.15,
    '1446': 11.16, '755': 11.47, '848': 13.9, '1433': 11.16, '1095': 11.16,
    '1448': 6.33, '817': 4.52, '849': 6.33, '1430': 6.33,
    '846': 15.53, '878': 15.63, '1432': 15.92, '1451': 15.92,
    '1426': 3.88, '1447': 3.88, '850': 3.8, '746': 3.88,
    '1427': 2.95, '836': 2.95, '852': 2.28, '1450': 2.95,
    '1425': 7.97, '750': 7.07,
    '851': 8.65, '1449': 9.98, '1429': 9.98, '748': 8.5
}

produtos_verificar_nao_encontrados = {
    '1721': 11.8, '1844': 23.43, '1833': 19.5, '1639': 20.55, '6666': 27,
    '1690': 12.54, '1816': 11.98, '1766': 23.2, '4091': 9.3, '3087': 6.26,
    '1856': 12, '1720': 24.33, '1817': 13, '1945': 6.99, '2055': 4.5,
    '1750': 3.83, '1484': 19.76, '17    88': 18.36, '2031': 5.5, '6078': 36,
    '1179': 17, '1673': 25.7, '1546': 10.33, '2030': 5.51, '7056': 32,
    '1881': 14.7, '1211': 43.7, '1713': 19.99, '1131': 42.26, '3099': 4.5,
    '1893': 30.9, '807': 16.80, '1667': 6.98, '1873': 7.9, '2034': 14,
    '1752': 18.88, '1819': 38.2, '1597': 3.9, '1675': 6, '2033': 8.7,
    '1510': 10.4, '1711': 35, '1796': 7.25, '2032': 5.5, '2033': 8.7,
    '1420': 14.3, '1793': 3, '1575': 11.90, '1828': 20.50, '2044': 25.99,
    '1826': 24.98, '1759': 10, '2054': 5.5, '1067': 5.84, '2089': 26,
    '1717': 8.75, '1621': 8.42, '822': 14.12, '1677': 8.15, '2053': 5.5,
    '1969': 14.2, '1970': 14.2, '1827': 8.98, '1342': 4.84, '5066': 40.01,
    '1444': 20, '1218': 30.5, '198': 17, '906': 10, '4116': 29, '6079': 35,
    '902': 9.9, '1927': 51.30, '1265': 26.30, '1708': 1.99, '1282': 8.9,
    '3070': 24.65, '1303': 11.9, '925': 9.87, '2989': 7.2, '2082': 4.3,
    '2981': 33, '8599': 22, '3031': 8.97, '6667': 43.5, '1739': 14.92,
    '1039': 4.2, '2087': 26, '3026': 31, '3021': 34.26, '749': 19,
    '2094': 29.9, '3003': 41.9, '3004': 7.21, '3002': 29.9, '3089': 2.1,
    '3097': 2.5, '3098': 4.5, '1669': 7.44, '2056': 5.58, '4123': 28.5,
    '3088': 6.26, '3091': 2.4, '3040': 37, '4131': 36.4, '4130': 5.19,
    '1090': 8.5, '3027': 8.7, '4000': 12.5, '4031': 17.5, '3040': 37,
    '4035': 16.65, '4032': 7.5, '7002': 43.5, '4091': 9.3, '1089': 12,
    '4029': 17, '4557': 14.12, '2930': 33.13, '4014': 103.2, '4040': 25,
    '4022': 10, '1298': 15, '4047': 12.5, '4009': 38, '2930': 28.58,
    '3097': 2.5, '3098': 4.5, '2056': 5.58, '4022': 10, '6066': 27.42,
    '7002': 43.5, '3040': 37, '3040': 37, '3087': 6.26, '4047': 12.5,
    '3088': 6.26, '  3091': 2.4, '4128': 2.97, '4088': 34, '4135': 10.5,
    '1090': 8.88, '3027': 8.7, '4000': 12.5, '4031': 17.5, '4122': 28.9,
    '4035': 16.65, '4032': 7.5, '4040': 25, '6085': 7.5, '4092': 58,
    '4029': 17, '4557': 14.12, '1859': 11.15, '758': 6.8, '757': 7.2,
    '4023': 53.99, '1063': 14.84, '4051': 21.3, '4054': 37, '4057': 71,
    '2521': 13.48, '4086': 27.92, '4115': 27.5, '7010': 33, '2008': 17.05,
    '4103': 9.5, '4104': 9.5, '4095': 2.97, '4096': 2.97, '4111': 10,
    '4097': 2.97, '4098': 2.97, '4099': 2.97, '4100': 2.97, '4101': 2.97,
    '4102': 2.97, '4110': 10.69, '1590': 15.9, '4112': 4.5, '4087': 33,
    '4113': 9.71, '4052': 21, '702': 8.9, '6086': 6.8, '4117': 43,
    '4120': 11.8, '4202': 5.2, '4105': 25.5, '4126': 13.98, '6070': 92,
    '4121': 6.99, '7125': 6.8, '4065': 2.5, '6045': 29.5, '6067': 35.5,
    '4132': 43.6, '6069': 30, '6071': 34.5, '5070': 42, '6090': 2.42,
    '4133': 31.5, '6097': 2, '6065': 11.85, '7071': 16, '862': 14.05,
    '4170': 17, '4155': 4.92, '4140': 21, '828': 8, '7078': 3.59,
    '6056': 26.5, '6098': 2.45, '6096': 2.42, '1489': 6, '7077': 10,
    '6091': 2.03, '6092': 2.45, '6093': 2, '6094': 1.25, '6095': 2.45,
    '6082': 6.5, '6080': 6.5, '6082': 6.5, '4172': 5.6, '7055': 44.5,
    '4171': 9.95, '6081': 6.5, '6099': 15, '2637': 30, '7073': 14,
    '7074': 15, '946': 15.59, '827': 6, '825': 6, '1334': 9, '1143': 14.99,
    '5067': 7.07, '4191': 26.5, '4106': 29.5, '7000': 11, '7005': 17.5,
    '7006': 16, '4200': 33, '7004': 8.9, '7003': 8, '4150': 4.77,
    '1670': 11, '1710': 4.63, '4301': 9, '8065': 2.5, '3334': 28.99,
    '4083': 19, '4300': 14.8, '7007': 15, '4302': 9.5, '1175': 9.5,
    '7008': 12.8, '2019': 10.5, '1312': 38, '7009': 19.04, '7057': 31,
    '7011': 63.49, '7017': 45.07, '4115': 31.9, '4072': 14.64, '1173': 7.41,
    '891': 8.44, '1177': 10.6, '4068': 45.81, '7023': 52.7, '4044': 13.06,
    '7020': 13.3, '1445': 14, '4201': 5.89, '7012': 11, '7021': 10.3,
    '1181': 33.61, '4090': 25.21, '1501': 13.9, '4089': 31.38, '3333': 38.5,
    '7018': 28.2, '4082': 16, '2083': 15.53, '865': 10.96, '4058': 21.9,
    '4081': 8.33, '7014': 29.8, '4084': 26.75, '4114': 32.5, '7022': 39,
    '7013': 4.7, '922': 29, '4118': 33.5, '1335': 25.25 , '7016': 7.9,
    '4059': 8.19, '4125': 11, '7019': 9.2, '4124': 60, '6077': 35.5,
    '815': 8.5, '7079': 11
}

# ================================================================ helpers
MESES = {'JANEIRO': 1, 'FEVEREIRO': 2, 'MARCO': 3, 'ABRIL': 4, 'MAIO': 5,
         'JUNHO': 6, 'JULHO': 7, 'AGOSTO': 8, 'SETEMBRO': 9, 'OUTUBRO': 10,
         'NOVEMBRO': 11, 'DEZEMBRO': 12}


def strip_accents(s):
    return ''.join(c for c in unicodedata.normalize('NFD', str(s))
                   if unicodedata.category(c) != 'Mn')


def norm_header(s):
    return re.sub(r'\s+', ' ', strip_accents(str(s)).upper()).strip()


def parse_currency(v):
    if v is None:
        return np.nan
    try:
        if pd.isna(v):
            return np.nan
    except (TypeError, ValueError):
        pass
    if isinstance(v, (int, np.integer)):
        return float(v)
    if isinstance(v, (float, np.floating)):
        return float(v)
    s = str(v).replace('\u00a0', ' ').replace('\t', ' ')
    s = re.sub(r'R\$', '', s, flags=re.IGNORECASE)
    s = re.sub(r'\s+', '', s)
    if s in ('', '-', '--'):
        return np.nan
    if ',' in s and '.' in s:
        s = s.replace('.', '').replace(',', '.')
    elif ',' in s:
        s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return np.nan


def parse_date(v):
    if v is None:
        return pd.NaT
    if isinstance(v, pd.Timestamp):
        return v
    if isinstance(v, datetime):
        return pd.Timestamp(v)
    try:
        if pd.isna(v):
            return pd.NaT
    except (TypeError, ValueError):
        pass
    if isinstance(v, (int, float, np.integer, np.floating)):
        f = float(v)
        if 20000 <= f <= 80000:
            return pd.Timestamp('1899-12-30') + pd.Timedelta(days=f)
        return pd.NaT
    s = str(v).strip()
    if s == '':
        return pd.NaT
    for fmt in ('%d/%m/%Y', '%d-%m-%Y', '%Y-%m-%d', '%d/%m/%y', '%d.%m.%Y',
                '%d/%m/%Y %H:%M:%S', '%Y-%m-%d %H:%M:%S'):
        try:
            return pd.to_datetime(s, format=fmt)
        except (ValueError, TypeError):
            pass
    return pd.to_datetime(s, dayfirst=True, errors='coerce')


def normalize_produto_key(v):
    if v is None:
        return None
    try:
        if pd.isna(v):
            return None
    except (TypeError, ValueError):
        pass
    if isinstance(v, (int, np.integer)):
        return str(int(v))
    if isinstance(v, (float, np.floating)):
        f = float(v)
        if np.isnan(f):
            return None
        return str(int(f)) if f.is_integer() else str(f)
    s = re.sub(r'\s+', '', str(v).strip())
    if s == '':
        return None
    s2 = re.sub(r'^(COD|código|code)[:\-\s]*', '', s, flags=re.IGNORECASE)
    if s2.isdigit():
        return s2
    if s.isdigit():
        return s
    try:
        f = float(s)
        return str(int(f)) if f.is_integer() else str(f)
    except ValueError:
        return s


def sheet_period(name):
    n = strip_accents(str(name)).upper()
    m = re.search(r'(JANEIRO|FEVEREIRO|MARCO|ABRIL|MAIO|JUNHO|JULHO|AGOSTO|'
                  r'SETEMBRO|OUTUBRO|NOVEMBRO|DEZEMBRO)\s*[\/\-_ ]?\s*(\d{2,4})', n)
    if m:
        ano = int(m.group(2))
        if ano < 100:
            ano += 2000
        try:
            return pd.Timestamp(year=ano, month=MESES[m.group(1)], day=1)
        except ValueError:
            return pd.NaT
    m = re.search(r'(\d{4})[\-\/_](\d{1,2})', n)
    if m:
        try:
            return pd.Timestamp(year=int(m.group(1)), month=int(m.group(2)), day=1)
        except ValueError:
            return pd.NaT
    return pd.NaT


def find_col(columns, targets, exclude=()):
    if isinstance(targets, str):
        targets = [targets]
    ex_n = {norm_header(e) for e in exclude}
    norm = {c: norm_header(c) for c in columns}
    for t in targets:
        t_n = norm_header(t)
        for c, nc in norm.items():
            if nc == t_n and nc not in ex_n:
                return c
    for t in targets:
        t_n = norm_header(t)
        for c, nc in norm.items():
            if t_n in nc and nc not in ex_n:
                return c
    return None


def clean_ref(d):
    return {str(normalize_produto_key(k)): v for k, v in d.items()}


def as_int_if_possible(x):
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return x
    if isinstance(x, str) and x.isdigit():
        return int(x)
    return x


def to_date_only(s):
    s = pd.to_datetime(s, errors='coerce')
    return s.dt.date


produtos_especiais_originais       = clean_ref(produtos_especiais_originais)
produtos_verificar_nao_encontrados = clean_ref(produtos_verificar_nao_encontrados)
todos_valores_referencia           = {**produtos_especiais_originais,
                                      **produtos_verificar_nao_encontrados}

# ================================================================ CSV
print("=" * 70)
print("LENDO CSV")
print("=" * 70)
df_csv = pd.read_csv(csv_path, sep=';', header=2, encoding='latin1')
df_csv.columns = ['PRODUTO', 'DESCRICAO', 'GRUPO', 'PCS', 'KGS', 'CUSTO', 'TOTAL']
df_csv['PRODUTO'] = df_csv['PRODUTO'].map(normalize_produto_key)
df_csv['CUSTO']   = df_csv['CUSTO'].map(parse_currency)
print(f"  {len(df_csv)} linhas | CUSTO nulo: {df_csv['CUSTO'].isna().sum()} | "
      f"PRODUTO nulo: {df_csv['PRODUTO'].isna().sum()}")

# ================================================================ XLSX
print("\n" + "=" * 70)
print("LENDO XLSX")
print("=" * 70)

print("Copiando XLSX para arquivo temporário local...")
tmp_fd, tmp_xlsx = tempfile.mkstemp(suffix=".xlsx", prefix="controle_notas_")
os.close(tmp_fd)
shutil.copy2(xlsx_path, tmp_xlsx)
print(f"  cópia local: {tmp_xlsx}")

frames = []

ALIAS_PRODUTO = ['PRODUTO', 'CODIGO', 'CÓDIGO', 'COD PRODUTO', 'CÓD. PRODUTO']
ALIAS_CUSTO   = ['CUSTO UNITÁRIO', 'CUSTO UNITARIO', 'CUSTO UNIT', 'CUSTO',
                 'UNITARIO', 'VALOR UNITARIO', 'NEGOCIADO', 'PRECO', 'PREÇO']
ALIAS_DATA    = ['DATA', 'DATA NOTA', 'DATA DA NOTA', 'DATA COMPRA',
                 'DT NOTA', 'EMISSAO']

EXCLUDE_CUSTO = ['TOTAL', 'CUSTO TOTAL', 'VALOR TOTAL', 'SUBTOTAL']
EXCLUDE_DATA  = ['VALIDADE', 'DT. DE VALIDADE', 'DATA DE VALIDADE',
                 'DT VALIDADE', 'DATA VALIDADE']

MAX_ROWS_PER_SHEET = 5000
MAX_EMPTY_STREAK   = 50

try:
    wb = load_workbook(tmp_xlsx, read_only=True, data_only=True, keep_links=False)
    sheet_names = list(wb.sheetnames)
    print(f"Abas encontradas ({len(sheet_names)}): {sheet_names}\n")

    for sheet in sheet_names:
        periodo = sheet_period(sheet)
        print(f"→ aba '{sheet}' (período do nome={periodo})")

        if pd.isna(periodo):
            print("   ⚠ nome de aba não parece mensal — ignorada")
            continue

        try:
            ws = wb[sheet]
            try:
                ws.reset_dimensions()
            except AttributeError:
                pass

            rows = []
            consec_empty = 0
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                if i >= MAX_ROWS_PER_SHEET:
                    break
                is_empty = all(v is None or (isinstance(v, str) and v.strip() == '')
                               for v in row)
                if is_empty:
                    consec_empty += 1
                    if consec_empty > MAX_EMPTY_STREAK:
                        break
                else:
                    consec_empty = 0
                rows.append(row)

            if not rows:
                print("   ⚠ aba vazia")
                continue

            header_idx = None
            for i in range(min(50, len(rows))):
                vals = [norm_header(v) for v in rows[i] if v is not None]
                joined = ' '.join(vals)
                has_prod  = any(any(a in v for a in [norm_header(x) for x in ALIAS_PRODUTO])
                                for v in vals)
                has_custo = any(any(a in v for a in [norm_header(x) for x in ALIAS_CUSTO])
                                for v in vals)
                has_extra = any(k in joined for k in
                                ('DATA', 'NF', 'DESCRI', 'PESO', 'PECA', 'QUANT'))
                if has_prod and has_custo and has_extra:
                    header_idx = i
                    break

            if header_idx is None:
                print("   ✗ cabeçalho não localizado — aba ignorada")
                continue

            print(f"   cabeçalho na linha {header_idx + 1}")

            headers = [(str(h).strip() if h is not None else f'col_{j}')
                       for j, h in enumerate(rows[header_idx])]
            seen, new_headers = {}, []
            for h in headers:
                if h in seen:
                    seen[h] += 1
                    new_headers.append(f"{h}_{seen[h]}")
                else:
                    seen[h] = 0
                    new_headers.append(h)
            headers = new_headers

            data = rows[header_idx + 1:]
            df = pd.DataFrame(data, columns=headers)
            df = df.dropna(how='all').reset_index(drop=True)
            total_lido = len(df)

            col_prod  = find_col(df.columns, ALIAS_PRODUTO)
            col_custo = find_col(df.columns, ALIAS_CUSTO, exclude=EXCLUDE_CUSTO)
            col_data  = find_col(df.columns, ALIAS_DATA,  exclude=EXCLUDE_DATA)

            print(f"   colunas → PRODUTO={col_prod!r}  CUSTO={col_custo!r}  "
                  f"DATA={col_data!r}")

            if not col_prod or not col_custo:
                print("   ✗ PRODUTO ou CUSTO ausente — aba ignorada")
                continue

            out = pd.DataFrame({
                'PRODUTO'       : df[col_prod].map(normalize_produto_key),
                'CUSTO UNITÁRIO': df[col_custo].map(parse_currency),
                'DATA'          : df[col_data].map(parse_date) if col_data else pd.NaT,
            })
            out['_sheet_period'] = periodo

            if col_data:
                out['DATA'] = out['DATA'].ffill()

            out = out.dropna(subset=['PRODUTO', 'CUSTO UNITÁRIO'])

            datas_ok = out['DATA'].dropna()
            min_d = datas_ok.min() if len(datas_ok) else pd.NaT
            max_d = datas_ok.max() if len(datas_ok) else pd.NaT
            print(f"   ✓ {len(out)}/{total_lido} linhas | datas: "
                  f"{min_d if pd.notna(min_d) else 'N/A'} .. "
                  f"{max_d if pd.notna(max_d) else 'N/A'}")

            frames.append(out)

        except Exception as e:
            print(f"   ✗ ERRO: {e}")

    wb.close()

finally:
    try:
        os.remove(tmp_xlsx)
    except Exception:
        pass

# ================================================================ consolidar
if frames:
    df_xlsx_all = pd.concat(frames, ignore_index=True)

    print("\n" + "=" * 70)
    print("PRIORIDADE DAS ABAS (mais recente primeiro)")
    print("=" * 70)

    prioridades = []
    for sheet, g in df_xlsx_all.groupby('_sheet_period', sort=False):
        max_d = g['DATA'].max() if g['DATA'].notna().any() else pd.NaT
        prio  = max_d if pd.notna(max_d) else sheet
        prioridades.append((sheet, max_d, prio))

    def _key(r):
        p = r[2]
        if pd.notna(p):
            return (0, -p.value)
        return (1, 0)
    prioridades.sort(key=_key)

    for nome_d, max_d, prio in prioridades:
        nome_s = str(nome_d.date()) if pd.notna(nome_d) else 'N/A'
        max_s  = str(max_d.date())  if pd.notna(max_d)  else 'N/A'
        print(f"  prioridade={nome_s:<12} | max_data={max_s}")

    sheet_priority = {s: p for s, _, p in prioridades}
    df_xlsx_all['_sheet_priority'] = df_xlsx_all['_sheet_period'].map(sheet_priority)
    df_xlsx_all['_row_date'] = df_xlsx_all['DATA'].fillna(df_xlsx_all['_sheet_period'])

    df_xlsx_all = df_xlsx_all.sort_values(
        by=['PRODUTO', '_sheet_priority', '_row_date'],
        ascending=[True, False, False],
        na_position='last'
    )
    df_xlsx_unique = (df_xlsx_all
                      .drop_duplicates(subset=['PRODUTO'], keep='first')
                      .copy())

    print(f"\nTotal lido do XLSX  : {len(df_xlsx_all)}")
    print(f"Produtos distintos  : {df_xlsx_all['PRODUTO'].nunique()}")
    print(f"Produtos resolvidos : {len(df_xlsx_unique)}")
else:
    print("Nenhum dado válido no XLSX!")
    df_xlsx_unique = pd.DataFrame(
        columns=['PRODUTO', 'CUSTO UNITÁRIO', 'DATA',
                 '_row_date', '_sheet_priority'])

# ================================================================ merge
print("\n" + "=" * 70)
print("MERGE CSV × XLSX")
print("=" * 70)

df_csv['PRODUTO']         = df_csv['PRODUTO'].astype('object')
df_xlsx_unique['PRODUTO'] = df_xlsx_unique['PRODUTO'].astype('object')

result = df_csv.merge(
    df_xlsx_unique[['PRODUTO', 'CUSTO UNITÁRIO', 'DATA']],
    on='PRODUTO', how='left'
)
print(f"Linhas após merge : {len(result)}")
print(f"Sem match no XLSX : {result['CUSTO UNITÁRIO'].isna().sum()}")

result['PRODUTO_STR']      = result['PRODUTO']
result['VALOR_REFERENCIA'] = result['PRODUTO_STR'].map(todos_valores_referencia)

# ================================================================ classificação
# ⚠️ Diferença máxima aceita = R$ 0,02 (2 centavos), ABSOLUTA.
# Nada de tolerância relativa: 42,09 × 42,00 = R$ 0,09 → DIFERENTE.
TOLERANCIA_ABS = 0.02

def iguais(a, b, tol=TOLERANCIA_ABS):
    """True se |a-b| <= tol. Trata NaN como False."""
    if pd.isna(a) or pd.isna(b):
        return False
    return abs(float(a) - float(b)) <= tol

result['STATUS'] = 'NÃO ENCONTRADO'
result.loc[result['CUSTO UNITÁRIO'].notna(), 'STATUS'] = 'DIFERENTE'

mask_iguais = (
    result['CUSTO UNITÁRIO'].notna()
    & result['CUSTO'].notna()
    & (np.abs(result['CUSTO'] - result['CUSTO UNITÁRIO']) <= TOLERANCIA_ABS)
)
result.loc[mask_iguais, 'STATUS'] = 'IGUAL'

for produto, valor_ref in produtos_especiais_originais.items():
    mask = result['PRODUTO_STR'] == produto
    if mask.any():
        custo_valor = result.loc[mask, 'CUSTO'].iloc[0]
        if pd.notna(custo_valor) and custo_valor >= valor_ref:
            result.loc[mask, 'STATUS'] = 'IGUAL'
        else:
            result.loc[mask, 'STATUS'] = 'DIFERENTE'

result['COMPARACAO'] = ''
mask_nf = (
    (result['STATUS'] == 'NÃO ENCONTRADO')
    & (result['PRODUTO_STR'].isin(produtos_verificar_nao_encontrados.keys()))
)
for idx in result[mask_nf].index:
    custo     = result.at[idx, 'CUSTO']
    valor_ref = result.at[idx, 'VALOR_REFERENCIA']
    if pd.isna(custo) or pd.isna(valor_ref):
        continue
    diff = abs(float(custo) - float(valor_ref))
    if diff <= TOLERANCIA_ABS:
        result.at[idx, 'COMPARACAO'] = 'IGUAL'
    elif custo > valor_ref:
        result.at[idx, 'COMPARACAO'] = 'MAIOR'
    else:
        result.at[idx, 'COMPARACAO'] = 'MENOR'

# ================================================================ tabelas
result['PRODUTO'] = result['PRODUTO'].map(as_int_if_possible)

cols_igual  = ['PRODUTO', 'DESCRICAO', 'CUSTO', 'VALOR_REFERENCIA',
               'CUSTO UNITÁRIO', 'DATA']
nomes_igual = ['Código', 'Descrição', 'Custo Estoque', 'Valor Referência',
               'Custo Nota', 'Data Nota']

tabela1 = result.loc[result['STATUS'] == 'IGUAL', cols_igual].copy()
tabela1.columns = nomes_igual
tabela1['Data Nota'] = to_date_only(tabela1['Data Nota'])

tabela2 = result.loc[result['STATUS'] == 'DIFERENTE', cols_igual].copy()
tabela2.columns = nomes_igual
tabela2['Data Nota'] = to_date_only(tabela2['Data Nota'])

tabela3 = result.loc[result['STATUS'] == 'NÃO ENCONTRADO',
                     ['PRODUTO', 'DESCRICAO', 'CUSTO', 'VALOR_REFERENCIA',
                      'COMPARACAO']].copy()
tabela3.columns = ['Código', 'Descrição', 'Custo Estoque', 'Valor Referência',
                   'Comparação']

# ================================================================ salvar
print("\n" + "=" * 70)
print("SALVANDO")
print("=" * 70)
with pd.ExcelWriter(output_path) as writer:
    tabela1.to_excel(writer, sheet_name='Custos_Iguais', index=False)
    tabela2.to_excel(writer, sheet_name='Custos_Diferentes', index=False)
    tabela3.to_excel(writer, sheet_name='Produtos_Nao_Encontrados', index=False)

print(f"\nRelatório: {output_path}")
print(f"  Iguais           : {len(tabela1)}")
print(f"  Diferentes       : {len(tabela2)}")
print(f"  Não encontrados  : {len(tabela3)}")