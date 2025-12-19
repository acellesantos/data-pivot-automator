# === Importações ===
from pathlib import Path    # facilita trabalhar com caminhos de arquivos
import pandas as pd         # biblioteca para manipulação de dados (planilhas)

# === Caminhos e constantes (valores fixos, que não devem mudar durante a execução do código,
#     guarda informações que o programa usa várias vezes, mas são definidas apenas uma vez)

# OBS: O que não é constante, é variável. ===

PROJ_DIR = Path(__file__).resolve().parent   # pega a pasta onde o script está salvo
INPUT_BASENAME = "Tabela de USG todos os postos"   # nome base do arquivo de entrada
OUTPUT_XLSX = PROJ_DIR / "Tabela_Servico_vs_Postos.xlsx"   # saída em Excel
OUTPUT_CSV  = PROJ_DIR / "Tabela_Servico_vs_Postos.csv"    # saída em CSV
POSTO_ORDER = ["A","B","C","D","G","I","J","M","N","P","R","X","Y"]   # ordem desejada

# === Escolhe o arquivo de entrada ===
def pick_input_file() -> Path:
    # Tenta achar o arquivo exato nas 3 extensões mais comuns
    for ext in [".csv", ".json", ".xlsx"]:
        p = PROJ_DIR / f"{INPUT_BASENAME}{ext}"
        if p.exists():     # achou? retorna
            return p
        
        # Se não achou, procura arquivos que comecem com o mesmo nome
    cand = sorted([
        *PROJ_DIR.glob(f"{INPUT_BASENAME}*.csv"),
        *PROJ_DIR.glob(f"{INPUT_BASENAME}*.json"),
        *PROJ_DIR.glob(f"{INPUT_BASENAME}*.xlsx"),
    ])

    if not cand:
        # Se nada foi encontrado, mostra erro
        raise FileNotFoundError(f"Não achei {INPUT_BASENAME} (.csv/.json/.xlsx) em {PROJ_DIR}")
    
    # Retorna o primeiro arquivo encontrado
    return cand[0]


# === Leitura inteligente de CSV ===
def read_csv_smart(path: Path) -> pd.DataFrame:
    # Detecta automaticamente se o separador é vírgula ou ponto e vírgula
    return pd.read_csv(path, dtype=str, sep=None, engine="python", encoding="utf-8-sig")

# === Leitura inteligente de JSON ===
def read_json_records(path: Path) -> pd.DataFrame:
    try:
        df = pd.read_json(path)        # lê formato normal (lista de dicionários)
    except ValueError:
        df = pd.read_json(path, lines=True)   # lê NDJSON (um JSON por linha)
    return df.astype(str)                # converte tudo pra texto

# === Leitura de todas as abas do Excel ===
def read_xlsx_all_sheets(xlsx_path: Path) -> pd.DataFrame:
    xls = pd.ExcelFile(xlsx_path, engine="openpyxl")    # abre o arquivo
    # Lê todas as abas e junta num único DataFrame
    return pd.concat(
        [pd.read_excel(xlsx_path, sheet_name=sh, dtype=str, engine="openpyxl") for sh in xls.sheet_names],
        ignore_index=True # Faz com que o índice (numeração das linhas) seja renumerado do zero, evita repetir os índices de cada aba.
    )

# === Carrega e padroniza os dados ===
def load_input() -> tuple[pd.DataFrame, str]:
    path = pick_input_file()        # acha o arquivo
    ext = path.suffix.lower()       # descrobe a extensão

    # escolhe a função certa pra ler
    if ext == ".csv":
        df = read_csv_smart(path)
    elif ext == ".json":
        df = read_json_records(path)
    elif ext == ".xlsx":
        df = read_xlsx_all_sheets(path)
    else:
        raise ValueError(f"Extensão não suportada: {ext}")

    # remove os espaços nos nomes das colunas
    df.columns = [c.strip() for c in df.columns]

    # renomeia colunas importantes para nomes padronizados
    colmap = {}
    for c in df.columns:
        lc = c.lower()
        if lc == "posto": colmap[c] = "Posto"
        elif lc in ("servico", "serviço"): colmap[c] = "Servico"
        elif lc in ("valorsocio", "valor_socio", "valor socio"): colmap[c] = "ValorSocio"
    df = df.rename(columns=colmap)

    # verifica se as colunas essenciais existem
    needed = {"Posto","Servico","ValorSocio"}
    missing = needed - set(df.columns)
    if missing:
        raise ValueError(f"Colunas faltando: {missing}. Esperado: {needed}")

    # retorna apenas as colunas importantes e o nome do arquivo lido
    return df[["Posto","Servico","ValorSocio"]], path.name

# === Normaliza os dados ===
def normalize(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()

    # limpa texto e pradroniza caixa alta / minúscula
    out["Posto"] = out["Posto"].astype(str).str.strip().str.upper()
    out["Servico"] = out["Servico"].astype(str).str.strip()

    # corrige valores: troca vírgula por ponto, remove símbolos, converte pra número
    vs = out["ValorSocio"].astype(str).str.replace(",", ".", regex=False)
    vs = vs.str.replace(r"[^\d\.]", "", regex=True)
    out["ValorSocio"] = pd.to_numeric(vs, errors="coerce")

    # remove linhas sem posto ou serviço
    out = out.dropna(subset=["Posto","Servico"])
    return out

# === Execução principal ===
def run_pipeline():
    try:
        print("🚀 Iniciando processamento de dados...")
        raw_df, input_name = load_input()
        df = normalize(raw_df)

        # === Gera tabela dinâmica ===
        pivot = df.pivot_table(
            index="Servico",
            columns="Posto",
            values="ValorSocio",
            aggfunc="first"
        ).sort_index()

        # === Ordenação de colunas ===
        cols_present = [c for c in POSTO_ORDER if c in pivot.columns]
        other_cols = [c for c in pivot.columns if c not in cols_present]
        pivot = pivot.reindex(columns=cols_present + other_cols)
        pivot = pivot.fillna("-")

        # === SALVAMENTO E FORMATAÇÃO ===
        print("Formatando a planilha...")
        
        last_col_idx = len(pivot.columns)

        with pd.ExcelWriter(OUTPUT_XLSX, engine="xlsxwriter") as writer:
            pivot.to_excel(writer, sheet_name="Servicos_x_Postos")

            workbook = writer.book
            worksheet = writer.sheets["Servicos_x_Postos"]

            # 2. Definição de formatos
            format_money = workbook.add_format({'num_format': 'R$ #,##0.00', 'align': 'center', 'border': 1})
            format_border = workbook.add_format({'border': 1})

            format_header = workbook.add_format({
                'bold': True,
                'text_wrap': True,
                'valign': 'vcenter',
                'align': 'center',
                'bg_color': '#D7E4BC',
                'border': 1
            })

            worksheet.set_column('A:A', 45)
            worksheet.set_column(1, last_col_idx, 15)

            for row_num in range(len(pivot.index)):
                for col_num in range(len(pivot.columns)):
                    val = pivot.iat[row_num, col_num]

                    # Aplica o formato de dinheiro/borda apenas nesta célula específica
                    worksheet.write(row_num + 1, col_num + 1, val, format_money)

                worksheet.write(row_num + 1, 0, pivot.index[row_num], format_border)

            # 4. Melhora os nomes dos cabeçalhos
            worksheet.write('A1', 'DESCRIÇÃO DOS SERVIÇOS', format_header)
            for col_num, value in enumerate(pivot.columns.values):
                worksheet.write(0, col_num + 1, f"Posto {value}", format_header)

        # Salva o CSV também (sem formatação, pois CSV não aceita cores)
        pivot.to_csv(OUTPUT_CSV, index=True, encoding="utf-8-sig")

        print(f"✅ Sucesso! Entrada: {input_name}")
        print(f"📂 Arquivos gerados: {OUTPUT_XLSX.name} e {OUTPUT_CSV.name}")

    except Exception as e:
        print(f"❌ Erro durante a execução: {e}")

if __name__ == "__main__":
    run_pipeline()

