import pandas as pd
import unicodedata
import os
import re

print("By: Allan C Mauad - linkedin.com/in/allancaratti")

# Caminho da planilha
PATH_PLANILHA = r"CAMINHO_DA_PLANILHA_AQUI.xlsx" # <-- Altere para o caminho da sua planilha DE contatos

# Pasta fixa para salvar (se o usuário quiser)
PASTA_SAIDA = r"CAMINHO_DA_PASTA_DE_SAIDA_AQUI" # <-- Altere para o caminho da pasta onde deseja salvar o arquivo de contatos extraídos

# ---------------- utilidades ----------------
def normalize(txt: str) -> str:
    if txt is None:
        return ""
    txt = str(txt).strip().lower()
    txt = unicodedata.normalize("NFKD", txt).encode("ascii", "ignore").decode("ascii")
    return "".join(ch if ch.isalnum() or ch.isspace() else " " for ch in txt)

def find_header_row(df_nohdr: pd.DataFrame) -> int:
    targets = {
        "nome": {"nome", "customer name", "name", "cliente", "razao social", "razaosocial"},
        "telefone": {"telefone", "phone", "celular", "mobile", "tel"},
        "email": {"email", "e mail", "e-mail", "mail"},
        "departamento": {"departamento", "setor", "area", "department", "depto"},
    }
    best_idx, best_hits = None, -1
    for i, row in df_nohdr.iterrows():
        cells = [normalize(c) for c in row if pd.notna(c) and str(c).strip()]
        if not cells:
            continue
        row_texts = set(cells)
        row_texts.update(word for cell in cells for word in cell.split())
        hits = sum(any(syn in row_texts for syn in syns) for syns in targets.values())
        if hits > best_hits:
            best_hits, best_idx = hits, i
            if best_hits == 4:
                break
    if best_idx is None or best_hits <= 1:
        raise ValueError("Não foi possível detectar a linha de cabeçalho automaticamente.")
    return best_idx

def choose_column(columns, synonyms):
    cols_norm = {normalize(col): col for col in columns}
    # Match exato
    for syn in synonyms:
        syn_norm = normalize(syn)
        if syn_norm in cols_norm:
            return cols_norm[syn_norm]
    # Match por substring
    candidates = [col for col in columns if any(normalize(syn) in normalize(col) for syn in synonyms)]
    if candidates:
        return sorted(candidates, key=lambda c: len(str(c)))[0]
    return None

def sanitize_filename(name: str) -> str:
    name = re.sub(r'[\\/*?:"<>|]', "_", name)
    name = name.strip().strip(".")
    return name or "contatos"

# ---------------- fluxo principal ----------------
# Lista abas que começam com "tier"
# Originalmente desenvolvido para integração com CRM que separa clientes por tiers (tamanho da empresa)
xls = pd.ExcelFile(PATH_PLANILHA)
abas_tier = [a for a in xls.sheet_names if a.lower().startswith("tier")]

if not abas_tier:
    raise SystemExit("Nenhuma aba começando com 'tier' foi encontrada.")

print("Abas encontradas:")
for i, a in enumerate(abas_tier, 1):
    print(f"{i} - {a}")

while True:
    try:
        opcao = int(input("Digite o número da aba desejada: ").strip())
        if 1 <= opcao <= len(abas_tier):
            break
        else:
            print("Opção inválida.")
    except ValueError:
        print("Digite um número válido.")

aba_escolhida = abas_tier[opcao - 1]
print(f"\nAba selecionada: {aba_escolhida}")

# Pré-visualização sem cabeçalho para encontrar a linha correta
df_preview = pd.read_excel(PATH_PLANILHA, sheet_name=aba_escolhida, header=None)
linha_cabecalho = find_header_row(df_preview)

# Leitura com o cabeçalho detectado
df = pd.read_excel(PATH_PLANILHA, sheet_name=aba_escolhida, header=linha_cabecalho)

# Mapear colunas desejadas, tolerando variações
alvos = {
    "Nome": ["Nome", "Customer Name", "Name", "Cliente", "Razão Social", "Razao Social"],
    "Telefone": ["Telefone", "Phone", "Celular", "Mobile", "Tel"],
    "E-mail": ["E-mail", "Email", "Mail"],
    "Departamento": ["Departamento", "Setor", "Área", "Area", "Department", "Depto"],
}

mapeadas = {}
for label_final, synonyms in alvos.items():
    col = choose_column(df.columns, synonyms)
    if col:
        mapeadas[label_final] = col

ordem = ["Nome", "Telefone", "E-mail", "Departamento"]
faltantes = [lbl for lbl in ordem if lbl not in mapeadas]
if faltantes:
    print("\nAviso: colunas não encontradas -> " + ", ".join(faltantes))

selecionadas_orig = [mapeadas[lbl] for lbl in ordem if lbl in mapeadas]
if not selecionadas_orig:
    raise SystemExit("Nenhuma das colunas desejadas foi encontrada.")

df_out = df[selecionadas_orig].copy()
rename_map = {mapeadas[lbl]: lbl for lbl in mapeadas}
df_out = df_out.rename(columns=rename_map)
df_out = df_out[[c for c in ordem if c in df_out.columns]]

# Limpeza de linhas vazias
df_out = df_out.dropna(how="all", subset=df_out.columns)

# Formatação básica de telefone
if "Telefone" in df_out.columns:
    df_out["Telefone"] = (
        df_out["Telefone"]
        .astype(str)
        .str.replace(r"\.0$", "", regex=True)
        .str.strip()
    )

# Mostrar no console
print("\nContatos:\n")
print(df_out.to_string(index=False))

# Perguntar se deseja salvar
while True:
    salvar = input(f"\nDeseja salvar o resultado em Excel na pasta '{PASTA_SAIDA}'? [s/n]: ").strip().lower()
    if salvar in {"s", "n"}:
        break
    print("Responda com 's' ou 'n'.")

if salvar == "s":
    try:
        os.makedirs(PASTA_SAIDA, exist_ok=True)
        nome_base = sanitize_filename(f"contatos_{aba_escolhida}")
        caminho_saida = os.path.join(PASTA_SAIDA, f"{nome_base}.xlsx")
        df_out.to_excel(caminho_saida, index=False)
        print(f"\nArquivo salvo em: {caminho_saida}")
    except Exception as e:
        print(f"\nNão foi possível salvar o arquivo: {e}")
else:
    print("\nOk, não será salvo arquivo. Resultado apenas exibido no console.")