import pandas as pd
import openpyxl

# APP para converter planilhas Excel com colunas variadas para um formato padrão esperado.

print("By: Allan Mauad - linkedin.com/in/allancaratti")

# 📍 Caminho do arquivo Excel
CAMINHO_PLANILHA = r"CAMINHO_DA_SUA_PLANILHA_AQUI.xlsx"  # <-- Altere para o caminho da sua planilha

# 📌 Colunas obrigatórias e seus nomes alternativos
COLUNAS_EQUIVALENTES = {
    'Razão Social': ['Razão Social', 'Customer Name', 'Group Name'],
    'Contato': ['Contato', 'CONTATO 01', 'Nome', 'Nome do Contato'],
    'E-mail': ['E-mail', 'Email', 'E-mail Principal']
}

def listar_abas(caminho):
    wb = openpyxl.load_workbook(caminho, read_only=True)
    abas = wb.sheetnames
    print("\n📄 Abas disponíveis:")
    for idx, nome in enumerate(abas):
        print(f"  [{idx}] {nome}")
    return abas

def escolher_aba(abas):
    while True:
        try:
            escolha = int(input("\n➡️ Digite o número da aba que deseja usar: "))
            if 0 <= escolha < len(abas):
                return abas[escolha]
            else:
                print("❌ Número fora do intervalo. Tente novamente.")
        except ValueError:
            print("⚠️ Digite um número válido.")

def detectar_cabecalho(caminho, aba=None, limite=30):
    df = pd.read_excel(caminho, header=None, sheet_name=aba)
    total_linhas = len(df)
    print(f"\n📏 Total de linhas na aba '{aba}': {total_linhas}")

    print("\n📋 Conteúdo inicial da planilha:")
    for i in range(min(total_linhas, limite)):
        linha = df.iloc[i].values.tolist()
        print(f"Linha {i}: {linha}")

    for i in range(min(limite, total_linhas)):
        linha = df.iloc[i].values.tolist()
        texto = [str(cell).strip() for cell in linha if isinstance(cell, str)]
        if len(texto) >= 4:
            print(f"\n✅ Cabeçalho detectado na linha {i}:")
            print(f"🧠 Colunas potenciais: {texto}")
            return i
    print("\n🚫 Nenhum cabeçalho claro detectado nas primeiras linhas.")
    return None

def validar_colunas_equivalentes(df, equivalencias):
    colunas_planilha = set(df.columns)
    encontradas = {}
    faltando = []

    for chave, alternativas in equivalencias.items():
        match = next((col for col in alternativas if col in colunas_planilha), None)
        if match:
            encontradas[chave] = match
        else:
            faltando.append(chave)
    
    return faltando, encontradas

def main():
    abas = listar_abas(CAMINHO_PLANILHA)
    aba_escolhida = escolher_aba(abas)

    indice_cabecalho = detectar_cabecalho(CAMINHO_PLANILHA, aba=aba_escolhida)
    if indice_cabecalho is None:
        print("\n❌ Cabeçalho não localizado. Abortando.")
        return

    df = pd.read_excel(CAMINHO_PLANILHA, header=indice_cabecalho, sheet_name=aba_escolhida)
    faltando, encontradas = validar_colunas_equivalentes(df, COLUNAS_EQUIVALENTES)

    print("\n📊 Resultado da verificação:")
    if faltando:
        print("❌ Algumas colunas essenciais não foram encontradas.")
        print(f"🔍 Encontradas (por equivalência): {encontradas}")
        print(f"🚫 Faltando: {faltando}")
        print(f"📋 Colunas disponíveis: {df.columns.tolist()}")
    else:
        print("✅ Todas as colunas obrigatórias foram encontradas!")
        print(f"🧩 Equivalências detectadas: {encontradas}")
        print(f"📋 Colunas finais: {df.columns.tolist()}")

if __name__ == "__main__":
    main()