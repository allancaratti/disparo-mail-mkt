# converte um arquivo Excel com várias abas em um único arquivo Parquet, mais leve e eficiente
# todas as abas são combinadas em uma única tabela
# todas as colunas do tipo 'object' são convertidas para string

import pandas as pd

print("By: Allan Mauad - linkedin.com/in/allancaratti")
print("Iniciando a leitura do arquivo Excel (pode demorar)...")

# 1. Lê todas as abas do seu arquivo Excel
try:
    dict_abas = pd.read_excel('CAMINHO_DA_SUA_PLANILHA.XLSX', sheet_name=None) # -<--- substitua pelo caminho do seu arquivo
except FileNotFoundError:
    print("ERRO: O arquivo não foi encontrado. Verifique o caminho.")
    exit()

# 2. Junta todas as abas em uma única tabela
df_completo = pd.concat(dict_abas.values(), ignore_index=True)
print("Arquivo Excel lido e abas combinadas.")


# 3. LIMPEZA E PADRONIZAÇÃO GERAL
print("Iniciando limpeza e padronização dos dados...")

# Itera por TODAS as colunas do DataFrame
for coluna in df_completo.columns:
    # Se a coluna for do tipo 'object' (potencialmente mista: texto, números, datas),
    # força a conversão de toda a coluna para texto (string).
    if df_completo[coluna].dtype == 'object':
        df_completo[coluna] = df_completo[coluna].astype(str)

print("Todas as colunas de tipo 'object' foram convertidas para texto.")


# 4. Remove colunas 'Unnamed' que são resquícios da importação
try:
    colunas_para_remover = [col for col in df_completo.columns if 'Unnamed:' in str(col)]
    if colunas_para_remover:
        df_completo = df_completo.drop(columns=colunas_para_remover)
        print(f"Colunas 'Unnamed' removidas: {len(colunas_para_remover)}")
except Exception as e:
    print(f"Aviso: Não foi possível remover colunas 'Unnamed': {e}")


# 5. Salva a tabela final e limpa no formato Parquet
try:
    caminho_parquet = 'CAMINHO_DO_ARQUIVO_SAIDA.PARQUET'  # -<--- substitua pelo caminho desejado para o arquivo Parquet
    df_completo.to_parquet(caminho_parquet, engine='pyarrow')
    print(f"\n✅ Sucesso! O arquivo Parquet '{caminho_parquet}' foi criado corretamente.")
except Exception as e:
    print(f"\n❌ ERRO FINAL ao tentar salvar o arquivo Parquet: {e}")
    print("Se o erro persistir, pode haver um problema mais complexo com os dados.")