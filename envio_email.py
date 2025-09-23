from datetime import datetime

hoje = datetime.now()
data_atual = hoje.strftime("%d/%m/%Y")

cabecalho = f"""
📌 Projeto: Mail MKT com rastreio via EntryID
👨‍💻 Autor: Allan C Mauad
🗓️ Data de criação: 25/07/2025
📦 Versão: 2.0 - 23/09/2025

📚 Descrição:
Script de automação para envio de e-mails personalizados em campanhas de marketing técnico/comercial. Realiza leitura de base Excel, preenchimento dinâmico de HTML, disparo via Outlook e registro automático do EntryID de cada e-mail enviado, permitindo rastreabilidade interna e integração futura com sistemas como CRM ou auditorias.

🧪 Requisitos:
- Python 3.x
- Bibliotecas utilizadas:
  • pandas
  • win32com
  • csv
  • difflib
  • os
  • time
  • datetime

📂 Estrutura:
- Leitura de planilha Excel com dados dos clientes
- Geração e personalização de e-mails com corpo em HTML
- Envio via Microsoft Outlook com log automático em CSV

💡 Observações:
- Certifique-se de que o Outlook esteja aberto e logado
- Verifique se o caminho da planilha e o ID da imagem estão corretos
"""

print(cabecalho.strip())

import pandas as pd
import win32com.client as win32
import csv
import os
import time
import difflib

# 🎛️ Configurações fixas
DELAY_SEGUNDOS = 3 # Delay entre envios para evitar bloqueios
CAMINHO_PLANILHA = r"CAMINHO_DA_SUA_PLANILHA_AQUI.xlsx" # <-- Altere para o caminho da sua planilha DE contatos

# 📋 Carrega as abas da planilha que começam com "TIER"
# Códdigo originalmente feito para integração com CRM que segmenta leads por TIER e nomeia assim cada aba do Excel.
xls = pd.ExcelFile(CAMINHO_PLANILHA)
abas_tier = [str(nome) for nome in xls.sheet_names if str(nome).upper().startswith("TIER")]

# 🔢 Exibe as abas filtradas com numeração
print("📂 Selecione o TIER a ser usado:")
for i, nome in enumerate(abas_tier, 1):
    print(f"   {i}. {nome}")

# 🧠 Solicita a escolha via número e valida
while True:
    try:
        indice = int(input("\n✏️ Digite o Tier desejado: ")) - 1
        if 0 <= indice < len(abas_tier):
            break
        else:
            print("⚠️ Número fora do intervalo. Tente novamente.")
    except ValueError:
        print("⚠️ Entrada inválida. Digite um número válido.")

ABA = abas_tier[indice]
HEADER_INDEX = 3
CSV_LOG = "dash-mail-mkt\\data\\log_envio_emails.csv" # <-- Altere se desejar outro local para o log
REMETENTE_EMAIL = "EMAIL@REMETENTE" # <-- Altere para o e-mail do remetente autorizado no Outlook

# Nomes esperados para busca inteligente
NOMES_DESEJADOS = {
    'empresa': 'Customer Name',
    'contato': 'Nome',
    'email': 'E-mail'
}

#-------AJUSTE AS MENSAGENS AQUI-------#
# 📌 Mensagens disponíveis
ASSUNTO_LONGO = "Solução definitiva para redes sem fio na {empresa}"
CORPO_LONGO = """
<!DOCTYPE html>
<html lang="pt-br">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Solução definitiva para redes sem fio na {empresa}</title>
</head>
<body style="font-family: Arial, sans-serif; color: #333; font-size: 14px;">
  <h1>Solução definitiva para redes sem fio na {empresa}</h1>
  <p>Prezado(a) {contato},</p>
  <p>Meu nome é <strong>Allan</strong>, e falo em nome da <strong>Tankar IT Solutions</strong>, empresa especializada em redes sem fio com atuação sólida em todo o Brasil. Somos parceiros oficiais da <strong>Positivo</strong> e da <strong>Hackone</strong>, o que nos posiciona como referência em soluções wireless de alto desempenho.</p>
  <p>Sabemos que hoje, mais do que nunca, uma infraestrutura de rede eficiente e estável não é apenas desejável, é essencial. E reconhecendo o seu papel estratégico, queremos lhe apresentar um serviço que pode transformar a forma como sua empresa se conecta internamente e com seus clientes: o Wireless Survey Profissional da Tankar.</p>
  <h2>🧠 Por que a Tankar?</h2>
  <ul>
    <li>Eliminamos zonas de sombra e instabilidade com análises precisas do seu ambiente de rede</li>
    <li>Reduzimos custos operacionais e aumentamos a produtividade com planos personalizados</li>
    <li>Atuamos com equipamentos de ponta e equipe certificada, focada em performance e segurança</li>
    <li>Já otimizamos redes em empresas de diversos segmentos com resultados comprovados</li>
  </ul>
  <h2>🚀 Imagine nunca mais se preocupar com falhas de conexão, lentidão ou interferências inesperadas.</h2>
  <p>Essa é a realidade que entregamos com nosso serviço de survey.</p>
  <p>Gostaria de lhe convidar para uma <strong>reunião rápida de apresentação</strong>, onde podemos entender suas necessidades específicas e mostrar como a Tankar pode ser a parceira ideal para solucionar qualquer desafio envolvendo redes e conectividade.</p>
  <p>📅 Tenho disponibilidade nesta semana e na próxima para alinharmos uma conversa. Posso reservar um horário conforme sua agenda.</p>
  <p>Agradeço desde já pela atenção e estou à disposição para dar o próximo passo rumo à transformação digital da {empresa}.</p>
  <p>Entre em contato comigo para agendar a reunião:</p>
  <ul>
    <li>Telefone: </li>
    <li>Email: </li>
  </ul>
</body>
</html>
"""

ASSUNTO_CURTO = "Soluções para a sua infraestrutura de TI"
CORPO_CURTO = """
<html>
<body style="font-family: Arial, sans-serif; color: #333; font-size: 14px;">
  <p>Olá, tudo bem?</p>
  <p>Me chamo Allan, da Tankar IT. Estamos ajudando empresas a melhorar sua infraestrutura de tecnologia, segurança da informação e conectividade com soluções que trazem mais estabilidade, performance e proteção para o dia a dia.</p>
  <p>Se sua empresa tem enfrentado lentidão na rede, falhas de conexão, riscos de segurança ou precisa otimizar o ambiente de TI, podemos ajudar com soluções sob medida.</p>
  <p>Se fizer sentido pra você, posso te explicar rapidinho como funciona. É bem direto!</p>
  <p>Fico à disposição.</p>
    <p>Atenciosamente,<br>
         Allan Caratti<br>
         Tankar IT Solutions<br>
         TELEFONE<br>
</body>
</html>
"""

def escolher_mensagem():
    print("\n📩 Escolha o tipo de mensagem:") #ESCOLHA QUAL MENSAGEM VOCÊ QUER USAR
    print("   1 - Mensagem Longa (mais detalhada)") 
    print("   2 - Mensagem Curta (mais direta)")
    
    while True:
        escolha = input("\n✏️ Digite 1 ou 2: ").strip()
        if escolha == "1":
            return ASSUNTO_LONGO, CORPO_LONGO
        elif escolha == "2":
            return ASSUNTO_CURTO, CORPO_CURTO
        else:
            print("⚠️ Opção inválida. Digite 1 ou 2.")

def encontrar_coluna(colunas, nome_alvo):
    colunas = [str(c).strip() for c in colunas]
    similar = difflib.get_close_matches(nome_alvo, colunas, n=1, cutoff=0.6)
    return similar[0] if similar else None

def main():
    # Escolha do modo de operação ("TESTE" SÓ EXIBE NO SEU NAVEGADOR)
    escolha = input("🔁 Deseja rodar em modo TESTE ou modo ENVIO? Digite 't' ou 'e': ").strip().lower()

    if escolha == 't':
        modo_teste = True
        try:
            qtd_teste = int(input("📄 Quantos e-mails deseja visualizar no modo TESTE? (Ex: 3): ").strip())
        except ValueError:
            print("⚠️ Entrada inválida. Usando 3 como padrão.")
            qtd_teste = 3
    else:
        modo_teste = False
        qtd_teste = None

    # 📨 Escolha de mensagem
    ASSUNTO_EMAIL, CORPO_EMAIL = escolher_mensagem()

    print(f"\n🎯 Modo selecionado: {'TESTE (visualização)' if modo_teste else 'ENVIO REAL'}\n")

    df = pd.read_excel(CAMINHO_PLANILHA, sheet_name=ABA, header=HEADER_INDEX)
    col_empresa = encontrar_coluna(df.columns, NOMES_DESEJADOS['empresa'])
    col_contato = encontrar_coluna(df.columns, NOMES_DESEJADOS['contato'])
    col_email = encontrar_coluna(df.columns, NOMES_DESEJADOS['email'])

    if not all([col_empresa, col_contato, col_email]):
        print("❌ Não foi possível identificar todas as colunas necessárias.")
        return

    outlook = win32.Dispatch('Outlook.Application')
    namespace = outlook.GetNamespace("MAPI")
    pasta_enviados = namespace.GetDefaultFolder(5)  # 5 = olFolderSentMail
    total_enviados = 0
    emails_logados = set()

    if os.path.exists(CSV_LOG):
        linhas_validas = []
        with open(CSV_LOG, 'r', encoding='utf-8') as f:
            leitor = csv.reader(f)
            for linha in leitor:
                if len(linha) == 5:
                    linhas_validas.append(linha)

        if linhas_validas:
            log_df = pd.DataFrame(linhas_validas[1:], columns=linhas_validas[0])
            emails_logados = set(log_df['Email'].values)
        else:
            print("⚠️ Log existente, mas sem linhas válidas. Continuando sem histórico.")
            emails_logados = set()
    else:
        emails_logados = set()

    with open(CSV_LOG, mode='a', newline='', encoding='utf-8') as log_file:
        writer = csv.writer(log_file)
        if os.stat(CSV_LOG).st_size == 0:
            writer.writerow(['DataHora', 'Contato', 'Empresa', 'Email', 'EntryID'])

        limite = qtd_teste if modo_teste else df.shape[0]
        if limite is not None:
            df_processado = df.head(limite)
        else:
            df_processado = df

        for i, row in df_processado.iterrows():
            email = row.get(col_email)
            contato = row.get(col_contato)
            empresa = row.get(col_empresa)

            print(f"\n🔎 [{i}] Empresa: {empresa} | Contato: {contato} | Email: {email}")

            if pd.isna(email) or pd.isna(contato) or pd.isna(empresa):
                print("⚠️ Dados ausentes. Pulando.")
                continue

            if email in emails_logados and not modo_teste:
                print("🔒 Já enviado anteriormente. Ignorado.")
                continue

            mail = outlook.CreateItem(0)
            mail.To = email
            mail.Subject = ASSUNTO_EMAIL.format(empresa=empresa)
            mail.HTMLBody = CORPO_EMAIL.format(contato=contato, empresa=empresa)
            mail.SentOnBehalfOfName = REMETENTE_EMAIL
            mail.ReplyRecipients.Add(REMETENTE_EMAIL)
            mail.SaveSentMessageFolder = pasta_enviados

            if modo_teste:
                preview_file = f"preview_email_{i}.html"
                with open(preview_file, "w", encoding="utf-8") as f:
                    f.write(mail.HTMLBody)
                os.startfile(preview_file)
                print("🌐 Prévia aberta no navegador.")
                entry_id = "modo_teste"
            else:
                mail.Send()
                time.sleep(DELAY_SEGUNDOS)

                sent_items = namespace.GetDefaultFolder(5)
                items = sent_items.Items
                items.Sort("[ReceivedTime]", True)

                entry_id = None
                items_python = [items.Item(i+1) for i in range(min(30, items.Count))]

                for item in items_python:
                    try:
                        to_email = item.To
                        if not to_email:
                            continue  # pula se for None

                        if to_email.lower() == email.lower() and item.Subject == ASSUNTO_EMAIL.format(empresa=empresa):
                            entry_id = item.EntryID
                            break
                    except Exception as e:
                        print(f"⚠️ Erro ao acessar item: {e}")
                        continue

                if entry_id:
                    print("✅ E-mail enviado e EntryID rastreado.")
                else:
                    print("⚠️ E-mail enviado, mas EntryID não localizado.")

            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            if not modo_teste:
                writer.writerow([timestamp, contato, empresa, email, entry_id])
            total_enviados += 1

    print(f"\n🚀 Total de e-mails processados: {total_enviados}")
    print(f"📁 Log atualizado: {CSV_LOG}")

if __name__ == "__main__":
    main()