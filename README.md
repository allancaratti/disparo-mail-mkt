# 📧 Mail MKT com rastreio via EntryID

Script em **Python** para automação de campanhas de e-mail técnico/comercial com rastreabilidade.  
Lê dados de clientes em planilha **Excel**, personaliza mensagens em **HTML**, envia via **Outlook** e registra automaticamente o **EntryID** de cada envio em arquivo **CSV**, além de conter um dashboard com informações sobre a campanha.

---

## 🚀 Funcionalidades
- Leitura de dados de clientes em planilha Excel (abas filtradas por TIER).
- Personalização de e-mails com placeholders para **empresa** e **contato**.
- Opção entre mensagens **curtas** (objetivas) e **longas** (detalhadas).
- Envio via **Microsoft Outlook** com controle de remetente.
- Registro em log CSV contendo **EntryID** para rastreabilidade e auditoria.
- **Modo Teste**: gera prévias em HTML no navegador sem envio real.
- **Modo Envio Real**: dispara os e-mails e registra no log.
- **Dashboard**: Dashboard com informações da campanha. 

---

## 🧰 Requisitos
- **Python 3.x**
- Bibliotecas:
  - `pandas`
  - `pywin32`
  - `csv`
  - `difflib`
  - `os`
  - `time`
  - `datetime`

---

## 📂 Estrutura do Script
1. **Leitura** da planilha Excel e seleção da aba correspondente ao TIER.  
2. **Identificação** automática das colunas de Empresa, Contato e E-mail.  
3. **Escolha** do tipo de mensagem (curta ou longa).  
4. **Envio** de e-mails via Outlook com delay configurável.  
5. **Registro** em arquivo CSV contendo informações do envio e EntryID.  

---

## ▶️ Uso
1. Clone o repositório:
   ```bash
   git clone https://github.com/seu-usuario/mail-mkt.git

2. Instale as dependências:
    ```bash
    pip install -r requirements.txt
    ```
3. Configure no código:  
    Caminho da planilha Excel (CAMINHO_PLANILHA).  
    E-mail remetente (REMETENTE_EMAIL).

4. Execute:
    ```bash
    python envio_email.py
    ```
5. Escolha o modo de execução:  
    t → Teste (prévia no navegador, sem envio real).  
    e → Envio Real (e-mails enviados via Outlook).

## 📑 Log de Envio
Arquivo gerado: log_envio_emails.csv  
Campos registrados:  
Data/Hora  
Contato  
Empresa  
Email  
EntryID  

## ⚠️ Notas
O Outlook deve estar aberto e autenticado.
Verifique se o caminho da planilha está correto e se as colunas estão padronizadas.
O log impede reenvio de mensagens duplicadas.

## 👨‍💻 Autor:
Desenvolvido por Allan Mauad  
🔗 LinkedIn: linkedin.com/in/allancaratti

## 📜 Licença
Este projeto está sob Licença Proprietária.
O uso, modificação ou distribuição sem autorização expressa do autor é proibido.  
Veja o arquivo LICENSE.md para mais detalhe