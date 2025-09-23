#DASHBOARD QUE LE O lOG DE ENVIO DE EMAILS E A BASE DE CLIENTES CONSOLIDADA (PARQUET) E EXIBE KPIs E GRÁFICOS

# Bibliotecas
import pandas as pd
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go

# Cabeçalho da aplicação
st.set_page_config(page_title="Dashboard Mail-MKT", layout="wide")
col1, col2 = st.columns([1, 2])
with col1:
    st.image('image\\logo_divine.png', width=100, caption='DivineTech Solutions')
with col2:
    st.markdown("<h1 style= 'align-items: center; justify-content: center; height: 100px; color: black;'>Dashboard Mail-MKT</h1>", unsafe_allow_html=True)

st.markdown("<h3 style='text-align: center; color: black;'>Análise dos logs de envio de e-mail</h3>", unsafe_allow_html=True)
st.markdown("<div style='text-align: center;'><a href='https://www.linkedin.com/in/allancaratti'>Powered by Allan Mauad</a></div>", unsafe_allow_html=True)


# --- FUNÇÃO PARA CARREGAR OS DADOS ---
@st.cache_data
def carregar_dados():
    """
    Carrega os dados do log de e-mails e da base de clientes consolidada (Parquet).
    O cache do Streamlit evita que os arquivos sejam recarregados a cada interação.
    """
    try:
        tabela_emails = pd.read_csv('data\\log_envio_emails.csv', sep=',') # <--- substitua pelo caminho do seu arquivo de LOG se alterou no script de envio
    except FileNotFoundError:
        st.error("Arquivo 'log_envio_emails.csv' não encontrado. Verifique o caminho.")
        tabela_emails = pd.DataFrame() # Retorna um DataFrame vazio em caso de erro

    try:
        # Lê o arquivo Parquet que é muito mais rápido
        base_clientes = pd.read_parquet('CAMINHO_DO_ARQUIVO_SAIDA.PARQUET')  # <--- substitua pelo caminho do seu arquivo Parquet
    except FileNotFoundError:
        st.error("Arquivo '.parquet' não encontrado. Execute o script de conversão primeiro.")
        base_clientes = None
    
    return tabela_emails, base_clientes


# Carregando os dados usando a função
tabela, base_clientes = carregar_dados()


# --- KPIs ---
st.header('Resumo geral')
col1, col2, col3, col4 = st.columns(4)


# KPI 1: Total de e-mails enviados
total_enviados = len(tabela)
col1.metric('Total de E-mails Enviados', total_enviados)

# KPI 2: Total de empresas únicas que receberam e-mails
total_emp_enviados = tabela['Empresa'].nunique()
col2.metric('Empresas Contatadas', total_emp_enviados)

# KPI 3: Total de clientes na base
total_clientes_base = 0
if base_clientes is not None:
    if 'Group Name' in base_clientes.columns:
        total_clientes_base = base_clientes['Group Name'].nunique()
        col3.metric('Total de Clientes na Base', total_clientes_base)
    else:
        col3.metric('Total de Clientes na Base', 'Erro')
else:
    col3.metric('Total de Clientes na Base', 'Erro')

# KPI 4: Percentual de Clientes Contatados
if total_clientes_base > 0:
    percentual_contatado = (total_emp_enviados / total_clientes_base) * 100
    # Exibe no widget metric, formatando para 2 casas decimais
    col4.metric('% de Clientes Contatados', f'{percentual_contatado:.2f}%')
else:
    # Caso não seja possível calcular (divisão por zero ou erro na leitura da base)
    col4.metric('% de Clientes Contatados', 'N/A')


st.divider()

# --- GRÁFICO DE MEDIDOR (GAUGE) ---
st.header('Percentual de Clientes Contatados')

if total_clientes_base > 0:
    percentual_contatado = (total_emp_enviados / total_clientes_base) * 100

    fig_gauge = go.Figure(go.Indicator(
        mode = "gauge+number",
        value = percentual_contatado,
        number = {'valueformat': ".1f", 'suffix': "%"},
        title = {'text': "Progresso"}, 
        gauge = {
            'axis': {'range': [None, 100]},
            'bar': {'color': "#00447A"},
            'steps': [
                {'range': [0, 60], 'color': 'lightgray'},
                {'range': [60, 90], 'color': 'gray'}
            ],
        }
    ))
    st.plotly_chart(fig_gauge, use_container_width=True)
else:
    st.warning("Não é possível exibir o gráfico de percentual, pois o total de clientes na base é zero.")

# Configuração dos histogramas
hist_empresa = px.histogram(tabela, x='Empresa', title='Quantidade de E-mails por Empresa',text_auto=True)
hist_data = px.histogram(tabela, x='DataHora', title='Quantidade de E-mails por Data',text_auto=True)


# Exibindo os histogramas
st.header('Análises Detalhadas')
st.plotly_chart(hist_empresa, use_container_width=True)
st.divider()
st.plotly_chart(hist_data, use_container_width=True)