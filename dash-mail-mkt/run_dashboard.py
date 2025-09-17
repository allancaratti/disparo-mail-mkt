# run_dashboard.py
import streamlit.web.cli as stcli
import os
import sys

# Encontra o caminho para o app_dash.py
script_path = os.path.dirname(__file__)
app_path = os.path.join(script_path, "app_dash.py")

# Executa o comando 'streamlit run app_dash.py'
if __name__ == "__main__":
    sys.argv = ["streamlit", "run", app_path]
    sys.exit(stcli.main())