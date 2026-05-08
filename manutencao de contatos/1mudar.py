import pandas as pd
import sys

# Verifica se o usuário passou o nome do arquivo no comando
if len(sys.argv) < 2:
    print("\n[ERRO] Você precisa informar o nome do arquivo!")
    print("Exemplo: python 1mudar.py contatos.xlsx\n")
    sys.exit(1) # Encerra o script com erro

# O primeiro argumento (índice 1) é o nome do arquivo
arquivo = sys.argv[1]

try:
    # Carrega o arquivo Excel passado via terminal
    df = pd.read_excel(arquivo)

    # Processamento dos telefones
    df['TELEFONE'] = df['TELEFONE'].astype(str).str.replace(r'\.0$', '', regex=True)
    df['TELEFONE'] = df['TELEFONE'].apply(lambda x: '55' + x if not x.startswith('55') else x)

    # Salva por cima do arquivo original
    df.to_excel(arquivo, index=False)
    print(f"\n[SUCESSO] O arquivo '{arquivo}' foi processado e salvo!")

except FileNotFoundError:
    print(f"\n[ERRO] O arquivo '{arquivo}' não foi encontrado na pasta.")
except Exception as e:
    print(f"\n[ERRO] Ocorreu um problema: {e}")
