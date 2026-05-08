import pandas as pd
import math
import sys
import os

# 1. Verifica se o nome do arquivo foi passado
if len(sys.argv) < 2:
    print("\n[ERRO] Informe o nome do arquivo Excel!")
    print("Exemplo: python 1partir.py base_dados.xlsx\n")
    sys.exit(1)

arquivo_origem = sys.argv[1]
tamanho_fatia = 3500

try:
    # 2. Carrega o arquivo Excel
    df = pd.read_excel(arquivo_origem)

    total_linhas = len(df)
    total_arquivos = math.ceil(total_linhas / tamanho_fatia)

    print(f"Total de registros encontrados: {total_linhas}")
    print(f"Iniciando a divisão em {total_arquivos} arquivos...")

    # Extrai o nome do arquivo sem a extensão para criar nomes de saída bonitos
    nome_base = os.path.splitext(arquivo_origem)[0]

    for i in range(total_arquivos):
        inicio = i * tamanho_fatia
        fim = (i + 1) * tamanho_fatia
        
        df_fatia = df.iloc[inicio:fim]
        
        # 3. Define o nome de saída usando o nome original como base
        nome_saida = f'{nome_base}_parte_{i+1}.xlsx'
        
        # 4. Salva a fatia em Excel
        df_fatia.to_excel(nome_saida, index=False)
        print(f"Arquivo '{nome_saida}' gerado com {len(df_fatia)} linhas.")

    print("\nProcesso finalizado com sucesso!")

except FileNotFoundError:
    print(f"\n[ERRO] O arquivo '{arquivo_origem}' não foi encontrado.")
except Exception as e:
    print(f"\n[ERRO] Ocorreu um problema inesperado: {e}")