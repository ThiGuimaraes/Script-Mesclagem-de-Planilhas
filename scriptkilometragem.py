import pandas as pd
import os
import re


pasta = r'C:\Users\thiago.guimaraes\OneDrive - SLC Máquinas LTDA\Área de Trabalho\Python Projetos\Script Manipulação Excel\Arquivos'


arquivos = [f for f in os.listdir(pasta) if f.endswith('.xlsx')]

lista_dfs = []


def extrair_mes(nome_arquivo):

    meses = ['Janeiro','Fevereiro','Março','Abril','Maio','Junho','Julho',
             'Agosto','Setembro','Outubro','Novembro','Dezembro']
    
    for mes in meses:
        if mes.lower() in nome_arquivo.lower():
            return f'{mes}/25'
    return 'Mês Não Encontrado'


for arquivo in arquivos:
    caminho_completo = os.path.join(pasta, arquivo)
    
    print(f'Lendo {arquivo}...')
    
    try:

        df = pd.read_excel(caminho_completo)
        

        data_valor = extrair_mes(arquivo)
        

        df['Data'] = data_valor
        
        lista_dfs.append(df)
        
    except Exception as e:
        print(f"Erro ao ler {arquivo}: {e}")


if lista_dfs:
    df_final = pd.concat(lista_dfs, ignore_index=True)
    df_final.to_excel('fHodometroPlaca.xlsx', index=False)
    print("✅ Arquivo fHodometroPlaca.xlsx salvo com sucesso!")
else:
    print("⚠️ Nenhum arquivo lido com sucesso.")
