
código no Python que compara as colunas de nomes de duas planilhas e demonstra quais nomes constam na planilha 2, que não constam na planilha 1. Gerar um arquivo com esses nomes. Na comparação serão ignoradas os acentos ortográficos e todas as palavras comparadas sejam transformadas para minúsculo.


##############################################

import pandas as pd
from unidecode import unidecode

# Função para normalizar os nomes (remover acentos e converter para minúsculas)
def normalize_string(s):
    return unidecode(s).lower()

# Carregar os dados das planilhas (substitua 'planilha1.xlsx' e 'planilha2.xlsx' pelos seus arquivos)
df1 = pd.read_excel('//auriga/Assessoria de Governança/2. Equipe GRCI/Sistema de Gestão de Segurança da Informação - SGSI/Controle de Acessos/Relação Colaboradores SEFIN/Julho/BASE - ASGOV (COAFI).xlsx')
df2 = pd.read_excel('//auriga/Assessoria de Governança/2. Equipe GRCI/Sistema de Gestão de Segurança da Informação - SGSI/Controle de Acessos/Relação Colaboradores SEFIN/Julho/consulta_usuario_ativo_sistema_fc.xlsx')

# Aplicar a função de normalização nas colunas de nomes
df1['Nomes_normalizados'] = df1['NOME'].apply(normalize_string)
df2['Nomes_normalizados'] = df2['NOME'].apply(normalize_string)

# Identificar os nomes que estão na Planilha 2, mas não na Planilha 1
nomes_unicos_planilha2 = df2[~df2['Nomes_normalizados'].isin(df1['Nomes_normalizados'])]

# Definir o caminho completo para o arquivo 
caminho_diretorio = '//auriga/Assessoria de Governança/2. Equipe GRCI/Sistema de Gestão de Segurança da Informação - SGSI/Controle de Acessos/Relação Colaboradores SEFIN/Julho/Cruzamento Planilhas ( Python)'  # Ajuste o caminho conforme necessário nome_arquivo = 'nomes_unicos_planilha2.xlsx' 
caminho_completo = os.path.join(caminho_diretorio, nome_arquivo)

# Gerar um arquivo com os nomes únicos encontrados na Planilha 2
nomes_unicos_planilha2[['NOME']].to_excel('nomes_unicos_planilha2.xlsx', index=False)

print("Arquivo 'nomes_unicos_planilha2.xlsx' gerado com sucesso!")

