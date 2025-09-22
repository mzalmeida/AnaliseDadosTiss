Projeto Analise de Dados\
Retorno de dados agencia regulamentadora\
\
Este projeto foi construído para analisar os dados que são retornados de
uma agencia regulamentadora em formato XML para visualização em Excel.\
O script foi feito na linguagem python onde, é analisado todos os
arquivos, tratados os dados pelas tags selecionadas e contidas nos
arquivos e retornado em uma planilha xls após a conclusão do processo.\
Primeiramente é feito o download dos arquivos de retorno no site da
agencia e armazenado em um local.\
OBS: Nestes arquivos que estão na estrutura e formato XML, pode ser um
ou vários arquivos de uma operadora e que é retornado vários dados com
diferentes tipos de informações devido ser arquivos de retornos que
validam os dados de como foi enviado a informação de uma operadora para
uma agência.\
No print abaixo temos um exemplo de um arquivo xml:\
\
![validador tiss -- Fabiano Bento](media/image1.png){width="4.6875in"
height="2.7298665791776027in"}\
fonte:
<https://www.google.com/url?sa=i&url=https%3A%2F%2Fblog.fabianobento.com.br%2Ftag%2Fvalidador-tiss%2F&psig=AOvVaw2E6jIJta4EMHKCi73fOigM&ust=1758665846239000&source=images&cd=vfe&opi=89978449&ved=0CBUQjRxqFwoTCPDagOmy7Y8DFQAAAAAdAAAAABAV>\
\
\
\
\
![](media/image2.jpg){width="3.9288385826771655in"
height="3.8581561679790024in"}

Com todos os arquivos armazenados, é executado o script que executa as
tarefas abaixo:

1.  **Percorre todos os arquivos .xml e .xtr** na pasta onde está
    rodando.

2.  **Extrai informações das guias TISS** (número, CNES, CNPJ/CPF).

3.  **Extrai os erros** da guia e dos itens/procedimentos.

4.  **Monta uma tabela** com todos os dados organizados.

5.  **Divide numeroGuiaOperadora em 5 partes** (empresa, filial,
    sistema, número, versão).

6.  **Exporta para Excel** um relatório consolidado.

Script:

import os

import pandas as pd

import xml.etree.ElementTree as ET

\# Define o namespace da ANS para localizar corretamente as tags do XML
TISS

NS = {\'ans\': \'http://www.ans.gov.br/padroes/tiss/schemas\'}

\# Função que extrai os dados de cada guiaMonitoramento

def extrair_dados_da_guia(guia):

dados = \[\]

\# Extrai informações principais da guia

numero_guia = guia.findtext(\'.//ans:numeroGuiaOperadora\',
default=\'0\', namespaces=NS)

CNES = guia.findtext(\'.//ans:CNES\', default=\'0\', namespaces=NS)

CNPJ_CPF = guia.findtext(\'.//ans:codigoCNPJ_CPF\', default=\'0\',
namespaces=NS)

\# \-\-\-- Erros diretos da guia (nível da guia, sem procedimento
vinculado) \-\-\--

for erro in guia.findall(\'.//ans:errosGuia\', namespaces=NS):

dados.append({

\'numeroGuiaOperadora\': numero_guia or \'0\',

\'codigoErro\': erro.findtext(\'ans:codigoErro\', default=\'0\',
namespaces=NS),

\'identificadorCampo\': erro.findtext(\'ans:identificadorCampo\',
default=\'0\', namespaces=NS),

\'CNES\': CNES or \'0\',

\'codigoCNPJ_CPF\': CNPJ_CPF or \'0\',

\'codigoProcedimento\': \'0\' \# não há procedimento vinculado no nível
da guia

})

\# \-\-\-- Erros de itens dentro da guia (vinculados a procedimentos)
\-\-\--

for item in guia.findall(\'.//ans:errosItensGuia\', namespaces=NS):

\# Código do procedimento vinculado ao item

procedimento = item.findtext(\'.//ans:codigoProcedimento\',
default=\'0\', namespaces=NS)

\# Para cada erro associado a esse item

for erro in item.findall(\'.//ans:relacaoErros\', namespaces=NS):

dados.append({

\'numeroGuiaOperadora\': numero_guia or \'0\',

\'codigoErro\': erro.findtext(\'ans:codigoErro\', default=\'0\',
namespaces=NS),

\'identificadorCampo\': erro.findtext(\'ans:identificadorCampo\',
default=\'0\', namespaces=NS),

\'CNES\': CNES or \'0\',

\'codigoCNPJ_CPF\': CNPJ_CPF or \'0\',

\'codigoProcedimento\': procedimento or \'0\' \# vincula o erro ao
procedimento correto

})

return dados

\# \-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\--

\# Início da execução principal

\# \-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\-\--

\# Define a pasta atual como local dos arquivos a processar

pasta = os.getcwd()

dados_extraidos = \[\]

\# Percorre todos os arquivos XML e XTR da pasta

for nome_arquivo in os.listdir(pasta):

if nome_arquivo.lower().endswith((\'.xml\', \'.xtr\')): \# só aceita
arquivos .xml e .xtr

caminho = os.path.join(pasta, nome_arquivo)

tree = ET.parse(caminho) \# carrega o XML

root = tree.getroot()

\# Para cada guia encontrada, extrai os dados

for guia in root.findall(\'.//ans:guiaMonitoramento\', namespaces=NS):

dados_extraidos.extend(extrair_dados_da_guia(guia))

\# Se não encontrar dados, interrompe o script

if not dados_extraidos:

print(\"Nenhum dado extraído dos arquivos. Verifique se há guias com
erros.\")

exit()

\# Converte os dados para DataFrame (tabela do pandas)

df = pd.DataFrame(dados_extraidos)

\# Mostra uma prévia no console para conferência

print(\"Prévia dos dados extraídos:\")

print(df.head())

\# Garante que a coluna \'numeroGuiaOperadora\' existe

if \'numeroGuiaOperadora\' not in df.columns:

print(\"Erro: Coluna \'numeroGuiaOperadora\' não encontrada no
DataFrame.\")

exit()

\# Substitui valores nulos (NaN) por \"0\"

df.fillna(\'0\', inplace=True)

\# Divide o campo numeroGuiaOperadora em 5 partes
(empresa/filial/sistema/numero/versão)

split_cols = df\[\'numeroGuiaOperadora\'\].str.split(\'/\', expand=True)

\# Caso a guia não tenha todas as 5 partes, completa com \"0\"

while split_cols.shape\[1\] \< 5:

split_cols\[split_cols.shape\[1\]\] = \'0\'

\# Nomeia as colunas geradas

split_cols.columns = \[\'empresa\', \'filial\', \'sistema\', \'numero\',
\'versao\'\]

\# Junta as novas colunas ao DataFrame original

df = pd.concat(\[df, split_cols\], axis=1)

\# Reorganiza as colunas na ordem desejada

df = df\[\[

\'numeroGuiaOperadora\', \'empresa\', \'filial\', \'sistema\',
\'numero\', \'versao\',

\'codigoErro\', \'identificadorCampo\', \'CNES\', \'codigoCNPJ_CPF\',
\'codigoProcedimento\'

\]\]

\# Exporta o resultado final para um arquivo Excel

df.to_excel(\'relatorio_erros_tiss.xlsx\', index=False)

print(\"✅ Relatório gerado com sucesso: relatorio_erros_tiss.xlsx\")

Após a execução e conclusão do processo é gerado a planilha com os dados
extraídos conforme as tags e o tipo de erro contido no arquivo de
retorno.\
\
![](media/image3.jpg){width="6.1375in" height="3.986111111111111in"}\
\
Paralelo a isso, com base no xls extraído através do script foi
necessário criar duas tabelas no banco de dados para vincular as
informações extraídas do arquivo, com a que constava no banco e que de
fato foi enviada para a agencia.\
A primeira tabela foi criada para cadastrar os erros que a agencia
retorna nos arquivos de retorno.

![](media/image4.jpg){width="2.5520833333333335in"
height="4.9943416447944005in"}

A outra tabela foi criada para comparar os dados que foram extraídos dos
arquivos de retorno da agencia com os dados existentes no banco de dados
no qual foram enviados para a agencia e também vinculando os erros da
primeira tabela cada qual conforme a informação do arquivo de retorno no
dado que está no banco.\
\
![](media/image5.jpg){width="3.351968503937008in"
height="4.357407042869641in"}

Para concluir o projeto foi gerado a planilha com os dados para analise,
das guias que estão com erros, quais os erros, quais os procedimentos e
demais informações.\
OBS: Os dados que estão nesta documentação são totalmente fictícios

![](media/image6.jpg){width="6.1375in" height="1.948611111111111in"}
