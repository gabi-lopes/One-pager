#===================================================================================================#
#    Automação de Preenchimento de PowerPoint - Dashboard Onepage
#    Autor: Gabriela Lopes
#    Descrição: Script automatiza a geração de um dashboard PPT com base em um Excel.
#===================================================================================================#


import os
import pandas as pd
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import PP_ALIGN
from pptx.chart.data import CategoryChartData

#------- Dados Excel e PPT ----------

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

excel_path = os.path.join(BASE_DIR, "base_saidas.xlsx")
ppt_modelo_path = os.path.join(BASE_DIR, "Dashboard_Onepage.pptx")
ppt_saida_path = os.path.join(BASE_DIR, "Dashboard_Onepage_Preenchido.pptx")

if not os.path.exists(excel_path):
    raise FileNotFoundError(f"Arquivo Excel não encontrado: {excel_path}")

if not os.path.exists(ppt_modelo_path):
    raise FileNotFoundError(f"Modelo PowerPoint não encontrado: {ppt_modelo_path}")

print("Arquivos encontrados com sucesso!")

saidas = pd.read_excel(excel_path, engine='openpyxl')
ppt = Presentation(ppt_modelo_path)

#------------------ Verificar no Terminal os Shapes do PPT ----------------#

slide0 = ppt.slides[0]
for i, shape in enumerate(slide0.shapes):
    if shape.has_text_frame:
        print(f"Shape {i}: '{shape.text}'")

for i, shape in enumerate(slide0.shapes):
    if shape.has_chart:
        print(f"Shape {i} é um gráfico: {shape.chart.chart_type}")


#------------------ Receita Anual ----------------#

receitatotal = f"R$ {saidas['valor_total'].sum() /1_000_000:,.3f}".replace(",", "X").replace(".", ",").replace("X", ".")
print(f'Receita Total: {receitatotal}')

shape_receita = slide0.shapes[21]  

if shape_receita.has_text_frame:
    paragraph = shape_receita.text_frame.paragraphs[0]
    if paragraph.runs:
        paragraph.runs[0].text = receitatotal
    else:
        paragraph.text = receitatotal

#------------------ Produtos ----------------#
total_produtos = len(saidas['produtos'].unique())
print(f'Total de Produtos: {total_produtos}')

shape_produtos = slide0.shapes[22]

if shape_produtos.has_text_frame:
    paragraph = shape_produtos.text_frame.paragraphs[0]
    if paragraph.runs:  # se já existir algum run
        paragraph.runs[0].text = str(total_produtos)
    else:  # se não houver runs, define o texto diretamente
        paragraph.text = str(total_produtos)

#------------------ Clientes ----------------#

total_clientes = len(saidas['nome_cliente'].unique())
print(f'Total de Clientes: {total_clientes}')

shape_clientes = slide0.shapes[23]

if shape_clientes.has_text_frame:
    paragraph = shape_clientes.text_frame.paragraphs[0]
    if paragraph.runs:  # se já existir algum run
        paragraph.runs[0].text = str(total_clientes)
    else:  # se não houver runs, define o texto diretamente
        paragraph.text = str(total_clientes)


#------------------ Gráfico Operações ----------------#

# Agrupar operações e somar valores
ranking_operacao = (
    saidas.groupby("operacao", as_index=False)
    .agg({"valor_total": "sum"})
    .sort_values(by="valor_total", ascending=False)
)

# calcular percentuais
total_geral_operacao = ranking_operacao["valor_total"].sum()
ranking_operacao["percent"] = (ranking_operacao["valor_total"] / total_geral_operacao * 100)

# pegar top n operações (ex.: todas ou as que quiser mostrar)
top_operacao = ranking_operacao  # todas operações
# Se quiser limitar: top_operacao = ranking_operacao.head(4)

# normalizar percentuais para gráfico (dividir por 100)
valores_percent_operacao = [v/100 for v in top_operacao["percent"]]

# selecionar gráfico existente
chart_shape_operacao = slide0.shapes[17]
chart_operacao = chart_shape_operacao.chart

# criar dados do gráfico sem “Outras Operações”
from pptx.chart.data import CategoryChartData
chart_data_operacao = CategoryChartData()
chart_data_operacao.categories = list(top_operacao["operacao"])
chart_data_operacao.add_series(
    "Participação (%)",
    valores_percent_operacao
)

# atualizar gráfico existente
chart_operacao.replace_data(chart_data_operacao)


#------------------ Gráfico Receita por Semestre ----------------#

from pptx.chart.data import CategoryChartData

# Agrupar receita por semestre
receita_semestre = saidas.groupby("semestre", as_index=False)["valor_total"].sum()

# dividir por 1.000.000 e arredondar para 2 casas decimais
receita_semestre["valor_milhoes"] = (receita_semestre["valor_total"] / 1_000_000).round(2)

# selecionar gráfico existente (shape 18)
chart_shape_semestre = slide0.shapes[18]
chart_semestre = chart_shape_semestre.chart

# criar dados do gráfico com 1 categoria e 2 séries (1º e 2º semestre)
chart_data_semestre = CategoryChartData()
chart_data_semestre.categories = ["Receita"]  # única categoria

# adicionar série para cada semestre
for semestre in receita_semestre["semestre"]:
    valor = float(receita_semestre.loc[receita_semestre["semestre"] == semestre, "valor_milhoes"].iloc[0])
    chart_data_semestre.add_series(str(semestre), [valor])

# atualizar gráfico existente
chart_semestre.replace_data(chart_data_semestre)

#------------------ Receita por Filial (em %) ----------------#
receita_filial = saidas.groupby("filial", as_index=False)["valor_total"].sum()
receita_filial = receita_filial.sort_values("filial")  # ordem crescente
total_receita = receita_filial["valor_total"].sum()
receita_filial["percent"] = receita_filial["valor_total"] / total_receita  # fração 0 a 1

chart_shape_filial = slide0.shapes[19]
chart_filial = chart_shape_filial.chart

chart_data_filial = CategoryChartData()
chart_data_filial.categories = ["Receita"]

# Adicionando série com valores percentuais (0 a 1)
for filial in receita_filial["filial"]:
    valor_percent = float(receita_filial.loc[receita_filial["filial"] == filial, "percent"].iloc[0])
    chart_data_filial.add_series(str(filial), [valor_percent])

chart_filial.replace_data(chart_data_filial)

# Ajuste: mostrar % no eixo
chart_filial.value_axis.number_format = '0.00%'

#------------------ Evolução da Receita por Mês ----------------#
receita_mes = saidas.groupby("mes", as_index=False)["valor_total"].sum()
receita_mes = receita_mes.sort_values("mes")
receita_mes["valor_milhares"] = (receita_mes["valor_total"] / 1000).round(2)

chart_shape_linha = slide0.shapes[20]
chart_linha = chart_shape_linha.chart

chart_data_linha = CategoryChartData()
chart_data_linha.categories = receita_mes["mes"].astype(str).tolist()
chart_data_linha.add_series(
    "Receita (R$ mil)",
    receita_mes["valor_milhares"].tolist()
)
chart_linha.replace_data(chart_data_linha)

# Pré-formatar os valores como string com ponto nos milhares e vírgula decimal
valor_formatado = [f'{v:,.2f}'.replace(',', 'X').replace('.', ',').replace('X', '.') for v in receita_mes["valor_milhares"]]

# ⚠ O pptx não vai mostrar esse formato diretamente nos rótulos de dados sem DataLabels
# Para rótulos visíveis, seria necessário ativar DataLabels e setar manualmente:
for s, v in zip(chart_linha.series, valor_formatado):
    s.has_data_labels = True
    s.data_labels.number_format = '0.00'  # o pptx não entende o ponto como milhar, mas o rótulo aparecerá

#------------ Salvar Apresentação PowerPoint------------
ppt.save(ppt_saida_path)
print(f"✅ Apresentação gerada com sucesso: {ppt_saida_path}")