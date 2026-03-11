# 🧩 Automação de Preenchimento de PowerPoint com Python

**Autor:** Gabriela Lopes  
**Descrição:**  
Este projeto automatiza o preenchimento de um **dashboard em PowerPoint (PPTX)** com base em um **arquivo Excel** contendo dados de vendas.  
O script lê a planilha, realiza cálculos e atualiza automaticamente textos e gráficos em um modelo de slide existente, gerando uma apresentação final atualizada — tudo em poucos segundos.

---

## 📊 O que o projeto faz

- Lê uma base de dados de **vendas** em Excel (`base_saidas.xlsx`)  
- Atualiza automaticamente:
  - Receita total  
  - Total de produtos e clientes  
  - Gráficos de operação, receita por semestre, receita por filial e evolução mensal  
- Gera um **PowerPoint final preenchido** com os dados atualizados (`Dashboard_Onepage_Preenchido.pptx`)  

---

## 🚀 Tecnologias utilizadas

- [Python 3](https://www.python.org/)  
- [pandas](https://pandas.pydata.org/) – manipulação de dados  
- [openpyxl](https://openpyxl.readthedocs.io/) – leitura do Excel  
- [python-pptx](https://python-pptx.readthedocs.io/) – automação do PowerPoint  

---

## ⚙️ Como usar

### 1. Instale as bibliotecas necessárias
No terminal, execute:
```bash
pip install pandas python-pptx openpyxl
