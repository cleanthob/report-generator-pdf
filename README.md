# Report Generator PDF

Ferramenta desenvolvida em Python para geração automatizada de relatórios em PDF a partir de dados armazenados em planilhas Excel, com indicadores estatísticos, gráficos e análises gerenciais.

## 📊 Sobre o projeto

O **Report Generator PDF** é uma aplicação de automação e análise de dados que transforma informações de uma planilha Excel em relatórios estruturados em PDF.

O projeto utiliza Python para processar os dados, calcular indicadores estatísticos, gerar visualizações gráficas e construir relatórios em HTML, posteriormente convertidos para PDF.

A aplicação utiliza dados fictícios de funcionários para demonstrar análises relacionadas à estrutura organizacional e à distribuição salarial de uma empresa.

## ✨ Funcionalidades

- Geração automática de dados fictícios para empresas.
- Criação de planilhas Excel com informações de funcionários.
- Leitura e processamento de dados utilizando Pandas.
- Cálculo de indicadores estatísticos:
  - Número total de funcionários.
  - Média salarial.
  - Maior salário.
  - Menor salário.
  - Total da folha de pagamento.
- Análise da média salarial por departamento.
- Distribuição de funcionários por cargo.
- Comparação da média salarial por cargo.
- Geração automática de gráficos horizontais.
- Construção de relatórios em HTML.
- Conversão de relatórios HTML para PDF.
- Formatação de valores monetários em reais (R$).

## 🛠️ Tecnologias utilizadas

| Tecnologia | Aplicação |
|---|---|
| Python | Linguagem de programação |
| Pandas | Manipulação e análise de dados |
| Matplotlib | Criação de gráficos |
| Faker | Geração de dados fictícios |
| OpenPyXL | Leitura de planilhas Excel |
| PDFKit | Conversão de HTML para PDF |
| wkhtmltopdf | Renderização de documentos PDF |
| Base64 | Incorporação de gráficos no HTML |

## 📂 Estrutura do projeto

```text
report-generator-pdf/
├── dados_ficticios.py
├── main.py
├── empresa_dados.xlsx
└── relatorio.pdf
```

| Arquivo | Descrição |
|---|---|
| `dados_ficticios.py` | Geração de dados fictícios e criação da planilha Excel |
| `main.py` | Processamento dos dados, geração dos gráficos e criação do relatório PDF |
| `empresa_dados.xlsx` | Planilha utilizada como fonte de dados |
| `relatorio.pdf` | Relatório final gerado pela aplicação |

## ⚙️ Instalação e execução

### Pré-requisitos

- Python 3.8 ou superior.
- pip.
- wkhtmltopdf instalado no sistema.

### 1. Clone o repositório

```bash
git clone https://github.com/cleanthob/report-generator-pdf.git
```

### 2. Entre na pasta do projeto

```bash
cd report-generator-pdf
```

### 3. Instale as dependências

```bash
pip install pandas matplotlib faker openpyxl pdfkit
```

### 4. Configure o wkhtmltopdf

Instale o [wkhtmltopdf](https://wkhtmltopdf.org/downloads.html).

No arquivo `main.py`, configure o caminho do executável de acordo com a instalação:

```python
path_wkhtmltopdf = r"C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe"
```

### 5. Gere a planilha de dados

Execute o script responsável pela geração dos dados fictícios:

```bash
python dados_ficticios.py
```

Será criada uma planilha Excel com informações fictícias de funcionários.

### 6. Gere o relatório PDF

Execute:

```bash
python main.py
```

Após o processamento, o arquivo `relatorio.pdf` será gerado no diretório do projeto.

## 📈 Indicadores e análises

O relatório apresenta diferentes perspectivas sobre os dados organizacionais e salariais.

### Indicadores gerais

- Quantidade total de funcionários.
- Média salarial da empresa.
- Maior e menor remuneração.
- Valor total da folha de pagamento.

### Visualizações gráficas

**Média salarial por departamento**

Permite comparar a remuneração média entre os diferentes departamentos da empresa.

**Distribuição de funcionários por cargo**

Apresenta a quantidade de colaboradores em cada função.

**Média salarial por cargo**

Possibilita comparar os níveis de remuneração entre diferentes cargos.

## 🎯 Objetivo

O projeto foi desenvolvido para praticar e demonstrar conhecimentos em Python, análise de dados, automação de relatórios, manipulação de planilhas e visualização de informações.

A aplicação demonstra como transformar dados tabulares em informações visuais e indicadores que podem auxiliar processos de análise e tomada de decisão.

---

**Desenvolvido por Cleantho Beltrão**

[GitHub](https://github.com/cleanthob) · [LinkedIn](https://www.linkedin.com/in/cleantho-beltrao/)
