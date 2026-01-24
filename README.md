# Organizador de Dados

## Tabela de Conteúdos

1. [Sobre o Projeto](#sobre-o-projeto)
2. [Instalação](#instalação)
3. [Como Usar](#como-usar)
4. [Funcionalidades](#funcionalidades)
5. [Estrutura do Projeto](#estrutura-do-projeto)
6. [Módulos Principais](#módulos-principais)

## Sobre o Projeto

O Organizador de Dados é uma aplicação desktop em Python para processar, validar, organizar e exportar dados pessoais (CPF/CNPJ, nome, e-mail e celular). Oferece interface gráfica moderna, exportação incremental para Excel, detecção de duplicatas e um visualizador/editor para revisão e correção antes da exportação.

## Instalação

Certifique-se de ter Python 3.11+ instalado: https://www.python.org/downloads

Clone o repositório e instale as dependências:

```bash
git clone https://github.com/yagoprssantos/organizador-dados.git
cd organizador_dados
pip install -r requirements.txt
```

## Como Usar

Interface Gráfica (GUI):

```bash
python gui.py
```

Visualizador/Editor Avançado:

```bash
python data_viewer.py
```

Linha de Comando (CLI):

```bash
python main.py
```

Use `python main.py --help` para ver opções da CLI.

## Funcionalidades

- Processamento tolerante a separadores (tabs, múltiplos espaços, pipes)
- Validação de CPF/CNPJ, e-mail e celular (algoritmos e regexs nacionais)
- Exportação incremental para Excel (não sobrescreve dados existentes)
- Detecção de duplicatas por CPF/CNPJ e e-mail
- Visualizador/Editor para corrigir, validar e remover duplicatas
- Estatísticas de completude e qualidade dos registros

## Estrutura do Projeto

```
organizador_dados/
├── src/
│   ├── parser.py          # Processamento e extração de dados do texto
│   ├── validators.py      # Funções de validação (CPF/CNPJ, e-mail, celular)
│   └── excel_exporter.py  # Exportação incremental e utilitários Excel
├── gui.py                 # Interface gráfica principal (Tkinter + ttk)
├── data_viewer.py         # Visualizador/editor avançado de registros
├── main.py                # CLI e integração das funcionalidades
├── requirements.txt       # Dependências do projeto
├── tests/                 # Testes unitários
└── README.md              # Documentação
```

## Módulos Principais

- `src/parser.py`:
  - Lê e processa texto de entrada aplicando separadores tolerantes e extraindo campos (CPF/CNPJ, nome, e-mail, celular).

- `src/validators.py`:
  - Contém validações de CPF/CNPJ, e-mail e celular, além de funções de normalização.

- `src/excel_exporter.py`:
  - Exporta dados para Excel de forma incremental, obtém estatísticas da planilha e detecta duplicatas.

- `gui.py`:
  - UI principal com entrada de texto, tabela de visualização e ações (processar, exportar, limpar, abrir visualizador).

- `data_viewer.py`:
  - Ferramenta para revisar, editar e validar registros antes da exportação; possui recursos de detecção e resolução de duplicatas.

- `main.py`:
  - CLI para processar texto, exportar para Excel e exibir estatísticas; integra os módulos do `src`.

## Testes

Execute os testes unitários com:

```bash
python -m pytest tests/
```

---
