
# PROJECT_CONFIG.md — Estrutura e Arquitetura

Este documento detalha a arquitetura, responsabilidades dos módulos, padrões de desenvolvimento e fluxo de dados do Organizador de Dados.

## Funcionalidades Principais

- Processamento inteligente de dados pessoais (CPF/CNPJ, nome, e-mail, celular)
- Suporte a múltiplos formatos de entrada (tabulação, espaços, pipes)
- Validação robusta com algoritmos oficiais brasileiros
- Exportação incremental para Excel (não sobrescreve dados existentes)
- Detecção e remoção de duplicatas por CPF/CNPJ e e-mail
- Visualizador/editor avançado com destaque de campos editáveis
- Estatísticas detalhadas de completude e duplicidade

## Estrutura de Pastas

```plaintext
organizador_dados/
├── src/                # Código fonte principal
│   ├── validators.py   # Validação e normalização de dados
│   ├── parser.py       # Parsing e extração de campos
│   └── excel_exporter.py # Exportação Excel, deduplicação, estatísticas
├── gui.py              # Interface gráfica principal (Tkinter)
├── data_viewer.py      # Visualizador/editor avançado
├── main.py             # CLI e integração
├── requirements.txt    # Dependências
├── run.py              # Script de execução
└── README.md           # Documentação
```

## Responsabilidades dos Módulos

- **src/validators.py**: Validação e normalização de CPF/CNPJ, e-mail e celular (formatos brasileiros, algoritmos oficiais)
- **src/parser.py**: Parsing de texto bruto, extração de campos, tratamento de separadores (tabs, espaços, pipes)
- **src/excel_exporter.py**: Exportação incremental para Excel, detecção e remoção de duplicatas, estatísticas, limpeza e formatação
- **gui.py**: Interface gráfica principal (Tkinter/ttk), processamento, integração, exportação, feedback visual, responsividade
- **data_viewer.py**: Visualização/edição avançada, destaque de campos editáveis, centralização, remoção de duplicatas, estatísticas visuais
- **main.py**: CLI, integração de fluxos, orquestração de módulos

## Tecnologias Utilizadas

- Python 3.11+
- Tkinter/ttk para GUI
- openpyxl para manipulação de Excel
- pytest para testes
- PEP8 e comentários explicativos em todas as funções
- Responsividade e acessibilidade na interface
- Arquitetura modular e separação de responsabilidades

## Padrões e Diretrizes

- Tipagem estática com Python typing
- Documentação completa em docstrings
- Logging estruturado e tratamento robusto de erros
- Separação de responsabilidades em módulos
- PEP8 e comentários explicativos em todas as funções
- Responsividade e acessibilidade na interface
- Arquitetura modular e separação de responsabilidades

## Configuração de Desenvolvimento

### Instalação

```bash
pip install -r requirements.txt
```

### Execução

```bash
# Execução principal
python run.py

# Execução da GUI diretamente
python gui.py

# Execução do visualizador (standalone)
python data_viewer.py
```

## Fluxo de Dados

1. **Entrada**: Usuário insere ou cola dados na interface (GUI) ou via CLI
2. **Parsing**: `parser.py` extrai e organiza campos
3. **Validação**: `validators.py` valida e normaliza cada campo
4. **Processamento**: Dados são exibidos, validados e podem ser editados
5. **Exportação**: `excel_exporter.py` exporta incrementalmente para Excel, detectando e removendo duplicatas
6. **Visualização/edição**: `data_viewer.py` permite revisão, edição, destaque de campos e limpeza dos dados
7. **Estatísticas**: Estatísticas de completude e duplicidade são exibidas conforme necessário

## Melhorias Recentes

- Exportação incremental: dados adicionados sem sobrescrever
- Visualizador/editor dedicado com validação visual
- Detecção e resolução de duplicatas por CPF/CNPJ e e-mail
- Suporte a dados sem CPF (nome + e-mail)
- Código revisado, comentado e organizado

## Melhorias Futuras Sugeridas

- Internacionalização (i18n)
- Suporte a outros formatos de exportação (CSV, PDF)
- Integração com bancos de dados
- Testes automatizados de interface
- Instalação via pacote (pip)
- Documentação multilíngue

---

**Desenvolvido com excelência para organização eficiente de dados.**
