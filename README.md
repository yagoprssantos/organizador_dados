
# Organizador de Dados

**Organize, valide e exporte dados pessoais para Excel de forma profissional, incremental e segura.**

Interface moderna • Validação robusta • Exportação incremental • Visualização avançada

## Sobre o Projeto

O Organizador de Dados é uma aplicação Python desktop para processar, validar e organizar dados pessoais (CPF/CNPJ, nome, e-mail, celular) de forma incremental e profissional. Possui interface gráfica inspirada no Windows 11, exportação incremental para Excel, detecção de duplicatas e visualizador/editor avançado.

## Principais Funcionalidades

- **Processamento inteligente**: Aceita dados com separadores variados (tabs, espaços, pipes)
- **Validação robusta**: CPF/CNPJ, e-mails e celulares brasileiros com algoritmos oficiais
- **Exportação incremental**: Dados são adicionados à planilha sem sobrescrever
- **Detecção de duplicatas**: Por CPF/CNPJ e e-mail, com resolução interativa
- **Visualizador/editor avançado**: Edição, validação visual e remoção de duplicatas
- **Estatísticas detalhadas**: Relatórios de completude e qualidade
- **Interface moderna**: Inspirada no Windows 11, responsiva e acessível

## Instalação e Execução

### Pré-requisitos

- Python 3.11 ou superior
- pip (gerenciador de pacotes do Python)

### Instalação

```bash
# Clone o repositório
git clone <url-do-repositorio>
cd organizador_dados

# Instale as dependências
pip install -r requirements.txt
```

## Como Usar

### Interface Gráfica (GUI)

```bash
python gui.py
```

### Visualizador/Editor Avançado

```bash
python data_viewer.py
```

### Linha de Comando (CLI)

```bash
python main.py
```

### Principais Recursos da Interface Gráfica

- **Entrada de Dados**: Cole ou digite dados na caixa de texto
- **Tabela Visual**: Veja os dados processados em tempo real
- **Estatísticas Dinâmicas**: Acompanhe a qualidade dos dados
- **Botões de Ação**:
  - Processar Dados: Adiciona dados à tabela
  - Exportar Excel: Salva tudo em uma planilha
  - Limpar Planilha: Remove todos os dados do Excel
  - Limpar Dados: Limpa apenas a interface
  - Abrir Excel: Abre a planilha gerada

### CLI (Linha de Comando)

Permite processar, exportar, limpar e obter estatísticas dos dados via terminal.
Veja `python main.py --help` para opções.

### Formato de Entrada Aceito

Cole os dados no formato:

```text
123.456.789-09 João Silva joao@email.com (11) 99999-9999
987.654.321-00 Maria Oliveira maria@email.com (21) 88888-8888
```

**Separadores:** Tabulação, múltiplos espaços ou pipes

**Campos:** CPF/CNPJ, Nome, E-mail (opcional), Celular (opcional)

### Saída

Gera o arquivo `dados_organizados.xlsx` com colunas:

| CPF/CNPJ     | Nome           | E-mail           | Celular         |
|--------------|----------------|------------------|-----------------|
| 12345678909  | João Silva     | [joao@email.com](mailto:joao@email.com)   | (11) 99999-9999 |
| 98765432100  | Maria Oliveira | [maria@email.com](mailto:maria@email.com)  | (21) 88888-8888 |

## Arquitetura do Projeto

```text
organizador_dados/
├── src/                # Código fonte principal
│   ├── validators.py   # Validação de dados
│   ├── parser.py       # Processamento de texto
│   └── excel_exporter.py # Exportação Excel
├── gui.py              # Interface gráfica principal
├── data_viewer.py      # Visualizador/editor avançado
├── main.py             # CLI e integração
├── requirements.txt    # Dependências
└── README.md           # Documentação
```

## Validações Implementadas

**CPF/CNPJ:** Dígitos verificadores, formatos flexíveis, rejeição de sequências inválidas
**E-mail:** Regex robusto, formato padrão
**Celular:** Suporte a formatos nacionais, validação de DDD e dígito 9

## Testes

Execute os testes unitários:

```bash
python -m pytest tests/
```

## Funcionalidades Avançadas

- Adição incremental de dados
- Detecção e remoção de duplicatas
- Formatação profissional de planilhas
- Estatísticas detalhadas e relatórios
- Sistema robusto e tolerante a falhas

## Aviso Legal

Este é um sistema proprietário e autoral. O código é de propriedade exclusiva do desenvolvedor e não pode ser copiado, modificado ou distribuído sem autorização expressa.

## Suporte

Para dúvidas ou suporte técnico, entre em contato com o desenvolvedor.

---

**Desenvolvido com excelência para organização eficiente de dados.**
