# 🎯 Organizador de Dados

**Sistema proprietário para organização e estruturação de dados de texto em planilhas Excel.**

## 📋 Sobre

Este é um sistema desenvolvido para processar dados de texto bruto e organizá-los em planilhas Excel de forma estruturada e profissional. O sistema foi projetado para ser robusto, confiável e fácil de usar.

## ✨ Características Principais

- **Processamento Inteligente**: Processa dados não padronizados com alta precisão
- **Validação Robusta**: Valida CPF/CNPJ, e-mails e celulares brasileiros
- **Exportação Profissional**: Gera planilhas Excel com formatação profissional
- **Interface Intuitiva**: Menu interativo e amigável
- **Tolerância a Erros**: Funciona mesmo com dados incompletos ou mal formatados
- **Arquitetura Modular**: Código bem estruturado e documentado

## 🚀 Instalação e Uso

### Pré-requisitos

- Python 3.7 ou superior
- pip (gerenciador de pacotes do Python)

### Instalação

```bash
# Clone o repositório
git clone <url-do-repositorio>
cd organizador_dados

# Instale as dependências
pip install -r requirements.txt

# Execute o programa (escolha a interface)
python run.py
```

### Interfaces Disponíveis

#### 🖥️ Interface Gráfica (Instalação / Execução)

```bash
python gui.py
# ou
python main.py --gui
```

#### 💻 Interface de Linha de Comando (CLI)

```bash
python main.py
```

## 📖 Como Usar

### 🖥️ Uso da Interface Gráfica

A interface gráfica oferece uma experiência visual intuitiva com:

- **Área de Entrada**: Cole os dados diretamente na caixa de texto
- **Visualização em Tempo Real**: Veja os dados processados em uma tabela organizada
- **Estatísticas Dinâmicas**: Acompanhe estatísticas em tempo real
- **Botões de Ação**:
  - 🔄 **Processar Dados** - Processa o texto inserido
  - 📊 **Exportar Excel** - Exporta dados para planilha
  - 🧹 **Limpar Planilha** - Remove todos os dados da planilha
  - 🗑️ **Limpar Dados** - Limpa dados atuais da interface
  - 📁 **Abrir Excel** - Abre a planilha no Excel

### 💻 Uso da Interface de Linha de Comando

O sistema oferece as seguintes funcionalidades:

1. **Processar texto e exportar para Excel** - Processa dados e exporta
2. **Apenas exportar dados atuais** - Exporta dados já processados
3. **Limpar planilha** - Remove todos os dados, mantendo cabeçalhos
4. **Ver estatísticas** - Mostra estatísticas da planilha atual
5. **Sair** - Encerra o programa

### Formato de Entrada

Cole o texto com os dados no seguinte formato:

```text
123.456.789-09 João Silva Santos joao.silva@email.com (11) 99999-9999
987.654.321-00 Maria Oliveira Costa maria.oliveira@email.com (21) 88888-8888
111.222.333-44 Pedro Santos Lima pedro.santos@email.com (31) 77777-7777
```

**Especificações:**

- Dados separados por **tabulação** ou **múltiplos espaços**
- **CPF/CNPJ** sempre presente (com ou sem formatação)
- **Nome** sempre presente (suporta acentos e espaços)
- **E-mail** opcional (formato padrão)
- **Celular** opcional (formatos brasileiros)

### Saída

O sistema gera um arquivo Excel (`dados_organizados.xlsx`) com formatação profissional:

| CPF/CNPJ | Nome | E-mail | Celular |
|----------|------|--------|---------|
| 12345678909 | João Silva Santos | <joao.silva@email.com> | (11) 99999-9999 |
| 98765432100 | Maria Oliveira Costa | <maria.oliveira@email.com> | (21) 88888-8888 |

## 🔧 Arquitetura do Sistema

```text
organizador_dados/
├── src/                    # Código fonte
│   ├── validators.py      # Validação de dados
│   ├── parser.py          # Processamento de texto
│   └── excel_exporter.py  # Exportação para Excel
├── tests/                  # Testes unitários
├── main.py                # Programa principal
├── requirements.txt       # Dependências
└── README.md             # Documentação
```

## 🛡️ Validações Implementadas

### CPF/CNPJ

- Validação de dígitos verificadores
- Verificação de sequências inválidas
- Suporte a formatos com e sem pontuação

### E-mail

- Validação por regex robusto
- Verificação de formato válido

### Celular Brasileiro

- Suporte a múltiplos formatos:
  - `(61) 99999-9999`
  - `61999999999`
  - `+55 61 99999-9999`
  - `61 99999-9999`
- Validação de DDD brasileiro
- Verificação de dígito 9 para celular

## 🧪 Testes

Para executar os testes unitários:

```bash
python -m pytest tests/
```

## 📊 Funcionalidades Avançadas

- **Adição Incremental**: Dados são adicionados à planilha existente
- **Limpeza Automática**: Remove dados duplicados e normaliza formatos
- **Formatação Profissional**: Cabeçalhos coloridos, colunas ajustadas
- **Estatísticas Detalhadas**: Relatórios completos de processamento
- **Tratamento de Erros**: Sistema robusto e tolerante a falhas

## ⚠️ Aviso Legal

**Este é um sistema proprietário e autoral. O código é de propriedade exclusiva do desenvolvedor e não pode ser copiado, modificado ou distribuído sem autorização expressa.**

## 📞 Suporte

Para dúvidas ou suporte técnico, entre em contato através dos canais oficiais.

---

**Desenvolvido com excelência técnica para organizar dados de forma eficiente e confiável.**
