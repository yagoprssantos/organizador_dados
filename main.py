#!/usr/bin/env python3
"""
Organizador de Dados - Programa Principal (Versão 2.0)

Sistema avançado de organização de dados pessoais com interface gráfica moderna,
processamento inteligente, detecção de duplicatas e exportação incremental para Excel.

Principais funcionalidades da v2.0:
    - ✅ Exportação incremental (não sobrescreve dados existentes)
    - ✅ Visualizador/editor de dados avançado
    - ✅ Detecção automática de duplicatas
    - ✅ Suporte a dados sem CPF (nome + e-mail)
    - ✅ Código profissional com documentação completa

Este módulo fornece tanto uma interface de linha de comando quanto a integração
com a interface gráfica principal.

Uso:
    python main.py              # Inicia interface gráfica
    python main.py --cli        # Modo linha de comando
    python main.py --help       # Mostra ajuda

Autor: Organizador de Dados
Versão: 2.0.0
Data: 2024
Licença: MIT
"""

import os
import sys
import argparse
import logging
from typing import List, Dict, Optional

# Configuração de logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(name)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler('organizador_dados.log'),
        logging.StreamHandler()
    ]
)

logger = logging.getLogger(__name__)

# Adiciona o diretório src ao path para importar os módulos
sys.path.append(os.path.join(os.path.dirname(__file__), 'src'))

try:
    from src.parser import parse_input, validar_dados_entrada
    from src.excel_exporter import export_to_excel, criar_planilha_vazia, obter_estatisticas_planilha, limpar_planilha
    from src.excel_exporter import exportar_apenas_novos_dados, detectar_duplicatas
except ImportError as e:
    logger.error(f"Erro ao importar módulos: {e}")
    sys.exit(1)


class OrganizadorDados:
    """
    Classe principal para organizar dados de texto em planilhas Excel.
    """
    
    def __init__(self, arquivo_excel: str = "dados_organizados.xlsx"):
        """
        Inicializa o organizador de dados.
        
        Args:
            arquivo_excel (str): Nome do arquivo Excel de saída
        """
        self.arquivo_excel = arquivo_excel
        self.dados_atuais: List[Dict[str, str]] = []
    
    def processar_texto(self, texto: str) -> bool:
        """
        Processa o texto de entrada e extrai os dados estruturados.
        
        Args:
            texto (str): Texto bruto contendo os dados
            
        Returns:
            bool: True se o processamento foi bem-sucedido
        """
        try:
            if not texto or not texto.strip():
                print("❌ Texto de entrada vazio!")
                return False
            
            print("🔄 Processando texto...")
            self.dados_atuais = parse_input(texto)
            
            if not self.dados_atuais:
                print("❌ Nenhum dado válido encontrado no texto!")
                return False
            
            # Mostra estatísticas
            stats = validar_dados_entrada(self.dados_atuais)
            self._mostrar_estatisticas(stats)
            
            print(f"✅ {len(self.dados_atuais)} registros processados com sucesso!")
            return True
            
        except Exception as e:
            print(f"❌ Erro ao processar texto: {str(e)}")
            return False
    
    def exportar_excel(self, adicionar: bool = True) -> bool:
        """
        Exporta os dados processados para Excel.
        
        Args:
            adicionar (bool): Se True, adiciona aos dados existentes
            
        Returns:
            bool: True se a exportação foi bem-sucedida
        """
        try:
            if not self.dados_atuais:
                print("❌ Nenhum dado para exportar! Processe um texto primeiro.")
                return False
            
            print("📊 Exportando para Excel...")
            sucesso = export_to_excel(self.dados_atuais, self.arquivo_excel, append=adicionar)
            
            if sucesso:
                print(f"✅ Dados exportados com sucesso para '{self.arquivo_excel}'!")
                self._mostrar_estatisticas_planilha()
            else:
                print("❌ Erro ao exportar para Excel!")
            
            return sucesso
            
        except Exception as e:
            print(f"❌ Erro ao exportar: {str(e)}")
            return False
    
    def limpar_planilha(self) -> bool:
        """
        Limpa todos os dados da planilha, mantendo apenas os cabeçalhos.
        
        Returns:
            bool: True se a limpeza foi bem-sucedida
        """
        try:
            print("🧹 Limpando planilha...")
            sucesso = limpar_planilha(self.arquivo_excel)
            
            if sucesso:
                print("✅ Planilha limpa com sucesso!")
            else:
                print("❌ Erro ao limpar planilha!")
            
            return sucesso
            
        except Exception as e:
            print(f"❌ Erro ao limpar planilha: {str(e)}")
            return False
    
    def _mostrar_estatisticas(self, stats: Dict[str, int]) -> None:
        """
        Mostra estatísticas dos dados processados.
        
        Args:
            stats (Dict[str, int]): Estatísticas dos dados
        """
        print("\n📈 Estatísticas dos dados processados:")
        print(f"   • Total de registros: {stats['total_linhas']}")
        print(f"   • Com e-mail: {stats['linhas_com_email']}")
        print(f"   • Com celular: {stats['linhas_com_celular']}")
        print(f"   • Completos (e-mail + celular): {stats['linhas_completas']}")
        print(f"   • Incompletos: {stats['linhas_incompletas']}")
        print()
    
    def _mostrar_estatisticas_planilha(self) -> None:
        """
        Mostra estatísticas da planilha Excel.
        """
        stats = obter_estatisticas_planilha(self.arquivo_excel)
        if stats:
            print(f"\n📊 Estatísticas da planilha '{self.arquivo_excel}':")
            print(f"   • Total de registros: {stats['total_linhas']}")
            print(f"   • Com e-mail: {stats['linhas_com_email']}")
            print(f"   • Com celular: {stats['linhas_com_celular']}")
            print(f"   • Completos: {stats['linhas_completas']}")
            print(f"   • Incompletos: {stats['linhas_incompletas']}")
            print()


def mostrar_menu():
    """
    Mostra o menu principal do programa.
    """
    print("\n" + "="*60)
    print("🎯 ORGANIZADOR DE DADOS - MENU PRINCIPAL")
    print("="*60)
    print("1. 📝 Processar texto e exportar para Excel")
    print("2. 📊 Apenas exportar dados atuais para Excel")
    print("3. 🧹 Limpar planilha (manter apenas cabeçalhos)")
    print("4. 📈 Ver estatísticas da planilha atual")
    print("5. ❌ Sair")
    print("="*60)


def obter_texto_entrada() -> str:
    """
    Obtém o texto de entrada do usuário.
    
    Returns:
        str: Texto inserido pelo usuário
    """
    print("\n📝 Cole o texto com os dados abaixo (pressione Enter duas vezes para finalizar):")
    print("   Formato esperado: CPF/CNPJ | Nome | E-mail | Celular")
    print("   (separados por tabulação ou múltiplos espaços)")
    print("-" * 60)
    
    linhas = []
    linha_vazia_count = 0
    
    while True:
        try:
            linha = input()
            if linha.strip() == "":
                linha_vazia_count += 1
                if linha_vazia_count >= 2:
                    break
            else:
                linha_vazia_count = 0
                linhas.append(linha)
        except KeyboardInterrupt:
            print("\n\n❌ Operação cancelada pelo usuário.")
            return ""
        except EOFError:
            break
    
    return '\n'.join(linhas)


def main():
    """
    Função principal do programa.
    """
    print("🎯 ORGANIZADOR DE DADOS")
    print("Versão 1.0.0")
    print("Ferramenta para organizar dados de texto em planilhas Excel")
    print("\n📋 Suporta:")
    print("   • CPF/CNPJ (com ou sem formatação)")
    print("   • Nomes (com acentos e espaços)")
    print("   • E-mails (formato padrão)")
    print("   • Celulares brasileiros (vários formatos)")
    
    # Verificar se deve usar interface gráfica
    if len(sys.argv) > 1 and sys.argv[1] == '--gui':
        try:
            from gui import main as gui_main
            gui_main()
            return
        except ImportError as e:
            print(f"❌ Erro ao carregar interface gráfica: {e}")
            print("📝 Continuando com interface de linha de comando...")
    
    organizador = OrganizadorDados()
    
    while True:
        try:
            mostrar_menu()
            opcao = input("\n👉 Escolha uma opção (1-5): ").strip()
            
            if opcao == "1":
                texto = obter_texto_entrada()
                if texto:
                    if organizador.processar_texto(texto):
                        organizador.exportar_excel(adicionar=True)
            
            elif opcao == "2":
                if organizador.dados_atuais:
                    organizador.exportar_excel(adicionar=True)
                else:
                    print("❌ Nenhum dado processado! Use a opção 1 primeiro.")
            
            elif opcao == "3":
                confirmacao = input("⚠️  Tem certeza que deseja limpar a planilha? (s/N): ").strip().lower()
                if confirmacao in ['s', 'sim', 'y', 'yes']:
                    organizador.limpar_planilha()
                else:
                    print("❌ Operação cancelada.")
            
            elif opcao == "4":
                organizador._mostrar_estatisticas_planilha()
            
            elif opcao == "5":
                print("\n👋 Obrigado por usar o Organizador de Dados!")
                print("📁 Arquivo Excel salvo em: dados_organizados.xlsx")
                break
            
            else:
                print("❌ Opção inválida! Escolha entre 1 e 5.")
            
            input("\n⏸️  Pressione Enter para continuar...")
            
        except KeyboardInterrupt:
            print("\n\n👋 Programa encerrado pelo usuário.")
            break
        except Exception as e:
            print(f"\n❌ Erro inesperado: {str(e)}")
            input("⏸️  Pressione Enter para continuar...")


if __name__ == "__main__":
    main()
