#!/usr/bin/env python3
"""
Script de inicialização do Organizador de Dados

Permite escolher entre interface gráfica e linha de comando.

Autor: Organizador de Dados
Versão: 1.0.0
"""

import sys
import os

def show_menu():
    """Mostra o menu de escolha de interface."""
    print("\n" + "="*60)
    print("🎯 ORGANIZADOR DE DADOS - ESCOLHA A INTERFACE")
    print("="*60)
    print("1. 🖥️  Interface Gráfica (Recomendado)")
    print("2. 💻 Interface de Linha de Comando")
    print("3. ❌ Sair")
    print("="*60)

def main():
    """Função principal do script de inicialização."""
    print("🎯 ORGANIZADOR DE DADOS")
    print("Versão 1.0.0")
    print("Sistema para organizar dados de texto em planilhas Excel")
    
    while True:
        try:
            show_menu()
            opcao = input("\n👉 Escolha uma opção (1-3): ").strip()
            
            if opcao == "1":
                print("\n🖥️  Iniciando Interface Gráfica...")
                try:
                    from gui import main as gui_main
                    gui_main()
                    break
                except ImportError as e:
                    print(f"❌ Erro ao carregar interface gráfica: {e}")
                    print("📝 Tentando interface de linha de comando...")
                    import main
                    main.main()
                    break
                except Exception as e:
                    print(f"❌ Erro inesperado: {e}")
                    print("📝 Tentando interface de linha de comando...")
                    import main
                    main.main()
                    break
            
            elif opcao == "2":
                print("\n💻 Iniciando Interface de Linha de Comando...")
                import main
                main.main()
                break
            
            elif opcao == "3":
                print("\n👋 Obrigado por usar o Organizador de Dados!")
                break
            
            else:
                print("❌ Opção inválida! Escolha entre 1 e 3.")
                input("\n⏸️  Pressione Enter para continuar...")
        
        except KeyboardInterrupt:
            print("\n\n👋 Programa encerrado pelo usuário.")
            break
        except Exception as e:
            print(f"\n❌ Erro inesperado: {str(e)}")
            input("⏸️  Pressione Enter para continuar...")

if __name__ == "__main__":
    main()
