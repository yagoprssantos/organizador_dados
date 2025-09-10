#!/usr/bin/env python3
"""
Interface Gráfica para o Organizador de Dados

Interface simples e intuitiva para processar dados de texto e exportar para Excel.
Desenvolvida com tkinter para máxima compatibilidade.

Autor: Organizador de Dados
Versão: 1.0.0
"""

import tkinter as tk
from tkinter import ttk, scrolledtext, messagebox, filedialog
import os
import sys
from typing import List, Dict, Optional

# Adiciona o diretório src ao path para importar os módulos
sys.path.append(os.path.join(os.path.dirname(__file__), 'src'))

from src.parser import parse_input, validar_dados_entrada
from src.excel_exporter import export_to_excel, obter_estatisticas_planilha, limpar_planilha


class OrganizadorDadosGUI:
    """
    Interface gráfica para o Organizador de Dados.
    """
    
    def __init__(self, root):
        self.root = root
        self.root.title("🎯 Organizador de Dados - Interface Gráfica")
        self.root.geometry("900x700")
        self.root.minsize(800, 600)
        
        # Configurar estilo
        self.setup_styles()
        
        # Dados atuais
        self.dados_atuais: List[Dict[str, str]] = []
        self.arquivo_excel = "dados_organizados.xlsx"
        
        # Criar interface
        self.create_widgets()
        
        # Centralizar janela
        self.center_window()
    
    def setup_styles(self):
        """Configura os estilos da interface."""
        style = ttk.Style()
        style.theme_use('clam')
        
        # Configurar cores
        style.configure('Title.TLabel', font=('Arial', 16, 'bold'), foreground='#2c3e50')
        style.configure('Header.TLabel', font=('Arial', 12, 'bold'), foreground='#34495e')
        style.configure('Info.TLabel', font=('Arial', 10), foreground='#7f8c8d')
        
        # Configurar botões
        style.configure('Action.TButton', font=('Arial', 10, 'bold'))
        style.configure('Success.TButton', font=('Arial', 10, 'bold'), foreground='#27ae60')
        style.configure('Warning.TButton', font=('Arial', 10, 'bold'), foreground='#e74c3c')
    
    def center_window(self):
        """Centraliza a janela na tela."""
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_widgets(self):
        """Cria todos os widgets da interface."""
        # Frame principal
        main_frame = ttk.Frame(self.root, padding="20")
        main_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Configurar grid
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(2, weight=1)
        
        # Título
        title_label = ttk.Label(main_frame, text="🎯 Organizador de Dados", style='Title.TLabel')
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        
        # Frame de instruções
        self.create_instructions_frame(main_frame, 1)
        
        # Frame principal de conteúdo
        self.create_main_content_frame(main_frame, 2)
        
        # Frame de estatísticas
        self.create_stats_frame(main_frame, 3)
        
        # Frame de botões
        self.create_buttons_frame(main_frame, 4)
    
    def create_instructions_frame(self, parent, row):
        """Cria o frame de instruções."""
        instructions_frame = ttk.LabelFrame(parent, text="📋 Instruções", padding="10")
        instructions_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        instructions_text = (
            "Cole os dados no formato: CPF/CNPJ | Nome | E-mail | Celular\n"
            "• Dados separados por tabulação ou múltiplos espaços\n"
            "• CPF/CNPJ e Nome são obrigatórios\n"
            "• E-mail e Celular são opcionais"
        )
        
        instructions_label = ttk.Label(instructions_frame, text=instructions_text, style='Info.TLabel')
        instructions_label.grid(row=0, column=0, sticky=(tk.W, tk.E))
    
    def create_main_content_frame(self, parent, row):
        """Cria o frame principal de conteúdo."""
        content_frame = ttk.Frame(parent)
        content_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), pady=(0, 10))
        content_frame.columnconfigure(0, weight=1)
        content_frame.rowconfigure(0, weight=1)
        
        # Frame da esquerda - Entrada de dados
        left_frame = ttk.LabelFrame(content_frame, text="📝 Entrada de Dados", padding="10")
        left_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(0, 5))
        left_frame.columnconfigure(0, weight=1)
        left_frame.rowconfigure(0, weight=1)
        
        # Área de texto para entrada
        self.text_input = scrolledtext.ScrolledText(
            left_frame, 
            height=15, 
            width=50,
            font=('Consolas', 10),
            wrap=tk.WORD
        )
        self.text_input.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        
        # Frame da direita - Dados processados
        right_frame = ttk.LabelFrame(content_frame, text="📊 Dados Processados", padding="10")
        right_frame.grid(row=0, column=1, sticky=(tk.W, tk.E, tk.N, tk.S), padx=(5, 0))
        right_frame.columnconfigure(0, weight=1)
        right_frame.rowconfigure(0, weight=1)
        
        # Treeview para mostrar dados processados
        self.create_data_treeview(right_frame)
    
    def create_data_treeview(self, parent):
        """Cria a treeview para mostrar os dados processados."""
        # Frame para a treeview
        tree_frame = ttk.Frame(parent)
        tree_frame.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        tree_frame.columnconfigure(0, weight=1)
        tree_frame.rowconfigure(0, weight=1)
        
        # Definir colunas
        columns = ('CPF/CNPJ', 'Nome', 'E-mail', 'Celular')
        
        # Criar treeview
        self.data_tree = ttk.Treeview(tree_frame, columns=columns, show='headings', height=15)
        
        # Configurar colunas
        self.data_tree.heading('CPF/CNPJ', text='CPF/CNPJ')
        self.data_tree.heading('Nome', text='Nome')
        self.data_tree.heading('E-mail', text='E-mail')
        self.data_tree.heading('Celular', text='Celular')
        
        # Configurar larguras das colunas
        self.data_tree.column('CPF/CNPJ', width=120, minwidth=100)
        self.data_tree.column('Nome', width=200, minwidth=150)
        self.data_tree.column('E-mail', width=200, minwidth=150)
        self.data_tree.column('Celular', width=120, minwidth=100)
        
        # Scrollbar para a treeview
        tree_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.data_tree.yview)
        self.data_tree.configure(yscrollcommand=tree_scrollbar.set)
        
        # Grid
        self.data_tree.grid(row=0, column=0, sticky=(tk.W, tk.E, tk.N, tk.S))
        tree_scrollbar.grid(row=0, column=1, sticky=(tk.N, tk.S))
    
    def create_stats_frame(self, parent, row):
        """Cria o frame de estatísticas."""
        stats_frame = ttk.LabelFrame(parent, text="📈 Estatísticas", padding="10")
        stats_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Frame para as estatísticas
        stats_content = ttk.Frame(stats_frame)
        stats_content.grid(row=0, column=0, sticky=(tk.W, tk.E))
        
        # Labels de estatísticas
        self.stats_labels = {}
        stats_info = [
            ('total', 'Total de registros:'),
            ('email', 'Com e-mail:'),
            ('celular', 'Com celular:'),
            ('completos', 'Completos:'),
            ('incompletos', 'Incompletos:')
        ]
        
        for i, (key, text) in enumerate(stats_info):
            label = ttk.Label(stats_content, text=text, style='Info.TLabel')
            label.grid(row=0, column=i*2, padx=(0, 5), sticky=tk.W)
            
            value_label = ttk.Label(stats_content, text='0', style='Header.TLabel')
            value_label.grid(row=0, column=i*2+1, padx=(0, 20), sticky=tk.W)
            self.stats_labels[key] = value_label
    
    def create_buttons_frame(self, parent, row):
        """Cria o frame de botões."""
        buttons_frame = ttk.Frame(parent)
        buttons_frame.grid(row=row, column=0, columnspan=3, sticky=(tk.W, tk.E), pady=(0, 10))
        
        # Botões
        self.btn_processar = ttk.Button(
            buttons_frame, 
            text="🔄 Processar Dados", 
            command=self.processar_dados,
            style='Action.TButton'
        )
        self.btn_processar.grid(row=0, column=0, padx=(0, 10))
        
        self.btn_exportar = ttk.Button(
            buttons_frame, 
            text="📊 Exportar Excel", 
            command=self.exportar_excel,
            style='Success.TButton'
        )
        self.btn_exportar.grid(row=0, column=1, padx=(0, 10))
        
        self.btn_limpar = ttk.Button(
            buttons_frame, 
            text="🧹 Limpar Planilha", 
            command=self.limpar_planilha,
            style='Warning.TButton'
        )
        self.btn_limpar.grid(row=0, column=2, padx=(0, 10))
        
        self.btn_limpar_dados = ttk.Button(
            buttons_frame, 
            text="🗑️ Limpar Dados", 
            command=self.limpar_dados_atuais,
            style='Warning.TButton'
        )
        self.btn_limpar_dados.grid(row=0, column=3, padx=(0, 10))
        
        self.btn_abrir_excel = ttk.Button(
            buttons_frame, 
            text="📁 Abrir Excel", 
            command=self.abrir_excel,
            style='Action.TButton'
        )
        self.btn_abrir_excel.grid(row=0, column=4)
    
    def processar_dados(self):
        """Processa os dados inseridos na caixa de texto."""
        try:
            texto = self.text_input.get("1.0", tk.END).strip()
            
            if not texto:
                messagebox.showwarning("Aviso", "Por favor, insira alguns dados para processar.")
                return
            
            # Processar dados
            self.dados_atuais = parse_input(texto)
            
            if not self.dados_atuais:
                messagebox.showwarning("Aviso", "Nenhum dado válido encontrado no texto inserido.")
                return
            
            # Atualizar interface
            self.atualizar_treeview()
            self.atualizar_estatisticas()
            
            messagebox.showinfo("Sucesso", f"{len(self.dados_atuais)} registros processados com sucesso!")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao processar dados: {str(e)}")
    
    def atualizar_treeview(self):
        """Atualiza a treeview com os dados processados."""
        # Limpar dados existentes
        for item in self.data_tree.get_children():
            self.data_tree.delete(item)
        
        # Adicionar novos dados
        for dados in self.dados_atuais:
            self.data_tree.insert('', 'end', values=(
                dados.get('cpf_cnpj', ''),
                dados.get('nome', ''),
                dados.get('email', ''),
                dados.get('celular', '')
            ))
    
    def atualizar_estatisticas(self):
        """Atualiza as estatísticas exibidas."""
        if not self.dados_atuais:
            for label in self.stats_labels.values():
                label.config(text='0')
            return
        
        stats = validar_dados_entrada(self.dados_atuais)
        
        self.stats_labels['total'].config(text=str(stats['total_linhas']))
        self.stats_labels['email'].config(text=str(stats['linhas_com_email']))
        self.stats_labels['celular'].config(text=str(stats['linhas_com_celular']))
        self.stats_labels['completos'].config(text=str(stats['linhas_completas']))
        self.stats_labels['incompletos'].config(text=str(stats['linhas_incompletas']))
    
    def exportar_excel(self):
        """Exporta os dados para Excel."""
        try:
            if not self.dados_atuais:
                messagebox.showwarning("Aviso", "Nenhum dado para exportar. Processe alguns dados primeiro.")
                return
            
            # Exportar dados
            sucesso = export_to_excel(self.dados_atuais, self.arquivo_excel, append=True)
            
            if sucesso:
                messagebox.showinfo("Sucesso", f"Dados exportados com sucesso para '{self.arquivo_excel}'!")
                self.mostrar_estatisticas_planilha()
            else:
                messagebox.showerror("Erro", "Erro ao exportar dados para Excel.")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar: {str(e)}")
    
    def mostrar_estatisticas_planilha(self):
        """Mostra estatísticas da planilha Excel."""
        try:
            stats = obter_estatisticas_planilha(self.arquivo_excel)
            if stats:
                stats_text = (
                    f"📊 Estatísticas da planilha '{self.arquivo_excel}':\n\n"
                    f"• Total de registros: {stats['total_linhas']}\n"
                    f"• Com e-mail: {stats['linhas_com_email']}\n"
                    f"• Com celular: {stats['linhas_com_celular']}\n"
                    f"• Completos: {stats['linhas_completas']}\n"
                    f"• Incompletos: {stats['linhas_incompletas']}"
                )
                messagebox.showinfo("Estatísticas da Planilha", stats_text)
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao obter estatísticas: {str(e)}")
    
    def limpar_planilha(self):
        """Limpa todos os dados da planilha Excel."""
        try:
            resposta = messagebox.askyesno(
                "Confirmar Limpeza", 
                "Tem certeza que deseja limpar todos os dados da planilha?\n\nEsta ação não pode ser desfeita."
            )
            
            if resposta:
                sucesso = limpar_planilha(self.arquivo_excel)
                
                if sucesso:
                    messagebox.showinfo("Sucesso", "Planilha limpa com sucesso!")
                else:
                    messagebox.showerror("Erro", "Erro ao limpar planilha.")
                    
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao limpar planilha: {str(e)}")
    
    def limpar_dados_atuais(self):
        """Limpa os dados atuais da interface."""
        try:
            resposta = messagebox.askyesno(
                "Confirmar Limpeza", 
                "Tem certeza que deseja limpar os dados atuais da interface?"
            )
            
            if resposta:
                self.dados_atuais = []
                self.text_input.delete("1.0", tk.END)
                self.atualizar_treeview()
                self.atualizar_estatisticas()
                messagebox.showinfo("Sucesso", "Dados limpos com sucesso!")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao limpar dados: {str(e)}")
    
    def abrir_excel(self):
        """Abre o arquivo Excel no aplicativo padrão."""
        try:
            if os.path.exists(self.arquivo_excel):
                os.startfile(self.arquivo_excel)
            else:
                messagebox.showwarning("Aviso", f"Arquivo '{self.arquivo_excel}' não encontrado.")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao abrir Excel: {str(e)}")


def main():
    """Função principal para executar a interface gráfica."""
    root = tk.Tk()
    app = OrganizadorDadosGUI(root)
    
    # Configurar fechamento da janela
    def on_closing():
        root.quit()
        root.destroy()
    
    root.protocol("WM_DELETE_WINDOW", on_closing)
    
    # Executar interface
    root.mainloop()


if __name__ == "__main__":
    main()
