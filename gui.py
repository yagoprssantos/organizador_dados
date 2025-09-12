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
    def add_tooltip(self, widget, text):
        # Tooltip flutuante, sempre visível ao passar o mouse
        tooltip = None
        def show_tooltip(event):
            nonlocal tooltip
            if tooltip is not None:
                return
            x = event.x_root + 10
            y = event.y_root + 10
            tooltip = tk.Toplevel(widget)
            tooltip.wm_overrideredirect(True)
            tooltip.wm_geometry(f"+{x}+{y}")
            label = tk.Label(tooltip, text=text, bg="#ffffe0", font=("Segoe UI", 9), relief="solid", borderwidth=1)
            label.pack(ipadx=6, ipady=2)
        def hide_tooltip(event):
            nonlocal tooltip
            if tooltip:
                tooltip.destroy()
                tooltip = None
        widget.bind("<Enter>", show_tooltip)
        widget.bind("<Leave>", hide_tooltip)
    """
    Interface gráfica para o Organizador de Dados.
    """
    
    def __init__(self, root):
        self.root = root
        self.root.title("Organizador de Dados")
        self.root.geometry("800x600")
        self.root.minsize(700, 500)
        self.setup_styles()
        self.dados_atuais: List[Dict[str, str]] = []
        self.arquivo_excel = "dados_organizados.xlsx"
        self.create_main_layout()
        self.center_window()
    
    def setup_styles(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('Title.TLabel', font=('Segoe UI', 18, 'bold'), foreground='#222')
        style.configure('Sub.TLabel', font=('Segoe UI', 10), foreground='#666')
        style.configure('TButton', font=('Segoe UI', 10, 'bold'), padding=6)
        style.configure('Accent.TButton', font=('Segoe UI', 10, 'bold'), foreground='#fff', background='#0078d7')
        style.map('Accent.TButton', background=[('active', '#005fa3')])

    def create_main_layout(self):
        self.root.rowconfigure(0, weight=1)
        self.root.columnconfigure(0, weight=1)
        main = ttk.Frame(self.root, padding=20)
        main.grid(row=0, column=0, sticky="nsew")
        main.rowconfigure(2, weight=1)
        main.columnconfigure(0, weight=1)
        main.columnconfigure(1, weight=1)

        # Título e instrução
        titlebar = ttk.Frame(main)
        titlebar.grid(row=0, column=0, columnspan=2, sticky="ew")
        titlebar.columnconfigure(0, weight=1)
        ttk.Label(titlebar, text="Organizador de Dados", style='Title.TLabel').grid(row=0, column=0, sticky="w", pady=(0, 2))
        btn_instr = ttk.Button(titlebar, text="Instruções", command=self.mostrar_instrucoes)
        btn_instr.grid(row=0, column=1, sticky="e", padx=(0, 2))
        self.add_tooltip(btn_instr, "Clique para ver instruções detalhadas de uso.")

        # Instrução de fluxo para leigos
        instrucao = ttk.Label(main, text="1. Cole os dados na caixa à esquerda.  2. Clique em 'Processar Dados'.  3. Exporte, visualize ou limpe conforme desejar.", style='Sub.TLabel', foreground='#005fa3')
        instrucao.grid(row=1, column=0, columnspan=2, sticky="w", pady=(0, 12))

        # Área central: Entrada e Dados Processados
        center = ttk.Frame(main)
        center.grid(row=2, column=0, columnspan=2, sticky="nsew")
        center.columnconfigure(0, weight=1)
        center.columnconfigure(1, weight=1)
        center.rowconfigure(0, weight=1)

        # Entrada de dados
        entrada_frame = ttk.Frame(center)
        entrada_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        entrada_frame.rowconfigure(1, weight=1)
        entrada_frame.columnconfigure(0, weight=1)
        ttk.Label(entrada_frame, text="Entrada de Dados").grid(row=0, column=0, sticky="w")
        self.text_input = scrolledtext.ScrolledText(
            entrada_frame, font=('Consolas', 10), wrap=tk.WORD
        )
        self.text_input.grid(row=1, column=0, sticky="nsew", pady=(2, 0))

        # Dados processados
        dados_frame = ttk.Frame(center)
        dados_frame.grid(row=0, column=1, sticky="nsew")
        dados_frame.rowconfigure(1, weight=1)
        dados_frame.columnconfigure(0, weight=1)
        ttk.Label(dados_frame, text="Dados Processados").grid(row=0, column=0, sticky="w")
        self.create_data_treeview(dados_frame)

        # Barra de ações (botões)
        actions = ttk.Frame(main)
        actions.grid(row=3, column=0, columnspan=2, sticky="ew", pady=(16, 0))
        for i in range(4):
            actions.columnconfigure(i, weight=1)

        # Botão principal destacado
        self.btn_processar = ttk.Button(actions, text="Processar Dados", command=self.processar_dados, style='Accent.TButton')
        self.btn_processar.grid(row=0, column=0, padx=(0, 16), ipadx=10, ipady=2, sticky="ew")
        self.add_tooltip(self.btn_processar, "Processa os dados colados na caixa à esquerda.")

        # Grupo de botões secundários
        self.btn_exportar = ttk.Button(actions, text="Exportar Excel", command=self.exportar_excel)
        self.btn_exportar.grid(row=0, column=1, padx=(0, 8), sticky="ew")
        self.add_tooltip(self.btn_exportar, "Exporta os dados processados para um arquivo Excel.")

        self.btn_abrir_excel = ttk.Button(actions, text="Abrir Excel", command=self.abrir_excel)
        self.btn_abrir_excel.grid(row=0, column=2, padx=(0, 8), sticky="ew")
        self.add_tooltip(self.btn_abrir_excel, "Abre o arquivo Excel gerado no programa padrão.")

        self.btn_limpar = ttk.Button(actions, text="Limpar Planilha", command=self.limpar_planilha)
        self.btn_limpar.grid(row=0, column=3, padx=(0, 8), sticky="ew")
        self.add_tooltip(self.btn_limpar, "Remove todos os dados do arquivo Excel.")

        # Estatísticas (escondidas, acessíveis por botão)
        stats_btn = ttk.Button(main, text="Ver Estatísticas", command=self.mostrar_estatisticas_planilha)
        stats_btn.grid(row=4, column=0, columnspan=2, sticky="e", pady=(14, 0))
        self.add_tooltip(stats_btn, "Mostra estatísticas detalhadas dos dados no Excel.")

    def mostrar_instrucoes(self):
        msg = (
            "Como usar o Organizador de Dados:\n\n"
            "1. Cole os dados na caixa à esquerda, no formato: CPF/CNPJ | Nome | E-mail | Celular.\n"
            "   - Os campos podem ser separados por tabulação ou múltiplos espaços.\n"
            "   - CPF/CNPJ e Nome são obrigatórios. E-mail e Celular são opcionais.\n\n"
            "2. Clique em 'Processar Dados' para ver os dados organizados à direita.\n"
            "3. Use os botões para exportar para Excel, abrir o arquivo ou limpar a planilha.\n\n"
            "Dica: Você pode apagar os dados manualmente na caixa de entrada a qualquer momento.\n"
            "Se precisar de ajuda, clique novamente neste botão."
        )
        messagebox.showinfo("Instruções de Uso", msg)
    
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
        
        # Configurar grid
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(0, weight=1)
        main_frame.columnconfigure(1, weight=1)
        main_frame.rowconfigure(2, weight=1)
        
        # Título
        title_label = ttk.Label(main_frame, text="🎯 Organizador de Dados", style='Title.TLabel')
        title_label.grid(row=0, column=0, columnspan=3, pady=(0, 20))
        

    
    def create_data_treeview(self, parent):
        columns = ('CPF/CNPJ', 'Nome', 'E-mail', 'Celular')
        tree_frame = ttk.Frame(parent)
        tree_frame.grid(row=1, column=0, sticky="nsew")
        parent.rowconfigure(1, weight=1)
        parent.columnconfigure(0, weight=1)
        self.data_tree = ttk.Treeview(tree_frame, columns=columns, show='headings')
        for col in columns:
            self.data_tree.heading(col, text=col)
            self.data_tree.column(col, width=120 if col in ('CPF/CNPJ', 'Celular') else 180, minwidth=80, stretch=True)
        vsb = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.data_tree.yview)
        self.data_tree.configure(yscrollcommand=vsb.set)
        self.data_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        tree_frame.rowconfigure(0, weight=1)
        tree_frame.columnconfigure(0, weight=1)
    
    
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
    
    # Estatísticas agora são exibidas apenas em modal, não na tela principal
    def atualizar_estatisticas(self):
        pass
    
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
