#!/usr/bin/env python3
"""
Organizador de Dados - Interface Gráfica
========================================

Aplicação desktop para organizar, validar e exportar dados tabulares (CPF/CNPJ, Nome, E-mail, Celular) de forma incremental e profissional.

Principais recursos:
- Processamento incremental de dados (acumula sem sobrescrever)
- Detecção robusta de duplicatas (CPF/CNPJ e E-mail)
- Exportação para Excel com estatísticas
- Visualização e edição avançada dos dados
- Interface moderna inspirada no Windows 11 (Tkinter + ttk)

Desenvolvido por: yagoprssantos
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
        """
        Adiciona um tooltip flutuante ao widget, exibido ao passar o mouse.
        """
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
    
    def __init__(self, root):
        """
        Inicializa a interface principal do Organizador de Dados.
        """
        self.root = root
        self.root.title("Organizador de Dados")
        self.root.geometry("1000x750")
        self.root.minsize(900, 650)
        self.root.configure(bg='#faf9f8')  # Cor de fundo Windows 11
        self.setup_styles()

        # Dados em memória (incremental)
        self.dados_sessao_atual: List[Dict[str, str]] = []  # Dados processados na sessão atual
        self.todos_dados_acumulados: List[Dict[str, str]] = []  # Todos os dados acumulados
        self.total_processados_historico: int = 0  # Contador total histórico

        self.arquivo_excel = "dados_organizados.xlsx"
        self.create_main_layout()
        self.center_window()

        # Inicializar contadores
        self.atualizar_contadores()
    
    def setup_styles(self):
        """
        Configura estilos visuais modernos (Windows 11): cores, botões, tabelas e fontes.
        """
        style = ttk.Style()
        style.theme_use('clam')

        PRIMARY_BLUE = '#2563eb'  
        HOVER_BLUE = '#1e40af'   
        ACCENT_GRAY = '#e5e7eb'  
        BORDER_GRAY = '#d1d5db'  
        TEXT_PRIMARY = '#111111' 
        TEXT_SECONDARY = '#444444'
        BG_WHITE = '#ffffff'
        BG_WINDOW = '#ffffff'    
        BUTTON_ACCENT = PRIMARY_BLUE
        BUTTON_ACCENT_HOVER = HOVER_BLUE
        TABLE_ROW_ALT = '#f9fafb' 

        # Fundo principal da janela
        self.root.configure(bg=BG_WINDOW)

        # Títulos e textos
        style.configure('Title.TLabel', font=('Segoe UI Variable', 22, 'normal'), foreground=TEXT_PRIMARY, background=BG_WINDOW)
        style.configure('Section.TLabel', font=('Segoe UI', 12, 'bold'), foreground=TEXT_PRIMARY, background=BG_WINDOW)
        style.configure('Sub.TLabel', font=('Segoe UI', 11), foreground=TEXT_SECONDARY, background=BG_WINDOW)


        # Botões comuns: texto preto, fundo cinza suave, borda sólida preta, hover cinza médio
        BUTTON_BG_NORMAL = '#eceef0'   # Cinza claro, levemente mais claro
        BUTTON_BG_HOVER = '#e0e3e8'    # Cinza médio para hover
        BUTTON_BG_PRESSED = '#c7e0fa'  # Azul claro ao pressionar
        BUTTON_BORDER_BLACK = '#000000'  # Borda preta sempre
        style.configure('TButton',
            font=('Segoe UI', 10),
            padding=(12, 8),
            borderwidth=2,
            relief='solid',
            background=BUTTON_BG_NORMAL,
            foreground=TEXT_PRIMARY,
            bordercolor=BUTTON_BORDER_BLACK)
        style.map('TButton',
            background=[('active', BUTTON_BG_HOVER), ('pressed', BUTTON_BG_PRESSED), ('!active', BUTTON_BG_NORMAL)],
            foreground=[('active', PRIMARY_BLUE), ('pressed', PRIMARY_BLUE), ('!active', TEXT_PRIMARY)],
            bordercolor=[('active', BUTTON_BORDER_BLACK), ('pressed', BUTTON_BORDER_BLACK), ('!active', BUTTON_BORDER_BLACK)])

        # Botão principal: azul, texto branco, borda azul escuro
        style.configure('Accent.TButton',
                font=('Segoe UI', 10, 'bold'),
                foreground='#fff',
                background=BUTTON_ACCENT,
                borderwidth=1,
                relief='flat',
                padding=(16, 10),
                bordercolor=BUTTON_ACCENT_HOVER)
        style.map('Accent.TButton',
            background=[('active', BUTTON_ACCENT_HOVER), ('pressed', '#174ea6'), ('!active', BUTTON_ACCENT)],
            foreground=[('active', '#fff'), ('pressed', '#fff'), ('!active', '#fff')],
            bordercolor=[('active', BUTTON_ACCENT_HOVER), ('!active', BUTTON_ACCENT_HOVER)])

        # Frames/cards: branco, borda cinza clara
        style.configure('Card.TFrame', background=BG_WHITE, borderwidth=1, relief='solid', bordercolor=BORDER_GRAY)

        # Treeview (dados): linhas alternadas, cabeçalho azul, texto preto
        FIELD_EDITABLE_BG = '#f8f9fa'  # Fundo ligeiramente diferente para campos editáveis
        style.configure('Treeview',
                background=FIELD_EDITABLE_BG,
                fieldbackground=FIELD_EDITABLE_BG,
                foreground=TEXT_PRIMARY,
                borderwidth=0,
                font=('Segoe UI', 10),
                rowheight=28)
        style.configure('Treeview.Heading',
                font=('Segoe UI', 10, 'bold'),
                background=BG_WINDOW,
                foreground=PRIMARY_BLUE,
                borderwidth=0)
        style.map('Treeview.Heading',
            background=[('active', ACCENT_GRAY), ('!active', BG_WINDOW)])

        # Linhas alternadas para Treeview
        style.configure('OddRow.Treeview', background=FIELD_EDITABLE_BG)
        style.configure('EvenRow.Treeview', background=TABLE_ROW_ALT)


        # Remover contorno de foco pontilhado dos botões e usar borda sólida simples
        style.layout('TButton', [
            ('Button.padding', {'children': [
                ('Button.label', {'sticky': 'nswe'})
            ], 'sticky': 'nswe'})
        ])
        style.layout('Accent.TButton', [
            ('Button.padding', {'children': [
                ('Button.label', {'sticky': 'nswe'})
            ], 'sticky': 'nswe'})
        ])

        # Corrigir fundo dos widgets ttk
        style.configure('.', background=BG_WINDOW)

    def create_main_layout(self):
        """
        Monta o layout principal da interface: cabeçalho, entrada, tabela, ações e status.
        """
        self.root.rowconfigure(0, weight=1)
        self.root.columnconfigure(0, weight=1)
        
        # Container principal com padding Windows 11
        main = ttk.Frame(self.root, padding=24, style='Card.TFrame')
        main.grid(row=0, column=0, sticky="nsew", padx=16, pady=16)
        main.rowconfigure(3, weight=1)  # Área de dados
        main.columnconfigure(0, weight=1)
        main.columnconfigure(1, weight=1)

        # Cabeçalho moderno
        header_frame = ttk.Frame(main)
        header_frame.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 20))
        header_frame.columnconfigure(0, weight=1)
        
        ttk.Label(header_frame, text="Organizador de Dados", style='Title.TLabel').grid(row=0, column=0, sticky="w")
        
        # Botão de instruções com estilo mais discreto
        btn_instr = ttk.Button(header_frame, text="?", command=self.mostrar_instrucoes, width=3)
        btn_instr.grid(row=0, column=1, sticky="e", padx=(8, 0))
        self.add_tooltip(btn_instr, "Clique para ver instruções detalhadas de uso.")

        # Guia de uso simplificada
        guide_frame = ttk.Frame(main)
        guide_frame.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 16))
        
        ttk.Label(guide_frame, text="Como funciona:", style='Section.TLabel').grid(row=0, column=0, sticky="w", pady=(0, 4))
        ttk.Label(guide_frame, text="Coloque os dados no campo de entrada e clique em 'Processar', que insere os dados na tabela ao lado. Use 'Exportar Excel' para salvar tudo ou 'Visualizar/Editar' para ver e modificar os dados presentes.", style='Sub.TLabel', wraplength=800, justify='left').grid(row=1, column=0, sticky="w")

        # Contadores de status  
        status_frame = ttk.Frame(main)
        status_frame.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(0, 16))
        status_frame.columnconfigure(0, weight=1)
        status_frame.columnconfigure(1, weight=1)
        status_frame.columnconfigure(2, weight=1)
        
        # Labels de status com dados incrementais
        self.label_sessao_atual = ttk.Label(status_frame, text="Sessão atual: 0 registros", style='Sub.TLabel')
        self.label_sessao_atual.grid(row=0, column=0, sticky="w")
        
        self.label_total_acumulado = ttk.Label(status_frame, text="Total acumulado: 0 registros", style='Sub.TLabel')
        self.label_total_acumulado.grid(row=0, column=1, sticky="w")
        
        self.label_status_processamento = ttk.Label(status_frame, text="Aguardando dados...", style='Sub.TLabel')
        self.label_status_processamento.grid(row=0, column=2, sticky="e")

        # Área central: Entrada e Dados Processados
        center = ttk.Frame(main)
        center.grid(row=3, column=0, columnspan=2, sticky="nsew")
        center.columnconfigure(0, weight=1)
        center.columnconfigure(1, weight=1)
        center.rowconfigure(0, weight=1)

        # Card de entrada de dados
        entrada_frame = ttk.Frame(center, style='Card.TFrame', padding=16)
        entrada_frame.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        entrada_frame.rowconfigure(1, weight=1)
        entrada_frame.columnconfigure(0, weight=1)
        
        ttk.Label(entrada_frame, text="Entrada de Dados", style='Section.TLabel').grid(row=0, column=0, sticky="w", pady=(0, 8))
        
        self.text_input = scrolledtext.ScrolledText(
            entrada_frame,
            font=('Cascadia Code', 10),
            wrap=tk.WORD,
            background='#ececec',  # fundo editável mais escuro
            foreground='#222222',  # texto escuro
            borderwidth=0,
            relief='flat',
            insertbackground='#0078d4'  # cursor azul
        )
        self.text_input.grid(row=1, column=0, sticky="nsew")

        # Card de dados processados
        dados_frame = ttk.Frame(center, style='Card.TFrame', padding=16)
        dados_frame.grid(row=0, column=1, sticky="nsew", padx=(8, 0))
        dados_frame.rowconfigure(1, weight=1)
        dados_frame.columnconfigure(0, weight=1)
        
        ttk.Label(dados_frame, text="Dados da Sessão Atual", style='Section.TLabel').grid(row=0, column=0, sticky="w", pady=(0, 8))
        self.create_data_treeview(dados_frame)

        # Barra de ações moderna
        actions = ttk.Frame(main, padding=(0, 16, 0, 0))
        actions.grid(row=4, column=0, columnspan=2, sticky="ew")
        actions.columnconfigure(0, weight=0)  # Botão principal
        actions.columnconfigure(1, weight=1)  # Espaço flexível
        actions.columnconfigure(2, weight=0)  # Botões secundários
        actions.columnconfigure(3, weight=0)
        actions.columnconfigure(4, weight=0)

        # Botão principal de processamento (destaque)
        self.btn_processar = ttk.Button(actions, text="Processar Dados", command=self.processar_dados, style='Accent.TButton')
        self.btn_processar.grid(row=0, column=0, sticky="w")
        self.add_tooltip(self.btn_processar, "Processa os dados e os adiciona ao total acumulado (não substitui os anteriores).")

        # Grupo de botões secundários alinhados à direita
        self.btn_exportar = ttk.Button(actions, text="Exportar Excel", command=self.exportar_excel)
        self.btn_exportar.grid(row=0, column=2, padx=(8, 0))
        self.add_tooltip(self.btn_exportar, "Exporta todos os dados acumulados para um arquivo Excel.")

        self.btn_abrir_excel = ttk.Button(actions, text="Abrir Excel", command=self.abrir_excel)
        self.btn_abrir_excel.grid(row=0, column=3, padx=(8, 0))
        self.add_tooltip(self.btn_abrir_excel, "Abre o arquivo Excel gerado no programa padrão.")

        self.btn_limpar = ttk.Button(actions, text="Limpar Dados", command=self.limpar_dados_acumulados)
        self.btn_limpar.grid(row=0, column=4, padx=(8, 0))
        self.add_tooltip(self.btn_limpar, "Limpa todos os dados acumulados (reinicia o contador).")

        # Segunda linha com funcionalidades avançadas
        row2_frame = ttk.Frame(actions)
        row2_frame.grid(row=1, column=0, columnspan=5, sticky="ew", pady=(12, 0))
        row2_frame.columnconfigure(0, weight=1)
        row2_frame.columnconfigure(1, weight=1)
        row2_frame.columnconfigure(2, weight=1)
        
        # Botões de funcionalidades avançadas
        self.btn_visualizar = ttk.Button(row2_frame, text="Visualizar/Editar Dados", command=self.abrir_visualizador)
        self.btn_visualizar.grid(row=0, column=0, padx=(0, 8), sticky="ew")
        self.add_tooltip(self.btn_visualizar, "Abre tela avançada para visualizar e editar todos os dados acumulados.")

        self.btn_stats = ttk.Button(row2_frame, text="Estatísticas", command=self.mostrar_estatisticas_planilha)
        self.btn_stats.grid(row=0, column=1, padx=(0, 8), sticky="ew")
        self.add_tooltip(self.btn_stats, "Mostra estatísticas detalhadas dos dados acumulados.")

        self.btn_limpar_sessao = ttk.Button(row2_frame, text="Limpar Entrada", command=self.limpar_entrada_atual)
        self.btn_limpar_sessao.grid(row=0, column=2, sticky="ew")
        self.add_tooltip(self.btn_limpar_sessao, "Limpa apenas o texto da caixa de entrada atual.")

    def mostrar_instrucoes(self):
        """
        Exibe uma janela com instruções detalhadas de uso.
        """
        msg = (
            "📋 Como usar o Organizador de Dados:\n\n"
            "🔄 SISTEMA INCREMENTAL:\n"
            "• Os dados são ACUMULADOS entre processamentos\n"
            "• Você pode processar várias vezes e os dados se somam\n"
            "• Exemplo: 20 dados + 30 dados + 10 dados = 60 dados total\n\n"
            "📝 FORMATO DOS DADOS:\n"
            "• CPF/CNPJ | Nome | E-mail | Celular\n"
            "• Campos separados por tabulação ou múltiplos espaços\n"
            "• CPF/CNPJ e Nome são obrigatórios\n"
            "• E-mail e Celular são opcionais\n\n"
            "🚀 FLUXO DE TRABALHO:\n"
            "1. Cole os dados na caixa à esquerda\n"
            "2. Clique 'Processar e Acumular Dados'\n"
            "3. Repita os passos 1-2 quantas vezes quiser\n"
            "4. Use 'Exportar Excel' para salvar todos os dados acumulados\n\n"
            "🛠️ FUNCIONALIDADES:\n"
            "• 'Visualizar/Editar': Ver e editar todos os dados acumulados\n"
            "• 'Limpar Entrada': Limpa só a caixa de texto\n"
            "• 'Limpar Dados': Remove TODOS os dados acumulados\n\n"
            "💡 DICA: Os contadores mostram a sessão atual e o total acumulado!"
        )
        messagebox.showinfo("Instruções de Uso - Modo Incremental", msg)
    
    def center_window(self):
        """
        Centraliza a janela principal na tela do usuário.
        """
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')
    
    def create_widgets(self):
        """
        (Obsoleto) - Não utilizado. Layout é criado em create_main_layout().
        """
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
        """
        Cria a tabela (Treeview) para exibir os dados processados na sessão.
        """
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
        """
        Processa os dados inseridos, verifica duplicatas e acumula apenas registros únicos.
        """
        try:
            texto = self.text_input.get("1.0", tk.END).strip()
            
            if not texto:
                messagebox.showwarning("Aviso", "Por favor, insira alguns dados para processar.")
                return
            
            # Atualizar status
            self.label_status_processamento.config(text="Processando...")
            self.root.update_idletasks()
            
            # Processar dados da entrada atual
            novos_dados = parse_input(texto)
            
            if not novos_dados:
                messagebox.showwarning("Aviso", "Nenhum dado válido encontrado no texto inserido.")
                self.label_status_processamento.config(text="Erro no processamento")
                return
            
            # Verificar duplicatas contra dados já acumulados
            dados_sem_duplicatas = []
            duplicatas_encontradas = []
            
            for novo_dado in novos_dados:
                # Verificar se já existe nos dados acumulados
                eh_duplicata = False
                cpf_cnpj_novo = novo_dado.get('cpf_cnpj', '').strip()
                email_novo = novo_dado.get('email', '').strip()
                
                for dado_existente in self.todos_dados_acumulados:
                    cpf_cnpj_existente = dado_existente.get('cpf_cnpj', '').strip()
                    email_existente = dado_existente.get('email', '').strip()
                    
                    # Verifica duplicata por CPF/CNPJ (se ambos não estão vazios)
                    if cpf_cnpj_novo and cpf_cnpj_existente and cpf_cnpj_novo == cpf_cnpj_existente:
                        eh_duplicata = True
                        duplicatas_encontradas.append(f"CPF/CNPJ: {cpf_cnpj_novo}")
                        break
                    
                    # Verifica duplicata por e-mail (se ambos não estão vazios)
                    if email_novo and email_existente and email_novo.lower() == email_existente.lower():
                        eh_duplicata = True
                        duplicatas_encontradas.append(f"E-mail: {email_novo}")
                        break
                
                if not eh_duplicata:
                    dados_sem_duplicatas.append(novo_dado)
            
            # SISTEMA INCREMENTAL: Acumular apenas dados sem duplicatas
            self.dados_sessao_atual = dados_sem_duplicatas  # Dados desta sessão (sem duplicatas)
            self.todos_dados_acumulados.extend(dados_sem_duplicatas)  # Adicionar aos acumulados
            self.total_processados_historico += len(dados_sem_duplicatas)
            
            # Atualizar interface
            self.atualizar_treeview()
            self.atualizar_contadores()
            
            # Mensagem de sucesso mostrando incremento e duplicatas
            msg = f"✅ {len(dados_sem_duplicatas)} novos registros processados!\n\n"
            msg += f"📊 Resumo:\n"
            msg += f"• Sessão atual: {len(self.dados_sessao_atual)} registros\n"
            msg += f"• Total acumulado: {len(self.todos_dados_acumulados)} registros"
            
            if duplicatas_encontradas:
                msg += f"\n\n⚠️ Duplicatas ignoradas: {len(duplicatas_encontradas)}\n"
                # Mostrar apenas as primeiras 3 duplicatas
                for i, dup in enumerate(duplicatas_encontradas[:3]):
                    msg += f"• {dup}\n"
                if len(duplicatas_encontradas) > 3:
                    msg += f"• ... e mais {len(duplicatas_encontradas) - 3} duplicatas"
            
            messagebox.showinfo("Dados Processados", msg)
            self.label_status_processamento.config(text="Processamento concluído")
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao processar dados: {str(e)}")
            self.label_status_processamento.config(text="Erro no processamento")
    
    def atualizar_treeview(self):
        """
        Atualiza a tabela de dados exibindo apenas os registros da sessão atual.
        """
        # Limpar dados existentes
        for item in self.data_tree.get_children():
            self.data_tree.delete(item)
        
        # Adicionar dados da sessão atual (não todos os acumulados)
        for dados in self.dados_sessao_atual:
            self.data_tree.insert('', 'end', values=(
                dados.get('cpf_cnpj', ''),
                dados.get('nome', ''),
                dados.get('email', ''),
                dados.get('celular', '')
            ))
    
    def atualizar_contadores(self):
        """
        Atualiza os contadores de status (sessão atual e total acumulado).
        """
        self.label_sessao_atual.config(text=f"Sessão atual: {len(self.dados_sessao_atual)} registros")
        self.label_total_acumulado.config(text=f"Total acumulado: {len(self.todos_dados_acumulados)} registros")
    
    def limpar_dados_acumulados(self):
        """
        Limpa todos os dados acumulados e reinicia o sistema.
        """
        try:
            resposta = messagebox.askyesno(
                "Confirmar Limpeza Total", 
                "Tem certeza que deseja limpar TODOS os dados acumulados?\n\n"
                "Esta ação irá:\n"
                "• Remover todos os dados processados\n"
                "• Reiniciar os contadores\n"
                "• Limpar a caixa de entrada\n\n"
                "Esta ação não pode ser desfeita."
            )
            
            if resposta:
                self.dados_sessao_atual = []
                self.todos_dados_acumulados = []
                self.total_processados_historico = 0
                self.text_input.delete("1.0", tk.END)
                
                self.atualizar_treeview()
                self.atualizar_contadores()
                self.label_status_processamento.config(text="Dados limpos - Aguardando entrada...")
                
                messagebox.showinfo("Limpeza Concluída", "Todos os dados foram removidos com sucesso!")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao limpar dados: {str(e)}")
    
    def limpar_entrada_atual(self):
        """
        Limpa apenas o texto da caixa de entrada, mantendo os dados processados.
        """
        try:
            resposta = messagebox.askyesno(
                "Limpar Entrada", 
                "Deseja limpar apenas o texto da caixa de entrada?\n\n"
                "Os dados já processados serão mantidos."
            )
            
            if resposta:
                self.text_input.delete("1.0", tk.END)
                self.label_status_processamento.config(text="Entrada limpa - Aguardando novos dados...")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao limpar entrada: {str(e)}")
    
    def atualizar_estatisticas(self):
        """
        (Compatibilidade) - Estatísticas são mostradas nos contadores.
        """
        self.atualizar_contadores()
    
    def exportar_excel(self):
        """
        Exporta todos os dados acumulados para Excel, detectando duplicatas.
        """
        try:
            if not self.todos_dados_acumulados:
                messagebox.showwarning("Aviso", "Nenhum dado acumulado para exportar. Processe alguns dados primeiro.")
                return
            
            # Atualizar status
            self.label_status_processamento.config(text="Exportando para Excel...")
            self.root.update_idletasks()
            
            # Importa a função de exportação
            from src.excel_exporter import exportar_apenas_novos_dados
            
            # Exportar TODOS os dados acumulados
            resultado = exportar_apenas_novos_dados(self.todos_dados_acumulados, self.arquivo_excel)
            
            if resultado['sucesso']:
                # Mensagem detalhada sobre a exportação
                msg = f"✅ {resultado['mensagem']}\n\n"
                msg += f"📊 Resumo da exportação:\n"
                msg += f"• Total de registros processados: {len(self.todos_dados_acumulados)}\n"
                msg += f"• Novos registros adicionados: {resultado.get('registros_adicionados', 0)}\n"
                
                if resultado['duplicatas_encontradas'] > 0:
                    msg += f"\n📋 Duplicatas encontradas e ignoradas: {resultado['duplicatas_encontradas']}\n"
                    for dup in resultado.get('duplicatas', [])[:3]:  # Mostra apenas as primeiras 3
                        nome = dup['dado'].get('nome', 'N/A')
                        msg += f"• {nome} - {dup['motivo']}\n"
                    
                    if len(resultado.get('duplicatas', [])) > 3:
                        msg += f"• ... e mais {len(resultado.get('duplicatas', [])) - 3} duplicatas"
                
                messagebox.showinfo("Exportação Concluída", msg)
                self.label_status_processamento.config(text="Exportação concluída")
                
                # Perguntar se quer ver estatísticas da planilha
                if messagebox.askyesno("Ver Estatísticas", "Deseja ver as estatísticas atualizadas da planilha?"):
                    self.mostrar_estatisticas_planilha()
            else:
                messagebox.showerror("Erro", f"Erro ao exportar dados: {resultado['mensagem']}")
                self.label_status_processamento.config(text="Erro na exportação")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao exportar: {str(e)}")
            self.label_status_processamento.config(text="Erro na exportação")
    
    def mostrar_estatisticas_planilha(self):
        """
        Mostra estatísticas detalhadas da planilha Excel exportada.
        """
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
        """
        Limpa todos os dados da planilha Excel exportada.
        """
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
    

    
    def abrir_excel(self):
        """
        Abre o arquivo Excel exportado no aplicativo padrão do sistema.
        """
        try:
            if os.path.exists(self.arquivo_excel):
                os.startfile(self.arquivo_excel)
            else:
                messagebox.showwarning("Aviso", f"Arquivo '{self.arquivo_excel}' não encontrado.")
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao abrir Excel: {str(e)}")

    def abrir_visualizador(self):
        """
        Abre o visualizador/editor avançado para todos os dados acumulados.
        """
        try:
            if not self.todos_dados_acumulados:
                messagebox.showwarning("Aviso", "Nenhum dado acumulado para visualizar. Processe alguns dados primeiro.")
                return
            
            # Importa e abre o visualizador
            from data_viewer import DataViewerGUI
            
            def callback_dados_editados(novos_dados):
                """Callback chamado quando dados são editados no visualizador."""
                self.todos_dados_acumulados = novos_dados
                # Se dados da sessão atual foram editados, também atualizar
                if self.dados_sessao_atual:
                    # Manter apenas os dados que ainda existem nos acumulados
                    self.dados_sessao_atual = [d for d in self.dados_sessao_atual if d in novos_dados]
                
                self.atualizar_treeview()
                self.atualizar_contadores()
                messagebox.showinfo("Dados Atualizados", f"Dados atualizados com sucesso!\n\nTotal acumulado: {len(self.todos_dados_acumulados)} registros")
            
            # Abre o visualizador com TODOS os dados acumulados
            viewer = DataViewerGUI(
                dados_iniciais=self.todos_dados_acumulados,
                arquivo_excel=self.arquivo_excel,
                callback_dados_editados=callback_dados_editados
            )
            
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao abrir visualizador: {str(e)}")


def main():
    """
    Função principal para executar a interface gráfica do Organizador de Dados.
    """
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
