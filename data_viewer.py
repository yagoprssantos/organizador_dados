#!/usr/bin/env python3
"""
Organizador de Dados - Visualizador/Editor
==========================================

Interface avançada para visualizar, editar, validar e remover duplicatas dos dados processados antes da exportação.

Principais recursos:
- Edição e validação de registros (CPF/CNPJ, Nome, E-mail, Celular)
- Detecção e remoção de duplicatas
- Estatísticas e relatórios de completude
- Interface moderna e responsiva (Tkinter + ttk)

Desenvolvido por: yagoprssantos
Versão: 1.0.0
"""

import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import os
import sys
from typing import List, Dict, Optional, Callable, Union

# Adiciona o diretório src ao path para importar os módulos
sys.path.append(os.path.join(os.path.dirname(__file__), 'src'))

from src.excel_exporter import obter_estatisticas_planilha, detectar_duplicatas
from src.validators import is_cpf_cnpj, is_email, is_celular, normalizar_cpf_cnpj, normalizar_celular


class DataViewerGUI:
    """
    Interface gráfica para visualizar, editar e validar dados processados.
    Permite correção, remoção de duplicatas e análise de completude antes da exportação.
    """
    
    def __init__(self, dados_iniciais: Optional[List[Dict[str, str]]] = None, 
                 arquivo_excel: str = "dados_organizados.xlsx",
                 callback_dados_editados: Optional[Callable] = None):
        """
        Inicializa o visualizador/editor de dados.
        Args:
            dados_iniciais: Lista inicial de dados para editar
            arquivo_excel: Caminho do arquivo Excel
            callback_dados_editados: Função chamada quando dados são modificados
        """
        self.dados_originais = dados_iniciais or []
        self.dados_editados = [dict(item) for item in self.dados_originais]  # Cópia para edição
        self.arquivo_excel = arquivo_excel
        self.callback_dados_editados = callback_dados_editados
        
        # Criar janela principal
        self.root = tk.Toplevel()
        self.root.title("Visualizador e Editor de Dados")
        self.root.geometry("1200x800")
        self.root.minsize(1000, 650)
        
        self.setup_styles()
        self.create_interface()
        self.carregar_dados()
        self.center_window()
        
    def setup_styles(self):
        """
        Configura estilos visuais para o visualizador/editor.
        """
        style = ttk.Style()
        style.configure('Title.TLabel', font=('Segoe UI', 16, 'bold'), foreground='#222')
        style.configure('Header.TLabel', font=('Segoe UI', 11, 'bold'), foreground='#444')
        style.configure('Info.TLabel', font=('Segoe UI', 9), foreground='#666')
        style.configure('Success.TLabel', font=('Segoe UI', 9), foreground='#0d7377')
        style.configure('Warning.TLabel', font=('Segoe UI', 9), foreground='#d68910')
        style.configure('Error.TLabel', font=('Segoe UI', 9), foreground='#c0392b')
        
    def create_interface(self):
        """
        Cria a interface principal: cabeçalho, área de dados, painel de ações e status.
        """
        # Container principal
        main_frame = ttk.Frame(self.root, padding=15)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Título e informações
        self.create_header(main_frame)
        
        # Área de dados com Treeview
        self.create_data_area(main_frame)
        
        # Painel de ações
        self.create_action_panel(main_frame)
        
        # Barra de status
        self.create_status_bar(main_frame)
        
    def create_header(self, parent):
        """
        Cria o cabeçalho da interface com título, ajuda e info do arquivo.
        """
        header_frame = ttk.Frame(parent)
        header_frame.pack(fill=tk.X, pady=(0, 15))
        
        # Título
        title_label = ttk.Label(header_frame, text="Visualizador e Editor de Dados", 
                               style='Title.TLabel')
        title_label.pack(side=tk.LEFT)
        
        # Botão de ajuda
        help_btn = ttk.Button(header_frame, text="Ajuda", command=self.mostrar_ajuda)
        help_btn.pack(side=tk.RIGHT)
        
        # Informações do arquivo
        self.info_label = ttk.Label(header_frame, text="", style='Info.TLabel')
        self.info_label.pack(side=tk.RIGHT, padx=(0, 10))
        
    def create_data_area(self, parent):
        """
        Cria a área de visualização dos dados (Treeview) e configura eventos.
        """
        data_frame = ttk.LabelFrame(parent, text="Dados Processados", padding=10)
        data_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        # Frame para Treeview e scrollbars
        tree_container = ttk.Frame(data_frame)
        tree_container.pack(fill=tk.BOTH, expand=True)
        
        # Criar Treeview
        columns = ('status', 'cpf_cnpj', 'nome', 'email', 'celular')
        self.tree = ttk.Treeview(tree_container, columns=columns, show='headings', height=15)
        
        # Configurar colunas
        self.tree.heading('status', text='Status')
        self.tree.heading('cpf_cnpj', text='CPF/CNPJ')
        self.tree.heading('nome', text='Nome')
        self.tree.heading('email', text='E-mail')
        self.tree.heading('celular', text='Celular')
        
        # Larguras das colunas
        self.tree.column('status', width=80, minwidth=60)
        self.tree.column('cpf_cnpj', width=150, minwidth=100)
        self.tree.column('nome', width=250, minwidth=150)
        self.tree.column('email', width=250, minwidth=150)
        self.tree.column('celular', width=120, minwidth=100)
        
        # Scrollbars (apenas vertical, horizontal removido)
        v_scrollbar = ttk.Scrollbar(tree_container, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=v_scrollbar.set)
        
        # Layout
        self.tree.grid(row=0, column=0, sticky='nsew')
        v_scrollbar.grid(row=0, column=1, sticky='ns')
        
        tree_container.rowconfigure(0, weight=1)
        tree_container.columnconfigure(0, weight=1)
        
        # Bind eventos
        self.tree.bind('<Double-1>', self.editar_linha_selecionada)
        self.tree.bind('<Button-3>', self.mostrar_menu_contexto)  # Botão direito
        
    def create_action_panel(self, parent):
        """
        Cria o painel de ações com botões para editar, adicionar, remover, validar, detectar duplicatas e salvar/cancelar.
        """
        action_frame = ttk.LabelFrame(parent, text="Ações", padding=10)
        action_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Primeira linha de botões
        row1_frame = ttk.Frame(action_frame)
        row1_frame.pack(fill=tk.X, pady=(0, 5))
        
        ttk.Button(row1_frame, text="Editar Selecionado", 
                  command=self.editar_linha_selecionada).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(row1_frame, text="Adicionar Novo", 
                  command=self.adicionar_nova_linha).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(row1_frame, text="Remover Selecionado", 
                  command=self.remover_linha_selecionada).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(row1_frame, text="Validar Dados", 
                  command=self.validar_todos_dados).pack(side=tk.LEFT, padx=(0, 5))
        
        # Segunda linha de botões
        row2_frame = ttk.Frame(action_frame)
        row2_frame.pack(fill=tk.X)
        
        ttk.Button(row2_frame, text="Detectar Duplicatas", 
                  command=self.detectar_duplicatas).pack(side=tk.LEFT, padx=(0, 5))
        ttk.Button(row2_frame, text="Estatísticas", 
                  command=self.mostrar_estatisticas).pack(side=tk.LEFT, padx=(0, 5))
        
        # Botões de ação final
        ttk.Button(row2_frame, text="Salvar Alterações", 
                  command=self.salvar_alteracoes).pack(side=tk.RIGHT, padx=(5, 0))
        ttk.Button(row2_frame, text="Cancelar", 
                  command=self.cancelar_edicao).pack(side=tk.RIGHT, padx=(5, 0))
        
    def create_status_bar(self, parent):
        """
        Cria a barra de status inferior com informações e contadores.
        """
        status_frame = ttk.Frame(parent)
        status_frame.pack(fill=tk.X)
        
        self.status_label = ttk.Label(status_frame, text="Pronto", style='Info.TLabel')
        self.status_label.pack(side=tk.LEFT)
        
        self.count_label = ttk.Label(status_frame, text="", style='Info.TLabel')
        self.count_label.pack(side=tk.RIGHT)
        
    def carregar_dados(self):
        """
        Carrega os dados editados na Treeview, atualizando status visual.
        """
        # Limpar dados existentes
        for item in self.tree.get_children():
            self.tree.delete(item)
        
        # Adicionar dados
        for i, dado in enumerate(self.dados_editados):
            status = self.validar_dado(dado)
            values = (
                status,
                dado.get('cpf_cnpj', ''),
                dado.get('nome', ''),
                dado.get('email', ''),
                dado.get('celular', '')
            )
            
            # Define a cor baseada no status
            item_id = self.tree.insert('', 'end', values=values)
            if status == '❌':
                self.tree.set(item_id, 'status', '❌ Inválido')
            elif status == '⚠️':
                self.tree.set(item_id, 'status', '⚠️ Incompleto')
            else:
                self.tree.set(item_id, 'status', '✅ Válido')
        
        self.atualizar_contadores()
        
    def validar_dado(self, dado: Dict[str, str]) -> str:
        """
        Valida um dado individual.
        Args:
            dado: Dicionário com os dados
        Returns:
            str: Status do dado (Completo ou Incompleto)
        """
        nome = dado.get('nome', '').strip()
        cpf_cnpj = dado.get('cpf_cnpj', '').strip()
        email = dado.get('email', '').strip()
        celular = dado.get('celular', '').strip()
        
        # Verifica se tem as informações essenciais
        tem_identificacao = bool(nome and (cpf_cnpj or email))
        tem_contato_completo = bool(email and celular)
        
        if tem_identificacao and tem_contato_completo:
            return 'Completo'
        else:
            return 'Incompleto'
        
    def editar_linha_selecionada(self, event=None):
        """
        Edita a linha selecionada na Treeview.
        """
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione uma linha para editar.")
            return
            
        item_id = selection[0]
        index = self.tree.index(item_id)
        dado_atual = self.dados_editados[index]
        
        # Criar janela de edição
        self.criar_janela_edicao(dado_atual, index)
        
    def criar_janela_edicao(self, dado: Dict[str, str], index: int):
        """
        Cria uma janela modal para editar um registro de dados.
        """
        edit_window = tk.Toplevel(self.root)
        edit_window.title("Editar Dados")
        edit_window.geometry("500x400")
        edit_window.resizable(False, False)
        
        # Centralizar janela na tela
        edit_window.transient(self.root)
        edit_window.grab_set()
        
        # Frame principal centralizado
        main_frame = ttk.Frame(edit_window)
        main_frame.pack(expand=True, fill=tk.BOTH, padx=40, pady=30)
        
        # Título
        title_label = ttk.Label(main_frame, text="Editar Informações", 
                               font=('Segoe UI', 14, 'bold'))
        title_label.grid(row=0, column=0, columnspan=2, pady=(0, 20))
        
        # Campos de entrada com melhor organização
        fields = {}
        
        # Nome (obrigatório)
        ttk.Label(main_frame, text="Nome *:", 
                 font=('Segoe UI', 10, 'bold')).grid(row=1, column=0, sticky='w', pady=(0, 5))
        fields['nome'] = ttk.Entry(main_frame, width=45, font=('Segoe UI', 10))
        fields['nome'].grid(row=1, column=1, sticky='ew', pady=(0, 5), padx=(10, 0))
        fields['nome'].insert(0, dado.get('nome', ''))
        
        # CPF/CNPJ
        ttk.Label(main_frame, text="CPF/CNPJ:").grid(row=2, column=0, sticky='w', pady=(0, 5))
        fields['cpf_cnpj'] = ttk.Entry(main_frame, width=45, font=('Segoe UI', 10))
        fields['cpf_cnpj'].grid(row=2, column=1, sticky='ew', pady=(0, 5), padx=(10, 0))
        fields['cpf_cnpj'].insert(0, dado.get('cpf_cnpj', ''))
        
        # E-mail
        ttk.Label(main_frame, text="E-mail:").grid(row=3, column=0, sticky='w', pady=(0, 5))
        fields['email'] = ttk.Entry(main_frame, width=45, font=('Segoe UI', 10))
        fields['email'].grid(row=3, column=1, sticky='ew', pady=(0, 5), padx=(10, 0))
        fields['email'].insert(0, dado.get('email', ''))
        
        # Celular
        ttk.Label(main_frame, text="Celular:").grid(row=4, column=0, sticky='w', pady=(0, 5))
        fields['celular'] = ttk.Entry(main_frame, width=45, font=('Segoe UI', 10))
        fields['celular'].grid(row=4, column=1, sticky='ew', pady=(0, 5), padx=(10, 0))
        fields['celular'].insert(0, dado.get('celular', ''))
        
        # Configurar redimensionamento
        main_frame.columnconfigure(1, weight=1)
        
        # Nota informativa
        note_label = ttk.Label(main_frame, text="* Campos obrigatórios", 
                              font=('Segoe UI', 9), foreground='#666')
        note_label.grid(row=5, column=0, columnspan=2, pady=(10, 0))
        
        # Botões centralizados
        btn_frame = ttk.Frame(main_frame)
        btn_frame.grid(row=6, column=0, columnspan=2, pady=(30, 0))
        btn_frame.grid_columnconfigure(0, weight=1)
        btn_frame.grid_columnconfigure(1, weight=1)
        
        def salvar():
            # Validar e salvar dados
            novo_dado = {}
            for campo, entry in fields.items():
                valor = entry.get().strip()
                
                # Aplicar normalizações
                if campo == 'cpf_cnpj' and valor:
                    valor = normalizar_cpf_cnpj(valor)
                elif campo == 'celular' and valor:
                    valor = normalizar_celular(valor)
                
                novo_dado[campo] = valor
            
            # Validar
            if not novo_dado.get('nome'):
                messagebox.showerror("Erro", "O nome é obrigatório.")
                return
                
            if not novo_dado.get('cpf_cnpj') and not novo_dado.get('email'):
                messagebox.showerror("Erro", "É necessário informar pelo menos CPF/CNPJ ou e-mail.")
                return
            
            # Atualizar dados
            self.dados_editados[index] = novo_dado
            edit_window.destroy()
            self.carregar_dados()
            self.status_label.config(text="Dado editado com sucesso")
        
        # Botões com melhor estilo
        salvar_btn = ttk.Button(btn_frame, text="Salvar", command=salvar)
        salvar_btn.grid(row=0, column=0, padx=(0, 10), sticky='ew')
        
        cancelar_btn = ttk.Button(btn_frame, text="Cancelar", command=edit_window.destroy)
        cancelar_btn.grid(row=0, column=1, padx=(10, 0), sticky='ew')
        
        # Focar no primeiro campo
        fields['nome'].focus_set()
        
        # Centralizar a janela na tela
        edit_window.update_idletasks()
        width = edit_window.winfo_width()
        height = edit_window.winfo_height()
        x = (edit_window.winfo_screenwidth() // 2) - (width // 2)
        y = (edit_window.winfo_screenheight() // 2) - (height // 2)
        edit_window.geometry(f'{width}x{height}+{x}+{y}')
        
    def adicionar_nova_linha(self):
        """
        Adiciona uma nova linha vazia para edição.
        """
        novo_dado = {'cpf_cnpj': '', 'nome': '', 'email': '', 'celular': ''}
        self.dados_editados.append(novo_dado)
        index = len(self.dados_editados) - 1
        self.criar_janela_edicao(novo_dado, index)
        
    def remover_linha_selecionada(self):
        """
        Remove a linha selecionada da lista de dados editados.
        """
        selection = self.tree.selection()
        if not selection:
            messagebox.showwarning("Aviso", "Selecione uma linha para remover.")
            return
            
        result = messagebox.askyesno("Confirmação", "Tem certeza que deseja remover a linha selecionada?")
        if result:
            item_id = selection[0]
            index = self.tree.index(item_id)
            del self.dados_editados[index]
            self.carregar_dados()
            self.status_label.config(text="Linha removida")
            
    def validar_todos_dados(self):
        """
        Valida todos os dados editados e mostra um relatório de completude.
        """
        total = len(self.dados_editados)
        
        if total == 0:
            messagebox.showinfo("Validação", "Nenhum dado para validar.")
            return
            
        completos = 0
        incompletos = 0
        problemas = []
        
        for i, dado in enumerate(self.dados_editados):
            status = self.validar_dado(dado)
            if status == 'Completo':
                completos += 1
            else:
                incompletos += 1
                nome = dado.get('nome', 'Sem nome')
                problemas.append(f"Linha {i+1}: {nome} - Dados incompletos")
        
        # Mostrar relatório
        relatorio = f"Relatório de Validação:\n\n"
        relatorio += f"Total de registros: {total}\n"
        relatorio += f"Completos: {completos}\n"
        relatorio += f"Incompletos: {incompletos}\n"
        
        if problemas and len(problemas) <= 5:
            relatorio += f"\nRegistros incompletos:\n"
            for problema in problemas:
                relatorio += f"• {problema}\n"
        elif len(problemas) > 5:
            relatorio += f"\nPrimeiros 5 registros incompletos:\n"
            for problema in problemas[:5]:
                relatorio += f"• {problema}\n"
            relatorio += f"... e mais {len(problemas) - 5} registros"
        
        messagebox.showinfo("Validação de Dados", relatorio)
        
    def detectar_duplicatas(self):
        """
        Detecta e mostra duplicatas em relação ao arquivo Excel.
        """
        if not os.path.exists(self.arquivo_excel):
            messagebox.showinfo("Info", "Arquivo Excel não encontrado. Nenhuma duplicata para verificar.")
            return
            
        try:
            resultado = detectar_duplicatas(self.dados_editados, self.arquivo_excel)
            duplicatas = resultado.get('duplicatas', [])
            
            if not duplicatas:
                messagebox.showinfo("Duplicatas", "Nenhuma duplicata encontrada! 🎉")
                return
            
            # Mostrar duplicatas encontradas
            msg = f"🔍 Encontradas {len(duplicatas)} duplicatas:\n\n"
            for i, dup in enumerate(duplicatas[:5]):  # Mostra apenas as primeiras 5
                nome = dup['dado'].get('nome', 'N/A')
                motivo = dup['motivo']
                msg += f"{i+1}. {nome}\n   {motivo}\n\n"
            
            if len(duplicatas) > 5:
                msg += f"... e mais {len(duplicatas) - 5} duplicatas"
                
            msg += "\nDeseja remover as duplicatas da lista atual?"
            
            if messagebox.askyesno("Duplicatas Encontradas", msg):
                # Remove duplicatas da lista atual
                cpfs_duplicados = set()
                emails_duplicados = set()
                
                for dup in duplicatas:
                    cpf = dup['dado'].get('cpf_cnpj', '')
                    email = dup['dado'].get('email', '')
                    if cpf:
                        cpfs_duplicados.add(cpf)
                    if email:
                        emails_duplicados.add(email)
                
                # Filtra dados
                dados_filtrados = []
                for dado in self.dados_editados:
                    cpf = dado.get('cpf_cnpj', '')
                    email = dado.get('email', '')
                    
                    eh_duplicata = (cpf and cpf in cpfs_duplicados) or (email and email in emails_duplicados)
                    if not eh_duplicata:
                        dados_filtrados.append(dado)
                
                self.dados_editados = dados_filtrados
                self.carregar_dados()
                self.status_label.config(text=f"{len(duplicatas)} duplicatas removidas")
                
        except Exception as e:
            messagebox.showerror("Erro", f"Erro ao detectar duplicatas: {str(e)}")
            
    def mostrar_estatisticas(self):
        """
        Mostra estatísticas úteis dos dados editados.
        """
        total = len(self.dados_editados)
        
        if total == 0:
            messagebox.showinfo("Estatísticas", "Nenhum dado para analisar.")
            return
        
        completos = 0
        incompletos = 0
        sem_email = 0
        sem_celular = 0
        sem_cpf = 0
        
        for dado in self.dados_editados:
            status = self.validar_dado(dado)
            if status == 'Completo':
                completos += 1
            else:
                incompletos += 1
                
            if not dado.get('email', '').strip():
                sem_email += 1
            if not dado.get('celular', '').strip():
                sem_celular += 1
            if not dado.get('cpf_cnpj', '').strip():
                sem_cpf += 1
        
        # Calcular percentuais
        pct_completos = (completos / total) * 100
        pct_incompletos = (incompletos / total) * 100
        
        stats = f"Estatísticas dos Dados:\n\n"
        stats += f"Total de registros: {total}\n\n"
        stats += f"Status:\n"
        stats += f"• Completos: {completos} ({pct_completos:.1f}%)\n"
        stats += f"• Incompletos: {incompletos} ({pct_incompletos:.1f}%)\n"
        
        # Mostrar campos faltantes apenas se houver dados incompletos
        if incompletos > 0:
            stats += f"\nCampos faltantes:\n"
            if sem_email > 0:
                stats += f"• Sem e-mail: {sem_email}\n"
            if sem_celular > 0:
                stats += f"• Sem celular: {sem_celular}\n"
            if sem_cpf > 0:
                stats += f"• Sem CPF/CNPJ: {sem_cpf}\n"
        
        messagebox.showinfo("Estatísticas", stats)
        
    def mostrar_menu_contexto(self, event):
        """
        Mostra menu de contexto ao clicar com botão direito na Treeview.
        """
        try:
            # Seleciona o item clicado
            item = self.tree.identify('item', event.x, event.y)
            if item:
                self.tree.selection_set(item)
                
                # Criar menu de contexto
                context_menu = tk.Menu(self.root, tearoff=0)
                context_menu.add_command(label="Editar", command=self.editar_linha_selecionada)
                context_menu.add_command(label="Remover", command=self.remover_linha_selecionada)
                context_menu.add_separator()
                context_menu.add_command(label="Copiar Linha", command=self.copiar_linha)
                
                # Mostrar menu
                context_menu.tk_popup(event.x_root, event.y_root)
        except Exception as e:
            pass  # Ignora erros no menu de contexto
            
    def copiar_linha(self):
        """
        Copia os dados da linha selecionada para a área de transferência.
        """
        selection = self.tree.selection()
        if not selection:
            return
            
        item_id = selection[0]
        values = self.tree.item(item_id, 'values')
        
        # Formatar dados para clipboard
        linha = f"{values[1]}\t{values[2]}\t{values[3]}\t{values[4]}"
        self.root.clipboard_clear()
        self.root.clipboard_append(linha)
        
        self.status_label.config(text="Linha copiada para a área de transferência")
        
    def salvar_alteracoes(self):
        """
        Salva as alterações feitas e fecha a janela do visualizador.
        """
        if self.callback_dados_editados:
            self.callback_dados_editados(self.dados_editados)
        
        messagebox.showinfo("Sucesso", "Alterações salvas com sucesso!")
        self.root.destroy()
        
    def cancelar_edicao(self):
        """
        Cancela a edição e fecha a janela, perguntando se há alterações não salvas.
        """
        if self.dados_originais != self.dados_editados:
            result = messagebox.askyesno("Confirmação", 
                                       "Você tem alterações não salvas. Deseja realmente cancelar?")
            if not result:
                return
                
        self.root.destroy()
        
    def mostrar_ajuda(self):
        """
        Mostra uma janela de ajuda sobre o uso do visualizador/editor.
        """
        ajuda = """Ajuda do Visualizador de Dados

Funcionalidades:
• Editar: Duplo clique ou botão para editar dados
• Adicionar: Criar novos registros
• Remover: Excluir registros selecionados
• Validar: Verificar completude dos dados
• Duplicatas: Detectar e remover duplicatas
• Estatísticas: Ver resumo dos dados

Status dos Dados:
• Completo: Dados com todas as informações
• Incompleto: Falta e-mail ou celular

Dicas de Uso:
• Botão direito: Menu de contexto
• Duplo clique: Editar linha
• Tab/Enter: Navegar entre campos na edição

Validações:
• Nome é sempre obrigatório
• Deve ter CPF/CNPJ ou e-mail (pelo menos um)
• Formato de e-mail e celular são validados
"""
        
        messagebox.showinfo("Ajuda", ajuda)
        
    def atualizar_contadores(self):
        """
        Atualiza os contadores de registros e info do arquivo Excel.
        """
        total = len(self.dados_editados)
        completos = sum(1 for d in self.dados_editados if self.validar_dado(d) == 'Completo')
        
        self.count_label.config(text=f"Total: {total} | Completos: {completos}")
        
        # Atualizar info do arquivo
        if os.path.exists(self.arquivo_excel):
            stats = obter_estatisticas_planilha(self.arquivo_excel)
            if stats:
                self.info_label.config(text=f"Excel: {stats['total_linhas']} registros")
        
    def center_window(self):
        """
        Centraliza a janela do visualizador na tela do usuário.
        """
        self.root.update_idletasks()
        width = self.root.winfo_width()
        height = self.root.winfo_height()
        x = (self.root.winfo_screenwidth() // 2) - (width // 2)
        y = (self.root.winfo_screenheight() // 2) - (height // 2)
        self.root.geometry(f'{width}x{height}+{x}+{y}')


def abrir_visualizador_dados(dados: List[Dict[str, str]], 
                           arquivo_excel: str = "dados_organizados.xlsx",
                           callback_dados_editados: Optional[Callable] = None):
    """
    Função utilitária para abrir o visualizador/editor de dados.
    Args:
        dados: Lista de dados para visualizar/editar
        arquivo_excel: Caminho do arquivo Excel
        callback_dados_editados: Função chamada quando dados são editados
    """
    try:
        viewer = DataViewerGUI(dados, arquivo_excel, callback_dados_editados)
        viewer.root.mainloop()
    except Exception as e:
        print(f"Erro ao abrir visualizador: {str(e)}")


if __name__ == "__main__":
    # Teste do visualizador
    dados_teste = [
        {'cpf_cnpj': '12345678901', 'nome': 'João Silva', 'email': 'joao@email.com', 'celular': '11999999999'},
        {'cpf_cnpj': '', 'nome': 'Maria Santos', 'email': 'maria@email.com', 'celular': ''},
        {'cpf_cnpj': '98765432100', 'nome': 'Pedro Lima', 'email': '', 'celular': '11888888888'},
    ]
    
    abrir_visualizador_dados(dados_teste)