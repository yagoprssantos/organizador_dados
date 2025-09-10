"""
Módulo de exportação para Excel do organizador de dados.

Este módulo contém funções para exportar dados para planilhas Excel.
"""

import os
from typing import List, Dict, Optional
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


def export_to_excel(dados: List[Dict[str, str]], filename: str = "dados_organizados.xlsx", 
                   append: bool = True) -> bool:
    """
    Exporta os dados para uma planilha Excel.
    
    Args:
        dados (List[Dict[str, str]]): Lista de dicionários com os dados
        filename (str): Nome do arquivo Excel
        append (bool): Se True, adiciona dados ao arquivo existente
        
    Returns:
        bool: True se a exportação foi bem-sucedida, False caso contrário
    """
    try:
        if append and os.path.exists(filename):
            workbook = load_workbook(filename)
            worksheet = workbook.active
            # Encontra a próxima linha vazia
            next_row = worksheet.max_row + 1
        else:
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Dados Organizados"
            next_row = 1
            
            # Adiciona cabeçalhos
            _adicionar_cabecalhos(worksheet)
            next_row = 2  # Dados começam na linha 2
        
        # Adiciona os dados
        for item in dados:
            _adicionar_linha_dados(worksheet, item, next_row)
            next_row += 1
        
        # Ajusta formatação
        _ajustar_formatacao(worksheet)
        
        # Salva o arquivo
        workbook.save(filename)
        return True
        
    except Exception as e:
        print(f"Erro ao exportar para Excel: {str(e)}")
        return False


def _adicionar_cabecalhos(worksheet) -> None:
    """
    Adiciona os cabeçalhos da planilha.
    
    Args:
        worksheet: Planilha do openpyxl
    """
    cabecalhos = ["CPF/CNPJ", "Nome", "E-mail", "Celular"]
    
    for col, cabecalho in enumerate(cabecalhos, 1):
        cell = worksheet.cell(row=1, column=col, value=cabecalho)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center")


def _adicionar_linha_dados(worksheet, dados: Dict[str, str], row: int) -> None:
    """
    Adiciona uma linha de dados à planilha.
    
    Args:
        worksheet: Planilha do openpyxl
        dados (Dict[str, str]): Dados da linha
        row (int): Número da linha
    """
    colunas = ["cpf_cnpj", "nome", "email", "celular"]
    
    for col, campo in enumerate(colunas, 1):
        valor = dados.get(campo, "")
        worksheet.cell(row=row, column=col, value=valor)


def _ajustar_formatacao(worksheet) -> None:
    """
    Ajusta a formatação da planilha.
    
    Args:
        worksheet: Planilha do openpyxl
    """
    # Ajusta largura das colunas
    colunas_largura = {
        'A': 15,  # CPF/CNPJ
        'B': 30,  # Nome
        'C': 35,  # E-mail
        'D': 15   # Celular
    }
    
    for coluna, largura in colunas_largura.items():
        worksheet.column_dimensions[coluna].width = largura
    
    # Ajusta altura das linhas
    for row in range(1, worksheet.max_row + 1):
        worksheet.row_dimensions[row].height = 20
    
    # Aplica alinhamento
    for row in worksheet.iter_rows():
        for cell in row:
            cell.alignment = Alignment(horizontal="left", vertical="center")


def criar_planilha_vazia(filename: str = "dados_organizados.xlsx") -> bool:
    """
    Cria uma planilha Excel vazia com cabeçalhos.
    
    Args:
        filename (str): Nome do arquivo Excel
        
    Returns:
        bool: True se criada com sucesso, False caso contrário
    """
    try:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Dados Organizados"
        
        _adicionar_cabecalhos(worksheet)
        _ajustar_formatacao(worksheet)
        
        workbook.save(filename)
        return True
        
    except Exception as e:
        print(f"Erro ao criar planilha vazia: {str(e)}")
        return False


def obter_estatisticas_planilha(filename: str) -> Optional[Dict[str, int]]:
    """
    Obtém estatísticas da planilha Excel.
    
    Args:
        filename (str): Nome do arquivo Excel
        
    Returns:
        Optional[Dict[str, int]]: Estatísticas ou None se erro
    """
    try:
        if not os.path.exists(filename):
            return None
            
        workbook = load_workbook(filename)
        worksheet = workbook.active
        
        total_linhas = worksheet.max_row - 1  # Exclui cabeçalho
        linhas_com_email = 0
        linhas_com_celular = 0
        linhas_completas = 0
        
        for row in range(2, worksheet.max_row + 1):
            email = worksheet.cell(row=row, column=3).value
            celular = worksheet.cell(row=row, column=4).value
            
            if email:
                linhas_com_email += 1
            if celular:
                linhas_com_celular += 1
            if email and celular:
                linhas_completas += 1
        
        return {
            'total_linhas': total_linhas,
            'linhas_com_email': linhas_com_email,
            'linhas_com_celular': linhas_com_celular,
            'linhas_completas': linhas_completas,
            'linhas_incompletas': total_linhas - linhas_completas
        }
        
    except Exception as e:
        print(f"Erro ao obter estatísticas: {str(e)}")
        return None


def limpar_planilha(filename: str) -> bool:
    """
    Limpa todos os dados da planilha, mantendo apenas os cabeçalhos.
    
    Args:
        filename (str): Nome do arquivo Excel
        
    Returns:
        bool: True se limpeza foi bem-sucedida, False caso contrário
    """
    try:
        if not os.path.exists(filename):
            return criar_planilha_vazia(filename)
            
        workbook = load_workbook(filename)
        worksheet = workbook.active
        
        # Remove todas as linhas exceto a primeira (cabeçalho)
        for row in range(worksheet.max_row, 1, -1):
            worksheet.delete_rows(row)
        
        workbook.save(filename)
        return True
        
    except Exception as e:
        print(f"Erro ao limpar planilha: {str(e)}")
        return False


def exportar_apenas_novos_dados(dados: List[Dict[str, str]], filename: str = "dados_organizados.xlsx") -> bool:
    """
    Exporta apenas dados novos que não existem na planilha.
    
    Args:
        dados (List[Dict[str, str]]): Lista de dados a serem adicionados
        filename (str): Nome do arquivo Excel
        
    Returns:
        bool: True se exportação foi bem-sucedida, False caso contrário
    """
    try:
        # Carrega dados existentes
        dados_existentes = set()
        if os.path.exists(filename):
            workbook = load_workbook(filename)
            worksheet = workbook.active
            
            for row in range(2, worksheet.max_row + 1):
                cpf_cnpj = worksheet.cell(row=row, column=1).value
                if cpf_cnpj:
                    dados_existentes.add(cpf_cnpj)
        
        # Filtra apenas dados novos
        dados_novos = [item for item in dados if item.get('cpf_cnpj') not in dados_existentes]
        
        if not dados_novos:
            print("Nenhum dado novo para adicionar.")
            return True
        
        return export_to_excel(dados_novos, filename, append=True)
        
    except Exception as e:
        print(f"Erro ao exportar dados novos: {str(e)}")
        return False
