"""
Organizador de Dados - Exportação e Análise Excel
=================================================

Módulo para exportação incremental, detecção de duplicatas, formatação e análise de dados em planilhas Excel.

Principais recursos:
- Exportação incremental (append) de dados
- Detecção inteligente de duplicatas (CPF/CNPJ e e-mail)
- Formatação automática profissional
- Geração de estatísticas detalhadas
- Validação e limpeza de planilhas

Compatibilidade:
- Suporte a formatos .xlsx (Excel 2007+)
- Compatível com OpenPyXL 3.0+

Desenvolvido por: yagoprssantos
Versão: 2.0.0
Data: 2024
"""

import os
import logging
from typing import List, Dict, Optional, Any
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# Configuração de logging
logger = logging.getLogger(__name__)


def export_to_excel(dados: List[Dict[str, str]], filename: str = "dados_organizados.xlsx", 
                   append: bool = True) -> bool:
    """
    Exporta os dados para uma planilha Excel, criando ou incrementando o arquivo.
    Args:
        dados: Lista de dicionários com os dados
        filename: Nome do arquivo Excel
        append: Se True, adiciona dados ao arquivo existente
    Returns:
        bool: True se a exportação foi bem-sucedida, False caso contrário
    """
    try:
        if append and os.path.exists(filename):
            workbook = load_workbook(filename)
            worksheet = workbook.active
            # Encontra a próxima linha vazia
            next_row = worksheet.max_row + 1  # type: ignore[attr-defined]
        else:
            workbook = Workbook()
            worksheet = workbook.active
            worksheet.title = "Dados Organizados"  # type: ignore[attr-defined]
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
    Adiciona os cabeçalhos da planilha com formatação profissional.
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
        dados: Dados da linha
        row: Número da linha
    """
    colunas = ["cpf_cnpj", "nome", "email", "celular"]
    
    for col, campo in enumerate(colunas, 1):
        valor = dados.get(campo, "")
        worksheet.cell(row=row, column=col, value=valor)


def _ajustar_formatacao(worksheet) -> None:
    """
    Ajusta a formatação da planilha (largura, altura, alinhamento).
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
    Cria uma planilha Excel vazia com cabeçalhos e formatação.
    Args:
        filename: Nome do arquivo Excel
    Returns:
        bool: True se criada com sucesso, False caso contrário
    """
    try:
        workbook = Workbook()
        worksheet = workbook.active
        worksheet.title = "Dados Organizados"  # type: ignore[attr-defined]
        _adicionar_cabecalhos(worksheet)
        _ajustar_formatacao(worksheet)
        workbook.save(filename)
        return True
    except Exception as e:
        print(f"Erro ao criar planilha vazia: {str(e)}")
        return False


def obter_estatisticas_planilha(filename: str) -> Optional[Dict[str, int]]:
    """
    Obtém estatísticas da planilha Excel (totais, completos, incompletos).
    Args:
        filename: Nome do arquivo Excel
    Returns:
        Optional[Dict[str, int]]: Estatísticas ou None se erro
    """
    try:
        if not os.path.exists(filename):
            return None
        workbook = load_workbook(filename)
        worksheet = workbook.active
        total_linhas = worksheet.max_row - 1  # type: ignore[attr-defined]  # Exclui cabeçalho
        linhas_com_email = 0
        linhas_com_celular = 0
        linhas_completas = 0
        for row in range(2, worksheet.max_row + 1):  # type: ignore[attr-defined]
            email = worksheet.cell(row=row, column=3).value  # type: ignore[attr-defined]
            celular = worksheet.cell(row=row, column=4).value  # type: ignore[attr-defined]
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
        filename: Nome do arquivo Excel
    Returns:
        bool: True se limpeza foi bem-sucedida, False caso contrário
    """
    try:
        if not os.path.exists(filename):
            return criar_planilha_vazia(filename)
            
        workbook = load_workbook(filename)
        worksheet = workbook.active
        
        # Remove todas as linhas exceto a primeira (cabeçalho)
        for row in range(worksheet.max_row, 1, -1):  # type: ignore[attr-defined]
            worksheet.delete_rows(row)  # type: ignore[attr-defined]
        
        workbook.save(filename)
        return True
        
    except Exception as e:
        print(f"Erro ao limpar planilha: {str(e)}")
        return False


def detectar_duplicatas(dados: List[Dict[str, str]], filename: str) -> Dict[str, List[Dict]]:
    """
    Detecta duplicatas baseado em CPF/CNPJ ou e-mail em relação ao Excel.
    Args:
        dados: Dados a serem verificados
        filename: Nome do arquivo Excel
    Returns:
        Dict[str, List[Dict]]: Dicionário com duplicatas encontradas e dados novos
    """
    try:
        dados_existentes = {}
        duplicatas = []
        
        # Carrega dados existentes da planilha
        if os.path.exists(filename):
            workbook = load_workbook(filename)
            worksheet = workbook.active
            
            for row in range(2, worksheet.max_row + 1):  # type: ignore[attr-defined]
                cpf_cnpj = worksheet.cell(row=row, column=1).value or ""  # type: ignore[attr-defined]
                email = worksheet.cell(row=row, column=3).value or ""  # type: ignore[attr-defined]
                
                if cpf_cnpj:
                    dados_existentes[cpf_cnpj] = row
                if email:
                    dados_existentes[email] = row
        
        # Verifica cada novo dado
        dados_novos = []
        for item in dados:
            cpf_cnpj = item.get('cpf_cnpj', '')
            email = item.get('email', '')
            
            # Verifica duplicatas por CPF/CNPJ ou e-mail
            eh_duplicata = False
            if cpf_cnpj and cpf_cnpj in dados_existentes:
                duplicatas.append({
                    'dado': item,
                    'motivo': f"CPF/CNPJ {cpf_cnpj} já existe",
                    'linha_existente': dados_existentes[cpf_cnpj]
                })
                eh_duplicata = True
            elif email and email in dados_existentes:
                duplicatas.append({
                    'dado': item,
                    'motivo': f"E-mail {email} já existe",
                    'linha_existente': dados_existentes[email]
                })
                eh_duplicata = True
            
            if not eh_duplicata:
                dados_novos.append(item)
        
        return {
            'dados_novos': dados_novos,
            'duplicatas': duplicatas
        }
        
    except Exception as e:
        print(f"Erro ao detectar duplicatas: {str(e)}")
        return {'dados_novos': dados, 'duplicatas': []}


def exportar_apenas_novos_dados(dados: List[Dict[str, str]], filename: str = "dados_organizados.xlsx") -> Dict[str, Any]:
    """
    Exporta apenas dados novos (não duplicados) para a planilha.
    Args:
        dados: Lista de dados a serem adicionados
        filename: Nome do arquivo Excel
    Returns:
        Dict[str, any]: Resultado da exportação com estatísticas
    """
    try:
        resultado_duplicatas = detectar_duplicatas(dados, filename)
        dados_novos = resultado_duplicatas['dados_novos']
        duplicatas = resultado_duplicatas['duplicatas']
        
        if not dados_novos and not duplicatas:
            return {
                'sucesso': True,
                'dados_adicionados': 0,
                'duplicatas_encontradas': 0,
                'mensagem': "Nenhum dado para processar."
            }
        
        # Exporta apenas dados novos
        sucesso_export = True
        if dados_novos:
            sucesso_export = export_to_excel(dados_novos, filename, append=True)
        
        return {
            'sucesso': sucesso_export,
            'dados_adicionados': len(dados_novos),
            'duplicatas_encontradas': len(duplicatas),
            'duplicatas': duplicatas,
            'mensagem': f"{len(dados_novos)} novos dados adicionados. {len(duplicatas)} duplicatas ignoradas."
        }
        
    except Exception as e:
        return {
            'sucesso': False,
            'dados_adicionados': 0,
            'duplicatas_encontradas': 0,
            'mensagem': f"Erro ao exportar dados novos: {str(e)}"
        }
