"""
Organizador de Dados - Módulo principal

Este módulo contém as classes e funções principais para organizar dados de texto
em planilhas Excel de forma estruturada e confiável.
"""

from .validators import is_cpf_cnpj, is_email, is_celular, normalizar_celular, normalizar_cpf_cnpj
from .parser import parse_input, validar_dados_entrada, extrair_dados_por_tipo
from .excel_exporter import export_to_excel, criar_planilha_vazia, obter_estatisticas_planilha

__version__ = "1.0.0"
__author__ = "Organizador de Dados"
__description__ = "Ferramenta para organizar dados de texto em planilhas Excel"

__all__ = [
    'is_cpf_cnpj',
    'is_email', 
    'is_celular',
    'normalizar_celular',
    'normalizar_cpf_cnpj',
    'parse_input',
    'validar_dados_entrada',
    'extrair_dados_por_tipo',
    'export_to_excel',
    'criar_planilha_vazia',
    'obter_estatisticas_planilha'
]
