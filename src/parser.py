"""
Módulo de parsing de texto para o organizador de dados.

Este módulo contém funções para processar texto bruto e extrair dados estruturados.
"""

import re
from typing import List, Dict, Optional
try:
    from .validators import is_cpf_cnpj, is_email, is_celular, normalizar_celular, normalizar_cpf_cnpj
except ImportError:
    from validators import is_cpf_cnpj, is_email, is_celular, normalizar_celular, normalizar_cpf_cnpj


def parse_input(texto: str) -> List[Dict[str, str]]:
    """
    Processa o texto de entrada e retorna os dados estruturados.
    
    Args:
        texto (str): Texto bruto contendo dados separados por tabulação ou espaços
        
    Returns:
        List[Dict[str, str]]: Lista de dicionários com os dados organizados
    """
    if not texto or not texto.strip():
        return []
    
    linhas = texto.strip().split('\n')
    dados_organizados = []
    
    for linha in linhas:
        linha = linha.strip()
        if not linha:
            continue
            
        try:
            dados_linha = _processar_linha(linha)
            if dados_linha:
                dados_organizados.append(dados_linha)
        except Exception as e:
            print(f"Erro ao processar linha: {linha[:50]}... - {str(e)}")
            continue
    
    return dados_organizados


def _processar_linha(linha: str) -> Optional[Dict[str, str]]:
    """
    Processa uma única linha e extrai os dados estruturados.
    
    Args:
        linha (str): Linha de texto a ser processada
        
    Returns:
        Optional[Dict[str, str]]: Dicionário com os dados ou None se inválida
    """
    # Divide a linha por tabulações ou múltiplos espaços
    campos = re.split(r'\t+|\s{2,}', linha)
    
    # Remove espaços extras de cada campo
    campos = [campo.strip() for campo in campos if campo.strip()]
    
    if len(campos) < 2:
        return None
    
    # Identifica cada tipo de dado
    cpf_cnpj = ""
    nome = ""
    email = ""
    celular = ""
    
    # Procura por CPF/CNPJ
    for campo in campos:
        if is_cpf_cnpj(campo):
            cpf_cnpj = normalizar_cpf_cnpj(campo)
            break
    
    # Procura por e-mail
    for campo in campos:
        if is_email(campo):
            email = campo.strip()
            break
    
    # Procura por celular
    for campo in campos:
        if is_celular(campo):
            celular = normalizar_celular(campo)
            break
    
    # Identifica o nome (primeiro campo que não é CPF/CNPJ, e-mail ou celular)
    for campo in campos:
        if (campo != cpf_cnpj and 
            campo != email and 
            campo != celular and 
            not is_cpf_cnpj(campo) and 
            not is_email(campo) and 
            not is_celular(campo)):
            nome = campo.strip()
            break
    
    # Se não encontrou nome, tenta usar o primeiro campo que não seja CPF/CNPJ
    if not nome:
        for campo in campos:
            if not is_cpf_cnpj(campo):
                nome = campo.strip()
                break
    
    # Valida se tem pelo menos CPF/CNPJ e nome
    if not cpf_cnpj or not nome:
        return None
    
    return {
        'cpf_cnpj': cpf_cnpj,
        'nome': nome,
        'email': email,
        'celular': celular
    }


def _limpar_texto(texto: str) -> str:
    """
    Limpa e normaliza o texto de entrada.
    
    Args:
        texto (str): Texto a ser limpo
        
    Returns:
        str: Texto limpo e normalizado
    """
    # Remove quebras de linha extras
    texto = re.sub(r'\n\s*\n', '\n', texto)
    
    # Remove espaços extras no início e fim de cada linha
    linhas = texto.split('\n')
    linhas_limpas = [linha.strip() for linha in linhas if linha.strip()]
    
    return '\n'.join(linhas_limpas)


def validar_dados_entrada(dados: List[Dict[str, str]]) -> Dict[str, int]:
    """
    Valida os dados processados e retorna estatísticas.
    
    Args:
        dados (List[Dict[str, str]]): Lista de dados processados
        
    Returns:
        Dict[str, int]: Estatísticas de validação
    """
    total_linhas = len(dados)
    linhas_com_email = sum(1 for item in dados if item.get('email'))
    linhas_com_celular = sum(1 for item in dados if item.get('celular'))
    linhas_completas = sum(1 for item in dados if item.get('email') and item.get('celular'))
    
    return {
        'total_linhas': total_linhas,
        'linhas_com_email': linhas_com_email,
        'linhas_com_celular': linhas_com_celular,
        'linhas_completas': linhas_completas,
        'linhas_incompletas': total_linhas - linhas_completas
    }


def extrair_dados_por_tipo(texto: str) -> Dict[str, List[str]]:
    """
    Extrai todos os dados de cada tipo do texto.
    
    Args:
        texto (str): Texto de entrada
        
    Returns:
        Dict[str, List[str]]: Dicionário com listas de cada tipo de dado
    """
    linhas = texto.strip().split('\n')
    cpf_cnpjs = []
    emails = []
    celulares = []
    nomes = []
    
    for linha in linhas:
        linha = linha.strip()
        if not linha:
            continue
            
        campos = re.split(r'\t+|\s{2,}', linha)
        campos = [campo.strip() for campo in campos if campo.strip()]
        
        for campo in campos:
            if is_cpf_cnpj(campo):
                cpf_cnpjs.append(normalizar_cpf_cnpj(campo))
            elif is_email(campo):
                emails.append(campo.strip())
            elif is_celular(campo):
                celulares.append(normalizar_celular(campo))
            elif not any([is_cpf_cnpj(campo), is_email(campo), is_celular(campo)]):
                nomes.append(campo.strip())
    
    return {
        'cpf_cnpjs': list(set(cpf_cnpjs)),
        'emails': list(set(emails)),
        'celulares': list(set(celulares)),
        'nomes': list(set(nomes))
    }
