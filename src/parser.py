"""
Organizador de Dados - Parser de Texto
======================================

Módulo responsável por processar texto bruto e extrair dados estruturados de forma flexível.

Principais recursos:
- Processamento de texto com separadores variados (tabs, espaços, pipes)
- Detecção automática de CPF/CNPJ, e-mails, celulares e nomes
- Validação em tempo real dos dados extraídos
- Suporte a dados sem CPF (nome + e-mail)
- Geração de estatísticas de processamento

Formatos aceitos:
- Formato completo: CPF/CNPJ | Nome | E-mail | Celular
- Formato simples: Nome | E-mail
- Separadores: tabulação, múltiplos espaços, pipes

Desenvolvido por: yagoprssantos
Versão: 2.0.0
Data: 2024
"""

import re
import logging
from typing import List, Dict, Optional

# Configuração de logging
logger = logging.getLogger(__name__)

try:
    from .validators import is_cpf_cnpj, is_email, is_celular, normalizar_celular, normalizar_cpf_cnpj
except ImportError:
    from validators import is_cpf_cnpj, is_email, is_celular, normalizar_celular, normalizar_cpf_cnpj


def parse_input(texto: str) -> List[Dict[str, str]]:
    """
    Processa o texto de entrada e retorna os dados estruturados.
    Cada linha é processada para extrair CPF/CNPJ, nome, e-mail e celular.
    Args:
        texto: Texto bruto contendo dados separados por tabulação, múltiplos espaços ou pipes.
    Returns:
        Lista de dicionários com os dados organizados (chaves: 'cpf_cnpj', 'nome', 'email', 'celular').
    """
    # Validação de entrada
    if not isinstance(texto, str):
        raise TypeError("O parâmetro 'texto' deve ser uma string")
        
    if not texto or not texto.strip():
        logger.info("Texto de entrada vazio ou apenas espaços")
        return []
    
    # Limpeza inicial do texto
    texto_limpo = _limpar_texto(texto)
    linhas = texto_limpo.split('\n')
    
    dados_organizados = []
    linhas_processadas = 0
    linhas_com_erro = 0
    
    logger.info(f"Iniciando processamento de {len(linhas)} linhas")
    
    for i, linha in enumerate(linhas, 1):
        linha = linha.strip()
        if not linha:
            continue
            
        try:
            dados_linha = _processar_linha(linha)
            if dados_linha:
                dados_organizados.append(dados_linha)
                linhas_processadas += 1
            else:
                logger.warning(f"Linha {i} não atende aos critérios mínimos: {linha[:50]}...")
        except Exception as e:
            linhas_com_erro += 1
            logger.error(f"Erro ao processar linha {i}: {linha[:50]}... - {str(e)}")
            continue
    
    logger.info(f"Processamento concluído: {linhas_processadas} válidas, "
               f"{linhas_com_erro} com erro, {len(dados_organizados)} no resultado final")
    
    return dados_organizados


def _processar_linha(linha: str) -> Optional[Dict[str, str]]:
    """
    Processa uma única linha e extrai os dados estruturados.
    Args:
        linha: Linha de texto a ser processada
    Returns:
        Dicionário com os dados ou None se inválida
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
    
    # Valida se tem pelo menos nome e (CPF/CNPJ ou e-mail)
    # Agora aceita dados sem CPF se tiver email
    if not nome:
        return None
    
    if not cpf_cnpj and not email:
        return None
    
    return {
        'cpf_cnpj': cpf_cnpj,
        'nome': nome,
        'email': email,
        'celular': celular
    }


def _limpar_texto(texto: str) -> str:
    """
    Limpa e normaliza o texto de entrada, removendo linhas e espaços extras.
    Args:
        texto: Texto a ser limpo
    Returns:
        Texto limpo e normalizado
    """
    # Remove quebras de linha extras
    texto = re.sub(r'\n\s*\n', '\n', texto)
    
    # Remove espaços extras no início e fim de cada linha
    linhas = texto.split('\n')
    linhas_limpas = [linha.strip() for linha in linhas if linha.strip()]
    
    return '\n'.join(linhas_limpas)


def validar_dados_entrada(dados: List[Dict[str, str]]) -> Dict[str, int]:
    """
    Valida os dados processados e retorna estatísticas de completude.
    Args:
        dados: Lista de dados processados
    Returns:
        Estatísticas de validação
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
    Extrai todos os dados de cada tipo do texto (CPF/CNPJ, e-mails, celulares, nomes).
    Args:
        texto: Texto de entrada
    Returns:
        Dicionário com listas de cada tipo de dado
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
