"""
Organizador de Dados - Validação e Normalização
===============================================

Módulo com funções para validar e normalizar dados pessoais brasileiros (CPF, CNPJ, e-mail, celular).

Principais recursos:
- Validação de CPF e CNPJ com algoritmos oficiais
- Validação de e-mails com regex robusto
- Validação de celulares brasileiros (formato nacional)
- Normalização automática de formatos

Desenvolvido por: yagoprssantos
Versão: 2.0.0
Data: 2024
"""

import re
import logging
from typing import Optional

# Configuração de logging
logger = logging.getLogger(__name__)


def is_cpf_cnpj(valor: str) -> bool:
    """
    Verifica se o valor é um CPF ou CNPJ válido em termos de formato e dígitos.
    Args:
        valor: String a ser validada
    Returns:
        True se for um CPF/CNPJ válido, False caso contrário
    """
    if not valor:
        return False
    
    # Remove todos os caracteres não numéricos
    numeros = re.sub(r'[^0-9]', '', valor)
    
    # Verifica se tem 11 dígitos (CPF) ou 14 dígitos (CNPJ)
    if len(numeros) not in [11, 14]:
        return False
    
    # Verifica se não são todos os dígitos iguais
    if len(set(numeros)) == 1:
        return False
    
    # Validação básica de CPF
    if len(numeros) == 11:
        return _validar_cpf(numeros)
    
    # Validação básica de CNPJ
    elif len(numeros) == 14:
        return _validar_cnpj(numeros)
    
    return False


def _validar_cpf(cpf: str) -> bool:
    """
    Valida um CPF usando o algoritmo oficial.
    Args:
        cpf: CPF com 11 dígitos numéricos
    Returns:
        True se o CPF for válido, False caso contrário
    """
    if len(cpf) != 11:
        return False
    
    # Calcula o primeiro dígito verificador
    soma = 0
    for i in range(9):
        soma += int(cpf[i]) * (10 - i)
    
    resto = soma % 11
    digito1 = 0 if resto < 2 else 11 - resto
    
    if int(cpf[9]) != digito1:
        return False
    
    # Calcula o segundo dígito verificador
    soma = 0
    for i in range(10):
        soma += int(cpf[i]) * (11 - i)
    
    resto = soma % 11
    digito2 = 0 if resto < 2 else 11 - resto
    
    return int(cpf[10]) == digito2


def _validar_cnpj(cnpj: str) -> bool:
    """
    Valida um CNPJ usando o algoritmo oficial.
    Args:
        cnpj: CNPJ com 14 dígitos numéricos
    Returns:
        True se o CNPJ for válido, False caso contrário
    """
    if len(cnpj) != 14:
        return False
    
    # Calcula o primeiro dígito verificador
    sequencia1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    soma = sum(int(cnpj[i]) * sequencia1[i] for i in range(12))
    resto = soma % 11
    digito1 = 0 if resto < 2 else 11 - resto
    
    if int(cnpj[12]) != digito1:
        return False
    
    # Calcula o segundo dígito verificador
    sequencia2 = [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    soma = sum(int(cnpj[i]) * sequencia2[i] for i in range(13))
    resto = soma % 11
    digito2 = 0 if resto < 2 else 11 - resto
    
    return int(cnpj[13]) == digito2


def is_email(valor: str) -> bool:
    """
    Verifica se o valor é um e-mail válido.
    Args:
        valor: String a ser validada
    Returns:
        True se for um e-mail válido, False caso contrário
    """
    if not valor:
        return False
    
    # Padrão regex para validação de e-mail (mais flexível)
    padrao = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z0-9]{2,}$'
    
    return bool(re.match(padrao, valor.strip()))


def is_celular(valor: str) -> bool:
    """
    Verifica se o valor corresponde a um número de celular brasileiro válido.
    Aceita formatos como:
        (61) 99999-9999, 61999999999, +55 61 99999-9999, 61 99999-9999
    Args:
        valor: String a ser validada
    Returns:
        True se for um celular válido, False caso contrário
    """
    if not valor:
        return False
    
    # Remove todos os caracteres não numéricos
    numeros = re.sub(r'[^0-9]', '', valor)
    
    # Se tem 13 dígitos, remove o código do país (55)
    if len(numeros) == 13 and numeros.startswith('55'):
        numeros = numeros[2:]
    
    # Verifica se tem 10 ou 11 dígitos (com DDD)
    if len(numeros) not in [10, 11]:
        return False
    
    # Se tem 11 dígitos, verifica se o terceiro dígito é 9 (celular)
    if len(numeros) == 11:
        return numeros[2] == '9'  # Terceiro dígito deve ser 9 para celular
    
    # Se tem 10 dígitos, verifica se o terceiro dígito é 9 (celular)
    if len(numeros) == 10:
        return numeros[2] == '9'  # Terceiro dígito deve ser 9 para celular
    
    return False


def normalizar_celular(celular: str) -> str:
    """
    Normaliza um número de celular para o formato (XX) 9XXXX-XXXX.
    Args:
        celular: Número de celular em qualquer formato
    Returns:
        Celular normalizado ou string vazia se inválido
    """
    if not is_celular(celular):
        return ""
    
    # Remove todos os caracteres não numéricos
    numeros = re.sub(r'[^0-9]', '', celular)
    
    # Se tem 13 dígitos, remove o código do país (55)
    if len(numeros) == 13 and numeros.startswith('55'):
        numeros = numeros[2:]
    
    # Se tem 11 dígitos, assume que já tem o 9
    if len(numeros) == 11:
        ddd = numeros[:2]
        numero = numeros[2:]
        return f"({ddd}) {numero[:5]}-{numero[5:]}"
    
    # Se tem 10 dígitos, adiciona o 9
    elif len(numeros) == 10:
        ddd = numeros[:2]
        numero = numeros[2:]
        return f"({ddd}) 9{numero[:4]}-{numero[4:]}"
    
    return ""


def normalizar_cpf_cnpj(valor: str) -> str:
    """
    Normaliza um CPF/CNPJ removendo formatação e mantendo apenas números.
    Args:
        valor: CPF/CNPJ com ou sem formatação
    Returns:
        CPF/CNPJ apenas com números
    """
    if not valor:
        return ""
    
    # Remove todos os caracteres não numéricos
    numeros = re.sub(r'[^0-9]', '', valor)
    
    return numeros
