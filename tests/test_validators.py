"""
Testes unitários para o módulo validators.py
"""

import unittest
import sys
import os

# Adiciona o diretório src ao path
sys.path.append(os.path.join(os.path.dirname(__file__), '..', 'src'))

from validators import is_cpf_cnpj, is_email, is_celular, normalizar_celular, normalizar_cpf_cnpj


class TestValidators(unittest.TestCase):
    """Testes para as funções de validação."""
    
    def test_is_cpf_cnpj_validos(self):
        """Testa CPFs e CNPJs válidos."""
        # CPFs válidos
        self.assertTrue(is_cpf_cnpj("123.456.789-09"))
        self.assertTrue(is_cpf_cnpj("12345678909"))
        self.assertTrue(is_cpf_cnpj("111.444.777-35"))
        
        # CNPJs válidos
        self.assertTrue(is_cpf_cnpj("11.222.333/0001-81"))
        self.assertTrue(is_cpf_cnpj("11222333000181"))
        self.assertTrue(is_cpf_cnpj("12.345.678/0001-95"))
    
    def test_is_cpf_cnpj_invalidos(self):
        """Testa CPFs e CNPJs inválidos."""
        # CPFs inválidos
        self.assertFalse(is_cpf_cnpj("111.111.111-11"))
        self.assertFalse(is_cpf_cnpj("123.456.789-00"))
        self.assertFalse(is_cpf_cnpj("12345678900"))
        self.assertFalse(is_cpf_cnpj("123456789"))
        self.assertFalse(is_cpf_cnpj(""))
        self.assertFalse(is_cpf_cnpj("abc.def.ghi-jk"))
        
        # CNPJs inválidos
        self.assertFalse(is_cpf_cnpj("11.111.111/1111-11"))
        self.assertFalse(is_cpf_cnpj("12.345.678/0001-00"))
        self.assertFalse(is_cpf_cnpj("1234567890123"))
    
    def test_is_email_validos(self):
        """Testa e-mails válidos."""
        self.assertTrue(is_email("teste@email.com"))
        self.assertTrue(is_email("usuario.nome@dominio.com.br"))
        self.assertTrue(is_email("teste+tag@email.org"))
        self.assertTrue(is_email("123@456.789"))
    
    def test_is_email_invalidos(self):
        """Testa e-mails inválidos."""
        self.assertFalse(is_email("email@"))
        self.assertFalse(is_email("@email.com"))
        self.assertFalse(is_email("email.com"))
        self.assertFalse(is_email("email@.com"))
        self.assertFalse(is_email(""))
        self.assertFalse(is_email("email sem @"))
    
    def test_is_celular_validos(self):
        """Testa celulares válidos."""
        self.assertTrue(is_celular("(61) 99999-9999"))
        self.assertTrue(is_celular("61999999999"))
        self.assertTrue(is_celular("+55 61 99999-9999"))
        self.assertTrue(is_celular("61 99999-9999"))
        self.assertTrue(is_celular("(11) 97777-7777"))
        self.assertTrue(is_celular("11977777777"))
    
    def test_is_celular_invalidos(self):
        """Testa celulares inválidos."""
        self.assertFalse(is_celular("(61) 88888-8888"))  # Fixo
        self.assertFalse(is_celular("61888888888"))  # Fixo
        self.assertFalse(is_celular("123456789"))
        self.assertFalse(is_celular(""))
        self.assertFalse(is_celular("abc-def-ghij"))
    
    def test_normalizar_celular(self):
        """Testa normalização de celular."""
        self.assertEqual(normalizar_celular("(61) 99999-9999"), "(61) 99999-9999")
        self.assertEqual(normalizar_celular("61999999999"), "(61) 99999-9999")
        self.assertEqual(normalizar_celular("+55 61 99999-9999"), "(61) 99999-9999")
        self.assertEqual(normalizar_celular("61 99999-9999"), "(61) 99999-9999")
        self.assertEqual(normalizar_celular("6199999999"), "(61) 99999-9999")
        self.assertEqual(normalizar_celular(""), "")
        self.assertEqual(normalizar_celular("(61) 88888-8888"), "")  # Fixo inválido
    
    def test_normalizar_cpf_cnpj(self):
        """Testa normalização de CPF/CNPJ."""
        self.assertEqual(normalizar_cpf_cnpj("123.456.789-09"), "12345678909")
        self.assertEqual(normalizar_cpf_cnpj("12345678909"), "12345678909")
        self.assertEqual(normalizar_cpf_cnpj("11.222.333/0001-81"), "11222333000181")
        self.assertEqual(normalizar_cpf_cnpj("11222333000181"), "11222333000181")
        self.assertEqual(normalizar_cpf_cnpj(""), "")


if __name__ == '__main__':
    unittest.main()
