"""
Testes unitários para o módulo parser.py
"""

import unittest
import sys
import os

# Adiciona o diretório src ao path
sys.path.append(os.path.join(os.path.dirname(__file__), '..', 'src'))

from parser import parse_input, validar_dados_entrada


class TestParser(unittest.TestCase):
    """Testes para as funções de parsing."""
    
    def test_parse_input_completo(self):
        """Testa parsing de dados completos."""
        texto = """123.456.789-09	João Silva	joao@email.com	(61) 99999-9999
987.654.321-00	Maria Santos	maria@email.com	(11) 97777-7777"""
        
        resultado = parse_input(texto)
        
        self.assertEqual(len(resultado), 2)
        self.assertEqual(resultado[0]['cpf_cnpj'], '12345678909')
        self.assertEqual(resultado[0]['nome'], 'João Silva')
        self.assertEqual(resultado[0]['email'], 'joao@email.com')
        self.assertEqual(resultado[0]['celular'], '(61) 99999-9999')
        
        self.assertEqual(resultado[1]['cpf_cnpj'], '98765432100')
        self.assertEqual(resultado[1]['nome'], 'Maria Santos')
        self.assertEqual(resultado[1]['email'], 'maria@email.com')
        self.assertEqual(resultado[1]['celular'], '(11) 97777-7777')
    
    def test_parse_input_incompleto(self):
        """Testa parsing de dados incompletos."""
        texto = """123.456.789-09	João Silva
987.654.321-00	Maria Santos	maria@email.com
111.444.777-35	Pedro Costa		(11) 97777-7777"""
        
        resultado = parse_input(texto)
        
        self.assertEqual(len(resultado), 3)
        
        # Primeiro registro - apenas CPF e nome
        self.assertEqual(resultado[0]['cpf_cnpj'], '12345678909')
        self.assertEqual(resultado[0]['nome'], 'João Silva')
        self.assertEqual(resultado[0]['email'], '')
        self.assertEqual(resultado[0]['celular'], '')
        
        # Segundo registro - CPF, nome e email
        self.assertEqual(resultado[1]['cpf_cnpj'], '98765432100')
        self.assertEqual(resultado[1]['nome'], 'Maria Santos')
        self.assertEqual(resultado[1]['email'], 'maria@email.com')
        self.assertEqual(resultado[1]['celular'], '')
        
        # Terceiro registro - CPF, nome e celular
        self.assertEqual(resultado[2]['cpf_cnpj'], '11144477735')
        self.assertEqual(resultado[2]['nome'], 'Pedro Costa')
        self.assertEqual(resultado[2]['email'], '')
        self.assertEqual(resultado[2]['celular'], '(11) 97777-7777')
    
    def test_parse_input_espacos_multiplos(self):
        """Testa parsing com múltiplos espaços."""
        texto = """123.456.789-09    João Silva    joao@email.com    (61) 99999-9999
987.654.321-00    Maria Santos    maria@email.com    (11) 97777-7777"""
        
        resultado = parse_input(texto)
        
        self.assertEqual(len(resultado), 2)
        self.assertEqual(resultado[0]['cpf_cnpj'], '12345678909')
        self.assertEqual(resultado[0]['nome'], 'João Silva')
        self.assertEqual(resultado[0]['email'], 'joao@email.com')
        self.assertEqual(resultado[0]['celular'], '(61) 99999-9999')
    
    def test_parse_input_vazio(self):
        """Testa parsing de texto vazio."""
        self.assertEqual(parse_input(""), [])
        self.assertEqual(parse_input("   "), [])
        self.assertEqual(parse_input("\n\n"), [])
    
    def test_parse_input_linhas_vazias(self):
        """Testa parsing com linhas vazias."""
        texto = """123.456.789-09	João Silva	joao@email.com	(61) 99999-9999

987.654.321-00	Maria Santos	maria@email.com	(11) 88888-8888

"""
        
        resultado = parse_input(texto)
        
        self.assertEqual(len(resultado), 2)
        self.assertEqual(resultado[0]['cpf_cnpj'], '12345678909')
        self.assertEqual(resultado[1]['cpf_cnpj'], '98765432100')
    
    def test_parse_input_dados_invalidos(self):
        """Testa parsing com dados inválidos."""
        texto = """abc.def.ghi-jk	João Silva	joao@email.com	(61) 99999-9999
123.456.789-09	joao@email.com	(61) 99999-9999
123.456.789-09	João Silva	email-invalido	(61) 99999-9999"""
        
        resultado = parse_input(texto)
        
        # Dois registros devem ser válidos (segundo e terceiro)
        self.assertEqual(len(resultado), 2)
        self.assertEqual(resultado[0]['cpf_cnpj'], '12345678909')
        self.assertEqual(resultado[0]['nome'], 'joao@email.com')  # Primeiro campo válido
        self.assertEqual(resultado[1]['cpf_cnpj'], '12345678909')
        self.assertEqual(resultado[1]['nome'], 'João Silva')
    
    def test_validar_dados_entrada(self):
        """Testa validação de dados de entrada."""
        dados = [
            {'cpf_cnpj': '12345678909', 'nome': 'João', 'email': 'joao@email.com', 'celular': '(61) 99999-9999'},
            {'cpf_cnpj': '98765432100', 'nome': 'Maria', 'email': '', 'celular': '(11) 88888-8888'},
            {'cpf_cnpj': '55566677788', 'nome': 'Pedro', 'email': 'pedro@email.com', 'celular': ''},
            {'cpf_cnpj': '11122233344', 'nome': 'Ana', 'email': '', 'celular': ''}
        ]
        
        stats = validar_dados_entrada(dados)
        
        self.assertEqual(stats['total_linhas'], 4)
        self.assertEqual(stats['linhas_com_email'], 2)
        self.assertEqual(stats['linhas_com_celular'], 2)
        self.assertEqual(stats['linhas_completas'], 1)
        self.assertEqual(stats['linhas_incompletas'], 3)


if __name__ == '__main__':
    unittest.main()
