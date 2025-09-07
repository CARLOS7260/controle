"""
Testes básicos para o Sistema PerfilLine
"""
import unittest
import tempfile
import os
import sys
from datetime import datetime

# Adicionar o diretório atual ao path
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from app import app, db, Material, Item, Cliente, Projeto
from app import sanitize_input, validate_float, validate_required_fields

class PerfilLineTestCase(unittest.TestCase):
    """Classe base para testes do sistema PerfilLine"""
    
    def setUp(self):
        """Configuração inicial para cada teste"""
        # Configurar banco de teste em memória
        app.config['TESTING'] = True
        app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///:memory:'
        app.config['WTF_CSRF_ENABLED'] = False
        
        self.app = app.test_client()
        self.app_context = app.app_context()
        self.app_context.push()
        
        # Criar tabelas
        db.create_all()
        
    def tearDown(self):
        """Limpeza após cada teste"""
        db.session.remove()
        db.drop_all()
        self.app_context.pop()
    
    def test_sanitize_input(self):
        """Testa a função de sanitização de input"""
        # Teste com caracteres perigosos
        self.assertEqual(sanitize_input('<script>alert("xss")</script>'), 'scriptalert(xss)/script')
        self.assertEqual(sanitize_input('"test"'), 'test')
        self.assertEqual(sanitize_input("'test'"), 'test')
        
        # Teste com texto normal
        self.assertEqual(sanitize_input('Material Aço'), 'Material Aço')
        self.assertEqual(sanitize_input(''), '')
        self.assertEqual(sanitize_input(None), '')
    
    def test_validate_float(self):
        """Testa a função de validação de float"""
        # Testes válidos
        val, error = validate_float('10.5')
        self.assertEqual(val, 10.5)
        self.assertIsNone(error)
        
        val, error = validate_float('10,5')
        self.assertEqual(val, 10.5)
        self.assertIsNone(error)
        
        val, error = validate_float(15.0)
        self.assertEqual(val, 15.0)
        self.assertIsNone(error)
        
        # Testes inválidos
        val, error = validate_float('abc')
        self.assertIsNone(val)
        self.assertIsNotNone(error)
        
        val, error = validate_float('-5')
        self.assertIsNone(val)
        self.assertIsNotNone(error)
        
        val, error = validate_float('0')
        self.assertEqual(val, 0.0)
        self.assertIsNone(error)
    
    def test_validate_required_fields(self):
        """Testa a função de validação de campos obrigatórios"""
        data = {'nome': 'Teste', 'codigo': '', 'descricao': '   '}
        missing = validate_required_fields(data, ['nome', 'codigo', 'descricao'])
        self.assertEqual(len(missing), 2)
        self.assertIn('codigo', missing)
        self.assertIn('descricao', missing)
        
        data = {'nome': 'Teste', 'codigo': '123', 'descricao': 'Descrição'}
        missing = validate_required_fields(data, ['nome', 'codigo', 'descricao'])
        self.assertEqual(len(missing), 0)
    
    def test_material_creation(self):
        """Testa a criação de material"""
        material = Material(
            codigo='MAT001',
            descricao='Material de Teste',
            quantidade=10.0,
            unidade='UN'
        )
        db.session.add(material)
        db.session.commit()
        
        # Verificar se foi criado
        saved_material = Material.query.filter_by(codigo='MAT001').first()
        self.assertIsNotNone(saved_material)
        self.assertEqual(saved_material.descricao, 'Material de Teste')
        self.assertEqual(saved_material.quantidade, 10.0)
    
    def test_item_creation(self):
        """Testa a criação de item"""
        item = Item(
            codigo='ITEM001',
            descricao='Item de Teste',
            unidade='UN',
            peso=2.5
        )
        db.session.add(item)
        db.session.commit()
        
        # Verificar se foi criado
        saved_item = Item.query.filter_by(codigo='ITEM001').first()
        self.assertIsNotNone(saved_item)
        self.assertEqual(saved_item.descricao, 'Item de Teste')
        self.assertEqual(saved_item.peso, 2.5)
    
    def test_cliente_projeto_relationship(self):
        """Testa o relacionamento cliente-projeto"""
        cliente = Cliente(nome='Cliente Teste')
        db.session.add(cliente)
        db.session.commit()
        
        projeto = Projeto(
            codigo='PROJ001',
            nome='Projeto Teste',
            cliente_id=cliente.id
        )
        db.session.add(projeto)
        db.session.commit()
        
        # Verificar relacionamento
        self.assertEqual(projeto.cliente.nome, 'Cliente Teste')
        self.assertEqual(len(cliente.projetos), 1)
        self.assertEqual(cliente.projetos[0].codigo, 'PROJ001')
    
    def test_material_validation(self):
        """Testa validações de material"""
        # Teste de código duplicado
        material1 = Material(
            codigo='DUPLICATE',
            descricao='Material 1',
            quantidade=10.0,
            unidade='UN'
        )
        db.session.add(material1)
        db.session.commit()
        
        # Tentar criar outro com mesmo código
        material2 = Material(
            codigo='DUPLICATE',
            descricao='Material 2',
            quantidade=5.0,
            unidade='UN'
        )
        db.session.add(material2)
        
        # Deve gerar erro de integridade
        with self.assertRaises(Exception):
            db.session.commit()
        
        db.session.rollback()
    
    def test_api_endpoints(self):
        """Testa endpoints da API"""
        # Teste de saúde do sistema
        response = self.app.get('/admin/health')
        self.assertEqual(response.status_code, 200)
        
        # Teste de notificações
        response = self.app.get('/api/notifications')
        self.assertEqual(response.status_code, 200)
        data = response.get_json()
        self.assertIn('notifications', data)
        self.assertIn('count', data)
    
    def test_backup_functionality(self):
        """Testa funcionalidade de backup"""
        from app import backup_database, cleanup_old_backups
        
        # Criar material para testar
        material = Material(
            codigo='BACKUP_TEST',
            descricao='Material para Backup',
            quantidade=5.0,
            unidade='UN'
        )
        db.session.add(material)
        db.session.commit()
        
        # Testar backup
        backup_file = backup_database()
        self.assertIsNotNone(backup_file)
        self.assertTrue(os.path.exists(backup_file))
        
        # Limpar backup de teste
        if os.path.exists(backup_file):
            os.remove(backup_file)
    
    def test_notification_system(self):
        """Testa sistema de notificações"""
        from app import check_low_stock, get_notifications
        
        # Criar material com estoque baixo
        material = Material(
            codigo='LOW_STOCK',
            descricao='Material Estoque Baixo',
            quantidade=3.0,  # Menos que 5
            unidade='UN'
        )
        db.session.add(material)
        db.session.commit()
        
        # Verificar notificações
        notifications = check_low_stock()
        self.assertGreater(len(notifications), 0)
        
        # Verificar se a notificação é do tipo correto
        low_stock_notifications = [n for n in notifications if n['type'] == 'low_stock']
        self.assertGreater(len(low_stock_notifications), 0)
        
        # Verificar se o material está na notificação
        material_notifications = [n for n in low_stock_notifications if n['material_code'] == 'LOW_STOCK']
        self.assertEqual(len(material_notifications), 1)

if __name__ == '__main__':
    # Executar testes
    unittest.main(verbosity=2) 