import os
import shutil
import logging
import webbrowser
from threading import Timer
from datetime import datetime, timezone, timedelta
from io import BytesIO

from flask import (
    Flask, render_template, request, redirect, url_for,
    flash, send_file, current_app, jsonify, make_response
)
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import exc, func, text
from sqlalchemy.orm import joinedload
from dotenv import load_dotenv

import pandas as pd
from fpdf import FPDF
from unidecode import unidecode
from sqlalchemy.exc import SQLAlchemyError
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
import openpyxl
import openai
import difflib



# --- Carregar variáveis de ambiente (.env) ---
load_dotenv()

# --- Funções de Validação e Segurança ---
def sanitize_input(text):
    """Sanitiza entrada de texto removendo caracteres perigosos"""
    if not text:
        return ""
    import re
    # Remove caracteres perigosos mas mantém acentos e caracteres especiais válidos
    return re.sub(r'[<>"\']', '', str(text).strip())

def validate_float(value, min_value=0.0, max_value=None):
    """Valida e converte string para float com limites"""
    try:
        if isinstance(value, str):
            value = value.replace(',', '.').strip()
        float_val = float(value)
        if float_val < min_value:
            return None, f"Valor deve ser maior ou igual a {min_value}"
        if max_value and float_val > max_value:
            return None, f"Valor deve ser menor ou igual a {max_value}"
        return float_val, None
    except (ValueError, TypeError):
        return None, "Valor deve ser um número válido"

def validate_required_fields(data, required_fields):
    """Valida campos obrigatórios"""
    missing = []
    for field in required_fields:
        if not data.get(field) or str(data.get(field)).strip() == '':
            missing.append(field)
    return missing

def log_user_action(action, details=None):
    """Registra ações do usuário para auditoria"""
    try:
        user_ip = request.remote_addr
        user_agent = request.headers.get('User-Agent', 'Unknown')
        logger.info(f"USER_ACTION: {action} | IP: {user_ip} | UA: {user_agent} | Details: {details}")
    except Exception as e:
        logger.error(f"Erro ao registrar ação do usuário: {str(e)}")



# --- Funções de Cache e Performance ---
from functools import lru_cache
import time

# Cache simples em memória (para desenvolvimento)
_cache_data = {}
_cache_timeout = 300  # 5 minutos

def get_cached_data(key, timeout=None):
    """Obtém dados do cache"""
    if timeout is None:
        timeout = _cache_timeout
    
    if key in _cache_data:
        data, timestamp = _cache_data[key]
        if time.time() - timestamp < timeout:
            return data
        else:
            del _cache_data[key]
    return None

def set_cached_data(key, data):
    """Armazena dados no cache"""
    _cache_data[key] = (data, time.time())

def clear_cache():
    """Limpa o cache"""
    _cache_data.clear()

@lru_cache(maxsize=128)
def get_clientes_cached():
    """Cache para lista de clientes"""
    return Cliente.query.order_by(Cliente.nome).all()

@lru_cache(maxsize=128)
def get_projetos_cached():
    """Cache para lista de projetos"""
    return Projeto.query.order_by(Projeto.nome).all()

@lru_cache(maxsize=128)
def get_servicos_cached():
    """Cache para lista de serviços"""
    return TipoServico.query.order_by(TipoServico.nome).all()

@lru_cache(maxsize=128)
def get_itens_cached():
    """Cache para lista de itens"""
    return Item.query.order_by(Item.descricao).all()

def paginate_query(query, page=1, per_page=20):
    """Aplica paginação a uma query"""
    return query.paginate(
        page=page, 
        per_page=per_page, 
        error_out=False,
        max_per_page=100
    )

# --- Funções Otimizadas para Relatórios ---
def get_saldos_detalhados(filtros=None):
    """Query otimizada para saldos detalhados"""
    if filtros is None:
        filtros = {}
    
    # Query base otimizada
    query = db.session.query(
        Item.codigo.label('codigo_item'),
        Item.descricao,
        Envio.pedido_numero,
        func.sum(Envio.quantidade).label('total_enviado'),
        func.sum(Envio.peso_total).label('peso_total_enviado'),
        Envio.data_envio,
        func.coalesce(func.sum(Retorno.quantidade), 0).label('total_retornado'),
        func.max(Retorno.data_retorno).label('data_ultimo_retorno')
    ).join(Item, Item.id == Envio.item_id)\
     .join(Projeto, Projeto.id == Envio.projeto_id)\
     .join(Cliente, Cliente.id == Projeto.cliente_id)\
     .join(TipoServico, TipoServico.id == Envio.tipo_servico_id)\
     .outerjoin(Retorno, Retorno.envio_id == Envio.id)

    # Aplicar filtros
    if filtros.get('cliente_id'):
        query = query.filter(Projeto.cliente_id == filtros['cliente_id'])
    if filtros.get('projeto_id'):
        query = query.filter(Projeto.id == filtros['projeto_id'])
    if filtros.get('tipo_servico_id'):
        query = query.filter(TipoServico.id == filtros['tipo_servico_id'])
    if filtros.get('item_id'):
        query = query.filter(Item.id == filtros['item_id'])
    if filtros.get('data_inicio'):
        query = query.filter(Envio.data_envio >= filtros['data_inicio'])
    if filtros.get('data_fim'):
        query = query.filter(Envio.data_envio <= filtros['data_fim'])

    # Agrupamento e ordenação
    query = query.group_by(
        Envio.id, Envio.item_id, Item.codigo, Item.descricao, 
        Envio.pedido_numero, Envio.data_envio
    ).order_by(Envio.data_envio.desc())

    return query.all()

def get_saldos_totais(filtros=None):
    """Query otimizada para saldos totais por item"""
    if filtros is None:
        filtros = {}
    
    # Query base para totais
    query = db.session.query(
        Item.codigo.label('codigo_item'),
        Item.descricao,
        func.sum(Envio.quantidade).label('total_enviado'),
        func.sum(Envio.peso_total).label('peso_total_enviado'),
        func.coalesce(func.sum(Retorno.quantidade), 0).label('total_retornado')
    ).join(Item, Item.id == Envio.item_id)\
     .join(Projeto, Projeto.id == Envio.projeto_id)\
     .join(Cliente, Cliente.id == Projeto.cliente_id)\
     .join(TipoServico, TipoServico.id == Envio.tipo_servico_id)\
     .outerjoin(Retorno, Retorno.envio_id == Envio.id)

    # Aplicar filtros
    if filtros.get('cliente_id'):
        query = query.filter(Projeto.cliente_id == filtros['cliente_id'])
    if filtros.get('projeto_id'):
        query = query.filter(Projeto.id == filtros['projeto_id'])
    if filtros.get('tipo_servico_id'):
        query = query.filter(TipoServico.id == filtros['tipo_servico_id'])
    if filtros.get('item_id'):
        query = query.filter(Item.id == filtros['item_id'])
    if filtros.get('data_inicio'):
        query = query.filter(Envio.data_envio >= filtros['data_inicio'])
    if filtros.get('data_fim'):
        query = query.filter(Envio.data_envio <= filtros['data_fim'])

    # Agrupamento e ordenação
    query = query.group_by(Envio.item_id, Item.codigo, Item.descricao)\
                 .order_by(Item.descricao)

    return query.all()

def calcular_saldos_finais(saldos_totais):
    """Calcula saldos finais a partir dos totais"""
    for saldo in saldos_totais:
        saldo.saldo_terceiros = (saldo.total_enviado or 0) - (saldo.total_retornado or 0)
        saldo.saldo_casa = saldo.total_retornado or 0
    return saldos_totais

# --- Configuração de Logging ---
LOG_FILE = os.getenv('LOG_FILE', 'app.log')
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s | %(levelname)s | %(name)s | %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger("perfilline-app")
# Instanciar app
app = Flask(__name__)

# Banco de dados
basedir = os.path.abspath(os.path.dirname(__file__))
database_path = os.path.join(basedir, 'database')
os.makedirs(database_path, exist_ok=True)

app.config.update(
    SECRET_KEY=os.getenv('FLASK_SECRET_KEY', 'default-fallback-secret'),
    SQLALCHEMY_DATABASE_URI=f'sqlite:///{os.path.join(database_path, "database.db")}',
    SQLALCHEMY_TRACK_MODIFICATIONS=False,
    SQLALCHEMY_ENGINE_OPTIONS={'pool_pre_ping': True, 'pool_recycle': 300}
)

db = SQLAlchemy(app)

# --- Middleware de Segurança ---
@app.before_request
def security_checks():
    """Executa verificações de segurança antes de cada requisição"""
    # Log de requisições suspeitas
    if request.method == 'POST':
        content_length = request.content_length or 0
        if content_length > 10 * 1024 * 1024:  # 10MB
            logger.warning(f"Requisição muito grande: {content_length} bytes de {request.remote_addr}")
            return "Requisição muito grande", 413
    
    # Headers de segurança básicos
    response = make_response()
    response.headers['X-Content-Type-Options'] = 'nosniff'
    response.headers['X-Frame-Options'] = 'DENY'
    response.headers['X-XSS-Protection'] = '1; mode=block'

BASE_DIR_PROJETOS = r"C:\Users\carlo\OneDrive\Documents\Projetos"
os.makedirs(BASE_DIR_PROJETOS, exist_ok=True)


# Configuração adicional do logging para SQLAlchemy em modo debug
if app.debug:
    logging.getLogger('sqlalchemy.engine').setLevel(logging.INFO)

# Modelos do Banco de Dados
# CLIENTE E PROJETO
class Cliente(db.Model):
    __tablename__ = 'cliente'
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(100), nullable=False, unique=True)
    projetos = db.relationship('Projeto', backref='cliente', lazy=True, cascade='all, delete-orphan')

class Projeto(db.Model):
    __tablename__ = 'projeto'
    id = db.Column(db.Integer, primary_key=True)
    codigo = db.Column(db.String(50), unique=True, nullable=False)
    nome = db.Column(db.String(100), nullable=False)
    cliente_id = db.Column(db.Integer, db.ForeignKey('cliente.id'), nullable=False)
    envios = db.relationship('Envio', backref='projeto', lazy=True, cascade='all, delete-orphan')

# MATERIAL
class Material(db.Model):
    __tablename__ = 'material'
    id = db.Column(db.Integer, primary_key=True)
    codigo = db.Column(db.String(50), nullable=False, unique=True)
    descricao = db.Column(db.String(100), nullable=False)
    quantidade = db.Column(db.Float, nullable=False, default=0.0)
    unidade = db.Column(db.String(10), nullable=False)
    itens_associados = db.relationship('ItemMaterial', backref='material', lazy=True, cascade='all, delete-orphan')
    envios_material = db.relationship('EnvioMaterial', backref='material', lazy=True, cascade='all, delete-orphan')
    entradas = db.relationship('EntradaMaterial', backref='material', lazy=True, cascade='all, delete-orphan')
    movimentacoes = db.relationship('MovimentacaoMaterial', back_populates='material')  # <-- nome corrigido

# ITEM
class Item(db.Model):
    __tablename__ = 'item'
    id = db.Column(db.Integer, primary_key=True)
    codigo = db.Column(db.String(50), unique=True, nullable=False)
    descricao = db.Column(db.String(200), nullable=False)
    unidade = db.Column(db.String(20), nullable=False)
    peso = db.Column(db.Float, nullable=False)
    envios = db.relationship('Envio', backref='item', lazy=True, cascade='all, delete-orphan')
    materiais_associados = db.relationship('ItemMaterial', backref='item', lazy=True, cascade='all, delete-orphan')
    movimentacoes = db.relationship('MovimentacaoItem', back_populates='item')
    componentes_associados = db.relationship(
        'ItemComponente',
        foreign_keys='ItemComponente.item_id',
        back_populates='item',
        cascade="all, delete-orphan"
    )
    usado_em = db.relationship(
        'ItemComponente',
        foreign_keys='ItemComponente.componente_id',
        back_populates='componente'
    )

class MovimentacaoItem(db.Model):
    __tablename__ = 'movimentacao_item'
    id = db.Column(db.Integer, primary_key=True)
    item_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=False)
    projeto_id = db.Column(db.Integer, db.ForeignKey('projeto.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    tipo = db.Column(db.String(20), nullable=False)  # 'entrada' ou 'saida'
    data = db.Column(db.DateTime, default=datetime.utcnow)
    usuario = db.Column(db.String(100))  # quem fez a movimentação (opcional)
    observacao = db.Column(db.String(255))

    item = db.relationship('Item', back_populates='movimentacoes')
    projeto = db.relationship('Projeto', backref='movimentacoes_itens')


# ITENS E MATERIAIS ASSOCIADOS
class ItemMaterial(db.Model):
    __tablename__ = 'item_material'
    id = db.Column(db.Integer, primary_key=True)
    item_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=False)
    material_id = db.Column(db.Integer, db.ForeignKey('material.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    unidade = db.Column(db.String(10), nullable=False)

class ItemComponente(db.Model):
    __tablename__ = 'item_componente'
    id = db.Column(db.Integer, primary_key=True)
    item_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=False)
    componente_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    item = db.relationship(
        'Item',
        foreign_keys=[item_id],
        back_populates='componentes_associados'
    )
    componente = db.relationship(
        'Item',
        foreign_keys=[componente_id],
        back_populates='usado_em'
    )

# SERVIÇO E EMPRESA
class TipoServico(db.Model):
    __tablename__ = 'tipo_servico'
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(100), unique=True, nullable=False)
    empresas = db.relationship('Empresa', backref='tipo_servico', lazy=True, cascade='all, delete-orphan')
    envios = db.relationship('Envio', backref='tipo_servico', lazy=True)
    envios_material = db.relationship('EnvioMaterial', backref='tipo_servico', lazy=True)

class Empresa(db.Model):
    __tablename__ = 'empresa'
    id = db.Column(db.Integer, primary_key=True)
    nome = db.Column(db.String(100), nullable=False)
    tipo_servico_id = db.Column(db.Integer, db.ForeignKey('tipo_servico.id'), nullable=False)
    envios = db.relationship('Envio', backref='empresa', lazy=True)
    envios_material = db.relationship('EnvioMaterial', backref='empresa', lazy=True)

# ENVIO DE ITENS PARA TERCEIROS
class Envio(db.Model):
    __tablename__ = 'envio'
    id = db.Column(db.Integer, primary_key=True)
    data_envio = db.Column(db.DateTime, nullable=False, default=datetime.now)
    projeto_id = db.Column(db.Integer, db.ForeignKey('projeto.id'), nullable=False)
    pedido_numero = db.Column(db.String(50), nullable=False)
    item_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=True)
    material_id = db.Column(db.Integer, db.ForeignKey('material.id'), nullable=True)
    tipo_envio = db.Column(db.String(20), nullable=False)
    tipo_servico_id = db.Column(db.Integer, db.ForeignKey('tipo_servico.id'), nullable=False)
    empresa_id = db.Column(db.Integer, db.ForeignKey('empresa.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    peso_total = db.Column(db.Float, nullable=True)
    retornos = db.relationship('Retorno', back_populates='envio', foreign_keys='Retorno.envio_id')

#FUNÇÕES UTILITARIAS
def item_to_dict(item):
    return {
        'id': item.id,
        'codigo': item.codigo,
        'descricao': item.descricao,
        'unidade': item.unidade,
        'peso': item.peso
    }

def material_to_dict(material):
    return {
        'id': material.id,
        'codigo': material.codigo,
        'descricao': material.descricao,
        'unidade': material.unidade,
        'quantidade': material.quantidade
    }

@app.route('/envios', methods=['GET', 'POST'])
def envios():
    try:
        if request.method == 'POST':
            tipo_envio = request.form.get('tipo_envio', '')
            # Data de envio (aceita YYYY-MM-DD ou YYYY-MM-DDTHH:MM)
            data_envio_str = request.form.get('data_envio', '')
            try:
                data_envio = datetime.strptime(data_envio_str, '%Y-%m-%dT%H:%M')
            except Exception:
                try:
                    data_envio = datetime.strptime(data_envio_str, '%Y-%m-%d')
                except Exception:
                    data_envio = datetime.now()  # fallback
            projeto_id = request.form.get('projeto_id')
            pedido_numero = request.form.get('pedido_numero', '').strip()
            tipo_servico_id = request.form.get('tipo_servico_id')
            empresa_id = request.form.get('empresa_id')

            if not all([data_envio, projeto_id, tipo_servico_id, empresa_id, tipo_envio]):
                flash('Todos os campos são obrigatórios!', 'danger')
                return redirect(url_for('envios'))

            if tipo_envio == 'ITEM':
                item_ids = request.form.getlist('item_id[]')
                quantidades = request.form.getlist('quantidade_item[]')
                if not item_ids or not quantidades or len(item_ids) != len(quantidades):
                    flash('Informe ao menos um item e sua quantidade.', 'danger')
                    return redirect(url_for('envios'))

                for item_id, qtd in zip(item_ids, quantidades):
                    try:
                        quantidade = float(qtd.replace(',', '.'))
                        if quantidade <= 0:
                            raise ValueError
                    except ValueError:
                        flash('A quantidade de cada item deve ser um número positivo!', 'danger')
                        continue
                    item = Item.query.get(item_id)
                    if not item:
                        flash(f'Item não encontrado! (ID: {item_id})', 'danger')
                        continue
                    peso_total = quantidade * item.peso
                    envio = Envio(
                        data_envio=data_envio,
                        projeto_id=projeto_id,
                        pedido_numero=pedido_numero,
                        item_id=item_id,
                        material_id=None,
                        tipo_envio='ITEM',
                        tipo_servico_id=tipo_servico_id,
                        empresa_id=empresa_id,
                        quantidade=quantidade,
                        peso_total=peso_total
                    )
                    db.session.add(envio)
                flash('Todos os envios de ITEM registrados com sucesso!', 'success')

            elif tipo_envio == 'MATERIA_PRIMA':
                material_ids = request.form.getlist('material_id[]')
                quantidades = request.form.getlist('quantidade_material[]')
                if not material_ids or not quantidades or len(material_ids) != len(quantidades):
                    flash('Informe ao menos uma matéria-prima e sua quantidade.', 'danger')
                    return redirect(url_for('envios'))

                for material_id, qtd in zip(material_ids, quantidades):
                    try:
                        quantidade = float(qtd.replace(',', '.'))
                        if quantidade <= 0:
                            raise ValueError
                    except ValueError:
                        flash('A quantidade de cada matéria-prima deve ser um número positivo!', 'danger')
                        continue
                    material = Material.query.get(material_id)
                    if not material:
                        flash(f'Matéria-prima não encontrada! (ID: {material_id})', 'danger')
                        continue
                    if material.quantidade < quantidade:
                        flash(f'Estoque insuficiente de matéria-prima! ({material.descricao})', 'danger')
                        continue
                    # Baixa estoque
                    material.quantidade -= quantidade
                    envio_material = EnvioMaterial(
                        data_envio=data_envio,
                        projeto_id=projeto_id,
                        material_id=material_id,
                        tipo_servico_id=tipo_servico_id,
                        empresa_id=empresa_id,
                        quantidade=quantidade,
                        peso_total=quantidade  # Aqui pode ser alterado se quiser outro cálculo
                    )
                    db.session.add(envio_material)
                flash('Todos os envios de MATÉRIA-PRIMA registrados com sucesso!', 'success')

            db.session.commit()
            return redirect(url_for('envios'))

        # --- GET - mostra os envios já registrados ---
        projetos = Projeto.query.order_by(Projeto.nome).all()
        itens_db = Item.query.order_by(Item.descricao).all()
        materiais_db = Material.query.order_by(Material.descricao).all()
        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        empresas = Empresa.query.order_by(Empresa.nome).all()

        itens = [item_to_dict(i) for i in itens_db]
        materiais = [material_to_dict(m) for m in materiais_db]

        envios_item = Envio.query.order_by(Envio.data_envio.desc()).all()
        envios_material = EnvioMaterial.query.order_by(EnvioMaterial.data_envio.desc()).all()

        envios_geral = []
        for e in envios_item:
            envios_geral.append({
                'tipo_envio': 'ITEM',
                'data_envio': e.data_envio,
                'pedido_numero': e.pedido_numero,
                'item': e.item,
                'material': None,
                'quantidade': e.quantidade,
                'peso_total': e.peso_total,
                'tipo_servico': e.tipo_servico,
                'empresa': e.empresa,
            })
        for e in envios_material:
            envios_geral.append({
                'tipo_envio': 'MATERIA_PRIMA',
                'data_envio': e.data_envio,
                'pedido_numero': None,
                'item': None,
                'material': e.material,
                'quantidade': e.quantidade,
                'peso_total': e.peso_total,
                'tipo_servico': e.tipo_servico,
                'empresa': e.empresa,
            })
        envios_geral = sorted(envios_geral, key=lambda x: x['data_envio'], reverse=True)

        return render_template('envios.html',
                              projetos=projetos,
                              itens=itens,
                              materiais=materiais,
                              servicos=servicos,
                              empresas=empresas,
                              envios=envios_geral)

    except Exception as e:
        db.session.rollback()
        print("ERRO AO CADASTRAR ENVIO:", str(e))
        flash(f'Erro ao registrar envio: {str(e)}', 'danger')
        projetos = Projeto.query.order_by(Projeto.nome).all()
        itens_db = Item.query.order_by(Item.descricao).all()
        materiais_db = Material.query.order_by(Material.descricao).all()
        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        empresas = Empresa.query.order_by(Empresa.nome).all()

        itens = [item_to_dict(i) for i in itens_db]
        materiais = [material_to_dict(m) for m in materiais_db]

        return render_template('envios.html',
                              projetos=projetos,
                              itens=itens,
                              materiais=materiais,
                              servicos=servicos,
                              empresas=empresas,
                              envios=[])


# ENVIO DE MATERIAIS PARA TERCEIROS
class EnvioMaterial(db.Model):
    __tablename__ = 'envio_material'
    id = db.Column(db.Integer, primary_key=True)
    data_envio = db.Column(db.DateTime, nullable=False, default=datetime.now)
    projeto_id = db.Column(db.Integer, db.ForeignKey('projeto.id'), nullable=False)
    material_id = db.Column(db.Integer, db.ForeignKey('material.id'), nullable=False)
    tipo_servico_id = db.Column(db.Integer, db.ForeignKey('tipo_servico.id'), nullable=False)
    empresa_id = db.Column(db.Integer, db.ForeignKey('empresa.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    peso_total = db.Column(db.Float, nullable=True)
    retornos_material = db.relationship('Retorno', back_populates='envio_material', foreign_keys='Retorno.envio_material_id')

# RETORNO DE ITENS OU MATÉRIA-PRIMA DE TERCEIROS
class Retorno(db.Model):
    __tablename__ = 'retorno'
    id = db.Column(db.Integer, primary_key=True)
    tipo_retorno = db.Column(db.String(20), nullable=False)
    data_retorno = db.Column(db.DateTime, nullable=False, default=datetime.now)
    envio_id = db.Column(db.Integer, db.ForeignKey('envio.id'))  # para retorno de item
    envio_material_id = db.Column(db.Integer, db.ForeignKey('envio_material.id'))  # para retorno de matéria-prima
    item_id = db.Column(db.Integer, db.ForeignKey('item.id'))  # sempre obrigatório para retorno de matéria-prima
    quantidade = db.Column(db.Float, nullable=True)
    perda = db.Column(db.Float, nullable=True, default=0.0)
    retalho = db.Column(db.Float, nullable=True, default=0.0)
    nota_fiscal = db.Column(db.String(50), nullable=True)
    observacao = db.Column(db.String(200))
    envio = db.relationship('Envio', back_populates='retornos', foreign_keys=[envio_id])
    envio_material = db.relationship('EnvioMaterial', back_populates='retornos_material', foreign_keys=[envio_material_id])
    item = db.relationship('Item')

# ENTRADA DE MATERIAIS
class EntradaMaterial(db.Model):
    __tablename__ = 'entrada_material'
    id = db.Column(db.Integer, primary_key=True)
    data_entrada = db.Column(db.DateTime, nullable=False, default=datetime.now)
    material_id = db.Column(db.Integer, db.ForeignKey('material.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    unidade = db.Column(db.String(10), nullable=False)
    nota_fiscal = db.Column(db.String(50), nullable=False)
    observacao = db.Column(db.String(200))

# MOVIMENTAÇÃO DE MATERIAIS
class MovimentacaoMaterial(db.Model):
    __tablename__ = 'movimentacao_material'
    id = db.Column(db.Integer, primary_key=True)
    material_id = db.Column(db.Integer, db.ForeignKey('material.id'), nullable=False)
    data = db.Column(db.DateTime, nullable=False, default=datetime.now)
    tipo = db.Column(db.String(20), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    empresa_id = db.Column(db.Integer, db.ForeignKey('empresa.id'), nullable=True)
    documento = db.Column(db.String(50))
    observacao = db.Column(db.String(200))
    saldo_antes = db.Column(db.Float)
    saldo_depois = db.Column(db.Float)
    empresa = db.relationship('Empresa')
    material = db.relationship('Material')

# CADASTRO DE NECESSIDADES POR PROJETO
class ProjetoNecessidade(db.Model):
    __tablename__ = 'projeto_necessidade'
    id = db.Column(db.Integer, primary_key=True)
    projeto_id = db.Column(db.Integer, db.ForeignKey('projeto.id'), nullable=False)
    item_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=False)
    quantidade_necessaria = db.Column(db.Float, nullable=False)
    # Relacionamentos opcionais para facilitar queries
    projeto = db.relationship('Projeto', backref='necessidades')
    item = db.relationship('Item', backref='necessidades_projetos')

#CALCULA A MONTAGEM DOS CONJUNTOS 
def calcula_montagem_conjuntos(produto):
    """
    Calcula quantos conjuntos completos desse produto podem ser montados,
    considerando a estrutura (componentes) e o saldo atual de cada componente.
    Retorna 0 se não houver estrutura.
    """
    # Exemplo: produto.estrutura é uma lista de componentes (ItemEstrutura, por exemplo)
    # Cada componente tem: .item (o componente), .quantidade_necessaria (para 1 conjunto)

    # Se o produto não tem estrutura cadastrada, retorna o saldo do próprio produto
    if not hasattr(produto, 'estrutura') or not produto.estrutura:
        return getattr(produto, 'saldo', 0)

    min_conjuntos = None

    for componente in produto.estrutura:
        # componente.item: o Item componente
        # componente.quantidade_necessaria: qtd do componente para 1 conjunto

        # Pegue o saldo do componente (de preferência sempre atualizado!)
        saldo = getattr(componente.item, 'saldo', 0)

        # Evita divisão por zero
        if not componente.quantidade_necessaria or componente.quantidade_necessaria == 0:
            continue

        conjuntos_possiveis = saldo // componente.quantidade_necessaria

        if min_conjuntos is None or conjuntos_possiveis < min_conjuntos:
            min_conjuntos = conjuntos_possiveis

    return min_conjuntos if min_conjuntos is not None else 0

#GARGALOS PARA MONTAGEM
def gargalos_para_montagem(produto, quantidade_desejada):
    """
    Retorna lista de componentes que estão em falta para montar a quantidade desejada do produto.
    """
    faltas = []
    if not hasattr(produto, 'estrutura') or not produto.estrutura:
        return faltas

    for componente in produto.estrutura:
        saldo = getattr(componente.item, 'saldo', 0)
        necessario = componente.quantidade_necessaria * quantidade_desejada
        if saldo < necessario:
            faltas.append({
                'componente': componente.item,
                'necessario': necessario,
                'saldo': saldo,
                'faltante': necessario - saldo
            })
    return faltas

   
    

# AJUSTE DE MATERIAL
class AjusteMaterial(db.Model):
    __tablename__ = 'ajuste_material'
    id = db.Column(db.Integer, primary_key=True)
    material_id = db.Column(db.Integer, db.ForeignKey('material.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False)
    motivo = db.Column(db.String(255))
    observacao = db.Column(db.String(255))
    data_ajuste = db.Column(db.DateTime, default=datetime.now)
    material = db.relationship('Material', backref='ajustes')

def calcular_conjuntos_completos(item_id, projeto_id):
    """
    Retorna:
    - total_conjuntos: quantos conjuntos completos podem ser montados
    - componentes_status: lista de (codigo, descricao, total_disponivel, por_conjunto, max_conjuntos_componente)
    - gargalo: código e nome do componente limitante
    """
    # Busca estrutura
    item = Item.query.get(item_id)
    estrutura = []
    for assoc in item.componentes_associados:
        comp = assoc.componente
        qtd_por_conjunto = assoc.quantidade

        # Total disponível deste componente retornado para o projeto
        total_retorno = db.session.query(
            func.sum(Retorno.quantidade)
        ).join(Envio, Retorno.envio_id == Envio.id)\
         .filter(Envio.projeto_id == projeto_id, Retorno.item_id == comp.id)\
         .scalar() or 0

        # Máximo de conjuntos possíveis só com esse componente
        max_conjuntos = int(total_retorno // qtd_por_conjunto) if qtd_por_conjunto > 0 else float('inf')

        estrutura.append({
            'codigo': comp.codigo,
            'descricao': comp.descricao,
            'total_disponivel': total_retorno,
            'por_conjunto': qtd_por_conjunto,
            'max_conjuntos_componente': max_conjuntos,
        })

    if not estrutura:
        return 0, [], None

    # O mínimo de todos é o gargalo
    total_conjuntos = min(e['max_conjuntos_componente'] for e in estrutura)
    gargalo = min(estrutura, key=lambda x: x['max_conjuntos_componente'])

    return total_conjuntos, estrutura, gargalo

# DEFINAÇÃO DO FLOAT
def str_to_float(valor, default=0.0):
    try:
        return float(str(valor).replace(',', '.'))
    except (ValueError, TypeError):
        return default
    
#ESTRUTURA RECURSIVA
def montar_estrutura_recursiva(item, quantidade=1):
    estrutura = {
        'item': item,
        'quantidade': quantidade,
        'materiais': [],
        'componentes': []
    }
    for mat in item.materiais_associados:
        estrutura['materiais'].append({
            'codigo': mat.material.codigo,
            'descricao': mat.material.descricao,
            'quantidade': mat.quantidade * quantidade,
            'unidade': mat.material.unidade
        })
    for comp in item.componentes_associados:
        estrutura['componentes'].append({
            'item': comp.componente,
            'quantidade': comp.quantidade * quantidade,
            'subestrutura': montar_estrutura_recursiva(comp.componente, comp.quantidade * quantidade)
        })
    return estrutura


# CALCULA O PESO DAS ESTRUTURAS
def calcular_peso_estrutura(item_principal_id):
    estrutura = Estrutura.query.filter_by(item_principal_id=item_principal_id).all()
    peso_total = 0.0
    for comp in estrutura:
        if comp.item_componente and comp.item_componente.peso:
            peso_total += comp.item_componente.peso * comp.quantidade
    return peso_total

class Estrutura(db.Model):
    __tablename__ = 'estrutura'
    id = db.Column(db.Integer, primary_key=True)
    item_principal_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=False)
    item_componente_id = db.Column(db.Integer, db.ForeignKey('item.id'), nullable=False)
    quantidade = db.Column(db.Float, nullable=False, default=1)

    item_principal = db.relationship('Item', foreign_keys=[item_principal_id], backref='estruturas')

def calcular_peso_estrutura(item_id):
    peso_total = 0.0
    # Busca todos os componentes desse item na estrutura
    componentes = ItemComponente.query.filter_by(item_id=item_id).all()
    for comp in componentes:
        if comp.componente and comp.componente.peso:
            peso_total += (comp.componente.peso or 0) * (comp.quantidade or 0)
    return peso_total

    item_componente = db.relationship('Item', foreign_keys=[item_componente_id])

def calcular_peso_estrutura_recursiva(item, quantidade=1, visitados=None):
    if visitados is None:
        visitados = set()
    if item.id in visitados:
        return 0.0  # previne loop
    visitados.add(item.id)

    peso_total = (item.peso or 0) * quantidade

    for comp in item.componentes_associados:
        peso_total += calcular_peso_estrutura_recursiva(
            comp.componente,
            quantidade=comp.quantidade * quantidade,
            visitados=visitados
        )
    return peso_total

#IMPORTAÇÃO DAS PLANILHAS EXCEL DE VIZUALIZAÇÃO DE NECESSIDADES
def slug_nome_pasta(projeto):
    nome = f"{projeto.codigo}_{projeto.nome}"
    nome = unidecode(nome)
    nome = nome.replace('/', '_').replace('\\', '_')
    nome = "".join(c if c.isalnum() or c in " _-" else "_" for c in nome)
    nome = nome.strip()
    return nome

def criar_subpasta_projeto(projeto):
    nome_seguro = slug_nome_pasta(projeto)
    pasta_projeto = os.path.join(BASE_DIR_PROJETOS, nome_seguro)
    os.makedirs(pasta_projeto, exist_ok=True)
    print(f"[OK] Subpasta criada: {pasta_projeto}")
    return pasta_projeto

def criar_planilha_projeto(projeto):
    try:
        print(f'Criando pasta e planilha para projeto: {projeto.nome}')
        nome_seguro = slug_nome_pasta(projeto)
        pasta_projeto = os.path.join(BASE_DIR_PROJETOS, nome_seguro)
        os.makedirs(pasta_projeto, exist_ok=True)

        planilha_path = os.path.join(pasta_projeto, 'itens_projeto.xlsx')

        necessidades = list(getattr(projeto, 'necessidades', []))
        dados = []
        for necessidade in necessidades:
            item = necessidade.item
            dados.append({
                'Código': getattr(item, 'codigo', ''),
                'Descrição': getattr(item, 'descricao', ''),
                'Quantidade Necessária': getattr(necessidade, 'quantidade_necessaria', 0),
                'Quantidade Produzida': getattr(item, 'quantidade_produzida', 0),
            })

        if not dados:
            dados = [{
                'Código': '',
                'Descrição': '',
                'Quantidade Necessária': '',
                'Quantidade Produzida': ''
            }]

        # 1. Cria a planilha "bruta" com pandas
        df = pd.DataFrame(dados)
        df.to_excel(planilha_path, index=False)

        # 2. Personaliza com openpyxl
        wb = openpyxl.load_workbook(planilha_path)
        ws = wb.active

        # Ajusta largura das colunas
        col_widths = [15, 40, 25, 25]  # Ajuste conforme achar melhor
        for i, width in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = width

        # Estiliza cabeçalho
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill("solid", fgColor="3c78d8")  # Azulzinho
        border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                        top=Side(style='thin'), bottom=Side(style='thin'))
        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = border

        # Protege a planilha (bloqueia edição manual no Excel)
        ws.protection.sheet = True
        ws.protection.password = 'sua_senha_segura'  # Você pode colocar uma senha
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
            for cell in row:
                cell.protection = cell.protection.copy(locked=True)

        wb.save(planilha_path)
        print(f"[INFO] Planilha estilizada criada: {planilha_path}")

    except Exception as erro:
        print("[ERRO GERAL AO CRIAR PLANILHA/PASTA]", erro)

def atualizar_planilha_estilizada(planilha_path, senha='perfilline'):
    # Abre a planilha existente
    wb = openpyxl.load_workbook(planilha_path)
    ws = wb.active

    # Estilos
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4F81BD")
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    alignment = Alignment(horizontal="center", vertical="center")

    # Aplica estilo ao cabeçalho
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.border = border
        cell.alignment = alignment

    # Ajusta largura das colunas de acordo com o conteúdo
    for col in ws.columns:
        max_length = 0
        column = col[0].column  # Index da coluna (número)
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = max_length + 3
        ws.column_dimensions[get_column_letter(column)].width = adjusted_width

    # Protege a planilha
    ws.protection.sheet = True
    ws.protection.password = senha

    # Salva novamente
    wb.save(planilha_path)
    print(f"Planilha {planilha_path} atualizada e protegida!")

#INTELIGENCIA DO SISTEMA 
def processa_pergunta(msg):
    if not msg:
        return "Faça uma pergunta sobre estoque, itens, projetos..."

    # Exemplo: estoque de um material
    if "estoque" in msg or "quantidade" in msg:
        materiais = Material.query.all()
        for mat in materiais:
            if mat.descricao.lower() in msg or mat.codigo.lower() in msg:
                return f"O estoque atual de {mat.descricao} ({mat.codigo}) é {mat.quantidade} {mat.unidade}."
        return "Qual material você quer saber o estoque?"

    # Exemplo: itens em falta
    if "em falta" in msg or "baixo" in msg:
        baixos = Material.query.filter(Material.quantidade < 5).all()
        if baixos:
            return "Materiais com estoque baixo: " + ", ".join([f"{m.descricao} ({m.quantidade})" for m in baixos])
        return "Nenhum material está em falta."

    # Exemplo: listar itens de um projeto
    if "itens do projeto" in msg:
        projetos = Projeto.query.all()
        for proj in projetos:
            if proj.nome.lower() in msg or proj.codigo.lower() in msg:
                itens = [item.nome for item in proj.itens]
                return f"Itens do projeto {proj.nome}: {', '.join(itens) if itens else 'Nenhum item.'}"
        return "Qual projeto você quer ver os itens?"

    # Adicione comandos novos aqui conforme for expandindo!
    return "Desculpe, ainda não aprendi a responder isso. Tente perguntar sobre estoque, materiais em falta, itens do projeto..."
  

# Rotas da Aplicação
@app.context_processor
def inject_now():
    return {'current_year': datetime.now(timezone.utc).year}

@app.route('/')
def index():
    try:
        projetos_total = db.session.query(Projeto).count()
        itens_total = db.session.query(Item).count()
        envios_total = db.session.query(Envio).count()
        retornos_total = db.session.query(Retorno).count()

        print('Banco em uso:', os.path.abspath(os.path.join(basedir, 'database', 'database.db')))
        print('Projetos:', projetos_total, 'Itens:', itens_total, 'Envios:', envios_total, 'Retornos:', retornos_total)

        return render_template('index.html',
                            projetos_total=projetos_total,
                            itens_total=itens_total,
                            envios_total=envios_total,
                            retornos_total=retornos_total)
    except Exception as e:
        logger.error(f"Erro ao carregar index: {str(e)}")
        flash('Erro ao carregar dados da página inicial', 'danger')
        return render_template('index.html',
                            projetos_total=0,
                            itens_total=0,
                            envios_total=0,
                            retornos_total=0)


# Esta função monta a estrutura de um item, incluindo seus materiais diretos e componentes recursivos.
def montar_estrutura(item, multiplicador=1):
    # Materiais diretos do item
    materiais = []
    peso_materiais = 0.0
    for mat_assoc in item.materiais_associados:
        qtd_total = mat_assoc.quantidade * multiplicador
        peso_unitario = getattr(mat_assoc.material, "peso", 0)
        peso_total = peso_unitario * qtd_total
        materiais.append({
            'id': mat_assoc.material.id,
            'codigo': mat_assoc.material.codigo,
            'descricao': mat_assoc.material.descricao,
            'quantidade': qtd_total,
            'unidade': mat_assoc.unidade,
            'peso_unitario': peso_unitario,
            'peso_total': peso_total
        })
        peso_materiais += peso_total

    # Componentes recursivos
    componentes = []
    peso_componentes = 0.0
    for assoc in item.componentes_associados:
        comp = assoc.componente
        qtd_comp = assoc.quantidade * multiplicador
        subestrutura = montar_estrutura(comp, qtd_comp)
        componentes.append({
            'id': comp.id,
            'codigo': comp.codigo,
            'descricao': comp.descricao,
            'quantidade': assoc.quantidade,
            'subcomponentes': subestrutura['componentes'],
            'materiais': subestrutura['materiais'],
            'peso_total_estrutura': subestrutura['peso_total_estrutura']
        })
        peso_componentes += subestrutura['peso_total_estrutura']

    peso_total_estrutura = peso_materiais + peso_componentes

    return {
        'materiais': materiais,
        'componentes': componentes,
        'peso_total_estrutura': peso_total_estrutura
    }

@app.route('/estrutura_item/<int:item_id>')
def estrutura_item(item_id):
    item = Item.query.get_or_404(item_id)
    estrutura = montar_estrutura(item)  # Sua função de montagem (deve retornar lista/árvore)
    peso_total = calcular_peso_estrutura(item.id)
    return render_template(
        'estrutura_item.html',
        item=item,
        estrutura=estrutura,
        peso_total=peso_total
    )


@app.route('/estruturas')
def estrutura_geral():
    itens = Item.query.order_by(Item.descricao).all()
    return render_template('estrutura_geral.html', itens=itens)

@app.route('/estrutura_explodida/<int:item_id>')
def estrutura_explodida(item_id):
    item = Item.query.get_or_404(item_id)
    estrutura = montar_estrutura_recursiva(item)  # Use a função já existente!
    return render_template('estrutura_explodida.html', item=item, estrutura=estrutura)

@app.route('/estrutura_recursiva/<int:item_id>')
def estrutura_recursiva(item_id):
    item = Item.query.get_or_404(item_id)
    estrutura = montar_estrutura_recursiva(item)
    return render_template('estrutura_recursiva.html', item=item, estrutura=estrutura)

# Rotas de Cadastro e Edição

# Clientes
@app.route('/cadastro/clientes', methods=['GET', 'POST'])
def cadastro_clientes():
    try:
        if request.method == 'POST':
            nome = request.form['nome'].strip()
            if not nome:
                flash('O nome do cliente não pode estar vazio', 'danger')
                return redirect(url_for('cadastro_clientes'))
            if 'id' in request.form:  # Edição
                cliente = Cliente.query.get(request.form['id'])
                if not cliente:
                    flash('Cliente não encontrado', 'danger')
                    return redirect(url_for('cadastro_clientes'))
                if Cliente.query.filter(Cliente.nome == nome, Cliente.id != cliente.id).first():
                    flash('Já existe um cliente com este nome', 'danger')
                    return redirect(url_for('cadastro_clientes'))
                cliente.nome = nome
                msg = 'Cliente atualizado com sucesso!'
            else:  # Novo cadastro
                if Cliente.query.filter_by(nome=nome).first():
                    flash('Já existe um cliente com este nome', 'danger')
                    return redirect(url_for('cadastro_clientes'))
                cliente = Cliente(nome=nome)
                db.session.add(cliente)
                msg = 'Cliente cadastrado com sucesso!'
            db.session.commit()
            flash(msg, 'success')
            return redirect(url_for('cadastro_clientes'))
        clientes = Cliente.query.order_by(Cliente.nome).all()
        return render_template('cadastro_clientes.html', clientes=clientes)
    except exc.SQLAlchemyError as e:
        db.session.rollback()
        logger.error(f"Erro de banco de dados em cadastro_clientes: {str(e)}")
        flash('Erro ao acessar o banco de dados', 'danger')
        return redirect(url_for('cadastro_clientes'))
    except Exception as e:
        logger.error(f"Erro inesperado em cadastro_clientes: {str(e)}")
        flash('Ocorreu um erro inesperado', 'danger')
        return redirect(url_for('cadastro_clientes'))

@app.route('/editar/cliente/<int:id>', methods=['GET', 'POST'])
def editar_cliente(id):
    try:
        cliente = Cliente.query.get_or_404(id)
        if request.method == 'POST':
            nome = request.form['nome'].strip()
            if not nome:
                flash('O nome do cliente não pode estar vazio', 'danger')
                return redirect(url_for('editar_cliente', id=id))
            if Cliente.query.filter(Cliente.nome == nome, Cliente.id != cliente.id).first():
                flash('Já existe um cliente com este nome', 'danger')
                return redirect(url_for('editar_cliente', id=id))
            cliente.nome = nome
            db.session.commit()
            flash('Cliente atualizado com sucesso!', 'success')
            return redirect(url_for('cadastro_clientes'))
        clientes = Cliente.query.order_by(Cliente.nome).all()
        return render_template('cadastro_clientes.html', clientes=clientes, cliente_editar=cliente)
    except Exception as e:
        logger.error(f"Erro ao editar cliente: {str(e)}")
        flash('Erro ao carregar dados para edição', 'danger')
        return redirect(url_for('cadastro_clientes'))

# Projetos
@app.route('/cadastro/projetos', methods=['GET', 'POST'])
def cadastro_projetos():
    try:
        if request.method == 'POST':
            codigo = request.form['codigo'].strip()
            nome = request.form['nome'].strip()
            cliente_id = request.form['cliente_id']
            
            if not codigo or not nome:
                flash('Código e nome são obrigatórios', 'danger')
                return redirect(url_for('cadastro_projetos'))
            
            if 'id' in request.form:  # Edição via formulário de cadastro
                projeto = Projeto.query.get(request.form['id'])
                if not projeto:
                    flash('Projeto não encontrado', 'danger')
                    return redirect(url_for('cadastro_projetos'))
                
                if Projeto.query.filter(Projeto.codigo == codigo, Projeto.id != projeto.id).first():
                    flash('Já existe um projeto com este código', 'danger')
                    return redirect(url_for('cadastro_projetos'))
                
                projeto.codigo = codigo
                projeto.nome = nome
                projeto.cliente_id = cliente_id
                msg = 'Projeto atualizado com sucesso!'
                db.session.commit()
                # Se quiser criar/atualizar a planilha ao editar, descomente a linha abaixo:
                # criar_planilha_projeto(projeto)
            else:  # Novo cadastro
                if Projeto.query.filter_by(codigo=codigo).first():
                    flash('Já existe um projeto com este código', 'danger')
                    return redirect(url_for('cadastro_projetos'))
                
                projeto = Projeto(
                    codigo=codigo,
                    nome=nome,
                    cliente_id=cliente_id
                )
                db.session.add(projeto)
                db.session.commit()
                # Agora o projeto existe no banco, chame a função:
                criar_planilha_projeto(projeto)
                msg = 'Projeto cadastrado com sucesso!'
            
            flash(msg, 'success')
            return redirect(url_for('cadastro_projetos'))
        
        # GET - Mostrar lista e formulário
        projeto_editar = None
        if 'id' in request.args:  # Edição via link na tabela
            projeto_editar = Projeto.query.get(request.args.get('id'))
            if not projeto_editar:
                flash('Projeto não encontrado', 'danger')
                return redirect(url_for('cadastro_projetos'))
        
        clientes = Cliente.query.order_by(Cliente.nome).all()
        projetos = Projeto.query.order_by(Projeto.nome).all()
        
        return render_template('cadastro_projetos.html',
                               clientes=clientes,
                               projetos=projetos,
                               projeto_editar=projeto_editar)
    
    except exc.SQLAlchemyError as e:
        db.session.rollback()
        logger.error(f"Erro de banco de dados em cadastro_projetos: {str(e)}")
        flash('Erro ao acessar o banco de dados', 'danger')
        return redirect(url_for('cadastro_projetos'))
    
    except Exception as e:
        logger.error(f"Erro inesperado em cadastro_projetos: {str(e)}")
        flash('Ocorreu um erro inesperado', 'danger')
        return redirect(url_for('cadastro_projetos'))


@app.route('/editar/projeto/<int:id>', methods=['GET'])
def editar_projeto(id):
    try:
        projeto_editar = Projeto.query.get_or_404(id)
        clientes = Cliente.query.order_by(Cliente.nome).all()
        projetos = Projeto.query.order_by(Projeto.nome).all()
        
        return render_template('cadastro_projetos.html',
                            clientes=clientes,
                            projetos=projetos,
                            projeto_editar=projeto_editar)
    
    except Exception as e:
        logger.error(f"Erro ao carregar edição de projeto: {str(e)}")
        flash('Erro ao carregar projeto para edição', 'danger')
        return redirect(url_for('cadastro_projetos'))
    
@app.route('/projetos/<int:projeto_id>/excluir', methods=['POST'])
def excluir_projeto(projeto_id):
    projeto = Projeto.query.get_or_404(projeto_id)
    # Remove subpasta do projeto
    nome_seguro = f"{projeto.codigo}_{projeto.nome}".replace('/', '_').replace('\\', '_')
    pasta_projeto = os.path.join(BASE_DIR_PROJETOS, nome_seguro)
    if os.path.exists(pasta_projeto):
        shutil.rmtree(pasta_projeto)
    # Remove do banco
    db.session.delete(projeto)
    db.session.commit()
    flash('Projeto excluído com sucesso!', 'success')
    return redirect(url_for('cadastro_projetos'))    
    
@app.route('/necessidades')
def escolher_projeto_necessidade():
    projetos = Projeto.query.order_by(Projeto.nome).all()
    return render_template('escolher_projeto_necessidade.html', projetos=projetos)


@app.route('/necessidades/<int:projeto_id>', methods=['GET', 'POST'])
def necessidades_projeto(projeto_id):
    projeto = Projeto.query.get_or_404(projeto_id)
    itens = Item.query.order_by(Item.descricao).all()
    necessidades = {n.item_id: n for n in projeto.necessidades}
    
    if request.method == 'POST':
        for item in itens:
            field_name = f'quantidade_{item.id}'
            qtd_str = request.form.get(field_name, '').replace(',', '.')
            try:
                quantidade = float(qtd_str) if qtd_str else 0
            except ValueError:
                quantidade = 0

            if item.id in necessidades:
                necessidade = necessidades[item.id]
                if quantidade > 0:
                    necessidade.quantidade_necessaria = quantidade
                else:
                    db.session.delete(necessidade)
            elif quantidade > 0:
                nova = ProjetoNecessidade(
                    projeto_id=projeto_id,
                    item_id=item.id,
                    quantidade_necessaria=quantidade
                )
                db.session.add(nova)
        db.session.commit()
        flash('Necessidades do projeto atualizadas com sucesso!', 'success')
        return redirect(url_for('necessidades_projeto', projeto_id=projeto_id))
    
    return render_template('necessidades_projeto.html', projeto=projeto, itens=itens, necessidades=necessidades)

@app.route('/projetos/<int:projeto_id>/status')
def status_projeto(projeto_id):
    projeto = Projeto.query.get_or_404(projeto_id)
    necessidades = ProjetoNecessidade.query.filter_by(projeto_id=projeto_id).all()
    status_itens = []
    for necessidade in necessidades:
        produto = necessidade.item
        quantidade_necessaria = necessidade.quantidade_necessaria

        # Esta função calcula quantos conjuntos completos podem ser montados (exemplo didático)
        quantidade_pronta = calcula_montagem_conjuntos(produto)

        status_itens.append({
            'produto': produto,
            'necessidade': quantidade_necessaria,
            'pronto': quantidade_pronta,
            'falta': max(0, quantidade_necessaria - quantidade_pronta)
        })
    return render_template('status_projeto.html', projeto=projeto, status_itens=status_itens)

@app.route('/projetos/<int:projeto_id>/gargalos')
def gargalos_projeto(projeto_id):
    projeto = Projeto.query.get_or_404(projeto_id)
    necessidades = ProjetoNecessidade.query.filter_by(projeto_id=projeto_id).all()
    gargalos_itens = []
    for necessidade in necessidades:
        produto = necessidade.item
        quantidade = necessidade.quantidade_necessaria
        gargalos = gargalos_para_montagem(produto, quantidade)
        gargalos_itens.append({
            'produto': produto,
            'necessidade': quantidade,
            'gargalos': gargalos
        })
    return render_template('gargalos_projeto.html', projeto=projeto, gargalos_itens=gargalos_itens)

# Rota de criação de projeto
@app.route('/criar_projeto', methods=['POST'])
def criar_projeto():
    nome = request.form['nome']
    codigo = request.form['codigo']
    cliente_id = request.form.get('cliente_id')

    projeto = Projeto(nome=nome, codigo=codigo, cliente_id=cliente_id)
    db.session.add(projeto)
    db.session.commit()

    # --- CHAVE! Cria pasta e planilha:
    criar_planilha_projeto(projeto)

    flash("Projeto criado com sucesso!")
    return redirect(url_for('lista_projetos'))





@app.route('/materiais', methods=['GET', 'POST'])
def materiais():
    if request.method == 'POST':
        try:
            # Validação e sanitização dos dados
            codigo = sanitize_input(request.form.get('codigo', ''))
            descricao = sanitize_input(request.form.get('descricao', ''))
            quantidade_str = request.form.get('quantidade', '0')
            unidade = sanitize_input(request.form.get('unidade', ''))

            # Validação de campos obrigatórios
            missing_fields = validate_required_fields(request.form, ['codigo', 'descricao', 'unidade'])
            if missing_fields:
                flash(f'Campos obrigatórios não preenchidos: {", ".join(missing_fields)}', 'danger')
                return redirect(url_for('materiais'))

            # Validação de quantidade
            quantidade, error = validate_float(quantidade_str, min_value=0.0)
            if error:
                flash(f'Erro na quantidade: {error}', 'danger')
                return redirect(url_for('materiais'))

            # Verificar se código já existe
            if Material.query.filter_by(codigo=codigo).first():
                flash('Já existe um material com este código!', 'danger')
                return redirect(url_for('materiais'))

            # Criar material
            material = Material(
                codigo=codigo, 
                descricao=descricao, 
                quantidade=quantidade, 
                unidade=unidade
            )
            db.session.add(material)
            db.session.commit()
            
            # Log da ação
            log_user_action('CADASTRO_MATERIAL', f'Código: {codigo}, Descrição: {descricao}')
            
            flash('Material cadastrado com sucesso!', 'success')
            return redirect(url_for('materiais'))

        except Exception as e:
            db.session.rollback()
            logger.error(f"Erro ao cadastrar material: {str(e)}")
            flash('Erro ao cadastrar material. Tente novamente.', 'danger')
            return redirect(url_for('materiais'))

    # GET - Listar materiais
    try:
        materiais = Material.query.order_by(Material.descricao).all()
        dados_materiais = []
        
        for mat in materiais:
            # Cálculos de estoque com tratamento de erro
            try:
                enviados = db.session.query(func.sum(EnvioMaterial.quantidade))\
                    .filter_by(material_id=mat.id).scalar() or 0

                retornados = db.session.query(func.sum(Retorno.quantidade))\
                    .join(EnvioMaterial, Retorno.envio_material_id == EnvioMaterial.id)\
                    .filter(EnvioMaterial.material_id == mat.id).scalar() or 0

                consumidos = db.session.query(func.sum(Retorno.quantidade))\
                    .join(EnvioMaterial, Retorno.envio_material_id == EnvioMaterial.id)\
                    .filter(EnvioMaterial.material_id == mat.id).scalar() or 0

                retalhos = max(0, retornados - consumidos)
                em_terceiros = max(0, enviados - retornados)
                em_estoque = max(0, mat.quantidade - enviados + retornados)

                dados_materiais.append({
                    'id': mat.id,
                    'codigo': mat.codigo,
                    'descricao': mat.descricao,
                    'quantidade': mat.quantidade,
                    'unidade': mat.unidade,
                    'em_estoque': em_estoque,
                    'em_terceiros': em_terceiros,
                    'retalhos': retalhos
                })
            except Exception as e:
                logger.error(f"Erro ao calcular dados do material {mat.id}: {str(e)}")
                # Adiciona material com dados básicos em caso de erro
                dados_materiais.append({
                    'id': mat.id,
                    'codigo': mat.codigo,
                    'descricao': mat.descricao,
                    'quantidade': mat.quantidade,
                    'unidade': mat.unidade,
                    'em_estoque': mat.quantidade,
                    'em_terceiros': 0,
                    'retalhos': 0
                })

        return render_template('materiais.html', materiais=dados_materiais)
        
    except Exception as e:
        logger.error(f"Erro ao carregar materiais: {str(e)}")
        flash('Erro ao carregar lista de materiais', 'danger')
        return render_template('materiais.html', materiais=[])

@app.route('/materiais/editar/<int:id>', methods=['GET', 'POST'])
def editar_material(id):
    try:
        material = Material.query.get_or_404(id)
        
        if request.method == 'POST':
            # Validação e sanitização dos dados
            codigo = sanitize_input(request.form.get('codigo', ''))
            descricao = sanitize_input(request.form.get('descricao', ''))
            quantidade_str = request.form.get('quantidade', '0')
            unidade = sanitize_input(request.form.get('unidade', ''))

            # Validação de campos obrigatórios
            missing_fields = validate_required_fields(request.form, ['codigo', 'descricao', 'unidade'])
            if missing_fields:
                flash(f'Campos obrigatórios não preenchidos: {", ".join(missing_fields)}', 'danger')
                return render_template('editar_material.html', material=material)

            # Validação de quantidade
            quantidade, error = validate_float(quantidade_str, min_value=0.0)
            if error:
                flash(f'Erro na quantidade: {error}', 'danger')
                return render_template('editar_material.html', material=material)

            # Verificar se código já existe (exceto o próprio material)
            existing = Material.query.filter_by(codigo=codigo).first()
            if existing and existing.id != material.id:
                flash('Já existe outro material com este código!', 'danger')
                return render_template('editar_material.html', material=material)

            # Atualizar material
            old_codigo = material.codigo
            material.codigo = codigo
            material.descricao = descricao
            material.quantidade = quantidade
            material.unidade = unidade
            
            db.session.commit()
            
            # Log da ação
            log_user_action('EDICAO_MATERIAL', f'ID: {id}, Código: {old_codigo} -> {codigo}')
            
            flash('Material atualizado com sucesso!', 'success')
            return redirect(url_for('materiais'))
            
    except Exception as e:
        db.session.rollback()
        logger.error(f"Erro ao editar material {id}: {str(e)}")
        flash('Erro ao editar material. Tente novamente.', 'danger')
        return redirect(url_for('materiais'))
        
    return render_template('editar_material.html', material=material)

@app.route('/materiais/excluir/<int:id>', methods=['POST'])
def excluir_material(id):
    try:
        material = Material.query.get_or_404(id)
        
        # Verificar se o material tem movimentações
        tem_envios = EnvioMaterial.query.filter_by(material_id=id).first() is not None
        tem_entradas = EntradaMaterial.query.filter_by(material_id=id).first() is not None
        tem_ajustes = AjusteMaterial.query.filter_by(material_id=id).first() is not None
        tem_itens = ItemMaterial.query.filter_by(material_id=id).first() is not None
        
        if tem_envios or tem_entradas or tem_ajustes or tem_itens:
            flash('Não é possível excluir material que possui movimentações ou está associado a itens!', 'danger')
            return redirect(url_for('materiais'))
        
        # Log antes da exclusão
        log_user_action('EXCLUSAO_MATERIAL', f'ID: {id}, Código: {material.codigo}, Descrição: {material.descricao}')
        
        db.session.delete(material)
        db.session.commit()
        
        flash('Material excluído com sucesso!', 'success')
        
    except Exception as e:
        db.session.rollback()
        logger.error(f"Erro ao excluir material {id}: {str(e)}")
        flash('Erro ao excluir material. Tente novamente.', 'danger')
        
    return redirect(url_for('materiais'))

@app.route('/cadastro/itens', methods=['GET', 'POST'])
@app.route('/cadastro/itens/<int:id>', methods=['GET', 'POST'])
def cadastro_itens(id=None):
    try:
        page = request.args.get('page', 1, type=int)
        materiais = Material.query.order_by(Material.descricao).all()
        item_editar = None
        materiais_item_ids = []
        materiais_qtds = {}
        componentes_item_ids = []
        componentes_qtds = {}
        itens_disponiveis = Item.query.order_by(Item.descricao).all()

        if request.method == 'POST':
            # Validação e sanitização dos dados principais
            codigo = sanitize_input(request.form.get('codigo', ''))
            descricao = sanitize_input(request.form.get('descricao', ''))
            unidade = sanitize_input(request.form.get('unidade', ''))
            peso_str = request.form.get('peso', '0')

            # Validação de campos obrigatórios
            missing_fields = validate_required_fields(request.form, ['codigo', 'descricao', 'unidade'])
            if missing_fields:
                flash(f'Campos obrigatórios não preenchidos: {", ".join(missing_fields)}', 'danger')
                return redirect(url_for('cadastro_itens', id=id))

            # Validação de peso
            peso, error = validate_float(peso_str, min_value=0.0)
            if error:
                flash(f'Erro no peso: {error}', 'danger')
                return redirect(url_for('cadastro_itens', id=id))

            # Verificar se código já existe (exceto na edição)
            existing = Item.query.filter_by(codigo=codigo)
            if id:
                existing = existing.filter(Item.id != id)
            if existing.first():
                flash('Já existe um item com este código', 'danger')
                return redirect(url_for('cadastro_itens', id=id))

            # Processar materiais selecionados
            materiais_ids = [int(x) for x in request.form.getlist('materiais_ids') if x.isdigit()]
            materiais_quantidades = {}
            for mid in materiais_ids:
                qtd_str = request.form.get(f'quantidade_{mid}', '0')
                qtd, error = validate_float(qtd_str, min_value=0.0)
                if error:
                    flash(f'Quantidade inválida para o material ID {mid}: {error}', 'danger')
                    return redirect(url_for('cadastro_itens', id=id))
                if qtd > 0:
                    materiais_quantidades[mid] = qtd

            # Processar componentes selecionados
            componentes_ids = [int(x) for x in request.form.getlist('componentes_ids') if x.isdigit()]
            componentes_quantidades = {}
            for cid in componentes_ids:
                qtd_str = request.form.get(f'quantidade_componente_{cid}', '0')
                qtd, error = validate_float(qtd_str, min_value=0.0)
                if error:
                    flash(f'Quantidade inválida para o componente ID {cid}: {error}', 'danger')
                    return redirect(url_for('cadastro_itens', id=id))
                if qtd > 0:
                    componentes_quantidades[cid] = qtd

            # Criar/editar item
            if id:
                item = Item.query.get_or_404(id)
                old_codigo = item.codigo
                item.codigo = codigo
                item.descricao = descricao
                item.unidade = unidade
                item.peso = peso
                msg = 'Item atualizado com sucesso!'
                action = 'EDICAO_ITEM'
            else:
                item = Item(
                    codigo=codigo,
                    descricao=descricao,
                    unidade=unidade,
                    peso=peso
                )
                db.session.add(item)
                msg = 'Item cadastrado com sucesso!'
                action = 'CADASTRO_ITEM'

            db.session.flush()  # Garante ID do item

            # Gerenciar materiais vinculados
            ItemMaterial.query.filter_by(item_id=item.id).delete()
            for mat_id, qtd in materiais_quantidades.items():
                mat = Material.query.get(mat_id)
                if mat:
                    vinculo = ItemMaterial(
                        item_id=item.id,
                        material_id=mat_id,
                        quantidade=qtd,
                        unidade=mat.unidade
                    )
                    db.session.add(vinculo)

            # Gerenciar componentes vinculados
            ItemComponente.query.filter_by(item_id=item.id).delete()
            for comp_id, qtd in componentes_quantidades.items():
                if comp_id != item.id:  # Não pode ser componente de si mesmo!
                    vinculo = ItemComponente(
                        item_id=item.id,
                        componente_id=comp_id,
                        quantidade=qtd
                    )
                    db.session.add(vinculo)

            db.session.commit()
            
            # Log da ação
            log_user_action(action, f'ID: {item.id}, Código: {codigo}, Descrição: {descricao}')
            
            # Limpar cache
            get_itens_cached.cache_clear()
            
            flash(msg, 'success')
            return redirect(url_for('cadastro_itens'))

        # GET - Preencher dados para edição
        if id:
            item_editar = Item.query.options(
                joinedload(Item.materiais_associados).joinedload(ItemMaterial.material),
                joinedload(Item.componentes_associados).joinedload(ItemComponente.componente)
            ).get(id)
            if item_editar:
                materiais_item_ids = [assoc.material_id for assoc in item_editar.materiais_associados]
                materiais_qtds = {assoc.material_id: assoc.quantidade for assoc in item_editar.materiais_associados}
                componentes_item_ids = [assoc.componente_id for assoc in item_editar.componentes_associados]
                componentes_qtds = {assoc.componente_id: assoc.quantidade for assoc in item_editar.componentes_associados}
                itens_disponiveis = [i for i in itens_disponiveis if i.id != item_editar.id]

        # Paginação dos itens
        itens_query = Item.query.options(
            joinedload(Item.materiais_associados).joinedload(ItemMaterial.material),
            joinedload(Item.componentes_associados).joinedload(ItemComponente.componente)
        ).order_by(Item.descricao)
        
        itens = paginate_query(itens_query, page=page, per_page=10)

        return render_template(
            'cadastro_itens.html',
            itens=itens,
            item_editar=item_editar,
            materiais=materiais,
            materiais_item_ids=materiais_item_ids,
            materiais_qtds=materiais_qtds,
            itens_disponiveis=itens_disponiveis,
            componentes_item_ids=componentes_item_ids,
            componentes_qtds=componentes_qtds
        )

    except exc.SQLAlchemyError as e:
        db.session.rollback()
        logger.error(f"Erro de banco de dados em cadastro_itens: {str(e)}")
        flash('Erro ao acessar o banco de dados', 'danger')
        return redirect(url_for('cadastro_itens', id=id if id else None))
    except Exception as e:
        db.session.rollback()
        logger.error(f"Erro inesperado em cadastro_itens: {str(e)}")
        flash('Ocorreu um erro inesperado', 'danger')
        return redirect(url_for('cadastro_itens', id=id if id else None))
    
@app.route('/cadastro/itens/excluir/<int:id>', methods=['POST'])
def excluir_item(id):
    try:
        item = Item.query.get_or_404(id)
        # Remove vínculos com materiais e componentes antes, se necessário
        ItemMaterial.query.filter_by(item_id=item.id).delete()
        ItemComponente.query.filter_by(item_id=item.id).delete()
        db.session.delete(item)
        db.session.commit()
        flash('Item excluído com sucesso!', 'success')
    except Exception as e:
        db.session.rollback()
        flash('Erro ao excluir item: ' + str(e), 'danger')
    return redirect(url_for('cadastro_itens'))

@app.route('/movimentacao/itens', methods=['GET', 'POST'])
def movimentacao_item():
    if request.method == 'POST':
        # Aqui você processa o formulário de movimentação (entrada, saída, ajuste, etc)
        codigo_item = request.form['codigo_item']
        tipo_movimentacao = request.form['tipo_movimentacao']
        quantidade = float(request.form['quantidade'])
        observacao = request.form.get('observacao', '')

        # Lógica para registrar no banco (ajuste conforme seu modelo)
        # ...

        flash('Movimentação de item registrada com sucesso!', 'success')
        return redirect(url_for('movimentacao_item'))

    # Para GET, só exibe o formulário
    return render_template('movimentacao_itens.html')

@app.route('/autocomplete_material')
def autocomplete_material():
    campo = request.args.get('campo', 'codigo')
    valor = request.args.get('valor', '').strip()
    resultados = []
    if valor and campo in ['codigo', 'descricao']:
        query = Material.query
        if campo == 'codigo':
            query = query.filter(Material.codigo.ilike(f'%{valor}%'))
        else:
            query = query.filter(Material.descricao.ilike(f'%{valor}%'))
        materiais = query.limit(10).all()
        for m in materiais:
            resultados.append({'codigo': m.codigo, 'descricao': m.descricao})
    return jsonify(resultados)

@app.route('/materiais/novo', methods=['GET', 'POST'])
def novo_material():
    if request.method == 'POST':
        codigo = request.form['codigo']
        descricao = request.form['descricao']
        quantidade = float(request.form['quantidade'].replace(',', '.'))
        unidade = request.form['unidade']
        material = Material(codigo=codigo, descricao=descricao, quantidade=quantidade, unidade=unidade)
        db.session.add(material)
        db.session.commit()
        flash('Material cadastrado com sucesso!', 'success')
        return redirect(url_for('materiais'))
    return render_template('novo_material.html')

@app.route('/status_montagem/<int:projeto_id>')
def status_montagem(projeto_id):
    projeto = Projeto.query.get_or_404(projeto_id)
    itens = Item.query.order_by(Item.descricao).all()
    relatorio = []
    for item in itens:
        total_necessario = 0
        # Supondo que você guarda a quantidade desejada por projeto/item, adapte conforme seu modelo
        # Exemplo: tabela ProjetoItem(projeto_id, item_id, quantidade)
        # total_necessario = ProjetoItem.query.filter_by(projeto_id=projeto_id, item_id=item.id).first().quantidade
        # Para exemplo, vou simular:
        # total_necessario = 10   # (adicione sua regra aqui)
        # Se não houver, pule ou use um valor de teste

        total_necessario = 10  # Troque pelo real!
        if total_necessario > 0:
            total_completo, estrutura, gargalo = calcular_conjuntos_completos(item.id, projeto_id)
            relatorio.append({
                'item_codigo': item.codigo,
                'item_descricao': item.descricao,
                'total_necessario': total_necessario,
                'total_completo': total_completo,
                'faltando': max(0, total_necessario - total_completo),
                'estrutura': estrutura,
                'gargalo': gargalo,
            })
    return render_template('status_montagem.html', projeto=projeto, relatorio=relatorio)

@app.route('/montar_produto', methods=['GET', 'POST'])
def montar_produto():
    produtos = Item.query.filter_by(tipo='produto_final').order_by(Item.descricao).all()  # ajuste para seu filtro real
    mensagem = None

    if request.method == 'POST':
        produto_id = int(request.form.get('produto_id'))
        quantidade = int(request.form.get('quantidade'))
        produto = Item.query.get_or_404(produto_id)

        # Calcula quantos conjuntos podem ser montados (código igual ao da função avançada)
        montavel = calcula_montagem_conjuntos(produto)

        if quantidade <= 0:
            mensagem = ("A quantidade deve ser maior que zero.", "danger")
        elif quantidade > montavel:
            mensagem = (f"Só é possível montar até {montavel} conjuntos com o estoque atual.", "warning")
        else:
            # Dá baixa dos componentes e aumenta o saldo do produto final
            for componente in produto.estrutura:
                item_comp = componente.item
                qtd_necessaria = componente.quantidade_necessaria * quantidade
                item_comp.saldo -= qtd_necessaria  # atualiza saldo dos componentes

            produto.saldo += quantidade  # aumenta saldo do produto final

            db.session.commit()
            mensagem = (f"Foram montados {quantidade} conjuntos de {produto.descricao}.", "success")

    return render_template('montar_produto.html', produtos=produtos, mensagem=mensagem)



@app.route('/entradas_materiais', methods=['GET'])
def entradas_materiais():
    materiais = Material.query.order_by(Material.descricao).all()
    filtro_id = request.args.get('material', type=int)
    if filtro_id:
        entradas = EntradaMaterial.query.filter_by(material_id=filtro_id).order_by(EntradaMaterial.data_entrada.desc()).limit(30).all()
    else:
        entradas = EntradaMaterial.query.order_by(EntradaMaterial.data_entrada.desc()).limit(30).all()
    # Considere exibir também ajustes/envios (crie modelo ou use tabela Movimento unificada)
    return render_template('entradas_materiais.html', materiais=materiais, entradas=entradas)

@app.route('/entrada_nf', methods=['GET', 'POST'])
def entrada_nf():
    materiais = Material.query.order_by(Material.descricao).all()
    if request.method == 'POST':
        material_id = request.form['material_id']
        quantidade = float(request.form['quantidade'].replace(',', '.'))
        unidade = request.form['unidade']
        nota_fiscal = request.form['nota_fiscal']
        fornecedor = request.form.get('fornecedor', '')
        observacao = request.form.get('observacao', '')
        mat = Material.query.get(material_id)
        mat.quantidade += quantidade
        entrada = EntradaMaterial(
            material_id=material_id,
            quantidade=quantidade,
            unidade=unidade,
            nota_fiscal=nota_fiscal,
            fornecedor=fornecedor,
            observacao=observacao
        )
        db.session.add(entrada)
        db.session.commit()
        flash('Entrada registrada com sucesso!', 'success')
        return redirect(url_for('entrada_nf'))

    return render_template('entrada_nf.html', materiais=materiais)

@app.route('/ajuste_material', methods=['GET', 'POST'])
def ajuste_material():
    materiais = Material.query.order_by(Material.descricao).all()
    if request.method == 'POST':
        material_id = request.form['material_id']
        novo_saldo = float(request.form['novo_saldo'].replace(',', '.'))
        motivo = request.form['motivo']
        observacao = request.form.get('observacao', '')
        mat = Material.query.get(material_id)
        ajuste = novo_saldo - mat.quantidade
        mat.quantidade = novo_saldo
        ajuste_reg = AjusteMaterial(
            material_id=material_id,
            quantidade=ajuste,
            motivo=motivo,
            observacao=observacao
        )
        db.session.add(ajuste_reg)
        db.session.commit()
        flash('Ajuste registrado com sucesso!', 'success')
        return redirect(url_for('ajuste_material'))

    return render_template('ajuste_material.html', materiais=materiais)

@app.route('/envio_material', methods=['GET', 'POST'])
def envio_material():
    materiais = Material.query.order_by(Material.descricao).all()
    if request.method == 'POST':
        material_id = request.form['material_id']
        quantidade = float(request.form['quantidade'].replace(',', '.'))
        projeto = request.form.get('projeto', '')
        observacao = request.form.get('observacao', '')
        mat = Material.query.get(material_id)
        mat.quantidade -= quantidade
        envio = EnvioMaterial(
            material_id=material_id,
            quantidade=quantidade,
            projeto=projeto,
            observacao=observacao
        )
        db.session.add(envio)
        db.session.commit()
        flash('Envio/Consumo registrado com sucesso!', 'success')
        return redirect(url_for('envio_material'))
    return render_template('envio_material.html', materiais=materiais)

from itertools import chain

@app.route('/consulta_movimentacoes', methods=['GET'])
def consulta_movimentacoes():
    materiais = Material.query.order_by(Material.descricao).all()
    filtro_id = request.args.get('material', type=int)

    # Busca cada tipo separadamente, com filtro se houver
    if filtro_id:
        entradas = EntradaMaterial.query.filter_by(material_id=filtro_id).order_by(EntradaMaterial.data_entrada.desc()).all()
        ajustes = AjusteMaterial.query.filter_by(material_id=filtro_id).order_by(AjusteMaterial.data_ajuste.desc()).all()
        envios = EnvioMaterial.query.filter_by(material_id=filtro_id).order_by(EnvioMaterial.data_envio.desc()).all()
    else:
        entradas = EntradaMaterial.query.order_by(EntradaMaterial.data_entrada.desc()).all()
        ajustes = AjusteMaterial.query.order_by(AjusteMaterial.data_ajuste.desc()).all()
        envios = EnvioMaterial.query.order_by(EnvioMaterial.data_envio.desc()).all()

    # Padroniza campos para facilitar exibição conjunta
    movimentacoes = []
    for e in entradas:
        movimentacoes.append({
            "data": e.data_entrada,
            "tipo": "Entrada",
            "material": e.material,
            "quantidade": e.quantidade,
            "unidade": e.unidade,
            "documento": e.nota_fiscal,
            "projeto": getattr(e, 'fornecedor', ''),  # use o campo correspondente
            "observacao": e.observacao
        })
    for a in ajustes:
        movimentacoes.append({
            "data": a.data_ajuste,
            "tipo": "Ajuste",
            "material": a.material,
            "quantidade": a.quantidade,
            "unidade": a.material.unidade,
            "documento": a.motivo,
            "projeto": '',
            "observacao": a.observacao
        })
    for en in envios:
        movimentacoes.append({
            "data": en.data_envio,
            "tipo": "Envio",
            "material": en.material,
            "quantidade": en.quantidade,
            "unidade": en.material.unidade,
            "documento": '',
            "projeto": getattr(en, 'projeto', ''),
            "observacao": en.observacao
        })

    # Ordena todos juntos por data (mais recente primeiro)
    movimentacoes.sort(key=lambda x: x['data'], reverse=True)

    # Limite para não sobrecarregar a tabela
    movimentacoes = movimentacoes[:50]

    return render_template('consulta_movimentacoes.html',
                           materiais=materiais,
                           filtro_id=filtro_id,
                           movimentacoes=movimentacoes,
                           entradas=entradas,  # Caso queira tabelas separadas também
                           ajustes=ajustes,
                           envios=envios)


@app.route('/item/<int:item_id>/adicionar_material', methods=['POST'])
def adicionar_material_item(item_id):
    material_id = request.form['material_id']
    quantidade = float(request.form['quantidade'].replace(',', '.'))
    unidade = request.form['unidade']
    assoc = ItemMaterial(item_id=item_id, material_id=material_id, quantidade=quantidade, unidade=unidade)
    db.session.add(assoc)
    db.session.commit()
    flash('Material adicionado ao item!', 'success')
    return redirect(url_for('editar_item', item_id=item_id))

@app.route('/item/material/<int:assoc_id>/remover', methods=['POST'])
def remover_material_item(assoc_id):
    assoc = ItemMaterial.query.get_or_404(assoc_id)
    item_id = assoc.item_id
    db.session.delete(assoc)
    db.session.commit()
    flash('Material removido!', 'success')
    return redirect(url_for('editar_item', item_id=item_id))

# Serviços
@app.route('/cadastro/servicos', methods=['GET', 'POST'])
def cadastro_servicos():
    try:
        if request.method == 'POST':
            nome = request.form['nome'].strip()
            if not nome:
                flash('O nome do serviço não pode estar vazio', 'danger')
                return redirect(url_for('cadastro_servicos'))
            if 'id' in request.form:  # Edição
                servico = TipoServico.query.get(request.form['id'])
                if not servico:
                    flash('Serviço não encontrado', 'danger')
                    return redirect(url_for('cadastro_servicos'))
                if TipoServico.query.filter(TipoServico.nome == nome, TipoServico.id != servico.id).first():
                    flash('Já existe um serviço com este nome', 'danger')
                    return redirect(url_for('cadastro_servicos'))
                servico.nome = nome
                msg = 'Serviço atualizado com sucesso!'
            else:  # Novo cadastro
                if TipoServico.query.filter_by(nome=nome).first():
                    flash('Já existe um serviço com este nome', 'danger')
                    return redirect(url_for('cadastro_servicos'))
                servico = TipoServico(nome=nome)
                db.session.add(servico)
                msg = 'Serviço cadastrado com sucesso!'
            db.session.commit()
            flash(msg, 'success')
            return redirect(url_for('cadastro_servicos'))
        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        return render_template('cadastro_servicos.html', servicos=servicos)
    except exc.SQLAlchemyError as e:
        db.session.rollback()
        logger.error(f"Erro de banco de dados em cadastro_servicos: {str(e)}")
        flash('Erro ao acessar o banco de dados', 'danger')
        return redirect(url_for('cadastro_servicos'))
    except Exception as e:
        logger.error(f"Erro inesperado em cadastro_servicos: {str(e)}")
        flash('Ocorreu um erro inesperado', 'danger')
        return redirect(url_for('cadastro_servicos'))

@app.route('/editar/servico/<int:id>', methods=['GET', 'POST'])
def editar_servico(id):
    try:
        servico = TipoServico.query.get_or_404(id)
        if request.method == 'POST':
            nome = request.form['nome'].strip()
            if not nome:
                flash('O nome do serviço não pode estar vazio', 'danger')
                return redirect(url_for('editar_servico', id=id))
            if TipoServico.query.filter(TipoServico.nome == nome, TipoServico.id != servico.id).first():
                flash('Já existe um serviço com este nome', 'danger')
                return redirect(url_for('editar_servico', id=id))
            servico.nome = nome
            db.session.commit()
            flash('Serviço atualizado com sucesso!', 'success')
            return redirect(url_for('cadastro_servicos'))
        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        return render_template('cadastro_servicos.html', servicos=servicos, servico_editar=servico)
    except Exception as e:
        logger.error(f"Erro ao editar serviço: {str(e)}")
        flash('Erro ao carregar dados para edição', 'danger')
        return redirect(url_for('cadastro_servicos'))

# Empresas
@app.route('/cadastro/empresas', methods=['GET', 'POST'])
def cadastro_empresas():
    try:
        if request.method == 'POST':
            nome = request.form['nome'].strip()
            tipo_servico_id = request.form['tipo_servico_id']
            if not nome:
                flash('O nome da empresa não pode estar vazio', 'danger')
                return redirect(url_for('cadastro_empresas'))

            if 'id' in request.form:  # Edição
                empresa = Empresa.query.get(request.form['id'])
                if not empresa:
                    flash('Empresa não encontrada', 'danger')
                    return redirect(url_for('cadastro_empresas'))

                # Verificar se já existe uma empresa com o mesmo nome e tipo de serviço (exceto a própria)
                existe = Empresa.query.filter(
                    Empresa.nome == nome,
                    Empresa.tipo_servico_id == tipo_servico_id,
                    Empresa.id != empresa.id
                ).first()
                if existe:
                    flash('Já existe esta empresa cadastrada para esse serviço!', 'danger')
                    return redirect(url_for('cadastro_empresas'))

                empresa.nome = nome
                empresa.tipo_servico_id = tipo_servico_id
                msg = 'Empresa atualizada com sucesso!'
            else:  # Novo cadastro
                # Verificar se já existe uma empresa com o mesmo nome e tipo de serviço
                existe = Empresa.query.filter_by(nome=nome, tipo_servico_id=tipo_servico_id).first()
                if existe:
                    flash('Já existe esta empresa cadastrada para esse serviço!', 'danger')
                    return redirect(url_for('cadastro_empresas'))

                empresa = Empresa(
                    nome=nome,
                    tipo_servico_id=tipo_servico_id
                )
                db.session.add(empresa)
                msg = 'Empresa cadastrada com sucesso!'

            db.session.commit()
            flash(msg, 'success')
            return redirect(url_for('cadastro_empresas'))

        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        empresas = Empresa.query.order_by(Empresa.nome).all()
        return render_template('cadastro_empresas.html', servicos=servicos, empresas=empresas)
    except exc.SQLAlchemyError as e:
        db.session.rollback()
        logger.error(f"Erro de banco de dados em cadastro_empresas: {str(e)}")
        flash('Erro ao acessar o banco de dados', 'danger')
        return redirect(url_for('cadastro_empresas'))
    except Exception as e:
        logger.error(f"Erro inesperado em cadastro_empresas: {str(e)}")
        flash('Ocorreu um erro inesperado', 'danger')
        return redirect(url_for('cadastro_empresas'))

@app.route('/editar/empresa/<int:id>', methods=['GET', 'POST'])
def editar_empresa(id):
    empresa = Empresa.query.get_or_404(id)
    servicos = TipoServico.query.all()
    if request.method == 'POST':
        novo_nome = request.form.get('nome', '').strip()
        novo_tipo_servico_id = int(request.form.get('tipo_servico_id', 0))
        if not novo_nome:
            flash('O nome da empresa não pode estar em branco.', 'danger')
            return render_template(
                'cadastro_empresas.html',
                empresa_editar=empresa,
                servicos=servicos,
                empresas=Empresa.query.all()
            )
        empresa.nome = novo_nome
        empresa.tipo_servico_id = novo_tipo_servico_id
        db.session.commit()
        flash('Empresa atualizada com sucesso!', 'success')
        return redirect(url_for('cadastro_empresas'))
    return render_template(
        'cadastro_empresas.html',
        empresa_editar=empresa,
        servicos=servicos,
        empresas=Empresa.query.all()
    )

@app.template_filter('ptbr_float')
def ptbr_float(value):
    try:
        return ('%.3f' % value).replace('.', ',')
    except:
        return value
    
#ROTAS DE INTELIGENCIA
@app.route('/chatbot-ui')
def chatbot_ui():
    return render_template('chatbot.html')


@app.route('/chatbot', methods=['POST'])
def chatbot():
    msg = request.json.get('message', '').strip().lower()
    resposta = processa_pergunta_inteligente(msg)
    return jsonify({'resposta': resposta})

def processa_pergunta_inteligente(msg):
    resultado = verifica_cadastro_massa(msg)
    if resultado:
        return resultado

    if not msg or len(msg) < 3:
        return (
            "Bem-vindo ao Chatbot PerfilLine!<br>"
            "Exemplos de perguntas:<br>"
            "- Qual o estoque do material X?<br>"
            "- Quais materiais estão em falta?<br>"
            "- O que foi movimentado hoje?<br>"
            "- Mostre os itens do projeto Y.<br>"
            "- Quem movimentou o item Z?<br>"
            "- Saldo do item X no projeto Y."
        )

    # 1. Consultar estoque de material
    if any(k in msg for k in ["estoque", "quantidade"]) and ("material" in msg or "de" in msg):
        materiais = Material.query.all()
        nomes = [m.descricao.lower() for m in materiais] + [m.codigo.lower() for m in materiais]
        termo = msg.replace("estoque", "").replace("quantidade", "").replace("material", "").replace("de", "").strip()
        alvo = match_nome(termo, nomes)
        if alvo:
            mat = next((m for m in materiais if m.descricao.lower() == alvo or m.codigo.lower() == alvo), None)
            if mat:
                return f"Estoque de <b>{mat.descricao} ({mat.codigo})</b>: <b>{mat.quantidade} {mat.unidade}</b>."
        return "Qual material deseja consultar? Tente usar o nome ou código exato."

    # 2. Materiais em falta ou baixo estoque
    if any(k in msg for k in ["em falta", "baixo", "acabar"]):
        baixos = Material.query.filter(Material.quantidade < 5).all()
        if baixos:
            return "Materiais com estoque baixo:<br>" + "<br>".join([f"{m.descricao} ({m.quantidade} {m.unidade})" for m in baixos])
        return "Nenhum material está em falta no momento."

    # 3. Movimentações recentes (hoje)
    if any(k in msg for k in ["movimentado", "movimentações", "hoje", "últimas"]):
        from datetime import datetime, timedelta
        hoje = datetime.utcnow().date()
        movimentacoes = MovimentacaoMaterial.query.filter(MovimentacaoMaterial.data >= hoje).all()
        if movimentacoes:
            lista = []
            for mov in movimentacoes:
                mat = Material.query.get(mov.material_id)
                tipo = "Entrada" if mov.tipo == "entrada" else "Saída"
                lista.append(f"{tipo} de {mov.quantidade} {mat.unidade} em {mat.descricao}")
            return "Movimentações de hoje:<br>" + "<br>".join(lista)
        return "Não houve movimentações de materiais hoje."

    # 4. Listar itens de projeto
    if "projeto" in msg and "item" in msg:
        projetos = Projeto.query.all()
        nomes = [p.nome.lower() for p in projetos] + [p.codigo.lower() for p in projetos]
        termo = msg.replace("itens do projeto", "").replace("itens", "").replace("projeto", "").strip()
        alvo = match_nome(termo, nomes)
        if alvo:
            pj = next((p for p in projetos if p.nome.lower() == alvo or p.codigo.lower() == alvo), None)
            itens = [f"{item.codigo} - {item.descricao}" for item in pj.itens] if hasattr(pj, 'itens') else []
            return f"Itens do projeto <b>{pj.nome}</b>:<br>" + ("<br>".join(itens) if itens else "Nenhum item cadastrado.")
        return "Qual projeto deseja consultar? Tente o nome ou código exato."

    # 5. Quem movimentou determinado item/material
    if "quem movimentou" in msg:
        # Mais simples: só retorna o último registro do tipo
        if "item" in msg:
            movimentacoes = MovimentacaoItem.query.order_by(MovimentacaoItem.data.desc()).all()
            if movimentacoes:
                mov = movimentacoes[0]
                item = Item.query.get(mov.item_id)
                return f"{mov.usuario or 'Usuário não informado'} movimentou {item.descricao} ({item.codigo}) em {mov.data.strftime('%d/%m/%Y %H:%M')}."
        elif "material" in msg:
            movimentacoes = MovimentacaoMaterial.query.order_by(MovimentacaoMaterial.data.desc()).all()
            if movimentacoes:
                mov = movimentacoes[0]
                mat = Material.query.get(mov.material_id)
                return f"{mov.usuario or 'Usuário não informado'} movimentou {mat.descricao} ({mat.codigo}) em {mov.data.strftime('%d/%m/%Y %H:%M')}."
        return "Não encontrei movimentação recente para o item/material citado."

    # 6. Saldo de item em projeto
    if "saldo" in msg and "item" in msg and "projeto" in msg:
        itens = Item.query.all()
        projetos = Projeto.query.all()
        nome_item = match_nome(msg, [it.descricao.lower() for it in itens] + [it.codigo.lower() for it in itens])
        nome_proj = match_nome(msg, [pj.nome.lower() for pj in projetos] + [pj.codigo.lower() for pj in projetos])
        it = next((i for i in itens if i.descricao.lower() == nome_item or i.codigo.lower() == nome_item), None)
        pj = next((p for p in projetos if p.nome.lower() == nome_proj or p.codigo.lower() == nome_proj), None)
        if it and pj:
            movs = MovimentacaoItem.query.filter_by(item_id=it.id, projeto_id=pj.id).all()
            saldo = sum([mov.quantidade if mov.tipo == 'entrada' else -mov.quantidade for mov in movs])
            return f"Saldo do item <b>{it.descricao}</b> no projeto <b>{pj.nome}</b>: <b>{saldo}</b>"
        return "Não consegui identificar o item/projeto. Tente nomes ou códigos exatos."

    # 7. Importar materiais por Excel
    if any(k in msg for k in ["importar", "planilha", "excel"]) and any(k in msg for k in ["material", "materiais"]):
        link = '<a href="/importar_materiais" target="_blank">Clique aqui para importar a planilha de materiais</a>.'
        return (
            "Para importar materiais por Excel, use a opção no menu ou clique no link abaixo:<br>"
            + link +
            "<br>Depois do upload, os materiais serão cadastrados automaticamente no sistema."
        )

    # 8. Ajudas e sugestões
    if "ajuda" in msg or "o que posso perguntar" in msg or msg.strip() == "?":
        return (
            "Sugestões de perguntas:<br>"
            "- Estoque do material X<br>"
            "- Materiais em falta<br>"
            "- Movimentações de hoje<br>"
            "- Itens do projeto Y<br>"
            "- Quem movimentou item Z<br>"
            "- Saldo do item X no projeto Y"
        )

    # Fallback
    return (
        "Desculpe, não entendi sua pergunta.<br>"
        "Exemplos de perguntas:<br>"
        "- Qual o estoque do material X?<br>"
        "- Quais materiais estão em falta?<br>"
        "- O que foi movimentado hoje?<br>"
        "- Mostre os itens do projeto Y.<br>"
        "- Quem movimentou o item Z?<br>"
        "- Saldo do item X no projeto Y."
    )

#FUNÇÃO INTELIGENCIA CADASTRO DE ITENS EM MASSA
def cadastrar_itens_em_massa(texto):
    import re
    # Padrão: código (8-12 chars), PI, descrição (até próximo código ou fim)
    padrao = r"('?[\dA-Z]{8,12}Z?'?\s+PI\s+[^\d]{5,}?)(?=(?:'?\d{8,12}Z?'?\s+PI)|$)"
    blocos = re.findall(padrao, texto, flags=re.IGNORECASE)
    cadastrados, existentes, erros = [], [], []
    for bloco in blocos:
        partes = bloco.strip().split('PI', 1)
        if len(partes) < 2:
            erros.append(f"Formato inválido: {bloco}")
            continue
        codigo = partes[0].strip().replace("'", "").replace('"', "")
        descricao = partes[1].strip()
        unidade = 'UN'
        quantidade = 0
        if not codigo:
            erros.append(f"Sem código: {bloco}")
            continue
        codigo_limpo = codigo.strip().replace("'", "").replace('"', "")
        ja_existe = Material.query.filter(
            db.func.replace(db.func.replace(Material.codigo, "'", ""), '"', "") == codigo_limpo
        ).first()
        if ja_existe:
            existentes.append(f"{codigo_limpo}")
            continue
        try:
            novo = Material(codigo=codigo, descricao=descricao, unidade=unidade, quantidade=quantidade)
            db.session.add(novo)
            cadastrados.append(f"{codigo}")
        except Exception as e:
            erros.append(f"{codigo} ({str(e)})")
    db.session.commit()
    resposta = []
    if cadastrados:
        resposta.append(f"✅ {len(cadastrados)} itens cadastrados: {', '.join(cadastrados)}")
    if existentes:
        resposta.append(f"ℹ️ Já existiam e foram ignorados: {', '.join(existentes)}")
    if erros:
        resposta.append(f"❌ Erros: {'; '.join(erros)}")
    return "<br>".join(resposta) if resposta else "Nenhum item cadastrado."


# Rotas de Control

# --- Funções auxiliares para serializar itens e materiais ---
@app.route('/editar/envio/<int:id>')
def editar_envio(id):
    try:
        envio = Envio.query.get_or_404(id)
        projetos = Projeto.query.order_by(Projeto.nome).all()
        itens = Item.query.order_by(Item.descricao).all()
        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        empresas = Empresa.query.order_by(Empresa.nome).all()
        envios = Envio.query.order_by(Envio.data_envio.desc()).all()
        return render_template('envios.html', 
                            projetos=projetos, 
                            itens=itens, 
                            servicos=servicos, 
                            empresas=empresas, 
                            envios=envios, 
                            envio_edicao=envio)
    except Exception as e:
        flash(f'Erro ao carregar envio para edição: {str(e)}', 'danger')
        return redirect(url_for('envios'))

@app.route('/excluir/envio/<int:id>')
def excluir_envio(id):
    try:
        envio = Envio.query.get_or_404(id)
        db.session.delete(envio)
        db.session.commit()
        flash('Envio excluído com sucesso!', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Erro ao excluir envio: {str(e)}', 'danger')
    return redirect(url_for('envios'))

@app.route('/retornos', methods=['GET', 'POST'])
def retornos():
    try:
        if request.method == 'POST':
            tipo_retorno = request.form.get('tipo_retorno')
            data_retorno_raw = request.form.get('data_retorno')

            # Validação de data com fallback para data/hora atual
            data_retorno = None
            if data_retorno_raw:
                try:
                    if 'T' in data_retorno_raw:
                        data_retorno = datetime.strptime(data_retorno_raw, '%Y-%m-%dT%H:%M')
                    else:
                        data_retorno = datetime.strptime(data_retorno_raw, '%Y-%m-%d')
                except Exception:
                    flash('Data/hora de retorno em formato inválido! Usando data/hora atual.', 'warning')
                    data_retorno = datetime.now()
            else:
                data_retorno = datetime.now()

            nota_fiscal = request.form.get('nota_fiscal', '').strip()
            observacao = request.form.get('observacao', '').strip()

            if tipo_retorno == 'item':
                envio_id = request.form.get('envio_id')
                quantidade = request.form.get('quantidade_item')
                if not all([envio_id, quantidade]):
                    flash('Preencha todos os campos obrigatórios do retorno de item!', 'danger')
                    return redirect(url_for('retornos'))

                try:
                    quantidade = float(quantidade.replace(',', '.'))
                    if quantidade <= 0:
                        raise ValueError()
                except Exception:
                    flash('Quantidade de item deve ser um número positivo!', 'danger')
                    return redirect(url_for('retornos'))

                retorno = Retorno(
                    tipo_retorno='item',
                    data_retorno=data_retorno,
                    envio_id=envio_id,
                    quantidade=quantidade,
                    nota_fiscal=nota_fiscal,
                    observacao=observacao
                )

            elif tipo_retorno == 'materia':
                envio_material_id = request.form.get('envio_material_id')
                item_id = request.form.get('item_id')
                quantidade = request.form.get('quantidade')
                perda = request.form.get('perda') or 0
                retalho = request.form.get('retalho') or 0

                if not all([envio_material_id, item_id, quantidade]):
                    flash('Preencha todos os campos obrigatórios do retorno de matéria-prima!', 'danger')
                    return redirect(url_for('retornos'))

                try:
                    quantidade = float(quantidade.replace(',', '.'))
                    perda = float(perda.replace(',', '.')) if isinstance(perda, str) else float(perda)
                    retalho = float(retalho.replace(',', '.')) if isinstance(retalho, str) else float(retalho)
                except Exception:
                    flash('Quantidade, perda e retalho devem ser números válidos!', 'danger')
                    return redirect(url_for('retornos'))

                retorno = Retorno(
                    tipo_retorno='materia',
                    data_retorno=data_retorno,
                    envio_material_id=envio_material_id,
                    item_id=item_id,
                    quantidade=quantidade,
                    perda=perda,
                    retalho=retalho,
                    nota_fiscal=nota_fiscal,
                    observacao=observacao
                )
            else:
                flash('Selecione o tipo de retorno!', 'danger')
                return redirect(url_for('retornos'))

            db.session.add(retorno)
            db.session.commit()
            flash('Retorno registrado com sucesso!', 'success')
            return redirect(url_for('retornos'))

        # GET - Carregar dados para o formulário
        envios = Envio.query.order_by(Envio.data_envio.desc()).all()
        envios_mat = EnvioMaterial.query.order_by(EnvioMaterial.data_envio.desc()).all()
        itens = Item.query.order_by(Item.descricao).all()
        retornos_list = Retorno.query.order_by(Retorno.data_retorno.desc()).all()

        return render_template(
            'retornos.html',
            envios=envios,
            envios_mat=envios_mat,
            itens=itens,
            retornos=retornos_list
        )

    except Exception as e:
        db.session.rollback()
        flash(f'Erro ao registrar retorno: {str(e)}', 'danger')
        # GET padrão de erro
        envios = Envio.query.order_by(Envio.data_envio.desc()).all()
        envios_mat = EnvioMaterial.query.order_by(EnvioMaterial.data_envio.desc()).all()
        itens = Item.query.order_by(Item.descricao).all()
        retornos_list = Retorno.query.order_by(Retorno.data_retorno.desc()).all()
        return render_template(
            'retornos.html',
            envios=envios,
            envios_mat=envios_mat,
            itens=itens,
            retornos=retornos_list
        )

@app.route('/retornos/editar/<int:retorno_id>', methods=['GET', 'POST'])
def editar_retorno(retorno_id):
    retorno = Retorno.query.get_or_404(retorno_id)
    if request.method == 'POST':
        # Dados básicos editáveis
        try:
            data_retorno_raw = request.form.get('data_retorno')
            if data_retorno_raw:
                try:
                    if 'T' in data_retorno_raw:
                        retorno.data_retorno = datetime.strptime(data_retorno_raw, '%Y-%m-%dT%H:%M')
                    else:
                        retorno.data_retorno = datetime.strptime(data_retorno_raw, '%Y-%m-%d')
                except Exception:
                    flash('Data/hora inválida! Usando anterior.', 'warning')

            retorno.nota_fiscal = request.form.get('nota_fiscal', '').strip()
            retorno.observacao = request.form.get('observacao', '').strip()
            # Se for tipo item
            if retorno.tipo_retorno == 'item':
                retorno.quantidade = float(request.form.get('quantidade_item', retorno.quantidade))
            # Se for tipo materia
            else:
                retorno.quantidade = float(request.form.get('quantidade', retorno.quantidade))
                retorno.perda = float(request.form.get('perda', retorno.perda or 0))
                retorno.retalho = float(request.form.get('retalho', retorno.retalho or 0))
            db.session.commit()
            flash('Retorno editado com sucesso!', 'success')
            return redirect(url_for('retornos'))
        except Exception as e:
            db.session.rollback()
            flash(f'Erro ao editar retorno: {str(e)}', 'danger')
            # continua para mostrar a tela novamente

    # Exibe formulário de edição com dados preenchidos
    envios = Envio.query.order_by(Envio.data_envio.desc()).all()
    envios_mat = EnvioMaterial.query.order_by(EnvioMaterial.data_envio.desc()).all()
    itens = Item.query.order_by(Item.descricao).all()
    return render_template(
        'editar_retorno.html',
        retorno=retorno,
        envios=envios,
        envios_mat=envios_mat,
        itens=itens
    )


@app.route('/excluir/retorno/<int:id>')
def excluir_retorno(id):
    try:
        retorno = Retorno.query.get_or_404(id)
        db.session.delete(retorno)
        db.session.commit()
        flash('Retorno excluído com sucesso!', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Erro ao excluir retorno: {str(e)}', 'danger')
    return redirect(url_for('retornos'))

# Rotas de Relatórios
@app.route('/relatorios')
def relatorios():
    try:
        # Coletar filtros da URL
        filtros = {
            'cliente_id': request.args.get('cliente_id', type=int),
            'projeto_id': request.args.get('projeto_id', type=int),
            'tipo_servico_id': request.args.get('tipo_servico_id', type=int),
            'item_id': request.args.get('item_id', type=int),
            'data_inicio': request.args.get('data_inicio'),
            'data_fim': request.args.get('data_fim')
        }
        
        # Remover filtros vazios
        filtros = {k: v for k, v in filtros.items() if v is not None}

        # Usar funções otimizadas
        saldos = get_saldos_detalhados(filtros)
        saldos_totais = get_saldos_totais(filtros)
        saldos_totais = calcular_saldos_finais(saldos_totais)

        # Dados para filtros
        clientes = Cliente.query.order_by(Cliente.nome).all()
        projetos = Projeto.query.order_by(Projeto.nome).all()
        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        itens = Item.query.order_by(Item.descricao).all()

        # Log da consulta
        log_user_action('CONSULTA_RELATORIO', f'Filtros: {filtros}')

        return render_template(
            'relatorios.html',
            saldos=saldos,
            saldos_totais=saldos_totais,
            clientes=clientes,
            projetos=projetos,
            servicos=servicos,
            itens=itens
        )

    except Exception as e:
        logger.error(f"Erro ao gerar relatório: {str(e)}")
        flash(f'Erro ao gerar relatório: {str(e)}', 'danger')
        return redirect(url_for('index'))

@app.route('/relatorio_materiais')
def relatorio_materiais():
    try:
        servicos = TipoServico.query.order_by(TipoServico.nome).all()
        empresas = Empresa.query.order_by(Empresa.nome).all()
        materiais = Material.query.order_by(Material.descricao).all()

        # Ajuste: Serviços que consomem matéria-prima (coloque exatamente os nomes do seu cadastro)
        SERVICOS_CONSUMO = ["USINAGEM", "CORTE LASER", "ESTAMPAS"]

        tipo_servico_id = request.args.get('tipo_servico_id', type=int)
        empresa_id = request.args.get('empresa_id', type=int)
        data_inicio = request.args.get('data_inicio')
        data_fim = request.args.get('data_fim')

        lista_materiais = []
        for mat in materiais:
            em_casa = mat.quantidade

            # Total enviado
            query_envio = EnvioMaterial.query.filter(EnvioMaterial.material_id == mat.id)
            if tipo_servico_id:
                query_envio = query_envio.filter(EnvioMaterial.tipo_servico_id == tipo_servico_id)
            if empresa_id:
                query_envio = query_envio.filter(EnvioMaterial.empresa_id == empresa_id)
            if data_inicio:
                query_envio = query_envio.filter(EnvioMaterial.data_envio >= data_inicio)
            if data_fim:
                query_envio = query_envio.filter(EnvioMaterial.data_envio <= data_fim)
            total_envio = sum(e.quantidade for e in query_envio)

            # Só RETORNOS que baixam matéria-prima
            query_retorno = Retorno.query.join(
                EnvioMaterial, Retorno.envio_material_id == EnvioMaterial.id
            ).filter(
                EnvioMaterial.material_id == mat.id
            )
            if tipo_servico_id:
                query_retorno = query_retorno.filter(EnvioMaterial.tipo_servico_id == tipo_servico_id)
            if empresa_id:
                query_retorno = query_retorno.filter(EnvioMaterial.empresa_id == empresa_id)
            if data_inicio:
                query_retorno = query_retorno.filter(EnvioMaterial.data_envio >= data_inicio)
            if data_fim:
                query_retorno = query_retorno.filter(EnvioMaterial.data_envio <= data_fim)

            retornos_consumo = [
                r for r in query_retorno.all()
                if r.envio_material.tipo_servico.nome.upper() in SERVICOS_CONSUMO
            ]
            total_consumido = sum(r.quantidade or 0 for r in retornos_consumo)
            total_perda = sum(r.perda or 0 for r in retornos_consumo)
            total_retalho = sum(r.retalho or 0 for r in retornos_consumo)

            em_terceiros = total_envio - (total_consumido + total_perda + total_retalho)
            estoque_casa = em_casa - total_envio + total_retalho

            empresas_saldo = {}
            for e in EnvioMaterial.query.filter_by(material_id=mat.id):
                emp_id = e.empresa_id
                if emp_id not in empresas_saldo:
                    empresas_saldo[emp_id] = 0
                empresas_saldo[emp_id] += e.quantidade
            for r in retornos_consumo:
                emp_id = r.envio_material.empresa_id
                empresas_saldo[emp_id] -= ((r.quantidade or 0) + (r.perda or 0) + (r.retalho or 0))
            empresas_detalhe = [
                (Empresa.query.get(emp_id).nome, qtd)
                for emp_id, qtd in empresas_saldo.items() if qtd > 0
            ]

            lista_materiais.append({
                'codigo': mat.codigo,
                'descricao': mat.descricao,
                'unidade': mat.unidade,
                'estoque_casa': estoque_casa,
                'em_terceiros': em_terceiros,
                'empresas': empresas_detalhe,
                'perdas': total_perda,
                'retalhos': total_retalho
            })

        return render_template(
            'relatorio_materiais.html',
            materiais=lista_materiais,
            servicos=servicos,
            empresas=empresas
        )
    except Exception as e:
        flash(f'Erro ao gerar relatório de materiais: {str(e)}', 'danger')
        return redirect(url_for('index'))

@app.route('/historico/item/<int:item_id>')
def historico_item(item_id):
    try:
        item = Item.query.get_or_404(item_id)
        # Todos os envios deste item, mais recentes primeiro
        envios = Envio.query.filter_by(item_id=item.id).order_by(Envio.data_envio.desc()).all()
        # Coletar retornos por envio, em dicionário { envio_id: [lista de retornos] }
        retornos_por_envio = {}
        for envio in envios:
            retornos = Retorno.query.filter_by(envio_id=envio.id).order_by(Retorno.data_retorno.desc()).all()
            retornos_por_envio[envio.id] = retornos

        return render_template(
            'historico_item.html',
            item=item,
            envios=envios,
            retornos_por_envio=retornos_por_envio
        )
    except Exception as e:
        flash(f'Erro ao carregar histórico do item: {str(e)}', 'danger')
        return redirect(url_for('cadastro_itens'))

@app.route('/exportar/excel')
def exportar_excel():
    try:
        # Filtros GET
        cliente_id = request.args.get('cliente_id', type=int)
        projeto_id = request.args.get('projeto_id', type=int)
        tipo_servico_id = request.args.get('tipo_servico_id', type=int)
        data_inicio = request.args.get('data_inicio')
        data_fim = request.args.get('data_fim')

        # ----------- SALDO POR ITEM E PEDIDO -----------
        subquery_envio = db.session.query(
            Envio.id.label('envio_id'),
            Envio.item_id,
            Item.codigo.label('codigo_item'),
            Item.descricao,
            Envio.pedido_numero,
            func.sum(Envio.quantidade).label('total_enviado'),
            func.sum(Envio.peso_total).label('peso_total_enviado'),
            Envio.data_envio
        ).join(Item, Item.id == Envio.item_id
        ).join(Projeto, Projeto.id == Envio.projeto_id
        ).join(Cliente, Cliente.id == Projeto.cliente_id
        ).join(TipoServico, TipoServico.id == Envio.tipo_servico_id
        )

        if cliente_id:
            subquery_envio = subquery_envio.filter(Cliente.id == cliente_id)
        if projeto_id:
            subquery_envio = subquery_envio.filter(Projeto.id == projeto_id)
        if tipo_servico_id:
            subquery_envio = subquery_envio.filter(TipoServico.id == tipo_servico_id)
        if data_inicio:
            subquery_envio = subquery_envio.filter(Envio.data_envio >= data_inicio)
        if data_fim:
            subquery_envio = subquery_envio.filter(Envio.data_envio <= data_fim)

        subquery_envio = subquery_envio.group_by(
            Envio.id, Envio.item_id, Item.codigo, Item.descricao, Envio.pedido_numero, Envio.data_envio
        ).subquery()

        subquery_retorno = db.session.query(
            Retorno.envio_id,
            func.sum(Retorno.quantidade).label('total_retornado')
        ).group_by(Retorno.envio_id).subquery()

        # Junta envios com retornos
        results = db.session.query(
            subquery_envio.c.codigo_item,
            subquery_envio.c.descricao,
            subquery_envio.c.pedido_numero,
            subquery_envio.c.total_enviado,
            subquery_envio.c.peso_total_enviado,
            func.coalesce(subquery_retorno.c.total_retornado, 0).label('total_retornado'),
            (subquery_envio.c.total_enviado - func.coalesce(subquery_retorno.c.total_retornado, 0)).label('saldo')
        ).outerjoin(
            subquery_retorno, subquery_envio.c.envio_id == subquery_retorno.c.envio_id
        ).order_by(subquery_envio.c.descricao).all()

        df1 = pd.DataFrame([(
                r.codigo_item,
                r.descricao,
                r.pedido_numero,
                r.total_enviado,
                r.peso_total_enviado,
                r.total_retornado,
                r.saldo
            ) for r in results
        ], columns=[
            'Código Item',
            'Descrição',
            'Pedido',
            'Enviado',
            'Peso Total Enviado',
            'Retornado',
            'Saldo'
        ])

        # ----------- SALDO TOTAL POR ITEM -----------
        # Agora, calcula o total agrupado por item, somando todos envios e todos retornos relacionados
        items = db.session.query(Item).order_by(Item.descricao).all()
        dados_totais = []
        for item in items:
            envios = db.session.query(
                Envio.id,
                func.sum(Envio.quantidade).label('total_enviado'),
                func.sum(Envio.peso_total).label('peso_total_enviado')
            ).filter(Envio.item_id == item.id)
            if cliente_id:
                envios = envios.join(Projeto, Projeto.id == Envio.projeto_id
                            ).join(Cliente, Cliente.id == Projeto.cliente_id
                            ).filter(Cliente.id == cliente_id)
            if projeto_id:
                envios = envios.filter(Envio.projeto_id == projeto_id)
            if tipo_servico_id:
                envios = envios.filter(Envio.tipo_servico_id == tipo_servico_id)
            if data_inicio:
                envios = envios.filter(Envio.data_envio >= data_inicio)
            if data_fim:
                envios = envios.filter(Envio.data_envio <= data_fim)
            envios = envios.group_by(Envio.id).all()

            total_enviado = sum([e.total_enviado or 0 for e in envios])
            peso_total_enviado = sum([e.peso_total_enviado or 0 for e in envios])

            # Agora, para cada envio, soma os retornos
            total_retornado = 0
            for e in envios:
                retorno = db.session.query(func.sum(Retorno.quantidade)).filter(Retorno.envio_id == e.id).scalar() or 0
                total_retornado += retorno

            saldo_total = total_enviado - total_retornado

            dados_totais.append([
                item.codigo,
                item.descricao,
                total_enviado,
                peso_total_enviado,
                total_retornado,
                saldo_total
            ])

        df2 = pd.DataFrame(dados_totais, columns=[
            'Código Item',
            'Descrição',
            'Total Enviado',
            'Peso Total Enviado',
            'Total Retornado',
            'Saldo Total'
        ])

        # ----------- GERAÇÃO DO ARQUIVO EXCEL -----------
        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df1.to_excel(writer, sheet_name='Saldos por Pedido', index=False)
            df2.to_excel(writer, sheet_name='Saldos Totais', index=False)

            workbook = writer.book
            ws1 = writer.sheets['Saldos por Pedido']
            num_format = workbook.add_format({'num_format': '#,##0.00'})
            ws1.set_column('A:A', 15)
            ws1.set_column('B:B', 40)
            ws1.set_column('C:C', 20)
            ws1.set_column('D:G', 15, num_format)
            ws1.autofilter(0, 0, 0, len(df1.columns)-1)

            ws2 = writer.sheets['Saldos Totais']
            ws2.set_column('A:A', 15)
            ws2.set_column('B:B', 40)
            ws2.set_column('C:F', 15, num_format)
            ws2.autofilter(0, 0, 0, len(df2.columns)-1)

        output.seek(0)
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'relatorio_saldos_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
        )
    except Exception as e:
        flash(f'Erro ao exportar para Excel: {str(e)}', 'danger')
        return redirect(url_for('relatorios'))

@app.route('/exportar/pdf')
def exportar_pdf():
    try:
        # Consulta com total de saldos
        saldos = db.session.query(
            Envio.item_id,
            Item.codigo.label('codigo_item'),
            Item.descricao,
            Envio.pedido_numero,
            func.sum(Envio.quantidade).label('total_enviado'),
            func.sum(Envio.peso_total).label('peso_total_enviado'),
            func.coalesce(func.sum(Retorno.quantidade), 0).label('total_retornado'),
            (func.sum(Envio.quantidade) - func.coalesce(func.sum(Retorno.quantidade), 0)).label('saldo')
        ).join(Item, Item.id == Envio.item_id
        ).outerjoin(Retorno, Retorno.envio_id == Envio.id
        ).group_by(
            Envio.item_id, Item.codigo, Item.descricao, Envio.pedido_numero
        ).order_by(Item.descricao).all()

        # Geração do PDF
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Arial", 'B', 14)
        pdf.cell(0, 10, "Relatório de Saldos", ln=1, align='C')
        pdf.ln(5)

        # Cabeçalho da tabela
        pdf.set_font("Arial", 'B', 9)
        col_widths = [28, 50, 25, 20, 25, 22, 22]
        headers = ['Código', 'Descrição', 'Pedido', 'Enviado', 'Peso Total', 'Retornado', 'Saldo']
        for i, header in enumerate(headers):
            pdf.cell(col_widths[i], 8, header, border=1, align='C')
        pdf.ln()

        # Dados da tabela
        pdf.set_font("Arial", '', 8)
        for row in saldos:
            row_data = [
                str(row.codigo_item or ''),
                str(row.descricao or ''),
                str(row.pedido_numero or ''),
                str(row.total_enviado or 0),
                f"{(row.peso_total_enviado or 0):.2f}",
                str(row.total_retornado or 0),
                str(row.saldo or 0)
            ]
            for i, data in enumerate(row_data):
                pdf.cell(col_widths[i], 8, data, border=1)
            pdf.ln()

        # Exportação para PDF no buffer
        output = BytesIO()
        pdf_bytes = pdf.output(dest='S').encode('latin-1')  # Gera bytes do PDF
        output.write(pdf_bytes)
        output.seek(0)

        return send_file(
            output,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f'relatorio_saldos_{datetime.now().strftime("%Y%m%d_%H%M%S")}.pdf'
        )
    except Exception as e:
        flash(f'Erro ao exportar para PDF: {str(e)}', 'danger')
        return redirect(url_for('relatorios'))

@app.route('/exportar/excel_materiais')
def exportar_excel_materiais():
    try:
        # Materiais em Casa
        materiais = Material.query.order_by(Material.descricao).all()
        data1 = [
            (m.codigo, m.descricao, m.quantidade, m.unidade)
            for m in materiais
        ]

        # Soma dos enviados
        sub_envio = db.session.query(
            EnvioMaterial.material_id,
            func.sum(EnvioMaterial.quantidade).label('total_enviado')
        ).group_by(EnvioMaterial.material_id).subquery()

        # Soma dos retornos
        sub_retorno = db.session.query(
            EnvioMaterial.material_id,
            func.sum(Retorno.quantidade).label('total_retornado')
        ).join(EnvioMaterial, Retorno.envio_material_id == EnvioMaterial.id
        ).group_by(EnvioMaterial.material_id).subquery()

        # Join e saldo em terceiros
        materiais_terceiros = db.session.query(
            Material.codigo,
            Material.descricao,
            Material.unidade,
            func.coalesce(sub_envio.c.total_enviado, 0).label('total_enviado'),
            func.coalesce(sub_retorno.c.total_retornado, 0).label('total_retornado')
        ).outerjoin(sub_envio, Material.id == sub_envio.c.material_id
        ).outerjoin(sub_retorno, Material.id == sub_retorno.c.material_id
        ).all()


        df1 = pd.DataFrame(data1, columns=['Código', 'Descrição', 'Qtd em Casa', 'Unidade'])
        df2 = pd.DataFrame([
            (
                m.codigo,
                m.descricao,
                (m.total_enviado or 0) - (m.total_retornado or 0),
                m.unidade
            ) for m in materiais_terceiros
        ], columns=['Código', 'Descrição', 'Qtd em Terceiros', 'Unidade'])

        output = BytesIO()
        with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
            df1.to_excel(writer, sheet_name='Em Casa', index=False)
            df2.to_excel(writer, sheet_name='Em Terceiros', index=False)

        output.seek(0)
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=f'relatorio_materiais_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
        )
    except Exception as e:
        flash(f'Erro ao exportar materiais para Excel: {str(e)}', 'danger')
        return redirect(url_for('relatorio_materiais'))

@app.route('/importar_materiais', methods=['GET', 'POST'])
def importar_materiais():
    if request.method == 'POST':
        file = request.files.get('excel_file')
        if not file:
            flash('Nenhum arquivo enviado!', 'danger')
            return redirect(request.url)
        try:
            # Lê o arquivo
            df = pd.read_excel(file)
            # Normaliza nomes das colunas
            df.columns = [col.strip().lower() for col in df.columns]

            total_importados = 0
            for _, row in df.iterrows():
                codigo = str(row.get('codigo', '')).strip().lstrip("'")
                descricao = str(row.get('descricao', '')).strip()
                unidade = str(
                    row.get('un') or row.get('unidade') or ''
                ).strip()
                quantidade_str = str(row.get('quantidade', '0')).replace(',', '.').replace(' ', '')
                try:
                    quantidade = float(quantidade_str)
                    if quantidade != quantidade:  # verifica se é NaN
                        quantidade = 0.0
                except Exception:
                    quantidade = 0.0

                # **Só cadastra se todos campos obrigatórios preenchidos e quantidade > 0**
                if codigo and descricao and unidade and quantidade > 0:
                    if not Material.query.filter_by(codigo=codigo).first():
                        novo = Material(
                            codigo=codigo,
                            descricao=descricao,
                            unidade=unidade,
                            quantidade=quantidade
                        )
                        db.session.add(novo)
                        total_importados += 1

            db.session.commit()
            flash(f'Materiais importados com sucesso! Total: {total_importados}', 'success')
        except Exception as e:
            flash(f'Erro ao importar: {str(e)}', 'danger')
        return redirect(url_for('importar_materiais'))

    return render_template('importar_materiais.html')


@app.route('/exportar/pdf_materiais')
def exportar_pdf_materiais():
    try:
        # 1. Busque todos os materiais
        materiais = Material.query.order_by(Material.descricao).all()

        # 2. Calcule enviado e retornado por material
        lista = []
        for mat in materiais:
            # Total enviado desse material
            total_enviado = db.session.query(
                func.coalesce(func.sum(EnvioMaterial.quantidade), 0)
            ).filter(EnvioMaterial.material_id == mat.id).scalar() or 0

            # Total consumido/retornado desse material
            total_retornado = db.session.query(
                func.coalesce(func.sum(Retorno.quantidade), 0)
            ).join(EnvioMaterial, Retorno.envio_material_id == EnvioMaterial.id
            ).filter(EnvioMaterial.material_id == mat.id).scalar() or 0

            em_terceiros = total_enviado - total_retornado

            lista.append({
                'codigo': mat.codigo,
                'descricao': mat.descricao,
                'em_casa': mat.quantidade,
                'em_terceiros': em_terceiros,
                'unidade': mat.unidade
            })

        # --- Gera o PDF ---
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Arial", "B", 14)
        pdf.cell(0, 10, "Relatório de Materiais", ln=1, align="C")
        pdf.ln(5)

        # Cabeçalho
        pdf.set_font("Arial", "B", 10)
        pdf.cell(30, 8, "Código", 1)
        pdf.cell(70, 8, "Descrição", 1)
        pdf.cell(25, 8, "Em Casa", 1)
        pdf.cell(25, 8, "Em Terceiros", 1)
        pdf.cell(20, 8, "Un.", 1)
        pdf.ln()

        pdf.set_font("Arial", "", 10)
        for m in lista:
            pdf.cell(30, 8, str(m['codigo']), 1)
            pdf.cell(70, 8, str(m['descricao']), 1)
            pdf.cell(25, 8, str(m['em_casa']), 1)
            pdf.cell(25, 8, str(m['em_terceiros']), 1)
            pdf.cell(20, 8, str(m['unidade']), 1)
            pdf.ln()

        output = BytesIO()
        pdf_bytes = pdf.output(dest='S').encode('latin1')  # Retorna bytes do PDF
        output.write(pdf_bytes)
        output.seek(0)
        return send_file(
            output,
            mimetype='application/pdf',
            as_attachment=True,
            download_name=f'relatorio_materiais_{datetime.now().strftime("%Y%m%d_%H%M%S")}.pdf'
        )
    except Exception as e:
        flash(f'Erro ao exportar materiais para PDF: {str(e)}', 'danger')
        return redirect(url_for('relatorio_materiais'))


       

@app.route('/comprovante/retorno/<int:retorno_id>')
def comprovante_retorno(retorno_id):
    retorno = Retorno.query.get_or_404(retorno_id)
    envio = retorno.envio
    item = envio.item
    projeto = envio.projeto
    servico = envio.tipo_servico
    empresa = envio.empresa

    pdf = FPDF()
    pdf.add_page()
    pdf.set_font("Arial", "B", 14)
    pdf.cell(0, 10, "Comprovante de Retorno", ln=1, align="C")
    pdf.set_font("Arial", "", 11)
    pdf.ln(5)
    pdf.cell(0, 8, f"Data de Retorno: {retorno.data_retorno.strftime('%d/%m/%Y')}", ln=1)
    pdf.cell(0, 8, f"Nota Fiscal: {retorno.nota_fiscal}", ln=1)
    pdf.cell(0, 8, f"Projeto: {projeto.nome}", ln=1)
    pdf.cell(0, 8, f"Pedido: {envio.pedido_numero}", ln=1)
    pdf.cell(0, 8, f"Serviço: {servico.nome}", ln=1)
    pdf.cell(0, 8, f"Empresa: {empresa.nome}", ln=1)
    pdf.cell(0, 8, f"Item: {item.codigo} - {item.descricao}", ln=1)
    pdf.cell(0, 8, f"Unidade: {item.unidade}", ln=1)
    pdf.cell(0, 8, f"Peso: {item.peso} kg", ln=1)
    pdf.cell(0, 8, f"Quantidade Retornada: {retorno.quantidade}", ln=1)
    pdf.ln(5)
    pdf.set_font("Arial", "I", 10)
    pdf.cell(0, 8, "Comprovante gerado em: " + datetime.now().strftime("%d/%m/%Y %H:%M"), ln=1)

    output = BytesIO()
    pdf.output(output)
    output.seek(0)

    return send_file(output, mimetype='application/pdf',
                     as_attachment=True,
                     download_name=f'comprovante_retorno_{retorno.id}.pdf')
    

# Inicialização do Banco de Dados
def init_db():
    with app.app_context():
        try:
            if not os.path.exists(database_path):
                os.makedirs(database_path)
            db.create_all()
            logger.info("Banco de dados inicializado com sucesso")
            
            # Verificar saúde do banco
            db_ok, db_msg = check_database_health()
            if not db_ok:
                logger.warning(f"Problema detectado no banco: {db_msg}")
            
            # Criar backup inicial se não existir
            backup_dir = os.path.join(basedir, 'backups')
            if not os.path.exists(backup_dir) or not os.listdir(backup_dir):
                backup_database()
                
        except Exception as e:
            logger.error(f"Erro ao inicializar banco de dados: {str(e)}")
            raise

def abrir_browser():
    """Abre o navegador automaticamente"""
    try:
        webbrowser.open_new("http://127.0.0.1:5000")
    except Exception as e:
        logger.warning(f"Não foi possível abrir o navegador: {str(e)}")

# --- Funções de Backup e Manutenção ---
def backup_database():
    """Cria backup do banco de dados"""
    try:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        backup_dir = os.path.join(basedir, 'backups')
        os.makedirs(backup_dir, exist_ok=True)
        
        db_file = os.path.join(database_path, "database.db")
        backup_file = os.path.join(backup_dir, f"database_backup_{timestamp}.db")
        
        if os.path.exists(db_file):
            shutil.copy2(db_file, backup_file)
            logger.info(f"Backup criado: {backup_file}")
            
            # Manter apenas os últimos 10 backups
            cleanup_old_backups(backup_dir, max_backups=10)
            
            return backup_file
        else:
            logger.warning("Arquivo de banco não encontrado para backup")
            return None
            
    except Exception as e:
        logger.error(f"Erro ao criar backup: {str(e)}")
        return None

def cleanup_old_backups(backup_dir, max_backups=10):
    """Remove backups antigos mantendo apenas os mais recentes"""
    try:
        backup_files = []
        for file in os.listdir(backup_dir):
            if file.startswith("database_backup_") and file.endswith(".db"):
                file_path = os.path.join(backup_dir, file)
                backup_files.append((file_path, os.path.getmtime(file_path)))
        
        # Ordenar por data de modificação (mais recente primeiro)
        backup_files.sort(key=lambda x: x[1], reverse=True)
        
        # Remover arquivos antigos
        for file_path, _ in backup_files[max_backups:]:
            try:
                os.remove(file_path)
                logger.info(f"Backup antigo removido: {file_path}")
            except Exception as e:
                logger.error(f"Erro ao remover backup antigo {file_path}: {str(e)}")
                
    except Exception as e:
        logger.error(f"Erro ao limpar backups antigos: {str(e)}")

def check_database_health():
    """Verifica a saúde do banco de dados"""
    try:
        # Verificar se consegue fazer uma query simples
        db.session.execute(text("SELECT 1"))
        
        # Verificar tamanho do banco
        db_file = os.path.join(database_path, "database.db")
        if os.path.exists(db_file):
            size_mb = os.path.getsize(db_file) / (1024 * 1024)
            if size_mb > 100:  # Aviso se maior que 100MB
                logger.warning(f"Banco de dados grande: {size_mb:.2f}MB")
        
        # Verificar integridade
        db.session.execute(text("PRAGMA integrity_check"))
        
        return True, "Banco de dados saudável"
        
    except Exception as e:
        logger.error(f"Problema detectado no banco de dados: {str(e)}")
        return False, f"Erro no banco: {str(e)}"

# --- Sistema de Notificações ---
def check_low_stock():
    """Verifica materiais com estoque baixo"""
    try:
        with app.app_context():
            # Materiais com estoque baixo (menos de 5 unidades)
            low_stock_materials = Material.query.filter(Material.quantidade < 5).all()
            
            notifications = []
            for material in low_stock_materials:
                notifications.append({
                    'type': 'low_stock',
                    'material_id': material.id,
                    'material_code': material.codigo,
                    'material_name': material.descricao,
                    'current_stock': material.quantidade,
                    'unit': material.unidade,
                    'message': f'Estoque baixo: {material.descricao} ({material.codigo}) - {material.quantidade} {material.unidade}'
                })
            
            # Verificar itens sem componentes suficientes
            items_with_issues = []
            for item in Item.query.all():
                if item.componentes_associados:
                    for comp_assoc in item.componentes_associados:
                        # Verificar se o componente tem estoque suficiente
                        # Esta é uma verificação simplificada - pode ser expandida
                        if hasattr(comp_assoc.componente, 'quantidade') and comp_assoc.componente.quantidade < comp_assoc.quantidade:
                            items_with_issues.append({
                                'type': 'missing_components',
                                'item_id': item.id,
                                'item_code': item.codigo,
                                'item_name': item.descricao,
                                'component_code': comp_assoc.componente.codigo,
                                'component_name': comp_assoc.componente.descricao,
                                'required': comp_assoc.quantidade,
                                'available': getattr(comp_assoc.componente, 'quantidade', 0),
                                'message': f'Componente insuficiente: {comp_assoc.componente.descricao} para {item.descricao}'
                            })
            
            notifications.extend(items_with_issues)
            return notifications
        
    except Exception as e:
        logger.error(f"Erro ao verificar estoque baixo: {str(e)}")
        return []

def get_notifications():
    """Obtém notificações ativas"""
    try:
        with app.app_context():
            # Verificar cache primeiro
            cached = get_cached_data('notifications', timeout=300)  # 5 minutos
            if cached:
                return cached
            
            notifications = check_low_stock()
            set_cached_data('notifications', notifications)
            return notifications
        
    except Exception as e:
        logger.error(f"Erro ao obter notificações: {str(e)}")
        return []

# --- Funções de Inteligência Artificial ---
def match_nome(descricao, candidatos):
    matches = difflib.get_close_matches(descricao, candidatos, n=1, cutoff=0.7)
    return matches[0] if matches else None
    
def verifica_cadastro_massa(msg):
    import re
    # Regex: Pega códigos com 8 a 12 dígitos/letras + PI (opcional) + descrição (até próximo código ou fim)
    padrao_codigo = re.compile(r"['\"]?([0-9]{8,12}[A-Za-z]?)['\"]?\s+(?:PI\s+)?(.+)", re.IGNORECASE)
    linhas = [l.strip() for l in msg.strip().splitlines() if l.strip()]
    encontrados = []
    for linha in linhas:
        m = padrao_codigo.match(linha)
        if m:
            # Monta de novo na forma esperada pela função de cadastro
            codigo, descricao = m.groups()
            encontrados.append(f"{codigo} PI {descricao.strip()}")
    if encontrados:
        texto_itens = "\n".join(encontrados)
        return cadastrar_itens_em_massa(texto_itens)
    return None  # Não encontrou padrão de cadastro

# --- Rotas para testes automatizados ---
@app.route('/admin/health')
def health_check():
    return jsonify({"status": "ok"}), 200

@app.route('/api/notifications')
def api_notifications():
    notifications = get_notifications()
    return jsonify({
        "notifications": notifications,
        "count": len(notifications)
    }), 200

if __name__ == '__main__':
    try:
        # Inicializar sistema
        init_db()
        
        # Verificar notificações iniciais (apenas se houver contexto)
        try:
            initial_notifications = get_notifications()
            if initial_notifications:
                logger.info(f"Sistema iniciado com {len(initial_notifications)} notificações ativas")
        except Exception as e:
            logger.warning(f"Não foi possível verificar notificações iniciais: {str(e)}")
        
        # Abrir navegador após 2 segundos
        Timer(2.0, abrir_browser).start()
        
        # Executar aplicação
        app.run(debug=True, host='0.0.0.0', port=5000)
        
    except Exception as e:
        logger.error(f"Erro fatal ao iniciar sistema: {str(e)}")
        print(f"ERRO FATAL: {str(e)}")
        input("Pressione Enter para sair...")