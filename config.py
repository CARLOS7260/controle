"""
Configurações do Sistema PerfilLine
"""
import os
from datetime import timedelta

class Config:
    """Configurações base"""
    SECRET_KEY = os.getenv('FLASK_SECRET_KEY', 'default-fallback-secret')
    SQLALCHEMY_TRACK_MODIFICATIONS = False
    SQLALCHEMY_ENGINE_OPTIONS = {
        'pool_pre_ping': True, 
        'pool_recycle': 300
    }
    
    # Configurações de segurança
    MAX_CONTENT_LENGTH = 10 * 1024 * 1024  # 10MB
    SESSION_COOKIE_SECURE = False  # True em produção com HTTPS
    SESSION_COOKIE_HTTPONLY = True
    SESSION_COOKIE_SAMESITE = 'Lax'
    
    # Configurações de cache
    CACHE_TIMEOUT = 300  # 5 minutos
    CACHE_MAX_SIZE = 1000
    
    # Configurações de backup
    BACKUP_MAX_FILES = 10
    BACKUP_RETENTION_DAYS = 30
    
    # Configurações de notificações
    LOW_STOCK_THRESHOLD = 5
    NOTIFICATION_CACHE_TIMEOUT = 300  # 5 minutos
    
    # Configurações de paginação
    DEFAULT_PAGE_SIZE = 20
    MAX_PAGE_SIZE = 100
    
    # Configurações de upload
    UPLOAD_FOLDER = 'uploads'
    ALLOWED_EXTENSIONS = {'xlsx', 'xls', 'csv'}
    MAX_FILE_SIZE = 5 * 1024 * 1024  # 5MB

class DevelopmentConfig(Config):
    """Configurações para desenvolvimento"""
    DEBUG = True
    SQLALCHEMY_DATABASE_URI = 'sqlite:///database/database.db'
    
class ProductionConfig(Config):
    """Configurações para produção"""
    DEBUG = False
    SQLALCHEMY_DATABASE_URI = os.getenv('DATABASE_URL', 'sqlite:///database/database.db')
    SESSION_COOKIE_SECURE = True
    
class TestingConfig(Config):
    """Configurações para testes"""
    TESTING = True
    SQLALCHEMY_DATABASE_URI = 'sqlite:///:memory:'
    WTF_CSRF_ENABLED = False

# Mapeamento de configurações
config = {
    'development': DevelopmentConfig,
    'production': ProductionConfig,
    'testing': TestingConfig,
    'default': DevelopmentConfig
} 