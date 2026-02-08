#!/usr/bin/env python3
"""
Processador de Notas Fiscais - Google Drive
Sistema de Auditoria de Obras com Persistência SQLite

Versão 3.0 - Melhorias:
- Persistência em SQLite para evitar reprocessamento
- Validação com Pydantic
- Sistema de logs robusto
- Tratamento de erros melhorado
- Retomada de processamento

Autor: Claude
Data: 2025
"""

import os
import pickle
import sqlite3
import logging
import time
from datetime import datetime
from pathlib import Path
from typing import Optional, List, Tuple
from enum import Enum
from functools import wraps

# Instalar dependências necessárias:
# pip install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client
# pip install anthropic openpyxl pydantic

try:
    from google.auth.transport.requests import Request
    from google.oauth2.credentials import Credentials
    from google_auth_oauthlib.flow import InstalledAppFlow
    from googleapiclient.discovery import build
    from googleapiclient.http import MediaIoBaseDownload
    import anthropic
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl import comments
    from pydantic import BaseModel, Field, field_validator, ValidationError, ConfigDict
    import io
    import base64
    import json
    import unicodedata
    from collections import defaultdict
except ImportError as e:
    print(f"❌ Erro: Biblioteca não encontrada - {e}")
    print("\n📦 Instale as dependências com:")
    print("pip install google-auth google-auth-oauthlib google-auth-httplib2 google-api-python-client anthropic openpyxl pydantic")
    exit(1)


# Configurações
SCOPES = ['https://www.googleapis.com/auth/drive.readonly']
FOLDER_ID = '1QzmuJGhwqG-0_FOIR6-ODkaCe1SRVGGe'
DB_FILE = 'auditoria_obras.db'
LOG_FILE = 'processamento.log'

# Configurações de Performance
BATCH_SIZE = 10  # Commit a cada N notas processadas
MAX_RETRIES = 3  # Tentativas máximas para API
RETRY_BASE_DELAY = 2  # Delay inicial em segundos (dobra a cada tentativa)

# Configurar logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s',
    handlers=[
        logging.FileHandler(LOG_FILE, encoding='utf-8'),
        logging.StreamHandler()
    ]
)
logger = logging.getLogger(__name__)


def normalizar_cnpj(cnpj_str: Optional[str]) -> str:
    """
    Normaliza CNPJ para formato padrão XX.XXX.XXX/XXXX-XX
    
    Args:
        cnpj_str: CNPJ em qualquer formato ou None
        
    Returns:
        CNPJ formatado ou valor padrão se inválido
    """
    if not cnpj_str:
        return "00.000.000/0000-00"
    
    # Remove tudo que não é dígito
    numeros = ''.join(c for c in str(cnpj_str) if c.isdigit())
    
    # Se não tem 14 dígitos, retorna padrão
    if len(numeros) != 14:
        logger.warning(f"⚠️ CNPJ com {len(numeros)} dígitos (esperado 14): {cnpj_str}")
        return "00.000.000/0000-00"
    
    # Formata: XX.XXX.XXX/XXXX-XX
    return f"{numeros[:2]}.{numeros[2:5]}.{numeros[5:8]}/{numeros[8:12]}-{numeros[12:14]}"


def normalizar_data(data_str: Optional[str]) -> str:
    """
    Normaliza data para formato DD/MM/AAAA
    
    Args:
        data_str: Data em qualquer formato ou None
        
    Returns:
        Data formatada ou valor padrão se inválida
    """
    if not data_str:
        return "01/01/1900"
    
    # Tentar parsear a data
    try:
        # Tentar formato DD/MM/AAAA
        dt = datetime.strptime(str(data_str), '%d/%m/%Y')
        return dt.strftime('%d/%m/%Y')
    except:
        pass
    
    try:
        # Tentar formato AAAA-MM-DD
        dt = datetime.strptime(str(data_str), '%Y-%m-%d')
        return dt.strftime('%d/%m/%Y')
    except:
        pass
    
    logger.warning(f"⚠️ Data inválida: {data_str}")
    return "01/01/1900"


def retry_with_exponential_backoff(max_retries: int = MAX_RETRIES, 
                                   base_delay: float = RETRY_BASE_DELAY):
    """
    Decorador para retry com backoff exponencial
    
    Args:
        max_retries: Número máximo de tentativas
        base_delay: Delay inicial em segundos (dobra a cada retry)
    
    Exemplo:
        Tentativa 1: falha -> espera 2s
        Tentativa 2: falha -> espera 4s  
        Tentativa 3: falha -> espera 8s
        Tentativa 4: erro definitivo
    """
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            last_exception = None
            
            for attempt in range(max_retries):
                try:
                    return func(*args, **kwargs)
                    
                except anthropic.RateLimitError as e:
                    last_exception = e
                    if attempt < max_retries - 1:
                        delay = base_delay * (2 ** attempt)
                        logger.warning(
                            f"⏳ Rate limit atingido. Tentativa {attempt + 1}/{max_retries}. "
                            f"Aguardando {delay}s..."
                        )
                        time.sleep(delay)
                    else:
                        logger.error(f"❌ Rate limit após {max_retries} tentativas")
                        
                except (anthropic.APIConnectionError, anthropic.APITimeoutError) as e:
                    last_exception = e
                    if attempt < max_retries - 1:
                        delay = base_delay * (2 ** attempt)
                        logger.warning(
                            f"⏳ Erro de conexão. Tentativa {attempt + 1}/{max_retries}. "
                            f"Aguardando {delay}s..."
                        )
                        time.sleep(delay)
                    else:
                        logger.error(f"❌ Erro de conexão após {max_retries} tentativas")
                        
                except anthropic.APIError as e:
                    last_exception = e
                    if attempt < max_retries - 1:
                        delay = base_delay * (2 ** attempt)
                        logger.warning(
                            f"⏳ Erro da API. Tentativa {attempt + 1}/{max_retries}. "
                            f"Aguardando {delay}s..."
                        )
                        time.sleep(delay)
                    else:
                        logger.error(f"❌ Erro da API após {max_retries} tentativas")
                        
                except Exception as e:
                    # Outros erros não devem ter retry
                    logger.error(f"❌ Erro não recuperável: {type(e).__name__}: {e}")
                    raise
            
            # Se chegou aqui, todas as tentativas falharam
            raise last_exception
            
        return wrapper
    return decorator


class StatusProcessamento(str, Enum):
    """Status do processamento de uma nota"""
    PENDENTE = "pendente"
    PROCESSADO = "processado"
    ERRO = "erro"
    VALIDACAO_FALHOU = "validacao_falhou"


class NotaFiscal(BaseModel):
    """Modelo Pydantic para validação de dados da nota fiscal"""
    
    model_config = ConfigDict(use_enum_values=True)
    
    fornecedor: str = Field(..., min_length=3, max_length=200)
    cnpj: str = Field(..., pattern=r'^\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}$')
    cnpj_destinatario: Optional[str] = Field(None, pattern=r'^\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}$')
    endereco_entrega: Optional[str] = Field(None, max_length=500)
    valor: float = Field(..., gt=0, lt=10000000)  # Valor entre 0 e 10 milhões
    data: str = Field(..., pattern=r'^\d{2}/\d{2}/\d{4}$')
    produtos: str = Field(..., max_length=500)
    arquivo: str = Field(..., min_length=1)
    linha_orcamento: Optional[str] = None
    prestador: Optional[str] = None
    
    @field_validator('data')
    @classmethod
    def validar_data(cls, v):
        """Valida se a data é válida"""
        try:
            datetime.strptime(v, '%d/%m/%Y')
            return v
        except ValueError:
            raise ValueError(f'Data inválida: {v}. Use formato DD/MM/AAAA')
    
    @field_validator('cnpj', 'cnpj_destinatario')
    @classmethod
    def validar_cnpj(cls, v):
        """Valida formato básico do CNPJ"""
        if v is None:
            return v
        # Remove formatação
        numeros = v.replace('.', '').replace('/', '').replace('-', '')
        if len(numeros) != 14:
            raise ValueError(f'CNPJ deve ter 14 dígitos: {v}')
        return v


class DatabaseManager:
    """Gerenciador de banco de dados SQLite com suporte a batching"""
    
    def __init__(self, db_file: str):
        self.db_file = db_file
        self.conn = None
        self.batch_counter = 0
        self.inicializar_banco()
    
    def conectar(self):
        """Conecta ao banco de dados"""
        if self.conn is None:
            self.conn = sqlite3.connect(self.db_file)
            self.conn.row_factory = sqlite3.Row
        return self.conn
    
    def desconectar(self):
        """Desconecta do banco de dados"""
        if self.conn:
            self.conn.close()
            self.conn = None
            self.batch_counter = 0
    
    def commit_batch(self, force: bool = False):
        """
        Faz commit em batch para otimizar performance
        
        Args:
            force: Se True, faz commit independente do contador
        """
        if self.conn:
            self.batch_counter += 1
            
            if force or self.batch_counter >= BATCH_SIZE:
                self.conn.commit()
                if self.batch_counter > 0:
                    logger.debug(f"💾 Commit em batch: {self.batch_counter} operações")
                self.batch_counter = 0
    
    def inicializar_banco(self):
        """Cria as tabelas se não existirem"""
        conn = self.conectar()
        cursor = conn.cursor()
        
        # Tabela principal de notas fiscais
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS notas_fiscais (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                arquivo TEXT UNIQUE NOT NULL,
                fornecedor TEXT NOT NULL,
                cnpj TEXT NOT NULL,
                cnpj_destinatario TEXT,
                endereco_entrega TEXT,
                valor REAL NOT NULL,
                data TEXT NOT NULL,
                produtos TEXT,
                linha_orcamento TEXT,
                prestador TEXT,
                status TEXT NOT NULL,
                duplicata BOOLEAN DEFAULT 0,
                data_processamento TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
                erro_mensagem TEXT,
                dados_json TEXT
            )
        ''')
        
        # Tabela de log de processamento
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS log_processamento (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                arquivo TEXT NOT NULL,
                status TEXT NOT NULL,
                mensagem TEXT,
                timestamp TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        
        # Índices para performance
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_arquivo ON notas_fiscais(arquivo)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_status ON notas_fiscais(status)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_fornecedor ON notas_fiscais(fornecedor)')
        cursor.execute('CREATE INDEX IF NOT EXISTS idx_duplicata ON notas_fiscais(duplicata)')
        
        conn.commit()
        # NÃO desconectar aqui - manter conexão aberta para operações subsequentes
        logger.info(f"✅ Banco de dados inicializado: {self.db_file}")
    
    def arquivo_ja_processado(self, nome_arquivo: str) -> bool:
        """Verifica se um arquivo já foi processado com sucesso"""
        if self.conn is None:
            self.conectar()
        
        cursor = self.conn.cursor()
        
        cursor.execute('''
            SELECT COUNT(*) FROM notas_fiscais 
            WHERE arquivo = ? AND status = ?
        ''', (nome_arquivo, StatusProcessamento.PROCESSADO.value))
        
        return cursor.fetchone()[0] > 0
    
    def inserir_nota(self, nota: NotaFiscal, status: StatusProcessamento, 
                     erro_mensagem: Optional[str] = None, auto_commit: bool = False):
        """
        Insere ou atualiza uma nota fiscal no banco
        
        Args:
            nota: Objeto NotaFiscal validado
            status: Status do processamento
            erro_mensagem: Mensagem de erro, se houver
            auto_commit: Se True, faz commit imediatamente (padrão: batch)
        """
        if self.conn is None:
            raise RuntimeError("Banco não conectado. Chame conectar() primeiro.")
        
        cursor = self.conn.cursor()
        
        try:
            dados_json = nota.model_dump_json()
            
            cursor.execute('''
                INSERT OR REPLACE INTO notas_fiscais 
                (arquivo, fornecedor, cnpj, cnpj_destinatario, endereco_entrega,
                 valor, data, produtos, linha_orcamento, prestador, 
                 status, erro_mensagem, dados_json)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                nota.arquivo,
                nota.fornecedor,
                nota.cnpj,
                nota.cnpj_destinatario,
                nota.endereco_entrega,
                nota.valor,
                nota.data,
                nota.produtos,
                nota.linha_orcamento,
                nota.prestador,
                status.value,
                erro_mensagem,
                dados_json
            ))
            
            # Commit em batch ou imediato
            if auto_commit:
                self.conn.commit()
            else:
                self.commit_batch()
            
            logger.info(f"✅ Nota salva no banco: {nota.arquivo}")
            
        except Exception as e:
            self.conn.rollback()
            logger.error(f"❌ Erro ao inserir nota {nota.arquivo}: {e}")
            raise
    
    def registrar_erro(self, nome_arquivo: str, erro_mensagem: str, auto_commit: bool = False):
        """
        Registra um erro de processamento
        
        Args:
            nome_arquivo: Nome do arquivo que falhou
            erro_mensagem: Descrição do erro
            auto_commit: Se True, faz commit imediatamente
        """
        if self.conn is None:
            raise RuntimeError("Banco não conectado. Chame conectar() primeiro.")
        
        cursor = self.conn.cursor()
        
        try:
            # Inserir na tabela de notas com status de erro
            cursor.execute('''
                INSERT OR REPLACE INTO notas_fiscais 
                (arquivo, fornecedor, cnpj, valor, data, produtos, 
                 status, erro_mensagem)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                nome_arquivo,
                'ERRO',
                '00.000.000/0000-00',
                0.0,
                '01/01/1900',
                'ERRO NO PROCESSAMENTO',
                StatusProcessamento.ERRO.value,
                erro_mensagem
            ))
            
            # Inserir no log
            cursor.execute('''
                INSERT INTO log_processamento (arquivo, status, mensagem)
                VALUES (?, ?, ?)
            ''', (nome_arquivo, StatusProcessamento.ERRO.value, erro_mensagem))
            
            # Commit em batch ou imediato
            if auto_commit:
                self.conn.commit()
            else:
                self.commit_batch()
            
            logger.error(f"❌ Erro registrado para {nome_arquivo}: {erro_mensagem}")
            
        except Exception as e:
            self.conn.rollback()
            logger.error(f"❌ Erro ao registrar erro: {e}")
    
    def obter_todas_notas(self) -> List[dict]:
        """Retorna todas as notas processadas (incluindo com erros de validação)"""
        if self.conn is None:
            self.conectar()
        
        cursor = self.conn.cursor()
        
        # MUDANÇA: Incluir também notas com VALIDACAO_FALHOU
        cursor.execute('''
            SELECT * FROM notas_fiscais 
            WHERE status IN (?, ?)
            ORDER BY data, fornecedor
        ''', (StatusProcessamento.PROCESSADO.value, StatusProcessamento.VALIDACAO_FALHOU.value))
        
        return [dict(row) for row in cursor.fetchall()]
    
    def obter_estatisticas(self) -> dict:
        """Retorna estatísticas do processamento"""
        if self.conn is None:
            self.conectar()
        
        cursor = self.conn.cursor()
        
        stats = {}
        
        # Total por status
        cursor.execute('SELECT status, COUNT(*) FROM notas_fiscais GROUP BY status')
        stats['por_status'] = dict(cursor.fetchall())
        
        # Total de duplicatas
        cursor.execute('SELECT COUNT(*) FROM notas_fiscais WHERE duplicata = 1')
        stats['duplicatas'] = cursor.fetchone()[0]
        
        # Valor total processado
        cursor.execute('''
            SELECT SUM(valor) FROM notas_fiscais 
            WHERE status = ?
        ''', (StatusProcessamento.PROCESSADO.value,))
        stats['valor_total'] = cursor.fetchone()[0] or 0.0
        
        return stats
    
    def marcar_duplicatas(self):
        """Marca notas duplicadas no banco de dados"""
        if self.conn is None:
            self.conectar()
        
        cursor = self.conn.cursor()
        
        # Primeiro, resetar todas as marcações
        cursor.execute('UPDATE notas_fiscais SET duplicata = 0')
        
        # Encontrar duplicatas: mesmo valor, data e fornecedor normalizado
        cursor.execute('''
            SELECT 
                ROUND(valor, 2) as valor_arredondado,
                data,
                UPPER(REPLACE(REPLACE(fornecedor, ' ', ''), '.', '')) as fornecedor_norm,
                GROUP_CONCAT(id) as ids
            FROM notas_fiscais
            WHERE status = ?
            GROUP BY valor_arredondado, data, fornecedor_norm
            HAVING COUNT(*) > 1
        ''', (StatusProcessamento.PROCESSADO.value,))
        
        grupos_duplicados = cursor.fetchall()
        total_duplicatas = 0
        
        for grupo in grupos_duplicados:
            ids = grupo[3].split(',')
            # Marcar todos os IDs deste grupo como duplicatas
            for id_nota in ids:
                cursor.execute('UPDATE notas_fiscais SET duplicata = 1 WHERE id = ?', (id_nota,))
                total_duplicatas += 1
        
        self.conn.commit()
        
        logger.info(f"🔍 {total_duplicatas} notas marcadas como duplicatas em {len(grupos_duplicados)} grupos")
        return total_duplicatas, len(grupos_duplicados)


def autenticar_google_drive():
    """Autentica com o Google Drive e retorna o serviço"""
    creds = None
    token_file = 'token.pickle'
    
    if os.path.exists(token_file):
        with open(token_file, 'rb') as token:
            creds = pickle.load(token)
    
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            if not os.path.exists('credentials.json'):
                logger.error("❌ Arquivo 'credentials.json' não encontrado!")
                print("\n📝 Para obter o credentials.json:")
                print("1. Acesse: https://console.cloud.google.com/apis/credentials")
                print("2. Crie um projeto (se não tiver)")
                print("3. Ative a API do Google Drive")
                print("4. Crie credenciais OAuth 2.0 para 'Desktop app'")
                print("5. Baixe o arquivo JSON e renomeie para 'credentials.json'")
                exit(1)
            
            flow = InstalledAppFlow.from_client_secrets_file('credentials.json', SCOPES)
            creds = flow.run_local_server(port=0)
        
        with open(token_file, 'wb') as token:
            pickle.dump(creds, token)
    
    return build('drive', 'v3', credentials=creds)


def listar_subpastas(service, parent_folder_id):
    """Lista todas as subpastas dentro de uma pasta"""
    query = f"'{parent_folder_id}' in parents and mimeType='application/vnd.google-apps.folder' and trashed=false"
    
    results = service.files().list(
        q=query,
        fields="files(id, name)",
        orderBy="name"
    ).execute()
    
    return results.get('files', [])


def listar_pdfs_na_pasta(service, folder_id):
    """Lista todos os PDFs em uma pasta"""
    query = f"'{folder_id}' in parents and mimeType='application/pdf' and trashed=false"
    
    results = service.files().list(
        q=query,
        fields="files(id, name, size)",
        orderBy="name"
    ).execute()
    
    return results.get('files', [])


def baixar_pdf(service, file_id):
    """Baixa um PDF do Google Drive e retorna os bytes"""
    request = service.files().get_media(fileId=file_id)
    
    file_handle = io.BytesIO()
    downloader = MediaIoBaseDownload(file_handle, request)
    
    done = False
    while not done:
        status, done = downloader.next_chunk()
    
    file_handle.seek(0)
    return file_handle.read()


@retry_with_exponential_backoff(max_retries=MAX_RETRIES, base_delay=RETRY_BASE_DELAY)
def extrair_dados_nota_fiscal(pdf_bytes, nome_arquivo, cliente_anthropic) -> Optional[dict]:
    """Usa a API do Claude para extrair dados da nota fiscal"""
    
    pdf_base64 = base64.standard_b64encode(pdf_bytes).decode('utf-8')
    
    prompt = """Analise esta nota fiscal (DANFE) em PDF e extraia as seguintes informações em formato JSON.

INSTRUÇÕES IMPORTANTES:

1. EMITENTE (Fornecedor):
   - Aparece no TOPO do documento
   - É quem EMITE a nota fiscal
   - Extraia para os campos "fornecedor" e "cnpj"

2. DESTINATÁRIO:
   - Aparece na seção "DESTINATÁRIO/REMETENTE"
   - É quem RECEBE a mercadoria
   - Extraia o CNPJ para "cnpj_destinatario"

3. ENDEREÇO DE ENTREGA (MUITO IMPORTANTE):
   - Procure nas seções:
     * "INFORMAÇÕES COMPLEMENTARES"
     * "DADOS ADICIONAIS"
     * "OBSERVAÇÕES"
     * "LOCAL DE ENTREGA"
   - Busque termos como:
     * "Entregar em:", "Local de entrega:", "Endereço de entrega:"
     * "End. Entrega:", "Destino:", "Delivery:"
   - O endereço pode estar em formato livre ou estruturado
   - Capture o endereço COMPLETO (rua, número, bairro, cidade, estado, CEP)
   - Se não encontrar nenhuma menção específica, use null

Formato do JSON a retornar:

{
    "fornecedor": "Nome completo da empresa EMITENTE",
    "cnpj": "XX.XXX.XXX/XXXX-XX (CNPJ do emitente)",
    "cnpj_destinatario": "XX.XXX.XXX/XXXX-XX (CNPJ do destinatário, ou null)",
    "endereco_entrega": "Endereço completo de entrega ou null",
    "valor": número (valor total em reais, use ponto como decimal, sem R$),
    "data": "DD/MM/AAAA (data de emissão)",
    "produtos": "Lista dos principais produtos (máximo 200 caracteres)"
}

EXEMPLOS DE ENDEREÇOS DE ENTREGA VÁLIDOS:
- "Rua das Flores, 123 - Jardim Paulista - São Paulo/SP - CEP 01234-567"
- "Obra - Canteiro 5 - Av. Industrial, 1000 - Guarulhos/SP"
- "Depósito Central - Rua ABC, 500 - Galpão 3 - Campinas/SP"

Retorne APENAS o JSON, sem texto adicional."""

    try:
        message = cliente_anthropic.messages.create(
            model="claude-sonnet-4-20250514",
            max_tokens=1500,
            messages=[
                {
                    "role": "user",
                    "content": [
                        {
                            "type": "document",
                            "source": {
                                "type": "base64",
                                "media_type": "application/pdf",
                                "data": pdf_base64
                            }
                        },
                        {
                            "type": "text",
                            "text": prompt
                        }
                    ]
                }
            ]
        )
        
        resposta = message.content[0].text.strip()
        
        # Remover markdown se tiver
        if resposta.startswith('```'):
            resposta = resposta.split('```')[1]
            if resposta.startswith('json'):
                resposta = resposta[4:]
            resposta = resposta.strip()
        
        dados = json.loads(resposta)
        dados['arquivo'] = nome_arquivo
        
        logger.info(f"✅ Dados extraídos de {nome_arquivo}")
        return dados
        
    except json.JSONDecodeError as e:
        logger.error(f"❌ Erro ao parsear JSON de {nome_arquivo}: {e}")
        logger.error(f"Resposta recebida: {resposta[:200]}")
        return None
    except Exception as e:
        logger.error(f"❌ Erro ao processar {nome_arquivo}: {e}")
        return None


def processar_nota(pdf_bytes, nome_arquivo, linha_orcamento, prestador, 
                   cliente_anthropic, db: DatabaseManager) -> bool:
    """
    Processa uma única nota fiscal com tratamento de erros robusto
    SEMPRE salva a nota, mesmo com erros de validação
    """
    
    try:
        # Extrair dados
        dados_brutos = extrair_dados_nota_fiscal(pdf_bytes, nome_arquivo, cliente_anthropic)
        
        if not dados_brutos:
            # Se falhou completamente na extração, salvar registro de erro
            db.registrar_erro(nome_arquivo, "Falha na extração de dados pela IA")
            return False
        
        # Adicionar contexto
        dados_brutos['linha_orcamento'] = linha_orcamento
        dados_brutos['prestador'] = prestador
        
        # NOVA LÓGICA: Normalizar dados ANTES da validação
        dados_normalizados = {
            'fornecedor': str(dados_brutos.get('fornecedor', 'NÃO IDENTIFICADO'))[:200],
            'cnpj': normalizar_cnpj(dados_brutos.get('cnpj')),
            'cnpj_destinatario': normalizar_cnpj(dados_brutos.get('cnpj_destinatario')) if dados_brutos.get('cnpj_destinatario') else None,
            'endereco_entrega': str(dados_brutos.get('endereco_entrega', ''))[:500] if dados_brutos.get('endereco_entrega') else None,
            'valor': max(0.01, float(dados_brutos.get('valor', 0.01))),
            'data': normalizar_data(dados_brutos.get('data')),
            'produtos': str(dados_brutos.get('produtos', 'NÃO ESPECIFICADO'))[:500],
            'arquivo': nome_arquivo,
            'linha_orcamento': linha_orcamento,
            'prestador': prestador
        }
        
        # Validar com Pydantic
        try:
            nota_validada = NotaFiscal(**dados_normalizados)
            
            # Se validou, salvar como PROCESSADO
            db.inserir_nota(nota_validada, StatusProcessamento.PROCESSADO)
            logger.info(f"✅ Nota processada com sucesso: {nome_arquivo}")
            return True
            
        except ValidationError as e:
            # IMPORTANTE: Mesmo com erro de validação, TENTAR SALVAR
            erro_msg = f"Validação falhou: {str(e)}"
            logger.warning(f"⚠️ {erro_msg} - Salvando com valores padrão")
            
            # Criar nota com valores mais seguros para campos que falharam
            try:
                # Garantir que TODOS os campos tenham valores válidos
                nota_segura = NotaFiscal(
                    fornecedor=dados_normalizados.get('fornecedor', 'ERRO NA EXTRAÇÃO')[:200],
                    cnpj=normalizar_cnpj(dados_normalizados.get('cnpj', '00.000.000/0000-00')),
                    cnpj_destinatario=None,  # Remover se causar problema
                    endereco_entrega=None,  # Remover se causar problema
                    valor=max(0.01, float(dados_normalizados.get('valor', 0.01))),
                    data=normalizar_data(dados_normalizados.get('data', '01/01/1900')),
                    produtos=dados_normalizados.get('produtos', 'ERRO NA EXTRAÇÃO')[:500],
                    arquivo=nome_arquivo,
                    linha_orcamento=linha_orcamento,
                    prestador=prestador
                )
                
                # Salvar com status VALIDACAO_FALHOU mas INCLUIR NO EXCEL
                db.inserir_nota(nota_segura, StatusProcessamento.VALIDACAO_FALHOU, erro_msg)
                logger.warning(f"⚠️ Nota salva com erros: {nome_arquivo}")
                return True  # ← MUDANÇA: retorna True para indicar que foi salva
                
            except Exception as e2:
                # Se ainda assim falhar, registrar erro mas não travar
                logger.error(f"❌ Impossível salvar nota {nome_arquivo}: {e2}")
                db.registrar_erro(nome_arquivo, f"Validação e salvamento falharam: {str(e2)}")
                return False
    
    except Exception as e:
        erro_msg = f"Erro inesperado: {str(e)}"
        logger.error(f"❌ {erro_msg} - {nome_arquivo}")
        db.registrar_erro(nome_arquivo, erro_msg)
        return False


def gerar_excel_do_banco(db: DatabaseManager, arquivo_saida: str):
    """Gera planilha Excel lendo dados do banco SQLite"""
    
    logger.info("📊 Gerando planilha Excel do banco de dados...")
    
    notas = db.obter_todas_notas()
    
    if not notas:
        logger.warning("⚠️ Nenhuma nota processada para gerar Excel")
        return 0
    
    # Criar workbook
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Notas Fiscais"
    
    # Cabeçalhos - ADICIONANDO STATUS DE VALIDAÇÃO
    headers = ['ID', 'Linha Orçamento', 'Prestador', 'Fornecedor', 'CNPJ Emitente', 
               'CNPJ Destinatário', 'Endereço Entrega', 'Valor', 
               'Data', 'Produtos', 'Arquivo', 'Status Validação', 'Status Duplicata', 'Data Processamento']
    
    # Estilizar cabeçalho
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    # Definir larguras - ADICIONADA COLUNA STATUS VALIDAÇÃO
    larguras = [8, 25, 25, 30, 20, 20, 50, 15, 12, 50, 40, 20, 20, 18]
    for idx, largura in enumerate(larguras, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(idx)].width = largura
    
    # Adicionar dados
    for idx, nota in enumerate(notas, start=2):
        ws[f'A{idx}'] = nota['id']
        ws[f'B{idx}'] = nota['linha_orcamento']
        ws[f'C{idx}'] = nota['prestador']
        ws[f'D{idx}'] = nota['fornecedor']
        ws[f'E{idx}'] = nota['cnpj']
        ws[f'F{idx}'] = nota['cnpj_destinatario']
        ws[f'G{idx}'] = nota['endereco_entrega']
        ws[f'H{idx}'] = nota['valor']
        ws[f'I{idx}'] = nota['data']
        ws[f'J{idx}'] = nota['produtos']
        ws[f'K{idx}'] = nota['arquivo']
        
        # NOVA COLUNA: Status de Validação
        if nota['status'] == StatusProcessamento.VALIDACAO_FALHOU.value:
            ws[f'L{idx}'] = 'Erro na Validação'
            ws[f'L{idx}'].fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
            ws[f'L{idx}'].font = Font(color="9C5700", bold=True)
            # Adicionar comentário com erro
            if nota.get('erro_mensagem'):
                ws[f'L{idx}'].comment = comments.Comment(nota['erro_mensagem'][:500], "Sistema")
        else:
            ws[f'L{idx}'] = 'OK'
            ws[f'L{idx}'].fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            ws[f'L{idx}'].font = Font(color="006100")
        
        # Status de duplicata (MOVIDO PARA COLUNA M)
        if nota['duplicata']:
            ws[f'M{idx}'] = 'Potencialmente Duplicado'
            ws[f'M{idx}'].fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            ws[f'M{idx}'].font = Font(color="9C0006", bold=True)
        else:
            ws[f'M{idx}'] = 'OK'
            ws[f'M{idx}'].fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            ws[f'M{idx}'].font = Font(color="006100")
        
        ws[f'N{idx}'] = nota['data_processamento']
        
        # Formatação
        ws[f'H{idx}'].number_format = 'R$ #,##0.00'
        ws[f'E{idx}'].alignment = Alignment(horizontal="left")
        ws[f'F{idx}'].alignment = Alignment(horizontal="left")
        ws[f'G{idx}'].alignment = Alignment(horizontal="left", wrap_text=True)
        
        # Borda - ATUALIZADO PARA 14 COLUNAS
        thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        for col in range(1, 15):  # 14 colunas agora
            ws.cell(row=idx, column=col).border = thin_border
    
    # Linha de total
    total_row = ws.max_row + 2
    ws[f'A{total_row}'] = 'TOTAL GERAL:'
    ws[f'A{total_row}'].font = Font(bold=True, size=12)
    ws.cell(row=total_row, column=1).alignment = Alignment(horizontal="right")
    
    total_valor = sum(nota['valor'] for nota in notas)
    ws[f'H{total_row}'] = total_valor
    ws[f'H{total_row}'].font = Font(bold=True, size=12)
    ws[f'H{total_row}'].number_format = 'R$ #,##0.00'
    ws[f'H{total_row}'].fill = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")
    
    # Informações adicionais
    info_row = ws.max_row + 2
    ws[f'A{info_row}'] = f'Relatório gerado em: {datetime.now().strftime("%d/%m/%Y %H:%M")}'
    ws[f'A{info_row}'].font = Font(italic=True, size=9)
    
    stats = db.obter_estatisticas()
    if stats.get('duplicatas', 0) > 0:
        info_row += 1
        ws[f'A{info_row}'] = f'⚠️ {stats["duplicatas"]} notas marcadas como potencialmente duplicadas'
        ws[f'A{info_row}'].font = Font(italic=True, size=9, color="9C0006")
    
    # Congelar painéis e filtros - ATUALIZADO PARA 14 COLUNAS
    ws.freeze_panes = 'B2'
    ws.auto_filter.ref = f"A1:N{len(notas) + 1}"
    
    # Salvar
    wb.save(arquivo_saida)
    logger.info(f"✅ Planilha gerada: {arquivo_saida}")
    
    return total_valor


def main():
    """Função principal"""
    
    print("=" * 80)
    print("  📊 SISTEMA DE AUDITORIA DE OBRAS - v3.1")
    print("  💾 SQLite com Batching | 🔄 Retry com Backoff Exponencial")
    print("=" * 80)
    print()
    
    # Inicializar banco de dados
    db = DatabaseManager(DB_FILE)
    
    # Verificar chave da API
    api_key = os.environ.get('ANTHROPIC_API_KEY')
    if not api_key:
        logger.error("❌ ANTHROPIC_API_KEY não encontrada!")
        print("\n📝 Para configurar:")
        print("export ANTHROPIC_API_KEY='sua-chave-aqui'")
        exit(1)
    
    cliente_anthropic = anthropic.Anthropic(api_key=api_key)
    
    # Autenticar Google Drive
    logger.info("🔐 Autenticando com Google Drive...")
    service = autenticar_google_drive()
    logger.info("✅ Autenticado!\n")
    
    # Listar linhas de orçamento
    logger.info(f"📁 Buscando linhas de orçamento...")
    linhas_orcamento = listar_subpastas(service, FOLDER_ID)
    
    if not linhas_orcamento:
        logger.error("❌ Nenhuma linha de orçamento encontrada!")
        exit(1)
    
    logger.info(f"✅ Encontradas {len(linhas_orcamento)} linhas de orçamento")
    logger.info(f"⚙️ Configuração: Batch size = {BATCH_SIZE}, Max retries = {MAX_RETRIES}\n")
    
    # Estatísticas de processamento
    total_pdfs = 0
    processados = 0
    pulados = 0
    erros = 0
    
    # OTIMIZAÇÃO: Conexão já foi aberta em __init__ -> inicializar_banco()
    # Não precisa chamar db.conectar() novamente
    
    try:
        # Processar cada linha
        for linha in linhas_orcamento:
            linha_nome = linha['name']
            print(f"\n📋 LINHA: {linha_nome}")
            print("─" * 80)
        
            prestadores = listar_subpastas(service, linha['id'])
        
            if not prestadores:
                logger.warning(f"⚠️ Nenhum prestador em {linha_nome}")
                continue
        
            logger.info(f"Encontrados {len(prestadores)} prestadores")
        
            for prestador in prestadores:
                prestador_nome = prestador['name']
                logger.info(f"  📂 Prestador: {prestador_nome}")
                
                # Listar PDFs do prestador
                pdfs = listar_pdfs_na_pasta(service, prestador['id'])
                total_pdfs += len(pdfs)
            
                if not pdfs:
                    logger.warning(f"    ⚠️ Nenhum PDF encontrado")
                    continue
            
                logger.info(f"    📄 {len(pdfs)} PDFs encontrados")
            
                for pdf in pdfs:
                    nome_arquivo = pdf['name']
                
                    # Verificar se já foi processado
                    if db.arquivo_ja_processado(nome_arquivo):
                        logger.info(f"    ⏭️ {nome_arquivo} - JÁ PROCESSADO (pulando)")
                        pulados += 1
                        continue
                
                    print(f"    📖 Processando: {nome_arquivo}...", end=' ')
                
                    try:
                        # Baixar PDF
                        pdf_bytes = baixar_pdf(service, pdf['id'])
                    
                        # Processar nota
                        sucesso = processar_nota(
                            pdf_bytes,
                            nome_arquivo,
                            linha_nome,
                            prestador_nome,
                            cliente_anthropic,
                            db
                        )
                    
                        if sucesso:
                            processados += 1
                            print("✅")
                        else:
                            erros += 1
                            print("❌")
                
                    except Exception as e:
                        logger.error(f"❌ Erro fatal ao processar {nome_arquivo}: {e}")
                        db.registrar_erro(nome_arquivo, f"Erro fatal: {str(e)}")
                        erros += 1
                        print("💥")
            
            # OTIMIZAÇÃO: Commit ao final de cada prestador
            logger.info(f"    💾 Finalizando lote do prestador {prestador_nome}")
            db.commit_batch(force=True)
            print()
        
        print()
    
        # Commit final de segurança
        logger.info("💾 Commit final de todas as operações")
        db.commit_batch(force=True)
        
    finally:
        # IMPORTANTE: Sempre desconectar ao final
        db.desconectar()
    
    # Marcar duplicatas
    print("\n" + "=" * 80)
    logger.info("🔍 Detectando duplicatas...")
    num_duplicatas, num_grupos = db.marcar_duplicatas()
    
    # Gerar Excel
    print("=" * 80)
    arquivo_saida = f"auditoria_obras_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    logger.info(f"📊 Gerando planilha Excel...")
    total_valor = gerar_excel_do_banco(db, arquivo_saida)
    
    # Estatísticas finais
    stats = db.obter_estatisticas()
    
    print("\n" + "=" * 80)
    print("  ✅ PROCESSAMENTO CONCLUÍDO!")
    print("=" * 80)
    print(f"\n📊 ESTATÍSTICAS:")
    print(f"  • Total de PDFs encontrados: {total_pdfs}")
    print(f"  • Processados com sucesso: {processados}")
    print(f"  • Já processados (pulados): {pulados}")
    print(f"  • Erros de processamento: {erros}")
    print(f"  • Duplicatas detectadas: {num_duplicatas} em {num_grupos} grupos")
    print(f"\n💰 VALORES:")
    print(f"  • Valor total processado: R$ {total_valor:,.2f}")
    print(f"\n📁 ARQUIVOS GERADOS:")
    print(f"  • Banco de dados: {DB_FILE}")
    print(f"  • Planilha Excel: {arquivo_saida}")
    print(f"  • Log: {LOG_FILE}")
    
    # Estatísticas do banco
    print(f"\n📈 STATUS NO BANCO DE DADOS:")
    for status, count in stats.get('por_status', {}).items():
        print(f"  • {status}: {count}")
    
    print("\n" + "=" * 80)
    logger.info("🎉 Processamento finalizado!")


if __name__ == "__main__":
    main()
