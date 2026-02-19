import pandas as pd
import mysql.connector
from mysql.connector import Error
import re
import zipfile
from datetime import datetime
import os
import json
import time
import signal
import sys
import bcrypt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
import warnings
warnings.filterwarnings('ignore')

# ============================================
# CONFIGURAÇÕES
# ============================================
DB_CONFIG = {
    'host': '31.97.160.164',
    'user': 'blackcode',
    'password': '@BlackCode2424',
    'database': 'chatboot',
    'charset': 'utf8mb4',
    'connection_timeout': 600,
    'autocommit': False,
    'use_pure': True
}

ARQUIVO_EXCEL   = 'profissionais.xlsx'    
CHECKPOINT_FILE = 'checkpoint_profissionais.json'
LOG_FILE        = 'log_migracao_profissionais.txt'
RELATORIO_ERROS = 'relatorio_erros_profissionais.pdf'
BATCH_SIZE      = 50
EMPRESA_ID      = 5
SENHA_PADRAO    = '123456'

# ============================================
# FIX: CORRIGE XLSX COM ESTILOS CORROMPIDOS
# ============================================
def fix_xlsx_styles(src_path: str) -> str:
    """
    O AppBarber exporta arquivos com <fill/> vazios no styles.xml,
    o que causa TypeError nas versões recentes do openpyxl.
    Esta função cria uma cópia corrigida e retorna o caminho dela.
    """
    dst_path = src_path.replace('.xlsx', '_fixed.xlsx')
    with zipfile.ZipFile(src_path, 'r') as zin, \
         zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/styles.xml':
                xml = data.decode('utf-8')
                xml = re.sub(
                    r'<fill/>',
                    '<fill><patternFill patternType="none"/></fill>',
                    xml
                )
                data = xml.encode('utf-8')
            zout.writestr(item, data)
    return dst_path

# ============================================
# HASH DE SENHA
# ============================================
def hash_password(password):
    salt = bcrypt.gensalt(rounds=10)
    hashed = bcrypt.hashpw(password.encode('utf-8'), salt)
    return hashed.decode('utf-8')

# ============================================
# CHECKPOINT
# ============================================
class CheckpointManager:
    def __init__(self, arquivo):
        self.arquivo = arquivo
        self.checkpoint = self._carregar()

    def _carregar(self):
        if os.path.exists(self.arquivo):
            try:
                with open(self.arquivo, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                self.log(f"📌 Checkpoint carregado: índice {data.get('ultimo_indice', 0)}")
                return data
            except Exception:
                self.log("⚠️ Checkpoint corrompido, recomeçando")
        else:
            self.log("📌 Nenhum checkpoint encontrado, começando do início")
        return self._novo()

    def _novo(self):
        return {
            'ultimo_indice': 0,
            'total_inseridos': 0,
            'total_atualizados': 0,
            'total_ignorados': 0,
            'erros': [],
            'usuarios_processados': [],
            'timestamp_inicio': datetime.now().isoformat(),
            'ultima_atualizacao': datetime.now().isoformat()
        }

    def salvar(self, indice, stats=None, username=None):
        self.checkpoint['ultimo_indice'] = indice
        self.checkpoint['ultima_atualizacao'] = datetime.now().isoformat()
        if stats:
            self.checkpoint['total_inseridos']  = stats.get('inseridos',  self.checkpoint['total_inseridos'])
            self.checkpoint['total_atualizados'] = stats.get('atualizados', self.checkpoint['total_atualizados'])
            self.checkpoint['total_ignorados']   = stats.get('ignorados',  self.checkpoint['total_ignorados'])
        if username and username not in self.checkpoint['usuarios_processados']:
            self.checkpoint['usuarios_processados'].append(username)
            if len(self.checkpoint['usuarios_processados']) > 1000:
                self.checkpoint['usuarios_processados'] = self.checkpoint['usuarios_processados'][-1000:]
        with open(self.arquivo, 'w', encoding='utf-8') as f:
            json.dump(self.checkpoint, f, indent=2, ensure_ascii=False)
        self.log(f"Checkpoint salvo: índice {indice}")

    def adicionar_erro(self, erro):
        self.checkpoint['erros'].append(erro)
        if len(self.checkpoint['erros']) > 100:
            self.checkpoint['erros'] = self.checkpoint['erros'][-100:]

    def log(self, mensagem):
        linha = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {mensagem}"
        print(linha)
        with open(LOG_FILE, 'a', encoding='utf-8') as f:
            f.write(linha + '\n')

# ============================================
# BANCO DE DADOS
# ============================================
class DatabaseManager:
    def __init__(self, config):
        self.config = config
        self.connection = None
        self._conectar()

    def _conectar(self):
        for tentativa in range(1, 6):
            try:
                if self.connection:
                    try: self.connection.close()
                    except: pass
                self.connection = mysql.connector.connect(**self.config)
                print("✅ Conectado ao banco de dados")
                return True
            except Error as e:
                print(f"❌ Tentativa {tentativa}/5 falhou: {e}")
                if tentativa == 5:
                    return False
                time.sleep(5)

    def executar(self, funcao, *args, **kwargs):
        for tentativa in range(3):
            try:
                if not self.connection or not self.connection.is_connected():
                    print("🔄 Reconectando ao banco...")
                    self._conectar()
                return funcao(self.connection, *args, **kwargs)
            except (Error, mysql.connector.errors.OperationalError) as e:
                print(f"⚠️ Erro de conexão (tentativa {tentativa + 1}/3): {e}")
                if tentativa < 2:
                    time.sleep(10)
                    self._conectar()
                else:
                    raise

    def fechar(self):
        if self.connection:
            try: self.connection.close()
            except: pass
            print("🔌 Conexão fechada")

# ============================================
# LEITURA DO EXCEL (COM FIX AUTOMÁTICO)
# ============================================
def ler_excel(caminho_arquivo):
    print(f"📖 Lendo arquivo: {caminho_arquivo}")

    if not os.path.exists(caminho_arquivo):
        raise FileNotFoundError(f"Arquivo não encontrado: {caminho_arquivo}")

    # Aplica o fix de estilos e lê normalmente
    try:
        print("  🔧 Corrigindo estilos do arquivo...")
        caminho_fixado = fix_xlsx_styles(caminho_arquivo)
        df = pd.read_excel(caminho_fixado)
        print(f"  ✅ Sucesso! {len(df)} linhas encontradas")
        print(f"  📋 Colunas: {list(df.columns)}")
        return df
    except Exception as e:
        print(f"  ❌ Falha com fix de estilos: {e}")

    # Fallback: tenta ler como CSV
    for enc in ['utf-8', 'latin-1', 'cp1252']:
        try:
            print(f"  Tentando como CSV (encoding={enc})...")
            df = pd.read_csv(caminho_arquivo, encoding=enc, sep=None, engine='python')
            print(f"  ✅ Sucesso! {len(df)} linhas encontradas")
            return df
        except Exception as e:
            print(f"  ❌ Falha: {e}")

    raise Exception(
        "Não foi possível ler o arquivo.\n"
        "DICA: Abra no Excel e salve como 'Pasta de Trabalho do Excel (*.xlsx)' novamente."
    )

# ============================================
# FUNÇÕES DE NEGÓCIO
# ============================================
def limpar_telefone(telefone):
    if pd.isna(telefone) or not telefone:
        return None
    t = re.sub(r'\D', '', str(telefone).strip())
    return t if t else None

def identificar_colunas(df):
    mapeamento = {
        'gestor': None,
        'nome_completo': None,
        'email': None,
        'celular': None,
        'apelido': None
    }
    for col in df.columns:
        cl = str(col).lower()
        if any(p in cl for p in ['gestor', 'gerente', 'admin', 'líder']):
            mapeamento['gestor'] = col
        if any(p in cl for p in ['nome completo', 'nomecompleto', 'nome', 'fullname']):
            if 'apelido' not in cl and 'nick' not in cl:
                mapeamento['nome_completo'] = col
        if any(p in cl for p in ['email', 'e-mail', 'mail']):
            mapeamento['email'] = col
        if any(p in cl for p in ['celular', 'cel', 'telefone', 'phone', 'fone']):
            mapeamento['celular'] = col
        if any(p in cl for p in ['apelido', 'nick', 'nickname', 'username', 'usuário', 'usuario']):
            mapeamento['apelido'] = col
    return mapeamento

def verificar_username_existente(connection, username, empresa_id):
    cursor = connection.cursor()
    cursor.execute(
        "SELECT usuarioId FROM usuariosClientes WHERE username = %s AND empresaId = %s",
        (username, empresa_id)
    )
    result = cursor.fetchone()
    cursor.close()
    return result

def inserir_ou_atualizar_profissional(connection, dados):
    cursor = connection.cursor()
    try:
        cursor.execute(
            "SELECT usuarioId FROM usuariosClientes WHERE username = %s AND empresaId = %s",
            (dados['username'], dados['empresa_id'])
        )
        existente = cursor.fetchone()

        if existente:
            usuario_id = existente[0]
            cursor.execute("""
                UPDATE usuariosClientes SET
                    email            = %s,
                    telefone         = %s,
                    bolAdministrador = %s
                WHERE usuarioId = %s AND empresaId = %s
            """, (dados['email'], dados['telefone'], dados['is_gestor'], usuario_id, dados['empresa_id']))
            connection.commit()
            return {'acao': 'atualizado', 'id': usuario_id}
        else:
            cursor.execute("""
                INSERT INTO usuariosClientes
                    (username, password, email, bolAdministrador, empresaId, telefone)
                VALUES (%s, %s, %s, %s, %s, %s)
            """, (
                dados['username'], dados['senha_hash'], dados['email'],
                dados['is_gestor'], dados['empresa_id'], dados['telefone']
            ))
            connection.commit()
            return {'acao': 'inserido', 'id': cursor.lastrowid}
    except mysql.connector.Error as e:
        connection.rollback()
        raise
    finally:
        cursor.close()

# ============================================
# PROCESSAMENTO POR LOTE
# ============================================
def processar_lote(df, inicio, fim, db_manager, checkpoint, mapeamento):
    stats = {'inseridos': 0, 'atualizados': 0, 'ignorados': 0}

    for idx in range(inicio, min(fim, len(df))):
        row = df.iloc[idx]
        try:
            gestor_val    = row.get(mapeamento['gestor'])    if mapeamento['gestor']    else None
            nome_completo = str(row.get(mapeamento['nome_completo'], '') or '').strip() if mapeamento['nome_completo'] else ''
            email         = str(row.get(mapeamento['email'], '')         or '').strip().lower() if mapeamento['email'] else ''
            celular       = row.get(mapeamento['celular'])   if mapeamento['celular']   else None
            apelido       = str(row.get(mapeamento['apelido'], '')       or '').strip() if mapeamento['apelido'] else ''

            # Fallback: usa primeiro nome como apelido
            if not apelido and nome_completo:
                apelido = nome_completo.split()[0]

            if not nome_completo:
                nome_completo = "Profissional sem nome"

            if not apelido:
                checkpoint.log(f"❌ Índice {idx}: Apelido não identificado — ignorado")
                checkpoint.adicionar_erro({'indice': idx, 'erro': 'Apelido vazio', 'dados': str(row.to_dict())[:200]})
                stats['ignorados'] += 1
                continue

            if not email or '@' not in email:
                email = f"{apelido.lower().replace(' ', '.')}@temp.com"
                checkpoint.log(f"⚠️ Índice {idx}: Email ausente, usando {email}")

            is_gestor = 0
            if gestor_val is not None:
                if str(gestor_val).strip().upper() in ['SIM', 'S', 'YES', '1', 'TRUE', 'GESTOR']:
                    is_gestor = 1

            telefone_limpo = limpar_telefone(celular)
            senha_hash     = hash_password(SENHA_PADRAO)

            dados = {
                'username':   apelido,
                'email':      email,
                'telefone':   telefone_limpo,
                'is_gestor':  is_gestor,
                'empresa_id': EMPRESA_ID,
                'senha_hash': senha_hash
            }

            resultado = db_manager.executar(inserir_ou_atualizar_profissional, dados)

            if resultado['acao'] == 'inserido':
                stats['inseridos'] += 1
                checkpoint.log(f"✅ [{idx}] NOVO     — {nome_completo} (apelido: {apelido}, ID: {resultado['id']})")
            else:
                stats['atualizados'] += 1
                checkpoint.log(f"🔄 [{idx}] UPDATE   — {nome_completo} (apelido: {apelido}, ID: {resultado['id']})")

            checkpoint.salvar(idx + 1, stats, apelido)

        except Exception as e:
            erro_msg = str(e)[:300]
            checkpoint.log(f"❌ Erro no índice {idx}: {erro_msg}")
            checkpoint.adicionar_erro({'indice': idx, 'dados': str(row.to_dict())[:200], 'erro': erro_msg})
            checkpoint.salvar(idx, stats)
            if 'connection' in erro_msg.lower():
                time.sleep(5)

    return stats

# ============================================
# RELATÓRIO FINAL EM PDF
# ============================================
def gerar_relatorio_final(checkpoint):
    doc = SimpleDocTemplate(RELATORIO_ERROS, pagesize=landscape(A4))
    elementos = []
    styles = getSampleStyleSheet()

    titulo_style = ParagraphStyle('Titulo', parent=styles['Heading1'], alignment=1, fontSize=18, spaceAfter=20)
    elementos.append(Paragraph("Relatório Final — Migração de Profissionais", titulo_style))
    elementos.append(Spacer(1, 0.2 * inch))
    elementos.append(Paragraph(f"Gerado em: {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles['Normal']))
    elementos.append(Spacer(1, 0.3 * inch))

    stats = [
        ["Métrica", "Valor"],
        ["Início",          checkpoint.checkpoint.get('timestamp_inicio', 'N/A')],
        ["Última atualiz.", checkpoint.checkpoint.get('ultima_atualizacao', 'N/A')],
        ["Último índice",   str(checkpoint.checkpoint.get('ultimo_indice', 0))],
        ["Inseridos",       str(checkpoint.checkpoint.get('total_inseridos', 0))],
        ["Atualizados",     str(checkpoint.checkpoint.get('total_atualizados', 0))],
        ["Ignorados",       str(checkpoint.checkpoint.get('total_ignorados', 0))],
        ["Total de erros",  str(len(checkpoint.checkpoint.get('erros', [])))],
    ]
    t = Table(stats, colWidths=[3*inch, 3*inch])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR',  (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN',      (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME',   (0,0), (-1,0), 'Helvetica-Bold'),
        ('GRID',       (0,0), (-1,-1), 1, colors.black),
    ]))
    elementos.append(t)

    if checkpoint.checkpoint.get('erros'):
        elementos.append(Spacer(1, 0.3 * inch))
        elementos.append(Paragraph("Erros Encontrados", styles['Heading2']))
        dados_erros = [['Índice', 'Dados', 'Erro']]
        for erro in checkpoint.checkpoint['erros'][-50:]:
            dados_erros.append([
                str(erro.get('indice', 'N/A')),
                str(erro.get('dados', ''))[:60],
                str(erro.get('erro', ''))[:60]
            ])
        te = Table(dados_erros, colWidths=[0.5*inch, 3.5*inch, 2.5*inch])
        te.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.grey),
            ('TEXTCOLOR',  (0,0), (-1,0), colors.whitesmoke),
            ('ALIGN',      (0,0), (-1,-1), 'CENTER'),
            ('FONTNAME',   (0,0), (-1,0), 'Helvetica-Bold'),
            ('GRID',       (0,0), (-1,-1), 1, colors.black),
            ('FONTSIZE',   (0,0), (-1,-1), 8),
        ]))
        elementos.append(te)

    doc.build(elementos)
    print(f"📄 Relatório gerado: {RELATORIO_ERROS}")

# ============================================
# MAIN
# ============================================
def main():
    print("=" * 60)
    print("🚀 MIGRAÇÃO DE PROFISSIONAIS — COM FIX DE XLSX")
    print("=" * 60)

    checkpoint = CheckpointManager(CHECKPOINT_FILE)
    signal.signal(signal.SIGINT, lambda s, f: (
        checkpoint.log("⚠️ Interrompido pelo usuário"),
        checkpoint.salvar(checkpoint.checkpoint['ultimo_indice']),
        sys.exit(0)
    ))

    # Lê o Excel com correção automática de estilos
    try:
        df = ler_excel(ARQUIVO_EXCEL)
    except Exception as e:
        print(f"\n❌ Erro fatal ao ler Excel:\n   {e}")
        return

    print("\n🔍 Identificando colunas...")
    mapeamento = identificar_colunas(df)
    print("\n📋 MAPEAMENTO:")
    for campo, coluna in mapeamento.items():
        status = coluna if coluna else "❌ Não encontrado"
        print(f"   {campo:15s}: {status}")

    if not mapeamento['apelido'] and not mapeamento['nome_completo']:
        print("\n❌ ERRO: Não foi possível identificar coluna de apelido ou nome!")
        print(f"   Colunas disponíveis: {list(df.columns)}")
        return

    db_manager = DatabaseManager(DB_CONFIG)

    try:
        inicio         = checkpoint.checkpoint['ultimo_indice']
        total          = len(df)
        print(f"\n📌 Retomando do índice {inicio} | Restantes: {total - inicio}")
        print(f"📌 Senha padrão: {SENHA_PADRAO}")
        print("=" * 60)

        for lote_inicio in range(inicio, total, BATCH_SIZE):
            lote_fim = min(lote_inicio + BATCH_SIZE, total)
            lote_num = lote_inicio // BATCH_SIZE + 1
            total_lotes = (total - 1) // BATCH_SIZE + 1

            print(f"\n📦 Lote {lote_num}/{total_lotes} (índices {lote_inicio}–{lote_fim - 1})")
            stats = processar_lote(df, lote_inicio, lote_fim, db_manager, checkpoint, mapeamento)

            checkpoint.checkpoint['total_inseridos']   += stats['inseridos']
            checkpoint.checkpoint['total_atualizados'] += stats['atualizados']
            checkpoint.checkpoint['total_ignorados']   += stats['ignorados']

            progresso = lote_fim / total * 100
            print(f"📊 {progresso:.1f}% | ✅ {checkpoint.checkpoint['total_inseridos']} inseridos "
                  f"| 🔄 {checkpoint.checkpoint['total_atualizados']} atualizados "
                  f"| ⏭️  {checkpoint.checkpoint['total_ignorados']} ignorados")

            if lote_fim < total:
                time.sleep(2)

        print("\n" + "=" * 60)
        print("🎉 MIGRAÇÃO DE PROFISSIONAIS CONCLUÍDA!")
        print("=" * 60)
        gerar_relatorio_final(checkpoint)

        print(f"\n📊 RESUMO FINAL:")
        print(f"   Total de registros : {total}")
        print(f"   Inseridos          : {checkpoint.checkpoint['total_inseridos']}")
        print(f"   Atualizados        : {checkpoint.checkpoint['total_atualizados']}")
        print(f"   Ignorados          : {checkpoint.checkpoint['total_ignorados']}")
        print(f"   Erros              : {len(checkpoint.checkpoint.get('erros', []))}")
        print(f"   Relatório          : {RELATORIO_ERROS}")
        print(f"   Log                : {LOG_FILE}")

    except Exception as e:
        import traceback
        print(f"❌ Erro fatal: {e}")
        traceback.print_exc()
        checkpoint.salvar(checkpoint.checkpoint['ultimo_indice'])
    finally:
        db_manager.fechar()
        print("\n👋 Processo finalizado!")

if __name__ == '__main__':
    main()