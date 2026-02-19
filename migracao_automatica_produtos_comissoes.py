import pandas as pd
import mysql.connector
from mysql.connector import Error
import zipfile
import re
import json
import os
import time
import signal
import sys
from datetime import datetime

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

ARQUIVO_EXCEL   = 'estoque.xlsx'              
CHECKPOINT_FILE = 'checkpoint_estoque.json'
LOG_FILE        = 'log_migracao_estoque.txt'
BATCH_SIZE      = 50
EMPRESA_ID      = 5

# ============================================
# FIX: CORRIGE XLSX COM ESTILOS CORROMPIDOS
# ============================================
def fix_xlsx_styles(src_path: str) -> str:
    """
    Corrige o bug de <fill/> vazio exportado pelo AppBarber
    que causa TypeError nas versões recentes do openpyxl.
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
            'total_produtos_inseridos': 0,
            'total_produtos_atualizados': 0,
            'total_ignorados': 0,
            'total_repasses_criados': 0,
            'total_itens_repasse': 0,
            'erros': [],
            'timestamp_inicio': datetime.now().isoformat(),
            'ultima_atualizacao': datetime.now().isoformat()
        }

    def salvar(self, indice, stats=None):
        self.checkpoint['ultimo_indice'] = indice
        self.checkpoint['ultima_atualizacao'] = datetime.now().isoformat()
        if stats:
            for k, v in stats.items():
                self.checkpoint[k] = v
        with open(self.arquivo, 'w', encoding='utf-8') as f:
            json.dump(self.checkpoint, f, indent=2, ensure_ascii=False)

    def adicionar_erro(self, erro):
        self.checkpoint['erros'].append(erro)
        if len(self.checkpoint['erros']) > 100:
            self.checkpoint['erros'] = self.checkpoint['erros'][-100:]

    def log(self, msg):
        linha = f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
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
                print(f"❌ Tentativa {tentativa}/5: {e}")
                if tentativa == 5:
                    raise
                time.sleep(5)

    def executar(self, funcao, *args, **kwargs):
        for tentativa in range(3):
            try:
                if not self.connection or not self.connection.is_connected():
                    self._conectar()
                return funcao(self.connection, *args, **kwargs)
            except (Error, mysql.connector.errors.OperationalError) as e:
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
# HELPERS DE DADO
# ============================================
def limpar_decimal(valor) -> float:
    """Converte strings como '35,00' ou '13.00%' para float."""
    if pd.isna(valor) or str(valor).strip() in ('', '-', 'nan'):
        return 0.0
    v = str(valor).strip()
    v = v.replace('%', '').replace('R$', '').replace(' ', '')
    v = v.replace(',', '.')
    try:
        return round(float(v), 2)
    except ValueError:
        return 0.0

def limpar_nome(nome) -> str:
    """Remove espaços extras e normaliza o nome."""
    if pd.isna(nome):
        return ''
    return ' '.join(str(nome).strip().split())

# ============================================
# OPERAÇÕES NO BANCO — PRODUTOS
# ============================================
def buscar_produto(connection, nome: str, empresa_id: int):
    cursor = connection.cursor()
    cursor.execute(
        "SELECT produtoEstoqueId FROM produtosEstoque WHERE nome = %s AND empresaId = %s",
        (nome, empresa_id)
    )
    result = cursor.fetchone()
    cursor.close()
    return result

def inserir_ou_atualizar_produto(connection, dados: dict) -> dict:
    cursor = connection.cursor()
    try:
        existente = buscar_produto(connection, dados['nome'], dados['empresa_id'])

        if existente:
            produto_id = existente[0]
            cursor.execute("""
                UPDATE produtosEstoque SET
                    categoria               = %s,
                    quantidadeAtual         = %s,
                    precoVenda              = %s,
                    precoVendaProfissional  = %s,
                    fornecedor              = %s
                WHERE produtoEstoqueId = %s AND empresaId = %s
            """, (
                dados['categoria'],
                dados['quantidade'],
                dados['preco_venda'],
                dados['preco_profissional'],
                dados['fornecedor'],
                produto_id,
                dados['empresa_id']
            ))
            connection.commit()
            return {'acao': 'atualizado', 'id': produto_id}
        else:
            cursor.execute("""
                INSERT INTO produtosEstoque
                    (empresaId, nome, categoria, quantidadeAtual, quantidadeMinima,
                     precoCompra, precoVenda, precoVendaProfissional, fornecedor)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
            """, (
                dados['empresa_id'],
                dados['nome'],
                dados['categoria'],
                dados['quantidade'],
                0.00,           # quantidadeMinima — não vem no Excel
                0.00,           # precoCompra — não vem no Excel
                dados['preco_venda'],
                dados['preco_profissional'],
                dados['fornecedor']
            ))
            connection.commit()
            return {'acao': 'inserido', 'id': cursor.lastrowid}
    except mysql.connector.Error as e:
        connection.rollback()
        raise
    finally:
        cursor.close()

# ============================================
# OPERAÇÕES NO BANCO — REPASSE
# ============================================
def buscar_ou_criar_repasse(connection, porcentagem: float, empresa_id: int) -> int:
    """
    Retorna o ID de uma configuração de repasse com aquela porcentagem.
    Cria se não existir.
    """
    cursor = connection.cursor()
    try:
        cursor.execute(
            "SELECT configuracaoRepasseVendasId FROM configuracaoRepasseVendas "
            "WHERE porcentagem = %s AND empresaId = %s",
            (porcentagem, empresa_id)
        )
        existente = cursor.fetchone()
        if existente:
            return existente[0]

        descricao = f"Comissão {porcentagem}%"
        cursor.execute(
            "INSERT INTO configuracaoRepasseVendas (descricao, porcentagem, empresaId) "
            "VALUES (%s, %s, %s)",
            (descricao, porcentagem, empresa_id)
        )
        connection.commit()
        return cursor.lastrowid
    finally:
        cursor.close()

def vincular_produto_repasse(connection, produto_id: int, repasse_id: int):
    """
    Cria o vínculo produto ↔ configuração de repasse.
    Ignora silenciosamente se o vínculo já existir.
    """
    cursor = connection.cursor()
    try:
        cursor.execute(
            "SELECT configuracaoRepasseVendaItemId FROM configuracaoRepasseVendasItem "
            "WHERE produtoId = %s AND configuracaoRepasseVendasId = %s",
            (produto_id, repasse_id)
        )
        if cursor.fetchone():
            return False  # já existe

        cursor.execute(
            "INSERT INTO configuracaoRepasseVendasItem (produtoId, configuracaoRepasseVendasId) "
            "VALUES (%s, %s)",
            (produto_id, repasse_id)
        )
        connection.commit()
        return True
    finally:
        cursor.close()

# ============================================
# PROCESSAMENTO POR LOTE
# ============================================
def processar_lote(df, inicio, fim, db: DatabaseManager, chk: CheckpointManager) -> dict:
    stats = {
        'total_produtos_inseridos':  chk.checkpoint['total_produtos_inseridos'],
        'total_produtos_atualizados': chk.checkpoint['total_produtos_atualizados'],
        'total_ignorados':           chk.checkpoint['total_ignorados'],
        'total_repasses_criados':    chk.checkpoint['total_repasses_criados'],
        'total_itens_repasse':       chk.checkpoint['total_itens_repasse'],
    }

    # Mapeamento de colunas (identifica automaticamente)
    col = {}
    for c in df.columns:
        cl = str(c).lower()
        if any(p in cl for p in ['descri', 'nome', 'produto']):
            col.setdefault('nome', c)
        if 'categor' in cl:
            col.setdefault('categoria', c)
        if 'marca' in cl or 'fornec' in cl:
            col.setdefault('fornecedor', c)
        if 'qtde' in cl or 'quant' in cl or 'estoque' in cl:
            col.setdefault('quantidade', c)
        if 'valor' in cl and 'profis' not in cl:
            col.setdefault('preco_venda', c)
        if 'comiss' in cl or 'porcentagem' in cl or '%' in cl:
            col.setdefault('comissao', c)
        if 'profis' in cl:
            col.setdefault('preco_profissional', c)

    chk.log(f"🗂️  Mapeamento: {col}")

    for idx in range(inicio, min(fim, len(df))):
        row = df.iloc[idx]
        try:
            nome = limpar_nome(row.get(col.get('nome', ''), ''))
            if not nome:
                chk.log(f"⚠️  [{idx}] Nome vazio — ignorado")
                stats['total_ignorados'] += 1
                chk.salvar(idx + 1, stats)
                continue

            categoria          = limpar_nome(row.get(col.get('categoria', ''), '')) or 'Geral'
            fornecedor         = limpar_nome(row.get(col.get('fornecedor', ''), '')) or None
            quantidade         = limpar_decimal(row.get(col.get('quantidade', ''), 0))
            preco_venda        = limpar_decimal(row.get(col.get('preco_venda', ''), 0))
            comissao_pct       = limpar_decimal(row.get(col.get('comissao', ''), 0))
            preco_profissional = limpar_decimal(row.get(col.get('preco_profissional', ''), 0))

            dados_produto = {
                'empresa_id':         EMPRESA_ID,
                'nome':               nome,
                'categoria':          categoria,
                'quantidade':         quantidade,
                'preco_venda':        preco_venda,
                'preco_profissional': preco_profissional,
                'fornecedor':         fornecedor,
            }

            # 1) Insere ou atualiza o produto
            resultado = db.executar(inserir_ou_atualizar_produto, dados_produto)
            produto_id = resultado['id']

            if resultado['acao'] == 'inserido':
                stats['total_produtos_inseridos'] += 1
                chk.log(f"✅ [{idx}] NOVO produto — {nome} | R$ {preco_venda} | Qtde: {quantidade} (ID {produto_id})")
            else:
                stats['total_produtos_atualizados'] += 1
                chk.log(f"🔄 [{idx}] UPDATE produto — {nome} (ID {produto_id})")

            # 2) Cria/busca configuração de repasse para essa comissão
            if comissao_pct > 0:
                repasse_id = db.executar(buscar_ou_criar_repasse, comissao_pct, EMPRESA_ID)

                # Verifica se é novo repasse (acabou de ser criado nesta sessão)
                # Loga criação de novo repasse apenas quando necessário
                chk.log(f"   💰 Repasse {comissao_pct}% (ID {repasse_id}) → produto {produto_id}")

                # 3) Vincula produto ao repasse
                vinculado = db.executar(vincular_produto_repasse, produto_id, repasse_id)
                if vinculado:
                    stats['total_itens_repasse'] += 1
                    chk.log(f"   🔗 Vínculo produto ↔ repasse criado")

            chk.salvar(idx + 1, stats)

        except Exception as e:
            erro_msg = str(e)[:300]
            chk.log(f"❌ Erro no índice {idx}: {erro_msg}")
            chk.adicionar_erro({'indice': idx, 'dados': str(row.to_dict())[:200], 'erro': erro_msg})
            chk.salvar(idx, stats)
            if 'connection' in erro_msg.lower():
                time.sleep(5)

    return stats

# ============================================
# MAIN
# ============================================
def main():
    print("=" * 60)
    print("🚀 MIGRAÇÃO DE ESTOQUE (PRODUTOS + REPASSE)")
    print("=" * 60)

    chk = CheckpointManager(CHECKPOINT_FILE)
    signal.signal(signal.SIGINT, lambda s, f: (
        chk.log("⚠️ Interrompido pelo usuário"),
        chk.salvar(chk.checkpoint['ultimo_indice']),
        sys.exit(0)
    ))

    # Lê o Excel com correção automática de estilos
    if not os.path.exists(ARQUIVO_EXCEL):
        print(f"❌ Arquivo não encontrado: {ARQUIVO_EXCEL}")
        print("   Renomeie seu arquivo para 'estoque.xlsx' ou ajuste ARQUIVO_EXCEL no topo do script.")
        return

    try:
        print("🔧 Corrigindo estilos do arquivo...")
        caminho_fixado = fix_xlsx_styles(ARQUIVO_EXCEL)
        df = pd.read_excel(caminho_fixado)
        # Remove colunas auxiliares de UI e linhas completamente vazias
        df = df.dropna(how='all')
        df = df.loc[:, ~df.columns.str.lower().str.contains('unnamed|editar|excluir|ação|acao')]
        print(f"📊 Registros carregados: {len(df)}")
        print(f"📋 Colunas: {list(df.columns)}")
    except Exception as e:
        print(f"❌ Erro ao ler Excel: {e}")
        return

    db = DatabaseManager(DB_CONFIG)

    try:
        inicio = chk.checkpoint['ultimo_indice']
        total  = len(df)
        print(f"\n📌 Retomando do índice {inicio} | Restantes: {total - inicio}")
        print("=" * 60)

        for lote_inicio in range(inicio, total, BATCH_SIZE):
            lote_fim = min(lote_inicio + BATCH_SIZE, total)
            lote_num = lote_inicio // BATCH_SIZE + 1
            total_lotes = (total - 1) // BATCH_SIZE + 1

            print(f"\n📦 Lote {lote_num}/{total_lotes} (índices {lote_inicio}–{lote_fim - 1})")
            stats = processar_lote(df, lote_inicio, lote_fim, db, chk)

            progresso = lote_fim / total * 100
            print(f"📊 {progresso:.1f}% concluído")
            print(f"   ✅ Produtos inseridos  : {stats['total_produtos_inseridos']}")
            print(f"   🔄 Produtos atualizados: {stats['total_produtos_atualizados']}")
            print(f"   ⏭️  Ignorados           : {stats['total_ignorados']}")
            print(f"   💰 Itens de repasse    : {stats['total_itens_repasse']}")

            if lote_fim < total:
                time.sleep(1)

        print("\n" + "=" * 60)
        print("🎉 MIGRAÇÃO DE ESTOQUE CONCLUÍDA!")
        chk_final = chk.checkpoint
        print(f"   Produtos inseridos  : {chk_final['total_produtos_inseridos']}")
        print(f"   Produtos atualizados: {chk_final['total_produtos_atualizados']}")
        print(f"   Ignorados           : {chk_final['total_ignorados']}")
        print(f"   Itens de repasse    : {chk_final['total_itens_repasse']}")
        print(f"   Erros               : {len(chk_final.get('erros', []))}")
        print(f"   Log                 : {LOG_FILE}")
        print("=" * 60)

    except Exception as e:
        import traceback
        print(f"❌ Erro fatal: {e}")
        traceback.print_exc()
        chk.salvar(chk.checkpoint['ultimo_indice'])
    finally:
        db.fechar()
        print("\n👋 Processo finalizado!")

if __name__ == '__main__':
    main()