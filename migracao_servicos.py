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

ARQUIVO_EXCEL   = 'servicos.xlsx'         
CHECKPOINT_FILE = 'checkpoint_servicos.json'
LOG_FILE        = 'log_migracao_servicos.txt'
BATCH_SIZE      = 50
EMPRESA_ID      = 5

# ============================================
# FIX: CORRIGE XLSX COM ESTILOS CORROMPIDOS
# ============================================
def fix_xlsx_styles(src_path: str) -> str:
    """
    O arquivo exportado pelo AppBarber contém tags <fill/> vazias no styles.xml
    que causam TypeError nas versões recentes do openpyxl.
    Esta função cria uma cópia corrigida em memória e retorna o caminho dela.
    """
    import io
    dst_path = src_path.replace('.xlsx', '_fixed.xlsx')
    with zipfile.ZipFile(src_path, 'r') as zin, \
         zipfile.ZipFile(dst_path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == 'xl/styles.xml':
                xml = data.decode('utf-8')
                # Substitui <fill/> por um fill válido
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
            'total_inseridos': 0,
            'total_atualizados': 0,
            'total_ignorados': 0,
            'erros': [],
            'timestamp_inicio': datetime.now().isoformat(),
            'ultima_atualizacao': datetime.now().isoformat()
        }

    def salvar(self, indice, stats=None):
        self.checkpoint['ultimo_indice'] = indice
        self.checkpoint['ultima_atualizacao'] = datetime.now().isoformat()
        if stats:
            for k in ('inseridos', 'atualizados', 'ignorados'):
                chk_key = f'total_{k}'
                self.checkpoint[chk_key] = stats.get(k, self.checkpoint[chk_key])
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
def limpar_valor(valor_str) -> str:
    """Normaliza valor monetário para string com ponto decimal."""
    if pd.isna(valor_str) or not str(valor_str).strip():
        return '0.00'
    # Remove espaços, troca vírgula por ponto
    v = str(valor_str).strip().replace(' ', '').replace(',', '.')
    # Remove R$ e outros caracteres não numéricos (exceto ponto e hífen)
    v = re.sub(r'[^\d.\-]', '', v)
    try:
        return f"{float(v):.2f}"
    except ValueError:
        return '0.00'

def limpar_tempo(tempo_val) -> str | None:
    """Garante que o tempo seja string numérica (minutos)."""
    if pd.isna(tempo_val) or not str(tempo_val).strip():
        return None
    t = re.sub(r'\D', '', str(tempo_val))
    return t if t else None


# ============================================
# OPERAÇÕES NO BANCO
# ============================================
def servico_existe(connection, servico: str, empresa_id: int):
    """Verifica se serviço com mesmo nome já existe para a empresa."""
    cursor = connection.cursor()
    cursor.execute(
        "SELECT servicoId FROM servicos WHERE servico = %s AND empresaId = %s",
        (servico, empresa_id)
    )
    result = cursor.fetchone()
    cursor.close()
    return result  # (servicoId,) ou None


def inserir_ou_atualizar_servico(connection, dados: dict) -> dict:
    cursor = connection.cursor()
    try:
        existente = servico_existe(connection, dados['servico'], dados['empresa_id'])

        if existente:
            servico_id = existente[0]
            cursor.execute("""
                UPDATE servicos SET
                    valor           = %s,
                    tempoServico    = %s,
                    valorPromocional = %s,
                    diasPromocao    = %s
                WHERE servicoId = %s AND empresaId = %s
            """, (
                dados['valor'],
                dados['tempo'],
                dados['valor_promocional'],
                dados['dias_promocao'],
                servico_id,
                dados['empresa_id']
            ))
            connection.commit()
            return {'acao': 'atualizado', 'id': servico_id}
        else:
            cursor.execute("""
                INSERT INTO servicos
                    (servico, valor, empresaId, tempoServico, valorPromocional, diasPromocao)
                VALUES (%s, %s, %s, %s, %s, %s)
            """, (
                dados['servico'],
                dados['valor'],
                dados['empresa_id'],
                dados['tempo'],
                dados['valor_promocional'],
                dados['dias_promocao']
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
def processar_lote(df, inicio, fim, db: DatabaseManager, chk: CheckpointManager) -> dict:
    stats = {'inseridos': 0, 'atualizados': 0, 'ignorados': 0}

    # Identifica colunas automaticamente
    col_map = {}
    for col in df.columns:
        cl = str(col).lower()
        if any(p in cl for p in ['descri', 'servic', 'nome']):
            col_map.setdefault('descricao', col)
        if 'valor' in cl and 'promo' not in cl:
            col_map.setdefault('valor', col)
        if 'tempo' in cl or 'durac' in cl or 'duracao' in cl:
            col_map.setdefault('tempo', col)
        if 'promo' in cl and 'valor' in cl:
            col_map.setdefault('valor_promocional', col)
        if 'dia' in cl and 'promo' in cl:
            col_map.setdefault('dias_promocao', col)

    chk.log(f"🗂️  Mapeamento de colunas: {col_map}")

    for idx in range(inicio, min(fim, len(df))):
        row = df.iloc[idx]
        try:
            # Nome do serviço
            descricao = str(row.get(col_map.get('descricao', ''), '') or '').strip()
            if not descricao:
                chk.log(f"⚠️ Índice {idx}: Descrição vazia — ignorado")
                stats['ignorados'] += 1
                chk.salvar(idx + 1, stats)
                continue

            # Ignora linhas de categoria (geralmente todas maiúsculas ou contêm "categoria")
            if re.match(r'^[A-Z\s]+$', descricao) and len(descricao) < 30:
                chk.log(f"⏭️  Índice {idx}: '{descricao}' parece ser cabeçalho/categoria — ignorado")
                stats['ignorados'] += 1
                chk.salvar(idx + 1, stats)
                continue

            valor            = limpar_valor(row.get(col_map.get('valor', ''), 0))
            tempo            = limpar_tempo(row.get(col_map.get('tempo', ''), None))
            valor_promocional = limpar_valor(row.get(col_map.get('valor_promocional', ''), None)) if col_map.get('valor_promocional') else None
            dias_promocao    = limpar_tempo(row.get(col_map.get('dias_promocao', ''), None))  if col_map.get('dias_promocao')  else None

            dados = {
                'servico':           descricao,
                'valor':             valor,
                'tempo':             tempo,
                'valor_promocional': valor_promocional,
                'dias_promocao':     dias_promocao,
                'empresa_id':        EMPRESA_ID
            }

            resultado = db.executar(inserir_ou_atualizar_servico, dados)

            if resultado['acao'] == 'inserido':
                stats['inseridos'] += 1
                chk.log(f"✅ [{idx}] NOVO    — {descricao} | R$ {valor} | {tempo} min (ID {resultado['id']})")
            else:
                stats['atualizados'] += 1
                chk.log(f"🔄 [{idx}] UPDATE  — {descricao} | R$ {valor} | {tempo} min (ID {resultado['id']})")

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
    print("🚀 MIGRAÇÃO DE SERVIÇOS")
    print("=" * 60)

    chk = CheckpointManager(CHECKPOINT_FILE)
    signal.signal(signal.SIGINT, lambda s, f: (chk.salvar(chk.checkpoint['ultimo_indice']), sys.exit(0)))

    # ----- Lê o Excel (com correção automática de estilos) -----
    if not os.path.exists(ARQUIVO_EXCEL):
        print(f"❌ Arquivo não encontrado: {ARQUIVO_EXCEL}")
        return

    try:
        caminho_fixado = fix_xlsx_styles(ARQUIVO_EXCEL)
        df = pd.read_excel(caminho_fixado)
        # Remove colunas totalmente vazias e linhas sem dados relevantes
        df = df.dropna(how='all')
        # Remove colunas auxiliares de UI (ex: "Editar", "Excluir")
        df = df.loc[:, ~df.columns.str.lower().str.contains('unnamed|editar|excluir')]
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

        total_inseridos  = 0
        total_atualizados = 0
        total_ignorados  = 0

        for lote_inicio in range(inicio, total, BATCH_SIZE):
            lote_fim = min(lote_inicio + BATCH_SIZE, total)
            lote_num = lote_inicio // BATCH_SIZE + 1
            total_lotes = (total - 1) // BATCH_SIZE + 1

            print(f"\n📦 Lote {lote_num}/{total_lotes} (índices {lote_inicio}–{lote_fim - 1})")

            stats = processar_lote(df, lote_inicio, lote_fim, db, chk)

            total_inseridos   += stats['inseridos']
            total_atualizados += stats['atualizados']
            total_ignorados   += stats['ignorados']

            progresso = lote_fim / total * 100
            print(f"📊 {progresso:.1f}% | ✅ {total_inseridos} inseridos | 🔄 {total_atualizados} atualizados | ⏭️  {total_ignorados} ignorados")

            if lote_fim < total:
                time.sleep(1)

        print("\n" + "=" * 60)
        print("🎉 MIGRAÇÃO DE SERVIÇOS CONCLUÍDA!")
        print(f"   Inseridos  : {total_inseridos}")
        print(f"   Atualizados: {total_atualizados}")
        print(f"   Ignorados  : {total_ignorados}")
        print(f"   Erros      : {len(chk.checkpoint.get('erros', []))}")
        print(f"   Log        : {LOG_FILE}")
        print("=" * 60)

    except Exception as e:
        import traceback
        print(f"❌ Erro fatal: {e}")
        traceback.print_exc()
        chk.salvar(chk.checkpoint['ultimo_indice'])
    finally:
        db.fechar()


if __name__ == '__main__':
    main()