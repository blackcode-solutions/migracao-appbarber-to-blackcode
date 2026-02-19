import pandas as pd
import mysql.connector
from mysql.connector import Error
import re
from datetime import datetime
import os
import json
import time
import signal
import sys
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
    'user': 'SEU_USUARIO',      # ALTERE AQUI
    'password': 'SUA_SENHA',     # ALTERE AQUI
    'database': 'SEU_BANCO',     # ALTERE AQUI
    'charset': 'utf8mb4',
    'connection_timeout': 600,   # Aumenta timeout para 10 minutos
    'pool_size': 1,
    'autocommit': False,
    'use_pure': True
}

ARQUIVO_EXCEL = 'clientes_17022026053408.xlsx'
CHECKPOINT_FILE = 'checkpoint_migracao.json'
LOG_FILE = 'log_migracao.txt'
RELATORIO_ERROS = 'relatorio_erros_migracao.pdf'
BATCH_SIZE = 50  # Processa em lotes para evitar timeout

# ============================================
# CLASSE DE CHECKPOINT AUTOMÁTICO
# ============================================
class CheckpointManager:
    def __init__(self, arquivo):
        self.arquivo = arquivo
        self.checkpoint = self.carregar()
        
    def carregar(self):
        """Carrega checkpoint do arquivo"""
        if os.path.exists(self.arquivo):
            try:
                with open(self.arquivo, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    print(f"📌 Checkpoint carregado: índice {data.get('ultimo_indice', 0)}")
                    return data
            except:
                print("⚠️ Arquivo de checkpoint corrompido, criando novo")
                return self.novo()
        else:
            print("📌 Nenhum checkpoint encontrado, começando do início")
            return self.novo()
    
    def novo(self):
        """Cria novo checkpoint vazio"""
        return {
            'ultimo_indice': 0,
            'total_inseridos': 0,
            'total_ignorados': 0,
            'total_sem_telefone': 0,
            'erros': [],
            'telefones_processados': [],
            'timestamp_inicio': datetime.now().isoformat(),
            'ultima_atualizacao': datetime.now().isoformat()
        }
    
    def salvar(self, indice, stats=None, telefone=None):
        """Salva checkpoint automaticamente"""
        self.checkpoint['ultimo_indice'] = indice
        self.checkpoint['ultima_atualizacao'] = datetime.now().isoformat()
        
        if stats:
            self.checkpoint['total_inseridos'] = stats.get('inseridos', self.checkpoint['total_inseridos'])
            self.checkpoint['total_ignorados'] = stats.get('ignorados', self.checkpoint['total_ignorados'])
            self.checkpoint['total_sem_telefone'] = stats.get('sem_telefone', self.checkpoint['total_sem_telefone'])
        
        if telefone and telefone not in self.checkpoint['telefones_processados']:
            self.checkpoint['telefones_processados'].append(telefone)
            # Mantém apenas os últimos 1000 para não crescer muito
            if len(self.checkpoint['telefones_processados']) > 1000:
                self.checkpoint['telefones_processados'] = self.checkpoint['telefones_processados'][-1000:]
        
        # Salva no arquivo
        with open(self.arquivo, 'w', encoding='utf-8') as f:
            json.dump(self.checkpoint, f, indent=2, ensure_ascii=False)
        
        # Também salva em log simples
        self.log(f"Checkpoint salvo: índice {indice}")
    
    def adicionar_erro(self, erro):
        """Adiciona erro à lista"""
        self.checkpoint['erros'].append(erro)
        # Mantém apenas os últimos 100 erros
        if len(self.checkpoint['erros']) > 100:
            self.checkpoint['erros'] = self.checkpoint['erros'][-100:]
    
    def log(self, mensagem):
        """Escreve no arquivo de log"""
        with open(LOG_FILE, 'a', encoding='utf-8') as f:
            f.write(f"[{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}] {mensagem}\n")
        print(mensagem)

# ============================================
# GERENCIADOR DE CONEXÃO COM RECONEXÃO
# ============================================
class DatabaseManager:
    def __init__(self, config):
        self.config = config
        self.connection = None
        self.conectar()
    
    def conectar(self):
        """Estabelece conexão com o banco"""
        tentativas = 0
        max_tentativas = 5
        
        while tentativas < max_tentativas:
            try:
                if self.connection:
                    try:
                        self.connection.close()
                    except:
                        pass
                
                self.connection = mysql.connector.connect(**self.config)
                print("✅ Conectado ao banco de dados")
                return True
                
            except Error as e:
                tentativas += 1
                print(f"❌ Tentativa {tentativas}/{max_tentativas} falhou: {e}")
                if tentativas == max_tentativas:
                    print("❌ Não foi possível conectar após várias tentativas")
                    return False
                time.sleep(5)  # Espera 5 segundos antes de tentar novamente
    
    def executar(self, funcao, *args, **kwargs):
        """Executa uma função com reconexão automática em caso de erro"""
        max_tentativas = 3
        
        for tentativa in range(max_tentativas):
            try:
                if not self.connection or not self.connection.is_connected():
                    print("🔄 Reconectando ao banco...")
                    self.conectar()
                
                return funcao(self.connection, *args, **kwargs)
                
            except (Error, mysql.connector.errors.OperationalError) as e:
                print(f"⚠️ Erro de conexão (tentativa {tentativa + 1}/{max_tentativas}): {e}")
                
                if tentativa < max_tentativas - 1:
                    time.sleep(10)  # Espera 10 segundos antes de tentar novamente
                    self.conectar()
                else:
                    raise e
    
    def fechar(self):
        """Fecha a conexão"""
        if self.connection:
            try:
                self.connection.close()
                print("🔌 Conexão fechada")
            except:
                pass

# ============================================
# FUNÇÕES DE NEGÓCIO
# ============================================
def limpar_telefone(telefone):
    """Limpa o número de telefone removendo todos os caracteres não numéricos"""
    if pd.isna(telefone) or not telefone:
        return None
    
    telefone_str = str(telefone).strip()
    telefone_limpo = re.sub(r'\D', '', telefone_str)
    
    if len(telefone_limpo) >= 10 and len(telefone_limpo) <= 11:
        return telefone_limpo
    else:
        return None

def extrair_data_nascimento(nascimento):
    """Extrai e formata a data de nascimento"""
    if pd.isna(nascimento) or not nascimento:
        return None
    
    nascimento_str = str(nascimento).strip()
    
    formatos = ['%d/%m/%Y', '%d/%m/%y', '%Y-%m-%d']
    
    for formato in formatos:
        try:
            data = datetime.strptime(nascimento_str, formato)
            return data.strftime('%d/%m/%Y')
        except ValueError:
            continue
    
    return None

def verificar_telefone_existente(connection, telefone):
    """Verifica se um telefone já existe no banco"""
    cursor = connection.cursor()
    query = "SELECT clienteId, cliente FROM clientesEmpresas WHERE telefone = %s AND empresaId = 5"
    cursor.execute(query, (telefone,))
    result = cursor.fetchone()
    cursor.close()
    return result

def inserir_cliente(connection, cliente_data):
    """Insere um novo cliente no banco de dados"""
    cursor = connection.cursor()
    query = """
    INSERT INTO clientesEmpresas 
    (cliente, telefone, empresaId, dataAniversario, bolClienteMalIntencionado, bolMigrado) 
    VALUES (%s, %s, %s, %s, %s, %s)
    """
    cursor.execute(query, cliente_data)
    connection.commit()
    cliente_id = cursor.lastrowid
    cursor.close()
    return cliente_id

def processar_lote(df, inicio, fim, db_manager, checkpoint):
    """Processa um lote de registros"""
    stats = {'inseridos': 0, 'ignorados': 0, 'sem_telefone': 0}
    
    for idx in range(inicio, min(fim, len(df))):
        row = df.iloc[idx]
        
        try:
            nome = row.get('Nome', '')
            if pd.isna(nome) or not nome:
                nome = 'Cliente sem nome'
            
            # Limpar telefones
            telefone_limpo = limpar_telefone(row.get('Celular'))
            if not telefone_limpo:
                telefone_limpo = limpar_telefone(row.get('Telefone'))
            
            if not telefone_limpo:
                checkpoint.log(f"⚠️ Índice {idx}: Sem telefone válido")
                stats['sem_telefone'] += 1
                continue
            
            telefone_original = str(row.get('Celular') if not pd.isna(row.get('Celular')) else row.get('Telefone'))
            nascimento = extrair_data_nascimento(row.get('Nascimento'))
            
            # Verificar se já existe
            existente = db_manager.executar(verificar_telefone_existente, telefone_limpo)
            
            if existente:
                checkpoint.log(f"⚠️ Índice {idx}: Telefone {telefone_limpo} já existe para {existente[1]}")
                stats['ignorados'] += 1
            else:
                # Inserir novo cliente
                cliente_data = (
                    str(nome).strip()[:550],
                    telefone_limpo,
                    5,
                    nascimento,
                    'N',
                    'S'
                )
                
                cliente_id = db_manager.executar(inserir_cliente, cliente_data)
                
                if cliente_id:
                    stats['inseridos'] += 1
                    checkpoint.log(f"✅ Índice {idx}: {nome} - Tel: {telefone_limpo} (ID: {cliente_id})")
                else:
                    stats['ignorados'] += 1
                    erro = f"Falha na inserção de {nome}"
                    checkpoint.log(f"❌ Índice {idx}: {erro}")
                    checkpoint.adicionar_erro({
                        'indice': idx,
                        'nome': nome,
                        'telefone': telefone_limpo,
                        'erro': erro
                    })
            
            # Salva checkpoint a cada registro
            checkpoint.salvar(idx + 1, stats, telefone_limpo)
            
        except Exception as e:
            erro_msg = str(e)[:200]
            checkpoint.log(f"❌ Erro no índice {idx}: {erro_msg}")
            checkpoint.adicionar_erro({
                'indice': idx,
                'nome': row.get('Nome', 'N/A'),
                'telefone': str(row.get('Celular', 'N/A')),
                'erro': erro_msg
            })
            checkpoint.salvar(idx, stats)
            
            # Se for erro de conexão, tenta reconectar
            if "connection" in erro_msg.lower():
                checkpoint.log("🔄 Tentando reconectar...")
                time.sleep(5)
    
    return stats

def gerar_relatorio_final(checkpoint):
    """Gera relatório final em PDF"""
    doc = SimpleDocTemplate(RELATORIO_ERROS, pagesize=landscape(A4))
    elementos = []
    
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    styles = getSampleStyleSheet()
    
    titulo_style = ParagraphStyle(
        'Titulo',
        parent=styles['Heading1'],
        alignment=1,  # CENTER
        fontSize=18,
        spaceAfter=20
    )
    
    # Título
    elementos.append(Paragraph("Relatório Final da Migração de Clientes", titulo_style))
    elementos.append(Spacer(1, 0.2 * inch))
    
    # Data
    data_atual = datetime.now().strftime("%d/%m/%Y %H:%M")
    elementos.append(Paragraph(f"Data de geração: {data_atual}", styles['Normal']))
    elementos.append(Spacer(1, 0.3 * inch))
    
    # Estatísticas
    stats = [
        ["Métrica", "Valor"],
        ["Início da migração", checkpoint.checkpoint.get('timestamp_inicio', 'N/A')],
        ["Última atualização", checkpoint.checkpoint.get('ultima_atualizacao', 'N/A')],
        ["Último índice processado", str(checkpoint.checkpoint.get('ultimo_indice', 0))],
        ["Total inseridos", str(checkpoint.checkpoint.get('total_inseridos', 0))],
        ["Total ignorados", str(checkpoint.checkpoint.get('total_ignorados', 0))],
        ["Sem telefone válido", str(checkpoint.checkpoint.get('total_sem_telefone', 0))],
        ["Total de erros", str(len(checkpoint.checkpoint.get('erros', [])))]
    ]
    
    tabela_stats = Table(stats, colWidths=[3*inch, 3*inch])
    tabela_stats.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
    ]))
    
    elementos.append(tabela_stats)
    elementos.append(Spacer(1, 0.3 * inch))
    
    # Erros
    if checkpoint.checkpoint.get('erros'):
        elementos.append(Paragraph("Erros Encontrados", styles['Heading2']))
        elementos.append(Spacer(1, 0.1 * inch))
        
        dados_erros = [['Índice', 'Nome', 'Telefone', 'Erro']]
        for erro in checkpoint.checkpoint['erros'][-50:]:  # Últimos 50 erros
            dados_erros.append([
                str(erro.get('indice', 'N/A')),
                erro.get('nome', 'N/A')[:40],
                erro.get('telefone', 'N/A'),
                erro.get('erro', 'N/A')[:80]
            ])
        
        tabela_erros = Table(dados_erros, colWidths=[0.5*inch, 2.5*inch, 1.5*inch, 2.5*inch])
        tabela_erros.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
        ]))
        
        elementos.append(tabela_erros)
    
    # Construir PDF
    doc.build(elementos)
    print(f"📄 Relatório final gerado: {RELATORIO_ERROS}")

# ============================================
# HANDLER PARA INTERRUPÇÃO MANUAL
# ============================================
def signal_handler(sig, frame, checkpoint):
    """Handler para Ctrl+C"""
    print("\n⚠️ Interrupção manual detectada!")
    checkpoint.log("⚠️ Processo interrompido pelo usuário")
    checkpoint.salvar(checkpoint.checkpoint['ultimo_indice'])
    print(f"📌 Checkpoint salvo no índice {checkpoint.checkpoint['ultimo_indice']}")
    print("👋 Você pode retomar depois executando o script novamente")
    sys.exit(0)

# ============================================
# FUNÇÃO PRINCIPAL
# ============================================
def main():
    print("=" * 60)
    print("🚀 MIGRAÇÃO DE CLIENTES COM CHECKPOINT AUTOMÁTICO")
    print("=" * 60)
    
    # Inicializa checkpoint
    checkpoint = CheckpointManager(CHECKPOINT_FILE)
    
    # Registra handler para interrupção
    signal.signal(signal.SIGINT, lambda sig, frame: signal_handler(sig, frame, checkpoint))
    
    # Carrega Excel
    try:
        df = pd.read_excel(ARQUIVO_EXCEL, sheet_name='Clientes')
        print(f"📊 Arquivo carregado: {len(df)} registros")
    except Exception as e:
        print(f"❌ Erro ao ler Excel: {e}")
        return
    
    # Inicializa banco
    db_manager = DatabaseManager(DB_CONFIG)
    
    try:
        inicio_indice = checkpoint.checkpoint['ultimo_indice']
        total_registros = len(df)
        
        print(f"📌 Retomando do índice {inicio_indice}")
        print(f"📌 Registros restantes: {total_registros - inicio_indice}")
        print("=" * 60)
        
        # Processa em lotes
        for lote_inicio in range(inicio_indice, total_registros, BATCH_SIZE):
            lote_fim = min(lote_inicio + BATCH_SIZE, total_registros)
            
            print(f"\n📦 Processando lote {lote_inicio//BATCH_SIZE + 1}/{(total_registros-1)//BATCH_SIZE + 1}")
            print(f"   Índices {lote_inicio} a {lote_fim-1}")
            
            stats = processar_lote(df, lote_inicio, lote_fim, db_manager, checkpoint)
            
            # Atualiza estatísticas
            checkpoint.checkpoint['total_inseridos'] += stats['inseridos']
            checkpoint.checkpoint['total_ignorados'] += stats['ignorados']
            checkpoint.checkpoint['total_sem_telefone'] += stats['sem_telefone']
            
            # Mostra progresso
            progresso = (lote_fim / total_registros) * 100
            print(f"📊 Progresso: {progresso:.1f}% ({lote_fim}/{total_registros})")
            print(f"   Inseridos: {checkpoint.checkpoint['total_inseridos']}")
            print(f"   Ignorados: {checkpoint.checkpoint['total_ignorados']}")
            print(f"   Sem telefone: {checkpoint.checkpoint['total_sem_telefone']}")
            
            # Pequena pausa entre lotes
            if lote_fim < total_registros:
                time.sleep(2)
        
        # Finalizou
        print("\n" + "=" * 60)
        print("🎉 MIGRAÇÃO CONCLUÍDA COM SUCESSO!")
        print("=" * 60)
        
        # Gera relatório final
        gerar_relatorio_final(checkpoint)
        
        # Mostra estatísticas finais
        print(f"\n📊 ESTATÍSTICAS FINAIS:")
        print(f"   Total de registros: {total_registros}")
        print(f"   Total inseridos: {checkpoint.checkpoint['total_inseridos']}")
        print(f"   Total ignorados: {checkpoint.checkpoint['total_ignorados']}")
        print(f"   Sem telefone válido: {checkpoint.checkpoint['total_sem_telefone']}")
        print(f"   Total de erros: {len(checkpoint.checkpoint.get('erros', []))}")
        print(f"\n📄 Relatório salvo em: {RELATORIO_ERROS}")
        print(f"📄 Log salvo em: {LOG_FILE}")
        
    except Exception as e:
        print(f" Erro fatal: {e}")
        import traceback
        traceback.print_exc()
        checkpoint.log(f" Erro fatal: {e}")
        checkpoint.salvar(checkpoint.checkpoint['ultimo_indice'])
    
    finally:
        db_manager.fechar()
        print("\n👋 Processo finalizado!")

if __name__ == "__main__":
    main()