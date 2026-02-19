import pandas as pd
import mysql.connector
from mysql.connector import Error
import re
from datetime import datetime
import os
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.lib.enums import TA_CENTER, TA_LEFT
import json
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
    'charset': 'utf8mb4'
}

# Arquivo de checkpoint
CHECKPOINT_FILE = 'checkpoint_migracao.json'

# Último índice inserido com sucesso (baseado no log)
ULTIMO_INDICE_SUCESSO = 1003  # ID do último cliente inserido com sucesso

# ============================================
# FUNÇÕES AUXILIARES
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
        print(f"⚠️ Telefone ignorado (formato inválido): {telefone_str} -> {telefone_limpo}")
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

def salvar_checkpoint(ultimo_indice):
    """Salva o último índice processado com sucesso"""
    with open(CHECKPOINT_FILE, 'w') as f:
        json.dump({
            'ultimo_indice': ultimo_indice,
            'timestamp': datetime.now().isoformat()
        }, f, indent=2)
    print(f"💾 Checkpoint salvo: índice {ultimo_indice}")

def carregar_checkpoint():
    """Carrega o último índice processado"""
    if os.path.exists(CHECKPOINT_FILE):
        try:
            with open(CHECKPOINT_FILE, 'r') as f:
                data = json.load(f)
                return data.get('ultimo_indice', 0)
        except:
            return 0
    return 0

def conectar_bd():
    """Estabelece conexão com o banco de dados com tratamento de erro"""
    tentativas = 0
    max_tentativas = 3
    
    while tentativas < max_tentativas:
        try:
            connection = mysql.connector.connect(**DB_CONFIG)
            print("✅ Conectado ao banco de dados")
            return connection
        except Error as e:
            tentativas += 1
            print(f"❌ Tentativa {tentativas}/{max_tentativas} falhou: {e}")
            if tentativas == max_tentativas:
                print("❌ Não foi possível conectar após 3 tentativas")
                return None

def verificar_telefone_existente(connection, telefone):
    """Verifica se um telefone já existe no banco"""
    try:
        cursor = connection.cursor()
        query = "SELECT clienteId, cliente FROM clientesEmpresas WHERE telefone = %s AND empresaId = 5"
        cursor.execute(query, (telefone,))
        result = cursor.fetchone()
        cursor.close()
        return result
    except Error as e:
        print(f"Erro ao verificar telefone: {e}")
        return None

def inserir_cliente(connection, cliente_data):
    """Insere um novo cliente no banco de dados"""
    try:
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
    except Error as e:
        print(f"Erro ao inserir cliente: {e}")
        connection.rollback()
        return None

def gerar_relatorio_erros(erros, arquivo_pdf="relatorio_erros_migracao.pdf"):
    """Gera um relatório em PDF com os erros encontrados"""
    if not erros:
        print("✅ Nenhum erro para gerar relatório")
        return
    
    doc = SimpleDocTemplate(arquivo_pdf, pagesize=landscape(A4))
    elementos = []
    
    styles = getSampleStyleSheet()
    titulo_style = ParagraphStyle(
        'Titulo',
        parent=styles['Heading1'],
        alignment=TA_CENTER,
        fontSize=18,
        spaceAfter=20
    )
    
    elementos.append(Paragraph("Relatório de Erros na Migração", titulo_style))
    elementos.append(Spacer(1, 0.2 * inch))
    
    data_atual = datetime.now().strftime("%d/%m/%Y %H:%M")
    elementos.append(Paragraph(f"Data: {data_atual}", styles['Normal']))
    elementos.append(Spacer(1, 0.3 * inch))
    
    elementos.append(Paragraph(f"Total de erros: {len(erros)}", styles['Normal']))
    elementos.append(Spacer(1, 0.2 * inch))
    
    dados_tabela = [['Índice', 'Nome', 'Telefone', 'Erro']]
    
    for erro in erros:
        dados_tabela.append([
            str(erro['indice']),
            erro['nome'][:50],
            erro['telefone'],
            erro['erro'][:100]
        ])
    
    tabela = Table(dados_tabela, colWidths=[0.5*inch, 3*inch, 1.5*inch, 3*inch])
    tabela.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 10),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black),
    ]))
    
    elementos.append(tabela)
    doc.build(elementos)
    print(f"📄 Relatório de erros gerado: {arquivo_pdf}")

# ============================================
# FUNÇÃO PRINCIPAL MODIFICADA
# ============================================
def main():
    print("🔄 Iniciando processo de migração de clientes...")
    print("=" * 60)
    
    # Carregar checkpoint
    inicio_indice = carregar_checkpoint()
    if inicio_indice > 0:
        print(f"📌 Retomando do índice {inicio_indice}")
    else:
        inicio_indice = ULTIMO_INDICE_SUCESSO + 1
        print(f"📌 Começando do índice {inicio_indice}")
    
    # Ler o arquivo Excel
    try:
        df = pd.read_excel('clientes.xlsx', sheet_name='Clientes')
        print(f"📊 Arquivo carregado: {len(df)} registros encontrados")
        print(f"📊 Processando do índice {inicio_indice} até {len(df)-1}")
    except Exception as e:
        print(f"❌ Erro ao ler arquivo Excel: {e}")
        return
    
    # Conectar ao banco
    connection = conectar_bd()
    if not connection:
        print("❌ Não foi possível conectar ao banco. Abortando.")
        return
    
    try:
        # Estatísticas
        total_processados = 0
        total_inseridos = 0
        total_ignorados = 0
        total_sem_telefone = 0
        erros = []
        
        # Processar apenas a partir do índice de início
        for idx in range(inicio_indice, len(df)):
            row = df.iloc[idx]
            
            print(f"\n📌 Processando índice {idx}/{len(df)-1}")
            
            try:
                nome = row.get('Nome', '')
                if pd.isna(nome) or not nome:
                    nome = 'Cliente sem nome'
                
                # Limpar telefones
                telefone_limpo = limpar_telefone(row.get('Celular'))
                if not telefone_limpo:
                    telefone_limpo = limpar_telefone(row.get('Telefone'))
                
                if not telefone_limpo:
                    print(f"⚠️ Índice {idx}: Sem telefone válido - pulando")
                    total_sem_telefone += 1
                    salvar_checkpoint(idx + 1)
                    continue
                
                telefone_original = str(row.get('Celular') if not pd.isna(row.get('Celular')) else row.get('Telefone'))
                nascimento = extrair_data_nascimento(row.get('Nascimento'))
                
                # Verificar se já existe no banco
                existente = verificar_telefone_existente(connection, telefone_limpo)
                
                if existente:
                    print(f"⚠️ Telefone {telefone_limpo} já existe para: {existente[1]} (ignorando {nome})")
                    total_ignorados += 1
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
                    
                    cliente_id = inserir_cliente(connection, cliente_data)
                    
                    if cliente_id:
                        total_inseridos += 1
                        print(f"✅ Índice {idx}: {nome} - Tel: {telefone_limpo} (ID: {cliente_id})")
                    else:
                        total_ignorados += 1
                        print(f"❌ Índice {idx}: Erro ao inserir {nome}")
                        erros.append({
                            'indice': idx,
                            'nome': nome,
                            'telefone': telefone_limpo,
                            'erro': 'Falha na inserção'
                        })
                
                total_processados += 1
                
                # Salvar checkpoint a cada 10 registros
                if total_processados % 10 == 0:
                    salvar_checkpoint(idx + 1)
                    
            except Exception as e:
                print(f"❌ Erro inesperado no índice {idx}: {e}")
                erros.append({
                    'indice': idx,
                    'nome': row.get('Nome', 'N/A'),
                    'telefone': str(row.get('Celular', 'N/A')),
                    'erro': str(e)[:200]
                })
                
                # Salva checkpoint e continua
                salvar_checkpoint(idx)
                
                # Tenta reconectar se necessário
                if "connection" in str(e).lower():
                    print("🔄 Tentando reconectar...")
                    connection.close()
                    connection = conectar_bd()
                    if not connection:
                        print("❌ Não foi possível reconectar. Abortando.")
                        break
        
        # Gerar relatório de erros
        if erros:
            gerar_relatorio_erros(erros)
        
        # Resumo final
        print("\n" + "=" * 60)
        print("📊 RESUMO DA MIGRAÇÃO")
        print("=" * 60)
        print(f"Total de registros no Excel: {len(df)}")
        print(f"Processados a partir do índice: {inicio_indice}")
        print(f"Registros sem telefone válido: {total_sem_telefone}")
        print(f"Processados nesta execução: {total_processados}")
        print(f"Clientes inseridos: {total_inseridos}")
        print(f"Clientes ignorados (já existentes): {total_ignorados}")
        print(f"Erros encontrados: {len(erros)}")
        print("=" * 60)
        
    except Exception as e:
        print(f"❌ Erro fatal: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        if connection:
            connection.close()
            print("\n🔌 Conexão com banco de dados fechada.")

if __name__ == "__main__":
    main()