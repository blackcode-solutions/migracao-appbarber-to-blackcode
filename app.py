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
import warnings
warnings.filterwarnings('ignore')

# Configurações do banco de dados
DB_CONFIG = {
    'host': '31.97.160.164',  
    'user': 'blackcode', 
    'password': '@BlackCode2424', 
    'database': 'chatboot',  
    'charset': 'utf8mb4'
}

def limpar_telefone(telefone):
    """
    Limpa o número de telefone removendo todos os caracteres não numéricos
    e aplica as regras de formatação:
    - Remove tudo que não é dígito
    - Se tiver 11 dígitos, mantém
    - Se tiver 10 dígitos, mantém
    - Se tiver menos de 10 dígitos, retorna None
    """
    if pd.isna(telefone) or not telefone:
        return None
    
    # Converte para string e remove todos os caracteres não numéricos
    telefone_str = str(telefone).strip()
    telefone_limpo = re.sub(r'\D', '', telefone_str)
    
    # Verifica se tem pelo menos 10 dígitos (formato válido)
    if len(telefone_limpo) >= 10 and len(telefone_limpo) <= 11:
        return telefone_limpo
    else:
        print(f"Telefone ignorado (formato inválido): {telefone_str} -> {telefone_limpo}")
        return None

def conectar_bd():
    """Estabelece conexão com o banco de dados"""
    try:
        connection = mysql.connector.connect(**DB_CONFIG)
        return connection
    except Error as e:
        print(f"Erro ao conectar ao MySQL: {e}")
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

def extrair_data_nascimento(nascimento):
    """Extrai e formata a data de nascimento"""
    if pd.isna(nascimento) or not nascimento:
        return None
    
    nascimento_str = str(nascimento).strip()
    
    # Tentar diferentes formatos
    formatos = ['%d/%m/%Y', '%d/%m/%y', '%Y-%m-%d']
    
    for formato in formatos:
        try:
            data = datetime.strptime(nascimento_str, formato)
            return data.strftime('%d/%m/%Y')
        except ValueError:
            continue
    
    return None

def gerar_relatorio_duplicatas(clientes_duplicados, arquivo_pdf="relatorio_clientes_duplicados.pdf"):
    """
    Gera um relatório em PDF com os clientes que possuem telefones duplicados
    """
    doc = SimpleDocTemplate(arquivo_pdf, pagesize=landscape(A4))
    elementos = []
    
    # Estilos
    styles = getSampleStyleSheet()
    titulo_style = ParagraphStyle(
        'Titulo',
        parent=styles['Heading1'],
        alignment=TA_CENTER,
        fontSize=18,
        spaceAfter=20
    )
    
    subtitulo_style = ParagraphStyle(
        'Subtitulo',
        parent=styles['Normal'],
        alignment=TA_LEFT,
        fontSize=12,
        spaceAfter=10
    )
    
    # Título
    elementos.append(Paragraph("Relatório de Clientes com Telefones Duplicados", titulo_style))
    elementos.append(Spacer(1, 0.2 * inch))
    
    # Data do relatório
    data_atual = datetime.now().strftime("%d/%m/%Y %H:%M")
    elementos.append(Paragraph(f"Data de geração: {data_atual}", subtitulo_style))
    elementos.append(Spacer(1, 0.3 * inch))
    
    # Estatísticas gerais
    total_duplicatas = sum(len(dup['clientes']) for dup in clientes_duplicados)
    elementos.append(Paragraph(f"Total de telefones com duplicatas: {len(clientes_duplicados)}", subtitulo_style))
    elementos.append(Paragraph(f"Total de registros duplicados: {total_duplicatas}", subtitulo_style))
    elementos.append(Spacer(1, 0.2 * inch))
    
    # Para cada telefone duplicado
    for idx, duplicata in enumerate(clientes_duplicados, 1):
        # Título do grupo
        elementos.append(Paragraph(
            f"Grupo {idx} - Telefone: {duplicata['telefone']} ({len(duplicata['clientes'])} registros)",
            ParagraphStyle('Grupo', parent=styles['Heading2'], fontSize=14, spaceAfter=6)
        ))
        
        # Criar tabela para os clientes deste telefone
        dados_tabela = [['#', 'Nome', 'Telefone Original', 'Data Nascimento']]
        
        for i, cliente in enumerate(duplicata['clientes'], 1):
            dados_tabela.append([
                str(i),
                cliente['nome'],
                cliente['telefone_original'],
                cliente['nascimento'] or '-'
            ])
        
        # Criar tabela
        tabela = Table(dados_tabela, colWidths=[0.5*inch, 3*inch, 1.5*inch, 1.5*inch])
        tabela.setStyle(TableStyle([
            ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
            ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
            ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
            ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
            ('FONTSIZE', (0, 0), (-1, 0), 10),
            ('BOTTOMPADDING', (0, 0), (-1, 0), 8),
            ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
            ('GRID', (0, 0), (-1, -1), 1, colors.black),
            ('FONTSIZE', (0, 1), (-1, -1), 9),
        ]))
        
        elementos.append(tabela)
        elementos.append(Spacer(1, 0.2 * inch))
    
    # Construir PDF
    doc.build(elementos)
    print(f"Relatório gerado: {arquivo_pdf}")

def main():
    print("Iniciando processo de migração de clientes...")
    print("=" * 60)
    
    # Ler o arquivo Excel
    try:
        df = pd.read_excel('clientes.xlsx', sheet_name='Clientes')
        print(f"Arquivo carregado: {len(df)} registros encontrados")
    except Exception as e:
        print(f"Erro ao ler arquivo Excel: {e}")
        return
    
    # Conectar ao banco de dados
    connection = conectar_bd()
    if not connection:
        print("Não foi possível conectar ao banco de dados. Abortando.")
        return
    
    try:
        # Estatísticas
        total_processados = 0
        total_inseridos = 0
        total_ignorados = 0
        total_sem_telefone = 0
        total_duplicatas_banco = 0
        
        # Mapeamento de telefones processados
        telefones_processados = {}
        clientes_duplicados_excel = []
        
        # Primeira passagem: identificar duplicatas no próprio Excel
        print("\nAnalisando dados do Excel...")
        
        for idx, row in df.iterrows():
            nome = row.get('Nome', '')
            if pd.isna(nome):
                nome = 'Cliente sem nome'
            
            # Limpar telefones
            telefone_limpo = limpar_telefone(row.get('Celular'))
            if not telefone_limpo:
                telefone_limpo = limpar_telefone(row.get('Telefone'))
            
            if not telefone_limpo:
                total_sem_telefone += 1
                continue
            
            telefone_original = str(row.get('Celular') if not pd.isna(row.get('Celular')) else row.get('Telefone'))
            nascimento = extrair_data_nascimento(row.get('Nascimento'))
            
            cliente_info = {
                'nome': str(nome).strip(),
                'telefone_original': telefone_original,
                'nascimento': nascimento
            }
            
            if telefone_limpo not in telefones_processados:
                telefones_processados[telefone_limpo] = [cliente_info]
            else:
                telefones_processados[telefone_limpo].append(cliente_info)
        
        # Identificar duplicatas no Excel
        for telefone, clientes in telefones_processados.items():
            if len(clientes) > 1:
                clientes_duplicados_excel.append({
                    'telefone': telefone,
                    'clientes': clientes
                })
        
        print(f"Telefones únicos encontrados: {len(telefones_processados)}")
        print(f"Telefones com duplicatas no Excel: {len(clientes_duplicados_excel)}")
        
        # Gerar relatório de duplicatas do Excel (opcional)
        if clientes_duplicados_excel:
            gerar_relatorio_duplicatas(clientes_duplicados_excel, "relatorio_duplicatas_excel.pdf")
            print("Relatório de duplicatas do Excel gerado!")
        
        # Segunda passagem: inserir no banco (apenas um por telefone)
        print("\nIniciando inserção no banco de dados...")
        
        clientes_duplicados_banco = []
        
        for telefone_limpo, clientes in telefones_processados.items():
            # Pega o primeiro cliente da lista (evita duplicatas do próprio Excel)
            cliente = clientes[0]
            nome = cliente['nome']
            nascimento = cliente['nascimento']
            
            # Verificar se já existe no banco
            existente = verificar_telefone_existente(connection, telefone_limpo)
            
            if existente:
                # Cliente já existe no banco
                total_duplicatas_banco += 1
                
                # Adicionar à lista de duplicatas do banco
                clientes_duplicados_banco.append({
                    'telefone': telefone_limpo,
                    'clientes': [
                        {
                            'nome': existente[1],
                            'telefone_original': telefone_limpo,
                            'nascimento': 'Já existente'
                        },
                        {
                            'nome': nome,
                            'telefone_original': cliente['telefone_original'],
                            'nascimento': nascimento or '-'
                        }
                    ]
                })
                
                print(f"⚠️ Telefone {telefone_limpo} já existe no banco para cliente: {existente[1]} (ignorando {nome})")
                total_ignorados += 1
            else:
                # Inserir novo cliente
                cliente_data = (
                    nome[:550],  # Limitar tamanho do nome
                    telefone_limpo,
                    5,  # empresaId
                    nascimento,
                    'N',  # bolClienteMalIntencionado
                    'S'   # bolMigrado
                )
                
                cliente_id = inserir_cliente(connection, cliente_data)
                
                if cliente_id:
                    total_inseridos += 1
                    print(f"✅ Cliente inserido: {nome} - Telefone: {telefone_limpo} (ID: {cliente_id})")
                else:
                    total_ignorados += 1
                    print(f"❌ Erro ao inserir: {nome} - Telefone: {telefone_limpo}")
            
            total_processados += 1
        
        # Gerar relatório de duplicatas no banco
        if clientes_duplicados_banco:
            gerar_relatorio_duplicatas(clientes_duplicados_banco, "relatorio_duplicatas_banco.pdf")
            print("\nRelatório de duplicatas no banco gerado!")
        
        # Resumo final
        print("\n" + "=" * 60)
        print("RESUMO DA MIGRAÇÃO")
        print("=" * 60)
        print(f"Total de registros no Excel: {len(df)}")
        print(f"Registros sem telefone válido: {total_sem_telefone}")
        print(f"Telefones únicos processados: {total_processados}")
        print(f"Clientes inseridos com sucesso: {total_inseridos}")
        print(f"Clientes ignorados (já existentes): {total_duplicatas_banco}")
        print(f"Erros durante inserção: {total_ignorados - total_duplicatas_banco}")
        print(f"Telefones duplicados no Excel: {len(clientes_duplicados_excel)}")
        print(f"Telefones duplicados no banco: {len(clientes_duplicados_banco)}")
        print("=" * 60)
        
    except Exception as e:
        print(f"Erro durante o processo: {e}")
        import traceback
        traceback.print_exc()
    
    finally:
        if connection:
            connection.close()
            print("\nConexão com banco de dados fechada.")

if __name__ == "__main__":
    main()