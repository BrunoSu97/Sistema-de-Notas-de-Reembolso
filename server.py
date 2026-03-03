from datetime import datetime
from flask import Flask, render_template, flash, redirect, url_for, jsonify, make_response, send_file, request, Response, stream_with_context
from formulario_web import DataForm
from automation import PaperCutApp
from collections import defaultdict
import jwt
import json
from reportlab.pdfgen import canvas
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import inch
import os
import pdfkit
# WeasyPrint importado condicionalmente quando necessario
try:
    import weasyprint
    # Testa se realmente funciona
    test_html = weasyprint.HTML(string="<html><body>Test</body></html>")
    WEASYPRINT_AVAILABLE = True
    print("OK: WeasyPrint disponivel e funcional")
except ImportError as e:
    WEASYPRINT_AVAILABLE = False
    print("WARNING: WeasyPrint nao disponivel - usando fallback (PDFKit/ReportLab)")
    print(f"   Motivo: {str(e)}")
except Exception as e:
    WEASYPRINT_AVAILABLE = False
    print("WARNING: WeasyPrint nao disponivel - usando fallback (PDFKit/ReportLab)")
    print(f"   Erro: {str(e)}")
    if "libgobject-2.0-0" in str(e):
        print("   DICA: Execute como administrador e instale o GTK runtime")
        print("   LINK: https://github.com/tschoonj/GTK-for-Windows-Runtime-Environment-Installer")

import base64
import warnings
import logging
import requests
import traceback
import zipfile
from io import BytesIO
import time
import calendar
import threading
from threading import Thread
import queue
import pandas as pd
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from dotenv import load_dotenv

# Carrega variaveis de ambiente
load_dotenv()

# Importa o gerenciador do Google Drive
try:
    from drive_upload import drive_manager

    # Verifica se ha credenciais disponiveis
    if drive_manager.AUTH_TYPE is None:
        GOOGLE_DRIVE_AVAILABLE = False
        print("WARNING: Google Drive nao disponivel - Nenhuma credencial encontrada")
        print("         PDFs e Excel serao salvos apenas localmente")
        print("         Configure: config/credentials.json OU config/credentials_service_account.json")
    else:
        GOOGLE_DRIVE_AVAILABLE = True
        print(f"OK: Google Drive configurado e disponivel ({drive_manager.AUTH_TYPE})")

        # Configuracao do email pessoal via variavel de ambiente
        EMAIL_PESSOAL = os.environ.get("GOOGLE_PERSONAL_EMAIL", "")

        # Configura o email pessoal no drive_manager
        if EMAIL_PESSOAL:
            drive_manager.set_personal_email(EMAIL_PESSOAL)
            print(f"EMAIL: Email pessoal configurado: {EMAIL_PESSOAL}")
        else:
            print("WARNING: Configure GOOGLE_PERSONAL_EMAIL no .env")

except ImportError as e:
    GOOGLE_DRIVE_AVAILABLE = False
    print("WARNING: Google Drive nao disponivel - PDFs serao salvos apenas localmente")
    print(f"   Motivo: {str(e)}")
except Exception as e:
    GOOGLE_DRIVE_AVAILABLE = False
    print("WARNING: Erro ao configurar Google Drive - PDFs serao salvos apenas localmente")
    print(f"   Erro: {str(e)}")

# Suprime os avisos do GLib
warnings.filterwarnings('ignore', category=UserWarning)
logging.getLogger('weasyprint').setLevel(logging.ERROR)

app = Flask(__name__)
app.config['SECRET_KEY'] = os.environ.get('FLASK_SECRET_KEY', 'dev-secret-key')

# Configuracoes JWT para integracao com orquestrador
JWT_SECRET = os.environ.get('JWT_SECRET', 'dev-jwt-secret')
JWT_ALG = "HS256"

# Variaveis globais para controle de progresso
progress_data = {
    'current': 0,
    'total': 0,
    'status': 'idle',
    'message': '',
    'results': [],
    'error': None,
    'cancelled': False
}
progress_lock = threading.Lock()

# Dados da empresa via variaveis de ambiente
EMPRESA_CONFIG = {
    'nome': os.environ.get('EMPRESA_NOME', 'Empresa de Administracao LTDA'),
    'cnpj': os.environ.get('EMPRESA_CNPJ', '00.000.000/0001-00'),
    'endereco': os.environ.get('EMPRESA_ENDERECO', 'Rua Exemplo, 123'),
    'cidade': os.environ.get('EMPRESA_CIDADE', 'Sao Paulo'),
    'estado': os.environ.get('EMPRESA_ESTADO', 'SP'),
    'cep': os.environ.get('EMPRESA_CEP', '00000-000'),
    'telefone': os.environ.get('EMPRESA_TELEFONE', '(11) 0000-0000'),
    'email': os.environ.get('EMPRESA_EMAIL', 'contato@empresa.com.br'),
}

# URL da API de consulta
API_CONSULTA_URL = os.environ.get('API_CONSULTA_URL', 'http://localhost:5333')
API_CONSULTA_KEY = os.environ.get('API_CONSULTA_KEY', '')

# Configuracao condicional do PDFKit
def configurar_pdfkit():
    """Configura PDFKit com varios caminhos possiveis"""
    caminhos_possiveis = [
        r'C:\Program Files\wkhtmltopdf\bin\wkhtmltopdf.exe',
        r'C:\Program Files (x86)\wkhtmltopdf\bin\wkhtmltopdf.exe',
        r'C:\wkhtmltopdf\bin\wkhtmltopdf.exe',
        r'wkhtmltopdf.exe'  # Se estiver no PATH
    ]

    for caminho in caminhos_possiveis:
        try:
            if os.path.exists(caminho) or caminho == 'wkhtmltopdf.exe':
                config = pdfkit.configuration(wkhtmltopdf=caminho)
                print(f"PDFKit configurado com: {caminho}")
                return config
        except Exception as e:
            continue

    print("WARNING: wkhtmltopdf nao encontrado - PDFKit pode ter limitacoes")
    return None

config = configurar_pdfkit()

def ler_dados_codigo(codigo):
    try:
        if not os.path.exists('files/dados_processados.json'):
            print(f"Arquivo dados_processados.json nao encontrado")
            return [], "R$ 0,00"

        with open('files/dados_processados.json', 'r', encoding='utf-8') as file:
            dados = json.load(file)

        # Formata o codigo de entrada para 3 digitos
        codigo_formatado = str(int(codigo)).zfill(3)

        # Tenta buscar custo da API, senao usa valor padrao
        custo_impressao = 0.80  # Valor padrao por copia
        try:
            dados_api = consultar_empresa(codigo_formatado)
            if dados_api and 'custo_impressao' in dados_api:
                custo_api = float(dados_api.get('custo_impressao', 0.80))
                custo_impressao = custo_api if custo_api > 0 else 0.80
                print(f"Custo da API para {codigo}: R$ {custo_impressao:.2f}")
            else:
                print(f"Usando custo padrao para {codigo}: R$ {custo_impressao:.2f}")
        except Exception as e:
            print(f"Erro ao consultar custo na API: {e} - usando padrao R$ {custo_impressao:.2f}")

        total = 0
        dados_filtrados = []

        for item in dados:
            if str(int(item['codigo'])).zfill(3) == codigo_formatado:
                valor = float(item['quantidade']) * float(custo_impressao)
                total += valor

                dados_filtrados.append({
                    'codigo': item['codigo'],
                    'comentario': item['comentario'].upper(),
                    'quantidade': item['quantidade'],
                    'valor': f"R$ {valor:.2f}",
                    'valor_total': f"R$ {valor:.2f}",
                    'descricao': item['comentario'].upper()
                })

        return dados_filtrados, f"R$ {total:.2f}"

    except Exception as e:
        print(f"Erro ao ler dados do codigo: {e}")
        return [], "R$ 0,00"

@app.route('/', methods=['GET', 'POST'])
def index():
    form = DataForm()
    if form.validate_on_submit():
        mes = int(form.mes.data)
        ano = int(form.ano.data)
        dia_final = form.dia_final.data

        # Dicionario com abreviacoes dos meses em portugues
        meses_abrev = {
            1: 'jan', 2: 'fev', 3: 'mar', 4: 'abr',
            5: 'mai', 6: 'jun', 7: 'jul', 8: 'ago',
            9: 'set', 10: 'out', 11: 'nov', 12: 'dez'
        }

        # Se dia_final nao foi informado, usa o ultimo dia do mes
        if dia_final is None or dia_final == '':
            _, ultimo_dia = calendar.monthrange(ano, mes)
        else:
            ultimo_dia = int(dia_final)
            _, max_dia = calendar.monthrange(ano, mes)
            if ultimo_dia > max_dia:
                flash(f'Erro: O mes {mes}/{ano} tem apenas {max_dia} dias.', 'danger')
                return redirect(url_for('index'))

        # Formata as datas com a abreviacao do mes
        data_inicial = f"01 {meses_abrev[mes]} {ano}"
        data_final = f"{ultimo_dia:02d} {meses_abrev[mes]} {ano}"

        # Limpa dados anteriores antes de nova extracao
        try:
            if os.path.exists('files/dados_processados.json'):
                os.remove('files/dados_processados.json')
                print("Dados anteriores removidos para nova extracao")
        except Exception as e:
            print(f"Aviso: Nao foi possivel remover dados anteriores: {e}")

        papercut = PaperCutApp()
        sucesso, mensagem = papercut.executar_extracao(data_inicial, data_final)

        if sucesso:
            flash('Extracao realizada com sucesso! <a href="/documentos" class="underline font-semibold">Visualizar Documentos</a>', 'success')
        else:
            flash(f'Erro: {mensagem}', 'danger')

        return redirect(url_for('index'))

    condominios = obter_condominios_processados()
    return render_template('index.html', form=form, condominios=condominios)

@app.route('/nota_reembolso')
def nota_reembolso():
    dados_teste, total_019 = ler_dados_codigo('019')

    dados_agrupados = defaultdict(list)
    for item in dados_teste:
        dados_agrupados[item['codigo']].append({
            'comentario': item['comentario'],
            'quantidade': item['quantidade'],
            'valor': item['valor']
        })

    with open('files/dados_processados.json', 'r', encoding='utf-8') as file:
        dados = json.load(file)
        dados_019 = next(item for item in dados if item['codigo'] == '019')
        nome_condominio = dados_019['condominio']

    dados_empresa = {
        'data_emissao': '18/12/2024',
        'cliente': nome_condominio,
        'competencia': 'ref. dezembro',
        'endereco': EMPRESA_CONFIG['endereco'],
        'cnpj': EMPRESA_CONFIG['cnpj'],
        'cidade': EMPRESA_CONFIG['cidade'],
        'cep': EMPRESA_CONFIG['cep'],
        'estado': EMPRESA_CONFIG['estado']
    }

    with open('static/logo.png', 'rb') as image_file:
        encoded_image = base64.b64encode(image_file.read()).decode('utf-8')

    return render_template(
        'nota_reembolso.html',
        dados_agrupados=dados_agrupados,
        **dados_empresa,
        logo_base64=encoded_image,
        total_019=total_019
    )

@app.route('/gerar_pdf/<codigo>')
def gerar_pdf(codigo):
    dados_teste, total_codigo = ler_dados_codigo(codigo)

    if not dados_teste:
        return "Codigo nao encontrado", 404

    dados_agrupados = defaultdict(list)
    for item in dados_teste:
        dados_agrupados[item['codigo']].append({
            'comentario': item['comentario'],
            'quantidade': item['quantidade'],
            'valor': item['valor']
        })

    with open('files/dados_processados.json', 'r', encoding='utf-8') as file:
        dados = json.load(file)
        dados_codigo = next(item for item in dados if item['codigo'] == codigo)
        nome_condominio = dados_codigo['condominio']

    data_atual = datetime.now().strftime('%d/%m/%Y')

    dados_empresa = {
        'data_emissao': data_atual,
        'cliente': nome_condominio,
        'competencia': 'ref. dezembro',
        'endereco': EMPRESA_CONFIG['endereco'],
        'cnpj': EMPRESA_CONFIG['cnpj'],
        'cidade': EMPRESA_CONFIG['cidade'],
        'cep': EMPRESA_CONFIG['cep'],
        'estado': EMPRESA_CONFIG['estado']
    }

    nome_arquivo = f"{codigo}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"
    caminho_arquivo = os.path.join('files', 'notas', nome_arquivo)

    doc = SimpleDocTemplate(caminho_arquivo, pagesize=letter)
    elements = []
    styles = getSampleStyleSheet()

    elements.append(Paragraph(f"Cliente: {dados_empresa['cliente']}", styles['Heading1']))
    elements.append(Paragraph(f"Data: {dados_empresa['data_emissao']}", styles['Normal']))

    data = [['Comentario', 'Quantidade', 'Valor']]
    for item in dados_agrupados[codigo]:
        data.append([
            item['comentario'],
            str(item['quantidade']),
            item['valor']
        ])

    t = Table(data)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.grey),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 14),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('GRID', (0, 0), (-1, -1), 1, colors.black)
    ]))

    elements.append(t)
    doc.build(elements)

    return send_file(
        caminho_arquivo,
        as_attachment=True,
        download_name=nome_arquivo,
        mimetype='application/pdf'
    )

@app.route('/buscar_nota')
def buscar_nota():
    return '''
        <form action="/gerar_pdf_codigo" method="POST">
            <label for="codigo">Digite o codigo:</label>
            <input type="text" id="codigo" name="codigo" required>
            <button type="submit">Gerar PDF</button>
        </form>
    '''

@app.route('/gerar_pdf_codigo', methods=['GET', 'POST'])
def gerar_pdf_por_codigo():
    codigo = request.args.get('codigo') or request.form.get('codigo')

    if not codigo:
        return "Codigo nao informado", 400

    dados_teste, total_codigo = ler_dados_codigo(codigo)

    if not dados_teste:
        return "Codigo nao encontrado", 404

    dados_agrupados = defaultdict(list)
    for item in dados_teste:
        dados_agrupados[item['codigo']].append({
            'comentario': item['comentario'],
            'quantidade': item['quantidade'],
            'valor': item['valor']
        })

    with open('files/dados_processados.json', 'r', encoding='utf-8') as file:
        dados = json.load(file)
        dados_codigo = next(item for item in dados if item['codigo'] == codigo)
        nome_condominio = dados_codigo['condominio']

    data_atual = datetime.now().strftime('%d/%m/%Y')

    dados_empresa = {
        'data_emissao': data_atual,
        'cliente': nome_condominio,
        'competencia': 'ref. dezembro',
        'endereco': EMPRESA_CONFIG['endereco'],
        'cnpj': EMPRESA_CONFIG['cnpj'],
        'cidade': EMPRESA_CONFIG['cidade'],
        'cep': EMPRESA_CONFIG['cep'],
        'estado': EMPRESA_CONFIG['estado']
    }

    nome_arquivo = f"{codigo}.pdf"
    caminho_arquivo = os.path.join('files', 'notas', nome_arquivo)

    doc = SimpleDocTemplate(caminho_arquivo, pagesize=letter)
    elements = []
    styles = getSampleStyleSheet()

    elements.append(Paragraph(f"Cliente: {dados_empresa['cliente']}", styles['Heading1']))
    elements.append(Paragraph(f"Data: {dados_empresa['data_emissao']}", styles['Normal']))

    data = [['Comentario', 'Quantidade', 'Valor']]
    for item in dados_agrupados[codigo]:
        data.append([
            item['comentario'],
            str(item['quantidade']),
            item['valor']
        ])

    t = Table(data)
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.grey),
        ('TEXTCOLOR', (0,0), (-1,0), colors.whitesmoke),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 14),
        ('BOTTOMPADDING', (0,0), (-1,0), 12),
        ('GRID', (0,0), (-1,-1), 1, colors.black)
    ]))

    elements.append(t)
    doc.build(elements)

    return send_file(
        caminho_arquivo,
        as_attachment=True,
        download_name=f"{codigo}.pdf",
        mimetype='application/pdf'
    )

@app.route('/documentos')
def listar_documentos():
    try:
        if os.path.exists('files/dados_processados.json'):
            with open('files/dados_processados.json', 'r', encoding='utf-8') as f:
                documentos = json.load(f)
        else:
            documentos = []
            flash('Nenhum dado processado encontrado. Execute a importacao primeiro.', 'info')
    except Exception as e:
        documentos = []
        flash(f'Erro ao carregar dados: {str(e)}', 'danger')

    condominios = obter_condominios_processados()
    if not condominios:
        condominios = []

    form = DataForm()

    return render_template('lista_documentos.html', documentos=documentos, condominios=condominios, form=form)

@app.route('/documentos/editar/<int:index>', methods=['GET', 'POST'])
def editar_documento(index):
    try:
        if not os.path.exists('files/dados_processados.json'):
            flash('Nenhum dado processado encontrado.', 'danger')
            return redirect(url_for('listar_documentos'))

        with open('files/dados_processados.json', 'r', encoding='utf-8') as f:
            documentos = json.load(f)
    except Exception as e:
        flash(f'Erro ao carregar dados: {str(e)}', 'danger')
        return redirect(url_for('listar_documentos'))

    if request.method == 'POST':
        documentos[index] = {
            "data": request.form['data'],
            "nome_completo": request.form['nome_completo'],
            "codigo": request.form['codigo'],
            "condominio": request.form['condominio'],
            "paginas_pb": int(request.form['paginas_pb']),
            "paginas_coloridas": int(request.form['paginas_coloridas']),
            "quantidade": int(request.form['quantidade']),
            "comentario": request.form['comentario']
        }

        with open('files/dados_processados.json', 'w', encoding='utf-8') as f:
            json.dump(documentos, f, ensure_ascii=False, indent=4)

        return redirect(url_for('listar_documentos'))

    documento = documentos[index]
    return render_template('editar_documento.html', documento=documento, index=index)

@app.route('/documentos/deletar/<int:index>')
def deletar_documento(index):
    try:
        if not os.path.exists('files/dados_processados.json'):
            flash('Nenhum dado processado encontrado.', 'danger')
            return redirect(url_for('listar_documentos'))

        with open('files/dados_processados.json', 'r', encoding='utf-8') as f:
            documentos = json.load(f)
    except Exception as e:
        flash(f'Erro ao carregar dados: {str(e)}', 'danger')
        return redirect(url_for('listar_documentos'))

    documentos.pop(index)

    with open('files/dados_processados.json', 'w', encoding='utf-8') as f:
        json.dump(documentos, f, ensure_ascii=False, indent=4)

    return redirect(url_for('listar_documentos'))

@app.route('/documentos/adicionar', methods=['GET', 'POST'])
def adicionar_documento():
    if request.method == 'POST':
        try:
            with open('files/dados_processados.json', 'r', encoding='utf-8') as f:
                documentos = json.load(f)
        except FileNotFoundError:
            documentos = []
        except Exception as e:
            flash(f'Erro ao carregar dados existentes: {str(e)}', 'danger')
            return redirect(url_for('adicionar_documento'))

        try:
            paginas_pb = int(request.form['paginas_pb'])
            paginas_coloridas = int(request.form['paginas_coloridas'])
            quantidade = paginas_pb + (3 * paginas_coloridas)
        except ValueError as e:
            flash('Erro nos valores numericos fornecidos', 'danger')
            return redirect(url_for('adicionar_documento'))

        data_input = request.form['data']
        try:
            data_formatada = datetime.strptime(data_input, '%Y-%m-%dT%H:%M').strftime('%Y-%m-%d %H:%M:%S')
        except ValueError:
            data_formatada = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

        novo_documento = {
            "data": data_formatada,
            "nome_completo": request.form['nome_completo'],
            "codigo": request.form['codigo'].zfill(5),
            "condominio": request.form['condominio'],
            "paginas_pb": paginas_pb,
            "paginas_coloridas": paginas_coloridas,
            "quantidade": quantidade,
            "comentario": request.form['comentario']
        }

        documentos.append(novo_documento)

        try:
            with open('files/dados_processados.json', 'w', encoding='utf-8') as f:
                json.dump(documentos, f, ensure_ascii=False, indent=4)
        except Exception as e:
            flash(f'Erro ao salvar dados: {str(e)}', 'danger')
            return redirect(url_for('adicionar_documento'))

        flash('Lancamento adicionado com sucesso!', 'success')
        return redirect(url_for('listar_documentos'))

    condominios = consultar_todos_condominios()
    return render_template('adicionar_documento.html', condominios=condominios)

@app.route('/documentos/importar', methods=['GET', 'POST'])
def importar_documentos():
    if request.method == 'POST':
        if 'arquivo_excel' not in request.files:
            flash('Nenhum arquivo foi selecionado', 'danger')
            return redirect(url_for('importar_documentos'))

        arquivo = request.files['arquivo_excel']

        if arquivo.filename == '':
            flash('Nenhum arquivo foi selecionado', 'danger')
            return redirect(url_for('importar_documentos'))

        if not arquivo.filename.lower().endswith(('.xlsx', '.xls')):
            flash('Por favor, selecione um arquivo Excel (.xlsx ou .xls)', 'danger')
            return redirect(url_for('importar_documentos'))

        try:
            try:
                with open('files/dados_processados.json', 'r', encoding='utf-8') as f:
                    documentos = json.load(f)
            except FileNotFoundError:
                documentos = []

            df = pd.read_excel(arquivo)

            # Mapeia as colunas esperadas (case-insensitive)
            colunas_mapeadas = {}
            colunas_esperadas = {
                'data': ['data', 'data_hora', 'datetime'],
                'nome_completo': ['nome_completo', 'nome', 'usuario', 'nome_usuario'],
                'codigo': ['codigo', 'cod_condominio', 'condominio_codigo'],
                'condominio': ['condominio', 'nome_condominio', 'condominio_nome'],
                'paginas_pb': ['paginas_pb', 'pb', 'preto_branco', 'paginas_preto_branco'],
                'paginas_coloridas': ['paginas_coloridas', 'coloridas', 'cor'],
                'comentario': ['comentario', 'descricao', 'observacao', 'obs']
            }

            for campo, opcoes in colunas_esperadas.items():
                for coluna in df.columns:
                    if coluna.lower().strip() in [op.lower() for op in opcoes]:
                        colunas_mapeadas[campo] = coluna
                        break

            campos_obrigatorios = ['nome_completo', 'codigo', 'condominio', 'comentario']
            campos_faltando = [campo for campo in campos_obrigatorios if campo not in colunas_mapeadas]

            if campos_faltando:
                flash(f'Colunas obrigatorias nao encontradas: {", ".join(campos_faltando)}', 'danger')
                return redirect(url_for('importar_documentos'))

            novos_documentos = []
            erros = []

            for index, row in df.iterrows():
                try:
                    if 'data' in colunas_mapeadas:
                        data_valor = row[colunas_mapeadas['data']]
                        if pd.isna(data_valor):
                            data_formatada = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                        else:
                            if isinstance(data_valor, str):
                                formatos = ['%Y-%m-%d %H:%M:%S', '%d/%m/%Y %H:%M:%S', '%d/%m/%Y', '%Y-%m-%d']
                                data_formatada = None
                                for formato in formatos:
                                    try:
                                        data_formatada = datetime.strptime(data_valor, formato).strftime('%Y-%m-%d %H:%M:%S')
                                        break
                                    except ValueError:
                                        continue
                                if not data_formatada:
                                    data_formatada = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
                            else:
                                data_formatada = data_valor.strftime('%Y-%m-%d %H:%M:%S')
                    else:
                        data_formatada = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

                    paginas_pb = 0
                    paginas_coloridas = 0

                    if 'paginas_pb' in colunas_mapeadas:
                        pb_valor = row[colunas_mapeadas['paginas_pb']]
                        paginas_pb = int(pb_valor) if not pd.isna(pb_valor) else 0

                    if 'paginas_coloridas' in colunas_mapeadas:
                        cor_valor = row[colunas_mapeadas['paginas_coloridas']]
                        paginas_coloridas = int(cor_valor) if not pd.isna(cor_valor) else 0

                    quantidade = paginas_pb + (3 * paginas_coloridas)

                    codigo_raw = str(row[colunas_mapeadas['codigo']]).strip()
                    codigo = codigo_raw.zfill(5)

                    novo_documento = {
                        "data": data_formatada,
                        "nome_completo": str(row[colunas_mapeadas['nome_completo']]).strip(),
                        "codigo": codigo,
                        "condominio": str(row[colunas_mapeadas['condominio']]).strip(),
                        "paginas_pb": paginas_pb,
                        "paginas_coloridas": paginas_coloridas,
                        "quantidade": quantidade,
                        "comentario": str(row[colunas_mapeadas['comentario']]).strip()
                    }

                    novos_documentos.append(novo_documento)

                except Exception as e:
                    erros.append(f"Linha {index + 2}: {str(e)}")
                    continue

            if novos_documentos:
                documentos.extend(novos_documentos)

                with open('files/dados_processados.json', 'w', encoding='utf-8') as f:
                    json.dump(documentos, f, ensure_ascii=False, indent=4)

                mensagem = f'{len(novos_documentos)} lancamentos importados com sucesso!'
                if erros:
                    mensagem += f' ({len(erros)} erros encontrados)'

                flash(mensagem, 'success')
            else:
                flash('Nenhum registro valido foi encontrado no arquivo', 'danger')

        except Exception as e:
            flash(f'Erro ao processar arquivo: {str(e)}', 'danger')

        return redirect(url_for('listar_documentos'))

    return render_template('importar_documentos.html')

def consultar_empresa(codigo):
    api_url = f"{API_CONSULTA_URL}/consulta/{codigo}"
    headers = {
        'X-API-Key': API_CONSULTA_KEY
    }

    try:
        response = requests.get(api_url, headers=headers)
        if response.status_code == 200:
            dados = response.json()

            if 'condominio' in dados:
                condominio = dados['condominio']
                custo = condominio.get('custo_impressao', 0.80)
                return {
                    'nome': condominio.get('nome', ''),
                    'cnpj': condominio.get('cnpj', ''),
                    'endereco': condominio.get('endereco', ''),
                    'cidade': condominio.get('cidade', ''),
                    'estado': condominio.get('uf', ''),
                    'custo_impressao': custo if custo and custo > 0 else 0.80
                }
            else:
                custo = dados.get('custo_impressao', 0.80)
                return {
                    'nome': dados.get('nome', ''),
                    'cnpj': dados.get('cnpj', ''),
                    'endereco': dados.get('endereco', ''),
                    'cidade': dados.get('cidade', ''),
                    'estado': dados.get('uf', ''),
                    'custo_impressao': custo if custo and custo > 0 else 0.80
                }
        else:
            print(f"Erro na API: Status {response.status_code}")
            return None
    except Exception as e:
        print(f"Erro ao consultar API: {e}")
        return None

def consultar_todos_condominios():
    api_url = f"{API_CONSULTA_URL}/consulta"
    headers = {
        'X-API-Key': API_CONSULTA_KEY
    }

    try:
        response = requests.get(api_url, headers=headers, timeout=10)

        if response.status_code == 200:
            dados = response.json()

            if isinstance(dados, dict) and 'condominios' in dados:
                condominios = dados['condominios']

                if condominios and len(condominios) > 0:
                    resultado = sorted([
                        {'codigo': str(item['codigo']).zfill(5), 'nome': item['nome']}
                        for item in condominios
                        if 'codigo' in item and 'nome' in item
                    ], key=lambda x: int(x['codigo']))
                    return resultado
                else:
                    return []
            else:
                return []
        else:
            return []
    except requests.exceptions.Timeout:
        print("ERRO: Timeout ao consultar API")
        return []
    except requests.exceptions.ConnectionError:
        print("ERRO: Nao foi possivel conectar a API")
        return []
    except Exception as e:
        print(f"ERRO ao consultar API: {e}")
        return []

def obter_condominios_processados():
    """Obtem a lista de condominios que possuem dados processados."""
    try:
        if not os.path.exists('files/dados_processados.json'):
            return []

        with open('files/dados_processados.json', 'r', encoding='utf-8') as file:
            dados = json.load(file)

        condominios_processados = {}
        for item in dados:
            codigo = str(item['codigo'])
            if codigo not in condominios_processados:
                condominios_processados[codigo] = {
                    'codigo': codigo,
                    'nome': item['condominio']
                }

        condominios_lista = sorted(condominios_processados.values(), key=lambda x: x['codigo'])
        return condominios_lista

    except Exception as e:
        print(f"Erro ao obter condominios processados: {e}")
        return []

def gerar_pdf_html_template(dados_condominio, dados_codigo, total_codigo):
    """Gera template HTML para conversao em PDF"""

    try:
        logo_path = os.path.join(os.path.dirname(__file__), 'static', 'logo.png')
        with open(logo_path, 'rb') as image_file:
            logo_base64 = base64.b64encode(image_file.read()).decode('utf-8')
    except Exception as e:
        print(f"Erro ao carregar logo: {e}")
        logo_base64 = ""

    data_atual = datetime.now().strftime('%d/%m/%Y')

    html_template = f"""
    <!DOCTYPE html>
    <html>
    <head>
        <meta charset="UTF-8">
        <title>Nota de Reembolso - {dados_condominio['nome']}</title>
        <style>
            @page {{ size: A4; margin: 1cm; }}
            body {{ font-family: Arial, sans-serif; font-size: 12px; line-height: 1.4; color: #333; }}
            .header {{ text-align: center; margin-bottom: 30px; border-bottom: 2px solid #0066cc; padding-bottom: 20px; }}
            .logo {{ max-height: 60px; margin-bottom: 10px; }}
            .company-info {{ text-align: center; margin-bottom: 20px; }}
            .client-info {{ background-color: #f8f9fa; padding: 15px; border-radius: 5px; margin-bottom: 20px; }}
            table {{ width: 100%; border-collapse: collapse; margin-bottom: 20px; }}
            th, td {{ border: 1px solid #ddd; padding: 8px; text-align: left; }}
            th {{ background-color: #0066cc; color: white; font-weight: bold; }}
            .total-row {{ background-color: #f0f0f0; font-weight: bold; }}
            .footer {{ text-align: center; margin-top: 30px; padding-top: 20px; border-top: 1px solid #ddd; font-size: 10px; color: #666; }}
        </style>
    </head>
    <body>
        <div class="header">
            {"<img src='data:image/png;base64," + logo_base64 + "' class='logo' alt='Logo'>" if logo_base64 else ""}
            <h1>NOTA DE REEMBOLSO</h1>
            <div class="company-info">
                <strong>{EMPRESA_CONFIG['nome']}</strong><br>
                CNPJ: {EMPRESA_CONFIG['cnpj']}<br>
                {EMPRESA_CONFIG['endereco']} - {EMPRESA_CONFIG['cidade']}/{EMPRESA_CONFIG['estado']} - CEP: {EMPRESA_CONFIG['cep']}
            </div>
        </div>

        <div class="client-info">
            <h3>Dados do Cliente</h3>
            <p><strong>Cliente:</strong> {dados_condominio['nome']}</p>
            <p><strong>Codigo:</strong> {dados_condominio['codigo']}</p>
            <p><strong>Data de Emissao:</strong> {data_atual}</p>
            <p><strong>Competencia:</strong> {datetime.now().strftime('%B/%Y')}</p>
        </div>

        <div class="table-container">
            <h3>Despesas com Copias/Impressoes</h3>
            <table>
                <thead>
                    <tr>
                        <th>Descricao</th>
                        <th>Quantidade</th>
                        <th>Valor Unitario</th>
                        <th>Valor Total</th>
                    </tr>
                </thead>
                <tbody>
    """

    valor_unitario = 0.80
    for item in dados_codigo:
        html_template += f"""
                    <tr>
                        <td>{item['comentario']}</td>
                        <td>{item['quantidade']}</td>
                        <td>R$ {valor_unitario:.2f}</td>
                        <td>{item['valor']}</td>
                    </tr>
        """

    html_template += f"""
                </tbody>
                <tfoot>
                    <tr class="total-row">
                        <td colspan="3"><strong>TOTAL GERAL</strong></td>
                        <td><strong>{total_codigo}</strong></td>
                    </tr>
                </tfoot>
            </table>
        </div>

        <div class="footer">
            <p>Este documento foi gerado automaticamente em {data_atual}</p>
            <p>Sistema de Gestao de Copias e Impressoes</p>
        </div>
    </body>
    </html>
    """

    return html_template

def gerar_pdf_weasyprint(html_content, output_path):
    """Gera PDF usando WeasyPrint"""
    try:
        if not WEASYPRINT_AVAILABLE:
            return False, "WeasyPrint nao disponivel"

        html_doc = weasyprint.HTML(string=html_content)
        html_doc.write_pdf(output_path)
        return True, "PDF gerado com WeasyPrint"
    except Exception as e:
        return False, f"Erro WeasyPrint: {str(e)}"

def gerar_pdf_pdfkit(html_content, output_path):
    """Gera PDF usando PDFKit"""
    try:
        options = {
            'page-size': 'A4',
            'margin-top': '1cm',
            'margin-right': '1cm',
            'margin-bottom': '1cm',
            'margin-left': '1cm',
            'encoding': "UTF-8",
            'no-outline': None,
            'enable-local-file-access': None,
            'print-media-type': None,
            'disable-smart-shrinking': None,
            'minimum-font-size': '12'
        }

        if config:
            pdfkit.from_string(html_content, output_path, options=options, configuration=config)
        else:
            pdfkit.from_string(html_content, output_path, options=options)

        return True, "PDF gerado com PDFKit"
    except Exception as e:
        error_msg = f"Erro PDFKit: {str(e)}"
        print(error_msg)

        try:
            simple_options = {
                'page-size': 'A4',
                'encoding': "UTF-8",
                'margin-top': '0.5cm',
                'margin-right': '0.5cm',
                'margin-bottom': '0.5cm',
                'margin-left': '0.5cm'
            }

            if config:
                pdfkit.from_string(html_content, output_path, options=simple_options, configuration=config)
            else:
                pdfkit.from_string(html_content, output_path, options=simple_options)

            return True, "PDF gerado com PDFKit (opcoes simplificadas)"
        except Exception as e2:
            return False, f"Erro PDFKit (tentativas esgotadas): {str(e2)}"

def gerar_pdf_com_fallback(html_content, output_path, dados_empresa=None, dados_codigo=None, total_codigo=None):
    """Gera PDF com fallback automatico entre WeasyPrint, PDFKit e ReportLab"""

    tentativas = []

    # 1. Tenta WeasyPrint primeiro (se disponivel)
    if WEASYPRINT_AVAILABLE:
        sucesso, msg = gerar_pdf_weasyprint(html_content, output_path)
        tentativas.append(f"WeasyPrint: {msg}")
        if sucesso:
            return True, msg
    else:
        tentativas.append("WeasyPrint: Nao disponivel")

    # 2. Fallback para PDFKit
    sucesso, msg = gerar_pdf_pdfkit(html_content, output_path)
    tentativas.append(f"PDFKit: {msg}")
    if sucesso:
        return True, msg

    # 3. Ultimo fallback: ReportLab
    if dados_empresa and dados_codigo and total_codigo:
        sucesso, msg = gerar_pdf_reportlab(dados_empresa, dados_codigo, total_codigo, output_path)
        tentativas.append(f"ReportLab: {msg}")
        if sucesso:
            return True, msg
    else:
        tentativas.append("ReportLab: Dados insuficientes")

    erro_detalhado = " | ".join(tentativas)
    return False, f"Todos os geradores falharam: {erro_detalhado}"

def processar_geracao_pdfs(condominios_para_processar, mes=None, ano=None):
    """Processa a geracao de PDFs em background com progresso em tempo real"""
    global progress_data

    with progress_lock:
        if progress_data.get('status') == 'running':
            return

    try:
        with progress_lock:
            progress_data['status'] = 'running'
            progress_data['current'] = 0
            progress_data['total'] = len(condominios_para_processar)
            progress_data['results'] = []
            progress_data['error'] = None
            progress_data['cancelled'] = False
            progress_data['processed_files'] = set()

        os.makedirs('files', exist_ok=True)
        os.makedirs(os.path.join('files', 'notas'), exist_ok=True)

        meses_pt = {
            1: 'janeiro', 2: 'fevereiro', 3: 'marco', 4: 'abril',
            5: 'maio', 6: 'junho', 7: 'julho', 8: 'agosto',
            9: 'setembro', 10: 'outubro', 11: 'novembro', 12: 'dezembro'
        }

        for i, condominio in enumerate(condominios_para_processar):
            # Verificacao de cancelamento
            with progress_lock:
                if progress_data.get('cancelled', False):
                    progress_data['status'] = 'cancelled'
                    progress_data['message'] = 'Processamento cancelado pelo usuario'
                    return

            try:
                codigo_formatado = str(int(condominio['codigo'])).zfill(3)
                pdf_filename = f'nota_{codigo_formatado}.pdf'

                with progress_lock:
                    if pdf_filename in progress_data.get('processed_files', set()):
                        continue

                    progress_data['current'] = i + 1
                    progress_data['message'] = f'Processando {condominio["nome"]} ({condominio["codigo"]})'
                    progress_data['processed_files'].add(pdf_filename)

                # Tenta buscar dados da API
                dados_api = None
                try:
                    dados_api = consultar_empresa(codigo_formatado)
                except Exception as e:
                    print(f"Erro na API: {e} - usando dados padrao")

                dados_notas, total = ler_dados_codigo(condominio['codigo'])

                if not dados_notas:
                    continue

                # Carrega logo em base64
                try:
                    logo_path = os.path.join(os.path.dirname(__file__), 'static', 'logo.png')
                    with open(logo_path, 'rb') as image_file:
                        encoded_image = base64.b64encode(image_file.read()).decode('utf-8')
                except Exception as e:
                    encoded_image = ""

                # Busca primeiro registro para pegar data de referencia
                with open('files/dados_processados.json', 'r', encoding='utf-8') as file:
                    dados = json.load(file)
                    primeiro_registro = next(
                        (item for item in dados if str(int(item['codigo'])).zfill(3) == codigo_formatado),
                        None
                    )

                if primeiro_registro:
                    try:
                        data_ref = datetime.strptime(primeiro_registro['data'], '%Y-%m-%d %H:%M:%S')
                        mes_ref = meses_pt[data_ref.month]
                    except:
                        mes_ref = meses_pt[datetime.now().month]
                else:
                    mes_ref = meses_pt[datetime.now().month]

                data_atual = datetime.now().strftime('%d/%m/%Y')

                if mes and 1 <= mes <= 12:
                    meses = ['janeiro', 'fevereiro', 'marco', 'abril', 'maio', 'junho',
                            'julho', 'agosto', 'setembro', 'outubro', 'novembro', 'dezembro']
                    mes_ref = meses[mes - 1]

                def limpar_valor(valor):
                    if valor is None or valor == 'NONE' or valor == '' or str(valor).upper() == 'NULL':
                        return ''
                    return str(valor)

                if dados_api:
                    dados_empresa = {
                        'data_emissao': data_atual,
                        'cliente': f"{codigo_formatado} - {limpar_valor(dados_api.get('nome', condominio['nome']))}",
                        'competencia': f'ref. {mes_ref}',
                        'endereco': limpar_valor(dados_api.get('endereco', '')),
                        'cnpj': limpar_valor(dados_api.get('cnpj', '')),
                        'cidade': limpar_valor(dados_api.get('cidade', '')),
                        'estado': limpar_valor(dados_api.get('estado', ''))
                    }
                else:
                    dados_empresa = {
                        'data_emissao': data_atual,
                        'cliente': f"{codigo_formatado} - {condominio['nome']}",
                        'competencia': f'ref. {mes_ref}',
                        'endereco': '',
                        'cnpj': '',
                        'cidade': '',
                        'estado': ''
                    }

                # Gera HTML usando o template nota_reembolso.html
                with app.app_context():
                    html_content = render_template(
                        'nota_reembolso.html',
                        dados_empresa=dados_empresa,
                        dados_agrupados=dados_notas,
                        total=total,
                        logo_base64=encoded_image
                    )

                pdf_path = os.path.join('files', 'notas', f'nota_{codigo_formatado}.pdf')

                # Tenta gerar PDF com fallback triplo
                pdf_gerado = False
                metodo_usado = ""

                # 1. Tenta WeasyPrint primeiro
                if WEASYPRINT_AVAILABLE:
                    try:
                        from weasyprint import HTML, CSS
                        from weasyprint.text.fonts import FontConfiguration

                        font_config = FontConfiguration()
                        pdf = HTML(string=html_content).write_pdf(
                            stylesheets=[CSS(string='@page { size: A4; margin: 1cm } body { font-family: Arial, sans-serif; }')],
                            font_config=font_config
                        )

                        with open(pdf_path, 'wb') as pdf_file:
                            pdf_file.write(pdf)

                        pdf_gerado = True
                        metodo_usado = "WeasyPrint"
                    except Exception as e:
                        print(f"WeasyPrint falhou: {e}")

                # 2. Fallback para PDFKit
                if not pdf_gerado and config is not None:
                    try:
                        opcoes_pdf = {
                            'page-size': 'A4',
                            'margin-top': '1cm',
                            'margin-right': '1cm',
                            'margin-bottom': '1cm',
                            'margin-left': '1cm',
                            'encoding': "UTF-8",
                            'dpi': 300,
                            'enable-local-file-access': None,
                            'print-media-type': None,
                            'disable-smart-shrinking': None,
                            'zoom': 1.0,
                            'image-quality': 100,
                            'image-dpi': 300,
                            'lowquality': False,
                            'orientation': 'Portrait',
                            'disable-javascript': None,
                            'no-stop-slow-scripts': None,
                            'quiet': None,
                            'load-error-handling': 'ignore',
                            'load-media-error-handling': 'ignore'
                        }

                        pdf_bytes = pdfkit.from_string(html_content, False,
                                                    configuration=config,
                                                    options=opcoes_pdf)

                        with open(pdf_path, 'wb') as pdf_file:
                            pdf_file.write(pdf_bytes)

                        pdf_gerado = True
                        metodo_usado = "PDFKit"
                    except Exception as e:
                        print(f"PDFKit falhou: {e}")

                # 3. Ultimo fallback: ReportLab
                if not pdf_gerado:
                    try:
                        sucesso, msg = gerar_pdf_reportlab(dados_empresa, dados_notas, total, pdf_path)
                        if sucesso:
                            pdf_gerado = True
                            metodo_usado = "ReportLab"
                    except Exception as e:
                        print(f"ReportLab falhou: {e}")

                if pdf_gerado:
                    # Upload para Google Drive (se disponivel)
                    drive_upload_result = None
                    if GOOGLE_DRIVE_AVAILABLE:
                        try:
                            from drive_upload import get_fresh_drive_manager
                            fresh_drive_manager = get_fresh_drive_manager()
                            drive_upload_result = fresh_drive_manager.upload_file(pdf_path, pdf_filename)
                        except Exception as e:
                            print(f"Erro ao enviar para Google Drive: {e}")

                    with progress_lock:
                        result_data = {
                            'codigo': condominio['codigo'],
                            'nome': condominio['nome'],
                            'arquivo': pdf_path,
                            'status': 'sucesso',
                            'metodo': metodo_usado,
                            'quantidade_total': sum(float(item['quantidade']) for item in dados_notas)
                        }

                        if drive_upload_result and drive_upload_result.get('success'):
                            result_data['google_drive'] = {
                                'uploaded': True,
                                'link': drive_upload_result.get('link'),
                                'file_id': drive_upload_result.get('id')
                            }
                        else:
                            result_data['google_drive'] = {
                                'uploaded': False,
                                'error': drive_upload_result.get('error') if drive_upload_result else 'Google Drive nao disponivel'
                            }

                        progress_data['results'].append(result_data)

            except Exception as e:
                print(f"Erro ao processar condominio {condominio['nome']}: {e}")
                continue

        # Gera arquivo Excel apos processamento dos PDFs
        excel_gerado = False
        excel_drive_enviado = False
        if progress_data['results']:
            try:
                sucesso_excel, resultado_excel = gerar_excel_ahreas(progress_data['results'])
                if sucesso_excel:
                    excel_gerado = True
                    nome_excel = os.path.basename(resultado_excel)

                    if GOOGLE_DRIVE_AVAILABLE:
                        try:
                            from drive_upload import get_fresh_drive_manager
                            fresh_drive_manager = get_fresh_drive_manager()
                            drive_upload_result = fresh_drive_manager.upload_file(resultado_excel, nome_excel)
                            if drive_upload_result and drive_upload_result.get('success'):
                                excel_drive_enviado = True
                        except Exception as e:
                            print(f"Erro ao enviar Excel para Google Drive: {e}")
            except Exception as e:
                print(f"Erro ao gerar Excel: {e}")

        with progress_lock:
            progress_data['status'] = 'completed'
            if excel_gerado:
                if excel_drive_enviado:
                    progress_data['message'] = f'Processamento concluido! {len(progress_data["results"])} PDFs e arquivo Excel gerados e enviados para Google Drive.'
                else:
                    progress_data['message'] = f'Processamento concluido! {len(progress_data["results"])} PDFs e arquivo Excel gerados (Excel salvo localmente).'
            else:
                progress_data['message'] = f'Processamento concluido! {len(progress_data["results"])} PDFs gerados.'

    except Exception as e:
        with progress_lock:
            progress_data['status'] = 'error'
            progress_data['error'] = str(e)
            progress_data['message'] = f'Erro durante processamento: {str(e)}'

def generate_status_events():
    """Gera eventos de status para Server-Sent Events"""
    global progress_data

    while True:
        try:
            with progress_lock:
                current_status = progress_data.copy()

            if current_status['total'] > 0:
                progress = (current_status['current'] / current_status['total']) * 100
            else:
                progress = 0

            event_data = {
                'progress': progress,
                'message': current_status['message'],
                'current': current_status['current'],
                'total': current_status['total'],
                'status': current_status['status'],
                'results_count': len(current_status['results'])
            }

            if current_status['error']:
                event_data['error'] = current_status['error']

            yield f"data: {json.dumps(event_data)}\n\n"

            if current_status['status'] in ['completed', 'error', 'cancelled']:
                break

            time.sleep(0.5)

        except Exception as e:
            yield f"data: {json.dumps({'error': str(e), 'status': 'error'})}\n\n"
            break

@app.route('/status')
def status():
    return Response(stream_with_context(generate_status_events()),
                   mimetype='text/event-stream')

@app.route('/gerar_notas', methods=['GET', 'POST'])
def gerar_notas():
    condominios = obter_condominios_processados()

    if request.method == 'GET':
        return render_template('gerar_notas.html', condominios=condominios)

    if request.method == 'POST':
        tipo_geracao = request.form.get('tipo_geracao')

        try:
            condominios_para_processar = []

            if tipo_geracao == 'unico':
                codigo = request.form.get('codigo')
                if not codigo:
                    flash('Por favor, selecione um condominio.', 'error')
                    return redirect(url_for('gerar_notas'))

                cond_encontrado = next((c for c in condominios if c['codigo'] == codigo), None)
                if cond_encontrado:
                    condominios_para_processar = [cond_encontrado]
                else:
                    flash('Condominio nao encontrado nos dados processados.', 'error')
                    return redirect(url_for('gerar_notas'))

            elif tipo_geracao == 'intervalo':
                inicio = request.form.get('condominio_inicio')
                fim = request.form.get('condominio_fim')

                if not inicio or not fim:
                    flash('Por favor, informe o intervalo de condominios.', 'error')
                    return redirect(url_for('gerar_notas'))

                inicio_int = int(inicio)
                fim_int = int(fim)

                for c in condominios:
                    try:
                        codigo_int = int(c['codigo'])
                        if inicio_int <= codigo_int <= fim_int:
                            condominios_para_processar.append(c)
                    except ValueError:
                        continue

            elif tipo_geracao == 'todos':
                condominios_para_processar = condominios

            if not condominios_para_processar:
                flash('Nenhum condominio encontrado para processar.', 'error')
                return redirect(url_for('gerar_notas'))

            global progress_data
            with progress_lock:
                progress_data['condominios_para_processar'] = condominios_para_processar

            return redirect(url_for('loading'))

        except Exception as e:
            flash(f'Erro ao gerar notas: {str(e)}', 'error')
            return redirect(url_for('gerar_notas'))

    return redirect(url_for('gerar_notas'))

@app.route('/loading')
def loading():
    """Tela de loading com progresso em tempo real"""
    return render_template('loading.html')

@app.route('/preparar_geracao', methods=['POST'])
def preparar_geracao():
    """Prepara dados para geracao via modal"""
    global progress_data

    try:
        condominios = obter_condominios_processados()
        tipo_geracao = request.form.get('tipo_geracao')

        condominios_para_processar = []

        if tipo_geracao == 'unico':
            codigo = request.form.get('codigo')
            if not codigo:
                return jsonify({'error': 'Por favor, selecione um condominio.'}), 400

            cond_encontrado = next((c for c in condominios if c['codigo'] == codigo), None)
            if cond_encontrado:
                condominios_para_processar = [cond_encontrado]
            else:
                return jsonify({'error': 'Condominio nao encontrado.'}), 400

        elif tipo_geracao == 'intervalo':
            inicio = request.form.get('condominio_inicio')
            fim = request.form.get('condominio_fim')

            if not inicio or not fim:
                return jsonify({'error': 'Informe o intervalo de condominios.'}), 400

            inicio_int = int(inicio)
            fim_int = int(fim)

            for c in condominios:
                try:
                    codigo_int = int(c['codigo'])
                    if inicio_int <= codigo_int <= fim_int:
                        condominios_para_processar.append(c)
                except ValueError:
                    continue

        elif tipo_geracao == 'todos':
            condominios_para_processar = condominios

        if not condominios_para_processar:
            return jsonify({'error': 'Nenhum condominio encontrado para processar.'}), 400

        with progress_lock:
            progress_data['condominios_para_processar'] = condominios_para_processar

        return jsonify({
            'success': True,
            'message': f'{len(condominios_para_processar)} condominio(s) preparado(s)',
            'count': len(condominios_para_processar)
        }), 200

    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/iniciar_geracao', methods=['POST'])
def iniciar_geracao():
    """Inicia o processamento em background"""
    global progress_data

    try:
        with progress_lock:
            if progress_data.get('status') == 'running':
                return jsonify({'error': 'Processamento ja em andamento'}), 400

            condominios_para_processar = progress_data.get('condominios_para_processar', [])

        if not condominios_para_processar:
            return jsonify({'error': 'Nenhum condominio para processar'}), 400

        with progress_lock:
            progress_data['status'] = 'starting'

        thread = Thread(target=processar_geracao_pdfs, args=(condominios_para_processar,))
        thread.daemon = True
        thread.start()

        return jsonify({'message': 'Processamento iniciado'}), 200

    except Exception as e:
        return jsonify({'error': str(e)}), 500

@app.route('/files/<path:filename>')
def download_file(filename):
    """Serve arquivos gerados para download"""
    try:
        return send_file(os.path.join('files', filename), as_attachment=True)
    except FileNotFoundError:
        return "Arquivo nao encontrado", 404
    except Exception as e:
        return f"Erro ao baixar arquivo: {str(e)}", 500

def gerar_excel_ahreas(condominios_processados, mes_competencia=None):
    """Gera arquivo Excel no formato para importacao no sistema financeiro"""
    try:
        data_cadastro = datetime.now().strftime('%d/%m/%Y')

        if mes_competencia:
            mes_nome = mes_competencia
        else:
            meses_pt = {
                1: 'janeiro', 2: 'fevereiro', 3: 'marco', 4: 'abril',
                5: 'maio', 6: 'junho', 7: 'julho', 8: 'agosto',
                9: 'setembro', 10: 'outubro', 11: 'novembro', 12: 'dezembro'
            }
            mes_nome = meses_pt[datetime.now().month]

        nome_arquivo = f'importacao_{mes_nome}.xlsx'
        caminho_arquivo = os.path.join('files', 'notas', nome_arquivo)

        if os.path.exists(caminho_arquivo):
            try:
                os.remove(caminho_arquivo)
            except PermissionError:
                timestamp = datetime.now().strftime('%H%M%S')
                nome_arquivo = f'importacao_{mes_nome}_{timestamp}.xlsx'
                caminho_arquivo = os.path.join('files', 'notas', nome_arquivo)

        dados_excel = []

        for resultado in condominios_processados:
            if resultado.get('status') == 'sucesso':
                codigo_original = resultado['codigo']
                codigo_4_digitos = str(int(codigo_original)).zfill(4)

                quantidade_total = float(resultado.get('quantidade_total', 0))
                quantidade_formatada = f"{quantidade_total:.2f}".replace('.', ',')

                dados_excel.append({
                    'Data de cadastro': data_cadastro,
                    'Cod. Condominio': codigo_4_digitos,
                    'Cod. Servico': '15,00',
                    'Qtde. Valor': quantidade_formatada,
                    'Historico': 'DESPESAS COM COPIAS/IMPRESSOES',
                    'Cod. Bloco': '0'
                })

        if not dados_excel:
            return False, "Nenhum dado para gerar Excel"

        df = pd.DataFrame(dados_excel)

        with pd.ExcelWriter(caminho_arquivo, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Importacao', index=False)

            workbook = writer.book
            worksheet = writer.sheets['Importacao']

            for row in range(2, len(df) + 2):
                cell_codigo = worksheet.cell(row=row, column=2)
                cell_codigo.value = str(cell_codigo.value).zfill(4)
                cell_codigo.number_format = '@'

                cell_bloco = worksheet.cell(row=row, column=6)
                cell_bloco.value = '0'
                cell_bloco.number_format = '@'

            header_font = Font(bold=True, color='FFFFFF')
            header_fill = PatternFill(start_color='366092', end_color='366092', fill_type='solid')
            header_alignment = Alignment(horizontal='center', vertical='center')

            for col_num, column_title in enumerate(df.columns, 1):
                cell = worksheet.cell(row=1, column=col_num)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment

            column_widths = {
                'A': 18, 'B': 18, 'C': 15,
                'D': 15, 'E': 35, 'F': 12
            }

            for col_letter, width in column_widths.items():
                worksheet.column_dimensions[col_letter].width = width

            for row in worksheet.iter_rows(min_row=2, max_row=len(df)+1):
                for cell in row:
                    cell.alignment = Alignment(horizontal='center', vertical='center')

        return True, caminho_arquivo

    except Exception as e:
        return False, str(e)

def gerar_pdf_reportlab(dados_empresa, dados_codigo, total_codigo, output_path):
    """Gera PDF usando ReportLab seguindo o formato da nota"""
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.units import cm
        from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT

        doc = SimpleDocTemplate(output_path, pagesize=A4, topMargin=1*cm, bottomMargin=1*cm)
        elements = []
        styles = getSampleStyleSheet()

        empresa_style = ParagraphStyle('EmpresaStyle', parent=styles['Normal'],
                                     fontSize=12, spaceAfter=3, leading=14)
        header_style = ParagraphStyle('HeaderStyle', parent=styles['Heading1'],
                                    fontSize=14, alignment=TA_CENTER, spaceAfter=10)

        # Logo
        logo_element = None
        try:
            logo_path = os.path.join(os.path.dirname(__file__), 'static', 'logo.png')
            if os.path.exists(logo_path):
                logo_element = Image(logo_path, width=2.5*cm, height=2.5*cm)
        except Exception as e:
            print(f"Erro ao carregar logo: {e}")

        # Cabecalho com informacoes da empresa
        empresa_texto = f'''<b>{EMPRESA_CONFIG["nome"]}</b><br/>
                         {EMPRESA_CONFIG["endereco"]} - {EMPRESA_CONFIG["cep"]}<br/>
                         {EMPRESA_CONFIG["cidade"]} - {EMPRESA_CONFIG["estado"]}<br/>
                         Tel.: {EMPRESA_CONFIG["telefone"]} - {EMPRESA_CONFIG["email"]}'''

        if logo_element:
            empresa_content_data = [[
                logo_element,
                Paragraph(empresa_texto, empresa_style)
            ]]
            empresa_subtable = Table(empresa_content_data, colWidths=[3*cm, 9*cm])
            empresa_subtable.setStyle(TableStyle([
                ('VALIGN', (0,0), (-1,-1), 'TOP'),
                ('LEFTPADDING', (0,0), (0,0), 0),
                ('RIGHTPADDING', (0,0), (0,0), 5),
            ]))

            header_data = [[
                empresa_subtable,
                Paragraph('<b>NOTA DE REEMBOLSO DE<br/>COPIAS</b>', header_style)
            ]]
        else:
            header_data = [[
                Paragraph(empresa_texto, empresa_style),
                Paragraph('<b>NOTA DE REEMBOLSO DE<br/>COPIAS</b>', header_style)
            ]]

        header_table = Table(header_data, colWidths=[12*cm, 6*cm])
        header_table.setStyle(TableStyle([
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('GRID', (0,0), (-1,-1), 2, colors.black),
            ('PADDING', (0,0), (-1,-1), 10),
        ]))
        elements.append(header_table)

        # Informacoes do cliente
        cliente_data = [[
            Paragraph(f'''<b>Cliente:</b> {dados_empresa.get("cliente", "")}<br/>
                      <b>CNPJ:</b> {dados_empresa.get("cnpj", "")}<br/>
                      <b>Endereco:</b> {dados_empresa.get("endereco", "")}<br/>
                      <b>Cidade:</b> {dados_empresa.get("cidade", "")}<br/>
                      <b>Estado:</b> {dados_empresa.get("estado", "")}''', empresa_style),
            Paragraph(f'''<b>Data de Emissao</b><br/>
                      {dados_empresa.get("data_emissao", datetime.now().strftime('%d/%m/%Y'))}<br/><br/>
                      <b>Competencia</b><br/>
                      {dados_empresa.get("competencia", "")}''',
                     ParagraphStyle('DataStyle', parent=styles['Normal'],
                                  fontSize=10, alignment=TA_CENTER))
        ]]

        cliente_table = Table(cliente_data, colWidths=[12*cm, 6*cm])
        cliente_table.setStyle(TableStyle([
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('GRID', (0,0), (-1,-1), 2, colors.black),
            ('PADDING', (0,0), (-1,-1), 10),
        ]))
        elements.append(cliente_table)

        elements.append(Spacer(1, 0.3*cm))

        # Tabela de despesas
        despesas_data = [['DESCRICAO DAS DESPESAS', 'QUANTIDADE', 'VALOR']]

        for item in dados_codigo:
            despesas_data.append([
                item.get('comentario', item.get('descricao', 'N/A')),
                str(item.get('quantidade', 0)),
                item.get('valor', 'R$ 0,00')
            ])

        total_quantidade = sum(int(item.get('quantidade', 0)) for item in dados_codigo)
        despesas_data.append(['TOTAL', str(total_quantidade), total_codigo])

        despesas_table = Table(despesas_data, colWidths=[12*cm, 3*cm, 3*cm])
        despesas_table.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.lightgrey),
            ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
            ('FONTSIZE', (0,0), (-1,0), 11),
            ('ALIGN', (0,0), (-1,0), 'LEFT'),
            ('ALIGN', (1,0), (1,0), 'CENTER'),
            ('ALIGN', (-1,0), (-1,0), 'RIGHT'),
            ('FONTNAME', (0,1), (-1,-2), 'Helvetica'),
            ('FONTSIZE', (0,1), (-1,-2), 10),
            ('ALIGN', (0,1), (0,-1), 'LEFT'),
            ('ALIGN', (1,1), (1,-1), 'CENTER'),
            ('ALIGN', (-1,1), (-1,-1), 'RIGHT'),
            ('BACKGROUND', (0,-1), (-1,-1), colors.lightgrey),
            ('FONTNAME', (0,-1), (-1,-1), 'Helvetica-Bold'),
            ('ALIGN', (0,-1), (0,-1), 'RIGHT'),
            ('GRID', (0,0), (-1,-1), 1, colors.black),
            ('PADDING', (0,0), (-1,-1), 8),
        ]))

        elements.append(despesas_table)
        doc.build(elements)

        return True, "PDF gerado com ReportLab"

    except Exception as e:
        return False, f"Erro ReportLab: {str(e)}"

@app.route('/cancelar_geracao', methods=['POST'])
def cancelar_geracao():
    """Cancela o processamento em andamento"""
    global progress_data

    try:
        with progress_lock:
            if progress_data.get('status') == 'running':
                progress_data['cancelled'] = True
                progress_data['status'] = 'cancelled'
                progress_data['message'] = 'Processamento cancelado pelo usuario'
                return jsonify({'success': True, 'message': 'Cancelamento solicitado'}), 200
            else:
                return jsonify({'error': 'Nenhum processamento em andamento'}), 400
    except Exception as e:
        return jsonify({'error': str(e)}), 500

# ============================================================================
# API ENDPOINTS PARA INTEGRACAO COM ORQUESTRADOR
# ============================================================================

def verificar_jwt_token():
    """Verifica e valida o token JWT"""
    auth_header = request.headers.get('Authorization', '')
    if not auth_header.startswith('Bearer '):
        return False, "Token JWT ausente"

    token = auth_header.split(' ')[1]
    try:
        jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALG])
        return True, "Token valido"
    except jwt.ExpiredSignatureError:
        return False, "Token expirado"
    except jwt.InvalidTokenError:
        return False, "Token invalido"
    except Exception as e:
        return False, f"Erro na validacao: {str(e)}"

@app.route('/api/copias/health', methods=['GET'])
def health():
    """Health check para o orquestrador"""
    return jsonify({"status": "online", "service": "copias_robo"}), 200

@app.route('/gerar-token', methods=['GET'])
def gerar_token():
    """Gera token JWT para autenticacao"""
    payload = {
        "exp": datetime.utcnow() + datetime.timedelta(hours=24),
        "iat": datetime.utcnow(),
        "sub": "orquestrador",
        "service": "copias_robo"
    }
    token = jwt.encode(payload, JWT_SECRET, algorithm=JWT_ALG)
    return jsonify({
        "token": token,
        "expires_in": 86400,
        "service": "copias_robo"
    })

@app.route('/api/copias/executar', methods=['POST'])
def copias():
    """
    API unica que executa todo o processo:
    1. Extracao de dados PaperCut
    2. Geracao de PDFs
    3. Backup Google Drive

    Parametros esperados (JSON):
    {
        "mes": 8,
        "ano": 2024,
        "dia_final": 25 (opcional),
        "tipo_geracao": "todos|unico|intervalo",
        "codigo": "019" (se tipo_geracao = unico),
        "condominio_inicio": "001" (se tipo_geracao = intervalo),
        "condominio_fim": "100" (se tipo_geracao = intervalo),
        "gerar_pdfs": true|false (padrao: true),
        "fazer_backup": true|false (padrao: true)
    }
    """

    params = request.get_json() or {}
    mes = params.get('mes')
    ano = params.get('ano')
    dia_final = params.get('dia_final')
    tipo_geracao = params.get('tipo_geracao', 'todos')
    codigo = params.get('codigo')
    condominio_inicio = params.get('condominio_inicio')
    condominio_fim = params.get('condominio_fim')
    gerar_pdfs = params.get('gerar_pdfs', True)
    fazer_backup = params.get('fazer_backup', True)

    if not mes or not ano:
        return jsonify({
            "erro": "Parametros 'mes' e 'ano' sao obrigatorios",
            "status": "error"
        }), 400

    try:
        mes = int(mes)
        ano = int(ano)
        if not (1 <= mes <= 12):
            raise ValueError("Mes deve estar entre 1 e 12")
        if not (2020 <= ano <= 2030):
            raise ValueError("Ano deve estar entre 2020 e 2030")
    except ValueError as e:
        return jsonify({"erro": f"Parametros invalidos: {str(e)}", "status": "error"}), 400

    resultado = {
        "status": "iniciado",
        "etapas": {
            "extracao_papercut": {"status": "pendente"},
            "geracao_pdfs": {"status": "pendente"},
            "backup_drive": {"status": "pendente"}
        },
        "parametros": params
    }

    try:
        # ETAPA 1: EXTRACAO PAPERCUT
        resultado["etapas"]["extracao_papercut"]["status"] = "executando"

        meses_abrev = {
            1: 'jan', 2: 'fev', 3: 'mar', 4: 'abr',
            5: 'mai', 6: 'jun', 7: 'jul', 8: 'ago',
            9: 'set', 10: 'out', 11: 'nov', 12: 'dez'
        }

        if dia_final is None or dia_final == '':
            _, ultimo_dia = calendar.monthrange(ano, mes)
        else:
            ultimo_dia = int(dia_final)
            _, max_dia = calendar.monthrange(ano, mes)
            if ultimo_dia > max_dia:
                return jsonify({
                    "erro": f"O mes {mes}/{ano} tem apenas {max_dia} dias.",
                    "status": "error"
                }), 400

        data_inicial = f"01 {meses_abrev[mes]} {ano}"
        data_final = f"{ultimo_dia:02d} {meses_abrev[mes]} {ano}"

        if os.path.exists('files/dados_processados.json'):
            os.remove('files/dados_processados.json')

        papercut = PaperCutApp()
        sucesso_extracao, mensagem_extracao = papercut.executar_extracao(data_inicial, data_final)

        if not sucesso_extracao:
            resultado["etapas"]["extracao_papercut"]["status"] = "erro"
            resultado["etapas"]["extracao_papercut"]["erro"] = mensagem_extracao
            resultado["status"] = "erro"
            return jsonify(resultado), 500

        resultado["etapas"]["extracao_papercut"]["status"] = "concluido"

        # ETAPA 2: GERACAO DE PDFs
        if gerar_pdfs:
            resultado["etapas"]["geracao_pdfs"]["status"] = "executando"

            condominios = obter_condominios_processados()
            if not condominios:
                resultado["etapas"]["geracao_pdfs"]["status"] = "erro"
                resultado["status"] = "erro"
                return jsonify(resultado), 500

            condominios_para_processar = condominios  # Simplificado para portfolio

            thread = threading.Thread(
                target=processar_geracao_pdfs,
                args=(condominios_para_processar, mes, ano)
            )
            thread.start()
            thread.join()

            global progress_data
            with progress_lock:
                if progress_data.get('status') == 'completed':
                    resultado["etapas"]["geracao_pdfs"]["status"] = "concluido"
                    resultado["etapas"]["geracao_pdfs"]["pdfs_gerados"] = len(progress_data.get('results', []))

        resultado["status"] = "concluido"
        return jsonify(resultado), 200

    except Exception as e:
        resultado["status"] = "erro"
        resultado["erro_geral"] = str(e)
        return jsonify(resultado), 500

if __name__ == '__main__':
    app.run(debug=False, port=int(os.environ.get('FLASK_PORT', 3510)))
