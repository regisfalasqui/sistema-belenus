# -*- coding: utf-8 -*-
"""
SISTEMA BELENUS - Processador de Pedidos PDF
Converte PDFs de Ordens de Compra em planilhas Excel formatadas,
cruzando dados com o catálogo fixo de produtos Belenus.
"""

import os
import re
import json
import uuid
from datetime import datetime
from flask import Flask, render_template, request, jsonify, send_file
import openpyxl
import pdfplumber
import pandas as pd

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max

# Caminhos
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, 'data')
UPLOADS_DIR = os.path.join(BASE_DIR, 'uploads')
EXPORTS_DIR = os.path.join(BASE_DIR, 'exports')
CATALOGO_PATH = os.path.join(DATA_DIR, 'catalogo_belenus.xlsx')

# Garantir diretórios
for d in [DATA_DIR, UPLOADS_DIR, EXPORTS_DIR]:
    os.makedirs(d, exist_ok=True)

# ============================================================
# CACHE DO CATÁLOGO - carregado uma vez na memória
# ============================================================
_catalogo_cache = None

def carregar_catalogo():
    """Carrega a planilha catálogo fixa em um dicionário para busca rápida."""
    global _catalogo_cache
    if _catalogo_cache is not None:
        return _catalogo_cache

    _catalogo_cache = {}
    if not os.path.exists(CATALOGO_PATH):
        return _catalogo_cache

    wb = openpyxl.load_workbook(CATALOGO_PATH, read_only=True)
    ws = wb.active
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[0] is not None:
            codigo = str(row[0]).strip()
            _catalogo_cache[codigo] = {
                'codigo': codigo,
                'descricao': str(row[1]).strip() if row[1] else '',
                'qtd_embalagem': row[2] if row[2] else '',
                'unidade_medida': str(row[3]).strip() if row[3] else '',
                'peso': row[4] if row[4] else '',
                'codigo_barras': str(row[5]).strip() if row[5] else '',
                'ncm': str(row[6]).strip() if row[6] else '',
            }
    wb.close()
    print(f"[INFO] Catálogo carregado: {len(_catalogo_cache)} produtos")
    return _catalogo_cache


def recarregar_catalogo():
    """Força recarregar o catálogo."""
    global _catalogo_cache
    _catalogo_cache = None
    return carregar_catalogo()


# ============================================================
# PARSER DE PDF
# ============================================================
def _agrupar_celulas_pagina(chars, x_split_forn=61.5):
    """Agrupa caracteres do PDF na ordem do fluxo em células individuais."""
    runs = []
    cur = []
    for c in chars:
        if not cur:
            cur = [c]
            continue
        prev = cur[-1]
        cross_col = (prev['x0'] < x_split_forn <= c['x0'])
        if (
            abs(c['top'] - prev['top']) > 2.0
            or c['x0'] < prev['x0'] - 1.0
            or (c['x0'] - prev['x1']) > 3.5
            or cross_col
        ):
            runs.append(cur)
            cur = [c]
        else:
            cur.append(c)
    if cur:
        runs.append(cur)

    celulas = []
    for r in runs:
        txt = ''.join(c['text'] for c in r).strip()
        if txt:
            celulas.append({
                'x0': r[0]['x0'],
                'top': r[0]['top'],
                'text': txt,
            })
    return celulas


def _detectar_limites_colunas(celulas):
    """Detecta as coordenadas horizontais das colunas da tabela a partir do cabeçalho."""
    header_top = None
    for c in celulas:
        if c['text'] in ('Cód', 'Cod', 'CÓD', 'COD', 'Cód Forn', 'Cod Forn', 'CÓD FORN', 'COD FORN'):
            header_top = c['top']
            break
    if header_top is None:
        return None

    linha_header = [c for c in celulas if abs(c['top'] - header_top) <= 3.0]
    x_cod_forn = next((c['x0'] for c in linha_header if c['text'].startswith(('Cód', 'Cod', 'CÓD', 'COD')) and 'Código' not in c['text']), None)
    x_codigo = next((c['x0'] for c in linha_header if c['text'].startswith(('Código', 'Codigo', 'CÓDIGO', 'CODIGO'))), None)
    x_desc = next((c['x0'] for c in linha_header if c['text'].startswith(('Descrição', 'Descricao', 'DESCRI'))), None)
    x_entrega = next((c['x0'] for c in linha_header if c['text'].startswith(('Entrega', 'ENTREGA'))), None)
    x_un = next((c['x0'] for c in linha_header if c['text'].upper() == 'UN'), None)
    x_qtde = next((c['x0'] for c in linha_header if c['text'].startswith(('Qtde', 'Qtd', 'QTDE', 'QTD'))), None)

    if x_cod_forn is None or x_codigo is None:
        return None

    return {
        'header_top': header_top,
        'x_split_forn': x_cod_forn - 0.7,
        'x_cod_end': x_codigo - 0.6,
        'x_desc_start': (x_desc - 3.0) if x_desc is not None else (x_codigo + 55.0),
        'x_entrega_start': (x_entrega - 5.0) if x_entrega is not None else 415.0,
        'x_un_start': (x_un - 5.0) if x_un is not None else 468.0,
        'x_qtde_start': (x_qtde - 15.0) if x_qtde is not None else 499.0,
        'x_qtde_end': (x_qtde + 40.0) if x_qtde is not None else 555.0,
    }


def extrair_itens_pdf(pdf_path):
    """
    Extrai itens de um PDF de Ordem de Compra (suporta múltiplas páginas).
    Usa as células em ordem de fluxo de `page.chars` para evitar números de item
    grudados (>= 10) e sobreposição entre Cód Forn, Código e Descrição.
    """
    itens = []
    num_pedido = ''
    limites = None

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text() or ''
            if text and not num_pedido:
                match = re.search(r'ORDEM DE COMPRA\s*[-–]\s*N[º°]\s*([\d.]+)', text)
                if match:
                    num_pedido = match.group(1).replace('.', '')

            if not page.chars:
                continue

            # Detectar cabeçalho na página (ou reutilizar limites da página anterior)
            celulas_raw = _agrupar_celulas_pagina(
                page.chars,
                limites['x_split_forn'] if limites else 61.5
            )
            novos_limites = _detectar_limites_colunas(celulas_raw)
            if novos_limites:
                limites = novos_limites
                if abs(limites['x_split_forn'] - 61.5) > 0.5:
                    celulas_raw = _agrupar_celulas_pagina(page.chars, limites['x_split_forn'])
                y_inicio = limites['header_top'] + 3.0
            elif limites:
                y_inicio = 0.0
            else:
                continue

            # Limite inferior (rodapé)
            footer_tops = [
                c['top'] for c in celulas_raw
                if c['top'] > y_inicio and any(
                    c['text'].startswith(k)
                    for k in ('Obs:', 'Dados do comprador', 'COMPRADOR:', 'Total Produtos:', 'Total Geral:')
                )
            ]
            y_fim = min(footer_tops) - 2.0 if footer_tops else float('inf')

            # Identificar âncoras de itens (número sequencial na coluna # + data na linha)
            ancoras = []
            for c in celulas_raw:
                if (
                    y_inicio <= c['top'] < y_fim
                    and c['x0'] < limites['x_split_forn']
                    and c['text'].isdigit()
                ):
                    linha = [r for r in celulas_raw if abs(r['top'] - c['top']) <= 2.5]
                    if any(re.search(r'\d{2}/\d{2}/\d{4}', r['text']) for r in linha):
                        ancoras.append(c)

            ancoras.sort(key=lambda c: c['top'])

            for idx, anc in enumerate(ancoras):
                item_top = anc['top']
                prox_top = ancoras[idx + 1]['top'] - 2.5 if idx + 1 < len(ancoras) else y_fim
                linha = [r for r in celulas_raw if abs(r['top'] - item_top) <= 2.5]

                cod_forn = next(
                    (r['text'] for r in linha if limites['x_split_forn'] <= r['x0'] < limites['x_cod_end']),
                    ''
                ).strip()
                if not cod_forn:
                    continue

                un = next(
                    (r['text'] for r in linha if limites['x_un_start'] <= r['x0'] < limites['x_qtde_start']),
                    ''
                ).strip()

                qtde_raw = next(
                    (r['text'] for r in linha if limites['x_qtde_start'] <= r['x0'] < limites['x_qtde_end']),
                    ''
                ).strip()
                qtde = qtde_raw.replace('.', '').replace(',', '.') if qtde_raw else ''

                # Descrição na linha principal + linhas de continuação até o próximo item
                desc_partes = [
                    r['text'] for r in sorted(celulas_raw, key=lambda r: (r['top'], r['x0']))
                    if (item_top - 2.5) <= r['top'] < prox_top
                    and limites['x_desc_start'] <= r['x0'] < limites['x_entrega_start']
                ]
                descricao = ' '.join(desc_partes).strip()

                itens.append({
                    'seq': int(anc['text']),
                    'cod_forn': cod_forn,
                    'descricao': descricao,
                    'un': un,
                    'qtde': qtde,
                    'num_pedido': num_pedido,
                })

    return itens, num_pedido


# ============================================================
# ARMAZENAMENTO DA PLANILHA PRINCIPAL (em memória + JSON)
# ============================================================
DADOS_PATH = os.path.join(DATA_DIR, 'dados_planilha.json')
COFEMA_DADOS_PATH = os.path.join(DATA_DIR, 'dados_cofema.json')
OVD_DADOS_PATH = os.path.join(DATA_DIR, 'dados_ovd.json')

def _carregar_json(path):
    """Carrega lista de registros de um arquivo JSON."""
    if os.path.exists(path):
        with open(path, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []

def _salvar_json(path, dados):
    """Salva lista de registros em um arquivo JSON."""
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)

def carregar_dados():
    """Carrega os dados da planilha principal do arquivo JSON."""
    return _carregar_json(DADOS_PATH)

def salvar_dados(dados):
    """Salva os dados da planilha principal no arquivo JSON."""
    _salvar_json(DADOS_PATH, dados)

def limpar_dados():
    """Limpa todos os dados da planilha principal."""
    salvar_dados([])


# ============================================================
# ROTAS
# ============================================================
@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/catalogo/info')
def catalogo_info():
    """Retorna informações sobre o catálogo fixo."""
    catalogo = carregar_catalogo()
    return jsonify({
        'total_produtos': len(catalogo),
        'arquivo': os.path.basename(CATALOGO_PATH) if os.path.exists(CATALOGO_PATH) else 'Não encontrado',
        'existe': os.path.exists(CATALOGO_PATH),
    })


@app.route('/api/catalogo/atualizar', methods=['POST'])
def catalogo_atualizar():
    """Atualiza a planilha catálogo fixa."""
    if 'arquivo' not in request.files:
        return jsonify({'erro': 'Nenhum arquivo enviado'}), 400

    arquivo = request.files['arquivo']
    if not arquivo.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'erro': 'Apenas arquivos Excel (.xlsx) são aceitos'}), 400

    arquivo.save(CATALOGO_PATH)
    catalogo = recarregar_catalogo()
    return jsonify({
        'sucesso': True,
        'mensagem': f'Catálogo atualizado com {len(catalogo)} produtos',
        'total_produtos': len(catalogo),
    })


@app.route('/api/pdf/processar', methods=['POST'])
def processar_pdf():
    """Processa um ou mais PDFs e adiciona os itens à planilha principal."""
    if 'arquivos' not in request.files:
        return jsonify({'erro': 'Nenhum arquivo enviado'}), 400

    arquivos = request.files.getlist('arquivos')
    catalogo = carregar_catalogo()
    dados_atuais = carregar_dados()

    total_itens = 0
    total_encontrados = 0
    total_nao_encontrados = 0
    nao_encontrados = []
    pedidos_processados = []

    for arquivo in arquivos:
        if not arquivo.filename.lower().endswith('.pdf'):
            continue

        # Salvar temporariamente
        temp_path = os.path.join(UPLOADS_DIR, f'temp_{uuid.uuid4().hex}.pdf')
        arquivo.save(temp_path)

        try:
            itens, num_pedido = extrair_itens_pdf(temp_path)
            pedidos_processados.append(num_pedido or arquivo.filename)

            for item in itens:
                cod = item['cod_forn']
                info_catalogo = catalogo.get(cod, None)

                # Buscar quantidade da embalagem no catálogo
                qtd_embalagem = ''
                if info_catalogo:
                    qtd_embalagem = info_catalogo.get('qtd_embalagem', '')
                    total_encontrados += 1
                else:
                    total_nao_encontrados += 1
                    if cod not in nao_encontrados:
                        nao_encontrados.append(cod)

                # Montar registro no formato da planilha modelo
                registro = {
                    'codigo_produto_belenus': cod,
                    'codigo_produto_cliente': '',
                    'quantidade_pecas': item['qtde'],
                    'unidade_medida': item['un'],
                    'numero_pedido_cliente': item['num_pedido'],
                    'numero_linha_cliente': str(item['seq']),
                    # Campos extras do catálogo
                    'descricao': item['descricao'],
                    'qtd_embalagem': qtd_embalagem,
                    'descricao_catalogo': info_catalogo['descricao'] if info_catalogo else '',
                    'encontrado_catalogo': info_catalogo is not None,
                }
                dados_atuais.append(registro)
                total_itens += 1

        finally:
            # Remover arquivo temporário
            if os.path.exists(temp_path):
                os.remove(temp_path)

    salvar_dados(dados_atuais)

    return jsonify({
        'sucesso': True,
        'total_itens_adicionados': total_itens,
        'total_encontrados_catalogo': total_encontrados,
        'total_nao_encontrados': total_nao_encontrados,
        'nao_encontrados': nao_encontrados,
        'pedidos_processados': pedidos_processados,
        'total_registros_planilha': len(dados_atuais),
    })


@app.route('/api/dados')
def obter_dados():
    """Retorna os dados da planilha principal."""
    dados = carregar_dados()
    return jsonify({'dados': dados, 'total': len(dados)})


@app.route('/api/dados/limpar', methods=['POST'])
def limpar_planilha():
    """Limpa todos os dados da planilha principal."""
    limpar_dados()
    return jsonify({'sucesso': True, 'mensagem': 'Planilha limpa com sucesso'})


@app.route('/api/dados/excluir', methods=['POST'])
def excluir_registro():
    """Exclui um registro específico por índice."""
    indice = request.json.get('indice')
    if indice is None:
        return jsonify({'erro': 'Índice não informado'}), 400

    dados = carregar_dados()
    if 0 <= indice < len(dados):
        removido = dados.pop(indice)
        salvar_dados(dados)
        return jsonify({
            'sucesso': True,
            'mensagem': f'Registro {removido["codigo_produto_belenus"]} removido',
            'total': len(dados),
        })
    return jsonify({'erro': 'Índice inválido'}), 400


@app.route('/api/exportar')
def exportar_excel():
    """Exporta os dados no formato da planilha modelo (Excel)."""
    dados = carregar_dados()
    if not dados:
        return jsonify({'erro': 'Nenhum dado para exportar'}), 400

    # Criar planilha no formato modelo
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Plan1'

    # Cabeçalhos (exatamente como na planilha modelo)
    headers = [
        'Código Produto Belenus ',
        'Código Produto Cliente ',
        'Quantidade / Peças',
        'Unidade Medida',
        'Número Do Pedido Cliente ',
        'Número Da Linha Cliente ',
    ]

    # Estilo dos cabeçalhos
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    header_font = Font(name='Calibri', bold=True, size=11)
    header_fill = PatternFill(start_color='4472C4', end_color='4472C4', fill_type='solid')
    header_font_white = Font(name='Calibri', bold=True, size=11, color='FFFFFF')
    thin_border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin'),
    )

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font_white
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = thin_border

    # Dados
    for row_idx, item in enumerate(dados, 2):
        ws.cell(row=row_idx, column=1, value=item.get('codigo_produto_belenus', ''))
        ws.cell(row=row_idx, column=2, value=item.get('codigo_produto_cliente', ''))

        # Quantidade da Embalagem vinda do CATÁLOGO (não do PDF)
        qtd_emb = item.get('qtd_embalagem', '')
        try:
            qtd_emb_num = float(str(qtd_emb).replace(',', '.'))
            if qtd_emb_num == int(qtd_emb_num):
                qtd_emb_num = int(qtd_emb_num)
            ws.cell(row=row_idx, column=3, value=qtd_emb_num)
        except (ValueError, TypeError):
            ws.cell(row=row_idx, column=3, value=qtd_emb)

        ws.cell(row=row_idx, column=4, value=item.get('unidade_medida', ''))
        ws.cell(row=row_idx, column=5, value=item.get('numero_pedido_cliente', ''))
        ws.cell(row=row_idx, column=6, value=item.get('numero_linha_cliente', ''))

        # Estilizar dados
        for col in range(1, 7):
            cell = ws.cell(row=row_idx, column=col)
            cell.border = thin_border
            cell.font = Font(name='Calibri', size=11)

    # Ajustar largura das colunas
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 25
    ws.column_dimensions['C'].width = 20
    ws.column_dimensions['D'].width = 18
    ws.column_dimensions['E'].width = 25
    ws.column_dimensions['F'].width = 25

    # Salvar
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f'Pedido_Belenus_{timestamp}.xlsx'
    filepath = os.path.join(EXPORTS_DIR, filename)
    wb.save(filepath)

    return send_file(
        filepath,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


@app.route('/api/pdf/apagar', methods=['POST'])
def apagar_pdfs():
    """Apaga todos os PDFs da pasta uploads."""
    count = 0
    for f in os.listdir(UPLOADS_DIR):
        if f.lower().endswith('.pdf'):
            os.remove(os.path.join(UPLOADS_DIR, f))
            count += 1
    return jsonify({'sucesso': True, 'mensagem': f'{count} PDF(s) apagado(s)'})


@app.route('/api/catalogo/buscar/<codigo>')
def buscar_catalogo(codigo):
    """Busca um código no catálogo."""
    catalogo = carregar_catalogo()
    info = catalogo.get(codigo)
    if info:
        return jsonify({'encontrado': True, 'dados': info})
    return jsonify({'encontrado': False})


# ============================================================
# ROTAS COFEMA (Código do Fornecedor + Quantidade)
# ============================================================
@app.route('/api/cofema/processar', methods=['POST'])
def processar_pdf_cofema():
    """Processa um ou mais PDFs no padrão COFEMA (apenas Cód Forn e Quantidade)."""
    if 'arquivos' not in request.files:
        return jsonify({'erro': 'Nenhum arquivo enviado'}), 400

    arquivos = request.files.getlist('arquivos')
    dados_atuais = _carregar_json(COFEMA_DADOS_PATH)

    total_itens = 0
    pedidos_processados = []

    for arquivo in arquivos:
        if not arquivo.filename.lower().endswith('.pdf'):
            continue

        temp_path = os.path.join(UPLOADS_DIR, f'temp_{uuid.uuid4().hex}.pdf')
        arquivo.save(temp_path)

        try:
            itens, num_pedido = extrair_itens_pdf(temp_path)
            pedidos_processados.append(num_pedido or arquivo.filename)

            for item in itens:
                dados_atuais.append({
                    'codigo': item['cod_forn'],
                    'quantidade': item['qtde'],
                    'descricao': item['descricao'],
                    'numero_pedido': item['num_pedido'],
                    'linha': str(item['seq']),
                })
                total_itens += 1
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)

    _salvar_json(COFEMA_DADOS_PATH, dados_atuais)

    return jsonify({
        'sucesso': True,
        'total_itens_adicionados': total_itens,
        'pedidos_processados': pedidos_processados,
        'total_registros_planilha': len(dados_atuais),
    })


@app.route('/api/cofema/dados')
def obter_dados_cofema():
    """Retorna todos os registros da planilha COFEMA."""
    dados = _carregar_json(COFEMA_DADOS_PATH)
    return jsonify({'dados': dados, 'total': len(dados)})


@app.route('/api/cofema/dados/limpar', methods=['POST'])
def limpar_dados_cofema_route():
    """Limpa todos os registros da planilha COFEMA."""
    _salvar_json(COFEMA_DADOS_PATH, [])
    return jsonify({'sucesso': True, 'mensagem': 'Planilha COFEMA limpa com sucesso'})


@app.route('/api/cofema/dados/excluir', methods=['POST'])
def excluir_registro_cofema():
    """Exclui um registro específico da planilha COFEMA por índice."""
    indice = request.json.get('indice')
    if indice is None:
        return jsonify({'erro': 'Índice não informado'}), 400

    dados = _carregar_json(COFEMA_DADOS_PATH)
    if 0 <= indice < len(dados):
        removido = dados.pop(indice)
        _salvar_json(COFEMA_DADOS_PATH, dados)
        return jsonify({
            'sucesso': True,
            'mensagem': f'Registro {removido.get("codigo", "")} removido',
            'total': len(dados),
        })
    return jsonify({'erro': 'Índice inválido'}), 400


@app.route('/api/cofema/exportar')
def exportar_excel_cofema():
    """Exporta os dados COFEMA no modelo simples (Código | Quantidade | Descrição)."""
    dados = _carregar_json(COFEMA_DADOS_PATH)
    if not dados:
        return jsonify({'erro': 'Nenhum dado COFEMA para exportar'}), 400

    from openpyxl.styles import Font

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Plan1'

    fonte = Font(name='Calibri', size=11)

    c1 = ws.cell(row=1, column=1, value='Código')
    c1.font = fonte
    c2 = ws.cell(row=1, column=2, value='Quantidade')
    c2.font = fonte
    c3 = ws.cell(row=1, column=3, value='Descrição')
    c3.font = fonte

    for row_idx, item in enumerate(dados, 2):
        cell_cod = ws.cell(row=row_idx, column=1, value=str(item.get('codigo', '')).strip())
        cell_cod.font = fonte

        qtd_raw = item.get('quantidade', '')
        qtd_val = qtd_raw
        try:
            num = float(str(qtd_raw).replace(',', '.'))
            qtd_val = int(num) if num.is_integer() else num
        except (ValueError, TypeError):
            pass

        cell_qtd = ws.cell(row=row_idx, column=2, value=qtd_val)
        cell_qtd.font = fonte

        cell_desc = ws.cell(row=row_idx, column=3, value=str(item.get('descricao', '')).strip())
        cell_desc.font = fonte

    ws.column_dimensions['A'].width = 14
    ws.column_dimensions['B'].width = 14
    ws.column_dimensions['C'].width = 50

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f'Pedido_COFEMA_{timestamp}.xlsx'
    filepath = os.path.join(EXPORTS_DIR, filename)
    wb.save(filepath)

    return send_file(
        filepath,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


# ============================================================
# ROTAS OVD (Código | Quantidade | Ordem de compra)
# ============================================================
@app.route('/api/ovd/processar', methods=['POST'])
def processar_pdf_ovd():
    """Processa um ou mais PDFs no padrão OVD (Código, Quantidade e Ordem de compra)."""
    if 'arquivos' not in request.files:
        return jsonify({'erro': 'Nenhum arquivo enviado'}), 400

    arquivos = request.files.getlist('arquivos')
    dados_atuais = _carregar_json(OVD_DADOS_PATH)

    total_itens = 0
    pedidos_processados = []

    for arquivo in arquivos:
        if not arquivo.filename.lower().endswith('.pdf'):
            continue

        temp_path = os.path.join(UPLOADS_DIR, f'temp_{uuid.uuid4().hex}.pdf')
        arquivo.save(temp_path)

        try:
            itens, num_pedido = extrair_itens_pdf(temp_path)
            pedidos_processados.append(num_pedido or arquivo.filename)

            for item in itens:
                dados_atuais.append({
                    'codigo': item['cod_forn'],
                    'quantidade': item['qtde'],
                    'ordem_compra': item['num_pedido'],
                    'linha': str(item['seq']),
                })
                total_itens += 1
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)

    _salvar_json(OVD_DADOS_PATH, dados_atuais)

    return jsonify({
        'sucesso': True,
        'total_itens_adicionados': total_itens,
        'pedidos_processados': pedidos_processados,
        'total_registros_planilha': len(dados_atuais),
    })


@app.route('/api/ovd/dados')
def obter_dados_ovd():
    """Retorna todos os registros da planilha OVD."""
    dados = _carregar_json(OVD_DADOS_PATH)
    return jsonify({'dados': dados, 'total': len(dados)})


@app.route('/api/ovd/dados/limpar', methods=['POST'])
def limpar_dados_ovd_route():
    """Limpa todos os registros da planilha OVD."""
    _salvar_json(OVD_DADOS_PATH, [])
    return jsonify({'sucesso': True, 'mensagem': 'Planilha OVD limpa com sucesso'})


@app.route('/api/ovd/dados/excluir', methods=['POST'])
def excluir_registro_ovd():
    """Exclui um registro específico da planilha OVD por índice."""
    indice = request.json.get('indice')
    if indice is None:
        return jsonify({'erro': 'Índice não informado'}), 400

    dados = _carregar_json(OVD_DADOS_PATH)
    if 0 <= indice < len(dados):
        removido = dados.pop(indice)
        _salvar_json(OVD_DADOS_PATH, dados)
        return jsonify({
            'sucesso': True,
            'mensagem': f'Registro {removido.get("codigo", "")} removido',
            'total': len(dados),
        })
    return jsonify({'erro': 'Índice inválido'}), 400


@app.route('/api/ovd/exportar')
def exportar_excel_ovd():
    """Exporta os dados OVD no modelo (Código | Quantidade | Ordem de compra)."""
    dados = _carregar_json(OVD_DADOS_PATH)
    if not dados:
        return jsonify({'erro': 'Nenhum dado OVD para exportar'}), 400

    from openpyxl.styles import Font, Alignment, Border, Side

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Plan1'

    fonte_header = Font(name='Calibri', bold=True, size=11)
    fonte_dado = Font(name='Calibri', size=11)
    alinhamento = Alignment(horizontal='center', vertical='center')
    borda = Border(
        left=Side(style='thin', color='D0D0D0'),
        right=Side(style='thin', color='D0D0D0'),
        top=Side(style='thin', color='D0D0D0'),
        bottom=Side(style='thin', color='D0D0D0'),
    )

    headers = ['Código', 'Quantidade', 'Ordem de compra']
    for col, titulo in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=titulo)
        cell.font = fonte_header
        cell.alignment = alinhamento
        cell.border = borda

    for row_idx, item in enumerate(dados, 2):
        c_cod = ws.cell(row=row_idx, column=1, value=str(item.get('codigo', '')).strip())
        c_cod.font = fonte_dado
        c_cod.alignment = alinhamento
        c_cod.border = borda

        qtd_raw = item.get('quantidade', '')
        qtd_val = qtd_raw
        try:
            num = float(str(qtd_raw).replace(',', '.'))
            qtd_val = int(num) if num.is_integer() else num
        except (ValueError, TypeError):
            pass

        c_qtd = ws.cell(row=row_idx, column=2, value=qtd_val)
        c_qtd.font = fonte_dado
        c_qtd.alignment = alinhamento
        c_qtd.border = borda

        c_oc = ws.cell(row=row_idx, column=3, value=str(item.get('ordem_compra', '')).strip())
        c_oc.font = fonte_dado
        c_oc.alignment = alinhamento
        c_oc.border = borda

    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 16
    ws.column_dimensions['C'].width = 22

    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f'Pedido_OVD_{timestamp}.xlsx'
    filepath = os.path.join(EXPORTS_DIR, filename)
    wb.save(filepath)

    return send_file(
        filepath,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )


if __name__ == '__main__':
    # Pré-carregar catálogo
    print("[SISTEMA BELENUS] Carregando catálogo de produtos...")
    carregar_catalogo()
    port = int(os.environ.get('PORT', 5000))
    debug = os.environ.get('FLASK_DEBUG', 'true').lower() == 'true'
    print("[SISTEMA BELENUS] Sistema pronto!")
    print(f"[SISTEMA BELENUS] Acesse: http://localhost:{port}")
    app.run(host='0.0.0.0', port=port, debug=debug)
