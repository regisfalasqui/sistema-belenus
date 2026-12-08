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
def extrair_itens_pdf(pdf_path):
    """
    Extrai itens de um PDF de Ordem de Compra.
    Retorna lista de dicts com cod_forn, descricao, un, qtde, num_pedido.

    Padrão do PDF:
      # CódForn Código Descrição Entrega UN Qtde Vl_Unit IPI ...
      ex: 2 CHIPCH4.0X40BCCHIPCH4.0X40BCPARAFUSO CHIPBOARD... 30/11/2026 PC 200,00 ...
    O CódForn e Código têm o mesmo valor e ficam GRUDADOS no texto extraído.
    Estratégia: o campo grudado tem o padrão (COD)(COD)(DESCRICAO), então
    detectamos a repetição do código para extrair o código correto.
    """
    itens = []
    num_pedido = ''
    tabela_iniciada = False

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            lines = text.split('\n')

            # Extrair número do pedido
            for line in lines:
                match = re.search(r'ORDEM DE COMPRA\s*[-–]\s*N[º°]\s*([\d.]+)', line)
                if match:
                    num_pedido = match.group(1).replace('.', '')
                    break

            # Encontrar a linha do cabeçalho da tabela
            header_idx = -1
            for idx, line in enumerate(lines):
                if 'Cód Forn' in line or 'Cod Forn' in line or 'CÓD FORN' in line or 'COD FORN' in line:
                    header_idx = idx
                    break

            if header_idx != -1:
                tabela_iniciada = True
                i = header_idx + 1
            elif tabela_iniciada:
                # Páginas seguintes podem não repetir o cabeçalho da tabela
                i = 0
            else:
                continue

            # Processar linhas de itens (começam com número sequencial)
            while i < len(lines):
                line = lines[i].strip()

                # Parar ao encontrar linhas de rodapé
                if any(x in line for x in ['Obs:', 'Dados do comprador', 'COMPRADOR:', 'Total Produtos:', 'Total Geral:']):
                    break

                # Linhas de item começam com um número sequencial
                match = re.match(r'^(\d+)\s+(\S+)', line)
                if match and (header_idx != -1 or re.search(r'\d{2}/\d{2}/\d{4}', line)):
                    seq = match.group(1)
                    rest = line[len(seq):].strip()

                    # -------------------------------------------------------
                    # EXTRAÇÃO DO CÓD FORN
                    # No PDF o texto vem: "COD_FORNCOD_FORN DESCRICAO DATE UN QTD..."
                    # porque CódForn e Código são o mesmo campo.
                    # Estratégia: pegar o primeiro token (bloco sem espaço) e
                    # verificar se ele começa com repetição do próprio prefixo.
                    # Ex: "CHIPCH4.0X40BCCHIPCH4.0X40BCPARAFUSO..."
                    #  → token = "CHIPCH4.0X40BCCHIPCH4.0X40BCPARAFUSO"
                    #  → cod = "CHIPCH4.0X40BC" (metade antes da repetição)
                    # -------------------------------------------------------
                    # Pegar o primeiro token (bloco compacto sem espaço)
                    # Pode estar no formato "COD_FORNCOD_FORN..." (duplicado grudado)
                    tok_match = re.match(r'^(\S+)', rest)
                    if tok_match:
                        token = tok_match.group(1)

                        # ---- Detectar e eliminar código duplicado ----
                        # Percorre possíveis tamanhos do código (de 2 para cima)
                        # e verifica se token[clen:clen+clen] == token[:clen]
                        cod_forn = token  # fallback: token inteiro
                        for clen in range(2, len(token)):
                            prefix = token[:clen]
                            if len(token) >= clen * 2 and token[clen:clen + clen] == prefix:
                                cod_forn = prefix
                                break

                        # Extrair UN e quantidade a partir da data no PDF
                        # Padrão: dd/mm/yyyy UN QTD
                        data_un_qtde = re.search(
                            r'(\d{2}/\d{2}/\d{4})\s+'
                            r'(PC|UND|UN|CX|KG|MT|M2|M|LT|PAR|JG|SC|DZ|GL|RL|CT|TB|PT|FD|BD|GR|CJ|PR|RS|EQ)\s+'
                            r'([\d.,]+)',
                            line
                        )
                        un = ''
                        qtde = ''
                        if data_un_qtde:
                            un = data_un_qtde.group(2)
                            qtde = data_un_qtde.group(3).replace('.', '').replace(',', '.')

                        # Montar descrição: tudo entre o token e a data
                        after_token = rest[len(token):].strip()
                        desc_parts = re.split(r'\d{2}/\d{2}/\d{4}', after_token)
                        descricao = desc_parts[0].strip() if desc_parts else ''

                        # Verificar se a próxima linha é continuação da descrição
                        if i + 1 < len(lines):
                            next_line = lines[i + 1].strip()
                            if (next_line
                                    and not re.match(r'^\d+$', next_line)
                                    and not re.match(r'^\d+\s+\S+', next_line)
                                    and not any(x in next_line for x in
                                                ['Obs:', 'Dados', 'COMPRADOR', 'Total Produtos', 'Total Geral', 'Frete'])):
                                descricao += ' ' + next_line
                                i += 1

                        itens.append({
                            'seq': int(seq),
                            'cod_forn': cod_forn,
                            'descricao': descricao.strip(),
                            'un': un,
                            'qtde': qtde,
                            'num_pedido': num_pedido,
                        })

                i += 1

    return itens, num_pedido


# ============================================================
# ARMAZENAMENTO DA PLANILHA PRINCIPAL (em memória + JSON)
# ============================================================
DADOS_PATH = os.path.join(DATA_DIR, 'dados_planilha.json')

def carregar_dados():
    """Carrega os dados da planilha principal do arquivo JSON."""
    if os.path.exists(DADOS_PATH):
        with open(DADOS_PATH, 'r', encoding='utf-8') as f:
            return json.load(f)
    return []

def salvar_dados(dados):
    """Salva os dados da planilha principal no arquivo JSON."""
    with open(DADOS_PATH, 'w', encoding='utf-8') as f:
        json.dump(dados, f, ensure_ascii=False, indent=2)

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


if __name__ == '__main__':
    # Pré-carregar catálogo
    print("[SISTEMA BELENUS] Carregando catálogo de produtos...")
    carregar_catalogo()
    port = int(os.environ.get('PORT', 5000))
    debug = os.environ.get('FLASK_DEBUG', 'true').lower() == 'true'
    print("[SISTEMA BELENUS] Sistema pronto!")
    print(f"[SISTEMA BELENUS] Acesse: http://localhost:{port}")
    app.run(host='0.0.0.0', port=port, debug=debug)
