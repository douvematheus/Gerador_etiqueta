from docx import Document
from docx.shared import Pt, RGBColor, Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import barcode
from barcode.writer import ImageWriter
import os
import subprocess

# ==============================================================================
# 1. FUNÇÕES AJUDANTES (HELPERS)
# Ferramentas para facilitar tarefas repetitivas (converter medidas, desenhar bordas).
# ==============================================================================

# O Word usa "Pontos" (Pt), nós usamos milímetros (mm). Essa função converte.
def pt_from_mm(mm):
    return mm * 2.83

# Função Avançada: "Hack" para desenhar bordas em células específicas.
# O python-docx não faz isso nativamente, então mexemos no XML do arquivo.
def set_cell_border(cell, top=None, bottom=None, left=None, right=None, color="000000", size=6):
    tcPr = cell._element.get_or_add_tcPr()
    tcBorders = tcPr.find('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tcBorders')
    if tcBorders is not None:
        tcPr.remove(tcBorders)
    tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}></w:tcBorders>')
    
    def add_border(name, enabled, border_color, border_size):
        if not enabled: return
        el = parse_xml(f'<w:{name} {nsdecls("w")} w:val="single" w:sz="{border_size}" w:space="0" w:color="{border_color}"/>')
        tcBorders.append(el)
        
    add_border('top', top, color, size)
    add_border('bottom', bottom, color, size)
    add_border('left', left, color, size)
    add_border('right', right, color, size)
    tcPr.append(tcBorders)

# Outro "Hack": Pinta o fundo da célula (usaremos para o cabeçalho preto).
def set_cell_background(cell, color):
    shading_elm = parse_xml(r'<w:shd {} w:fill="{}"/>'.format(nsdecls('w'), color))
    cell._element.get_or_add_tcPr().append(shading_elm)

# Gera a imagem do código de barras e salva no disco temporariamente.
def generate_barcode(ean_code, filename):
    try:
        ean = barcode.get_barcode_class('ean13')
        barcode_instance = ean(ean_code, writer=ImageWriter())
        barcode_instance.save(filename.replace('.png', ''))
        return filename
    except Exception:
        return None

# Tenta converter o DOCX final para PDF (opcional, mas profissional).
def try_convert_docx_to_pdf(docx_path, pdf_path):
    # Tenta usar LibreOffice (comum em servidores)
    try:
        subprocess.run(['soffice', '--headless', '--convert-to', 'pdf', '--outdir', os.path.dirname(pdf_path) or '.', docx_path], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=20)
        converted = os.path.join(os.path.dirname(pdf_path), os.path.splitext(os.path.basename(docx_path))[0] + '.pdf')
        if os.path.exists(converted):
            if os.path.abspath(converted) != os.path.abspath(pdf_path): os.replace(converted, pdf_path)
            return True
    except Exception: pass
    
    # Tenta usar docx2pdf (funciona se tiver Word instalado no Windows)
    try:
        subprocess.run(['python', '-m', 'docx2pdf', docx_path, pdf_path], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=20)
        if os.path.exists(pdf_path): return True
    except Exception: pass
    return False


# ==============================================================================
# 2. FUNÇÃO PRINCIPAL (O MOTOR DO SISTEMA)
# Recebe os dados do site e monta o documento.
# ==============================================================================
def create_nutritional_label_doc(product_info):
    
    # Função auxiliar para pegar dados sem erro
    get = lambda k: product_info.get(k, "")

    # DADOS BÁSICOS
    nome = get('nome') or 'Produto'
    
    # Capturamos o texto da porção (ex: "14g") para usar DENTRO da tabela depois
    serving_quantity = get('porcao_text') or '' 

    # Função para pegar os 3 valores de cada nutriente (100g, Porção, VD)
    def trio(base):
        return (get(f'{base}_100') or '', get(f'{base}_15') or '', get(f'{base}_vd') or '')

    # MONTANDO AS LINHAS DA TABELA (Ordem da ANVISA)
    nutr_rows = []
    nutr_rows.append(["Valor energético (kcal)", *trio('energetico')])
    nutr_rows.append(["Carboidratos (g)", *trio('carbo')])
    nutr_rows.append(["Açúcares totais (g)", *trio('acucar_total')])
    nutr_rows.append(["Açúcares adicionados (g)", *trio('acucar_adicionado')])
    nutr_rows.append(["Proteínas (g)", *trio('proteina')])
    nutr_rows.append(["Gorduras totais (g)", *trio('gord_total')])
    nutr_rows.append(["Gorduras saturadas (g)", *trio('gord_saturadas')])
    nutr_rows.append(["Gorduras trans (g)", *trio('gord_trans')])
    nutr_rows.append(["Fibras Alimentares (g)", *trio('fibra')])
    nutr_rows.append(["Sódio (mg)", *trio('sodio')])

    # --- INÍCIO DA CRIAÇÃO DO DOCUMENTO ---
    doc = Document()
    section = doc.sections[0]
    
    # Configura tamanho da página (Etiqueta Estreita)
    section.page_height = Mm(140)
    section.page_width = Mm(45)
    section.top_margin = Mm(0.5)
    section.bottom_margin = Mm(0.5)
    section.left_margin = Mm(0.5)
    section.right_margin = Mm(0.5)

    # 1. NOME DO PRODUTO
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run(nome)
    run.bold = True
    run.font.size = Pt(pt_from_mm(2.2))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 2. TÍTULO "INFORMAÇÃO NUTRICIONAL"
    p = doc.add_paragraph()
    run = p.add_run('INFORMAÇÃO NUTRICIONAL')
    run.bold = True
    run.font.size = Pt(pt_from_mm(2))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2) # Espaço antes da tabela

    # (AQUI ERA ONDE FICAVA O TEXTO DUPLICADO. REMOVEMOS.)
    # O código agora pula direto para a criação da tabela.

    # 3. CRIAÇÃO DA TABELA (GRID)
    table = doc.add_table(rows=1, cols=4)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.style = 'Table Grid'
    
    # Define largura das colunas manualmente
    widths = [Mm(22), Mm(8), Mm(8), Mm(8)]
    for i, w in enumerate(widths):
        try: table.columns[i].width = w
        except: pass

    # CABEÇALHO DA TABELA
    hdr = table.rows[0].cells
    
    # Aqui usamos a variável 'serving_quantity' para preencher a coluna do meio
    hdr_texts = ['','100 g', serving_quantity or 'porção', '% VD*']
    
    for i, t in enumerate(hdr_texts):
        cell = hdr[i]
        cell.text = ''
        para = cell.paragraphs[0]
        r = para.add_run(t)
        r.font.size = Pt(pt_from_mm(1.9))
        r.bold = True
        r.font.color.rgb = RGBColor(255,255,255) # Texto Branco
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(1)
        para.paragraph_format.space_after = Pt(1)
        set_cell_background(cell, '333333') # Fundo Preto
        set_cell_border(cell, top=True, bottom=True, left=True, right=True, color='000000', size=12)

    # PREENCHIMENTO DOS DADOS (LOOP)
    for row in nutr_rows:
        cells = table.add_row().cells
        for i, v in enumerate(row):
            cell = cells[i]
            cell.text = ''
            para = cell.paragraphs[0]
            run = para.add_run(str(v))
            run.font.size = Pt(pt_from_mm(1.9))
            
            # Alinha texto à esquerda na 1ª coluna, o resto centralizado
            if i == 0:
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                para.paragraph_format.left_indent = Mm(0.5)
            else:
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            
            para.paragraph_format.space_before = Pt(0.5)
            para.paragraph_format.space_after = Pt(0.5)
            set_cell_border(cell, top=True, bottom=True, left=True, right=True, color='000000', size=6)

    # RODAPÉ DA TABELA (Disclaimer)
    vd = product_info.get('vd_disclaimer', '*Percentual de Valores Diários fornecidos pela porção.')
    p = doc.add_paragraph()
    r = p.add_run(vd)
    r.font.size = Pt(pt_from_mm(1.6))
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 4. LAYOUT INFERIOR (2 COLUNAS INVISÍVEIS)
    layout = doc.add_table(rows=1, cols=2)
    layout.alignment = WD_TABLE_ALIGNMENT.CENTER
    layout.autofit = False
    try:
        layout.columns[0].width = Mm(26) # Esquerda (Ingredientes)
        layout.columns[1].width = Mm(18) # Direita (Código de Barras)
    except: pass

    # --- LADO ESQUERDO ---
    left = layout.cell(0,0)
    for p in list(left.paragraphs): p._element.getparent().remove(p._element)

    def add_info_block(title, content):
        if content:
            p = left.add_paragraph()
            r = p.add_run(f'{title}\n')
            r.bold = True
            r.font.size = Pt(pt_from_mm(1.9))
            r2 = p.add_run(content)
            r2.font.size = Pt(pt_from_mm(1.7))

    add_info_block('INGREDIENTES:', get('ingredientes'))
    add_info_block('ALÉRGICOS:', get('alergicos'))
    add_info_block('INDICAÇÃO DE USO:', get('indicacao_uso'))
    add_info_block('MODO DE CONSERVAÇÃO:', get('modo_conservacao'))
    add_info_block('APÓS ABERTO:', get('apos_aberto'))

    # --- LADO DIREITO ---
    right = layout.cell(0,1)
    for p in list(right.paragraphs): p._element.getparent().remove(p._element)

    # SAC
    p = right.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run('SAC\n')
    r.bold = True
    r.font.size = Pt(pt_from_mm(1.8))
    r2 = p.add_run(product_info.get('sac',''))
    r2.bold = True
    r2.font.size = Pt(pt_from_mm(3))

    # CÓDIGO DE BARRAS
    barcode_text = product_info.get('barcode') or ''
    barcode_filename = f'barcode_{barcode_text}.png'
    try:
        generate_barcode(barcode_text, barcode_filename)
        if os.path.exists(barcode_filename):
            bpar = right.add_paragraph()
            bpar.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = bpar.add_run()
            run.add_picture(barcode_filename, width=Mm(18), height=Mm(12))
            ean = right.add_paragraph()
            ean.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = ean.add_run(barcode_text)
            r.font.size = Pt(pt_from_mm(1.6)); r.bold = True
    except Exception: pass

    # VALIDADE E LOTE (Visual Limpo - Sem Tabela)
    # Removemos a tabela apertada e usamos texto centralizado
    p_val = right.add_paragraph()
    p_val.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_val.paragraph_format.space_before = Pt(4)
    p_val.paragraph_format.space_after = Pt(0)
    
    r1 = p_val.add_run('VAL: ')
    r1.bold = True
    r1.font.size = Pt(pt_from_mm(1.8))
    r2 = p_val.add_run('___/___')
    r2.font.size = Pt(pt_from_mm(1.8))

    p_lot = right.add_paragraph()
    p_lot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_lot.paragraph_format.space_before = Pt(1)
    p_lot.paragraph_format.space_after = Pt(2)
    
    r3 = p_lot.add_run('LOTE: ')
    r3.bold = True
    r3.font.size = Pt(pt_from_mm(1.8))
    r4 = p_lot.add_run('_______')
    r4.font.size = Pt(pt_from_mm(1.8))

    # RODAPÉ (CNPJ e Empresa)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.add_run(f"CNPJ: {product_info.get('cnpj','')}\n").bold = True
    p.add_run(product_info.get('company_name',''))
    p.style.font.size = Pt(pt_from_mm(1.6))

    # BARRA COLORIDA DECORATIVA
    bar = doc.add_paragraph()
    bar_run = bar.add_run('   ')
    shading_elm = parse_xml(r"<w:shd {} w:fill='C63AA8'/>".format(nsdecls('w')))
    bar._element.get_or_add_pPr().append(shading_elm)

    # 5. FINALIZAÇÃO
    # Limpa nome do arquivo
    safe_name = "".join(c for c in nome if c.isalnum() or c in (' ', '_', '-')).strip()
    docx_name = f"Etiqueta_{safe_name}.docx"
    doc.save(docx_name)

    # Remove imagem temporária
    if os.path.exists(barcode_filename):
        try: os.remove(barcode_filename)
        except: pass

    # Retorna o caminho para o download
    return os.path.abspath(docx_name)