import os
import re
import copy
from datetime import datetime, timedelta
import pdfplumber
import pytesseract
from docx import Document
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx2pdf import convert
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --- CONFIGURAÇÕES ---
PASTA_PDFS = "arquivos_dou"
PASTA_SAIDA = "saida"
ARQUIVO_EXCEL_CANCELAMENTOS = "Controle_Produtos_Para_Cancelamento.xlsx"

PREFIXO_CIGARROS = ("Lista de Cigarros", "Relação de Cigarros")
PREFIXO_CHARUTOS = ("Lista de Charutos", "Relação de Charutos")

# Se precisar de OCR e o Tesseract não estiver no PATH do Windows, descomente abaixo:
# pytesseract.pytesseract.tesseract_cmd = r'C:\Program Files\Tesseract-OCR\tesseract.exe'

MESES_NUM = {
    'janeiro': '01', 'fevereiro': '02', 'março': '03', 'marco': '03',
    'abril': '04', 'maio': '05', 'junho': '06', 'julho': '07',
    'agosto': '08', 'setembro': '09', 'outubro': '10',
    'novembro': '11', 'dezembro': '12'
}

MESES_EXTENSO = {
    1: 'JANEIRO', 2: 'FEVEREIRO', 3: 'MARÇO', 4: 'ABRIL',
    5: 'MAIO', 6: 'JUNHO', 7: 'JULHO', 8: 'AGOSTO',
    9: 'SETEMBRO', 10: 'OUTUBRO', 11: 'NOVEMBRO', 12: 'DEZEMBRO'
}


def limpar_numeros(texto):
    """Retorna apenas dígitos (para comparar CNPJ e Nº de Processo com segurança)"""
    return re.sub(r'\D', '', str(texto or ''))


def encontrar_docx_recente(prefixos):
    """Localiza o arquivo .docx mais recente na pasta principal com base nos prefixos aceitos"""
    candidatos = [
        f for f in os.listdir('.')
        if f.lower().endswith('.docx')
        and any(f.lower().startswith(p.lower()) for p in prefixos)
        and not f.startswith('~$')
        and not f.endswith('.tmp_pdf.docx')
    ]
    if not candidatos:
        return None
    candidatos.sort(key=lambda x: os.path.getmtime(x), reverse=True)
    return candidatos[0]


# ==============================================================================
# 1. LEITURA INTELIGENTE DOS PDFs DO DOU (DETECÇÃO AUTOMÁTICA DE COLUNAS + OCR)
# ==============================================================================

def extrair_texto_pagina_com_colunas(page):
    """
    Detecta automaticamente as calhas verticais (1, 2 ou 3 colunas) da página do DOU
    usando a posição real das palavras, evitando cortar texto ou misturar colunas.
    """
    w, h = page.width, page.height
    words = page.extract_words()
    if not words:
        return ""

    cabecalho = page.crop((0, 0, w, h * 0.085)).extract_text() or ""
    rodape = page.crop((0, h * 0.93, w, h)).extract_text() or ""

    top_corpo = h * 0.075
    bot_corpo = h * 0.935

    w_int = int(w)
    occ = [0] * (w_int + 1)
    for wd in words:
        if wd['top'] >= top_corpo and wd['bottom'] <= bot_corpo:
            x0 = max(0, int(wd['x0']))
            x1 = min(w_int, int(wd['x1']))
            for x in range(x0, x1 + 1):
                occ[x] += 1

    # Busca espaços vazios >= 10px entre 20% e 80% da largura da página
    lim_esq = int(w * 0.20)
    lim_dir = int(w * 0.80)
    cortes = [0.0]
    in_gap = False
    start = 0
    for x in range(lim_esq, lim_dir):
        if occ[x] == 0 and not in_gap:
            in_gap = True
            start = x
        elif occ[x] > 0 and in_gap:
            in_gap = False
            if x - start >= 10:
                cortes.append((start + x) / 2.0)
    if in_gap and (lim_dir - start) >= 10:
        cortes.append((start + lim_dir) / 2.0)
    cortes.append(w)

    partes = [cabecalho]
    for i in range(len(cortes) - 1):
        col_txt = page.crop((cortes[i], top_corpo, cortes[i + 1], bot_corpo)).extract_text() or ""
        partes.append(col_txt)
    partes.append(rodape)
    return "\n".join(partes)


def extrair_texto_pdf(caminho_pdf):
    """Extrai texto do PDF com detecção dinâmica de colunas e fallback automático para OCR"""
    texto_total = ""
    with pdfplumber.open(caminho_pdf) as pdf:
        for page in pdf.pages:
            texto_bruto = page.extract_text() or ""

            if not texto_bruto.strip():
                print(f"  [OCR] Lendo PDF imagem: {os.path.basename(caminho_pdf)}...")
                img = page.to_image(resolution=300).original
                texto_total += pytesseract.image_to_string(img, lang='por') + "\n"
                continue

            if "ISSN 1677-7042" in texto_bruto or "DIÁRIO OFICIAL DA UNIÃO" in texto_bruto.upper():
                texto_total += extrair_texto_pagina_com_colunas(page) + "\n"
            else:
                texto_total += texto_bruto + "\n"

    return texto_total


def extrair_data_dou(texto):
    """Identifica a data de publicação do DOU nos diferentes modelos de PDF"""
    m1 = re.search(r'Bras[íi]lia.*?(\d{1,2})\s+de\s+([a-zA-ZçÇ]+)\s+de\s+(\d{4})', texto, re.IGNORECASE)
    if m1:
        d, mes, a = m1.groups()
        if mes.lower() in MESES_NUM:
            return f"{int(d):02d}/{MESES_NUM[mes.lower()]}/{a}"

    m2 = re.search(r'N[º°o]\s*\d+\s*,\s*[a-zA-ZçÇ-]+\s*,\s*(\d{1,2})\s+de\s+([a-zA-ZçÇ]+)\s+de\s+(\d{4})', texto, re.IGNORECASE)
    if m2:
        d, mes, a = m2.groups()
        if mes.lower() in MESES_NUM:
            return f"{int(d):02d}/{MESES_NUM[mes.lower()]}/{a}"

    m3 = re.search(r'c[óo]digo\s+\d{4}(\d{4})(\d{2})(\d{2})\d+', texto, re.IGNORECASE)
    if m3:
        a, m, d = m3.groups()
        return f"{d}/{m}/{a}"

    return None


def eh_cigarro(marca_texto):
    """Define se o produto vai para Relação de Cigarros ou Relação de Charutos e Diversos"""
    m = marca_texto.lower()
    if "cigarro de palha" in m:
        return False
    return any(k in m for k in ["cigarro com filtro", "cigarro sem filtro", "cigarro kretek", "cigarro kretec"])


def extrair_tamanho_charuto(marca_texto):
    """Extrai medidas de charuto '(charuto-(127x63)mm)' -> '127 x 63' e limpa o texto da marca"""
    padrao = re.search(
        r'\(charuto\s*[-–]?\s*\(?\s*(\d+[.,]?\d*)\s*[xX]\s*(\d+[.,]?\d*)\s*\)?\s*mm\)',
        marca_texto,
        re.IGNORECASE
    )
    if padrao:
        comp, circ = padrao.groups()
        tamanho = f"{comp} x {circ}"
        marca_limpa = re.sub(
            r'\(charuto\s*[-–]?\s*\(?\s*\d+[.,]?\d*\s*[xX]\s*\d+[.,]?\d*\s*\)?\s*mm\)',
            '(charuto)',
            marca_texto,
            flags=re.IGNORECASE
        )
        return marca_limpa.strip(), tamanho
    return marca_texto.strip(), "-"


def analisar_pdfs_dou():
    """
    Varre todos os PDFs em arquivos_dou/ e separa (com deduplicação automática):
    - registros_novos: Assunto 6001 / 6071 em RE de Deferimento
    - caducidades:     Assunto 6012 (mantém na lista com aviso de recolhimento em 30 dias)
    - cancelamentos:   Assunto 6011 (remove a linha definitivamente)
    """
    registros_novos, caducidades, cancelamentos = [], [], []
    vistos = set()

    if not os.path.exists(PASTA_PDFS):
        print(f"  [AVISO] Pasta '{PASTA_PDFS}' não encontrada.")
        return registros_novos, caducidades, cancelamentos

    arquivos = [f for f in os.listdir(PASTA_PDFS) if f.lower().endswith('.pdf')]
    if not arquivos:
        print(f"  [AVISO] Nenhum PDF encontrado na pasta '{PASTA_PDFS}'.")
        return registros_novos, caducidades, cancelamentos

    for arq in arquivos:
        caminho = os.path.join(PASTA_PDFS, arq)
        texto = extrair_texto_pdf(caminho)
        data_dou = extrair_data_dou(texto) or datetime.now().strftime("%d/%m/%Y")

        blocos = re.split(r'(?=RESOLU[ÇC][ÃA]O-RE\s+N[º°o])', texto, flags=re.IGNORECASE)

        for bloco in blocos:
            # Corta imediatamente antes de qualquer RETIFICAÇÃO, Onde se lê ou outra Gerência-Geral
            bloco = re.split(
                r'\bR\s*E\s*T\s*I\s*F\s*I\s*C\s*A[ÇC][ÃA]O\b|\bOnde\s+se\s+l[êe]:|\bGER[ÊE]NCIA-GERAL\s+DE\s+TECNOLOGIA',
                bloco,
                flags=re.IGNORECASE
            )[0]

            match_re = re.search(r'RESOLU[ÇC][ÃA]O-RE\s+N[º°o]\s*([\d.]+)', bloco, re.IGNORECASE)
            if not match_re:
                continue
            num_re = match_re.group(1)

            if "PRODUTOS FUMÍGENOS" not in bloco.upper() and "PRODUTOS FUMIGENOS" not in bloco.upper():
                continue

            partes_anexo = re.split(r'\bANEXO\b', bloco, maxsplit=1)
            if len(partes_anexo) < 2:
                continue
            cabecalho_re = partes_anexo[0].upper()
            anexo = partes_anexo[1]

            empresa_atual = ""
            cnpj_atual = ""
            linhas = [l.strip() for l in anexo.splitlines() if l.strip()]

            i = 0
            while i < len(linhas):
                linha = linhas[i]

                m_cnpj = re.search(r'CNPJ:\s*([\d./-]+)', linha, re.IGNORECASE)
                if m_cnpj:
                    cnpj_atual = m_cnpj.group(1).strip()
                    # Captura o nome da empresa (1 ou 2 linhas imediatamente anteriores ao CNPJ)
                    nome_partes = []
                    k = i - 1
                    while k >= 0:
                        lk = linhas[k]
                        lk_low = lk.lower()
                        if lk_low.startswith(("assunto:", "expediente:", "processo:", "marca:", "vencimento:", "cnpj:")):
                            break
                        if any(ruido in lk_low for ruido in ("assinado digitalmente", "in.gov.br", "icp-brasil", "este documento", "anexo", "issn")):
                            break
                        nome_partes.insert(0, lk)
                        k -= 1
                        if len(nome_partes) == 2:
                            break
                    empresa_atual = " ".join(nome_partes).strip()
                    i += 1
                    continue

                if linha.lower().startswith("marca:"):
                    marca_txt = linha[6:].strip()
                    processo = ""
                    assunto = ""
                    j = i + 1

                    while j < len(linhas):
                        l_sub = linhas[j]
                        if l_sub.lower().startswith("processo:"):
                            processo = l_sub.split(":", 1)[1].strip()
                        elif l_sub.lower().startswith("assunto:"):
                            assunto = l_sub.split(":", 1)[1].strip()
                            break
                        elif l_sub.lower().startswith(("cnpj:", "marca:")):
                            j -= 1
                            break
                        elif not l_sub.lower().startswith(("expediente:", "vencimento:")):
                            if not processo:
                                marca_txt += " " + l_sub
                        j += 1

                    chave_unica = (limpar_numeros(processo), assunto[:4])
                    if processo and chave_unica not in vistos:
                        vistos.add(chave_unica)
                        item = {
                            "re": num_re,
                            "data_dou": data_dou,
                            "empresa": empresa_atual,
                            "cnpj": cnpj_atual,
                            "marca": marca_txt,
                            "processo": processo,
                            "destino": "CIGARROS" if eh_cigarro(marca_txt) else "CHARUTOS"
                        }

                        if "6012" in assunto or "CADUCIDADE" in assunto.upper():
                            caducidades.append(item)
                        elif "6011" in assunto:
                            cancelamentos.append(item)
                        elif ("6001" in assunto or "6071" in assunto) and "DEFERIR" in cabecalho_re:
                            registros_novos.append(item)

                    i = j + 1
                    continue
                i += 1

    return registros_novos, caducidades, cancelamentos


# ==============================================================================
# 2. FORMATAÇÃO DO WORD (MANTÉM AMARELO) E EXPORTAÇÃO DE PDF LIMPO (SEM AMARELO)
# ==============================================================================

def remover_marcacoes_amarelas_xml(doc):
    """
    Remove 100% dos destaques amarelos no XML do documento (incluindo hiperlinks do índice,
    parágrafos, tabelas, cabeçalhos e rodapés). Usado exclusivamente na cópia para gerar o PDF.
    """
    total = 0
    raizes = [doc.element]
    for sec in doc.sections:
        for hf in (sec.header, sec.first_page_header, sec.footer, sec.first_page_footer):
            if hf is not None:
                raizes.append(hf._element)

    for raiz in raizes:
        for hl in raiz.xpath('.//*[local-name()="highlight"]'):
            parent = hl.getparent()
            if parent is not None:
                parent.remove(hl)
                total += 1
        for shd in raiz.xpath('.//*[local-name()="shd"]'):
            fill = (shd.get(qn('w:fill')) or '').upper()
            if fill in ('FFFF00', 'YELLOW', 'FFF2CC', 'FFFF99'):
                parent = shd.getparent()
                if parent is not None:
                    parent.remove(shd)
                    total += 1
    return total


def gerar_pdf_sem_amarelo(caminho_docx_origem, caminho_pdf_destino):
    """
    Abre uma cópia do .docx, remove todas as marcações amarelas (inclusive hiperlinks),
    converte para PDF limpo pronto para publicação e apaga o arquivo temporário.
    O .docx original permanece intacto com suas marcações de controle interno.
    """
    doc_limpo = Document(caminho_docx_origem)
    qtd_limpas = remover_marcacoes_amarelas_xml(doc_limpo)

    temp_docx = caminho_pdf_destino + ".tmp_pdf.docx"
    try:
        doc_limpo.save(temp_docx)
        convert(temp_docx, caminho_pdf_destino)
    finally:
        if os.path.exists(temp_docx):
            os.remove(temp_docx)
    return qtd_limpas


def _aplicar_fonte_padrao_cabecalho(run):
    """Padroniza '(ATUALIZADA EM ...)' para Calibri 9pt Negrito (padrão menor oficial)"""
    run.font.name = "Calibri"
    run.font.size = Pt(9)
    run.bold = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    rpr = run._r.get_or_add_rPr()
    rfonts = rpr.find(qn('w:rFonts'))
    if rfonts is None:
        rfonts = OxmlElement('w:rFonts')
        rpr.insert(0, rfonts)
    rfonts.set(qn('w:ascii'), 'Calibri')
    rfonts.set(qn('w:hAnsi'), 'Calibri')
    rfonts.set(qn('w:cs'), 'Arial')


def cabecalho_ja_padronizado_e_atualizado(doc, data_hoje):
    """Verifica se o cabeçalho já tem a data de hoje e a fonte Calibri 9pt Negrito"""
    alvo_txt = f"(ATUALIZADA EM {data_hoje.day:02d} DE {MESES_EXTENSO[data_hoje.month]} DE {data_hoje.year})"
    for section in doc.sections:
        for header in (section.header, section.first_page_header):
            if not header:
                continue
            for p in header.paragraphs:
                if "ATUALIZADA EM" in p.text.upper():
                    if alvo_txt not in p.text.upper():
                        return False
                    for run in p.runs:
                        if run.text.strip():
                            if (run.font.name or "").lower() != "calibri" or not run.bold or run.font.size != Pt(9):
                                return False
    return True


def atualizar_cabecalho_data(doc, data_hoje):
    """Atualiza '(ATUALIZADA EM DD DE MÊS DE AAAA)' mantendo o padrão menor (Calibri 9pt Negrito)"""
    nova_data_txt = f"(ATUALIZADA EM {data_hoje.day:02d} DE {MESES_EXTENSO[data_hoje.month]} DE {data_hoje.year})"
    padrao = re.compile(r'\(ATUALIZADA EM \d{1,2} DE [A-ZÇ]+ DE \d{4}\)', re.IGNORECASE)

    for section in doc.sections:
        for header in (section.header, section.first_page_header):
            if not header:
                continue
            for p in header.paragraphs:
                if padrao.search(p.text):
                    novo_texto = padrao.sub(nova_data_txt, p.text)
                    for r in list(p.runs):
                        p._p.remove(r._r)
                    novo_run = p.add_run(novo_texto)
                    _aplicar_fonte_padrao_cabecalho(novo_run)


def mapear_tabelas_por_cnpj(doc):
    """Vincula cada tabela do documento ao CNPJ da empresa listado acima dela"""
    mapa = {}
    ultimo_cnpj = None
    body = doc.element.body
    tabelas_obj = {t._tbl: t for t in doc.tables}
    paragrafos_obj = {p._p: p for p in doc.paragraphs}

    for child in body.iterchildren():
        if child in paragrafos_obj:
            m = re.search(r'CNPJ:\s*([\d./-]+)', paragrafos_obj[child].text, re.IGNORECASE)
            if m:
                ultimo_cnpj = limpar_numeros(m.group(1))
        elif child in tabelas_obj and ultimo_cnpj:
            mapa[ultimo_cnpj] = tabelas_obj[child]

    return mapa


def inserir_linha_formatada(tabela, marca_texto, processo, tamanho=None):
    """Clona a formatação da última linha da tabela e insere o novo produto em ordem alfabética"""
    proc_limpo = limpar_numeros(processo)
    for row in tabela.rows[1:]:
        if proc_limpo and proc_limpo == limpar_numeros(row.cells[-1].text):
            return False, "Já constava na lista"

    tr_modelo = copy.deepcopy(tabela.rows[-1]._tr)

    idx_insercao = len(tabela.rows)
    for idx, row in enumerate(tabela.rows[1:], start=1):
        if marca_texto.upper() < row.cells[0].text.strip().upper():
            idx_insercao = idx
            break

    if idx_insercao < len(tabela.rows):
        tabela.rows[idx_insercao]._tr.addprevious(tr_modelo)
    else:
        tabela._tbl.append(tr_modelo)

    nova_row = tabela.rows[idx_insercao]
    c0 = nova_row.cells[0]
    while len(c0.paragraphs) > 1:
        p_extra = c0.paragraphs[-1]._element
        p_extra.getparent().remove(p_extra)

    def set_cell_text(cell, texto):
        p = cell.paragraphs[0]
        if p.runs:
            p.runs[0].text = texto
            for r in p.runs[1:]:
                r.text = ""
        else:
            p.text = texto

    set_cell_text(nova_row.cells[0], marca_texto)
    if len(nova_row.cells) >= 3 and tamanho is not None:
        set_cell_text(nova_row.cells[1], tamanho)
        set_cell_text(nova_row.cells[2], processo)
    else:
        set_cell_text(nova_row.cells[-1], processo)

    return True, "Inserido"


def aplicar_caducidade(tabela, cad):
    """Insere o texto padrão de caducidade (+30 dias de recolhimento) na célula da marca"""
    proc_limpo = limpar_numeros(cad["processo"])
    dt_dou = datetime.strptime(cad["data_dou"], "%d/%m/%Y")
    dt_recolhimento = (dt_dou + timedelta(days=30)).strftime("%d/%m/%Y")

    aviso_1 = f"Cancelado por caducidade, conforme RE nº {cad['re']}, publicada no DOU de {cad['data_dou']}."
    aviso_2 = (
        f"O produto deverá ser recolhido de todos os pontos de venda pela empresa detentora do registro "
        f"até o dia {dt_recolhimento}. A partir dessa data, o produto não poderá ser mais comercializado."
    )

    for row in tabela.rows[1:]:
        if proc_limpo and proc_limpo == limpar_numeros(row.cells[-1].text):
            if "Cancelado por caducidade" in row.cells[0].text:
                return False, f"Aviso já constava (recolhimento até {dt_recolhimento})"
            p1 = row.cells[0].add_paragraph(aviso_1)
            p2 = row.cells[0].add_paragraph(aviso_2)
            p1.style = row.cells[0].paragraphs[0].style
            p2.style = row.cells[0].paragraphs[0].style
            return True, f"Aviso inserido (recolhimento até {dt_recolhimento})"

    return False, "Processo não encontrado na tabela"


def remover_cancelamento_definitivo(tabela, canc):
    """Remove a linha do produto cancelado definitivamente (Assunto 6011)"""
    proc_limpo = limpar_numeros(canc["processo"])
    for row in tabela.rows[1:]:
        if proc_limpo and proc_limpo == limpar_numeros(row.cells[-1].text):
            tr = row._tr
            tr.getparent().remove(tr)
            restantes = len(tabela.rows) - 1
            if restantes == 0:
                return True, "Removido (ATENÇÃO: empresa ficou sem marcas — remover bloco e índice!)"
            return True, f"Removido ({restantes} marca(s) restante(s) na empresa)"
    return False, "Já havia sido removido"


# ==============================================================================
# 3. RADAR DE CADUCIDADES E PLANILHA EXCEL ÚNICA CONTÍNUA
# ==============================================================================

def classificar_tipo_produto(marca_texto):
    """Identifica o tipo específico do produto a partir da descrição entre parênteses"""
    m = marca_texto.lower()
    if "cigarro de palha" in m:
        return "Cigarro de Palha"
    if "cigarro kretek" in m or "cigarro kretec" in m:
        return "Cigarro Kretek"
    if "cigarro com filtro" in m or "cigarro sem filtro" in m or "(cigarro)" in m:
        return "Cigarro"
    if "cigarrilha" in m:
        return "Cigarrilha"
    if "charuto" in m:
        return "Charuto"
    if "fumo para narguilé" in m or "fumo para narguile" in m:
        return "Fumo para Narguilé"
    if "fumo para cachimbo" in m:
        return "Fumo para Cachimbo"
    if "fumo desfiado" in m:
        return "Fumo Desfiado"
    if "bidi" in m:
        return "Bidis"
    if "mascav" in m:
        return "Tabaco Mascável"
    if "inalado" in m or "rapé" in m:
        return "Tabaco Inalado"
    return "Outros Fumígenos"


def coletar_produtos_para_cancelamento(doc, data_hoje):
    """Varre o Word e coleta todos os produtos em prazo de 30 dias de caducidade"""
    pendentes = []
    body = doc.element.body
    tabelas_obj = {t._tbl: t for t in doc.tables}
    paragrafos_obj = {p._p: p for p in doc.paragraphs}

    empresa_atual = "EMPRESA NÃO IDENTIFICADA"
    for child in body.iterchildren():
        if child in paragrafos_obj:
            txt = paragrafos_obj[child].text.strip()
            if txt and not txt.startswith(("CNPJ:", "Em atendimento", "MARCAS", "CEP")) and not re.match(r'^\d+\.', txt):
                if any(k in txt.upper() for k in ["LTDA", "EIRELI", "S/A", "S.A", "ME", "EPP", "CIA", "FILHO", "DIAS", "HERNANDEZ", "CERENTINI", "CENSI"]):
                    empresa_atual = txt
        elif child in tabelas_obj:
            tabela = tabelas_obj[child]
            for row in tabela.rows[1:]:
                txt_celula = row.cells[0].text
                if "Cancelado por caducidade" in txt_celula:
                    marca_nome = row.cells[0].paragraphs[0].text.strip()
                    processo = row.cells[-1].text.strip()

                    m_re = re.search(r'RE\s+n[º°o]\s*([\d.]+)', txt_celula, re.IGNORECASE)
                    m_dou = re.search(r'DOU\s+de\s+(\d{2}/\d{2}/\d{4})', txt_celula, re.IGNORECASE)
                    m_lim = re.search(r'at[ée]\s+o\s+dia\s+(\d{2}/\d{2}/\d{4})', txt_celula, re.IGNORECASE)

                    num_re = m_re.group(1) if m_re else "-"
                    data_dou = m_dou.group(1) if m_dou else "-"
                    data_limite_str = m_lim.group(1) if m_lim else "-"

                    dias_restantes = 999
                    if data_limite_str != "-":
                        dt_limite = datetime.strptime(data_limite_str, "%d/%m/%Y")
                        dias_restantes = (dt_limite.date() - data_hoje.date()).days

                    pendentes.append({
                        "tipo_produto": classificar_tipo_produto(marca_nome),
                        "empresa": empresa_atual,
                        "marca": marca_nome,
                        "processo": processo,
                        "re": num_re,
                        "data_dou": data_dou,
                        "data_limite": data_limite_str,
                        "dias_restantes": dias_restantes
                    })

    return pendentes


def _estilo_por_urgencia(dias_restantes):
    """Retorna (Fill, Font, texto_status) conforme proximidade do vencimento"""
    if dias_restantes < 0:
        return (
            PatternFill("solid", fgColor="FFC7CE"),
            Font(name="Calibri", size=10, bold=True, color="9C0006"),
            f"VENCIDO há {abs(dias_restantes)} dia(s) — Remover da lista"
        )
    elif dias_restantes <= 7:
        return (
            PatternFill("solid", fgColor="FCE4D6"),
            Font(name="Calibri", size=10, bold=True, color="C65911"),
            f"CRÍTICO: Faltam {dias_restantes} dia(s)"
        )
    elif dias_restantes <= 15:
        return (
            PatternFill("solid", fgColor="FFF2CC"),
            Font(name="Calibri", size=10, bold=True, color="806000"),
            f"ATENÇÃO: Faltam {dias_restantes} dia(s)"
        )
    else:
        return (
            PatternFill("solid", fgColor="E2EFDA"),
            Font(name="Calibri", size=10, bold=False, color="375623"),
            f"NO PRAZO: Faltam {dias_restantes} dia(s)"
        )


def _snapshot_excel_existente(caminho_xlsx):
    """Lê o conteúdo atual da planilha (sem a data do título) para detectar se houve mudança real"""
    if not os.path.exists(caminho_xlsx):
        return None
    try:
        wb = openpyxl.load_workbook(caminho_xlsx, data_only=True)
        snap = {}
        for sheet in wb.sheetnames:
            ws = wb[sheet]
            linhas = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if any(v is not None for v in row):
                    linhas.append(tuple(str(v) if v is not None else "" for v in row))
            snap[sheet] = linhas
        return snap
    except Exception:
        return None


def atualizar_planilha_cancelamentos(todos_pendentes, data_hoje):
    """
    Mantém e atualiza uma ÚNICA planilha Excel ('Controle_Produtos_Para_Cancelamento.xlsx'):
    - 1 aba por tipo específico de produto (Charuto, Cigarro, Cigarro de Palha, etc.)
    - 1 coluna por empresa dentro da aba, com seus produtos ordenados por urgência
    - Legenda de cores fixa no topo de todas as abas.
    """
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    borda_fina = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF"),
    )

    por_tipo = {}
    for item in todos_pendentes:
        por_tipo.setdefault(item["tipo_produto"], []).append(item)

    if not por_tipo:
        por_tipo["Sem Pendências"] = []

    for tipo_prod in sorted(por_tipo.keys()):
        nome_aba = tipo_prod[:31]
        ws = wb.create_sheet(title=nome_aba)
        ws.views.sheetView[0].showGridLines = True

        ws.merge_cells("A1:E1")
        ws["A1"] = f"CONTROLE DE PRODUTOS PARA CANCELAMENTO (CADUCIDADE) — {tipo_prod.upper()} | Atualizado em: {data_hoje.strftime('%d/%m/%Y')}"
        ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor="1F4E78")
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 28

        legendas = [
            ("LEGENDA DE PRAZO:", PatternFill("solid", fgColor="D9E1F2"), Font(name="Calibri", size=10, bold=True, color="1F4E78")),
            ("VERMELHO: Prazo de 30 dias VENCIDO (Remover do Word)", PatternFill("solid", fgColor="FFC7CE"), Font(name="Calibri", size=10, bold=True, color="9C0006")),
            ("LARANJA: CRÍTICO (Vence entre 0 e 7 dias)", PatternFill("solid", fgColor="FCE4D6"), Font(name="Calibri", size=10, bold=True, color="C65911")),
            ("AMARELO: ATENÇÃO (Vence entre 8 e 15 dias)", PatternFill("solid", fgColor="FFF2CC"), Font(name="Calibri", size=10, bold=True, color="806000")),
            ("VERDE: NO PRAZO (Mais de 15 dias para vencer)", PatternFill("solid", fgColor="E2EFDA"), Font(name="Calibri", size=10, bold=True, color="375623")),
        ]
        ws.row_dimensions[2].height = 26
        for col_idx, (txt_leg, fill_leg, font_leg) in enumerate(legendas, start=1):
            cell = ws.cell(row=2, column=col_idx, value=txt_leg)
            cell.fill = fill_leg
            cell.font = font_leg
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = borda_fina

        itens_tipo = por_tipo[tipo_prod]
        if not itens_tipo:
            ws["A4"] = "Nenhum produto aguardando cancelamento nesta categoria no momento."
            ws["A4"].font = Font(name="Calibri", size=11, italic=True, color="595959")
            for c in range(1, 6):
                ws.column_dimensions[get_column_letter(c)].width = 36
            continue

        por_empresa = {}
        for it in itens_tipo:
            por_empresa.setdefault(it["empresa"], []).append(it)

        empresas_ordenadas = sorted(por_empresa.keys())
        ws.row_dimensions[4].height = 22
        ws.row_dimensions[5].height = 34

        for col_idx, emp in enumerate(empresas_ordenadas, start=1):
            produtos_emp = sorted(por_empresa[emp], key=lambda x: x["dias_restantes"])

            c_cnt = ws.cell(row=4, column=col_idx, value=f"Total na empresa: {len(produtos_emp)} produto(s)")
            c_cnt.font = Font(name="Calibri", size=9, bold=True, color="1F4E78")
            c_cnt.fill = PatternFill("solid", fgColor="EDF2F8")
            c_cnt.alignment = Alignment(horizontal="center", vertical="center")
            c_cnt.border = borda_fina

            c_emp = ws.cell(row=5, column=col_idx, value=emp)
            c_emp.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
            c_emp.fill = PatternFill("solid", fgColor="2F5597")
            c_emp.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c_emp.border = borda_fina

            for row_offset, prod in enumerate(produtos_emp):
                row_num = 6 + row_offset
                fill_p, font_p, status_txt = _estilo_por_urgencia(prod["dias_restantes"])

                conteudo = (
                    f"{prod['marca']}\n"
                    f"Processo: {prod['processo']} | RE nº {prod['re']}\n"
                    f"Limite: {prod['data_limite']} ({status_txt})"
                )
                cell = ws.cell(row=row_num, column=col_idx, value=conteudo)
                cell.fill = fill_p
                cell.font = font_p
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                cell.border = borda_fina
                ws.row_dimensions[row_num].height = max(ws.row_dimensions[row_num].height or 0, 56)

        total_cols = max(len(empresas_ordenadas), 5)
        for c in range(1, total_cols + 1):
            ws.column_dimensions[get_column_letter(c)].width = 40

        ws.freeze_panes = "A6"

    snap_anterior = _snapshot_excel_existente(ARQUIVO_EXCEL_CANCELAMENTOS)
    temp_path = ARQUIVO_EXCEL_CANCELAMENTOS + ".tmp.xlsx"
    wb.save(temp_path)
    snap_novo = _snapshot_excel_existente(temp_path)

    if snap_anterior is not None and snap_anterior == snap_novo:
        os.remove(temp_path)
        return False, "Planilha já estava atualizada (nenhuma alteração nos prazos ou produtos)."
    else:
        os.replace(temp_path, ARQUIVO_EXCEL_CANCELAMENTOS)
        return True, f"Planilha atualizada com {len(todos_pendentes)} produto(s) distribuído(s) em {len(por_tipo)} aba(s)."


# ==============================================================================
# 4. ORQUESTRAÇÃO E INTERFACE INTUITIVA NO TERMINAL
# ==============================================================================

def processar_documento(caminho_docx, tipo_lista, registros, caducidades, cancelamentos, data_hoje):
    nome_exibicao = "RELAÇÃO DE CIGARROS" if tipo_lista == "CIGARROS" else "RELAÇÃO DE CHARUTOS E DIVERSOS"
    print(f"\n┌────────────────────────────────────────────────────────────────────┐")
    print(f"│ {nome_exibicao:<66} │")
    print(f"└────────────────────────────────────────────────────────────────────┘")
    print(f"  Arquivo base: {caminho_docx}")

    doc = Document(caminho_docx)
    mapa_tabelas = mapear_tabelas_por_cnpj(doc)

    # Verifica se há novidades reais do DOU ainda não aplicadas neste Word
    novos_pendentes = []
    for reg in registros:
        cnpj_limpo = limpar_numeros(reg["cnpj"])
        if cnpj_limpo in mapa_tabelas:
            proc_limpo = limpar_numeros(reg["processo"])
            ja_existe = any(proc_limpo == limpar_numeros(r.cells[-1].text) for r in mapa_tabelas[cnpj_limpo].rows[1:])
            if not ja_existe:
                novos_pendentes.append(reg)

    cads_pendentes = []
    for cad in caducidades:
        cnpj_limpo = limpar_numeros(cad["cnpj"])
        if cnpj_limpo in mapa_tabelas:
            proc_limpo = limpar_numeros(cad["processo"])
            for r in mapa_tabelas[cnpj_limpo].rows[1:]:
                if proc_limpo == limpar_numeros(r.cells[-1].text) and "Cancelado por caducidade" not in r.cells[0].text:
                    cads_pendentes.append(cad)

    cancs_pendentes = []
    for canc in cancelamentos:
        cnpj_limpo = limpar_numeros(canc["cnpj"])
        if cnpj_limpo in mapa_tabelas:
            proc_limpo = limpar_numeros(canc["processo"])
            if any(proc_limpo == limpar_numeros(r.cells[-1].text) for r in mapa_tabelas[cnpj_limpo].rows[1:]):
                cancs_pendentes.append(canc)

    cabecalho_ok = cabecalho_ja_padronizado_e_atualizado(doc, data_hoje)
    houve_alteracao_word = bool(novos_pendentes or cads_pendentes or cancs_pendentes or not cabecalho_ok)

    data_str = data_hoje.strftime("%Y-%m-%d")
    nome_base = f"Relação de Cigarros - {data_str}" if tipo_lista == "CIGARROS" else f"Relação de Charutos e Diversos - {data_str}"
    os.makedirs(PASTA_SAIDA, exist_ok=True)
    caminho_pdf_out = os.path.join(PASTA_SAIDA, f"{nome_base}.pdf")

    if not houve_alteracao_word:
        print(f"  [✔] STATUS: O arquivo Word JÁ ESTÁ ATUALIZADO ({data_hoje.strftime('%d/%m/%Y')}), sem alterações pendentes.")
        print(f"  [i] Nenhum novo arquivo .docx foi gerado.")
        resp = input(f"  [?] Deseja gerar o arquivo PDF limpo ({nome_base}.pdf) agora? (S/N): ").strip().upper()
        if resp in ("S", "SIM"):
            try:
                qtd_hl = gerar_pdf_sem_amarelo(caminho_docx, caminho_pdf_out)
                extra = f" ({qtd_hl} marcação(ões) amarela(s) removida(s) apenas no PDF)" if qtd_hl else ""
                print(f"  [✔] PDF gerado com sucesso: {caminho_pdf_out}{extra}")
            except Exception as e:
                print(f"  [ERRO PDF] Falha ao converter para PDF: {e}")
        else:
            print("  [i] Geração de PDF ignorada conforme solicitado.")

        pendentes_cad = coletar_produtos_para_cancelamento(doc, data_hoje)
        return pendentes_cad, []

    # Caso haja alterações: atualiza cabeçalho (Calibri 9pt Negrito) e aplica itens do DOU
    atualizar_cabecalho_data(doc, data_hoje)
    if not cabecalho_ok:
        print(f"  [✔] Cabeçalho atualizado e padronizado (Calibri 9pt Negrito): {data_hoje.strftime('%d/%m/%Y')}.")

    acoes_manuais = []

    for reg in registros:
        cnpj_limpo = limpar_numeros(reg["cnpj"])
        if cnpj_limpo not in mapa_tabelas:
            msg_manual = f"[{tipo_lista}] EMPRESA NOVA sem cadastro no Word: {reg['empresa']} (CNPJ: {reg['cnpj']}) | Marca: {reg['marca']} | Proc: {reg['processo']}"
            acoes_manuais.append(msg_manual)
            print(f"  [!] AÇÃO MANUAL NECESSÁRIA: Empresa nova '{reg['empresa']}' não está no Word.")
            continue

        tabela = mapa_tabelas[cnpj_limpo]
        if tipo_lista == "CHARUTOS":
            marca_final, tamanho = extrair_tamanho_charuto(reg["marca"])
            ok, msg = inserir_linha_formatada(tabela, marca_final, reg["processo"], tamanho=tamanho)
        else:
            ok, msg = inserir_linha_formatada(tabela, reg["marca"], reg["processo"])
        print(f"  [{'+' if ok else '='}] Registro ({msg}): {reg['marca']} [{reg['empresa']}]")

    for cad in caducidades:
        cnpj_limpo = limpar_numeros(cad["cnpj"])
        if cnpj_limpo not in mapa_tabelas:
            acoes_manuais.append(f"[{tipo_lista}] Caducidade de empresa não localizada: {cad['empresa']} | Proc: {cad['processo']}")
            continue
        ok, msg = aplicar_caducidade(mapa_tabelas[cnpj_limpo], cad)
        print(f"  [{'!' if ok else '='}] Caducidade ({msg}): {cad['marca']} [{cad['empresa']}]")

    for canc in cancelamentos:
        cnpj_limpo = limpar_numeros(canc["cnpj"])
        if cnpj_limpo not in mapa_tabelas:
            print(f"  [=] Cancelamento 6011 (Empresa já não consta na lista): {canc['empresa']} | Proc: {canc['processo']}")
            continue
        ok, msg = remover_cancelamento_definitivo(mapa_tabelas[cnpj_limpo], canc)
        if "ATENÇÃO" in msg:
            acoes_manuais.append(f"[{tipo_lista}] {canc['empresa']} ficou SEM MARCAS após cancelamento 6011 — remover bloco e índice!")
        print(f"  [{'-' if ok else '='}] Cancelamento 6011 ({msg}): {canc['marca']} [{canc['empresa']}]")

    # 1. Salva o Word preservando as marcações amarelas internas
    caminho_word_out = os.path.join(PASTA_SAIDA, f"{nome_base}.docx")
    doc.save(caminho_word_out)
    print(f"  [✔] Novo Word salvo (mantendo destaques internos): {caminho_word_out}")

    # 2. Gera o PDF a partir de uma cópia limpa (SEM nenhuma marcação amarela)
    try:
        qtd_hl = gerar_pdf_sem_amarelo(caminho_word_out, caminho_pdf_out)
        extra = f" ({qtd_hl} marcação(ões) amarela(s) removida(s) para publicação)" if qtd_hl else ""
        print(f"  [✔] Novo PDF limpo gerado: {caminho_pdf_out}{extra}")
    except Exception as e:
        print(f"  [ERRO PDF] Não foi possível converter para PDF automaticamente: {e}")

    pendentes_cad = coletar_produtos_para_cancelamento(doc, data_hoje)
    return pendentes_cad, acoes_manuais


def main():
    print("=" * 72)
    print("   AUTOMAÇÃO DOU -> LISTAS DE MARCAS (WORD / PDF) + CONTROLE EXCEL   ")
    print("=" * 72)

    data_hoje = datetime.now()
    docx_cigarros = encontrar_docx_recente(PREFIXO_CIGARROS)
    docx_charutos = encontrar_docx_recente(PREFIXO_CHARUTOS)

    if not docx_cigarros or not docx_charutos:
        print("\n[ERRO] Coloque os dois arquivos .docx mais recentes (Cigarros e Charutos) na pasta principal.")
        return

    # ETAPA 1: Leitura dos PDFs do DOU
    print("\n[ETAPA 1/4] Lendo resoluções do DOU na pasta 'arquivos_dou/'...")
    registros, caducidades, cancelamentos = analisar_pdfs_dou()

    print("\n" + "-" * 72)
    print(" RESUMO DO DOU ENCONTRADO:")
    print(f"   • Registros Novos (6001/6071):       {len(registros)}")
    print(f"   • Caducidades (6012 - aviso 30d):    {len(caducidades)}")
    print(f"   • Cancelamentos Definitivos (6011):  {len(cancelamentos)}")
    print("-" * 72)

    if registros:
        print("\n  [+] PRODUTOS REGISTRADOS NO DOU:")
        for r in registros:
            print(f"      • [{r['destino']}] {r['marca']} | Empresa: {r['empresa']} | Proc: {r['processo']}")

    if caducidades:
        print("\n  [!] PRODUTOS COM CADUCIDADE NO DOU (Prazo de 30 dias):")
        for c in caducidades:
            print(f"      • [{c['destino']}] {c['marca']} | Empresa: {c['empresa']} | Proc: {c['processo']}")

    if cancelamentos:
        print("\n  [X] PRODUTOS CANCELADOS DEFINITIVAMENTE NO DOU (6011):")
        for x in cancelamentos:
            print(f"      • [{x['destino']}] {x['marca']} | Empresa: {x['empresa']} | Proc: {x['processo']}")

    # ETAPA 2: Atualização dos 2 documentos Word e geração dos PDFs limpos
    print("\n[ETAPA 2/4] Verificando e atualizando os documentos Word...")
    pend_cig, man_cig = processar_documento(
        docx_cigarros, "CIGARROS",
        [r for r in registros if r["destino"] == "CIGARROS"],
        [c for c in caducidades if c["destino"] == "CIGARROS"],
        [x for x in cancelamentos if x["destino"] == "CIGARROS"],
        data_hoje
    )
    pend_cha, man_cha = processar_documento(
        docx_charutos, "CHARUTOS",
        [r for r in registros if r["destino"] == "CHARUTOS"],
        [c for c in caducidades if c["destino"] == "CHARUTOS"],
        [x for x in cancelamentos if x["destino"] == "CHARUTOS"],
        data_hoje
    )

    todos_pendentes = pend_cig + pend_cha
    todas_acoes_manuais = man_cig + man_cha

    # ETAPA 3: Radar de Produtos Próximos do Cancelamento no Terminal
    print("\n[ETAPA 3/4] Radar de Produtos em Prazo de Caducidade (Próximos do Cancelamento):")
    if not todos_pendentes:
        print("  [✔] Nenhum produto em contagem de 30 dias de caducidade nos documentos.")
    else:
        for item in sorted(todos_pendentes, key=lambda x: x["dias_restantes"]):
            d = item["dias_restantes"]
            if d < 0:
                tag = f"VENCIDO há {abs(d)} dia(s) [REMOVER]"
            elif d <= 7:
                tag = f"CRÍTICO: vence em {d} dia(s)"
            elif d <= 15:
                tag = f"ATENÇÃO: vence em {d} dia(s)"
            else:
                tag = f"NO PRAZO: vence em {d} dia(s)"
            print(f"  • [{tag}] {item['marca']} ({item['tipo_produto']}) | {item['empresa']} | Limite: {item['data_limite']}")

    # ETAPA 4: Atualização da Planilha Excel Única
    print(f"\n[ETAPA 4/4] Sincronizando planilha '{ARQUIVO_EXCEL_CANCELAMENTOS}'...")
    excel_mudou, msg_excel = atualizar_planilha_cancelamentos(todos_pendentes, data_hoje)
    print(f"  [{'✔' if excel_mudou else 'i'}] {msg_excel}")

    if todas_acoes_manuais:
        print("\n" + "!" * 72)
        print(" CHECKLIST DE AÇÕES MANUAIS PENDENTES:")
        for am in todas_acoes_manuais:
            print(f"   -> {am}")
        print("!" * 72)

    print("\n" + "=" * 72)
    print("   EXECUÇÃO FINALIZADA COM SUCESSO!   ")
    print("=" * 72)


if __name__ == "__main__":
    main()