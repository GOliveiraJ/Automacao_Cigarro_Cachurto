import os
import re
import copy
import shutil
import unicodedata
from difflib import SequenceMatcher
from datetime import datetime, timedelta
import pdfplumber
import pytesseract
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx2pdf import convert
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# --- CONFIGURAÇÕES ---
PASTA_PDFS = "arquivos_dou"
PASTA_PDFS_PROCESSADOS = os.path.join(PASTA_PDFS, "processados")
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

PADRAO_CNPJ_OFICIAL = re.compile(r'^\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}$')


def limpar_numeros(texto):
    """Retorna apenas dígitos (para comparar CNPJ e Nº de Processo com segurança)"""
    return re.sub(r'\D', '', str(texto or ''))


def chave_alfabetica(texto):
    """Chave de ordenação alfabética em português (ignora acentos, caixa e pontuação)"""
    txt = unicodedata.normalize('NFKD', str(texto or '')).encode('ascii', 'ignore').decode('ascii').upper()
    txt = re.sub(r'^\d+\.\s*', '', txt)
    txt = re.sub(r'[^A-Z0-9\s]', ' ', txt)
    return re.sub(r'\s+', ' ', txt).strip()


def formatar_cnpj(cnpj_digitos):
    """Formata 14 dígitos no padrão oficial XX.XXX.XXX/XXXX-XX"""
    d = limpar_numeros(cnpj_digitos)
    if len(d) != 14:
        return cnpj_digitos
    return f"{d[:2]}.{d[2:5]}.{d[5:8]}/{d[8:12]}-{d[12:]}"


def validar_cnpj_digitos(cnpj_digitos):
    """Valida quantidade de dígitos e dígitos verificadores (módulo 11) de um CNPJ"""
    if len(cnpj_digitos) != 14 or cnpj_digitos == cnpj_digitos[0] * 14:
        return False
    pesos1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
    pesos2 = [6] + pesos1
    for pesos, pos in ((pesos1, 12), (pesos2, 13)):
        soma = sum(int(cnpj_digitos[i]) * pesos[i] for i in range(len(pesos)))
        resto = soma % 11
        dv = 0 if resto < 2 else 11 - resto
        if int(cnpj_digitos[pos]) != dv:
            return False
    return True


def normalizar_endereco(texto):
    """Normaliza logradouro/CEP para comparar endereços ignorando abreviações e acentos"""
    txt = unicodedata.normalize('NFKD', str(texto or '')).encode('ascii', 'ignore').decode('ascii').upper()
    txt = re.sub(r'\bRUA\b', 'R', txt)
    txt = re.sub(r'\bAVENIDA\b', 'AV', txt)
    txt = re.sub(r'\bESTRADA\b', 'EST', txt)
    txt = re.sub(r'\bRODOVIA\b', 'ROD', txt)
    txt = re.sub(r'\bCEP\b', '', txt)
    txt = re.sub(r'[^A-Z0-9\s]', ' ', txt)
    return re.sub(r'\s+', ' ', txt).strip()


def extrair_cep(texto):
    """Extrai os dígitos do CEP de um bloco de endereço"""
    m = re.search(r'CEP\s*:?\s*([\d.\-]+)', str(texto or ''), re.IGNORECASE)
    if m:
        dig = limpar_numeros(m.group(1))
        if len(dig) >= 7:
            return dig
    return ""


def enderecos_sao_iguais(end1, end2):
    """Verifica se dois endereços representam o mesmo local (tolerando abreviações e pontuação)"""
    n1 = normalizar_endereco(end1)
    n2 = normalizar_endereco(end2)
    if not n1 or not n2:
        return False
    if n1 == n2:
        return True
    sim = SequenceMatcher(None, n1, n2).ratio()
    cep1 = extrair_cep(end1)
    cep2 = extrair_cep(end2)
    if cep1 and cep2 and cep1 == cep2 and sim >= 0.65:
        return True
    return sim >= 0.85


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
# 1. LEITURA INTELIGENTE DOS PDFs DO DOU (COLUNAS + OCR + RETIFICAÇÕES)
# ==============================================================================

def extrair_texto_pagina_com_colunas(page):
    """
    Detecta automaticamente as calhas verticais (1, 2 ou 3 colunas) da página do DOU
    usando a posição real das palavras, preservando o início de cada coluna.
    """
    w, h = page.width, page.height
    words = page.extract_words()
    if not words:
        return ""

    top_corpo = h * 0.055
    bot_corpo = h * 0.945

    cabecalho = page.crop((0, 0, w, top_corpo)).extract_text() or ""
    rodape = page.crop((0, bot_corpo, w, h)).extract_text() or ""

    w_int = int(w)
    occ = [0] * (w_int + 1)
    for wd in words:
        if wd['top'] >= top_corpo and wd['bottom'] <= bot_corpo:
            x0 = max(0, int(wd['x0']))
            x1 = min(w_int, int(wd['x1']))
            for x in range(x0, x1 + 1):
                occ[x] += 1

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


def extrair_retificacoes_ggtab(texto):
    """Extrai pares 'Onde se lê' / 'Leia-se' de blocos de RETIFICAÇÃO da GGTAB"""
    retifs = []
    texto_ggtab = re.split(r'\bGER[ÊE]NCIA-GERAL\s+DE\s+TECNOLOGIA', texto, flags=re.IGNORECASE)[0]

    m_inicio = re.search(
        r'Na\s+Resolu[çc][ãa]o\s*[-–]?\s*RE\s+n[º°o]\s*([\d.]+.*?)(?=\bOnde\s+se\s+l[êe]:)',
        texto_ggtab,
        re.IGNORECASE | re.DOTALL
    )
    if not m_inicio:
        return retifs

    ref_re = re.sub(r'\s+', ' ', m_inicio.group(1)).strip()
    corpo_retif = texto_ggtab[m_inicio.end():]

    pares = re.split(r'(?=\bOnde\s+se\s+l[êe]:)', corpo_retif, flags=re.IGNORECASE)
    for par in pares:
        if not re.match(r'\s*Onde\s+se\s+l[êe]:', par, re.IGNORECASE):
            continue
        partes = re.split(r'\bLeia-se:', par, maxsplit=1, flags=re.IGNORECASE)
        onde_txt = partes[0]
        leia_txt = partes[1] if len(partes) > 1 else ""

        def extrair_lado(bloco_lado):
            m_marca = re.search(
                r'Marca:\s*(.*?)(?=\n\s*(?:Processo:|Expediente:|Assunto:|CNPJ:)|$)',
                bloco_lado,
                re.IGNORECASE | re.DOTALL
            )
            m_proc = re.search(r'Processo:\s*([\d./-]+)', bloco_lado, re.IGNORECASE)
            marca = re.sub(r'\s+', ' ', m_marca.group(1)).strip() if m_marca else "-"
            proc = m_proc.group(1).strip() if m_proc else "-"
            return marca, proc

        m_onde, p_onde = extrair_lado(onde_txt)
        m_leia, p_leia = extrair_lado(leia_txt)
        if m_onde != "-" or m_leia != "-":
            retifs.append({
                "ref_re": ref_re,
                "onde_marca": m_onde,
                "onde_proc": p_onde,
                "leia_marca": m_leia,
                "leia_proc": p_leia,
            })
    return retifs


def analisar_pdfs_dou():
    """
    Varre os PDFs em arquivos_dou/ e separa (com deduplicação automática):
    - registros_novos: Assunto 6001 / 6071 em RE de Deferimento
    - caducidades:     Assunto 6012 (mantém na lista com aviso de recolhimento em 30 dias)
    - cancelamentos:   Assunto 6011 (remove a linha definitivamente)
    - indeferimentos:  RE de Indeferimento (apenas sinalização informativa no terminal)
    - retificacoes:    Pares Onde se lê / Leia-se da GGTAB (alerta de conferência manual)
    - arquivos_lidos:  Lista dos nomes de PDFs processados (para arquivamento opcional)
    """
    registros_novos, caducidades, cancelamentos, indeferimentos, retificacoes = [], [], [], [], []
    vistos = set()
    retifs_vistas = set()

    if not os.path.exists(PASTA_PDFS):
        print(f"  [AVISO] Pasta '{PASTA_PDFS}' não encontrada.")
        return registros_novos, caducidades, cancelamentos, indeferimentos, retificacoes, []

    arquivos = [f for f in os.listdir(PASTA_PDFS) if f.lower().endswith('.pdf')]
    if not arquivos:
        print(f"  [AVISO] Nenhum PDF encontrado na pasta '{PASTA_PDFS}'.")
        return registros_novos, caducidades, cancelamentos, indeferimentos, retificacoes, []

    for arq in arquivos:
        caminho = os.path.join(PASTA_PDFS, arq)
        texto = extrair_texto_pdf(caminho)
        data_dou = extrair_data_dou(texto) or datetime.now().strftime("%d/%m/%Y")

        for ret in extrair_retificacoes_ggtab(texto):
            chave_ret = (limpar_numeros(ret["onde_proc"]), limpar_numeros(ret["leia_proc"]), ret["leia_marca"][:40])
            if chave_ret not in retifs_vistas:
                retifs_vistas.add(chave_ret)
                retificacoes.append(ret)

        blocos = re.split(r'(?=RESOLU[ÇC][ÃA]O-RE\s+N[º°o])', texto, flags=re.IGNORECASE)

        for bloco in blocos:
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

                    chave_unica = (limpar_numeros(processo), assunto[:4], "INDEF" if "INDEFERIR" in cabecalho_re else "OUTRO")
                    if processo and chave_unica not in vistos:
                        vistos.add(chave_unica)
                        item = {
                            "re": num_re,
                            "data_dou": data_dou,
                            "empresa": empresa_atual,
                            "cnpj": cnpj_atual,
                            "marca": marca_txt,
                            "processo": processo,
                            "assunto": assunto,
                            "destino": "CIGARROS" if eh_cigarro(marca_txt) else "CHARUTOS"
                        }

                        if "6012" in assunto or "CADUCIDADE" in assunto.upper():
                            caducidades.append(item)
                        elif "6011" in assunto:
                            cancelamentos.append(item)
                        elif "INDEFERIR" in cabecalho_re:
                            indeferimentos.append(item)
                        elif ("6001" in assunto or "6071" in assunto) and "DEFERIR" in cabecalho_re:
                            registros_novos.append(item)

                    i = j + 1
                    continue
                i += 1

    return registros_novos, caducidades, cancelamentos, indeferimentos, retificacoes, arquivos


# ==============================================================================
# 2. DESTAQUES AMARELOS (APENAS WORD), ORDENAÇÃO ALFABÉTICA, CNPJs E PDF LIMPO
# ==============================================================================

def localizar_limites_toc(body):
    """Retorna (children, idx_inicio_toc, idx_fim_toc) do índice EMPRESAS (campo TOC)"""
    ch_list = list(body.iterchildren())
    ini = fim = None
    for i, ch in enumerate(ch_list):
        flds = [f.get(qn('w:fldCharType')) for f in ch.xpath('.//*[local-name()="fldChar"]')]
        if 'begin' in flds and ini is None:
            instr = "".join(t.text or "" for t in ch.xpath('.//*[local-name()="instrText"]'))
            if 'TOC' in instr.upper():
                ini = i
        elif 'end' in flds and ini is not None:
            fim = i
            break
    return ch_list, ini, fim


def extrair_runs_abertura_toc(p_el):
    """Desanexa e retorna os runs de abertura do campo TOC (begin .. separate) do 1º item do índice"""
    runs_campo = []
    for child_r in list(p_el):
        if child_r.tag == qn('w:r'):
            runs_campo.append(child_r)
            if child_r.xpath('.//*[local-name()="fldChar"][@*[local-name()="fldCharType"]="separate"]'):
                break
        elif child_r.tag == qn('w:hyperlink'):
            break
    tem_begin = any(r.xpath('.//*[local-name()="fldChar"][@*[local-name()="fldCharType"]="begin"]') for r in runs_campo)
    tem_sep = any(r.xpath('.//*[local-name()="fldChar"][@*[local-name()="fldCharType"]="separate"]') for r in runs_campo)
    if not (tem_begin and tem_sep):
        return []
    for r_el in runs_campo:
        p_el.remove(r_el)
    return runs_campo


def inserir_runs_abertura_toc(p_el, runs_campo):
    """Reinsere os runs de abertura do campo TOC (begin .. separate) no 1º parágrafo do índice"""
    if not runs_campo:
        return
    insert_pos = 1 if (len(p_el) > 0 and p_el[0].tag == qn('w:pPr')) else 0
    for r_el in reversed(runs_campo):
        p_el.insert(insert_pos, r_el)


def limpar_bookmarks_orfaos_entre_blocos(doc):
    """Remove bookmarks não referenciados por hiperlinks que cruzem múltiplos elementos do corpo"""
    body = doc.element.body
    anchors_usados = {
        h.get(qn('w:anchor'))
        for h in doc.element.xpath('.//*[local-name()="hyperlink"]')
        if h.get(qn('w:anchor'))
    }
    starts = {}
    ends = {}
    for idx, ch in enumerate(body.iterchildren()):
        for b in ch.xpath('.//*[local-name()="bookmarkStart"]'):
            starts[b.get(qn('w:id'))] = (idx, b.get(qn('w:name')), b)
        for b in ch.xpath('.//*[local-name()="bookmarkEnd"]'):
            ends[b.get(qn('w:id'))] = (idx, b)

    for bid, (s_idx, bname, b_start) in starts.items():
        e_info = ends.get(bid)
        e_idx = e_info[0] if e_info else None
        if e_idx != s_idx and bname not in anchors_usados:
            if b_start.getparent() is not None:
                b_start.getparent().remove(b_start)
            if e_info and e_info[1].getparent() is not None:
                e_info[1].getparent().remove(e_info[1])


def aplicar_highlight_amarelo_no_elemento(elemento_xml):
    """
    Aplica marcação amarela (<w:highlight w:val="yellow"/>) em todos os runs de texto
    dentro de um elemento XML (parágrafo, linha de tabela, célula ou entrada do índice),
    ignorando runs de controle de campo (fldChar / instrText).
    """
    if elemento_xml is None or elemento_xml.getparent() is None:
        return 0
    aplicados = 0
    runs = [elemento_xml] if elemento_xml.tag == qn('w:r') else elemento_xml.xpath('.//*[local-name()="r"]')
    for r in runs:
        tem_conteudo = bool(r.xpath('./*[local-name()="t" or local-name()="tab"]'))
        tem_controle = bool(r.xpath('./*[local-name()="fldChar" or local-name()="instrText"]'))
        if not tem_conteudo or tem_controle:
            continue
        rpr = r.get_or_add_rPr()
        rpr.highlight_val = WD_COLOR_INDEX.YELLOW
        aplicados += 1
    return aplicados


def destacar_empresa_no_indice(doc, bookmarks_empresa, nome_empresa):
    """Destaca em amarelo a entrada da empresa dentro do índice EMPRESAS (TOC)"""
    children, toc_i, toc_f = localizar_limites_toc(doc.element.body)
    if toc_i is None or toc_f is None:
        return 0

    toc_paragrafos = children[toc_i:toc_f]
    anchors_alvo = set(bookmarks_empresa or [])
    p_alvo = None

    for p_el in toc_paragrafos:
        hlinks = p_el.xpath('.//*[local-name()="hyperlink"]')
        anchors_p = {h.get(qn('w:anchor')) for h in hlinks if h.get(qn('w:anchor'))}
        if anchors_alvo and anchors_alvo.intersection(anchors_p):
            p_alvo = p_el
            break

    if p_alvo is None and nome_empresa:
        nome_norm = chave_alfabetica(nome_empresa)
        for p_el in toc_paragrafos:
            txt_p = chave_alfabetica("".join(t.text or "" for t in p_el.xpath('.//*[local-name()="t"]')))
            if nome_norm and nome_norm == txt_p:
                p_alvo = p_el
                break

    if p_alvo is not None:
        return aplicar_highlight_amarelo_no_elemento(p_alvo)
    return 0


def remover_marcacoes_amarelas_xml(doc):
    """Remove 100% dos destaques amarelos no XML (corpo, tabelas, índice, cabeçalhos e rodapés)"""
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
    """Gera o PDF oficial 100% limpo a partir de uma cópia temporária sem nenhum destaque amarelo"""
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
    """Padroniza '(ATUALIZADA EM ...)' para Calibri 9pt Negrito (padrão oficial)"""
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
    """Atualiza '(ATUALIZADA EM DD DE MÊS DE AAAA)' mantendo Calibri 9pt Negrito"""
    nova_data_txt = f"(ATUALIZADA EM {data_hoje.day:02d} DE {MESES_EXTENSO[data_hoje.month]} DE {data_hoje.year})"
    padrao = re.compile(r'\(ATUALIZADA EM \d{1,2} DE [A-ZÇ]+ DE \d{4}\)', re.IGNORECASE)
    atualizados = []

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
                    atualizados.append(p._p)
    return atualizados


def substituir_cnpj_no_paragrafo(paragrafo, cnpj_formatado):
    """Substitui o valor do CNPJ no parágrafo preservando exatamente fonte, tamanho e negrito"""
    padrao_valor = re.compile(r'([\d./-]{11,22})')
    for run in paragrafo.runs:
        if padrao_valor.search(run.text):
            run.text = padrao_valor.sub(cnpj_formatado, run.text, count=1)
            return True
    if paragrafo.runs:
        novo_txt = re.sub(
            r'(CNPJ\s*:\s*)([\d./-]+)',
            rf'\g<1>{cnpj_formatado}',
            paragrafo.text,
            count=1,
            flags=re.IGNORECASE
        )
        paragrafo.runs[0].text = novo_txt
        for r in paragrafo.runs[1:]:
            r.text = ""
        return True
    return False


def mapear_blocos_empresas(doc):
    """
    Mapeia cada bloco completo de empresa no corpo do documento:
    - Título (parágrafo não-vazio imediatamente anterior ao CNPJ), bookmarks do TOC,
      parágrafo do CNPJ, endereço, conjunto de processos, tabela e elementos XML do bloco.
    """
    body = doc.element.body
    children = list(body.iterchildren())
    tabelas_obj = {t._tbl: t for t in doc.tables}
    paragrafos_obj = {p._p: p for p in doc.paragraphs}

    blocos = []
    for idx, child in enumerate(children):
        if child not in paragrafos_obj:
            continue
        p_cnpj = paragrafos_obj[child]
        m = re.search(r'CNPJ:\s*([\d./-]+)', p_cnpj.text, re.IGNORECASE)
        if not m:
            continue

        cnpj_bruto = m.group(1).strip()
        cnpj_limpo = limpar_numeros(cnpj_bruto)

        titulo_idx = None
        for k in range(idx - 1, -1, -1):
            if children[k] in paragrafos_obj and paragrafos_obj[children[k]].text.strip():
                titulo_idx = k
                break
        if titulo_idx is None:
            continue

        p_titulo = paragrafos_obj[children[titulo_idx]]
        nome_empresa = re.sub(r'^\d+\.\s*', '', p_titulo.text.strip()).strip()
        bookmarks = [
            b.get(qn('w:name'))
            for b in children[titulo_idx].xpath('.//*[local-name()="bookmarkStart"]')
            if b.get(qn('w:name'))
        ]

        tabela_idx = None
        linhas_endereco = []
        for k in range(idx + 1, len(children)):
            ch = children[k]
            if ch in tabelas_obj:
                tabela_idx = k
                break
            elif ch in paragrafos_obj:
                t_sub = paragrafos_obj[ch].text.strip()
                if t_sub and not t_sub.lower().startswith("em atendimento"):
                    linhas_endereco.append(t_sub)
                if re.search(r'CNPJ:\s*([\d./-]+)', t_sub, re.IGNORECASE):
                    break

        if tabela_idx is None:
            continue

        tabela = tabelas_obj[children[tabela_idx]]
        processos = set()
        for row in tabela.rows[1:]:
            if not row.cells:
                continue
            pl = limpar_numeros(row.cells[-1].text)
            if pl:
                processos.add(pl)

        fim_idx = tabela_idx
        for k in range(tabela_idx + 1, len(children)):
            ch = children[k]
            if ch in paragrafos_obj and not paragrafos_obj[ch].text.strip():
                fim_idx = k
            else:
                break

        blocos.append({
            "empresa": nome_empresa,
            "paragrafo_titulo": p_titulo,
            "cnpj_bruto": cnpj_bruto,
            "cnpj_limpo": cnpj_limpo,
            "paragrafo_cnpj": p_cnpj,
            "bookmarks": bookmarks,
            "endereco": " | ".join(linhas_endereco),
            "processos": processos,
            "tabela": tabela,
            "elementos_bloco": children[titulo_idx:fim_idx + 1],
        })

    return blocos



def _set_ppr_flag(p_el, tag_local, ativar=True):
    """Define ou remove uma flag booleana OOXML (<w:keepNext/>, <w:keepLines/>) dentro de <w:pPr>"""
    ppr = p_el.find(qn('w:pPr'))
    if ppr is None:
        if not ativar:
            return False
        ppr = OxmlElement('w:pPr')
        p_el.insert(0, ppr)

    el = ppr.find(qn(f'w:{tag_local}'))
    if ativar:
        if el is None:
            el = OxmlElement(f'w:{tag_local}')
            pstyle = ppr.find(qn('w:pStyle'))
            pos = (list(ppr).index(pstyle) + 1) if pstyle is not None else 0
            ppr.insert(pos, el)
            return True
        elif el.get(qn('w:val')) in ('0', 'false', 'off'):
            el.attrib.pop(qn('w:val'), None)
            return True
        return False
    else:
        if el is not None:
            ppr.remove(el)
            return True
        return False


def _set_trpr_flag(tr_el, tag_local, ativar=True):
    """Define ou remove uma flag OOXML (<w:tblHeader/>, <w:cantSplit/>) dentro de <w:trPr>"""
    trpr = tr_el.find(qn('w:trPr'))
    if trpr is None:
        if not ativar:
            return False
        trpr = OxmlElement('w:trPr')
        tr_el.insert(0, trpr)

    el = trpr.find(qn(f'w:{tag_local}'))
    if ativar:
        if el is None:
            el = OxmlElement(f'w:{tag_local}')
            trpr.append(el)
            return True
        elif el.get(qn('w:val')) in ('0', 'false', 'off'):
            el.attrib.pop(qn('w:val'), None)
            return True
        return False
    else:
        if el is not None:
            trpr.remove(el)
            return True
        return False


def padronizar_paginacao_documento(doc, blocos=None):
    """
    Aplica regras profissionais de paginação OOXML em todo o documento para garantir
    que Word e PDF nunca quebrem blocos ou cabeçalhos de tabela entre páginas:
    1. Bloco de identificação da empresa (Título + CNPJ + Endereço + Cidade/UF/CEP + Nota Judicial):
       mantém todas as linhas juntas entre si e presas à tabela abaixo (<w:keepNext/> + <w:keepLines/>).
    2. Linha de cabeçalho da tabela (MARCAS | TAMANHO | Nº PROCESSO):
       - remove <w:tblHeader/> para NÃO repetir o cabeçalho MARCAS na continuação da mesma empresa;
       - <w:keepNext/> nas células: nunca fica sozinha no fim da página sem o produto 1;
       - <w:cantSplit/>: nunca se divide entre páginas.
    3. Linhas de produtos (dados):
       - <w:cantSplit/>: nenhum produto (com seu texto de recurso/caducidade) é cortado ao meio;
       - sem <w:keepNext/> nas linhas de dados nem nos espaçadores pós-tabela, permitindo
         quebra limpa entre produtos e entre empresas diferentes.
    Retorna a quantidade de ajustes aplicados (0 se o documento já estiver 100% padronizado).
    """
    if blocos is None:
        blocos = mapear_blocos_empresas(doc)

    ajustes = 0
    for b in blocos:
        tbl_el = b["tabela"]._tbl
        antes_da_tabela = True
        for el in b["elementos_bloco"]:
            if el == tbl_el:
                antes_da_tabela = False
                continue
            if el.tag == qn('w:p'):
                if antes_da_tabela:
                    if _set_ppr_flag(el, 'keepNext', True):
                        ajustes += 1
                    if _set_ppr_flag(el, 'keepLines', True):
                        ajustes += 1
                else:
                    # Espaçadores após a tabela não devem prender uma empresa na próxima
                    if _set_ppr_flag(el, 'keepNext', False):
                        ajustes += 1

        trs = tbl_el.xpath('./*[local-name()="tr"]')
        if trs:
            # Linha 0 = cabeçalho MARCAS | TAMANHO | Nº PROCESSO (sem repetição nas páginas seguintes)
            tr0 = trs[0]
            if _set_trpr_flag(tr0, 'tblHeader', False):
                ajustes += 1
            if _set_trpr_flag(tr0, 'cantSplit', True):
                ajustes += 1
            for p_el in tr0.xpath('.//*[local-name()="p"]'):
                if _set_ppr_flag(p_el, 'keepNext', True):
                    ajustes += 1
                if _set_ppr_flag(p_el, 'keepLines', True):
                    ajustes += 1

            # Linhas 1..N = produtos
            for tr_dado in trs[1:]:
                if _set_trpr_flag(tr_dado, 'tblHeader', False):
                    ajustes += 1
                if _set_trpr_flag(tr_dado, 'cantSplit', True):
                    ajustes += 1
                for p_el in tr_dado.xpath('.//*[local-name()="p"]'):
                    if _set_ppr_flag(p_el, 'keepNext', False):
                        ajustes += 1

    return ajustes



def _obter_left_indent_numeracao(doc, num_id):
    """Retorna o w:left (em twips) do nível 0 da numeração associada ao numId, ou 0."""
    if not num_id:
        return 0
    try:
        num_part = doc.part.numbering_part
        if num_part is None:
            return 0
        root = num_part.element
        abs_id = None
        for num in root.xpath('.//*[local-name()="num"]'):
            if num.get(qn('w:numId')) == str(num_id):
                ab = num.find(qn('w:abstractNumId'))
                if ab is not None:
                    abs_id = ab.get(qn('w:val'))
                break
        if not abs_id:
            return 0
        for an in root.xpath('.//*[local-name()="abstractNum"]'):
            if an.get(qn('w:abstractNumId')) == str(abs_id):
                lvl0 = an.xpath('./*[local-name()="lvl"][@*[local-name()="ilvl"]="0"]')
                if lvl0:
                    ind = lvl0[0].find('.//' + qn('w:ind'))
                    if ind is not None and (ind.get(qn('w:left')) or '').isdigit():
                        return int(ind.get(qn('w:left')))
                break
    except Exception:
        pass
    return 0


def padronizar_alinhamento_titulos_empresas(doc, blocos=None):
    """
    Corrige desalinhamentos de recuo (<w:ind>) e tabulação (<w:tabs>) nos títulos das
    empresas (ex.: item 10. QUALITY IN TABACOS e 11. SOUZA CRUZ na relação de Cigarros,
    cuja numeração herda recuo de 4046 twips quando o parágrafo não tem <w:ind> explícito).
    Usa o 1º título de empresa do documento como referência canônica.
    """
    if blocos is None:
        blocos = mapear_blocos_empresas(doc)
    if not blocos:
        return 0

    p0 = blocos[0]["paragrafo_titulo"]._p
    ppr0 = p0.find(qn('w:pPr'))
    if ppr0 is None:
        return 0

    np0 = ppr0.find(qn('w:numPr'))
    nid0_el = np0.find(qn('w:numId')) if np0 is not None else None
    num_id_padrao = nid0_el.get(qn('w:val')) if nid0_el is not None else None

    ind_modelo = ppr0.find(qn('w:ind'))
    tabs_modelo = ppr0.find(qn('w:tabs'))

    left_numeracao = _obter_left_indent_numeracao(doc, num_id_padrao)

    precisa_padronizar = left_numeracao >= 1500
    if not precisa_padronizar:
        for b in blocos:
            ppr = b["paragrafo_titulo"]._p.find(qn('w:pPr'))
            if ppr is None:
                continue
            ind = ppr.find(qn('w:ind'))
            if ind is not None and (ind.get(qn('w:left')) or '').isdigit() and int(ind.get(qn('w:left'))) >= 1500:
                precisa_padronizar = True
                break
            tabs = ppr.find(qn('w:tabs'))
            if tabs is not None:
                for t in tabs:
                    if t.get(qn('w:val')) == 'num' and (t.get(qn('w:pos')) or '').isdigit() and int(t.get(qn('w:pos'))) >= 1500:
                        precisa_padronizar = True
                        break
            if precisa_padronizar:
                break

    if not precisa_padronizar or ind_modelo is None:
        return 0

    def _attrs_ind(el):
        if el is None:
            return None
        return tuple(sorted((k, v) for k, v in el.attrib.items()))

    def _attrs_tabs(el):
        if el is None:
            return None
        return tuple(tuple(sorted((k, v) for k, v in child.attrib.items())) for child in el)

    chave_ind_mod = _attrs_ind(ind_modelo)
    chave_tabs_mod = _attrs_tabs(tabs_modelo)

    ajustes = 0
    for b in blocos:
        p_el = b["paragrafo_titulo"]._p
        ppr = p_el.find(qn('w:pPr'))
        if ppr is None:
            ppr = OxmlElement('w:pPr')
            p_el.insert(0, ppr)

        ind_atual = ppr.find(qn('w:ind'))
        if _attrs_ind(ind_atual) != chave_ind_mod:
            if ind_atual is not None:
                ppr.remove(ind_atual)
            novo_ind = copy.deepcopy(ind_modelo)
            ref_el = ppr.find(qn('w:jc'))
            if ref_el is None:
                ref_el = ppr.find(qn('w:rPr'))
            if ref_el is not None:
                ppr.insert(list(ppr).index(ref_el), novo_ind)
            else:
                ppr.append(novo_ind)
            ajustes += 1

        if tabs_modelo is not None:
            tabs_atual = ppr.find(qn('w:tabs'))
            if _attrs_tabs(tabs_atual) != chave_tabs_mod:
                if tabs_atual is not None:
                    ppr.remove(tabs_atual)
                novo_tabs = copy.deepcopy(tabs_modelo)
                ref_el = None
                for tag_ref in ('w:spacing', 'w:ind', 'w:jc', 'w:rPr'):
                    ref_el = ppr.find(qn(tag_ref))
                    if ref_el is not None:
                        break
                if ref_el is not None:
                    ppr.insert(list(ppr).index(ref_el), novo_tabs)
                else:
                    ppr.append(novo_tabs)
                ajustes += 1

    return ajustes


def unificar_numid_titulos(blocos, num_id_padrao):
    """Garante que todos os títulos de empresa no corpo usem o mesmo numId (1., 2., ..., N.)"""
    if not num_id_padrao:
        return
    for b in blocos:
        np = b["paragrafo_titulo"]._p.find('.//' + qn('w:numPr'))
        if np is not None:
            nid_el = np.find(qn('w:numId'))
            if nid_el is not None and nid_el.get(qn('w:val')) != num_id_padrao:
                nid_el.set(qn('w:val'), num_id_padrao)


def ordenar_empresas_alfabeticamente(doc):
    """
    Garante ordem alfabética rigorosa (ignorando acentos/pontuação) TANTO:
    - no índice EMPRESAS das primeiras páginas (renumerando de 1. até N., mantendo hyperlinks e TOC),
    - quanto nos blocos de empresas no decorrer do documento (unificando a numeração 1..N).
    Retorna: (alterou, elementos_movidos_corpo, empresas_movidas_indice)
    """
    body = doc.element.body
    blocos = mapear_blocos_empresas(doc)
    if not blocos:
        return False, [], []

    np0 = blocos[0]["paragrafo_titulo"]._p.find('.//' + qn('w:numPr'))
    nid0_el = np0.find(qn('w:numId')) if np0 is not None else None
    num_id_padrao = nid0_el.get(qn('w:val')) if nid0_el is not None else None

    blocos_ordenados = sorted(blocos, key=lambda b: chave_alfabetica(b["empresa"]))
    body_precisa_ordenar = [b["empresa"] for b in blocos] != [b["empresa"] for b in blocos_ordenados]

    numid_divergente = False
    if num_id_padrao:
        for b in blocos:
            np = b["paragrafo_titulo"]._p.find('.//' + qn('w:numPr'))
            nid_el = np.find(qn('w:numId')) if np is not None else None
            if nid_el is not None and nid_el.get(qn('w:val')) != num_id_padrao:
                numid_divergente = True
                break

    children, toc_i, toc_f = localizar_limites_toc(body)
    toc_precisa_ordenar = False
    if toc_i is not None and toc_f is not None:
        toc_paragrafos = children[toc_i:toc_f]
        nomes_toc_atuais = []
        nums_toc_atuais = []
        for p_el in toc_paragrafos:
            txt_full = "".join(t.text or "" for t in p_el.xpath('.//*[local-name()="t"]')).strip()
            m_num = re.match(r'^(\d+)\.', txt_full)
            nums_toc_atuais.append(int(m_num.group(1)) if m_num else -1)
            nomes_toc_atuais.append(re.sub(r'^\d+\.\s*', '', txt_full).strip())
        nomes_toc_ord = sorted(nomes_toc_atuais, key=chave_alfabetica)
        nums_esperados = list(range(1, len(toc_paragrafos) + 1))
        if nomes_toc_atuais != nomes_toc_ord or nums_toc_atuais != nums_esperados:
            toc_precisa_ordenar = True

    if not body_precisa_ordenar and not toc_precisa_ordenar and not numid_divergente:
        return False, [], []

    elementos_movidos = []
    empresas_movidas_indice = []

    if body_precisa_ordenar:
        limpar_bookmarks_orfaos_entre_blocos(doc)
        pos_orig = {id(b["paragrafo_titulo"]._p): i for i, b in enumerate(blocos)}
        for nova_pos, b in enumerate(blocos_ordenados):
            if pos_orig[id(b["paragrafo_titulo"]._p)] != nova_pos:
                elementos_movidos.append(b["paragrafo_titulo"]._p)
                empresas_movidas_indice.append((tuple(b["bookmarks"]), b["empresa"]))

        primeiro_el = blocos[0]["elementos_bloco"][0]
        idx_insercao_body = list(body).index(primeiro_el)

        for b in blocos:
            for el in b["elementos_bloco"]:
                if el.getparent() is not None:
                    el.getparent().remove(el)

        cursor = idx_insercao_body
        for b in blocos_ordenados:
            for el in b["elementos_bloco"]:
                body.insert(cursor, el)
                cursor += 1

    unificar_numid_titulos(blocos_ordenados, num_id_padrao)

    children, toc_i, toc_f = localizar_limites_toc(body)
    if toc_i is not None and toc_f is not None:
        toc_paragrafos = children[toc_i:toc_f]
        if toc_paragrafos:
            runs_abertura = extrair_runs_abertura_toc(toc_paragrafos[0])

            def chave_toc(p_el):
                txt = "".join(t.text or "" for t in p_el.xpath('.//*[local-name()="t"]')).strip()
                return chave_alfabetica(re.sub(r'^\d+\.\s*', '', txt))

            toc_ordenados = sorted(toc_paragrafos, key=chave_toc)

            for p_el in toc_paragrafos:
                if p_el.getparent() is not None:
                    p_el.getparent().remove(p_el)

            cursor = toc_i
            for p_el in toc_ordenados:
                body.insert(cursor, p_el)
                cursor += 1

            inserir_runs_abertura_toc(toc_ordenados[0], runs_abertura)

            num = 1
            for p_el in toc_ordenados:
                for t_el in p_el.xpath('.//*[local-name()="t"]'):
                    if t_el.text and re.match(r'^\s*\d+\.\s*$', t_el.text):
                        t_el.text = f"{num}."
                        num += 1
                        break
                    elif t_el.text and re.match(r'^\s*\d+\.\s+', t_el.text):
                        t_el.text = re.sub(r'^\s*\d+\.', f'{num}.', t_el.text, count=1)
                        num += 1
                        break

    return True, elementos_movidos, empresas_movidas_indice


def inserir_empresa_nova_no_word(doc, nome_empresa, cnpj_formatado, end_linha1, end_linha2, marca_texto, processo, tamanho=None):
    """
    Cria um bloco completo para uma empresa nova (clonando um modelo limpo existente),
    adiciona no corpo e no índice EMPRESAS com bookmark/hyperlink único e já organiza
    TODO o documento (índice 1..N + corpo) em ordem alfabética.
    Retorna: (novos_elementos_xml, novo_bookmark_name)
    """
    body = doc.element.body
    blocos = mapear_blocos_empresas(doc)
    if not blocos:
        return [], None

    bloco_modelo = None
    for b in blocos:
        tem_decisao = any(
            "em atendimento" in "".join(t.text or "" for t in el.xpath('.//*[local-name()="t"]')).lower()
            for el in b["elementos_bloco"]
        )
        if not tem_decisao:
            bloco_modelo = b
            break
    if bloco_modelo is None:
        bloco_modelo = blocos[0]

    ids_existentes = [
        int(b.get(qn('w:id')))
        for b in doc.element.xpath('.//*[local-name()="bookmarkStart"]')
        if (b.get(qn('w:id')) or '').isdigit()
    ]
    novo_bm_id = str((max(ids_existentes) + 1) if ids_existentes else 9000)
    novo_bm_name = f"_TocAuto{novo_bm_id}"

    p_titulo_novo = copy.deepcopy(bloco_modelo["paragrafo_titulo"]._p)
    p_cnpj_novo = copy.deepcopy(bloco_modelo["paragrafo_cnpj"]._p)

    els_modelo = bloco_modelo["elementos_bloco"]
    idx_cnpj_mod = els_modelo.index(bloco_modelo["paragrafo_cnpj"]._p)
    idx_tbl_mod = els_modelo.index(bloco_modelo["tabela"]._tbl)
    p_end_mod = els_modelo[idx_cnpj_mod + 1] if (idx_cnpj_mod + 1 < idx_tbl_mod) else bloco_modelo["paragrafo_cnpj"]._p
    p_end1_novo = copy.deepcopy(p_end_mod)
    p_end2_novo = copy.deepcopy(p_end_mod)
    tbl_nova = copy.deepcopy(bloco_modelo["tabela"]._tbl)
    p_espaco = OxmlElement('w:p')

    def limpar_bookmarks_el(el):
        for tag in ('bookmarkStart', 'bookmarkEnd'):
            for bm in el.xpath(f'.//*[local-name()="{tag}"]'):
                if bm.getparent() is not None:
                    bm.getparent().remove(bm)

    def set_p_xml_text(p_el, texto):
        runs = p_el.xpath('./*[local-name()="r"]')
        if runs:
            r0 = runs[0]
            ts = r0.xpath('./*[local-name()="t"]')
            if ts:
                ts[0].text = texto
                for t_extra in ts[1:]:
                    r0.remove(t_extra)
            else:
                t_el = OxmlElement('w:t')
                t_el.text = texto
                r0.append(t_el)
            for r_extra in runs[1:]:
                p_el.remove(r_extra)
        else:
            r_el = OxmlElement('w:r')
            t_el = OxmlElement('w:t')
            t_el.text = texto
            r_el.append(t_el)
            p_el.append(r_el)

    for el in (p_titulo_novo, p_cnpj_novo, p_end1_novo, p_end2_novo):
        limpar_bookmarks_el(el)

    set_p_xml_text(p_titulo_novo, nome_empresa.upper())
    bm_start = OxmlElement('w:bookmarkStart')
    bm_start.set(qn('w:id'), novo_bm_id)
    bm_start.set(qn('w:name'), novo_bm_name)
    bm_end = OxmlElement('w:bookmarkEnd')
    bm_end.set(qn('w:id'), novo_bm_id)
    insert_pos = 1 if (len(p_titulo_novo) > 0 and p_titulo_novo[0].tag == qn('w:pPr')) else 0
    p_titulo_novo.insert(insert_pos, bm_start)
    p_titulo_novo.append(bm_end)

    set_p_xml_text(p_cnpj_novo, f"CNPJ: {cnpj_formatado}")
    set_p_xml_text(p_end1_novo, end_linha1.upper())
    set_p_xml_text(p_end2_novo, end_linha2.upper())

    trs = tbl_nova.xpath('./*[local-name()="tr"]')
    for tr_extra in trs[2:]:
        tbl_nova.remove(tr_extra)
    if len(trs) >= 2:
        tcs = trs[1].xpath('./*[local-name()="tc"]')

        def set_tc_text(tc_el, texto):
            ps = tc_el.xpath('./*[local-name()="p"]')
            for p_extra in ps[1:]:
                tc_el.remove(p_extra)
            if ps:
                set_p_xml_text(ps[0], texto)

        if len(tcs) >= 3 and tamanho is not None:
            set_tc_text(tcs[0], marca_texto)
            set_tc_text(tcs[1], tamanho)
            set_tc_text(tcs[2], processo)
        elif len(tcs) >= 2:
            set_tc_text(tcs[0], marca_texto)
            set_tc_text(tcs[-1], processo)

    novos_elementos = [p_titulo_novo, p_cnpj_novo, p_end1_novo, p_end2_novo, tbl_nova, p_espaco]

    sect_pr = body.find(qn('w:sectPr'))
    pos_fim = list(body).index(sect_pr) if sect_pr is not None else len(body)
    for idx_off, el in enumerate(novos_elementos):
        body.insert(pos_fim + idx_off, el)

    children, toc_i, toc_f = localizar_limites_toc(body)
    if toc_i is not None and toc_f is not None and toc_f > toc_i:
        p_toc_base = children[toc_i + 1] if (toc_f - toc_i) > 1 else children[toc_i]
        p_toc_novo = copy.deepcopy(p_toc_base)
        extrair_runs_abertura_toc(p_toc_novo)
        hlinks = p_toc_novo.xpath('.//*[local-name()="hyperlink"]')
        if hlinks:
            hlinks[0].set(qn('w:anchor'), novo_bm_name)
            ts = hlinks[0].xpath('.//*[local-name()="t"]')
            num_achado = False
            nome_definido = False
            for t_el in ts:
                if not num_achado and t_el.text and re.match(r'^\s*\d+\.\s*$', t_el.text):
                    t_el.text = "999."
                    num_achado = True
                elif not nome_definido:
                    t_el.text = nome_empresa.upper()
                    nome_definido = True
                else:
                    t_el.text = ""
        body.insert(toc_f, p_toc_novo)

    ordenar_empresas_alfabeticamente(doc)
    return [p_titulo_novo, p_cnpj_novo, p_end1_novo, p_end2_novo, tbl_nova], novo_bm_name


def remover_bloco_e_atualizar_indice(doc, bloco):
    """
    Remove o bloco completo da empresa no corpo do documento E sua entrada no índice
    (EMPRESAS), preservando integralmente o campo TOC (begin/separate/end) e
    renumerando todas as entradas restantes sequencialmente (1., 2., 3., ...).
    """
    body = doc.element.body

    for el in bloco["elementos_bloco"]:
        if el.getparent() is not None:
            el.getparent().remove(el)

    children, toc_i, toc_f = localizar_limites_toc(body)
    if toc_i is None or toc_f is None:
        return True

    toc_paragrafos = children[toc_i:toc_f]
    anchors_alvo = set(bloco["bookmarks"])

    p_remover = None
    for p_el in toc_paragrafos:
        hlinks = p_el.xpath('.//*[local-name()="hyperlink"]')
        anchors_p = {h.get(qn('w:anchor')) for h in hlinks if h.get(qn('w:anchor'))}
        if anchors_alvo and anchors_alvo.intersection(anchors_p):
            p_remover = p_el
            break

    if p_remover is None:
        nome_norm = chave_alfabetica(bloco["empresa"])
        for p_el in reversed(toc_paragrafos):
            txt_p = chave_alfabetica("".join(t.text or "" for t in p_el.xpath('.//*[local-name()="t"]')))
            if nome_norm and nome_norm == txt_p:
                p_remover = p_el
                break

    if p_remover is not None:
        if p_remover == toc_paragrafos[0] and len(toc_paragrafos) > 1:
            runs_abertura = extrair_runs_abertura_toc(p_remover)
            inserir_runs_abertura_toc(toc_paragrafos[1], runs_abertura)
        p_remover.getparent().remove(p_remover)

    children_atual, toc_i, toc_f = localizar_limites_toc(body)
    if toc_i is not None and toc_f is not None:
        num = 1
        for p_el in children_atual[toc_i:toc_f]:
            for t_el in p_el.xpath('.//*[local-name()="t"]'):
                if t_el.text and re.match(r'^\s*\d+\.\s*$', t_el.text):
                    t_el.text = f"{num}."
                    num += 1
                    break
                elif t_el.text and re.match(r'^\s*\d+\.\s+', t_el.text):
                    t_el.text = re.sub(r'^\s*\d+\.', f'{num}.', t_el.text, count=1)
                    num += 1
                    break

    return True


def auditar_e_corrigir_base_word(doc, tipo_lista):
    """
    Audita o .docx base e aplica correções antes de gerar Word e PDF:
    1. Padronização assistida de CNPJs (XX.XXX.XXX/XXXX-XX) para CNPJs válidos.
    2. Exclusão assistida de empresas duplicadas (mesmo CNPJ, mesmos produtos e mesmo endereço).
    3. Ordenação alfabética automática das empresas no índice (1..N) e no corpo do documento.
    """
    blocos = mapear_blocos_empresas(doc)
    houve_correcao = False
    alertas_manuais = []
    elementos_destaque = []
    empresas_destaque_indice = []

    cnpjs_para_formatar = []
    cnpjs_invalidos = []

    for b in blocos:
        if len(b["cnpj_limpo"]) != 14 or not validar_cnpj_digitos(b["cnpj_limpo"]):
            cnpjs_invalidos.append(b)
        elif not PADRAO_CNPJ_OFICIAL.match(b["cnpj_bruto"]):
            cnpjs_para_formatar.append(b)

    if cnpjs_invalidos:
        print(f"  [!] CNPJ(s) INVÁLIDO(s) no .docx base (conferir manualmente):")
        for b in cnpjs_invalidos:
            msg = f"CNPJ inválido ({len(b['cnpj_limpo'])} dígitos): '{b['cnpj_bruto']}' — Empresa: {b['empresa']}"
            print(f"      • {msg}")
            alertas_manuais.append(f"[{tipo_lista}] {msg}")

    if cnpjs_para_formatar:
        print(f"\n  [!] AUDITORIA DE CNPJ — {len(cnpjs_para_formatar)} CNPJ(s) com formatação incorreta em {tipo_lista}:")
        for b in cnpjs_para_formatar:
            print(f"      • {b['empresa']}: '{b['cnpj_bruto']}'  --->  '{formatar_cnpj(b['cnpj_limpo'])}'")

        resp = input("  [?] Deseja corrigir a formatação desses CNPJs no Word e no PDF agora? (S/N): ").strip().upper()
        if resp in ("S", "SIM"):
            corrigidos = 0
            for b in cnpjs_para_formatar:
                novo = formatar_cnpj(b["cnpj_limpo"])
                if substituir_cnpj_no_paragrafo(b["paragrafo_cnpj"], novo):
                    b["cnpj_bruto"] = novo
                    elementos_destaque.append(b["paragrafo_cnpj"]._p)
                    empresas_destaque_indice.append((tuple(b["bookmarks"]), b["empresa"]))
                    corrigidos += 1
            if corrigidos > 0:
                houve_correcao = True
                print(f"  [✔] {corrigidos} CNPJ(s) padronizado(s) para XX.XXX.XXX/XXXX-XX com sucesso.")
        else:
            print("  [i] Formatação de CNPJs mantida como está.")
            for b in cnpjs_para_formatar:
                alertas_manuais.append(
                    f"[{tipo_lista}] CNPJ fora do padrão: '{b['cnpj_bruto']}' — Empresa: {b['empresa']}"
                )

    por_cnpj = {}
    for b in blocos:
        if b["cnpj_limpo"]:
            por_cnpj.setdefault(b["cnpj_limpo"], []).append(b)

    duplicatas_exatas = []
    duplicatas_divergentes = []

    for cnpj_limpo, lista in por_cnpj.items():
        if len(lista) <= 1:
            continue
        base = lista[0]
        for dup in lista[1:]:
            mesmo_prod = (base["processos"] == dup["processos"] and len(base["processos"]) > 0)
            mesmo_end = enderecos_sao_iguais(base["endereco"], dup["endereco"])
            if mesmo_prod and mesmo_end:
                duplicatas_exatas.append((base, dup))
            else:
                duplicatas_divergentes.append((base, dup, mesmo_prod, mesmo_end))

    if duplicatas_exatas:
        print(f"\n  [!] EMPRESA(S) DUPLICADA(S) DETECTADA(S) EM {tipo_lista} (mesmo CNPJ, mesmos produtos e mesmo endereço):")
        for base, dup in duplicatas_exatas:
            print(f"      • CNPJ: {formatar_cnpj(base['cnpj_limpo'])} | Processos: {len(base['processos'])} marca(s) idêntica(s)")
            print(f"        Manter:  {base['empresa']} ({base['endereco']})")
            print(f"        Remover: {dup['empresa']} ({dup['endereco']})")

        resp = input(
            f"  [?] Deseja excluir a(s) {len(duplicatas_exatas)} empresa(s) duplicada(s) e ajustar o índice/PDF perfeitamente? (S/N): "
        ).strip().upper()
        if resp in ("S", "SIM"):
            removidas = 0
            for base, dup in duplicatas_exatas:
                if remover_bloco_e_atualizar_indice(doc, dup):
                    removidas += 1
            if removidas > 0:
                houve_correcao = True
                print(f"  [✔] {removidas} empresa(s) duplicada(s) removida(s) do corpo e do índice (numeração reajustada).")
        else:
            print("  [i] Empresas duplicadas mantidas no documento.")
            for base, dup in duplicatas_exatas:
                alertas_manuais.append(
                    f"[{tipo_lista}] CNPJ duplicado ({formatar_cnpj(base['cnpj_limpo'])}): '{base['empresa']}' e '{dup['empresa']}'"
                )

    if duplicatas_divergentes:
        print(f"\n  [!] CNPJ(s) REPETIDO(s) COM PRODUTOS OU ENDEREÇOS DIFERENTES (conferência manual obrigatória):")
        for base, dup, mp, me in duplicatas_divergentes:
            motivo = "produtos diferentes" if not mp else "endereços diferentes"
            msg = f"CNPJ duplicado com {motivo} ({formatar_cnpj(base['cnpj_limpo'])}): '{base['empresa']}' e '{dup['empresa']}'"
            print(f"      • {msg}")
            alertas_manuais.append(f"[{tipo_lista}] {msg}")

    # Ordenação alfabética automática (índice 1..N + corpo do documento)
    ordenou, els_movidos, emps_movidas = ordenar_empresas_alfabeticamente(doc)
    if ordenou:
        houve_correcao = True
        elementos_destaque.extend(els_movidos)
        empresas_destaque_indice.extend(emps_movidas)
        print(f"  [✔] Ordem alfabética ajustada automaticamente no índice (1..N) e no corpo ({len(els_movidos)} empresa(s) reposicionada(s)).")

    # Remapeia o documento atualizado e aplica regras de paginação (sem marcar em amarelo)
    blocos_finais = mapear_blocos_empresas(doc)
    qtd_paginacao = padronizar_paginacao_documento(doc, blocos_finais)
    if qtd_paginacao > 0:
        houve_correcao = True
        print(f"  [✔] Paginação padronizada (cabeçalhos MARCAS + endereços/CEP unidos sem quebras): {qtd_paginacao} ajuste(s).")

    qtd_alinhamento = padronizar_alinhamento_titulos_empresas(doc, blocos_finais)
    if qtd_alinhamento > 0:
        houve_correcao = True
        print(f"  [✔] Alinhamento de títulos de empresas padronizado (recuo e margem esquerda): {qtd_alinhamento} ajuste(s).")
    mapa_blocos_cnpj = {}
    mapa_blocos_tbl = {}
    for b in blocos_finais:
        mapa_blocos_tbl[b["tabela"]._tbl] = b
        if b["cnpj_limpo"] not in mapa_blocos_cnpj:
            mapa_blocos_cnpj[b["cnpj_limpo"]] = b

    return mapa_blocos_cnpj, mapa_blocos_tbl, houve_correcao, alertas_manuais, elementos_destaque, empresas_destaque_indice


def inserir_linha_formatada(tabela, marca_texto, processo, tamanho=None):
    """
    Clona a formatação da última linha da tabela e insere o novo produto em ordem alfabética.
    Retorna (ok, mensagem, tr_inserida).
    """
    proc_limpo = limpar_numeros(processo)
    for row in tabela.rows[1:]:
        if not row.cells:
            continue
        if proc_limpo and proc_limpo == limpar_numeros(row.cells[-1].text):
            return False, "Já constava na lista", None

    tr_modelo = copy.deepcopy(tabela.rows[-1]._tr)

    idx_insercao = len(tabela.rows)
    for idx, row in enumerate(tabela.rows[1:], start=1):
        if not row.cells:
            continue
        if chave_alfabetica(marca_texto) < chave_alfabetica(row.cells[0].text.strip()):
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

    return True, "Inserido", nova_row._tr


def aplicar_caducidade(tabela, cad):
    """
    Insere o texto padrão de caducidade (+30 dias de recolhimento) na célula da marca.
    Retorna (ok, mensagem, lista_paragrafos_adicionados).
    """
    proc_limpo = limpar_numeros(cad["processo"])
    dt_dou = datetime.strptime(cad["data_dou"], "%d/%m/%Y")
    dt_recolhimento = (dt_dou + timedelta(days=30)).strftime("%d/%m/%Y")

    aviso_1 = f"Cancelado por caducidade, conforme RE nº {cad['re']}, publicada no DOU de {cad['data_dou']}."
    aviso_2 = (
        f"O produto deverá ser recolhido de todos os pontos de venda pela empresa detentora do registro "
        f"até o dia {dt_recolhimento}. A partir dessa data, o produto não poderá ser mais comercializado."
    )

    for row in tabela.rows[1:]:
        if not row.cells:
            continue
        if proc_limpo and proc_limpo == limpar_numeros(row.cells[-1].text):
            if "Cancelado por caducidade" in row.cells[0].text:
                return False, f"Aviso já constava (recolhimento até {dt_recolhimento})", []
            p1 = row.cells[0].add_paragraph(aviso_1)
            p2 = row.cells[0].add_paragraph(aviso_2)
            p1.style = row.cells[0].paragraphs[0].style
            p2.style = row.cells[0].paragraphs[0].style
            return True, f"Aviso inserido (recolhimento até {dt_recolhimento})", [p1._p, p2._p]

    return False, "Processo não encontrado na tabela", []


def remover_cancelamento_definitivo(tabela, canc):
    """Remove a linha do produto cancelado definitivamente (Assunto 6011)"""
    proc_limpo = limpar_numeros(canc["processo"])
    for row in tabela.rows[1:]:
        if not row.cells:
            continue
        if proc_limpo and proc_limpo == limpar_numeros(row.cells[-1].text):
            tr = row._tr
            tr.getparent().remove(tr)
            restantes = len(tabela.rows) - 1
            if restantes == 0:
                return True, "Removido (ATENÇÃO: empresa ficou sem marcas — remover bloco e índice!)"
            return True, f"Removido ({restantes} marca(s) restante(s) na empresa)"
    return False, "Já havia sido removido"


def remover_caducidades_vencidas_assistido(doc, mapa_blocos_tbl, tipo_lista, data_hoje):
    """
    Detecta produtos cujo prazo de 30 dias de caducidade já expirou e pergunta ao usuário
    se deseja removê-los automaticamente do Word.
    """
    alvos = []
    for tabela in doc.tables:
        bloco = mapa_blocos_tbl.get(tabela._tbl)
        empresa = bloco["empresa"] if bloco else "EMPRESA NÃO IDENTIFICADA"
        for row in tabela.rows[1:]:
            if not row.cells:
                continue
            txt = row.cells[0].text
            if "Cancelado por caducidade" in txt:
                m_lim = re.search(r'at[ée]\s+o\s+dia\s+(\d{2}/\d{2}/\d{4})', txt, re.IGNORECASE)
                if m_lim:
                    dt_limite = datetime.strptime(m_lim.group(1), "%d/%m/%Y")
                    dias_rest = (dt_limite.date() - data_hoje.date()).days
                    if dias_rest < 0:
                        alvos.append({
                            "bloco": bloco,
                            "tabela": tabela,
                            "row": row,
                            "empresa": empresa,
                            "marca": row.cells[0].paragraphs[0].text.strip(),
                            "processo": row.cells[-1].text.strip(),
                            "data_limite": m_lim.group(1),
                            "dias_vencido": abs(dias_rest)
                        })

    if not alvos:
        return 0, [], [], []

    print(f"\n  [!] CADUCIDADES VENCIDAS (> 30 DIAS) DETECTADAS EM {tipo_lista}:")
    for item in alvos:
        print(f"      • {item['marca']} | {item['empresa']} | Proc: {item['processo']} (venceu em {item['data_limite']} — há {item['dias_vencido']} dia(s))")

    resp = input(f"  [?] Deseja remover esses {len(alvos)} produto(s) vencido(s) do Word agora? (S/N): ").strip().upper()
    if resp not in ("S", "SIM"):
        print("  [i] Produtos vencidos mantidos no Word (permanecem em vermelho no Excel).")
        return 0, [], [], []

    removidos = 0
    alertas_vazia = []
    titulos_destaque = []
    empresas_destaque = []
    for item in alvos:
        tr = item["row"]._tr
        parent = tr.getparent()
        if parent is not None:
            parent.remove(tr)
            removidos += 1
            if item["bloco"]:
                titulos_destaque.append(item["bloco"]["paragrafo_titulo"]._p)
                empresas_destaque.append((tuple(item["bloco"]["bookmarks"]), item["bloco"]["empresa"]))
            restantes = len(item["tabela"].rows) - 1
            if restantes == 0:
                alertas_vazia.append(
                    f"[{tipo_lista}] {item['empresa']} ficou SEM MARCAS após remoção de caducidade vencida — remover bloco e índice!"
                )
    print(f"  [✔] {removidos} produto(s) vencido(s) removido(s) automaticamente do Word.")
    return removidos, alertas_vazia, titulos_destaque, empresas_destaque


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


def coletar_produtos_para_cancelamento(doc, mapa_blocos_tbl, data_hoje):
    """Varre o Word e coleta todos os produtos em prazo de 30 dias de caducidade"""
    pendentes = []
    for tabela in doc.tables:
        bloco = mapa_blocos_tbl.get(tabela._tbl)
        empresa_atual = bloco["empresa"] if bloco else "EMPRESA NÃO IDENTIFICADA"
        for row in tabela.rows[1:]:
            if not row.cells:
                continue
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
    """Lê o conteúdo atual da planilha (sem a data do título) para detectar mudança real"""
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

        empresas_ordenadas = sorted(por_empresa.keys(), key=chave_alfabetica)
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


def arquivar_pdfs_processados(arquivos_lidos):
    """Oferece mover os PDFs já processados para 'arquivos_dou/processados/'"""
    if not arquivos_lidos:
        return
    print(f"\n[ETAPA 5/5] Organização da pasta '{PASTA_PDFS}/':")
    resp = input(f"  [?] Deseja mover os {len(arquivos_lidos)} PDF(s) processado(s) para '{PASTA_PDFS_PROCESSADOS}/'? (S/N): ").strip().upper()
    if resp not in ("S", "SIM"):
        print("  [i] PDFs mantidos em 'arquivos_dou/'.")
        return

    os.makedirs(PASTA_PDFS_PROCESSADOS, exist_ok=True)
    movidos = 0
    for arq in arquivos_lidos:
        origem = os.path.join(PASTA_PDFS, arq)
        destino = os.path.join(PASTA_PDFS_PROCESSADOS, arq)
        if os.path.exists(destino):
            base, ext = os.path.splitext(arq)
            destino = os.path.join(PASTA_PDFS_PROCESSADOS, f"{base}_{datetime.now().strftime('%Y%m%d_%H%M%S')}{ext}")
        if os.path.exists(origem):
            shutil.move(origem, destino)
            movidos += 1
    print(f"  [✔] {movidos} arquivo(s) movido(s) com sucesso para '{PASTA_PDFS_PROCESSADOS}/'.")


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

    # Auditoria + correção assistida de CNPJs, duplicatas e ordenação alfabética (índice + corpo)
    (
        mapa_blocos_cnpj,
        mapa_blocos_tbl,
        houve_correcao_base,
        acoes_manuais,
        elementos_destaque,
        empresas_destaque_indice
    ) = auditar_e_corrigir_base_word(doc, tipo_lista)

    # Verifica se há novidades reais do DOU ainda não aplicadas neste Word
    novos_pendentes = []
    empresas_novas_pendentes = []
    for reg in registros:
        cnpj_limpo = limpar_numeros(reg["cnpj"])
        if cnpj_limpo in mapa_blocos_cnpj:
            tab = mapa_blocos_cnpj[cnpj_limpo]["tabela"]
            proc_limpo = limpar_numeros(reg["processo"])
            ja_existe = any(r.cells and proc_limpo == limpar_numeros(r.cells[-1].text) for r in tab.rows[1:])
            if not ja_existe:
                novos_pendentes.append(reg)
        else:
            empresas_novas_pendentes.append(reg)

    cads_pendentes = []
    for cad in caducidades:
        cnpj_limpo = limpar_numeros(cad["cnpj"])
        if cnpj_limpo in mapa_blocos_cnpj:
            tab = mapa_blocos_cnpj[cnpj_limpo]["tabela"]
            proc_limpo = limpar_numeros(cad["processo"])
            for r in tab.rows[1:]:
                if r.cells and proc_limpo == limpar_numeros(r.cells[-1].text) and "Cancelado por caducidade" not in r.cells[0].text:
                    cads_pendentes.append(cad)

    cancs_pendentes = []
    for canc in cancelamentos:
        cnpj_limpo = limpar_numeros(canc["cnpj"])
        if cnpj_limpo in mapa_blocos_cnpj:
            tab = mapa_blocos_cnpj[cnpj_limpo]["tabela"]
            proc_limpo = limpar_numeros(canc["processo"])
            if any(r.cells and proc_limpo == limpar_numeros(r.cells[-1].text) for r in tab.rows[1:]):
                cancs_pendentes.append(canc)

    # Remoção assistida de caducidades cujo prazo de 30 dias já expirou
    qtd_vencidos_removidos, alertas_vazia, titulos_vencidos, emp_vencidos = remover_caducidades_vencidas_assistido(
        doc, mapa_blocos_tbl, tipo_lista, data_hoje
    )
    acoes_manuais.extend(alertas_vazia)
    elementos_destaque.extend(titulos_vencidos)
    empresas_destaque_indice.extend(emp_vencidos)

    # Inserção assistida de EMPRESAS NOVAS já em ordem alfabética (índice + corpo)
    empresas_inseridas_agora = 0
    for reg in empresas_novas_pendentes:
        cnpj_limpo = limpar_numeros(reg["cnpj"])
        if cnpj_limpo in mapa_blocos_cnpj:
            bloco_emp = mapa_blocos_cnpj[cnpj_limpo]
            if tipo_lista == "CHARUTOS":
                marca_final, tamanho = extrair_tamanho_charuto(reg["marca"])
                ok, msg, nova_tr = inserir_linha_formatada(bloco_emp["tabela"], marca_final, reg["processo"], tamanho=tamanho)
            else:
                ok, msg, nova_tr = inserir_linha_formatada(bloco_emp["tabela"], reg["marca"], reg["processo"])
            if ok and nova_tr is not None:
                elementos_destaque.append(nova_tr)
            continue

        cnpj_fmt = formatar_cnpj(cnpj_limpo) if len(cnpj_limpo) == 14 else reg["cnpj"]
        print(f"\n  [+] EMPRESA NOVA DETECTADA NO DOU ({tipo_lista}):")
        print(f"      • Razão Social: {reg['empresa']}")
        print(f"      • CNPJ:         {cnpj_fmt}")
        print(f"      • Produto:      {reg['marca']} | Proc: {reg['processo']}")
        resp = input("  [?] Deseja cadastrar esta empresa automaticamente em ORDEM ALFABÉTICA no Word e no índice? (S/N): ").strip().upper()
        if resp in ("S", "SIM"):
            end1 = input("      Digite o Logradouro/Número/Bairro (ou Enter para deixar marcador): ").strip()
            end2 = input("      Digite a Cidade/UF e CEP (ou Enter para deixar marcador): ").strip()
            if not end1:
                end1 = "[INSERIR LOGRADOURO, NÚMERO - BAIRRO]"
                acoes_manuais.append(f"[{tipo_lista}] Preencher endereço da empresa nova: {reg['empresa']} ({cnpj_fmt})")
            if not end2:
                end2 = "[INSERIR CIDADE/UF - CEP: 00.000-000]"
                if not any(reg["empresa"] in am for am in acoes_manuais):
                    acoes_manuais.append(f"[{tipo_lista}] Preencher Cidade/CEP da empresa nova: {reg['empresa']} ({cnpj_fmt})")

            if tipo_lista == "CHARUTOS":
                marca_final, tamanho = extrair_tamanho_charuto(reg["marca"])
                els_novos, bm_novo = inserir_empresa_nova_no_word(
                    doc, reg["empresa"], cnpj_fmt, end1, end2, marca_final, reg["processo"], tamanho=tamanho
                )
            else:
                els_novos, bm_novo = inserir_empresa_nova_no_word(
                    doc, reg["empresa"], cnpj_fmt, end1, end2, reg["marca"], reg["processo"]
                )

            if els_novos:
                empresas_inseridas_agora += 1
                elementos_destaque.extend(els_novos)
                empresas_destaque_indice.append(((bm_novo,) if bm_novo else (), reg["empresa"]))
                blocos_atualizados = mapear_blocos_empresas(doc)
                mapa_blocos_cnpj = {}
                mapa_blocos_tbl = {}
                for b in blocos_atualizados:
                    mapa_blocos_tbl[b["tabela"]._tbl] = b
                    if b["cnpj_limpo"] not in mapa_blocos_cnpj:
                        mapa_blocos_cnpj[b["cnpj_limpo"]] = b
                print(f"  [✔] Empresa '{reg['empresa']}' inserida em ordem alfabética no índice e no corpo!")
        else:
            acoes_manuais.append(
                f"[{tipo_lista}] EMPRESA NOVA sem cadastro no Word: {reg['empresa']} (CNPJ: {cnpj_fmt}) | Marca: {reg['marca']} | Proc: {reg['processo']}"
            )

    cabecalho_ok = cabecalho_ja_padronizado_e_atualizado(doc, data_hoje)
    houve_alteracao_word = bool(
        houve_correcao_base
        or novos_pendentes
        or empresas_inseridas_agora > 0
        or cads_pendentes
        or cancs_pendentes
        or qtd_vencidos_removidos > 0
        or not cabecalho_ok
    )

    data_str = data_hoje.strftime("%Y-%m-%d")
    nome_base = f"Relação de Cigarros - {data_str}" if tipo_lista == "CIGARROS" else f"Relação de Charutos e Diversos - {data_str}"
    os.makedirs(PASTA_SAIDA, exist_ok=True)
    caminho_pdf_out = os.path.join(PASTA_SAIDA, f"{nome_base}.pdf")

    if not houve_alteracao_word:
        print(f"  [✔] STATUS: O arquivo Word JÁ ESTÁ ATUALIZADO ({data_hoje.strftime('%d/%m/%Y')}), em ordem alfabética e sem alterações pendentes.")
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

        pendentes_cad = coletar_produtos_para_cancelamento(doc, mapa_blocos_tbl, data_hoje)
        return pendentes_cad, acoes_manuais

    # Aplica atualizações no Word
    if not cabecalho_ok:
        paragrafos_cab = atualizar_cabecalho_data(doc, data_hoje)
        elementos_destaque.extend(paragrafos_cab)
        print(f"  [✔] Cabeçalho atualizado e padronizado (Calibri 9pt Negrito): {data_hoje.strftime('%d/%m/%Y')}.")

    for reg in novos_pendentes:
        cnpj_limpo = limpar_numeros(reg["cnpj"])
        bloco_emp = mapa_blocos_cnpj[cnpj_limpo]
        tabela = bloco_emp["tabela"]
        if tipo_lista == "CHARUTOS":
            marca_final, tamanho = extrair_tamanho_charuto(reg["marca"])
            ok, msg, nova_tr = inserir_linha_formatada(tabela, marca_final, reg["processo"], tamanho=tamanho)
        else:
            ok, msg, nova_tr = inserir_linha_formatada(tabela, reg["marca"], reg["processo"])

        if ok and nova_tr is not None:
            elementos_destaque.append(nova_tr)
            empresas_destaque_indice.append((tuple(bloco_emp["bookmarks"]), bloco_emp["empresa"]))
        print(f"  [{'+' if ok else '='}] Registro ({msg}): {reg['marca']} [{reg['empresa']}]")

    for cad in caducidades:
        cnpj_limpo = limpar_numeros(cad["cnpj"])
        if cnpj_limpo not in mapa_blocos_cnpj:
            acoes_manuais.append(f"[{tipo_lista}] Caducidade de empresa não localizada: {cad['empresa']} | Proc: {cad['processo']}")
            continue

        bloco_emp = mapa_blocos_cnpj[cnpj_limpo]
        ok, msg, novos_ps = aplicar_caducidade(bloco_emp["tabela"], cad)
        if ok and novos_ps:
            elementos_destaque.extend(novos_ps)
            empresas_destaque_indice.append((tuple(bloco_emp["bookmarks"]), bloco_emp["empresa"]))
        print(f"  [{'!' if ok else '='}] Caducidade ({msg}): {cad['marca']} [{cad['empresa']}]")

    for canc in cancelamentos:
        cnpj_limpo = limpar_numeros(canc["cnpj"])
        if cnpj_limpo not in mapa_blocos_cnpj:
            print(f"  [=] Cancelamento 6011 (Empresa já não consta na lista): {canc['empresa']} | Proc: {canc['processo']}")
            continue

        bloco_emp = mapa_blocos_cnpj[cnpj_limpo]
        ok, msg = remover_cancelamento_definitivo(bloco_emp["tabela"], canc)
        if ok:
            elementos_destaque.append(bloco_emp["paragrafo_titulo"]._p)
            empresas_destaque_indice.append((tuple(bloco_emp["bookmarks"]), bloco_emp["empresa"]))
        if "ATENÇÃO" in msg:
            acoes_manuais.append(f"[{tipo_lista}] {canc['empresa']} ficou SEM MARCAS após cancelamento 6011 — remover bloco e índice!")
        print(f"  [{'-' if ok else '='}] Cancelamento 6011 ({msg}): {canc['marca']} [{canc['empresa']}]")

    # --- MARCAÇÃO AMARELA RENOVÁVEL EXCLUSIVA NO WORD (SOMENTE ALTERAÇÕES DESTA EXECUÇÃO) ---
    # 1. Zera 100% dos destaques antigos para nunca acumular entre semanas
    remover_marcacoes_amarelas_xml(doc)

    # 2. Aplica amarelo em tudo o que foi adicionado/alterado/corrigido nesta execução
    qtd_destaques_word = 0
    for el_xml in elementos_destaque:
        qtd_destaques_word += aplicar_highlight_amarelo_no_elemento(el_xml)

    # 3. Destaca no índice EMPRESAS cada empresa modificada/inserida/reposicionada agora
    for bms, nome_emp in set(empresas_destaque_indice):
        qtd_destaques_word += destacar_empresa_no_indice(doc, bms, nome_emp)

    # 3.5 Garante paginação impecável também em novas empresas/linhas inseridas agora
    padronizar_paginacao_documento(doc)
    padronizar_alinhamento_titulos_empresas(doc)

    # 4. Salva o Word com as marcações amarelas desta semana
    caminho_word_out = os.path.join(PASTA_SAIDA, f"{nome_base}.docx")
    doc.save(caminho_word_out)
    print(f"  [✔] Novo Word salvo ({qtd_destaques_word} trecho(s) alterado(s) marcado(s) em amarelo): {caminho_word_out}")

    # 5. Gera o PDF a partir de uma cópia 100% limpa (ZERO marcação amarela para publicação)
    try:
        gerar_pdf_sem_amarelo(caminho_word_out, caminho_pdf_out)
        print(f"  [✔] Novo PDF oficial gerado (100% limpo, sem marcações amarelas): {caminho_pdf_out}")
    except Exception as e:
        print(f"  [ERRO PDF] Não foi possível converter para PDF automaticamente: {e}")

    pendentes_cad = coletar_produtos_para_cancelamento(doc, mapa_blocos_tbl, data_hoje)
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
    print("\n[ETAPA 1/5] Lendo resoluções do DOU na pasta 'arquivos_dou/'...")
    registros, caducidades, cancelamentos, indeferimentos, retificacoes, arquivos_lidos = analisar_pdfs_dou()

    print("\n" + "-" * 72)
    print(" RESUMO DO DOU ENCONTRADO:")
    print(f"   • Registros Novos (6001/6071):       {len(registros)}")
    print(f"   • Caducidades (6012 - aviso 30d):    {len(caducidades)}")
    print(f"   • Cancelamentos Definitivos (6011):  {len(cancelamentos)}")
    print(f"   • Indeferimentos (sinalização):      {len(indeferimentos)}")
    print(f"   • Retificações (conferência manual): {len(retificacoes)}")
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

    if indeferimentos:
        print("\n  [i] SINALIZAÇÃO — INDEFERIMENTOS NESTA EDIÇÃO (não alteram o Word automaticamente):")
        for ind in indeferimentos:
            print(f"      • RE {ind['re']} | [{ind['destino']}] {ind['marca']} | Empresa: {ind['empresa']} | Proc: {ind['processo']}")

    if retificacoes:
        print("\n  [*] ALERTA DE RETIFICAÇÃO — CONFERIR MANUALMENTE NO WORD:")
        for idx, ret in enumerate(retificacoes, start=1):
            print(f"      {idx}. Ref.: RE {ret['ref_re']}")
            print(f"         Onde se lê: {ret['onde_marca']} | Proc: {ret['onde_proc']}")
            print(f"         Leia-se:    {ret['leia_marca']} | Proc: {ret['leia_proc']}")

    # ETAPA 2: Atualização dos 2 documentos Word e geração dos PDFs limpos
    print("\n[ETAPA 2/5] Verificando, auditando, ordenando e atualizando os documentos Word...")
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
    print("\n[ETAPA 3/5] Radar de Produtos em Prazo de Caducidade (Próximos do Cancelamento):")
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
    print(f"\n[ETAPA 4/5] Sincronizando planilha '{ARQUIVO_EXCEL_CANCELAMENTOS}'...")
    excel_mudou, msg_excel = atualizar_planilha_cancelamentos(todos_pendentes, data_hoje)
    print(f"  [{'✔' if excel_mudou else 'i'}] {msg_excel}")

    # ETAPA 5: Arquivamento assistido dos PDFs processados
    arquivar_pdfs_processados(arquivos_lidos)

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