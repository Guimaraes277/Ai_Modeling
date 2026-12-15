"""Builds the PowerPoint report (text in pt-PT) from the charts made by the notebook."""
from pathlib import Path

import pandas as pd
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

ROOT = Path(__file__).resolve().parents[1]   # project folder
G = ROOT / "graficos"
OUT = ROOT / "entregaveis" / "Relatorio_Airbnb.pptx"

NAVY = RGBColor(0x1E, 0x27, 0x61)
BLUE = RGBColor(0x25, 0x7D, 0xE0)
ORANGE = RGBColor(0xF4, 0x72, 0x30)
INK = RGBColor(0x19, 0x19, 0x19)
GRAY = RGBColor(0x66, 0x66, 0x66)
LIGHT = RGBColor(0xEA, 0xF2, 0xFD)
CARD = RGBColor(0xF4, 0xF7, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ICE = RGBColor(0xCA, 0xDC, 0xFC)
FONT = "Calibri"

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
n_slide = 0


# ---------------------------------------------------------------- helpers
def text(slide, x, y, w, h, runs, size=16, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         margin=0.0, name=None):
    """runs: str, or list of paragraphs; each paragraph is a str or a list of (text, {opts})."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for side in ("left", "right", "top", "bottom"):
        setattr(tf, f"margin_{side}", Inches(margin))
    paras = runs if isinstance(runs, list) else [runs]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        parts = para if isinstance(para, list) else [(para, {})]
        for t, o in parts:
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = FONT
            f.size = Pt(o.get("size", size))
            f.bold = o.get("bold", bold)
            f.italic = o.get("italic", False)
            f.color.rgb = o.get("color", color)
    return tb


def bullets(slide, x, y, w, h, items, size=16, color=INK, space=8, name=None):
    """items: list of str or list of (text, opts) runs. Real bullets (buChar), never a literal '•'."""
    tb = text(slide, x, y, w, h, items, size=size, color=color, name=name)
    for p in tb.text_frame.paragraphs:
        p.space_after = Pt(space)
        pPr = p._p.get_or_add_pPr()
        pPr.set("marL", str(Emu(Inches(0.25))))
        pPr.set("indent", str(-Emu(Inches(0.25))))
        bc = etree.SubElement(pPr, qn("a:buClr"))
        clr = etree.SubElement(bc, qn("a:srgbClr"))
        clr.set("val", "257DE0")
        bf = etree.SubElement(pPr, qn("a:buFont"))
        bf.set("typeface", "Arial")
        ch = etree.SubElement(pPr, qn("a:buChar"))
        ch.set("char", "•")
    return tb


def box(slide, x, y, w, h, fill=CARD, line=None, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08, name=None):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if name:
        s.name = name
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1)
    s.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = radius
    s.text_frame.text = ""
    return s


def picture(slide, path, x, y, w, h, alt):
    """Picture centred in the box (x, y, w, h), keeping its aspect ratio."""
    iw, ih = Image.open(path).size
    scale = min(w / iw, h / ih)
    pw, ph = iw * scale, ih * scale
    pic = slide.shapes.add_picture(str(path), Inches(x + (w - pw) / 2), Inches(y + (h - ph) / 2), Inches(pw), Inches(ph))
    pic._element.nvPicPr.cNvPr.set("descr", alt)
    pic.name = Path(path).stem
    return pic


def table(slide, data, x, y, w, col_w, size=13, head_size=13, row_h=0.36, first_bold=False, align_right_from=None):
    rows, cols = len(data), len(data[0])
    shp = slide.shapes.add_table(rows, cols, Inches(x), Inches(y), Inches(w), Inches(row_h * rows))
    tbl = shp.table
    tblPr = tbl._tbl.tblPr
    for attr in ("bandRow", "firstRow"):
        tblPr.set(attr, "0")
    for j, cw in enumerate(col_w):
        tbl.columns[j].width = Inches(cw)
    for i in range(rows):
        tbl.rows[i].height = Inches(row_h)
        for j in range(cols):
            c = tbl.cell(i, j)
            c.margin_left = c.margin_right = Inches(0.08)
            c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            c.fill.fore_color.rgb = NAVY if i == 0 else (WHITE if i % 2 else CARD)
            tf = c.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if (align_right_from is not None and j >= align_right_from and i > 0) \
                else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(data[i][j])
            r.font.name = FONT
            r.font.size = Pt(head_size if i == 0 else size)
            r.font.bold = i == 0 or (first_bold and j == 0)
            r.font.color.rgb = WHITE if i == 0 else INK
    return shp


def new_slide(title=None, tag=None, dark=False, notes=""):
    global n_slide
    n_slide += 1
    s = prs.slides.add_slide(BLANK)
    if dark:
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = NAVY
    if tag:
        pill = box(s, 0.6, 0.32, 0.35 + 0.085 * len(tag), 0.38, fill=LIGHT, radius=0.5, name="Etiqueta")
        tf = pill.text_frame
        tf.margin_left = tf.margin_right = Inches(0.1)
        tf.margin_top = tf.margin_bottom = Inches(0)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = tag
        r.font.name, r.font.size, r.font.bold, r.font.color.rgb = FONT, Pt(12), True, BLUE
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    if title:
        text(s, 0.6, 0.78, 12.1, 0.7, title, size=30, bold=True, color=WHITE if dark else NAVY,
             anchor=MSO_ANCHOR.TOP, name="Título")
    if not dark:
        text(s, 0.6, 7.0, 8, 0.3, "Fonte: Listings.csv e Reviews.csv (Airbnb) · análise do grupo", size=10, color=GRAY,
             name="Fonte")
        text(s, 11.9, 7.0, 0.83, 0.3, str(n_slide), size=10, color=GRAY, align=PP_ALIGN.RIGHT, name="N.º diapositivo")
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    return s


def takeaways(slide, items, y=5.5, h=1.2, size=15):
    box(slide, 0.6, y, 12.13, h, fill=CARD, name="Caixa de conclusões")
    bullets(slide, 0.85, y + 0.15, 11.7, h - 0.2, items, size=size, space=4, name="Conclusões do diapositivo")


def kpi(slide, x, y, w, h, value, label, color=NAVY, vsize=30, lsize=13):
    box(slide, x, y, w, h, fill=CARD, name=f"KPI {label[:20]}")
    text(slide, x + 0.15, y + 0.12, w - 0.3, h * 0.5, value, size=vsize, bold=True, color=color, name="Valor KPI")
    text(slide, x + 0.15, y + 0.12 + h * 0.5, w - 0.3, h * 0.45, label, size=lsize, color=GRAY, name="Legenda KPI")


B = lambda t: (t, {"bold": True})  # noqa: E731 — bold run inside a sentence
N = lambda t: (t, {})  # noqa: E731

# ---------------------------------------------------------------- 1. cover
s = new_slide(dark=True, notes=(
    "Boa noite. O nosso trabalho analisa dados reais da Airbnb em 10 cidades do mundo: cerca de 280 mil anúncios e "
    "5,4 milhões de avaliações. Seguimos as etapas da unidade curricular — importar, conhecer, limpar, integrar, "
    "transformar e explorar os dados — e respondemos a quatro perguntas sobre a oferta, os preços, as "
    "classificações e a procura."))
text(s, 0.8, 0.7, 11.5, 0.4, "AI Data Modeling · Pós-Graduação em Applied AI & Machine Learning · 2026/27",
     size=16, color=ICE)
text(s, 0.8, 2.0, 11.5, 1.3, "Airbnb em 10 cidades", size=54, bold=True, color=WHITE)
text(s, 0.8, 3.25, 11.5, 1.0, "Oferta, preços, classificações e procura — análise exploratória de "
     "279 712 anúncios e 5,4 milhões de avaliações", size=22, color=ICE)
text(s, 0.8, 5.2, 11.5, 0.5, "Grupo [n.º] — [nomes dos elementos do grupo]", size=20, bold=True, color=WHITE)
text(s, 0.8, 5.75, 11.5, 0.5, "Docente: Prof. Jorge Caiado · [data da apresentação]", size=16, color=ICE)

# ---------------------------------------------------------------- 2. objective and questions
s = new_slide("Objetivo e perguntas de investigação", tag="Enquadramento", notes=(
    "O objetivo é aplicar o processo de modelação de dados a um caso real. Escolhemos a Airbnb porque os dados são "
    "grandes, reais e têm problemas típicos: moedas diferentes, valores em falta, outliers e texto corrompido. "
    "Definimos quatro perguntas, que vão organizar o resto da apresentação."))
text(s, 0.6, 1.75, 4.6, 0.5, "Objetivo", size=20, bold=True, color=NAVY)
text(s, 0.6, 2.3, 4.6, 3.6, [
    "Aplicar o processo de modelação de dados a um caso real: importar, conhecer, limpar, integrar, transformar e "
    "explorar os dados da Airbnb em 10 cidades.",
    "",
    "Cada passo é justificado e cada resultado é mostrado num gráfico."], size=17, color=INK)
questions = [("P1", "Oferta", "Como é a oferta em cada cidade — quantos anúncios e de que tipo?"),
             ("P2", "Preço", "Que características estão associadas a preços mais altos?"),
             ("P3", "Qualidade", "Como são as classificações e o que distingue os Superhosts?"),
             ("P4", "Procura", "Como evoluiu a procura ao longo dos anos (e da COVID-19) e ao longo do ano?")]
for i, (code, topic, q) in enumerate(questions):
    y = 1.75 + i * 1.27
    box(s, 5.7, y, 7.03, 1.07, fill=CARD, name=f"Pergunta {code}")
    circ = box(s, 5.9, y + 0.2, 0.67, 0.67, fill=NAVY, shape=MSO_SHAPE.OVAL, name=f"Círculo {code}")
    tf = circ.text_frame
    tf.margin_left = tf.margin_right = Inches(0)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = code
    r.font.name, r.font.size, r.font.bold, r.font.color.rgb = FONT, Pt(16), True, WHITE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    text(s, 6.8, y + 0.12, 5.8, 0.4, topic, size=17, bold=True, color=NAVY)
    text(s, 6.8, y + 0.48, 5.8, 0.55, q, size=15, color=INK)

# ---------------------------------------------------------------- 3. data and method
s = new_slide("Dados e metodologia", tag="Enquadramento", notes=(
    "Usamos apenas os dois ficheiros fornecidos. O Listings tem um anúncio por linha, com o anfitrião, a localização, "
    "o tipo de alojamento, o preço e as classificações. O Reviews tem uma linha por avaliação, só com o anúncio, a "
    "data e o autor. Os dois ligam-se pela coluna listing_id. Todo o trabalho foi feito em Python, num notebook "
    "Jupyter, seguindo estes seis passos."))
kpis = [("279 712", "anúncios (Listings.csv)"), ("33", "variáveis por anúncio"), ("5,37 M", "avaliações (Reviews.csv)"),
        ("10", "cidades em 5 continentes"), ("2008–2021", "período das avaliações")]
for i, (v, l) in enumerate(kpis):
    kpi(s, 0.6 + i * 2.47, 1.7, 2.27, 1.25, v, l)
text(s, 0.6, 3.25, 12, 0.4, "Os 6 passos da análise", size=18, bold=True, color=NAVY)
steps = [("1", "Importar", "read_csv"), ("2", "Conhecer", "info, describe"), ("3", "Limpar", "duplicados, falta, outliers"),
          ("4", "Integrar", "merge por listing_id"), ("5", "Transformar", "preço relativo, log, escalonamento"),
          ("6", "Explorar (EDA)", "18 gráficos")]
for i, (n, t, d) in enumerate(steps):
    x = 0.6 + i * 2.05
    box(s, x, 3.75, 1.85, 1.6, fill=LIGHT, name=f"Passo {n}")
    text(s, x + 0.15, 3.85, 1.6, 0.45, n, size=22, bold=True, color=BLUE)
    text(s, x + 0.15, 4.3, 1.6, 0.4, t, size=16, bold=True, color=NAVY)
    text(s, x + 0.15, 4.7, 1.6, 0.6, d, size=13, color=GRAY)
bullets(s, 0.6, 5.65, 12.1, 1.2, [
    [B("Ferramentas: "), N("Python, Jupyter, pandas, numpy, matplotlib, seaborn e scikit-learn.")],
    [B("Atenção às moedas: "), N("cada cidade tem a sua moeda, por isso os preços só são comparados entre cidades "
                                  "através de um preço relativo (100 = preço mediano da cidade).")]], size=15, space=4)

# ---------------------------------------------------------------- 4. cleaning
s = new_slide("Limpeza: removemos só 0,33% dos anúncios", tag="Limpeza", notes=(
    "Na limpeza tratámos cinco problemas. Removemos 160 avaliações repetidas e 113 anúncios com preço zero. "
    "Para os valores em falta, decidimos coluna a coluna: a coluna district só existia em Nova Iorque e foi removida; "
    "o número de quartos foi preenchido com a mediana dos anúncios com a mesma capacidade; e as classificações em "
    "falta ficaram em falta, porque são anúncios sem avaliações e inventar notas seria errado. Por fim, removemos 641 "
    "preços extremos com a regra do IQR. No total saíram apenas 919 anúncios."))
picture(s, G / "01_valores_em_falta.png", 0.5, 1.6, 5.85, 3.5,
        "Gráfico de barras com a percentagem de valores em falta por coluna; district tem 87%")
data = [["Problema", "Decisão", "Afetados"],
        ["Avaliações repetidas", "Removidas (cada uma conta 1 vez)", "160"],
        ["Preço 0 / capacidade 0", "Anúncios removidos", "113"],
        ["district (só Nova Iorque)", "Coluna removida", "87%"],
        ["Sem dados do anfitrião", "Anúncios removidos", "165"],
        ["N.º de quartos em falta", "Mediana por capacidade", "10%"],
        ["Classificações em falta", "Mantidas (sem avaliações)", "33%"],
        ["Preços extremos (3×IQR)", "Removidos, cidade a cidade", "641"],
        ["Bairro com texto corrompido", "Nome corrigido", "976"]]
table(s, data, 6.55, 1.65, 6.18, [2.55, 2.68, 0.95], size=13, head_size=13, row_h=0.36, align_right_from=2)
takeaways(s, [[B("279 712 → 278 793 anúncios "), N("(919 removidos = 0,33%). Removemos só o que era claramente "
                                                  "errado; casas de luxo verdadeiras ficam nos dados.")],
              [B("Valores em falta: "), N("decidimos caso a caso — remover, preencher ou manter — conforme o motivo da "
                                          "falta.")]], y=5.35, h=1.35)

# ---------------------------------------------------------------- 5. integration and transformation
s = new_slide("Integração e transformação", tag="Integração e transformação", notes=(
    "Para integrar os dois ficheiros, contámos as avaliações de cada anúncio e juntámos essa contagem com um merge "
    "pela coluna listing_id. Também juntámos a cidade a cada avaliação, para estudar a procura ao longo do tempo. "
    "Depois criámos o preço relativo: o preço a dividir pela mediana da cidade, vezes 100. Assim, 100 é o preço "
    "típico da cidade e podemos comparar cidades com moedas diferentes. Como o preço é muito assimétrico, usamos "
    "também o logaritmo, que reduz a assimetria de 9,9 para 0,8."))
bullets(s, 0.6, 1.7, 5.2, 3.9, [
    [B("Integração: "), N("n.º de avaliações por anúncio juntado com merge (listing_id). 69% dos anúncios têm pelo "
                          "menos uma avaliação.")],
    [B("Preço relativo "), N("= preço ÷ mediana da cidade × 100. 100 = preço típico; 200 = o dobro.")],
    [B("Logaritmo: "), N("assimetria do preço relativo de 9,86 para 0,76.")],
    [B("Novas variáveis: "), N("n.º de comodidades, 12 comodidades (sim/não), estadia mínima ≥ 30 noites, n.º de "
                               "anúncios do anfitrião.")],
    [B("Discretização: "), N("anfitrião em 3 classes (1 · 2–5 · 6+) e classificação em 5 classes.")]],
    size=15, space=7)
picture(s, G / "03_logaritmo.png", 6.1, 1.75, 6.63, 3.3,
        "Dois histogramas: preço relativo muito assimétrico e, à direita, o seu logaritmo quase simétrico")
takeaways(s, [[B("Porquê? "), N("Sem o preço relativo, comparar 80 € em Paris com 1 100 bahts em Banguecoque não "
                                "teria sentido; com ele, todas as cidades ficam na mesma escala.")]], y=5.65, h=1.15)

# ---------------------------------------------------------------- 6. scaling and encoding
s = new_slide("Escalonamento e codificação", tag="Integração e transformação", notes=(
    "O escalonamento põe as variáveis numa escala comum. Mostramos dois métodos: o StandardScaler, que deixa cada "
    "variável com média 0 e desvio-padrão 1, e o MinMaxScaler, que põe os valores entre 0 e 1. Isto é importante em "
    "métodos baseados em distâncias, como o K-means, porque sem escalonamento a variável com números maiores "
    "dominaria. Para o tipo de alojamento, que não tem ordem, usamos one-hot encoding."))
picture(s, G / "04_escalonamento.png", 0.6, 1.7, 12.13, 2.75,
        "Caixas de bigodes de 4 variáveis antes e depois do StandardScaler")
data = [["Método", "Fórmula", "Resultado"],
        ["StandardScaler", "(x − média) ÷ desvio-padrão", "média 0, desvio-padrão 1"],
        ["MinMaxScaler", "(x − mínimo) ÷ (máximo − mínimo)", "valores entre 0 e 1"],
        ["One-hot (tipo)", "uma coluna 0/1 por categoria", "4 colunas, sem ordem artificial"]]
table(s, data, 0.6, 4.7, 7.4, [1.9, 3.1, 2.4], size=13, row_h=0.4, first_bold=True)
box(s, 8.3, 4.7, 4.43, 1.6, fill=CARD, name="Porquê escalonar")
text(s, 8.5, 4.8, 4.1, 1.45, [[B("Porquê escalonar? ")],
                              [N("Hóspedes vão de 1 a 16 e avaliações de 0 a quase 900. Sem escalonamento, "
                                 "métodos baseados em distâncias dariam peso a mais às variáveis com números "
                                 "maiores.")]], size=14)

# ---------------------------------------------------------------- 7. Q1 supply
s = new_slide("Paris lidera; Hong Kong é dominado por quartos", tag="P1 · Oferta", notes=(
    "Paris é de longe o maior mercado, com 64 mil anúncios — quase um em cada quatro. Em quase todas as cidades "
    "predominam os espaços inteiros, sobretudo em Paris, com 86%. Hong Kong é a exceção: só 36% são espaços "
    "inteiros e mais de metade são quartos privados."))
picture(s, G / "05_anuncios_por_cidade.png", 0.6, 1.65, 5.95, 3.6, "Barras com o número de anúncios por cidade")
picture(s, G / "06_tipo_por_cidade.png", 6.78, 1.65, 5.95, 3.6,
        "Barras empilhadas com a percentagem de cada tipo de alojamento por cidade")
takeaways(s, [[B("Paris: "), N("64 403 anúncios (23% do total) e 86% de espaços inteiros.")],
              [B("Hong Kong: "), N("o mercado mais pequeno (7 071) e o único dominado por quartos — só 36% são "
                                   "espaços inteiros.")]])

# ---------------------------------------------------------------- 8. Q1 long stays and professional hosts
s = new_slide("Nova Iorque: 2 em cada 3 anúncios exigem 30+ noites", tag="P1 · Oferta", notes=(
    "Em Nova Iorque, 67% dos anúncios exigem uma estadia mínima de 30 noites ou mais; nas outras cidades isto fica "
    "entre 2 e 11%. É um padrão compatível com regras locais que limitam o aluguer de curta duração. Vemos também "
    "diferenças grandes na profissionalização: em Hong Kong, 81% dos anúncios são de anfitriões com vários anúncios, "
    "contra 26% em Paris."))
picture(s, G / "07_estadia_minima_30.png", 0.6, 1.65, 7.0, 3.85,
        "Barras com a percentagem de anúncios com estadia mínima de 30 noites ou mais; Nova Iorque com 67%")
text(s, 7.95, 1.7, 4.8, 0.4, "Anúncios de anfitriões com vários anúncios", size=16, bold=True, color=NAVY)
kpi(s, 7.95, 2.2, 2.3, 1.3, "81%", "Hong Kong", color=ORANGE)
kpi(s, 10.43, 2.2, 2.3, 1.3, "71%", "Banguecoque", color=ORANGE)
kpi(s, 7.95, 3.7, 2.3, 1.3, "26%", "Paris", color=BLUE)
kpi(s, 10.43, 3.7, 2.3, 1.3, "46%", "Todas as cidades", color=NAVY)
takeaways(s, [[B("Nova Iorque "), N("é um caso à parte: 67% exigem 30+ noites (2% a 11% nas outras cidades) — "
                                    "compatível com regras que limitam o aluguer de curta duração.")],
              [B("Na Ásia a oferta é mais profissional; "), N("em Paris predomina o particular com um só anúncio.")]],
          y=5.7, h=1.15)

# ---------------------------------------------------------------- 9. Q2 room type and capacity
s = new_slide("O tipo de alojamento e a capacidade definem o preço", tag="P2 · Preço", notes=(
    "Usamos o preço relativo, em que 100 é o preço típico da cidade. Um espaço inteiro custa em mediana 121, um "
    "quarto privado 65 e um quarto partilhado 40. A capacidade é o fator mais forte: um alojamento para 2 pessoas "
    "fica em 81, para 4 em 125 e para 8 em 303. A correlação de Spearman entre capacidade e preço é de 0,53."))
picture(s, G / "08_preco_por_tipo.png", 0.6, 1.65, 5.95, 3.6,
        "Caixas de bigodes do preço relativo por tipo de alojamento")
picture(s, G / "09_preco_por_capacidade.png", 6.78, 1.65, 5.95, 3.6,
        "Barras com o preço relativo mediano por número de hóspedes, a subir de 50 para 405")
takeaways(s, [[B("Tipo (mediana): "), N("espaço inteiro 121 · quarto privado 65 · quarto partilhado 40 (100 = preço "
                                        "típico da cidade).")],
              [B("Capacidade: "), N("2 hóspedes → 81; 4 → 125; 8 → 303. É a correlação mais forte com o preço "
                                    "(ρ = 0,53).")]])

# ---------------------------------------------------------------- 10. Q2 amenities and location
s = new_slide("Comodidades e localização também contam", tag="P2 · Preço", notes=(
    "Comparando só espaços inteiros, os anúncios com jacuzzi, máquina de lavar loiça, estacionamento gratuito ou "
    "piscina são bastante mais caros. Mas atenção: é uma associação, não uma causa — uma casa com piscina também "
    "costuma ser maior. No mapa de Nova Iorque, os 25% de anúncios mais caros estão concentrados em Manhattan e na "
    "parte de Brooklyn mais próxima."))
picture(s, G / "10_comodidades.png", 0.6, 1.65, 7.2, 3.75,
        "Barras com a diferença de preço relativo entre anúncios com e sem cada comodidade")
picture(s, G / "11_mapa_nova_iorque.png", 8.1, 1.6, 4.63, 3.85,
        "Mapa de pontos de Nova Iorque com os 25% de anúncios mais caros a azul, concentrados em Manhattan")
takeaways(s, [[B("Comodidades (espaços inteiros): "), N("jacuzzi +66 pontos, máquina de lavar loiça +44, "
                                                        "estacionamento +35, piscina +33. Associação, não causa.")],
              [B("Localização: "), N("em Nova Iorque, os anúncios mais caros concentram-se em Manhattan.")]])

# ---------------------------------------------------------------- 11. Q3 ratings
s = new_slide("As classificações estão concentradas no topo", tag="P3 · Qualidade", notes=(
    "As classificações vão de 0 a 100, mas quase todas estão perto do máximo: a média é 93,4 e a mediana 96. "
    "30% dos anúncios têm nota 100 e 82% têm 90 ou mais. Por isso, uma nota de 90, que parece boa, já está abaixo "
    "do anúncio típico. A classificação também quase não se relaciona com o preço."))
picture(s, G / "13_classificacoes.png", 0.6, 1.65, 7.3, 4.0,
        "Histograma das classificações, com a maioria entre 90 e 100 e um pico em 100")
kpi(s, 8.2, 1.7, 2.17, 1.3, "93,4", "classificação média")
kpi(s, 10.56, 1.7, 2.17, 1.3, "96", "classificação mediana")
kpi(s, 8.2, 3.2, 2.17, 1.3, "30,5%", "com nota 100", color=ORANGE)
kpi(s, 10.56, 3.2, 2.17, 1.3, "81,7%", "com 90 ou mais", color=ORANGE)
takeaways(s, [[B("Uma nota de 90 já está abaixo do típico: "), N("as classificações distinguem pouco os anúncios "
                                                                 "(assimetria −3,76).")],
              [B("Nota e preço quase não se relacionam "), N("(ρ = 0,08): uma boa nota não significa um preço "
                                                              "alto.")]], y=5.85, h=1.0, size=15)

# ---------------------------------------------------------------- 12. Q3 superhosts
s = new_slide("Superhosts: mais procura, mas não mais caros", tag="P3 · Qualidade", notes=(
    "Os Superhosts são 18% dos anúncios. Têm notas mais altas e muito mais avaliações — a mediana é 22 contra 2 — "
    "mas o preço é praticamente igual. Responder depressa está muito ligado ao estatuto: 35% dos anfitriões que "
    "respondem em menos de uma hora são Superhosts, contra 4% dos que demoram vários dias. Os anfitriões com 6 ou "
    "mais anúncios têm notas um pouco mais baixas."))
data = [["", "Superhosts", "Outros"],
        ["% dos anúncios", "18%", "82%"],
        ["Classificação média", "97,0", "92,3"],
        ["Avaliações (mediana)", "22", "2"],
        ["Preço relativo (mediana)", "103", "100"]]
table(s, data, 0.6, 1.75, 5.6, [2.6, 1.5, 1.5], size=15, head_size=15, row_h=0.5, first_bold=True,
      align_right_from=1)
box(s, 0.6, 4.45, 5.6, 1.0, fill=CARD, name="Tipo de anfitrião")
text(s, 0.8, 4.55, 5.3, 0.85, [[B("Anfitriões com 6+ anúncios: "), N("classificação média 91,3, contra 94,2 nos "
                                                                     "que têm só 1 anúncio.")]], size=14)
picture(s, G / "14_superhost_resposta.png", 6.5, 1.65, 6.23, 3.85,
        "Barras com a percentagem de Superhosts por tempo de resposta: 35% em menos de 1 hora, 4% em vários dias")
takeaways(s, [[B("Superhosts "), N("têm melhores notas e 11 vezes mais avaliações (mediana), mas cobram quase o "
                                   "mesmo.")],
              [B("Responder depressa: "), N("35% de Superhosts entre quem responde em menos de 1 hora, contra 4% "
                                            "entre quem demora vários dias.")]], y=5.75, h=1.1)

# ---------------------------------------------------------------- 13. Q4 growth and COVID
s = new_slide("Procura ×13 até 2019 e colapso em 2020", tag="P4 · Procura", notes=(
    "Usamos o número de avaliações como indicador da procura, porque cada avaliação corresponde a uma estadia. "
    "Entre 2014 e 2019 as avaliações multiplicaram-se por 13. Em 2020 caíram 54%, e em abril de 2020 caíram 92% face "
    "a abril de 2019 — o efeito dos confinamentos da COVID-19. A recuperação no verão de 2020 foi apenas parcial."))
picture(s, G / "15_avaliacoes_por_ano.png", 0.6, 1.65, 5.95, 3.6, "Barras com o número de avaliações por ano, "
        "a crescer até 2019 e a cair em 2020")
picture(s, G / "16_avaliacoes_por_mes.png", 6.78, 1.65, 5.95, 3.6,
        "Linha com as avaliações por mês de 2019 a janeiro de 2021, com queda abrupta em abril de 2020")
takeaways(s, [[B("Crescimento: "), N("121 783 avaliações em 2014 → 1 630 599 em 2019 (×13).")],
              [B("COVID-19: "), N("−54% em 2020; em abril de 2020, −92% face a abril de 2019. Recuperação só "
                                  "parcial.")]])

# ---------------------------------------------------------------- 14. Q4 cities and seasonality
s = new_slide("A COVID e a sazonalidade variam entre cidades", tag="P4 · Procura", notes=(
    "A queda de 2020 foi muito diferente entre cidades: Roma e Hong Kong perderam mais de 70% das avaliações, "
    "enquanto o Rio de Janeiro e Istambul perderam 25%. Na sazonalidade, as cidades do Norte com inverno frio têm o "
    "mês mais fraco em fevereiro e o pico entre junho e outubro; nas cidades do Sul acontece o contrário, com o pico "
    "entre novembro e janeiro."))
picture(s, G / "17_covid_por_cidade.png", 0.6, 1.65, 5.6, 3.6,
        "Barras com a variação das avaliações em 2020 face a 2019 por cidade, de -74% em Roma a -25% no Rio")
picture(s, G / "18_sazonalidade.png", 6.4, 1.65, 6.33, 3.6,
        "Mapa de calor com a percentagem das avaliações do ano em cada mês, por cidade")
takeaways(s, [[B("2020 vs 2019: "), N("Roma −74% e Hong Kong −72%; Rio de Janeiro e Istambul só −25%.")],
              [B("Sazonalidade oposta: "), N("Norte (Paris, Nova Iorque, Roma, Istambul) mais fraco em fevereiro; "
                                             "Sul (Sydney, Rio, Cidade do Cabo) com pico entre novembro e janeiro.")]])

# ---------------------------------------------------------------- 15. conclusions
s = new_slide("Conclusões e recomendações", tag="Conclusões", notes=(
    "Em resumo: os mercados são muito diferentes entre si; o preço depende sobretudo do tipo de alojamento e da "
    "capacidade; as classificações são quase todas altas e os Superhosts têm muito mais procura sem cobrar mais; e a "
    "procura cresceu muito até 2019, caiu com a COVID e varia ao longo do ano. Deixamos três recomendações e "
    "reconhecemos as limitações: as avaliações não são reservas, o preço é o anunciado num só momento e os "
    "resultados são associações, não causas."))
columns_content = [("Conclusões", [
    [B("P1 "), N("Mercados muito diferentes: Paris com 23% dos anúncios; Nova Iorque com 67% de estadias de 30+ "
                 "noites.")],
    [B("P2 "), N("O preço depende sobretudo do tipo e da capacidade; jacuzzi, piscina e localização somam.")],
    [B("P3 "), N("Notas concentradas no topo (mediana 96); Superhosts com muito mais procura.")],
    [B("P4 "), N("Procura ×13 até 2019; −54% em 2020; sazonalidade oposta Norte/Sul.")]]),
        ("Recomendações", [
            [B("Anfitriões: "), N("comparar o preço com anúncios do mesmo tipo e capacidade; responder depressa.")],
            [B("Plataforma: "), N("mostrar a nota face à média da cidade, porque quase todas as notas são altas.")],
            [B("Cidades: "), N("usar a sazonalidade e a recuperação pós-COVID para planear o turismo.")]]),
        ("Limitações", [
            N("As avaliações indicam a procura, mas não são reservas."),
            N("Preço anunciado num só momento (início de 2021), não o preço pago."),
            N("Moedas diferentes: só comparamos preços relativos."),
            N("Encontrámos associações, não causas.")])]
for i, (heading, col_items) in enumerate(columns_content):
    x = 0.6 + i * 4.1
    box(s, x, 1.7, 3.93, 4.15, fill=CARD if i < 2 else LIGHT, name=f"Coluna {heading}")
    text(s, x + 0.25, 1.85, 3.5, 0.45, heading, size=19, bold=True, color=NAVY)
    bullets(s, x + 0.25, 2.4, 3.5, 3.4, [it if isinstance(it, list) else [it] for it in col_items], size=14, space=8)
box(s, 0.6, 6.05, 12.13, 0.8, fill=NAVY, name="Mensagem final")
text(s, 0.85, 6.05, 11.7, 0.8, [[("Em resumo: ", {"bold": True, "color": WHITE}),
                                 ("o preço depende sobretudo do tipo e da capacidade; a procura está ligada à "
                                  "reputação (Superhosts) e à época do ano.", {"color": WHITE})]],
     size=16, anchor=MSO_ANCHOR.MIDDLE, name="Texto da mensagem final")

# ---------------------------------------------------------------- 16. thank you
s = new_slide(dark=True, notes="Obrigado pela atenção. Ficamos disponíveis para perguntas. Nos anexos estão a matriz "
                               "de correlações, os outliers por cidade, o resumo por cidade e as variáveis usadas.")
text(s, 0.8, 2.4, 11.5, 1.2, "Obrigado!", size=54, bold=True, color=WHITE)
text(s, 0.8, 3.6, 11.5, 0.6, "Perguntas?", size=28, color=ICE)
text(s, 0.8, 5.6, 11.5, 0.5, "Grupo [n.º] — [nomes dos elementos do grupo] · Anexos a seguir", size=16, color=ICE)

# ---------------------------------------------------------------- appendices
s = new_slide("Anexo A · Correlações entre variáveis numéricas", tag="Anexo", notes=(
    "Matriz de correlação de Spearman, usada porque o preço e o número de avaliações são muito assimétricos."))
picture(s, G / "12_correlacoes.png", 0.6, 1.6, 6.6, 5.3, "Matriz de correlação de Spearman entre 7 variáveis")
bullets(s, 7.6, 1.9, 5.1, 4.5, [
    [B("Spearman "), N("em vez de Pearson: usa a ordem dos valores, por isso não é afetado pela assimetria nem pelos "
                       "valores extremos.")],
    [B("Preço relativo: "), N("correlação moderada com hóspedes (0,53) e quartos (0,48).")],
    [B("Classificação: "), N("quase sem relação com o preço (0,08).")],
    [B("N.º de avaliações: "), N("relacionado com o n.º de comodidades (0,42).")],
    [B("Hóspedes e quartos "), N("estão muito relacionados entre si (0,71).")]], size=15, space=8)

s = new_slide("Anexo B · Outliers de preço por cidade", tag="Anexo", notes=(
    "Caixas de bigodes do logaritmo do preço antes da remoção dos outliers. A regra foi aplicada cidade a cidade, "
    "porque as moedas são diferentes."))
picture(s, G / "02_outliers_preco.png", 0.6, 1.6, 7.3, 4.6, "Caixas de bigodes do logaritmo do preço por cidade")
data = [["Cidade", "Removidos"], ["Paris", "192"], ["Roma", "104"], ["Banguecoque", "80"], ["Nova Iorque", "62"],
        ["Istambul", "53"], ["Rio de Janeiro", "51"], ["Cidade do México", "37"], ["Sydney", "28"],
        ["Cidade do Cabo", "22"], ["Hong Kong", "12"], ["Total", "641"]]
table(s, data, 8.3, 1.65, 4.43, [2.9, 1.53], size=13, row_h=0.37, align_right_from=1)
text(s, 0.6, 6.3, 7.3, 0.6, "Regra: outlier extremo = log(preço) fora de [Q1 − 3×IQR ; Q3 + 3×IQR], em cada cidade.",
     size=14, color=GRAY)

s = new_slide("Anexo C · Resumo por cidade", tag="Anexo", notes=(
    "Tabela-resumo por cidade, guardada pelo notebook em tabelas/resumo_cidades.csv. O preço mediano está na moeda "
    "local de cada cidade."))
rc = pd.read_csv(ROOT / "tabelas" / "resumo_cidades.csv", encoding="utf-8-sig")


def pt(v, d=1):
    return f"{v:,.{d}f}".replace(",", "§").replace(".", ",").replace("§", " ")


data = [["Cidade", "Anúncios", "Preço mediano (moeda local)", "% espaço inteiro", "% anfitrião c/ vários",
         "% Superhost", "% estadia ≥ 30 noites", "Classificação média"]]
for row in rc.itertuples(index=False):
    city, n_listings, median_price, *pcts, mean_rating = row
    data.append([city, pt(n_listings, 0), pt(median_price, 0)] + [pt(v) for v in pcts] + [pt(mean_rating)])
table(s, data, 0.6, 1.65, 12.13, [1.95, 1.25, 1.75, 1.45, 1.55, 1.3, 1.5, 1.38], size=13, head_size=12, row_h=0.42,
      first_bold=True, align_right_from=1)

s = new_slide("Anexo D · Variáveis utilizadas", tag="Anexo", notes="Variáveis do Listings.csv usadas na análise e "
                                                                  "variáveis criadas por nós.")
data = [["Variável", "Tipo", "Significado"],
        ["price", "Numérica", "Preço por noite, na moeda local"],
        ["accommodates · bedrooms", "Numérica", "N.º de hóspedes · n.º de quartos"],
        ["minimum_nights", "Numérica", "Estadia mínima (noites)"],
        ["review_scores_rating", "Numérica (0–100)", "Classificação global"],
        ["city · room_type · neighbourhood", "Categórica", "Cidade · tipo de alojamento · bairro"],
        ["host_response_time", "Categórica ordinal", "Tempo de resposta do anfitrião"],
        ["host_is_superhost · instant_bookable", "Binária (t/f)", "Superhost · reserva imediata"],
        ["host_since", "Data", "Data de registo do anfitrião"],
        ["amenities", "Texto (lista)", "Comodidades oferecidas"],
        ["latitude · longitude", "Numérica", "Localização (mapa)"],
        ["relative_price (criada)", "Numérica", "Preço ÷ mediana da cidade × 100"],
        ["n_reviews (criada)", "Numérica", "N.º de avaliações do anúncio (Reviews.csv)"],
        ["n_amenities · host_type (criadas)", "Numérica · categórica", "N.º de comodidades · 1 / 2–5 / 6+ anúncios"]]
table(s, data, 0.6, 1.65, 12.13, [4.3, 2.6, 5.23], size=13, row_h=0.37, first_bold=True)

prs.core_properties.title = "Airbnb em 10 cidades — AI Data Modeling"
prs.core_properties.author = "Grupo [n.º]"
prs.save(OUT)
print("guardado:", OUT, "| diapositivos:", len(prs.slides))
