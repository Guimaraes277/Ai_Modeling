"""Executive summary (max 3 pages, text in pt-PT) as a Word file; the PDF is made with LibreOffice."""
from pathlib import Path

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parents[1]   # project folder
G = ROOT / "graficos"
OUT = ROOT / "entregaveis" / "Sumario_Executivo_Airbnb.docx"
NAVY = RGBColor(0x1E, 0x27, 0x61)
GRAY = RGBColor(0x66, 0x66, 0x66)

doc = Document()
sec = doc.sections[0]
sec.page_height, sec.page_width = Cm(29.7), Cm(21.0)
sec.top_margin = sec.bottom_margin = Cm(1.8)
sec.left_margin = sec.right_margin = Cm(2.0)

normal = doc.styles["Normal"]
normal.font.name = "Calibri"
normal.font.size = Pt(10.5)
normal.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
normal.paragraph_format.space_after = Pt(4)
normal.paragraph_format.line_spacing = 1.08
for name in ("List Bullet",):
    st = doc.styles[name]
    st.font.name = "Calibri"
    st.font.size = Pt(10.5)
    st.paragraph_format.space_after = Pt(2)


def heading(text, size=13, before=10):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = NAVY
    return p


def para(parts, style=None, after=None):
    """parts: str or list of (text, bold)."""
    p = doc.add_paragraph(style=style)
    if after is not None:
        p.paragraph_format.space_after = Pt(after)
    for t, b in ([(parts, False)] if isinstance(parts, str) else parts):
        r = p.add_run(t)
        r.bold = b
    return p


def bullet(parts):
    return para(parts, style="List Bullet")


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


# ------------------------------------------------------------------ header
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("Airbnb em 10 cidades: oferta, preços, classificações e procura")
r.bold, r.font.size, r.font.color.rgb = True, Pt(18), NAVY
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(2)
r = p.add_run("Sumário Executivo · AI Data Modeling · Pós-Graduação em Applied AI & Machine Learning (2026/27) · "
              "Docente: Prof. Jorge Caiado")
r.font.size, r.font.color.rgb = Pt(10), GRAY
p = doc.add_paragraph()
p.paragraph_format.space_after = Pt(6)
r = p.add_run("Grupo [n.º] — [nomes dos elementos do grupo]")
r.bold, r.font.size = True, Pt(11)

# ------------------------------------------------------------------ 1
heading("1. Objetivo e dados", before=4)
para("Aplicámos o processo de modelação de dados — importação, representação, limpeza, integração, transformação e "
     "análise exploratória (EDA) — a dados reais da Airbnb, justificando cada decisão, para responder a quatro "
     "perguntas: (P1) como é a oferta em cada cidade; (P2) que características estão associadas a preços mais altos; "
     "(P3) como são as classificações dos hóspedes e o que distingue os Superhosts; (P4) como evoluiu a procura ao "
     "longo dos anos, incluindo a COVID-19, e ao longo do ano.")
para([("Dados. ", True),
      ("Usámos apenas os dois ficheiros fornecidos: ", False), ("Listings.csv", True),
      (" (279 712 anúncios × 33 variáveis, em 10 cidades: Paris, Nova Iorque, Sydney, Roma, Rio de Janeiro, Istambul, "
       "Cidade do México, Banguecoque, Cidade do Cabo e Hong Kong) e ", False), ("Reviews.csv", True),
      (" (5 373 143 avaliações, de novembro de 2008 a março de 2021). Os dois ficheiros ligam-se pela coluna "
       "listing_id. Cada cidade tem a sua moeda, por isso nunca comparamos preços de cidades diferentes diretamente.",
       False)])

# ------------------------------------------------------------------ 2
heading("2. Metodologia")
t = doc.add_table(rows=1, cols=2)
t.alignment = WD_TABLE_ALIGNMENT.CENTER
t.style = "Table Grid"
rows = [("Etapa", "O que fizemos e porquê"),
        ("Importação e representação", "Leitura com pandas (read_csv); análise com info() e describe(); escolha das 21 "
                                       "colunas necessárias e classificação por tipo (numérica, categórica, binária, "
                                       "data, texto)."),
        ("Limpeza", "160 avaliações duplicadas removidas; 113 anúncios com preço 0 removidos (incluem os 85 com "
                    "capacidade 0); valores em falta tratados caso a caso — district removida (só existia em Nova "
                    "Iorque), 165 anúncios sem dados do anfitrião removidos, n.º de quartos preenchido com a mediana "
                    "dos anúncios com a mesma capacidade e classificações em falta mantidas (são anúncios sem "
                    "avaliações; inventar notas seria errado); 641 preços extremos removidos com a regra 3×IQR sobre o "
                    "logaritmo do preço, cidade a cidade; nome de bairro corrompido corrigido. Resultado: 278 793 "
                    "anúncios (só 0,33% removidos)."),
        ("Integração", "Número de avaliações por anúncio juntado à tabela de anúncios (merge por listing_id); cidade "
                       "associada a cada avaliação para estudar a procura por cidade e por mês."),
        ("Transformação", "Preço relativo = preço ÷ mediana da cidade × 100 (100 = preço típico), para comparar "
                          "cidades com moedas diferentes; logaritmo (assimetria de 9,86 para 0,76); n.º de "
                          "comodidades e 12 indicadores sim/não; discretização (tipo de anfitrião, classes de "
                          "classificação); one-hot do tipo de alojamento; escalonamento com StandardScaler e "
                          "MinMaxScaler."),
        ("Análise exploratória", "18 gráficos (barras, caixas de bigodes, histogramas, mapa e mapas de calor) e "
                                 "correlação de Spearman (adequada a variáveis assimétricas). As avaliações são "
                                 "usadas como indicador da procura (cada avaliação = uma estadia).")]
for i, (a, b) in enumerate(rows):
    cells = t.rows[0].cells if i == 0 else t.add_row().cells
    cells[0].text, cells[1].text = a, b
    for c in cells:
        for pp in c.paragraphs:
            pp.paragraph_format.space_after = Pt(1)
            for rr in pp.runs:
                rr.font.size = Pt(9.5)
                if i == 0 or c is cells[0]:
                    rr.bold = True
                if i == 0:
                    rr.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if i == 0:
            shade(c, "1E2761")
t.autofit = False
t.columns[0].width, t.columns[1].width = Cm(3.6), Cm(13.4)
for row in t.rows:
    row.cells[0].width, row.cells[1].width = Cm(3.6), Cm(13.4)

# ------------------------------------------------------------------ 3
heading("3. Principais resultados")
para([("P1 — Oferta. ", True),
      ("Paris é o maior mercado (64 403 anúncios, 23% do total) e Hong Kong o mais pequeno (7 071). Predominam os "
       "espaços inteiros (65% no total; 86% em Paris), exceto em Hong Kong (36%), onde mais de metade são quartos "
       "privados. A oferta é mais profissional na Ásia: 81% dos anúncios de Hong Kong e 71% dos de Banguecoque "
       "pertencem a anfitriões com vários anúncios, contra 26% em Paris. Em Nova Iorque, 67% dos anúncios exigem uma "
       "estadia mínima de 30 noites ou mais (2% a 11% nas outras cidades), o que é compatível com regras locais que "
       "limitam o aluguer de curta duração.", False)])
para([("P2 — Preço. ", True),
      ("O tipo de alojamento e a capacidade são os fatores mais importantes. Em preço relativo (100 = mediana da "
       "cidade), um espaço inteiro custa 121, um quarto privado 65 e um quarto partilhado 40; um alojamento para 2 "
       "hóspedes custa 81, para 4 custa 125 e para 8 custa 303 (correlação de Spearman com a capacidade ρ = 0,53). Nos "
       "espaços inteiros, os anúncios com jacuzzi (+66 pontos), máquina de lavar loiça (+44), estacionamento gratuito "
       "(+35) ou piscina (+33) são mais caros — associações, não causas, porque estas casas também tendem a ser "
       "maiores. Em Nova Iorque, os 25% de anúncios mais caros concentram-se em Manhattan. A classificação quase não "
       "se relaciona com o preço (ρ = 0,08).", False)])

t2 = doc.add_table(rows=1, cols=2)
t2.alignment = WD_TABLE_ALIGNMENT.CENTER
for c, (img, cap) in zip(t2.rows[0].cells,
                         [("06_tipo_por_cidade.png", "Figura 1 — Tipo de alojamento por cidade (% dos anúncios)"),
                          ("15_avaliacoes_por_ano.png", "Figura 2 — Avaliações por ano (indicador da procura)")]):
    pp = c.paragraphs[0]
    pp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pp.add_run().add_picture(str(G / img), height=Cm(3.9))
    cp = c.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rr = cp.add_run(cap)
    rr.font.size, rr.font.color.rgb, rr.italic = Pt(9), GRAY, True

para([("P3 — Classificações e Superhosts. ", True),
      ("As notas estão muito concentradas no topo: média 93,4, mediana 96, 30,5% dos anúncios com 100 e 81,7% com 90 "
       "ou mais — uma nota de 90 já fica abaixo do anúncio típico. Os Superhosts (18% dos anúncios) têm notas mais "
       "altas (97,0 contra 92,3) e muito mais avaliações (mediana 22 contra 2), mas cobram praticamente o mesmo (preço "
       "relativo mediano 103 contra 100). Responder depressa está ligado ao estatuto: são Superhosts 35% dos "
       "anfitriões que respondem em menos de uma hora, contra 4% dos que demoram vários dias. Os anfitriões com 6 ou "
       "mais anúncios têm notas um pouco mais baixas (91,3 contra 94,2).", False)])
para([("P4 — Procura. ", True),
      ("As avaliações multiplicaram-se por 13 entre 2014 (121 783) e 2019 (1 630 599). Em 2020 caíram 54% e, em "
       "abril de 2020, 92% face a abril de 2019. A queda foi maior em Roma (−74%) e Hong Kong (−72%) e menor no Rio "
       "de Janeiro e em Istambul (−25%). A sazonalidade é oposta entre hemisférios: nas cidades do Norte com inverno "
       "frio (Paris, Nova Iorque, Roma, Istambul) o mês mais fraco é fevereiro e o pico vai de junho a outubro; no Sul "
       "(Sydney, Rio de Janeiro, Cidade do Cabo) o mês mais fraco é maio ou junho e o pico é entre novembro e janeiro.",
       False)])

# ------------------------------------------------------------------ 4
heading("4. Recomendações")
bullet([("Anfitriões: ", True), ("definir o preço comparando com anúncios do mesmo tipo e capacidade na mesma "
                                 "cidade; responder depressa às mensagens, um fator ligado ao estatuto de Superhost, "
                                 "que tem muito mais procura.", False)])
bullet([("Plataforma: ", True), ("como quase todas as notas são altas, mostrar a nota em comparação com a cidade "
                                 "ajudaria os hóspedes a distinguir os anúncios.", False)])
bullet([("Cidades: ", True), ("usar a sazonalidade e a recuperação desigual após a COVID-19 para planear o turismo "
                              "ao longo do ano; o caso de Nova Iorque mostra como as regras locais moldam a oferta.",
                              False)])

# ------------------------------------------------------------------ 5
heading("5. Limitações")
bullet("As avaliações são um indicador da procura, não o número real de reservas (nem todos os hóspedes avaliam).")
bullet("O preço é o preço anunciado num único momento (início de 2021, durante a pandemia), não o preço pago.")
bullet("Cada cidade tem a sua moeda; por isso só comparámos preços relativos entre cidades.")
bullet("As relações encontradas são associações e não provam causa-efeito.")

doc.core_properties.title = "Sumário Executivo — Airbnb em 10 cidades"
doc.core_properties.author = "Grupo [n.º]"
doc.save(OUT)
print("guardado:", OUT)
