#!/usr/bin/env python3
"""Gera a apresentação do case (discovery + desenho + protótipo). Uso: python gerar_apresentacao.py saida/apresentacao_case.pptx"""
import sys
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

NAVY = RGBColor(0x1F, 0x3A, 0x5F)
INK = RGBColor(0x22, 0x2B, 0x38)
MUTED = RGBColor(0x5B, 0x67, 0x78)
BLUE = RGBColor(0xDC, 0xE8, 0xF7)
BLUE_L = RGBColor(0x2F, 0x6D, 0xB5)
GRAY = RGBColor(0xEC, 0xEE, 0xF1)
ORANGE = RGBColor(0xFB, 0xE3, 0xC8)
ORANGE_L = RGBColor(0xC2, 0x6A, 0x12)
GREEN = RGBColor(0xDD, 0xF0, 0xDD)
GREEN_L = RGBColor(0x2E, 0x7D, 0x32)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]
total = 11


def txt(slide, x, y, w, h, paragraphs, size=18, color=INK, bold=False, align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Inches(0.05)
    first = True
    for p in paragraphs if isinstance(paragraphs, list) else [paragraphs]:
        para = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        if isinstance(p, tuple):  # (texto, dict)
            t, o = p
        else:
            t, o = p, {}
        r = para.add_run()
        r.text = t
        r.font.size = Pt(o.get("size", size))
        r.font.bold = o.get("bold", bold)
        r.font.color.rgb = o.get("color", color)
        r.font.name = "Calibri"
        para.alignment = align
        para.space_after = Pt(o.get("after", 6))
    return tb


def bullets(slide, x, y, w, h, items, size=18, gap=8):
    ps = [("•  " + i if isinstance(i, str) else ("•  " + i[0], i[1]), ) for i in items]
    out = []
    for i in items:
        if isinstance(i, str):
            out.append(("•  " + i, {"after": gap}))
        else:
            out.append(("•  " + i[0], {**i[1], "after": gap}))
    return txt(slide, x, y, w, h, out, size=size)


def titulo(slide, t, n, sub=None):
    txt(slide, 0.6, 0.35, 12.1, 0.8, t, size=30, color=NAVY, bold=True)
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(1.15), Inches(1.2), Inches(0.06))
    bar.fill.solid(); bar.fill.fore_color.rgb = BLUE_L; bar.line.fill.background()
    if sub:
        txt(slide, 0.6, 1.3, 12.1, 0.5, sub, size=16, color=MUTED)
    txt(slide, 11.6, 7.0, 1.3, 0.3, f"{n} / {total}", size=11, color=MUTED, align=PP_ALIGN.RIGHT)


def caixa(slide, x, y, w, h, titulo_, corpo, fill, line, size=13, tsize=None):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    s.adjustments[0] = 0.08
    s.fill.solid(); s.fill.fore_color.rgb = fill
    s.line.color.rgb = line; s.line.width = Pt(1.5)
    tf = s.text_frame; tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.08)
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
    r = p.add_run(); r.text = titulo_; r.font.bold = True; r.font.size = Pt(tsize or size + 1)
    r.font.color.rgb = INK; r.font.name = "Calibri"
    if corpo:
        p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run(); r2.text = corpo; r2.font.size = Pt(size - 1)
        r2.font.color.rgb = INK; r2.font.name = "Calibri"
    return s


def seta(slide, x1, y1, x2, y2):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = MUTED; c.line.width = Pt(2)
    ln = c.line._get_or_add_ln()
    from lxml import etree
    tail = etree.SubElement(ln, "{http://schemas.openxmlformats.org/drawingml/2006/main}tailEnd")
    tail.set("type", "triangle")


def notas(slide, t):
    slide.notes_slide.notes_text_frame.text = t


# 1 ---------------------------------------------------------------- capa
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
bg.fill.solid(); bg.fill.fore_color.rgb = NAVY; bg.line.fill.background()
txt(s, 0.9, 2.2, 11.5, 1.6, "Da tabela em PDF ao preço conferido", size=44, color=WHITE, bold=True)
txt(s, 0.9, 3.6, 11.5, 1.0,
    "Case prático · Analista de IA e Automação de Processos · Novo Ambiente", size=22,
    color=RGBColor(0xC9, 0xD8, 0xEE))
txt(s, 0.9, 5.6, 11.5, 0.6, "Herberth Cavalcanti", size=20, color=WHITE)
notas(s, "Abertura (30s). Roteiro dos 20 min: problema e achados na amostra (3 min), discovery (4), "
         "desenho da solução (5), protótipo ao vivo (4), limites e plano (4).")

# 2 ---------------------------------------------------------------- problema
s = prs.slides.add_slide(BLANK)
titulo(s, "O problema não é digitar: é não deixar um preço errado entrar", 2,
       "Tabela de exemplo (Oficina Modelo Móveis, nº 27): 5 páginas, 14 produtos, 3 layouts diferentes, e uma página que é só imagem.")
txt(s, 0.6, 1.95, 6.0, 0.5, "O que a conferência manual precisa pegar", size=20, color=NAVY, bold=True)
bullets(s, 0.6, 2.5, 6.1, 4.4, [
    "Errata na pág. 4 que sobrescreve um valor da pág. 2 (Cambará couro: 7.490 → 7.940).",
    "Vírgula fora do lugar: Sofá Jatobá 3 lugares, Grade 2, sai R$ 1.389,00, entre R$ 12.950,00 e R$ 15.210,00.",
    "Promoção com dois preços na mesma célula e data de validade em nota de rodapé.",
    "Valor cortado: \"R$ 2.350\" sem centavos (Travertino).",
], size=18)
txt(s, 6.9, 1.95, 6.0, 0.5, "E o que muda o significado do dado", size=20, color=NAVY, bold=True)
bullets(s, 6.9, 2.5, 6.0, 4.4, [
    "Traço (—) quer dizer \"não existe\"; \"sob consulta\" quer dizer \"existe, sem preço\".",
    "Item que sai de linha em 31/03/2027.",
    "Preços sem IPI (5%); tecido do cliente = Grade 1 + 8%.",
    "Lançamentos na pág. 5: a página é uma imagem, sem texto. Só OCR consegue ler.",
    "Produto só no cabeçalho; as linhas seguintes herdam o nome.",
], size=18)
notas(s, "Ponto central: um erro de preço silencioso custa mais do que o tempo de digitação. "
         "Estes achados saíram da amostra; são a base para decidir o que automatizar e o que mandar para uma pessoa.")

# 3 ---------------------------------------------------------------- discovery quem
s = prs.slides.add_slide(BLANK)
titulo(s, "Discovery: quem entrevistar", 3,
       "Antes de desenhar, ouvir cada ponta do processo. Hipóteses a confirmar, não conclusões.")
quem = [
    ("Quem digita hoje", "Como lê o PDF, onde erra, o que acha tedioso, que atalhos já usa."),
    ("Quem confere", "O que olha de fato, quais erros já pegou, quando desconfia de um preço."),
    ("Comprador / gestor de fornecedores", "Quantos fornecedores, quais são críticos, quem negocia reajuste e promoção."),
    ("Quem consome o preço", "Vendas, financeiro ou e-commerce: o que quebra quando o preço está errado ou atrasa."),
    ("Dono do sistema de destino", "Formato exigido (ERP, planilha, catálogo), campos obrigatórios, forma de importar."),
]
y = 1.95
for t, d in quem:
    caixa(s, 0.7, y, 3.9, 0.82, t, "", BLUE, BLUE_L, size=14)
    txt(s, 4.8, y + 0.05, 8.0, 0.8, d, size=16, anchor=MSO_ANCHOR.MIDDLE)
    y += 0.97
notas(s, "Entrevistas curtas, 30 min cada. Pedir para ver a tela/planilha enquanto a pessoa trabalha "
         "(observar é melhor que perguntar). Pedir também os últimos PDFs de 3 a 5 fornecedores diferentes.")

# 4 ---------------------------------------------------------------- discovery medir
s = prs.slides.add_slide(BLANK)
titulo(s, "Discovery: o que medir (a linha de base)", 4,
       "Sem número de partida não dá para provar que a automação melhorou algo.")
cols = [
    ("Volume e variedade", [
        "PDFs por mês e fornecedores ativos",
        "Linhas de preço por tabela",
        "Quantos layouts distintos existem",
        "% digitais x escaneados",
    ]),
    ("Tempo e atraso", [
        "Horas de digitação + conferência por tabela",
        "Dias entre a chegada do PDF e o preço valendo",
        "Pico de carga (fim/início de mês?)",
    ]),
    ("Qualidade e risco", [
        "Erros achados na conferência e erros que passaram",
        "Auditoria: 3 a 6 meses digitados x PDF original",
        "Custo de um preço errado (venda abaixo do custo, retrabalho)",
    ]),
]
x = 0.6
for t, itens in cols:
    caixa(s, x, 1.95, 3.95, 0.7, t, "", GRAY, MUTED, size=16)
    bullets(s, x + 0.05, 2.8, 3.9, 3.0, itens, size=15, gap=7)
    x += 4.1
txt(s, 0.6, 5.95, 12.2, 0.9,
    "Critério de sucesso combinado antes de construir: menos horas por tabela, zero erro de preço "
    "chegando ao sistema sem passar por uma checagem, e mais rapidez entre a chegada do PDF e o preço no ar. "
    "As metas numéricas saem da linha de base.", size=16, color=NAVY)
notas(s, "Não vou inventar números da empresa: esta é a lista do que eu pediria. A auditoria retroativa "
         "(comparar o digitado com o PDF original) mostra a taxa real de erro e onde ele costuma aparecer.")

# 5 ---------------------------------------------------------------- desenho
s = prs.slides.add_slide(BLANK)
titulo(s, "Desenho da solução: onde entra a IA e onde entra a pessoa", 5)
y0 = 2.4
caixa(s, 0.5, y0, 1.75, 1.3, "PDF chega", "e-mail ou pasta", GRAY, MUTED)
caixa(s, 2.6, y0, 1.95, 1.3, "1. Extrair", "texto e tabelas; OCR se escaneado", GRAY, MUTED)
caixa(s, 4.9, y0, 2.1, 1.3, "2. IA interpreta", "acha colunas, produtos e variações; entende errata e promoção", BLUE, BLUE_L)
caixa(s, 7.35, y0, 2.1, 1.3, "3. Regras e validações", "código, não IA: faixa de preço, errata, datas, soma", GRAY, MUTED)
caixa(s, 9.8, y0, 1.35, 1.3, "4. Semáforo", "", ORANGE, ORANGE_L)
for a, b in [(2.25, 2.6), (4.55, 4.9), (7.0, 7.35), (9.45, 9.8)]:
    seta(s, a, y0 + 0.65, b, y0 + 0.65)
caixa(s, 11.45, 1.75, 1.5, 1.2, "Verde", "publica na planilha/ERP", GREEN, GREEN_L, size=12)
caixa(s, 11.45, 3.2, 1.5, 1.2, "Revisão", "amarelo ou vermelho", ORANGE, ORANGE_L, size=12)
seta(s, 11.15, y0 + 0.3, 11.45, 2.35)
seta(s, 11.15, y0 + 1.0, 11.45, 3.8)
seta(s, 12.2, 4.4, 12.2, 5.05)
caixa(s, 10.7, 5.05, 2.25, 1.0, "Pessoa decide", "aprova ou corrige com o PDF ao lado", ORANGE, ORANGE_L, size=12)
txt(s, 0.5, 4.2, 9.6, 0.4, "Quem faz o quê", size=18, color=NAVY, bold=True)
bullets(s, 0.5, 4.65, 9.9, 2.4, [
    ("IA: ler layouts que mudam a cada fornecedor e texto livre (errata, promoção, nota de rodapé).",
     {"color": BLUE_L}),
    ("Código: tudo que dá para provar com regra. Faixa de preço, grade que não sobe, datas, contagem de colunas.",
     {"color": MUTED}),
    ("Pessoa: só o que sobra no amarelo/vermelho, o fornecedor novo e variações grandes de preço.",
     {"color": ORANGE_L}),
], size=15, gap=6)
notas(s, "A IA nunca decide sozinha o que vai para o sistema. Ela propõe a estrutura; o código valida; "
         "a pessoa decide o que não passou. Cada passo guarda o trecho do PDF de origem, para auditar.")

# 6 ---------------------------------------------------------------- humano
s = prs.slides.add_slide(BLANK)
titulo(s, "Conferência humana: poucas pessoas olhando as linhas certas", 6)
caixa(s, 0.6, 1.7, 3.9, 0.7, "Passa direto (verde)", "", GREEN, GREEN_L, size=16)
bullets(s, 0.65, 2.5, 3.9, 3.0, [
    "Todas as validações passam.",
    "Variação sobre a tabela anterior dentro do limite que o gestor definir.",
    "Fornecedor já conhecido, layout já visto.",
], size=15)
caixa(s, 4.7, 1.7, 3.9, 0.7, "Vai para revisão (amarelo)", "", ORANGE, ORANGE_L, size=16)
bullets(s, 4.75, 2.5, 3.9, 3.0, [
    "Preço fora do padrão da linha.",
    "Valor cortado ou ilegível.",
    "Errata, promoção ou saída de linha aplicada: conferir o texto.",
    "\"Sob consulta\" ou sem preço.",
], size=15)
caixa(s, 8.8, 1.7, 3.9, 0.7, "Sempre revisão (vermelho)", "", RGBColor(0xF8, 0xD7, 0xDA), RGBColor(0xB0, 0x2A, 0x37), size=16)
bullets(s, 8.85, 2.5, 3.9, 3.0, [
    "Fornecedor ou layout novo.",
    "Reajuste acima do limite.",
    "Linha que sumiu em relação à tabela anterior.",
    "Coluna que o sistema não soube mapear.",
], size=15)
txt(s, 0.6, 5.5, 12.2, 1.2,
    "A melhor validação é comparar com a tabela anterior (aqui, a nº 26): o que subiu, o que sumiu, o que é novo. "
    "O protótipo ainda não faz isso porque só tenho a nº 27. Fica como primeiro passo do piloto. "
    "Cada correção da pessoa vira regra ou exemplo para o próximo mês.",
    size=16, color=NAVY)
notas(s, "Os limites de variação de preço e o que é vermelho ou amarelo são decisões do gestor, não minhas: "
         "a proposta é um ponto de partida para a conversa.")

# 7 ---------------------------------------------------------------- protótipo
s = prs.slides.add_slide(BLANK)
titulo(s, "Protótipo: o que saiu do PDF de exemplo", 7,
       "Planilha gerada pelo script, sem ajuste manual. Produto, variação e preço, mais status e observação.")
stats = [("105", "linhas de preço\n(produto × variação)"), ("91", "sem pendência"),
         ("14", "para conferência\nhumana")]
x = 0.7
for n, l in stats:
    caixa(s, x, 2.0, 2.2, 1.5, n, l, BLUE if n != "14" else ORANGE, BLUE_L if n != "14" else ORANGE_L, size=15, tsize=36)
    x += 2.45
rows = [
    ("JAT-02 Grade 2", "R$ 1.389,00", "Revisar: fora do padrão da linha"),
    ("CAM-01 Couro", "R$ 7.940,00", "Corrigido pela errata (impresso: 7.490)"),
    ("ALE-65 Freijó", "R$ 1.390 até 31/01\nR$ 1.650 depois", "Promoção + preço regular, validade em datas"),
    ("QUA-45 Travertino", "R$ 2.350,00", "Revisar: sem centavos; sai de linha 31/03"),
    ("CAM-01 G4 · IPE-01 couro", "vazio", "Indisponível (—) x Sem preço (sob consulta)"),
    ("JUC-01 · CAL-01 (pág. 5)", "lidos por OCR", "Revisar: página é imagem; OCR perde acentos"),
]
txt(s, 0.7, 3.8, 6.0, 0.4, "Exemplos de linhas tratadas", size=18, color=NAVY, bold=True)
tbl = s.shapes.add_table(len(rows) + 1, 3, Inches(0.7), Inches(4.2), Inches(8.1), Inches(2.7)).table
tbl.columns[0].width, tbl.columns[1].width, tbl.columns[2].width = Inches(2.4), Inches(2.1), Inches(3.6)
for j, h in enumerate(["Item", "Preço na planilha", "Status / motivo"]):
    c = tbl.cell(0, j); c.text = h
for i, r_ in enumerate(rows, 1):
    for j, v in enumerate(r_):
        tbl.cell(i, j).text = v
for row in tbl.rows:
    for c in row.cells:
        for p in c.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(12); r.font.name = "Calibri"
for j in range(3):
    c = tbl.cell(0, j)
    c.fill.solid(); c.fill.fore_color.rgb = NAVY
    for p in c.text_frame.paragraphs:
        for r in p.runs:
            r.font.color.rgb = WHITE; r.font.bold = True
txt(s, 9.2, 3.8, 3.7, 0.4, "Como funciona", size=18, color=NAVY, bold=True)
bullets(s, 9.2, 4.25, 3.8, 2.8, [
    "Lê o PDF direto; página-imagem passa por OCR.",
    "Normaliza 3 layouts num esquema só.",
    "Aplica errata e promoção por regra.",
    "Valida e marca; nunca corrige em silêncio.",
    "Gera .xlsx e .csv.",
], size=14, gap=5)
notas(s, "Mostrar ao vivo: rodar o script e abrir a aba Pendências. O valor impresso nunca é apagado: "
         "quando há errata, a observação traz os dois valores.")

# 8 ---------------------------------------------------------------- ganho
s = prs.slides.add_slide(BLANK)
titulo(s, "Estimativa de ganho: cenário ilustrativo", 8,
       "Os números de entrada são hipóteses minhas. O discovery troca cada um pelo valor real.")
txt(s, 0.6, 1.9, 6.4, 0.4, "Premissas (a validar)", size=20, color=NAVY, bold=True)
prem = [
    ("Fornecedores com tabela por mês", "20"),
    ("Tempo hoje por tabela (digitar + conferir)", "3 h"),
    ("Tempo com automação (revisar só o amarelo/vermelho)", "0,5 h"),
]
t = s.shapes.add_table(len(prem) + 1, 2, Inches(0.6), Inches(2.4), Inches(6.6), Inches(2.2)).table
t.columns[0].width, t.columns[1].width = Inches(5.2), Inches(1.4)
for j, h in enumerate(["Premissa", "Valor"]):
    t.cell(0, j).text = h
for i, (a, b) in enumerate(prem, 1):
    t.cell(i, 0).text, t.cell(i, 1).text = a, b
for row in t.rows:
    for c in row.cells:
        for p_ in c.text_frame.paragraphs:
            for r in p_.runs:
                r.font.size = Pt(15); r.font.name = "Calibri"
for j in range(2):
    c = t.cell(0, j); c.fill.solid(); c.fill.fore_color.rgb = NAVY
    for p_ in c.text_frame.paragraphs:
        for r in p_.runs:
            r.font.color.rgb = WHITE; r.font.bold = True
txt(s, 0.6, 4.8, 6.6, 1.2,
    "Ganho (h/mês) = fornecedores × (tempo hoje − tempo com automação). "
    "Base da hipótese de 0,5 h: na amostra, 14 de 105 linhas (cerca de 13%) pediram revisão, 7 delas só por virem de OCR.",
    size=14, color=MUTED)
caixa(s, 7.7, 1.95, 2.5, 1.5, "60 h → 10 h", "por mês", BLUE, BLUE_L, size=15, tsize=30)
caixa(s, 10.4, 1.95, 2.5, 1.5, "≈ 50 h/mês", "liberadas (cerca de 83%)", GREEN, GREEN_L, size=15, tsize=30)
txt(s, 7.7, 3.7, 5.2, 0.4, "E se for menor?", size=18, color=NAVY, bold=True)
txt(s, 7.7, 4.15, 5.2, 1.0,
    "Com 10 fornecedores e 2 h por tabela: 20 h → 5 h por mês, ganho de 15 h. "
    "A faixa realista fica entre os dois cenários até medir.", size=15)
txt(s, 7.7, 5.3, 5.2, 0.4, "Ganhos que horas não mostram", size=18, color=NAVY, bold=True)
bullets(s, 7.7, 5.75, 5.2, 1.3, [
    "Erro de preço barrado antes de publicar.",
    "Preço no ar mais cedo depois que o PDF chega.",
], size=15, gap=4)
notas(s, "Deixar claro: é um modelo, não uma medição. A fórmula é o que vale; os números entram do discovery. "
         "Custo de implantar e manter entra na conta depois da linha de base (desenvolvimento, IA por tabela, revisão).")

# 9 ---------------------------------------------------------------- limites
s = prs.slides.add_slide(BLANK)
titulo(s, "O que o protótipo ainda não resolve", 9, "Honestidade sobre os limites é parte do desenho.")
bullets(s, 0.6, 1.95, 12.2, 4.8, [
    "As regras de leitura foram escritas para este fornecedor e este layout. Outro fornecedor exige o passo 2 do desenho (a IA ler o layout), que fica para o piloto.",
    "A página 5 é imagem e o OCR perde acentos e não leu a célula do traço. Por isso toda a página vai para revisão humana. Um PDF inteiro escaneado não foi testado.",
    "Não compara com a tabela anterior (nº 26), a validação mais forte, porque só há a nº 27.",
    "Nomes de produto com mais de duas palavras na mesma linha do código seriam cortados: limitação conhecida da regra atual.",
    "Os limites de aprovação automática e as cores do semáforo são propostas para o gestor decidir.",
    "\"Tecido do cliente = Grade 1 + 8%\" ficou como regra registrada nos metadados, não como linhas de preço.",
], size=17, gap=10)
notas(s, "Dizer o que não foi testado é mais convincente do que esconder. Todos os limites têm um próximo passo no slide seguinte.")

# 9 ---------------------------------------------------------------- plano
s = prs.slides.add_slide(BLANK)
titulo(s, "Plano: provar em pequeno, depois escalar", 10)
fases = [
    ("1. Discovery e linha de base", "Semana 1", "Entrevistas, 3 a 5 PDFs reais, auditoria de meses passados, metas."),
    ("2. Piloto em modo sombra", "Semanas 2–3", "Roda em paralelo ao processo manual em 1 ou 2 fornecedores. Compara resultado, sem publicar."),
    ("3. Revisão assistida", "Semanas 4–5", "Pessoa só vê o amarelo/vermelho. Mede tempo e erros evitados contra a linha de base."),
    ("4. Escala", "Depois", "Novos fornecedores entram com checklist. Correções viram regras. Relatório mensal."),
]
y = 1.65
for t, q, d in fases:
    caixa(s, 0.6, y, 3.9, 1.05, t, q, BLUE, BLUE_L, size=14)
    txt(s, 4.75, y + 0.05, 8.1, 1.0, d, size=17, anchor=MSO_ANCHOR.MIDDLE)
    y += 1.25
txt(s, 0.6, 6.6, 12.2, 0.5,
    "Prazos são estimativa para conversar; o discovery ajusta o cronograma.", size=13, color=MUTED)
notas(s, "O modo sombra é o que dá confiança ao gestor: dá para ver a automação errando, ou não, sem risco para o preço publicado.")

# 10 --------------------------------------------------------------- perguntas
s = prs.slides.add_slide(BLANK)
titulo(s, "Perguntas para o gestor e próximos passos", 11)
txt(s, 0.6, 1.8, 6.0, 0.5, "Perguntas que eu levaria", size=20, color=NAVY, bold=True)
bullets(s, 0.6, 2.4, 6.0, 4.2, [
    "Quantos fornecedores e PDFs por mês hoje?",
    "Para onde o preço vai depois de conferido?",
    "Qual erro de preço já custou caro?",
    "Quanto de variação entre tabelas é normal?",
    "Posso ver os PDFs de 3 a 5 fornecedores diferentes?",
], size=17)
txt(s, 6.9, 1.8, 6.0, 0.5, "Como entrego valor logo", size=20, color=NAVY, bold=True)
bullets(s, 6.9, 2.4, 6.0, 4.2, [
    "Começar pelos fornecedores de maior volume.",
    "Entregar primeiro a conferência assistida (o semáforo), mesmo antes da automação completa.",
    "Medir desde o primeiro mês e mostrar o resultado.",
], size=17)
notas(s, "Fechamento: abrir para perguntas. O código e a planilha estão no link da entrega.")

out = sys.argv[1] if len(sys.argv) > 1 else "saida/apresentacao_case.pptx"
prs.save(out)
print("ok", out)
