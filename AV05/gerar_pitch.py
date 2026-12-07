"""
gerar_pitch.py — Gera 09_pitch_schulz.pptx (AV05 — Pitch Técnico-Comercial).

Uso:
    python gerar_pitch.py "https://youtu.be/SEU_VIDEO"

Sem argumento, a capa sai com um aviso para inserir o link do vídeo.
Requer: python-pptx
"""
import sys
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

PASTA = Path(__file__).resolve().parent
SAIDA = PASTA / "09_pitch_schulz.pptx"
LINK_VIDEO = sys.argv[1] if len(sys.argv) > 1 else None
LINK_GITHUB = "https://github.com/gladsongoulart-ops/schulz-calibracao"
EQUIPE = "Gladson Goulart  ·  Carla Tayna  ·  Marx Braga Camilo"

# ---------------------------------------------------------------------
# Paleta: aço industrial + verde/vermelho de aprovação metrológica
# ---------------------------------------------------------------------
NAVY = RGBColor(0x14, 0x23, 0x3A)
STEEL = RGBColor(0x3D, 0x5A, 0x80)
ICE = RGBColor(0xE9, 0xEF, 0xF6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x1E, 0x29, 0x3B)
MUTED = RGBColor(0x5B, 0x67, 0x7A)
GREEN = RGBColor(0x1F, 0x9D, 0x6B)
RED = RGBColor(0xC8, 0x3E, 0x4D)
AMBER = RGBColor(0xE0, 0x9F, 0x3E)
FONT = "Calibri"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
W, H = prs.slide_width, prs.slide_height


def bg(slide, cor):
    f = slide.background.fill
    f.solid()
    f.fore_color.rgb = cor


def caixa(slide, x, y, w, h, cor, forma=MSO_SHAPE.ROUNDED_RECTANGLE, nome=None):
    s = slide.shapes.add_shape(forma, x, y, w, h)
    s.fill.solid()
    s.fill.fore_color.rgb = cor
    s.line.fill.background()
    s.shadow.inherit = False
    if forma == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.08
    if nome:
        s.name = nome
    return s


def texto(slide, x, y, w, h, linhas, tam=16, cor=INK, negrito=False,
          alinhar=PP_ALIGN.LEFT, ancora=MSO_ANCHOR.TOP, espaco=6, nome=None):
    """linhas: str ou lista de str / (str, dict) com overrides por parágrafo."""
    tb = slide.shapes.add_textbox(x, y, w, h)
    if nome:
        tb.name = nome
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = ancora
    if isinstance(linhas, str):
        linhas = [linhas]
    for i, item in enumerate(linhas):
        t, o = (item, {}) if isinstance(item, str) else item
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = o.get("alinhar", alinhar)
        p.space_after = Pt(o.get("espaco", espaco))
        r = p.add_run()
        r.text = t
        f = r.font
        f.name = FONT
        f.size = Pt(o.get("tam", tam))
        f.bold = o.get("negrito", negrito)
        f.italic = o.get("italico", False)
        f.color.rgb = o.get("cor", cor)
        if o.get("link"):
            r.hyperlink.address = o["link"]
    return tb


def titulo(slide, t, sub=None, escuro=False):
    texto(slide, Inches(0.6), Inches(0.45), Inches(12.1), Inches(0.8), t,
          tam=34, negrito=True, cor=WHITE if escuro else NAVY, nome="Titulo")
    if sub:
        texto(slide, Inches(0.6), Inches(1.2), Inches(12.1), Inches(0.5), sub,
              tam=16, cor=ICE if escuro else MUTED, nome="Subtitulo")


def rodape(slide, n, escuro=False):
    cor = ICE if escuro else MUTED
    texto(slide, Inches(0.6), Inches(7.0), Inches(9), Inches(0.3),
          "Schulz Calibração  ·  Projeto Aplicado I  ·  UniSENAI", tam=10, cor=cor)
    texto(slide, Inches(11.7), Inches(7.0), Inches(1.0), Inches(0.3), f"{n:02d}",
          tam=10, cor=cor, alinhar=PP_ALIGN.RIGHT)


def selo(slide, x, y, rotulo, cor, d=Inches(0.62), tam=18):
    """Círculo numerado — motivo visual repetido no deck."""
    c = caixa(slide, x, y, d, d, cor, forma=MSO_SHAPE.OVAL)
    tf = c.text_frame
    tf.margin_left = tf.margin_right = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = rotulo
    r.font.size = Pt(tam)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = WHITE
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    return c


def notas(slide, t):
    slide.notes_slide.notes_text_frame.text = t


n = 0
# =====================================================================
# 01 — CAPA
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, NAVY)
selo(s, Inches(0.6), Inches(0.7), "✓", GREEN, d=Inches(0.9), tam=30)
texto(s, Inches(0.6), Inches(1.9), Inches(11), Inches(1.0), "Schulz Calibração",
      tam=54, negrito=True, cor=WHITE)
texto(s, Inches(0.6), Inches(2.95), Inches(11), Inches(1.0),
      "Da planilha bruta ao certificado de calibração em segundos, "
      "com rastreabilidade total no SQLite", tam=22, cor=ICE)
texto(s, Inches(0.6), Inches(4.35), Inches(8), Inches(1.6), [
    ("EQUIPE", {"tam": 12, "negrito": True, "cor": GREEN}),
    (EQUIPE, {"tam": 18, "cor": WHITE, "espaco": 14}),
    ("Projeto Aplicado I  ·  UniSENAI  ·  Empresa parceira: Schulz S.A.", {"tam": 14, "cor": ICE}),
    ("Docentes: Prof. MSc. Hugo Menezes Barra e Prof. Rodrigo Losina", {"tam": 14, "cor": ICE}),
])
cx = caixa(s, Inches(0.6), Inches(6.05), Inches(12.1), Inches(0.75), ICE, nome="CaixaVideo")
if LINK_VIDEO:
    texto(s, Inches(0.85), Inches(6.05), Inches(11.6), Inches(0.75), [
        ("▶  Vídeo demonstrativo: " , {"tam": 16, "negrito": True, "cor": NAVY}),
    ], ancora=MSO_ANCHOR.MIDDLE)
    s.shapes[-1].text_frame.paragraphs[0].runs[0].text = "▶  Vídeo demonstrativo:  "
    r = s.shapes[-1].text_frame.paragraphs[0].add_run()
    r.text = LINK_VIDEO
    r.font.size = Pt(16); r.font.name = FONT; r.font.underline = True
    r.hyperlink.address = LINK_VIDEO
else:
    texto(s, Inches(0.85), Inches(6.05), Inches(11.6), Inches(0.75),
          "▶  Vídeo demonstrativo: INSERIR LINK DO YOUTUBE (NÃO LISTADO)",
          tam=16, negrito=True, cor=RED, ancora=MSO_ANCHOR.MIDDLE)
notas(s, "Abertura (Gladson): Somos a equipe Gladson, Carla e Marx. Viemos apresentar "
         "o Schulz Calibração, a solução que transforma a planilha bruta do laboratório "
         "de metrologia em certificado de calibração em segundos, com histórico rastreável.")

# =====================================================================
# 02 — O PROBLEMA
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "O problema: metrologia apoiada em planilhas soltas",
       "Diagnóstico da operação atual do laboratório da Schulz S.A. (AV01)")
cards = [
    ("1", "Planilhas desconexas",
     "Cada ensaio vive em um arquivo isolado. Não há como consultar o histórico de um "
     "dispositivo sem abrir dezenas de planilhas."),
    ("2", "Erro humano na digitação",
     "Tolerâncias com sinal trocado, vírgula e ponto misturados, acentos e espaços "
     "diferentes no mesmo parâmetro."),
    ("3", "Classificação manual",
     "O técnico compara média e tolerância à mão para decidir APROVADO ou REPROVADO, "
     "parâmetro por parâmetro."),
    ("4", "Risco em auditoria",
     "Sem vínculo formal entre ensaio, técnico e equipamento, a rastreabilidade "
     "exigida pela ISO 9001 fica frágil."),
]
cw, gap = Inches(2.85), Inches(0.23)
for i, (num, t, d) in enumerate(cards):
    x = Inches(0.6) + i * (cw + gap)
    caixa(s, x, Inches(2.1), cw, Inches(4.4), ICE, nome=f"Card{num}")
    selo(s, x + Inches(0.3), Inches(2.4), num, RED)
    texto(s, x + Inches(0.3), Inches(3.25), cw - Inches(0.6), Inches(0.8), t,
          tam=20, negrito=True, cor=NAVY)
    texto(s, x + Inches(0.3), Inches(4.15), cw - Inches(0.6), Inches(2.2), d,
          tam=15, cor=INK)
rodape(s, n)
notas(s, "Problema (Carla): hoje o laboratório registra cada calibração numa planilha "
         "isolada. Isso gera quatro dores: dados desconexos, erro humano de digitação, "
         "classificação feita à mão e fragilidade em auditorias ISO 9001.")

# =====================================================================
# 03 — CUSTO DA INEFICIÊNCIA
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "O custo da ineficiência em uma única planilha",
       "Números medidos na planilha real Registro MMC.xlsx — 14 parâmetros de um dispositivo de controle")
stats = [
    ("24", "nomes de parâmetro com acento", "DIÂMETRO × DIAMETRO impedem comparar histórico", AMBER),
    ("6", "tolerâncias negativas", "−0,01 gravado onde a regra pede 0,01", AMBER),
    ("6 / 14", "parâmetros fora da tolerância", "Erros de posição até 10× o limite", RED),
    ("~40 min", "por certificado manual*", "Conferência e cálculo feitos à mão", STEEL),
]
sw = Inches(2.85)
for i, (num, lab, det, cor) in enumerate(stats):
    x = Inches(0.6) + i * (sw + gap)
    texto(s, x, Inches(2.3), sw, Inches(1.2), num, tam=60, negrito=True, cor=cor)
    texto(s, x, Inches(3.55), sw, Inches(0.8), lab, tam=18, negrito=True, cor=NAVY)
    texto(s, x, Inches(4.35), sw, Inches(1.0), det, tam=15, cor=MUTED)
caixa(s, Inches(0.6), Inches(5.55), Inches(12.1), Inches(0.95), ICE)
texto(s, Inches(0.9), Inches(5.55), Inches(11.5), Inches(0.95),
      "Uma única planilha já carrega 30 inconsistências de dados. Multiplicado por centenas "
      "de dispositivos, o retrabalho e o risco de liberar uma peça fora de tolerância crescem junto.",
      tam=15, cor=INK, ancora=MSO_ANCHOR.MIDDLE)
texto(s, Inches(0.6), Inches(6.6), Inches(12), Inches(0.3),
      "* Estimativa da equipe para o processo manual de conferência, cálculo e redação do certificado.",
      tam=10, cor=MUTED)
rodape(s, n)
notas(s, "Custo (Carla): só na planilha real que recebemos encontramos 24 nomes com acento, "
         "6 tolerâncias com sinal trocado e 6 de 14 parâmetros reprovados. Estimamos cerca de "
         "40 minutos por certificado feito à mão.")

# =====================================================================
# 04 — A SOLUÇÃO (FLUXO)
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "A solução: fluxo ponta a ponta automatizado",
       "Um executável Windows que o técnico abre com duplo clique — sem Python, sem IDE, sem terminal")
etapas = [
    ("1", "Planilha bruta", "O técnico escolhe o .xlsx exportado da MMC (Calypso)", STEEL),
    ("2", "Saneamento", "Acentos, vírgulas, placeholders e tolerâncias corrigidos (RN08–RN12)", AMBER),
    ("3", "Banco SQLite", "Técnico, equipamento, certificado e medições com chaves estrangeiras", NAVY),
    ("4", "Certificado", "Certificado em PDF com status APROVADO / REPROVADO, mais .csv", GREEN),
]
ew, eg = Inches(2.6), Inches(0.57)
for i, (num, t, d, cor) in enumerate(etapas):
    x = Inches(0.6) + i * (ew + eg)
    caixa(s, x, Inches(2.4), ew, Inches(3.2), ICE)
    selo(s, x + Inches(0.3), Inches(2.7), num, cor)
    texto(s, x + Inches(0.3), Inches(3.55), ew - Inches(0.6), Inches(0.6), t,
          tam=20, negrito=True, cor=NAVY)
    texto(s, x + Inches(0.3), Inches(4.2), ew - Inches(0.6), Inches(1.3), d, tam=15, cor=INK)
    if i < 3:
        a = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, x + ew + Inches(0.1),
                               Inches(3.75), Inches(0.37), Inches(0.45))
        a.fill.solid(); a.fill.fore_color.rgb = STEEL; a.line.fill.background()
texto(s, Inches(0.6), Inches(5.95), Inches(12.1), Inches(0.6),
      "Tempo total do fluxo, da planilha ao certificado: menos de 5 segundos.",
      tam=20, negrito=True, cor=GREEN)
rodape(s, n)
notas(s, "Solução (Marx): o técnico abre o executável, escolhe a planilha e clica em processar. "
         "O sistema saneia os dados, grava no SQLite e emite o certificado com o status final.")

# =====================================================================
# 05 — PROPOSTA DE VALOR
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "Proposta de valor para cada gestor da Schulz",
       "O mesmo produto resolve dores diferentes de Engenharia, Qualidade e TI")
valores = [
    ("Engenharia", "Decisão objetiva sobre o dispositivo",
     ["Regra determinística de tolerância", "Mostra qual parâmetro reprovou e por quanto",
      "Histórico por equipamento para prever desgaste"], STEEL),
    ("Qualidade", "Evidência pronta para auditoria",
     ["Certificado padronizado em todo ensaio", "Vínculo ensaio × técnico × equipamento",
      "Nenhum status digitado à mão"], GREEN),
    ("TI", "Zero infraestrutura nova",
     ["Executável único, roda em qualquer Windows", "SQLite em arquivo: sem servidor",
      "Código aberto no GitHub, em camadas"], NAVY),
]
vw, vg = Inches(3.85), Inches(0.28)
for i, (area, lema, itens, cor) in enumerate(valores):
    x = Inches(0.6) + i * (vw + vg)
    topo = caixa(s, x, Inches(2.1), vw, Inches(1.25), cor)
    texto(s, x + Inches(0.3), Inches(2.2), vw - Inches(0.6), Inches(1.05), [
        (area, {"tam": 22, "negrito": True, "cor": WHITE, "espaco": 2}),
        (lema, {"tam": 15, "cor": WHITE}),
    ], ancora=MSO_ANCHOR.MIDDLE)
    caixa(s, x, Inches(3.5), vw, Inches(3.0), ICE)
    texto(s, x + Inches(0.3), Inches(3.75), vw - Inches(0.6), Inches(2.6),
          [("✓  " + it, {"espaco": 14}) for it in itens], tam=16, cor=INK)
rodape(s, n)
notas(s, "Valor (Marx): para Engenharia, decisão objetiva; para Qualidade, certificado "
         "padronizado e rastreável; para TI, um executável único sem servidor.")

# =====================================================================
# 06 — ARQUITETURA
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "Arquitetura em camadas, empacotada em um executável",
       "Cada camada conhece só a de baixo: o domínio não sabe de planilha nem de SQL")
camadas = [
    ("Interface", "Tkinter (janela)  ·  modo CLI", "07_gerador_certificado.py", STEEL),
    ("Ingestão e saneamento", "openpyxl  ·  regras RN08–RN12", "07_gerador_certificado.py", AMBER),
    ("Domínio (POO)", "Tecnico · Equipamento · Medicao · Certificado", "04_classes.py", GREEN),
    ("Persistência", "ConexaoSQLite + 4 DAOs  ·  commit/rollback", "04_classes.py", NAVY),
    ("Banco SQLite", "4 tabelas  ·  PRAGMA foreign_keys = ON", "03_banco.sql", INK),
]
lh, lg = Inches(0.78), Inches(0.14)
for i, (nome, det, arq, cor) in enumerate(camadas):
    y = Inches(1.95) + i * (lh + lg)
    caixa(s, Inches(0.6), y, Inches(7.6), lh, cor)
    texto(s, Inches(0.9), y, Inches(3.0), lh, nome, tam=17, negrito=True, cor=WHITE,
          ancora=MSO_ANCHOR.MIDDLE)
    texto(s, Inches(3.8), y, Inches(4.3), lh, [(det, {"tam": 14, "espaco": 0}),
          (arq, {"tam": 11, "italico": True, "cor": ICE})], cor=WHITE, ancora=MSO_ANCHOR.MIDDLE)
caixa(s, Inches(8.55), Inches(1.95), Inches(4.15), Inches(4.48), ICE)
texto(s, Inches(8.85), Inches(2.2), Inches(3.6), Inches(4.1), [
    ("Empacotamento", {"tam": 20, "negrito": True, "cor": NAVY, "espaco": 10}),
    ("PyInstaller --onefile --windowed", {"tam": 14, "negrito": True, "cor": STEEL}),
    ("Gera Schulz_Calibracao.exe (13 MB) com Python, openpyxl e o DDL embutidos.", {"tam": 14, "espaco": 12}),
    ("Banco e certificados ficam ao lado do .exe", {"tam": 14, "negrito": True, "cor": STEEL}),
    ("O histórico persiste entre execuções, pronto para consulta.", {"tam": 14, "espaco": 12}),
    ("Build reproduzível", {"tam": 14, "negrito": True, "cor": STEEL}),
    ("build.bat + evidencia_build.txt no repositório.", {"tam": 14}),
], cor=INK)
rodape(s, n)
notas(s, "Arquitetura (Gladson): cinco camadas. A interface chama a ingestão, que monta objetos "
         "de domínio; os DAOs gravam no SQLite com chaves estrangeiras ativas. Tudo é empacotado "
         "com PyInstaller num único executável.")

# =====================================================================
# 07 — ENGENHARIA: REGRAS
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "Engenharia: higienização e algoritmo determinístico",
       "Regras da AV01 implementadas no código e cobertas por 12 testes automáticos")
regras = [
    ("RN08", "Acentuação", "62P_DIÂMETRO 1 → 62P_DIAMETRO 1"),
    ("RN09", "Placeholders", "---, N/A, 00/00/0000 → vazio"),
    ("RN10", "Vírgula decimal", "6,0787295 → 6.0787295"),
    ("RN11", "Tolerância absoluta", "−0,01 → 0.01"),
    ("RN12", "Data BR → ISO", "26/08/2026 → 2026-08-26"),
]
tbl = s.shapes.add_table(len(regras) + 1, 3, Inches(0.6), Inches(1.95),
                         Inches(6.6), Inches(3.6)).table
tbl.columns[0].width = Inches(1.0)
tbl.columns[1].width = Inches(2.2)
tbl.columns[2].width = Inches(3.4)
for j, h in enumerate(("Regra", "Saneamento", "Exemplo real")):
    c = tbl.cell(0, j); c.fill.solid(); c.fill.fore_color.rgb = NAVY
    c.text = h
    r = c.text_frame.paragraphs[0].runs[0]
    r.font.bold = True; r.font.size = Pt(14); r.font.color.rgb = WHITE; r.font.name = FONT
for i, linha in enumerate(regras, start=1):
    for j, v in enumerate(linha):
        c = tbl.cell(i, j); c.fill.solid(); c.fill.fore_color.rgb = ICE if i % 2 else WHITE
        c.text = v
        r = c.text_frame.paragraphs[0].runs[0]
        r.font.size = Pt(14); r.font.color.rgb = INK; r.font.name = FONT
        r.font.bold = (j == 0)
caixa(s, Inches(7.55), Inches(1.95), Inches(5.15), Inches(4.55), NAVY)
texto(s, Inches(7.85), Inches(2.15), Inches(4.6), Inches(4.2), [
    ("Classe Medicao calcula", {"tam": 18, "negrito": True, "cor": WHITE, "espaco": 6}),
    ("média = (m1 + m2) / 2", {"tam": 15, "cor": ICE, "espaco": 2}),
    ("desvio = desvio padrão amostral (n − 1)", {"tam": 15, "cor": ICE, "espaco": 2}),
    ("erro = média − nominal", {"tam": 15, "cor": ICE, "espaco": 12}),
    ("Regra de aprovação (intervalo fechado)", {"tam": 18, "negrito": True, "cor": WHITE, "espaco": 6}),
    ("nominal − tol− ≤ média ≤ nominal + tol+", {"tam": 15, "cor": ICE, "espaco": 12}),
    ("Classe Certificado consolida", {"tam": 18, "negrito": True, "cor": WHITE, "espaco": 6}),
    ("APROVADO só se todas as medições forem aprovadas; "
     "uma reprovada reprova o dispositivo.", {"tam": 15, "cor": ICE, "espaco": 12}),
    ("Decimal com 6 casas: sem ruído de ponto flutuante.", {"tam": 13, "italico": True, "cor": GREEN}),
])
texto(s, Inches(0.6), Inches(5.75), Inches(6.6), Inches(0.8),
      "Modelo relacional normalizado: tecnico, equipamento, certificado e medicao. "
      "O status nunca é digitado — é sempre derivado das medições.",
      tam=14, cor=MUTED)
rodape(s, n)
notas(s, "Engenharia (Gladson): as regras de saneamento da AV01 viraram funções testadas. "
         "A classe Medicao calcula média, desvio e erro; o Certificado consolida: basta uma "
         "medição reprovada para reprovar o dispositivo.")

# =====================================================================
# 08 — EVIDÊNCIAS: TELAS
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "Evidência: o executável emitindo os dois cenários",
       "Telas reais da interface processando duas planilhas")
img_w = Inches(5.45)
img_h = int(img_w * 560 / 760)
for i, (arq, rot, det, cor) in enumerate([
    ("tela_aprovado.png", "APROVADO", "Planilha de teste com dados inconsistentes: 14 de 14 dentro da tolerância", GREEN),
    ("tela_reprovado.png", "REPROVADO", "Planilha real Registro MMC.xlsx: 6 posições fora da tolerância", RED),
]):
    x = Inches(0.6) + i * (img_w + Inches(1.2))
    pic = s.shapes.add_picture(str(PASTA / "img" / arq), x, Inches(1.95), img_w, img_h)
    pic.line.color.rgb = ICE
    caixa(s, x, Inches(1.95) + img_h + Inches(0.15), Inches(1.7), Inches(0.42), cor)
    texto(s, x, Inches(1.95) + img_h + Inches(0.15), Inches(1.7), Inches(0.42), rot,
          tam=14, negrito=True, cor=WHITE, alinhar=PP_ALIGN.CENTER, ancora=MSO_ANCHOR.MIDDLE)
    texto(s, x + Inches(1.85), Inches(1.95) + img_h + Inches(0.12), img_w - Inches(1.85),
          Inches(0.6), det, tam=13, cor=INK)
rodape(s, n)
notas(s, "Evidências (Marx): à esquerda, a planilha de teste — com vírgulas, acentos e "
         "tolerâncias negativas — sai APROVADO. À direita, a planilha real sai REPROVADO.")

# =====================================================================
# 09 — EVIDÊNCIAS: SQLITE
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "Evidência: consulta relacional no SQLite",
       "JOIN entre certificado, equipamento, técnico e medições após processar as duas planilhas")
cab = ("Certificado", "Medições", "Aprovadas", "Reprovadas", "Status")
dados = [("20261207192432", "14", "14", "0", "APROVADO"),
         ("20261207192435", "14", "8", "6", "REPROVADO")]
tbl = s.shapes.add_table(3, 5, Inches(0.6), Inches(1.95), Inches(7.4), Inches(1.2)).table
for j, w in enumerate((2.2, 1.2, 1.3, 1.4, 1.3)):
    tbl.columns[j].width = Inches(w)
for j, h in enumerate(cab):
    c = tbl.cell(0, j); c.fill.solid(); c.fill.fore_color.rgb = NAVY; c.text = h
    r = c.text_frame.paragraphs[0].runs[0]
    r.font.bold = True; r.font.size = Pt(14); r.font.color.rgb = WHITE; r.font.name = FONT
for i, linha in enumerate(dados, start=1):
    for j, v in enumerate(linha):
        c = tbl.cell(i, j); c.fill.solid(); c.fill.fore_color.rgb = ICE
        c.text = v
        r = c.text_frame.paragraphs[0].runs[0]
        r.font.size = Pt(14); r.font.name = FONT
        r.font.color.rgb = (GREEN if v == "APROVADO" else RED if v == "REPROVADO" else INK)
        r.font.bold = j == 4
texto(s, Inches(0.6), Inches(3.6), Inches(7.4), Inches(0.4),
      "Saneamento comprovado no banco", tam=18, negrito=True, cor=NAVY)
antes_depois = [("Na planilha", "Gravado no SQLite"),
                ("62P_POSIÇÃO 1", "62P_POSICAO 1"),
                ("\"0,0429552\" (texto)", "0.042955"),
                ("Lower Tol = −0,01", "tol_menos = 0.01"),
                ("\"ENTRE CENTROS_REF  \"", "ENTRE CENTROS_REF")]
tbl = s.shapes.add_table(5, 2, Inches(0.6), Inches(4.05), Inches(7.4), Inches(2.3)).table
for i, (a, b) in enumerate(antes_depois):
    for j, v in enumerate((a, b)):
        c = tbl.cell(i, j); c.fill.solid()
        c.fill.fore_color.rgb = STEEL if i == 0 else (ICE if i % 2 else WHITE)
        c.text = v
        r = c.text_frame.paragraphs[0].runs[0]
        r.font.size = Pt(14); r.font.name = FONT; r.font.bold = i == 0
        r.font.color.rgb = WHITE if i == 0 else INK
caixa(s, Inches(8.4), Inches(1.95), Inches(4.3), Inches(4.4), NAVY)
texto(s, Inches(8.7), Inches(2.2), Inches(3.8), Inches(4.0), [
    ("12 / 12", {"tam": 54, "negrito": True, "cor": GREEN, "espaco": 0}),
    ("testes automáticos aprovados", {"tam": 16, "cor": WHITE, "espaco": 18}),
    ("Saneamento, limites de tolerância e consolidação do certificado, "
     "rodando tanto no script quanto no executável.", {"tam": 14, "cor": ICE, "espaco": 18}),
    ("Integridade referencial ativa: medição sem certificado é rejeitada "
     "pela chave estrangeira.", {"tam": 14, "cor": ICE}),
])
rodape(s, n)
notas(s, "Banco (Marx): a consulta JOIN mostra os dois certificados com o histórico preservado. "
         "E o banco comprova o saneamento: o nome sem acento, a vírgula convertida e a "
         "tolerância em valor absoluto.")

# =====================================================================
# 10 — GANHOS E ROI
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, WHITE)
titulo(s, "Ganhos operacionais e ROI estimado",
       "Comparativo antes × depois por certificado emitido")
cd = CategoryChartData()
cd.categories = ["Schulz Calibração", "Processo manual"]
cd.add_series("Minutos por certificado", (1, 40))
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.95),
                        Inches(5.6), Inches(2.6), cd)
ch = gf.chart
ch.has_legend = False
ch.has_title = True
ch.chart_title.text_frame.text = "Minutos por certificado (estimado)"
tr = ch.chart_title.text_frame.paragraphs[0].runs[0]
tr.font.size = Pt(14); tr.font.bold = True; tr.font.color.rgb = NAVY; tr.font.name = FONT
pl = ch.plots[0]
pl.gap_width = 60
pl.has_data_labels = True
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
pl.data_labels.font.size = Pt(14); pl.data_labels.font.bold = True
pl.data_labels.font.color.rgb = INK
ser = pl.series[0]
for idx, cor in enumerate((GREEN, RED)):
    pt = ser.points[idx]
    pt.format.fill.solid(); pt.format.fill.fore_color.rgb = cor
ch.value_axis.visible = False
ch.value_axis.has_major_gridlines = False
ch.category_axis.tick_labels.font.size = Pt(13)
ch.category_axis.tick_labels.font.color.rgb = INK
ch.category_axis.format.line.fill.background()
texto(s, Inches(0.6), Inches(4.65), Inches(5.6), Inches(1.9), [
    ("~65 h/mês liberadas", {"tam": 30, "negrito": True, "cor": GREEN, "espaco": 4}),
    ("Premissa: 100 certificados por mês × 39 min economizados. "
     "Tempo devolvido ao técnico para medir, não para digitar.", {"tam": 14, "cor": MUTED}),
])
cmp = [("Critério", "Antes", "Depois"),
       ("Nomenclatura", "Livre, com acentos", "Padronizada automaticamente"),
       ("Nulos e placeholders", "Quebram a análise", "Tratados como vazio"),
       ("Classificação", "Manual, sujeita a erro", "Determinística e testada"),
       ("Histórico", "Arquivos isolados", "Consulta SQL por equipamento"),
       ("Auditoria", "Rastreio manual", "Ensaio × técnico × equipamento")]
tbl = s.shapes.add_table(len(cmp), 3, Inches(6.6), Inches(1.95), Inches(6.1), Inches(4.4)).table
tbl.columns[0].width = Inches(1.9); tbl.columns[1].width = Inches(1.9); tbl.columns[2].width = Inches(2.3)
for i, linha in enumerate(cmp):
    for j, v in enumerate(linha):
        c = tbl.cell(i, j); c.fill.solid()
        c.fill.fore_color.rgb = NAVY if i == 0 else (ICE if i % 2 else WHITE)
        c.text = v
        r = c.text_frame.paragraphs[0].runs[0]
        r.font.size = Pt(13); r.font.name = FONT
        r.font.bold = i == 0 or j == 0
        r.font.color.rgb = WHITE if i == 0 else (RED if j == 1 else GREEN if j == 2 else INK)
rodape(s, n)
notas(s, "ROI (Carla): de cerca de 40 minutos para menos de um minuto por certificado. "
         "Com 100 certificados por mês, são cerca de 65 horas liberadas. Além do tempo, "
         "eliminamos inconsistências de nomenclatura e ganhamos histórico completo.")

# =====================================================================
# 11 — ROADMAP E ENCERRAMENTO
# =====================================================================
s = prs.slides.add_slide(BLANK); n += 1
bg(s, NAVY)
titulo(s, "Roadmap de evolução para produção", "Próximos passos propostos à Schulz S.A.", escuro=True)
fases = [
    ("1", "Integração ERP/MES", "Ler ordens e cadastros de equipamentos direto do sistema da fábrica, "
     "preenchendo técnico e código automaticamente.", STEEL),
    ("2", "Assinatura digital", "Certificado em PDF assinado, com hash de integridade, "
     "e executável assinado para rodar liberado no Windows.", AMBER),
    ("3", "Dashboard gerencial", "Taxa de aprovação por equipamento, alertas de vencimento "
     "e tendência de desgaste.", GREEN),
]
fw, fg = Inches(3.85), Inches(0.28)
for i, (num, t, d, cor) in enumerate(fases):
    x = Inches(0.6) + i * (fw + fg)
    caixa(s, x, Inches(2.0), fw, Inches(2.75), STEEL if cor != STEEL else RGBColor(0x2A, 0x40, 0x60))
    selo(s, x + Inches(0.3), Inches(2.25), num, cor)
    texto(s, x + Inches(0.3), Inches(3.05), fw - Inches(0.6), Inches(0.5), t,
          tam=20, negrito=True, cor=WHITE)
    texto(s, x + Inches(0.3), Inches(3.6), fw - Inches(0.6), Inches(1.1), d, tam=14, cor=ICE)
texto(s, Inches(0.6), Inches(5.0), Inches(12.1), Inches(1.2), [
    ("Obrigado!", {"tam": 36, "negrito": True, "cor": WHITE, "espaco": 4}),
    (EQUIPE, {"tam": 16, "cor": ICE}),
])
caixa(s, Inches(0.6), Inches(6.2), Inches(12.1), Inches(0.6), ICE)
texto(s, Inches(0.85), Inches(6.2), Inches(11.6), Inches(0.6), [
    ("Código, executável e documentação:  " + LINK_GITHUB, {"tam": 15, "negrito": True, "cor": NAVY, "link": LINK_GITHUB}),
], ancora=MSO_ANCHOR.MIDDLE)
rodape(s, n, escuro=True)
notas(s, "Encerramento (Gladson): o MVP está pronto para uso. Como próximos passos propomos "
         "integração com ERP/MES, assinatura digital e um dashboard gerencial. Obrigado!")

prs.save(SAIDA)
print(SAIDA.name, "—", n, "slides")
