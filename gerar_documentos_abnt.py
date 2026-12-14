# -*- coding: utf-8 -*-
"""
Gera os documentos Word (ABNT) a partir de outputs/resultados.pkl, criado por analise_gee_escore_mobilidade.py:
  outputs/Resultados_GEE_Escore_Mobilidade_ABNT.docx
  outputs/Metodos_Estatisticos_GEE_Escore_Mobilidade_ABNT.docx
Os números do texto saem dos resultados; as frases interpretativas foram redigidas a partir da rodada de 14/12/2026
e devem ser relidas se a base mudar (ex.: conferência das 7 alocações pendentes).
"""
import pickle
import re
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_BREAK
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

AQUI = Path(__file__).resolve().parent
OUT = AQUI / "outputs"
R = pickle.load(open(OUT / "resultados.pkl", "rb"))
T_tempo, T_med, T_var, T_int, T_comp, T_sens = (R[k] for k in ["T_tempo", "T_med", "T_var", "T_int", "T_comp", "T_sens"])
P, DESF, d = R["P"], R["DESFECHOS"], R["d"]
ROT = {y: r for y, r, _, _ in DESF}
UNI = {y: u for y, _, u, _ in DESF}
GRUPOS = ["CON", "PLACEBO", "MERCUR", "BORT"]
PARES = ["MERCUR − BORT", "MERCUR − PLACEBO", "BORT − PLACEBO", "MERCUR − CON", "BORT − CON", "PLACEBO − CON"]
SUBS = ["sub_marcha", "sub_tronco", "sub_ombro", "sub_af"]
VARS = list(P.index)
DOM = {"Marcha": ["vel", "ad", "as_"], "Tronco": ["flex", "ext", "rft"], "Ombro": ["ri", "re", "rro"],
       "Atividade física": ["passos", "sed", "afmv"]}
FONTE = "Fonte: elaborado pelo autor (2026)."
NOME_REPO = "finep-escore-mobilidade-gee"
URL_REPO = f"https://github.com/profrodrigofranca-biomech/{NOME_REPO}"
VERS = dict(zip(R["versoes"].biblioteca, R["versoes"].versao))


# ------------------------------------------------------------------ formatação numérica
def f(x, nd=2):
    s = f"{x:,.{nd}f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return s.replace("-", "−")


def nd_de(y):
    return {"vel": 3, "rft": 2, "rro": 2, "passos": 0, "afmv": 1, "EMF_100": 1}.get(y, 2 if y.startswith("sub") else 1)


def pf(p):
    return "< 0,001" if p < 0.001 else f(p, 3)


def ph(p):
    return "p de Holm < 0,001" if p < 0.001 else f"p de Holm = {f(p, 3)}"


def ptx(p):
    return "p < 0,001" if p < 0.001 else f"p = {f(p, 3)}"


def ic(lo, hi, nd):
    return f"{f(lo, nd)} a {f(hi, nd)}"


def tt(y):
    return T_tempo.set_index("desfecho").loc[y]


def it(y):
    return T_int.set_index("desfecho").loc[y]


def vg(y, g):
    return T_var[(T_var.desfecho == y) & (T_var.grupo == g)].iloc[0]


def cp(y, par, tipo="variação"):
    m = (T_comp.desfecho == y) & (T_comp.par == par) & T_comp.contraste.str.contains(
        {"variação": "variação", "pos": "no pós", "pre": "no pré"}[tipo])
    return T_comp[m].iloc[0]


def md(y, g, t):
    return T_med[(T_med.desfecho == y) & (T_med.grupo == g) & (T_med.tempo == t)].iloc[0]


# ------------------------------------------------------------------ ABNT: documento, parágrafos, tabelas
def novo_documento():
    doc = Document()
    s = doc.sections[0]
    s.page_height, s.page_width = Cm(29.7), Cm(21.0)
    s.top_margin, s.left_margin, s.bottom_margin, s.right_margin = Cm(3), Cm(3), Cm(2), Cm(2)
    s.header_distance = Cm(2)
    st = doc.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(12)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    pfmt = st.paragraph_format
    pfmt.line_spacing = 1.5
    pfmt.first_line_indent = Cm(1.25)
    pfmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pfmt.space_after = Pt(0)
    pfmt.space_before = Pt(0)
    # número de página no canto superior direito
    hp = s.header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hp.paragraph_format.first_line_indent = Cm(0)
    r = hp.add_run()
    for tag, txt in [("begin", None), (None, "PAGE"), ("end", None)]:
        if tag:
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), tag)
        else:
            e = OxmlElement("w:instrText")
            e.set(qn("xml:space"), "preserve")
            e.text = txt
        r._r.append(e)
    r.font.size = Pt(10)
    return doc


def runs_marcados(p, texto, size=None, bold_all=False):
    """**negrito** dentro do texto."""
    partes = re.split(r"(\*\*.+?\*\*)", texto)
    for parte in partes:
        if not parte:
            continue
        if parte.startswith("**"):
            r = p.add_run(parte[2:-2]); r.bold = True
        elif parte.startswith("_") and parte.endswith("_") and len(parte) > 2:
            r = p.add_run(parte[1:-1]); r.italic = True
        else:
            r = p.add_run(parte)
        if bold_all:
            r.bold = True
        if size:
            r.font.size = Pt(size)


def par(doc, texto, indent=True, align="justify", size=None, espaco_depois=0, bold=False):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(1.25) if indent else Cm(0)
    p.alignment = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "center": WD_ALIGN_PARAGRAPH.CENTER,
                   "left": WD_ALIGN_PARAGRAPH.LEFT}[align]
    p.paragraph_format.space_after = Pt(espaco_depois)
    runs_marcados(p, texto, size, bold)
    return p


def titulo(doc, texto, nivel=1):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(texto.upper() if nivel == 1 else texto)
    r.bold = True
    r.font.size = Pt(12)
    return p


def legenda(doc, rotulo, texto):
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(f"{rotulo} – "); r.bold = True; r.font.size = Pt(10)
    r = p.add_run(texto); r.font.size = Pt(10)


def nota_fonte(doc, notas=None):
    for t in ([notas] if isinstance(notas, str) else (notas or [])) + [FONTE]:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        runs_marcados(p, t, 9)
    doc.paragraphs[-1].paragraph_format.space_after = Pt(12)
    doc.paragraphs[-1].paragraph_format.keep_with_next = False


def _borda(el, lado, val="single", sz=8):
    b = OxmlElement(f"w:{lado}")
    b.set(qn("w:val"), val); b.set(qn("w:sz"), str(sz)); b.set(qn("w:space"), "0"); b.set(qn("w:color"), "000000")
    el.append(b)


def tabela(doc, rotulo, titulo_txt, cab, linhas, larguras, notas=None, fs=9, quadro=False, negrito_linhas=()):
    legenda(doc, rotulo, titulo_txt)
    t = doc.add_table(rows=1 + len(linhas), cols=len(cab))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = t._tbl.tblPr
    lay = OxmlElement("w:tblLayout"); lay.set(qn("w:type"), "fixed"); tblPr.append(lay)
    bords = OxmlElement("w:tblBorders")
    if quadro:
        for lado in ["top", "left", "bottom", "right", "insideH", "insideV"]:
            _borda(bords, lado, sz=4)
    else:
        _borda(bords, "top", sz=8); _borda(bords, "bottom", sz=8)
        for lado in ["left", "right", "insideH", "insideV"]:
            _borda(bords, lado, val="nil")
    tblPr.append(bords)
    for j, w in enumerate(larguras):
        for row in t.rows:
            row.cells[j].width = Cm(w)
    grid = t._tbl.tblGrid
    for j, gc in enumerate(grid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(Cm(larguras[j]).twips)))
    # cabeçalho repetido
    trPr = t.rows[0]._tr.get_or_add_trPr()
    h = OxmlElement("w:tblHeader"); h.set(qn("w:val"), "true"); trPr.append(h)
    for i, row in enumerate([cab] + linhas):
        tr = t.rows[i]._tr.get_or_add_trPr()
        cs = OxmlElement("w:cantSplit"); tr.append(cs)
        for j, val in enumerate(row):
            c = t.rows[i].cells[j]
            p = c.paragraphs[0]
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.keep_with_next = True
            runs_marcados(p, str(val), fs, bold_all=(i == 0 or (i - 1) in negrito_linhas))
            if i == 0 and not quadro:
                tcPr = c._tc.get_or_add_tcPr()
                tb = OxmlElement("w:tcBorders"); _borda(tb, "bottom", sz=6); tcPr.append(tb)
    # linhas de bloco (só a 1ª célula preenchida) ocupam a largura toda
    for i, row in enumerate(linhas, start=1):
        if len(row) > 1 and all(str(v) == "" for v in row[1:]):
            c0 = t.rows[i].cells[0]
            c0.merge(t.rows[i].cells[-1])
            for p in c0.paragraphs[1:]:
                p._p.getparent().remove(p._p)
    nota_fonte(doc, notas)
    return t


def figura(doc, rotulo, titulo_txt, arquivo, largura=16, notas=None):
    legenda(doc, rotulo, titulo_txt)
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(OUT / arquivo), width=Cm(largura))
    nota_fonte(doc, notas)


def quebra(doc):
    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)


def capa_titulo(doc, titulo_txt, subtitulo):
    p = par(doc, titulo_txt, indent=False, align="center", bold=True)
    p.paragraph_format.space_after = Pt(6)
    par(doc, subtitulo, indent=False, align="center", size=11, espaco_depois=12)


# ------------------------------------------------------------------ dados derivados para o texto
fl = R["T_fluxo"].set_index(["momento", "etapa"])["n"]
comp = R["T_compos"].set_index("grupo")
desc = R["T_desc"].set_index("composicao")
n37 = int(comp.loc["Total", "Dois momentos"]); n47 = int(comp.loc["Total", "Só pré"]); n7 = int(comp.loc["Total", "Só pós"])
npart = int(comp.loc["Total", "Participantes"]); npre = int(comp.loc["Total", "Obs. pré"]); npos = int(comp.loc["Total", "Obs. pós"])
lim_m1 = [ROT[y] for y in T_tempo.desfecho[T_tempo.corr_limitada]]
lim_m2 = [ROT[y] for y in T_int.desfecho[T_int.corr_limitada]]

NOTA_GEE = ("Nota: GEE com família gaussiana, ligação identidade, correlação de trabalho exchangeable, cluster = participante "
            "e erro-padrão robusto com correção de Mancl e DeRouen. IC 95%: intervalo de confiança de 95%.")


def var_txt(y, r, nd=None):
    nd = nd if nd is not None else nd_de(y)
    return f"{f(r['variacao'], nd)} ({ic(r['ic_inf'], r['ic_sup'], nd)})"


# ================================================================== RESULTADOS
def documento_resultados():
    doc = novo_documento()
    capa_titulo(doc, "ESCORE DE MOBILIDADE FUNCIONAL ANTES E DEPOIS DA INTERVENÇÃO COM ÓRTESES POSTURAIS: "
                     "ANÁLISE POR EQUAÇÕES DE ESTIMAÇÃO GENERALIZADAS",
                "Resultados – ensaio clínico randomizado FINEP (NCT06970470)")

    # ---------------------------------------------------------- 1
    titulo(doc, "1 Amostra e fluxo")
    par(doc, f"Dos 138 participantes da população por intenção de tratar, {npart} tiveram ao menos um momento "
             f"com acelerometria válida e os 12 parâmetros do escore completos, o que resultou em {npre + npos} "
             f"observações ({npre} no pré e {npos} no pós). A acelerometria foi o principal filtro: dos 112 registros "
             f"pré, {fl[('Pré', 'Acelerometria válida (≥4 dias com ≥10 h)')]} cumpriram o critério de pelo menos quatro dias com "
             f"10 h ou mais de uso, enquanto no pós apenas {fl[('Pós', 'Acelerometria válida (≥4 dias com ≥10 h)')]} dos 100 "
             f"registros o fizeram. A partir daí, a exigência de marcha, tronco e ombro completos retirou poucas observações "
             f"no pré (de 88 para {npre}) e um número maior no pós (de 58 para {npos}), sobretudo pela marcha (Tabela 1).")
    linhas = []
    for et in ["Registros de acelerometria", "Acelerometria válida (≥4 dias com ≥10 h)",
               "… e marcha completa (velocidade > 0, apoio duplo e simples)",
               "… e tronco completo (flexor e extensor CON 60°/s)",
               "… e ombro completo (RI e RE, D e E, CON 60°/s)",
               "Escore completo (12 parâmetros) = observações incluídas",
               "[fonte] Sessões de marcha com os 3 parâmetros válidos",
               "[fonte] Avaliações de tronco completas", "[fonte] Avaliações de ombro completas"]:
        rot = et.replace("[fonte] ", "Na base de origem: ")
        rot = rot.replace("… e ", "Com acelerometria válida e ")
        linhas.append([rot, int(fl[("Pré", et)]), int(fl[("Pós", et)])])
    tabela(doc, "Tabela 1", "Fluxo das observações por fonte de dados e momento",
           ["Etapa", "Pré", "Pós"], linhas, [11.5, 2.2, 2.2],
           notas=["Nota: as linhas que começam por \"Com acelerometria válida\" contam cada fonte isoladamente entre as "
                  "observações com acelerometria válida; a linha do escore completo exige as quatro fontes ao mesmo tempo. "
                  "As três últimas linhas trazem o total disponível em cada fonte, sem o critério de acelerometria. "
                  "Velocidade igual a zero foi tratada como ausente. RI e RE: rotadores internos e externos; D e E: direito e esquerdo."],
           negrito_linhas=(5,))
    par(doc, f"Entre os {npart} participantes, {n37} tiveram os dois momentos, {n47} só o pré e {n7} só o pós. "
             f"A distribuição entre os grupos foi desigual quanto à presença dos dois momentos: o grupo CON reuniu "
             f"{int(comp.loc['CON', 'Dois momentos'])} participantes com pré e pós, o PLACEBO {int(comp.loc['PLACEBO', 'Dois momentos'])}, "
             f"o BORT {int(comp.loc['BORT', 'Dois momentos'])} e o MERCUR apenas {int(comp.loc['MERCUR', 'Dois momentos'])}, "
             f"apesar de este último ter {int(comp.loc['MERCUR', 'Participantes'])} participantes na análise (Tabela 2). "
             f"Como o GEE estima a mudança individual a partir de quem tem os dois momentos, os {n37} participantes com pré e pós "
             f"sustentam a estimativa da variação, e os outros {n47 + n7} contribuem com uma única medida, informando sobretudo o nível médio de cada momento.")
    c = R["T_compos"]
    tabela(doc, "Tabela 2", "Composição da amostra analisada por grupo",
           ["Grupo", "Dois momentos", "Só pré", "Só pós", "Participantes", "Obs. pré", "Obs. pós"],
           [[r.grupo] + [int(r[k]) for k in ["Dois momentos", "Só pré", "Só pós", "Participantes", "Obs. pré", "Obs. pós"]]
            for _, r in c.iterrows()], [2.8, 2.3, 1.8, 1.8, 2.5, 2.0, 2.0],
           notas=["Nota: grupo da chave mestre. CON: controle sem órtese; PLACEBO: órtese placebo; MERCUR: órtese postural "
                  "brasileira; BORT: órtese postural alemã. Obs.: observações."], negrito_linhas=(4,))
    dd, sp = desc.loc["Dois momentos"], desc.loc["Só pré"]
    par(doc, f"A Tabela 3 descreve, sem teste inferencial, quem permaneceu nos dois momentos e quem contribuiu com apenas um. "
             f"Os grupos foram parecidos em sexo, idade e índice de massa corporal. Os participantes com os dois momentos, "
             f"porém, partiram de um EMF um pouco mais alto do que os que ficaram só com o pré "
             f"({dd.EMF_100_pre.split(' [')[0].replace('.', ',')} e {sp.EMF_100_pre.split(' [')[0].replace('.', ',')} pontos, respectivamente) e tinham ângulo de Cobb "
             f"ligeiramente maior. Os {n7} que só tiveram o pós eram todas mulheres, com índice de massa corporal e ângulo de Cobb "
             f"mais altos, mas o número é pequeno demais para sustentar qualquer leitura. Essa diferença no EMF de partida, "
             f"ainda que modesta, já indica que as perdas podem não ter sido completamente aleatórias, ponto retomado na seção 7.")
    tabela(doc, "Tabela 3", "Características dos participantes segundo o número de momentos com escore completo",
           ["Característica", "Dois momentos", "Só pré", "Só pós"],
           [["n", *[int(desc.loc[k, "n"]) for k in ["Dois momentos", "Só pré", "Só pós"]]],
            ["Mulheres, n (%)", *[desc.loc[k, "mulheres_n_pct"].replace(".", ",") for k in ["Dois momentos", "Só pré", "Só pós"]]],
            ["Idade (anos)", *[desc.loc[k, "idade_anos"].replace(".", ",") for k in ["Dois momentos", "Só pré", "Só pós"]]],
            ["IMC (kg/m²)", *[desc.loc[k, "imc_kg_m2"].replace(".", ",") for k in ["Dois momentos", "Só pré", "Só pós"]]],
            ["Ângulo de Cobb pré (°)", *[desc.loc[k, "cobb_pre_graus"].replace(".", ",") for k in ["Dois momentos", "Só pré", "Só pós"]]],
            ["EMF pré (0–100)", *[desc.loc[k, "EMF_100_pre"].replace(".", ",") for k in ["Dois momentos", "Só pré", "Só pós"]]]]
           + [[f"Grupo {g}, n", *[int(desc.loc[k, g]) for k in ["Dois momentos", "Só pré", "Só pós"]]] for g in GRUPOS],
           [5.0, 3.7, 3.7, 3.6],
           notas=["Nota: valores em média (desvio-padrão) [n com o dado], exceto quando indicado. Análise apenas descritiva. "
                  "IMC: índice de massa corporal; EMF: Escore de Mobilidade Funcional."])
    pend = R["T_pend"]
    na = pend[pend.na_amostra == "sim"]
    par(doc, f"Dos sete participantes com alocação divergente entre a chave mestre e a planilha de reavaliações "
             f"(id_finep 7, 22, 98, 106, 110, 115 e 143), {len(na)} entraram na análise "
             f"({', '.join(str(i) for i in na.id_finep)}), dois deles com os dois momentos (id_finep 22 e 143). "
             f"Todos foram analisados no grupo da chave mestre, e a pendência segue aberta até a conferência com a equipe de coleta.")

    # ---------------------------------------------------------- 2
    titulo(doc, "2 Parâmetros do escore: efeito do tempo")
    t = T_tempo[T_tempo.familia == "Parâmetro"]
    ri, rro, pas, sed = tt("ri"), tt("rro"), tt("passos"), tt("sed")
    par(doc, f"Na amostra como um todo, dois dos 12 parâmetros mudaram do pré para o pós depois da correção de Holm. "
             f"O torque dos rotadores internos do ombro aumentou {f(ri.variacao, 1)} N·m (IC 95%: {ic(ri.ic_inf, ri.ic_sup, 1)}; "
             f"{ph(ri.p_holm_familia)}), e a razão entre rotadores externos e internos diminuiu "
             f"{f(abs(rro.variacao), 2)} (IC 95%: {ic(rro.ic_inf, rro.ic_sup, 2)}; {ph(rro.p_holm_familia)}). "
             f"As duas mudanças caminham juntas: como o torque dos rotadores externos praticamente não se alterou "
             f"({var_txt('re', tt('re'))} N·m), o ganho nos internos foi suficiente para reduzir a razão.")
    par(doc, f"Na atividade física, os passos por dia caíram {f(abs(pas.variacao), 0)} ({ic(pas.ic_inf, pas.ic_sup, 0)}; {ptx(pas.p)}) "
             f"e o tempo sedentário subiu {f(sed.variacao, 1)} pontos percentuais ({ic(sed.ic_inf, sed.ic_sup, 1)}; {ptx(sed.p)}). "
             f"Ambos perderam a significância depois da correção para os 12 parâmetros ({ph(pas.p_holm_familia)} e "
             f"{pf(sed.p_holm_familia)}), mas apontam na mesma direção e em magnitude parecida, em torno de um quarto do desvio-padrão "
             f"do pré. Marcha e tronco não mostraram mudança, com intervalos que incluem o zero em todos os parâmetros (Tabela 4; Figura 1).")
    linhas = []
    for dom, vs in DOM.items():
        linhas.append([f"**{dom}**", "", "", "", "", "", ""])
        for y in vs:
            r = tt(y); nd = nd_de(y)
            linhas.append([f"{ROT[y]} ({UNI[y]})", f(r.media_pre, nd), f(r.media_pos, nd), var_txt(y, r),
                           pf(r.p), pf(r.p_holm_familia), f(r.ef_padronizado, 2)])
    tabela(doc, "Tabela 4", "Efeito do tempo nos 12 parâmetros do escore (amostra toda)",
           ["Parâmetro", "Pré", "Pós", "Variação (IC 95%)", "p", "p Holm", "Δ/DP"], linhas,
           [4.6, 1.6, 1.6, 3.7, 1.4, 1.5, 1.3], fs=8.5,
           notas=[NOTA_GEE + f" Pré e pós: médias estimadas pelo modelo y ~ tempo ({npart} participantes; {npre + npos} observações). "
                  "p Holm: corrigido para a família dos 12 parâmetros. Δ/DP: variação dividida pelo desvio-padrão do pré. "
                  "Apoio simples = 50 − apoio duplo/2, de modo que os dois parâmetros produzem o mesmo teste. "
                  "AFMV: atividade física moderada a vigorosa."])
    figura(doc, "Figura 1", "Variação pós − pré estimada dos 12 parâmetros na amostra toda, padronizada pelo desvio-padrão do pré",
           "Fig4_parametros_efeito_tempo_padronizado.png", 15.5,
           notas=["Nota: pontos e barras representam a estimativa do GEE (modelo y ~ tempo) e o IC 95%, divididos pelo "
                  "desvio-padrão do pré. À direita, p corrigido por Holm para a família dos 12 parâmetros."])

    # ---------------------------------------------------------- 3
    titulo(doc, "3 Escore e subescores: efeito do tempo")
    e, af, om = tt("EMF_100"), tt("sub_af"), tt("sub_ombro")
    par(doc, f"O EMF, desfecho primário, ficou estável entre os momentos: a média estimada passou de {f(e.media_pre, 1)} "
             f"para {f(e.media_pos, 1)} pontos, uma variação de {var_txt('EMF_100', e)} pontos ({ptx(e.p)}), equivalente a "
             f"{f(e.ef_padronizado, 2)} desvio-padrão do pré. O intervalo de confiança exclui mudanças maiores do que cerca de "
             f"1,3 ponto em qualquer direção, valor pequeno diante do desvio-padrão de {f(e.dp_pre, 1)} pontos do escore no pré.")
    par(doc, f"Entre os subescores, o da atividade física diminuiu {f(abs(af.variacao), 2)} z ({ic(af.ic_inf, af.ic_sup, 2)}; "
             f"{ph(af.p_holm_familia)}), único resultado que resistiu à correção para os quatro domínios. "
             f"O subescore do ombro aumentou {f(om.variacao, 2)} z ({ic(om.ic_inf, om.ic_sup, 2)}; {ptx(om.p)}), "
             f"mas não se manteve após a correção ({ph(om.p_holm_familia)}). Os subescores de marcha e de tronco "
             f"não mudaram (Tabela 5). Na prática, as duas mudanças se compensaram no escore total: a queda da atividade física "
             f"foi contrabalançada, em parte, pelo ganho do ombro, e o EMF permaneceu praticamente no mesmo nível.")
    linhas = []
    for y in ["EMF_100"] + SUBS:
        r = tt(y); nd = nd_de(y)
        linhas.append([ROT[y].replace("Escore de Mobilidade Funcional (0–100)", "EMF (0–100)"), f(r.media_pre, nd), f(r.media_pos, nd),
                       var_txt(y, r), pf(r.p), "—" if y == "EMF_100" else pf(r.p_holm_familia), f(r.ef_padronizado, 2)])
    tabela(doc, "Tabela 5", "Efeito do tempo no Escore de Mobilidade Funcional e nos subescores (amostra toda)",
           ["Desfecho", "Pré", "Pós", "Variação (IC 95%)", "p", "p Holm", "Δ/DP"], linhas,
           [4.4, 1.6, 1.6, 3.9, 1.4, 1.5, 1.3],
           notas=[NOTA_GEE + " EMF em pontos (0–100), desfecho primário, sem correção; subescores em z, com Holm para a família "
                  "dos quatro domínios. Δ/DP: variação dividida pelo desvio-padrão do pré."])

    # ---------------------------------------------------------- 4
    titulo(doc, "4 Efeito da intervenção: interação grupo × tempo")
    ie = it("EMF_100")
    vcon, vpla, vmer, vbor = (vg("EMF_100", g) for g in GRUPOS)
    par(doc, f"O modelo com grupo e tempo não indicou que a mudança do EMF tenha sido diferente entre os grupos "
             f"(Wald χ² = {f(ie.chi2_interacao, 2)}; 3 gl; {ptx(ie.p_interacao)}), e os grupos partiram de níveis semelhantes "
             f"(Wald χ² = {f(ie.chi2_grupo_pre, 2)}; 3 gl; {ptx(ie.p_grupo_pre)}). Dentro de cada grupo, a variação pós − pré foi de "
             f"{var_txt('EMF_100', vcon)} pontos no CON, {var_txt('EMF_100', vpla)} no PLACEBO, {var_txt('EMF_100', vmer)} no MERCUR e "
             f"{var_txt('EMF_100', vbor)} no BORT, sem que nenhum intervalo excluísse o zero (Tabela 6; Figura 2). "
             f"A queda numérica mais acentuada no BORT vem acompanhada do intervalo mais largo, coerente com os oito participantes "
             f"que sustentam a estimativa da mudança nesse grupo.")
    linhas = []
    for g in GRUPOS:
        a, b, v = md("EMF_100", g, "PRE"), md("EMF_100", g, "POS"), vg("EMF_100", g)
        linhas.append([g, f"{f(a.media, 1)} ({ic(a.ic_inf, a.ic_sup, 1)})", f"{f(b.media, 1)} ({ic(b.ic_inf, b.ic_sup, 1)})",
                       var_txt("EMF_100", v), pf(v.p), int(v.n_dois_momentos)])
    tabela(doc, "Tabela 6", "Médias estimadas do Escore de Mobilidade Funcional (0–100) por grupo e momento e variação pós − pré",
           ["Grupo", "Pré (IC 95%)", "Pós (IC 95%)", "Variação (IC 95%)", "p", "n pré e pós"], linhas,
           [2.3, 3.4, 3.4, 3.6, 1.4, 1.9],
           notas=[NOTA_GEE + f" Modelo y ~ grupo × tempo (CON e pré como referência). Interação grupo × tempo: "
                  f"Wald χ² = {f(ie.chi2_interacao, 2)}, 3 gl, {ptx(ie.p_interacao)}. "
                  "n pré e pós: participantes do grupo com os dois momentos."])
    figura(doc, "Figura 2", "Médias estimadas pelo GEE do Escore de Mobilidade Funcional no pré e no pós, por grupo",
           "Fig1_EMF100_medias_estimadas_GEE.png", 14.5,
           notas=["Nota: médias estimadas pelo modelo y ~ grupo × tempo e IC 95%. A linha tracejada marca 50 pontos, a média "
                  "de referência da escala. Os pontos foram deslocados horizontalmente para não se sobreporem."])
    im, ivel = it("sub_marcha"), it("vel")
    par(doc, f"Nos subescores e nos parâmetros, nenhuma interação grupo × tempo resistiu à correção de Holm (Tabela 7). "
             f"Os sinais mais próximos de uma diferença entre grupos apareceram na marcha: a interação foi nominal para a velocidade "
             f"({ptx(ivel.p_interacao)}; {ph(ivel.p_interacao_holm_familia)}) e limítrofe para o subescore de marcha "
             f"({ptx(im.p_interacao)}; {ph(im.p_interacao_holm_familia)}). No subescore de marcha, as variações foram "
             f"negativas no PLACEBO ({var_txt('sub_marcha', vg('sub_marcha', 'PLACEBO'))} z) e no BORT "
             f"({var_txt('sub_marcha', vg('sub_marcha', 'BORT'))} z) e levemente positivas no CON "
             f"({var_txt('sub_marcha', vg('sub_marcha', 'CON'))} z). Já a queda da atividade física foi parecida entre os grupos "
             f"(interação {ptx(it('sub_af').p_interacao)}), o que sugere um efeito do tempo, e não do dispositivo (Figura 3). "
             f"O equilíbrio de partida foi adequado: só a razão flexor/extensor do tronco teve diferença nominal entre os grupos no pré "
             f"({ptx(it('rft').p_grupo_pre)}), que desapareceu com a correção.")
    linhas = []
    for y in ["EMF_100"] + SUBS + VARS:
        r = it(y)
        linhas.append([ROT[y].replace("Escore de Mobilidade Funcional (0–100)", "EMF (0–100)"),
                       f(r.chi2_interacao, 2), pf(r.p_interacao), "—" if y == "EMF_100" else pf(r.p_interacao_holm_familia),
                       f(r.chi2_grupo_pre, 2), pf(r.p_grupo_pre), f(r.corr_trabalho, 2)])
    tabela(doc, "Tabela 7", "Testes de Wald da interação grupo × tempo e do efeito de grupo no pré",
           ["Desfecho", "χ² interação", "p", "p Holm", "χ² grupo no pré", "p", "Correl."], linhas,
           [5.6, 1.8, 1.5, 1.5, 2.2, 1.5, 1.1], fs=8.5, negrito_linhas=(0,),
           notas=[NOTA_GEE + " Ambos os testes com 3 graus de liberdade. p Holm: família dos quatro subescores ou dos 12 "
                  "parâmetros; o EMF não foi corrigido. Correl.: correlação de trabalho exchangeable estimada; 0,99 indica que o estimador "
                  "passou de 1 e foi limitado."])
    figura(doc, "Figura 3", "Variação pós − pré estimada dos quatro subescores por grupo",
           "Fig2_variacao_subescores_por_grupo.png", 16,
           notas=["Nota: estimativas do modelo y ~ grupo × tempo (contraste linear pós − pré dentro de cada grupo), em z, com IC 95%. "
                  "Valores positivos indicam melhora funcional, pois o sentido dos z foi ajustado na construção do escore."])

    # ---------------------------------------------------------- 5
    titulo(doc, "5 Comparação entre os dispositivos: escore e subescores")
    mb = cp("EMF_100", "MERCUR − BORT")
    par(doc, f"Por exigência do ensaio, a variação pós − pré foi comparada entre os seis pares de grupos. No EMF, nenhuma "
             f"diferença foi detectada: a comparação direta entre as duas órteses posturais (MERCUR − BORT) foi de "
             f"{f(mb.diferenca, 1)} ponto (IC 95%: {ic(mb.ic_inf, mb.ic_sup, 1)}; {ph(mb.p_holm_6pares)}), e todos os "
             f"p de Holm foram iguais a 1 (Tabela 8; Figura 4). As médias do pós também não diferiram entre os pares, assim como as do pré, "
             f"o que confirma que os grupos partiram e chegaram a níveis próximos (Tabela 9). Os intervalos, no entanto, são largos: "
             f"diferenças de até 3 a 5 pontos entre dispositivos, isto é, de meio desvio-padrão do escore, não podem ser descartadas.")
    bm, bo, pm = cp("sub_marcha", "BORT − CON"), cp("sub_ombro", "BORT − CON"), cp("sub_marcha", "PLACEBO − CON")
    par(doc, f"Nos subescores, três comparações tiveram p nominal abaixo de 0,05, nenhuma após a correção para os seis pares. "
             f"No domínio da marcha, a variação foi menor no BORT ({f(bm.diferenca, 2)} z; {ic(bm.ic_inf, bm.ic_sup, 2)}; "
             f"{ph(bm.p_holm_6pares)}) e no PLACEBO ({f(pm.diferenca, 2)} z; {ic(pm.ic_inf, pm.ic_sup, 2)}; "
             f"{ph(pm.p_holm_6pares)}) do que no CON. No ombro, ocorreu o inverso, com ganho maior no BORT do que no CON "
             f"({f(bo.diferenca, 2)} z; {ic(bo.ic_inf, bo.ic_sup, 2)}; {ph(bo.p_holm_6pares)}). Esses sinais têm direções "
             f"opostas e se anulam no escore total, e por isso devem ser lidos como hipóteses para análises futuras, e não como efeito do dispositivo.")
    linhas = []
    for y in ["EMF_100"] + SUBS:
        nd = 1 if y == "EMF_100" else 2
        linhas.append([f"**{ROT[y].replace('Escore de Mobilidade Funcional (0–100)', 'EMF (0–100), pontos').replace('Subescore', 'Subescore') + ('' if y == 'EMF_100' else ', z')}**", "", "", ""])
        for pr in PARES:
            r = cp(y, pr)
            linhas.append([pr.replace(" − ", " vs. "), f"{f(r.diferenca, nd)} ({ic(r.ic_inf, r.ic_sup, nd)})", pf(r.p), pf(r.p_holm_6pares)])
    tabela(doc, "Tabela 8", "Diferença da variação pós − pré entre os pares de grupos no escore e nos subescores",
           ["Comparação", "Diferença (IC 95%)", "p", "p Holm"], linhas, [6.0, 5.0, 2.4, 2.6], fs=8.5,
           notas=[NOTA_GEE + " Diferença das diferenças: (pós − pré no primeiro grupo) − (pós − pré no segundo). "
                  "p Holm: correção para as seis comparações de cada desfecho."])
    figura(doc, "Figura 4", "Diferença da variação pós − pré do Escore de Mobilidade Funcional entre os seis pares de grupos",
           "Fig3_EMF100_comparacao_dispositivos.png", 16,
           notas=["Nota: estimativas do modelo y ~ grupo × tempo (contraste linear da diferença das diferenças) com IC 95%. "
                  "À direita, diferença (IC 95%) e p corrigido por Holm para as seis comparações."])
    linhas = []
    for pr in PARES:
        a, b = cp("EMF_100", pr, "pre"), cp("EMF_100", pr, "pos")
        linhas.append([pr.replace(" − ", " vs. "), f"{f(a.diferenca, 1)} ({ic(a.ic_inf, a.ic_sup, 1)})", pf(a.p_holm_6pares),
                       f"{f(b.diferenca, 1)} ({ic(b.ic_inf, b.ic_sup, 1)})", pf(b.p_holm_6pares)])
    tabela(doc, "Tabela 9", "Diferença entre os pares de grupos nas médias estimadas do Escore de Mobilidade Funcional no pré e no pós",
           ["Comparação", "Pré: diferença (IC 95%)", "p Holm", "Pós: diferença (IC 95%)", "p Holm"], linhas,
           [4.2, 3.9, 1.6, 3.9, 1.6], fs=8.5,
           notas=[NOTA_GEE + " Diferenças em pontos (0–100). As comparações nas médias do pós e do pré dos subescores e dos "
                  "parâmetros estão na aba comparacao_dispositivos da planilha de resultados."])

    # ---------------------------------------------------------- 6
    titulo(doc, "6 Parâmetros do escore: variação por grupo, interação e comparação entre dispositivos")
    vp = cp("vel", "PLACEBO − CON")
    par(doc, f"Na análise de cada parâmetro, apenas uma comparação entre pares resistiu à correção de Holm: a velocidade da marcha "
             f"caiu mais no PLACEBO do que no CON ({f(vp.diferenca, 3)} m/s; IC 95%: {ic(vp.ic_inf, vp.ic_sup, 3)}; "
             f"{ph(vp.p_holm_6pares)}). O resultado se explica pela queda de "
             f"{f(abs(vg('vel', 'PLACEBO').variacao), 3)} m/s no PLACEBO ({ic(vg('vel', 'PLACEBO').ic_inf, vg('vel', 'PLACEBO').ic_sup, 3)}), "
             f"enquanto o CON se manteve estável ({var_txt('vel', vg('vel', 'CON'))} m/s). Como envolve o grupo placebo e o controle, "
             f"e não as órteses posturais, e como a interação da velocidade não se manteve após a correção para os 12 parâmetros, "
             f"o achado não sustenta um efeito dos dispositivos e pode refletir a variabilidade de um grupo com nove participantes pareados.")
    ab, ex = cp("ad", "BORT − CON"), cp("ext", "BORT − CON")
    par(doc, f"As demais diferenças nominais concentraram-se no contraste entre BORT e CON. No BORT, o apoio duplo aumentou "
             f"{f(vg('ad', 'BORT').variacao, 1)} pontos percentuais, contra uma redução de {f(abs(vg('ad', 'CON').variacao), 1)} no CON "
             f"(diferença de {f(ab.diferenca, 1)}; {ic(ab.ic_inf, ab.ic_sup, 1)}; {ph(ab.p_holm_6pares)}), com espelho idêntico no "
             f"apoio simples. O torque extensor do tronco subiu {f(vg('ext', 'BORT').variacao, 1)} N·m no BORT e caiu "
             f"{f(abs(vg('ext', 'CON').variacao), 1)} N·m no CON (diferença de {f(ex.diferenca, 1)} N·m; {ic(ex.ic_inf, ex.ic_sup, 1)}; "
             f"{ph(ex.p_holm_6pares)}). No ombro, o ganho dos rotadores internos foi mais nítido no BORT "
             f"({var_txt('ri', vg('ri', 'BORT'))} N·m) e no CON ({var_txt('ri', vg('ri', 'CON'))} N·m). Na atividade física, as variações "
             f"foram semelhantes entre os grupos, com interações distantes da significância. As Tabelas 10 a 13 reúnem, por domínio, "
             f"a variação em cada grupo, o teste da interação e as seis comparações entre pares; as Figuras 5 e 6 mostram os mesmos resultados.")
    for k, (dom, vs) in enumerate(DOM.items()):
        linhas = [["**Variação pós − pré por grupo: estimativa (IC 95%); p**", "", "", ""]]
        for g in GRUPOS:
            linhas.append([g] + [f"{var_txt(y, vg(y, g))}; {pf(vg(y, g).p)}" for y in vs])
        linhas.append(["**Interação grupo × tempo**", "", "", ""])
        linhas.append(["Wald χ² (3 gl); p; p Holm"] + [f"{f(it(y).chi2_interacao, 2)}; {pf(it(y).p_interacao)}; {pf(it(y).p_interacao_holm_familia)}" for y in vs])
        linhas.append(["**Diferença da variação entre pares: estimativa (IC 95%); p Holm**", "", "", ""])
        for pr in PARES:
            cel = []
            for y in vs:
                r = cp(y, pr); nd = nd_de(y)
                cel.append(f"{f(r.diferenca, nd)} ({ic(r.ic_inf, r.ic_sup, nd)}); {pf(r.p_holm_6pares)}")
            linhas.append([pr.replace(" − ", " vs. ")] + cel)
        tabela(doc, f"Tabela {10 + k}", f"Domínio {dom.lower()}: variação pós − pré por grupo, interação grupo × tempo e "
                                         f"comparação entre os pares de grupos",
               ["", *[f"{ROT[y]} ({UNI[y]})" for y in vs]], linhas, [2.8, 4.4, 4.4, 4.4], fs=7.5,
               notas=[NOTA_GEE + " Valores em estimativa (IC 95%) na unidade do parâmetro. Holm da interação: família dos 12 "
                      "parâmetros; Holm dos pares: seis comparações do parâmetro."])
    figura(doc, "Figura 5", "Variação pós − pré estimada de cada parâmetro do escore, por grupo",
           "Fig5_parametros_variacao_por_grupo.png", 16,
           notas=["Nota: estimativas do modelo y ~ grupo × tempo com IC 95%, na unidade original de cada parâmetro. "
                  "Em apoio duplo e tempo sedentário, valores negativos indicam melhora."])
    figura(doc, "Figura 6", "Diferença da variação pós − pré entre os seis pares de grupos nos 12 parâmetros, padronizada pelo desvio-padrão do pré",
           "Fig6_parametros_comparacao_dispositivos.png", 15.5,
           notas=["Nota: diferença das diferenças dividida pelo desvio-padrão do pré, com IC 95%. * p < 0,05 após a correção "
                  "de Holm para as seis comparações do parâmetro."])

    # ---------------------------------------------------------- 7
    titulo(doc, "7 Análises de sensibilidade")
    s = T_sens.set_index(T_sens.index)
    a, b_, c_ = T_sens.iloc[1], T_sens.iloc[2], T_sens.iloc[3]
    par(doc, f"A conclusão sobre o EMF se manteve nas três análises de sensibilidade: em nenhuma delas houve efeito do tempo, "
             f"interação grupo × tempo ou diferença entre os pares de grupos após a correção de Holm (Tabela 14). "
             f"Retirar a correção de Mancl e DeRouen apenas estreitou um pouco os intervalos, sem mudar as estimativas, "
             f"e trocar a AFMV do total do período pela média diária praticamente não alterou os resultados "
             f"(variação de {f(c_.variacao_amostra, 2)} pontos; {ptx(c_.p_tempo)}).")
    par(doc, f"A correlação de trabalho independence, por outro lado, inverteu o sinal da variação na amostra toda "
             f"(de {f(T_sens.iloc[0].variacao_amostra, 2)} para {f(a.variacao_amostra, 2)} pontos) e alargou o intervalo. "
             f"A inversão tem explicação nos próprios dados. Sob independência, o GEE compara a média de todas as observações do pós "
             f"com a de todas as do pré, e quem ficou só com o pré tinha EMF de partida menor do que quem teve os dois momentos "
             f"(Tabela 3); assim, o pós passa a representar um subgrupo que já começou melhor. Com a estrutura exchangeable e correlação "
             f"alta entre os momentos, a estimativa se apoia na mudança dentro de cada participante e fica menos exposta a esse desequilíbrio. "
             f"A divergência entre as duas especificações é, portanto, um indício de que as perdas não foram completamente aleatórias.")
    linhas = []
    for _, r in T_sens.iterrows():
        linhas.append([r.cenario.replace("Principal: exchangeable, sanduíche com Mancl-DeRouen", "Principal (exchangeable, Mancl e DeRouen)"),
                       f"{f(r.variacao_amostra, 2)} ({ic(r.ic_inf, r.ic_sup, 2)})", pf(r.p_tempo),
                       f"{f(r.chi2_interacao, 2)}; {pf(r.p_interacao)}", pf(r.menor_p_holm_pares)])
    tabela(doc, "Tabela 14", "Análises de sensibilidade do Escore de Mobilidade Funcional (0–100)",
           ["Especificação", "Variação na amostra (IC 95%)", "p tempo", "Interação: χ²; p", "Menor p Holm entre pares"], linhas,
           [5.0, 3.8, 1.7, 2.8, 2.7], fs=8.5,
           notas=["Nota: todas as especificações usam GEE gaussiano com ligação identidade e cluster = participante. (a) correlação de "
                  "trabalho independence; (b) erro-padrão sanduíche sem a correção de Mancl e DeRouen; (c) escore recalculado com a "
                  "AFMV em min/dia (afmv_total_min ÷ dias_registrados), padronizada pelo pré dos incluídos. As variações por grupo "
                  "em cada especificação estão na aba sensibilidade da planilha."])
    par(doc, f"Uma limitação técnica da especificação principal também deve ser registrada. Como {n47 + n7} dos {npart} clusters têm uma "
             f"única observação, o estimador de momentos da correlação exchangeable ultrapassou 1 em alguns desfechos, valor "
             f"inadmissível; nesses casos a correlação foi limitada a 0,99 ({len(lim_m1)} desfechos no modelo do tempo e "
             f"{len(lim_m2)} no modelo grupo × tempo, entre eles o EMF). A estimativa pontual pouco se alterou e o erro-padrão robusto "
             f"continua válido com uma matriz de trabalho mal especificada, mas a especificação independence, apresentada acima, "
             f"serve de contraponto a essa escolha.")
    par(doc, f"Por fim, todo o modelo repousa no pressuposto de que as perdas foram completamente aleatórias (MCAR). "
             f"Elas se concentraram no pós ({n47} participantes só com o pré), em parte pelo critério de acelerometria válida, "
             f"que reteve 58 dos 100 registros pós, e foram desiguais entre os grupos, com apenas {int(comp.loc['MERCUR', 'Dois momentos'])} "
             f"participantes pareados no MERCUR. Somam-se a isso as sete alocações pendentes. Os resultados devem ser lidos com esse conjunto de restrições em mente.")

    # ---------------------------------------------------------- 8
    titulo(doc, "8 Síntese")
    titulo(doc, "8.1 Efeito do tempo (mudança do pré para o pós na amostra toda)", 2)
    par(doc, f"O EMF não mudou ao longo das 16 semanas ({var_txt('EMF_100', e)} pontos; {ptx(e.p)}). Por trás dessa estabilidade, "
             f"dois domínios se moveram em direções opostas: a atividade física piorou (subescore {f(af.variacao, 2)} z; p de Holm = "
             f"{pf(af.p_holm_familia)}), com menos passos e mais tempo sedentário, enquanto o ombro melhorou, com aumento do torque dos "
             f"rotadores internos ({ph(ri.p_holm_familia)}) e redução da razão RE/RI ({ph(rro.p_holm_familia)}). "
             f"Como essas mudanças foram semelhantes entre os grupos, inclusive no controle sem órtese, é mais provável que reflitam "
             f"fatores comuns a todos os participantes, como a sazonalidade, a familiarização com o dinamômetro na segunda avaliação ou o "
             f"próprio acompanhamento do ensaio, do que um efeito das órteses.")
    titulo(doc, "8.2 Efeito do dispositivo (diferença entre os grupos)", 2)
    par(doc, f"Não houve evidência de que as órteses tenham alterado o EMF de forma diferente do placebo ou do controle: a interação "
             f"grupo × tempo não foi significativa ({ptx(ie.p_interacao)}) e nenhuma das seis comparações entre pares se aproximou "
             f"da significância. Entre as duas órteses posturais, a diferença foi de {f(mb.diferenca, 1)} ponto "
             f"({ic(mb.ic_inf, mb.ic_sup, 1)}). Nos 16 desfechos secundários, só a velocidade da marcha diferiu entre um par após "
             f"a correção para os seis pares, com maior queda no PLACEBO do que no CON, comparação que não envolve as órteses posturais. "
             f"Os sinais nominais a favor do BORT no ombro e no extensor do tronco, e contra ele no apoio duplo e no subescore de marcha, "
             f"não resistiram às correções e têm direções que se anulam no escore total.")
    par(doc, f"Com 7 a 13 participantes pareados por grupo, o poder para detectar diferenças entre dispositivos é baixo, e a ausência "
             f"de significância não deve ser tomada como equivalência. Os intervalos de confiança ainda admitem diferenças de alguns "
             f"pontos no EMF entre os grupos. A análise deve ser repetida quando as sete alocações pendentes forem conferidas e, se possível, "
             f"com mais dados pós válidos, que são hoje a principal restrição do ensaio para este desfecho.")
    doc.save(OUT / "Resultados_GEE_Escore_Mobilidade_ABNT.docx")


# ================================================================== MÉTODOS
REFS = [
    "COHEN, J. **Statistical power analysis for the behavioral sciences**. 2. ed. Hillsdale: Lawrence Erlbaum Associates, 1988.",
    f"FRANÇA, R. A. **{NOME_REPO}**: análise por equações de estimação generalizadas do Escore de Mobilidade Funcional "
    f"no ensaio clínico FINEP (NCT06970470). [S. l.]: GitHub, 2026. Disponível em: {URL_REPO}. Acesso em: 14 dez. 2026.",
    "FRANÇA, R. A.; PRINTES, C. B.; BRAUNER, F. de O.; MAISONNAVE, I. G. W.; BAPTISTA, R. R. Development and characterization of a "
    "composite functional mobility score in hyperkyphotic older adults: integrating gait, isokinetic trunk and shoulder strength, and "
    "physical activity level. **Journal of Bodywork and Movement Therapies**, v. 49, p. 82-86, jun. 2027. "
    "DOI: https://doi.org/10.1016/j.jbmt.2026.11.035.",
    "FREEDSON, P. S.; MELANSON, E.; SIRARD, J. Calibration of the Computer Science and Applications, Inc. accelerometer. "
    "**Medicine and Science in Sports and Exercise**, v. 30, n. 5, p. 777-781, 1998. DOI: https://doi.org/10.1097/00005768-199805000-00021.",
    "HOLM, S. A simple sequentially rejective multiple test procedure. **Scandinavian Journal of Statistics**, v. 6, n. 2, p. 65-70, 1979.",
    "LIANG, K.-Y.; ZEGER, S. L. Longitudinal data analysis using generalized linear models. **Biometrika**, v. 73, n. 1, p. 13-22, 1986. "
    "DOI: https://doi.org/10.1093/biomet/73.1.13.",
    "MANCL, L. A.; DEROUEN, T. A. A covariance estimator for GEE with improved small-sample properties. **Biometrics**, v. 57, n. 1, "
    "p. 126-134, 2001. DOI: https://doi.org/10.1111/j.0006-341X.2001.00126.x.",
    "SEABOLD, S.; PERKTOLD, J. Statsmodels: econometric and statistical modeling with Python. In: PYTHON IN SCIENCE CONFERENCE, 9., "
    "2010, Austin. **Proceedings** [...]. Austin: SciPy, 2010. p. 92-96. DOI: https://doi.org/10.25080/Majora-92bf1922-011.",
    "VIRTANEN, P. et al. SciPy 1.0: fundamental algorithms for scientific computing in Python. **Nature Methods**, v. 17, n. 3, "
    "p. 261-272, 2020. DOI: https://doi.org/10.1038/s41592-019-0686-2.",
    "ZEGER, S. L.; LIANG, K.-Y. Longitudinal data analysis for discrete and continuous outcomes. **Biometrics**, v. 42, n. 1, "
    "p. 121-130, 1986. DOI: https://doi.org/10.2307/2531248.",
]


def documento_metodos():
    doc = novo_documento()
    capa_titulo(doc, "MÉTODOS ESTATÍSTICOS: ESCORE DE MOBILIDADE FUNCIONAL ANALISADO POR EQUAÇÕES DE ESTIMAÇÃO GENERALIZADAS",
                "Ensaio clínico randomizado FINEP (NCT06970470)")
    titulo(doc, "1 Delineamento e fontes de dados")
    par(doc, "Trata-se de um ensaio clínico randomizado com quatro grupos e 16 semanas de intervenção em idosos com hipercifose "
             "torácica: controle sem órtese (CON), órtese placebo (PLACEBO), órtese postural brasileira (MERCUR) e órtese postural "
             "alemã (BORT). O desfecho analisado foi o Escore de Mobilidade Funcional (EMF), proposto e caracterizado por França et al. "
             "(2027), avaliado antes (pré) e depois (pós) da intervenção.")
    par(doc, "Os dados vieram de duas planilhas anonimizadas, ligadas pelo código do participante (id_finep). A marcha e o "
             "dinamômetro isocinético foram extraídos da FINEP_Base_ITT_Cobb.xlsx, nas abas tapete_sessoes (baropodometria), "
             "cybex_tronco_time e cybex_ombro_time; dessa mesma planilha saíram as características demográficas (aba largo_ITT) e o "
             "ângulo de Cobb (aba cobb). A atividade física veio da Acelerometria_ActiGraph_pre_pos.xlsx (abas pre_intervencao e "
             "pos_intervencao), obtida com o ActiGraph GT3X em épocas de 60 s e classificada pelos pontos de corte de Freedson, "
             "Melanson e Sirard (1998). As planilhas que contêm nomes não foram utilizadas. O grupo de cada participante foi o da chave "
             "mestre; em sete participantes (id_finep 7, 22, 98, 106, 110, 115 e 143), a alocação diverge da planilha de reavaliações, "
             "e essa pendência foi mantida em aberto, com a análise no grupo da chave mestre.")
    titulo(doc, "2 Critério de inclusão por momento")
    par(doc, "A unidade de análise foi a observação, isto é, cada combinação de participante e momento. Uma observação foi incluída "
             "quando, naquele momento, a acelerometria era válida (pelo menos quatro dias com 10 h ou mais de uso) e os 12 parâmetros "
             "do escore estavam completos. A presença dos dois momentos não foi exigida, já que o GEE aproveita todas as observações "
             f"disponíveis. A amostra final reuniu {npart} participantes e {npre + npos} observações ({npre} no pré e {npos} no pós): "
             f"{n37} com os dois momentos, {n47} só com o pré e {n7} só com o pós. Por grupo, foram 26 participantes no CON, 19 no "
             "PLACEBO, 25 no MERCUR e 21 no BORT, dos quais 13, 9, 7 e 8, respectivamente, com os dois momentos. Velocidade da marcha "
             "igual a zero foi tratada como registro inválido.")
    titulo(doc, "3 Parâmetros do escore")
    par(doc, "Os 12 parâmetros e os quatro domínios foram os mesmos de França et al. (2027). O Quadro 1 apresenta cada parâmetro, "
             "a coluna de origem e o sentido adotado na padronização.")
    sentido = {"direto": "z", "inverso": "−z", "equilibrio": "−|z|"}
    linhas = [[r.dominio, r.rotulo, r.unidade, r.origem, sentido[r.transf]] for _, r in P.iterrows()]
    tabela(doc, "Quadro 1", "Parâmetros do Escore de Mobilidade Funcional, colunas de origem e sentido na padronização",
           ["Domínio", "Parâmetro", "Unidade", "Origem (planilha: coluna)", "Sentido"], linhas,
           [2.3, 3.6, 1.8, 6.6, 1.7], fs=8, quadro=True,
           notas=["Nota: DS e SS: tempos de apoio duplo e simples (média dos dois pés). Tronco e ombro em contração concêntrica a 60°/s; "
                  "ombro pela média dos lados direito e esquerdo. As razões foram calculadas a partir dos torques, sem a coluna Ratio do "
                  "dinamômetro, que está em percentual. AFMV: atividade física moderada a vigorosa. Como o apoio simples equivale a "
                  "50 − apoio duplo/2, os dois parâmetros são redundantes do ponto de vista estatístico."])
    titulo(doc, "4 Construção do escore")
    par(doc, "Cada parâmetro foi transformado em escore z, calculado como z = (valor − média de referência) / desvio-padrão de "
             f"referência, com desvio-padrão amostral (ddof = 1). A referência foi a média e o desvio-padrão do pré dos participantes "
             f"incluídos ({npre} observações), aplicados também ao pós. Padronizar cada momento pela sua própria média faria a média de "
             "cada momento ser zero por construção e apagaria a mudança que se pretende medir. O sinal foi invertido (z × −1) no apoio "
             "duplo e no tempo sedentário, em que valores menores indicam melhor desempenho, e as duas razões foram tratadas como "
             "índices de equilíbrio, com o valor −|z|, de modo que qualquer afastamento da média de referência, para cima ou para baixo, "
             "reduz o escore.")
    par(doc, "O subescore de cada domínio foi a média dos seus três z, e o escore total na escala z (EMF_z) foi a média dos quatro "
             "subescores, com peso de 25% para cada domínio. Para facilitar a leitura, o escore foi convertido para a escala de 0 a 100 "
             "por EMF_100 = 50 + 10 × EMF_z, limitado entre 0 e 100, em que 50 corresponde à média de referência e 10 pontos a um "
             "desvio-padrão.")
    conf = R["T_conf"].set_index("parametro")
    par(doc, f"Antes da análise, os mínimos e máximos da linha de base foram comparados com a Tabela 1 de França et al. (2027), usando "
             f"todas as avaliações pré com os 12 parâmetros completos, sem o critério de acelerometria (n = {int(conf.n_base.iloc[0])}). "
             "Os extremos de força do tronco (flexor máximo de 385 N·m; extensor de 3 a 320 N·m), da razão flexor/extensor, do máximo dos "
             "rotadores internos (52,5 N·m) e externos (31,5 N·m), da razão RE/RI, dos passos por dia, da AFMV e do máximo do tempo "
             "sedentário foram reproduzidos. Os extremos da marcha e os mínimos dos rotadores e do tempo sedentário não coincidiram, e o "
             "n foi maior do que os 98 do artigo, o que indica que a base de marcha conciliada em novembro de 2026 difere da versão usada "
             "na publicação. Como o escore deste ensaio é padronizado pelo pré dos próprios incluídos, essa diferença não afeta a "
             "comparação entre os momentos; a conferência completa está na aba conferencia_tabela1 da planilha de resultados.")
    titulo(doc, "5 Análise estatística")
    par(doc, "A inferência foi feita exclusivamente por equações de estimação generalizadas (GEE), propostas por Liang e Zeger (1986) "
             "e Zeger e Liang (1986), que estimam a média populacional levando em conta a correlação entre as medidas repetidas do mesmo "
             "participante e permitem usar participantes com apenas um momento. Nenhum outro procedimento inferencial foi empregado.")
    par(doc, "Os dados foram organizados em formato longo, com uma linha por participante e momento. Todos os modelos usaram família "
             "gaussiana com ligação identidade, o participante como cluster e estrutura de correlação de trabalho exchangeable. "
             "Os erros-padrão foram obtidos pelo estimador robusto sanduíche com a correção para amostras pequenas de Mancl e DeRouen "
             "(2001). O tempo foi codificado com o pré como referência, e o grupo, com o CON como referência. Com clusters de uma e de "
             "duas observações, o estimador de momentos da correlação exchangeable pode ultrapassar 1, valor inadmissível; quando isso "
             "ocorreu, a correlação foi limitada a 0,99, e o desfecho foi sinalizado na planilha de resultados.")
    par(doc, "Foram analisados 17 desfechos, cada um com modelos próprios: o EMF_100 (desfecho primário), os quatro subescores (marcha, "
             "tronco, ombro e atividade física, em z) e os 12 parâmetros, na unidade original. Para cada desfecho, ajustaram-se dois modelos:")
    par(doc, "a) efeito do tempo na amostra toda, pelo modelo y ~ tempo, com as médias estimadas no pré e no pós, a variação pós − pré "
             "com intervalo de confiança de 95% (IC 95%) e valor de p, e um tamanho de efeito padronizado, dado pela variação dividida "
             "pelo desvio-padrão do pré e interpretado com os limiares de Cohen (1988) apenas como referência;", indent=False)
    par(doc, "b) efeito da intervenção, pelo modelo y ~ grupo × tempo, com as médias estimadas por grupo e momento, a variação pós − pré "
             "dentro de cada grupo por contraste linear, o teste de Wald da interação grupo × tempo (3 graus de liberdade), que verifica "
             "se a mudança difere entre os grupos, e o teste de Wald do efeito de grupo no pré (3 graus de liberdade), para checar o "
             "equilíbrio da linha de base.", indent=False)
    par(doc, "No mesmo modelo grupo × tempo, a variação pós − pré foi comparada entre os seis pares de grupos (MERCUR × BORT, "
             "MERCUR × PLACEBO, BORT × PLACEBO, MERCUR × CON, BORT × CON e PLACEBO × CON) por contrastes lineares da diferença das "
             "diferenças. De forma complementar, os seis pares também foram comparados nas médias estimadas do pós e do pré. Os IC 95% "
             "e os valores de p dos contrastes e dos testes de Wald basearam-se na aproximação normal e na distribuição qui-quadrado, "
             "respectivamente.")
    par(doc, "A multiplicidade foi controlada pelo procedimento de Holm (1979). O EMF_100, por ser o desfecho primário, não foi corrigido. "
             "Os quatro subescores formaram uma família e os 12 parâmetros outra, tanto para o efeito do tempo quanto para a interação "
             "grupo × tempo, e as seis comparações entre pares foram corrigidas dentro de cada desfecho e de cada tipo de contraste. "
             "O nível de significância foi de 0,05, bilateral. Diante do número reduzido de participantes com os dois momentos em cada "
             "grupo, a interpretação privilegiou a magnitude e a precisão dos intervalos, e a ausência de significância não foi tratada "
             "como equivalência.")
    par(doc, "Três análises de sensibilidade, também por GEE, repetiram os modelos do EMF_100: (a) com correlação de trabalho "
             "independence; (b) com o erro-padrão robusto sem a correção de Mancl e DeRouen; e (c) com a AFMV expressa em minutos por "
             "dia (afmv_total_min ÷ dias_registrados) no lugar do total do período, com o escore recalculado.")
    par(doc, f"As estimativas do GEE são consistentes quando as perdas são completamente aleatórias (MCAR). Nesta amostra, a mudança "
             f"individual vem dos {n37} participantes com os dois momentos, enquanto os outros {n47 + n7} contribuem com uma única medida. "
             "Para discutir esse pressuposto, os participantes com um e com dois momentos foram descritos, sem teste inferencial, quanto "
             "a sexo, idade, índice de massa corporal, ângulo de Cobb, EMF no pré e grupo.")
    par(doc, f"As análises foram feitas em Python {VERS['python']}, com pandas {VERS['pandas']}, NumPy {VERS['numpy']}, "
             f"SciPy {VERS['scipy']} (Virtanen et al., 2020), statsmodels {VERS['statsmodels']} (Seabold; Perktold, 2010), cuja função "
             f"gee foi usada com cov_type = \"bias_reduced\", e matplotlib {VERS['matplotlib']} para as figuras. O código completo da "
             f"análise (analise_gee_escore_mobilidade.py e gerar_documentos_abnt.py), com a lista de versões das bibliotecas "
             f"(requirements.txt), está disponível publicamente em {URL_REPO} (França, 2026) e também como material suplementar. "
             "Os dados individuais dos participantes não fazem parte do repositório.")
    titulo(doc, "Referências")
    for ref in REFS:
        p = par(doc, ref, indent=False, align="left")
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_after = Pt(12)
    doc.save(OUT / "Metodos_Estatisticos_GEE_Escore_Mobilidade_ABNT.docx")


if __name__ == "__main__":
    documento_resultados()
    documento_metodos()
    print("Documentos gravados em", OUT)
