# -*- coding: utf-8 -*-
"""
Ensaio clínico FINEP (NCT06970470) — Escore de Mobilidade Funcional (EMF) pré e pós-intervenção.
Análise inferencial EXCLUSIVAMENTE por equações de estimação generalizadas (GEE).

Escore: França et al. (2027), J Bodyw Mov Ther 49:82-86 (doi 10.1016/j.jbmt.2026.11.035).

Entradas (pasta-mãe): Acelerometria_ActiGraph_pre_pos.xlsx e FINEP_Base_ITT_Cobb.xlsx.
Não lê os arquivos que contêm nomes (FINEP_Cobb_Auditoria.xlsx e *_COM_NOMES_backup.xlsx).
Saídas: outputs/resultados_gee_escore_mobilidade.xlsx, outputs/resultados.pkl e figuras.
"""
import os
import pickle
import warnings
from pathlib import Path

import numpy as np
import pandas as pd
import statsmodels
import statsmodels.api as sm
import statsmodels.formula.api as smf
from scipy import stats
from statsmodels.stats.multitest import multipletests

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

warnings.filterwarnings("ignore", category=FutureWarning)

AQUI = Path(__file__).resolve().parent
# pasta com as planilhas de entrada: variável de ambiente FINEP_BASES ou, por padrão, a pasta-mãe do script
BASES = Path(os.environ.get("FINEP_BASES", AQUI.parent))
OUT = AQUI / "outputs"
OUT.mkdir(exist_ok=True)

GRUPOS = ["CON", "PLACEBO", "MERCUR", "BORT"]
CORES = {"CON": "#257de0", "PLACEBO": "#f47230", "MERCUR": "#00b894", "BORT": "#f2a600"}
MARCAS = {"CON": "o", "PLACEBO": "s", "MERCUR": "^", "BORT": "D"}
PARES = [("MERCUR", "BORT"), ("MERCUR", "PLACEBO"), ("BORT", "PLACEBO"),
         ("MERCUR", "CON"), ("BORT", "CON"), ("PLACEBO", "CON")]
IDS_DIVERGENTES = [7, 22, 98, 106, 110, 115, 143]
Z975 = stats.norm.ppf(0.975)

# ------------------------------------------------------------------ parâmetros
PARAM = [  # código, rótulo, unidade, domínio, transformação do z
    ("vel", "Velocidade da marcha", "m/s", "Marcha", "direto"),
    ("ad", "Apoio duplo", "%", "Marcha", "inverso"),
    ("as_", "Apoio simples", "%", "Marcha", "direto"),
    ("flex", "Torque flexor do tronco", "N·m", "Tronco", "direto"),
    ("ext", "Torque extensor do tronco", "N·m", "Tronco", "direto"),
    ("rft", "Razão flexor/extensor do tronco", "razão", "Tronco", "equilibrio"),
    ("ri", "Torque dos rotadores internos do ombro", "N·m", "Ombro", "direto"),
    ("re", "Torque dos rotadores externos do ombro", "N·m", "Ombro", "direto"),
    ("rro", "Razão RE/RI do ombro", "razão", "Ombro", "equilibrio"),
    ("passos", "Passos por dia", "passos/dia", "Atividade física", "direto"),
    ("sed", "Tempo sedentário", "%", "Atividade física", "inverso"),
    ("afmv", "AFMV no período", "min", "Atividade física", "direto"),
]
P = pd.DataFrame(PARAM, columns=["cod", "rotulo", "unidade", "dominio", "transf"]).set_index("cod")
VARS = list(P.index)
DOMINIOS = {"Marcha": "sub_marcha", "Tronco": "sub_tronco", "Ombro": "sub_ombro",
            "Atividade física": "sub_af"}
ORIGEM = {
    "vel": "tapete_sessoes: velocidade_m_s (0 = ausente)",
    "ad": "tapete_sessoes: DS/(DS+SS)×100; DS = tempo_de_apoio_duplo_ms_all, SS = tempo_de_apoio_simples_ms_all",
    "as_": "tapete_sessoes: SS/[2×(DS+SS)]×100",
    "flex": "cybex_tronco_time: CON_60_Flex_PeakTorque_Value",
    "ext": "cybex_tronco_time: CON_60_Ext_PeakTorque_Value",
    "rft": "flexor ÷ extensor (não usa CON_60_PeakTorque_Ratio)",
    "ri": "cybex_ombro_time: média de CON_60_IR_PeakTorque_R_Value e _L_Value",
    "re": "cybex_ombro_time: média de CON_60_ER_PeakTorque_R_Value e _L_Value",
    "rro": "RE ÷ RI",
    "passos": "acelerometria: passos_total ÷ dias_registrados",
    "sed": "acelerometria: sedentario_total_pct",
    "afmv": "acelerometria: afmv_total_min (total do período)",
}
P["origem"] = pd.Series(ORIGEM)

# ------------------------------------------------------------------ leitura
print("Lendo bases...")
itt = pd.read_excel(BASES / "FINEP_Base_ITT_Cobb.xlsx",
                    sheet_name=["tapete_sessoes", "cybex_tronco_time", "cybex_ombro_time", "largo_ITT", "cobb"])
acc_x = pd.read_excel(BASES / "Acelerometria_ActiGraph_pre_pos.xlsx",
                      sheet_name=["pre_intervencao", "pos_intervencao"])
acc_all = pd.concat([acc_x["pre_intervencao"], acc_x["pos_intervencao"]], ignore_index=True)
acc_all["momento"] = acc_all["momento"].str.lower()
acc_all["valido"] = acc_all["criterio_4dias_10h"].astype(str).str.lower().str.startswith("sim")

largo = itt["largo_ITT"].set_index("id_finep")
grupo_mestre = largo["grupo"]  # chave mestre (LEIA-ME da base ITT)

K = ["id_finep", "momento"]
tap = itt["tapete_sessoes"].copy()
tap["vel"] = tap["velocidade_m_s"].where(tap["velocidade_m_s"] > 0)
DS, SS = tap["tempo_de_apoio_duplo_ms_all"], tap["tempo_de_apoio_simples_ms_all"]
tap["ad"] = DS / (DS + SS) * 100
tap["as_"] = SS / (2 * (DS + SS)) * 100
tro = itt["cybex_tronco_time"].copy()
tro["flex"] = tro["CON_60_Flex_PeakTorque_Value"]
tro["ext"] = tro["CON_60_Ext_PeakTorque_Value"]
tro["rft"] = tro["flex"] / tro["ext"]
omb = itt["cybex_ombro_time"].copy()
omb["ri"] = omb[["CON_60_IR_PeakTorque_R_Value", "CON_60_IR_PeakTorque_L_Value"]].mean(axis=1, skipna=False)
omb["re"] = omb[["CON_60_ER_PeakTorque_R_Value", "CON_60_ER_PeakTorque_L_Value"]].mean(axis=1, skipna=False)
omb["rro"] = omb["re"] / omb["ri"]
acc_all["passos"] = acc_all["passos_total"] / acc_all["dias_registrados"]
acc_all["sed"] = acc_all["sedentario_total_pct"]
acc_all["afmv"] = acc_all["afmv_total_min"]
acc_all["afmv_dia"] = acc_all["afmv_total_min"] / acc_all["dias_registrados"]
for d in (tap, tro, omb):
    d["momento"] = d["momento"].str.lower()
    assert not d.duplicated(K).any()
assert not acc_all.duplicated(K).any()

MARCHA, TRONCO, OMBRO, AF = ["vel", "ad", "as_"], ["flex", "ext", "rft"], ["ri", "re", "rro"], ["passos", "sed", "afmv"]


def completo(df, cols):
    return np.isfinite(df[cols].astype(float)).all(axis=1)


# ------------------------------------------------------------------ amostra
base = (acc_all[K + ["valido", "passos", "sed", "afmv", "afmv_dia", "dias_registrados"]]
        .merge(tap[K + MARCHA], on=K, how="left")
        .merge(tro[K + TRONCO], on=K, how="left")
        .merge(omb[K + OMBRO], on=K, how="left"))
base["ok_marcha"] = completo(base, MARCHA)
base["ok_tronco"] = completo(base, TRONCO)
base["ok_ombro"] = completo(base, OMBRO)
base["ok_af"] = completo(base, AF)
base["incluido"] = base["valido"] & base[["ok_marcha", "ok_tronco", "ok_ombro", "ok_af"]].all(axis=1)

d = base[base["incluido"]].copy()
d["grupo"] = d["id_finep"].map(grupo_mestre)
assert d["grupo"].notna().all(), "id_finep sem grupo na chave mestre"
d["tempo"] = d["momento"].map({"pre": "PRE", "pos": "POS"})
d = d.sort_values(["id_finep", "tempo"], ascending=[True, False]).reset_index(drop=True)

comp = d.groupby("id_finep")["tempo"].agg(lambda s: "Dois momentos" if len(s) == 2 else
                                         ("Só pré" if s.iloc[0] == "PRE" else "Só pós"))
d["composicao"] = d["id_finep"].map(comp)
n_part, n_obs = d["id_finep"].nunique(), len(d)
print(f"Amostra: {n_part} participantes, {n_obs} observações "
      f"({(d.tempo == 'PRE').sum()} pré, {(d.tempo == 'POS').sum()} pós); "
      f"{comp.value_counts().to_dict()}")
assert (n_part, n_obs) == (91, 128), "amostra diferente da esperada (91; 128)"

# ------------------------------------------------------------------ escore
pre_inc = d[d["tempo"] == "PRE"]
REF = pd.DataFrame({"media_ref": pre_inc[VARS + ["afmv_dia"]].mean(),
                    "dp_ref": pre_inc[VARS + ["afmv_dia"]].std(ddof=1)})


def construir_escore(df, ref, af_var="afmv"):
    df = df.copy()
    vars_ = [v if v != "afmv" else af_var for v in VARS]
    for v, vv in zip(VARS, vars_):
        z = (df[vv] - ref.loc[vv, "media_ref"]) / ref.loc[vv, "dp_ref"]
        t = P.loc[v, "transf"]
        df["z_" + v] = -z if t == "inverso" else (-z.abs() if t == "equilibrio" else z)
    df["sub_marcha"] = df[["z_" + v for v in MARCHA]].mean(axis=1)
    df["sub_tronco"] = df[["z_" + v for v in TRONCO]].mean(axis=1)
    df["sub_ombro"] = df[["z_" + v for v in OMBRO]].mean(axis=1)
    df["sub_af"] = df[["z_" + v for v in AF]].mean(axis=1)
    df["EMF_z"] = df[list(DOMINIOS.values())].mean(axis=1)
    df["EMF_100"] = (50 + 10 * df["EMF_z"]).clip(0, 100)
    return df


d = construir_escore(d, REF)

# ------------------------------------------------------------------ GEE
FORM_TEMPO = "{y} ~ C(tempo, Treatment('PRE'))"
FORM_INT = "{y} ~ C(grupo, Treatment('CON')) * C(tempo, Treatment('PRE'))"


RHO_MAX = 0.99


class ExchangeableLimitada(sm.cov_struct.Exchangeable):
    """Exchangeable do statsmodels com a correlação limitada a RHO_MAX.

    Com clusters de tamanho 1 e 2 (54 e 37 participantes), o estimador de momentos pode passar de 1,
    o que torna a matriz de trabalho não positiva definida. Nesses casos a correlação é fixada em 0,99
    e o desfecho é sinalizado (coluna corr_limitada)."""
    limitada = False

    def update(self, params):
        super().update(params)
        if self.dep_params > RHO_MAX:
            self.dep_params = RHO_MAX
            self.limitada = True


def ajustar(df, y, formula, cov_struct="exchangeable", cov_type="bias_reduced"):
    df = df.copy()
    df["grupo"] = pd.Categorical(df["grupo"], categories=GRUPOS)
    df["tempo"] = pd.Categorical(df["tempo"], categories=["PRE", "POS"])
    cs = ExchangeableLimitada() if cov_struct == "exchangeable" else sm.cov_struct.Independence()
    mod = smf.gee(formula.format(y=y), groups="id_finep", data=df,
                  family=sm.families.Gaussian(), cov_struct=cs)
    res = mod.fit(cov_type=cov_type)
    # garante que cov_params() é a matriz do tipo pedido (bias_reduced = Mancl e DeRouen)
    assert np.allclose(np.sqrt(np.diag(res.cov_params())), res.standard_errors(cov_type=cov_type))
    return res


def linha_design(res, grupo, tempo):
    """Linha da matriz de delineamento (codificação de tratamento: CON e PRE como referência)."""
    x = []
    for nome in res.params.index:
        termos = nome.split(":")
        val = 1.0
        for t in termos:
            if t == "Intercept":
                continue
            nivel = t.split("[T.")[1].rstrip("]")
            val *= float((t.startswith("C(grupo") and nivel == grupo) or (t.startswith("C(tempo") and nivel == tempo))
        x.append(val)
    return np.array(x)


def contraste(res, L):
    b, V = np.asarray(res.params), np.asarray(res.cov_params())
    est = float(L @ b)
    se = float(np.sqrt(L @ V @ L))
    z = est / se
    return est, se, est - Z975 * se, est + Z975 * se, 2 * stats.norm.sf(abs(z))


def wald(res, Lm):
    b, V = np.asarray(res.params), np.asarray(res.cov_params())
    Lb = Lm @ b
    chi2 = float(Lb @ np.linalg.solve(Lm @ V @ Lm.T, Lb))
    gl = Lm.shape[0]
    return chi2, gl, stats.chi2.sf(chi2, gl)


DESFECHOS = ([("EMF_100", "Escore de Mobilidade Funcional (0–100)", "pontos", "Escore total")]
             + [(v, f"Subescore {k.lower()}", "z", "Subescore") for k, v in DOMINIOS.items()]
             + [(v, P.loc[v, "rotulo"], P.loc[v, "unidade"], "Parâmetro") for v in VARS])
ROT = {y: r for y, r, _, _ in DESFECHOS}
UNI = {y: u for y, _, u, _ in DESFECHOS}
FAM = {y: f for y, _, _, f in DESFECHOS}
SD_PRE = {y: pre_inc[y].std(ddof=1) if y in pre_inc else d.loc[d.tempo == "PRE", y].std(ddof=1)
          for y, *_ in DESFECHOS}
for y in ["EMF_100"] + list(DOMINIOS.values()):
    SD_PRE[y] = d.loc[d.tempo == "PRE", y].std(ddof=1)


def rho(res):
    if not isinstance(res.cov_struct, sm.cov_struct.Exchangeable):
        return 0.0
    return float(np.atleast_1d(res.cov_struct.dep_params)[0])


def analisar(df, y, cov_struct="exchangeable", cov_type="bias_reduced", sd_pre=None):
    """Roda os modelos 1 (tempo) e 2 (grupo × tempo) e devolve dicionários de resultados."""
    sd_pre = sd_pre if sd_pre is not None else SD_PRE[y]
    out = {}
    # modelo 1
    r1 = ajustar(df, y, FORM_TEMPO, cov_struct, cov_type)
    b = r1.params
    tnome = [c for c in b.index if c.startswith("C(tempo")][0]
    e, se, lo, hi, p = contraste(r1, (r1.params.index == tnome).astype(float))
    m_pre = contraste(r1, (r1.params.index == "Intercept").astype(float))
    m_pos = contraste(r1, np.isin(r1.params.index, ["Intercept", tnome]).astype(float))
    out["tempo"] = dict(desfecho=y, media_pre=m_pre[0], ic_pre_inf=m_pre[2], ic_pre_sup=m_pre[3],
                        media_pos=m_pos[0], ic_pos_inf=m_pos[2], ic_pos_sup=m_pos[3],
                        variacao=e, ep=se, ic_inf=lo, ic_sup=hi, p=p,
                        dp_pre=sd_pre, ef_padronizado=e / sd_pre, ef_ic_inf=lo / sd_pre, ef_ic_sup=hi / sd_pre,
                        corr_trabalho=rho(r1), corr_limitada=bool(np.isclose(rho(r1), RHO_MAX)),
                        n_part=df.id_finep.nunique(), n_obs=len(df))
    # modelo 2
    r2 = ajustar(df, y, FORM_INT, cov_struct, cov_type)
    X = {(g, t): linha_design(r2, g, t) for g in GRUPOS for t in ["PRE", "POS"]}
    medias, var = [], {}
    for g in GRUPOS:
        for t in ["PRE", "POS"]:
            e, se, lo, hi, p = contraste(r2, X[(g, t)])
            medias.append(dict(desfecho=y, grupo=g, tempo=t, media=e, ep=se, ic_inf=lo, ic_sup=hi,
                               n_obs=int(((df.grupo == g) & (df.tempo == t)).sum())))
        Lg = X[(g, "POS")] - X[(g, "PRE")]
        var[g] = Lg
        e, se, lo, hi, p = contraste(r2, Lg)
        out.setdefault("var_grupo", []).append(dict(
            desfecho=y, grupo=g, variacao=e, ep=se, ic_inf=lo, ic_sup=hi, p=p,
            ef_padronizado=e / sd_pre, ef_ic_inf=lo / sd_pre, ef_ic_sup=hi / sd_pre,
            n_dois_momentos=int(((df.grupo == g) & (df.composicao == "Dois momentos")).sum() / 2)))
    out["medias"] = medias
    nomes = list(r2.params.index)
    Lint = np.array([[1.0 if n == c else 0.0 for n in nomes] for c in nomes if ":" in c])
    chi_i, gl_i, p_i = wald(r2, Lint)
    Lbase = np.array([X[(g, "PRE")] - X[("CON", "PRE")] for g in GRUPOS[1:]])
    chi_b, gl_b, p_b = wald(r2, Lbase)
    out["interacao"] = dict(desfecho=y, chi2_interacao=chi_i, gl_interacao=gl_i, p_interacao=p_i,
                            chi2_grupo_pre=chi_b, gl_grupo_pre=gl_b, p_grupo_pre=p_b,
                            corr_trabalho=rho(r2), corr_limitada=bool(np.isclose(rho(r2), RHO_MAX)))
    comps = []
    for tipo, L_of in [("Diferença da variação (pós − pré)", lambda g: var[g]),
                       ("Diferença no pós", lambda g: X[(g, "POS")]),
                       ("Diferença no pré", lambda g: X[(g, "PRE")])]:
        bloco = []
        for a, bb in PARES:
            e, se, lo, hi, p = contraste(r2, L_of(a) - L_of(bb))
            bloco.append(dict(desfecho=y, contraste=tipo, par=f"{a} − {bb}", grupo_a=a, grupo_b=bb,
                              diferenca=e, ep=se, ic_inf=lo, ic_sup=hi, p=p,
                              dif_padronizada=e / sd_pre, dp_inf=lo / sd_pre, dp_sup=hi / sd_pre))
        ph = multipletests([x["p"] for x in bloco], method="holm")[1]
        for x, q in zip(bloco, ph):
            x["p_holm_6pares"] = q
        comps += bloco
    out["comparacoes"] = comps
    out["res2"] = r2
    return out


print("Ajustando GEE (17 desfechos × 2 modelos)...")
R = {y: analisar(d, y) for y, *_ in DESFECHOS}


def tabela(chave):
    rows = []
    for y, *_ in DESFECHOS:
        v = R[y][chave]
        rows += v if isinstance(v, list) else [v]
    t = pd.DataFrame(rows)
    t.insert(1, "rotulo", t["desfecho"].map(ROT))
    t.insert(2, "unidade", t["desfecho"].map(UNI))
    t.insert(3, "familia", t["desfecho"].map(FAM))
    return t


T_tempo, T_med, T_var, T_int, T_comp = (tabela(k) for k in ["tempo", "medias", "var_grupo", "interacao", "comparacoes"])


def holm_familia(t, col, nova):
    t[nova] = np.nan
    for fam in ["Subescore", "Parâmetro"]:
        m = t["familia"] == fam
        t.loc[m, nova] = multipletests(t.loc[m, col], method="holm")[1]
    t.loc[t["familia"] == "Escore total", nova] = t.loc[t["familia"] == "Escore total", col]
    return t


T_tempo = holm_familia(T_tempo, "p", "p_holm_familia")
T_int = holm_familia(T_int, "p_interacao", "p_interacao_holm_familia")
T_int = holm_familia(T_int, "p_grupo_pre", "p_grupo_pre_holm_familia")

# ------------------------------------------------------------------ sensibilidade (só EMF_100)
print("Sensibilidade...")
d_af = construir_escore(d, REF, af_var="afmv_dia")
cenarios = [
    ("Principal: exchangeable, sanduíche com Mancl-DeRouen", d, "exchangeable", "bias_reduced"),
    ("(a) Correlação de trabalho independence", d, "independence", "bias_reduced"),
    ("(b) Sanduíche sem correção de Mancl-DeRouen", d, "exchangeable", "robust"),
    ("(c) AFMV em min/dia no escore", d_af, "exchangeable", "bias_reduced"),
]
sens = []
for nome, df_, cs, ct in cenarios:
    o = analisar(df_, "EMF_100", cs, ct, sd_pre=df_.loc[df_.tempo == "PRE", "EMF_100"].std(ddof=1))
    tt = o["tempo"]
    row = dict(cenario=nome, variacao_amostra=tt["variacao"], ic_inf=tt["ic_inf"], ic_sup=tt["ic_sup"],
               p_tempo=tt["p"], chi2_interacao=o["interacao"]["chi2_interacao"],
               p_interacao=o["interacao"]["p_interacao"], p_grupo_pre=o["interacao"]["p_grupo_pre"],
               corr_trabalho_m1=tt["corr_trabalho"], corr_trabalho_m2=o["interacao"]["corr_trabalho"])
    for vg in o["var_grupo"]:
        row[f"var_{vg['grupo']}"] = vg["variacao"]
        row[f"var_{vg['grupo']}_ic"] = f"{vg['ic_inf']:.2f} a {vg['ic_sup']:.2f}"
        row[f"p_{vg['grupo']}"] = vg["p"]
    dv = [c for c in o["comparacoes"] if c["contraste"].startswith("Diferença da variação")]
    row["menor_p_holm_pares"] = min(c["p_holm_6pares"] for c in dv)
    row["par_menor_p"] = min(dv, key=lambda c: c["p"])["par"]
    sens.append(row)
T_sens = pd.DataFrame(sens)

# ------------------------------------------------------------------ fluxo e descritivas
fl = []
for mom, rot in [("pre", "Pré"), ("pos", "Pós")]:
    a = acc_all[acc_all.momento == mom]
    bm = base[base.momento == mom]
    v = bm[bm.valido]
    fl += [
        dict(momento=rot, etapa="Registros de acelerometria", n=len(a)),
        dict(momento=rot, etapa="Acelerometria válida (≥4 dias com ≥10 h)", n=int(v.shape[0])),
        dict(momento=rot, etapa="… e marcha completa (velocidade > 0, apoio duplo e simples)", n=int(v.ok_marcha.sum())),
        dict(momento=rot, etapa="… e tronco completo (flexor e extensor CON 60°/s)", n=int((v.ok_tronco).sum())),
        dict(momento=rot, etapa="… e ombro completo (RI e RE, D e E, CON 60°/s)", n=int((v.ok_ombro).sum())),
        dict(momento=rot, etapa="Escore completo (12 parâmetros) = observações incluídas", n=int(v.incluido.sum())),
    ]
    fl += [
        dict(momento=rot, etapa="[fonte] Sessões de marcha com os 3 parâmetros válidos", n=int(completo(tap[tap.momento == mom], MARCHA).sum())),
        dict(momento=rot, etapa="[fonte] Avaliações de tronco completas", n=int(completo(tro[tro.momento == mom], TRONCO).sum())),
        dict(momento=rot, etapa="[fonte] Avaliações de ombro completas", n=int(completo(omb[omb.momento == mom], OMBRO).sum())),
    ]
T_fluxo = pd.DataFrame(fl)
T_fluxo_extra = pd.DataFrame([
    dict(item="Participantes ITT (chave mestre)", n=len(largo)),
    dict(item="Participantes com ao menos uma observação incluída", n=n_part),
    dict(item="Observações incluídas (id_finep × momento)", n=n_obs),
])

T_compos = pd.crosstab(d.drop_duplicates("id_finep")["grupo"], d.drop_duplicates("id_finep")["composicao"]) \
    .reindex(index=GRUPOS, columns=["Dois momentos", "Só pré", "Só pós"], fill_value=0)
T_compos["Participantes"] = T_compos.sum(axis=1)
T_compos["Obs. pré"] = d[d.tempo == "PRE"].groupby("grupo").size().reindex(GRUPOS)
T_compos["Obs. pós"] = d[d.tempo == "POS"].groupby("grupo").size().reindex(GRUPOS)
T_compos.loc["Total"] = T_compos.sum()
T_compos = T_compos.reset_index().rename(columns={"index": "grupo", "grupo": "grupo"})

part = d.drop_duplicates("id_finep")[["id_finep", "grupo", "composicao"]].set_index("id_finep")
part["sexo"] = largo["sexo"]
part["idade"] = largo["red_idade_calc_pre"]
part["imc"] = largo["red_imc_pre"]
part["cobb_pre"] = itt["cobb"].set_index("id_finep")["cobb_pre"]
part["EMF_pre"] = d[d.tempo == "PRE"].set_index("id_finep")["EMF_100"]


def msd(s):
    s = s.dropna()
    return f"{s.mean():.1f} ({s.std(ddof=1):.1f}) [n = {len(s)}]" if len(s) > 1 else (f"{s.mean():.1f} [n = 1]" if len(s) else "—")


desc = []
for c in ["Dois momentos", "Só pré", "Só pós"]:
    s = part[part.composicao == c]
    row = {"composicao": c, "n": len(s),
           "mulheres_n_pct": f"{(s.sexo == 'F').sum()} ({100 * (s.sexo == 'F').mean():.1f}%)",
           "idade_anos": msd(s.idade), "imc_kg_m2": msd(s.imc), "cobb_pre_graus": msd(s.cobb_pre),
           "EMF_100_pre": msd(s.EMF_pre)}
    for g in GRUPOS:
        row[g] = int((s.grupo == g).sum())
    desc.append(row)
T_desc = pd.DataFrame(desc)

# conferência com a Tabela 1 do artigo (linha de base, sem critério de acelerometria)
art = pd.DataFrame({"media_artigo": [1.04, 19.7, 40.1, 76.1, 79.9, 1.14, 14.0, 11.9, 0.97, 4667, 62.7, 94.1],
                    "dp_artigo": [0.21, 5.3, 2.7, 53.9, 56.2, 0.69, 7.2, 3.4, 0.32, 2322, 8.6, 95.4],
                    "min_artigo": [0.49, 11.1, 29.7, 0.0, 3.0, 0.00, 3.5, 4.5, 0.41, 392, 46.3, 1],
                    "max_artigo": [1.88, 40.7, 44.4, 385.0, 320.0, 3.67, 52.5, 31.5, 1.73, 10428, 84.8, 465]},
                   index=VARS)
bpre = base[(base.momento == "pre") & base[["ok_marcha", "ok_tronco", "ok_ombro", "ok_af"]].all(axis=1)]
conf = pd.DataFrame({"rotulo": P.rotulo, "n_base": len(bpre), "media_base": bpre[VARS].mean(),
                     "dp_base": bpre[VARS].std(ddof=1), "min_base": bpre[VARS].min(), "max_base": bpre[VARS].max()}).join(art)
conf["min_confere"] = np.isclose(conf.min_base, conf.min_artigo, atol=0.051 * np.maximum(1, conf.min_artigo.abs() / 10), rtol=0.01)
conf["max_confere"] = np.isclose(conf.max_base, conf.max_artigo, atol=0.051 * np.maximum(1, conf.max_artigo.abs() / 10), rtol=0.01)
conf.loc["afmv", ["min_confere", "max_confere"]] = np.isclose(conf.loc["afmv", ["min_base", "max_base"]].astype(float),
                                                              conf.loc["afmv", ["min_artigo", "max_artigo"]].astype(float))
T_conf = conf.reset_index().rename(columns={"index": "parametro"})
T_conf["observacao"] = (
    f"Linha de base com os 12 parâmetros completos, sem o critério de acelerometria: n = {len(bpre)} "
    f"(artigo: n = 98). Dias de monitoramento: "
    + ", ".join(f"{k} d = {v}" for k, v in bpre["dias_registrados"].value_counts().sort_index().items()))
print(f"Conferência Tabela 1: linha de base completa sem critério de acelerometria n = {len(bpre)}")
print(T_conf[["parametro", "min_base", "min_artigo", "max_base", "max_artigo", "min_confere", "max_confere"]].to_string())
for k, vmin, vmax in [("flex", None, 385), ("ext", 3, 320), ("ri", None, 52.5), ("re", None, 31.5)]:
    allpre = {"flex": tro, "ext": tro, "ri": omb, "re": omb}[k]
    allpre = allpre[allpre.momento == "pre"][k]
    if vmax is not None:
        assert np.isclose(allpre.max(), vmax), (k, allpre.max())
    if vmin is not None:
        assert np.isclose(allpre.min(), vmin), (k, allpre.min())

T_ref = REF.loc[VARS + ["afmv_dia"]].copy()
T_ref.insert(0, "rotulo", list(P.rotulo) + ["AFMV por dia (sensibilidade)"])
T_ref["n_pre"] = len(pre_inc)
T_ref["transformacao"] = list(P.transf.map({"direto": "z", "inverso": "−z", "equilibrio": "−|z|"})) + ["z"]
T_ref = T_ref.reset_index().rename(columns={"index": "parametro"})

# observados por grupo e momento (descritivo)
obs = (d.groupby(["grupo", "tempo"])[[y for y, *_ in DESFECHOS]]
       .agg(["count", "mean", "std"]).stack(level=0, future_stack=True).reset_index()
       .rename(columns={"level_2": "desfecho", "count": "n", "mean": "media_observada", "std": "dp_observado"}))
obs["rotulo"] = obs.desfecho.map(ROT)
obs["grupo"] = pd.Categorical(obs.grupo, GRUPOS)
obs["tempo"] = pd.Categorical(obs.tempo, ["PRE", "POS"])
ordem = {y: i for i, (y, *_) in enumerate(DESFECHOS)}
T_obs = obs.sort_values(["desfecho", "grupo", "tempo"], key=lambda s: s.map(ordem) if s.name == "desfecho" else s)

ind_cols = (["id_finep", "grupo", "tempo", "composicao"] + VARS + ["z_" + v for v in VARS]
            + list(DOMINIOS.values()) + ["EMF_z", "EMF_100"])
T_ind = d[ind_cols].copy()
T_ind["alocacao_pendente"] = np.where(T_ind.id_finep.isin(IDS_DIVERGENTES), "sim", "")

T_pend = pd.DataFrame({"id_finep": IDS_DIVERGENTES,
                       "grupo_chave_mestre": [grupo_mestre.get(i) for i in IDS_DIVERGENTES],
                       "na_amostra": ["sim" if i in set(d.id_finep) else "não" for i in IDS_DIVERGENTES],
                       "composicao": [comp.get(i, "—") for i in IDS_DIVERGENTES]})
print(T_pend.to_string())

versoes = pd.DataFrame({"biblioteca": ["python", "pandas", "numpy", "scipy", "statsmodels", "matplotlib"],
                        "versao": [__import__("sys").version.split()[0], pd.__version__, np.__version__,
                                   __import__("scipy").__version__, statsmodels.__version__, matplotlib.__version__]})

# ------------------------------------------------------------------ Excel
print("Gravando Excel...")
xl = OUT / "resultados_gee_escore_mobilidade.xlsx"
abas = {
    "leia_me": pd.DataFrame({"item": [
        "Ensaio FINEP (NCT06970470): EMF pré e pós, análise inferencial somente por GEE.",
        "Escore: França et al. (2027), J Bodyw Mov Ther 49:82-86, doi 10.1016/j.jbmt.2026.11.035.",
        "Inclusão por momento: acelerometria válida (criterio_4dias_10h) e os 12 parâmetros completos.",
        "z = (x − média do pré dos incluídos)/DP do pré (ddof = 1), aplicado também ao pós; −z em apoio duplo e sedentário; −|z| nas razões.",
        "GEE: gaussiana, identidade, exchangeable, cluster = id_finep, sanduíche com correção de Mancl e DeRouen (bias_reduced).",
        "Modelo 1: y ~ tempo (PRE ref.). Modelo 2: y ~ grupo × tempo (CON e PRE ref.). IC 95% e p pela aproximação normal; Wald qui-quadrado.",
        "Holm: EMF_100 sem correção; família dos 4 subescores e família dos 12 parâmetros (tempo e interação); 6 pares de grupos dentro de cada desfecho.",
        "Grupo da chave mestre (largo_ITT). id_finep 7, 22, 98, 106, 110, 115 e 143 com alocação pendente (ver aba pendencias_alocacao).",
        "Apoio simples = 50 − apoio duplo/2: os dois parâmetros geram exatamente o mesmo teste.",
        "Correlação exchangeable limitada a 0,99 quando o estimador de momentos passou de 1 (colunas corr_trabalho e corr_limitada).",
        "Conferência da Tabela 1 de França et al. (2027): força, razões e acelerometria reproduzem os extremos; marcha e alguns mínimos não (ver aba conferencia_tabela1).",
        "Pressuposto: perdas completamente aleatórias (MCAR). A mudança individual vem dos 37 com dois momentos; os 54 restantes contribuem com uma medida.",
        "Arquivos com nomes (FINEP_Cobb_Auditoria.xlsx e *_COM_NOMES_backup.xlsx) não foram lidos."]}),
    "fluxo": T_fluxo, "fluxo_participantes": T_fluxo_extra, "composicao_grupo": T_compos,
    "um_vs_dois_momentos": T_desc, "conferencia_tabela1": T_conf, "referencia_z": T_ref,
    "escores_individuais": T_ind, "descritivos_observados": T_obs, "efeito_tempo": T_tempo,
    "medias_estimadas": T_med, "variacao_grupo": T_var, "interacao": T_int,
    "comparacao_dispositivos": T_comp,
    "parametros": T_tempo[T_tempo.familia == "Parâmetro"].merge(
        T_int[["desfecho", "p_interacao", "p_interacao_holm_familia", "p_grupo_pre"]], on="desfecho"),
    "sensibilidade": T_sens, "pendencias_alocacao": T_pend, "versoes": versoes,
}
with pd.ExcelWriter(xl, engine="openpyxl") as w:
    for nome, t in abas.items():
        t.to_excel(w, sheet_name=nome, index=False)
        ws = w.sheets[nome]
        for col in ws.columns:
            larg = max(len(str(c.value)) if c.value is not None else 0 for c in col[:60])
            ws.column_dimensions[col[0].column_letter].width = min(max(10, larg + 2), 70)
        ws.freeze_panes = "A2"

# ------------------------------------------------------------------ figuras
plt.rcParams.update({"font.family": "Arial", "font.size": 9, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.edgecolor": "#6b6b6b", "axes.linewidth": 0.8,
                     "xtick.color": "#3a3a3a", "ytick.color": "#3a3a3a", "axes.labelcolor": "#1f1f1f",
                     "axes.titlesize": 9.5, "axes.titleweight": "bold", "savefig.dpi": 300})
CINZA = "#3a3a3a"
GRADE = "#e6e6e6"


def fmt(x, nd=1):
    return f"{x:.{nd}f}".replace(".", ",").replace("-", "\u2212")


def salvar(fig, nome):
    fig.savefig(OUT / nome, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)


# Fig. 1 — médias estimadas do EMF_100
m = T_med[T_med.desfecho == "EMF_100"]
fig, ax = plt.subplots(figsize=(6.3, 4.2))
off = dict(zip(GRUPOS, [-0.09, -0.03, 0.03, 0.09]))
fim = []
for g in GRUPOS:
    s = m[m.grupo == g].set_index("tempo").loc[["PRE", "POS"]]
    x = np.array([0, 1]) + off[g]
    ax.errorbar(x, s.media, yerr=[s.media - s.ic_inf, s.ic_sup - s.media], color=CORES[g], marker=MARCAS[g],
                ms=6, lw=2, capsize=3, elinewidth=1.2, mec="white", mew=0.8, label=g)
    fim.append((g, s.media.iloc[1]))
fim.sort(key=lambda t: t[1])
ys = [v for _, v in fim]
for i in range(1, len(ys)):
    ys[i] = max(ys[i], ys[i - 1] + 0.9)
for (g, v), yy in zip(fim, ys):
    ax.text(1.17, yy, g, color=CINZA, va="center", fontsize=8.5)
    ax.plot([1 + off[g] + 0.03, 1.155], [v, yy], color=CORES[g], lw=0.8)
ax.set_xticks([0, 1], ["Pré", "Pós (16 semanas)"])
ax.set_xlim(-0.3, 1.4)
ax.set_ylabel("EMF (0–100), média estimada e IC 95%")
ax.yaxis.grid(True, color=GRADE, lw=0.6)
ax.set_axisbelow(True)
ax.axhline(50, color="#9c9c9c", lw=0.8, ls=(0, (3, 3)))
ax.legend(frameon=False, ncol=4, loc="upper center", bbox_to_anchor=(0.45, 1.1), fontsize=8.5)
salvar(fig, "Fig1_EMF100_medias_estimadas_GEE.png")

# Fig. 2 — variação dos subescores por grupo
fig, axs = plt.subplots(1, 4, figsize=(9.2, 3.2), sharey=True)
for ax, (dom, sub) in zip(axs, DOMINIOS.items()):
    v = T_var[T_var.desfecho == sub].set_index("grupo").loc[GRUPOS]
    yy = np.arange(len(GRUPOS))[::-1]
    for y_, g in zip(yy, GRUPOS):
        r = v.loc[g]
        ax.plot([r.ic_inf, r.ic_sup], [y_, y_], color=CORES[g], lw=2, solid_capstyle="round")
        ax.plot(r.variacao, y_, marker=MARCAS[g], color=CORES[g], ms=7, mec="white", mew=0.8)
    ax.axvline(0, color="#9c9c9c", lw=0.9)
    ax.set_title(dom)
    ax.xaxis.grid(True, color=GRADE, lw=0.6)
    ax.set_axisbelow(True)
    ax.set_xlabel("Variação pós − pré (z)")
axs[0].set_yticks(yy, GRUPOS)
salvar(fig, "Fig2_variacao_subescores_por_grupo.png")


def floresta(ax, tab, col, lo, hi, rotulos, cor="#257de0", anot=None):
    yy = np.arange(len(tab))[::-1]
    for y_, (_, r) in zip(yy, tab.iterrows()):
        ax.plot([r[lo], r[hi]], [y_, y_], color=cor, lw=2, solid_capstyle="round")
        ax.plot(r[col], y_, "o", color=cor, ms=6.5, mec="white", mew=0.8)
    ax.axvline(0, color="#9c9c9c", lw=0.9)
    ax.set_yticks(yy, rotulos)
    ax.xaxis.grid(True, color=GRADE, lw=0.6)
    ax.set_axisbelow(True)
    if anot is not None:
        for y_, a in zip(yy, anot):
            ax.text(1.02, y_, a, transform=ax.get_yaxis_transform(), va="center", fontsize=7.8, color=CINZA)
    return yy


def p_txt(p):
    return "p < 0,001" if p < 0.001 else f"p = {p:.3f}".replace(".", ",")


# Fig. 3 — diferença da variação entre pares no EMF_100
c = T_comp[(T_comp.desfecho == "EMF_100") & T_comp.contraste.str.startswith("Diferença da variação")]
fig, ax = plt.subplots(figsize=(6.3, 3.4))
floresta(ax, c, "diferenca", "ic_inf", "ic_sup", [p.replace(" − ", " vs. ") for p in c.par],
         anot=[f"{fmt(r.diferenca, 1)} ({fmt(r.ic_inf, 1)} a {fmt(r.ic_sup, 1)}); Holm {p_txt(r.p_holm_6pares)}"
               for _, r in c.iterrows()])
ax.set_xlabel("Diferença na variação pós − pré do EMF (pontos), IC 95%")
salvar(fig, "Fig3_EMF100_comparacao_dispositivos.png")

# Fig. 4 — efeito do tempo nos 12 parâmetros (padronizado)
t = T_tempo[T_tempo.familia == "Parâmetro"]
fig, ax = plt.subplots(figsize=(6.3, 4.8))
yy = floresta(ax, t, "ef_padronizado", "ef_ic_inf", "ef_ic_sup",
              [f"{ROT[y]} ({UNI[y]})" for y in t.desfecho],
              anot=[f"Holm {p_txt(p)}" for p in t.p_holm_familia])
for i, lim in enumerate([2.5, 5.5, 8.5]):
    ax.axhline(len(t) - 1 - lim, color=GRADE, lw=1.2)
ax.set_xlabel("Variação pós − pré ÷ DP do pré (IC 95%)")
salvar(fig, "Fig4_parametros_efeito_tempo_padronizado.png")

# Fig. 5 — variação de cada parâmetro por grupo (unidade original)
fig, axs = plt.subplots(4, 3, figsize=(8.6, 9.6), sharey=True)
for ax, v in zip(axs.flat, VARS):
    s = T_var[T_var.desfecho == v].set_index("grupo").loc[GRUPOS]
    yy = np.arange(len(GRUPOS))[::-1]
    for y_, g in zip(yy, GRUPOS):
        r = s.loc[g]
        ax.plot([r.ic_inf, r.ic_sup], [y_, y_], color=CORES[g], lw=2, solid_capstyle="round")
        ax.plot(r.variacao, y_, marker=MARCAS[g], color=CORES[g], ms=6, mec="white", mew=0.8)
    ax.axvline(0, color="#9c9c9c", lw=0.9)
    ax.set_title(f"{P.loc[v, 'rotulo']}\n({P.loc[v, 'unidade']})", fontsize=8.3)
    ax.xaxis.grid(True, color=GRADE, lw=0.6)
    ax.set_axisbelow(True)
    ax.tick_params(axis="x", labelsize=7.5)
    ax.set_yticks(yy, GRUPOS)
fig.supxlabel("Variação pós − pré estimada (IC 95%), na unidade do parâmetro", fontsize=9)
fig.tight_layout()
salvar(fig, "Fig5_parametros_variacao_por_grupo.png")

# Fig. 6 — diferença da variação entre pares, 12 parâmetros, padronizada
fig, axs = plt.subplots(4, 3, figsize=(8.6, 10.2), sharey=True)
for ax, v in zip(axs.flat, VARS):
    c = T_comp[(T_comp.desfecho == v) & T_comp.contraste.str.startswith("Diferença da variação")]
    floresta(ax, c, "dif_padronizada", "dp_inf", "dp_sup", [p.replace(" − ", " vs. ") for p in c.par])
    for (_, r), y_ in zip(c.iterrows(), np.arange(len(c))[::-1]):
        if r.p_holm_6pares < 0.05:
            ax.text(r.dp_sup, y_, " *", color=CINZA, fontsize=10, va="center", fontweight="bold")
    ax.set_title(P.loc[v, "rotulo"], fontsize=8.3)
    ax.tick_params(axis="both", labelsize=7.3)
fig.supxlabel("Diferença na variação pós − pré entre os grupos ÷ DP do pré (IC 95%)", fontsize=9)
fig.tight_layout()
salvar(fig, "Fig6_parametros_comparacao_dispositivos.png")

# ------------------------------------------------------------------ pickle para os documentos
for y in R:
    R[y].pop("res2", None)
with open(OUT / "resultados.pkl", "wb") as f:
    pickle.dump(dict(T_tempo=T_tempo, T_med=T_med, T_var=T_var, T_int=T_int, T_comp=T_comp, T_sens=T_sens,
                     T_fluxo=T_fluxo, T_fluxo_extra=T_fluxo_extra, T_compos=T_compos, T_desc=T_desc,
                     T_conf=T_conf, T_ref=T_ref, T_pend=T_pend, versoes=versoes, P=P, DESFECHOS=DESFECHOS,
                     d=d), f)
print("Concluído:", xl)
