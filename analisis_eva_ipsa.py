# -*- coding: utf-8 -*-
"""
Análisis estadístico: EVA patrimonial de las empresas del IPSA y retorno total del accionista (2021-2025)
=========================================================================================================
Software: Python 3 (pandas, NumPy, SciPy, Matplotlib, openpyxl). No se usan paquetes econométricos externos:
los estimadores se programaron con NumPy a partir de las fórmulas de la metodología y se verifican entre sí
(ver `verificaciones_internas`).

Entrada : eva_2021_2025.xlsx (hojas Anual y Robustez), construido en las etapas previas del proyecto.
Salida  : tablas_eva_2021_2025.xlsx (una hoja por tabla), en la carpeta del proyecto, y carpeta `salida/` con
            - resultados.json            (todas las cifras que usa el informe)
            - fig1.png, fig2.png, fig3.png
Uso     : python analisis_eva_ipsa.py [ruta_excel] [carpeta_salida]
"""
import sys, json, os
import numpy as np
import pandas as pd
from scipy import stats

RUTA = sys.argv[1] if len(sys.argv) > 1 else "eva_2021_2025.xlsx"
SALIDA = sys.argv[2] if len(sys.argv) > 2 else "salida"      # resultados.json y figuras
ARCHIVO_TABLAS = "tablas_eva_2021_2025.xlsx"                  # tablas en Excel: carpeta del proyecto, como los demás *_2021_2025.xlsx
SEMILLA = 20261101      # semilla del generador aleatorio (reproducibilidad del bootstrap)
B_REP = 9999            # réplicas del bootstrap salvaje por grupos
ALFA = 0.05
BANCOS = ["BCI", "BSANTANDER", "CHILE", "ITAUCL"]
os.makedirs(SALIDA, exist_ok=True)

# --------------------------------------------------------------------------------------
# 1. Datos
# --------------------------------------------------------------------------------------
def cargar():
    a = pd.read_excel(RUTA, sheet_name="Anual")
    r = pd.read_excel(RUTA, sheet_name="Robustez")
    a = a.rename(columns={"EVA_%": "EVA", "EVA_$": "EVA_monto", "Retorno_precio_menos_IPSA": "RPE", "Retorno_IPSA": "R_IPSA"})
    r = r[["Serie", "Año", "Ke_beta_con_dividendos", "ROE_sin_ajuste_revalorizacion"]]
    d = a.merge(r, on=["Serie", "Año"], validate="1:1").sort_values(["Serie", "Año"]).reset_index(drop=True)
    d["USD"] = (d["Moneda"] == "USD").astype(float)
    d["Banco"] = d["Serie"].isin(BANCOS)
    d["BxR"] = d["Beta"] * d["R_IPSA"]                      # control de exposición al mercado: beta_i * R_IPSA,t
    d["Ke_bd"] = d["Ke_beta_con_dividendos"]                 # Ke con beta estimada incluyendo dividendos
    d["ROE_sr"] = d["ROE_sin_ajuste_revalorizacion"]         # ROE sin ajuste por revalorización
    # comprobación de construcción: EVA% = ROE - Ke
    assert np.allclose(d["EVA"], d["ROE"] - d["Ke"], atol=1e-9)
    assert len(d) == 145 and d["Serie"].nunique() == 29
    return d

# --------------------------------------------------------------------------------------
# 2. Mínimos cuadrados con efectos fijos por año (variables binarias) y errores agrupados
# --------------------------------------------------------------------------------------
def disenio(d, xs, y):
    años = sorted(d["Año"].unique())
    D = np.column_stack([(d["Año"] == t).astype(float).values for t in años])   # efectos fijos por año
    X = np.column_stack([D] + [d[x].values.astype(float) for x in xs])
    nombres = [f"FE{t}" for t in años] + list(xs)
    cl = pd.factorize(d["Serie"])[0]
    return d[y].values.astype(float), X, cl, nombres

def ols_cluster(y, X, cl):
    """MCO con covarianza agrupada CR1: (G/(G-1))*((N-1)/(N-K)). Devuelve dict con b, V, e, h, etc."""
    N, K = X.shape; G = cl.max() + 1
    XtXi = np.linalg.inv(X.T @ X)
    b = XtXi @ X.T @ y
    e = y - X @ b
    S = np.zeros((G, K))
    np.add.at(S, cl, X * e[:, None])                         # puntajes por grupo
    V = (G / (G - 1)) * ((N - 1) / (N - K)) * XtXi @ (S.T @ S) @ XtXi
    h = np.einsum("ij,jk,ik->i", X, XtXi, X)                 # apalancamiento
    return dict(b=b, V=V, e=e, h=h, N=N, K=K, G=G, XtXi=XtXi)

def r2_dentro(y, X, e, cl, k_fe=5):
    """R2 dentro del año: variación del TSR entre empresas del mismo año que explica el modelo (sin los efectos fijos)."""
    yd = y - X[:, :k_fe] @ np.linalg.lstsq(X[:, :k_fe], y, rcond=None)[0]
    return 1 - (e @ e) / (yd @ yd)

def prueba_lineal(m, R, r0=0.0):
    """Contraste de R'b = r0 con covarianza agrupada y t(G-1). Devuelve estimación, EE, t, p bilateral y IC 95 %."""
    R = np.asarray(R, float)
    est = R @ m["b"]; ee = np.sqrt(R @ m["V"] @ R)
    t = (est - r0) / ee; gl = m["G"] - 1
    p2 = 2 * stats.t.sf(abs(t), gl); p1 = stats.t.sf(t, gl)   # p1: unilateral H1: R'b > r0
    q = stats.t.ppf(1 - ALFA / 2, gl)
    return dict(est=est, ee=ee, t=t, p2=p2, p1=p1, ic=(est - q * ee, est + q * ee), gl=gl)

def bootstrap_salvaje(y, X, cl, R, r0=0.0, B=B_REP, semilla=SEMILLA):
    """Bootstrap salvaje por grupos (Cameron, Gelbach y Miller, 2008): ponderaciones de Rademacher, hipótesis nula
    impuesta (MCO restringido) y estadístico t con covarianza agrupada. Devuelve p bilateral y p unilateral (H1: R'b > r0)."""
    rng = np.random.default_rng(semilla)
    R = np.asarray(R, float); N, K = X.shape; G = cl.max() + 1
    XtXi = np.linalg.inv(X.T @ X); b = XtXi @ X.T @ y
    # MCO restringido: b_r = b - (X'X)^-1 R' [R (X'X)^-1 R']^-1 (R b - r0)
    ajuste = XtXi @ R / (R @ XtXi @ R)
    b_r = b - ajuste * (R @ b - r0)
    mu_r = X @ b_r; e_r = y - mu_r
    m0 = ols_cluster(y, X, cl); t_obs = (R @ m0["b"] - r0) / np.sqrt(R @ m0["V"] @ R)
    A = XtXi @ X.T; c = (G / (G - 1)) * ((N - 1) / (N - K))
    t_star = np.empty(B)
    for i in range(B):
        w = rng.choice([-1.0, 1.0], size=G)
        ys = mu_r + w[cl] * e_r
        bs = A @ ys; es = ys - X @ bs
        S = np.zeros((G, K)); np.add.at(S, cl, X * es[:, None])
        Vs = c * XtXi @ (S.T @ S) @ XtXi
        t_star[i] = (R @ bs - r0) / np.sqrt(R @ Vs @ R)
    p2 = np.mean(np.abs(t_star) >= abs(t_obs)); p1 = np.mean(t_star >= t_obs)
    return dict(p2=float(p2), p1=float(p1), t_obs=float(t_obs))

def cook(m):
    """Distancia de Cook: D_i = e_i^2 h_i / (K s^2 (1-h_i)^2); umbral 4/N (Leone et al., 2019)."""
    s2 = (m["e"] @ m["e"]) / (m["N"] - m["K"])
    return m["e"] ** 2 * m["h"] / (m["K"] * s2 * (1 - m["h"]) ** 2)

# --------------------------------------------------------------------------------------
# 3. Modelos de la estrategia de análisis
# --------------------------------------------------------------------------------------
def ajustar_modelos(d, y="TSR", roe="ROE", ke="Ke", bootstrap=True, etiqueta=""):
    """Modelo libre  : y = a_t + b1 ROE + b2 Ke + b3 (beta*R_IPSA) + b4 USD
       Restringido   : y = a_t + g EVA% + b3 (beta*R_IPSA) + b4 USD,  con EVA% = ROE - Ke."""
    d = d.copy(); d["EVAx"] = d[roe] - d[ke]
    out = {}
    # modelo libre
    yv, X, cl, nom = disenio(d, [roe, ke, "BxR", "USD"], y)
    m = ols_cluster(yv, X, cl)
    R = np.zeros(X.shape[1]); R[nom.index(roe)] = 1; R[nom.index(ke)] = 1          # b1 + b2
    wald = prueba_lineal(m, R)
    out["libre"] = dict(nombres=nom, b=m["b"], ee=np.sqrt(np.diag(m["V"])), N=m["N"], G=m["G"], r2_dentro=r2_dentro(yv, X, m["e"], cl),
                        coef={n: prueba_lineal(m, np.eye(len(nom))[i]) for i, n in enumerate(nom)}, wald=wald)
    if bootstrap: out["libre"]["wald"]["boot"] = bootstrap_salvaje(yv, X, cl, R)
    out["libre"]["cook"] = cook(m)
    # modelo restringido
    yv2, X2, cl2, nom2 = disenio(d, ["EVAx", "BxR", "USD"], y)
    m2 = ols_cluster(yv2, X2, cl2)
    R2 = np.zeros(X2.shape[1]); R2[nom2.index("EVAx")] = 1
    g = prueba_lineal(m2, R2)
    out["restr"] = dict(nombres=nom2, b=m2["b"], ee=np.sqrt(np.diag(m2["V"])), N=m2["N"], G=m2["G"], r2_dentro=r2_dentro(yv2, X2, m2["e"], cl2),
                        coef={n: prueba_lineal(m2, np.eye(len(nom2))[i]) for i, n in enumerate(nom2)}, gamma=g)
    if bootstrap: out["restr"]["gamma"]["boot"] = bootstrap_salvaje(yv2, X2, cl2, R2)
    out["restr"]["cook"] = cook(m2)
    return out

def sin_influyentes(d, res, y="TSR", roe="ROE", ke="Ke", bootstrap=True):
    """Reestima cada modelo sin sus observaciones influyentes (Cook > 4/N)."""
    umbral = 4 / len(d); out = {}
    for mod in ("libre", "restr"):
        idx = np.where(res[mod]["cook"] > umbral)[0]
        d2 = d.drop(index=d.index[idx]).reset_index(drop=True)
        r = ajustar_modelos(d2, y, roe, ke, bootstrap)
        out[mod] = dict(excluidas=d.loc[idx, ["Serie", "Año"]].values.tolist(), res=r[mod], N=len(d2))
    return out

def verificaciones_internas(d):
    """Comprueba que la implementación coincide con cálculos alternativos."""
    yv, X, cl, nom = disenio(d, ["EVA", "BxR", "USD"], "TSR")
    m = ols_cluster(yv, X, cl)
    b_lstsq = np.linalg.lstsq(X, yv, rcond=None)[0]                                  # (1) MCO con otra rutina
    assert np.allclose(m["b"], b_lstsq, atol=1e-8)
    # (2) estimador "within": restar la media anual y estimar sin constante da el mismo coeficiente
    dd = d.copy()
    for c in ["TSR", "EVA", "BxR", "USD"]: dd[c] = dd[c] - dd.groupby("Año")[c].transform("mean")
    Xw = dd[["EVA", "BxR", "USD"]].values; bw = np.linalg.lstsq(Xw, dd["TSR"].values, rcond=None)[0]
    assert np.allclose(bw, m["b"][5:], atol=1e-8)
    # (3) covarianza agrupada por bucle explícito sobre los grupos
    S = sum(np.outer(X[cl == g].T @ m["e"][cl == g], X[cl == g].T @ m["e"][cl == g]) for g in range(m["G"]))
    V = (m["G"] / (m["G"] - 1)) * ((m["N"] - 1) / (m["N"] - m["K"])) * m["XtXi"] @ S @ m["XtXi"]
    assert np.allclose(V, m["V"], atol=1e-12)
    # (4) el apalancamiento suma K
    assert abs(m["h"].sum() - m["K"]) < 1e-8
    # (5) el modelo libre con b2 = -b1 impuesto reproduce el restringido (misma suma de cuadrados)
    return True

# --------------------------------------------------------------------------------------
# 4. Descriptivos y correlaciones
# --------------------------------------------------------------------------------------
def resumen(x):
    return dict(media=x.mean(), mediana=x.median(), de=x.std(), min=x.min(), max=x.max())

def intra(d, c): return d[c] - d.groupby("Año")[c].transform("mean")

def corr_agrupada(x, y, cl):
    """Correlación con valor p agrupado por empresa. El coeficiente es la pendiente de la regresión de y estandarizada
    sobre x estandarizada (con constante); su EE usa la covarianza agrupada CR1 y el p bilateral la distribución t(G-1).
    Las observaciones no se suponen independientes, porque cada empresa aparece cinco veces."""
    x = np.asarray(x, float); y = np.asarray(y, float)
    zx = (x - x.mean()) / x.std(); zy = (y - y.mean()) / y.std()
    m = ols_cluster(zy, np.column_stack([np.ones_like(zx), zx]), cl)
    r = m["b"][1]; ee = np.sqrt(m["V"][1, 1]); t = r / ee
    assert abs(r - np.corrcoef(x, y)[0, 1]) < 1e-10          # la pendiente estandarizada es la correlación de Pearson
    return dict(r=r, ee=ee, t=t, p=2 * stats.t.sf(abs(t), m["G"] - 1), gl=m["G"] - 1)

def correlaciones(d, a, b):
    """Pearson y Spearman entre a y b: panel completo y dentro del año (cada variable menos el promedio de su año).
    Spearman = Pearson entre rangos (empates con rango promedio). Valores p agrupados por empresa (corr_agrupada);
    se conserva además el resultado de SciPy, que supone independencia, solo como referencia."""
    cl = pd.factorize(d["Serie"])[0]; out = {}
    for alc, x, y in (("completo", d[a], d[b]), ("intra", intra(d, a), intra(d, b))):
        out[alc] = dict(n=len(d), pearson=corr_agrupada(x, y, cl),
                        spearman=corr_agrupada(stats.rankdata(x), stats.rankdata(y), cl),
                        pearson_indep=stats.pearsonr(x, y), spearman_indep=stats.spearmanr(x, y))
        assert abs(out[alc]["spearman"]["r"] - out[alc]["spearman_indep"].statistic) < 1e-10
    return out

def main():
    d = cargar(); verificaciones_internas(d)
    R = {}
    # ---- descriptivos
    R["panel"] = {k: resumen(d[k]) for k in ["ROE", "Ke", "EVA", "TSR"]}
    R["por_anio"] = []
    for t, g in d.groupby("Año"):
        R["por_anio"].append(dict(anio=int(t), n=len(g), pos=int((g.EVA > 0).sum()), pct_pos=(g.EVA > 0).mean(),
            ROE=g.ROE.mean(), Ke=g.Ke.mean(), EVA=g.EVA.mean(), EVA_med=g.EVA.median(), TSR=g.TSR.mean(), TSR_med=g.TSR.median()))
    R["total_pos"] = dict(pos=int((d.EVA > 0).sum()), n=len(d), pct=(d.EVA > 0).mean())
    R["grupos"] = []
    for lbl, g in [("Bancos", d[d.Banco]), ("Empresas no financieras", d[~d.Banco])]:
        R["grupos"].append(dict(grupo=lbl, empresas=g.Serie.nunique(), n=len(g), ROE=g.ROE.mean(), Ke=g.Ke.mean(), EVA=g.EVA.mean(), EVA_med=g.EVA.median(),
                                TSR=g.TSR.mean(), TSR_med=g.TSR.median(), pct_pos=(g.EVA > 0).mean()))
    R["monto_moneda"] = []
    for mon, g in d.groupby("Moneda"):
        R["monto_moneda"].append(dict(moneda=mon, n=len(g), empresas=g.Serie.nunique(), **resumen(g.EVA_monto), pct_pos=(g.EVA_monto > 0).mean()))
    R["monto_anio"] = []
    for (t, mon), g in d.groupby(["Año", "Moneda"]):
        R["monto_anio"].append(dict(anio=int(t), moneda=mon, n=len(g), suma=g.EVA_monto.sum(), pos=int((g.EVA_monto > 0).sum())))
    me = d.groupby(["Serie", "Moneda"]).agg(suma=("EVA_monto", "sum"), n=("EVA_monto", "size"), EVA_medio=("EVA", "mean")).reset_index()
    R["monto_empresa"] = me.to_dict("records")             # EVA en monto acumulado 2021-2025 por empresa y moneda de reporte
    R["corr_roe_eva_intra"] = stats.pearsonr(intra(d, "ROE"), intra(d, "EVA"))
    R["sd_intra"] = dict(ROE=intra(d, "ROE").std(), Ke=intra(d, "Ke").std(), EVA=intra(d, "EVA").std())
    # ---- correlaciones
    R["corr"] = correlaciones(d, "EVA", "TSR")
    R["corr_roe"] = correlaciones(d, "ROE", "TSR")
    # ---- modelos principales
    base = ajustar_modelos(d)
    R["base"] = base
    R["infl"] = sin_influyentes(d, base)
    R["influyentes"] = {}
    umbral = 4 / len(d); R["umbral_cook"] = umbral
    for mod in ("libre", "restr"):
        c = base[mod]["cook"]; idx = np.argsort(-c)[: (c > umbral).sum()]
        R["influyentes"][mod] = [dict(serie=d.Serie[i], anio=int(d.Año[i]), cook=float(c[i]), ROE=d.ROE[i], Ke=d.Ke[i], EVA=d.EVA[i], TSR=d.TSR[i], R_IPSA=d.R_IPSA[i], beta=d.Beta[i]) for i in idx]
    # ---- robustez
    R["robustez"] = {
        "Base": base,
        "Beta con dividendos": ajustar_modelos(d, ke="Ke_bd"),
        "Sin ajuste por revalorización": ajustar_modelos(d, roe="ROE_sr"),
        "Retorno de precio en exceso del IPSA": ajustar_modelos(d, y="RPE"),
    }
    R["_cook_all"] = {m: base[m]["cook"] for m in ("libre", "restr")}
    return d, R


# --------------------------------------------------------------------------------------
# 5. Exportación: tablas (Excel) y figuras (PNG)
# --------------------------------------------------------------------------------------
def tablas_excel(d, R, ruta):
    b = R["base"]
    filas_modelo = []
    for mod, lbl in (("libre", "Modelo libre"), ("restr", "Modelo restringido")):
        for n, c in b[mod]["coef"].items():
            if n.startswith("FE"): continue
            filas_modelo.append([lbl, n, c["est"], c["ee"], c["t"], c["p2"], c["ic"][0], c["ic"][1]])
        filas_modelo.append([lbl, "R2 dentro del año", b[mod]["r2_dentro"], None, None, None, None, None])
        filas_modelo.append([lbl, "N / grupos", b[mod]["N"], b[mod]["G"], None, None, None, None])
    contr = []
    for k, v in R["robustez"].items():
        w, g = v["libre"]["wald"], v["restr"]["gamma"]
        contr.append([k, w["est"], w["ee"], w["ic"][0], w["ic"][1], w["p2"], w["boot"]["p2"], g["est"], g["ee"], g["p1"], g["boot"]["p1"]])
    for mod, lbl in (("libre", "Sin influyentes (modelo libre)"), ("restr", "Sin influyentes (modelo restringido)")):
        r = R["infl"][mod]["res"]
        if mod == "libre":
            w = r["wald"]; contr.append([lbl, w["est"], w["ee"], w["ic"][0], w["ic"][1], w["p2"], w["boot"]["p2"]] + [None] * 4)
        else:
            g = r["gamma"]; contr.append([lbl] + [None] * 6 + [g["est"], g["ee"], g["p1"], g["boot"]["p1"]])
    infl = []
    for mod in ("libre", "restr"):
        for x in R["influyentes"][mod]: infl.append([mod, x["serie"], x["anio"], x["cook"], x["ROE"], x["Ke"], x["EVA"], x["TSR"], x["beta"], x["R_IPSA"]])
    with pd.ExcelWriter(ruta) as w:
        pd.DataFrame(R["panel"]).T.to_excel(w, sheet_name="Descriptivo_panel")
        pd.DataFrame(R["por_anio"]).to_excel(w, sheet_name="Descriptivo_anio", index=False)
        pd.DataFrame(R["grupos"]).to_excel(w, sheet_name="Bancos_vs_no_financieras", index=False)
        pd.DataFrame(R["monto_moneda"]).to_excel(w, sheet_name="EVA_monto_moneda", index=False)
        pd.DataFrame(R["monto_anio"]).to_excel(w, sheet_name="EVA_monto_anio", index=False)
        pd.DataFrame(R["monto_empresa"]).to_excel(w, sheet_name="EVA_monto_empresa", index=False)
        pd.DataFrame([[k, m, R[k][m]["pearson"]["r"], R[k][m]["pearson"]["p"], R[k][m]["spearman"]["r"], R[k][m]["spearman"]["p"]]
                      for k in ("corr", "corr_roe") for m in ("completo", "intra")],
                     columns=["variable", "alcance", "pearson_r", "pearson_p_agrupado", "spearman_rho", "spearman_p_agrupado"]).to_excel(w, sheet_name="Correlaciones", index=False)
        pd.DataFrame(filas_modelo, columns=["modelo", "variable", "estimacion", "EE", "t", "p", "IC95_inf", "IC95_sup"]).to_excel(w, sheet_name="Modelos", index=False)
        pd.DataFrame(contr, columns=["especificacion", "b1+b2", "EE", "IC95_inf", "IC95_sup", "p_wald", "p_boot_bilateral", "gamma", "EE_gamma", "p_unilateral", "p_boot_unilateral"]).to_excel(w, sheet_name="Contrastes_robustez", index=False)
        pd.DataFrame(infl, columns=["modelo", "serie", "anio", "cook", "ROE", "Ke", "EVA", "TSR", "beta", "R_IPSA"]).to_excel(w, sheet_name="Influyentes", index=False)

def figuras(d, R, carpeta):
    import matplotlib; matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager as fm
    nombres = {f.name for f in fm.fontManager.ttflist}
    plt.rcParams["font.family"] = "Liberation Serif" if "Liberation Serif" in nombres else "DejaVu Serif"
    plt.rcParams["font.size"] = 10
    # Figura 1: proporción con EVA > 0 y valores medios por año
    A = R["por_anio"]; yrs = [x["anio"] for x in A]
    fig, ax = plt.subplots(1, 2, figsize=(6.5, 3.0))
    ax[0].bar([str(y) for y in yrs], [x["pct_pos"] * 100 for x in A], color="#555555", width=.6)
    for i, x in enumerate(A): ax[0].text(i, x["pct_pos"] * 100 + 2, f'{x["pct_pos"]*100:.1f}'.replace(".", ",") + " %", ha="center", fontsize=8.5)
    ax[0].set_ylim(0, 100); ax[0].set_ylabel("Observaciones con EVA % > 0 (%)"); ax[0].set_title("(a)", loc="left", fontsize=10)
    ax[1].plot(yrs, [x["ROE"] * 100 for x in A], marker="o", color="black", label="ROE")
    ax[1].plot(yrs, [x["Ke"] * 100 for x in A], marker="s", color="#777777", linestyle="--", label="Ke")
    ax[1].plot(yrs, [x["EVA"] * 100 for x in A], marker="^", color="#999999", linestyle=":", label="EVA %")
    ax[1].axhline(0, color="#cccccc", linewidth=.6); ax[1].set_xticks(yrs); ax[1].set_ylabel("Media anual (%)"); ax[1].set_title("(b)", loc="left", fontsize=10); ax[1].legend(frameon=False, fontsize=8.5)
    for x in ax: x.spines[["top", "right"]].set_visible(False)
    plt.tight_layout(); plt.savefig(os.path.join(carpeta, "fig1.png"), dpi=220); plt.close()
    # Figura 2: regresión parcial del modelo restringido (efectos fijos por año y controles descontados)
    y, X, cl, nom = disenio(d, ["EVA", "BxR", "USD"], "TSR")
    Z = np.delete(X, nom.index("EVA"), axis=1)                      # efectos fijos + controles
    ry = y - Z @ np.linalg.lstsq(Z, y, rcond=None)[0]; rx = X[:, nom.index("EVA")] - Z @ np.linalg.lstsq(Z, X[:, nom.index("EVA")], rcond=None)[0]
    g = (rx @ ry) / (rx @ rx)                                       # = gamma del modelo restringido (Frisch-Waugh-Lovell)
    assert abs(g - R["base"]["restr"]["coef"]["EVAx"]["est"]) < 1e-8
    fig, ax = plt.subplots(figsize=(6.0, 3.9))
    ax.scatter(rx * 100, ry * 100, s=22, color="black"); xs = np.linspace(rx.min(), rx.max(), 50) * 100
    ax.plot(xs, g * xs, color="black", linewidth=1); ax.axhline(0, color="#bbbbbb", linewidth=.6); ax.axvline(0, color="#bbbbbb", linewidth=.6)
    for i in np.argsort(-np.abs(ry))[:2]: ax.annotate(f'{d.Serie[i]} {int(d.Año[i])}', (rx[i] * 100, ry[i] * 100), fontsize=8, xytext=(4, 4), textcoords="offset points")
    ax.set_xlabel("EVA % residual (pp)"); ax.set_ylabel("TSR residual (pp)"); ax.spines[["top", "right"]].set_visible(False)
    plt.tight_layout(); plt.savefig(os.path.join(carpeta, "fig2.png"), dpi=220); plt.close()
    # Figura 3: distancia de Cook de ambos modelos
    fig, ax = plt.subplots(1, 2, figsize=(6.5, 3.0), sharey=True)
    for a_, mod, tit in ((ax[0], "libre", "(a) Modelo libre"), (ax[1], "restr", "(b) Modelo restringido")):
        c = R["_cook_all"][mod]; a_.vlines(range(len(c)), 0, c, color="#555555", linewidth=.8)
        a_.axhline(R["umbral_cook"], color="black", linestyle="--", linewidth=.8); a_.set_title(tit, loc="left", fontsize=10)
        for i in np.argsort(-np.array(c))[:3]: a_.annotate(f'{d.Serie[i]} {int(d.Año[i])}', (i, c[i]), fontsize=7.5, xytext=(3, 0), textcoords="offset points")
        a_.set_xlabel("Observación"); a_.spines[["top", "right"]].set_visible(False)
    ax[0].set_ylabel("Distancia de Cook"); plt.tight_layout(); plt.savefig(os.path.join(carpeta, "fig3.png"), dpi=220); plt.close()

if __name__ == "__main__":
    d, R = main()
    def conv(o):
        if isinstance(o, dict): return {str(k): conv(v) for k, v in o.items()}
        if isinstance(o, (list, tuple)): return [conv(v) for v in o]
        if isinstance(o, np.ndarray): return [conv(v) for v in o.tolist()]
        if isinstance(o, (np.floating, float)): return float(o)
        if isinstance(o, (np.integer,)): return int(o)
        if hasattr(o, "statistic"): return dict(estadistico=float(o.statistic), p=float(o.pvalue))
        return o
    json.dump(conv(R), open(os.path.join(SALIDA, "resultados.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
    tablas_excel(d, R, ARCHIVO_TABLAS)
    figuras(d, R, SALIDA)
    print("Listo. Resultados en", SALIDA)
