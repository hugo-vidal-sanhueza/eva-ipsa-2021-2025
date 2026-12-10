"""
EVA de patrimonio de las empresas del IPSA, 2021-2025 (Semillero FAN 2026).

Script consolidado: lee los Excel de la etapa de datos y calcula, por empresa y año,
ROE, costo del patrimonio (CAPM), EVA (% y $) y el retorno total al accionista del año.

Metodología:
    ROE_t   = U*_t / Pat_promedio_t
              U*_t           = utilidad atribuible a la controladora (en Falabella y Mallplaza,
                               sin la revalorización de propiedades de inversión neta de impuesto
                               diferido; criterio EPRA Earnings)
              Pat_promedio_t = (patrimonio controladora cierre t-1 + cierre t) / 2
    Ke_t    = Rf_t + beta × PR_t
              Rf_t (CLP) = BCP10 de enero de t - default spread de Chile de enero de t
              Rf_t (USD) = UST10 de enero de t
              PR_t       = prima total de Chile de Damodaran, edición de enero de t
              beta       = beta única 2021-2025, acción sin dividendos vs. IPSA de precios
    EVA%_t  = ROE_t - Ke_t
    EVA$_t  = EVA%_t × Pat_promedio_t  (= U*_t - Ke_t × Pat_promedio_t)
    TSR_t   = retorno total al accionista del año calendario t, con dividendos reinvertidos
              en la fecha ex-dividend: producto de (P_d + D_d) / P_d-1 en los días de t.
              Medida principal de desempeño.
    Retorno_precio_menos_IPSA_t = retorno de solo precio de la acción - retorno del IPSA de
              precios: exceso sobre el mercado medido sin dividendos en ambos lados (el IPSA
              disponible para 2021-2025 no incluye dividendos).

Muestra: 29 empresas. LATAM se excluye (patrimonio contable negativo o casi nulo).
Cada empresa-año se mide en su moneda de reporte (Enel Chile: CLP 2021-2024, USD 2025).

Requisitos:
    pip install -U pandas numpy openpyxl
    En la carpeta del proyecto deben estar:
      estados_financieros_2021_2025.xlsx, revalorizacion_2021_2025.xlsx, tasas_2021_2025.xlsx,
      damodaran_2021_2025.xlsx, betas_2021_2025.xlsx, precios_ipsa_2021_2025.xlsx,
      dividendos_bcs_2021_2025.xlsx, ipsa_2021_2025.xlsx

Uso:
    python calcular_eva.py
"""

from datetime import datetime

import numpy as np
import pandas as pd

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

ARCHIVO_ESTADOS = "estados_financieros_2021_2025.xlsx"
ARCHIVO_REVALORIZACION = "revalorizacion_2021_2025.xlsx"
ARCHIVO_TASAS = "tasas_2021_2025.xlsx"
ARCHIVO_DAMODARAN = "damodaran_2021_2025.xlsx"
ARCHIVO_BETAS = "betas_2021_2025.xlsx"
ARCHIVO_PRECIOS = "precios_ipsa_2021_2025.xlsx"
ARCHIVO_DIVIDENDOS = "dividendos_bcs_2021_2025.xlsx"
ARCHIVO_IPSA = "ipsa_2021_2025.xlsx"
ARCHIVO_SALIDA = "eva_2021_2025.xlsx"

AÑOS_EVA = [2021, 2022, 2023, 2024, 2025]
EXCLUIDAS = {"LTM": "Patrimonio contable negativo o casi nulo (reorganización Chapter 11)"}

BETA_PRINCIPAL = "Beta_sin_dividendos"
BETA_ROBUSTEZ = "Beta_con_dividendos"
TOLERANCIA = 1e-6


# ----------------------------------------------------------------------------
# 2. Lectura de insumos
# ----------------------------------------------------------------------------

def leer_insumos():
    estados = pd.read_excel(ARCHIVO_ESTADOS, sheet_name="Anual")
    revalorizacion = pd.read_excel(ARCHIVO_REVALORIZACION, sheet_name="Anual")
    tasas = pd.read_excel(ARCHIVO_TASAS, sheet_name="Anual")
    damodaran = pd.read_excel(ARCHIVO_DAMODARAN, sheet_name="Anual")
    betas = pd.read_excel(ARCHIVO_BETAS, sheet_name="Resumen").set_index("Serie")
    return estados, revalorizacion, tasas, damodaran, betas


def insumos_por_año(tasas: pd.DataFrame, damodaran: pd.DataFrame) -> pd.DataFrame:
    """Tasas y primas de enero de cada año, y la tasa libre de riesgo por moneda."""
    t = tasas.pivot(index="Año", columns="Serie", values="Tasa_decimal")
    f = tasas.pivot(index="Año", columns="Serie", values="Fecha_observacion")
    d = damodaran.set_index("Año")
    tabla = pd.DataFrame({
        "BCP10": t["BCP10"],
        "Fecha_BCP10": f["BCP10"],
        "Default_spread_Chile": d["Default_spread"],
        "Rf_CLP": t["BCP10"] - d["Default_spread"],
        "UST10": t["UST10"],
        "Fecha_UST10": f["UST10"],
        "Rf_USD": t["UST10"],
        "Prima_total_Chile": d["Prima_total"],
        "Fecha_edicion_Damodaran": d["Fecha_edicion"],
    }).reindex(AÑOS_EVA)
    tabla.index.name = "Año"
    return tabla


def retornos_anuales() -> pd.DataFrame:
    """TSR anual de cada acción (dividendos reinvertidos en la fecha ex) y retorno del IPSA."""
    diario = pd.read_excel(ARCHIVO_PRECIOS, sheet_name="Diario")
    diario["Fecha"] = pd.to_datetime(diario["Fecha"])
    precios = diario.pivot(index="Fecha", columns="Serie", values="Cierre").sort_index()

    eventos = pd.read_excel(ARCHIVO_DIVIDENDOS, sheet_name="Eventos")
    eventos = eventos[eventos["Tipo"] == "Dividendo en dinero"].copy()
    eventos["Fecha"] = pd.to_datetime(eventos["Fecha_ex_dividend"])
    dividendos = (eventos.groupby(["Fecha", "Serie"])["Dividendo_ajustado"].sum()
                  .unstack().reindex(index=precios.index, columns=precios.columns).fillna(0.0))

    # Precio con el último cierre disponible para no perder el retorno de días sin transacción.
    p = precios.ffill()
    factor = (p + dividendos) / p.shift(1)
    tsr = factor.groupby(factor.index.year).prod(min_count=1) - 1
    tsr_precio = p.groupby(p.index.year).last() / p.groupby(p.index.year).last().shift(1) - 1

    ipsa = pd.read_excel(ARCHIVO_IPSA, sheet_name="Diario")
    ipsa["Fecha"] = pd.to_datetime(ipsa["Fecha"])
    cierre_ipsa = ipsa.set_index("Fecha")["Cierre"].groupby(lambda f: f.year).last()
    r_ipsa = (cierre_ipsa / cierre_ipsa.shift(1) - 1).rename("Retorno_IPSA")

    salida = (tsr.stack().rename("TSR").to_frame()
              .join(tsr_precio.stack().rename("Retorno_precio")))
    salida.index.names = ["Año", "Serie"]
    salida = salida.reset_index().merge(r_ipsa.rename_axis("Año").reset_index(), on="Año", how="left")
    return salida[salida["Año"].isin(AÑOS_EVA)]


def eventos_de_capital() -> pd.DataFrame:
    """Emisiones de pago y canjes por empresa y año (afectan el TSR: no se ajustan)."""
    eventos = pd.read_excel(ARCHIVO_DIVIDENDOS, sheet_name="Eventos")
    eventos = eventos[eventos["Tipo"] != "Dividendo en dinero"].copy()
    eventos["Año"] = pd.to_datetime(eventos["Fecha_ex_dividend"]).dt.year
    return (eventos.groupby(["Serie", "Año"])["Descripcion"]
            .apply(lambda d: "; ".join(d.astype(str))).rename("Eventos_de_capital").reset_index())


# ----------------------------------------------------------------------------
# 3. Cálculo
# ----------------------------------------------------------------------------

def calcular(estados, revalorizacion, insumos, betas, mercado, capital):
    base = estados[~estados["Serie"].isin(EXCLUIDAS)].copy()

    ajuste = revalorizacion.set_index(["Serie", "Año"])
    base = base.merge(ajuste[["Utilidad_ajustada", "Efecto_neto"]].reset_index(),
                      on=["Serie", "Año"], how="left")
    base["Ajuste_revalorizacion"] = base["Efecto_neto"].fillna(0.0)
    base["Utilidad_para_ROE"] = base["Utilidad_ajustada"].fillna(base["Utilidad_controladora"])

    base["Patrimonio_promedio"] = (base["Patrimonio_inicio"] + base["Patrimonio_cierre"]) / 2
    base["ROE"] = base["Utilidad_para_ROE"] / base["Patrimonio_promedio"]

    base = base.merge(insumos.reset_index(), on="Año", how="left")
    base["Rf"] = np.where(base["Moneda"] == "USD", base["Rf_USD"], base["Rf_CLP"])
    base["Formula_Rf"] = np.where(base["Moneda"] == "USD", "UST10", "BCP10 - default spread")

    base["Beta"] = base["Serie"].map(betas[BETA_PRINCIPAL])
    base["PR"] = base["Prima_total_Chile"]
    base["Ke"] = base["Rf"] + base["Beta"] * base["PR"]
    base["EVA_%"] = base["ROE"] - base["Ke"]
    base["EVA_$"] = base["EVA_%"] * base["Patrimonio_promedio"]
    base["Crea_valor"] = np.where(base["EVA_%"] > 0, "Sí", "No")

    # Robustez: beta con dividendos y utilidad sin ajuste por revalorización.
    beta_rob = base["Serie"].map(betas[BETA_ROBUSTEZ])
    ke_rob = base["Rf"] + beta_rob * base["PR"]
    roe_sin_ajuste = base["Utilidad_controladora"] / base["Patrimonio_promedio"]
    base["Beta_con_dividendos"] = beta_rob
    base["Ke_beta_con_dividendos"] = ke_rob
    base["EVA_%_beta_con_dividendos"] = base["ROE"] - ke_rob
    base["ROE_sin_ajuste_revalorizacion"] = roe_sin_ajuste
    base["EVA_%_sin_ajuste_revalorizacion"] = roe_sin_ajuste - base["Ke"]
    base["EVA_$_sin_ajuste_revalorizacion"] = (roe_sin_ajuste - base["Ke"]) * base["Patrimonio_promedio"]

    base = base.merge(mercado, on=["Serie", "Año"], how="left")
    # Exceso sobre el mercado medido de forma simétrica: precio de la acción vs. IPSA de precios.
    base["Retorno_precio_menos_IPSA"] = base["Retorno_precio"] - base["Retorno_IPSA"]
    base = base.merge(capital, on=["Serie", "Año"], how="left")
    return base.sort_values(["Serie", "Año"]).reset_index(drop=True)


def controles(panel: pd.DataFrame) -> pd.DataFrame:
    filas = []
    for _, f in panel.iterrows():
        notas = []
        if any(pd.isna(f[c]) for c in ["ROE", "Ke", "EVA_%", "Beta", "Rf", "PR", "TSR"]):
            notas.append("Dato faltante")
        if f["Patrimonio_promedio"] <= 0:
            notas.append("Patrimonio promedio no positivo")
        identidad = f["EVA_$"] - (f["Utilidad_para_ROE"] - f["Ke"] * f["Patrimonio_promedio"])
        if not pd.isna(identidad) and abs(identidad) > TOLERANCIA * max(1, abs(f["EVA_$"])):
            notas.append("EVA$ no cumple U* - Ke × Patrimonio")
        if f["Estado"] != "OK":
            notas.append(f"Estado en estados_financieros: {f['Estado']}")
        if f["Ajuste_revalorizacion"] != 0:
            notas.append("Utilidad ajustada por revalorización (EPRA)")
        if isinstance(f.get("Eventos_de_capital"), str):
            notas.append("Evento de capital en el año: el TSR no lo ajusta")
        if f["Moneda"] == "USD" and f["Serie"] == "ENELCHILE":
            notas.append("Cambio de moneda funcional a USD en 2025")
        filas.append({
            "Serie": f["Serie"], "Año": f["Año"], "Moneda": f["Moneda"],
            "Identidad_EVA$": identidad,
            "Resultado": "OK" if not [n for n in notas if n.startswith(("Dato", "Patrimonio", "EVA$"))] else "Revisar",
            "Notas": "; ".join(notas),
        })
    return pd.DataFrame(filas)


# ----------------------------------------------------------------------------
# 4. Programa principal
# ----------------------------------------------------------------------------

def main():
    estados, revalorizacion, tasas, damodaran, betas = leer_insumos()
    insumos = insumos_por_año(tasas, damodaran)
    panel = calcular(estados, revalorizacion, insumos, betas, retornos_anuales(), eventos_de_capital())
    control = controles(panel)

    anual = panel[[
        "Serie", "Año", "Moneda", "Utilidad_controladora", "Ajuste_revalorizacion", "Utilidad_para_ROE",
        "Patrimonio_inicio", "Patrimonio_cierre", "Patrimonio_promedio", "ROE",
        "Formula_Rf", "Rf", "Beta", "PR", "Ke", "EVA_%", "EVA_$", "Crea_valor",
        "TSR", "Retorno_precio", "Retorno_IPSA", "Retorno_precio_menos_IPSA",
    ]].copy()
    anual.insert(3, "Unidad", "millones")

    robustez = panel[[
        "Serie", "Año", "Moneda", "EVA_%", "Beta_con_dividendos", "Ke_beta_con_dividendos",
        "EVA_%_beta_con_dividendos", "ROE_sin_ajuste_revalorizacion",
        "EVA_%_sin_ajuste_revalorizacion", "EVA_$_sin_ajuste_revalorizacion",
    ]].copy()
    robustez["Cambia_signo_beta"] = np.sign(robustez["EVA_%"]) != np.sign(robustez["EVA_%_beta_con_dividendos"])
    robustez["Cambia_signo_revalorizacion"] = (np.sign(robustez["EVA_%"])
                                                != np.sign(robustez["EVA_%_sin_ajuste_revalorizacion"]))

    resumen = []
    for serie, f in panel.groupby("Serie"):
        resumen.append({
            "Serie": serie,
            "Moneda": "/".join(sorted(f["Moneda"].unique())),
            "Beta": f["Beta"].iloc[0],
            "Años": len(f),
            "Años_crea_valor": int((f["EVA_%"] > 0).sum()),
            "ROE_promedio": f["ROE"].mean(),
            "Ke_promedio": f["Ke"].mean(),
            "EVA_%_promedio": f["EVA_%"].mean(),
            "TSR_anualizado": (np.prod(1 + f["TSR"]) ** (1 / len(f)) - 1) if f["TSR"].notna().all() else None,
            "Estado": "OK" if (control.loc[control["Serie"] == serie, "Resultado"] == "OK").all() else "Revisar hoja Control",
        })
    for serie, motivo in EXCLUIDAS.items():
        resumen.append({"Serie": serie, "Estado": f"Excluida: {motivo}"})
    resumen_df = pd.DataFrame(resumen)

    insumos_hoja = insumos.reset_index()

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Muestra", "ROE", "Patrimonio", "Ajuste revalorización",
                      "Rf empresas CLP", "Rf empresas USD", "Prima por riesgo", "Beta", "Ke",
                      "EVA", "Unidad", "TSR", "Retorno IPSA", "Robustez", "Insumos"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            f"{panel['Serie'].nunique()} empresas, {AÑOS_EVA[0]}-{AÑOS_EVA[-1]}; excluida: " + ", ".join(EXCLUIDAS),
            "Utilidad atribuible a la controladora (ajustada si corresponde) / patrimonio promedio",
            "Patrimonio de la controladora: (cierre t-1 + cierre t) / 2, ambos del documento del año t",
            "Falabella y Mallplaza: se resta la revalorización de propiedades de inversión neta de impuesto diferido (EPRA Earnings)",
            "BCP10 de enero de t - default spread de Chile de enero de t (Damodaran)",
            "UST10 de enero de t",
            "Prima total de Chile (madura + país), Damodaran, edición de enero de t",
            f"{BETA_PRINCIPAL} (única 2021-2025, retornos log semanales vs. IPSA de precios)",
            "Rf + beta × prima total",
            "EVA% = ROE - Ke; EVA$ = EVA% × patrimonio promedio",
            "Millones de la moneda de reporte de cada empresa-año (no sumar EVA$ entre monedas)",
            "Año calendario; dividendos en dinero reinvertidos en la fecha ex; no ajusta emisiones de pago",
            "IPSA de precios (sin dividendos), cierre a cierre del año. Exceso sobre el mercado = "
            "Retorno_precio - Retorno_IPSA (ambos sin dividendos); el TSR no se compara con el IPSA "
            "porque el índice no incluye dividendos (el mercado se controla en el análisis, p. ej. efectos fijos por año)",
            f"Beta con dividendos; utilidad sin ajuste por revalorización",
            f"{ARCHIVO_ESTADOS}, {ARCHIVO_REVALORIZACION}, {ARCHIVO_TASAS}, {ARCHIVO_DAMODARAN}, "
            f"{ARCHIVO_BETAS}, {ARCHIVO_PRECIOS}, {ARCHIVO_DIVIDENDOS}, {ARCHIVO_IPSA}",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        resumen_df.to_excel(excel, sheet_name="Resumen", index=False)
        anual.to_excel(excel, sheet_name="Anual", index=False)
        insumos_hoja.to_excel(excel, sheet_name="Insumos_anuales", index=False)
        robustez.to_excel(excel, sheet_name="Robustez", index=False)
        control.to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    print(f"Listo: {ARCHIVO_SALIDA}")
    print(f"Empresas: {panel['Serie'].nunique()}  |  Empresa-año: {len(panel)}  |  "
          f"Crean valor: {(panel['EVA_%'] > 0).sum()} de {len(panel)}")
    print(f"Control: {(control['Resultado'] == 'OK').sum()} OK de {len(control)}")


if __name__ == "__main__":
    main()
