"""
Beta de las acciones del IPSA, 2021-2025 (Semillero FAN 2026).

Metodología (indicada por los profesores):
    Retorno logarítmico semanal:  R_t = ln(P_t / P_t-1)
    Beta = Cov(R_accion, R_IPSA) / Var(R_IPSA)
    Una sola beta por acción para todo el período 2021-2025.

Se calculan dos versiones:
    Beta_con_dividendos  (principal):  R_t = ln((P_t + D_t) / P_t-1)
        D_t = dividendos con fecha ex-dividend en la semana t (Bolsa de Santiago,
        ajustados por splits para quedar en la misma base que el precio).
    Beta_sin_dividendos  (comparación): R_t = ln(P_t / P_t-1)

    En ambas el mercado es el IPSA de la hoja Semanal de ipsa_2021_2025.xlsx, que en
    2021-2025 es el S&P IPSA de PRECIOS (sin dividendos). La diferencia entre las dos
    betas muestra cuánto pesa, en cada acción, medir el retorno con o sin dividendos.

Muestra:
    Retornos de las semanas que terminan entre el 08-01-2021 y el 02-01-2026: el primer
    retorno parte del cierre de la semana del 01-01-2021 (último cierre de 2020) y el
    último termina en el último cierre de 2025.

Requisitos:
    pip install -U pandas numpy openpyxl
    En la carpeta del proyecto deben estar:
      - precios_ipsa_2021_2025.xlsx
      - dividendos_bcs_2021_2025.xlsx
      - ipsa_2021_2025.xlsx

Uso:
    python calcular_betas.py
"""

from datetime import datetime

import numpy as np
import pandas as pd

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

ARCHIVO_PRECIOS = "precios_ipsa_2021_2025.xlsx"
ARCHIVO_DIVIDENDOS = "dividendos_bcs_2021_2025.xlsx"
ARCHIVO_IPSA = "ipsa_2021_2025.xlsx"
ARCHIVO_SALIDA = "betas_2021_2025.xlsx"

SEMANA_BASE = pd.Timestamp("2021-01-01")      # cierre desde el que parte el primer retorno
SEMANA_FINAL = pd.Timestamp("2026-01-02")     # semana que contiene el último cierre de 2025

UMBRAL_VARIACION_SEMANAL = 0.25   # marca semanas con variación mayor a ±25% (igual que precios)
UMBRAL_SEMANAS_SIN_VARIACION = 0.05   # marca la acción si más del 5% de las semanas no tuvo variación


# ----------------------------------------------------------------------------
# 2. Lectura
# ----------------------------------------------------------------------------

def leer_semanal(archivo: str) -> pd.DataFrame:
    datos = pd.read_excel(archivo, sheet_name="Semanal")
    datos["Semana_al_viernes"] = pd.to_datetime(datos["Semana_al_viernes"])
    return datos.set_index("Semana_al_viernes").sort_index()


def semanas_sin_transacciones() -> pd.DataFrame:
    """Semanas en que la acción no registró volumen ningún día (falta de liquidez)."""
    diario = pd.read_excel(ARCHIVO_PRECIOS, sheet_name="Diario")
    diario["Fecha"] = pd.to_datetime(diario["Fecha"])
    volumen = diario.pivot_table(index="Fecha", columns="Serie", values="Volumen", aggfunc="sum")
    return volumen.resample("W-FRI").sum()


# ----------------------------------------------------------------------------
# 3. Cálculo
# ----------------------------------------------------------------------------

def estimar_beta(r_accion: pd.Series, r_mercado: pd.Series) -> dict:
    """Beta = Cov/Var (misma muestra y mismos grados de libertad en ambos)."""
    pares = pd.concat([r_accion, r_mercado], axis=1).dropna()
    x, y = pares.iloc[:, 1].values, pares.iloc[:, 0].values
    n = len(pares)
    covarianza = np.cov(y, x, ddof=1)[0, 1]
    varianza = np.var(x, ddof=1)
    beta = covarianza / varianza
    alfa = y.mean() - beta * x.mean()
    residuos = y - alfa - beta * x
    error_beta = np.sqrt((residuos @ residuos) / (n - 2) / ((x - x.mean()) @ (x - x.mean())))
    correlacion = np.corrcoef(y, x)[0, 1]
    return {"Beta": beta, "Error_estandar": error_beta, "t": beta / error_beta,
            "R2": correlacion ** 2, "Covarianza": covarianza, "Varianza_IPSA": varianza, "N": n}


def main():
    precios = leer_semanal(ARCHIVO_PRECIOS)
    dividendos = leer_semanal(ARCHIVO_DIVIDENDOS).reindex(precios.index).fillna(0.0)
    ipsa = leer_semanal(ARCHIVO_IPSA)["IPSA"].reindex(precios.index)
    volumen_semanal = semanas_sin_transacciones().reindex(precios.index)

    series = list(precios.columns)

    # Retornos logarítmicos semanales sobre toda la grilla; luego se recorta la muestra.
    anterior = precios.shift(1)
    r_con = np.log((precios + dividendos[series]) / anterior)
    r_sin = np.log(precios / anterior)
    r_ipsa = np.log(ipsa / ipsa.shift(1)).rename("IPSA")

    muestra = (precios.index > SEMANA_BASE) & (precios.index <= SEMANA_FINAL)
    r_con, r_sin, r_ipsa = r_con.loc[muestra], r_sin.loc[muestra], r_ipsa.loc[muestra]
    dividendos_m, volumen_m = dividendos.loc[muestra], volumen_semanal.loc[muestra]
    rendimiento_div = (dividendos[series] / anterior).loc[muestra]

    resumen, control, eventos = [], [], []
    umbral_log = np.log(1 + UMBRAL_VARIACION_SEMANAL)

    for serie in series:
        con = estimar_beta(r_con[serie], r_ipsa)
        sin = estimar_beta(r_sin[serie], r_ipsa)

        semanas_div = int((dividendos_m[serie] > 0).sum())
        extremas = r_con[serie][(np.exp(r_con[serie]) - 1).abs() > UMBRAL_VARIACION_SEMANAL]
        sin_variacion = int(((r_sin[serie] == 0) & (dividendos_m[serie] == 0)).sum())
        sin_volumen = int((volumen_m[serie] == 0).sum()) if serie in volumen_m else None
        sin_dato = int(r_con[serie].isna().sum())

        marcas = []
        if len(extremas):
            marcas.append(f"{len(extremas)} semanas con variación > ±{UMBRAL_VARIACION_SEMANAL:.0%}")
        if sin_variacion > UMBRAL_SEMANAS_SIN_VARIACION * con["N"]:
            marcas.append(f"{sin_variacion} semanas sin variación")
        if sin_volumen:
            marcas.append(f"{sin_volumen} semanas sin transacciones")
        if sin_dato:
            marcas.append(f"{sin_dato} semanas sin dato")

        resumen.append({
            "Serie": serie,
            "Beta_con_dividendos": con["Beta"],
            "Beta_sin_dividendos": sin["Beta"],
            "Diferencia_beta": con["Beta"] - sin["Beta"],
            "Diferencia_beta_%": con["Beta"] / sin["Beta"] - 1,
            "Error_estandar_con_dividendos": con["Error_estandar"],
            "t_con_dividendos": con["t"],
            "R2_con_dividendos": con["R2"],
            "R2_sin_dividendos": sin["R2"],
            "Semanas": con["N"],
            "Semanas_con_dividendo": semanas_div,
            "Estado": "OK" if not marcas else "Revisar: " + "; ".join(marcas),
        })

        control.append({
            "Serie": serie,
            "Semanas": con["N"],
            "Semanas_sin_dato": sin_dato,
            "Semanas_con_dividendo": semanas_div,
            "Rendimiento_dividendo_semanal_max_%": float(rendimiento_div[serie].max()),
            "Suma_retornos_con_dividendos": float(r_con[serie].sum()),
            "Suma_retornos_sin_dividendos": float(r_sin[serie].sum()),
            "Semanas_variacion_extrema": len(extremas),
            "Semanas_sin_variacion": sin_variacion,
            "Semanas_sin_transacciones": sin_volumen,
            "Covarianza_con_dividendos": con["Covarianza"],
            "Covarianza_sin_dividendos": sin["Covarianza"],
            "Varianza_IPSA": con["Varianza_IPSA"],
        })

        for semana, r in extremas.items():
            eventos.append({
                "Serie": serie,
                "Semana_al_viernes": semana.date(),
                "Tipo": "Variación extrema",
                "Retorno_con_dividendos": float(r),
                "Retorno_sin_dividendos": float(r_sin.at[semana, serie]),
                "Retorno_IPSA": float(r_ipsa.at[semana]),
                "Dividendo_ajustado": float(dividendos_m.at[semana, serie]),
            })

    def a_hoja(retornos: pd.DataFrame) -> pd.DataFrame:
        hoja = pd.concat([r_ipsa, retornos], axis=1)
        hoja.index.name = "Semana_al_viernes"
        hoja = hoja.reset_index()
        hoja["Semana_al_viernes"] = hoja["Semana_al_viernes"].dt.date
        return hoja

    eventos_df = pd.DataFrame(eventos, columns=["Serie", "Semana_al_viernes", "Tipo",
                                                "Retorno_con_dividendos", "Retorno_sin_dividendos",
                                                "Retorno_IPSA", "Dividendo_ajustado"])

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Fuentes", "Retorno", "Retorno con dividendos",
                      "Mercado", "Beta", "Muestra", "Semana", "Estadísticos", "Control"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            f"{ARCHIVO_PRECIOS}, {ARCHIVO_DIVIDENDOS} e {ARCHIVO_IPSA} (hojas Semanal)",
            "Logarítmico semanal: ln(P_t / P_t-1)",
            "ln((P_t + D_t) / P_t-1); D_t = dividendos ajustados por splits con fecha ex en la semana t",
            "IPSA de precios (S&P IPSA, sin dividendos) en ambas versiones",
            "Cov(R_accion, R_IPSA) / Var(R_IPSA), ddof = 1; una beta por acción para 2021-2025",
            f"Semanas que terminan entre {(SEMANA_BASE + pd.Timedelta(days=7)).date()} y {SEMANA_FINAL.date()}",
            "Termina el viernes; misma grilla que precios, dividendos e IPSA",
            "Error estándar, t y R2 de la regresión MCO equivalente (R_accion = a + b·R_IPSA)",
            f"Variación extrema: semanas con variación > ±{UMBRAL_VARIACION_SEMANAL:.0%}; sin variación: retorno 0 y sin dividendo "
            f"(se marca si supera el {UMBRAL_SEMANAS_SIN_VARIACION:.0%} de las semanas); sin transacciones: volumen 0 toda la semana",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        pd.DataFrame(resumen).to_excel(excel, sheet_name="Resumen", index=False)
        a_hoja(r_con).to_excel(excel, sheet_name="Semanal", index=False)
        a_hoja(r_sin).to_excel(excel, sheet_name="Semanal_sin_dividendos", index=False)
        eventos_df.to_excel(excel, sheet_name="Eventos", index=False)
        pd.DataFrame(control).to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    tabla = pd.DataFrame(resumen).set_index("Serie")[["Beta_con_dividendos", "Beta_sin_dividendos", "Diferencia_beta"]]
    print(f"Listo: {ARCHIVO_SALIDA}")
    print(f"Semanas en la muestra: {int(muestra.sum())}")
    print(tabla.round(3).to_string())


if __name__ == "__main__":
    main()
