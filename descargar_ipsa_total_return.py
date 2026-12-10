"""
IPSA diario y semanal desde Investing.com (Semillero FAN 2026).

Qué hace:
  1. Lee el historial diario del IPSA guardado en cache_ipsa/ipsa_investing_diario.json
     (respuesta de Investing.com, sin modificar: apertura, máximo, mínimo, cierre y volumen).
  2. Ordena los datos OHLCV en una tabla diaria para el período del estudio.
  3. Arma la serie semanal (cierre del viernes) con la MISMA grilla de semanas de la hoja
     "Semanal" del archivo de precios.
  4. Controla la serie contra el Banco Central de Chile: el promedio mensual de los cierres
     diarios debe coincidir con la serie oficial F013.IBC.IND.N.7.LAC.CL.CLP.BLO.M
     (promedio mensual del IPSA, fuente S&P).

Qué serie es:
  Hasta el 31-08-2026, la serie de Investing corresponde al S&P IPSA de PRECIOS (sin dividendos).
  Desde el 01-09-2026 empalma con el MSCI IPSA Gross. El período del estudio (2021-2025)
  queda completo en la etapa S&P, por lo que en este archivo el IPSA es un índice SIN dividendos.

Salida: ipsa_2021_2025.xlsx, con la estructura común de los archivos del proyecto:
    Resumen | Diario | Semanal | Control | Parametros

Requisitos:
    pip install -U pandas openpyxl
    En la carpeta del proyecto deben estar:
      - precios_ipsa_2021_2025.xlsx                      (grilla semanal)
      - cache_ipsa/ipsa_investing_diario.json            (datos crudos del IPSA)
      - cache_ipsa/bcch_ipsa_promedio_mensual.xlsx       (control, Banco Central)

Uso (tercer script, después del de precios):
    python descargar_ipsa_total_return.py
"""

import json
from datetime import datetime
from pathlib import Path

import pandas as pd

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

ARCHIVO_CRUDO = Path("cache_ipsa") / "ipsa_investing_diario.json"
ARCHIVO_BCCH = Path("cache_ipsa") / "bcch_ipsa_promedio_mensual.xlsx"
ARCHIVO_PRECIOS = "precios_ipsa_2021_2025.xlsx"
ARCHIVO_SALIDA = "ipsa_2021_2025.xlsx"

FECHA_INICIO = pd.Timestamp("2020-12-01")
FECHA_FIN = pd.Timestamp("2025-12-31")

SERIE = "IPSA"
FUENTE = "Investing.com (gráfico MSCI IPSA Gross, símbolo 14767)"
TOLERANCIA_CONTROL = 0.001  # 0,1% de diferencia máxima con el Banco Central


# ----------------------------------------------------------------------------
# 2. Lectura
# ----------------------------------------------------------------------------

def leer_crudo() -> pd.DataFrame:
    """Convierte el JSON de Investing (t, o, h, l, c, v) en una tabla diaria."""
    with open(ARCHIVO_CRUDO, encoding="utf-8") as archivo:
        crudo = json.load(archivo)
    diario = pd.DataFrame({
        "Fecha": pd.to_datetime(crudo["t"], unit="s").normalize(),
        "Apertura": crudo["o"],
        "Maximo": crudo["h"],
        "Minimo": crudo["l"],
        "Cierre": crudo["c"],
        "Volumen": crudo["v"],
    })
    diario = diario.drop_duplicates("Fecha").sort_values("Fecha").set_index("Fecha")
    return diario


def leer_bcch() -> pd.Series:
    """Serie mensual del Banco Central (promedio mensual de cierres diarios)."""
    if not ARCHIVO_BCCH.exists():
        return pd.Series(dtype=float)
    cuadro = pd.read_excel(ARCHIVO_BCCH, sheet_name="Cuadro", header=None).iloc[:, :2]
    cuadro.columns = ["Mes", "IPSA_BCCh"]
    # Solo filas con fecha y valor numérico (descarta títulos y encabezados).
    cuadro = cuadro[cuadro["Mes"].apply(lambda v: isinstance(v, (datetime, pd.Timestamp)))]
    cuadro["Mes"] = pd.to_datetime(cuadro["Mes"])
    cuadro["IPSA_BCCh"] = pd.to_numeric(cuadro["IPSA_BCCh"], errors="coerce")
    return cuadro.set_index("Mes")["IPSA_BCCh"].dropna()


# ----------------------------------------------------------------------------
# 3. Programa principal
# ----------------------------------------------------------------------------

def main():
    completo = leer_crudo()
    diario = completo.loc[FECHA_INICIO:FECHA_FIN].copy()

    # Semanal: misma grilla que el archivo de precios.
    grilla = pd.to_datetime(pd.read_excel(ARCHIVO_PRECIOS, sheet_name="Semanal")
                            ["Semana_al_viernes"])
    semanal = diario["Cierre"].resample("W-FRI").last().rename(SERIE).to_frame().reindex(grilla)
    semanal.index.name = "Semana_al_viernes"
    semanas_sin_dato = int(semanal[SERIE].isna().sum())

    # Control contra el Banco Central: promedio mensual de cierres diarios.
    bcch = leer_bcch()
    control = pd.DataFrame()
    if not bcch.empty:
        promedio_mensual = diario["Cierre"].resample("MS").mean()
        control = pd.concat([promedio_mensual.rename("Promedio_mensual_Investing"), bcch], axis=1, sort=True).dropna()
        control.index.name = "Mes"
        control["Diferencia_%"] = control["Promedio_mensual_Investing"] / control["IPSA_BCCh"] - 1
        control["Resultado"] = control["Diferencia_%"].abs().apply(
            lambda d: "Coincide" if d <= TOLERANCIA_CONTROL else "Difiere")
        control = control.loc[FECHA_INICIO.replace(day=1):FECHA_FIN]

    meses_control = len(control)
    meses_coinciden = int((control["Resultado"] == "Coincide").sum()) if meses_control else 0

    resumen = pd.DataFrame([{
        "Serie": SERIE,
        "Fuente": FUENTE,
        "Identificador_fuente": "Investing.com 14767",
        "Moneda": "CLP",
        "Primera_fecha": diario.index.min().date(),
        "Ultima_fecha": diario.index.max().date(),
        "Dias_con_datos": len(diario),
        "Semanas": len(grilla),
        "Semanas_sin_dato": semanas_sin_dato,
        "Estado": "OK" if semanas_sin_dato == 0 else "Revisar semanas sin dato",
        "Tipo": "Índice de precios (sin dividendos): S&P IPSA en el período del estudio",
        "Control_BCCh": (f"{meses_coinciden} de {meses_control} meses coinciden"
                         if meses_control else "Sin archivo del Banco Central"),
    }])

    diario_salida = diario.reset_index()
    diario_salida.insert(1, "Serie", SERIE)
    diario_salida["Fecha"] = diario_salida["Fecha"].dt.date
    semanal = semanal.reset_index()
    semanal["Semana_al_viernes"] = semanal["Semana_al_viernes"].dt.date

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Fuente", "Dato crudo", "Periodo", "Serie",
                      "Semana", "Volumen", "Control"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            FUENTE,
            f"{ARCHIVO_CRUDO} (respuesta de Investing.com sin modificar)",
            f"{FECHA_INICIO.date()} a {FECHA_FIN.date()}",
            "S&P IPSA de precios hasta el 31-08-2026; MSCI IPSA Gross desde el 01-09-2026 (fuera del período)",
            "Termina el viernes; misma grilla que la hoja Semanal del archivo de precios",
            "Investing informa volumen solo para algunos días; no se usa en el cálculo",
            f"Promedio mensual de cierres vs. Banco Central (serie F013); coincide si difiere ≤ {TOLERANCIA_CONTROL:.1%}",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        resumen.to_excel(excel, sheet_name="Resumen", index=False)
        diario_salida.to_excel(excel, sheet_name="Diario", index=False)
        semanal.to_excel(excel, sheet_name="Semanal", index=False)
        if not control.empty:
            control = control.reset_index()
            control["Mes"] = control["Mes"].dt.date
            control.to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    print(f"Listo: {ARCHIVO_SALIDA}")
    print(f"  Días: {len(diario)}  |  Semanas: {len(grilla)}  |  Semanas sin dato: {semanas_sin_dato}")
    print(f"  Control Banco Central: {resumen.at[0, 'Control_BCCh']}")


if __name__ == "__main__":
    main()
