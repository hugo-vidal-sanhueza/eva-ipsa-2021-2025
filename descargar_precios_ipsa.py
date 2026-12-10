"""
Precios diarios y semanales de las acciones del IPSA (Semillero FAN 2026).

Fuente: Yahoo Finance, mediante la librería yfinance.
Salida: precios_ipsa_2021_2025.xlsx, con la estructura común de los tres archivos del proyecto:
    Resumen | Diario | Semanal | Eventos | Control | Parametros

Requisitos (una vez):
    pip install -U yfinance pandas openpyxl

Uso (primero de los tres scripts; los otros dos usan este archivo):
    python descargar_precios_ipsa.py

Convenciones:
- Precios en la moneda de cotización (pesos chilenos para todas las acciones .SN).
- "Cierre" NO está ajustado por dividendos, pero SÍ por splits (así lo entrega Yahoo).
  Los splits detectados quedan en la hoja Eventos.
- Los dividendos NO se toman de Yahoo: vienen de la Bolsa de Santiago (descargar_dividendos_bcs.py).
- La semana termina el viernes; el cierre semanal es el último día transado de esa semana.
"""

import time
from datetime import datetime

import pandas as pd
import yfinance as yf

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

FECHA_INICIO = "2020-12-01"   # el primer retorno de 2021 necesita el cierre de fines de 2020
FECHA_FIN = "2026-01-01"      # exclusiva: incluye el 31-12-2025
ARCHIVO_SALIDA = "precios_ipsa_2021_2025.xlsx"
FUENTE = "Yahoo Finance (yfinance)"

# Nemotécnico de la Bolsa de Santiago -> ticker de Yahoo Finance.
TICKERS = {
    "SQM-B": "SQM-B.SN", "CHILE": "CHILE.SN", "LTM": "LTM.SN", "BCI": "BCI.SN",
    "FALABELLA": "FALABELLA.SN", "BSANTANDER": "BSANTANDER.SN", "MALLPLAZA": "MALLPLAZA.SN",
    "PARAUCO": "PARAUCO.SN", "CENCOSUD": "CENCOSUD.SN", "COPEC": "COPEC.SN",
    "ENELCHILE": "ENELCHILE.SN", "ANDINA-B": "ANDINA-B.SN", "ENELAM": "ENELAM.SN",
    "ITAUCL": "ITAUCL.SN", "CENCOMALLS": "CENCOMALLS.SN", "CMPC": "CMPC.SN",
    "QUINENCO": "QUINENCO.SN", "COLBUN": "COLBUN.SN", "AGUAS-A": "AGUAS-A.SN",
    "ECL": "ECL.SN", "ILC": "ILC.SN", "CCU": "CCU.SN", "VAPORES": "VAPORES.SN",
    "SALFACORP": "SALFACORP.SN", "ENTEL": "ENTEL.SN", "IAM": "IAM.SN", "CAP": "CAP.SN",
    "RIPLEY": "RIPLEY.SN", "CONCHATORO": "CONCHATORO.SN", "SMU": "SMU.SN",
}

PAUSA_SEGUNDOS = 2
REINTENTOS = 4
UMBRAL_VARIACION_SEMANAL = 0.25   # marca semanas con variación de precio mayor a ±25%


# ----------------------------------------------------------------------------
# 2. Descarga
# ----------------------------------------------------------------------------

def descargar_ticker(ticker_yahoo: str):
    """Datos diarios sin ajuste por dividendos, con splits. Devuelve (datos, moneda)."""
    for intento in range(1, REINTENTOS + 1):
        try:
            objeto = yf.Ticker(ticker_yahoo)
            datos = objeto.history(start=FECHA_INICIO, end=FECHA_FIN, interval="1d",
                                   auto_adjust=False, actions=True)
            if datos is not None and not datos.empty:
                datos.index = pd.to_datetime(datos.index).tz_localize(None).normalize()
                moneda = (getattr(objeto, "history_metadata", None) or {}).get("currency", "")
                return datos, moneda
            print(f"    sin datos (intento {intento})")
        except Exception as error:
            print(f"    error (intento {intento}): {error}")
        time.sleep(PAUSA_SEGUNDOS * intento * 2)
    return pd.DataFrame(), ""


# ----------------------------------------------------------------------------
# 3. Programa principal
# ----------------------------------------------------------------------------

def a_fecha(serie: pd.Series) -> pd.Series:
    """Fechas sin hora, para que Excel las muestre como fecha."""
    return pd.to_datetime(serie).dt.date


def main():
    diarios, cierres, resumen, eventos, control = [], {}, [], [], []

    for i, (serie, ticker) in enumerate(TICKERS.items(), start=1):
        print(f"[{i}/{len(TICKERS)}] {serie} ({ticker})")
        datos, moneda = descargar_ticker(ticker)

        if datos.empty:
            resumen.append({"Serie": serie, "Fuente": FUENTE, "Identificador_fuente": ticker,
                            "Estado": "SIN DATOS"})
            continue

        diario = pd.DataFrame({
            "Fecha": datos.index,
            "Serie": serie,
            "Apertura": datos["Open"].values,
            "Maximo": datos["High"].values,
            "Minimo": datos["Low"].values,
            "Cierre": datos["Close"].values,
            "Volumen": datos["Volume"].values,
        })
        diarios.append(diario)

        cierre_semanal = datos["Close"].resample("W-FRI").last()
        cierres[serie] = cierre_semanal
        semanas_sin_dato = int(cierre_semanal.isna().sum())

        splits = datos.loc[datos["Stock Splits"] > 0, "Stock Splits"]
        for fecha, factor in splits.items():
            eventos.append({"Serie": serie, "Fecha": fecha, "Tipo": "Split",
                            "Factor_split": float(factor)})

        variacion = cierre_semanal.pct_change()
        control.append({
            "Serie": serie,
            "Dias_volumen_cero": int((datos["Volume"] == 0).sum()),
            "Dias_cierre_repetido": int((datos["Close"].diff() == 0).sum()),
            "Semanas_variacion_extrema": int((variacion.abs() > UMBRAL_VARIACION_SEMANAL).sum()),
            "Splits": len(splits),
        })

        resumen.append({
            "Serie": serie,
            "Fuente": FUENTE,
            "Identificador_fuente": ticker,
            "Moneda": moneda,
            "Primera_fecha": datos.index.min().date(),
            "Ultima_fecha": datos.index.max().date(),
            "Dias_con_datos": len(datos),
            "Semanas": len(cierre_semanal),
            "Semanas_sin_dato": semanas_sin_dato,
            "Estado": "OK" if semanas_sin_dato == 0 else "Revisar semanas sin dato",
        })
        time.sleep(PAUSA_SEGUNDOS)

    # Hoja Semanal: una fila por semana, una columna por acción.
    semanal = pd.DataFrame(cierres)
    semanal.index.name = "Semana_al_viernes"
    semanal = semanal.reset_index()
    semanal["Semana_al_viernes"] = a_fecha(semanal["Semana_al_viernes"])

    diario_total = pd.concat(diarios, ignore_index=True) if diarios else pd.DataFrame()
    if not diario_total.empty:
        diario_total["Fecha"] = a_fecha(diario_total["Fecha"])

    eventos_df = pd.DataFrame(eventos, columns=["Serie", "Fecha", "Tipo", "Factor_split"])
    if not eventos_df.empty:
        eventos_df["Fecha"] = a_fecha(eventos_df["Fecha"])

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Fuente", "Libreria", "Periodo", "Precio",
                      "Semana", "Dividendos", "Eventos", "Control"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            FUENTE,
            f"yfinance {yf.__version__}",
            f"{FECHA_INICIO} a {FECHA_FIN} (fecha final exclusiva)",
            "Cierre sin ajuste por dividendos y ajustado por splits",
            "Termina el viernes; cierre = último día transado de la semana",
            "No se usan los de Yahoo; ver dividendos_bcs_2021_2025.xlsx (Bolsa de Santiago)",
            "Splits informados por Yahoo (incluye acciones liberadas y agrupaciones)",
            f"Volumen cero, cierres repetidos y semanas con variación de precio mayor a ±{UMBRAL_VARIACION_SEMANAL:.0%}",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        pd.DataFrame(resumen).to_excel(excel, sheet_name="Resumen", index=False)
        diario_total.to_excel(excel, sheet_name="Diario", index=False)
        semanal.to_excel(excel, sheet_name="Semanal", index=False)
        eventos_df.to_excel(excel, sheet_name="Eventos", index=False)
        pd.DataFrame(control).to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    sin_datos = [r["Serie"] for r in resumen if r["Estado"] == "SIN DATOS"]
    print(f"\nListo: {ARCHIVO_SALIDA}")
    print(f"Empresas con datos: {len(cierres)} de {len(TICKERS)}")
    if sin_datos:
        print("Sin datos (revisar ticker en Yahoo):", ", ".join(sin_datos))


if __name__ == "__main__":
    main()
