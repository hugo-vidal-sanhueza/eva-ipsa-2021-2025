"""
Dividendos de las acciones del IPSA desde la Bolsa de Santiago (Semillero FAN 2026).

Fuente: Bolsa de Santiago, dividendos por instrumento (www.bolsadesantiago.com/dividendos).
Salida: dividendos_bcs_2021_2025.xlsx, con la estructura común de los archivos del proyecto:
    Resumen | Semanal | Eventos | Control | Parametros
(no tiene hoja Diario: los dividendos son eventos, no una serie diaria).

Requisitos:
    pip install -U yfinance pandas openpyxl
    En la carpeta del proyecto deben estar:
      - precios_ipsa_2021_2025.xlsx   (generado antes por descargar_precios_ipsa.py)
      - cache_dividendos/*.json       (datos crudos de la Bolsa; ver instrucciones al final)

Uso (segundo script, después del de precios):
    python descargar_dividendos_bcs.py

Qué hace:
  1. Lee todos los .json de cache_dividendos (respuestas de la Bolsa sin modificar) y toma
     solo las 30 empresas de la muestra.
  2. Fecha ex-dividend = primer día transado posterior a la fecha límite.
  3. Ajusta cada dividendo por los splits posteriores (hoja Eventos del archivo de precios),
     para que dividendo y precio queden en la misma base.
  4. Suma los dividendos de cada semana con la misma grilla de viernes del archivo de precios.
  5. Control: compara con los dividendos que informa Yahoo Finance.
"""

import json
import re
import time
from datetime import datetime
from pathlib import Path

import pandas as pd
import yfinance as yf

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

ARCHIVO_PRECIOS = "precios_ipsa_2021_2025.xlsx"
ARCHIVO_SALIDA = "dividendos_bcs_2021_2025.xlsx"
CARPETA_CRUDOS = Path("cache_dividendos")
FUENTE = "Bolsa de Santiago (dividendos por instrumento)"

FECHA_INICIO = pd.Timestamp("2020-12-01")
FECHA_FIN = pd.Timestamp("2025-12-31")

TOLERANCIA_DIAS = 7        # para emparejar con Yahoo
TOLERANCIA_MONTO = 0.01    # coincide si difiere menos de 1%
PAUSA_YAHOO = 1


# ----------------------------------------------------------------------------
# 2. Lectura de datos crudos y del archivo de precios
# ----------------------------------------------------------------------------

def leer_crudos(series: list) -> pd.DataFrame:
    """Lee todos los .json de la carpeta (por año o por empresa) y elimina repetidos."""
    filas = []
    for ruta in sorted(CARPETA_CRUDOS.glob("*.json")):
        with open(ruta, encoding="utf-8") as archivo:
            contenido = json.load(archivo)
        registros = contenido.get("listaResult", []) if isinstance(contenido, dict) else contenido
        for registro in registros or []:
            filas.append(dict(registro))
    datos = pd.DataFrame(filas)
    if datos.empty:
        return datos
    datos["nemo"] = datos["nemo"].astype(str).str.strip()
    datos = datos[datos["nemo"].isin(series)].copy()
    for columna in ("fec_lim", "fec_pago"):
        datos[columna] = pd.to_datetime(datos.get(columna), errors="coerce")
    for columna in ("val_acc", "num_acc_ant", "num_acc_nue", "num_acc_der"):
        datos[columna] = pd.to_numeric(datos.get(columna, 0), errors="coerce").fillna(0)
    datos["descrip_vc"] = datos["descrip_vc"].astype(str).str.strip()
    return datos.drop_duplicates(subset=["nemo", "fec_lim", "fec_pago", "val_acc", "descrip_vc"])


def monto_preciso(descripcion: str, monto: float) -> float:
    """La Bolsa redondea val_acc a 3 decimales. Si la descripción trae el monto en pesos con
    más decimales (ej. "DIVIDENDO DEF $ 0,0856089775") y coincide con val_acc, se usa ese."""
    coincidencia = re.search(r"(?<!US)\$\s*([0-9][0-9.,]*)", str(descripcion))
    if not coincidencia:
        return monto
    texto = coincidencia.group(1).rstrip(".,")
    for candidato in (texto.replace(".", "").replace(",", "."), texto.replace(",", "")):
        try:
            valor = float(candidato)
        except ValueError:
            continue
        if abs(valor - monto) <= 0.0011:
            return valor
    return monto


def fecha_ex(fecha_limite, calendario: pd.DatetimeIndex):
    """Primer día transado posterior a la fecha límite."""
    if pd.isna(fecha_limite):
        return pd.NaT
    if fecha_limite < calendario[0] or fecha_limite >= calendario[-1]:
        return fecha_limite + pd.offsets.BDay(1)  # fuera del calendario: queda fuera del período
    return calendario[calendario.searchsorted(fecha_limite, side="right")]


def factor_split(serie: str, fecha, splits: pd.DataFrame) -> float:
    """Producto de los factores de split posteriores a la fecha ex-dividend."""
    factor = 1.0
    for valor in splits.loc[(splits["Serie"] == serie) & (splits["Fecha"] > fecha), "Factor_split"]:
        factor *= float(valor)
    return factor


def dividendos_yahoo(tickers: dict) -> pd.DataFrame:
    """Dividendos informados por Yahoo, solo para la hoja de control."""
    filas = []
    for serie, ticker in tickers.items():
        try:
            div = yf.Ticker(ticker).dividends
        except Exception:
            continue
        if div is None or div.empty:
            continue
        div.index = pd.to_datetime(div.index).tz_localize(None).normalize()
        div = div[(div.index >= FECHA_INICIO) & (div.index <= FECHA_FIN)]
        for fecha, monto in div.items():
            filas.append({"Serie": serie, "Fecha_ex_dividend": fecha, "Dividendo_Yahoo": float(monto)})
        time.sleep(PAUSA_YAHOO)
    return pd.DataFrame(filas, columns=["Serie", "Fecha_ex_dividend", "Dividendo_Yahoo"])


def comparar_con_yahoo(bolsa: pd.DataFrame, yahoo: pd.DataFrame) -> pd.DataFrame:
    """Empareja cada fecha ex de la Bolsa (montos sumados) con la de Yahoo más cercana."""
    filas, usados = [], set()
    for _, ev in bolsa.iterrows():
        candidatos = yahoo[(yahoo["Serie"] == ev["Serie"]) & (~yahoo.index.isin(usados))]
        fila = {"Serie": ev["Serie"], "Fecha_ex_Bolsa": ev["Fecha_ex_dividend"],
                "Dividendo_Bolsa": ev["Dividendo_ajustado"]}
        if not candidatos.empty:
            distancia = (candidatos["Fecha_ex_dividend"] - ev["Fecha_ex_dividend"]).abs()
            mejor = distancia.idxmin()
            if distancia[mejor] <= pd.Timedelta(days=TOLERANCIA_DIAS):
                usados.add(mejor)
                monto = candidatos.at[mejor, "Dividendo_Yahoo"]
                diferencia = monto / ev["Dividendo_ajustado"] - 1
                fila.update({"Fecha_ex_Yahoo": candidatos.at[mejor, "Fecha_ex_dividend"],
                             "Dividendo_Yahoo": monto, "Diferencia_%": diferencia,
                             "Resultado": "Coincide" if abs(diferencia) < TOLERANCIA_MONTO else "Difiere"})
                filas.append(fila)
                continue
        fila["Resultado"] = "Solo en Bolsa"
        filas.append(fila)
    for _, y in yahoo[~yahoo.index.isin(usados)].iterrows():
        filas.append({"Serie": y["Serie"], "Fecha_ex_Yahoo": y["Fecha_ex_dividend"],
                      "Dividendo_Yahoo": y["Dividendo_Yahoo"], "Resultado": "Solo en Yahoo"})
    columnas = ["Serie", "Fecha_ex_Bolsa", "Fecha_ex_Yahoo", "Dividendo_Bolsa",
                "Dividendo_Yahoo", "Diferencia_%", "Resultado"]
    salida = pd.DataFrame(filas).reindex(columns=columnas)
    salida["_orden"] = salida["Fecha_ex_Bolsa"].fillna(salida["Fecha_ex_Yahoo"])
    return salida.sort_values(["Serie", "_orden"]).drop(columns="_orden")


# ----------------------------------------------------------------------------
# 3. Programa principal
# ----------------------------------------------------------------------------

def a_fecha(serie: pd.Series) -> pd.Series:
    return pd.to_datetime(serie).dt.date


def main():
    precios = pd.read_excel(ARCHIVO_PRECIOS, sheet_name=None)
    resumen_precios = precios["Resumen"]
    series = resumen_precios["Serie"].tolist()
    tickers = dict(zip(resumen_precios["Serie"], resumen_precios["Identificador_fuente"]))
    grilla = pd.to_datetime(precios["Semanal"]["Semana_al_viernes"])
    diario = precios["Diario"]
    calendario = pd.DatetimeIndex(sorted(pd.to_datetime(diario.loc[diario["Volumen"] > 0, "Fecha"]).unique()))
    splits = precios["Eventos"].copy()
    splits["Fecha"] = pd.to_datetime(splits["Fecha"])
    splits = splits[splits["Tipo"] == "Split"]

    crudos = leer_crudos(series)
    if crudos.empty:
        raise SystemExit(f"No hay archivos .json con datos en {CARPETA_CRUDOS}.")
    crudos["Fecha_ex_dividend"] = crudos["fec_lim"].apply(lambda f: fecha_ex(f, calendario))
    crudos = crudos[(crudos["Fecha_ex_dividend"] >= FECHA_INICIO) & (crudos["Fecha_ex_dividend"] <= FECHA_FIN)]

    es_capital = (crudos["num_acc_nue"] > 0) | (crudos["num_acc_ant"] > 0)
    dinero = crudos[~es_capital & (crudos["val_acc"] > 0)].copy()
    capital = crudos[es_capital].copy()

    dinero["Dividendo_original"] = [monto_preciso(d, v) for d, v in zip(dinero["descrip_vc"], dinero["val_acc"])]
    dinero["Factor_split_posterior"] = [factor_split(s, f, splits)
                                        for s, f in zip(dinero["nemo"], dinero["Fecha_ex_dividend"])]
    dinero["Dividendo_ajustado"] = dinero["Dividendo_original"] / dinero["Factor_split_posterior"]
    dinero["Tipo"] = "Dividendo en dinero"
    capital["Tipo"] = "Evento de capital (no se suma)"
    capital["Dividendo_original"] = capital["val_acc"]

    eventos = pd.concat([dinero, capital], ignore_index=True)
    eventos["Semana_al_viernes"] = eventos["Fecha_ex_dividend"].dt.to_period("W-FRI").dt.end_time.dt.normalize()
    eventos = eventos.rename(columns={
        "nemo": "Serie", "descrip_vc": "Descripcion", "moneda": "Moneda", "fec_lim": "Fecha_limite",
        "fec_pago": "Fecha_pago", "num_acc_ant": "Acciones_antes", "num_acc_nue": "Acciones_nuevas",
    })
    eventos = eventos.reindex(columns=[
        "Serie", "Tipo", "Descripcion", "Moneda", "Fecha_limite", "Fecha_ex_dividend", "Fecha_pago",
        "Semana_al_viernes", "Dividendo_original", "Factor_split_posterior", "Dividendo_ajustado",
        "Acciones_antes", "Acciones_nuevas",
    ]).sort_values(["Serie", "Fecha_ex_dividend", "Tipo"]).reset_index(drop=True)

    solo_dinero = eventos[eventos["Tipo"] == "Dividendo en dinero"]

    # Semanal: misma grilla de semanas que los precios.
    semanal = (solo_dinero.pivot_table(index="Semana_al_viernes", columns="Serie",
                                       values="Dividendo_ajustado", aggfunc="sum")
               .reindex(grilla).reindex(columns=series).fillna(0.0))
    semanal.index.name = "Semana_al_viernes"
    semanal = semanal.reset_index()
    semanal["Semana_al_viernes"] = a_fecha(semanal["Semana_al_viernes"])

    # Control contra Yahoo (Yahoo junta en un evento los dividendos con la misma fecha ex).
    print("Descargando dividendos de Yahoo para el control...")
    yahoo = dividendos_yahoo(tickers)
    agregados = solo_dinero.groupby(["Serie", "Fecha_ex_dividend"], as_index=False)["Dividendo_ajustado"].sum()
    control = comparar_con_yahoo(agregados, yahoo) if not yahoo.empty else pd.DataFrame(
        [{"Serie": "(todas)", "Resultado": "Yahoo no disponible al momento del proceso"}])

    resumen = []
    for serie in series:
        ev = solo_dinero[solo_dinero["Serie"] == serie]
        ct = control[control["Serie"] == serie] if "Serie" in control else pd.DataFrame()
        resumen.append({
            "Serie": serie,
            "Fuente": FUENTE,
            "Identificador_fuente": serie,
            "Moneda": ", ".join(sorted(ev["Moneda"].dropna().astype(str).unique())).replace("$", "CLP"),
            "Primera_fecha": ev["Fecha_ex_dividend"].min().date() if not ev.empty else None,
            "Ultima_fecha": ev["Fecha_ex_dividend"].max().date() if not ev.empty else None,
            "Eventos": len(ev),
            "Semanas": len(grilla),
            "Semanas_con_dividendo": int((semanal[serie] > 0).sum()),
            "Suma_dividendos_ajustados": float(ev["Dividendo_ajustado"].sum()),
            "Control_Yahoo": (f"{int((ct['Resultado'] == 'Coincide').sum())} coinciden, "
                              f"{int((ct['Resultado'] == 'Difiere').sum())} difieren, "
                              f"{int((ct['Resultado'] == 'Solo en Bolsa').sum())} solo en Bolsa, "
                              f"{int((ct['Resultado'] == 'Solo en Yahoo').sum())} solo en Yahoo")
                             if not ct.empty else "Sin comparación",
            "Estado": "OK" if not ev.empty else "Sin dividendos en el período",
        })

    for columna in ("Fecha_limite", "Fecha_ex_dividend", "Fecha_pago", "Semana_al_viernes"):
        eventos[columna] = a_fecha(eventos[columna])
    for columna in ("Fecha_ex_Bolsa", "Fecha_ex_Yahoo"):
        if columna in control:
            control[columna] = a_fecha(control[columna])

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Fuente", "Datos crudos", "Monto", "Fecha ex-dividend",
                      "Ajuste por splits", "Semana", "Eventos de capital", "Periodo", "Control"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            FUENTE + " - www.bolsadesantiago.com/dividendos",
            f"{CARPETA_CRUDOS}/*.json (respuestas de la Bolsa sin modificar)",
            "Monto por acción efectivamente pagado, en pesos (CLP); si la descripción trae más decimales, se usan",
            "Primer día transado posterior a la fecha límite (calendario de la hoja Diario de precios)",
            "Dividendo / producto de los factores de split posteriores (hoja Eventos de precios)",
            "Termina el viernes; misma grilla que la hoja Semanal de precios",
            "Emisiones y acciones liberadas: se informan en Eventos, no se suman a los dividendos",
            f"Fechas ex-dividend entre {FECHA_INICIO.date()} y {FECHA_FIN.date()}",
            f"Yahoo Finance; dividendos de la Bolsa sumados por fecha ex; coincide si difiere < {TOLERANCIA_MONTO:.0%}",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        pd.DataFrame(resumen).to_excel(excel, sheet_name="Resumen", index=False)
        semanal.to_excel(excel, sheet_name="Semanal", index=False)
        eventos.to_excel(excel, sheet_name="Eventos", index=False)
        control.to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    con_datos = sum(1 for r in resumen if r["Estado"] == "OK")
    print(f"\nListo: {ARCHIVO_SALIDA}")
    print(f"Empresas con dividendos en el período: {con_datos} de {len(series)}")


if __name__ == "__main__":
    main()


# ----------------------------------------------------------------------------
# Cómo se obtienen los datos crudos (cache_dividendos/dividendos_AAAA.json)
# ----------------------------------------------------------------------------
# El sitio de la Bolsa bloquea las consultas automáticas (CAPTCHA), por lo que la respuesta
# se copia desde el navegador, un archivo por año de pago (2020 a 2026):
# 1. Abrir https://www.bolsadesantiago.com/dividendos.
# 2. Herramientas de desarrollador (F12) -> pestaña Network -> filtro "getDividendos".
# 3. Dejar vacío el buscador de empresa y hacer clic en el año en el calendario.
# 4. Clic derecho en la última fila "getDividendos" -> Copy -> Copy response.
# 5. Pegar en cache_dividendos/dividendos_AAAA.json y guardar.
