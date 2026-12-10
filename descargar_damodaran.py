"""
Prima por riesgo y default spread de Chile, ediciones de enero 2021-2025 (Semillero FAN 2026).

Qué hace:
  1. Lee el historial de Chile de los datos de Damodaran, guardado sin modificar en
     cache_damodaran/damodaran_chile_historico.csv (descargado de The Invest Log, que
     reproduce las ediciones de Damodaran: enero y julio de cada año).
  2. Arma la hoja Anual: para cada año t del estudio toma la edición de ENERO de t
     (misma fecha de referencia que las tasas libres de riesgo).
  3. Controla la fuente secundaria contra el archivo ORIGINAL de Damodaran
     (cache_damodaran/ctryprem_2026-01.xlsx): los valores de Chile de la edición de
     enero de 2026 deben coincidir con la fila 2026-01-01 del historial.

Columnas (en decimales; 0,054 = 5,4%):
    Prima_total          = prima por riesgo de mercado total de Chile (PR en el CAPM)
    Prima_riesgo_pais    = prima adicional por riesgo país
    Default_spread       = default spread de Chile basado en su calificación soberana
    Prima_mercado_maduro = prima de un mercado maduro (Prima_total = madura + país)

Requisitos:
    pip install -U pandas openpyxl
    En la carpeta del proyecto deben estar:
      - cache_damodaran/damodaran_chile_historico.csv
      - cache_damodaran/ctryprem_2026-01.xlsx   (solo para el control)

Uso:
    python descargar_damodaran.py
"""

from datetime import datetime
from pathlib import Path

import pandas as pd

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

CARPETA = Path("cache_damodaran")
ARCHIVO_HISTORICO = CARPETA / "damodaran_chile_historico.csv"
ARCHIVO_ORIGINAL = CARPETA / "ctryprem_2026-01.xlsx"
ARCHIVO_SALIDA = "damodaran_2021_2025.xlsx"

AÑOS_EVA = [2021, 2022, 2023, 2024, 2025]
PAIS = "Chile"
TOLERANCIA = 1e-6   # diferencia máxima aceptada en el control (en decimales)

COLUMNAS = {
    "Total ERP": "Prima_total",
    "Country Risk Premium": "Prima_riesgo_pais",
    "Default Spread": "Default_spread",
    "Base Mature Market ERP": "Prima_mercado_maduro",
}


# ----------------------------------------------------------------------------
# 2. Lectura
# ----------------------------------------------------------------------------

def leer_historico() -> pd.DataFrame:
    """El CSV trae líneas de encabezado antes de la tabla; la tabla parte en la línea 'Date,...'."""
    lineas = ARCHIVO_HISTORICO.read_text(encoding="utf-8-sig").splitlines()
    inicio = next(i for i, linea in enumerate(lineas) if linea.startswith("Date,"))
    datos = pd.read_csv(ARCHIVO_HISTORICO, skiprows=inicio, encoding="utf-8-sig")
    datos["Date"] = pd.to_datetime(datos["Date"])
    return datos.rename(columns={"Date": "Fecha_edicion", **COLUMNAS}).sort_values("Fecha_edicion")


def leer_original() -> dict:
    """Fila de Chile y fecha de actualización de la hoja 'ERPs by country' del archivo de Damodaran."""
    hoja = pd.read_excel(ARCHIVO_ORIGINAL, sheet_name="ERPs by country", header=None)
    fecha = None
    for _, fila in hoja.iterrows():
        if isinstance(fila.iloc[0], str) and fila.iloc[0].startswith("Date of update"):
            fecha = pd.to_datetime(fila.iloc[1])
            break
    encabezado = hoja.index[hoja.iloc[:, 0].astype(str).str.strip() == "Country"][0]
    columnas = [str(c).strip() for c in hoja.iloc[encabezado]]
    tabla = hoja.iloc[encabezado + 1:].copy()
    tabla.columns = columnas
    chile = tabla[tabla["Country"].astype(str).str.strip() == PAIS].iloc[0]
    return {
        "Fecha_edicion": fecha,
        "Prima_total": float(chile["Total Equity Risk Premium"]),
        "Prima_riesgo_pais": float(chile["Country Risk Premium"]),
        "Default_spread": float(chile["Rating-based Default Spread"]),
    }


# ----------------------------------------------------------------------------
# 3. Programa principal
# ----------------------------------------------------------------------------

def main():
    historico = leer_historico()

    # Hoja Anual: edición de enero de cada año del estudio.
    anual = []
    for año in AÑOS_EVA:
        fila = historico[historico["Fecha_edicion"] == pd.Timestamp(año, 1, 1)]
        registro = {"Pais": PAIS, "Año": año}
        if fila.empty:
            registro["Estado"] = "Sin edición de enero"
        else:
            f = fila.iloc[0]
            suma = f["Prima_mercado_maduro"] + f["Prima_riesgo_pais"]
            registro.update({
                "Fecha_edicion": f["Fecha_edicion"].date(),
                "Prima_total": f["Prima_total"],
                "Prima_riesgo_pais": f["Prima_riesgo_pais"],
                "Default_spread": f["Default_spread"],
                "Prima_mercado_maduro": f["Prima_mercado_maduro"],
                "Estado": "OK" if abs(suma - f["Prima_total"]) <= TOLERANCIA
                          else "Revisar: total distinto de madura + país",
            })
        anual.append(registro)
    anual_df = pd.DataFrame(anual, columns=["Pais", "Año", "Fecha_edicion", "Prima_total",
                                            "Prima_riesgo_pais", "Default_spread",
                                            "Prima_mercado_maduro", "Estado"])

    # Control: fuente secundaria vs. archivo original de Damodaran.
    control = []
    if ARCHIVO_ORIGINAL.exists():
        original = leer_original()
        fila = historico[historico["Fecha_edicion"] == original["Fecha_edicion"]]
        for campo in ["Prima_total", "Prima_riesgo_pais", "Default_spread"]:
            secundario = float(fila.iloc[0][campo]) if not fila.empty else None
            diferencia = None if secundario is None else secundario - original[campo]
            control.append({
                "Edicion": original["Fecha_edicion"].date() if original["Fecha_edicion"] is not None else None,
                "Campo": campo,
                "Archivo_original_Damodaran": original[campo],
                "Historico_The_Invest_Log": secundario,
                "Diferencia": diferencia,
                "Resultado": ("Sin fila en el histórico" if secundario is None else
                              "Coincide" if abs(diferencia) <= TOLERANCIA else "Difiere"),
            })
    control_df = pd.DataFrame(control)
    coincide = (not control_df.empty) and (control_df["Resultado"] == "Coincide").all()

    resumen = pd.DataFrame([{
        "Serie": f"Damodaran {PAIS}",
        "Fuente": "Damodaran, Country Default Spreads and Risk Premiums (vía The Invest Log)",
        "Unidad": "Decimal",
        "Años": f"{AÑOS_EVA[0]}-{AÑOS_EVA[-1]}",
        "Ediciones_encontradas": int((anual_df["Estado"] != "Sin edición de enero").sum()),
        "Control_archivo_original": ("Coincide" if coincide else
                                     "Sin archivo original" if control_df.empty else "Revisar hoja Control"),
        "Estado": "OK" if (anual_df["Estado"] == "OK").all() and coincide else "Revisar",
    }])

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Fuente", "Datos crudos", "Regla anual", "Unidad",
                      "Default spread", "Uso en el CAPM", "Control"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            "Aswath Damodaran, ediciones semestrales de primas por riesgo país; historial de Chile tomado de The Invest Log",
            f"{ARCHIVO_HISTORICO} (sin modificar)",
            "Año t = edición de enero de t (información conocida al inicio del año)",
            "Decimal (0,054 = 5,4%)",
            "Basado en la calificación soberana (columna 'Rating-based Default Spread' de Damodaran)",
            "CLP: Ke = (BCP10 - Default_spread) + beta × Prima_total; USD: Ke = UST10 + beta × Prima_total",
            f"Edición de enero de 2026 del archivo original ({ARCHIVO_ORIGINAL.name}) contra el histórico; coincide si difiere ≤ {TOLERANCIA}",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        resumen.to_excel(excel, sheet_name="Resumen", index=False)
        anual_df.to_excel(excel, sheet_name="Anual", index=False)
        control_df.to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    print(f"Listo: {ARCHIVO_SALIDA}")
    print(anual_df[["Año", "Prima_total", "Default_spread", "Estado"]].to_string(index=False))
    print(f"Control contra archivo original: {resumen.at[0, 'Control_archivo_original']}")


if __name__ == "__main__":
    main()
