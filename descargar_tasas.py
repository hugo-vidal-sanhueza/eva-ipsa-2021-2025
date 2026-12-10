"""
Tasas libres de riesgo a 10 años (Semillero FAN 2026).

Qué hace:
  1. Lee las dos series diarias guardadas en cache_tasas (archivos sin modificar):
       - TMS_15.xlsx : Banco Central de Chile, serie F022.BCLP.TIS.AN10.NO.Z.D
                       (bonos en pesos a 10 años, BCP/BTP, mercado secundario)  -> empresas en CLP
       - DGS10.csv   : FRED, Treasury de EE.UU. a 10 años (constant maturity)  -> empresas en USD
  2. Ordena ambas series en una tabla diaria para el período del estudio.
  3. Arma la serie semanal con la MISMA grilla de viernes del archivo de precios.
  4. Arma la hoja Anual: la tasa libre de riesgo de cada año es el primer valor disponible
     de enero de ese año (información conocida al inicio del año, igual que los archivos
     de Damodaran, que también son de enero).

Requisitos:
    pip install -U pandas openpyxl
    En la carpeta del proyecto deben estar:
      - precios_ipsa_2021_2025.xlsx   (grilla semanal)
      - cache_tasas/TMS_15.xlsx       (Banco Central, frecuencia DIARIA)
      - cache_tasas/DGS10.csv         (FRED)

Uso:
    python descargar_tasas.py
"""

from datetime import datetime
from pathlib import Path

import pandas as pd

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

CARPETA = Path("cache_tasas")
ARCHIVO_BCCH = CARPETA / "TMS_15.xlsx"
ARCHIVO_FRED = CARPETA / "DGS10.csv"
ARCHIVO_PRECIOS = "precios_ipsa_2021_2025.xlsx"
ARCHIVO_SALIDA = "tasas_2021_2025.xlsx"

FECHA_INICIO = pd.Timestamp("2020-12-01")
FECHA_FIN = pd.Timestamp("2025-12-31")
AÑOS_EVA = [2021, 2022, 2023, 2024, 2025]

# Días máximos desde el 1 de enero para aceptar el primer valor del año.
HOLGURA_ENERO_DIAS = 15

SERIES = {
    "BCP10": {
        "Fuente": "Banco Central de Chile",
        "Identificador_fuente": "F022.BCLP.TIS.AN10.NO.Z.D",
        "Descripcion": "Bonos en pesos a 10 años (BCP/BTP), mercado secundario",
        "Moneda": "CLP",
        "Uso": "Tasa libre de riesgo de empresas que reportan en CLP",
    },
    "UST10": {
        "Fuente": "FRED (Federal Reserve Bank of St. Louis)",
        "Identificador_fuente": "DGS10",
        "Descripcion": "Treasury de EE.UU. a 10 años (constant maturity)",
        "Moneda": "USD",
        "Uso": "Tasa libre de riesgo de empresas que reportan en USD",
    },
}


# ----------------------------------------------------------------------------
# 2. Lectura
# ----------------------------------------------------------------------------

def leer_bcch() -> pd.Series:
    """Serie diaria del Banco Central (hoja Cuadro; descarta títulos y encabezados)."""
    cuadro = pd.read_excel(ARCHIVO_BCCH, sheet_name="Cuadro", header=None).iloc[:, :2]
    cuadro.columns = ["Fecha", "Tasa"]
    cuadro = cuadro[cuadro["Fecha"].apply(lambda v: isinstance(v, (datetime, pd.Timestamp)))]
    cuadro["Fecha"] = pd.to_datetime(cuadro["Fecha"]).dt.normalize()
    cuadro["Tasa"] = pd.to_numeric(cuadro["Tasa"], errors="coerce")
    return cuadro.set_index("Fecha")["Tasa"].sort_index()


def leer_fred() -> pd.Series:
    """Serie diaria de FRED (los feriados de EE.UU. vienen vacíos)."""
    datos = pd.read_csv(ARCHIVO_FRED)
    datos.columns = ["Fecha", "Tasa"]
    datos["Fecha"] = pd.to_datetime(datos["Fecha"]).dt.normalize()
    datos["Tasa"] = pd.to_numeric(datos["Tasa"], errors="coerce")
    return datos.set_index("Fecha")["Tasa"].sort_index()


# ----------------------------------------------------------------------------
# 3. Programa principal
# ----------------------------------------------------------------------------

def a_fecha(serie: pd.Series) -> pd.Series:
    """Fechas sin hora, para que Excel las muestre como fecha."""
    return pd.to_datetime(serie).dt.date


def main():
    completas = {"BCP10": leer_bcch(), "UST10": leer_fred()}
    # Solo días hábiles (lunes a viernes): el Banco Central entrega también fines de semana vacíos.
    periodo = {k: s.loc[FECHA_INICIO:FECHA_FIN] for k, s in completas.items()}
    periodo = {k: s[s.index.dayofweek < 5] for k, s in periodo.items()}

    # Grilla semanal del archivo de precios.
    grilla = pd.to_datetime(pd.read_excel(ARCHIVO_PRECIOS, sheet_name="Semanal")["Semana_al_viernes"])

    diarios, semanal, resumen, anual, control = [], {}, [], [], []

    for serie, s in periodo.items():
        info = SERIES[serie]
        con_dato = s.dropna()

        diarios.append(pd.DataFrame({"Fecha": s.index, "Serie": serie, "Tasa_%": s.values}))

        # Semanal: último valor disponible de cada semana (sin rellenar semanas vacías).
        semanal[serie] = con_dato.resample("W-FRI").last().reindex(grilla)
        semanas_sin_dato = int(semanal[serie].isna().sum())

        for año in AÑOS_EVA:
            enero = con_dato[(con_dato.index.year == año) & (con_dato.index.month == 1)]
            del_año = con_dato[con_dato.index.year == año]
            fila = {"Serie": serie, "Año": año, "Moneda": info["Moneda"]}
            if enero.empty:
                fila.update({"Estado": "Sin dato en enero"})
            else:
                fecha, tasa = enero.index[0], float(enero.iloc[0])
                dias = (fecha - pd.Timestamp(año, 1, 1)).days
                fila.update({
                    "Fecha_observacion": fecha.date(),
                    "Tasa_%": tasa,
                    "Tasa_decimal": tasa / 100,
                    "Estado": "OK" if dias <= HOLGURA_ENERO_DIAS else "Revisar: primer dato tardío",
                })
                previo = con_dato[con_dato.index < pd.Timestamp(año, 1, 1)]
                control.append({
                    "Serie": serie,
                    "Año": año,
                    "Fecha_observacion": fecha.date(),
                    "Dias_desde_1_enero": dias,
                    "Tasa_usada_%": tasa,
                    "Ultimo_valor_año_anterior_%": float(previo.iloc[-1]) if not previo.empty else None,
                    "Promedio_anual_%": float(del_año.mean()),
                    "Diferencia_vs_promedio_pp": tasa - float(del_año.mean()),
                    "Dias_sin_dato_en_el_año": int(s[s.index.year == año].isna().sum()),
                })
            anual.append(fila)

        resumen.append({
            "Serie": serie,
            "Fuente": info["Fuente"],
            "Identificador_fuente": info["Identificador_fuente"],
            "Moneda": info["Moneda"],
            "Descripcion": info["Descripcion"],
            "Uso": info["Uso"],
            "Primera_fecha": con_dato.index.min().date(),
            "Ultima_fecha": con_dato.index.max().date(),
            "Dias_con_datos": len(con_dato),
            "Dias_sin_dato": int(s.isna().sum()),
            "Semanas": len(grilla),
            "Semanas_sin_dato": semanas_sin_dato,
            "Estado": "OK" if all(f["Estado"] == "OK" for f in anual if f["Serie"] == serie)
                      else "Revisar hoja Anual",
        })

    diario_df = pd.concat(diarios, ignore_index=True)
    diario_df["Fecha"] = a_fecha(diario_df["Fecha"])

    semanal_df = pd.DataFrame(semanal)
    semanal_df.index.name = "Semana_al_viernes"
    semanal_df = semanal_df.reset_index()
    semanal_df["Semana_al_viernes"] = a_fecha(semanal_df["Semana_al_viernes"])

    anual_df = pd.DataFrame(anual, columns=["Serie", "Año", "Moneda", "Fecha_observacion",
                                            "Tasa_%", "Tasa_decimal", "Estado"])

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Fuentes", "Datos crudos", "Periodo", "Unidad",
                      "Regla anual", "Semana", "Dias sin dato", "Uso"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            "Banco Central de Chile (F022.BCLP.TIS.AN10.NO.Z.D) y FRED (DGS10)",
            f"{ARCHIVO_BCCH} y {ARCHIVO_FRED} (sin modificar)",
            f"{FECHA_INICIO.date()} a {FECHA_FIN.date()}",
            "Porcentaje anual (Tasa_%); Tasa_decimal = Tasa_% / 100",
            f"Tasa del año t = primer valor disponible de enero de t (OK si llega a más tardar el día {HOLGURA_ENERO_DIAS})",
            "Termina el viernes; último valor disponible de la semana; misma grilla que precios",
            "BCP10: días sin bono de referencia (nota del Banco Central); UST10: feriados de EE.UU.",
            "BCP10 para empresas en CLP; UST10 para empresas en USD (ver Moneda en estados_financieros)",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        pd.DataFrame(resumen).to_excel(excel, sheet_name="Resumen", index=False)
        diario_df.to_excel(excel, sheet_name="Diario", index=False)
        semanal_df.to_excel(excel, sheet_name="Semanal", index=False)
        anual_df.to_excel(excel, sheet_name="Anual", index=False)
        pd.DataFrame(control).to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    print(f"Listo: {ARCHIVO_SALIDA}")
    print(anual_df.pivot(index="Año", columns="Serie", values="Tasa_%").round(3).to_string())


if __name__ == "__main__":
    main()
