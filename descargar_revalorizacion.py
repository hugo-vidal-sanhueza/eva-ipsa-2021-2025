"""
Revalorización de propiedades de inversión de Falabella y Mallplaza, 2021-2025 (Semillero FAN 2026).

Para qué:
    El ROE de estas dos empresas se calcula con la utilidad ajustada
        U* = U - (Revalorización atribuible a la controladora - Impuesto diferido asociado)
    criterio EPRA Earnings: se excluye la ganancia no realizada por valor razonable y su
    impuesto diferido; el patrimonio se mantiene como se reporta.

De dónde salen los datos:
    Ambas empresas informan, en la nota de Patrimonio (política de dividendos), la
    "determinación de la utilidad líquida y distribuible": parten de la ganancia atribuible a
    la controladora y restan el valor razonable de las propiedades de inversión y su impuesto
    diferido, ambos en la parte que corresponde a la controladora. Esos son exactamente los
    dos datos que necesitamos.
      - Falabella: estados financieros anuales en PDF (cache_revalorizacion_mallplaza_falabella).
      - Mallplaza: la misma nota viene dentro de los XBRL de la CMF ya descargados (cache_cmf).
    Ambas pasaron al modelo de valor razonable en 2023. En los documentos de 2021 y 2022 las
    propiedades estaban al costo y la utilidad no incluye revalorización: ajuste cero.
    (Se usa el documento de cada año, igual que en estados_financieros_2021_2025.xlsx.)

Requisitos:
    pip install -U pandas openpyxl pypdf
    En la carpeta del proyecto deben estar:
      - cache_revalorizacion_mallplaza_falabella/FALABELLA_2023.pdf, _2024.pdf, _2025.pdf
      - cache_cmf/76017019_AAAA12.zip y cache_cmf/90749000_AAAA12.zip (2021-2025)
      - estados_financieros_2021_2025.xlsx (control de la utilidad)

Uso:
    python descargar_revalorizacion.py
"""

import html
import re
import xml.etree.ElementTree as ET
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
from pypdf import PdfReader

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

CARPETA_PDF = Path("cache_revalorizacion_mallplaza_falabella")
CARPETA_CMF = Path("cache_cmf")
ARCHIVO_ESTADOS = "estados_financieros_2021_2025.xlsx"
ARCHIVO_SALIDA = "revalorizacion_2021_2025.xlsx"

AÑOS_EVA = [2021, 2022, 2023, 2024, 2025]
EMPRESAS = {
    "FALABELLA": {"rut": "90749000", "fuente_nota": "pdf"},
    "MALLPLAZA": {"rut": "76017019", "fuente_nota": "xbrl"},
}
ESCALA = 1_000   # la nota viene en miles de pesos (M$); el proyecto trabaja en millones
TOLERANCIA = 0.5  # millones; control de la utilidad contra estados_financieros

TAG_REVALORIZACION = "GainsLossesOnFairValueAdjustmentInvestmentProperty"
INICIO_NOTA = r"utilidad\s+l.quida\s+y\s+distribuible\s+al\s+31\s+de\s+diciembre\s+de\s+{año}"
NUMERO = r"\(?-?\d{1,3}(?:\.\d{3})+\)?"


# ----------------------------------------------------------------------------
# 2. Lectura de textos
# ----------------------------------------------------------------------------

def a_numero(texto: str) -> float:
    """'(124.570.445)' -> -124570445."""
    negativo = texto.startswith("(") or texto.startswith("-")
    valor = float(texto.strip("()-").replace(".", ""))
    return -valor if negativo else valor


def limpiar(texto: str) -> str:
    texto = html.unescape(html.unescape(texto))
    texto = re.sub(r"<[^>]+>", " ", texto)
    return re.sub(r"\s+", " ", texto)


def texto_pdf(ruta: Path) -> str:
    return limpiar(" ".join((pagina.extract_text() or "") for pagina in PdfReader(ruta).pages))


def leer_zip_xbrl(rut: str, año: int):
    """Devuelve (raíz XML, texto plano) del XBRL anual de la CMF, o (None, None) si no está."""
    ruta = CARPETA_CMF / f"{rut}_{año}12.zip"
    if not ruta.exists():
        return None, None
    with zipfile.ZipFile(ruta) as z:
        nombre = next(n for n in z.namelist() if n.endswith(".xbrl"))
        crudo = z.read(nombre)
    raiz = ET.fromstring(crudo)
    try:
        texto = crudo.decode("utf-8")
    except UnicodeDecodeError:
        texto = crudo.decode("latin-1")
    return raiz, limpiar(texto)


def revalorizacion_xbrl(raiz, año: int):
    """Revalorización consolidada del estado de resultados (hecho sin dimensiones), en millones."""
    if raiz is None:
        return None
    local = lambda t: t.split("}")[-1]
    contextos = {}
    for c in raiz:
        if local(c.tag) != "context":
            continue
        if any(local(e.tag) in ("explicitMember", "typedMember") for e in c.iter()):
            continue
        p = {local(e.tag): e.text for e in c.iter() if local(e.tag) in ("startDate", "endDate")}
        contextos[c.get("id")] = p
    for e in raiz:
        p = contextos.get(e.get("contextRef"))
        if (local(e.tag) == TAG_REVALORIZACION and p
                and p.get("startDate") == f"{año}-01-01" and p.get("endDate") == f"{año}-12-31"):
            return float(e.text) / 1_000_000
    return None


def leer_nota(texto: str, año: int):
    """Utilidad atribuible, ajuste por valor razonable e impuesto diferido de la nota (en M$)."""
    if not texto:
        return None
    m = re.search(INICIO_NOTA.format(año=año), texto, re.I)
    if not m:
        return None
    tramo = texto[m.end():m.end() + 1200]
    pos_ajustes = re.search(r"Ajustes", tramo, re.I)
    if not pos_ajustes:
        return None
    antes = re.findall(NUMERO, tramo[:pos_ajustes.start()])
    despues = re.findall(NUMERO, tramo[pos_ajustes.end():])
    if not antes or len(despues) < 2:
        return None
    return {"utilidad": a_numero(antes[-1]),
            "ajuste_valor_razonable": a_numero(despues[0]),
            "ajuste_impuesto_diferido": a_numero(despues[1])}


# ----------------------------------------------------------------------------
# 3. Programa principal
# ----------------------------------------------------------------------------

def main():
    estados = pd.read_excel(ARCHIVO_ESTADOS, sheet_name="Anual")
    estados = estados.set_index(["Serie", "Año"])["Utilidad_controladora"]

    anual, control = [], []
    for serie, info in EMPRESAS.items():
        for año in AÑOS_EVA:
            raiz, texto_xbrl = leer_zip_xbrl(info["rut"], año)
            reval_consolidada = revalorizacion_xbrl(raiz, año)

            if info["fuente_nota"] == "pdf":
                ruta_pdf = CARPETA_PDF / f"{serie}_{año}.pdf"
                texto = texto_pdf(ruta_pdf) if ruta_pdf.exists() else None
                fuente = f"{ruta_pdf} (nota de Patrimonio)" if texto else ""
            else:
                texto = texto_xbrl
                fuente = f"{CARPETA_CMF}/{info['rut']}_{año}12.zip (nota de Patrimonio en el XBRL)" if texto else ""
            nota = leer_nota(texto, año)

            fila = {"Serie": serie, "Año": año, "Moneda": "CLP", "Unidad": "millones"}
            if reval_consolidada is None and nota is None:
                # Modelo del costo: la utilidad del documento no incluye revalorización.
                fila.update({
                    "Utilidad_controladora": estados.get((serie, año)),
                    "Revalorizacion_controladora": 0.0,
                    "Impuesto_diferido_asociado": 0.0,
                    "Efecto_neto": 0.0,
                    "Utilidad_ajustada": estados.get((serie, año)),
                    "Revalorizacion_consolidada_XBRL": None,
                    "Fuente": "Propiedades de inversión al costo en el documento de este año: sin ajuste",
                    "Estado": "OK",
                })
            elif nota is None:
                fila.update({"Revalorizacion_consolidada_XBRL": reval_consolidada,
                             "Fuente": fuente or "Falta el documento con la nota",
                             "Estado": "Incompleto: no se encontró la nota de utilidad distribuible"})
            else:
                utilidad = nota["utilidad"] / ESCALA
                revalorizacion = -nota["ajuste_valor_razonable"] / ESCALA
                impuesto = nota["ajuste_impuesto_diferido"] / ESCALA
                efecto = revalorizacion - impuesto
                fila.update({
                    "Utilidad_controladora": utilidad,
                    "Revalorizacion_controladora": revalorizacion,
                    "Impuesto_diferido_asociado": impuesto,
                    "Efecto_neto": efecto,
                    "Utilidad_ajustada": utilidad - efecto,
                    "Revalorizacion_consolidada_XBRL": reval_consolidada,
                    "Fuente": fuente,
                    "Estado": "OK",
                })

                original = estados.get((serie, año))
                diferencia = None if original is None else utilidad - original
                control.append({
                    "Serie": serie,
                    "Año": año,
                    "Utilidad_nota": utilidad,
                    "Utilidad_estados_financieros": original,
                    "Diferencia": diferencia,
                    "Resultado": ("Sin dato en estados_financieros" if diferencia is None else
                                  "Coincide" if abs(diferencia) < TOLERANCIA else "Difiere"),
                    "Tasa_impuesto_implicita": impuesto / revalorizacion if revalorizacion else None,
                    "Proporcion_controladora_sobre_consolidado":
                        revalorizacion / reval_consolidada if reval_consolidada else None,
                })
                if diferencia is not None and abs(diferencia) >= TOLERANCIA:
                    fila["Estado"] = "Revisar: la utilidad de la nota no coincide con estados_financieros"
            anual.append(fila)

    anual_df = pd.DataFrame(anual, columns=[
        "Serie", "Año", "Moneda", "Unidad", "Utilidad_controladora", "Revalorizacion_controladora",
        "Impuesto_diferido_asociado", "Efecto_neto", "Utilidad_ajustada",
        "Revalorizacion_consolidada_XBRL", "Fuente", "Estado"])
    control_df = pd.DataFrame(control)

    resumen = []
    for serie in EMPRESAS:
        filas = anual_df[anual_df["Serie"] == serie]
        resumen.append({
            "Serie": serie,
            "Años_con_ajuste": int((filas["Efecto_neto"].fillna(0) != 0).sum()),
            "Años_completos": int((filas["Estado"] == "OK").sum()),
            "Efecto_neto_total": float(filas["Efecto_neto"].fillna(0).sum()),
            "Estado": "OK" if (filas["Estado"] == "OK").all() else "Revisar hoja Anual",
        })

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Criterio", "Fuente Falabella", "Fuente Mallplaza",
                      "Unidad", "Signos", "Años sin ajuste", "Patrimonio", "Control"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            "EPRA Earnings: se excluye la revalorización de propiedades de inversión y su impuesto diferido",
            "Nota de Patrimonio (determinación de la utilidad líquida y distribuible) de los estados financieros anuales",
            "La misma nota, incluida en el XBRL anual de la CMF",
            "Millones de pesos (la nota viene en M$ y se divide por 1.000)",
            "Revalorizacion_controladora > 0 es ganancia; Efecto_neto = Revalorización - Impuesto; Utilidad_ajustada = Utilidad - Efecto_neto",
            "Documentos 2021 y 2022: propiedades de inversión al costo (sin revalorización en resultados)",
            "No se ajusta: se mantiene el patrimonio reportado (a valor razonable)",
            "Utilidad de la nota contra estados_financieros_2021_2025.xlsx; tasa implícita y proporción de la controladora son informativas",
        ],
    })

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        pd.DataFrame(resumen).to_excel(excel, sheet_name="Resumen", index=False)
        anual_df.to_excel(excel, sheet_name="Anual", index=False)
        control_df.to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    print(f"Listo: {ARCHIVO_SALIDA}")
    print(anual_df[["Serie", "Año", "Utilidad_controladora", "Efecto_neto",
                    "Utilidad_ajustada", "Estado"]].round(1).to_string(index=False))


if __name__ == "__main__":
    main()
