"""
Estados financieros anuales de las 30 empresas de la muestra (Semillero FAN 2026).

Fuentes:
  - 26 empresas no bancarias: estados financieros consolidados IFRS en formato XBRL,
    descargados de la CMF (www.cmfchile.cl), uno por empresa y año (diciembre).
  - 4 bancos (CHILE, BCI, BSANTANDER, ITAUCL): cache_bancos/bancos_estados_financieros.json,
    extraído de sus estados financieros anuales (Compendio de Normas Contables de la CMF).

Salida: estados_financieros_2021_2025.xlsx, con la estructura común del proyecto:
    Resumen | Anual | Documentos | Control | Parametros

Regla de extracción (acordada): para cada año t se toman del documento del año t
  - la utilidad atribuible a los propietarios de la controladora del año t,
  - el patrimonio atribuible a los propietarios de la controladora al cierre de t,
  - el patrimonio atribuible al cierre de t-1 (comparativo del mismo documento).
Así las tres cifras quedan en la misma base contable y solo se usa información publicada
junto con los estados del año t. Las diferencias con la versión original de t-1
(reexpresiones) se informan en la hoja Control.

Requisitos:
    pip install -U requests pandas openpyxl

Uso (independiente de los otros scripts):
    python descargar_estados_financieros_cmf.py

Los XBRL descargados quedan en cache_cmf/ y no se vuelven a pedir.
"""

import json
import re
import time
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests

# ----------------------------------------------------------------------------
# 1. Parámetros
# ----------------------------------------------------------------------------

AÑOS_EVA = [2021, 2022, 2023, 2024, 2025]
AÑOS_DOCUMENTOS = [2020] + AÑOS_EVA          # 2020 solo para controlar reexpresiones

CARPETA_CMF = Path("cache_cmf")
ARCHIVO_BANCOS = Path("cache_bancos") / "bancos_estados_financieros.json"
ARCHIVO_SALIDA = "estados_financieros_2021_2025.xlsx"

ESCALA = 1_000_000          # todo se informa en millones de la moneda de reporte
UNIDAD = "millones"
PAUSA_SEGUNDOS = 1.5

# Nemotécnico -> RUT (sin dígito verificador) en el registro de emisores de la CMF.
EMPRESAS = {
    "SQM-B": "93007000", "LTM": "89862200", "FALABELLA": "90749000", "MALLPLAZA": "76017019",
    "PARAUCO": "94627000", "CENCOSUD": "93834000", "COPEC": "90690000", "ENELCHILE": "76536353",
    "ANDINA-B": "91144000", "ENELAM": "94271000", "CENCOMALLS": "76433310", "CMPC": "90222000",
    "QUINENCO": "91705000", "COLBUN": "96505760", "AGUAS-A": "61808000", "ECL": "88006900",
    "ILC": "94139000", "CCU": "90413000", "VAPORES": "90160000", "SALFACORP": "96885880",
    "ENTEL": "92580000", "IAM": "77274820", "CAP": "91297000", "RIPLEY": "99579730",
    "CONCHATORO": "90227000", "SMU": "76012676",
}
BANCOS = ["CHILE", "BCI", "BSANTANDER", "ITAUCL"]
ORDEN_SERIES = ["SQM-B", "CHILE", "LTM", "BCI", "FALABELLA", "BSANTANDER", "MALLPLAZA", "PARAUCO",
                "CENCOSUD", "COPEC", "ENELCHILE", "ANDINA-B", "ENELAM", "ITAUCL", "CENCOMALLS",
                "CMPC", "QUINENCO", "COLBUN", "AGUAS-A", "ECL", "ILC", "CCU", "VAPORES",
                "SALFACORP", "ENTEL", "IAM", "CAP", "RIPLEY", "CONCHATORO", "SMU"]

URL_ENTIDAD = ("https://www.cmfchile.cl/institucional/mercados/entidad.php?mercado=V&rut={rut}"
               "&grupo=&tipoentidad=RVEMI&row=&vig=VI&control=svs&pestania=3")
URL_BASE = "https://www.cmfchile.cl/institucional/"

TAG_UTILIDAD = "ProfitLossAttributableToOwnersOfParent"
TAG_PATRIMONIO = "EquityAttributableToOwnersOfParent"


# ----------------------------------------------------------------------------
# 2. Descarga de XBRL desde la CMF
# ----------------------------------------------------------------------------

def descargar_xbrl(sesion: requests.Session, rut: str, año: int) -> Path | None:
    """Descarga el ZIP XBRL consolidado de diciembre. Devuelve la ruta o None si no existe."""
    destino = CARPETA_CMF / f"{rut}_{año}12.zip"
    if destino.exists():
        return destino
    pagina = sesion.post(URL_ENTIDAD.format(rut=rut), timeout=60,
                         data={"forma": "P", "mm": "12", "aa": str(año), "tipo": "C", "tipo_norma": "IFRS"})
    enlace = re.search(r'href="\.\./(inc/inf_financiera/ifrs/safec_ifrs_verarchivo\.php[^"]*)">'
                       r'Estados financieros \(XBRL\)', pagina.text)
    if not enlace:
        return None
    archivo = sesion.get(URL_BASE + enlace.group(1).replace("&amp;", "&"), timeout=120)
    if archivo.status_code != 200 or not archivo.content.startswith(b"PK"):
        return None
    destino.write_bytes(archivo.content)
    return destino


# ----------------------------------------------------------------------------
# 3. Lectura de XBRL
# ----------------------------------------------------------------------------

def leer_xbrl(ruta_zip: Path) -> dict:
    """Extrae utilidad y patrimonio atribuibles (sin dimensiones), con su período y moneda.
    Usa un lector XML, porque cada empresa genera su XBRL con un software distinto."""
    with zipfile.ZipFile(ruta_zip) as zf:
        nombre = next(n for n in zf.namelist() if n.lower().endswith(".xbrl"))
        raiz = ET.fromstring(zf.read(nombre))

    local = lambda etiqueta: etiqueta.rsplit("}", 1)[-1]
    contextos = {}
    for ctx in raiz.iter():
        if local(ctx.tag) != "context":
            continue
        if any(local(e.tag) in ("explicitMember", "typedMember") for e in ctx.iter()):
            continue  # solo cifras consolidadas totales, sin desagregación
        fechas = {local(e.tag): (e.text or "").strip() for e in ctx.iter()
                  if local(e.tag) in ("instant", "startDate", "endDate")}
        contextos[ctx.get("id")] = {"inicio": fechas.get("startDate"),
                                    "fecha": fechas.get("instant") or fechas.get("endDate")}

    def hechos(tag):
        salida = []
        for e in raiz.iter():
            if local(e.tag) != tag or e.get("contextRef") not in contextos:
                continue
            texto = (e.text or "").strip()
            if texto:
                salida.append({**contextos[e.get("contextRef")], "valor": float(texto),
                               "moneda": (e.get("unitRef") or "").upper()})
        return salida

    return {"archivo": nombre, "utilidad": hechos(TAG_UTILIDAD), "patrimonio": hechos(TAG_PATRIMONIO)}


def valor_anual(hechos: list, año: int):
    """Utilidad del año calendario completo (1-ene a 31-dic)."""
    for h in hechos:
        if h["inicio"] == f"{año}-01-01" and h["fecha"] == f"{año}-12-31":
            return h["valor"], h["moneda"]
    return None, None


def valor_cierre(hechos: list, año: int):
    """Patrimonio al 31 de diciembre del año."""
    for h in hechos:
        if h["inicio"] is None and h["fecha"] == f"{año}-12-31":
            return h["valor"], h["moneda"]
    return None, None


def moneda_iso(codigo: str) -> str:
    return {"CLP": "CLP", "USD": "USD", "ISO4217:CLP": "CLP", "ISO4217:USD": "USD"}.get(codigo, codigo)


# ----------------------------------------------------------------------------
# 4. Programa principal
# ----------------------------------------------------------------------------

def main():
    CARPETA_CMF.mkdir(exist_ok=True)
    documentos = []   # una fila por documento (empresa-año) con las cuatro cifras

    # 4.1 Empresas no bancarias (CMF, XBRL)
    sesion = requests.Session()
    sesion.headers.update({"User-Agent": "Mozilla/5.0"})
    for i, (serie, rut) in enumerate(EMPRESAS.items(), start=1):
        print(f"[{i}/{len(EMPRESAS)}] {serie} (RUT {rut})")
        for año in AÑOS_DOCUMENTOS:
            ya_estaba = (CARPETA_CMF / f"{rut}_{año}12.zip").exists()
            try:
                ruta = descargar_xbrl(sesion, rut, año)
            except requests.RequestException as error:
                print(f"    {año}: error de conexión ({error})")
                ruta = None
            if not ya_estaba:
                time.sleep(PAUSA_SEGUNDOS)
            if ruta is None:
                print(f"    {año}: sin XBRL")
                documentos.append({"Serie": serie, "Año": año, "Fuente": "CMF (XBRL)",
                                   "Documento": f"RUT {rut}, diciembre {año}", "Estado": "Sin XBRL"})
                continue
            datos = leer_xbrl(ruta)
            u, mu = valor_anual(datos["utilidad"], año)
            u0, _ = valor_anual(datos["utilidad"], año - 1)
            e, me = valor_cierre(datos["patrimonio"], año)
            e0, _ = valor_cierre(datos["patrimonio"], año - 1)
            faltan = [n for n, v in [("utilidad", u), ("patrimonio", e), ("patrimonio t-1", e0)] if v is None]
            documentos.append({
                "Serie": serie, "Año": año, "Fuente": "CMF (XBRL)",
                "Documento": f"{CARPETA_CMF}/{ruta.name} ({datos['archivo']})",
                "Moneda": moneda_iso(mu or me or ""),
                "Utilidad": u / ESCALA if u is not None else None,
                "Utilidad_anio_anterior": u0 / ESCALA if u0 is not None else None,
                "Patrimonio_cierre": e / ESCALA if e is not None else None,
                "Patrimonio_cierre_anio_anterior": e0 / ESCALA if e0 is not None else None,
                "Ubicacion": f"{TAG_UTILIDAD} / {TAG_PATRIMONIO}",
                "Estado": "OK" if not faltan else "Falta: " + ", ".join(faltan),
            })

    # 4.2 Bancos (JSON extraído de sus estados financieros)
    with open(ARCHIVO_BANCOS, encoding="utf-8") as archivo:
        bancos = json.load(archivo)
    escala_bancos = 1  # el JSON ya está en millones de pesos
    for r in bancos["registros"]:
        documentos.append({
            "Serie": r["serie"], "Año": r["anio"], "Fuente": "Estados financieros del banco (PDF)",
            "Documento": r["documento"], "Moneda": bancos["moneda"],
            "Utilidad": r["utilidad_controladora"],
            "Utilidad_anio_anterior": r["utilidad_controladora_anio_anterior"],
            "Patrimonio_cierre": r["patrimonio_controladora_cierre"],
            "Patrimonio_cierre_anio_anterior": r["patrimonio_controladora_cierre_anio_anterior"],
            "Ubicacion": f"Pág. patrimonio {r['pagina_patrimonio']}, pág. utilidad {r['pagina_utilidad']}"
                         + (f". {r['nota']}" if r["nota"] else ""),
            "Estado": "OK",
        })
    docs = pd.DataFrame(documentos)

    def doc(serie, año):
        fila = docs[(docs["Serie"] == serie) & (docs["Año"] == año)]
        return fila.iloc[0] if not fila.empty else None

    # 4.3 Tabla anual: regla del documento del año t (con respaldo si el documento no trae la cifra)
    anual, control = [], []
    for serie in ORDEN_SERIES:
        for año in AÑOS_EVA:
            d, siguiente, anterior = doc(serie, año), doc(serie, año + 1), doc(serie, año - 1)
            if d is None or d.get("Estado") == "Sin XBRL":
                anual.append({"Serie": serie, "Año": año, "Estado": "Sin documento"})
                continue
            notas = []
            utilidad = d["Utilidad"]
            cierre = d["Patrimonio_cierre"]
            inicio = d["Patrimonio_cierre_anio_anterior"]
            if pd.isna(cierre) and siguiente is not None and pd.notna(siguiente["Patrimonio_cierre_anio_anterior"]):
                cierre = siguiente["Patrimonio_cierre_anio_anterior"]
                notas.append(f"Patrimonio de cierre tomado del comparativo del documento {año + 1}")
            if pd.isna(inicio) and anterior is not None and pd.notna(anterior["Patrimonio_cierre"]):
                inicio = anterior["Patrimonio_cierre"]
                notas.append(f"Patrimonio inicial tomado del documento {año - 1}")
            negativo = (pd.notna(inicio) and inicio <= 0) or (pd.notna(cierre) and cierre <= 0)
            completo = all(pd.notna(v) for v in (utilidad, inicio, cierre))
            anual.append({
                "Serie": serie, "Año": año, "Moneda": d["Moneda"], "Unidad": UNIDAD,
                "Utilidad_controladora": utilidad,
                "Patrimonio_inicio": inicio,
                "Patrimonio_cierre": cierre,
                "Fuente": d["Fuente"],
                "Estado": ("Patrimonio negativo" if negativo else "OK") if completo else "Incompleto",
                "Notas": "; ".join(notas),
            })

            # Control de reexpresiones: comparativo en el documento t vs. original en el documento t-1.
            if anterior is not None and anterior.get("Estado") != "Sin XBRL":
                for concepto, comparativo, original in [
                        ("Utilidad t-1", d["Utilidad_anio_anterior"], anterior["Utilidad"]),
                        ("Patrimonio cierre t-1", d["Patrimonio_cierre_anio_anterior"], anterior["Patrimonio_cierre"])]:
                    if pd.notna(comparativo) and pd.notna(original):
                        diferencia = comparativo - original
                        relativa = diferencia / abs(original) if original else None
                        control.append({
                            "Serie": serie, "Año_documento": año, "Concepto": concepto,
                            "Version_original": original, "Version_comparativa": comparativo,
                            "Diferencia": diferencia, "Diferencia_%": relativa,
                            "Resultado": "Igual" if abs(diferencia) < 0.5 else "Reexpresado",
                        })

    anual_df = pd.DataFrame(anual)
    control_df = pd.DataFrame(control)

    resumen = []
    for serie in ORDEN_SERIES:
        filas = anual_df[anual_df["Serie"] == serie]
        ok = filas[filas["Estado"].isin(["OK", "Patrimonio negativo"])]
        reexp = control_df[(control_df["Serie"] == serie) & (control_df["Resultado"] == "Reexpresado")] \
            if not control_df.empty else pd.DataFrame()
        es_banco = serie in BANCOS
        resumen.append({
            "Serie": serie,
            "Fuente": "Estados financieros del banco (PDF)" if es_banco else "CMF (XBRL)",
            "Identificador_fuente": "cache_bancos" if es_banco else f"RUT {EMPRESAS[serie]}",
            "Moneda": ", ".join(sorted(filas["Moneda"].dropna().unique())) if "Moneda" in filas else "",
            "Primera_fecha": f"{AÑOS_EVA[0]}",
            "Ultima_fecha": f"{AÑOS_EVA[-1]}",
            "Años_completos": len(ok),
            "Años_patrimonio_negativo": int((filas["Estado"] == "Patrimonio negativo").sum()),
            "Cifras_reexpresadas": len(reexp),
            "Estado": "OK" if len(ok) == len(AÑOS_EVA) else "Revisar",
        })

    parametros = pd.DataFrame({
        "Parametro": ["Fecha de proceso", "Fuente no bancos", "Fuente bancos", "Etiquetas XBRL",
                      "Regla", "Unidad", "Moneda", "Control", "Años"],
        "Valor": [
            datetime.now().strftime("%Y-%m-%d %H:%M"),
            "CMF, estados financieros consolidados IFRS de diciembre en XBRL (cache_cmf/)",
            f"{ARCHIVO_BANCOS} (Compendio de Normas Contables de la CMF)",
            f"{TAG_UTILIDAD}; {TAG_PATRIMONIO} (contextos sin dimensiones)",
            "Para cada año t: utilidad de t, patrimonio de cierre de t y de t-1 tomados del documento del año t",
            f"Millones de la moneda de reporte (XBRL dividido por {ESCALA:,}; bancos ya en millones)",
            "La de reporte de cada empresa, según la unidad del XBRL (CLP o USD)",
            "Reexpresiones: comparativo del documento t vs. cifra original del documento t-1",
            f"Años del EVA: {AÑOS_EVA[0]}-{AÑOS_EVA[-1]}; documentos {AÑOS_DOCUMENTOS[0]}-{AÑOS_DOCUMENTOS[-1]}",
        ],
    })

    documentos_salida = docs.reindex(columns=[
        "Serie", "Año", "Fuente", "Documento", "Moneda", "Utilidad", "Utilidad_anio_anterior",
        "Patrimonio_cierre", "Patrimonio_cierre_anio_anterior", "Ubicacion", "Estado"])
    documentos_salida["_orden"] = documentos_salida["Serie"].map({s: i for i, s in enumerate(ORDEN_SERIES)})
    documentos_salida = documentos_salida.sort_values(["_orden", "Año"]).drop(columns="_orden")

    with pd.ExcelWriter(ARCHIVO_SALIDA, engine="openpyxl") as excel:
        pd.DataFrame(resumen).to_excel(excel, sheet_name="Resumen", index=False)
        anual_df.to_excel(excel, sheet_name="Anual", index=False)
        documentos_salida.to_excel(excel, sheet_name="Documentos", index=False)
        control_df.to_excel(excel, sheet_name="Control", index=False)
        parametros.to_excel(excel, sheet_name="Parametros", index=False)

    revisar = [r["Serie"] for r in resumen if r["Estado"] != "OK"]
    print(f"\nListo: {ARCHIVO_SALIDA}")
    print(f"Empresas completas: {len(resumen) - len(revisar)} de {len(resumen)}")
    if revisar:
        print("Revisar:", ", ".join(revisar))


if __name__ == "__main__":
    main()
