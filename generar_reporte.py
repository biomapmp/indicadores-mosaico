#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador de Reporte Mensual de Indicadores
Mosaico de Conservación Sierras de Ambato — Catamarca

Lee la planilla de indicadores (hoja "Indicadores"), calcula los avances
por los 5 ejes estratégicos y por los 3 pilares de Fundación Naturaleza
Argentina (Áreas protegidas, Especies y Medios de vida sostenibles), y
genera un informe Word (.docx) con tablas, gráficos y narrativa automática.

Uso:
    python3 generar_reporte.py
    python3 generar_reporte.py --archivo Indicadores_..._noviembre.xlsx
    python3 generar_reporte.py --mes "Noviembre" --anio 2026
    python3 generar_reporte.py --pdf        # además del Word, exporta PDF

El circuito es semi-automático: el equipo actualiza en la planilla las
columnas Estado, Avance % y Observaciones; luego se ejecuta este script.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from collections import Counter, OrderedDict
from datetime import datetime
from pathlib import Path

import numpy as np
import openpyxl

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap

from docx import Document
from docx.enum.section import WD_SECTION, WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

# ─────────────────────────────────────────────────────────────────────────────
# Paleta y constantes
# ─────────────────────────────────────────────────────────────────────────────

VERDE_OSC = RGBColor(0x1A, 0x3A, 0x0E)
VERDE = RGBColor(0x2A, 0x55, 0x18)
VERDE_MED = RGBColor(0x4A, 0x87, 0x30)
VERDE_CLARO = RGBColor(0x6A, 0xAE, 0x4E)
ARENA = RGBColor(0xB8, 0x78, 0x3A)
GRIS = RGBColor(0x5F, 0x6B, 0x5A)
BLANCO = RGBColor(0xFF, 0xFF, 0xFF)

HEX_VERDE = "1A3A0E"
HEX_VERDE_MED = "4A8730"
HEX_VERDE_CLARO = "EEF5E8"
HEX_ARENA = "B8783A"
HEX_GRIS = "6B7A66"
HEX_BORDE = "D9E2D0"
HEX_ZEBRA = "F5F8F2"
HEX_ROJO = "C0392B"
HEX_AMARILLO = "D9A400"
HEX_SIN = "C8D2C2"

PILAR_COLOR = {
    "Áreas protegidas": HEX_VERDE,
    "Especies": HEX_VERDE_MED,
    "Medios de vida sostenibles": HEX_ARENA,
}
PILAR_COLOR_MPL = {
    "Áreas protegidas": "#1a3a0e",
    "Especies": "#4a8730",
    "Medios de vida sostenibles": "#b8783a",
}

SEM_FILL = {
    "Verde": "4A8730",
    "Amarillo": "D9A400",
    "Rojo": "C0392B",
    "Sin dato": "C8D2C2",
}
SEM_TEXT = {
    "Verde": BLANCO,
    "Amarillo": RGBColor(0x3A, 0x2A, 0x00),
    "Rojo": BLANCO,
    "Sin dato": GRIS,
}

MESES = {
    "enero": "Enero", "febrero": "Febrero", "marzo": "Marzo",
    "abril": "Abril", "mayo": "Mayo", "junio": "Junio",
    "julio": "Julio", "agosto": "Agosto", "septiembre": "Septiembre",
    "setiembre": "Septiembre", "octubre": "Octubre", "noviembre": "Noviembre",
    "diciembre": "Diciembre",
}
MESES_NUM = {v.lower(): i for i, v in enumerate(
    ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio",
     "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"], 1)}

DEF_PILARES = {
    "Áreas protegidas": (
        "Creación y consolidación de áreas protegidas conectadas a través de "
        "mosaicos de conservación. Articula con comunidades, gobiernos y otros "
        "actores para construir acuerdos, fortalecer capacidades locales e "
        "impulsar políticas públicas."
    ),
    "Especies": (
        "Investigación y monitoreo de la biodiversidad integrando conocimiento "
        "científico y saberes comunitarios. Genera información para diseñar "
        "estrategias efectivas de protección de especies y hábitats."
    ),
    "Medios de vida sostenibles": (
        "Acompañamiento de iniciativas productivas, turísticas y educativas que "
        "integran conservación y desarrollo local. Promueve economías sostenibles, "
        "fortalece organizaciones locales y pone en valor las identidades culturales."
    ),
}


# ─────────────────────────────────────────────────────────────────────────────
# Utilidades de datos
# ─────────────────────────────────────────────────────────────────────────────

def sin_tildes(texto: str) -> str:
    return "".join(
        c for c in unicodedata.normalize("NFKD", texto)
        if not unicodedata.combining(c)
    ).lower()


def parse_pct(valor):
    """Convierte 60, '60', '60%', ' 60,0 %' en float. Devuelve None si vacío."""
    if valor is None:
        return None
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        return float(valor)
    texto = str(valor).strip().replace("%", "").replace(",", ".")
    if not texto:
        return None
    try:
        return float(texto)
    except ValueError:
        m = re.search(r"-?\d+(?:\.\d+)?", texto)
        return float(m.group()) if m else None


def texto_limpio(valor) -> str:
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    return str(valor).strip()


def fmt_pct(valor, decimales=0) -> str:
    if valor is None:
        return "s/d"
    if decimales == 0:
        return f"{valor:.0f}%"
    return f"{valor:.{decimales}f}%".replace(".", ",")


def promedio(valores):
    datos = [v for v in valores if v is not None]
    return sum(datos) / len(datos) if datos else None


def clasificar(avance, cfg):
    if avance is None:
        return "Sin dato"
    if avance >= cfg["umbral_verde"]:
        return "Verde"
    if avance >= cfg["umbral_amarillo"]:
        return "Amarillo"
    return "Rojo"


def eje_numero(eje: str) -> int:
    m = re.search(r"Eje\s*(\d+)", eje, re.I)
    return int(m.group(1)) if m else 99


def eje_corto(eje: str) -> str:
    m = re.match(r"Eje\s*\d+\s*:\s*(.+)", eje, re.I)
    return m.group(1).strip() if m else eje.strip()


def eje_etiqueta(eje: str) -> str:
    m = re.match(r"Eje\s*(\d+)\s*:\s*(.+)", eje, re.I)
    return f"Eje {m.group(1)} · {m.group(2).strip()}" if m else eje


def corto(texto: str, maximo: int = 68) -> str:
    texto = texto.strip()
    if len(texto) <= maximo:
        return texto
    recorte = texto[: maximo + 1]
    if " " in recorte:
        recorte = recorte.rsplit(" ", 1)[0]
    return recorte.rstrip(" ,;:.") + "…"


def plural(n, singular, plural_=None):
    return singular if n == 1 else (plural_ or singular + "s")


def unir_lista(items):
    items = [i for i in items if i]
    if not items:
        return ""
    if len(items) == 1:
        return items[0]
    return ", ".join(items[:-1]) + " y " + items[-1]


# ─────────────────────────────────────────────────────────────────────────────
# Carga de la planilla
# ─────────────────────────────────────────────────────────────────────────────

def buscar_planilla(cfg) -> Path:
    base = Path(__file__).resolve().parent
    if cfg.get("archivo_indicadores"):
        ruta = Path(cfg["archivo_indicadores"])
        if not ruta.is_absolute():
            ruta = base / ruta
        if ruta.exists():
            return ruta
    candidatos = []
    for p in base.glob("Indicadores_Mosaico_Ambato_*.xlsx"):
        nombre = p.name.lower()
        if "borrador" in nombre or "verificacion" in nombre or p.name.startswith("~$"):
            continue
        candidatos.append(p)
    if not candidatos:
        raise FileNotFoundError("No se encontró ninguna planilla de indicadores.")
    return max(candidatos, key=lambda p: p.stat().st_mtime)


def cargar_indicadores(ruta: Path, cfg):
    wb = openpyxl.load_workbook(ruta, data_only=True)
    if "Indicadores" not in wb.sheetnames:
        raise ValueError(f"La planilla {ruta.name} no tiene la hoja 'Indicadores'.")
    ws = wb["Indicadores"]

    header_row = None
    for i, fila in enumerate(ws.iter_rows(values_only=True), start=1):
        if fila and any(
            str(c).strip().lower().startswith("eje estratégico")
            for c in fila[:3] if c is not None
        ):
            header_row = i
            break
    if header_row is None:
        header_row = 5

    indicadores = []
    for fila in ws.iter_rows(min_row=header_row + 1, values_only=True):
        eje = texto_limpio(fila[0]) if len(fila) > 0 else ""
        nombre = texto_limpio(fila[2]) if len(fila) > 2 else ""
        if not eje or not nombre:
            continue
        registro = {
            "eje": eje,
            "eje_corto": eje_corto(eje),
            "eje_num": eje_numero(eje),
            "tipo": texto_limpio(fila[1]) if len(fila) > 1 else "",
            "indicador": nombre,
            "descripcion": texto_limpio(fila[3]) if len(fila) > 3 else "",
            "lb": texto_limpio(fila[4]) if len(fila) > 4 else "",
            "meta2026": texto_limpio(fila[5]) if len(fila) > 5 else "",
            "meta2027": texto_limpio(fila[6]) if len(fila) > 6 else "",
            "meta2028": texto_limpio(fila[7]) if len(fila) > 7 else "",
            "responsable": texto_limpio(fila[8]) if len(fila) > 8 else "",
            "frecuencia": texto_limpio(fila[9]) if len(fila) > 9 else "",
            "estado": texto_limpio(fila[10]) if len(fila) > 10 else "",
            "avance": parse_pct(fila[11]) if len(fila) > 11 else None,
            "observaciones": texto_limpio(fila[12]) if len(fila) > 12 else "",
        }
        registro["pilar"] = asignar_pilar(registro, cfg)
        registro["semaforo"] = clasificar(registro["avance"], cfg)
        indicadores.append(registro)

    indicadores.sort(key=lambda x: (x["eje_num"], x["indicador"]))
    return indicadores


def asignar_pilar(registro, cfg) -> str:
    mapeo = cfg.get("mapeo_pilares", {})
    if registro["indicador"] in mapeo:
        return mapeo[registro["indicador"]]
    nombre = sin_tildes(registro["indicador"])
    if any(k in nombre for k in [
        "especie", "biodivers", "habitat", "monitoreo", "carbono",
        "calidad del agua", "restaura", "inventario", "universidad",
    ]):
        return "Especies"
    if any(k in nombre for k in [
        "productor", "ingreso", "turismo", "visitante", "empleo",
        "emprendedor", "educacion", "comunicacion", "voluntari", "joven",
        "mujer", "comunidad", "satisfaccion", "escuela",
    ]):
        return "Medios de vida sostenibles"
    return cfg.get("pilar_por_defecto", "Áreas protegidas")


# ─────────────────────────────────────────────────────────────────────────────
# Agregaciones
# ─────────────────────────────────────────────────────────────────────────────

def agrupar(indicadores, clave: str):
    grupos = OrderedDict()
    for ind in indicadores:
        grupos.setdefault(ind[clave], []).append(ind)
    return grupos


def resumen_grupo(items, cfg):
    avances = [i["avance"] for i in items]
    con_dato = [a for a in avances if a is not None]
    conteo = Counter(i["semaforo"] for i in items)
    prom = promedio(avances)
    return {
        "n": len(items),
        "n_con_dato": len(con_dato),
        "cobertura": (len(con_dato) / len(items) * 100) if items else 0,
        "avance": prom,
        "semaforo": clasificar(prom, cfg),
        "verde": conteo.get("Verde", 0),
        "amarillo": conteo.get("Amarillo", 0),
        "rojo": conteo.get("Rojo", 0),
        "sin_dato": conteo.get("Sin dato", 0),
    }


def construir_resumen(indicadores, cfg):
    ejes = sorted(agrupar(indicadores, "eje").items(), key=lambda kv: eje_numero(kv[0]))
    pilares_orden = cfg["pilares"]
    pilares = [
        (p, [i for i in indicadores if i["pilar"] == p]) for p in pilares_orden
    ]
    total = resumen_grupo(indicadores, cfg)

    matriz = OrderedDict()
    for eje, items_eje in ejes:
        matriz[eje] = OrderedDict()
        for pilar, _ in pilares:
            items = [i for i in items_eje if i["pilar"] == pilar]
            matriz[eje][pilar] = {
                "items": items,
                "resumen": resumen_grupo(items, cfg),
            }

    return {
        "total": total,
        "ejes": [(e, items, resumen_grupo(items, cfg)) for e, items in ejes],
        "pilares": [(p, items, resumen_grupo(items, cfg)) for p, items in pilares],
        "matriz": matriz,
    }


def celda_matriz(resumen):
    if not resumen["n"]:
        return "—"
    txt = fmt_pct(resumen["avance"])
    return f"{txt}\n({resumen['n']})"


# ─────────────────────────────────────────────────────────────────────────────
# Gráficos
# ─────────────────────────────────────────────────────────────────────────────

def _config_mpl():
    plt.rcParams.update({
        "font.family": "DejaVu Sans",
        "font.size": 9,
        "axes.edgecolor": "#c9d6c2",
        "axes.labelcolor": "#1a3a0e",
        "text.color": "#1a3a0e",
        "xtick.color": "#4a5a45",
        "ytick.color": "#4a5a45",
        "axes.titlecolor": "#1a3a0e",
    })


def guardar_fig(fig, ruta):
    fig.savefig(ruta, dpi=220, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def grafico_barras(datos, ruta, titulo=None, colores=None, unidad="%"):
    _config_mpl()
    datos = list(datos)
    alto = max(2.2, 0.62 * len(datos) + 1.1)
    fig, ax = plt.subplots(figsize=(7.4, alto), dpi=220)
    etiquetas = [d[0] for d in datos]
    valores = [d[1] if d[1] is not None else 0 for d in datos]
    if colores is None:
        colores = [HEX_VERDE_MED] * len(datos)
    barras = ax.barh(range(len(datos)), valores, color=colores,
                     height=0.62, edgecolor="none", zorder=3)
    ax.set_yticks(range(len(datos)))
    ax.set_yticklabels(etiquetas, fontsize=8.5)
    ax.invert_yaxis()
    ax.set_xlim(0, 108)
    ax.set_xlabel("Avance promedio (%)", fontsize=8.5)
    ax.grid(axis="x", color="#e4ebdf", linewidth=0.8, zorder=0)
    for spine in ("top", "right", "left"):
        ax.spines[spine].set_visible(False)
    ax.spines["bottom"].set_color("#c9d6c2")
    ax.tick_params(axis="y", length=0)
    for i, (barra, valor, original) in enumerate(zip(barras, valores, [d[1] for d in datos])):
        etiqueta = "s/d" if original is None else f"{valor:.0f}{unidad}"
        ax.text(valor + 1.5, i, etiqueta, va="center", ha="left",
                fontsize=8.2, color="#1a3a0e", fontweight="bold")
    if titulo:
        ax.set_title(titulo, loc="left", fontsize=10.5, fontweight="bold", pad=10)
    fig.tight_layout()
    guardar_fig(fig, ruta)


def grafico_dona(resumen, ruta):
    _config_mpl()
    orden = ["Verde", "Amarillo", "Rojo", "Sin dato"]
    valores = [resumen["verde"], resumen["amarillo"], resumen["rojo"], resumen["sin_dato"]]
    colores = ["#4a8730", "#d9a400", "#c0392b", "#c8d2c2"]
    pares = [(o, v, c) for o, v, c in zip(orden, valores, colores) if v > 0]
    if not pares:
        return
    fig, ax = plt.subplots(figsize=(5.6, 4.0), dpi=220)
    wedges, _ = ax.pie(
        [p[1] for p in pares], colors=[p[2] for p in pares],
        startangle=90, counterclock=False,
        wedgeprops=dict(width=0.36, edgecolor="white", linewidth=1.5),
    )
    ax.text(0, 0.08, str(resumen["n"]), ha="center", va="center",
            fontsize=22, fontweight="bold", color="#1a3a0e")
    ax.text(0, -0.20, "indicadores", ha="center", va="center",
            fontsize=8.5, color="#5f6b5a")
    etiquetas = [f"{p[0]}  ({p[1]})" for p in pares]
    ax.legend(wedges, etiquetas, loc="center left", bbox_to_anchor=(1.0, 0.5),
              frameon=False, fontsize=8.5)
    ax.set_aspect("equal")
    fig.tight_layout()
    guardar_fig(fig, ruta)


def grafico_matriz(ejes, pilares, matriz, ruta):
    _config_mpl()
    filas = [eje_corto(e) for e, _, _ in ejes]
    columnas = ["Áreas\nprotegidas", "Especies", "Medios de vida\nsostenibles"]
    datos = np.full((len(ejes), len(pilares)), np.nan)
    conteos = np.zeros((len(ejes), len(pilares)), dtype=int)
    for i, (eje, _, _) in enumerate(ejes):
        for j, pilar in enumerate(pilares):
            r = matriz[eje][pilar]["resumen"]
            conteos[i, j] = r["n"]
            if r["avance"] is not None:
                datos[i, j] = r["avance"]

    cmap = LinearSegmentedColormap.from_list(
        "fna", ["#f6efe5", "#e4efdc", "#a8cc8c", "#4a8730", "#1a3a0e"]
    )
    cmap.set_bad("#ffffff")
    fig, ax = plt.subplots(figsize=(7.6, max(2.8, 0.78 * len(ejes) + 1.6)), dpi=220)
    ax.imshow(np.ma.masked_invalid(datos), cmap=cmap, vmin=0, vmax=100, aspect="auto")
    ax.set_xticks(range(len(pilares)))
    ax.set_xticklabels(columnas, fontsize=8.5)
    ax.set_yticks(range(len(ejes)))
    ax.set_yticklabels(filas, fontsize=8.5)
    ax.tick_params(length=0)
    for spine in ax.spines.values():
        spine.set_visible(False)

    for i in range(len(ejes)):
        for j in range(len(pilares)):
            n = conteos[i, j]
            if n == 0:
                ax.add_patch(plt.Rectangle((j - 0.5, i - 0.5), 1, 1,
                                           facecolor="#fbfcfa", edgecolor="#e6ede1",
                                           linewidth=0.8, zorder=2))
                ax.text(j, i, "sin\nindicadores", ha="center", va="center",
                        fontsize=6.8, color="#9aa694", zorder=3)
            else:
                valor = datos[i, j]
                etiqueta = "s/d" if np.isnan(valor) else f"{valor:.0f}%"
                color = "white" if (not np.isnan(valor) and valor >= 48) else "#1a3a0e"
                ax.text(j, i - 0.08, etiqueta, ha="center", va="center",
                        fontsize=9.5, color=color, fontweight="bold", zorder=3)
                ax.text(j, i + 0.24, f"{n} indicador{'es' if n != 1 else ''}",
                        ha="center", va="center", fontsize=6.8,
                        color=color, zorder=3, alpha=0.9)

    cbar = fig.colorbar(plt.cm.ScalarMappable(cmap=cmap, norm=plt.Normalize(0, 100)),
                        ax=ax, fraction=0.035, pad=0.03)
    cbar.set_label("Avance promedio (%)", fontsize=8)
    cbar.ax.tick_params(labelsize=7.5)
    cbar.outline.set_visible(False)
    ax.set_title("Avance por eje y pilar de FNA", loc="left",
                 fontsize=10.5, fontweight="bold", pad=12)
    fig.tight_layout()
    guardar_fig(fig, ruta)


# ─────────────────────────────────────────────────────────────────────────────
# Utilidades de Word
# ─────────────────────────────────────────────────────────────────────────────

def _fuente(run, nombre="Montserrat"):
    run.font.name = nombre
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), nombre)


def configurar_estilos(doc):
    normal = doc.styles["Normal"]
    normal.font.name = "Montserrat"
    normal.font.size = Pt(10)
    normal.font.color.rgb = RGBColor(0x22, 0x2E, 0x1E)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.12
    rpr = normal.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(attr), "Montserrat")


TBLPR_ORDER = [
    "tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize",
    "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd",
    "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption",
    "tblDescription", "tblPrChange",
]
TCPR_ORDER = [
    "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd",
    "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
    "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
]
TRPR_ORDER = [
    "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter",
    "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
    "ins", "del", "trPrChange",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs",
    "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr",
    "pPrChange",
]


def _reordenar(elemento, orden):
    """Ordena los hijos XML según el esquema OOXML (Word es estricto)."""
    hijos = list(elemento)
    pos = {tag: i for i, tag in enumerate(orden)}
    hijos.sort(key=lambda el: pos.get(el.tag.split("}")[-1], len(orden)))
    for hijo in hijos:
        elemento.remove(hijo)
    for hijo in hijos:
        elemento.append(hijo)


def sombrear_celda(celda, hex_color):
    tc_pr = celda._tc.get_or_add_tcPr()
    for viejo in tc_pr.findall(qn("w:shd")):
        tc_pr.remove(viejo)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tc_pr.append(shd)
    _reordenar(tc_pr, TCPR_ORDER)


def bordes_tabla(tabla, color=HEX_BORDE, sz=4):
    tbl_pr = tabla._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for borde in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{borde}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color)
        borders.append(el)
    tbl_pr.append(borders)
    _reordenar(tbl_pr, TBLPR_ORDER)


def margenes_celda(tabla, top=45, bottom=45, left=80, right=80):
    tbl_pr = tabla._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for lado, valor in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        el = OxmlElement(f"w:{lado}")
        el.set(qn("w:w"), str(valor))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tbl_pr.append(mar)
    _reordenar(tbl_pr, TBLPR_ORDER)


def fijar_anchos_tabla(tabla, anchos_cm):
    """Fuerza layout fijo y anchos de columna reales (Word y LibreOffice)."""
    tabla.autofit = False
    tbl = tabla._tbl
    tbl_pr = tbl.tblPr
    for el in tbl_pr.findall(qn("w:tblLayout")):
        tbl_pr.remove(el)
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tbl_pr.append(layout)
    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(int(sum(anchos_cm) * 567)))
    tbl_w.set(qn("w:type"), "dxa")
    grid = tbl.find(qn("w:tblGrid"))
    if grid is not None:
        for gc, ancho in zip(grid.findall(qn("w:gridCol")), anchos_cm):
            gc.set(qn("w:w"), str(int(ancho * 567)))
    for i, ancho in enumerate(anchos_cm):
        tabla.columns[i].width = Cm(ancho)
        for row in tabla.rows:
            if i < len(row.cells):
                row.cells[i].width = Cm(ancho)
    _reordenar(tbl_pr, TBLPR_ORDER)


def repetir_encabezado(fila):
    tr_pr = fila._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set(qn("w:val"), "true")
    tr_pr.append(el)
    _reordenar(tr_pr, TRPR_ORDER)


def no_partir_fila(fila):
    tr_pr = fila._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))
    _reordenar(tr_pr, TRPR_ORDER)


def escribir_celda(celda, texto, size=8.5, bold=False, color=None,
                   align=WD_ALIGN_PARAGRAPH.LEFT, italic=False):
    celda.text = ""
    p = celda.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    run = p.add_run(str(texto))
    _fuente(run)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    celda.vertical_alignment = WD_ALIGN_VERTICAL.CENTER


def agregar_tabla(doc, encabezados, filas, anchos_cm, font_size=8.5,
                  header_fill=HEX_VERDE, header_size=None,
                  alinear_centro=None, semaforo_col=None,
                  rellenos_celda=None, bold_primera_col=False,
                  zebra=True):
    tabla = doc.add_table(rows=1, cols=len(encabezados))
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = False
    bordes_tabla(tabla)
    margenes_celda(tabla)
    header_size = header_size or font_size

    hdr = tabla.rows[0]
    repetir_encabezado(hdr)
    for i, texto in enumerate(encabezados):
        celda = hdr.cells[i]
        celda.width = Cm(anchos_cm[i])
        escribir_celda(celda, texto, size=header_size, bold=True,
                       color=BLANCO, align=WD_ALIGN_PARAGRAPH.CENTER)
        sombrear_celda(celda, header_fill)

    alinear_centro = set(alinear_centro or [])
    for r_idx, fila in enumerate(filas):
        row = tabla.add_row()
        no_partir_fila(row)
        for c_idx, valor in enumerate(fila):
            celda = row.cells[c_idx]
            celda.width = Cm(anchos_cm[c_idx])
            align = (WD_ALIGN_PARAGRAPH.CENTER if c_idx in alinear_centro
                     else WD_ALIGN_PARAGRAPH.LEFT)
            color = None
            if c_idx == semaforo_col and str(valor) in SEM_TEXT:
                color = SEM_TEXT[str(valor)]
            escribir_celda(celda, valor, size=font_size,
                           bold=(bold_primera_col and c_idx == 0),
                           color=color, align=align)
            if zebra and r_idx % 2 == 1:
                sombrear_celda(celda, HEX_ZEBRA)
            if semaforo_col is not None and c_idx == semaforo_col \
                    and str(valor) in SEM_FILL:
                sombrear_celda(celda, SEM_FILL[str(valor)])
        if rellenos_celda:
            for (r, c), (fill, color) in rellenos_celda.items():
                if r == r_idx:
                    celda = row.cells[c]
                    sombrear_celda(celda, fill)
                    for p in celda.paragraphs:
                        for run in p.runs:
                            run.font.color.rgb = color
    fijar_anchos_tabla(tabla, anchos_cm)
    return tabla


def parrafo(doc, texto="", size=10, bold=False, italic=False, color=None,
            align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6,
            line_spacing=1.15):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if texto:
        run = p.add_run(texto)
        _fuente(run)
        run.font.size = Pt(size)
        run.bold = bold
        run.italic = italic
        if color is not None:
            run.font.color.rgb = color
    return p


def borde_inferior(parrafo, color=HEX_VERDE_MED, sz=10):
    p_pr = parrafo._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "4")
    bottom.set(qn("w:color"), color)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)
    _reordenar(p_pr, PPR_ORDER)


def h1(doc, texto):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(texto)
    _fuente(run)
    run.bold = True
    run.font.size = Pt(15.5)
    run.font.color.rgb = VERDE_OSC
    borde_inferior(p, HEX_VERDE_MED, 12)
    return p


def h2(doc, texto):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(13)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(texto)
    _fuente(run)
    run.bold = True
    run.font.size = Pt(12)
    run.font.color.rgb = VERDE
    return p


def h3(doc, texto):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    run = p.add_run(texto)
    _fuente(run)
    run.bold = True
    run.font.size = Pt(10.5)
    run.font.color.rgb = VERDE_MED
    return p


def vinetas(doc, textos, size=9.5):
    for texto in textos:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.left_indent = Cm(0.65)
        p.paragraph_format.first_line_indent = Cm(-0.35)
        run = p.add_run(texto)
        _fuente(run)
        run.font.size = Pt(size)


def caja(doc, titulo, texto, color_fondo="EEF5E8", color_borde=HEX_VERDE_MED):
    tabla = doc.add_table(rows=1, cols=1)
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = False
    tabla.columns[0].width = Cm(17.0)
    celda = tabla.rows[0].cells[0]
    celda.width = Cm(17.0)
    celda.text = ""
    sombrear_celda(celda, color_fondo)
    tc_pr = celda._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for lado, sz in (("top", 4), ("bottom", 4), ("right", 4), ("left", 22)):
        el = OxmlElement(f"w:{lado}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), str(sz))
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), color_borde if lado == "left" else "D9E2D0")
        borders.append(el)
    tc_pr.append(borders)
    _reordenar(tc_pr, TCPR_ORDER)
    p = celda.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(titulo)
    _fuente(run)
    run.bold = True
    run.font.size = Pt(9.5)
    run.font.color.rgb = VERDE_OSC
    p2 = celda.add_paragraph()
    p2.paragraph_format.space_after = Pt(0)
    run2 = p2.add_run(texto)
    _fuente(run2)
    run2.font.size = Pt(9)
    run2.font.color.rgb = RGBColor(0x33, 0x40, 0x2E)
    fijar_anchos_tabla(tabla, [17.0])


def agregar_campo(parrafo, instruccion):
    run = parrafo.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruccion
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    texto = OxmlElement("w:t")
    texto.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(texto)
    run._r.append(fld_end)
    _fuente(run)
    run.font.size = Pt(8)


def configurar_seccion(seccion, horizontal=False):
    if horizontal:
        seccion.orientation = WD_ORIENT.LANDSCAPE
        seccion.page_width = Cm(29.7)
        seccion.page_height = Cm(21)
        seccion.left_margin = Cm(1.5)
        seccion.right_margin = Cm(1.5)
        seccion.top_margin = Cm(1.6)
        seccion.bottom_margin = Cm(1.5)
    else:
        seccion.orientation = WD_ORIENT.PORTRAIT
        seccion.page_width = Cm(21)
        seccion.page_height = Cm(29.7)
        seccion.left_margin = Cm(1.9)
        seccion.right_margin = Cm(1.9)
        seccion.top_margin = Cm(1.9)
        seccion.bottom_margin = Cm(1.7)


def encabezado_pie(seccion, cfg, periodo):
    seccion.different_first_page_header_footer = True
    header = seccion.header
    p = header.paragraphs[0]
    p.text = ""
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(f"{cfg['titulo']}  ·  {periodo}")
    _fuente(run)
    run.font.size = Pt(7.5)
    run.font.color.rgb = VERDE_MED
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    borde_inferior(p, HEX_BORDE, 6)

    footer = seccion.footer
    f = footer.paragraphs[0]
    f.text = ""
    f.paragraph_format.tab_stops.add_tab_stop(Cm(17.1), WD_TAB_ALIGNMENT.RIGHT)
    run = f.add_run(cfg["organizacion"] + "\t")
    _fuente(run)
    run.font.size = Pt(7.5)
    run.font.color.rgb = GRIS
    run2 = f.add_run("Página ")
    _fuente(run2)
    run2.font.size = Pt(7.5)
    run2.font.color.rgb = GRIS
    agregar_campo(f, "PAGE")
    run3 = f.add_run(" de ")
    _fuente(run3)
    run3.font.size = Pt(7.5)
    run3.font.color.rgb = GRIS
    agregar_campo(f, "NUMPAGES")


# ─────────────────────────────────────────────────────────────────────────────
# Secciones del informe
# ─────────────────────────────────────────────────────────────────────────────

def portada(doc, resumen, cfg, periodo, ruta_planilla, fecha_gen):
    logo = Path(__file__).resolve().parent / cfg.get("logo", "logomosaico.png")
    if logo.exists():
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(24)
        p.add_run().add_picture(str(logo), width=Cm(3.6))

    parrafo(doc, "", space_after=0)
    parrafo(doc, cfg["organizacion"].upper(), size=10, bold=True,
            color=VERDE_MED, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=2)
    parrafo(doc, cfg["subtitulo"], size=11.5, bold=True, color=VERDE_OSC,
            align=WD_ALIGN_PARAGRAPH.CENTER, space_after=18)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(cfg["titulo"].upper())
    _fuente(run)
    run.bold = True
    run.font.size = Pt(26)
    run.font.color.rgb = VERDE_OSC

    parrafo(doc, cfg["programa"], size=10.5, color=VERDE,
            align=WD_ALIGN_PARAGRAPH.CENTER, space_after=10)

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(24)
    run = p.add_run(periodo.upper())
    _fuente(run)
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = ARENA

    # Chips de síntesis
    total = resumen["total"]
    chips = [
        ("Avance global", fmt_pct(total["avance"]), HEX_VERDE),
        ("Cobertura de datos", fmt_pct(total["cobertura"]), HEX_VERDE_MED),
        ("Indicadores", str(total["n"]), HEX_ARENA),
    ]
    tabla = doc.add_table(rows=1, cols=3)
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    tabla.autofit = False
    for i, (etiqueta, valor, color) in enumerate(chips):
        celda = tabla.rows[0].cells[i]
        celda.width = Cm(5.2)
        celda.text = ""
        sombrear_celda(celda, color)
        p1 = celda.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.space_before = Pt(6)
        p1.paragraph_format.space_after = Pt(0)
        r1 = p1.add_run(valor)
        _fuente(r1)
        r1.bold = True
        r1.font.size = Pt(18)
        r1.font.color.rgb = BLANCO
        p2 = celda.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(6)
        r2 = p2.add_run(etiqueta)
        _fuente(r2)
        r2.font.size = Pt(7.5)
        r2.font.color.rgb = BLANCO
    fijar_anchos_tabla(tabla, [5.2, 5.2, 5.2])

    parrafo(doc, "", space_after=0)
    parrafo(doc, "Fuente: " + ruta_planilla.name, size=8, color=GRIS,
            align=WD_ALIGN_PARAGRAPH.CENTER, space_after=1)
    parrafo(doc, "Generado el " + fecha_gen, size=8, color=GRIS,
            align=WD_ALIGN_PARAGRAPH.CENTER, space_after=0)
    doc.add_page_break()


def contenido_y_metodologia(doc, resumen, cfg, periodo, ruta_planilla):
    h1(doc, "Contenido")
    secciones = [
        "1. Resumen ejecutivo",
        "2. Avance por los cinco ejes estratégicos",
        "3. Avance por los tres pilares de FNA",
        "4. Matriz de integración Eje × Pilar",
        "5. Alertas y recomendaciones",
        "6. Anexo · Detalle de indicadores por eje",
        "7. Anexo · Ficha metodológica",
    ]
    for s in secciones:
        parrafo(doc, s, size=10, space_after=2)

    h1(doc, "Ficha metodológica")
    parrafo(doc,
            "Este reporte se genera de forma semi-automática a partir de la planilla "
            "mensual de indicadores del Mosaico de Conservación Sierras de Ambato. "
            "El equipo actualiza en la planilla las columnas Estado, Avance % y "
            "Observaciones; el generador procesa esos datos, calcula los avances y "
            "produce el informe con tablas, gráficos y textos de lectura.",
            size=9.5)

    h3(doc, "Los cinco ejes estratégicos del Plan de Acción 2026–2028")
    vinetas(doc, [f"{eje_etiqueta(e)} — {r['n']} indicadores"
                  for e, _, r in resumen["ejes"]])

    h3(doc, "Los tres pilares de Fundación Naturaleza Argentina")
    for pilar in cfg["pilares"]:
        r = next(r for p, _, r in resumen["pilares"] if p == pilar)
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        run = p.add_run(f"{pilar} ({r['n']} indicadores). ")
        _fuente(run)
        run.bold = True
        run.font.size = Pt(9.5)
        run.font.color.rgb = VERDE
        run2 = p.add_run(DEF_PILARES.get(pilar, ""))
        _fuente(run2)
        run2.font.size = Pt(9.5)

    h3(doc, "Regla de cálculo y semáforo")
    vinetas(doc, [
        "Avance por eje, pilar o combinación: promedio simple de los indicadores "
        "con avance cargado. Los indicadores sin dato no se computan en el promedio, "
        "pero sí se informan en la cobertura.",
        f"Cobertura de seguimiento: indicadores con avance cargado sobre el total "
        f"de indicadores del grupo, expresada en porcentaje.",
        f"Semáforo: verde ≥ {cfg['umbral_verde']}%; amarillo entre "
        f"{cfg['umbral_amarillo']}% y {cfg['umbral_verde'] - 1}%; rojo < "
        f"{cfg['umbral_amarillo']}%; sin dato cuando la celda de avance está vacía.",
        "Cada indicador se asigna a un pilar principal de FNA. El mapeo se encuentra "
        "en el archivo config_reporte.json y puede editarse sin tocar la planilla.",
        "La fuente de este reporte es la hoja 'Indicadores' de "
        f"{ruta_planilla.name}.",
    ])
    doc.add_page_break()


def resumen_ejecutivo(doc, resumen, cfg, periodo, ruta_graficos):
    total = resumen["total"]
    h1(doc, "1. Resumen ejecutivo")

    kpis = [
        ("Avance global", fmt_pct(total["avance"]), "Promedio simple de indicadores con dato"),
        ("Cobertura", fmt_pct(total["cobertura"]),
         f"{total['n_con_dato']} de {total['n']} indicadores con avance cargado"),
        ("En verde", str(total["verde"]), f"≥ {cfg['umbral_verde']}% de avance"),
        ("Requieren atención", str(total["rojo"] + total["sin_dato"]),
         f"{total['rojo']} en rojo y {total['sin_dato']} sin dato"),
    ]
    filas = [[k[0], k[1], k[2]] for k in kpis]
    agregar_tabla(
        doc, ["Indicador clave", "Valor", "Lectura"], filas,
        [4.0, 2.6, 10.4], font_size=8.5,
        alinear_centro=[1], bold_primera_col=True, zebra=True,
    )

    eje_mejor = max(resumen["ejes"], key=lambda x: (x[2]["avance"] is not None, x[2]["avance"] or 0))
    eje_peor = min(resumen["ejes"], key=lambda x: (x[2]["avance"] is None, x[2]["avance"] or 0))
    pilar_mejor = max(resumen["pilares"], key=lambda x: (x[2]["avance"] is not None, x[2]["avance"] or 0))
    pilar_peor = min(resumen["pilares"], key=lambda x: (x[2]["avance"] is None, x[2]["avance"] or 0))

    parrafo(doc,
            f"Al cierre de {periodo}, el sistema de indicadores registra un avance "
            f"promedio de {fmt_pct(total['avance'])} sobre los {total['n_con_dato']} "
            f"indicadores con dato cargado, lo que representa una cobertura de "
            f"seguimiento del {fmt_pct(total['cobertura'])} sobre un total de "
            f"{total['n']} indicadores. La distribución por semáforo muestra "
            f"{total['verde']} indicadores en verde (≥{cfg['umbral_verde']}%), "
            f"{total['amarillo']} en amarillo ({cfg['umbral_amarillo']}–"
            f"{cfg['umbral_verde'] - 1}%), {total['rojo']} en rojo "
            f"(<{cfg['umbral_amarillo']}%) y {total['sin_dato']} sin dato.",
            size=9.8)

    parrafo(doc,
            f"Por eje estratégico, {eje_etiqueta(eje_mejor[0])} presenta el mayor "
            f"avance relativo ({fmt_pct(eje_mejor[2]['avance'])}), mientras que "
            f"{eje_etiqueta(eje_peor[0])} registra el menor "
            f"({fmt_pct(eje_peor[2]['avance'])}). Por pilar de FNA, "
            f"{pilar_mejor[0]} alcanza {fmt_pct(pilar_mejor[2]['avance'])} y "
            f"{pilar_peor[0]} {fmt_pct(pilar_peor[2]['avance'])}. La matriz "
            f"Eje × Pilar permite identificar en qué combinaciones se concentra el "
            f"esfuerzo y dónde existen vacíos de seguimiento.",
            size=9.8)

    # Dona + logros/alertas en dos columnas mediante tabla contenedora
    ruta_dona = ruta_graficos / "semaforo.png"
    grafico_dona(total, ruta_dona)

    tabla = doc.add_table(rows=1, cols=2)
    tabla.autofit = False
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    celda_izq, celda_der = tabla.rows[0].cells
    celda_izq.width = Cm(7.2)
    celda_der.width = Cm(9.8)
    for celda in (celda_izq, celda_der):
        celda.text = ""
    fijar_anchos_tabla(tabla, [7.2, 9.8])

    p = celda_izq.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(str(ruta_dona), width=Cm(6.9))

    p = celda_der.paragraphs[0]
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("Logros del período")
    _fuente(r)
    r.bold = True
    r.font.size = Pt(10)
    r.font.color.rgb = VERDE

    con_dato = sorted(
        [i for i in todos_indicadores(resumen) if i["avance"] is not None],
        key=lambda i: i["avance"], reverse=True,
    )
    for ind in con_dato[:4]:
        p = celda_der.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Cm(0.3)
        run = p.add_run("•  ")
        _fuente(run)
        run.font.size = Pt(8.5)
        run.font.color.rgb = VERDE_MED
        run = p.add_run(f"{corto(ind['indicador'], 80)}: ")
        _fuente(run)
        run.font.size = Pt(8.5)
        run = p.add_run(fmt_pct(ind["avance"]))
        _fuente(run)
        run.bold = True
        run.font.size = Pt(8.5)
        run.font.color.rgb = VERDE

    p = celda_der.add_paragraph()
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run("Alertas")
    _fuente(r)
    r.bold = True
    r.font.size = Pt(10)
    r.font.color.rgb = RGBColor(0x9A, 0x2E, 0x22)

    criticos = sorted(
        [i for i in todos_indicadores(resumen)
         if i["avance"] is None or i["avance"] < cfg["umbral_amarillo"]],
        key=lambda i: (i["avance"] is None, i["avance"] if i["avance"] is not None else 0),
    )
    criticos_num = [i for i in criticos if i["avance"] is not None]
    sin_dato = [i for i in criticos if i["avance"] is None]
    muestra_alertas = criticos_num[:3] + sin_dato[:1]
    for ind in muestra_alertas:
        p = celda_der.add_paragraph()
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.left_indent = Cm(0.3)
        run = p.add_run("•  ")
        _fuente(run)
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0xC0, 0x39, 0x2B)
        run = p.add_run(f"{corto(ind['indicador'], 70)}: ")
        _fuente(run)
        run.font.size = Pt(8.5)
        run = p.add_run(fmt_pct(ind["avance"]) if ind["avance"] is not None else "sin dato")
        _fuente(run)
        run.bold = True
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0x9A, 0x2E, 0x22)

    parrafo(doc, "", space_after=2)
    totales = resumen["total"]
    caja(
        doc,
        "Lectura de conjunto",
        f"El avance global es de {fmt_pct(totales['avance'])} con una cobertura de "
        f"{fmt_pct(totales['cobertura'])}. {totales['verde']} indicadores están en "
        f"verde, {totales['amarillo']} en amarillo, {totales['rojo']} en rojo y "
        f"{totales['sin_dato']} sin dato. El reporte prioriza la lectura por eje "
        f"estratégico y por pilar de FNA para orientar la gestión mensual.",
    )
    doc.add_page_break()


def seccion_ejes(doc, resumen, cfg, ruta_graficos):
    h1(doc, "2. Avance por los cinco ejes estratégicos")
    parrafo(doc,
            "Los cinco ejes estructuran todas las acciones del Plan de Acción "
            "2026–2028. El siguiente gráfico muestra el avance promedio de cada eje, "
            "calculado sobre los indicadores con avance cargado en el período.",
            size=9.6)

    ruta = ruta_graficos / "ejes.png"
    grafico_barras(
        [(f"Eje {eje_numero(e)} · {eje_corto(e)}", r["avance"]) for e, _, r in resumen["ejes"]],
        ruta,
        colores=["#1a3a0e", "#2a5518", "#3a6e24", "#4a8730", "#6aae4e"],
    )
    doc.add_picture(str(ruta), width=Cm(16.6))

    filas = []
    for e, _, r in resumen["ejes"]:
        filas.append([
            f"Eje {eje_numero(e)} · {eje_corto(e)}",
            str(r["n"]), fmt_pct(r["avance"]), fmt_pct(r["cobertura"]),
            str(r["verde"]), str(r["amarillo"]), str(r["rojo"]), str(r["sin_dato"]),
            r["semaforo"],
        ])
    agregar_tabla(
        doc,
        ["Eje estratégico", "Ind.", "Avance", "Cob.", "V", "A", "R", "S/D", "Estado"],
        filas,
        [6.2, 1.2, 1.6, 1.4, 0.9, 0.9, 0.9, 1.0, 2.3],
        font_size=8, header_size=7.8,
        alinear_centro=[1, 2, 3, 4, 5, 6, 7, 8],
        semaforo_col=8, bold_primera_col=True,
    )
    parrafo(doc, "V = verde · A = amarillo · R = rojo · S/D = sin dato · Cob. = cobertura de seguimiento.",
            size=7.2, color=GRIS, space_before=2, space_after=8)

    for e, items, r in resumen["ejes"]:
        h3(doc, f"Eje {eje_numero(e)} · {eje_corto(e)}")
        pilar_pred = Counter(i["pilar"] for i in items).most_common(1)[0]
        con_dato = [i for i in items if i["avance"] is not None]
        con_dato.sort(key=lambda i: i["avance"], reverse=True)

        if not con_dato:
            texto = (
                f"El eje agrupa {r['n']} indicadores y no registra avance cargado "
                f"en el período. Su pilar predominante es {pilar_pred[0]} "
                f"({pilar_pred[1]} indicadores). Se recomienda completar el "
                f"seguimiento para poder evaluar su desempeño."
            )
        else:
            mejores = con_dato[:2]
            peores = [
                i for i in sorted(con_dato, key=lambda i: i["avance"])
                if i["avance"] < cfg["umbral_amarillo"]
            ][:2]
            fr_mejores = unir_lista(
                [f"{corto(i['indicador'], 72)} ({fmt_pct(i['avance'])})" for i in mejores]
            )
            texto = (
                f"Agrupa {r['n']} indicadores y registra un avance promedio de "
                f"{fmt_pct(r['avance'])}, con una cobertura de {fmt_pct(r['cobertura'])} "
                f"({r['n_con_dato']} de {r['n']} indicadores con dato). "
                f"Su pilar predominante es {pilar_pred[0]} "
                f"({pilar_pred[1]} {plural(pilar_pred[1], 'indicador', 'indicadores')}). "
                f"Se destacan {fr_mejores}. "
            )
            if peores:
                fr_peores = unir_lista(
                    [f"{corto(i['indicador'], 72)} ({fmt_pct(i['avance'])})" for i in peores]
                )
                texto += (
                    f"Requieren atención {fr_peores}. El eje concentra {r['rojo']} "
                    f"{plural(r['rojo'], 'indicador en rojo', 'indicadores en rojo')} "
                    f"y {r['sin_dato']} sin dato."
                )
            else:
                texto += (
                    "No se registran indicadores por debajo del umbral de alerta. "
                    f"El eje concentra {r['rojo']} en rojo y {r['sin_dato']} sin dato."
                )
        parrafo(doc, texto, size=9.2, space_after=4)


def seccion_pilares(doc, resumen, cfg, ruta_graficos):
    doc.add_page_break()
    h1(doc, "3. Avance por los tres pilares de FNA")
    parrafo(doc,
            "Los tres pilares expresan el modo de trabajo de Fundación Naturaleza "
            "Argentina. Cada indicador del plan se asigna a un pilar principal, lo "
            "que permite leer el avance del mosaico desde la mirada institucional "
            "de la Fundación.",
            size=9.6)

    ruta = ruta_graficos / "pilares.png"
    grafico_barras(
        [(p, r["avance"]) for p, _, r in resumen["pilares"]],
        ruta,
        colores=[PILAR_COLOR_MPL[p] for p, _, _ in resumen["pilares"]],
    )
    doc.add_picture(str(ruta), width=Cm(16.2))

    filas = []
    for p, _, r in resumen["pilares"]:
        filas.append([
            p, str(r["n"]), fmt_pct(r["avance"]), fmt_pct(r["cobertura"]),
            str(r["verde"]), str(r["amarillo"]), str(r["rojo"]), str(r["sin_dato"]),
            r["semaforo"],
        ])
    agregar_tabla(
        doc,
        ["Pilar de FNA", "Ind.", "Avance", "Cob.", "V", "A", "R", "S/D", "Estado"],
        filas,
        [5.6, 1.2, 1.6, 1.4, 0.9, 0.9, 0.9, 1.0, 2.3],
        font_size=8.2, header_size=7.8,
        alinear_centro=[1, 2, 3, 4, 5, 6, 7, 8],
        semaforo_col=8, bold_primera_col=True,
    )
    parrafo(doc, "V = verde · A = amarillo · R = rojo · S/D = sin dato · Cob. = cobertura de seguimiento.",
            size=7.2, color=GRIS, space_before=2, space_after=8)

    for pilar, items, r in resumen["pilares"]:
        h3(doc, f"{pilar} · {fmt_pct(r['avance'])} de avance")
        parrafo(doc, DEF_PILARES.get(pilar, ""), size=8.6, italic=True,
                color=GRIS, space_after=4)
        ejes_p = Counter(i["eje"] for i in items)
        detalle_ejes = sorted(ejes_p.items(), key=lambda kv: (-kv[1], eje_numero(kv[0])))
        fr_ejes = unir_lista(
            [f"Eje {eje_numero(e)} ({n})" for e, n in detalle_ejes[:3]]
        )
        avances_eje = []
        for e, _ in detalle_ejes:
            sub = [i["avance"] for i in items if i["eje"] == e and i["avance"] is not None]
            if sub:
                avances_eje.append((e, promedio(sub)))
        if avances_eje:
            mejor = max(avances_eje, key=lambda x: x[1])
            peor = min(avances_eje, key=lambda x: x[1])
            compara = (
                f"Su mayor avance se observa en el Eje {eje_numero(mejor[0])} "
                f"({fmt_pct(mejor[1])}) y el menor en el Eje {eje_numero(peor[0])} "
                f"({fmt_pct(peor[1])})."
            )
        else:
            compara = "No hay avances cargados que permitan comparar ejes."
        texto = (
            f"Concentra {r['n']} indicadores ({r['n'] / resumen['total']['n'] * 100:.0f}% "
            f"del total) y un avance promedio de {fmt_pct(r['avance'])}, con cobertura "
            f"de {fmt_pct(r['cobertura'])}. Se distribuye principalmente en "
            f"{fr_ejes}. {compara}"
        )
        parrafo(doc, texto, size=9.2, space_after=4)


def seccion_matriz(doc, resumen, cfg, ruta_graficos):
    doc.add_page_break()
    h1(doc, "4. Matriz de integración Eje × Pilar")
    parrafo(doc,
            "La matriz cruza los cinco ejes estratégicos con los tres pilares de FNA. "
            "Cada celda muestra el avance promedio y la cantidad de indicadores de esa "
            "combinación. Las celdas en blanco indican que no hay indicadores asignados "
            "a esa intersección.",
            size=9.6)

    ruta = ruta_graficos / "matriz.png"
    grafico_matriz(resumen["ejes"], cfg["pilares"], resumen["matriz"], ruta)
    doc.add_picture(str(ruta), width=Cm(16.8))

    encabezados = ["Pilar de FNA"] + [f"Eje {eje_numero(e)}" for e, _, _ in resumen["ejes"]] + ["Total"]
    filas = []
    rellenos = {}
    for r_idx, pilar in enumerate(cfg["pilares"]):
        fila = [pilar]
        for c_idx, (eje, _, _) in enumerate(resumen["ejes"], start=1):
            r = resumen["matriz"][eje][pilar]["resumen"]
            fila.append(celda_matriz(r))
            if r["n"] and r["avance"] is not None:
                intensidad = r["avance"]
                if intensidad >= 75:
                    fill, color = "4A8730", BLANCO
                elif intensidad >= 50:
                    fill, color = "A8CC8C", VERDE_OSC
                elif intensidad >= 25:
                    fill, color = "E4EFDC", VERDE_OSC
                else:
                    fill, color = "F6EFE5", RGBColor(0x7A, 0x52, 0x2A)
                rellenos[(r_idx, c_idx)] = (fill, color)
        r_p = next(r for p, _, r in resumen["pilares"] if p == pilar)
        fila.append(f"{fmt_pct(r_p['avance'])}\n({r_p['n']})")
        filas.append(fila)

    anchos = [4.4] + [2.1] * len(resumen["ejes"]) + [1.9]
    agregar_tabla(
        doc, encabezados, filas, anchos,
        font_size=7.8, header_size=7.5,
        alinear_centro=list(range(1, len(encabezados))),
        bold_primera_col=True, rellenos_celda=rellenos, zebra=False,
    )
    leyenda = unir_lista([f"Eje {eje_numero(e)}: {eje_corto(e)}" for e, _, _ in resumen["ejes"]])
    parrafo(doc, "Referencias — " + leyenda + ".", size=7.2, color=GRIS,
            space_before=2, space_after=8)

    # Lectura automática de la matriz
    celdas = []
    vacias = 0
    for e, _, _ in resumen["ejes"]:
        for p in cfg["pilares"]:
            r = resumen["matriz"][e][p]["resumen"]
            if r["n"] == 0:
                vacias += 1
            elif r["avance"] is not None:
                celdas.append((eje_numero(e), p, r["avance"], r["n"]))
    if celdas:
        fuerte = max(celdas, key=lambda x: x[2])
        debil = min(celdas, key=lambda x: x[2])
        parrafo(doc,
                f"La combinación con mayor avance es Eje {fuerte[0]} × {fuerte[1]} "
                f"({fmt_pct(fuerte[2])}, {fuerte[3]} "
                f"{plural(fuerte[3], 'indicador', 'indicadores')}). La de menor avance "
                f"es Eje {debil[0]} × {debil[1]} ({fmt_pct(debil[2])}, {debil[3]} "
                f"{plural(debil[3], 'indicador', 'indicadores')}). Hay {vacias} "
                f"combinaciones sin indicadores asignados.",
                size=9.2)
    else:
        parrafo(doc, "No hay avances cargados para leer la matriz en este período.",
                size=9.2)


def seccion_alertas(doc, resumen, cfg):
    doc.add_page_break()
    h1(doc, "5. Alertas y recomendaciones")
    criticos = sorted(
        [i for i in todos_indicadores(resumen)
         if i["avance"] is None or i["avance"] < cfg["umbral_amarillo"]],
        key=lambda i: (i["avance"] is None, i["avance"] if i["avance"] is not None else 0),
    )

    parrafo(doc,
            f"Se identificaron {len(criticos)} indicadores que requieren atención: "
            f"{resumen['total']['rojo']} en rojo (<{cfg['umbral_amarillo']}%) y "
            f"{resumen['total']['sin_dato']} sin dato. La siguiente tabla los ordena "
            f"de menor a mayor avance y señala el responsable de su seguimiento.",
            size=9.4)

    filas = []
    for ind in criticos[:20]:
        filas.append([
            corto(ind["indicador"], 64),
            ind["pilar"],
            fmt_pct(ind["avance"]) if ind["avance"] is not None else "—",
            ind["responsable"] or "—",
            ind["semaforo"],
        ])
    if not filas:
        filas = [["No se identificaron indicadores en alerta en el período.", "—", "—", "—", "—"]]
    agregar_tabla(
        doc, ["Indicador", "Pilar", "Avance", "Responsable", "Semáforo"],
        filas, [7.0, 3.0, 1.5, 3.0, 2.7],
        font_size=7.6, header_size=7.6,
        alinear_centro=[2, 4], semaforo_col=4, zebra=True,
    )
    if len(criticos) > 20:
        parrafo(doc, f"Se listan los primeros 20 casos; el detalle completo está en el anexo.",
                size=7.5, color=GRIS, space_before=1)

    h3(doc, "Recomendaciones de gestión")
    total = resumen["total"]
    peor_pilar = min(resumen["pilares"], key=lambda x: (x[2]["avance"] is None, x[2]["avance"] or 0))
    peor_eje = min(resumen["ejes"], key=lambda x: (x[2]["avance"] is None, x[2]["avance"] or 0))
    recomendaciones = []

    if total["sin_dato"]:
        pendientes = [i for i in todos_indicadores(resumen) if i["avance"] is None]
        por_resp = Counter(i["responsable"] or "sin responsable" for i in pendientes)
        resp_txt = ", ".join(f"{k} ({v})" for k, v in por_resp.most_common(3))
        recomendaciones.append(
            f"Completar la carga de los {total['sin_dato']} indicadores sin dato, "
            f"priorizando a los responsables con más pendientes: {resp_txt}."
        )
    if total["rojo"]:
        rojos = sorted(
            [i for i in todos_indicadores(resumen) if i["avance"] is not None
             and i["avance"] < cfg["umbral_amarillo"]],
            key=lambda i: i["avance"],
        )
        nombres = unir_lista([corto(i["indicador"], 55) for i in rojos[:3]])
        punto = "" if nombres.endswith("…") else "."
        recomendaciones.append(
            f"Diseñar un plan de recuperación para los {total['rojo']} indicadores "
            f"en rojo, comenzando por {nombres}{punto}"
        )
    if total["verde"]:
        recomendaciones.append(
            f"Sostener y documentar los {total['verde']} indicadores en verde, para "
            f"que funcionen como casos demostrativos y referencia de gestión."
        )
    recomendaciones.append(
        f"Reforzar el pilar {peor_pilar[0]} ({fmt_pct(peor_pilar[2]['avance'])}), "
        f"que presenta el menor avance relativo entre los tres pilares de FNA."
    )
    recomendaciones.append(
        f"Priorizar el eje {eje_numero(peor_eje[0])} · {eje_corto(peor_eje[0])} "
        f"({fmt_pct(peor_eje[2]['avance'])}), el de menor avance relativo del período."
    )
    totales = resumen["total"]
    if totales["cobertura"] < 100:
        recomendaciones.append(
            "Reforzar el circuito mensual de carga: planilla actualizada → revisión "
            "de responsables → generación automática del reporte."
        )
    vinetas(doc, recomendaciones)


def todos_indicadores(resumen):
    vistos = []
    for _, items, _ in resumen["ejes"]:
        vistos.extend(items)
    return vistos


def anexo_detalle(doc, resumen, cfg):
    seccion = doc.add_section(WD_SECTION.NEW_PAGE)
    configurar_seccion(seccion, horizontal=True)
    # hereda encabezado/pie de la sección anterior por vínculo
    h1(doc, "6. Anexo · Detalle de indicadores por eje")
    parrafo(doc,
            "Se presenta el detalle completo de los indicadores, agrupados por eje "
            "estratégico. Las columnas Estado y Observaciones conservan el texto "
            "cargado por el equipo en la planilla mensual.",
            size=9.2)

    for e, items, r in resumen["ejes"]:
        h3(doc, f"Eje {eje_numero(e)} · {eje_corto(e)} — {r['n']} indicadores · avance {fmt_pct(r['avance'])}")
        filas = []
        for ind in items:
            filas.append([
                ind["indicador"],
                ind["pilar"],
                ind["responsable"] or "—",
                ind["meta2026"] or "—",
                ind["estado"] or "—",
                fmt_pct(ind["avance"]) if ind["avance"] is not None else "—",
                ind["semaforo"],
                ind["observaciones"] or "—",
            ])
        agregar_tabla(
            doc,
            ["Indicador", "Pilar", "Responsable", "Meta 2026", "Estado / seguimiento", "Avance", "Semáforo", "Observaciones"],
            filas,
            [5.4, 2.4, 2.6, 2.7, 6.6, 1.3, 1.7, 3.9],
            font_size=7.1, header_size=7.0,
            alinear_centro=[5, 6], semaforo_col=6, zebra=True,
        )
        parrafo(doc, "", space_after=2)


def anexo_metodologia(doc, resumen, cfg, periodo, ruta_planilla, fecha_gen):
    doc.add_page_break()
    h1(doc, "7. Anexo · Ficha metodológica")
    h3(doc, "Fuente y circuito de actualización")
    vinetas(doc, [
        f"Planilla fuente: {ruta_planilla.name}, hoja 'Indicadores'.",
        f"Período del reporte: {periodo}.",
        f"Fecha de generación: {fecha_gen}.",
        "Circuito: el equipo actualiza Estado, Avance % y Observaciones en la "
        "planilla mensual; luego ejecuta 'python3 generar_reporte.py'. El sistema "
        "recalcula todos los cruces y reemplaza el informe del período.",
        "Los textos de lectura son automáticos y se basan en los datos cargados; "
        "no reemplazan la interpretación del equipo responsable.",
    ])

    h3(doc, "Criterios de cálculo")
    vinetas(doc, [
        "Avance promedio: promedio simple de los indicadores con avance numérico "
        "cargado. Los indicadores sin dato no participan del promedio.",
        "Cobertura: proporción de indicadores con avance cargado sobre el total del "
        "grupo analizado.",
        f"Semáforo: verde ≥ {cfg['umbral_verde']}%; amarillo "
        f"{cfg['umbral_amarillo']}–{cfg['umbral_verde'] - 1}%; rojo < "
        f"{cfg['umbral_amarillo']}%; sin dato.",
        "Los valores se expresan en porcentaje de avance respecto de la meta del "
        "período, tal como los carga el equipo en la planilla.",
    ])

    h3(doc, "Mapeo de indicadores a pilares")
    parrafo(doc,
            "La asignación de cada indicador a un pilar principal es una decisión "
            "metodológica editable. Se realizó priorizando la finalidad sustantiva del "
            "indicador: creación y gestión de áreas protegidas, generación de "
            "conocimiento y protección de especies, o desarrollo de medios de vida "
            "sostenibles con las comunidades. El mapeo completo está disponible en "
            "config_reporte.json.",
            size=8.6)

    h3(doc, "Composición de los pilares de FNA")
    filas = []
    for p, _, r in resumen["pilares"]:
        filas.append([p, str(r["n"]), fmt_pct(r["avance"]), fmt_pct(r["cobertura"]),
                      DEF_PILARES.get(p, "")])
    agregar_tabla(
        doc, ["Pilar", "Indicadores", "Avance", "Cobertura", "Definición"],
        filas, [4.0, 2.4, 2.0, 2.2, 15.0],
        font_size=8, alinear_centro=[1, 2, 3], bold_primera_col=True,
    )


# ─────────────────────────────────────────────────────────────────────────────
# Programa principal
# ─────────────────────────────────────────────────────────────────────────────

def cargar_config(ruta: Path):
    base = Path(__file__).resolve().parent
    cfg_path = base / "config_reporte.json"
    if not cfg_path.exists():
        raise FileNotFoundError("No se encontró config_reporte.json.")
    with open(cfg_path, "r", encoding="utf-8") as fh:
        cfg = json.load(fh)
    return cfg


def inferir_periodo(ruta: Path, cfg, mes_cli=None, anio_cli=None):
    anio = anio_cli or cfg.get("anio") or datetime.now().year
    mes = mes_cli or cfg.get("mes")
    if not mes:
        nombre = sin_tildes(ruta.stem)
        for clave, valor in MESES.items():
            if clave in nombre:
                mes = valor
                break
    if not mes:
        mes = MESES[datetime.now().strftime("%B").lower()] \
            if datetime.now().strftime("%B").lower() in MESES \
            else datetime.now().strftime("%B").capitalize()
    m = re.search(r"20\d{2}", ruta.stem)
    if m and not anio_cli and not cfg.get("anio"):
        anio = int(m.group())
    return f"{mes} {anio}", anio, mes


def main():
    parser = argparse.ArgumentParser(
        description="Genera el Reporte Mensual de Indicadores en Word."
    )
    parser.add_argument("--archivo", help="Ruta a la planilla .xlsx de indicadores.")
    parser.add_argument("--mes", help="Mes del reporte (ej. Noviembre).")
    parser.add_argument("--anio", type=int, help="Año del reporte (ej. 2026).")
    parser.add_argument("--salida", help="Ruta del .docx de salida.")
    parser.add_argument("--pdf", action="store_true", help="Exportar también a PDF con LibreOffice.")
    parser.add_argument("--json", action="store_true",
                        help="Imprimir un JSON con la ruta del reporte (uso interno del servidor).")
    args = parser.parse_args()

    base = Path(__file__).resolve().parent
    cfg = cargar_config(base / "config_reporte.json")
    if args.archivo:
        cfg["archivo_indicadores"] = args.archivo
    if args.mes:
        cfg["mes"] = args.mes
    if args.anio:
        cfg["anio"] = args.anio

    ruta_planilla = buscar_planilla(cfg)
    indicadores = cargar_indicadores(ruta_planilla, cfg)
    if not indicadores:
        raise ValueError("No se encontraron indicadores en la planilla.")
    resumen = construir_resumen(indicadores, cfg)
    periodo, anio, mes = inferir_periodo(ruta_planilla, cfg, args.mes, args.anio)
    fecha_gen = datetime.now().strftime("%d/%m/%Y %H:%M")

    carpeta_reportes = base / "Reportes"
    carpeta_reportes.mkdir(exist_ok=True)
    nombre = f"Reporte_Mensual_Indicadores_{mes}_{anio}.docx"
    salida = Path(args.salida) if args.salida else carpeta_reportes / nombre
    if not salida.is_absolute():
        salida = base / salida

    tmp = Path(tempfile.mkdtemp(prefix="reporte_", dir="/tmp/opencode"))
    try:
        doc = Document()
        configurar_estilos(doc)
        seccion = doc.sections[0]
        configurar_seccion(seccion)
        encabezado_pie(seccion, cfg, periodo)

        portada(doc, resumen, cfg, periodo, ruta_planilla, fecha_gen)
        contenido_y_metodologia(doc, resumen, cfg, periodo, ruta_planilla)
        resumen_ejecutivo(doc, resumen, cfg, periodo, tmp)
        seccion_ejes(doc, resumen, cfg, tmp)
        seccion_pilares(doc, resumen, cfg, tmp)
        seccion_matriz(doc, resumen, cfg, tmp)
        seccion_alertas(doc, resumen, cfg)
        anexo_detalle(doc, resumen, cfg)
        anexo_metodologia(doc, resumen, cfg, periodo, ruta_planilla, fecha_gen)

        doc.save(str(salida))
        print(f"✓ Reporte generado: {salida}")
        print(f"  Indicadores: {resumen['total']['n']} | "
              f"Avance global: {fmt_pct(resumen['total']['avance'])} | "
              f"Cobertura: {fmt_pct(resumen['total']['cobertura'])}")
        for p, _, r in resumen["pilares"]:
            print(f"  · {p}: {fmt_pct(r['avance'])} ({r['n']} indicadores)")

        if args.pdf:
            try:
                subprocess.run(
                    ["libreoffice", "--headless", "--convert-to", "pdf",
                     "--outdir", str(salida.parent), str(salida)],
                    check=True, capture_output=True, timeout=180,
                )
                print(f"✓ PDF generado: {salida.with_suffix('.pdf')}")
            except Exception as exc:
                print(f"⚠ No se pudo generar el PDF: {exc}", file=sys.stderr)

        if args.json:
            print("__JSON__" + json.dumps({
                "reporte": str(salida),
                "periodo": periodo,
                "avance": resumen["total"]["avance"],
                "cobertura": resumen["total"]["cobertura"],
            }, ensure_ascii=False))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    main()
