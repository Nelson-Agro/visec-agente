# -*- coding: utf-8 -*-
"""
planilla_visec.py — Arma la planilla Excel con los análisis VISEC de cada RENSPA.

Hojas:
  • Resumen               — cantidad de RENSPA por cuenta y estado.
  • Analisis por RENSPA   — una fila por RENSPA; la columna clave
                            (Superficie deforestada) va destacada.
  • Informes              — la foto del informe de la lupa de cada RENSPA,
                            con un enlace desde la hoja de análisis.

Entrada: lista de cuentas con el formato que genera agente_visec.py:
  [{"cuenta": "ESM", "cuit": "...", "razon_social": "...",
    "renspas": [{"renspa": "...", "estado_renspa": "VALIDO", ...,
                 "informe_png": "ruta/a/la/foto.png"}, ...]}, ...]
"""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FUENTE = "Arial"
VERDE = "2F6B3A"
ROJO = "C00000"
FILL_OK = PatternFill("solid", fgColor="DFF0D8")
FILL_MAL = PatternFill("solid", fgColor="F8D7DA")
FILL_GRIS = PatternFill("solid", fgColor="E9ECEF")
FILL_CAB = PatternFill("solid", fgColor=VERDE)
FILL_CAB_CLAVE = PatternFill("solid", fgColor=ROJO)
FILL_CLAVE = PatternFill("solid", fgColor="FFF2CC")
FINO = Side(style="thin", color="D0D5D0")
GRUESO = Side(style="medium", color=ROJO)
BORDE = Border(left=FINO, right=FINO, top=FINO, bottom=FINO)
BORDE_CLAVE = Border(left=GRUESO, right=GRUESO, top=FINO, bottom=FINO)

ANCHO_FOTO = 1000  # píxeles en la hoja Informes (la foto guarda su resolución completa)

# (encabezado, clave, ancho, tipo)  tipo: "ha" numérico, "clave" columna destacada
COLUMNAS = [
    ("Cuenta", "cuenta", 9, ""),
    ("RENSPA", "renspa", 20, ""),
    ("Estado", "estado_renspa", 12, ""),
    ("SUPERFICIE DEFORESTADA (ha)", "sup_deforestada", 17, "clave"),
    ("Zona roja OTBN (ha)", "otbn_zona_roja", 13, "ha"),
    ("Bosque 2020 (ha)", "bosque_2020", 12, "ha"),
    ("Bosque período analizado (ha)", "bosque_periodo", 14, "ha"),
    ("Área protegida", "area_protegida", 30, ""),
    ("Motivo / diagnóstico", "motivo", 55, ""),
    ("Fecha de análisis", "fecha_analisis", 18, ""),
    ("Informe", "informe", 13, ""),
    ("Observaciones", "nota", 45, ""),
]
COL = {clave: get_column_letter(i) for i, (_, clave, _, _) in enumerate(COLUMNAS, start=1)}


def a_hectareas(valor):
    """'13867.15 ha (excluída por subprotocolo)' -> (13867.15, 'excluída por subprotocolo')."""
    if valor is None or valor == "":
        return None, ""
    m = re.match(r"^\s*([\d.,]+)\s*ha\b\s*(.*)$", str(valor))
    if not m:
        return str(valor), ""
    return float(m.group(1).replace(",", "")), m.group(2).strip(" ()")


def area_protegida(r: dict) -> str:
    nombre = r.get("anp_nombre", "")
    if not nombre or nombre == "sin datos":
        return ""
    txt = nombre
    if r.get("anp_categoria") and r["anp_categoria"] != "sin datos":
        txt += f" ({r['anp_categoria']})"
    if r.get("anp_solapamiento"):
        txt += f" — solapamiento {r['anp_solapamiento']}"
    return txt


def diagnostico(r: dict) -> str:
    """Explica en una línea por qué el RENSPA es inválido (solo con datos del informe)."""
    if r.get("estado_renspa") == "SIN DATOS" or not r.get("eudr"):
        return "Sin validaciones en VISEC (no hay informe de análisis)."
    motivos = []
    defo, _ = a_hectareas(r.get("sup_deforestada"))
    if isinstance(defo, float) and defo > 0:
        motivos.append(f"Deforestación posterior a 2020: {defo:,.2f} ha")
    zona_roja, _ = a_hectareas(r.get("otbn_zona_roja"))
    if isinstance(zona_roja, float) and zona_roja > 0:
        motivos.append(f"Superposición con zona roja de Bosque Nativo (OTBN): {zona_roja:,.2f} ha")
    solap, extra = a_hectareas(r.get("anp_solapamiento"))
    if isinstance(solap, float) and solap > 0:
        motivos.append(f"Solapamiento con Área Natural Protegida: {solap:,.2f} ha" + (f" ({extra})" if extra else ""))
    if r.get("eudr", "").upper().startswith("INV"):
        return "; ".join(motivos) if motivos else "Inválido sin motivo detallado en el informe."
    return "Cumple." + (" Nota: " + "; ".join(motivos) if motivos else "")


def _cabecera(celda, clave=False):
    celda.font = Font(name=FUENTE, bold=True, color="FFFFFF", size=11 if clave else 10)
    celda.fill = FILL_CAB_CLAVE if clave else FILL_CAB
    celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    celda.border = BORDE


def _hoja_informes(wb, filas_con_foto):
    """Crea la hoja Informes con una foto por RENSPA. Devuelve {renspa_key: fila}."""
    hi = wb.create_sheet("Informes")
    hi["A1"] = "Informes de análisis VISEC (foto de la lupa de cada RENSPA)"
    hi["A1"].font = Font(name=FUENTE, bold=True, size=14, color=VERDE)
    hi.column_dimensions["A"].width = 3
    destinos = {}
    fila = 3
    for clave, titulo, ruta in filas_con_foto:
        hi.cell(row=fila, column=2, value=titulo).font = Font(name=FUENTE, bold=True, size=12, color=VERDE)
        destinos[clave] = fila
        img = XLImage(str(ruta))
        escala = min(1.0, ANCHO_FOTO / img.width)
        img.width, img.height = int(img.width * escala), int(img.height * escala)
        hi.add_image(img, f"B{fila + 1}")
        fila += int(img.height / 20) + 4  # ~20 px por fila
    return hi, destinos


def armar_planilla(cuentas: list[dict], ruta: Path, fecha: datetime | None = None) -> Path:
    fecha = fecha or datetime.now()
    wb = Workbook()

    # ------------------------------------------------------------------
    # Hoja: análisis por RENSPA
    # ------------------------------------------------------------------
    hd = wb.active
    hd.title = "Analisis por RENSPA"
    for c, (titulo, _, ancho, tipo) in enumerate(COLUMNAS, start=1):
        _cabecera(hd.cell(row=1, column=c, value=titulo), clave=(tipo == "clave"))
        hd.column_dimensions[get_column_letter(c)].width = ancho
    hd.row_dimensions[1].height = 42

    filas_con_foto = []
    fila = 2
    filas_por_clave = {}
    for cuenta in cuentas:
        for r in cuenta["renspas"]:
            datos = dict(r, cuenta=cuenta["cuenta"])
            datos["motivo"] = diagnostico(r)
            datos["area_protegida"] = area_protegida(r)
            foto = r.get("informe_png")
            clave_foto = f"{cuenta['cuenta']}|{r['renspa']}"
            if foto and Path(foto).exists():
                filas_con_foto.append((clave_foto, f"{cuenta['cuenta']} — RENSPA {r['renspa']} — {r.get('estado_renspa', '')}", foto))
                filas_por_clave[clave_foto] = fila
            for c, (_, clave, _, tipo) in enumerate(COLUMNAS, start=1):
                valor = datos.get(clave, "")
                if tipo in ("ha", "clave"):
                    valor, _ = a_hectareas(valor)
                celda = hd.cell(row=fila, column=c, value=valor if valor not in ("", None) else None)
                celda.font = Font(name=FUENTE, size=10, bold=(tipo == "clave"))
                celda.border = BORDE_CLAVE if tipo == "clave" else BORDE
                celda.alignment = Alignment(vertical="top", wrap_text=clave in ("motivo", "nota", "area_protegida"),
                                            horizontal="center" if tipo == "clave" else None)
                if tipo == "clave":
                    celda.fill = FILL_CLAVE
                if isinstance(valor, float):
                    celda.number_format = "#,##0.00"
            fila += 1
    ultima = max(fila - 1, 2)

    # Colores: estado y superficie deforestada > 0 en rojo
    c_est = COL["estado_renspa"]
    rango = f"{c_est}2:{c_est}{ultima}"
    hd.conditional_formatting.add(rango, FormulaRule(formula=[f'LEFT(UPPER({c_est}2),3)="INV"'], fill=FILL_MAL))
    hd.conditional_formatting.add(rango, FormulaRule(formula=[f'LEFT(UPPER({c_est}2),3)="VAL"'], fill=FILL_OK))
    hd.conditional_formatting.add(rango, FormulaRule(formula=[f'UPPER({c_est}2)="SIN DATOS"'], fill=FILL_GRIS))
    c_def = COL["sup_deforestada"]
    hd.conditional_formatting.add(f"{c_def}2:{c_def}{ultima}",
                                  CellIsRule(operator="greaterThan", formula=["0"],
                                             font=Font(name=FUENTE, bold=True, color=ROJO), fill=FILL_MAL))
    hd.freeze_panes = "D2"
    hd.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNAS))}{ultima}"

    # ------------------------------------------------------------------
    # Hoja: informes (fotos) + enlaces desde la hoja de análisis
    # ------------------------------------------------------------------
    if filas_con_foto:
        _, destinos = _hoja_informes(wb, filas_con_foto)
        c_inf = get_column_letter([k for _, k, _, _ in COLUMNAS].index("informe") + 1)
        for clave_foto, fila_det in filas_por_clave.items():
            celda = hd[f"{c_inf}{fila_det}"]
            celda.value = "Ver informe"
            celda.hyperlink = f"#'Informes'!B{destinos[clave_foto]}"
            celda.font = Font(name=FUENTE, size=10, color="0563C1", underline="single")

    # ------------------------------------------------------------------
    # Hoja: resumen (fórmulas sobre la hoja de análisis)
    # ------------------------------------------------------------------
    hr = wb.create_sheet("Resumen", 0)
    hr["A1"] = "Análisis VISEC por RENSPA — Resumen"
    hr["A1"].font = Font(name=FUENTE, bold=True, size=14, color=VERDE)
    hr["A2"] = f"Datos extraídos de carne.visec.com.ar el {fecha:%d/%m/%Y %H:%M}"
    hr["A2"].font = Font(name=FUENTE, italic=True, size=10, color="666666")

    cab = ["Cuenta", "CUIT", "Razón social", "RENSPA totales", "Válidos", "Inválidos", "Sin datos"]
    for c, t in enumerate(cab, start=1):
        _cabecera(hr.cell(row=4, column=c, value=t))
    for c, w in enumerate([10, 16, 40, 12, 10, 10, 10], start=1):
        hr.column_dimensions[get_column_letter(c)].width = w
    hr.row_dimensions[4].height = 30

    ref = "'Analisis por RENSPA'!"
    rng = lambda col: f"{ref}${col}$2:${col}${ultima}"
    ca, ce = COL["cuenta"], COL["estado_renspa"]
    fila_r = 5
    for cuenta in cuentas:
        vals = [cuenta["cuenta"], cuenta["cuit"], cuenta["razon_social"],
                f'=COUNTIF({rng(ca)},A{fila_r})',
                f'=COUNTIFS({rng(ca)},A{fila_r},{rng(ce)},"VALIDO")',
                f'=COUNTIFS({rng(ca)},A{fila_r},{rng(ce)},"INVALIDO")',
                f'=COUNTIFS({rng(ca)},A{fila_r},{rng(ce)},"SIN DATOS")']
        for c, v in enumerate(vals, start=1):
            celda = hr.cell(row=fila_r, column=c, value=v)
            celda.font = Font(name=FUENTE, size=10)
            celda.border = BORDE
        fila_r += 1
    hr.cell(row=fila_r, column=1, value="TOTAL").font = Font(name=FUENTE, bold=True, size=10)
    for c in range(4, 8):
        col = get_column_letter(c)
        celda = hr.cell(row=fila_r, column=c, value=f"=SUM({col}5:{col}{fila_r - 1})")
        celda.font = Font(name=FUENTE, bold=True, size=10)
        celda.border = BORDE

    notas = [
        "Cómo leer esta planilla:",
        "• 'Analisis por RENSPA': una fila por RENSPA. La columna destacada es la Superficie deforestada (en rojo si es mayor a 0).",
        "• 'Ver informe' lleva a la foto del informe de la lupa en la hoja 'Informes'.",
        "• Si la primera lupa todavía dice 'en proceso de carga', se usa el último informe completo (ver Observaciones).",
        "• 'Sin datos' = VISEC no tiene validaciones para ese RENSPA.",
    ]
    for i, t in enumerate(notas):
        hr.cell(row=fila_r + 2 + i, column=1, value=t).font = Font(name=FUENTE, size=10, bold=(i == 0))

    ruta.parent.mkdir(parents=True, exist_ok=True)
    wb.save(ruta)
    return ruta


if __name__ == "__main__":
    import json
    import sys

    archivos = sys.argv[1:-1]
    salida = Path(sys.argv[-1])
    cuentas = [json.loads(Path(a).read_text(encoding="utf-8")) for a in archivos]
    print(armar_planilla(cuentas, salida))
