# -*- coding: utf-8 -*-
"""
planilla_visec.py — Arma la planilla Excel con los análisis VISEC de cada RENSPA.

Recibe una lista de cuentas con este formato (el mismo que genera agente_visec.py):
  [{"cuenta": "ESM", "cuit": "...", "razon_social": "...",
    "renspas": [{"renspa": "...", "estado_renspa": "VALIDO", ...}, ...]}, ...]
"""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

FUENTE = "Arial"
VERDE = "2F6B3A"
FILL_OK = PatternFill("solid", fgColor="DFF0D8")
FILL_MAL = PatternFill("solid", fgColor="F8D7DA")
FILL_GRIS = PatternFill("solid", fgColor="E9ECEF")
FILL_CAB = PatternFill("solid", fgColor=VERDE)
BORDE = Border(*(Side(style="thin", color="D0D5D0"),) * 4)

# (encabezado, clave en el diccionario, ancho, ¿numérico en hectáreas?)
COLUMNAS = [
    ("Cuenta", "cuenta", 9, False),
    ("CUIT", "cuit", 15, False),
    ("Razón social", "razon_social", 30, False),
    ("RENSPA", "renspa", 20, False),
    ("Estado RENSPA", "estado_renspa", 14, False),
    ("Vigencia desde", "vig_desde", 13, False),
    ("Vigencia hasta", "vig_hasta", 13, False),
    ("Situación EUDR 1115", "eudr", 14, False),
    ("Motivo / diagnóstico", "motivo", 55, False),
    ("Fecha de análisis", "fecha_analisis", 19, False),
    ("Período analizado", "periodo", 24, False),
    ("Normativas locales", "normativas_locales", 13, False),
    ("ANP - Nombre", "anp_nombre", 30, False),
    ("ANP - Categoría", "anp_categoria", 24, False),
    ("ANP - Solapamiento (ha)", "anp_solapamiento", 14, True),
    ("OTBN - Zona roja (ha)", "otbn_zona_roja", 13, True),
    ("Libre de deforestación", "libre_deforestacion", 14, False),
    ("Momento de deforestación", "momento_deforestacion", 16, False),
    ("Bosque 2020 (ha)", "bosque_2020", 12, True),
    ("Bosque período analizado (ha)", "bosque_periodo", 14, True),
    ("Superficie deforestada (ha)", "sup_deforestada", 14, True),
    ("Área deforestada", "area_deforestada", 14, False),
    ("N° validaciones en historial", "n_validaciones", 12, False),
    ("Observaciones", "nota", 50, False),
]


def a_hectareas(valor):
    """'13867.15 ha (excluída por subprotocolo)' -> (13867.15, 'excluída por subprotocolo')."""
    if valor is None or valor == "":
        return None, ""
    m = re.match(r"^\s*([\d.,]+)\s*ha\b\s*(.*)$", str(valor))
    if not m:
        return str(valor), ""
    numero = float(m.group(1).replace(",", ""))
    extra = m.group(2).strip(" ()")
    return numero, extra


def diagnostico(r: dict) -> str:
    """Explica en una línea por qué el RENSPA es inválido (solo con datos del informe)."""
    if r.get("estado_renspa") == "SIN DATOS" or not r.get("eudr"):
        return "Sin validaciones en VISEC (no hay informe de análisis)."
    motivos = []
    zona_roja, _ = a_hectareas(r.get("otbn_zona_roja"))
    solap, extra_solap = a_hectareas(r.get("anp_solapamiento"))
    if isinstance(zona_roja, float) and zona_roja > 0:
        motivos.append(f"Superposición con zona roja de Bosque Nativo (OTBN): {zona_roja:,.2f} ha")
    if isinstance(solap, float) and solap > 0:
        txt = f"Solapamiento con Área Natural Protegida ({r.get('anp_nombre')}): {solap:,.2f} ha"
        if extra_solap:
            txt += f" — {extra_solap}"
        motivos.append(txt)
    defo, _ = a_hectareas(r.get("sup_deforestada"))
    if isinstance(defo, float) and defo > 0:
        motivos.append(
            f"Deforestación posterior a 2020: {defo:,.2f} ha "
            f"(bosque 2020: {r.get('bosque_2020')} → período: {r.get('bosque_periodo')})"
        )
    if r.get("eudr", "").upper().startswith("INV"):
        return "; ".join(motivos) if motivos else "Inválido sin motivo detallado en el informe."
    return "Cumple." + (" Nota: " + "; ".join(motivos) if motivos else "")


def _estilo_cabecera(celda):
    celda.font = Font(name=FUENTE, bold=True, color="FFFFFF", size=10)
    celda.fill = FILL_CAB
    celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    celda.border = BORDE


def armar_planilla(cuentas: list[dict], ruta: Path, fecha: datetime | None = None) -> Path:
    fecha = fecha or datetime.now()
    wb = Workbook()

    # ------------------------------------------------------------------
    # Hoja 1: análisis por RENSPA (una fila por RENSPA)
    # ------------------------------------------------------------------
    hd = wb.active
    hd.title = "Analisis por RENSPA"
    for c, (titulo, _, ancho, _) in enumerate(COLUMNAS, start=1):
        _estilo_cabecera(hd.cell(row=1, column=c, value=titulo))
        hd.column_dimensions[get_column_letter(c)].width = ancho
    hd.row_dimensions[1].height = 42

    fila = 2
    for cuenta in cuentas:
        for r in cuenta["renspas"]:
            datos = dict(r)
            datos.update(cuenta=cuenta["cuenta"], cuit=cuenta["cuit"], razon_social=cuenta["razon_social"])
            datos["motivo"] = diagnostico(r)
            notas = [r.get("nota", "")] if r.get("nota") else []
            for c, (_, clave, _, es_ha) in enumerate(COLUMNAS, start=1):
                valor = datos.get(clave, "")
                if es_ha:
                    valor, extra = a_hectareas(valor)
                    if extra:
                        notas.append(f"{COLUMNAS[c - 1][0]}: {extra}")
                if clave == "nota":
                    valor = " | ".join(n for n in notas if n)
                celda = hd.cell(row=fila, column=c, value=valor if valor != "" else None)
                celda.font = Font(name=FUENTE, size=10)
                celda.border = BORDE
                celda.alignment = Alignment(vertical="top", wrap_text=clave in ("motivo", "nota", "anp_nombre", "anp_categoria", "razon_social"))
                if es_ha and isinstance(valor, float):
                    celda.number_format = "#,##0.00"
            fila += 1
    ultima = fila - 1

    # Colores por estado (formato condicional: se mantiene si editan la planilla)
    for col_estado in ("E", "H", "L", "Q"):
        rango = f"{col_estado}2:{col_estado}{max(ultima, 2)}"
        hd.conditional_formatting.add(rango, FormulaRule(formula=[f'LEFT(UPPER({col_estado}2),3)="INV"'], fill=FILL_MAL))
        hd.conditional_formatting.add(rango, FormulaRule(formula=[f'LEFT(UPPER({col_estado}2),3)="VAL"'], fill=FILL_OK))
        hd.conditional_formatting.add(rango, FormulaRule(formula=[f'UPPER({col_estado}2)="SIN DATOS"'], fill=FILL_GRIS))
    hd.freeze_panes = "E2"
    hd.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNAS))}{ultima}"

    # ------------------------------------------------------------------
    # Hoja 2: resumen por cuenta (con fórmulas sobre la hoja de detalle)
    # ------------------------------------------------------------------
    hr = wb.create_sheet("Resumen", 0)
    hr["A1"] = "Análisis VISEC por RENSPA — Resumen"
    hr["A1"].font = Font(name=FUENTE, bold=True, size=14, color=VERDE)
    hr["A2"] = f"Datos extraídos de carne.visec.com.ar el {fecha:%d/%m/%Y %H:%M}"
    hr["A2"].font = Font(name=FUENTE, italic=True, size=10, color="666666")

    cab = ["Cuenta", "CUIT", "Razón social", "RENSPA totales", "Válidos", "Inválidos",
           "Sin datos", "Ha deforestadas (suma)", "Ha en zona roja OTBN (suma)"]
    for c, t in enumerate(cab, start=1):
        _estilo_cabecera(hr.cell(row=4, column=c, value=t))
    anchos = [10, 16, 38, 12, 10, 10, 10, 16, 18]
    for c, w in enumerate(anchos, start=1):
        hr.column_dimensions[get_column_letter(c)].width = w
    hr.row_dimensions[4].height = 32

    ref = "'Analisis por RENSPA'!"
    rng = lambda col: f"{ref}${col}$2:${col}${max(ultima, 2)}"
    fila_r = 5
    for cuenta in cuentas:
        vals = [
            cuenta["cuenta"], cuenta["cuit"], cuenta["razon_social"],
            f'=COUNTIF({rng("A")},A{fila_r})',
            f'=COUNTIFS({rng("A")},A{fila_r},{rng("E")},"VALIDO")',
            f'=COUNTIFS({rng("A")},A{fila_r},{rng("E")},"INVALIDO")',
            f'=COUNTIFS({rng("A")},A{fila_r},{rng("E")},"SIN DATOS")',
            f'=SUMIF({rng("A")},A{fila_r},{rng("U")})',
            f'=SUMIF({rng("A")},A{fila_r},{rng("P")})',
        ]
        for c, v in enumerate(vals, start=1):
            celda = hr.cell(row=fila_r, column=c, value=v)
            celda.font = Font(name=FUENTE, size=10)
            celda.border = BORDE
            if c >= 8:
                celda.number_format = "#,##0.00"
        fila_r += 1
    total = fila_r
    hr.cell(row=total, column=1, value="TOTAL").font = Font(name=FUENTE, bold=True, size=10)
    for c in range(4, 10):
        col = get_column_letter(c)
        celda = hr.cell(row=total, column=c, value=f"=SUM({col}5:{col}{total - 1})")
        celda.font = Font(name=FUENTE, bold=True, size=10)
        celda.border = BORDE
        if c >= 8:
            celda.number_format = "#,##0.00"

    notas = [
        "Cómo leer esta planilla:",
        "• Cada fila de 'Analisis por RENSPA' es el informe de la primera lupa del Historial de validaciones de VISEC.",
        "• Si la primera lupa todavía dice 'en proceso de carga', se usa el último informe completo y se aclara en Observaciones.",
        "• 'Sin datos' = VISEC no tiene validaciones para ese RENSPA.",
        "• 'Motivo / diagnóstico' resume los valores del informe que hacen inválido al RENSPA (zona roja OTBN, áreas protegidas, deforestación post 2020).",
        "• Hectáreas tal como las informa VISEC (fuente de imágenes: GeoSimple).",
    ]
    for i, t in enumerate(notas):
        celda = hr.cell(row=total + 2 + i, column=1, value=t)
        celda.font = Font(name=FUENTE, size=10, bold=(i == 0))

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
