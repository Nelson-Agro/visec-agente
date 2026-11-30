# -*- coding: utf-8 -*-
"""
=====================================================================
 AGENTE VISEC — Nelson Agro
=====================================================================
 Para cada cuenta configurada en .env (JSN, ESM, ...):
   1. Entra a https://carne.visec.com.ar con usuario y contraseña.
   2. Va a "Mi perfil" y lista todos los RENSPA.
   3. Para cada RENSPA abre "Historial de validaciones".
   4. Aprieta la primera lupa ("Detalles de validación") y guarda el
      informe de análisis: datos de texto + mapa 2020 + mapa actual
      + captura completa del informe.
      Si la primera lupa dice "en proceso de carga", usa la segunda
      (último informe completo) y lo deja anotado.
   5. Arma la planilla Excel con todos los RENSPA de todas las cuentas
      y la guarda en la carpeta VISEC (por defecto, dentro de PUBLICA).

 SOLO LECTURA: nunca toca "Eliminar perfil", "Solicitar modificación
 del polígono", "Guardar" ni nada que modifique datos en VISEC.

 Uso:
   python agente_visec.py               -> corrida completa
   python agente_visec.py --cuenta ESM  -> solo una cuenta
=====================================================================
"""
from __future__ import annotations

import argparse
import base64
import json
import os
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import quote

try:
    from dotenv import load_dotenv
    from playwright.sync_api import sync_playwright, Error as PlaywrightError
except ImportError as e:  # pragma: no cover
    print("\n[ERROR] Falta instalar una librería:", e)
    print("Ejecutá:  pip install -r requirements.txt  y  python -m playwright install chromium\n")
    sys.exit(1)

from planilla_visec import armar_planilla

BASE_DIR = Path(__file__).resolve().parent
load_dotenv(BASE_DIR / ".env")

URL_BASE = os.getenv("VISEC_URL_BASE", "https://carne.visec.com.ar").rstrip("/")
URL_LOGIN = f"{URL_BASE}/Identity/Account/Login"
URL_PERFIL = f"{URL_BASE}/App/MiPerfil"
PATRON_RENSPA = re.compile(r"\d{2}\.\d{3}\.\d\.\d{5}/\d{2}")


# ---------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------
def env(nombre: str, defecto: str = "") -> str:
    v = os.getenv(nombre)
    return v.strip() if v and v.strip() else defecto


def env_bool(nombre: str, defecto: bool) -> bool:
    v = env(nombre)
    return defecto if not v else v.lower() in ("1", "true", "si", "sí", "yes")


def cargar_cuentas(filtro: str | None) -> list[dict]:
    """Lee CUENTAS=JSN,ESM y, por cada una, <ALIAS>_USUARIO / <ALIAS>_CLAVE."""
    alias = [a.strip().upper() for a in env("CUENTAS", "JSN,ESM").split(",") if a.strip()]
    cuentas, errores = [], []
    for a in alias:
        if filtro and a != filtro.upper():
            continue
        usuario, clave = env(f"{a}_USUARIO"), env(f"{a}_CLAVE")
        if not usuario or not clave or "COMPLETAR" in (usuario + clave).upper():
            errores.append(f"Faltan {a}_USUARIO o {a}_CLAVE en el archivo .env")
            continue
        cuentas.append({"alias": a, "usuario": usuario, "clave": clave})
    if not (BASE_DIR / ".env").exists():
        errores.insert(0, 'No existe el archivo ".env" (copiá .env.example como .env y completalo).')
    if errores or not cuentas:
        print("\n[REVISÁ TU .env]")
        for e in errores or ["No hay cuentas para procesar."]:
            print("  -", e)
        sys.exit(1)
    return cuentas


def carpeta_salida() -> Path:
    """Carpeta VISEC donde se guarda todo. Por defecto ./salida/VISEC.
    En la PC de la oficina conviene apuntarla a la carpeta PUBLICA
    sincronizada de Google Drive, p. ej.  G:\\Mi unidad\\Publica\\VISEC"""
    ruta = env("CARPETA_VISEC")
    return Path(ruta).expanduser() if ruta else BASE_DIR / "salida" / "VISEC"


# ---------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------
def log(msg: str, nivel: str = "   ") -> None:
    print(f"{datetime.now():%H:%M:%S} {nivel} {msg}", flush=True)


def esperar(fn, segundos: float = 20, paso: float = 0.3):
    fin = time.time() + segundos
    while time.time() < fin:
        try:
            v = fn()
            if v:
                return v
        except Exception:
            pass
        time.sleep(paso)
    return None


def nombre_seguro(texto: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", texto).strip("_")


def campo(texto: str, patron: str) -> str:
    m = re.search(patron, texto)
    return m.group(1).strip() if m else ""


def parsear_informe(texto: str) -> dict:
    """Convierte el texto de la ventana 'Detalles de validación' en campos."""
    return {
        "eudr": campo(texto, r"EUDR 1115\s+(\S+)"),
        "fecha_analisis": campo(texto, r"Fecha de análisis:\s*(.+)"),
        "periodo": campo(texto, r"Período analizado:\s*(.+)"),
        "normativas_locales": campo(texto, r"Normativas Locales\s+(\S+)"),
        "anp_nombre": campo(texto, r"Nombre:\s*(.+)"),
        "anp_categoria": campo(texto, r"Categoría:\s*(.+)"),
        "anp_solapamiento": campo(texto, r"solapamiento:\s*(.+)"),
        "otbn_zona_roja": campo(texto, r"Zona roja[^:]*:\s*(.+)"),
        "libre_deforestacion": campo(texto, r"Libre de Deforestación\s+(\S+)"),
        "momento_deforestacion": campo(texto, r"Momento de deforestación:\s*(.+)"),
        "bosque_2020": campo(texto, r"Bosque en 2020:\s*(.+)"),
        "bosque_periodo": campo(texto, r"Bosque en período analizado:\s*(.+)"),
        "sup_deforestada": campo(texto, r"Superficie Deforestada:\s*(.+)"),
        "area_deforestada": campo(texto, r"Área Deforestada:\s*(.+)"),
    }


# ---------------------------------------------------------------------
# Pasos en VISEC
# ---------------------------------------------------------------------
def login(page, cuenta: dict) -> bool:
    log(f"Ingresando con {cuenta['alias']}...", ">>>")
    page.goto(URL_LOGIN, wait_until="domcontentloaded")
    page.fill("#Input_Username", cuenta["usuario"])
    page.fill("#Input_Password", cuenta["clave"])
    page.click('form button[type="submit"]:has-text("Ingresar")')
    ok = esperar(lambda: "/Identity/Account/Login" not in page.url, 30)
    if not ok:
        log(f"No se pudo ingresar con {cuenta['alias']} (¿contraseña incorrecta?).", "[X]")
        return False
    log(f"Ingreso correcto ({cuenta['alias']})", "[OK]")
    return True


def leer_perfil(page) -> dict:
    page.goto(URL_PERFIL, wait_until="domcontentloaded")
    esperar(lambda: page.locator('a[title="Historial de validaciones"]').count() > 0, 30)
    texto = page.inner_text("body")
    cuit = campo(texto, r"CUIT EMPRESA\s*\n\s*(\d{11})")
    if len(cuit) == 11:
        cuit = f"{cuit[:2]}-{cuit[2:10]}-{cuit[10]}"
    razon = campo(texto, r"PERSONA / EMPRESA\s*\n\s*(.+)")
    if not razon:  # el nombre está dentro de un <input>
        razon = page.locator("input").evaluate_all(
            "els => (els.find(e => e.offsetParent && e.value && isNaN(e.value)) || {}).value || ''")
    renspas = []
    for fila in page.locator("table tbody tr").all():
        m = PATRON_RENSPA.search(fila.inner_text())
        if m and m.group(0) not in renspas:
            renspas.append(m.group(0))
    return {"cuit": cuit, "razon_social": razon.strip(), "renspas": renspas}


def abrir_informe(page, renspa: str, fila_idx: int):
    """Aprieta la lupa de la fila indicada y devuelve el locator de la ventana."""
    filas = page.locator("table tbody tr")
    filas.nth(fila_idx).locator('a[title="Detalles de validación"]').click()
    modal = page.locator(".modal.show").filter(has_text=renspa)
    modal.wait_for(state="visible", timeout=20000)
    # Espera a que termine de cargar el contenido (texto + mapas)
    esperar(lambda: "Fecha de análisis" in modal.inner_text()
            or "en proceso de carga" in modal.inner_text(), 20)
    esperar(lambda: modal.locator("img").count() >= 2 or "en proceso de carga" in modal.inner_text(), 10)
    time.sleep(1)
    return modal


def cerrar_informe(page) -> None:
    try:
        page.locator(".modal.show .btn-close").first.click(timeout=3000)
        esperar(lambda: page.locator(".modal.show").count() == 0, 5)
    except Exception:
        page.keyboard.press("Escape")


def guardar_archivos_informe(modal, carpeta: Path, renspa: str) -> list[str]:
    """Guarda captura del informe y los mapas 2020 / actual."""
    carpeta.mkdir(parents=True, exist_ok=True)
    base = nombre_seguro(renspa)
    guardados = []
    try:
        ruta = carpeta / f"{base}_informe.jpg"
        # Se agranda la ventana del informe y los mapas (2 por fila) para que la foto
        # salga nítida y legible; la ventana del navegador es alta para que entre entero.
        modal.page.evaluate("""() => {
            const m = document.querySelector('.modal.show');
            const d = m.querySelector('.modal-dialog');
            if (d) { d.style.maxWidth = '1400px'; d.style.width = '1400px'; d.style.marginTop = '0px'; }
            m.querySelectorAll('img').forEach(i => {
                let p = i.parentElement;
                while (p && p !== m && !/\bcol/.test(p.className)) p = p.parentElement;
                if (p && p !== m) { p.style.flex = '0 0 50%'; p.style.maxWidth = '50%'; }
                i.style.width = '100%'; i.style.height = 'auto'; i.style.maxWidth = 'none';
            });
            m.scrollTop = 0;
        }""")
        time.sleep(1)
        modal.locator(".modal-content").first.screenshot(path=str(ruta), type="jpeg", quality=88)
        guardados.append(ruta.name)
    except Exception as e:
        log(f"No se pudo capturar el informe: {e}", "[!]")
    for i, img in enumerate(modal.locator("img").all()):
        src = img.get_attribute("src") or ""
        if not src.startswith("data:image"):
            continue
        ext = "png" if "png" in src[:30] else "jpg"
        nombre = ["mapa_2020", "mapa_actual"][i] if i < 2 else f"imagen_{i + 1}"
        ruta = carpeta / f"{base}_{nombre}.{ext}"
        ruta.write_bytes(base64.b64decode(src.split(",", 1)[1]))
        guardados.append(ruta.name)
    return guardados


def procesar_renspa(page, renspa: str, carpeta_informes: Path) -> dict:
    url = f"{URL_BASE}/App/MiPerfil/RenspasValidaciones/{quote(renspa.replace('/', '|'), safe='')}"
    page.goto(url, wait_until="domcontentloaded")
    resumen = esperar(lambda: next((t.strip().split("\n")[0] for t in page.locator("div, span").all_inner_texts()
                                     if t.strip().startswith(f"RENSPA {renspa}")), None), 30) or ""
    estado = resumen.split(":")[-1].strip().upper() if resumen else ""
    tiene_filas = esperar(lambda: page.locator('table tbody tr a[title="Detalles de validación"]').count() > 0, 8)
    if not tiene_filas:
        return {"renspa": renspa, "estado_renspa": estado or "SIN DATOS", "n_validaciones": 0,
                "nota": "Sin historial de validaciones en VISEC"}

    filas = page.locator("table tbody tr")
    n = filas.count()
    resultado = {"renspa": renspa, "estado_renspa": estado, "n_validaciones": n}
    notas = []

    for idx in range(min(n, 2)):
        celdas = [c.strip() for c in filas.nth(idx).locator("td").all_inner_texts()]
        modal = abrir_informe(page, renspa, idx)
        texto = modal.inner_text()
        if "Fecha de análisis" in texto:
            resultado.update(vig_desde=celdas[2] if len(celdas) > 2 else "",
                             vig_hasta=celdas[3] if len(celdas) > 3 else "",
                             estado_validacion=celdas[4] if len(celdas) > 4 else "")
            resultado.update(parsear_informe(texto))
            resultado["archivos"] = guardar_archivos_informe(modal, carpeta_informes, renspa)
            foto = carpeta_informes / f"{nombre_seguro(renspa)}_informe.jpg"
            if foto.exists():
                resultado["informe_png"] = str(foto)
            cerrar_informe(page)
            break
        cerrar_informe(page)
        notas.append(f"Lupa {idx + 1} (vigencia {celdas[2] if len(celdas) > 2 else '?'}-"
                     f"{celdas[3] if len(celdas) > 3 else '?'}): análisis en proceso de carga en VISEC.")
    if notas:
        if resultado.get("eudr"):
            notas.append("Se muestra el último informe completo.")
        resultado["nota"] = " ".join(notas)
    if not resultado.get("estado_renspa"):
        resultado["estado_renspa"] = resultado.get("eudr", "")
    return resultado


def procesar_cuenta(browser, cuenta: dict, carpeta_dia: Path) -> dict | None:
    context = browser.new_context(viewport={"width": 1470, "height": 2600}, device_scale_factor=1.4, locale="es-AR")
    context.set_default_timeout(45000)
    page = context.new_page()
    page.on("dialog", lambda d: d.dismiss())  # cualquier "¿Está seguro?" se cancela
    try:
        if not login(page, cuenta):
            return None
        perfil = leer_perfil(page)
        log(f"{cuenta['alias']}: {perfil['razon_social']} — {len(perfil['renspas'])} RENSPA")
        datos = {"cuenta": cuenta["alias"], "cuit": perfil["cuit"],
                 "razon_social": perfil["razon_social"], "renspas": []}
        carpeta_informes = carpeta_dia / cuenta["alias"]
        for i, r in enumerate(perfil["renspas"], start=1):
            try:
                res = procesar_renspa(page, r, carpeta_informes)
                log(f"  [{i}/{len(perfil['renspas'])}] {r}: {res.get('estado_renspa') or '?'}")
            except PlaywrightError as e:
                log(f"  [{i}] {r}: error {str(e)[:120]}", "[!]")
                res = {"renspa": r, "estado_renspa": "ERROR", "nota": f"Error al leer: {str(e)[:200]}"}
                cerrar_informe(page)
            datos["renspas"].append(res)
        return datos
    finally:
        context.close()


# ---------------------------------------------------------------------
# Programa principal
# ---------------------------------------------------------------------
def main() -> None:
    for flujo in (sys.stdout, sys.stderr):
        try:
            flujo.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
    parser = argparse.ArgumentParser(description="Agente VISEC — análisis por RENSPA")
    parser.add_argument("--cuenta", help="Procesar solo esta cuenta (p. ej. ESM)")
    args = parser.parse_args()

    cuentas = cargar_cuentas(args.cuenta)
    fecha = datetime.now()
    salida = carpeta_salida()
    carpeta_dia = salida / "informes" / f"{fecha:%Y-%m-%d}"
    log(f"Carpeta de salida: {salida}")

    resultados = []
    with sync_playwright() as p:
        try:
            browser = p.chromium.launch(headless=env_bool("HEADLESS", False), slow_mo=100)
        except PlaywrightError:
            print("\n[ERROR] Falta Chromium. Ejecutá:  python -m playwright install chromium\n")
            sys.exit(1)
        for cuenta in cuentas:
            datos = procesar_cuenta(browser, cuenta, carpeta_dia)
            if datos:
                resultados.append(datos)
        browser.close()

    if not resultados:
        log("No se pudo extraer información de ninguna cuenta.", "[X]")
        sys.exit(1)

    carpeta_dia.mkdir(parents=True, exist_ok=True)
    (carpeta_dia / "datos_visec.json").write_text(
        json.dumps(resultados, ensure_ascii=False, indent=2), encoding="utf-8")
    excel = armar_planilla(resultados, salida / f"Analisis_VISEC_RENSPA_{fecha:%Y-%m-%d}.xlsx", fecha)
    log(f"Planilla guardada: {excel}", "[OK]")
    log(f"Informes y mapas: {carpeta_dia}", "[OK]")
    if env_bool("ABRIR_PLANILLA", True):
        try:
            os.startfile(excel)  # Windows
        except AttributeError:
            os.system(f'open "{excel}"' if sys.platform == "darwin" else f'xdg-open "{excel}"')


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nCancelado.")
