from __future__ import annotations
 
import os
import re
import time
from datetime import datetime
from urllib.parse import urljoin
 
import pandas as pd
import pdfplumber
import requests
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
from parsing_facturas import (
    es_pdf_real,
    contar_paginas_pdf,
    detectar_tipo_factura,
    parse_factura_historial,
    _safe_path_fragment,
)
from excel_export import guardar_excel_consolidado
 
# =========================
# CONFIG
# =========================
UTE_LOGIN = "https://identityserver.ute.com.uy/Account/Login"
SERVICIOS_EN_LINEA = "https://www.ute.com.uy/clientes/tramites-y-servicios/servicios-en-linea"
AUTOSERVICIO_BASE = "https://autoservicio.ute.com.uy/SelfService/SSvcController/"
 
MAX_FACTURAS_VALIDAS = 24
 
 
# =========================
# Descarga PDF con cookies
# =========================
def cookies_to_requests(context) -> requests.Session:
    s = requests.Session()
    for c in context.cookies():
        s.cookies.set(c["name"], c["value"], domain=c.get("domain"), path=c.get("path"))
    s.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/pdf,application/octet-stream;q=0.9,*/*;q=0.8",
        "Accept-Language": "es-ES,es;q=0.9,en;q=0.8",
        "Connection": "keep-alive",
    })
    return s
 
 
def descargar_pdf_con_cookies(context, url: str, out_pdf: str) -> str | None:
    s = cookies_to_requests(context)
    try:
        r = s.get(url, allow_redirects=True, timeout=60)
        if r.status_code != 200:
            return None
        data = r.content
        if data[:5] != b"%PDF-":
            return None
        os.makedirs(os.path.dirname(out_pdf), exist_ok=True)
        with open(out_pdf, "wb") as f:
            f.write(data)
        return out_pdf
    except Exception:
        return None
 
 
def extraer_posibles_urls_pdf(html: str, base_url: str) -> list[str]:
    candidates = set()
    for m in re.findall(r"""href=["']([^"']+\.pdf[^"']*)["']""", html, flags=re.I):
        candidates.add(urljoin(base_url, m))
    for m in re.findall(r"""src=["']([^"']+\.pdf[^"']*)["']""", html, flags=re.I):
        candidates.add(urljoin(base_url, m))
    for m in re.findall(r"""(https?://[^\s"']+\.pdf[^\s"']*)""", html, flags=re.I):
        candidates.add(m)
    return list(candidates)
 
 
# =========================
# Navegacion UTE — helpers
# =========================
def esperar_frame_autoservicio(page, timeout_ms: int = 40000):
    patrones_url = [
        re.compile(r"autoservicio\.ute\.com\.uy", re.I),
        re.compile(r"selfservice", re.I),
    ]
    for _ in range(max(1, timeout_ms // 250)):
        for fr in page.frames:
            fr_url = (fr.url or "").strip()
            if fr_url and any(p.search(fr_url) for p in patrones_url):
                return fr
        for sel in [
            "iframe[src*='autoservicio']",
            "iframe[src*='SelfService']",
            "iframe[name*='autoservicio' i]",
            "iframe[id*='autoservicio' i]",
            "iframe[src*='ute.com.uy']",
        ]:
            loc = page.locator(sel)
            if loc.count() > 0:
                try:
                    fr = loc.first.content_frame()
                    if fr:
                        return fr
                except Exception:
                    pass
        page.wait_for_timeout(250)
    return None
 
 
def _resumen_frames_debug(page, max_items: int = 8) -> str:
    frames = []
    for fr in page.frames:
        try:
            u = (fr.url or "").strip()
        except Exception:
            u = ""
        if u:
            frames.append(u)
    vistos = list(dict.fromkeys(frames))
    if len(vistos) > max_items:
        return " | ".join(vistos[:max_items]) + f" | ... (+{len(vistos) - max_items})"
    return " | ".join(vistos) if vistos else "(sin frames con URL)"
 
 
def _es_error_frame_detached(exc: Exception) -> bool:
    msg = str(exc).lower()
    return (
        "frame was detached" in msg
        or "execution context was destroyed" in msg
        or "target page, context or browser has been closed" in msg
    )
 
 
def _reenganchar_frame(page, frame):
    try:
        if frame and not frame.is_detached():
            return frame
    except Exception:
        pass
    return esperar_frame_autoservicio(page)


def _esperar_tabla_libre(frame, timeout_ms: int = 12000):
    """Espera que el overlay de loading de jTable desaparezca antes de hacer click."""
    try:
        frame.locator("div.jtable-busy-panel-background").wait_for(state="hidden", timeout=timeout_ms)
    except Exception:
        pass
 
 
def recolectar_todas_las_cuentas(frame, page) -> list[str]:
    cuentas = []
    pagina = 1
    reintentos_detach = 0
    while True:
        try:
            frame = _reenganchar_frame(page, frame)
            if not frame:
                break
            frame.locator("tr.jtable-data-row").first.wait_for(state="visible", timeout=15000)
            filas = frame.locator("tr.jtable-data-row")
            for i in range(filas.count()):
                numero = filas.nth(i).locator("td").nth(0).inner_text().strip()
                if numero and numero not in cuentas:
                    cuentas.append(numero)
            btn_next = frame.locator("span.jtable-page-number-next")
            if btn_next.count() == 0:
                break
            clase = btn_next.first.get_attribute("class") or ""
            if "disabled" in clase:
                break
            _esperar_tabla_libre(frame)
            btn_next.first.click()
            page.wait_for_timeout(1500)
            frame.locator("tr.jtable-data-row").first.wait_for(state="visible", timeout=10000)
            pagina += 1
            reintentos_detach = 0
        except Exception as e:
            if _es_error_frame_detached(e) and reintentos_detach < 4:
                reintentos_detach += 1
                page.wait_for_timeout(900)
                frame = esperar_frame_autoservicio(page)
                continue
            raise
    return cuentas
 
 
def _click_fila_cuenta(frame, cuenta_actual: str) -> bool:
    """Busca en las filas visibles de la jTable una cuya primera celda sea
    exactamente `cuenta_actual` y le hace click. Match exacto para no clickear
    un suministro que sea prefijo de otro cuando el buscador filtra parcial.

    Retorna True si clickeo una fila, False si no encontro coincidencia exacta.
    """
    filas = frame.locator("tr.jtable-data-row")
    try:
        total_filas = filas.count()
    except Exception:
        return False

    for j in range(total_filas):
        try:
            txt = filas.nth(j).locator("td").nth(0).inner_text(timeout=3000).strip()
        except Exception:
            continue
        if txt == cuenta_actual:
            try:
                filas.nth(j).click(timeout=5000)
                return True
            except Exception:
                return False
    return False


def _buscar_cuenta_directo(frame, page, cuenta_actual: str, log) -> bool:
    """Usa el buscador del portal UTE para saltar directo al suministro, en vez
    de paginar la tabla fila por fila. Imprescindible en cuentas con miles de
    suministros (ej: Secundaria), donde la paginacion tarda muchisimo.

    Es defensivo: prueba varios selectores candidatos para el input y dispara la
    busqueda con Enter y, si existe, con el boton. Ante cualquier fallo o si no
    encuentra el buscador, devuelve False para que el caller caiga al metodo de
    paginacion (_seleccionar_cuenta_en_tabla).

    NOTA: los selectores de abajo son candidatos a confirmar/ajustar con la
    inspeccion en vivo del portal (ver plan). El resto del flujo no depende de
    cuales terminen siendo los selectores correctos.
    """
    input_selectors = [
        "input[type='search']",
        "input[placeholder*='uministro' i]",
        "input[placeholder*='uscar' i]",
        "input[placeholder*='uenta' i]",
        "input[id*='uscar' i]",
        "input[name*='uscar' i]",
        "input[id*='filtro' i]",
    ]
    boton_selectors = [
        "#btnBuscar",
        "button#btnBuscar",
        "button:has-text('Buscar')",
        "a:has-text('Buscar')",
    ]

    try:
        caja = None
        for sel in input_selectors:
            loc = frame.locator(sel)
            try:
                if loc.count() > 0 and loc.first.is_visible():
                    caja = loc.first
                    break
            except Exception:
                continue
        if caja is None:
            return False

        caja.fill("")
        caja.fill(str(cuenta_actual))
        page.wait_for_timeout(200)

        disparada = False
        try:
            caja.press("Enter")
            disparada = True
        except Exception:
            pass
        for sel in boton_selectors:
            btn = frame.locator(sel)
            try:
                if btn.count() > 0 and btn.first.is_visible():
                    btn.first.click(timeout=5000)
                    disparada = True
                    break
            except Exception:
                continue
        if not disparada:
            return False

        _esperar_tabla_libre(frame)
        try:
            frame.locator("tr.jtable-data-row").first.wait_for(state="visible", timeout=12000)
        except Exception:
            return False

        if _click_fila_cuenta(frame, cuenta_actual):
            log(f"  [{cuenta_actual}] Encontrada via buscador directo.")
            return True
        return False
    except Exception as e:
        if not _es_error_frame_detached(e):
            log(f"  [{cuenta_actual}] [WARN] buscador directo fallo: {e}")
        return False


def _cerrar_modal_datos_personales(frame) -> None:
    """Al entrar a una cuenta, el autoservicio muestra el modal 'Actualizacion de
    datos personales' (#modalConfirmPerDataChg), que intercepta los clicks.
    Se cierra con 'Cancelar' (solo oculta el modal); 'Aceptar' navegaria a la
    pagina de actualizacion de datos, por eso NO se usa."""
    try:
        btn = frame.locator("#cancelarModalconfirmPerDataChg")
        if btn.count() > 0 and btn.first.is_visible():
            btn.first.click(timeout=3000)
            frame.page.wait_for_timeout(400)
    except Exception:
        pass


def _numero_cuenta_mostrada(frame) -> str:
    """Numero de cuenta del bloque 'Informacion de la cuenta' ('' si no esta)."""
    try:
        loc = frame.locator("td:has-text('mero de cuenta') + td")
        if loc.count() == 0:
            return ""
        return loc.first.inner_text(timeout=3000).strip()
    except Exception:
        return ""


def _base_autoservicio(frame) -> str:
    """URL base del controlador del autoservicio (.../SSvcController/)."""
    url = ""
    try:
        url = frame.url or ""
    except Exception:
        pass
    if "/SSvcController/" in url:
        return url.split("/SSvcController/")[0] + "/SSvcController/"
    return AUTOSERVICIO_BASE


def _esperar_cuenta_mostrada(page, frame, cuenta_actual: str, timeout_ms: int = 20000):
    """Espera a que el autoservicio muestre la cuenta pedida. Devuelve el frame
    (reenganchado) o None si no aparece a tiempo."""
    for _ in range(max(1, timeout_ms // 500)):
        frame = _reenganchar_frame(page, frame)
        if frame:
            _cerrar_modal_datos_personales(frame)
            if _numero_cuenta_mostrada(frame) == cuenta_actual:
                return frame
        page.wait_for_timeout(500)
    return None


def _ir_a_cuenta_por_url(page, frame, cuenta_actual: str, log):
    """Metodo principal: abre la cuenta directo por URL dentro del iframe
    (account?accountId=N). Confirmado en el portal: ~3 s por cuenta, sin
    recargar Servicios en linea ni recorrer la tabla de suministros."""
    try:
        frame = _reenganchar_frame(page, frame)
        if not frame:
            return None
        frame.goto(_base_autoservicio(frame) + "account?accountId=" + str(cuenta_actual),
                   wait_until="domcontentloaded", timeout=60000)
        return _esperar_cuenta_mostrada(page, frame, str(cuenta_actual))
    except Exception as e:
        if not _es_error_frame_detached(e):
            log(f"  [{cuenta_actual}] [WARN] acceso directo por URL fallo: {e}")
        return None


def _ir_a_cuenta_por_buscador(page, frame, cuenta_actual: str, log):
    """Respaldo: menu 'Buscar Cuenta' del autoservicio (cmsearchaccount),
    formulario con input#accountId y boton #buttonSubmit."""
    try:
        frame = _reenganchar_frame(page, frame)
        if not frame:
            return None
        frame.goto(_base_autoservicio(frame) + "cmsearchaccount",
                   wait_until="domcontentloaded", timeout=60000)
        _cerrar_modal_datos_personales(frame)
        caja = frame.locator("input#accountId")
        caja.wait_for(state="visible", timeout=15000)
        caja.fill(str(cuenta_actual))
        frame.locator("#buttonSubmit").first.click(timeout=8000)
        return _esperar_cuenta_mostrada(page, frame, str(cuenta_actual))
    except Exception as e:
        if not _es_error_frame_detached(e):
            log(f"  [{cuenta_actual}] [WARN] 'Buscar Cuenta' fallo: {e}")
        return None


def _abrir_cuenta(page, frame, cuenta_actual: str, log):
    """Lleva el autoservicio a la cuenta pedida. Orden: URL directa ->
    'Buscar Cuenta' -> metodo viejo (recargar Servicios en linea + buscar en
    la tabla). Devuelve el frame listo o None."""
    fr = _ir_a_cuenta_por_url(page, frame, cuenta_actual, log)
    if fr:
        return fr
    log(f"  [{cuenta_actual}] Acceso directo sin resultado; probando 'Buscar Cuenta'...")
    fr = _ir_a_cuenta_por_buscador(page, frame, cuenta_actual, log)
    if fr:
        return fr
    log(f"  [{cuenta_actual}] 'Buscar Cuenta' sin resultado; buscando en la tabla del portal...")
    fr = _abrir_servicios_en_linea(page, log)
    if not fr:
        return None
    if not _ir_a_subcuenta(fr, page, cuenta_actual, log):
        return None
    if not _esperar_contexto_subcuenta(page, fr, timeout_ms=30000):
        return None
    fr = _reenganchar_frame(page, fr)
    if fr:
        _cerrar_modal_datos_personales(fr)
    return fr


def _ir_a_subcuenta(frame, page, cuenta_actual: str, log) -> bool:
    """Lleva a la pagina de una subcuenta: primero intenta el buscador directo
    del portal; si no esta disponible o no encuentra, cae a la paginacion."""
    if _buscar_cuenta_directo(frame, page, cuenta_actual, log):
        return True
    log(f"  [{cuenta_actual}] Buscador directo sin resultado; recorriendo tabla...")
    return _seleccionar_cuenta_en_tabla(frame, page, cuenta_actual)


def _seleccionar_cuenta_en_tabla(frame, page, cuenta_actual: str, max_paginas: int = 80) -> bool:
    paginas_recorridas = 0
    reintentos_detach = 0
    while paginas_recorridas < max_paginas:
        try:
            frame = _reenganchar_frame(page, frame)
            if not frame:
                return False
            frame.locator("tr.jtable-data-row").first.wait_for(state="visible", timeout=12000)
        except PlaywrightTimeoutError:
            return False
        except Exception as e:
            if _es_error_frame_detached(e) and reintentos_detach < 4:
                reintentos_detach += 1
                page.wait_for_timeout(900)
                frame = esperar_frame_autoservicio(page)
                continue
            return False
 
        if _click_fila_cuenta(frame, cuenta_actual):
            return True

        btn_next = frame.locator("span.jtable-page-number-next")
        if btn_next.count() == 0:
            return False
        clase = btn_next.first.get_attribute("class") or ""
        if "disabled" in clase:
            return False
        _esperar_tabla_libre(frame)
        btn_next.first.click()
        page.wait_for_timeout(900)
        paginas_recorridas += 1
        reintentos_detach = 0
 
    return False
 
 
def _esperar_contexto_subcuenta(page, frame, timeout_ms: int = 30000) -> bool:
    intentos = max(1, timeout_ms // 500)
    for _ in range(intentos):
        try:
            frame = _reenganchar_frame(page, frame)
            if not frame:
                page.wait_for_timeout(500)
                continue
            if frame.locator("text=/Informaci[oó]n\\s+de\\s+la\\s+cuenta/i").count() > 0:
                return True
            if frame.locator("text=/N[uú]mero\\s+de\\s+cuenta/i").count() > 0:
                return True
            if frame.locator("text=/Mis\\s+Facturas/i").count() > 0:
                return True
        except Exception as e:
            if not _es_error_frame_detached(e):
                pass
        page.wait_for_timeout(500)
    return False
 
 
def _goto_estable(page, url: str, wait_until: str = "domcontentloaded", timeout: int = 60000, reintentos: int = 5) -> bool:
    for _ in range(reintentos):
        try:
            page.goto(url, wait_until=wait_until, timeout=timeout)
            return True
        except Exception as e:
            msg = str(e).lower()
            if "interrupted by another navigation" in msg or "net::err_abort" in msg:
                try:
                    page.wait_for_load_state("domcontentloaded", timeout=10000)
                except Exception:
                    pass
                page.wait_for_timeout(1200)
                continue
            raise
    return False
 
 
def _click_link_servicios_en_linea(page) -> bool:
    """Hace click en el link 'Servicios en linea' de la pagina actual de UTE
    (menu/portada). Primero intenta un click real sobre un link visible; si
    todos estan ocultos (menu colapsado), dispara el click por JS."""
    try:
        visibles = page.locator("a[href*='servicios-en-linea']:visible")
        if visibles.count() > 0:
            visibles.first.click(timeout=8000)
            return True
    except Exception:
        pass
    try:
        link = page.get_by_role("link", name=re.compile(r"Servicios\s+en\s+l[ií]nea", re.I))
        if link.count() > 0 and link.first.is_visible():
            link.first.click(timeout=8000)
            return True
    except Exception:
        pass
    try:
        todos = page.locator("a[href*='servicios-en-linea']")
        if todos.count() > 0:
            todos.first.evaluate("el => el.click()")
            return True
    except Exception:
        pass
    return False


def _abrir_servicios_en_linea(page, log, intentos: int = 3):
    """Abre 'Servicios en linea' y devuelve el iframe de autoservicio (o None).

    UTE: navegar directo a SERVICIOS_EN_LINEA con page.goto() estando logueado
    dispara un ida y vuelta por el SSO (identityserver) que a veces termina en
    la PORTADA de ute.com.uy en vez de en Servicios en linea, y el proceso
    quedaba esperando ahi. Hacer click en el link (como haria el usuario) si
    funciona, asi que si tras el goto no aparece el iframe, se clickea el link.
    """
    for intento in range(1, intentos + 1):
        try:
            if not _goto_estable(page, SERVICIOS_EN_LINEA, wait_until="domcontentloaded", timeout=60000):
                continue
        except Exception as e:
            log(f"  [WARN] No se pudo abrir Servicios en linea: {e}")
            page.wait_for_timeout(1500)
            continue

        frame = esperar_frame_autoservicio(page, timeout_ms=10000)
        if frame:
            return frame

        log(f"  Servicios en linea no cargo (pagina actual: {page.url}). "
            f"Haciendo click en el link (intento {intento}/{intentos})...")
        if _click_link_servicios_en_linea(page):
            try:
                page.wait_for_load_state("domcontentloaded", timeout=30000)
            except Exception:
                pass
            frame = esperar_frame_autoservicio(page, timeout_ms=40000)
            if frame:
                return frame
        else:
            log("  [WARN] No se encontro el link 'Servicios en linea' en la pagina.")
        page.wait_for_timeout(1500)
    return None


def _detectar_modo_multicuentas(page, frame, timeout_ms: int = 25000) -> bool:
    intentos = max(1, timeout_ms // 500)
    for _ in range(intentos):
        try:
            frame = _reenganchar_frame(page, frame)
            if not frame:
                page.wait_for_timeout(500)
                continue
            filas = frame.locator("tr.jtable-data-row")
            if filas.count() > 0:
                return True
            hay_numero_cuenta = frame.locator("text=/N[uú]mero\\s+de\\s+cuenta/i").count() > 0
            hay_mis_facturas = frame.locator("text=/Mis\\s+Facturas/i").count() > 0
            if hay_numero_cuenta and hay_mis_facturas:
                return False
        except Exception as e:
            if not _es_error_frame_detached(e):
                pass
        page.wait_for_timeout(500)
    return True
 
 
# =========================
# Mis Facturas — Historial completo
# =========================

def abrir_mis_facturas_historial(page, frame, log):
    log("  Haciendo clic en 'Mis Facturas'...")
    _cerrar_modal_datos_personales(frame)
    frame.get_by_text("Mis Facturas").first.click()
    page.wait_for_timeout(1000)
 
    activado = False
    try:
        sel = frame.locator("select#getAll, select[name='getAll']")
        sel1 = frame.locator("Select#tipoDoc, select[name='tipoDoc']")
        sel.wait_for(state="visible", timeout=8000)
        sel1.wait_for(state="visible", timeout=8000)
        sel.select_option(value="true")
        sel1.select_option(label="Factura")
        page.wait_for_timeout(600)
        log("Solo facturas y Historial completo activado.")
        activado = True
    except PlaywrightTimeoutError:
        pass
    except Exception as e:
        log(f"  [WARN] select#getAll: {e}")
 
    if not activado:
        try:
            sel = frame.locator("select").filter(has_text=re.compile(r"[Hh]istorial"))
            sel1 = frame.locator("select").filter(has=frame.locator("option", has_text=re.compile(r"Factura", re.I)))
            if sel.count() > 0:
                sel.first.select_option(value="true")
                sel1.first.select_option(label="Factura")
                page.wait_for_timeout(600)
                log("Solo factursa y Historial completo activado (fallback).")
                activado = True
        except Exception:
            pass
 
    if not activado:
        log("  [WARN] No se pudo activar el filtrado de solo facturas y historial completo.")
 
    try:
        btn_buscar = frame.locator("#btnBuscar, button#btnBuscar")
        btn_buscar.first.wait_for(state="visible", timeout=8000)
        btn_buscar.first.click()
        page.wait_for_timeout(1500)
    except Exception:
        try:
            frame.get_by_role("button", name=re.compile("Buscar", re.I)).click()
            page.wait_for_timeout(1500)
        except Exception:
            pass
 
 
def _scroll_tabla_historial(frame) -> bool:
    candidates = [
        ".jtable-main-container",
        ".jtable-main-container > div",
        ".table-responsive",
        ".jtable",
        "#tblHistorialFacturas",
    ]
    for sel in candidates:
        try:
            box = frame.locator(sel)
            if box.count() == 0:
                continue
            moved = box.first.evaluate(
                """
                (el) => {
                    const maxTop = el.scrollHeight - el.clientHeight;
                    if (maxTop <= 0) return false;
                    const prev = el.scrollTop;
                    const step = Math.max(220, Math.floor(el.clientHeight * 0.8));
                    el.scrollTop = Math.min(maxTop, prev + step);
                    return el.scrollTop > prev;
                }
                """
            )
            if moved:
                return True
        except Exception:
            continue
    try:
        moved = frame.evaluate(
            """
            () => {
                const doc = document.scrollingElement || document.documentElement || document.body;
                if (!doc) return false;
                const maxTop = doc.scrollHeight - doc.clientHeight;
                if (maxTop <= 0) return false;
                const prev = doc.scrollTop;
                const step = Math.max(220, Math.floor(doc.clientHeight * 0.8));
                doc.scrollTop = Math.min(maxTop, prev + step);
                return doc.scrollTop > prev;
            }
            """
        )
        return bool(moved)
    except Exception:
        return False
 
 
def obtener_links_facturas_historial(frame, min_links: int = MAX_FACTURAS_VALIDAS) -> list[str]:
    try:
        frame.locator("a[href*='cmviewbill']").first.wait_for(state="attached", timeout=30000)
    except PlaywrightTimeoutError:
        return []
 
    hrefs = []
    sin_cambios = 0
    for _ in range(35):
        links = frame.locator("a[href*='cmviewbill']").filter(has_text=re.compile(r"\d"))
        before = len(hrefs)
        for i in range(links.count()):
            href = links.nth(i).get_attribute("href")
            if href:
                full = urljoin(frame.url, href)
                if full not in hrefs:
                    hrefs.append(full)
        if len(hrefs) >= min_links:
            break
        if len(hrefs) == before:
            sin_cambios += 1
        else:
            sin_cambios = 0
        if sin_cambios >= 3:
            break
        if not _scroll_tabla_historial(frame):
            break
        frame.wait_for_timeout(280)
 
    return hrefs
 
 
def hay_mas_paginas_historial(frame) -> bool:
    try:
        candidatos = [
            "span.jtable-page-number-next",
            "a.jtable-page-number-next",
            "li.next a",
            "a[aria-label='Next']",
            "a[title='Next']",
        ]
        for sel in candidatos:
            btn = frame.locator(sel)
            if btn.count() == 0:
                continue
            clase = (btn.first.get_attribute("class") or "").lower()
            aria_disabled = (btn.first.get_attribute("aria-disabled") or "").lower()
            parent_class = ""
            try:
                parent_class = (btn.first.evaluate("el => (el.parentElement && el.parentElement.className) || ''") or "").lower()
            except Exception:
                pass
            if "disabled" in clase or "disabled" in parent_class or aria_disabled == "true":
                continue
            return True
        return False
    except Exception:
        return False
 
 
def ir_a_siguiente_pagina_historial(frame, page, primer_href_anterior: str = "") -> bool:
    try:
        pagina_actual = None
        try:
            act = frame.locator(".jtable-page-number-active, .pagination .active")
            if act.count() > 0:
                pagina_actual = (act.first.inner_text() or "").strip()
        except Exception:
            pagina_actual = None
 
        if not primer_href_anterior:
            try:
                first_link = frame.locator("a[href*='cmviewbill']")
                if first_link.count() > 0:
                    primer_href_anterior = first_link.first.get_attribute("href") or ""
            except Exception:
                primer_href_anterior = ""
 
        clickeado = False
        for sel in [
            "span.jtable-page-number-next",
            "a.jtable-page-number-next",
            "li.next a",
            "a[aria-label='Next']",
            "a[title='Next']",
        ]:
            btn = frame.locator(sel)
            if btn.count() == 0:
                continue
            clase = (btn.first.get_attribute("class") or "").lower()
            aria_disabled = (btn.first.get_attribute("aria-disabled") or "").lower()
            parent_class = ""
            try:
                parent_class = (btn.first.evaluate("el => (el.parentElement && el.parentElement.className) || ''") or "").lower()
            except Exception:
                pass
            if "disabled" in clase or "disabled" in parent_class or aria_disabled == "true":
                continue
            _esperar_tabla_libre(frame)
            btn.first.click(timeout=6000)
            clickeado = True
            break
 
        if not clickeado:
            return False
 
        for _ in range(20):
            page.wait_for_timeout(300)
            frame = _reenganchar_frame(page, frame)
            if not frame:
                continue
            cambio_pagina = False
            try:
                if pagina_actual is not None:
                    act = frame.locator(".jtable-page-number-active, .pagination .active")
                    if act.count() > 0:
                        pagina_nueva = (act.first.inner_text() or "").strip()
                        if pagina_nueva and pagina_nueva != pagina_actual:
                            cambio_pagina = True
            except Exception:
                pass
            cambio_href = False
            try:
                first_link = frame.locator("a[href*='cmviewbill']")
                if first_link.count() > 0:
                    href_nuevo = first_link.first.get_attribute("href") or ""
                    if href_nuevo and href_nuevo != primer_href_anterior:
                        cambio_href = True
            except Exception:
                pass
            if cambio_pagina or cambio_href:
                return True
 
        return False
    except Exception:
        return False
 
 
# =========================
# Procesamiento por subcuenta
# =========================
def descargar_factura_por_url(context, page, bill_url: str, out_pdf: str, log) -> str | None:
    os.makedirs(os.path.dirname(out_pdf), exist_ok=True)
    pdf_path = descargar_pdf_con_cookies(context, bill_url, out_pdf)
    if pdf_path:
        return pdf_path
    try:
        page.goto(bill_url, wait_until="domcontentloaded", timeout=60000)
        page.wait_for_timeout(1200)
        html = page.content()
        for u in extraer_posibles_urls_pdf(html, page.url):
            pdf_path = descargar_pdf_con_cookies(context, u, out_pdf)
            if pdf_path:
                return pdf_path
    except Exception as e:
        log(f"    [WARN] {e}")
    return None


def _renombrar_factura(pdf_path: str, cuenta_actual, datos: dict, n: int) -> str:
    """Renombra 'factura_NNN.pdf' a '{cuenta} {GS|TH} {NNN}_{nro_factura}.pdf'.

    El correlativo n (orden de descarga, que respeta el orden del historial
    de UTE: la mas reciente primero) siempre va en el nombre para que al
    ordenar la carpeta alfabeticamente la 001 sea la factura mas reciente y
    la ultima (024) la mas vieja, igual que antes de nombrar los PDF segun
    el nro_factura. Si no se pudo parsear nro_factura, se omite ese sufijo.
    """
    tipo_factura = datos.get("tipo_factura") or "TH"
    nro_factura_raw = (datos.get("nro_factura") or "").replace(" ", "")
    ident = _safe_path_fragment(nro_factura_raw) if nro_factura_raw else ""
    out_dir = os.path.dirname(pdf_path)
    base = f"{_safe_path_fragment(str(cuenta_actual))} {tipo_factura} {n:03d}"
    nuevo_nombre = f"{base}_{ident}.pdf" if ident else f"{base}.pdf"
    nuevo_path = os.path.join(out_dir, nuevo_nombre)

    contador = 1
    while os.path.exists(nuevo_path) and os.path.abspath(nuevo_path) != os.path.abspath(pdf_path):
        nuevo_path = os.path.join(out_dir, f"{nuevo_nombre[:-4]}_dup{contador}.pdf")
        contador += 1

    try:
        os.replace(pdf_path, nuevo_path)
        return nuevo_path
    except OSError:
        return pdf_path
 
 
def procesar_subcuenta_historial(context, page, frame, cuenta_actual, output_dir, log, max_facturas: int = MAX_FACTURAS_VALIDAS) -> list[dict]:
    abrir_mis_facturas_historial(page, frame, log)
 
    cuenta_nombre = _safe_path_fragment(str(cuenta_actual))
    out_dir = os.path.join(output_dir, f"historial_{cuenta_nombre}")
    os.makedirs(out_dir, exist_ok=True)
 
    validas: list[dict] = []
    filas_excel: list[dict] = []
    descartadas = 0
    pagina = 1
    inicio = time.monotonic()
    max_segundos = 12 * 60
    max_intentos_descarga = 180
    intentos_descarga = 0
    urls_vistas: set[str] = set()
    paginas_sin_nuevos = 0
    firma_pagina_anterior: tuple[str, ...] = ()
    repeticiones_misma_pagina = 0
 
    while len(validas) < max_facturas:
        if (time.monotonic() - inicio) > max_segundos:
            log(f"  [{cuenta_actual}] Corte por tiempo. Se exporta parcial.")
            break
        if intentos_descarga >= max_intentos_descarga:
            log(f"  [{cuenta_actual}] Corte por intentos. Se exporta parcial.")
            break
 
        frame = _reenganchar_frame(page, frame)
        if not frame:
            break
 
        links = obtener_links_facturas_historial(frame, min_links=max_facturas)
        if not links:
            log(f"  [{cuenta_actual}] Sin links en pagina {pagina}.")
            break

        firma_pagina_actual = tuple(links[:5])
        if firma_pagina_actual and firma_pagina_actual == firma_pagina_anterior:
            repeticiones_misma_pagina += 1
        else:
            repeticiones_misma_pagina = 0
            firma_pagina_anterior = firma_pagina_actual

        if repeticiones_misma_pagina >= 1:
            log(f"  [{cuenta_actual}] Fin del historial detectado: la pagina no cambia al avanzar.")
            break

        links_nuevos = [u for u in links if u not in urls_vistas]
        if not links_nuevos:
            log(f"  [{cuenta_actual}] Pag {pagina}: sin links nuevos.")
            paginas_sin_nuevos += 1
        else:
            log(f"  [{cuenta_actual}] Pag {pagina}: {len(links_nuevos)} facturas nuevas.")
            paginas_sin_nuevos = 0

        for bill_url in links_nuevos:
            if len(validas) >= max_facturas:
                break
            if (time.monotonic() - inicio) > max_segundos:
                break
            if intentos_descarga >= max_intentos_descarga:
                break
 
            urls_vistas.add(bill_url)
            intentos_descarga += 1
 
            n = len(validas) + descartadas + 1
            out_pdf = os.path.join(out_dir, f"factura_{n:03d}.pdf")
 
            pdf_path = descargar_factura_por_url(context, page, bill_url, out_pdf, log)
            if not pdf_path or not es_pdf_real(pdf_path):
                descartadas += 1
                continue
 
            npags = contar_paginas_pdf(pdf_path)
            if npags <= 0:
                log(f"    [{cuenta_actual}] PDF invalido — descartada.")
                descartadas += 1
                continue

            try:
                datos = parse_factura_historial(pdf_path)
                parse_ok = True
            except Exception as e:
                log(f"    [{cuenta_actual}] Error parseando ({npags} pag(s)): {e}")
                datos = {"tipo_factura": detectar_tipo_factura(pdf_path)}
                parse_ok = False

            # El renombrado no depende de que el parseo haya sido exitoso: aun
            # si parse_factura_historial fallo, se dispone del tipo (TH/GS) y
            # el archivo no debe quedar con el nombre temporal "factura_NNN.pdf".
            datos["nro_cuenta"] = datos.get("nro_cuenta") or cuenta_actual
            datos["npags_pdf"] = npags
            pdf_path = _renombrar_factura(pdf_path, cuenta_actual, datos, n)
            datos["archivo"] = os.path.basename(pdf_path)

            if parse_ok:
                validas.append(datos)
                filas_excel.append(datos)
                log(f"    [{cuenta_actual}] {len(validas)}/{max_facturas} validas ({npags} pag(s)).")
            else:
                descartadas += 1

        if len(validas) >= max_facturas:
            break
        if (time.monotonic() - inicio) > max_segundos:
            break
        if intentos_descarga >= max_intentos_descarga:
            break

        if paginas_sin_nuevos >= 2:
            log(f"  [{cuenta_actual}] Fin del historial detectado: no aparecen facturas nuevas.")
            break

        primer_href_actual = links[0] if links else ""
        if not hay_mas_paginas_historial(frame):
            log(f"  [{cuenta_actual}] Fin del historial detectado: no hay mas paginas.")
            break

        if not ir_a_siguiente_pagina_historial(frame, page, primer_href_actual):
            log(f"  [{cuenta_actual}] No se pudo avanzar a la siguiente pagina del historial.")
            break

        pagina += 1
 
    log(
        f"  [{cuenta_actual}] Validas: {len(validas)} | Descartadas: {descartadas} | "
        f"Intentos: {intentos_descarga}"
    )
    return filas_excel
 
 
# =========================
# FUNCION PRINCIPAL
# =========================
def run_historial(
    ute_user: str,
    ute_pass: str,
    cuentas_seleccionadas: list[str],
    output_dir: str,
    log_fn=None,
    max_facturas: int = MAX_FACTURAS_VALIDAS,
):
    def log(msg):
        if log_fn:
            log_fn(msg)
        else:
            print(msg)
 
    if not ute_user or not ute_pass:
        log("ERROR: credenciales vacias.")
        return
 
    os.makedirs(output_dir, exist_ok=True)
    log(f"Guardando en: {output_dir}")
 
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context(viewport={"width": 1600, "height": 900}, accept_downloads=True)
        context.set_default_timeout(15000)
        context.set_default_navigation_timeout(60000)
        page = context.new_page()
        page.set_default_timeout(15000)
        page.set_default_navigation_timeout(60000)
 
        try:
            log("Iniciando sesion en UTE...")
            if not _goto_estable(page, UTE_LOGIN, wait_until="domcontentloaded", timeout=60000):
                log("No se pudo abrir login de UTE.")
                return
            page.wait_for_selector("input#Username", timeout=60000)
            page.locator("input#Username").fill(ute_user)
            page.locator("input#Password").fill(ute_pass)
            btn = page.get_by_role("button", name=re.compile(r"^Ingresar$", re.I))
            btn.wait_for(state="visible", timeout=30000)
            # FIX: no_wait_after=True para evitar timeout por navegacion post-login
            btn.click(timeout=20000, no_wait_after=True)
            try:
                page.wait_for_load_state("networkidle", timeout=8000)
            except PlaywrightTimeoutError:
                pass
            page.wait_for_timeout(1200)
 
            frame = _abrir_servicios_en_linea(page, log)
            if not frame:
                log("No se encontro iframe de autoservicio.")
                log(f"Frames detectados: {_resumen_frames_debug(page)}")
                return
 
            multi = _detectar_modo_multicuentas(page, frame, timeout_ms=25000)
 
            if multi:
                log("Modo MULTI-CUENTAS.")
                if cuentas_seleccionadas:
                    # Hay subcuentas elegidas: NO enumeramos todo el portal (lentisimo
                    # en cuentas con miles de suministros). Vamos directo a cada una via
                    # el buscador del portal (_ir_a_subcuenta).
                    a_procesar = list(cuentas_seleccionadas)
                    log("Busqueda directa de suministros (sin enumerar el portal).")
                else:
                    # Sin seleccion: hay que listar todas para procesarlas.
                    todas = recolectar_todas_las_cuentas(frame, page)
                    log(f"Subcuentas en portal: {len(todas)}")
                    if not todas:
                        log("No se pudieron listar subcuentas. Probando CUENTA UNICA.")
                        multi = False
                    a_procesar = todas

            if multi:
                log(f"A procesar: {len(a_procesar)}")
 
                for cuenta_actual in a_procesar:
                    log(f"\n{'='*50}\n[{cuenta_actual}] Iniciando...")
                    datos: list[dict] = []
                    try:
                        # Ir directo a la cuenta (URL / 'Buscar Cuenta'), sin
                        # recargar Servicios en linea ni recorrer la tabla.
                        nuevo_frame = _abrir_cuenta(page, frame, str(cuenta_actual), log)
                        if not nuevo_frame:
                            log(f"[{cuenta_actual}] No encontrada en el portal.")
                            continue
                        frame = nuevo_frame
                        datos = procesar_subcuenta_historial(
                            context, page, frame, cuenta_actual, output_dir, log, max_facturas=max_facturas
                        )
                    except PlaywrightTimeoutError:
                        log(f"[{cuenta_actual}] Timeout.")
                    except Exception as e:
                        if _es_error_frame_detached(e):
                            log(f"[{cuenta_actual}] Frame recargado.")
                        else:
                            log(f"[{cuenta_actual}] Error: {e}")
                    finally:
                        try:
                            guardar_excel_consolidado(datos, cuenta_actual, output_dir, log)
                        except Exception as e:
                            log(f"[{cuenta_actual}] Error guardando Excel: {e}")
 
            if not multi:
                log("Modo CUENTA UNICA.")
                if not _esperar_contexto_subcuenta(page, frame, timeout_ms=30000):
                    log("Timeout esperando carga de cuenta unica.")
                    return
                page.wait_for_timeout(500)
                frame = _reenganchar_frame(page, frame) or frame
                _cerrar_modal_datos_personales(frame)
                cuenta_actual = _numero_cuenta_mostrada(frame) or ute_user
                datos: list[dict] = []
                try:
                    datos = procesar_subcuenta_historial(
                        context, page, frame, cuenta_actual, output_dir, log, max_facturas=max_facturas
                    )
                finally:
                    guardar_excel_consolidado(datos, cuenta_actual, output_dir, log)
 
            log("\nProceso finalizado.")
 
        except Exception as e:
            if _es_error_frame_detached(e):
                log("Iframe recargado al finalizar.")
            else:
                log(f"Error inesperado: {e}")
        finally:
            browser.close()
 
 
# =========================
# MAIN — consola
# =========================
def _debug_parsear_pdfs(paths: list[str]):
    """Corre parse_factura_historial sobre PDFs locales e imprime el resultado.

    Util para validar cambios de parsing (GS/TH) sin correr el scraping real.
    Uso: python historial_facturas_ute.py debug "archivo1.pdf" "archivo2.pdf"
    """
    for path in paths:
        print("=" * 70)
        print(path)
        if not os.path.exists(path):
            print("  [ERROR] archivo no encontrado")
            continue
        datos = parse_factura_historial(path)
        for k, v in datos.items():
            print(f"  {k}: {v!r}")


if __name__ == "__main__":
    import sys as _sys
    if len(_sys.argv) > 1 and _sys.argv[1] == "debug":
        _debug_parsear_pdfs(_sys.argv[2:])
    else:
        ute_user = input("Usuario UTE: ").strip()
        ute_pass = input("Contrasena UTE: ").strip()
        output_dir = os.path.join(os.getcwd(), ute_user)
        run_historial(ute_user, ute_pass, cuentas_seleccionadas=[], output_dir=output_dir)
