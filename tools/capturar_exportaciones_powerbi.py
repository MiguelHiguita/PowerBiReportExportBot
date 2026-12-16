import argparse
import json
import os
import re
import sys
import tempfile
from datetime import datetime, timedelta
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

REPORT_URL = os.environ.get("REPORT_SERVER_URL", "https://reports.example.com") + "/reports/powerbi/Power%20BI/Finance/CONTROL%20DASHBOARD"
TEMPLATES_PATH = Path(__file__).resolve().parents[1] / "src" / "exportaciones_powerbi.json"
DAYS_OLD = 10
REPORTS = [
    ("despachos_cedi", "DESPACHOS CEDI"),
    ("traslados_tiendas", "TRASLADOS TIENDAS"),
]
MARKERS = ["__FECHA_ISO__", "__FECHA_SIG_ISO__", "__FECHA__", "__FECHA_SIG__"]


def open_export_data(iframe, page):
    candidates = []
    container = iframe.locator("visual-container:nth-child(58)")
    if container.count() == 1:
        scoped = container.get_by_test_id("visual-more-options-btn")
        if scoped.count() == 1:
            candidates = [scoped.first]
    if not candidates:
        all_buttons = iframe.get_by_test_id("visual-more-options-btn")
        candidates = [all_buttons.nth(i) for i in range(all_buttons.count())]
    for button in candidates:
        try:
            if not button.is_visible():
                continue
            button.click(timeout=5000)
            menu = iframe.get_by_test_id("pbimenu-item.Exportar datos")
            menu.wait_for(state="visible", timeout=3000)
            menu.click()
            return
        except Exception:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
    raise Exception("No se encontró el visual con la opción 'Exportar datos'")


def capture(date_text, capture_dir):
    from playwright.sync_api import sync_playwright

    bodies = []
    urls = []

    def export(page, iframe, number):
        with page.expect_request(lambda r: r.method == "POST" and "/export/xlsx" in r.url, timeout=120000) as request_info:
            with page.expect_download(timeout=120000) as download_info:
                page.mouse.wheel(0, 500)
                print(f"   ⬇️ DESCARGANDO INFORME {number}...")
                iframe.get_by_test_id("export-btn").wait_for(state="visible")
                iframe.get_by_test_id("export-btn").click()
        request = request_info.value
        bodies.append(request.post_data_json)
        urls.append(request.url)
        download_info.value.save_as(capture_dir / f"{REPORTS[number - 1][1]}.xlsx")
        print(f"   ✅ PETICIÓN {number} CAPTURADA ({REPORTS[number - 1][1]})")

    print("   🔃 ABRIENDO NAVEGADOR EDGE...")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False, channel="msedge", args=["--start-maximized", "--disable-features=DownloadBubble,DownloadBubbleV2"])
        context = browser.new_context(accept_downloads=True, no_viewport=True)
        page = context.new_page()
        try:
            print("   🔃 NAVEGANDO AL REPORTE DE POWER BI...")
            page.goto(REPORT_URL)
            print("   🔃 ESPERANDO QUE CARGUE EL REPORTE...")
            iframe = page.locator("iframe[title*='Report']").content_frame
            loading = page.get_by_role("heading", name="Cargando datos...")
            if loading.is_visible():
                loading.wait_for(state="hidden", timeout=60000)
            iframe.locator(".visual-actionButton").nth(4).wait_for(state="visible")
            iframe.locator(".visual-actionButton").nth(4).click()
            print("   🔃 CONFIGURANDO FILTROS DEL INFORME 1 (DESPACHOS CEDI)...")
            iframe.get_by_role("textbox", name="Fecha de finalización.").wait_for(state="visible")
            iframe.get_by_role("textbox", name="Fecha de finalización.").fill(date_text)
            page.mouse.wheel(0, 1000)
            iframe.locator("visual-container:nth-child(58) > .bringToFront > .visualContainer > spinner > .powerbi-spinner > .spinner > div:nth-child(5)").click()
            open_export_data(iframe, page)
            export(page, iframe, 1)

            page.mouse.wheel(0, -900)

            print("   🔃 CONFIGURANDO FILTROS DEL INFORME 2 (TRASLADOS TIENDAS)...")
            iframe.get_by_text("TRASLADOS", exact=True).wait_for(state="visible")
            iframe.get_by_text("TRASLADOS", exact=True).click(force=True)
            page.mouse.wheel(0, 1000)
            iframe.locator("visual-container:nth-child(58) > .bringToFront > .visualContainer > spinner > .powerbi-spinner > .spinner > div:nth-child(5)").click()
            open_export_data(iframe, page)
            export(page, iframe, 2)
        except Exception as e:
            print(f"   ❌ ERROR: {e}")
            try:
                screenshot = capture_dir / "error_pantalla.png"
                page.screenshot(path=str(screenshot))
                print(f"   📸 CAPTURA DE PANTALLA: {screenshot}")
            except Exception:
                pass
        finally:
            print("   🔃 CERRANDO NAVEGADOR...")
            try:
                page.close()
                context.close()
                browser.close()
            except Exception as e:
                print(f"   ⚠️ ADVERTENCIA AL CERRAR EL NAVEGADOR: {e}")
    return bodies, urls


def to_template(body, name, date_value):
    text = json.dumps(body, ensure_ascii=False)
    next_date = date_value + timedelta(days=1)
    print(f"   🔃 FECHAS ENCONTRADAS EN {name}:")
    for pattern in (r"\d{4}-\d{2}-\d{2}", r"\d{1,2}/\d{1,2}/\d{4}"):
        for match in re.finditer(pattern, text):
            start = max(0, match.start() - 60)
            end = min(len(text), match.end() + 60)
            print(f"      {match.group(0)}  ->  ...{text[start:end]}...")
    replacements = (
        (date_value.strftime("%Y-%m-%d"), "__FECHA_ISO__"),
        (date_value.strftime("%d/%m/%Y"), "__FECHA__"),
        (next_date.strftime("%Y-%m-%d"), "__FECHA_SIG_ISO__"),
        (next_date.strftime("%d/%m/%Y"), "__FECHA_SIG__"),
    )
    for value, marker in replacements:
        text = text.replace(value, marker)
    template = json.loads(text)
    template.get("executeSemanticQueryRequest", {}).pop("modelId", None)
    text = json.dumps(template, ensure_ascii=False)
    for marker in MARKERS:
        print(f"      {marker}: {text.count(marker)}")
    return template, [marker for marker in MARKERS if marker in text]


def main():
    today = datetime.now()
    parser = argparse.ArgumentParser()
    parser.add_argument("--fecha", default=(today - timedelta(days=DAYS_OLD)).strftime("%d/%m/%Y"))
    parser.add_argument("--carpeta-captura", default=str(Path(tempfile.gettempdir()) / f"captura_powerbi_{today.strftime('%Y%m%d_%H%M%S')}"))
    args = parser.parse_args()
    date_value = datetime.strptime(args.fecha, "%d/%m/%Y")
    capture_dir = Path(args.carpeta_captura)
    capture_dir.mkdir(parents=True, exist_ok=True)

    print(f"🔃 CAPTURANDO LAS PETICIONES DE EXPORTACIÓN CON FECHA {args.fecha}...")
    bodies, urls = capture(args.fecha, capture_dir)
    if len(bodies) != len(REPORTS):
        print(f"❌ SE CAPTURARON {len(bodies)} PETICIONES Y SE ESPERABAN {len(REPORTS)}; NO SE MODIFICÓ {TEMPLATES_PATH.name}.")
        sys.exit(1)

    for (key, visual), body in zip(REPORTS, bodies):
        (capture_dir / f"cuerpo_{key}.json").write_text(json.dumps(body, ensure_ascii=False, indent=2), encoding="utf-8")
    (capture_dir / "captura.json").write_text(json.dumps({"fecha": args.fecha, "urls": dict(zip([key for key, _ in REPORTS], urls))}, ensure_ascii=False, indent=2), encoding="utf-8")

    reports = []
    for (key, visual), body in zip(REPORTS, bodies):
        template, markers = to_template(body, visual, date_value)
        if "__FECHA_ISO__" not in markers and "__FECHA_SIG_ISO__" not in markers:
            print(f"❌ LA PLANTILLA DE {visual} NO QUEDÓ CON NINGÚN MARCADOR ISO; NO SE MODIFICÓ {TEMPLATES_PATH.name}.")
            sys.exit(1)
        reports.append({"clave": key, "visual": visual, "marcadores": markers, "cuerpo": template})

    templates = {
        "descripcion": "Peticiones 'Exportar datos' (POST /powerbi/api/explore/reports/<id>/export/xlsx) del tablero CONTROL DASHBOARD, con la fecha reemplazada por marcadores (ISO aaaa-mm-dd y dd/mm/aaaa; SIG = día siguiente) y sin modelId.",
        "capturado": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "fecha_capturada": args.fecha,
        "informes": reports,
    }
    TEMPLATES_PATH.write_text(json.dumps(templates, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"✅ PLANTILLAS GUARDADAS EN {TEMPLATES_PATH}")
    print(f"✅ CARPETA DE CAPTURA: {capture_dir}")
    for key, url in zip([key for key, _ in REPORTS], urls):
        print(f"   {key}: {url}")


if __name__ == "__main__":
    main()
