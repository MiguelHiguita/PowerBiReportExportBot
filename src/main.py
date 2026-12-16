import os
import sys
from pathlib import Path
from urllib.parse import quote

sys.stdout.reconfigure(encoding='utf-8')

BASE_DIR = Path(__file__).resolve().parent.parent

RUTA_INPUT = str(BASE_DIR / "input")
RUTA_OUTPUT = str(BASE_DIR / "output")
RUTA_DOCS = str(BASE_DIR / "docs")
POWERBI_SERVER = os.environ.get("REPORT_SERVER_URL", "https://reports.example.com")
POWERBI_REPORT_PATH = os.environ.get("REPORT_PATH", "/Power BI/Finance/CONTROL DASHBOARD")
RUTA_REPORTE_POWERBI = f"{POWERBI_SERVER}/reports/powerbi{quote(POWERBI_REPORT_PATH)}"
RUTA_OUTLOOK = r"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE"

RUTA_DESPACHOS_CEDI = fr"{RUTA_INPUT}\DESPACHOS CEDI.xlsx"
RUTA_TRASLADOS_TIENDAS = fr"{RUTA_INPUT}\TRASLADOS TIENDAS.xlsx"

POWERBI_TEMPLATES_PATH = str(BASE_DIR / "src" / "exportaciones_powerbi.json")
POWERBI_REPORTS = {
    "despachos_cedi": RUTA_DESPACHOS_CEDI,
    "traslados_tiendas": RUTA_TRASLADOS_TIENDAS,
}


# MODO_PRUEBA = True  -> envia todo a CORREO_PRUEBA y respeta LIMITE_ENVIOS_PRUEBA
# MODO_PRUEBA = False -> envia a cada POS real (pos{N}@example.com) con copia a Analytics
DESCARGA_DE_INFORMES = True
SEPARAR_ARCHIVOS = True
ENVIAR_CORREOS = True

MODO_PRUEBA = False

CORREO_PRUEBA = ["user@example.com", "analyst@example.com"]
LIMITE_ENVIOS_PRUEBA = 5  # None o 0 para enviar a todos

COLUMNA_CODIGO_POS = "CENTRO"
DIAS_ANTIGUEDAD = 10
COLUMNA_DIAS = "DÍAS TRANSCURRIDOS"

REPORTES = {
    RUTA_DESPACHOS_CEDI: "NOMBE COMERCIAL",
    RUTA_TRASLADOS_TIENDAS: "TIENDA",
}

REMITENTES = {
    "analyst1": "Analyst 1",
    "analyst2": "Analyst 2",
    "analyst3": "Analyst 3",
}

def verify_process_running(process_name):
    import psutil
    for process in psutil.process_iter(['name']):
        if process.info['name'] and process.info['name'].lower() == process_name.lower():
            return True
    return False

def get_window_by_title(window_title, exact_match=False, print_available_windows=True):
    import logging
    import win32gui, win32con
    found_windows = []
    total_windows = []
    def enum_windows(window, _):
        title = win32gui.GetWindowText(window)
        total_windows.append((window, title))
        if exact_match:
            if title == window_title:
                found_windows.append((window, title))
        else:
            if window_title.lower() in title.lower():
                found_windows.append((window, title))
    win32gui.EnumWindows(enum_windows, None)
    if found_windows:
        logging.info("Found windows:")
        for window, title in found_windows:
            logging.info(f"{title}")
        window_handler = found_windows[0][0]
        title_text = found_windows[0][1]
        win32gui.ShowWindow(window_handler, win32con.SW_RESTORE)
        win32gui.MoveWindow(window_handler, 0, 0, 500, 500, True)
        win32gui.ShowWindow(window_handler, win32con.SW_MAXIMIZE)
        return window_handler, title_text
    else:
        logging.warning(f"No window found with title: {window_title}")
        try:
            if print_available_windows:
                print(f"\nAvailable windows:")
                for _, title in total_windows:
                    print(f"- {title}")
            raise Exception
        except UnicodeEncodeError:
            logging.error("Some window titles contain special characters")
        return None

def open_app(exe_path, subprocess_exe, window_title=None, maximize=True, timeout=60):
    import time, subprocess
    try:
        subprocess.Popen(exe_path)
        inicio = time.time()
        while not verify_process_running(subprocess_exe):
            if time.time() - inicio > timeout:
                print(f"   Advertencia: '{subprocess_exe}' no inició en {timeout}s. Se continúa de todos modos.")
                break
            print(f"Waiting for the App...")
            time.sleep(0.5)
        if maximize:
            get_window_by_title(window_title)
    except Exception as e:
        print(f"Error al abrir la aplicación: {e}")

def kill_process(process):
    import psutil
    found = False
    for proc in psutil.process_iter(['pid', 'name', 'cmdline']):
        try:
            name = proc.info.get('name', '')
            cmdline = proc.info.get('cmdline', [])
            if process.lower() in name.lower() or (cmdline and any(process.lower() in arg.lower() for arg in cmdline)):
                print(f"Stopping process: {proc.info['name']} (PID: {proc.pid})")
                proc.terminate()
                try:
                    proc.wait(timeout=3)
                except psutil.TimeoutExpired:
                    proc.kill()
                found = True
        except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
            continue
    return found

def clean_folder(folder_path):
    import os

    os.makedirs(folder_path, exist_ok=True)
    files = [file for file in os.listdir(folder_path) if os.path.isfile(os.path.join(folder_path, file))]
    if files:
        print(f"Cleaning folder; {os.path.basename(folder_path)}...")
        for file in files:
            os.remove(rf"{folder_path}\{file}")
    else:
        print(f"Folder {os.path.basename(folder_path)} is already empty...")

def extract_pos_code(pos):
    import re
    match = re.search(r'(\d{4})', str(pos))
    return match.group(1) if match else None

def pos_es_valido(pos):
    if pos is None:
        return False
    try:
        return 1 <= int(pos) <= 4999
    except (TypeError, ValueError):
        return False

def formatear_hoja(ws):
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font, PatternFill

    fill_header = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
    font_header = Font(color="FFFFFF", bold=True)

    for cell in ws[1]:
        cell.fill = fill_header
        cell.font = font_header

    ws.auto_filter.ref = ws.dimensions

    fill_alterno = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
    for fila in range(2, ws.max_row + 1):
        if fila % 2 == 0:
            for cell in ws[fila]:
                cell.fill = fill_alterno

    for columna in ws.columns:
        largo_max = max((len(str(c.value)) for c in columna if c.value is not None), default=10)
        letra = get_column_letter(columna[0].column)
        ws.column_dimensions[letra].width = largo_max + 3

        if columna[0].value in ("MARGEN FRANQUICIA", "Promedio de % Descuento"):
            for c in columna[1:]:
                c.number_format = '0.0%'

class WindowsAuth:
    def __call__(self, request):
        request.register_hook("response", self._answer_challenge)
        return request

    def _answer_challenge(self, response, **kwargs):
        import base64, sspi
        from urllib.parse import urlparse

        if response.status_code != 401 or "Authorization" in response.request.headers:
            return response
        offered = response.headers.get("WWW-Authenticate", "")
        scheme = next((s for s in ("Negotiate", "NTLM") if s.lower() in offered.lower()), None)
        if scheme is None:
            return response
        client = sspi.ClientAuth(scheme, targetspn=f"HTTP/{urlparse(response.url).hostname}")
        _, token = client.authorize(None)
        for _ in range(3):
            response.content
            response.raw.release_conn()
            retry = response.request.copy()
            retry.headers["Authorization"] = f"{scheme} {base64.b64encode(token[0].Buffer).decode()}"
            new_response = response.connection.send(retry, **kwargs)
            new_response.history.append(response)
            challenge = next((part.strip()[len(scheme):].strip() for part in new_response.headers.get("WWW-Authenticate", "").split(",")
                             if part.strip().startswith(scheme)), "")
            if new_response.status_code != 401 or not challenge:
                return new_response
            _, token = client.authorize(base64.b64decode(challenge))
            response = new_response
        return response

def powerbi_error_detail(session, report_id, body, response):
    import copy

    try:
        detail = "; ".join(response.json()["error"].get("details") or []) or response.text[:300]
    except Exception:
        return response.text[:300]

    def find_details(node):
        if isinstance(node, dict):
            for key, value in node.items():
                if key == "details" and isinstance(value, str):
                    yield value
                else:
                    yield from find_details(value)
        elif isinstance(node, list):
            for value in node:
                yield from find_details(value)

    try:
        query = copy.deepcopy(body["executeSemanticQueryRequest"])
        for item in query["queries"]:
            item["Query"]["Commands"] = [c for c in item["Query"]["Commands"] if "SemanticQueryDataShapeCommand" in c]
            item["QueryId"] = ""
        data = session.post(f"{POWERBI_SERVER}/powerbi/api/explore/reports/{report_id}/querydata", params={"synchronous": "true"},
                            json=query, timeout=600).json()
        cause = next(find_details(data), None)
        if cause:
            return f"{cause} (detalle del servidor: {detail})"
    except Exception:
        pass
    return detail

def descarga_de_informes(fecha_actualizacion):
    import json, uuid
    import requests
    from datetime import datetime, timedelta
    from urllib.parse import quote

    date = datetime.strptime(fecha_actualizacion, "%d/%m/%Y")
    next_date = date + timedelta(days=1)
    replacements = {
        "__FECHA_ISO__": date.strftime("%Y-%m-%d"),
        "__FECHA__": date.strftime("%d/%m/%Y"),
        "__FECHA_SIG_ISO__": next_date.strftime("%Y-%m-%d"),
        "__FECHA_SIG__": next_date.strftime("%d/%m/%Y"),
    }
    try:
        with open(POWERBI_TEMPLATES_PATH, encoding="utf-8") as file:
            templates = json.load(file)["informes"]
        with requests.Session() as session:
            session.auth = WindowsAuth()
            session.headers.update({"Accept": "application/json, text/plain, */*", "X-PowerBI-ResourceKey": "any"})
            print("   Conectando con el servidor de Power BI...")
            report = session.get(f"{POWERBI_SERVER}/reports/api/v2.0/PowerBIReports(Path='{quote(POWERBI_REPORT_PATH)}')", timeout=60)
            report.raise_for_status()
            report_id = report.json()["Id"]
            model = session.get(f"{POWERBI_SERVER}/powerbi/api/explore/reports/{report_id}/modelsAndExploration",
                                params={"preferReadOnlySession": "true"}, timeout=300)
            model.raise_for_status()
            model_id = model.json()["models"][0]["id"]
            for number, template in enumerate(templates, start=1):
                path = POWERBI_REPORTS[template["clave"]]
                text = json.dumps(template["cuerpo"], ensure_ascii=False)
                missing = [marker for marker in template["marcadores"] if marker not in text]
                if missing:
                    raise ValueError(f"la plantilla del INFORME {number} no tiene los marcadores {missing}; regenerala con tools/capturar_exportaciones_powerbi.py")
                for marker, value in replacements.items():
                    text = text.replace(marker, value)
                if "__FECHA" in text:
                    raise ValueError(f"la plantilla del INFORME {number} tiene marcadores de fecha sin reemplazar")
                body = json.loads(text)
                body["executeSemanticQueryRequest"]["modelId"] = model_id
                print(f"   DESCARGANDO INFORME {number} ({template['visual']})...")
                response = session.post(f"{POWERBI_SERVER}/powerbi/api/explore/reports/{report_id}/export/xlsx", json=body,
                                        headers={"ActivityId": str(uuid.uuid4()), "RequestId": str(uuid.uuid4())}, timeout=600)
                if response.status_code != 200 or not response.content.startswith(b"PK"):
                    raise RuntimeError(f"INFORME {number}: el servidor respondio {response.status_code}: {powerbi_error_detail(session, report_id, body, response)}")
                with open(path, "wb") as file:
                    file.write(response.content)
                print(f"   INFORME {number} DESCARGADO EXITOSAMENTE")
                print(f"   Guardado en: {path}")
    except Exception as e:
        print(f"   ERROR: {e}")


def generar_excels_temporales(ruta, columna_tienda):
    import os
    import pandas as pd

    print(f"   Leyendo reporte: {os.path.basename(ruta)}...")
    df = pd.read_excel(ruta, header=2, parse_dates=False)
    nombre_base = "Transferencias.xlsx" if any("ORIGEN" in str(col).upper() for col in df.columns) else "Compras.xlsx"
    tipo = "Transferencias" if nombre_base == "Transferencias.xlsx" else "Compras"
    print(f"   Tipo detectado: {tipo} (archivo base: {nombre_base})")
    df['CODIGO POS'] = df[COLUMNA_CODIGO_POS].apply(extract_pos_code)
    df = df[~df[columna_tienda].str.contains("VIAJERA", case=False, na=False)]
    df = df[~df[columna_tienda].str.contains("BRANDA", case=False, na=False)]
    df = df[df[COLUMNA_DIAS] >= DIAS_ANTIGUEDAD]
    df = df[df['CODIGO POS'].apply(pos_es_valido)]
    columnas_fecha = df.select_dtypes(include=['datetime64']).columns
    for col in columnas_fecha:
        df[col] = df[col].dt.strftime('%d/%m/%Y') 
    pos_unicos = [pos for pos in df['CODIGO POS'].unique() if pos is not None]
    print(f"   POS encontrados: {len(pos_unicos)}. Generando archivos...")
    for i, pos in enumerate(pos_unicos, 1):
        data_filtrada = df[df['CODIGO POS'] == pos]
        data_filtrada = data_filtrada.drop('CODIGO POS', axis=1)
        nombre_archivo = f"{pos}_{nombre_base}"
        print(f"      [{i}/{len(pos_unicos)}] Generando {nombre_archivo}...")
        os.makedirs(RUTA_OUTPUT, exist_ok=True)
        with pd.ExcelWriter(fr"{RUTA_OUTPUT}\{nombre_archivo}", engine='openpyxl', datetime_format='dd/mm/yyyy') as writer:
            data_filtrada.to_excel(writer, sheet_name=nombre_archivo, index=False)
            formatear_hoja(writer.sheets[nombre_archivo])
    print(f"   Reporte {os.path.basename(ruta)} finalizado ({len(pos_unicos)} archivos).")

def enviar_correo(outlook, destinatario, primer_adjunto, segundo_adjunto=False):
    import os
    try:
        usuario = os.getlogin()
        remitente = REMITENTES.get(usuario, "Equipo")
        copia = "analytics-team@example.com"
        mail = outlook.CreateItem(0)
        mail.Subject = "COMPRAS/TRANSFERENCIAS PENDIENTES"
        mail.HTMLBody = f"""
        <p>Buen día,</p>
        <p>Espero que se encuentren bien.</p>
        <p>Adjunto el consolidado de documentos relacionados con compras y transferencias que 
        llevan más de 10 días pendientes de recepción en el sistema. Agradezco su revisión y, 
        <strong>en caso de identificar alguna inconsistencia o novedad, les solicito amablemente reportarla 
        por este medio al correo analytics-team@example.com</strong>, con el fin de realizar el 
        seguimiento correspondiente y gestionar una solución.</p>
        <p>Quedamos atentos a cualquier comentario o requerimiento adicional.</p>
        <p>{remitente} - Analytics Team</p>
        """
        mail.Attachments.Add(primer_adjunto)
        if segundo_adjunto:
            mail.Attachments.Add(segundo_adjunto)
        if MODO_PRUEBA:
            mail.To = "; ".join(CORREO_PRUEBA)
        else:
            mail.To = destinatario
            mail.CC = copia
        mail.Send()
    except Exception as e:
        print(f"Error al enviar el correo a {destinatario}: {e}")
    finally:
        mail = None

def enviar_correos():
    import os, re, win32com.client 

    print("   Cerrando Outlook si está abierto...")
    kill_process("OUTLOOK.EXE")
    print("   Abriendo Outlook...")
    open_app(RUTA_OUTLOOK, 'OUTLOOK.EXE', 'Bandeja de entrada')
    outlook = win32com.client.Dispatch('Outlook.Application')
    outlook.GetNamespace("MAPI").GetDefaultFolder(6)
    archivos = [archivo for archivo in os.listdir(RUTA_OUTPUT) if os.path.isfile(os.path.join(RUTA_OUTPUT, archivo))]
    archivos_por_pos = {}
    for archivo in archivos:
        match = re.search(r'(\d+)', archivo)
        if match:
            pos = match.group(1)
            if pos not in archivos_por_pos:
                archivos_por_pos[pos] = []
            archivos_por_pos[pos].append(archivo)
    items = sorted(archivos_por_pos.items())
    if MODO_PRUEBA and LIMITE_ENVIOS_PRUEBA:
        print(f"   MODO PRUEBA: enviando solo los primeros {LIMITE_ENVIOS_PRUEBA} POS de {len(items)}.")
        items = items[:LIMITE_ENVIOS_PRUEBA]
    total = len(items)
    if total == 0:
        print("   No hay archivos en la carpeta de salida para enviar.")
        return
    print(f"   Correos a enviar: {total}")
    for i, (pos, grupo_archivos) in enumerate(items, 1):
        rutas_completas = []
        destinatario = "; ".join(CORREO_PRUEBA) if MODO_PRUEBA else f"pos{pos}@example.com"
        for archivo in grupo_archivos:
            ruta_completa = os.path.join(RUTA_OUTPUT, archivo)
            rutas_completas.append(ruta_completa)
        print(f"      [{i}/{total}] Enviando correo a {destinatario} ({len(rutas_completas)} adjunto(s))...")
        enviar_correo(outlook, destinatario, rutas_completas[0], rutas_completas[1] if len(rutas_completas) > 1 else False)
    print(f"   Envío finalizado ({total} correos).")

def main():
    from datetime import datetime, timedelta

    inicio = datetime.now()
    print("=" * 60)
    print(f"INICIO DEL PROCESO: {inicio.strftime('%d/%m/%Y %I:%M:%S %p')}")
    print("=" * 60)
    try:
        fecha_actualizacion = (datetime.now() - timedelta(days=DIAS_ANTIGUEDAD)).strftime('%d/%m/%Y')
        print(f"Fecha de finalización (hoy - {DIAS_ANTIGUEDAD} días): {fecha_actualizacion}")
        if DESCARGA_DE_INFORMES:
            print("Limpiando carpeta de entrada...")
            clean_folder(RUTA_INPUT), clean_folder(RUTA_OUTPUT)
            print("Iniciando descarga de informes desde Power BI...")
            descarga_de_informes(fecha_actualizacion)
        if SEPARAR_ARCHIVOS:
            print("Iniciando separación de archivos por POS...")
            for ruta, columna_tienda in REPORTES.items():
                generar_excels_temporales(ruta, columna_tienda)
        if ENVIAR_CORREOS:
            print("Iniciando envío de correos...")
            enviar_correos()
            print("CORREOS ENVIADOS CON ÉXITO")
    except Exception as e:
        print(f"OCURRIÓ UN ERROR EN EL FLUJO PRINCIPAL: {e}")
    finally:
        fin = datetime.now()
        duracion = fin - inicio
        print("=" * 60)
        print(f"PROCESO TERMINADO: {fin.strftime('%d/%m/%Y %I:%M:%S %p')}")
        print(f"Duración total: {duracion}")
        print("=" * 60)

if __name__ == '__main__':
    main()
