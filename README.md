# PowerBiReportExportBot

A bot that downloads two reports from a Power BI Report Server dashboard over plain HTTP (no browser), splits them by store and emails each store the pending purchase and transfer documents. The export requests are captured once from the browser and then replayed with `requests` and Windows integrated authentication.

> This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

## What it does

1. Downloads two "Export data" reports (pending purchases and pending store transfers) from a Power BI Report Server dashboard as `.xlsx` files.
2. Keeps the rows pending for at least N days (default 10), drops non-applicable stores and extracts the store code.
3. Writes one formatted Excel file per store.
4. Sends one Outlook email per store with its files attached and a copy to a shared mailbox. A test mode redirects everything to test recipients and limits the number of emails.

## How it works

- **Capture once** (`tools/capturar_exportaciones_powerbi.py`): a Playwright-driven Edge session opens the dashboard, applies the filters and clicks "Export data" in each visual. The script intercepts the `POST .../powerbi/api/explore/reports/<id>/export/xlsx` requests and stores their JSON bodies as templates in `src/exportaciones_powerbi.json`, replacing the date with markers (`__FECHA_ISO__`, `__FECHA_SIG_ISO__`, `__FECHA__`, `__FECHA_SIG__`) and removing the model id.
- **Replay without a browser** (`src/main.py`): the bot loads the templates, fills the date markers, looks up the report id and the model id through the Report Server REST API, injects the model id and posts each body to the export endpoint. The server returns the `.xlsx`, which is validated and saved as is.
- **Windows authentication**: a custom `requests` auth class answers the `401 Negotiate/NTLM` challenge through SSPI (`pywin32`), using the user logged in on the PC, so no password is requested or stored.
- **Readable errors**: when an export fails, the same query is run against the `querydata` endpoint, which returns the real cause that the export endpoint hides.
- **Email**: pandas + openpyxl for the per-store files, Outlook through COM (`win32com`) for the delivery.

## Tech stack

Python 3, requests, pywin32 (SSPI / Outlook COM), pandas, openpyxl, psutil, Playwright (only for the capture tool), Power BI Report Server.

## Project structure

```
PowerBiReportExportBot/
  src/
    main.py
    exportaciones_powerbi.example.json
  tools/
    capturar_exportaciones_powerbi.py
  requirements.txt
  .env.example
```

## Setup

1. `python -m venv .venv` and `pip install -r requirements.txt` (then `playwright install` if you will run the capture tool).
2. Set the environment variables listed in `.env.example` (the scripts read `os.environ` and do not load `.env` files by themselves): `REPORT_SERVER_URL` and, optionally, `REPORT_PATH`.
3. Create `src/exportaciones_powerbi.json`. Either run the capture tool against your own dashboard, or copy `src/exportaciones_powerbi.example.json` and replace its fictitious tables, columns and filters with the ones of your report. The example shows the expected structure: `clave`, `visual`, `marcadores` and the captured `cuerpo`. The keys must match `POWERBI_REPORTS` in `main.py` (`despachos_cedi`, `traslados_tiendas`).
4. The folders `input`, `output` and `docs` are created next to `src` on demand.

## Usage

```
python tools/capturar_exportaciones_powerbi.py    # only when the dashboard visuals change
python src/main.py
```

The flags at the top of `main.py` (`DESCARGA_DE_INFORMES`, `SEPARAR_ARCHIVOS`, `ENVIAR_CORREOS`, `MODO_PRUEBA`) enable or disable each stage. Leave `MODO_PRUEBA = True` while testing.

Author: Miguel Angel Gonzalez Higuita
