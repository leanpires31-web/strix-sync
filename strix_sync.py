import json
import os
import sys
import time
from datetime import datetime, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

import requests
from openpyxl import Workbook, load_workbook

STRIX_BASE_URL = os.getenv("STRIX_BASE_URL", "https://api.flotas.strix.com.ar").rstrip("/")
STRIX_USER = os.getenv("STRIX_USER", "").strip()
STRIX_PASS = os.getenv("STRIX_PASS", "").strip()
STRIX_ACCOUNT_ID = os.getenv("STRIX_ACCOUNT_ID", "").strip()
STRIX_TOKEN_MANUAL = os.getenv("STRIX_TOKEN_MANUAL", "").strip()

DRIVE_OUTPUT_DIR = Path(os.getenv("DRIVE_OUTPUT_DIR", r"G:\Mi unidad\STRIX"))
VENTANA_HORAS = int(os.getenv("STRIX_VENTANA_HORAS", "24"))
HORA_CORTE = int(os.getenv("STRIX_HORA_CORTE", "16"))
TIMEOUT = (10, 25)  # (conexion, lectura) en segundos

try:
    TZ_LOCAL = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    TZ_LOCAL = timezone(timedelta(hours=-3))

HEADERS_BASE = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "es-AR,es;q=0.9,en;q=0.8",
}

HEADERS_VEH = ["fecha_corrida", "thing_id", "dominio", "label", "marca", "modelo", "tipo"]
HEADERS_REC = [
    "fecha_corrida",
    "desde_ar",
    "hasta_ar",
    "thing_id",
    "dominio",
    "label",
    "km_ventana",
    "estado",
    "resumen_json",
]


def log(msg: str) -> None:
    ts = datetime.now(TZ_LOCAL).strftime("%H:%M:%S")
    print(f"[{ts}] {msg}", flush=True)


def obtener_token(session: requests.Session) -> str:
    if STRIX_TOKEN_MANUAL:
        log("Usando STRIX_TOKEN_MANUAL.")
        return STRIX_TOKEN_MANUAL

    if not STRIX_USER or not STRIX_PASS:
        raise RuntimeError("Faltan STRIX_USER o STRIX_PASS en variables de entorno.")

    url = f"{STRIX_BASE_URL}/oauth/token"
    data = {
        "grant_type": "password",
        "username": STRIX_USER,
        "password": STRIX_PASS,
        "scope": "all",
    }
    headers = {**HEADERS_BASE, "Content-Type": "application/x-www-form-urlencoded"}

    log(f"Solicitando token en {url} ...")
    last_exc: Exception | None = None
    for intento in range(1, 5):
        try:
            resp = session.post(url, data=data, headers=headers, timeout=TIMEOUT)
            if resp.status_code >= 400:
                log(f"Token sin BasicAuth devolvio {resp.status_code}; reintentando con auth...")
                resp = session.post(
                    url,
                    data=data,
                    auth=(STRIX_USER, STRIX_PASS),
                    headers=headers,
                    timeout=TIMEOUT,
                )

            if resp.status_code >= 400:
                raise RuntimeError(f"Error HTTP {resp.status_code} en /oauth/token: {resp.text[:300]}")

            token = (resp.json() or {}).get("access_token")
            if not token:
                raise RuntimeError("Respuesta sin access_token.")
            log("Token obtenido correctamente.")
            return token
        except (requests.RequestException, RuntimeError) as exc:
            last_exc = exc
            if intento < 4:
                espera = 15 * intento
                log(f"AVISO: fallo al pedir token (intento {intento}/4): {exc}. Reintentando en {espera}s...")
                time.sleep(espera)

    raise RuntimeError(f"No se pudo obtener token tras 4 intentos: {last_exc}")


def listar_vehiculos(session: requests.Session, token: str) -> list[dict]:
    if not STRIX_ACCOUNT_ID:
        raise RuntimeError("Falta STRIX_ACCOUNT_ID en variables de entorno.")

    url = f"{STRIX_BASE_URL}/v1.5/things"
    params = {"account_id": STRIX_ACCOUNT_ID, "types": "mrn:thing:vehicle"}
    headers = {**HEADERS_BASE, "Authorization": f"Bearer {token}"}

    log("Consultando listado de vehiculos...")
    resp = session.get(url, params=params, headers=headers, timeout=TIMEOUT)
    resp.raise_for_status()
    data = resp.json()
    vehiculos = data if isinstance(data, list) else (data.get("items") or data.get("data") or [])
    log(f"Vehiculos recibidos: {len(vehiculos)}")
    return vehiculos


def obtener_resumen_recorrido(
    session: requests.Session,
    token: str,
    thing_id: str,
    from_ms: int,
    to_ms: int,
) -> dict:
    url = f"{STRIX_BASE_URL}/v1.5/things/{thing_id}/trail_summarized"
    params = {"_from": from_ms, "_to": to_ms}
    headers = {**HEADERS_BASE, "Authorization": f"Bearer {token}"}
    for intento in range(3):
        resp = session.get(url, params=params, headers=headers, timeout=TIMEOUT)
        if resp.status_code in (429, 500, 502, 503, 504) and intento < 2:
            time.sleep(2 * (intento + 1))
            continue
        resp.raise_for_status()
        return resp.json() or {}
    return {}


def extraer_km(resumen: dict) -> float | None:
    if not isinstance(resumen, dict):
        return None

    for key in ("distance_km", "km", "kilometers"):
        val = resumen.get(key)
        if isinstance(val, (int, float)):
            return round(float(val), 2)

    for key in ("distance", "distance_meters", "total_distance", "traveled_distance"):
        val = resumen.get(key)
        if isinstance(val, (int, float)):
            return round(float(val) / 1000.0 if val > 500 else float(val), 2)

    for v in resumen.values():
        if isinstance(v, dict):
            nested = extraer_km(v)
            if nested is not None:
                return nested
    return None


def calcular_ventana_24h(ahora_local: datetime) -> tuple[datetime, datetime, str]:
    corte_hoy = ahora_local.replace(hour=HORA_CORTE, minute=0, second=0, microsecond=0)
    if ahora_local < corte_hoy:
        fin_local = corte_hoy - timedelta(days=1)
    else:
        fin_local = corte_hoy

    inicio_local = fin_local - timedelta(hours=VENTANA_HORAS)
    etiqueta = f"{fin_local.strftime('%Y-%m-%d_%H')}hs"
    return inicio_local, fin_local, etiqueta


def _guardar_wb_seguro(wb: Workbook, destino: Path) -> Path:
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_suffix(".tmp.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, destino)
        return destino
    except PermissionError:
        alternativo = destino.with_name(f"{destino.stem}_NUEVO.xlsx")
        wb.save(alternativo)
        if tmp.exists():
            tmp.unlink(missing_ok=True)
        log(f"AVISO: {destino.name} estaba abierto; guardado en {alternativo.name}")
        return alternativo


def _asegurar_encabezados(ws, encabezados: list[str]) -> None:
    if ws.max_row == 0 or (ws.max_row == 1 and ws.cell(1, 1).value is None):
        ws.append(encabezados)


def guardar_excel_acumulado(
    xlsx_path: Path,
    vehiculos_export: list[dict],
    resumen_export: list[dict],
    inicio_str: str,
    fin_str: str,
) -> Path:
    if xlsx_path.exists():
        try:
            wb = load_workbook(xlsx_path)
        except Exception as exc:
            log(f"AVISO: no se pudo leer {xlsx_path.name} ({exc}); creando libro nuevo.")
            wb = Workbook()
    else:
        wb = Workbook()

    stamp = datetime.now(TZ_LOCAL).strftime("%Y-%m-%d %H:%M:%S")

    # Hoja Vehiculos: append puro debajo de la ultima fila
    ws_veh = wb["Vehiculos"] if "Vehiculos" in wb.sheetnames else wb.active
    ws_veh.title = "Vehiculos"
    _asegurar_encabezados(ws_veh, HEADERS_VEH)
    for v in vehiculos_export:
        ws_veh.append([
            stamp,
            v.get("thing_id", ""),
            v.get("dominio", ""),
            v.get("label", ""),
            v.get("marca", ""),
            v.get("modelo", ""),
            str(v.get("tipo", "")),
        ])

    # Hoja Recorridos: append puro debajo de la ultima fila
    if "Recorridos" in wb.sheetnames:
        ws_rec = wb["Recorridos"]
    else:
        ws_rec = wb.create_sheet("Recorridos")
    _asegurar_encabezados(ws_rec, HEADERS_REC)

    agregadas = 0
    for r in resumen_export:
        summary = r.get("summary") or {}
        err = summary.get("time_with_contact_off", "")
        estado = err if isinstance(err, str) and err.startswith("Error Python:") else "OK"
        ws_rec.append([
            stamp,
            inicio_str,
            fin_str,
            r.get("thing_id", ""),
            r.get("dominio", ""),
            r.get("label", ""),
            r.get("km_ventana"),
            estado,
            json.dumps(summary, ensure_ascii=False),
        ])
        agregadas += 1

    ruta_guardada = _guardar_wb_seguro(wb, xlsx_path)
    log(
        f"Recorridos append: +{agregadas} filas agregadas al final "
        f"(filas en hoja: {ws_rec.max_row - 1})."
    )
    return ruta_guardada


def _escribir_texto_seguro(destino: Path, contenido: str) -> None:
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_suffix(destino.suffix + ".tmp")
    tmp.write_text(contenido, encoding="utf-8")
    try:
        os.replace(tmp, destino)
    except PermissionError:
        if tmp.exists():
            tmp.unlink(missing_ok=True)
        log(f"AVISO: no se pudo sobrescribir {destino.name} (archivo en uso).")


def main() -> None:
    t0 = time.time()
    salida_dir = DRIVE_OUTPUT_DIR
    try:
        salida_dir.mkdir(parents=True, exist_ok=True)
    except Exception as exc:
        respaldo = Path(__file__).resolve().parent / "salida_drive_pendiente"
        respaldo.mkdir(parents=True, exist_ok=True)
        log(f"AVISO: no se pudo acceder a {salida_dir} ({exc}); usando respaldo {respaldo}")
        salida_dir = respaldo

    log(f"Carpeta de salida: {salida_dir}")

    ahora_local = datetime.now(TZ_LOCAL)
    inicio_local, fin_local, etiqueta_turno = calcular_ventana_24h(ahora_local)
    inicio_str = inicio_local.strftime("%Y-%m-%d %H:%M")
    fin_str = fin_local.strftime("%Y-%m-%d %H:%M")

    from_ms = int(inicio_local.astimezone(timezone.utc).timestamp() * 1000)
    to_ms = int(fin_local.astimezone(timezone.utc).timestamp() * 1000)

    log(f"Ventana de {VENTANA_HORAS}h (AR): {inicio_str} -> {fin_str} (turno {etiqueta_turno})")

    with requests.Session() as session:
        token = obtener_token(session)
        vehiculos = listar_vehiculos(session, token)

        log(f"Iniciando reporte de {VENTANA_HORAS}h ({inicio_str} a {fin_str})...")
        vehiculos_export = []
        resumen_export = []
        errores = 0
        total_km_turno = 0.0
        total = len(vehiculos)

        for idx, v in enumerate(vehiculos, start=1):
            thing_id = v.get("id", "")
            info = v.get("info") or {}
            dominio = info.get("domain", "")
            label = info.get("label", "")

            vehiculos_export.append({
                "thing_id": thing_id,
                "dominio": dominio,
                "label": label,
                "marca": info.get("make", ""),
                "modelo": info.get("model", ""),
                "tipo": v.get("types", ""),
            })

            if not thing_id:
                continue

            try:
                resumen = obtener_resumen_recorrido(session, token, thing_id, from_ms, to_ms)
                km_turno = extraer_km(resumen)
                if km_turno is not None:
                    total_km_turno += km_turno
                resumen_export.append({
                    "thing_id": thing_id,
                    "dominio": dominio,
                    "label": label,
                    "km_ventana": km_turno,
                    "summary": resumen,
                })
            except Exception as exc:
                errores += 1
                resumen_export.append({
                    "thing_id": thing_id,
                    "dominio": dominio,
                    "label": label,
                    "km_ventana": None,
                    "summary": {"time_with_contact_off": f"Error Python: {exc}"},
                })

            if idx == 1 or idx % 5 == 0 or idx == total:
                elapsed = time.time() - t0
                log(f"Progreso: {idx}/{total} ({dominio or thing_id}) | errores: {errores} | {elapsed:.1f}s")

            time.sleep(0.1)

        _escribir_texto_seguro(
            salida_dir / "vehiculos_strix.json",
            json.dumps(vehiculos_export, ensure_ascii=False, indent=2),
        )
        _escribir_texto_seguro(
            salida_dir / "resumen_recorridos.json",
            json.dumps(resumen_export, ensure_ascii=False, indent=2),
        )

        xlsx_unico = salida_dir / "strix_reporte.xlsx"
        ruta_final = guardar_excel_acumulado(
            xlsx_unico, vehiculos_export, resumen_export, inicio_str, fin_str
        )

        log(
            f"OK: Actualizado {ruta_final.name} en {salida_dir} "
            f"| Total {VENTANA_HORAS}h: {total_km_turno:.2f} km | {total} vehiculos | {errores} errores"
        )


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        log(f"FATAL: {exc}")
        sys.exit(1)