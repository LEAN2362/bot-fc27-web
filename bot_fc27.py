import os
import sys
import re
import io
import json
import math
import html as html_lib
import base64
import random
import shutil
import time
import unicodedata
import email.utils
import xml.etree.ElementTree as ET
from urllib.parse import quote
import requests
import gspread
from datetime import datetime, timedelta, timezone
from DrissionPage import ChromiumOptions, ChromiumPage
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
import pandas as pd
from google import genai

try:
    from PIL import Image, ImageOps
except Exception:
    Image = None
    ImageOps = None

# ==========================================
# CONFIGURACIÓN GENERAL Y CREDENCIALES (BASE EXCLUSIVA FUT.GG — 10,000 CARTAS + 15M)
# ==========================================
_G_PART1 = "AQ.Ab8RN6KGQFnimiJeqwsb"
_G_PART2 = "KKcbIWeCUq6SggjfhQ6kIN9aKIFafA"
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", _G_PART1 + _G_PART2)

_T_PART1 = "9090839192:AAGP0TTaNkQP1I"
_T_PART2 = "LRKvqSFvbsyZtdYuM3PPw"
TELEGRAM_TOKEN = os.environ.get("TELEGRAM_TOKEN", _T_PART1 + _T_PART2)
TELEGRAM_CHAT_ID = os.environ.get("TELEGRAM_CHAT_ID", "7676084666")

PRESUPUESTO_MAXIMO = 15000000  # Tope ampliado a 15 Millones de monedas
MAX_JUGADORES = 10000          # Base exclusiva FUT.GG escalada a 10,000 jugadores
PAGINAS_FUTGG = 350            # Hasta 350 páginas en FUT.GG (~10,000+ cartas)
PLATAFORMA_FUTGG = os.environ.get("PLATAFORMA_FUTGG", "pc").strip().lower()
if PLATAFORMA_FUTGG not in ("pc", "console"):
    PLATAFORMA_FUTGG = "pc"
INTERVALO_VIGILANTE_MIN = 15
archivo_excel = "Lista_Jugadores_FC27.xlsx"
ARCHIVO_CRED = "credenciales_google.json"
NOMBRE_SHEET = "Base_Datos_FC27"

# Parámetros de los 6 Motores de Trading Avanzado
HORAS_TOPE_INMOVILIZACION = 72.0
STOP_LOSS_PCT = -10.0
TAKE_PROFIT_1_PCT = 8.0
TAKE_PROFIT_2_PCT = 18.0
MARGEN_LAZY_BUYER = 1.12

MODELOS_PREFERIDOS = ["gemini-3.8-flash", "gemini-3.5-flash-lite", "gemini-3.5-flash"]

REFERENCIA_FODDER = {
    83: {"compra": 950,   "venta": 1800},
    84: {"compra": 1200,  "venta": 2200},
    85: {"compra": 2800,  "venta": 4500},
    86: {"compra": 5500,  "venta": 8500},
    87: {"compra": 9500,  "venta": 14000},
    88: {"compra": 14500, "venta": 21000},
    89: {"compra": 22000, "venta": 32000},
}

# Pisos mínimos realistas por valoración para impedir outliers/glitches/descarte en el padrón general
PISOS_MINIMOS_REALISTAS_MEDIA = {
    83: 650,
    84: 650,
    85: 1800,
    86: 3500,
    87: 6000,
    88: 9500,
    89: 14000,
    90: 20000,
    91: 28000,
    92: 35000,
}

# Pisos lógicos estrictos de mercado para el Radar de Medias SBC (Fodder 83-89, solo cartas Oro)
PISOS_LOGICOS_FODDER = {
    83: 650,
    84: 750,
    85: 2000,
    86: 4500,
    87: 7500,
    88: 11500,
    89: 18000,
}

TOPE_PRECIO_BASE_EVO = 15000
UMBRAL_SUBIDA_EVO_PCT = 35.0
TOPE_TOTW_DESCARTE = 16500
COLUMNAS_RADAR_FODDER = ["Media", "Precio_Mas_Barato", "Jugadores_Referencia", "Piso_Compra", "Techo_Venta", "Senal", "Enlace_Optimo"]
COLUMNAS_RADAR_TOTW = ["Jugador", "Media", "Precio_Actual", "Fuente", "Break_Even_5%", "Precio_Lazy_1h", "Riesgo", "Enlace_Optimo"]
FILTRADORES_X = ["FutSheriff", "DonkTrading", "WeaverImpha", "ArcadeFUT", "AsyFutTrader", "LeanDesign_"]
COLUMNAS_RADAR_FILTRACIONES = [
    "Fecha", "Filtrador", "Categoria", "Titular",
    "Cartas_O_Medias_Afectadas", "Impacto_Mercado",
    "Accion_Sugerida", "Nivel_Confianza", "Enlace"
]

def precio_cumple_piso_media(precio, media):
    """Valida que el precio de una carta de media alta no sea un glitch, estadística ni valor de descarte imposible."""
    try:
        p = int(precio)
        m = int(media) if str(media).isdigit() else 0
    except Exception:
        return False
    if p <= 0:
        return False
    if m in PISOS_MINIMOS_REALISTAS_MEDIA and p < PISOS_MINIMOS_REALISTAS_MEDIA[m]:
        return False
    if m >= 93 and p < 35000:
        return False
    return True

def ahora_arg():
    """Devuelve siempre la fecha y hora exacta de Argentina (UTC-3)."""
    tz_arg = timezone(timedelta(hours=-3))
    return datetime.now(tz_arg).replace(tzinfo=None)

# ==========================================
# CONEXIÓN Y SINCRONIZACIÓN CON GOOGLE SHEETS (NUBE 24/7)
# ==========================================
def obtener_cliente_gsheets():
    """Autentica gspread usando credenciales_google.json o la variable de entorno GCP_CREDENTIALS (GitHub Actions)."""
    try:
        if os.path.exists(ARCHIVO_CRED):
            print(f"🔑 Autenticando Google Sheets mediante archivo local '{ARCHIVO_CRED}'...")
            return gspread.service_account(filename=ARCHIVO_CRED)

        raw_env = (os.environ.get("GCP_CREDENTIALS") or os.environ.get("GOOGLE_CREDENTIALS_JSON") or "").strip()
        if raw_env:
            print("🔑 Autenticando Google Sheets mediante variable de entorno GCP_CREDENTIALS...")
            cred_dict = json.loads(raw_env)
            return gspread.service_account_from_dict(cred_dict)
    except Exception as e_auth:
        print(f"⚠️ [Google Sheets] Error autenticando credenciales: {e_auth}")
    return None

def subir_dataframe_gsheets(sh, nombre_hoja, df_subir, max_filas=25000, fecha_corte=""):
    df_limpio = df_subir.tail(max_filas).fillna("") if len(df_subir) > max_filas else df_subir.fillna("")
    try:
        ws = sh.worksheet(nombre_hoja)
        ws.clear()
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=nombre_hoja, rows=str(max(500, len(df_limpio) + 50)), cols="25")
    if not df_limpio.empty:
        datos_lista = [df_limpio.columns.values.tolist()] + df_limpio.astype(str).values.tolist()
        ws.update(values=datos_lista, range_name="A1")
        n_subidas = len(df_limpio)
    else:
        ws.update(values=[df_subir.columns.values.tolist()], range_name="A1")
        n_subidas = 0
    etq_ts = f" | Corte: {fecha_corte}" if fecha_corte else ""
    print(f"   ✅ [Google Sheets] Hoja '{nombre_hoja}': {n_subidas:,} filas subidas{etq_ts}")
    return n_subidas

def sincronizar_todo_a_google_sheets(
    df_final, fecha_actual, texto_limpio, oraculo_txt,
    df_cartera, df_alertas, df_pnl_excel, df_fodder,
    df_evos, df_totw, df_domino, df_filtraciones=None
):
    gc = obtener_cliente_gsheets()
    if not gc:
        print(
            "⚠️ [Google Sheets] Sin credenciales configuradas (ni 'credenciales_google.json' ni env 'GCP_CREDENTIALS'). "
            "Solo se guardó localmente en Lista_Jugadores_FC27.xlsx."
        )
        return

    try:
        print(f"\n☁️ Subiendo base de datos actualizada a Google Sheets ('{NOMBRE_SHEET}') | Timestamp: {fecha_actual}...")
        sh = gc.open(NOMBRE_SHEET)
        total_filas = 0
        hojas_ok = 0

        total_filas += subir_dataframe_gsheets(sh, "Historial_Tendencias", df_final, max_filas=25000, fecha_corte=fecha_actual)
        hojas_ok += 1

        df_ia_nube = pd.DataFrame({"Fecha": [fecha_actual], "Reporte": [texto_limpio], "Oraculo": [oraculo_txt]})
        total_filas += subir_dataframe_gsheets(sh, "Recomendacion_IA", df_ia_nube, max_filas=100, fecha_corte=fecha_actual)
        hojas_ok += 1

        total_filas += subir_dataframe_gsheets(sh, "Mi_Cartera", df_cartera, max_filas=1000, fecha_corte=fecha_actual)
        hojas_ok += 1

        total_filas += subir_dataframe_gsheets(sh, "Mis_Alertas", df_alertas, max_filas=500, fecha_corte=fecha_actual)
        hojas_ok += 1

        if not df_pnl_excel.empty:
            total_filas += subir_dataframe_gsheets(sh, "Dashboard_Financiero", df_pnl_excel, max_filas=200, fecha_corte=fecha_actual)
            hojas_ok += 1
        if not df_fodder.empty:
            total_filas += subir_dataframe_gsheets(sh, "Radar_Fodder", df_fodder, max_filas=200, fecha_corte=fecha_actual)
            hojas_ok += 1
        if not df_evos.empty:
            total_filas += subir_dataframe_gsheets(sh, "Radar_Evos", df_evos, max_filas=500, fecha_corte=fecha_actual)
            hojas_ok += 1

        df_totw_sync = df_totw if (df_totw is not None and not df_totw.empty) else pd.DataFrame(columns=COLUMNAS_RADAR_TOTW)
        total_filas += subir_dataframe_gsheets(sh, "Radar_TOTW", df_totw_sync, max_filas=500, fecha_corte=fecha_actual)
        hojas_ok += 1

        if not df_domino.empty:
            total_filas += subir_dataframe_gsheets(sh, "Radar_Links_Domino", df_domino, max_filas=500, fecha_corte=fecha_actual)
            hojas_ok += 1

        df_filt_sync = df_filtraciones if (df_filtraciones is not None and not df_filtraciones.empty) else pd.DataFrame(columns=COLUMNAS_RADAR_FILTRACIONES)
        total_filas += subir_dataframe_gsheets(sh, "Radar_Filtraciones", df_filt_sync, max_filas=200, fecha_corte=fecha_actual)
        hojas_ok += 1

        print(
            f"✅ ¡Google Sheets ('{NOMBRE_SHEET}') actualizado con éxito! "
            f"{total_filas:,} filas totales subidas en {hojas_ok} hojas | Último corte: {fecha_actual}"
        )
    except Exception as e_sync:
        print(f"⚠️ [Google Sheets] Error sincronizando hojas (Excel local sí quedó guardado): {e_sync}")

# ==========================================
# TECLADO INTERACTIVO DE TELEGRAM (BOTONES)
# ==========================================
TECLADO_TELEGRAM = json.dumps({
    "keyboard": [
        [{"text": "💼 Balance"}, {"text": "📊 Estado P&L"}, {"text": "🎒 Mi Cartera"}],
        [{"text": "⚡ Flipping / Gangas"}, {"text": "🔗 Links Dominó"}, {"text": "🔮 Oráculo Leaks"}],
        [{"text": "🧱 Fodder"}, {"text": "🖤 TOTW Piso"}, {"text": "🧬 Evos"}],
        [{"text": "⚡ FUT.GG"}, {"text": "🎯 Mis Alertas"}, {"text": "🔍 Ayuda Comandos"}]
    ],
    "resize_keyboard": True,
    "is_persistent": True
})

def enviar_alerta_telegram(mensaje, con_teclado=True):
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/sendMessage"
    bloques = [mensaje[i:i+3800] for i in range(0, len(mensaje), 3800)]
    for bloque in bloques:
        payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": bloque,
            "parse_mode": "Markdown",
            "disable_web_page_preview": True
        }
        if con_teclado:
            payload["reply_markup"] = TECLADO_TELEGRAM
        try:
            r = requests.post(url, data=payload, timeout=10)
            if r.status_code != 200:
                texto_seguro = bloque.replace("*", "").replace("_", "").replace("`", "")
                payload_seguro = {
                    "chat_id": TELEGRAM_CHAT_ID,
                    "text": texto_seguro,
                    "disable_web_page_preview": True
                }
                if con_teclado:
                    payload_seguro["reply_markup"] = TECLADO_TELEGRAM
                requests.post(url, data=payload_seguro, timeout=10)
        except Exception as e:
            print(f"⚠️ Error de conexión con Telegram: {e}")

_CACHE_MODELOS_FLASH_GEMINI = {}
_TTL_CACHE_MODELOS_FLASH = 900

def _es_error_404_gemini(exc):
    code = getattr(exc, "code", None)
    if code is None:
        code = getattr(exc, "status_code", None)
    if code == 404 or str(code) == "404":
        return True
    txt = str(exc or "").upper()
    return "404" in txt or "NOT_FOUND" in txt or "NOT FOUND" in txt

def _extraer_texto_rest_gemini(data_j):
    if not isinstance(data_j, dict):
        return ""
    cands = data_j.get("candidates") or []
    if not cands:
        return ""
    partes = (cands[0].get("content") or {}).get("parts") or []
    return "".join(str(p.get("text", "")) for p in partes if isinstance(p, dict)).strip()

def _clave_orden_modelo_flash(nombre_mod):
    """Ordena modelos Flash del más reciente al más antiguo (mayor tupla = más reciente)."""
    low = str(nombre_mod or "").lower()
    m_ver = re.search(r"gemini-(\d+)(?:\.(\d+))?", low)
    major = int(m_ver.group(1)) if m_ver else 0
    minor = int(m_ver.group(2)) if (m_ver and m_ver.group(2) is not None) else 0
    es_estable = 0 if any(tok in low for tok in ("preview", "exp", "experimental")) else 1
    no_lite = 0 if "lite" in low else 1
    nums_extra = tuple(int(n) for n in re.findall(r"\d+", low))
    return (major, minor, es_estable, no_lite, nums_extra, low)

def _descubrir_modelos_flash_disponibles(api_key):
    """
    Consulta GET v1beta/models con caché en memoria para autodetectar modelos Flash
    activos que soporten generateContent, descartando embedding/tts/image y versiones
    retiradas (1.5 / 2.0 / 2.5), ordenados del más reciente al más antiguo.
    """
    key_clean = str(api_key or "").strip()
    if not key_clean:
        return []

    ahora_ts = time.time()
    entrada_cache = _CACHE_MODELOS_FLASH_GEMINI.get(key_clean)
    if entrada_cache and (ahora_ts - entrada_cache[0]) < _TTL_CACHE_MODELOS_FLASH:
        return list(entrada_cache[1])

    encontrados = []
    vistos = set()
    try:
        url = f"https://generativelanguage.googleapis.com/v1beta/models?key={key_clean}"
        r = requests.get(url, timeout=15)
        if r.status_code == 200:
            data = r.json()
            modelos_raw = data.get("models") if isinstance(data, dict) else []
            for m in (modelos_raw or []):
                if not isinstance(m, dict):
                    continue
                metodos = m.get("supportedGenerationMethods") or []
                if "generateContent" not in metodos:
                    continue
                raw_name = str(m.get("name") or "").strip()
                if not raw_name:
                    continue
                mod_id = raw_name[7:] if raw_name.startswith("models/") else raw_name
                low = mod_id.lower()
                if "flash" not in low:
                    continue
                if any(ex in low for ex in ("embedding", "tts", "image")):
                    continue
                if re.search(r"(?<!\d)(?:1\.0|1\.5|2\.0|2\.5)(?!\d)", low):
                    continue
                m_ver = re.search(r"gemini-(\d+)(?:\.(\d+))?", low)
                if m_ver:
                    ver_tupla = (int(m_ver.group(1)), int(m_ver.group(2) or 0))
                    if ver_tupla <= (2, 5):
                        continue
                if mod_id not in vistos:
                    vistos.add(mod_id)
                    encontrados.append(mod_id)
    except Exception:
        return []

    encontrados.sort(key=_clave_orden_modelo_flash, reverse=True)
    if encontrados:
        _CACHE_MODELOS_FLASH_GEMINI[key_clean] = (ahora_ts, list(encontrados))
    return encontrados

def llamar_gemini_turbo(prompt):
    lista_modelos = list(MODELOS_PREFERIDOS)
    hubo_404 = False
    client = None

    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        for mod in lista_modelos:
            try:
                resp = client.models.generate_content(model=mod, contents=prompt)
                if resp and getattr(resp, "text", None):
                    return resp.text, mod
            except Exception as e_mod:
                if _es_error_404_gemini(e_mod):
                    hubo_404 = True
                continue
    except Exception as e_sdk:
        if _es_error_404_gemini(e_sdk):
            hubo_404 = True

    payload_txt = {"contents": [{"parts": [{"text": prompt}]}]}
    for mod_rest in lista_modelos:
        try:
            url_rest = f"https://generativelanguage.googleapis.com/v1beta/models/{mod_rest}:generateContent?key={GEMINI_API_KEY}"
            r = requests.post(url_rest, json=payload_txt, timeout=20)
            if r.status_code == 200:
                txt = _extraer_texto_rest_gemini(r.json())
                if txt:
                    return txt, f"rest/{mod_rest}"
            elif r.status_code == 404:
                hubo_404 = True
        except Exception:
            continue

    if hubo_404:
        modelos_auto = [m for m in _descubrir_modelos_flash_disponibles(GEMINI_API_KEY) if m not in lista_modelos]
        if modelos_auto and client is not None:
            for mod_a in modelos_auto:
                try:
                    resp = client.models.generate_content(model=mod_a, contents=prompt)
                    if resp and getattr(resp, "text", None):
                        return resp.text, f"{mod_a} (Auto)"
                except Exception:
                    continue
        for mod_a in modelos_auto:
            try:
                url_rest = f"https://generativelanguage.googleapis.com/v1beta/models/{mod_a}:generateContent?key={GEMINI_API_KEY}"
                r = requests.post(url_rest, json=payload_txt, timeout=20)
                if r.status_code == 200:
                    txt = _extraer_texto_rest_gemini(r.json())
                    if txt:
                        return txt, f"rest/{mod_a} (Auto)"
            except Exception:
                continue

    return "", ""

def llamar_gemini_vision_bot(prompt, imagen_bytes):
    """Analiza una imagen (captura de filtración de X) con Gemini Vision (SDK + fallback REST inlineData + anti-404)."""
    if not imagen_bytes:
        return "", ""
    img_bytes_opt = bytes(imagen_bytes)
    mime_type = "image/jpeg"
    pil_img = None
    if Image is not None:
        try:
            img = Image.open(io.BytesIO(img_bytes_opt))
            if ImageOps is not None:
                img = ImageOps.exif_transpose(img)
            if img.mode not in ("RGB", "L"):
                img = img.convert("RGB")
            elif img.mode == "L":
                img = img.convert("RGB")
            if img.width > 1600:
                ratio = 1600.0 / float(img.width)
                img = img.resize((1600, max(1, int(img.height * ratio))), Image.LANCZOS)
            buf = io.BytesIO()
            img.save(buf, format="JPEG", quality=88, optimize=True)
            img_bytes_opt = buf.getvalue()
            pil_img = img
        except Exception:
            pil_img = None

    modelos_vis = list(MODELOS_PREFERIDOS)
    hubo_404 = False
    client = None
    parte_img_sdk = None

    try:
        client = genai.Client(api_key=GEMINI_API_KEY)
        if pil_img is None:
            from google.genai import types as genai_types
            parte_img_sdk = genai_types.Part.from_bytes(data=img_bytes_opt, mime_type=mime_type)
        contenido_sdk = [prompt, pil_img if pil_img is not None else parte_img_sdk]
        for mod in modelos_vis:
            try:
                resp = client.models.generate_content(model=mod, contents=contenido_sdk)
                if resp and getattr(resp, "text", None):
                    return resp.text, mod
            except Exception as e_mod:
                if _es_error_404_gemini(e_mod):
                    hubo_404 = True
                continue
    except Exception as e_sdk:
        if _es_error_404_gemini(e_sdk):
            hubo_404 = True

    # Fallback REST API inlineData base64
    payload = None
    try:
        b64_img = base64.b64encode(img_bytes_opt).decode("ascii")
        payload = {
            "contents": [{
                "parts": [
                    {"text": prompt},
                    {"inlineData": {"mimeType": mime_type, "data": b64_img}}
                ]
            }]
        }
        for mod_rest in modelos_vis:
            try:
                url_rest = f"https://generativelanguage.googleapis.com/v1beta/models/{mod_rest}:generateContent?key={GEMINI_API_KEY}"
                r = requests.post(url_rest, json=payload, timeout=25)
                if r.status_code == 200:
                    txt = _extraer_texto_rest_gemini(r.json())
                    if txt:
                        return txt, f"rest/{mod_rest}"
                elif r.status_code == 404:
                    hubo_404 = True
            except Exception:
                continue
    except Exception:
        pass

    # Autodetección anti-404: reintentar con modelos Flash activos devueltos por v1beta/models
    if hubo_404:
        modelos_auto = [m for m in _descubrir_modelos_flash_disponibles(GEMINI_API_KEY) if m not in modelos_vis]
        if modelos_auto and client is not None:
            contenido_sdk = [prompt, pil_img if pil_img is not None else parte_img_sdk]
            if contenido_sdk[1] is not None:
                for mod_a in modelos_auto:
                    try:
                        resp = client.models.generate_content(model=mod_a, contents=contenido_sdk)
                        if resp and getattr(resp, "text", None):
                            return resp.text, f"{mod_a} (Auto)"
                    except Exception:
                        continue
        if payload is not None:
            for mod_a in modelos_auto:
                try:
                    url_rest = f"https://generativelanguage.googleapis.com/v1beta/models/{mod_a}:generateContent?key={GEMINI_API_KEY}"
                    r = requests.post(url_rest, json=payload, timeout=25)
                    if r.status_code == 200:
                        txt = _extraer_texto_rest_gemini(r.json())
                        if txt:
                            return txt, f"rest/{mod_a} (Auto)"
                except Exception:
                    continue

    return "", ""

UMBRAL_DESFASE_VERSION_PCT = 45.0

def sin_tildes(texto):
    return ''.join(c for c in unicodedata.normalize('NFD', str(texto)) if unicodedata.category(c) != 'Mn')

def extraer_media_exacta(texto):
    """Extrae una media válida (45-99) de un nombre formateado. Devuelve '' si falta o es '??'."""
    if not texto:
        return ""
    m = re.search(r'Media\s*(\d{2})\b', str(texto))
    if m:
        val = int(m.group(1))
        if 45 <= val <= 99:
            return str(val)
    return ""

def categoria_version_carta(texto_nombre_o_tipo):
    """Clasifica estrictamente la carta en 'Normal/Oro', 'TOTW/IF' o 'Promo/Especial' para impedir cruces falsos."""
    t = sin_tildes(str(texto_nombre_o_tipo)).upper()
    if any(k in t for k in ["TOTW", "IN-FORM", "INFORM", "TEAM OF THE WEEK", "RARITY-TOTW", "RARITY_TOTW"]) or re.search(r'(?:-\s*IF\b|\(IF\b|\bIF\))', t):
        return "TOTW/IF"
    palabras_promo = [
        "ICON", "HERO", "EVO", "EVOLUTION", "PROMO", "SPECIAL", "RTTK", "RTTF",
        "TRAILBLAZER", "CENTURION", "THUNDER", "TOTY", "TOTS", "FUTTIES",
        "WINTER", "WILDCARD", "FUTURE STAR", "BIRTHDAY", "FANTASY", "POTM",
        "FLASHBACK", "SHOWDOWN", "RUSH", "SHAPESHIFTER", "GRASSROOT", "IMMORTAL",
        "DREAMCHASER", "NUMERO", "TRACK STAR", "GLOBETROTTER", "SUCCESSION",
        "CORNERSTONE", "SCREAM", "FC PRO", "DYNASTY", "RADIOACTIVE", "GOLAZO",
        "PATH TO GLORY", "MAKE YOUR MARK", "GREATS OF THE GAME", "END OF AN ERA",
        "ONES TO WATCH", "OTW", "RULEBREAKER", "HEADLINER", "SIGNATURE",
        "OUT OF POSITION", "VERSUS", "MOMENTS", "STORYLINE", "FOUNDATIONS",
        "WORLD TOUR", "MODE MASTERY", "UCL", "UEL", "UECL", "LIBERTADORES", "SUDAMERICANA"
    ]
    if any(k in t for k in palabras_promo):
        return "Promo/Especial"
    return "Normal/Oro"

def normalizar_nombre_completo(nombre_completo):
    """Normaliza el nombre completo sin tildes ni sufijos de paréntesis para emparejamiento exacto."""
    nombre_base = str(nombre_completo).split(' (')[0]
    limpio = sin_tildes(nombre_base).lower()
    limpio = re.sub(r'\bjr\.?\b', 'junior', limpio)
    limpio = re.sub(r'\bsr\.?\b', 'senior', limpio)
    limpio = re.sub(r'\bst\.?\b', 'saint', limpio)
    palabras = [p for p in re.findall(r'[a-z]+', limpio) if len(p) >= 2]
    if not palabras:
        palabras = re.findall(r'[a-z]+', limpio)
    return "_".join(palabras)

def clave_cruce(nombre_completo):
    """Clave primaria quirúrgica: nombre completo normalizado + media exacta + categoría de carta."""
    media = extraer_media_exacta(nombre_completo)
    if not media:
        return ""
    nom_norm = normalizar_nombre_completo(nombre_completo)
    if not nom_norm:
        return ""
    cat_ver = categoria_version_carta(nombre_completo)
    return f"{nom_norm}|{media}|{cat_ver}"

def clave_cruce_apellido_media(nombre_completo):
    """Clave secundaria controlada: inicial + apellido + media exacta + categoría (nunca sin media ni cruzando categorías)."""
    media = extraer_media_exacta(nombre_completo)
    if not media:
        return ""
    nom_norm = normalizar_nombre_completo(nombre_completo)
    palabras = [p for p in nom_norm.split('_') if p]
    if not palabras:
        return ""
    cat_ver = categoria_version_carta(nombre_completo)
    if len(palabras) >= 2:
        identificador = f"{palabras[0][0]}_{palabras[-1]}"
    else:
        identificador = palabras[0]
    return f"{identificador}|{media}|{cat_ver}"

# ==========================================
# MATEMÁTICA FINANCIERA EA TAX, LAZY & STOP-LOSS (SOPORTE 15M)
# ==========================================
def paso_escalon_ea(precio):
    if precio < 1000:
        return 50
    elif precio < 10000:
        return 100
    elif precio < 50000:
        return 250
    elif precio < 100000:
        return 500
    return 1000

def es_multiplo_escalon_ea(precio, presupuesto_max=PRESUPUESTO_MAXIMO):
    """Valida que un precio sea estrictamente múltiplo de los escalones oficiales del mercado EA FC."""
    try:
        p = int(precio)
    except Exception:
        return False
    if not (200 <= p <= presupuesto_max):
        return False
    return (p % paso_escalon_ea(p)) == 0

def redondear_escalon_ea(precio, hacia_arriba=False):
    if precio <= 0:
        return 0
    paso = paso_escalon_ea(precio)
    if hacia_arriba:
        return int(math.ceil(precio / paso) * paso)
    return int(math.floor(precio / paso) * paso)

def redondear_escalon_ea_cercano(precio):
    if precio <= 0:
        return 0
    paso = paso_escalon_ea(precio)
    return max(200, int(round(float(precio) / paso) * paso))

def calcular_break_even(precio_compra):
    if precio_compra <= 0:
        return 0
    return redondear_escalon_ea(precio_compra / 0.95, hacia_arriba=True)

def calcular_puja_maxima_segura(precio_actual_mercado, roi_objetivo=0.10):
    if precio_actual_mercado <= 0:
        return 0
    ingreso_neto_actual = precio_actual_mercado * 0.95
    compra_objetivo = ingreso_neto_actual / (1.0 + roi_objetivo)
    return redondear_escalon_ea(compra_objetivo, hacia_arriba=False)

def calcular_precio_lazy(precio_referencia, precio_pagado=0, max_hist=0, muestras=0, margen_lazy=MARGEN_LAZY_BUYER):
    """Calcula el precio Lazy respetando EA Tax (5%), rentabilidad mínima y techo histórico firme (max_hist)."""
    if precio_referencia <= 0:
        return 0
    base_lazy = precio_referencia * margen_lazy
    if precio_pagado > 0:
        min_rentable = (precio_pagado * 1.10) / 0.95
        base_lazy = max(base_lazy, min_rentable)
    piso_empate = calcular_break_even(precio_pagado if precio_pagado > 0 else precio_referencia)
    lazy_ea = redondear_escalon_ea(base_lazy, hacia_arriba=True)

    # Respetar techo firme reciente (no sugerir Lazy por encima de max_hist si hay historial suficiente)
    if muestras >= 3 and max_hist > 0 and lazy_ea > max_hist:
        techo_ea = redondear_escalon_ea(max_hist, hacia_arriba=False)
        if techo_ea >= piso_empate:
            return techo_ea
        return piso_empate

    return max(lazy_ea, piso_empate)

def calcular_stop_loss_sugerido(precio_pagado):
    if precio_pagado <= 0:
        return 0
    venta_emergencia = (precio_pagado * (1.0 + (STOP_LOSS_PCT / 100.0))) / 0.95
    return redondear_escalon_ea(venta_emergencia, hacia_arriba=False)

def ganancia_neta_minima_real(precio_actual):
    """Umbral mínimo de ganancia neta proyectada Post-Tax (5%) para eliminar ruido en cartas baratas."""
    if precio_actual < 5000:
        return 350
    elif precio_actual <= 25000:
        return 750
    return 1500

def calcular_horas_inmovilizacion(fecha_compra_str):
    if not fecha_compra_str or str(fecha_compra_str).strip() == "":
        return 0.0
    try:
        dt_compra = datetime.strptime(str(fecha_compra_str).strip(), "%Y-%m-%d %H:%M")
        delta = ahora_arg() - dt_compra
        return max(0.0, round(delta.total_seconds() / 3600.0, 1))
    except Exception:
        return 0.0

def _es_texto_extinta(texto):
    """Detecta explícitamente indicadores de carta extinta o sin cotización de mercado en FUT.GG."""
    s = str(texto or "").strip()
    if not s:
        return False
    s_low = sin_tildes(s).lower().strip()
    if s_low in {"0", "-", "—", "–", "--", "n/a", "na", "extinct", "extinta", "no price", "unavailable", "untradeable", "sbc", "obj", "objective", "concept", "none"}:
        return True
    if re.search(r'\b(?:extinct|extinta|untradeable|no\s+price|not\s+on\s+market|sbc\s+only|objective)\b', s_low):
        return True
    # Solo ceros, guiones o espacios (ej: "0", "0 coins", "- -")
    if re.fullmatch(r'[\s\-—–0]+(?:coins?|mnds?)?', s_low):
        return True
    return False

def _limpiar_ruido_dom_precio(texto):
    """Elimina tokens de estadísticas in-game (PAC/SHO/PAS/DRI/DEF/PHY/IGS/BGS), descarte, rangos, likes, medidas e IDs."""
    t = str(texto or "")
    # Quitar frases de descarte / quick sell / rangos PR para nunca confundir valor de descarte ni rangos con precio de mercado
    t = re.sub(r'(?:quick\s*sell|quicksell|discard|descarte|price\s*range|pr\s*range|\bpr\b|min\s*price|max\s*price)\s*[:#]?\s*[\d.,]+\s*[KkMm]?(?:\s*[-–—]\s*[\d.,]+\s*[KkMm]?)?', ' ', t, flags=re.IGNORECASE)
    # Quitar cualquier rango numérico explícito tipo "10,000 - 50,000" o "1.5M - 3M"
    t = re.sub(r'\b\d[\d.,]*\s*[KkMm]?\s*[-–—]\s*\d[\d.,]*\s*[KkMm]?\b', ' ', t)
    # Quitar estadísticas de carta (PAC/SHO/PAS/DRI/DEF/PHY/DIV/HAN/KIC/REF/SPD/POS/IGS/BGS/OVR)
    t = re.sub(r'\b(?:IGS|BGS|PAC|SHO|PAS|DRI|DEF|PHY|DIV|HAN|KIC|REF|SPD|POS|OVR|RATING|WF|SM|SKILL|CONTRACTS?|LIKES?|VIEWS?|COMMENTS?|XP|PTS|ID|AGE|CHEM|FOOT)\s*[:#]?\s*\d+(?:[.,]\d+)?[KkMm]?\b', ' ', t, flags=re.IGNORECASE)
    t = re.sub(r'\b\d+(?:[.,]\d+)?[KkMm]?\s*(?:IGS|BGS|PAC|SHO|PAS|DRI|DEF|PHY|LIKES?|VIEWS?|COMMENTS?|CONTRACTS?|CM|KG|FT|LB|XP|PTS|%)\b', ' ', t, flags=re.IGNORECASE)
    t = re.sub(r'#\d+\b', ' ', t)
    return t

def _parsear_valor_monedas_km(fuente_texto, presupuesto_max, permitir_enteros_sin_formato=True):
    """
    Extrae precios K/M (ej. 14.5K -> 14500, 1.2M -> 1200000), con comas o enteros
    exigiendo estrictamente múltiplos válidos de los escalones oficiales EA Sports FC.
    Devuelve:
      > 0 : precio válido en escalón EA
        0 : extinta / sin precio válido
       -1 : precio real pero superior a presupuesto_max (no hacer fallback)
    """
    if not fuente_texto:
        return 0
    if _es_texto_extinta(fuente_texto):
        return 0
    texto_norm = _limpiar_ruido_dom_precio(fuente_texto).strip()
    if not texto_norm or _es_texto_extinta(texto_norm):
        return 0

    # 1. Sufijos K y M (ej. 14.5K -> 14500, 1.2M -> 1200000, 1.25M -> 1250000)
    precios_km = re.findall(r'(?<!\d)(\d+(?:[.,]\d+)?)\s*([KkMm])\b', texto_norm)
    for num_s, unidad in precios_km:
        num_clean = float(num_s.replace(',', '.'))
        if num_clean <= 0:
            return 0
        mult = 1000000 if unidad.upper() == 'M' else 1000
        val = int(round(num_clean * mult))
        if val > presupuesto_max:
            return -1
        if es_multiplo_escalon_ea(val, presupuesto_max):
            return val
        # Ajuste exacto por redondeo visual de FUT.GG a 1 decimal en rango 10k-50k (ej. 14.25K -> "14.3K", 14.75K -> "14.8K")
        if unidad.upper() == 'K' and 10000 <= val < 50000 and ('.' in num_s or ',' in num_s):
            ajustado = int(round(val / 250.0) * 250)
            if abs(ajustado - val) <= 50 and es_multiplo_escalon_ea(ajustado, presupuesto_max):
                return ajustado

    # 2. Números con separadores de miles por comas (ej. 14,500 o 1,250,000) -> estricto múltiplo EA
    precios_comas = re.findall(r'\b(\d{1,3}(?:,\d{3})+)\b', texto_norm)
    for p_c in precios_comas:
        val = int(p_c.replace(',', ''))
        if val > presupuesto_max:
            return -1
        if es_multiplo_escalon_ea(val, presupuesto_max):
            return val

    # 3. Enteros directos SOLO si provienen de un nodo aislado de precio (evita tomar IGS/BGS/IDs de texto completo)
    if permitir_enteros_sin_formato:
        enteros = re.findall(r'\b(\d{3,8})\b', texto_norm)
        for ent in enteros:
            val = int(ent)
            if val > presupuesto_max:
                return -1
            if es_multiplo_escalon_ea(val, presupuesto_max):
                return val
    return 0

def extraer_precio_robusto(texto_precio, texto_fila, presupuesto_max, media=0):
    """Parsea primero el nodo aislado de precio; nunca recurre a texto_fila si el nodo indica extinta."""
    if texto_precio and str(texto_precio).strip():
        if _es_texto_extinta(texto_precio):
            return 0
        val_p = _parsear_valor_monedas_km(texto_precio, presupuesto_max, permitir_enteros_sin_formato=True)
        if val_p == -1:
            return -1
        if val_p > 0 and (not media or precio_cumple_piso_media(val_p, media)):
            return val_p
        return 0
    if texto_fila and texto_fila != texto_precio:
        if _es_texto_extinta(texto_fila):
            return 0
        val_f = _parsear_valor_monedas_km(texto_fila, presupuesto_max, permitir_enteros_sin_formato=False)
        if val_f == -1:
            return -1
        if val_f > 0 and (not media or precio_cumple_piso_media(val_f, media)):
            return val_f
    return 0

def extraer_precio_carta_unica_gg(texto_card, presupuesto_max, texto_precio="", es_extinta_dom=False, media=0):
    """
    Extrae el precio únicamente dentro de la caja individual de cada carta en FUT.GG.
    - Si el nodo de precio indica extinta ('0', '-', '—', 'Extinct', 'SBC', 'OBJ'), devuelve 0 inmediatamente
      sin jamás caer al texto completo de la carta ni tomar estadísticas (PAC/SHO/DRI/OVR/IGS) o descarte.
    - Si el precio real supera presupuesto_max, devuelve -1 para evitar descartes falsos.
    """
    if es_extinta_dom:
        return 0

    tp_clean = str(texto_precio or "").strip()
    if tp_clean:
        if _es_texto_extinta(tp_clean):
            return 0
        val_p = _parsear_valor_monedas_km(tp_clean, presupuesto_max, permitir_enteros_sin_formato=True)
        if val_p == -1:
            return -1
        if val_p > 0:
            if media and not precio_cumple_piso_media(val_p, media):
                return 0
            return val_p
        # El nodo de precio existía pero no contenía un precio EA válido -> tratar como extinta (0), jamás leer stats
        return 0

    if not texto_card:
        return 0

    # Fallback estricto línea por línea SOLO cuando el DOM no expuso selector de precio:
    # rechaza líneas de stats/OVR/descarte y exige formato explícito de precio (K/M, comas o línea pura de precio EA).
    # No abortar por líneas sueltas como '-' o '0' (tendencia vacía, 0 PlayStyles+, etc.).
    lineas_candidatas = []
    for ln in str(texto_card).splitlines():
        l_s = ln.strip()
        if not l_s:
            continue
        l_low = sin_tildes(l_s).lower().strip()
        if re.search(r'\b(?:extinct|extinta|untradeable|no\s+price|not\s+on\s+market|sbc\s+only)\b', l_low):
            return 0
        if _es_texto_extinta(l_s):
            continue
        # Ignorar líneas de estadísticas de 2 dígitos (OVR/PAC/SHO/PAS/DRI/DEF/PHY) o de descarte/rango
        if re.fullmatch(r'\d{1,2}', l_s):
            continue
        if re.search(r'\b(?:PAC|SHO|PAS|DRI|DEF|PHY|DIV|HAN|KIC|REF|SPD|POS|IGS|BGS|OVR|DISCARD|QUICK\s*SELL|QUICKSELL|RANGE|PR|WF|SM|SKILL|FOOT|CM|KG)\b', l_s, flags=re.IGNORECASE):
            continue
        if re.search(r'\d[\d.,]*\s*[KkMm]?\s*[-–—]\s*\d[\d.,]*\s*[KkMm]?', l_s):
            continue
        lineas_candidatas.append(l_s)

    # Priorizar líneas con formato inequívoco de moneda (K/M o comas)
    for l_s in lineas_candidatas:
        val_fmt = _parsear_valor_monedas_km(l_s, presupuesto_max, permitir_enteros_sin_formato=False)
        if val_fmt == -1:
            return -1
        if val_fmt > 0:
            if media and not precio_cumple_piso_media(val_fmt, media):
                continue
            return val_fmt

    # Último recurso: línea que contenga EXCLUSIVAMENTE un entero múltiplo de escalón EA (ej. "650" o "950")
    for l_s in reversed(lineas_candidatas):
        if re.fullmatch(r'\d{3,4}', l_s):
            val_e = int(l_s)
            # Evitar años o IGS típicos (>1800 sin coma en texto libre); precios < 1000 en FUT.GG sí salen como "350", "650", "950"
            if 200 <= val_e <= 950 and es_multiplo_escalon_ea(val_e, presupuesto_max):
                if media and not precio_cumple_piso_media(val_e, media):
                    continue
                return val_e
    return 0

def validar_precio_plataforma_gg(valor_json=None, texto_nodo="", presupuesto_max=PRESUPUESTO_MAXIMO, media=0):
    """
    Valida un precio individual de PC o Consola proveniente de datos hidratados JSON o de un nodo DOM
    específico de precio en FUT.GG. Exige estrictamente escalón oficial EA y piso realista por media.
    Devuelve > 0 (válido), 0 (extinta/inválido) o -1 (real pero por encima de presupuesto_max).
    """
    if valor_json is not None and str(valor_json).strip() != "":
        try:
            v_num = int(round(float(valor_json)))
            if v_num > presupuesto_max:
                return -1
            if v_num > 0 and es_multiplo_escalon_ea(v_num, presupuesto_max):
                if not media or precio_cumple_piso_media(v_num, media):
                    return v_num
        except Exception:
            pass
    tn = str(texto_nodo or "").strip()
    if tn:
        if _es_texto_extinta(tn):
            return 0
        v_dom = _parsear_valor_monedas_km(tn, presupuesto_max, permitir_enteros_sin_formato=True)
        if v_dom == -1:
            return -1
        if v_dom > 0 and es_multiplo_escalon_ea(v_dom, presupuesto_max):
            if not media or precio_cumple_piso_media(v_dom, media):
                return v_dom
    return 0

def calcular_estadisticas_historicas(df_viejo):
    stats = {}
    if df_viejo is None or df_viejo.empty:
        return stats
    col_key = 'Enlace_Optimo' if 'Enlace_Optimo' in df_viejo.columns else ('Enlace_Futbin' if 'Enlace_Futbin' in df_viejo.columns else None)
    if not col_key:
        return stats
    try:
        df_cp = df_viejo.copy()
        df_cp['Precio_Actual'] = pd.to_numeric(df_cp['Precio_Actual'], errors='coerce').fillna(0).astype(int)
        df_cp['_media_num'] = df_cp['Jugador'].astype(str).apply(lambda x: int(extraer_media_exacta(x) or 0))
        mask_val = df_cp.apply(
            lambda r: r['Precio_Actual'] > 0
            and es_multiplo_escalon_ea(r['Precio_Actual'], PRESUPUESTO_MAXIMO)
            and precio_cumple_piso_media(r['Precio_Actual'], r['_media_num']),
            axis=1
        )
        df_valido = df_cp[mask_val]
        agrupado = df_valido.groupby(col_key)['Precio_Actual'].agg(['min', 'max', 'mean', 'count'])
        for enlace, row in agrupado.iterrows():
            stats[enlace] = {
                'min': int(row['min']),
                'max': int(row['max']),
                'prom': int(round(row['mean'])),
                'count': int(row['count'])
            }
    except Exception:
        pass
    return stats

# ==========================================
# MOTOR DE CLASIFICACIÓN DE TRADING (BASE EXCLUSIVA FUT.GG)
# ==========================================
def diagnosticar_senal_trading(p_act, p_ant, min_hist, max_hist, prom_hist, muestras):
    if p_act <= 0:
        return "⚪ Rango Neutro"

    var_reciente = (((p_act - p_ant) / p_ant) * 100.0) if p_ant > 0 else 0.0
    desc_vs_prom = (((p_act - prom_hist) / prom_hist) * 100.0) if prom_hist > 0 else 0.0
    amplitud_pct = (((max_hist - min_hist) / min_hist) * 100.0) if min_hist > 0 else 0.0

    # 1. Protección prioritaria contra Cuchillo Cayendo (nunca etiquetar compra en caída libre)
    if (var_reciente <= -22.0 and p_act < min_hist and muestras >= 3) or (var_reciente <= -25.0 and muestras >= 2):
        return "⚠️ Cuchillo Cayendo (Esperar Piso)"

    # 2. Exigencia de ganancia neta mínima real Post-Tax (evita ruido de monedas bajas)
    min_ganancia = ganancia_neta_minima_real(p_act)
    ref_rebote_prom = min(prom_hist, max_hist) if (prom_hist > 0 and max_hist > 0) else prom_hist
    ganancia_proy_prom = int(round((ref_rebote_prom * 0.95) - p_act)) if ref_rebote_prom > 0 else 0
    ganancia_proy_ant = int(round((p_ant * 0.95) - p_act)) if p_ant > 0 else 0

    if muestras >= 2 and amplitud_pct >= 12.0 and desc_vs_prom <= -5.0 and var_reciente >= -18.0 and ganancia_proy_prom >= min_ganancia:
        return "⚡ Flipping Rápido (Alta Liquidez)"

    if muestras >= 2 and p_act <= int(min_hist * 1.03) and desc_vs_prom <= -6.0 and var_reciente > -22.0 and ganancia_proy_prom >= min_ganancia:
        return "💎 Rebote en Suelo Firme"

    if var_reciente <= -5.0 and max(ganancia_proy_prom, ganancia_proy_ant) >= min_ganancia:
        return "🟢 Caída Moderada (Puja)"

    ganancia_subida = int(round((p_act * 0.95) - p_ant)) if p_ant > 0 else 0
    if var_reciente >= 6.0 and ganancia_subida >= min_ganancia:
        return "🔴 En Subida (Tomar Ganancia)"

    return "⚪ Rango Neutro"

def obtener_radar_ciclo_futchampions(datos_jugadores):
    dias = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
    ahora = ahora_arg()
    dia_idx = ahora.weekday()
    dia_nombre = dias[dia_idx]
    hora = ahora.hour

    pautas_wl = {
        0: ("🟢 FASE ACUMULACIÓN POST-WL (LUNES)", "Sell-off terminado. Comprar cartas Meta en piso; suben miércoles/jueves."),
        1: ("🟡 FASE TRANSICIÓN / UCL (MARTES)", "Mercado calmo en Meta. Priorizar Flipping por puja, Lazy Listing y Fodder antes de las 15 hs."),
        2: ("📈 FASE PRE-RIVALS (MIÉRCOLES)", "Empieza la demanda de equipos para el finde. Mantener (Hold) cartas Meta compradas el lunes."),
        3: ("🔥 PICO DE LIQUIDEZ RIVALS (JUEVES)", "Inyección de monedas en PC. Excelente ventana para vender Meta y hacer Lazy Listing agresivo."),
        4: ("🚨 PICO DE HYPE & PROMO (VIERNES)", "Vender equipo Meta antes de las 14:30 hs ARG o comprar en el pánico de sobres de las 15:05 hs."),
        5: ("⚡ MITAD DE FUT CHAMPIONS (SÁBADO)", "Peligro de caída nocturna en cartas Meta. No retener cartas caras después de las 21:00 hs ARG."),
        6: ("🩸 SELL-OFF DE FUT CHAMPIONS (DOMINGO)", "La gente termina WL y vende todo. Cazar gangas Meta con Puja Máxima (-10% ROI) a la noche.")
    }
    titulo_fase, consejo_wl = pautas_wl.get(dia_idx, ("⚖️ CICLO ESTÁNDAR", "Operar por bandas históricas."))

    meta_cands = [
        j for j in (datos_jugadores or [])
        if 18000 <= int(j.get("Precio_Actual", 0)) <= PRESUPUESTO_MAXIMO
        and float(j.get("Variacion_Bruta_%", 0)) <= -2.0
        and "⚠️" not in str(j.get("Senal_Trading", ""))
    ]
    meta_cands = sorted(meta_cands, key=lambda x: float(x.get("Variacion_Bruta_%", 0)))[:3]

    txt_meta = ""
    for m in meta_cands:
        nom_m = m["Jugador"].split(" (")[0]
        enl_m = m.get("Enlace_Optimo", m.get("Enlace_Futbin", ""))
        puja_m = m.get("Puja_Max_10%_ROI", calcular_puja_maxima_segura(m["Precio_Actual"]))
        lazy_m = m.get("Precio_Lazy_Sugerido", calcular_precio_lazy(m["Precio_Actual"]))
        txt_meta += f"   • [*{nom_m}*]({enl_m}): `{m['Precio_Actual']:,}` (🔨 Pujar: `{puja_m:,}` | 🎯 Lazy: `{lazy_m:,}`)\n"

    if not txt_meta:
        txt_meta = "   • _Cartas Meta firmes en este corte (usar Lazy Listing en cartera)._\n"

    return (
        f"🏆 *CICLO SEMANAL FUT CHAMPIONS ({dia_nombre} {hora:02d}:00 hs)*\n━━━━━━━━━━━━━━━━━━\n"
        f"🧭 Fase: *{titulo_fase}*\n"
        f"💡 Estrategia: _{consejo_wl}_\n"
        f"🎯 *Top Objetivos Meta en Descuento:*\n{txt_meta}\n"
    )

def detectar_links_domino(datos_gg_procesados, df_evos):
    if not datos_gg_procesados:
        return "🔗 *RASTREADOR DE LINKS & EFECTO DOMINÓ*\n━━━━━━━━━━━━━━━━━━\nSin datos suficientes.\n\n", pd.DataFrame()

    cartas_motor = [
        j for j in datos_gg_procesados
        if int(j.get("Precio_Actual", 0) or 0) > 0
        and float(j.get("Variacion_Bruta_%", 0)) >= 20.0
    ]

    if not cartas_motor:
        return "🔗 *RASTREADOR DE LINKS & EFECTO DOMINÓ*\n━━━━━━━━━━━━━━━━━━\nSin explosiones base (>20%) que disparen segunda ola en este corte.\n\n", pd.DataFrame()

    medias_calientes = set()
    for cm in cartas_motor[:8]:
        m_match = extraer_media_exacta(cm.get("Jugador", ""))
        if m_match:
            medias_calientes.add(int(m_match))

    if not medias_calientes:
        medias_calientes = {82, 83, 84}

    candidatos_domino = []
    for j in datos_gg_procesados:
        p_act = int(j.get("Precio_Actual", 0))
        var_b = float(j.get("Variacion_Bruta_%", 0))
        if not (700 <= p_act <= 9500 and -10.0 <= var_b <= 3.0):
            continue
        m_match = extraer_media_exacta(j.get("Jugador", ""))
        med_j = int(m_match) if m_match else 0
        if med_j in medias_calientes:
            puja_d = calcular_puja_maxima_segura(p_act, 0.10)
            lazy_d = calcular_precio_lazy(
                p_act,
                max_hist=int(j.get("Precio_Max_Hist", 0) or 0),
                muestras=int(j.get("Muestras_Hist", 0) or 0)
            )
            candidatos_domino.append({
                "Jugador_Dormido": j["Jugador"].split(" (")[0] + f" (Media {med_j})",
                "Media": med_j,
                "Precio_Actual": p_act,
                "Puja_Sugerida": puja_d,
                "Target_Lazy_2da_Ola": lazy_d,
                "Enlace": j.get("Enlace_Optimo", j.get("Enlace_Futbin", ""))
            })

    df_domino = pd.DataFrame(candidatos_domino)
    if df_domino.empty:
        return "🔗 *RASTREADOR DE LINKS & EFECTO DOMINÓ*\n━━━━━━━━━━━━━━━━━━\nLas cartas compañeras ya ajustaron su precio.\n\n", df_domino

    df_domino = df_domino.sort_values(by=["Media", "Precio_Actual"], ascending=[False, True]).head(6)
    motor_nombres = ", ".join([c["Jugador"].split(" (")[0] for c in cartas_motor[:3]])

    txt_dom = (
        f"🔗 *EFECTO DOMINÓ (2da Ola por Hype en: {motor_nombres})*\n━━━━━━━━━━━━━━━━━━\n"
        f"_Cartas del mismo rango/requisito que aún NO subieron y están en piso:_\n"
    )
    for _, row in df_domino.head(4).iterrows():
        txt_dom += (
            f"👤 [*{row['Jugador_Dormido']}*]({row['Enlace']}) — Piso: `{row['Precio_Actual']:,} mnds`\n"
            f"   └ 🔨 Pujar: `{row['Puja_Sugerida']:,}` | 🎯 Salida 2da Ola / Lazy: `{row['Target_Lazy_2da_Ola']:,}`\n\n"
        )
    return txt_dom, df_domino

def armar_resumen_flipping_gangas(datos_finales):
    if not datos_finales:
        return "⚠️ Sin datos cargados para filtrar Flipping."

    gangas_flip = [
        j for j in datos_finales
        if int(j.get("Precio_Actual", 0) or 0) > 0
        and any(k in str(j.get("Senal_Trading", "")) for k in ["⚡", "💎", "🟢"])
        and "⚠️" not in str(j.get("Senal_Trading", ""))
        and float(j.get("Variacion_Bruta_%", 0)) < 0
    ]
    gangas_flip = sorted(gangas_flip, key=lambda x: float(x.get("Variacion_Bruta_%", 0)))[:6]

    trampas = [
        j for j in datos_finales
        if int(j.get("Precio_Actual", 0) or 0) > 0
        and "⚠️" in str(j.get("Senal_Trading", ""))
    ][:3]

    txt = "⚡ *RADAR DE FLIPPING RÁPIDO & LAZY LISTING (FUT.GG)*\n━━━━━━━━━━━━━━━━━━\n"
    if gangas_flip:
        for g in gangas_flip:
            nom = g["Jugador"].split(" (")[0]
            enl = g.get("Enlace_Optimo", g.get("Enlace_Futbin", ""))
            p_act = int(g["Precio_Actual"])
            puja = int(g.get("Puja_Max_10%_ROI", calcular_puja_maxima_segura(p_act)))
            emp = int(g.get("Break_Even_5%", calcular_break_even(p_act)))
            lazy = int(g.get("Precio_Lazy_Sugerido", calcular_precio_lazy(p_act)))
            senal = g.get("Senal_Trading", "🟢 Compra")
            txt += (
                f"👤 [*{nom}*]({enl}) — `{p_act:,} mnds` (`{g['Variacion_Bruta_%']}%`)\n"
                f"   └ 🏷️ Señal: *{senal}*\n"
                f"   └ 🔨 *Puja Máx:* `{puja:,}` | ⚖️ *Empate:* `{emp:,}` | 🎯 *Lazy 1h:* `{lazy:,}`\n\n"
            )
    else:
        txt += "Sin caídas de flipping inmediato en este corte.\n\n"

    if trampas:
        txt += "🛑 *TRAMPAS DE VALOR (CUCHILLOS CAYENDO - NO ENTRAR):*\n"
        for t in trampas:
            nom_t = t["Jugador"].split(" (")[0]
            txt += f"• *{nom_t}* (`{t['Precio_Actual']:,} mnds`, `{t['Variacion_Bruta_%']}%`) — Rompió soporte sin rebote.\n"
        txt += "\n"

    return txt

# ==========================================
# PROCESADOR EXCLUSIVO FUT.GG (HASTA 10,000 CARTAS)
# ==========================================
def procesar_datos_futgg(datos_gg, historial_precios, stats_historicas, fecha_actual):
    """
    Procesa hasta 10,000 cartas extraídas exclusivamente desde FUT.GG, calculando métricas
    financieras (EA Tax 5%, Puja Máx, Lazy 1h), bandas históricas y señales de trading.
    Preserva explícitamente las cartas extintas con Precio_Actual = 0 sin contaminar rankings.
    """
    datos_procesados = []
    vistos_enl = set()
    activas_cnt = 0
    extintas_cnt = 0

    for g in (datos_gg or []):
        enlace_gg = str(g.get("Enlace_GG", "") or "").strip()
        if not enlace_gg or enlace_gg in vistos_enl:
            continue

        media_g = extraer_media_exacta(g.get("Jugador_GG", "")) or (
            str(g.get("Media", "")) if str(g.get("Media", "")).isdigit() and 45 <= int(g.get("Media", "0")) <= 99 else ""
        )
        if not media_g:
            continue

        media_int = int(media_g)
        p_raw = int(g.get("Precio_FUTGG", 0) or 0)
        es_extinta = bool(g.get("Es_Extinta", False)) or p_raw <= 0

        if es_extinta:
            p_act = 0
        else:
            if not es_multiplo_escalon_ea(p_raw, PRESUPUESTO_MAXIMO) or not precio_cumple_piso_media(p_raw, media_int):
                # Precio inválido / outlier imposible -> marcar como extinta (0) en lugar de contaminar
                p_act = 0
                es_extinta = True
            else:
                p_act = p_raw

        vistos_enl.add(enlace_gg)
        etiqueta_gg = str(g.get("Tipo_Carta", "") or "Normal").strip()
        if es_carta_base_url_gg(enlace_gg) and etiqueta_gg.upper() in ("TOTW", "TOTW/IF", "IN-FORM"):
            etiqueta_gg = "Normal"
        nombre_base = str(g.get("Jugador_GG", "Jugador")).split(" (")[0].strip()
        nombre_jug_final = f"{nombre_base} (Media {media_g} - {etiqueta_gg} - FUT.GG)"
        plat_carta = str(g.get("Plataforma", "Consola" if PLATAFORMA_FUTGG == "console" else "PC") or "PC")

        es_nueva = enlace_gg not in historial_precios
        precio_anterior = int(historial_precios.get(enlace_gg, p_act) or p_act)
        st_h = stats_historicas.get(enlace_gg)

        if p_act <= 0:
            extintas_cnt += 1
            min_hist = int(st_h["min"]) if st_h else 0
            max_hist = int(st_h["max"]) if st_h else 0
            prom_hist = int(st_h["prom"]) if st_h else 0
            muestras = int(st_h["count"]) if st_h else 0
            datos_procesados.append({
                "Fecha": fecha_actual,
                "Jugador": nombre_jug_final,
                "Categoria_Carta": categoria_version_carta(nombre_jug_final),
                "Plataforma": plat_carta,
                "Precio_Anterior": precio_anterior if precio_anterior > 0 else 0,
                "Precio_Actual": 0,
                "Precio_Consola": 0,
                "Precio_Min_Hist": min_hist,
                "Precio_Max_Hist": max_hist,
                "Precio_Prom_Hist": prom_hist,
                "Muestras_Hist": muestras,
                "Estado_Historico": "⛔ Extinta",
                "Senal_Trading": "⛔ Extinta (Sin Precio)",
                "Puja_Max_10%_ROI": 0,
                "Break_Even_5%": 0,
                "Precio_Lazy_Sugerido": 0,
                "Variacion_Bruta_%": 0.0,
                "Beneficio_Neto_Mnds": 0,
                "Variacion_Neta_%": 0.0,
                "Accion": "⛔ EXTINTA",
                "Enlace_Optimo": enlace_gg
            })
            continue

        activas_cnt += 1
        var_b = (((p_act - precio_anterior) / precio_anterior) * 100.0) if precio_anterior > 0 else 0.0
        ganancia_neta = int(round((p_act * 0.95) - precio_anterior)) if precio_anterior > 0 and p_act > precio_anterior else 0
        var_n = (ganancia_neta / precio_anterior) * 100.0 if precio_anterior > 0 else 0.0

        st_eff = st_h or {"min": p_act, "max": p_act, "prom": p_act, "count": 1}
        min_hist = min(st_eff["min"], p_act) if st_eff["min"] > 0 else p_act
        max_hist = max(st_eff["max"], p_act)
        prom_hist = st_eff["prom"] if st_eff["prom"] > 0 else p_act
        muestras = int(st_eff["count"])
        descuento_vs_prom = (((p_act - prom_hist) / prom_hist) * 100.0) if prom_hist > 0 else 0.0

        if muestras >= 2 and p_act <= min_hist and p_act < prom_hist:
            estado_hist = "💎 MÍNIMO HISTÓRICO"
        elif descuento_vs_prom <= -12.0:
            estado_hist = f"📉 {descuento_vs_prom:.0f}% vs Prom"
        else:
            estado_hist = "Normal"

        senal_tr = diagnosticar_senal_trading(p_act, precio_anterior, min_hist, max_hist, prom_hist, muestras)

        if "⚠️" in senal_tr:
            accion = "⚠️ EVITAR (CAÍDA)"
        elif any(k in senal_tr for k in ("⚡", "💎", "🟢")):
            accion = "🟢 COMPRAR"
        elif "🔴" in senal_tr or (var_n >= 5.0 and ganancia_neta >= ganancia_neta_minima_real(precio_anterior)):
            accion = "🔴 VENDER"
        elif es_nueva:
            accion = "🆕 NUEVO"
        else:
            accion = "⚪ MANTENER"

        p_con_raw = int(g.get("Precio_Consola", 0) or 0)
        if p_con_raw > 0 and es_multiplo_escalon_ea(p_con_raw, PRESUPUESTO_MAXIMO) and precio_cumple_piso_media(p_con_raw, media_int):
            p_con_val = p_con_raw
        elif plat_carta == "Consola" and p_act > 0:
            p_con_val = p_act
        else:
            p_con_val = 0

        datos_procesados.append({
            "Fecha": fecha_actual,
            "Jugador": nombre_jug_final,
            "Categoria_Carta": categoria_version_carta(nombre_jug_final),
            "Plataforma": plat_carta,
            "Precio_Anterior": precio_anterior,
            "Precio_Actual": p_act,
            "Precio_Consola": p_con_val,
            "Precio_Min_Hist": min_hist,
            "Precio_Max_Hist": max_hist,
            "Precio_Prom_Hist": prom_hist,
            "Muestras_Hist": muestras,
            "Estado_Historico": estado_hist,
            "Senal_Trading": senal_tr,
            "Puja_Max_10%_ROI": calcular_puja_maxima_segura(p_act, 0.10),
            "Break_Even_5%": calcular_break_even(p_act),
            "Precio_Lazy_Sugerido": calcular_precio_lazy(p_act, max_hist=max_hist, muestras=muestras),
            "Variacion_Bruta_%": round(var_b, 2),
            "Beneficio_Neto_Mnds": round(ganancia_neta),
            "Variacion_Neta_%": round(var_n, 2),
            "Accion": accion,
            "Enlace_Optimo": enlace_gg
        })

    print(f"⚡ Base Exclusiva FUT.GG procesada: {len(datos_procesados):,} cartas totales ({activas_cnt:,} activas | {extintas_cnt:,} extintas 0 mnds).")
    return datos_procesados

# ==========================================
# MÓDULO 1: CONTABILIDAD DE GESTIÓN + ROTACIÓN DE CAPITAL
# ==========================================
def emparejar_carta_mercado_bot(nombre_jugador, precio_pagado, datos_recientes, estrategia=""):
    """
    Empareja una carta de Mi_Cartera con su versión correcta en FUT.GG:
    - Excluye cartas extintas (Precio_Actual <= 0).
    - Prioriza coincidencia exacta del nombre base y carta Normal/Oro salvo que el usuario indique TOTW/Promo.
    - Bloquea cruces absurdos (ej. Oro de 15k contra Promo/Icono de 800k).
    """
    if not datos_recientes or not nombre_jugador:
        return None
    raw_txt = str(nombre_jugador).strip()
    nom_base_busq = sin_tildes(raw_txt.split(" (")[0]).lower().strip()
    if not nom_base_busq:
        return None
    media_busq = extraer_media_exacta(raw_txt)
    cat_busq = categoria_version_carta(raw_txt)
    if cat_busq == "Normal/Oro" and "TOTW" in str(estrategia or "").upper():
        cat_busq = "TOTW/IF"
    pide_especial = (cat_busq != "Normal/Oro") or any(k in sin_tildes(raw_txt).upper() for k in ("TOTW", "IF", "PROMO", "ICON", "HERO", "EVO", "SPECIAL"))

    activos_mkt = [j for j in datos_recientes if int(float(j.get("Precio_Actual", 0) or 0)) > 0]
    if not activos_mkt:
        return None

    # Nivel 1: Nombre base exacto; Nivel 2: Palabra completa; Nivel 3: Subcadena (solo si >= 4 letras)
    tier1, tier2, tier3 = [], [], []
    pat_word = re.compile(r'\b' + re.escape(nom_base_busq) + r'\b')
    for j in activos_mkt:
        j_base = sin_tildes(str(j.get("Jugador", "")).split(" (")[0]).lower().strip()
        if j_base == nom_base_busq:
            tier1.append(j)
        elif pat_word.search(j_base):
            tier2.append(j)
        elif len(nom_base_busq) >= 4 and nom_base_busq in j_base:
            tier3.append(j)

    cands = tier1 or tier2 or tier3
    if not cands:
        return None

    if media_busq:
        cands_med = [j for j in cands if extraer_media_exacta(j.get("Jugador", "")) == media_busq]
        if cands_med:
            cands = cands_med

    if pide_especial:
        cands_cat = [j for j in cands if categoria_version_carta(j.get("Jugador", "")) == cat_busq]
        if cands_cat:
            cands = cands_cat
    else:
        cands_base = [
            j for j in cands
            if categoria_version_carta(j.get("Jugador", "")) == "Normal/Oro"
            or es_carta_base_url_gg(j.get("Enlace_Optimo", j.get("Enlace_Futbin", "")))
        ]
        if cands_base:
            cands = cands_base

    p_pag = float(precio_pagado or 0)
    mejor = min(cands, key=lambda j: abs(int(float(j.get("Precio_Actual", 0) or 0)) - p_pag)) if p_pag > 0 else cands[0]
    p_mejor = int(float(mejor.get("Precio_Actual", 0) or 0))

    # Escudo anti-cruce falso: si no se pidió Promo/TOTW y la única carta encontrada es especial con >4x o <0.25x del costo
    if not pide_especial and p_pag >= 1000 and categoria_version_carta(mejor.get("Jugador", "")) != "Normal/Oro":
        if p_mejor > p_pag * 4.0 or p_mejor < p_pag * 0.25:
            return None
    return mejor

def clasificar_estrategia_automatica(nombre_jugador, precio_pagado, datos_recientes):
    match = emparejar_carta_mercado_bot(nombre_jugador, precio_pagado, datos_recientes)

    if match:
        nom_completo = str(match.get("Jugador", ""))
        media_m = re.search(r'Media\s*(\d{2})', nom_completo)
        media = int(media_m.group(1)) if media_m else 0

        if any(k in nom_completo.upper() for k in ["TOTW", "IN-FORM", "INFORM", " - IF)"]):
            return "TOTW / IF"
        if media in REFERENCIA_FODDER and precio_pagado <= (REFERENCIA_FODDER[media]["compra"] * 1.18):
            return "Fodder SBC"

    if precio_pagado <= TOPE_PRECIO_BASE_EVO:
        return "Evolución / Hype"
    return "Flipping Meta"

def precio_mercado_seguro_carta(match, fallback_precio=0):
    """Devuelve el precio de liquidación vigente en FUT.GG (o el fallback si no hay cotización)."""
    if not match:
        return int(fallback_precio)
    p_act = int(float(match.get("Precio_Actual", 0) or 0))
    return p_act if p_act > 0 else int(fallback_precio)

def generar_estado_resultados_contable(df_cartera, datos_recientes):
    resumen_estrategias = []
    estrategias_base = ["Flipping Meta", "Fodder SBC", "TOTW / IF", "Evolución / Hype"]

    if df_cartera.empty:
        txt_vacio = (
            "📊 *ESTADO DE RESULTADOS (COSTEO VARIABLE)*\n━━━━━━━━━━━━━━━━━━\n"
            "Aún no tenés operaciones registradas en `Mi_Cartera`.\n"
            "Usá `Compra: Jugador, Precio` y `Venta: Jugador, Precio`."
        )
        return txt_vacio, pd.DataFrame(), pd.DataFrame()

    df_c = df_cartera.copy()
    if "Estrategia" not in df_c.columns:
        df_c["Estrategia"] = ""
    if "Cantidad" not in df_c.columns:
        df_c["Cantidad"] = 1

    df_c["Estrategia"] = df_c["Estrategia"].fillna("").astype(object)
    df_c["Cantidad"] = pd.to_numeric(df_c["Cantidad"], errors="coerce").fillna(1).clip(lower=1).astype(int)
    df_c["Precio_Pagado"] = pd.to_numeric(df_c["Precio_Pagado"], errors="coerce").fillna(0)
    df_c["Precio_Venta"] = pd.to_numeric(df_c["Precio_Venta"], errors="coerce").fillna(0)

    estrategias_calculadas = []
    for _, r in df_c.iterrows():
        est_actual = str(r.get("Estrategia", "")).strip()
        if not est_actual or est_actual.lower() == "nan":
            est_nueva = clasificar_estrategia_automatica(r.get("Jugador_Exacto", ""), float(r.get("Precio_Pagado", 0)), datos_recientes)
            estrategias_calculadas.append(str(est_nueva))
        else:
            estrategias_calculadas.append(est_actual)
    df_c["Estrategia"] = pd.Series(estrategias_calculadas, index=df_c.index, dtype="object")

    vendidos = df_c[df_c["Estado"] == "Vendido"].copy()
    activos = df_c[df_c["Estado"] == "Activo"].copy()

    ventas_brutas_tot = int((vendidos["Precio_Venta"] * vendidos["Cantidad"]).sum()) if not vendidos.empty else 0
    vendidos_con_precio = vendidos[vendidos["Precio_Venta"] > 0] if not vendidos.empty else pd.DataFrame()
    costo_adq_tot = int((vendidos_con_precio["Precio_Pagado"] * vendidos_con_precio["Cantidad"]).sum()) if not vendidos_con_precio.empty else 0
    ea_tax_tot = int(round(ventas_brutas_tot * 0.05))
    ingreso_neto_tot = ventas_brutas_tot - ea_tax_tot
    contrib_marginal_tot = ingreso_neto_tot - costo_adq_tot
    margen_sobre_ventas = (contrib_marginal_tot / ventas_brutas_tot * 100) if ventas_brutas_tot > 0 else 0.0
    roi_sobre_costo = (contrib_marginal_tot / costo_adq_tot * 100) if costo_adq_tot > 0 else 0.0

    capital_inmovilizado = int((activos["Precio_Pagado"] * activos["Cantidad"]).sum()) if not activos.empty else 0
    vnr_total_activo = 0
    cartas_estancadas = 0
    cartas_stoploss = 0
    suma_horas_activas = 0.0

    for _, r_act in activos.iterrows():
        j_nom = str(r_act["Jugador_Exacto"]).strip()
        p_pag = float(r_act["Precio_Pagado"])
        cant_act = max(1, int(r_act.get("Cantidad", 1)))
        hrs = calcular_horas_inmovilizacion(r_act.get("Fecha_Compra", ""))
        suma_horas_activas += hrs
        if hrs >= HORAS_TOPE_INMOVILIZACION:
            cartas_estancadas += 1

        match = emparejar_carta_mercado_bot(j_nom, p_pag, datos_recientes, estrategia=r_act.get("Estrategia", ""))
        p_ref = precio_mercado_seguro_carta(match, fallback_precio=p_pag)
        vnr_lote = int(round(p_ref * cant_act * 0.95))
        costo_lote = p_pag * cant_act

        roi_latente = ((vnr_lote - costo_lote) / costo_lote * 100.0) if costo_lote > 0 else 0.0
        if roi_latente <= STOP_LOSS_PCT:
            cartas_stoploss += 1
        vnr_total_activo += vnr_lote

    prom_dias_stock = round((suma_horas_activas / len(activos)) / 24.0, 1) if not activos.empty else 0.0
    resultado_tenencia_no_realizado = vnr_total_activo - capital_inmovilizado
    liquidez_disponible = max(0, 200000 - capital_inmovilizado)

    todas_est = sorted(list(set(estrategias_base + [str(x) for x in df_c["Estrategia"].unique() if str(x).strip()])))
    for est in todas_est:
        if not est:
            continue
        v_est = vendidos_con_precio[vendidos_con_precio["Estrategia"] == est] if not vendidos_con_precio.empty else pd.DataFrame()
        a_est = activos[activos["Estrategia"] == est]
        if v_est.empty and a_est.empty:
            continue

        vb = int((v_est["Precio_Venta"] * v_est["Cantidad"]).sum()) if not v_est.empty else 0
        ca = int((v_est["Precio_Pagado"] * v_est["Cantidad"]).sum()) if not v_est.empty else 0
        tax = int(round(vb * 0.05))
        cm = (vb - tax) - ca
        roi_e = round((cm / ca * 100), 1) if ca > 0 else 0.0
        aciertos = len(v_est[(v_est["Precio_Venta"] * 0.95 - v_est["Precio_Pagado"]) > 0]) if not v_est.empty else 0
        tasa_e = round((aciertos / len(v_est) * 100), 1) if len(v_est) > 0 else 0.0
        cap_act_e = int((a_est["Precio_Pagado"] * a_est["Cantidad"]).sum()) if not a_est.empty else 0

        resumen_estrategias.append({
            "Estrategia": est,
            "Trades_Cerrados": len(v_est),
            "Ventas_Brutas": vb,
            "Costo_Adquisicion": ca,
            "Costo_Variable_EA_Tax_5%": tax,
            "Contribucion_Marginal_Neta": cm,
            "ROI_Real_%": roi_e,
            "Efectividad_%": tasa_e,
            "Cartas_Activas": int(a_est["Cantidad"].sum()) if not a_est.empty else 0,
            "Capital_Activo": cap_act_e
        })

    df_estrategias = pd.DataFrame(resumen_estrategias)

    df_pnl = pd.DataFrame([
        {"Rubro_Contable": "(+) Ingresos Brutos por Ventas", "Monto_Monedas": ventas_brutas_tot, "Incidencia_%": 100.0 if ventas_brutas_tot > 0 else 0.0},
        {"Rubro_Contable": "(-) Costo Variable Comercial (EA Tax 5%)", "Monto_Monedas": -ea_tax_tot, "Incidencia_%": -5.0 if ventas_brutas_tot > 0 else 0.0},
        {"Rubro_Contable": "(=) Ingreso Neto de Realización", "Monto_Monedas": ingreso_neto_tot, "Incidencia_%": 95.0 if ventas_brutas_tot > 0 else 0.0},
        {"Rubro_Contable": "(-) Costo de Adquisición de Cartas Vendidas (CMV)", "Monto_Monedas": -costo_adq_tot, "Incidencia_%": round((-costo_adq_tot / ventas_brutas_tot * 100), 1) if ventas_brutas_tot > 0 else 0.0},
        {"Rubro_Contable": "(=) CONTRIBUCIÓN MARGINAL NETA (GANANCIA REALIZADA)", "Monto_Monedas": contrib_marginal_tot, "Incidencia_%": round(margen_sobre_ventas, 1)},
        {"Rubro_Contable": "📊 Inventario Activo (Costo Histórico)", "Monto_Monedas": capital_inmovilizado, "Incidencia_%": 0.0},
        {"Rubro_Contable": "📈 Inventario Activo a VNR FUT.GG (Neto 5% Tax)", "Monto_Monedas": vnr_total_activo, "Incidencia_%": 0.0},
        {"Rubro_Contable": "⚖️ Resultado por Tenencia (No Realizado)", "Monto_Monedas": resultado_tenencia_no_realizado, "Incidencia_%": 0.0},
        {"Rubro_Contable": "⏱️ Antigüedad Promedio del Stock Activo (Días)", "Monto_Monedas": prom_dias_stock, "Incidencia_%": float(cartas_estancadas)},
        {"Rubro_Contable": "💵 Liquidez Disponible (Caja Operativa)", "Monto_Monedas": liquidez_disponible, "Incidencia_%": 0.0}
    ])

    txt_est_tg = ""
    for item_e in resumen_estrategias:
        txt_est_tg += (
            f"• *{item_e['Estrategia']}*: `{item_e['Contribucion_Marginal_Neta']:+,} mnds` "
            f"(ROI: `{item_e['ROI_Real_%']:+.1f}%` | Activo: `{item_e['Capital_Activo']:,}`)\n"
        )
    if not txt_est_tg:
        txt_est_tg = "• Sin desglose por unidad de negocio aún.\n"

    reporte_pnl_tg = (
        f"📊 *ESTADO DE RESULTADOS — COSTEO VARIABLE (PC)*\n━━━━━━━━━━━━━━━━━━\n"
        f"🔹 *(+) Ventas Brutas:* `{ventas_brutas_tot:,} mnds`\n"
        f"🔸 *(-) Costo Variable (EA Tax 5%):* `-{ea_tax_tot:,} mnds`\n"
        f"🔹 *(=) Ingreso Neto:* `{ingreso_neto_tot:,} mnds`\n"
        f"🔸 *(-) Costo de Adquisición (CMV):* `-{costo_adq_tot:,} mnds`\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"💰 *CONTRIBUCIÓN MARGINAL NETA:* `{contrib_marginal_tot:+,} mnds`\n"
        f"📈 *ROI s/ Costo:* `{roi_sobre_costo:+.1f}%` | *Margen Neto:* `{margen_sobre_ventas:+.1f}%`\n\n"
        f"📦 *ROTACIÓN DE CAPITAL & STOCK A VNR:*\n"
        f"• Capital Inmovilizado: `{capital_inmovilizado:,} mnds` ({len(activos)} cartas)\n"
        f"• Valor Neto Realización (VNR): `{vnr_total_activo:,} mnds` (Tenencia: `{resultado_tenencia_no_realizado:+,}`)\n"
        f"• Antigüedad Promedio Stock: `{prom_dias_stock} días` (`{cartas_estancadas}` estancadas >72h | `{cartas_stoploss}` en Stop-Loss)\n\n"
        f"🏷️ *RENTABILIDAD POR UNIDAD DE NEGOCIO:*\n"
        f"{txt_est_tg}"
    )

    return reporte_pnl_tg, df_pnl, df_estrategias

# ==========================================
# MÓDULO 2: ORÁCULO DE CONTENIDO (15:00 ARG)
# ==========================================
def escanear_oraculo_contenido(page, datos_finales, ocultar=False):
    print("\n🔮 Ejecutando Oráculo de Contenido (Base Exclusiva FUT.GG + Agenda 15:00 hs ARG)...")
    tendencias_web = []

    cerrar_al_final = False
    if page is None:
        page = crear_navegador_optimizado(ocultar=ocultar)
        cerrar_al_final = True

    try:
        page.get("https://www.fut.gg/players/?sort=popular")
        if page.ele('xpath://a[contains(@href, "/players/")]', timeout=3):
            page.wait(0.35)
            _detener_carga_segura(page)
            script_pop = """
            let pop = [];
            let vistos = new Set();
            let enlaces = document.querySelectorAll('a[href*="/players/"]');
            for (let a of enlaces) {
                let href = (a.getAttribute('href') || '').split('?')[0];
                let m = href.match(/\\/players\\/\\d+-([a-zA-Z0-9\\-]+)/);
                if (!m) continue;
                let nom = m[1].replace(/-/g, ' ');
                if (!vistos.has(nom)) {
                    vistos.add(nom);
                    pop.push(nom);
                }
                if (pop.length >= 10) break;
            }
            return pop;
            """
            pop_extraidos = page.run_js(script_pop) or []
            for p_nom in pop_extraidos[:8]:
                tendencias_web.append(p_nom.title())
    except Exception:
        pass

    if cerrar_al_final and page is not None:
        try:
            page.quit()
        except Exception:
            pass

    subidas_fuertes = []
    fodder_barato = []
    datos_activos_ora = [j for j in (datos_finales or []) if int(j.get("Precio_Actual", 0) or 0) > 0]
    if datos_activos_ora:
        orden_subida = sorted(datos_activos_ora, key=lambda x: float(x.get("Variacion_Bruta_%", 0)), reverse=True)
        for j in orden_subida[:6]:
            if float(j.get("Variacion_Bruta_%", 0)) >= 8.0:
                subidas_fuertes.append(f"{j['Jugador']} ({j['Precio_Actual']:,} mnds, +{j['Variacion_Bruta_%']}%)")

        for med, lim in sorted(REFERENCIA_FODDER.items()):
            piso_logico = PISOS_LOGICOS_FODDER.get(med, PISOS_MINIMOS_REALISTAS_MEDIA.get(med, 200))
            cands = [
                x for x in datos_activos_ora
                if extraer_media_exacta(x.get("Jugador", "")) == str(med)
                and es_carta_oro_normal_fodder(x)
                and int(x.get("Precio_Actual", 0) or 0) >= piso_logico
                and es_multiplo_escalon_ea(int(x.get("Precio_Actual", 0) or 0), PRESUPUESTO_MAXIMO)
            ]
            if len(cands) < 3:
                piso_respaldo = PISOS_MINIMOS_REALISTAS_MEDIA.get(med, 200)
                cands = [
                    x for x in datos_activos_ora
                    if extraer_media_exacta(x.get("Jugador", "")) == str(med)
                    and es_carta_oro_normal_fodder(x)
                    and int(x.get("Precio_Actual", 0) or 0) >= piso_respaldo
                    and es_multiplo_escalon_ea(int(x.get("Precio_Actual", 0) or 0), PRESUPUESTO_MAXIMO)
                ]
            if cands:
                cands_ord = sorted(cands, key=lambda x: int(x["Precio_Actual"]))
                top5_p = [int(c["Precio_Actual"]) for c in cands_ord[:5]]
                mid = len(top5_p) // 2
                med_raw = top5_p[mid] if len(top5_p) % 2 == 1 else (top5_p[mid - 1] + top5_p[mid]) / 2.0
                p_mediana = redondear_escalon_ea_cercano(med_raw)
                top3_noms = ", ".join(c["Jugador"].split(" (")[0].strip() for c in cands_ord[:3])
                fodder_barato.append(f"Media {med}: {p_mediana:,} mnds (Top 3: {top3_noms})")

    dias_semana = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
    ahora = ahora_arg()
    dia_hoy = dias_semana[ahora.weekday()]
    hora_str = ahora.strftime("%H:%M")

    agenda_ea = {
        "Lunes": "Player Picks de Mejora (80+/81+) y SBCs de Héroe/Icono Base. Sube el oro común/raro bajo y medias 84-86.",
        "Martes": "Marquesinas de Champions (UEFA) y SBC de campaña. Alta demanda de cartas de clubes UCL y medias 83-85.",
        "Miércoles": "Lanzamiento de nuevo TOTW (15:00 hs ARG). Los IFs de la semana anterior salen de sobres (Out of Packs) y suben.",
        "Jueves": "Recompensas de Division Rivals + Marquesinas tradicionales. Inyección de monedas en PC: suben cartas Meta.",
        "Viernes": "NUEVO EVENTO / PROMO (15:00 hs ARG). Pánico comprador entre 13:30 y 14:55 hs; explosión de Evoluciones de fin de semana.",
        "Sábado": "SBC de Casino / Icono o Héroe asegurado + Evolución Meta de fin de semana. Vuelan medias 86, 87, 88 y TOTW.",
        "Domingo": "Sell-off de FUT Champions (noche) y Mini-Release de Promo. Piso ideal para comprar TOTW y Fodder en pánico."
    }
    contexto_dia = agenda_ea.get(dia_hoy, "Contenido diario de SBCs y Evoluciones a las 15:00 hs ARG.")

    prompt_oraculo = f"""
    Actuá como el Oráculo de Contenido y Filtraciones (Leaks) de EA Sports FC 27 para el MERCADO DE PC (Base Exclusiva FUT.GG de {len(datos_activos_ora):,} cartas con precio activo).
    Hoy es {dia_hoy}, hora actual en Argentina: {hora_str} hs (El contenido de EA sale a las 15:00 hs ARG).
    Pauta histórica del día ({dia_hoy}): {contexto_dia}
    Cartas más buscadas hoy (Hype/Leaks de Evoluciones): {', '.join(tendencias_web) if tendencias_web else 'Flujo estándar'}
    Picos de demanda detectados en vivo en PC: {', '.join(subidas_fuertes) if subidas_fuertes else 'Sin picos abruptos'}
    Precios piso actuales de Fodder (FUT.GG): {', '.join(fodder_barato)}

    Redactá un REPORTE DEL ORÁCULO DE CONTENIDO breve, directo y accionable (sin usar tablas '|'):
    1. 🔮 RADAR DE LAS 15:00 HS ARG ({dia_hoy}): Qué contenido/SBC se espera hoy y qué requisitos suele pedir EA.
    2. 🛒 LAS 3 COMPRAS DICTADAS POR EL ORÁCULO: Indicá exactamente qué 3 cartas o medias de la lista de Fodder conviene comprar AHORA MISMO antes de que salgan los SBCs.
    3. 🧬 ALERTA DE HYPE / EVOLUCIONES: Qué hacer con las cartas en tendencia ({', '.join(tendencias_web[:4]) if tendencias_web else 'cartas meta de bajo presupuesto'}).
    """

    dictamen_oraculo, _ = llamar_gemini_turbo(prompt_oraculo)
    if not dictamen_oraculo:
        dictamen_oraculo = (
            f"• *Agenda {dia_hoy} (15:00 hs ARG):* {contexto_dia}\n"
            f"• *Fodder más barato en FUT.GG:* {', '.join(fodder_barato[:4])}\n"
            f"• *Recomendación:* Acumular medias en piso e IFs por debajo de 14k antes de las 14:45 hs."
        )

    mensaje_oraculo = (
        f"🔮 *ORÁCULO DE CONTENIDO & LEAKS FC27 (FUT.GG)*\n"
        f"🕒 `{dia_hoy} {hora_str} hs (ARG)` | 🎯 *Drop EA: 15:00 hs*\n━━━━━━━━━━━━━━━━━━\n"
        f"{dictamen_oraculo.replace('**', '*')}\n"
    )
    return mensaje_oraculo

def calcular_termometro_mercado(datos_jugadores):
    datos_activos = [j for j in (datos_jugadores or []) if int(j.get("Precio_Actual", 0) or 0) > 0]
    if not datos_activos:
        return "🌡️ *TERMÓMETRO:* Sin datos suficientes\n\n"

    variaciones = []
    minimos_hoy = 0
    flipping_hoy = 0
    for j in datos_activos:
        v = float(j.get("Variacion_Bruta_%", 0))
        if -60.0 <= v <= 100.0 and v != 0:
            variaciones.append(v)
        if "💎" in str(j.get("Estado_Historico", "")):
            minimos_hoy += 1
        if "⚡" in str(j.get("Senal_Trading", "")):
            flipping_hoy += 1

    total_padron = len(datos_activos)
    extintas_n = len(datos_jugadores or []) - total_padron
    if not variaciones:
        return f"🌡️ *TERMÓMETRO FUT.GG ({total_padron:,} activas | {extintas_n:,} extintas):* `⚖️ ESTABLE (0.0%)`\n_Recién inicializando base comparativa._\n\n"

    prom = sum(variaciones) / len(variaciones)
    bajando = sum(1 for v in variaciones if v <= -3.0)
    subiendo = sum(1 for v in variaciones if v >= 3.0)

    if prom <= -2.5 or bajando > (subiendo * 1.6):
        estado = f"🩸 PÁNICO / CRASH ({prom:+.1f}%)"
        consejo = "🟢 _Momento ideal para comprar gangas y llenar el club._"
    elif prom >= 2.5 or subiendo > (max(1, bajando) * 1.6):
        estado = f"🔥 MERCADO INFLADO / EUFORIA ({prom:+.1f}%)"
        consejo = "🔴 _Momento de vender y asegurar ganancias en monedas._"
    else:
        estado = f"⚖️ MERCADO ESTABLE ({prom:+.1f}%)"
        consejo = "⚪ _Flujo normal. Operar Flipping Rápido, Lazy Listing y Fodder en piso._"

    return (
        f"🌡️ *TERMÓMETRO DEL MERCADO FUT.GG ({total_padron:,} Activas | {extintas_n:,} Extintas)*\n━━━━━━━━━━━━━━━━━━\n"
        f"📊 Estado: *{estado}*\n"
        f"📉 Caída: `{bajando}` | 📈 Subida: `{subiendo}` | 💎 Suelo: `{minimos_hoy}` | ⚡ Flipping: `{flipping_hoy}`\n"
        f"💡 {consejo}\n\n"
    )

def es_carta_oro_normal_fodder(registro):
    """Devuelve True solo para cartas Oro/Normal base (excluye TOTW/IF/Promo/Especial/Icono/Héroe)."""
    nom = str(registro.get("Jugador", "") or "")
    cat = str(registro.get("Categoria_Carta", "") or "").strip()
    enl = str(registro.get("Enlace_Optimo", registro.get("Enlace_Futbin", "")) or "")
    if categoria_version_carta(nom) != "Normal/Oro":
        return False
    if cat and sin_tildes(cat).lower() not in ("normal/oro", "normal", "oro", "gold"):
        return False
    m_url = re.search(r'/players/(\d+)-[^/]+/27-(\d+)(?:/|$)', enl)
    if m_url and m_url.group(1) != m_url.group(2):
        return False
    return True

def analizar_fodder(datos_jugadores):
    if not datos_jugadores:
        return "Sin datos de mercado para calcular Fodder.\n", pd.DataFrame(columns=COLUMNAS_RADAR_FODDER)
    filas_fodder = []
    texto_fodder = "🧱 *RADAR DE MEDIAS SBC (Base Exclusiva FUT.GG · Mediana Top 5 Oro)*\n━━━━━━━━━━━━━━━━━━\n"
    for media_obj, limites in sorted(REFERENCIA_FODDER.items()):
        piso_logico = PISOS_LOGICOS_FODDER.get(media_obj, PISOS_MINIMOS_REALISTAS_MEDIA.get(media_obj, 200))
        candidatos = [
            j for j in datos_jugadores
            if extraer_media_exacta(j.get("Jugador", "")) == str(media_obj)
            and es_carta_oro_normal_fodder(j)
            and int(j.get("Precio_Actual", 0) or 0) >= piso_logico
            and es_multiplo_escalon_ea(int(j.get("Precio_Actual", 0) or 0), PRESUPUESTO_MAXIMO)
        ]
        # Respaldo controlado solo si el mercado completo bajó temporalmente del piso lógico
        if len(candidatos) < 3:
            piso_respaldo = PISOS_MINIMOS_REALISTAS_MEDIA.get(media_obj, 200)
            candidatos_resp = [
                j for j in datos_jugadores
                if extraer_media_exacta(j.get("Jugador", "")) == str(media_obj)
                and es_carta_oro_normal_fodder(j)
                and int(j.get("Precio_Actual", 0) or 0) >= piso_respaldo
                and es_multiplo_escalon_ea(int(j.get("Precio_Actual", 0) or 0), PRESUPUESTO_MAXIMO)
            ]
            if len(candidatos_resp) > len(candidatos):
                candidatos = candidatos_resp

        if candidatos:
            cands_ord = sorted(candidatos, key=lambda x: int(x["Precio_Actual"]))
            top5 = cands_ord[:5]
            precios_top5 = [int(c["Precio_Actual"]) for c in top5]
            mid = len(precios_top5) // 2
            mediana_raw = precios_top5[mid] if len(precios_top5) % 2 == 1 else (precios_top5[mid - 1] + precios_top5[mid]) / 2.0
            precio_mediana = redondear_escalon_ea_cercano(mediana_raw)

            top3 = cands_ord[:3]
            jugs_ref_txt = ", ".join(
                f"{c['Jugador'].split(' (')[0].strip()} ({int(c['Precio_Actual']):,})"
                for c in top3
            )
            mas_barato = cands_ord[0]
            enlace_f = mas_barato.get("Enlace_Optimo", mas_barato.get("Enlace_Futbin", ""))

            if precio_mediana <= limites["compra"]:
                estado = "✅ COMPRAR"
            elif precio_mediana >= limites["venta"]:
                estado = "🚨 VENDER"
            else:
                estado = "⏳ ESPERAR"

            texto_fodder += (
                f"🔹 *Media {media_obj}:* `{precio_mediana:,} mnds` ({estado})\n"
                f"   └ 🎯 Piso: `{limites['compra']:,}` | Techo: `{limites['venta']:,}`\n"
                f"   └ 🛒 Top 3 Oro: [{jugs_ref_txt}]({enlace_f})\n\n"
            )
            filas_fodder.append({
                "Media": media_obj,
                "Precio_Mas_Barato": precio_mediana,
                "Jugadores_Referencia": jugs_ref_txt,
                "Piso_Compra": limites["compra"],
                "Techo_Venta": limites["venta"],
                "Senal": estado,
                "Enlace_Optimo": enlace_f
            })
        else:
            texto_fodder += f"🔹 *Media {media_obj}:* Sin muestra válida de cartas Oro en este escaneo.\n\n"
    return texto_fodder, pd.DataFrame(filas_fodder, columns=COLUMNAS_RADAR_FODDER)

def es_carta_base_url_gg(enlace):
    """En FUT.GG una carta base (Oro/Plata/Bronce) tiene el mismo ID en el slug y en '/27-{id}/'; los TOTW siempre tienen ID versionado distinto."""
    m = re.search(r'/players/(\d+)-[^/]+/27-(\d+)(?:/|$)', str(enlace or ""))
    if m and m.group(1) == m.group(2):
        return True
    return False

def es_etiqueta_totw_estricta(nombre_full, enlace=""):
    """Exige etiqueta explícita TOTW/Team of the Week/In-Form/- IF) y descarta explícitamente Normal/Gold/Rare/Common/Hero/Icon/POTM/TOTY/TOTS/SBC/Objective."""
    if not nombre_full:
        return False
    if es_carta_base_url_gg(enlace):
        return False
    nom_up = sin_tildes(str(nombre_full)).upper()
    terminos_excluidos = ("NORMAL", "GOLD", "RARE", "COMMON", "HERO", "ICON", "POTM", "TOTY", "TOTS", "SBC", "OBJECTIVE", "PROMO")
    if re.search(r'\b(?:' + "|".join(terminos_excluidos) + r')\b', nom_up):
        return False
    tiene_etiqueta_totw = (
        ("TOTW" in nom_up)
        or ("TEAM OF THE WEEK" in nom_up)
        or ("IN-FORM" in nom_up)
        or ("- IF)" in nom_up)
        or bool(re.search(r'(?:-\s*IF\b|\(IF\s+\d{2}\))', nom_up))
    )
    return tiene_etiqueta_totw

def analizar_totw_piso(datos_jugadores):
    if not datos_jugadores:
        return "", pd.DataFrame(columns=COLUMNAS_RADAR_TOTW)
    candidatos_totw = []
    for j in datos_jugadores:
        nombre_full = str(j.get("Jugador", ""))
        precio = int(j.get("Precio_Actual", 0) or 0)
        enlace_t = j.get("Enlace_Optimo", j.get("Enlace_Futbin", ""))
        media_str = extraer_media_exacta(nombre_full)
        media = int(media_str) if media_str else 0
        es_totw = es_etiqueta_totw_estricta(nombre_full, enlace=enlace_t)
        if es_totw and 9500 <= precio <= TOPE_TOTW_DESCARTE and media >= 83:
            candidatos_totw.append({
                "Jugador": nombre_full.split(" (")[0] + f" (Media {media} - TOTW)",
                "Media": media,
                "Precio_Actual": precio,
                "Fuente": "FUT.GG",
                "Break_Even_5%": calcular_break_even(precio),
                "Precio_Lazy_1h": calcular_precio_lazy(
                    precio,
                    max_hist=int(j.get("Precio_Max_Hist", 0) or 0),
                    muestras=int(j.get("Muestras_Hist", 0) or 0)
                ),
                "Riesgo": "🟢 Nulo (Cerca de descarte)" if precio <= 12500 else "🟡 Bajo (Piso SBC)",
                "Enlace_Optimo": enlace_t
            })
    df_totw = pd.DataFrame(candidatos_totw, columns=COLUMNAS_RADAR_TOTW)
    if df_totw.empty:
        return "🖤 *RADAR TOTW EN PISO (FUT.GG)*\n━━━━━━━━━━━━━━━━━━\nSin cartas TOTW de media 83+ en piso (9,500–16,500 mnds) en este corte.\n\n", df_totw
    df_totw = df_totw.sort_values(by=["Precio_Actual", "Media"], ascending=[True, False]).reset_index(drop=True)
    txt_totw = "🖤 *RADAR TOTW EN PISO (FUT.GG)*\n━━━━━━━━━━━━━━━━━━\n"
    for _, row in df_totw.head(5).iterrows():
        txt_totw += (
            f"👤 [*{row['Jugador']}*]({row['Enlace_Optimo']}) — `{row['Precio_Actual']:,} mnds`\n"
            f"   └ ⚖️ Empate: `{row['Break_Even_5%']:,}` | 🎯 Lazy: `{row['Precio_Lazy_1h']:,}` | 🛡️ {row['Riesgo']}\n\n"
        )
    return txt_totw, df_totw

def armar_texto_cartera(df_cartera, datos_finales):
    if df_cartera.empty or df_cartera[df_cartera['Estado'] == 'Activo'].empty:
        return "💼 *MI CARTERA ACTIVA*\n━━━━━━━━━━━━━━━━━━\nNo tenés cartas activas cargadas. Usá `Compra: Nombre, Precio`.\n\n"

    alertas_cartera_txt = "💼 *MI CARTERA: ROTACIÓN, LAZY & STOP-LOSS*\n━━━━━━━━━━━━━━━━━━\n"
    for _, row in df_cartera[df_cartera['Estado'] == 'Activo'].iterrows():
        jug_comprado = str(row['Jugador_Exacto']).strip()
        precio_pagado = float(row['Precio_Pagado'])
        est_c = str(row.get('Estrategia', '')).strip()
        if not est_c or est_c.lower() == 'nan':
            est_c = clasificar_estrategia_automatica(jug_comprado, precio_pagado, datos_finales)

        empate = calcular_break_even(precio_pagado)
        stop_loss_p = calcular_stop_loss_sugerido(precio_pagado)
        horas_hold = calcular_horas_inmovilizacion(row.get('Fecha_Compra', ''))
        dias_hold = round(horas_hold / 24.0, 1)
        str_tiempo = f"{int(horas_hold)}h" if horas_hold < 48 else f"{dias_hold}d"

        match = emparejar_carta_mercado_bot(jug_comprado, precio_pagado, datos_finales, estrategia=est_c)
        if match:
            precio_hoy = precio_mercado_seguro_carta(match, fallback_precio=precio_pagado)
            lazy_hoy = calcular_precio_lazy(
                precio_hoy,
                precio_pagado,
                max_hist=int(match.get('Precio_Max_Hist', 0) or 0),
                muestras=int(match.get('Muestras_Hist', 0) or 0)
            )
            neto = int(round((precio_hoy * 0.95) - precio_pagado))
            rentabilidad = (neto / precio_pagado) * 100 if precio_pagado > 0 else 0.0
            roi_diario = round(rentabilidad / max(1.0, dias_hold), 1)
            nombre_corto = match['Jugador'].split(' (')[0]
            enlace_c = match.get('Enlace_Optimo', match.get('Enlace_Futbin', ''))
            cotiz_str = f"FUT.GG: `{precio_hoy:,.0f} mnds`"

            if rentabilidad <= STOP_LOSS_PCT:
                cabecera_accion = f"🛑 *STOP-LOSS ACTIVADO (CORTAR PÉRDIDA)* _({est_c})_"
                nota_accion = f"⚠️ Rompió soporte (`{rentabilidad:+.1f}%`). Vender en `{precio_hoy:,}` para rescatar liquidez."
            elif rentabilidad >= TAKE_PROFIT_2_PCT:
                cabecera_accion = f"🔥 *TAKE-PROFIT MÁXIMO (+18% SUPERADO)* _({est_c})_"
                nota_accion = f"✨ Ganancia Limpia: `+{neto:,.0f} mnds` (`+{rentabilidad:.1f}%` | `{roi_diario:+.1f}%/día`) ✅"
            elif neto > 0:
                cabecera_accion = f"🚨 *VENDER / TAKE-PROFIT* _({est_c})_"
                nota_accion = f"✨ Ganancia Limpia: `+{neto:,.0f} mnds` (`+{rentabilidad:.1f}%` | `{roi_diario:+.1f}%/día`) ✅"
            elif horas_hold >= HORAS_TOPE_INMOVILIZACION:
                cabecera_accion = f"🔄 *ROTAR CAPITAL (ESTANCADA {str_tiempo})* _({est_c})_"
                nota_accion = f"⏱️ Costo de oportunidad alto. Listar en Empate (`{empate:,}`) o Lazy (`{lazy_hoy:,}`) para liberar monedas."
            else:
                cabecera_accion = f"⏳ *MANTENER / LISTAR LAZY ({str_tiempo})* _({est_c})_"
                nota_accion = f"⚖️ Tenencia: `{neto:,.0f} mnds` (`{rentabilidad:+.1f}%`) | 🛑 Stop-Loss: `{stop_loss_p:,}`"

            alertas_cartera_txt += (
                f"{cabecera_accion}\n"
                f"👤 [*{nombre_corto}*]({enlace_c}) — 📊 {cotiz_str}\n"
                f"💵 Costo: `{precio_pagado:,.0f}` | ⚖️ Empate: `{empate:,}` | 🎯 *Lazy 1h:* `{lazy_hoy:,}`\n"
                f"{nota_accion}\n\n"
            )
        else:
            lazy_est = calcular_precio_lazy(precio_pagado, precio_pagado)
            alertas_cartera_txt += (
                f"👀 *{row['Jugador_Exacto'].title()}* _({est_c} | {str_tiempo})_\n"
                f"   └ 💵 Costo: `{precio_pagado:,.0f}` | ⚖️ Empate: `{empate:,}` | 🎯 Lazy: `{lazy_est:,}` | 🛑 SL: `{stop_loss_p:,}`\n\n"
            )
    return alertas_cartera_txt

def analizar_jugador_individual(nombre_buscado, df_viejo):
    busq = sin_tildes(nombre_buscado).lower().strip()
    if df_viejo is None or df_viejo.empty:
        return "⚠️ Todavía no hay historial guardado para analizar jugadores."

    df_ord = df_viejo.copy()
    if 'Fecha' in df_ord.columns:
        df_ord['_dt'] = pd.to_datetime(df_ord['Fecha'], errors='coerce')
        df_ord = df_ord.sort_values(by='_dt', kind='mergesort').drop(columns=['_dt'])

    mask = df_ord['Jugador'].apply(lambda x: busq in sin_tildes(str(x)).lower())
    df_jug = df_ord[mask]

    if df_jug.empty:
        return f"⚠️ No encontré a `{nombre_buscado}` en el padrón FUT.GG."

    ult_registro = df_jug.iloc[-1]
    col_enl = 'Enlace_Optimo' if 'Enlace_Optimo' in df_ord.columns else 'Enlace_Futbin'
    enlace_principal = ult_registro.get('Enlace_Optimo', ult_registro.get('Enlace_Futbin', ''))
    df_carta = df_ord[df_ord[col_enl] == enlace_principal]

    nombre_oficial = ult_registro['Jugador']
    precio_hoy = int(float(ult_registro['Precio_Actual'] or 0))
    senal_hoy = str(ult_registro.get('Senal_Trading', '⚪ Rango Neutro'))

    precios_num = pd.to_numeric(df_carta['Precio_Actual'], errors='coerce').fillna(0)
    precios_pos = precios_num[precios_num > 0]
    p_min = int(precios_pos.min()) if not precios_pos.empty else 0
    p_max = int(precios_pos.max()) if not precios_pos.empty else 0
    p_prom = int(round(precios_pos.mean())) if not precios_pos.empty else 0
    muestras = len(precios_pos)

    if precio_hoy <= 0:
        return (
            f"🔍 *LUPA DE TRADING FUT.GG: {nombre_oficial}*\n━━━━━━━━━━━━━━━━━━\n"
            f"⛔ *Estado:* `CARTA EXTINTA / SIN PRECIO ACTIVO (0 mnds)`\n"
            f"📊 *Banda Histórica previa ({muestras} registros con precio):* Piso `{p_min:,}` | Prom `{p_prom:,}` | Techo `{p_max:,}`\n"
            f"🔗 [Abrir carta en FUT.GG]({enlace_principal})"
        )

    puja_10 = calcular_puja_maxima_segura(precio_hoy, 0.10)
    break_even = calcular_break_even(precio_hoy)
    lazy_sug = calcular_precio_lazy(precio_hoy, max_hist=p_max, muestras=muestras)
    stop_loss = calcular_stop_loss_sugerido(precio_hoy)

    prompt_lupa = f"""
    Actuá como Trader experto de EA Sports FC 27 en PC (Base Exclusiva FUT.GG).
    Analizá esta carta con datos reales de nuestra base:
    - Carta: {nombre_oficial} | Diagnóstico cuantitativo: {senal_hoy}
    - Precio Actual FUT.GG: {precio_hoy:,} monedas
    - Mínimo Histórico: {p_min:,} | Promedio: {p_prom:,} | Máximo: {p_max:,} ({muestras} escaneos)
    - Puja máxima sugerida (+10% ROI): {puja_10:,} | Venta Lazy Buyer (+12%): {lazy_sug:,} | Stop-Loss (-10%): {stop_loss:,}

    Dame un veredicto táctico en 4 líneas: ¿Es apta para Flipping Rápido / Lazy Listing hoy o hay riesgo de caída (cuchillo cayendo)?
    """
    veredicto_ia, _ = llamar_gemini_turbo(prompt_lupa)
    if not veredicto_ia:
        veredicto_ia = "Carta en zona operativa. Buscar entrada únicamente mediante puja por debajo de la Puja Máxima Sugerida y listar a precio Lazy."

    reporte_lupa = (
        f"🔍 *LUPA DE TRADING FUT.GG: {nombre_oficial}*\n━━━━━━━━━━━━━━━━━━\n"
        f"🏷️ *Diagnóstico:* `{senal_hoy}`\n"
        f"💰 *Precio Actual (FUT.GG):* `{precio_hoy:,} mnds`\n\n"
        f"📊 *BANDA HISTÓRICA ({muestras} registros):*\n"
        f"   • 💎 Piso Mínimo: `{p_min:,} mnds`\n"
        f"   • ⚖️ Promedio: `{p_prom:,} mnds`\n"
        f"   • 🔥 Techo Máximo: `{p_max:,} mnds`\n\n"
        f"🧮 *PARÁMETROS OPERATIVOS (5% EA Tax):*\n"
        f"   • 🔨 *Puja Máx. (+10% neto):* `{puja_10:,} mnds`\n"
        f"   • ⚖️ *Punto de Empate (Break-Even):* `{break_even:,} mnds`\n"
        f"   • 🎯 *Venta Lazy Buyer (Listar 1h):* `{lazy_sug:,} mnds`\n"
        f"   • 🛑 *Stop-Loss (-10% protección):* `{stop_loss:,} mnds`\n\n"
        f"🤖 *VEREDICTO IA:*\n{veredicto_ia.replace('**', '*')}\n\n"
        f"🔗 [Abrir carta en FUT.GG]({enlace_principal})"
    )
    return reporte_lupa

# ==========================================
# NAVEGADOR ULTRA-RÁPIDO Y ESCÁNER MASIVO FUT.GG (10,000 CARTAS)
# ==========================================
def crear_navegador_optimizado(ocultar=False):
    options = ChromiumOptions()
    options.set_argument('--window-size=1920,1080')
    options.set_argument('--disable-extensions')
    options.set_argument('--disable-blink-features=AutomationControlled')
    options.set_argument('--lang=en-US,en')
    options.no_imgs(False)
    try:
        options.auto_port()
    except Exception:
        pass

    en_nube = os.environ.get("GITHUB_ACTIONS") == "true" or sys.platform != "win32"
    if en_nube:
        for cand_bin in (
            os.environ.get("CHROME_PATH"),
            shutil.which("google-chrome"),
            shutil.which("google-chrome-stable"),
            shutil.which("chromium"),
            shutil.which("chromium-browser"),
        ):
            if cand_bin and os.path.exists(cand_bin):
                try:
                    options.set_browser_path(cand_bin)
                    break
                except Exception:
                    pass
        options.set_argument('--headless=new')
        options.set_argument('--no-sandbox')
        options.set_argument('--disable-dev-shm-usage')
        options.set_argument('--disable-gpu')
        options.set_argument('--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/133.0.0.0 Safari/537.36')
    elif ocultar:
        options.set_argument('--window-position=-32000,-32000')

    page = ChromiumPage(addr_or_opts=options)
    page.set.timeouts(page_load=20)
    try:
        page.run_cdp('Page.addScriptToEvaluateOnNewDocument', source="""
            Object.defineProperty(navigator, 'webdriver', {get: () => undefined});
            Object.defineProperty(navigator, 'languages', {get: () => ['en-US', 'en']});
            window.chrome = window.chrome || { runtime: {} };
        """)
    except Exception:
        pass
    return page

def _detener_carga_segura(page):
    try:
        page.stop_loading()
    except Exception:
        pass

def detectar_tipo_carta_gg(texto_card, clases_card="", texto_alts="", texto_badges="", href=""):
    """
    Detecta la rareza real de una carta en FUT.GG revisando img[alt], clases/badges de rareza
    y texto del contenedor individual (`box`). Nunca etiqueta una carta base (base_id == card_id)
    ni cartas Gold/Normal/Hero/Icon/Promo como TOTW.
    """
    if es_carta_base_url_gg(href):
        return "Normal"

    combinado = sin_tildes(f"{texto_alts} {texto_badges} {clases_card} {texto_card}").upper()
    exclusiones_no_totw = ("HERO", "ICON", "POTM", "TOTY", "TOTS", "SBC", "OBJECTIVE", "EVOLUTION")
    tiene_exclusion_promo = bool(re.search(r'\b(?:' + "|".join(exclusiones_no_totw) + r')\b', combinado))
    tiene_marca_base = bool(re.search(r'\b(?:RARE GOLD|COMMON GOLD|GOLD RARE|GOLD COMMON|COMMON SILVER|RARE SILVER|COMMON BRONZE|RARE BRONZE)\b', combinado))

    es_totw_real = (
        not tiene_exclusion_promo
        and not tiene_marca_base
        and any(k in combinado for k in ["TEAM OF THE WEEK", "TOTW", "IN-FORM", "RARITY-TOTW", "RARITY_TOTW", "RARITY-3", "RARITY_3"])
    )
    if es_totw_real:
        return "TOTW"
    if tiene_exclusion_promo or "EVO " in combinado or categoria_version_carta(combinado) == "Promo/Especial":
        return "Promo/Especial"
    return "Normal"

def extraer_media_futgg(texto_inner, texto_alts, valor_gg=0, min_media=65):
    """
    Detecta la valoración general (OVR) en FUT.GG leyendo PRIMERO la primera línea numérica
    independiente de 2 dígitos (o 'OVR POS', ej. '91 ST') dentro de box.innerText antes de revisar
    img[alt], evitando confundir estadísticas individuales (PAC/SHO/PAS/DRI/DEF/PHY) con la media.
    """
    pos_rx = r'(?:GK|CB|LB|RB|LWB|RWB|CDM|CM|CAM|LM|RM|LW|RW|CF|ST)'
    # 1. Primera línea numérica independiente de 2 dígitos o "OVR POS" en box.innerText
    for linea in str(texto_inner or "").splitlines():
        l_clean = linea.strip()
        if re.fullmatch(r'[6-9]\d', l_clean):
            val_m = int(l_clean)
            if min_media <= val_m <= 99 and val_m != valor_gg:
                return str(val_m)
        m_pos = re.match(rf'^([6-9]\d)\s+{pos_rx}\b', l_clean, flags=re.IGNORECASE)
        if m_pos:
            val_m = int(m_pos.group(1))
            if min_media <= val_m <= 99 and val_m != valor_gg:
                return str(val_m)

    # 2. Fallback controlado a img[alt]
    for cand_m in re.findall(r'\b([6-9]\d)\b', str(texto_alts or "")):
        val_m = int(cand_m)
        if min_media <= val_m <= 99 and val_m != valor_gg:
            return str(val_m)

    # 3. Último recurso: tokens limpios en texto_inner excluyendo etiquetas de stats
    inner_sin_stats = _limpiar_ruido_dom_precio(texto_inner)
    for cand_m in re.findall(r'\b([6-9]\d)\b', inner_sin_stats):
        val_m = int(cand_m)
        if min_media <= val_m <= 99 and val_m != valor_gg:
            return str(val_m)
    return "??"

def esperar_cartas_futgg(page, min_cartas=10, timeout_seg=12.0, estabilizar=True):
    """
    Espera explícitamente hasta `timeout_seg` segundos a que FUT.GG renderice al menos `min_cartas`
    enlaces reales de cartas individuales (con ID numérico, ej. '/players/231747-') o datos hidratados
    en __NEXT_DATA__, evitando el falso positivo del enlace genérico del menú '/players/'.
    """
    inicio = time.time()
    ultimo_diag = {
        "ok": False, "links_reales": 0, "tiene_next_data": False,
        "title": "", "url": "", "snippet": ""
    }
    js_check = """
    try {
        let ls = document.querySelectorAll('a[href*="/players/"]');
        let reales = new Set();
        for (let a of ls) {
            let h = (a.getAttribute('href') || '').split('?')[0].split('#')[0].replace(/\\/+$/, '');
            let m = h.match(/(\\/players\\/\\d+-[a-zA-Z0-9-]+(?:\\/\\d+-\\d+)?)/);
            if (m) reales.add(m[1]);
        }
        let nextEl = document.getElementById('__NEXT_DATA__');
        let tieneNext = Boolean(nextEl && nextEl.textContent && nextEl.textContent.length > 500 && /players|eaId|cardId/i.test(nextEl.textContent));
        let txt = (document.body ? (document.body.innerText || '') : '').replace(/\\s+/g, ' ').trim().slice(0, 220);
        return {
            links_reales: reales.size,
            tiene_next_data: tieneNext,
            title: document.title || '',
            url: location.href || '',
            snippet: txt
        };
    } catch (e) {
        return {links_reales: 0, tiene_next_data: false, title: '', url: '', snippet: String(e)};
    }
    """
    while (time.time() - inicio) < float(timeout_seg):
        try:
            d = page.run_js(js_check) or {}
            if isinstance(d, dict):
                ultimo_diag.update(d)
                if int(d.get("links_reales", 0)) >= min_cartas or (bool(d.get("tiene_next_data")) and int(d.get("links_reales", 0)) > 0):
                    ultimo_diag["ok"] = True
                    if estabilizar:
                        try:
                            page.run_js("window.scrollTo(0, Math.floor(document.body.scrollHeight * 0.4));")
                        except Exception:
                            pass
                        page.wait(random.uniform(1.2, 1.8))
                    return ultimo_diag
        except Exception:
            pass
        time.sleep(0.35)

    # Última comprobación con umbral mínimo >= 1 por si la última página tiene menos de 10 cartas
    if int(ultimo_diag.get("links_reales", 0)) >= 1:
        ultimo_diag["ok"] = True
        if estabilizar:
            page.wait(random.uniform(1.2, 1.8))
    return ultimo_diag

def fijar_plataforma_futgg(page, plataforma=PLATAFORMA_FUTGG):
    """
    Garantiza selección explícita de plataforma ('pc' o 'console') en FUT.GG mediante:
    1) Hook CDP en cada documento nuevo (cookies + localStorage de mercado/plataforma).
    2) Espera real de renderizado de cartas individuales (esperar_cartas_futgg) antes de interactuar.
    3) Selección en UI soportando <select>, inputs/radios, botones directos (texto/aria/title/img/svg)
       y menús desplegables de header/filtros (Console/PS/PlayStation/Xbox -> PC).
    """
    plat = "console" if str(plataforma or "").strip().lower() == "console" else "pc"
    plat_cookie = "ps" if plat == "console" else "pc"
    js_init = f"""
    try {{
        localStorage.setItem('platform', '{plat}');
        localStorage.setItem('futgg_platform', '{plat}');
        localStorage.setItem('gg_platform', '{plat}');
        localStorage.setItem('selectedPlatform', '{plat}');
        localStorage.setItem('market', '{plat}');
        localStorage.setItem('futgg_market', '{plat}');
        localStorage.setItem('futgg-market', '{plat}');
        localStorage.setItem('price_platform', '{plat}');
        localStorage.setItem('pricePlatform', '{plat}');
        localStorage.setItem('prices_platform', '{plat}');
        document.cookie = "platform={plat}; path=/; domain=.fut.gg; max-age=31536000; SameSite=Lax";
        document.cookie = "platform={plat}; path=/; max-age=31536000; SameSite=Lax";
        document.cookie = "market={plat}; path=/; domain=.fut.gg; max-age=31536000; SameSite=Lax";
        document.cookie = "market={plat}; path=/; max-age=31536000; SameSite=Lax";
        document.cookie = "futgg_platform={plat_cookie}; path=/; domain=.fut.gg; max-age=31536000; SameSite=Lax";
        document.cookie = "futgg_market={plat}; path=/; domain=.fut.gg; max-age=31536000; SameSite=Lax";
        document.cookie = "prices_platform={plat}; path=/; domain=.fut.gg; max-age=31536000; SameSite=Lax";
    }} catch(e) {{}}
    """
    try:
        page.run_cdp('Page.addScriptToEvaluateOnNewDocument', source=js_init)
    except Exception:
        pass

    try:
        page.get("https://www.fut.gg/players/")
        diag_init = esperar_cartas_futgg(page, min_cartas=10, timeout_seg=12.0, estabilizar=True)
        print(
            f"🧭 [FUT.GG Init] title='{diag_init.get('title', '')}' | url='{diag_init.get('url', '')}' "
            f"| links_reales={diag_init.get('links_reales', 0)} | __NEXT_DATA__={diag_init.get('tiene_next_data', False)}"
        )
        page.run_js(js_init)

        # Paso 1: intentar seleccionar PC/Console vía <select>, input/radio, botón directo o menú desplegable
        res_ui = page.run_js(f"""
        try {{
            let target = '{plat}';
            function esVisible(el) {{
                if (!el) return false;
                let st = getComputedStyle(el);
                return st.display !== 'none' && st.visibility !== 'hidden' && el.offsetWidth > 0 && el.offsetHeight > 0;
            }}
            function metaEl(el) {{
                let txt = (el.innerText || el.textContent || '').replace(/\\s+/g, ' ').trim();
                let aria = (el.getAttribute('aria-label') || '') + ' ' + (el.getAttribute('title') || '') + ' ' + (el.getAttribute('data-testid') || '') + ' ' + (el.getAttribute('data-platform') || '') + ' ' + (el.getAttribute('data-market') || '') + ' ' + (el.getAttribute('name') || '') + ' ' + (el.getAttribute('id') || '');
                let mediaTxt = '';
                try {{
                    for (let m of el.querySelectorAll('img, svg, svg title')) {{
                        mediaTxt += ' ' + (m.getAttribute ? ((m.getAttribute('alt') || '') + ' ' + (m.getAttribute('aria-label') || '') + ' ' + (m.getAttribute('title') || '') + ' ' + (m.getAttribute('src') || '') + ' ' + (typeof m.className === 'string' ? m.className : '')) : '') + ' ' + (m.textContent || '');
                    }}
                }} catch(e) {{}}
                return {{
                    txt: txt,
                    tLow: txt.toLowerCase(),
                    full: (txt + ' ' + aria + ' ' + mediaTxt).replace(/\\s+/g, ' ').trim().toLowerCase()
                }};
            }}

            // 1a. Buscar <select> nativo de plataforma/mercado
            for (let sel of Array.from(document.querySelectorAll('select'))) {{
                if (!esVisible(sel)) continue;
                let opts = Array.from(sel.options || []);
                let tienePc = opts.some(o => /(^|\\b)(pc|origin)(\\b|$)/i.test((o.value || '') + ' ' + (o.text || '')));
                let tieneCon = opts.some(o => /(console|ps|playstation|xbox)/i.test((o.value || '') + ' ' + (o.text || '')));
                if (tienePc && tieneCon) {{
                    let optObj = opts.find(o => target === 'pc'
                        ? /(^|\\b)(pc|origin)(\\b|$)/i.test((o.value || '') + ' ' + (o.text || ''))
                        : /(console|ps|playstation|xbox)/i.test((o.value || '') + ' ' + (o.text || ''))
                    );
                    if (optObj) {{
                        sel.value = optObj.value;
                        sel.dispatchEvent(new Event('input', {{bubbles: true}}));
                        sel.dispatchEvent(new Event('change', {{bubbles: true}}));
                        return {{ok: true, modo: 'select_nativo', texto: optObj.text || optObj.value}};
                    }}
                }}
            }}

            // 1b. Buscar botón / tab / radio / label directo para PC o Console
            function buscarYClickear(objetivo) {{
                let sels = 'button, [role="button"], [role="menuitem"], [role="option"], [role="radio"], [role="tab"], label, input[type="radio"], a';
                let btns = Array.from(document.querySelectorAll(sels));
                for (let b of btns) {{
                    if (!esVisible(b)) continue;
                    let m = metaEl(b);
                    if (objetivo === 'pc') {{
                        let esPc = (
                            m.tLow === 'pc' || m.tLow === 'pc market' || m.tLow === 'pc prices' || m.tLow === 'origin'
                            || /(?:switch to pc|select pc|platform.*pc|market.*pc|price.*pc)/i.test(m.full)
                            || (b.getAttribute('data-platform') || '').toLowerCase() === 'pc'
                            || (b.getAttribute('data-market') || '').toLowerCase() === 'pc'
                            || (b.tagName === 'INPUT' && (b.value || '').toLowerCase() === 'pc')
                        );
                        if (esPc) {{
                            let active = (b.getAttribute('aria-pressed') === 'true') || (b.getAttribute('aria-selected') === 'true') || (b.getAttribute('data-state') === 'active') || (b.getAttribute('data-state') === 'on') || Boolean(b.checked);
                            if (!active) b.click();
                            return {{ok: true, modo: active ? 'ya_activo' : 'click_directo', texto: m.txt || m.full.slice(0, 60)}};
                        }}
                    }}
                    if (objetivo === 'console') {{
                        let esCon = (
                            m.tLow === 'console' || m.tLow === 'ps' || m.tLow === 'playstation'
                            || /(?:switch to console|select console|platform.*console|market.*console)/i.test(m.full)
                            || ['console', 'ps', 'ps5'].includes((b.getAttribute('data-platform') || '').toLowerCase())
                        );
                        if (esCon) {{
                            let active = (b.getAttribute('aria-pressed') === 'true') || (b.getAttribute('aria-selected') === 'true') || (b.getAttribute('data-state') === 'active') || Boolean(b.checked);
                            if (!active) b.click();
                            return {{ok: true, modo: active ? 'ya_activo' : 'click_directo', texto: m.txt || m.full.slice(0, 60)}};
                        }}
                    }}
                }}
                return {{ok: false}};
            }}
            let r1 = buscarYClickear(target);
            if (r1.ok) return r1;

            // 1c. Si el selector está dentro de un menú desplegable (ej. ícono de Consola/PS/Xbox/Platform/Market/Settings)
            if (target === 'pc') {{
                let triggers = Array.from(document.querySelectorAll('header button, nav button, [role="button"], [aria-haspopup], button'));
                let vistos = new Set();
                for (let tr of triggers) {{
                    if (vistos.has(tr) || !esVisible(tr)) continue;
                    vistos.add(tr);
                    let m = metaEl(tr);
                    if (/(console|playstation|\\bps4\\b|\\bps5\\b|\\bxbox\\b|platform|market|gamepad|controller|price.?platform)/i.test(m.full)) {{
                        tr.click();
                        return {{ok: false, abrio_menu: true, trigger: (m.txt || m.full).slice(0, 60)}};
                    }}
                }}
            }}

            // Diagnóstico compacto de controles en header/nav si no encontró botón
            let muestras = [];
            for (let b of Array.from(document.querySelectorAll('header button, nav button, header [role="button"], select')).slice(0, 12)) {{
                if (!esVisible(b)) continue;
                let m = metaEl(b);
                muestras.push((m.txt || m.full).slice(0, 40));
            }}
            return {{ok: false, abrio_menu: false, header_btns: muestras}};
        }} catch(e) {{ return {{ok: false, err: String(e)}}; }}
        """) or {}

        if isinstance(res_ui, dict) and res_ui.get("abrio_menu"):
            page.wait(0.7)
            res_ui = page.run_js(f"""
            try {{
                let target = '{plat}';
                let opts = Array.from(document.querySelectorAll('button, [role="menuitem"], [role="menuitemradio"], [role="option"], [role="radio"], li, a, label, div'));
                for (let o of opts) {{
                    if (o.offsetWidth <= 0 || o.offsetHeight <= 0) continue;
                    let txt = (o.innerText || o.textContent || '').replace(/\\s+/g, ' ').trim().toLowerCase();
                    let aria = ((o.getAttribute('aria-label') || '') + ' ' + (o.getAttribute('title') || '') + ' ' + (o.getAttribute('data-platform') || '')).toLowerCase();
                    if (target === 'pc' && (txt === 'pc' || txt === 'pc market' || txt === 'origin' || aria === 'pc' || aria.includes('pc'))) {{
                        o.click();
                        return {{ok: true, modo: 'click_menu_desplegable', texto: txt || aria}};
                    }}
                }}
                return {{ok: false, modo: 'menu_sin_pc'}};
            }} catch(e) {{ return {{ok: false, err: String(e)}}; }}
            """) or res_ui

        page.wait(1.0)
        # Re-inyectar storage/cookies y capturar qué claves de plataforma/mercado guardó FUT.GG
        diag_plat = page.run_js("""
        try {
            let ls = {};
            for (let i = 0; i < localStorage.length; i++) {
                let k = localStorage.key(i);
                if (/(plat|market|price|console|pc)/i.test(k || '')) {
                    ls[k] = localStorage.getItem(k);
                }
            }
            return {storage: ls, cookies: document.cookie};
        } catch(e) { return {}; }
        """) or {}
        print(f"🖥️ [FUT.GG] Plataforma fijada='{plat.upper()}' | UI={res_ui} | Storage={diag_plat.get('storage', {})}")
    except Exception as e:
        print(f"⚠️ Aviso configurando plataforma {plat.upper()} en FUT.GG: {e}")
    return plat

def escanear_futgg(page, presupuesto_max, max_paginas=PAGINAS_FUTGG, plataforma=PLATAFORMA_FUTGG):
    plat_norm = fijar_plataforma_futgg(page, plataforma=plataforma)
    etq_plat = "Consola" if plat_norm == "console" else "PC"
    print(f"\n⚡ Iniciando escaneo masivo de hasta {MAX_JUGADORES} cartas en FUT.GG {etq_plat} ({max_paginas} páginas <= {presupuesto_max:,} mnds)...")
    jugadores_gg = []
    vistos_gg = set()

    # Regla estricta: aislar únicamente la caja individual de cada jugador (contarLinksJugador === 1, máx 6 saltos),
    # leer precios EXCLUSIVAMENTE desde nodos de cotización de mercado (sin alt de imágenes, stats ni OVR)
    # y capturar por separado PC y Consola si existen en el DOM o en los datos hidratados de la página.
    script_gg = """
    window.scrollTo(0, document.body.scrollHeight / 2);
    const STOP_TAGS = new Set(['BODY', 'HTML', 'MAIN', 'SECTION', 'TABLE', 'TBODY', 'THEAD', 'UL', 'OL', 'NAV', 'HEADER', 'FOOTER']);
    const EXCLU_META = /(discard|quicksell|quick.?sell|range|min.?price|max.?price|stat|rating|ovr|attribute|igs|bgs|pac|sho|pas|dri|def|phy)/i;
    const EXCLU_TXT = /(discard|quicksell|quick.?sell|range|pr:|igs|bgs|pac|sho|pas|dri|def|phy|ovr)/i;

    function claveHrefJugador(h) {
        let clean = (h || '').split('?')[0].split('#')[0].replace(/\\/+$/, '');
        let m = clean.match(/(\\/players\\/\\d+-[a-zA-Z0-9-]+(?:\\/\\d+-\\d+)?)/);
        return m ? m[1] : '';
    }
    function contarLinksJugador(el) {
        if (!el) return 99;
        let s = new Set();
        if (el.tagName && el.tagName.toUpperCase() === 'A') {
            let kSelf = claveHrefJugador(el.getAttribute('href') || '');
            if (kSelf) s.add(kSelf);
        }
        let ls = el.querySelectorAll('a[href*="/players/"]');
        for (let l of ls) {
            let k = claveHrefJugador(l.getAttribute('href') || '');
            if (k) s.add(k);
        }
        return s.size;
    }
    function esContenedorGrilla(el) {
        if (!el) return true;
        if (STOP_TAGS.has((el.tagName || '').toUpperCase())) return true;
        let cls = (typeof el.className === 'string' ? el.className : '').toLowerCase();
        if (cls.includes('player-list') || cls.includes('players-list')) {
            return true;
        }
        return false;
    }
    function extraerPreciosHidratados() {
        let mapa = {};
        function registrarObjeto(obj) {
            if (!obj || typeof obj !== 'object') return;
            if (Array.isArray(obj)) {
                for (let x of obj) registrarObjeto(x);
                return;
            }
            let cid = obj.eaId || obj.cardId || obj.resourceId || obj.id;
            let pPc = null;
            let pCon = null;
            if (obj.prices && typeof obj.prices === 'object') {
                pPc = obj.prices.pc ?? obj.prices.PC ?? obj.prices.origin ?? null;
                pCon = obj.prices.console ?? obj.prices.ps ?? obj.prices.xbox ?? obj.prices.PS ?? null;
            }
            if (pPc === null && (obj.pcPrice !== undefined || obj.pricePc !== undefined || obj.pc_price !== undefined)) {
                pPc = obj.pcPrice ?? obj.pricePc ?? obj.pc_price;
            }
            if (pCon === null && (obj.consolePrice !== undefined || obj.priceConsole !== undefined || obj.psPrice !== undefined || obj.console_price !== undefined)) {
                pCon = obj.consolePrice ?? obj.priceConsole ?? obj.psPrice ?? obj.console_price;
            }
            if (cid !== undefined && cid !== null && (pPc !== null || pCon !== null)) {
                let k = String(cid);
                let prev = mapa[k] || {};
                mapa[k] = {
                    pc: (pPc !== null && pPc !== undefined) ? pPc : (prev.pc ?? null),
                    console: (pCon !== null && pCon !== undefined) ? pCon : (prev.console ?? null)
                };
            }
            for (let k in obj) {
                if (Object.prototype.hasOwnProperty.call(obj, k)) {
                    let v = obj[k];
                    if (v && typeof v === 'object') registrarObjeto(v);
                }
            }
        }
        try {
            let nextEl = document.getElementById('__NEXT_DATA__');
            if (nextEl && nextEl.textContent) {
                registrarObjeto(JSON.parse(nextEl.textContent));
            }
        } catch (e) {}
        try {
            let scripts = document.querySelectorAll('script');
            for (let sc of scripts) {
                let txt = sc.textContent || '';
                if (!txt || (!txt.includes('pcPrice') && !txt.includes('consolePrice') && !txt.includes('pricePc') && !txt.includes('priceConsole'))) continue;
                let rx = /"(?:eaId|cardId|resourceId|id)"\\s*:\\s*"?(\\d+)"?[^{}]{0,400}"(?:pcPrice|pricePc|pc_price)"\\s*:\\s*(\\d+)[^{}]{0,250}"(?:consolePrice|priceConsole|psPrice|console_price)"\\s*:\\s*(\\d+)/g;
                let m;
                while ((m = rx.exec(txt)) !== null) {
                    mapa[String(m[1])] = { pc: Number(m[2]), console: Number(m[3]) };
                }
                let rx2 = /"(?:eaId|cardId|resourceId|id)"\\s*:\\s*"?(\\d+)"?[^{}]{0,400}"(?:consolePrice|priceConsole|psPrice|console_price)"\\s*:\\s*(\\d+)[^{}]{0,250}"(?:pcPrice|pricePc|pc_price)"\\s*:\\s*(\\d+)/g;
                while ((m = rx2.exec(txt)) !== null) {
                    mapa[String(m[1])] = { pc: Number(m[3]), console: Number(m[2]) };
                }
            }
        } catch (e) {}
        return mapa;
    }
    function textoSoloNodosPrecio(el) {
        if (!el) return '';
        let partes = [];
        function walk(node) {
            if (!node) return;
            if (node.nodeType === 3) {
                let s = (node.nodeValue || '').trim();
                if (s) partes.push(s);
                return;
            }
            if (node.nodeType !== 1) return;
            let tag = (node.tagName || '').toUpperCase();
            if (tag === 'IMG' || tag === 'SVG' || tag === 'SCRIPT' || tag === 'STYLE') return;
            let meta = ((typeof node.className === 'string' ? node.className : '') + ' ' + (node.getAttribute('aria-label') || '') + ' ' + (node.getAttribute('data-testid') || '')).toLowerCase();
            if (EXCLU_META.test(meta)) return;
            for (let ch of node.childNodes) walk(ch);
        }
        walk(el);
        return partes.join(' ').trim();
    }
    function extraerPreciosDOM(box) {
        let res = { activo: '', pc: '', console: '' };
        let dataPc = box.getAttribute('data-pc-price') || box.getAttribute('data-price-pc') || '';
        let dataCon = box.getAttribute('data-console-price') || box.getAttribute('data-price-console') || box.getAttribute('data-ps-price') || '';
        if (dataPc) res.pc = dataPc.trim();
        if (dataCon) res.console = dataCon.trim();

        let sel = '[data-testid*="price"], [class*="price"], [aria-label*="price" i], [data-price], [data-pc-price], [data-console-price], [data-ps-price]';
        let nodos = Array.from(box.querySelectorAll(sel));
        for (let n of nodos) {
            let meta = ((typeof n.className === 'string' ? n.className : '') + ' ' + (n.getAttribute('aria-label') || '') + ' ' + (n.getAttribute('data-testid') || '') + ' ' + (n.getAttribute('data-platform') || '')).toLowerCase();
            if (EXCLU_META.test(meta)) continue;
            let dPc = n.getAttribute('data-pc-price') || n.getAttribute('data-price-pc') || '';
            let dCon = n.getAttribute('data-console-price') || n.getAttribute('data-price-console') || n.getAttribute('data-ps-price') || '';
            if (dPc && !res.pc) res.pc = dPc.trim();
            if (dCon && !res.console) res.console = dCon.trim();

            let visible = !(n.offsetParent === null && getComputedStyle(n).display === 'none');
            let txt = textoSoloNodosPrecio(n);
            if (!txt || EXCLU_TXT.test(txt)) continue;

            if (/(^|[^a-z])(pc|origin)([^a-z]|$)/i.test(meta)) {
                if (!res.pc) res.pc = txt;
                if (visible && !res.activo) res.activo = txt;
            } else if (/(console|ps4|ps5|playstation|xbox)/i.test(meta)) {
                if (!res.console) res.console = txt;
                if (visible && !res.activo) res.activo = txt;
            } else if (visible && !res.activo) {
                res.activo = txt;
            }
        }
        if (!res.activo) {
            let coinImgs = box.querySelectorAll('img[alt*="coin" i], img[src*="coin" i], svg[aria-label*="coin" i]');
            for (let ci of coinImgs) {
                let pEl = ci.parentElement;
                if (!pEl) continue;
                let txtC = textoSoloNodosPrecio(pEl);
                if (txtC && !EXCLU_TXT.test(txtC)) {
                    res.activo = txtC;
                    break;
                }
            }
        }
        return res;
    }
    const POS_SET = new Set(['GK', 'CB', 'LB', 'RB', 'LWB', 'RWB', 'CDM', 'CM', 'CAM', 'LM', 'RM', 'LW', 'RW', 'CF', 'ST']);
    function extraerNombreYPosicion(box, hrefKey) {
        let nombre = '';
        let pos = '';
        let linksBox = [];
        if (box.tagName && box.tagName.toUpperCase() === 'A') linksBox.push(box);
        for (let la of box.querySelectorAll('a[href*="/players/"]')) linksBox.push(la);
        for (let la of linksBox) {
            if (claveHrefJugador(la.getAttribute('href') || '') !== hrefKey) continue;
            let lineas = (la.innerText || la.textContent || '').split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
            for (let ln of lineas) {
                let up = ln.toUpperCase();
                if (!pos && POS_SET.has(up)) { pos = up; continue; }
                if (!nombre && ln.length >= 2 && ln.length <= 45 && /[a-zA-ZÀ-ÿ]/.test(ln) && !POS_SET.has(up) && !/^\\d+[.,]?\\d*[kKmM]?$/.test(ln)) {
                    nombre = ln;
                }
            }
        }
        if (!pos) {
            let todasLineas = (box.innerText || box.textContent || '').split(/\\r?\\n/).map(x => x.trim()).filter(Boolean);
            for (let ln of todasLineas) {
                let mPos = ln.match(/^\\s*(?:[6-9]\\d\\s+)?(GK|CB|LB|RB|LWB|RWB|CDM|CM|CAM|LM|RM|LW|RW|CF|ST)\\s*$/i);
                if (mPos) { pos = mPos[1].toUpperCase(); break; }
            }
        }
        return { nombre: nombre, pos: pos };
    }

    let mapaHidratado = extraerPreciosHidratados();
    let items = [];
    let vistosHref = new Set();
    let enlaces = document.querySelectorAll('a[href*="/players/"]');
    for (let a of enlaces) {
        let hrefRaw = a.getAttribute('href') || '';
        let hrefKey = claveHrefJugador(hrefRaw);
        if (!hrefKey || vistosHref.has(hrefKey)) continue;
        let box = a;
        let hops = 0;
        while (box.parentElement && hops < 8 && !esContenedorGrilla(box.parentElement) && contarLinksJugador(box.parentElement) === 1) {
            box = box.parentElement;
            hops++;
        }
        if (contarLinksJugador(box) !== 1) continue;
        vistosHref.add(hrefKey);

        let alts = [];
        for (let img of box.querySelectorAll('img')) {
            let alt_txt = img.getAttribute('alt') || '';
            let title_txt = img.getAttribute('title') || '';
            let src_txt = img.getAttribute('src') || '';
            if (alt_txt) alts.push(alt_txt);
            if (title_txt) alts.push(title_txt);
            let src_low = src_txt.toLowerCase();
            if (src_low.includes('team-of-the-week') || src_low.includes('totw') || src_low.includes('in-form') || src_low.includes('/rarity/3') || src_low.includes('rarity-3')) alts.push('Team of the Week TOTW');
            else if (src_low.includes('icon')) alts.push('ICON');
            else if (src_low.includes('hero')) alts.push('HERO');
            else if (src_low.includes('toty')) alts.push('TOTY');
            else if (src_low.includes('tots')) alts.push('TOTS');
            else if (src_low.includes('potm')) alts.push('POTM');
            else if (src_low.includes('promo') || src_low.includes('special') || src_low.includes('rttk')) alts.push('PROMO');
        }
        let badges = [];
        for (let b of box.querySelectorAll('[class*="rarity"], [class*="badge"], [class*="version"], [data-rarity], [data-card-type]')) {
            let bt = (b.innerText || b.textContent || '').trim();
            let bc = b.className || '';
            let br = b.getAttribute('data-rarity') || '';
            let ba = b.getAttribute('aria-label') || b.getAttribute('title') || '';
            if (bt) badges.push(bt);
            if (typeof bc === 'string' && bc) badges.push(bc);
            if (br) badges.push('rarity-' + br);
            if (ba) badges.push(ba);
        }

        let preciosDom = extraerPreciosDOM(box);
        let texto_precio = preciosDom.activo || '';
        let tp_low = texto_precio.toLowerCase().trim();
        let es_extinta = false;
        if (tp_low && (tp_low === '0' || tp_low === '-' || tp_low === '—' || tp_low === '–' || tp_low === '--' || tp_low.includes('extinct') || tp_low === 'n/a' || tp_low === 'sbc' || tp_low === 'obj' || tp_low.includes('untradeable'))) {
            es_extinta = true;
        }
        let mCid = hrefKey.match(/\\/\\d+-(\\d+)$/) || hrefKey.match(/\\/players\\/(\\d+)-/);
        let hid = (mCid && mapaHidratado[String(mCid[1])]) ? mapaHidratado[String(mCid[1])] : {};
        let np = extraerNombreYPosicion(box, hrefKey);

        let clases_box = (typeof box.className === 'string' ? box.className : '') + ' ' + (typeof a.className === 'string' ? a.className : '') + ' ' + (box.getAttribute('data-rarity') || '');
        let texto_inner = box.innerText || box.textContent || '';
        let texto_alts = alts.join(' | ');
        let texto_badges = badges.join(' | ');
        items.push({
            'href': hrefKey + '/',
            'nombre_dom': np.nombre || '',
            'posicion': np.pos || '',
            'texto': texto_inner,
            'texto_inner': texto_inner,
            'texto_alts': texto_alts,
            'texto_badges': texto_badges,
            'texto_precio': texto_precio,
            'texto_precio_pc': preciosDom.pc || '',
            'texto_precio_consola': preciosDom.console || '',
            'precio_pc_json': hid.pc ?? null,
            'precio_consola_json': hid.console ?? null,
            'es_extinta': es_extinta,
            'clases': clases_box
        });
    }
    return items;
    """

    def _limpiar_nombre_carta_gg(item, match_slug):
        nom_dom = str(item.get('nombre_dom', '') or '').strip()
        nom_dom = re.sub(r'\s+', ' ', nom_dom)
        if 2 <= len(nom_dom) <= 45 and re.search(r'[A-Za-zÀ-ÿ]', nom_dom) and not re.fullmatch(r'(?:GK|CB|LB|RB|LWB|RWB|CDM|CM|CAM|LM|RM|LW|RW|CF|ST|\d+[.,]?\d*[KkMm]?)', nom_dom, flags=re.IGNORECASE):
            return nom_dom
        return match_slug.group(1).replace('-', ' ').title()

    def _resolver_precios_item(item, tope_max, media_int):
        texto_inner_i = item.get('texto_inner', item.get('texto', ''))
        texto_p_i = item.get('texto_precio', '')
        es_ext_i = bool(item.get('es_extinta', False))
        p_pc_i = validar_precio_plataforma_gg(
            item.get('precio_pc_json'), item.get('texto_precio_pc', ''),
            presupuesto_max=tope_max, media=media_int
        )
        p_con_i = validar_precio_plataforma_gg(
            item.get('precio_consola_json'), item.get('texto_precio_consola', ''),
            presupuesto_max=tope_max, media=media_int
        )
        val_dom_i = extraer_precio_carta_unica_gg(
            texto_inner_i, tope_max,
            texto_precio=texto_p_i, es_extinta_dom=es_ext_i, media=media_int
        )
        if etq_plat == "Consola":
            val_activo = p_con_i if p_con_i != 0 else val_dom_i
            if p_con_i == 0 and val_activo > 0:
                p_con_i = val_activo
        else:
            val_activo = p_pc_i if p_pc_i != 0 else val_dom_i
            if p_pc_i == 0 and val_activo > 0:
                p_pc_i = val_activo
        return val_activo, max(0, p_pc_i), max(0, p_con_i)

    # Pase 0: Escaneo relámpago dedicado de cartas TOTW en piso (<= TOPE_TOTW_DESCARTE), validando rareza real en DOM
    urls_totw_dedicadas = [
        f"https://www.fut.gg/players/?page=1&rarities=3&price__gte=9000&price__lte={TOPE_TOTW_DESCARTE}",
        f"https://www.fut.gg/players/?page=2&rarities=3&price__gte=9000&price__lte={TOPE_TOTW_DESCARTE}"
    ]
    for url_t in urls_totw_dedicadas:
        try:
            page.get(url_t)
            diag_t = esperar_cartas_futgg(page, min_cartas=3, timeout_seg=12.0, estabilizar=True)
            if diag_t.get("ok"):
                datos_t = page.run_js(script_gg) or []
                for item in datos_t:
                    href_limpio = (item.get('href', '') or '').split('?')[0].rstrip('/')
                    if not href_limpio or href_limpio in vistos_gg:
                        continue
                    match_slug = re.search(r'/players/\d+-([a-zA-Z0-9\-]+)', href_limpio)
                    if not match_slug:
                        continue
                    nombre_gg = _limpiar_nombre_carta_gg(item, match_slug)
                    posicion_gg = str(item.get('posicion', '') or '').strip().upper()
                    texto_inner = item.get('texto_inner', item.get('texto', ''))
                    texto_alts = item.get('texto_alts', '')
                    texto_badges = item.get('texto_badges', '')
                    clases_box = item.get('clases', '')

                    media = extraer_media_futgg(texto_inner, texto_alts, valor_gg=0, min_media=75)
                    if media == "??":
                        continue
                    valor_gg, p_pc_t, p_con_t = _resolver_precios_item(item, TOPE_TOTW_DESCARTE, int(media))
                    if not (9000 <= valor_gg <= TOPE_TOTW_DESCARTE) or not es_multiplo_escalon_ea(valor_gg, TOPE_TOTW_DESCARTE):
                        continue
                    # Verificar rareza REAL dentro de la caja individual (jamás asumir TOTW por la URL)
                    tipo_real_t = detectar_tipo_carta_gg(
                        texto_inner, clases_card=clases_box,
                        texto_alts=texto_alts, texto_badges=texto_badges,
                        href=href_limpio
                    )
                    if tipo_real_t != "TOTW":
                        continue
                    vistos_gg.add(href_limpio)
                    nombre_fmt = f"{nombre_gg} (Media {media} - TOTW - FUT.GG)"
                    jugadores_gg.append({
                        "Jugador_GG": nombre_fmt,
                        "Nombre_Puro": sin_tildes(nombre_gg).lower(),
                        "Media": media,
                        "Posicion": posicion_gg,
                        "Tipo_Carta": "TOTW",
                        "Plataforma": etq_plat,
                        "Precio_FUTGG": valor_gg,
                        "Precio_PC": p_pc_t,
                        "Precio_Consola": p_con_t,
                        "Es_Extinta": False,
                        "Clave": clave_cruce(nombre_fmt),
                        "Enlace_GG": f"https://www.fut.gg{href_limpio}/" if href_limpio.startswith('/') else href_limpio
                    })
        except Exception:
            continue

    paginas_vacias_seguidas = 0
    usar_url_sin_filtro = False
    for pag in range(1, max_paginas + 1):
        if len(jugadores_gg) >= MAX_JUGADORES:
            break
        url_gg = (
            f"https://www.fut.gg/players/?page={pag}"
            if usar_url_sin_filtro
            else f"https://www.fut.gg/players/?page={pag}&price__gte=200&price__lte={presupuesto_max}"
        )
        print(f"🌐 FUT.GG {etq_plat} Página {pag}/{max_paginas}... (Capturados GG: {len(jugadores_gg):,}/{MAX_JUGADORES:,})")
        datos_gg = None
        diag_pag = {}
        min_req = 10 if pag <= 5 else 1
        urls_intento = [url_gg, f"https://www.fut.gg/players/?page={pag}"] if (pag == 1 and not usar_url_sin_filtro) else [url_gg, url_gg]
        for intento, url_actual in enumerate(urls_intento):
            try:
                page.get(url_actual)
                diag_pag = esperar_cartas_futgg(page, min_cartas=min_req, timeout_seg=12.0, estabilizar=True)
                if diag_pag.get("ok"):
                    datos_gg = page.run_js(script_gg)
                    if datos_gg:
                        if pag == 1 and intento == 1 and url_actual != url_gg:
                            usar_url_sin_filtro = True
                            print("ℹ️ [FUT.GG] Activado modo paginación limpia (?page=N) tras fallback en Página 1.")
                        break
            except Exception as e_pag:
                if pag == 1:
                    print(f"⚠️ [FUT.GG Pág 1 intento {intento + 1}] Error: {e_pag}")
                if intento == 0:
                    time.sleep(1.0)
                    continue
            if intento == 0 and not datos_gg:
                time.sleep(1.0)

        if not datos_gg:
            if pag == 1:
                try:
                    t_real = page.title
                    u_real = page.url
                except Exception:
                    t_real = diag_pag.get("title", "")
                    u_real = diag_pag.get("url", url_gg)
                print(
                    f"🔎 [DIAGNÓSTICO FUT.GG Pág 1 — 0 capturados] "
                    f"page.title='{t_real}' | page.url='{u_real}' | "
                    f"links_reales={diag_pag.get('links_reales', 0)} | "
                    f"__NEXT_DATA__={diag_pag.get('tiene_next_data', False)} | "
                    f"snippet='{diag_pag.get('snippet', '')}'"
                )
            paginas_vacias_seguidas += 1
            if paginas_vacias_seguidas >= 5:
                break
            continue

        nuevos_en_pagina = 0
        for item in (datos_gg or []):
            if len(jugadores_gg) >= MAX_JUGADORES:
                break
            href = item.get('href', '')
            href_limpio = href.split('?')[0].rstrip('/')
            if not href_limpio or href_limpio in vistos_gg:
                continue
            match_slug = re.search(r'/players/\d+-([a-zA-Z0-9\-]+)', href_limpio)
            if not match_slug:
                continue
            nombre_gg = _limpiar_nombre_carta_gg(item, match_slug)
            posicion_gg = str(item.get('posicion', '') or '').strip().upper()
            texto_inner = item.get('texto_inner', item.get('texto', ''))
            texto_alts = item.get('texto_alts', '')
            texto_badges = item.get('texto_badges', '')
            clases_box = item.get('clases', '')

            media = extraer_media_futgg(texto_inner, texto_alts, valor_gg=0, min_media=65)
            if media == "??":
                continue

            valor_gg, p_pc_v, p_con_v = _resolver_precios_item(item, presupuesto_max, int(media))
            if valor_gg == -1:
                # Precio real pero por encima del presupuesto máximo configurado
                continue
            if valor_gg > 0 and not es_multiplo_escalon_ea(valor_gg, presupuesto_max):
                valor_gg = 0

            es_ext_final = (valor_gg <= 0)
            tipo_carta_gg = detectar_tipo_carta_gg(
                texto_inner, clases_card=clases_box,
                texto_alts=texto_alts, texto_badges=texto_badges,
                href=href_limpio
            )
            vistos_gg.add(href_limpio)
            nuevos_en_pagina += 1
            nombre_fmt = f"{nombre_gg} (Media {media} - {tipo_carta_gg} - FUT.GG)"
            jugadores_gg.append({
                "Jugador_GG": nombre_fmt,
                "Nombre_Puro": sin_tildes(nombre_gg).lower(),
                "Media": media,
                "Posicion": posicion_gg,
                "Tipo_Carta": tipo_carta_gg,
                "Plataforma": etq_plat,
                "Precio_FUTGG": 0 if es_ext_final else valor_gg,
                "Precio_PC": 0 if es_ext_final and etq_plat == "PC" else p_pc_v,
                "Precio_Consola": 0 if es_ext_final and etq_plat == "Consola" else p_con_v,
                "Es_Extinta": es_ext_final,
                "Clave": clave_cruce(nombre_fmt),
                "Enlace_GG": f"https://www.fut.gg{href_limpio}/" if href_limpio.startswith('/') else href_limpio
            })

        if pag == 1:
            if nuevos_en_pagina == 0:
                try:
                    t_real = page.title
                    u_real = page.url
                except Exception:
                    t_real = diag_pag.get("title", "")
                    u_real = diag_pag.get("url", url_gg)
                muestra_raw = datos_gg[0] if datos_gg else {}
                print(
                    f"🔎 [DIAGNÓSTICO FUT.GG Pág 1 — 0 nuevos de {len(datos_gg or [])} nodos DOM] "
                    f"page.title='{t_real}' | page.url='{u_real}' | "
                    f"muestra_href='{muestra_raw.get('href', '')}' | muestra_precio='{muestra_raw.get('texto_precio', '')}'"
                )
            else:
                muestra_ok = ", ".join(
                    f"{j['Jugador_GG'].split(' (')[0]} ({j['Media']}: {j['Precio_FUTGG']:,} PC/{j['Precio_Consola']:,} Con)"
                    for j in jugadores_gg[-min(nuevos_en_pagina, 3):]
                )
                print(f"✅ [FUT.GG {etq_plat} Pág 1] {nuevos_en_pagina} cartas capturadas | Muestra: {muestra_ok}")

        if nuevos_en_pagina == 0:
            paginas_vacias_seguidas += 1
            if paginas_vacias_seguidas >= 5:
                break
        else:
            paginas_vacias_seguidas = 0

    activas_total = sum(1 for j in jugadores_gg if int(j.get("Precio_FUTGG", 0) or 0) > 0)
    extintas_total = len(jugadores_gg) - activas_total
    print(f"✅ ¡FUT.GG {etq_plat} completado! {len(jugadores_gg):,} cartas extraídas ({activas_total:,} con precio activo | {extintas_total:,} extintas 0 mnds).")
    return jugadores_gg

def detectar_evoluciones(datos_procesados):
    if not datos_procesados:
        return "", pd.DataFrame()

    evos_detectadas = []
    vistos_evo = set()
    for f in datos_procesados:
        enlace = f.get("Enlace_Optimo", f.get("Enlace_Futbin", ""))
        if not enlace or enlace in vistos_evo:
            continue
        nombre_corto = str(f.get("Jugador", "")).split(" (")[0]
        p_ant = float(f.get("Precio_Anterior", 0))
        p_act = float(f.get("Precio_Actual", 0))
        var_b = float(f.get("Variacion_Bruta_%", 0))

        if p_act > 0 and 200 <= p_ant <= TOPE_PRECIO_BASE_EVO and var_b >= UMBRAL_SUBIDA_EVO_PCT and (p_act - p_ant) >= 700:
            vistos_evo.add(enlace)
            evos_detectadas.append({
                "Jugador": f.get("Jugador", nombre_corto),
                "Origen_Alerta": "🔥 Explosión FUT.GG",
                "Precio_Base": int(p_ant),
                "Precio_Explosivo": int(p_act),
                "Subida_%": round(var_b, 1),
                "Ganancia_Potencial_Neta": int(round((p_act * 0.95) - p_ant)),
                "Enlace": enlace
            })

    df_evos = pd.DataFrame(evos_detectadas)
    if df_evos.empty:
        return "🧬 *EXPLOSIÓN POR EVOLUCIONES (FUT.GG)*\n━━━━━━━━━━━━━━━━━━\nSin picos anormales (>35%).\n\n", df_evos
    df_evos = df_evos.sort_values(by="Subida_%", ascending=False)
    txt_evo = "🧬 *EXPLOSIÓN POR EVOLUCIONES (FUT.GG)*\n━━━━━━━━━━━━━━━━━━\n"
    for _, row in df_evos.head(5).iterrows():
        txt_evo += f"👤 [*{str(row['Jugador']).split(' (')[0]}*]({row['Enlace']}) ({row['Origen_Alerta']})\n🚀 Precio: `{row['Precio_Base']:,}` ➡️ `{row['Precio_Explosivo']:,} mnds`\n📈 Subida brutal: `+{row['Subida_%']}%`\n\n"
    return txt_evo, df_evos

# ==========================================
# MÓDULO DE INTELIGENCIA DE FILTRACIONES EN X (TWITTER) + GEMINI FLASH
# ==========================================
_HEADERS_X_ESCRITORIO = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9,es;q=0.8",
    "Referer": "https://platform.twitter.com/",
}

def _normalizar_fecha_tuit(fecha_raw):
    """Convierte timestamps de Twitter/RSS/ISO a hora Argentina (UTC-3, YYYY-MM-DD HH:MM)."""
    txt = str(fecha_raw or "").strip()
    if not txt:
        return ahora_arg().strftime("%Y-%m-%d %H:%M")
    tz_arg = timezone(timedelta(hours=-3))
    # 1. RFC-2822 (Twitter created_at y RSS pubDate)
    try:
        dt_rfc = email.utils.parsedate_to_datetime(txt)
        if dt_rfc is not None:
            if dt_rfc.tzinfo is None:
                dt_rfc = dt_rfc.replace(tzinfo=timezone.utc)
            return dt_rfc.astimezone(tz_arg).strftime("%Y-%m-%d %H:%M")
    except Exception:
        pass
    # 2. ISO-8601
    try:
        iso_norm = txt.replace("Z", "+00:00")
        dt_iso = datetime.fromisoformat(iso_norm)
        if dt_iso.tzinfo is None:
            dt_iso = dt_iso.replace(tzinfo=timezone.utc)
        return dt_iso.astimezone(tz_arg).strftime("%Y-%m-%d %H:%M")
    except Exception:
        pass
    # 3. Formatos directos YYYY-MM-DD HH:MM
    for fmt in ("%Y-%m-%d %H:%M", "%Y-%m-%d %H:%M:%S", "%a %b %d %H:%M:%S %z %Y"):
        try:
            dt_p = datetime.strptime(txt, fmt)
            if dt_p.tzinfo is not None:
                dt_p = dt_p.astimezone(tz_arg)
            return dt_p.strftime("%Y-%m-%d %H:%M")
        except Exception:
            continue
    return ahora_arg().strftime("%Y-%m-%d %H:%M")

def _limpiar_texto_tuit(texto_raw):
    """Decodifica entidades HTML, elimina tags y compacta espacios."""
    if not texto_raw:
        return ""
    s = html_lib.unescape(str(texto_raw))
    s = re.sub(r"<[^>]+>", " ", s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def _parsear_next_data_syndication(html_text, usuario, max_por_cuenta=5):
    """Extrae tuits recientes desde el bloque JSON __NEXT_DATA__ de cdn.syndication.twimg.com."""
    tuits = []
    if not html_text:
        return tuits
    m = re.search(
        r'<script[^>]*id=["\']__NEXT_DATA__["\'][^>]*>(.*?)</script>',
        str(html_text),
        flags=re.IGNORECASE | re.DOTALL,
    )
    if not m:
        return tuits
    try:
        data = json.loads(m.group(1).strip())
    except Exception:
        return tuits

    entries = (
        data.get("props", {})
        .get("pageProps", {})
        .get("timeline", {})
        .get("entries", [])
    )
    if not isinstance(entries, list):
        entries = []

    vistos_id = set()
    for entry in entries:
        if not isinstance(entry, dict):
            continue
        content = entry.get("content") or {}
        tweet = content.get("tweet") if isinstance(content, dict) else None
        if not isinstance(tweet, dict):
            continue

        tweet_id = str(tweet.get("id_str") or tweet.get("id") or "").strip()
        if tweet_id and tweet_id in vistos_id:
            continue

        texto_bruto = tweet.get("full_text") or tweet.get("text") or ""
        if not texto_bruto and isinstance(tweet.get("retweeted_status"), dict):
            rt = tweet["retweeted_status"]
            texto_bruto = rt.get("full_text") or rt.get("text") or ""
        texto_limpio = _limpiar_texto_tuit(texto_bruto)
        if not texto_limpio:
            continue

        user_obj = tweet.get("user") if isinstance(tweet.get("user"), dict) else {}
        screen_name = str(user_obj.get("screen_name") or usuario).strip().lstrip("@") or usuario
        fecha_norm = _normalizar_fecha_tuit(tweet.get("created_at", ""))
        enlace = f"https://x.com/{screen_name}/status/{tweet_id}" if tweet_id else f"https://x.com/{screen_name}"

        if tweet_id:
            vistos_id.add(tweet_id)
        tuits.append({
            "id": tweet_id,
            "filtrador": f"@{screen_name}",
            "fecha": fecha_norm,
            "texto": texto_limpio,
            "enlace": enlace,
            "fuente": "syndication",
        })

    # Ordenar del más reciente al más antiguo (por id numérico si existe, si no por fecha)
    def _clave_orden_tuit(t):
        tid = str(t.get("id", ""))
        return (int(tid) if tid.isdigit() else 0, str(t.get("fecha", "")))

    tuits.sort(key=_clave_orden_tuit, reverse=True)
    return tuits[:max(1, int(max_por_cuenta))]

def _parsear_rss_tuits(xml_text, usuario, max_por_cuenta=5):
    """Parser genérico RSS/Atom para fallback de Nitter o buscadores indexados."""
    tuits = []
    if not xml_text:
        return tuits
    try:
        root = ET.fromstring(xml_text.strip().encode("utf-8", errors="ignore"))
    except Exception:
        return tuits

    items = root.findall(".//item")
    vistos_link = set()
    for item in items:
        titulo = _limpiar_texto_tuit(item.findtext("title") or "")
        desc = _limpiar_texto_tuit(item.findtext("description") or "")
        link = (item.findtext("link") or "").strip()
        pub_date = (item.findtext("pubDate") or "").strip()

        texto = desc if len(desc) >= len(titulo) else titulo
        if not texto or len(texto) < 12:
            continue

        # Normalizar enlaces de mirrors Nitter a x.com para deduplicación consistente
        if link:
            m_st = re.search(r"/([A-Za-z0-9_]+)/status/(\d+)", link)
            if m_st:
                link = f"https://x.com/{m_st.group(1)}/status/{m_st.group(2)}"
            if link in vistos_link:
                continue
            vistos_link.add(link)

        tuits.append({
            "id": "",
            "filtrador": f"@{str(usuario).lstrip('@')}",
            "fecha": _normalizar_fecha_tuit(pub_date),
            "texto": texto[:500],
            "enlace": link or f"https://x.com/{str(usuario).lstrip('@')}",
            "fuente": "rss_fallback",
        })
        if len(tuits) >= max(1, int(max_por_cuenta)):
            break
    return tuits

def _obtener_tuits_fallback_rss(usuario, max_por_cuenta=5, headers=None):
    """Fallback automático vía RSS público / búsqueda indexada si X syndication devuelve 429 o bloqueo."""
    hdrs = headers or _HEADERS_X_ESCRITORIO
    u_clean = str(usuario).strip().lstrip("@")
    q_google = quote(f'"{u_clean}" (FC 27 OR "EA FC" OR SBC OR Evo OR Leak)')
    urls_fallback = [
        f"https://xcancel.com/{u_clean}/rss",
        f"https://nitter.poast.org/{u_clean}/rss",
        f"https://www.bing.com/search?q=site:x.com/{u_clean}/status&format=rss",
        f"https://news.google.com/rss/search?q={q_google}&hl=en-US&gl=US&ceid=US:en",
    ]
    for url_fb in urls_fallback:
        try:
            r = requests.get(url_fb, headers=hdrs, timeout=8)
            if r.status_code == 200 and r.text and ("<rss" in r.text.lower() or "<item" in r.text.lower()):
                res = _parsear_rss_tuits(r.text, u_clean, max_por_cuenta=max_por_cuenta)
                if res:
                    return res
        except Exception:
            continue
    return []

def obtener_filtraciones_x(max_por_cuenta=5, cuentas=None):
    """
    Recolector resiliente de filtradores de X sin API paga ni login.
    1) Intenta cdn.syndication.twimg.com (__NEXT_DATA__).
    2) Si recibe 429/bloqueo o vacío, usa fallback RSS/búsqueda indexada.
    Nunca lanza excepciones hacia el ciclo principal de FUT.GG.
    """
    tuits_totales = []
    vistos_clave = set()
    lista_cuentas = list(cuentas) if cuentas is not None else list(FILTRADORES_X)
    try:
        print(f"\n🐦 [Radar X] Consultando {len(lista_cuentas)} cuentas de filtradores (máx {max_por_cuenta}/cuenta)...")
        for usuario in lista_cuentas:
            u_clean = str(usuario).strip().lstrip("@")
            if not u_clean:
                continue
            tuits_cuenta = []
            try:
                url_syn = f"https://cdn.syndication.twimg.com/srv/timeline-profile/screen-name/{u_clean}"
                resp = requests.get(url_syn, headers=_HEADERS_X_ESCRITORIO, timeout=10)
                if resp.status_code == 200:
                    tuits_cuenta = _parsear_next_data_syndication(resp.text, u_clean, max_por_cuenta=max_por_cuenta)
                elif resp.status_code in (429, 403, 500, 502, 503):
                    print(f"   ⚠️ [Radar X] @{u_clean} syndication HTTP {resp.status_code} -> activando fallback RSS...")
            except Exception as e_syn:
                print(f"   ⚠️ [Radar X] @{u_clean} error syndication: {e_syn} -> fallback RSS...")

            if not tuits_cuenta:
                try:
                    tuits_cuenta = _obtener_tuits_fallback_rss(u_clean, max_por_cuenta=max_por_cuenta, headers=_HEADERS_X_ESCRITORIO)
                except Exception:
                    tuits_cuenta = []

            for t in tuits_cuenta:
                clave_t = (t.get("enlace") or "").split("?")[0].strip().lower() or sin_tildes(t.get("texto", "")[:90]).lower()
                if clave_t and clave_t not in vistos_clave:
                    vistos_clave.add(clave_t)
                    tuits_totales.append(t)

            time.sleep(0.35)
        print(f"✅ [Radar X] Recolectados {len(tuits_totales)} tuits recientes de filtradores.")
    except Exception as e_x:
        print(f"⚠️ [Radar X] Error general no bloqueante: {e_x}")
    return tuits_totales

def _normalizar_categoria_leak(cat_raw):
    c = sin_tildes(str(cat_raw or "")).strip().lower()
    if "sbc" in c or "desaf" in c or "marquee" in c or "potm" in c:
        return "SBC"
    if "evo" in c:
        return "Evolucion"
    if "promo" in c or "evento" in c or "totw" in c or "toty" in c or "tots" in c or "icono" in c or "hero" in c:
        return "Promo"
    if "sobre" in c or "pack" in c or "tienda" in c or "store" in c or "pick" in c:
        return "Sobre"
    return "Mercado"

def _normalizar_impacto_leak(imp_raw):
    i = sin_tildes(str(imp_raw or "")).strip().lower()
    if any(k in i for k in ["alcista", "subida", "bull", "up", "positiv", "compra"]):
        return "Alcista"
    if any(k in i for k in ["bajista", "bajada", "bear", "crash", "panic", "down", "caida", "negativ"]):
        return "Bajista"
    return "Neutro"

def _normalizar_confianza_leak(conf_raw):
    c = sin_tildes(str(conf_raw or "")).strip().lower()
    if any(k in c for k in ["alto", "alta", "high", "confirm"]):
        return "Alto"
    return "Medio"

def _parsear_json_filtraciones_ia(texto_raw, tuits_crudos=None):
    """Extrae y normaliza estrictamente el arreglo JSON de filtraciones devuelto por Gemini."""
    if not texto_raw:
        return []
    limpio = str(texto_raw).strip()
    limpio = re.sub(r"^```(?:json)?\s*", "", limpio, flags=re.IGNORECASE)
    limpio = re.sub(r"\s*```$", "", limpio)

    obj = None
    try:
        obj = json.loads(limpio)
    except Exception:
        m_arr = re.search(r"\[.*\]", limpio, flags=re.DOTALL)
        if m_arr:
            try:
                obj = json.loads(m_arr.group(0))
            except Exception:
                obj = None
        if obj is None:
            m_obj = re.search(r"\{.*\}", limpio, flags=re.DOTALL)
            if m_obj:
                try:
                    parsed_single = json.loads(m_obj.group(0))
                    obj = [parsed_single] if isinstance(parsed_single, dict) else None
                except Exception:
                    obj = None

    if isinstance(obj, dict):
        for k_wrap in ("filtraciones", "leaks", "items", "data"):
            if isinstance(obj.get(k_wrap), list):
                obj = obj[k_wrap]
                break
        else:
            obj = [obj]

    if not isinstance(obj, list):
        return []

    # Mapa auxiliar de enlaces por filtrador desde tuits crudos
    enlaces_por_filtrador = {}
    for t in (tuits_crudos or []):
        f_key = str(t.get("filtrador", "")).strip().lower()
        if f_key and t.get("enlace") and f_key not in enlaces_por_filtrador:
            enlaces_por_filtrador[f_key] = str(t.get("enlace", "")).strip()

    ahora_str = ahora_arg().strftime("%Y-%m-%d %H:%M")
    resultados = []
    for it in obj:
        if not isinstance(it, dict):
            continue
        titular = _limpiar_texto_tuit(it.get("Titular") or it.get("titular") or "")
        if not titular or len(titular) < 5:
            continue
        filtrador = str(it.get("Filtrador") or it.get("filtrador") or "@RadarX").strip()
        if filtrador and not filtrador.startswith("@"):
            filtrador = "@" + filtrador.lstrip("@")
        fecha_it = str(it.get("Fecha") or it.get("fecha") or "").strip() or ahora_str
        categoria = _normalizar_categoria_leak(it.get("Categoria") or it.get("categoria"))
        afectadas = _limpiar_texto_tuit(
            it.get("Cartas_O_Medias_Afectadas") or it.get("cartas_o_medias_afectadas") or "Mercado General"
        )
        impacto = _normalizar_impacto_leak(it.get("Impacto_Mercado") or it.get("impacto_mercado"))
        accion = _limpiar_texto_tuit(
            it.get("Accion_Sugerida") or it.get("accion_sugerida") or "Monitorear pánico y pisos en FUT.GG."
        )
        confianza = _normalizar_confianza_leak(it.get("Nivel_Confianza") or it.get("nivel_confianza"))
        enlace = str(it.get("Enlace") or it.get("enlace") or "").strip()
        if not enlace:
            enlace = enlaces_por_filtrador.get(filtrador.lower(), "")

        resultados.append({
            "Fecha": fecha_it,
            "Filtrador": filtrador,
            "Categoria": categoria,
            "Titular": titular[:240],
            "Cartas_O_Medias_Afectadas": afectadas[:200],
            "Impacto_Mercado": impacto,
            "Accion_Sugerida": accion[:280],
            "Nivel_Confianza": confianza,
            "Enlace": enlace,
        })
    return resultados

def _resumen_fodder_para_prompt(df_fodder_actual):
    if df_fodder_actual is None or getattr(df_fodder_actual, "empty", True):
        return "Sin pisos de fodder adjuntos."
    lineas = []
    try:
        for _, r in df_fodder_actual.iterrows():
            med = r.get("Media", "")
            p = r.get("Precio_Mas_Barato", "")
            sen = r.get("Senal", "")
            lineas.append(f"Media {med}: {p} mnds ({sen})")
    except Exception:
        return "Sin pisos de fodder adjuntos."
    return " | ".join(lineas) if lineas else "Sin pisos de fodder adjuntos."

def analizar_filtraciones_con_ia(tuits_crudos, df_fodder_actual=None, es_manual=False):
    """Procesa tuits crudos con Gemini Flash, filtra spam/sorteos y devuelve señales estructuradas."""
    if not tuits_crudos:
        return []
    try:
        fodder_ctx = _resumen_fodder_para_prompt(df_fodder_actual)
        bloques_tuits = []
        for idx, t in enumerate(tuits_crudos[:40], 1):
            bloques_tuits.append(
                f"{idx}. [{t.get('fecha', '')}] {t.get('filtrador', '@X')} | "
                f"Enlace: {t.get('enlace', '')}\n   Texto: {t.get('texto', '')}"
            )
        texto_tuits = "\n".join(bloques_tuits)
        regla_filtro = (
            "Esta filtración fue enviada manualmente por el usuario trader: clasificala y generá una señal accionable salvo que sea completamente ajena a EA FC."
            if es_manual
            else "FILTRÁ Y DESCARTÁ estrictamente sorteos (giveaways), spam, links de afiliados, encuestas sin info, memes, respuestas sin contexto o tuits irrelevantes. Incluí ÚNICAMENTE filtraciones reales de SBCs, Evoluciones, Promos, Sobres de Tienda o movimientos de mercado de EA Sports FC 27."
        )

        prompt = f"""
Actuá como Analista Cuantitativo de Filtraciones (Leaks) y Trading de EA Sports FC 27.
Contexto actual de pisos de Fodder (FUT.GG): {fodder_ctx}
{regla_filtro}

TUITS / MENSAJES A ANALIZAR:
{texto_tuits}

Devolvé ÚNICAMENTE un JSON válido (un arreglo JSON puro, SIN markdown, SIN bloques ```json, SIN texto adicional antes ni después). Si no hay filtraciones reales, devolvé exactamente `[]`.
Cada objeto del arreglo DEBE tener exactamente estas claves:
[
  {{
    "Fecha": "YYYY-MM-DD HH:MM",
    "Filtrador": "@usuario",
    "Categoria": "SBC | Evolucion | Promo | Sobre | Mercado",
    "Titular": "Resumen claro en español de la filtración (máx 140 chars)",
    "Cartas_O_Medias_Afectadas": "Ej: Medias 86-88, TOTW, Liga Premier, o jugador específico",
    "Impacto_Mercado": "Alcista | Bajista | Neutro",
    "Accion_Sugerida": "Acción concreta de trading (comprar/vender/esperar + timing)",
    "Nivel_Confianza": "Alto | Medio",
    "Enlace": "URL exacta del tuit si existía en la entrada, o cadena vacía"
  }}
]
"""
        resp_txt, _ = llamar_gemini_turbo(prompt)
        return _parsear_json_filtraciones_ia(resp_txt, tuits_crudos=tuits_crudos)
    except Exception as e_ia:
        print(f"⚠️ [Radar X IA] Error analizando filtraciones con Gemini: {e_ia}")
        return []

def descargar_foto_telegram(file_id):
    """Descarga los bytes de una foto enviada/reenviada al bot de Telegram."""
    try:
        r_info = requests.get(
            f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/getFile",
            params={"file_id": file_id},
            timeout=10,
        ).json()
        file_path = (r_info.get("result") or {}).get("file_path")
        if not file_path:
            return None
        r_bin = requests.get(
            f"https://api.telegram.org/file/bot{TELEGRAM_TOKEN}/{file_path}",
            timeout=15,
        )
        if r_bin.status_code == 200 and r_bin.content:
            return r_bin.content
    except Exception as e_dl:
        print(f"⚠️ [Telegram Foto] Error descargando imagen: {e_dl}")
    return None

def analizar_leak_imagen_con_ia(imagen_bytes, caption="", df_fodder_actual=None):
    """Analiza una captura de pantalla de una filtración de X reenviada por Telegram usando Gemini Vision."""
    if not imagen_bytes:
        return []
    try:
        fodder_ctx = _resumen_fodder_para_prompt(df_fodder_actual)
        ahora_str = ahora_arg().strftime("%Y-%m-%d %H:%M")
        nota_cap = f"Nota del usuario: {caption}" if caption else "Sin nota adicional."
        prompt = f"""
Actuá como Analista Cuantitativo de Filtraciones (Leaks) y Trading de EA Sports FC 27.
El usuario reenvió esta captura de pantalla de una filtración de X (Twitter) o comunidad de FC 27.
Fecha actual (ARG): {ahora_str}
Pisos actuales de Fodder (FUT.GG): {fodder_ctx}
{nota_cap}

Leé el texto, el @usuario filtrador (si aparece; si no, usá "@Telegram_Captura"), las cartas/medias/requisitos o sobres visibles en la imagen y devolvé ÚNICAMENTE un JSON válido (arreglo JSON puro, SIN markdown ni texto extra). Si la imagen no contiene información de FC 27 / trading, devolvé `[]`.
Formato estricto:
[
  {{
    "Fecha": "{ahora_str}",
    "Filtrador": "@usuario_en_captura_o_Telegram_Captura",
    "Categoria": "SBC | Evolucion | Promo | Sobre | Mercado",
    "Titular": "Resumen claro en español de la filtración vista en la imagen",
    "Cartas_O_Medias_Afectadas": "Medias, jugadores, ligas o tipo de carta afectada",
    "Impacto_Mercado": "Alcista | Bajista | Neutro",
    "Accion_Sugerida": "Acción concreta de trading (qué comprar/vender y cuándo)",
    "Nivel_Confianza": "Alto | Medio",
    "Enlace": ""
  }}
]
"""
        resp_txt, _ = llamar_gemini_vision_bot(prompt, imagen_bytes)
        return _parsear_json_filtraciones_ia(resp_txt)
    except Exception as e_vis:
        print(f"⚠️ [Radar X Vision] Error analizando imagen de leak: {e_vis}")
        return []

def _clave_dedup_filtracion(titular, enlace=""):
    """Genera claves normalizadas de enlace y titular para evitar duplicados en Radar_Filtraciones."""
    link_norm = str(enlace or "").split("?")[0].strip().rstrip("/").lower()
    tit_norm = re.sub(r"[^a-z0-9]+", " ", sin_tildes(str(titular or "")).lower()).strip()
    return link_norm, tit_norm

def fusionar_filtraciones_nuevas(df_existente, nuevas_filtraciones, max_filas=150):
    """Deduplica filtraciones contra Radar_Filtraciones existente y devuelve (df_actualizado, solo_nuevas)."""
    if df_existente is not None and not df_existente.empty:
        df_base = df_existente.copy()
        for col in COLUMNAS_RADAR_FILTRACIONES:
            if col not in df_base.columns:
                df_base[col] = ""
        df_base = df_base[COLUMNAS_RADAR_FILTRACIONES].fillna("").astype(str)
    else:
        df_base = pd.DataFrame(columns=COLUMNAS_RADAR_FILTRACIONES)

    enlaces_vistos = set()
    titulares_vistos = set()
    for _, row in df_base.iterrows():
        lk, tt = _clave_dedup_filtracion(row.get("Titular", ""), row.get("Enlace", ""))
        if lk:
            enlaces_vistos.add(lk)
        if tt:
            titulares_vistos.add(tt)

    solo_nuevas = []
    for leak in (nuevas_filtraciones or []):
        if not isinstance(leak, dict):
            continue
        lk, tt = _clave_dedup_filtracion(leak.get("Titular", ""), leak.get("Enlace", ""))
        if not tt:
            continue
        if (lk and lk in enlaces_vistos) or (tt in titulares_vistos):
            continue
        if lk:
            enlaces_vistos.add(lk)
        titulares_vistos.add(tt)
        fila_norm = {col: str(leak.get(col, "") or "") for col in COLUMNAS_RADAR_FILTRACIONES}
        solo_nuevas.append(fila_norm)

    if solo_nuevas:
        df_nuevas = pd.DataFrame(solo_nuevas, columns=COLUMNAS_RADAR_FILTRACIONES)
        df_comb = pd.concat([df_base, df_nuevas], ignore_index=True)
        if len(df_comb) > max_filas:
            df_comb = df_comb.tail(max_filas).reset_index(drop=True)
        return df_comb, solo_nuevas
    return df_base, []

def notificar_filtraciones_alto_impacto(nuevas_filtraciones):
    """Envía alerta formateada a Telegram por cada filtración nueva de Nivel_Confianza == 'Alto'."""
    for lk in (nuevas_filtraciones or []):
        if str(lk.get("Nivel_Confianza", "")).strip().lower() != "alto":
            continue
        imp = str(lk.get("Impacto_Mercado", "Neutro"))
        badge_imp = "🟢 *ALCISTA*" if imp == "Alcista" else ("🔴 *BAJISTA*" if imp == "Bajista" else "🟡 *NEUTRO*")
        enlace = str(lk.get("Enlace", "")).strip()
        linea_link = f"\n🔗 [Ver publicación original en X]({enlace})" if enlace.startswith("http") else ""
        msg = (
            f"🚨 *FILTRACIÓN X — IMPACTO ALTO* 🚨\n"
            f"━━━━━━━━━━━━━━━━━━\n"
            f"🏷️ *Categoría:* `{lk.get('Categoria', 'Mercado')}` | 📊 *Impacto:* {badge_imp}\n"
            f"🐦 *Fuente:* `{lk.get('Filtrador', '@X')}` | 🕒 `{lk.get('Fecha', '')}`\n"
            f"📰 *Titular:* {lk.get('Titular', '')}\n"
            f"🎯 *Afecta:* `{lk.get('Cartas_O_Medias_Afectadas', 'General')}`\n"
            f"⚡ *Acción Sugerida:* {lk.get('Accion_Sugerida', '')}"
            f"{linea_link}"
        )
        enviar_alerta_telegram(msg)

def procesar_mensajes_telegram(df_cartera, df_viejo, df_evos_viejo, df_alertas, df_filtraciones=None):
    url = f"https://api.telegram.org/bot{TELEGRAM_TOKEN}/getUpdates"
    hubo_cambios = False
    if df_filtraciones is None or df_filtraciones.empty:
        df_filtraciones = pd.DataFrame(columns=COLUMNAS_RADAR_FILTRACIONES)
    try:
        r = requests.get(url, timeout=10).json()
        if r.get("ok") and r.get("result"):
            max_update_id = 0
            datos_recientes = []
            if df_viejo is not None and not df_viejo.empty and 'Fecha' in df_viejo.columns:
                fechas_dt = pd.to_datetime(df_viejo['Fecha'], errors='coerce')
                max_dt = fechas_dt.max()
                if pd.notna(max_dt):
                    datos_recientes = df_viejo[fechas_dt == max_dt].to_dict('records')
                else:
                    ult_f = df_viejo['Fecha'].max()
                    datos_recientes = df_viejo[df_viejo['Fecha'] == ult_f].to_dict('records')

            for msg in r["result"]:
                update_id = msg["update_id"]
                max_update_id = max(max_update_id, update_id)
                m_obj = msg.get("message") or msg.get("channel_post") or {}
                texto = (m_obj.get("text") or "").strip()
                caption = (m_obj.get("caption") or "").strip()
                fotos = m_obj.get("photo") or []

                # Soporte de foto reenviada de filtración de X -> Gemini Vision -> Radar_Filtraciones
                if fotos:
                    try:
                        file_id_hd = fotos[-1].get("file_id")
                        if file_id_hd:
                            img_bytes = descargar_foto_telegram(file_id_hd)
                            if img_bytes:
                                leaks_img = analizar_leak_imagen_con_ia(img_bytes, caption=caption)
                                if leaks_img:
                                    df_filtraciones, nuevas_img = fusionar_filtraciones_nuevas(df_filtraciones, leaks_img)
                                    hubo_cambios = True
                                    lk0 = nuevas_img[0] if nuevas_img else leaks_img[0]
                                    imp0 = lk0.get("Impacto_Mercado", "Neutro")
                                    em0 = "🟢" if imp0 == "Alcista" else ("🔴" if imp0 == "Bajista" else "🟡")
                                    enviar_alerta_telegram(
                                        f"🚨 *FILTRACIÓN VISUAL REGISTRADA EN RADAR X*\n━━━━━━━━━━━━━━━━━━\n"
                                        f"🏷️ `{lk0.get('Categoria', 'Mercado')}` | {em0} *{imp0}* | Confianza: `{lk0.get('Nivel_Confianza', 'Medio')}`\n"
                                        f"📰 {lk0.get('Titular', '')}\n"
                                        f"🎯 *Afecta:* `{lk0.get('Cartas_O_Medias_Afectadas', 'General')}`\n"
                                        f"⚡ *Acción:* {lk0.get('Accion_Sugerida', '')}"
                                    )
                                else:
                                    enviar_alerta_telegram("ℹ️ Recibí la foto, pero Gemini no detectó una filtración accionable de FC 27.")
                    except Exception as e_f:
                        print(f"⚠️ Error procesando foto de leak en Telegram: {e_f}")
                    if not texto:
                        continue

                if not texto:
                    continue
                t_low = texto.lower()

                if t_low.startswith("leak:") or t_low.startswith("/leak "):
                    try:
                        texto_leak = texto.split(":", 1)[1].strip() if t_low.startswith("leak:") else texto.split(" ", 1)[1].strip()
                        if texto_leak:
                            tuit_manual = [{
                                "id": "",
                                "filtrador": "@Telegram_Manual",
                                "fecha": ahora_arg().strftime("%Y-%m-%d %H:%M"),
                                "texto": texto_leak,
                                "enlace": "",
                                "fuente": "telegram_manual",
                            }]
                            leaks_txt = analizar_filtraciones_con_ia(tuit_manual, es_manual=True)
                            if not leaks_txt:
                                leaks_txt = [{
                                    "Fecha": ahora_arg().strftime("%Y-%m-%d %H:%M"),
                                    "Filtrador": "@Telegram_Manual",
                                    "Categoria": "Mercado",
                                    "Titular": texto_leak[:200],
                                    "Cartas_O_Medias_Afectadas": "Revisar mercado FUT.GG",
                                    "Impacto_Mercado": "Neutro",
                                    "Accion_Sugerida": "Monitorear pisos en FUT.GG antes del drop.",
                                    "Nivel_Confianza": "Medio",
                                    "Enlace": "",
                                }]
                            df_filtraciones, nuevas_txt = fusionar_filtraciones_nuevas(df_filtraciones, leaks_txt)
                            hubo_cambios = True
                            lk0 = nuevas_txt[0] if nuevas_txt else leaks_txt[0]
                            imp0 = lk0.get("Impacto_Mercado", "Neutro")
                            em0 = "🟢" if imp0 == "Alcista" else ("🔴" if imp0 == "Bajista" else "🟡")
                            enviar_alerta_telegram(
                                f"🚨 *FILTRACIÓN AGREGADA A RADAR X*\n━━━━━━━━━━━━━━━━━━\n"
                                f"🏷️ `{lk0.get('Categoria', 'Mercado')}` | {em0} *{imp0}* | Confianza: `{lk0.get('Nivel_Confianza', 'Medio')}`\n"
                                f"📰 {lk0.get('Titular', '')}\n"
                                f"🎯 *Afecta:* `{lk0.get('Cartas_O_Medias_Afectadas', 'General')}`\n"
                                f"⚡ *Acción:* {lk0.get('Accion_Sugerida', '')}"
                            )
                    except Exception as e_lk:
                        print(f"⚠️ Error procesando Leak manual en Telegram: {e_lk}")

                elif t_low.startswith("/analizar "):
                    jug_lupa = texto.split(" ", 1)[1].strip()
                    respuesta_lupa = analizar_jugador_individual(jug_lupa, df_viejo)
                    enviar_alerta_telegram(respuesta_lupa)

                elif t_low in ["/flipping", "⚡ flipping / gangas", "⚡ fut.gg"]:
                    enviar_alerta_telegram(armar_resumen_flipping_gangas(datos_recientes))

                elif t_low in ["/links", "/domino", "🔗 links dominó"]:
                    txt_dom, _ = detectar_links_domino(datos_recientes, df_evos_viejo)
                    enviar_alerta_telegram(txt_dom)

                elif t_low in ["/pnl", "/contabilidad", "📊 estado p&l", "/balance", "💼 balance"]:
                    rep_pnl, _, _ = generar_estado_resultados_contable(df_cartera, datos_recientes)
                    enviar_alerta_telegram(rep_pnl)

                elif t_low in ["/oraculo", "/leaks", "🔮 oráculo leaks"]:
                    enviar_alerta_telegram("🔮 _Consultando al Oráculo de Contenido sobre la Base Exclusiva FUT.GG..._")
                    rep_oraculo = escanear_oraculo_contenido(None, datos_recientes, ocultar=True)
                    enviar_alerta_telegram(rep_oraculo)

                elif t_low in ["/ayuda", "🔍 ayuda comandos"]:
                    ayuda_txt = (
                        "🛠️ *CENTRO DE COMANDOS FC27 (BASE EXCLUSIVA FUT.GG 10,000 CARTAS)*\n━━━━━━━━━━━━━━━━━━\n"
                        "• `Compra: Jugador, Precio` _(guarda costo, Lazy y Stop-Loss)_\n"
                        "• `Venta: Jugador, Precio` ➡️ Cierra trade y calcula Costeo Variable\n"
                        "• `Leak: Texto de filtración` _(o reenviá una foto de X)_ ➡️ Analiza con IA y suma al Radar X\n"
                        "• `⚡ Flipping / Gangas` ➡️ Filtra rebotes rápidos vs Cuchillos cayendo\n"
                        "• `🔗 Links Dominó` ➡️ Cartas dormidas de 2da ola por Evos/SBC\n"
                        "• `📊 Estado P&L` ➡️ Estado de Resultados, VNR y Rotación de Stock\n"
                        "• `🔮 Oráculo Leaks` ➡️ Radar 15:00 hs ARG y Hype\n"
                        "• `/analizar Jugador` ➡️ Lupa FUT.GG + Puja + Lazy + Stop-Loss\n"
                        "• `/alerta Jugador, Precio` ➡️ Crea Sniper Alert en FUT.GG"
                    )
                    enviar_alerta_telegram(ayuda_txt)

                elif t_low.startswith("/alerta "):
                    try:
                        datos = texto.split(" ", 1)[1].split(",")
                        if len(datos) == 2:
                            jug_b = datos[0].strip().title()
                            precio_obj = int(re.sub(r'[^\d]', '', datos[1]))
                            df_alertas = pd.concat([df_alertas, pd.DataFrame([{"Jugador_Buscado": jug_b, "Precio_Objetivo": precio_obj, "Estado": "Activa"}])], ignore_index=True)
                            hubo_cambios = True
                            enviar_alerta_telegram(f"🎯 *ALERTA SNIPER CREADA (FUT.GG)*\nTe aviso apenas `{jug_b}` toque `{precio_obj:,} mnds` o menos.")
                    except Exception:
                        pass

                elif t_low.startswith("compra:"):
                    try:
                        datos = [x.strip() for x in texto.split(":", 1)[1].split(",")]
                        if len(datos) >= 2:
                            jugador = datos[0].title()
                            precio = int(re.sub(r'[^\d]', '', datos[1]))
                            est_elegida = datos[2].title() if (len(datos) >= 3 and datos[2]) else clasificar_estrategia_automatica(jugador, precio, datos_recientes)
                            empate = calcular_break_even(precio)
                            lazy_ini = calcular_precio_lazy(precio, precio)
                            sl_ini = calcular_stop_loss_sugerido(precio)

                            df_cartera = pd.concat([df_cartera, pd.DataFrame([{
                                "Jugador_Exacto": str(jugador),
                                "Estrategia": str(est_elegida),
                                "Cantidad": 1,
                                "Precio_Pagado": int(precio),
                                "Estado": "Activo",
                                "Precio_Venta": 0,
                                "Costo_EA_Tax": 0,
                                "Ganancia_Neta": 0,
                                "ROI_%": 0.0,
                                "Fecha_Compra": ahora_arg().strftime("%Y-%m-%d %H:%M"),
                                "Fecha_Venta": ""
                            }])], ignore_index=True)
                            hubo_cambios = True
                            enviar_alerta_telegram(
                                f"✅ *Compra registrada en Cartera:*\n"
                                f"👤 `{jugador}` por `{precio:,} mnds` _({est_elegida})_\n"
                                f"⚖️ *Empate (5%):* `{empate:,}` | 🎯 *Lazy:* `{lazy_ini:,}` | 🛑 *SL:* `{sl_ini:,}`"
                            )
                    except Exception:
                        pass

                elif t_low.startswith("venta:"):
                    try:
                        datos = texto.split(":", 1)[1].split(",")
                        if len(datos) == 2:
                            jug_busqueda = datos[0].strip().lower()
                            precio_venta = int(re.sub(r'[^\d]', '', datos[1]))
                            indices = df_cartera[(df_cartera['Jugador_Exacto'].str.lower().str.contains(jug_busqueda, na=False)) & (df_cartera['Estado'] == 'Activo')].index
                            if not indices.empty:
                                idx_v = indices[0]
                                cant_v = max(1, int(pd.to_numeric(df_cartera.loc[idx_v, 'Cantidad'], errors='coerce') or 1)) if 'Cantidad' in df_cartera.columns else 1
                                precio_compra = float(df_cartera.loc[idx_v, 'Precio_Pagado'])
                                jugador_real = df_cartera.loc[idx_v, 'Jugador_Exacto']
                                venta_bruta_lote = precio_venta * cant_v
                                costo_lote = precio_compra * cant_v
                                costo_tax = int(round(venta_bruta_lote * 0.05))
                                ganancia_limpia = int(round((venta_bruta_lote - costo_tax) - costo_lote))
                                roi = round((ganancia_limpia / costo_lote) * 100, 2) if costo_lote > 0 else 0.0

                                df_cartera["Estado"] = df_cartera["Estado"].astype(object)
                                df_cartera["Fecha_Venta"] = df_cartera["Fecha_Venta"].astype(object)
                                df_cartera.loc[idx_v, 'Estado'] = 'Vendido'
                                df_cartera.loc[idx_v, 'Precio_Venta'] = precio_venta
                                df_cartera.loc[idx_v, 'Costo_EA_Tax'] = costo_tax
                                df_cartera.loc[idx_v, 'Ganancia_Neta'] = ganancia_limpia
                                df_cartera.loc[idx_v, 'ROI_%'] = roi
                                df_cartera.loc[idx_v, 'Fecha_Venta'] = ahora_arg().strftime("%Y-%m-%d %H:%M")

                                hubo_cambios = True
                                enviar_alerta_telegram(f"📈 *VENTA CERRADA: {cant_v}x {jugador_real}*\n• Neto Limpio: `{ganancia_limpia:+,} mnds` (`{roi:+}%`)")
                    except Exception:
                        pass

                elif t_low in ["/cartera", "🎒 mi cartera"]:
                    enviar_alerta_telegram(armar_texto_cartera(df_cartera, datos_recientes))

            if max_update_id > 0:
                requests.get(f"{url}?offset={max_update_id + 1}", timeout=10)
    except Exception:
        pass
    return df_cartera, df_alertas, df_filtraciones, hubo_cambios

def verificar_alertas_sniper(datos_finales, df_alertas):
    if df_alertas.empty or not datos_finales:
        return df_alertas
    df_alertas["Estado"] = df_alertas["Estado"].fillna("").astype(object)
    alertas_activas = df_alertas[df_alertas['Estado'] == 'Activa']
    for idx, alerta in alertas_activas.iterrows():
        jug_buscado = sin_tildes(str(alerta['Jugador_Buscado'])).strip().lower()
        precio_obj = float(alerta['Precio_Objetivo'])
        cands = [j for j in datos_finales if jug_buscado in sin_tildes(j['Jugador']).lower() and int(j.get('Precio_Actual', 0) or 0) > 0]
        match = min(cands, key=lambda j: int(j['Precio_Actual'])) if cands else None
        if match and int(match['Precio_Actual']) <= precio_obj:
            puja_sug = calcular_puja_maxima_segura(match['Precio_Actual'], 0.10)
            lazy_sug = calcular_precio_lazy(
                match['Precio_Actual'],
                max_hist=int(match.get("Precio_Max_Hist", 0) or 0),
                muestras=int(match.get("Muestras_Hist", 0) or 0)
            )
            enlace_s = match.get("Enlace_Optimo", match.get("Enlace_Futbin", ""))
            enviar_alerta_telegram(
                f"🚨 🎯 *¡ALERTA SNIPER CUMPLIDA (FUT.GG)!* 🎯 🚨\n━━━━━━━━━━━━━━━━━━\n"
                f"👤 [*{match['Jugador'].split(' (')[0]}*]({enlace_s}) cayó a `{match['Precio_Actual']:,} mnds`.\n"
                f"🎯 Objetivo: `{int(precio_obj):,}` | 🔨 Puja +10%: `{puja_sug:,}` | 🎯 Salida Lazy: `{lazy_sug:,}`"
            )
            df_alertas.loc[idx, 'Estado'] = 'Cumplida'
    return df_alertas

def leer_hoja_gsheets_segura(sh, nombre_hoja):
    try:
        ws = sh.worksheet(nombre_hoja)
        valores = ws.get_all_values()
        if not valores or len(valores) < 2:
            return pd.DataFrame()
        encabezados = [str(c).strip() for c in valores[0]]
        indices = [i for i, h in enumerate(encabezados) if h != ""]
        cols = [encabezados[i] for i in indices]
        filas = [[fila[i] if i < len(fila) else "" for i in indices] for fila in valores[1:] if any(str(c).strip() != "" for c in fila)]
        return pd.DataFrame(filas, columns=cols)
    except Exception:
        return pd.DataFrame()

def _ordenar_historial_cronologico(df_h):
    if df_h is None or df_h.empty or "Fecha" not in df_h.columns:
        return df_h
    df_out = df_h.copy()
    df_out["_dt_ord"] = pd.to_datetime(df_out["Fecha"], errors="coerce")
    df_out = df_out.sort_values(by="_dt_ord", kind="mergesort").drop(columns=["_dt_ord"]).reset_index(drop=True)
    return df_out

def cargar_estado_excel():
    columnas_cartera = ["Jugador_Exacto", "Estrategia", "Cantidad", "Precio_Pagado", "Estado", "Precio_Venta", "Costo_EA_Tax", "Ganancia_Neta", "ROI_%", "Fecha_Compra", "Fecha_Venta"]
    cols_texto_cartera = ["Jugador_Exacto", "Estrategia", "Estado", "Fecha_Compra", "Fecha_Venta"]
    cols_num_cartera = ["Cantidad", "Precio_Pagado", "Precio_Venta", "Costo_EA_Tax", "Ganancia_Neta", "ROI_%"]
    columnas_alertas = ["Jugador_Buscado", "Precio_Objetivo", "Estado"]

    df_viejo = None
    df_evos_viejo = pd.DataFrame()
    df_cartera = pd.DataFrame(columns=columnas_cartera)
    df_alertas = pd.DataFrame(columns=columnas_alertas)
    df_filtraciones = pd.DataFrame(columns=COLUMNAS_RADAR_FILTRACIONES)
    historial_precios = {}

    if os.path.exists(archivo_excel):
        try:
            df_v_raw = pd.read_excel(archivo_excel, sheet_name="Historial_Tendencias")
            if not df_v_raw.empty and "Jugador" in df_v_raw.columns and "Precio_Actual" in df_v_raw.columns:
                mask_bad = df_v_raw["Jugador"].astype(str).str.contains(r"Media \?\?", na=False) & (pd.to_numeric(df_v_raw["Precio_Actual"], errors="coerce") == 36000)
                df_v_raw = df_v_raw[~mask_bad].copy()
            if "Enlace_Optimo" not in df_v_raw.columns and "Enlace_Futbin" in df_v_raw.columns:
                df_v_raw["Enlace_Optimo"] = df_v_raw["Enlace_Futbin"]
            df_v_raw = df_v_raw.drop(columns=[c for c in ["Precio_Futbin", "Enlace_Futbin", "Fuente_Mejor_Precio", "Precio_FUTGG", "Enlace_FUTGG"] if c in df_v_raw.columns], errors="ignore")
            df_viejo = _ordenar_historial_cronologico(df_v_raw)
            col_key = 'Enlace_Optimo' if 'Enlace_Optimo' in df_viejo.columns else None
            if col_key:
                p_ser = pd.to_numeric(df_viejo['Precio_Actual'], errors='coerce').fillna(0)
                df_hist_pos = df_viejo[p_ser > 0].drop_duplicates(subset=[col_key], keep='last')
                historial_precios = dict(zip(df_hist_pos[col_key], pd.to_numeric(df_hist_pos['Precio_Actual'], errors='coerce').fillna(0)))
        except Exception:
            pass
        try:
            df_c = pd.read_excel(archivo_excel, sheet_name="Mi_Cartera")
            for col in columnas_cartera:
                if col not in df_c.columns:
                    df_c[col] = 1 if col == "Cantidad" else (0 if col in cols_num_cartera else "")
            for col_t in cols_texto_cartera:
                df_c[col_t] = df_c[col_t].fillna("").astype(str).replace("nan", "").astype(object)
            for col_n in cols_num_cartera:
                df_c[col_n] = pd.to_numeric(df_c[col_n], errors="coerce").fillna(1 if col_n == "Cantidad" else 0)
            df_c["Cantidad"] = df_c["Cantidad"].clip(lower=1).astype(int)
            df_cartera = df_c[columnas_cartera]
        except Exception:
            pass
        try:
            df_evos_viejo = pd.read_excel(archivo_excel, sheet_name="Radar_Evos")
        except Exception:
            pass
        try:
            df_al = pd.read_excel(archivo_excel, sheet_name="Mis_Alertas")
            for col_a in ["Jugador_Buscado", "Estado"]:
                if col_a in df_al.columns:
                    df_al[col_a] = df_al[col_a].fillna("").astype(str).replace("nan", "").astype(object)
            df_alertas = df_al
        except Exception:
            pass
        try:
            df_fl = pd.read_excel(archivo_excel, sheet_name="Radar_Filtraciones")
            for col_f in COLUMNAS_RADAR_FILTRACIONES:
                if col_f not in df_fl.columns:
                    df_fl[col_f] = ""
            df_filtraciones = df_fl[COLUMNAS_RADAR_FILTRACIONES].fillna("").astype(str)
        except Exception:
            pass

    if df_viejo is None or df_viejo.empty:
        gc = obtener_cliente_gsheets()
        if gc:
            try:
                sh = gc.open(NOMBRE_SHEET)
                df_v_gs = leer_hoja_gsheets_segura(sh, "Historial_Tendencias")
                if "Enlace_Optimo" not in df_v_gs.columns and "Enlace_Futbin" in df_v_gs.columns:
                    df_v_gs["Enlace_Optimo"] = df_v_gs["Enlace_Futbin"]
                df_v_gs = df_v_gs.drop(columns=[c for c in ["Precio_Futbin", "Enlace_Futbin", "Fuente_Mejor_Precio", "Precio_FUTGG", "Enlace_FUTGG"] if c in df_v_gs.columns], errors="ignore")
                if not df_v_gs.empty and "Enlace_Optimo" in df_v_gs.columns:
                    df_v_gs["Precio_Actual"] = pd.to_numeric(df_v_gs["Precio_Actual"], errors="coerce").fillna(0)
                    df_viejo = _ordenar_historial_cronologico(df_v_gs)
                    df_gs_pos = df_viejo[df_viejo["Precio_Actual"] > 0].drop_duplicates(subset=["Enlace_Optimo"], keep="last")
                    historial_precios = dict(zip(df_gs_pos["Enlace_Optimo"], df_gs_pos['Precio_Actual']))
                df_c_gs = leer_hoja_gsheets_segura(sh, "Mi_Cartera")
                if not df_c_gs.empty:
                    for col in columnas_cartera:
                        if col not in df_c_gs.columns:
                            df_c_gs[col] = 1 if col == "Cantidad" else (0 if col in cols_num_cartera else "")
                    for col_n in cols_num_cartera:
                        df_c_gs[col_n] = pd.to_numeric(df_c_gs[col_n], errors="coerce").fillna(1 if col_n == "Cantidad" else 0)
                    df_c_gs["Cantidad"] = df_c_gs["Cantidad"].clip(lower=1).astype(int)
                    df_cartera = df_c_gs[columnas_cartera]
                df_f_gs = leer_hoja_gsheets_segura(sh, "Radar_Filtraciones")
                if not df_f_gs.empty:
                    for col_f in COLUMNAS_RADAR_FILTRACIONES:
                        if col_f not in df_f_gs.columns:
                            df_f_gs[col_f] = ""
                    df_filtraciones = df_f_gs[COLUMNAS_RADAR_FILTRACIONES].fillna("").astype(str)
            except Exception as e_gs:
                print(f"⚠️ Aviso cargando estado inicial desde Google Sheets: {e_gs}")

    return df_viejo, df_evos_viejo, df_cartera, df_alertas, historial_precios, df_filtraciones

def formatear_dashboard_financiero_excel(ruta_excel):
    try:
        wb = openpyxl.load_workbook(ruta_excel)
        fill_azul = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        font_blanca = Font(color="FFFFFF", bold=True)
        for name in wb.sheetnames:
            ws = wb[name]
            for cell in ws[1]:
                cell.fill = fill_azul
                cell.font = font_blanca
                cell.alignment = Alignment(horizontal="center")
        wb.save(ruta_excel)
    except Exception:
        pass

def ejecutar_ciclo_radar(modo_elegido, ocultar_navegador=False):
    inicio_tiempo = time.time()
    df_viejo, df_evos_viejo, df_cartera, df_alertas, historial_precios, df_filtraciones = cargar_estado_excel()
    stats_historicas = calcular_estadisticas_historicas(df_viejo)
    df_cartera, df_alertas, df_filtraciones, _ = procesar_mensajes_telegram(
        df_cartera, df_viejo, df_evos_viejo, df_alertas, df_filtraciones=df_filtraciones
    )

    datos_finales = []
    fecha_actual = ahora_arg().strftime("%Y-%m-%d %H:%M")
    page_activa = None

    if modo_elegido in ["2", "3", "5"] and df_viejo is not None and not df_viejo.empty:
        fechas_dt = pd.to_datetime(df_viejo['Fecha'], errors='coerce')
        max_dt = fechas_dt.max()
        if pd.notna(max_dt):
            df_ult_v = df_viejo[fechas_dt == max_dt]
            ultima_fecha = str(df_ult_v['Fecha'].iloc[-1])
        else:
            ultima_fecha = str(df_viejo['Fecha'].max())
            df_ult_v = df_viejo[df_viejo['Fecha'] == ultima_fecha]
        datos_previos = df_ult_v.to_dict('records')
        fecha_actual = ultima_fecha
        datos_finales = datos_previos
    else:
        print(f"\n🌐 Abriendo navegador ultra-rápido para Base Exclusiva FUT.GG (Hasta {MAX_JUGADORES:,} cartas | Tope: {PRESUPUESTO_MAXIMO:,} mnds)...")
        page_activa = crear_navegador_optimizado(ocultar=ocultar_navegador)

        datos_gg_actuales = escanear_futgg(page_activa, PRESUPUESTO_MAXIMO, PAGINAS_FUTGG, plataforma=PLATAFORMA_FUTGG)
        datos_finales = procesar_datos_futgg(
            datos_gg_actuales,
            historial_precios,
            stats_historicas,
            fecha_actual
        )

    oraculo_txt = escanear_oraculo_contenido(page_activa, datos_finales, ocultar=ocultar_navegador)
    if page_activa is not None:
        try:
            page_activa.quit()
        except Exception:
            pass

    df_alertas = verificar_alertas_sniper(datos_finales, df_alertas)
    termometro_txt = calcular_termometro_mercado(datos_finales)
    ciclo_wl_txt = obtener_radar_ciclo_futchampions(datos_finales)
    alertas_cartera_txt = armar_texto_cartera(df_cartera, datos_finales)
    fodder_txt, df_fodder = analizar_fodder(datos_finales)
    totw_txt, df_totw = analizar_totw_piso(datos_finales)
    rep_pnl_tg, df_pnl_excel, df_est_excel = generar_estado_resultados_contable(df_cartera, datos_finales)
    evos_txt, df_evos = detectar_evoluciones(datos_finales)
    domino_txt, df_domino = detectar_links_domino(datos_finales, df_evos)

    # Módulo independiente de Inteligencia de Filtraciones en X (nunca bloquea el ciclo principal FUT.GG)
    try:
        tuits_x_crudos = obtener_filtraciones_x(max_por_cuenta=5)
        if tuits_x_crudos:
            leaks_detectadas = analizar_filtraciones_con_ia(tuits_x_crudos, df_fodder_actual=df_fodder)
            df_filtraciones, leaks_nuevas = fusionar_filtraciones_nuevas(df_filtraciones, leaks_detectadas)
            if leaks_nuevas:
                print(f"🚨 [Radar X] {len(leaks_nuevas)} nueva(s) filtración(es) agregada(s) a Radar_Filtraciones.")
                notificar_filtraciones_alto_impacto(leaks_nuevas)
            else:
                print("ℹ️ [Radar X] Sin filtraciones nuevas tras deduplicar contra Radar_Filtraciones.")
        else:
            print("ℹ️ [Radar X] Sin novedades o tuits accesibles en este ciclo.")
    except Exception as e_x_ciclo:
        print(f"⚠️ [Radar X] Error no bloqueante en módulo de filtraciones X: {e_x_ciclo}")

    dashboard_tecnico = (
        f"🖥️ *DASHBOARD MASIVO FC27 (BASE EXCLUSIVA FUT.GG — HASTA {MAX_JUGADORES:,} CARTAS)*\n"
        f"🕒 `{fecha_actual}` | 📦 *Padrón:* `{len(datos_finales):,} cartas`\n\n"
        f"{termometro_txt}{ciclo_wl_txt}{alertas_cartera_txt}{domino_txt}{fodder_txt}{totw_txt}{evos_txt}"
    )
    enviar_alerta_telegram(dashboard_tecnico)
    enviar_alerta_telegram(oraculo_txt)

    if not datos_finales:
        msg_vacio = "❌ [ERROR CRÍTICO] No se obtuvieron cartas en este ciclo de FUT.GG (0 filas). No se sobrescribió Excel ni Google Sheets."
        print(msg_vacio)
        if os.environ.get("GITHUB_ACTIONS") == "true":
            sys.exit(1)
        return

    df_nuevo = pd.DataFrame(datos_finales)
    df_nuevo_act = df_nuevo[pd.to_numeric(df_nuevo['Precio_Actual'], errors='coerce').fillna(0) > 0].copy()
    df_compras_ia = df_nuevo_act[df_nuevo_act['Accion'] == '🟢 COMPRAR'].sort_values(by='Variacion_Bruta_%').head(18)
    df_ventas_ia = df_nuevo_act[df_nuevo_act['Accion'] == '🔴 VENDER'].sort_values(by='Variacion_Neta_%', ascending=False).head(18)
    df_para_ia = pd.concat([df_compras_ia, df_ventas_ia, df_nuevo_act.head(20)]).drop_duplicates(subset=['Enlace_Optimo'])
    cols_ia = [c for c in ['Jugador', 'Precio_Anterior', 'Precio_Actual', 'Senal_Trading', 'Puja_Max_10%_ROI', 'Break_Even_5%', 'Precio_Lazy_Sugerido', 'Variacion_Bruta_%', 'Accion'] if c in df_para_ia.columns]
    resumen_csv = df_para_ia[cols_ia].to_string(index=False)
    dia_hoy = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"][ahora_arg().weekday()]

    resumen_leaks_ia = "Sin filtraciones recientes registradas."
    if df_filtraciones is not None and not df_filtraciones.empty:
        ult_leaks = df_filtraciones.tail(6).iloc[::-1]
        resumen_leaks_ia = "\n".join(
            f"- [{r.get('Categoria', '')} | {r.get('Impacto_Mercado', '')} | {r.get('Nivel_Confianza', '')}] {r.get('Filtrador', '')}: {r.get('Titular', '')} (Afecta: {r.get('Cartas_O_Medias_Afectadas', '')})"
            for _, r in ult_leaks.iterrows()
        )

    prompt_estrategico = f"""
    Actuá como Trader Profesional de FC 27 operando con BASE EXCLUSIVA FUT.GG ({len(df_nuevo_act):,} cartas con precio activo).
    Hoy es {dia_hoy}. Tax: 5%.
    Filtraciones recientes de X (Radar Leaks):
    {resumen_leaks_ia}
    Datos:
    {resumen_csv}
    Redactá sin tablas '|':
    1. TOP 5 COMPRAS DE FLIPPING & REBOTE (FUT.GG).
    2. TOP 5 VENTAS / TOMA DE GANANCIAS.
    3. ESTRATEGIA DE ROTACIÓN Y CICLO FUT CHAMPIONS PARA HOY ({dia_hoy}).
    """

    reporte_estrategico_ia, _ = llamar_gemini_turbo(prompt_estrategico)
    texto_limpio = f"🤖 *REPORTE ESTRATÉGICO FUT.GG ({dia_hoy})*\n━━━━━━━━━━━━━━━━━━\n{reporte_estrategico_ia.replace('**', '*')}" if reporte_estrategico_ia else "🟢 Escaneo masivo FUT.GG completado."
    enviar_alerta_telegram(texto_limpio)

    df_clubes_cloud_prev = pd.DataFrame()
    if os.path.exists(archivo_excel):
        try:
            df_clubes_cloud_prev = pd.read_excel(archivo_excel, sheet_name="Clubes_Cloud")
        except Exception:
            df_clubes_cloud_prev = pd.DataFrame()

    if modo_elegido not in ["2", "5"] and df_viejo is not None and not df_viejo.empty:
        for col in df_nuevo.columns:
            if col not in df_viejo.columns:
                df_viejo[col] = ""
        df_combinado = pd.concat([df_viejo[df_nuevo.columns], df_nuevo], ignore_index=True)
        df_combinado = _ordenar_historial_cronologico(df_combinado)

        # Compactación inteligente: 48h en alta resolución + 1 cierre diario por carta para días previos
        try:
            corte_48h_dt = ahora_arg() - timedelta(hours=48)
            fechas_dt_comb = pd.to_datetime(df_combinado["Fecha"], errors="coerce")
            df_48h = df_combinado[fechas_dt_comb >= corte_48h_dt].copy()
            df_antiguos = df_combinado[fechas_dt_comb < corte_48h_dt].copy()
            if not df_antiguos.empty:
                df_antiguos["_Dia"] = pd.to_datetime(df_antiguos["Fecha"], errors="coerce").dt.strftime("%Y-%m-%d")
                col_dedup = "Enlace_Optimo" if "Enlace_Optimo" in df_antiguos.columns else "Jugador"
                df_cierres_diarios = df_antiguos.drop_duplicates(subset=["_Dia", col_dedup], keep="last").drop(columns=["_Dia"])
                df_compacto = pd.concat([df_cierres_diarios, df_48h], ignore_index=True)
            else:
                df_compacto = df_48h
        except Exception:
            df_compacto = df_combinado

        df_final = _ordenar_historial_cronologico(df_compacto).tail(25000)
    else:
        df_final = df_nuevo

    try:
        with pd.ExcelWriter(archivo_excel, engine='openpyxl') as writer:
            df_final.to_excel(writer, index=False, sheet_name="Historial_Tendencias")
            pd.DataFrame({"Fecha": [fecha_actual], "Reporte": [texto_limpio], "Oraculo": [oraculo_txt]}).to_excel(writer, index=False, sheet_name="Recomendacion_IA")
            df_cartera.to_excel(writer, index=False, sheet_name="Mi_Cartera")
            df_alertas.to_excel(writer, index=False, sheet_name="Mis_Alertas")
            if not df_pnl_excel.empty:
                df_pnl_excel.to_excel(writer, index=False, sheet_name="Dashboard_Financiero", startrow=0, startcol=0)
            if not df_est_excel.empty:
                df_est_excel.to_excel(writer, index=False, sheet_name="Dashboard_Financiero", startrow=0, startcol=4)
            if not df_fodder.empty:
                df_fodder.to_excel(writer, index=False, sheet_name="Radar_Fodder")
            if not df_evos.empty:
                df_evos.to_excel(writer, index=False, sheet_name="Radar_Evos")
            df_totw_excel = df_totw if (df_totw is not None and not df_totw.empty) else pd.DataFrame(columns=COLUMNAS_RADAR_TOTW)
            df_totw_excel.to_excel(writer, index=False, sheet_name="Radar_TOTW")
            if not df_domino.empty:
                df_domino.to_excel(writer, index=False, sheet_name="Radar_Links_Domino")
            df_filt_excel = df_filtraciones if (df_filtraciones is not None and not df_filtraciones.empty) else pd.DataFrame(columns=COLUMNAS_RADAR_FILTRACIONES)
            df_filt_excel.to_excel(writer, index=False, sheet_name="Radar_Filtraciones")
            if not df_clubes_cloud_prev.empty:
                df_clubes_cloud_prev.to_excel(writer, index=False, sheet_name="Clubes_Cloud")
        formatear_dashboard_financiero_excel(archivo_excel)
    except Exception as e:
        print(f"⚠️ Aviso guardando Excel local: {e}")

    sincronizar_todo_a_google_sheets(
        df_final, fecha_actual, texto_limpio, oraculo_txt,
        df_cartera, df_alertas, df_pnl_excel, df_fodder,
        df_evos, df_totw, df_domino, df_filtraciones=df_filtraciones
    )
    print(f"🏁 ¡Proceso Masivo FUT.GG ({len(datos_finales):,} cartas) completado en {round(time.time() - inicio_tiempo, 1)} segundos!")

# ==========================================
# EJECUCIÓN PRINCIPAL (COMPATIBLE CON GITHUB ACTIONS Y PC)
# ==========================================
if __name__ == "__main__":
    en_github_actions = os.environ.get("GITHUB_ACTIONS") == "true"
    modo_auto = en_github_actions or (len(sys.argv) > 1 and sys.argv[1].lower() == "auto")
    modo_vigilante_auto = len(sys.argv) > 1 and sys.argv[1].lower() == "vigilante"

    if modo_vigilante_auto:
        modo_elegido = "4"
    elif modo_auto:
        modo_elegido = "1"
    else:
        modo_elegido = input("\n👉 Elegí una opción (1, 2, 3, 4 o 5 y Enter). O dejalo en blanco para Vigilante (4): ").strip() or "4"

    if modo_elegido == "4":
        while True:
            ejecutar_ciclo_radar("1", ocultar_navegador=True)
            time.sleep(INTERVALO_VIGILANTE_MIN * 60)
    else:
        ejecutar_ciclo_radar(modo_elegido, ocultar_navegador=modo_auto)
