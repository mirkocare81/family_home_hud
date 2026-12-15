import base64
import csv
import hashlib
import html
import io
import json
import os
import secrets
import sqlite3
import threading
import time as pytime
import uuid
from datetime import date, datetime, time, timedelta
from zoneinfo import ZoneInfo

import folium
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from fpdf import FPDF
from geopy.exc import GeocoderServiceError, GeocoderTimedOut
from geopy.geocoders import Nominatim
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from streamlit_calendar import calendar

# -----------------------------------------------------------------------------
# CONFIGURAZIONE PAGINA
# -----------------------------------------------------------------------------
ICON_FILE_PATH = "vice_family_icon.png"

_page_icon = ICON_FILE_PATH if os.path.exists(ICON_FILE_PATH) else "🌴"

st.set_page_config(
    page_title="VICE FAMILY // Agenda & Missioni",
    page_icon=_page_icon,
    layout="wide",
    initial_sidebar_state="expanded",
)


def inject_home_screen_icon(icon_path: str = ICON_FILE_PATH) -> None:
    """Inietta apple-touch-icon e icon nella pagina padre per l'aggiunta alla schermata Home."""
    if not os.path.exists(icon_path):
        return
    try:
        with open(icon_path, "rb") as f:
            b64_img = base64.b64encode(f.read()).decode("ascii")
        mime_type = (
            "image/jpeg"
            if icon_path.lower().endswith((".jpg", ".jpeg"))
            else "image/png"
        )
        data_uri = f"data:{mime_type};base64,{b64_img}"
        components.html(
            f"""
            <script>
            (function() {{
                const doc = window.parent.document;
                const head = doc.head || doc.getElementsByTagName('head')[0];
                if (!head) return;

                function upsertLink(rel, sizes) {{
                    const selector = sizes
                        ? `link[rel="${{rel}}"][sizes="${{sizes}}"]`
                        : `link[rel="${{rel}}"]`;
                    let el = head.querySelector(selector);
                    if (!el) {{
                        el = doc.createElement('link');
                        el.rel = rel;
                        if (sizes) el.sizes = sizes;
                        head.appendChild(el);
                    }}
                    el.href = "{data_uri}";
                }}

                upsertLink("apple-touch-icon", "180x180");
                upsertLink("apple-touch-icon", "");
                upsertLink("icon", "");
            }})();
            </script>
            """,
            height=0,
            width=0,
        )
    except Exception:
        pass


inject_home_screen_icon()

JSON_DB_PATH = "family_database.json"
SQLITE_DB_PATH = "family_database.sqlite"
GITHUB_SYNC_INTERVAL_SEC = 120  # Ogni 2 minuti
PUSHOVER_MESSAGES_URL = "https://api.pushover.net/1/messages.json"
DEFAULT_TIMEZONE = "Europe/Rome"
DEFAULT_TZ_OFFSET_HOURS = 0

DEFAULT_UI_STYLE = {
    "primary_color": "#ff2a85",     # Rosa neon Vice City
    "secondary_color": "#00f0ff",   # Ciano neon
    "accent_color": "#ff9e00",      # Tramonto ambra
    "glow_intensity": 1.0,          # Moltiplicatore glow (0.0 - 2.5)
    "card_radius": 12,              # Raggio bordi (px)
}

COMMON_TIMEZONES = [
    "Europe/Rome",
    "Europe/London",
    "Europe/Berlin",
    "Europe/Paris",
    "Europe/Madrid",
    "Europe/Zurich",
    "America/New_York",
    "America/Chicago",
    "America/Los_Angeles",
    "America/Sao_Paulo",
    "Asia/Tokyo",
    "UTC",
]

REMINDER_OPTIONS = [
    "Nessun promemoria",
    "5 minuti prima",
    "10 minuti prima",
    "15 minuti prima",
    "30 minuti prima",
    "1 ora prima",
    "2 ore prima",
    "4 ore prima",
    "8 ore prima",
    "12 ore prima",
    "24 ore prima",
    "2 giorni prima",
    "3 giorni prima",
    "5 giorni prima",
    "1 settimana prima",
    "2 settimane prima",
    "3 settimane prima",
    "1 mese prima",
]

REMINDER_DELTAS = {
    "Nessun promemoria": None,
    "5 minuti prima": timedelta(minutes=5),
    "10 minuti prima": timedelta(minutes=10),
    "15 minuti prima": timedelta(minutes=15),
    "30 minuti prima": timedelta(minutes=30),
    "1 ora prima": timedelta(hours=1),
    "2 ore prima": timedelta(hours=2),
    "4 ore prima": timedelta(hours=4),
    "8 ore prima": timedelta(hours=8),
    "12 ore prima": timedelta(hours=12),
    "24 ore prima": timedelta(hours=24),
    "2 giorni prima": timedelta(days=2),
    "3 giorni prima": timedelta(days=3),
    "5 giorni prima": timedelta(days=5),
    "1 settimana prima": timedelta(weeks=1),
    "2 settimane prima": timedelta(weeks=2),
    "3 settimane prima": timedelta(weeks=3),
    "1 mese prima": timedelta(days=30),
}

CATEGORY_STYLES = {
    "Famiglia": {"color": "#ff2a85", "badge": "F"},
    "Scuola / Sport": {"color": "#00f0ff", "badge": "S"},
    "Salute": {"color": "#ff9e00", "badge": "+"},
    "Lavoro / Commissioni": {"color": "#b84dff", "badge": "$"},
    "Evento / Tempo Libero": {"color": "#00ff9d", "badge": "★"},
}

CSV_TEMPLATE_COLUMNS = [
    "title",
    "category",
    "date",
    "start_time",
    "end_time",
    "location",
    "reminder",
    "assigned_to",
    "notes",
    "completed",
    "is_online",
    "meeting_link",
]

DB_IO_LOCK = threading.Lock()


# -----------------------------------------------------------------------------
# SICUREZZA PASSWORD (HASH SHA-256 CON SALT)
# -----------------------------------------------------------------------------
def hash_password(plain_password: str, salt: str | None = None) -> str:
    pwd = str(plain_password or "")
    use_salt = salt or secrets.token_hex(8)
    digest = hashlib.sha256(f"{use_salt}:{pwd}".encode("utf-8")).hexdigest()
    return f"sha256${use_salt}${digest}"


def verify_password(plain_password: str, stored_secret: str) -> bool:
    pwd = str(plain_password or "")
    sec = str(stored_secret or "")
    if not sec:
        return pwd == ""
    if sec.startswith("sha256$"):
        parts = sec.split("$", 2)
        if len(parts) == 3:
            _, salt, expected_hash = parts
            computed = hashlib.sha256(f"{salt}:{pwd}".encode("utf-8")).hexdigest()
            return secrets.compare_digest(computed, expected_hash)
        return False
    return secrets.compare_digest(pwd, sec)


def ensure_hashed_secret(raw_or_hashed: str, default_plain: str = "1234") -> str:
    val = str(raw_or_hashed or "").strip()
    if not val:
        val = default_plain
    if val.startswith("sha256$"):
        return val
    return hash_password(val)


def _hex_to_rgba(hex_color: str, alpha: float) -> str:
    c = str(hex_color or "#ff2a85").strip().lstrip("#")
    if len(c) != 6:
        c = "ff2a85"
    try:
        r = int(c[0:2], 16)
        g = int(c[2:4], 16)
        b = int(c[4:6], 16)
        a = max(0.0, min(1.0, float(alpha)))
        return f"rgba({r}, {g}, {b}, {a:.2f})"
    except ValueError:
        return f"rgba(255, 42, 133, {alpha:.2f})"


def get_family_ui_style(family_obj: dict | None) -> dict:
    base = dict(DEFAULT_UI_STYLE)
    if isinstance(family_obj, dict):
        saved = family_obj.get("ui_style")
        if isinstance(saved, dict):
            for k in ("primary_color", "secondary_color", "accent_color"):
                v = str(saved.get(k) or "").strip()
                if v.startswith("#") and len(v) == 7:
                    base[k] = v
            try:
                base["glow_intensity"] = max(0.0, min(2.5, float(saved.get("glow_intensity", 1.0))))
            except (TypeError, ValueError):
                pass
            try:
                base["card_radius"] = max(2, min(28, int(saved.get("card_radius", 12))))
            except (TypeError, ValueError):
                pass
    return base


# -----------------------------------------------------------------------------
# HELPER FUSO ORARIO FAMIGLIA
# -----------------------------------------------------------------------------
def get_family_timezone_name(family_obj: dict | None) -> str:
    if isinstance(family_obj, dict):
        tz_val = str(family_obj.get("timezone") or "").strip()
        if tz_val:
            try:
                ZoneInfo(tz_val)
                return tz_val
            except Exception:
                pass
    return DEFAULT_TIMEZONE


def get_family_zoneinfo(family_obj: dict | None) -> ZoneInfo:
    return ZoneInfo(get_family_timezone_name(family_obj))


def get_family_tz_offset_hours(family_obj: dict | None) -> int:
    if isinstance(family_obj, dict):
        raw = family_obj.get("timezone_offset_hours", DEFAULT_TZ_OFFSET_HOURS)
        try:
            val = int(raw)
            return max(-12, min(14, val))
        except (TypeError, ValueError):
            pass
    return DEFAULT_TZ_OFFSET_HOURS


def format_family_tz_label(family_obj: dict | None) -> str:
    tz_name = get_family_timezone_name(family_obj)
    offset = get_family_tz_offset_hours(family_obj)
    if offset > 0:
        return f"{tz_name} ({offset:+d}h)"
    if offset < 0:
        return f"{tz_name} ({offset:+d}h)"
    return tz_name


def family_now(family_obj: dict | None) -> datetime:
    base_dt = datetime.now(get_family_zoneinfo(family_obj)).replace(tzinfo=None)
    offset = get_family_tz_offset_hours(family_obj)
    if offset:
        base_dt = base_dt + timedelta(hours=offset)
    return base_dt


# -----------------------------------------------------------------------------
# LETTURA SEGRETI (ST.SECRETS / AMBIENTE) & SANITIZZAZIONE JSON
# -----------------------------------------------------------------------------
def _read_secret(section: str, key: str, env_keys: list[str] | None = None, default: str = "") -> str:
    try:
        if section and section in st.secrets and key in st.secrets[section]:
            val = str(st.secrets[section][key] or "").strip()
            if val:
                return val
        if key in st.secrets:
            val = str(st.secrets[key] or "").strip()
            if val:
                return val
    except Exception:
        pass

    for ek in (env_keys or []):
        val = str(os.environ.get(ek, "") or "").strip()
        if val:
            return val
    return default


def get_resolved_github_token(gh_cfg: dict | None = None) -> str:
    sec_tok = _read_secret("github_sync", "token", ["GITHUB_TOKEN", "GH_TOKEN"], "")
    if sec_tok:
        return sec_tok
    if isinstance(gh_cfg, dict):
        return str(gh_cfg.get("token") or "").strip()
    return ""


def get_resolved_pushover_credentials(po_cfg: dict | None = None) -> tuple[str, str]:
    api_token = _read_secret("pushover", "api_token", ["PUSHOVER_API_TOKEN"], "")
    if not api_token and isinstance(po_cfg, dict):
        api_token = str(po_cfg.get("api_token") or "").strip()

    default_user_key = _read_secret("pushover", "default_user_key", ["PUSHOVER_USER_KEY"], "")
    if not default_user_key and isinstance(po_cfg, dict):
        default_user_key = str(po_cfg.get("default_user_key") or "").strip()

    return api_token, default_user_key


def _sanitize_secrets_for_disk(data: dict) -> dict:
    """Rimuove token sensibili in chiaro prima di scrivere su disco o sincronizzare su GitHub."""
    clean = json.loads(json.dumps(data, ensure_ascii=False))
    gh = clean.get("github_sync")
    if isinstance(gh, dict):
        gh["token"] = ""
    for _, fam in clean.get("families", {}).items():
        po = fam.get("pushover_config")
        if isinstance(po, dict):
            po["api_token"] = ""
    return clean


# -----------------------------------------------------------------------------
# PUSHOVER CLIENT
# -----------------------------------------------------------------------------
def send_pushover_notification(
    message: str,
    user_key: str,
    api_token: str,
    title: str = "VICE FAMILY",
    priority: int = 0,
    url: str = "",
    url_title: str = "",
) -> tuple[bool, str]:
    token = str(api_token or "").strip()
    target_user = str(user_key or "").strip()
    if not token:
        return False, "Pushover API token mancante (imposta PUSHOVER_API_TOKEN, st.secrets o il pannello)."
    if not target_user:
        return False, "Pushover user/group key mancante."
    if not str(message or "").strip():
        return False, "Messaggio vuoto."

    payload = {
        "token": token,
        "user": target_user,
        "title": str(title or "VICE FAMILY")[:250],
        "message": str(message)[:1024],
        "priority": int(priority),
    }
    if url.strip():
        payload["url"] = url.strip()[:512]
        if url_title.strip():
            payload["url_title"] = url_title.strip()[:100]

    try:
        resp = requests.post(PUSHOVER_MESSAGES_URL, data=payload, timeout=10)
        body = resp.json() if resp.content else {}
        if resp.status_code == 200 and int(body.get("status", 0)) == 1:
            return True, "Notifica Pushover inviata"
        errors = body.get("errors")
        if isinstance(errors, list) and errors:
            return False, f"Pushover: {', '.join(str(e) for e in errors)}"
        return False, f"Errore Pushover HTTP {resp.status_code}"
    except requests.RequestException as exc:
        return False, f"Errore di rete Pushover: {exc}"


# -----------------------------------------------------------------------------
# CONFIGURAZIONE GITHUB & SINCRONIZZAZIONE (MANUALE + BACKGROUND 2 MIN)
# -----------------------------------------------------------------------------
def default_github_config() -> dict:
    resolved_token = get_resolved_github_token({})
    return {
        "enabled": bool(resolved_token),
        "auto_sync_enabled": True,
        "token": resolved_token,
        "owner": _read_secret("github_sync", "owner", ["GITHUB_OWNER"], ""),
        "repo": _read_secret("github_sync", "repo", ["GITHUB_REPO"], ""),
        "path": _read_secret("github_sync", "path", ["GITHUB_PATH"], JSON_DB_PATH) or JSON_DB_PATH,
        "branch": _read_secret("github_sync", "branch", ["GITHUB_BRANCH"], "main") or "main",
        "last_sync": "",
        "last_sync_mode": "",
        "last_sync_status": "",
    }


def push_json_to_github(gh_cfg: dict, mode: str = "manuale") -> tuple[bool, str]:
    """Carica o aggiorna family_database.json (senza token in chiaro) su GitHub."""
    token = get_resolved_github_token(gh_cfg)
    owner = (gh_cfg.get("owner") or "").strip()
    repo = (gh_cfg.get("repo") or "").strip()
    path = (gh_cfg.get("path") or JSON_DB_PATH).strip().lstrip("/")
    branch = (gh_cfg.get("branch") or "main").strip() or "main"

    if not token or not owner or not repo:
        return False, "Configura Token GitHub (in ambiente/secrets o pannello), Owner e Repo."

    with DB_IO_LOCK:
        if not os.path.exists(JSON_DB_PATH):
            return False, f"File locale {JSON_DB_PATH} non trovato."
        with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
            disk_obj = json.load(f)

    sanitized_obj = _sanitize_secrets_for_disk(disk_obj)
    raw_content = json.dumps(sanitized_obj, indent=2, ensure_ascii=False)

    api_url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }

    sha = None
    try:
        get_resp = requests.get(api_url, headers=headers, params={"ref": branch}, timeout=12)
        if get_resp.status_code == 200:
            sha = get_resp.json().get("sha")
        elif get_resp.status_code not in (404,):
            err = get_resp.json().get("message") if get_resp.content else f"HTTP {get_resp.status_code}"
            return False, f"Errore lettura file su GitHub: {err}"
    except requests.RequestException as exc:
        return False, f"Errore di rete su GitHub (GET): {exc}"

    encoded_content = base64.b64encode(raw_content.encode("utf-8")).decode("ascii")
    payload = {
        "message": f"Sync {path} ({mode}) - {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "content": encoded_content,
        "branch": branch,
    }
    if sha:
        payload["sha"] = sha

    try:
        put_resp = requests.put(api_url, headers=headers, json=payload, timeout=15)
        data = put_resp.json() if put_resp.content else {}
        if put_resp.status_code in (200, 201):
            commit_sha = (data.get("commit") or {}).get("sha", "")[:7]
            return True, f"Sincronizzato su GitHub ({commit_sha or 'OK'})"
        err_msg = data.get("message") or f"HTTP {put_resp.status_code}"
        return False, f"Errore salvataggio su GitHub: {err_msg}"
    except requests.RequestException as exc:
        return False, f"Errore di rete su GitHub (PUT): {exc}"


# -----------------------------------------------------------------------------
# PERSISTENZA JSON + SQLITE
# -----------------------------------------------------------------------------
def _build_default_family_entry(
    password_plain: str = "vice2026",
    timezone_name: str = DEFAULT_TIMEZONE,
    members_seed: list[dict] | None = None,
    appointments_seed: list[dict] | None = None,
) -> dict:
    default_po_token, default_po_user = get_resolved_pushover_credentials({})
    if members_seed is None:
        members_seed = [
            {
                "name": "Mirko",
                "role": "Admin",
                "color": "#00f0ff",
                "icon": "M",
                "pushover_user_key": "",
                "password_hash": hash_password("mirko2026"),
            },
            {
                "name": "Elena",
                "role": "Membro",
                "color": "#ff2a85",
                "icon": "E",
                "pushover_user_key": "",
                "password_hash": hash_password("elena2026"),
            },
            {
                "name": "Leo",
                "role": "Membro",
                "color": "#ff9e00",
                "icon": "L",
                "pushover_user_key": "",
                "password_hash": hash_password("leo2026"),
            },
        ]
    if appointments_seed is None:
        appointments_seed = [
            {
                "id": "MIS-1001",
                "title": "Visita Dentistica Leo",
                "category": "Salute",
                "date": str(date.today() + timedelta(days=1)),
                "start_time": "16:30",
                "end_time": "17:30",
                "location": "Piazza della Loggia, Brescia",
                "lat": 45.5398,
                "lon": 10.2191,
                "is_online": False,
                "meeting_link": "",
                "reminder": "1 ora prima",
                "assigned_to": ["Mirko", "Elena", "Leo"],
                "notes": "Portare tessera sanitaria e radiografia precedente.",
                "completed": False,
                "push_last_sent": "",
                "reminder_push_sent": {},
            }
        ]
    return {
        "password": ensure_hashed_secret(password_plain, "vice2026"),
        "timezone": timezone_name,
        "timezone_offset_hours": DEFAULT_TZ_OFFSET_HOURS,
        "ui_style": dict(DEFAULT_UI_STYLE),
        "pushover_config": {
            "api_token": default_po_token,
            "default_user_key": default_po_user,
            "priority": 0,
        },
        "meeting_links": [
            {
                "label": "Google Meet Famiglia",
                "url": "https://meet.google.com/new",
            },
            {
                "label": "Zoom Stanza Principale",
                "url": "https://zoom.us/j/1234567890",
            },
        ],
        "members": members_seed,
        "appointments": appointments_seed,
    }


def default_db() -> dict:
    return {
        "github_sync": default_github_config(),
        "families": {
            "Famiglia Rossi": _build_default_family_entry("vice2026"),
        },
    }


def sync_sqlite(data: dict) -> None:
    conn = sqlite3.connect(SQLITE_DB_PATH)
    cur = conn.cursor()
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS families (
            family_name TEXT PRIMARY KEY,
            password TEXT NOT NULL,
            members_json TEXT NOT NULL
        )
        """
    )
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS appointments (
            id TEXT PRIMARY KEY,
            family_name TEXT NOT NULL,
            title TEXT NOT NULL,
            category TEXT,
            date TEXT,
            start_time TEXT,
            end_time TEXT,
            location TEXT,
            lat REAL,
            lon REAL,
            reminder TEXT,
            assigned_json TEXT,
            notes TEXT,
            completed INTEGER
        )
        """
    )
    cur.execute("DELETE FROM families")
    cur.execute("DELETE FROM appointments")
    for fam_name, fam_data in data.get("families", {}).items():
        cur.execute(
            "INSERT INTO families (family_name, password, members_json) VALUES (?, ?, ?)",
            (
                fam_name,
                fam_data.get("password", ""),
                json.dumps(fam_data.get("members", []), ensure_ascii=False),
            ),
        )
        for app_item in fam_data.get("appointments", []):
            cur.execute(
                """
                INSERT INTO appointments
                (id, family_name, title, category, date, start_time, end_time, location, lat, lon, reminder, assigned_json, notes, completed)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    app_item.get("id"),
                    fam_name,
                    app_item.get("title"),
                    app_item.get("category"),
                    app_item.get("date"),
                    app_item.get("start_time"),
                    app_item.get("end_time"),
                    app_item.get("location"),
                    app_item.get("lat"),
                    app_item.get("lon"),
                    app_item.get("reminder"),
                    json.dumps(app_item.get("assigned_to", []), ensure_ascii=False),
                    app_item.get("notes", ""),
                    1 if app_item.get("completed") else 0,
                ),
            )
    conn.commit()
    conn.close()


def _normalize_db_structure(data: dict) -> dict:
    base_gh = default_github_config()
    gh_saved = data.get("github_sync") or {}
    merged_gh = {**base_gh, **{k: v for k, v in gh_saved.items() if v is not None}}
    merged_gh["token"] = get_resolved_github_token(merged_gh)
    data["github_sync"] = merged_gh

    if not data.get("families"):
        data["families"] = {"Famiglia Rossi": _build_default_family_entry("vice2026")}

    for _, fam in data.get("families", {}).items():
        fam["password"] = ensure_hashed_secret(fam.get("password", ""), "vice2026")
        fam["timezone"] = get_family_timezone_name(fam)
        fam["timezone_offset_hours"] = get_family_tz_offset_hours(fam)
        fam["ui_style"] = get_family_ui_style(fam)

        po_saved = fam.get("pushover_config") or {}
        res_tok, res_user = get_resolved_pushover_credentials(po_saved)
        try:
            prio_val = int(po_saved.get("priority", 0))
            if prio_val not in (-2, -1, 0, 1):
                prio_val = 0
        except (TypeError, ValueError):
            prio_val = 0

        fam["pushover_config"] = {
            "api_token": res_tok,
            "default_user_key": res_user,
            "priority": prio_val,
        }
        fam.pop("whatsapp_config", None)

        fam.setdefault("meeting_links", [])
        clean_links = []
        for item in fam.get("meeting_links", []):
            if isinstance(item, dict) and str(item.get("url") or "").strip():
                url_str = str(item.get("url")).strip()
                lbl_str = str(item.get("label") or "").strip() or url_str
                clean_links.append({"label": lbl_str, "url": url_str})
            elif isinstance(item, str) and item.strip():
                clean_links.append({"label": item.strip(), "url": item.strip()})
        fam["meeting_links"] = clean_links

        for m in fam.get("members", []):
            m.setdefault("pushover_user_key", "")
            m.pop("phone", None)
            raw_mpwd = str(m.get("password_hash") or m.get("password") or "").strip()
            if not raw_mpwd:
                raw_mpwd = f"{str(m.get('name', 'utente')).lower().replace(' ', '')}2026"
            m["password_hash"] = ensure_hashed_secret(raw_mpwd, "utente2026")
            m.pop("password", None)

        for ap in fam.get("appointments", []):
            ap.setdefault("push_last_sent", ap.get("wa_last_sent", ""))
            ap.pop("wa_last_sent", None)
            ap.setdefault("is_online", False)
            ap.setdefault("meeting_link", "")
            raw_sent_map = ap.get("reminder_push_sent")
            ap["reminder_push_sent"] = dict(raw_sent_map) if isinstance(raw_sent_map, dict) else {}
    return data


def load_db() -> dict:
    with DB_IO_LOCK:
        if not os.path.exists(JSON_DB_PATH):
            data = default_db()
            disk_payload = _sanitize_secrets_for_disk(data)
            with open(JSON_DB_PATH, "w", encoding="utf-8") as f:
                json.dump(disk_payload, f, indent=2, ensure_ascii=False)
            sync_sqlite(data)
            return data

        try:
            with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
                raw_text = f.read()
            if not raw_text.strip():
                raise ValueError("File family_database.json vuoto")
            data = json.loads(raw_text)
            if not isinstance(data, dict):
                raise ValueError("Struttura JSON non valida")
        except Exception:
            corrupt_backup = f"{JSON_DB_PATH}.corrupt.{int(pytime.time())}.bak"
            try:
                os.replace(JSON_DB_PATH, corrupt_backup)
            except OSError:
                pass
            data = default_db()
            disk_payload = _sanitize_secrets_for_disk(data)
            with open(JSON_DB_PATH, "w", encoding="utf-8") as f:
                json.dump(disk_payload, f, indent=2, ensure_ascii=False)
            sync_sqlite(data)
            return data

    return _normalize_db_structure(data)


def save_db(data: dict) -> None:
    _normalize_db_structure(data)
    disk_payload = _sanitize_secrets_for_disk(data)
    with DB_IO_LOCK:
        with open(JSON_DB_PATH, "w", encoding="utf-8") as f:
            json.dump(disk_payload, f, indent=2, ensure_ascii=False)
        sync_sqlite(data)


def record_github_sync_result(mode: str, ok: bool, detail: str) -> str:
    stamp = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    with DB_IO_LOCK:
        try:
            with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
                disk_data = json.load(f)
        except Exception:
            disk_data = {}
        gh = disk_data.setdefault("github_sync", default_github_config())
        gh["last_sync"] = stamp
        gh["last_sync_mode"] = mode
        gh["last_sync_status"] = ("OK — " if ok else "ERRORE — ") + detail
        disk_clean = _sanitize_secrets_for_disk(disk_data)
        try:
            with open(JSON_DB_PATH, "w", encoding="utf-8") as f:
                json.dump(disk_clean, f, indent=2, ensure_ascii=False)
        except Exception:
            pass

    if "db" in st.session_state and isinstance(st.session_state.db, dict):
        st.session_state.db.setdefault("github_sync", {}).update(
            {
                "last_sync": stamp,
                "last_sync_mode": mode,
                "last_sync_status": ("OK — " if ok else "ERRORE — ") + detail,
            }
        )
    return stamp


# -----------------------------------------------------------------------------
# THREAD IN BACKGROUND OGNI 2 MINUTI (120 SECONDI)
# -----------------------------------------------------------------------------
@st.cache_resource
def _start_background_github_sync_worker() -> dict:
    state = {
        "started_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
    }

    def _worker_loop():
        while True:
            pytime.sleep(GITHUB_SYNC_INTERVAL_SEC)
            try:
                with DB_IO_LOCK:
                    if not os.path.exists(JSON_DB_PATH):
                        continue
                    with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
                        current_data = json.load(f)
                gh_cfg = current_data.get("github_sync") or {}
                if gh_cfg.get("enabled") and gh_cfg.get("auto_sync_enabled", True):
                    ok, info = push_json_to_github(gh_cfg, mode="automatica (2 min)")
                    record_github_sync_result("automatica (2 min)", ok, info)
            except Exception:
                continue

    t = threading.Thread(target=_worker_loop, name="vice-family-gh-sync-2m", daemon=True)
    t.start()
    return state


_start_background_github_sync_worker()


# -----------------------------------------------------------------------------
# GEOCODIFICA LUOGO (GRATUITA CON NOMINATIM, NESSUNA API KEY RICHIESTA)
# -----------------------------------------------------------------------------
@st.cache_data(show_spinner=False, ttl=3600)
def geocode_address(address: str):
    if not address or not address.strip():
        return None, None
    try:
        geolocator = Nominatim(user_agent=f"vice_family_agenda_{uuid.uuid4().hex[:8]}")
        loc = geolocator.geocode(address.strip(), timeout=8)
        if loc:
            return float(loc.latitude), float(loc.longitude)
    except (GeocoderTimedOut, GeocoderServiceError, Exception):
        pass
    return None, None


# -----------------------------------------------------------------------------
# MAPPA NEURALE RIEPILOGO MEETING ONLINE (STILE GTA VI / VICE CITY)
# -----------------------------------------------------------------------------
def render_meeting_link_html(meeting_link: str, is_completed: bool, secondary_color: str) -> str:
    clean_link = str(meeting_link or "").strip()
    if not clean_link:
        return ""
    safe_link = html.escape(clean_link)
    if is_completed:
        return (
            f' &nbsp;|&nbsp; <span style="color:#9ca3af; font-weight:600; '
            f'text-decoration:none; cursor:not-allowed;">'
            f'🔗 Link disattivato ({safe_link})</span>'
        )
    return (
        f' &nbsp;|&nbsp; 🔗 <a href="{safe_link}" target="_blank" rel="noopener noreferrer" '
        f'style="color:{html.escape(secondary_color)}; font-weight:700;">Apri chiamata</a>'
    )


def render_neural_map_box(
    online_items: list[dict],
    members_list: list[dict],
    ui_style: dict | None = None,
    height: int = 450,
) -> None:
    """Mostra il grafo neurale dei soli meeting online non completati e i membri assegnati."""
    active_online = [ap for ap in online_items if not bool(ap.get("completed"))]

    st_cfg = get_family_ui_style(
        ui_style if isinstance(ui_style, dict) and "primary_color" in ui_style else {"ui_style": ui_style or {}}
    )
    c_prim = st_cfg["primary_color"]
    c_sec = st_cfg["secondary_color"]
    c_acc = st_cfg["accent_color"]
    glow = st_cfg["glow_intensity"]
    rad = st_cfg["card_radius"]

    glow_px_outer = round(22 * glow)
    glow_px_inner = round(16 * glow)
    glow_op_outer = min(0.85, 0.32 * glow)
    glow_op_inner = min(0.75, 0.16 * glow)

    member_color_map = {m.get("name"): m.get("color", c_sec) for m in members_list}

    svg_w = 520
    svg_h = 330
    hub_x, hub_y = 95, svg_h / 2.0

    count = len(active_online)
    meeting_nodes = []
    for idx, ap in enumerate(active_online):
        if count == 1:
            ny = svg_h / 2.0
        else:
            margin_y = 46.0
            usable_h = svg_h - 2 * margin_y
            ny = margin_y + (usable_h * idx / (count - 1))
        nx = 295.0
        cat_color = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": c_prim})["color"]
        meeting_nodes.append({
            "ap": ap,
            "x": nx,
            "y": ny,
            "color": cat_color,
        })

    assigned_members_ordered = []
    for m in meeting_nodes:
        for person in m["ap"].get("assigned_to", []):
            if person not in assigned_members_ordered:
                assigned_members_ordered.append(person)

    member_nodes = []
    m_count = len(assigned_members_ordered)
    for m_idx, person in enumerate(assigned_members_ordered):
        if m_count == 1:
            my = svg_h / 2.0
        else:
            m_margin = 42.0
            m_usable = svg_h - 2 * m_margin
            my = m_margin + (m_usable * m_idx / (m_count - 1))
        mx = 458.0
        member_nodes.append({
            "name": person,
            "x": mx,
            "y": my,
            "color": member_color_map.get(person, c_acc),
        })

    member_pos_map = {mn["name"]: (mn["x"], mn["y"], mn["color"]) for mn in member_nodes}

    edges_svg = [
        f"""
        <defs>
            <linearGradient id="viceBeamGrad" x1="0%" y1="0%" x2="100%" y2="0%">
                <stop offset="0%" stop-color="{c_prim}" />
                <stop offset="55%" stop-color="{c_acc}" />
                <stop offset="100%" stop-color="{c_sec}" />
            </linearGradient>
        </defs>
        """
    ]
    for mn in meeting_nodes:
        c1x = (hub_x + mn["x"]) / 2.0
        path_d = f"M {hub_x:.1f} {hub_y:.1f} C {c1x:.1f} {hub_y:.1f}, {c1x:.1f} {mn['y']:.1f}, {mn['x']:.1f} {mn['y']:.1f}"
        edges_svg.append(
            f'<path d="{path_d}" fill="none" stroke="url(#viceBeamGrad)" stroke-width="2.6" stroke-opacity="0.88" />'
        )
        for person in mn["ap"].get("assigned_to", []):
            if person in member_pos_map:
                px, py, pcol = member_pos_map[person]
                c2x = (mn["x"] + px) / 2.0
                p2_d = f"M {mn['x']:.1f} {mn['y']:.1f} C {c2x:.1f} {mn['y']:.1f}, {c2x:.1f} {py:.1f}, {px:.1f} {py:.1f}"
                edges_svg.append(
                    f'<path d="{p2_d}" fill="none" stroke="{pcol}" stroke-width="1.8" stroke-dasharray="5,3" stroke-opacity="0.82" />'
                )

    nodes_svg = [
        f'<g>'
        f'<circle cx="{hub_x:.1f}" cy="{hub_y:.1f}" r="36" fill="none" stroke="{c_prim}" stroke-width="1.4" stroke-dasharray="4,3" stroke-opacity="0.7" />'
        f'<circle cx="{hub_x:.1f}" cy="{hub_y:.1f}" r="31" fill="#18082e" stroke="{c_sec}" stroke-width="3" />'
        f'<text x="{hub_x:.1f}" y="{hub_y - 3:.1f}" text-anchor="middle" fill="{c_prim}" font-size="9.5" font-weight="bold">VICE HUB</text>'
        f'<text x="{hub_x:.1f}" y="{hub_y + 10:.1f}" text-anchor="middle" fill="{c_sec}" font-size="11" font-weight="bold">CALL ({count})</text>'
        f'</g>'
    ]

    for mn in meeting_nodes:
        ap = mn["ap"]
        short_title = html.escape(str(ap.get("title", "Meeting"))[:18])
        time_tag = html.escape(f"{ap.get('date', '')[5:]} {ap.get('start_time', '')}")
        nodes_svg.append(
            f'<g>'
            f'<circle cx="{mn["x"]:.1f}" cy="{mn["y"]:.1f}" r="18" fill="#140726" stroke="{mn["color"]}" stroke-width="2.8" />'
            f'<circle cx="{mn["x"]:.1f}" cy="{mn["y"]:.1f}" r="6" fill="{c_acc}" />'
            f'<text x="{mn["x"]:.1f}" y="{mn["y"] - 23:.1f}" text-anchor="middle" fill="#ffffff" font-size="10" font-weight="bold">{short_title}</text>'
            f'<text x="{mn["x"]:.1f}" y="{mn["y"] + 31:.1f}" text-anchor="middle" fill="{c_acc}" font-size="9">{time_tag}</text>'
            f'</g>'
        )

    for mem in member_nodes:
        p_esc = html.escape(mem["name"][:12])
        nodes_svg.append(
            f'<g>'
            f'<circle cx="{mem["x"]:.1f}" cy="{mem["y"]:.1f}" r="14" fill="#18092e" stroke="{mem["color"]}" stroke-width="2.2" />'
            f'<text x="{mem["x"]:.1f}" y="{mem["y"] + 26:.1f}" text-anchor="middle" fill="{mem["color"]}" font-size="9.5" font-weight="bold">{p_esc}</text>'
            f'</g>'
        )

    summary_cards_html = []
    if not active_online:
        summary_cards_html.append(
            '<div style="color:#d6ccf5; font-size:0.84rem; padding:10px; text-align:center;">'
            'Nessun meeting online attivo con i filtri attivi.'
            '</div>'
        )
    else:
        for ap in active_online:
            try:
                d_it = datetime.strptime(ap.get("date", ""), "%Y-%m-%d").strftime("%d/%m/%Y")
            except Exception:
                d_it = ap.get("date", "")
            t_esc = html.escape(ap.get("title", ""))
            cat_esc = html.escape(ap.get("category", "Famiglia"))
            cat_col = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": c_prim})["color"]
            lnk = str(ap.get("meeting_link") or "").strip()
            lnk_html = (
                f'<a href="{html.escape(lnk)}" target="_blank" style="color:{c_sec}; text-decoration:none; font-weight:800;">🔗 ENTRA CALL</a>'
                if lnk
                else f'<span style="color:{c_acc};">Senza link</span>'
            )
            who_esc = html.escape(", ".join(ap.get("assigned_to", [])))
            summary_cards_html.append(
                f'<div style="background:linear-gradient(90deg, {_hex_to_rgba(c_prim, 0.12)}, {_hex_to_rgba(c_sec, 0.10)}); '
                f'border-left:3px solid {cat_col}; border-top:1px solid {_hex_to_rgba(c_prim, 0.30)}; '
                f'border-right:1px solid {_hex_to_rgba(c_sec, 0.25)}; border-bottom:1px solid {_hex_to_rgba(c_acc, 0.25)}; '
                f'border-radius:{max(4, rad - 3)}px; padding:7px 10px; margin-bottom:6px; font-size:0.82rem;">'
                f'<div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">'
                f'<b style="color:#fff;">🌐 {t_esc} <span style="color:{cat_col}; font-size:0.72rem;">[{cat_esc}]</span></b>'
                f'{lnk_html}'
                f'</div>'
                f'<div style="color:#e6dcff; font-size:0.76rem; margin-top:2px;">'
                f'{d_it} · <span style="color:{c_acc};">{html.escape(ap.get("start_time", ""))}-{html.escape(ap.get("end_time", ""))}</span> · 👥 {who_esc}'
                f'</div>'
                f'</div>'
            )

    full_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <meta charset="utf-8">
    <style>
        html, body {{
            margin: 0;
            padding: 0;
            background: #090414;
            color: #f8f7ff;
            font-family: 'Segoe UI', Arial, sans-serif;
            height: 100%;
            box-sizing: border-box;
        }}
        .neural-panel {{
            height: 100%;
            background: radial-gradient(circle at 15% 20%, {_hex_to_rgba(c_prim, 0.24)}, transparent 46%),
                        radial-gradient(circle at 88% 22%, {_hex_to_rgba(c_sec, 0.20)}, transparent 44%),
                        radial-gradient(circle at 55% 92%, {_hex_to_rgba(c_acc, 0.18)}, transparent 50%),
                        linear-gradient(155deg, #0b0518 0%, #16092e 55%, #090414 100%);
            border: 2px solid {c_prim};
            box-shadow: 0 0 {glow_px_outer}px {_hex_to_rgba(c_prim, glow_op_outer)}, inset 0 0 {glow_px_inner}px {_hex_to_rgba(c_sec, glow_op_inner)};
            border-radius: {rad}px;
            padding: 10px 12px;
            box-sizing: border-box;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
            overflow-y: auto;
        }}
        .neural-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            border-bottom: 1px solid {_hex_to_rgba(c_prim, 0.38)};
            padding-bottom: 6px;
            margin-bottom: 6px;
        }}
        .neural-title {{
            font-size: 0.85rem;
            font-weight: 800;
            letter-spacing: 1.1px;
            text-transform: uppercase;
            background: linear-gradient(90deg, {c_prim}, {c_acc}, {c_sec});
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }}
        .neural-badge {{
            background: {_hex_to_rgba(c_sec, 0.16)};
            border: 1px solid {c_sec};
            color: {c_sec};
            border-radius: 999px;
            padding: 2px 8px;
            font-size: 0.72rem;
            font-weight: 800;
        }}
        svg.neural-svg {{
            width: 100%;
            height: 215px;
            display: block;
            background: radial-gradient(circle at 50% 50%, {_hex_to_rgba(c_prim, 0.08)}, rgba(7, 3, 16, 0.88));
            border-radius: {max(4, rad - 4)}px;
            border: 1px solid {_hex_to_rgba(c_sec, 0.28)};
        }}
        .neural-list {{
            margin-top: 8px;
            max-height: 165px;
            overflow-y: auto;
        }}
    </style>
    </head>
    <body>
        <div class="neural-panel">
            <div>
                <div class="neural-header">
                    <span class="neural-title">🧠 VICE LINK // Mappa Neurale Online</span>
                    <span class="neural-badge">{count} CALL ATTIVE</span>
                </div>
                <svg class="neural-svg" viewBox="0 0 {svg_w} {svg_h}" preserveAspectRatio="xMidYMid meet">
                    {''.join(edges_svg)}
                    {''.join(nodes_svg)}
                </svg>
            </div>
            <div class="neural-list">
                {''.join(summary_cards_html)}
            </div>
        </div>
    </body>
    </html>
    """
    components.html(full_html, height=height, scrolling=False)


# -----------------------------------------------------------------------------
# GESTIONE LINK MEETING ONLINE VIA CSV
# -----------------------------------------------------------------------------
def generate_meeting_links_csv_template_bytes() -> bytes:
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";")
    writer.writerow(["label", "url"])
    writer.writerow(["Google Meet Scuola", "https://meet.google.com/abc-defg-hij"])
    writer.writerow(["Teams Riunione Lavoro", "https://teams.microsoft.com/l/meetup-join/esempio"])
    writer.writerow(["Zoom Lezione Lingua", "https://zoom.us/j/9876543210"])
    return buf.getvalue().encode("utf-8-sig")


def import_meeting_links_from_csv(uploaded_file, family_obj: dict) -> tuple[int, list[str]]:
    raw_bytes = uploaded_file.getvalue()
    text = None
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        return 0, ["Impossibile decodificare il file CSV (usa codifica UTF-8)."]

    sample = text[:2048]
    delimiter = ";" if sample.count(";") >= sample.count(",") else ","
    reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)

    if not reader.fieldnames:
        return 0, ["Il file CSV è vuoto o privo di intestazioni."]

    norm_headers = {h.strip().lower(): h for h in reader.fieldnames if h}
    url_key = norm_headers.get("url") or norm_headers.get("link") or norm_headers.get("meeting_link")
    label_key = norm_headers.get("label") or norm_headers.get("nome") or norm_headers.get("name") or norm_headers.get("titolo")

    if not url_key:
        return 0, ["Colonna obbligatoria mancante: usa 'url' oppure 'link' nel CSV."]

    existing_links = family_obj.setdefault("meeting_links", [])
    existing_urls = {str(x.get("url", "")).strip().lower() for x in existing_links}

    added = 0
    errors = []
    for row_idx, row in enumerate(reader, start=2):
        raw_url = str(row.get(url_key, "") or "").strip()
        raw_label = str(row.get(label_key, "") or "").strip() if label_key else ""
        if not raw_url and not raw_label:
            continue
        if not raw_url:
            errors.append(f"Riga {row_idx}: link mancante.")
            continue
        if not (raw_url.startswith("http://") or raw_url.startswith("https://")):
            errors.append(f"Riga {row_idx} ('{raw_url}'): il link deve iniziare con http:// o https://.")
            continue
        if raw_url.lower() in existing_urls:
            continue

        existing_links.append(
            {
                "label": raw_label or raw_url,
                "url": raw_url,
            }
        )
        existing_urls.add(raw_url.lower())
        added += 1

    return added, errors


# -----------------------------------------------------------------------------
# ESPORTAZIONE EXCEL / PDF & IMPORTAZIONE TEMPLATE CSV EVENTI
# -----------------------------------------------------------------------------
def _appointments_to_export_rows(appointments_list: list) -> list[dict]:
    rows = []
    for ap in appointments_list:
        try:
            date_it = datetime.strptime(ap.get("date", ""), "%Y-%m-%d").strftime("%d/%m/%Y")
        except Exception:
            date_it = ap.get("date", "")
        is_online = bool(ap.get("is_online"))
        location_display = "Meeting Online" if is_online else ap.get("location", "")
        rows.append(
            {
                "ID": ap.get("id", ""),
                "Data": date_it,
                "Inizio": ap.get("start_time", ""),
                "Fine": ap.get("end_time", ""),
                "Categoria": ap.get("category", ""),
                "Titolo": ap.get("title", ""),
                "Modalità": "Online" if is_online else "In presenza",
                "Luogo": location_display,
                "Link Chiamata": ap.get("meeting_link", ""),
                "Assegnati": ", ".join(ap.get("assigned_to", [])),
                "Promemoria": ap.get("reminder", ""),
                "Stato": "Completata" if ap.get("completed") else "Attiva",
                "Note": ap.get("notes", ""),
            }
        )
    return rows


def build_events_excel_bytes(appointments_list: list, family_name: str) -> bytes:
    rows = _appointments_to_export_rows(appointments_list)
    df = pd.DataFrame(
        rows,
        columns=[
            "ID",
            "Data",
            "Inizio",
            "Fine",
            "Categoria",
            "Titolo",
            "Modalità",
            "Luogo",
            "Link Chiamata",
            "Assegnati",
            "Promemoria",
            "Stato",
            "Note",
        ],
    )
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        sheet_name = "Missioni_Eventi"
        df.to_excel(writer, index=False, sheet_name=sheet_name, startrow=2)
        ws = writer.sheets[sheet_name]

        ws["A1"] = f"VICE FAMILY — Registro Eventi ({family_name})"
        ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1F1135")
        ws["A2"] = f"Esportato il {datetime.now().strftime('%d/%m/%Y %H:%M')} — Totale eventi: {len(rows)}"
        ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="555555")

        header_fill = PatternFill(start_color="241445", end_color="241445", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        zebra_fill = PatternFill(start_color="F6F4FA", end_color="F6F4FA", fill_type="solid")

        for col_idx in range(1, len(df.columns) + 1):
            cell = ws.cell(row=3, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        for row_idx in range(4, 4 + len(df)):
            for col_idx in range(1, len(df.columns) + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.alignment = Alignment(vertical="top", wrap_text=True)
                if row_idx % 2 == 1:
                    c.fill = zebra_fill

        for col_idx, col_name in enumerate(df.columns, start=1):
            max_len = max(
                [len(str(col_name))] + [len(str(val)) for val in df[col_name].tolist()]
            )
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 42)

        ws.freeze_panes = "A4"

    return output.getvalue()


def _pdf_safe_text(val: str) -> str:
    """Converte caratteri non Latin-1 (es. emoji o virgolette tipografiche) per FPDF standard."""
    if val is None:
        return ""
    s = str(val).replace("’", "'").replace("‘", "'").replace("“", '"').replace("”", '"').replace("—", "-")
    return s.encode("latin-1", "replace").decode("latin-1")


def build_events_pdf_bytes(appointments_list: list, family_name: str, active_user: str) -> bytes:
    rows = _appointments_to_export_rows(appointments_list)
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    pdf.set_fill_color(24, 14, 48)
    pdf.rect(10, 10, 277, 18, style="F")
    pdf.set_xy(14, 13)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 6, _pdf_safe_text(f"VICE FAMILY // Lista Eventi & Missioni - {family_name}"), ln=True)
    pdf.set_x(14)
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(190, 235, 255)
    pdf.cell(
        0,
        5,
        _pdf_safe_text(
            f"Filtro utente: {active_user} | Esportato il: {datetime.now().strftime('%d/%m/%Y %H:%M')} | Totale: {len(rows)}"
        ),
        ln=True,
    )
    pdf.ln(6)

    headers = ["Data", "Orario", "Categoria", "Titolo", "Luogo / Link", "Assegnati", "Promemoria", "Stato"]
    widths = [24, 24, 34, 52, 54, 38, 31, 20]

    def _draw_table_header():
        pdf.set_fill_color(45, 25, 82)
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 8.5)
        for h, w in zip(headers, widths):
            pdf.cell(w, 7, _pdf_safe_text(h), border=1, align="C", fill=True)
        pdf.ln()

    _draw_table_header()

    pdf.set_font("Helvetica", "", 8)
    for idx, r in enumerate(rows):
        if pdf.get_y() > 182:
            pdf.add_page()
            _draw_table_header()
            pdf.set_font("Helvetica", "", 8)

        fill = idx % 2 == 1
        if fill:
            pdf.set_fill_color(245, 243, 250)
        else:
            pdf.set_fill_color(255, 255, 255)
        pdf.set_text_color(25, 25, 35)

        place_or_link = r["Link Chiamata"] if r["Modalità"] == "Online" and r["Link Chiamata"] else r["Luogo"]
        vals = [
            r["Data"],
            f"{r['Inizio']}-{r['Fine']}",
            r["Categoria"][:20],
            r["Titolo"][:32],
            place_or_link[:34],
            r["Assegnati"][:22],
            r["Promemoria"][:18],
            r["Stato"],
        ]
        for v, w in zip(vals, widths):
            pdf.cell(w, 6.5, _pdf_safe_text(v), border=1, align="L", fill=fill)
        pdf.ln()

        extra_parts = []
        if r["Modalità"] == "Online" and r["Link Chiamata"]:
            extra_parts.append(f"Link: {r['Link Chiamata']}")
        if r["Note"]:
            extra_parts.append(f"Note: {r['Note']}")
        if extra_parts:
            pdf.set_text_color(95, 95, 110)
            pdf.set_font("Helvetica", "I", 7.5)
            pdf.cell(sum(widths), 5.5, _pdf_safe_text(" | ".join(extra_parts)[:165]), border=1, fill=fill)
            pdf.ln()
            pdf.set_font("Helvetica", "", 8)

    raw_pdf = pdf.output(dest="S")
    if isinstance(raw_pdf, str):
        return raw_pdf.encode("latin-1")
    return bytes(raw_pdf)


def generate_csv_template_bytes(member_names: list[str]) -> bytes:
    sample_members = ";".join(member_names[:2]) if member_names else "Mirko;Elena"
    sample_date = str(date.today() + timedelta(days=2))
    buf = io.StringIO()
    writer = csv.writer(buf, delimiter=";")
    writer.writerow(CSV_TEMPLATE_COLUMNS)
    writer.writerow(
        [
            "Allenamento Calcio",
            "Scuola / Sport",
            sample_date,
            "17:30",
            "19:00",
            "Campo Sportivo Via Roma, Brescia",
            "1 ora prima",
            sample_members,
            "Portare borsone e borraccia",
            "NO",
            "NO",
            "",
        ]
    )
    writer.writerow(
        [
            "Call Pediatra Online",
            "Salute",
            sample_date,
            "10:00",
            "10:30",
            "Meeting Online",
            "30 minuti prima",
            sample_members,
            "Collegarsi 5 minuti prima",
            "NO",
            "SI",
            "https://meet.google.com/abc-defg-hij",
        ]
    )
    return buf.getvalue().encode("utf-8-sig")


def _parse_flexible_date(raw_date: str) -> str:
    txt = (raw_date or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(txt, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    raise ValueError(f"Formato data non valido: '{txt}' (usa YYYY-MM-DD oppure DD/MM/YYYY)")


def _parse_flexible_time(raw_time: str, fallback: str) -> str:
    txt = (raw_time or "").strip()
    if not txt:
        return fallback
    for fmt in ("%H:%M", "%H:%M:%S", "%H.%M"):
        try:
            return datetime.strptime(txt, fmt).strftime("%H:%M")
        except ValueError:
            continue
    raise ValueError(f"Formato orario non valido: '{txt}' (usa HH:MM)")


def import_events_from_csv(
    uploaded_file,
    family_obj: dict,
    member_names: list[str],
    auto_geocode: bool = False,
) -> tuple[int, list[str]]:
    raw_bytes = uploaded_file.getvalue()
    text = None
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            text = raw_bytes.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if text is None:
        return 0, ["Impossibile decodificare il file CSV (usa codifica UTF-8)."]

    sample = text[:2048]
    delimiter = ";" if sample.count(";") >= sample.count(",") else ","
    reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)

    if not reader.fieldnames:
        return 0, ["Il file CSV è vuoto o privo di intestazioni."]

    normalized_headers = {h.strip().lower(): h for h in reader.fieldnames if h}
    required_cols = {"title", "date"}
    if not required_cols.issubset(set(normalized_headers.keys())):
        return 0, [
            f"Colonne obbligatorie mancanti nel CSV: {sorted(required_cols)}. Scarica e usa il template CSV."
        ]

    imported_count = 0
    errors = []

    for row_idx, row in enumerate(reader, start=2):
        def _col(col_name: str) -> str:
            orig_key = normalized_headers.get(col_name)
            return str(row.get(orig_key, "") or "").strip() if orig_key else ""

        title = _col("title")
        raw_date = _col("date")
        if not title and not raw_date:
            continue
        if not title:
            errors.append(f"Riga {row_idx}: campo 'title' mancante.")
            continue

        try:
            parsed_date = _parse_flexible_date(raw_date)
            start_t = _parse_flexible_time(_col("start_time"), "09:00")
            end_t = _parse_flexible_time(_col("end_time"), "10:00")
        except ValueError as ve:
            errors.append(f"Riga {row_idx} ('{title}'): {ve}")
            continue

        cat = _col("category")
        if cat not in CATEGORY_STYLES:
            cat = "Famiglia"

        rem = _col("reminder")
        if rem not in REMINDER_OPTIONS:
            rem = "1 ora prima"

        raw_assigned = _col("assigned_to")
        if raw_assigned:
            sep = ";" if ";" in raw_assigned else ","
            candidates = [x.strip() for x in raw_assigned.split(sep) if x.strip()]
            valid_assigned = [c for c in candidates if c in member_names]
            if not valid_assigned:
                valid_assigned = list(member_names)
        else:
            valid_assigned = list(member_names)

        is_online_raw = _col("is_online").lower()
        is_online = is_online_raw in ("1", "true", "si", "sì", "yes", "online")
        meeting_link = _col("meeting_link")

        if is_online:
            location = "Meeting Online"
            lat, lon = None, None
        else:
            location = _col("location") or "Luogo non specificato"
            lat, lon = None, None
            if auto_geocode and location != "Luogo non specificato":
                lat, lon = geocode_address(location)

        notes = _col("notes")
        comp_raw = _col("completed").lower()
        completed = comp_raw in ("1", "true", "si", "sì", "yes", "completata")

        family_obj["appointments"].append(
            {
                "id": f"MIS-{uuid.uuid4().hex[:6].upper()}",
                "title": title,
                "category": cat,
                "date": parsed_date,
                "start_time": start_t,
                "end_time": end_t,
                "location": location,
                "lat": lat,
                "lon": lon,
                "is_online": is_online,
                "meeting_link": meeting_link,
                "reminder": rem,
                "assigned_to": valid_assigned,
                "notes": notes,
                "completed": completed,
                "push_last_sent": "",
                "reminder_push_sent": {},
            }
        )
        imported_count += 1

    return imported_count, errors


# -----------------------------------------------------------------------------
# CSS DINAMICO STILE GTA VI / VICE CITY HUD + CALENDARIO + GIORNO SELEZIONATO
# -----------------------------------------------------------------------------
def inject_gta_vi_css(ui_style: dict | None = None) -> None:
    st_cfg = get_family_ui_style(ui_style)
    c_prim = st_cfg["primary_color"]
    c_sec = st_cfg["secondary_color"]
    c_acc = st_cfg["accent_color"]
    glow = st_cfg["glow_intensity"]
    rad = st_cfg["card_radius"]

    hero_shadow_out = round(28 * glow)
    hero_shadow_in = round(20 * glow)
    btn_shadow = round(16 * glow)

    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@400;600;800;900&family=Oswald:wght@600;700&display=swap');

        :root {{
            --vice-bg: #080510;
            --vice-card: #120b24;
            --vice-pink: {c_prim};
            --vice-cyan: {c_sec};
            --vice-gold: {c_acc};
            --vice-text: #f8f7ff;
        }}

        .stApp {{
            background:
                radial-gradient(circle at 12% 15%, {_hex_to_rgba(c_prim, 0.24 * max(0.2, glow))}, transparent 38%),
                radial-gradient(circle at 88% 18%, {_hex_to_rgba(c_sec, 0.20 * max(0.2, glow))}, transparent 40%),
                radial-gradient(circle at 50% 95%, {_hex_to_rgba(c_acc, 0.18 * max(0.2, glow))}, transparent 45%),
                linear-gradient(160deg, #07040e 0%, #110922 52%, #090613 100%);
            color: var(--vice-text);
            font-family: 'Montserrat', sans-serif;
        }}

        section[data-testid="stSidebar"] {{
            background: linear-gradient(180deg, #0d071c 0%, #160c2e 100%);
            border-right: 2px solid {_hex_to_rgba(c_prim, 0.58)};
        }}

        h1, h2, h3, .vice-title {{
            font-family: 'Oswald', sans-serif !important;
            text-transform: uppercase;
            letter-spacing: 1.5px;
        }}

        .vice-hero {{
            background: linear-gradient(135deg, {_hex_to_rgba(c_prim, 0.17)}, {_hex_to_rgba(c_sec, 0.11)});
            border: 1px solid {_hex_to_rgba(c_prim, 0.68)};
            box-shadow: 0 0 {hero_shadow_out}px {_hex_to_rgba(c_prim, min(0.85, 0.30 * glow))}, inset 0 0 {hero_shadow_in}px {_hex_to_rgba(c_sec, min(0.75, 0.12 * glow))};
            border-radius: {rad + 2}px;
            padding: 24px 28px;
            margin-bottom: 18px;
        }}

        .vice-hero-title {{
            font-family: 'Oswald', sans-serif;
            font-size: 2.5rem;
            font-weight: 700;
            line-height: 1.05;
            background: linear-gradient(90deg, {c_prim} 0%, {c_acc} 50%, {c_sec} 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
            margin: 0;
        }}

        .vice-hero-sub {{
            color: #d6ccf5;
            font-size: 0.96rem;
            margin-top: 6px;
        }}

        .vice-calendar-shell {{
            background:
                radial-gradient(circle at 10% 0%, {_hex_to_rgba(c_prim, 0.22 * max(0.2, glow))}, transparent 45%),
                radial-gradient(circle at 90% 100%, {_hex_to_rgba(c_sec, 0.18 * max(0.2, glow))}, transparent 48%),
                linear-gradient(165deg, rgba(14, 7, 30, 0.96), rgba(8, 4, 18, 0.98));
            border: 1px solid {_hex_to_rgba(c_prim, 0.64)};
            box-shadow: 0 0 {round(24 * glow)}px {_hex_to_rgba(c_prim, min(0.85, 0.26 * glow))}, inset 0 0 {round(16 * glow)}px {_hex_to_rgba(c_sec, min(0.7, 0.11 * glow))};
            border-radius: {rad + 4}px;
            padding: 16px 18px 10px 18px;
            margin-bottom: 14px;
        }}

        .vice-day-hud {{
            background: linear-gradient(125deg, {_hex_to_rgba(c_prim, 0.16)}, rgba(16, 9, 36, 0.94) 55%, {_hex_to_rgba(c_sec, 0.14)});
            border-left: 5px solid {c_acc};
            border-top: 1px solid {_hex_to_rgba(c_prim, 0.42)};
            border-right: 1px solid {_hex_to_rgba(c_sec, 0.36)};
            border-bottom: 1px solid {_hex_to_rgba(c_acc, 0.36)};
            box-shadow: 0 0 {round(16 * glow)}px {_hex_to_rgba(c_acc, min(0.8, 0.20 * glow))};
            border-radius: {max(6, rad)}px;
            padding: 14px 18px;
            margin-bottom: 12px;
        }}

        .fc {{
            --fc-border-color: {_hex_to_rgba(c_sec, 0.16)};
            --fc-today-bg-color: {_hex_to_rgba(c_prim, 0.14)};
            --fc-page-bg-color: transparent;
            --fc-neutral-bg-color: rgba(20, 11, 42, 0.65);
            color: #f8f7ff;
            font-family: 'Montserrat', sans-serif;
        }}

        .fc .fc-toolbar-title {{
            font-family: 'Oswald', sans-serif !important;
            font-size: 1.55rem !important;
            letter-spacing: 1.5px;
            text-transform: uppercase;
            background: linear-gradient(90deg, {c_prim}, {c_acc}, {c_sec});
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }}

        .fc .fc-button {{
            background: rgba(22, 12, 46, 0.9) !important;
            border: 1px solid {_hex_to_rgba(c_sec, 0.45)} !important;
            color: #f8f7ff !important;
            font-family: 'Oswald', sans-serif !important;
            text-transform: uppercase;
            letter-spacing: 0.9px;
            border-radius: {max(4, rad - 5)}px !important;
            box-shadow: 0 0 {round(8 * glow)}px {_hex_to_rgba(c_sec, min(0.6, 0.18 * glow))} !important;
        }}

        .fc .fc-button:hover,
        .fc .fc-button-active {{
            background: linear-gradient(90deg, {c_prim}, {c_acc}) !important;
            border-color: transparent !important;
            color: #ffffff !important;
        }}

        .fc .fc-col-header-cell {{
            background: rgba(25, 13, 52, 0.72) !important;
            border: none !important;
            border-bottom: 1px solid {_hex_to_rgba(c_prim, 0.45)} !important;
            padding: 6px 0 !important;
        }}

        .fc .fc-col-header-cell-cushion {{
            font-family: 'Oswald', sans-serif;
            font-size: 0.85rem;
            letter-spacing: 1.2px;
            text-transform: uppercase;
            color: {c_sec};
            text-decoration: none !important;
        }}

        .fc .fc-daygrid-day {{
            border: 1px solid {_hex_to_rgba(c_sec, 0.11)} !important;
            transition: background 0.15s ease;
        }}

        .fc .fc-daygrid-day:hover {{
            background: {_hex_to_rgba(c_prim, 0.08)} !important;
        }}

        .fc .fc-daygrid-day-number {{
            color: #cfc5ee;
            font-weight: 700;
            font-size: 0.84rem;
            padding: 6px 8px !important;
            text-decoration: none !important;
        }}

        .fc .fc-day-today .fc-daygrid-day-number {{
            color: {c_acc} !important;
            text-shadow: 0 0 {round(10 * glow)}px {_hex_to_rgba(c_acc, min(0.9, 0.65 * glow))};
        }}

        .fc .fc-event {{
            white-space: normal !important;
            overflow: visible !important;
            height: auto !important;
            line-height: 1.25 !important;
            padding: 3px 7px !important;
            margin: 2px 3px !important;
            border-radius: {max(4, rad - 6)}px !important;
            font-size: 0.76rem !important;
            font-weight: 800 !important;
            letter-spacing: 0.3px;
            box-shadow: 0 0 {round(9 * glow)}px rgba(0, 0, 0, 0.55);
            cursor: pointer;
        }}

        .fc .fc-event-title,
        .fc .fc-event-time {{
            white-space: normal !important;
            overflow-wrap: anywhere !important;
        }}

        .mission-card {{
            background: linear-gradient(145deg, rgba(19, 12, 38, 0.96), rgba(11, 7, 24, 0.98));
            border-left: 5px solid {c_prim};
            border-top: 1px solid {_hex_to_rgba(c_sec, 0.36)};
            border-right: 1px solid {_hex_to_rgba(c_prim, 0.32)};
            border-bottom: 1px solid {_hex_to_rgba(c_acc, 0.32)};
            border-radius: {max(4, rad - 2)}px;
            padding: 15px 18px;
            margin-bottom: 12px;
            box-shadow: 0 8px 24px rgba(0, 0, 0, 0.55), 0 0 {round(10 * glow)}px {_hex_to_rgba(c_prim, min(0.55, 0.14 * glow))};
        }}

        .mission-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 10px;
            margin-bottom: 6px;
        }}

        .mission-title {{
            font-family: 'Oswald', sans-serif;
            font-size: 1.28rem;
            color: #ffffff;
            letter-spacing: 0.8px;
            text-transform: uppercase;
        }}

        .mission-badge {{
            padding: 3px 10px;
            border-radius: 4px;
            font-size: 0.74rem;
            font-weight: 800;
            text-transform: uppercase;
            letter-spacing: 1px;
        }}

        .hud-pill {{
            display: inline-block;
            background: {_hex_to_rgba(c_sec, 0.13)};
            border: 1px solid {_hex_to_rgba(c_sec, 0.55)};
            color: {c_sec};
            padding: 2px 9px;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 700;
            margin-right: 6px;
            margin-top: 4px;
        }}

        .reminder-alert {{
            background: linear-gradient(90deg, {_hex_to_rgba(c_acc, 0.24)}, {_hex_to_rgba(c_prim, 0.24)});
            border: 1px solid {c_acc};
            border-radius: {max(4, rad - 2)}px;
            padding: 12px 16px;
            margin-bottom: 12px;
            color: #fff6e5;
        }}

        .sync-box {{
            background: rgba(15, 9, 31, 0.88);
            border: 1px solid {_hex_to_rgba(c_sec, 0.45)};
            border-radius: {max(4, rad - 2)}px;
            padding: 12px 16px;
            margin-top: 8px;
        }}

        div.stButton > button,
        div.stDownloadButton > button {{
            background: linear-gradient(90deg, {c_prim} 0%, {c_acc} 100%);
            color: #ffffff;
            font-family: 'Oswald', sans-serif;
            font-size: 1rem;
            letter-spacing: 1px;
            text-transform: uppercase;
            border: none;
            border-radius: {max(4, rad - 4)}px;
            padding: 0.5rem 1.15rem;
            box-shadow: 0 0 {btn_shadow}px {_hex_to_rgba(c_prim, min(0.85, 0.45 * glow))};
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


# -----------------------------------------------------------------------------
# STATO SESSIONE
# -----------------------------------------------------------------------------
if "db" not in st.session_state:
    st.session_state.db = load_db()
if "authenticated_family" not in st.session_state:
    st.session_state.authenticated_family = None
if "active_user" not in st.session_state:
    st.session_state.active_user = "Tutti"
if "pending_user_switch" not in st.session_state:
    st.session_state.pending_user_switch = None
if "selected_calendar_date" not in st.session_state:
    st.session_state.selected_calendar_date = str(date.today())
if "editing_appointment_key" not in st.session_state:
    st.session_state.editing_appointment_key = None

db = st.session_state.db
families_dict = db.get("families", {})

active_style_source = (
    families_dict.get(st.session_state.authenticated_family)
    if st.session_state.authenticated_family in families_dict
    else DEFAULT_UI_STYLE
)
inject_gta_vi_css(active_style_source)


# -----------------------------------------------------------------------------
# HELPER PROMEMORIA, PUSHOVER (MANUALE & AUTO NON DUPLICATO), MODIFICA & CARD
# -----------------------------------------------------------------------------
def get_active_reminders(appointments: list, user_filter: str, family_obj: dict | None = None) -> list:
    now = family_now(family_obj)
    triggered = []
    for ap in appointments:
        if ap.get("completed"):
            continue
        if user_filter != "Tutti" and user_filter not in ap.get("assigned_to", []):
            continue
        rem_label = ap.get("reminder", "Nessun promemoria")
        delta = REMINDER_DELTAS.get(rem_label)
        if not delta:
            continue
        try:
            start_dt = datetime.strptime(f"{ap['date']} {ap['start_time']}", "%Y-%m-%d %H:%M")
            trigger_dt = start_dt - delta
            if trigger_dt <= now <= start_dt + timedelta(minutes=30):
                triggered.append((ap, start_dt))
        except Exception:
            continue
    return triggered


def notify_appointment_pushover(
    ap: dict,
    family_obj: dict,
    is_auto_reminder: bool = False,
) -> list[tuple[str, bool, str]]:
    """Invia notifica Pushover ai membri assegnati (usando chiave utente o chiave predefinita/gruppo)."""
    po_cfg = family_obj.get("pushover_config", {})
    api_token, default_user_key = get_resolved_pushover_credentials(po_cfg)
    priority = int(po_cfg.get("priority", 0))
    tz_label = format_family_tz_label(family_obj)

    try:
        date_it = datetime.strptime(ap["date"], "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        date_it = ap.get("date", "")

    is_online = bool(ap.get("is_online"))
    meeting_link = str(ap.get("meeting_link") or "").strip()
    place_line = (
        f"Meeting Online ({meeting_link or 'link non specificato'})"
        if is_online
        else f"{ap.get('location')}"
    )

    members_by_name = {m["name"]: m for m in family_obj.get("members", [])}
    results = []

    header_prefix = (
        f"Promemoria ({ap.get('reminder')}) per"
        if is_auto_reminder
        else "Missione assegnata a"
    )
    push_title = (
        f"VICE REMINDER // {ap.get('title', 'Missione')}"
        if is_auto_reminder
        else f"VICE FAMILY // {ap.get('title', 'Missione')}"
    )

    for member_name in ap.get("assigned_to", []):
        m_info = members_by_name.get(member_name, {})
        target_key = str(m_info.get("pushover_user_key") or "").strip() or default_user_key
        if not target_key:
            results.append((member_name, False, "User Key Pushover non impostata"))
            continue

        msg = (
            f"Ciao {member_name}, {header_prefix}:\n"
            f"• Evento: {ap.get('title')} [{ap.get('category', 'Famiglia')}]\n"
            f"• Quando: {date_it} {ap.get('start_time')} - {ap.get('end_time')} ({tz_label})\n"
            f"• Dove/Call: {place_line}\n"
            f"• Promemoria: {ap.get('reminder')}\n"
            f"• Note: {ap.get('notes') or 'Nessuna'}"
        )
        ok, info = send_pushover_notification(
            message=msg,
            user_key=target_key,
            api_token=api_token,
            title=push_title,
            priority=priority,
            url=meeting_link if is_online else "",
            url_title="Apri Meeting Online" if (is_online and meeting_link) else "",
        )
        results.append((member_name, ok, info))

    if any(r[1] for r in results):
        ap["push_last_sent"] = family_now(family_obj).strftime("%d/%m/%Y %H:%M")

    return results


def auto_notify_active_reminders(
    active_reminders: list,
    family_obj: dict,
    db_ref: dict,
) -> list[tuple[str, str, bool, str]]:
    """Invia Pushover una sola volta per (appuntamento, promemoria) quando entra nella finestra attiva."""
    po_cfg = family_obj.get("pushover_config", {})
    api_token, default_user_key = get_resolved_pushover_credentials(po_cfg)
    has_any_user_key = bool(default_user_key) or any(
        str(m.get("pushover_user_key") or "").strip() for m in family_obj.get("members", [])
    )
    if not api_token or not has_any_user_key:
        return []

    auto_logs: list[tuple[str, str, bool, str]] = []
    db_changed = False

    for ap, _ in active_reminders:
        rem_label = str(ap.get("reminder") or "").strip()
        if not rem_label or rem_label == "Nessun promemoria":
            continue

        sent_map = ap.setdefault("reminder_push_sent", {})
        if rem_label in sent_map and sent_map[rem_label]:
            continue

        res = notify_appointment_pushover(ap, family_obj, is_auto_reminder=True)
        any_ok = any(ok for _, ok, _ in res)
        if any_ok:
            sent_map[rem_label] = family_now(family_obj).strftime("%d/%m/%Y %H:%M")
            db_changed = True

        for m_name, ok, detail in res:
            auto_logs.append((str(ap.get("title", "")), m_name, ok, detail))

    if db_changed:
        save_db(db_ref)

    return auto_logs


def _parse_hhmm(raw_t: str, fallback: time) -> time:
    try:
        parts = str(raw_t or "").strip().split(":")
        return time(int(parts[0]), int(parts[1]))
    except Exception:
        return fallback


def render_edit_appointment_panel(ap: dict, family_obj: dict, db_ref: dict, edit_key: str) -> None:
    """Mostra il modulo per modificare un evento già salvato."""
    member_names = [m["name"] for m in family_obj.get("members", [])]
    meeting_links = family_obj.get("meeting_links", [])

    st.markdown(f"#### ✏️ Modifica Evento: {html.escape(str(ap.get('title', '')))}")

    with st.container(border=True):
        c1, c2 = st.columns([2, 1])
        with c1:
            e_title = st.text_input(
                "🎯 Titolo *",
                value=str(ap.get("title", "")),
                key=f"{edit_key}_title",
            )
        with c2:
            cat_keys = list(CATEGORY_STYLES.keys())
            curr_cat = ap.get("category", "Famiglia")
            cat_idx = cat_keys.index(curr_cat) if curr_cat in cat_keys else 0
            e_category = st.selectbox(
                "🏷️ Categoria",
                options=cat_keys,
                index=cat_idx,
                key=f"{edit_key}_cat",
            )

        d1, d2, d3 = st.columns(3)
        with d1:
            try:
                curr_d = datetime.strptime(ap.get("date", str(date.today())), "%Y-%m-%d").date()
            except Exception:
                curr_d = date.today()
            e_date = st.date_input("📅 Data", value=curr_d, format="DD/MM/YYYY", key=f"{edit_key}_date")
        with d2:
            e_start = st.time_input(
                "⏰ Orario Inizio",
                value=_parse_hhmm(ap.get("start_time", "17:00"), time(17, 0)),
                key=f"{edit_key}_start",
            )
        with d3:
            e_end = st.time_input(
                "🏁 Orario Fine",
                value=_parse_hhmm(ap.get("end_time", "18:00"), time(18, 0)),
                key=f"{edit_key}_end",
            )

        e_online = st.checkbox(
            "🌐 Meeting online",
            value=bool(ap.get("is_online")),
            key=f"{edit_key}_online",
        )

        rem_idx = REMINDER_OPTIONS.index(ap["reminder"]) if ap.get("reminder") in REMINDER_OPTIONS else 5
        e_lat_val = None
        e_lon_val = None
        e_regeocode = False

        if not e_online:
            l1, l2 = st.columns([2, 1])
            curr_loc = "" if ap.get("location") == "Meeting Online" else str(ap.get("location", ""))
            with l1:
                e_location = st.text_input(
                    "📍 Luogo",
                    value=curr_loc,
                    placeholder="Es. Via Roma 10, Brescia",
                    key=f"{edit_key}_loc",
                )
            with l2:
                e_reminder = st.selectbox(
                    "🔔 Promemoria",
                    options=REMINDER_OPTIONS,
                    index=rem_idx,
                    key=f"{edit_key}_rem_pres",
                )
            e_meeting_link = ""
            with st.expander("🧭 Coordinate GPS (opzionale)"):
                g1, g2, g3 = st.columns([1.2, 1.2, 1.2])
                lat_str = g1.text_input(
                    "Latitudine",
                    value="" if ap.get("lat") is None else str(ap.get("lat")),
                    key=f"{edit_key}_lat",
                )
                lon_str = g2.text_input(
                    "Longitudine",
                    value="" if ap.get("lon") is None else str(ap.get("lon")),
                    key=f"{edit_key}_lon",
                )
                e_regeocode = g3.checkbox(
                    "Ricalcola da indirizzo",
                    value=False,
                    key=f"{edit_key}_regeo",
                )
                if lat_str.strip() and lon_str.strip():
                    try:
                        e_lat_val = float(lat_str.strip().replace(",", "."))
                        e_lon_val = float(lon_str.strip().replace(",", "."))
                    except ValueError:
                        st.warning("Coordinate GPS non valide: verrà usata la geocodifica se richiesta.")
        else:
            e_location = "Meeting Online"
            link_opts = ["— Mantieni / modifica link sotto —"] + [
                f"{item['label']} ({item['url']})" for item in meeting_links
            ]
            col_ls, col_rm = st.columns([2, 1])
            with col_ls:
                sel_l = st.selectbox(
                    "🔗 Scegli da link salvati",
                    options=link_opts,
                    key=f"{edit_key}_link_sel",
                )
            with col_rm:
                e_reminder = st.selectbox(
                    "🔔 Promemoria",
                    options=REMINDER_OPTIONS,
                    index=rem_idx,
                    key=f"{edit_key}_rem_on",
                )

            curr_url = str(ap.get("meeting_link") or "")
            if sel_l != "— Mantieni / modifica link sotto —":
                idx_l = link_opts.index(sel_l) - 1
                if 0 <= idx_l < len(meeting_links):
                    curr_url = meeting_links[idx_l]["url"]

            e_meeting_link = st.text_input(
                "🔗 Link chiamata online *",
                value=curr_url,
                placeholder="https://meet.google.com/...",
                key=f"{edit_key}_link_txt",
            )

        valid_defaults = [m for m in ap.get("assigned_to", []) if m in member_names] or member_names
        e_assigned = st.multiselect(
            "👥 Assegnato a *",
            options=member_names,
            default=valid_defaults,
            key=f"{edit_key}_assigned",
        )

        e_notes = st.text_area(
            "📝 Note",
            value=str(ap.get("notes", "")),
            key=f"{edit_key}_notes",
        )

        e_completed = st.checkbox(
            "✅ Missione completata",
            value=bool(ap.get("completed")),
            key=f"{edit_key}_comp",
        )

        b_save, b_cancel = st.columns([1.4, 1.2])
        with b_save:
            if st.button("💾 Salva Modifiche", key=f"{edit_key}_btn_save", use_container_width=True):
                if not e_title.strip():
                    st.error("Inserisci un titolo valido.")
                elif not e_assigned:
                    st.error("Seleziona almeno un membro assegnato.")
                elif e_end < e_start:
                    st.error("L'orario di fine non può essere precedente all'orario di inizio.")
                elif e_online and not e_meeting_link.strip():
                    st.error("Inserisci o seleziona un link per il meeting online.")
                else:
                    final_lat, final_lon = None, None
                    if not e_online:
                        clean_loc = e_location.strip() or "Luogo non specificato"
                        if not e_regeocode and e_lat_val is not None and e_lon_val is not None:
                            final_lat, final_lon = e_lat_val, e_lon_val
                        elif clean_loc != "Luogo non specificato":
                            with st.spinner("Aggiornamento coordinate sulla mappa..."):
                                g_lat, g_lon = geocode_address(clean_loc)
                            if g_lat is not None and g_lon is not None:
                                final_lat, final_lon = g_lat, g_lon
                            elif e_lat_val is not None and e_lon_val is not None:
                                final_lat, final_lon = e_lat_val, e_lon_val

                    old_date = ap.get("date")
                    old_start = ap.get("start_time")
                    new_date_str = str(e_date)
                    new_start_str = e_start.strftime("%H:%M")

                    if old_date != new_date_str or old_start != new_start_str:
                        ap["reminder_push_sent"] = {}

                    ap["title"] = e_title.strip()
                    ap["category"] = e_category
                    ap["date"] = new_date_str
                    ap["start_time"] = new_start_str
                    ap["end_time"] = e_end.strftime("%H:%M")
                    ap["is_online"] = e_online
                    ap["location"] = "Meeting Online" if e_online else (e_location.strip() or "Luogo non specificato")
                    ap["meeting_link"] = e_meeting_link.strip() if e_online else ""
                    ap["lat"] = final_lat
                    ap["lon"] = final_lon
                    ap["reminder"] = e_reminder
                    ap["assigned_to"] = e_assigned
                    ap["notes"] = e_notes.strip()
                    ap["completed"] = e_completed

                    save_db(db_ref)
                    st.session_state.editing_appointment_key = None
                    st.success("Evento aggiornato con successo!")
                    st.rerun()

        with b_cancel:
            if st.button("❌ Annulla", key=f"{edit_key}_btn_cancel", use_container_width=True):
                st.session_state.editing_appointment_key = None
                st.rerun()


def render_appointment_card(ap: dict, family_obj: dict, db_ref: dict, key_prefix: str = ""):
    st_cfg = get_family_ui_style(family_obj)
    is_completed = bool(ap.get("completed"))
    cat_info = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": st_cfg["primary_color"], "badge": "M"})

    if is_completed:
        accent = "#6b7280"
        card_bg = "rgba(107, 114, 128, 0.09)"
        card_border = "#6b7280"
        text_color = "#9ca3af"
        muted_color = "#9ca3af"
        badge_char = "✓"
        status_label = "COMPLETATA"
        opacity_val = "0.72"
    else:
        accent = cat_info["color"]
        card_bg = "rgba(19, 12, 38, 0.96)"
        card_border = accent
        text_color = "#e5defa"
        muted_color = "#c8bee6"
        badge_char = cat_info["badge"]
        status_label = str(ap.get("category", "MISSIONE")).upper()
        opacity_val = "1.0"

    try:
        date_it = datetime.strptime(ap["date"], "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        date_it = ap.get("date", "")

    push_tag = (
        f'<span class="hud-pill" style="border-color:#9ca3af; color:#9ca3af; background:rgba(156,163,175,0.12);">🔔 Pushover: {html.escape(str(ap["push_last_sent"]))}</span>'
        if (ap.get("push_last_sent") and is_completed)
        else (
            f'<span class="hud-pill" style="border-color:#00ff9d; color:#00ff9d;">🔔 Pushover: {html.escape(str(ap["push_last_sent"]))}</span>'
            if ap.get("push_last_sent")
            else ""
        )
    )
    tz_label = format_family_tz_label(family_obj)
    is_online = bool(ap.get("is_online"))
    meeting_link = str(ap.get("meeting_link") or "").strip()

    if is_online:
        link_html = render_meeting_link_html(
            meeting_link=meeting_link,
            is_completed=is_completed,
            secondary_color=st_cfg["secondary_color"],
        )
        loc_html = f'<span style="color:{text_color};">🌐 <strong>Meeting Online</strong>{link_html}</span>'
    else:
        loc_html = f'<span style="color:{text_color};">📍 <strong>{html.escape(str(ap["location"]))}</strong></span>'

    assigned_str = ", ".join(ap.get("assigned_to", []))
    notes_text = ap.get("notes") or "Nessuna nota."

    rem_pill_style = (
        'style="border-color:#9ca3af; color:#9ca3af; background:rgba(156,163,175,0.12);"'
        if is_completed
        else ""
    )
    usr_pill_style = (
        'style="border-color:#9ca3af; color:#9ca3af; background:rgba(156,163,175,0.12);"'
        if is_completed
        else f'style="border-color:{st_cfg["primary_color"]}; color:{st_cfg["primary_color"]};"'
    )

    card_html = (
        f'<div class="mission-card" style="background:{card_bg}; border-left-color:{accent}; '
        f'border-top-color:{card_border}44; border-right-color:{card_border}44; border-bottom-color:{card_border}44; '
        f'opacity:{opacity_val};">'
        f'<div class="mission-header">'
        f'<div class="mission-title" style="color:{text_color};">[{badge_char}] {html.escape(str(ap["title"]))}</div>'
        f'<span class="mission-badge" style="background:{accent}22; color:{accent}; border:1px solid {accent};">{html.escape(status_label)}</span>'
        f'</div>'
        f'<div style="color:{text_color}; font-size:0.92rem; margin-bottom:6px;">'
        f'📅 <strong>{date_it}</strong> &nbsp;|&nbsp; '
        f'⏰ <strong>{html.escape(str(ap["start_time"]))} - {html.escape(str(ap["end_time"]))}</strong> ({html.escape(tz_label)}) &nbsp;|&nbsp; '
        f'{loc_html}'
        f'</div>'
        f'<div>'
        f'<span class="hud-pill" {rem_pill_style}>🔔 {html.escape(str(ap["reminder"]))}</span>'
        f'<span class="hud-pill" {usr_pill_style}>👥 {html.escape(assigned_str)}</span>'
        f'{push_tag}'
        f'</div>'
        f'<div style="margin-top:8px; color:{muted_color}; font-size:0.88rem;">📝 <em>{html.escape(str(notes_text))}</em></div>'
        f'</div>'
    )
    st.markdown(card_html, unsafe_allow_html=True)

    active_edit_key = f"{key_prefix}_{ap['id']}"
    b1, b2, b3, b4, _ = st.columns([1.2, 1.0, 1.35, 1.0, 1.45])
    with b1:
        toggle_lbl = "↩️ Riapri" if is_completed else "✅ Completa"
        if st.button(toggle_lbl, key=f"{key_prefix}_toggle_{ap['id']}"):
            ap["completed"] = not is_completed
            save_db(db_ref)
            st.rerun()
    with b2:
        if st.button("✏️ Modifica", key=f"{key_prefix}_edit_{ap['id']}"):
            if st.session_state.editing_appointment_key == active_edit_key:
                st.session_state.editing_appointment_key = None
            else:
                st.session_state.editing_appointment_key = active_edit_key
            st.rerun()
    with b3:
        if st.button("🔔 Invia Pushover", key=f"{key_prefix}_push_{ap['id']}"):
            res = notify_appointment_pushover(ap, family_obj, is_auto_reminder=False)
            save_db(db_ref)
            for m_name, ok, detail in res:
                if ok:
                    st.success(f"{m_name}: {detail}")
                else:
                    st.warning(f"{m_name}: {detail}")
    with b4:
        if st.button("🗑️ Elimina", key=f"{key_prefix}_del_{ap['id']}"):
            if st.session_state.editing_appointment_key == active_edit_key:
                st.session_state.editing_appointment_key = None
            family_obj["appointments"] = [
                item for item in family_obj["appointments"] if item["id"] != ap["id"]
            ]
            save_db(db_ref)
            st.rerun()

    if st.session_state.editing_appointment_key == active_edit_key:
        render_edit_appointment_panel(ap, family_obj, db_ref, edit_key=active_edit_key)


# =============================================================================
# 1. HOME / LANDING PAGE (SCELTA FAMIGLIA + PASSWORD FAMIGLIA O UTENTE)
# =============================================================================
if not st.session_state.authenticated_family:
    st.markdown(
        """
        <div class="vice-hero" style="max-width: 760px; margin: 24px auto 20px auto; text-align: center;">
            <div style="color:#00f0ff; font-weight:800; letter-spacing:2px; font-size:0.82rem;">
                VICE CITY FAMILY NETWORK // HUD v6.5
            </div>
            <h1 class="vice-hero-title">VICE FAMILY // AGENDA &amp; MISSIONI</h1>
            <p class="vice-hero-sub">
                Seleziona la tua famiglia, inserisci il codice di accesso e gestisci appuntamenti, promemoria, calendario, mappa e notifiche Pushover.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, center_col, _ = st.columns([1, 1.4, 1])
    with center_col:
        family_names = list(families_dict.keys())
        selected_family = st.selectbox(
            "🏠 Seleziona la Famiglia da visualizzare",
            options=family_names,
            index=0,
        )

        fam_candidate = families_dict[selected_family]
        members_list = [m["name"] for m in fam_candidate.get("members", [])]
        viewer_options = ["Tutti"] + members_list
        selected_viewer = st.selectbox(
            "👤 Chi sta accedendo? (Filtro promemoria e missioni)",
            options=viewer_options,
            index=0,
        )

        password_input = st.text_input(
            "🔐 Password Famiglia o Utente",
            type="password",
            placeholder="Password famiglia (es. vice2026) o password del membro",
        )

        if st.button("🌴 ENTRA NEL QUARTIER GENERALE", use_container_width=True):
            fam_ok = verify_password(password_input, fam_candidate.get("password", ""))
            member_obj = next((m for m in fam_candidate.get("members", []) if m["name"] == selected_viewer), None)
            member_ok = (
                verify_password(password_input, member_obj.get("password_hash", ""))
                if member_obj
                else False
            )

            if fam_ok or (selected_viewer != "Tutti" and member_ok):
                st.session_state.authenticated_family = selected_family
                st.session_state.active_user = selected_viewer
                st.session_state.pending_user_switch = None
                st.rerun()
            else:
                st.error("Accesso negato: password non corretta per questa famiglia/utente.")

        with st.expander("➕ Crea una nuova Famiglia"):
            new_fam_name = st.text_input("Nome nuova famiglia", placeholder="Es. Famiglia Verdi")
            new_fam_pwd = st.text_input("Password famiglia", type="password", key="new_fam_pwd")
            new_fam_tz = st.selectbox(
                "🕒 Fuso orario famiglia",
                options=COMMON_TIMEZONES,
                index=0,
                key="new_fam_tz",
            )
            first_member = st.text_input("Primo membro (Admin)", placeholder="Es. Luca")
            first_member_pwd = st.text_input("Password primo membro", type="password", placeholder="Es. luca2026", key="new_first_mpwd")
            first_push_key = st.text_input("Pushover User Key primo membro (opzionale)", placeholder="u...")
            if st.button("Crea Famiglia", use_container_width=True):
                if not new_fam_name.strip() or not new_fam_pwd.strip() or not first_member.strip():
                    st.warning("Compila nome famiglia, password e primo membro.")
                elif new_fam_name.strip() in families_dict:
                    st.warning("Esiste già una famiglia con questo nome.")
                else:
                    m_clean = first_member.strip()
                    m_pwd_raw = first_member_pwd.strip() or f"{m_clean.lower()}2026"
                    families_dict[new_fam_name.strip()] = _build_default_family_entry(
                        password_plain=new_fam_pwd.strip(),
                        timezone_name=new_fam_tz,
                        members_seed=[
                            {
                                "name": m_clean,
                                "role": "Admin",
                                "color": "#00f0ff",
                                "icon": m_clean[0].upper(),
                                "pushover_user_key": first_push_key.strip(),
                                "password_hash": hash_password(m_pwd_raw),
                            }
                        ],
                        appointments_seed=[],
                    )
                    save_db(db)
                    st.success(f"Famiglia '{new_fam_name.strip()}' creata! Ora puoi selezionarla qui sopra.")
                    st.rerun()

    st.stop()


# =============================================================================
# AREA OPERATIVA POST-ACCESSO
# =============================================================================
current_family_name = st.session_state.authenticated_family
if current_family_name not in families_dict:
    st.session_state.authenticated_family = None
    st.rerun()

family_obj = families_dict[current_family_name]
family_tz_label = format_family_tz_label(family_obj)
family_ui_style = get_family_ui_style(family_obj)
members = family_obj.get("members", [])
member_names = [m["name"] for m in members]
appointments = family_obj.get("appointments", [])
meeting_links = family_obj.get("meeting_links", [])

with st.sidebar:
    st.markdown(
        f"""
        <div style="padding: 10px 4px 14px 4px; border-bottom: 1px solid {_hex_to_rgba(family_ui_style['secondary_color'], 0.35)};">
            <div style="color:{family_ui_style['primary_color']}; font-weight:900; font-size:0.78rem; letter-spacing:1.5px;">QUARTIER GENERALE ATTIVO</div>
            <div style="font-family:'Oswald',sans-serif; font-size:1.55rem; color:#fff;">{html.escape(current_family_name)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    viewer_choices = ["Tutti"] + member_names
    current_viewer_idx = (
        viewer_choices.index(st.session_state.active_user)
        if st.session_state.active_user in viewer_choices
        else 0
    )
    selected_sidebar_viewer = st.selectbox(
        "👤 Visualizza per utente",
        options=viewer_choices,
        index=current_viewer_idx,
        key="sidebar_viewer_select",
    )

    if selected_sidebar_viewer != st.session_state.active_user:
        if selected_sidebar_viewer == "Tutti":
            st.session_state.active_user = "Tutti"
            st.session_state.pending_user_switch = None
            st.rerun()
        else:
            st.session_state.pending_user_switch = selected_sidebar_viewer

    if st.session_state.pending_user_switch and st.session_state.pending_user_switch != st.session_state.active_user:
        target_uname = st.session_state.pending_user_switch
        target_m = next((m for m in members if m["name"] == target_uname), None)
        with st.container(border=True):
            st.markdown(f"**🔐 Password richiesta per passare a {html.escape(target_uname)}**")
            switch_pwd = st.text_input(
                f"Password {target_uname}",
                type="password",
                key=f"switch_pwd_input_{target_uname}",
            )
            sc1, sc2 = st.columns(2)
            with sc1:
                if st.button("Conferma", key="btn_confirm_user_switch", use_container_width=True):
                    if target_m and verify_password(switch_pwd, target_m.get("password_hash", "")):
                        st.session_state.active_user = target_uname
                        st.session_state.pending_user_switch = None
                        st.rerun()
                    else:
                        st.error("Password utente errata.")
            with sc2:
                if st.button("Annulla", key="btn_cancel_user_switch", use_container_width=True):
                    st.session_state.pending_user_switch = None
                    st.rerun()

    nav_page = st.radio(
        "📡 Modalità HUD",
        options=[
            "📅 Calendario Mensile",
            "🗺️ Mappa Missioni & Lista",
            "➕ Nuova Missione / Appuntamento",
            "⚙️ Impostazioni Famiglia & Password",
        ],
    )

    gh_sidebar = db.get("github_sync", {})
    if gh_sidebar.get("last_sync"):
        st.caption(f"☁️ Ultimo sync GitHub:\n{gh_sidebar['last_sync']} ({gh_sidebar.get('last_sync_mode', '')})")

    st.markdown("---")
    if st.button("🚪 Cambia Famiglia / Esci", use_container_width=True):
        st.session_state.authenticated_family = None
        st.session_state.pending_user_switch = None
        st.session_state.editing_appointment_key = None
        st.rerun()

# Header principale
st.markdown(
    f"""
    <div class="vice-hero">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
            <div>
                <div style="color:{family_ui_style['secondary_color']}; font-weight:800; font-size:0.8rem; letter-spacing:2px;">
                    VICE FAMILY HUD // {html.escape(current_family_name.upper())}
                </div>
                <h1 class="vice-hero-title">VICE FAMILY // AGENDA &amp; MISSIONI</h1>
            </div>
            <div style="text-align:right;">
                <span class="hud-pill">🕒 {html.escape(family_tz_label)}</span>
                <span class="hud-pill">👤 Utente: {html.escape(st.session_state.active_user)}</span>
                <span class="hud-pill">📌 Missioni: {len(appointments)}</span>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# Banner promemoria attivi + invio automatico Pushover senza duplicati
active_reminders = get_active_reminders(appointments, st.session_state.active_user, family_obj)
if active_reminders:
    auto_push_logs = auto_notify_active_reminders(active_reminders, family_obj, db)
    for ev_title, m_name, ok, detail in auto_push_logs:
        if ok:
            st.toast(f"🔔 Pushover automatico ({ev_title} → {m_name}): {detail}", icon="🔔")

    for ap, start_dt in active_reminders:
        place_info = (
            f"Online ({ap.get('meeting_link')})"
            if ap.get("is_online") and ap.get("meeting_link")
            else ("Meeting Online" if ap.get("is_online") else ap.get("location", ""))
        )
        sent_stamp = (ap.get("reminder_push_sent") or {}).get(ap.get("reminder", ""), "")
        auto_badge = (
            f' &nbsp;|&nbsp; <span style="color:#00ff9d; font-weight:700;">📲 Push inviata ({html.escape(sent_stamp)})</span>'
            if sent_stamp
            else ""
        )
        st.markdown(
            f"""
            <div class="reminder-alert">
                🔔 <strong>PROMEMORIA MISSIONE ({html.escape(str(ap['reminder']).upper())}):</strong>
                <b>{html.escape(str(ap['title']))}</b> — Il <b>{start_dt.strftime('%d/%m/%Y')}</b> alle <b>{html.escape(str(ap['start_time']))}</b> ({html.escape(family_tz_label)})
                presso <b>{html.escape(str(place_info))}</b> (Per: {html.escape(', '.join(ap.get('assigned_to', [])))})
                {auto_badge}
            </div>
            """,
            unsafe_allow_html=True,
        )

filtered_appointments = [
    ap
    for ap in appointments
    if st.session_state.active_user == "Tutti"
    or st.session_state.active_user in ap.get("assigned_to", [])
]
filtered_appointments.sort(key=lambda x: (x.get("date", ""), x.get("start_time", "")))


# =============================================================================
# PAGINA 0: CALENDARIO MENSILE INTERATTIVO (STILE GTA VI / VICE CITY HUD)
# =============================================================================
if nav_page == "📅 Calendario Mensile":
    st.markdown(
        f"""
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-bottom:8px;">
            <div>
                <div style="color:{family_ui_style['accent_color']}; font-size:0.75rem; font-weight:800; letter-spacing:2px; text-transform:uppercase;">
                    VICE SCHEDULE // PIANIFICAZIONE MENSILE
                </div>
                <h3 style="margin:0;">📅 Calendario Missioni</h3>
            </div>
            <span class="hud-pill">✨ Clicca un giorno o una missione per i dettagli</span>
        </div>
        <div class="vice-calendar-shell">
        """,
        unsafe_allow_html=True,
    )

    cal_events = []
    for ap in filtered_appointments:
        cat_info = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": family_ui_style["primary_color"], "badge": "M"})
        ev_color = "#525266" if ap.get("completed") else cat_info["color"]
        online_prefix = "🌐 " if ap.get("is_online") else ""
        cal_events.append(
            {
                "id": ap["id"],
                "title": f"[{cat_info['badge']}] {ap['start_time']} {online_prefix}{ap['title']} ({', '.join(ap.get('assigned_to', []))})",
                "start": f"{ap['date']}T{ap['start_time']}:00",
                "end": f"{ap['date']}T{ap['end_time']}:00",
                "backgroundColor": ev_color,
                "borderColor": ev_color,
                "textColor": "#080510" if ev_color in ["#00f0ff", "#ff9e00", "#00ff9d"] else "#ffffff",
            }
        )

    calendar_options = {
        "locale": "it",
        "initialView": "dayGridMonth",
        "firstDay": 1,
        "headerToolbar": {
            "left": "prev,next today",
            "center": "title",
            "right": "dayGridMonth,listWeek",
        },
        "buttonText": {
            "today": "Oggi",
            "month": "Mese",
            "list": "Lista Settimana",
        },
        "selectable": True,
        "dayMaxEvents": False,
    }

    cal_state = calendar(
        events=cal_events,
        options=calendar_options,
        key="vice_monthly_calendar",
    )

    st.markdown("</div>", unsafe_allow_html=True)

    if isinstance(cal_state, dict):
        if cal_state.get("eventClick"):
            clicked_ev = cal_state["eventClick"].get("event", {})
            ev_id = clicked_ev.get("id")
            match = next((x for x in filtered_appointments if x["id"] == ev_id), None)
            if match:
                st.session_state.selected_calendar_date = match["date"]
        elif cal_state.get("dateClick"):
            raw_date = cal_state["dateClick"].get("date", "")
            if raw_date:
                st.session_state.selected_calendar_date = raw_date[:10]

    try:
        default_d = datetime.strptime(st.session_state.selected_calendar_date, "%Y-%m-%d").date()
    except Exception:
        default_d = date.today()

    day_str = st.session_state.selected_calendar_date
    day_items = [ap for ap in filtered_appointments if ap.get("date") == day_str]
    day_it_label = datetime.strptime(day_str, "%Y-%m-%d").strftime("%d/%m/%Y")

    st.markdown(
        f"""
        <div class="vice-day-hud">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px;">
                <div>
                    <div style="color:{family_ui_style['secondary_color']}; font-size:0.74rem; font-weight:800; letter-spacing:2px; text-transform:uppercase;">
                        DAY BRIEFING // DETTAGLIO GIORNO
                    </div>
                    <div style="font-family:'Oswald',sans-serif; font-size:1.45rem; color:#ffffff; letter-spacing:1px; text-transform:uppercase;">
                        📌 {html.escape(day_it_label)}
                    </div>
                </div>
                <div>
                    <span class="hud-pill" style="border-color:{family_ui_style['accent_color']}; color:{family_ui_style['accent_color']};">
                        ⚡ {len(day_items)} {'MISSIONE' if len(day_items) == 1 else 'MISSIONI'}
                    </span>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    c_sel1, c_sel2 = st.columns([1.3, 2.7])
    with c_sel1:
        chosen_day = st.date_input("🗓️ Cambia data briefing", value=default_d, format="DD/MM/YYYY")
        if str(chosen_day) != st.session_state.selected_calendar_date:
            st.session_state.selected_calendar_date = str(chosen_day)
            st.rerun()
    with c_sel2:
        st.caption(
            f"Visualizzazione per **{st.session_state.active_user}** · Fuso orario: **{family_tz_label}**"
        )

    if not day_items:
        st.info("Nessun appuntamento programmato per questo giorno.")
    else:
        for ap in day_items:
            render_appointment_card(ap, family_obj, db, key_prefix="cal")


# =============================================================================
# PAGINA 1: MAPPA MISSIONI GTA + MAPPA NEURALE ONLINE + LISTA + EXPORT
# =============================================================================
elif nav_page == "🗺️ Mappa Missioni & Lista":
    col_filter1, col_filter2 = st.columns([2, 1])
    with col_filter1:
        show_completed = st.checkbox("Mostra anche le missioni completate", value=True)
    with col_filter2:
        view_mode = st.radio(
            "Layout",
            options=["Mappa + Lista", "Solo Mappa GTA", "Solo Lista"],
            horizontal=True,
            label_visibility="collapsed",
        )

    visible_appointments = [
        ap for ap in filtered_appointments if show_completed or not ap.get("completed")
    ]

    if view_mode in ["Mappa + Lista", "Solo Mappa GTA"]:
        st.subheader("🗺️ Radar Missioni & 🧠 Mappa Neurale Meeting Online")

        f_col1, f_col2 = st.columns(2)
        all_categories = list(CATEGORY_STYLES.keys())
        with f_col1:
            selected_map_categories = st.multiselect(
                "🏷️ Filtra mappa per categoria (vuoto = tutte)",
                options=all_categories,
                default=[],
                key="map_filter_categories",
            )
        with f_col2:
            selected_map_users = st.multiselect(
                "👥 Filtra mappa per utenti assegnati (vuoto = tutti)",
                options=member_names,
                default=[],
                key="map_filter_users",
            )

        map_scoped_appointments = []
        for ap in visible_appointments:
            cat_ok = (not selected_map_categories) or (ap.get("category") in selected_map_categories)
            ap_assigned = set(ap.get("assigned_to", []))
            user_ok = (not selected_map_users) or bool(ap_assigned.intersection(set(selected_map_users)))
            if cat_ok and user_ok:
                map_scoped_appointments.append(ap)

        online_active_appointments = [
            ap
            for ap in map_scoped_appointments
            if bool(ap.get("is_online")) and not bool(ap.get("completed"))
        ]

        geo_items = [
            ap
            for ap in map_scoped_appointments
            if not ap.get("is_online") and ap.get("lat") is not None and ap.get("lon") is not None
        ]
        non_geo_items = [
            ap
            for ap in map_scoped_appointments
            if not ap.get("is_online") and (ap.get("lat") is None or ap.get("lon") is None)
        ]

        if non_geo_items:
            with st.expander(f"⚠️ {len(non_geo_items)} appuntamenti senza coordinate GPS sulla mappa (clicca per localizzare)"):
                for item in non_geo_items:
                    col_a, col_b = st.columns([3, 1])
                    col_a.write(f"**{item['title']}** — {item.get('location', 'Luogo assente')}")
                    if col_b.button("📍 Trova su Mappa", key=f"geo_fix_{item['id']}"):
                        lat_f, lon_f = geocode_address(item.get("location", ""))
                        if lat_f is not None and lon_f is not None:
                            item["lat"] = lat_f
                            item["lon"] = lon_f
                            save_db(db)
                            st.success("Coordinate trovate!")
                            st.rerun()
                        else:
                            st.warning("Indirizzo non trovato: modifica la missione o inserisci coordinate manuali.")

        coords_list = [(float(ap["lat"]), float(ap["lon"])) for ap in geo_items]
        if coords_list:
            avg_lat = sum(c[0] for c in coords_list) / len(coords_list)
            avg_lon = sum(c[1] for c in coords_list) / len(coords_list)
            init_zoom = 15 if len(coords_list) == 1 else 12
        else:
            avg_lat, avg_lon = 45.5398, 10.2191
            init_zoom = 7

        gta_map = folium.Map(
            location=[avg_lat, avg_lon],
            zoom_start=init_zoom,
            tiles=None,
        )

        folium.TileLayer(
            tiles="https://server.arcgisonline.com/ArcGIS/rest/services/World_Street_Map/MapServer/tile/{z}/{y}/{x}",
            attr="Tiles &copy; Esri &mdash; Source: Esri, HERE, Garmin, USGS, Intermap, INCREMENT P, NRCAN, Esri Japan, METI, Esri China (Hong Kong), Esri (Thailand), TomTom",
            name="Vice City Radar",
            overlay=False,
            control=False,
        ).add_to(gta_map)

        for ap in geo_items:
            cat_info = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": family_ui_style["primary_color"], "badge": "M"})
            marker_color = "#6b7280" if ap.get("completed") else cat_info["color"]
            badge_char = "✓" if ap.get("completed") else cat_info["badge"]
            try:
                date_it = datetime.strptime(ap["date"], "%Y-%m-%d").strftime("%d/%m/%Y")
            except Exception:
                date_it = ap.get("date", "")

            popup_html = f"""
            <div style="font-family: Arial, sans-serif; background:#140929; color:#ffffff;
                        border:2px solid {marker_color}; box-shadow:0 0 14px {marker_color}66;
                        border-radius:10px; padding:10px; min-width:230px;">
                <div style="color:{marker_color}; font-weight:800; font-size:11px; text-transform:uppercase; letter-spacing:1px;">
                    MISSIONE // {ap.get('category', 'Famiglia')}
                </div>
                <div style="font-size:15px; font-weight:800; margin:3px 0 6px 0;">{ap['title']}</div>
                <div style="font-size:12px; color:#e6dcff;">
                    📅 <b>{date_it}</b> | ⏰ <b>{ap['start_time']} - {ap['end_time']}</b><br>
                    📍 {ap['location']}<br>
                    🔔 Promemoria: <b>{ap['reminder']}</b><br>
                    👥 Per: <b>{', '.join(ap.get('assigned_to', []))}</b>
                </div>
                <div style="margin-top:6px; padding-top:6px; border-top:1px solid #3c226b; font-size:11px; color:{family_ui_style['accent_color']};">
                    📝 {ap.get('notes') or 'Nessuna nota aggiuntiva'}
                </div>
            </div>
            """

            icon_html = f"""
            <div style="
                width: 36px; height: 36px;
                background: radial-gradient(circle at 30% 30%, #241047, #090414);
                border: 3px solid {marker_color};
                box-shadow: 0 0 {round(16 * family_ui_style['glow_intensity'])}px {marker_color}, 0 0 6px {_hex_to_rgba(family_ui_style['secondary_color'], 0.4)};
                border-radius: 50%;
                color: #ffffff;
                text-shadow: 0 0 8px {marker_color};
                font-weight: 900;
                font-size: 15px;
                display: flex;
                align-items: center;
                justify-content: center;
                font-family: Oswald, sans-serif;">
                {badge_char}
            </div>
            """

            folium.Marker(
                location=[float(ap["lat"]), float(ap["lon"])],
                popup=folium.Popup(popup_html, max_width=300),
                tooltip=f"{ap['title']} ({date_it} {ap['start_time']})",
                icon=folium.DivIcon(html=icon_html),
            ).add_to(gta_map)

        fit_bounds_script = ""
        if len(coords_list) >= 2:
            lats = [c[0] for c in coords_list]
            lons = [c[1] for c in coords_list]
            min_lat, max_lat = min(lats), max(lats)
            min_lon, max_lon = min(lons), max(lons)
            if abs(max_lat - min_lat) < 0.002 and abs(max_lon - min_lon) < 0.002:
                min_lat -= 0.004
                max_lat += 0.004
                min_lon -= 0.004
                max_lon += 0.004
            map_js_var = gta_map.get_name()
            fit_bounds_script = f"""
            <script>
                window.addEventListener('load', function() {{
                    setTimeout(function() {{
                        var mapObj = {map_js_var};
                        if (mapObj && typeof mapObj.fitBounds === 'function') {{
                            mapObj.fitBounds(
                                [[{min_lat:.6f}, {min_lon:.6f}], [{max_lat:.6f}, {max_lon:.6f}]],
                                {{ padding: [42, 42], maxZoom: 15 }}
                            );
                        }}
                    }}, 120);
                }});
            </script>
            """

        map_html = gta_map.get_root().render()
        gta_vi_radar_wrapper = f"""
        <style>
            html, body {{
                margin: 0;
                padding: 0;
                width: 100%;
                height: 100%;
                background: #090414;
                overflow: hidden;
                border-radius: {family_ui_style['card_radius']}px;
            }}
            .leaflet-tile-pane {{
                filter: invert(100%) hue-rotate(255deg) saturate(195%) brightness(92%) contrast(116%);
            }}
            .leaflet-container {{
                background: #0d051c !important;
                border: 2px solid {family_ui_style['primary_color']};
                box-shadow: 0 0 {round(22 * family_ui_style['glow_intensity'])}px {_hex_to_rgba(family_ui_style['primary_color'], min(0.85, 0.35 * family_ui_style['glow_intensity']))}, inset 0 0 {round(18 * family_ui_style['glow_intensity'])}px {_hex_to_rgba(family_ui_style['secondary_color'], min(0.75, 0.16 * family_ui_style['glow_intensity']))};
                border-radius: {family_ui_style['card_radius']}px;
                box-sizing: border-box;
            }}
        </style>
        {map_html}
        {fit_bounds_script}
        """

        col_map_left, col_neural_right = st.columns([1.45, 1.0], gap="medium")
        with col_map_left:
            components.html(gta_vi_radar_wrapper, height=450, scrolling=False)
        with col_neural_right:
            render_neural_map_box(
                online_items=online_active_appointments,
                members_list=members,
                ui_style=family_ui_style,
                height=450,
            )

    if view_mode in ["Mappa + Lista", "Solo Lista"]:
        st.subheader("📋 Registro Missioni della Famiglia")

        if visible_appointments:
            exp_c1, exp_c2, _ = st.columns([1.4, 1.4, 3.2])
            safe_fam_slug = "".join(c if c.isalnum() else "_" for c in current_family_name).strip("_")
            date_tag = datetime.now().strftime("%Y%m%d")

            with exp_c1:
                excel_bytes = build_events_excel_bytes(visible_appointments, current_family_name)
                st.download_button(
                    label="📊 Esporta Lista Excel (.xlsx)",
                    data=excel_bytes,
                    file_name=f"eventi_{safe_fam_slug}_{date_tag}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                )

            with exp_c2:
                pdf_bytes = build_events_pdf_bytes(
                    visible_appointments,
                    current_family_name,
                    st.session_state.active_user,
                )
                st.download_button(
                    label="📄 Esporta Lista PDF (.pdf)",
                    data=pdf_bytes,
                    file_name=f"eventi_{safe_fam_slug}_{date_tag}.pdf",
                    mime="application/pdf",
                    use_container_width=True,
                )

        if not visible_appointments:
            st.info("Nessun appuntamento trovato per questo filtro.")
        else:
            for ap in visible_appointments:
                render_appointment_card(ap, family_obj, db, key_prefix="list")


# =============================================================================
# PAGINA 2: AGGIUNGI NUOVO APPUNTAMENTO / MISSIONE (SINGOLO O DA TEMPLATE CSV)
# =============================================================================
elif nav_page == "➕ Nuova Missione / Appuntamento":
    tab_single, tab_csv = st.tabs(["➕ Singolo Appuntamento", "📥 Importa da Template CSV"])

    with tab_single:
        st.subheader("➕ Crea Nuova Missione Familiare")

        c1, c2 = st.columns([2, 1])
        with c1:
            title = st.text_input(
                "🎯 Titolo Appuntamento / Missione *",
                placeholder="Es. Allenamento Calcio / Riunione Online",
                key="new_ev_title",
            )
        with c2:
            category = st.selectbox(
                "🏷️ Categoria Icona Mappa",
                options=list(CATEGORY_STYLES.keys()),
                key="new_ev_category",
            )

        d1, d2, d3 = st.columns(3)
        with d1:
            ap_date = st.date_input("📅 Data", value=date.today(), format="DD/MM/YYYY", key="new_ev_date")
        with d2:
            start_t = st.time_input("⏰ Orario Inizio", value=time(17, 0), key="new_ev_start")
        with d3:
            end_t = st.time_input("🏁 Orario Fine", value=time(18, 0), key="new_ev_end")

        is_online = st.checkbox("🌐 Meeting online (disabilita indirizzo e abilita link chiamata)", value=False, key="new_ev_online")

        if not is_online:
            l1, l2 = st.columns([2, 1])
            with l1:
                location = st.text_input(
                    "📍 Luogo (Indirizzo o Città per il marker sulla mappa)",
                    placeholder="Es. Via Roma 10, Brescia",
                    key="new_ev_location",
                )
            with l2:
                reminder = st.selectbox(
                    "🔔 Promemoria",
                    options=REMINDER_OPTIONS,
                    index=5,
                    key="new_ev_reminder_pres",
                )
            meeting_link = ""
            manual_lat = ""
            manual_lon = ""
            with st.expander("🧭 Coordinate GPS manuali (opzionale)"):
                g1, g2 = st.columns(2)
                manual_lat = g1.text_input("Latitudine (es. 45.5398)", value="", key="new_ev_lat")
                manual_lon = g2.text_input("Longitudine (es. 10.2191)", value="", key="new_ev_lon")
        else:
            location = "Meeting Online"
            manual_lat = ""
            manual_lon = ""
            link_options = ["— Seleziona un link salvato —", "— Inserisci / modifica manualmente —"] + [
                f"{item['label']} ({item['url']})" for item in meeting_links
            ]
            col_lnk_sel, col_rem_on = st.columns([2, 1])
            with col_lnk_sel:
                selected_link_opt = st.selectbox(
                    "🔗 Scegli dall'elenco link salvati nel pannello Admin",
                    options=link_options,
                    key="new_ev_link_select",
                )
            with col_rem_on:
                reminder = st.selectbox(
                    "🔔 Promemoria",
                    options=REMINDER_OPTIONS,
                    index=5,
                    key="new_ev_reminder_on",
                )

            default_url_val = ""
            if selected_link_opt not in ("— Seleziona un link salvato —", "— Inserisci / modifica manualmente —"):
                idx_found = link_options.index(selected_link_opt) - 2
                if 0 <= idx_found < len(meeting_links):
                    default_url_val = meeting_links[idx_found]["url"]

            meeting_link = st.text_input(
                "🔗 Link alla chiamata online *",
                value=default_url_val,
                placeholder="https://meet.google.com/... oppure https://zoom.us/j/...",
                key="new_ev_meeting_link",
            )

        assigned_to = st.multiselect(
            "👥 A quali membri della famiglia deve comparire ed essere ricordato? *",
            options=member_names,
            default=member_names,
            key="new_ev_assigned",
        )

        notes = st.text_area(
            "📝 Note della missione",
            placeholder="Inserisci dettagli utili, documenti da portare, codice accesso call...",
            key="new_ev_notes",
        )

        send_push_now = st.checkbox(
            "🔔 Invia subito notifica Pushover ai membri assegnati",
            value=False,
            key="new_ev_push",
        )

        if st.button("🚀 SALVA MISSIONE", use_container_width=True, key="btn_save_mission"):
            if not title.strip():
                st.error("Inserisci il titolo dell'appuntamento.")
            elif not assigned_to:
                st.error("Seleziona almeno un membro della famiglia a cui assegnare l'appuntamento.")
            elif end_t < start_t:
                st.error("L'orario di fine non può essere precedente all'orario di inizio.")
            elif is_online and not meeting_link.strip():
                st.error("Per un meeting online inserisci o seleziona il link alla chiamata.")
            else:
                lat, lon = None, None
                if not is_online:
                    if manual_lat.strip() and manual_lon.strip():
                        try:
                            lat = float(manual_lat.strip().replace(",", "."))
                            lon = float(manual_lon.strip().replace(",", "."))
                        except ValueError:
                            st.warning("Coordinate manuali non valide, provo con la ricerca automatica dell'indirizzo.")

                    if lat is None and location.strip() and location.strip() != "Luogo non specificato":
                        with st.spinner("Localizzazione punto missione sul radar..."):
                            lat, lon = geocode_address(location.strip())

                new_ap = {
                    "id": f"MIS-{uuid.uuid4().hex[:6].upper()}",
                    "title": title.strip(),
                    "category": category,
                    "date": str(ap_date),
                    "start_time": start_t.strftime("%H:%M"),
                    "end_time": end_t.strftime("%H:%M"),
                    "location": "Meeting Online" if is_online else (location.strip() or "Luogo non specificato"),
                    "lat": lat,
                    "lon": lon,
                    "is_online": is_online,
                    "meeting_link": meeting_link.strip() if is_online else "",
                    "reminder": reminder,
                    "assigned_to": assigned_to,
                    "notes": notes.strip(),
                    "completed": False,
                    "push_last_sent": "",
                    "reminder_push_sent": {},
                }

                if send_push_now:
                    push_results = notify_appointment_pushover(new_ap, family_obj, is_auto_reminder=False)
                    for m_name, ok, detail in push_results:
                        if ok:
                            st.success(f"Pushover {m_name}: {detail}")
                        else:
                            st.warning(f"Pushover {m_name}: {detail}")

                family_obj["appointments"].append(new_ap)
                save_db(db)

                if is_online:
                    st.success(f"Meeting online '{title}' salvato!")
                elif lat is not None:
                    st.success(f"Missione '{title}' salvata e posizionata sulla mappa!")
                else:
                    st.warning(
                        f"Missione '{title}' salvata! Indirizzo non geocodificato automaticamente: potrai localizzarlo dalla mappa o inserire coordinate GPS."
                    )

    with tab_csv:
        st.subheader("📥 Caricamento Massivo Eventi via Template CSV")
        st.markdown(
            "1. Scarica il **Template CSV** qui sotto.\n"
            "2. Compila una riga per ogni evento (`date` in formato `YYYY-MM-DD` o `DD/MM/YYYY`, `assigned_to` con i nomi dei membri separati da `;`, `is_online` su `SI`/`NO` e `meeting_link` per le call).\n"
            "3. Carica il file CSV compilato per importare tutti gli eventi nel calendario e nella lista."
        )

        tpl_bytes = generate_csv_template_bytes(member_names)
        st.download_button(
            label="⬇️ Scarica Template CSV",
            data=tpl_bytes,
            file_name="template_eventi_vice_family.csv",
            mime="text/csv",
        )

        st.markdown("---")
        uploaded_csv = st.file_uploader("Carica il file CSV compilato", type=["csv"], key="upload_events_csv")
        geo_on_import = st.checkbox(
            "Localizza automaticamente gli indirizzi fisici sulla mappa durante l'importazione",
            value=False,
        )

        if uploaded_csv is not None:
            if st.button("🚀 Importa Eventi dal CSV", use_container_width=True):
                with st.spinner("Importazione eventi in corso..."):
                    imported_n, import_errors = import_events_from_csv(
                        uploaded_file=uploaded_csv,
                        family_obj=family_obj,
                        member_names=member_names,
                        auto_geocode=geo_on_import,
                    )
                if imported_n > 0:
                    save_db(db)
                    st.success(f"Importati con successo {imported_n} eventi in '{current_family_name}'!")
                if import_errors:
                    for err_msg in import_errors:
                        st.warning(err_msg)


# =============================================================================
# PAGINA 3: PANNELLO ADMIN (FUSO ORARIO, PASSWORD, MEMBRI, APP, LINK, PO & GH)
# =============================================================================
elif nav_page == "⚙️ Impostazioni Famiglia & Password":
    st.subheader(f"⚙️ Pannello Admin — {current_family_name}")

    tab_tz, tab_pwd, tab_members, tab_app, tab_links, tab_po, tab_gh, tab_fams = st.tabs(
        [
            "🕒 Fuso Orario",
            "🔐 Password Famiglia & Utenti",
            "👥 Membri & Pushover",
            "🎨 APP (Grafica & Glow)",
            "🔗 Link Meeting Online",
            "🔔 Pushover",
            "☁️ Sincronizza GitHub",
            "🏠 Famiglie",
        ]
    )

    with tab_tz:
        st.markdown(
            "Imposta il **fuso orario** (IANA timezone) e, se necessario, una **compensazione manuale in ore** per questa famiglia."
        )
        curr_tz = get_family_timezone_name(family_obj)
        curr_offset = get_family_tz_offset_hours(family_obj)
        tz_choices = list(COMMON_TIMEZONES)
        if curr_tz not in tz_choices:
            tz_choices.insert(0, curr_tz)

        sel_tz = st.selectbox(
            "Seleziona fuso orario",
            options=tz_choices,
            index=tz_choices.index(curr_tz),
            key="admin_tz_select",
        )
        custom_tz = st.text_input(
            "Oppure inserisci un fuso orario IANA personalizzato (opzionale)",
            value="",
            placeholder="Es. Europe/Vienna oppure Asia/Dubai",
            key="admin_tz_custom",
        )
        offset_options = list(range(-4, 5))
        sel_offset = st.selectbox(
            "Compensazione manuale in ore (es. +1 se l'orario risulta un'ora indietro)",
            options=offset_options,
            index=offset_options.index(curr_offset) if curr_offset in offset_options else 4,
            format_func=lambda x: f"{x:+d} ore" if x != 0 else "0 ore (nessuna compensazione)",
            key="admin_tz_offset",
        )

        st.caption(f"Ora attuale calcolata per la famiglia: **{family_now(family_obj).strftime('%d/%m/%Y %H:%M:%S')}**")

        if st.button("💾 Salva Fuso Orario"):
            target_tz = custom_tz.strip() or sel_tz
            try:
                ZoneInfo(target_tz)
                family_obj["timezone"] = target_tz
                family_obj["timezone_offset_hours"] = int(sel_offset)
                save_db(db)
                st.success(f"Fuso orario aggiornato su '{format_family_tz_label(family_obj)}'.")
                st.rerun()
            except Exception:
                st.error(f"Fuso orario '{target_tz}' non valido. Usa un nome IANA valido (es. Europe/Rome, America/New_York).")

    with tab_pwd:
        st.markdown("### 🔐 Cambia Password Famiglia")
        old_pwd = st.text_input("Password famiglia attuale", type="password", key="admin_old_fpwd")
        new_pwd1 = st.text_input("Nuova password famiglia", type="password", key="admin_new_fpwd1")
        new_pwd2 = st.text_input("Conferma nuova password famiglia", type="password", key="admin_new_fpwd2")

        if st.button("Aggiorna Password Famiglia"):
            if not verify_password(old_pwd, family_obj.get("password", "")):
                st.error("La password famiglia attuale non è corretta.")
            elif len(new_pwd1.strip()) < 4:
                st.warning("Scegli una nuova password di almeno 4 caratteri.")
            elif new_pwd1 != new_pwd2:
                st.error("Le due nuove password non coincidono.")
            else:
                family_obj["password"] = hash_password(new_pwd1.strip())
                save_db(db)
                st.success("Password famiglia aggiornata con successo!")

        st.markdown("---")
        st.markdown("### 👤 Imposta / Cambia Password Individuale Utente")
        st.caption("Ogni membro usa la propria password quando si passa a quel profilo dalla barra laterale.")
        if member_names:
            target_m_pwd_name = st.selectbox("Seleziona membro", options=member_names, key="admin_mpwd_user")
            new_mpwd1 = st.text_input("Nuova password utente", type="password", key="admin_mpwd_1")
            new_mpwd2 = st.text_input("Conferma nuova password utente", type="password", key="admin_mpwd_2")
            if st.button("💾 Aggiorna Password Utente"):
                if len(new_mpwd1.strip()) < 4:
                    st.warning("Scegli una password utente di almeno 4 caratteri.")
                elif new_mpwd1 != new_mpwd2:
                    st.error("Le due password utente non coincidono.")
                else:
                    m_obj = next((m for m in members if m["name"] == target_m_pwd_name), None)
                    if m_obj is not None:
                        m_obj["password_hash"] = hash_password(new_mpwd1.strip())
                        save_db(db)
                        st.success(f"Password aggiornata per {target_m_pwd_name}!")

    with tab_members:
        st.markdown("Gestisci gli utenti registrati e le relative **Pushover User Key** individuali (opzionali se usi una chiave predefinita/di gruppo).")
        if members:
            df_members = pd.DataFrame(members)[["name", "role", "pushover_user_key", "color"]]
            df_members.columns = ["Nome", "Ruolo", "Pushover User Key", "Colore HUD"]
            st.dataframe(df_members, use_container_width=True, hide_index=True)

            edit_m_name = st.selectbox("Aggiorna Pushover User Key per", options=member_names, key="edit_po_key_sel")
            current_m = next((m for m in members if m["name"] == edit_m_name), {})
            updated_po_key = st.text_input(
                "Pushover User Key membro",
                value=current_m.get("pushover_user_key", ""),
                placeholder="u...",
                key="edit_po_key_val",
            )
            if st.button("💾 Salva Pushover Key Membro"):
                current_m["pushover_user_key"] = updated_po_key.strip()
                save_db(db)
                st.success(f"Pushover User Key aggiornata per {edit_m_name}.")
                st.rerun()

        st.markdown("---")
        c_m1, c_m2, c_m3, c_m4 = st.columns([2, 1, 1.5, 0.8])
        with c_m1:
            add_name = st.text_input("Nome nuovo membro", placeholder="Es. Nonna Maria")
        with c_m2:
            add_role = st.selectbox("Ruolo", ["Membro", "Admin"])
        with c_m3:
            add_po_key = st.text_input("Pushover User Key", placeholder="u...")
        with c_m4:
            add_color = st.color_picker("Colore", "#00f0ff")

        add_member_pwd = st.text_input(
            "Password personale nuovo membro (se vuoto: `<nome>2026`)",
            type="password",
            key="add_member_pwd_input",
        )

        if st.button("➕ Aggiungi Membro alla Famiglia"):
            if not add_name.strip():
                st.warning("Inserisci un nome valido.")
            elif add_name.strip() in member_names:
                st.warning("Questo membro è già registrato.")
            else:
                clean_n = add_name.strip()
                raw_mp = add_member_pwd.strip() or f"{clean_n.lower().replace(' ', '')}2026"
                family_obj["members"].append(
                    {
                        "name": clean_n,
                        "role": add_role,
                        "color": add_color,
                        "icon": clean_n[0].upper(),
                        "pushover_user_key": add_po_key.strip(),
                        "password_hash": hash_password(raw_mp),
                    }
                )
                save_db(db)
                st.success(f"{clean_n} aggiunto alla famiglia!")
                st.rerun()

        if len(members) > 1:
            rem_member = st.selectbox("Rimuovi membro", options=member_names, key="rem_mem_sel")
            if st.button("🗑️ Rimuovi Membro Selezionato"):
                family_obj["members"] = [m for m in members if m["name"] != rem_member]
                if st.session_state.active_user == rem_member:
                    st.session_state.active_user = "Tutti"
                save_db(db)
                st.success(f"{rem_member} rimosso.")
                st.rerun()

    with tab_app:
        st.markdown(
            "Personalizza l'aspetto visivo dell'**APP** per questa famiglia: colori neon, **intensità del glow** e arrotondamento card."
        )
        g_col1, g_col2, g_col3 = st.columns(3)
        with g_col1:
            ui_prim = st.color_picker("Colore Neon Primario", value=family_ui_style["primary_color"], key="ui_pick_prim")
        with g_col2:
            ui_sec = st.color_picker("Colore Neon Secondario", value=family_ui_style["secondary_color"], key="ui_pick_sec")
        with g_col3:
            ui_acc = st.color_picker("Colore Accento / Tramonto", value=family_ui_style["accent_color"], key="ui_pick_acc")

        s_col1, s_col2 = st.columns(2)
        with s_col1:
            ui_glow = st.slider(
                "✨ Intensità del Glow",
                min_value=0.0,
                max_value=2.5,
                value=float(family_ui_style["glow_intensity"]),
                step=0.1,
                key="ui_slider_glow",
            )
        with s_col2:
            ui_radius = st.slider(
                "⬜ Arrotondamento Card & Pannelli (px)",
                min_value=2,
                max_value=28,
                value=int(family_ui_style["card_radius"]),
                step=1,
                key="ui_slider_radius",
            )

        b_ui1, b_ui2 = st.columns(2)
        with b_ui1:
            if st.button("💾 Salva Grafica APP", use_container_width=True):
                family_obj["ui_style"] = {
                    "primary_color": ui_prim,
                    "secondary_color": ui_sec,
                    "accent_color": ui_acc,
                    "glow_intensity": float(ui_glow),
                    "card_radius": int(ui_radius),
                }
                save_db(db)
                st.success("Impostazioni grafiche salvate!")
                st.rerun()
        with b_ui2:
            if st.button("↩️ Ripristina Default Vice City", use_container_width=True):
                family_obj["ui_style"] = dict(DEFAULT_UI_STYLE)
                save_db(db)
                st.success("Stile predefinito ripristinato!")
                st.rerun()

    with tab_links:
        st.markdown(
            "Gestisci l'elenco dei **link per meeting online** (Google Meet, Zoom, Teams, ecc.) da selezionare rapidamente quando crei un evento online."
        )

        if meeting_links:
            df_links = pd.DataFrame(meeting_links)
            df_links.columns = ["Etichetta", "Link Chiamata"]
            st.dataframe(df_links, use_container_width=True, hide_index=True)

            link_labels_list = [f"{idx + 1}. {item['label']} — {item['url']}" for idx, item in enumerate(meeting_links)]
            del_link_sel = st.selectbox("Rimuovi un link dall'elenco", options=link_labels_list, key="del_meeting_link_sel")
            if st.button("🗑️ Elimina Link Selezionato"):
                del_idx = link_labels_list.index(del_link_sel)
                family_obj["meeting_links"].pop(del_idx)
                save_db(db)
                st.success("Link rimosso dall'elenco.")
                st.rerun()
        else:
            st.info("Nessun link salvato al momento. Aggiungine uno singolarmente o carica un file CSV qui sotto.")

        st.markdown("---")
        st.markdown("### ➕ Aggiungi Link Singolo")
        l_col1, l_col2 = st.columns([1.2, 2.3])
        with l_col1:
            new_link_label = st.text_input("Etichetta / Nome call", placeholder="Es. Meet Pediatra")
        with l_col2:
            new_link_url = st.text_input("URL chiamata *", placeholder="https://meet.google.com/...")

        if st.button("💾 Salva Link Singolo"):
            u_clean = new_link_url.strip()
            lbl_clean = new_link_label.strip() or u_clean
            if not u_clean:
                st.warning("Inserisci l'URL del meeting.")
            elif not (u_clean.startswith("http://") or u_clean.startswith("https://")):
                st.warning("Il link deve iniziare con http:// o https://.")
            else:
                family_obj.setdefault("meeting_links", []).append({"label": lbl_clean, "url": u_clean})
                save_db(db)
                st.success(f"Link '{lbl_clean}' aggiunto!")
                st.rerun()

        st.markdown("---")
        st.markdown("### 📥 Importa Elenco Link da File CSV")
        links_tpl_bytes = generate_meeting_links_csv_template_bytes()
        st.download_button(
            label="⬇️ Scarica Template CSV Link",
            data=links_tpl_bytes,
            file_name="template_link_meeting.csv",
            mime="text/csv",
        )
        uploaded_links_csv = st.file_uploader("Carica CSV link meeting", type=["csv"], key="upload_links_csv")
        if uploaded_links_csv is not None:
            if st.button("📥 Importa Link dal CSV", use_container_width=True):
                added_n, link_errs = import_meeting_links_from_csv(uploaded_links_csv, family_obj)
                if added_n > 0:
                    save_db(db)
                    st.success(f"Importati {added_n} nuovi link meeting!")
                for e in link_errs:
                    st.warning(e)
                if added_n > 0:
                    st.rerun()

    with tab_po:
        st.markdown(
            "Configura **Pushover** per inviare notifiche push rapide (manuali e automatiche sui promemoria attivi) su iOS, Android e desktop. "
            "Per sicurezza, l'API Token non viene scritto in chiaro su `family_database.json`: imposta `PUSHOVER_API_TOKEN` in `st.secrets` o variabili d'ambiente (oppure inseriscilo qui per la sessione attiva)."
        )
        po_cfg = family_obj.get("pushover_config", {})
        res_po_token, res_po_user = get_resolved_pushover_credentials(po_cfg)

        po_api_token = st.text_input(
            "Pushover Application API Token",
            value=res_po_token,
            type="password",
            placeholder="Token applicazione Pushover",
        )
        po_default_user = st.text_input(
            "Pushover Default User / Group Key (usata se il membro non ha una chiave propria)",
            value=res_po_user,
            placeholder="Chiave utente o gruppo Pushover",
        )
        prio_choices = [-2, -1, 0, 1]
        prio_labels = {
            -2: "-2 (Nessun suono/notifica)",
            -1: "-1 (Silenziosa)",
            0: "0 (Normale)",
            1: "1 (Alta priorità)",
        }
        curr_prio = int(po_cfg.get("priority", 0))
        po_priority = st.selectbox(
            "Priorità notifiche",
            options=prio_choices,
            index=prio_choices.index(curr_prio) if curr_prio in prio_choices else 2,
            format_func=lambda x: prio_labels.get(x, str(x)),
        )

        p_b1, p_b2 = st.columns(2)
        with p_b1:
            if st.button("💾 Salva Configurazione Pushover", use_container_width=True):
                family_obj["pushover_config"] = {
                    "api_token": po_api_token.strip(),
                    "default_user_key": po_default_user.strip(),
                    "priority": int(po_priority),
                }
                save_db(db)
                st.success("Configurazione Pushover salvata (il token non viene salvato nel JSON).")
        with p_b2:
            if st.button("🧪 Invia Notifica di Prova", use_container_width=True):
                test_ok, test_info = send_pushover_notification(
                    message=f"Notifica di test per {current_family_name} ({family_now(family_obj).strftime('%d/%m/%Y %H:%M')})",
                    user_key=po_default_user.strip(),
                    api_token=po_api_token.strip(),
                    title="VICE FAMILY // TEST PUSHOVER",
                    priority=int(po_priority),
                )
                if test_ok:
                    st.success(test_info)
                else:
                    st.error(test_info)

    with tab_gh:
        st.markdown(
            "Sincronizza **`family_database.json`** su GitHub manualmente o in automatico in background **ogni 2 minuti**. "
            "I token vengono esclusi automaticamente dal file JSON per evitare blocchi di GitHub Secret Scanning."
        )
        gh_cfg = db.setdefault("github_sync", default_github_config())
        resolved_gh_token = get_resolved_github_token(gh_cfg)

        c_g1, c_g2 = st.columns(2)
        with c_g1:
            gh_enabled = st.checkbox("Abilita sincronizzazione GitHub", value=bool(gh_cfg.get("enabled", False)))
        with c_g2:
            gh_auto = st.checkbox(
                "Sincronizzazione automatica in background ogni 2 minuti",
                value=bool(gh_cfg.get("auto_sync_enabled", True)),
            )

        gh_token = st.text_input(
            "GitHub Personal Access Token (letto da secrets/ambiente o sessione; non salvato nel JSON)",
            value=resolved_gh_token,
            type="password",
            placeholder="github_pat_...",
        )

        c_r1, c_r2 = st.columns(2)
        with c_r1:
            gh_owner = st.text_input("Owner (utente o organizzazione)", value=gh_cfg.get("owner", ""), placeholder="es. mirko-dev")
        with c_r2:
            gh_repo = st.text_input("Repository", value=gh_cfg.get("repo", ""), placeholder="es. family_home_hud")

        c_p1, c_p2 = st.columns(2)
        with c_p1:
            gh_path = st.text_input("Percorso file nel repo", value=gh_cfg.get("path", JSON_DB_PATH))
        with c_p2:
            gh_branch = st.text_input("Branch", value=gh_cfg.get("branch", "main"))

        btn_save_gh, btn_sync_now = st.columns([1.3, 1.4])
        with btn_save_gh:
            if st.button("💾 Salva Impostazioni GitHub", use_container_width=True):
                gh_cfg.update(
                    {
                        "enabled": gh_enabled,
                        "auto_sync_enabled": gh_auto,
                        "token": gh_token.strip(),
                        "owner": gh_owner.strip(),
                        "repo": gh_repo.strip(),
                        "path": gh_path.strip() or JSON_DB_PATH,
                        "branch": gh_branch.strip() or "main",
                    }
                )
                save_db(db)
                st.success("Impostazioni GitHub salvate (senza token nel JSON su disco).")

        with btn_sync_now:
            sync_clicked = st.button("☁️ Sincronizza family_database.json su GitHub", use_container_width=True)

        if sync_clicked:
            gh_cfg.update(
                {
                    "enabled": True,
                    "auto_sync_enabled": gh_auto,
                    "token": gh_token.strip(),
                    "owner": gh_owner.strip(),
                    "repo": gh_repo.strip(),
                    "path": gh_path.strip() or JSON_DB_PATH,
                    "branch": gh_branch.strip() or "main",
                }
            )
            save_db(db)
            with st.spinner("Sincronizzazione di family_database.json su GitHub in corso..."):
                ok, detail = push_json_to_github(gh_cfg, mode="manuale")
            record_github_sync_result("manuale", ok, detail)
            if ok:
                st.success(f"Sincronizzazione completata: {detail}")
            else:
                st.error(f"Sincronizzazione non riuscita: {detail}")
            st.rerun()

        last_sync_dt = gh_cfg.get("last_sync") or "Mai eseguita"
        last_sync_mode = gh_cfg.get("last_sync_mode") or "-"
        last_sync_status = gh_cfg.get("last_sync_status") or "In attesa"

        st.markdown(
            f"""
            <div class="sync-box">
                <div style="color:{family_ui_style['secondary_color']}; font-weight:800; font-size:0.85rem; text-transform:uppercase; letter-spacing:1px;">
                    🕒 Stato Ultima Sincronizzazione
                </div>
                <div style="margin-top:6px; font-size:0.95rem; color:#ffffff;">
                    <b>Data e ora:</b> {last_sync_dt} &nbsp;|&nbsp; <b>Modalità:</b> {html.escape(str(last_sync_mode))}
                </div>
                <div style="margin-top:4px; font-size:0.86rem; color:#d6ccf5;">
                    <b>Esito:</b> {html.escape(str(last_sync_status))}
                </div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    with tab_fams:
        st.markdown("### 🏠 Gestione & Eliminazione Famiglie")
        all_fam_names = list(families_dict.keys())
        fam_summary_rows = [
            {
                "Famiglia": fn,
                "Membri": len(families_dict[fn].get("members", [])),
                "Missioni": len(families_dict[fn].get("appointments", [])),
                "Fuso Orario": format_family_tz_label(families_dict[fn]),
            }
            for fn in all_fam_names
        ]
        st.dataframe(pd.DataFrame(fam_summary_rows), use_container_width=True, hide_index=True)

        st.markdown("---")
        st.markdown("#### 🗑️ Elimina una Famiglia")
        st.warning("L'eliminazione rimuove definitivamente la famiglia, i suoi membri e le sue missioni dal database.")
        fam_to_delete = st.selectbox("Seleziona famiglia da eliminare", options=all_fam_names, key="del_fam_select")
        del_fam_pwd = st.text_input(
            f"Conferma password di '{fam_to_delete}'",
            type="password",
            key="del_fam_pwd_confirm",
        )
        del_fam_ack = st.checkbox("Confermo di voler eliminare definitivamente questa famiglia", key="del_fam_ack")

        if st.button("🗑️ ELIMINA FAMIGLIA DEFINITIVAMENTE", key="btn_delete_family"):
            target_fam_obj = families_dict.get(fam_to_delete)
            if not target_fam_obj:
                st.error("Famiglia non trovata.")
            elif not verify_password(del_fam_pwd, target_fam_obj.get("password", "")):
                st.error("Password della famiglia non corretta.")
            elif not del_fam_ack:
                st.warning("Spunta la casella di conferma prima di eliminare.")
            else:
                was_current = (fam_to_delete == current_family_name)
                del families_dict[fam_to_delete]
                if not families_dict:
                    families_dict["Famiglia Rossi"] = _build_default_family_entry("vice2026")
                save_db(db)
                st.session_state.editing_appointment_key = None
                st.session_state.pending_user_switch = None
                if was_current:
                    st.session_state.authenticated_family = None
                    st.session_state.active_user = "Tutti"
                st.success(f"Famiglia '{fam_to_delete}' eliminata.")
                st.rerun()
