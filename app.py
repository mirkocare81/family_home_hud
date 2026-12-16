import csv
import hashlib
import html
import io
import json
import os
import sqlite3
import uuid
from datetime import date, datetime, timedelta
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

# ==============================================================================
# COSTANTI & CONFIGURAZIONE VICE FAMILY
# ==============================================================================
JSON_DB_PATH = "family_database.json"
SQLITE_DB_PATH = "family_database.sqlite"
PUSHOVER_MESSAGES_URL = "https://api.pushover.net/1/messages.json"

DEFAULT_UI_STYLE = {
    "primary_color": "#ff2a85",
    "secondary_color": "#00f0ff",
    "accent_color": "#ff9e00",
    "glow_intensity": 1.0,
    "card_radius": 14,
}

CATEGORY_STYLES = {
    "Famiglia": {"color": "#ff2a85", "badge": "F"},
    "Scuola": {"color": "#00f0ff", "badge": "S"},
    "Sport": {"color": "#00ff9d", "badge": "G"},
    "Salute": {"color": "#ff9e00", "badge": "H"},
    "Lavoro": {"color": "#a855f7", "badge": "W"},
    "Online": {"color": "#38bdf8", "badge": "O"},
}

REMINDER_OPTIONS = [
    "Nessuno",
    "5 minuti prima",
    "15 minuti prima",
    "30 minuti prima",
    "1 ora prima",
    "2 ore prima",
    "1 giorno prima",
    "1 settimana prima",
    "1 mese prima",
]

COMMON_TIMEZONES = [
    "Europe/Rome",
    "Europe/Berlin",
    "Europe/Paris",
    "Europe/Zurich",
    "Europe/London",
    "America/New_York",
    "America/Los_Angeles",
]

st.set_page_config(
    page_title="VICE FAMILY // Agenda & Missioni",
    page_icon="🌴",
    layout="wide",
    initial_sidebar_state="expanded",
)


# ==============================================================================
# SICUREZZA PASSWORD, FUSO ORARIO & STILE HUD
# ==============================================================================
def hash_password(plain_pwd: str) -> str:
    salt = uuid.uuid4().hex
    digest = hashlib.pbkdf2_hmac("sha256", plain_pwd.encode("utf-8"), salt.encode("utf-8"), 120_000).hex()
    return f"{salt}${digest}"


def verify_password(plain_pwd: str, stored_hash: str) -> bool:
    if not plain_pwd or not stored_hash:
        return False
    if "$" not in stored_hash:
        return plain_pwd == stored_hash
    salt, digest = stored_hash.split("$", 1)
    check = hashlib.pbkdf2_hmac("sha256", plain_pwd.encode("utf-8"), salt.encode("utf-8"), 120_000).hex()
    return check == digest


def get_family_ui_style(source_obj: dict | None) -> dict:
    raw = (source_obj or {}).get("ui_style") if isinstance(source_obj, dict) else {}
    merged = dict(DEFAULT_UI_STYLE)
    if isinstance(raw, dict):
        merged.update({k: v for k, v in raw.items() if v is not None})
    return merged


def get_family_timezone_name(family_obj: dict) -> str:
    tz_name = str((family_obj or {}).get("timezone") or "Europe/Rome").strip()
    try:
        ZoneInfo(tz_name)
        return tz_name
    except Exception:
        return "Europe/Rome"


def get_family_tz_offset_hours(family_obj: dict) -> int:
    try:
        return int((family_obj or {}).get("timezone_offset_hours", 0))
    except Exception:
        return 0


def format_family_tz_label(family_obj: dict) -> str:
    tz_name = get_family_timezone_name(family_obj)
    offset = get_family_tz_offset_hours(family_obj)
    return f"{tz_name} ({offset:+d}h)" if offset != 0 else tz_name


def family_now(family_obj: dict) -> datetime:
    tz = ZoneInfo(get_family_timezone_name(family_obj))
    offset = get_family_tz_offset_hours(family_obj)
    return datetime.now(tz) + timedelta(hours=offset)


def _hex_to_rgba(hex_color: str, alpha: float) -> str:
    clean = (hex_color or "#ff2a85").lstrip("#")
    if len(clean) != 6:
        clean = "ff2a85"
    r = int(clean[0:2], 16)
    g = int(clean[2:4], 16)
    b = int(clean[4:6], 16)
    return f"rgba({r}, {g}, {b}, {alpha:.2f})"


def inject_gta_vi_css(ui_style: dict | None = None) -> None:
    st_cfg = get_family_ui_style(ui_style)
    c_prim = st_cfg["primary_color"]
    c_sec = st_cfg["secondary_color"]
    c_acc = st_cfg["accent_color"]
    glow = float(st_cfg["glow_intensity"])
    rad = int(st_cfg["card_radius"])

    st.markdown(
        f"""
        <style>
        .stApp {{
            background: radial-gradient(circle at 15% 10%, {_hex_to_rgba(c_prim, 0.14)}, transparent 45%),
                        radial-gradient(circle at 85% 20%, {_hex_to_rgba(c_sec, 0.12)}, transparent 45%),
                        #080510;
            color: #f8f5ff;
        }}
        .vice-hero {{
            background: linear-gradient(135deg, rgba(24, 11, 52, 0.92), rgba(11, 6, 26, 0.96));
            border: 1.5px solid {_hex_to_rgba(c_prim, 0.65)};
            border-radius: {rad}px;
            padding: 20px 24px;
            box-shadow: 0 0 {round(20 * glow)}px {_hex_to_rgba(c_prim, min(0.8, 0.35 * glow))};
            margin-bottom: 16px;
        }}
        .vice-hero-title {{
            margin: 4px 0 6px 0;
            font-size: 2rem;
            font-weight: 900;
            letter-spacing: 1px;
            background: linear-gradient(90deg, {c_prim}, {c_sec}, {c_acc});
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }}
        .vice-hero-sub {{
            margin: 0;
            color: #d6ccf5;
            font-size: 0.96rem;
        }}
        .mission-card {{
            background: linear-gradient(145deg, rgba(22, 11, 46, 0.92), rgba(10, 6, 22, 0.96));
            border-left: 5px solid {c_prim};
            border-top: 1px solid rgba(255,255,255,0.08);
            border-right: 1px solid rgba(255,255,255,0.08);
            border-bottom: 1px solid rgba(255,255,255,0.08);
            border-radius: {rad}px;
            padding: 14px 16px;
            margin-bottom: 12px;
            box-shadow: 0 0 {round(12 * glow)}px {_hex_to_rgba(c_prim, min(0.6, 0.18 * glow))};
        }}
        .hud-pill {{
            display: inline-block;
            padding: 3px 10px;
            border-radius: 999px;
            font-size: 0.76rem;
            font-weight: 700;
            border: 1px solid {_hex_to_rgba(c_sec, 0.65)};
            color: {c_sec};
            background: rgba(0, 240, 255, 0.07);
            margin-right: 6px;
            margin-bottom: 4px;
        }}
        .sync-box {{
            background: rgba(18, 9, 38, 0.9);
            border: 1px solid {_hex_to_rgba(c_sec, 0.45)};
            border-radius: {rad}px;
            padding: 12px 16px;
            margin-top: 10px;
        }}
        .vice-calendar-shell .fc {{
            background: rgba(13, 7, 28, 0.92);
            color: #f8f5ff;
            border-radius: {rad}px;
            padding: 10px;
            border: 1px solid {_hex_to_rgba(c_sec, 0.35)};
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )


# ==============================================================================
# DATABASE JSON + SQLITE & GITHUB SYNC
# ==============================================================================
def default_github_config() -> dict:
    return {
        "enabled": False,
        "auto_sync_enabled": True,
        "token": "",
        "owner": "",
        "repo": "",
        "path": JSON_DB_PATH,
        "branch": "main",
        "last_sync": "",
        "last_sync_mode": "",
        "last_sync_status": "",
    }


def _build_default_family_entry(
    password_plain: str = "vice2026",
    timezone_name: str = "Europe/Rome",
    members_seed: list | None = None,
    appointments_seed: list | None = None,
) -> dict:
    members = members_seed if members_seed is not None else [
        {
            "name": "Mirko",
            "role": "Admin",
            "color": "#ff2a85",
            "icon": "M",
            "pushover_user_key": "",
            "password_hash": hash_password("mirko2026"),
        },
        {
            "name": "Elena",
            "role": "Membro",
            "color": "#00f0ff",
            "icon": "E",
            "pushover_user_key": "",
            "password_hash": hash_password("elena2026"),
        },
    ]
    return {
        "password": hash_password(password_plain),
        "timezone": timezone_name,
        "timezone_offset_hours": 0,
        "ui_style": dict(DEFAULT_UI_STYLE),
        "members": members,
        "appointments": appointments_seed if appointments_seed is not None else [],
        "meeting_links": [
            {"label": "Google Meet Famiglia", "url": "https://meet.google.com/new"},
        ],
        "pushover_config": {
            "api_token": "",
            "default_user_key": "",
            "priority": 0,
        },
    }


def _default_db_payload() -> dict:
    return {
        "families": {
            "Famiglia Rossi": _build_default_family_entry("vice2026"),
        },
        "github_sync": default_github_config(),
    }


def _sanitize_db_for_disk(db_payload: dict) -> dict:
    clean = json.loads(json.dumps(db_payload))
    gh = clean.setdefault("github_sync", default_github_config())
    gh["token"] = ""
    for fam in clean.get("families", {}).values():
        po = fam.get("pushover_config")
        if isinstance(po, dict):
            po["api_token"] = ""
    return clean


def _init_sqlite() -> None:
    with sqlite3.connect(SQLITE_DB_PATH) as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS app_state (
                id INTEGER PRIMARY KEY CHECK (id = 1),
                payload_json TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )
            """
        )
        conn.commit()


def load_db() -> dict:
    _init_sqlite()
    if os.path.exists(JSON_DB_PATH):
        try:
            with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict) and isinstance(data.get("families"), dict) and data["families"]:
                data.setdefault("github_sync", default_github_config())
                return data
        except Exception:
            pass

    try:
        with sqlite3.connect(SQLITE_DB_PATH) as conn:
            row = conn.execute("SELECT payload_json FROM app_state WHERE id = 1").fetchone()
            if row and row[0]:
                data = json.loads(row[0])
                if isinstance(data, dict) and isinstance(data.get("families"), dict) and data["families"]:
                    data.setdefault("github_sync", default_github_config())
                    return data
    except Exception:
        pass

    payload = _default_db_payload()
    save_db(payload)
    return payload


def save_db(db_payload: dict) -> None:
    _init_sqlite()
    sanitized = _sanitize_db_for_disk(db_payload)
    serialized = json.dumps(sanitized, ensure_ascii=False, indent=2)
    try:
        with open(JSON_DB_PATH, "w", encoding="utf-8") as f:
            f.write(serialized)
    except Exception:
        pass
    try:
        with sqlite3.connect(SQLITE_DB_PATH) as conn:
            conn.execute(
                """
                INSERT INTO app_state (id, payload_json, updated_at)
                VALUES (1, ?, ?)
                ON CONFLICT(id) DO UPDATE SET payload_json = excluded.payload_json, updated_at = excluded.updated_at
                """,
                (serialized, datetime.now().isoformat()),
            )
            conn.commit()
    except Exception:
        pass


def get_resolved_github_token(gh_cfg: dict | None) -> str:
    cfg = gh_cfg or {}
    try:
        if "github_sync" in st.secrets:
            tok = str(st.secrets["github_sync"].get("token", "") or "").strip()
            if tok:
                return tok
    except Exception:
        pass
    env_tok = str(os.environ.get("GITHUB_TOKEN", "") or os.environ.get("GH_TOKEN", "") or "").strip()
    if env_tok:
        return env_tok
    return str(cfg.get("token", "") or "").strip()


def record_github_sync_result(mode: str, ok: bool, detail: str) -> None:
    db_ref = st.session_state.get("db")
    if not isinstance(db_ref, dict):
        return
    gh_cfg = db_ref.setdefault("github_sync", default_github_config())
    gh_cfg["last_sync"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    gh_cfg["last_sync_mode"] = mode
    gh_cfg["last_sync_status"] = ("OK — " if ok else "Errore — ") + str(detail)
    save_db(db_ref)


def push_json_to_github(gh_cfg: dict, mode: str = "manuale") -> tuple[bool, str]:
    import base64

    token = get_resolved_github_token(gh_cfg)
    owner = str(gh_cfg.get("owner", "") or "").strip()
    repo = str(gh_cfg.get("repo", "") or "").strip()
    path = str(gh_cfg.get("path", JSON_DB_PATH) or JSON_DB_PATH).strip().lstrip("/")
    branch = str(gh_cfg.get("branch", "main") or "main").strip()

    if not (token and owner and repo and path):
        return False, "Configura token, owner, repository e percorso file."

    db_current = st.session_state.get("db")
    if isinstance(db_current, dict):
        payload_dict = _sanitize_db_for_disk(db_current)
    elif os.path.exists(JSON_DB_PATH):
        with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
            payload_dict = _sanitize_db_for_disk(json.load(f))
    else:
        return False, "Nessun database locale disponibile da sincronizzare."

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    api_url = f"https://api.github.com/repos/{owner}/{repo}/contents/{path}"

    try:
        sha = None
        get_resp = requests.get(api_url, headers=headers, params={"ref": branch}, timeout=15)
        if get_resp.status_code == 200:
            sha = (get_resp.json() or {}).get("sha")
        elif get_resp.status_code not in (404,):
            return False, f"Lettura file GitHub HTTP {get_resp.status_code}"

        encoded = base64.b64encode(json.dumps(payload_dict, ensure_ascii=False, indent=2).encode("utf-8")).decode("ascii")
        body = {
            "message": f"VICE FAMILY sync ({mode}) - {datetime.now().strftime('%Y-%m-%d %H:%M')}",
            "content": encoded,
            "branch": branch,
        }
        if sha:
            body["sha"] = sha

        put_resp = requests.put(api_url, headers=headers, json=body, timeout=15)
        if put_resp.status_code in (200, 201):
            commit_sha = (((put_resp.json() or {}).get("commit") or {}).get("sha") or "")[:7]
            return True, f"{owner}/{repo}:{path} ({branch}) commit {commit_sha or 'ok'}"
        return False, f"Scrittura GitHub HTTP {put_resp.status_code}: {put_resp.text[:200]}"
    except requests.RequestException as exc:
        return False, f"Errore di rete GitHub: {exc}"


# ==============================================================================
# PUSHOVER NOTIFICHE & PROMEMORIA AUTOMATICI
# ==============================================================================
def get_resolved_pushover_credentials(po_cfg: dict | None) -> tuple[str, str]:
    cfg = po_cfg or {}
    token = ""
    user_key = ""
    try:
        if "pushover" in st.secrets:
            token = str(st.secrets["pushover"].get("api_token", "") or "").strip()
            user_key = str(st.secrets["pushover"].get("default_user_key", "") or "").strip()
    except Exception:
        pass
    if not token:
        token = str(os.environ.get("PUSHOVER_API_TOKEN", "") or cfg.get("api_token", "") or "").strip()
    if not user_key:
        user_key = str(os.environ.get("PUSHOVER_USER_KEY", "") or cfg.get("default_user_key", "") or "").strip()
    return token, user_key


def send_pushover_notification(
    message: str,
    user_key: str = "",
    title: str = "VICE FAMILY",
    priority: int = 0,
    url: str = "",
    url_title: str = "",
    api_token: str = "",
) -> tuple[bool, str]:
    env_token, env_user = get_resolved_pushover_credentials({})
    token = (api_token or env_token).strip()
    target_user = (user_key or env_user).strip()

    if not token:
        return False, "Pushover API token mancante."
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
        resp_json = resp.json() if resp.content else {}
        if resp.status_code == 200 and int(resp_json.get("status", 0)) == 1:
            return True, "Notifica Pushover inviata"
        errs = resp_json.get("errors")
        if isinstance(errs, list) and errs:
            return False, f"Pushover: {', '.join(str(e) for e in errs)}"
        return False, f"Errore HTTP {resp.status_code}"
    except requests.RequestException as exc:
        return False, f"Errore rete Pushover: {exc}"


def _reminder_lead_delta(reminder_label: str) -> timedelta | None:
    mapping = {
        "5 minuti prima": timedelta(minutes=5),
        "15 minuti prima": timedelta(minutes=15),
        "30 minuti prima": timedelta(minutes=30),
        "1 ora prima": timedelta(hours=1),
        "2 ore prima": timedelta(hours=2),
        "1 giorno prima": timedelta(days=1),
        "1 settimana prima": timedelta(weeks=1),
        "1 mese prima": timedelta(days=30),
    }
    return mapping.get(reminder_label)


def get_active_reminders(family_obj: dict, active_user: str = "Tutti") -> list[tuple[dict, datetime]]:
    now_fam = family_now(family_obj).replace(tzinfo=None)
    active_list = []
    for ap in family_obj.get("appointments", []):
        if ap.get("completed"):
            continue
        assigned = ap.get("assigned_to", [])
        if active_user != "Tutti" and assigned and active_user not in assigned:
            continue
        delta = _reminder_lead_delta(ap.get("reminder", ""))
        if delta is None:
            continue
        try:
            start_dt = datetime.strptime(f"{ap['date']} {ap['start_time']}", "%Y-%m-%d %H:%M")
        except Exception:
            continue
        trigger_dt = start_dt - delta
        if trigger_dt <= now_fam <= (start_dt + timedelta(hours=2)):
            active_list.append((ap, start_dt))
    return active_list


def process_automatic_pushover_reminders(family_obj: dict, db_ref: dict) -> list[str]:
    po_cfg = family_obj.get("pushover_config", {})
    token, default_user = get_resolved_pushover_credentials(po_cfg)
    if not token:
        return []
    priority = int(po_cfg.get("priority", 0))
    members_map = {m["name"]: m for m in family_obj.get("members", [])}
    now_str = family_now(family_obj).strftime("%d/%m/%Y %H:%M")
    sent_logs = []

    for ap, start_dt in get_active_reminders(family_obj, active_user="Tutti"):
        rem_label = ap.get("reminder", "")
        sent_dict = ap.setdefault("reminder_push_sent", {})
        if sent_dict.get(rem_label):
            continue

        targets = []
        for m_name in ap.get("assigned_to", []):
            m_key = str((members_map.get(m_name) or {}).get("pushover_user_key") or "").strip()
            if m_key and m_key not in targets:
                targets.append(m_key)
        if not targets and default_user:
            targets.append(default_user)

        if not targets:
            continue

        msg = (
            f"{ap.get('title', 'Missione')} — {start_dt.strftime('%d/%m/%Y %H:%M')} "
            f"({rem_label}) | Luogo: {ap.get('location', 'N/D')}"
        )
        link = str(ap.get("meeting_link") or "").strip() if ap.get("is_online") else ""
        any_ok = False
        for u_key in targets:
            ok, _ = send_pushover_notification(
                message=msg,
                user_key=u_key,
                title=f"PROMEMORIA // {ap.get('category', 'FAMIGLIA').upper()}",
                priority=priority,
                url=link,
                url_title="Apri meeting" if link else "",
                api_token=token,
            )
            if ok:
                any_ok = True

        if any_ok:
            sent_dict[rem_label] = now_str
            ap["push_last_sent"] = now_str
            save_db(db_ref)
            sent_logs.append(f"{ap.get('title')} ({rem_label})")

    return sent_logs


# ==============================================================================
# GEOCODIFICA & MAPPA NEURALE MEETING ONLINE
# ==============================================================================
@st.cache_data(ttl=86400, show_spinner=False)
def geocode_address(address: str) -> tuple[float | None, float | None]:
    clean = (address or "").strip()
    if not clean:
        return None, None
    geolocator = Nominatim(user_agent="vice_family_hud_app_v65", timeout=8)
    for query in (clean, f"{clean}, Italy"):
        try:
            loc = geolocator.geocode(query)
            if loc:
                return float(loc.latitude), float(loc.longitude)
        except (GeocoderTimedOut, GeocoderServiceError, Exception):
            continue
    return None, None


def render_neural_map_box(
    online_items: list[dict],
    members_list: list[dict],
    ui_style: dict,
    height: int = 450,
) -> None:
    st_cfg = get_family_ui_style(ui_style)
    c_prim = st_cfg["primary_color"]
    c_sec = st_cfg["secondary_color"]
    c_acc = st_cfg["accent_color"]
    rad = int(st_cfg["card_radius"])

    member_colors = {m["name"]: m.get("color", c_sec) for m in members_list}
    nodes_html = ""
    summary_rows_html = ""

    if not online_items:
        nodes_html = f"""
        <div style="text-align:center; color:#a99bc9; padding:24px 12px; font-size:0.88rem;">
            Nessun meeting online attivo con i filtri correnti.<br>
            Imposta <b>Meeting Online</b> su una missione per collegarla all'<b>ONLINE HUB</b>.
        </div>
        """
    else:
        for idx, item in enumerate(online_items):
            title_esc = html.escape(str(item.get("title", "Call Online")))
            date_str = html.escape(str(item.get("date", "")))
            time_str = f"{html.escape(str(item.get('start_time', '')))} - {html.escape(str(item.get('end_time', '')))}"
            assigned = item.get("assigned_to", [])
            link_url = str(item.get("meeting_link") or "").strip()
            node_col = c_sec if idx % 2 == 0 else c_prim

            chips_html = ""
            for person in assigned:
                p_col = member_colors.get(person, c_acc)
                chips_html += (
                    f'<span style="display:inline-block; margin:2px 4px 2px 0; padding:2px 8px; '
                    f'border-radius:999px; font-size:0.72rem; font-weight:700; color:#090514; '
                    f'background:{p_col};">{html.escape(person)}</span>'
                )

            link_btn = ""
            if link_url.startswith(("http://", "https://")):
                link_btn = (
                    f'<a href="{html.escape(link_url)}" target="_blank" '
                    f'style="color:{c_acc}; font-size:0.76rem; font-weight:700; text-decoration:none;">🔗 Apri Call ↗</a>'
                )

            nodes_html += f"""
            <div style="position:relative; margin:10px 0; padding:10px 12px; border-radius:10px;
                        background:rgba(20, 10, 44, 0.92); border:1px solid {node_col};
                        box-shadow:0 0 10px {_hex_to_rgba(node_col, 0.28)};">
                <div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">
                    <span style="font-weight:800; font-size:0.88rem; color:#ffffff;">● {title_esc}</span>
                    {link_btn}
                </div>
                <div style="font-size:0.76rem; color:#d6ccf5; margin-top:3px;">📅 {date_str} &nbsp;|&nbsp; ⏰ {time_str}</div>
                <div style="margin-top:5px;">{chips_html}</div>
            </div>
            """

            summary_rows_html += (
                f"<li><b>{title_esc}</b> ({date_str}, {time_str}) — "
                f"{html.escape(', '.join(assigned) if assigned else 'Tutti')}</li>"
            )

    html_block = f"""
    <div style="height:{height}px; overflow-y:auto; background:linear-gradient(160deg, rgba(19,9,41,0.96), rgba(9,5,20,0.98));
                border:2px solid {c_sec}; border-radius:{rad}px; padding:14px; color:#f8f5ff;
                box-shadow:0 0 18px {_hex_to_rgba(c_sec, 0.25)}; font-family:Arial, sans-serif;">
        <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid rgba(255,255,255,0.12); padding-bottom:8px;">
            <div>
                <div style="font-size:0.7rem; letter-spacing:1.5px; color:{c_prim}; font-weight:800;">SYNAPSE // VIRTUAL CALLS</div>
                <div style="font-size:1rem; font-weight:800; color:{c_sec};">🧠 ONLINE HUB ({len(online_items)})</div>
            </div>
            <svg width="46" height="28" viewBox="0 0 46 28">
                <line x1="8" y1="14" x2="24" y2="6" stroke="{c_sec}" stroke-width="2"/>
                <line x1="8" y1="14" x2="24" y2="22" stroke="{c_prim}" stroke-width="2"/>
                <line x1="24" y1="6" x2="40" y2="14" stroke="{c_acc}" stroke-width="2"/>
                <circle cx="8" cy="14" r="4" fill="{c_prim}"/>
                <circle cx="24" cy="6" r="3.5" fill="{c_sec}"/>
                <circle cx="24" cy="22" r="3.5" fill="{c_acc}"/>
                <circle cx="40" cy="14" r="4" fill="{c_sec}"/>
            </svg>
        </div>
        {nodes_html}
        {f'<div style="margin-top:10px; font-size:0.76rem; color:#cbbef0;"><b>Riepilogo rapido:</b><ul style="margin:4px 0 0 16px; padding:0;">{summary_rows_html}</ul></div>' if summary_rows_html else ''}
    </div>
    """
    components.html(html_block, height=height, scrolling=False)


# ==============================================================================
# EXPORT EXCEL / PDF & IMPORT CSV EVENTI / LINK MEETING
# ==============================================================================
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
            max_len = max([len(str(col_name))] + [len(str(val)) for val in df[col_name].tolist()])
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 4, 12), 42)

        ws.freeze_panes = "A4"

    return output.getvalue()


def _pdf_safe_text(val: str) -> str:
    if val is None:
        return ""
    s = (
        str(val)
        .replace("’", "'")
        .replace("‘", "'")
        .replace("“", '"')
        .replace("”", '"')
        .replace("—", "-")
    )
    return s.encode("latin-1", "replace").decode("latin-1")


def build_events_pdf_bytes(appointments_list: list, family_name: str, active_user: str) -> bytes:
    rows = _appointments_to_export_rows(appointments_list)
    pdf = FPDF(orientation="L", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=12)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(0, 8, _pdf_safe_text(f"VICE FAMILY - Registro Eventi ({family_name})"), ln=True)
    pdf.set_font("Helvetica", "", 9)
    pdf.cell(
        0,
        6,
        _pdf_safe_text(
            f"Utente filtro: {active_user} | Generato il {datetime.now().strftime('%d/%m/%Y %H:%M')} | Eventi: {len(rows)}"
        ),
        ln=True,
    )
    pdf.ln(3)

    col_widths = [20, 18, 18, 24, 56, 52, 36, 28, 23]
    headers = ["Data", "Inizio", "Fine", "Categoria", "Titolo", "Luogo", "Assegnati", "Promemoria", "Stato"]

    pdf.set_fill_color(36, 20, 69)
    pdf.set_text_color(255, 255, 255)
    pdf.set_font("Helvetica", "B", 8)
    for w, h in zip(col_widths, headers):
        pdf.cell(w, 7, _pdf_safe_text(h), border=1, fill=True, align="C")
    pdf.ln()

    pdf.set_text_color(20, 20, 20)
    pdf.set_font("Helvetica", "", 8)
    for r in rows:
        vals = [
            r["Data"],
            r["Inizio"],
            r["Fine"],
            r["Categoria"],
            r["Titolo"],
            r["Luogo"],
            r["Assegnati"],
            r["Promemoria"],
            r["Stato"],
        ]
        for w, val in zip(col_widths, vals):
            pdf.cell(w, 6.5, _pdf_safe_text(val)[:32], border=1)
        pdf.ln()

    raw_out = pdf.output()
    if isinstance(raw_out, (bytes, bytearray)):
        return bytes(raw_out)
    return str(raw_out).encode("latin-1", "replace")


def generate_csv_template_bytes() -> bytes:
    sample_csv = (
        "title,category,date,start_time,end_time,location,is_online,meeting_link,reminder,assigned_to,notes,completed\n"
        "Visita pediatra,Salute,2026-12-20,10:00,11:00,\"Via Roma 12, Brescia\",false,,1 ora prima,\"Mirko;Elena\",Portare libretto sanitario,false\n"
        "Call organizzazione vacanze,Online,22/12/2026,18:30,19:30,,true,https://meet.google.com/new,30 minuti prima,Mirko,Controllare prenotazioni,false\n"
    )
    return sample_csv.encode("utf-8-sig")


def _parse_flexible_date(raw_date: str) -> str:
    s = (raw_date or "").strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    raise ValueError(f"Data non valida '{s}' (usa YYYY-MM-DD o DD/MM/YYYY)")


def _parse_flexible_time(raw_time: str, fallback: str) -> str:
    s = (raw_time or "").strip()
    if not s:
        return fallback
    for fmt in ("%H:%M", "%H.%M", "%H:%M:%S"):
        try:
            return datetime.strptime(s, fmt).strftime("%H:%M")
        except ValueError:
            continue
    raise ValueError(f"Orario non valido '{s}' (usa HH:MM)")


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
        return 0, [f"Colonne obbligatorie mancanti nel CSV: {sorted(required_cols)}."]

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

        family_obj.setdefault("appointments", []).append(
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


def generate_meeting_links_csv_template_bytes() -> bytes:
    return "label,url\nGoogle Meet Famiglia,https://meet.google.com/new\n".encode("utf-8-sig")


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
        return 0, ["Impossibile decodificare il file CSV."]

    sample = text[:2048]
    delimiter = ";" if sample.count(";") >= sample.count(",") else ","
    reader = csv.DictReader(io.StringIO(text), delimiter=delimiter)
    if not reader.fieldnames:
        return 0, ["CSV vuoto o privo di intestazioni."]

    norm_headers = {h.strip().lower(): h for h in reader.fieldnames if h}
    url_key = norm_headers.get("url") or norm_headers.get("link") or norm_headers.get("meeting_link")
    label_key = norm_headers.get("label") or norm_headers.get("nome") or norm_headers.get("name") or norm_headers.get("titolo")
    if not url_key:
        return 0, ["Colonna obbligatoria mancante: 'url' oppure 'link'."]

    existing_links = family_obj.setdefault("meeting_links", [])
    existing_urls = {str(x.get("url", "")).strip().lower() for x in existing_links}
    added = 0
    errors = []

    for row_idx, row in enumerate(reader, start=2):
        raw_url = str(row.get(url_key, "") or "").strip()
        raw_label = str(row.get(label_key, "") or "").strip() if label_key else ""
        if not raw_url and not raw_label:
            continue
        if not raw_url or not (raw_url.startswith("http://") or raw_url.startswith("https://")):
            errors.append(f"Riga {row_idx}: URL non valido ('{raw_url}').")
            continue
        if raw_url.lower() in existing_urls:
            continue
        existing_links.append({"label": raw_label or raw_url, "url": raw_url})
        existing_urls.add(raw_url.lower())
        added += 1

    return added, errors


# ==============================================================================
# COMPONENTI UI MISSIONI (CARD & MODIFICA)
# ==============================================================================
def render_appointment_card(ap: dict, family_obj: dict, db_ref: dict, key_prefix: str = ""):
    st_cfg = get_family_ui_style(family_obj)
    cat_info = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": st_cfg["primary_color"], "badge": "M"})
    accent = "#6b7280" if ap.get("completed") else cat_info["color"]

    try:
        date_it = datetime.strptime(ap["date"], "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        date_it = ap.get("date", "")

    status_label = "COMPLETATA" if ap.get("completed") else ap.get("category", "MISSIONE").upper()
    push_tag = (
        f'<span class="hud-pill" style="border-color:#00ff9d; color:#00ff9d;">🔔 Pushover: {html.escape(str(ap["push_last_sent"]))}</span>'
        if ap.get("push_last_sent")
        else ""
    )
    tz_label = format_family_tz_label(family_obj)
    is_online = bool(ap.get("is_online"))
    meeting_link = str(ap.get("meeting_link") or "").strip()

    if is_online:
        loc_html = "🌐 <strong>Meeting Online</strong>"
        if meeting_link:
            loc_html += f' &nbsp;|&nbsp; 🔗 <a href="{html.escape(meeting_link)}" target="_blank" style="color:{st_cfg["secondary_color"]}; font-weight:700;">Apri chiamata</a>'
    else:
        loc_html = f'📍 <strong>{html.escape(str(ap.get("location") or ""))}</strong>'

    assigned_str = ", ".join(ap.get("assigned_to", [])) or "Tutti"
    notes_str = str(ap.get("notes") or "").strip()

    st.markdown(
        f"""
        <div class="mission-card" style="border-left-color:{accent};">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:6px;">
                <span class="hud-pill" style="border-color:{accent}; color:{accent};">{html.escape(status_label)}</span>
                <span style="font-size:0.76rem; color:#b8abd9;">🕒 {html.escape(tz_label)}</span>
            </div>
            <div style="font-size:1.15rem; font-weight:800; margin:6px 0 4px 0; color:#ffffff;">
                {html.escape(str(ap.get("title", "")))}
            </div>
            <div style="font-size:0.88rem; color:#e6dcff; line-height:1.5;">
                📅 <strong>{html.escape(date_it)}</strong> &nbsp;|&nbsp;
                ⏰ <strong>{html.escape(str(ap.get("start_time", "")))} - {html.escape(str(ap.get("end_time", "")))}</strong><br>
                {loc_html}<br>
                👥 Assegnati: <strong>{html.escape(assigned_str)}</strong> &nbsp;|&nbsp;
                🔔 Promemoria: <strong>{html.escape(str(ap.get("reminder", "Nessuno")))}</strong>
            </div>
            {push_tag}
            {f'<div style="margin-top:8px; font-size:0.84rem; color:{st_cfg["accent_color"]};">📝 {html.escape(notes_str)}</div>' if notes_str else ''}
        </div>
        """,
        unsafe_allow_html=True,
    )

    c1, c2, c3, c4 = st.columns([1.2, 1.2, 1.2, 1.4])
    ap_id = ap.get("id", "")
    w_key = f"{key_prefix}_{ap_id}_{uuid.uuid4().hex[:4]}"

    with c1:
        btn_lbl = "↩️ Riattiva" if ap.get("completed") else "✅ Completa"
        if st.button(btn_lbl, key=f"cmp_{w_key}", use_container_width=True):
            ap["completed"] = not bool(ap.get("completed"))
            save_db(db_ref)
            st.rerun()

    with c2:
        if st.button("✏️ Modifica", key=f"edt_{w_key}", use_container_width=True):
            st.session_state.editing_appointment_key = ap_id
            st.rerun()

    with c3:
        if st.button("🔔 Invia Push", key=f"psh_{w_key}", use_container_width=True):
            po_cfg = family_obj.get("pushover_config", {})
            token, default_u = get_resolved_pushover_credentials(po_cfg)
            members_map = {m["name"]: m for m in family_obj.get("members", [])}
            targets = [
                str((members_map.get(n) or {}).get("pushover_user_key") or "").strip()
                for n in ap.get("assigned_to", [])
                if str((members_map.get(n) or {}).get("pushover_user_key") or "").strip()
            ]
            if not targets and default_u:
                targets = [default_u]
            msg = f"{ap.get('title')} — {date_it} {ap.get('start_time')} ({ap.get('location')})"
            ok_any = False
            last_err = ""
            for tk in targets:
                ok_s, info_s = send_pushover_notification(
                    message=msg,
                    user_key=tk,
                    title=f"VICE FAMILY // {ap.get('category', 'MISSIONE').upper()}",
                    priority=int(po_cfg.get("priority", 0)),
                    url=meeting_link if is_online else "",
                    api_token=token,
                )
                if ok_s:
                    ok_any = True
                else:
                    last_err = info_s
            if ok_any:
                ap["push_last_sent"] = family_now(family_obj).strftime("%d/%m/%Y %H:%M")
                save_db(db_ref)
                st.success("Notifica Pushover inviata!")
                st.rerun()
            else:
                st.error(last_err or "Impossibile inviare notifica Pushover.")

    with c4:
        if st.button("🗑️ Elimina", key=f"del_{w_key}", use_container_width=True):
            family_obj["appointments"] = [x for x in family_obj.get("appointments", []) if x.get("id") != ap_id]
            if st.session_state.editing_appointment_key == ap_id:
                st.session_state.editing_appointment_key = None
            save_db(db_ref)
            st.rerun()


def render_edit_appointment_modal_inline(family_obj: dict, db_ref: dict, member_names: list[str]):
    edit_id = st.session_state.get("editing_appointment_key")
    if not edit_id:
        return
    target = next((x for x in family_obj.get("appointments", []) if x.get("id") == edit_id), None)
    if not target:
        st.session_state.editing_appointment_key = None
        return

    with st.expander(f"✏️ Modifica Missione: {target.get('title', '')}", expanded=True):
        e_title = st.text_input("Titolo", value=target.get("title", ""), key="edit_ap_title")
        e_cat = st.selectbox(
            "Categoria",
            options=list(CATEGORY_STYLES.keys()),
            index=list(CATEGORY_STYLES.keys()).index(target.get("category", "Famiglia"))
            if target.get("category", "Famiglia") in CATEGORY_STYLES
            else 0,
            key="edit_ap_cat",
        )
        try:
            d_val = datetime.strptime(target.get("date", str(date.today())), "%Y-%m-%d").date()
        except Exception:
            d_val = date.today()
        e_date = st.date_input("Data", value=d_val, key="edit_ap_date")
        ec1, ec2 = st.columns(2)
        e_start = ec1.text_input("Ora inizio (HH:MM)", value=target.get("start_time", "09:00"), key="edit_ap_start")
        e_end = ec2.text_input("Ora fine (HH:MM)", value=target.get("end_time", "10:00"), key="edit_ap_end")
        e_online = st.checkbox("Meeting Online", value=bool(target.get("is_online")), key="edit_ap_online")
        e_loc = st.text_input("Luogo", value=target.get("location", ""), key="edit_ap_loc")
        e_link = st.text_input("Link chiamata", value=target.get("meeting_link", ""), key="edit_ap_link")
        e_rem = st.selectbox(
            "Promemoria",
            options=REMINDER_OPTIONS,
            index=REMINDER_OPTIONS.index(target.get("reminder", "1 ora prima"))
            if target.get("reminder", "1 ora prima") in REMINDER_OPTIONS
            else 4,
            key="edit_ap_rem",
        )
        e_assigned = st.multiselect(
            "Assegnati",
            options=member_names,
            default=[m for m in target.get("assigned_to", []) if m in member_names] or member_names,
            key="edit_ap_assigned",
        )
        e_notes = st.text_area("Note", value=target.get("notes", ""), key="edit_ap_notes")

        b_save, b_cancel = st.columns(2)
        if b_save.button("💾 Salva Modifiche", use_container_width=True, key="btn_save_edit_ap"):
            target["title"] = e_title.strip() or target.get("title", "Missione")
            target["category"] = e_cat
            target["date"] = e_date.strftime("%Y-%m-%d")
            target["start_time"] = e_start.strip() or "09:00"
            target["end_time"] = e_end.strip() or "10:00"
            target["is_online"] = bool(e_online)
            target["meeting_link"] = e_link.strip()
            target["location"] = "Meeting Online" if e_online else (e_loc.strip() or "Luogo non specificato")
            if not e_online and e_loc.strip():
                lat_n, lon_n = geocode_address(e_loc.strip())
                if lat_n is not None and lon_n is not None:
                    target["lat"] = lat_n
                    target["lon"] = lon_n
            target["reminder"] = e_rem
            target["assigned_to"] = e_assigned or list(member_names)
            target["notes"] = e_notes.strip()
            save_db(db_ref)
            st.session_state.editing_appointment_key = None
            st.success("Missione aggiornata!")
            st.rerun()

        if b_cancel.button("✖️ Annulla", use_container_width=True, key="btn_cancel_edit_ap"):
            st.session_state.editing_appointment_key = None
            st.rerun()


# ==============================================================================
# STATO SESSIONE & STILE INIZIALE
# ==============================================================================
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


# ==============================================================================
# 1. HOME / LANDING PAGE (SCELTA FAMIGLIA + PASSWORD FAMIGLIA O UTENTE)
# ==============================================================================
if not st.session_state.authenticated_family:
    st.markdown(
        """
        <div class="vice-hero" style="max-width: 760px; margin: 24px auto 20px auto; text-align: center;">
            <div style="color:#00f0ff; font-weight:800; letter-spacing:2px; font-size:0.82rem;">
                VICE CITY FAMILY NETWORK // HUD v6.5
            </div>
            <h1 class="vice-hero-title">VICE FAMILY // AGENDA & MISSIONI</h1>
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


# ==============================================================================
# CONTESTO FAMIGLIA AUTENTICATA & PROMEMORIA PUSHOVER AUTOMATICI
# ==============================================================================
current_family_name = st.session_state.authenticated_family
family_obj = families_dict[current_family_name]
family_ui_style = get_family_ui_style(family_obj)
members = family_obj.get("members", [])
member_names = [m["name"] for m in members]
appointments = family_obj.get("appointments", [])
meeting_links = family_obj.get("meeting_links", [])

process_automatic_pushover_reminders(family_obj, db)


# ==============================================================================
# SIDEBAR DI NAVIGAZIONE & CAMBIO PROFILO
# ==============================================================================
with st.sidebar:
    st.markdown(f"### 🌴 {html.escape(current_family_name)}")
    st.caption(f"🕒 {format_family_tz_label(family_obj)} — {family_now(family_obj).strftime('%d/%m/%Y %H:%M')}")

    viewer_choices = ["Tutti"] + member_names
    curr_idx = viewer_choices.index(st.session_state.active_user) if st.session_state.active_user in viewer_choices else 0
    picked_user = st.selectbox("👤 Profilo attivo", options=viewer_choices, index=curr_idx)
    if picked_user != st.session_state.active_user:
        st.session_state.pending_user_switch = picked_user

    if st.session_state.pending_user_switch and st.session_state.pending_user_switch != st.session_state.active_user:
        target_u = st.session_state.pending_user_switch
        st.info(f"Conferma password per passare a **{target_u}**:")
        sw_pwd = st.text_input("Password", type="password", key="sidebar_switch_pwd")
        sb1, sb2 = st.columns(2)
        if sb1.button("Conferma", use_container_width=True):
            m_rec = next((m for m in members if m["name"] == target_u), None)
            if target_u == "Tutti" or verify_password(sw_pwd, family_obj.get("password", "")) or (
                m_rec and verify_password(sw_pwd, m_rec.get("password_hash", ""))
            ):
                st.session_state.active_user = target_u
                st.session_state.pending_user_switch = None
                st.rerun()
            else:
                st.error("Password errata.")
        if sb2.button("Annulla", use_container_width=True):
            st.session_state.pending_user_switch = None
            st.rerun()

    st.divider()
    nav_page = st.radio(
        "Navigazione",
        options=[
            "🗺️ Mappa Missioni & Lista",
            "📅 Calendario Mensile",
            "➕ Nuova Missione / Appuntamento",
            "⚙️ Impostazioni Famiglia",
        ],
    )

    st.divider()
    if st.button("🚪 Esci dalla Famiglia", use_container_width=True):
        st.session_state.authenticated_family = None
        st.session_state.active_user = "Tutti"
        st.session_state.pending_user_switch = None
        st.rerun()


# ==============================================================================
# HEADER & BANNER PROMEMORIA ATTIVI
# ==============================================================================
st.markdown(
    f"""
    <div class="vice-hero">
        <div style="color:{family_ui_style['secondary_color']}; font-weight:800; letter-spacing:2px; font-size:0.78rem;">
            VICE FAMILY // {html.escape(current_family_name.upper())} — PROFILO: {html.escape(st.session_state.active_user.upper())}
        </div>
        <h2 class="vice-hero-title" style="font-size:1.6rem;">AGENDA CONDIVISA & MISSIONI</h2>
        <p class="vice-hero-sub">Fuso attivo: {html.escape(format_family_tz_label(family_obj))}</p>
    </div>
    """,
    unsafe_allow_html=True,
)

active_rems = get_active_reminders(family_obj, active_user=st.session_state.active_user)
if active_rems:
    rem_lines = [
        f"• <b>{html.escape(ap.get('title', ''))}</b> — {s_dt.strftime('%d/%m/%Y %H:%M')} ({html.escape(ap.get('reminder', ''))})"
        for ap, s_dt in active_rems
    ]
    st.markdown(
        f"""
        <div class="mission-card" style="border-left-color:{family_ui_style['accent_color']};">
            <div style="font-weight:800; color:{family_ui_style['accent_color']}; margin-bottom:4px;">
                🚨 MISSION ALERT // PROMEMORIA ATTIVI ({len(active_rems)})
            </div>
            <div style="font-size:0.9rem; color:#ffffff;">{'<br>'.join(rem_lines)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )

render_edit_appointment_modal_inline(family_obj, db, member_names)

filtered_appointments = []
for ap in appointments:
    assigned = ap.get("assigned_to", [])
    if st.session_state.active_user == "Tutti" or not assigned or st.session_state.active_user in assigned:
        filtered_appointments.append(ap)

filtered_appointments.sort(key=lambda x: (x.get("date", ""), x.get("start_time", "")))


# ==============================================================================
# PAGINA 1: MAPPA MISSIONI & LISTA
# ==============================================================================
if nav_page == "🗺️ Mappa Missioni & Lista":
    top_c1, top_c2 = st.columns([1.4, 2.6])
    with top_c1:
        view_mode = st.radio(
            "Modalità vista",
            options=["Mappa + Lista", "Solo Mappa GTA", "Solo Lista"],
            horizontal=True,
        )
    with top_c2:
        show_completed = st.checkbox("Mostra anche missioni completate", value=False)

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

        online_visible_appointments = [
            ap for ap in map_scoped_appointments if bool(ap.get("is_online"))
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
            attr="Tiles &copy; Esri",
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
                    MISSIONE // {html.escape(str(ap.get('category', 'Famiglia')))}
                </div>
                <div style="font-size:15px; font-weight:800; margin:3px 0 6px 0;">{html.escape(str(ap['title']))}</div>
                <div style="font-size:12px; color:#e6dcff;">
                    📅 <b>{html.escape(date_it)}</b> | ⏰ <b>{html.escape(str(ap['start_time']))} - {html.escape(str(ap['end_time']))}</b><br>
                    📍 {html.escape(str(ap['location']))}<br>
                    🔔 Promemoria: <b>{html.escape(str(ap['reminder']))}</b><br>
                    👥 Per: <b>{html.escape(', '.join(ap.get('assigned_to', [])))}</b>
                </div>
                <div style="margin-top:6px; padding-top:6px; border-top:1px solid #3c226b; font-size:11px; color:{family_ui_style['accent_color']};">
                    📝 {html.escape(str(ap.get('notes') or 'Nessuna nota aggiuntiva'))}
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
                justify-content: center;">
                {html.escape(str(badge_char))}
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
                online_items=online_visible_appointments,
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


# ==============================================================================
# PAGINA 2: CALENDARIO MENSILE INTERATTIVO
# ==============================================================================
elif nav_page == "📅 Calendario Mensile":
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
                "title": f"{ap['start_time']} {online_prefix}{ap['title']} ({', '.join(ap.get('assigned_to', []))})",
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
        if cal_state.get("dateClick", {}).get("date"):
            st.session_state.selected_calendar_date = str(cal_state["dateClick"]["date"])[:10]
        elif cal_state.get("eventClick", {}).get("event", {}).get("start"):
            st.session_state.selected_calendar_date = str(cal_state["eventClick"]["event"]["start"])[:10]

    sel_day_str = st.session_state.selected_calendar_date
    try:
        sel_day_it = datetime.strptime(sel_day_str, "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        sel_day_it = sel_day_str

    st.markdown(f"### 📌 Missioni del giorno: **{sel_day_it}**")
    day_aps = [ap for ap in filtered_appointments if ap.get("date") == sel_day_str]
    if not day_aps:
        st.info("Nessuna missione programmata per questa data.")
    else:
        for ap in day_aps:
            render_appointment_card(ap, family_obj, db, key_prefix="cal")


# ==============================================================================
# PAGINA 3: NUOVA MISSIONE / APPUNTAMENTO & IMPORT CSV
# ==============================================================================
elif nav_page == "➕ Nuova Missione / Appuntamento":
    st.subheader("➕ Crea Nuova Missione / Appuntamento")

    n_title = st.text_input("Titolo missione *", placeholder="Es. Allenamento calcio / Visita oculistica")
    c_f1, c_f2, c_f3 = st.columns(3)
    with c_f1:
        n_cat = st.selectbox("Categoria", options=list(CATEGORY_STYLES.keys()), index=0)
    with c_f2:
        n_date = st.date_input("Data", value=date.today())
    with c_f3:
        n_rem = st.selectbox("Promemoria", options=REMINDER_OPTIONS, index=4)

    t_c1, t_c2 = st.columns(2)
    with t_c1:
        n_start = st.time_input("Ora inizio", value=datetime.strptime("09:00", "%H:%M").time())
    with t_c2:
        n_end = st.time_input("Ora fine", value=datetime.strptime("10:00", "%H:%M").time())

    n_is_online = st.checkbox("🌐 Meeting Online (senza indirizzo fisico su mappa)")
    n_link = ""
    n_loc = ""
    lat_val, lon_val = None, None

    if n_is_online:
        saved_labels = [f"{x['label']} ({x['url']})" for x in meeting_links]
        if saved_labels:
            pick_saved = st.selectbox("Seleziona un link salvato (opzionale)", options=["-- Inserisci manuale --"] + saved_labels)
            if pick_saved != "-- Inserisci manuale --":
                idx_s = saved_labels.index(pick_saved)
                n_link = meeting_links[idx_s]["url"]
        n_link = st.text_input("URL chiamata online", value=n_link, placeholder="https://meet.google.com/...")
        n_loc = "Meeting Online"
    else:
        n_loc = st.text_input("Luogo / Indirizzo", placeholder="Es. Piazza Vittoria 1, Brescia")
        g_c1, g_c2, g_c3 = st.columns([1.2, 1, 1])
        if g_c1.button("📍 Geocodifica Indirizzo"):
            g_lat, g_lon = geocode_address(n_loc)
            if g_lat is not None and g_lon is not None:
                st.session_state["new_ap_lat"] = g_lat
                st.session_state["new_ap_lon"] = g_lon
                st.success(f"Coordinate trovate: {g_lat:.5f}, {g_lon:.5f}")
            else:
                st.warning("Indirizzo non trovato: puoi inserire coordinate manuali qui a fianco.")
        lat_val = g_c2.number_input("Latitudine (opz.)", value=float(st.session_state.get("new_ap_lat") or 0.0), format="%.6f")
        lon_val = g_c3.number_input("Longitudine (opz.)", value=float(st.session_state.get("new_ap_lon") or 0.0), format="%.6f")
        if lat_val == 0.0 and lon_val == 0.0:
            lat_val, lon_val = None, None

    n_assigned = st.multiselect(
        "👥 Membri assegnati",
        options=member_names,
        default=[st.session_state.active_user] if st.session_state.active_user in member_names else member_names,
    )
    n_notes = st.text_area("Note aggiuntive", placeholder="Dettagli, materiali, indicazioni...")

    if st.button("💾 Salva Missione", type="primary", use_container_width=True):
        if not n_title.strip():
            st.warning("Inserisci il titolo della missione.")
        else:
            final_lat, final_lon = lat_val, lon_val
            if not n_is_online and (final_lat is None or final_lon is None) and n_loc.strip():
                auto_lat, auto_lon = geocode_address(n_loc.strip())
                final_lat, final_lon = auto_lat, auto_lon

            family_obj.setdefault("appointments", []).append(
                {
                    "id": f"MIS-{uuid.uuid4().hex[:6].upper()}",
                    "title": n_title.strip(),
                    "category": n_cat,
                    "date": n_date.strftime("%Y-%m-%d"),
                    "start_time": n_start.strftime("%H:%M"),
                    "end_time": n_end.strftime("%H:%M"),
                    "location": "Meeting Online" if n_is_online else (n_loc.strip() or "Luogo non specificato"),
                    "lat": final_lat,
                    "lon": final_lon,
                    "is_online": bool(n_is_online),
                    "meeting_link": n_link.strip(),
                    "reminder": n_rem,
                    "assigned_to": n_assigned or list(member_names),
                    "notes": n_notes.strip(),
                    "completed": False,
                    "push_last_sent": "",
                    "reminder_push_sent": {},
                }
            )
            st.session_state["new_ap_lat"] = None
            st.session_state["new_ap_lon"] = None
            save_db(db)
            st.success("Missione salvata!")
            st.rerun()

    st.markdown("---")
    st.subheader("📥 Importa Eventi da Template CSV")
    st.download_button(
        label="⬇️ Scarica Template CSV (template_eventi_vice_family.csv)",
        data=generate_csv_template_bytes(),
        file_name="template_eventi_vice_family.csv",
        mime="text/csv",
    )
    auto_geo_csv = st.checkbox("Geocodifica automaticamente gli indirizzi durante l'importazione", value=False)
    up_csv_events = st.file_uploader("Carica file CSV eventi", type=["csv"], key="upload_events_csv")
    if up_csv_events is not None:
        if st.button("📥 Importa Missioni dal CSV", use_container_width=True):
            cnt, errs = import_events_from_csv(up_csv_events, family_obj, member_names, auto_geocode=auto_geo_csv)
            if cnt > 0:
                save_db(db)
                st.success(f"Importate {cnt} missioni dal file CSV!")
            for e in errs:
                st.warning(e)
            if cnt > 0:
                st.rerun()


# ==============================================================================
# PAGINA 4: IMPOSTAZIONI FAMIGLIA (8 SCHEDE)
# ==============================================================================
elif nav_page == "⚙️ Impostazioni Famiglia":
    st.subheader("⚙️ Impostazioni & Amministrazione Famiglia")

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
