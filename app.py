import base64
import csv
import hashlib
import html
import io
import json
import math
import os
import re
import secrets
import smtplib
import threading
import time as pytime
import urllib.error
import urllib.parse
import urllib.request
import uuid
from datetime import date, datetime, time, timedelta
from email.message import EmailMessage
from zoneinfo import ZoneInfo

import folium
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from streamlit_calendar import calendar

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    OPENPYXL_AVAILABLE = True
except Exception:
    OPENPYXL_AVAILABLE = False

try:
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.styles import getSampleStyleSheet
    from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

    REPORTLAB_AVAILABLE = True
except Exception:
    REPORTLAB_AVAILABLE = False

# =============================================================================
# CONFIGURAZIONE PAGINA E COSTANTI
# =============================================================================
st.set_page_config(
    page_title="Vice Family // Agenda & Missioni",
    page_icon="🌴",
    layout="wide",
    initial_sidebar_state="expanded",
)

JSON_DB_PATH = "family_database.json"
PUSHOVER_API_URL = "https://api.pushover.net/1/messages.json"
GEMINI_API_BASE = "https://generativelanguage.googleapis.com/v1beta/models"
AUTO_SYNC_INTERVAL_SECONDS = 120

DEFAULT_UI_STYLE = {
    "primary_color": "#ff2a85",
    "secondary_color": "#00f0ff",
    "accent_color": "#ff9e00",
    "glow_intensity": 1.0,
    "card_radius": 14,
}

DEFAULT_STUDY_SUBJECTS = [
    "Matematica",
    "Italiano",
    "Storia",
    "Inglese",
    "Scienze",
    "Fisica",
]

GEMINI_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
    "gemini-2.5-flash",
]

CATEGORY_STYLES = {
    "Famiglia": {"color": "#ff2a85", "badge": "F"},
    "Lavoro": {"color": "#00f0ff", "badge": "L"},
    "Sport": {"color": "#00ff9d", "badge": "S"},
    "Scuola": {"color": "#ff9e00", "badge": "C"},
    "Medico": {"color": "#ff3b30", "badge": "M"},
    "Tempo Libero": {"color": "#b537f2", "badge": "T"},
}

REMINDER_OPTIONS = [
    "Nessun promemoria",
    "All'orario dell'evento",
    "5 minuti prima",
    "15 minuti prima",
    "30 minuti prima",
    "1 ora prima",
    "2 ore prima",
    "1 giorno prima",
    "2 giorni prima",
]

REMINDER_DELTAS = {
    "Nessun promemoria": None,
    "All'orario dell'evento": timedelta(0),
    "5 minuti prima": timedelta(minutes=5),
    "15 minuti prima": timedelta(minutes=15),
    "30 minuti prima": timedelta(minutes=30),
    "1 ora prima": timedelta(hours=1),
    "2 ore prima": timedelta(hours=2),
    "1 giorno prima": timedelta(days=1),
    "2 giorni prima": timedelta(days=2),
}

COMMON_TIMEZONES = [
    "Europe/Rome",
    "Europe/London",
    "Europe/Paris",
    "Europe/Berlin",
    "America/New_York",
    "America/Chicago",
    "America/Denver",
    "America/Los_Angeles",
    "UTC",
]

CSV_TEMPLATE_COLUMNS = [
    "title",
    "category",
    "date",
    "start_time",
    "end_time",
    "location",
    "is_online",
    "meeting_link",
    "reminder",
    "assigned_to",
    "notes",
    "completed",
    "lat",
    "lon",
]

LINKS_CSV_TEMPLATE_COLUMNS = ["label", "url"]
STUDY_CSV_TEMPLATE_COLUMNS = ["child_name", "subject", "type", "date", "topic", "notes"]


# =============================================================================
# SICUREZZA PASSWORD, FUSO ORARIO, SMTP EMAIL, GEMINI & SEGRETI
# =============================================================================
def hash_password(plain_password: str) -> str:
    salt = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac("sha256", plain_password.encode("utf-8"), salt.encode("utf-8"), 120000)
    return f"pbkdf2_sha256${salt}${dk.hex()}"


def verify_password(plain_password: str, stored_value: str) -> bool:
    if not stored_value:
        return False

    if stored_value.startswith("pbkdf2_sha256$"):
        parts = stored_value.split("$", 2)
        if len(parts) != 3:
            return False
        _, salt, expected_hex = parts
        dk = hashlib.pbkdf2_hmac(
            "sha256",
            plain_password.encode("utf-8"),
            salt.encode("utf-8"),
            120000,
        )
        return secrets.compare_digest(dk.hex(), expected_hex)

    if stored_value.startswith("sha256$"):
        parts = stored_value.split("$", 2)
        if len(parts) != 3:
            return False
        _, salt, expected_hex = parts
        digest_hex = hashlib.sha256(f"{salt}{plain_password}".encode("utf-8")).hexdigest()
        return secrets.compare_digest(digest_hex, expected_hex)

    return secrets.compare_digest(plain_password, stored_value)


def get_secret_or_env(key_name: str, section: str | None = None) -> str:
    try:
        if section and section in st.secrets and key_name in st.secrets[section]:
            val = str(st.secrets[section][key_name] or "").strip()
            if val:
                return val
        if key_name in st.secrets:
            val = str(st.secrets[key_name] or "").strip()
            if val:
                return val
    except Exception:
        pass
    return str(os.environ.get(key_name) or "").strip()


def get_resolved_gemini_api_key(family_obj: dict | None = None) -> str:
    cfg = family_obj.get("study_config", {}) if isinstance(family_obj, dict) else {}
    return (
        get_secret_or_env("GEMINI_API_KEY", "gemini")
        or str(st.session_state.get("runtime_gemini_api_key") or "").strip()
        or str(cfg.get("api_key") or "").strip()
    )


def get_smtp_settings() -> dict:
    host = get_secret_or_env("SMTP_HOST", "smtp")
    port_raw = get_secret_or_env("SMTP_PORT", "smtp") or "587"
    username = get_secret_or_env("SMTP_USERNAME", "smtp") or get_secret_or_env("SMTP_USER", "smtp")
    password = get_secret_or_env("SMTP_PASSWORD", "smtp") or get_secret_or_env("SMTP_PASS", "smtp")
    sender = get_secret_or_env("SMTP_SENDER", "smtp") or get_secret_or_env("SMTP_FROM", "smtp") or username
    use_ssl_raw = (get_secret_or_env("SMTP_USE_SSL", "smtp") or "false").lower() in ("1", "true", "yes")
    try:
        port = int(port_raw)
    except ValueError:
        port = 465 if use_ssl_raw else 587
    return {
        "host": host,
        "port": port,
        "username": username,
        "password": password,
        "sender": sender,
        "use_ssl": use_ssl_raw or port == 465,
    }


def send_recovery_email(to_email: str, code: str, target_label: str) -> tuple[bool, str]:
    cfg = get_smtp_settings()
    if not cfg["host"] or not cfg["sender"]:
        return (
            False,
            "SMTP non configurato. Imposta SMTP_HOST e SMTP_SENDER (e credenziali SMTP_USERNAME / SMTP_PASSWORD) in st.secrets o variabili d'ambiente.",
        )

    msg = EmailMessage()
    msg["Subject"] = f"Vice Family HUD — Codice ripristino password ({target_label})"
    msg["From"] = cfg["sender"]
    msg["To"] = to_email
    msg.set_content(
        f"Ciao,\n\n"
        f"Hai richiesto il ripristino della password per: {target_label}\n"
        f"Il tuo codice di verifica a 6 cifre è: {code}\n\n"
        f"Il codice scade tra 10 minuti. Se non hai richiesto tu questa operazione, ignora questa email.\n"
    )

    try:
        if cfg["use_ssl"]:
            with smtplib.SMTP_SSL(cfg["host"], cfg["port"], timeout=15) as server:
                if cfg["username"] and cfg["password"]:
                    server.login(cfg["username"], cfg["password"])
                server.send_message(msg)
        else:
            with smtplib.SMTP(cfg["host"], cfg["port"], timeout=15) as server:
                server.ehlo()
                server.starttls()
                server.ehlo()
                if cfg["username"] and cfg["password"]:
                    server.login(cfg["username"], cfg["password"])
                server.send_message(msg)
        return True, "Codice inviato via email."
    except Exception as exc:
        return False, f"Errore invio email SMTP: {exc}"


def get_family_timezone_name(family_obj: dict | None) -> str:
    if isinstance(family_obj, dict):
        tz_name = str(family_obj.get("timezone") or "").strip()
        if tz_name:
            try:
                ZoneInfo(tz_name)
                return tz_name
            except Exception:
                pass
    return "Europe/Rome"


def get_family_tz_offset_hours(family_obj: dict | None) -> int:
    if isinstance(family_obj, dict):
        try:
            return int(family_obj.get("timezone_offset_hours", 0))
        except Exception:
            return 0
    return 0


def format_family_tz_label(family_obj: dict | None) -> str:
    tz_name = get_family_timezone_name(family_obj)
    offset = get_family_tz_offset_hours(family_obj)
    return f"{tz_name} ({offset:+d}h)" if offset != 0 else tz_name


def family_now(family_obj: dict | None) -> datetime:
    tz_name = get_family_timezone_name(family_obj)
    offset = get_family_tz_offset_hours(family_obj)
    dt = datetime.now(ZoneInfo(tz_name)).replace(tzinfo=None)
    return dt + timedelta(hours=offset) if offset != 0 else dt


def _hex_to_rgba(hex_color: str, alpha: float) -> str:
    h = str(hex_color or "#ff2a85").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if len(h) != 6:
        return f"rgba(255, 42, 133, {alpha})"
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return f"rgba({r}, {g}, {b}, {alpha})"
    except ValueError:
        return f"rgba(255, 42, 133, {alpha})"


def get_family_ui_style(family_obj: dict | None) -> dict:
    raw = family_obj.get("ui_style") if isinstance(family_obj, dict) else {}
    if not isinstance(raw, dict):
        raw = {}
    try:
        glow_float = max(0.0, min(2.5, float(raw.get("glow_intensity", DEFAULT_UI_STYLE["glow_intensity"]))))
    except Exception:
        glow_float = DEFAULT_UI_STYLE["glow_intensity"]
    try:
        rad_int = max(2, min(28, int(raw.get("card_radius", DEFAULT_UI_STYLE["card_radius"]))))
    except Exception:
        rad_int = DEFAULT_UI_STYLE["card_radius"]
    return {
        "primary_color": str(raw.get("primary_color") or DEFAULT_UI_STYLE["primary_color"]),
        "secondary_color": str(raw.get("secondary_color") or DEFAULT_UI_STYLE["secondary_color"]),
        "accent_color": str(raw.get("accent_color") or DEFAULT_UI_STYLE["accent_color"]),
        "glow_intensity": glow_float,
        "card_radius": rad_int,
    }


# =============================================================================
# PLANNING STUDIO: MATERIE, PESI %, GEMINI AI & EXPORT PDF
# =============================================================================
def _normalize_gemini_model_name(model_name: str) -> str:
    clean = str(model_name or "").strip()
    if clean.startswith("models/"):
        clean = clean.split("/", 1)[1]
    if clean in ("gemini-2.0-flash", "gemini-1.5-flash", "gemini-1.5-pro"):
        return GEMINI_MODELS[0]
    return clean or GEMINI_MODELS[0]


def _build_default_weights(subjects: list[str]) -> dict[str, int]:
    if not subjects:
        return {}
    base = 100 // len(subjects)
    rem = 100 - base * len(subjects)
    return {subj: base + (1 if i < rem else 0) for i, subj in enumerate(subjects)}


def ensure_study_defaults(family_obj: dict) -> None:
    subjects = family_obj.get("study_subjects")
    if not isinstance(subjects, list) or not subjects:
        subjects = list(DEFAULT_STUDY_SUBJECTS)

    clean_subjects = []
    seen = set()
    for s in subjects:
        txt = str(s or "").strip()
        if txt and txt.lower() not in seen:
            seen.add(txt.lower())
            clean_subjects.append(txt)
    if not clean_subjects:
        clean_subjects = list(DEFAULT_STUDY_SUBJECTS)
    family_obj["study_subjects"] = clean_subjects

    weights = family_obj.get("subject_weights")
    if not isinstance(weights, dict) or not weights:
        family_obj["subject_weights"] = _build_default_weights(clean_subjects)
    else:
        normalized_w = {}
        for subj in clean_subjects:
            try:
                normalized_w[subj] = max(0, min(100, int(weights.get(subj, 0))))
            except Exception:
                normalized_w[subj] = 0
        family_obj["subject_weights"] = normalized_w

    if not isinstance(family_obj.get("study_assessments"), list):
        family_obj["study_assessments"] = []

    if not isinstance(family_obj.get("study_plans"), list):
        family_obj["study_plans"] = []

    sc = family_obj.get("study_config")
    if not isinstance(sc, dict):
        sc = {}
    sc["model"] = _normalize_gemini_model_name(sc.get("model", GEMINI_MODELS[0]))
    sc["api_key"] = ""
    family_obj["study_config"] = sc


def generate_study_csv_template_bytes(member_names: list[str], subjects: list[str]) -> bytes:
    child_sample = member_names[-1] if member_names else "Leo"
    subj1 = subjects[0] if subjects else "Matematica"
    subj2 = subjects[1] if len(subjects) > 1 else "Storia"
    d1 = str(date.today() + timedelta(days=4))
    d2 = str(date.today() + timedelta(days=7))
    rows = [
        {
            "child_name": child_sample,
            "subject": subj1,
            "type": "Verifica",
            "date": d1,
            "topic": "Equazioni di secondo grado e disequazioni",
            "notes": "Portare calcolatrice scientifica",
        },
        {
            "child_name": child_sample,
            "subject": subj2,
            "type": "Interrogazione",
            "date": d2,
            "topic": "Prima Guerra Mondiale e cause",
            "notes": "Ripassare mappe concettuali",
        },
    ]
    out = io.StringIO()
    writer = csv.DictWriter(out, fieldnames=STUDY_CSV_TEMPLATE_COLUMNS)
    writer.writeheader()
    writer.writerows(rows)
    return out.getvalue().encode("utf-8-sig")


def _parse_csv_date(raw_val: object) -> str | None:
    s = str(raw_val or "").strip()
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%Y/%m/%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return None


def import_assessments_from_csv(uploaded_file, family_obj: dict) -> tuple[int, list[str]]:
    ensure_study_defaults(family_obj)
    errors: list[str] = []
    imported = 0

    try:
        text_data = uploaded_file.getvalue().decode("utf-8-sig", errors="replace")
    except Exception as exc:
        return 0, [f"Errore lettura CSV verifiche: {exc}"]

    sample_lines = "\n".join(text_data.splitlines()[:5])
    try:
        dialect = csv.Sniffer().sniff(sample_lines, delimiters=",;\t")
    except Exception:
        dialect = csv.excel

    reader = csv.DictReader(io.StringIO(text_data), dialect=dialect)
    if not reader.fieldnames:
        return 0, ["CSV privo di intestazioni valide."]

    norm_cols = {str(h).strip().lower(): h for h in reader.fieldnames if h}
    if "subject" not in norm_cols and "materia" not in norm_cols:
        return 0, ["Colonna obbligatoria 'subject' (o 'materia') mancante nel CSV."]

    subj_col = norm_cols.get("subject") or norm_cols.get("materia")
    child_col = norm_cols.get("child_name") or norm_cols.get("studente") or norm_cols.get("figlio")
    type_col = norm_cols.get("type") or norm_cols.get("tipo")
    date_col = norm_cols.get("date") or norm_cols.get("data")
    topic_col = norm_cols.get("topic") or norm_cols.get("argomento")
    notes_col = norm_cols.get("notes") or norm_cols.get("note")

    subjects_list = family_obj["study_subjects"]
    weights_map = family_obj["subject_weights"]
    subj_lookup = {s.lower(): s for s in subjects_list}

    for idx, row in enumerate(reader, start=2):
        raw_subj = str(row.get(subj_col) or "").strip() if subj_col else ""
        if not raw_subj:
            continue
        parsed_date = _parse_csv_date(row.get(date_col) if date_col else "")
        if not parsed_date:
            errors.append(f"Riga {idx} ('{raw_subj}'): data non valida o mancante.")
            continue

        subj_name = subj_lookup.get(raw_subj.lower(), raw_subj)
        if subj_name.lower() not in subj_lookup:
            subjects_list.append(subj_name)
            subj_lookup[subj_name.lower()] = subj_name
            weights_map.setdefault(subj_name, 10)

        child_name = str(row.get(child_col) or "").strip() if child_col else "Studente"
        assess_type = str(row.get(type_col) or "Verifica").strip() or "Verifica"
        topic = str(row.get(topic_col) or "").strip()
        notes = str(row.get(notes_col) or "").strip()

        family_obj["study_assessments"].append(
            {
                "id": f"VER-{uuid.uuid4().hex[:6].upper()}",
                "child_name": child_name or "Studente",
                "subject": subj_name,
                "type": assess_type,
                "date": parsed_date,
                "topic": topic,
                "notes": notes,
            }
        )
        imported += 1

    return imported, errors


def call_gemini_study_plan(
    api_key: str,
    model_name: str,
    family_name: str,
    child_scope: str,
    date_from: date,
    date_to: date,
    daily_hours: float,
    subjects: list[str],
    weights: dict[str, int],
    assessments: list[dict],
    extra_instructions: str = "",
) -> tuple[bool, str]:
    if not api_key.strip():
        return False, "API Key Gemini mancante. Impostala in st.secrets (GEMINI_API_KEY), variabile d'ambiente o nel pannello Admin."

    weights_lines = "\n".join(
        f"- {subj}: {int(weights.get(subj, 0))}%" for subj in subjects
    ) or "- Nessuna materia impostata"

    if assessments:
        assess_lines = "\n".join(
            f"- [{a.get('date')}] {a.get('child_name')} — {a.get('subject')} ({a.get('type', 'Verifica')}): "
            f"{a.get('topic') or 'Argomento non specificato'}"
            + (f" | Note: {a.get('notes')}" if a.get("notes") else "")
            for a in assessments
        )
    else:
        assess_lines = "- Nessuna verifica o interrogazione caricata nell'intervallo."

    prompt = (
        f"Sei un tutor scolastico esperto. Crea un piano di studi chiaro, realistico e ben strutturato in italiano "
        f"per la famiglia '{family_name}' (destinatario: {child_scope}).\n"
        f"Periodo: dal {date_from.strftime('%d/%m/%Y')} al {date_to.strftime('%d/%m/%Y')}.\n"
        f"Tempo di studio disponibile: circa {daily_hours:.1f} ore al giorno.\n\n"
        f"PERCENTUALI DI IMPEGNO PER MATERIA (impostate dall'Admin):\n{weights_lines}\n\n"
        f"VERIFICHE E INTERROGAZIONI IN PROGRAMMA:\n{assess_lines}\n\n"
        f"ISTRUZIONI AGGIUNTIVE:\n{extra_instructions.strip() or 'Nessuna.'}\n\n"
        "Requisiti del piano:\n"
        "1. Rispetta le percentuali di impegno per materia e dai priorità alle verifiche/interrogazioni più vicine.\n"
        "2. Suddividi giorno per giorno con blocchi orari/durata e pause brevi.\n"
        "3. Includi una breve checklist di ripasso attivo (flashcard, esercizi, simulazione orale) prima di ogni prova."
    )

    payload = {
        "contents": [{"parts": [{"text": prompt}]}],
        "generationConfig": {"temperature": 0.4},
    }

    primary_model = _normalize_gemini_model_name(model_name)
    models_to_try = [primary_model]
    for fallback in GEMINI_MODELS:
        if fallback not in models_to_try:
            models_to_try.append(fallback)

    last_error = ""
    for candidate_model in models_to_try:
        url = f"{GEMINI_API_BASE}/{urllib.parse.quote(candidate_model)}:generateContent?key={urllib.parse.quote(api_key.strip())}"
        req = urllib.request.Request(
            url,
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=45) as resp:
                raw = resp.read().decode("utf-8", errors="replace")
                parsed = json.loads(raw) if raw else {}
                candidates = parsed.get("candidates") or []
                if not candidates:
                    return False, "Gemini non ha restituito alcun candidato di risposta."
                parts = ((candidates[0].get("content") or {}).get("parts")) or []
                text_out = "\n".join(str(p.get("text") or "") for p in parts if p.get("text")).strip()
                if not text_out:
                    return False, "Risposta Gemini vuota."
                return True, text_out
        except urllib.error.HTTPError as exc:
            err_body = exc.read().decode("utf-8", errors="replace")
            last_error = f"Errore HTTP Gemini ({exc.code}) con {candidate_model}: {err_body}"
            if exc.code == 404:
                continue
            return False, last_error
        except Exception as exc:
            return False, f"Errore chiamata Gemini: {exc}"

    return False, last_error or "Nessun modello Gemini disponibile."


def build_study_plan_pdf_bytes(plan: dict, family_name: str) -> bytes:
    title_txt = f"Piano di Studi — {family_name} ({plan.get('child_name', 'Tutti')})"
    period_txt = f"Periodo: {plan.get('date_from', '')} -> {plan.get('date_to', '')} | Creato: {plan.get('created_at', '')}"
    md_text = str(plan.get("markdown_plan") or "")

    if not REPORTLAB_AVAILABLE:
        return f"{title_txt}\n{period_txt}\n{'=' * 60}\n\n{md_text}".encode("utf-8")

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, leftMargin=36, rightMargin=36, topMargin=36, bottomMargin=36)
    styles = getSampleStyleSheet()
    story = [
        Paragraph(f"<b>{html.escape(title_txt)}</b>", styles["Title"]),
        Paragraph(html.escape(period_txt), styles["Normal"]),
        Spacer(1, 14),
    ]

    weights_snap = plan.get("weights_snapshot") or {}
    if weights_snap:
        w_rows = [["Materia", "Impegno (%)"]] + [[str(k), f"{v}%"] for k, v in weights_snap.items()]
        wt = Table(w_rows, colWidths=[260, 110], repeatRows=1)
        wt.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1b0d36")),
                    ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                    ("FONTSIZE", (0, 0), (-1, -1), 9),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#c7b8ea")),
                    ("PADDING", (0, 0), (-1, -1), 4),
                ]
            )
        )
        story.append(wt)
        story.append(Spacer(1, 14))

    for raw_line in md_text.splitlines():
        line = raw_line.strip()
        if not line:
            story.append(Spacer(1, 6))
            continue
        clean = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", html.escape(line))
        if line.startswith("### "):
            story.append(Spacer(1, 8))
            story.append(Paragraph(f"<b>{html.escape(line[4:])}</b>", styles["Heading4"]))
        elif line.startswith("## "):
            story.append(Spacer(1, 10))
            story.append(Paragraph(f"<b>{html.escape(line[3:])}</b>", styles["Heading3"]))
        elif line.startswith("# "):
            story.append(Spacer(1, 12))
            story.append(Paragraph(f"<b>{html.escape(line[2:])}</b>", styles["Heading2"]))
        elif line.startswith(("- ", "* ")):
            bullet_txt = re.sub(r"\*\*(.+?)\*\*", r"<b>\1</b>", html.escape(line[2:]))
            story.append(Paragraph(f"&bull; {bullet_txt}", styles["Normal"]))
        else:
            story.append(Paragraph(clean, styles["Normal"]))

    doc.build(story)
    return buf.getvalue()


# =============================================================================
# PUSHOVER & GITHUB SYNC
# =============================================================================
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
        "last_sync_status": "",
        "last_sync_mode": "",
    }


def get_resolved_pushover_credentials(po_cfg: dict | None) -> tuple[str, str]:
    cfg = po_cfg if isinstance(po_cfg, dict) else {}
    api_token = (
        get_secret_or_env("PUSHOVER_API_TOKEN", "pushover")
        or str(st.session_state.get("runtime_pushover_token") or "").strip()
        or str(cfg.get("api_token") or "").strip()
    )
    default_user = (
        str(cfg.get("default_user_key") or "").strip()
        or get_secret_or_env("PUSHOVER_DEFAULT_USER_KEY", "pushover")
        or get_secret_or_env("PUSHOVER_USER_KEY", "pushover")
    )
    return api_token, default_user


def get_resolved_github_token(gh_cfg: dict | None) -> str:
    cfg = gh_cfg if isinstance(gh_cfg, dict) else {}
    return (
        get_secret_or_env("GITHUB_TOKEN", "github")
        or str(st.session_state.get("runtime_github_token") or "").strip()
        or str(cfg.get("token") or "").strip()
    )


def _sanitize_db_for_disk(data: dict) -> dict:
    sanitized = json.loads(json.dumps(data))
    gh = sanitized.get("github_sync")
    if isinstance(gh, dict):
        gh["token"] = ""
    for fam in (sanitized.get("families") or {}).values():
        if isinstance(fam, dict):
            if isinstance(fam.get("pushover_config"), dict):
                fam["pushover_config"]["api_token"] = ""
            if isinstance(fam.get("study_config"), dict):
                fam["study_config"]["api_key"] = ""
    return sanitized


def send_pushover_notification(
    message: str,
    user_key: str,
    api_token: str,
    title: str = "Vice Family HUD",
    priority: int = 0,
    url: str = "",
    url_title: str = "",
) -> tuple[bool, str]:
    if not api_token.strip() or not user_key.strip():
        return False, "API Token o User Key Pushover mancante."

    payload_dict = {
        "token": api_token.strip(),
        "user": user_key.strip(),
        "title": title,
        "message": message,
        "priority": int(priority),
    }
    if url.strip() and (url.strip().startswith("http://") or url.strip().startswith("https://")):
        payload_dict["url"] = url.strip()
        payload_dict["url_title"] = url_title.strip() or "Apri Meeting"

    payload = urllib.parse.urlencode(payload_dict).encode("utf-8")
    req = urllib.request.Request(
        PUSHOVER_API_URL,
        data=payload,
        headers={"Content-Type": "application/x-www-form-urlencoded"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=10) as resp:
            body = resp.read().decode("utf-8", errors="replace")
            parsed = json.loads(body) if body else {}
            if parsed.get("status") == 1:
                return True, "Notifica Pushover inviata!"
            return False, f"Risposta Pushover: {body}"
    except urllib.error.HTTPError as e:
        err_body = e.read().decode("utf-8", errors="replace")
        return False, f"Errore HTTP Pushover ({e.code}): {err_body}"
    except Exception as e:
        return False, f"Errore invio Pushover: {e}"


def push_json_to_github(gh_cfg: dict, mode: str = "manuale") -> tuple[bool, str]:
    token = get_resolved_github_token(gh_cfg)
    owner = str(gh_cfg.get("owner") or "").strip()
    repo = str(gh_cfg.get("repo") or "").strip()
    path = str(gh_cfg.get("path") or JSON_DB_PATH).strip().lstrip("/")
    branch = str(gh_cfg.get("branch") or "main").strip() or "main"

    if not all([token, owner, repo, path]):
        return False, "Configura Token, Owner, Repository e Percorso file per sincronizzare su GitHub."

    if not os.path.exists(JSON_DB_PATH):
        return False, f"File locale '{JSON_DB_PATH}' non trovato."

    try:
        with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
            raw_disk = json.load(f)
        clean_payload_obj = _sanitize_db_for_disk(raw_disk)
        raw_bytes = json.dumps(clean_payload_obj, indent=2, ensure_ascii=False).encode("utf-8")
    except Exception as e:
        return False, f"Errore lettura file locale '{JSON_DB_PATH}': {e}"

    api_url = f"https://api.github.com/repos/{urllib.parse.quote(owner)}/{urllib.parse.quote(repo)}/contents/{urllib.parse.quote(path)}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "ViceFamilyHUD/6.7",
    }

    existing_sha = None
    get_url = f"{api_url}?ref={urllib.parse.quote(branch)}"
    get_req = urllib.request.Request(get_url, headers=headers, method="GET")
    try:
        with urllib.request.urlopen(get_req, timeout=12) as resp:
            info = json.loads(resp.read().decode("utf-8"))
            existing_sha = info.get("sha")
    except urllib.error.HTTPError as e:
        if e.code != 404:
            err_txt = e.read().decode("utf-8", errors="replace")
            return False, f"Errore lettura file su GitHub ({e.code}): {err_txt}"
    except Exception as e:
        return False, f"Errore connessione GitHub GET: {e}"

    put_payload = {
        "message": f"Sync {path} ({mode}) - {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "content": base64.b64encode(raw_bytes).decode("ascii"),
        "branch": branch,
    }
    if existing_sha:
        put_payload["sha"] = existing_sha

    put_req = urllib.request.Request(
        api_url,
        data=json.dumps(put_payload).encode("utf-8"),
        headers={**headers, "Content-Type": "application/json"},
        method="PUT",
    )
    try:
        with urllib.request.urlopen(put_req, timeout=15) as resp:
            if resp.status in (200, 201):
                return True, f"Caricato su {owner}/{repo} ({branch}:{path})"
            return False, f"Risposta inattesa GitHub: HTTP {resp.status}"
    except urllib.error.HTTPError as e:
        err_txt = e.read().decode("utf-8", errors="replace")
        return False, f"Errore upload GitHub ({e.code}): {err_txt}"
    except Exception as e:
        return False, f"Errore connessione GitHub PUT: {e}"


def record_github_sync_result(mode: str, ok: bool, detail: str) -> None:
    now_str = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    status_str = f"{'OK' if ok else 'ERRORE'}: {detail}"
    if "db" in st.session_state and isinstance(st.session_state.db, dict):
        gh_cfg = st.session_state.db.setdefault("github_sync", default_github_config())
        gh_cfg["last_sync"] = now_str
        gh_cfg["last_sync_mode"] = mode
        gh_cfg["last_sync_status"] = status_str
        try:
            with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
                disk_data = json.load(f)
            disk_gh = disk_data.setdefault("github_sync", default_github_config())
            disk_gh["last_sync"] = now_str
            disk_gh["last_sync_mode"] = mode
            disk_gh["last_sync_status"] = status_str
            with open(JSON_DB_PATH, "w", encoding="utf-8") as f:
                json.dump(_sanitize_db_for_disk(disk_data), f, indent=2, ensure_ascii=False)
        except Exception:
            pass


@st.cache_resource
def _start_background_github_sync_worker() -> dict:
    state = {"started": True, "last_run_ts": 0.0}

    def _worker_loop():
        while True:
            pytime.sleep(15)
            try:
                if not os.path.exists(JSON_DB_PATH):
                    continue
                with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
                    disk_db = json.load(f)
                gh_cfg = disk_db.get("github_sync") or {}
                if not gh_cfg.get("enabled") or not gh_cfg.get("auto_sync_enabled", True):
                    continue
                now_ts = pytime.time()
                if now_ts - state["last_run_ts"] >= AUTO_SYNC_INTERVAL_SECONDS:
                    state["last_run_ts"] = now_ts
                    ok, detail = push_json_to_github(gh_cfg, mode="automatica (2m)")
                    ts_label = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
                    st_label = f"{'OK' if ok else 'ERRORE'}: {detail}"
                    with open(JSON_DB_PATH, "r", encoding="utf-8") as f2:
                        latest_db = json.load(f2)
                    latest_gh = latest_db.setdefault("github_sync", default_github_config())
                    latest_gh["last_sync"] = ts_label
                    latest_gh["last_sync_mode"] = "automatica (2m)"
                    latest_gh["last_sync_status"] = st_label
                    with open(JSON_DB_PATH, "w", encoding="utf-8") as f3:
                        json.dump(_sanitize_db_for_disk(latest_db), f3, indent=2, ensure_ascii=False)
            except Exception:
                pass

    threading.Thread(target=_worker_loop, name="GitHubAutoSyncWorker", daemon=True).start()
    return state


_start_background_github_sync_worker()


# =============================================================================
# DATABASE JSON: INIZIALIZZAZIONE, CARICAMENTO E SALVATAGGIO
# =============================================================================
def _build_default_family_entry(
    password_plain: str,
    timezone_name: str = "Europe/Rome",
    recovery_email: str = "",
    members_seed: list | None = None,
    appointments_seed: list | None = None,
) -> dict:
    raw_members = members_seed if members_seed is not None else [
        {"name": "Mirko", "role": "Admin", "color": "#ff2a85", "icon": "M", "pushover_user_key": "", "email": "", "password_hash": hash_password("mirko2026")},
        {"name": "Elena", "role": "Membro", "color": "#00f0ff", "icon": "E", "pushover_user_key": "", "email": "", "password_hash": hash_password("elena2026")},
        {"name": "Leo", "role": "Membro", "color": "#ff9e00", "icon": "L", "pushover_user_key": "", "email": "", "password_hash": hash_password("leo2026")},
    ]

    normalized_members = []
    for m in raw_members:
        m_copy = dict(m)
        m_name = str(m_copy.get("name") or "Membro").strip()
        if not m_copy.get("password_hash"):
            m_copy["password_hash"] = hash_password(f"{m_name.lower().replace(' ', '')}2026")
        m_copy.setdefault("email", "")
        m_copy.setdefault("pushover_user_key", "")
        normalized_members.append(m_copy)

    entry = {
        "password": hash_password(password_plain),
        "recovery_email": recovery_email.strip(),
        "timezone": timezone_name,
        "timezone_offset_hours": 0,
        "ui_style": dict(DEFAULT_UI_STYLE),
        "meeting_links": [
            {"label": "Google Meet Famiglia", "url": "https://meet.google.com/new"},
            {"label": "Zoom Stanza Principale", "url": "https://zoom.us/"},
        ],
        "pushover_config": {"api_token": "", "default_user_key": "", "priority": 0},
        "study_config": {"api_key": "", "model": GEMINI_MODELS[0]},
        "study_subjects": list(DEFAULT_STUDY_SUBJECTS),
        "subject_weights": _build_default_weights(DEFAULT_STUDY_SUBJECTS),
        "study_assessments": [],
        "study_plans": [],
        "members": normalized_members,
        "appointments": appointments_seed if appointments_seed is not None else [],
    }
    ensure_study_defaults(entry)
    return entry


def _normalize_db_schema(data: dict) -> dict:
    if not isinstance(data, dict):
        data = {}
    if "families" not in data or not isinstance(data["families"], dict) or not data["families"]:
        today_str = str(date.today())
        tomorrow_str = str(date.today() + timedelta(days=1))
        data["families"] = {
            "Famiglia Rossi": _build_default_family_entry(
                password_plain="vice2026",
                appointments_seed=[
                    {
                        "id": "MIS-101",
                        "title": "Allenamento Calcio Leo",
                        "category": "Sport",
                        "date": today_str,
                        "start_time": "17:30",
                        "end_time": "19:00",
                        "location": "Stadio Mario Rigamonti, Brescia",
                        "lat": 45.5547,
                        "lon": 10.2236,
                        "is_online": False,
                        "meeting_link": "",
                        "reminder": "1 ora prima",
                        "assigned_to": ["Mirko", "Leo"],
                        "notes": "Portare borraccia, parastinchi e scarpe da calcetto.",
                        "completed": False,
                        "push_last_sent": "",
                        "reminder_push_sent": {},
                    },
                    {
                        "id": "MIS-102",
                        "title": "Spesa & Cena sul Lungomare",
                        "category": "Famiglia",
                        "date": tomorrow_str,
                        "start_time": "19:30",
                        "end_time": "21:30",
                        "location": "Piazza della Vittoria, Brescia",
                        "lat": 45.5398,
                        "lon": 10.2191,
                        "is_online": False,
                        "meeting_link": "",
                        "reminder": "2 ore prima",
                        "assigned_to": ["Mirko", "Elena", "Leo"],
                        "notes": "Controllare lista spesa prima di uscire.",
                        "completed": False,
                        "push_last_sent": "",
                        "reminder_push_sent": {},
                    },
                ],
            )
        }

    for _, fam in data["families"].items():
        fam.setdefault("recovery_email", "")
        fam.setdefault("timezone", "Europe/Rome")
        fam.setdefault("timezone_offset_hours", 0)
        if not isinstance(fam.get("ui_style"), dict):
            fam["ui_style"] = dict(DEFAULT_UI_STYLE)
        else:
            merged_ui = dict(DEFAULT_UI_STYLE)
            merged_ui.update(fam["ui_style"])
            fam["ui_style"] = merged_ui
        fam.setdefault("meeting_links", [])
        fam.setdefault("pushover_config", {"api_token": "", "default_user_key": "", "priority": 0})
        ensure_study_defaults(fam)
        fam.setdefault("members", [])
        for m in fam["members"]:
            m.setdefault("email", "")
            m.setdefault("pushover_user_key", "")
            if not m.get("password_hash"):
                m_name = str(m.get("name") or "Membro").strip()
                m["password_hash"] = hash_password(f"{m_name.lower().replace(' ', '')}2026")
        fam.setdefault("appointments", [])
        for ap in fam["appointments"]:
            ap.setdefault("is_online", False)
            ap.setdefault("meeting_link", "")
            ap.setdefault("push_last_sent", "")
            if not isinstance(ap.get("reminder_push_sent"), dict):
                ap["reminder_push_sent"] = {}

    gh_def = default_github_config()
    if isinstance(data.get("github_sync"), dict):
        gh_def.update(data["github_sync"])
    gh_def["token"] = ""
    data["github_sync"] = gh_def
    return data


def load_db() -> dict:
    if not os.path.exists(JSON_DB_PATH):
        db_data = _normalize_db_schema({})
        save_db(db_data)
        return db_data
    try:
        with open(JSON_DB_PATH, "r", encoding="utf-8") as f:
            raw = json.load(f)
        return _normalize_db_schema(raw)
    except Exception:
        db_data = _normalize_db_schema({})
        save_db(db_data)
        return db_data


def save_db(db_data: dict) -> None:
    gh_cfg = db_data.get("github_sync") if isinstance(db_data, dict) else {}
    if isinstance(gh_cfg, dict) and str(gh_cfg.get("token") or "").strip():
        st.session_state["runtime_github_token"] = str(gh_cfg.get("token") or "").strip()

    for fam in (db_data.get("families") or {}).values():
        if isinstance(fam, dict):
            if isinstance(fam.get("pushover_config"), dict):
                po_tok = str(fam["pushover_config"].get("api_token") or "").strip()
                if po_tok:
                    st.session_state["runtime_pushover_token"] = po_tok
            if isinstance(fam.get("study_config"), dict):
                gem_tok = str(fam["study_config"].get("api_key") or "").strip()
                if gem_tok:
                    st.session_state["runtime_gemini_api_key"] = gem_tok

    disk_safe = _sanitize_db_for_disk(db_data)
    with open(JSON_DB_PATH, "w", encoding="utf-8") as f:
        json.dump(disk_safe, f, indent=2, ensure_ascii=False)


# =============================================================================
# GEOCODIFICA, CSV, EXPORT EXCEL / PDF & MAPPA NEURALE
# =============================================================================
@st.cache_data(ttl=86400, show_spinner=False)
def geocode_address(address: str) -> tuple[float | None, float | None]:
    clean_addr = (address or "").strip()
    if not clean_addr:
        return None, None
    queries = [clean_addr]
    if "italia" not in clean_addr.lower() and "italy" not in clean_addr.lower():
        queries.append(f"{clean_addr}, Italia")
    for q in queries:
        url = f"https://nominatim.openstreetmap.org/search?q={urllib.parse.quote(q)}&format=json&limit=1"
        req = urllib.request.Request(url, headers={"User-Agent": "ViceFamilyAgendaHUD/6.7"})
        try:
            with urllib.request.urlopen(req, timeout=8) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                if data:
                    return float(data[0]["lat"]), float(data[0]["lon"])
        except Exception:
            continue
    return None, None


def generate_csv_template_bytes(member_names: list[str]) -> bytes:
    sample_members = ";".join(member_names[:2]) if member_names else "Mirko;Elena"
    sample_date = str(date.today() + timedelta(days=2))
    rows = [
        {
            "title": "Visita Controllo Pediatra",
            "category": "Medico",
            "date": sample_date,
            "start_time": "16:00",
            "end_time": "16:45",
            "location": "Via Solferino 20, Brescia",
            "is_online": "NO",
            "meeting_link": "",
            "reminder": "1 giorno prima",
            "assigned_to": sample_members,
            "notes": "Portare tessera sanitaria e libretto",
            "completed": "NO",
            "lat": "",
            "lon": "",
        }
    ]
    out = io.StringIO()
    writer = csv.DictWriter(out, fieldnames=CSV_TEMPLATE_COLUMNS)
    writer.writeheader()
    writer.writerows(rows)
    return out.getvalue().encode("utf-8-sig")


def _parse_bool_flag(val: object) -> bool:
    return str(val or "").strip().lower() in ("1", "true", "yes", "si", "sì", "y", "on")


def _parse_csv_time(raw_val: object, fallback: str) -> str:
    s = str(raw_val or "").strip()
    if not s:
        return fallback
    for fmt in ("%H:%M", "%H:%M:%S", "%I:%M %p"):
        try:
            return datetime.strptime(s, fmt).strftime("%H:%M")
        except ValueError:
            continue
    return fallback


def import_events_from_csv(uploaded_file, family_obj: dict, member_names: list[str], auto_geocode: bool = False) -> tuple[int, list[str]]:
    errors, imported_count = [], 0
    try:
        text_data = uploaded_file.getvalue().decode("utf-8-sig", errors="replace")
    except Exception as e:
        return 0, [f"Impossibile leggere il file CSV: {e}"]

    try:
        dialect = csv.Sniffer().sniff("\n".join(text_data.splitlines()[:5]), delimiters=",;\t")
    except Exception:
        dialect = csv.excel

    reader = csv.DictReader(io.StringIO(text_data), dialect=dialect)
    if not reader.fieldnames:
        return 0, ["Il file CSV non contiene intestazioni valide."]

    normalized_map = {str(h).strip().lower(): h for h in reader.fieldnames if h}
    if "title" not in normalized_map:
        return 0, ["Colonna obbligatoria 'title' mancante nel CSV."]

    member_lookup = {m.lower(): m for m in member_names}
    category_lookup = {c.lower(): c for c in CATEGORY_STYLES.keys()}

    for idx, row in enumerate(reader, start=2):
        def get_col(col_name: str) -> str:
            orig_key = normalized_map.get(col_name.lower())
            return str(row.get(orig_key) or "").strip() if orig_key else ""

        title_val = get_col("title")
        if not title_val:
            continue
        parsed_date = _parse_csv_date(get_col("date"))
        if not parsed_date:
            errors.append(f"Riga {idx} ('{title_val}'): data non valida.")
            continue

        start_str = _parse_csv_time(get_col("start_time"), "09:00")
        end_str = _parse_csv_time(get_col("end_time"), "10:00")
        cat_val = category_lookup.get(get_col("category").lower(), "Famiglia")
        is_online_val = _parse_bool_flag(get_col("is_online"))
        meeting_link_val = get_col("meeting_link")
        loc_val = "Meeting Online" if is_online_val else (get_col("location") or "Luogo non specificato")
        rem_val = get_col("reminder") if get_col("reminder") in REMINDER_OPTIONS else "1 ora prima"

        assigned_raw = get_col("assigned_to")
        if assigned_raw:
            tokens = [t.strip() for t in assigned_raw.replace(",", ";").split(";") if t.strip()]
            matched = [member_lookup[t.lower()] for t in tokens if t.lower() in member_lookup]
            assigned_final = matched or list(member_names)
        else:
            assigned_final = list(member_names)

        lat_val = lon_val = None
        if get_col("lat") and get_col("lon"):
            try:
                lat_val = float(get_col("lat").replace(",", "."))
                lon_val = float(get_col("lon").replace(",", "."))
            except ValueError:
                lat_val = lon_val = None
        if not is_online_val and (lat_val is None or lon_val is None) and auto_geocode and loc_val != "Luogo non specificato":
            lat_val, lon_val = geocode_address(loc_val)

        family_obj.setdefault("appointments", []).append(
            {
                "id": f"MIS-{uuid.uuid4().hex[:6].upper()}",
                "title": title_val,
                "category": cat_val,
                "date": parsed_date,
                "start_time": start_str,
                "end_time": end_str,
                "location": loc_val,
                "lat": lat_val,
                "lon": lon_val,
                "is_online": is_online_val,
                "meeting_link": meeting_link_val if is_online_val else "",
                "reminder": rem_val,
                "assigned_to": assigned_final,
                "notes": get_col("notes"),
                "completed": _parse_bool_flag(get_col("completed")),
                "push_last_sent": "",
                "reminder_push_sent": {},
            }
        )
        imported_count += 1
    return imported_count, errors


def generate_meeting_links_csv_template_bytes() -> bytes:
    rows = [{"label": "Google Meet Pediatra", "url": "https://meet.google.com/new"}]
    out = io.StringIO()
    writer = csv.DictWriter(out, fieldnames=LINKS_CSV_TEMPLATE_COLUMNS)
    writer.writeheader()
    writer.writerows(rows)
    return out.getvalue().encode("utf-8-sig")


def import_meeting_links_from_csv(uploaded_file, family_obj: dict) -> tuple[int, list[str]]:
    errors, added = [], 0
    try:
        text_data = uploaded_file.getvalue().decode("utf-8-sig", errors="replace")
    except Exception as e:
        return 0, [f"Errore lettura CSV link: {e}"]
    try:
        dialect = csv.Sniffer().sniff("\n".join(text_data.splitlines()[:5]), delimiters=",;\t")
    except Exception:
        dialect = csv.excel
    reader = csv.DictReader(io.StringIO(text_data), dialect=dialect)
    if not reader.fieldnames:
        return 0, ["CSV link privo di intestazioni."]
    norm_cols = {str(h).strip().lower(): h for h in reader.fieldnames if h}
    url_col = norm_cols.get("url") or norm_cols.get("link")
    lbl_col = norm_cols.get("label") or norm_cols.get("nome") or norm_cols.get("titolo")
    if not url_col:
        return 0, ["Colonna 'url' mancante."]
    existing_links = family_obj.setdefault("meeting_links", [])
    existing_urls = {str(x.get("url") or "").strip() for x in existing_links}
    for idx, row in enumerate(reader, start=2):
        u = str(row.get(url_col) or "").strip()
        if not u:
            continue
        if not u.startswith(("http://", "https://")):
            errors.append(f"Riga {idx}: URL non valido ('{u}').")
            continue
        lbl = (str(row.get(lbl_col) or "").strip() if lbl_col else "") or u
        if u not in existing_urls:
            existing_links.append({"label": lbl, "url": u})
            existing_urls.add(u)
            added += 1
    return added, errors


def build_events_excel_bytes(appointments_list: list[dict], family_name: str) -> bytes:
    rows = []
    for ap in appointments_list:
        try:
            d_it = datetime.strptime(ap.get("date", ""), "%Y-%m-%d").strftime("%d/%m/%Y")
        except Exception:
            d_it = ap.get("date", "")
        rows.append(
            {
                "Data": d_it,
                "Inizio": ap.get("start_time", ""),
                "Fine": ap.get("end_time", ""),
                "Titolo": ap.get("title", ""),
                "Categoria": ap.get("category", ""),
                "Modalità": "Meeting Online" if ap.get("is_online") else "In Presenza",
                "Luogo / Link": ap.get("meeting_link") if ap.get("is_online") else ap.get("location", ""),
                "Assegnato a": ", ".join(ap.get("assigned_to", [])),
                "Promemoria": ap.get("reminder", ""),
                "Stato": "Completata" if ap.get("completed") else "Attiva",
                "Note": ap.get("notes", ""),
            }
        )
    df_exp = pd.DataFrame(rows)
    out = io.BytesIO()
    if OPENPYXL_AVAILABLE:
        wb = Workbook()
        ws = wb.active
        ws.title = "Eventi"
        ws.append([f"Registro Eventi - {family_name}"])
        ws.append([])
        if not df_exp.empty:
            ws.append(list(df_exp.columns))
            fill = PatternFill(start_color="1B0D36", end_color="1B0D36", fill_type="solid")
            font = Font(color="FFFFFF", bold=True)
            for cell in ws[3]:
                cell.fill = fill
                cell.font = font
            for r_vals in df_exp.itertuples(index=False):
                ws.append(list(r_vals))
        wb.save(out)
        return out.getvalue()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        df_exp.to_excel(writer, sheet_name="Eventi", index=False)
    return out.getvalue()


def build_events_pdf_bytes(appointments_list: list[dict], family_name: str, active_user: str) -> bytes:
    buf = io.BytesIO()
    if not REPORTLAB_AVAILABLE:
        lines = [f"Registro Eventi - {family_name} ({active_user})"]
        for ap in appointments_list:
            lines.append(f"{ap.get('date')} {ap.get('start_time')} | {ap.get('title')}")
        return "\n".join(lines).encode("utf-8")
    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    styles = getSampleStyleSheet()
    story = [
        Paragraph(f"<b>Vice Family HUD — Registro Eventi ({html.escape(family_name)})</b>", styles["Title"]),
        Paragraph(f"Filtro: {html.escape(active_user)} | {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles["Normal"]),
        Spacer(1, 12),
    ]
    data = [["Data", "Orario", "Titolo", "Categoria", "Luogo / Link", "Assegnato a", "Stato"]]
    for ap in appointments_list:
        try:
            d_it = datetime.strptime(ap.get("date", ""), "%Y-%m-%d").strftime("%d/%m/%Y")
        except Exception:
            d_it = ap.get("date", "")
        loc = str(ap.get("meeting_link") or "Meeting Online") if ap.get("is_online") else str(ap.get("location") or "")
        data.append([d_it, f"{ap.get('start_time','')}-{ap.get('end_time','')}", str(ap.get("title", "")), str(ap.get("category", "")), loc[:45], ", ".join(ap.get("assigned_to", [])), "Completata" if ap.get("completed") else "Attiva"])
    tbl = Table(data, colWidths=[70, 75, 175, 80, 185, 115, 70], repeatRows=1)
    tbl.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1b0d36")), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white), ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#c7b8ea")), ("FONTSIZE", (0, 0), (-1, -1), 8.5)]))
    story.append(tbl)
    doc.build(story)
    return buf.getvalue()


def render_meeting_link_html(meeting_link: str, is_completed: bool, secondary_color: str = "#00f0ff") -> str:
    clean_url = (meeting_link or "").strip()
    if not clean_url:
        return ""
    safe_href = html.escape(clean_url, quote=True)
    safe_text = html.escape(clean_url)
    col = "#9ca3af" if is_completed else secondary_color
    return f' &nbsp;—&nbsp; <a href="{safe_href}" target="_blank" rel="noopener noreferrer" style="color:{col}; text-decoration:underline; font-weight:700;">{safe_text}</a>'


def render_neural_map_box(online_items: list[dict], members_list: list[dict], ui_style: dict, height: int = 450) -> None:
    member_color_map = {m.get("name"): m.get("color", ui_style["secondary_color"]) for m in members_list}
    c_prim, c_sec, c_acc = ui_style["primary_color"], ui_style["secondary_color"], ui_style["accent_color"]
    glow, rad = ui_style["glow_intensity"], ui_style["card_radius"]

    if not online_items:
        components.html(
            f"""
            <div style="width:100%;height:100%;background:#090414;border:2px solid {_hex_to_rgba(c_sec,0.7)};border-radius:{rad}px;padding:16px;box-sizing:border-box;color:#e8e0ff;font-family:Arial,sans-serif;display:flex;flex-direction:column;justify-content:space-between;">
                <div style="font-size:12px;font-weight:800;color:{c_sec};">🧠 Mappa Neurale // Nodi Online</div>
                <div style="text-align:center;color:#b8add9;font-size:13px;">Nessun meeting online attivo per i filtri selezionati.</div>
                <div style="font-size:11px;color:#8f82b8;text-align:center;">Solo meeting online non completati</div>
            </div>
            """,
            height=height,
            scrolling=False,
        )
        return

    cx, cy, rx, ry = 190, 96, 132, 62
    edges_svg, nodes_svg, cards_html = [], [], []
    for idx, item in enumerate(online_items[:8]):
        angle = (2 * math.pi * idx / max(1, min(len(online_items), 8))) - (math.pi / 2)
        nx = cx + rx * (0.85 if len(online_items) == 1 else math.cos(angle))
        ny = cy + (0.0 if len(online_items) == 1 else ry * math.sin(angle))
        cat_col = CATEGORY_STYLES.get(item.get("category", "Famiglia"), {"color": c_prim})["color"]
        assigned_list = item.get("assigned_to", [])
        m_col = member_color_map.get(assigned_list[0], c_sec) if assigned_list else c_sec
        edges_svg.append(f'<line x1="{cx}" y1="{cy}" x2="{nx:.1f}" y2="{ny:.1f}" stroke="{m_col}" stroke-width="1.8" stroke-dasharray="4,3" />')
        nodes_svg.append(
            f'<circle cx="{nx:.1f}" cy="{ny:.1f}" r="14" fill="#14082b" stroke="{cat_col}" stroke-width="2.5" />'
            f'<text x="{nx:.1f}" y="{ny + 26:.1f}" text-anchor="middle" fill="#f3ecff" font-size="10">{html.escape(str(item.get("title",""))[:15])}</text>'
        )
        safe_url = html.escape(str(item.get("meeting_link") or ""), quote=True)
        link_btn = f'<a href="{safe_url}" target="_blank" style="color:{c_sec};font-size:11px;font-weight:700;">🔗 Apri Call</a>' if safe_url else ""
        cards_html.append(
            f'<div style="border-left:3px solid {cat_col};background:rgba(20,10,42,0.92);border-radius:8px;padding:8px 10px;margin-bottom:7px;">'
            f'<div style="font-size:12.5px;font-weight:800;color:#fff;">{html.escape(str(item.get("title","")))}</div>'
            f'<div style="font-size:11px;color:#c8bee6;">👥 {html.escape(", ".join(assigned_list))} &nbsp; {link_btn}</div></div>'
        )

    components.html(
        f"""
        <div style="width:100%;height:100%;background:#090414;border:2px solid {c_sec};border-radius:{rad}px;padding:12px;box-sizing:border-box;font-family:Arial,sans-serif;display:flex;flex-direction:column;box-shadow:0 0 {round(16*glow)}px {_hex_to_rgba(c_sec,0.25)};">
            <div style="font-size:12px;font-weight:900;color:{c_sec};margin-bottom:6px;">🧠 Mappa Neurale Meeting Online ({len(online_items)})</div>
            <svg viewBox="0 0 380 190" width="100%" height="185" style="background:rgba(11,5,24,0.8);border-radius:10px;margin-bottom:8px;">
                {''.join(edges_svg)}
                <circle cx="{cx}" cy="{cy}" r="22" fill="{_hex_to_rgba(c_prim,0.28)}" stroke="{c_prim}" stroke-width="2.5" />
                <text x="{cx}" y="{cy+4}" text-anchor="middle" fill="#fff" font-size="10" font-weight="800">HUB</text>
                {''.join(nodes_svg)}
            </svg>
            <div style="flex:1;overflow-y:auto;">{''.join(cards_html)}</div>
        </div>
        """,
        height=height,
        scrolling=False,
    )


# =============================================================================
# STILE CSS DINAMICO GTA VI / VICE CITY HUD
# =============================================================================
def inject_gta_vi_css(ui_style: dict | None = None) -> None:
    cfg = get_family_ui_style(ui_style)
    c_prim, c_sec, c_acc = cfg["primary_color"], cfg["secondary_color"], cfg["accent_color"]
    glow, rad = cfg["glow_intensity"], cfg["card_radius"]
    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Oswald:wght@600;700&family=Plus+Jakarta+Sans:wght@400;600;700;800&display=swap');
        .stApp {{
            background: radial-gradient(circle at 12% 8%, {_hex_to_rgba(c_prim, 0.24)} 0%, transparent 38%), radial-gradient(circle at 88% 12%, {_hex_to_rgba(c_sec, 0.20)} 0%, transparent 40%), linear-gradient(180deg, #090514 0%, #120826 55%, #090514 100%);
            color: #f7f4ff; font-family: 'Plus Jakarta Sans', sans-serif;
        }}
        h1, h2, h3 {{ font-family: 'Oswald', sans-serif !important; letter-spacing: 1px; text-transform: uppercase; }}
        .vice-hero {{
            background: linear-gradient(120deg, {_hex_to_rgba(c_prim, 0.22)} 0%, rgba(20, 10, 43, 0.92) 48%, {_hex_to_rgba(c_sec, 0.18)} 100%);
            border: 1.5px solid {_hex_to_rgba(c_sec, 0.55)}; border-radius: {rad}px; padding: 20px 24px; margin-bottom: 18px;
            box-shadow: 0 0 {round(24*glow)}px {_hex_to_rgba(c_prim, min(0.85, 0.28*glow))};
        }}
        .vice-hero-title {{ font-size: 2.2rem; font-weight: 700; margin: 0; background: linear-gradient(90deg, {c_prim}, {c_acc}, {c_sec}); -webkit-background-clip: text; -webkit-text-fill-color: transparent; }}
        .vice-hero-sub {{ color: #d8cef2; font-size: 0.95rem; margin-top: 6px; }}
        .mission-card {{ background: rgba(19, 12, 38, 0.96); border: 1px solid {_hex_to_rgba(c_sec, 0.35)}; border-left: 5px solid {c_prim}; border-radius: {max(4, rad-2)}px; padding: 14px 18px; margin-bottom: 12px; }}
        .mission-header {{ display: flex; justify-content: space-between; align-items: center; gap: 12px; margin-bottom: 6px; }}
        .mission-title {{ font-family: 'Oswald', sans-serif; font-size: 1.25rem; color: #ffffff; }}
        .mission-badge {{ font-size: 0.72rem; font-weight: 800; padding: 3px 9px; border-radius: 999px; text-transform: uppercase; }}
        .hud-pill {{ display: inline-block; background: rgba(15, 9, 31, 0.9); border: 1px solid {_hex_to_rgba(c_sec, 0.5)}; color: {c_sec}; padding: 3px 10px; border-radius: 999px; font-size: 0.78rem; font-weight: 700; margin-right: 6px; margin-top: 4px; }}
        .reminder-alert {{ background: linear-gradient(90deg, {_hex_to_rgba(c_acc, 0.22)}, {_hex_to_rgba(c_prim, 0.22)}); border: 1px solid {c_acc}; border-radius: {max(4, rad-2)}px; padding: 12px 16px; margin-bottom: 12px; color: #fff6e5; }}
        div.stButton > button, div.stDownloadButton > button {{ background: linear-gradient(90deg, {c_prim} 0%, {c_acc} 100%); color: #ffffff; font-family: 'Oswald', sans-serif; letter-spacing: 1px; text-transform: uppercase; border: none; border-radius: {max(4, rad-4)}px; }}
        </style>
        """,
        unsafe_allow_html=True,
    )


# =============================================================================
# STATO SESSIONE & HELPER EVENTI
# =============================================================================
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
active_style_source = families_dict.get(st.session_state.authenticated_family) if st.session_state.authenticated_family in families_dict else DEFAULT_UI_STYLE
inject_gta_vi_css(active_style_source)


def get_active_reminders(appointments: list, user_filter: str, family_obj: dict | None = None) -> list:
    now = family_now(family_obj)
    triggered = []
    for ap in appointments:
        if ap.get("completed") or (user_filter != "Tutti" and user_filter not in ap.get("assigned_to", [])):
            continue
        delta = REMINDER_DELTAS.get(ap.get("reminder", "Nessun promemoria"))
        if not delta:
            continue
        try:
            start_dt = datetime.strptime(f"{ap['date']} {ap['start_time']}", "%Y-%m-%d %H:%M")
            if (start_dt - delta) <= now <= start_dt + timedelta(minutes=30):
                triggered.append((ap, start_dt))
        except Exception:
            continue
    return triggered


def notify_appointment_pushover(ap: dict, family_obj: dict, is_auto_reminder: bool = False) -> list[tuple[str, bool, str]]:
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
    place_line = f"Meeting Online ({meeting_link or 'link non specificato'})" if is_online else str(ap.get("location"))
    members_by_name = {m["name"]: m for m in family_obj.get("members", [])}
    results = []
    for member_name in ap.get("assigned_to", []):
        target_key = str(members_by_name.get(member_name, {}).get("pushover_user_key") or "").strip() or default_user_key
        if not target_key:
            results.append((member_name, False, "User Key Pushover non impostata"))
            continue
        msg = (
            f"Ciao {member_name}, {'Promemoria' if is_auto_reminder else 'Missione'}:\n"
            f"• {ap.get('title')} [{ap.get('category', 'Famiglia')}]\n"
            f"• {date_it} {ap.get('start_time')}-{ap.get('end_time')} ({tz_label})\n"
            f"• {place_line}\n• Note: {ap.get('notes') or 'Nessuna'}"
        )
        ok, info = send_pushover_notification(
            message=msg,
            user_key=target_key,
            api_token=api_token,
            title=f"VICE // {ap.get('title', 'Missione')}",
            priority=priority,
            url=meeting_link if is_online else "",
        )
        results.append((member_name, ok, info))
    if any(r[1] for r in results):
        ap["push_last_sent"] = family_now(family_obj).strftime("%d/%m/%Y %H:%M")
    return results


def auto_notify_active_reminders(active_reminders: list, family_obj: dict, db_ref: dict) -> list[tuple[str, str, bool, str]]:
    api_token, default_user_key = get_resolved_pushover_credentials(family_obj.get("pushover_config", {}))
    if not api_token or (not default_user_key and not any(m.get("pushover_user_key") for m in family_obj.get("members", []))):
        return []
    logs, changed = [], False
    for ap, _ in active_reminders:
        rem = str(ap.get("reminder") or "").strip()
        if not rem or rem == "Nessun promemoria":
            continue
        sent_map = ap.setdefault("reminder_push_sent", {})
        if sent_map.get(rem):
            continue
        res = notify_appointment_pushover(ap, family_obj, is_auto_reminder=True)
        if any(ok for _, ok, _ in res):
            sent_map[rem] = family_now(family_obj).strftime("%d/%m/%Y %H:%M")
            changed = True
        for m_name, ok, detail in res:
            logs.append((str(ap.get("title", "")), m_name, ok, detail))
    if changed:
        save_db(db_ref)
    return logs


def _parse_hhmm(raw_t: str, fallback: time) -> time:
    try:
        p = str(raw_t or "").strip().split(":")
        return time(int(p[0]), int(p[1]))
    except Exception:
        return fallback


def render_edit_appointment_panel(ap: dict, family_obj: dict, db_ref: dict, edit_key: str) -> None:
    member_names = [m["name"] for m in family_obj.get("members", [])]
    meeting_links = family_obj.get("meeting_links", [])
    with st.container(border=True):
        e_title = st.text_input("🎯 Titolo *", value=str(ap.get("title", "")), key=f"{edit_key}_title")
        cat_keys = list(CATEGORY_STYLES.keys())
        e_category = st.selectbox("🏷️ Categoria", options=cat_keys, index=cat_keys.index(ap.get("category", "Famiglia")) if ap.get("category") in cat_keys else 0, key=f"{edit_key}_cat")
        curr_d = datetime.strptime(ap.get("date", str(date.today())), "%Y-%m-%d").date()
        e_date = st.date_input("📅 Data", value=curr_d, format="DD/MM/YYYY", key=f"{edit_key}_date")
        e_start = st.time_input("⏰ Inizio", value=_parse_hhmm(ap.get("start_time", "17:00"), time(17, 0)), key=f"{edit_key}_start")
        e_end = st.time_input("🏁 Fine", value=_parse_hhmm(ap.get("end_time", "18:00"), time(18, 0)), key=f"{edit_key}_end")
        e_online = st.checkbox("🌐 Meeting online", value=bool(ap.get("is_online")), key=f"{edit_key}_online")
        rem_idx = REMINDER_OPTIONS.index(ap["reminder"]) if ap.get("reminder") in REMINDER_OPTIONS else 5
        e_reminder = st.selectbox("🔔 Promemoria", options=REMINDER_OPTIONS, index=rem_idx, key=f"{edit_key}_rem")
        if not e_online:
            e_location = st.text_input("📍 Luogo", value="" if ap.get("location") == "Meeting Online" else str(ap.get("location", "")), key=f"{edit_key}_loc")
            e_meeting_link = ""
        else:
            e_location = "Meeting Online"
            link_opts = ["— Mantieni —"] + [f"{x['label']} ({x['url']})" for x in meeting_links]
            sel_l = st.selectbox("🔗 Link salvati", options=link_opts, key=f"{edit_key}_ls")
            curr_url = str(ap.get("meeting_link") or "")
            if sel_l != "— Mantieni —":
                curr_url = meeting_links[link_opts.index(sel_l) - 1]["url"]
            e_meeting_link = st.text_input("🔗 URL chiamata *", value=curr_url, key=f"{edit_key}_url")
        e_assigned = st.multiselect("👥 Assegnato a *", options=member_names, default=[m for m in ap.get("assigned_to", []) if m in member_names] or member_names, key=f"{edit_key}_asg")
        e_notes = st.text_area("📝 Note", value=str(ap.get("notes", "")), key=f"{edit_key}_notes")
        e_completed = st.checkbox("✅ Completata", value=bool(ap.get("completed")), key=f"{edit_key}_comp")
        b1, b2 = st.columns(2)
        if b1.button("💾 Salva Modifiche", key=f"{edit_key}_save", use_container_width=True):
            lat = lon = None
            if not e_online and e_location.strip() and e_location.strip() != "Luogo non specificato":
                lat, lon = geocode_address(e_location.strip())
            ap.update(
                {
                    "title": e_title.strip(),
                    "category": e_category,
                    "date": str(e_date),
                    "start_time": e_start.strftime("%H:%M"),
                    "end_time": e_end.strftime("%H:%M"),
                    "is_online": e_online,
                    "location": "Meeting Online" if e_online else (e_location.strip() or "Luogo non specificato"),
                    "meeting_link": e_meeting_link.strip() if e_online else "",
                    "lat": lat,
                    "lon": lon,
                    "reminder": e_reminder,
                    "assigned_to": e_assigned,
                    "notes": e_notes.strip(),
                    "completed": e_completed,
                }
            )
            save_db(db_ref)
            st.session_state.editing_appointment_key = None
            st.rerun()
        if b2.button("❌ Annulla", key=f"{edit_key}_cancel", use_container_width=True):
            st.session_state.editing_appointment_key = None
            st.rerun()


def render_appointment_card(ap: dict, family_obj: dict, db_ref: dict, key_prefix: str = ""):
    st_cfg = get_family_ui_style(family_obj)
    is_completed = bool(ap.get("completed"))
    cat_info = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": st_cfg["primary_color"], "badge": "M"})
    accent = "#6b7280" if is_completed else cat_info["color"]
    badge_char = "✓" if is_completed else cat_info["badge"]
    try:
        date_it = datetime.strptime(ap["date"], "%Y-%m-%d").strftime("%d/%m/%Y")
    except Exception:
        date_it = ap.get("date", "")
    loc_html = (
        f'🌐 <strong>Meeting Online</strong>{render_meeting_link_html(ap.get("meeting_link", ""), is_completed, st_cfg["secondary_color"])}'
        if ap.get("is_online")
        else f'📍 <strong>{html.escape(str(ap.get("location", "")))}</strong>'
    )
    st.markdown(
        f"""
        <div class="mission-card" style="border-left-color:{accent}; opacity:{'0.72' if is_completed else '1.0'};">
            <div class="mission-header">
                <div class="mission-title">[{badge_char}] {html.escape(str(ap['title']))}</div>
                <span class="mission-badge" style="background:{accent}22;color:{accent};border:1px solid {accent};">{html.escape(str(ap.get('category','Missione')))}</span>
            </div>
            <div style="font-size:0.92rem;margin-bottom:6px;">📅 <b>{date_it}</b> | ⏰ <b>{html.escape(str(ap['start_time']))}-{html.escape(str(ap['end_time']))}</b> | {loc_html}</div>
            <div><span class="hud-pill">🔔 {html.escape(str(ap['reminder']))}</span><span class="hud-pill">👥 {html.escape(', '.join(ap.get('assigned_to', [])))}</span></div>
            <div style="margin-top:8px;color:#c8bee6;font-size:0.88rem;">📝 <em>{html.escape(str(ap.get('notes') or 'Nessuna nota.'))}</em></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    active_edit_key = f"{key_prefix}_{ap['id']}"
    b1, b2, b3, b4, _ = st.columns([1.2, 1.0, 1.35, 1.0, 1.45])
    if b1.button("↩️ Riapri" if is_completed else "✅ Completa", key=f"{key_prefix}_toggle_{ap['id']}"):
        ap["completed"] = not is_completed
        save_db(db_ref)
        st.rerun()
    if b2.button("✏️ Modifica", key=f"{key_prefix}_edit_{ap['id']}"):
        st.session_state.editing_appointment_key = None if st.session_state.editing_appointment_key == active_edit_key else active_edit_key
        st.rerun()
    if b3.button("🔔 Pushover", key=f"{key_prefix}_push_{ap['id']}"):
        for m_name, ok, detail in notify_appointment_pushover(ap, family_obj, is_auto_reminder=False):
            (st.success if ok else st.warning)(f"{m_name}: {detail}")
        save_db(db_ref)
    if b4.button("🗑️ Elimina", key=f"{key_prefix}_del_{ap['id']}"):
        family_obj["appointments"] = [item for item in family_obj["appointments"] if item["id"] != ap["id"]]
        save_db(db_ref)
        st.rerun()
    if st.session_state.editing_appointment_key == active_edit_key:
        render_edit_appointment_panel(ap, family_obj, db_ref, edit_key=active_edit_key)


# =============================================================================
# 1. HOME / LANDING PAGE
# =============================================================================
if not st.session_state.authenticated_family:
    st.markdown(
        """
        <div class="vice-hero" style="max-width:760px;margin:24px auto 20px auto;text-align:center;">
            <div style="color:#00f0ff;font-weight:800;letter-spacing:2px;font-size:0.82rem;">VICE CITY FAMILY NETWORK // HUD v6.7</div>
            <h1 class="vice-hero-title">VICE FAMILY // AGENDA &amp; MISSIONI</h1>
            <p class="vice-hero-sub">Seleziona la famiglia, accedi e gestisci missioni, calendario, mappa, Planning Studio e notifiche Pushover.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    _, center_col, _ = st.columns([1, 1.4, 1])
    with center_col:
        family_names = list(families_dict.keys())
        selected_family = st.selectbox("🏠 Seleziona la Famiglia", options=family_names, index=0)
        fam_candidate = families_dict[selected_family]
        member_names_home = [m["name"] for m in fam_candidate.get("members", [])]
        selected_viewer = st.selectbox("👤 Chi sta accedendo?", options=["Tutti"] + member_names_home, index=0)
        password_input = st.text_input("🔐 Password Famiglia o Utente", type="password")
        if st.button("🌴 ENTRA NEL QUARTIER GENERALE", use_container_width=True):
            fam_ok = verify_password(password_input, fam_candidate.get("password", ""))
            member_obj = next((m for m in fam_candidate.get("members", []) if m["name"] == selected_viewer), None)
            member_ok = verify_password(password_input, member_obj.get("password_hash", "")) if member_obj else False
            if fam_ok or (selected_viewer != "Tutti" and member_ok):
                st.session_state.authenticated_family = selected_family
                st.session_state.active_user = selected_viewer
                st.rerun()
            else:
                st.error("Password non corretta.")
    st.stop()


# =============================================================================
# AREA OPERATIVA POST-ACCESSO
# =============================================================================
current_family_name = st.session_state.authenticated_family
if current_family_name not in families_dict:
    st.session_state.authenticated_family = None
    st.rerun()

family_obj = families_dict[current_family_name]
ensure_study_defaults(family_obj)
family_tz_label = format_family_tz_label(family_obj)
family_ui_style = get_family_ui_style(family_obj)
members = family_obj.get("members", [])
member_names = [m["name"] for m in members]
appointments = family_obj.get("appointments", [])
meeting_links = family_obj.get("meeting_links", [])

with st.sidebar:
    st.markdown(f"**{html.escape(current_family_name)}**")
    viewer_choices = ["Tutti"] + member_names
    selected_sidebar_viewer = st.selectbox("👤 Visualizza per utente", options=viewer_choices, index=viewer_choices.index(st.session_state.active_user) if st.session_state.active_user in viewer_choices else 0)
    if selected_sidebar_viewer != st.session_state.active_user:
        st.session_state.active_user = selected_sidebar_viewer
        st.rerun()

    nav_page = st.radio(
        "📡 Modalità HUD",
        options=[
            "📅 Calendario Mensile",
            "🗺️ Mappa Missioni & Lista",
            "➕ Nuova Missione / Appuntamento",
            "📚 Planning Studio",
            "⚙️ Impostazioni Famiglia & Password",
        ],
    )
    if st.button("🚪 Cambia Famiglia / Esci", use_container_width=True):
        st.session_state.authenticated_family = None
        st.rerun()

st.markdown(
    f"""
    <div class="vice-hero">
        <div style="display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px;">
            <div>
                <div style="color:{family_ui_style['secondary_color']};font-weight:800;font-size:0.8rem;letter-spacing:2px;">VICE FAMILY HUD // {html.escape(current_family_name.upper())}</div>
                <h1 class="vice-hero-title">VICE FAMILY // AGENDA &amp; MISSIONI</h1>
            </div>
            <div>
                <span class="hud-pill">🕒 {html.escape(family_tz_label)}</span>
                <span class="hud-pill">👤 {html.escape(st.session_state.active_user)}</span>
                <span class="hud-pill">📌 {len(appointments)}</span>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

active_reminders = get_active_reminders(appointments, st.session_state.active_user, family_obj)
if active_reminders:
    auto_notify_active_reminders(active_reminders, family_obj, db)
    for ap, start_dt in active_reminders:
        st.markdown(f'<div class="reminder-alert">🔔 <b>{html.escape(ap["title"])}</b> — {start_dt.strftime("%d/%m/%Y")} {html.escape(ap["start_time"])}</div>', unsafe_allow_html=True)

filtered_appointments = sorted(
    [ap for ap in appointments if st.session_state.active_user == "Tutti" or st.session_state.active_user in ap.get("assigned_to", [])],
    key=lambda x: (x.get("date", ""), x.get("start_time", "")),
)


if nav_page == "📅 Calendario Mensile":
    cal_events = []
    for ap in filtered_appointments:
        cat_info = CATEGORY_STYLES.get(ap.get("category", "Famiglia"), {"color": family_ui_style["primary_color"], "badge": "M"})
        cal_events.append(
            {
                "id": ap["id"],
                "title": f"[{cat_info['badge']}] {ap['start_time']} {ap['title']}",
                "start": f"{ap['date']}T{ap['start_time']}:00",
                "end": f"{ap['date']}T{ap['end_time']}:00",
                "backgroundColor": "#525266" if ap.get("completed") else cat_info["color"],
            }
        )
    cal_state = calendar(events=cal_events, options={"locale": "it", "initialView": "dayGridMonth", "firstDay": 1}, key="vice_monthly_calendar")
    if isinstance(cal_state, dict) and cal_state.get("dateClick"):
        raw = cal_state["dateClick"].get("date", "")
        if raw:
            st.session_state.selected_calendar_date = raw[:10]
    day_items = [ap for ap in filtered_appointments if ap.get("date") == st.session_state.selected_calendar_date]
    st.subheader(f"📌 {st.session_state.selected_calendar_date}")
    for ap in day_items:
        render_appointment_card(ap, family_obj, db, key_prefix="cal")


elif nav_page == "🗺️ Mappa Missioni & Lista":
    show_completed = st.checkbox("Mostra anche le missioni completate", value=True)
    visible_appointments = [ap for ap in filtered_appointments if show_completed or not ap.get("completed")]
    online_active = [ap for ap in visible_appointments if ap.get("is_online") and not ap.get("completed")]
    geo_items = [ap for ap in visible_appointments if not ap.get("is_online") and ap.get("lat") is not None and ap.get("lon") is not None]

    avg_lat = sum(float(a["lat"]) for a in geo_items) / len(geo_items) if geo_items else 45.5398
    avg_lon = sum(float(a["lon"]) for a in geo_items) / len(geo_items) if geo_items else 10.2191
    gta_map = folium.Map(location=[avg_lat, avg_lon], zoom_start=12 if geo_items else 7, tiles="OpenStreetMap")
    for ap in geo_items:
        folium.Marker([float(ap["lat"]), float(ap["lon"])], popup=ap["title"], tooltip=ap["title"]).add_to(gta_map)

    c_map, c_neu = st.columns([1.45, 1.0])
    with c_map:
        components.html(gta_map.get_root().render(), height=450, scrolling=False)
    with c_neu:
        render_neural_map_box(online_active, members, family_ui_style, height=450)

    if visible_appointments:
        e1, e2, _ = st.columns([1.4, 1.4, 3.2])
        e1.download_button("📊 Export Excel", data=build_events_excel_bytes(visible_appointments, current_family_name), file_name="eventi.xlsx")
        e2.download_button("📄 Export PDF", data=build_events_pdf_bytes(visible_appointments, current_family_name, st.session_state.active_user), file_name="eventi.pdf")
        for ap in visible_appointments:
            render_appointment_card(ap, family_obj, db, key_prefix="list")


elif nav_page == "➕ Nuova Missione / Appuntamento":
    tab_s, tab_c = st.tabs(["➕ Singolo", "📥 CSV"])
    with tab_s:
        title = st.text_input("🎯 Titolo *")
        category = st.selectbox("🏷️ Categoria", options=list(CATEGORY_STYLES.keys()))
        ap_date = st.date_input("📅 Data", value=date.today(), format="DD/MM/YYYY")
        start_t = st.time_input("⏰ Inizio", value=time(17, 0))
        end_t = st.time_input("🏁 Fine", value=time(18, 0))
        is_online = st.checkbox("🌐 Meeting online", value=False)
        location = "Meeting Online" if is_online else st.text_input("📍 Luogo", placeholder="Es. Via Roma 10, Brescia")
        meeting_link = st.text_input("🔗 Link Call") if is_online else ""
        reminder = st.selectbox("🔔 Promemoria", options=REMINDER_OPTIONS, index=5)
        assigned_to = st.multiselect("👥 Assegnato a *", options=member_names, default=member_names)
        notes = st.text_area("📝 Note")
        if st.button("🚀 SALVA MISSIONE", use_container_width=True):
            if title.strip() and assigned_to:
                lat = lon = None
                if not is_online and location.strip():
                    lat, lon = geocode_address(location.strip())
                appointments.append(
                    {
                        "id": f"MIS-{uuid.uuid4().hex[:6].upper()}",
                        "title": title.strip(),
                        "category": category,
                        "date": str(ap_date),
                        "start_time": start_t.strftime("%H:%M"),
                        "end_time": end_t.strftime("%H:%M"),
                        "location": location.strip() or "Luogo non specificato",
                        "lat": lat,
                        "lon": lon,
                        "is_online": is_online,
                        "meeting_link": meeting_link.strip(),
                        "reminder": reminder,
                        "assigned_to": assigned_to,
                        "notes": notes.strip(),
                        "completed": False,
                        "push_last_sent": "",
                        "reminder_push_sent": {},
                    }
                )
                save_db(db)
                st.success("Missione salvata!")
    with tab_c:
        st.download_button("⬇️ Template CSV", data=generate_csv_template_bytes(member_names), file_name="template_eventi.csv")
        up = st.file_uploader("CSV Eventi", type=["csv"])
        if up and st.button("Importa"):
            n, errs = import_events_from_csv(up, family_obj, member_names, auto_geocode=True)
            if n:
                save_db(db)
                st.success(f"Importati {n} eventi.")
            for e in errs:
                st.warning(e)


elif nav_page == "📚 Planning Studio":
    st.subheader(f"📚 Planning Studio — {current_family_name}")
    subjects_list = family_obj["study_subjects"]
    weights_map = family_obj["subject_weights"]
    assessments_list = family_obj["study_assessments"]
    study_plans_list = family_obj["study_plans"]
    total_w = sum(int(weights_map.get(s, 0)) for s in subjects_list)
    st.caption(f"Materie: {len(subjects_list)} · Somma pesi Admin: **{total_w}%**")

    st1, st2, st3 = st.tabs(["📝 Verifiche & Interrogazioni", "🤖 Genera Piano con Gemini AI", "📄 Storico & PDF"])
    with st1:
        child_choices = member_names or ["Studente"]
        c1, c2, c3, c4 = st.columns(4)
        as_child = c1.selectbox("Studente", options=child_choices, index=len(child_choices) - 1)
        as_subj = c2.selectbox("Materia", options=subjects_list)
        as_type = c3.selectbox("Tipo", options=["Verifica", "Interrogazione", "Compito / Lab"])
        as_date = c4.date_input("Data", value=date.today() + timedelta(days=5), format="DD/MM/YYYY")
        as_topic = st.text_input("Argomenti")
        as_notes = st.text_input("Note")
        if st.button("💾 Salva Prova", use_container_width=True):
            assessments_list.append({"id": f"VER-{uuid.uuid4().hex[:6].upper()}", "child_name": as_child, "subject": as_subj, "type": as_type, "date": str(as_date), "topic": as_topic.strip(), "notes": as_notes.strip()})
            save_db(db)
            st.rerun()
        st.download_button("⬇️ Template CSV Verifiche", data=generate_study_csv_template_bytes(member_names, subjects_list), file_name="template_verifiche.csv")
        up_s = st.file_uploader("CSV Verifiche", type=["csv"], key="up_study_csv")
        if up_s and st.button("📥 Importa Verifiche"):
            n, errs = import_assessments_from_csv(up_s, family_obj)
            if n:
                save_db(db)
                st.success(f"Importate {n} prove.")
                st.rerun()
        if assessments_list:
            st.dataframe(pd.DataFrame(assessments_list), use_container_width=True, hide_index=True)

    with st2:
        g1, g2, g3, g4 = st.columns(4)
        plan_child = g1.selectbox("Destinatario", options=["Tutti"] + child_choices)
        plan_from = g2.date_input("Dal", value=date.today(), format="DD/MM/YYYY")
        plan_to = g3.date_input("Al", value=date.today() + timedelta(days=14), format="DD/MM/YYYY")
        plan_hours = g4.number_input("Ore/giorno", min_value=0.5, max_value=10.0, value=2.5, step=0.5)
        curr_m = _normalize_gemini_model_name(family_obj.get("study_config", {}).get("model", GEMINI_MODELS[0]))
        plan_model = st.selectbox("Modello Gemini", options=GEMINI_MODELS, index=GEMINI_MODELS.index(curr_m) if curr_m in GEMINI_MODELS else 0)
        plan_extra = st.text_area("Istruzioni extra")
        scoped = [a for a in assessments_list if (plan_child == "Tutti" or a.get("child_name") == plan_child) and str(plan_from) <= str(a.get("date", "")) <= str(plan_to)]
        if st.button("✨ Genera e Salva Piano", use_container_width=True):
            ok, res = call_gemini_study_plan(get_resolved_gemini_api_key(family_obj), plan_model, current_family_name, plan_child, plan_from, plan_to, float(plan_hours), subjects_list, weights_map, scoped, plan_extra)
            if not ok:
                st.error(res)
            else:
                study_plans_list.insert(0, {"id": f"PLN-{uuid.uuid4().hex[:6].upper()}", "created_at": family_now(family_obj).strftime("%d/%m/%Y %H:%M"), "child_name": plan_child, "date_from": plan_from.strftime("%d/%m/%Y"), "date_to": plan_to.strftime("%d/%m/%Y"), "weights_snapshot": dict(weights_map), "markdown_plan": res})
                save_db(db)
                st.success("Piano salvato!")
                st.markdown(res)

    with st3:
        if not study_plans_list:
            st.info("Nessun piano salvato.")
        else:
            idx = st.selectbox("Piano", options=list(range(len(study_plans_list))), format_func=lambda i: f"{study_plans_list[i]['created_at']} — {study_plans_list[i]['child_name']}")
            chosen = study_plans_list[idx]
            st.download_button("📄 Esporta PDF", data=build_study_plan_pdf_bytes(chosen, current_family_name), file_name=f"piano_{chosen['id']}.pdf", mime="application/pdf")
            st.markdown(chosen["markdown_plan"])


elif nav_page == "⚙️ Impostazioni Famiglia & Password":
    tab_study, tab_po, tab_gh = st.tabs(["📚 Materie & % Studio", "🔔 Pushover", "☁️ GitHub"])
    with tab_study:
        new_subj_raw = st.text_area("Aggiungi materie (separate da virgola o a capo)")
        c_a, c_b = st.columns(2)
        if c_a.button("➕ Aggiungi Materie", use_container_width=True):
            existing = {s.lower() for s in family_obj["study_subjects"]}
            for tok in [t.strip() for t in re.split(r"[,\n;]+", new_subj_raw) if t.strip()]:
                if tok.lower() not in existing:
                    family_obj["study_subjects"].append(tok)
                    family_obj["subject_weights"].setdefault(tok, 0)
            save_db(db)
            st.rerun()
        if c_b.button("↩️ Ripristina Default", use_container_width=True):
            family_obj["study_subjects"] = list(DEFAULT_STUDY_SUBJECTS)
            family_obj["subject_weights"] = _build_default_weights(DEFAULT_STUDY_SUBJECTS)
            save_db(db)
            st.rerun()

        edited_w = {}
        for subj in family_obj["study_subjects"]:
            edited_w[subj] = st.number_input(f"{subj} (%)", min_value=0, max_value=100, value=int(family_obj["subject_weights"].get(subj, 0)), step=5, key=f"w_{subj}")
        if st.button("💾 Salva % Impegno"):
            family_obj["subject_weights"] = edited_w
            save_db(db)
            st.success("Percentuali salvate.")

        gem_key_val = get_resolved_gemini_api_key(family_obj)
        gem_in = st.text_input("Gemini API Key", value=gem_key_val, type="password")
        curr_m = _normalize_gemini_model_name(family_obj.get("study_config", {}).get("model", GEMINI_MODELS[0]))
        gem_m = st.selectbox("Modello predefinito", options=GEMINI_MODELS, index=GEMINI_MODELS.index(curr_m) if curr_m in GEMINI_MODELS else 0)
        if st.button("💾 Salva Config Gemini"):
            family_obj["study_config"] = {"api_key": gem_in.strip(), "model": gem_m}
            save_db(db)
            st.success("Salvato.")

    with tab_po:
        po_cfg = family_obj.get("pushover_config", {})
        tok, usr = get_resolved_pushover_credentials(po_cfg)
        po_t = st.text_input("Pushover API Token", value=tok, type="password")
        po_u = st.text_input("Pushover User Key", value=usr)
        if st.button("💾 Salva Pushover"):
            family_obj["pushover_config"] = {"api_token": po_t.strip(), "default_user_key": po_u.strip(), "priority": int(po_cfg.get("priority", 0))}
            save_db(db)
            st.success("Salvato.")

    with tab_gh:
        gh_cfg = db.setdefault("github_sync", default_github_config())
        gh_en = st.checkbox("Abilita Sync GitHub", value=bool(gh_cfg.get("enabled", False)))
        gh_tok = st.text_input("GitHub Token", value=get_resolved_github_token(gh_cfg), type="password")
        gh_own = st.text_input("Owner", value=gh_cfg.get("owner", ""))
        gh_rep = st.text_input("Repo", value=gh_cfg.get("repo", ""))
        if st.button("☁️ Salva e Sincronizza"):
            gh_cfg.update({"enabled": gh_en, "token": gh_tok.strip(), "owner": gh_own.strip(), "repo": gh_rep.strip()})
            save_db(db)
            ok, msg = push_json_to_github(gh_cfg, mode="manuale")
            record_github_sync_result("manuale", ok, msg)
            (st.success if ok else st.error)(msg)
