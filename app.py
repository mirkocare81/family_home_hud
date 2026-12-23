import base64
import csv
import hashlib
import html
import io
import json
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

LINKS_CSV_TEMPLATE_COLUMNS = [
    "label",
    "url",
]

STUDY_CSV_TEMPLATE_COLUMNS = [
    "child_name",
    "subject",
    "type",
    "date",
    "topic",
    "notes",
]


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

    # Formato attuale: pbkdf2_sha256$<salt>$<digest_hex>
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

    # Formato legacy in family_database.json: sha256$<salt>$<digest_hex>
    if stored_value.startswith("sha256$"):
        parts = stored_value.split("$", 2)
        if len(parts) != 3:
            return False
        _, salt, expected_hex = parts
        digest_hex = hashlib.sha256(
            f"{salt}{plain_password}".encode("utf-8")
        ).hexdigest()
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
    if offset != 0:
        return f"{tz_name} ({offset:+d}h)"
    return tz_name


def family_now(family_obj: dict | None) -> datetime:
    tz_name = get_family_timezone_name(family_obj)
    offset = get_family_tz_offset_hours(family_obj)
    dt = datetime.now(ZoneInfo(tz_name)).replace(tzinfo=None)
    if offset != 0:
        dt = dt + timedelta(hours=offset)
    return dt


def _hex_to_rgba(hex_color: str, alpha: float) -> str:
    h = str(hex_color or "#ff2a85").strip().lstrip("#")
    if len(h) == 3:
        h = "".join(c * 2 for c in h)
    if len(h) != 6:
        return f"rgba(255, 42, 133, {alpha})"
    try:
        r = int(h[0:2], 16)
        g = int(h[2:4], 16)
        b = int(h[4:6], 16)
        return f"rgba({r}, {g}, {b}, {alpha})"
    except ValueError:
        return f"rgba(255, 42, 133, {alpha})"


def get_family_ui_style(family_obj: dict | None) -> dict:
    raw = family_obj.get("ui_style") if isinstance(family_obj, dict) else {}
    if not isinstance(raw, dict):
        raw = {}
    glow_val = raw.get("glow_intensity", DEFAULT_UI_STYLE["glow_intensity"])
    try:
        glow_float = max(0.0, min(2.5, float(glow_val)))
    except Exception:
        glow_float = DEFAULT_UI_STYLE["glow_intensity"]
    rad_val = raw.get("card_radius", DEFAULT_UI_STYLE["card_radius"])
    try:
        rad_int = max(2, min(28, int(rad_val)))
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
# PLANNING STUDIO: MATERIE, PESI %, GEMINI AI (FIX 404) & EXPORT PDF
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
# PUSHOVER & GITHUB SYNC (SENZA SALVATAGGIO TOKEN IN CHIARO NEL JSON)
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
        "User-Agent": "ViceFamilyHUD/6.5",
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

    t = threading.Thread(target=_worker_loop, name="GitHubAutoSyncWorker", daemon=True)
    t.start()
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
        {
            "name": "Mirko",
            "role": "Admin",
            "color": "#ff2a85",
            "icon": "M",
            "pushover_user_key": "",
            "email": "",
            "password_hash": hash_password("mirko2026"),
        },
        {
            "name": "Elena",
            "role": "Membro",
            "color": "#00f0ff",
            "icon": "E",
            "pushover_user_key": "",
            "email": "",
            "password_hash": hash_password("elena2026"),
        },
        {
            "name": "Leo",
            "role": "Membro",
            "color": "#ff9e00",
            "icon": "L",
            "pushover_user_key": "",
            "email": "",
            "password_hash": hash_password("leo2026"),
        },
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
        "pushover_config": {
            "api_token": "",
            "default_user_key": "",
            "priority": 0,
        },
        "study_config": {
            "api_key": "",
            "model": GEMINI_MODELS[0],
        },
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
                timezone_name="Europe/Rome",
                recovery_email="",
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
# GEOCODIFICA INDIRIZZI (NOMINATIM OPENSTREETMAP)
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
        req = urllib.request.Request(
            url,
            headers={"User-Agent": "ViceFamilyAgendaHUD/6.5 (family-planner@example.local)"},
        )
        try:
            with urllib.request.urlopen(req, timeout=8) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                if data:
                    return float(data[0]["lat"]), float(data[0]["lon"])
        except Exception:
            continue
    return None, None


# =============================================================================
# HELPER IMPORTAZIONE CSV (EVENTI & LINK MEETING) & EXPORT EXCEL / PDF
# =============================================================================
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
        },
        {
            "title": "Call Coordinamento Famiglia",
            "category": "Famiglia",
            "date": sample_date,
            "start_time": "20:00",
            "end_time": "20:45",
            "location": "Meeting Online",
            "is_online": "SI",
            "meeting_link": "https://meet.google.com/new",
            "reminder": "15 minuti prima",
            "assigned_to": ";".join(member_names) if member_names else sample_members,
            "notes": "Pianificazione weekend",
            "completed": "NO",
            "lat": "",
            "lon": "",
        },
    ]
    out = io.StringIO()
    writer = csv.DictWriter(out, fieldnames=CSV_TEMPLATE_COLUMNS)
    writer.writeheader()
    writer.writerows(rows)
    return out.getvalue().encode("utf-8-sig")


def _parse_bool_flag(val: object) -> bool:
    s = str(val or "").strip().lower()
    return s in ("1", "true", "yes", "si", "sì", "y", "on")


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


def import_events_from_csv(
    uploaded_file,
    family_obj: dict,
    member_names: list[str],
    auto_geocode: bool = False,
) -> tuple[int, list[str]]:
    errors: list[str] = []
    imported_count = 0

    try:
        raw_bytes = uploaded_file.getvalue()
        text_data = raw_bytes.decode("utf-8-sig", errors="replace")
    except Exception as e:
        return 0, [f"Impossibile leggere il file CSV: {e}"]

    sample_lines = "\n".join(text_data.splitlines()[:5])
    try:
        dialect = csv.Sniffer().sniff(sample_lines, delimiters=",;\t")
    except Exception:
        dialect = csv.excel

    reader = csv.DictReader(io.StringIO(text_data), dialect=dialect)
    if not reader.fieldnames:
        return 0, ["Il file CSV non contiene intestazioni di colonna valide."]

    normalized_map = {str(h).strip().lower(): h for h in reader.fieldnames if h}
    if "title" not in normalized_map:
        return 0, ["Colonna obbligatoria 'title' mancante nel CSV."]

    member_lookup = {m.lower(): m for m in member_names}
    category_lookup = {c.lower(): c for c in CATEGORY_STYLES.keys()}

    for idx, row in enumerate(reader, start=2):
        def get_col(col_name: str) -> str:
            orig_key = normalized_map.get(col_name.lower())
            if orig_key is None:
                return ""
            return str(row.get(orig_key) or "").strip()

        title_val = get_col("title")
        if not title_val:
            continue

        parsed_date = _parse_csv_date(get_col("date"))
        if not parsed_date:
            errors.append(f"Riga {idx} ('{title_val}'): data non valida o mancante.")
            continue

        start_str = _parse_csv_time(get_col("start_time"), "09:00")
        end_str = _parse_csv_time(get_col("end_time"), "10:00")

        cat_raw = get_col("category").lower()
        cat_val = category_lookup.get(cat_raw, "Famiglia")

        is_online_val = _parse_bool_flag(get_col("is_online"))
        meeting_link_val = get_col("meeting_link")
        loc_raw = get_col("location")
        if is_online_val:
            loc_val = "Meeting Online"
            if not meeting_link_val:
                errors.append(f"Riga {idx} ('{title_val}'): meeting online senza 'meeting_link' (importato comunque).")
        else:
            loc_val = loc_raw or "Luogo non specificato"
            meeting_link_val = ""

        rem_raw = get_col("reminder")
        rem_val = rem_raw if rem_raw in REMINDER_OPTIONS else "1 ora prima"

        assigned_raw = get_col("assigned_to")
        if assigned_raw:
            tokens = [t.strip() for t in assigned_raw.replace(",", ";").split(";") if t.strip()]
            matched_members = [member_lookup[t.lower()] for t in tokens if t.lower() in member_lookup]
            assigned_final = matched_members if matched_members else (list(member_names) if member_names else tokens)
        else:
            assigned_final = list(member_names)

        if not assigned_final:
            errors.append(f"Riga {idx} ('{title_val}'): nessun membro assegnato valido.")
            continue

        lat_val: float | None = None
        lon_val: float | None = None
        lat_raw = get_col("lat").replace(",", ".")
        lon_raw = get_col("lon").replace(",", ".")
        if lat_raw and lon_raw:
            try:
                lat_val = float(lat_raw)
                lon_val = float(lon_raw)
            except ValueError:
                lat_val, lon_val = None, None

        if not is_online_val and (lat_val is None or lon_val is None) and auto_geocode and loc_val != "Luogo non specificato":
            g_lat, g_lon = geocode_address(loc_val)
            if g_lat is not None and g_lon is not None:
                lat_val, lon_val = g_lat, g_lon

        new_item = {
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
            "meeting_link": meeting_link_val,
            "reminder": rem_val,
            "assigned_to": assigned_final,
            "notes": get_col("notes"),
            "completed": _parse_bool_flag(get_col("completed")),
            "push_last_sent": "",
            "reminder_push_sent": {},
        }
        family_obj.setdefault("appointments", []).append(new_item)
        imported_count += 1

    return imported_count, errors


def generate_meeting_links_csv_template_bytes() -> bytes:
    rows = [
        {"label": "Google Meet Pediatra", "url": "https://meet.google.com/new"},
        {"label": "Zoom Riunione Famiglia", "url": "https://zoom.us/j/1234567890"},
    ]
    out = io.StringIO()
    writer = csv.DictWriter(out, fieldnames=LINKS_CSV_TEMPLATE_COLUMNS)
    writer.writeheader()
    writer.writerows(rows)
    return out.getvalue().encode("utf-8-sig")


def import_meeting_links_from_csv(uploaded_file, family_obj: dict) -> tuple[int, list[str]]:
    errors: list[str] = []
    added = 0
    try:
        text_data = uploaded_file.getvalue().decode("utf-8-sig", errors="replace")
    except Exception as e:
        return 0, [f"Errore lettura CSV link: {e}"]

    sample_lines = "\n".join(text_data.splitlines()[:5])
    try:
        dialect = csv.Sniffer().sniff(sample_lines, delimiters=",;\t")
    except Exception:
        dialect = csv.excel

    reader = csv.DictReader(io.StringIO(text_data), dialect=dialect)
    if not reader.fieldnames:
        return 0, ["CSV link privo di intestazioni."]

    norm_cols = {str(h).strip().lower(): h for h in reader.fieldnames if h}
    if "url" not in norm_cols and "link" not in norm_cols:
        return 0, ["Colonna 'url' (o 'link') mancante nel CSV."]

    url_col = norm_cols.get("url") or norm_cols.get("link")
    lbl_col = norm_cols.get("label") or norm_cols.get("nome") or norm_cols.get("titolo")

    existing_links = family_obj.setdefault("meeting_links", [])
    existing_urls = {str(x.get("url") or "").strip() for x in existing_links}

    for idx, row in enumerate(reader, start=2):
        u = str(row.get(url_col) or "").strip() if url_col else ""
        if not u:
            continue
        if not (u.startswith("http://") or u.startswith("https://")):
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
            headers = list(df_exp.columns)
            ws.append(headers)
            header_fill = PatternFill(start_color="1B0D36", end_color="1B0D36", fill_type="solid")
            header_font = Font(color="FFFFFF", bold=True)
            for cell in ws[3]:
                cell.fill = header_fill
                cell.font = header_font
            for r_vals in df_exp.itertuples(index=False):
                ws.append(list(r_vals))
            for col_cells in ws.columns:
                col_letter = col_cells[2].column_letter if len(col_cells) > 2 else "A"
                max_len = max(len(str(c.value or "")) for c in col_cells[2:]) if len(col_cells) > 2 else 12
                ws.column_dimensions[col_letter].width = min(max(max_len + 4, 12), 45)
        wb.save(out)
        return out.getvalue()

    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        df_exp.to_excel(writer, sheet_name="Eventi", index=False)
    return out.getvalue()


def build_events_pdf_bytes(appointments_list: list[dict], family_name: str, active_user: str) -> bytes:
    buf = io.BytesIO()
    if not REPORTLAB_AVAILABLE:
        lines = [f"Registro Eventi - {family_name} (Filtro: {active_user})", "=" * 60]
        for ap in appointments_list:
            luogo_o_link = ap.get("meeting_link") if ap.get("is_online") else ap.get("location", "")
            lines.append(
                f"{ap.get('date')} {ap.get('start_time')}-{ap.get('end_time')} | {ap.get('title')} | "
                f"{ap.get('category')} | {luogo_o_link} | {', '.join(ap.get('assigned_to', []))}"
            )
        return ("\n".join(lines)).encode("utf-8")

    doc = SimpleDocTemplate(buf, pagesize=landscape(A4), leftMargin=24, rightMargin=24, topMargin=24, bottomMargin=24)
    styles = getSampleStyleSheet()
    story = [
        Paragraph(f"<b>Vice Family HUD — Registro Eventi ({html.escape(family_name)})</b>", styles["Title"]),
        Paragraph(
            f"Utente filtro: {html.escape(active_user)} &nbsp;|&nbsp; Generato il: {datetime.now().strftime('%d/%m/%Y %H:%M')}",
            styles["Normal"],
        ),
        Spacer(1, 12),
    ]

    table_data = [["Data", "Orario", "Titolo", "Categoria", "Luogo / Link", "Assegnato a", "Stato"]]
    for ap in appointments_list:
        try:
            d_it = datetime.strptime(ap.get("date", ""), "%Y-%m-%d").strftime("%d/%m/%Y")
        except Exception:
            d_it = ap.get("date", "")
        loc_or_link = str(ap.get("meeting_link") or "Meeting Online") if ap.get("is_online") else str(ap.get("location") or "")
        table_data.append(
            [
                d_it,
                f"{ap.get('start_time', '')}-{ap.get('end_time', '')}",
                str(ap.get("title", "")),
                str(ap.get("category", "")),
                loc_or_link[:48],
                ", ".join(ap.get("assigned_to", [])),
                "Completata" if ap.get("completed") else "Attiva",
            ]
        )

    tbl = Table(table_data, colWidths=[70, 75, 175, 80, 185, 115, 70], repeatRows=1)
    tbl.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1b0d36")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8.5),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f4f0ff")]),
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#c7b8ea")),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("PADDING", (0, 0), (-1, -1), 5),
            ]
        )
    )
    story.append(tbl)
    doc.build(story)
    return buf.getvalue()


# =============================================================================
# MAPPA NEURALE MEETING ONLINE (HTML + SVG INTERATTIVO) & LINK HELPER
# =============================================================================
def render_meeting_link_html(meeting_link: str, is_completed: bool, secondary_color: str = "#00f0ff") -> str:
    clean_url = (meeting_link or "").strip()
    if not clean_url:
        return ""
    safe_href = html.escape(clean_url, quote=True)
    safe_text = html.escape(clean_url)
    if is_completed:
        return (
            f' &nbsp;—&nbsp; <a href="{safe_href}" target="_blank" rel="noopener noreferrer" '
            f'style="color:#9ca3af; text-decoration:underline; font-weight:600;">{safe_text}</a>'
        )
    return (
        f' &nbsp;—&nbsp; <a href="{safe_href}" target="_blank" rel="noopener noreferrer" '
        f'style="color:{secondary_color}; text-decoration:underline; font-weight:700;">{safe_text}</a>'
    )


def render_neural_map_box(online_items: list[dict], members_list: list[dict], ui_style: dict, height: int = 450) -> None:
    member_color_map = {m.get("name"): m.get("color", ui_style["secondary_color"]) for m in members_list}
    c_prim = ui_style["primary_color"]
    c_sec = ui_style["secondary_color"]
    c_acc = ui_style["accent_color"]
    glow = ui_style["glow_intensity"]
    rad = ui_style["card_radius"]

    if not online_items:
        empty_html = f"""
        <!DOCTYPE html>
        <html>
        <head>
        <style>
            html, body {{
                margin: 0; padding: 0; width: 100%; height: 100%;
                background: radial-gradient(circle at 50% 35%, {_hex_to_rgba(c_prim, 0.16)}, #090414 72%);
                font-family: Arial, sans-serif; color: #e8e0ff; overflow: hidden;
                box-sizing: border-box;
            }}
            .neural-shell {{
                width: 100%; height: 100%;
                border: 2px solid {_hex_to_rgba(c_sec, 0.75)};
                border-radius: {rad}px;
                box-shadow: 0 0 {round(18 * glow)}px {_hex_to_rgba(c_sec, min(0.85, 0.28 * glow))}, inset 0 0 {round(14 * glow)}px {_hex_to_rgba(c_prim, min(0.75, 0.14 * glow))};
                padding: 16px; box-sizing: border-box;
                display: flex; flex-direction: column; justify-content: space-between;
            }}
            .tag {{
                font-size: 11px; font-weight: 800; letter-spacing: 1.6px;
                color: {c_sec}; text-transform: uppercase;
            }}
            .title {{
                font-size: 17px; font-weight: 800; color: #ffffff; margin-top: 4px;
            }}
            .empty-card {{
                background: rgba(18, 9, 38, 0.85);
                border: 1px dashed {_hex_to_rgba(c_sec, 0.45)};
                border-radius: 10px; padding: 18px; text-align: center;
                color: #b8add9; font-size: 13px; line-height: 1.5;
            }}
            .footer-note {{ font-size: 11px; color: #8f82b8; text-align: center; }}
        </style>
        </head>
        <body>
            <div class="neural-shell">
                <div>
                    <div class="tag">🧠 Mappa Neurale // Nodi Online</div>
                    <div class="title">Rete Meeting Attivi</div>
                </div>
                <div class="empty-card">
                    Nessun meeting online attivo per i filtri selezionati.<br>
                    Crea una missione spuntando <b>🌐 Meeting online</b> per visualizzarla qui.
                </div>
                <div class="footer-note">Solo meeting online non completati</div>
            </div>
        </body>
        </html>
        """
        components.html(empty_html, height=height, scrolling=False)
        return

    count = len(online_items)
    nodes_svg = []
    edges_svg = []
    cards_html = []

    cx, cy = 190, 96
    rx, ry = 132, 62

    for idx, item in enumerate(online_items[:8]):
        angle = (2 * 3.14159265 * idx / max(1, min(count, 8))) - (3.14159265 / 2)
        nx = cx + rx * (0.85 if count == 1 else __import__("math").cos(angle))
        ny = cy + (0.0 if count == 1 else ry * __import__("math").sin(angle))
        cat_col = CATEGORY_STYLES.get(item.get("category", "Famiglia"), {"color": c_prim})["color"]
        assigned_list = item.get("assigned_to", [])
        first_member_col = member_color_map.get(assigned_list[0], c_sec) if assigned_list else c_sec

        edges_svg.append(
            f'<line x1="{cx}" y1="{cy}" x2="{nx:.1f}" y2="{ny:.1f}" '
            f'stroke="{first_member_col}" stroke-width="1.8" stroke-dasharray="4,3" opacity="0.8" />'
        )
        nodes_svg.append(
            f'<g class="node-g" data-idx="{idx}" style="cursor:pointer;">'
            f'<circle cx="{nx:.1f}" cy="{ny:.1f}" r="15" fill="#14082b" stroke="{cat_col}" stroke-width="2.5" />'
            f'<circle cx="{nx:.1f}" cy="{ny:.1f}" r="5" fill="{first_member_col}" />'
            f'<text x="{nx:.1f}" y="{ny + 26:.1f}" text-anchor="middle" fill="#f3ecff" font-size="10" font-weight="700">'
            f'{html.escape(str(item.get("title", ""))[:16])}</text></g>'
        )

        safe_url = html.escape(str(item.get("meeting_link") or ""), quote=True)
        link_btn = (
            f'<a href="{safe_url}" target="_blank" rel="noopener noreferrer" '
            f'style="display:inline-block; margin-top:6px; padding:4px 9px; border-radius:6px; '
            f'background:{_hex_to_rgba(c_sec, 0.16)}; border:1px solid {c_sec}; color:{c_sec}; '
            f'font-size:11px; font-weight:700; text-decoration:none;">🔗 Apri Link Call</a>'
            if safe_url
            else '<span style="display:inline-block; margin-top:6px; font-size:11px; color:#ff9e00;">⚠️ Link non impostato</span>'
        )

        try:
            d_short = datetime.strptime(item.get("date", ""), "%Y-%m-%d").strftime("%d/%m")
        except Exception:
            d_short = item.get("date", "")

        cards_html.append(
            f'<div class="m-card" data-idx="{idx}" onclick="selectNode({idx})" '
            f'style="border-left:3px solid {cat_col}; background:rgba(20,10,42,0.92); '
            f'border-radius:8px; padding:8px 10px; margin-bottom:7px; cursor:pointer;">'
            f'<div style="display:flex; justify-content:space-between; align-items:center; gap:6px;">'
            f'<span style="font-size:12.5px; font-weight:800; color:#ffffff;">{html.escape(str(item.get("title", "")))}</span>'
            f'<span style="font-size:10.5px; color:{c_acc}; font-weight:700;">{html.escape(d_short)} {html.escape(str(item.get("start_time", "")))}</span>'
            f'</div>'
            f'<div style="font-size:11px; color:#c8bee6; margin-top:2px;">👥 {html.escape(", ".join(assigned_list) or "Nessuno")}</div>'
            f'{link_btn}'
            f'</div>'
        )

    neural_html = f"""
    <!DOCTYPE html>
    <html>
    <head>
    <style>
        html, body {{
            margin: 0; padding: 0; width: 100%; height: 100%;
            background: #090414; font-family: Arial, sans-serif; color: #f2ecff;
            overflow: hidden; box-sizing: border-box;
        }}
        .neural-wrap {{
            width: 100%; height: 100%;
            border: 2px solid {c_sec}; border-radius: {rad}px;
            box-shadow: 0 0 {round(20 * glow)}px {_hex_to_rgba(c_sec, min(0.85, 0.32 * glow))}, inset 0 0 {round(16 * glow)}px {_hex_to_rgba(c_prim, min(0.75, 0.16 * glow))};
            background: radial-gradient(circle at 50% 22%, {_hex_to_rgba(c_prim, 0.18)}, #090414 70%);
            padding: 12px; box-sizing: border-box;
            display: flex; flex-direction: column;
        }}
        .hdr {{
            display: flex; justify-content: space-between; align-items: center;
            margin-bottom: 6px;
        }}
        .hdr-title {{
            font-size: 12px; font-weight: 900; letter-spacing: 1.4px;
            color: {c_sec}; text-transform: uppercase;
        }}
        .hdr-badge {{
            font-size: 10.5px; font-weight: 700; color: #ffffff;
            background: {_hex_to_rgba(c_prim, 0.25)}; border: 1px solid {c_prim};
            padding: 2px 8px; border-radius: 999px;
        }}
        .svg-box {{
            width: 100%; height: 185px; flex-shrink: 0;
            border: 1px solid {_hex_to_rgba(c_sec, 0.28)};
            border-radius: 10px; background: rgba(11, 5, 24, 0.78);
            margin-bottom: 8px;
        }}
        .cards-scroll {{
            flex: 1; overflow-y: auto; padding-right: 3px;
        }}
        .m-card.active-node {{
            outline: 1.5px solid {c_sec};
            background: rgba(36, 17, 74, 0.96) !important;
        }}
    </style>
    </head>
    <body>
        <div class="neural-wrap">
            <div class="hdr">
                <span class="hdr-title">🧠 Mappa Neurale Meeting Online</span>
                <span class="hdr-badge">{count} {'CALL' if count == 1 else 'CALL'}</span>
            </div>
            <div class="svg-box">
                <svg viewBox="0 0 380 190" width="100%" height="100%">
                    {''.join(edges_svg)}
                    <circle cx="{cx}" cy="{cy}" r="22" fill="{_hex_to_rgba(c_prim, 0.28)}" stroke="{c_prim}" stroke-width="2.5" />
                    <text x="{cx}" y="{cy + 4}" text-anchor="middle" fill="#ffffff" font-size="10" font-weight="800">HUB</text>
                    {''.join(nodes_svg)}
                </svg>
            </div>
            <div class="cards-scroll" id="cardsList">
                {''.join(cards_html)}
            </div>
        </div>
        <script>
            function selectNode(idx) {{
                document.querySelectorAll('.m-card').forEach(function(el) {{
                    el.classList.remove('active-node');
                }});
                var target = document.querySelector('.m-card[data-idx="' + idx + '"]');
                if (target) {{
                    target.classList.add('active-node');
                    target.scrollIntoView({{ behavior: 'smooth', block: 'nearest' }});
                }}
            }}
            document.querySelectorAll('.node-g').forEach(function(g) {{
                g.addEventListener('click', function() {{
                    var idx = this.getAttribute('data-idx');
                    selectNode(idx);
                }});
            }});
            if (document.querySelector('.m-card[data-idx="0"]')) {{
                selectNode(0);
            }}
        </script>
    </body>
    </html>
    """
    components.html(neural_html, height=height, scrolling=False)


# =============================================================================
# STILE CSS DINAMICO GTA VI / VICE CITY HUD
# =============================================================================
def inject_gta_vi_css(ui_style: dict | None = None) -> None:
    cfg = get_family_ui_style(ui_style)
    c_prim = cfg["primary_color"]
    c_sec = cfg["secondary_color"]
    c_acc = cfg["accent_color"]
    glow = cfg["glow_intensity"]
    rad = cfg["card_radius"]

    hero_shadow = round(24 * glow)
    hero_inset = round(18 * glow)
    card_hover_shadow = round(18 * glow)
    btn_shadow = round(14 * glow)

    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Oswald:wght@600;700&family=Plus+Jakarta+Sans:wght@400;600;700;800&display=swap');

        .stApp {{
            background:
                radial-gradient(circle at 12% 8%, {_hex_to_rgba(c_prim, 0.24)} 0%, transparent 38%),
                radial-gradient(circle at 88% 12%, {_hex_to_rgba(c_sec, 0.20)} 0%, transparent 40%),
                radial-gradient(circle at 50% 100%, {_hex_to_rgba(c_acc, 0.14)} 0%, transparent 45%),
                linear-gradient(180deg, #090514 0%, #120826 55%, #090514 100%);
            color: #f7f4ff;
            font-family: 'Plus Jakarta Sans', sans-serif;
        }}

        h1, h2, h3, .vice-title {{
            font-family: 'Oswald', sans-serif !important;
            letter-spacing: 1px;
            text-transform: uppercase;
        }}

        .vice-hero {{
            background: linear-gradient(120deg, {_hex_to_rgba(c_prim, 0.22)} 0%, rgba(20, 10, 43, 0.92) 48%, {_hex_to_rgba(c_sec, 0.18)} 100%);
            border: 1.5px solid {_hex_to_rgba(c_sec, 0.55)};
            border-radius: {rad}px;
            padding: 20px 24px;
            margin-bottom: 18px;
            box-shadow: 0 0 {hero_shadow}px {_hex_to_rgba(c_prim, min(0.85, 0.28 * glow))}, inset 0 0 {hero_inset}px {_hex_to_rgba(c_sec, min(0.75, 0.12 * glow))};
        }}

        .vice-hero-title {{
            font-size: 2.2rem;
            font-weight: 700;
            margin: 0;
            background: linear-gradient(90deg, {c_prim} 0%, {c_acc} 50%, {c_sec} 100%);
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }}

        .vice-hero-sub {{
            color: #d8cef2;
            font-size: 0.95rem;
            margin-top: 6px;
        }}

        .mission-card {{
            background: rgba(19, 12, 38, 0.96);
            border: 1px solid {_hex_to_rgba(c_sec, 0.35)};
            border-left: 5px solid {c_prim};
            border-radius: {max(4, rad - 2)}px;
            padding: 14px 18px;
            margin-bottom: 12px;
            transition: transform 0.15s ease, box-shadow 0.15s ease;
        }}

        .mission-card:hover {{
            transform: translateY(-2px);
            box-shadow: 0 6px {card_hover_shadow}px {_hex_to_rgba(c_prim, min(0.85, 0.24 * glow))};
        }}

        .mission-header {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            gap: 12px;
            margin-bottom: 6px;
        }}

        .mission-title {{
            font-family: 'Oswald', sans-serif;
            font-size: 1.25rem;
            letter-spacing: 0.6px;
            color: #ffffff;
        }}

        .mission-badge {{
            font-size: 0.72rem;
            font-weight: 800;
            padding: 3px 9px;
            border-radius: 999px;
            letter-spacing: 0.8px;
            text-transform: uppercase;
        }}

        .hud-pill {{
            display: inline-block;
            background: rgba(15, 9, 31, 0.9);
            border: 1px solid {_hex_to_rgba(c_sec, 0.5)};
            color: {c_sec};
            padding: 3px 10px;
            border-radius: 999px;
            font-size: 0.78rem;
            font-weight: 700;
            margin-right: 6px;
            margin-top: 4px;
        }}

        .vice-calendar-shell {{
            background: linear-gradient(155deg, rgba(22, 11, 46, 0.94) 0%, rgba(11, 6, 24, 0.97) 100%);
            border: 1.5px solid {_hex_to_rgba(c_sec, 0.55)};
            border-radius: {rad}px;
            padding: 14px 16px 10px 16px;
            margin-bottom: 14px;
            box-shadow: 0 0 {round(20 * glow)}px {_hex_to_rgba(c_prim, min(0.85, 0.24 * glow))}, inset 0 0 {round(14 * glow)}px {_hex_to_rgba(c_sec, min(0.75, 0.12 * glow))};
        }}

        .vice-calendar-shell .fc {{
            --fc-border-color: {_hex_to_rgba(c_sec, 0.24)};
            --fc-today-bg-color: {_hex_to_rgba(c_prim, 0.18)};
            --fc-neutral-bg-color: rgba(255, 255, 255, 0.03);
            --fc-page-bg-color: transparent;
            color: #f5efff;
            font-family: 'Plus Jakarta Sans', sans-serif;
        }}

        .vice-calendar-shell .fc .fc-toolbar-title {{
            font-family: 'Oswald', sans-serif !important;
            font-size: 1.45rem !important;
            letter-spacing: 1.2px;
            text-transform: uppercase;
            background: linear-gradient(90deg, {c_prim}, {c_acc}, {c_sec});
            -webkit-background-clip: text;
            -webkit-text-fill-color: transparent;
        }}

        .vice-calendar-shell .fc .fc-button-primary {{
            background: linear-gradient(90deg, {_hex_to_rgba(c_prim, 0.85)}, {_hex_to_rgba(c_acc, 0.85)}) !important;
            border: 1px solid {_hex_to_rgba(c_sec, 0.55)} !important;
            color: #ffffff !important;
            font-family: 'Oswald', sans-serif !important;
            letter-spacing: 0.8px;
            text-transform: uppercase;
            font-size: 0.82rem !important;
            border-radius: {max(4, rad - 6)}px !important;
            box-shadow: 0 0 {round(10 * glow)}px {_hex_to_rgba(c_prim, min(0.75, 0.35 * glow))};
        }}

        .vice-calendar-shell .fc .fc-button-primary:hover {{
            filter: brightness(1.15);
        }}

        .vice-calendar-shell .fc .fc-button-primary.fc-button-active {{
            background: {c_sec} !important;
            color: #090414 !important;
            font-weight: 800 !important;
        }}

        .vice-calendar-shell .fc .fc-col-header-cell {{
            background: rgba(255, 255, 255, 0.04);
        }}

        .vice-calendar-shell .fc .fc-col-header-cell-cushion {{
            color: {c_sec} !important;
            font-family: 'Oswald', sans-serif;
            letter-spacing: 1px;
            text-transform: uppercase;
            font-size: 0.82rem;
            text-decoration: none !important;
            padding: 6px 4px;
        }}

        .vice-calendar-shell .fc .fc-daygrid-day-number {{
            color: #e7defc !important;
            font-weight: 700;
            font-size: 0.85rem;
            text-decoration: none !important;
            padding: 5px 7px;
        }}

        .vice-calendar-shell .fc .fc-day-today .fc-daygrid-day-number {{
            color: {c_acc} !important;
            text-shadow: 0 0 8px {_hex_to_rgba(c_acc, 0.7)};
        }}

        .vice-calendar-shell .fc .fc-daygrid-day:hover {{
            background: {_hex_to_rgba(c_sec, 0.08)};
        }}

        .vice-calendar-shell .fc .fc-event {{
            border-radius: 5px !important;
            font-size: 0.76rem !important;
            font-weight: 700 !important;
            padding: 1px 4px !important;
            margin-bottom: 2px !important;
            box-shadow: 0 0 8px rgba(0, 0, 0, 0.45);
            cursor: pointer;
        }}

        .vice-day-hud {{
            background: linear-gradient(90deg, {_hex_to_rgba(c_prim, 0.16)} 0%, rgba(18, 10, 38, 0.92) 55%, {_hex_to_rgba(c_sec, 0.14)} 100%);
            border: 1px solid {_hex_to_rgba(c_sec, 0.45)};
            border-left: 4px solid {c_acc};
            border-radius: {max(4, rad - 2)}px;
            padding: 12px 16px;
            margin: 8px 0 12px 0;
        }}

        .reminder-alert {{
            background: linear-gradient(90deg, {_hex_to_rgba(c_acc, 0.22)}, {_hex_to_rgba(c_prim, 0.22)});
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
# 1. HOME / LANDING PAGE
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
                st.session_state.pop("pwd_reset_state", None)
                st.rerun()
            else:
                st.error("Accesso negato: password non corretta per questa famiglia/utente.")

        with st.expander("🔑 Password dimenticata? Ripristina via email"):
            reset_target = st.radio(
                "Cosa vuoi ripristinare?",
                options=["Password Famiglia", "Password Utente selezionato"],
                horizontal=True,
                key="reset_target_radio",
            )

            if reset_target == "Password Famiglia":
                target_label = selected_family
                registered_email = str(fam_candidate.get("recovery_email") or "").strip()
            else:
                if selected_viewer == "Tutti":
                    st.info("Seleziona prima un utente specifico nel menu 'Chi sta accedendo?'.")
                    target_label = None
                    registered_email = ""
                else:
                    target_label = f"{selected_family} / {selected_viewer}"
                    member_obj = next(
                        (m for m in fam_candidate.get("members", []) if m["name"] == selected_viewer),
                        None,
                    )
                    registered_email = (
                        (str(member_obj.get("email") or "").strip() if member_obj else "")
                        or str(fam_candidate.get("recovery_email") or "").strip()
                    )

            if target_label:
                if not registered_email:
                    st.warning(
                        "Nessuna email di recupero associata a questo account. "
                        "Aggiungi 'recovery_email' (per la famiglia) o 'email' (per il membro) in family_database.json "
                        "oppure imposta l'email della famiglia dal pannello Admin."
                    )
                else:
                    parts = registered_email.split("@")
                    masked = f"{parts[0][:2]}***@{parts[1]}" if len(parts) == 2 and parts[0] else "***"
                    st.caption(f"Il codice di verifica verrà inviato a: **{masked}**")

                    if st.button("📩 Invia codice di ripristino", use_container_width=True, key="btn_send_otp"):
                        otp = f"{secrets.randbelow(1000000):06d}"
                        ok, msg = send_recovery_email(registered_email, otp, target_label)
                        if ok:
                            st.session_state["pwd_reset_state"] = {
                                "target_type": reset_target,
                                "family": selected_family,
                                "user": selected_viewer,
                                "code": otp,
                                "expires_at": pytime.time() + 600,
                            }
                            st.success("Codice inviato! Controlla la tua casella email (anche spam).")
                        else:
                            st.error(msg)

                    reset_state = st.session_state.get("pwd_reset_state")
                    if (
                        reset_state
                        and reset_state["family"] == selected_family
                        and reset_state["target_type"] == reset_target
                        and (reset_target == "Password Famiglia" or reset_state["user"] == selected_viewer)
                    ):
                        code_input = st.text_input("Inserisci il codice a 6 cifre", key="otp_input")
                        new_pwd = st.text_input("Nuova password", type="password", key="reset_new_pwd")
                        new_pwd2 = st.text_input("Conferma nuova password", type="password", key="reset_new_pwd2")

                        if st.button("✅ Reimposta password", use_container_width=True, key="btn_apply_reset"):
                            if pytime.time() > reset_state["expires_at"]:
                                st.error("Codice scaduto. Richiedine uno nuovo.")
                                st.session_state.pop("pwd_reset_state", None)
                            elif code_input.strip() != reset_state["code"]:
                                st.error("Codice di verifica non valido.")
                            elif len(new_pwd.strip()) < 4:
                                st.warning("Inserisci una nuova password di almeno 4 caratteri.")
                            elif new_pwd != new_pwd2:
                                st.warning("Le due password non coincidono.")
                            else:
                                if reset_target == "Password Famiglia":
                                    fam_candidate["password"] = hash_password(new_pwd.strip())
                                else:
                                    m_obj = next(
                                        (m for m in fam_candidate.get("members", []) if m["name"] == selected_viewer),
                                        None,
                                    )
                                    if m_obj:
                                        m_obj["password_hash"] = hash_password(new_pwd.strip())
                                save_db(db)
                                st.session_state.pop("pwd_reset_state", None)
                                st.success("Password reimpostata con successo! Ora puoi accedere.")

        with st.expander("➕ Crea una nuova Famiglia"):
            new_fam_name = st.text_input("Nome nuova famiglia", placeholder="Es. Famiglia Verdi")
            new_fam_pwd = st.text_input("Password famiglia", type="password", key="new_fam_pwd")
            new_fam_email = st.text_input(
                "Email di recupero famiglia (per ripristino password)",
                placeholder="es. famiglia@esempio.com",
                key="new_fam_email",
            )
            new_fam_tz = st.selectbox(
                "🕒 Fuso orario famiglia",
                options=COMMON_TIMEZONES,
                index=0,
                key="new_fam_tz",
            )
            first_member = st.text_input("Primo membro (Admin)", placeholder="Es. Luca")
            first_member_pwd = st.text_input("Password primo membro", type="password", placeholder="Es. luca2026", key="new_first_mpwd")
            first_member_email = st.text_input(
                "Email primo membro (opzionale)",
                placeholder="es. luca@esempio.com",
                key="new_first_memail",
            )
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
                        recovery_email=new_fam_email.strip(),
                        members_seed=[
                            {
                                "name": m_clean,
                                "role": "Admin",
                                "color": "#00f0ff",
                                "icon": m_clean[0].upper(),
                                "pushover_user_key": first_push_key.strip(),
                                "email": first_member_email.strip(),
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
ensure_study_defaults(family_obj)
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
            "📚 Planning Studio",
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
# PAGINA 0: CALENDARIO MENSILE INTERATTIVO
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
# PAGINA 2: AGGIUNGI NUOVO APPUNTAMENTO / MISSIONE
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
# PAGINA 2B: PLANNING STUDIO (VERIFICHE, GEMINI AI, STORICO & PDF)
# =============================================================================
elif nav_page == "📚 Planning Studio":
    st.subheader(f"📚 Planning Studio — {current_family_name}")
    subjects_list = family_obj["study_subjects"]
    weights_map = family_obj["subject_weights"]
    assessments_list = family_obj["study_assessments"]
    study_plans_list = family_obj["study_plans"]

    total_w = sum(int(weights_map.get(s, 0)) for s in subjects_list)
    st.caption(
        f"Materie attive: **{len(subjects_list)}** · Somma pesi Admin: **{total_w}%** · "
        f"Verifiche/Interrogazioni: **{len(assessments_list)}** · Piani salvati: **{len(study_plans_list)}**"
    )

    st_tab1, st_tab2, st_tab3 = st.tabs([
        "📝 Verifiche & Interrogazioni",
        "🤖 Genera Piano con Gemini AI",
        "📄 Storico & Export PDF",
    ])

    with st_tab1:
        child_choices = member_names or ["Studente"]
        c1, c2, c3, c4 = st.columns(4)
        as_child = c1.selectbox("Studente", options=child_choices, index=len(child_choices) - 1, key="ps_child")
        as_subj = c2.selectbox("Materia", options=subjects_list, key="ps_subj")
        as_type = c3.selectbox("Tipo", options=["Verifica", "Interrogazione", "Compito / Lab"], key="ps_type")
        as_date = c4.date_input("Data", value=date.today() + timedelta(days=5), format="DD/MM/YYYY", key="ps_date")
        as_topic = st.text_input("Argomenti", placeholder="Es. Equazioni di secondo grado", key="ps_topic")
        as_notes = st.text_input("Note", placeholder="Es. Portare formulario o calcolatrice", key="ps_notes")

        if st.button("💾 Salva Verifica / Interrogazione", use_container_width=True, key="ps_save_assess"):
            assessments_list.append(
                {
                    "id": f"VER-{uuid.uuid4().hex[:6].upper()}",
                    "child_name": as_child,
                    "subject": as_subj,
                    "type": as_type,
                    "date": str(as_date),
                    "topic": as_topic.strip(),
                    "notes": as_notes.strip(),
                }
            )
            save_db(db)
            st.success("Prova salvata!")
            st.rerun()

        st.markdown("---")
        st.download_button(
            label="⬇️ Scarica Template CSV Verifiche",
            data=generate_study_csv_template_bytes(member_names, subjects_list),
            file_name="template_verifiche_studio.csv",
            mime="text/csv",
        )
        up_study_csv = st.file_uploader("Carica CSV verifiche/interrogazioni", type=["csv"], key="ps_upload_csv")
        if up_study_csv is not None and st.button("📥 Importa Verifiche da CSV", use_container_width=True, key="ps_import_csv"):
            n_imp, errs = import_assessments_from_csv(up_study_csv, family_obj)
            if n_imp > 0:
                save_db(db)
                st.success(f"Importate {n_imp} prove.")
            for e in errs:
                st.warning(e)
            if n_imp > 0:
                st.rerun()

        if assessments_list:
            st.dataframe(pd.DataFrame(assessments_list), use_container_width=True, hide_index=True)
            del_opts = [f"{a.get('date')} — {a.get('child_name')} — {a.get('subject')} ({a.get('id')})" for a in assessments_list]
            del_sel = st.selectbox("Rimuovi prova", options=del_opts, key="ps_del_sel")
            if st.button("🗑️ Elimina Prova Selezionata", key="ps_del_btn"):
                del_idx = del_opts.index(del_sel)
                assessments_list.pop(del_idx)
                save_db(db)
                st.rerun()

    with st_tab2:
        child_choices = member_names or ["Studente"]
        g1, g2, g3, g4 = st.columns(4)
        plan_child = g1.selectbox("Destinatario", options=["Tutti"] + child_choices, key="ps_plan_child")
        plan_from = g2.date_input("Dal", value=date.today(), format="DD/MM/YYYY", key="ps_plan_from")
        plan_to = g3.date_input("Al", value=date.today() + timedelta(days=14), format="DD/MM/YYYY", key="ps_plan_to")
        plan_hours = g4.number_input("Ore/giorno", min_value=0.5, max_value=10.0, value=2.5, step=0.5, key="ps_plan_hours")

        curr_m = _normalize_gemini_model_name(family_obj.get("study_config", {}).get("model", GEMINI_MODELS[0]))
        plan_model = st.selectbox(
            "Modello Gemini",
            options=GEMINI_MODELS,
            index=GEMINI_MODELS.index(curr_m) if curr_m in GEMINI_MODELS else 0,
            key="ps_plan_model",
        )
        plan_extra = st.text_area("Istruzioni aggiuntive", placeholder="Es. Lascia libera la domenica pomeriggio.", key="ps_plan_extra")

        scoped_assessments = [
            a
            for a in assessments_list
            if (plan_child == "Tutti" or a.get("child_name") == plan_child)
            and str(plan_from) <= str(a.get("date", "")) <= str(plan_to)
        ]

        if st.button("✨ Genera e Salva Piano di Studi", use_container_width=True, key="ps_generate_btn"):
            gem_key = get_resolved_gemini_api_key(family_obj)
            with st.spinner("Generazione piano con Gemini AI in corso..."):
                ok, res = call_gemini_study_plan(
                    api_key=gem_key,
                    model_name=plan_model,
                    family_name=current_family_name,
                    child_scope=plan_child,
                    date_from=plan_from,
                    date_to=plan_to,
                    daily_hours=float(plan_hours),
                    subjects=subjects_list,
                    weights=weights_map,
                    assessments=scoped_assessments,
                    extra_instructions=plan_extra,
                )
            if not ok:
                st.error(res)
            else:
                study_plans_list.insert(
                    0,
                    {
                        "id": f"PLN-{uuid.uuid4().hex[:6].upper()}",
                        "created_at": family_now(family_obj).strftime("%d/%m/%Y %H:%M"),
                        "child_name": plan_child,
                        "date_from": plan_from.strftime("%d/%m/%Y"),
                        "date_to": plan_to.strftime("%d/%m/%Y"),
                        "weights_snapshot": dict(weights_map),
                        "markdown_plan": res,
                    },
                )
                save_db(db)
                st.success("Piano di studi generato e salvato!")
                st.markdown(res)

    with st_tab3:
        if not study_plans_list:
            st.info("Nessun piano di studi salvato.")
        else:
            plan_opts = list(range(len(study_plans_list)))
            sel_i = st.selectbox(
                "Seleziona piano salvato",
                options=plan_opts,
                format_func=lambda i: f"{study_plans_list[i]['created_at']} — {study_plans_list[i]['child_name']} ({study_plans_list[i]['date_from']} → {study_plans_list[i]['date_to']})",
                key="ps_hist_sel",
            )
            chosen_plan = study_plans_list[sel_i]
            pdf_plan_bytes = build_study_plan_pdf_bytes(chosen_plan, current_family_name)
            st.download_button(
                label="📄 Esporta Piano PDF (.pdf)",
                data=pdf_plan_bytes,
                file_name=f"piano_studio_{chosen_plan['id']}.pdf",
                mime="application/pdf",
            )
            st.markdown(chosen_plan["markdown_plan"])


# =============================================================================
# PAGINA 3: PANNELLO ADMIN
# =============================================================================
elif nav_page == "⚙️ Impostazioni Famiglia & Password":
    st.subheader(f"⚙️ Pannello Admin — {current_family_name}")

    tab_tz, tab_pwd, tab_members, tab_app, tab_links, tab_study, tab_po, tab_gh, tab_fams = st.tabs(
        [
            "🕒 Fuso Orario",
            "🔐 Password Famiglia & Utenti",
            "👥 Membri & Pushover",
            "🎨 APP (Grafica & Glow)",
            "🔗 Link Meeting Online",
            "📚 Materie & % Studio",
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
        st.markdown(
            "Gestisci gli utenti registrati, l'email e le relative **Pushover User Key** individuali "
            "(opzionali se usi una chiave predefinita/di gruppo)."
        )
        if members:
            member_rows = [
                {
                    "name": m.get("name", ""),
                    "role": m.get("role", "Membro"),
                    "email": m.get("email", ""),
                    "pushover_user_key": m.get("pushover_user_key", ""),
                    "color": m.get("color", "#00f0ff"),
                }
                for m in members
            ]
            df_members = pd.DataFrame(
                member_rows,
                columns=["name", "role", "email", "pushover_user_key", "color"],
            )
            df_members.columns = ["Nome", "Ruolo", "Email", "Pushover User Key", "Colore HUD"]
            st.dataframe(df_members, use_container_width=True, hide_index=True)

            edit_m_name = st.selectbox(
                "Aggiorna Email & Pushover User Key per",
                options=member_names,
                key="edit_po_key_sel",
            )
            current_m = next((m for m in members if m["name"] == edit_m_name), {})
            updated_m_email = st.text_input(
                "Email membro (per ripristino password)",
                value=current_m.get("email", ""),
                placeholder="membro@esempio.com",
                key="edit_m_email_val",
            )
            updated_po_key = st.text_input(
                "Pushover User Key membro",
                value=current_m.get("pushover_user_key", ""),
                placeholder="u...",
                key="edit_po_key_val",
            )
            if st.button("💾 Salva Dati Membro"):
                current_m["email"] = updated_m_email.strip()
                current_m["pushover_user_key"] = updated_po_key.strip()
                save_db(db)
                st.success(f"Dati aggiornati per {edit_m_name}.")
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

        add_member_email = st.text_input(
            "Email nuovo membro (opzionale, per ripristino password)",
            placeholder="es. maria@esempio.com",
            key="add_member_email_input",
        )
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
                        "email": add_member_email.strip(),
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

    with tab_study:
        st.markdown("Gestisci le **materie scolastiche**, le **percentuali di impegno (%)** e la configurazione **Gemini AI**.")
        new_subj_raw = st.text_area("Aggiungi materie (separate da virgola o a capo)", key="adm_new_subj")
        sa1, sa2 = st.columns(2)
        if sa1.button("➕ Aggiungi Materie", use_container_width=True, key="adm_add_subj_btn"):
            existing = {s.lower() for s in family_obj["study_subjects"]}
            for tok in [t.strip() for t in re.split(r"[,\n;]+", new_subj_raw) if t.strip()]:
                if tok.lower() not in existing:
                    family_obj["study_subjects"].append(tok)
                    family_obj["subject_weights"].setdefault(tok, 0)
            save_db(db)
            st.rerun()
        if sa2.button("↩️ Ripristina Materie Default", use_container_width=True, key="adm_reset_subj_btn"):
            family_obj["study_subjects"] = list(DEFAULT_STUDY_SUBJECTS)
            family_obj["subject_weights"] = _build_default_weights(DEFAULT_STUDY_SUBJECTS)
            save_db(db)
            st.rerun()

        edited_weights = {}
        w_cols = st.columns(2)
        for idx_s, subj in enumerate(family_obj["study_subjects"]):
            with w_cols[idx_s % 2]:
                edited_weights[subj] = st.number_input(
                    f"{subj} (%)",
                    min_value=0,
                    max_value=100,
                    value=int(family_obj["subject_weights"].get(subj, 0)),
                    step=5,
                    key=f"adm_w_{subj}",
                )
        st.caption(f"Somma attuale: **{sum(edited_weights.values())}%**")
        if st.button("💾 Salva % Impegno", key="adm_save_weights_btn"):
            family_obj["subject_weights"] = edited_weights
            save_db(db)
            st.success("Percentuali di impegno salvate.")

        st.markdown("---")
        gem_key_val = get_resolved_gemini_api_key(family_obj)
        gem_in = st.text_input("Gemini API Key (sessione/secrets)", value=gem_key_val, type="password", key="adm_gem_key")
        curr_m = _normalize_gemini_model_name(family_obj.get("study_config", {}).get("model", GEMINI_MODELS[0]))
        gem_m = st.selectbox(
            "Modello Gemini predefinito",
            options=GEMINI_MODELS,
            index=GEMINI_MODELS.index(curr_m) if curr_m in GEMINI_MODELS else 0,
            key="adm_gem_model",
        )
        if st.button("💾 Salva Config Gemini", key="adm_save_gem_btn"):
            st.session_state["runtime_gemini_api_key"] = gem_in.strip()
            family_obj["study_config"] = {"api_key": "", "model": gem_m}
            save_db(db)
            st.success("Configurazione Gemini salvata.")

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
                "Email Recupero": families_dict[fn].get("recovery_email", ""),
                "Fuso Orario": format_family_tz_label(families_dict[fn]),
            }
            for fn in all_fam_names
        ]
        st.dataframe(pd.DataFrame(fam_summary_rows), use_container_width=True, hide_index=True)

        st.markdown("#### 📧 Email di Recupero Famiglia Attiva")
        curr_rec_email = str(family_obj.get("recovery_email") or "")
        upd_rec_email = st.text_input(
            f"Email di recupero per '{current_family_name}'",
            value=curr_rec_email,
            placeholder="es. famiglia@esempio.com",
            key="admin_fam_recovery_email",
        )
        if st.button("💾 Salva Email di Recupero", key="btn_save_fam_recovery_email"):
            family_obj["recovery_email"] = upd_rec_email.strip()
            save_db(db)
            st.success("Email di recupero aggiornata!")
            st.rerun()

        st.markdown("---")
        st.markdown("#### 🗑️ Elimina una Famiglia (senza password)")
        st.warning("L'eliminazione rimuove definitivamente la famiglia, i suoi membri e le sue missioni dal database.")
        fam_to_delete = st.selectbox("Seleziona famiglia da eliminare", options=all_fam_names, key="del_fam_select")
        del_fam_ack = st.checkbox("Confermo di voler eliminare definitivamente questa famiglia", key="del_fam_ack")

        if st.button("🗑️ ELIMINA FAMIGLIA DEFINITIVAMENTE", key="btn_delete_family"):
            target_fam_obj = families_dict.get(fam_to_delete)
            if not target_fam_obj:
                st.error("Famiglia non trovata.")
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
