import os
import re
import requests

GRAPH_API_VERSION = os.environ.get("WA_GRAPH_VERSION", "v27.0")


def normalize_phone(phone: str) -> str:
    """Converte il numero in sole cifre in formato internazionale (es. 393331234567)."""
    if not phone:
        return ""
    digits = re.sub(r"\D+", "", phone.strip())
    if digits.startswith("00"):
        digits = digits[2:]
    return digits


def send_whatsapp_text(
    phone_number_id: str,
    access_token: str,
    to_phone: str,
    body_text: str,
    api_version: str = GRAPH_API_VERSION,
) -> tuple[bool, str]:
    """Invia un messaggio di testo libero tramite WhatsApp Cloud API."""
    clean_phone = normalize_phone(to_phone)
    if not phone_number_id or not access_token or not clean_phone:
        return False, "Configurazione Cloud API incompleta o numero telefono mancante."

    url = f"https://graph.facebook.com/{api_version}/{phone_number_id.strip()}/messages"
    headers = {
        "Authorization": f"Bearer {access_token.strip()}",
        "Content-Type": "application/json",
    }
    payload = {
        "messaging_product": "whatsapp",
        "recipient_type": "individual",
        "to": clean_phone,
        "type": "text",
        "text": {
            "preview_url": False,
            "body": body_text,
        },
    }

    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=12)
        data = resp.json() if resp.content else {}
        if resp.ok:
            msg_id = ""
            if isinstance(data.get("messages"), list) and data["messages"]:
                msg_id = data["messages"][0].get("id", "")
            return True, f"Inviato ({msg_id or 'OK'})"
        err_msg = (
            data.get("error", {}).get("message")
            or f"Errore HTTP {resp.status_code}"
        )
        return False, err_msg
    except requests.RequestException as exc:
        return False, f"Errore di rete: {exc}"


def send_whatsapp_template(
    phone_number_id: str,
    access_token: str,
    to_phone: str,
    template_name: str,
    language_code: str = "it",
    body_parameters: list[str] | None = None,
    api_version: str = GRAPH_API_VERSION,
) -> tuple[bool, str]:
    """Invia un messaggio Template approvato tramite WhatsApp Cloud API."""
    clean_phone = normalize_phone(to_phone)
    if not phone_number_id or not access_token or not clean_phone or not template_name:
        return False, "Parametri Template o Cloud API mancanti."

    url = f"https://graph.facebook.com/{api_version}/{phone_number_id.strip()}/messages"
    headers = {
        "Authorization": f"Bearer {access_token.strip()}",
        "Content-Type": "application/json",
    }

    template_obj: dict = {
        "name": template_name.strip(),
        "language": {"code": language_code.strip() or "it"},
    }

    if body_parameters:
        template_obj["components"] = [
            {
                "type": "body",
                "parameters": [{"type": "text", "text": str(p)} for p in body_parameters],
            }
        ]

    payload = {
        "messaging_product": "whatsapp",
        "recipient_type": "individual",
        "to": clean_phone,
        "type": "template",
        "template": template_obj,
    }

    try:
        resp = requests.post(url, headers=headers, json=payload, timeout=12)
        data = resp.json() if resp.content else {}
        if resp.ok:
            msg_id = ""
            if isinstance(data.get("messages"), list) and data["messages"]:
                msg_id = data["messages"][0].get("id", "")
            return True, f"Template inviato ({msg_id or 'OK'})"
        err_msg = (
            data.get("error", {}).get("message")
            or f"Errore HTTP {resp.status_code}"
        )
        return False, err_msg
    except requests.RequestException as exc:
        return False, f"Errore di rete: {exc}"
