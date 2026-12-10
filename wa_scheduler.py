from datetime import datetime, timedelta
from app import REMINDER_DELTAS, load_db, notify_appointment_whatsapp, save_db


def run_reminder_check():
    db = load_db()
    now = datetime.now()
    changed = False

    for _, fam_obj in db.get("families", {}).items():
        for ap in fam_obj.get("appointments", []):
            if ap.get("completed") or ap.get("wa_last_sent"):
                continue
            delta = REMINDER_DELTAS.get(ap.get("reminder", "Nessun promemoria"))
            if not delta:
                continue
            try:
                start_dt = datetime.strptime(f"{ap['date']} {ap['start_time']}", "%Y-%m-%d %H:%M")
                trigger_dt = start_dt - delta
                if trigger_dt <= now <= start_dt:
                    res = notify_appointment_whatsapp(ap, fam_obj)
                    if any(ok for _, ok, _ in res):
                        changed = True
            except Exception:
                continue

    if changed:
        save_db(db)


if __name__ == "__main__":
    run_reminder_check()
