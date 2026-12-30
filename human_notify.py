# -*- coding: utf-8 -*-
"""
human_notify — alertes e-mail des événements de détection BADR (F5 ASM, blocages, récupérations).

But : quand une phase (Phase 1 = ED, Phase 2 = DUMs) rencontre un défi F5, un rejet « Request
Rejected », un voile BlockUI coincé, une session expirée ou une récupération automatique
(rechargement complet, cookies effacés, reconnexion, nouvelle tentative…), un e-mail part
IMMÉDIATEMENT vers l'équipe — même si le script se rétablit tout seul sans rien dire.

Destinataires par défaut :
    ismail.tajani@medafrica-log.com
    medafrica.logistics.express@gmail.com
Surcharge : variable d'environnement BADR_ALERT_EMAIL_TO (adresses séparées par des virgules)
ou clé "alert_recipients" (liste ou chaîne) dans config/email_config.json.

Compte d'envoi : réutilise config/email_config.json (sender_email / sender_password /
smtp_server / smtp_port) — le même compte Gmail que l'envoi des Excel.

Fonctionnement :
    human_notify.alert(kind, detail="", context="")   → met en file d'attente, ne bloque pas.
    L'envoi se fait dans un thread d'arrière-plan (l'automatisation n'est jamais ralentie ni
    arrêtée par un souci SMTP). Chaque alerte est aussi écrite dans logs/badr_alerts.log
    (ligne ALERTE, puis EMAIL-OK ou ECHEC-EMAIL après la tentative d'envoi).
    À la sortie du programme (atexit) les e-mails en attente sont vidés (15 s max).

Ce module n'importe rien du projet → utilisable par human_pacing.py et badr_login_test.py.
"""
import atexit
import json
import os
import queue
import smtplib
import socket
import threading
import time
from datetime import datetime
from email.header import Header
from email.mime.text import MIMEText
from email.utils import formatdate

_HERE = os.path.dirname(os.path.abspath(__file__))
EMAIL_CONFIG_FILE = os.path.join(_HERE, "config", "email_config.json")
ALERT_LOG = os.path.join(_HERE, "logs", "badr_alerts.log")

# Destinataires des alertes de détection (demandés par l'équipe).
DEFAULT_RECIPIENTS = (
    "ismail.tajani@medafrica-log.com",
    "medafrica.logistics.express@gmail.com",
)

# Nom de l'application affiché dans chaque alerte (plusieurs apps envoient des alertes :
# l'objet et le corps du mail disent toujours de quelle app vient l'alerte).
APP_NAME = "Saisie app"

# Une même alerte (même kind + même détail) deux fois en < 3 s (deux sondes qui voient le
# même défi) n'envoie qu'un seul e-mail ; au-delà, chaque événement est notifié.
DEDUPE_S = 3.0

_q = queue.Queue()
_worker = None
_worker_lock = threading.Lock()
_recent = {}
_recent_lock = threading.Lock()
_trace_lock = threading.Lock()


def _trace(kind, text):
    """Trace locale (logs/badr_alerts.log) — ne lève jamais."""
    try:
        folder = os.path.dirname(ALERT_LOG)
        os.makedirs(folder, exist_ok=True)
        with _trace_lock:
            with open(ALERT_LOG, "a", encoding="utf-8") as f:
                f.write(f"{datetime.now():%Y-%m-%d %H:%M:%S} | {kind} | {str(text)[:900]}\n")
    except Exception:
        pass


def _email_cfg():
    try:
        with open(EMAIL_CONFIG_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _recipients(cfg):
    """Destinataires des alertes : env BADR_ALERT_EMAIL_TO > config alert_recipients > défaut."""
    env = os.environ.get("BADR_ALERT_EMAIL_TO", "").strip()
    if env:
        return [x.strip() for x in env.split(",") if x.strip()]
    configured = cfg.get("alert_recipients")
    if isinstance(configured, str) and configured.strip():
        return [x.strip() for x in configured.split(",") if x.strip()]
    if isinstance(configured, (list, tuple)) and configured:
        return [str(x).strip() for x in configured if str(x).strip()]
    return list(DEFAULT_RECIPIENTS)


def _send(kind, detail, context):
    """Envoi SMTP réel d'une alerte (appelé uniquement depuis le thread d'arrière-plan)."""
    cfg = _email_cfg()
    server = str(cfg.get("smtp_server") or "smtp.gmail.com")
    try:
        port = int(cfg.get("smtp_port") or 587)
    except (TypeError, ValueError):
        port = 587
    user = str(cfg.get("sender_email") or "").strip()
    password = str(cfg.get("sender_password") or "")
    to = _recipients(cfg)
    if not user or not password or not to:
        _trace("ECHEC-EMAIL", f"{kind} — config e-mail incomplète (config/email_config.json)")
        return False
    lines = [
        f"Alerte BADR — {APP_NAME} — {kind}",
        "",
        f"Application : {APP_NAME}",
        f"Heure    : {datetime.now():%Y-%m-%d %H:%M:%S}",
        f"Machine  : {socket.gethostname()}",
        f"PID      : {os.getpid()}",
        f"Détail   : {detail or '-'}",
    ]
    if context:
        lines.append(f"Contexte : {context}")
    lines += [
        "",
        "Journal local : logs/badr_alerts.log (et logs/badr_f5_evidence_*.json / badr_stuck_blocker_*.json)",
        f"— message automatique de l'automatisation BADR ({APP_NAME} — MedAfrica).",
    ]
    msg = MIMEText("\n".join(lines), "plain", "utf-8")
    subject = f"[BADR][{APP_NAME}][ALERTE] {kind}" + (f" — {detail[:90]}" if detail else "")
    msg["Subject"] = Header(subject[:240], "utf-8")
    msg["From"] = user
    msg["To"] = ", ".join(to)
    msg["Date"] = formatdate(localtime=True)
    err = ""
    for attempt in (1, 2):
        try:
            with smtplib.SMTP(server, port, timeout=25) as smtp:
                smtp.ehlo()
                smtp.starttls()
                smtp.ehlo()
                smtp.login(user, password)
                smtp.sendmail(user, list(to), msg.as_string())
            _trace("EMAIL-OK", f"[{APP_NAME}] {kind} -> {', '.join(to)}")
            return True
        except Exception as e:  # réseau, auth, TLS…
            err = f"{type(e).__name__}: {e}"
            if attempt == 1:
                time.sleep(2)
    _trace("ECHEC-EMAIL", f"{kind} — {err[:220]}")
    return False


def _worker_loop():
    while True:
        item = _q.get()
        try:
            if item is None:
                return
            kind, detail, context = item
            _send(kind, detail, context)
        except Exception:
            pass
        finally:
            _q.task_done()


def _ensure_worker():
    global _worker
    with _worker_lock:
        if _worker is None or not _worker.is_alive():
            _worker = threading.Thread(target=_worker_loop, name="badr-alert-mail", daemon=True)
            _worker.start()


def alert(kind, detail="", context=""):
    """Met en file d'attente un e-mail d'alerte (envoi en arrière-plan). Ne lève jamais."""
    try:
        kind = str(kind or "ALERTE")[:120]
        detail = str(detail or "")[:600]
        context = str(context or "")[:600]
        key = (kind, detail[:160])
        now = time.time()
        with _recent_lock:
            last = _recent.get(key, 0.0)
            if now - last < DEDUPE_S:
                return False
            _recent[key] = now
            if len(_recent) > 200:
                for k in [k for k, v in _recent.items() if now - v > 600]:
                    _recent.pop(k, None)
        _trace("ALERTE", f"[{APP_NAME}] {kind} — {detail}" + (f" | {context}" if context else ""))
        try:
            print(f"📧 Alerte e-mail [{APP_NAME}]: {kind} — {detail[:160]}", flush=True)
        except Exception:
            pass
        _ensure_worker()
        _q.put((kind, detail, context))
        return True
    except Exception:
        return False


def flush(timeout=15.0):
    """Attend la fin des e-mails en attente (max `timeout` s). True si tout est envoyé."""
    try:
        end = time.time() + float(timeout)
        while time.time() < end:
            if _q.unfinished_tasks == 0:
                return True
            time.sleep(0.1)
        return _q.unfinished_tasks == 0
    except Exception:
        return False


def pending():
    """Nombre d'e-mails encore en attente d'envoi."""
    try:
        return int(_q.unfinished_tasks)
    except Exception:
        return 0


def _on_exit():
    flush(15.0)


atexit.register(_on_exit)
