"""
human_pacing — rythme "opérateur humain" pour TOUTES les actions de l'app sur BADR.

But: charger le moins possible les serveurs de la douane et ne jamais déclencher leur
limitation de débit (blocage de l'IP: ERR_CONNECTION_RESET). On ne change QUE la vitesse
et la fréquence des actions, jamais ce que l'app fait ni les données envoyées.
Aucune technique d'anti-détection: pas de faux user-agent, pas de masquage du webdriver,
pas de proxy / VPN / rotation d'IP, pas de contournement de captcha.

Utilisation (badr_login_test.py):
    import human_pacing as hp
    hp.startup_guard()   # pause obligatoire après un blocage + un seul bot BADR à la fois
    hp.install()         # toutes les actions Selenium passent par ce module
    hp.sleep(2)          # remplace time.sleep: jamais plus court, jamais deux fois la même durée
    hp.between_items_pause("DUM 3")
    hp.backoff_pause(attempt, "DUM 3")

Réglages: config/pacing.json (valeurs par défaut ci-dessous), surchargés par les variables
d'environnement PACING_<NOM> (ex: PACING_MAX_ACTIONS_PER_MINUTE=6) ou le fichier .env.

Simulation sans toucher BADR:
    python human_pacing.py --dry-run
"""
import contextlib
import csv
import json
import os
import random
import re
import sys
import time
from collections import deque
from datetime import datetime, timedelta

# Alertes e-mail (défi/rejet F5, blocage, récupération…) : module local human_notify.py.
# L'envoi se fait en arrière-plan ; une erreur d'e-mail n'arrête jamais l'automatisation.
try:
    import human_notify as _human_notify
except Exception:  # pragma: no cover - module absent : les alertes sont simplement ignorées
    _human_notify = None

# Console Windows en cp1252 (lancement manuel sans PYTHONIOENCODING): un "≈" ou "🛑"
# ne doit jamais faire planter le bot — on remplace le caractère au lieu de lever.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(errors="replace")
    except Exception:
        pass

_HERE = os.path.dirname(os.path.abspath(__file__))

DEFAULTS = {
    "enabled": True,
    # Réglé pour ne rallonger un run que de ~2 à 5 min par rapport à l'ancienne version
    # (dry-run: ED 26 lots ≈ +2 min, Phase 2 de 11 DUMs ≈ +4.5 min).
    # Petite pause avant chaque action (clic, navigation, envoi), en secondes
    "think_min_s": 0.1,
    "think_max_s": 0.25,
    # Pause un peu plus longue toutes les 40 à 60 actions
    "long_pause_every_min": 40,
    "long_pause_every_max": 60,
    "long_min_s": 3.0,
    "long_max_s": 6.0,
    # Entre deux déclarations / ED / LTA
    "between_items_min_s": 2.0,
    "between_items_max_s": 4.0,
    # Frappe caractère par caractère (désactivée: coûte plusieurs minutes, n'allège pas le serveur)
    "human_type": False,
    "type_key_min_ms": 60,
    "type_key_max_ms": 220,
    "type_punct_extra_min_ms": 20,   # après espace / ponctuation (reste < délai des
    "type_punct_extra_max_ms": 50,   # autocomplétions BADR: pas de requête en plus)
    "type_focus_min_s": 0.3,
    "type_focus_max_s": 1.0,
    # Avant un clic: attente max que l'élément soit visible/actif (s)
    "click_wait_visible_s": 1.0,
    # Débit maximum (garde-fou contre les rafales; le rythme normal de l'app est ~20-25/min)
    "max_actions_per_minute": 40,
    "max_items_per_hour": 30,
    # Les attentes fixes de l'app sont allongées au hasard de 0 à +3 % (jamais raccourcies)
    "sleep_jitter": 0.03,
    # Nouvelles tentatives: attente exponentielle + hasard
    "backoff_s": [10, 30, 60],
    "backoff_jitter": 0.2,
    # Blocage détecté: plus aucune action BADR pendant au moins N minutes
    "block_cooldown_min": 0,   # 0 = aucune pause imposée au redémarrage après un blocage
    # Rejet F5 « Request Rejected » pendant une Phase 1 / Phase 2: nombre de retours à
    # l'accueil BADR + nouvelles tentatives du LTA en cours avant l'arrêt du run
    # (0 = aucune nouvelle tentative, comportement d'avant)
    "f5_retry_max": 3,
    # Verrou "un seul bot BADR à la fois" (dossier partagé possible pour plusieurs PCs)
    "lock_dir": "",
    # Journal horodaté de chaque action BADR
    "log_dir": "logs",
}

STATE_FILE = os.path.join(_HERE, "badr_block_state.json")


# ----------------------------------------------------------------------------- config
def _coerce(value, default):
    if isinstance(default, bool):
        return str(value).strip().lower() in ("1", "true", "yes", "oui", "on")
    if isinstance(default, int) and not isinstance(default, bool):
        return int(float(value))
    if isinstance(default, float):
        return float(value)
    if isinstance(default, list):
        if isinstance(value, list):
            return [float(v) for v in value]
        return [float(v) for v in str(value).replace(";", ",").split(",") if v.strip()]
    return str(value)


def load_config():
    cfg = dict(DEFAULTS)
    path = os.path.join(_HERE, "config", "pacing.json")
    if os.path.exists(path):
        try:
            with open(path, encoding="utf-8") as f:
                for key, value in json.load(f).items():
                    if key in DEFAULTS:
                        cfg[key] = _coerce(value, DEFAULTS[key])
        except Exception as e:
            print(f"⚠️  config/pacing.json illisible ({e}) — valeurs par défaut utilisées")
    for key, default in DEFAULTS.items():
        env = os.environ.get(f"PACING_{key.upper()}")
        if env not in (None, ""):
            try:
                cfg[key] = _coerce(env, default)
            except ValueError:
                print(f"⚠️  PACING_{key.upper()}={env!r} invalide — ignoré")
    return cfg


CFG = load_config()


# ----------------------------------------------------------------------------- horloge
class _Clock:
    """Horloge réelle, ou virtuelle en simulation (--dry-run: rien n'attend vraiment)."""
    virtual = False
    _now = 0.0

    def time(self):
        return self._now if self.virtual else time.time()

    def sleep(self, seconds):
        if seconds <= 0:
            return
        if self.virtual:
            self._now += seconds
        else:
            time.sleep(seconds)


CLOCK = _Clock()
_last_values = {}


def _fresh(channel, low, high):
    """Valeur au hasard entre low et high, jamais (presque) égale à la précédente du canal."""
    if high <= low:
        high = low + 0.001
    for _ in range(10):
        value = random.uniform(low, high)
        if abs(value - _last_values.get(channel, -1.0)) > 0.005:
            break
    _last_values[channel] = value
    return value


def _lognormal_between(channel, low, high):
    """Plutôt court, parfois long (forme log-normale), borné à [low, high]."""
    mid = (low + high) / 2.0
    value = random.lognormvariate(0, 0.45) * mid * 0.85
    value = min(max(value, low), high)
    if abs(value - _last_values.get(channel, -1.0)) <= 0.005:
        value = _fresh(channel, low, high)
    _last_values[channel] = value
    return value


# ----------------------------------------------------------------------------- blocage
class BadrBlocked(BaseException):
    """Signes de blocage par la douane: on arrête TOUTE activité BADR.
    Hérite de BaseException pour ne pas être avalée par les 'except Exception' de l'app."""


class BadrF5Rejected(BaseException):
    """Rejet F5 ASM « Request Rejected » (page de refus ou réponse AJAX) reçu pendant une phase.

    Récupérable : quand la phase a ouvert f5_recovery_scope(), le run n'est pas arrêté —
    cette exception remonte jusqu'à la boucle de phase qui ramène le navigateur à l'accueil
    BADR et retente (badr_login_test.py, _run_with_f5_retry). Hérite de BaseException comme
    BadrBlocked pour ne pas être avalée par les 'except Exception' de l'app.
    """


_blocked = {"reason": None}
# Récupération « rejet F5 » (voir f5_recovery_scope) : quand une phase l'a armée, le rejet F5
# « Request Rejected » lève BadrF5Rejected au lieu d'arrêter le run, et reste « en attente »
# (pending) tant qu'il n'est pas acquitté par clear_f5_rejection().
_f5_recovery = {"active": False, "pending": None}

_NET_BLOCK_CODES = ("ERR_CONNECTION_RESET", "ERR_CONNECTION_REFUSED", "ERR_CONNECTION_CLOSED",
                    "ERR_CONNECTION_TIMED_OUT", "ERR_TIMED_OUT", "ERR_EMPTY_RESPONSE",
                    "ERR_SSL_PROTOCOL_ERROR", "ERR_CONNECTION_ABORTED")
_HTTP_BLOCK_WORDS = ("403 forbidden", "429", "too many requests", "request rejected",
                     "the requested url was rejected", "access denied", "accès refusé")


def _now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def notify_alert(kind, detail="", context=""):
    """Alerte e-mail à l'équipe (voir human_notify.py) : défi/rejet F5, blocage, voile
    BlockUI coincé, session expirée, récupération automatique — Phase 1 comme Phase 2.
    N'attend pas la fin de l'envoi (thread d'arrière-plan) et ne lève jamais."""
    if _human_notify is None:
        return False
    try:
        return bool(_human_notify.alert(kind, detail, context))
    except Exception:
        return False


def report_block(reason):
    """Arrête tout: note l'heure et la cause, prévient l'utilisateur, impose la pause.

    Exception : si la phase a ouvert f5_recovery_scope() et que la cause est le rejet F5
    « Request Rejected », le run n'est PAS arrêté — BadrF5Rejected est levée pour que la
    boucle de phase retourne à l'accueil BADR et retente. Le rejet reste « en attente » :
    toute action suivante le relève tant que clear_f5_rejection() n'a pas été appelé."""
    if _f5_recovery["active"] and is_f5_rejection_reason(reason):
        _f5_recovery["pending"] = str(reason)
        log_action("F5-REJECT", str(reason)[:160])
        notify_alert("REJET F5 « Request Rejected » — récupération automatique", str(reason),
                     "f5_recovery_scope actif : retour à l'accueil + nouvelle tentative (Phase 1/2)")
        raise BadrF5Rejected(reason)
    if _blocked["reason"]:
        raise BadrBlocked(_blocked["reason"])
    _blocked["reason"] = reason
    cooldown = CFG["block_cooldown_min"]
    until = datetime.now() + timedelta(minutes=cooldown)
    if cooldown > 0:
        try:
            with open(STATE_FILE, "w", encoding="utf-8") as f:
                json.dump({"blocked_at": _now_text(), "reason": reason,
                           "retry_after": until.strftime("%Y-%m-%d %H:%M:%S")}, f, indent=2, ensure_ascii=False)
        except OSError:
            pass
    log_action("BLOCKED", reason)
    notify_alert("BLOCAGE BADR — arrêt du run", str(reason),
                 f"pause {cooldown} min — état {os.path.basename(STATE_FILE)}")
    print("\n" + "!" * 70)
    print("🛑 BADR SEMBLE NOUS BLOQUER — ARRÊT DE CETTE EXÉCUTION")
    print(f"   Heure : {_now_text()}")
    print(f"   Signe : {reason}")
    if cooldown > 0:
        print(f"   Aucune nouvelle tentative avant {until.strftime('%H:%M')} "
              f"(pause de {cooldown} min). Ne relancez pas avant.")
    else:
        print("   Vous pouvez relancer quand vous voulez (aucune pause imposée).")
    print("!" * 70 + "\n", flush=True)
    raise BadrBlocked(reason)


def _raise_if_blocked():
    if _blocked["reason"]:
        raise BadrBlocked(_blocked["reason"])
    if _f5_recovery["pending"]:
        raise BadrF5Rejected(_f5_recovery["pending"])


def block_cooldown_remaining():
    """Secondes restantes de la pause obligatoire après un blocage (0 si aucune)."""
    try:
        with open(STATE_FILE, encoding="utf-8") as f:
            state = json.load(f)
        until = datetime.strptime(state["retry_after"], "%Y-%m-%d %H:%M:%S")
        return max(0, int((until - datetime.now()).total_seconds())), state
    except (OSError, ValueError, KeyError):
        return 0, None


def is_sticky_login_rejection_reason(reason):
    """Vrai si le blocage noté est la PAGE de refus F5 « Request Rejected » (rejet de navigation,
    pas une réponse AJAX ni une erreur réseau). Ce rejet colle au cookie de session ASM du profil
    d'automatisation : il se récupère en effaçant les cookies du profil, pas en attendant."""
    r = str(reason or "").lower()
    return r.startswith("page de refus du serveur") and ("rejected" in r)


def clear_block_state():
    """Efface l'état « bloqué » en mémoire et le fichier de pause (récupération explicite)."""
    _blocked["reason"] = None
    try:
        os.remove(STATE_FILE)
    except OSError:
        pass


def is_f5_rejection_text(text):
    """Vrai si le texte (titre + corps, en minuscules) est la page de refus F5 ASM."""
    t = (text or "").lower()
    return ("request rejected" in t) or ("requested url was rejected" in t)


def is_f5_rejection_reason(reason):
    """Vrai si la raison est le rejet F5 ASM « Request Rejected » (page de refus ou réponse
    AJAX), par opposition aux autres blocages (erreur réseau, 403/429…)."""
    r = str(reason or "").lower()
    return ("request rejected" in r) or ("requested url was rejected" in r) or ("page de refus f5" in r)


def f5_rejection_pending():
    """Raison du rejet F5 en attente d'acquittement (str), ou None."""
    return _f5_recovery["pending"]


def clear_f5_rejection():
    """Acquitte le rejet F5 en attente (après retour à l'accueil, avant de retenter)."""
    _f5_recovery["pending"] = None


@contextlib.contextmanager
def f5_recovery_scope():
    """Contexte : pendant cette phase (traitement d'un LTA en Phase 1 / Phase 2), un rejet F5
    « Request Rejected » (page ou AJAX) lève BadrF5Rejected au lieu d'arrêter le run —
    l'appelant ramène le navigateur à l'accueil BADR et retente (_run_with_f5_retry).
    Hors de ce contexte, le rejet bloque le run comme avant (report_block)."""
    prev = _f5_recovery["active"]
    _f5_recovery["active"] = True
    try:
        yield
    finally:
        _f5_recovery["active"] = prev


# Tolérance ciblée : pendant la navigation d'ouverture de session, la page de refus F5
# « Request Rejected » (cookie de session ASM collant du profil d'automatisation) n'arrête pas
# le run — navigate_and_login la détecte, efface les cookies du profil et recharge la page.
_block_tolerance = {"f5_rejection": False}


@contextlib.contextmanager
def tolerate_f5_rejection():
    """Contexte : une page F5 « Request Rejected » rencontrée pendant cette navigation est
    laissée à l'appelant (récupération « cookie ASM collant »), sans report_block."""
    prev = _block_tolerance["f5_rejection"]
    _block_tolerance["f5_rejection"] = True
    try:
        yield
    finally:
        _block_tolerance["f5_rejection"] = prev


def _check_exception(err):
    text = str(err)
    for code in _NET_BLOCK_CODES:
        if code in text:
            report_block(f"Erreur réseau {code} ({text.strip().splitlines()[0][:120]})")


_PAGE_PROBE_JS = """
var t = (document.title || '').toLowerCase(), u = String(location.href || '');
var body = '';
if (u.indexOf('-error:') >= 0 || /403|429|forbidden|too many|rejected|denied|refus/.test(t))
    body = (document.body ? document.body.innerText : '').slice(0, 3000);
var t50 = 0, tnet = 0;
try { if (window.top && window.top !== window) { t50 = window.top.__badrF5 || 0; tnet = window.top.__badrNetFails || 0; } } catch (e) {}
return {url: u, title: t, body: body, net: (window.__badrNetFails || 0) + tnet, f5: (window.__badrF5 || 0) + t50};
"""

_NET_HOOK_JS = """
/* Capture des erreurs JS (window.onerror, promesses rejetees, console) : une exception
   levee pendant le traitement d'une reponse AJAX empeche jQuery de decrementer
   jQuery.active et de declencher ajaxComplete -> le voile BlockUI ne part jamais. */
function __badrHookErrors(w) {
  try {
    if (!w || w.__badrErrHook || !w.addEventListener) return;
    w.__badrErrHook = true;
    w.__badrErr = w.__badrErr || [];
    var push = function (o) {
      try { w.__badrErr.push(o); while (w.__badrErr.length > 8) { w.__badrErr.shift(); } } catch (e) {}
    };
    w.addEventListener('error', function (ev) {
      try {
        if (!ev || (!ev.message && !ev.error)) return;  /* erreur de chargement de ressource */
        push({t: Date.now(), m: String(ev.message || ev.error).slice(0, 300),
              s: String(ev.filename || '').slice(0, 160), l: ev.lineno || 0, c: ev.colno || 0});
      } catch (e) {}
    });
    w.addEventListener('unhandledrejection', function (ev) {
      try {
        var r = ev && ev.reason;
        push({t: Date.now(), m: ('promesse rejetee: ' + String((r && (r.stack || r.message)) || r)).slice(0, 300),
              s: '', l: 0, c: 0});
      } catch (e) {}
    });
    try {
      var c = w.console;
      if (c && c.error) {
        var ce = c.error;
        c.error = function () {
          try { push({t: Date.now(), m: ('console.error: ' + Array.prototype.slice.call(arguments).join(' ')).slice(0, 300), s: '', l: 0, c: 0}); } catch (e) {}
          return ce.apply(c, arguments);
        };
      }
      if (c && c.warn) {
        var cw = c.warn;
        c.warn = function () {
          try {
            var msg = Array.prototype.slice.call(arguments).join(' ');
            if (/exception|error|erreur/i.test(msg)) {
              push({t: Date.now(), m: ('console.warn: ' + msg).slice(0, 300), s: '', l: 0, c: 0});
            }
          } catch (e) {}
          return cw.apply(c, arguments);
        };
      }
    } catch (e) {}
  } catch (e) {}
}
function __badrSrc(b) {
  /* Paramètres JSF utiles (source / execute / render / onglet), SANS le ViewState :
     dit quel composant a émis la requête refusée par F5. */
  try {
    if (typeof b !== 'string' || b.length > 400000) return '';
    var g = function (k) {
      var m = b.match(new RegExp('(?:^|&)' + k.replace(/[.$]/g, '\\\\$&') + '=([^&]*)'));
      return m ? decodeURIComponent(m[1].replace(/\\+/g, ' ')) : '';
    };
    var o = [], s;
    s = g('javax.faces.source'); if (s) o.push('source=' + s);
    s = g('javax.faces.partial.execute'); if (s) o.push('exec=' + s);
    s = g('javax.faces.partial.render'); if (s) o.push('render=' + s);
    s = g('idClickedTab'); if (s) o.push('tab=' + s);
    s = g('mainTab_activeIndex'); if (s) o.push('idx=' + s);
    /* 260 et non 160 : avec changerSectionTagId2 (source+exec+render = 160 pile), le
       champ tab= (onglet réellement cliqué) était coupé par l'ancienne limite. */
    return o.join(' ').slice(0, 260);
  } catch (e) { return ''; }
}
if (!window.__badrNetHook) {
  window.__badrNetHook = true; window.__badrNetFails = 0; window.__badrF5 = 0; window.__badrInFlight = 0;
  window.__badrXhr = window.__badrXhr || [];
  /* Anneau des 6 dernieres reponses XHR (tete + queue) : identifie la reponse dont le
     traitement JS a jete (derniere reponse avant l'erreur). */
  window.__badrRes = window.__badrRes || [];
  __badrHookErrors(window);
  /* XHR EN COURS (envoyées, loadend pas encore reçu) : {id: {t, m, u, bi}} — nomme la
     requête qui bloque quand un voile BlockUI ne disparaît jamais. */
  window.__badrOpen = window.__badrOpen || {}; window.__badrSeq = window.__badrSeq || 0;
  var _open = XMLHttpRequest.prototype.open;
  XMLHttpRequest.prototype.open = function (m, u) {
    try { this.__bm = String(m || 'GET').toUpperCase(); this.__bu = String(u || ''); } catch (e) {}
    return _open.apply(this, arguments);
  };
  var send = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.send = function () {
    var x = this, t0 = Date.now(), bi = '';
    try { bi = __badrSrc(arguments[0]); } catch (e) {}
    window.__badrInFlight = (window.__badrInFlight || 0) + 1;
    var oid = ++window.__badrSeq;
    try { window.__badrOpen[oid] = {t: t0, m: x.__bm || 'GET', u: String(x.__bu || '').slice(0, 180), bi: bi}; } catch (e) {}
    x.addEventListener('loadend', function () {
      try { delete window.__badrOpen[oid]; } catch (e) {}
      window.__badrInFlight = Math.max(0, (window.__badrInFlight || 1) - 1);
      /* Journal (anneau) des 100 dernières XHR : sert à identifier LA requête refusée
         par F5 (méthode, URL, statut, durée, taille) et à voir celles qui précèdent. */
      var e = {t: t0, d: Date.now() - t0, m: x.__bm || 'GET', u: String(x.__bu || '').slice(0, 180),
               s: x.status, n: 0, f5: 0};
      if (bi) { e.bi = bi; }
      try {
        if (x.responseType === '' || x.responseType === 'text') {
          var t = x.responseText || '';
          e.n = t.length;
          if (t.length < 6000 && (t.indexOf('Request Rejected') >= 0 || t.indexOf('requested URL was rejected') >= 0)) {
            window.__badrF5 = (window.__badrF5 || 0) + 1;
            e.f5 = 1; e.snip = t.slice(0, 120);
            try { var msid = t.match(/support ID is:?\\s*([0-9]+)/i); if (msid) { e.sid = msid[1]; } } catch (e3) {}
          }
        }
      } catch (er) {}
      if (x.status === 0 || x.status === 403 || x.status === 429) { window.__badrNetFails++; }
      else if (x.status >= 200 && x.status < 400) { window.__badrNetFails = 0; }
      try {
        window.__badrXhr.push(e);
        while (window.__badrXhr.length > 100) { window.__badrXhr.shift(); }
        if (e.n && e.n <= 600000) {
          var rt = '';
          try { if (x.responseType === '' || x.responseType === 'text') { rt = x.responseText || ''; } } catch (er3) {}
          if (rt) {
            window.__badrRes.push({t: t0, d: e.d, m: e.m, u: e.u, s: e.s, n: e.n, bi: bi,
                                   head: rt.slice(0, 900), tail: rt.slice(-400)});
            while (window.__badrRes.length > 6) { window.__badrRes.shift(); }
          }
        }
      } catch (er) {}
    });
    return send.apply(this, arguments);
  };
}
/* Même journal pour le document RACINE (hab_index.xhtml) : ses requêtes (menu, viewBlock,
   session) ne passent pas par le cadre de la déclaration et restaient invisibles. */
try {
  if (window.top && window.top !== window && window.top.document && !window.top.__badrNetHook) {
    var TW = window.top;
    TW.__badrNetHook = true; TW.__badrNetFails = 0; TW.__badrF5 = 0; TW.__badrInFlight = 0;
    TW.__badrXhr = TW.__badrXhr || [];
    TW.__badrRes = TW.__badrRes || [];
    __badrHookErrors(TW);
    TW.__badrOpen = TW.__badrOpen || {}; TW.__badrSeq = TW.__badrSeq || 0;
    var tOpen = TW.XMLHttpRequest.prototype.open;
    TW.XMLHttpRequest.prototype.open = function (m, u) {
      try { this.__bm = String(m || 'GET').toUpperCase(); this.__bu = String(u || ''); } catch (e) {}
      return tOpen.apply(this, arguments);
    };
    var tSend = TW.XMLHttpRequest.prototype.send;
    TW.XMLHttpRequest.prototype.send = function () {
      var x = this, t0 = Date.now(), bi = '';
      try { bi = __badrSrc(arguments[0]); } catch (e) {}
      TW.__badrInFlight = (TW.__badrInFlight || 0) + 1;
      var toid = ++TW.__badrSeq;
      try { TW.__badrOpen[toid] = {t: t0, m: x.__bm || 'GET', u: String(x.__bu || '').slice(0, 180), bi: bi, top: 1}; } catch (e) {}
      x.addEventListener('loadend', function () {
        try { delete TW.__badrOpen[toid]; } catch (e) {}
        TW.__badrInFlight = Math.max(0, (TW.__badrInFlight || 1) - 1);
        var e = {t: t0, d: Date.now() - t0, m: x.__bm || 'GET', u: String(x.__bu || '').slice(0, 180),
                 s: x.status, n: 0, f5: 0, top: 1};
        if (bi) { e.bi = bi; }
        try {
          if (x.responseType === '' || x.responseType === 'text') {
            var t = x.responseText || '';
            e.n = t.length;
            if (t.length < 6000 && (t.indexOf('Request Rejected') >= 0 || t.indexOf('requested URL was rejected') >= 0)) {
              TW.__badrF5 = (TW.__badrF5 || 0) + 1; e.f5 = 1; e.snip = t.slice(0, 120);
              try { var tsid = t.match(/support ID is:?\\s*([0-9]+)/i); if (tsid) { e.sid = tsid[1]; } } catch (e3) {}
            }
          }
        } catch (er) {}
        try {
          TW.__badrXhr.push(e);
          while (TW.__badrXhr.length > 100) { TW.__badrXhr.shift(); }
          if (e.n && e.n <= 600000) {
            var trt = '';
            try { if (x.responseType === '' || x.responseType === 'text') { trt = x.responseText || ''; } } catch (er3) {}
            if (trt) {
              TW.__badrRes.push({t: t0, d: e.d, m: e.m, u: e.u, s: e.s, n: e.n, bi: bi, top: 1,
                                 head: trt.slice(0, 900), tail: trt.slice(-400)});
              while (TW.__badrRes.length > 6) { TW.__badrRes.shift(); }
            }
          }
        } catch (er) {}
      });
      return tSend.apply(this, arguments);
    };
  }
} catch (e) {}
"""


def _f5_evidence(driver):
    """Réponse AJAX rejetée par F5 : résume LA requête fautive et archive les dernières XHR
    (logs/badr_f5_evidence_*.json) pour diagnostiquer le déclencheur côté serveur."""
    suffix = ""
    data = {}
    try:
        raw = _ORIG["execute_script"](
            driver,
            "var o={u:String(location.href||''),x:window.__badrXhr||[]};"
            "try{if(window.top&&window.top!==window)o.t=window.top.__badrXhr||[];}catch(e){}"
            "return JSON.stringify(o);")
        data = json.loads(raw) if isinstance(raw, str) and raw else {}
    except Exception:
        return ""
    xs = list(data.get("x") or [])
    xt = data.get("t") or []
    if xt:
        xs = sorted(xs + list(xt), key=lambda e: (e.get("t") or 0) if isinstance(e, dict) else 0)[-150:]
    bad = [e for e in xs if isinstance(e, dict) and e.get("f5")]
    if bad:
        b = bad[-1]
        u = str(b.get("u", ""))
        try:
            u = "/" + u.split("://", 1)[1].split("/", 1)[1]
        except Exception:
            pass
        suffix = f" — XHR refusée: {b.get('m', '?')} {u[:90]} (statut {b.get('s')}, {b.get('d')} ms)"
        if b.get("sid"):
            suffix += f" [support ID F5: {b.get('sid')}]"
    try:
        folder = os.path.join(_HERE, CFG["log_dir"])
        os.makedirs(folder, exist_ok=True)
        path = os.path.join(folder, f"badr_f5_evidence_{datetime.now():%Y-%m-%d_%H%M%S}.json")
        with open(path, "w", encoding="utf-8") as f:
            json.dump({"at": _now_text(), "page": data.get("u", ""), "xhr": xs}, f, indent=1, ensure_ascii=False)
        suffix += f" [dernières requêtes: logs/{os.path.basename(path)}]"
    except OSError:
        pass
    return suffix


def check_page(driver):
    """Après une navigation / un clic: page d'erreur réseau, 403/429, ou requêtes AJAX
    qui échouent toutes (3 de suite) → blocage."""
    try:
        info = _ORIG["execute_script"](driver, _PAGE_PROBE_JS) or {}
    except BadrBlocked:
        raise
    except Exception as e:
        _check_exception(e)
        return
    url, title, body = info.get("url", ""), info.get("title", ""), info.get("body", "")
    if "-error:" in url:
        code = next((c for c in _NET_BLOCK_CODES if c in body), None)
        if code or "badr" in title or "douane" in title:
            report_block(f"Page d'erreur réseau {code or ''} sur {title or url}".strip())
    text = f"{title} {body}".lower()
    if body and any(w in text for w in _HTTP_BLOCK_WORDS):
        if _block_tolerance["f5_rejection"] and is_f5_rejection_text(text):
            # Navigation d'ouverture de session : page F5 « Request Rejected » (cookie de
            # session ASM collant) → laissée à navigate_and_login (nettoyage + rechargement).
            pass
        else:
            report_block(f"Page de refus du serveur: {title[:80]}")
    if int(info.get("net") or 0) >= 3:
        report_block("3 requêtes AJAX de suite refusées (connexion coupée / 403 / 429)")
    if int(info.get("f5") or 0) > 0:
        report_block("Réponse AJAX = page de refus F5 « Request Rejected »" + _f5_evidence(driver))
    try:
        _ORIG["execute_script"](driver, _NET_HOOK_JS)
    except Exception:
        pass


# ----------------------------------------------------------------------------- journal
_log = {"path": None, "count": 0, "first": None, "last": None, "items": 0}


def log_action(kind, detail=""):
    now = CLOCK.time()
    prev = _log["last"]
    _log["count"] += 1 if kind not in ("BLOCKED", "type") else 0
    _log["first"] = _log["first"] or now
    _log["last"] = now
    if CLOCK.virtual:
        return
    try:
        if _log["path"] is None:
            folder = os.path.join(_HERE, CFG["log_dir"])
            os.makedirs(folder, exist_ok=True)
            _log["path"] = os.path.join(folder, f"badr_actions_{datetime.now():%Y-%m-%d}.csv")
            new = not os.path.exists(_log["path"])
            with open(_log["path"], "a", newline="", encoding="utf-8") as f:
                if new:
                    csv.writer(f).writerow(["timestamp", "seconds_since_previous", "kind", "detail", "pid"])
        with open(_log["path"], "a", newline="", encoding="utf-8") as f:
            csv.writer(f).writerow([datetime.now().isoformat(timespec="milliseconds"),
                                    f"{(now - prev) if prev else 0:.2f}", kind, str(detail)[:160], os.getpid()])
    except OSError:
        pass


def print_summary():
    if not _log["count"] or not _log["first"]:
        return
    minutes = max((_log["last"] - _log["first"]) / 60.0, 1e-6)
    print(f"\n⏱️  Rythme BADR: {_log['count']} actions en {minutes:.1f} min "
          f"= {_log['count'] / minutes:.1f} actions/min (max réglé: {CFG['max_actions_per_minute']}/min)"
          + (f" — journal: {_log['path']}" if _log["path"] else ""))


# ----------------------------------------------------------------------------- pauses
_pace = {"last_action": None, "since_long": 0, "next_long": None, "items": deque(), "item_started": False}


def sleep(seconds):
    """Remplace time.sleep dans l'app: allonge au hasard de 0 à +sleep_jitter (jamais plus
    court que prévu), jamais deux fois la même durée. (Ne lève pas BadrBlocked: le nettoyage
    de fin — fermeture d'Edge — doit pouvoir attendre; ce sont les ACTIONS qui sont refusées.)"""
    if not seconds or seconds <= 0:
        return
    if CFG["enabled"]:
        seconds = _fresh("sleep", seconds, seconds * (1.0 + CFG["sleep_jitter"]))
    CLOCK.sleep(seconds)


def think_pause():
    """Petite pause avant une action (think_min_s–think_max_s), et de temps en temps une pause longue."""
    pause = _lognormal_between("think", CFG["think_min_s"], CFG["think_max_s"])
    if _pace["next_long"] is None:
        _pace["next_long"] = random.randint(CFG["long_pause_every_min"], CFG["long_pause_every_max"])
    _pace["since_long"] += 1
    if _pace["since_long"] >= _pace["next_long"]:
        pause += _fresh("long", CFG["long_min_s"], CFG["long_max_s"])
        _pace["since_long"] = 0
        _pace["next_long"] = random.randint(CFG["long_pause_every_min"], CFG["long_pause_every_max"])
    return pause


def before_action(kind, detail=""):
    """Avant chaque action qui parle au serveur: pause de réflexion ET limite de débit
    (intervalle moyen ≥ 60 / max_actions_per_minute, avec du hasard)."""
    _raise_if_blocked()
    if not CFG["enabled"]:
        log_action(kind, detail)
        return 0.0
    wait = think_pause()
    if _pace["last_action"] is not None and CFG["max_actions_per_minute"] > 0:
        min_gap = 60.0 / CFG["max_actions_per_minute"]
        gap = _fresh("gap", min_gap * 0.85, min_gap * 1.25)
        wait = max(wait, gap - (CLOCK.time() - _pace["last_action"]))
    CLOCK.sleep(wait)
    _pace["last_action"] = CLOCK.time()
    log_action(kind, detail)
    return wait


def between_items_pause(label=""):
    """Entre deux déclarations / ED / LTA (between_items_*), et au plus max_items_per_hour par heure."""
    _raise_if_blocked()
    if not CFG["enabled"]:
        return
    now = CLOCK.time()
    items = _pace["items"]
    while items and now - items[0] > 3600:
        items.popleft()
    if _pace["item_started"]:
        pause = _fresh("item", CFG["between_items_min_s"], CFG["between_items_max_s"])
        if CFG["max_items_per_hour"] > 0 and len(items) >= CFG["max_items_per_hour"]:
            pause = max(pause, items[0] + 3600 - now)
            print(f"   ⏸️  Limite {CFG['max_items_per_hour']} éléments/heure atteinte — pause {pause / 60:.0f} min")
        print(f"   ⏸️  Pause entre éléments: {pause:.0f} s{(' avant ' + label) if label else ''}", flush=True)
        CLOCK.sleep(pause)
    _pace["item_started"] = True
    items.append(CLOCK.time())
    log_action("item", label)


def backoff_pause(attempt, label=""):
    """Avant la n-ième nouvelle tentative: backoff_s (10 s, 30 s, 60 s par défaut, ± hasard). Jamais immédiat."""
    _raise_if_blocked()
    if not CFG["enabled"] or attempt <= 0:
        return
    schedule = CFG["backoff_s"] or [30]
    base = float(schedule[min(attempt - 1, len(schedule) - 1)])
    j = CFG["backoff_jitter"]
    pause = _fresh("backoff", base * (1 - j), base * (1 + j))
    print(f"   ⏳ Nouvelle tentative{(' ' + label) if label else ''} dans {pause:.0f} s "
          f"(tentative {attempt + 1})", flush=True)
    log_action("backoff", f"{label} {pause:.0f}s")
    CLOCK.sleep(pause)


def long_wait(low, high, reason=""):
    _raise_if_blocked()
    pause = _fresh("long_wait", low, high)
    print(f"   ⏸️  Attente {pause:.0f} s{(' — ' + reason) if reason else ''}", flush=True)
    CLOCK.sleep(pause)


# ----------------------------------------------------------------------------- verrou
_lock = {"handle": None}


def acquire_run_lock():
    """Un seul bot BADR à la fois sur ce PC (ou sur tous les PCs si lock_dir est un dossier
    partagé). Retourne True si le verrou est pris, False si un autre bot tourne."""
    folder = CFG["lock_dir"] or os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "MedAfrica")
    try:
        os.makedirs(folder, exist_ok=True)
        handle = open(os.path.join(folder, "badr_bot.lock"), "a+")
    except OSError as e:
        print(f"⚠️  Verrou BADR impossible ({e}) — on continue sans verrou")
        return True
    try:
        if os.name == "nt":
            import msvcrt
            handle.seek(0)
            msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        handle.close()
        return False
    _lock["handle"] = handle  # gardé ouvert jusqu'à la fin du processus
    return True


def startup_guard():
    """À appeler avant d'ouvrir BADR: refuse de démarrer pendant la pause après un blocage,
    ou si un autre bot BADR tourne déjà."""
    remaining, state = block_cooldown_remaining()
    if remaining > 0 and CFG["block_cooldown_min"] > 0:
        reason = str((state or {}).get("reason") or "")
        if is_sticky_login_rejection_reason(reason):
            # Page de refus F5 « Request Rejected » à la connexion : cookie de session ASM
            # collant du profil d'automatisation — attendre n'y changerait rien. Au démarrage,
            # navigate_and_login efface les cookies du profil et recharge la page de connexion.
            print("\nℹ️  Blocage précédent = page F5 « Request Rejected » à la connexion (cookie de session ASM).")
            print("   La pause n'aiderait pas : les cookies du profil d'automatisation vont être effacés")
            print("   et la page de connexion rechargée automatiquement (une seule tentative).")
            notify_alert("BLOCAGE F5 collant effacé au démarrage",
                         str((state or {}).get("reason") or reason)[:200],
                         "navigate_and_login va effacer les cookies du profil et recharger la page de connexion")
            clear_block_state()
        else:
            print("\n🛑 Démarrage refusé: BADR nous a bloqués récemment.")
            print(f"   Blocage noté le {state.get('blocked_at')} — {state.get('reason')}")
            print(f"   Réessayez après {state.get('retry_after')} (encore {remaining // 60 + 1} min).")
            notify_alert("DÉMARRAGE REFUSÉ — blocage BADR récent",
                         f"{state.get('blocked_at')} — {state.get('reason')}",
                         f"pause jusqu'à {state.get('retry_after')}")
            sys.exit(2)
    if not acquire_run_lock():
        print("\n🛑 Un autre bot BADR tourne déjà (Phase 1 ou Phase 2 sur ce PC / ce réseau).")
        print("   Un seul à la fois: attendez qu'il se termine puis relancez.")
        sys.exit(3)
    if CFG["enabled"]:
        print(f"🐢 Rythme humain actif: ≤ {CFG['max_actions_per_minute']} actions/min, "
              f"pause {CFG['think_min_s']:g}–{CFG['think_max_s']:g} s avant chaque action, "
              f"{CFG['between_items_min_s']:g}–{CFG['between_items_max_s']:g} s entre déclarations")


# ----------------------------------------------------------------------------- Selenium
_ORIG = {}
_JS_ACTION_RE = re.compile(r"\.click\(\s*\)|\.submit\(\s*\)")
_SPECIAL_KEYS = re.compile("[\ue000-\uf8ff]")


def _describe(element):
    try:
        get = _ORIG["get_attribute"]
        return get(element, "id") or get(element, "name") or element.tag_name
    except Exception:
        return "?"


def _prepare_click(element):
    """Avant un clic: élément amené à l'écran, puis attente (≤ click_wait_visible_s) qu'il soit visible et actif."""
    try:
        _ORIG["execute_script"](element.parent, "arguments[0].scrollIntoView({block: 'center'});", element)
    except Exception:
        return
    end = time.time() + CFG["click_wait_visible_s"]
    while time.time() < end:
        try:
            if element.is_displayed() and element.is_enabled():
                return
        except Exception:
            return
        time.sleep(0.25)


def human_type(element, text):
    """Frappe caractère par caractère: courte pause après le focus, 60–220 ms par touche,
    un peu plus après un espace ou une ponctuation."""
    send = _ORIG["send_keys"]
    CLOCK.sleep(_fresh("focus", CFG["type_focus_min_s"], CFG["type_focus_max_s"]))
    for ch in text:
        _raise_if_blocked()
        send(element, ch)
        delay = _fresh("key", CFG["type_key_min_ms"], CFG["type_key_max_ms"]) / 1000.0
        if ch in " .,;:-/":
            delay += _fresh("punct", CFG["type_punct_extra_min_ms"], CFG["type_punct_extra_max_ms"]) / 1000.0
        CLOCK.sleep(delay)


def install():
    """Fait passer toutes les actions Selenium (clic, frappe, navigation, clic JavaScript,
    envoi de fichier) par ce module. Sans effet si déjà installé."""
    if _ORIG:
        return
    from selenium.webdriver.remote.webdriver import WebDriver
    from selenium.webdriver.remote.webelement import WebElement

    _ORIG.update(click=WebElement.click, send_keys=WebElement.send_keys, submit=WebElement.submit,
                 get_attribute=WebElement.get_attribute, get=WebDriver.get, refresh=WebDriver.refresh,
                 back=WebDriver.back, execute_script=WebDriver.execute_script)

    def click(self):
        _raise_if_blocked()
        _prepare_click(self)
        before_action("click", _describe(self))
        try:
            return _ORIG["click"](self)
        except BadrBlocked:
            raise
        except Exception as e:
            _check_exception(e)
            raise
        finally:
            if not _blocked["reason"]:
                check_page(self.parent)

    def submit(self):
        before_action("submit", _describe(self))
        try:
            return _ORIG["submit"](self)
        finally:
            check_page(self.parent)

    def send_keys(self, *value):
        _raise_if_blocked()
        text = value[0] if len(value) == 1 and isinstance(value[0], str) else None
        try:
            tag = (self.tag_name or "").lower()
            kind = (_ORIG["get_attribute"](self, "type") or "").lower()
        except Exception:
            tag, kind = "", ""
        if kind == "file":  # envoi de fichier = requête serveur: compte dans le débit
            before_action("upload", os.path.basename(str(text or value)))
            try:
                return _ORIG["send_keys"](self, *value)
            finally:
                check_page(self.parent)
        if (CFG["enabled"] and CFG["human_type"] and text and 2 <= len(text) <= 200
                and not _SPECIAL_KEYS.search(text) and tag in ("input", "textarea")
                and kind not in ("checkbox", "radio", "hidden")):
            log_action("type", f"{_describe(self)} ({len(text)} car.)")
            return human_type(self, text)
        return _ORIG["send_keys"](self, *value)

    def get(self, url):
        before_action("navigate", url)
        try:
            result = _ORIG["get"](self, url)
        except BadrBlocked:
            raise
        except Exception as e:
            _check_exception(e)
            raise
        check_page(self)
        return result

    def refresh(self):
        before_action("refresh")
        _ORIG["refresh"](self)
        check_page(self)

    def back(self):
        before_action("back")
        _ORIG["back"](self)
        check_page(self)

    def execute_script(self, script, *args):
        is_action = isinstance(script, str) and len(script) < 400 and _JS_ACTION_RE.search(script)
        if is_action:
            before_action("js-click", script.strip()[:60])
        try:
            return _ORIG["execute_script"](self, script, *args)
        except BadrBlocked:
            raise
        except Exception as e:
            _check_exception(e)
            raise
        finally:
            if is_action and not _blocked["reason"]:
                check_page(self)

    WebElement.click, WebElement.submit, WebElement.send_keys = click, submit, send_keys
    WebDriver.get, WebDriver.refresh, WebDriver.back, WebDriver.execute_script = get, refresh, back, execute_script

    import atexit
    atexit.register(print_summary)
    previous_hook = sys.excepthook

    def excepthook(exc_type, exc, tb):
        if issubclass(exc_type, BadrBlocked):
            print_summary()
            print(f"🛑 Arrêt: BADR bloque nos connexions ({exc}). Relancez après la pause.", flush=True)
            sys.exit(2)
        if issubclass(exc_type, BadrF5Rejected):
            print_summary()
            print(f"🛑 Arrêt: rejet F5 « Request Rejected » non récupéré ({exc}).", flush=True)
            sys.exit(2)
        previous_hook(exc_type, exc, tb)

    sys.excepthook = excepthook


# ----------------------------------------------------------------------------- simulation
def simulate(actions=300, items=11, typed_chars=2500, app_gap_s=2.5, seed=None, show=12):
    """Calcule le rythme d'un run SANS toucher BADR (horloge virtuelle).
    actions: clics / navigations / envois; items: déclarations; typed_chars: caractères tapés;
    app_gap_s: temps moyen que l'app passe déjà entre deux actions (attentes existantes)."""
    if seed is not None:
        random.seed(seed)
    CLOCK.virtual, CLOCK._now = True, 0.0
    _pace.update(last_action=None, since_long=0, next_long=None, item_started=False)
    _pace["items"].clear()
    timeline = []
    per_item = max(1, actions // max(items, 1))
    chars_per_action = typed_chars / max(actions, 1)
    before = 0.0
    for n in range(actions):
        if n % per_item == 0:
            t0 = CLOCK.time()
            if n > 0:
                CLOCK.sleep(_fresh("item", CFG["between_items_min_s"], CFG["between_items_max_s"]))
            if len(timeline) < show:
                timeline.append((CLOCK.time(), "item", f"déclaration {n // per_item + 1}", CLOCK.time() - t0))
        CLOCK.sleep(_fresh("sleep", app_gap_s, app_gap_s * (1 + CFG["sleep_jitter"])))
        before += app_gap_s
        t0 = CLOCK.time()
        wait = before_action("click", f"action {n + 1}")
        if len(timeline) < show:
            timeline.append((CLOCK.time(), "click", f"action {n + 1}", wait))
        chars = int(round(chars_per_action * (n + 1))) - int(round(chars_per_action * n))
        if chars and CFG["human_type"]:
            CLOCK.sleep(_fresh("focus", CFG["type_focus_min_s"], CFG["type_focus_max_s"])
                        + chars * (CFG["type_key_min_ms"] + CFG["type_key_max_ms"]) / 2000.0)
    after = CLOCK.time()
    CLOCK.virtual = False
    return {"before_s": before, "after_s": after, "timeline": timeline,
            "rate": actions / (after / 60.0) if after else 0}


def _main(argv):
    import argparse
    parser = argparse.ArgumentParser(description="Simulation du rythme BADR (ne touche pas BADR)")
    parser.add_argument("--dry-run", action="store_true", help="simuler un run et afficher la chronologie")
    parser.add_argument("--actions", type=int, default=None, help="actions serveur du run")
    parser.add_argument("--items", type=int, default=None, help="déclarations du run")
    parser.add_argument("--typed-chars", type=int, default=None)
    parser.add_argument("--app-gap", type=float, default=2.5, help="attente moyenne actuelle entre 2 actions (s)")
    args = parser.parse_args(argv)
    if not args.dry_run:
        parser.print_help()
        return
    print("Réglages:", json.dumps({k: CFG[k] for k in DEFAULTS}, ensure_ascii=False))
    scenarios = [("Phase 1 — ED de 26 lots", 26 * 14, 1, 26 * 60),
                 ("Phase 2 — 11 déclarations", 11 * 75, 11, 11 * 320)]
    if args.actions:
        scenarios = [("Run personnalisé", args.actions, args.items or 1, args.typed_chars or 0)]
    for name, actions, items, chars in scenarios:
        result = simulate(actions, items, chars, app_gap_s=args.app_gap, seed=1)
        print(f"\n=== {name}: {actions} actions, {items} élément(s), {chars} caractères tapés ===")
        for t, kind, detail, wait in result["timeline"]:
            print(f"  t={t:7.1f}s  {kind:<6} {detail:<18} (attente {wait:5.1f}s)")
        print(f"  ... avant ≈ {result['before_s'] / 60:.0f} min  →  après ≈ {result['after_s'] / 60:.0f} min "
              f"(+{(result['after_s'] - result['before_s']) / 60:.1f} min), {result['rate']:.1f} actions/min")


if __name__ == "__main__":
    _main(sys.argv[1:])
