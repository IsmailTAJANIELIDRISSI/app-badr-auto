#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""badr_cdp_login.py — Pré-connexion BADR par CDP brut (SANS msedgedriver attaché).

Pourquoi (observé le 20/12/2026) :
  - Edge piloté par msedgedriver attaché (debuggerAddress) → l'ASM F5 refuse le POST de
    connexion : le clic sur « Connexion » n'aboutit pas, on reste sur hab_login.xhtml
    (runs GUI 22:30 et 22:32 : « Connexion NON aboutie: toujours sur le formulaire »).
  - Le MÊME Edge (même profil badr_edge_profile, mêmes options), piloté par websocket CDP
    brut SANS msedgedriver attaché → le POST de connexion passe (XHR 200 text/xml) et
    l'accueil hab_index.xhtml (iframeMenu) s'affiche en ~2 s (vérifié 22:38).
  - Après une connexion réussie en CDP brut, attacher Selenium ne déclenche plus de rejet
    (constat identique sur l'autre PC, IP Orange).

prelogin(port, password) se connecte donc AVANT connect_to_edge()/hs.install() :
  1. Page.navigate https://badr.douane.gov.ma:40444/badr/Login
  2. page de refus F5 « Request Rejected » → Network.clearBrowserCookies + rechargement UNIQUE
  3. attend le formulaire (connexionForm:pwdConnexionId) ; gère l'invite « session active »
     (connexionForm:sessionConnexionId)
  4. remplit le mot de passe (setter natif + events input/change) et clique connexionForm:login
  5. attend l'accueil (iframeMenu / hab_index.xhtml)

Retourne True si la session BADR est active, False sinon : dans ce cas le flux Selenium
habituel (connect_to_edge → navigate_and_login) prend le relais, sans régression.
"""
import json
import re
import time
import urllib.request

try:
    import websocket  # websocket-client
except Exception:  # pragma: no cover
    websocket = None

LOGIN_URL = "https://badr.douane.gov.ma:40444/badr/Login"
_F5_MAX_HTML = 60000   # page de refus F5 ASM = quelques centaines d'octets

_SNAP_JS = r"""
(function(){
  var q = function(id){ return document.getElementById(id); };
  var pwd = q('connexionForm:pwdConnexionId'), usr = q('connexionForm:itConnexionId');
  var txt = '';
  try { txt = (document.body ? document.body.innerText : '').replace(/\s+/g,' ').slice(0, 600); } catch(e){}
  return JSON.stringify({
    href: String(location.href), title: document.title || '',
    len: (document.documentElement.outerHTML || '').length,
    pwd: !!pwd,
    usrLen: usr ? ((usr.value || '').length) : -1,
    pwdLen: pwd ? ((pwd.value || '').length) : -1,
    menu: !!q('iframeMenu'),
    sess: !!q('connexionForm:sessionConnexionId'),
    btn: !!q('connexionForm:login'),
    body: txt
  });
})()
"""

_FILL_JS = r"""
(function(){
  var el = document.getElementById('connexionForm:pwdConnexionId');
  if (!el) return 'nopwd';
  var setter = Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, 'value').set;
  try { el.focus(); } catch (e) {}
  setter.call(el, %s);
  el.dispatchEvent(new Event('input', {bubbles: true}));
  el.dispatchEvent(new Event('change', {bubbles: true}));
  return String(el.value.length);
})()
"""

_CLICK_JS = ("(function(){var b=document.getElementById('connexionForm:login');"
             " if(!b) return 'nobtn'; b.click(); return 'clicked';})()")
_SESS_JS = ("(function(){var a=document.getElementById('connexionForm:sessionConnexionId');"
            " if(!a) return 'nosess'; a.click(); return 'clicked';})()")

# Centre de l'élément (pour un clic souris CDP fiable : le clic JS sur le lien de l'invite
# « session active » n'a rien déclenché le 20/12 22:48, alors que le clic Selenium/humain a marché).
_EL_RECT_JS = r"""
(function(){
  var e = document.getElementById(%s);
  if (!e) return '';
  try { e.scrollIntoView({block: 'center', inline: 'center'}); } catch (err) {}
  var r = e.getBoundingClientRect();
  if (!r.width || !r.height) return '';
  return JSON.stringify({x: Math.round(r.left + r.width / 2), y: Math.round(r.top + r.height / 2)});
})()
"""


class _CDP:
    """Client CDP minimal (une websocket sur la page)."""

    def __init__(self, ws_url):
        self.ws = websocket.create_connection(ws_url, timeout=30, suppress_origin=True)
        self._id = 0

    def call(self, method, params=None, timeout=20):
        self._id += 1
        myid = self._id
        self.ws.send(json.dumps({"id": myid, "method": method, "params": params or {}}))
        t0 = time.time()
        while time.time() - t0 < timeout:
            try:
                m = json.loads(self.ws.recv())
            except websocket.WebSocketTimeoutException:
                continue
            if m.get("id") == myid:
                if "error" in m:
                    raise RuntimeError("%s: %s" % (method, m["error"]))
                return m.get("result", {})
        raise TimeoutError(method)

    def eval(self, expr, timeout=15):
        r = self.call("Runtime.evaluate",
                      {"expression": expr, "returnByValue": True, "awaitPromise": False},
                      timeout=timeout)
        if r.get("exceptionDetails"):
            return None
        return (r.get("result") or {}).get("value")

    def close(self):
        try:
            self.ws.close()
        except Exception:
            pass


def _pages(port):
    try:
        lst = json.load(urllib.request.urlopen("http://127.0.0.1:%d/json/list" % port, timeout=3))
        return [t for t in lst if t.get("type") == "page"]
    except Exception:
        return []


def _snap(c):
    v = c.eval(_SNAP_JS)
    if isinstance(v, str):
        try:
            return json.loads(v)
        except Exception:
            return {"raw": v[:300]}
    return {}


def _support_id(s):
    m = re.search(r"support\s*id\s*is\s*:?\s*(\d{5,})",
                  ((s.get("title") or "") + " " + (s.get("body") or "")), re.I)
    return m.group(1) if m else ""


def _classify(s):
    """État de la page : rejected | home | session | login | challenge | unknown."""
    if not isinstance(s, dict) or not s:
        return "unknown"
    low = ((s.get("title") or "") + " " + (s.get("body") or "")).lower()
    href = (s.get("href") or "").lower()
    ln = s.get("len") or 0
    if ("request rejected" in low or "requested url was rejected" in low) and ln <= _F5_MAX_HTML:
        return "rejected"
    if s.get("menu") or ("hab_index" in href and ln > 20000):
        return "home"
    if s.get("sess"):
        return "session"
    if s.get("pwd"):
        return "login"
    if "please enable javascript" in low or "support id is:" in low:
        return "challenge"
    return "unknown"


def _wait(c, targets, timeout):
    deadline = time.time() + timeout
    last = {}
    while time.time() < deadline:
        try:
            last = _snap(c)
        except Exception as e:
            last = {"err": str(e)[:120]}
        if _classify(last) in targets:
            return last
        time.sleep(0.6)
    return last


def _click_trusted(c, el_id):
    """Clic souris CDP (Input.dispatchMouseEvent) au centre de l'élément. False si absent."""
    v = c.eval(_EL_RECT_JS % json.dumps(el_id))
    if not v:
        return False
    try:
        p = json.loads(v)
    except Exception:
        return False
    x, y = p.get("x"), p.get("y")
    c.call("Input.dispatchMouseEvent", {"type": "mouseMoved", "x": x, "y": y,
                                        "button": "none", "buttons": 0})
    time.sleep(0.05)
    c.call("Input.dispatchMouseEvent", {"type": "mousePressed", "x": x, "y": y,
                                        "button": "left", "buttons": 1, "clickCount": 1})
    time.sleep(0.05)
    c.call("Input.dispatchMouseEvent", {"type": "mouseReleased", "x": x, "y": y,
                                        "button": "left", "buttons": 0, "clickCount": 1})
    return True


def _dismiss_session_prompt(c):
    """Clique l'invite « session active » : clic souris CDP, puis clic JS si l'invite reste."""
    _click_trusted(c, "connexionForm:sessionConnexionId")
    deadline = time.time() + 3.0
    while time.time() < deadline:
        time.sleep(0.5)
        try:
            s = _snap(c)
        except Exception:
            continue
        if _classify(s) != "session":
            return
    c.eval(_SESS_JS)


def prelogin(port, password, nav_timeout=45.0, click_timeout=30.0):
    """Connexion BADR par CDP brut (sans msedgedriver). True si la session est active."""
    if not password:
        return False
    if websocket is None:
        print("   ⚠️  pré-connexion CDP impossible: module websocket-client absent")
        return False
    t0 = time.time()
    pages = []
    while time.time() - t0 < 15.0:
        pages = _pages(port)
        if pages:
            break
        time.sleep(0.5)
    if not pages:
        print("   ⚠️  pré-connexion CDP: port de debug %d injoignable — flux Selenium normal" % port)
        return False
    try:
        c = _CDP(pages[0]["webSocketDebuggerUrl"])
    except Exception as e:
        print("   ⚠️  pré-connexion CDP: websocket impossible (%s) — flux Selenium normal" % e)
        return False
    try:
        c.call("Network.enable")
        c.call("Page.enable")
        c.call("Runtime.enable")
        print("🌐 Pré-connexion CDP (sans msedgedriver attaché)...")
        c.call("Page.navigate", {"url": LOGIN_URL})
        s = _wait(c, {"login", "home", "session", "rejected"}, nav_timeout)
        st = _classify(s)
        if st == "rejected":
            print("   ↩️  Page de refus F5 « %s » (support ID %s) → cookies du profil effacés + rechargement unique"
                  % (s.get("title") or "Request Rejected", _support_id(s) or "?"))
            c.call("Network.clearBrowserCookies")
            time.sleep(0.8)
            c.call("Page.navigate", {"url": LOGIN_URL})
            s = _wait(c, {"login", "home", "session", "rejected"}, nav_timeout)
            st = _classify(s)
            if st == "rejected":
                print("   ❌ Toujours « Request Rejected » après nettoyage des cookies — flux Selenium normal")
                return False
        if st == "home":
            print("   ✓ Pré-connexion CDP: session BADR déjà active")
            return True
        if st == "session":
            print("   ⚠️  Invite « session active » → désactivation de l'ancienne session...")
            _dismiss_session_prompt(c)
            s = _wait(c, {"login", "home"}, 20.0)
            st = _classify(s)
        if st != "login":
            print("   ⚠️  Pré-connexion CDP: formulaire introuvable (état %s, %s — %s)"
                  % (st, (s.get("href") or "")[:90], (s.get("title") or "")[:60]))
            return False
        if s.get("usrLen") == 0:
            print("   ⚠️  Pré-connexion CDP: champ identifiant VIDE (non pré-rempli) — flux Selenium normal")
            return False
        val = c.eval(_FILL_JS % json.dumps(password))
        if str(val) != str(len(password)):
            print("   ⚠️  Pré-connexion CDP: mot de passe non rempli (retour %s)" % (val,))
            return False
        c.eval(_CLICK_JS)
        print("   🖱️  Connexion cliquée (CDP brut) — attente de l'accueil...")
        s = _wait(c, {"home", "session", "rejected"}, click_timeout)
        st = _classify(s)
        tries = 0
        while st == "session" and tries < 2:
            tries += 1
            print("   ⚠️  Session active détectée → désactivation de l'ancienne session...")
            _dismiss_session_prompt(c)
            s = _wait(c, {"home", "login", "session"}, 20.0)
            st = _classify(s)
            if st == "login":
                c.eval(_FILL_JS % json.dumps(password))
                c.eval(_CLICK_JS)
                s = _wait(c, {"home", "session", "rejected"}, click_timeout)
                st = _classify(s)
        if st == "home":
            print("   ✓ Pré-connexion CDP réussie → %s (%.1f s)" % ((s.get("href") or "")[:100], time.time() - t0))
            return True
        if st == "rejected":
            print("   ❌ Rejet F5 « Request Rejected » sur le POST de connexion (support ID %s) — flux Selenium normal"
                  % (_support_id(s) or "?"))
            return False
        print("   ⚠️  Pré-connexion CDP non aboutie (état %s après %.0f s)" % (st, time.time() - t0))
        return False
    except Exception as e:
        print("   ⚠️  Pré-connexion CDP: erreur %s: %s" % (type(e).__name__, e))
        return False
    finally:
        c.close()


if __name__ == "__main__":
    import sys
    if len(sys.argv) < 3:
        print("usage: python badr_cdp_login.py <debug_port> <password>")
        sys.exit(2)
    ok = prelogin(int(sys.argv[1]), sys.argv[2])
    print("prelogin:", ok)
    sys.exit(0 if ok else 1)
