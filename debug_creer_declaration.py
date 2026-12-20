#!/usr/bin/env python3
"""
debug_creer_declaration.py -- BADR diagnostic + human-emulation clicker, v3 (CDP-native).

Why v3
------
v2 sent its mouse/keyboard through Selenium/WebDriver (ActionChains, send_keys).
That leaves two traces: chromedriver is an extra process attached to the browser,
and every WebDriver call is a round-trip that emits input at machine cadence
(one CDP call per Bezier step, fixed keydown/keyup spacing).

v3 talks to Chrome only over the DevTools protocol (one WebSocket to the page
target) and dispatches input with Input.dispatchMouseEvent / Input.dispatchKeyEvent
-- the same code path Chrome uses for a physical mouse and keyboard. Every DOM
event the page receives is isTrusted === true, with real timestamps, real
buttons/modifiers state, and human timing:

  * Fitts' law movement duration, minimum-jerk (10t^3-15t^4+6t^5) trajectory
  * curved path + tremor + low-frequency sway + overshoot and correction
  * hover micro-jitter and pre-click dwell before mousePressed
  * press->release hold time, occasional 1px drift
  * burst typing (log-normal inter-key delays, digraph bursts, word pauses,
    shift held across runs of shifted characters), wheel notches with gaps

The earlier captures 20261219_2202xx / 2220xx show what actually happens when
the click is rejected: the request goes out, F5 BIG-IP ASM answers with
"Request Rejected ... Your support ID is: <...>" INSIDE the iframe. v3 detects
that page (in the iframe and in the CDP response bodies), prints the Support ID
and reports the HTTP status of menu.xhtml?codeFonctionnalite=cf2001.

What it does
------------
1. Attaches to the Chrome started by the .bat (--port 9222, pure CDP, no
   chromedriver) or launches one (--launch, undetected-chromedriver).
2. Injects a minimal, attach-safe stealth patch (no navigator / console / Error
   tampering: F5's TSPD scripts run in this page and must see a genuine
   environment).
3. Installs an on-page probe that counts the DOM events actually delivered to
   the page and whether they were trusted.
4. Captures the network in real time: documents, XHR, /TSPD/ script+beacon
   calls, every status >= 300; fetches HTML response bodies and scans them for
   the F5 rejection page.
5. Waits for you to log in, then: opens DEDOUANEMENT, clicks
   "Creer une declaration", verifies the declaration form loaded in the content
   iframe (or reports the F5 block page with its support ID).

Usage
-----
    python debug_creer_declaration.py                 (attach, port 9222)
    python debug_creer_declaration.py --launch        (start Chrome itself)
    python debug_creer_declaration.py --dry-run       (stop before clicking)
    python debug_creer_declaration.py --stealth off   (A/B test vs F5)
    python debug_creer_declaration.py --profile careful
"""
from __future__ import annotations

import argparse
import base64
import json
import math
import queue
import random
import re
import socket
import sys
import threading
import time
import unicodedata
import urllib.request
from datetime import datetime
from pathlib import Path

import websocket  # websocket-client

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(errors="replace")
    except Exception:
        pass

# ============================================================
# CONFIGURATION
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
OUT_DIR = BASE_DIR / "debug_out"
OUT_DIR.mkdir(parents=True, exist_ok=True)

BADR_URL = "https://badr.douane.gov.ma:40444/badr/"
PRINT_LOCK = threading.Lock()

DEDOUANEMENT_SPEC = {
    "text": "DEDOUANEMENT",
    "pool": "h3.ui-panelmenu-header a, h3.ui-panelmenu-header, a.ui-menuitem-link",
}
CREATE_SPEC = {
    "id": "_2001",
    "text": "Creer une declaration",
    "pool": "a.ui-menuitem-link, a",
    "underHeader": "DEDOUANEMENT",
}


def tp(*args, **kwargs):
    with PRINT_LOCK:
        print(*args, **kwargs, flush=True)


def stamp():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def iso():
    return datetime.now().astimezone().isoformat(timespec="milliseconds")


def print_section(title):
    tp("\n" + "=" * 64)
    tp(title)
    tp("=" * 64)


def norm_text(s):
    s = unicodedata.normalize("NFKD", s or "")
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


# ============================================================
# PORT / TARGET HELPERS
# ============================================================

def port_is_open(port, host="127.0.0.1", timeout=1.0):
    try:
        with socket.create_connection((host, int(port)), timeout=timeout):
            return True
    except (OSError, ValueError):
        return False


def list_targets(hostport):
    with urllib.request.urlopen(f"http://{hostport}/json/list", timeout=5) as resp:
        return json.loads(resp.read().decode("utf-8", "replace"))


def pick_page_target(hostport, prefer="douane"):
    targets = list_targets(hostport)
    pages = [
        t for t in targets
        if t.get("type") == "page" and t.get("webSocketDebuggerUrl")
        and not (t.get("url") or "").startswith(("devtools://", "chrome://", "chrome-extension://"))
    ]
    if prefer:
        match = [t for t in pages if prefer in (t.get("url") or "")]
        if match:
            return match[0]
    if pages:
        return pages[0]
    raise RuntimeError("No normal page target found: open a BADR tab first.")


# ============================================================
# CDP CLIENT (single websocket, reader thread, event handlers)
# ============================================================

class CdpError(RuntimeError):
    pass


class Cdp:
    def __init__(self, ws_url, timeout=30.0):
        self.ws_url = ws_url
        self._timeout = timeout
        self.ws = websocket.create_connection(ws_url, timeout=timeout, suppress_origin=True)
        self.ws.settimeout(None)
        self._id = 0
        self._pending = {}
        self._plock = threading.Lock()
        self._slock = threading.Lock()
        self._handlers = {}
        self._hlock = threading.Lock()
        self._closed = False
        self._reader = threading.Thread(target=self._read_loop, name="cdp-reader", daemon=True)
        self._reader.start()

    # ---- events ----
    def on(self, method, fn):
        with self._hlock:
            self._handlers.setdefault(method, []).append(fn)

    def _dispatch(self, method, params):
        with self._hlock:
            fns = list(self._handlers.get(method, ())) + list(self._handlers.get("*", ()))
        for fn in fns:
            try:
                fn(params)
            except Exception:
                pass

    # ---- commands ----
    def send(self, method, params=None, timeout=None):
        if self._closed:
            raise CdpError("CDP connection closed")
        ev = threading.Event()
        box = {}
        with self._plock:
            self._id += 1
            mid = self._id
            self._pending[mid] = (ev, box)
        payload = {"id": mid, "method": method}
        if params:
            payload["params"] = params
        data = json.dumps(payload)
        try:
            with self._slock:
                self.ws.send(data)
        except Exception as exc:
            with self._plock:
                self._pending.pop(mid, None)
            raise CdpError(f"send {method} failed: {exc}")
        wait = self._timeout if timeout is None else timeout
        if not ev.wait(wait):
            with self._plock:
                self._pending.pop(mid, None)
            raise CdpError(f"timeout waiting for {method}")
        if "error" in box:
            err = box["error"]
            raise CdpError(f"{method}: {err.get('message')} (code {err.get('code')})")
        return box.get("result", {})

    def _read_loop(self):
        while not self._closed:
            try:
                raw = self.ws.recv()
            except Exception as exc:
                if not self._closed:
                    self._fail_all(exc)
                return
            if not raw:
                continue
            try:
                msg = json.loads(raw)
            except Exception:
                continue
            if "id" in msg:
                with self._plock:
                    item = self._pending.pop(msg["id"], None)
                if item:
                    ev, box = item
                    if "error" in msg:
                        box["error"] = msg["error"]
                    else:
                        box["result"] = msg.get("result", {})
                    ev.set()
            elif "method" in msg:
                self._dispatch(msg["method"], msg.get("params") or {})

    def _fail_all(self, exc):
        with self._plock:
            items = list(self._pending.values())
            self._pending.clear()
        for ev, box in items:
            box["error"] = {"message": str(exc), "code": -1}
            ev.set()

    def close(self):
        self._closed = True
        try:
            self.ws.close()
        except Exception:
            pass


class FrameGone(Exception):
    pass


class JsError(RuntimeError):
    pass


# ============================================================
# PAGE SESSION (frame context tracking + evaluate helpers)
# ============================================================

class PageSession:
    def __init__(self, cdp):
        self.cdp = cdp
        self.frame_ctx = {}
        self.ctx_frame = {}
        self.lock = threading.Lock()
        cdp.on("Runtime.executionContextCreated", self._ctx_created)
        cdp.on("Runtime.executionContextDestroyed", self._ctx_destroyed)
        cdp.on("Runtime.executionContextsCleared", self._ctxs_cleared)
        cdp.send("Runtime.enable")
        cdp.send("Page.enable")

    def _ctx_created(self, p):
        ctx = p.get("context") or {}
        aux = ctx.get("auxData") or {}
        if aux.get("isDefault"):
            fid = aux.get("frameId")
            cid = ctx.get("id")
            with self.lock:
                self.frame_ctx[fid] = cid
                self.ctx_frame[cid] = fid

    def _ctx_destroyed(self, p):
        cid = p.get("executionContextId")
        with self.lock:
            fid = self.ctx_frame.pop(cid, None)
            if fid is not None and self.frame_ctx.get(fid) == cid:
                self.frame_ctx.pop(fid, None)

    def _ctxs_cleared(self, _p):
        with self.lock:
            self.frame_ctx.clear()
            self.ctx_frame.clear()

    def frames(self):
        tree = self.cdp.send("Page.getFrameTree").get("frameTree") or {}
        out = []

        def walk(node):
            fr = node.get("frame") or {}
            out.append({
                "id": fr.get("id"),
                "parentId": fr.get("parentId"),
                "url": fr.get("url") or "",
                "name": fr.get("name") or "",
                "mime": fr.get("mimeType") or "",
            })
            for child in node.get("childFrames") or []:
                walk(child)

        walk(tree)
        return out

    def top_frame_id(self, timeout=5.0):
        end = time.time() + timeout
        while time.time() < end:
            try:
                fs = self.frames()
                if fs and fs[0].get("id"):
                    return fs[0]["id"]
            except CdpError:
                pass
            time.sleep(0.05)
        raise FrameGone("no frame tree")

    def context_for(self, frame_id, timeout=3.0):
        end = time.time() + timeout
        while time.time() < end:
            with self.lock:
                cid = self.frame_ctx.get(frame_id)
            if cid is not None:
                return cid
            time.sleep(0.05)
        return None

    def eval_in(self, frame_id, expression, timeout=15.0, await_promise=False):
        cid = self.context_for(frame_id, timeout=2.0)
        if cid is None:
            raise FrameGone(f"no execution context for frame {frame_id[:8] if frame_id else '?'}")
        try:
            res = self.cdp.send(
                "Runtime.evaluate",
                {
                    "expression": expression,
                    "contextId": cid,
                    "returnByValue": True,
                    "awaitPromise": bool(await_promise),
                    "userGesture": False,
                    "includeCommandLineAPI": False,
                },
                timeout=timeout,
            )
        except CdpError as exc:
            text = str(exc)
            if "Cannot find context" in text or "Execution context was destroyed" in text or "Inspected target navigated" in text:
                raise FrameGone(text)
            raise
        if "exceptionDetails" in res:
            ed = res["exceptionDetails"]
            desc = (ed.get("exception") or {}).get("description") or ed.get("text") or "JS exception"
            raise JsError(str(desc)[:400])
        return (res.get("result") or {}).get("value")

    def eval_top(self, expression, timeout=15.0, await_promise=False):
        return self.eval_in(self.top_frame_id(), expression, timeout=timeout, await_promise=await_promise)

    def eval_json(self, frame_id, expression, timeout=15.0):
        raw = self.eval_in(frame_id, expression, timeout=timeout)
        if raw is None:
            return None
        try:
            return json.loads(raw)
        except Exception:
            return None


# ============================================================
# STEALTH (minimal, attach-safe) + ON-PAGE EVENT PROBE
# ============================================================

STEALTH_JS = r"""
(function () {
  // 1. Remove WebDriver residue if a driver ever created it. Nothing else is touched:
  //    navigator, plugins, languages, console, Error and chrome.runtime stay native.
  var junk = ['__webdriver__', '__webdriver_evaluate', '__selenium_evaluate', '__webdriver_script_fn',
              '__driver_evaluate', '__selenium_unwrapped', '__$webdriverAsyncExecutor', '__webdriver_script_func',
              'callSelenium', '_selenium', '_Selenium_IDE_Recorder', '__fxdriver_evaluate', '__fxdriver_unwrapped'];
  for (var i = 0; i < junk.length; i++) { try { delete window[junk[i]]; } catch (e) {} }
  try {
    Object.keys(window).concat(Object.keys(document)).forEach(function (k) {
      if (/^\$?cdc_/.test(k) || /^__\$webdriver/.test(k)) {
        try { delete window[k]; } catch (e) {}
        try { delete document[k]; } catch (e) {}
      }
    });
  } catch (e) {}
  try { if (document.documentElement) document.documentElement.removeAttribute('webdriver'); } catch (e) {}

  // 2. WebGL: spoof only when a software renderer is exposed (VM/headless tell-tale).
  try {
    var c = document.createElement('canvas');
    var gl = c.getContext('webgl') || c.getContext('experimental-webgl');
    if (gl) {
      var ext = gl.getExtension('WEBGL_debug_renderer_info');
      if (ext) {
        var r = String(gl.getParameter(ext.UNMASKED_RENDERER_WEBGL) || '');
        if (/SwiftShader|llvmpipe|Software|Basic Render|Microsoft Basic/i.test(r)) {
          var gp = WebGLRenderingContext.prototype.getParameter;
          WebGLRenderingContext.prototype.getParameter = function (p) {
            if (p === 37445) return 'Google Inc. (Intel)';
            if (p === 37446) return 'ANGLE (Intel, Intel(R) UHD Graphics 630 Direct3D11 vs_5_0 ps_5_0, D3D11)';
            return gp.apply(this, arguments);
          };
          if (typeof WebGL2RenderingContext !== 'undefined') {
            var gp2 = WebGL2RenderingContext.prototype.getParameter;
            WebGL2RenderingContext.prototype.getParameter = function (p) {
              if (p === 37445) return 'Google Inc. (Intel)';
              if (p === 37446) return 'ANGLE (Intel, Intel(R) UHD Graphics 630 Direct3D11 vs_5_0 ps_5_0, D3D11)';
              return gp2.apply(this, arguments);
            };
          }
        }
      }
    }
  } catch (e) {}
})();
"""

PROBE_JS = r"""
(function () {
  if (window.__badrProbe) return;
  var p = window.__badrProbe = {
    t0: Date.now(), moves: 0, trustedMoves: 0, downs: 0, ups: 0, clicks: 0, dblclicks: 0,
    keys: 0, keyups: 0, keypress: 0, wheels: 0, scrolls: 0, inputs: 0, focusin: 0,
    pointer: 0, touch: 0, untrusted: 0, lastMoveT: 0, gaps: []
  };
  function mark(e) { if (!e.isTrusted) p.untrusted++; }
  window.addEventListener('mousemove', function (e) {
    p.moves++; mark(e); if (e.isTrusted) p.trustedMoves++;
    var n = performance.now();
    if (p.lastMoveT) {
      var g = n - p.lastMoveT;
      if (g < 1500) { p.gaps.push(Math.round(g * 10) / 10); if (p.gaps.length > 800) p.gaps.shift(); }
    }
    p.lastMoveT = n;
  }, true);
  window.addEventListener('mousedown', function (e) { p.downs++; mark(e); }, true);
  window.addEventListener('mouseup', function (e) { p.ups++; mark(e); }, true);
  window.addEventListener('click', function (e) { p.clicks++; if (e.detail >= 2) p.dblclicks++; mark(e); }, true);
  window.addEventListener('dblclick', function (e) { mark(e); }, true);
  window.addEventListener('keydown', function (e) { p.keys++; mark(e); }, true);
  window.addEventListener('keyup', function (e) { p.keyups++; mark(e); }, true);
  window.addEventListener('keypress', function (e) { p.keypress++; mark(e); }, true);
  window.addEventListener('wheel', function (e) { p.wheels++; mark(e); }, { capture: true, passive: true });
  window.addEventListener('scroll', function (e) { p.scrolls++; }, { capture: true, passive: true });
  window.addEventListener('input', function (e) { p.inputs++; mark(e); }, true);
  window.addEventListener('focusin', function (e) { p.focusin++; }, true);
  window.addEventListener('pointermove', function (e) { p.pointer++; mark(e); }, true);
  window.addEventListener('touchstart', function (e) { p.touch++; }, { capture: true, passive: true });
})();
"""

PROBE_READ_JS = r"""
(function () {
  var p = window.__badrProbe;
  if (!p) return JSON.stringify(null);
  var g = p.gaps || [];
  var s = 0, mx = 0, mn = 1e9;
  for (var i = 0; i < g.length; i++) { s += g[i]; if (g[i] > mx) mx = g[i]; if (g[i] < mn) mn = g[i]; }
  var mean = g.length ? s / g.length : 0;
  var v = 0;
  for (var j = 0; j < g.length; j++) v += Math.pow(g[j] - mean, 2);
  return JSON.stringify({
    href: location.href, moves: p.moves, trustedMoves: p.trustedMoves, untrusted: p.untrusted,
    downs: p.downs, ups: p.ups, clicks: p.clicks, dblclicks: p.dblclicks,
    keys: p.keys, keyups: p.keyups, keypress: p.keypress, inputs: p.inputs,
    wheels: p.wheels, scrolls: p.scrolls, focusin: p.focusin, pointer: p.pointer, touch: p.touch,
    gapN: g.length, gapMean: Math.round(mean * 100) / 100, gapMin: g.length ? mn : 0, gapMax: mx,
    gapSD: g.length > 1 ? Math.round(Math.sqrt(v / (g.length - 1)) * 100) / 100 : 0,
    sinceStartMs: Date.now() - p.t0
  });
})()
"""


def inject_everywhere(sess, source):
    """Add script to future documents (all frames) and run it in the live frames now."""
    ident = None
    try:
        res = sess.cdp.send("Page.addScriptToEvaluateOnNewDocument", {"source": source})
        ident = res.get("identifier")
    except Exception as exc:
        tp(f"  [WARN] addScriptToEvaluateOnNewDocument failed: {exc}")
    for frame in sess.frames():
        try:
            sess.eval_in(frame["id"], source, timeout=5)
        except Exception:
            pass
    return ident


# ============================================================
# NETWORK MONITOR (real-time via CDP events)
# ============================================================

REDACT_HEADERS = {"cookie", "set-cookie", "authorization", "proxy-authorization", "x-csrf-token"}


def redact_headers(headers):
    out = {}
    for k, v in (headers or {}).items():
        out[k] = "<redacted>" if k.lower() in REDACT_HEADERS else (str(v)[:200])
    return out


class NetMonitor:
    BLOCK_PATTERNS = [
        ("f5_reject", re.compile(r"request(ed)?\s+(url\s+)?(was\s+)?rejected", re.I)),
        ("f5_support_id", re.compile(r"support\s+id\s+is\s*:?\s*(?:&lt;|<)?\s*(\d{6,})", re.I)),
        ("captcha", re.compile(r"captcha|are you a robot|human verification", re.I)),
        ("access_denied", re.compile(r"access denied|403 forbidden|request blocked", re.I)),
    ]

    def __init__(self, cdp, enabled=True, live=True, verbose=False):
        self.cdp = cdp
        self.enabled = enabled
        self.live = live
        self.verbose = verbose
        self.lock = threading.RLock()
        self.requests = {}
        self.rows = []
        self.tspd = []
        self.navs = []
        self.errors = []
        self.blocked = []
        self.count = 0
        self.t0 = time.time()
        self._q = queue.Queue()
        self._worker = None
        if enabled:
            self._wire()
            self._worker = threading.Thread(target=self._body_loop, name="net-body", daemon=True)
            self._worker.start()

    # ---- helpers ----
    def _now(self):
        return datetime.now().strftime("%H:%M:%S.%f")[:-3]

    def _short_url(self, url):
        url = url or ""
        for pre in ("https://badr.douane.gov.ma:40444", "https://badr.douane.gov.ma"):
            if url.startswith(pre):
                url = url[len(pre):]
        return url[:140]

    def _say(self, text):
        if self.live:
            tp(text)

    # ---- wiring ----
    def _wire(self):
        c = self.cdp
        c.on("Network.requestWillBeSent", self._on_request)
        c.on("Network.responseReceived", self._on_response)
        c.on("Network.loadingFinished", self._on_finished)
        c.on("Network.loadingFailed", self._on_failed)
        c.on("Page.frameNavigated", self._on_frame_nav)
        c.on("Page.navigatedWithinDocument", self._on_same_doc_nav)
        c.send("Network.enable", {
            "maxTotalBufferSize": 32 * 1024 * 1024,
            "maxResourceBufferSize": 8 * 1024 * 1024,
            "maxPostDataSize": 1024 * 1024,
        })

    def _on_request(self, p):
        req = p.get("request") or {}
        rid = p.get("requestId")
        url = req.get("url") or ""
        rtype = p.get("type") or ""
        row = {
            "requestId": rid,
            "t0": time.time(),
            "method": req.get("method") or "GET",
            "url": url,
            "type": rtype,
            "initiator": (p.get("initiator") or {}).get("type"),
            "headers": redact_headers(req.get("headers")),
            "postData": (req.get("postData") or "")[:400] or None,
        }
        with self.lock:
            self.requests[rid] = row
            self.count += 1
            if "/TSPD/" in url:
                self.tspd.append({"t": iso(), "method": row["method"], "url": url})
        if rtype == "Document" or "/TSPD/" in url or self.verbose:
            tag = "F5 " if "/TSPD/" in url else "   "
            self._say(f"  [net {self._now()}] {tag}--> {row['method']} {rtype or '?'} {self._short_url(url)}")

    def _on_response(self, p):
        resp = p.get("response") or {}
        rid = p.get("requestId")
        status = resp.get("status") or 0
        url = resp.get("url") or ""
        with self.lock:
            row = self.requests.get(rid)
            if row is None:
                row = self.requests[rid] = {"requestId": rid, "t0": time.time(), "url": url, "method": "?", "type": p.get("type") or ""}
            row.update({
                "status": status,
                "statusText": resp.get("statusText") or "",
                "mimeType": resp.get("mimeType") or "",
                "protocol": resp.get("protocol") or "",
                "fromDiskCache": bool(resp.get("fromDiskCache")),
                "fromServiceWorker": bool(resp.get("fromServiceWorker")),
                "respHeaders": redact_headers(resp.get("headers")),
                "tResp": time.time(),
            })
        if status >= 300 or row.get("type") == "Document" or self.verbose:
            ms = int((row.get("tResp", time.time()) - row.get("t0", time.time())) * 1000)
            self._say(f"  [net {self._now()}] <-- {status} {row.get('type') or '?'} {self._short_url(url)}  ({row.get('mimeType')}, {ms} ms)")

    def _interesting(self, row):
        if not row:
            return False
        url = row.get("url") or ""
        mime = (row.get("mimeType") or "").lower()
        status = row.get("status") or 0
        if status >= 300:
            return True
        if "/TSPD/" in url:
            return False  # scripts, not useful as text
        return ("html" in mime or "json" in mime or "text/" in mime or mime == "application/xhtml+xml")

    def _on_finished(self, p):
        rid = p.get("requestId")
        with self.lock:
            row = self.requests.get(rid)
            if row is None:
                return
            row["bytes"] = p.get("encodedDataLength")
            row["t1"] = time.time()
            interesting = self._interesting(row)
            if interesting:
                self.rows.append(row)
        if interesting:
            self._q.put(rid)

    def _on_failed(self, p):
        rid = p.get("requestId")
        err = p.get("errorText") or "unknown"
        with self.lock:
            row = self.requests.get(rid) or {"requestId": rid}
            row["error"] = err
            self.errors.append({"t": iso(), "url": row.get("url"), "error": err, "type": row.get("type")})
        if row.get("type") == "Document" or self.verbose:
            self._say(f"  [net {self._now()}] !!FAILED {self._short_url(row.get('url'))} {err}")

    def _on_frame_nav(self, p):
        fr = p.get("frame") or {}
        with self.lock:
            self.navs.append({"t": iso(), "frameId": fr.get("id"), "parentId": fr.get("parentId"), "url": fr.get("url"), "name": fr.get("name") or ""})
        self._say(f"  [nav {self._now()}] frame {str(fr.get('id'))[:8]} -> {self._short_url(fr.get('url'))}")

    def _on_same_doc_nav(self, p):
        self._say(f"  [nav {self._now()}] same-doc frame {str(p.get('frameId'))[:8]} -> {self._short_url(p.get('url'))}")

    # ---- response body scanning ----
    def _body_loop(self):
        while True:
            rid = self._q.get()
            try:
                res = self.cdp.send("Network.getResponseBody", {"requestId": rid}, timeout=10)
            except Exception:
                continue
            body = res.get("body") or ""
            if res.get("base64Encoded"):
                try:
                    body = base64.b64decode(body).decode("utf-8", "replace")
                except Exception:
                    body = ""
            body = body[:2_000_000]
            with self.lock:
                row = self.requests.get(rid)
                if row is None:
                    continue
                row["bodyLen"] = len(body)
                hits = [name for name, rx in self.BLOCK_PATTERNS if rx.search(body[:200000])]
                if hits:
                    sid = None
                    m = self.BLOCK_PATTERNS[1][1].search(body[:200000])
                    if m:
                        sid = m.group(1)
                    entry = {
                        "t": iso(),
                        "url": row.get("url"),
                        "status": row.get("status"),
                        "mimeType": row.get("mimeType"),
                        "signatures": hits,
                        "supportId": sid,
                        "snippet": re.sub(r"\s+", " ", body[:260]).strip(),
                    }
                    row["blocked"] = entry
                    self.blocked.append(entry)
                    self._say(f"  [net {self._now()}] ## BLOCK PAGE {row.get('status')} {self._short_url(row.get('url'))} sig={hits} supportId={sid}")

    # ---- summary ----
    def summary(self):
        with self.lock:
            docs = [r for r in self.requests.values() if r.get("type") == "Document"]
            key_rows = []
            for r in self.requests.values():
                u = r.get("url") or ""
                if "menu.xhtml" in u and "codeFonctionnalite" in u:
                    key_rows.append({
                        "ts": iso(),
                        "method": r.get("method"),
                        "url": u,
                        "status": r.get("status"),
                        "mimeType": r.get("mimeType"),
                        "bytes": r.get("bytes"),
                        "blocked": bool(r.get("blocked")),
                        "supportId": (r.get("blocked") or {}).get("supportId"),
                    })
            return {
                "total_requests": self.count,
                "documents": [{"url": r.get("url"), "status": r.get("status"), "mimeType": r.get("mimeType"), "error": r.get("error")} for r in docs],
                "menu_xhtml": key_rows,
                "tspd_requests": list(self.tspd),
                "tspd_count": len(self.tspd),
                "blocked_pages": list(self.blocked),
                "failed": list(self.errors),
                "frame_navigations": list(self.navs),
            }


# ============================================================
# DOM FINDER JS / FRAME INFO JS / ENV JS
# ============================================================

FINDER_JS = r"""
(function (spec) {
  function norm(s) {
    return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/\s+/g, ' ').trim().toLowerCase();
  }
  function vis(el) {
    try {
      var cs = getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden' || cs.visibility === 'collapse') return false;
      if (parseFloat(cs.opacity) === 0) return false;
      var r = el.getBoundingClientRect();
      return r.width > 1 && r.height > 1;
    } catch (e) { return false; }
  }
  function topPoint(el) {
    var r = el.getBoundingClientRect();
    var x = r.left + r.width / 2, y = r.top + r.height / 2;
    var win = window;
    try {
      while (win.frameElement) {
        var fe = win.frameElement;
        var fr = fe.getBoundingClientRect();
        x += fr.left + fe.clientLeft;
        y += fr.top + fe.clientTop;
        win = win.parent;
      }
    } catch (e) { return { x: null, y: null }; }
    return { x: x, y: y };
  }
  function desc(e) {
    if (!e) return null;
    return e.tagName + (e.id ? '#' + e.id : '') + (e.className && typeof e.className === 'string'
      ? '.' + e.className.split(/\s+/).slice(0, 3).join('.') : '');
  }
  var el = null, how = null;
  if (spec.id) {
    var byId = document.getElementById(spec.id);
    if (byId && vis(byId)) { el = byId; how = 'id'; }
  }
  if (!el && spec.text) {
    var wanted = norm(spec.text);
    var pool = document.querySelectorAll(spec.pool || 'a, button, h3, span, li');
    var best = null, bestScore = -1;
    for (var i = 0; i < pool.length; i++) {
      var cand = pool[i];
      var t = norm(cand.innerText || cand.textContent || '');
      if (!t || t.length > wanted.length + 40) continue;
      if (t.indexOf(wanted) < 0) continue;
      if (!vis(cand)) continue;
      var score = 200 - t.length;
      var tag = cand.tagName;
      if (tag === 'A') score += 60;
      if (tag === 'H3') score += 40;
      if (cand.className && /ui-menuitem-link|ui-panelmenu-header/.test(String(cand.className))) score += 50;
      if (spec.underHeader) {
        var pnl = cand.closest ? cand.closest('.ui-panelmenu-panel') : null;
        if (pnl) {
          var h = pnl.querySelector('h3.ui-panelmenu-header');
          var ht = h ? norm(h.innerText) : '';
          if (ht.indexOf(norm(spec.underHeader)) < 0) continue;
          score += 30;
        }
      }
      if (score > bestScore) { bestScore = score; best = cand; }
    }
    el = best; how = el ? 'text' : null;
  }
  if (!el) return JSON.stringify({ found: false, href: location.href, name: window.name || '' });
  var clickEl = el;
  var anc = el.closest ? el.closest('a, button, h3.ui-panelmenu-header, [role="menuitem"]') : null;
  if (anc && (anc.tagName === 'A' || anc.tagName === 'BUTTON' || anc.tagName === 'H3')) clickEl = anc;
  var r = clickEl.getBoundingClientRect();
  var cx = r.left + r.width / 2, cy = r.top + r.height / 2;
  var tp = topPoint(clickEl);
  var hit = document.elementFromPoint(cx, cy);
  var anchor = clickEl.closest ? clickEl.closest('a') : null;
  function hits(e) {
    return !!(hit && (hit === e || e.contains(hit) || (anchor && hit === anchor) || (anchor && anchor.contains(hit))));
  }
  var hitOk = hits(clickEl);
  var hitPoint = null;
  if (!hitOk) {
    var offs = [[0, -r.height * 0.28], [0, r.height * 0.28], [-r.width * 0.28, 0], [r.width * 0.28, 0],
                [-r.width * 0.28, -r.height * 0.28], [r.width * 0.28, -r.height * 0.28],
                [-r.width * 0.28, r.height * 0.28], [r.width * 0.28, r.height * 0.28]];
    for (var k = 0; k < offs.length; k++) {
      var hx = cx + offs[k][0], hy = cy + offs[k][1];
      var he = document.elementFromPoint(hx, hy);
      if (he && (he === clickEl || clickEl.contains(he) || (anchor && (he === anchor || anchor.contains(he))))) {
        hitPoint = [hx, hy];
        break;
      }
    }
  }
  var out = {
    found: true, how: how, frameHref: location.href, frameName: window.name || '',
    tag: clickEl.tagName, id: clickEl.id || '', cls: String(clickEl.className || ''),
    text: norm(clickEl.innerText).slice(0, 90), matchedTag: el.tagName,
    rect: [r.left, r.top, r.width, r.height], cx: cx, cy: cy,
    topx: tp.x, topy: tp.y, vp: [innerWidth, innerHeight],
    inViewport: (cx >= 0 && cy >= 0 && cx < innerWidth && cy < innerHeight),
    visible: vis(clickEl), hitOk: hitOk, hitDesc: desc(hit), hitPoint: hitPoint,
    titleAttr: clickEl.getAttribute ? (clickEl.getAttribute('title') || '') : ''
  };
  var hdr = clickEl.closest ? clickEl.closest('h3.ui-panelmenu-header') : null;
  if (hdr) {
    out.header = true;
    out.ariaExpanded = hdr.getAttribute('aria-expanded');
    var pd = hdr.nextElementSibling;
    if (pd) {
      var ps = getComputedStyle(pd);
      out.panel = {
        id: pd.id || '', display: ps.display, cls: String(pd.className || ''),
        visible: ps.display !== 'none' && pd.getBoundingClientRect().height > 2
      };
    }
  }
  try {
    var panel2000 = document.getElementById('_2000');
    if (panel2000) {
      var s2000 = getComputedStyle(panel2000);
      out.panelVisible = s2000.display !== 'none' && panel2000.getBoundingClientRect().height > 2;
    }
  } catch (e) {}
  return JSON.stringify(out);
})(__SPEC__)
"""

FRAME_INFO_JS = r"""
(function () {
  var d = document;
  var body = d.body;
  var text = body ? String(body.innerText || '').replace(/\s+/g, ' ').trim() : '';
  var html = d.documentElement ? d.documentElement.innerHTML : '';
  var m = html.match(/support ID is:\s*(?:&lt;|<)?\s*(\d{6,})/i);
  var msgs = [];
  try {
    var nodes = d.querySelectorAll('.ui-messages-error-detail,.ui-messages-info-detail,.ui-messages-warn-detail,.ui-message-error,li[role="alert"]');
    for (var i = 0; i < nodes.length && i < 12; i++) msgs.push(String(nodes[i].innerText || '').trim().slice(0, 220));
  } catch (e) {}
  var forms = [];
  try {
    var fs = d.querySelectorAll('form');
    for (var j = 0; j < fs.length && j < 6; j++) forms.push({ id: fs[j].id || '', action: fs[j].getAttribute('action') || '' });
  } catch (e) {}
  return JSON.stringify({
    href: location.href, name: window.name || '', title: d.title || '', ready: d.readyState,
    visibility: d.visibilityState, hasFocus: d.hasFocus ? d.hasFocus() : null,
    text: text.slice(0, 320),
    inputs: d.querySelectorAll('input:not([type=hidden]),textarea,select').length,
    forms: forms, messages: msgs,
    rejected: /request rejected|requested URL was rejected/i.test((d.title || '') + ' ' + text),
    supportId: m ? m[1] : null
  });
})()
"""

ENV_JS = r"""
(function () {
  var n = navigator;
  var out = {};
  out.userAgent = n.userAgent;
  out.platform = n.platform;
  out.language = n.language;
  out.languages = Array.prototype.slice.call(n.languages || []);
  out.webdriver = (typeof n.webdriver === 'undefined') ? '<undefined>' : n.webdriver;
  out.webdriverOwnProp = Object.prototype.hasOwnProperty.call(n, 'webdriver');
  try {
    var d = Object.getOwnPropertyDescriptor(Navigator.prototype, 'webdriver');
    out.webdriverGetterNative = d && d.get ? /\[native code\]/.test(String(d.get)) : null;
  } catch (e) { out.webdriverGetterNative = null; }
  out.shadowedNavProps = Object.getOwnPropertyNames(n).filter(function (k) {
    return ['webdriver', 'languages', 'language', 'plugins', 'platform', 'userAgent', 'hardwareConcurrency', 'deviceMemory', 'connection', 'vendor'].indexOf(k) >= 0;
  });
  try { out.plugins = n.plugins ? n.plugins.length : -1; } catch (e) { out.plugins = -1; }
  try { out.mimeTypes = n.mimeTypes ? n.mimeTypes.length : -1; } catch (e) { out.mimeTypes = -1; }
  out.hardwareConcurrency = n.hardwareConcurrency;
  out.deviceMemory = (typeof n.deviceMemory === 'undefined') ? null : n.deviceMemory;
  out.maxTouchPoints = n.maxTouchPoints;
  out.cookieEnabled = n.cookieEnabled;
  out.pdfViewerEnabled = (typeof n.pdfViewerEnabled === 'undefined') ? null : n.pdfViewerEnabled;
  out.connection = n.connection ? { effectiveType: n.connection.effectiveType, rtt: n.connection.rtt, downlink: n.connection.downlink, saveData: n.connection.saveData } : null;
  out.chromeKeys = (window.chrome && typeof window.chrome === 'object') ? Object.keys(window.chrome) : null;
  out.chromeRuntime = (window.chrome && window.chrome.runtime) ? Object.keys(window.chrome.runtime) : null;
  out.outer = [window.outerWidth, window.outerHeight];
  out.inner = [window.innerWidth, window.innerHeight];
  out.screen = [screen.width, screen.height, screen.availWidth, screen.availHeight];
  out.dpr = window.devicePixelRatio;
  out.tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
  out.locale = Intl.DateTimeFormat().resolvedOptions().locale;
  out.uaData = n.userAgentData ? { brands: n.userAgentData.brands, mobile: n.userAgentData.mobile, platform: n.userAgentData.platform } : null;
  out.hasFocus = document.hasFocus();
  out.visibility = document.visibilityState;
  out.cdc = Object.keys(window).concat(Object.keys(document)).filter(function (k) {
    return /cdc_|^\$wdc_|__webdriver|__selenium|__driver_evaluate|__playwright|_phantom/i.test(k);
  });
  try {
    var c = document.createElement('canvas');
    var gl = c.getContext('webgl') || c.getContext('experimental-webgl');
    if (gl) {
      var e = gl.getExtension('WEBGL_debug_renderer_info');
      out.webgl = e ? [gl.getParameter(e.UNMASKED_VENDOR_WEBGL), gl.getParameter(e.UNMASKED_RENDERER_WEBGL)] : 'no-ext';
      out.webglRenderer = gl.getParameter(gl.RENDERER);
    } else { out.webgl = 'none'; }
  } catch (e) { out.webgl = 'err:' + e; }
  return JSON.stringify(out);
})()
"""

SCROLL_INTO_VIEW_JS = r"""
(function (spec) {
  function norm(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ').trim().toLowerCase(); }
  var el = null;
  if (spec.id) el = document.getElementById(spec.id);
  if (!el && spec.text) {
    var wanted = norm(spec.text);
    var pool = document.querySelectorAll(spec.pool || 'a, h3, button');
    for (var i = 0; i < pool.length; i++) {
      var t = norm(pool[i].innerText || '');
      if (t && t.indexOf(wanted) >= 0 && t.length <= wanted.length + 40) { el = pool[i]; break; }
    }
  }
  if (!el) return JSON.stringify({ ok: false });
  try { el.scrollIntoView({ block: 'center', inline: 'nearest' }); return JSON.stringify({ ok: true }); }
  catch (e) { return JSON.stringify({ ok: false, err: String(e) }); }
})(__SPEC__)
"""


# ============================================================
# FIND / FRAME HELPERS
# ============================================================

def frame_info(sess, frame_id):
    try:
        raw = sess.eval_in(frame_id, FRAME_INFO_JS, timeout=6)
    except Exception:
        return None
    if not raw:
        return None
    try:
        info = json.loads(raw)
    except Exception:
        return None
    info["frameId"] = frame_id
    return info


def find_target(sess, spec):
    """Search every frame (top first) for the element described by spec."""
    frames = sess.frames()
    results = []
    for frame in frames:
        fid = frame["id"]
        try:
            raw = sess.eval_in(fid, FINDER_JS.replace("__SPEC__", json.dumps(spec)), timeout=8)
        except (FrameGone, JsError, CdpError):
            continue
        if not raw:
            continue
        try:
            desc = json.loads(raw)
        except Exception:
            continue
        desc["frameId"] = fid
        desc["frameName"] = desc.get("frameName") or frame.get("name") or ""
        results.append(desc)
        if desc.get("found") and desc.get("visible"):
            return desc, results
    return None, results


def find_all_matches(sess, spec):
    frames = sess.frames()
    out = []
    for frame in frames:
        fid = frame["id"]
        try:
            raw = sess.eval_in(fid, FINDER_JS.replace("__SPEC__", json.dumps(spec)), timeout=8)
        except (FrameGone, JsError, CdpError):
            continue
        if not raw:
            continue
        try:
            d = json.loads(raw)
        except Exception:
            continue
        d["frameId"] = fid
        out.append(d)
    return out


def wait_until(predicate, timeout=10.0, interval=0.25, label=""):
    end = time.time() + timeout
    last_exc = None
    while time.time() < end:
        try:
            if predicate():
                return True
        except Exception as exc:
            last_exc = exc
        time.sleep(interval * random.uniform(0.85, 1.2))
    if last_exc:
        tp(f"  [WARN] wait_until({label}) last error: {last_exc}")
    return False


# ============================================================
# HUMAN INPUT ENGINE (CDP-native, trusted events)
# ============================================================

# Physical key codes for a French AZERTY layout: event.code differs from event.key.
AZERTY_CODE = {
    "a": "KeyQ", "z": "KeyW", "e": "KeyE", "r": "KeyR", "t": "KeyT", "y": "KeyY",
    "u": "KeyU", "i": "KeyI", "o": "KeyO", "p": "KeyP", "q": "KeyA", "s": "KeyS",
    "d": "KeyD", "f": "KeyF", "g": "KeyG", "h": "KeyH", "j": "KeyJ", "k": "KeyK",
    "l": "KeyL", "m": "KeySemicolon", "w": "KeyZ", "x": "KeyX", "c": "KeyC",
    "v": "KeyV", "b": "KeyB", "n": "KeyN",
}

VK_PUNCT = {
    ";": 186, ":": 186, "=": 187, "+": 187, ",": 188, "<": 188, "-": 189, "_": 189,
    ".": 190, ">": 190, "/": 191, "?": 191, "`": 192, "~": 192, "[": 219, "{": 219,
    "\\": 220, "|": 220, "]": 221, "}": 221, "'": 222, '"': 222, " ": 32,
}

PUNCT_CODE = {
    ";": "Semicolon", ":": "Semicolon", "=": "Equal", "+": "Equal", ",": "Comma",
    "<": "Comma", "-": "Minus", "_": "Minus", ".": "Period", ">": "Period",
    "/": "Slash", "?": "Slash", "`": "Backquote", "~": "Backquote", "[": "BracketLeft",
    "{": "BracketLeft", "\\": "Backslash", "|": "Backslash", "]": "BracketRight",
    "}": "BracketRight", "'": "Quote", '"': "Quote", " ": "Space",
    "!": "Digit1", "@": "Digit2", "#": "Digit3", "$": "Digit4", "%": "Digit5",
    "^": "Digit6", "&": "Digit7", "*": "Digit8", "(": "Digit9", ")": "Digit0",
}

SHIFTED_SYMBOLS = set('~!@#$%^&*()_+{}|:"<>?')

NAMED_KEYS = {
    "Tab": {"key": "Tab", "code": "Tab", "vk": 9, "text": None},
    "Enter": {"key": "Enter", "code": "Enter", "vk": 13, "text": "\r"},
    "Escape": {"key": "Escape", "code": "Escape", "vk": 27, "text": None},
    "Backspace": {"key": "Backspace", "code": "Backspace", "vk": 8, "text": None},
    "Delete": {"key": "Delete", "code": "Delete", "vk": 46, "text": None},
    "ArrowDown": {"key": "ArrowDown", "code": "ArrowDown", "vk": 40, "text": None},
    "ArrowUp": {"key": "ArrowUp", "code": "ArrowUp", "vk": 38, "text": None},
    "ArrowLeft": {"key": "ArrowLeft", "code": "ArrowLeft", "vk": 37, "text": None},
    "ArrowRight": {"key": "ArrowRight", "code": "ArrowRight", "vk": 39, "text": None},
    "Home": {"key": "Home", "code": "Home", "vk": 36, "text": None},
    "End": {"key": "End", "code": "End", "vk": 35, "text": None},
    "PageDown": {"key": "PageDown", "code": "PageDown", "vk": 34, "text": None},
    "PageUp": {"key": "PageUp", "code": "PageUp", "vk": 33, "text": None},
}

PROFILES = {
    "normal": {"speed": 1.00, "pre_click": (0.06, 0.18), "think": (0.25, 0.90), "arrival": (1.6, 4.5)},
    "careful": {"speed": 1.30, "pre_click": (0.10, 0.26), "think": (0.45, 1.30), "arrival": (2.4, 6.0)},
    "fast": {"speed": 0.75, "pre_click": (0.04, 0.11), "think": (0.15, 0.50), "arrival": (0.9, 2.4)},
}


class Human:
    """Trusted, human-paced mouse/keyboard input over CDP Input domain."""

    def __init__(self, sess, profile="normal", seed=None, azerty=None):
        self.sess = sess
        self.cdp = sess.cdp
        self.rng = random.Random(seed if seed is not None else time.time_ns())
        self.prof = dict(PROFILES.get(profile) or PROFILES["normal"])
        self.azerty = azerty if azerty is not None else self._detect_azerty()
        self._shift = False
        try:
            self.cdp.send("Page.bringToFront", timeout=5)
        except Exception:
            pass
        try:
            self.vp = json.loads(self.sess.eval_top("JSON.stringify([innerWidth, innerHeight])", timeout=5))
        except Exception:
            self.vp = [1280, 720]
        # Resting cursor: lower-right third, the usual place a hand leaves the mouse.
        self.x = float(self.vp[0] * self.rng.uniform(0.55, 0.88))
        self.y = float(self.vp[1] * self.rng.uniform(0.62, 0.92))
        self.events_sent = 0

    def _detect_azerty(self):
        try:
            lang = str(self.sess.eval_top("navigator.language || ''", timeout=5) or "")
            return lang.lower().startswith("fr")
        except Exception:
            return True

    # ---- low level ----
    def _mouse(self, kind, x, y, buttons=0, button="none", click_count=0, modifiers=0):
        vpw, vph = self.vp
        x = max(1.0, min(vpw - 2.0, float(x)))
        y = max(1.0, min(vph - 2.0, float(y)))
        self.cdp.send("Input.dispatchMouseEvent", {
            "type": kind,
            "x": round(x, 2),
            "y": round(y, 2),
            "button": button,
            "buttons": buttons,
            "clickCount": click_count,
            "modifiers": modifiers,
            "pointerType": "mouse",
            "timestamp": time.time(),
        })
        self.events_sent += 1

    def _wheel_event(self, x, y, dx, dy):
        self.cdp.send("Input.dispatchMouseEvent", {
            "type": "mouseWheel",
            "x": round(float(x), 2),
            "y": round(float(y), 2),
            "deltaX": round(float(dx), 2),
            "deltaY": round(float(dy), 2),
            "pointerType": "mouse",
            "timestamp": time.time(),
        })
        self.events_sent += 1

    # ---- movement ----
    @staticmethod
    def _min_jerk(t):
        return t * t * t * (t * (t * 6.0 - 15.0) + 10.0)

    def move_to(self, tx, ty, reason=""):
        vpw, vph = self.vp
        tx = max(2.0, min(vpw - 3.0, float(tx)))
        ty = max(2.0, min(vph - 3.0, float(ty)))
        sx, sy = self.x, self.y
        dx, dy = tx - sx, ty - sy
        dist = math.hypot(dx, dy)
        if dist < 2.0:
            self._tiny_adjust(tx, ty)
            return

        # Fitts' law: T = a + b * log2(D / W + 1), W ~ 38 px target width
        id_ = math.log2(dist / 38.0 + 1.0)
        dur = (0.09 + 0.115 * id_) * self.prof["speed"] * self.rng.uniform(0.85, 1.25)
        dur = min(1.25, max(0.14, dur))
        interval = self.rng.uniform(0.0085, 0.0155)
        steps = max(6, int(dur / interval))
        ux, uy = dx / dist, dy / dist
        px, py = -uy, ux

        # curved control points + occasional overshoot
        bend1 = self.rng.gauss(0.0, 0.10) * dist
        bend2 = self.rng.gauss(0.0, 0.08) * dist
        f1 = self.rng.uniform(0.22, 0.40)
        f2 = self.rng.uniform(0.60, 0.80)
        c1 = (sx + dx * f1 + px * bend1, sy + dy * f1 + py * bend1)
        c2 = (sx + dx * f2 + px * bend2, sy + dy * f2 + py * bend2)

        overshoot = (self.rng.random() < 0.16 and dist > 60.0)
        ex, ey = tx, ty
        if overshoot:
            ov = self.rng.uniform(6.0, 22.0)
            ex, ey = tx + ux * ov, ty + uy * ov

        phase = self.rng.uniform(0.0, math.tau)
        omega = self.rng.uniform(2.0, 5.0)
        last = time.time()
        for i in range(1, steps + 1):
            t = i / steps
            e = self._min_jerk(t)
            # cubic Bezier on the eased parameter
            mt = 1.0 - e
            bx = (mt ** 3) * sx + 3 * (mt ** 2) * e * c1[0] + 3 * mt * (e ** 2) * c2[0] + (e ** 3) * ex
            by = (mt ** 3) * sy + 3 * (mt ** 2) * e * c1[1] + 3 * mt * (e ** 2) * c2[1] + (e ** 3) * ey
            # tremor + slow sway
            bx += math.sin(phase + omega * t * 2.2) * 0.9 + self.rng.gauss(0.0, 0.45)
            by += math.cos(phase + omega * t * 1.7) * 0.8 + self.rng.gauss(0.0, 0.45)
            bx = max(1.5, min(vpw - 2.5, bx))
            by = max(1.5, min(vph - 2.5, by))
            self._mouse("mouseMoved", bx, by, 0, "none", 0)
            self.x, self.y = bx, by
            iv = interval * self.rng.uniform(0.72, 1.35)
            if self.rng.random() < 0.02:
                iv += self.rng.uniform(0.02, 0.06)
            last += iv
            delay = last - time.time()
            if delay > 0:
                time.sleep(delay)

        if overshoot:
            self._correct_to(tx, ty)

    def _correct_to(self, tx, ty):
        sx, sy = self.x, self.y
        steps = max(3, int(min(7, math.hypot(tx - sx, ty - sy) / 3.0) + 2))
        for i in range(1, steps + 1):
            e = self._min_jerk(i / steps)
            bx = sx + (tx - sx) * e + self.rng.gauss(0, 0.35)
            by = sy + (ty - sy) * e + self.rng.gauss(0, 0.35)
            self._mouse("mouseMoved", bx, by, 0, "none", 0)
            self.x, self.y = bx, by
            time.sleep(self.rng.uniform(0.008, 0.018))

    def _tiny_adjust(self, tx, ty):
        for _ in range(self.rng.randint(1, 3)):
            self._mouse("mouseMoved", tx + self.rng.uniform(-1.2, 1.2), ty + self.rng.uniform(-1.0, 1.0), 0, "none", 0)
            time.sleep(self.rng.uniform(0.012, 0.04))

    def hover(self, x, y, dwell=None):
        if dwell is None:
            dwell = self.rng.uniform(*self.prof["pre_click"])
        end = time.time() + dwell
        while time.time() < end:
            self._mouse("mouseMoved", x + self.rng.uniform(-1.3, 1.3), y + self.rng.uniform(-1.1, 1.1), 0, "none", 0)
            time.sleep(self.rng.uniform(0.012, 0.045))

    def click_at(self, x, y, button="left"):
        self._mouse("mouseMoved", x, y, 0, "none", 0)
        time.sleep(self.rng.uniform(0.03, 0.09))
        self._mouse("mousePressed", x, y, 1, button, 1)
        time.sleep(self.rng.uniform(0.055, 0.125))
        rx, ry = x, y
        if self.rng.random() < 0.30:
            rx += self.rng.uniform(-1.0, 1.0)
            ry += self.rng.uniform(-1.0, 1.0)
        self._mouse("mouseReleased", rx, ry, 0, button, 1)
        self.x, self.y = rx, ry

    # ---- wheel ----
    def wheel(self, delta, x=None, y=None):
        """Scroll by delta px (negative = up) in human wheel notches at (x, y) or the cursor."""
        wx = self.x if x is None else x
        wy = self.y if y is None else y
        remaining = float(delta)
        if abs(remaining) < 1:
            return
        sign = 1.0 if remaining > 0 else -1.0
        if self.rng.random() < 0.10:
            # occasional initial flick in the wrong direction
            self._wheel_event(wx, wy, 0, -sign * self.rng.uniform(30, 70))
            time.sleep(self.rng.uniform(0.04, 0.1))
        while abs(remaining) > 1:
            step = min(abs(remaining), self.rng.uniform(96.0, 124.0)) * sign
            self._wheel_event(wx + self.rng.uniform(-3, 3), wy + self.rng.uniform(-3, 3), 0, step)
            remaining -= step
            time.sleep(self.rng.uniform(0.055, 0.16))

    # ---- keyboard ----
    def _keyinfo(self, ch):
        out = {}
        low = ch.lower()
        if ch.isascii() and ch.isalpha():
            out["vk"] = ord(ch.upper())
            out["code"] = AZERTY_CODE[low] if self.azerty else "Key" + ch.upper()
        elif ch.isdigit():
            out["vk"] = ord(ch)
            out["code"] = "Digit" + ch
        else:
            vk = VK_PUNCT.get(ch)
            code = PUNCT_CODE.get(ch)
            if vk:
                out["vk"] = vk
            if code:
                out["code"] = code
        return out

    def _needs_shift(self, ch):
        if ch.isascii() and ch.isalpha():
            return ch.isupper()
        if ch.isdigit():
            return bool(self.azerty)
        if ch == " ":
            return False
        return ch in SHIFTED_SYMBOLS

    def _mod_down(self, key, code, vk):
        self.cdp.send("Input.dispatchKeyEvent", {
            "type": "rawKeyDown", "key": key, "code": code,
            "windowsVirtualKeyCode": vk, "nativeVirtualKeyCode": vk,
            "modifiers": 8, "location": 1, "timestamp": time.time(),
        })
        self.events_sent += 1

    def _mod_up(self, key, code, vk):
        self.cdp.send("Input.dispatchKeyEvent", {
            "type": "keyUp", "key": key, "code": code,
            "windowsVirtualKeyCode": vk, "nativeVirtualKeyCode": vk,
            "modifiers": 0, "location": 1, "timestamp": time.time(),
        })
        self.events_sent += 1

    def _shift_down(self):
        if self._shift:
            return
        self._mod_down("Shift", "ShiftLeft", 16)
        self._shift = True
        time.sleep(self.rng.uniform(0.012, 0.038))

    def _shift_up(self):
        if not self._shift:
            return
        time.sleep(self.rng.uniform(0.010, 0.030))
        self._mod_up("Shift", "ShiftLeft", 16)
        self._shift = False

    def _key_char(self, ch):
        info = self._keyinfo(ch)
        mods = 8 if self._shift else 0
        down = {
            "type": "keyDown", "key": ch, "text": ch, "unmodifiedText": ch,
            "modifiers": mods, "timestamp": time.time(),
        }
        if info.get("code"):
            down["code"] = info["code"]
        if info.get("vk"):
            down["windowsVirtualKeyCode"] = info["vk"]
            down["nativeVirtualKeyCode"] = info["vk"]
        self.cdp.send("Input.dispatchKeyEvent", down)
        self.events_sent += 1
        time.sleep(self.rng.uniform(0.014, 0.045))
        up = {"type": "keyUp", "key": ch, "modifiers": mods, "timestamp": time.time()}
        if info.get("code"):
            up["code"] = info["code"]
        if info.get("vk"):
            up["windowsVirtualKeyCode"] = info["vk"]
            up["nativeVirtualKeyCode"] = info["vk"]
        self.cdp.send("Input.dispatchKeyEvent", up)
        self.events_sent += 1

    def press_key(self, name):
        spec = NAMED_KEYS.get(name)
        if not spec:
            raise ValueError(f"unknown key {name}")
        mods = 8 if self._shift else 0
        if spec.get("text"):
            down = {"type": "keyDown", "key": spec["key"], "code": spec["code"], "text": spec["text"],
                    "unmodifiedText": spec["text"], "windowsVirtualKeyCode": spec["vk"],
                    "nativeVirtualKeyCode": spec["vk"], "modifiers": mods, "timestamp": time.time()}
        else:
            down = {"type": "rawKeyDown", "key": spec["key"], "code": spec["code"],
                    "windowsVirtualKeyCode": spec["vk"], "nativeVirtualKeyCode": spec["vk"],
                    "modifiers": mods, "timestamp": time.time()}
        self.cdp.send("Input.dispatchKeyEvent", down)
        self.events_sent += 1
        time.sleep(self.rng.uniform(0.035, 0.095))
        self.cdp.send("Input.dispatchKeyEvent", {
            "type": "keyUp", "key": spec["key"], "code": spec["code"],
            "windowsVirtualKeyCode": spec["vk"], "nativeVirtualKeyCode": spec["vk"],
            "modifiers": mods, "timestamp": time.time(),
        })
        self.events_sent += 1

    def _ikd(self, ch):
        """Inter-key delay: log-normal base + bursts + hesitations + punctuation."""
        d = self.rng.lognormvariate(math.log(0.085), 0.40)
        r = self.rng.random()
        if r < 0.14:
            d *= self.rng.uniform(0.25, 0.45)       # digraph burst
        elif r < 0.24:
            d *= self.rng.uniform(1.6, 2.8)         # hesitation
        if ch in " .-_/@":
            d += self.rng.uniform(0.02, 0.09)
        return max(0.022, min(1.2, d)) * self.prof["speed"]

    def type_text(self, text, human_pauses=True):
        run = 0
        word_len = 0
        next_word_pause = self.rng.randint(4, 9)
        next_think = self.rng.randint(6, 12)
        i = 0
        while i < len(text):
            ch = text[i]
            if ch == "\n":
                self._shift_up()
                self.press_key("Enter")
                i += 1
                continue
            if ch == "\t":
                self._shift_up()
                self.press_key("Tab")
                i += 1
                continue
            need_shift = self._needs_shift(ch)
            if need_shift and not self._shift:
                self._shift_down()
            elif not need_shift and self._shift:
                self._shift_up()
            self._key_char(ch)
            i += 1
            if not human_pauses:
                continue
            time.sleep(self._ikd(ch))
            run += 1
            word_len += 1
            if ch == " " and word_len >= next_word_pause:
                time.sleep(self.rng.uniform(0.06, 0.22))
                word_len = 0
                next_word_pause = self.rng.randint(4, 9)
            if run >= next_think:
                time.sleep(self.rng.uniform(0.16, 0.55))
                run = 0
                next_think = self.rng.randint(6, 12)
                if self.rng.random() < 0.18:
                    time.sleep(self.rng.uniform(0.4, 1.2))
        self._shift_up()


# ============================================================
# HUMAN-DRIVEN PAGE ACTIONS
# ============================================================

def human_click_target(sess, human, spec, label, think_range=None, hover_range=(0.12, 0.32), detour=True):
    """Find spec across frames, move like a hand, hover, re-measure, trusted click."""
    desc, _ = find_target(sess, spec)
    if not desc:
        tp(f"  [FAIL] target not found: {label}")
        return None

    if not desc.get("inViewport"):
        tp(f"  [INFO] {label} outside viewport, scrolling into view")
        try:
            sess.eval_in(desc["frameId"], SCROLL_INTO_VIEW_JS.replace("__SPEC__", json.dumps(spec)), timeout=6)
        except Exception:
            pass
        time.sleep(human.rng.uniform(0.4, 0.9))
        desc, _ = find_target(sess, spec)
        if not desc:
            tp(f"  [FAIL] target lost after scroll: {label}")
            return None

    tx, ty = float(desc["topx"]), float(desc["topy"])
    if not desc.get("hitOk") and desc.get("hitPoint"):
        hx, hy = desc["hitPoint"]
        tx += hx - desc["cx"]
        ty += hy - desc["cy"]
        tp(f"  [INFO] {label}: centre covered by {desc.get('hitDesc')}, using hit point")

    # approach: sometimes drift through the menu first, like a hand on the way
    if detour and human.rng.random() < 0.45:
        wx = tx + human.rng.uniform(-180.0, 180.0)
        wy = ty + human.rng.uniform(70.0, 220.0)
        wx = min(max(wx, 20.0), human.vp[0] - 20.0)
        wy = min(max(wy, 20.0), human.vp[1] - 20.0)
        human.move_to(wx, wy)
        time.sleep(human.rng.uniform(0.15, 0.55))

    human.move_to(tx, ty)
    human.hover(tx, ty, dwell=human.rng.uniform(*hover_range))

    # last look: absorb any layout shift before pressing
    fresh, _ = find_target(sess, spec)
    if fresh and abs(fresh["topx"] - tx) < 30 and abs(fresh["topy"] - ty) < 30:
        ntx, nty = float(fresh["topx"]), float(fresh["topy"])
        if abs(ntx - tx) > 1.0 or abs(nty - ty) > 1.0:
            human.move_to(ntx, nty)
            human.hover(ntx, nty, dwell=human.rng.uniform(0.04, 0.10))
        tx, ty = ntx, nty

    if think_range:
        time.sleep(human.rng.uniform(*think_range))
    human.click_at(tx, ty)
    desc["clicked_at"] = [round(tx, 1), round(ty, 1)]
    return desc


def dedouanement_expanded(sess):
    desc, _ = find_target(sess, DEDOUANEMENT_SPEC)
    if desc and (desc.get("panelVisible") or (desc.get("panel") or {}).get("visible")):
        return True
    create, _ = find_target(sess, CREATE_SPEC)
    return bool(create)


def form_loaded_state(sess):
    """Return {'state': 'form'|'rejected'|'loading'|'absent', 'info': {...}}."""
    frames = sess.frames()
    if not frames:
        return {"state": "absent", "info": None}
    best = {"state": "absent", "info": None}
    for frame in frames:
        info = frame_info(sess, frame["id"])
        if not info:
            continue
        if info.get("rejected"):
            return {"state": "rejected", "info": info}
        href = info.get("href") or ""
        text = norm_text(info.get("text") or "")
        href_form = ("cf2001" in href) or ("ded_ajout" in href)
        fields = sum(1 for w in ("operateur", "bureau", "regime", "mode de creation") if w in text)
        text_form = ("creation d'une declaration" in text or "creation d une declaration" in text) and fields >= 2
        looks_like_form = href_form or text_form
        if looks_like_form and info.get("ready") == "complete" and info.get("inputs", 0) >= 2:
            return {"state": "form", "info": info}
        if looks_like_form:
            best = {"state": "loading", "info": info}
    return best


def wait_form_loaded(sess, timeout=25.0, interval=0.3):
    t0 = time.time()
    last = {"state": "absent", "info": None}
    while time.time() - t0 < timeout:
        try:
            last = form_loaded_state(sess)
        except (FrameGone, CdpError, JsError):
            last = {"state": "loading", "info": None}
        if last["state"] in ("form", "rejected"):
            return last
        time.sleep(interval * random.uniform(0.8, 1.25))
    return {"state": "timeout", "info": last.get("info")}


def wait_for_login(sess, timeout=240.0):
    t0 = time.time()
    last_note = 0.0
    while time.time() - t0 < timeout:
        try:
            desc, _ = find_target(sess, DEDOUANEMENT_SPEC)
            if desc:
                return True
        except Exception:
            pass
        if time.time() - last_note > 15:
            last_note = time.time()
            try:
                info = frame_info(sess, sess.top_frame_id())
                if info:
                    tp(f"  [wait] {info.get('href','')[:90]}  title={info.get('title','')[:50]!r}")
            except Exception:
                pass
        time.sleep(0.8)
    return False


def human_arrival(human):
    """After login: a person lands on the page, looks around, then starts."""
    lo, hi = human.prof["arrival"]
    duration = human.rng.uniform(lo, hi)
    end = time.time() + duration
    vpw, vph = human.vp
    while time.time() < end:
        choice = human.rng.choices(["move", "pause", "wheel"], weights=[6, 3, 1])[0]
        if choice == "move":
            human.move_to(human.rng.uniform(vpw * 0.3, vpw * 0.75), human.rng.uniform(vph * 0.2, vph * 0.6))
        elif choice == "wheel":
            human.wheel(human.rng.choice([1, -1]) * human.rng.uniform(60, 140))
        else:
            time.sleep(human.rng.uniform(0.3, 1.2))
    time.sleep(human.rng.uniform(0.4, 1.0))


# ============================================================
# DIAGNOSTICS / SNAPSHOTS
# ============================================================

def browser_environment(sess):
    top = sess.top_frame_id()
    raw = sess.eval_in(top, ENV_JS, timeout=10)
    try:
        return json.loads(raw) if raw else {}
    except Exception:
        return {}


def print_environment(env):
    print_section("BROWSER ENVIRONMENT (what the page can see)")
    flags = []
    wd = env.get("webdriver")
    if wd not in (False, None, "<undefined>") and wd is not True:
        flags.append(f"webdriver={wd}")
    if wd is True:
        flags.append("navigator.webdriver === true")
    if env.get("webdriverOwnProp"):
        flags.append("navigator.webdriver is an OWN property (patched)")
    if env.get("webdriverGetterNative") is False:
        flags.append("Navigator.prototype.webdriver getter is not native")
    if env.get("shadowedNavProps"):
        flags.append(f"navigator own props: {env['shadowedNavProps']}")
    if env.get("cdc"):
        flags.append(f"cdc residue: {env['cdc']}")
    for key in ("userAgent", "platform", "language", "languages", "plugins", "mimeTypes",
                "hardwareConcurrency", "deviceMemory", "maxTouchPoints", "pdfViewerEnabled",
                "chromeKeys", "chromeRuntime", "outer", "inner", "screen", "dpr", "tz", "locale",
                "uaData", "webgl", "hasFocus", "visibility", "connection"):
        tp(f"  {key}: {env.get(key)}")
    tp(f"  webdriver: {wd}   ownProp={env.get('webdriverOwnProp')}   nativeGetter={env.get('webdriverGetterNative')}")
    if flags:
        tp("  [FLAGS] " + " | ".join(flags))
    else:
        tp("  [OK] no obvious automation residue in this environment")


def print_probe(probe):
    print_section("PAGE EVENT PROBE (events actually delivered to the document)")
    if not probe:
        tp("  (probe not installed)")
        return
    for fid, p in probe.items():
        if not p:
            continue
        tp(f"  frame {str(fid)[:8]}  {str(p.get('href'))[:90]}")
        tp(f"    mousemove={p.get('moves')} trusted={p.get('trustedMoves')} untrusted={p.get('untrusted')} "
           f"mousedown={p.get('downs')} mouseup={p.get('ups')} click={p.get('clicks')} dblclick={p.get('dblclicks')}")
        tp(f"    keydown={p.get('keys')} keypress={p.get('keypress')} keyup={p.get('keyups')} input={p.get('inputs')} "
           f"wheel={p.get('wheels')} scroll={p.get('scrolls')} focusin={p.get('focusin')} pointermove={p.get('pointer')}")
        if p.get("gapN"):
            tp(f"    move gaps ms: n={p.get('gapN')} mean={p.get('gapMean')} sd={p.get('gapSD')} "
               f"min={p.get('gapMin')} max={p.get('gapMax')}")


def collect_probe(sess):
    out = {}
    for frame in sess.frames():
        try:
            raw = sess.eval_in(frame["id"], PROBE_READ_JS, timeout=6)
        except Exception:
            continue
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except Exception:
            continue
        if data:
            out[frame["id"]] = data
    return out


def capture_snapshot(sess, label, human=None):
    print_section(f"SNAPSHOT: {label}")
    tag = f"{stamp()}_{label}"
    data = {"label": label, "ts": iso(), "frames": [], "screenshot": None, "html": None, "rejected": False, "supportId": None}

    if human is not None and random.random() < 0.30:
        human.wheel(random.choice([-1, 1]) * random.randint(60, 140))

    for frame in sess.frames():
        info = frame_info(sess, frame["id"])
        if not info:
            continue
        info["frameId"] = frame["id"]
        info["parentId"] = frame.get("parentId")
        data["frames"].append(info)
        tp(f"  [{str(frame['id'])[:8]}] {str(info.get('href'))[:100]}")
        tp(f"      title={info.get('title')!r} ready={info.get('ready')} inputs={info.get('inputs')} rejected={info.get('rejected')} supportId={info.get('supportId')}")
        if info.get("messages"):
            tp(f"      messages: {info['messages'][:5]}")
        if info.get("rejected"):
            data["rejected"] = True
            data["supportId"] = info.get("supportId") or data["supportId"]

    try:
        shot = sess.cdp.send("Page.captureScreenshot", {"format": "png", "fromSurface": True, "captureBeyondViewport": False}, timeout=20)
        path = OUT_DIR / f"{tag}.png"
        path.write_bytes(base64.b64decode(shot["data"]))
        data["screenshot"] = str(path)
        tp(f"  [OK] screenshot: {path}")
    except Exception as exc:
        tp(f"  [WARN] screenshot failed: {exc}")

    try:
        html = sess.eval_top("document.documentElement ? document.documentElement.outerHTML : ''", timeout=10)
        path = OUT_DIR / f"{tag}.html"
        path.write_text(html or "", encoding="utf-8")
        data["html"] = str(path)
        tp(f"  [OK] html: {path} ({len(html or '')} chars)")
    except Exception as exc:
        tp(f"  [WARN] html failed: {exc}")

    return data


def print_waf_banner(info, net_summary=None):
    print_section("F5 / BIG-IP WAF REJECTED THE REQUEST")
    tp(f"  page title : {info.get('title') if info else None!r}")
    tp(f"  support ID : {info.get('supportId') if info else None}")
    tp(f"  frame href : {info.get('href') if info else None}")
    if info and info.get("text"):
        tp(f"  page text  : {info['text'][:220]!r}")
    rows = (net_summary or {}).get("menu_xhtml") or []
    if rows:
        r = rows[-1]
        tp(f"  request    : {r.get('method')} {r.get('url')}")
        tp(f"  status     : {r.get('status')} {r.get('mimeType') or ''} ({r.get('bytes')} bytes)")
    tp("  -> F5 answered the iframe navigation with its block page. The click and the")
    tp("     request were fine; the WAF refused to serve menu.xhtml to this session.")


# ============================================================
# TYPING SELF-TEST (optional)
# ============================================================

def typing_selftest(sess, human):
    """Click the first EDITABLE text input of the form, type one char, erase it.

    Disabled/readonly inputs are skipped: Chrome swallows mouse events on disabled
    form controls (no focus, no input events), which makes a naive self-test lie.
    """
    target = None
    for frame in sess.frames():
        info = frame_info(sess, frame["id"])
        if info and ("cf2001" in (info.get("href") or "") or "ded_ajout" in (info.get("href") or "")):
            target = frame["id"]
            break
    if target is None:
        return {"ok": False, "why": "form frame not found"}
    js = r"""
    (function () {
      var all = document.querySelectorAll('input.ui-autocomplete-input, input[type="text"], input[type="search"], textarea, input:not([type])');
      var skipped = [], chosen = null, why = '';
      for (var i = 0; i < all.length; i++) {
        var e = all[i], r = e.getBoundingClientRect(), cs = getComputedStyle(e);
        var bad = '';
        if (e.disabled || (e.closest && e.closest('fieldset[disabled]'))) bad = 'disabled';
        else if (e.readOnly) bad = 'readonly';
        else if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity) < 0.2) bad = 'hidden';
        else if (r.width < 8 || r.height < 8) bad = 'zero-size';
        else {
          var cx = r.left + r.width / 2, cy = r.top + r.height / 2;
          var hit = document.elementFromPoint(cx, cy);
          if (!hit || !(hit === e || e.contains(hit) || hit.contains(e))) bad = 'covered';
        }
        if (bad) { skipped.push((e.id || e.tagName) + ':' + bad); continue; }
        chosen = e; break;
      }
      if (!chosen) return JSON.stringify({ found: false, skipped: skipped });
      var rr = chosen.getBoundingClientRect();
      var x = rr.left + rr.width / 2, y = rr.top + rr.height / 2;
      var win = window, tx = x, ty = y;
      while (win.frameElement) {
        var fe = win.frameElement;
        var fr = fe.getBoundingClientRect();
        tx += fr.left + fe.clientLeft;
        ty += fr.top + fe.clientTop;
        win = win.parent;
      }
      return JSON.stringify({ found: true, id: chosen.id || '', topx: tx, topy: ty, cx: x, cy: y, orig: chosen.value, skipped: skipped, vp: [innerWidth, innerHeight] });
    })()
    """
    raw = sess.eval_in(target, js)
    d = json.loads(raw) if raw else {"found": False}
    if not d.get("found"):
        return {"ok": False, "why": "no editable input", "skipped": d.get("skipped")}
    human.move_to(d["topx"], d["topy"])
    human.hover(d["topx"], d["topy"])
    human.click_at(d["topx"], d["topy"])
    time.sleep(human.rng.uniform(0.2, 0.5))
    human.type_text("3")
    time.sleep(human.rng.uniform(0.25, 0.6))
    read_js = "(function(){var inp=document.getElementById(%s)||document.activeElement; var a=document.activeElement; return JSON.stringify({active_tag:a?a.tagName:'', active_id:a?a.id:'', focused: !!(a && a.id===%s), val: inp && inp.value!==undefined ? inp.value : null});})()" % (json.dumps(d.get("id") or ""), json.dumps(d.get("id") or ""))
    v1 = json.loads(sess.eval_in(target, read_js) or "{}")
    typed = (v1.get("val") or "") != (d.get("orig") or "")
    # clean up: erase exactly the typed chars, then Escape to close any suggestion panel
    n_back = max(1, len(v1.get("val") or "") - len(d.get("orig") or ""))
    for _ in range(min(n_back, 6)):
        human.press_key("Backspace")
        time.sleep(human.rng.uniform(0.09, 0.22))
    human.press_key("Escape")
    time.sleep(human.rng.uniform(0.15, 0.35))
    v2 = json.loads(sess.eval_in(target, read_js) or "{}")
    restored = (v2.get("val") or "") == (d.get("orig") or "")
    return {
        "ok": bool(v1.get("focused") and typed and restored),
        "input_id": d.get("id"),
        "skipped": d.get("skipped"),
        "point": [round(d["topx"], 1), round(d["topy"], 1)],
        "focused": v1.get("focused"),
        "typed_changed_value": typed,
        "restored": restored,
        "after_type": v1,
        "after_cleanup": v2,
    }


# ============================================================
# BROWSER LAUNCH (launch mode only)
# ============================================================

def launch_browser(port):
    import undetected_chromedriver as uc

    profile = OUT_DIR / "profile_chrome"
    profile.mkdir(exist_ok=True)
    opts = uc.ChromeOptions()
    opts.add_argument(f"--user-data-dir={profile}")
    opts.add_argument("--no-first-run")
    opts.add_argument("--no-default-browser-check")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--lang=fr-FR")
    opts.add_argument("--start-maximized")
    opts.add_experimental_option("excludeSwitches", ["enable-automation", "enable-logging"])
    opts.add_experimental_option("prefs", {
        "profile.default_content_setting_values.notifications": 2,
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "intl.accept_languages": "fr-FR,fr,en-US,en",
    })
    driver = uc.Chrome(options=opts)
    addr = ((driver.capabilities or {}).get("goog:chromeOptions") or {}).get("debuggerAddress") or ""
    if not addr:
        try:
            addr = f"127.0.0.1:{driver.service.port}"
        except Exception:
            addr = ""
    if not addr:
        raise RuntimeError("could not resolve the debugger address of the launched Chrome")
    return driver, addr


# ============================================================
# REPORT
# ============================================================

def save_report(report):
    path = OUT_DIR / f"report_{stamp()}.json"
    path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    tp(f"\n[OK] report saved: {path}")
    return path


# ============================================================
# MAIN
# ============================================================

def main(argv=None):
    parser = argparse.ArgumentParser(description="BADR browser diagnostic, human-emulation v3 (CDP-native)")
    parser.add_argument("--browser", choices=["chrome"], default="chrome")
    parser.add_argument("--launch", action="store_true", help="start Chrome (undetected-chromedriver) instead of attaching")
    parser.add_argument("--port", type=int, default=9222, help="remote debugging port (attach mode)")
    parser.add_argument("--profile", choices=list(PROFILES), default="normal", help="human timing profile")
    parser.add_argument("--seed", type=int, default=None, help="RNG seed (reproducible runs)")
    parser.add_argument("--stealth", choices=["minimal", "off"], default="minimal",
                        help="inject the minimal attach-safe patch (off = baseline A/B test)")
    parser.add_argument("--dry-run", action="store_true", help="inspect only, never click")
    parser.add_argument("--enable-click", action="store_true", help=argparse.SUPPRESS)  # v2 compat, no-op
    parser.add_argument("--yes", "-y", action="store_true", help="do not wait for ENTER before acting (already logged in)")
    parser.add_argument("--login-timeout", type=float, default=240.0)
    parser.add_argument("--form-timeout", type=float, default=25.0)
    parser.add_argument("--no-capture", action="store_true", help="disable network capture")
    parser.add_argument("--verbose-net", action="store_true", help="print every request/response")
    parser.add_argument("--test-typing", action="store_true", help="after the form loads, click the first input and type one char then erase it")
    parser.add_argument("--keyboard", choices=["auto", "azerty", "qwerty"], default="auto")
    parser.add_argument("--no-probe", action="store_true", help="do not install the on-page event probe")
    args = parser.parse_args(argv)

    print("=" * 64)
    print(" BADR diagnostic v3 -- CDP-native human input --", iso())
    print("=" * 64)

    cdp = None
    ui_driver = None
    sess = None
    net = None
    steps = []
    snapshots = []
    report = {"schema": "badr-diag-v3", "generated_at": iso(), "mode": "launch" if args.launch else "attach",
              "args": vars(args), "steps": steps, "snapshots": snapshots}

    def step(name, ok, detail=""):
        steps.append({"step": name, "ok": bool(ok), "detail": detail, "ts": iso()})
        tp(("  [OK] " if ok else "  [FAIL] ") + name + (f" -- {detail}" if detail else ""))

    try:
        # ---------- connect ----------
        if args.launch:
            ui_driver, addr = launch_browser(args.port)
            tp(f"[OK] Chrome launched, debugger address {addr}")
            target = pick_page_target(addr, prefer="douane")
            report["target"] = {"ws": target.get("webSocketDebuggerUrl"), "url": target.get("url"), "title": target.get("title")}
            cdp = Cdp(target["webSocketDebuggerUrl"])
            sess = PageSession(cdp)
            try:
                cdp.send("Page.navigate", {"url": BADR_URL})
                tp(f"[OK] navigated to {BADR_URL}")
            except Exception as exc:
                tp(f"[WARN] navigate failed: {exc}")
        else:
            if not port_is_open(args.port):
                raise RuntimeError(f"Nothing listens on 127.0.0.1:{args.port}. Start Chrome with the .bat first.")
            target = pick_page_target(f"127.0.0.1:{args.port}", prefer="douane")
            report["target"] = {"ws": target.get("webSocketDebuggerUrl"), "url": target.get("url"), "title": target.get("title")}
            tp(f"[OK] attaching to tab: {str(target.get('url'))[:110]}")
            cdp = Cdp(target["webSocketDebuggerUrl"])
            sess = PageSession(cdp)

        step("attach CDP to page target", True, str(target.get("url"))[:100])

        # ---------- capture + probes + stealth ----------
        net = NetMonitor(cdp, enabled=not args.no_capture, live=True, verbose=args.verbose_net)
        if net.enabled:
            tp("[OK] network capture active (CDP events)")

        if args.stealth == "minimal":
            inject_everywhere(sess, STEALTH_JS)
            tp("[OK] minimal stealth patch installed (cdc residue + WebGL software guard only)")
        else:
            tp("[INFO] stealth patch disabled (--stealth off)")

        if not args.no_probe:
            inject_everywhere(sess, PROBE_JS)
            tp("[OK] event probe installed in every frame")

        # ---------- environment ----------
        try:
            env = browser_environment(sess)
        except Exception as exc:
            env = {}
            tp(f"[WARN] environment probe failed: {exc}")
        report["environment"] = env
        print_environment(env)

        snapshots.append(capture_snapshot(sess, "before_login"))

        # ---------- wait for manual login ----------
        if not args.yes:
            tp("\nLog into BADR in the Chrome window (session is yours), land on the homepage,")
            tp("then press ENTER here...")
            try:
                input()
            except EOFError:
                pass

        tp("\n[INFO] waiting for the BADR homepage (DEDOUANEMENT menu)...")
        if not wait_for_login(sess, timeout=args.login_timeout):
            step("login detected", False, "DEDOUANEMENT menu never appeared")
            snapshots.append(capture_snapshot(sess, "login_timeout"))
            report["network"] = net.summary()
            save_report(report)
            return 1
        step("login detected", True)

        human = Human(sess, profile=args.profile, seed=args.seed,
                      azerty=None if args.keyboard == "auto" else (args.keyboard == "azerty"))
        tp(f"[INFO] human profile={args.profile} azerty={human.azerty} viewport={human.vp}")
        human_arrival(human)

        snapshots.append(capture_snapshot(sess, "after_login", human))

        # ---------- DEDOUANEMENT ----------
        desc, _ = find_target(sess, DEDOUANEMENT_SPEC)
        if not desc:
            step("find DEDOUANEMENT menu", False)
            snapshots.append(capture_snapshot(sess, "menu_not_found"))
            report["network"] = net.summary()
            save_report(report)
            return 2

        if desc.get("panelVisible") or (desc.get("panel") or {}).get("visible"):
            step("DEDOUANEMENT already expanded", True)
        elif args.dry_run:
            step("DEDOUANEMENT found (dry-run, not clicked)", True, f"at {desc.get('topx')},{desc.get('topy')}")
        else:
            clicked = human_click_target(sess, human, DEDOUANEMENT_SPEC, "DEDOUANEMENT",
                                         think_range=(0.20, 0.65),
                                         hover_range=(0.12, 0.30))
            ok = clicked is not None and wait_until(lambda: dedouanement_expanded(sess), timeout=6.0, interval=0.25, label="menu expand")
            step("click DEDOUANEMENT", ok, f"clicked at {clicked.get('clicked_at') if clicked else None}")
            if not ok:
                snapshots.append(capture_snapshot(sess, "menu_expand_failed"))
                report["network"] = net.summary()
                save_report(report)
                return 2

        snapshots.append(capture_snapshot(sess, "after_menu", human))

        # ---------- CREER UNE DECLARATION ----------
        state = form_loaded_state(sess)
        if state["state"] == "form":
            step("declaration form already loaded (no click needed)", True, state["info"].get("href", "")[:90])
        elif args.dry_run:
            create, _ = find_target(sess, CREATE_SPEC)
            step("CREATE link found (dry-run, not clicked)", create is not None,
                 f"at {create.get('topx')},{create.get('topy')}" if create else "not found")
            snapshots.append(capture_snapshot(sess, "before_click_dryrun", human))
            report["network"] = net.summary()
            save_report(report)
            return 0 if create else 3
        else:
            clicked = human_click_target(sess, human, CREATE_SPEC, "Creer une declaration",
                                         think_range=(0.35, 0.95), hover_range=(0.15, 0.35))
            if clicked is None:
                step("find 'Creer une declaration' link", False)
                snapshots.append(capture_snapshot(sess, "create_link_not_found"))
                report["network"] = net.summary()
                save_report(report)
                return 3
            step("click 'Creer une declaration'", True, f"clicked at {clicked.get('clicked_at')} title={clicked.get('titleAttr','')[:80]}")

            res = wait_form_loaded(sess, timeout=args.form_timeout)
            if res["state"] == "rejected":
                step("declaration form loaded", False, "F5 block page returned")
                snapshots.append(capture_snapshot(sess, "waf_rejected"))
                summary = net.summary() if net else None
                print_waf_banner(res.get("info") or {}, summary)
                report["network"] = summary
                report["waf_rejected"] = res.get("info")
                save_report(report)
                return 4
            if res["state"] != "form":
                step("declaration form loaded", False, f"state={res['state']}")
                snapshots.append(capture_snapshot(sess, "form_not_loaded"))
                report["network"] = net.summary()
                save_report(report)
                return 5
            step("declaration form loaded", True, str((res.get("info") or {}).get("href"))[:100])

        snapshots.append(capture_snapshot(sess, "declaration_form", human))

        # ---------- optional typing self-test ----------
        if args.test_typing and not args.dry_run:
            try:
                tres = typing_selftest(sess, human)
            except Exception as exc:
                tres = {"ok": False, "why": str(exc)}
            report["typing_selftest"] = tres
            step("typing self-test", bool(tres.get("ok")), json.dumps(tres, ensure_ascii=False)[:200])

        # ---------- final telemetry ----------
        probe = collect_probe(sess)
        report["probe"] = probe
        print_probe(probe)

        summary = net.summary() if net else {"enabled": False}
        report["network"] = summary
        print_section("NETWORK SUMMARY")
        tp(f"  requests total : {summary.get('total_requests')}")
        tp(f"  TSPD requests  : {summary.get('tspd_count')}")
        for row in summary.get("menu_xhtml", []):
            tp(f"  menu.xhtml     : {row.get('status')} {row.get('mimeType')} {row.get('bytes')} bytes  blocked={row.get('blocked')} supportId={row.get('supportId')}  {row.get('url')}")
        for b in summary.get("blocked_pages", []):
            tp(f"  BLOCK PAGE     : {b.get('status')} {b.get('url')} sig={b.get('signatures')} supportId={b.get('supportId')}")
        for d in summary.get("documents", []):
            tp(f"  document       : {d.get('status')} {str(d.get('url'))[:110]}")

        report["finished_at"] = iso()
        save_report(report)
        print_section("DONE")
        tp("[OK] diagnostic completed: menu expanded, declaration form loaded.")
        tp("[INFO] browser left open; close it manually when finished.")
        return 0

    except KeyboardInterrupt:
        tp("\n[INFO] interrupted by user")
        return 130
    except Exception as exc:
        tp(f"\n[FATAL] {exc}")
        import traceback
        traceback.print_exc()
        report["error"] = f"{type(exc).__name__}: {exc}"
        try:
            report["steps"] = steps
            report["snapshots"] = snapshots
            save_report(report)
        except Exception:
            pass
        return 1
    finally:
        if cdp is not None:
            try:
                cdp.close()
            except Exception:
                pass
        # Deliberately do NOT quit the browser: the session and its cookies stay usable.


if __name__ == "__main__":
    sys.exit(main())
