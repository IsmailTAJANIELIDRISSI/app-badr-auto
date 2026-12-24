"""
human_stealth — couche de furtivité comportementale pour badr_login_test.py
===========================================================================
Rend l'automatisation Selenium/msedgedriver indiscernable d'un humain sur le BADR
(F5 TSPD/ASM et toute autre couche anti-bot), sans changer une seule donnée métier:
mêmes clics, mêmes champs, mêmes fichiers — seule la FAÇON de les produire change.

  * souris    : trajectoires courbes (minimum-jerk + Bézier), loi de Fitts, survol,
                durée d'appui réaliste, jamais de clic géométrique instantané;
  * clavier   : vraies touches physiques via CDP (keydown/keypress/keyup), codes
                cohérents avec la disposition Windows réelle (AZERTY/QWERTY via
                VkKeyScanW/MapVirtualKeyW), Shift/AltGr gérés, rythme log-normal
                avec rafales et hésitations;
  * champs    : .clear() humain (clic + Ctrl+A + Retour arrière), saisie caractère
                par caractère, focus cliqué comme un utilisateur;
  * fichiers  : clic humain sur « Choisir un fichier » + interception du dialogue
                natif (Page.fileChooserOpened) puis DOM.setFileInputFiles — le
                fichier arrive comme choisi à la souris, pas injecté en douce;
  * JS fallbacks du script (arguments[0].click(), radio.checked=true + dispatchEvent,
    select.value=..., textarea.value=...) : convertis en actions humaines
    (événements isTrusted=true) quand c'est possible, sinon comportement d'origine;
  * résidus   : window.cdc_* (msedgedriver), webdriver, marqueurs Selenium supprimés
                à chaque nouveau document/iframe (Page.addScriptToEvaluateOnNewDocument);
  * présence  : micro-mouvements d'occupation pendant les longues attentes, pause de
                « réaction » après chargement, défilement à la molette au lieu de
                scrollIntoView.

Tout échec de cette couche retombe automatiquement sur Selenium standard : elle ne
peut pas bloquer le workflow.

Réglages (variables d'environnement, toutes optionnelles) :
  HS_DISABLED=1   désactive complètement la couche (Selenium standard)
  HS_IDLE=0       désactive les micro-mouvements d'occupation
  HS_TYPOS=1      active de rares fautes de frappe corrigées (désactivé par défaut)
  HS_SPEED=1.0    multiplicateur de vitesse (0.7 plus rapide, 1.3 plus lent)
  HS_SCROLL=0     désactive le défilement à la molette (scrollIntoView d'origine)
  HS_VERBOSE=1    journalise chaque action humaine dans la console
"""
from __future__ import annotations

import atexit
import ctypes
import json
import math
import os
import random
import re
import sys
import threading
import time
import urllib.request

import websocket  # websocket-client

from selenium.common.exceptions import (
    ElementClickInterceptedException,
    NoSuchElementException,
    StaleElementReferenceException,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webdriver import WebDriver
from selenium.webdriver.remote.webelement import WebElement

try:  # messages console : ne jamais planter sur un caractère exotique
    sys.stdout.reconfigure(errors="replace")
except Exception:
    pass


# ============================================================
# RÉGLAGES
# ============================================================

def _flag(name, default=False):
    v = os.getenv(name)
    if v is None:
        return default
    return v.strip().lower() in ("1", "true", "yes", "oui", "on")


def _fenv(name, default):
    try:
        return float(os.getenv(name, "") or default)
    except ValueError:
        return default


_VERBOSE = _flag("HS_VERBOSE", False)


def _log(msg):
    if _VERBOSE:
        print(f"   [hs] {msg}")


# ============================================================
# SCRIPT ANTI-RÉSIDUS (injecté avant tout script de page)
# ============================================================

STEALTH_JS = r"""
(function () {
  'use strict';
  var junk = ['__webdriver__', '__webdriver_evaluate', '__selenium_evaluate', '__webdriver_script_fn',
    '__driver_evaluate', '__selenium_unwrapped', '__webdriver_script_func', '__$webdriverAsyncExecutor',
    'callSelenium', '_selenium', '_Selenium_IDE_Recorder', '__fxdriver_evaluate', '__fxdriver_unwrapped',
    'domAutomation', 'domAutomationController', '__lastWatirAlert', '__lastWatirConfirm',
    '__lastWatirPrompt', '_WEBDRIVER_ELEM_CACHE', '__webdriverFuncgeb', '__playwright__binding__',
    '__pw_manual', '__PW_inspect', '__nightmare', '_phantom', 'callPhantom', '__stopAllTimers',
    '__webdriver_script_fn', '__chrome_asyncScriptInfo', '__pwInitScripts', '__playwright_target__',
    '__playwright_binding__', '__pw_script_functions', '__pw_manual_binding'];
  for (var i = 0; i < junk.length; i++) { try { delete window[junk[i]]; } catch (e) {} }
  function scrub(obj) {
    try {
      var names = Object.getOwnPropertyNames(obj);
      for (var j = 0; j < names.length; j++) {
        var k = names[j];
        if (/^\$?cdc_/.test(k)) { try { delete obj[k]; } catch (e) {} }
      }
    } catch (e) {}
  }
  try { scrub(window); } catch (e) {}
  try { scrub(document); } catch (e) {}
  try { if (document.documentElement) { document.documentElement.removeAttribute('webdriver'); } } catch (e) {}
  try {
    var d = Object.getOwnPropertyDescriptor(Navigator.prototype, 'webdriver');
    if (d && d.get && d.get.call(navigator) === true) {
      var fakeGet = function get() { return false; };
      try { Object.defineProperty(fakeGet, 'name', { value: 'get webdriver', configurable: true }); } catch (e2) {}
      Object.defineProperty(Navigator.prototype, 'webdriver', {
        get: fakeGet, enumerable: d.enumerable, configurable: true
      });
      // Function.prototype.toString doit toujours répondre "[native code]" pour
      // le getter remplacé — sinon une page détecte le patch avec
      // /\[native code\]/.test(Navigator.prototype.__lookupGetter__('webdriver')).
      var nativeStr = Function.prototype.toString;
      var fakeToString = function toString() {
        if (this === fakeGet) return 'function get webdriver() { [native code] }';
        if (this === fakeToString) return 'function toString() { [native code] }';
        return nativeStr.apply(this, arguments);
      };
      Function.prototype.toString = fakeToString;
    }
  } catch (e) {}
  try {
    var again = function () { scrub(window); scrub(document); };
    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', again, true);
    }
    setTimeout(again, 0); setTimeout(again, 60); setTimeout(again, 400);
    window.addEventListener('load', again, true);
  } catch (e) {}
})();
"""


# ============================================================
# GÉOMÉTRIE / HIT-TEST (exécuté dans le frame courant via Selenium natif)
# ============================================================

_GEO_JS = r"""
var el = arguments[0];
var out = {ok: false};
try {
  var r = el.getBoundingClientRect();
  var cs = window.getComputedStyle(el);
  var tag = (el.tagName || '').toUpperCase();
  var type = (el.type || '').toLowerCase();
  var editableTypes = ['text', 'password', 'email', 'search', 'tel', 'url', 'number', ''];
  out = {
    ok: true,
    tag: tag, type: type,
    disabled: !!(el.disabled) || (el.getAttribute && el.getAttribute('aria-disabled') === 'true'),
    readOnly: !!(el.readOnly),
    editable: (tag === 'TEXTAREA') || (tag === 'INPUT' && editableTypes.indexOf(type) >= 0) || !!(el.isContentEditable),
    file: tag === 'INPUT' && type === 'file',
    checked: !!el.checked,
    w: r.width, h: r.height,
    left: r.left, top: r.top,
    lx: r.left + r.width / 2, ly: r.top + r.height / 2,
    vw: window.innerWidth, vh: window.innerHeight,
    styleOk: cs.display !== 'none' && cs.visibility !== 'hidden'
  };
  var tx = out.lx, ty = out.ly, win = window, depth = 0, outer = null;
  while (win.frameElement && depth < 8) {
    var fe = win.frameElement;
    var fr = fe.getBoundingClientRect();
    tx += fr.left + fe.clientLeft; ty += fr.top + fe.clientTop;
    outer = {left: fr.left, top: fr.top, w: fr.width, h: fr.height};
    win = win.parent; depth++;
  }
  out.tx = tx; out.ty = ty; out.depth = depth;
  if (outer) out.frame = outer;
  var frames = [], w2 = window;
  while (w2.frameElement && frames.length < 8) {
    var f2 = w2.frameElement;
    frames.push(f2.id || f2.name || '');
    w2 = w2.parent;
  }
  out.frames = frames;
  var top = document.elementFromPoint(out.lx, out.ly);
  out.hit = !!(top && (top === el || el.contains(top) || top.contains(el)));

  var cands = [];
  function add(node, label) {
    if (!node) return;
    try {
      var rr = node.getBoundingClientRect();
      if (rr.width < 4 || rr.height < 4) return;
      var lx = rr.left + rr.width / 2, ly = rr.top + rr.height / 2;
      var t2 = document.elementFromPoint(lx, ly);
      var hok = !!(t2 && (t2 === node || node.contains(t2) || t2.contains(node)));
      var txx = lx, tyy = ly, w3 = window, d3 = 0;
      while (w3.frameElement && d3 < 8) {
        var fe3 = w3.frameElement; var fr3 = fe3.getBoundingClientRect();
        txx += fr3.left + fe3.clientLeft; tyy += fr3.top + fe3.clientTop;
        w3 = w3.parent; d3++;
      }
      cands.push({label: label, lx: lx, ly: ly, tx: txx, ty: tyy, w: rr.width, h: rr.height, hit: hok});
    } catch (e) {}
  }
  add(el, 'el');
  var box = null;
  try {
    var wrap = el.closest ? el.closest('.ui-radiobutton, .ui-chkbox, .ui-selectbooleancheckbox') : null;
    if (wrap) box = wrap.querySelector('.ui-radiobutton-box, .ui-chkbox-box');
    if (!box && el.parentElement) {
      var sib = el.parentElement.nextElementSibling;
      if (sib && /(radiobutton|chkbox)-box/.test(sib.className || '')) box = sib;
    }
    if (!box && el.id) {
      var lb = document.querySelector('label[for="' + el.id.replace(/"/g, '\\"') + '"]');
      if (lb && lb.getBoundingClientRect().width >= 4) box = lb;
    }
  } catch (e) {}
  if (box && box !== el) add(box, 'box');
  if (el.parentElement && el.parentElement !== document.body) add(el.parentElement, 'parent');
  out.cands = cands;
} catch (e) { out = {ok: false, err: String(e)}; }
return JSON.stringify(out);
"""

# Point de clic : qui reçoit réellement le clic (cadre courant) ? Et ce receveur est-il un voile
# BlockUI / overlay (lui-même ou un ancêtre) ? Sert à distinguer « couvert par un voile » d'un
# simple décalage de géométrie, et à nommer le voile dans le journal.
_HIT_JS = r"""
function __badrDesc(e) {
  if (!e) return 'null';
  var c = String(e.className || '').trim().split(/\s+/).slice(0, 3).join('.');
  return (e.tagName || '').toLowerCase() + (e.id ? '#' + e.id : '') + (c ? '.' + c : '');
}
function __badrOv(e) {
  for (var n = e; n && n.nodeType === 1; n = n.parentElement) {
    var cn = ' ' + String(n.className || '') + ' ';
    if (cn.indexOf(' ui-blockui ') >= 0 || cn.indexOf(' ui-blockui-content ') >= 0 ||
        cn.indexOf(' ui-widget-overlay ') >= 0 || /blocker/i.test(n.id || '')) return n;
  }
  return null;
}
var e = document.elementFromPoint(arguments[0], arguments[1]);
return {d: __badrDesc(e), ov: !!__badrOv(e)};
"""

# Même chose dans le document RACINE (hab_index.xhtml) : au point top-level (tx, ty), le
# receveur doit être l'iframe (iframeMenu) ; s'il est un voile (.ui-blockui…), l'iframe est
# couverte par le BlockUI du parent (ex. viewBlock qui bloque layoutBodyScd).
_HIT_TOP_JS = r"""
(function () {
  function __badrDesc(e) {
    if (!e) return 'null';
    var c = String(e.className || '').trim().split(/\s+/).slice(0, 3).join('.');
    return (e.tagName || '').toLowerCase() + (e.id ? '#' + e.id : '') + (c ? '.' + c : '');
  }
  function __badrOv(e) {
    for (var n = e; n && n.nodeType === 1; n = n.parentElement) {
      var cn = ' ' + String(n.className || '') + ' ';
      if (cn.indexOf(' ui-blockui ') >= 0 || cn.indexOf(' ui-blockui-content ') >= 0 ||
          cn.indexOf(' ui-widget-overlay ') >= 0 || /blocker/i.test(n.id || '')) return n;
    }
    return null;
  }
  var e = document.elementFromPoint(__X__, __Y__);
  if (!e) return JSON.stringify({d: 'null', ov: false, f: false, fid: ''});
  var t = (e.tagName || '').toUpperCase();
  return JSON.stringify({d: __badrDesc(e), ov: !!__badrOv(e), f: (t === 'IFRAME' || t === 'FRAME'),
                         fid: (e.id || e.name || '')});
})()
"""

_UPLOAD_CANDS_JS = r"""
var el = arguments[0], out = [];
function add(node, label) {
  if (!node) return;
  try {
    var rr = node.getBoundingClientRect();
    if (rr.width < 4 || rr.height < 4) return;
    var lx = rr.left + rr.width / 2, ly = rr.top + rr.height / 2;
    var t2 = document.elementFromPoint(lx, ly);
    var hok = !!(t2 && (t2 === node || node.contains(t2) || t2.contains(node) ||
      (node.closest && t2.closest && node.closest('.ui-fileupload-choose') &&
       node.closest('.ui-fileupload-choose') === t2.closest('.ui-fileupload-choose'))));
    var txx = lx, tyy = ly, w3 = window, d3 = 0;
    while (w3.frameElement && d3 < 8) {
      var fe3 = w3.frameElement; var fr3 = fe3.getBoundingClientRect();
      txx += fr3.left + fe3.clientLeft; tyy += fr3.top + fe3.clientTop;
      w3 = w3.parent; d3++;
    }
    out.push({label: label, lx: lx, ly: ly, tx: txx, ty: tyy, w: rr.width, h: rr.height, hit: hok});
  } catch (e) {}
}
add(el, 'input');
try {
  var ch = el.closest ? el.closest('.ui-fileupload-choose') : null;
  if (ch) {
    add(ch, 'choose');
    var txt = ch.querySelector('.ui-button-text');
    if (txt) add(txt, 'choose-text');
  }
} catch (e) {}
try {
  /* PrimeFaces « legacy » (p:fileUpload + widgetVar) :
     <label class="ui-button fileinput-button"><input type="file" ...></label>
     L'input est souvent invisible (opacity:0 / font-size:200px) : le clic humain doit
     viser le label ou son texte. */
  var lb = el.closest ? el.closest('label') : null;
  if (!lb && el.labels && el.labels.length) lb = el.labels[0];
  if (!lb && el.closest) lb = el.closest('.fileinput-button');
  if (lb) {
    add(lb, 'label');
    var lt = lb.querySelector('.ui-button-text');
    if (lt) add(lt, 'label-text');
  }
} catch (e) {}
try { if (el.parentElement && el.parentElement !== document.body) add(el.parentElement, 'parent'); } catch (e) {}
try {
  var gp = el.parentElement && el.parentElement.parentElement;
  if (gp && gp !== document.body) add(gp, 'grandparent');
} catch (e) {}
return JSON.stringify(out);
"""


_TOGGLE_HALO_JS = r"""
var el = arguments[0], out = [];
function add(node, label) {
  if (!node) return;
  try {
    var rr = node.getBoundingClientRect();
    if (rr.width < 4 || rr.height < 4) return;
    var lx = rr.left + rr.width / 2, ly = rr.top + rr.height / 2;
    var t2 = document.elementFromPoint(lx, ly);
    var hok = !!(t2 && (t2 === node || node.contains(t2) || t2.contains(node)));
    var txx = lx, tyy = ly, w3 = window, d3 = 0;
    while (w3.frameElement && d3 < 8) {
      var fe3 = w3.frameElement; var fr3 = fe3.getBoundingClientRect();
      txx += fr3.left + fe3.clientLeft; tyy += fr3.top + fe3.clientTop;
      w3 = w3.parent; d3++;
    }
    out.push({label: label, lx: lx, ly: ly, tx: txx, ty: tyy, w: rr.width, h: rr.height, hit: hok});
  } catch (e) {}
}
try {
  var wrap = el.closest ? el.closest('.ui-radiobutton, .ui-chkbox, .ui-selectbooleancheckbox') : null;
  var box = wrap ? wrap.querySelector('.ui-radiobutton-box, .ui-chkbox-box') : null;
  if (!box && el.parentElement) {
    var sib = el.parentElement.nextElementSibling;
    if (sib && /(radiobutton|chkbox)-box/.test(sib.className || '')) box = sib;
  }
  if (box) add(box, 'box');
  if (el.id) {
    var lb = document.querySelector('label[for="' + el.id.replace(/"/g, '\\"') + '"]');
    if (lb) add(lb, 'label');
  }
  add(el.parentElement, 'parent');
  add(el, 'input');
} catch (e) {}
return JSON.stringify(out);
"""


# ============================================================
# TOUCHES / DISPOSITION CLAVIER WINDOWS
# ============================================================

# Code de scan (set 1) -> KeyboardEvent.code (nommage positions US, comme le navigateur)
SC_TO_CODE = {
    0x02: "Digit1", 0x03: "Digit2", 0x04: "Digit3", 0x05: "Digit4", 0x06: "Digit5",
    0x07: "Digit6", 0x08: "Digit7", 0x09: "Digit8", 0x0A: "Digit9", 0x0B: "Digit0",
    0x0C: "Minus", 0x0D: "Equal", 0x10: "KeyQ", 0x11: "KeyW", 0x12: "KeyE", 0x13: "KeyR",
    0x14: "KeyT", 0x15: "KeyY", 0x16: "KeyU", 0x17: "KeyI", 0x18: "KeyO", 0x19: "KeyP",
    0x1A: "BracketLeft", 0x1B: "BracketRight", 0x1E: "KeyA", 0x1F: "KeyS", 0x20: "KeyD",
    0x21: "KeyF", 0x22: "KeyG", 0x23: "KeyH", 0x24: "KeyJ", 0x25: "KeyK", 0x26: "KeyL",
    0x27: "Semicolon", 0x28: "Quote", 0x29: "Backquote", 0x2B: "Backslash", 0x2C: "KeyZ",
    0x2D: "KeyX", 0x2E: "KeyC", 0x2F: "KeyV", 0x30: "KeyB", 0x31: "KeyN", 0x32: "KeyM",
    0x33: "Comma", 0x34: "Period", 0x35: "Slash", 0x39: "Space", 0x56: "IntlBackslash",
}

# Touches nommées : nom -> (key, code, vk, text, location)
NAMED_KEYS = {
    "Backspace": ("Backspace", "Backspace", 8, None, 0),
    "Tab": ("Tab", "Tab", 9, None, 0),
    "Enter": ("Enter", "Enter", 13, "\r", 0),
    "Escape": ("Escape", "Escape", 27, None, 0),
    "Delete": ("Delete", "Delete", 46, None, 0),
    "Insert": ("Insert", "Insert", 45, None, 0),
    "Home": ("Home", "Home", 36, None, 0),
    "End": ("End", "End", 35, None, 0),
    "PageUp": ("PageUp", "PageUp", 33, None, 0),
    "PageDown": ("PageDown", "PageDown", 34, None, 0),
    "ArrowLeft": ("ArrowLeft", "ArrowLeft", 37, None, 0),
    "ArrowUp": ("ArrowUp", "ArrowUp", 38, None, 0),
    "ArrowRight": ("ArrowRight", "ArrowRight", 39, None, 0),
    "ArrowDown": ("ArrowDown", "ArrowDown", 40, None, 0),
    "Shift": ("Shift", "ShiftLeft", 16, None, 1),
    "Control": ("Control", "ControlLeft", 17, None, 1),
    "Alt": ("Alt", "AltLeft", 18, None, 1),
    "Meta": ("Meta", "MetaLeft", 91, None, 1),
    "CapsLock": ("CapsLock", "CapsLock", 20, None, 0),
    "F1": ("F1", "F1", 112, None, 0), "F2": ("F2", "F2", 113, None, 0),
    "F3": ("F3", "F3", 114, None, 0), "F4": ("F4", "F4", 115, None, 0),
    "F5": ("F5", "F5", 116, None, 0), "F6": ("F6", "F6", 117, None, 0),
    "F7": ("F7", "F7", 118, None, 0), "F8": ("F8", "F8", 119, None, 0),
    "F9": ("F9", "F9", 120, None, 0), "F10": ("F10", "F10", 121, None, 0),
    "F11": ("F11", "F11", 122, None, 0), "F12": ("F12", "F12", 123, None, 0),
}

# Constantes Selenium Keys -> nom de touche nommée / modificateur
SEL_MOD_KEYS = {
    "\ue008": "Shift",
    "\ue009": "Control",
    "\ue00a": "Alt",
    "\ue03d": "Meta",
    "\ue000": "__NULL__",
}
SEL_NAMED = {
    "\ue003": "Backspace",
    "\ue004": "Tab",
    "\ue006": "Enter",
    "\ue007": "Enter",
    "\ue00b": "__NONE__",   # PAUSE
    "\ue00c": "Escape",
    "\ue00d": "________SPACE",  # espace (traité comme caractère)
    "\ue00e": "PageUp",
    "\ue00f": "PageDown",
    "\ue010": "End",
    "\ue011": "Home",
    "\ue012": "ArrowLeft",
    "\ue013": "ArrowUp",
    "\ue014": "ArrowRight",
    "\ue015": "ArrowDown",
    "\ue016": "Insert",
    "\ue017": "Delete",
    "\ue001": "__NONE__",   # CANCEL
    "\ue002": "__NONE__",   # HELP
    "\ue005": "__NONE__",   # CLEAR
}
for _i in range(1, 13):
    try:
        SEL_NAMED[getattr(Keys, f"F{_i}")] = f"F{_i}"
    except AttributeError:
        pass

EDIT_COMMANDS = {"a": "selectAll", "c": "copy", "x": "cut", "v": "paste", "z": "undo", "y": "redo"}


class KeyLayout:
    """Traduit un caractère en touche physique réelle (VK + scan code Windows)."""

    def __init__(self):
        self.available = False
        self._cache = {}
        self.azerty = False
        self.name = "US (repli)"
        try:
            u = ctypes.windll.user32
            u.VkKeyScanW.argtypes = [ctypes.c_wchar]
            u.VkKeyScanW.restype = ctypes.c_short
            u.MapVirtualKeyW.argtypes = [ctypes.c_uint, ctypes.c_uint]
            u.MapVirtualKeyW.restype = ctypes.c_uint
            self._u = u
            self.available = True
            r = u.VkKeyScanW("a")
            vk = r & 0xFF
            sc = u.MapVirtualKeyW(vk, 0) & 0xFF if r != -1 else 0
            if vk == 0x41 and sc == 0x10:
                self.azerty = True
                self.name = "AZERTY (Windows fr-FR)"
            elif vk == 0x41 and sc == 0x1E:
                self.name = "QWERTY (Windows US)"
            else:
                self.name = f"Windows (scan 0x{sc:02X})"
        except Exception:
            self._u = None

    def key(self, ch):
        """dict(key, code, vk, shift, ctrl, alt) ou None si caractère non mappable."""
        info = self._cache.get(ch)
        if info is not None or ch in self._cache:
            return info
        info = None
        if ch == " ":
            info = {"key": " ", "code": "Space", "vk": 32, "shift": False, "ctrl": False, "alt": False}
        elif self.available:
            r = self._u.VkKeyScanW(ch)
            if r != -1:
                vk = r & 0xFF
                state = (r >> 8) & 0xFF
                sc = self._u.MapVirtualKeyW(vk, 0) & 0xFF
                code = SC_TO_CODE.get(sc)
                if code:
                    info = {"key": ch, "code": code, "vk": vk,
                            "shift": bool(state & 1), "ctrl": bool(state & 2), "alt": bool(state & 4)}
        if info is None and ch.isascii() and ch.isalpha():
            info = {"key": ch, "code": "Key" + ch.upper(), "vk": ord(ch.upper()),
                    "shift": ch.isupper(), "ctrl": False, "alt": False}
        if info is None and ch.isascii() and ch.isdigit():
            info = {"key": ch, "code": "Digit" + ch, "vk": ord(ch),
                    "shift": False, "ctrl": False, "alt": False}
        self._cache[ch] = info
        return info


_LAYOUT = None


def get_layout():
    global _LAYOUT
    if _LAYOUT is None:
        _LAYOUT = KeyLayout()
    return _LAYOUT


# ============================================================
# CLIENT CDP (websocket unique, thread lecteur, événements)
# ============================================================

class CdpError(RuntimeError):
    pass


class Cdp:
    def __init__(self, ws_url, timeout=20.0):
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
        self._reader = threading.Thread(target=self._read_loop, name="hs-cdp", daemon=True)
        self._reader.start()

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

    def send(self, method, params=None, timeout=None):
        if self._closed:
            raise CdpError("connexion CDP fermée")
        ev = threading.Event()
        box = {}
        with self._plock:
            self._id += 1
            mid = self._id
            self._pending[mid] = (ev, box)
        payload = {"id": mid, "method": method}
        if params:
            payload["params"] = params
        try:
            data = json.dumps(payload)
            with self._slock:
                self.ws.send(data)
        except Exception as exc:
            with self._plock:
                self._pending.pop(mid, None)
            raise CdpError(f"send {method}: {exc}")
        wait = self._timeout if timeout is None else timeout
        if not ev.wait(wait):
            with self._plock:
                self._pending.pop(mid, None)
            raise CdpError(f"timeout {method}")
        if "error" in box:
            err = box["error"]
            raise CdpError(f"{method}: {err.get('message')} ({err.get('code')})")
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


def list_targets(hostport):
    with urllib.request.urlopen(f"http://{hostport}/json/list", timeout=5) as resp:
        return json.loads(resp.read().decode("utf-8", "replace"))


def close_browser(debug_port, timeout=5.0):
    """Ferme proprement Edge (Browser.close via WebSocket navigateur) pour que le profil
    persistant ne soit pas marqué comme « planté » au prochain lancement. Ne lève jamais."""
    try:
        hostport = f"127.0.0.1:{int(debug_port)}"
        with urllib.request.urlopen(f"http://{hostport}/json/version", timeout=3) as resp:
            info = json.loads(resp.read().decode("utf-8", "replace"))
        ws_url = info.get("webSocketDebuggerUrl")
        if not ws_url:
            return False
        ws = websocket.create_connection(ws_url, timeout=timeout, suppress_origin=True)
        try:
            ws.send(json.dumps({"id": 1, "method": "Browser.close"}))
            end = time.time() + timeout
            while time.time() < end:
                try:
                    ws.settimeout(max(0.2, end - time.time()))
                    if ws.recv() is None:
                        break
                    break
                except Exception:
                    break
            return True
        finally:
            try:
                ws.close()
            except Exception:
                pass
    except Exception:
        return False


def pick_page_target(hostport, driver=None):
    targets = list_targets(hostport)
    pages = [t for t in targets if t.get("type") == "page" and t.get("webSocketDebuggerUrl")]
    if not pages:
        return None
    try:
        cur = driver.current_url if driver is not None else ""
    except Exception:
        cur = ""
    if cur:
        for t in pages:
            if (t.get("url") or "") == cur:
                return t
    for t in pages:
        u = t.get("url") or ""
        if not u.startswith(("devtools://", "chrome-extension://", "edge-extension://")):
            return t
    return pages[0]


# ============================================================
# HUMAIN : souris (min-jerk + Fitts) et clavier (touches physiques)
# ============================================================

class Human:
    def __init__(self, stealth):
        self.S = stealth
        self.cdp = stealth.cdp
        self.rng = random.Random()
        self.layout = get_layout()
        self.speed = max(0.4, min(2.5, _fenv("HS_SPEED", 1.0)))
        self.typos = _flag("HS_TYPOS", False)
        self.events_sent = 0
        vpw, vph = stealth._refresh_vp(force=True)
        self.x = float(vpw * self.rng.uniform(0.55, 0.88))
        self.y = float(vph * self.rng.uniform(0.62, 0.92))
        self._held = {"Shift": False, "Control": False, "Alt": False, "Meta": False}
        self._held_order = []
        self.typing = False

    # ---- helpers ----
    def viewport(self):
        return self.S._refresh_vp()

    def any_modifier_held(self):
        return any(self._held.values())

    def _mods_mask(self):
        m = 0
        if self._held["Shift"]:
            m |= 8
        if self._held["Control"]:
            m |= 2
        if self._held["Alt"]:
            m |= 1
        if self._held["Meta"]:
            m |= 4
        return m

    @staticmethod
    def _min_jerk(t):
        return t * t * t * (t * (t * 6.0 - 15.0) + 10.0)

    # ---- souris ----
    def _mouse(self, kind, x, y, buttons=0, button="none", click_count=0, modifiers=0):
        vpw, vph = self.viewport()
        x = max(1.0, min(vpw - 2.0, float(x)))
        y = max(1.0, min(vph - 2.0, float(y)))
        self.cdp.send("Input.dispatchMouseEvent", {
            "type": kind, "x": round(x, 2), "y": round(y, 2),
            "button": button, "buttons": buttons, "clickCount": click_count,
            "modifiers": modifiers, "pointerType": "mouse", "timestamp": time.time(),
        })
        self.events_sent += 1

    def _wheel_event(self, x, y, dx, dy):
        self.cdp.send("Input.dispatchMouseEvent", {
            "type": "mouseWheel", "x": round(float(x), 2), "y": round(float(y), 2),
            "deltaX": round(float(dx), 2), "deltaY": round(float(dy), 2),
            "pointerType": "mouse", "timestamp": time.time(),
        })
        self.events_sent += 1

    def _tiny_adjust(self, tx, ty):
        for _ in range(self.rng.randint(1, 3)):
            self._mouse("mouseMoved", tx + self.rng.uniform(-1.2, 1.2), ty + self.rng.uniform(-1.0, 1.0))
            time.sleep(self.rng.uniform(0.012, 0.04))

    def _correct_to(self, tx, ty):
        sx, sy = self.x, self.y
        steps = max(3, int(min(7, math.hypot(tx - sx, ty - sy) / 3.0) + 2))
        for i in range(1, steps + 1):
            e = self._min_jerk(i / steps)
            bx = sx + (tx - sx) * e + self.rng.gauss(0, 0.35)
            by = sy + (ty - sy) * e + self.rng.gauss(0, 0.35)
            self._mouse("mouseMoved", bx, by)
            self.x, self.y = bx, by
            time.sleep(self.rng.uniform(0.008, 0.018))

    def move_to(self, tx, ty):
        vpw, vph = self.viewport()
        tx = max(2.0, min(vpw - 3.0, float(tx)))
        ty = max(2.0, min(vph - 3.0, float(ty)))
        sx, sy = self.x, self.y
        dx, dy = tx - sx, ty - sy
        dist = math.hypot(dx, dy)
        if dist < 2.0:
            self._tiny_adjust(tx, ty)
            self.x, self.y = tx, ty
            return
        # Loi de Fitts : T = a + b*log2(D/W + 1), W ~ 38 px
        id_ = math.log2(dist / 38.0 + 1.0)
        dur = (0.09 + 0.115 * id_) * self.speed * self.rng.uniform(0.85, 1.25)
        dur = min(1.25, max(0.14, dur))
        interval = self.rng.uniform(0.0085, 0.0155) * max(0.8, self.speed)
        steps = max(6, int(dur / interval))
        ux, uy = dx / dist, dy / dist
        px, py = -uy, ux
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
            mt = 1.0 - e
            bx = (mt ** 3) * sx + 3 * (mt ** 2) * e * c1[0] + 3 * mt * (e ** 2) * c2[0] + (e ** 3) * ex
            by = (mt ** 3) * sy + 3 * (mt ** 2) * e * c1[1] + 3 * mt * (e ** 2) * c2[1] + (e ** 3) * ey
            bx += math.sin(phase + omega * t * 2.2) * 0.9 + self.rng.gauss(0.0, 0.45)
            by += math.cos(phase + omega * t * 1.7) * 0.8 + self.rng.gauss(0.0, 0.45)
            bx = max(1.5, min(vpw - 2.5, bx))
            by = max(1.5, min(vph - 2.5, by))
            self._mouse("mouseMoved", bx, by)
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
        self.x, self.y = tx, ty

    def hover(self, x, y, dwell=None):
        if dwell is None:
            dwell = self.rng.uniform(0.05, 0.17) * max(0.8, self.speed)
        end = time.time() + dwell
        while time.time() < end:
            self._mouse("mouseMoved", x + self.rng.uniform(-1.3, 1.3), y + self.rng.uniform(-1.1, 1.1))
            time.sleep(self.rng.uniform(0.012, 0.045))

    def click_at(self, x, y, button="left"):
        self._mouse("mouseMoved", x, y)
        time.sleep(self.rng.uniform(0.028, 0.085))
        self._mouse("mousePressed", x, y, 1, button, 1)
        time.sleep(self.rng.uniform(0.055, 0.125) * max(0.8, self.speed))
        rx, ry = x, y
        if self.rng.random() < 0.30:
            rx += self.rng.uniform(-1.0, 1.0)
            ry += self.rng.uniform(-1.0, 1.0)
            self._mouse("mouseMoved", rx, ry, 1, "none", 0)
        self._mouse("mouseReleased", rx, ry, 0, button, 1)
        self.x, self.y = rx, ry

    def wheel_notches(self, direction, x, y, notches=1):
        """direction +1 = descend (contenu monte), -1 = monte."""
        for _ in range(notches):
            step = direction * self.rng.uniform(96.0, 124.0)
            self._wheel_event(x + self.rng.uniform(-3, 3), y + self.rng.uniform(-3, 3), 0, step)
            time.sleep(self.rng.uniform(0.055, 0.16) * max(0.8, self.speed))

    # ---- clavier ----
    def _key_ev(self, type_, key, code=None, vk=None, text=None, modifiers=0,
                location=0, commands=None):
        p = {"type": type_, "key": key, "modifiers": int(modifiers), "timestamp": time.time()}
        if code:
            p["code"] = code
        if vk:
            p["windowsVirtualKeyCode"] = int(vk)
            p["nativeVirtualKeyCode"] = int(vk)
        if text is not None:
            p["text"] = text
            p["unmodifiedText"] = text
        if location:
            p["location"] = location
        if commands:
            p["commands"] = list(commands)
        self.cdp.send("Input.dispatchKeyEvent", p)
        self.events_sent += 1

    def press_mod(self, name):
        if self._held.get(name):
            return
        key, code, vk, _text, loc = NAMED_KEYS[name]
        self._key_ev("rawKeyDown", key, code, vk, modifiers=self._mods_mask(), location=loc)
        self._held[name] = True
        if name not in self._held_order:
            self._held_order.append(name)
        time.sleep(self.rng.uniform(0.012, 0.038))

    def release_mod(self, name):
        if not self._held.get(name):
            return
        time.sleep(self.rng.uniform(0.010, 0.030))
        self._held[name] = False
        if name in self._held_order:
            self._held_order.remove(name)
        key, code, vk, _text, loc = NAMED_KEYS[name]
        self._key_ev("keyUp", key, code, vk, modifiers=self._mods_mask(), location=loc)

    def release_all_mods(self):
        while self._held_order:
            self.release_mod(self._held_order[-1])

    def tap_named(self, name, extra_mods=()):
        if name in ("__NONE__", ""):
            return
        if name == "________SPACE":
            self._type_plain_char(" ")
            return
        key, code, vk, text, loc = NAMED_KEYS[name]
        mods = self._mods_mask()
        if text:
            self._key_ev("keyDown", key, code, vk, text=text, modifiers=mods, location=loc)
        else:
            self._key_ev("rawKeyDown", key, code, vk, modifiers=mods, location=loc)
        time.sleep(self.rng.uniform(0.016, 0.055) * max(0.8, self.speed))
        self._key_ev("keyUp", key, code, vk, modifiers=mods, location=loc)

    def select_all(self):
        """Ctrl+A humain (avec commande d'édition selectAll)."""
        self.press_mod("Control")
        time.sleep(self.rng.uniform(0.015, 0.045))
        info = self.layout.key("a") or {"key": "a", "code": "KeyA", "vk": 65}
        mods = self._mods_mask()
        self._key_ev("rawKeyDown", info["key"], info["code"], info["vk"], modifiers=mods,
                     commands=["selectAll"])
        time.sleep(self.rng.uniform(0.020, 0.050))
        self._key_ev("keyUp", info["key"], info["code"], info["vk"], modifiers=mods)
        time.sleep(self.rng.uniform(0.015, 0.040))
        self.release_mod("Control")

    def _type_plain_char(self, ch):
        info = self.layout.key(ch)
        if not info:
            mods = self._mods_mask()
            self._key_ev("keyDown", ch, None, None, text=ch, modifiers=mods)
            time.sleep(self.rng.uniform(0.012, 0.030))
            self._key_ev("keyUp", ch, None, None, modifiers=mods)
            return
        need_shift = info["shift"]
        if need_shift and not self._held["Shift"]:
            self.press_mod("Shift")
        elif not need_shift and self._held["Shift"]:
            self.release_mod("Shift")
        x_ctrl = info["ctrl"] and not self._held["Control"]
        x_alt = info["alt"] and not self._held["Alt"]
        if x_ctrl:
            self.press_mod("Control")
        if x_alt:
            self.press_mod("Alt")
        mods = self._mods_mask()
        self._key_ev("keyDown", ch, info["code"], info["vk"], text=ch, modifiers=mods)
        time.sleep(self.rng.uniform(0.010, 0.032) * max(0.8, self.speed))
        self._key_ev("keyUp", ch, info["code"], info["vk"], modifiers=mods)
        if x_alt:
            self.release_mod("Alt")
        if x_ctrl:
            self.release_mod("Control")

    def _type_delay(self, ch):
        rng = self.rng
        base = math.exp(rng.gauss(math.log(0.072), 0.40))  # médiane ~72 ms
        if rng.random() < 0.12:
            base *= rng.uniform(0.28, 0.52)          # rafale
        if rng.random() < 0.08:
            base *= rng.uniform(1.5, 2.6)            # hésitation
        if ch in " .,;:!?@-_/\\":
            base += rng.uniform(0.02, 0.09)
        base *= max(0.6, self.speed)
        if rng.random() < 0.045:
            time.sleep(rng.uniform(0.35, 1.1) * max(0.6, self.speed))
        time.sleep(max(0.018, min(0.9, base)))

    def type_text(self, text):
        """Tape `text` caractère par caractère, rythme humain."""
        rng = self.rng
        i, n = 0, len(text)
        self.typing = True
        try:
            self._type_text_loop(text)
        finally:
            self.typing = False

    def _type_text_loop(self, text):
        rng = self.rng
        i, n = 0, len(text)
        while i < n:
            ch = text[i]
            if ch in ("\n", "\r"):
                if self._held["Shift"]:
                    self.release_mod("Shift")
                self.tap_named("Enter")
                self._type_delay(" ")
                i += 1
                continue
            if ch == "\t":
                if self._held["Shift"]:
                    self.release_mod("Shift")
                self.tap_named("Tab")
                self._type_delay(" ")
                i += 1
                continue
            if self.typos and ch.isalpha() and i + 1 < n and rng.random() < 0.012:
                pool = "azertyuiopqsdfghjklmwxcvbn" if self.layout.azerty else "qwertyuiopasdfghjklzxcvbnm"
                wrong = rng.choice([c for c in pool if c != ch.lower()])
                if ch.isupper():
                    wrong = wrong.upper()
                self._type_plain_char(wrong)
                self._type_delay(wrong)
                self.tap_named("Backspace")
                self._type_delay(wrong)
            self._type_plain_char(ch)
            self._type_delay(ch)
            i += 1
        if self._held["Shift"]:
            self.release_mod("Shift")

    def _combo_key(self, ch, sticky):
        """Touche pressée avec modificateurs collants (Ctrl/Alt/Meta déjà enfoncés)."""
        info = self.layout.key(ch)
        mods = self._mods_mask()
        key = info["key"] if info else ch
        code = info["code"] if info else None
        vk = info["vk"] if info else None
        cmds = None
        if self._held["Control"] and not self._held["Alt"] and ch.lower() in EDIT_COMMANDS:
            cmds = [EDIT_COMMANDS[ch.lower()]]
        self._key_ev("rawKeyDown", key, code, vk, modifiers=mods, commands=cmds)
        time.sleep(self.rng.uniform(0.018, 0.050))
        self._key_ev("keyUp", key, code, vk, modifiers=mods)

    def send_keys_string(self, seq):
        """Traite une chaîne façon Selenium send_keys (codes \\ue0xx inclus)."""
        if not seq:
            return
        # Cas simple : texte pur sans code spécial
        if not any("\ue000" <= c <= "\uf8ff" for c in seq):
            self.type_text(seq)
            return
        i, n = 0, len(seq)
        while i < n:
            ch = seq[i]
            if ch in SEL_MOD_KEYS:
                name = SEL_MOD_KEYS[ch]
                if name == "__NULL__":
                    self.release_all_mods()
                else:
                    self.press_mod(name)
                i += 1
                continue
            name = SEL_NAMED.get(ch)
            if name:
                self.tap_named(name)
                i += 1
                continue
            if ord(ch) < 0x20 and ch not in ("\n", "\r", "\t"):
                i += 1
                continue
            if self._held["Control"] or self._held["Alt"] or self._held["Meta"]:
                self._combo_key(ch, list(self._held_order))
            else:
                self._type_plain_char(ch)
            self._type_delay(ch)
            i += 1
        self.release_all_mods()


# ============================================================
# MOTEUR FURTIF (état global, actions humaines, interception)
# ============================================================

class _FallbackBeforePace(Exception):
    """Action impossible → laisser Selenium standard faire (avec son pacing hp)."""


class _FallbackAfterPace(Exception):
    """Action impossible après le pacing hp → clic/saisie Selenium brut + check_page."""


class _OverlayBlocked(Exception):
    """Cible couverte par un voile (BlockUI « Traitement en cours… ») : le clic humain est
    différé puis annulé — jamais de clic Selenium au travers du voile."""


class _ClickObscured(Exception):
    """Cible géométriquement dans le cadre mais son point de clic est couvert par un autre
    élément (ex. en-tête position:fixed qui masque l'onglet après un défilement incomplet).
    Aucun repli Selenium brut : un clic à l'aveugle sur un onglet voisin a déjà déclenché
    une requête de section non voulue et un refus F5. `diag` nomme le receveur du point."""

    def __init__(self, diag=""):
        super().__init__(diag)
        self.diag = diag or ""


_RE_ARGCLICK = re.compile(r"^arguments\[0\]\.click\(\)\s*;?$")
_RE_GETID = re.compile(r"""getElementById\(\s*['"]([^'"]+)['"]\s*\)""")
_RE_SELECTVAL = re.compile(r"""select\.value\s*=\s*['"]([^'"]+)['"]""")
_RE_LABELTEXT = re.compile(r"""label\.textContent\s*=\s*['"]([^'"]+)['"]""")
_RE_TABQ = re.compile(r"""querySelector\(\s*['"]a\[href=["']([^"']+)["']\]['"]\s*\)""")

_S = None
_ORIG = {}
_HP = {}
_SCROLL_ENABLED = _flag("HS_SCROLL", True)


def _is_webelement(x):
    return isinstance(x, WebElement)


def _exec_native(drv, script, *args):
    fn = _ORIG.get("exec")
    if fn is None:
        fn = WebDriver.execute_script
    return fn(drv, script, *args)


class _Stealth:
    def __init__(self, driver, port):
        self.driver = driver
        self.port = port
        self.enabled = False
        self.installed = False
        self.lock = threading.RLock()
        self.tls = threading.local()
        self.cdp = None
        self.human = None
        self.rng = random.Random()
        self.stats = {"clicks": 0, "keys": 0, "clears": 0, "uploads": 0,
                      "scrolls": 0, "js_scripts": 0, "fallbacks": 0}
        self.last_action = 0.0
        self.last_load = 0.0
        self.last_nav = 0.0
        self._chooser_cond = threading.Condition()
        self._chooser = None
        self._vp = (1280, 800)
        self._vp_ts = 0.0
        self._warned = set()
        # Attente max d'un voile BlockUI (« Traitement en cours… ») avant d'annuler le clic.
        self.overlay_wait_s = max(0.0, _fenv("HS_OVERLAY_WAIT", 6.0))
        self._idle_stop = threading.Event()
        self._idle_thread = None

    # ---- cycle de vie ----
    @property
    def internal(self):
        return bool(getattr(self.tls, "internal", False))

    def start(self):
        hostport = f"127.0.0.1:{self.port}"
        target = None
        deadline = time.time() + 12.0
        while time.time() < deadline:
            try:
                target = pick_page_target(hostport, self.driver)
                if target:
                    break
            except Exception:
                pass
            time.sleep(0.4)
        if not target:
            return False
        try:
            self.cdp = Cdp(target["webSocketDebuggerUrl"], timeout=20.0)
        except Exception as exc:
            print(f"⚠️  human_stealth: connexion CDP impossible: {exc}")
            return False
        self.cdp.on("Page.frameNavigated", self._on_frame_nav)
        self.cdp.on("Page.loadEventFired", self._on_load)
        self.cdp.on("Page.fileChooserOpened", self._on_chooser)
        try:
            self.cdp.send("Page.enable", timeout=8)
        except Exception:
            pass
        try:
            self.cdp.send("Page.bringToFront", timeout=5)
        except Exception:
            pass
        try:
            self.cdp.send("Page.addScriptToEvaluateOnNewDocument", {"source": STEALTH_JS}, timeout=8)
        except Exception as exc:
            print(f"⚠️  human_stealth: script anti-résidus non injecté: {exc}")
        try:
            self.eval_top(STEALTH_JS)  # document courant
        except Exception:
            pass
        self.human = Human(self)
        try:
            self._refresh_vp(force=True)
        except Exception:
            pass
        self.enabled = True
        self.installed = True
        return True

    def start_idle(self):
        if not _flag("HS_IDLE", True):
            return
        if self._idle_thread is not None:
            return
        self._idle_thread = threading.Thread(target=self._idle_loop, name="hs-idle", daemon=True)
        self._idle_thread.start()

    # ---- événements CDP ----
    def _on_frame_nav(self, params):
        try:
            fr = params.get("frame") or {}
            if not fr.get("parentId"):
                self.last_nav = time.time()
        except Exception:
            pass

    def _on_load(self, _params):
        self.last_load = time.time()

    def _on_chooser(self, params):
        with self._chooser_cond:
            self._chooser = dict(params or {})
            self._chooser_cond.notify_all()

    # ---- évaluation top-level (toujours le frame principal) ----
    def eval_top(self, expr, timeout=6.0):
        res = self.cdp.send("Runtime.evaluate", {
            "expression": expr, "returnByValue": True, "awaitPromise": False, "userGesture": False,
        }, timeout=timeout)
        if res.get("exceptionDetails"):
            raise CdpError("JS: " + str(res["exceptionDetails"].get("text"))[:160])
        return res.get("result", {}).get("value")

    def _refresh_vp(self, force=False):
        now = time.time()
        if not force and now - self._vp_ts < 1.5:
            return self._vp
        try:
            v = json.loads(self.eval_top("JSON.stringify([innerWidth, innerHeight])"))
            if v and v[0] > 100 and v[1] > 100:
                self._vp = (int(v[0]), int(v[1]))
                self._vp_ts = now
        except Exception:
            pass
        return self._vp

    # ---- rythme / erreurs ----
    def _warn(self, msg, once=True):
        if once:
            key = msg.split(":")[0]
            if key in self._warned:
                return
            self._warned.add(key)
        print(f"⚠️  human_stealth: {msg}")

    def _pace(self, kind, detail=""):
        hp = sys.modules.get("human_pacing")
        if hp is not None and getattr(hp, "_ORIG", None):
            hp.before_action(kind, detail)

    def safe_check_page(self, drv=None):
        hp = sys.modules.get("human_pacing")
        if hp is None or not getattr(hp, "_ORIG", None):
            return
        try:
            hp.check_page(drv or self.driver)
        except Exception:
            pass

    def _note_typing(self, el, n):
        """Même contrat que human_pacing pour la frappe : vérifie l'état de blocage et
        journalise 'type' (sans consommer le quota d'actions, comme hp.send_keys)."""
        hp = sys.modules.get("human_pacing")
        if hp is None or not getattr(hp, "_ORIG", None):
            return
        try:
            hp._raise_if_blocked()
        except AttributeError:
            pass
        try:
            hp.log_action("type", f"{self._describe(el)} ({n} car.)")
        except Exception:
            pass

    def _reaction_pause(self):
        now = time.time()
        t0 = max(self.last_load, self.last_nav)
        if t0 and now - t0 < 0.9:
            goal = t0 + self.rng.uniform(0.55, 1.35)
            d = goal - now
            if d > 0:
                time.sleep(min(d, 1.4))

    def _describe(self, el):
        try:
            hp = sys.modules.get("human_pacing")
            if hp is not None and hasattr(hp, "_describe"):
                return hp._describe(el)
        except Exception:
            pass
        try:
            return el.get_attribute("id") or el.tag_name
        except Exception:
            return "?"

    # ---- géométrie ----
    def _geom(self, drv, el):
        try:
            raw = _exec_native(drv, _GEO_JS, el)
        except StaleElementReferenceException:
            raise
        except Exception:
            return None
        if not raw:
            return None
        try:
            return json.loads(raw)
        except Exception:
            return None

    def _top_point_ok(self, tx, ty, g):
        js = ("(function(){var e=document.elementFromPoint(__X__,__Y__);if(!e)return;"
              "var t=(e.tagName||'').toUpperCase();"
              "return JSON.stringify({f:(t==='IFRAME'||t==='FRAME'),id:(e.id||e.name||'')});})()"
              ).replace("__X__", str(round(tx, 1))).replace("__Y__", str(round(ty, 1)))
        try:
            res = self.eval_top(js)
        except Exception:
            return True
        if res is None:
            return False
        if isinstance(res, str):
            try:
                res = json.loads(res)
            except Exception:
                return False
        depth = g.get("depth") or 0
        if depth == 0:
            # élément de la page principale : le point ne doit pas tomber dans un cadre
            return not res.get("f")
        if not res.get("f"):
            return False
        fid = res.get("id") or ""
        frames = g.get("frames") or []
        exp = frames[depth - 1] if len(frames) >= depth else ""
        if fid and exp and fid != exp:
            return False
        return True

    def _pick_candidate(self, g, prefer=None, el=None):
        tvw, tvh = self._refresh_vp()
        cands = g.get("cands") or []
        if prefer:
            def rank(c):
                lab = c.get("label")
                return prefer.index(lab) if lab in prefer else len(prefer)
            cands = sorted(cands, key=rank)
        for c in cands:
            if not c.get("hit"):
                continue
            lx, ly = c.get("lx", -1), c.get("ly", -1)
            tx, ty = c.get("tx", -1), c.get("ty", -1)
            if not (1 <= lx <= g.get("vw", 0) - 1 and 1 <= ly <= g.get("vh", 0) - 1):
                continue
            if not (1 <= tx <= tvw - 1 and 1 <= ty <= tvh - 1):
                continue
            if not self._top_point_ok(tx, ty, g):
                continue
            return self._jitter_candidate(g, c, el=el) if el is not None else c
        return None

    def _jitter_candidate(self, g, c, el=None):
        """Petit décalage aléatoire autour du centre (une main ne clique jamais
        exactement au milieu). Le point reste dans la boîte du candidat, dans le
        cadre et sur la cible (hit-test) ; sinon on garde le centre (avant)."""
        try:
            w = float(c.get("w") or 0.0)
            h = float(c.get("h") or 0.0)
            if w < 8.0 or h < 8.0:
                return c
            rx = min(7.0, max(1.5, w * 0.09), w / 2.0 - 1.0)
            ry = min(5.0, max(1.2, h * 0.11), h / 2.0 - 1.0)
            if rx <= 0.5 or ry <= 0.5:
                return c
            dx = max(-rx, min(rx, self.rng.gauss(0.0, rx * 0.55)))
            dy = max(-ry, min(ry, self.rng.gauss(0.0, ry * 0.55)))
            if abs(dx) < 0.6 and abs(dy) < 0.6:
                return c
            lx = float(c.get("lx", 0.0)) + dx
            ly = float(c.get("ly", 0.0)) + dy
            tx = float(c.get("tx", 0.0)) + dx
            ty = float(c.get("ty", 0.0)) + dy
            if not (1 <= lx <= g.get("vw", 0) - 1 and 1 <= ly <= g.get("vh", 0) - 1):
                return c
            tvw, tvh = self._refresh_vp()
            if not (1 <= tx <= tvw - 1 and 1 <= ty <= tvh - 1):
                return c
            if not self._top_point_ok(tx, ty, g):
                return c
            if el is not None:
                try:
                    ok = _exec_native(
                        self.driver,
                        "var t=document.elementFromPoint(arguments[1],arguments[2]);"
                        "return !!(t && (t===arguments[0] || arguments[0].contains(t) "
                        "|| t.contains(arguments[0])));",
                        el, round(lx, 1), round(ly, 1))
                    if ok is False:
                        return c
                except Exception:
                    pass
            nc = dict(c)
            nc["lx"], nc["ly"], nc["tx"], nc["ty"] = lx, ly, tx, ty
            nc["jit"] = True
            return nc
        except Exception:
            return c

    def _geom_clickable(self, g):
        """Vrai si la géométrie courante fournit au moins un point de clic réellement
        cliquable (candidat `hit` + point racine dans le bon cadre)."""
        if not g or not g.get("ok"):
            return False
        try:
            return self._pick_candidate(g) is not None
        except Exception:
            return False

    def _block_at(self, drv, g):
        """Qui reçoit le clic au point visé (cadre courant ET document racine) ?

        Retourne dict(blocked, frame, top, ov) : `blocked` n'est True que si le receveur au
        point de clic est un voile BlockUI/overlay (lui-même ou un ancêtre) dans le cadre
        courant ou dans le document racine ; `frame`/`top` nomment le receveur (diagnostic)."""
        info = {"blocked": False, "frame": "", "top": "", "ov": []}
        cands = g.get("cands") or []
        lx = ly = tx = ty = None
        for c in cands:
            if c.get("hit"):
                lx, ly, tx, ty = c.get("lx"), c.get("ly"), c.get("tx"), c.get("ty")
                break
        if lx is None:
            lx, ly = g.get("lx"), g.get("ly")
            tx, ty = g.get("tx"), g.get("ty")
        if lx is not None and ly is not None:
            try:
                r = _exec_native(drv, _HIT_JS, lx, ly)
                if isinstance(r, dict):
                    info["frame"] = str(r.get("d") or "")
                    if r.get("ov"):
                        info["blocked"] = True
                        info["ov"].append("cadre:" + info["frame"])
            except Exception:
                pass
        if tx is not None and ty is not None:
            try:
                js = _HIT_TOP_JS.replace("__X__", str(round(float(tx), 1))).replace("__Y__", str(round(float(ty), 1)))
                r = self.eval_top(js)
                if isinstance(r, str):
                    r = json.loads(r)
                if isinstance(r, dict):
                    d = str(r.get("d") or "")
                    depth = g.get("depth") or 0
                    frames = g.get("frames") or []
                    exp = frames[depth - 1] if (depth > 0 and len(frames) >= depth) else ""
                    ok_frame = bool(r.get("f")) and (not exp or r.get("fid") == exp)
                    info["top"] = d if ok_frame else (d + (f" (attendu IFRAME#{exp})" if exp else ""))
                    if r.get("ov"):
                        info["blocked"] = True
                        info["ov"].append("top:" + d)
            except Exception:
                pass
        return info

    # ---- défilement molette ----
    @staticmethod
    def _point_in_rect(px, py, fr):
        if not fr:
            return False
        return (fr["left"] <= px <= fr["left"] + fr["w"]) and (fr["top"] <= py <= fr["top"] + fr["h"])

    def _point_outside_rect(self, tvw, tvh, fr):
        for pt in ((tvw / 2.0, 16.0), (tvw / 2.0, tvh - 16.0), (16.0, tvh / 2.0), (tvw - 16.0, tvh / 2.0)):
            if not self._point_in_rect(pt[0], pt[1], fr):
                return pt
        return tvw / 2.0, tvh / 2.0

    def _scroll_into_view(self, drv, el, margin=30.0):
        notches = 0
        _prev_xy, _last_move = None, time.time()
        for _step in range(26):
            g = self._geom(drv, el)
            if not g or not g.get("ok"):
                return False
            tvw, tvh = self._refresh_vp()
            lx, ly, vw, vh = g["lx"], g["ly"], g["vw"], g["vh"]
            # Élément qui ne bouge plus malgré la molette (barre collante, butée de défilement,
            # cadre fixe…) : inutile de boucler 26 fois (~5 s de molette à vide) — on rend la
            # main tout de suite, _pick_candidate décide ensuite si un point cliquable existe.
            if _prev_xy is not None and abs(lx - _prev_xy[0]) < 0.5 and abs(ly - _prev_xy[1]) < 0.5:
                if time.time() - _last_move > 0.9:
                    return False
            else:
                _last_move = time.time()
            _prev_xy = (lx, ly)
            tx, ty, depth = g["tx"], g["ty"], g.get("depth", 0)
            m = min(margin, max(8.0, min(vw, vh) * 0.15))
            in_frame = (m * 0.5 <= lx <= vw - m * 0.5) and (m * 0.5 <= ly <= vh - m * 0.5)
            in_top = (m * 0.5 <= tx <= tvw - m * 0.5) and (m * 0.5 <= ty <= tvh - m * 0.5)
            if (in_frame and in_top and g.get("w", 0) >= 2 and g.get("h", 0) >= 2
                    and self._geom_clickable(g)):
                return True
            fr = g.get("frame")
            px, py = tvw / 2.0, tvh / 2.0
            if depth > 0 and fr:
                x0 = max(8.0, fr["left"] + 6.0)
                y0 = max(8.0, fr["top"] + 6.0)
                x1 = min(tvw - 8.0, fr["left"] + fr["w"] - 6.0)
                y1 = min(tvh - 8.0, fr["top"] + fr["h"] - 6.0)
                if x1 > x0 and y1 > y0:
                    px, py = (x0 + x1) / 2.0, (y0 + y1) / 2.0
            if depth > 0 and not in_top and not self._point_in_rect(px, py, fr):
                # le cadre lui-même est hors écran → molette sur la page (hors cadre)
                direction = 1 if ty > tvh / 2.0 else -1
                px, py = self._point_outside_rect(tvw, tvh, fr)
            elif not in_frame:
                direction = 1 if ly > vh / 2.0 else -1
            elif not in_top:
                direction = 1 if ty > tvh / 2.0 else -1
            else:
                # Dans le cadre et dans le haut de page, mais le point de clic est couvert
                # (ex. onglet passé sous l'en-tête position:fixed) : continuer la molette vers
                # le centre pour le dégager au lieu de rendre la main sur la seule géométrie.
                direction = 1 if ly > vh / 2.0 else -1
            if math.hypot(self.human.x - px, self.human.y - py) > 30:
                self.human.move_to(px, py)
            else:
                self.human._mouse("mouseMoved", px, py)
                self.human.x, self.human.y = px, py
            self.human.wheel_notches(direction, px, py, notches=1 if notches < 4 else 2)
            self.stats["scrolls"] += 1
            notches += 1
            self.last_action = time.time()
        return False

    # ---- clic ----
    def _click_cand(self, cand, g=None):
        tx, ty = cand["tx"], cand["ty"]
        self.human.viewport()
        self.human.move_to(tx, ty)
        self.human.hover(tx, ty)
        self.human.click_at(tx, ty)
        self.last_action = time.time()

    def _click_el_raw(self, drv, el, g=None, prefer=None):
        if g is None:
            g = self._geom(drv, el)
        if not g or not g.get("ok") or g.get("disabled"):
            return False
        cand = self._pick_candidate(g, prefer, el=el)
        if cand is None:
            self._scroll_into_view(drv, el)
            g = self._geom(drv, el)
            if not g or not g.get("ok"):
                return False
            cand = self._pick_candidate(g, prefer, el=el)
        if cand is None:
            return False
        self._click_cand(cand, g)
        return True

    def do_click(self, el):
        drv = self.driver
        with self.lock:
            g = self._geom(drv, el)
            if not g or not g.get("ok"):
                raise _FallbackBeforePace()
            if g.get("disabled") or g.get("tag") == "OPTION" or g.get("file"):
                raise _FallbackBeforePace()
            if g.get("w", 0) < 2 or g.get("h", 0) < 2 or not g.get("styleOk"):
                raise _FallbackBeforePace()
            self._pace("click", self._describe(el))
            try:
                self._reaction_pause()
                g = self._geom(drv, el)
                if not g or not g.get("ok"):
                    raise _FallbackAfterPace()
                cand = self._pick_candidate(g, el=el)
                if cand is None:
                    self._scroll_into_view(drv, el)
                    g = self._geom(drv, el)
                    cand = self._pick_candidate(g, el=el) if g and g.get("ok") else None
                if cand is None and g and g.get("ok"):
                    # Voile visible au point de clic (BlockUI « Traitement en cours… », ex. viewBlock
                    # du document racine qui bloque layoutBodyScd) : un humain attend qu'il
                    # disparaisse au lieu de cliquer au travers. Sans voile : repli Selenium.
                    info = self._block_at(drv, g)
                    if info.get("blocked"):
                        deadline = time.time() + max(0.0, float(getattr(self, "overlay_wait_s", 6.0)))
                        while time.time() < deadline:
                            time.sleep(self.rng.uniform(0.25, 0.45))
                            g = self._geom(drv, el)
                            if not g or not g.get("ok"):
                                break
                            cand = self._pick_candidate(g, el=el)
                            if cand is not None:
                                break
                        if cand is None and g and g.get("ok"):
                            info = self._block_at(drv, g)
                            if info.get("blocked"):
                                self._warn("cible couverte par un voile (" + " | ".join(info.get("ov") or [])
                                           + ") → clic annulé, nouvel essai différé", once=False)
                                raise _OverlayBlocked()
                if cand is None:
                    diag = ""
                    try:
                        info = self._block_at(drv, g) if (g and g.get("ok")) else {}
                        parts = []
                        if info.get("frame"):
                            parts.append("cadre=" + info["frame"])
                        if info.get("top"):
                            parts.append("top=" + info["top"])
                        diag = ", ".join(parts)
                    except Exception:
                        diag = ""
                    self._warn("cible non cliquable (" + (diag or "point couvert")
                               + ") → clic annulé, pas de repli Selenium", once=False)
                    raise _ClickObscured(diag)
                self._click_cand(cand, g)
                self.stats["clicks"] += 1
                _log(f"clic {self._describe(el)} @({cand['tx']:.0f},{cand['ty']:.0f}) [{cand.get('label')}]")
                return None
            except CdpError as exc:
                self._warn(f"CDP pendant le clic: {exc} → repli Selenium")
                raise _FallbackAfterPace()

    # ---- focus / clavier ----
    def _is_active(self, drv, el):
        try:
            return bool(_exec_native(drv, "return document.activeElement === arguments[0];", el))
        except Exception:
            return False

    def _ensure_focus(self, drv, el, g=None):
        if self._is_active(drv, el):
            return True
        try:
            ok = self._click_el_raw(drv, el, g)
        except StaleElementReferenceException:
            raise
        except CdpError as exc:
            self._warn(f"CDP focus: {exc}")
            ok = False
        if ok:
            time.sleep(self.rng.uniform(0.04, 0.12))
            if self._is_active(drv, el):
                return True
        try:
            _exec_native(drv, "arguments[0].focus();", el)
        except Exception:
            return False
        time.sleep(self.rng.uniform(0.03, 0.09))
        return self._is_active(drv, el)

    def _value_is_empty(self, drv, el):
        try:
            return bool(_exec_native(drv, "return arguments[0].value === '';", el))
        except StaleElementReferenceException:
            return True
        except Exception:
            return False

    def _checked_by_id(self, drv, dom_id):
        try:
            return _exec_native(drv, "var e=document.getElementById(arguments[0]); return e ? !!e.checked : null;", dom_id)
        except Exception:
            return None

    def do_clear(self, el):
        drv = self.driver
        with self.lock:
            g = self._geom(drv, el)
            if not g or not g.get("ok") or not g.get("editable"):
                raise _FallbackBeforePace()
            if g.get("disabled") or g.get("readOnly"):
                raise _FallbackBeforePace()
            if g.get("w", 0) < 2 or g.get("h", 0) < 2 or not g.get("styleOk"):
                raise _FallbackBeforePace()
            hp = sys.modules.get("human_pacing")
            if hp is not None and getattr(hp, "_ORIG", None):
                try:
                    hp._raise_if_blocked()
                except AttributeError:
                    pass
            self._reaction_pause()
            if not self._ensure_focus(drv, el, g):
                raise _FallbackBeforePace()
            time.sleep(self.rng.uniform(0.045, 0.13))
            self.human.select_all()
            time.sleep(self.rng.uniform(0.03, 0.085))
            self.human.tap_named("Backspace" if self.rng.random() < 0.75 else "Delete")
            time.sleep(self.rng.uniform(0.04, 0.09))
            if self._value_is_empty(drv, el):
                self.stats["clears"] += 1
                self.last_action = time.time()
                return "done"
            self.human.select_all()
            time.sleep(self.rng.uniform(0.03, 0.08))
            self.human.tap_named("Delete")
            time.sleep(self.rng.uniform(0.04, 0.09))
            if self._value_is_empty(drv, el):
                self.stats["clears"] += 1
                self.last_action = time.time()
                return "done"
            self._warn("effacement humain incomplet → clear Selenium")
            return "fallback"

    def do_send_keys(self, el, text):
        drv = self.driver
        with self.lock:
            g = self._geom(drv, el)
            if not g or not g.get("ok"):
                raise _FallbackBeforePace()
            if g.get("file"):
                return self._do_upload(drv, el, text, g)
            if g.get("tag") not in ("INPUT", "TEXTAREA") and not g.get("editable"):
                raise _FallbackBeforePace()
            if g.get("tag") == "INPUT" and not g.get("editable"):
                raise _FallbackBeforePace()
            if g.get("disabled") or g.get("readOnly"):
                raise _FallbackBeforePace()
            if g.get("w", 0) < 2 or g.get("h", 0) < 2 or not g.get("styleOk"):
                raise _FallbackBeforePace()
            if not text:
                return "done"
            self._note_typing(el, len(text))
            self._reaction_pause()
            if not self._ensure_focus(drv, el, g):
                raise _FallbackBeforePace()
            time.sleep(self.rng.uniform(0.05, 0.16))
            self.human.send_keys_string(text)
            self.stats["keys"] += len(text)
            self.last_action = time.time()
            _log(f"saisie {len(text)} car. dans {self._describe(el)}")
            return "done"

    # ---- téléversement via dialogue natif intercepté ----
    def _upload_cands(self, drv, el):
        try:
            raw = _exec_native(drv, _UPLOAD_CANDS_JS, el)
            return json.loads(raw) if raw else []
        except Exception:
            return []

    def _wait_chooser(self, timeout):
        end = time.time() + timeout
        with self._chooser_cond:
            while self._chooser is None and time.time() < end:
                self._chooser_cond.wait(max(0.02, end - time.time()))
            ev = self._chooser
            self._chooser = None
            return ev

    def _file_chosen(self, drv, el, name):
        """Vérifie le fichier posé sur l'input : True (fichier présent), False (input
        présent mais vide) ou None (élément remplacé et plus aucun input fichier).

        PrimeFaces (plugin blueimp) REMPLACE l'<input type=file> dès le change
        (_replaceFileInput : clone + reset) : l'ancien WebElement devient obsolète et le
        clone est vide. Un False/None ici ne signifie donc PAS un échec d'upload.
        """
        js = "var f=arguments[0].files; return (f && f.length) ? (f.length + '|' + f[0].name + '|' + f[0].size) : '';"
        try:
            v = _exec_native(drv, js, el)
        except StaleElementReferenceException:
            v = None
        except Exception:
            v = None
        parts = str(v or "").split("|")
        if len(parts) >= 3 and parts[1] == name and parts[2] not in ("", "0"):
            return True
        try:
            fresh = drv.find_elements(By.CSS_SELECTOR, "input[type='file']")
        except Exception:
            fresh = []
        if not fresh:
            return None if v is None else False
        for e in fresh:
            try:
                v2 = _exec_native(drv, js, e)
            except Exception:
                continue
            p2 = str(v2 or "").split("|")
            if len(p2) >= 3 and p2[1] == name and p2[2] not in ("", "0"):
                return True
        return False

    def _do_upload(self, drv, el, path, g=None):
        if not path or not os.path.exists(path):
            raise _FallbackBeforePace()

        def _visible_cands():
            tvw, tvh = self._refresh_vp()
            cc = self._upload_cands(drv, el)
            return [c for c in cc if c.get("hit") and c.get("w", 0) >= 6 and c.get("h", 0) >= 6
                    and 1 <= c.get("tx", -1) <= tvw - 1 and 1 <= c.get("ty", -1) <= tvh - 1]

        cands = _visible_cands()
        if not cands:
            # Widget sous la ligne de flottaison (onglet Articles) → molette jusqu'à le rendre visible
            try:
                self._scroll_into_view(drv, el)
            except Exception:
                pass
            cands = _visible_cands()
        if not cands:
            raise _FallbackBeforePace()
        self._pace("upload", os.path.basename(path))
        ok = False
        try:
            self._reaction_pause()
            with self._chooser_cond:
                self._chooser = None
            self.cdp.send("Page.setInterceptFileChooserDialog", {"enabled": True})
            for c in cands[:3]:
                _log(f"upload: clic {c.get('label')} @({c['tx']:.0f},{c['ty']:.0f})")
                self.human.move_to(c["tx"], c["ty"])
                self.human.hover(c["tx"], c["ty"])
                self.human.click_at(c["tx"], c["ty"])
                ev = self._wait_chooser(1.4)
                if not ev or ev.get("backendNodeId") is None:
                    continue
                node = ev.get("backendNodeId")
                try:
                    self.cdp.send("DOM.setFileInputFiles", {"files": [path], "backendNodeId": node}, timeout=10)
                except CdpError:
                    res = self.cdp.send("DOM.resolveNode", {"backendNodeId": node}, timeout=8)
                    obj = (res.get("object") or {}).get("objectId")
                    if not obj:
                        continue
                    self.cdp.send("DOM.setFileInputFiles", {"files": [path], "objectId": obj}, timeout=10)
                # Succès = le CDP a posé le fichier sur l'input (=> événement change envoyé
                # au widget, comme le fait send_keys Selenium). On ne conditionne PAS le
                # succès à input.files : le widget PrimeFaces (blueimp _replaceFileInput)
                # remplace l'input puis le vide immédiatement après le change.
                ok = True
                time.sleep(self.rng.uniform(0.15, 0.42))
                try:
                    verif = self._file_chosen(drv, el, os.path.basename(path))
                except Exception:
                    verif = None
                _log(f"upload: setFileInputFiles OK ({os.path.basename(path)}) — input.files={verif!r} (vide/obsolète = widget remplacé)")
                break
        except CdpError as exc:
            self._warn(f"CDP pendant l'upload: {exc}")
        finally:
            try:
                self.cdp.send("Page.setInterceptFileChooserDialog", {"enabled": False}, timeout=4)
            except Exception:
                pass
        if ok:
            self.stats["uploads"] += 1
            self.last_action = time.time()
            _log("upload: fichier choisi via dialogue natif")
            return "done"
        self._warn("upload via dialogue natif impossible → send_keys Selenium")
        raise _FallbackAfterPace()

    # ---- bascules radio / checkbox (fallbacks JS) ----
    def _human_toggle(self, drv, el, dom_id, want=True):
        self._pace("click", self._describe(el))
        try:
            self._reaction_pause()
            cur = self._checked_by_id(drv, dom_id)
            if cur is None:
                g = self._geom(drv, el)
                cur = bool(g.get("checked")) if g and g.get("ok") else None
            if cur == want:
                return True
            if cur is None:
                raise _FallbackAfterPace()
            for _attempt in range(2):
                cands = []
                try:
                    raw = _exec_native(drv, _TOGGLE_HALO_JS, el)
                    cands = json.loads(raw) if raw else []
                except Exception:
                    cands = []
                tvw, tvh = self._refresh_vp()
                cands = [c for c in cands if c.get("hit") and 1 <= c.get("tx", -1) <= tvw - 1 and 1 <= c.get("ty", -1) <= tvh - 1]
                if not cands:
                    self._scroll_into_view(drv, el)
                    try:
                        raw = _exec_native(drv, _TOGGLE_HALO_JS, el)
                        cands = json.loads(raw) if raw else []
                    except Exception:
                        cands = []
                    cands = [c for c in cands if c.get("hit") and 1 <= c.get("tx", -1) <= tvw - 1 and 1 <= c.get("ty", -1) <= tvh - 1]
                if not cands:
                    return False
                c = cands[0]
                _log(f"toggle {dom_id}: clic {c.get('label')} @({c['tx']:.0f},{c['ty']:.0f})")
                self._click_cand(c)
                time.sleep(self.rng.uniform(0.14, 0.38))
                if self._checked_by_id(drv, dom_id) == want:
                    self.stats["clicks"] += 1
                    return True
            return False
        except CdpError as exc:
            self._warn(f"CDP pendant le toggle: {exc}")
            return False

    def _js_check_toggle(self, drv, dom_id, script):
        try:
            el = drv.find_element(By.ID, dom_id)
        except Exception:
            el = None
        if el is not None:
            try:
                g = self._geom(drv, el)
                if not g or not g.get("ok"):
                    return False
                if g.get("checked"):
                    return True
                ok = self._human_toggle(drv, el, dom_id, True)
                if ok:
                    self.stats["js_scripts"] += 1
                return ok
            except (_FallbackBeforePace, _FallbackAfterPace):
                return False
            except StaleElementReferenceException:
                return False
            except CdpError as exc:
                self._warn(f"CDP pendant le toggle: {exc}")
                return False
        if "commerceElectronique" in script:
            try:
                boxes = drv.find_elements(By.CSS_SELECTOR, 'table[id="mainTab:form0:commerceElectronique"] div.ui-radiobutton-box')
                target = None
                for b in boxes:
                    try:
                        if b.is_displayed():
                            target = b
                            break
                    except Exception:
                        continue
                if target is not None:
                    self._pace("click", "radio commerceElectronique")
                    self._reaction_pause()
                    if self._click_el_raw(drv, target):
                        time.sleep(self.rng.uniform(0.15, 0.35))
                        st = _exec_native(drv, "var t=document.getElementById('mainTab:form0:commerceElectronique'); if(!t) return null; var r=t.querySelector('input[type=radio]'); return r ? !!r.checked : null;")
                        if st:
                            self.stats["clicks"] += 1
                            self.stats["js_scripts"] += 1
                            self.last_action = time.time()
                            return True
            except Exception:
                pass
        return False

    # ---- selectonemenu PrimeFaces (fallback JS select.value=...) ----
    def _js_select(self, drv, select_id, value, label_text=None):
        with self.lock:
            try:
                sel = drv.find_element(By.ID, select_id)
                opt_text = _exec_native(drv, "var s=arguments[0]; for (var i=0;i<s.options.length;i++){ if (s.options[i].value===arguments[1]) return s.options[i].textContent; } return '';", sel, value)
                opt_text = (opt_text or "").strip()
                if not opt_text:
                    return False
                cur = _exec_native(drv, "return arguments[0].value;", sel)
                if cur == value:
                    return True
                target = (label_text or opt_text).strip()
                try:
                    trigger = drv.find_element(By.XPATH, '//select[@id="%s"]/ancestor::div[contains(@class,"ui-selectonemenu")][1]//div[contains(@class,"ui-selectonemenu-trigger")]' % select_id)
                except NoSuchElementException:
                    widget_id = select_id[:-6] if select_id.endswith("_input") else select_id
                    trigger = drv.find_element(By.CSS_SELECTOR, 'div[id="%s"] .ui-selectonemenu-trigger' % widget_id)
                self._pace("click", f"select {select_id}")
                self._reaction_pause()
                if not self._click_el_raw(drv, trigger):
                    return False
                time.sleep(self.rng.uniform(0.32, 0.72))
                li = None
                deadline = time.time() + 2.6
                while time.time() < deadline and li is None:
                    try:
                        items = drv.find_elements(By.CSS_SELECTOR, "li.ui-selectonemenu-item")
                    except Exception:
                        items = []
                    for it in items:
                        try:
                            if not it.is_displayed():
                                continue
                            lab = (it.get_attribute("data-label") or "").strip()
                            txt = (it.text or "").strip()
                            vals = [x for x in (lab, txt) if x]
                            if not vals:
                                continue
                            if any(x == target for x in vals):
                                li = it
                                break
                            if opt_text and len(opt_text) >= 4 and any(x.startswith(opt_text) or opt_text.startswith(x) for x in vals):
                                li = it
                                break
                        except StaleElementReferenceException:
                            continue
                        except Exception:
                            continue
                    if li is None:
                        time.sleep(0.16)
                if li is None:
                    return False
                if not self._click_el_raw(drv, li):
                    return False
                time.sleep(self.rng.uniform(0.2, 0.45))
                cur = _exec_native(drv, "return arguments[0].value;", sel)
                if cur == value:
                    self.stats["clicks"] += 2
                    self.stats["js_scripts"] += 1
                    self.last_action = time.time()
                    return True
            except (_FallbackBeforePace, _FallbackAfterPace):
                return False
            except StaleElementReferenceException:
                return False
            except CdpError as exc:
                self._warn(f"CDP pendant le select: {exc}")
                return False
            except Exception as exc:
                _log(f"js_select: {exc}")
            return False

    # ---- setter de valeur JS (input/textarea) ----
    def _js_value_set(self, drv, el, text):
        with self.lock:
            g = self._geom(drv, el)
            if not g or not g.get("ok") or not g.get("editable"):
                return False
            if g.get("disabled") or g.get("readOnly"):
                return False
            if g.get("w", 0) < 2 or g.get("h", 0) < 2 or not g.get("styleOk"):
                return False
            self._pace("type", self._describe(el))
            try:
                self._reaction_pause()
                if not self._ensure_focus(drv, el, g):
                    return False
                time.sleep(self.rng.uniform(0.05, 0.14))
                self.human.select_all()
                time.sleep(self.rng.uniform(0.03, 0.08))
                self.human.send_keys_string(text)
                time.sleep(self.rng.uniform(0.08, 0.22))
                val = _exec_native(drv, "return arguments[0].value;", el)
                if val == text:
                    self.stats["keys"] += len(text)
                    self.stats["js_scripts"] += 1
                    self.last_action = time.time()
                    return True
            except CdpError as exc:
                self._warn(f"CDP pendant la saisie JS: {exc}")
            except StaleElementReferenceException:
                return False
            return False

    # ---- clic JS sur élément / sélecteur CSS / défilement ----
    def _js_arg_click(self, drv, el):
        try:
            self.do_click(el)
            self.stats["js_scripts"] += 1
            return True
        except (_OverlayBlocked, _ClickObscured):
            raise
        except (_FallbackBeforePace, _FallbackAfterPace):
            return False
        except StaleElementReferenceException:
            return False
        except Exception as exc:
            _log(f"js_arg_click: {exc}")
            return False

    def _js_css_click(self, drv, css):
        try:
            el = drv.find_element(By.CSS_SELECTOR, css)
        except Exception:
            return False
        return self._js_arg_click(drv, el)

    def _js_scroll(self, drv, el):
        if not _SCROLL_ENABLED:
            return False
        try:
            ok = self._scroll_into_view(drv, el)
        except StaleElementReferenceException:
            return False
        except Exception:
            return False
        if ok:
            self.stats["js_scripts"] += 1
        return ok

    # ---- classification des scripts execute_script ----
    def try_script(self, drv, script, args):
        try:
            s = (script or "").strip()
            if not s or len(s) > 1600:
                return False, None
            # 1) input.value = arguments[1]; dispatchEvent(...)
            if ".value = arguments[1]" in s and len(args) >= 2 and isinstance(args[1], str) and _is_webelement(args[0]):
                if self._js_value_set(drv, args[0], args[1]):
                    return True, None
                return False, None
            # 2) radio / checkbox coché par JS
            if ".checked = true" in s and "dispatchEvent" in s:
                m = _RE_GETID.search(s)
                if m and self._js_check_toggle(drv, m.group(1), s):
                    return True, ("success-human" if "return" in s else None)
                return False, None
            # 3) select.value = '...' + dispatchEvent
            m = _RE_SELECTVAL.search(s)
            if m and "getElementById" in s:
                mid = _RE_GETID.search(s)
                if mid:
                    ml = _RE_LABELTEXT.search(s)
                    if self._js_select(drv, mid.group(1), m.group(1), ml.group(1) if ml else None):
                        return True, None
                return False, None
            # 4) onglet cliqué via querySelector('a[href="..."]').click()
            if ".click()" in s and "querySelector" in s:
                m = _RE_TABQ.search(s)
                if m and self._js_css_click(drv, 'a[href="%s"]' % m.group(1)):
                    return True, None
                return False, None
            # 5) arguments[0].click();
            if _RE_ARGCLICK.fullmatch(s) and args and _is_webelement(args[0]):
                if self._js_arg_click(drv, args[0]):
                    return True, None
                return False, None
            # 6) arguments[0].scrollIntoView(...)
            if len(s) < 240 and s.startswith("arguments[0].scrollIntoView") and args and _is_webelement(args[0]):
                if self._js_scroll(drv, args[0]):
                    return True, None
                return False, None
        except (_OverlayBlocked, _ClickObscured):
            raise
        except Exception as exc:
            _log(f"try_script: {exc}")
            return False, None
        return False, None

    # ---- navigation ----
    def pre_navigation(self):
        try:
            with self.lock:
                if not self.human:
                    return
                vpw, vph = self._refresh_vp()
                if self.rng.random() < 0.65:
                    tx = min(max(self.human.x + self.rng.gauss(0, 70), 20), vpw - 20)
                    ty = min(max(self.human.y + self.rng.gauss(0, 45), 20), vph - 20)
                    self.human.move_to(tx, ty)
                time.sleep(self.rng.uniform(0.08, 0.35))
        except Exception:
            pass

    def post_load_pause(self):
        try:
            sp = self.human.speed if self.human else 1.0
            time.sleep(self.rng.uniform(0.5, 1.5) * max(0.6, sp))
        except Exception:
            pass

    # ---- micro-mouvements d'occupation ----
    def _idle_loop(self):
        rng = random.Random()
        while not self._idle_stop.wait(rng.uniform(1.2, 2.8)):
            try:
                if not self.enabled or not self.human:
                    continue
                now = time.time()
                if now - self.last_action < 2.8:
                    continue
                if now - max(self.last_load, self.last_nav) < 2.0:
                    continue
                if self.human.any_modifier_held() or self.human.typing:
                    continue
                if not self.lock.acquire(blocking=False):
                    continue
                try:
                    vis = self.eval_top("document.visibilityState")
                    if vis != "visible":
                        continue
                    h = self.human
                    vpw, vph = self._refresh_vp()
                    nx = min(max(h.x + rng.gauss(0, 1.6), 2.0), vpw - 3.0)
                    ny = min(max(h.y + rng.gauss(0, 1.4), 2.0), vph - 3.0)
                    h._mouse("mouseMoved", nx, ny)
                    h._mouse("mouseMoved", nx + rng.uniform(-1.2, 1.2), ny + rng.uniform(-1.0, 1.0))
                    h.x, h.y = nx, ny
                    self.last_action = time.time()
                    _log("micro-mouvement d'occupation")
                finally:
                    self.lock.release()
            except Exception:
                pass


# ============================================================
# SINGLETON Global (mis à jour par install())
# ============================================================

# ============================================================
# ENROBAGE DES MÉTHODES SELENIUM
# ============================================================

def _wrapped_click(self):
    S = _S
    if S is None or not S.enabled or S.internal:
        return _HP["click"](self)
    try:
        S.do_click(self)
    except _FallbackBeforePace:
        S.stats["fallbacks"] += 1
        return _HP["click"](self)
    except _OverlayBlocked:
        S.stats["overlays"] = S.stats.get("overlays", 0) + 1
        S.safe_check_page(self.parent)
        raise ElementClickInterceptedException(
            "élément couvert par le voile BlockUI « Traitement en cours… » — clic non envoyé")
    except _ClickObscured as exc:
        S.stats["obscured"] = S.stats.get("obscured", 0) + 1
        S.safe_check_page(self.parent)
        raise ElementClickInterceptedException(
            "élément non cliquable (%s) — clic non envoyé (pas de repli Selenium)"
            % (exc.diag or exc or "point couvert"))
    except _FallbackAfterPace:
        S.stats["fallbacks"] += 1
        try:
            return _ORIG["click"](self)
        finally:
            S.safe_check_page(self.parent)
    S.safe_check_page(self.parent)
    return None


def _wrapped_send_keys(self, *value):
    S = _S
    if S is None or not S.enabled or S.internal:
        return _HP["send_keys"](self, *value)
    if not value or not all(isinstance(v, str) for v in value):
        return _HP["send_keys"](self, *value)
    text = "".join(value)
    try:
        S.do_send_keys(self, text)
    except _FallbackBeforePace:
        S.stats["fallbacks"] += 1
        return _HP["send_keys"](self, *value)
    except _FallbackAfterPace:
        S.stats["fallbacks"] += 1
        try:
            try:
                return _ORIG["send_keys"](self, *value)
            except StaleElementReferenceException:
                # Élément remplacé par le widget (PrimeFaces/blueimp) : on retente sur
                # l'input[type=file] frais du cadre courant s'il s'agit d'un chemin de fichier.
                txt0 = "".join(str(v) for v in value)
                fresh = None
                if os.path.exists(txt0):
                    try:
                        cands = self.parent.find_elements(By.CSS_SELECTOR, "input[type='file']")
                        fresh = cands[0] if cands else None
                    except Exception:
                        fresh = None
                if fresh is None:
                    raise
                return _ORIG["send_keys"](fresh, *value)
        finally:
            S.safe_check_page(self.parent)
    S.safe_check_page(self.parent)
    return None


def _wrapped_clear(self):
    S = _S
    if S is None or not S.enabled or S.internal:
        return _ORIG["clear"](self)
    try:
        res = S.do_clear(self)
    except _FallbackBeforePace:
        S.stats["fallbacks"] += 1
        return _ORIG["clear"](self)
    if res == "fallback":
        S.stats["fallbacks"] += 1
        return _ORIG["clear"](self)
    return None


def _wrapped_execute_script(self, script, *args):
    S = _S
    if S is None or not S.enabled or S.internal or not isinstance(script, str):
        return _HP["exec"](self, script, *args)
    try:
        with S.lock:
            handled, value = S.try_script(self, script, args)
    except _OverlayBlocked:
        raise ElementClickInterceptedException(
            "élément couvert par le voile BlockUI « Traitement en cours… » — clic JS non exécuté")
    except _ClickObscured as exc:
        raise ElementClickInterceptedException(
            "élément non cliquable (%s) — clic JS non exécuté (pas de repli Selenium)"
            % (exc.diag or exc or "point couvert"))
    except Exception as exc:
        _log(f"execute_script interception: {exc}")
        handled, value = False, None
    if handled:
        return value
    return _HP["exec"](self, script, *args)


def _wrapped_get(self, url):
    S = _S
    if S is None or not S.enabled:
        return _HP["get"](self, url)
    S.pre_navigation()
    result = _HP["get"](self, url)
    S.post_load_pause()
    return result


def _wrapped_refresh(self):
    S = _S
    if S is None or not S.enabled:
        return _HP["refresh"](self)
    S.pre_navigation()
    result = _HP["refresh"](self)
    S.post_load_pause()
    return result


def _install_patches():
    WebElement.click = _wrapped_click
    WebElement.send_keys = _wrapped_send_keys
    WebElement.clear = _wrapped_clear
    WebDriver.execute_script = _wrapped_execute_script
    WebDriver.get = _wrapped_get
    WebDriver.refresh = _wrapped_refresh


def _atexit_summary():
    S = _S
    if S is None or not S.installed:
        return
    try:
        st = S.stats
        print(f"\n🛡️  human_stealth — {st['clicks']} clics humains, {st['keys']} frappes clavier, "
              f"{st['clears']} effacements, {st['uploads']} fichier(s) via dialogue natif, "
              f"{st['scrolls']} crans de molette, {st['js_scripts']} scripts JS convertis, "
              f"{st['fallbacks']} replis Selenium")
    except Exception:
        pass


def install(driver, debug_port, enabled=None):
    """Installe la couche furtive sur `driver` (à appeler après hp.install() et connect_to_edge()).

    Ne lève jamais: retourne True si la couche est active, False sinon.
    """
    global _S
    try:
        if _S is not None and _S.installed:
            return True
        if enabled is None:
            enabled = not _flag("HS_DISABLED", False)
        if not enabled:
            print("ℹ️  human_stealth désactivé (HS_DISABLED=1)")
            return False
        # Point d'entrée courant (déjà enrobé par human_pacing si hp.install() a tourné)
        _HP["click"] = WebElement.click
        _HP["send_keys"] = WebElement.send_keys
        _HP["exec"] = WebDriver.execute_script
        _HP["get"] = WebDriver.get
        _HP["refresh"] = WebDriver.refresh
        hp = sys.modules.get("human_pacing")
        if hp is not None and getattr(hp, "_ORIG", None):
            _ORIG["click"] = hp._ORIG.get("click", _HP["click"])
            _ORIG["send_keys"] = hp._ORIG.get("send_keys", _HP["send_keys"])
            _ORIG["exec"] = hp._ORIG.get("execute_script", _HP["exec"])
            _ORIG["get"] = hp._ORIG.get("get", _HP["get"])
            _ORIG["refresh"] = hp._ORIG.get("refresh", _HP["refresh"])
        else:
            _ORIG["click"] = _HP["click"]
            _ORIG["send_keys"] = _HP["send_keys"]
            _ORIG["exec"] = _HP["exec"]
            _ORIG["get"] = _HP["get"]
            _ORIG["refresh"] = _HP["refresh"]
        _ORIG["clear"] = WebElement.clear

        st = _Stealth(driver, int(debug_port))
        if not st.start():
            print("⚠️  human_stealth: impossible de rejoindre Edge (CDP) — Selenium standard utilisé")
            return False
        _S = st
        _install_patches()
        st.start_idle()
        try:
            atexit.register(_atexit_summary)
        except Exception:
            pass
        layout = get_layout()
        typos = "on" if st.human.typos else "off"
        idle = "on" if _flag("HS_IDLE", True) else "off"
        molette = "on" if _SCROLL_ENABLED else "off"
        print(f"🛡️  human_stealth actif — souris/clavier CDP humains ({layout.name}), cdc_* masqués, "
              f"upload via dialogue natif, JS fallbacks convertis (typos {typos}, veille {idle}, molette {molette})")
        return True
    except Exception as exc:
        print(f"⚠️  human_stealth non activé ({exc}) — Selenium standard utilisé")
        return False
