"""
debug_creer_declaration.py — test de diagnostic, session Edge pilotée à la main.

But: comprendre CE QUE BADR renvoie quand on clique sur "Créer une déclaration",
dans une session où c'est l'UTILISATEUR qui a ouvert Edge, navigué et saisi son login.
Le script ne fait qu'UNE action (ouvrir DEDOUANEMENT puis cliquer "Créer une déclaration")
puis rapporte l'état de la page: URL, titre, messages d'erreur, capture d'écran, source.

Ce fichier NE FAIT QUE REGARDER ET RAPPORTER. Il ne masque rien, ne falsifie rien,
ne modifie aucun en-tête ni le flag webdriver. Si BADR signale le clic, le script
l'affichera tel quel — c'est le but du diagnostic.

IMPORTANT: ouvrir le navigateur en double-cliquant NE SUFFIT PAS. Il faut le
démarrer avec --remote-debugging-port, sinon aucun port d'écoute n'existe et le
script ne peut pas s'y brancher (il resterait bloqué). Le plus simple:

   python debug_creer_declaration.py --launch               (Edge, défaut)
   python debug_creer_declaration.py --launch --browser chrome

--launch démarre le navigateur choisi AVEC le port de debug et un profil dédié
(persistant: vos cookies/login BADR sont gardés entre deux essais). C'est VOUS
qui naviguez et vous connectez dans cette fenêtre; le script ne fait que le clic.

--------------------------------------------------------------------------------
UTILISATION
--------------------------------------------------------------------------------
A) LE PLUS SIMPLE — le script lance le navigateur:
   1) python debug_creer_declaration.py --launch   (ajouter --browser chrome pour Chrome)
   2) Dans la fenêtre ouverte: aller sur BADR, se connecter, arriver sur l'accueil
      (le menu DEDOUANEMENT doit être visible).
   3) Revenir au terminal et appuyer sur Entrée. Le script clique et rapporte.

B) VOUS lancez le navigateur vous-même (sinon):
   1) Fermer TOUTES les fenêtres du navigateur.
   2) PowerShell (une ligne), puis l'utiliser à la main:
      Edge:   & "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe" --remote-debugging-port=9222 --user-data-dir="C:\\badr_debug_profile"
      Chrome: & "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe" --remote-debugging-port=9222 --user-data-dir="C:\\badr_debug_profile"
      (le --user-data-dir est OBLIGATOIRE si une autre fenêtre du navigateur est
       déjà ouverte, sinon le flag est ignoré et aucun port n'est créé.)
   3) Se connecter à BADR, arriver sur l'accueil.
   4) python debug_creer_declaration.py            (ajouter --browser chrome si Chrome)

Options:
   --launch           démarrer le navigateur avec le bon port (recommandé)
   --browser edge|chrome   navigateur (défaut edge)
   --port 9222        port de debug (défaut 9222)
   --no-wait          ne pas attendre l'appui sur Entrée (cliquer tout de suite)
"""
import argparse
import os
import socket
import subprocess
import sys
import time
from datetime import datetime

from selenium import webdriver
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.chrome.options import Options as ChromeOptions
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# Console Windows en cp1252: un emoji ne doit pas faire planter l'affichage.
for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(errors="replace")
    except Exception:
        pass

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_out")

EDGE_PATHS = (r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
              r"C:\Program Files\Microsoft\Edge\Application\msedge.exe")
CHROME_PATHS = (r"C:\Program Files\Google\Chrome\Application\chrome.exe",
                r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe")


def _stamp():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def _port_is_open(port, host="127.0.0.1"):
    """Vrai si quelque chose écoute déjà sur le port (navigateur lancé avec le flag)."""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(1.0)
        return s.connect_ex((host, port)) == 0


def _browser_exe(browser):
    paths = EDGE_PATHS if browser == "edge" else CHROME_PATHS
    for p in paths:
        if os.path.exists(p):
            return p
    return None


def launch_browser(browser, port):
    """Démarre le navigateur choisi AVEC le port de debug et un profil dédié persistant."""
    exe = _browser_exe(browser)
    if not exe:
        print(f"❌ {browser} introuvable dans les emplacements habituels.")
        return None
    profile = os.path.join(OUT_DIR, f"profile_{browser}")
    os.makedirs(profile, exist_ok=True)
    cmd = [exe, f"--remote-debugging-port={port}", f"--user-data-dir={profile}",
           "--no-first-run", "--no-default-browser-check"]
    print(f"🚀 Démarrage de {browser} (port {port}, profil {profile})...")
    subprocess.Popen(cmd)
    for _ in range(30):
        if _port_is_open(port):
            return True
        time.sleep(0.5)
    print("❌ Le navigateur n'a pas ouvert le port de debug à temps.")
    return False


def attach(browser, port):
    """Se branche sur un navigateur DÉJÀ ouvert avec le port de debug."""
    if browser == "edge":
        opts = EdgeOptions()
    else:
        opts = ChromeOptions()
    opts.add_experimental_option("debuggerAddress", f"localhost:{port}")
    if browser == "edge":
        return webdriver.Edge(options=opts)
    return webdriver.Chrome(options=opts)


def snapshot(driver, label):
    """Capture tout ce qui est observable: URL, titre, messages, screenshot, source."""
    os.makedirs(OUT_DIR, exist_ok=True)
    tag = f"{_stamp()}_{label}"
    print(f"\n--- ÉTAT: {label} ---")
    try:
        print(f"   URL   : {driver.current_url}")
        print(f"   Titre : {driver.title}")
    except Exception as e:
        print(f"   (URL/titre illisibles: {e})")

    # Messages PrimeFaces (erreurs / infos) visibles sur la page
    for sel in ("span.ui-messages-error-detail", "span.ui-messages-info-detail",
                "span.ui-messages-warn-detail", "div.ui-message-error",
                "li[role='alert']"):
        try:
            for el in driver.find_elements(By.CSS_SELECTOR, sel):
                txt = (el.text or "").strip()
                if txt:
                    print(f"   MESSAGE [{sel}]: {txt}")
        except Exception:
            pass

    png = os.path.join(OUT_DIR, tag + ".png")
    try:
        driver.save_screenshot(png)
        print(f"   Capture: {png}")
    except Exception as e:
        print(f"   (capture impossible: {e})")

    html = os.path.join(OUT_DIR, tag + ".html")
    try:
        with open(html, "w", encoding="utf-8") as f:
            f.write(driver.page_source)
        print(f"   Source : {html}")
    except Exception as e:
        print(f"   (source impossible: {e})")


DEDOUANEMENT_XPATH = ("//h3[contains(@class,'ui-panelmenu-header')]//a[contains(text(),'DEDOUANEMENT')]"
                      " | //a[contains(normalize-space(.),'DEDOUANEMENT')]"
                      " | //h3[contains(.,'DEDOUANEMENT')]")


def list_frames(driver):
    """Liste les iframes du document courant (id / name / src)."""
    driver.switch_to.default_content()
    frames = driver.find_elements(By.TAG_NAME, "iframe")
    print(f"   iframes dans la page: {len(frames)}")
    for i, fr in enumerate(frames):
        try:
            print(f"     [{i}] id={fr.get_attribute('id')!r} name={fr.get_attribute('name')!r} "
                  f"src={fr.get_attribute('src')!r}")
        except Exception:
            print(f"     [{i}] (illisible)")
    return frames


def _find_menu_context(driver):
    """Trouve où est le menu DEDOUANEMENT: document principal ou une iframe.
    Laisse le driver positionné dans le bon contexte et renvoie une étiquette, sinon None."""
    driver.switch_to.default_content()
    if driver.find_elements(By.XPATH, DEDOUANEMENT_XPATH):
        return "document principal"
    for i, fr in enumerate(driver.find_elements(By.TAG_NAME, "iframe")):
        try:
            driver.switch_to.default_content()
            driver.switch_to.frame(fr)
            if driver.find_elements(By.XPATH, DEDOUANEMENT_XPATH):
                return f"iframe [{i}] id={fr.get_attribute('id')!r}"
        except Exception:
            continue
    driver.switch_to.default_content()
    return None


def open_dedouanement(driver, wait):
    print("\n📂 Ouverture du menu 'DEDOUANEMENT'...")
    ctx = _find_menu_context(driver)
    if ctx is None:
        print("   ❌ DEDOUANEMENT introuvable (ni dans le document, ni dans une iframe).")
        return False
    print(f"   → menu trouvé dans: {ctx}")
    try:
        link = wait.until(EC.element_to_be_clickable((By.XPATH, DEDOUANEMENT_XPATH)))
        driver.execute_script("arguments[0].scrollIntoView(true);", link)
        link.click()
        print("   ✓ DEDOUANEMENT cliqué")
        time.sleep(2)
        return True
    except Exception as e:
        print(f"   ❌ DEDOUANEMENT trouvé mais clic impossible: {e}")
        return False


def click_creer(driver, wait):
    print("\n📝 Clic sur 'Créer une déclaration'...")
    link = None
    try:
        link = wait.until(EC.element_to_be_clickable((By.ID, "_2001")))
        print("   ✓ trouvé par ID '_2001'")
    except Exception:
        try:
            link = wait.until(EC.element_to_be_clickable(
                (By.XPATH, "//span[@class='ui-menuitem-text' and contains(text(),'Créer une déclaration')]/parent::a")))
            print("   ✓ trouvé par texte")
        except Exception as e:
            print(f"   ❌ lien introuvable: {e}")
            return False
    driver.execute_script("arguments[0].scrollIntoView(true);", link)
    time.sleep(0.5)
    link.click()
    print("   ✓ cliqué")
    return True


def main(argv):
    p = argparse.ArgumentParser(description="Diagnostic 'Créer une déclaration' (navigateur piloté à la main)")
    p.add_argument("--browser", choices=("edge", "chrome"), default="edge", help="navigateur (défaut edge)")
    p.add_argument("--launch", action="store_true", help="démarrer le navigateur avec le bon port (recommandé)")
    p.add_argument("--port", type=int, default=9222, help="port de debug (défaut 9222)")
    p.add_argument("--no-wait", action="store_true", help="cliquer sans attendre Entrée")
    args = p.parse_args(argv)

    print("=" * 70)
    print(f"Diagnostic 'Créer une déclaration' — {args.browser} piloté à la main")
    print("Le script observe et rapporte uniquement. Il ne masque/falsifie rien.")
    print("=" * 70)

    # 1) S'assurer qu'un navigateur écoute sur le port (sinon on NE BLOQUE PAS).
    if not _port_is_open(args.port):
        if args.launch:
            if not launch_browser(args.browser, args.port):
                return 1
        else:
            print(f"\n❌ Rien n'écoute sur le port {args.port}:")
            print(f"   => le navigateur n'a PAS été lancé avec --remote-debugging-port={args.port}.")
            print("   Ouvrir le navigateur en double-cliquant ne suffit pas.")
            print(f"\n   Le plus simple:  python {os.path.basename(__file__)} --launch"
                  + ("" if args.browser == "edge" else f" --browser {args.browser}"))
            print("   (ou lancez-le vous-même, voir les instructions en haut du fichier.)")
            return 1

    try:
        driver = attach(args.browser, args.port)
    except Exception as e:
        print(f"\n❌ Impossible de se brancher sur {args.browser} (port {args.port}).")
        print(f"   Détail: {e}")
        return 1

    print(f"\n✓ Branché sur {args.browser} (port {args.port}).")
    print(f"   navigator.webdriver = {driver.execute_script('return navigator.webdriver')}")
    snapshot(driver, "avant")

    if not args.no_wait:
        try:
            input("\n>>> Connectez-vous à BADR et allez sur l'accueil, puis appuyez sur Entrée ici... ")
        except EOFError:
            print("   (pas d'entrée interactive — on continue)")

    wait = WebDriverWait(driver, 15)
    snapshot(driver, "apres_login")
    list_frames(driver)   # structure de la page (le menu est peut-être dans une iframe)

    if not open_dedouanement(driver, wait):
        snapshot(driver, "echec_dedouanement")
        return 2

    if not click_creer(driver, wait):
        snapshot(driver, "echec_creer")
        return 3

    print("\n⏳ Attente de la réponse de BADR (10 s)...")
    time.sleep(10)
    snapshot(driver, "apres_clic")

    # Le formulaire se charge dans une iframe (iframeMenu): on regarde aussi dedans.
    try:
        driver.switch_to.default_content()
        frames = driver.find_elements(By.ID, "iframeMenu") or driver.find_elements(By.TAG_NAME, "iframe")
        if frames:
            driver.switch_to.frame(frames[0])
            snapshot(driver, "apres_clic_iframe")
            driver.switch_to.default_content()
    except Exception as e:
        print(f"   (lecture de l'iframe du formulaire impossible: {e})")

    print("\n✅ Terminé. Regardez les fichiers dans:", OUT_DIR)
    print("   (la fenêtre du navigateur reste ouverte — fermez-la vous-même)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
