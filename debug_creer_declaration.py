"""
debug_creer_declaration.py — test de diagnostic, session Edge pilotée à la main.

But: comprendre CE QUE BADR renvoie quand on clique sur "Créer une déclaration",
dans une session où c'est l'UTILISATEUR qui a ouvert Edge, navigué et saisi son login.
Le script ne fait qu'UNE action (ouvrir DEDOUANEMENT puis cliquer "Créer une déclaration")
puis rapporte l'état de la page: URL, titre, messages d'erreur, capture d'écran, source.

Ce fichier NE FAIT QUE REGARDER ET RAPPORTER. Il ne masque rien, ne falsifie rien,
ne modifie aucun en-tête ni le flag webdriver. Si BADR signale le clic, le script
l'affichera tel quel — c'est le but du diagnostic.

--------------------------------------------------------------------------------
UTILISATION
--------------------------------------------------------------------------------
1) Fermer TOUTES les fenêtres Edge ouvertes.
2) Lancer Edge avec un port de debug, puis l'utiliser NORMALEMENT à la main
   (une seule ligne, à coller dans PowerShell) :

   & "C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe" --remote-debugging-port=9222

   (si Edge est en "Program Files" sans "(x86)", adapter le chemin)

3) Dans cette fenêtre Edge: aller sur BADR, se connecter, arriver sur l'accueil
   (le menu DEDOUANEMENT doit être visible).
4) Lancer ce script:  python debug_creer_declaration.py
   Il se branche sur l'Edge déjà ouvert (port 9222), attend votre "Entrée",
   puis clique une fois et rapporte.

Options:
   --port 9222        port de debug (défaut 9222)
   --no-wait          ne pas attendre l'appui sur Entrée (cliquer tout de suite)
"""
import argparse
import os
import sys
import time
from datetime import datetime

from selenium import webdriver
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

OUT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "debug_out")


def _stamp():
    return datetime.now().strftime("%Y%m%d_%H%M%S")


def attach(port):
    """Se branche sur un Edge DÉJÀ ouvert par l'utilisateur (port de debug)."""
    opts = Options()
    opts.add_experimental_option("debuggerAddress", f"localhost:{port}")
    driver = webdriver.Edge(options=opts)
    return driver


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


def open_dedouanement(driver, wait):
    print("\n📂 Ouverture du menu 'DEDOUANEMENT'...")
    try:
        link = wait.until(EC.element_to_be_clickable(
            (By.XPATH, "//h3[contains(@class,'ui-panelmenu-header')]//a[contains(text(),'DEDOUANEMENT')]")))
        driver.execute_script("arguments[0].scrollIntoView(true);", link)
        link.click()
        print("   ✓ DEDOUANEMENT cliqué")
        time.sleep(2)
        return True
    except Exception as e:
        print(f"   ❌ DEDOUANEMENT introuvable: {e}")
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
    p = argparse.ArgumentParser(description="Diagnostic 'Créer une déclaration' (Edge piloté à la main)")
    p.add_argument("--port", type=int, default=9222, help="port de debug Edge (défaut 9222)")
    p.add_argument("--no-wait", action="store_true", help="cliquer sans attendre Entrée")
    args = p.parse_args(argv)

    print("=" * 70)
    print("Diagnostic 'Créer une déclaration' — session Edge ouverte par l'utilisateur")
    print("Le script observe et rapporte uniquement. Il ne masque/falsifie rien.")
    print("=" * 70)

    try:
        driver = attach(args.port)
    except Exception as e:
        print(f"\n❌ Impossible de se brancher sur Edge (port {args.port}).")
        print("   Avez-vous lancé Edge avec --remote-debugging-port={}?".format(args.port))
        print("   Voir les instructions en haut de ce fichier.")
        print(f"   Détail: {e}")
        return 1

    print(f"\n✓ Branché sur Edge (port {args.port}).")
    print(f"   navigator.webdriver = {driver.execute_script('return navigator.webdriver')}")
    snapshot(driver, "avant")

    if not args.no_wait:
        try:
            input("\n>>> Connectez-vous à BADR et allez sur l'accueil, puis appuyez sur Entrée ici... ")
        except EOFError:
            print("   (pas d'entrée interactive — on continue)")

    wait = WebDriverWait(driver, 15)
    snapshot(driver, "apres_login")

    if not open_dedouanement(driver, wait):
        snapshot(driver, "echec_dedouanement")
        return 2

    if not click_creer(driver, wait):
        snapshot(driver, "echec_creer")
        return 3

    print("\n⏳ Attente de la réponse de BADR (10 s)...")
    time.sleep(10)
    snapshot(driver, "apres_clic")

    print("\n✅ Terminé. Regardez les fichiers dans:", OUT_DIR)
    print("   (la fenêtre Edge reste ouverte — fermez-la vous-même)")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
