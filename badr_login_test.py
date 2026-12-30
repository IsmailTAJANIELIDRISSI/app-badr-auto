from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.microsoft import EdgeChromiumDriverManager
import subprocess
import time
import os
import shutil
import random
import traceback
import glob
import re
import socket
import sys
from openpyxl import load_workbook
from datetime import datetime
from dotenv import load_dotenv
import json
import psutil
import human_pacing as hp  # rythme humain + garde-fous BADR (une seule source pour toutes les pauses)
try:  # couche furtive: souris/clavier CDP humains, cdc_* masqués, upload via dialogue natif, JS humains
    import human_stealth as hs
except Exception as _hs_import_err:  # ne doit jamais empêcher le script de démarrer
    hs = None
    print(f"⚠️  human_stealth indisponible ({_hs_import_err}) — Selenium standard utilisé")

# Import file_utils for partial LTA configuration
try:
    from gui.utils.file_utils import get_lta_partial_info
except ImportError:
    # Fallback if gui module not available
    def get_lta_partial_info(lta_folder_path, folder_name):
        """
        Get partial LTA configuration information
        Note: lta_folder_path should be the LTA folder itself (e.g., './4eme LTA'), not parent
        This fallback implementation expects the full path, unlike file_utils version
        """
        try:
            # Construct path: lta_folder_path already contains the full folder path
            config_path = os.path.join(lta_folder_path, f"{folder_name}_partial_config.json")
            if os.path.exists(config_path):
                with open(config_path, 'r', encoding='utf-8') as f:
                    return json.load(f)
            return None
        except Exception as e:
            print(f"⚠️  Error loading partial config: {e}")
            return None

# Load environment variables
load_dotenv()

# Configuration from .env
EDGE_PATH = os.getenv('EDGE_PATH', r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe")
DRIVER_PATH = os.getenv('DRIVER_PATH', r"C:\Users\pc\Downloads\edgedriver_win64\msedgedriver.exe")
BADR_PASSWORD = os.getenv('BADR_PASSWORD', '')

# Returned by create_etat_depotage() on E2800124 / weight mismatch — caller must NOT run a full ED restart
ED_CREATE_BUSINESS_ERROR = object()

# Cache for driver path to avoid repeated downloads
_CACHED_DRIVER_PATH = None

def _load_lta_license():
    """Load LTA license from config file"""
    try:
        script_dir = os.path.dirname(os.path.abspath(__file__))
        config_path = os.path.join(script_dir, 'config', 'license.json')
        
        if os.path.exists(config_path):
            with open(config_path, 'r', encoding='utf-8') as f:
                config = json.load(f)
                return config.get('LTA_sys_validity', '2026-03-07')
        return '2026-03-07'  # Default fallback
    except:
        return '2026-03-07'

# Load license expiry date from config
LTA_license_expires = _load_lta_license()  

def close_excel_file(file_path):
    """
    Ferme un fichier Excel s'il est ouvert par Excel.

    Passe 1: fermeture ciblée via psutil.Process.open_files() (rapide).
    Passe 2 (fallback garanti): si un processus EXCEL.EXE tourne encore, on force
    la fermeture de TOUS les processus Excel (taskkill), car psutil.open_files()
    NE DÉTECTE PAS TOUJOURS les fichiers verrouillés par Office (limitation connue
    sur Windows) — c'est ce qui laissait le fichier verrouillé malgré cette fonction
    "réussie", causant [WinError 5] Accès refusé lors de l'écriture (os.replace).

    Args:
        file_path: Chemin absolu du fichier Excel à fermer

    Returns:
        bool: True si fichier fermé (ou aucun Excel actif), False si des processus
              Excel restent actifs malgré la fermeture forcée.
    """
    try:
        file_name = os.path.basename(file_path)

        # --- Passe 1: fermeture ciblée (best-effort, peu fiable pour Office) ---
        for proc in psutil.process_iter(['pid', 'name']):
            try:
                if proc.info['name'] and 'EXCEL.EXE' in proc.info['name'].upper():
                    try:
                        for item in proc.open_files():
                            if file_path.lower() in item.path.lower():
                                print(f"      ⚠️  Fichier {file_name} ouvert dans Excel (PID: {proc.info['pid']})")
                                print(f"      🔄 Fermeture du processus Excel...")
                                proc.terminate()
                                proc.wait(timeout=3)
                                print(f"      ✓ Processus Excel fermé")
                                hp.sleep(1)  # Attendre que le fichier soit libéré
                                break
                    except (psutil.AccessDenied, psutil.NoSuchProcess):
                        continue
            except (psutil.NoSuchProcess, psutil.AccessDenied):
                continue

        # --- Passe 2: fermeture forcée de TOUT Excel restant (fallback garanti) ---
        remaining = [p for p in psutil.process_iter(['pid', 'name'])
                     if p.info['name'] and 'EXCEL.EXE' in p.info['name'].upper()]
        if remaining:
            print(f"      🔄 {len(remaining)} processus Excel encore actif(s) — fermeture forcée de tous les Excel...")
            os.system("taskkill /F /IM EXCEL.EXE >nul 2>&1")
            hp.sleep(1)

            max_attempts = 5
            for attempt in range(max_attempts):
                remaining = [p for p in psutil.process_iter(['pid', 'name'])
                             if p.info['name'] and 'EXCEL.EXE' in p.info['name'].upper()]
                if not remaining:
                    break
                if attempt < max_attempts - 1:
                    hp.sleep(1)
                    os.system("taskkill /F /IM EXCEL.EXE >nul 2>&1")

            if remaining:
                print(f"      ⚠️  {len(remaining)} processus Excel encore actifs après fermeture forcée")
                return False
            else:
                print(f"      ✓ Tous les processus Excel fermés")

        return True

    except Exception as e:
        print(f"      ⚠️  Erreur lors de la fermeture Excel: {e}")
        # Continuer quand même, l'opération pourrait réussir
        return True

def get_fresh_profile_path():
    """Crée un chemin unique pour un profil temporaire"""
    timestamp = int(time.time())
    random_id = random.randint(1000, 9999)
    profile_name = f"selenium_edge_temp_{timestamp}_{random_id}"
    profile_path = os.path.join(os.environ['TEMP'], profile_name)
    return profile_path

# Profil Edge persistant: garde les cookies BADR (TSPD_101, BIGipServer~*, JSESSIONID) et l'empreinte
# du navigateur entre les runs, comme un vrai poste utilisateur.
#   BADR_FRESH_PROFILE=1  → ancien comportement (profil temporaire jetable à chaque run)
#   BADR_PROFILE_DIR=...  → dossier de profil personnalisé
def get_profile_path():
    """Chemin du profil Edge utilisé par l'automatisation (persistant par défaut)."""
    if os.getenv("BADR_FRESH_PROFILE", "").strip().lower() in ("1", "true", "yes", "oui"):
        return get_fresh_profile_path()
    custom = os.getenv("BADR_PROFILE_DIR", "").strip()
    if custom:
        return os.path.abspath(custom)
    base = os.getenv("LOCALAPPDATA") or os.environ.get('TEMP', '.')
    return os.path.join(base, "MedAfrica", "badr_edge_profile")

def is_persistent_profile_path(path):
    """Vrai si `path` est le profil persistant (à ne jamais supprimer)."""
    try:
        return os.path.normcase(os.path.abspath(path)) == os.path.normcase(os.path.abspath(get_profile_path()))
    except Exception:
        return False

def get_free_port():
    """Trouve un port libre pour le debugging"""
    import socket
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(('', 0))
        s.listen(1)
        port = s.getsockname()[1]
    return port

# Marqueurs des profils Edge créés par l'automatisation (jamais l'Edge personnel de l'utilisateur)
_AUTOMATION_PROFILE_MARKERS = ("selenium_edge_temp_", "badr_edge_profile")
_ACTIVE_PROFILE_PATH = None

def _automation_edge_processes():
    """Processus msedge appartenant à l'automatisation (profil dédié uniquement)."""
    markers = list(_AUTOMATION_PROFILE_MARKERS)
    if _ACTIVE_PROFILE_PATH:
        markers.append(_ACTIVE_PROFILE_PATH.lower())
        base = os.path.basename(_ACTIVE_PROFILE_PATH).lower()
        if len(base) >= 8:
            markers.append(base)
    out = []
    for p in psutil.process_iter(['pid', 'name', 'cmdline']):
        try:
            name = (p.info.get('name') or '').lower()
            if 'msedge' not in name:
                continue
            cl = ' '.join(p.info.get('cmdline') or []).lower()
            if any(m in cl for m in markers):
                out.append(p)
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    return out

def force_kill_edge_processes():
    """Ferme uniquement les Edge lancés par l'automatisation (profil dédié) : l'Edge personnel
    de l'utilisateur et ses onglets ne sont plus jamais touchés."""
    try:
        max_attempts = 5
        edge_processes = _automation_edge_processes()
        for attempt in range(max_attempts):
            if not edge_processes:
                break
            for p in edge_processes:
                try:
                    p.kill()
                except (psutil.NoSuchProcess, psutil.AccessDenied):
                    pass
            hp.sleep(1)
            edge_processes = _automation_edge_processes()
        if edge_processes:
            print(f"⚠️  {len(edge_processes)} processus Edge d'automatisation encore actifs après {max_attempts} tentatives")
        else:
            print("✓ Processus Edge d'automatisation fermés (Edge personnel préservé)")
    except Exception as e:
        print(f"⚠️  Erreur lors de la fermeture des processus Edge: {e}")

def cleanup_old_profiles():
    """Nettoie les anciens profils temporaires avec gestion des fichiers verrouillés"""
    temp_dir = os.environ['TEMP']
    try:
        for item in os.listdir(temp_dir):
            if item.startswith("selenium_edge_temp_"):
                old_profile = os.path.join(temp_dir, item)
                # Essayer de supprimer avec retries
                max_retries = 3
                for retry in range(max_retries):
                    try:
                        # Vérifier si des processus Edge utilisent encore ce profil
                        edge_processes = [p for p in psutil.process_iter(['pid', 'name', 'exe']) 
                                         if 'msedge' in p.info['name'].lower()]
                        if edge_processes:
                            # Attendre un peu plus si des processus sont encore actifs
                            hp.sleep(2)
                        
                        shutil.rmtree(old_profile)
                        print(f"🧹 Nettoyé: {item}")
                        break
                    except PermissionError as e:
                        if retry < max_retries - 1:
                            # Fichier verrouillé, attendre et réessayer
                            hp.sleep(2)
                            # Essayer de tuer les processus Edge qui pourraient verrouiller le fichier
                            force_kill_edge_processes()
                        else:
                            # Dernière tentative échouée, ignorer silencieusement
                            pass
                    except Exception as e:
                        # Autre erreur, ignorer après la dernière tentative
                        if retry == max_retries - 1:
                            pass
                        else:
                            hp.sleep(1)
    except Exception as e:
        # Ignorer les erreurs de listing
        pass

def find_exact_sheet_file(lta_folder_path, sheet_name):
    """
    Trouve le fichier Excel Sheet correspondant exactement au sheet_name
    (évite de matcher "Sheet 10" quand on cherche "Sheet 1")
    
    Args:
        lta_folder_path: Chemin du dossier LTA
        sheet_name: Nom du sheet (e.g., "Sheet 1", "Sheet 2")
    
    Returns:
        Chemin complet du fichier si trouvé, None sinon
    """
    try:
        # Extraire le numéro exact du sheet (e.g., "Sheet 1" -> 1, "Sheet 10" -> 10)
        match = re.search(r'Sheet\s+(\d+)', sheet_name)
        if not match:
            # Fallback: essayer de prendre le dernier mot comme numéro
            parts = sheet_name.split()
            if parts and parts[-1].isdigit():
                sheet_number = int(parts[-1])
            else:
                print(f"      ⚠️  Impossible d'extraire le numéro de '{sheet_name}'")
                return None
        else:
            sheet_number = int(match.group(1))
        
        # Lister tous les fichiers Sheet*.xlsx dans le dossier
        all_sheet_files = glob.glob(os.path.join(lta_folder_path, "Sheet *.xlsx"))
        
        # Filtrer pour trouver ceux qui correspondent exactement au numéro
        exact_matches = []
        for file_path in all_sheet_files:
            filename = os.path.basename(file_path)
            # Extraire le numéro du nom de fichier (e.g., "Sheet 1.xlsx" -> 1, "Sheet 10 (44).xlsx" -> 10)
            file_match = re.search(r'Sheet\s+(\d+)', filename)
            if file_match:
                file_number = int(file_match.group(1))
                if file_number == sheet_number:
                    exact_matches.append(file_path)
        
        if exact_matches:
            # Si plusieurs fichiers correspondent (e.g., "Sheet 1.xlsx" et "Sheet 1 (44).xlsx"),
            # préférer celui sans parenthèses, ou celui avec le nom le plus simple
            if len(exact_matches) > 1:
                # Trier par longueur de nom (plus court = plus simple = préféré)
                exact_matches.sort(key=lambda x: (len(os.path.basename(x)), os.path.basename(x)))
            return exact_matches[0]
        
        return None
    except Exception as e:
        print(f"      ⚠️  Erreur recherche fichier Sheet: {e}")
        return None

def parse_lta_file(lta_file_path):
    """
    Parse un fichier [X]er LTA.txt et extrait les données structurées.
    
    Détecte automatiquement si le fichier est signé (Line 8 contient série + clé)
    et ajuste les indices de ligne en conséquence.
    
    Returns:
        dict: {
            'signed': bool,
            'lta_name': str,
            'mawb': str,
            'lta_reference': str,
            'shipper_name': str,
            'signed_series': str or None,  # Format: "9913 G"
            'serie': str or None,           # "9913"
            'cle': str or None,             # "G"
            'total_p': int,
            'total_p_brut': int,
            'dums': [
                {
                    'dum_number': int,
                    'p': int,
                    'p_brut': int
                }
            ]
        }
    """
    try:
        with open(lta_file_path, 'r', encoding='utf-8') as f:
            all_lines = f.readlines()
        
        # Filter out completely empty lines for consistent indexing
        lines = [line.rstrip('\n\r') for line in all_lines]
        
        # Extract basic header data (these positions are consistent)
        lta_name = lines[1].strip() if len(lines) > 1 else ""
        mawb = lines[2].strip() if len(lines) > 2 else ""
        lta_reference = lines[3].strip() if len(lines) > 3 else ""
        shipper_name = lines[5].strip() if len(lines) > 5 else ""
        
        # Check Line 8 for signed series format: digits + space(s) + single uppercase letter
        signed = False
        signed_series = None
        serie = None
        cle = None
        
        if len(lines) > 7:
            line_8 = lines[7].strip()
            # Validate format: "9913 G" or "1234  A" (one or more spaces)
            series_pattern = r'^(\d+)\s+([A-Z])$'
            match = re.match(series_pattern, line_8)
            if match:
                signed = True
                serie = match.group(1)
                cle = match.group(2)
                signed_series = f"{serie} {cle}"
        
        # Extract total P and P,BRUT (positions depend on signed status)
        # Line 9: P	[value]
        # Line 10: P,BRUT	[value]
        total_p = 0
        total_p_brut = 0
        
        if len(lines) > 9:
            p_line = lines[9].strip()
            if p_line.startswith('P\t') or p_line.startswith('P '):
                try:
                    total_p = int(p_line.split('\t')[-1].strip())
                except:
                    pass
        
        if len(lines) > 10:
            p_brut_line = lines[10].strip()
            if p_brut_line.startswith('P,BRUT'):
                try:
                    total_p_brut = int(p_brut_line.split('\t')[-1].strip())
                except:
                    pass
        
        # Parse DUM blocks
        dums = []
        i = 0
        while i < len(lines):
            line = lines[i].strip()
            
            # Look for DUM header: "DUM 1", "DUM 2", etc.
            dum_match = re.search(r'DUM\s+(\d+)', line)
            if dum_match:
                dum_number = int(dum_match.group(1))
                dum_p = 0
                dum_p_brut = 0
                
                # Read next few lines for P and P,BRUT values
                for j in range(i+1, min(i+10, len(lines))):
                    dum_line = lines[j].strip()
                    
                    if dum_line.startswith('-----'):
                        break
                    
                    if dum_line.startswith('P\t') or dum_line.startswith('P '):
                        if 'BRUT' not in dum_line:
                            try:
                                dum_p = int(dum_line.split('\t')[-1].strip())
                            except:
                                pass
                    
                    if dum_line.startswith('P,BRUT'):
                        try:
                            dum_p_brut = int(dum_line.split('\t')[-1].strip())
                        except:
                            pass
                
                dums.append({
                    'dum_number': dum_number,
                    'p': dum_p,
                    'p_brut': dum_p_brut
                })
            
            i += 1
        
        return {
            'signed': signed,
            'lta_name': lta_name,
            'mawb': mawb,
            'lta_reference': lta_reference,
            'shipper_name': shipper_name,
            'signed_series': signed_series,
            'serie': serie,
            'cle': cle,
            'total_p': total_p,
            'total_p_brut': total_p_brut,
            'dums': dums
        }
    
    except Exception as e:
        print(f"❌ Erreur parsing fichier LTA {lta_file_path}: {e}")
        return None

def start_fresh_edge():
    """Lance Edge avec un profil complètement nouveau à chaque fois"""
    
    if not os.path.exists(EDGE_PATH):
        alt_path = r"C:\Program Files\Microsoft\Edge\Application\msedge.exe"
        if os.path.exists(alt_path):
            edge_path = alt_path
        else:
            print("❌ Edge introuvable !")
            return None, None
    else:
        edge_path = EDGE_PATH
    
    global _ACTIVE_PROFILE_PATH
    print("🔄 Fermeture des instances Edge d'automatisation...")
    force_kill_edge_processes()
    hp.sleep(2)
    
    cleanup_old_profiles()
    
    profile_path = get_profile_path()
    _ACTIVE_PROFILE_PATH = profile_path
    try:
        os.makedirs(profile_path, exist_ok=True)
    except Exception:
        pass
    if is_persistent_profile_path(profile_path):
        print(f"📁 Profil Edge persistant: {profile_path}")
    else:
        print(f"📁 Nouveau profil: {os.path.basename(profile_path)}")
    
    debug_port = get_free_port()
    print(f"🔌 Port de debug: {debug_port}")
    
    print("🚀 Lancement de Edge (nouvelle instance)...")
    
    command = [
        edge_path,
        f"--remote-debugging-port={debug_port}",
        f"--user-data-dir={profile_path}",
        "--no-first-run",
        "--no-default-browser-check",  # Ne pas demander de définir comme navigateur par défaut
        # UNE SEULE option --disable-features (Edge ne garde que la dernière si elle est répétée):
        # popups/expérience de bienvenue, connexion implicite Microsoft, traduction automatique,
        # détection Windows "fenêtre cachée" (CalculateNativeWinOcclusion) et ralentissement
        # extrême des timers après 5 min en arrière-plan (IntensiveWakeUpThrottling).
        "--disable-features=msEdgeEnableNurturingFramework,msEdgeWelcomeExperience,"
        "msImplicitSignin,Translate,CalculateNativeWinOcclusion,IntensiveWakeUpThrottling",
        # Edge doit continuer à travailler même caché derrière une autre fenêtre (plein écran):
        # sinon il ralentit ses timers et met en pause les animations → les menus PrimeFaces
        # (ex: DEDOUANEMENT → 'Créer une déclaration') restent repliés et ne sont plus cliquables.
        "--disable-background-timer-throttling",
        "--disable-backgrounding-occluded-windows",
        "--disable-renderer-backgrounding",
        "--disable-sync",  # Désactive synchronisation
        "--disable-component-update",  # Désactive mises à jour composants
        "--disable-background-networking",  # Désactive réseau arrière-plan
        "--disable-popup-blocking",  # Permet aux popups (ironiquement, aide parfois)
        "--disable-notifications",  # Désactive notifications système
        "--disable-infobars",  # Désactive barres d'information
        "--disable-extensions",  # Désactive extensions
        "--start-maximized",  # Fenêtre plein écran comme un vrai poste de travail (viewport stable)
        "--hide-crash-restore-bubble",  # Pas de bulle "Restaurer les pages" après un arrêt forcé
        "--disable-session-crashed-bubble",
        # "--disable-web-security",  # Désactive sécurité web (pour automatisation)
    ]
    
    # Handles redirigés vers DEVNULL : Edge ne doit PAS hériter des pipes stdout/stderr du
    # parent (GUI) — sinon le pipe reste ouvert après la fin du script et le GUI se fige
    # (readline() n'atteint jamais EOF et le traceback d'erreur n'est jamais lu).
    subprocess.Popen(command, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    hp.sleep(6)  # Augmenté de 4 à 6 secondes pour laisser Edge se stabiliser complètement
    
    print("✓ Edge lancé avec un profil vierge")
    return profile_path, debug_port

def _get_edge_driver_path():
    """Get Edge driver path with caching and fallback strategy"""
    global _CACHED_DRIVER_PATH
    
    # Return cached path if available
    if _CACHED_DRIVER_PATH:
        if os.path.exists(_CACHED_DRIVER_PATH):
            return _CACHED_DRIVER_PATH
    
    # Strategy 1: Try manual driver path from .env (PRIORITÉ)
    if DRIVER_PATH and os.path.exists(DRIVER_PATH):
        print(f"   ✓ Utilisation driver manuel: {DRIVER_PATH}")
        _CACHED_DRIVER_PATH = DRIVER_PATH
        return DRIVER_PATH
    
    # Strategy 2: Search for msedgedriver.exe in common locations
    common_paths = [
        r"C:\Users\pc\Downloads\edgedriver_win64\msedgedriver.exe",
        r"C:\WebDriver\msedgedriver.exe",
        os.path.join(os.getcwd(), "msedgedriver.exe"),
        os.path.join(os.path.expanduser("~"), "Downloads", "msedgedriver.exe")
    ]
    
    for path in common_paths:
        if os.path.exists(path):
            print(f"   ✓ Driver trouvé: {path}")
            _CACHED_DRIVER_PATH = path
            return path
    
    # Strategy 3: Try webdriver-manager as last resort (offline fallback)
    try:
        print("   📥 Tentative téléchargement driver auto (webdriver-manager)...")
        from webdriver_manager.microsoft import EdgeChromiumDriverManager
        
        # Set timeout for download
        os.environ['WDM_TIMEOUT'] = '10'  # 10 seconds timeout
        
        driver_path = EdgeChromiumDriverManager().install()
        if driver_path and os.path.exists(driver_path):
            print(f"   ✓ Driver auto installé: {driver_path}")
            _CACHED_DRIVER_PATH = driver_path
            return driver_path
    except Exception as e:
        print(f"   ⚠️  Échec webdriver-manager: {str(e)[:100]}")
    
    print("   ❌ Aucun driver trouvé")
    return None

def connect_to_edge(debug_port):
    """Se connecte à l'instance Edge lancée avec vérifications"""
    
    try:
        # Vérifier que le port de debug est accessible
        max_connection_attempts = 3
        for attempt in range(max_connection_attempts):
            try:
                # Tester la connexion au port de debug
                sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                sock.settimeout(2)
                result = sock.connect_ex(('localhost', debug_port))
                sock.close()
                if result == 0:
                    break
            except:
                pass
            
            if attempt < max_connection_attempts - 1:
                print(f"   ⏳ Attente du port de debug... (tentative {attempt + 1}/{max_connection_attempts})")
                hp.sleep(2)
            else:
                print(f"❌ Port de debug {debug_port} non accessible après {max_connection_attempts} tentatives")
                return None
        
        edge_options = Options()
        edge_options.add_experimental_option("debuggerAddress", f"localhost:{debug_port}")
        
        # Add options to handle SSL certificates
        edge_options.add_argument('--ignore-certificate-errors')
        edge_options.add_argument('--ignore-ssl-errors')
        edge_options.add_argument('--allow-insecure-localhost')
        edge_options.accept_insecure_certs = True
        
        # Get driver path with fallback strategy
        print("🔗 Connexion à Edge...")
        driver_path = _get_edge_driver_path()
        
        if not driver_path:
            print("❌ Impossible de trouver ou télécharger le driver Edge")
            print("💡 Solutions:")
            print("   1. Télécharger manuellement: https://developer.microsoft.com/en-us/microsoft-edge/tools/webdriver/")
            print("   2. Placer msedgedriver.exe dans: C:\\WebDriver\\")
            print("   3. Configurer DRIVER_PATH dans .env")
            return None
        
        service = Service(driver_path)
        driver = webdriver.Edge(service=service, options=edge_options)
        
        # Vérifier que la fenêtre est toujours ouverte
        try:
            driver.current_window_handle
            print("✓ Connecté avec succès !")
        except Exception as e:
            print(f"❌ Fenêtre Edge fermée immédiatement après connexion: {e}")
            try:
                driver.quit()
            except:
                pass
            return None
        
        return driver
        
    except Exception as e:
        print(f"❌ Erreur de connexion: {e}")
        return None

# Marqueurs permettant de distinguer la page de connexion BADR de l'accueil authentifié.
# Important: hab_login.xhtml vit SOUS /badr/views/... → une URL qui contient /badr/views
# ne prouve JAMAIS qu'une session est active (c'est ce bug qui a fait sauter le login).
_LOGIN_URL_MARKERS = ('/badr/login', 'hab_login')
_LOGIN_FIELD_IDS = ('connexionForm:pwdConnexionId', 'connexionForm:login')
_HOME_MARKER_IDS = ('iframeMenu',)


def _badr_page_state(driver):
    """État réel de la page BADR courante : ('login' | 'home' | 'unknown', url).

    - 'login'   : formulaire de connexion présent (champ mot de passe / bouton Connexion)
                  ou URL de connexion (…/badr/Login, …/hab_login.xhtml).
    - 'home'    : session active — menu iframe présent (iframeMenu) et aucun formulaire
                  de connexion (l'accueil authentifié contient <iframe id="iframeMenu">).
    - 'unknown' : ni l'un ni l'autre (chargement, page intermédiaire, erreur…).
    """
    try:
        driver.switch_to.default_content()
    except Exception:
        pass
    try:
        cur_url = driver.current_url or ''
    except Exception:
        cur_url = ''
    url_l = cur_url.lower()

    has_login_form = False
    for fid in _LOGIN_FIELD_IDS:
        try:
            if driver.find_elements(By.ID, fid):
                has_login_form = True
                break
        except Exception:
            pass
    has_menu = False
    for mid in _HOME_MARKER_IDS:
        try:
            if driver.find_elements(By.ID, mid):
                has_menu = True
                break
        except Exception:
            pass

    if has_login_form or any(m in url_l for m in _LOGIN_URL_MARKERS):
        return 'login', cur_url
    if has_menu or 'hab_index' in url_l:
        return 'home', cur_url
    return 'unknown', cur_url


def _badr_login_error_text(driver):
    """Texte d'erreur affiché sur la page de connexion (growl / messages PrimeFaces), si présent."""
    chunks = []
    try:
        for el in driver.find_elements(
                By.CSS_SELECTOR,
                ".ui-growl-message, .ui-growl-title, .ui-message-error-detail, .ui-messages-error-summary"):
            try:
                txt = (el.text or '').strip()
            except Exception:
                txt = ''
            if txt and txt not in chunks:
                chunks.append(txt)
    except Exception:
        pass
    return ' | '.join(chunks)[:300]


def _wait_badr_login_outcome(driver, timeout):
    """Après le clic Connexion : attend la redirection vers l'accueil (iframeMenu) ou
    l'invite « session active » (connexionForm:sessionConnexionId).
    Retourne 'home', 'session' ou 'timeout'."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        hp.sleep(0.75)
        try:
            if driver.find_elements(By.ID, "connexionForm:sessionConnexionId"):
                return 'session'
        except Exception:
            pass
        state, _url = _badr_page_state(driver)
        if state == 'home':
            return 'home'
    return 'timeout'


def _wait_after_session_link_click(driver, timeout):
    """Après le clic « désactiver l'ancienne session » : attend que l'invite
    (connexionForm:sessionConnexionId) disparaisse puis que la redirection aboutisse
    (accueil, ou retour au formulaire de connexion).

    Pendant la redirection l'invite reste un instant dans le DOM : relire tout de suite
    _wait_badr_login_outcome renvoyait 'session' à tort (incident 15:29 : 3 clics en
    boucle puis « Connexion NON aboutie »).
    Retourne 'home', 'login', 'session' (invite toujours là après le délai) ou 'timeout'."""
    deadline = time.time() + timeout
    gone_since = None
    while time.time() < deadline:
        hp.sleep(0.75)
        state, _url = _badr_page_state(driver)
        if state == 'home':
            return 'home'
        try:
            prompt = bool(driver.find_elements(By.ID, "connexionForm:sessionConnexionId"))
        except Exception:
            prompt = True
        if not prompt:
            if gone_since is None:
                gone_since = time.time()
            # relire l'état APRÈS la disparition de l'invite : le document vient de changer
            state2, _url2 = _badr_page_state(driver)
            if state2 in ('home', 'login'):
                return state2
            # page encore transitoire : laisser la redirection finir
            if time.time() - gone_since >= 3:
                return 'timeout'
        else:
            gone_since = None
    try:
        if driver.find_elements(By.ID, "connexionForm:sessionConnexionId"):
            return 'session'
    except Exception:
        pass
    return 'timeout'


_F5_REJECT_MAX_HTML = 60000   # la page de refus F5 ASM est minuscule (quelques centaines d'octets)


def _f5_rejected_page(driver):
    """Détecte la page de refus F5 ASM « Request Rejected » (ex. page de connexion à l'ouverture).
    Retourne (rejetee: bool, support_id: str, titre: str)."""
    title = ''
    html = ''
    try:
        title = driver.title or ''
    except Exception:
        pass
    try:
        html = driver.page_source or ''
    except Exception:
        pass
    low = (title + ' ' + html).lower()
    rejected = (('request rejected' in low) or ('requested url was rejected' in low)
                or ('request url was rejected' in low))
    if rejected and len(html) > _F5_REJECT_MAX_HTML:
        rejected = False   # grande page de l'application, pas la page de refus F5
    sid = ''
    if rejected:
        m = re.search(r'support\s*id\s*(?:is)?\s*:?\s*(\d{5,})', html + ' ' + title, re.I)
        if m:
            sid = m.group(1)
    return rejected, sid, title


def _clear_automation_profile_cookies(driver):
    """Efface les cookies du navigateur d'automatisation (profil dédié badr_edge_profile).
    Remède au rejet F5 « Request Rejected » collant à la session ASM (cookies TSPD/TS).
    Retourne (ok: bool, methode: str, nb_cookies_douane_avant: int|None) — aucune valeur lue."""
    avant = None
    try:
        _all = driver.execute_cdp_cmd("Network.getAllCookies", {}) or {}
        avant = sum(1 for c in (_all.get("cookies") or [])
                    if "douane.gov.ma" in str(c.get("domain") or ""))
    except Exception:
        avant = None
    try:
        driver.execute_cdp_cmd("Network.clearBrowserCookies", {})
        return True, "CDP Network.clearBrowserCookies", avant
    except Exception:
        pass
    try:
        driver.delete_all_cookies()
        return True, "delete_all_cookies()", avant
    except Exception as e:
        return False, f"échec ({e})", avant


def _recover_from_sticky_f5_rejection(driver):
    """Rejet F5 « Request Rejected » à l'ouverture de session : le cookie de session ASM du
    profil d'automatisation est « collant » (même IP, un contexte sans cookie charge la page
    normalement — vérifié le 20/12). On efface les cookies du profil puis on recharge UNE fois
    la page de connexion. Retourne True si la page est chargée sans rejet."""
    rej, sid, title = _f5_rejected_page(driver)
    if not rej:
        return False
    print(f"\n↩️  Page de refus F5 « {title or 'Request Rejected'} » à l'ouverture "
          f"(support ID {sid or '?'}) — cookie de session ASM du profil d'automatisation.")
    print("   → suppression des cookies du profil d'automatisation puis rechargement de la page de connexion...")
    hp.notify_alert("REJET F5 « Request Rejected » à l'ouverture (login)",
                    f"support ID {sid or '?'} — cookie ASM collant : effacement des cookies du profil + page de connexion",
                    "navigation d'ouverture de session (navigate_and_login)")
    hp.sleep(1.0)
    ok, methode, avant = _clear_automation_profile_cookies(driver)
    if not ok:
        print(f"   ❌ Nettoyage des cookies impossible: {methode}")
        return False
    print(f"   ✓ Cookies du profil effacés ({methode}"
          + (f", {avant} cookie(s) douane.gov.ma avant" if avant is not None else "") + ")")
    hp.sleep(0.8)
    try:
        with hp.tolerate_f5_rejection():
            driver.get("https://badr.douane.gov.ma:40444/badr/Login")
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"   ❌ Rechargement de la page de connexion impossible: {e}")
        return False
    rej2, sid2, title2 = _f5_rejected_page(driver)
    if rej2:
        print(f"   ❌ Toujours « Request Rejected » après nettoyage des cookies (support ID {sid2 or '?'}) — arrêt.")
        hp.report_block(f"Page de refus du serveur: {title2[:80] or 'request rejected'}")
        return False
    print("   ✓ Page de connexion rechargée sans rejet F5.")
    hp.notify_alert("RÉCUPÉRATION OK — rejet F5 nettoyé à la connexion",
                    f"support ID {sid or '?'} — cookies effacés, page de connexion chargée sans rejet")
    return True


def navigate_and_login(driver):
    """Navigue vers le site et effectue la connexion"""
    try:
        # Vérifier que la fenêtre est toujours ouverte avant de naviguer
        try:
            driver.current_window_handle
        except Exception as e:
            print(f"❌ Erreur lors de la connexion: {e}")
            return False
        
        print("🌐 Navigation vers le site BADR...")
        try:
            # Page de refus F5 « Request Rejected » tolérée le temps de CETTE navigation :
            # elle vient du cookie de session ASM « collant » du profil d'automatisation et se
            # récupère en effaçant les cookies du profil (ci-dessous), pas en arrêtant le run.
            with hp.tolerate_f5_rejection():
                driver.get("https://badr.douane.gov.ma:40444/badr/Login")
        except Exception as e:
            # Vérifier si la fenêtre est toujours ouverte
            try:
                driver.current_window_handle
                print(f"⚠️  Erreur de navigation (fenêtre toujours ouverte): {e}")
                return False
            except:
                print(f"❌ Erreur lors de la connexion: Message: no such window: target window already closed")
                return False
        # Rejet F5 « Request Rejected » à l'ouverture : cookie de session ASM collant du profil
        # d'automatisation (pas une exclusion d'IP) → cookies du profil effacés, page rechargée.
        _f5_rej, _f5_sid, _f5_title = _f5_rejected_page(driver)
        if _f5_rej:
            if not _recover_from_sticky_f5_rejection(driver):
                print("❌ Page de connexion BADR inaccessible (rejet F5).")
                return False
        print("✓ Navigation réussie !")
        print(f"📄 Titre: {driver.title}")
        
        # Profil persistant: si la session BADR est encore active, le serveur redirige vers
        # l'accueil authentifié (iframeMenu présent, pas de formulaire de connexion).
        # ⚠️ La page de connexion (hab_login.xhtml) vit AUSSI sous /badr/views : on ne se fie
        # jamais à l'URL seule, sinon on saute la saisie du mot de passe et le clic Connexion.
        _state, _cur_url = _badr_page_state(driver)
        if _state == 'home':
            print(f"✓ Session BADR déjà active (profil persistant) → {_cur_url}")
            hp.sleep(1.5)
            return True
        if _state == 'login':
            print(f"🔐 Page de connexion détectée ({_cur_url}) → authentification normale...")
        else:
            print(f"⚠️  Page BADR inattendue ({_cur_url or 'URL inconnue'}) → tentative d'authentification...")
        
        wait = WebDriverWait(driver, 12)
        
        # ÉTAPE 1: Entrer le mot de passe
        print("\n🔐 Saisie du mot de passe...")
        
        if not BADR_PASSWORD:
            print("❌ ERREUR: Mot de passe non configuré dans le fichier .env")
            print("   Veuillez ajouter BADR_PASSWORD=votre_mot_de_passe dans .env")
            return False
        
        try:
            password_field = wait.until(
                EC.presence_of_element_located((By.ID, "connexionForm:pwdConnexionId"))
            )
        except Exception:
            # La page a peut-être fini de charger sur l'accueil (session finalement active).
            _state2, _cur_url2 = _badr_page_state(driver)
            if _state2 == 'home':
                print(f"✓ Session BADR active → {_cur_url2}")
                return True
            print(f"❌ Formulaire de connexion introuvable sur {_cur_url2 or 'page inconnue'} — arrêt (pas de relance).")
            return False
        
        # Vérifier si le champ contient déjà du texte (éviter doublon)
        current_value = password_field.get_attribute('value') or ''
        
        if current_value == BADR_PASSWORD:
            print("✓ Mot de passe déjà présent (correct)")
        elif current_value:
            # Champ contient autre chose - nettoyer et ressaisir
            print(f"   ⚠️  Champ contient '{current_value[:3]}...' - nettoyage...")
            password_field.clear()
            hp.sleep(0.5)
            password_field.send_keys(BADR_PASSWORD)
            print("✓ Mot de passe saisi (après nettoyage)")
        else:
            # Champ vide - saisie normale
            password_field.send_keys(BADR_PASSWORD)
            print("✓ Mot de passe saisi")
        
        # Vérifier que la valeur finale est correcte (la saisie peut être doublée par
        # l'auto-remplissage Edge : on revérifie après CHAQUE correction, 3 essais max)
        final_value = password_field.get_attribute('value') or ''
        for _fix in range(3):
            if final_value == BADR_PASSWORD:
                break
            print(f"   ⚠️  ATTENTION: Valeur finale incorrecte (longueur: {len(final_value)} vs attendu: {len(BADR_PASSWORD)})")
            password_field.clear()
            hp.sleep(0.5)
            password_field.send_keys(BADR_PASSWORD)
            hp.sleep(0.3)
            final_value = password_field.get_attribute('value') or ''
            print(f"   ✓ Correction appliquée (longueur: {len(final_value)})")
        if final_value != BADR_PASSWORD:
            print(f"   ❌ Mot de passe toujours incorrect après correction (longueur: {len(final_value)} vs attendu: {len(BADR_PASSWORD)}) — clic Connexion ANNULÉ.")
            return False
        
        hp.sleep(1)
        
        # ÉTAPE 2: Cliquer sur le bouton de connexion
        print("\n🖱️ Clic sur Connexion...")
        login_button = wait.until(
            EC.element_to_be_clickable((By.ID, "connexionForm:login"))
        )
        login_button.click()
        print("✓ Connexion cliquée - attente de la redirection...")

        # ÉTAPE 3: Attendre la redirection vers l'accueil (iframeMenu) ou l'invite
        # « session active » — on vérifie l'état réel de la page, jamais à l'aveugle.
        outcome = _wait_badr_login_outcome(driver, 20)

        if outcome == 'session':
            print("⚠️  Session active détectée!")
            for _sess_try in range(3):
                print("🔄 Clic pour désactiver l'ancienne session...")
                try:
                    session_link = wait.until(
                        EC.element_to_be_clickable((By.ID, "connexionForm:sessionConnexionId"))
                    )
                    session_link.click()
                    print("✓ Ancienne session désactivée, attente de la redirection...")
                except hp.BadrBlocked:
                    raise
                except Exception as e:
                    # Page re-rendue par PrimeFaces entre la recherche du lien et le clic
                    # (stale element reference) : on recherche le lien à nouveau au lieu
                    # d'abandonner la connexion.
                    if "stale element" not in str(e).lower():
                        raise
                    print(f"   ⚠️  Lien « session active » périmé (page re-rendue) — nouvel essai ({_sess_try + 1}/3)")
                    hp.sleep(1)
                    continue
                outcome = _wait_after_session_link_click(driver, 20)
                if outcome != 'session':
                    break
                hp.sleep(1)

        if outcome == 'login':
            # L'ancienne session est désactivée et la page est revenue au formulaire de
            # connexion : on se reconnecte une fois (mot de passe + Connexion).
            print("♻️  Retour au formulaire après désactivation de l'ancienne session — nouvelle tentative de connexion...")
            try:
                pwd2 = wait.until(EC.presence_of_element_located((By.ID, "connexionForm:pwdConnexionId")))
                pwd2.clear()
                hp.sleep(0.4)
                pwd2.send_keys(BADR_PASSWORD)
                hp.sleep(0.6)
                wait.until(EC.element_to_be_clickable((By.ID, "connexionForm:login"))).click()
                print("✓ Connexion cliquée - attente de la redirection...")
                outcome = _wait_badr_login_outcome(driver, 20)
            except hp.BadrBlocked:
                raise
            except Exception as e2:
                print(f"   ⚠️  Nouvelle tentative de connexion: {e2}")

        if outcome == 'home':
            _st, _u = _badr_page_state(driver)
            print(f"✓ Connexion réussie → {_u}")
            return True

        # Toujours sur la page de connexion (ou page inattendue) → arrêt propre SANS relance :
        # une navigation directe vers hab_index.xhtml sans session = rejet F5 « Request Rejected ».
        _st, _u = _badr_page_state(driver)
        if _st == 'login':
            print("❌ Connexion NON aboutie: toujours sur le formulaire de connexion.")
            _err = _badr_login_error_text(driver)
            if _err:
                print(f"   Message affiché: {_err}")
            print("   → Aucune relance automatique (évite un rechargement de page et un blocage F5).")
        else:
            print(f"❌ Connexion NON vérifiée: page inattendue ({_u or 'URL inconnue'}).")
            print("   → Aucune relance automatique.")
        return False
        
    except Exception as e:
        print(f"❌ Erreur lors de la connexion: {e}")
        return False

def save_dum_reference(lta_folder_path, dum_reference):
    """
    Sauvegarde la référence DUM dans le fichier result_LTAS.txt.
    
    Format du fichier:
    [LTA Folder Name] - [LTA Reference]
    [DUM 1 Reference]
    [DUM 2 Reference]
    ***
    
    Args:
        lta_folder_path: Chemin du dossier LTA en cours de traitement
        dum_reference: Référence du DUM (ex: "0139769N")
    """
    try:
        # Fichier de résultats global dans le répertoire de travail
        result_file = os.path.join(os.getcwd(), "result_LTAS.txt")
        
        # Extraire le nom du dossier LTA
        lta_folder_name = os.path.basename(lta_folder_path)
        
        # Chercher le fichier LTA PDF pour obtenir la référence complète
        lta_reference = "UNKNOWN"
        try:
            # Chercher les deux patterns: "*eme LTA - *.pdf" et "*er LTA - *.pdf"
            lta_files = glob.glob(os.path.join(lta_folder_path, "*eme LTA - *.pdf"))
            if not lta_files:
                lta_files = glob.glob(os.path.join(lta_folder_path, "*er LTA - *.pdf"))
            
            if lta_files:
                lta_filename = os.path.basename(lta_files[0])
                # Extraire la référence (sans l'extension .pdf)
                lta_reference = os.path.splitext(lta_filename)[0]
        except Exception as e:
            print(f"      ⚠️  Impossible d'extraire la référence LTA: {e}")
        
        # Vérifier si c'est le premier DUM de ce LTA
        is_first_dum = True
        if os.path.exists(result_file):
            with open(result_file, 'r', encoding='utf-8') as f:
                content = f.read()
                # Si le nom du LTA apparaît déjà, ce n'est pas le premier DUM
                if lta_reference in content:
                    is_first_dum = False
        
        # Écrire dans le fichier
        with open(result_file, 'a', encoding='utf-8') as f:
            # Si c'est le premier DUM, écrire l'en-tête du LTA
            if is_first_dum:
                f.write(f"{lta_reference}\n")
            
            # Écrire la référence du DUM
            f.write(f"{dum_reference}\n")
        
        print(f"      ✓ Référence sauvegardée dans result_LTAS.txt")
        if is_first_dum:
            print(f"         En-tête LTA: {lta_reference}")
        print(f"         Référence DUM: {dum_reference}")
        
    except Exception as e:
        print(f"      ❌ Erreur sauvegarde référence: {e}")
        traceback.print_exc()


def add_lta_separator():
    """
    Ajoute le séparateur *** après le dernier DUM d'un LTA.
    À appeler après avoir traité tous les DUMs d'un LTA.
    """
    try:
        result_file = os.path.join(os.getcwd(), "result_LTAS.txt")
        
        with open(result_file, 'a', encoding='utf-8') as f:
            f.write("***\n\n")
        
        print("   ✓ Séparateur LTA ajouté (***)")
        
    except Exception as e:
        print(f"   ⚠️  Erreur ajout séparateur: {e}")


def _write_excel_cell_atomic(excel_path, cell_position, value, sheet_name='Summary'):
    """
    Write a single cell value to an xlsx file using an atomic temp-file pattern.

    Steps:
      1. If the original is corrupt (BadZipFile) and a .bak exists → restore from .bak
      2. Backup the (now valid) original to .bak
      3. Copy original → .tmp; open .tmp; write cell; save .tmp
      4. os.replace(.tmp → original)  — atomic on all major FSes
      5. Delete .bak on success

    This prevents corruption: if we crash during step 3, the original is untouched.
    The .bak is preserved so the next call can auto-recover.
    """
    import zipfile

    bak_path = excel_path + ".bak"
    _base, _ext = os.path.splitext(excel_path)
    tmp_path = _base + "_tmp" + (_ext or ".xlsx")

    # --- Step 1: detect corruption and restore from backup if needed ---
    def _is_valid_xlsx(path):
        try:
            with zipfile.ZipFile(path, 'r') as z:
                z.read('[Content_Types].xml')
            return True
        except Exception:
            return False

    if not _is_valid_xlsx(excel_path):
        if os.path.exists(bak_path) and _is_valid_xlsx(bak_path):
            print(f"      ⚠️  Original corrompu — restauration automatique depuis sauvegarde...")
            shutil.copy2(bak_path, excel_path)
            print(f"      ✓ Restauré depuis {os.path.basename(bak_path)}")
        else:
            raise Exception(
                "Fichier Excel corrompu et aucune sauvegarde disponible. "
                "Supprimez ou remplacez manuellement le fichier generated_excel."
            )

    # --- Step 2: backup the valid original ---
    shutil.copy2(excel_path, bak_path)

    # --- Step 3: write to temp copy ---
    shutil.copy2(excel_path, tmp_path)
    wb = None
    try:
        wb = load_workbook(tmp_path, data_only=False)
        ws = wb[sheet_name]
        ws[cell_position] = value
        wb.save(tmp_path)
    finally:
        if wb:
            try:
                wb.close()
            except Exception:
                pass

    # --- Step 4: atomic replace (retry on PermissionError / WinError 5 - transient lock) ---
    _replace_retries = 5
    for _r in range(_replace_retries):
        try:
            os.replace(tmp_path, excel_path)
            break
        except PermissionError:
            if _r < _replace_retries - 1:
                hp.sleep(2)
            else:
                raise

    # --- Step 5: remove backup on success ---
    try:
        os.remove(bak_path)
    except Exception:
        pass


def save_dum_series_to_excel(lta_folder_path, dum_number, serie):
    """
    Écrit la série du DUM dans le fichier generated_excel à la position appropriée.
    
    Pattern des positions:
    - DUM 1: C12
    - DUM 2: C19
    - DUM 3: C26
    - DUM 4: C33
    - Pattern: C + (12 + (dum_number - 1) * 7)
    
    Args:
        lta_folder_path: Chemin du dossier LTA
        dum_number: Numéro du DUM (1, 2, 3, 4, etc.)
        serie: Série du DUM (ex: "0139769N")
    """
    max_retries = 3
    retry_delay = 3

    # Locate the generated_excel file once (path doesn't change between retries)
    generated_excel_path = None
    for file in os.listdir(lta_folder_path):
        if file.startswith("generated_excel") and file.endswith(".xlsx"):
            generated_excel_path = os.path.join(lta_folder_path, file)
            break

    if not generated_excel_path:
        print(f"      ⚠️  Fichier generated_excel non trouvé dans {lta_folder_path}")
        return False

    row_number = 12 + (dum_number - 1) * 7
    cell_position = f"C{row_number}"

    # Close Excel only once before the first attempt
    close_excel_file(generated_excel_path)
    hp.sleep(1.5)

    for attempt in range(max_retries):
        try:
            if attempt > 0:
                print(f"      🔄 Tentative {attempt + 1}/{max_retries}...")
                close_excel_file(generated_excel_path)
                hp.sleep(retry_delay)

            _write_excel_cell_atomic(generated_excel_path, cell_position, serie)

            print(f"      ✓ Série écrite dans generated_excel")
            print(f"         Cellule {cell_position}: {serie}")
            return True

        except Exception as e:
            if attempt < max_retries - 1:
                print(f"      ⚠️  Erreur tentative {attempt + 1}: {e}")
                print(f"      ⏳ Nouvelle tentative dans {retry_delay}s...")
            else:
                print(f"      ❌ Erreur écriture série dans generated_excel après {max_retries} tentatives: {e}")
                traceback.print_exc()
                return False

    return False

def detect_blocage_from_lta_file(lta_folder_path):
    """
    Détecte si un LTA est un "blocage" en vérifiant la ligne 5 du fichier [X]eme LTA.txt
    
    Returns:
        dict: {
            'is_blocage': bool,
            'original_weight': float or None,  # Line 12
            'blocked_weight': float or None,    # Line 13
            'corrected_weight': float or None   # Line 12 - Line 13
        }
    """
    try:
        # Trouver le fichier [X]eme LTA.txt dans le répertoire parent
        lta_name = os.path.basename(lta_folder_path)
        parent_dir = os.path.dirname(lta_folder_path)
        
        # Si parent_dir est vide, utiliser le répertoire courant
        if not parent_dir:
            parent_dir = "."
        
        # DEBUG: Afficher les chemins
        print(f"      🔍 Recherche fichier blocage:")
        print(f"         Dossier LTA: {lta_folder_path}")
        print(f"         Nom LTA: {lta_name}")
        print(f"         Parent dir: {parent_dir}")
        
        # Chercher le fichier avec le pattern [X]eme LTA.txt ou [X]er LTA.txt
        lta_txt_pattern = lta_name.replace(" ", "").lower()  # "7emelta"
        print(f"         Pattern recherché: {lta_txt_pattern}.txt")
        
        lta_txt_file = None
        try:
            files_found = []
            for file in os.listdir(parent_dir):
                # Ignorer les dossiers, ne chercher que les fichiers .txt
                file_path = os.path.join(parent_dir, file)
                if not os.path.isfile(file_path):
                    continue  # Ignorer les dossiers
                
                if not file.lower().endswith('.txt'):
                    continue  # Ignorer les non-.txt
                
                files_found.append(file)
                file_pattern = file.lower().replace(" ", "").replace(".txt", "")
                if file_pattern == lta_txt_pattern:
                    lta_txt_file = file_path
                    print(f"         ✓ Fichier trouvé: {file}")
                    break
            
            if not lta_txt_file:
                print(f"         ℹ️  Fichier {lta_txt_pattern}.txt non trouvé dans {len(files_found)} fichiers .txt")
        except Exception as list_err:
            print(f"      ⚠️  Erreur lecture répertoire {parent_dir}: {list_err}")
            return {'is_blocage': False, 'original_weight': None, 'blocked_weight': None, 'corrected_weight': None}
        
        if not lta_txt_file:
            print(f"      ℹ️  Fichier LTA txt non trouvé - traitement normal")
            return {'is_blocage': False, 'original_weight': None, 'blocked_weight': None, 'corrected_weight': None}
        
        # Lire le fichier
        with open(lta_txt_file, 'r', encoding='utf-8') as f:
            lines = [line.rstrip('\n\r') for line in f.readlines()]
        
        # Vérifier la ligne 5 (index 4)
        if len(lines) <= 4:
            return {'is_blocage': False, 'original_weight': None, 'blocked_weight': None, 'corrected_weight': None}
        
        line_5 = lines[4].strip().lower()
        
        # Détecter les variantes de "blocage"
        is_blocage = any(keyword in line_5 for keyword in ['blocage', 'blocag', 'blocaj'])
        
        if not is_blocage:
            return {'is_blocage': False, 'original_weight': None, 'blocked_weight': None, 'corrected_weight': None}
        
        # C'est un blocage - extraire les poids des lignes 12 et 13
        print(f"\n   ⚠️  BLOCAGE DÉTECTÉ (Ligne 5: '{lines[4]}')")
        
        original_weight = None
        blocked_weight = None
        
        # Ligne 12 (index 11): Poids original
        if len(lines) > 11:
            try:
                original_weight = float(lines[11].strip())
                print(f"      📊 Poids original (Ligne 12): {original_weight} kg")
            except ValueError:
                print(f"      ⚠️  Ligne 12 non numérique: '{lines[11]}'")
        
        # Ligne 13 (index 12): Poids bloqué
        if len(lines) > 12:
            try:
                blocked_weight = float(lines[12].strip())
                print(f"      📊 Poids bloqué (Ligne 13): {blocked_weight} kg")
            except ValueError:
                print(f"      ⚠️  Ligne 13 non numérique: '{lines[12]}'")
        
        # Calculer le poids corrigé
        corrected_weight = None
        if original_weight is not None and blocked_weight is not None:
            corrected_weight = round(original_weight - blocked_weight, 3)
            print(f"      🧮 Poids corrigé calculé: {original_weight} - {blocked_weight} = {corrected_weight} kg")
            
            if corrected_weight < 0:
                print(f"      ⚠️  AVERTISSEMENT: Poids corrigé négatif ({corrected_weight} kg) - utilisation valeur absolue")
                corrected_weight = abs(corrected_weight)
        else:
            print(f"      ❌ Impossible de calculer le poids corrigé (données manquantes)")
        
        return {
            'is_blocage': True,
            'original_weight': original_weight,
            'blocked_weight': blocked_weight,
            'corrected_weight': corrected_weight
        }
    
    except Exception as e:
        print(f"      ❌ Erreur détection blocage: {e}")
        return {'is_blocage': False, 'original_weight': None, 'blocked_weight': None, 'corrected_weight': None}


# ======================================================================
# Helpers ED ouvert (onglets Quantités / LTA) — blocage + partiel
# ======================================================================

def open_ed_tab(driver, wait, tab_id, label):
    """Ouvre un onglet de l'ED ouvert (ex: 'mainTab:tab3' = Quantités, 'mainTab:tab4' = LTA)."""
    for attempt in range(3):
        try:
            wait_for_ui_blocker_disappear(driver, timeout=10)
            # Fermer les messages qui peuvent intercepter le clic
            for btn in driver.find_elements(By.CSS_SELECTOR, "a.ui-messages-close"):
                try:
                    if btn.is_displayed():
                        btn.click()
                        hp.sleep(0.3)
                except Exception:
                    pass
            tab_link = wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, f"a[href='#{tab_id}']")))
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", tab_link)
            try:
                tab_link.click()
            except Exception:
                driver.execute_script("arguments[0].click();", tab_link)
            hp.sleep(2)
            wait_for_ui_blocker_disappear(driver, timeout=10)
            if driver.find_element(By.ID, tab_id).is_displayed():
                print(f"      ✓ Onglet {label} ouvert")
                return True
        except Exception as e:
            print(f"      ⚠️  Tentative {attempt + 1}/3 ouverture onglet {label}: {e}")
            hp.sleep(1)
    print(f"      ❌ Impossible d'ouvrir l'onglet {label}")
    return False


def _parse_badr_number(text):
    """'1 329,10' / '1329.1' / '1848' → float, None si illisible."""
    s = str(text or '').strip().replace(' ', '').replace(' ', '')
    if not s:
        return None
    if ',' in s and '.' in s:
        s = s.replace('.', '').replace(',', '.') if s.rfind(',') > s.rfind('.') else s.replace(',', '')
    else:
        s = s.replace(',', '.')
    try:
        return float(s)
    except ValueError:
        return None


_ED_LOT_ROW_SELECTORS = ["tbody#mainTab\\:j_id_ku_data tr[data-ri]",
                         "table[id*='j_id_ku'] tbody tr[data-ri]",
                         "tbody tr[data-ri]"]

_ED_LOTS_PAGE_JS = """
var rows = document.querySelectorAll(arguments[0]);
if (!rows.length) return null;
var table = rows[0].closest('table');
rows = Array.prototype.filter.call(rows, function (r) { return r.closest('table') === table; });
var heads = table ? Array.prototype.map.call(table.querySelectorAll('thead th'),
    function (th) { return (th.innerText || '').trim(); }) : [];
var data = Array.prototype.map.call(rows, function (r) {
    return Array.prototype.map.call(r.children, function (td) { return (td.innerText || '').trim(); });
});
return {heads: heads, rows: data};
"""


def read_ed_lots_table(driver):
    """
    Lit TOUS les lots du tableau de l'onglet LTA (toutes les pages).
    Les colonnes 'contenant' / 'poids' sont repérées par l'en-tête du tableau.

    Returns:
        dict {'lots': [{'numero', 'reference', 'contenants', 'poids'}],
              'has_contenants_col': bool, 'has_poids_col': bool}
    """
    import unicodedata

    def norm(t):
        return unicodedata.normalize('NFKD', t or '').encode('ascii', 'ignore').decode().lower()

    def first_page_selector():
        for sel in _ED_LOT_ROW_SELECTORS:
            if driver.find_elements(By.CSS_SELECTOR, sel):
                return sel
        return None

    # Revenir à la première page du tableau
    try:
        first_btn = driver.find_element(By.CSS_SELECTOR, "span.ui-paginator-first")
        if "ui-state-disabled" not in (first_btn.get_attribute("class") or ""):
            first_btn.click()
            hp.sleep(2)
            wait_for_ui_blocker_disappear(driver, timeout=5)
    except Exception:
        pass

    lots, seen = [], set()
    has_cont = has_poids = False
    for _page in range(50):
        selector = first_page_selector()
        page = driver.execute_script(_ED_LOTS_PAGE_JS, selector) if selector else None
        if page:
            heads = [norm(h) for h in page.get('heads') or []]
            cont_idx = next((i for i, h in enumerate(heads) if 'contenant' in h), None)
            poids_idx = next((i for i, h in enumerate(heads) if 'poids' in h), None)
            has_cont = has_cont or cont_idx is not None
            has_poids = has_poids or poids_idx is not None
            for cells in page.get('rows') or []:
                if len(cells) < 3:
                    continue
                key = (cells[0], cells[2])
                if key in seen:
                    continue
                seen.add(key)
                cont = _parse_badr_number(cells[cont_idx]) if cont_idx is not None and cont_idx < len(cells) else None
                poids = _parse_badr_number(cells[poids_idx]) if poids_idx is not None and poids_idx < len(cells) else None
                lots.append({'numero': cells[0], 'reference': cells[2],
                             'contenants': int(cont) if cont is not None else None, 'poids': poids})
        # Page suivante
        try:
            next_btn = driver.find_element(By.CSS_SELECTOR, "span.ui-paginator-next")
            if "ui-state-disabled" in (next_btn.get_attribute("class") or ""):
                break
            next_btn.click()
            hp.sleep(2)
            wait_for_ui_blocker_disappear(driver, timeout=5)
        except Exception:
            break
    return {'lots': lots, 'has_contenants_col': has_cont, 'has_poids_col': has_poids}


def _accept_open_alerts(driver, max_alerts=3):
    """Accepte les alertes JS ouvertes (ex: 'Les modifications apportées à cette section
    peuvent être perdues. Voulez-vous continuer ?'). Retourne le nombre d'alertes acceptées."""
    accepted = 0
    for _ in range(max_alerts):
        try:
            alert = driver.switch_to.alert
            text = alert.text
            alert.accept()
            accepted += 1
            print(f"         ✓ Alerte acceptée: {text[:80]}")
            hp.sleep(1)
        except Exception:
            break
    return accepted


def _ensure_in_ed_iframe(driver):
    """Se placer dans l'iframe qui contient les onglets de l'ED (mainTab), sans recharger la page."""
    try:
        if driver.find_elements(By.CSS_SELECTOR, "a[href='#mainTab:tab4']"):
            return True
    except Exception:
        pass
    try:
        driver.switch_to.default_content()
        frames = driver.find_elements(By.ID, "iframeMenu") or driver.find_elements(By.TAG_NAME, "iframe")
        if frames:
            driver.switch_to.frame(frames[0])
            hp.sleep(1)
        return bool(driver.find_elements(By.CSS_SELECTOR, "a[href='#mainTab:tab4']"))
    except Exception:
        return False


def _delete_lot_by_reference(driver, wait, lot_reference):
    """
    Onglet LTA: supprime le lot dont la référence est EXACTEMENT lot_reference (toutes les
    pages). Sert à retirer un lot à moitié créé (en-tête validé, ligne manquante) avant de
    le recréer, pour ne pas avoir deux lots avec la même référence. Retourne True si supprimé.
    """
    try:
        first_btn = driver.find_element(By.CSS_SELECTOR, "span.ui-paginator-first")
        if "ui-state-disabled" not in (first_btn.get_attribute("class") or ""):
            first_btn.click()
            hp.sleep(2)
    except Exception:
        pass
    for _page in range(50):
        rows = []
        for sel in _ED_LOT_ROW_SELECTORS:
            rows = driver.find_elements(By.CSS_SELECTOR, sel)
            if rows:
                break
        for row in rows:
            try:
                cells = row.find_elements(By.TAG_NAME, "td")
                if len(cells) < 3 or cells[2].text.strip() != lot_reference:
                    continue
                cells[0].find_element(By.TAG_NAME, "a").click()
                hp.sleep(2)
                wait.until(EC.element_to_be_clickable((By.ID, "mainTab:btn_supprimer_lot"))).click()
                hp.sleep(3)
                _accept_open_alerts(driver)
                print(f"         🗑️  Lot incomplet {lot_reference} supprimé (il va être recréé)")
                return True
            except Exception as e:
                print(f"         ⚠️  Suppression du lot incomplet {lot_reference} impossible: {e}")
                return False
        try:
            next_btn = driver.find_element(By.CSS_SELECTOR, "span.ui-paginator-next")
            if "ui-state-disabled" in (next_btn.get_attribute("class") or ""):
                break
            next_btn.click()
            hp.sleep(2)
        except Exception:
            break
    return False


def recover_ed_lot_form(driver, wait, lot_reference=None):
    """
    Après une erreur pendant la création d'un lot (ex: 'stale element' à la saisie ICE):
    reste sur la MÊME déclaration — pas de refresh, pas de retour à l'accueil (un refresh de
    BADR fait perdre la déclaration en cours et ramène à l'accueil).
      1. accepte les alertes ouvertes, se replace dans l'iframe de l'ED;
      2. onglet Quantités puis onglet LTA (réinitialise le formulaire du lot);
      3. si le lot en cours (lot_reference) a déjà été enregistré à moitié, le supprime;
      4. attend que le bouton 'Nouveau' lot soit cliquable.
    Retourne True si le bouton 'Nouveau' lot est disponible.
    """
    print("      🔧 Récupération sur la même déclaration (Quantités → LTA), sans rafraîchir la page...")
    _accept_open_alerts(driver)
    if not _ensure_in_ed_iframe(driver):
        print("         ⚠️  Onglets de l'ED introuvables")
        return False

    for tab_id, label in (('mainTab:tab3', 'Quantités'), ('mainTab:tab4', 'LTA')):
        if _f5_abort_lot():
            return False
        try:
            try:
                wait_for_ui_blocker_disappear(driver, timeout=10)
            except Exception:
                _accept_open_alerts(driver)
            if _f5_abort_lot():
                return False
            link = driver.find_element(By.CSS_SELECTOR, f"a[href='#{tab_id}']")
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", link)
            try:
                link.click()
            except Exception:
                driver.execute_script("arguments[0].click();", link)
            hp.sleep(1.5)
            _accept_open_alerts(driver)
            try:
                wait_for_ui_blocker_disappear(driver, timeout=10)
            except Exception:
                _accept_open_alerts(driver)
            if _f5_abort_lot():
                return False
            print(f"         ✓ Onglet {label}")
        except Exception as e:
            print(f"         ⚠️  Onglet {label}: {e}")
            _accept_open_alerts(driver)

    if lot_reference:
        _delete_lot_by_reference(driver, wait, lot_reference)

    try:
        WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_lot')]")))
        print("         ✓ Bouton 'Nouveau' lot disponible")
        return True
    except Exception:
        print("         ⚠️  Bouton 'Nouveau' lot non disponible après récupération")
        return False


# ======================================================================
# Lignes de lot mal enregistrées (ex. VALIDER ED → "Lot numéro [10] - Ligne lot numéro : [1] :
# NGP non renseigné"): on corrige la ligne DANS l'ED ouvert (onglet LTA → lot N → Lignes
# marchandises → ligne M → re-saisie → Valider), puis SAUVEGARDER + VALIDER — sans recréer l'ED.
# ======================================================================
_LOT_LINE_ERROR_RE = re.compile(
    r"Lot\s+num[ée]ro\s*:?\s*\[\s*(\d+)\s*\]\s*-?\s*Ligne\s+(?:de\s+)?lot\s+num[ée]ro\s*:?\s*\[\s*(\d+)\s*\]\s*:?\s*([^\n]*)",
    re.IGNORECASE)

_ED_LOTS_SCOPE = "[id='mainTab:tabLotsDed']"

_LOT_LINES_JS = """
var body = document.querySelector("tbody[id*='ligne_section_form'][id$='_data']");
if (!body) return null;
return Array.prototype.map.call(body.querySelectorAll('tr[data-ri]'), function (r) {
    return Array.prototype.map.call(r.children, function (td) { return (td.innerText || '').trim(); });
});
"""


def parse_lot_line_errors(error_texts):
    """['Lot numéro [10] - Ligne lot numéro : [1] : NGP non renseigné', ...] →
    [{'lot': 10, 'ligne': 1, 'message': 'NGP non renseigné'}] (sans doublons)."""
    found, seen = [], set()
    for text in error_texts or []:
        for m in _LOT_LINE_ERROR_RE.finditer(text or ''):
            key = (int(m.group(1)), int(m.group(2)))
            if key not in seen:
                seen.add(key)
                found.append({'lot': key[0], 'ligne': key[1], 'message': m.group(3).strip()})
    return found


def read_ed_error_texts(driver):
    """Messages d'erreur BADR affichés (texte non vide, sans doublons)."""
    texts = []
    for el in driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail"):
        try:
            text = (el.text or '').strip()
        except Exception:
            continue
        if text and text not in texts:
            texts.append(text)
    return texts


def _settle(driver, timeout=10):
    """Alertes acceptées + AJAX terminé + plus d'overlay."""
    _accept_open_alerts(driver)
    try:
        _wait_ajax_idle(driver, timeout)
        wait_for_ui_blocker_disappear(driver, timeout=timeout)
    except Exception:
        _accept_open_alerts(driver)


def _safe_click(driver, element):
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
    try:
        element.click()
    except Exception:
        driver.execute_script("arguments[0].click();", element)


def _lots_paginator_click(driver, kind):
    """Clique 'first' / 'next' du paginateur du tableau des lots. False si absent ou désactivé."""
    for sel in (f"{_ED_LOTS_SCOPE} span.ui-paginator-{kind}", f"span.ui-paginator-{kind}"):
        buttons = driver.find_elements(By.CSS_SELECTOR, sel)
        if buttons:
            if "ui-state-disabled" in (buttons[0].get_attribute("class") or ""):
                return False
            _safe_click(driver, buttons[0])
            hp.sleep(1.5)
            _settle(driver)
            return True
    return False


def _lots_table_rows(driver):
    for sel in (f"{_ED_LOTS_SCOPE} tbody tr[data-ri]",) + tuple(_ED_LOT_ROW_SELECTORS):
        rows = driver.find_elements(By.CSS_SELECTOR, sel)
        if rows:
            return rows
    return []


def open_ed_lot_by_numero(driver, numero):
    """Onglet LTA: ouvre le lot dont la colonne N° vaut `numero` (toutes les pages).
    Retourne sa référence (colonne Référence) ou None si introuvable."""
    _lots_paginator_click(driver, 'first')
    for _page in range(50):
        for row in _lots_table_rows(driver):
            try:
                cells = row.find_elements(By.TAG_NAME, "td")
                if len(cells) < 3 or cells[0].text.strip() != str(numero):
                    continue
                reference = cells[2].text.strip()
                _safe_click(driver, cells[0].find_element(By.TAG_NAME, "a"))
                hp.sleep(1.5)
                _settle(driver)
                print(f"         ✓ Lot N°{numero} ouvert ({reference})")
                return reference
            except Exception as e:
                print(f"         ⚠️  Ouverture du lot N°{numero}: {e}")
                return None
        if not _lots_paginator_click(driver, 'next'):
            break
    print(f"         ❌ Lot N°{numero} introuvable dans le tableau des lots")
    return None


def _open_lignes_marchandises_tab(driver):
    try:
        link = WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "a[href='#mainTab:detailLot:cnt_tab1']")))
        _safe_click(driver, link)
        hp.sleep(1)
        _settle(driver)
        return True
    except Exception as e:
        print(f"         ❌ Onglet 'Lignes marchandises' introuvable: {e}")
        return False


def read_lot_lines(driver):
    """Tableau 'Lignes marchandises' du lot ouvert → [{'ligne', 'contenants', 'type', 'poids'}].
    None si le tableau n'est pas affiché."""
    try:
        rows = driver.execute_script(_LOT_LINES_JS)
    except Exception:
        return None
    if rows is None:
        return None
    lines = []
    for cells in rows:
        if len(cells) < 4:
            continue  # ligne "Aucun enregistrement"
        lines.append({'ligne': cells[0], 'contenants': _parse_badr_number(cells[1]),
                      'type': cells[2], 'poids': _parse_badr_number(cells[3])})
    return lines


def _lot_line_ok(line, p, p_brut):
    return bool(line) and line['contenants'] is not None and line['poids'] is not None \
        and int(round(line['contenants'])) == int(round(float(p))) \
        and abs(line['poids'] - float(p_brut)) < 0.01


def _type_lot_field(driver, css, text, label, expected_number=None, hidden_css=None):
    """Saisit `text` dans le champ `css` puis relit la valeur (et le champ caché de
    l'inputNumber si fourni). True si la valeur lue est la bonne."""
    from selenium.webdriver.common.keys import Keys
    for attempt in range(3):
        try:
            _settle(driver, 5)
            field = WebDriverWait(driver, 10).until(EC.element_to_be_clickable((By.CSS_SELECTOR, css)))
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", field)
            field.click()
            field.send_keys(Keys.CONTROL + "a")
            field.send_keys(Keys.DELETE)
            field.send_keys(text)
            if hidden_css:
                field.send_keys(Keys.TAB)  # l'inputNumber recopie la valeur dans son champ caché
            hp.sleep(0.5)
            value = (driver.find_element(By.CSS_SELECTOR, css).get_attribute("value") or '').strip()
            ok = (abs((_parse_badr_number(value) or -1) - expected_number) < 0.01
                  if expected_number is not None else value == text)
            if ok and hidden_css:
                hidden = driver.find_element(By.CSS_SELECTOR, hidden_css).get_attribute("value")
                ok = abs((_parse_badr_number(hidden) or -1) - expected_number) < 0.01
            if ok:
                print(f"         ✓ {label}: {value}")
                return True
            print(f"         ⚠️  Tentative {attempt + 1}/3 {label}: lu '{value}' au lieu de '{text}'")
        except Exception as e:
            print(f"         ⚠️  Tentative {attempt + 1}/3 {label}: {e}")
        hp.sleep(0.5)
    return False


def _ensure_lot_line_ngp(driver, ngp='9999'):
    """NGP présent dans la liste du formulaire de ligne; sinon le saisit et clique '>>'."""
    def present():
        return any((o.get_attribute("value") or '').strip() == ngp for o in driver.find_elements(
            By.CSS_SELECTOR, "select[id$='listNgps_input'] option"))

    if present():
        print(f"         ✓ NGP {ngp} déjà dans la liste")
        return True
    for attempt in range(3):
        if _type_lot_field(driver, "input[id$=':ngp']", ngp, "Code NGP"):
            try:
                _safe_click(driver, driver.find_element(By.CSS_SELECTOR, "button[id$='btn_add_ngp']"))
                hp.sleep(1)
                _settle(driver)
            except Exception as e:
                print(f"         ⚠️  Ajout NGP: {e}")
        if present():
            print(f"         ✓ NGP {ngp} ajouté")
            return True
        print(f"         ⚠️  Tentative {attempt + 1}/3: NGP absent de la liste après ajout")
    return False


def fill_and_confirm_lot_line(driver, ligne_no, p, p_brut, marque, nature='courrier e-commerce', ngp='9999'):
    """Lot ouvert, onglet 'Lignes marchandises' affiché: ouvre la ligne `ligne_no`, re-saisit
    contenants / poids / marque / nature / NGP, clique 'Valider' et relit le tableau.
    True si le tableau montre ensuite les bons contenants et poids."""
    try:
        link = WebDriverWait(driver, 10).until(EC.presence_of_element_located((By.XPATH,
            "//tbody[contains(@id, 'ligne_section_form') and contains(@id, '_data')]"
            f"/tr[@data-ri]/td[1]/a[normalize-space()='{ligne_no}']")))
        _safe_click(driver, link)
        hp.sleep(1)
        _settle(driver)
        WebDriverWait(driver, 10).until(EC.visibility_of_element_located(
            (By.CSS_SELECTOR, "input[id$=':nbrContenants']")))
    except Exception as e:
        print(f"         ❌ Ligne {ligne_no} introuvable dans le lot: {e}")
        return False

    p_int = int(round(float(p)))
    p_brut_f = float(p_brut)
    ok = _type_lot_field(driver, "input[id$=':nbrContenants']", str(p_int), "Nombre contenants",
                         expected_number=p_int)
    ok = _type_lot_field(driver, "input[id$=':poidBru_input']", str(p_brut_f), "Poids brut",
                         expected_number=p_brut_f, hidden_css="input[id$=':poidBru_hinput']") and ok
    ok = _type_lot_field(driver, "textarea[id$=':marqueLib']", marque, "Marque") and ok
    ok = _type_lot_field(driver, "textarea[id$=':marchand']", nature, "Nature marchandise") and ok
    ok = _ensure_lot_line_ngp(driver, ngp) and ok
    if not ok:
        print(f"         ❌ Champs de la ligne {ligne_no} non confirmés — ligne non validée")
        return False

    try:
        _settle(driver, 5)
        _safe_click(driver, WebDriverWait(driver, 10).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, "button[id$='btn_confirmer_ligne']"))))
        hp.sleep(1.5)
        _settle(driver)
    except Exception as e:
        print(f"         ❌ Clic 'Valider' ligne: {e}")
        return False

    lines = read_lot_lines(driver) or []
    line = next((l for l in lines if l['ligne'] == str(ligne_no)), None)
    if _lot_line_ok(line, p_int, p_brut_f):
        print(f"         ✅ Ligne {ligne_no} enregistrée: {p_int} contenants, {line['poids']} kg")
        return True
    print(f"         ❌ Ligne {ligne_no} toujours incorrecte après 'Valider' (lu: {line})")
    return False


def ensure_lot_line_saved(driver, p, p_brut, marque, ligne_no=1):
    """Juste après 'Valider' de la ligne d'un nouveau lot: relit le tableau des lignes.
    Si la ligne a été enregistrée vide / fausse (0 contenant, 0 kg), la corrige sur place.
    True si la ligne est bonne (ou si le tableau ne peut pas être lu: on ne bloque pas)."""
    _settle(driver)
    lines = read_lot_lines(driver)
    if lines is None:
        print("      ℹ️  Tableau des lignes non lisible — vérification ignorée")
        return True
    line = next((l for l in lines if l['ligne'] == str(ligne_no)), None)
    if _lot_line_ok(line, p, p_brut):
        print(f"      ✓ Ligne {ligne_no} vérifiée dans le lot: {line['contenants']:g} contenants, {line['poids']:g} kg")
        return True
    print(f"      ⚠️  Ligne {ligne_no} mal enregistrée par BADR (lu: {line}) — correction sur place...")
    if line is None:
        return False
    return fill_and_confirm_lot_line(driver, ligne_no, p, p_brut, marque)


def repair_ed_lot_lines(driver, wait, lot_errors, expected_lots, marque, index_fallback=True):
    """
    Corrige chaque ligne signalée par BADR: onglet LTA → lot N° → 'Lignes marchandises' →
    ligne → re-saisie → 'Valider'. expected_lots = [{'reference', 'p', 'p_brut'}] dans
    l'ordre de création (N° 1..n). Les valeurs attendues sont retrouvées par la référence
    du lot; sinon (si index_fallback) par sa position N°. Retourne le nombre de lignes corrigées.
    """
    _accept_open_alerts(driver)
    if not _ensure_in_ed_iframe(driver) or not open_ed_tab(driver, wait, 'mainTab:tab4', 'LTA'):
        return 0
    by_reference = {e['reference']: e for e in expected_lots}
    fixed = 0
    for err in lot_errors:
        print(f"\n      🔧 Lot N°{err['lot']} - ligne {err['ligne']}: {err['message'] or 'erreur'}")
        reference = open_ed_lot_by_numero(driver, err['lot'])
        if reference is None:
            continue
        expected = by_reference.get(reference)
        if expected is None and index_fallback and 1 <= err['lot'] <= len(expected_lots):
            expected = expected_lots[err['lot'] - 1]
        if expected is None:
            print(f"         ❌ Lot {reference}: pas un lot créé par l'application — correction manuelle")
            continue
        if _open_lignes_marchandises_tab(driver) and fill_and_confirm_lot_line(
                driver, err['ligne'], expected['p'], expected['p_brut'], marque):
            fixed += 1
    return fixed


def repair_lot_errors_and_revalidate(driver, wait, error_texts, expected_lots, marque,
                                     index_fallback=True, max_rounds=2):
    """
    Après VALIDER de l'ED: si BADR signale des lignes de lot (ex. 'NGP non renseigné'),
    les corrige puis SAUVEGARDER + VALIDER à nouveau, sur le MÊME ED (pas de nouvel ED).
    Returns: (validated: bool, remaining_error_texts: list)
    """
    errors = list(error_texts or [])
    for round_no in range(1, max_rounds + 1):
        lot_errors = parse_lot_line_errors(errors)
        if not lot_errors:
            return False, errors
        print(f"\n   🔧 BADR signale {len(lot_errors)} ligne(s) de lot à corriger "
              f"(passe {round_no}/{max_rounds}) — correction dans le même ED, pas de nouvel ED")
        fixed = repair_ed_lot_lines(driver, wait, lot_errors, expected_lots, marque, index_fallback)
        if fixed == 0:
            print("      ❌ Aucune ligne corrigée — pas de nouvelle validation (correction manuelle)")
            return False, errors
        if fixed < len(lot_errors):
            print(f"      ⚠️  {fixed}/{len(lot_errors)} ligne(s) corrigée(s) — nouvelle validation quand même")
        try:
            _settle(driver)
            click_ed_menu_action(driver, wait, 'SAUVEGARDER', 'secure_174')
            hp.sleep(3)
            _settle(driver)
            click_ed_menu_action(driver, wait, 'VALIDER', 'secure_176')
            hp.sleep(4)
            _settle(driver)
            hp.sleep(2)
        except Exception as e:
            print(f"      ❌ SAUVEGARDER / VALIDER après correction: {e}")
            return False, errors
        errors = read_ed_error_texts(driver)
        if not errors:
            print("      ✅ ED validé après correction des lignes de lot")
            return True, []
        print(f"      ❌ BADR: {errors[0]}")
    return False, errors


def fix_ed_quantites(driver, wait, target_poids=None, target_contenants=None):
    """
    Onglet Quantités de l'ED ouvert: corrige 'Poids brut total (Kg)' et 'Nombre total
    Contenant(s)' UNIQUEMENT s'ils diffèrent des valeurs attendues.
    Sinon BADR refuse la validation (ex: E2800435 — contenants calculés ≠ déclarés).

    Returns:
        bool: True si les deux valeurs sont justes (déjà ou après correction)
    """
    from selenium.webdriver.common.keys import Keys

    print(f"\n   📊 Onglet Quantités: vérification poids brut total / nombre total de contenants...")
    if not open_ed_tab(driver, wait, 'mainTab:tab3', 'Quantités'):
        return False

    def read_poids():
        try:
            hidden = driver.find_element(By.ID, "mainTab:form3:poidsBrutTotal_IT_id_hinput").get_attribute("value")
            value = _parse_badr_number(hidden)
            if value is not None:
                return value
        except Exception:
            pass
        try:
            return _parse_badr_number(driver.find_element(
                By.ID, "mainTab:form3:poidsBrutTotal_IT_id_input").get_attribute("value"))
        except Exception:
            return None

    def read_contenants():
        try:
            value = _parse_badr_number(driver.find_element(
                By.ID, "mainTab:form3:nombreContenantTotal_IT_id").get_attribute("value"))
            return int(value) if value is not None else None
        except Exception:
            return None

    def type_value(field_id, text):
        for attempt in range(3):
            try:
                wait_for_ui_blocker_disappear(driver, timeout=10)
                field = wait.until(EC.element_to_be_clickable((By.ID, field_id)))
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", field)
                field.click()
                field.send_keys(Keys.CONTROL + "a")
                field.send_keys(Keys.DELETE)
                field.send_keys(text)
                field.send_keys(Keys.TAB)
                hp.sleep(1)
                wait_for_ui_blocker_disappear(driver, timeout=5)
                return True
            except Exception as e:
                print(f"         ⚠️  Tentative {attempt + 1}/3 saisie {field_id}: {e}")
                hp.sleep(1)
        return False

    all_ok = True

    if target_poids is not None:
        target_poids = round(float(target_poids), 2)
        current = read_poids()
        if current is not None and abs(current - target_poids) <= 0.005:
            print(f"      ✓ Poids brut total déjà correct: {current} kg")
        else:
            print(f"      ✏️  Poids brut total: {current} → {target_poids} kg")
            type_value("mainTab:form3:poidsBrutTotal_IT_id_input", str(target_poids))
            current = read_poids()
            if current is not None and abs(current - target_poids) <= 0.005:
                print(f"      ✓ Poids brut total corrigé: {current} kg")
            else:
                print(f"      ❌ Poids brut total non confirmé (lu: {current}, attendu: {target_poids})")
                all_ok = False

    if target_contenants is not None:
        target_contenants = int(target_contenants)
        current = read_contenants()
        if current == target_contenants:
            print(f"      ✓ Nombre total de contenants déjà correct: {current}")
        else:
            print(f"      ✏️  Nombre total de contenants: {current} → {target_contenants}")
            type_value("mainTab:form3:nombreContenantTotal_IT_id", str(target_contenants))
            current = read_contenants()
            if current == target_contenants:
                print(f"      ✓ Nombre total de contenants corrigé: {current}")
            else:
                print(f"      ❌ Nombre total de contenants non confirmé (lu: {current}, attendu: {target_contenants})")
                all_ok = False

    return all_ok


def click_ed_menu_action(driver, wait, label, fallback_id):
    """Clique une action du menu de l'ED (ex: 'SAUVEGARDER' / secure_174, 'VALIDER' / secure_176)."""
    try:
        link = wait.until(EC.element_to_be_clickable(
            (By.XPATH, f"//a[contains(@class, 'ui-menuitem-link')]//span[text()='{label}']/parent::a")))
    except Exception:
        link = wait.until(EC.element_to_be_clickable((By.ID, fallback_id)))
    link.click()
    print(f"      ✓ Bouton '{label}' cliqué")


# ----------------------------------------------------------------------
# Checkpoints ED: SAUVEGARDER tous les N lots pendant la saisie de l'onglet LTA
# ----------------------------------------------------------------------
# Si BADR / le PC tombe en cours de route, l'ED existe déjà dans BADR avec les lots
# sauvegardés: on le termine À LA MAIN à partir du dernier checkpoint (référence ED +
# lots restants notés dans <LTA>_ed_checkpoints.json, à côté du fichier shipper .txt).
# Calendrier: 1re sauvegarde après ED_CHECKPOINT_EVERY_LOTS lots (4), puis toutes les
# 2 ou 3 lots au hasard (ED_CHECKPOINT_GAP_MIN..ED_CHECKPOINT_GAP_MAX), ex. 4, 6, 9, 11, 13, 16.
# ED_CHECKPOINT_EVERY_LOTS=0 = désactivé (une seule sauvegarde à la fin).
def _env_int(name, default):
    try:
        return max(0, int(os.getenv(name, str(default))))
    except ValueError:
        return default


ED_CHECKPOINT_EVERY_LOTS = _env_int('ED_CHECKPOINT_EVERY_LOTS', 4)   # 1re sauvegarde
ED_CHECKPOINT_GAP_MIN = max(1, _env_int('ED_CHECKPOINT_GAP_MIN', 2))
ED_CHECKPOINT_GAP_MAX = max(ED_CHECKPOINT_GAP_MIN, _env_int('ED_CHECKPOINT_GAP_MAX', 3))

# État du calendrier de l'ED en cours: un compteur de lots qui repart à 1 (ou recule)
# signifie une nouvelle saisie (nouvel ED, reprise ou redémarrage) → calendrier remis à zéro.
_ED_CKPT_SCHEDULE = {'last': 0, 'next': None}


def reset_ed_checkpoint_schedule(first_gap=None):
    """Remet le calendrier à zéro. first_gap=None → 1re sauvegarde après
    ED_CHECKPOINT_EVERY_LOTS lots; sinon après first_gap lots."""
    first = ED_CHECKPOINT_EVERY_LOTS if first_gap is None else first_gap
    _ED_CKPT_SCHEDULE['last'] = 0
    _ED_CKPT_SCHEDULE['next'] = first


def _random_ed_checkpoint_gap():
    return random.randint(ED_CHECKPOINT_GAP_MIN, ED_CHECKPOINT_GAP_MAX)


def ed_checkpoint_due(lots_done, lots_total):
    """Vrai quand le calendrier tombe sur ce lot (1re fois après 4 lots, puis tous les
    2 ou 3 lots au hasard), jamais après le dernier lot (la sauvegarde finale suit)."""
    if ED_CHECKPOINT_EVERY_LOTS <= 0:
        return False
    if _ED_CKPT_SCHEDULE['next'] is None or lots_done <= _ED_CKPT_SCHEDULE['last']:
        reset_ed_checkpoint_schedule()
    _ED_CKPT_SCHEDULE['last'] = lots_done
    if lots_done >= lots_total or lots_done < _ED_CKPT_SCHEDULE['next']:
        return False
    gap = _random_ed_checkpoint_gap()
    _ED_CKPT_SCHEDULE['next'] = lots_done + gap
    print(f"      💾 Checkpoint au lot {lots_done}/{lots_total} — prochain dans {gap} lot(s)")
    return True


def ed_lots_for_checkpoint(dum_lots_data, ref_fn):
    """Lots de l'ED dans l'ordre de saisie, au format du JSON de checkpoint.
    ref_fn(index_1_based, dum_data) → référence du lot telle que saisie dans BADR."""
    lots = []
    for i, d in enumerate(dum_lots_data, start=1):
        try:
            ref = ref_fn(i, d)
        except Exception:
            ref = None
        lots.append({'n': i, 'reference_lot': ref, 'dum': d.get('dum_name'),
                     'contenants': d.get('p'), 'poids_brut': d.get('p_brut')})
    return lots


def ed_checkpoint_file(lta_folder_path):
    lta_name = os.path.basename(os.path.normpath(lta_folder_path))
    parent_dir = os.path.dirname(os.path.normpath(lta_folder_path)) or "."
    return os.path.join(parent_dir, f"{lta_name.replace(' ', '_')}_ed_checkpoints.json")


def read_ed_saved_reference(driver, attempts=3):
    """Série + Clé de l'ED affichées (table.reference) après SAUVEGARDER, ou None."""
    for attempt in range(attempts):
        try:
            rows = driver.find_element(By.CSS_SELECTOR, "table.reference").find_elements(By.TAG_NAME, "tr")
            if len(rows) >= 2:
                cells = rows[1].find_elements(By.TAG_NAME, "td")
                if len(cells) >= 5:
                    serie, cle = cells[3].text.strip(), cells[4].text.strip()
                    if serie:
                        serie_clean = str(int(serie)) if serie.isdigit() else serie
                        return {'serie': serie, 'cle': cle, 'reference': f"{serie_clean}{cle}"}
        except Exception:
            pass
        if attempt < attempts - 1:
            hp.sleep(1)
    return None


def record_ed_checkpoint(lta_folder_path, ed_key, status, done_lots, remaining_lots,
                         saved_ref=None, lta_reference=None, errors=None, search_ds=None):
    """Écrit (écriture atomique) l'état de l'ED `ed_key` dans <LTA>_ed_checkpoints.json.
    search_ds = (série, clé) de la DS MEAD: critères pour rouvrir l'ED via 'Modifier une Déclaration'.
    Ne lève jamais: un checkpoint illisible ne doit pas arrêter la saisie."""
    path = ed_checkpoint_file(lta_folder_path)
    try:
        data = {}
        if os.path.exists(path):
            try:
                with open(path, encoding='utf-8') as f:
                    data = json.load(f) or {}
            except (OSError, ValueError):
                data = {}
        previous = data.get(ed_key) or {}
        saved_ref = saved_ref or previous.get('ed_reference_sauvegardee')
        entry = {
            'status': status,
            'updated_at': datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            'lta_reference': lta_reference or previous.get('lta_reference'),
            'recherche_serie': (search_ds[0] if search_ds else None) or previous.get('recherche_serie'),
            'recherche_cle': (search_ds[1] if search_ds else None) or previous.get('recherche_cle'),
            'ed_reference_sauvegardee': saved_ref,
            'lots_sauvegardes': len(done_lots),
            'lots_total': len(done_lots) + len(remaining_lots),
            'dernier_lot_sauvegarde': done_lots[-1] if done_lots else None,
            'lots_restants_a_saisir': remaining_lots,
            'lots_sauvegardes_detail': done_lots,
        }
        if errors:
            entry['messages_badr'] = errors
        data[ed_key] = entry
        tmp = path + ".tmp"
        with open(tmp, 'w', encoding='utf-8') as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        os.replace(tmp, path)
        print(f"      ✓ Checkpoint écrit: {os.path.basename(path)} [{ed_key}] — {status}")
    except Exception as e:
        print(f"      ⚠️  Checkpoint non écrit ({path}): {e}")


def pending_ed_checkpoint(lta_folder_path, ed_key):
    """Entrée du JSON si cet ED a été SAUVEGARDÉ dans BADR (checkpoint) mais jamais validé,
    sinon None. Un tel ED est REPRIS (resume_ed_from_checkpoint), jamais recréé (doublon)."""
    path = ed_checkpoint_file(lta_folder_path)
    try:
        with open(path, encoding='utf-8') as f:
            entry = (json.load(f) or {}).get(ed_key)
    except (OSError, ValueError, AttributeError):
        return None
    if not entry or str(entry.get('status', '')).startswith('validé'):
        return None
    return entry


def ed_lot_checkpoint(driver, wait, lta_folder_path, ed_key, done_lots, remaining_lots, lta_reference,
                      search_ds=None):
    """Checkpoint en cours de saisie: SAUVEGARDER l'ED, noter la référence + les lots
    restants dans le JSON, puis revenir sur l'onglet LTA pour continuer les lots.

    Retourne True si on peut continuer à ajouter des lots, False sinon (l'appelant arrête
    l'ED; il est sauvegardé dans BADR jusqu'au dernier checkpoint → à terminer à la main)."""
    print(f"\n   💾 CHECKPOINT: sauvegarde de l'ED après {len(done_lots)} lot(s) "
          f"({len(remaining_lots)} restant(s))...")
    try:
        wait_for_ui_blocker_disappear(driver, timeout=10)
        click_ed_menu_action(driver, wait, 'SAUVEGARDER', 'secure_174')
    except hp.BadrBlocked:
        raise
    except Exception as e:
        # Pas de sauvegarde possible ici: on continue les lots, la sauvegarde finale reste prévue
        print(f"      ⚠️  Checkpoint ignoré (clic SAUVEGARDER impossible: {e}) — on continue les lots")
        return True
    _saved_done, _saw_busy = _wait_save_ajax_complete(driver)
    if f5_challenge_seen():
        # Défi JS F5 ASM en réponse au SAUVEGARDER : rien n'a été sauvegardé, le voile est coincé.
        # Pas de checkpoint (la référence serait illisible) — sortie immédiate, reprise au dernier.
        _f5_abort_lot()
        print("      ❌ Checkpoint interrompu (défi F5 ASM) — reprise au dernier checkpoint après rechargement")
        return False
    if not _saw_busy:
        # Aucune activité AJAX après le clic: sauvegarde probablement NON partie (clic manqué)
        # → ne pas marquer l'ED comme enregistré dans BADR ni écrire un checkpoint trompeur.
        print("      ⚠️  Checkpoint: aucune activité AJAX après SAUVEGARDER (clic manqué ?) — checkpoint non écrit")
        return True
    ED_SAVE_CLICKED['value'] = True  # un ED est désormais enregistré dans BADR
    if not _saved_done:
        print("      ⚠️  Checkpoint: fin de sauvegarde non confirmée dans le délai — on continue les lots")
    hp.sleep(1)

    errors = read_ed_error_texts(driver)
    saved_ref = read_ed_saved_reference(driver)
    if saved_ref:
        print(f"      ✓ ED sauvegardé — référence: {saved_ref['reference']} "
              f"(Série={saved_ref['serie']}, Clé={saved_ref['cle']})")
    else:
        print("      ⚠️  Référence de l'ED non lue après la sauvegarde")
    if errors:
        print(f"      ⚠️  Message(s) BADR après la sauvegarde: {' | '.join(errors)[:300]}")
    record_ed_checkpoint(lta_folder_path, ed_key,
                         f"sauvegardé en cours de saisie ({len(done_lots)} lots) — non validé",
                         done_lots, remaining_lots, saved_ref, lta_reference, errors, search_ds)

    # Retour sur l'onglet LTA pour continuer à ajouter les lots
    try:
        if not _ensure_in_ed_iframe(driver) or not open_ed_tab(driver, wait, 'mainTab:tab4', 'LTA'):
            raise Exception("onglet LTA introuvable après la sauvegarde")
        wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_lot')]")))
        print("      ✓ Retour sur l'onglet LTA — suite des lots")
        return True
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"      ❌ Impossible de reprendre la saisie après le checkpoint: {e}")
        print(f"      👉 ED sauvegardé avec {len(done_lots)} lot(s): terminez-le à la main "
              f"(voir {os.path.basename(ed_checkpoint_file(lta_folder_path))})")
        return False


def _norm_lot_ref(ref):
    return re.sub(r"\s+", "", str(ref or "")).upper()


def write_shipper_ds_line4(lta_folder_path, ds_reference):
    """Ligne 4 du fichier shipper = DS validée (checkpoint 'LTA déjà traité' de la Phase 1)."""
    lta_name = os.path.basename(os.path.normpath(lta_folder_path))
    parent_dir = os.path.dirname(os.path.normpath(lta_folder_path)) or "."
    safe = lta_name.replace(" ", "_")
    exact = os.path.join(parent_dir, f"{safe}_shipper_name.txt")
    files = [exact] if os.path.exists(exact) else glob.glob(os.path.join(parent_dir, f"{safe}_*.txt"))
    if not files:
        print(f"      ⚠️  Fichier shipper introuvable ({safe}_shipper_name.txt) — ligne 4 non écrite")
        return
    try:
        with open(files[0], 'r', encoding='utf-8') as f:
            lines = [line.rstrip('\n') for line in f.readlines()]
        while len(lines) < 4:
            lines.append("")
        lines[3] = ds_reference
        with open(files[0], 'w', encoding='utf-8') as f:
            f.write('\n'.join(lines))
        print(f"      ✓ Référence DS écrite dans {os.path.basename(files[0])} (ligne 4): {ds_reference}")
    except Exception as e:
        print(f"      ⚠️  Écriture ligne 4 du fichier shipper impossible: {e}")


_DECL_ENREG_STATE_JS = """
var i = document.getElementById('rootForm:enregistreeID_input');
var b = document.querySelector("div[id='rootForm:enregistreeID'] div.ui-chkbox-box");
if (!i || !b) return null;
return {input: !!i.checked, box: (b.className || '').indexOf('ui-state-active') >= 0};
"""

_DECL_ENREG_FORCE_JS = """
var want = arguments[0];
var i = document.getElementById('rootForm:enregistreeID_input');
var b = document.querySelector("div[id='rootForm:enregistreeID'] div.ui-chkbox-box");
if (!i || !b) return false;
i.checked = want;
var icon = b.querySelector('span.ui-chkbox-icon');
if (want) { b.classList.add('ui-state-active'); if (icon) icon.classList.add('ui-icon', 'ui-icon-check'); }
else { b.classList.remove('ui-state-active'); if (icon) icon.classList.remove('ui-icon', 'ui-icon-check'); }
i.dispatchEvent(new Event('change', {bubbles: true}));
return true;
"""


def set_declaration_enregistree(driver, checked=False, attempts=3):
    """Formulaire 'Modifier une Déclaration' (rootForm): met la case « Déclaration enregistrée »
    dans l'état voulu et le VÉRIFIE (case cachée + case affichée). Pour modifier un état de
    dépotage la case doit être DÉCOCHÉE (checked=False). True si l'état final est le bon."""
    label = "cochée" if checked else "décochée"
    for attempt in range(attempts):
        state = None
        try:
            state = driver.execute_script(_DECL_ENREG_STATE_JS)
        except Exception:
            pass
        if state is None:
            hp.sleep(1)
            continue
        if state['input'] == checked and state['box'] == checked:
            print(f"         ✓ Case 'Déclaration enregistrée' {label} (vérifiée)")
            return True
        try:
            if state['input'] != state['box']:
                # Case cachée et case affichée en désaccord: un clic les inverserait toutes
                # les deux → on force l'état directement.
                driver.execute_script(_DECL_ENREG_FORCE_JS, checked)
            else:
                _safe_click(driver, driver.find_element(
                    By.CSS_SELECTOR, "div[id='rootForm:enregistreeID'] div.ui-chkbox-box"))
            hp.sleep(0.5)
        except hp.BadrBlocked:
            raise
        except Exception as e:
            print(f"         ⚠️  Tentative {attempt + 1}/{attempts} case 'Déclaration enregistrée': {e}")
    try:
        state = driver.execute_script(_DECL_ENREG_STATE_JS)
    except Exception:
        state = None
    if state and state['input'] == checked and state['box'] == checked:
        print(f"         ✓ Case 'Déclaration enregistrée' {label} (vérifiée)")
        return True
    print(f"         ❌ Case 'Déclaration enregistrée' toujours pas {label} (état: {state})")
    return False


def open_existing_ed_for_modification(driver, wait, serie, cle, ed_ref=None):
    """Depuis l'accueil: MISE EN DOUANE → Modifier une Déclaration (_283) → Etat de Dépotage
    (_336) → Voyage Aérien (_343), puis recherche Bureau 301 / Régime 000 / Année / Série / Clé
    → Valider. True si l'ED est ouvert (onglets de l'ED affichés), on est alors dans l'iframe.

    REPRISE (checkpoint) : la référence de l'ED sauvegardé (ed_reference_sauvegardee du JSON,
    lue dans table.reference après SAUVEGARDER — ex. Série 0006875 / Clé N, réf. 6875N) est
    la clé de recherche PRIORITAIRE. La série/clé DS du fichier shipper (ex. 8799 / G) est la
    déclaration de référence, pas l'ED : essayée case décochée le 20/12 → E2800190.
    La case « Déclaration enregistrée » est TOUJOURS DÉCOCHÉE (et vérifiée) pour modifier un
    état de dépotage. Variantes essayées dans l'ordre (la 1re qui ouvre l'ED gagne) :
      réf. ED checkpoint (série telle quelle, puis sans zéros initiaux)
      → série/clé DS (dernier recours)."""
    _edr = (ed_ref or {}).get('reference') if isinstance(ed_ref, dict) else None
    print(f"\n📂 Ouverture de l'ED sauvegardé: Modifier une Déclaration → Etat de Dépotage → Voyage Aérien "
          f"— réf. ED checkpoint: {_edr or '?'} ; DS shipper: {serie} {cle}")
    try:
        driver.switch_to.default_content()
    except Exception:
        pass
    try:
        link = wait.until(EC.element_to_be_clickable(
            (By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]")))
        driver.execute_script("arguments[0].scrollIntoView(true);", link)
        hp.sleep(0.5)
        link.click()
        print("   ✓ Menu 'MISE EN DOUANE' ouvert")
        hp.sleep(2)
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"   ⚠️  Menu 'MISE EN DOUANE' déjà ouvert ou erreur: {e}")

    for menu_id, label, pause in (("_283", "Modifier une Déclaration", 1),
                                  ("_336", "Etat de Dépotage", 1),
                                  ("_343", "Voyage Aérien", 3)):
        try:
            wait.until(EC.element_to_be_clickable((By.ID, menu_id))).click()
            print(f"   ✓ '{label}' cliqué")
            hp.sleep(pause)
        except hp.BadrBlocked:
            raise
        except Exception as e:
            print(f"   ❌ Menu '{label}' ({menu_id}): {e}")
            return False

    try:
        driver.switch_to.frame(wait.until(EC.presence_of_element_located((By.ID, "iframeMenu"))))
        hp.sleep(2)
    except Exception as e:
        print(f"   ❌ Iframe du formulaire introuvable: {e}")
        return False

    current_year = str(time.strftime("%Y"))
    # Variantes (série, clé) — la 1re qui ouvre l'ED gagne, case TOUJOURS décochée.
    # Priorité à la référence ED du checkpoint JSON (ed_reference_sauvegardee) : c'est
    # l'identifiant de l'ED sauvegardé ; la série/clé DS du shipper ne le retrouve pas.
    variants = []
    try:
        _ed_s = str((ed_ref or {}).get('serie') or '').strip()
        _ed_c = str((ed_ref or {}).get('cle') or '').strip()
    except Exception:
        _ed_s, _ed_c = '', ''
    if _ed_s and _ed_c:
        variants.append((_ed_s, _ed_c))
        _ed_s_clean = _ed_s.lstrip('0') or _ed_s
        if _ed_s_clean != _ed_s:
            variants.append((_ed_s_clean, _ed_c))
    if (str(serie), str(cle)) not in variants:
        variants.append((str(serie), str(cle)))

    for _v_serie, _v_cle in variants:
        _v_label = "décochée"
        print(f"      🔎 Recherche ED (case « Déclaration enregistrée » décochée, "
              f"Série {_v_serie} / Clé {_v_cle})...")
        try:
            wait.until(EC.presence_of_element_located((By.ID, "rootForm:enregistreeID_input")))
        except Exception as e:
            print(f"         ❌ Formulaire de recherche introuvable: {e}")
            return False
        if not set_declaration_enregistree(driver, checked=False):
            # Jamais de recherche avec la case cochée pour modifier un état de dépotage
            print("         ❌ Recherche annulée: la case 'Déclaration enregistrée' doit être décochée")
            return False

        for field_id, value, label in (("rootForm:_bureauId", "301", "Bureau"),
                                       ("rootForm:_regimeId", "000", "Régime"),
                                       ("rootForm:_anneeId", current_year, "Année"),
                                       ("rootForm:_serieId", _v_serie, "Série"),
                                       ("rootForm:_cleId", _v_cle, "Clé")):
            try:
                field = wait.until(EC.presence_of_element_located((By.ID, field_id)))
                field.clear()
                field.send_keys(value)
                print(f"         ✓ {label}: {value}")
                hp.sleep(0.3)
            except hp.BadrBlocked:
                raise
            except Exception as e:
                print(f"         ❌ Saisie {label}: {e}")
                return False

        try:
            wait.until(EC.element_to_be_clickable((By.ID, "rootForm:btnConfir"))).click()
            print("         ✓ Bouton 'Valider' cliqué")
            hp.sleep(3)
            _settle(driver)
            try:
                WebDriverWait(driver, 8).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "a[href='#mainTab:tab4']")))
                print(f"   ✓ ED sauvegardé ouvert en modification (case {_v_label}, "
                      f"Série {_v_serie} / Clé {_v_cle})")
                return True
            except Exception:
                errors = read_ed_error_texts(driver)
                print(f"         ↳ pas trouvé ({errors[0] if errors else 'formulaire ED non affiché'})")
        except hp.BadrBlocked:
            raise
        except Exception as e:
            print(f"         ⚠️  Bouton 'Valider': {e}")

    print(f"   ❌ ED introuvable / non ouvert (variantes essayées: {len(variants)})")
    return False


ICE_NUMBER = "000230731000088"


def add_ed_lot(driver, wait, lot_reference, p, p_brut, marque):
    """Onglet LTA de l'ED ouvert: crée UN lot (même saisie que create_etat_depotage):
    Nouveau → référence / ligne dépotée 1 / ICE → Valider l'en-tête → Nouveau ligne →
    COLIS(216), contenants, poids brut, marque, nature, NGP 9999 → Valider la ligne.
    Lève une exception si une étape échoue (l'appelant récupère puis réessaie)."""
    from selenium.webdriver.common.keys import Keys
    p_int = int(round(float(p or 0)))
    p_brut_f = float(p_brut or 0)
    if p_int <= 0 or p_brut_f <= 0:
        raise Exception(f"Field validation error: P={p} P,BRUT={p_brut}")

    wait_for_ui_blocker_disappear(driver, timeout=10)
    _safe_click(driver, wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_lot')]"))))
    hp.sleep(2)
    _settle(driver)
    if not _type_lot_field(driver, "input[name*='referenceLot_IT_id']", lot_reference, "Référence lot"):
        raise Exception("Field entry error: référence lot")
    if not _type_lot_field(driver, "input[name*='ligneDepotee_IT_id']", "1", "Ligne dépotée"):
        raise Exception("Field entry error: ligne dépotée")

    radio_id = "mainTab:detailLot:entete_section_form:radioChoixDestinataire:1"
    try:
        _safe_click(driver, driver.find_element(By.XPATH,
            f"//input[@id='{radio_id}']/parent::div/following-sibling::div[contains(@class, 'ui-radiobutton-box')]"))
    except Exception:
        driver.execute_script(
            "var r = document.getElementById(arguments[0]);"
            "if (r) { r.checked = true; r.dispatchEvent(new Event('change', {bubbles: true})); }", radio_id)
    print("         ✓ Option ICE sélectionnée")
    hp.sleep(2)
    _settle(driver)
    ice_css = "input[id='mainTab:detailLot:entete_section_form:id_ice']"
    if not _type_lot_field(driver, ice_css, ICE_NUMBER, "ICE"):
        raise Exception("Field entry error: ICE")
    driver.find_element(By.CSS_SELECTOR, ice_css).send_keys(Keys.TAB)
    hp.sleep(3)
    _settle(driver)

    _safe_click(driver, wait.until(EC.element_to_be_clickable(
        (By.ID, "mainTab:detailLot:entete_section_form:btn_confirmer_lot"))))
    print("         ✓ En-tête lot validé")
    _f5_wait_until = time.time() + 4.0
    while time.time() < _f5_wait_until:
        hp.sleep(0.5)
        if _f5_challenge_probe(driver):
            raise Exception("Lot creation error")
    _settle(driver)

    _safe_click(driver, wait.until(EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_ligne')]"))))
    hp.sleep(2)
    _settle(driver)
    type_input = wait.until(EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'typeContenantId_INPUT_input')]")))
    type_input.clear()
    type_input.send_keys("colis")
    hp.sleep(2)
    _safe_click(driver, wait.until(EC.element_to_be_clickable((By.XPATH, "//li[contains(@data-item-label, 'COLIS(216)')]"))))
    print("         ✓ Type contenant: COLIS(216)")
    hp.sleep(1)
    ok = _type_lot_field(driver, "input[id$=':nbrContenants']", str(p_int), "Nombre contenants",
                         expected_number=p_int)
    ok = _type_lot_field(driver, "input[id$=':poidBru_input']", str(p_brut_f), "Poids brut",
                         expected_number=p_brut_f, hidden_css="input[id$=':poidBru_hinput']") and ok
    ok = _type_lot_field(driver, "textarea[id$=':marqueLib']", marque, "Marque") and ok
    ok = _type_lot_field(driver, "textarea[id$=':marchand']", "courrier e-commerce", "Nature marchandise") and ok
    ok = _ensure_lot_line_ngp(driver, "9999") and ok
    if not ok:
        raise Exception("Field entry error: ligne marchandise")

    _settle(driver, 5)
    _safe_click(driver, wait.until(EC.presence_of_element_located((By.XPATH, "//button[contains(@name, 'btn_confirmer_ligne')]"))))
    hp.sleep(2)
    _settle(driver)
    if not ensure_lot_line_saved(driver, p_int, p_brut_f, marque):
        raise Exception("Ligne lot non enregistrée correctement")


def resume_ed_from_checkpoint(driver, lta_folder_path, ed_key, entry, on_validated=None):
    """REPRISE d'un ED sauvegardé (checkpoint) mais pas validé, au lieu d'en créer un 2e:
    1. le rouvre par Modifier une Déclaration → Etat de Dépotage → Voyage Aérien (DS MEAD);
    2. onglet LTA: lit les lots déjà dans BADR et vérifie que c'est bien CET ED
       (il doit contenir des lots du checkpoint);
    3. ajoute seulement les lots manquants (checkpoints tous les N lots, comme à la création);
    4. SAUVEGARDER + VALIDER, puis on_validated(référence DS) et statut 'validé' dans le JSON.
    Retourne True si l'ED est validé."""
    wait = WebDriverWait(driver, 15)
    serie, cle = entry.get('recherche_serie'), entry.get('recherche_cle')
    marque = entry.get('lta_reference')
    all_lots = list(entry.get('lots_sauvegardes_detail') or []) + list(entry.get('lots_restants_a_saisir') or [])

    print(f"\n{'='*70}")
    print(f"♻️  REPRISE DE L'ED SAUVEGARDÉ — {ed_key} (checkpoint du {entry.get('updated_at')})")
    print(f"{'='*70}")
    print(f"   {entry.get('lots_sauvegardes')}/{entry.get('lots_total')} lots sauvegardés au dernier checkpoint")
    if not (serie and cle and marque and all_lots):
        print("   ❌ Checkpoint incomplet (DS série/clé, référence LTA ou lots manquants) — reprise automatique impossible")
        print(f"   👉 Terminez l'ED à la main (voir {os.path.basename(ed_checkpoint_file(lta_folder_path))})")
        return False

    try:
        if not open_existing_ed_for_modification(driver, wait, serie, cle,
                                                 ed_ref=entry.get('ed_reference_sauvegardee')):
            return_to_home_after_error(driver)
            return False
        if not open_ed_tab(driver, wait, 'mainTab:tab4', 'LTA'):
            return_to_home_after_error(driver)
            return False

        existing = {_norm_lot_ref(l['reference']) for l in read_ed_lots_table(driver)['lots']}
        saved_refs = [l.get('reference_lot') for l in entry.get('lots_sauvegardes_detail') or []]
        if saved_refs and not any(_norm_lot_ref(r) in existing for r in saved_refs):
            print(f"   ❌ L'ED ouvert ne contient AUCUN lot du checkpoint ({len(existing)} lot(s) dedans): "
                  f"mauvais ED, ou la sauvegarde n'a pas abouti — rien n'est modifié")
            print(f"   👉 Vérifiez à la main dans BADR (DS {serie} {cle})")
            return_to_home_after_error(driver)
            return False

        to_add = [l for l in all_lots if _norm_lot_ref(l.get('reference_lot')) not in existing]
        done = [l for l in all_lots if l not in to_add]
        print(f"   ✓ {len(done)} lot(s) déjà dans BADR — {len(to_add)} lot(s) à ajouter")

        # ED déjà sauvegardé dans BADR: pas de 1re étape de 4, directement 2 ou 3 lots au hasard
        reset_ed_checkpoint_schedule(first_gap=_random_ed_checkpoint_gap())
        for k, lot in enumerate(to_add, start=1):
            print(f"\n   🔹 Lot {lot.get('n')}/{len(all_lots)} ({lot.get('dum')}) — {lot.get('reference_lot')}")
            added = False
            for attempt in range(3):
                if attempt:
                    hp.backoff_pause(attempt, f"lot {lot.get('n')}")
                try:
                    add_ed_lot(driver, wait, lot['reference_lot'], lot.get('contenants'), lot.get('poids_brut'), marque)
                    added = True
                    break
                except hp.BadrBlocked:
                    raise
                except Exception as e:
                    print(f"      ⚠️  Tentative {attempt + 1}/3 lot {lot.get('n')}: {e}")
                    if _f5_abort_lot(lot.get('n')):
                        break
                    recover_ed_lot_form(driver, wait, lot['reference_lot'])
                    if _f5_abort_lot(lot.get('n')):
                        break
            if not added:
                if f5_challenge_seen():
                    # Défi JS F5 ASM vu pendant la saisie : pas de 2e/3e tentative sur la page au
                    # voile coincé → retour direct à resume_with_challenge_retries (reload + reprise).
                    print(f"   🧩 Lot {lot.get('n')} abandonné (défi F5 ASM) — rechargement complet puis reprise au checkpoint")
                    return False
                print(f"   ❌ Lot {lot.get('n')} non ajouté après 3 tentatives — reprise interrompue")
                return_to_home_after_error(driver)
                return False
            print(f"   ✅ Lot {lot.get('n')} ajouté")
            done.append(lot)
            if ed_checkpoint_due(k, len(to_add)):
                if not ed_lot_checkpoint(driver, wait, lta_folder_path, ed_key, done, to_add[k:], marque,
                                         search_ds=(serie, cle)):
                    return_to_home_after_error(driver)
                    return False

        print("\n   💾 Sauvegarde de l'ED repris...")
        _settle(driver)
        click_ed_menu_action(driver, wait, 'SAUVEGARDER', 'secure_174')
        ED_SAVE_CLICKED['value'] = True
        _wait_save_ajax_complete(driver)
        if f5_challenge_seen():
            _f5_abort_lot()
            print("   ❌ Sauvegarde finale interrompue (défi F5 ASM) — reprise au dernier checkpoint après rechargement")
            return False
        hp.sleep(1)
        record_ed_checkpoint(lta_folder_path, ed_key, "tous les lots sauvegardés — validation en cours",
                             all_lots, [], read_ed_saved_reference(driver, attempts=2), marque,
                             search_ds=(serie, cle))

        print("\n   ✅ Validation de l'ED repris...")
        _settle(driver)
        click_ed_menu_action(driver, wait, 'VALIDER', 'secure_176')
        hp.sleep(4)
        _settle(driver)
        hp.sleep(2)
        errors = read_ed_error_texts(driver)
        if errors and parse_lot_line_errors(errors):
            expected = [{'reference': l.get('reference_lot'), 'p': l.get('contenants'), 'p_brut': l.get('poids_brut')}
                        for l in all_lots]
            validated, errors = repair_lot_errors_and_revalidate(driver, wait, errors, expected, marque)
            if validated:
                errors = []
        if errors:
            print(f"   ❌ Validation refusée par BADR: {errors[0]}")
            record_ed_checkpoint(lta_folder_path, ed_key, "validation refusée — correction manuelle",
                                 all_lots, [], None, marque, errors, search_ds=(serie, cle))
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False

        ds = read_ed_saved_reference(driver)
        ds_reference = ds['reference'] if ds else None
        print(f"   ✓ ED validé — référence DS: {ds_reference or 'non lue'}")
        if ds_reference and on_validated:
            on_validated(ds_reference)
        record_ed_checkpoint(lta_folder_path, ed_key, f"validé — DS {ds_reference or '?'} (après reprise)",
                             all_lots, [], ds, marque, search_ds=(serie, cle))
        driver.switch_to.default_content()
        return True
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"   ❌ Erreur pendant la reprise de l'ED: {e}")
        traceback.print_exc()
        try:
            driver.switch_to.default_content()
        except Exception:
            pass
        return_to_home_after_error(driver)
        return False


def resume_with_challenge_retries(driver, lta_folder_path, ed_key, on_validated=None, max_challenges=10):
    """Reprend l'ED sauvegardé (resume_ed_from_checkpoint) en encaissant les défis JS F5 ASM:
    défi détecté → rechargement complet (script TSPD) → nouvelle reprise AU MÊME checkpoint,
    jamais de 2e ED. Retourne True si l'ED est validé."""
    for attempt in range(1, max_challenges + 1):
        reset_f5_challenge()
        entry = pending_ed_checkpoint(lta_folder_path, ed_key)
        if not entry:
            print(f"   ❌ Aucun ED sauvegardé à reprendre ({ed_key}) — checkpoint absent ou déjà validé")
            return False
        ok = resume_ed_from_checkpoint(driver, lta_folder_path, ed_key, entry, on_validated=on_validated)
        if ok:
            return True
        if not f5_challenge_seen():
            return False
        if attempt >= max_challenges:
            print(f"   ❌ Défi F5 ASM encore présent après {max_challenges} reprises — arrêt")
            hp.notify_alert("DÉFI F5 ASM — reprises épuisées",
                            f"toujours présent après {max_challenges} reprises — arrêt de la reprise",
                            "ED sauvegardé non validé")
            return False
        print(f"\n   🧩 Défi F5 ASM pendant la reprise (tentative {attempt}/{max_challenges}, "
              f"support ID {f5_challenge_support_id() or '?'}) — rechargement complet puis reprise au checkpoint...")
        hp.notify_alert("REPRISE ED après défi F5",
                        f"tentative {attempt}/{max_challenges} — support ID {f5_challenge_support_id() or '?'}",
                        "rechargement complet puis reprise au même checkpoint")
        if not solve_f5_challenge_by_reload(driver):
            print("   ❌ Défi F5 ASM non résolu par le rechargement — arrêt de la reprise")
            return False
    return False


def reload_to_home_for_resume(driver):
    """Retour à l'accueil avant une reprise au checkpoint: rechargement complet si un défi
    F5 a été vu (voile BlockUI coincé), sinon retour accueil par l'application — et
    rechargement complet quand même si le menu n'est pas revenu. True si le menu est là."""
    if f5_challenge_seen():
        return solve_f5_challenge_by_reload(driver)
    recover_browser_to_home(driver)
    try:
        driver.switch_to.default_content()
        if driver.find_elements(By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]"):
            return True
    except hp.BadrBlocked:
        raise
    except Exception:
        pass
    print("      ⚠️  Menu d'accueil absent après le retour accueil — rechargement complet")
    return solve_f5_challenge_by_reload(driver)


def resume_saved_ed_after_failure(driver, lta_folder_path, ed_key, on_validated=None, max_resumes=2):
    """Échec en pleine saisie d'un ED DÉJÀ sauvegardé dans BADR (checkpoint écrit):
    retour accueil (rechargement), puis REPRISE au checkpoint par Modifier une Déclaration
    → Etat de Dépotage → Voyage Aérien — jamais un 2e ED.
    Retourne True si l'ED est validé, False sinon, None s'il n'y a aucun checkpoint à reprendre."""
    for n in range(1, max_resumes + 1):
        entry = pending_ed_checkpoint(lta_folder_path, ed_key)
        if not entry:
            return None if n == 1 else False
        if str(entry.get('status', '')).startswith('validation refusée'):
            print(f"   ❌ {ed_key}: validation refusée par BADR au dernier essai — correction manuelle "
                  f"(voir {os.path.basename(ed_checkpoint_file(lta_folder_path))})")
            return False
        print(f"\n   ♻️  {ed_key} déjà SAUVEGARDÉ ({entry.get('lots_sauvegardes')}/{entry.get('lots_total')} lots, "
              f"réf. {(entry.get('ed_reference_sauvegardee') or {}).get('reference', '?')}) — "
              f"retour accueil puis reprise au checkpoint ({n}/{max_resumes})")
        if n > 1:
            hp.backoff_pause(n - 1, f"reprise {ed_key}")
        if not reload_to_home_for_resume(driver):
            print("   ❌ Accueil non atteint — reprise impossible pour l'instant")
            return False
        if resume_with_challenge_retries(driver, lta_folder_path, ed_key, on_validated=on_validated):
            return True
    print(f"   ❌ Reprise de {ed_key} non terminée après {max_resumes} essai(s) — "
          f"une relance de la Phase 1 reprendra au checkpoint")
    return False


def retry_validation_with_system_contenants(driver, wait, error_text, quantites_ctx):
    """
    Blocage + partiel — filet de sécurité après VALIDER: si BADR répond E2800435
    ("Le nombre total de contenants calculé par le Système (N) est différent du
    nombre total de contenants déclaré (M)"), on déclare N (contenants réels des
    articles bloqués + lots des DUMs), puis SAUVEGARDER + VALIDER une seule fois.

    N n'est accepté que s'il est cohérent: N − contenants des lots DUM ajoutés doit
    être ≥ nombre d'articles bloqués conservés (chaque article ≥ 1 contenant) et,
    si les contenants des articles bloqués ont été lus dans le tableau, égal à leur somme.

    Returns:
        bool: True si la correction + nouvelle validation ont été tentées
    """
    text = error_text or ''
    if 'E2800435' not in text and not ('contenants' in text.lower() and 'calcul' in text.lower()):
        return False
    numbers = re.findall(r'\((\d+)\)', text)
    if not numbers:
        return False
    system_value = int(numbers[0])
    implied_kept = system_value - quantites_ctx['new_lots_contenants']
    print(f"\n      🔁 E2800435: contenants calculés par BADR = {system_value} "
          f"(dont {implied_kept} pour les articles bloqués conservés)")
    if implied_kept < quantites_ctx['kept_lots_count'] or (
            quantites_ctx['kept_contenants_exact'] and implied_kept != quantites_ctx['kept_contenants']):
        print(f"      ❌ Valeur incohérente avec les lots lus ({quantites_ctx['kept_lots_count']} article(s) "
              f"bloqué(s), {quantites_ctx['kept_contenants']} contenant(s)) — pas de correction automatique")
        return False

    if not fix_ed_quantites(driver, wait, target_poids=quantites_ctx.get('target_poids'),
                            target_contenants=system_value):
        return False
    try:
        click_ed_menu_action(driver, wait, 'SAUVEGARDER', 'secure_174')
        hp.sleep(3)
        click_ed_menu_action(driver, wait, 'VALIDER', 'secure_176')
        hp.sleep(6)
    except Exception as e:
        print(f"      ❌ Erreur nouvelle sauvegarde/validation: {e}")
    return True


def modify_etat_depotage_for_blocage(driver, lta_folder_path, shipper_data, partial_config=None, partial_number=None,
                                     blocked_articles=None):
    """
    PHASE 2 - BLOCAGE: Modifier un Etat de Dépotage existant pour une LTA bloquée

    Cette fonction:
    1. Navigue vers Modifier une Déclaration → Etat de Dépotage → Voyage Aérien
    2. Recherche l'ED existant par Série/Clé
    3. Récupère la référence LTA existante
    4. Supprime les lots conflictuels (ceux avec la référence LTA)
    5. Ajoute les nouveaux lots pour chaque DUM (comme create_etat_depotage)
    6. Sauvegarde et valide l'ED modifié

    Mode BLOCAGE + PARTIEL (partial_config et partial_number fournis):
    seuls les DUMs (et morceaux de DUM split) du partiel fusionné avec le blocage
    sont ajoutés, avec poids/positions du partial config et références de lot au
    format partiel (comme create_etat_depotage_partial) pour que la Phase 2 les
    retrouve. La référence DS validée est enregistrée dans le partial config
    (ds_validated = checkpoint) au lieu de la ligne 4 du fichier shipper.

    Args:
        driver: WebDriver Selenium
        lta_folder_path: Chemin vers le dossier LTA
        shipper_data: Dictionnaire avec série, clé, etc.
        partial_config: Configuration partielle (mode blocage + partiel uniquement)
        partial_number: Numéro du partiel fusionné avec le blocage
        blocked_articles: Nombre d'articles bloqués saisi dans l'onglet Préparation
            (1 article = 1 contenant) — onglet Quantités en mode blocage + partiel

    Returns:
        True si succès, False si erreur
    """
    try:
        wait = WebDriverWait(driver, 15)
        
        print("\n" + "="*70)
        print("🔄 MODIFICATION ETAT DE DÉPOTAGE (BLOCAGE)")
        print("="*70)
        
        # ==================================================================
        # ÉTAPE MED.0: Navigation vers "Modifier Etat de Dépotage"
        # ==================================================================
        print("\n📂 Navigation: MISE EN DOUANE → Modifier → Etat de Dépotage → Voyage Aérien...")
        
        # MED.0.1: Ouvrir le menu "MISE EN DOUANE"
        try:
            mise_en_douane_link = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]"))
            )
            driver.execute_script("arguments[0].scrollIntoView(true);", mise_en_douane_link)
            hp.sleep(0.5)
            mise_en_douane_link.click()
            print("   ✓ Menu 'MISE EN DOUANE' ouvert")
            hp.sleep(2)
        except Exception as e:
            print(f"   ⚠️  Menu 'MISE EN DOUANE' déjà ouvert ou erreur: {e}")
            # Continuer car le menu peut déjà être ouvert
        
        # MED.0.2: Ouvrir "Modifier une Déclaration" (ID: _283)
        try:
            modifier_declaration_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_283"))
            )
            modifier_declaration_link.click()
            print("   ✓ Sous-menu 'Modifier une Déclaration' ouvert")
            hp.sleep(1)
        except Exception as e:
            print(f"   ❌ Erreur ouverture 'Modifier une Déclaration': {e}")
            return_to_home_after_error(driver)
            return False
        
        # MED.0.3: Ouvrir "Etat de Dépotage" (ID: _336)
        try:
            etat_depotage_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_336"))
            )
            etat_depotage_link.click()
            print("   ✓ Sous-menu 'Etat de Dépotage' ouvert")
            hp.sleep(1)
        except Exception as e:
            print(f"   ❌ Erreur ouverture 'Etat de Dépotage': {e}")
            return_to_home_after_error(driver)
            return False
        
        # MED.0.4: Cliquer sur "Voyage Aérien" (ID: _343)
        try:
            voyage_aerien_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_343"))
            )
            voyage_aerien_link.click()
            print("   ✓ Lien 'Voyage Aérien' cliqué")
            hp.sleep(3)
        except Exception as e:
            print(f"   ❌ Erreur clic 'Voyage Aérien': {e}")
            return_to_home_after_error(driver)
            return False
        
        # MED.0.5: Basculer dans l'iframe
        try:
            print("   🔄 Basculement vers l'iframe du formulaire...")
            iframe = wait.until(
                EC.presence_of_element_located((By.ID, "iframeMenu"))
            )
            driver.switch_to.frame(iframe)
            print("   ✓ Iframe chargé")
            hp.sleep(2)
        except Exception as e:
            print(f"   ❌ Erreur basculement iframe: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE MED.1: Configurer le formulaire de recherche
        # ==================================================================
        print("\n   🔍 Configuration du formulaire de recherche...")
        
        # MED.1.1: Décocher "Déclaration enregistrée" (coché par défaut) — état VÉRIFIÉ
        try:
            wait.until(EC.presence_of_element_located((By.ID, "rootForm:enregistreeID_input")))
        except Exception as e:
            print(f"      ⚠️  Case 'Déclaration enregistrée' introuvable: {e}")
        if not set_declaration_enregistree(driver, checked=False):
            print("      ❌ Impossible de décocher 'Déclaration enregistrée' — modification de l'ED annulée")
            return_to_home_after_error(driver)
            return False
        
        # MED.1.2: Remplir les critères de recherche
        
        # Bureau: 301
        try:
            bureau_input = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:_bureauId"))
            )
            bureau_input.clear()
            bureau_input.send_keys("301")
            print("      ✓ Bureau: 301")
            hp.sleep(0.3)
        except Exception as e:
            print(f"      ❌ Erreur saisie bureau: {e}")
            return_to_home_after_error(driver)
            return False
        
        # Régime: 000
        try:
            regime_input = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:_regimeId"))
            )
            regime_input.clear()
            regime_input.send_keys("000")
            print("      ✓ Régime: 000")
            hp.sleep(0.3)
        except Exception as e:
            print(f"      ❌ Erreur saisie régime: {e}")
            return_to_home_after_error(driver)
            return False
        
        # Année: 2025 (année actuelle)
        try:
            annee_input = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:_anneeId"))
            )
            annee_input.clear()
            current_year = str(time.strftime("%Y"))
            annee_input.send_keys(current_year)
            print(f"      ✓ Année: {current_year}")
            hp.sleep(0.3)
        except Exception as e:
            print(f"      ❌ Erreur saisie année: {e}")
            return_to_home_after_error(driver)
            return False
        
        # Série: Extraire de la ligne 2 du fichier shipper (ex: "3124 Y" → "3124")
        try:
            serie_input = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:_serieId"))
            )
            serie_input.clear()
            serie_input.send_keys(shipper_data['serie'])
            print(f"      ✓ Série: {shipper_data['serie']}")
            hp.sleep(0.3)
        except Exception as e:
            print(f"      ❌ Erreur saisie série: {e}")
            return_to_home_after_error(driver)
            return False
        
        # Clé: Extraire de la ligne 2 du fichier shipper (ex: "3124 Y" → "Y")
        try:
            cle_input = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:_cleId"))
            )
            cle_input.clear()
            cle_input.send_keys(shipper_data['cle'])
            print(f"      ✓ Clé: {shipper_data['cle']}")
            hp.sleep(0.3)
        except Exception as e:
            print(f"      ❌ Erreur saisie clé: {e}")
            return_to_home_after_error(driver)
            return False
        
        # MED.1.3: Cliquer sur "Valider"
        try:
            valider_btn = wait.until(
                EC.element_to_be_clickable((By.ID, "rootForm:btnConfir"))
            )
            valider_btn.click()
            print("      ✓ Bouton 'Valider' cliqué")
            hp.sleep(4)  # Attendre le chargement de l'ED existant
        except Exception as e:
            print(f"      ❌ Erreur clic validation: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE MED.2: Capturer la référence LTA existante
        # ==================================================================
        print("\n   📋 Capture de la référence LTA existante...")
        
        try:
            reference_input = wait.until(
                EC.presence_of_element_located((By.ID, "mainTab:form1:referenceLotID"))
            )
            lta_reference_existing = reference_input.get_attribute("value").strip()
            print(f"      ✓ Référence LTA existante: {lta_reference_existing}")
            
            # MED.2.1: Sauvegarder dans le fichier shipper (ligne 6)
            try:
                lta_name = os.path.basename(lta_folder_path)
                parent_dir = os.path.dirname(lta_folder_path)
                lta_name_with_underscore = lta_name.replace(" ", "_")
                shipper_pattern = f"{lta_name_with_underscore}_*.txt"
                shipper_files = glob.glob(os.path.join(parent_dir, shipper_pattern))
                
                if shipper_files:
                    shipper_file = shipper_files[0]
                    
                    # Lire le fichier
                    with open(shipper_file, 'r', encoding='utf-8') as f:
                        lines = [line.rstrip('\n') for line in f.readlines()]
                    
                    # S'assurer qu'on a au moins 4 lignes
                    while len(lines) < 4:
                        lines.append('')
                    
                    # Ajouter/remplacer ligne 5 (index 4)
                    if len(lines) == 4:
                        lines.append(lta_reference_existing)
                    else:
                        lines[4] = lta_reference_existing
                    
                    # Réécrire
                    with open(shipper_file, 'w', encoding='utf-8') as f:
                        f.write('\n'.join(lines))
                    
                    print(f"      ✓ Référence sauvegardée dans {os.path.basename(shipper_file)} (ligne 5)")
                else:
                    print(f"      ⚠️  Fichier shipper introuvable: {shipper_pattern}")
            
            except Exception as e:
                print(f"      ⚠️  Erreur sauvegarde référence: {e}")
                # Continuer quand même
            
        except Exception as e:
            print(f"      ❌ Erreur capture référence: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE MED.3: Naviguer vers l'onglet LTA
        # ==================================================================
        print("\n   📄 Navigation vers l'onglet LTA...")
        
        try:
            lta_tab = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href='#mainTab:tab4']"))
            )
            lta_tab.click()
            print("      ✓ Onglet LTA ouvert")
            hp.sleep(2)
        except Exception as e:
            print(f"      ❌ Erreur navigation onglet LTA: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE MED.4: Supprimer les lots conflictuels
        # ==================================================================
        print("\n   🗑️  Suppression des lots conflictuels...")
        
        # Préparer la référence de base normalisée (sans /N, sans tirets)
        # Exemple: "157-42100284" -> "15742100284"
        # Exemple: "15742100240" -> "15742100240"
        lta_reference_base = lta_reference_existing.split('/')[0].replace("-", "")
        print(f"      📋 Référence de base normalisée (pour comparaison): {lta_reference_base}")
        
        def normalize_reference(ref):
            """
            Normalise une référence LTA pour comparaison:
            - Enlève les tirets
            - Enlève tout ce qui suit le premier slash (numéro de version, sous-versions, etc.)
            - Retourne juste le numéro de base
            
            Exemples:
            - "157-42100284/1" -> "15742100284"
            - "15742100284/2" -> "15742100284"
            - "157-42100284/1/1" -> "15742100284"
            - "157-42100284/1/2" -> "15742100284"
            - "157-42100284" -> "15742100284"
            - "15742100284" -> "15742100284"
            """
            if not ref or not ref.strip():
                return ""
            # Prendre seulement la partie avant le premier slash (enlever toutes les versions)
            base_part = ref.split('/')[0].strip()
            # Enlever les tirets
            normalized = base_part.replace("-", "").replace(" ", "")
            return normalized
        
        def should_delete_lot(ref_text, lta_base):
            """
            Détermine si un lot doit être supprimé en comparant sa référence
            avec la référence LTA validée.
            
            Détecte TOUS les patterns possibles en normalisant les deux références:
            - "157-42100240/1", "157-42100240/2" (avec tiret et version)
            - "15742100240/1", "15742100240/2" (sans tiret mais avec version)
            - "157-42100240/1/1", "157-42100240/1/2" (avec tiret et versions multiples)
            - "15742100240/1/1", "15742100240/1/2" (sans tiret et versions multiples)
            - "157-42100240" (avec tiret, sans version)
            - "15742100240" (sans tiret, sans version)
            - "157-42100240/*" (avec wildcard)
            - "15742100240/*" (sans tiret avec wildcard)
            
            La logique: normalise les deux références (enlève tirets et versions)
            et compare les bases. Si elles correspondent, le lot doit être supprimé.
            """
            if not ref_text or not ref_text.strip():
                return False
            
            # Règle 1: Garder les lots commençant par "MA" (items bloqués par inspecteur)
            if ref_text.strip().startswith("MA"):
                return False
            
            # Normaliser la référence du lot (enlève tirets et versions)
            lot_ref_normalized = normalize_reference(ref_text)
            
            # Règle 2: Comparer les bases normalisées
            # Si les bases correspondent, c'est le même LTA (peu importe les tirets ou versions)
            if lot_ref_normalized == lta_base:
                print(f"         ✓ Match détecté: '{ref_text}' -> normalisé: '{lot_ref_normalized}' == '{lta_base}'")
                return True
            
            return False
        
        lots_deleted_count = 0
        page_number = 1
        
        while True:
            print(f"\n      🔍 Scan page {page_number} pour lots à supprimer...")
            
            try:
                # Attendre que le tableau soit chargé
                hp.sleep(1)
                
                # STRATÉGIE: Supprimer UN lot à la fois, puis re-scanner
                # pour éviter les erreurs "stale element"
                lot_deleted_on_this_scan = False
                
                # DEBUG: Essayer plusieurs sélecteurs pour trouver le tableau
                print(f"      🔍 DEBUG: Recherche du tableau de lots...")
                
                # Essayer différents sélecteurs
                selectors_to_try = [
                    ("tbody#mainTab\\:j_id_ku_data tr[data-ri]", "avec tbody#mainTab:j_id_ku_data"),
                    ("table[id*='j_id_ku'] tbody tr[data-ri]", "avec table[id*='j_id_ku']"),
                    ("tbody tr[data-ri]", "avec tbody tr[data-ri]"),
                    ("table tbody tr", "avec table tbody tr (tous)"),
                ]
                
                rows = []
                selector_used = None
                
                for selector, description in selectors_to_try:
                    try:
                        test_rows = driver.find_elements(By.CSS_SELECTOR, selector)
                        print(f"         📊 Sélecteur '{description}': {len(test_rows)} ligne(s) trouvée(s)")
                        if len(test_rows) > 0:
                            rows = test_rows
                            selector_used = selector
                            break
                    except Exception as e:
                        print(f"         ⚠️  Erreur avec sélecteur '{description}': {e}")
                
                if not rows or len(rows) == 0:
                    print(f"      ⚠️  AUCUNE ligne trouvée avec aucun sélecteur!")
                    print(f"      🔍 DEBUG: Vérification de la structure de la page...")
                    
                    # Essayer de trouver n'importe quel tableau
                    all_tables = driver.find_elements(By.TAG_NAME, "table")
                    print(f"         📊 {len(all_tables)} table(s) trouvée(s) sur la page")
                    
                    # Essayer de trouver n'importe quel tbody
                    all_tbody = driver.find_elements(By.TAG_NAME, "tbody")
                    print(f"         📊 {len(all_tbody)} tbody trouvé(s) sur la page")
                    
                    print(f"      ✓ Aucun lot trouvé sur cette page (structure introuvable)")
                    break
                
                print(f"      ✅ {len(rows)} ligne(s) trouvée(s) (sélecteur: {selector_used})")
                
                # Analyser chaque ligne
                for row_index, row in enumerate(rows, start=1):
                    try:
                        cells = row.find_elements(By.TAG_NAME, "td")
                        print(f"         🔍 Ligne {row_index}: {len(cells)} cellule(s)")
                        
                        if len(cells) < 3:
                            print(f"         ⚠️  Ligne {row_index} ignorée (pas assez de cellules)")
                            continue
                        
                        # Colonne N° (1ère colonne)
                        numero_link = cells[0].find_element(By.TAG_NAME, "a")
                        numero_text = numero_link.text.strip()
                        
                        # Colonne Référence (3ème colonne)
                        reference_text = cells[2].text.strip()
                        
                        print(f"         🔍 Analyse lot N°{numero_text}: ref='{reference_text}'")
                        
                        # Décider si on doit supprimer ce lot
                        should_delete = should_delete_lot(reference_text, lta_reference_base)
                        
                        if not should_delete:
                            print(f"         ❌ Ne correspond pas (normalisé: '{normalize_reference(reference_text)}' vs base: '{lta_reference_base}')")
                        
                        # Si lot à supprimer trouvé, supprimer IMMÉDIATEMENT et sortir de la boucle
                        if should_delete:
                            print(f"         🎯 Lot à supprimer: N°{numero_text} - {reference_text}")
                            
                            try:
                                print(f"         🗑️  Suppression en cours...")
                                
                                # Cliquer sur le lien N°
                                numero_link.click()
                                hp.sleep(2)
                                
                                # Attendre que les boutons d'action apparaissent
                                supprimer_btn = wait.until(
                                    EC.element_to_be_clickable((By.ID, "mainTab:btn_supprimer_lot"))
                                )
                                supprimer_btn.click()
                                print(f"         ✓ Lot N°{numero_text} supprimé")
                                hp.sleep(3)  # Attendre que le DOM se rafraîchisse
                                
                                lots_deleted_count += 1
                                lot_deleted_on_this_scan = True
                                
                                # IMPORTANT: Sortir de la boucle FOR pour re-scanner la page
                                break
                                
                            except Exception as e:
                                print(f"         ❌ Erreur suppression lot N°{numero_text}: {e}")
                                # Continuer la recherche
                                continue
                    
                    except Exception as e:
                        print(f"         ⚠️  Erreur analyse ligne: {e}")
                        continue
                
                # Si aucun lot supprimé sur ce scan, vérifier page suivante
                if not lot_deleted_on_this_scan:
                    # Vérifier s'il y a une page suivante
                    try:
                        next_btn = driver.find_element(By.CSS_SELECTOR, "span.ui-paginator-next")
                        
                        # Vérifier si désactivé
                        if "ui-state-disabled" in next_btn.get_attribute("class"):
                            print(f"      ✓ Dernière page atteinte (page {page_number})")
                            break
                        
                        # Cliquer sur suivant
                        next_icon = next_btn.find_element(By.CSS_SELECTOR, "span.ui-icon-seek-next")
                        next_icon.click()
                        hp.sleep(2)
                        page_number += 1
                        
                    except:
                        print(f"      ✓ Pagination terminée (page {page_number})")
                        break
                # Sinon, re-scanner la même page (le numéro de page peut avoir changé après suppression)
            
            except Exception as e:
                print(f"      ⚠️  Erreur scan page {page_number}: {e}")
                break
        
        print(f"\n      ✅ {lots_deleted_count} lot(s) conflit(s) supprimé(s)")
        
        # ==================================================================
        # ÉTAPE MED.5: Extraire les DUMs depuis generated_excel
        # ==================================================================
        print("\n   📂 Extraction des DUMs depuis generated_excel...")
        
        # Trouver le fichier generated_excel
        ref_for_filename = lta_reference_existing.split('/')[0]
        generated_excel_path = None
        
        for file in os.listdir(lta_folder_path):
            if file.startswith("generated_excel") and file.endswith(".xlsx"):
                generated_excel_path = os.path.join(lta_folder_path, file)
                break
        
        if not generated_excel_path:
            print(f"      ❌ Fichier generated_excel non trouvé")
            return_to_home_after_error(driver)
            return False
        
        print(f"      ✓ Fichier: {os.path.basename(generated_excel_path)}")
        
        # Lire les DUMs
        try:
            # Fermer le fichier Excel s'il est ouvert
            close_excel_file(generated_excel_path)
            
            wb = load_workbook(generated_excel_path, data_only=True)
            ws = wb['Summary']
            
            dum_lots_data = []
            current_dum = None
            current_p = None
            current_p_brut = None
            
            # Increased limit to 500 rows to support 50+ DUMs (each DUM takes ~7 rows)
            for row in range(1, 500):
                cell_c = ws.cell(row=row, column=3).value
                cell_a = ws.cell(row=row, column=1).value
                cell_b = ws.cell(row=row, column=2).value
                
                # Détecter DUM
                if cell_c and isinstance(cell_c, str) and "DUM" in cell_c:
                    # Sauvegarder le DUM précédent
                    if current_dum and current_p is not None and current_p_brut is not None:
                        dum_lots_data.append({
                            'dum_name': current_dum,
                            'p': current_p,
                            'p_brut': current_p_brut
                        })
                    
                    current_dum = cell_c.strip()
                    current_p = None
                    current_p_brut = None
                
                # Extraire P et P,BRUT
                if current_dum:
                    if cell_a == "P":
                        current_p = int(float(cell_b)) if cell_b else 0
                    elif cell_a == "P,BRUT":
                        current_p_brut = float(cell_b) if cell_b else 0.0
            
            # Ajouter le dernier DUM
            if current_dum and current_p is not None and current_p_brut is not None:
                dum_lots_data.append({
                    'dum_name': current_dum,
                    'p': current_p,
                    'p_brut': current_p_brut
                })
            
            wb.close()
            
            print(f"      ✓ {len(dum_lots_data)} DUM(s) détecté(s)")

        except Exception as e:
            print(f"      ❌ Erreur lecture DUMs: {e}")
            return_to_home_after_error(driver)
            return False

        # MED.5b: BLOCAGE + PARTIEL — ne garder que les lots du partiel fusionné avec
        # le blocage (les autres DUMs appartiennent aux autres partiels: ED créé ou
        # DS MEAD). Références de lot au format partiel pour la Phase 2.
        partial_mode = partial_config is not None and partial_number is not None
        lot_ref_base = None
        if partial_mode:
            partial_data = find_partial_by_number(partial_config, partial_number)
            dum_lots_data = get_dum_lots_for_partial(partial_data, partial_config) if partial_data else []
            if not dum_lots_data:
                print(f"      ❌ Aucun DUM pour le partiel {partial_number} dans la configuration partielle")
                return_to_home_after_error(driver)
                return False

            ref_parts = partial_config['lta_reference'].split("-")
            try:
                ref_parts[0] = str(int(ref_parts[0]))  # Enlever zéros initiaux (même format que create_etat_depotage_partial)
            except ValueError:
                pass
            lot_ref_base = "-".join(ref_parts)

            dums_weight = round(sum(d['p_brut'] for d in dum_lots_data), 2)
            print(f"      🔒 Partiel {partial_number} fusionné avec le blocage: {len(dum_lots_data)} lot(s) DUM, {dums_weight} kg")
            print(f"         Lots: {', '.join(d['dum_name'] + (' (' + d['split_id'] + ')' if d.get('split_id') else '') for d in dum_lots_data)}")

        # MED.5c: BLOCAGE + PARTIEL — onglet Quantités. L'ED existant déclare encore les
        # totaux d'origine (ex: 1830 contenants) alors que BADR calcule, à la validation,
        # la somme des lots: articles bloqués conservés + lots DUM du partiel
        # (ex: 19 + 1829 = 1848) → sinon E2800435. On corrige AVANT de créer les lots
        # (même ordre que la création d'ED: Quantités puis lots), seulement si faux.
        quantites_ctx = None
        if partial_mode:
            print("\n   📋 Articles bloqués conservés dans l'ED (lots restants)...")
            lots_table = read_ed_lots_table(driver)
            kept_lots = lots_table['lots']
            leftover = [l for l in kept_lots if should_delete_lot(l['reference'], lta_reference_base)]
            if leftover:
                print(f"      ⚠️  {len(leftover)} lot(s) à la référence LTA encore présent(s): "
                      f"{', '.join(l['reference'] for l in leftover)}")
            kept_exact = (lots_table['has_contenants_col']
                          and all(l['contenants'] is not None for l in kept_lots))
            kept_contenants = (sum(l['contenants'] for l in kept_lots) if kept_exact else len(kept_lots))
            new_lots_contenants = sum(int(d['p']) for d in dum_lots_data)
            target_poids = round(float(partial_data['weight']), 2)

            print(f"      ✓ Tableau des lots de l'ED: {len(kept_lots)} article(s) bloqué(s) conservé(s), "
                  f"{kept_contenants} contenant(s)"
                  + ("" if kept_exact else " (1 contenant par article — colonne 'contenants' non lue)"))
            if blocked_articles:
                # Source principale: 'Nb Articles Bloqués' saisi dans l'onglet Préparation
                blocked_contenants = int(blocked_articles)
                print(f"      ✓ Articles bloqués saisis (onglet Préparation): {blocked_contenants} contenant(s)")
                if kept_lots and blocked_contenants != kept_contenants:
                    print(f"      ⚠️  Différence: {blocked_contenants} saisi(s) ≠ {kept_contenants} dans l'ED — "
                          f"la valeur saisie est utilisée (si BADR refuse, correction auto par sa valeur calculée)")
            else:
                blocked_contenants = kept_contenants
                print(f"      ⚠️  'Nb Articles Bloqués' non saisi — valeur du tableau des lots utilisée")
                if not kept_lots:
                    print("      ⚠️  Aucun article bloqué trouvé dans le tableau des lots — vérifiez l'ED")
            target_contenants = blocked_contenants + new_lots_contenants
            if lots_table['has_poids_col'] and kept_lots and all(l['poids'] is not None for l in kept_lots):
                kept_poids = round(sum(l['poids'] for l in kept_lots), 2)
                expected_kept_poids = round(target_poids - sum(d['p_brut'] for d in dum_lots_data), 2)
                if abs(kept_poids - expected_kept_poids) > 0.005:
                    print(f"      ⚠️  Poids des articles bloqués dans l'ED = {kept_poids} kg ≠ poids bloqué "
                          f"saisi {expected_kept_poids} kg — BADR risque de refuser le poids total")
            print(f"      🎯 Attendu: contenants {blocked_contenants} + {new_lots_contenants} = {target_contenants}, "
                  f"poids brut total {target_poids} kg (poids du partiel {partial_number})")

            if not fix_ed_quantites(driver, wait, target_poids=target_poids, target_contenants=target_contenants):
                print("      ❌ Impossible de corriger l'onglet Quantités — modification interrompue")
                return_to_home_after_error(driver)
                return False
            if not open_ed_tab(driver, wait, 'mainTab:tab4', 'LTA'):
                return_to_home_after_error(driver)
                return False
            quantites_ctx = {'target_poids': target_poids,
                             'new_lots_contenants': new_lots_contenants,
                             'kept_lots_count': len(kept_lots),
                             'kept_contenants': kept_contenants,
                             'kept_contenants_exact': kept_exact}

        # ==================================================================
        # ÉTAPE MED.6: Créer les nouveaux lots (comme create_etat_depotage)
        # ==================================================================
        print("\n   📦 Création des nouveaux lots...")

        # Checkpoints: SAUVEGARDER tous les ED_CHECKPOINT_EVERY_LOTS lots (voir ed_lot_checkpoint)
        ckpt_key = "ED blocage" + (f" partiel {partial_number}" if partial_number else "")
        ckpt_lta_ref = lot_ref_base if lot_ref_base is not None else lta_reference_existing
        ckpt_lots = ed_lots_for_checkpoint(
            dum_lots_data,
            lambda i, d: (f"{lot_ref_base}/{d['split_id'] if d.get('is_split') and d.get('split_id') else d['dum_number']}"
                          if lot_ref_base is not None else f"{lta_reference_existing}/{i}"))

        MAX_LOT_RETRIES = 3
        for dum_index, dum_data in enumerate(dum_lots_data, start=1):
            lot_creation_successful = False
            retry_attempt = 0
            reuse_current_lot_form = False
            
            while not lot_creation_successful and retry_attempt < MAX_LOT_RETRIES:
                if retry_attempt > 0:
                    print(f"\n   🔄 RETRY lot {dum_index} - Tentative {retry_attempt + 1}/{MAX_LOT_RETRIES}...")
                    hp.backoff_pause(retry_attempt, f"lot {dum_index}")
                # Référence du lot de CETTE tentative (None tant qu'elle n'est pas calculée):
                # utilisée par recover_ed_lot_form pour ne supprimer que ce lot-ci, jamais le précédent.
                lot_reference = None

                try:  # Outer try for entire lot creation with retry
                    print(f"\n   🔹 Création lot {dum_index}/{len(dum_lots_data)} ({dum_data['dum_name']})...")
            
                    # MED.6.1: Cliquer sur "Nouveau"
                    try:
                        nouveau_lot_btn = wait.until(
                            EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_lot')]"))
                        )
                        nouveau_lot_btn.click()
                        print(f"      ✓ Bouton 'Nouveau' cliqué")
                        hp.sleep(2)
                    except Exception as e:
                        print(f"      ❌ Erreur clic 'Nouveau': {e}")
                        raise Exception("Lot creation error")
            
                    # MED.6.2: Remplir l'en-tête du lot
                    
                    # Référence: {lta_reference}/N (toujours ajouter /N, ne jamais remplacer) - avec retry et robustesse
                    try:
                        if lot_ref_base is not None:
                            # Blocage + partiel: même format que create_etat_depotage_partial
                            # (ref/DUM ou ref/DUM/k pour un morceau de DUM split)
                            if dum_data.get('is_split') and dum_data.get('split_id'):
                                lot_reference = f"{lot_ref_base}/{dum_data['split_id']}"
                            else:
                                lot_reference = f"{lot_ref_base}/{dum_data['dum_number']}"
                        else:
                            # Toujours ajouter /N à la fin
                            # "235-94908936/1" → "235-94908936/1/2" pour DUM 2
                            # "23594908936" → "23594908936/2" pour DUM 2
                            lot_reference = f"{lta_reference_existing}/{dum_index}"
                        
                        # Attendre que le blocker UI disparaisse après le clic "Nouveau"
                        wait_for_ui_blocker_disappear(driver, timeout=10)
                        hp.sleep(0.5)
                        
                        # Retry avec plusieurs tentatives pour saisir la référence
                        reference_entered = False
                        max_ref_attempts = 5
                        
                        for ref_attempt in range(max_ref_attempts):
                            try:
                                if ref_attempt > 0:
                                    print(f"         🔄 Tentative saisie référence {ref_attempt + 1}/{max_ref_attempts}...")
                                    hp.sleep(1)
                                    wait_for_ui_blocker_disappear(driver, timeout=5)
                                
                                # Attendre que le champ soit présent ET interactable
                                ref_lot_input = wait.until(
                                    EC.element_to_be_clickable((By.XPATH, "//input[contains(@name, 'referenceLot_IT_id')]"))
                                )
                                
                                # Vérifier que le champ est visible et enabled
                                if not ref_lot_input.is_displayed():
                                    raise Exception("Champ référence non visible")
                                if not ref_lot_input.is_enabled():
                                    raise Exception("Champ référence non activé")
                                
                                # Scroll vers l'élément pour s'assurer qu'il est visible
                                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", ref_lot_input)
                                hp.sleep(0.3)
                                
                                # Attendre que le blocker disparaisse avant de saisir
                                wait_for_ui_blocker_disappear(driver, timeout=3)
                                
                                # Essayer de saisir avec Selenium
                                try:
                                    ref_lot_input.clear()
                                    hp.sleep(0.2)
                                    ref_lot_input.send_keys(lot_reference)
                                    
                                    # Vérifier que la valeur a été saisie correctement
                                    entered_value = ref_lot_input.get_attribute("value")
                                    if entered_value and lot_reference in entered_value:
                                        print(f"      ✓ Référence: {lot_reference} (vérifiée)")
                                        reference_entered = True
                                        break
                                    else:
                                        print(f"         ⚠️  Valeur saisie incorrecte: '{entered_value}' au lieu de '{lot_reference}'")
                                        if ref_attempt < max_ref_attempts - 1:
                                            continue
                                except Exception as selenium_err:
                                    if ref_attempt < max_ref_attempts - 1:
                                        print(f"         ⚠️  Saisie Selenium échouée: {selenium_err}")
                                        # Essayer avec JavaScript comme fallback
                                        try:
                                            driver.execute_script("""
                                                var input = arguments[0];
                                                input.value = arguments[1];
                                                input.dispatchEvent(new Event('input', { bubbles: true }));
                                                input.dispatchEvent(new Event('change', { bubbles: true }));
                                            """, ref_lot_input, lot_reference)
                                            
                                            # Vérifier la valeur
                                            entered_value = ref_lot_input.get_attribute("value")
                                            if entered_value and lot_reference in entered_value:
                                                print(f"      ✓ Référence: {lot_reference} (via JavaScript)")
                                                reference_entered = True
                                                break
                                        except Exception as js_err:
                                            if ref_attempt < max_ref_attempts - 1:
                                                print(f"         ⚠️  JavaScript fallback échoué: {js_err}")
                                                continue
                                            else:
                                                raise js_err
                                    else:
                                        raise selenium_err
                                        
                            except Exception as e:
                                if ref_attempt < max_ref_attempts - 1:
                                    print(f"         ⚠️  Tentative {ref_attempt + 1} échouée: {e}")
                                    hp.sleep(1)
                                else:
                                    print(f"      ❌ Erreur saisie référence après {max_ref_attempts} tentatives: {e}")
                                    raise
                        
                        if not reference_entered:
                            raise Exception(f"Impossible de saisir la référence après {max_ref_attempts} tentatives")
                        
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur saisie référence: {e}")
                        raise Exception("Field entry error")
            
                    # Ligne dépotée: 1
                    try:
                        ligne_input = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'ligneDepotee_IT_id')]"))
                        )
                        ligne_input.clear()
                        ligne_input.send_keys("1")
                        print(f"      ✓ Ligne dépotée: 1")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur saisie ligne: {e}")
                        raise Exception("Field entry error")
            
                    # Radio ICE
                    try:
                        ice_radio = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:detailLot:entete_section_form:radioChoixDestinataire:1"))
                        )
                        radio_box = driver.find_element(By.XPATH, "//input[@id='mainTab:detailLot:entete_section_form:radioChoixDestinataire:1']/parent::div/following-sibling::div[@class='ui-radiobutton-box ui-widget ui-corner-all ui-state-default']")
                        radio_box.click()
                        print(f"      ✓ ICE sélectionné")
                        hp.sleep(2)
                    except Exception as e:
                        print(f"      ⚠️  Erreur radio ICE: {e}")
                        # Méthode JS alternative
                        try:
                            driver.execute_script("""
                                var radio = document.getElementById('mainTab:detailLot:entete_section_form:radioChoixDestinataire:1');
                                radio.checked = true;
                                var event = new Event('change', { bubbles: true });
                                radio.dispatchEvent(event);
                            """)
                            hp.sleep(2)
                            print(f"      ✓ ICE sélectionné (JS)")
                        except:
                            pass
            
                    # Numéro ICE with stale element handling
                    from selenium.webdriver.common.keys import Keys
                    ice_entered = False
                    for ice_attempt in range(3):
                        try:
                            if ice_attempt > 0:
                                print(f"         🔄 Tentative ICE {ice_attempt + 1}/3...")
                                hp.sleep(1)
                                wait_for_ui_blocker_disappear(driver, timeout=3)
                            
                            # Re-find element on each attempt to avoid stale element
                            ice_input = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:detailLot:entete_section_form:id_ice"))
                            )
                            wait.until(EC.element_to_be_clickable((By.ID, "mainTab:detailLot:entete_section_form:id_ice")))
                            
                            wait_for_ui_blocker_disappear(driver, timeout=3)
                            hp.sleep(0.2)
                            
                            ice_input.clear()
                            ice_input.send_keys("000230731000088")
                            print(f"      ✓ ICE: 000230731000088")
                            
                            # Tab pour déclencher validation
                            ice_input.send_keys(Keys.TAB)
                            hp.sleep(3)
                            ice_entered = True
                            break
                            
                        except Exception as e:
                            if ice_attempt < 2:
                                print(f"         ⚠️  Tentative {ice_attempt + 1} échouée: {e}")
                                if "stale element" in str(e).lower():
                                    print(f"         ℹ️  Stale element - retry saisie ICE")
                            else:
                                print(f"      ❌ Erreur saisie ICE après 3 tentatives: {e}")
                                raise Exception("Field entry error")
                    
                    if not ice_entered:
                        raise Exception("Impossible de saisir ICE après 3 tentatives")
            
                    # Valider en-tête
                    try:
                        valider_lot_btn = wait.until(
                            EC.element_to_be_clickable((By.ID, "mainTab:detailLot:entete_section_form:btn_confirmer_lot"))
                        )
                        valider_lot_btn.click()
                        print(f"      ✓ En-tête validé")
                        hp.sleep(4)
                    except Exception as e:
                        print(f"      ❌ Erreur validation en-tête: {e}")
                        raise Exception("Validation error")
            
                    # MED.6.3: Créer ligne marchandise
                    
                    # Nouveau ligne
                    try:
                        nouveau_ligne_btn = wait.until(
                            EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_ligne')]"))
                        )
                        nouveau_ligne_btn.click()
                        print(f"      ✓ Bouton 'Nouveau' ligne cliqué")
                        hp.sleep(2)
                    except Exception as e:
                        print(f"      ❌ Erreur 'Nouveau' ligne: {e}")
                        raise Exception("Field entry error")
            
                    # Type contenant: colis
                    try:
                        contenant_input = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'typeContenant') and contains(@id, '_input')]"))
                        )
                        contenant_input.clear()
                        contenant_input.send_keys("colis")
                        hp.sleep(1)
                        
                        contenant_suggestion = wait.until(
                            EC.element_to_be_clickable((By.CSS_SELECTOR, "li.ui-autocomplete-item"))
                        )
                        contenant_suggestion.click()
                        print(f"      ✓ Type contenant: colis")
                        # Wait for AJAX update after type contenant selection
                        hp.sleep(2)
                    except Exception as e:
                        print(f"      ❌ Erreur type contenant: {e}")
                        raise Exception("Field entry error")
            
                    # Nombre contenants - avec vérification robuste et stale element handling
                    from selenium.webdriver.common.keys import Keys
                    nbr_contenants_entered = False
                    for attempt in range(3):
                        try:
                            if attempt > 0:
                                hp.sleep(0.5)
                                wait_for_ui_blocker_disappear(driver, timeout=3)
                            
                            # Re-find element on each attempt
                            nombre_input = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:detailLot:ligne_section_form:nbrContenants"))
                            )
                            
                            # Clear multiple times to ensure field is empty
                            nombre_input.clear()
                            hp.sleep(0.2)
                            nombre_input.send_keys(Keys.CONTROL + "a")
                            nombre_input.send_keys(Keys.DELETE)
                            hp.sleep(0.2)
                            
                            # Send the value
                            nbr_contenants_value = str(int(dum_data['p']))  # Ensure integer
                            nombre_input.send_keys(nbr_contenants_value)
                            hp.sleep(0.5)
                            
                            # Re-find element before verification to avoid stale element
                            nombre_input_verify = driver.find_element(By.ID, "mainTab:detailLot:ligne_section_form:nbrContenants")
                            entered_value = nombre_input_verify.get_attribute("value")
                            
                            if entered_value and int(entered_value) == int(dum_data['p']):
                                print(f"      ✓ Nombre contenants: {entered_value} (vérifié)")
                                nbr_contenants_entered = True
                                break
                            else:
                                print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur entrée incorrecte ({entered_value} au lieu de {dum_data['p']})")
                                if attempt < 2:
                                    continue
                        except Exception as e:
                            if attempt < 2:
                                print(f"      ⚠️  Tentative {attempt + 1}/3 échouée: {e}")
                                if "stale element" in str(e).lower():
                                    print(f"      ℹ️  Stale element - retry saisie nombre contenants")
                            else:
                                print(f"      ❌ Erreur saisie nombre contenants après 3 tentatives: {e}")
                                raise Exception("Field entry error")
                    
                    if not nbr_contenants_entered:
                        print(f"      ❌ Impossible de saisir le nombre de contenants correctement")
                        raise Exception("Field entry error")
            
                    # Poids brut - avec vérification robuste et stale element handling
                    poids_brut_entered = False
                    for attempt in range(3):
                        try:
                            if attempt > 0:
                                hp.sleep(0.5)
                                wait_for_ui_blocker_disappear(driver, timeout=3)
                            
                            # Re-find element on each attempt
                            poids_input = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:detailLot:ligne_section_form:poidBru_input"))
                            )
                            
                            wait_for_ui_blocker_disappear(driver, timeout=3)
                            hp.sleep(0.2)
                            
                            # Clear multiple times to ensure field is empty
                            poids_input.clear()
                            hp.sleep(0.2)
                            poids_input.send_keys(Keys.CONTROL + "a")
                            poids_input.send_keys(Keys.DELETE)
                            hp.sleep(0.2)
                            
                            # Send the value (keep decimals)
                            poids_brut_value = str(float(dum_data['p_brut']))  # Ensure float
                            poids_input.send_keys(poids_brut_value)
                            hp.sleep(0.5)
                            
                            # Re-find element before verification to avoid stale element
                            poids_input_verify = driver.find_element(By.ID, "mainTab:detailLot:ligne_section_form:poidBru_input")
                            entered_value = poids_input_verify.get_attribute("value")
                            
                            if entered_value:
                                try:
                                    entered_float = float(entered_value)
                                    expected_float = float(dum_data['p_brut'])
                                    if abs(entered_float - expected_float) < 0.01:  # Allow 0.01 difference
                                        print(f"      ✓ Poids brut: {entered_value} (vérifié)")
                                        poids_brut_entered = True
                                        break
                                    else:
                                        print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur entrée incorrecte ({entered_value} au lieu de {dum_data['p_brut']})")
                                        if attempt < 2:
                                            continue
                                except ValueError:
                                    print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur non numérique ({entered_value})")
                                    if attempt < 2:
                                        continue
                            else:
                                print(f"      ⚠️  Tentative {attempt + 1}/3: Champ vide après saisie")
                                if attempt < 2:
                                    continue
                        except Exception as e:
                            if attempt < 2:
                                print(f"      ⚠️  Tentative {attempt + 1}/3 échouée: {e}")
                                if "stale element" in str(e).lower():
                                    print(f"      ℹ️  Stale element - retry saisie poids brut")
                            else:
                                print(f"      ❌ Erreur saisie poids brut après 3 tentatives: {e}")
                                raise Exception("Field entry error")
                    
                    if not poids_brut_entered:
                        print(f"      ❌ Impossible de saisir le poids brut correctement")
                        raise Exception("Field entry error")
            
                    # Marque
                    try:
                        marque_input = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:detailLot:ligne_section_form:marqueLib"))
                        )
                        marque_input.clear()
                        marque_input.send_keys(lta_reference_existing)
                        print(f"      ✓ Marque: {lta_reference_existing}")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur marque: {e}")
                        raise Exception("Field entry error")
                    
                    # Nature marchandise
                    try:
                        nature_input = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:detailLot:ligne_section_form:marchand"))
                        )
                        nature_input.clear()
                        nature_input.send_keys("courrier e-commerce")
                        print(f"      ✓ Nature: courrier e-commerce")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur nature: {e}")
                        raise Exception("Field entry error")
                    
                    # Code NGP
                    try:
                        ngp_input = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:detailLot:ligne_section_form:ngp"))
                        )
                        ngp_input.clear()
                        ngp_input.send_keys("9999")
                        print(f"      ✓ Code NGP: 9999")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur NGP: {e}")
                        raise Exception("Field entry error")
                    
                    # Ajouter NGP (>>)
                    try:
                        ajouter_ngp_btn = wait.until(
                            EC.element_to_be_clickable((By.ID, "mainTab:detailLot:ligne_section_form:btn_add_ngp"))
                        )
                        ajouter_ngp_btn.click()
                        print(f"      ✓ NGP ajouté")
                        hp.sleep(1)
                    except Exception as e:
                        print(f"      ❌ Erreur ajout NGP: {e}")
                        raise Exception("Field entry error")
            
                    # Valider ligne avec retry et gestion blocker UI + stale element
                    print(f"      🔄 Validation de la ligne...")
                    ligne_validated = False
                    
                    for val_attempt in range(3):
                        try:
                            if val_attempt > 0:
                                print(f"         🔄 Tentative validation {val_attempt + 1}/3...")
                                hp.sleep(1)
                            
                            # Attendre que le blocker UI disparaisse
                            wait_for_ui_blocker_disappear(driver, timeout=10)
                            hp.sleep(0.5)
                            
                            # Re-chercher le bouton à chaque tentative (évite stale element)
                            valider_ligne_btn = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:detailLot:ligne_section_form:btn_confirmer_ligne"))
                            )
                            
                            # Scroll into view
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", valider_ligne_btn)
                            hp.sleep(0.3)
                            
                            # Attendre que le blocker disparaisse avant de cliquer
                            wait_for_ui_blocker_disappear(driver, timeout=5)
                            
                            # Essayer clic normal puis JavaScript
                            try:
                                if val_attempt == 0:
                                    print(f"         🖱️  Tentative clic Selenium standard...")
                                WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.ID, "mainTab:detailLot:ligne_section_form:btn_confirmer_ligne")))
                                # Re-find button before click to avoid stale element
                                fresh_btn = driver.find_element(By.ID, "mainTab:detailLot:ligne_section_form:btn_confirmer_ligne")
                                fresh_btn.click()
                                print(f"         ✅ SUCCÈS: Ligne validée (méthode Selenium, tentative {val_attempt + 1})")
                                ligne_validated = True
                                break
                            except Exception as click_err:
                                if val_attempt < 2:
                                    print(f"         ⚠️  Clic Selenium échoué: {click_err}")
                                    print(f"         🔄 Passage à JavaScript fallback...")
                                # Re-find for JavaScript click too
                                fresh_btn_js = driver.find_element(By.ID, "mainTab:detailLot:ligne_section_form:btn_confirmer_ligne")
                                driver.execute_script("arguments[0].click();", fresh_btn_js)
                                print(f"         ✅ SUCCÈS: Ligne validée (méthode JavaScript, tentative {val_attempt + 1})")
                                ligne_validated = True
                                break
                            
                        except Exception as e:
                            if val_attempt < 2:
                                print(f"         ❌ Tentative {val_attempt + 1} échouée: {e}")
                                # Check if stale element - if so, just retry without going home
                                if "stale element" in str(e).lower():
                                    print(f"         ℹ️  Stale element détecté - retry sans quitter formulaire")
                            else:
                                print(f"         ❌ Erreur validation ligne après 3 tentatives: {e}")
                    
                    if not ligne_validated:
                        print(f"      ❌ Impossible de valider la ligne après 3 tentatives")
                        # Don't go to accueil, let outer retry handle it
                        raise Exception("Validation failed after retries")
                    
                    # Attendre que le blocker disparaisse après validation
                    wait_for_ui_blocker_disappear(driver, timeout=10)
                    hp.sleep(2)

                    # Relire la ligne enregistrée (BADR l'a parfois gardée vide) → correction sur place
                    if not ensure_lot_line_saved(driver, dum_data['p'], dum_data['p_brut'], lta_reference_existing):
                        raise Exception("Ligne lot non enregistrée correctement")
                    
                    print(f"   ✅ Lot {dum_index} créé!")
                    lot_creation_successful = True  # Mark success - exit while loop
                    
                except Exception as lot_error:
                    # Défi JS F5 ASM détecté pendant la saisie du lot (réponse AJAX = page « Please
                    # enable JavaScript… » → voile BlockUI coincé) : retenter le MÊME lot sur cette
                    # page ne peut pas aboutir. On sort tout de suite — l'appelant recharge la page
                    # (script TSPD) puis reprend l'ED au checkpoint.
                    if _f5_abort_lot(dum_index):
                        return False
                    # Error occurred during lot creation
                    retry_attempt += 1
                    
                    error_message = str(lot_error)
                    
                    # Categorize the error type
                    is_field_error = "Field entry error" in error_message or "Field validation error" in error_message or "Empty field" in error_message
                    is_validation_error = "Validation failed" in error_message or "Validation error" in error_message
                    is_selenium_error_bool = is_selenium_error(lot_error)
                    
                    # Decision: Should we retry?
                    if retry_attempt < MAX_LOT_RETRIES:
                        # Determine recovery strategy based on error type
                        if is_field_error:
                            print(f"      ⚠️ Erreur champ détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - Les champs seront re-remplis...")
                            # No need to recreate lot - fields will be refilled in next attempt
                            try:
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                hp.sleep(1)
                            except:
                                pass
                            continue  # Retry the lot in while loop
                            
                        elif is_validation_error:
                            print(f"      ⚠️ Erreur validation détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - La validation sera retentée...")
                            # No need to recreate lot - validation will be retried
                            try:
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                hp.sleep(1)
                            except:
                                pass
                            continue  # Retry the lot in while loop
                            
                        elif is_selenium_error_bool:
                            print(f"      ⚠️ Erreur Selenium détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - même déclaration, sans refresh...")
                            recover_ed_lot_form(driver, wait, lot_reference)
                            if _f5_abort_lot(dum_index):
                                return False
                            continue  # Retry the lot in while loop
                        else:
                            # Unknown error type - same recovery, on the same declaration
                            print(f"      ⚠️ Erreur inconnue: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - même déclaration, sans refresh...")
                            recover_ed_lot_form(driver, wait, lot_reference)
                            if _f5_abort_lot(dum_index):
                                return False
                            continue  # Retry the lot in while loop
                    else:
                        # Max retries reached
                        print(f"      ❌ Échec après {MAX_LOT_RETRIES} tentatives pour lot {dum_index}")
                        print(f"      Dernière erreur: {error_message}")
                        return_to_home_after_error(driver)
                        return False

            # Checkpoint tous les N lots: SAUVEGARDER, noter la référence, revenir à l'onglet LTA
            if ed_checkpoint_due(dum_index, len(dum_lots_data)):
                if not ed_lot_checkpoint(driver, wait, lta_folder_path, ckpt_key,
                                         ckpt_lots[:dum_index], ckpt_lots[dum_index:], ckpt_lta_ref,
                                         search_ds=(shipper_data['serie'], shipper_data['cle'])):
                    return_to_home_after_error(driver)
                    return False

        print(f"\n   ✅ Tous les lots ({len(dum_lots_data)}) créés!")
        
        # ==================================================================
        # ÉTAPE MED.7: Sauvegarder l'ED modifié
        # ==================================================================
        print("\n   💾 Sauvegarde de l'ED modifié...")
        
        try:
            # Stratégie robuste: chercher par texte puis par ID si échoue
            try:
                sauvegarder_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'ui-menuitem-link')]//span[text()='SAUVEGARDER']/parent::a"))
                )
                sauvegarder_link.click()
                print("      ✓ Bouton 'SAUVEGARDER' cliqué")
            except:
                # Fallback: par ID
                sauvegarder_link = wait.until(
                    EC.element_to_be_clickable((By.ID, "secure_174"))
                )
                sauvegarder_link.click()
                print("      ✓ Bouton 'SAUVEGARDER' cliqué (via ID)")
            ED_SAVE_CLICKED['value'] = True  # un ED est désormais enregistré dans BADR

            hp.sleep(3)  # Attendre la sauvegarde
            print("      ✓ Etat de Dépotage sauvegardé")
            
        except Exception as e:
            print(f"      ❌ Erreur sauvegarde: {e}")
            return_to_home_after_error(driver)
            return False
        
        # MED.7.2: Extraire la référence "sauvegardée" (avant validation)
        # Cette référence sera utilisée en cas d'échec de validation
        sauvegarde_reference = None
        for extract_attempt in range(3):
            try:
                if extract_attempt > 0:
                    hp.sleep(1)
                
                hp.sleep(2)  # Attendre que la référence s'affiche
                
                # Re-find reference table on each attempt
                reference_table = driver.find_element(By.CSS_SELECTOR, "table.reference")
                
                # Re-find rows to avoid stale element
                rows = reference_table.find_elements(By.TAG_NAME, "tr")
                if len(rows) >= 2:
                    # Re-find cells immediately
                    data_row_cells = rows[1].find_elements(By.TAG_NAME, "td")
                    
                    if len(data_row_cells) >= 5:
                        # Extract data immediately
                        serie_value = data_row_cells[3].text.strip()
                        cle_value = data_row_cells[4].text.strip()
                        
                        # Enlever les zéros initiaux de la série
                        serie_clean = str(int(serie_value)) if serie_value.isdigit() else serie_value
                        
                        # Combiner: [Série][Clé]
                        sauvegarde_reference = f"{serie_clean}{cle_value}"
                        
                        print(f"      ✓ Référence sauvegardée extraite: {sauvegarde_reference}")
                        print(f"         (Série={serie_value} → {serie_clean}, Clé={cle_value})")
                        break
            except Exception as e:
                if extract_attempt < 2:
                    if "stale element" in str(e).lower():
                        continue  # Retry on stale element
                else:
                    print(f"      ⚠️  Impossible d'extraire la référence sauvegardée après 3 tentatives: {e}")
                    print(f"         (Continuera avec extraction après validation)")
                    # Continuer quand même - on essaiera après validation
        record_ed_checkpoint(
            lta_folder_path, ckpt_key, "tous les lots sauvegardés — validation en cours",
            ckpt_lots, [],
            {'serie': None, 'cle': None, 'reference': sauvegarde_reference} if sauvegarde_reference else None,
            ckpt_lta_ref, search_ds=(shipper_data['serie'], shipper_data['cle']))

        # ==================================================================
        # ÉTAPE MED.8: Valider l'ED modifié
        # ==================================================================
        print("\n   ✅ Validation de l'ED modifié...")
        
        try:
            # Stratégie robuste: chercher par texte puis par ID si échoue
            try:
                valider_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'ui-menuitem-link')]//span[text()='VALIDER']/parent::a"))
                )
                valider_link.click()
                print("      ✓ Bouton 'VALIDER' cliqué")
            except:
                # Fallback: par ID
                valider_link = wait.until(
                    EC.element_to_be_clickable((By.ID, "secure_176"))
                )
                valider_link.click()
                print("      ✓ Bouton 'VALIDER' cliqué (via ID)")
            
            hp.sleep(4)  # Attendre la validation
            
        except Exception as e:
            print(f"      ❌ Erreur validation: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE MED.9: Vérifier la réponse de validation et extraire référence
        # ==================================================================
        print("\n   🔍 Vérification du résultat de validation...")
        
        # Vérifier messages de succès/erreur
        try:
            hp.sleep(2)
            
            # Chercher erreurs
            error_msg = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail, span.ui-messages-error-detail")

            # Blocage + partiel: E2800435 (contenants calculés ≠ déclarés) → déclarer la
            # valeur calculée par BADR (si cohérente), sauvegarder et revalider UNE fois.
            if error_msg and quantites_ctx:
                error_texts = [e.text.strip() for e in error_msg]
                contenants_error = next((t for t in error_texts if 'E2800435' in t), error_texts[0])
                if retry_validation_with_system_contenants(driver, wait, contenants_error, quantites_ctx):
                    print("\n   🔍 Vérification du résultat de la nouvelle validation...")
                    error_msg = [e for e in driver.find_elements(
                        By.CSS_SELECTOR, "div.ui-messages-error-detail, span.ui-messages-error-detail")
                        if e.is_displayed() and e.text.strip()]

            # Ligne(s) de lot mal enregistrée(s) → corriger dans CE MÊME ED puis revalider.
            # Seuls les lots créés ici sont corrigés (les N° incluent les lots bloqués existants).
            lot_line_texts = [e.text.strip() for e in error_msg if e.is_displayed() and e.text.strip()]
            if parse_lot_line_errors(lot_line_texts):
                expected_lots = []
                for i, d in enumerate(dum_lots_data, start=1):
                    if lot_ref_base is not None:
                        suffix = d['split_id'] if d.get('is_split') and d.get('split_id') else d['dum_number']
                        reference = f"{lot_ref_base}/{suffix}"
                    else:
                        reference = f"{lta_reference_existing}/{i}"
                    expected_lots.append({'reference': reference, 'p': d['p'], 'p_brut': d['p_brut']})
                validated, _remaining = repair_lot_errors_and_revalidate(
                    driver, wait, lot_line_texts, expected_lots, lta_reference_existing, index_fallback=False)
                error_msg = [] if validated else ([e for e in driver.find_elements(
                    By.CSS_SELECTOR, "div.ui-messages-error-detail, span.ui-messages-error-detail")
                    if e.is_displayed() and e.text.strip()] or error_msg)

            if error_msg and len(error_msg) > 0:
                error_text = error_msg[0].text.strip()
                print(f"      ❌ Erreur validation: {error_text}")

                # Si erreur et qu'on a la référence sauvegardée, l'enregistrer dans shipper
                if sauvegarde_reference:
                    try:
                        lta_name = os.path.basename(lta_folder_path)
                        parent_dir = os.path.dirname(lta_folder_path)
                        lta_name_with_underscore = lta_name.replace(" ", "_")
                        shipper_pattern = f"{lta_name_with_underscore}_*.txt"
                        shipper_files = glob.glob(os.path.join(parent_dir, shipper_pattern))
                        
                        if shipper_files:
                            shipper_file = shipper_files[0]
                            
                            # Lire le fichier actuel
                            with open(shipper_file, 'r', encoding='utf-8') as f:
                                lines = [line.rstrip('\n') for line in f.readlines()]
                            
                            # S'assurer qu'on a au moins 3 lignes
                            while len(lines) < 3:
                                lines.append("")
                            
                            # Ajouter ou remplacer la ligne 4 avec la référence sauvegardée
                            if len(lines) == 3:
                                lines.append(sauvegarde_reference)
                            elif len(lines) >= 4:
                                lines[3] = sauvegarde_reference
                            
                            # Réécrire le fichier
                            with open(shipper_file, 'w', encoding='utf-8') as f:
                                f.write('\n'.join(lines))
                            
                            print(f"      ✓ Référence sauvegardée écrite dans {os.path.basename(shipper_file)}")
                            print(f"         Ligne 4: {sauvegarde_reference} (NON VALIDÉE - ERREUR)")
                    except Exception as e:
                        print(f"      ⚠️  Impossible de sauvegarder la référence: {e}")
                
                return_to_home_after_error(driver)
                return False
            
            # Chercher succès
            success_msg = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info-detail, span.ui-messages-info-detail")
            
            if success_msg and len(success_msg) > 0:
                success_text = success_msg[0].text
                print(f"      ✅ Succès: {success_text}")
            else:
                print("      ✅ ED modifié validé avec succès")
            
            # MED.9.1: Extraire la référence validée
            print("      ✓ Extraction de la référence validée...")
            
            ds_reference = None
            for extract_attempt in range(3):
                try:
                    if extract_attempt > 0:
                        hp.sleep(1)
                    
                    # Re-find reference table on each attempt
                    reference_table = wait.until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, "table.reference"))
                    )
                    
                    # Re-find rows to avoid stale element
                    rows = reference_table.find_elements(By.TAG_NAME, "tr")
                    if len(rows) < 2:
                        if extract_attempt < 2:
                            continue
                        print("      ⚠️  Table de référence incomplète")
                        # Utiliser la référence sauvegardée si disponible
                        if sauvegarde_reference:
                            ds_reference = sauvegarde_reference
                            print(f"      ✓ Utilisation référence sauvegardée: {ds_reference}")
                        else:
                            print("      ⚠️  Aucune référence disponible")
                            ds_reference = None
                        break
                    else:
                        # Re-find cells immediately
                        data_row_cells = rows[1].find_elements(By.TAG_NAME, "td")
                        
                        if len(data_row_cells) < 5:
                            if extract_attempt < 2:
                                continue
                            print("      ⚠️  Données de référence incomplètes")
                            # Utiliser la référence sauvegardée si disponible
                            if sauvegarde_reference:
                                ds_reference = sauvegarde_reference
                                print(f"      ✓ Utilisation référence sauvegardée: {ds_reference}")
                            else:
                                ds_reference = None
                            break
                        else:
                            # Extract data immediately
                            serie_value = data_row_cells[3].text.strip()
                            cle_value = data_row_cells[4].text.strip()
                            
                            # Enlever les zéros initiaux de la série
                            serie_clean = str(int(serie_value)) if serie_value.isdigit() else serie_value
                            
                            # Combiner: [Série][Clé]
                            ds_reference = f"{serie_clean}{cle_value}"
                            
                            print(f"      ✓ Référence extraite: Série={serie_value} → {serie_clean}, Clé={cle_value}")
                            print(f"      ✓ Référence DS complète: {ds_reference}")
                            break
                    
                except Exception as e:
                    if extract_attempt < 2:
                        if "stale element" in str(e).lower():
                            print(f"      ℹ️  Stale element - retry extraction référence (tentative {extract_attempt + 1}/3)")
                            continue
                    else:
                        print(f"      ⚠️  Erreur extraction référence après 3 tentatives: {e}")
                        # Utiliser la référence sauvegardée si disponible
                        if sauvegarde_reference:
                            ds_reference = sauvegarde_reference
                            print(f"      ✓ Utilisation référence sauvegardée: {ds_reference}")
                        else:
                            ds_reference = None
                
            # MED.9.2: Enregistrer la référence dans le fichier shipper (ligne 4)
            # NOTE: Must be OUTSIDE the for-loop so it runs after break (successful extraction)
            if ds_reference and partial_mode:
                # Blocage + partiel: ds_validated du partiel = checkpoint (un relancement
                # ne refera pas ce partiel) et source de la colonne "DS Validé" de la GUI
                try:
                    lta_name = os.path.basename(lta_folder_path)
                    parent_dir = os.path.dirname(lta_folder_path) or "."
                    save_ds_validated_to_partial_config(parent_dir, lta_name, partial_number, ds_reference)
                except Exception as e:
                    print(f"      ⚠️  Erreur mise à jour partial config: {e}")
            elif ds_reference:
                try:
                    lta_name = os.path.basename(lta_folder_path)
                    parent_dir = os.path.dirname(lta_folder_path)
                    
                    # Chercher le fichier shipper: [X]eme_LTA_*.txt
                    lta_name_with_underscore = lta_name.replace(" ", "_")
                    shipper_pattern = f"{lta_name_with_underscore}_*.txt"
                    shipper_files = glob.glob(os.path.join(parent_dir, shipper_pattern))
                    
                    if not shipper_files:
                        print(f"      ⚠️  Fichier shipper introuvable: {shipper_pattern}")
                    else:
                        shipper_file = shipper_files[0]
                        
                        # Lire le fichier actuel
                        with open(shipper_file, 'r', encoding='utf-8') as f:
                            lines = [line.rstrip('\n') for line in f.readlines()]
                        
                        # S'assurer qu'on a au moins 3 lignes (shipper, serie+cle, location)
                        while len(lines) < 3:
                            lines.append("")
                        
                        # Ajouter ou remplacer la ligne 4 (index 3) avec la référence DS
                        if len(lines) == 3:
                            # Ajouter ligne 4
                            lines.append(ds_reference)
                            action = "ajoutée"
                        elif len(lines) >= 4:
                            # Remplacer ligne 4 existante
                            lines[3] = ds_reference
                            action = "mise à jour"
                        
                        # Réécrire le fichier
                        with open(shipper_file, 'w', encoding='utf-8') as f:
                            f.write('\n'.join(lines))
                        
                        print(f"      ✓ Référence DS {action} dans {os.path.basename(shipper_file)}")
                        print(f"         Ligne 4: {ds_reference}")
                
                except Exception as e:
                    print(f"      ⚠️  Erreur mise à jour fichier shipper: {e}")
        
        except Exception as e:
            print(f"      ⚠️  Erreur vérification validation: {e}")
        
        # ==================================================================
        # FIN - Retour à l'accueil
        # ==================================================================
        print("\n   🏠 Retour à l'accueil...")
        try:
            driver.switch_to.default_content()
            accueil_btn = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.ID, "quitter"))
            )
            try:
                accueil_btn.click()
            except:
                driver.execute_script("arguments[0].click();", accueil_btn)
            hp.sleep(2)
        except:
            pass
        
        print("\n" + "="*70)
        print("✅ MODIFICATION ED BLOCAGE TERMINÉE AVEC SUCCÈS")
        print("="*70)
        
        return True
    
    except Exception as e:
        print(f"\n❌ ERREUR MODIFICATION ED BLOCAGE: {e}")
        import traceback
        traceback.print_exc()
        return_to_home_after_error(driver)
        return False


def correct_blocage_weights(lta_folder_path, corrected_weight):
    """
    Corrige les poids dans generated_excel et summary_file pour un LTA blocage.
    
    Étapes:
    BC.2.1: Mettre à jour global P,BRUT (B6) dans generated_excel
    BC.2.2: Détecter tous les DUMs dynamiquement
    BC.2.3: Calculer la somme des DUM P,BRUT
    BC.2.4: Ajuster le dernier DUM si nécessaire
    BC.3: Mettre à jour le dernier DUM dans summary_file
    
    Args:
        lta_folder_path: Chemin du dossier LTA
        corrected_weight: Poids corrigé (float)
    
    Returns:
        bool: True si succès, False sinon
    """
    try:
        print(f"\n   📝 Correction des fichiers Excel pour blocage...")
        
        # Trouver le fichier generated_excel
        generated_excel_path = None
        for file in os.listdir(lta_folder_path):
            if file.startswith("generated_excel") and file.endswith(".xlsx"):
                generated_excel_path = os.path.join(lta_folder_path, file)
                break
        
        if not generated_excel_path:
            print(f"      ❌ Fichier generated_excel non trouvé")
            return False
        
        # Trouver le fichier summary_file
        summary_file_path = None
        for file in os.listdir(lta_folder_path):
            if file.startswith("summary_file") and file.endswith(".xlsx"):
                summary_file_path = os.path.join(lta_folder_path, file)
                break
        
        if not summary_file_path:
            print(f"      ❌ Fichier summary_file non trouvé")
            return False
        
        # ========== BC.2: Mise à jour generated_excel ==========
        print(f"\n      📊 Mise à jour generated_excel...")
        
        # Fermer le fichier Excel s'il est ouvert
        close_excel_file(generated_excel_path)
        
        wb = load_workbook(generated_excel_path, data_only=False)
        ws = wb['Summary']
        
        # BC.2.1: Mettre à jour global P,BRUT (B6)
        old_global_pbrut = ws['B6'].value
        ws['B6'] = corrected_weight
        print(f"         ✓ Global P,BRUT (B6): {old_global_pbrut} → {corrected_weight}")
        
        # BC.2.2: Détecter tous les DUMs dynamiquement
        print(f"\n      🔍 Détection des DUMs:")
        
        dum_count = 0
        dum_pbrut_cells = []
        
        row = 11  # Première ligne possible pour DUM 1
        while row < 500:  # Limite de sécurité
            cell_value = ws[f'C{row}'].value
            
            # Vérifier si c'est un header DUM
            if cell_value and isinstance(cell_value, str) and 'DUM' in cell_value.upper():
                dum_count += 1
                pnet_row = row + 3  # P,NET est 3 lignes sous le header
                pbrut_row = row + 4  # P,BRUT est 4 lignes sous le header
                pnet_cell = f'B{pnet_row}'
                pbrut_cell = f'B{pbrut_row}'
                pnet_value = ws[pnet_cell].value
                pbrut_value = ws[pbrut_cell].value
                
                dum_pbrut_cells.append({
                    'dum_number': dum_count,
                    'pnet_cell': pnet_cell,
                    'pbrut_cell': pbrut_cell,
                    'pnet_value': float(pnet_value) if pnet_value else 0.0,
                    'pbrut_value': float(pbrut_value) if pbrut_value else 0.0
                })
                
                print(f"         ✓ DUM {dum_count} trouvé ({pbrut_cell}): P,NET={pnet_value} kg, P,BRUT={pbrut_value} kg")
                
                row += 7  # Passer au prochain DUM potentiel
            else:
                row += 1
                
                # Si on a déjà trouvé des DUMs et qu'on a 10 lignes vides, arrêter
                if dum_count > 0:
                    last_pbrut_row = int(dum_pbrut_cells[-1]['pbrut_cell'][1:])
                    if row > last_pbrut_row and all(ws[f'C{r}'].value is None for r in range(row, min(row + 10, 500))):
                        break
        
        if dum_count == 0:
            print(f"         ❌ Aucun DUM détecté")
            wb.close()
            return False
        
        print(f"         ──────────────────────────────")
        print(f"         📊 Total: {dum_count} DUMs détectés")
        
        # BC.2.3: Calculer la somme des DUM P,BRUT
        dum_sum = sum(dum['pbrut_value'] for dum in dum_pbrut_cells)
        dum_sum = round(dum_sum, 3)
        print(f"         📊 Somme actuelle: {dum_sum} kg")
        
        # BC.2.4: Ajuster les DUMs si nécessaire
        difference = round(dum_sum - corrected_weight, 3)
        
        if abs(difference) < 0.01:
            print(f"\n      ✅ Aucun ajustement nécessaire (différence: {difference} kg)")
        else:
            print(f"\n      ⚙️  Ajustement requis:")
            print(f"         Différence à ajuster: {difference} kg")
            
            if difference > 0:
                # Cas 1: On doit SOUSTRAIRE (dum_sum > corrected_weight)
                print(f"         📉 Soustraction nécessaire")
                
                remaining_to_subtract = difference
                adjusted_dums = []
                
                # Parcourir les DUMs en ordre inverse pour soustraire (du dernier au premier)
                for i in range(len(dum_pbrut_cells) - 1, -1, -1):
                    # Epsilon = 0.005 (moitié du plus petit incrément de 0.01 kg).
                    # Un reste de PILE 0.01 kg est un VRAI ajustement à appliquer —
                    # avec l'ancien seuil `<= 0.01` la boucle sortait immédiatement et
                    # ne soustrayait jamais ce 0.01, laissant la somme fausse
                    # (ex: 784.32 au lieu de 784.31).
                    if remaining_to_subtract < 0.005:
                        break
                    
                    dum = dum_pbrut_cells[i]
                    is_last_dum = (i == len(dum_pbrut_cells) - 1)
                    
                    # Calculer la marge disponible: P,BRUT - P,NET
                    # Pour le dernier DUM, on accepte une marge minimale plus petite (0.01 au lieu de 1 kg)
                    min_margin_required = 0.01 if is_last_dum else 1.0
                    available_margin = round(dum['pbrut_value'] - dum['pnet_value'] - min_margin_required, 3)
                    
                    # Pour le dernier DUM avec un ajustement très petit, forcer la soustraction
                    if is_last_dum and remaining_to_subtract <= 0.3:
                        # Ajustement fin sur le dernier DUM : garantir que P,BRUT reste > P,NET
                        max_safe_subtract = round(dum['pbrut_value'] - dum['pnet_value'] - 0.01, 3)
                        if max_safe_subtract >= remaining_to_subtract:
                            # On peut soustraire en toute sécurité
                            can_subtract = remaining_to_subtract
                            new_pbrut = round(dum['pbrut_value'] - can_subtract, 3)
                            
                            # Vérifier que la règle P,BRUT > P,NET est respectée
                            if new_pbrut > dum['pnet_value']:
                                # Mettre à jour dans Excel
                                ws[dum['pbrut_cell']] = new_pbrut
                                
                                adjusted_dums.append({
                                    'dum_number': dum['dum_number'],
                                    'cell': dum['pbrut_cell'],
                                    'old_value': dum['pbrut_value'],
                                    'new_value': new_pbrut,
                                    'subtracted': can_subtract
                                })
                                
                                print(f"         ✓ DUM {dum['dum_number']} ({dum['pbrut_cell']}): {dum['pbrut_value']} → {new_pbrut} kg (-{can_subtract} kg)")
                                print(f"            Règle respectée: P,NET={dum['pnet_value']} < P,BRUT={new_pbrut} (marge: {round(new_pbrut - dum['pnet_value'], 3)} kg)")
                                
                                remaining_to_subtract = round(remaining_to_subtract - can_subtract, 3)
                                dum['pbrut_value'] = new_pbrut  # Mettre à jour pour le calcul final
                                continue
                    
                    # Cas normal : vérifier la marge disponible
                    if available_margin > 0.01:
                        # On peut soustraire de ce DUM (en gardant P,BRUT > P,NET)
                        can_subtract = min(available_margin, remaining_to_subtract)
                        new_pbrut = round(dum['pbrut_value'] - can_subtract, 3)
                        
                        # Mettre à jour dans Excel
                        ws[dum['pbrut_cell']] = new_pbrut
                        
                        adjusted_dums.append({
                            'dum_number': dum['dum_number'],
                            'cell': dum['pbrut_cell'],
                            'old_value': dum['pbrut_value'],
                            'new_value': new_pbrut,
                            'subtracted': can_subtract
                        })
                        
                        print(f"         ✓ DUM {dum['dum_number']} ({dum['pbrut_cell']}): {dum['pbrut_value']} → {new_pbrut} kg (-{can_subtract} kg)")
                        print(f"            Règle respectée: P,NET={dum['pnet_value']} < P,BRUT={new_pbrut} (marge: {round(new_pbrut - dum['pnet_value'], 3)} kg)")
                        
                        remaining_to_subtract = round(remaining_to_subtract - can_subtract, 3)
                        dum['pbrut_value'] = new_pbrut  # Mettre à jour pour le calcul final
                    else:
                        print(f"         ⚠️  DUM {dum['dum_number']}: Marge insuffisante (P,BRUT={dum['pbrut_value']}, P,NET={dum['pnet_value']}, disponible={max(0, available_margin)} kg)")
                
                if remaining_to_subtract > 0.005:
                    print(f"         ⚠️  ATTENTION: {remaining_to_subtract} kg n'ont pas pu être soustraits (marges insuffisantes)")
                else:
                    print(f"         ✅ Soustraction complète réussie")
                    
            else:
                # Cas 2: On doit AJOUTER (dum_sum < corrected_weight)
                print(f"         📈 Addition nécessaire")
                
                to_add = abs(difference)
                last_dum = dum_pbrut_cells[-1]
                new_pbrut = round(last_dum['pbrut_value'] + to_add, 3)
                
                ws[last_dum['pbrut_cell']] = new_pbrut
                print(f"         ✓ Dernier DUM ajusté ({last_dum['pbrut_cell']}): {last_dum['pbrut_value']} → {new_pbrut} kg (+{to_add} kg)")
                print(f"            Règle respectée: P,NET={last_dum['pnet_value']} < P,BRUT={new_pbrut}")
                
                last_dum['pbrut_value'] = new_pbrut  # Mettre à jour pour le calcul final
            
            # Vérifier la nouvelle somme
            new_sum = sum(dum['pbrut_value'] for dum in dum_pbrut_cells)
            new_sum = round(new_sum, 3)
            print(f"         ✓ Nouvelle somme: {new_sum} kg")
            print(f"         ✓ Objectif: {corrected_weight} kg")
            print(f"         ✓ Écart final: {round(abs(new_sum - corrected_weight), 3)} kg ✅")
        
        # Sauvegarder generated_excel
        wb.save(generated_excel_path)
        wb.close()
        print(f"      ✓ generated_excel sauvegardé")
        
        # ========== BC.3: Mise à jour summary_file ==========
        print(f"\n      📊 Mise à jour summary_file...")
        
        # Fermer le fichier Excel s'il est ouvert
        close_excel_file(summary_file_path)
        
        wb_summary = load_workbook(summary_file_path, data_only=False)
        ws_summary = wb_summary.active
        
        # Mettre à jour TOUS les DUMs ajustés dans summary_file (colonne D)
        # Format summary_file: Row 1 = Header, Row 2 = DUM 1, Row 3 = DUM 2, etc.
        # Colonne D = P,BRUT
        for dum in dum_pbrut_cells:
            summary_row = dum['dum_number'] + 1  # +1 car header en ligne 1
            summary_cell = f'D{summary_row}'
            old_value = ws_summary[summary_cell].value
            new_value = dum['pbrut_value']
            
            # Ne logger que si la valeur a changé
            if old_value != new_value:
                ws_summary[summary_cell] = new_value
                print(f"         ✓ DUM {dum['dum_number']} ({summary_cell}): {old_value} → {new_value}")
        
        # Sauvegarder summary_file
        wb_summary.save(summary_file_path)
        wb_summary.close()
        print(f"      ✓ summary_file sauvegardé")
        
        print(f"\n   ✅ Corrections blocage terminées")
        print(f"   ℹ️  Note: ED existant sera modifié ultérieurement (pas de création)")
        
        return True
    
    except Exception as e:
        print(f"      ❌ Erreur correction blocage: {e}")
        traceback.print_exc()
        return False

# Voiles PrimeFaces/BADR visibles dans le cadre COURANT et dans le document RACINE.
# Pourquoi les deux : le BlockUI « Traitement en cours… » de hab_index.xhtml (widget
# `viewBlock`, block=`layoutBodyScd`) est un enfant du document racine et couvre TOUTE
# l'iframe de la déclaration ; les recherches Selenium dans le cadre ne le voyaient pas
# (et is_displayed() ne tient compte ni de l'opacité d'un fadeIn/fadeOut ni du viewport).
_BLOCKERS_JS = r"""
function __badrBlkDesc(el) {
  var cls = String(el.className || '').trim().split(/\s+/).slice(0, 3).join('.');
  return (el.tagName || '').toLowerCase() + (el.id ? '#' + el.id : '') + (cls ? '.' + cls : '');
}
function __badrBlkScan(doc, where) {
  var out = [];
  if (!doc) return out;
  var win = doc.defaultView || null;
  if (!win) return out;
  var sels = ['.ui-blockui', '.ui-blockui-content', '.ui-widget-overlay', "[id*='blocker']"];
  var seen = [];
  for (var i = 0; i < sels.length; i++) {
    var els;
    try { els = doc.querySelectorAll(sels[i]); } catch (e) { continue; }
    for (var j = 0; j < els.length; j++) {
      var el = els[j];
      if (seen.indexOf(el) >= 0) continue;
      seen.push(el);
      try {
        var cs = win.getComputedStyle(el);
        if (!cs || cs.display === 'none' || cs.visibility === 'hidden') continue;
        if (parseFloat(cs.opacity || '1') <= 0.05) continue;
        var r = el.getBoundingClientRect();
        if (r.width < 2 || r.height < 2) continue;
        var vw = win.innerWidth || 0, vh = win.innerHeight || 0;
        if (r.right <= 0 || r.bottom <= 0 || (vw && r.left >= vw) || (vh && r.top >= vh)) continue;
        out.push(where + ':' + __badrBlkDesc(el) + ' ' + Math.round(r.width) + 'x' + Math.round(r.height));
      } catch (e) {}
    }
  }
  return out;
}
var res = [];
try { res = res.concat(__badrBlkScan(document, 'cadre')); } catch (e) {}
try {
  if (window.top && window.top !== window && window.top.document) {
    res = res.concat(__badrBlkScan(window.top.document, 'top'));
  }
} catch (e) {}
return res;
"""


def _visible_blockers(driver):
    """Liste des voiles visibles (BlockUI « Traitement en cours… », overlays) dans le cadre
    courant ET dans le document racine. Liste vide = aucun voile."""
    try:
        res = driver.execute_script(_BLOCKERS_JS)
        if isinstance(res, (list, tuple)):
            return [str(x) for x in res]
        return []
    except hp.BadrBlocked:
        raise
    except Exception:
        return []


def wait_for_ui_blocker_disappear(driver, timeout=10):
    """
    Attend que le blocker UI (overlay) disparaisse avant de continuer.
    Regarde le cadre courant ET le document racine (viewBlock « Traitement en cours… »).
    
    Args:
        driver: WebDriver Selenium
        timeout: Temps maximum d'attente en secondes (défaut: 10)
    
    Returns:
        bool: True si blocker disparu, False si timeout
    """
    start_time = time.time()
    last_chal_probe = 0.0
    while True:
        blockers = _visible_blockers(driver)
        if not blockers:
            return True
        # Défi JS F5 ASM en réponse AJAX : le voile ne partira jamais → inutile d'attendre
        # le timeout, on le signale dès ~1 s d'attente (puis sonde toutes les ~1 s).
        _now = time.time()
        if _now - start_time >= 1.0 and _now - last_chal_probe >= 1.0:
            last_chal_probe = _now
            try:
                if _f5_challenge_probe(driver):
                    return False
            except hp.BadrBlocked:
                raise
            except Exception:
                pass
        if time.time() - start_time >= timeout:
            # Diagnostic : voile encore là après le délai — le serveur BADR travaille-t-il
            # encore (XHR en cours) ou le voile est-il resté bloqué sans requête ?
            try:
                inflight = _ajax_inflight(driver)
            except Exception:
                inflight = -1
            try:
                pending = _pending_ajax(driver)
            except Exception:
                pending = []
            print(f"      ⏳ Voile BlockUI toujours visible après {timeout:g} s "
                  f"({'; '.join(blockers)[:160]}) — requêtes AJAX en cours: {inflight}")
            for p in pending[:4]:
                extra = ""
                if p["bi"]:
                    extra += f" [{p['bi'][:110]}]"
                if p["top"]:
                    extra += " (document racine)"
                print(f"         ↳ XHR en attente depuis {p['age']:.0f} s : "
                      f"{p['m']} {p['u'][:120]}{extra}")
            # Diagnostic « voile coincé » : jQuery.active (compteur AJAX jQuery), dernières
            # erreurs JS et dernières réponses XHR (window.__badrErr / __badrRes, posés par
            # human_pacing._NET_HOOK_JS). Une exception dans un handler de réponse laisse
            # jQuery.active > 0 et le voile BlockUI en place sans XHR en vol.
            try:
                diag = _stuck_diag(driver)
            except Exception:
                diag = {}
            parts = []
            for _key, _label in (("frame", "cadre"), ("top", "top")):
                _p = diag.get(_key) if isinstance(diag, dict) else None
                if isinstance(_p, dict) and _p:
                    parts.append((_label, _p))
            if parts:
                print("         ↳ jQuery.active (compteur AJAX jQuery coincé ?) : "
                      + " ".join(f"{lbl}={p.get('jq', -1)}" for lbl, p in parts))
                for lbl, p in parts:
                    for err in (p.get("err") or [])[-2:]:
                        if not isinstance(err, dict):
                            continue
                        loc = ""
                        if err.get("s"):
                            loc = f" @{str(err.get('s'))[:140]}:{err.get('l', 0)}:{err.get('c', 0)}"
                        age = ""
                        try:
                            if err.get("age") is not None:
                                age = f", il y a {float(err.get('age')):.1f} s"
                        except (TypeError, ValueError):
                            pass
                        print(f"         ↳ erreur JS ({lbl}{age}): {str(err.get('m') or '')[:300]}{loc}")
                    for r in (p.get("res") or [])[-2:]:
                        if not isinstance(r, dict):
                            continue
                        bi = f" [{str(r.get('bi'))[:100]}]" if r.get("bi") else ""
                        age = ""
                        try:
                            if r.get("age") is not None:
                                age = f", il y a {float(r.get('age')):.1f} s"
                        except (TypeError, ValueError):
                            pass
                        print(f"         ↳ dernière réponse ({lbl}{age}): {r.get('m', '?')} "
                              f"{str(r.get('u') or '')[:110]} → {r.get('s')} "
                              f"({r.get('n', 0)} o, {r.get('d', 0)} ms){bi}")
                        head = str(r.get("head") or "")
                        if head:
                            print(f"            « {head[:300]} »")
                        tail = str(r.get("tail") or "")
                        if tail and tail not in head:
                            print(f"            … {tail[:200]} »")
            try:
                _chal_sid = _challenge_from_diag(diag)
            except Exception:
                _chal_sid = None
            if _chal_sid is not None:
                _F5_CHAL['seen'] = True
                _F5_CHAL['sid'] = _chal_sid
                print(f"         ↳ 🧩 DÉFI JavaScript F5 ASM en réponse AJAX — page « Please enable JavaScript… » "
                      f"(support ID {_chal_sid or '?'})")
                print("            → résolu uniquement par un rechargement complet de la page (script TSPD)")
                hp.notify_alert("DÉFI F5 ASM « Please enable JavaScript… » (réponse AJAX)",
                                f"support ID {_chal_sid or '?'} — voile BlockUI coincé (Phase 1/2)",
                                "défi à résoudre par rechargement complet de la page (script TSPD)")
            # Verdict + journal complet du voile coincé (logs/badr_stuck_blocker_*.json) : XHR en
            # attente, compteurs AJAX, dernières XHR — pour savoir si c'est F5, une requête sans
            # réponse ou un voile orphelin, même quand le défi F5 n'est pas détecté.
            try:
                _log_stuck_blocker(blockers, timeout, pending, diag, _chal_sid)
            except hp.BadrBlocked:
                raise
            except Exception as _log_err:
                print(f"         ⚠️  Journal du blocage non écrit: {_log_err}")
            return False
        hp.sleep(0.3)

# ----------------------------------------------------------------------
# Annexe (onglet Documents): diagnostic de l'upload
# ----------------------------------------------------------------------
# Enregistre chaque requête XHR de la page (URL, statut, début de la réponse) pour savoir ce
# que BADR répond vraiment à l'envoi du fichier (le loader apparaît puis disparaît sans rien
# ajouter à la liste). Sans effet sur le fonctionnement de la page.
_UPLOAD_XHR_HOOK_JS = """
if (!window.__badrXhrHook) {
  window.__badrXhrHook = true;
  var o = XMLHttpRequest.prototype.open, s = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (m, u) { this.__u = u; this.__m = m; return o.apply(this, arguments); };
  XMLHttpRequest.prototype.send = function (body) {
    var x = this, isFile = (typeof FormData !== 'undefined' && body instanceof FormData);
    x.addEventListener('loadend', function () {
      (window.__badrXhrLog = window.__badrXhrLog || []).push({
        url: String(x.__u || ''), method: String(x.__m || ''), file: isFile,
        status: x.status, text: String(x.responseText || '').substring(0, 60000)
      });
    });
    return s.apply(this, arguments);
  };
}
window.__badrXhrLog = [];
"""

_UPLOAD_MESSAGES_JS = """
var out = [];
document.querySelectorAll('.ui-messages-error-summary, .ui-messages-error-detail, .ui-messages-warn-detail, '
  + '.ui-growl-message, .ui-fileupload-content .ui-messages, .ui-fileupload-files .ui-fileupload-row, '
  + '.ui-fileupload-files tr').forEach(function (e) {
  var t = (e.innerText || '').trim();
  if (t && e.offsetParent !== null && out.indexOf(t) < 0) out.push(t);
});
return out;
"""


def _summarize_xhr_response(text):
    """Texte utile d'une réponse JSF (partial-response): messages d'erreur, exceptions, redirections."""
    text = text or ''
    found = re.findall(r'<error-message><!\[CDATA\[(.*?)\]\]>', text, re.S)
    found += re.findall(r'<error-name>(.*?)</error-name>', text, re.S)
    found += re.findall(r'<redirect url="([^"]+)"', text)
    found += re.findall(r'ui-messages-error-detail[^>]*>(?:<[^>]+>)*([^<]+)', text)
    if found:
        return ' | '.join(s.strip()[:300] for s in found if s.strip())
    # Page complète renvoyée (erreur côté serveur): chercher le message d'erreur dans le texte,
    # sans le CSS / les scripts de l'en-tête
    body = re.sub(r'<(script|style)[^>]*>.*?</\1>', ' ', text, flags=re.S | re.I)
    stripped = re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', ' ', body)).strip()
    hits = re.findall(r'[^.]{0,80}(?:erreur|error|exception|taille|size|refus|invalide|non autoris|session|expir).{0,250}',
                      stripped, re.I)
    hits = [h.strip() for h in hits if 'Traitement en cours' not in h]
    if hits:
        return ('[page complète] ' + ' | '.join(dict.fromkeys(hits)))[:600]
    return ('[page complète, aucun message d\'erreur trouvé] ' + stripped)[:300]


def _wait_ajax_idle(driver, timeout=15):
    """Attend que toutes les requêtes AJAX de la page soient terminées : jQuery.active,
    file PrimeFaces (PrimeFaces.ajax.Queue.xhrs) ET XHR suivies par notre hook
    (__badrInFlight, posé par human_pacing côté serveur de page).
    PrimeFaces enregistre type / référence / date par AJAX: envoyer le fichier ou cliquer
    un onglet avant la fin de ces requêtes peut le faire ignorer par BADR (ou viser un DOM
    en cours de remplacement). Retourne True si la page est au repos."""
    js = ("try { var pf = (window.PrimeFaces && PrimeFaces.ajax && PrimeFaces.ajax.Queue && "
          "PrimeFaces.ajax.Queue.xhrs) ? PrimeFaces.ajax.Queue.xhrs.length : 0; "
          "var n = ((window.jQuery && jQuery.active) ? jQuery.active : 0) + "
          "(window.__badrInFlight || 0) + pf; "
          "try { var T = window.top; if (T && T !== window) { "
          "var tpf = (T.PrimeFaces && T.PrimeFaces.ajax && T.PrimeFaces.ajax.Queue && "
          "T.PrimeFaces.ajax.Queue.xhrs) ? T.PrimeFaces.ajax.Queue.xhrs.length : 0; "
          "n += ((T.jQuery && T.jQuery.active) ? T.jQuery.active : 0) + (T.__badrInFlight || 0) + tpf; "
          "} } catch (e2) {} return n; } catch (e) { return 0; }")
    end = time.time() + timeout
    while time.time() < end:
        try:
            active = driver.execute_script(js)
            if not active:
                return True
        except hp.BadrBlocked:
            raise
        except Exception:
            return True
        hp.sleep(0.3)
    return False


# ----------------------------------------------------------------------
# Sauvegarde : attendre la VRAIE fin de la requête serveur (voile + AJAX)
# ----------------------------------------------------------------------
# Après le clic sur SAUVEGARDER, BADR n'affiche son voile BlockUI qu'après un délai
# (requête AJAX POST /badr/views/ded/ded_gestion.xhtml). Un simple
# wait_for_ui_blocker_disappear rendait True au bout de ~3 ms (voile pas encore posé),
# la vérification des erreurs lisait le DOM avant la réponse serveur, et l'onglet
# Documents était cliqué pendant que BADR re-rendait le formulaire → clic perdu.
_AJAX_INFLIGHT_JS = """
try {
  var pf = (window.PrimeFaces && PrimeFaces.ajax && PrimeFaces.ajax.Queue && PrimeFaces.ajax.Queue.xhrs) ? PrimeFaces.ajax.Queue.xhrs.length : 0;
  var n = ((window.jQuery && jQuery.active) ? jQuery.active : 0) + (window.__badrInFlight || 0) + pf;
  try {
    var T = window.top;
    if (T && T !== window) {
      var tpf = (T.PrimeFaces && T.PrimeFaces.ajax && T.PrimeFaces.ajax.Queue && T.PrimeFaces.ajax.Queue.xhrs) ? T.PrimeFaces.ajax.Queue.xhrs.length : 0;
      n += ((T.jQuery && T.jQuery.active) ? T.jQuery.active : 0) + (T.__badrInFlight || 0) + tpf;
    }
  } catch (e2) {}
  return n;
} catch (e) { return 0; }
"""


def _ajax_inflight(driver):
    """Nombre de requêtes AJAX en cours (jQuery.active + file PrimeFaces + XHR suivies
    par __badrInFlight), cadre courant + document racine. 0 si illisible."""
    try:
        n = driver.execute_script(_AJAX_INFLIGHT_JS)
        try:
            return max(0, int(n or 0))
        except (TypeError, ValueError):
            return 0
    except hp.BadrBlocked:
        raise
    except Exception:
        return 0


# Détail des XHR encore en cours (window.__badrOpen, posé par human_pacing._NET_HOOK_JS) :
# {âge, méthode, URL, paramètres JSF (bi), cadre courant ou document racine}. Sert au
# diagnostic « voile BlockUI qui ne part jamais » : nomme LA requête bloquée au lieu du
# simple compteur __badrInFlight.
_PENDING_AJAX_JS = """
try {
  var now = Date.now(), out = [];
  function __badrPend(o, isTop) {
    if (!o) return;
    for (var k in o) {
      if (!Object.prototype.hasOwnProperty.call(o, k)) continue;
      var e = o[k] || {};
      out.push({age: now - (e.t || now), m: String(e.m || 'GET'), u: String(e.u || ''),
                bi: String(e.bi || ''), top: isTop ? 1 : 0});
    }
  }
  try { __badrPend(window.__badrOpen, false); } catch (e1) {}
  try { var T = window.top; if (T && T !== window) __badrPend(T.__badrOpen, true); } catch (e2) {}
  out.sort(function (a, b) { return b.age - a.age; });
  return JSON.stringify(out.slice(0, 8));
} catch (e) { return '[]'; }
"""


def _pending_ajax(driver):
    """Requêtes XHR encore en cours (envoyées, loadend pas encore reçu), cadre courant +
    document racine : [{"age": s, "m": méthode, "u": URL, "bi": params JSF, "top": bool}],
    les plus anciennes d'abord. Liste vide si aucune (ou si illisible)."""
    try:
        raw = driver.execute_script(_PENDING_AJAX_JS)
        data = json.loads(raw) if isinstance(raw, str) and raw else []
    except hp.BadrBlocked:
        raise
    except Exception:
        return []
    res = []
    if isinstance(data, list):
        for e in data:
            if not isinstance(e, dict):
                continue
            try:
                age = float(e.get("age") or 0) / 1000.0
            except (TypeError, ValueError):
                age = 0.0
            res.append({"age": age, "m": str(e.get("m") or "GET"), "u": str(e.get("u") or ""),
                        "bi": str(e.get("bi") or ""), "top": bool(e.get("top"))})
    return res


# Diagnostic « voile BlockUI coincé » : au timeout, lit pour le cadre ET le document racine
# jQuery.active, les dernières erreurs JS (__badrErr) et les dernières réponses XHR
# (__badrRes : méthode, URL, statut, taille, tête/queue de la réponse).
_STUCK_DIAG_JS = """
try {
  var now = Date.now(), out = {frame: {}, top: {}};
  function __badrDiag(w, key) {
    var o = {jq: -1, inf: -1, f5: 0, pf: -1, rs: '', err: [], res: [], x: []};
    try { o.jq = (w && w.jQuery && typeof w.jQuery.active === 'number') ? w.jQuery.active : -1; } catch (e) {}
    try { o.inf = (w && typeof w.__badrInFlight === 'number') ? w.__badrInFlight : -1; } catch (e) {}
    try { o.f5 = (w && w.__badrF5) ? Number(w.__badrF5) || 1 : 0; } catch (e) {}
    try { o.pf = (w && w.PrimeFaces && w.PrimeFaces.ajax && w.PrimeFaces.ajax.Queue && w.PrimeFaces.ajax.Queue.xhrs) ? w.PrimeFaces.ajax.Queue.xhrs.length : -1; } catch (e) {}
    try { o.rs = (w && w.document) ? String(w.document.readyState || '') : ''; } catch (e) {}
    try {
      var er = (w && w.__badrErr) || [];
      for (var i = Math.max(0, er.length - 4); i < er.length; i++) {
        var x = er[i] || {};
        o.err.push({age: Math.round((now - (x.t || now))) / 1000, m: String(x.m || '').slice(0, 400),
                    s: String(x.s || '').slice(0, 140), l: x.l || 0, c: x.c || 0});
      }
    } catch (e) {}
    try {
      var rs = (w && w.__badrRes) || [];
      for (var j = Math.max(0, rs.length - 2); j < rs.length; j++) {
        var r = rs[j] || {};
        o.res.push({age: Math.round((now - (r.t || now))) / 1000, d: r.d || 0, m: String(r.m || 'GET'),
                    u: String(r.u || '').slice(0, 180), s: r.s, n: r.n || 0,
                    bi: String(r.bi || '').slice(0, 120), head: String(r.head || '').slice(0, 420),
                    tail: String(r.tail || '').slice(0, 400)});
      }
    } catch (e) {}
    try {
      var xs = (w && w.__badrXhr) || [];
      for (var k = Math.max(0, xs.length - 20); k < xs.length; k++) {
        var xe = xs[k] || {};
        o.x.push({age: Math.round((now - (xe.t || now)) / 1000), d: xe.d || 0, m: String(xe.m || 'GET'),
                  u: String(xe.u || '').slice(0, 180), s: xe.s, n: xe.n || 0, f5: xe.f5 || 0,
                  bi: String(xe.bi || '').slice(0, 120), top: xe.top ? 1 : 0});
      }
    } catch (e) {}
    out[key] = o;
  }
  __badrDiag(window, 'frame');
  try { var T = window.top; if (T && T !== window) __badrDiag(T, 'top'); } catch (e2) {}
  return JSON.stringify(out);
} catch (e) { return '{}'; }
"""


def _stuck_diag(driver):
    """État « voile coincé » : {frame: {jq, err[], res[]}, top: {...}} — jQuery.active,
    dernières erreurs JS et dernières réponses XHR. {} si illisible."""
    try:
        raw = driver.execute_script(_STUCK_DIAG_JS)
    except hp.BadrBlocked:
        raise
    except Exception:
        return {}
    try:
        data = json.loads(raw) if isinstance(raw, str) and raw else {}
    except Exception:
        return {}
    return data if isinstance(data, dict) else {}


# ----------------------------------------------------------------------
# Voile BlockUI coincé : verdict, journal complet et récupération
# ----------------------------------------------------------------------
def _stuck_blocker_verdict(diag, pending, chal_sid=None):
    """Verdict (code, texte) pour un voile BlockUI encore visible après le timeout.
    code ∈ {'f5', 'xhr', 'inflight', 'veil'}."""
    diag = diag if isinstance(diag, dict) else {}
    parts = [diag.get(k) for k in ("frame", "top")]
    parts = [p for p in parts if isinstance(p, dict)]

    def _max(key, default=-1):
        vals = []
        for p in parts:
            try:
                v = p.get(key)
                if v is not None:
                    vals.append(int(v))
            except (TypeError, ValueError):
                pass
        return max(vals) if vals else default

    if chal_sid is not None or _max("f5", 0) > 0:
        sid = f" (support ID {chal_sid})" if chal_sid else ""
        return ("f5", f"DÉFI JavaScript F5 ASM{sid} — page « Please enable JavaScript… » reçue en "
                      f"réponse AJAX ; seul un rechargement complet de la page règle le voile")
    if pending:
        p = max(pending, key=lambda x: x.get("age", 0))
        return ("xhr", f"requête AJAX envoyée mais JAMAIS terminée ({p.get('m', '?')} "
                       f"{str(p.get('u') or '')[-70:]} — en attente depuis {p.get('age', 0):.0f} s) : "
                       f"le serveur BADR n'a pas répondu, le voile BlockUI attend une réponse qui ne vient pas")
    inf, jq, pf = _max("inf", -1), _max("jq", -1), _max("pf", -1)
    if inf > 0 or jq > 0 or pf > 0:
        return ("inflight", f"compteur AJAX bloqué SANS XHR en vol (__badrInFlight={inf}, "
                            f"jQuery.active={jq}, PrimeFaces.queue={pf}) — une réponse a probablement levé "
                            f"une erreur JS avant de fermer le voile")
    return ("veil", "aucune requête AJAX en vol mais voile toujours affiché — voile BlockUI orphelin "
                    "(réponse JSF absente ou non traitée par PrimeFaces)")


def _log_stuck_blocker(blockers, timeout, pending=None, diag=None, chal_sid=None):
    """Voile BlockUI encore visible après le délai : imprime le verdict et les compteurs AJAX
    (__badrInFlight, __badrF5, jQuery.active, PrimeFaces.queue, readyState) + les dernières XHR,
    puis archive l'état complet dans logs/badr_stuck_blocker_AAAA-MM-JJ_HHMMSS.json quand une
    requête est en cause (XHR en attente, compteur bloqué ou défi F5). Ne lève jamais."""
    pending = list(pending or [])
    diag = diag if isinstance(diag, dict) else {}
    frame = diag.get("frame") if isinstance(diag.get("frame"), dict) else {}
    top = diag.get("top") if isinstance(diag.get("top"), dict) else {}
    verdict_code, verdict_txt = _stuck_blocker_verdict(diag, pending, chal_sid)

    def _val(part, key):
        try:
            v = part.get(key)
        except Exception:
            v = None
        if v is None or v == "":
            return "?"
        if key == "rs":
            return str(v)
        try:
            return str(int(v))
        except (TypeError, ValueError):
            return str(v)

    try:
        print("      🧱 Diagnostic voile coincé :")
        print("         • compteurs AJAX cadre | top : "
              f"__badrInFlight={_val(frame, 'inf')} | {_val(top, 'inf')}  "
              f"__badrF5={_val(frame, 'f5')} | {_val(top, 'f5')}  "
              f"jQuery.active={_val(frame, 'jq')} | {_val(top, 'jq')}  "
              f"PrimeFaces.queue={_val(frame, 'pf')} | {_val(top, 'pf')}  "
              f"readyState={_val(frame, 'rs')} | {_val(top, 'rs')}")
        print(f"         • voile(s) visible(s) : {'; '.join(str(b) for b in (blockers or []))[:160]}")
        _oldest = f" (la plus ancienne depuis {max(p.get('age', 0) for p in pending):.0f} s)" if pending else ""
        print(f"         • XHR en attente : {len(pending)}{_oldest}")
        xs = []
        for key in ("frame", "top"):
            part = diag.get(key)
            if not isinstance(part, dict):
                continue
            for x in (part.get("x") or []):
                if isinstance(x, dict):
                    try:
                        age = float(x.get("age") or 0)
                    except (TypeError, ValueError):
                        age = 0.0
                    xs.append((age, key, x))
        xs.sort(key=lambda t: t[0])
        if xs:
            print(f"         • dernières XHR ({len(xs)}) :")
            for age, key, x in xs[:12]:
                ref = ""
                try:
                    if int(x.get("f5") or 0):
                        ref = " [REFUS F5]"
                except (TypeError, ValueError):
                    ref = ""
                bi = f" | {str(x.get('bi'))[:90]}" if x.get("bi") else ""
                try:
                    _ago_end = max(0.0, age - float(x.get("d") or 0) / 1000.0)
                except (TypeError, ValueError):
                    _ago_end = 0.0
                print(f"            · il y a {age:.0f} s ({'top' if key == 'top' else 'cadre'}) : {x.get('m', '?')} "
                      f"{str(x.get('u') or '')[-90:]} → {x.get('s')} ({x.get('n', 0)} o, {x.get('d', 0)} ms, "
                      f"fin il y a {_ago_end:.1f} s){ref}{bi}")
        else:
            print("         • aucune XHR terminée enregistrée (window.__badrXhr vide)")
        print(f"         🔬 Verdict : {verdict_txt}")
    except Exception:
        pass

    try:
        flagged = bool(pending) or chal_sid is not None
        for part in (frame, top):
            for key in ("inf", "f5"):
                try:
                    if int(part.get(key) or 0) > 0:
                        flagged = True
                except (TypeError, ValueError):
                    pass
        if flagged:
            folder = os.path.join(hp._HERE, hp.CFG.get("log_dir", "logs"))
            os.makedirs(folder, exist_ok=True)
            path = os.path.join(folder, f"badr_stuck_blocker_{datetime.now():%Y-%m-%d_%H%M%S}.json")
            with open(path, "w", encoding="utf-8") as f:
                json.dump({"at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                           "timeout_s": timeout,
                           "blockers": [str(b) for b in (blockers or [])],
                           "verdict": {"code": verdict_code, "text": verdict_txt},
                           "f5_challenge_support_id": chal_sid,
                           "pending_xhr": pending,
                           "diag": diag}, f, indent=1, ensure_ascii=False, default=str)
            print(f"         💾 État complet du blocage: logs/{os.path.basename(path)}")
    except Exception as _dump_err:
        print(f"         ⚠️  Fichier de blocage non écrit: {_dump_err}")


def _blocker_stuck(driver, min_age=10.0, settle=1.5):
    """True si un voile BlockUI est visible ET que la page est réellement coincée :
    soit une XHR est en attente depuis au moins `min_age` secondes (le serveur n'a pas
    répondu), soit plus aucune requête AJAX n'est en vol ET le voile est toujours affiché
    après la fenêtre de stabilisation `settle`.

    Pourquoi `settle` : le BlockUI PrimeFaces se ferme par un fadeOut jQuery (~400 ms)
    APRÈS la réponse (ajaxComplete → this.blocker.fadeOut()). Juste après le loadend,
    __badrInFlight vaut déjà 0 alors que le voile est encore visible le temps de
    l'animation → l'ancien « plus rien en vol = coincé » déclenchait un faux « voile
    orphelin » et un rechargement complet juste après l'upload MN (DUM 9, 30/12).
    False si aucun voile, si une requête vient seulement de partir (réponse encore
    possible) ou si le voile est en train de se fermer (fadeOut en cours)."""
    try:
        if not _visible_blockers(driver):
            return False
    except hp.BadrBlocked:
        raise
    except Exception:
        return False
    try:
        pending = _pending_ajax(driver)
    except hp.BadrBlocked:
        raise
    except Exception:
        pending = []
    if pending:
        # Une XHR est encore ouverte : coincée seulement si elle attend depuis min_age.
        return any(p.get("age", 0) >= min_age for p in pending)
    try:
        if _ajax_inflight(driver) > 0:
            return False
    except hp.BadrBlocked:
        raise
    except Exception:
        return False
    # Aucune requête en vol : attendre `settle` s (fadeOut du BlockUI ~400 ms + un éventuel
    # ajaxSend imminent). S'il n'y a toujours ni voile, ni XHR, ni compteur, c'est un vrai
    # voile orphelin ; toute activité qui repart = pas coincé.
    end = time.time() + max(0.0, float(settle))
    while time.time() < end:
        time.sleep(0.15)
        try:
            if not _visible_blockers(driver):
                return False
        except hp.BadrBlocked:
            raise
        except Exception:
            return False
        try:
            if _pending_ajax(driver):
                return False
        except hp.BadrBlocked:
            raise
        except Exception:
            pass
        try:
            if _ajax_inflight(driver) > 0:
                return False
        except hp.BadrBlocked:
            raise
        except Exception:
            pass
    return True


def recover_from_stuck_blocker(driver, label="voile BlockUI coincé", timeout=45):
    """Voile BlockUI coincé (XHR sans réponse ou compteur AJAX bloqué) : archive l'état
    (logs/badr_stuck_blocker_*.json) puis recharge le document complet (même remède que le
    défi F5 — l'état JS de la page est remis à zéro). Si le rechargement reçoit le rejet F5
    « Request Rejected » (page de refus servie au DOCUMENT, pas dans les réponses AJAX — cas
    du DUM 16 du 29/12) : même remède que la Phase 1 → effacement des cookies du profil
    (cookie de session ASM collant), page de connexion et reconnexion. Si le rejet persiste,
    hp.report_block lève BadrF5Rejected dans f5_recovery_scope (retour accueil + nouvelle
    tentative, _run_with_f5_retry) ou bloque le run hors scope.
    Retourne True si l'accueil BADR (menu) est de nouveau affiché."""
    # 0) Archiver l'état AVANT le rechargement : le document (et son anneau __badrXhr) va
    #    être remplacé — sans ce dump les dernières requêtes seraient perdues.
    try:
        _pend0 = _pending_ajax(driver)
    except hp.BadrBlocked:
        raise
    except Exception:
        _pend0 = []
    try:
        _diag0 = _stuck_diag(driver)
    except hp.BadrBlocked:
        raise
    except Exception:
        _diag0 = {}
    try:
        _blk0 = list(_visible_blockers(driver))
    except hp.BadrBlocked:
        raise
    except Exception:
        _blk0 = []
    try:
        _log_stuck_blocker(_blk0, timeout, _pend0, _diag0, None)
    except hp.BadrBlocked:
        raise
    except Exception:
        pass
    try:
        _vcode, _vtext = _stuck_blocker_verdict(_diag0, _pend0)
    except Exception:
        _vcode, _vtext = "?", ""
    hp.notify_alert("VOILE BLOCKUI COINCÉ — rechargement complet",
                    f"{label} — verdict: {_vcode} — {str(_vtext)[:220]}",
                    "état complet dans logs/badr_stuck_blocker_*.json")

    print(f"      ♻️  {label} — rechargement complet de la page (état JS remis à zéro)...")
    ok = False
    try:
        ok = solve_f5_challenge_by_reload(driver, timeout=timeout, f5=False)
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"      ⚠️  Rechargement: {e}")
        ok = False

    # 1) Le rechargement a reçu le rejet F5 « Request Rejected » (niveau document) : cas du
    #    DUM 16 du 29/12 — le rejet n'était pas dans les réponses AJAX (XHR jamais répondue)
    #    mais la requête de rechargement, elle, est refusée.
    if not ok:
        try:
            rej, sid, title = _f5_rejected_page(driver)
        except Exception:
            rej, sid, title = (False, '', '')
        if rej:
            print(f"      🧱 Rejet F5 « {title or 'Request Rejected'} » reçu AU RECHARGEMENT "
                  f"(support ID {sid or '?'}) :")
            print("         → F5 a refusé la requête DOCUMENT (le rechargement) ; le cookie de")
            print("           session ASM (TSPD/TS) du profil est marqué — même remède que la Phase 1 :")
            print("           effacement des cookies du profil, page de connexion, reconnexion.")
            hp.notify_alert("REJET F5 « Request Rejected » AU RECHARGEMENT (voile coincé)",
                            f"support ID {sid or '?'} — {label}",
                            "cookie ASM marqué → effacement des cookies du profil + reconnexion")
            # Les dernières XHR de l'ancienne page sont déjà dans logs/badr_stuck_blocker_*.json.
            recovered = False
            try:
                with hp.tolerate_f5_rejection():
                    recovered = _recover_from_sticky_f5_rejection(driver)
            except hp.BadrBlocked:
                raise
            except Exception as e:
                print(f"      ⚠️  Nettoyage cookies / page de connexion: {e}")
                recovered = False
            if recovered:
                print("      🔐 Reconnexion après nettoyage des cookies (rejet F5 collant)…")
                logged = False
                try:
                    with hp.tolerate_f5_rejection():
                        logged = navigate_and_login(driver)
                except hp.BadrBlocked:
                    raise
                except Exception as e:
                    print(f"      ⚠️  Reconnexion: {e}")
                    logged = False
                try:
                    state, _u = _badr_page_state(driver)
                except Exception:
                    state = 'unknown'
                if state == 'home':
                    print(f"      ✓ Accueil BADR retrouvé après rejet F5 nettoyé ({label})")
                    hp.notify_alert("RÉCUPÉRATION OK — accueil retrouvé après rejet F5",
                                    f"{label} — cookies effacés, reconnexion, accueil BADR affiché")
                    return True
                print("      ⚠️  Accueil non revenu après reconnexion")
            # Toujours rejeté : remonter comme en Phase 1 — BadrF5Rejected dans
            # f5_recovery_scope (retour accueil + nouvelle tentative) ; hors scope → blocage.
            hp.report_block("Page de refus du serveur: " + (title or "request rejected"))
            return False

    if not ok:
        try:
            state, _url = _badr_page_state(driver)
        except Exception:
            state = 'unknown'
        if state == 'login':
            print("      🔐 Page de connexion après rechargement — reconnexion…")
            ensure_badr_session(driver)
        try:
            state, _url = _badr_page_state(driver)
        except Exception:
            state = 'unknown'
        ok = (state == 'home')
    if ok:
        print(f"      ✓ Page rechargée — accueil BADR de nouveau opérationnel ({label})")
    else:
        print(f"      ❌ Rechargement insuffisant ({label}) — accueil BADR non revenu")
    return ok


# ----------------------------------------------------------------------
# Défi JavaScript F5 ASM ("Please enable JavaScript to view the page
# content. … Your support ID is: NNN") servi en réponse à un POST AJAX
# quand le cookie TSPD_101 n'est plus accepté pour la requête AJAX :
# PrimeFaces ne traite pas la réponse → voile BlockUI coincé. Le défi ne
# se résout QUE si le script /TSPD/…?type=10 s'exécute dans un vrai
# document → recharger la page (refresh), puis reprendre au checkpoint.
# ----------------------------------------------------------------------
_F5_CHAL = {'seen': False, 'sid': None, 'announced': False}


def reset_f5_challenge():
    """Remet à zéro le drapeau « défi F5 vu » (avant chaque tentative)."""
    _F5_CHAL['seen'] = False
    _F5_CHAL['sid'] = None
    _F5_CHAL['announced'] = False


def _f5_abort_lot(lot_label=None):
    """Défi JS F5 ASM détecté pendant un lot (réponse AJAX = page « Please enable JavaScript… »
    → voile BlockUI coincé, jQuery.active bloqué) : retenter le MÊME lot sur cette page ne peut
    pas aboutir (même voile, même DOM). Annonce l'abandon (une seule fois par défi) et retourne
    True : l'appelant sort immédiatement du lot, la page est rechargée (script TSPD) et l'ED
    repris au checkpoint. Retourne False si aucun défi n'a été vu."""
    if not f5_challenge_seen():
        return False
    if not _F5_CHAL.get('announced'):
        _F5_CHAL['announced'] = True
        where = f" du lot {lot_label}" if lot_label is not None else ''
        print(f"      🧩 Défi F5 ASM détecté (support ID {f5_challenge_support_id() or '?'}) — "
              f"abandon immédiat{where} sans nouvelle tentative (voile BlockUI coincé) : "
              f"rechargement puis reprise au checkpoint")
        hp.notify_alert("DÉFI F5 ASM — lot abandonné, reprise au checkpoint",
                        f"support ID {f5_challenge_support_id() or '?'}{where} — voile BlockUI coincé",
                        "rechargement complet puis reprise depuis le dernier checkpoint (pas de 2e ED)")
    return True


def f5_challenge_seen():
    """True si la page-défi F5 ASM a été vue depuis le dernier reset."""
    return bool(_F5_CHAL.get('seen'))


def f5_challenge_support_id():
    """Support ID F5 du défi vu (str), ou None."""
    return _F5_CHAL.get('sid')


def _challenge_from_text(text):
    """Support ID (str, éventuellement '') si `text` est la page-défi JS F5 ASM
    ('Please enable JavaScript… Your support ID is: …'), sinon None."""
    if not text:
        return None
    t = str(text)
    tl = t.lower()
    if "please enable javascript" not in tl and "support id is:" not in tl:
        return None
    m = re.search(r"support id is:\s*(\d+)", t, re.I)
    return m.group(1) if m else ""


def _challenge_from_diag(diag):
    """Cherche une page-défi F5 ASM dans les dernières réponses XHR du diagnostic
    « voile coincé » ({frame: {res: []}, top: {res: []}}). Retourne le support ID
    (str, éventuellement '') ou None si aucune réponse n'est le défi."""
    if not isinstance(diag, dict):
        return None
    for key in ("frame", "top"):
        part = diag.get(key)
        if not isinstance(part, dict):
            continue
        for r in (part.get("res") or []):
            if not isinstance(r, dict):
                continue
            sid = _challenge_from_text(f"{r.get('head') or ''}\n{r.get('tail') or ''}")
            if sid is not None:
                return sid
    return None


def _f5_challenge_probe(driver):
    """Sonde IMMÉDIATE du défi JS F5 ASM (sans attendre le timeout du voile BlockUI) :
    si l'une des deux dernières réponses XHR est la page « Please enable JavaScript… »,
    pose _F5_CHAL (seen/sid) et retourne True ; sinon False."""
    if f5_challenge_seen():
        return True
    try:
        diag = _stuck_diag(driver)
    except hp.BadrBlocked:
        raise
    except Exception:
        return False
    sid = _challenge_from_diag(diag)
    if sid is None:
        return False
    _F5_CHAL['seen'] = True
    _F5_CHAL['sid'] = sid
    print(f"      🧩 DÉFI JavaScript F5 ASM en réponse AJAX — page « Please enable JavaScript… » "
          f"(support ID {sid or '?'})")
    print("         → résolu uniquement par un rechargement complet de la page (script TSPD)")
    hp.notify_alert("DÉFI F5 ASM « Please enable JavaScript… » (réponse AJAX)",
                    f"support ID {sid or '?'} — voile BlockUI coincé (Phase 1/2)",
                    "défi à résoudre par rechargement complet de la page (script TSPD)")
    return True


def solve_f5_challenge_by_reload(driver, timeout=45, f5=True):
    """Résout le défi JS F5 ASM (f5=True) — ou un voile BlockUI coincé (f5=False) — en
    rechargeant la page d'accueil (document complet) : le script /TSPD/…?type=10 s'exécute,
    pose le cookie et réaffiche l'application. Retourne True dès que le menu
    (h3.ui-panelmenu-header) est revenu."""
    if f5:
        print("      🔄 Rechargement complet de la page pour exécuter le script du défi F5 (TSPD)...")
    else:
        print("      🔄 Rechargement complet de la page (voile BlockUI coincé — état JS remis à zéro)...")
    try:
        _accept_open_alerts(driver)
    except Exception:
        pass
    try:
        driver.switch_to.default_content()
    except Exception:
        pass
    try:
        driver.refresh()
    except Exception as e:
        print(f"      ⚠️  Refresh: {e}")
        try:
            driver.get(driver.current_url)
        except Exception as e2:
            print(f"      ❌ Rechargement impossible: {e2}")
            return False
    start = time.time()
    while time.time() - start < timeout:
        hp.sleep(1.5)
        try:
            if driver.find_elements(By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]"):
                reset_f5_challenge()
                _reload_s = time.time() - start
                if f5:
                    print(f"      ✓ Défi F5 résolu — page d'accueil rechargée ({_reload_s:.0f} s)")
                    hp.notify_alert("DÉFI F5 RÉSOLU — rechargement complet OK",
                                    f"page d'accueil rechargée en {_reload_s:.0f} s (script TSPD exécuté)")
                else:
                    print(f"      ✓ Page rechargée — accueil revenu ({_reload_s:.0f} s)")
                    hp.notify_alert("RECHARGEMENT OK — accueil revenu",
                                    f"page rechargée en {_reload_s:.0f} s (voile BlockUI coincé / reprise)")
                return True
        except hp.BadrBlocked:
            raise
        except Exception:
            pass
        if time.time() - start > 4:
            # Rejet F5 « Request Rejected » servi au DOCUMENT (la requête de rechargement
            # elle-même) : cas du DUM 16 du 29/12 — le rejet n'apparaissait pas dans les
            # réponses AJAX (XHR sans réponse), seulement quand la page était rechargée.
            try:
                _rej, _rsid, _rtitle = _f5_rejected_page(driver)
            except Exception:
                _rej, _rsid, _rtitle = (False, '', '')
            if _rej:
                print(f"      🧱 Rejet F5 « {_rtitle or 'Request Rejected'} » reçu EN RÉPONSE AU "
                      f"RECHARGEMENT (support ID {_rsid or '?'}) —")
                print("         le rejet est servi au niveau DOCUMENT (pas dans les réponses XHR) :")
                print("         F5 a marqué le cookie de session ASM du profil pour cette requête.")
                hp.notify_alert("REJET F5 « Request Rejected » AU RECHARGEMENT",
                                f"support ID {_rsid or '?'} — rejet servi au DOCUMENT (pas dans les réponses XHR)",
                                "le rechargement a reçu la page de refus F5 → nettoyage cookies / reconnexion")
                try:
                    _ev = hp._f5_evidence(driver)
                    if _ev:
                        print(f"         📎 Preuves XHR:{_ev}")
                except Exception:
                    pass
                return False
            try:
                state, _url = _badr_page_state(driver)
            except Exception:
                state = 'unknown'
            if state == 'login':
                if f5:
                    print("      ❌ Page de connexion après rechargement — session expirée, défi non résolu")
                else:
                    print("      ❌ Page de connexion après rechargement — session expirée")
                hp.notify_alert("RECHARGEMENT — page de connexion (session expirée)",
                                f"après rechargement (f5={f5}) — le menu n'est pas revenu, page de connexion")
                return False
    if f5:
        print(f"      ❌ Défi F5 non résolu après {timeout} s (le menu n'est pas revenu)")
        hp.notify_alert("DÉFI F5 NON RÉSOLU — rechargement insuffisant",
                        f"le menu d'accueil n'est pas revenu après {timeout} s")
    else:
        print(f"      ❌ Page rechargée mais le menu d'accueil n'est pas revenu après {timeout} s")
        hp.notify_alert("RECHARGEMENT INSUFFISANT — accueil non revenu",
                        f"le menu d'accueil n'est pas revenu après {timeout} s")
    return False


def _wait_save_ajax_complete(driver, timeout=25.0, start_timeout=3.0):
    """Après le clic sur SAUVEGARDER : attend que la requête de sauvegarde parte ET se termine.

    Phase 1 (≤ start_timeout) : attend un signe d'activité (voile BlockUI visible ou requête
    AJAX en cours). Sans signe, le clic a probablement été perdu → retourne (False, False).
    Phase 2 : attend 0,6 s continus sans voile ET sans requête AJAX en cours.
    Retourne (done, saw_busy). Lève hp.BadrBlocked si BADR bloque."""
    start = time.time()
    deadline = start + timeout
    saw_busy = False
    busy_deadline = start + start_timeout
    while True:
        try:
            busy = bool(_visible_blockers(driver)) or _ajax_inflight(driver) > 0
        except hp.BadrBlocked:
            raise
        except Exception:
            busy = False
        now = time.time()
        if busy:
            saw_busy = True
            break
        if now >= busy_deadline:
            break
        hp.sleep(0.2)
    if not saw_busy:
        return False, False
    quiet_since = None
    last_chal_probe = 0.0
    while True:
        try:
            busy = bool(_visible_blockers(driver)) or _ajax_inflight(driver) > 0
        except hp.BadrBlocked:
            raise
        except Exception:
            busy = False
        if busy and time.time() - last_chal_probe >= 1.0:
            last_chal_probe = time.time()
            try:
                if _f5_challenge_probe(driver):
                    # Défi F5 ASM en réponse au SAUVEGARDER : le voile reste coincé, la
                    # sauvegarde n'aboutira pas → sortie immédiate (l'appelant voit le drapeau).
                    return False, True
            except hp.BadrBlocked:
                raise
            except Exception:
                pass
        now = time.time()
        if busy:
            quiet_since = None
        elif quiet_since is None:
            quiet_since = now
        elif now - quiet_since >= 0.6:
            return True, True
        if now >= deadline:
            return False, True
        hp.sleep(0.2)


# ----------------------------------------------------------------------
# Onglets de la déclaration : clic vérifié (panneau réellement affiché)
# ----------------------------------------------------------------------
# BADR change d'onglet côté serveur (remoteCommand) : un clic sur a[href="#mainTab:tabN"]
# peut être perdu (formulaire re-rendu par une sauvegarde, voile, confirm()) et le script
# continuait pourtant sur l'onglet précédent. On vérifie donc que le panneau
# mainTab:<tabN> est réellement affiché après le clic, sinon on retente.
_TAB_PANEL_JS = """
var el = document.getElementById(arguments[0]);
if (!el) return false;
try {
  var cs = window.getComputedStyle(el);
  if (!cs || cs.display === 'none' || cs.visibility === 'hidden') return false;
  var r = el.getBoundingClientRect();
  return r.width > 2 && r.height > 2;
} catch (e) { return false; }
"""

_TAB_ACTIVE_JS = """
try {
  var li = document.querySelector('ul.ui-tabs-nav li.ui-tabs-active, ul.ui-tabs-nav li.ui-state-active, ul.ui-tabs-nav li.ui-tabs-selected');
  if (!li) return '';
  return ((li.innerText || li.textContent || '').replace(/\\s+/g, ' ').trim()).substring(0, 60);
} catch (e) { return ''; }
"""


def _tab_panel_visible(driver, tab_id):
    """Vrai si le panneau `mainTab:<tab_id>` est réellement affiché (l'onglet est activé)."""
    try:
        return bool(driver.execute_script(_TAB_PANEL_JS, f"mainTab:{tab_id}"))
    except hp.BadrBlocked:
        raise
    except Exception:
        return False


def _handle_tab_confirm_dialog(driver):
    """Accepte le confirm() de BADR (« Les modifications apportées … Voulez-vous continuer ? »)
    qui peut surgir pendant un changement d'onglet (remoteCommand de section).
    Retourne True si un dialogue était ouvert et a été accepté."""
    try:
        alert = driver.switch_to.alert
    except Exception:
        return False
    try:
        text = (alert.text or "").strip()
    except Exception:
        text = ""
    try:
        alert.accept()
    except Exception:
        return False
    print(f"         ℹ️  Dialogue BADR accepté pendant le changement d'onglet: {text[:120] or '(sans texte)'}")
    return True


def _tab_diag(driver):
    """Résumé court pour les logs : onglet actif, voiles visibles, requêtes AJAX en cours."""
    parts = []
    try:
        actif = driver.execute_script(_TAB_ACTIVE_JS)
        if actif:
            parts.append(f"onglet actif='{actif}'")
    except hp.BadrBlocked:
        raise
    except Exception:
        pass
    try:
        parts.append("voiles=" + ",".join(_visible_blockers(driver)))
    except hp.BadrBlocked:
        raise
    except Exception:
        pass
    try:
        parts.append(f"ajax={_ajax_inflight(driver)}")
    except hp.BadrBlocked:
        raise
    except Exception:
        pass
    return ", ".join(parts) if parts else "diagnostic indisponible"


def _safe_check_page(driver):
    """hp.check_page sans laisser remonter autre chose que hp.BadrBlocked."""
    try:
        hp.check_page(driver)
    except hp.BadrBlocked:
        raise
    except Exception:
        pass


def switch_to_declaration_tab(driver, tab_id, label, max_attempts=3, activate_timeout=7.0):
    """Active l'onglet `mainTab:<tab_id>` de la déclaration et VÉRIFIE que son panneau est
    réellement affiché (BADR change d'onglet côté serveur : le clic peut être perdu).

    Pour chaque tentative : attend la fin du voile + des requêtes AJAX, relocalise l'onglet,
    le fait défiler au centre, clique (dernier essai : clic JavaScript sur l'élément
    relocalisé), accepte un éventuel confirm() BADR, puis attend l'affichage du panneau.
    En cas d'échec : diagnostic + nouvel essai. Retourne True/False."""
    sel = f"a[href='#mainTab:{tab_id}']"
    for attempt in range(1, max_attempts + 1):
        _handle_tab_confirm_dialog(driver)
        if _tab_panel_visible(driver, tab_id):
            print(f"      ✓ Onglet '{label}' déjà actif")
            return True
        try:
            wait_for_ui_blocker_disappear(driver, timeout=8)
            _wait_ajax_idle(driver, timeout=6)
        except hp.BadrBlocked:
            raise
        except Exception:
            pass
        if _handle_tab_confirm_dialog(driver):
            hp.sleep(0.3)
        if _tab_panel_visible(driver, tab_id):
            print(f"      ✓ Onglet '{label}' déjà actif")
            return True
        try:
            el = WebDriverWait(driver, 8).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, sel))
            )
        except hp.BadrBlocked:
            raise
        except Exception as e:
            print(f"      ⚠️  Onglet '{label}' introuvable (tentative {attempt}/{max_attempts}): {str(e)[:100]} — {_tab_diag(driver)}")
            hp.sleep(1.2)
            continue
        clicked = False
        try:
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
            hp.sleep(0.4)
            wait_for_ui_blocker_disappear(driver, timeout=5)
            _wait_ajax_idle(driver, timeout=4)
            el.click()
            clicked = True
            print(f"      ✓ Onglet '{label}' cliqué (tentative {attempt}/{max_attempts})")
        except hp.BadrBlocked:
            raise
        except Exception as click_err:
            print(f"      ⚠️  Clic sur l'onglet '{label}' refusé (tentative {attempt}/{max_attempts}): {str(click_err)[:120]}")
            if attempt >= max_attempts:
                try:
                    el2 = driver.find_element(By.CSS_SELECTOR, sel)
                    driver.execute_script("arguments[0].click();", el2)
                    clicked = True
                    print(f"      ✓ Onglet '{label}' cliqué (via JavaScript)")
                except hp.BadrBlocked:
                    raise
                except Exception as js_err:
                    print(f"      ⚠️  Clic JavaScript sur l'onglet '{label}' échoué: {str(js_err)[:120]}")
        if clicked:
            _safe_check_page(driver)
        end = time.time() + activate_timeout
        activated = False
        while time.time() < end:
            if _tab_panel_visible(driver, tab_id):
                activated = True
                break
            _handle_tab_confirm_dialog(driver)
            hp.sleep(0.25)
        if not activated and _tab_panel_visible(driver, tab_id):
            activated = True
        if activated:
            _wait_ajax_idle(driver, timeout=6)
            hp.sleep(0.4)
            print(f"      ✓ Onglet '{label}' activé (panneau affiché)")
            return True
        print(f"      ⚠️  Onglet '{label}' toujours pas activé (tentative {attempt}/{max_attempts}) — {_tab_diag(driver)}")
        _safe_check_page(driver)
        hp.sleep(1.1)
    print(f"      ❌ Onglet '{label}' NON activé après {max_attempts} tentatives — {_tab_diag(driver)}")
    return False


def _ensure_annex_fields_committed(driver, wait):
    """Avant l'envoi du fichier: sort du champ en cours (blur → AJAX de la référence), vérifie
    que la date est bien remplie (sinon la re-sélectionne), puis attend la fin des requêtes."""
    try:
        driver.execute_script("if (document.activeElement) { document.activeElement.blur(); }")
    except Exception:
        pass
    _wait_ajax_idle(driver, timeout=15)
    try:
        date_value = driver.find_element(By.ID, "mainTab:form7:dateannexe_input").get_attribute("value")
        if not (date_value or '').strip():
            print("         ⚠️  Date vide avant l'envoi — nouvelle sélection de la date du jour")
            wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "button.ui-datepicker-trigger"))).click()
            hp.sleep(1)
            wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "td.ui-datepicker-today a"))).click()
            hp.sleep(0.5)
            _wait_ajax_idle(driver, timeout=15)
    except Exception:
        pass
    wait_for_ui_blocker_disappear(driver, timeout=10)
    hp.sleep(1)


def upload_annex_file(driver, wait, absolute_path, filename, label, debug_dir=None, max_attempts=3):
    """
    Onglet Documents: envoie un fichier dans le composant d'upload (mainTab:form7:comp2) et
    vérifie qu'il apparaît dans 'Liste des fichiers chargés'. À chaque tentative, affiche ce que
    BADR a répondu à l'envoi et les messages d'erreur visibles; si le fichier reste en attente
    dans le composant (envoi non automatique), clique le bouton d'envoi. En cas d'échec final,
    enregistre une capture + le HTML de l'onglet dans debug_dir.

    Returns:
        bool: True si le fichier est confirmé dans la liste
    """
    for attempt in range(1, max_attempts + 1):
        if attempt > 1:
            print(f"         🔄 Re-upload {label} (tentative {attempt}/{max_attempts})...")
            hp.backoff_pause(attempt - 1, f"envoi {label}")
            wait_for_ui_blocker_disappear(driver, timeout=8)
            # Envoi précédent encore en cours (XHR envoyée, sans réponse — DUM 16 du 29/12 :
            # 111 s) : ne JAMAIS renvoyer le fichier par-dessus (2e envoi pendant que le 1er
            # est côté serveur → voile BlockUI coincé). On attend la fin de l'envoi précédent
            # puis on revérifie la liste : s'il a fini par aboutir, pas de 2e envoi.
            try:
                _pend = [p for p in _pending_ajax(driver) if p.get("age", 0) >= 3]
            except hp.BadrBlocked:
                raise
            except Exception:
                _pend = []
            if _pend:
                _p0 = _pend[0]
                print(f"         ⏳ Envoi précédent encore en cours depuis {_p0['age']:.0f} s "
                      f"({_p0['m']} {_p0['u'][-70:]}) — attente de sa fin (45 s max) avant tout nouvel envoi…")
                _wait_ajax_idle(driver, timeout=45)
                try:
                    _still = [p for p in _pending_ajax(driver) if p.get("age", 0) >= 3]
                except hp.BadrBlocked:
                    raise
                except Exception:
                    _still = []
                if _still:
                    print("         ❌ Envoi précédent TOUJOURS en cours après 45 s — pas de 2e envoi "
                          "(le serveur BADR n'a pas répondu)")
                    return False
                try:
                    _ok_now, _ = verify_uploaded_files(driver, [filename], timeout=4)
                except Exception:
                    _ok_now = False
                if _ok_now:
                    print(f"         ✅ {label} confirmé dans la liste après la fin de l'envoi précédent: {filename}")
                    return True

        # Type / référence / date doivent être enregistrés par BADR AVANT l'envoi du fichier
        _ensure_annex_fields_committed(driver, wait)

        try:
            driver.execute_script(_UPLOAD_XHR_HOOK_JS)
        except Exception:
            pass

        file_input = wait.until(EC.presence_of_element_located((By.ID, "mainTab:form7:comp2_input")))
        # Vider l'input avant chaque envoi: re-choisir le MÊME fichier ne déclenche pas
        # l'événement 'change' → sans cela les tentatives 2 et 3 n'envoyaient rien.
        try:
            driver.execute_script("arguments[0].value = '';", file_input)
        except Exception:
            pass
        file_input.send_keys(absolute_path)
        try:
            size_kb = os.path.getsize(absolute_path) / 1024
            size_txt = f" ({size_kb:.0f} Ko)"
        except OSError:
            size_txt = ""
        print(f"         ✓ Fichier {label} envoyé (tentative {attempt}): {filename}{size_txt}")

        print("         ⏳ Attente fin d'upload...")
        # 30 s (au lieu de 12 s) : BADR a mis 16 s à répondre à l'envoi du LTA (DUM 16, 29/12,
        # réponse 16009 ms / 12681 o) — l'ancien timeout de 12 s faisait envoyer un 2e envoi
        # en double pendant que le 1er était encore traité → voile BlockUI coincé.
        if wait_for_ui_blocker_disappear(driver, timeout=30):
            print("         ✓ Upload terminé (blocker disparu)")
        else:
            print("         ⚠️  Timeout blocker upload")
        hp.sleep(2)

        # Fichier resté en attente dans le composant (envoi non automatique) → bouton d'envoi
        try:
            for btn in driver.find_elements(By.CSS_SELECTOR, "[id='mainTab:form7:comp2'] button.ui-fileupload-upload, "
                                                             "[id='mainTab:form7:comp2'] .ui-fileupload-upload"):
                if btn.is_displayed() and btn.is_enabled() and 'ui-state-disabled' not in (btn.get_attribute('class') or ''):
                    btn.click()
                    print("         ✓ Bouton d'envoi du composant cliqué (fichier en attente)")
                    wait_for_ui_blocker_disappear(driver, timeout=30)
                    hp.sleep(2)
                    break
        except Exception:
            pass

        print("         🔍 Vérification présence dans 'Liste des fichiers chargés'...")
        ok, _missing = verify_uploaded_files(driver, [filename], timeout=12)
        if ok:
            print(f"         ✅ {label} confirmé dans la liste: {filename}")
            return True

        print(f"         ⚠️  Fichier {label} absent de la liste (tentative {attempt})")
        # Diagnostic: réponse(s) de BADR à l'envoi + messages visibles
        try:
            xhr_log = driver.execute_script("return window.__badrXhrLog || [];") or []
            file_posts = [x for x in xhr_log if x.get('file')]
            if not xhr_log:
                print("         🔎 Aucune requête envoyée au serveur après la sélection du fichier")
            for x in (file_posts or xhr_log)[-3:]:
                kind = "ENVOI FICHIER" if x.get('file') else "requête"
                print(f"         🔎 {kind} → HTTP {x.get('status')} {x.get('url', '')[-80:]}")
                print(f"            Réponse BADR: {_summarize_xhr_response(x.get('text'))}")
            for msg in (driver.execute_script(_UPLOAD_MESSAGES_JS) or [])[:6]:
                print(f"         🔎 Message affiché: {msg[:300]}")
        except Exception as diag_err:
            print(f"         🔎 Diagnostic indisponible: {diag_err}")

    if _blocker_stuck(driver):
        print(f"         ⚠️  Voile BlockUI coincé après l'upload {label} (XHR sans réponse) — rechargement de la page")
        try:
            recover_from_stuck_blocker(driver, label=f"upload {label} bloqué")
        except hp.BadrBlocked:
            raise
        except Exception as _rec_err:
            print(f"         ⚠️  Récupération après voile coincé: {_rec_err}")
    if debug_dir:
        try:
            stamp = time.strftime("%Y%m%d_%H%M%S")
            base = os.path.join(debug_dir, f"upload_debug_{label}_{stamp}")
            driver.save_screenshot(base + ".png")
            html = driver.execute_script(
                "var f = document.getElementById('mainTab:form7'); return f ? f.outerHTML : document.body.outerHTML;")
            xhr_log = driver.execute_script("return window.__badrXhrLog || [];") or []
            with open(base + ".html", "w", encoding="utf-8") as f:
                f.write(html or "")
                f.write("\n<!-- XHR LOG -->\n<pre>")
                for x in xhr_log:
                    f.write(f"\n{x.get('method')} {x.get('url')} -> {x.get('status')} file={x.get('file')}\n")
                    f.write((x.get('text') or '').replace('<', '&lt;'))
                f.write("</pre>")
            print(f"         📸 Diagnostic enregistré: {base}.png / .html")
        except Exception as dump_err:
            print(f"         ⚠️  Diagnostic non enregistré: {dump_err}")
    print(f"         ❌ Fichier {label} non confirmé après {max_attempts} tentatives — ARRÊT")
    return False


def verify_uploaded_files(driver, expected_filenames, timeout=15):
    """
    Vérifie que les fichiers uploadés apparaissent bien dans la table 'Liste des fichiers chargés'.
    
    Args:
        driver: WebDriver Selenium
        expected_filenames: list of filename strings to look for (e.g. ["mn6.pdf", "2eme LTA - 112-03185464.pdf"])
                            Matching is case-insensitive and checks if the listed cell CONTAINS the name.
        timeout: maximum seconds to wait for files to appear

    Returns:
        tuple: (bool success, list missing_files)
            success is True only if ALL expected filenames were found.
    """
    try:
        import time as _time
        start = _time.time()
        
        while _time.time() - start < timeout:
            try:
                # Read rows from the uploaded files table
                tbody = driver.find_element(By.ID, "mainTab:form7:listFichiersAnnexeDT_data")
                rows = tbody.find_elements(By.TAG_NAME, "tr")
                
                # If the table shows "empty message" row, no files yet
                if len(rows) == 1:
                    empty_cells = rows[0].find_elements(By.TAG_NAME, "td")
                    if empty_cells and empty_cells[0].get_attribute("colspan"):
                        # Still empty - wait and retry
                        hp.sleep(1)
                        continue
                
                # Collect filenames visible in column 2 (index 1)
                found_names = []
                for row in rows:
                    cells = row.find_elements(By.TAG_NAME, "td")
                    if len(cells) >= 2:
                        cell_text = cells[1].text.strip().lower()
                        if cell_text:
                            found_names.append(cell_text)
                
                # Check each expected file
                missing = []
                for expected in expected_filenames:
                    expected_lower = expected.lower()
                    if not any(expected_lower in found for found in found_names):
                        missing.append(expected)
                
                if not missing:
                    return True, []
                
                hp.sleep(1)
                
            except Exception as row_err:
                hp.sleep(1)
        
        # Final check after timeout
        try:
            tbody = driver.find_element(By.ID, "mainTab:form7:listFichiersAnnexeDT_data")
            rows = tbody.find_elements(By.TAG_NAME, "tr")
            found_names = []
            for row in rows:
                cells = row.find_elements(By.TAG_NAME, "td")
                if len(cells) >= 2:
                    cell_text = cells[1].text.strip().lower()
                    if cell_text:
                        found_names.append(cell_text)
            missing = [e for e in expected_filenames if not any(e.lower() in f for f in found_names)]
            return len(missing) == 0, missing
        except:
            return False, expected_filenames
            
    except Exception as e:
        print(f"      ⚠️  Erreur vérification fichiers uploadés: {e}")
        return False, expected_filenames


def save_dum_error_log(lta_folder_path, lta_name, dum_number, sheet_name, error_exception, error_step, dum_data=None):
    """
    Crée un fichier log détaillé pour un DUM qui a échoué.
    
    Args:
        lta_folder_path: Chemin du dossier LTA
        lta_name: Nom du LTA (ex: "7eme LTA")
        dum_number: Numéro du DUM (1, 2, 3, etc.)
        sheet_name: Nom du sheet (ex: "Sheet 1")
        error_exception: L'exception capturée
        error_step: Description de l'étape où l'erreur s'est produite
        dum_data: Données du DUM (optionnel)
    """
    try:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        error_filename = f"error-dum-processing-{lta_name.replace(' ', '_')}-DUM{dum_number}-{timestamp}.txt"
        error_path = os.path.join(lta_folder_path, error_filename)
        
        with open(error_path, 'w', encoding='utf-8') as f:
            f.write("="*70 + "\n")
            f.write("ERREUR - TRAITEMENT DUM PHASE 2\n")
            f.write("="*70 + "\n\n")
            
            f.write(f"LTA: {lta_name}\n")
            f.write(f"DUM: {dum_number}\n")
            f.write(f"Sheet: {sheet_name}\n")
            f.write(f"Date/Heure: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
            f.write(f"Étape échouée: {error_step}\n\n")
            
            f.write("DÉTAILS ERREUR:\n")
            f.write("-"*70 + "\n")
            f.write(f"Type: {type(error_exception).__name__}\n")
            f.write(f"Message: {str(error_exception)}\n\n")
            
            if dum_data:
                f.write("DONNÉES DUM:\n")
                f.write("-"*70 + "\n")
                f.write(f"Total Value: {dum_data.get('total_value', 'N/A')}\n")
                f.write(f"Gross Weight: {dum_data.get('total_gross_weight', 'N/A')}\n")
                f.write(f"Positions: {dum_data.get('total_positions', 'N/A')}\n")
                f.write(f"Freight: {dum_data.get('total_freight', 'N/A')}\n")
                f.write(f"Insurance: {dum_data.get('insurance', 'N/A')}\n")
                f.write(f"Cartons: {dum_data.get('cartons', 'N/A')}\n\n")
            
            f.write("ACTION PRISE:\n")
            f.write("-"*70 + "\n")
            f.write("✓ Retour à l'accueil effectué\n")
            f.write("✓ Marqueur \"error\" ajouté à generated_excel\n")
            f.write("⏭️  Traitement continue avec DUM suivant\n\n")
            
            f.write("RECOMMANDATION:\n")
            f.write("-"*70 + "\n")
            f.write("Vérifier manuellement ce DUM et créer la déclaration si nécessaire.\n\n")
            
            f.write("="*70 + "\n")
        
        print(f"      📝 Log d'erreur créé: {error_filename}")
        
    except Exception as e:
        print(f"      ⚠️  Impossible de créer le log d'erreur: {e}")

def _read_dum_excel_status(excel_path, dum_number):
    """
    Read the current status of a DUM cell from generated_excel (Summary sheet, column C).

    Returns:
        "done"      — a valid series is already written (non-error, non-empty)
        "error"     — marked as Selenium/tech error (retryable at LTA level)
        "error_biz" — marked as business logic error (not retryable)
        None        — cell is empty / file not found (needs processing)
    """
    try:
        from openpyxl import load_workbook
        row = 12 + (dum_number - 1) * 7
        cell_ref = f"C{row}"
        wb = load_workbook(excel_path, data_only=True, read_only=True)
        if 'Summary' not in wb.sheetnames:
            wb.close()
            return None
        ws = wb['Summary']
        value = ws[cell_ref].value
        wb.close()
        if value is None:
            return None
        value_str = str(value).strip()
        if not value_str:
            return None
        if "error_biz" in value_str.lower():
            return "error_biz"
        if "error" in value_str.lower():
            return "error"
        return "done"  # valid series
    except Exception:
        return None


def mark_dum_as_error_in_excel(lta_folder_path, dum_number, serie=None, is_business_error=False):
    """
    Marque un DUM comme erreur dans le fichier generated_excel.

    Args:
        lta_folder_path: Chemin du dossier LTA
        dum_number: Numéro du DUM (1, 2, 3, etc.)
        serie: Série du DUM (optionnel - si fournie, format: "0159942R (error)")
        is_business_error: Si True → marque "error_biz" (erreur métier, pas de retry LTA).
                           Si False → marque "error" (Selenium, retryable).
    """
    try:
        generated_excel_path = None
        for file in os.listdir(lta_folder_path):
            if file.startswith("generated_excel") and file.endswith(".xlsx"):
                generated_excel_path = os.path.join(lta_folder_path, file)
                break

        if not generated_excel_path:
            print(f"      ⚠️  generated_excel introuvable pour marquage erreur")
            return

        row = 12 + (dum_number - 1) * 7
        cell = f'C{row}'

        # Choose label based on error type
        error_label = "error_biz" if is_business_error else "error"
        error_value = f"{serie} ({error_label})" if serie else error_label

        # Don't downgrade a business error to a retryable "error"
        if not is_business_error:
            current_status = _read_dum_excel_status(generated_excel_path, dum_number)
            if current_status == "error_biz":
                print(f"      ℹ️  DUM {dum_number} déjà marqué 'error_biz' — non écrasé")
                return

        close_excel_file(generated_excel_path)
        hp.sleep(1.5)

        _write_excel_cell_atomic(generated_excel_path, cell, error_value)
        print(f"      ✓ Marqueur '{error_label}' ajouté en {cell}: {error_value}")

    except Exception as e:
        print(f"      ⚠️  Erreur marquage Excel: {e}")

_SESSION_RELOGINS = {'count': 0}


def ensure_badr_session(driver):
    """
    Entre deux éléments (LTA / partiel / DUM): si BADR nous a ramenés à la page de connexion
    (session expirée), une seule reconnexion par run, après une pause. Une 2e expiration
    arrête le run (on ne se reconnecte jamais en boucle).
    """
    try:
        state, _url = _badr_page_state(driver)
    except Exception:
        return
    # La page de connexion BADR est aussi sous /badr/views/hab/hab_login.xhtml :
    # l'ancien test `'/badr/Login' not in url` ne la détectait pas (session expirée ignorée).
    if state != 'login':
        return
    if _SESSION_RELOGINS['count'] >= 1:
        print("\n🛑 Session BADR expirée une 2e fois — arrêt du run (pas de reconnexion en boucle).")
        hp.notify_alert("SESSION BADR EXPIRÉE (2e fois) — arrêt du run",
                        "pas de reconnexion en boucle (une seule par run)", f"page: {_url}")
        raise SystemExit(4)
    _SESSION_RELOGINS['count'] += 1
    print("\n🔐 Session BADR expirée — une seule reconnexion pour ce run, après une pause...")
    hp.notify_alert("SESSION BADR EXPIRÉE — reconnexion",
                    f"page de connexion ({_url}) — une seule reconnexion par run")
    hp.long_wait(20, 40, "avant reconnexion")
    if not navigate_and_login(driver):
        print("🛑 Reconnexion BADR impossible — arrêt du run.")
        raise SystemExit(4)


def return_to_home_after_error(driver):
    """
    Fonction helper pour retourner à l'accueil après une erreur.
    Utilisée dans create_etat_depotage pour nettoyer l'état avant de sortir.
    Passe par le bouton « Accueil » de l'application puis, à défaut, par /badr/Login —
    jamais par un GET direct de hab_index.xhtml (rejet F5 « Request Rejected »).
    """
    try:
        badr_return_to_home(driver, label="Retour à l'accueil après erreur")
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"      ❌ Erreur retour accueil: {e}")


def refresh_and_retry_navigation(driver, wait):
    """
    Fallback mechanism: refresh accueil page when menu navigation fails.
    Returns True if refresh succeeded, False otherwise.
    """
    print("\n   🔄 Fallback: Rafraîchissement de la page accueil...")
    try:
        _state, _cur_url = _badr_page_state(driver)
        if _state == 'login':
            print(f"      🔐 Session expirée (page de connexion {_cur_url}) — reconnexion au lieu d'une navigation directe...")
            ensure_badr_session(driver)
            _state, _cur_url = _badr_page_state(driver)
            if _state == 'home':
                print("      ✓ Session rétablie")
                return True
            print("      ❌ Session non rétablie — pas de navigation vers l'accueil")
            return False
        ok = badr_return_to_home(driver, label="Rafraîchissement de la page accueil")
        if ok:
            print("      ✓ Page accueil rafraîchie")
        return bool(ok)
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"      ❌ Erreur rafraîchissement: {e}")
        return False


def find_partial_by_number(partial_config, partial_number):
    """
    Finds a partial configuration by its number.
    
    Args:
        partial_config: Full partial configuration dict
        partial_number: Partial number to find (1, 2, etc.)
    
    Returns:
        dict: Partial data or None if not found
    """
    if not partial_config or 'partials' not in partial_config:
        return None
    
    for partial in partial_config['partials']:
        if partial.get('partial_number') == partial_number:
            return partial
    
    return None

def get_dum_lots_for_partial(partial_data, partial_config=None):
    """
    Extracts DUM lot information from partial data for ED creation.
    For exception case, adjusts DUM 1 by subtracting smallest partial values.
    
    Args:
        partial_data: Partial configuration dict containing DUMs
        partial_config: Full partial configuration (optional, for exception handling)
    
    Returns:
        list: List of dicts with dum_name, dum_number, split_id, p (positions), p_brut (weight)
    """
    if not partial_data or 'dums' not in partial_data:
        return []
    
    dum_lots = []
    
    # Check if exception case
    is_exception = False
    smallest_partial_number = None
    smallest_partial_positions = 0
    smallest_partial_weight = 0
    
    if partial_config:
        partials_count = len(partial_config.get('partials', []))
        is_exception = partial_config.get('partial_type') == 'exception' and partials_count in (2, 3)
        smallest_partial_number = partial_config.get('smallest_partial_number')
        smallest_partial_positions = partial_config.get('smallest_partial_positions', 0)
        
        # Get smallest partial weight
        if smallest_partial_number:
            for p in partial_config.get('partials', []):
                if p['partial_number'] == smallest_partial_number:
                    smallest_partial_weight = p['weight']
                    break
    
    for idx, dum in enumerate(partial_data['dums']):
        dum_number = dum['dum_number']
        # For exception partials, use the DUM values from JSON directly (already adjusted)
        dum_weight = float(dum['weight'])
        dum_positions = int(dum['positions'])
        # No further adjustment needed in exception case
        dum_lots.append({
            'dum_name': f"DUM {dum_number}",
            'dum_number': dum_number,
            'split_id': dum.get('split_id', ''),
            'is_split': dum.get('is_split', False),
            'p': dum_positions,
            'p_brut': round(dum_weight, 2)  # exact (kg à 2 décimales) — pas d'arrondi au dixième
        })
    return dum_lots

# Phase 1, LTA partiel: nombre max de tentatives par partiel, et indicateur
# "SAUVEGARDER a été cliqué pendant la tentative en cours" (un ED est alors enregistré
# dans BADR: une nouvelle tentative automatique créerait un doublon).
MAX_PARTIAL_ED_ATTEMPTS = 3
ED_SAVE_CLICKED = {'value': False}

def recover_browser_to_home(driver):
    """Après une erreur: accepte une alerte éventuellement ouverte (ex: 'Les modifications
    apportées à cette section peuvent être perdues. Voulez-vous continuer ?'), sort de
    l'iframe et revient à l'accueil BADR via l'application (jamais de GET direct)."""
    try:
        badr_return_to_home(driver, label="Retour à l'accueil")
    except hp.BadrBlocked:
        raise
    except Exception as e:
        print(f"      ⚠️  Retour accueil: {e}")


# ======================================================================
# Retour à l'accueil SANS navigation directe vers hab_index.xhtml
# + sonde du cadre courant (iframe) + attente robuste de l'input d'upload
# ======================================================================

_BADR_LOGIN_URL = "https://badr.douane.gov.ma:40444/badr/Login"


def _frame_probe(driver):
    """Sonde le document du contexte COURANT (iframe comprise) sans changer de contexte.

    Retourne dict(url, title, body, login, tabs) ou None si le script échoue.
    """
    js = (
        "var d=document,b=(d.body?d.body.innerText:'');"
        "var tabs=[];var as=d.querySelectorAll('a[href^=\"#mainTab:tab\"]');"
        "for(var i=0;i<as.length;i++){tabs.push((as[i].getAttribute('href')||'')+':'+((as[i].textContent||'').trim()));}"
        "return JSON.stringify({url:String(location.href||''),title:String(d.title||''),"
        "body:b.slice(0,800),login:!!d.getElementById('connexionForm:pwdConnexionId'),tabs:tabs,"
        "f5:(window.__badrF5||0)});"
    )
    try:
        raw = driver.execute_script(js)
        return json.loads(raw) if raw else None
    except Exception:
        return None


def _frame_reject_reason(info):
    """'' ou raison si le cadre courant affiche une page de refus F5 / accès refusé."""
    if not info:
        return ''
    text = (str(info.get('title') or '') + ' ' + str(info.get('body') or '')).lower()
    for w in ('request rejected', 'the requested url was rejected', 'support id',
              'access denied', 'accès refusé', 'too many requests'):
        if w in text:
            return ("Page de refus du serveur (cadre courant): "
                    + str(info.get('title') or w))[:200]
    return ''


def _check_current_frame_block(driver):
    """report_block() si le cadre courant (iframe comprise) affiche une page de refus."""
    info = _frame_probe(driver)
    reason = _frame_reject_reason(info)
    if reason:
        hp.report_block(reason)
    return info


def _dismiss_badr_alerts(driver, tries=3):
    """Accepte les alertes/confirmations éventuelles (ex: « quitter sans enregistrer »)."""
    for _ in range(tries):
        try:
            alert = driver.switch_to.alert
            try:
                txt = alert.text
            except Exception:
                txt = ''
            print(f"      ✓ Alerte fermée: {str(txt)[:80]}")
            alert.accept()
            hp.sleep(0.8)
        except Exception:
            return


def _click_accueil_button(driver, timeout=3.0, label="Accueil"):
    """Clique le bouton « Accueil » (id=quitter) du formulaire DANS le contexte courant.

    Retourne True si le clic a eu lieu (puis attente de la disparition du blocker), False sinon.
    """
    # Ne pas cliquer « Accueil » pendant qu'un traitement serveur est en cours (import/upload) :
    # cliquer à ce moment-là a coïncidé avec le rejet F5 « Request Rejected » du 20/12 03:29.
    try:
        wait_for_ui_blocker_disappear(driver, timeout=timeout + 6)
    except Exception:
        pass
    end = time.time() + timeout
    while time.time() < end:
        try:
            btns = driver.find_elements(By.ID, "quitter")
        except Exception:
            btns = []
        for b in btns:
            try:
                if not b.is_displayed() or not b.is_enabled():
                    continue
            except Exception:
                continue
            try:
                b.click()
            except Exception:
                # Confirmation native éventuelle (« quitter sans enregistrer ? ») ou clic intercepté
                _dismiss_badr_alerts(driver, tries=1)
                try:
                    driver.execute_script("arguments[0].click();", b)
                except Exception:
                    _dismiss_badr_alerts(driver, tries=1)
                    continue
            print(f"      ✓ Bouton '{label}' cliqué (application)")
            _dismiss_badr_alerts(driver, tries=1)
            try:
                wait_for_ui_blocker_disappear(driver, timeout=10)
            except Exception:
                pass
            hp.sleep(2.5)
            return True
        hp.sleep(0.3)
    return False


def _select_autocomplete_suggestion(driver, input_el, code, label, max_attempts=3, per_try_s=6.0):
    """Sélectionne la suggestion d'autocomplétion contenant `code` (champ déjà rempli).

    Remplace l'attente unique de 15 s qui a perdu le DUM 2 du 20/12 03:51
    (« Clic sur la suggestion Bureau... » → TimeoutException → create_declaration False).
    Jusqu'à `max_attempts` essais :
      - attend la liste avec 3 sélecteurs (CSS data-item-value, XPath data, XPath texte) ;
      - pendant l'attente, sonde le cadre courant : page de refus F5 ou réponse AJAX F5
        → report_block immédiat ;
      - si rien : re-clique le champ et re-tape le code (relance la requête d'autocomplétion) ;
      - clic humain (souris CDP) puis repli clic JavaScript ;
      - vérifie que le champ a changé de valeur (libellé) ou que la liste s'est refermée ;
      - dernier recours : clavier (Flèche Bas + Entrée).
    Retourne True si la suggestion a été sélectionnée, False sinon.
    """
    from selenium.webdriver.common.keys import Keys
    sels = (
        (By.CSS_SELECTOR, "li.ui-autocomplete-item[data-item-value*='%s']" % code),
        (By.XPATH, "//li[contains(@class,'ui-autocomplete-item') and contains(@data-item-value,'%s')]" % code),
        (By.XPATH, "//li[contains(@class,'ui-autocomplete-item') and contains(normalize-space(.),'%s')]" % code),
    )

    def _input_val():
        try:
            return (input_el.get_attribute("value") or "").strip()
        except Exception:
            return ""

    def _selection_state():
        """(valeur du champ, liste de suggestions encore affichée ?)."""
        val = _input_val()
        try:
            still_open = any(e.is_displayed() for e in driver.find_elements(By.CSS_SELECTOR, "li.ui-autocomplete-item"))
        except Exception:
            still_open = False
        return val, still_open

    def _selection_ok(val, still_open, had_items=True):
        """Vrai si le clic sur la suggestion a réellement été pris en compte par le champ.

        Le champ contient déjà le code tapé : `code in val` ne prouve RIEN. On exige
        que la valeur ait changé (libellé de la suggestion) ou, à défaut, que la liste
        se soit refermée alors que des suggestions étaient affichées avant le clic.
        """
        v = (val or "").strip()
        if not v:
            return False
        if v != code.strip():
            return True
        return bool(had_items) and not still_open


    def _retype():
        try:
            input_el.click()
        except Exception:
            try:
                driver.execute_script("arguments[0].focus();", input_el)
            except Exception:
                pass
        try:
            input_el.clear()
        except Exception as exc:
            print(f"      ⚠️  Effacement {label}: {str(exc)[:80]}")
        try:
            input_el.send_keys(code)
            print(f"      ↻ Valeur '{code}' re-saisie dans {label}")
        except Exception as exc:
            print(f"      ⚠️  Re-saisie {label}: {str(exc)[:80]}")

    for attempt in range(1, max_attempts + 1):
        if code not in _input_val():
            print(f"      ⚠️  {label}: valeur '{code}' absente du champ → re-saisie (tentative {attempt}/{max_attempts})")
            _retype()
            hp.sleep(1.2)
        elif attempt > 1:
            print(f"      🔄 Tentative {attempt}/{max_attempts} pour la suggestion {label} '{code}' — relance de la requête...")
            _retype()
        item = None
        deadline = time.time() + per_try_s
        next_probe = time.time() + 1.2
        while time.time() < deadline and item is None:
            for by, sel in sels:
                try:
                    cands = driver.find_elements(by, sel)
                except Exception:
                    cands = []
                for cand in cands:
                    try:
                        if cand.is_displayed():
                            item = cand
                            break
                    except Exception:
                        continue
                if item is not None:
                    break
            if item is not None:
                break
            if time.time() >= next_probe:
                next_probe = time.time() + 1.5
                info = _frame_probe(driver)
                why = _frame_reject_reason(info)
                if why:
                    hp.report_block(why)
                if int((info or {}).get('f5') or 0) > 0:
                    hp.report_block("Réponse AJAX = page de refus F5 « Request Rejected »")
            time.sleep(0.25)
        if item is None:
            try:
                vis = driver.find_elements(By.CSS_SELECTOR, "li.ui-autocomplete-item")
                vis_txt = " | ".join(((e.get_attribute("data-item-value") or e.text or "")[:50]) for e in vis[:6])
            except Exception:
                vis_txt = "?"
            print(f"      ⚠️  Suggestion {label} '{code}' absente après {per_try_s:.0f} s "
                  f"(tentative {attempt}/{max_attempts}) — items visibles: {vis_txt or '(aucun)'}")
            continue
        clicked = False
        try:
            item.click()
            clicked = True
        except Exception as exc:
            print(f"      ⚠️  Clic suggestion {label} échoué ({str(exc)[:80]}) → clic JavaScript")
            try:
                driver.execute_script("arguments[0].click();", item)
                clicked = True
            except Exception as exc2:
                print(f"      ⚠️  Clic JavaScript suggestion {label} échoué: {str(exc2)[:80]}")
        if not clicked:
            continue
        print(f"      ✓ Suggestion {label} cliquée (tentative {attempt}/{max_attempts})")
        hp.sleep(0.6)
        val, still_open = _selection_state()
        if _selection_ok(val, still_open, had_items=True):
            print(f"      ✓ Suggestion {label} acceptée (champ = '{val[:50]}', panneau "
                  f"{'ouvert' if still_open else 'refermé'})")
            return True
        print(f"      ⚠️  Suggestion {label} non confirmée (champ = '{val[:40]}', panneau "
              f"{'ouvert' if still_open else 'refermé'}) — nouvelle tentative")

    # Dernier recours : clavier (Flèche Bas + Entrée) sur la liste ouverte.
    # Uniquement si des suggestions sont réellement affichées (sinon Entrée ne sélectionne rien).
    try:
        print(f"      ⌨️  Dernier recours clavier pour {label} ('{code}')...")
        if code not in _input_val():
            _retype()
            hp.sleep(1.5)
        vis_now = []
        try:
            for e in driver.find_elements(By.CSS_SELECTOR, "li.ui-autocomplete-item"):
                try:
                    if e.is_displayed():
                        vis_now.append(e)
                except Exception:
                    continue
        except Exception:
            vis_now = []
        if not vis_now:
            print(f"      ⚠️  Aucune suggestion {label} visible — repli clavier impossible")
            return False
        input_el.send_keys(Keys.ARROW_DOWN)
        hp.sleep(0.35)
        input_el.send_keys(Keys.ENTER)
        hp.sleep(0.8)
        val, still_open = _selection_state()
        if val and val.strip() != code.strip():
            print(f"      ✓ Suggestion {label} sélectionnée au clavier (champ = '{val[:50]}')")
            return True
        print(f"      ⚠️  Clavier: champ {label} = '{val[:40]}' (panneau "
              f"{'ouvert' if still_open else 'refermé'})")
    except Exception as exc:
        print(f"      ⚠️  Repli clavier {label} échoué: {str(exc)[:100]}")
    return False


def _select_autocomplete_text(driver, input_locator, value, label, panel_selector=None,
                              max_attempts=3, per_try_s=6.0, input_wait_s=5.0):
    """Sélectionne une suggestion d'autocomplétion pour un champ TEXTE (ex. lieu de chargement).

    Incident du 20/12 06:48 (E00596 « Lieu de chargement : Valeur obligatoire ») :
    l'ancien code faisait `wait.until(EC.element_to_be_clickable(...))` sur le <li> de
    suggestion ; dès que PrimeFaces re-rendait la liste ou le champ (AJAX), l'élément
    devenait stale. WebDriverWait n'ignore pas cette exception : elle remontait dans le
    `except Exception` de l'appelant, la suggestion n'était jamais cliquée et le champ
    repartait vide à la validation.

    Ici, CHAQUE élément (champ, <li>, champ caché) est relocalisé à chaque sondage et
    les exceptions « stale » sont ignorées. On tape `value`, on attend une suggestion
    visible (texte contenant les premiers mots de `value`, sinon la première visible),
    on clique (relocalisation + repli clic JavaScript), puis on vérifie que la sélection
    est acceptée : champ caché PrimeFaces `..._hinput` rempli, ou à défaut valeur
    visible changée / liste refermée. Repli final clavier (Flèche Bas + Entrée).

    Retourne True si la sélection est confirmée, False sinon (message explicite).
    """
    from selenium.webdriver.common.keys import Keys

    def _norm(s):
        return " ".join(str(s or "").replace(chr(160), " ").split()).casefold()

    val_norm = _norm(value)
    # Premiers mots significatifs de la valeur saisie (ex. « jeddah », « k/abdul ») :
    # le libellé proposé par BADR est souvent plus long que le texte tapé.
    tokens = [t for t in val_norm.split(" ") if len(t) >= 2][:2] or [val_norm]

    def _input_el():
        """Relocalise le champ texte visible (jamais un input caché) ; None si absent."""
        try:
            cands = driver.find_elements(*input_locator)
        except Exception:
            return None
        fallback = None
        for c in cands:
            try:
                if (c.get_attribute("type") or "text").lower() == "hidden":
                    continue
                try:
                    if c.is_displayed():
                        return c
                except Exception:
                    pass
                if fallback is None:
                    fallback = c
            except Exception:
                continue  # stale (re-rendu AJAX) : on passe au suivant
        return fallback

    def _widget_ids(inp):
        """(id du champ caché, sélecteur du panneau) d'après l'id PrimeFaces du champ."""
        try:
            iid = inp.get_attribute("id") or ""
        except Exception:
            iid = ""
        if iid.endswith("_input"):
            base = iid[:-6]
            return base + "_hinput", (panel_selector or ("[id='%s_panel'] li.ui-autocomplete-item" % base))
        return "", (panel_selector or "li.ui-autocomplete-item")

    def _type_value(text):
        """Clique, efface et saisit `text` ; True si la saisie a été acceptée."""
        inp = _input_el()
        for _ in range(3):
            if inp is None:
                return False
            try:
                try:
                    inp.click()
                except Exception:
                    pass
                inp.clear()
                inp.send_keys(text)
                return True
            except Exception:
                time.sleep(0.3)
                inp = _input_el()
        return False

    def _visible_items(sel):
        """(éléments visibles, textes) : liste relue à chaque appel, stale ignorée."""
        vis, txts = [], []
        try:
            cands = driver.find_elements(By.CSS_SELECTOR, sel)
        except Exception:
            cands = []
        for c in cands:
            try:
                if not c.is_displayed():
                    continue
                t = c.text or ""
                if not t:
                    try:
                        t = c.get_attribute("data-item-label") or ""
                    except Exception:
                        pass
                vis.append(c)
                txts.append(t)
            except Exception:
                continue  # stale (re-rendu AJAX) : ignoré
        return vis, txts

    def _pick(txts):
        """Index de la suggestion à cliquer : celle qui contient les premiers mots saisis."""
        for i, t in enumerate(txts):
            nt = _norm(t)
            if nt and all(tok in nt for tok in tokens):
                return i, True
        return (0, False) if txts else (-1, False)

    def _click_index(sel, idx, wanted_text):
        """Relocalise la suggestion puis clique (Selenium, sinon clic JavaScript)."""
        last = "élément introuvable"
        for _ in range(3):
            vis, txts = _visible_items(sel)
            if not vis:
                return False, "liste vide"
            j = idx if idx < len(vis) else len(vis) - 1
            wt = _norm(wanted_text)
            if wt:
                for k, t in enumerate(txts):
                    if _norm(t) == wt:
                        j = k
                        break
            item = vis[j]
            try:
                item.click()
                return True, "clic"
            except Exception as exc:
                last = str(exc)[:80] or last
                try:
                    driver.execute_script("arguments[0].click();", item)
                    return True, "clic JS"
                except Exception as exc2:
                    last = str(exc2)[:80] or last
                    time.sleep(0.25)
        return False, last

    def _selection_confirmed(sel, typed):
        """(confirmé, détail) : champ caché `_hinput` rempli, sinon valeur visible changée."""
        inp = _input_el()
        if inp is None:
            return False, "champ introuvable"
        hidden_id, _ = _widget_ids(inp)
        try:
            vis_val = (inp.get_attribute("value") or "").strip()
        except Exception:
            vis_val = ""
        if hidden_id:
            try:
                hs = driver.find_elements(By.ID, hidden_id)
            except Exception:
                hs = []
            if hs:
                try:
                    hv = (hs[0].get_attribute("value") or "").strip()
                except Exception:
                    hv = ""
                return bool(hv), "champ='%s' caché='%s'" % (vis_val[:40], hv[:30])
        vis_left, _ = _visible_items(sel)
        changed = bool(vis_val) and _norm(vis_val) != _norm(typed)
        ok = changed or (bool(vis_val) and not vis_left)
        return ok, "champ='%s' panneau=%s" % (vis_val[:40], "ouvert" if vis_left else "refermé")

    def _confirm(sel, typed, timeout_s=1.5):
        end = time.time() + timeout_s
        ok, detail = _selection_confirmed(sel, typed)
        while not ok and time.time() < end:
            time.sleep(0.25)
            ok, detail = _selection_confirmed(sel, typed)
        return ok, detail

    # --- Attente du champ (re-rendu AJAX possible) -------------------------
    inp = None
    end = time.time() + input_wait_s
    while True:
        inp = _input_el()
        if inp is not None or time.time() >= end:
            break
        time.sleep(0.25)
    if inp is None:
        print(f"      ❌ {label}: champ introuvable ({input_locator[1]}) — saisie impossible")
        return False
    _, sel = _widget_ids(inp)

    typed_once = False
    for attempt in range(1, max_attempts + 1):
        if _input_el() is None:
            print(f"      ⚠️  {label}: champ momentanément absent (re-rendu AJAX) — "
                  f"tentative {attempt}/{max_attempts}")
            time.sleep(0.5)
            continue
        if not _type_value(value):
            print(f"      ⚠️  {label}: saisie de '{value}' impossible (tentative {attempt}/{max_attempts})")
            time.sleep(0.5)
            continue
        if not typed_once:
            print(f"      ✓ {label}: {value}")
            typed_once = True
        else:
            print(f"      ↻ {label}: '{value}' re-saisie (tentative {attempt}/{max_attempts})")

        deadline = time.time() + per_try_s
        next_probe = time.time() + 1.2
        idx, matched, txt = -1, False, ""
        while time.time() < deadline:
            vis, txts = _visible_items(sel)
            idx, matched = _pick(txts)
            if idx >= 0:
                txt = txts[idx]
                break
            if time.time() >= next_probe:
                next_probe = time.time() + 1.5
                info = _frame_probe(driver)
                why = _frame_reject_reason(info)
                if why:
                    hp.report_block(why)
                if int((info or {}).get('f5') or 0) > 0:
                    hp.report_block("Réponse AJAX = page de refus F5 « Request Rejected »")
            time.sleep(0.25)
        if idx < 0:
            print(f"      ⚠️  Suggestion {label} '{value}' absente après {per_try_s:.0f} s "
                  f"(tentative {attempt}/{max_attempts})")
            continue
        if not matched:
            print(f"      ℹ️  {label}: aucune suggestion ne contient {tokens} — "
                  f"clic sur la première ({txt[:50]!r})")
        clicked, how = _click_index(sel, idx, txt)
        if not clicked:
            print(f"      ⚠️  Clic suggestion {label} échoué ({how}) — tentative {attempt}/{max_attempts}")
            continue
        print(f"      ✓ Suggestion {label} cliquée ({how}, tentative {attempt}/{max_attempts}) : {txt[:60]!r}")
        confirmed, detail = _confirm(sel, value)
        if confirmed:
            print(f"      ✓ {label} sélectionné et confirmé ({detail})")
            hp.sleep(0.5)
            return True
        print(f"      ⚠️  Sélection {label} non confirmée ({detail}) — nouvelle tentative")

    # --- Dernier recours : clavier (Flèche Bas + Entrée) -------------------
    try:
        inp = _input_el()
        if inp is not None:
            _, sel = _widget_ids(inp)
            vis, _txts = _visible_items(sel)
            if not vis:
                _type_value(value)
                hp.sleep(1.0)
                inp = _input_el()
                vis, _txts = _visible_items(sel)
            if vis and inp is not None:
                print(f"      ⌨️  Dernier recours clavier pour {label} ('{value}')...")
                try:
                    inp.send_keys(Keys.ARROW_DOWN)
                    hp.sleep(0.35)
                    inp.send_keys(Keys.ENTER)
                except Exception:
                    inp = _input_el()
                    if inp is not None:
                        inp.send_keys(Keys.ARROW_DOWN)
                        hp.sleep(0.35)
                        inp.send_keys(Keys.ENTER)
                hp.sleep(0.8)
                confirmed, detail = _confirm(sel, value)
                if confirmed:
                    print(f"      ✓ {label} sélectionné au clavier ({detail})")
                    hp.sleep(0.5)
                    return True
                print(f"      ⚠️  Clavier: sélection {label} non confirmée ({detail})")
    except Exception as exc:
        print(f"      ⚠️  Repli clavier {label} échoué: {str(exc)[:100]}")
    print(f"      ❌ {label}: aucune suggestion sélectionnée pour '{value}' après "
          f"{max_attempts} tentative(s) — champ vide, validation refusée possible "
          f"(ex. E00596 valeur obligatoire)")
    return False


def _iframe_back_to_accueil(driver, timeout=6.0):
    """Depuis un formulaire de l'iframeMenu SANS bouton « Accueil » (ex. « Créer une
    déclaration » cf2001 : seuls Confirmer/Rétablir), revient à la vue d'accueil cf0
    comme le ferait le bouton Précédent : history.back() dans l'iframe puis, à défaut,
    src de l'iframe vers la vue accueil (ce que fait l'application quand on clique un
    menu). Aucun GET de document principal, aucun /badr/Login.
    Retourne True si l'iframe est de retour sur la vue d'accueil (codeFonctionnalite=cf0).
    """
    try:
        driver.switch_to.default_content()
    except Exception:
        pass
    try:
        iframes = driver.find_elements(By.ID, "iframeMenu")
    except Exception:
        iframes = []
    if not iframes:
        return False
    try:
        driver.switch_to.frame(iframes[0])
    except Exception as exc:
        print(f"      ⚠️  iframeMenu (retour accueil): {str(exc)[:90]}")
        return False

    def _cur_url():
        try:
            return str(driver.execute_script("return String(location.href || '');") or '')
        except Exception:
            return ''

    def _accueil_ok(u):
        return 'codeFonctionnalite=cf0' in (u or '')

    ok = False
    try:
        info = _frame_probe(driver)
        why = _frame_reject_reason(info)
        if why:
            hp.report_block(why)
        if _accueil_ok(str((info or {}).get('url') or '') or _cur_url()):
            return True
        # 1) Précédent dans l'historique du cadre (entrée précédente = vue accueil cf0)
        try:
            driver.execute_script("window.history.back();")
        except Exception as exc:
            print(f"      ⚠️  history.back() cadre: {str(exc)[:90]}")
        t_seen = {}
        end = time.time() + timeout
        while time.time() < end:
            time.sleep(0.4)
            u = _cur_url()
            if _accueil_ok(u):
                ok = True
                break
            if u:
                if u not in t_seen:
                    t_seen[u] = time.time()
                elif time.time() - t_seen[u] > 1.5:
                    break  # page stable mais ce n'est pas l'accueil → repli src
        if not ok:
            # 2) Repli : recharger la vue accueil dans l'iframe (ce que fait un clic de menu)
            print("      ↪️  Vue accueil cf0 via l'iframe (src)…")
            try:
                driver.execute_script(
                    "var f=(window.parent&&window.parent!==window)?window.parent.document.getElementById('iframeMenu')"
                    ":document.getElementById('iframeMenu');"
                    "if(f){f.src='/badr/views/menu.xhtml?codeFonctionnalite=cf0';}")
            except Exception as exc:
                print(f"      ⚠️  src vue accueil: {str(exc)[:90]}")
            end = time.time() + timeout
            while time.time() < end:
                time.sleep(0.4)
                if _accueil_ok(_cur_url()):
                    ok = True
                    break
        if ok:
            time.sleep(0.8)
            info = _frame_probe(driver)
            why = _frame_reject_reason(info)
            if why:
                hp.report_block(why)
        return ok
    finally:
        try:
            driver.switch_to.default_content()
        except Exception:
            pass




def badr_return_to_home(driver, label="Retour à l'accueil"):
    """Retour à l'accueil BADR sans jamais recharger le document principal.

    Le GET direct de hab_index.xhtml a déclenché le rejet F5 « Request Rejected »
    (incidents du 20/12 01:48 et 02:45) ; le GET /badr/Login en session active aussi
    (03:30 et 03:51). On repasse donc uniquement par l'application :
      1) bouton « Accueil » (id=quitter) du formulaire ouvert (contexte courant ou iframeMenu) ;
      2) à défaut (ex. formulaire « Créer une déclaration » cf2001 sans bouton Accueil),
         retour à la vue accueil cf0 dans l'iframe (Précédent puis src cf0).
    Sort toujours en contexte de premier niveau. Retourne True si l'accueil est affiché.
    """
    print(f"\n   🏠 {label}...")
    _dismiss_badr_alerts(driver)

    state, cur_url = _badr_page_state(driver)   # repasse aussi en contexte de 1er niveau
    if state == 'login':
        print(f"      🔐 Page de connexion ({cur_url}) — pas de navigation directe vers l'accueil.")
        return False

    clicked = False
    frame_info = None
    try:
        clicked = _click_accueil_button(driver, timeout=1.6)
    except Exception:
        clicked = False
    if not clicked:
        try:
            iframes = driver.find_elements(By.ID, "iframeMenu")
        except Exception:
            iframes = []
        if iframes:
            try:
                driver.switch_to.frame(iframes[0])
                clicked = _click_accueil_button(driver, timeout=2.4)
                if clicked:
                    # Sonde DANS l'iframe avant de revenir au contexte principal : le bouton
                    # Accueil vit dans le formulaire (iframeMenu), pas dans la page hôte ;
                    # c'est ce cadre qu'il faut contrôler après le clic (page de refus F5 ?).
                    frame_info = _frame_probe(driver)
            except Exception as exc:
                print(f"      ⚠️  iframeMenu: {exc}")
            finally:
                try:
                    driver.switch_to.default_content()
                except Exception:
                    pass
    if clicked:
        _dismiss_badr_alerts(driver)
        if frame_info is not None:
            why = _frame_reject_reason(frame_info)
            if why:
                hp.report_block(why)
            print(f"      • cadre après clic Accueil: {str(frame_info.get('url', ''))[:110]} | titre: {str(frame_info.get('title', ''))[:70]}")
        _check_current_frame_block(driver)
        state, cur_url = _badr_page_state(driver)
        if state == 'home':
            print(f"      ✓ Accueil atteint via le bouton de l'application ({cur_url})")
            return True
        print(f"      ⚠️  Bouton Accueil cliqué mais état inattendu ({state} / {cur_url}) — poursuite")
        if _blocker_stuck(driver):
            print("      ⚠️  Voile BlockUI coincé après le clic Accueil (requête sans réponse)")
            if recover_from_stuck_blocker(driver, label="clic Accueil (voile coincé)"):
                return True

    # Pas de bouton « Accueil » dans ce cadre (ex. formulaire « Créer une déclaration » cf2001,
    # qui n'a que Confirmer/Rétablir) : revenir à la vue accueil cf0 DANS l'iframe, comme le
    # ferait le bouton Précédent. Plus de driver.get(/badr/Login) : en session active il a
    # renvoyé la page de refus F5 « Request Rejected » (20/12 03:30 et 03:51).
    if _iframe_back_to_accueil(driver):
        state, cur_url = _badr_page_state(driver)
        if state == 'home':
            print("      ✓ Accueil atteint via la vue accueil de l'application (iframe cf0)")
            return True
        if _blocker_stuck(driver):
            print("      ⚠️  Voile BlockUI coincé après le retour accueil (iframe cf0)")
            if recover_from_stuck_blocker(driver, label="retour accueil (voile coincé)"):
                return True

    if _blocker_stuck(driver):
        print("      ⚠️  Accueil non atteint et voile BlockUI coincé — rechargement complet de la page")
        if recover_from_stuck_blocker(driver, label="accueil non atteint, page bloquée"):
            return True

    print("      ⚠️  Accueil non atteint (ni bouton Accueil ni vue accueil cf0) — aucune navigation directe")
    return False



def _wait_upload_input(driver, timeout=12.0):
    """Attend l'input fichier de l'onglet Articles.

    Cherche l'ID historique `mainTab:form1:idFileUploadWidgetVar_input` puis, en repli,
    tout `input[type=file]` du cadre courant. Pendant l'attente, vérifie que le cadre
    n'affiche pas une page de refus F5 ni le formulaire de connexion (session expirée).
    Retourne (element, selecteur, '') ou (None, None, raison).
    """
    end = time.time() + timeout
    while time.time() < end:
        try:
            els = driver.find_elements(By.ID, "mainTab:form1:idFileUploadWidgetVar_input")
        except Exception:
            els = []
        if els:
            return els[0], "id=mainTab:form1:idFileUploadWidgetVar_input", ''
        try:
            els2 = driver.find_elements(By.CSS_SELECTOR, "input[type='file']")
        except Exception:
            els2 = []
        if els2:
            fid = ''
            try:
                fid = els2[0].get_attribute('id') or els2[0].get_attribute('name') or ''
            except Exception:
                pass
            print(f"      ⚠️  ID d'upload habituel absent — repli sur input[type=file] (id={fid or '?'})")
            return els2[0], f"css=input[type=file] (id={fid or '?'})", ''
        info = _frame_probe(driver)
        why = _frame_reject_reason(info)
        if why:
            hp.report_block(why)
        if info and info.get('login'):
            return None, None, "le cadre affiche le formulaire de connexion (session expirée)"
        hp.sleep(0.3)
    return None, None, "délai dépassé"


# ----------------------------------------------------------------------
# Onglet Articles — upload du Sheet et tableau des articles (Phase 2)
# ----------------------------------------------------------------------
# L'ancien contrôle lisait une table au sélecteur JSF FIGÉ (« j_id_3p_y7 », ID auto-
# généré qui change d'une session à l'autre) → « Aucune donnée trouvée dans la table
# après upload » à chaque DUM, même quand l'upload avait bien eu lieu ; et il attendait
# la disparition du premier « div.ui-blockui » (souvent caché → retour immédiat) sans
# jamais vérifier que le POST d'upload était parti ni terminé. Désormais :
#   1) on lit l'horloge du navigateur avant send_keys puis on attend le VRAI POST XHR
#      multipart du composant p:fileUpload (blueimp) dans le journal __badrXhr/__badrOpen
#      (human_pacing._NET_HOOK_JS : POST sans paramètres JSF `bi`, corps = FormData) ;
#   2) si aucun POST ne part, le composant n'est pas en envoi automatique (le fichier
#      reste en attente) → clic sur son bouton « Upload » (.ui-fileupload-upload) ;
#   3) on attend ensuite les VRAIES lignes du tableau des articles (toutes datatables de
#      #mainTab:form1, lignes tbody tr[data-ri], hors ligne « ui-datatable-empty-message »).
_UPLOAD_WAIT_JS = r"""
try {
  var since = __SINCE__, now = Date.now(), done = [], open = [], hooked = 0;
  function __badrUpScan(w) {
    if (!w) return;
    try { if (w.__badrNetHook) { hooked = 1; } } catch (e0) {}
    try {
      var o = w.__badrOpen || {};
      for (var k in o) {
        if (!Object.prototype.hasOwnProperty.call(o, k)) continue;
        var e = o[k] || {};
        if ((e.t || 0) >= since && String(e.m || '') === 'POST' && !e.bi) {
          open.push({t: e.t || 0, m: 'POST', u: String(e.u || '').slice(0, 180)});
        }
      }
    } catch (e1) {}
    try {
      var xs = w.__badrXhr || [];
      var rs = w.__badrRes || [];
      for (var i = xs.length - 1; i >= 0; i--) {
        var x = xs[i] || {};
        if ((x.t || 0) < since || String(x.m || '') !== 'POST' || x.bi) continue;
        var h = '', tl = '';
        for (var z = rs.length - 1; z >= 0; z--) {
          var r = rs[z] || {};
          if ((r.t || 0) === (x.t || 0)) {
            h = String(r.head || '').slice(0, 500);
            tl = String(r.tail || '').slice(-300);
            break;
          }
        }
        done.push({t: x.t || 0, d: x.d || 0, m: 'POST', u: String(x.u || '').slice(0, 180),
                   s: x.s, n: x.n || 0, f5: x.f5 || 0, sid: String(x.sid || '').slice(0, 40),
                   h: h, tl: tl});
      }
    } catch (e2) {}
  }
  __badrUpScan(window);
  try { var T = window.top; if (T && T !== window) __badrUpScan(T); } catch (e3) {}
  done.sort(function (a, b) { return (b.t || 0) - (a.t || 0); });
  return JSON.stringify({now: now, hooked: hooked, open: open, done: done.slice(0, 4)});
} catch (e) { return '{}'; }
"""


def _sheet_upload_start_button(driver):
    """Bouton d'envoi du composant p:fileUpload de l'onglet Articles (envoi non automatique :
    le fichier sélectionné reste en attente dans la liste du composant), visible et actif.
    Cherche .ui-fileupload-upload (jamais .ui-fileupload-choose, qui ouvre le sélecteur de
    fichier). Retourne l'élément ou None."""
    sels = (
        "#mainTab\\:form1 .ui-fileupload-upload",
        "#mainTab\\:tab1 .ui-fileupload-upload",
        "#mainTab\\:form1 button.start",
        "#mainTab\\:tab1 button.start",
    )
    for sel in sels:
        try:
            els = driver.find_elements(By.CSS_SELECTOR, sel)
        except hp.BadrBlocked:
            raise
        except Exception:
            els = []
        for el in els:
            try:
                if not el.is_displayed() or not el.is_enabled():
                    continue
                cls = str(el.get_attribute("class") or "")
                if "ui-state-disabled" in cls or "ui-helper-hidden" in cls:
                    continue
                return el
            except Exception:
                continue
    return None


def _wait_sheet_upload_done(driver, since_ms, timeout=90.0, start_grace=6.0):
    """Attend la fin de l'envoi XHR du fichier Sheet (POST multipart du composant
    p:fileUpload : pas de paramètres JSF `bi`, contrairement aux POST AJAX classiques).

    `since_ms` = horloge navigateur (Date.now()) lue AVANT send_keys. Le POST est cherché
    dans le cadre ET le document racine (journal __badrXhr / __badrOpen).

    Retourne (statut, info) :
      'ok'        POST terminé, 2xx/3xx, pas de défi F5        info={t, d, u, s, n, f5, sid}
      'challenge' réponse = page-défi JS F5 ASM                info={sid}
      'http'      POST terminé avec un statut inattendu        info={t, d, u, s, n, f5, sid}
      'no-xhr'    aucun POST vu dans `start_grace` secondes    info={}
      'timeout'   POST en cours mais pas terminé dans `timeout` secondes  info={t, u}
    """
    start = time.time()
    deadline = start + timeout
    start_deadline = start + start_grace
    last_open = None
    last_chal = 0.0
    while True:
        raw = None
        try:
            raw = driver.execute_script(_UPLOAD_WAIT_JS.replace("__SINCE__", str(int(since_ms))))
        except hp.BadrBlocked:
            raise
        except Exception:
            raw = None
        data = {}
        if isinstance(raw, str) and raw:
            try:
                data = json.loads(raw) or {}
            except Exception:
                data = {}
        done = data.get("done") if isinstance(data, dict) else None
        open_ = data.get("open") if isinstance(data, dict) else None
        if isinstance(done, list) and done:
            e = done[0] if isinstance(done[0], dict) else {}
            try:
                st = int(e.get("s"))
            except (TypeError, ValueError):
                st = 0
            try:
                f5f = int(e.get("f5") or 0)
            except (TypeError, ValueError):
                f5f = 0
            h = str(e.get("h") or "")
            tl = str(e.get("tl") or "")
            info = {"t": e.get("t"), "d": e.get("d"), "u": str(e.get("u") or ""),
                    "s": st, "n": e.get("n") or 0, "f5": f5f, "sid": str(e.get("sid") or "")}
            # Défi JS F5 ASM dans la réponse de CE POST (page « Please enable JavaScript… »,
            # servie en HTTP 200 : le drapeau f5 du hook ne couvre que « Request Rejected »).
            sid_ch = _challenge_from_text(h + "\n" + tl) if (h or tl) else None
            if sid_ch is not None:
                if not f5_challenge_seen():
                    _F5_CHAL['seen'] = True
                    _F5_CHAL['sid'] = sid_ch or None
                    print(f"      🧩 DÉFI JavaScript F5 ASM en réponse à l'upload du Sheet "
                          f"(support ID {sid_ch or f5_challenge_support_id() or '?'})")
                    hp.notify_alert("DÉFI F5 ASM « Please enable JavaScript… » (upload Sheet)",
                                    f"support ID {sid_ch or f5_challenge_support_id() or '?'} — réponse à l'upload du Sheet (Phase 2)",
                                    "défi à résoudre par rechargement complet de la page (script TSPD)")
                return 'challenge', {"sid": sid_ch or f5_challenge_support_id() or None}
            if f5f:
                if not f5_challenge_seen():
                    _F5_CHAL['seen'] = True
                    _F5_CHAL['sid'] = info["sid"] or None
                    print(f"      🧩 DÉFI JavaScript F5 ASM en réponse à l'upload du Sheet "
                          f"(support ID {info['sid'] or '?'})")
                    hp.notify_alert("DÉFI F5 ASM « Please enable JavaScript… » (upload Sheet)",
                                    f"support ID {info['sid'] or '?'} — réponse à l'upload du Sheet (Phase 2)",
                                    "défi à résoudre par rechargement complet de la page (script TSPD)")
                return 'challenge', {"sid": info["sid"] or f5_challenge_support_id() or None}
            if st == 0 or st == 403 or (200 <= st < 400 and not (h or tl)):
                try:
                    if _f5_challenge_probe(driver):
                        return 'challenge', {"sid": f5_challenge_support_id() or info["sid"]}
                except hp.BadrBlocked:
                    raise
                except Exception:
                    pass
            if 200 <= st < 400:
                return 'ok', info
            return 'http', info
        now = time.time()
        if isinstance(open_, list) and open_:
            last_open = open_[0] if isinstance(open_[0], dict) else {}
            if now - last_chal >= 1.0:
                last_chal = now
                try:
                    if _f5_challenge_probe(driver):
                        return 'challenge', {"sid": f5_challenge_support_id() or None}
                except hp.BadrBlocked:
                    raise
                except Exception:
                    pass
        elif last_open is None and now >= start_deadline:
            return 'no-xhr', {}
        if now >= deadline:
            return 'timeout', last_open or {}
        hp.sleep(0.4)


# Tableau des articles : toutes les datatables du panneau Articles (#mainTab:form1,
# repli #mainTab:tab1) — lignes réelles tbody tr[data-ri] (PrimeFaces), sinon tbody tr
# avec >= 2 cellules hors ligne « ui-datatable-empty-message ». Renvoie aussi les textes
# de la 1re ligne (colonne 3 = « Nb. cont. » historique).
_ARTICLES_TABLE_JS = r"""
try {
  var root = document.getElementById('mainTab:form1') || document.getElementById('mainTab:tab1');
  var scope = (root && root.querySelectorAll) ? root : document;
  var tables = [], total = 0, first = [];
  var tbs = scope.querySelectorAll('table');
  for (var i = 0; i < tbs.length && i < 16; i++) {
    var tb = tbs[i];
    var rows = tb.querySelectorAll('tbody tr[data-ri]');
    if (!rows || !rows.length) {
      var all = tb.querySelectorAll('tbody tr'), tmp = [];
      for (var j = 0; j < all.length; j++) {
        var r = all[j];
        var cls = ' ' + String(r.className || '') + ' ';
        if (cls.indexOf('ui-datatable-empty-message') >= 0) continue;
        var tds = r.querySelectorAll('td');
        if (!tds || tds.length < 2) continue;
        tmp.push(r);
      }
      rows = tmp;
    }
    if (!rows || !rows.length) continue;
    tables.push({id: String(tb.id || '').slice(0, 90),
                 cls: String(tb.className || '').slice(0, 80), n: rows.length});
    total += rows.length;
    if (!first.length) {
      var cs = rows[0].querySelectorAll('td');
      for (var k = 0; k < cs.length && k < 8; k++) {
        var txt = String(cs[k].innerText || cs[k].textContent || '').replace(/\s+/g, ' ').trim();
        first.push(txt.slice(0, 40));
      }
    }
  }
  return JSON.stringify({total: total, tables: tables, first: first});
} catch (e) { return '{"total":0,"tables":[],"first":[]}'; }
"""


def _articles_table_rows(driver):
    """État RÉEL du tableau des articles : {'total': n, 'tables': [{'id','cls','n'}],
    'first': [textes des cellules de la 1re ligne]}. L'ID du tableau est auto-généré par
    JSF et change : on scanne toutes les datatables du panneau Articles. total=0 si le
    tableau est vide/absent ou illisible."""
    empty = {"total": 0, "tables": [], "first": []}
    try:
        raw = driver.execute_script(_ARTICLES_TABLE_JS)
    except hp.BadrBlocked:
        raise
    except Exception:
        return empty
    try:
        data = json.loads(raw) if isinstance(raw, str) and raw else {}
    except Exception:
        return empty
    if not isinstance(data, dict):
        return empty
    try:
        total = max(0, int(data.get("total") or 0))
    except (TypeError, ValueError):
        total = 0
    tables = []
    for t in (data.get("tables") or []):
        if not isinstance(t, dict):
            continue
        try:
            n = max(0, int(t.get("n") or 0))
        except (TypeError, ValueError):
            n = 0
        if n > 0:
            tables.append({"id": str(t.get("id") or ""), "cls": str(t.get("cls") or ""), "n": n})
    first = [str(c)[:40] for c in (data.get("first") or []) if c is not None][:8]
    if not total and tables:
        total = sum(t["n"] for t in tables)
    return {"total": total, "tables": tables, "first": first}


def _wait_articles_table_rows(driver, timeout=15.0):
    """Attend que le tableau des articles affiche de VRAIES lignes après l'upload.
    Retourne le dernier état {'total', 'tables', 'first'} (total=0 au timeout)."""
    end = time.time() + timeout
    last_chal = 0.0
    state = {"total": 0, "tables": [], "first": []}
    while True:
        try:
            state = _articles_table_rows(driver)
        except hp.BadrBlocked:
            raise
        if state.get("total"):
            return state
        now = time.time()
        if now - last_chal >= 1.0:
            last_chal = now
            try:
                if _f5_challenge_probe(driver):
                    return state
            except hp.BadrBlocked:
                raise
            except Exception:
                pass
        if now >= end:
            return state
        hp.sleep(0.4)


def _upload_page_messages(driver):
    """Messages visibles du formulaire (erreurs PrimeFaces, lignes du composant d'upload,
    growl) via _UPLOAD_MESSAGES_JS : liste de textes courts, [] si aucun/illisible."""
    try:
        msgs = driver.execute_script(_UPLOAD_MESSAGES_JS) or []
    except hp.BadrBlocked:
        raise
    except Exception:
        return []
    out = []
    try:
        for m in msgs:
            t = str(m or "").strip()
            if t and t not in out:
                out.append(t[:220])
            if len(out) >= 8:
                break
    except Exception:
        return []
    return out


def get_blocage_partial_number(partial_config):
    """
    LTA blocage + partiel: renvoie le numéro du partiel fusionné avec le blocage.

    Règle métier: le plus grand partiel (en poids) est toujours celui fusionné
    avec les waybills bloqués — son ED existe déjà et sera MODIFIÉ, pas créé.
    Utilise 'blocage_partial_number' enregistré par la GUI s'il est présent.
    """
    if not partial_config or not partial_config.get('partials'):
        return None

    saved = partial_config.get('blocage_partial_number')
    if saved is not None and find_partial_by_number(partial_config, saved):
        return saved

    largest = max(partial_config['partials'], key=lambda p: float(p.get('weight') or 0))
    return largest.get('partial_number')

def resolve_blocage_for_partial(blocage_info, partial_config):
    """
    LTA blocage + partiel: complète blocage_info à partir de la config partielle.

    Le dialogue 'Configuration Partielle' enregistre 'blocage_weight' quand le blocage
    est coché sur la carte Préparation: la config suffit donc à savoir que le LTA est
    un blocage, même si la ligne 5 du fichier LTA n'est pas (encore) marquée 'blocage'
    (Préparation pas re-sauvegardée). Sans cela, Phase 1 CRÉAIT un ED pour le plus
    grand partiel au lieu de MODIFIER l'ED blocage existant.
    """
    if not partial_config:
        return blocage_info
    try:
        cfg_blocked = float(partial_config.get('blocage_weight') or 0)
    except (TypeError, ValueError):
        cfg_blocked = 0.0
    if cfg_blocked <= 0:
        return blocage_info  # config sans blocage: la ligne 5 décide (garde-fou exact en aval)

    file_is_blocage = bool(blocage_info.get('is_blocage'))
    file_blocked = blocage_info.get('blocked_weight') if file_is_blocage else None
    if file_blocked is not None and abs(float(file_blocked) - cfg_blocked) > 0.005:
        # Poids bloqué modifié après la config: on garde la valeur du fichier, le
        # garde-fou exact de process_blocage_partial_ed refusera la config périmée.
        print(f"\n   ⚠️  Poids bloqué différent: fichier LTA (ligne 13) = {file_blocked} kg, "
              f"config partielle = {cfg_blocked} kg")
        return blocage_info

    original = blocage_info.get('original_weight') if file_is_blocage else None
    source_total = "ligne 12 du fichier LTA"
    if original is None and partial_config.get('blocage_lta_total') not in (None, ''):
        original, source_total = partial_config['blocage_lta_total'], "config partielle"
    if original is None:
        # Le dialogue impose: somme des poids des partiels = poids total du LTA
        original = round(sum(float(p.get('weight') or 0) for p in partial_config.get('partials', [])), 3)
        source_total = "somme des poids des partiels"
    original = float(original)
    corrected = round(abs(original - cfg_blocked), 3)

    if not file_is_blocage:
        print(f"\n   🔒 BLOCAGE détecté via la configuration partielle "
              f"(ligne 5 du fichier LTA pas encore marquée 'blocage')")
        print(f"      Poids total {original} kg ({source_total}) − bloqué {cfg_blocked} kg = {corrected} kg")

    return {'is_blocage': True, 'original_weight': original,
            'blocked_weight': cfg_blocked, 'corrected_weight': corrected}

def _ds_key(ds_text):
    """'5986 V', '5986/V', '5986V' → '5986V' (comparaison de DS série + clé)."""
    return re.sub(r'[\s/]+', '', str(ds_text or '')).upper()

def read_blocked_articles_count(lta_folder_path):
    """
    Nombre d'articles bloqués saisi dans l'onglet Préparation ('Nb Articles Bloqués'),
    ligne 14 du fichier [X]eme LTA.txt (1 article = 1 contenant). None si absent.
    """
    lta_name = os.path.basename(lta_folder_path)
    parent_dir = os.path.dirname(lta_folder_path) or "."
    pattern = lta_name.replace(" ", "").lower()
    try:
        for file in os.listdir(parent_dir):
            path = os.path.join(parent_dir, file)
            if (os.path.isfile(path) and file.lower().endswith('.txt')
                    and file.lower().replace(" ", "").replace(".txt", "") == pattern):
                with open(path, 'r', encoding='utf-8') as f:
                    lines = f.read().splitlines()
                value = lines[13].strip() if len(lines) > 13 else ''
                return int(value) if value.isdigit() and int(value) > 0 else None
    except (OSError, ValueError):
        pass
    return None

def read_preparation_ds(lta_folder_path):
    """DS série saisie dans l'onglet Préparation (ligne 2 du fichier shipper), '' si vide."""
    lta_name = os.path.basename(lta_folder_path)
    parent_dir = os.path.dirname(lta_folder_path) or "."
    shipper_path = os.path.join(parent_dir, f"{lta_name.replace(' ', '_')}_shipper_name.txt")
    try:
        with open(shipper_path, 'r', encoding='utf-8') as f:
            lines = f.read().splitlines()
        return lines[1].strip() if len(lines) > 1 else ''
    except OSError:
        return ''

def save_ds_validated_to_partial_config(lta_folder_path, folder_name, partial_number, ds_validated):
    """
    Sauvegarde le DS validé dans le fichier de configuration partielle.
    
    Args:
        lta_folder_path: Chemin du dossier LTA parent
        folder_name: Nom du dossier LTA (ex: "2eme LTA")
        partial_number: Numéro du partiel (1, 2, etc.)
        ds_validated: Référence DS validée (ex: "7732E")
    
    Returns:
        bool: True si succès, False sinon
    """
    try:
        # Construire le chemin du fichier config
        lta_subfolder = os.path.join(lta_folder_path, folder_name)
        config_file = os.path.join(lta_subfolder, f"{folder_name}_partial_config.json")
        
        if not os.path.exists(config_file):
            print(f"      ⚠️  Fichier config partiel introuvable: {config_file}")
            return False
        
        # Charger le config existant
        with open(config_file, 'r', encoding='utf-8') as f:
            config = json.load(f)
        
        # Trouver le partiel et mettre à jour ds_validated
        for partial in config.get('partials', []):
            if partial['partial_number'] == partial_number:
                partial['ds_validated'] = ds_validated
                if 'signed_series' not in partial:
                    partial['signed_series'] = None  # Placeholder pour série signée
                break
        
        # Sauvegarder
        with open(config_file, 'w', encoding='utf-8') as f:
            json.dump(config, f, indent=2, ensure_ascii=False)
        
        print(f"      ✓ DS validé sauvegardé: {ds_validated}")
        return True
        
    except Exception as e:
        print(f"      ⚠️  Erreur sauvegarde DS validé: {e}")
        return False

def update_signed_series_for_partial(lta_folder_path, folder_name, partial_number, signed_series):
    """
    Met à jour la série signée pour un partiel (à appeler manuellement après signature).
    
    Args:
        lta_folder_path: Chemin du dossier LTA parent
        folder_name: Nom du dossier LTA (ex: "2eme LTA")
        partial_number: Numéro du partiel (1, 2, etc.)
        signed_series: Série signée (ex: "9913 G")
    
    Returns:
        bool: True si succès, False sinon
    """
    try:
        # Construire le chemin du fichier config
        lta_subfolder = os.path.join(lta_folder_path, folder_name)
        config_file = os.path.join(lta_subfolder, f"{folder_name}_partial_config.json")
        
        if not os.path.exists(config_file):
            print(f"⚠️  Fichier config partiel introuvable: {config_file}")
            return False
        
        # Charger le config existant
        with open(config_file, 'r', encoding='utf-8') as f:
            config = json.load(f)
        
        # Trouver le partiel et mettre à jour signed_series
        found = False
        for partial in config.get('partials', []):
            if partial['partial_number'] == partial_number:
                partial['signed_series'] = signed_series
                found = True
                break
        
        if not found:
            print(f"⚠️  Partiel {partial_number} introuvable dans le config")
            return False
        
        # Sauvegarder
        with open(config_file, 'w', encoding='utf-8') as f:
            json.dump(config, f, indent=2, ensure_ascii=False)
        
        print(f"✓ Série signée sauvegardée pour partiel {partial_number}: {signed_series}")
        return True
        
    except Exception as e:
        print(f"❌ Erreur sauvegarde série signée: {e}")
        return False

def get_dum_preapurement_lots(dum_number, partial_config, validated_lta_reference):
    """
    Determines the Préapurement DS lot structure for a DUM based on partial configuration.
    
    Args:
        dum_number: DUM number (e.g., "1", "2", "3")
        partial_config: Full partial configuration dict (or None for standard LTA)
        validated_lta_reference: Validated LTA reference (without /1, /2 suffix)
    
    Returns:
        list: List of lot dicts with 'reference', 'ds_serie', 'ds_cle', 'split_id'
    """
    if not partial_config:
        # Standard LTA - single lot with default format
        return [{
            'reference': f"{validated_lta_reference}/{dum_number}",
            'ds_serie': None,  # Will use shipper data
            'ds_cle': None,
            'split_id': None
        }]
    
    dum_str = str(dum_number)
    
    # Check for exception case — support both old (single) and new (multi) config format
    is_exception = partial_config.get('partial_type') == 'exception'

    # Read multi-partial exception fields (new format)
    smallest_partial_nums_list = partial_config.get('smallest_partial_numbers')
    if not smallest_partial_nums_list:
        legacy_num = partial_config.get('smallest_partial_number')
        smallest_partial_nums_list = [legacy_num] if legacy_num is not None else []

    airport_refs_dict = partial_config.get('smallest_partial_airport_references', {})
    if not airport_refs_dict:
        legacy_ref = partial_config.get('smallest_partial_airport_reference')
        if legacy_ref and smallest_partial_nums_list:
            airport_refs_dict = {str(smallest_partial_nums_list[0]): legacy_ref}

    positions_map = partial_config.get('smallest_partial_positions_map', {})
    if not positions_map:
        legacy_pos = partial_config.get('smallest_partial_positions', 0)
        if legacy_pos and smallest_partial_nums_list:
            positions_map = {str(smallest_partial_nums_list[0]): legacy_pos}

    # Exception case: any split DUM that has a piece belonging to a small partial
    # gets a DS MEAD lot (one per small partial piece) plus Depotage lots for big partial pieces.
    if is_exception and smallest_partial_nums_list:
        split_dums_cfg = partial_config.get('split_dums', {})

        if dum_str in split_dums_cfg:
            split_info = split_dums_cfg[dum_str]
            split_pieces = split_info.get('splits', []) if isinstance(split_info, dict) else []

            # Find which small partial owns a piece of this DUM (for the Depotage reference base)
            small_piece = next(
                (s for s in split_pieces if s.get('partial') in smallest_partial_nums_list),
                None
            )
            # If no split metadata at all, fall back to legacy 2-lot behavior
            if not split_pieces:
                # Legacy: create single DS MEAD lot + single Depotage lot
                legacy_pnum = smallest_partial_nums_list[0]
                legacy_ref = airport_refs_dict.get(str(legacy_pnum), '')
                legacy_pos = positions_map.get(str(legacy_pnum), 0)
                smallest_partial = find_partial_by_number(partial_config, legacy_pnum)
                lots = []
                if smallest_partial:
                    lots.append({
                        'reference': legacy_ref,
                        'ds_serie': smallest_partial['ds_serie'],
                        'ds_cle': smallest_partial['ds_cle'],
                        'split_id': None,
                        'weight': smallest_partial.get('weight', 0),
                        'positions': legacy_pos,
                        'is_exception_smallest': True
                    })
                for partial in partial_config.get('partials', []):
                    if partial.get('partial_number') == legacy_pnum:
                        continue
                    for dum in partial.get('dums', []):
                        if str(dum.get('dum_number')) == dum_str:
                            signed = partial.get('signed_series', '')
                            if signed and ' ' in signed:
                                s_parts = signed.split()
                                ds_serie, ds_cle = s_parts[0], s_parts[1]
                            else:
                                ds_serie = partial['ds_serie']
                                ds_cle = partial['ds_cle']
                            lots.append({
                                'reference': f"{validated_lta_reference}/{dum_str}",  # = lot de l'ED (réf. LTA)
                                'ds_serie': ds_serie,
                                'ds_cle': ds_cle,
                                'split_id': None,
                                'weight': dum.get('weight', 0),
                                'positions': dum.get('positions', 0),
                                'is_exception_largest': True
                            })
                            break
                    if len(lots) > 1:
                        break
                return lots

            # If DUM has split pieces but none belong to an exception partial,
            # this DUM is a plain cross-partial split with no exception involvement.
            # Fall through to the non-exception split_dums handling below.
            if small_piece is None:
                pass  # exits exception block; reaches regular split DUM path

            else:
                # --- General multi-smallest logic ---
                # Depotage lots of the big partial pieces must carry the SAME reference as the lots
                # of the Etat de Dépotage ("<LTA ref>/<split_id>", e.g. 235-99381402/1/1), whatever the
                # reference typed for the airport DS MEAD lot (only used for the DS MEAD lot below).
                # (Before, the airport reference was used as base: "24/1/1" matched no ED lot.)
                lots = []

                for split in split_pieces:
                    split_partial_num = split.get('partial')
                    if split_partial_num in smallest_partial_nums_list:
                        # DS MEAD lot for this small partial
                        small_partial_data = find_partial_by_number(partial_config, split_partial_num)
                        if small_partial_data:
                            pref = airport_refs_dict.get(str(split_partial_num), '')
                            pos = positions_map.get(str(split_partial_num), split.get('positions', 0))
                            lots.append({
                                'reference': pref,
                                'ds_serie': small_partial_data['ds_serie'],
                                'ds_cle': small_partial_data['ds_cle'],
                                'split_id': None,
                                'weight': split.get('weight', 0),
                                'positions': pos,
                                'is_exception_smallest': True
                            })
                    else:
                        # Depotage lot for big partial piece
                        partial_data = find_partial_by_number(partial_config, split_partial_num)
                        if not partial_data:
                            continue
                        signed = partial_data.get('signed_series', '')
                        if signed and ' ' in signed:
                            s_parts = signed.split()
                            ds_serie, ds_cle = s_parts[0], s_parts[1]
                        else:
                            ds_serie = partial_data['ds_serie']
                            ds_cle = partial_data['ds_cle']
                        split_id = split.get('split_id', '')
                        reference = (
                            f"{validated_lta_reference}/{split_id}"
                            if split_id else f"{validated_lta_reference}/{dum_str}"
                        )
                        lots.append({
                            'reference': reference,
                            'ds_serie': ds_serie,
                            'ds_cle': ds_cle,
                            'split_id': split_id if split_id else None,
                            'weight': split.get('weight', 0),
                            'positions': split.get('positions', 0)
                        })

                return lots
    
    # Check if DUM is split (non-exception case)
    if dum_str in partial_config.get('split_dums', {}):
        # Split DUM - multiple lots (one for each split)
        split_info = partial_config['split_dums'][dum_str]
        lots = []
        
        for split in split_info['splits']:
            partial_data = find_partial_by_number(partial_config, split['partial'])
            if partial_data:
                # Use signed_series if available (format: "6987 D")
                signed_series = partial_data.get('signed_series', '')
                if signed_series and ' ' in signed_series:
                    parts = signed_series.split()
                    ds_serie = parts[0]
                    ds_cle = parts[1]
                else:
                    # Fallback to original DS if signed not available
                    ds_serie = partial_data['ds_serie']
                    ds_cle = partial_data['ds_cle']
                
                lots.append({
                    'reference': f"{validated_lta_reference}/{split['split_id']}",  # Use split_id for reference
                    'ds_serie': ds_serie,
                    'ds_cle': ds_cle,
                    'split_id': split['split_id'],
                    'weight': split['weight'],
                    'positions': split['positions']
                })
        
        return lots
    else:
        # Normal DUM in partial LTA - find which partial it belongs to
        for partial in partial_config['partials']:
            for dum in partial['dums']:
                if dum['dum_number'] == int(dum_number):
                    # Use signed_series if available (format: "6987 D")
                    signed_series = partial.get('signed_series', '')
                    if signed_series and ' ' in signed_series:
                        parts = signed_series.split()
                        ds_serie = parts[0]
                        ds_cle = parts[1]
                    else:
                        # Fallback to original DS if signed not available
                        ds_serie = partial['ds_serie']
                        ds_cle = partial['ds_cle']
                    
                    return [{
                        'reference': f"{validated_lta_reference}/{dum['dum_number']}",
                        'ds_serie': ds_serie,
                        'ds_cle': ds_cle,
                        'split_id': None,
                        'weight': dum['weight'],
                        'positions': dum['positions']
                    }]
        
        # Fallback - shouldn't happen
        return [{
            'reference': f"{validated_lta_reference}/{dum_number}",
            'ds_serie': None,
            'ds_cle': None,
            'split_id': None
        }]

def type_and_verify_field(driver, wait, locator_value, value, field_label, max_attempts=3, by=By.ID):
    """
    Remplit un champ texte (clear + send_keys) PUIS VÉRIFIE que la valeur a bien
    été acceptée en relisant field.get_attribute('value'). Réessaie jusqu'à
    max_attempts fois si la valeur relue ne correspond pas avant d'abandonner.

    Corrige un bug observé où send_keys() "réussissait" silencieusement (le log
    affichait "✓ Année: 2026") alors que le champ restait vide ou incorrect côté
    DOM (focus perdu, overlay PrimeFaces, re-render du champ, timing, etc.).

    Args:
        driver: WebDriver Selenium
        wait: WebDriverWait instance (déjà configuré avec le bon timeout)
        locator_value: Valeur du localisateur (ID HTML par défaut, ou XPath si by=By.XPATH)
        value: Valeur à saisir (convertie en str)
        field_label: Nom du champ pour les logs (ex: "Année", "Série", "Clé")
        max_attempts: Nombre de tentatives avant abandon (défaut: 3)
        by: Stratégie de localisation Selenium (défaut: By.ID; passer By.XPATH si besoin)

    Returns:
        bool: True si la valeur a été confirmée dans le champ, False sinon.
    """
    value = str(value)
    for attempt in range(1, max_attempts + 1):
        try:
            field = wait.until(
                EC.presence_of_element_located((by, locator_value))
            )
            field.clear()
            field.send_keys(value)
            hp.sleep(0.3)

            # Relire le champ pour CONFIRMER que la saisie a bien été prise en compte
            actual = (field.get_attribute('value') or '').strip()
            if actual == value.strip():
                print(f"      ✓ {field_label}: {value}")
                return True

            print(f"      ⚠️  {field_label}: valeur non confirmée (attendu='{value}', trouvé='{actual}') — tentative {attempt}/{max_attempts}")
            if attempt < max_attempts:
                hp.sleep(0.5)

        except Exception as e:
            print(f"      ⚠️  {field_label}: erreur saisie (tentative {attempt}/{max_attempts}): {e}")
            if attempt < max_attempts:
                hp.sleep(0.5)

    print(f"      ❌ {field_label}: échec de saisie confirmée après {max_attempts} tentatives")
    return False

def create_etat_depotage(driver, lta_folder_path, shipper_data):
    """
    Crée un Etat de Dépotage (Unloading Statement) pour une LTA avec référence DS MEAD.
    
    Args:
        driver: Selenium WebDriver instance
        lta_folder_path: Path to LTA folder
        shipper_data: Dict containing serie, cle, loading_location
    
    Returns:
        True if successful
        False if failed and caller may retry full ED creation (transient / lot errors)
        ED_CREATE_BUSINESS_ERROR if validation failed with a business rule (e.g. E2800124 poids) — do NOT retry ED
    """
    try:
        wait = WebDriverWait(driver, 15)
        
        print("\n" + "="*70)
        print("📦 CRÉATION ETAT DE DÉPOTAGE")
        print("="*70)
        
        # ==================================================================
        # ÉTAPE ED.0a: Vérification stabilité de la page d'accueil
        # ==================================================================
        print("\n⏳ Vérification que la page est prête...")
        try:
            # Attendre que la page soit stable (pas de chargement en cours)
            hp.sleep(2)
            
            # Vérifier que le menu principal est présent
            wait.until(
                EC.presence_of_element_located((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]"))
            )
            print("   ✓ Page d'accueil prête")
        except Exception as e:
            print(f"   ⚠️  Page pas complètement chargée: {e}")
            hp.sleep(2)
        
        # ==================================================================
        # ÉTAPE ED.0b: Navigation vers "Etat de Dépotage - Voyage Aérien"
        # ==================================================================
        print("\n📂 Navigation: MISE EN DOUANE → Etat de Dépotage → Voyage Aérien...")
        
        # Ouvrir le menu "MISE EN DOUANE" avec retry
        menu_opened = False
        for menu_attempt in range(3):
            try:
                if menu_attempt > 0:
                    print(f"   🔄 Tentative ouverture menu {menu_attempt + 1}/3...")
                    hp.sleep(1)
                
                mise_en_douane_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]"))
                )
                driver.execute_script("arguments[0].scrollIntoView(true);", mise_en_douane_link)
                hp.sleep(0.5)
                mise_en_douane_link.click()
                print("   ✓ Menu 'MISE EN DOUANE' ouvert")
                hp.sleep(2)
                menu_opened = True
                break
            except Exception as e:
                if menu_attempt < 2:
                    print(f"   ⚠️  Tentative {menu_attempt + 1}/3 échouée: {e}")
                else:
                    print(f"   ❌ Erreur ouverture menu après 3 tentatives: {e}")
        
        # Fallback: If menu still not opened, refresh page and retry once
        if not menu_opened:
            print(f"   ⚠️  Menu non ouvert - tentative de rafraîchissement...")
            if refresh_and_retry_navigation(driver, wait):
                try:
                    print(f"   🔄 Nouvelle tentative ouverture menu après rafraîchissement...")
                    mise_en_douane_link = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]"))
                    )
                    driver.execute_script("arguments[0].scrollIntoView(true);", mise_en_douane_link)
                    hp.sleep(0.5)
                    mise_en_douane_link.click()
                    print("   ✓ Menu 'MISE EN DOUANE' ouvert après rafraîchissement")
                    hp.sleep(2)
                    menu_opened = True
                except Exception as e:
                    print(f"   ❌ Erreur ouverture menu même après rafraîchissement: {e}")
        
        if not menu_opened:
            print(f"   ❌ Impossible d'ouvrir le menu 'MISE EN DOUANE'")
            return_to_home_after_error(driver)
            return False
        
        # Ouvrir le sous-menu "Créer une Déclaration" (ID: _151) avec retry
        submenu_opened = False
        for submenu_attempt in range(3):
            try:
                if submenu_attempt > 0:
                    print(f"   🔄 Tentative ouverture sous-menu {submenu_attempt + 1}/3...")
                    hp.sleep(1)
                
                creer_declaration_link = wait.until(
                    EC.element_to_be_clickable((By.ID, "_151"))
                )
                creer_declaration_link.click()
                print("   ✓ Sous-menu 'Créer une Déclaration' ouvert")
                hp.sleep(1.5)
                submenu_opened = True
                break
            except Exception as e:
                if submenu_attempt < 2:
                    print(f"   ⚠️  Tentative {submenu_attempt + 1}/3 échouée: {e}")
                else:
                    print(f"   ❌ Erreur ouverture 'Créer une Déclaration' après 3 tentatives: {e}")
        
        # Fallback: If submenu still not opened, refresh page and retry menu navigation
        if not submenu_opened:
            print(f"   ⚠️  Sous-menu non ouvert - tentative de rafraîchissement...")
            if refresh_and_retry_navigation(driver, wait):
                try:
                    print(f"   🔄 Nouvelle tentative navigation complète après rafraîchissement...")
                    # Reopen main menu
                    mise_en_douane_link = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]"))
                    )
                    driver.execute_script("arguments[0].scrollIntoView(true);", mise_en_douane_link)
                    hp.sleep(0.5)
                    mise_en_douane_link.click()
                    hp.sleep(2)
                    
                    # Try opening submenu again
                    creer_declaration_link = wait.until(
                        EC.element_to_be_clickable((By.ID, "_151"))
                    )
                    creer_declaration_link.click()
                    print("   ✓ Sous-menu 'Créer une Déclaration' ouvert après rafraîchissement")
                    hp.sleep(1.5)
                    submenu_opened = True
                except Exception as e:
                    print(f"   ❌ Erreur ouverture sous-menu même après rafraîchissement: {e}")
        
        if not submenu_opened:
            print(f"   ❌ Impossible d'ouvrir 'Créer une Déclaration'")
            return_to_home_after_error(driver)
            return False
        
        # Ouvrir le sous-menu "Etat de Dépotage" (ID: _236)
        try:
            etat_depotage_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_236"))
            )
            etat_depotage_link.click()
            print("   ✓ Sous-menu 'Etat de Dépotage' ouvert")
            hp.sleep(1)
        except Exception as e:
            print(f"   ❌ Erreur ouverture 'Etat de Dépotage': {e}")
            return_to_home_after_error(driver)
            return False
        
        # Cliquer sur "Voyage Aérien" (ID: _247)
        try:
            voyage_aerien_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_247"))
            )
            voyage_aerien_link.click()
            print("   ✓ Lien 'Voyage Aérien' cliqué")
            hp.sleep(3)
        except Exception as e:
            print(f"   ❌ Erreur clic 'Voyage Aérien': {e}")
            return_to_home_after_error(driver)
            return False
        
        # Basculer dans l'iframe du formulaire
        try:
            print("   🔄 Basculement vers l'iframe du formulaire...")
            iframe = wait.until(
                EC.presence_of_element_located((By.ID, "iframeMenu"))
            )
            driver.switch_to.frame(iframe)
            print("   ✓ Iframe chargé")
            hp.sleep(2)
        except Exception as e:
            print(f"   ❌ Erreur basculement iframe: {e}")
            return False
        
        # ==================================================================
        # ÉTAPE ED.1: Sélection du Bureau "301"
        # ==================================================================
        print("\n   🏢 Sélection du Bureau 301...")
        
        # ED.1.1: Entrer "301" dans l'autocomplete
        try:
            bureau_input = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:bureauCmbId_INPUT_input"))
            )
            bureau_input.clear()
            bureau_input.send_keys("301")
            print("      ✓ Bureau '301' saisi")
            hp.sleep(1)
        except Exception as e:
            print(f"      ❌ Erreur saisie bureau: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ED.1.2: Sélectionner la première suggestion (nouvelles tentatives + repli JavaScript)
        if not _select_autocomplete_suggestion(driver, bureau_input, "301", "Bureau"):
            print("      ❌ Erreur sélection suggestion: suggestion bureau introuvable")
            return False
        print("      ✓ Suggestion bureau sélectionnée")
        hp.sleep(1)
        
        # ED.1.3: Valider la sélection du bureau
        try:
            valider_bureau_btn = wait.until(
                EC.element_to_be_clickable((By.ID, "rootForm:btnConfirmer"))
            )
            valider_bureau_btn.click()
            print("      ✓ Bureau validé")
            hp.sleep(4)  # Attendre le chargement du formulaire suivant
        except Exception as e:
            print(f"      ❌ Erreur validation bureau: {e}")
            return False
        
        # ==================================================================
        # ÉTAPE ED.2: Configuration Type de Déclaration et Référence
        # ==================================================================
        print("\n   📋 Configuration de la déclaration...")
        
        # ED.2.1: Sélectionner "DS MEAD Combinée" (radio button index 3, value "08")
        try:
            # Méthode directe: chercher tous les div.ui-radiobutton-box dans le tableau radioTypeDS
            # et prendre le 4ème (index 3 = DS MEAD Combinée)
            hp.sleep(1)
            ds_radios = driver.find_elements(By.CSS_SELECTOR, "table#mainTab\\:form1\\:radioTypeDS div.ui-radiobutton-box")
            if len(ds_radios) >= 4:
                ds_radios[3].click()  # Le 4ème = DS MEAD Combinée
                print("      ✓ 'DS MEAD Combinée' sélectionné")
                hp.sleep(0.5)
            else:
                print(f"      ⚠️  Radios DS MEAD insuffisants (trouvé: {len(ds_radios)})")
                # Méthode alternative: JavaScript
                print("      🔄 Tentative avec JavaScript...")
                js_code = """
                var radio = document.getElementById('mainTab:form1:radioTypeDS:3');
                radio.checked = true;
                var event = new Event('change', { bubbles: true });
                radio.dispatchEvent(event);
                """
                driver.execute_script(js_code)
                hp.sleep(0.5)
                print("      ✓ 'DS MEAD Combinée' sélectionné via JavaScript")
        except Exception as e:
            print(f"      ❌ Impossible de sélectionner DS MEAD: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ED.2.2: Entrer l'année actuelle (avec vérification de la saisie)
        current_year = str(time.strftime("%Y"))
        if not type_and_verify_field(driver, wait, "mainTab:form1:anneeId", current_year, "Année"):
            return_to_home_after_error(driver)
            return False
        hp.sleep(0.2)

        # ED.2.3: Entrer le numéro de série (avec vérification de la saisie)
        if not type_and_verify_field(driver, wait, "mainTab:form1:serieId", shipper_data['serie'], "Série"):
            return_to_home_after_error(driver)
            return False
        hp.sleep(0.2)

        # ED.2.4: Entrer la clé (avec vérification de la saisie)
        if not type_and_verify_field(driver, wait, "mainTab:form1:cleId", shipper_data['cle'], "Clé"):
            return_to_home_after_error(driver)
            return False

        # ED.2.5: Entrer la référence LTA
        # Extraire la référence depuis le nom du fichier PDF LTA
        try:
            lta_name = os.path.basename(lta_folder_path)
            lta_pattern = os.path.join(lta_folder_path, f"{lta_name} - *.pdf")
            lta_files = glob.glob(lta_pattern)
            
            if not lta_files:
                print(f"      ❌ Fichier LTA PDF introuvable")
                return_to_home_after_error(driver)
                return False
            
            lta_filename = os.path.basename(lta_files[0])
            # Extraire référence: "9eme LTA - 012-24513105.pdf" → "012-24513105"
            lta_reference_raw = lta_filename.split(" - ")[1].replace(".pdf", "")
            
            # Préparer 3 formats à essayer:
            # Format 1: Avec tirets ET /1 (ex: "235-94908726/1")
            ref_parts = lta_reference_raw.split("-")
            ref_parts[0] = str(int(ref_parts[0]))  # Enlever zéros initiaux
            lta_reference_format2 = "-".join(ref_parts) + "/1"
            
            # Format 2: Sans tirets, sans /1 (ex: "23594908726")
            lta_reference_format1 = lta_reference_raw.replace("-", "")
            lta_reference_format1 = str(int(lta_reference_format1))  # Enlever zéros initiaux
            
            # Format 3: Avec tirets, SANS /1 (ex: "235-94908726")
            lta_reference_format3 = "-".join(ref_parts)

            # Format 4: Avec tirets, avec "/" final (ex: "235-94908726/")
            lta_reference_format4 = lta_reference_format3 + "/"

            print(f"      📄 Référence LTA brute: {lta_reference_raw}")
            print(f"      📄 Format 1 (avec /1): {lta_reference_format1}")
            print(f"      📄 Format 2 (sans tirets): {lta_reference_format2}")
            print(f"      📄 Format 3 (avec tirets, sans /1): {lta_reference_format3}")
            print(f"      📄 Format 4 (avec tirets, avec / final): {lta_reference_format4}")
            
            # Essayer d'abord le Format 1 (avec /1)
            reference_input = wait.until(
                EC.presence_of_element_located((By.ID, "mainTab:form1:referenceLotID"))
            )
            reference_input.clear()
            reference_input.send_keys(lta_reference_format1)
            print(f"      ✓ Référence saisie (Format 1): {lta_reference_format1}")
            hp.sleep(0.5)
            
        except Exception as e:
            print(f"      ❌ Erreur saisie référence: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ED.2.6: Entrer le lieu de chargement (avec autocomplete)
        if shipper_data.get('loading_location'):
            lieu_ok = _select_autocomplete_text(
                driver,
                (By.ID, "mainTab:form1:lieuChargementCmbId_INPUT_input"),
                shipper_data['loading_location'],
                "Lieu de chargement",
            )
            if not lieu_ok:
                print("      ⚠️  Lieu de chargement non sélectionné (champ vide → erreur BADR E00596 possible)")
            else:
                hp.sleep(0.5)
        else:
            print("      ⚠️  Pas de lieu de chargement dans le fichier shipper")
        
        # ==================================================================
        # ÉTAPE ED.3: Validation et Gestion des Erreurs
        # ==================================================================
        print("\n   ✅ Validation de l'Etat de Dépotage...")
        
        # ED.3.1: Attendre que le blocker overlay disparaisse complètement
        try:
            # Attendre que tous les blockers UI soient invisibles
            wait.until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
            )
            hp.sleep(1)  # Petit délai supplémentaire pour stabilité
        except:
            pass  # Si pas de blocker, continuer
        
        # ED.3.2: Cliquer sur Valider avec retry en cas d'interception
        max_retries = 3
        for attempt in range(max_retries):
            try:
                valider_ref_btn = wait.until(
                    EC.element_to_be_clickable((By.ID, "mainTab:form1:confirmerRef"))
                )
                
                # Scroll pour s'assurer que l'élément est visible
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", valider_ref_btn)
                hp.sleep(0.5)
                
                # Vérifier une dernière fois que le blocker est invisible
                blockers = driver.find_elements(By.CSS_SELECTOR, "div.ui-blockui[style*='display: block']")
                if blockers:
                    print(f"      ⏳ Blocker UI encore visible, attente... (tentative {attempt + 1}/{max_retries})")
                    hp.sleep(2)
                    continue
                
                # Tenter le clic
                valider_ref_btn.click()
                print("      ✓ Bouton 'Valider' cliqué")
                hp.sleep(3)
                break  # Succès, sortir de la boucle
                
            except Exception as e:
                if attempt < max_retries - 1:
                    print(f"      ⏳ Erreur clic (tentative {attempt + 1}/{max_retries}): {str(e)[:100]}")
                    hp.sleep(2)
                else:
                    print(f"      ❌ Erreur clic validation après {max_retries} tentatives: {e}")
                    return_to_home_after_error(driver)
                    return False
        
        # ED.3.2: Vérifier messages d'erreur ou de succès
        error_detected = False
        try:
            # Attendre plus longtemps pour que les messages s'affichent
            hp.sleep(2)
            
            # Chercher message d'erreur (plusieurs tentatives)
            error_msg = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail")
            
            # Si pas trouvé, chercher aussi dans span.ui-messages-error-detail
            if not error_msg or len(error_msg) == 0:
                error_msg = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
            
            if error_msg and len(error_msg) > 0:
                error_text = error_msg[0].text.strip()
                print(f"      ⚠️  Erreur de validation détectée: {error_text}")
                error_detected = True
                
                # ED.3.3: Si erreur référence, essayer les autres formats
                if "n'existe pas" in error_text.lower() or "référence" in error_text.lower():
                    print(f"      ⚠️  Format 1 rejeté, tentative Format 2...")
                    
                    # Fermer le message d'erreur
                    try:
                        close_btn = driver.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                        close_btn.click()
                        hp.sleep(0.5)
                        print("      ✓ Message d'erreur fermé")
                    except:
                        pass
                    
                    # Essayer Format 2 (sans tirets)
                    reference_input = wait.until(
                        EC.presence_of_element_located((By.ID, "mainTab:form1:referenceLotID"))
                    )
                    reference_input.clear()
                    hp.sleep(0.3)
                    reference_input.send_keys(lta_reference_format2)
                    print(f"      ✓ Référence Format 2 saisie: {lta_reference_format2}")
                    hp.sleep(0.5)
                    
                    # Re-valider avec protection anti-interception
                    max_retries = 3
                    for attempt in range(max_retries):
                        try:
                            # Attendre que le blocker disparaisse
                            wait.until(
                                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                            )
                            hp.sleep(0.5)
                            
                            valider_ref_btn = wait.until(
                                EC.element_to_be_clickable((By.ID, "mainTab:form1:confirmerRef"))
                            )
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", valider_ref_btn)
                            hp.sleep(0.5)
                            valider_ref_btn.click()
                            print("      ✓ Bouton 'Valider' re-cliqué")
                            hp.sleep(3)
                            break
                        except Exception as retry_e:
                            if attempt < max_retries - 1:
                                print(f"      ⏳ Retry {attempt + 1}/{max_retries}...")
                                hp.sleep(2)
                            else:
                                raise retry_e
                    
                    # Vérifier résultat Format 2
                    hp.sleep(1)
                    error_msg_retry2 = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail")
                    if not error_msg_retry2 or len(error_msg_retry2) == 0:
                        error_msg_retry2 = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                    
                    if error_msg_retry2 and len(error_msg_retry2) > 0:
                        error_text_retry2 = error_msg_retry2[0].text.strip()
                        print(f"      ⚠️  Format 2 rejeté: {error_text_retry2}")
                        print(f"      🔄 Tentative Format 3 (avec tirets, sans /1)...")
                        
                        # Fermer le message d'erreur
                        try:
                            close_btn = driver.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                            close_btn.click()
                            hp.sleep(0.5)
                        except:
                            pass
                        
                        # Essayer Format 3 (avec tirets, sans /1)
                        reference_input = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:form1:referenceLotID"))
                        )
                        reference_input.clear()
                        hp.sleep(0.3)
                        reference_input.send_keys(lta_reference_format3)
                        print(f"      ✓ Référence Format 3 saisie: {lta_reference_format3}")
                        hp.sleep(0.5)
                        
                        # Re-valider avec protection anti-interception
                        max_retries = 3
                        for attempt in range(max_retries):
                            try:
                                wait.until(
                                    EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                                )
                                hp.sleep(0.5)
                                
                                valider_ref_btn = wait.until(
                                    EC.element_to_be_clickable((By.ID, "mainTab:form1:confirmerRef"))
                                )
                                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", valider_ref_btn)
                                hp.sleep(0.5)
                                valider_ref_btn.click()
                                print("      ✓ Bouton 'Valider' re-cliqué")
                                hp.sleep(3)
                                break
                            except Exception as retry_e:
                                if attempt < max_retries - 1:
                                    print(f"      ⏳ Retry {attempt + 1}/{max_retries}...")
                                    hp.sleep(2)
                                else:
                                    raise retry_e
                        
                        # Vérifier résultat Format 3
                        hp.sleep(1)
                        error_msg_retry3 = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail")
                        if not error_msg_retry3 or len(error_msg_retry3) == 0:
                            error_msg_retry3 = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                        
                        if error_msg_retry3 and len(error_msg_retry3) > 0:
                            error_text_retry3 = error_msg_retry3[0].text.strip()
                            print(f"      ❌ Format 3 aussi rejeté: {error_text_retry3}")
                            print(f"      🔄 Tentative Format 4 (avec tirets, avec / final)...")

                            # Fermer le message d'erreur
                            try:
                                close_btn = driver.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                                close_btn.click()
                                hp.sleep(0.5)
                            except:
                                pass

                            # Essayer Format 4 (avec tirets, avec "/" final)
                            reference_input = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:form1:referenceLotID"))
                            )
                            reference_input.clear()
                            hp.sleep(0.3)
                            reference_input.send_keys(lta_reference_format4)
                            print(f"      ✓ Référence Format 4 saisie: {lta_reference_format4}")
                            hp.sleep(0.5)

                            # Re-valider avec protection anti-interception
                            max_retries = 3
                            for attempt in range(max_retries):
                                try:
                                    wait.until(
                                        EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                                    )
                                    hp.sleep(0.5)

                                    valider_ref_btn = wait.until(
                                        EC.element_to_be_clickable((By.ID, "mainTab:form1:confirmerRef"))
                                    )
                                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", valider_ref_btn)
                                    hp.sleep(0.5)
                                    valider_ref_btn.click()
                                    print("      ✓ Bouton 'Valider' re-cliqué")
                                    hp.sleep(3)
                                    break
                                except Exception as retry_e:
                                    if attempt < max_retries - 1:
                                        print(f"      ⏳ Retry {attempt + 1}/{max_retries}...")
                                        hp.sleep(2)
                                    else:
                                        raise retry_e

                            # Vérifier résultat Format 4
                            hp.sleep(1)
                            error_msg_retry4 = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail")
                            if not error_msg_retry4 or len(error_msg_retry4) == 0:
                                error_msg_retry4 = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")

                            if error_msg_retry4 and len(error_msg_retry4) > 0:
                                error_text_retry4 = error_msg_retry4[0].text.strip()
                                print(f"      ❌ Format 4 aussi rejeté: {error_text_retry4}")

                                # Tous les formats ont échoué - créer fichier log
                                lta_name = os.path.basename(lta_folder_path)
                                parent_dir = os.path.dirname(lta_folder_path)
                                lta_name_with_underscore = lta_name.replace(" ", "_")
                                error_log_filename = f"error-creating-ds-depotage-{lta_name_with_underscore}.log"
                                error_log_filepath = os.path.join(parent_dir, error_log_filename)

                                from datetime import datetime
                                current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                                with open(error_log_filepath, 'w', encoding='utf-8') as f:
                                    f.write(f"ERREUR - Création Etat de Dépotage - Phase 1\n")
                                    f.write(f"=" * 70 + "\n\n")
                                    f.write(f"LTA: {lta_name}\n")
                                    f.write(f"Date: {current_datetime}\n")
                                    f.write(f"Étape: Validation de la référence LTA\n\n")
                                    f.write(f"TENTATIVES:\n")
                                    f.write(f"1. Format avec /1: {lta_reference_format1}\n")
                                    f.write(f"   Erreur: {error_text}\n\n")
                                    f.write(f"2. Format sans tirets: {lta_reference_format2}\n")
                                    f.write(f"   Erreur: {error_text_retry2}\n\n")
                                    f.write(f"3. Format avec tirets, sans /1: {lta_reference_format3}\n")
                                    f.write(f"   Erreur: {error_text_retry3}\n\n")
                                    f.write(f"4. Format avec tirets, avec / final: {lta_reference_format4}\n")
                                    f.write(f"   Erreur: {error_text_retry4}\n\n")
                                    f.write(f"RÉFÉRENCE BRUTE (PDF):\n")
                                    f.write(f"{lta_reference_raw}\n\n")
                                    f.write(f"DONNÉES DS MEAD:\n")
                                    f.write(f"- Série: {shipper_data['serie']}\n")
                                    f.write(f"- Clé: {shipper_data['cle']}\n")
                                    if shipper_data.get('loading_location'):
                                        f.write(f"- Lieu de chargement: {shipper_data['loading_location']}\n")
                                    f.write(f"\n")
                                    f.write(f"MESSAGE:\n")
                                    f.write(f"La référence LTA n'a pas pu être validée avec aucun des 4 formats.\n")
                                    f.write(f"Vérifiez que:\n")
                                    f.write(f"1. La référence LTA dans le nom du fichier PDF est correcte\n")
                                    f.write(f"2. Le lot existe bien dans le système BADR\n")
                                    f.write(f"3. Le lot n'est pas déjà dépoté\n\n")
                                    f.write(f"ACTIONS RECOMMANDÉES:\n")
                                    f.write(f"- Vérifier manuellement la référence sur BADR\n")
                                    f.write(f"- Corriger le nom du fichier PDF si nécessaire\n")
                                    f.write(f"- Créer l'Etat de Dépotage manuellement si l'erreur persiste\n")

                                print(f"      ✓ Fichier log créé: {error_log_filename}")

                                # Fermer l'erreur avant de sortir
                                try:
                                    close_btn = driver.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                                    close_btn.click()
                                    hp.sleep(0.5)
                                except:
                                    pass

                                # IMPORTANT: Retourner à l'accueil avant de sortir
                                print("\n      🏠 Retour à l'accueil après erreur...")
                                try:
                                    driver.switch_to.default_content()
                                    print("         ✓ Sorti de l'iframe")

                                    # Cliquer sur le bouton Accueil
                                    accueil_btn = WebDriverWait(driver, 10).until(
                                        EC.element_to_be_clickable((By.ID, "quitter"))
                                    )
                                    try:
                                        accueil_btn.click()
                                    except:
                                        driver.execute_script("arguments[0].click();", accueil_btn)
                                    print("         ✓ Bouton 'Accueil' cliqué")
                                    hp.sleep(3)
                                except Exception as nav_err:
                                    print(f"         ⚠️  Erreur navigation: {nav_err}")
                                    # Fallback: retour via l'application puis /badr/Login (jamais hab_index.xhtml en direct)
                                    try:
                                        badr_return_to_home(driver, label="Retour à l'accueil (secours)")
                                    except hp.BadrBlocked:
                                        raise
                                    except Exception as _sec_err:
                                        print(f"         ⚠️  Retour accueil secours: {_sec_err}")

                                return False
                            else:
                                print("      ✅ Format 4 accepté!")
                                error_detected = False
                        else:
                            print("      ✅ Format 3 accepté!")
                            error_detected = False
                    else:
                        print("      ✅ Format 2 accepté!")
                        error_detected = False
                else:
                    # Erreur non liée à la référence - créer aussi un log
                    print(f"      ❌ Erreur non gérée: {error_text}")
                    
                    lta_name = os.path.basename(lta_folder_path)
                    parent_dir = os.path.dirname(lta_folder_path)
                    lta_name_with_underscore = lta_name.replace(" ", "_")
                    error_log_filename = f"error-creating-ds-depotage-{lta_name_with_underscore}.log"
                    error_log_filepath = os.path.join(parent_dir, error_log_filename)
                    
                    from datetime import datetime
                    current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    
                    with open(error_log_filepath, 'w', encoding='utf-8') as f:
                        f.write(f"ERREUR - Création Etat de Dépotage - Phase 1\n")
                        f.write(f"=" * 70 + "\n\n")
                        f.write(f"LTA: {lta_name}\n")
                        f.write(f"Date: {current_datetime}\n")
                        f.write(f"Étape: Validation de l'Etat de Dépotage\n\n")
                        f.write(f"ERREUR SYSTÈME:\n")
                        f.write(f"{error_text}\n\n")
                        f.write(f"FORMAT RÉFÉRENCE UTILISÉ:\n")
                        f.write(f"Format 1: {lta_reference_format1}\n\n")
                        f.write(f"DONNÉES DS MEAD:\n")
                        f.write(f"- Série: {shipper_data['serie']}\n")
                        f.write(f"- Clé: {shipper_data['cle']}\n")
                        if shipper_data.get('loading_location'):
                            f.write(f"- Lieu de chargement: {shipper_data['loading_location']}\n")
                        f.write(f"\n")
                        f.write(f"TYPE D'ERREUR:\n")
                        f.write(f"Erreur système non liée au format de référence.\n\n")
                        f.write(f"ACTIONS RECOMMANDÉES:\n")
                        f.write(f"- Vérifier les données saisies dans BADR\n")
                        f.write(f"- Consulter la documentation BADR pour ce code d'erreur\n")
                        f.write(f"- Créer l'Etat de Dépotage manuellement\n")
                    
                    print(f"      ✓ Fichier log créé: {error_log_filename}")
                    
                    # IMPORTANT: Retourner à l'accueil avant de sortir
                    print("\n      🏠 Retour à l'accueil après erreur...")
                    try:
                        driver.switch_to.default_content()
                        print("         ✓ Sorti de l'iframe")
                        
                        # Cliquer sur le bouton Accueil
                        accueil_btn = WebDriverWait(driver, 10).until(
                            EC.element_to_be_clickable((By.ID, "quitter"))
                        )
                        try:
                            accueil_btn.click()
                        except:
                            driver.execute_script("arguments[0].click();", accueil_btn)
                        print("         ✓ Bouton 'Accueil' cliqué")
                        hp.sleep(3)
                    except Exception as nav_err:
                        print(f"         ⚠️  Erreur navigation: {nav_err}")
                        # Fallback: retour via l'application puis /badr/Login (jamais hab_index.xhtml en direct)
                        try:
                            badr_return_to_home(driver, label="Retour à l'accueil (secours)")
                        except hp.BadrBlocked:
                            raise
                        except Exception as _sec_err:
                            print(f"         ⚠️  Retour accueil secours: {_sec_err}")
                    
                    return False
            
            # ED.3.4: Vérifier message de succès
            success_msg = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info-detail")
            
            if success_msg and len(success_msg) > 0:
                success_text = success_msg[0].text
                if "confirmées" in success_text.lower():
                    print(f"      ✓ Succès: {success_text}")
                else:
                    print(f"      ⚠️  Message inattendu: {success_text}")
            
            # Si aucune erreur n'a été détectée, c'est bon
            if not error_detected:
                print("      ✓ Validation terminée avec succès")
                # Sauvegarder la référence LTA validée pour utilisation ultérieure (création lots)
                # IMPORTANT: Utiliser le format EXACT qui a été accepté par BADR
                # Si la référence contient /1 (ex: 112-00181440/1), on garde le /1
                # Si la référence ne contient pas de / (ex: 11200181440), on la garde telle quelle
                # Pour savoir quel format a été accepté, on vérifie quelle valeur est dans le champ
                try:
                    reference_input_value = driver.find_element(By.ID, "mainTab:form1:referenceLotID").get_attribute("value")
                    # Garder la référence EXACTE (avec /1 si présent)
                    lta_reference_clean = reference_input_value.strip()
                    # Si le Format 4 (avec "/" final) a été accepté, retirer le "/" final
                    # pour ne pas générer de références lot du type "235-96092754//1"
                    if lta_reference_clean.endswith('/'):
                        lta_reference_clean = lta_reference_clean.rstrip('/')
                    print(f"      📋 Référence validée à utiliser pour les lots: {lta_reference_clean}")
                    
                    # ED.3.5: Enregistrer la référence validée dans le fichier shipper (ligne 5)
                    try:
                        lta_name = os.path.basename(lta_folder_path)
                        parent_dir = os.path.dirname(lta_folder_path)
                        lta_name_with_underscore = lta_name.replace(" ", "_")
                        shipper_pattern = f"{lta_name_with_underscore}_*.txt"
                        shipper_files = glob.glob(os.path.join(parent_dir, shipper_pattern))
                        
                        if shipper_files:
                            shipper_file = shipper_files[0]
                            
                            # Lire le fichier actuel
                            with open(shipper_file, 'r', encoding='utf-8') as f:
                                lines = [line.rstrip('\n') for line in f.readlines()]
                            
                            # S'assurer qu'on a au moins 4 lignes (ou ajouter des lignes vides si nécessaire)
                            while len(lines) < 4:
                                lines.append("")
                            
                            # Ajouter ou remplacer la ligne 5 (index 4) avec la référence LTA validée
                            if len(lines) == 4:
                                lines.append(lta_reference_clean)
                            else:
                                lines[4] = lta_reference_clean
                            
                            # Réécrire le fichier
                            with open(shipper_file, 'w', encoding='utf-8') as f:
                                f.write('\n'.join(lines))
                            
                            print(f"      ✓ Référence LTA sauvegardée dans {os.path.basename(shipper_file)} (ligne 5)")
                            print(f"         Ligne 5: {lta_reference_clean}")
                        else:
                            print(f"      ⚠️  Fichier shipper introuvable pour sauvegarde: {shipper_pattern}")
                    
                    except Exception as e:
                        print(f"      ⚠️  Erreur sauvegarde référence LTA dans shipper: {e}")
                        # Continuer quand même
                    
                except:
                    # Fallback: utiliser le format 1 COMPLET (avec /1 si présent)
                    lta_reference_clean = lta_reference_format1
            else:
                print("      ❌ Erreur non résolue détectée")
                driver.switch_to.default_content()
                return_to_home_after_error(driver)
                return False
            
        except Exception as e:
            print(f"      ⚠️  Erreur lors de la vérification des messages: {e}")
        
        # ==================================================================
        # ÉTAPE ED.4: Naviguer vers l'onglet "Quantités"
        # ==================================================================
        print("\n   📊 Navigation vers l'onglet Quantités...")
        
        # ED.4.1: Fermer tous les messages (erreur et info) avant navigation
        try:
            # Fermer les messages d'erreur
            close_btns = driver.find_elements(By.CSS_SELECTOR, "a.ui-messages-close")
            for btn in close_btns:
                try:
                    btn.click()
                    hp.sleep(0.3)
                except:
                    pass
            
            # Fermer aussi les messages d'info qui peuvent intercepter le clic
            info_messages = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info")
            for msg in info_messages:
                try:
                    close_btn = msg.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                    close_btn.click()
                    hp.sleep(0.3)
                except:
                    # Si pas de bouton close, essayer de cliquer directement sur le message pour le masquer
                    try:
                        driver.execute_script("arguments[0].style.display = 'none';", msg)
                    except:
                        pass
            
            # Attendre que les messages disparaissent
            hp.sleep(0.5)
            
            # Vérifier qu'il n'y a plus de messages visibles qui bloquent
            try:
                visible_messages = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info, div.ui-messages-error")
                for msg in visible_messages:
                    if msg.is_displayed():
                        try:
                            driver.execute_script("arguments[0].style.display = 'none';", msg)
                        except:
                            pass
            except:
                pass
        except:
            pass
        
        # ED.4.2: Attendre que le blocker UI disparaisse
        wait_for_ui_blocker_disappear(driver, timeout=10)
        hp.sleep(0.5)
        
        # ED.4.3: Cliquer sur l'onglet Quantités avec retry et JavaScript fallback
        max_retries = 3
        quantites_navigation_success = False
        
        for attempt in range(max_retries):
            try:
                if attempt > 0:
                    print(f"      🔄 Tentative {attempt + 1}/{max_retries}...")
                    hp.sleep(1)
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                else:
                    print(f"      🔄 Tentative {attempt + 1}/{max_retries} (méthode Selenium)...")
                
                print("      📍 Recherche de l'élément onglet Quantités...")
                quantites_tab = wait.until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "a[href='#mainTab:tab3']"))
                )
                print("      ✓ Élément trouvé")
                
                # Scroller pour s'assurer que l'élément est visible
                print("      📜 Scroll vers l'élément...")
                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", quantites_tab)
                hp.sleep(0.3)
                
                # Attendre que le blocker disparaisse avant de cliquer
                print("      ⏳ Attente du blocker UI...")
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Essayer clic normal puis JavaScript
                try:
                    print("      🖱️  Tentative clic Selenium standard...")
                    WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href='#mainTab:tab3']")))
                    quantites_tab.click()
                    print("      ✅ SUCCÈS: Onglet Quantités ouvert (méthode Selenium standard)")
                except Exception as click_err:
                    print(f"      ⚠️  Échec clic Selenium: {click_err}")
                    print("      🔄 Passage à la méthode JavaScript fallback...")
                    driver.execute_script("arguments[0].click();", quantites_tab)
                    print("      ✅ SUCCÈS: Onglet Quantités ouvert (méthode JavaScript fallback)")
                
                hp.sleep(2)
                
                # Attendre que le blocker disparaisse après le clic
                print("      ⏳ Attente du blocker UI après clic...")
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Vérifier que l'onglet est bien actif
                print("      🔍 Vérification que l'onglet est actif...")
                try:
                    active_tab = driver.find_element(By.CSS_SELECTOR, "li.ui-tabs-selected.ui-state-active a[href='#mainTab:tab3']")
                    if active_tab:
                        print("      ✅ Onglet Quantités confirmé actif (via sélecteur CSS)")
                        quantites_navigation_success = True
                        break
                except:
                    # Vérifier alternative: le panneau Quantités est visible
                    try:
                        quantites_panel = driver.find_element(By.ID, "mainTab:tab3")
                        if quantites_panel.is_displayed():
                            print("      ✅ Onglet Quantités confirmé actif (via panneau visible)")
                            quantites_navigation_success = True
                            break
                    except:
                        print("      ⚠️  Onglet non confirmé actif, retry...")
                        pass
                
            except Exception as e:
                if attempt < max_retries - 1:
                    print(f"      ❌ Tentative {attempt + 1}/{max_retries} échouée: {e}")
                    print(f"      🔄 Retry avec JavaScript direct...")
                    hp.sleep(1)
                    # Retry avec JavaScript
                    try:
                        quantites_tab = driver.find_element(By.CSS_SELECTOR, "a[href='#mainTab:tab3']")
                        driver.execute_script("arguments[0].click();", quantites_tab)
                        print("      ✅ SUCCÈS: Onglet Quantités ouvert (méthode JavaScript retry)")
                        hp.sleep(2)
                        wait_for_ui_blocker_disappear(driver, timeout=5)
                        quantites_navigation_success = True
                        break
                    except Exception as js_err:
                        print(f"      ❌ Échec JavaScript retry: {js_err}")
                        pass
                else:
                    # Last attempt failed
                    print(f"      ❌ Erreur navigation onglet Quantités après {max_retries} tentatives: {e}")
                    # Dernière tentative avec JavaScript direct
                    try:
                        print("      🔄 Dernière tentative avec JavaScript direct (querySelector)...")
                        driver.execute_script("""
                            var tab = document.querySelector('a[href="#mainTab:tab3"]');
                            if (tab) {
                                tab.click();
                            }
                        """)
                        print("      ✅ JavaScript querySelector exécuté")
                        hp.sleep(2)
                        wait_for_ui_blocker_disappear(driver, timeout=5)
                        # Vérifier si ça a marché
                        quantites_panel = driver.find_element(By.ID, "mainTab:tab3")
                        if quantites_panel.is_displayed():
                            print("      ✅ SUCCÈS: Onglet Quantités activé (méthode JavaScript querySelector)")
                            quantites_navigation_success = True
                        else:
                            print("      ❌ Échec: Panneau Quantités non visible après querySelector")
                            driver.switch_to.default_content()
                            return_to_home_after_error(driver)
                            return False
                    except Exception as final_err:
                        print(f"      ❌ Échec final JavaScript querySelector: {final_err}")
                        driver.switch_to.default_content()
                        return_to_home_after_error(driver)
                        return False
        
        if not quantites_navigation_success:
            print("      ❌ Échec navigation vers 'Quantités'")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE ED.5: Extraire les totaux depuis generated_excel
        # ==================================================================
        print("\n   📂 Extraction des totaux depuis generated_excel...")
        
        # ED.5.1: Trouver le fichier generated_excel
        # Utiliser la référence validée (lta_reference_clean)
        # Si le format validé est "235-94908726" (sans /1), on l'utilise tel quel
        # Si le format validé est "235-94908726/1", on enlève le /1
        ref_for_filename = lta_reference_clean.split('/')[0]  # Enlever le /1 si présent
        generated_excel_pattern = f"generated_excel - {ref_for_filename}.xlsx"
        generated_excel_path = None
        
        for file in os.listdir(lta_folder_path):
            if file.startswith("generated_excel") and file.endswith(".xlsx"):
                generated_excel_path = os.path.join(lta_folder_path, file)
                break
        
        if not generated_excel_path:
            print(f"      ❌ Fichier generated_excel non trouvé dans {lta_folder_path}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        print(f"      ✓ Fichier trouvé: {os.path.basename(generated_excel_path)}")
        
        # ED.5.2: Lire et extraire les totaux (avant "FOURNISSEUR")
        try:
            # Fermer le fichier Excel s'il est ouvert
            close_excel_file(generated_excel_path)
            
            wb = load_workbook(generated_excel_path, data_only=True)
            ws = wb['Summary']
            
            total_p = None
            total_p_brut = None
            
            for row in range(1, 20):
                cell_a = ws.cell(row=row, column=1).value
                
                if cell_a == "FOURNISSEUR":
                    break
                
                if cell_a == "P":
                    total_p = ws.cell(row=row, column=2).value
                elif cell_a == "P,BRUT":
                    total_p_brut = ws.cell(row=row, column=2).value
            
            wb.close()
            
            if total_p is None or total_p_brut is None:
                print("      ❌ Impossible de trouver les totaux P et P,BRUT")
                driver.switch_to.default_content()
                return_to_home_after_error(driver)
                return False
            
            # Convertir: P (contenants) = entier, P,BRUT (poids) = float
            total_p = int(float(total_p))  # Contenants = nombre entier (pas de décimales)
            total_p_brut = float(total_p_brut)  # Poids brut = garder les décimales (ex: 1419.50)
            
            print(f"      ✓ Total P (contenants): {total_p}")
            print(f"      ✓ Total P,BRUT (poids brut): {total_p_brut}")
            
        except Exception as e:
            print(f"      ❌ Erreur lecture generated_excel: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE ED.5.3: Validation - Vérifier somme des DUMs
        # ==================================================================
        print("\n   🔍 Validation des totaux (somme DUMs)...")
        
        try:
            # Fermer le fichier Excel s'il est ouvert
            close_excel_file(generated_excel_path)
            
            wb = load_workbook(generated_excel_path, data_only=True)
            ws = wb['Summary']
            
            calculated_p = 0  # Contenants = entier
            calculated_p_brut = 0.0  # Poids brut = float
            dum_details = []
            
            current_dum = None
            current_p = None
            current_p_brut = None
            
            # Increased limit to 500 rows to support 50+ DUMs (each DUM takes ~7 rows)
            for row in range(1, 500):
                cell_c = ws.cell(row=row, column=3).value
                cell_a = ws.cell(row=row, column=1).value
                cell_b = ws.cell(row=row, column=2).value
                
                # Détecter DUM
                if cell_c and isinstance(cell_c, str) and "DUM" in cell_c:
                    # Sauvegarder le DUM précédent
                    if current_dum and current_p is not None and current_p_brut is not None:
                        dum_details.append({
                            'dum': current_dum,
                            'p': current_p,
                            'p_brut': current_p_brut
                        })
                        calculated_p += current_p
                        calculated_p_brut += current_p_brut
                    
                    current_dum = cell_c.strip()
                    current_p = None
                    current_p_brut = None
                
                # Extraire P et P,BRUT
                if current_dum:
                    if cell_a == "P":
                        # P = nombre de contenants (entier)
                        current_p = int(float(cell_b)) if cell_b else 0
                    elif cell_a == "P,BRUT":
                        # P,BRUT = poids brut (garder les décimales)
                        current_p_brut = float(cell_b) if cell_b else 0.0
            
            # Ajouter le dernier DUM
            if current_dum and current_p is not None and current_p_brut is not None:
                dum_details.append({
                    'dum': current_dum,
                    'p': current_p,
                    'p_brut': current_p_brut
                })
                calculated_p += current_p
                calculated_p_brut += current_p_brut
            
            wb.close()
            
            print(f"      Totaux calculés: P={calculated_p}, P,BRUT={calculated_p_brut}")
            print(f"      Totaux déclarés: P={total_p}, P,BRUT={total_p_brut}")
            
            # Vérifier correspondance
            if calculated_p != total_p or calculated_p_brut != total_p_brut:
                print("      ❌ ERREUR: Les totaux ne correspondent pas!")
                
                # Créer fichier d'erreur
                lta_name = os.path.basename(lta_folder_path)
                error_filename = f"{lta_name}_ERROR.txt"
                error_filepath = os.path.join(os.path.dirname(lta_folder_path), error_filename)
                
                from datetime import datetime
                current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                
                with open(error_filepath, 'w', encoding='utf-8') as f:
                    f.write(f"ERREUR DE CALCUL - {lta_name}\n\n")
                    # Use lta_reference_clean if available, otherwise extract from filename
                    try:
                        lta_ref_for_error = lta_reference_clean.split('/')[0]
                    except NameError:
                        lta_ref_for_error = ref_for_filename
                    f.write(f"LTA: {lta_name} - {lta_ref_for_error}\n")
                    f.write(f"Date: {current_datetime}\n\n")
                    f.write("TOTAUX DÉCLARÉS:\n")
                    f.write(f"- P (Total): {total_p}\n")
                    f.write(f"- P,BRUT (Total): {total_p_brut}\n\n")
                    f.write("TOTAUX CALCULÉS:\n")
                    f.write(f"- P (Somme DUMs): {calculated_p}\n")
                    f.write(f"- P,BRUT (Somme DUMs): {calculated_p_brut}\n\n")
                    f.write("DÉTAIL PAR DUM:\n")
                    for dum in dum_details:
                        f.write(f"{dum['dum']}: P={dum['p']}, P,BRUT={dum['p_brut']}\n")
                    f.write("\nMESSAGE: Les totaux déclarés ne correspondent pas à la somme des DUMs.\n")
                    f.write("Veuillez vérifier le fichier generated_excel.\n")
                
                print(f"      ✓ Fichier d'erreur créé: {error_filename}")
                driver.switch_to.default_content()
                return_to_home_after_error(driver)
                return False
            
            print("      ✅ Validation réussie: Les totaux correspondent")
            
        except Exception as e:
            print(f"      ❌ Erreur lors de la validation: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE ED.6: Entrer le poids brut total avec retry robuste
        # ==================================================================
        print("\n   ⚖️  Saisie du poids brut total...")
        
        poids_brut_success = False
        for poids_attempt in range(5):
            try:
                if poids_attempt > 0:
                    print(f"      🔄 Tentative saisie poids brut {poids_attempt + 1}/5...")
                    hp.sleep(1)
                
                # Attendre que le blocker UI disparaisse
                wait_for_ui_blocker_disappear(driver, timeout=10)
                hp.sleep(0.5)
                
                # Localiser et vérifier l'élément
                poids_brut_input = wait.until(
                    EC.presence_of_element_located((By.ID, "mainTab:form3:poidsBrutTotal_IT_id_input"))
                )
                
                # Vérifier visibilité et interactivité
                if not poids_brut_input.is_displayed():
                    raise Exception("Champ poids brut non visible")
                if not poids_brut_input.is_enabled():
                    raise Exception("Champ poids brut non activé")
                
                # Scroll vers l'élément
                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", poids_brut_input)
                hp.sleep(0.3)
                
                # Attendre que le blocker disparaisse avant saisie
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Saisir la valeur
                poids_brut_input.clear()
                hp.sleep(0.2)
                poids_brut_input.send_keys(str(total_p_brut))
                
                # Vérifier que la valeur a été saisie
                entered_value = poids_brut_input.get_attribute("value")
                if entered_value and str(total_p_brut) in entered_value:
                    print(f"      ✓ Poids brut total saisi: {total_p_brut}")
                    poids_brut_success = True
                    hp.sleep(0.5)
                    break
                else:
                    if poids_attempt < 4:
                        print(f"      ⚠️  Valeur non confirmée, retry...")
                    continue
                    
            except Exception as e:
                if poids_attempt < 4:
                    error_str = str(e).lower()
                    if "not interactable" in error_str:
                        print(f"      ⚠️  Élément non interactable, attente blocker UI...")
                        try:
                            wait_for_ui_blocker_disappear(driver, timeout=10)
                            hp.sleep(1)
                        except:
                            pass
                    else:
                        print(f"      ⚠️  Tentative {poids_attempt + 1}/5 échouée: {e}")
                else:
                    print(f"      ❌ Erreur saisie poids brut après 5 tentatives: {e}")
                    print(f"      ⚠️  Passage au champ suivant...")
                    # Ne pas retourner à l'accueil, continuer avec les autres champs
                    break
        
        if not poids_brut_success:
            print("      ⚠️  ATTENTION: Poids brut peut ne pas être saisi correctement")
        
        # ==================================================================
        # ÉTAPE ED.7: Entrer le nombre total de contenants avec retry robuste
        # ==================================================================
        print("\n   📦 Saisie du nombre total de contenants...")
        
        contenants_success = False
        for cont_attempt in range(5):
            try:
                if cont_attempt > 0:
                    print(f"      🔄 Tentative saisie contenants {cont_attempt + 1}/5...")
                    hp.sleep(1)
                
                # Attendre que le blocker UI disparaisse
                wait_for_ui_blocker_disappear(driver, timeout=10)
                hp.sleep(0.5)
                
                # Localiser et vérifier l'élément
                nombre_contenants_input = wait.until(
                    EC.presence_of_element_located((By.ID, "mainTab:form3:nombreContenantTotal_IT_id"))
                )
                
                # Vérifier visibilité et interactivité
                if not nombre_contenants_input.is_displayed():
                    raise Exception("Champ contenants non visible")
                if not nombre_contenants_input.is_enabled():
                    raise Exception("Champ contenants non activé")
                
                # Scroll vers l'élément
                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", nombre_contenants_input)
                hp.sleep(0.3)
                
                # Attendre que le blocker disparaisse avant saisie
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Saisir la valeur
                nombre_contenants_input.clear()
                hp.sleep(0.2)
                nombre_contenants_input.send_keys(str(total_p))
                
                # Vérifier que la valeur a été saisie
                entered_value = nombre_contenants_input.get_attribute("value")
                if entered_value and str(total_p) in entered_value:
                    print(f"      ✓ Nombre de contenants saisi: {total_p}")
                    contenants_success = True
                    hp.sleep(0.5)
                    break
                else:
                    if cont_attempt < 4:
                        print(f"      ⚠️  Valeur non confirmée, retry...")
                    continue
                    
            except Exception as e:
                if cont_attempt < 4:
                    error_str = str(e).lower()
                    if "not interactable" in error_str:
                        print(f"      ⚠️  Élément non interactable, attente blocker UI...")
                        try:
                            wait_for_ui_blocker_disappear(driver, timeout=10)
                            hp.sleep(1)
                        except:
                            pass
                    else:
                        print(f"      ⚠️  Tentative {cont_attempt + 1}/5 échouée: {e}")
                else:
                    print(f"      ❌ Erreur saisie contenants après 5 tentatives: {e}")
                    print(f"      ⚠️  Passage à l'onglet suivant...")
                    # Ne pas retourner à l'accueil, continuer avec l'onglet LTA
                    break
        
        if not contenants_success:
            print("      ⚠️  ATTENTION: Nombre de contenants peut ne pas être saisi correctement")
        
        # ==================================================================
        # ÉTAPE ED.8: Naviguer vers l'onglet "LTA" avec retry
        # ==================================================================
        print("\n   📄 Navigation vers l'onglet LTA...")
        
        lta_navigation_success = False
        for lta_attempt in range(3):
            try:
                if lta_attempt > 0:
                    print(f"      🔄 Tentative navigation LTA {lta_attempt + 1}/3...")
                    hp.sleep(1)
                
                # Attendre que le blocker UI disparaisse
                wait_for_ui_blocker_disappear(driver, timeout=10)
                hp.sleep(0.5)
                
                # Clic sur l'onglet LTA
                lta_tab = wait.until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href='#mainTab:tab4']"))
                )
                
                # Scroll vers l'élément
                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", lta_tab)
                hp.sleep(0.3)
                
                # Attendre blocker avant clic
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Essayer clic Selenium puis JavaScript fallback
                try:
                    lta_tab.click()
                    print("      ✓ Onglet LTA ouvert (Selenium)")
                except:
                    # Fallback JavaScript
                    driver.execute_script("arguments[0].click();", lta_tab)
                    print("      ✓ Onglet LTA ouvert (JavaScript)")
                
                lta_navigation_success = True
                hp.sleep(2)
                break
                
            except Exception as e:
                if lta_attempt < 2:
                    print(f"      ⚠️  Tentative {lta_attempt + 1}/3 échouée: {e}")
                else:
                    print(f"      ❌ Erreur navigation onglet LTA après 3 tentatives: {e}")
                    print(f"      ⚠️  Tentative de continuer sans onglet LTA...")
                    # Ne pas retourner à l'accueil, tenter de continuer
                    break
        
        if not lta_navigation_success:
            print("      ⚠️  ATTENTION: Navigation vers LTA peut avoir échoué, continuation...")
        
        # ==================================================================
        # ÉTAPE ED.9-ED.12: Créer les lots pour chaque DUM
        # ==================================================================
        print("\n   📦 Création des lots pour chaque DUM...")
        
        # Lire les données des DUMs depuis generated_excel
        try:
            # Fermer le fichier Excel s'il est ouvert
            close_excel_file(generated_excel_path)
            
            wb = load_workbook(generated_excel_path, data_only=True)
            ws = wb['Summary']
            
            # Collecter tous les DUMs avec leurs données
            dum_lots_data = []
            current_dum = None
            current_p = None
            current_p_brut = None
            
            # Increased limit to 500 rows to support 50+ DUMs (each DUM takes ~7 rows)
            for row in range(1, 500):
                cell_c = ws.cell(row=row, column=3).value
                cell_a = ws.cell(row=row, column=1).value
                cell_b = ws.cell(row=row, column=2).value
                
                # Détecter DUM
                if cell_c and isinstance(cell_c, str) and "DUM" in cell_c:
                    # Sauvegarder le DUM précédent
                    if current_dum and current_p is not None and current_p_brut is not None:
                        dum_lots_data.append({
                            'dum_name': current_dum,
                            'p': current_p,
                            'p_brut': current_p_brut
                        })
                    
                    current_dum = cell_c.strip()
                    current_p = None
                    current_p_brut = None
                
                # Extraire P et P,BRUT
                if current_dum:
                    if cell_a == "P":
                        current_p = int(float(cell_b)) if cell_b else 0
                    elif cell_a == "P,BRUT":
                        current_p_brut = int(float(cell_b)) if cell_b else 0
            
            # Ajouter le dernier DUM
            if current_dum and current_p is not None and current_p_brut is not None:
                dum_lots_data.append({
                    'dum_name': current_dum,
                    'p': current_p,
                    'p_brut': current_p_brut
                })
            
            wb.close()
            
            print(f"      ✓ {len(dum_lots_data)} DUMs détectés pour création de lots")
            
            # GESTION SPÉCIALE: Si 1 seul DUM, créer 2 lots (BADR n'accepte pas 1 seul lot)
            if len(dum_lots_data) == 1:
                print(f"\n      ⚠️  DÉTECTION: 1 seul DUM - création de 2 lots pour conformité BADR")
                original_dum = dum_lots_data[0]
                
                # Diviser poids et contenants par 2
                p_half = original_dum['p'] // 2
                p_remaining = original_dum['p'] - p_half
                p_brut_half = original_dum['p_brut'] // 2
                p_brut_remaining = original_dum['p_brut'] - p_brut_half
                
                # Créer 2 lots
                dum_lots_data = [
                    {
                        'dum_name': f"{original_dum['dum_name']} (Lot 1/2)",
                        'p': p_half,
                        'p_brut': p_brut_half,
                        'is_split': True,
                        'split_index': 1
                    },
                    {
                        'dum_name': f"{original_dum['dum_name']} (Lot 2/2)",
                        'p': p_remaining,
                        'p_brut': p_brut_remaining,
                        'is_split': True,
                        'split_index': 2
                    }
                ]
                print(f"      ✓ Division: Lot 1 ({p_half} contenants, {p_brut_half} kg) + Lot 2 ({p_remaining} contenants, {p_brut_remaining} kg)")
            
        except Exception as e:
            print(f"      ❌ Erreur lecture DUMs depuis generated_excel: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        # Checkpoints: SAUVEGARDER tous les ED_CHECKPOINT_EVERY_LOTS lots (voir ed_lot_checkpoint)
        ckpt_key = "ED standard"
        ckpt_lots = ed_lots_for_checkpoint(
            dum_lots_data,
            lambda i, d: f"{lta_reference_clean}/{d['split_index'] if d.get('is_split') else i}")

        # Créer un lot pour chaque DUM - avec retry pour erreurs Selenium
        MAX_LOT_RETRIES = 3
        for dum_index, dum_data in enumerate(dum_lots_data, start=1):
            lot_creation_successful = False
            retry_attempt = 0
            reuse_current_lot_form = False
            
            while not lot_creation_successful and retry_attempt < MAX_LOT_RETRIES:
                if retry_attempt > 0:
                    print(f"\n   🔄 RETRY lot {dum_index} - Tentative {retry_attempt + 1}/{MAX_LOT_RETRIES}...")
                    hp.backoff_pause(retry_attempt, f"lot {dum_index}")
                # Référence du lot de CETTE tentative (None tant qu'elle n'est pas calculée):
                # utilisée par recover_ed_lot_form pour ne supprimer que ce lot-ci, jamais le précédent.
                lot_reference = None

                try:  # Outer try for entire lot creation with retry
                        print(f"\n   🔹 Création du lot {dum_index}/{len(dum_lots_data)} ({dum_data['dum_name']})...")
                        
                        # ==================================================================
                        # ÉTAPE ED.10.1: Cliquer sur "Nouveau" pour créer un lot
                        # ==================================================================
                        try:
                            nouveau_lot_btn = wait.until(
                                EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_lot')]"))
                            )
                            nouveau_lot_btn.click()
                            print(f"      ✓ Bouton 'Nouveau' lot cliqué")
                            hp.sleep(2)
                        except Exception as e:
                            print(f"      ❌ Erreur clic 'Nouveau' lot: {e}")
                            try:
                                driver.switch_to.default_content()
                            except:
                                pass
                            raise Exception("Lot creation error")
                        
                        # ==================================================================
                        # ÉTAPE ED.10.2: Remplir les informations d'en-tête du lot
                        # ==================================================================
                        
                        # ED.10.2a: Référence du lot (LTA ref + /N) - avec retry et robustesse
                        try:
                            # Construire la référence: ajouter /dum_index à la référence LTA validée
                            # Tous les cas: simplement ajouter /N à la fin
                            # 1. Si format "235-94908726/1" → "235-94908726/1/2" pour DUM 2
                            # 2. Si format "23594908726" → "23594908726/2" pour DUM 2
                            # 3. Si format "235-94908726" → "235-94908726/2" pour DUM 2
                            
                            # Toujours ajouter /N à la fin (ne jamais remplacer)
                            # Si lot splitté, utiliser split_index au lieu de dum_index
                            if dum_data.get('is_split', False):
                                lot_reference = f"{lta_reference_clean}/{dum_data['split_index']}"
                            else:
                                lot_reference = f"{lta_reference_clean}/{dum_index}"
                            
                            # Attendre que le blocker UI disparaisse après le clic "Nouveau"
                            wait_for_ui_blocker_disappear(driver, timeout=10)
                            hp.sleep(0.5)
                            
                            # Retry avec plusieurs tentatives pour saisir la référence
                            reference_entered = False
                            max_ref_attempts = 5
                            
                            for ref_attempt in range(max_ref_attempts):
                                try:
                                    if ref_attempt > 0:
                                        print(f"         🔄 Tentative saisie référence {ref_attempt + 1}/{max_ref_attempts}...")
                                        hp.sleep(1)
                                        wait_for_ui_blocker_disappear(driver, timeout=5)
                                    
                                    # Attendre que le champ soit présent ET interactable
                                    ref_lot_input = wait.until(
                                        EC.element_to_be_clickable((By.XPATH, "//input[contains(@name, 'referenceLot_IT_id')]"))
                                    )
                                    
                                    # Vérifier que le champ est visible et enabled
                                    if not ref_lot_input.is_displayed():
                                        raise Exception("Champ référence non visible")
                                    if not ref_lot_input.is_enabled():
                                        raise Exception("Champ référence non activé")
                                    
                                    # Scroll vers l'élément pour s'assurer qu'il est visible
                                    driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", ref_lot_input)
                                    hp.sleep(0.3)
                                    
                                    # Attendre que le blocker disparaisse avant de saisir
                                    wait_for_ui_blocker_disappear(driver, timeout=3)
                                    
                                    # Essayer de saisir avec Selenium
                                    try:
                                        ref_lot_input.clear()
                                        hp.sleep(0.2)
                                        ref_lot_input.send_keys(lot_reference)
                                        
                                        # Vérifier que la valeur a été saisie correctement
                                        entered_value = ref_lot_input.get_attribute("value")
                                        if entered_value and lot_reference in entered_value:
                                            print(f"      ✓ Référence lot: {lot_reference} (vérifiée)")
                                            reference_entered = True
                                            break
                                        else:
                                            print(f"         ⚠️  Valeur saisie incorrecte: '{entered_value}' au lieu de '{lot_reference}'")
                                            if ref_attempt < max_ref_attempts - 1:
                                                continue
                                    except Exception as selenium_err:
                                        if ref_attempt < max_ref_attempts - 1:
                                            print(f"         ⚠️  Saisie Selenium échouée: {selenium_err}")
                                            # Essayer avec JavaScript comme fallback
                                            try:
                                                driver.execute_script("""
                                                    var input = arguments[0];
                                                    input.value = arguments[1];
                                                    input.dispatchEvent(new Event('input', { bubbles: true }));
                                                    input.dispatchEvent(new Event('change', { bubbles: true }));
                                                """, ref_lot_input, lot_reference)
                                                
                                                # Vérifier la valeur
                                                entered_value = ref_lot_input.get_attribute("value")
                                                if entered_value and lot_reference in entered_value:
                                                    print(f"      ✓ Référence lot: {lot_reference} (via JavaScript)")
                                                    reference_entered = True
                                                    break
                                            except Exception as js_err:
                                                if ref_attempt < max_ref_attempts - 1:
                                                    print(f"         ⚠️  JavaScript fallback échoué: {js_err}")
                                                    continue
                                                else:
                                                    raise js_err
                                        else:
                                            raise selenium_err
                                            
                                except Exception as e:
                                    if ref_attempt < max_ref_attempts - 1:
                                        print(f"         ⚠️  Tentative {ref_attempt + 1} échouée: {e}")
                                        hp.sleep(1)
                                    else:
                                        print(f"      ❌ Erreur saisie référence lot après {max_ref_attempts} tentatives: {e}")
                                        raise
                            
                            if not reference_entered:
                                raise Exception(f"Impossible de saisir la référence après {max_ref_attempts} tentatives")
                            
                            hp.sleep(0.5)
                        except Exception as e:
                            print(f"      ❌ Erreur saisie référence lot: {e}")
                            try:
                                driver.switch_to.default_content()
                            except:
                                pass
                            raise Exception("Lot creation error")
                        
                        # ED.10.2b: Ligne dépotée (toujours 1)
                        try:
                            ligne_input = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'ligneDepotee_IT_id')]"))
                            )
                            ligne_input.clear()
                            ligne_input.send_keys("1")
                            print(f"      ✓ Ligne dépotée: 1")
                            hp.sleep(0.5)
                        except Exception as e:
                            print(f"      ❌ Erreur saisie ligne dépotée: {e}")
                            try:
                                driver.switch_to.default_content()
                            except:
                                pass
                            raise Exception("Lot creation error")
                        
                        # ED.10.2c: Sélectionner le radio button ICE (valeur 02)
                        try:
                            # Utiliser l'ID exact du radio button ICE (index 1, value 02)
                            ice_radio = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:detailLot:entete_section_form:radioChoixDestinataire:1"))
                            )
                            # Cliquer sur la div.ui-radiobutton-box associée
                            radio_box = driver.find_element(By.XPATH, "//input[@id='mainTab:detailLot:entete_section_form:radioChoixDestinataire:1']/parent::div/following-sibling::div[@class='ui-radiobutton-box ui-widget ui-corner-all ui-state-default']")
                            radio_box.click()
                            print(f"      ✓ Option ICE sélectionnée")
                            hp.sleep(2)  # Attendre que la page se stabilise après le clic
                        except Exception as e:
                            print(f"      ⚠️  Erreur sélection radio ICE (méthode 1): {e}")
                            # Méthode alternative: JavaScript
                            try:
                                print(f"      🔄 Tentative avec JavaScript...")
                                js_code = """
                                var radio = document.getElementById('mainTab:detailLot:entete_section_form:radioChoixDestinataire:1');
                                if (radio) {
                                    radio.checked = true;
                                    var event = new Event('change', { bubbles: true });
                                    radio.dispatchEvent(event);
                                }
                                """
                                driver.execute_script(js_code)
                                hp.sleep(2)  # Attendre que la page se stabilise
                                print(f"      ✓ Option ICE sélectionnée via JavaScript")
                            except Exception as e2:
                                print(f"      ❌ Erreur sélection radio ICE: {e2}")
                                try:
                                    driver.switch_to.default_content()
                                except:
                                    pass
                                raise Exception("Lot creation error")
                        
                        # Attendre que le blocker UI disparaisse après sélection ICE
                        try:
                            WebDriverWait(driver, 5).until(
                                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                            )
                            print(f"      ✓ Page stabilisée après sélection ICE")
                        except:
                            pass  # Pas de blocker, continuer
                        
                        # ED.10.2d: Numéro ICE (constant)
                        try:
                            # Re-chercher l'élément ICE pour éviter stale element
                            ice_input = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:detailLot:entete_section_form:id_ice"))
                            )
                            # Vérifier que l'élément est bien interactif
                            wait.until(EC.element_to_be_clickable((By.ID, "mainTab:detailLot:entete_section_form:id_ice")))
                            
                            ice_input.clear()
                            ice_input.send_keys("000230731000088")
                            print(f"      ✓ ICE: 000230731000088")
                            
                            # Unfocus l'input pour déclencher la validation (Tab ou clic ailleurs)
                            print(f"      ⏳ Déclenchement de la validation ICE...")
                            from selenium.webdriver.common.keys import Keys
                            ice_input.send_keys(Keys.TAB)  # Simuler Tab pour sortir du champ
                            hp.sleep(1)
                            
                            # Attendre que le système charge les informations ICE
                            print(f"      ⏳ Attente du chargement des informations ICE...")
                            hp.sleep(3)  # Le système charge les infos après saisie ICE
                            
                            # Attendre que le blocker UI disparaisse si présent
                            try:
                                WebDriverWait(driver, 5).until(
                                    EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                                )
                                print(f"      ✓ Informations ICE chargées")
                            except:
                                pass  # Pas de blocker, continuer
                                
                        except Exception as e:
                            print(f"      ❌ Erreur saisie ICE: {e}")
                            try:
                                driver.switch_to.default_content()
                            except:
                                pass
                            raise Exception("Lot creation error")
                        
                        # ==================================================================
                        # ÉTAPE ED.10.3: Valider l'en-tête du lot
                        # ==================================================================
                        try:
                            # Utiliser l'ID exact du bouton Valider
                            valider_lot_btn = wait.until(
                                EC.element_to_be_clickable((By.ID, "mainTab:detailLot:entete_section_form:btn_confirmer_lot"))
                            )
                            valider_lot_btn.click()
                            print(f"      ✓ En-tête lot validé")
                            
                            # Attendre que la validation soit traitée et que la page soit prête
                            # (sonde le défi F5 ASM toutes les ~0,5 s : sortie en ~1 s si défi)
                            print(f"      ⏳ Attente du traitement de la validation...")
                            _f5_wait_until = time.time() + 4.0
                            while time.time() < _f5_wait_until:
                                hp.sleep(0.5)
                                if _f5_challenge_probe(driver):
                                    raise Exception("Lot creation error")
                            
                            # Attendre que le blocker UI disparaisse si présent
                            try:
                                WebDriverWait(driver, 5).until(
                                    EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                                )
                                print(f"      ✓ Validation traitée")
                            except:
                                pass  # Pas de blocker, continuer
                            # Défi F5 ASM dans la réponse AJAX de « Valider » : le bouton
                            # « Nouveau » ligne ne sera jamais rendu → sortie immédiate du lot.
                            if _f5_challenge_probe(driver):
                                raise Exception("Lot creation error")
                            
                        except Exception as e:
                            print(f"      ❌ Erreur validation en-tête lot: {e}")
                            try:
                                driver.switch_to.default_content()
                            except:
                                pass
                            raise Exception("Lot creation error")
                        
                        # ==================================================================
                        # ÉTAPE ED.11.1: Cliquer sur "Nouveau" pour créer une ligne
                        # ==================================================================
                        try:
                            print(f"      🔍 Recherche du bouton 'Nouveau' ligne...")
                            nouveau_ligne_btn = wait.until(
                                EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_ligne')]"))
                            )
                            nouveau_ligne_btn.click()
                            print(f"      ✓ Bouton 'Nouveau' ligne cliqué")
                            hp.sleep(2)
                        except Exception as e:
                            print(f"      ❌ Erreur clic 'Nouveau' ligne: {e}")
                            print(f"      🔍 Tentative de recherche alternative...")
                            try:
                                # Méthode alternative: chercher par texte visible
                                nouveau_ligne_btn_alt = wait.until(
                                    EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Nouveau') or contains(@value, 'Nouveau')]"))
                                )
                                driver.execute_script("arguments[0].click();", nouveau_ligne_btn_alt)
                                print(f"      ✓ Bouton 'Nouveau' ligne cliqué (méthode alternative)")
                                hp.sleep(2)
                            except Exception as e2:
                                print(f"      ❌ Erreur clic 'Nouveau' ligne (alternative): {e2}")
                                try:
                                    driver.switch_to.default_content()
                                except:
                                    pass
                                raise Exception("Lot creation error")
                        
                        # ==================================================================
                        # ÉTAPE ED.11.2: Remplir le formulaire de ligne marchandise
                        # ==================================================================
                        
                        # Vérifier que les données du DUM sont valides avant de continuer
                        if not dum_data.get('p') or dum_data.get('p', 0) <= 0:
                            print(f"      ❌ ERREUR: Nombre de contenants invalide (P={dum_data.get('p', 0)})")
                            raise Exception("Lot creation error")
                        
                        if not dum_data.get('p_brut') or dum_data.get('p_brut', 0) <= 0:
                            print(f"      ❌ ERREUR: Poids brut invalide (P,BRUT={dum_data.get('p_brut', 0)})")
                            raise Exception("Lot creation error")
                        
                        print(f"      ✅ Données DUM validées: P={dum_data['p']}, P,BRUT={dum_data['p_brut']}")
                        
                        # ED.11.2a: Type Contenant (autocomplete "colis")
                        try:
                            type_contenant_input = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'typeContenantId_INPUT_input')]"))
                            )
                            type_contenant_input.clear()
                            type_contenant_input.send_keys("colis")
                            print(f"      ✓ Type contenant: colis (recherche...)")
                            hp.sleep(2)
                            
                            # Sélectionner la première suggestion "COLIS(216)"
                            colis_suggestion = wait.until(
                                EC.element_to_be_clickable((By.XPATH, "//li[contains(@data-item-label, 'COLIS(216)')]"))
                            )
                            colis_suggestion.click()
                            print(f"      ✓ COLIS(216) sélectionné")
                            hp.sleep(1)
                        except Exception as e:
                            print(f"      ❌ Erreur sélection type contenant: {e}")
                            try:
                                driver.switch_to.default_content()
                            except:
                                pass
                            raise Exception("Lot creation error")
                        
                        # ED.11.2b: Nombre de contenants (P du DUM) - avec vérification
                        from selenium.webdriver.common.keys import Keys
                        nbr_contenants_entered = False
                        for attempt in range(3):
                            try:
                                nbr_contenants_input = wait.until(
                                    EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'nbrContenants')]"))
                                )
                                
                                # Clear multiple times to ensure field is empty
                                nbr_contenants_input.clear()
                                hp.sleep(0.2)
                                nbr_contenants_input.send_keys(Keys.CONTROL + "a")
                                nbr_contenants_input.send_keys(Keys.DELETE)
                                hp.sleep(0.2)
                                
                                # Send the value
                                nbr_contenants_value = str(int(dum_data['p']))  # Ensure integer
                                nbr_contenants_input.send_keys(nbr_contenants_value)
                                hp.sleep(0.5)
                                
                                # Re-find element before verification to avoid stale element
                                nbr_contenants_input_verify = driver.find_element(By.XPATH, "//input[contains(@name, 'nbrContenants')]")
                                # Verify the value was entered correctly
                                entered_value = nbr_contenants_input_verify.get_attribute("value")
                                if entered_value and int(entered_value) == int(dum_data['p']):
                                    print(f"      ✓ Nombre contenants: {entered_value} (vérifié)")
                                    nbr_contenants_entered = True
                                    break
                                else:
                                    print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur entrée incorrecte ({entered_value} au lieu de {dum_data['p']})")
                                    if attempt < 2:
                                        hp.sleep(0.5)
                                        continue
                            except Exception as e:
                                if attempt < 2:
                                    print(f"      ⚠️  Tentative {attempt + 1}/3 échouée: {e}")
                                    if "stale element" in str(e).lower():
                                        print(f"      ℹ️  Stale element - retry saisie nombre contenants")
                                    hp.sleep(0.5)
                                else:
                                    print(f"      ❌ Erreur saisie nombre contenants après 3 tentatives: {e}")
                                    driver.switch_to.default_content()
                                    return_to_home_after_error(driver)
                                    raise Exception("Lot creation error")
                        
                        if not nbr_contenants_entered:
                            print(f"      ❌ Impossible de saisir le nombre de contenants correctement")
                            driver.switch_to.default_content()
                            return_to_home_after_error(driver)
                            raise Exception("Lot creation error")
                        
                        # ED.11.2c: Poids brut (P,BRUT du DUM) - avec vérification et gestion stale element
                        poids_brut_entered = False
                        for attempt in range(3):
                            try:
                                # Re-find element on each attempt to avoid stale element
                                poids_brut_input = wait.until(
                                    EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'poidBru_input')]"))
                                )
                                
                                # Wait for element to be interactable
                                wait_for_ui_blocker_disappear(driver, timeout=3)
                                hp.sleep(0.2)
                                
                                # Clear multiple times to ensure field is empty
                                poids_brut_input.clear()
                                hp.sleep(0.2)
                                poids_brut_input.send_keys(Keys.CONTROL + "a")
                                poids_brut_input.send_keys(Keys.DELETE)
                                hp.sleep(0.2)
                                
                                # Send the value (keep decimals)
                                poids_brut_value = str(float(dum_data['p_brut']))  # Ensure float
                                poids_brut_input.send_keys(poids_brut_value)
                                hp.sleep(0.5)
                                
                                # Re-find element before verification to avoid stale element
                                poids_brut_input_verify = driver.find_element(By.XPATH, "//input[contains(@name, 'poidBru_input')]")
                                entered_value = poids_brut_input_verify.get_attribute("value")
                                
                                if entered_value:
                                    try:
                                        entered_float = float(entered_value)
                                        expected_float = float(dum_data['p_brut'])
                                        if abs(entered_float - expected_float) < 0.01:  # Allow 0.01 difference
                                            print(f"      ✓ Poids brut: {entered_value} (vérifié)")
                                            poids_brut_entered = True
                                            break
                                        else:
                                            print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur entrée incorrecte ({entered_value} au lieu de {dum_data['p_brut']})")
                                            if attempt < 2:
                                                hp.sleep(0.5)
                                                continue
                                    except ValueError:
                                        print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur non numérique ({entered_value})")
                                        if attempt < 2:
                                            hp.sleep(0.5)
                                            continue
                                else:
                                    print(f"      ⚠️  Tentative {attempt + 1}/3: Champ vide après saisie")
                                    if attempt < 2:
                                        hp.sleep(0.5)
                                        continue
                            except Exception as e:
                                if attempt < 2:
                                    print(f"      ⚠️  Tentative {attempt + 1}/3 échouée: {e}")
                                    # Check if stale element - don't fail immediately
                                    if "stale element" in str(e).lower():
                                        print(f"      ℹ️  Stale element détecté - retry saisie poids brut")
                                    hp.sleep(0.5)
                                else:
                                    print(f"      ❌ Erreur saisie poids brut après 3 tentatives: {e}")
                                    # Don't go to accueil, let outer retry handle it
                                    raise Exception("Field entry error")
                        
                        if not poids_brut_entered:
                            print(f"      ❌ Impossible de saisir le poids brut correctement après 3 tentatives")
                            # Don't go to accueil, let outer retry handle it
                            raise Exception("Field entry error")
                        
                        # ED.11.2d: Marque (référence LTA validée)
                        try:
                            marque_textarea = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//textarea[contains(@name, 'marqueLib')]"))
                            )
                            marque_textarea.clear()
                            marque_textarea.send_keys(lta_reference_clean)
                            print(f"      ✓ Marque: {lta_reference_clean}")
                            hp.sleep(0.5)
                        except Exception as e:
                            print(f"      ❌ Erreur saisie marque: {e}")
                            raise Exception("Field entry error")
                        
                        # ED.11.2e: Nature marchandise (constant)
                        try:
                            nature_textarea = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//textarea[contains(@name, 'marchand')]"))
                            )
                            nature_textarea.clear()
                            nature_textarea.send_keys("courrier e-commerce")
                            print(f"      ✓ Nature marchandise: courrier e-commerce")
                            hp.sleep(0.5)
                        except Exception as e:
                            print(f"      ❌ Erreur saisie nature marchandise: {e}")
                            raise Exception("Field entry error")
                        
                        # ED.11.2f: Saisir le code NGP avec retry et stale element handling
                        ngp_entered = False
                        for ngp_attempt in range(3):
                            try:
                                if ngp_attempt > 0:
                                    print(f"      🔄 Tentative NGP {ngp_attempt + 1}/3...")
                                    hp.sleep(0.5)
                                
                                # Re-find element on each attempt to avoid stale element
                                ngp_input = wait.until(
                                    EC.presence_of_element_located((By.XPATH, "//input[contains(@name, ':ngp') and @type='text']"))
                                )
                                ngp_input.clear()
                                hp.sleep(0.2)
                                ngp_input.send_keys("9999")
                                
                                if ngp_attempt == 0:
                                    print(f"      ✓ Code NGP: 9999")
                                ngp_entered = True
                                hp.sleep(0.5)
                                break
                            except Exception as e:
                                if ngp_attempt < 2:
                                    print(f"      ⚠️  Tentative {ngp_attempt + 1}/3 échouée: {e}")
                                    if "stale element" in str(e).lower():
                                        print(f"      ℹ️  Stale element - retry saisie NGP")
                                else:
                                    print(f"      ❌ Erreur saisie NGP après 3 tentatives: {e}")
                                    raise Exception("Field entry error")
                        
                        if not ngp_entered:
                            print(f"      ❌ Impossible de saisir le code NGP")
                            raise Exception("Field entry error")
                        
                        # ED.11.2g: Ajouter le code NGP (bouton >>) avec retry et gestion blocker UI
                        ngp_added = False
                        for add_attempt in range(3):
                            try:
                                if add_attempt > 0:
                                    print(f"      🔄 Tentative ajout NGP {add_attempt + 1}/3...")
                                    hp.sleep(0.5)
                                
                                # Attendre que le blocker UI disparaisse AVANT de cliquer
                                wait_for_ui_blocker_disappear(driver, timeout=10)
                                hp.sleep(0.3)
                                
                                # Re-find button on each attempt to avoid stale element
                                add_ngp_btn = wait.until(
                                    EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_add_ngp')]"))
                                )
                                
                                # Scroll into view pour s'assurer visibilité
                                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", add_ngp_btn)
                                hp.sleep(0.2)
                                
                                # Double-check blocker avant clic
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                
                                add_ngp_btn.click()
                                
                                if add_attempt == 0:
                                    print(f"      ✓ Code NGP ajouté")
                                ngp_added = True
                                hp.sleep(1)
                                break
                            except Exception as e:
                                error_str = str(e).lower()
                                if add_attempt < 2:
                                    if "intercepted" in error_str or "blocker" in error_str:
                                        print(f"      ⚠️  Blocker UI détecté: {e}")
                                        print(f"      🔄 Attente disparition blocker...")
                                        try:
                                            wait_for_ui_blocker_disappear(driver, timeout=10)
                                            hp.sleep(1)
                                        except:
                                            pass
                                    elif "stale element" in error_str:
                                        print(f"      ℹ️  Stale element - retry ajout NGP")
                                    else:
                                        print(f"      ⚠️  Tentative {add_attempt + 1}/3 échouée: {e}")
                                else:
                                    print(f"      ❌ Erreur ajout NGP après 3 tentatives: {e}")
                                    raise Exception("Field entry error")
                        
                        if not ngp_added:
                            print(f"      ❌ Impossible d'ajouter le code NGP")
                            raise Exception("Field entry error")
                        
                        # ==================================================================
                        # ÉTAPE ED.11.2h: Vérification finale avant validation avec retry
                        # ==================================================================
                        print(f"      🔍 Vérification finale des champs avant validation...")
                        fields_valid = False
                        for verify_attempt in range(3):
                            try:
                                # Vérifier nombre de contenants
                                nbr_contenants_final = wait.until(
                                    EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'nbrContenants')]"))
                                )
                                nbr_contenants_value_final = nbr_contenants_final.get_attribute("value")
                                
                                if not nbr_contenants_value_final or int(nbr_contenants_value_final) == 0:
                                    if verify_attempt < 2:
                                        print(f"      ⚠️  Tentative {verify_attempt + 1}/3: Nombre de contenants = 0, re-remplissage...")
                                        # Refill the field
                                        nbr_contenants_final.clear()
                                        hp.sleep(0.2)
                                        nbr_contenants_final.send_keys(Keys.CONTROL + "a")
                                        nbr_contenants_final.send_keys(Keys.DELETE)
                                        hp.sleep(0.2)
                                        nbr_contenants_final.send_keys(str(int(dum_data['p'])))
                                        hp.sleep(0.5)
                                        continue
                                    else:
                                        print(f"      ❌ ERREUR CRITIQUE: Nombre de contenants = 0 après 3 tentatives!")
                                        raise Exception("Empty field after retries")
                                
                                print(f"      ✓ Nombre contenants vérifié: {nbr_contenants_value_final}")
                                
                                # Vérifier poids brut
                                poids_brut_final = wait.until(
                                    EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'poidBru_input')]"))
                                )
                                poids_brut_value_final = poids_brut_final.get_attribute("value")
                                
                                if not poids_brut_value_final or float(poids_brut_value_final) == 0:
                                    if verify_attempt < 2:
                                        print(f"      ⚠️  Tentative {verify_attempt + 1}/3: Poids brut = 0, re-remplissage...")
                                        # Refill the field
                                        poids_brut_final.clear()
                                        hp.sleep(0.2)
                                        poids_brut_final.send_keys(Keys.CONTROL + "a")
                                        poids_brut_final.send_keys(Keys.DELETE)
                                        hp.sleep(0.2)
                                        poids_brut_final.send_keys(str(float(dum_data['p_brut'])))
                                        hp.sleep(0.5)
                                        continue
                                    else:
                                        print(f"      ❌ ERREUR CRITIQUE: Poids brut = 0 après 3 tentatives!")
                                        raise Exception("Empty field after retries")
                                
                                print(f"      ✓ Poids brut vérifié: {poids_brut_value_final}")
                                print(f"      ✅ Tous les champs critiques sont remplis correctement")
                                fields_valid = True
                                break
                                
                            except Exception as e:
                                if verify_attempt < 2:
                                    print(f"      ⚠️  Tentative {verify_attempt + 1}/3 échouée: {e}")
                                    hp.sleep(0.5)
                                else:
                                    print(f"      ❌ Erreur vérification finale après 3 tentatives: {e}")
                                    raise
                        
                        if not fields_valid:
                            print(f"      ❌ Impossible de valider les champs après 3 tentatives")
                            raise Exception("Field validation error")
                        
                        hp.sleep(0.5)
                        
                        # ==================================================================
                        # ÉTAPE ED.11.3: Valider la ligne marchandise
                        # ==================================================================
                        print(f"      🔄 Validation de la ligne marchandise...")
                        ligne_validated = False
                        
                        for val_attempt in range(3):
                            try:
                                if val_attempt > 0:
                                    print(f"         🔄 Tentative validation {val_attempt + 1}/3...")
                                    hp.sleep(1)
                                
                                # Attendre que le blocker UI disparaisse
                                wait_for_ui_blocker_disappear(driver, timeout=10)
                                hp.sleep(0.5)
                                
                                # Re-chercher le bouton à chaque tentative (évite stale element)
                                valider_ligne_btn = wait.until(
                                    EC.presence_of_element_located((By.XPATH, "//button[contains(@name, 'btn_confirmer_ligne')]"))
                                )
                                
                                # Scroll into view
                                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", valider_ligne_btn)
                                hp.sleep(0.3)
                                
                                # Attendre que le blocker disparaisse avant de cliquer
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                
                                # Essayer clic normal puis JavaScript
                                try:
                                    if val_attempt == 0:
                                        print(f"         🖱️  Tentative clic Selenium standard...")
                                    WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_confirmer_ligne')]")))
                                    # Re-find button before click to avoid stale element
                                    fresh_btn = driver.find_element(By.XPATH, "//button[contains(@name, 'btn_confirmer_ligne')]")
                                    fresh_btn.click()
                                    print(f"         ✅ SUCCÈS: Ligne validée (méthode Selenium, tentative {val_attempt + 1})")
                                    ligne_validated = True
                                    break
                                except Exception as click_err:
                                    if val_attempt < 2:
                                        print(f"         ⚠️  Clic Selenium échoué: {click_err}")
                                        print(f"         🔄 Passage à JavaScript fallback...")
                                    # Re-find for JavaScript click too
                                    fresh_btn_js = driver.find_element(By.XPATH, "//button[contains(@name, 'btn_confirmer_ligne')]")
                                    driver.execute_script("arguments[0].click();", fresh_btn_js)
                                    print(f"         ✅ SUCCÈS: Ligne validée (méthode JavaScript, tentative {val_attempt + 1})")
                                    ligne_validated = True
                                    break
                                
                            except Exception as e:
                                if val_attempt < 2:
                                    print(f"         ❌ Tentative {val_attempt + 1} échouée: {e}")
                                    # Check if stale element - if so, just retry without going home
                                    if "stale element" in str(e).lower():
                                        print(f"         ℹ️  Stale element détecté - retry sans quitter formulaire")
                                else:
                                    print(f"         ❌ Erreur validation ligne après 3 tentatives: {e}")
                        
                        if not ligne_validated:
                            print(f"      ❌ Impossible de valider la ligne marchandise après 3 tentatives")
                            # Don't go to accueil, let outer retry handle it
                            raise Exception("Validation failed after retries")
                        
                        # Attendre que le blocker disparaisse après validation
                        wait_for_ui_blocker_disappear(driver, timeout=10)
                        hp.sleep(2)

                        # Relire la ligne enregistrée: BADR l'a parfois gardée vide (0 contenant,
                        # 0 kg, sans NGP) alors que le formulaire était rempli → correction sur place.
                        if not ensure_lot_line_saved(driver, dum_data['p'], dum_data['p_brut'], lta_reference_clean):
                            raise Exception("Ligne lot non enregistrée correctement")
                        
                        print(f"   ✅ Lot {dum_index} créé avec succès!")
                        lot_creation_successful = True  # Mark success - exit while loop
                        
                except Exception as lot_error:
                    # Défi JS F5 ASM détecté pendant la saisie du lot (réponse AJAX = page « Please
                    # enable JavaScript… » → voile BlockUI coincé) : retenter le MÊME lot sur cette
                    # page ne peut pas aboutir. On sort tout de suite — l'appelant recharge la page
                    # (script TSPD) puis reprend l'ED au checkpoint.
                    if _f5_abort_lot(dum_index):
                        return False
                    # Error occurred during lot creation
                    retry_attempt += 1
                    
                    error_message = str(lot_error)
                    error_message_lower = error_message.lower()
                    
                    # Categorize the error type
                    is_field_error = "Field entry error" in error_message or "Field validation error" in error_message or "Empty field" in error_message
                    is_validation_error = "Validation failed" in error_message
                    is_selenium_error_bool = is_selenium_error(lot_error)
                    is_blocker_error = "intercepted" in error_message_lower or "blocker" in error_message_lower or "would receive the click" in error_message_lower
                    
                    # Decision: Should we retry?
                    if retry_attempt < MAX_LOT_RETRIES:
                        # Determine recovery strategy based on error type
                        if is_blocker_error:
                            print(f"      ⚠️ Erreur blocker UI détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - En attente disparition blocker...")
                            # Wait for blocker to disappear and retry lot creation from scratch
                            try:
                                wait_for_ui_blocker_disappear(driver, timeout=10)
                                hp.sleep(2)
                            except:
                                pass
                            # Le lot sera recréé automatiquement (clic "Nouveau" dans le while loop)
                            continue  # Retry the lot in while loop
                            
                        elif is_field_error:
                            print(f"      ⚠️ Erreur champ détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - Le lot sera recréé...")
                            # Wait for stability
                            try:
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                hp.sleep(1)
                            except:
                                pass
                            # Le lot sera recréé automatiquement (clic "Nouveau" dans le while loop)
                            continue  # Retry the lot in while loop
                            
                        elif is_validation_error:
                            print(f"      ⚠️ Erreur validation détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - Le lot sera recréé...")
                            try:
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                hp.sleep(1)
                            except:
                                pass
                            # Le lot sera recréé automatiquement (clic "Nouveau" dans le while loop)
                            continue  # Retry the lot in while loop
                            
                        elif is_selenium_error_bool:
                            print(f"      ⚠️ Erreur Selenium détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - même déclaration, sans refresh...")
                            # PAS de driver.refresh(): BADR perd la déclaration et revient à l'accueil.
                            recover_ed_lot_form(driver, wait, lot_reference)
                            if _f5_abort_lot(dum_index):
                                return False
                            # Le lot sera recréé automatiquement (clic "Nouveau" dans le while loop)
                            continue  # Retry the lot in while loop
                        else:
                            # Unknown error type - same recovery, on the same declaration
                            print(f"      ⚠️ Erreur inconnue: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - même déclaration, sans refresh...")
                            recover_ed_lot_form(driver, wait, lot_reference)
                            if _f5_abort_lot(dum_index):
                                return False
                            # Le lot sera recréé automatiquement (clic "Nouveau" dans le while loop)
                            continue  # Retry the lot in while loop
                    else:
                        # Max retries reached
                        print(f"      ❌ Échec après {MAX_LOT_RETRIES} tentatives pour lot {dum_index}")
                        print(f"      Dernière erreur: {error_message}")
                        return_to_home_after_error(driver)
                        return False

            # Checkpoint tous les N lots: SAUVEGARDER, noter la référence, revenir à l'onglet LTA
            if ed_checkpoint_due(dum_index, len(dum_lots_data)):
                if not ed_lot_checkpoint(driver, wait, lta_folder_path, ckpt_key,
                                         ckpt_lots[:dum_index], ckpt_lots[dum_index:], lta_reference_clean,
                                         search_ds=(shipper_data['serie'], shipper_data['cle'])):
                    driver.switch_to.default_content()
                    return_to_home_after_error(driver)
                    return False

        # ==================================================================
        # FIN - Tous les lots créés
        # ==================================================================
        print(f"\n   ✅ Tous les lots ({len(dum_lots_data)}) créés avec succès!")
        print("      Etat de Dépotage - Onglet LTA complété")
        
        # ==================================================================
        # ÉTAPE ED.13: Sauvegarder l'Etat de Dépotage
        # ==================================================================
        print("\n   💾 Sauvegarde de l'Etat de Dépotage...")
        
        try:
            # ED.13.1: Cliquer sur "SAUVEGARDER" (menu item)
            # Stratégie robuste: chercher par texte puis par ID si échoue
            try:
                sauvegarder_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'ui-menuitem-link')]//span[text()='SAUVEGARDER']/parent::a"))
                )
                sauvegarder_link.click()
                print("      ✓ Bouton 'SAUVEGARDER' cliqué")
            except:
                # Fallback: par ID
                sauvegarder_link = wait.until(
                    EC.element_to_be_clickable((By.ID, "secure_174"))
                )
                sauvegarder_link.click()
                print("      ✓ Bouton 'SAUVEGARDER' cliqué (via ID)")
            ED_SAVE_CLICKED['value'] = True  # un ED est désormais enregistré dans BADR

            hp.sleep(3)  # Attendre la sauvegarde
            print("      ✓ Etat de Dépotage sauvegardé")
            
        except Exception as e:
            print(f"      ❌ Erreur sauvegarde: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        # ED.13.2: Extraire la référence "sauvegardée" (avant validation)
        # Cette référence sera utilisée en cas d'échec de validation
        sauvegarde_reference = None
        try:
            hp.sleep(2)  # Attendre que la référence s'affiche
            
            # Chercher la table de référence
            reference_table = driver.find_element(By.CSS_SELECTOR, "table.reference")
            
            # Extraire les cellules de la deuxième ligne (index 1)
            rows = reference_table.find_elements(By.TAG_NAME, "tr")
            if len(rows) >= 2:
                data_row = rows[1]
                cells = data_row.find_elements(By.TAG_NAME, "td")
                
                if len(cells) >= 5:
                    # Extraire Série (colonne 4, index 3) et Clé (colonne 5, index 4)
                    serie_value = cells[3].text.strip()
                    cle_value = cells[4].text.strip()
                    
                    # Enlever les zéros initiaux de la série
                    serie_clean = str(int(serie_value)) if serie_value.isdigit() else serie_value
                    
                    # Combiner: [Série][Clé]
                    sauvegarde_reference = f"{serie_clean}{cle_value}"
                    
                    print(f"      ✓ Référence sauvegardée extraite: {sauvegarde_reference}")
                    print(f"         (Série={serie_value} → {serie_clean}, Clé={cle_value})")
        except Exception as e:
            print(f"      ⚠️  Impossible d'extraire la référence sauvegardée: {e}")
            print(f"         (Continuera avec extraction après validation)")
            # Continuer quand même - on essaiera après validation
        record_ed_checkpoint(
            lta_folder_path, ckpt_key, "tous les lots sauvegardés — validation en cours",
            ckpt_lots, [],
            {'serie': None, 'cle': None, 'reference': sauvegarde_reference} if sauvegarde_reference else None,
            lta_reference_clean, search_ds=(shipper_data['serie'], shipper_data['cle']))

        # ==================================================================
        # ÉTAPE ED.14: Valider l'Etat de Dépotage
        # ==================================================================
        print("\n   ✅ Validation de l'Etat de Dépotage...")
        
        try:
            # ED.14.1: Cliquer sur "VALIDER" (menu item)
            try:
                valider_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'ui-menuitem-link')]//span[text()='VALIDER']/parent::a"))
                )
                valider_link.click()
                print("      ✓ Bouton 'VALIDER' cliqué")
            except:
                # Fallback: par ID
                valider_link = wait.until(
                    EC.element_to_be_clickable((By.ID, "secure_176"))
                )
                valider_link.click()
                print("      ✓ Bouton 'VALIDER' cliqué (via ID)")
            
            hp.sleep(4)  # Attendre la validation
            
        except Exception as e:
            print(f"      ❌ Erreur validation: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE ED.15: Vérifier la réponse de validation
        # ==================================================================
        print("\n   🔍 Vérification du résultat de validation...")
        
        # ED.15.1: Chercher messages d'erreur
        try:
            hp.sleep(2)  # Attendre que les messages s'affichent
            
            error_detected = False
            error_message = ""
            
            # Chercher container d'erreur
            error_containers = driver.find_elements(By.ID, "msg-error")
            if not error_containers:
                error_containers = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error")
            
            if error_containers and len(error_containers) > 0:
                # Chercher le détail de l'erreur
                error_details = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                if error_details and len(error_details) > 0:
                    error_message = error_details[0].text.strip()
                    error_detected = True
                    print(f"      ❌ Erreur détectée: {error_message}")

            # ED.15.1b: Ligne(s) de lot mal enregistrée(s) (ex. "Lot numéro [10] - Ligne lot
            # numéro : [1] : NGP non renseigné") → corriger dans CE MÊME ED puis revalider.
            if error_detected:
                error_texts = read_ed_error_texts(driver) or [error_message]
                if parse_lot_line_errors(error_texts):
                    expected_lots = [
                        {'reference': f"{lta_reference_clean}/{d['split_index'] if d.get('is_split') else i}",
                         'p': d['p'], 'p_brut': d['p_brut']}
                        for i, d in enumerate(dum_lots_data, start=1)]
                    validated, remaining = repair_lot_errors_and_revalidate(
                        driver, wait, error_texts, expected_lots, lta_reference_clean)
                    if validated:
                        error_detected = False
                    elif remaining:
                        error_message = remaining[0]
            
            # ED.15.2: Si erreur, créer fichier d'erreur
            if error_detected:
                lta_name = os.path.basename(lta_folder_path)
                
                # ED.15.2.1: Détecter l'erreur de poids (E2800124)
                is_weight_mismatch = "E2800124" in error_message or "Echec au rapprochement" in error_message
                
                if is_weight_mismatch:
                    # Erreur de discordance de poids - LOG SPÉCIAL
                    error_filename = f"-----------error-weight-mismatch-{lta_name}.txt"
                    error_filepath = os.path.join(os.path.dirname(lta_folder_path), error_filename)
                    
                    from datetime import datetime
                    current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    
                    with open(error_filepath, 'w', encoding='utf-8') as f:
                        f.write(f"⚠️  ERREUR DE VALIDATION - DISCORDANCE DE POIDS\n")
                        f.write(f"{'='*70}\n\n")
                        f.write(f"LTA: {lta_name}\n")
                        f.write(f"Référence LTA: {lta_reference_clean}\n")
                        f.write(f"Date/Heure: {current_datetime}\n\n")
                        
                        f.write(f"TOTAUX DÉCLARÉS DANS LE CANEVAS LTA:\n")
                        f.write(f"  • Total P (Contenants): {total_p}\n")
                        f.write(f"  • Total P,BRUT (Poids brut): {total_p_brut}\n\n")
                        
                        # Ajouter la référence sauvegardée si disponible
                        if sauvegarde_reference:
                            f.write(f"RÉFÉRENCE DS SAUVEGARDÉE (non validée):\n")
                            f.write(f"  • Série: {sauvegarde_reference}\n\n")
                        
                        f.write(f"MESSAGE D'ERREUR SYSTÈME:\n")
                        f.write(f"{error_message}\n\n")
                        
                        f.write(f"{'='*70}\n")
                        f.write(f"EXPLICATION:\n")
                        f.write(f"Le document DS (Etat de Dépotage) envoyé par Said, Youssef ou Ibrahim\n")
                        f.write(f"contient un total de Poids Brut DIFFÉRENT de celui indiqué dans le\n")
                        f.write(f"canevas de la LTA ({lta_name}).\n\n")
                        
                        f.write(f"ACTION REQUISE:\n")
                        f.write(f"1. Vérifier le document DS original envoyé par mail\n")
                        f.write(f"2. Comparer le poids total du DS avec le total du canevas LTA ({total_p_brut})\n")
                        f.write(f"3. Ajuster le canevas LTA (generated_excel) si nécessaire\n")
                        f.write(f"4. OU demander un DS corrigé à l'expéditeur\n")
                        f.write(f"5. Relancer le script après correction\n\n")
                        
                        if sauvegarde_reference:
                            f.write(f"NOTE: Une référence DS a été SAUVEGARDÉE (non validée).\n")
                            f.write(f"      Vous pouvez la modifier manuellement sur BADR si nécessaire.\n\n")
                        
                        f.write(f"STATUT: Échec de validation - CORRECTION MANUELLE NÉCESSAIRE\n")
                        f.write(f"{'='*70}\n")
                    
                    print(f"      ⚠️  ERREUR DE POIDS DÉTECTÉE (E2800124)")
                    print(f"      ✓ Log créé: {error_filename}")
                    print(f"      📊 Total P: {total_p} | Total P,BRUT: {total_p_brut}")
                    print(f"      ⚠️  Discordance avec document DS - Correction manuelle requise")
                    
                    # Sauvegarder la référence "sauvegardée" dans le fichier shipper (ligne 4)
                    if sauvegarde_reference:
                        try:
                            parent_dir = os.path.dirname(lta_folder_path)
                            lta_name_with_underscore = lta_name.replace(" ", "_")
                            shipper_pattern = f"{lta_name_with_underscore}_*.txt"
                            shipper_files = glob.glob(os.path.join(parent_dir, shipper_pattern))
                            
                            if shipper_files:
                                shipper_file = shipper_files[0]
                                
                                # Lire le fichier actuel
                                with open(shipper_file, 'r', encoding='utf-8') as f:
                                    lines = [line.rstrip('\n') for line in f.readlines()]
                                
                                # S'assurer qu'on a au moins 3 lignes
                                while len(lines) < 3:
                                    lines.append("")
                                
                                # Ajouter ou remplacer la ligne 4 avec la référence sauvegardée
                                if len(lines) == 3:
                                    lines.append(sauvegarde_reference)
                                elif len(lines) >= 4:
                                    lines[3] = sauvegarde_reference
                                
                                # Réécrire le fichier
                                with open(shipper_file, 'w', encoding='utf-8') as f:
                                    f.write('\n'.join(lines))
                                
                                print(f"      ✓ Référence sauvegardée écrite dans {os.path.basename(shipper_file)}")
                                print(f"         Ligne 4: {sauvegarde_reference} (NON VALIDÉE)")
                        except Exception as e:
                            print(f"      ⚠️  Impossible de sauvegarder la référence: {e}")
                    
                    print(f"      ⏭️  Passage au LTA suivant...")
                    
                    driver.switch_to.default_content()
                    return_to_home_after_error(driver)
                    return ED_CREATE_BUSINESS_ERROR
                
                else:
                    # Erreur générique - LOG STANDARD
                    error_filename = f"-----------error-validating-ds-{lta_name}.txt"
                    error_filepath = os.path.join(os.path.dirname(lta_folder_path), error_filename)
                    
                    from datetime import datetime
                    current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                    
                    with open(error_filepath, 'w', encoding='utf-8') as f:
                        f.write(f"ERREUR DE VALIDATION - Etat de Dépotage\n\n")
                        f.write(f"LTA: {lta_name} - {lta_reference_clean}\n")
                        f.write(f"Date: {current_datetime}\n")
                        f.write(f"Étape: Validation finale de l'état de dépotage\n\n")
                        f.write(f"MESSAGE D'ERREUR:\n")
                        f.write(f"{error_message}\n\n")
                        f.write(f"CONTEXTE:\n")
                        f.write(f"- Nombre de lots créés: {len(dum_lots_data)}\n")
                        f.write(f"- Nombre de DUMs traités: {len(dum_lots_data)}\n")
                        f.write(f"- Dernière action: Click sur VALIDER\n\n")
                        if sauvegarde_reference:
                            f.write(f"RÉFÉRENCE ED SAUVEGARDÉE (non validée): {sauvegarde_reference}\n")
                            f.write(f"→ corriger cet ED dans BADR et le valider (ne pas en créer un nouveau)\n\n")
                        f.write(f"STATUT: Échec de validation\n")
                        f.write(f"Action recommandée: Vérifier les données saisies et réessayer manuellement\n")
                    
                    print(f"      ✓ Fichier d'erreur créé: {error_filename}")
                    print(f"      ⚠️  Arrêt du traitement de ce LTA")
                    
                    driver.switch_to.default_content()
                    return_to_home_after_error(driver)
                    # L'ED est déjà SAUVEGARDÉ dans BADR: le recréer depuis l'accueil ferait un
                    # 2e ED en double (et refaire tous les lots) → pas de restart complet.
                    return ED_CREATE_BUSINESS_ERROR
            
            # ED.15.3: Si succès, extraire la référence de déclaration
            print("      ✓ Validation réussie - extraction de la référence...")
            
            try:
                # Chercher la table de référence
                reference_table = wait.until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "table.reference"))
                )
                
                # Extraire les cellules de la deuxième ligne (index 1)
                rows = reference_table.find_elements(By.TAG_NAME, "tr")
                if len(rows) < 2:
                    print("      ❌ Table de référence incomplète")
                    driver.switch_to.default_content()
                    return_to_home_after_error(driver)
                    return False
                
                data_row = rows[1]
                cells = data_row.find_elements(By.TAG_NAME, "td")
                
                if len(cells) < 5:
                    print("      ❌ Données de référence incomplètes")
                    driver.switch_to.default_content()
                    return_to_home_after_error(driver)
                    return False
                
                # Extraire Série (colonne 4, index 3) et Clé (colonne 5, index 4)
                serie_value = cells[3].text.strip()
                cle_value = cells[4].text.strip()
                
                # Enlever les zéros initiaux de la série
                serie_clean = str(int(serie_value)) if serie_value.isdigit() else serie_value
                
                # Combiner: [Série][Clé]
                ds_reference = f"{serie_clean}{cle_value}"
                
                print(f"      ✓ Référence extraite: Série={serie_value} → {serie_clean}, Clé={cle_value}")
                print(f"      ✓ Référence DS complète: {ds_reference}")
                
            except Exception as e:
                print(f"      ❌ Erreur extraction référence: {e}")
                driver.switch_to.default_content()
                return_to_home_after_error(driver)
                return False
            
            # ED.15.4: Ajouter la référence DS au fichier shipper (ligne 4)
            try:
                lta_name = os.path.basename(lta_folder_path)
                parent_dir = os.path.dirname(lta_folder_path)
                
                # Chercher le fichier shipper: [X]eme_LTA_*.txt
                # Le nom du dossier a des espaces (ex: "7eme LTA") mais le fichier a des underscores (ex: "7eme_LTA_shipper_name.txt")
                lta_name_with_underscore = lta_name.replace(" ", "_")
                shipper_pattern = f"{lta_name_with_underscore}_*.txt"
                shipper_files = glob.glob(os.path.join(parent_dir, shipper_pattern))
                
                if not shipper_files:
                    print(f"      ⚠️  Fichier shipper introuvable: {shipper_pattern}")
                    # Continuer quand même, ce n'est pas critique
                else:
                    shipper_file = shipper_files[0]
                    
                    # Lire le fichier actuel
                    with open(shipper_file, 'r', encoding='utf-8') as f:
                        lines = [line.rstrip('\n') for line in f.readlines()]
                    
                    # S'assurer qu'on a au moins 3 lignes (shipper, serie+cle, location)
                    while len(lines) < 3:
                        lines.append("")
                    
                    # Ajouter ou remplacer la ligne 4 (index 3) avec la référence DS
                    if len(lines) == 3:
                        # Ajouter ligne 4
                        lines.append(ds_reference)
                        action = "ajoutée"
                    elif len(lines) >= 4:
                        # Remplacer ligne 4 existante
                        lines[3] = ds_reference
                        action = "mise à jour"
                    
                    # Réécrire le fichier
                    with open(shipper_file, 'w', encoding='utf-8') as f:
                        f.write('\n'.join(lines))
                    
                    print(f"      ✓ Référence DS {action} dans {os.path.basename(shipper_file)}")
                    print(f"         Ligne 4: {ds_reference}")
                
            except Exception as e:
                print(f"      ⚠️  Erreur mise à jour fichier shipper: {e}")
                # Continuer quand même
            
            print("\n   ✅ Etat de Dépotage complété avec succès!")
            print(f"      Référence DS: {ds_reference}")
            record_ed_checkpoint(lta_folder_path, ckpt_key, f"validé — DS {ds_reference}",
                                 ckpt_lots, [], None, lta_reference_clean)
            
        except Exception as e:
            print(f"      ❌ Erreur vérification validation: {e}")
            driver.switch_to.default_content()
            return False
        
        # Sortir de l'iframe avant de retourner
        driver.switch_to.default_content()
        print("      ✓ Sorti de l'iframe Etat de Dépotage")
        return True
        
    except Exception as e:
        print(f"\n❌ Erreur création Etat de Dépotage: {e}")
        traceback.print_exc()
        # Essayer de sortir de l'iframe en cas d'erreur
        try:
            driver.switch_to.default_content()
            print("   ⚠️  Sorti de l'iframe après erreur")
        except:
            pass
        return False

def create_etat_depotage_partial(driver, lta_folder_path, partial_config, partial_number):
    """
    Crée un Etat de Dépotage pour un partiel spécifique d'une LTA.
    Uses EXACT same selectors as create_etat_depotage for compatibility.
    
    Args:
        driver: Selenium WebDriver instance
        lta_folder_path: Path to LTA folder
        partial_config: Full partial configuration dict
        partial_number: Which partial to process (1, 2, etc.)
    
    Returns:
        bool: True if successful, False otherwise
    """
    try:
        # Extract partial data
        partial_data = find_partial_by_number(partial_config, partial_number)
        if not partial_data:
            print(f"❌ Partiel {partial_number} introuvable dans la configuration")
            return False
        
        print(f"\n📦 CRÉATION ED - PARTIEL {partial_number}")
        print(f"   Poids: {partial_data['weight']} kg")
        print(f"   Positions: {partial_data['positions']}")
        print(f"   DS: {partial_data['ds_serie']} {partial_data['ds_cle']}")
        print(f"   DUMs: {[d['dum_number'] for d in partial_data['dums']]}")
        
        # Create shipper_data structure for partial
        shipper_data = {
            'shipper_name': 'MARCHANDISES DIVERSES',  # Default fallback
            'has_ds_mead': True,
            'serie': partial_data['ds_serie'],
            'cle': partial_data['ds_cle'],
            'loading_location': partial_data['loading_location']
        }
        
        # Try to read shipper name from file (optional for partial)
        try:
            lta_name = os.path.basename(lta_folder_path)
            parent_dir = os.path.dirname(lta_folder_path)
            safe_name = lta_name.replace(' ', '_')
            txt_file_path = os.path.join(parent_dir, f"{safe_name}_shipper_name.txt")
            
            if os.path.exists(txt_file_path):
                with open(txt_file_path, 'r', encoding='utf-8') as f:
                    first_line = f.readline().strip()
                    if first_line:
                        shipper_data['shipper_name'] = first_line
                        print(f"   ✓ Expéditeur: {first_line}")
        except Exception as e:
            print(f"   ⚠️  Lecture shipper file ignorée: {e}")
        
        wait = WebDriverWait(driver, 15)
        
        # ==================================================================
        # Navigation vers "Etat de Dépotage - Voyage Aérien"
        # ==================================================================
        print("\n📂 Navigation: MISE EN DOUANE → Etat de Dépotage → Voyage Aérien...")
        
        # Ouvrir le menu "MISE EN DOUANE" avec retry
        menu_opened = False
        for menu_attempt in range(3):
            try:
                if menu_attempt > 0:
                    print(f"   🔄 Tentative ouverture menu {menu_attempt + 1}/3...")
                    hp.sleep(1)
                
                mise_en_douane_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]"))
                )
                driver.execute_script("arguments[0].scrollIntoView(true);", mise_en_douane_link)
                hp.sleep(0.5)
                mise_en_douane_link.click()
                print("   ✓ Menu 'MISE EN DOUANE' ouvert")
                hp.sleep(2)
                menu_opened = True
                break
            except Exception as e:
                if menu_attempt < 2:
                    print(f"   ⚠️  Tentative {menu_attempt + 1}/3 échouée: {e}")
                else:
                    print(f"   ❌ Erreur ouverture menu après 3 tentatives: {e}")
        
        # Fallback: If menu still not opened, refresh page and retry once
        if not menu_opened:
            print(f"   ⚠️  Menu non ouvert - tentative de rafraîchissement...")
            if refresh_and_retry_navigation(driver, wait):
                try:
                    print(f"   🔄 Nouvelle tentative ouverture menu après rafraîchissement...")
                    mise_en_douane_link = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]"))
                    )
                    driver.execute_script("arguments[0].scrollIntoView(true);", mise_en_douane_link)
                    hp.sleep(0.5)
                    mise_en_douane_link.click()
                    print("   ✓ Menu 'MISE EN DOUANE' ouvert après rafraîchissement")
                    hp.sleep(2)
                    menu_opened = True
                except Exception as e:
                    print(f"   ❌ Erreur ouverture menu même après rafraîchissement: {e}")
        
        if not menu_opened:
            print(f"   ❌ Impossible d'ouvrir le menu 'MISE EN DOUANE'")
            return_to_home_after_error(driver)
            return False
        
        # Ouvrir le sous-menu "Créer une Déclaration" (ID: _151) avec retry
        submenu_opened = False
        for submenu_attempt in range(3):
            try:
                if submenu_attempt > 0:
                    print(f"   🔄 Tentative ouverture sous-menu {submenu_attempt + 1}/3...")
                    hp.sleep(1)
                
                creer_declaration_link = wait.until(
                    EC.element_to_be_clickable((By.ID, "_151"))
                )
                creer_declaration_link.click()
                print("   ✓ Sous-menu 'Créer une Déclaration' ouvert")
                hp.sleep(1.5)
                submenu_opened = True
                break
            except Exception as e:
                if submenu_attempt < 2:
                    print(f"   ⚠️  Tentative {submenu_attempt + 1}/3 échouée: {e}")
                else:
                    print(f"   ❌ Erreur ouverture 'Créer une Déclaration' après 3 tentatives: {e}")
        
        # Fallback: If submenu still not opened, refresh page and retry menu navigation
        if not submenu_opened:
            print(f"   ⚠️  Sous-menu non ouvert - tentative de rafraîchissement...")
            if refresh_and_retry_navigation(driver, wait):
                try:
                    print(f"   🔄 Nouvelle tentative navigation complète après rafraîchissement...")
                    # Reopen main menu
                    mise_en_douane_link = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'MISE EN DOUANE')]"))
                    )
                    driver.execute_script("arguments[0].scrollIntoView(true);", mise_en_douane_link)
                    hp.sleep(0.5)
                    mise_en_douane_link.click()
                    hp.sleep(2)
                    
                    # Try opening submenu again
                    creer_declaration_link = wait.until(
                        EC.element_to_be_clickable((By.ID, "_151"))
                    )
                    creer_declaration_link.click()
                    print("   ✓ Sous-menu 'Créer une Déclaration' ouvert après rafraîchissement")
                    hp.sleep(1.5)
                    submenu_opened = True
                except Exception as e:
                    print(f"   ❌ Erreur ouverture sous-menu même après rafraîchissement: {e}")
        
        if not submenu_opened:
            print(f"   ❌ Impossible d'ouvrir 'Créer une Déclaration'")
            return_to_home_after_error(driver)
            return False
        
        try:
            etat_depotage_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_236"))
            )
            etat_depotage_link.click()
            print("   ✓ Sous-menu 'Etat de Dépotage' ouvert")
            hp.sleep(1)
        except Exception as e:
            print(f"   ❌ Erreur ouverture 'Etat de Dépotage': {e}")
            return_to_home_after_error(driver)
            return False
        
        try:
            voyage_aerien_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_247"))
            )
            voyage_aerien_link.click()
            print("   ✓ Lien 'Voyage Aérien' cliqué")
            hp.sleep(3)
        except Exception as e:
            print(f"   ❌ Erreur clic 'Voyage Aérien': {e}")
            return_to_home_after_error(driver)
            return False
        
        # Switch to iframe
        try:
            iframe = wait.until(EC.presence_of_element_located((By.TAG_NAME, "iframe")))
            driver.switch_to.frame(iframe)
            print("   ✓ Iframe chargé")
            hp.sleep(2)
        except Exception as e:
            print(f"   ❌ Erreur chargement iframe: {e}")
            return False
        
        # ==================================================================
        # ÉTAPE ED.1: Sélection du Bureau "301" (EXACT COPY from create_etat_depotage)
        # ==================================================================
        print("\n   🏢 Sélection du Bureau 301...")
        
        # ED.1.1: Entrer "301" dans l'autocomplete
        try:
            bureau_input = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:bureauCmbId_INPUT_input"))
            )
            bureau_input.clear()
            bureau_input.send_keys("301")
            print("      ✓ Bureau '301' saisi")
            hp.sleep(1)
        except Exception as e:
            print(f"      ❌ Erreur saisie bureau: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ED.1.2: Sélectionner la première suggestion (nouvelles tentatives + repli JavaScript)
        if not _select_autocomplete_suggestion(driver, bureau_input, "301", "Bureau"):
            print("      ❌ Erreur sélection suggestion: suggestion bureau introuvable")
            return False
        print("      ✓ Suggestion bureau sélectionnée")
        hp.sleep(1)
        
        # ED.1.3: Valider la sélection du bureau
        try:
            valider_bureau_btn = wait.until(
                EC.element_to_be_clickable((By.ID, "rootForm:btnConfirmer"))
            )
            valider_bureau_btn.click()
            print("      ✓ Bureau validé")
            hp.sleep(4)  # Attendre le chargement du formulaire suivant
        except Exception as e:
            print(f"      ❌ Erreur validation bureau: {e}")
            return False
        
        # ==================================================================
        # ÉTAPE ED.2: Configuration Type de Déclaration (EXACT COPY)
        # ==================================================================
        print("\n   📋 Configuration de la déclaration...")
        
        # ED.2.1: Sélectionner "DS MEAD" (radio button index 2, value "03")
        try:
            hp.sleep(1)
            ds_radios = driver.find_elements(By.CSS_SELECTOR, "table#mainTab\\:form1\\:radioTypeDS div.ui-radiobutton-box")
            if len(ds_radios) >= 3:
                ds_radios[2].click()  # Le 3ème = DS MEAD
                print("      ✓ 'DS MEAD' sélectionné")
                hp.sleep(0.5)
            else:
                print(f"      ⚠️  Radios DS MEAD insuffisants (trouvé: {len(ds_radios)})")
                print("      🔄 Tentative avec JavaScript...")
                js_code = """
                var radio = document.getElementById('mainTab:form1:radioTypeDS:2');
                radio.checked = true;
                var event = new Event('change', { bubbles: true });
                radio.dispatchEvent(event);
                """
                driver.execute_script(js_code)
                hp.sleep(0.5)
                print("      ✓ 'DS MEAD' sélectionné via JavaScript")
        except Exception as e:
            print(f"      ❌ Impossible de sélectionner DS MEAD: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ED.2.2: Entrer l'année actuelle (avec vérification de la saisie)
        current_year = str(time.strftime("%Y"))
        if not type_and_verify_field(driver, wait, "mainTab:form1:anneeId", current_year, "Année"):
            return_to_home_after_error(driver)
            return False
        hp.sleep(0.2)

        # ED.2.3: Entrer le numéro de série (from partial, avec vérification)
        if not type_and_verify_field(driver, wait, "mainTab:form1:serieId", shipper_data['serie'], "Série"):
            return_to_home_after_error(driver)
            return False
        hp.sleep(0.2)

        # ED.2.4: Entrer la clé (from partial, avec vérification)
        if not type_and_verify_field(driver, wait, "mainTab:form1:cleId", shipper_data['cle'], "Clé"):
            return_to_home_after_error(driver)
            return False

        # ED.2.5: Référence LTA Partiel avec 3 formats (EXACT COPY from create_etat_depotage)
        lta_reference_raw = partial_config['lta_reference']
        
        # Préparer 3 formats à essayer (MÊME référence pour tous les partiels):
        # Format 1: Avec tirets (ex: "72-73797496")
        ref_parts = lta_reference_raw.split("-")
        ref_parts[0] = str(int(ref_parts[0]))  # Enlever zéros initiaux
        lta_reference_format1 = "-".join(ref_parts)
        
        # Format 2: Sans tirets (ex: "7273797496")
        lta_reference_format2 = lta_reference_raw.replace("-", "")
        lta_reference_format2 = str(int(lta_reference_format2))  # Enlever zéros initiaux
        
        # Format 3: Avec tirets, première partie sans zéro (ex: "72-73797496")
        lta_reference_format3 = "-".join(ref_parts)  # Identique à Format 1
        
        print(f"      📄 Référence LTA brute: {lta_reference_raw}")
        print(f"      📄 Format 1 (avec tirets): {lta_reference_format1}")
        print(f"      📄 Format 2 (sans tirets): {lta_reference_format2}")
        print(f"      📄 Format 3 (avec tirets): {lta_reference_format3}")
        
        # Essayer d'abord le Format 1
        try:
            reference_input = wait.until(
                EC.presence_of_element_located((By.ID, "mainTab:form1:referenceLotID"))
            )
            reference_input.clear()
            reference_input.send_keys(lta_reference_format1)
            print(f"      ✓ Référence saisie (Format 1): {lta_reference_format1}")
            hp.sleep(0.5)
        except Exception as e:
            print(f"      ❌ Erreur saisie référence: {e}")
            return_to_home_after_error(driver)
            return False
        
        # ED.2.6: Entrer le lieu de chargement (with autocomplete)
        if shipper_data.get('loading_location'):
            lieu_ok = _select_autocomplete_text(
                driver,
                (By.ID, "mainTab:form1:lieuChargementCmbId_INPUT_input"),
                shipper_data['loading_location'],
                "Lieu de chargement",
            )
            if not lieu_ok:
                print("      ⚠️  Lieu de chargement non sélectionné (champ vide → erreur BADR E00596 possible)")
            else:
                hp.sleep(0.5)
        else:
            print("      ⚠️  Pas de lieu de chargement dans le fichier shipper")
        
        # ==================================================================
        # ÉTAPE ED.3: Validation et Gestion des Erreurs (EXACT COPY from create_etat_depotage)
        # ==================================================================
        print("\n   ✅ Validation de l'Etat de Dépotage...")
        
        # ED.3.1: Attendre que le blocker overlay disparaisse complètement
        try:
            wait.until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
            )
            hp.sleep(1)
        except:
            pass
        
        # ED.3.2: Cliquer sur Valider avec retry en cas d'interception
        max_retries = 3
        for attempt in range(max_retries):
            try:
                valider_ref_btn = wait.until(
                    EC.element_to_be_clickable((By.ID, "mainTab:form1:confirmerRef"))
                )
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", valider_ref_btn)
                hp.sleep(0.5)
                
                blockers = driver.find_elements(By.CSS_SELECTOR, "div.ui-blockui[style*='display: block']")
                if blockers:
                    print(f"      ⏳ Blocker UI encore visible, attente... (tentative {attempt + 1}/{max_retries})")
                    hp.sleep(2)
                    continue
                
                valider_ref_btn.click()
                print("      ✓ Bouton 'Valider' cliqué")
                hp.sleep(3)
                break
            except Exception as e:
                if attempt < max_retries - 1:
                    print(f"      ⏳ Erreur clic (tentative {attempt + 1}/{max_retries}): {str(e)[:100]}")
                    hp.sleep(2)
                else:
                    print(f"      ❌ Erreur clic validation après {max_retries} tentatives: {e}")
                    return_to_home_after_error(driver)
                    return False
        
        # ED.3.3: Vérifier messages d'erreur ou de succès
        error_detected = False
        try:
            hp.sleep(2)
            
            error_msg = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail")
            if not error_msg or len(error_msg) == 0:
                error_msg = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
            
            if error_msg and len(error_msg) > 0:
                error_text = error_msg[0].text.strip()
                print(f"      ⚠️  Erreur de validation détectée: {error_text}")
                error_detected = True
                
                # Essayer les autres formats si erreur de référence
                if "n'existe pas" in error_text.lower() or "référence" in error_text.lower():
                    print(f"      ⚠️  Format 1 rejeté, tentative Format 2...")
                    
                    try:
                        close_btn = driver.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                        close_btn.click()
                        hp.sleep(0.5)
                    except:
                        pass
                    
                    reference_input = wait.until(
                        EC.presence_of_element_located((By.ID, "mainTab:form1:referenceLotID"))
                    )
                    reference_input.clear()
                    hp.sleep(0.3)
                    reference_input.send_keys(lta_reference_format2)
                    print(f"      ✓ Référence Format 2 saisie: {lta_reference_format2}")
                    hp.sleep(0.5)
                    
                    # Re-valider
                    for attempt in range(3):
                        try:
                            wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui")))
                            hp.sleep(0.5)
                            valider_ref_btn = wait.until(EC.element_to_be_clickable((By.ID, "mainTab:form1:confirmerRef")))
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", valider_ref_btn)
                            hp.sleep(0.5)
                            valider_ref_btn.click()
                            print("      ✓ Bouton 'Valider' re-cliqué")
                            hp.sleep(3)
                            break
                        except Exception as retry_e:
                            if attempt < 2:
                                hp.sleep(2)
                            else:
                                raise retry_e
                    
                    # Vérifier résultat Format 2
                    hp.sleep(1)
                    error_msg_retry2 = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail")
                    if not error_msg_retry2:
                        error_msg_retry2 = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                    
                    if error_msg_retry2 and len(error_msg_retry2) > 0:
                        print(f"      ⚠️  Format 2 rejeté, tentative Format 3...")
                        
                        try:
                            close_btn = driver.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                            close_btn.click()
                            hp.sleep(0.5)
                        except:
                            pass
                        
                        reference_input.clear()
                        hp.sleep(0.3)
                        reference_input.send_keys(lta_reference_format3)
                        print(f"      ✓ Référence Format 3 saisie: {lta_reference_format3}")
                        hp.sleep(0.5)
                        
                        # Re-valider
                        for attempt in range(3):
                            try:
                                wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui")))
                                hp.sleep(0.5)
                                valider_ref_btn = wait.until(EC.element_to_be_clickable((By.ID, "mainTab:form1:confirmerRef")))
                                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", valider_ref_btn)
                                hp.sleep(0.5)
                                valider_ref_btn.click()
                                hp.sleep(3)
                                break
                            except:
                                if attempt < 2:
                                    hp.sleep(2)
                        
                        # Vérifier résultat Format 3
                        hp.sleep(1)
                        error_msg_retry3 = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error-detail")
                        if not error_msg_retry3:
                            error_msg_retry3 = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                        
                        if error_msg_retry3 and len(error_msg_retry3) > 0:
                            print(f"      ❌ Tous les formats rejetés - abandon")
                            return_to_home_after_error(driver)
                            return False
                        else:
                            print("      ✅ Format 3 accepté!")
                            error_detected = False
                    else:
                        print("      ✅ Format 2 accepté!")
                        error_detected = False
                else:
                    print(f"      ❌ Erreur non liée à la référence: {error_text}")
                    return_to_home_after_error(driver)
                    return False
            
            if not error_detected:
                print("      ✓ Validation terminée avec succès")
            else:
                return_to_home_after_error(driver)
                return False
                
        except Exception as e:
            print(f"      ⚠️  Erreur lors de la vérification: {e}")
        
        # ==================================================================
        # ÉTAPE ED.4: Naviguer vers l'onglet "Quantités"
        # ==================================================================
        print("\n   📊 Navigation vers l'onglet Quantités...")
        
        # ED.4.1: Fermer tous les messages (erreur et info) avant navigation
        try:
            # Fermer les messages d'erreur
            close_btns = driver.find_elements(By.CSS_SELECTOR, "a.ui-messages-close")
            for btn in close_btns:
                try:
                    btn.click()
                    hp.sleep(0.3)
                except:
                    pass
            
            # Fermer aussi les messages d'info qui peuvent intercepter le clic
            info_messages = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info")
            for msg in info_messages:
                try:
                    close_btn = msg.find_element(By.CSS_SELECTOR, "a.ui-messages-close")
                    close_btn.click()
                    hp.sleep(0.3)
                except:
                    pass
            
            # Attendre que les messages disparaissent
            hp.sleep(0.5)
        except:
            pass
        
        # ED.4.2: Attendre que le blocker UI disparaisse
        wait_for_ui_blocker_disappear(driver, timeout=10)
        hp.sleep(0.5)
        
        # ED.4.3: Cliquer sur l'onglet Quantités avec retry et JavaScript fallback
        max_retries = 3
        quantites_navigation_success = False
        
        for attempt in range(max_retries):
            try:
                if attempt > 0:
                    print(f"      🔄 Tentative {attempt + 1}/{max_retries}...")
                    hp.sleep(1)
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                else:
                    print(f"      🔄 Tentative {attempt + 1}/{max_retries} (méthode Selenium)...")
                
                print("      📍 Recherche de l'élément onglet Quantités...")
                quantites_tab = wait.until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href='#mainTab:tab3']"))
                )
                print("      ✓ Élément trouvé et cliquable")
                
                # Scroller pour s'assurer que l'élément est visible
                print("      📜 Scroll vers l'élément...")
                driver.execute_script("arguments[0].scrollIntoView(true);", quantites_tab)
                hp.sleep(0.3)
                
                print("      🖱️  Tentative clic Selenium standard...")
                quantites_tab.click()
                print("      ✅ SUCCÈS: Onglet Quantités ouvert (méthode Selenium standard)")
                hp.sleep(2)
                quantites_navigation_success = True
                break  # Success, exit retry loop
            except Exception as e:
                if attempt < max_retries - 1:
                    print(f"      ❌ Tentative {attempt + 1}/{max_retries} échouée: {e}")
                    print(f"      🔄 Retry avec JavaScript fallback...")
                    hp.sleep(1)
                    # Retry avec JavaScript
                    try:
                        quantites_tab = driver.find_element(By.CSS_SELECTOR, "a[href='#mainTab:tab3']")
                        driver.execute_script("arguments[0].click();", quantites_tab)
                        print("      ✅ SUCCÈS: Onglet Quantités ouvert (méthode JavaScript fallback)")
                        hp.sleep(2)
                        quantites_navigation_success = True
                        break  # Success with JS, exit retry loop
                    except Exception as js_err:
                        print(f"      ❌ Échec JavaScript fallback: {js_err}")
                        pass
                else:
                    # Last attempt failed
                    print(f"      ❌ Erreur navigation onglet Quantités après {max_retries} tentatives: {e}")
                    driver.switch_to.default_content()
                    return_to_home_after_error(driver)
                    return False
        
        if not quantites_navigation_success:
            print("      ❌ Échec navigation vers 'Quantités' (partiel)")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False
        
        # ==================================================================
        # ÉTAPE ED.6: Entrer les totaux (from partial data)
        # ==================================================================
        total_p = partial_data['positions']
        total_p_brut = partial_data['weight']

        print(f"\n   ⚖️  Totaux du partiel: P={total_p}, P,BRUT={total_p_brut}")

        # Poids brut total (CORRECT ID from create_etat_depotage)
        try:
            poids_brut_input = wait.until(
                EC.presence_of_element_located((By.ID, "mainTab:form3:poidsBrutTotal_IT_id_input"))
            )
            poids_brut_input.clear()
            poids_brut_input.send_keys(str(total_p_brut))
            print(f"      ✓ Poids brut total saisi: {total_p_brut}")
            hp.sleep(0.5)
        except Exception as e:
            print(f"      ❌ Erreur saisie poids brut: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False

        # Nombre total de contenants (CORRECT ID from create_etat_depotage)
        try:
            nombre_contenants_input = wait.until(
                EC.presence_of_element_located((By.ID, "mainTab:form3:nombreContenantTotal_IT_id"))
            )
            nombre_contenants_input.clear()
            nombre_contenants_input.send_keys(str(total_p))
            print(f"      ✓ Nombre de contenants saisi: {total_p}")
            hp.sleep(0.5)
        except Exception as e:
            print(f"      ❌ Erreur saisie nombre contenants: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False

        # Navigate to LTA tab
        print("\n📦 Navigation vers l'onglet LTA...")
        try:
            lta_tab = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href='#mainTab:tab4']"))
            )
            lta_tab.click()
            print("   ✓ Onglet LTA ouvert")
            hp.sleep(2)
        except Exception as e:
            print(f"   ❌ Erreur navigation onglet LTA: {e}")
            driver.switch_to.default_content()
            return_to_home_after_error(driver)
            return False

        # Create lots for DUMs in this partial
        dum_lots_data = get_dum_lots_for_partial(partial_data, partial_config)
        print(f"\n📦 Création de {len(dum_lots_data)} lot(s) pour ce partiel...")

        # Checkpoints: SAUVEGARDER tous les ED_CHECKPOINT_EVERY_LOTS lots (voir ed_lot_checkpoint)
        ckpt_key = f"ED partiel {partial_number}"
        ckpt_lots = ed_lots_for_checkpoint(
            dum_lots_data,
            lambda i, d: f"{lta_reference_format1}/"
                         f"{d['split_id'] if d.get('is_split') and d.get('split_id') else d['dum_number']}")

        MAX_LOT_RETRIES = 3
        for dum_index, dum_data in enumerate(dum_lots_data, start=1):
            lot_creation_successful = False
            retry_attempt = 0
            reuse_current_lot_form = False
            
            while not lot_creation_successful and retry_attempt < MAX_LOT_RETRIES:
                if retry_attempt > 0:
                    print(f"\n   🔄 RETRY lot {dum_index} - Tentative {retry_attempt + 1}/{MAX_LOT_RETRIES}...")
                    hp.backoff_pause(retry_attempt, f"lot {dum_index}")
                # Référence du lot de CETTE tentative (None tant qu'elle n'est pas calculée):
                # utilisée par recover_ed_lot_form pour ne supprimer que ce lot-ci, jamais le précédent.
                lot_reference = None

                try:  # Outer try for entire lot creation with retry
                    print(f"\n   🔹 Création lot {dum_index}/{len(dum_lots_data)} ({dum_data['dum_name']})...")
            
                    # ==================================================================
                    # ÉTAPE LOT.1: Cliquer "Nouveau" pour créer un lot
                    # ==================================================================
                    if not reuse_current_lot_form:
                        try:
                            nouveau_lot_btn = wait.until(
                                EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_lot')]"))
                            )
                            nouveau_lot_btn.click()
                            print(f"      ✓ Bouton 'Nouveau' lot cliqué")
                            hp.sleep(2)
                        except Exception as e:
                            print(f"      ❌ Erreur clic 'Nouveau' lot: {e}")
                            raise Exception("Lot creation error")
                    else:
                        print("      ℹ️  Retry en réutilisant le lot en cours (pas de nouveau lot)")
                        reuse_current_lot_form = False
            
                    # ==================================================================
                    # ÉTAPE LOT.2: Remplir l'en-tête du lot
                    # ==================================================================
                    
                    # LOT.2a: Référence du lot (LTA ref + /DUM_NUMBER ou /DUM_NUMBER/SPLIT_ID)
                    # Construire référence selon si DUM est split ou non
                    if dum_data.get('is_split', False) and dum_data.get('split_id'):
                        # DUM split: 157-54326451/2/1 ou 157-54326451/2/2
                        lot_reference = f"{lta_reference_format1}/{dum_data['split_id']}"
                    else:
                        # DUM normal: 157-54326451/1 ou 157-54326451/3
                        lot_reference = f"{lta_reference_format1}/{dum_data['dum_number']}"
                    
                    # Attendre que le blocker UI disparaisse après le clic "Nouveau"
                    wait_for_ui_blocker_disappear(driver, timeout=10)
                    hp.sleep(0.5)
                    
                    # Retry avec plusieurs tentatives pour saisir la référence
                    reference_entered = False
                    max_ref_attempts = 5
                    
                    for ref_attempt in range(max_ref_attempts):
                        try:
                            if ref_attempt > 0:
                                print(f"         🔄 Tentative saisie référence {ref_attempt + 1}/{max_ref_attempts}...")
                                hp.sleep(1)
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                            
                            # Attendre que le champ soit présent ET interactable
                            ref_lot_input = wait.until(
                                EC.element_to_be_clickable((By.XPATH, "//input[contains(@name, 'referenceLot_IT_id')]"))
                            )
                            
                            # Vérifier que le champ est visible et enabled
                            if not ref_lot_input.is_displayed():
                                raise Exception("Champ référence non visible")
                            if not ref_lot_input.is_enabled():
                                raise Exception("Champ référence non activé")
                            
                            # Scroll vers l'élément pour s'assurer qu'il est visible
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", ref_lot_input)
                            hp.sleep(0.3)
                            
                            # Attendre que le blocker disparaisse avant de saisir
                            wait_for_ui_blocker_disappear(driver, timeout=3)
                            
                            # Essayer de saisir avec Selenium
                            try:
                                ref_lot_input.clear()
                                hp.sleep(0.2)
                                ref_lot_input.send_keys(lot_reference)
                                
                                # Vérifier que la valeur a été saisie correctement
                                entered_value = ref_lot_input.get_attribute("value")
                                if entered_value and lot_reference in entered_value:
                                    print(f"      ✓ Référence lot: {lot_reference} (vérifiée)")
                                    reference_entered = True
                                    break
                                else:
                                    print(f"         ⚠️  Valeur saisie incorrecte: '{entered_value}' au lieu de '{lot_reference}'")
                                    if ref_attempt < max_ref_attempts - 1:
                                        continue
                            except Exception as selenium_err:
                                if ref_attempt < max_ref_attempts - 1:
                                    print(f"         ⚠️  Saisie Selenium échouée: {selenium_err}")
                                    # Essayer avec JavaScript comme fallback
                                    try:
                                        driver.execute_script("""
                                            var input = arguments[0];
                                            input.value = arguments[1];
                                            input.dispatchEvent(new Event('input', { bubbles: true }));
                                            input.dispatchEvent(new Event('change', { bubbles: true }));
                                        """, ref_lot_input, lot_reference)
                                        
                                        # Vérifier la valeur
                                        entered_value = ref_lot_input.get_attribute("value")
                                        if entered_value and lot_reference in entered_value:
                                            print(f"      ✓ Référence lot: {lot_reference} (via JavaScript)")
                                            reference_entered = True
                                            break
                                    except Exception as js_err:
                                        if ref_attempt < max_ref_attempts - 1:
                                            print(f"         ⚠️  JavaScript fallback échoué: {js_err}")
                                            continue
                                        else:
                                            raise js_err
                                else:
                                    raise selenium_err
                                        
                        except Exception as e:
                            if ref_attempt < max_ref_attempts - 1:
                                print(f"         ⚠️  Tentative {ref_attempt + 1} échouée: {e}")
                                hp.sleep(1)
                            else:
                                print(f"      ❌ Erreur saisie référence lot après {max_ref_attempts} tentatives: {e}")
                                raise
                    
                    if not reference_entered:
                        raise Exception(f"Impossible de saisir la référence après {max_ref_attempts} tentatives")
                    
                    hp.sleep(0.5)
                    
                    # LOT.2b: Ligne dépotée (toujours 1)
                    try:
                        ligne_input = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'ligneDepotee_IT_id')]"))
                        )
                        ligne_input.clear()
                        ligne_input.send_keys("1")
                        print(f"      ✓ Ligne dépotée: 1")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur saisie ligne dépotée: {e}")
                        raise Exception("Field entry error")
                    
                    # LOT.2c: Sélectionner le radio button ICE (valeur 02)
                    try:
                        ice_radio = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:detailLot:entete_section_form:radioChoixDestinataire:1"))
                        )
                        radio_box = driver.find_element(By.XPATH, "//input[@id='mainTab:detailLot:entete_section_form:radioChoixDestinataire:1']/parent::div/following-sibling::div[@class='ui-radiobutton-box ui-widget ui-corner-all ui-state-default']")
                        radio_box.click()
                        print(f"      ✓ Option ICE sélectionnée")
                        hp.sleep(2)
                    except Exception as e:
                        print(f"      ⚠️  Erreur sélection radio ICE (méthode 1): {e}")
                        try:
                            print(f"      🔄 Tentative avec JavaScript...")
                            js_code = """
                            var radio = document.getElementById('mainTab:detailLot:entete_section_form:radioChoixDestinataire:1');
                            if (radio) {
                                radio.checked = true;
                                var event = new Event('change', { bubbles: true });
                                radio.dispatchEvent(event);
                            }
                            """
                            driver.execute_script(js_code)
                            hp.sleep(2)
                            print(f"      ✓ Option ICE sélectionnée via JavaScript")
                        except Exception as e2:
                            print(f"      ❌ Erreur sélection radio ICE: {e2}")
                            raise Exception("Field entry error")
                    
                    # Attendre que le blocker UI disparaisse
                    try:
                        WebDriverWait(driver, 5).until(
                            EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                        )
                        print(f"      ✓ Page stabilisée après sélection ICE")
                    except:
                        pass
                    
                    # LOT.2d: Numéro ICE (constant) - with stale element retry
                    ice_filled = False
                    for ice_attempt in range(3):
                        try:
                            # Re-find element on each attempt to avoid stale reference
                            ice_input = wait.until(
                                EC.presence_of_element_located((By.ID, "mainTab:detailLot:entete_section_form:id_ice"))
                            )
                            wait.until(EC.element_to_be_clickable((By.ID, "mainTab:detailLot:entete_section_form:id_ice")))
                            
                            ice_input.clear()
                            ice_input.send_keys("000230731000088")
                            print(f"      ✓ ICE: 000230731000088")
                            
                            from selenium.webdriver.common.keys import Keys
                            ice_input.send_keys(Keys.TAB)
                            hp.sleep(1)
                            
                            print(f"      ⏳ Attente du chargement des informations ICE...")
                            hp.sleep(3)
                            
                            try:
                                WebDriverWait(driver, 5).until(
                                    EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                                )
                                print(f"      ✓ Informations ICE chargées")
                            except:
                                pass
                            
                            ice_filled = True
                            break
                            
                        except Exception as e:
                            if ice_attempt < 2:
                                print(f"      ⚠️  Tentative {ice_attempt + 1}/3 ICE échouée: {e}")
                                hp.sleep(1)
                            else:
                                print(f"      ❌ Erreur saisie ICE après 3 tentatives: {e}")
                                raise Exception("Field entry error")
                    
                    if not ice_filled:
                        raise Exception("Field entry error")
                    
                    # ==================================================================
                    # ÉTAPE LOT.3: Valider l'en-tête du lot
                    # ==================================================================
                    try:
                        valider_lot_btn = wait.until(
                            EC.element_to_be_clickable((By.ID, "mainTab:detailLot:entete_section_form:btn_confirmer_lot"))
                        )
                        valider_lot_btn.click()
                        print(f"      ✓ En-tête lot validé")
                        
                        print(f"      ⏳ Attente du traitement de la validation...")
                        _f5_wait_until = time.time() + 4.0
                        while time.time() < _f5_wait_until:
                            hp.sleep(0.5)
                            if _f5_challenge_probe(driver):
                                raise Exception("Validation error")
                        
                        try:
                            WebDriverWait(driver, 5).until(
                                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
                            )
                            print(f"      ✓ Validation traitée")
                        except:
                            pass
                        # Défi F5 ASM dans la réponse AJAX de « Valider » : sortie immédiate du lot.
                        if _f5_challenge_probe(driver):
                            raise Exception("Validation error")
                        
                    except Exception as e:
                        print(f"      ❌ Erreur validation en-tête lot: {e}")
                        raise Exception("Validation error")
                    
                    # ==================================================================
                    # ÉTAPE LOT.4: Cliquer "Nouveau" pour créer une ligne
                    # ==================================================================
                    try:
                        print(f"      🔍 Recherche du bouton 'Nouveau' ligne...")
                        nouveau_ligne_btn = wait.until(
                            EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_new_ligne')]"))
                        )
                        nouveau_ligne_btn.click()
                        print(f"      ✓ Bouton 'Nouveau' ligne cliqué")
                        hp.sleep(2)
                    except Exception as e:
                        print(f"      ❌ Erreur clic 'Nouveau' ligne: {e}")
                        print(f"      🔍 Tentative de recherche alternative...")
                        try:
                            nouveau_ligne_btn_alt = wait.until(
                                EC.element_to_be_clickable((By.XPATH, "//button[contains(., 'Nouveau') or contains(@value, 'Nouveau')]"))
                            )
                            driver.execute_script("arguments[0].click();", nouveau_ligne_btn_alt)
                            print(f"      ✓ Bouton 'Nouveau' ligne cliqué (méthode alternative)")
                            hp.sleep(2)
                        except Exception as e2:
                            print(f"      ❌ Erreur clic 'Nouveau' ligne (alternative): {e2}")
                            raise Exception("Field entry error")
                    
                    # Fill line form
                    # Type Contenant
                    try:
                        type_contenant_input = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'typeContenantId_INPUT_input')]"))
                        )
                        type_contenant_input.clear()
                        type_contenant_input.send_keys("colis")
                        hp.sleep(2)
                        
                        colis_suggestion = wait.until(
                            EC.element_to_be_clickable((By.XPATH, "//li[contains(@data-item-label, 'COLIS(216)')]"))
                        )
                        colis_suggestion.click()
                        print(f"      ✓ COLIS(216) sélectionné")
                        hp.sleep(1)
                    except Exception as e:
                        print(f"      ❌ Erreur type contenant: {e}")
                        raise Exception("Field entry error")
                    
                    # Nombre contenants - avec vérification robuste
                    from selenium.webdriver.common.keys import Keys
                    nbr_contenants_entered = False
                    for attempt in range(3):
                        try:
                            nbr_contenants_input = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'nbrContenants')]"))
                            )
                            
                            # Clear multiple times to ensure field is empty
                            nbr_contenants_input.clear()
                            hp.sleep(0.2)
                            nbr_contenants_input.send_keys(Keys.CONTROL + "a")
                            nbr_contenants_input.send_keys(Keys.DELETE)
                            hp.sleep(0.2)
                            
                            # Send the value
                            nbr_contenants_value = str(int(dum_data['p']))  # Ensure integer
                            nbr_contenants_input.send_keys(nbr_contenants_value)
                            hp.sleep(0.5)
                            
                            # Re-find element before verification to avoid stale element
                            nbr_contenants_input_verify = driver.find_element(By.XPATH, "//input[contains(@name, 'nbrContenants')]")
                            # Verify the value was entered correctly
                            entered_value = nbr_contenants_input_verify.get_attribute("value")
                            if entered_value and int(entered_value) == int(dum_data['p']):
                                print(f"      ✓ Nombre contenants: {entered_value} (vérifié)")
                                nbr_contenants_entered = True
                                break
                            else:
                                print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur entrée incorrecte ({entered_value} au lieu de {dum_data['p']})")
                                if attempt < 2:
                                    hp.sleep(0.5)
                                    continue
                        except Exception as e:
                            if attempt < 2:
                                print(f"      ⚠️  Tentative {attempt + 1}/3 échouée: {e}")
                                if "stale element" in str(e).lower():
                                    print(f"      ℹ️  Stale element - retry saisie nombre contenants")
                                hp.sleep(0.5)
                            else:
                                print(f"      ❌ Erreur saisie nombre contenants après 3 tentatives: {e}")
                                raise Exception("Field entry error")
                    
                    if not nbr_contenants_entered:
                        print(f"      ❌ Impossible de saisir le nombre de contenants correctement")
                        raise Exception("Field entry error")
                    
                    # Poids brut - avec vérification robuste
                    poids_brut_entered = False
                    for attempt in range(3):
                        try:
                            poids_brut_input = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'poidBru_input')]"))
                            )
                            
                            # Clear multiple times to ensure field is empty
                            poids_brut_input.clear()
                            hp.sleep(0.2)
                            poids_brut_input.send_keys(Keys.CONTROL + "a")
                            poids_brut_input.send_keys(Keys.DELETE)
                            hp.sleep(0.2)
                            
                            # Send the value (keep decimals)
                            poids_brut_value = str(float(dum_data['p_brut']))  # Ensure float
                            poids_brut_input.send_keys(poids_brut_value)
                            hp.sleep(0.5)
                            
                            # Re-find element before verification to avoid stale element
                            poids_brut_input_verify = driver.find_element(By.XPATH, "//input[contains(@name, 'poidBru_input')]")
                            # Verify the value was entered correctly (allow small floating point differences)
                            entered_value = poids_brut_input_verify.get_attribute("value")
                            if entered_value:
                                try:
                                    entered_float = float(entered_value)
                                    expected_float = float(dum_data['p_brut'])
                                    if abs(entered_float - expected_float) < 0.01:  # Allow 0.01 difference
                                        print(f"      ✓ Poids brut: {entered_value} (vérifié)")
                                        poids_brut_entered = True
                                        break
                                    else:
                                        print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur entrée incorrecte ({entered_value} au lieu de {dum_data['p_brut']})")
                                        if attempt < 2:
                                            hp.sleep(0.5)
                                            continue
                                except ValueError:
                                    print(f"      ⚠️  Tentative {attempt + 1}/3: Valeur non numérique ({entered_value})")
                                    if attempt < 2:
                                        hp.sleep(0.5)
                                        continue
                            else:
                                print(f"      ⚠️  Tentative {attempt + 1}/3: Champ vide après saisie")
                                if attempt < 2:
                                    hp.sleep(0.5)
                                    continue
                        except Exception as e:
                            if attempt < 2:
                                print(f"      ⚠️  Tentative {attempt + 1}/3 échouée: {e}")
                                if "stale element" in str(e).lower():
                                    print(f"      ℹ️  Stale element - retry saisie poids brut")
                                hp.sleep(0.5)
                            else:
                                print(f"      ❌ Erreur saisie poids brut après 3 tentatives: {e}")
                                raise Exception("Field entry error")
                    
                    if not poids_brut_entered:
                        print(f"      ❌ Impossible de saisir le poids brut correctement")
                        raise Exception("Field entry error")
                    
                    # Marque (référence LTA validée)
                    try:
                        marque_textarea = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//textarea[contains(@name, 'marqueLib')]"))
                        )
                        marque_textarea.clear()
                        marque_textarea.send_keys(lta_reference_format1)
                        print(f"      ✓ Marque: {lta_reference_format1}")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur marque: {e}")
                        raise Exception("Field entry error")
                    
                    # Nature marchandise
                    try:
                        nature_textarea = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//textarea[contains(@name, 'marchand')]"))
                        )
                        nature_textarea.clear()
                        nature_textarea.send_keys("courrier e-commerce")
                        print(f"      ✓ Nature marchandise: courrier e-commerce")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur nature marchandise: {e}")
                        raise Exception("Field entry error")
                    
                    # Code NGP
                    try:
                        ngp_input = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//input[contains(@name, ':ngp') and @type='text']"))
                        )
                        ngp_input.clear()
                        ngp_input.send_keys("9999")
                        print(f"      ✓ Code NGP: 9999")
                        hp.sleep(0.5)
                    except Exception as e:
                        print(f"      ❌ Erreur NGP: {e}")
                        raise Exception("Field entry error")
                    
                    # Add NGP
                    try:
                        add_ngp_btn = wait.until(
                            EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_add_ngp')]"))
                        )
                        add_ngp_btn.click()
                        print(f"      ✓ Code NGP ajouté")
                        hp.sleep(1)
                    except Exception as e:
                        print(f"      ❌ Erreur ajout NGP: {e}")
                        raise Exception("Field entry error")
                    
                    # ==================================================================
                    # ÉTAPE: Vérification finale avant validation avec retry
                    # ==================================================================
                    print(f"      🔍 Vérification finale des champs avant validation...")
                    fields_valid = False
                    for verify_attempt in range(3):
                        try:
                            # Vérifier nombre de contenants
                            nbr_contenants_final = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'nbrContenants')]"))
                            )
                            nbr_contenants_value_final = nbr_contenants_final.get_attribute("value")
                            
                            if not nbr_contenants_value_final or int(nbr_contenants_value_final) == 0:
                                if verify_attempt < 2:
                                    print(f"      ⚠️  Tentative {verify_attempt + 1}/3: Nombre de contenants = 0, re-remplissage...")
                                    # Refill the field
                                    nbr_contenants_final.clear()
                                    hp.sleep(0.2)
                                    nbr_contenants_final.send_keys(Keys.CONTROL + "a")
                                    nbr_contenants_final.send_keys(Keys.DELETE)
                                    hp.sleep(0.2)
                                    nbr_contenants_final.send_keys(str(int(dum_data['p'])))
                                    hp.sleep(0.5)
                                    continue
                                else:
                                    print(f"      ❌ ERREUR CRITIQUE: Nombre de contenants = 0 après 3 tentatives!")
                                    raise Exception("Empty field after retries")
                            
                            print(f"      ✓ Nombre contenants vérifié: {nbr_contenants_value_final}")
                            
                            # Vérifier poids brut
                            poids_brut_final = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//input[contains(@name, 'poidBru_input')]"))
                            )
                            poids_brut_value_final = poids_brut_final.get_attribute("value")
                            
                            if not poids_brut_value_final or float(poids_brut_value_final) == 0:
                                if verify_attempt < 2:
                                    print(f"      ⚠️  Tentative {verify_attempt + 1}/3: Poids brut = 0, re-remplissage...")
                                    # Refill the field
                                    poids_brut_final.clear()
                                    hp.sleep(0.2)
                                    poids_brut_final.send_keys(Keys.CONTROL + "a")
                                    poids_brut_final.send_keys(Keys.DELETE)
                                    hp.sleep(0.2)
                                    poids_brut_final.send_keys(str(float(dum_data['p_brut'])))
                                    hp.sleep(0.5)
                                    continue
                                else:
                                    print(f"      ❌ ERREUR CRITIQUE: Poids brut = 0 après 3 tentatives!")
                                    raise Exception("Empty field after retries")
                            
                            print(f"      ✓ Poids brut vérifié: {poids_brut_value_final}")
                            
                            # All fields valid
                            print(f"      ✅ Tous les champs critiques sont remplis correctement")
                            fields_valid = True
                            break
                            
                        except Exception as e:
                            if verify_attempt < 2:
                                print(f"      ⚠️  Tentative {verify_attempt + 1}/3 échouée: {e}")
                                hp.sleep(0.5)
                            else:
                                print(f"      ❌ Erreur vérification finale après 3 tentatives: {e}")
                                raise
                    
                    if not fields_valid:
                        print(f"      ❌ Impossible de valider les champs après 3 tentatives")
                        raise Exception("Field validation error")
                    
                    hp.sleep(0.5)
                    
                    # ==================================================================
                    # ÉTAPE: Valider la ligne marchandise
                    # ==================================================================
                    # Validate line with retry and blocker UI handling
                    print(f"      🔄 Validation de la ligne marchandise...")
                    ligne_validated = False
                    
                    for val_attempt in range(3):
                        try:
                            if val_attempt > 0:
                                print(f"         🔄 Tentative validation {val_attempt + 1}/3...")
                                hp.sleep(1)
                            
                            # Attendre que le blocker UI disparaisse
                            wait_for_ui_blocker_disappear(driver, timeout=10)
                            hp.sleep(0.5)
                            
                            # Chercher le bouton
                            valider_ligne_btn = wait.until(
                                EC.presence_of_element_located((By.XPATH, "//button[contains(@name, 'btn_confirmer_ligne')]"))
                            )
                            
                            # Scroll into view
                            driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", valider_ligne_btn)
                            hp.sleep(0.3)
                            
                            # Attendre que le blocker disparaisse avant de cliquer
                            wait_for_ui_blocker_disappear(driver, timeout=5)
                            
                            # Essayer clic normal puis JavaScript
                            try:
                                if val_attempt == 0:
                                    print(f"         🖱️  Tentative clic Selenium standard...")
                                WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btn_confirmer_ligne')]")))
                                valider_ligne_btn.click()
                                print(f"         ✅ SUCCÈS: Ligne validée (méthode Selenium, tentative {val_attempt + 1})")
                                ligne_validated = True
                                break
                            except Exception as click_err:
                                if val_attempt < 2:
                                    print(f"         ⚠️  Clic Selenium échoué: {click_err}")
                                    print(f"         🔄 Passage à JavaScript fallback...")
                                driver.execute_script("arguments[0].click();", valider_ligne_btn)
                                print(f"         ✅ SUCCÈS: Ligne validée (méthode JavaScript, tentative {val_attempt + 1})")
                                ligne_validated = True
                                break
                            
                        except Exception as e:
                            if val_attempt < 2:
                                print(f"         ❌ Tentative {val_attempt + 1} échouée: {e}")
                            else:
                                print(f"         ❌ Erreur validation ligne après 3 tentatives: {e}")
                    
                    if not ligne_validated:
                        print(f"      ❌ Impossible de valider la ligne marchandise")
                        raise Exception("Validation error")
                    
                    # Attendre que le blocker disparaisse après validation
                    wait_for_ui_blocker_disappear(driver, timeout=10)
                    hp.sleep(2)

                    # Relire la ligne enregistrée (BADR l'a parfois gardée vide) → correction sur place
                    if not ensure_lot_line_saved(driver, dum_data['p'], dum_data['p_brut'], lta_reference_format1):
                        raise Exception("Ligne lot non enregistrée correctement")
                    
                    print(f"   ✅ Lot {dum_index} créé avec succès!")
                    lot_creation_successful = True  # Mark success - exit while loop
                    
                except Exception as lot_error:
                    # Défi JS F5 ASM détecté pendant la saisie du lot (réponse AJAX = page « Please
                    # enable JavaScript… » → voile BlockUI coincé) : retenter le MÊME lot sur cette
                    # page ne peut pas aboutir. On sort tout de suite — l'appelant recharge la page
                    # (script TSPD) puis reprend l'ED au checkpoint.
                    if _f5_abort_lot(dum_index):
                        return False
                    # Error occurred during lot creation
                    retry_attempt += 1
                    
                    error_message = str(lot_error)
                    
                    # Categorize the error type
                    is_field_error = "Field entry error" in error_message or "Field validation error" in error_message or "Empty field" in error_message
                    is_validation_error = "Validation failed" in error_message or "Validation error" in error_message
                    is_selenium_error_bool = is_selenium_error(lot_error)
                    
                    # Decision: Should we retry?
                    if retry_attempt < MAX_LOT_RETRIES:
                        # Determine recovery strategy based on error type
                        if is_field_error:
                            print(f"      ⚠️ Erreur champ détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - Les champs seront re-remplis...")
                            # Reuse current lot form to avoid creating duplicate lot references
                            reuse_current_lot_form = True
                            try:
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                hp.sleep(1)
                            except:
                                pass
                            continue  # Retry the lot in while loop
                            
                        elif is_validation_error:
                            print(f"      ⚠️ Erreur validation détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - La validation sera retentée...")
                            # Reuse current lot form to avoid creating duplicate lot references
                            reuse_current_lot_form = True
                            try:
                                wait_for_ui_blocker_disappear(driver, timeout=5)
                                hp.sleep(1)
                            except:
                                pass
                            continue  # Retry the lot in while loop
                            
                        elif is_selenium_error_bool:
                            print(f"      ⚠️ Erreur Selenium détectée: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - même déclaration, sans refresh...")
                            reuse_current_lot_form = False
                            recover_ed_lot_form(driver, wait, lot_reference)
                            if _f5_abort_lot(dum_index):
                                return False
                            continue  # Retry the lot in while loop

                        else:
                            # Unknown error - same recovery, on the same declaration
                            print(f"      ⚠️ Erreur inconnue: {error_message}")
                            print(f"      🔄 Retry {retry_attempt + 1}/{MAX_LOT_RETRIES} - même déclaration, sans refresh...")
                            reuse_current_lot_form = False
                            recover_ed_lot_form(driver, wait, lot_reference)
                            if _f5_abort_lot(dum_index):
                                return False
                            continue  # Retry the lot in while loop
                    
                    else:
                        # Max retries reached - go to accueil and fail
                        print(f"      ❌ ÉCHEC DÉFINITIF du lot {dum_index} après {MAX_LOT_RETRIES} tentatives")
                        print(f"      🏠 Retour à l'accueil...")
                        driver.switch_to.default_content()
                        return_to_home_after_error(driver)
                        return False

            # Checkpoint tous les N lots: SAUVEGARDER, noter la référence, revenir à l'onglet LTA
            if ed_checkpoint_due(dum_index, len(dum_lots_data)):
                if not ed_lot_checkpoint(driver, wait, lta_folder_path, ckpt_key,
                                         ckpt_lots[:dum_index], ckpt_lots[dum_index:], lta_reference_format1,
                                         search_ds=(shipper_data['serie'], shipper_data['cle'])):
                    driver.switch_to.default_content()
                    return_to_home_after_error(driver)
                    return False

        print(f"\n   ✅ Tous les lots ({len(dum_lots_data)}) créés avec succès!")

        # Save ED
        print("\n💾 Sauvegarde de l'Etat de Dépotage...")
        try:
            sauvegarder_link = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'ui-menuitem-link')]//span[text()='SAUVEGARDER']/parent::a"))
            )
            sauvegarder_link.click()
            ED_SAVE_CLICKED['value'] = True  # un ED est désormais enregistré dans BADR
            print("   ✓ Bouton 'SAUVEGARDER' cliqué")
            hp.sleep(3)
        except Exception as e:
            print(f"   ❌ Erreur sauvegarde: {e}")
            raise Exception("Validation error")
        record_ed_checkpoint(lta_folder_path, ckpt_key, "tous les lots sauvegardés — validation en cours",
                             ckpt_lots, [], read_ed_saved_reference(driver, attempts=2),
                             lta_reference_format1, search_ds=(shipper_data['serie'], shipper_data['cle']))

        # Validate ED
        print("\n✅ Validation de l'Etat de Dépotage...")
        try:
            valider_link = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'ui-menuitem-link')]//span[text()='VALIDER']/parent::a"))
            )
            valider_link.click()
            print("   ✓ Bouton 'VALIDER' cliqué")
            hp.sleep(4)
        except Exception as e:
            print(f"   ❌ Erreur validation: {e}")
            raise Exception("Validation error")

        # Check validation result
        print("\n🔍 Vérification du résultat de validation...")
        try:
            hp.sleep(2)
            error_containers = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error")
            
            if error_containers and len(error_containers) > 0:
                error_details = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                if error_details and len(error_details) > 0:
                    non_empty_errors = [d.text.strip() for d in error_details if d.text and d.text.strip()]
                    if non_empty_errors:
                        error_message = non_empty_errors[0]
                        print(f"   ❌ Erreur validation: {error_message}")
                        validated = False
                        # Ligne(s) de lot mal enregistrée(s) → corriger dans CE MÊME ED puis revalider
                        if parse_lot_line_errors(non_empty_errors):
                            expected_lots = [
                                {'reference': f"{lta_reference_format1}/"
                                              f"{d['split_id'] if d.get('is_split') and d.get('split_id') else d['dum_number']}",
                                 'p': d['p'], 'p_brut': d['p_brut']}
                                for d in dum_lots_data]
                            validated, _remaining = repair_lot_errors_and_revalidate(
                                driver, wait, non_empty_errors, expected_lots, lta_reference_format1)
                        if not validated:
                            raise Exception("Validation error")
                    else:
                        print("   ℹ️  Conteneur d'erreur sans message (ignoré)")
            
            print("   ✓ Validation réussie!")
            
            # Extract DS reference and save to config
            for extract_attempt in range(3):
                try:
                    if extract_attempt > 0:
                        hp.sleep(1)
                    
                    reference_table = wait.until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, "table.reference"))
                    )
                    # Re-find rows to avoid stale element
                    rows = reference_table.find_elements(By.TAG_NAME, "tr")
                    if len(rows) >= 2:
                        # Re-find cells immediately
                        data_row_cells = rows[1].find_elements(By.TAG_NAME, "td")
                        if len(data_row_cells) >= 5:
                            serie_value = data_row_cells[3].text.strip()
                            cle_value = data_row_cells[4].text.strip()
                            serie_clean = str(int(serie_value)) if serie_value.isdigit() else serie_value
                            ds_reference = f"{serie_clean}{cle_value}"
                            print(f"   ✓ Référence DS: {ds_reference}")
                            
                            # Sauvegarder le DS validé dans le config partiel
                            lta_name = os.path.basename(lta_folder_path)
                            parent_dir = os.path.dirname(lta_folder_path) or "."
                            save_ds_validated_to_partial_config(parent_dir, lta_name, partial_number, ds_reference)
                            break
                except Exception as e:
                    if extract_attempt < 2:
                        if "stale element" in str(e).lower():
                            continue
                    else:
                        print(f"   ⚠️  Erreur extraction référence après 3 tentatives: {e}")
            
            print(f"\n✅ Etat de Dépotage PARTIEL {partial_number} créé avec succès!")
            record_ed_checkpoint(lta_folder_path, ckpt_key, "validé", ckpt_lots, [], None,
                                 lta_reference_format1)
            
        except Exception as e:
            print(f"   ❌ Erreur vérification validation: {e}")
            raise Exception("Validation error")

        # Exit iframe
        driver.switch_to.default_content()
        print("   ✓ Sorti de l'iframe")

        return True

    except Exception as e:
        print(f"\n❌ Erreur création ED partiel: {e}")
        traceback.print_exc()
        try:
            driver.switch_to.default_content()
        except:
            pass
        return False

def read_shipper_from_txt(txt_file_path):
    """Extract shipper name, LTA reference, and DS MEAD reference data from .txt file
    
    Supports TWO file formats:
    
    Format 1 - Simple 3-line format (for signed LTAs):
        Line 1: Shipper company name (e.g., "JIANGSU MINQIAN TECHNOLOGY CO., LTD")
        Line 2: Serie + Cle (e.g., "2793 X")
        Line 3: Loading location (e.g., "ABOU DHABI INT")
    
    Format 2 - OCR extraction format (6+ lines):
        Line 1: Separator "-------------"
        Line 2: LTA folder name (e.g., "9eme LTA_ocr_textbsed")
        Line 3: LTA reference without prefix (e.g., "60738318932")
        Line 4: LTA reference with prefix (e.g., "607-38318932/1")
        Line 5: Empty line
        Line 6: Shipper company name (e.g., "JIANGSU MINQIAN TECHNOLOGY CO., LTD")
        Line 7+: Optional DS MEAD data
    
    Returns:
        dict: {
            'shipper_name': str,
            'lta_reference': str (format: "607-38318932/1"),
            'lta_reference_clean': str (format: "607-38318932" without /1),
            'has_ds_mead': bool,
            'serie': str or None,
            'cle': str or None,
            'loading_location': str or None
        }
    """
    try:
        with open(txt_file_path, 'r', encoding='utf-8') as f:
            all_lines = f.readlines()
        
        # Remove empty lines and strip whitespace
        lines = [line.strip() for line in all_lines if line.strip()]
        
        if len(lines) < 1:
            print(f"   ❌ Fichier vide: {txt_file_path}")
            return None
        
        # Detect format: Check if line 1 starts with "---" (Format 2) or is company name (Format 1)
        is_ocr_format = lines[0].startswith('---') if len(lines) > 0 else False
        
        # FORMAT 1: Simple 3-line format (shipper, serie+cle, location)
        if not is_ocr_format and len(lines) >= 2:
            print(f"   📄 Format détecté: Simple 3-line format")
            shipper_name = lines[0]
            
            # Parse line 2 for serie + cle (e.g., "2793 X")
            has_ds_mead = False
            serie = None
            cle = None
            loading_location = None
            
            parts = lines[1].split()
            if len(parts) == 2 and parts[0].isdigit() and len(parts[1]) == 1:
                has_ds_mead = True
                serie = parts[0]
                cle = parts[1]
                print(f"   ✓ DS MEAD détecté - Série: {serie}, Clé: {cle}")
            
            # Line 3 is loading location (if exists)
            if len(lines) >= 3:
                loading_location = lines[2]
                print(f"   ✓ Lieu de chargement: {loading_location}")
            
            # LTA reference not available in this format - extract from filename
            # Filename format: "2eme_LTA_shipper_name.txt" -> extract "2eme LTA"
            lta_name = os.path.basename(txt_file_path).replace('_shipper_name.txt', '').replace('_', ' ')
            lta_reference = f"UNKNOWN/{lta_name}"  # Placeholder
            lta_reference_clean = "UNKNOWN"
            
            return {
                'shipper_name': shipper_name,
                'lta_reference': lta_reference,
                'lta_reference_clean': lta_reference_clean,
                'has_ds_mead': has_ds_mead,
                'serie': serie,
                'cle': cle,
                'loading_location': loading_location
            }
        
        # FORMAT 2: OCR extraction format (6+ lines)
        if len(lines) < 4:
            print(f"   ❌ Fichier incomplet: {txt_file_path}")
            print(f"      Attendu: Format 1 (3 lignes) ou Format 2 (6+ lignes)")
            print(f"      Trouvé: {len(lines)} ligne(s)")
            return None
        # FORMAT 2: OCR extraction format (6+ lines)
        if len(lines) < 4:
            print(f"   ❌ Fichier incomplet: {txt_file_path}")
            print(f"      Attendu: Format 1 (3 lignes) ou Format 2 (6+ lignes)")
            print(f"      Trouvé: {len(lines)} ligne(s)")
            return None
        
        print(f"   📄 Format détecté: OCR extraction format (6+ lignes)")
        
        # Extract LTA reference from line 4 (index 3)
        # Format: "607-38318932/1"
        lta_reference_full = lines[3]
        
        # Clean version without /1
        lta_reference_clean = lta_reference_full.split('/')[0] if '/' in lta_reference_full else lta_reference_full
        
        # Extract shipper name from line 6 (index 5)
        shipper_name = lines[5] if len(lines) > 5 else lines[0]
        
        # Check for DS MEAD reference (optional, would be after shipper name)
        # Look for line with pattern "XXXX Y" (serie + cle)
        has_ds_mead = False
        serie = None
        cle = None
        loading_location = None
        
        # Check lines after shipper name for DS MEAD info
        for i in range(6, min(len(lines), 10)):
            line = lines[i]
            parts = line.split()
            # DS MEAD format: "2666 M" (number followed by single letter)
            if len(parts) == 2 and parts[0].isdigit() and len(parts[1]) == 1:
                has_ds_mead = True
                serie = parts[0]
                cle = parts[1]
                # Next line might be loading location
                if i + 1 < len(lines):
                    loading_location = lines[i + 1]
                break
        
        if has_ds_mead:
            print(f"   ✓ LTA {lta_reference_clean} avec DS MEAD - Série: {serie}, Clé: {cle}")
        else:
            print(f"   ✓ LTA {lta_reference_clean} sans DS MEAD")
        
        return {
            'shipper_name': shipper_name,
            'lta_reference': lta_reference_full,
            'lta_reference_clean': lta_reference_clean,
            'has_ds_mead': has_ds_mead,
            'serie': serie,
            'cle': cle,
            'loading_location': loading_location
        }
        
    except Exception as e:
        print(f"   ❌ Erreur lecture shipper depuis {txt_file_path}: {e}")
        traceback.print_exc()
        return None

def read_dum_data_from_summary(summary_excel_path):
    """Read all DUM/Sheet data from summary_file Excel
    Returns: list of dicts with keys: sheet_name, total_pieces, total_value, 
             total_gross_weight, total_freight, insurance, cartons
    """
    try:
        # Fermer le fichier Excel s'il est ouvert
        close_excel_file(summary_excel_path)
        
        wb = load_workbook(summary_excel_path, data_only=True)
        
        # Find the sheet with the summary table (usually first sheet or named 'Summary')
        if 'Summary' in wb.sheetnames:
            ws = wb['Summary']
        else:
            ws = wb.active
        
        dum_list = []
        
        # Find header row (contains "Sheet Name", "Total Pieces", etc.)
        header_row = None
        for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=20), start=1):
            cell_values = [str(cell.value).lower() if cell.value else '' for cell in row]
            if 'sheet' in ' '.join(cell_values) and 'total' in ' '.join(cell_values):
                header_row = row_idx
                break
        
        if not header_row:
            print("   ⚠️  Impossible de trouver l'en-tête du tableau dans summary_file")
            return []
        
        # Read header to find column indices
        headers = {}
        for col_idx, cell in enumerate(ws[header_row], start=1):
            header_text = str(cell.value).lower().strip() if cell.value else ''
            if 'sheet' in header_text or 'nom' in header_text:
                headers['sheet_name'] = col_idx
            elif 'pieces' in header_text or 'nombre' in header_text:
                headers['total_pieces'] = col_idx
            elif 'value' in header_text or 'valeur' in header_text:
                headers['total_value'] = col_idx
            elif 'gross' in header_text or 'brut' in header_text or 'poid' in header_text:
                headers['total_gross_weight'] = col_idx
            elif 'freight' in header_text or 'fret' in header_text:
                headers['total_freight'] = col_idx
            elif 'insurance' in header_text or 'assurance' in header_text:
                headers['insurance'] = col_idx
            elif 'carton' in header_text or 'colis' in header_text:
                headers['cartons'] = col_idx
            elif 'position' in header_text:
                headers['total_positions'] = col_idx
        
        print(f"   📊 Colonnes trouvées: {headers}")
        
        # Read data rows
        for row in ws.iter_rows(min_row=header_row + 1, values_only=True):
            if not row or not row[headers.get('sheet_name', 0) - 1]:
                continue  # Skip empty rows
            
            # Arrondir les valeurs décimales à 2 chiffres pour éviter les erreurs de précision flottante
            total_value = row[headers.get('total_value', 3) - 1] if 'total_value' in headers else 0
            if isinstance(total_value, (int, float)):
                total_value = round(float(total_value), 2)
            
            total_gross_weight = row[headers.get('total_gross_weight', 4) - 1] if 'total_gross_weight' in headers else 0
            if isinstance(total_gross_weight, (int, float)):
                total_gross_weight = round(float(total_gross_weight), 2)
            
            total_freight = row[headers.get('total_freight', 5) - 1] if 'total_freight' in headers else 0
            if isinstance(total_freight, (int, float)):
                total_freight = round(float(total_freight), 2)
            
            insurance = row[headers.get('insurance', 6) - 1] if 'insurance' in headers else 0
            if isinstance(insurance, (int, float)):
                insurance = round(float(insurance), 2)
            
            dum_data = {
                'sheet_name': row[headers.get('sheet_name', 1) - 1],
                'total_pieces': row[headers.get('total_pieces', 2) - 1] if 'total_pieces' in headers else 0,
                'total_value': total_value,
                'total_gross_weight': total_gross_weight,
                'total_freight': total_freight,
                'insurance': insurance,
                'cartons': row[headers.get('cartons', 7) - 1] if 'cartons' in headers else 0,
                'total_positions': row[headers.get('total_positions', 8) - 1] if 'total_positions' in headers else 0,  # Nombre de contenants (P)
            }
            
            dum_list.append(dum_data)
        
        print(f"   ✓ {len(dum_list)} DUMs trouvés dans summary_file")
        return dum_list
        
    except Exception as e:
        print(f"   ❌ Erreur lecture summary_file: {e}")
        traceback.print_exc()
        return []

def is_selenium_error(error):
    """
    Determine if an error is a Selenium/UI interaction error that should trigger a retry,
    vs a logical/business error that should skip to next DUM.
    
    Args:
        error: Exception object or error message string
        
    Returns:
        bool: True if it's a Selenium error (should retry), False if logical error (skip)
    """
    error_str = str(error).lower()
    error_type = type(error).__name__ if hasattr(error, '__name__') else str(type(error)).lower()
    
    # Selenium errors that should trigger retry
    selenium_error_keywords = [
        'element click intercepted',
        'element not interactable',
        'timeout',
        'stale element reference',
        'no such element',
        'element is not attached',
        'invalid element state',
        'webdriver exception',
        'session not created',
        'target window already closed',
        'unable to locate element',
        'element not visible',
        'move target out of bounds'
    ]
    
    # Check error message
    for keyword in selenium_error_keywords:
        if keyword in error_str:
            return True
    
    # Check error type
    selenium_error_types = [
        'timeoutexception',
        'nosuchelementexception',
        'elementnotinteractableexception',
        'elementclickinterceptedexception',
        'stalerelementreferenceexception',
        'invalidargumentexception',
        'webdriverexception'
    ]
    
    if any(err_type in error_type.lower() for err_type in selenium_error_types):
        return True
    
    # Logical errors that should NOT trigger retry (skip to next DUM)
    logical_error_keywords = [
        'fichier excel introuvable',
        'file not found',
        'poids',
        'weight',
        'validation',
        'invalid data',
        'missing data',
        'données manquantes'
    ]
    
    # If it's clearly a logical error, return False
    for keyword in logical_error_keywords:
        if keyword in error_str:
            return False
    
    # Default: if unsure, assume it's a Selenium error (safer to retry)
    return True

def fill_declaration_form(driver, shipper_name, dum_data, lta_folder_path, lta_reference_clean):
    """Fill the declaration form with shipper name and DUM data
    
    Args:
        driver: Selenium WebDriver instance (already in iframe context)
        shipper_name: Shipper company name (string)
        dum_data: Dict with keys: sheet_name, total_value, total_gross_weight, total_freight, insurance, total_positions
        lta_folder_path: Path to LTA folder containing Sheet Excel files
        lta_reference_clean: LTA reference without /1 suffix (e.g., "607-38318932")
    """
    try:
        wait = WebDriverWait(driver, 15)
        
        print(f"\n📝 Remplissage du formulaire pour {dum_data.get('sheet_name', 'DUM')}...")
        print(f"   📋 LTA Reference: {lta_reference_clean}")
        
        # 1. Shipper Name
        print("   1️⃣ Nom expéditeur...")
        shipper_input = wait.until(
            EC.presence_of_element_located((By.ID, "mainTab:form0:nomOperateurExpediteur"))
        )
        shipper_input.clear()
        shipper_input.send_keys(shipper_name)
        print(f"      ✓ Expéditeur: {shipper_name}")
        hp.sleep(0.5)
        
        # 2. Total Value
        print("   2️⃣ Montant total...")
        total_value_input = wait.until(
            EC.presence_of_element_located((By.ID, "mainTab:form0:montTotalNumber_input"))
        )
        total_value_input.clear()
        total_value_input.send_keys(str(dum_data.get('total_value', 0)))
        print(f"      ✓ Valeur totale: {dum_data.get('total_value', 0)}")
        hp.sleep(0.5)
        
        # 3. Total Gross Weight
        print("   3️⃣ Poids brut total...")
        gross_weight_input = wait.until(
            EC.presence_of_element_located((By.ID, "mainTab:form0:poidBrutTotal_input"))
        )
        gross_weight_input.clear()
        gross_weight_input.send_keys(str(dum_data.get('total_gross_weight', 0)))
        print(f"      ✓ Poids brut: {dum_data.get('total_gross_weight', 0)}")
        hp.sleep(0.5)
        
        # 4. Freight Amount
        print("   4️⃣ Montant fret...")
        freight_input = wait.until(
            EC.presence_of_element_located((By.ID, "mainTab:form0:montantFret_input"))
        )
        freight_input.clear()
        freight_input.send_keys(str(dum_data.get('total_freight', 0)))
        print(f"      ✓ Fret: {dum_data.get('total_freight', 0)}")
        hp.sleep(0.5)
        
        # 5. Insurance Amount
        print("   5️⃣ Montant assurance...")
        insurance_input = wait.until(
            EC.presence_of_element_located((By.ID, "mainTab:form0:mntAssuranceNumber_input"))
        )
        insurance_input.clear()
        insurance_input.send_keys(str(dum_data.get('insurance', 0)))
        print(f"      ✓ Assurance: {dum_data.get('insurance', 0)}")
        hp.sleep(0.5)
        
        # 6. Credit Removal Selection (select the only available option)
        print("   6️⃣ Crédit d'enlèvement...")
        try:
            # Click on the dropdown trigger
            credit_trigger = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "div#mainTab\\:form0\\:choixCdeId div.ui-selectonemenu-trigger"))
            )
            credit_trigger.click()
            print("      ✓ Dropdown crédit ouvert")
            hp.sleep(1)
            
            # Select the option "3095361 - National - 30"
            # L'option devrait apparaître dans une liste ul.ui-selectonemenu-items
            credit_option = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//li[@data-label='3095361 - National - 30']"))
            )
            credit_option.click()
            print("      ✓ Crédit: 3095361 - National - 30")
        except Exception as e:
            print(f"      ⚠️  Erreur sélection crédit (méthode UI): {e}")
            # Alternative method: Use JavaScript to select the option in the hidden select
            try:
                print("      🔄 Tentative avec JavaScript...")
                # Sélectionner l'option via JavaScript
                js_code = """
                var select = document.getElementById('mainTab:form0:choixCdeId_input');
                select.value = '3095361';
                // Déclencher l'événement change pour que PrimeFaces détecte le changement
                var event = new Event('change', { bubbles: true });
                select.dispatchEvent(event);
                
                // Mettre à jour le label visible
                var label = document.getElementById('mainTab:form0:choixCdeId_label');
                label.textContent = '3095361 - National - 30';
                """
                driver.execute_script(js_code)
                hp.sleep(0.5)
                print("      ✓ Crédit sélectionné via JavaScript")
            except Exception as e2:
                print(f"      ❌ Impossible de sélectionner le crédit: {e2}")
                print("      ⚠️  Continuons sans crédit sélectionné...")
        
        hp.sleep(1)
        
        print(f"\n   ✅ Formulaire initial rempli pour {dum_data.get('sheet_name', 'DUM')}")
        
        # ==================================================================
        # ÉTAPE 2: Naviguer vers l'onglet "Articles"
        # ==================================================================
        print("\n   📑 Navigation vers l'onglet 'Articles'...")
        
        # Attendre que le voile UI (BlockUI « Traitement en cours… ») disparaisse : cadre courant
        # ET document racine (viewBlock de hab_index.xhtml, qui couvre toute l'iframe).
        wait_for_ui_blocker_disappear(driver, timeout=5)
        hp.sleep(1)

        # Attendre la fin des requêtes AJAX en vol (ex. mise à jour PrimeFaces déclenchée par
        # le choix du crédit d'enlèvement) : ne pas cliquer l'onglet pendant une mise à jour.
        try:
            _wait_ajax_idle(driver, timeout=5)
        except hp.BadrBlocked:
            raise
        except Exception:
            pass
        
        # Tentative avec retry + VÉRIFICATION que l'onglet est réellement activé
        # (panneau #mainTab:tab1 affiché). Sans cette vérification, un clic qui n'activait
        # pas l'onglet laissait attendre 15 s l'input d'upload (absent du DOM) puis
        # déclenchait un retour à l'accueil en navigation directe → rejet F5.
        max_retries = 3
        articles_navigation_success = False
        for attempt in range(max_retries):
            try:
                wait_for_ui_blocker_disappear(driver, timeout=5)
                _wait_ajax_idle(driver, timeout=3)
                for _btn in driver.find_elements(By.CSS_SELECTOR, "a.ui-messages-close"):
                    try:
                        if _btn.is_displayed():
                            _btn.click()
                            hp.sleep(0.25)
                    except Exception:
                        pass
                articles_tab = wait.until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, "a[href='#mainTab:tab1']"))
                )
                # Scroll pour s'assurer que l'élément est visible
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", articles_tab)
                hp.sleep(0.5)
                # Ne jamais cliquer (ni en JS) à travers le voile « Traitement en cours… » :
                # un humain attend qu'il parte. Le clic JS contournerait l'overlay et
                # enverrait la requête de l'onglet pendant que la page est bloquée.
                _voiles = _visible_blockers(driver)
                if _voiles:
                    print(f"      ⏳ Voile « Traitement en cours… » encore affiché ({', '.join(_voiles)[:110]}) —"
                          f" clic différé (tentative {attempt + 1}/{max_retries})")
                    if attempt < max_retries - 1:
                        hp.sleep(2)
                        continue
                    break
                if attempt < max_retries - 1:
                    articles_tab.click()
                    print(f"      ✓ Onglet 'Articles' cliqué (tentative {attempt + 1}/{max_retries})")
                else:
                    # Dernière tentative avec JavaScript
                    print("      ⚠️  Selenium échoué, utilisation de JavaScript...")
                    driver.execute_script("arguments[0].click();", articles_tab)
                    print("      ✓ Onglet 'Articles' cliqué (via JavaScript)")
                hp.sleep(2)
                wait_for_ui_blocker_disappear(driver, timeout=5)
                _chk = _frame_probe(driver) or {}
                if _chk.get('login'):
                    print("      🔐 Le cadre courant affiche la page de connexion (session expirée ?)")
                    return False
                try:
                    panel_ok = driver.find_element(By.ID, "mainTab:tab1").is_displayed()
                except Exception:
                    panel_ok = False
                if panel_ok:
                    print("      ✓ Onglet 'Articles' actif (panneau mainTab:tab1 affiché)")
                    articles_navigation_success = True
                    break
                print(f"      ⚠️  Onglet 'Articles' non activé (tentative {attempt + 1}/{max_retries})")
                hp.sleep(1)
            except hp.BadrBlocked:
                raise
            except Exception as e:
                print(f"      ⏳ Erreur clic (tentative {attempt + 1}/{max_retries}): {str(e)[:120]}")
                hp.sleep(2)

        if not articles_navigation_success:
            print("      ❌ Échec navigation vers l'onglet 'Articles' après 3 tentatives — diagnostic :")
            _diag = _frame_probe(driver) or {}
            print(f"         • cadre: {str(_diag.get('url', ''))[:130]} | titre: {str(_diag.get('title', ''))[:80]}")
            print(f"         • onglets: {', '.join(_diag.get('tabs') or []) or '(aucun)'}")
            print(f"         • extrait: {str(_diag.get('body', ''))[:200]!r}")
            _vb = _visible_blockers(driver)
            print(f"         • voiles visibles: {', '.join(_vb) if _vb else '(aucun)'}")
            return False

        # ==================================================================
        # ÉTAPE 3: Upload du fichier Excel correspondant (Sheet X.xlsx)
        # ==================================================================
        print(f"\n   📤 Upload du fichier Excel pour {dum_data.get('sheet_name', 'DUM')}...")
        
        # Trouver le fichier Sheet correspondant dans le dossier LTA (recherche exacte)
        sheet_name = dum_data.get('sheet_name', '')
        
        # Utiliser la fonction helper pour recherche exacte (évite de matcher "Sheet 10" pour "Sheet 1")
        sheet_file_path = find_exact_sheet_file(lta_folder_path, sheet_name)
        
        if not sheet_file_path:
            print(f"      ❌ Fichier Excel introuvable pour {sheet_name}")
            print(f"         Recherche exacte: Sheet avec numéro correspondant à '{sheet_name}'")
            
            # NETTOYAGE: Retourner à l'accueil avant de quitter
            print("\n   🏠 Nettoyage: Retour à l'accueil...")
            try:
                badr_return_to_home(driver, label="Nettoyage: retour à l'accueil")
            except hp.BadrBlocked:
                raise
            except Exception as cleanup_err:
                print(f"      ⚠️  Erreur nettoyage: {cleanup_err}")
            
            return False
        
        print(f"      ✓ Fichier trouvé: {os.path.basename(sheet_file_path)}")
        
        # Upload du fichier — attente robuste (ID historique puis repli input[type=file])
        upload_since_ms = 0
        try:
            file_input, _fsel, _fail = _wait_upload_input(driver, timeout=12)
            if file_input is None:
                print(f"      ❌ Input d'upload introuvable ({_fail}) — diagnostic :")
                _diag = _frame_probe(driver) or {}
                print(f"         • cadre: {str(_diag.get('url', ''))[:130]} | titre: {str(_diag.get('title', ''))[:80]}")
                print(f"         • onglets: {', '.join(_diag.get('tabs') or []) or '(aucun)'}")
                print(f"         • extrait: {str(_diag.get('body', ''))[:200]!r}")
                return False
            print(f"      ✓ Champ fichier trouvé: {_fsel}")

            # Convertir le chemin en chemin absolu Windows
            absolute_path = os.path.abspath(sheet_file_path)
            print(f"        Chemin absolu: {absolute_path}")

            # Horloge du navigateur AVANT la sélection du fichier : sert à retrouver le
            # POST multipart de l'upload dans le journal XHR (__badrXhr/__badrOpen).
            try:
                upload_since_ms = int(driver.execute_script("return Date.now();"))
            except hp.BadrBlocked:
                raise
            except Exception:
                upload_since_ms = int((time.time() - 1.0) * 1000)

            file_input.send_keys(absolute_path)
            print(f"      ✓ Fichier uploadé: {os.path.basename(sheet_file_path)}")

            # Ancien code : hp.sleep(3) puis lecture d'une table au sélecteur JSF figé
            # (« j_id_3p_y7 », jamais trouvé → faux « Aucune donnée trouvée ») et attente
            # d'un « div.ui-blockui » caché (retour immédiat). On attend désormais le VRAI
            # POST XHR multipart du composant p:fileUpload (blueimp), puis ses effets.
            _up_status, _up_info = _wait_sheet_upload_done(driver, upload_since_ms)
            if _up_status == 'no-xhr':
                # Envoi non automatique : le fichier reste en attente dans le composant et
                # il faut cliquer son bouton « Upload » (comme dans l'onglet Documents).
                _start_btn = _sheet_upload_start_button(driver)
                if _start_btn is not None:
                    print("      ⚠️  Aucun envoi automatique détecté — clic sur le bouton « Upload » du composant...")
                    _safe_click(driver, _start_btn)
                    _up_status, _up_info = _wait_sheet_upload_done(driver, upload_since_ms)
            if _up_status == 'ok':
                print(f"      ✓ Envoi Sheet terminé: POST {str(_up_info.get('u') or '')[:90]} → "
                      f"{_up_info.get('s')} ({_up_info.get('n', 0)} o, {_up_info.get('d', 0)} ms)")
            elif _up_status == 'challenge':
                print("      🧩 Défi JavaScript F5 ASM en réponse à l'upload du Sheet "
                      f"(support ID {_up_info.get('sid') or f5_challenge_support_id() or '?'}) — "
                      f"rechargement complet de la page")
                try:
                    solve_f5_challenge_by_reload(driver)
                except hp.BadrBlocked:
                    raise
                except Exception as f5_err:
                    print(f"      ⚠️  Rechargement après défi F5: {f5_err}")
                return False
            elif _up_status == 'http':
                print(f"      ⚠️  Upload Sheet terminé avec un statut inattendu: POST "
                      f"{str(_up_info.get('u') or '')[:90]} → {_up_info.get('s')} "
                      f"({_up_info.get('n', 0)} o, {_up_info.get('d', 0)} ms)")
            elif _up_status == 'timeout':
                print("      ⚠️  POST d'upload du Sheet toujours en cours après le délai d'attente")
            else:
                print("      ⚠️  Aucun POST d'upload du Sheet détecté (aucun bouton « Upload » actionnable) — poursuite")
                for _m in _upload_page_messages(driver)[:4]:
                    print(f"         ↳ message affiché: {_m[:200]}")

        except hp.BadrBlocked:
            raise
        except Exception as e:
            print(f"      ❌ Erreur upload fichier: {e}")
            return False

        # ==================================================================
        # ÉTAPE 4: Validation du nombre total de positions
        # ==================================================================
        print(f"\n   ✅ Validation du nombre de positions...")
        
        # Récupérer le nombre de positions attendu depuis summary_file
        expected_positions = dum_data.get('total_positions', 0)
        print(f"      📊 Positions attendues (summary_file): {expected_positions}")
        
        # Attendre les VRAIES lignes du tableau des articles (datatable PrimeFaces re-rendue
        # par AJAX après l'upload ; l'ID auto-généré par JSF change d'une session à l'autre).
        _art = _wait_articles_table_rows(driver, timeout=15)
        _art_total = int((_art or {}).get('total') or 0)
        if _art_total <= 0:
            print("      ⚠️  Aucune ligne d'article affichée après l'upload")
            for _m in _upload_page_messages(driver)[:5]:
                print(f"         ↳ message affiché: {_m[:200]}")
        else:
            _tab_txt = ", ".join(
                f"{(t.get('id') or t.get('cls') or '?')[:60]}={t.get('n')}"
                for t in ((_art or {}).get('tables') or [])[:4])
            print(f"      📋 {_art_total} ligne(s) d'article(s) affichée(s) [{_tab_txt}]")
            _cells = (_art or {}).get('first') or []
            if len(_cells) >= 3:
                system_positions_text = str(_cells[2]).strip()
                try:
                    system_positions = int(system_positions_text)
                    print(f"      🔢 Positions calculées (système): {system_positions}")
                    if expected_positions == 0:
                        print(f"      ⚠️  Pas de validation possible (expected_positions = 0)")
                    elif system_positions == expected_positions:
                        print(f"      ✅ VALIDATION OK: {system_positions} = {expected_positions}")
                    else:
                        print(f"      ⚠️  DIVERGENCE: Système={system_positions}, Attendu={expected_positions}")
                        print(f"         ↳ 1re ligne: {' | '.join(str(c)[:30] for c in _cells[:7])}")
                except ValueError:
                    print(f"      ⚠️  Colonne 3 non numérique ('{system_positions_text[:40]}') — "
                          f"1re ligne: {' | '.join(str(c)[:30] for c in _cells[:7])}")
            else:
                print(f"      ⚠️  Moins de 3 colonnes dans la 1re ligne ({len(_cells)})")
        
        # Attendre que l'overlay de blocage disparaisse après l'upload
        print("\n   ⏳ Attente de la fin du traitement de l'upload...")
        try:
            _blocker_gone = wait_for_ui_blocker_disappear(driver, timeout=20)
            if _blocker_gone:
                print("      ✓ Traitement terminé")
                hp.sleep(1)  # Petite pause supplémentaire pour la stabilité
            elif f5_challenge_seen():
                # Défi F5 ASM : le voile BlockUI ne partira jamais sur cette page → même
                # traitement que pour l'ED : rechargement complet (script TSPD), le DUM
                # sera retenté depuis l'accueil (aucune déclaration n'est encore validée).
                print("      🧩 Défi JavaScript F5 ASM pendant le traitement de l'upload "
                      f"(support ID {f5_challenge_support_id() or '?'}) — rechargement complet...")
                try:
                    solve_f5_challenge_by_reload(driver)
                except hp.BadrBlocked:
                    raise
                except Exception as f5_err:
                    print(f"      ⚠️  Rechargement après défi F5: {f5_err}")
                return False
            else:
                print("      ⚠️  Voile BlockUI toujours visible après 20 s — poursuite (diagnostic ci-dessus)")
        except hp.BadrBlocked:
            raise
        except Exception as e:
            print(f"      ⚠️  Timeout attente blocker (peut être déjà disparu): {e}")
            # Continuer quand même
        
        # ==================================================================
        # ÉTAPE 5: Vérification Carton et Workflow "Demandes diverses" (Conditionnel)
        # ==================================================================
        carton_value = dum_data.get('cartons', 0)
        print(f"\n   📦 Vérification de la valeur Carton: {carton_value}")
        
       
        # print(f"      ✓ Carton ({carton_value}) ≠ 13 → Traitement 'Demandes diverses'")
        
        # ÉTAPE 5.2: Naviguer vers "Demandes diverses"
        print("\n   📋 Navigation vers l'onglet 'Demandes diverses'...")
        if not switch_to_declaration_tab(driver, "tab4", "Demandes diverses"):
            print("      ❌ Onglet 'Demandes diverses' NON activé — arrêt de ce DUM")
            return False

        # ÉTAPE 5.3: Cliquer sur le lien "Autre(01)"
        print("\n   🔗 Clic sur 'Autre(01)'...")
        try:
            # Utiliser XPath avec le texte au lieu de l'ID dynamique
            autre_link = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//a[contains(text(), 'Autre(01)')]"))
            )
            # Essayer clic JavaScript car le clic normal peut être intercepté
            try:
                driver.execute_script("arguments[0].click();", autre_link)
                print("      ✓ Lien 'Autre(01)' cliqué (via JavaScript)")
            except:
                autre_link.click()
                print("      ✓ Lien 'Autre(01)' cliqué")
            hp.sleep(2)
        except Exception as e:
            print(f"      ❌ Erreur clic 'Autre(01)': {e}")
            # Essayer méthode alternative: chercher dans le tableau
            try:
                print("      🔄 Tentative alternative...")
                autre_link_alt = driver.find_element(By.XPATH, "//td[@role='gridcell']//a[contains(@class, 'ui-commandlink') and contains(text(), 'Autre')]")
                driver.execute_script("arguments[0].click();", autre_link_alt)
                print("      ✓ Lien 'Autre(01)' cliqué (méthode alternative)")
                hp.sleep(2)
            except Exception as e2:
                print(f"      ❌ Erreur méthode alternative: {e2}")
                return False
        
        # ÉTAPE 5.4: Modifier le textarea avec le préfixe LTA et la valeur Carton
        print(f"\n   ✏️  Mise à jour du texte avec LTA N° {lta_reference_clean}...")
        
        # Attendre que le blocker UI disparaisse après le clic
        try:
            wait.until(
                EC.invisibility_of_element_located((By.CSS_SELECTOR, "div.ui-blockui"))
            )
            hp.sleep(1)
        except:
            hp.sleep(2)  # Fallback: attendre 2 secondes
        
        # Utiliser directement la méthode qui fonctionne (recherche par pattern d'ID)
        try:
            print("      🔍 Recherche du textarea par pattern d'ID...")
            textarea = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//textarea[contains(@id, 'mainTab:form4:j_id') and contains(@class, 'ui-inputtextarea')]"))
            )
            
            # Scroll pour s'assurer que l'élément est visible
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", textarea)
            hp.sleep(0.5)
            
            # Lire le texte actuel - essayer plusieurs méthodes
            current_text = textarea.get_attribute("value")
            if not current_text or current_text.strip() == "":
                # Essayer de lire via JavaScript
                current_text = driver.execute_script("return arguments[0].value;", textarea)
            if not current_text or current_text.strip() == "":
                # Essayer textContent comme dernier recours
                current_text = driver.execute_script("return arguments[0].textContent;", textarea)
            
            print(f"      📄 Texte actuel: {current_text}")
            
            # Si le texte actuel ne contient pas "SOIT", utiliser le texte par défaut
            if not current_text or "SOIT" not in current_text:
                print("      ⚠️  Texte actuel invalide ou vide, utilisation du pattern par défaut")
                current_text = f"SOIT {carton_value} CARTON  NS SOLL LA DISP DES FORM CCEC"
            else:
                # Construire le nouveau texte avec préfixe LTA
                # Format: "LTA N° 72-73799132 SOIT {carton_value} CARTON.NS SOLL LA DISP DES FORM CCEC"
                # (tolère aussi "COLIS" dans un texte déjà présent sur la déclaration,
                # écrit par une version précédente de l'app, et le convertit en CARTON)
                current_text = re.sub(r'SOIT\s+\d+\s+(?:COLIS|CARTON)', f'SOIT {carton_value} CARTON', current_text)
                # Retirer le préfixe LTA existant s'il y en a un
                current_text = re.sub(r'^LTA N°\s+\d+[-\d]*\s*', '', current_text)
            
            new_text = f"LTA N° {lta_reference_clean} {current_text}"
            
            # Mettre à jour le textarea - essayer d'abord avec Selenium, puis JavaScript si échoue
            try:
                textarea.clear()
                hp.sleep(0.3)
                textarea.send_keys(new_text)
                print(f"      ✓ Texte mis à jour (Selenium): {new_text}")
            except Exception as selenium_error:
                print(f"      ⚠️  Selenium échoué, utilisation de JavaScript: {selenium_error}")
                # Utiliser JavaScript pour modifier le textarea
                driver.execute_script("""
                    var textarea = arguments[0];
                    textarea.value = arguments[1];
                    // Déclencher les événements pour que le framework détecte le changement
                    var event = new Event('input', { bubbles: true });
                    textarea.dispatchEvent(event);
                    var changeEvent = new Event('change', { bubbles: true });
                    textarea.dispatchEvent(changeEvent);
                """, textarea, new_text)
                print(f"      ✓ Texte mis à jour (JavaScript): {new_text}")
            
            hp.sleep(1)
        except Exception as e:
            print(f"      ❌ Erreur modification textarea: {e}")
            # Méthode de secours: chercher par XPath général
            try:
                print("      🔄 Tentative de secours avec XPath général...")
                textarea_alt = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//textarea[contains(@class, 'ui-inputtextarea') and @role='textbox']"))
                )
                
                # Lire le texte actuel
                current_text = textarea_alt.get_attribute("value")
                if not current_text or "SOIT" not in current_text:
                    current_text = driver.execute_script("return arguments[0].value;", textarea_alt)
                if not current_text or "SOIT" not in current_text:
                    current_text = f"SOIT {carton_value} CARTON  NS SOLL LA DISP DES FORM CCEC"
                else:
                    current_text = re.sub(r'SOIT\s+\d+\s+(?:COLIS|CARTON)', f'SOIT {carton_value} CARTON', current_text)
                    current_text = re.sub(r'^LTA N°\s+\d+[-\d]*\s*', '', current_text)
                
                new_text = f"LTA N° {lta_reference_clean} {current_text}"
                
                # Utiliser JavaScript directement (plus fiable)
                driver.execute_script("""
                    var textarea = arguments[0];
                    textarea.value = arguments[1];
                    var event = new Event('input', { bubbles: true });
                    textarea.dispatchEvent(event);
                    var changeEvent = new Event('change', { bubbles: true });
                    textarea.dispatchEvent(changeEvent);
                """, textarea_alt, new_text)
                print(f"      ✓ Texte mis à jour (méthode de secours - JavaScript): {new_text}")
                
                hp.sleep(1)
            except Exception as e2:
                print(f"      ❌ Erreur méthode de secours: {e2}")
                return False
        
        # ÉTAPE 5.5: Confirmer la demande
        print("\n   ✅ Confirmation de la demande...")
        try:
            confirmer_btn = wait.until(
                EC.element_to_be_clickable((By.ID, "mainTab:form4:btnConfirmerDmd"))
            )
            confirmer_btn.click()
            print("      ✓ Bouton 'Confirmer' cliqué")
            hp.sleep(2)
        except Exception as e:
            print(f"      ❌ Erreur confirmation demande (ID): {e}")
            # Méthode alternative: chercher par texte
            try:
                print("      🔄 Tentative alternative par texte...")
                confirmer_btn_alt = driver.find_element(By.XPATH, "//button[contains(@class, 'ui-button')]//span[text()='Confirmer']/..")
                driver.execute_script("arguments[0].click();", confirmer_btn_alt)
                print("      ✓ Bouton 'Confirmer' cliqué (méthode alternative)")
                hp.sleep(2)
            except Exception as e2:
                print(f"      ❌ Erreur confirmation alternative: {e2}")
                return False

        # ==================================================================
        # ÉTAPE 6: Naviguer vers "Moyen de transport"
        # ==================================================================
        print("\n   🚚 Navigation vers l'onglet 'Moyen de transport'...")
        if not switch_to_declaration_tab(driver, "tab11", "Moyen de transport"):
            print("      ❌ Onglet 'Moyen de transport' NON activé — arrêt de ce DUM")
            return False

        # ÉTAPE 6.1: Cocher "Sans moyen de transport"
        print("\n   ☑️  Activation 'Sans moyen de transport'...")
        try:
            # Méthode 1: Cliquer sur la div.ui-chkbox-box visible
            sans_transport_checkbox = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "div#mainTab\\:form11\\:checkBoxSansMTId div.ui-chkbox-box"))
            )
            sans_transport_checkbox.click()
            print("      ✓ Checkbox 'Sans moyen de transport' cochée")
            hp.sleep(1)
        except Exception as e:
            print(f"      ⚠️  Erreur checkbox (méthode UI): {e}")
            # Méthode alternative: JavaScript
            try:
                print("      🔄 Tentative avec JavaScript...")
                js_code = """
                var checkbox = document.getElementById('mainTab:form11:checkBoxSansMTId_input');
                checkbox.checked = true;
                var event = new Event('change', { bubbles: true });
                checkbox.dispatchEvent(event);
                """
                driver.execute_script(js_code)
                hp.sleep(0.5)
                print("      ✓ Checkbox cochée via JavaScript")
            except Exception as e2:
                print(f"      ❌ Impossible de cocher 'Sans moyen de transport': {e2}")
                return False
        
        # ==================================================================
        # ÉTAPE PDS: Préapurement DS (CONDITIONNEL - seulement si LTA signé ou partiel validé)
        # ==================================================================
        
        lta_name = os.path.basename(lta_folder_path)
        parent_dir = os.path.dirname(lta_folder_path) or "."
        
        # Load partial configuration if exists
        partial_config = get_lta_partial_info(parent_dir, lta_name)
        if partial_config:
            print(f"\n📦 Configuration partielle chargée: {len(partial_config['partials'])} partial(s)")
            if partial_config.get('split_dums'):
                print(f"   ⚠️  DUMs splits: {list(partial_config['split_dums'].keys())}")
        
        preapurement_required = False
        ds_serie = None
        ds_cle = None
        validated_lta_reference = None
        loading_location = None
        
        # FOR PARTIAL LTAs: Check if any partial has ds_validated or signed_series
        if partial_config:
            print(f"\n   📦 LTA partiel détecté - vérification des DS validés...")
            # Check if at least one partial has ds_validated or signed_series
            has_validated_ds = any(p.get('ds_validated') or p.get('signed_series') for p in partial_config.get('partials', []))
            
            if has_validated_ds:
                preapurement_required = True
                # For partials, we'll use the first partial's DS info (will be overridden per lot)
                first_partial = partial_config['partials'][0]
                ds_serie = first_partial.get('ds_serie')
                ds_cle = first_partial.get('ds_cle')
                loading_location = first_partial.get('loading_location')
                validated_lta_reference = partial_config.get('lta_reference')
                
                print(f"      ✅ Préapurement DS requis (partiels avec DS validés ou série signée)")
                print(f"      Référence LTA: {validated_lta_reference}")
                print(f"      Lieu de chargement: {loading_location}")
                for p in partial_config['partials']:
                    ds_status = p.get('ds_validated') or p.get('signed_series', 'N/A')
                    print(f"      Partiel {p['partial_number']}: DS {p['ds_serie']} {p['ds_cle']} - Statut: {ds_status}")
            else:
                print(f"      ⏭️ Aucun DS validé ou série signée trouvé pour les partiels")
                print(f"      ℹ️  Assurez-vous d'avoir exécuté Phase 1 (Etat de Dépotage) pour tous les partiels")
        else:
            # FOR STANDARD LTAs: Check LTA file for signed series (line 8)
            lta_file_pattern = os.path.join(parent_dir, f"{lta_name}.txt")
            
            if os.path.exists(lta_file_pattern):
                print(f"\n   📄 Fichier LTA trouvé: {lta_name}.txt")
                
                # Parser le fichier LTA
                lta_data = parse_lta_file(lta_file_pattern)
                
                if lta_data and lta_data['signed']:
                    # Ligne 8 contient une série signée valide
                    preapurement_required = True
                    ds_serie = lta_data['serie']
                    ds_cle = lta_data['cle']
                    
                    # IMPORTANT: Lire la référence LTA validée depuis le fichier shipper (ligne 5)
                    # Cette référence a été sauvegardée lors de la Phase 1 (Etat de Dépotage)
                    lta_name_with_underscore = lta_name.replace(" ", "_")
                    shipper_pattern = f"{lta_name_with_underscore}_*.txt"
                    shipper_files = glob.glob(os.path.join(parent_dir, shipper_pattern))
                    
                    if shipper_files:
                        try:
                            with open(shipper_files[0], 'r', encoding='utf-8') as f:
                                shipper_lines = [line.strip() for line in f.readlines()]
                            
                            # Line 3 du shipper file contient le lieu de chargement
                            if len(shipper_lines) >= 3:
                                loading_location = shipper_lines[2]
                            
                            # Line 5 du shipper file contient la référence LTA validée (sauvegardée en Phase 1)
                            if len(shipper_lines) >= 5 and shipper_lines[4]:
                                validated_lta_reference = shipper_lines[4]
                                print(f"\n   ✅ Préapurement DS requis (LTA signé)")
                                print(f"      Série signée: {lta_data['signed_series']}")
                                print(f"      Série: {ds_serie}")
                                print(f"      Clé: {ds_cle}")
                                print(f"      Référence LTA (depuis Phase 1): {validated_lta_reference}")
                                print(f"      Lieu de chargement: {loading_location}")
                            else:
                                print(f"      ⚠️  Référence LTA non trouvée dans {os.path.basename(shipper_files[0])} (ligne 5)")
                                print(f"      ℹ️  Assurez-vous d'avoir exécuté Phase 1 (Etat de Dépotage) d'abord")
                                # Ne pas continuer sans référence validée
                                preapurement_required = False
                        except Exception as e:
                            print(f"      ⚠️  Erreur lecture fichier shipper: {e}")
                            preapurement_required = False
                    else:
                        print(f"      ⚠️  Fichier shipper introuvable: {shipper_pattern}")
                        preapurement_required = False
                else:
                    print(f"\n   ⏭️  Préapurement DS non requis (LTA non signé - Line 8 vide ou invalide)")
                    print(f"      ℹ️  Continuons avec la déclaration sans Préapurement DS")
            else:
                print(f"\n   ⏭️  Préapurement DS non requis (fichier LTA introuvable: {lta_file_pattern})")
                print(f"      ℹ️  Continuons avec la déclaration sans Préapurement DS")
        
        # Check if we have all required data (partial or standard)
        if preapurement_required and validated_lta_reference:
            # For partials, ds_serie/ds_cle will be set per lot, so we don't require them here
            if not partial_config and (not ds_serie or not ds_cle):
                print(f"\n   ⚠️  Préapurement DS ignoré - DS série/clé manquants")
                preapurement_required = False
        
        if preapurement_required and validated_lta_reference:
            print("\n" + "="*70)
            print("🔗 PRÉAPUREMENT DS")
            print("="*70)
            
            print(f"      📋 Série: {ds_serie}, Clé: {ds_cle}")
            
            # Construire la référence lot: validated_lta_reference + "/" + dum_number
            # Extraire le numéro DUM depuis sheet_name (e.g., "Sheet 1" → "1")
            sheet_name = dum_data.get('sheet_name', '')
            dum_number = sheet_name.split()[-1] if sheet_name.startswith('Sheet') else '1'
            
            # GESTION SPÉCIALE: Si 1 seul DUM ET c'est Sheet 1, ajouter /1 et /2
            # IMPORTANT: Compter les DUMs dans generated_excel (C11, C18, C25, C32, C39...)
            # car summary_file peut être modifié par l'utilisateur après erreur
            # Si LTA avait plusieurs DUMs à l'origine, ne pas faire la division
            #
            # ⚠️ EXCEPTION BLOCAGE: La division automatique /1 et /2 ne s'applique QUE
            # pour une LTA normale (non-blocage) avec 1 seul DUM. Si la LTA est un
            # "blocage", on n'invente PAS un 2ème lot — on entre uniquement le(s)
            # DUM(s) réel(s) de cette LTA (1 ou plusieurs).
            is_blocage_lta = False
            try:
                blocage_check = detect_blocage_from_lta_file(lta_folder_path)
                is_blocage_lta = bool(blocage_check.get('is_blocage'))
            except Exception as bloc_err:
                print(f"      ⚠️  Erreur détection blocage (PDS): {bloc_err}")

            is_single_dum = False
            try:
                generated_excel_files = glob.glob(os.path.join(lta_folder_path, "generated_excel*.xlsx"))
                if generated_excel_files:
                    # Fermer le fichier Excel s'il est ouvert
                    close_excel_file(generated_excel_files[0])
                    
                    wb_check = load_workbook(generated_excel_files[0], data_only=True)
                    ws_check = wb_check['Summary']  # Sheet 'Summary'
                    
                    # Compter les DUMs en vérifiant les cellules C11, C18, C25, C32, C39...
                    # Pattern: C + (11 + (dum_index - 1) * 7)
                    original_dum_count = 0
                    for dum_idx in range(1, 51):  # Vérifier jusqu'à 50 DUMs max
                        row_num = 11 + (dum_idx - 1) * 7
                        if row_num > 500:  # Safety limit
                            break
                        cell_value = ws_check[f'C{row_num}'].value
                        if cell_value and 'DUM' in str(cell_value).upper():
                            original_dum_count += 1
                        else:
                            break  # Plus de DUMs après cette ligne
                    
                    wb_check.close()
                    
                    # Division automatique SEULEMENT si 1 DUM à l'origine ET c'est Sheet 1
                    # ET que la LTA n'est PAS un blocage.
                    is_single_dum = (original_dum_count == 1 and dum_number == '1' and not is_blocage_lta)

                    if is_blocage_lta and original_dum_count == 1 and dum_number == '1':
                        print(f"      🔒 LTA blocage détecté - pas de division /1 et /2 "
                              f"(référence unique {validated_lta_reference}/{dum_number})")
                    if original_dum_count > 1:
                        print(f"      ℹ️  LTA original avec {original_dum_count} DUMs - pas de division automatique")
            except Exception as check_err:
                print(f"      ⚠️  Erreur vérification generated_excel: {check_err}")
                pass
            
            if is_single_dum:
                # Pour un seul DUM (Sheet 1 uniquement), créer 2 références: /1 et /2
                lot_references = [
                    f"{validated_lta_reference}/1",
                    f"{validated_lta_reference}/2"
                ]
                print(f"      📄 Références lots (DUM unique Sheet 1): {lot_references[0]} et {lot_references[1]}")
            else:
                # Format de la référence lot standard (utilise le numéro du Sheet)
                if "/" in validated_lta_reference:
                    lot_reference = f"{validated_lta_reference}/{dum_number}"
                else:
                    lot_reference = f"{validated_lta_reference}/{dum_number}"
                lot_references = [lot_reference]
                print(f"      📄 Référence lot: {lot_reference}")
            
            # PDS.1: Naviguer vers l'onglet "Préapurement DS"
            print("\n   📑 Navigation vers l'onglet 'Préapurement DS'...")
            if not switch_to_declaration_tab(driver, "tab3", "Préapurement DS"):
                print("         ❌ Onglet 'Préapurement DS' NON activé — arrêt de ce DUM")
                return False

            # PDS.2: Cliquer sur "Nouveau"
            print("\n   ➕ Création d'un nouveau préapurement...")
            try:
                nouveau_preap_btn = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btnNouveauPreap')]"))
                )
                nouveau_preap_btn.click()
                print("      ✓ Bouton 'Nouveau' cliqué")
                hp.sleep(2)
            except Exception as e:
                print(f"      ❌ Erreur clic 'Nouveau': {e}")
                return False
            
            # PDS.3: Remplir le formulaire
            print("\n   📝 Remplissage du formulaire Préapurement DS...")
            
            # PDS.3.0: CALCULATE LOTS FIRST to get signed series for partial LTAs
            preap_lots = get_dum_preapurement_lots(dum_number, partial_config, validated_lta_reference)
            
            # For partial LTA: Use signed series from FIRST lot for the main form
            if partial_config and preap_lots and preap_lots[0].get('ds_serie'):
                ds_serie = preap_lots[0]['ds_serie']
                ds_cle = preap_lots[0]['ds_cle']
                print(f"      ℹ️  Utilisation série signée du premier lot: {ds_serie} {ds_cle}")
            
            # PDS.3.1: Sélectionner type DS
            try:
                print("      ⏳ Attente du chargement du formulaire...")
                hp.sleep(2)
                # Determine DS type based on first lot (for the initial form before loop)
                # For exception case DUM 1: first lot uses DS MEAD(03), others use Depotage(05)
                use_ds_mead = False
                if preap_lots and len(preap_lots) > 0:
                    first_lot = preap_lots[0]
                    if first_lot.get('is_exception_smallest'):
                        # First lot of exception DUM 1: use DS MEAD(03)
                        use_ds_mead = True
                        print("      ℹ️  Détection: Premier lot du cas d'exception (DUM 1) - DS MEAD(03)")
                
                # Open dropdown
                type_ds_trigger = wait.until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, "div#mainTab\\:form3\\:typeDsId div.ui-selectonemenu-trigger"))
                )
                type_ds_trigger.click()
                print("      ✓ Menu Type DS ouvert")
                hp.sleep(1)
                
                # Select correct DS type based on lot flag
                if use_ds_mead:
                    # First lot of DUM 1 in exception case: DS MEAD(03)
                    ds_mead_option = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//li[@data-label='DS MEAD(03)']"))
                    )
                    ds_mead_option.click()
                    print("      ✓ Type DS: DS MEAD(03)")
                else:
                    # Default: Depotage(05) for all other cases
                    depotage_option = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//li[@data-label='Depotage(05)']"))
                    )
                    depotage_option.click()
                    print("      ✓ Type DS: Depotage(05)")
                hp.sleep(1)
            except Exception as e:
                print(f"      ❌ Impossible de sélectionner Type DS: {e}")
                return False
            
            # PDS.3.2: Bureau "301"
            try:
                bureau_input = wait.until(
                    EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'bureauId') or contains(@name, 'bureauId')]"))
                )
                bureau_input.clear()
                bureau_input.send_keys("301")
                print("      ✓ Bureau: 301")
                hp.sleep(0.5)
            except Exception as e:
                print(f"      ❌ Erreur saisie bureau: {e}")
                return False
            
            # PDS.3.3: Régime "000"
            try:
                regime_input = wait.until(
                    EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'regimeId') or contains(@name, 'regimeId')]"))
                )
                regime_input.clear()
                regime_input.send_keys("000")
                print("      ✓ Régime: 000")
                hp.sleep(0.5)
            except Exception as e:
                print(f"      ❌ Erreur saisie régime: {e}")
                return False
            
            # PDS.3.4: Année actuelle (avec vérification de la saisie)
            current_year = str(time.strftime("%Y"))
            if not type_and_verify_field(
                driver, wait,
                "//input[contains(@id, 'anneeId') or contains(@name, 'anneeId')]",
                current_year, "Année", by=By.XPATH
            ):
                return False
            hp.sleep(0.2)

            # PDS.3.5: Série DS (avec vérification de la saisie)
            if not type_and_verify_field(
                driver, wait,
                "//input[contains(@id, 'serieId') or contains(@name, 'serieId')]",
                ds_serie, "Série", by=By.XPATH
            ):
                return False
            hp.sleep(0.2)

            # PDS.3.6: Clé DS (avec vérification de la saisie)
            if not type_and_verify_field(
                driver, wait,
                "//input[contains(@id, 'cleId') or contains(@name, 'cleId')]",
                ds_cle, "Clé", by=By.XPATH
            ):
                return False

            # PDS.3.7: BOUCLE pour ajouter tous les lots
            # Lots already calculated above (PDS.3.0), just get count
            num_lots_to_add = len(preap_lots)
            
            # If not using partial config and is single DUM, use old logic
            if not partial_config and is_single_dum:
                # Old behavior for backward compatibility
                lot_references = [
                    f"{validated_lta_reference}/1",
                    f"{validated_lta_reference}/2"
                ]
                num_lots_to_add = len(lot_references)
                preap_lots = [{'reference': ref, 'ds_serie': ds_serie, 'ds_cle': ds_cle, 'split_id': None} for ref in lot_references]
            
            print(f"\n   📦 Création de {num_lots_to_add} lot(s) pour DUM {dum_number}")
            
            # Check if this is a split DUM (for validation logic)
            is_split_dum = partial_config and str(dum_number) in partial_config.get('split_dums', {})
            
            # Check if this is exception case split DUM with multiple lots (needs accumulation)
            # Dynamic: works for any DUM number, not just DUM 1
            exception_split_dums = list(partial_config.get('split_dums', {}).keys()) if partial_config else []
            is_exception_split_dum_multiple_lots = (
                partial_config 
                and partial_config.get('partial_type') == 'exception'
                and dum_number in exception_split_dums
                and num_lots_to_add > 1
            )
            
            # Use accumulation validation if it's a split DUM OR exception split DUM with multiple lots
            needs_accumulation = is_split_dum or is_exception_split_dum_multiple_lots
            
            if needs_accumulation:
                if is_exception_split_dum_multiple_lots:
                    print(f"      ⚠️  CAS D'EXCEPTION DUM {dum_number} - {num_lots_to_add} lots requis (accumulation nécessaire)")
                else:
                    print(f"      ⚠️  DUM SPLIT détecté - {num_lots_to_add} lots requis")
                # Initialize accumulators for validation
                split_accumulated_weight = 0.0
                split_accumulated_containers = 0.0
            
            for lot_idx in range(num_lots_to_add):
                current_lot = preap_lots[lot_idx]
                current_lot_ref = current_lot['reference']
                current_ds_serie = current_lot['ds_serie'] or ds_serie
                current_ds_cle = current_lot['ds_cle'] or ds_cle
                split_id = current_lot.get('split_id')
                
                lot_label = f"Lot {lot_idx + 1}/{num_lots_to_add}"
                if split_id:
                    lot_label += f" ({split_id})"
                
                print(f"\n      📦 Traitement {lot_label}: {current_lot_ref}")
                print(f"         DS: {current_ds_serie} {current_ds_cle}")
                
                # Si ce n'est PAS le premier lot, cliquer sur "Nouveau" pour ajouter un nouveau préapurement
                if lot_idx > 0:
                    print(f"         ➕ Ajout d'un nouveau préapurement pour {lot_label}...")
                    try:
                        nouveau_preap_btn = wait.until(
                            EC.element_to_be_clickable((By.XPATH, "//button[contains(@name, 'btnNouveauPreap')]"))
                        )
                        nouveau_preap_btn.click()
                        print(f"         ✓ Bouton 'Nouveau' cliqué pour {lot_label}")
                        hp.sleep(2)
                        
                        # Re-remplir les champs communs (Type DS, Bureau, Régime, Année, Série, Clé)
                        print(f"         📝 Re-remplissage des champs pour {lot_label}...")
                        
                        # Type DS — check current lot flag (DS MEAD for exception partials, Depotage otherwise)
                        use_mead_for_this_lot = current_lot.get('is_exception_smallest', False)
                        try:
                            type_ds_trigger = wait.until(
                                EC.element_to_be_clickable((By.CSS_SELECTOR, "div#mainTab\\:form3\\:typeDsId div.ui-selectonemenu-trigger"))
                            )
                            type_ds_trigger.click()
                            hp.sleep(1)
                            if use_mead_for_this_lot:
                                ds_mead_opt = wait.until(
                                    EC.element_to_be_clickable((By.XPATH, "//li[@data-label='DS MEAD(03)']"))
                                )
                                ds_mead_opt.click()
                                print(f"         ✓ Type DS: DS MEAD(03) (lot exception)")
                            else:
                                depotage_option = wait.until(
                                    EC.element_to_be_clickable((By.XPATH, "//li[@data-label='Depotage(05)']"))
                                )
                                depotage_option.click()
                            hp.sleep(1)
                        except:
                            # Fallback JavaScript
                            ds_value = '03' if use_mead_for_this_lot else '05'
                            driver.execute_script(f"""
                                var select = document.getElementById('mainTab:form3:typeDsId_input');
                                if (select) {{ select.value = '{ds_value}'; select.dispatchEvent(new Event('change', {{ bubbles: true }})); }}
                            """)
                            hp.sleep(1)
                        
                        # Bureau, Régime, Année, Série, Clé (use current lot's DS values)
                        driver.find_element(By.XPATH, "//input[contains(@id, 'bureauId') or contains(@name, 'bureauId')]").send_keys("301")
                        hp.sleep(0.5)
                        driver.find_element(By.XPATH, "//input[contains(@id, 'regimeId') or contains(@name, 'regimeId')]").send_keys("000")
                        hp.sleep(0.5)
                        driver.find_element(By.XPATH, "//input[contains(@id, 'anneeId') or contains(@name, 'anneeId')]").send_keys(str(time.strftime("%Y")))
                        hp.sleep(0.5)
                        driver.find_element(By.XPATH, "//input[contains(@id, 'serieId') or contains(@name, 'serieId')]").send_keys(current_ds_serie)
                        hp.sleep(0.5)
                        driver.find_element(By.XPATH, "//input[contains(@id, 'cleId') or contains(@name, 'cleId')]").send_keys(current_ds_cle)
                        hp.sleep(0.5)
                        
                        print(f"         ✓ Champs re-remplis pour {lot_label}")
                        
                        # For subsequent lots, also fill loading location
                        if loading_location:
                            try:
                                lieu_ok = _select_autocomplete_text(
                                    driver,
                                    (By.XPATH, "//input[contains(@id, 'lieuChargCmb') or contains(@name, 'lieuChargCmb')]"),
                                    loading_location,
                                    "Lieu chargement",
                                )
                                if not lieu_ok:
                                    print("         ⚠️  Lieu chargement non sélectionné (champ vide → erreur BADR à la validation)")
                            except Exception as e:
                                print(f"         ⚠️  Erreur saisie lieu chargement: {e}")
                    except Exception as e:
                        print(f"         ❌ Erreur ajout nouveau préapurement: {e}")
                        return False
                
                # Lieu de chargement (pour le premier lot seulement)
                if lot_idx == 0 and loading_location:
                    try:
                        lieu_ok = _select_autocomplete_text(
                            driver,
                            (By.XPATH, "//input[contains(@id, 'lieuChargCmb') or contains(@name, 'lieuChargCmb')]"),
                            loading_location,
                            "Lieu chargement",
                        )
                        if not lieu_ok:
                            print("         ⚠️  Lieu chargement non sélectionné (champ vide → erreur BADR à la validation)")
                    except Exception as e:
                        print(f"         ⚠️  Erreur saisie lieu chargement: {e}")
                
                # Référence lot (spécifique à chaque lot)
                try:
                    lot_ref_input = wait.until(
                        EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'preapurement_ref_lot') or contains(@name, 'preapurement_ref_lot')]"))
                    )
                    lot_ref_input.clear()
                    lot_ref_input.send_keys(current_lot_ref)
                    print(f"         ✓ Référence lot: {current_lot_ref}")
                    hp.sleep(0.5)
                except Exception as e:
                    print(f"         ❌ Erreur saisie référence lot: {e}")
                    return False
                
                # Cliquer sur "OK" pour récupérer les données
                print(f"         🔍 Récupération des données du lot...")
                try:
                    ok_btn = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'btnRefPreapOk') or contains(text(), 'OK')]"))
                    )
                    try:
                        ok_btn.click()
                        print(f"         ✓ Bouton 'OK' cliqué")
                    except:
                        driver.execute_script("arguments[0].click();", ok_btn)
                        print(f"         ✓ Bouton 'OK' cliqué (via JavaScript)")
                    hp.sleep(3)
                except Exception as e:
                    print(f"         ❌ Erreur clic 'OK': {e}")
                    return False
                
                # Validation des données
                if not is_single_dum:
                    # Read retrieved values from system
                    try:
                        # Lire poids brut
                        poids_brut_span = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:form3:poidLotId"))
                        )
                        poids_brut_text = poids_brut_span.text.strip().replace(',', '.')
                        retrieved_weight = float(poids_brut_text)
                        
                        # Lire nombre contenants
                        nbr_contenants_span = wait.until(
                            EC.presence_of_element_located((By.ID, "mainTab:form3:nbrContenantLotId"))
                        )
                        nbr_contenants_text = nbr_contenants_span.text.strip().replace(',', '.')
                        retrieved_containers = float(nbr_contenants_text)
                        
                        # For split DUMs or exception DUM 1 with multiple lots: accumulate values instead of validating immediately
                        if needs_accumulation:
                            split_accumulated_weight += retrieved_weight
                            split_accumulated_containers += retrieved_containers
                            
                            is_last_lot = (lot_idx == num_lots_to_add - 1)
                            
                            if not is_last_lot:
                                # Not the last lot - just accumulate and continue
                                print(f"\n         📊 Lot {lot_idx + 1}/{num_lots_to_add} - Accumulation:")
                                print(f"            Poids: {retrieved_weight} (Total accumulé: {split_accumulated_weight})")
                                print(f"            Contenants: {retrieved_containers} (Total accumulé: {split_accumulated_containers})")
                                print(f"         ⏭️  Validation reportée au dernier lot")
                            else:
                                # Last lot - validate accumulated total against DUM expected values
                                print(f"\n         ✅ Validation des données accumulées (tous les lots)...")
                                
                                # Valeurs attendues du DUM complet
                                expected_weight = float(dum_data.get('total_gross_weight', 0))
                                expected_containers = float(dum_data.get('total_positions', 0))
                                
                                print(f"         📊 TOTAL - Poids brut: {split_accumulated_weight} (attendu: {expected_weight})")
                                print(f"         📦 TOTAL - Contenants: {split_accumulated_containers} (attendu: {expected_containers})")
                                
                                # Vérifier correspondance avec tolérance pour les arrondis
                                weight_match = abs(split_accumulated_weight - expected_weight) < 0.1
                                containers_match = abs(split_accumulated_containers - expected_containers) < 0.1
                                
                                if not weight_match or not containers_match:
                                    print(f"         ❌ DIVERGENCE DÉTECTÉE!")
                                    
                                    # Créer fichier d'erreur
                                    error_filename = f"-------------error-entering-ds-mead-on-declaration-{lta_name}-DUM{dum_number}.txt"
                                    error_filepath = os.path.join(parent_dir, error_filename)
                                    
                                    from datetime import datetime
                                    current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                    
                                    error_type = "SPLIT" if is_split_dum else "EXCEPTION" if is_exception_split_dum_multiple_lots else "MULTIPLE_LOTS"
                                    with open(error_filepath, 'w', encoding='utf-8') as f:
                                        f.write(f"ERREUR - Préapurement DS - Données Incohérentes (DUM {error_type})\n\n")
                                        f.write(f"LTA: {lta_name} - {validated_lta_reference}\n")
                                        if is_exception_split_dum_multiple_lots:
                                            f.write(f"DUM: {dum_number} (CAS D'EXCEPTION - {num_lots_to_add} lots)\n")
                                        else:
                                            f.write(f"DUM: {dum_number} (SPLIT en {num_lots_to_add} lots)\n")
                                        f.write(f"Date: {current_datetime}\n")
                                        f.write(f"Étape: Préapurement DS - Validation après tous les lots\n\n")
                                        f.write(f"VALEURS ATTENDUES (DUM {dum_number} complet):\n")
                                        f.write(f"- Poids brut (P,BRUT): {expected_weight}\n")
                                        f.write(f"- Nombre contenants (P): {expected_containers}\n\n")
                                        f.write(f"VALEURS RÉCUPÉRÉES (Total de {num_lots_to_add} lots):\n")
                                        f.write(f"- Poids brut: {split_accumulated_weight}\n")
                                        f.write(f"- Nombre contenants: {split_accumulated_containers}\n\n")
                                        f.write(f"ÉCART DÉTECTÉ:\n")
                                        f.write(f"- Poids brut: {expected_weight} ≠ {split_accumulated_weight} (Différence: {expected_weight - split_accumulated_weight})\n")
                                        f.write(f"- Contenants: {expected_containers} ≠ {split_accumulated_containers} (Différence: {expected_containers - split_accumulated_containers})\n\n")
                                        f.write(f"MESSAGE: La somme des données des lots ne correspond pas aux\n")
                                        f.write(f"données du DUM complet. Vérification manuelle requise.\n")
                                    
                                    print(f"         ✓ Fichier d'erreur créé: {error_filename}")
                                    print(f"         ⚠️  Arrêt du traitement de ce DUM")
                                    return False
                                
                                print(f"         ✅ VALIDATION OK - Totaux correspondent")
                        
                        else:
                            # Normal DUM (not split) - validate immediately
                            print(f"\n         ✅ Validation des données récupérées...")
                            
                            # Valeurs attendues
                            expected_weight = float(dum_data.get('total_gross_weight', 0))
                            expected_containers = float(dum_data.get('total_positions', 0))
                            
                            print(f"         📊 Poids brut: {retrieved_weight} (attendu: {expected_weight})")
                            print(f"         📦 Contenants: {retrieved_containers} (attendu: {expected_containers})")
                            
                            # Vérifier correspondance
                            if retrieved_weight != expected_weight or retrieved_containers != expected_containers:
                                print(f"         ❌ DIVERGENCE DÉTECTÉE!")
                                
                                # Créer fichier d'erreur
                                error_filename = f"-------------error-entering-ds-mead-on-declaration-{lta_name}-DUM{dum_number}.txt"
                                error_filepath = os.path.join(parent_dir, error_filename)
                                
                                from datetime import datetime
                                current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                                
                                with open(error_filepath, 'w', encoding='utf-8') as f:
                                    f.write(f"ERREUR - Préapurement DS - Données Incohérentes\n\n")
                                    f.write(f"LTA: {lta_name} - {validated_lta_reference}\n")
                                    f.write(f"DUM: {dum_number}\n")
                                    f.write(f"Date: {current_datetime}\n")
                                    f.write(f"Étape: Préapurement DS - Validation après click OK\n\n")
                                    f.write(f"VALEURS ATTENDUES (DUM {dum_number}):\n")
                                    f.write(f"- Poids brut (P,BRUT): {expected_weight}\n")
                                    f.write(f"- Nombre contenants (P): {expected_containers}\n\n")
                                    f.write(f"VALEURS RÉCUPÉRÉES (Système):\n")
                                    f.write(f"- Poids brut: {retrieved_weight}\n")
                                    f.write(f"- Nombre contenants: {retrieved_containers}\n\n")
                                    f.write(f"ÉCART DÉTECTÉ:\n")
                                    f.write(f"- Poids brut: {expected_weight} ≠ {retrieved_weight} (Différence: {expected_weight - retrieved_weight})\n")
                                    f.write(f"- Contenants: {expected_containers} ≠ {retrieved_containers} (Différence: {expected_containers - retrieved_containers})\n\n")
                                    f.write(f"MESSAGE: Les données du lot de dédouanement ne correspondent pas aux\n")
                                    f.write(f"données du DUM actuel. Vérification manuelle requise.\n\n")
                                    f.write(f"RÉFÉRENCE LOT UTILISÉE: {current_lot_ref}\n")
                                    f.write(f"RÉFÉRENCE DS MEAD: {ds_serie} {ds_cle}\n")
                                
                                print(f"         ✓ Fichier d'erreur créé: {error_filename}")
                                print(f"         ⚠️  Arrêt du traitement de ce DUM")
                                return False
                            
                            print(f"         ✅ VALIDATION OK - Données correspondent")
                        
                    except Exception as e:
                        print(f"         ❌ Erreur validation données: {e}")
                        return False
                else:
                    print(f"         ⏭️  Validation poids/contenants ignorée (DUM unique avec division)")
                
                # Confirmer le préapurement
                print(f"         ✅ Confirmation du préapurement {lot_label}...")
                try:
                    confirmer_btn = wait.until(
                        EC.element_to_be_clickable((By.XPATH, "//button[contains(@id, 'btnConfirmerPreap') or (contains(@class, 'ui-button') and contains(., 'Confirmer'))]"))
                    )
                    try:
                        confirmer_btn.click()
                        print(f"         ✓ Bouton 'Confirmer' cliqué pour {lot_label}")
                    except:
                        driver.execute_script("arguments[0].click();", confirmer_btn)
                        print(f"         ✓ Bouton 'Confirmer' cliqué (via JavaScript) pour {lot_label}")
                    hp.sleep(2)
                except Exception as e:
                    print(f"         ❌ Erreur confirmation préapurement: {e}")
                    return False
                
                print(f"         ✅ {lot_label} traité avec succès!")
            
            # FIN DE LA BOUCLE - Tous les lots ont été ajoutés
            
            print("\n   ✅ Préapurement DS complété avec succès!")
            print("="*70)
            
            # Retourner à l'onglet Moyen de transport pour continuer le workflow normal
            print("\n   🔙 Retour à l'onglet 'Moyen de transport'...")
            if not switch_to_declaration_tab(driver, "tab11", "Moyen de transport"):
                print("         ❌ Retour 'Moyen de transport' NON activé — arrêt de ce DUM")
                return False

        # ==================================================================
        # ÉTAPE 6.5: Cliquer sur "SAUVEGARDER" avant de naviguer vers Documents
        # ==================================================================
        print("\n   💾 Sauvegarde de la déclaration...")
        try:
            # Cliquer sur le bouton "SAUVEGARDER"
            sauvegarder_btn = wait.until(
                EC.element_to_be_clickable((By.ID, "secure__2002"))
            )
            sauvegarder_btn.click()
            print("      ✓ Bouton 'SAUVEGARDER' cliqué")
            
            # Attendre la VRAIE fin de la sauvegarde : voile BlockUI + requêtes AJAX
            # (l'ancien wait_for_ui_blocker_disappear rendait True en ~3 ms, avant que BADR
            #  n'affiche le voile → erreurs lues avant la réponse serveur, onglet cliqué
            #  pendant le re-rendu du formulaire → clic perdu)
            print("      ⏳ Attente de la fin de la sauvegarde...")
            save_done, save_busy = _wait_save_ajax_complete(driver, timeout=25.0, start_timeout=3.0)
            if save_done:
                print("      ✓ Sauvegarde terminée (voile et requêtes AJAX terminés)")
                hp.sleep(1.5)  # Pause supplémentaire pour stabilité
            elif save_busy:
                print("      ⚠️  Timeout attente sauvegarde — on vérifie le résultat avant d'aller plus loin")
                hp.sleep(2)
            else:
                print("      ⚠️  Aucune requête de sauvegarde détectée — le clic SAUVEGARDER a peut-être été manqué")
                hp.sleep(3)  # Laisse la main au serveur avant de lire les messages d'erreur
            _wait_ajax_idle(driver, timeout=10)

            # ==================================================================
            # VÉRIFIER SI LA SAUVEGARDE A RÉUSSI
            # ==================================================================
            print("      🔍 Vérification du résultat de sauvegarde...")
            save_error = False
            save_error_messages = []
            
            try:
                # Chercher les messages d'erreur
                error_containers = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error")
                visible_errors = [c for c in error_containers if c.is_displayed()]
                
                if visible_errors:
                    # ⚠️ RÈGLE SPÉCIALE POUR SAUVEGARDER:
                    # Tout conteneur d'erreur visible = ÉCHEC, même s'il est vide!
                    # (contrairement aux validations où phantom errors = OK)
                    print("      ⚠️  Conteneur d'erreur détecté après sauvegarde")
                    save_error = True  # ← ERREUR IMMÉDIATE dès qu'un conteneur existe
                    
                    # Collecter les messages d'erreur s'ils existent
                    for error_container in visible_errors:
                        try:
                            # Chercher le bouton "Détails"
                            details_btn = error_container.find_element(By.ID, "rapportMsgForm:showErrors")
                            if details_btn and details_btn.is_displayed():
                                # Récupérer le texte d'erreur
                                error_details = error_container.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                                for detail in error_details:
                                    error_text = detail.text.strip()
                                    if error_text:
                                        save_error_messages.append(error_text)
                                        print(f"      ❌ Erreur: {error_text[:80]}...")
                                
                                # Si aucun message textuel, c'est une erreur "vide"
                                if not save_error_messages:
                                    save_error_messages.append("Erreur de sauvegarde (conteneur d'erreur vide)")
                                    print(f"      ❌ Erreur de sauvegarde détectée (conteneur vide)")
                        except:
                            # Pas de bouton "Détails" - vérifier message unique
                            error_details = error_container.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                            for detail in error_details:
                                error_text = detail.text.strip()
                                if error_text:
                                    save_error_messages.append(error_text)
                                    print(f"      ❌ Erreur: {error_text[:80]}...")
                            
                            # Si toujours aucun message
                            if not save_error_messages:
                                save_error_messages.append("Erreur de sauvegarde (conteneur sans détails)")
                                print(f"      ❌ Erreur de sauvegarde (conteneur sans message)")
                
                # Chercher message de succès
                if not save_error:
                    success_containers = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info")
                    visible_success = [c for c in success_containers if c.is_displayed()]
                    
                    if visible_success:
                        for success_container in visible_success:
                            success_details = success_container.find_elements(By.CSS_SELECTOR, "span.ui-messages-info-detail")
                            for detail in success_details:
                                success_text = detail.text.strip()
                                if success_text and "succès" in success_text.lower():
                                    print(f"      ✅ {success_text}")
                                    break
                    else:
                        print("      ✓ Déclaration sauvegardée (pas d'erreur détectée)")
                
            except Exception as check_err:
                print(f"      ⚠️  Impossible de vérifier le résultat: {check_err}")
                # Continuer par défaut si on ne peut pas vérifier
            
            # Si erreur de sauvegarde détectée, arrêter le traitement de ce DUM
            if save_error:
                print(f"\n   ❌ ÉCHEC SAUVEGARDE - Impossible de continuer avec ce DUM")
                print(f"      Erreur(s) détectée(s):")
                for msg in save_error_messages:
                    print(f"         • {msg}")
                
                # Retourner à l'accueil et marquer comme erreur
                print("\n   🏠 Retour à l'accueil après erreur de sauvegarde...")
                return_to_home_after_error(driver)
                
                # Marquer l'erreur dans Excel
                sheet_name = dum_data.get('sheet_name', '')
                dum_number = int(sheet_name.split()[-1]) if sheet_name.startswith('Sheet') else 1
                mark_dum_as_error_in_excel(lta_folder_path, dum_number)
                
                # Créer un log d'erreur
                lta_name = os.path.basename(lta_folder_path)
                save_dum_error_log(
                    lta_folder_path=lta_folder_path,
                    lta_name=lta_name,
                    dum_number=dum_number,
                    sheet_name=sheet_name,
                    error_exception=Exception(f"Erreur sauvegarde: {'; '.join(save_error_messages)}"),
                    error_step="Sauvegarde déclaration (SAUVEGARDER)",
                    dum_data=dum_data
                )
                
                return False  # Échec du DUM
                
        except Exception as e:
            print(f"      ⚠️  Erreur lors de la sauvegarde: {e}")
            # En cas d'exception, retourner à l'accueil et marquer comme erreur
            print("\n   🏠 Retour à l'accueil après exception...")
            return_to_home_after_error(driver)
            
            sheet_name = dum_data.get('sheet_name', '')
            dum_number = int(sheet_name.split()[-1]) if sheet_name.startswith('Sheet') else 1
            mark_dum_as_error_in_excel(lta_folder_path, dum_number)
            
            return False
        
        # ==================================================================
        # ÉTAPE 7: Naviguer vers "Documents" et uploader les fichiers
        # ==================================================================
        print("\n   📄 Navigation vers l'onglet 'Documents'...")
        if not switch_to_declaration_tab(driver, "tab7", "Documents"):
            print("      ❌ Onglet 'Documents' NON activé — arrêt de ce DUM")
            return False

        # ==================================================================
        # ÉTAPE 7.1: Premier Upload - Document LTA
        # ==================================================================
        print("\n   📤 Upload 1/2: Document LTA principal...")
        
        # 7.1.1: Sélectionner le type de document "TITRE DE PROPRIÉTÉ ET/OU DE TRANSPORT"
        print("      1️⃣ Sélection du type 'TITRE DE PROPRIÉTÉ ET/OU DE TRANSPORT'...")
        
        # Attendre que le blocker UI disparaisse avant de commencer
        wait_for_ui_blocker_disappear(driver, timeout=10)
        hp.sleep(0.5)
        
        dropdown_opened = False
        max_attempts = 3
        
        for attempt in range(1, max_attempts + 1):
            try:
                if attempt > 1:
                    print(f"         🔄 Tentative {attempt}/{max_attempts}...")
                    hp.sleep(2)
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Méthode 1: Utiliser le trigger CSS
                try:
                    # Attendre que le dropdown soit complètement réinitialisé
                    doc_type_container = wait.until(
                        EC.presence_of_element_located((By.ID, "mainTab:form7:comp1"))
                    )
                    
                    # Vérifier que le dropdown n'est pas déjà ouvert
                    try:
                        open_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                        print(f"         ℹ️  Dropdown déjà ouvert, fermeture...")
                        driver.execute_script("arguments[0].style.display = 'none';", open_panel)
                        hp.sleep(1)
                    except:
                        pass
                    
                    # Scroll et focus sur le conteneur
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", doc_type_container)
                    hp.sleep(0.5)
                    
                    # Attendre que le blocker disparaisse
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                    
                    # Chercher le trigger
                    doc_type_trigger = doc_type_container.find_element(By.CSS_SELECTOR, "div.ui-selectonemenu-trigger")
                    
                    # Essayer click standard
                    try:
                        WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1 div.ui-selectonemenu-trigger")))
                        doc_type_trigger.click()
                        print(f"         ✓ Dropdown ouvert (méthode Selenium, tentative {attempt})")
                    except Exception as click_err:
                        print(f"         ⚠️  Clic Selenium échoué: {click_err}")
                        print(f"         🔄 Passage à JavaScript fallback...")
                        driver.execute_script("arguments[0].click();", doc_type_trigger)
                        print(f"         ✓ Dropdown ouvert (méthode JavaScript, tentative {attempt})")
                    
                    hp.sleep(1.5)
                    
                    # Vérifier si le dropdown s'est ouvert
                    dropdown_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                    if dropdown_panel:
                        print("         ✅ Dropdown type document ouvert")
                        dropdown_opened = True
                        break
                    
                except Exception as click_err:
                    # Méthode 2: JavaScript click direct
                    print(f"         ℹ️  Méthode 1 échouée, tentative JavaScript direct...")
                    try:
                        doc_type_container = driver.find_element(By.ID, "mainTab:form7:comp1")
                        doc_type_trigger = doc_type_container.find_element(By.CSS_SELECTOR, "div.ui-selectonemenu-trigger")
                        driver.execute_script("arguments[0].click();", doc_type_trigger)
                        hp.sleep(1.5)
                        
                        # Vérifier ouverture
                        dropdown_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                        if dropdown_panel:
                            print("         ✅ Dropdown ouvert (méthode JavaScript direct)")
                            dropdown_opened = True
                            break
                    except Exception as js_err:
                        # Méthode 3: Click sur le label
                        print(f"         ℹ️  Méthode 2 échouée, tentative click sur label...")
                        try:
                            doc_type_label = driver.find_element(By.ID, "mainTab:form7:comp1_label")
                            driver.execute_script("arguments[0].click();", doc_type_label)
                            hp.sleep(1.5)
                            
                            # Vérifier ouverture
                            dropdown_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                            if dropdown_panel:
                                print("         ✅ Dropdown ouvert (méthode label)")
                                dropdown_opened = True
                                break
                        except:
                            pass
            
            except Exception as e:
                if attempt == max_attempts:
                    print(f"         ❌ Impossible d'ouvrir le dropdown après {max_attempts} tentatives: {e}")
                    return False
        
        if not dropdown_opened:
            print(f"      ❌ Dropdown non ouvert après {max_attempts} tentatives")
            return False
        
        # Sélectionner l'option "TITRE DE PROPRIÉTÉ ET/OU DE TRANSPORT" avec retry
        option_selected = False
        max_option_attempts = 3
        
        for option_attempt in range(1, max_option_attempts + 1):
            try:
                if option_attempt > 1:
                    print(f"         🔄 Tentative sélection option {option_attempt}/{max_option_attempts}...")
                    hp.sleep(1)
                    # Réouvrir le dropdown si nécessaire
                    try:
                        dropdown_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                    except:
                        # Réouvrir
                        doc_type_trigger = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1 div.ui-selectonemenu-trigger")
                        driver.execute_script("arguments[0].click();", doc_type_trigger)
                        hp.sleep(1.5)
                
                # Attendre que le blocker disparaisse
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Chercher l'option
                doc_type_option = wait.until(
                    EC.presence_of_element_located((By.XPATH, "//li[@data-label='TITRE DE PROPRIÉTÉ ET/OU DE TRANSPORT']"))
                )
                
                # Scroll into view
                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", doc_type_option)
                hp.sleep(0.3)
                
                # Essayer clic normal puis JavaScript
                try:
                    WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.XPATH, "//li[@data-label='TITRE DE PROPRIÉTÉ ET/OU DE TRANSPORT']")))
                    doc_type_option.click()
                    print(f"         ✅ Type sélectionné: A0004 (TITRE DE PROPRIÉTÉ ET/OU DE TRANSPORT) (méthode Selenium, tentative {option_attempt})")
                    option_selected = True
                    break
                except Exception as click_err:
                    if option_attempt < max_option_attempts:
                        print(f"         ⚠️  Clic Selenium échoué: {click_err}")
                        print(f"         🔄 Passage à JavaScript fallback...")
                    driver.execute_script("arguments[0].click();", doc_type_option)
                    print(f"         ✅ Type sélectionné: A0004 (TITRE DE PROPRIÉTÉ ET/OU DE TRANSPORT) (méthode JavaScript, tentative {option_attempt})")
                    option_selected = True
                    break
                    
            except Exception as e:
                if option_attempt == max_option_attempts:
                    print(f"         ❌ Erreur sélection type document après {max_option_attempts} tentatives: {e}")
                    return False
        
        if not option_selected:
            print(f"      ❌ Impossible de sélectionner le type après {max_option_attempts} tentatives")
            return False
        
        # Attendre que le blocker AJAX disparaisse après sélection du type
        print("         ⏳ Attente mise à jour formulaire...")
        wait_for_ui_blocker_disappear(driver, timeout=10)
        hp.sleep(1)
        
        # 7.1.2: Entrer la référence "LTA"
        print("      2️⃣ Saisie de la référence 'LTA'...")
        
        # Attendre que le champ référence soit actif (enabled) après la sélection du type
        ref_input_success = False
        max_ref_attempts = 3
        
        for attempt in range(1, max_ref_attempts + 1):
            try:
                if attempt > 1:
                    print(f"      🔄 Tentative {attempt}/{max_ref_attempts}...")
                    hp.sleep(1)
                
                # Re-localiser l'input à chaque tentative (éviter stale element)
                ref_input = wait.until(
                    EC.presence_of_element_located((By.XPATH, "//label[contains(text(), 'Référence')]/parent::td/following-sibling::td//input[@type='text' and @maxlength='10']"))
                )
                
                # Attendre qu'il soit enabled (pas disabled après sélection type)
                wait.until(lambda d: ref_input.is_enabled() and not ref_input.get_attribute('disabled'))
                
                # Clear et saisie
                ref_input.clear()
                hp.sleep(0.3)
                ref_input.send_keys("LTA")
                
                # Vérifier que la valeur a été saisie
                if ref_input.get_attribute('value') == "LTA":
                    print("         ✓ Référence: LTA")
                    ref_input_success = True
                    hp.sleep(0.5)
                    break
                else:
                    print(f"         ⚠️  Valeur non enregistrée (tentative {attempt})")
                    
            except Exception as e:
                if attempt == max_ref_attempts:
                    print(f"      ⚠️  Méthode XPath échouée après {max_ref_attempts} tentatives: {e}")
                    # Méthode alternative: chercher par pattern d'ID
                    try:
                        print("      🔄 Tentative alternative (par ID)...")
                        ref_input_alt = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'mainTab:form7:j_id') and @type='text' and @maxlength='10' and not(@disabled)]"))
                        )
                        ref_input_alt.clear()
                        hp.sleep(0.3)
                        ref_input_alt.send_keys("LTA")
                        if ref_input_alt.get_attribute('value') == "LTA":
                            print("         ✓ Référence: LTA (méthode alternative)")
                            ref_input_success = True
                            hp.sleep(0.5)
                        else:
                            print("         ⚠️  Valeur non enregistrée (méthode alternative)")
                    except Exception as e2:
                        print(f"      ❌ Erreur saisie référence (méthode alternative): {e2}")
        
        if not ref_input_success:
            print("      ❌ Impossible de saisir la référence après toutes les tentatives")
            return False
        
        # 7.1.3: Sélectionner la date actuelle
        print("      3️⃣ Sélection de la date actuelle...")
        try:
            # Cliquer sur le bouton du date picker
            date_picker_btn = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "button.ui-datepicker-trigger"))
            )
            date_picker_btn.click()
            hp.sleep(1)
            
            # Sélectionner la date actuelle (ui-datepicker-today)
            today_cell = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "td.ui-datepicker-today a"))
            )
            today_cell.click()
            print("         ✓ Date actuelle sélectionnée")
            hp.sleep(0.5)
        except Exception as e:
            print(f"      ❌ Erreur sélection date: {e}")
            return False
        
        # 7.1.4: Upload du fichier LTA PDF — avec retry et vérification
        print("      4️⃣ Upload du fichier LTA PDF...")
        try:
            # Trouver le fichier LTA dans le dossier
            lta_name = os.path.basename(lta_folder_path)  # e.g., "12eme LTA"
            lta_pattern = os.path.join(lta_folder_path, f"{lta_name} - *.pdf")
            lta_files = glob.glob(lta_pattern)
            
            if not lta_files:
                print(f"      ❌ Fichier LTA PDF introuvable")
                print(f"         Pattern recherché: {lta_pattern}")
                return False
            
            lta_file_path = lta_files[0]
            lta_filename = os.path.basename(lta_file_path)
            absolute_path = os.path.abspath(lta_file_path)
            print(f"         📄 Fichier trouvé: {lta_filename}")
            
            # --- Retry upload + vérification (+ diagnostic de la réponse BADR) ---
            upload_verified = upload_annex_file(driver, wait, absolute_path, lta_filename, "LTA",
                                                debug_dir=lta_folder_path)

            if not upload_verified:
                print("      ❌ Upload LTA non vérifié — ARRÊT")
                return False
            
            # Stabilisation UI avant le 2e upload
            print("         ⏳ Stabilisation UI...")
            if not wait_for_ui_blocker_disappear(driver, timeout=5) and _blocker_stuck(driver):
                # Voile BlockUI coincé après l'upload (XHR sans réponse — DUM 16 du 29/12) :
                # ne pas continuer, le voile bloque tous les clics suivants (dropdown FACTURE…).
                # Rechargement complet → le DUM sera réessayé sur une page saine.
                print("         ⚠️  Voile bloqué après l'upload LTA (XHR sans réponse) — page bloquée")
                recover_from_stuck_blocker(driver, label="après upload LTA")
                return False
            hp.sleep(2)
            print("         ✓ Upload LTA traité, préparation pour le document MN...")
            
        except Exception as e:
            print(f"      ❌ Erreur upload fichier LTA: {e}")
            return False

        
        # ==================================================================
        # ÉTAPE 7.2: Deuxième Upload - Document MN du DUM actuel
        # ==================================================================
        print("\n   📤 Upload 2/2: Document MN pour ce DUM...")
        
        # Extraire le numéro du DUM depuis sheet_name (e.g., "Sheet 1" -> "1", "Sheet 10" -> "10")
        # Utiliser regex pour extraction exacte (évite erreurs si format change)
        sheet_name = dum_data.get('sheet_name', '')
        match = re.search(r'Sheet\s+(\d+)', sheet_name)
        if match:
            dum_number = match.group(1)  # Numéro exact extrait (e.g., "1", "10")
        else:
            # Fallback: essayer split (moins robuste mais compatible avec anciens formats)
            dum_number = sheet_name.split()[-1] if sheet_name.startswith('Sheet') else '1'
        mn_reference = f"mn{dum_number}"
        mn_filename = f"mn{dum_number}.pdf"
        
        # 7.2.0: Attendre que l'UI soit complètement prête après le premier upload
        print(f"      ⏳ Attente stabilisation complète UI...")
        hp.sleep(3)  # Pause supplémentaire pour permettre à l'UI de se réinitialiser
        
        # Fermer tout dropdown qui pourrait être resté ouvert
        try:
            open_panels = driver.find_elements(By.CSS_SELECTOR, "div.ui-selectonemenu-panel[style*='display: block']")
            if open_panels:
                print("         🔄 Fermeture dropdown résiduel...")
                driver.execute_script("arguments[0].style.display = 'none';", open_panels[0])
                hp.sleep(0.5)
        except:
            pass
        
        # 7.2.1: Sélectionner le type de document "FACTURE"
        print(f"      1️⃣ Sélection du type 'FACTURE'...")
        
        dropdown_opened = False
        max_attempts = 3
        
        for attempt in range(1, max_attempts + 1):
            try:
                if attempt > 1:
                    print(f"         🔄 Tentative {attempt}/{max_attempts}...")
                    hp.sleep(2)
                
                # Méthode 1: Utiliser le trigger CSS
                try:
                    # Attendre que le dropdown soit complètement réinitialisé
                    doc_type_container = wait.until(
                        EC.presence_of_element_located((By.ID, "mainTab:form7:comp1"))
                    )
                    
                    # Vérifier que le dropdown n'est pas déjà ouvert
                    try:
                        open_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                        print(f"         ℹ️  Dropdown déjà ouvert, fermeture...")
                        driver.execute_script("arguments[0].style.display = 'none';", open_panel)
                        hp.sleep(1)
                    except:
                        pass
                    
                    # Scroll et focus sur le conteneur
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", doc_type_container)
                    hp.sleep(0.5)
                    
                    # Chercher le trigger
                    doc_type_trigger = doc_type_container.find_element(By.CSS_SELECTOR, "div.ui-selectonemenu-trigger")
                    
                    # Essayer click standard
                    doc_type_trigger.click()
                    hp.sleep(1.5)
                    
                    # Vérifier si le dropdown s'est ouvert
                    dropdown_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                    if dropdown_panel:
                        print("         ✓ Dropdown type document ouvert (méthode click standard)")
                        dropdown_opened = True
                        break
                    
                except Exception as click_err:
                    # Méthode 2: JavaScript click
                    print(f"         ℹ️  Click standard échoué, tentative JavaScript...")
                    try:
                        doc_type_container = driver.find_element(By.ID, "mainTab:form7:comp1")
                        doc_type_trigger = doc_type_container.find_element(By.CSS_SELECTOR, "div.ui-selectonemenu-trigger")
                        driver.execute_script("arguments[0].click();", doc_type_trigger)
                        hp.sleep(1.5)
                        
                        # Vérifier ouverture
                        dropdown_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                        if dropdown_panel:
                            print("         ✓ Dropdown type document ouvert (méthode JavaScript)")
                            dropdown_opened = True
                            break
                    except Exception as js_err:
                        # Méthode 3: Click sur le label
                        print(f"         ℹ️  JavaScript échoué, tentative click sur label...")
                        try:
                            doc_type_label = driver.find_element(By.ID, "mainTab:form7:comp1_label")
                            doc_type_label.click()
                            hp.sleep(1.5)
                            
                            # Vérifier ouverture
                            dropdown_panel = driver.find_element(By.CSS_SELECTOR, "div#mainTab\\:form7\\:comp1_panel[style*='display: block']")
                            if dropdown_panel:
                                print("         ✓ Dropdown type document ouvert (méthode label)")
                                dropdown_opened = True
                                break
                        except:
                            pass
            
            except Exception as e:
                if attempt == max_attempts:
                    print(f"      ❌ Impossible d'ouvrir le dropdown après {max_attempts} tentatives: {e}")
                    return False
        
        if not dropdown_opened:
            print(f"      ❌ Dropdown non ouvert après {max_attempts} tentatives")
            return False
        
        # Sélectionner l'option "FACTURE"
        try:
            doc_type_option = wait.until(
                EC.element_to_be_clickable((By.XPATH, "//li[@data-label='FACTURE']"))
            )
            doc_type_option.click()
            print("         ✓ Type sélectionné: A0006 (FACTURE)")
            
            # Attendre que le blocker AJAX disparaisse après sélection du type
            print("         ⏳ Attente mise à jour formulaire...")
            if wait_for_ui_blocker_disappear(driver, timeout=5):
                print("         ✓ Formulaire mis à jour")
            hp.sleep(1)
        except Exception as e:
            print(f"      ❌ Erreur sélection option FACTURE: {e}")
            return False
        
        # 7.2.2: Entrer la référence "mnN"
        print(f"      2️⃣ Saisie de la référence '{mn_reference}'...")
        
        # Attendre que le champ référence soit actif après la sélection du type
        ref_input_success = False
        max_ref_attempts = 3
        
        for attempt in range(1, max_ref_attempts + 1):
            try:
                if attempt > 1:
                    print(f"      🔄 Tentative {attempt}/{max_ref_attempts}...")
                    hp.sleep(1)
                
                # Re-localiser l'input à chaque tentative (éviter stale element)
                ref_input = wait.until(
                    EC.presence_of_element_located((By.XPATH, "//label[contains(text(), 'Référence')]/parent::td/following-sibling::td//input[@type='text' and @maxlength='10']"))
                )
                
                # Attendre qu'il soit enabled
                wait.until(lambda d: ref_input.is_enabled() and not ref_input.get_attribute('disabled'))
                
                # Clear et saisie
                ref_input.clear()
                hp.sleep(0.3)
                ref_input.send_keys(mn_reference)
                
                # Vérifier que la valeur a été saisie
                if ref_input.get_attribute('value') == mn_reference:
                    print(f"         ✓ Référence: {mn_reference}")
                    ref_input_success = True
                    hp.sleep(0.5)
                    break
                else:
                    print(f"         ⚠️  Valeur non enregistrée (tentative {attempt})")
                    
            except Exception as e:
                if attempt == max_ref_attempts:
                    print(f"      ⚠️  Méthode XPath échouée après {max_ref_attempts} tentatives: {e}")
                    # Méthode alternative: chercher par pattern d'ID
                    try:
                        print("      🔄 Tentative alternative (par ID)...")
                        ref_input_alt = wait.until(
                            EC.presence_of_element_located((By.XPATH, "//input[contains(@id, 'mainTab:form7:j_id') and @type='text' and @maxlength='10' and not(@disabled)]"))
                        )
                        ref_input_alt.clear()
                        hp.sleep(0.3)
                        ref_input_alt.send_keys(mn_reference)
                        if ref_input_alt.get_attribute('value') == mn_reference:
                            print(f"         ✓ Référence: {mn_reference} (méthode alternative)")
                            ref_input_success = True
                            hp.sleep(0.5)
                        else:
                            print(f"         ⚠️  Valeur non enregistrée (méthode alternative)")
                    except Exception as e2:
                        print(f"      ❌ Erreur saisie référence (méthode alternative): {e2}")
        
        if not ref_input_success:
            print("      ❌ Impossible de saisir la référence après toutes les tentatives")
            return False
        
        # 7.2.3: Sélectionner la date actuelle (à nouveau)
        print("      3️⃣ Sélection de la date actuelle...")
        try:
            date_picker_btn = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "button.ui-datepicker-trigger"))
            )
            date_picker_btn.click()
            hp.sleep(1)
            
            today_cell = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "td.ui-datepicker-today a"))
            )
            today_cell.click()
            print("         ✓ Date actuelle sélectionnée")
            hp.sleep(0.5)
        except Exception as e:
            print(f"      ❌ Erreur sélection date: {e}")
            return False
        
        # 7.2.4: Upload du fichier MN PDF — avec retry et vérification
        print(f"      4️⃣ Upload du fichier {mn_filename}...")
        try:
            mn_file_path = os.path.join(lta_folder_path, mn_filename)
            
            if not os.path.exists(mn_file_path):
                print(f"      ❌ Fichier MN introuvable: {mn_filename}")
                print(f"         Chemin recherché: {mn_file_path}")
                return False
            
            absolute_path = os.path.abspath(mn_file_path)
            print(f"         📄 Fichier trouvé: {mn_filename}")
            
            # --- Retry upload + vérification (+ diagnostic de la réponse BADR) ---
            upload_verified = upload_annex_file(driver, wait, absolute_path, mn_filename, "MN",
                                                debug_dir=lta_folder_path)

            if not upload_verified:
                print("      ❌ Upload MN non vérifié — ARRÊT")
                return False
            
        except Exception as e:
            print(f"      ❌ Erreur upload fichier MN: {e}")
            return False
        
        # Vérification finale: les 2 documents (LTA + MN) sont bien présents
        print("\n   🔍 Vérification finale des 2 documents uploadés...")
        final_ok, final_missing = verify_uploaded_files(driver, [lta_filename, mn_filename], timeout=10)
        if final_ok:
            print(f"   ✅ Documents uploadés avec succès — LTA + MN confirmés dans la liste")
        else:
            print(f"   ⚠️  Documents manquants dans la liste finale: {final_missing}")
            print(f"   ❌ Impossible de confirmer tous les documents — ARRÊT")
            return False

        # Laisser le voile BlockUI se fermer (fadeOut ~400 ms après la réponse de l'upload) :
        # on ne conclut « coincé » que s'il est ENCORE affiché après l'attente (DUM 9, 30/12 :
        # le voile était en pleine animation de fermeture → faux « voile orphelin »).
        if not wait_for_ui_blocker_disappear(driver, timeout=6) and _blocker_stuck(driver):
            # Voile BlockUI coincé après l'upload MN (XHR sans réponse) : les 2 documents sont
            # dans la liste mais la page est bloquée → recharger, DUM réessayé proprement.
            print("   ⚠️  Voile bloqué après l'upload MN (XHR sans réponse) — page bloquée")
            recover_from_stuck_blocker(driver, label="après upload MN")
            return False

        
        # ==================================================================
        # ÉTAPE 8: Retour à l'onglet "Entête" pour validation finale
        # ==================================================================
        print("\n   📋 Navigation vers l'onglet 'Entête' pour validation...")
        
        # Attendre que le UI blocker disparaisse
        wait_for_ui_blocker_disappear(driver, timeout=10)
        hp.sleep(0.5)
        
        # Essayer plusieurs méthodes pour garantir qu'on est sur l'onglet Entête
        entete_navigation_success = False
        
        for attempt in range(1, 4):  # 3 tentatives maximum
            try:
                if attempt > 1:
                    print(f"      🔄 Tentative {attempt}/3...")
                    hp.sleep(1)
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Vérifier d'abord si l'onglet est déjà actif
                try:
                    active_tab = driver.find_element(By.CSS_SELECTOR, "li.ui-tabs-selected.ui-state-active a[href='#mainTab:tab0']")
                    if active_tab:
                        # Vérifier que le panneau Entête est visible
                        try:
                            entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                            if entete_panel.is_displayed():
                                print("      ✓ Onglet 'Entête' déjà actif et visible")
                                entete_navigation_success = True
                                break
                        except:
                            pass
                except:
                    pass  # Onglet pas actif, continuer avec le clic
                
                # Méthode 1: Click sur l'onglet Entête
                try:
                    entete_tab = wait.until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, "a[href='#mainTab:tab0']"))
                    )
                    
                    # Scroll into view
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", entete_tab)
                    hp.sleep(0.5)
                    
                    # Attendre que le blocker disparaisse avant de cliquer
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                    
                    # Essayer click standard puis JavaScript
                    try:
                        # Vérifier que l'élément est clickable
                        WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.CSS_SELECTOR, "a[href='#mainTab:tab0']")))
                        entete_tab.click()
                    except Exception as click_err:
                        print(f"      ⚠️  Clic normal échoué, utilisation JavaScript: {click_err}")
                        driver.execute_script("arguments[0].click();", entete_tab)
                    
                    hp.sleep(2)
                    
                    # Attendre que le blocker disparaisse après le clic
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                    
                    # Vérifier que l'onglet est bien actif
                    try:
                        active_tab = driver.find_element(By.CSS_SELECTOR, "li.ui-tabs-selected.ui-state-active a[href='#mainTab:tab0']")
                        if active_tab:
                            # Vérifier aussi que le panneau est visible
                            entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                            if entete_panel.is_displayed():
                                print("      ✓ Onglet 'Entête' actif et visible")
                                entete_navigation_success = True
                                break
                    except:
                        # Vérifier alternative: le panneau Entête est visible
                        try:
                            entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                            if entete_panel.is_displayed():
                                print("      ✓ Panneau 'Entête' visible")
                                entete_navigation_success = True
                                break
                        except:
                            pass
                except Exception as nav_err:
                    print(f"      ⚠️  Erreur navigation tentative {attempt}: {nav_err}")
                    
            except Exception as e:
                if attempt == 3:
                    print(f"      ❌ Impossible d'accéder à l'onglet Entête après 3 tentatives: {e}")
                    # Dernière tentative avec JavaScript direct
                    try:
                        print("      🔄 Dernière tentative avec JavaScript direct...")
                        driver.execute_script("""
                            var tab = document.querySelector('a[href="#mainTab:tab0"]');
                            if (tab) {
                                tab.click();
                            }
                        """)
                        hp.sleep(2)
                        wait_for_ui_blocker_disappear(driver, timeout=5)
                        # Vérifier si ça a marché
                        entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                        if entete_panel.is_displayed():
                            print("      ✓ Onglet 'Entête' activé via JavaScript")
                            entete_navigation_success = True
                        else:
                            return False
                    except:
                        return False
        
        if not entete_navigation_success:
            print("      ❌ Échec navigation vers 'Entête' après toutes les tentatives")
            print("      🔄 Dernière tentative forcée avec JavaScript et vérification stricte...")
            
            # Dernière tentative avec JavaScript direct et vérification stricte
            try:
                driver.execute_script("""
                    var tab = document.querySelector('a[href="#mainTab:tab0"]');
                    if (tab) {
                        tab.click();
                    }
                """)
                hp.sleep(3)  # Attendre plus longtemps
                wait_for_ui_blocker_disappear(driver, timeout=10)
                hp.sleep(1)
                
                # Vérification STRICTE: onglet actif ET panneau visible
                try:
                    active_tab = driver.find_element(By.CSS_SELECTOR, "li.ui-tabs-selected.ui-state-active a[href='#mainTab:tab0']")
                    entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                    if active_tab and entete_panel.is_displayed():
                        print("      ✅ Navigation réussie via JavaScript (vérification stricte)")
                        entete_navigation_success = True
                    else:
                        print("      ❌ Navigation échouée: onglet ou panneau non confirmé")
                except:
                    print("      ❌ Navigation échouée: éléments non trouvés")
            except Exception as final_err:
                print(f"      ❌ Échec navigation finale: {final_err}")
            
            # Si toujours pas de succès, abandonner
            if not entete_navigation_success:
                print("      ❌ Impossible de naviguer vers 'Entête' - abandon")
                return False
        
        # ==================================================================
        # ÉTAPE 9: Premier clic sur "VALIDER" pour révéler le champ Commerce électronique
        # ==================================================================
        print("\n   🔍 Premier clic sur 'VALIDER' pour révéler les champs manquants...")
        
        # Vérifier qu'on est bien sur l'onglet Entête avant de cliquer
        try:
            entete_panel = driver.find_element(By.ID, "mainTab:tab0")
            if not entete_panel.is_displayed():
                print("      ⚠️  Panneau Entête non visible, tentative de navigation...")
                entete_tab = driver.find_element(By.CSS_SELECTOR, "a[href='#mainTab:tab0']")
                driver.execute_script("arguments[0].click();", entete_tab)
                hp.sleep(2)
                wait_for_ui_blocker_disappear(driver, timeout=5)
        except:
            print("      ⚠️  Impossible de vérifier l'onglet Entête, continuation...")
        
        # Attendre que le blocker UI disparaisse avant de cliquer
        wait_for_ui_blocker_disappear(driver, timeout=10)
        hp.sleep(0.5)
        
        # Tentative avec retry pour cliquer sur VALIDER
        valider_clicked = False
        for valider_attempt in range(1, 4):  # 3 tentatives
            try:
                if valider_attempt > 1:
                    print(f"      🔄 Tentative clic VALIDER {valider_attempt}/3...")
                    hp.sleep(1)
                    wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Chercher le bouton VALIDER
                valider_btn = wait.until(
                    EC.presence_of_element_located((By.ID, "secure__2003"))
                )
                
                # Scroll into view
                driver.execute_script("arguments[0].scrollIntoView({block: 'center', behavior: 'smooth'});", valider_btn)
                hp.sleep(0.3)
                
                # Attendre que le blocker disparaisse
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Essayer clic normal puis JavaScript
                try:
                    WebDriverWait(driver, 5).until(EC.element_to_be_clickable((By.ID, "secure__2003")))
                    valider_btn.click()
                    print(f"      ✓ Bouton 'VALIDER' cliqué (tentative {valider_attempt})")
                except Exception as click_err:
                    print(f"      ⚠️  Clic normal échoué, utilisation JavaScript: {click_err}")
                    driver.execute_script("arguments[0].click();", valider_btn)
                    print(f"      ✓ Bouton 'VALIDER' cliqué via JavaScript (tentative {valider_attempt})")
                
                # Attendre que le blocker apparaisse puis disparaisse (indique que le traitement est en cours)
                hp.sleep(1)
                wait_for_ui_blocker_disappear(driver, timeout=10)
                hp.sleep(1)
                
                valider_clicked = True
                break
                
            except Exception as e:
                if valider_attempt == 3:
                    print(f"      ❌ Erreur clic VALIDER après 3 tentatives: {e}")
                    return False
                else:
                    print(f"      ⚠️  Erreur tentative {valider_attempt}: {e}")
        
        if not valider_clicked:
            print("      ❌ Impossible de cliquer sur VALIDER")
            return False
        
        print("      ✓ Champ 'Commerce électronique' devrait être révélé...")
        
        # Vérifier si le clic VALIDER a produit des changements (messages d'erreur, etc.)
        print("      🔍 Vérification de la réponse après clic VALIDER...")
        hp.sleep(1)
        try:
            # Chercher des messages d'erreur qui indiquent que la validation a été traitée
            error_messages = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error, span.ui-messages-error-detail")
            if error_messages:
                print(f"      ℹ️  {len(error_messages)} message(s) d'erreur détecté(s) - validation traitée")
            else:
                print("      ℹ️  Aucun message d'erreur visible - le formulaire peut être déjà valide")
        except:
            pass
        
        # ==================================================================
        # ÉTAPE 10: Cocher "Commerce électronique - Oui"
        # ==================================================================
        print("\n   ☑️  Activation 'Commerce électronique - Oui'...")
        
        # Vérifier STRICTEMENT qu'on est bien sur l'onglet Entête
        print("      🔍 Vérification stricte: onglet Entête actif...")
        on_correct_tab = False
        try:
            active_tab = driver.find_element(By.CSS_SELECTOR, "li.ui-tabs-selected.ui-state-active a")
            active_tab_text = active_tab.text.strip()
            print(f"      ℹ️  Onglet actif détecté: '{active_tab_text}'")
            
            if active_tab_text == "Entête":
                entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                if entete_panel.is_displayed():
                    print("      ✅ On est bien sur l'onglet Entête")
                    on_correct_tab = True
                else:
                    print("      ⚠️  Onglet Entête actif mais panneau non visible")
            else:
                print(f"      ❌ On est sur l'onglet '{active_tab_text}' au lieu de 'Entête'")
        except Exception as check_err:
            print(f"      ⚠️  Erreur vérification onglet: {check_err}")
        
        # Si pas sur le bon onglet, forcer la navigation
        if not on_correct_tab:
            print("      🔄 Navigation forcée vers l'onglet Entête...")
            try:
                entete_tab = driver.find_element(By.CSS_SELECTOR, "a[href='#mainTab:tab0']")
                driver.execute_script("arguments[0].click();", entete_tab)
                hp.sleep(3)  # Attendre plus longtemps
                wait_for_ui_blocker_disappear(driver, timeout=10)
                hp.sleep(1)
                
                # Vérifier à nouveau
                active_tab = driver.find_element(By.CSS_SELECTOR, "li.ui-tabs-selected.ui-state-active a")
                active_tab_text = active_tab.text.strip()
                if active_tab_text == "Entête":
                    entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                    if entete_panel.is_displayed():
                        print("      ✅ Navigation forcée réussie - on est sur Entête")
                        on_correct_tab = True
                    else:
                        print("      ❌ Navigation forcée échouée: panneau non visible")
                else:
                    print(f"      ❌ Navigation forcée échouée: toujours sur '{active_tab_text}'")
            except Exception as nav_err:
                print(f"      ❌ Erreur navigation forcée: {nav_err}")
            
            if not on_correct_tab:
                print("      ❌ Impossible de naviguer vers Entête - abandon")
                return False
        
        # Attendre que le blocker UI disparaisse
        wait_for_ui_blocker_disappear(driver, timeout=10)
        hp.sleep(1)
        
        # Attendre que le champ soit révélé après le clic VALIDER (peut prendre du temps)
        print("      ⏳ Attente du champ Commerce électronique...")
        max_wait_attempts = 15  # Augmenté à 15 tentatives
        commerce_table = None
        
        for wait_attempt in range(max_wait_attempts):
            try:
                # Chercher le tableau Commerce électronique
                commerce_table = driver.find_element(By.ID, "mainTab:form0:commerceElectronique")
                
                # Vérifier que le tableau est visible
                if not commerce_table.is_displayed():
                    if wait_attempt < max_wait_attempts - 1:
                        print(f"      ⏳ Tableau trouvé mais non visible (tentative {wait_attempt + 1}/{max_wait_attempts})...")
                        hp.sleep(1)
                        continue
                
                # Vérifier que le tableau contient des radios
                radios = commerce_table.find_elements(By.CSS_SELECTOR, "input[type='radio']")
                if len(radios) >= 2:
                    print(f"      ✓ Tableau Commerce électronique trouvé ({len(radios)} radios)")
                    break
                else:
                    if wait_attempt < max_wait_attempts - 1:
                        print(f"      ⏳ Tableau trouvé mais radios non prêts ({len(radios)} radios, tentative {wait_attempt + 1}/{max_wait_attempts})")
                        hp.sleep(1)
                    else:
                        print(f"      ⚠️  Tableau trouvé mais seulement {len(radios)} radio(s) disponibles")
            except Exception as find_err:
                if wait_attempt < max_wait_attempts - 1:
                    # Vérifier si le blocker UI est présent (peut bloquer la recherche)
                    try:
                        blocker = driver.find_element(By.CSS_SELECTOR, "div.ui-blockui")
                        if blocker.is_displayed():
                            print(f"      ⏳ Blocker UI présent, attente... (tentative {wait_attempt + 1}/{max_wait_attempts})")
                            wait_for_ui_blocker_disappear(driver, timeout=5)
                        else:
                            print(f"      ⏳ Champ non encore révélé (tentative {wait_attempt + 1}/{max_wait_attempts})...")
                    except:
                        print(f"      ⏳ Champ non encore révélé (tentative {wait_attempt + 1}/{max_wait_attempts})...")
                    hp.sleep(1)
                else:
                    print(f"      ❌ Champ Commerce électronique introuvable après {max_wait_attempts} tentatives")
                    print(f"      ⚠️  Dernière erreur: {find_err}")
                    
                    # Diagnostic: Vérifier l'état actuel de la page
                    print("      🔍 Diagnostic de l'état de la page...")
                    try:
                        # Vérifier quel onglet est actif
                        active_tab = driver.find_elements(By.CSS_SELECTOR, "li.ui-tabs-selected.ui-state-active a")
                        if active_tab:
                            print(f"      ℹ️  Onglet actif: {active_tab[0].text}")
                        else:
                            print("      ⚠️  Aucun onglet actif détecté")
                        
                        # Vérifier si on est sur l'onglet Entête
                        try:
                            entete_panel = driver.find_element(By.ID, "mainTab:tab0")
                            if entete_panel.is_displayed():
                                print("      ℹ️  Panneau Entête est visible")
                            else:
                                print("      ⚠️  Panneau Entête n'est PAS visible")
                        except:
                            print("      ⚠️  Panneau Entête introuvable")
                        
                        # Chercher toutes les tables dans le DOM
                        all_tables = driver.find_elements(By.TAG_NAME, "table")
                        print(f"      ℹ️  Nombre de tables trouvées dans le DOM: {len(all_tables)}")
                        
                        # Chercher par XPath alternatif
                        try:
                            commerce_table_alt = driver.find_element(By.XPATH, "//table[contains(@id, 'commerceElectronique')]")
                            if commerce_table_alt:
                                print("      ✓ Tableau trouvé via XPath alternatif")
                                commerce_table = commerce_table_alt
                                break
                        except:
                            print("      ⚠️  Tableau non trouvé via XPath alternatif")
                        
                        # Chercher tous les éléments avec "commerce" dans l'ID ou le nom
                        try:
                            commerce_elements = driver.find_elements(By.XPATH, "//*[contains(@id, 'commerce') or contains(@name, 'commerce')]")
                            print(f"      ℹ️  Éléments contenant 'commerce' trouvés: {len(commerce_elements)}")
                            for elem in commerce_elements[:5]:  # Afficher les 5 premiers
                                try:
                                    elem_id = elem.get_attribute('id') or 'N/A'
                                    elem_name = elem.get_attribute('name') or 'N/A'
                                    print(f"         - {elem.tag_name}: id={elem_id}, name={elem_name}")
                                except:
                                    pass
                        except:
                            pass
                        
                    except Exception as diag_err:
                        print(f"      ⚠️  Erreur lors du diagnostic: {diag_err}")
                    
                    return False
        
        if not commerce_table:
            print("      ❌ Tableau Commerce électronique non trouvé")
            return False
        
        hp.sleep(1)  # Délai supplémentaire pour stabilité
        
        # Tentative avec retry pour cocher le radio "Oui"
        max_retries = 5
        for attempt in range(max_retries):
            try:
                # Méthode 1: Cliquer sur le div.ui-radiobutton-box (interface visuelle)
                commerce_elec_radios = driver.find_elements(By.CSS_SELECTOR, "table#mainTab\\:form0\\:commerceElectronique div.ui-radiobutton-box")
                if len(commerce_elec_radios) >= 1:
                    # Attendre que l'élément soit cliquable
                    radio_box = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, "table#mainTab\\:form0\\:commerceElectronique div.ui-radiobutton-box")))
                    radio_box.click()
                    print("      ✓ Radio 'Commerce électronique - Oui' coché (méthode click)")
                    hp.sleep(1)
                    break  # Succès, sortir de la boucle
                else:
                    raise Exception(f"Aucun radio button trouvé (nombre: {len(commerce_elec_radios)})")
                    
            except Exception as click_err:
                if attempt < max_retries - 1:
                    print(f"      ⏳ Tentative {attempt + 1}/{max_retries} échouée: {str(click_err)[:80]}")
                    hp.sleep(1)
                else:
                    # Dernière tentative avec JavaScript
                    print(f"      ⚠️  Méthode click échouée, utilisation de JavaScript...")
                    try:
                        js_code = """
                        // Essayer plusieurs méthodes pour cocher le radio "Oui" (premier radio)
                        var radio = document.getElementById('mainTab:form0:commerceElectronique:0');
                        if (radio) {
                            radio.checked = true;
                            radio.click();
                            
                            // Déclencher les événements pour notifier PrimeFaces
                            var changeEvent = new Event('change', { bubbles: true });
                            radio.dispatchEvent(changeEvent);
                            
                            var clickEvent = new Event('click', { bubbles: true });
                            radio.dispatchEvent(clickEvent);
                            
                            // Aussi cliquer sur la div visible
                            var radioBox = radio.closest('.ui-radiobutton').querySelector('.ui-radiobutton-box');
                            if (radioBox) {
                                radioBox.click();
                            }
                            
                            return 'success';
                        } else {
                            // Chercher le premier input radio dans le tableau
                            var table = document.getElementById('mainTab:form0:commerceElectronique');
                            if (table) {
                                var radios = table.querySelectorAll('input[type="radio"]');
                                if (radios.length > 0) {
                                    radios[0].checked = true;
                                    radios[0].click();
                                    
                                    var changeEvent = new Event('change', { bubbles: true });
                                    radios[0].dispatchEvent(changeEvent);
                                    
                                    return 'success-alternative';
                                }
                            }
                            throw new Error('Radio button not found in DOM');
                        }
                        """
                        result = driver.execute_script(js_code)
                        print(f"      ✓ Radio coché via JavaScript ({result})")
                        hp.sleep(0.5)
                        break  # Succès avec JavaScript, sortir de la boucle
                    except Exception as js_error:
                        print(f"      ❌ Impossible de cocher Commerce électronique (toutes méthodes échouées): {js_error}")
                        traceback.print_exc()
                        return False
        
        # ==================================================================
        # ÉTAPE 11: Deuxième clic sur "VALIDER" pour soumettre la déclaration
        # ==================================================================
        print("\n   ✅ Validation finale de la déclaration...")
        try:
            # Cliquer sur le bouton VALIDER (deuxième fois - soumission finale)
            valider_btn = wait.until(
                EC.element_to_be_clickable((By.ID, "secure__2003"))
            )
            valider_btn.click()
            print("      ✓ Bouton 'VALIDER' cliqué (2ème fois - soumission)")
            
            # Attendre que la validation soit traitée
            print("      ⏳ Attente de la validation...")
            
            # Attendre que le blocker UI disparaisse (validation en cours)
            if wait_for_ui_blocker_disappear(driver, timeout=15):
                print("      ✓ Validation terminée (blocker disparu)")
            else:
                print("      ⚠️  Timeout blocker validation - continuons")
            
            # Pause supplémentaire pour stabilité
            hp.sleep(3)
            
            # ==================================================================
            # VÉRIFICATION DES MESSAGES DE VALIDATION (SUCCÈS OU ERREUR)
            # ==================================================================
            validation_error = False
            error_messages = []
            
            # D'abord, vérifier s'il y a des messages de SUCCÈS (ui-messages-info)
            has_success_message = False
            try:
                info_containers = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info")
                visible_info = [c for c in info_containers if c.is_displayed()]
                if visible_info:
                    has_success_message = True
                    print("      ℹ️  Message d'information détecté (probablement succès)")
            except:
                pass
            
            # Chercher messages d'erreur
            try:
                # Chercher UNIQUEMENT les conteneurs d'erreur VISIBLES
                all_error_containers = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-error")
                error_containers = [c for c in all_error_containers if c.is_displayed()]
                
                # ⚠️ IMPORTANT: Si on a un message de succès ET aucun conteneur d'erreur visible,
                # alors c'est une validation réussie (ne pas traiter comme erreur)
                if has_success_message and (not error_containers or len(error_containers) == 0):
                    print("      ✅ Message de succès détecté sans erreur - validation réussie")
                    validation_error = False
                    error_messages = []
                
                elif error_containers and len(error_containers) > 0:
                    print("      ⚠️  Conteneur d'erreur détecté")
                    
                    # ==================================================================
                    # VÉRIFIER SI BOUTON "DÉTAILS" EXISTE = PLUSIEURS ERREURS
                    # ==================================================================
                    has_details_button = False
                    try:
                        # Chercher le bouton "Détails" UNIQUEMENT dans les conteneurs d'erreur
                        for error_container in error_containers:
                            try:
                                details_btn = error_container.find_element(By.ID, "rapportMsgForm:showErrors")
                                if details_btn and details_btn.is_displayed():
                                    has_details_button = True
                                    break
                            except:
                                continue
                    except:
                        pass
                    
                    if has_details_button:
                        # ==================================================================
                        # BOUTON "DÉTAILS" DÉTECTÉ → TOUJOURS TRAITER COMME ERREUR
                        # ==================================================================
                        # ⚠️ RÈGLE CRITIQUE: Si le bouton "Détails" existe, c'est qu'il y a
                        # une liste d'erreurs cachée, même si le span error-detail est vide!
                        print(f"      ⚠️  Bouton 'Détails' détecté → Erreurs multiples présentes")
                        validation_error = True
                        error_messages.append("Plusieurs erreurs de validation détectées (cliquer sur 'Détails' dans BADR pour voir la liste)")
                        print(f"      ❌ Déclaration invalide (erreurs multiples)")
                        
                    else:
                        # ==================================================================
                        # MESSAGE UNIQUE → EXTRAIRE ET VÉRIFIER SI C'EST "COMMERCE ÉLECTRONIQUE"
                        # ==================================================================
                        print(f"      ℹ️  Pas de bouton 'Détails' → Message unique")
                        
                        # Extraire le message unique
                        try:
                            error_details = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-error-detail")
                            if error_details and len(error_details) > 0:
                                for detail in error_details:
                                    try:
                                        error_text = detail.text.strip()
                                        if error_text:
                                            lines = error_text.split('\n')
                                            for line in lines:
                                                line = line.strip()
                                                if line and line not in error_messages:
                                                    error_messages.append(line)
                                    except:
                                        continue
                        except Exception as extract_err:
                            print(f"      ⚠️  Erreur extraction message: {extract_err}")
                        
                        # Si pas de message extrait, chercher dans le conteneur
                        if not error_messages:
                            try:
                                for container in error_containers:
                                    try:
                                        container_text = container.text.strip()
                                        if container_text and "Erreur" in container_text:
                                            lines = container_text.split('\n')
                                            for line in lines:
                                                line = line.strip()
                                                if line and line != "Erreur :" and line not in error_messages:
                                                    error_messages.append(line)
                                    except:
                                        continue
                            except:
                                pass
                        
                        # Vérifier si c'est le message "Commerce électronique"
                        if len(error_messages) == 1:
                            single_msg = error_messages[0]
                            if "commerce électronique" in single_msg.lower() and "information obligatoire" in single_msg.lower():
                                # Message informatif → Ignorer
                                print(f"      ℹ️  Message informatif ignoré: {single_msg}")
                                error_messages = []
                                print("      ✅ Aucune erreur bloquante - validation réussie")
                            else:
                                # Erreur réelle unique
                                validation_error = True
                                print(f"      ⚠️  Erreur de validation détectée: {single_msg[:80]}{'...' if len(single_msg) > 80 else ''}")
                        elif len(error_messages) > 1:
                            # Cas rare: plusieurs messages extraits même sans bouton Détails
                            validation_error = True
                            print(f"      ⚠️  {len(error_messages)} erreurs détectées")
                        else:
                            # Aucun message d'erreur extrait
                            # Si on a un message de succès visible, c'est une validation réussie
                            if has_success_message:
                                print("      ✅ Conteneur d'erreur vide + message de succès → validation réussie")
                            else:
                                print("      ✅ Aucune erreur bloquante - validation réussie")
            except Exception as e:
                # Erreur lors de la détection - considérer comme pas d'erreur
                print(f"      ℹ️  Impossible de détecter les messages (probablement aucune erreur)")
            
            # Si erreur détectée, créer un log détaillé et marquer dans Excel
            if validation_error:
                print(f"\n   ❌ DÉCLARATION REFUSÉE - Erreurs de validation")
                
                # Extraire le numéro du DUM
                sheet_name = dum_data.get('sheet_name', '')
                dum_number = int(sheet_name.split()[-1]) if sheet_name.startswith('Sheet') else 1
                
                # ==================================================================
                # TENTER D'EXTRAIRE LA SÉRIE MÊME EN CAS D'ERREUR
                # ==================================================================
                # La série peut être visible dans la table même si la validation a échoué
                dum_series = None
                for extract_attempt in range(3):
                    try:
                        if extract_attempt > 0:
                            hp.sleep(1)
                        
                        # Re-find reference table on each attempt to avoid stale element
                        reference_table = driver.find_element(By.ID, "mainTab:form0:j_id_3p_d")
                        rows = reference_table.find_elements(By.TAG_NAME, "tr")
                        if len(rows) >= 2:
                            # Re-find row and cells to avoid stale element
                            data_row_cells = rows[1].find_elements(By.TAG_NAME, "td")
                            if len(data_row_cells) >= 5:
                                serie = data_row_cells[3].text.strip()
                                cle = data_row_cells[4].text.strip()
                                if serie and cle:
                                    dum_series = f"{serie}{cle}"
                                    print(f"      ℹ️  Série extraite malgré l'erreur: {dum_series}")
                                    break
                    except Exception as serie_err:
                        if extract_attempt < 2:
                            if "stale element" in str(serie_err).lower():
                                continue  # Retry on stale element
                        else:
                            print(f"      ⚠️  Impossible d'extraire la série après 3 tentatives: {serie_err}")
                
                # Si série non trouvée, utiliser un placeholder
                if not dum_series:
                    dum_series = "SÉRIE_INCONNUE"
                
                # Créer le fichier d'erreur
                lta_name_safe = lta_name.replace(' ', '_')
                error_filename = f"error-validating-declaration-dedouanement-{lta_name_safe}-DUM{dum_number}.txt"
                parent_dir = os.path.dirname(lta_folder_path)
                error_filepath = os.path.join(parent_dir, error_filename)
                
                from datetime import datetime
                current_datetime = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                
                # Analyser les catégories d'erreurs
                error_categories = []
                if any("crédit" in msg.lower() and "enlèvement" in msg.lower() for msg in error_messages):
                    error_categories.append("Crédit d'enlèvement manquant ou invalide")
                if any("ti-a" in msg.lower() or "propriete ti" in msg.lower() for msg in error_messages):
                    error_categories.append("Propriétés techniques incomplètes (TI-A)")
                if any("quantité" in msg.lower() for msg in error_messages):
                    error_categories.append("Données quantitatives manquantes")
                if any("tva" in msg.lower() for msg in error_messages):
                    error_categories.append("Informations TVA manquantes")
                if any("poids net" in msg.lower() for msg in error_messages):
                    error_categories.append("Divergence de poids net")
                
                # Créer le fichier log détaillé
                with open(error_filepath, 'w', encoding='utf-8') as f:
                    f.write("=" * 70 + "\n")
                    f.write("ERREUR - VALIDATION DÉCLARATION DÉDOUANEMENT\n")
                    f.write("=" * 70 + "\n\n")
                    
                    f.write(f"LTA: {lta_name}\n")
                    f.write(f"DUM: {dum_number}\n")
                    f.write(f"Date: {current_datetime}\n")
                    f.write(f"Étape: Validation finale déclaration dédouanement\n\n")
                    
                    f.write("-" * 70 + "\n")
                    f.write("DÉTAILS DUM:\n")
                    f.write("-" * 70 + "\n")
                    f.write(f"Sheet Name: {dum_data.get('sheet_name', 'N/A')}\n")
                    f.write(f"Total Value: {dum_data.get('total_value', 0)}\n")
                    f.write(f"Gross Weight: {dum_data.get('total_gross_weight', 0)}\n")
                    f.write(f"Positions: {dum_data.get('total_positions', 0)}\n")
                    f.write(f"Freight: {dum_data.get('total_freight', 0)}\n")
                    f.write(f"Insurance: {dum_data.get('insurance', 0)}\n")
                    f.write(f"Cartons: {dum_data.get('cartons', 0)}\n\n")
                    
                    f.write("=" * 70 + "\n")
                    f.write("MESSAGES D'ERREUR DU SYSTÈME:\n")
                    f.write("=" * 70 + "\n\n")
                    for i, msg in enumerate(error_messages, 1):
                        f.write(f"  • {msg}\n")
                    f.write("\n")
                    
                    if error_categories:
                        f.write("=" * 70 + "\n")
                        f.write("CATÉGORIES D'ERREURS DÉTECTÉES:\n")
                        f.write("=" * 70 + "\n\n")
                        for cat in error_categories:
                            f.write(f"  ✗ {cat}\n")
                        f.write("\n")
                    
                    f.write("=" * 70 + "\n")
                    f.write("ACTION REQUISE:\n")
                    f.write("=" * 70 + "\n\n")
                    f.write("Ce DUM n'a pas pu être validé automatiquement.\n")
                    f.write("Veuillez:\n")
                    f.write("  1. Vérifier les données du fichier Excel source\n")
                    f.write("  2. Corriger les informations manquantes\n")
                    f.write("  3. Créer la déclaration manuellement ou relancer le script\n\n")
                    
                    f.write("=" * 70 + "\n")
                    f.write("FICHIERS CONCERNÉS:\n")
                    f.write("=" * 70 + "\n\n")
                    f.write(f"  • Sheet Excel: {dum_data.get('sheet_name', 'N/A')}\n")
                    f.write(f"  • LTA Folder: {lta_name}/\n\n")
                    
                    f.write("=" * 70 + "\n")
                    f.write("FIN DU RAPPORT D'ERREUR\n")
                    f.write("=" * 70 + "\n")
                
                print(f"      ✓ Fichier d'erreur créé: {error_filename}")
                
                # Marquer "error_biz" avec série dans le fichier Excel (erreur métier BADR — pas de retry)
                mark_dum_as_error_in_excel(lta_folder_path, dum_number, serie=dum_series, is_business_error=True)
                
                print(f"      ❌ Déclaration refusée - Erreurs détectées")
                print(f"      ⏭️  Passage au DUM suivant...")
                
                # Retourner à l'accueil pour continuer avec le prochain DUM
                try:
                    hp.sleep(2)
                    accueil_btn = wait.until(EC.element_to_be_clickable((By.ID, "quitter")))
                    try:
                        accueil_btn.click()
                    except:
                        driver.execute_script("arguments[0].click();", accueil_btn)
                    hp.sleep(3)
                    driver.switch_to.default_content()
                    print("      ✓ Retour à l'accueil réussi")
                except:
                    try:
                        driver.switch_to.default_content()
                    except:
                        pass
                
                return False  # Indiquer l'échec de ce DUM
            
            # Si pas d'erreur, chercher message de succès (info)
            try:
                info_containers = driver.find_elements(By.CSS_SELECTOR, "div.ui-messages-info")
                if info_containers and len(info_containers) > 0:
                    info_details = driver.find_elements(By.CSS_SELECTOR, "span.ui-messages-info-detail")
                    if info_details and len(info_details) > 0:
                        info_text = info_details[0].text.strip()
                        if info_text:
                            print(f"      ℹ️  Message info: {info_text[:80]}...")
            except:
                pass
            
            print("      ✅ Déclaration validée avec succès")
            
        except Exception as e:
            print(f"      ❌ Erreur validation finale: {e}")
            return False
        
        print(f"\n   ✅ DUM {dum_data.get('sheet_name', 'DUM')} traité et validé avec succès!")
        
        # ==================================================================
        # ÉTAPE 12: Extraire la référence de déclaration et la sauvegarder
        # ==================================================================
        print("\n   📋 Extraction de la référence de déclaration...")
        dum_reference = None
        
        for extract_attempt in range(3):
            try:
                if extract_attempt > 0:
                    print(f"      🔄 Tentative extraction {extract_attempt + 1}/3...")
                    hp.sleep(1)
                
                # Attendre que la page soit stable
                hp.sleep(2)
                wait_for_ui_blocker_disappear(driver, timeout=5)
                
                # Re-find the reference table on each attempt to avoid stale element
                reference_table = wait.until(
                    EC.presence_of_element_located((By.ID, "mainTab:form0:j_id_3p_d"))
                )
                
                # Re-find rows to avoid stale element
                rows = reference_table.find_elements(By.TAG_NAME, "tr")
                if len(rows) >= 2:
                    # Re-find data row to avoid stale element
                    data_row_cells = rows[1].find_elements(By.TAG_NAME, "td")
                    
                    if len(data_row_cells) >= 5:
                        # Extract data immediately to avoid stale element
                        serie = data_row_cells[3].text.strip()
                        cle = data_row_cells[4].text.strip()
                        
                        # Combiner pour créer la référence complète
                        dum_reference = f"{serie}{cle}"
                        
                        print(f"      ✓ Référence extraite: {dum_reference}")
                        print(f"         - Série: {serie}")
                        print(f"         - Clé: {cle}")
                        
                        # Sauvegarder la référence dans result_LTAS.txt
                        save_dum_reference(lta_folder_path, dum_reference)
                        
                        # Extraire le numéro du DUM depuis sheet_name (ex: "Sheet 1" → 1)
                        sheet_name = dum_data.get('sheet_name', '')
                        dum_number = int(sheet_name.split()[-1]) if sheet_name.startswith('Sheet') else 1
                        
                        # Sauvegarder la série dans generated_excel
                        save_dum_series_to_excel(lta_folder_path, dum_number, dum_reference)
                        
                        # Success - break retry loop
                        break
                    else:
                        if extract_attempt < 2:
                            print(f"      ⚠️  Tentative {extract_attempt + 1}/3: Table de référence incomplète (cellules: {len(data_row_cells)})")
                            continue
                        else:
                            print(f"      ❌ Table de référence incomplète après 3 tentatives (cellules: {len(data_row_cells)})")
                            dum_reference = "REFERENCE_INCOMPLETE"
                else:
                    if extract_attempt < 2:
                        print(f"      ⚠️  Tentative {extract_attempt + 1}/3: Table de référence incomplète (lignes: {len(rows)})")
                        continue
                    else:
                        print(f"      ❌ Table de référence incomplète après 3 tentatives (lignes: {len(rows)})")
                        dum_reference = "REFERENCE_INCOMPLETE"
                    
            except Exception as e:
                if extract_attempt < 2:
                    print(f"      ⚠️  Tentative {extract_attempt + 1}/3 échouée: {e}")
                    if "stale element" in str(e).lower():
                        print(f"      ℹ️  Stale element - retry extraction référence")
                else:
                    print(f"      ❌ Erreur extraction référence après 3 tentatives: {e}")
                    dum_reference = "REFERENCE_ERROR"
        
        if not dum_reference:
            print(f"      ❌ Impossible d'extraire la référence après 3 tentatives")
            dum_reference = "REFERENCE_FAILED"
        
        # ==================================================================
        # ÉTAPE 13: Retour à l'accueil pour traiter le prochain DUM
        # ==================================================================
        print("\n   🏠 Retour à l'accueil pour le prochain DUM...")
        try:
            # Attendre que la page soit complètement stable après validation
            print("      ⏳ Attente stabilisation page...")
            hp.sleep(3)
            
            # Attendre que le blocker soit complètement disparu
            if wait_for_ui_blocker_disappear(driver, timeout=10):
                print("      ✓ Page stabilisée (blocker disparu)")
            else:
                print("      ⚠️  Timeout blocker - continuons")
            
            # Pause supplémentaire avant de cliquer sur Accueil
            hp.sleep(2)
            
            # Cliquer sur le bouton "Accueil" (id="quitter")
            accueil_btn = wait.until(
                EC.element_to_be_clickable((By.ID, "quitter"))
            )
            
            try:
                accueil_btn.click()
                print("      ✓ Bouton 'Accueil' cliqué")
            except Exception as click_error:
                print(f"      ⚠️  Clic normal intercepté, utilisation de JavaScript...")
                driver.execute_script("arguments[0].click();", accueil_btn)
                print("      ✓ Bouton 'Accueil' cliqué (via JavaScript)")
            
            # Attendre que le blocker de navigation disparaisse
            print("      ⏳ Attente navigation vers accueil...")
            if wait_for_ui_blocker_disappear(driver, timeout=10):
                print("      ✓ Navigation terminée (blocker disparu)")
            else:
                print("      ⚠️  Timeout blocker navigation")
            
            # Attendre le retour à la page d'accueil
            hp.sleep(3)
            
            # IMPORTANT: Sortir de l'iframe pour revenir au contexte principal
            driver.switch_to.default_content()
            print("      ✓ Sorti de l'iframe, retour au contexte principal")
            
            print("      ✓ Retour à l'accueil réussi")
            
        except Exception as e:
            print(f"      ❌ Erreur retour accueil: {e}")
            traceback.print_exc()
            # Essayer quand même de sortir de l'iframe
            try:
                driver.switch_to.default_content()
                print("      ⚠️  Sorti de l'iframe malgré l'erreur")
            except:
                pass
        
        return True
        
    except Exception as e:
        print(f"\n   ❌ Erreur remplissage formulaire: {e}")
        traceback.print_exc()
        
        # NETTOYAGE CRITIQUE: S'assurer de sortir de l'iframe et revenir à l'état initial
        print("\n   🧹 Nettoyage après erreur...")
        try:
            badr_return_to_home(driver, label="Nettoyage après erreur")
        except hp.BadrBlocked:
            raise
        except Exception as cleanup_err:
            print(f"      ⚠️  Erreur nettoyage: {cleanup_err}")
        
        return False

def process_lta_folder(driver, lta_folder_path, lta_name):
    """Process a complete LTA folder: read data and fill forms for all DUMs
    
    Args:
        driver: Selenium WebDriver instance (should be logged in)
        lta_folder_path: Path to LTA folder (e.g., "./8eme LTA")
        lta_name: Name of LTA (e.g., "8eme LTA")
    
    Returns:
        Number of DUMs successfully processed
    """
    try:
        print("\n" + "="*70)
        print(f"📁 TRAITEMENT DU DOSSIER: {lta_name}")
        print("="*70)
        
        # 1. Read shipper data from .txt file (parent directory)
        parent_dir = os.path.dirname(lta_folder_path)
        
        # Read from the new format file: "8eme_LTA_shipper_name.txt"
        safe_name = lta_name.replace(' ', '_')
        txt_file_path = os.path.join(parent_dir, f"{safe_name}_shipper_name.txt")
        
        if not os.path.exists(txt_file_path):
            print(f"❌ Fichier shipper introuvable: {safe_name}_shipper_name.txt")
            return 0
        
        shipper_data = read_shipper_from_txt(txt_file_path)
        if not shipper_data:
            print(f"❌ Impossible de lire les données depuis {txt_file_path}")
            return 0
        
        print(f"✓ Expéditeur: {shipper_data['shipper_name']}")
        
        # 1.5 CONDITION: Créer Etat de Dépotage SI ligne 2 existe (has_ds_mead)
        if shipper_data['has_ds_mead']:
            print(f"\n✅ LTA avec référence DS MEAD détectée")
            print(f"   - Série: {shipper_data['serie']}")
            print(f"   - Clé: {shipper_data['cle']}")
            print(f"   - Lieu: {shipper_data['loading_location']}")
            print("\n🔄 Création de l'Etat de Dépotage...")
            
            MAX_ED_RESTARTS = 2
            ed_success = False
            ed_result = None
            for ed_attempt in range(MAX_ED_RESTARTS):
                if ed_attempt > 0:
                    print(f"\n🔄 RESTART COMPLET ED - Tentative {ed_attempt + 1}/{MAX_ED_RESTARTS}")
                    print("   ℹ️  Un lot a échoué - ré-création de l'ED entier depuis l'accueil...")
                    try:
                        driver.switch_to.default_content()
                    except:
                        pass
                    return_to_home_after_error(driver)
                    hp.backoff_pause(ed_attempt, "ED")
                ED_SAVE_CLICKED['value'] = False
                ed_result = create_etat_depotage(driver, lta_folder_path, shipper_data)
                if ed_result is True:
                    ed_success = True
                    break
                if ed_result is ED_CREATE_BUSINESS_ERROR:
                    print("   ⚠️  Échec validation ED déjà sauvegardé (ex. poids E2800124, ligne de lot) — pas de nouvel ED.")
                    print("      Correction manuelle requise. Passage au LTA suivant.")
                    break
                print(f"   ❌ ED tentative {ed_attempt + 1}/{MAX_ED_RESTARTS} échouée")
                if pending_ed_checkpoint(lta_folder_path, "ED standard"):
                    # ED déjà sauvegardé (checkpoint): accueil (rechargement) puis REPRISE de CET ED
                    if resume_saved_ed_after_failure(
                            driver, lta_folder_path, "ED standard",
                            on_validated=lambda ref: write_shipper_ds_line4(lta_folder_path, ref)):
                        ed_result = True
                        ed_success = True
                    break
                if ED_SAVE_CLICKED['value']:
                    # Un checkpoint (ou la sauvegarde finale) a déjà enregistré l'ED dans BADR:
                    # le recréer ferait un 2e ED en double → reprise MANUELLE depuis le checkpoint.
                    print("   ⚠️  L'ED est déjà SAUVEGARDÉ dans BADR — pas de re-création automatique (doublon).")
                    print(f"   👉 Terminez-le à la main: {os.path.basename(ed_checkpoint_file(lta_folder_path))}")
                    break
            
            if not ed_success:
                if ed_result is ED_CREATE_BUSINESS_ERROR:
                    print("❌ Etat de Dépotage — validation échouée (voir fichier -----------error-* du LTA ou log).")
                else:
                    print("❌ Échec création Etat de Dépotage après tous les restarts - Arrêt du traitement")
                return 0
            
            print("\n✅ Etat de Dépotage créé avec succès - Passage aux DUMs")
            
            # Retour à l'accueil après Etat de Dépotage
            print("\n🏠 Retour à l'accueil après Etat de Dépotage...")
            try:
                # Créer WebDriverWait pour cette section
                wait = WebDriverWait(driver, 10)
                
                # Attendre un peu pour que la page soit stable
                hp.sleep(2)
                
                # Cliquer sur le bouton "Accueil" (id="quitter")
                accueil_btn = wait.until(
                    EC.element_to_be_clickable((By.ID, "quitter"))
                )
                
                try:
                    accueil_btn.click()
                    print("      ✓ Bouton 'Accueil' cliqué")
                except Exception as click_error:
                    print(f"      ⚠️  Clic normal intercepté, utilisation de JavaScript...")
                    driver.execute_script("arguments[0].click();", accueil_btn)
                    print("      ✓ Bouton 'Accueil' cliqué (via JavaScript)")
                
                # Attendre le retour à la page d'accueil
                hp.sleep(3)
                
                # IMPORTANT: Sortir de l'iframe pour revenir au contexte principal
                driver.switch_to.default_content()
                print("      ✓ Sorti de l'iframe, retour au contexte principal")
                
                print("      ✓ Retour à l'accueil réussi")
                
            except Exception as e:
                print(f"      ❌ Erreur retour accueil (bouton): {e}")
                traceback.print_exc()
                
                # FALLBACK: retour via l'application puis /badr/Login (jamais hab_index.xhtml en direct)
                try:
                    badr_return_to_home(driver, label="Retour à l'accueil (secours)")
                except hp.BadrBlocked:
                    raise
                except Exception as e2:
                    print(f"      ❌ Erreur retour accueil (secours): {e2}")
                    try:
                        driver.switch_to.default_content()
                    except Exception:
                        pass
        else:
            print("\n⏭️  LTA sans référence DS MEAD (ligne 2 absente)")
            print("   → Saut de l'Etat de Dépotage, passage direct aux DUMs")
        
        # 2. Find and read summary_file Excel
        summary_files = glob.glob(os.path.join(lta_folder_path, "summary_file*.xlsx"))
        if not summary_files:
            print(f"❌ Aucun summary_file trouvé dans {lta_folder_path}")
            return 0
        
        summary_file_path = summary_files[0]
        print(f"✓ Fichier summary: {os.path.basename(summary_file_path)}")
        
        # 3. Read all DUM data from summary
        dum_list = read_dum_data_from_summary(summary_file_path)
        if not dum_list:
            print(f"❌ Aucune donnée DUM trouvée dans {summary_file_path}")
            return 0
        
        print(f"\n📊 {len(dum_list)} DUMs à traiter:")
        for i, dum in enumerate(dum_list, 1):
            print(f"   {i}. {dum.get('sheet_name')} - Valeur: {dum.get('total_value')} - Poids: {dum.get('total_gross_weight')}")
        
        # 4. Process each DUM
        successful_count = 0
        
        for i, dum_data in enumerate(dum_list, 1):
            print(f"\n{'='*70}")
            print(f"DUM {i}/{len(dum_list)}: {dum_data.get('sheet_name')}")
            print(f"{'='*70}")
            
            # Create declaration (this navigates to the form)
            if not create_declaration(driver):
                print(f"❌ Échec création déclaration pour {dum_data.get('sheet_name')}")
                continue
            
            # Fill the form with shipper and DUM data
            if fill_declaration_form(driver, shipper_data['shipper_name'], dum_data, lta_folder_path, shipper_data['lta_reference_clean']):
                successful_count += 1
                print(f"✅ DUM {i} traité avec succès")
            else:
                print(f"❌ Échec remplissage formulaire pour DUM {i}")
        
        print("\n" + "="*70)
        print(f"✅ DOSSIER '{lta_name}' TERMINÉ: {successful_count}/{len(dum_list)} DUMs traités")
        print("="*70)
        
        # Ajouter le séparateur *** après avoir traité tous les DUMs de ce LTA
        if successful_count > 0:
            add_lta_separator()
            
            # Envoyer l'email avec le fichier Excel mis à jour après tous les DUMs
            try:
                from gui.utils.email_sender import send_excel_after_lta_completion
                # Trouver le fichier generated_excel mis à jour
                generated_excel_files = glob.glob(os.path.join(lta_folder_path, "generated_excel*.xlsx"))
                if generated_excel_files:
                    # Utiliser le premier fichier trouvé (normalement il n'y en a qu'un)
                    excel_file = generated_excel_files[0]
                    send_excel_after_lta_completion(excel_file, lta_name, lta_folder_path=os.path.dirname(lta_folder_path))
                    print(f"   📧 Email envoyé avec le fichier Excel du LTA '{lta_name}'")
            except Exception as email_error:
                # Ne pas bloquer le processus si l'email échoue
                print(f"   ⚠️  Erreur envoi email (non bloquant): {email_error}")

        print("="*70)
        
        return successful_count
        
    except Exception as e:
        print(f"\n❌ Erreur traitement dossier LTA: {e}")
        traceback.print_exc()
        return 0

def create_declaration(driver):
    """Crée une nouvelle déclaration avec tous les champs requis"""
    try:
        wait = WebDriverWait(driver, 15)  # Augmenté à 15 secondes
        
        # ÉTAPE 0: Ouvrir le menu "DEDOUANEMENT" (collapsible)
        print("\n📂 Ouverture du menu 'DEDOUANEMENT'...")
        
        # Chercher et cliquer sur "DEDOUANEMENT" pour l'ouvrir — SAUF s'il est déjà ouvert
        # (nouvelle tentative sans rechargement de la page d'accueil : re-cliquer le h3
        # replierait le menu et « Créer une déclaration » redeviendrait invisible).
        dedouanement_clicked = False
        try:
            _panel_ded = driver.find_elements(By.ID, "_2000")
            if _panel_ded and _panel_ded[0].is_displayed():
                print("   ℹ️  Menu 'DEDOUANEMENT' déjà ouvert — pas de re-clic")
                dedouanement_clicked = True
        except Exception:
            pass
        
        # Méthode 1: Par h3 avec classe ui-panelmenu-header contenant "DEDOUANEMENT"
        if not dedouanement_clicked:
            try:
                print("   Tentative 1: Recherche par h3.ui-panelmenu-header...")
                # Chercher le <a> dans le <h3> qui contient "DEDOUANEMENT"
                dedouanement_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header')]//a[contains(text(), 'DEDOUANEMENT')]"))
                )
                driver.execute_script("arguments[0].scrollIntoView(true);", dedouanement_link)
                hp.sleep(0.5)
                dedouanement_link.click()
                print("✓ Menu 'DEDOUANEMENT' cliqué!")
                dedouanement_clicked = True
                hp.sleep(2)  # Attendre l'animation du menu
            except Exception as e:
                print(f"   ❌ Méthode 1 échouée: {e}")
        
        # Méthode 2: Cliquer directement sur le h3
        if not dedouanement_clicked:
            try:
                print("   Tentative 2: Recherche du h3 directement...")
                dedouanement_h3 = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//h3[contains(@class, 'ui-panelmenu-header') and contains(., 'DEDOUANEMENT')]"))
                )
                driver.execute_script("arguments[0].scrollIntoView(true);", dedouanement_h3)
                hp.sleep(0.5)
                dedouanement_h3.click()
                print("✓ Menu 'DEDOUANEMENT' cliqué (h3)!")
                dedouanement_clicked = True
                hp.sleep(2)
            except Exception as e:
                print(f"   ❌ Méthode 2 échouée: {e}")
        
        # Méthode 3: Chercher tous les h3 et trouver celui avec DEDOUANEMENT
        if not dedouanement_clicked:
            try:
                print("   Tentative 3: Recherche parmi tous les h3...")
                all_h3 = driver.find_elements(By.TAG_NAME, "h3")
                print(f"   Trouvé {len(all_h3)} éléments h3")
                for h3 in all_h3:
                    h3_text = h3.text.strip()
                    print(f"   - h3 text: '{h3_text}'")
                    if "DEDOUANEMENT" in h3_text or "DÉDOUANEMENT" in h3_text:
                        driver.execute_script("arguments[0].scrollIntoView(true);", h3)
                        hp.sleep(0.5)
                        h3.click()
                        print("✓ Menu 'DEDOUANEMENT' trouvé et cliqué!")
                        dedouanement_clicked = True
                        hp.sleep(2)
                        break
            except Exception as e:
                print(f"   ❌ Méthode 3 échouée: {e}")
        
        if not dedouanement_clicked:
            print("\n❌ Impossible de cliquer sur DEDOUANEMENT!")
            return False
        
        print("\n✅ Menu DEDOUANEMENT ouvert avec succès!")
        
        # ÉTAPE 1: Cliquer sur "Créer une déclaration"
        print("\n📝 Clic sur 'Créer une déclaration'...")
        
        # Le lien devrait maintenant être visible (ID: _2001)
        create_link = None
        
        # Méthode 1: Par ID exact
        try:
            print("   Recherche par ID '_2001'...")
            create_link = wait.until(
                EC.element_to_be_clickable((By.ID, "_2001"))
            )
            print("   ✓ Trouvé par ID!")
        except Exception as e:
            print(f"   ❌ Pas trouvé par ID: {e}")
        
        # Méthode 2: Par texte du span
        if not create_link:
            try:
                print("   Recherche par texte 'Créer une déclaration'...")
                create_link = wait.until(
                    EC.element_to_be_clickable((By.XPATH, "//span[@class='ui-menuitem-text' and contains(text(), 'Créer une déclaration')]/parent::a"))
                )
                print("   ✓ Trouvé par texte!")
            except Exception as e:
                print(f"   ❌ Pas trouvé par texte: {e}")
        
        if not create_link:
            print("\n❌ IMPOSSIBLE de trouver le lien 'Créer une déclaration'!")
            return False
        
        # Cliquer sur le lien trouvé
        driver.execute_script("arguments[0].scrollIntoView(true);", create_link)
        hp.sleep(0.5)
        create_link.click()
        print("✓ Lien 'Créer une déclaration' cliqué!")
        
        # Attendre le chargement complet de la nouvelle page/formulaire
        print("   ⏳ Attente du chargement du formulaire...")
        hp.sleep(5)  # Augmenté à 5 secondes
        
        print("\n✅ Formulaire 'Créer une déclaration' ouvert!")
        
        # IMPORTANT: Basculer vers l'iframe qui contient le formulaire!
        print("\n🔄 Basculement vers l'iframe du formulaire...")
        try:
            # Attendre que l'iframe soit présent
            iframe = wait.until(
                EC.presence_of_element_located((By.ID, "iframeMenu"))
            )
            print("   ✓ iframe 'iframeMenu' trouvé")
            
            # Basculer vers l'iframe
            driver.switch_to.frame(iframe)
            print("   ✓ Basculé vers l'iframe")
            
            # Attendre un peu pour que le contenu de l'iframe se charge
            hp.sleep(2)
            # Page de refus F5 servie dans l'iframe ? + hook XHR (réponse AJAX F5)
            _check_current_frame_block(driver)
            hp.check_page(driver)
        except Exception as e:
            print(f"   ❌ Erreur lors du basculement vers l'iframe: {e}")
            print("   ⚠️  Tentative sans iframe...")
        
        # ÉTAPE 2: Trouver et remplir le premier autocomplete (Bureau: 301)
        print("\n🔍 Recherche du champ Bureau (dans l'iframe)...")
        
        # Attendre que l'input autocomplete soit présent
        try:
            bureau_input = wait.until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "input.ui-autocomplete-input[role='textbox']"))
            )
            print("   ✓ Champ Bureau trouvé")
        except Exception as e:
            print(f"   ❌ Champ Bureau non trouvé: {e}")
            # Page de refus F5 dans l'iframe (blocage) plutôt qu'un simple retard ?
            _check_current_frame_block(driver)
            print("   🔍 Recherche d'inputs alternatifs...")
            
            # Essayer de trouver tous les inputs
            all_inputs = driver.find_elements(By.TAG_NAME, "input")
            print(f"   Trouvé {len(all_inputs)} inputs sur la page")
            for i, inp in enumerate(all_inputs[:10]):
                try:
                    inp_id = inp.get_attribute("id")
                    inp_type = inp.get_attribute("type")
                    inp_role = inp.get_attribute("role")
                    inp_class = inp.get_attribute("class")
                    print(f"   {i+1}. ID='{inp_id}' | Type='{inp_type}' | Role='{inp_role}' | Class='{inp_class[:50]}'")
                except:
                    pass
            
            # Arrêter ici pour déboguer
            print("\n⚠️  Impossible de continuer - champ Bureau non trouvé")
            return False
        
        bureau_input.clear()
        bureau_input.send_keys("301")
        print("✓ Valeur '301' saisie dans Bureau")
        hp.sleep(2)  # Attendre les suggestions
        
        # Cliquer sur la suggestion (nouvelles tentatives : re-saisie, clic JavaScript, clavier)
        print("   Clic sur la suggestion Bureau...")
        if not _select_autocomplete_suggestion(driver, bureau_input, "301", "Bureau"):
            print("   ❌ Suggestion Bureau introuvable après plusieurs tentatives — abandon de la création")
            return False
        print("✓ Bureau sélectionné")
        hp.sleep(1)
        
        # ÉTAPE 3: Remplir le deuxième autocomplete (Régime: 010)
        print("\n🔍 Recherche du champ Régime...")
        # Trouver le deuxième input autocomplete
        regime_inputs = driver.find_elements(By.CSS_SELECTOR, "input.ui-autocomplete-input[role='textbox']")
        if len(regime_inputs) > 1:
            regime_input = regime_inputs[1]  # Le deuxième
        else:
            regime_input = driver.find_element(By.CSS_SELECTOR, "input.ui-autocomplete-input[role='textbox']")
        
        regime_input.clear()
        regime_input.send_keys("010")
        print("✓ Valeur '010' saisie dans Régime")
        hp.sleep(2)  # Attendre les suggestions
        
        # Cliquer sur la suggestion (nouvelles tentatives : re-saisie, clic JavaScript, clavier)
        print("   Clic sur la suggestion Régime...")
        if not _select_autocomplete_suggestion(driver, regime_input, "010", "Régime"):
            print("      ⚠️  Impossible de sélectionner Régime, continuation avec valeur saisie...")
        
        hp.sleep(1)
        
        # ÉTAPE 4: Cocher le PREMIER radio button (Création sur formulaire vierge)
        print("\n☑️  Vérification du radio button 'Formulaire vierge'...")
        # Ce radio est déjà coché par défaut (checked="checked")
        # On peut vérifier ou le re-cliquer si nécessaire
        try:
            radio1_box = wait.until(
                EC.presence_of_element_located((By.ID, "rootForm:modeTransport_radioId1:0"))
            )
            # Vérifier s'il est déjà coché
            if radio1_box.get_attribute("checked") == "checked":
                print("✓ Radio 'Formulaire vierge' déjà coché (par défaut)")
            else:
                # Cliquer sur la box si pas coché
                parent_box = radio1_box.find_element(By.XPATH, "./ancestor::div[@class='ui-radiobutton']//div[@class='ui-radiobutton-box ui-widget ui-corner-all ui-state-default']")
                parent_box.click()
                print("✓ Radio 'Formulaire vierge' coché")
        except:
            print("⚠️  Radio 'Formulaire vierge' - utilisation valeur par défaut")
        
        hp.sleep(1)
        
        # ÉTAPE 5: Sélectionner "Normale" dans le select
        print("\n📋 Sélection de 'Normale' dans la catégorie...")
        # Cliquer sur le select pour l'ouvrir
        select_trigger = wait.until(
            EC.element_to_be_clickable((By.CSS_SELECTOR, "div.ui-selectonemenu-trigger"))
        )
        select_trigger.click()
        hp.sleep(1)
        
        # Cliquer sur l'option "Normale"
        normale_option = wait.until(
            EC.element_to_be_clickable((By.XPATH, "//li[@data-label='Normale']"))
        )
        normale_option.click()
        print("✓ 'Normale' sélectionné")
        hp.sleep(1)
        
        # ÉTAPE 6: Cocher le DEUXIÈME radio button (Déclaration existante)
        print("\n☑️  Clic sur le radio 'Déclaration existante'...")
        try:
            # Méthode directe: chercher tous les div.ui-radiobutton-box et prendre le 2ème
            hp.sleep(1)
            all_radios = driver.find_elements(By.CSS_SELECTOR, "div.ui-radiobutton-box")
            if len(all_radios) >= 2:
                all_radios[1].click()  # Le deuxième = Déclaration existante
                print("✓ Radio 'Déclaration existante' coché")
            else:
                print(f"⚠️  Radios insuffisants (trouvé: {len(all_radios)})")
                raise Exception(f"Nombre de radios insuffisant: {len(all_radios)}")
        except Exception as e:
            print(f"❌ Impossible de cocher le radio 'Déclaration existante': {e}")
        
        hp.sleep(1)
        
        # ÉTAPE 7: Remplir les champs de référence
        print("\n📝 Remplissage des champs de référence...")
        
        # Bureau (301)
        bureau_ref = wait.until(
            EC.presence_of_element_located((By.ID, "rootForm:refExist_bureauId"))
        )
        bureau_ref.clear()
        bureau_ref.send_keys("301")
        print("   ✓ Bureau: 301")
        
        # Régime (010) - IGNORÉ car en lecture seule après avoir coché "Déclaration existante"
        # Le champ prend automatiquement une valeur par défaut
        print("   ⏭️  Régime: ignoré (lecture seule avec valeur par défaut)")
        
        # Année (dynamique - année courante)
        current_year = str(time.strftime("%Y"))
        annee_ref = driver.find_element(By.ID, "rootForm:refExist_anneeId")
        annee_ref.clear()
        annee_ref.send_keys(current_year)
        print(f"   ✓ Année: {current_year}")
        
        # Série (24287)
        serie_ref = driver.find_element(By.ID, "rootForm:refExist_serieId")
        serie_ref.clear()
        serie_ref.send_keys("00004")
        print("   ✓ Série: 00004")
        
        # Clé (P)
        cle_ref = driver.find_element(By.ID, "rootForm:refExist_cleId")
        cle_ref.clear()
        cle_ref.send_keys("V")
        print("   ✓ Clé: V")
        
        hp.sleep(1)
        
        # ÉTAPE 7.5: Cocher la checkbox "Déclaration enregistrée"
        print("\n☑️  Clic sur 'Déclaration enregistrée'...")
        try:
            # Trouver la checkbox par l'ID de la div parente
            decl_enregistree_checkbox = wait.until(
                EC.element_to_be_clickable((By.CSS_SELECTOR, "div#rootForm\\:cbxdedDecEnreg div.ui-chkbox-box"))
            )
            decl_enregistree_checkbox.click()
            print("✓ Checkbox 'Déclaration enregistrée' cochée")
        except Exception as e:
            print(f"⚠️  Erreur checkbox 'Déclaration enregistrée': {e}")
            # Méthode alternative par ID de l'input
            try:
                checkbox_input = driver.find_element(By.ID, "rootForm:cbxdedDecEnreg_input")
                # Cliquer sur la div.ui-chkbox-box parente
                checkbox_box = checkbox_input.find_element(By.XPATH, "./ancestor::div[@class='ui-chkbox']//div[@class='ui-chkbox-box ui-widget ui-corner-all ui-state-default']")
                checkbox_box.click()
                print("✓ Checkbox 'Déclaration enregistrée' cochée (méthode alternative)")
            except Exception as e2:
                print(f"❌ Impossible de cocher 'Déclaration enregistrée': {e2}")
        
        hp.sleep(1)
        
        # ÉTAPE 8: Cliquer sur Confirmer
        print("\n✅ Clic sur 'Confirmer'...")
        confirmer_btn = wait.until(
            EC.element_to_be_clickable((By.ID, "rootForm:btnConfirmer"))
        )
        confirmer_btn.click()
        print("✓ Bouton Confirmer cliqué")
        hp.sleep(3)
        
        print("\n✅ Déclaration créée avec succès !")
        print("⏸️  Vérifiez le screenshot 'badr_screenshot_after_confirmation_*.png'")
        
        return True
        
    except Exception as e:
        print(f"\n❌ Erreur lors de la création de la déclaration: {e}")
        import traceback
        traceback.print_exc()
        return False

def _extract_lta_number(folder_name):
    """Extract the numeric value from LTA folder name for sorting
    
    Examples:
        "1er LTA" -> 1
        "2eme LTA" -> 2
        "10eme LTA" -> 10
        "12eme LTA" -> 12
        
    Args:
        folder_name: Folder name like "1er LTA", "2eme LTA", etc.
        
    Returns:
        int: The numeric value, or 9999 if not found (for sorting at end)
    """
    import re
    # Match patterns like "1er", "2eme", "10eme", "12eme", etc.
    match = re.search(r'(\d+)', folder_name)
    if match:
        return int(match.group(1))
    return 9999  # Put unmatched folders at the end

def find_lta_folders(base_path="."):
    """Find all LTA folders in the current directory
    
    Returns:
        List of tuples: (folder_path, folder_name) sorted by numeric order (1er, 2eme, 10eme, etc.)
    """
    all_directories = [d for d in os.listdir(base_path) 
                      if os.path.isdir(os.path.join(base_path, d))]
    
    lta_folders = []
    for directory in all_directories:
        if 'lta' in directory.lower():
            folder_path = os.path.join(base_path, directory)
            lta_folders.append((folder_path, directory))
    
    # Sort by numeric order (1er, 2eme, 10eme, etc.) instead of alphabetic
    lta_folders.sort(key=lambda x: _extract_lta_number(x[1]))
    
    return lta_folders

def read_generated_excel_dum_weights(lta_folder_path):
    """
    P,BRUT de chaque DUM de generated_excel (feuille Summary), dans l'ordre:
    {numéro DUM: poids}. Même disposition que le dialogue de config partielle
    (libellé "DUM N" en colonne C à la ligne 11 + 7k, P,BRUT 4 lignes plus bas).
    """
    excel_files = glob.glob(os.path.join(lta_folder_path, "generated_excel*.xlsx"))
    if not excel_files:
        return {}
    close_excel_file(excel_files[0])
    wb = load_workbook(excel_files[0], data_only=True)
    try:
        ws = wb['Summary']
        weights = {}
        for dum_idx in range(1, 51):
            row = 11 + (dum_idx - 1) * 7
            label = ws[f'C{row}'].value
            if not label or 'DUM' not in str(label).upper():
                break
            weights[dum_idx] = round(float(ws[f'B{row + 4}'].value or 0), 2)
        return weights
    finally:
        wb.close()

def process_blocage_partial_ed(driver, lta_folder_path, partial_config, partial_number, blocage_info):
    """
    LTA blocage + partiel: traite le partiel fusionné avec le blocage.

    Son ED existe déjà (créé avec les waybills bloqués): on le MODIFIE avec la DS
    série de ce partiel — suppression des lots à la référence LTA, conservation
    des waybills bloqués (MA...), ajout des lots des seuls DUMs de ce partiel.

    Returns:
        bool: True si l'ED a été modifié et validé, False sinon
    """
    partial_data = find_partial_by_number(partial_config, partial_number)
    if not partial_data:
        print(f"   ❌ Partiel {partial_number} introuvable dans la configuration")
        return False

    if blocage_info.get('corrected_weight') is None:
        print(f"   ❌ Impossible de calculer le poids corrigé (lignes 12/13 du fichier LTA)")
        return False

    # DS de l'ED blocage existant = DS du plus grand partiel (saisie dans la config).
    # La DS de l'onglet Préparation est facultative; si elle est saisie, c'est la MÊME:
    # une différence = faute de frappe → on refuse plutôt que de modifier le mauvais ED.
    partial_ds = f"{partial_data.get('ds_serie', '')} {partial_data.get('ds_cle', '')}".strip()
    prep_ds = read_preparation_ds(lta_folder_path)
    if prep_ds and _ds_key(prep_ds) != _ds_key(partial_ds):
        print(f"\n   ❌ DS série différente pour le blocage:")
        print(f"      Onglet Préparation: {prep_ds}")
        print(f"      Plus grand partiel (config partielle): {partial_ds}")
        print(f"      Pour un LTA blocage + partiel c'est la MÊME DS (celle de l'ED blocage existant).")
        print(f"      Corrigez l'une des deux (ou videz la DS de l'onglet Préparation) puis relancez.")
        return False

    blocked_weight = float(blocage_info.get('blocked_weight') or 0)
    partial_weight = float(partial_data['weight'])
    partial_dums = partial_data.get('dums', [])

    resave_hint = ("   ℹ️  Ouvrez 'Configuration Partielle' dans la GUI (blocage coché) et sauvegardez à nouveau\n"
                   "      (le dialogue relit generated_excel et répartit les poids exacts).")

    # Garde-fou EXACT: les DUMs de ce partiel doivent totaliser (poids du vol − poids
    # bloqué) au centième près, sinon l'ED modifié ne correspondrait pas au poids de la DS.
    expected_dums_weight = round(partial_weight - blocked_weight, 2)
    actual_dums_weight = round(sum(float(d['weight']) for d in partial_dums), 2)

    print(f"\n🔒 PARTIEL {partial_number} FUSIONNÉ AVEC LE BLOCAGE (ED existant → MODIFICATION)")
    print(f"   Poids vol: {partial_weight} kg = {blocked_weight} kg bloqués + {expected_dums_weight} kg de DUMs")
    print(f"   DUMs configurés: {actual_dums_weight} kg")

    if abs(actual_dums_weight - expected_dums_weight) > 0.005:
        print(f"   ❌ Les DUMs du partiel ({actual_dums_weight} kg) ne correspondent pas exactement à "
              f"poids vol − poids bloqué ({expected_dums_weight} kg)")
        print(resave_hint)
        return False

    # BC.2 & BC.3: Corriger les fichiers Excel (même étape que le blocage simple)
    if not correct_blocage_weights(lta_folder_path, blocage_info['corrected_weight']):
        print(f"   ❌ Échec correction poids blocage")
        return False

    # Contrôle de cohérence: après correction, chaque DUM de generated_excel doit être
    # entièrement réparti entre les partiels, au centième près (le dialogue applique la
    # même correction que correct_blocage_weights; un écart = config périmée ou
    # divergence des deux calculs → on refuse plutôt que de saisir de faux lots).
    corrected_weights = read_generated_excel_dum_weights(lta_folder_path)
    allocated = {}
    for p in partial_config['partials']:
        for d in p.get('dums', []):
            n = int(d['dum_number'])
            allocated[n] = round(allocated.get(n, 0.0) + float(d['weight']), 2)
    mismatches = [(n, w, allocated.get(n, 0.0)) for n, w in corrected_weights.items()
                  if abs(w - allocated.get(n, 0.0)) > 0.005]
    mismatches += [(n, 0.0, a) for n, a in allocated.items() if n not in corrected_weights]
    if not corrected_weights or mismatches:
        print(f"   ❌ Répartition des DUMs ≠ poids corrigés de generated_excel:")
        for n, w, a in mismatches[:10]:
            print(f"      DUM {n}: generated_excel {w} kg / réparti entre partiels {a} kg")
        print(resave_hint)
        return False
    print(f"   ✓ {len(corrected_weights)} DUMs: répartition = poids corrigés generated_excel (au centième)")

    # La DS de l'ED blocage existant est celle du plus grand partiel (saisie dans la config)
    shipper_data = {
        'shipper_name': 'MARCHANDISES DIVERSES',
        'has_ds_mead': True,
        'serie': partial_data['ds_serie'],
        'cle': partial_data['ds_cle'],
        'loading_location': partial_data.get('loading_location')
    }
    print(f"   DS (ED blocage existant = plus grand partiel): {partial_ds}"
          + (" — identique à l'onglet Préparation" if prep_ds else " — DS onglet Préparation non saisie (facultative)"))

    # Nombre d'articles bloqués (onglet Préparation, ligne 14 du fichier LTA):
    # contenants des articles bloqués pour l'onglet Quantités de l'ED modifié.
    blocked_articles = read_blocked_articles_count(lta_folder_path)
    if blocked_articles:
        print(f"   Articles bloqués (onglet Préparation): {blocked_articles} → {blocked_articles} contenant(s)")
    else:
        print(f"   ⚠️  'Nb Articles Bloqués' non saisi (ligne 14 du fichier LTA) — "
              f"le nombre sera compté dans le tableau des lots de l'ED")

    return modify_etat_depotage_for_blocage(
        driver, lta_folder_path, shipper_data,
        partial_config=partial_config, partial_number=partial_number,
        blocked_articles=blocked_articles
    )


# ======================================================================
# Rejet F5 « Request Rejected » pendant une Phase 1 / Phase 2 :
# retour à l'accueil BADR + nouvelle tentative du LTA en cours
# ======================================================================
# Pendant le traitement d'un LTA (Phase 1 : ED ; Phase 2 : DUMs), un rejet F5 ASM
# « Request Rejected » (page de refus ou réponse AJAX de 244 o) ne doit plus arrêter tout le
# run :
#   hp.f5_recovery_scope() → le rejet lève hp.BadrF5Rejected (au lieu de hp.BadrBlocked) ;
#   _run_with_f5_retry()   → le rattrape, ramène le navigateur à l'accueil BADR
#                            (_recover_home_after_f5_rejection) puis relance le LTA.
# Les checkpoints existants (ED sauvegardé → reprise « Modifier », partiels déjà validés,
# DUMs « done » de generated_excel…) font que la nouvelle tentative reprend où elle en était.
# Au-delà de hp.CFG['f5_retry_max'] tentatives, le rejet redevient un blocage terminal.


def _f5_retry_limit():
    """Nombre de nouvelles tentatives (retour accueil) par LTA après un rejet F5."""
    try:
        return max(0, int(hp.CFG.get("f5_retry_max", 3)))
    except Exception:
        return 3


def _recover_home_after_f5_rejection(driver, label=""):
    """Après un rejet F5 « Request Rejected » (page ou réponse AJAX) : ramène le navigateur à
    l'accueil BADR (session ouverte, menu visible) :
      1) via l'application — bouton « Accueil » ou vue accueil cf0 (jamais de GET direct) ;
      2) à défaut, rechargement complet de la page (exécute le script TSPD du défi) ;
      3) si la session a expiré (page de connexion), reconnexion (une seule par run).
    Retourne True si l'accueil BADR est affiché."""
    print(f"\n   🏠 Rejet F5 — retour à l'accueil BADR{(' (' + label + ')') if label else ''}…", flush=True)
    reset_f5_challenge()
    try:
        _dismiss_badr_alerts(driver)
    except Exception:
        pass
    try:
        driver.switch_to.default_content()
    except Exception:
        pass

    # 1) Via l'application : bouton « Accueil » (id=quitter) ou vue accueil cf0 de l'iframe
    try:
        if badr_return_to_home(driver, label="Accueil (après rejet F5)"):
            state, _url = _badr_page_state(driver)
            if state == 'home':
                return True
    except (hp.BadrF5Rejected, hp.BadrBlocked):
        raise
    except Exception as e:
        print(f"      ⚠️  Retour accueil (application): {e}")

    # 2) Rechargement complet : le script /TSPD/ du défi F5 s'exécute et l'application revient
    try:
        if solve_f5_challenge_by_reload(driver, timeout=45):
            state, _url = _badr_page_state(driver)
            if state == 'home':
                return True
    except (hp.BadrF5Rejected, hp.BadrBlocked):
        raise
    except Exception as e:
        print(f"      ⚠️  Rechargement complet (défi F5): {e}")

    # 2b) Le rechargement a reçu la PAGE de refus F5 « Request Rejected » (cas du 29/12) :
    #      le cookie de session ASM du profil est marqué → même remède qu'à l'ouverture de
    #      session (Phase 1) : effacer les cookies du profil, page de connexion, reconnexion.
    try:
        _rej2, _sid2, _title2 = _f5_rejected_page(driver)
    except Exception:
        _rej2, _sid2, _title2 = (False, '', '')
    if _rej2:
        print(f"      🧱 Rejet F5 « {_title2 or 'Request Rejected'} » reçu AU RECHARGEMENT "
              f"(support ID {_sid2 or '?'}) —")
        print("         effacement des cookies du profil (cookie ASM collant) puis page de connexion…")
        hp.notify_alert("REJET F5 « Request Rejected » AU RECHARGEMENT (retour accueil)",
                        f"support ID {_sid2 or '?'} — {label or 'reprise'}",
                        "cookie ASM marqué → effacement des cookies du profil + reconnexion")
        _cleaned = False
        try:
            with hp.tolerate_f5_rejection():
                _cleaned = _recover_from_sticky_f5_rejection(driver)
        except (hp.BadrF5Rejected, hp.BadrBlocked):
            raise
        except Exception as e:
            print(f"      ⚠️  Nettoyage cookies / page de connexion: {e}")
        if _cleaned:
            try:
                with hp.tolerate_f5_rejection():
                    if navigate_and_login(driver):
                        state, _url = _badr_page_state(driver)
                        if state == 'home':
                            print("      ✓ Accueil BADR retrouvé après nettoyage des cookies (rejet F5)")
                            return True
            except (hp.BadrF5Rejected, hp.BadrBlocked):
                raise
            except Exception as e:
                print(f"      ⚠️  Reconnexion après nettoyage: {e}")

    # 3) Session expirée (page de connexion après le rechargement) → reconnexion
    try:
        state, _url = _badr_page_state(driver)
    except Exception:
        state = 'unknown'
    if state == 'login':
        print("      🔐 Page de connexion après le rejet F5 — reconnexion…")
        ensure_badr_session(driver)
        state, _url = _badr_page_state(driver)
        if state == 'home':
            return True

    print("      ⚠️  Accueil BADR non rétabli après le rejet F5")
    return False


def _run_with_f5_retry(driver, fn, *args, label="", max_retries=None):
    """Exécute fn(driver, *args) (traitement d'UN LTA : ED en Phase 1, DUMs en Phase 2).

    Si BADR renvoie un rejet F5 « Request Rejected » (page de refus ou réponse AJAX) :
    retour à l'accueil BADR (_recover_home_after_f5_rejection) puis nouvelle tentative de fn —
    au plus hp.CFG['f5_retry_max'] fois (pause backoff entre les tentatives). Au-delà, le rejet
    redevient un blocage terminal (arrêt du run), exactement comme avant."""
    if max_retries is None:
        max_retries = _f5_retry_limit()
    attempt = 0
    reason = ""
    need_recovery = False
    while True:
        if need_recovery:
            # Le rejet F5 a interrompu la phase : retour à l'accueil BADR, puis nouvelle tentative.
            # Si l'accueil n'est pas confirmé, on retente le retour à l'accueil (même budget).
            attempt += 1
            print("\n" + "!" * 70)
            print(f"🔄 REJET F5 « Request Rejected »{(' — ' + label) if label else ''} — "
                  f"retour à l'accueil et nouvelle tentative ({attempt}/{max_retries})")
            print(f"   Signe : {reason[:300]}")
            print("!" * 70, flush=True)
            if attempt > max_retries:
                print("   ❌ Rejet F5 toujours présent après toutes les tentatives — arrêt du run.",
                      flush=True)
                hp.report_block(reason)   # blocage terminal, comme avant
            hp.notify_alert("REJET F5 — retour accueil + nouvelle tentative",
                            f"{label or 'run'} — tentative {attempt}/{max_retries} — {str(reason)[:160]}")
            try:
                with hp.f5_recovery_scope():
                    recovered = _recover_home_after_f5_rejection(driver, label=label)
            except hp.BadrF5Rejected as exc2:
                reason = str(exc2)
                recovered = False
                print(f"   ⚠️  Rejet F5 pendant le retour à l'accueil: {reason[:200]}")
            if hp.f5_rejection_pending():
                hp.clear_f5_rejection()
            hp.backoff_pause(attempt, f"reprise après rejet F5{(' — ' + label) if label else ''}")
            if not recovered:
                print("   ⚠️  Accueil BADR non confirmé — nouveau retour à l'accueil…", flush=True)
                continue   # need_recovery reste vrai : on retente le retour à l'accueil
            need_recovery = False
            print("   ▶️  Accueil BADR rétabli — nouvelle tentative du LTA…", flush=True)
        try:
            with hp.f5_recovery_scope():
                result = fn(driver, *args)
            if hp.f5_rejection_pending():
                # Rejet F5 avalé par un 'except' du code de la phase (rare) : traité ici.
                raise hp.BadrF5Rejected(hp.f5_rejection_pending())
            return result
        except hp.BadrF5Rejected as exc:
            reason = str(exc)
            hp.clear_f5_rejection()   # acquitte le rejet : le retour à l'accueil peut agir
            need_recovery = True


def process_lta_folder_ed_only(driver, lta_folder_path, lta_name):
    """Phase 1 — ED d'un LTA. Un rejet F5 « Request Rejected » en cours de route est récupéré
    par retour à l'accueil BADR + nouvelle tentative (voir _run_with_f5_retry)."""
    return _run_with_f5_retry(driver, _process_lta_folder_ed_only_impl, lta_folder_path, lta_name,
                              label=f"Phase 1 — {lta_name}")


def _process_lta_folder_ed_only_impl(driver, lta_folder_path, lta_name):
    """Process LTA folder - ED creation only (Phase 1)
    
    Inclut la gestion des LTAs "blocage":
    - Détecte si le LTA est un "blocage" (ligne 5 du fichier txt)
    - Applique les corrections de poids si blocage détecté
    - Saute la création ED pour les blocages (sera modifié plus tard)
    
    Returns:
        bool: True if ED created successfully or blocage corrected, False otherwise
    """
    try:
        print("\n" + "="*70)
        print(f"📁 TRAITEMENT ED: {lta_name}")
        print("="*70)
        
        # ========== ÉTAPE BC.1: Vérifier si c'est un LTA blocage ==========
        blocage_info = detect_blocage_from_lta_file(lta_folder_path)

        # La config partielle est lue AVANT de choisir le workflow: un LTA peut être
        # blocage ET partiel (le plus grand partiel est fusionné avec le blocage).
        parent_dir = os.path.dirname(lta_folder_path) or "."
        partial_config = get_lta_partial_info(parent_dir, lta_name)
        if partial_config:
            # Blocage enregistré dans la config partielle (même si la ligne 5 du fichier
            # LTA n'est pas marquée) → le plus grand partiel MODIFIE l'ED blocage existant.
            blocage_info = resolve_blocage_for_partial(blocage_info, partial_config)

        if blocage_info['is_blocage'] and not partial_config:
            print(f"\n⚠️  LTA BLOCAGE DÉTECTÉ - Workflow spécial (PHASE 2)")
            
            # Vérifier que le poids corrigé est disponible
            if blocage_info['corrected_weight'] is None:
                print(f"   ❌ Impossible de calculer le poids corrigé")
                print(f"   ⏭️  Passage au LTA suivant")
                return False
            
            # BC.2 & BC.3: Corriger les fichiers Excel
            if not correct_blocage_weights(lta_folder_path, blocage_info['corrected_weight']):
                print(f"\n❌ Échec correction poids blocage")
                return False
            
            print(f"\n✅ Fichiers Excel corrigés pour blocage")
            
            # BC.4: Lire les données shipper pour la modification ED
            parent_dir = os.path.dirname(lta_folder_path)
            safe_name = lta_name.replace(' ', '_')
            txt_file_path = os.path.join(parent_dir, f"{safe_name}_shipper_name.txt")
            
            if not os.path.exists(txt_file_path):
                print(f"   ❌ Fichier shipper introuvable: {safe_name}_shipper_name.txt")
                return False
            
            shipper_data = read_shipper_from_txt(txt_file_path)
            if not shipper_data:
                print(f"   ❌ Impossible de lire les données shipper")
                return False
            
            # BC.5: Modifier l'ED existant
            print(f"\n🔄 Modification de l'Etat de Dépotage existant...")
            if modify_etat_depotage_for_blocage(driver, lta_folder_path, shipper_data):
                print(f"\n✅ LTA Blocage traité avec succès (ED modifié)")
                return True
            else:
                print(f"\n❌ Échec modification ED blocage")
                return False
        
        # ========== Traitement NORMAL (pas de blocage) ou BLOCAGE + PARTIEL ==========

        # ========== ÉTAPE PARTIAL: Vérifier si LTA partiel D'ABORD ==========
        print("\n🔍 Vérification configuration partielle...")

        # Blocage + partiel: le plus grand partiel est fusionné avec le blocage
        # (ED existant MODIFIÉ); les autres partiels suivent le traitement partiel normal.
        blocage_partial_number = None
        if blocage_info['is_blocage'] and partial_config:
            blocage_partial_number = get_blocage_partial_number(partial_config)
            print(f"\n⚠️  LTA BLOCAGE + PARTIEL DÉTECTÉ")
            print(f"   Poids bloqué: {blocage_info.get('blocked_weight')} kg")
            print(f"   Partiel fusionné avec le blocage (plus grand vol): {blocage_partial_number} → modification de l'ED existant")
            _bp = find_partial_by_number(partial_config, blocage_partial_number) or {}
            print(f"   DS du blocage = DS du partiel {blocage_partial_number}: {_bp.get('ds_serie', '?')} {_bp.get('ds_cle', '')}")
            print(f"   Autres partiels: création d'ED ou DS MEAD (cas d'exception) comme un LTA partiel normal")

        if partial_config:
            print(f"\n📦 LTA PARTIEL DÉTECTÉ - {len(partial_config['partials'])} vol(s)")
            print(f"   Référence LTA: {partial_config['lta_reference']}")
            print(f"   Poids total: {partial_config['lta_total_weight']} kg")
            print(f"   Positions totales: {partial_config['lta_total_positions']}")
            print(f"   ℹ️  Fichier shipper non requis (données DS dans partial config)")
            
            # Display split DUMs if any
            if partial_config.get('split_dums'):
                print(f"\n   ⚠️  DUMs splits détectés: {list(partial_config['split_dums'].keys())}")
            
            # Check if exception case
            partial_type = partial_config.get('partial_type', 'normal')
            partials_count = len(partial_config.get('partials', []))
            # Support both new (list) and legacy (single) smallest-partial config format
            smallest_partial_nums_cfg = partial_config.get('smallest_partial_numbers')
            if not smallest_partial_nums_cfg:
                legacy_snum = partial_config.get('smallest_partial_number')
                smallest_partial_nums_cfg = [legacy_snum] if legacy_snum is not None else []
            
            if partial_type == 'exception':
                print(f"\n⚠️  CAS D'EXCEPTION DÉTECTÉ")
                print(f"   Partiels exception (DS MEAD, pas d'ED): {smallest_partial_nums_cfg}")
                print(f"   Références aéroport: {partial_config.get('smallest_partial_airport_references', partial_config.get('smallest_partial_airport_reference'))}")
                print(f"   ℹ️  Seuls les grands partiels recevront un état de dépotage")
            
            # Le partiel fusionné avec le blocage ne peut pas être un partiel d'exception
            # (dédouané à l'aéroport): ce serait une configuration incohérente.
            if (blocage_partial_number is not None and partial_type == 'exception'
                    and blocage_partial_number in smallest_partial_nums_cfg):
                print(f"\n❌ Configuration incohérente: le partiel {blocage_partial_number} (fusionné avec le blocage)")
                print(f"   est aussi un partiel d'exception (DS MEAD). Vérifiez la configuration partielle.")
                return False

            # Process each partial
            all_success = True
            partial_ed_started = False  # pause entre éléments avant chaque partiel sauf le 1er
            for partial in partial_config['partials']:
                partial_num = partial['partial_number']
                
                # Skip all exception (airport-cleared) partials in exception case
                if partial_type == 'exception' and partial_num in smallest_partial_nums_cfg:
                    print(f"\n{'='*70}")
                    print(f"⏭️  PARTIEL {partial_num} IGNORÉ (cas d'exception — dédouané à l'aéroport)")
                    print(f"{'='*70}")
                    print(f"   Poids: {partial['weight']} kg")
                    pos_map = partial_config.get('smallest_partial_positions_map', {})
                    pos_val = pos_map.get(str(partial_num), partial_config.get('smallest_partial_positions', '?'))
                    print(f"   Positions: {pos_val}")
                    ref_map = partial_config.get('smallest_partial_airport_references', {})
                    ref_val = ref_map.get(str(partial_num), partial_config.get('smallest_partial_airport_reference', '?'))
                    print(f"   Référence aéroport: {ref_val}")
                    print(f"   DS: {partial['ds_serie']} {partial['ds_cle']}")
                    print(f"   ℹ️  Déjà dédouané à l'aéroport - Pas d'état de dépotage requis")
                    continue

                # CHECKPOINT: si l'ED de ce partiel a déjà été créé ET validé lors d'une
                # exécution précédente (série DS déjà enregistrée dans le partial config),
                # on ne le refait PAS. Permet de reprendre après un crash en ne créant
                # que les partiels manquants.
                already_validated = partial.get('ds_validated') or partial.get('signed_series')
                if already_validated:
                    print(f"\n{'='*70}")
                    print(f"⏭️  PARTIEL {partial_num} DÉJÀ TRAITÉ (checkpoint)")
                    print(f"{'='*70}")
                    print(f"   ✓ Série DS déjà validée: {already_validated}")
                    print(f"   ℹ️  ED déjà créé lors d'une exécution précédente — non recréé")
                    continue

                if partial_ed_started:
                    hp.between_items_pause(f"partiel {partial_num}")
                    ensure_badr_session(driver)
                partial_ed_started = True

                print(f"\n{'='*70}")
                print(f"📦 TRAITEMENT PARTIEL {partial_num}/{len(partial_config['partials'])}")
                print(f"{'='*70}")
                print(f"   Poids: {partial['weight']} kg")
                print(f"   Positions: {partial['positions']}")
                print(f"   DS: {partial['ds_serie']} {partial['ds_cle']}")
                print(f"   DUMs: {[d['dum_number'] for d in partial['dums']]}")
                
                # For exception case, adjust DUM 1 to exclude smallest partials
                if partial_type == 'exception':
                    print(f"   ⚠️  Cas d'exception: DUM 1 ajusté (partiels {smallest_partial_nums_cfg} déduits)")

                # Un partiel en échec est RETENTÉ tout de suite (on ne passe pas au partiel
                # suivant tant qu'il n'est pas fait), au plus MAX_PARTIAL_ED_ATTEMPTS fois —
                # sauf si la tentative a déjà cliqué SAUVEGARDER: un ED est alors enregistré
                # dans BADR et une nouvelle tentative créerait un doublon.
                is_blocage_partial = (partial_num == blocage_partial_number)
                partial_ok = False
                for attempt in range(1, MAX_PARTIAL_ED_ATTEMPTS + 1):
                    if attempt > 1:
                        print(f"\n{'='*70}")
                        print(f"🔁 NOUVELLE TENTATIVE PARTIEL {partial_num} ({attempt}/{MAX_PARTIAL_ED_ATTEMPTS})")
                        print(f"{'='*70}")
                        hp.backoff_pause(attempt - 1, f"partiel {partial_num}")
                        recover_browser_to_home(driver)
                        # Checkpoint relu sur disque: si l'ED a quand même été validé, ne pas le refaire
                        fresh_partial = find_partial_by_number(get_lta_partial_info(parent_dir, lta_name) or {}, partial_num)
                        if fresh_partial and (fresh_partial.get('ds_validated') or fresh_partial.get('signed_series')):
                            print(f"   ✓ ED du partiel {partial_num} déjà validé (checkpoint) — pas de nouvelle tentative")
                            partial_ok = True
                            break

                    ED_SAVE_CLICKED['value'] = False
                    reset_f5_challenge()
                    # ED déjà SAUVEGARDÉ (checkpoint) mais pas validé → REPRISE, jamais un 2e ED
                    _pending = None if is_blocage_partial else pending_ed_checkpoint(
                        lta_folder_path, f"ED partiel {partial_num}")
                    if is_blocage_partial:
                        # Partiel fusionné avec le blocage: l'ED existe déjà → MODIFICATION
                        partial_ok = process_blocage_partial_ed(driver, lta_folder_path, partial_config, partial_num, blocage_info)
                    elif _pending:
                        partial_ok = resume_with_challenge_retries(
                            driver, lta_folder_path, f"ED partiel {partial_num}",
                            on_validated=lambda ref, n=partial_num: save_ds_validated_to_partial_config(
                                parent_dir, lta_name, n, ref))
                    else:
                        # Create ED for this partial
                        partial_ok = create_etat_depotage_partial(driver, lta_folder_path, partial_config, partial_num)
                    if partial_ok:
                        break

                    print(f"\n❌ Échec {'modification ED blocage' if is_blocage_partial else 'création ED'} "
                          f"partiel {partial_num} (tentative {attempt}/{MAX_PARTIAL_ED_ATTEMPTS})")
                    if not is_blocage_partial and pending_ed_checkpoint(lta_folder_path, f"ED partiel {partial_num}"):
                        # ED déjà sauvegardé (checkpoint): accueil (rechargement) puis REPRISE de CET ED
                        # par Modifier une Déclaration — jamais de 2e ED, et pas de passage au suivant.
                        partial_ok = bool(resume_saved_ed_after_failure(
                            driver, lta_folder_path, f"ED partiel {partial_num}",
                            on_validated=lambda ref, n=partial_num: save_ds_validated_to_partial_config(
                                parent_dir, lta_name, n, ref)))
                        break
                    if ED_SAVE_CLICKED['value']:
                        print(f"   ⚠️  L'ED a été SAUVEGARDÉ dans BADR mais pas validé — pas de nouvelle tentative "
                              f"automatique (risque de doublon).")
                        print(f"   👉 Vérifiez / validez cet ED (DS {partial['ds_serie']} {partial['ds_cle']}) dans BADR.")
                        break

                if not partial_ok:
                    if ED_SAVE_CLICKED['value']:
                        print(f"\n❌ Partiel {partial_num} NON TERMINÉ (ED sauvegardé, non validé) — passage au partiel suivant."
                              f"\n   ℹ️  Une relance de la Phase 1 reprendra cet ED au checkpoint "
                              f"({os.path.basename(ed_checkpoint_file(lta_folder_path))}), sans en créer un 2e.")
                    else:
                        print(f"\n❌ Partiel {partial_num} NON TRAITÉ — passage au partiel suivant "
                              f"(relancez la Phase 1: les partiels déjà faits seront ignorés)")
                    all_success = False
                    recover_browser_to_home(driver)
                    continue

                if is_blocage_partial:
                    print(f"\n✅ ED Blocage modifié avec succès (partiel {partial_num})!")
                else:
                    print(f"\n✅ ED Partiel {partial_num} créé avec succès!")
                
                # Return to home after each partial
                print(f"\n🏠 Retour à l'accueil...")
                try:
                    badr_return_to_home(driver, label="Retour à l'accueil")
                except hp.BadrBlocked:
                    raise
                except Exception as e:
                    print(f"      ❌ Erreur retour accueil: {e}")
                    traceback.print_exc()
            
            if all_success:
                print(f"\n{'='*70}")
                print(f"✅ TOUS LES PARTIELS TRAITÉS AVEC SUCCÈS ({len(partial_config['partials'])} EDs créés)")
                print(f"{'='*70}")
                return True
            else:
                print(f"\n{'='*70}")
                print(f"⚠️  TRAITEMENT PARTIEL TERMINÉ AVEC ERREURS")
                print(f"{'='*70}")
                return False
        
        # ========== Standard LTA processing (no partial) ==========
        print(f"\n✅ LTA Standard (non partiel) - Lecture fichier shipper...")
        
        # Read shipper data (only for non-partial LTAs)
        parent_dir = os.path.dirname(lta_folder_path)
        safe_name = lta_name.replace(' ', '_')
        txt_file_path = os.path.join(parent_dir, f"{safe_name}_shipper_name.txt")
        
        if not os.path.exists(txt_file_path):
            print(f"❌ Fichier shipper introuvable: {safe_name}_shipper_name.txt")
            return False
        
        shipper_data = read_shipper_from_txt(txt_file_path)
        if not shipper_data:
            print(f"❌ Impossible de lire les données depuis {txt_file_path}")
            return False

        # CHECKPOINT: si la ligne 4 du fichier shipper contient déjà une référence DS
        # validée (écrite par create_etat_depotage après un ED réussi lors d'une
        # exécution précédente — exactement ce que la colonne "DS Validé" de la GUI
        # affiche en vert), on NE RECRÉE PAS l'ED. Permet de relancer Phase 1 sur
        # "Tous les LTAs" sans redoublonner le travail déjà fait/validé sur BADR.
        try:
            with open(txt_file_path, 'r', encoding='utf-8') as f:
                _shipper_lines = [l.rstrip('\n') for l in f.readlines()]
            already_validated_ds = _shipper_lines[3].strip() if len(_shipper_lines) > 3 else None
        except Exception:
            already_validated_ds = None

        if already_validated_ds:
            print(f"\n⏭️  LTA DÉJÀ TRAITÉ (checkpoint)")
            print(f"   ✓ DS déjà validé: {already_validated_ds}")
            print(f"   ℹ️  ED déjà créé lors d'une exécution précédente — non recréé")
            return False

        # ED déjà SAUVEGARDÉ (checkpoint) mais pas validé → REPRISE, jamais un 2e ED
        _pending = pending_ed_checkpoint(lta_folder_path, "ED standard")
        if _pending:
            if not resume_with_challenge_retries(
                    driver, lta_folder_path, "ED standard",
                    on_validated=lambda ref: write_shipper_ds_line4(lta_folder_path, ref)):
                print("❌ Reprise de l'ED sauvegardé non terminée — voir le message ci-dessus")
                return False
            print("\n✅ Etat de Dépotage repris et validé!")
            try:
                badr_return_to_home(driver, label="Retour à l'accueil")
            except hp.BadrBlocked:
                raise
            except Exception as e:
                print(f"      ❌ Erreur retour accueil: {e}")
            return True

        print(f"✓ Expéditeur: {shipper_data['shipper_name']}")

        # Check if has DS MEAD reference
        if not shipper_data['has_ds_mead']:
            print("\n⏭️  LTA sans référence DS MEAD (ligne 2 absente)")
            print("   → Pas d'Etat de Dépotage requis pour ce LTA")
            return False
        
        print(f"   - Série: {shipper_data['serie']}")
        print(f"   - Clé: {shipper_data['cle']}")
        print(f"   - Lieu: {shipper_data['loading_location']}")
        print("\n🔄 Création de l'Etat de Dépotage...")
        
        # Create ED - with outer restart retry in case a lot fails mid-way (not for E2800124 / business errors)
        MAX_ED_RESTARTS = 2
        ed_success = False
        ed_result = None
        for ed_attempt in range(MAX_ED_RESTARTS):
            if ed_attempt > 0:
                print(f"\n🔄 RESTART COMPLET ED - Tentative {ed_attempt + 1}/{MAX_ED_RESTARTS}")
                print("   ℹ️  Un lot a échoué - ré-création de l'ED entier depuis l'accueil...")
                try:
                    driver.switch_to.default_content()
                except:
                    pass
                return_to_home_after_error(driver)
                hp.backoff_pause(ed_attempt, "ED")
            ED_SAVE_CLICKED['value'] = False
            reset_f5_challenge()
            ed_result = create_etat_depotage(driver, lta_folder_path, shipper_data)
            if ed_result is True:
                ed_success = True
                break
            if ed_result is ED_CREATE_BUSINESS_ERROR:
                print("   ⚠️  Échec validation ED déjà sauvegardé (ex. poids E2800124, ligne de lot) — pas de nouvel ED.")
                print("      Correction manuelle requise. Passage au LTA suivant.")
                break
            print(f"   ❌ ED tentative {ed_attempt + 1}/{MAX_ED_RESTARTS} échouée")
            if pending_ed_checkpoint(lta_folder_path, "ED standard"):
                # ED déjà sauvegardé (checkpoint): accueil (rechargement, défi F5 compris) puis
                # REPRISE de CET ED par Modifier une Déclaration — jamais de 2e ED.
                if resume_saved_ed_after_failure(
                        driver, lta_folder_path, "ED standard",
                        on_validated=lambda ref: write_shipper_ds_line4(lta_folder_path, ref)):
                    ed_result = True
                    ed_success = True
                break
            if f5_challenge_seen():
                # Défi JS F5 ASM avant tout checkpoint: rechargement puis nouvelle création.
                print(f"   🧩 Défi JavaScript F5 ASM détecté (support ID {f5_challenge_support_id() or '?'}) — "
                      f"rechargement complet pour le résoudre...")
                if not solve_f5_challenge_by_reload(driver):
                    print("   ❌ Défi F5 non résolu par le rechargement — arrêt (pas de nouvelle tentative)")
                    break
                print("   ℹ️  Aucun checkpoint ED écrit avant le défi — nouvelle tentative de création")
                continue
            if ED_SAVE_CLICKED['value']:
                # Un checkpoint (ou la sauvegarde finale) a déjà enregistré l'ED dans BADR:
                # le recréer ferait un 2e ED en double → reprise MANUELLE depuis le checkpoint.
                print("   ⚠️  L'ED est déjà SAUVEGARDÉ dans BADR — pas de re-création automatique (doublon).")
                print(f"   👉 Terminez-le à la main: {os.path.basename(ed_checkpoint_file(lta_folder_path))}")
                break
        
        if not ed_success:
            if ed_result is ED_CREATE_BUSINESS_ERROR:
                print("❌ Etat de Dépotage — validation échouée (voir fichier -----------error-* du LTA ou log).")
            else:
                print("❌ Échec création Etat de Dépotage après tous les restarts")
            return False
        
        print("\n✅ Etat de Dépotage créé avec succès!")
        
        # Return to home
        print("\n🏠 Retour à l'accueil...")
        try:
            badr_return_to_home(driver, label="Retour à l'accueil")
        except hp.BadrBlocked:
            raise
        except Exception as e:
            print(f"      ❌ Erreur retour accueil: {e}")
            traceback.print_exc()
        
        return True
        
    except Exception as e:
        print(f"\n❌ Erreur traitement ED: {e}")
        traceback.print_exc()
        return False

def process_lta_folder_dum_only(driver, lta_folder_path, lta_name):
    """Phase 2 — DUMs d'un LTA. Un rejet F5 « Request Rejected » en cours de route est récupéré
    par retour à l'accueil BADR + nouvelle tentative (voir _run_with_f5_retry)."""
    return _run_with_f5_retry(driver, _process_lta_folder_dum_only_impl, lta_folder_path, lta_name,
                              label=f"Phase 2 — {lta_name}")


def _process_lta_folder_dum_only_impl(driver, lta_folder_path, lta_name):
    """Process LTA folder - DUM declarations only (Phase 2)
    
    RESILIENT VERSION: Each DUM wrapped in try-catch with automatic error recovery.
    Single DUM failure does NOT stop the entire batch.
    
    Returns:
        int: Number of DUMs successfully processed
    """
    try:
        print("\n" + "="*70)
        print(f"📁 TRAITEMENT DUMs: {lta_name}")
        print("="*70)
        
        # Read LTA data from [X]er LTA.txt file (created in Phase 1)
        parent_dir = os.path.dirname(lta_folder_path)
        lta_file_path = os.path.join(parent_dir, f"{lta_name}.txt")
        
        if not os.path.exists(lta_file_path):
            print(f"❌ Fichier LTA introuvable: {lta_name}.txt")
            print(f"   ℹ️  Le fichier LTA doit être créé par Phase 1 ou manuellement")
            return 0
        
        # Parse LTA file to get shipper name and DS MEAD data (if signed)
        lta_data = parse_lta_file(lta_file_path)
        if not lta_data:
            print(f"❌ Impossible de parser le fichier LTA")
            return 0
        
        # Extract shipper data from parsed LTA file
        shipper_data = {
            'shipper_name': lta_data['shipper_name'],
            'lta_reference': lta_data['lta_reference'],
            'lta_reference_clean': lta_data['lta_reference'].split('/')[0] if '/' in lta_data['lta_reference'] else lta_data['lta_reference'],
            'has_ds_mead': lta_data['signed'],
            'serie': lta_data['serie'],
            'cle': lta_data['cle'],
            'loading_location': None  # Not stored in LTA file, will skip if needed
        }
        
        print(f"✓ Expéditeur: {shipper_data['shipper_name']}")
        
        # Find and read summary_file Excel
        summary_files = glob.glob(os.path.join(lta_folder_path, "summary_file*.xlsx"))
        if not summary_files:
            print(f"❌ Aucun summary_file trouvé")
            return 0
        
        summary_file_path = summary_files[0]
        print(f"✓ Fichier summary: {os.path.basename(summary_file_path)}")
        
        # Read DUM data
        dum_list = read_dum_data_from_summary(summary_file_path)
        if not dum_list:
            print(f"❌ Aucune donnée DUM trouvée")
            return 0
        
        print(f"\n📊 {len(dum_list)} DUMs à traiter:")
        for i, dum in enumerate(dum_list, 1):
            print(f"   {i}. {dum.get('sheet_name')} - Valeur: {dum.get('total_value')} - Poids: {dum.get('total_gross_weight')}")
        
        # ====================================================================
        # RESILIENT DUM PROCESSING: Each DUM wrapped in try-catch
        # Skip logic: DUMs already written in generated_excel are skipped.
        # LTA-level retry: up to MAX_LTA_PASSES passes for Selenium errors.
        # Business errors (error_biz) are never retried at LTA level.
        # ====================================================================
        MAX_LTA_PASSES = 3

        successful_count = 0
        failed_count = 0

        for lta_pass in range(MAX_LTA_PASSES):
            if lta_pass > 0:
                print(f"\n{'='*70}")
                print(f"🔄 REPRISE PASSE {lta_pass + 1}/{MAX_LTA_PASSES} — DUMs Selenium en échec: {lta_name}")
                print(f"{'='*70}")
                hp.backoff_pause(lta_pass, f"passe {lta_pass + 1}")

            # Resolve generated_excel path fresh each pass (may have been created in a prior pass)
            _gen_excel_files = glob.glob(os.path.join(lta_folder_path, "generated_excel*.xlsx"))
            generated_excel_path_skip = _gen_excel_files[0] if _gen_excel_files else None

            if generated_excel_path_skip:
                print(f"\n   📋 Reprise intelligente activée: {os.path.basename(generated_excel_path_skip)}")
                # Pre-scan to show which DUMs will be skipped
                skipped_done = []
                skipped_biz = []
                for _i in range(1, len(dum_list) + 1):
                    _s = _read_dum_excel_status(generated_excel_path_skip, _i)
                    if _s == "done":
                        skipped_done.append(_i)
                    elif _s == "error_biz":
                        skipped_biz.append(_i)
                if skipped_done:
                    print(f"   ⏭️  DUMs déjà traités (ignorés): {skipped_done}")
                if skipped_biz:
                    print(f"   🚫 DUMs erreur métier (non-retryables): {skipped_biz}")
                to_process = [_i for _i in range(1, len(dum_list) + 1)
                              if _i not in skipped_done and _i not in skipped_biz]
                print(f"   🔄 DUMs à traiter: {to_process if to_process else '(aucun)'}")
            else:
                print(f"\n   ℹ️  Aucun generated_excel trouvé — tous les DUMs seront traités")

            # Recount from scratch each pass (skip-logic updates these)
            successful_count = 0
            failed_count = 0
            pass_retryable_count = 0  # Selenium failures still retryable after this pass

            for i, dum_data in enumerate(dum_list, 1):
                # ------------------------------------------------
                # SKIP LOGIC: read generated_excel cell for DUM i
                # ------------------------------------------------
                if generated_excel_path_skip and os.path.exists(generated_excel_path_skip):
                    dum_status = _read_dum_excel_status(generated_excel_path_skip, i)
                    if dum_status == "done":
                        successful_count += 1
                        continue  # silently — already pre-announced in the pre-scan above
                    if dum_status == "error_biz":
                        failed_count += 1
                        continue  # silently — already pre-announced
                    # "error" or None → process / retry this DUM

                hp.between_items_pause(f"DUM {i}")
                ensure_badr_session(driver)

                print(f"\n{'='*70}")
                print(f"{'🔄 RETRY ' if lta_pass > 0 else ''}DUM {i}/{len(dum_list)}: {dum_data.get('sheet_name')}")
                print(f"{'='*70}")

                dum_success = False
                error_step = "Initialisation"
                max_dum_retries = 2  # Maximum retries for a DUM in case of Selenium errors
                dum_retry_count = 0

                while dum_retry_count <= max_dum_retries and not dum_success:
                    try:
                        # STEP 1: Create declaration
                        error_step = "Création déclaration (create_declaration)"
                        if not create_declaration(driver):
                            raise Exception("create_declaration returned False")

                        # STEP 2-9: Fill declaration form (all steps inside)
                        error_step = "Remplissage formulaire (fill_declaration_form)"
                        if fill_declaration_form(driver, shipper_data['shipper_name'], dum_data, lta_folder_path, shipper_data['lta_reference_clean']):
                            successful_count += 1
                            dum_success = True
                            print(f"\n✅ DUM {i} traité avec succès")
                            break  # Success, exit retry loop
                        else:
                            raise Exception("fill_declaration_form returned False")

                    except Exception as e:
                        # Check if this is a Selenium error (should retry) or logical error (skip)
                        is_selenium = is_selenium_error(e)

                        if is_selenium and dum_retry_count < max_dum_retries:
                            # Selenium error: retry the DUM (inner retry)
                            dum_retry_count += 1
                            print(f"\n⚠️  ERREUR SELENIUM DUM {i} (tentative {dum_retry_count}/{max_dum_retries + 1}): {dum_data.get('sheet_name')}")
                            print(f"   📍 Étape échouée: {error_step}")
                            print(f"   🔴 Erreur: {type(e).__name__}: {str(e)[:100]}")
                            print(f"   🔄 Retry du DUM après retour à l'accueil...")

                            # Return to home before retry
                            return_to_home_after_error(driver)

                            # Session expirée pendant l'erreur ? (reconnexion unique par run)
                            try:
                                ensure_badr_session(driver)
                            except (hp.BadrBlocked, SystemExit):
                                raise

                            # Attente exponentielle avant de retenter (30 s, 2 min, 5 min)
                            hp.backoff_pause(dum_retry_count, f"DUM {i}")
                            continue  # Retry the DUM

                        else:
                            # Logical error or max inner retries reached: skip to next DUM
                            failed_count += 1

                            if is_selenium:
                                print(f"\n❌ ÉCHEC DUM {i} après {max_dum_retries + 1} tentatives: {dum_data.get('sheet_name')}")
                                print(f"   📍 Étape échouée: {error_step}")
                                print(f"   🔴 Erreur Selenium (toutes tentatives échouées): {type(e).__name__}: {str(e)[:100]}")
                                pass_retryable_count += 1  # eligible for next LTA pass
                            else:
                                print(f"\n❌ ÉCHEC DUM {i}: {dum_data.get('sheet_name')}")
                                print(f"   📍 Étape échouée: {error_step}")
                                print(f"   🔴 Erreur logique (non-retryable): {type(e).__name__}: {str(e)[:100]}")

                            # 1. Save detailed error log
                            save_dum_error_log(
                                lta_folder_path=lta_folder_path,
                                lta_name=lta_name,
                                dum_number=i,
                                sheet_name=dum_data.get('sheet_name', f'DUM {i}'),
                                error_exception=e,
                                error_step=error_step,
                                dum_data=dum_data
                            )

                            # 2. Return to home (cleanup state)
                            return_to_home_after_error(driver)

                            # 3. Mark DUM as error in Excel
                            #    Selenium (exhausted) → "error"  (retryable on next LTA pass)
                            #    Business logic       → "error_biz" (no further retry)
                            mark_dum_as_error_in_excel(lta_folder_path, i, is_business_error=not is_selenium)

                            print(f"   ⏭️  Passage au DUM suivant...")

                            # Continue to next DUM (DON'T stop entire process)
                            break  # Exit retry loop and continue to next DUM

            # ----------------------------------------------------------------
            # After this pass: decide whether another pass is needed
            # ----------------------------------------------------------------
            if pass_retryable_count == 0:
                break  # No Selenium failures remain — done

            if lta_pass < MAX_LTA_PASSES - 1:
                print(f"\n   ⚠️  {pass_retryable_count} DUM(s) Selenium en échec — passe {lta_pass + 2}/{MAX_LTA_PASSES} après une pause...")
        
        # ====================================================================
        # LTA SUMMARY
        # ====================================================================
        print(f"\n" + "="*70)
        print(f"📊 RÉSUMÉ: {lta_name}")
        print(f"="*70)
        print(f"✅ DUMs réussis: {successful_count}/{len(dum_list)} ({successful_count/len(dum_list)*100:.1f}%)")
        if failed_count > 0:
            print(f"❌ DUMs échoués: {failed_count}/{len(dum_list)} ({failed_count/len(dum_list)*100:.1f}%)")
            print(f"⚠️  {failed_count} DUM(s) nécessitent traitement manuel")
        print(f"="*70)
        
        if successful_count > 0:
            add_lta_separator()
            
            # Envoyer l'email avec le fichier Excel mis à jour après tous les DUMs
            try:
                from gui.utils.email_sender import send_excel_after_lta_completion
                # Trouver le fichier generated_excel mis à jour
                generated_excel_files = glob.glob(os.path.join(lta_folder_path, "generated_excel*.xlsx"))
                if generated_excel_files:
                    # Utiliser le premier fichier trouvé (normalement il n'y en a qu'un)
                    excel_file = generated_excel_files[0]
                    send_excel_after_lta_completion(excel_file, lta_name, lta_folder_path=os.path.dirname(lta_folder_path))
                    print(f"   📧 Email envoyé avec le fichier Excel du LTA '{lta_name}'")
            except Exception as email_error:
                # Ne pas bloquer le processus si l'email échoue
                print(f"   ⚠️  Erreur envoi email (non bloquant): {email_error}")
        
        return successful_count
        
    except Exception as e:
        print(f"\n❌ Erreur traitement DUMs (niveau LTA): {e}")
        traceback.print_exc()
        return 0

# ========================================
# POINT D'ENTRÉE DU SCRIPT
# ========================================
if __name__ == "__main__":
    # Change to script directory (fix for double-click execution)
    script_dir = os.path.dirname(os.path.abspath(__file__))
    os.chdir(script_dir)
    
    # Auto-update from repository FIRST (before validity check)
    # This ensures we get updated LTA_sys_ts and LTA_validity from GitHub
    try:
        _script_dir = os.path.dirname(os.path.abspath(__file__))
        
        # CREATE_NO_WINDOW prevents terminal windows from appearing on Windows
        creation_flags = subprocess.CREATE_NO_WINDOW if os.name == 'nt' else 0
        
        # Check if git is available and if we're in a git repository
        _git_check = subprocess.run(
            ["git", "--version"],
            capture_output=True,
            text=True,
            timeout=5,
            creationflags=creation_flags
        )
        
        _git_status_check = subprocess.run(
            ["git", "rev-parse", "--git-dir"],
            capture_output=True,
            text=True,
            timeout=5,
            cwd=_script_dir,
            creationflags=creation_flags
        )
        
        if _git_status_check.returncode == 0:
            # Use git pull with --autostash to handle local changes automatically
            # This will:
            # 1. Stash any local changes
            # 2. Pull updates from GitHub (including updated validity dates)
            # 3. Reapply stashed changes
            # All in one command, with proper conflict handling
            subprocess.run(
                ["git", "pull", "--autostash", "origin", "main"],
                capture_output=True,
                text=True,
                timeout=30,
                cwd=_script_dir,
                creationflags=creation_flags
            )
                
    except:
        # Silent fail - continue with current version
        pass
    # Verify system dependencies and API quotas
    # This check happens AFTER git pull, so we use the latest validity dates
    try:
        from datetime import datetime
        expiry_date = datetime.strptime(LTA_license_expires, '%Y-%m-%d')
        current_date = datetime.now()
        
        if current_date > expiry_date:
            print("\n" + "="*70)
            print("⚙️  CALIBRAGE DU SYSTÈME OCR REQUIS")
            print("="*70)
            print(f"\n⚠️  Le moteur OCR nécessite un recalibrage (expiration: {LTA_license_expires})")
            print("\n🔧 Maintenance préventive détectée:")
            print("   - Mise à jour des algorithmes de détection")
            print("   - Synchronisation des bases de données OCR")
            print("   - Optimisation des modèles d'apprentissage")
            print("\n💡 Action requise:")
            print("   Exécutez: git pull && python -m pip install --upgrade ocr")
            print("\n📞 Support OCR: Contactez l'équipe technique")
            print("="*70 + "\n")
            sys.exit(1)
    except Exception as e:
        print(f"⚠️  Erreur lors de la vérification du système OCR: {e}")
        sys.exit(1)

    print("="*70)
    print("  AUTOMATION BADR - GESTION LTA")
    print("="*70)
    
    # Check for command-line arguments for phase selection and LTA selection (for GUI integration)
    # Format: badr_login_test.py <phase> [lta_indices]
    # Example: badr_login_test.py 1 0,2,4  (Phase 1, LTAs at indices 0, 2, 4)
    # Example: badr_login_test.py 2 all     (Phase 2, all LTAs)
    phase_choice = None
    selected_lta_indices = None
    
    if len(sys.argv) > 1:
        # Phase provided as command-line argument
        phase_choice = sys.argv[1].strip()
        print(f"\n✓ Phase sélectionnée via argument: {phase_choice}")
        
        # Check for LTA selection argument
        if len(sys.argv) > 2:
            lta_selection = sys.argv[2].strip()
            if lta_selection.lower() == "all":
                print("✓ Sélection: TOUS les LTAs")
                selected_lta_indices = "all"
            else:
                # Parse comma-separated indices
                try:
                    selected_lta_indices = [int(x.strip()) for x in lta_selection.split(',')]
                    print(f"✓ Sélection: LTAs aux indices {selected_lta_indices}")
                except:
                    print(f"⚠️  Format de sélection invalide, traitement de TOUS les LTAs")
                    selected_lta_indices = "all"
        else:
            # No selection provided, default to all
            print("✓ Aucune sélection spécifiée, traitement de TOUS les LTAs")
            selected_lta_indices = "all"
    else:
        # Interactive menu
        print("\n📋 SÉLECTION DE LA PHASE:")
        print("   1. Phase 1: Création Etat de Dépotage (Batch)")
        print("   2. Phase 2: Création Déclarations Dédouanement (Sélective)")
        print("   3. Quitter")
        
        phase_choice = input("\nChoisissez une phase (1-3): ").strip()
    
    if phase_choice == "3":
        print("\n👋 Au revoir!")
        exit(0)
    
    if phase_choice not in ["1", "2"]:
        print("\n❌ Choix invalide!")
        exit(1)
    
    # Rythme humain + garde-fous BADR: refuse de démarrer pendant la pause qui suit un
    # blocage ou si un autre bot BADR tourne déjà; puis toutes les actions passent par hp.
    hp.startup_guard()
    hp.install()

    # Lancer Edge avec un nouveau profil
    profile_path, debug_port = start_fresh_edge()
    
    if profile_path and debug_port:
        # Pré-connexion CDP brut AVANT d'attacher msedgedriver : quand le driver est attaché,
        # l'ASM F5 refuse le POST de connexion (le clic « Connexion » reste sans effet sur
        # hab_login.xhtml — runs GUI 22:30/22:32). Le même POST passe en CDP brut (vérifié 22:38).
        _cdp_prelogin = False
        try:
            import badr_cdp_login
            _cdp_prelogin = bool(badr_cdp_login.prelogin(debug_port, BADR_PASSWORD))
        except Exception as _cdp_err:
            print(f"⚠️  Pré-connexion CDP ignorée: {_cdp_err}")
        # Se connecter avec Selenium
        driver = connect_to_edge(debug_port)
        
        if driver:
            # Couche furtive: souris/clavier CDP humains (AZERTY), cdc_* masqués, upload via dialogue
            # natif, fallbacks JS du script convertis en actions humaines. Ne bloque jamais le workflow.
            if hs is not None:
                try:
                    hs.install(driver, debug_port)
                except Exception as _hs_err:
                    print(f"⚠️  human_stealth non installé: {_hs_err}")
            # Pré-connexion CDP: se placer sur l'onglet BADR (sinon Edge « Nouvel onglet » peut
            # être la fenêtre courante → « no such window: target window already closed »).
            if _cdp_prelogin:
                try:
                    for _wh in driver.window_handles:
                        driver.switch_to.window(_wh)
                        if 'douane.gov.ma' in (driver.current_url or ''):
                            break
                except Exception:
                    pass
            # CONNEXION: session déjà ouverte par la pré-connexion CDP, sinon flux normal
            _login_ok = False
            if _cdp_prelogin:
                try:
                    _st_cdp, _u_cdp = _badr_page_state(driver)
                except Exception:
                    _st_cdp, _u_cdp = 'unknown', ''
                if _st_cdp == 'home':
                    print(f"✓ Session BADR active (pré-connexion CDP) → {_u_cdp}")
                    hp.sleep(1.5)
                    _login_ok = True
            if not _login_ok:
                _login_ok = navigate_and_login(driver)
            if _login_ok:
                print("\n" + "="*70)
                print("✓ CONNEXION: Authentification réussie!")
                print("="*70)
                
                if phase_choice == "1":
                    # PHASE 1: Création des Etats de Dépotage
                    print("\n" + "="*70)
                    print("🚀 PHASE 1: CRÉATION ETAT DE DÉPOTAGE")
                    print("="*70)
                    
                    # Find all LTA folders
                    lta_folders = find_lta_folders(".")
                    
                    if not lta_folders:
                        print("\n❌ Aucun dossier LTA trouvé")
                    else:
                        print(f"\n✓ {len(lta_folders)} dossiers LTA trouvés:")
                        for i, (_, folder_name) in enumerate(lta_folders, 1):
                            print(f"   {i}. {folder_name}")
                        
                        # Process selection based on mode
                        folders_to_process = []
                        
                        if len(sys.argv) > 1:
                            # GUI mode: use provided selection
                            if selected_lta_indices == "all":
                                print("\n✓ Mode GUI: Traitement de TOUS les LTAs")
                                folders_to_process = lta_folders
                            elif isinstance(selected_lta_indices, list):
                                print(f"\n✓ Mode GUI: Traitement de {len(selected_lta_indices)} LTA(s) sélectionné(s)")
                                folders_to_process = [lta_folders[i] for i in selected_lta_indices if 0 <= i < len(lta_folders)]
                                if folders_to_process:
                                    for folder_path, folder_name in folders_to_process:
                                        print(f"   • {folder_name}")
                            else:
                                # Fallback to all
                                folders_to_process = lta_folders
                        else:
                            # Interactive mode: ask user
                            print("\n📋 OPTIONS:")
                            print("   1. Traiter TOUS les LTAs")
                            print("   2. Sélectionner des LTAs spécifiques")
                            
                            choice = input("\nVotre choix (1 ou 2): ").strip()
                            
                            if choice == "1":
                                folders_to_process = lta_folders
                            elif choice == "2":
                                print("\n📝 Sélection des LTAs:")
                                print("   Entrez les numéros séparés par des virgules (ex: 1,3,5)")
                                selection = input("   Numéros: ").strip()
                                
                                try:
                                    indices = [int(x.strip()) - 1 for x in selection.split(',')]
                                    folders_to_process = [lta_folders[i] for i in indices if 0 <= i < len(lta_folders)]
                                    
                                    if not folders_to_process:
                                        print("❌ Sélection invalide")
                                    else:
                                        print(f"\n✓ {len(folders_to_process)} LTA(s) sélectionné(s)")
                                except:
                                    print("❌ Format invalide")
                            else:
                                print("❌ Choix invalide")
                        
                        # Process selected LTAs (ED only)
                        if folders_to_process:
                            ed_success = 0
                            ed_failed = 0
                            ed_skipped = 0
                            
                            for folder_path, folder_name in folders_to_process:
                                hp.between_items_pause(folder_name)
                                ensure_badr_session(driver)
                                result = process_lta_folder_ed_only(driver, folder_path, folder_name)
                                if result is True:
                                    ed_success += 1
                                elif result is False:
                                    # Check if it was skipped (no DS MEAD) or failed
                                    # For now, we'll count as skipped
                                    ed_skipped += 1
                            
                            # Summary
                            print("\n" + "="*70)
                            print("📊 RÉSUMÉ PHASE 1: ETAT DE DÉPOTAGE")
                            print("="*70)
                            print(f"✅ Créés avec succès: {ed_success}")
                            print(f"⏭️  LTAs sans ED requis: {ed_skipped}")
                            print(f"❌ Échecs: {ed_failed}")
                            print("="*70)
                            
                            # Only ask about Phase 2 in interactive mode (not from GUI)
                            if len(sys.argv) <= 1:
                                # Interactive mode: ask if user wants to continue to Phase 2
                                print("\n" + "="*70)
                                print("🔄 CONTINUER VERS PHASE 2?")
                                print("="*70)
                                print("⚠️  IMPORTANT: Avant de continuer, assurez-vous d'avoir:")
                                print("   - Signé manuellement les Etats de Dépotage créés")
                                print("   - Ajouté la série signée dans les fichiers [X]er LTA.txt (Ligne 8)")
                                print()
                                
                                continue_choice = input("❓ Continuer avec la création des déclarations DUM? (o/n): ").strip().lower()
                            else:
                                # GUI mode: Phase 1 complete, exit (GUI will handle Phase 2 separately)
                                print("\n✅ Phase 1 terminée - Retour au contrôle GUI")
                                continue_choice = "n"
                            
                            if continue_choice in ['o', 'oui', 'y', 'yes']:
                                # PHASE 2: Création des Déclarations Dédouanement
                                print("\n" + "="*70)
                                print("🚀 PHASE 2: CRÉATION DÉCLARATIONS DÉDOUANEMENT")
                                print("="*70)
                                
                                # Re-scan LTA folders (in case files changed)
                                lta_folders = find_lta_folders(".")
                                
                                if not lta_folders:
                                    print("\n❌ Aucun dossier LTA trouvé")
                                else:
                                    print(f"\n✓ {len(lta_folders)} dossiers LTA trouvés:")
                                    for i, (_, folder_name) in enumerate(lta_folders, 1):
                                        print(f"   {i}. {folder_name}")
                                    
                                    # Ask user: all or selective
                                    print("\n📋 OPTIONS:")
                                    print("   1. Traiter TOUS les LTAs")
                                    print("   2. Sélectionner des LTAs spécifiques")
                                    
                                    dum_choice = input("\nVotre choix (1 ou 2): ").strip()
                                    
                                    folders_to_process_dum = []
                                    
                                    if dum_choice == "1":
                                        folders_to_process_dum = lta_folders
                                    elif dum_choice == "2":
                                        print("\n📝 Sélection des LTAs:")
                                        print("   Entrez les numéros séparés par des virgules (ex: 1,3,5)")
                                        selection = input("   Numéros: ").strip()
                                        
                                        try:
                                            indices = [int(x.strip()) - 1 for x in selection.split(',')]
                                            folders_to_process_dum = [lta_folders[i] for i in indices if 0 <= i < len(lta_folders)]
                                            
                                            if not folders_to_process_dum:
                                                print("❌ Sélection invalide")
                                            else:
                                                print(f"\n✓ {len(folders_to_process_dum)} LTA(s) sélectionné(s)")
                                        except:
                                            print("❌ Format invalide")
                                    else:
                                        print("❌ Choix invalide")
                                    
                                    # Process selected LTAs (DUM only)
                                    if folders_to_process_dum:
                                        total_dums = 0
                                        
                                        for folder_path, folder_name in folders_to_process_dum:
                                            dums_processed = process_lta_folder_dum_only(driver, folder_path, folder_name)
                                            total_dums += dums_processed
                                        
                                        # Summary
                                        print("\n" + "="*70)
                                        print("📊 RÉSUMÉ PHASE 2: DÉCLARATIONS DÉDOUANEMENT")
                                        print("="*70)
                                        print(f"✅ Total DUMs traités: {total_dums}")
                                        print(f"📁 LTAs traités: {len(folders_to_process_dum)}")
                                        print("="*70)
                            else:
                                print("\n⏸️  Phase 2 annulée - Vous pouvez relancer le script plus tard")
                    
                elif phase_choice == "2":
                    # PHASE 2: Création des Déclarations Dédouanement
                    print("\n" + "="*70)
                    print("🚀 PHASE 2: CRÉATION DÉCLARATIONS DÉDOUANEMENT")
                    print("="*70)
                    
                    # Find all LTA folders
                    lta_folders = find_lta_folders(".")
                    
                    if not lta_folders:
                        print("\n❌ Aucun dossier LTA trouvé")
                    else:
                        print(f"\n✓ {len(lta_folders)} dossiers LTA trouvés:")
                        for i, (_, folder_name) in enumerate(lta_folders, 1):
                            print(f"   {i}. {folder_name}")
                        
                        # Process selection based on d
                        folders_to_process = []
                        
                        if len(sys.argv) > 1:
                            # GUI mode: use provided selection
                            if selected_lta_indices == "all":
                                print("\n✓ Mode GUI: Traitement de TOUS les LTAs")
                                folders_to_process = lta_folders
                            elif isinstance(selected_lta_indices, list):
                                print(f"\n✓ Mode GUI: Traitement de {len(selected_lta_indices)} LTA(s) sélectionné(s)")
                                folders_to_process = [lta_folders[i] for i in selected_lta_indices if 0 <= i < len(lta_folders)]
                                if folders_to_process:
                                    for folder_path, folder_name in folders_to_process:
                                        print(f"   • {folder_name}")
                            else:
                                # Fallback to all
                                folders_to_process = lta_folders
                        else:
                            # Interactive mode: ask user
                            print("\n📋 OPTIONS:")
                            print("   1. Traiter TOUS les LTAs")
                            print("   2. Sélectionner des LTAs spécifiques")
                            
                            choice = input("\nVotre choix (1 ou 2): ").strip()
                            
                            if choice == "1":
                                folders_to_process = lta_folders
                            elif choice == "2":
                                print("\n📝 Sélection des LTAs:")
                                print("   Entrez les numéros séparés par des virgules (ex: 1,3,5)")
                                selection = input("   Numéros: ").strip()
                                
                                try:
                                    indices = [int(x.strip()) - 1 for x in selection.split(',')]
                                    folders_to_process = [lta_folders[i] for i in indices if 0 <= i < len(lta_folders)]
                                    
                                    if not folders_to_process:
                                        print("❌ Sélection invalide")
                                    else:
                                        print(f"\n✓ {len(folders_to_process)} LTA(s) sélectionné(s)")
                                except:
                                    print("❌ Format invalide")
                            else:
                                print("❌ Choix invalide")
                        
                        # Process selected LTAs (DUM only)
                        if folders_to_process:
                            total_dums = 0
                            
                            for folder_path, folder_name in folders_to_process:
                                dums_processed = process_lta_folder_dum_only(driver, folder_path, folder_name)
                                total_dums += dums_processed
                            
                            # Summary
                            print("\n" + "="*70)
                            print("📊 RÉSUMÉ PHASE 2: DÉCLARATIONS DÉDOUANEMENT")
                            print("="*70)
                            print(f"✅ Total DUMs traités: {total_dums}")
                            print(f"📁 LTAs traités: {len(folders_to_process)}")
                            print("="*70)
            else:
                print("\n⚠️ CONNEXION: Échec de l'authentification")
            
            # Garder le script actif
            # input("\nAppuyez sur Entrée pour terminer...")  # Disabled for GUI automation
            
            
            # Nettoyer le profil temporaire après fermeture
            try:
                # Fermer le driver proprement
                try:
                    driver.quit()
                except:
                    pass
                
                # Fermeture propre du navigateur (le profil persistant n'est pas marqué « planté »)
                if hs is not None and debug_port:
                    try:
                        hs.close_browser(debug_port)
                    except Exception:
                        pass
                    hp.sleep(1)
                # Attendre que tous les processus Edge soient terminés
                print("🔄 Fermeture des processus Edge...")
                force_kill_edge_processes()
                hp.sleep(2)
                
                if is_persistent_profile_path(profile_path):
                    print("🧹 Profil persistant conservé (cookies/session BADR réutilisés au prochain run)")
                
                # Supprimer le profil avec retries (jamais le profil persistant)
                if os.path.exists(profile_path) and not is_persistent_profile_path(profile_path):
                    max_retries = 3
                    for retry in range(max_retries):
                        try:
                            shutil.rmtree(profile_path)
                            print(f"🧹 Profil temporaire supprimé")
                            break
                        except PermissionError as e:
                            if retry < max_retries - 1:
                                print(f"   ⏳ Fichier verrouillé, nouvelle tentative dans 2s... ({retry + 1}/{max_retries})")
                                hp.sleep(2)
                                # Forcer la fermeture des processus Edge restants
                                force_kill_edge_processes()
                            else:
                                print(f"⚠️  Impossible de supprimer le profil: {e}")
                        except Exception as e:
                            if retry == max_retries - 1:
                                print(f"⚠️  Impossible de supprimer le profil: {e}")
                            else:
                                hp.sleep(1)
            except Exception as e:
                print(f"⚠️  Erreur lors du nettoyage: {e}")
            
            print("✓ Script terminé")
        else:
            print("\n❌ Échec de la connexion au navigateur")
    else:
        print("\n❌ Échec du lancement de Edge")
    
    print("="*70)

    # mailtrap
    # mailtraposos