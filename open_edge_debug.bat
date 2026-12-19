@echo off
REM ============================================================================
REM  open_edge_debug.bat — ouvre VOTRE Edge avec le port de debug (9222).
REM
REM  Double-cliquez ce fichier: Edge s'ouvre avec un profil dedie (persistant).
REM  Naviguez et connectez-vous A LA MAIN a BADR, arrivez sur l'accueil.
REM  Puis, dans un terminal:   python debug_creer_declaration.py
REM  (sans --launch: le script se branche sur cet Edge et clique une fois.)
REM
REM  Note: Edge refuse le debug sur le profil par defaut depuis la v136.
REM  On utilise donc un profil dedie (debug_out\profile_edge). Vous vous
REM  connectez une fois a BADR dans ce profil; la session y reste ensuite.
REM ============================================================================

set "EDGE=C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
if not exist "%EDGE%" set "EDGE=C:\Program Files\Microsoft\Edge\Application\msedge.exe"

set "PROFILE=%~dp0debug_out\profile_edge"
if not exist "%PROFILE%" mkdir "%PROFILE%"

echo Ouverture de Edge (port 9222, profil %PROFILE%)...
start "" "%EDGE%" --remote-debugging-port=9222 --user-data-dir="%PROFILE%" --no-first-run --no-default-browser-check
