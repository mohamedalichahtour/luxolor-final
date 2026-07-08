import eel, os, sys, json, time, hashlib
import subprocess, urllib.request, zipfile, shutil, winreg
import pandas as pd
from tkinter import Tk, filedialog
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from pydrive2.auth import GoogleAuth
from pydrive2.drive import GoogleDrive
 
 
# ─── Chemins ──────────────────────────────────────────────────────────────────
if getattr(sys, 'frozen', False):
    APP_DIR = os.path.dirname(sys.executable)
    WEB_DIR = os.path.join(sys._MEIPASS, 'web')
else:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
    WEB_DIR = os.path.join(APP_DIR, 'web')
 
PDF_FOLDER       = os.path.join(APP_DIR, 'pdfs')
VIDEO_FOLDER     = os.path.join(APP_DIR, 'videos')
IMAGE_FOLDER     = os.path.join(APP_DIR, 'images')
DOCUMENT_FOLDER  = os.path.join(APP_DIR, 'documents')
AUDIO_FOLDER     = os.path.join(APP_DIR, 'audio')
CACHE_FILE       = os.path.join(APP_DIR, 'links_cache.json')
CHROME_DRIVER    = os.path.join(APP_DIR, 'chromedriver.exe')
SELENIUM_PROFILE = os.path.join(APP_DIR, 'selenium-profile')
 
os.makedirs(PDF_FOLDER, exist_ok=True)
os.makedirs(VIDEO_FOLDER, exist_ok=True)
os.makedirs(IMAGE_FOLDER, exist_ok=True)
os.makedirs(DOCUMENT_FOLDER, exist_ok=True)
os.makedirs(AUDIO_FOLDER, exist_ok=True)
os.makedirs(SELENIUM_PROFILE, exist_ok=True)
eel.init(WEB_DIR)
 
link_cache     = {}   # sha256 → {link, filename, id, type}
pdf_links      = {}   # basename(lower) → link
video_links    = {}   # basename(lower) → link
image_links    = {}   # basename(lower) → link
document_links = {}   # basename(lower) → link
audio_links    = {}   # basename(lower) → link
failed_entries = []
EXCEL_FILE     = None
 
VIDEO_EXTENSIONS = ('.mp4', '.avi', '.mov', '.mkv', '.webm')
IMAGE_EXTENSIONS    = ('.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.tiff')
DOCUMENT_EXTENSIONS = ('.docx', '.doc', '.xlsx', '.xls', '.zip', '.pptx', '.txt', '.csv')
AUDIO_EXTENSIONS    = ('.mp3', '.wav', '.ogg', '.m4a')
 
 
# ═══════════════════════════════════════════════════════════════════════════════
# UTILITAIRES GÉNÉRAUX
# ═══════════════════════════════════════════════════════════════════════════════
 
def sha256sum(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        while chunk := f.read(8192):
            h.update(chunk)
    return h.hexdigest()


def find_nom_column(df):
    """
    Trouve la colonne du nom de l'employe, tolerant aux variations
    d'accents/espaces/format (ex: 'NOM & Prénom', 'Nom et Prenom', 'NOM&PRENOM').
    Evite les bugs de colonne introuvable dus a des differences d'encodage.
    """
    for col in df.columns:
        clean = str(col).strip().lower()
        clean = clean.replace('é', 'e').replace('è', 'e').replace('ê', 'e')
        clean = clean.replace('&', 'et').replace(' ', '').replace('-', '')
        if clean in ('nometprenom', 'nomprenom', 'nom', 'nomcomplet'):
            return col
    # Fallback : premiere colonne texte non-Telephone/statut
    for col in df.columns:
        clean = str(col).strip().lower()
        if clean not in ('telephone', 'statut'):
            return col
    return df.columns[0]
 
 
def save_cache():
    """
    FIX 5 : Sauvegarde atomique du cache avec backup.
    Écrit dans .tmp → copie .bak → remplace → jamais de corruption.
    """
    tmp    = CACHE_FILE + '.tmp'
    backup = CACHE_FILE + '.bak'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(link_cache, f, indent=2)
    if os.path.exists(CACHE_FILE):
        shutil.copy2(CACHE_FILE, backup)
    os.replace(tmp, CACHE_FILE)
 
 
def auth_drive():
    secrets = os.path.join(APP_DIR, 'client_secrets.json')
    if not os.path.exists(secrets):
        raise Exception("client_secrets.json introuvable - Drive non disponible")
    creds = os.path.join(APP_DIR, 'mycreds.txt')
    g = GoogleAuth()
    g.LoadCredentialsFile(creds)
    if g.credentials is None:
        g.LocalWebserverAuth()
    elif g.access_token_expired:
        g.Refresh()
    else:
        g.Authorize()
    g.SaveCredentialsFile(creds)
    return GoogleDrive(g)
 
 
def build_pdf_links_from_cache():
    """Reconstruit pdf_links et video_links depuis le cache en mémoire."""
    pdf_links.clear()
    video_links.clear()
    for sha, info in link_cache.items():
        key       = os.path.splitext(info['filename'])[0].strip().lower().replace(' ', '')
        file_type = info.get('type', 'pdf')
        if file_type == 'video':
            video_links[key] = info['link']
        elif file_type == 'image':
            image_links[key] = info['link']
        elif file_type == 'document':
            document_links[key] = info['link']
        elif file_type == 'audio':
            audio_links[key] = info['link']
        else:
            pdf_links[key] = info['link']
 
 
def upload_file_to_drive(drive, filepath, filename, file_type='pdf', timeout=120):
    """
    FIX 3 : Upload Drive avec timeout réseau (défaut 120s).
    Si la connexion coupe, lève une exception propre au lieu de bloquer.
    """
    import socket
    old_timeout = socket.getdefaulttimeout()
    socket.setdefaulttimeout(timeout)
    try:
        fdrv = drive.CreateFile({'title': filename})
        fdrv.SetContentFile(filepath)
        fdrv.Upload()
        fdrv.InsertPermission({'type': 'anyone', 'value': 'anyone', 'role': 'reader'})
        return {
            'link'    : fdrv['alternateLink'],
            'filename': filename,
            'id'      : fdrv['id'],
            'type'    : file_type
        }
    finally:
        socket.setdefaulttimeout(old_timeout)
 
 
def build_message(nom, pdf_link, video_link=None, custom_msg=None, global_msg=None, image_link=None, document_link=None, audio_link=None):
    """Construit le message WhatsApp avec tous les liens disponibles."""
    msg = f"Bonjour {nom}, "
    if custom_msg:
        msg += custom_msg + " "
    elif global_msg:
        msg += global_msg + " "
    for lnk in [pdf_link, video_link, image_link, document_link, audio_link]:
        if lnk:
            msg += f"{lnk} "
    msg += "Cordialement, Service DIRECTION RH LUXOLOR"
    return msg
 
 
def get_pdf_link_by_nom(nom_cell):
    nom  = str(nom_cell).strip().lower().replace(' ', '')
    link = pdf_links.get(nom)
    if link:
        return link
    pdf_path = os.path.join(PDF_FOLDER, str(nom_cell).strip() + ".pdf")
    sha      = sha256sum(pdf_path) if os.path.exists(pdf_path) else None
    if sha and sha in link_cache:
        return link_cache[sha]['link']
    return ''
 
 
def get_video_link_by_nom(nom_cell):
    nom = str(nom_cell).strip().lower().replace(' ', '')
    return video_links.get(nom)
 
 
# ═══════════════════════════════════════════════════════════════════════════════
# CHROMEDRIVER AUTO-UPDATE
# ═══════════════════════════════════════════════════════════════════════════════
 
def get_chrome_version():
    """Lit la version de Google Chrome depuis le registre Windows."""
    paths = [
        r'SOFTWARE\Google\Chrome\BLBeacon',
        r'SOFTWARE\Wow6432Node\Google\Chrome\BLBeacon',
    ]
    for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
        for path in paths:
            try:
                key        = winreg.OpenKey(hive, path)
                version, _ = winreg.QueryValueEx(key, 'version')
                winreg.CloseKey(key)
                return version   # ex: "124.0.6367.82"
            except Exception:
                pass
    return None
 
 
def get_driver_version():
    """Lit la version du chromedriver.exe présent dans APP_DIR."""
    if not os.path.exists(CHROME_DRIVER):
        return None
    try:
        result = subprocess.run(
            [CHROME_DRIVER, '--version'],
            capture_output=True, text=True, timeout=5
        )
        parts = result.stdout.strip().split()
        return parts[1] if len(parts) >= 2 else None
    except Exception:
        return None
 
 
def find_matching_driver_url(chrome_major):
    """
    Interroge l'API officielle Chrome for Testing pour trouver
    l'URL du chromedriver win64/win32 correspondant à la version majeure.
    """
    import socket
    api_url     = "https://googlechromelabs.github.io/chrome-for-testing/known-good-versions-with-downloads.json"
    old_timeout = socket.getdefaulttimeout()
    socket.setdefaulttimeout(15)
    try:
        with urllib.request.urlopen(api_url) as r:
            data = json.loads(r.read())
    except Exception as e:
        raise RuntimeError(f"Impossible de contacter l'API Chrome for Testing : {e}")
    finally:
        socket.setdefaulttimeout(old_timeout)
 
    matching = [
        v for v in data.get('versions', [])
        if v['version'].startswith(str(chrome_major) + '.')
        and 'chromedriver' in v.get('downloads', {})
    ]
    if not matching:
        raise RuntimeError(f"Aucun chromedriver trouvé pour Chrome {chrome_major}.")
 
    matching.sort(key=lambda v: list(map(int, v['version'].split('.'))), reverse=True)
    best      = matching[0]
    downloads = best['downloads']['chromedriver']
 
    for plat in ('win64', 'win32'):
        for d in downloads:
            if d['platform'] == plat:
                return d['url'], best['version']
 
    raise RuntimeError("Aucun téléchargement win32/win64 trouvé.")
 
 
@eel.expose
def check_chromedriver_update():
    """
    Vérifie si Chrome et ChromeDriver sont sur la même version majeure.
    Retourne : { needs_update, chrome_version, driver_version, message }
    Appelé automatiquement au chargement de la page (voir index.html).
    """
    chrome_ver = get_chrome_version()
    driver_ver = get_driver_version()
 
    if not chrome_ver:
        return {
            'needs_update'  : False,
            'chrome_version': '?',
            'driver_version': driver_ver or '?',
            'message'       : '⚠️ Impossible de lire la version de Chrome.'
        }
    if not driver_ver:
        return {
            'needs_update'  : True,
            'chrome_version': chrome_ver,
            'driver_version': 'absent',
            'message'       : '❌ ChromeDriver absent — mise à jour nécessaire.'
        }
 
    chrome_major = chrome_ver.split('.')[0]
    driver_major = driver_ver.split('.')[0]
 
    if chrome_major != driver_major:
        return {
            'needs_update'  : True,
            'chrome_version': chrome_ver,
            'driver_version': driver_ver,
            'message'       : f'⚠️ Chrome {chrome_ver} ≠ ChromeDriver {driver_ver} — mise à jour disponible.'
        }
    return {
        'needs_update'  : False,
        'chrome_version': chrome_ver,
        'driver_version': driver_ver,
        'message'       : f'✅ ChromeDriver à jour ({driver_ver}).'
    }
 
 
@eel.expose
def update_chromedriver():
    """
    Télécharge et remplace chromedriver.exe par la version
    correspondant à Chrome installé. Garde un .bak de l'ancien.
    """
    chrome_ver = get_chrome_version()
    if not chrome_ver:
        return "❌ Impossible de lire la version de Chrome installée."
 
    chrome_major = chrome_ver.split('.')[0]
    try:
        eel.update_driver_status(f"🔍 Recherche ChromeDriver pour Chrome {chrome_major}...")()
        url, matched_version = find_matching_driver_url(chrome_major)
 
        tmp_zip = os.path.join(APP_DIR, '_chromedriver_tmp.zip')
        eel.update_driver_status(f"⬇️ Téléchargement ChromeDriver {matched_version}...")()
        urllib.request.urlretrieve(url, tmp_zip)
 
        tmp_dir = os.path.join(APP_DIR, '_chromedriver_extract')
        os.makedirs(tmp_dir, exist_ok=True)
        with zipfile.ZipFile(tmp_zip, 'r') as z:
            z.extractall(tmp_dir)
 
        # Localiser chromedriver.exe dans l'archive extraite
        new_driver = None
        for root, dirs, files in os.walk(tmp_dir):
            for f in files:
                if f.lower() == 'chromedriver.exe':
                    new_driver = os.path.join(root, f)
                    break
 
        if not new_driver:
            return "❌ chromedriver.exe introuvable dans l'archive téléchargée."
 
        # Sauvegarde de l'ancien driver avant remplacement
        if os.path.exists(CHROME_DRIVER):
            shutil.copy2(CHROME_DRIVER, CHROME_DRIVER + '.bak')
 
        shutil.copy2(new_driver, CHROME_DRIVER)
 
        # Nettoyage
        os.remove(tmp_zip)
        shutil.rmtree(tmp_dir, ignore_errors=True)
 
        eel.update_driver_status(f"✅ ChromeDriver {matched_version} installé.")()
        return f"✅ ChromeDriver mis à jour vers {matched_version}."
 
    except Exception as e:
        return f"❌ Erreur mise à jour ChromeDriver : {e}"
 
 
# ═══════════════════════════════════════════════════════════════════════════════
# API EEL — INTERFACE
# ═══════════════════════════════════════════════════════════════════════════════
 
@eel.expose
def list_pdfs():
    return sorted(f for f in os.listdir(PDF_FOLDER) if f.lower().endswith('.pdf'))
 
 
@eel.expose
def list_videos():
    return sorted(f for f in os.listdir(VIDEO_FOLDER) if f.lower().endswith(VIDEO_EXTENSIONS))
 
 
@eel.expose
def choose_excel_file():
    global EXCEL_FILE
    root = Tk()
    root.withdraw()
    root.attributes('-topmost', True)
    path = filedialog.askopenfilename(
        title="Choisissez un fichier Excel",
        filetypes=[("Fichiers Excel", "*.xlsx *.xls *.xlsm")]
    )
    root.destroy()
    if path:
        EXCEL_FILE = path
    return path
 
 
@eel.expose
def correct_excel_num(sheet, index, new_num):
    global EXCEL_FILE
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return "❌ Aucun fichier Excel sélectionné."
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
        if sheet not in sheets:
            return f"❌ Feuille '{sheet}' introuvable."
        df = sheets[sheet]
        if index < 0 or index >= len(df):
            return f"❌ Ligne {index} introuvable dans la feuille '{sheet}'."
        col_idx = None
        for i, col in enumerate(df.columns):
            col_clean = str(col).strip().lower().replace('é','e').replace('è','e').replace('ê','e')
            if col_clean.replace(' ', '') == 'telephone':
                col_idx = i
                break
        if col_idx is None:
            return "❌ Colonne 'Telephone' introuvable."
        df.at[index, df.columns[col_idx]] = new_num
        sheets[sheet] = df
        try:
            with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as w:
                for nm, dfx in sheets.items():
                    dfx.to_excel(w, sheet_name=nm, index=False)
        except PermissionError:
            return "❌ Fichier Excel ouvert dans une autre application. Fermez-le puis réessayez."
        except Exception as e2:
            return f"❌ Erreur écriture Excel : {e2}"
        return f"Numéro corrigé pour la ligne {index} de la feuille '{sheet}'."
    except Exception as e:
        return f"❌ Erreur correction numéro : {e}"
 
 
@eel.expose
def launch_process(messages=None, global_message=None, dry_run=False, send_mode="pdf"):
    """
    Workflow complet.
    send_mode : "pdf"   → PDF seulement
                "video" → Vidéo seulement
                "image" → Image seulement
                "both"  → PDF + Vidéo + Image
    dry_run=True : simule tout sans rien modifier.
    """
    # Normaliser send_mode pour compatibilité JS
    if send_mode == "pdf_video":
        send_mode = "both"
    elif "_" in send_mode and send_mode != "both":
        send_mode = "both"

    global link_cache, failed_entries
    failed_entries = []
    rapport        = []

    if not dry_run:
        try:
            drive = auth_drive()
        except Exception as e:
            return f"❌ Connexion Google Drive impossible : {e}"
    else:
        drive = None

    if os.path.exists(CACHE_FILE):
        link_cache = json.load(open(CACHE_FILE, 'r', encoding='utf-8'))
    build_pdf_links_from_cache()
 
    # ── 1) Upload nouveaux PDFs ───────────────────────────────────────────────
    for fn in os.listdir(PDF_FOLDER):
        if not fn.lower().endswith('.pdf'):
            continue
        full = os.path.join(PDF_FOLDER, fn)
        sha  = sha256sum(full)
        if sha not in link_cache:
            if not dry_run:
                link_cache[sha] = upload_file_to_drive(drive, full, fn, file_type='pdf')
                build_pdf_links_from_cache()
            else:
                rapport.append(f"[DRY-RUN] PDF à uploader : {fn}")
 
    # ── 2) Upload nouvelles vidéos ────────────────────────────────────────────
    for fn in os.listdir(VIDEO_FOLDER):
        if not fn.lower().endswith(VIDEO_EXTENSIONS):
            continue
        full = os.path.join(VIDEO_FOLDER, fn)
        sha  = sha256sum(full)
        if sha not in link_cache:
            if not dry_run:
                link_cache[sha] = upload_file_to_drive(drive, full, fn, file_type='video')
                build_pdf_links_from_cache()
            else:
                rapport.append(f"[DRY-RUN] Vidéo à uploader : {fn}")
 
    # ── 2b) Upload nouvelles images ─────────────────────────────────────────
    for fn in os.listdir(IMAGE_FOLDER):
        if not fn.lower().endswith(IMAGE_EXTENSIONS): continue
        full = os.path.join(IMAGE_FOLDER, fn)
        sha  = sha256sum(full)
        if sha not in link_cache:
            if not dry_run:
                link_cache[sha] = upload_file_to_drive(drive, full, fn, file_type='image')
                build_pdf_links_from_cache()
            else:
                rapport.append(f'[DRY-RUN] Image à uploader : {fn}')

    # ── 2c) Upload nouveaux documents ────────────────────────────────────────
    for fn in os.listdir(DOCUMENT_FOLDER):
        if not fn.lower().endswith(DOCUMENT_EXTENSIONS): continue
        full = os.path.join(DOCUMENT_FOLDER, fn)
        sha  = sha256sum(full)
        if sha not in link_cache:
            if not dry_run:
                link_cache[sha] = upload_file_to_drive(drive, full, fn, file_type='document')
                build_pdf_links_from_cache()
            else:
                rapport.append(f'[DRY-RUN] Document à uploader : {fn}')

    # ── 2d) Upload nouveaux audios ───────────────────────────────────────────
    for fn in os.listdir(AUDIO_FOLDER):
        if not fn.lower().endswith(AUDIO_EXTENSIONS): continue
        full = os.path.join(AUDIO_FOLDER, fn)
        sha  = sha256sum(full)
        if sha not in link_cache:
            if not dry_run:
                link_cache[sha] = upload_file_to_drive(drive, full, fn, file_type='audio')
                build_pdf_links_from_cache()
            else:
                rapport.append(f'[DRY-RUN] Audio à uploader : {fn}')

    if not dry_run:
        save_cache()
 
    # ── 3) Lecture Excel ──────────────────────────────────────────────────────
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return "❌ Aucun fichier Excel sélectionné."
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
    except Exception as e:
        return f"❌ Erreur lecture Excel : {e}"
 
    # ── 4) Ouverture WhatsApp Web ─────────────────────────────────────────────
    if not dry_run:
        opts = Options()
        opts.add_argument(f"--user-data-dir={SELENIUM_PROFILE}")
        driver = webdriver.Chrome(service=Service(CHROME_DRIVER), options=opts)
        driver.get("https://web.whatsapp.com")
        # FIX 4 : attente dynamique — barre de recherche = WhatsApp prêt
        try:
            WebDriverWait(driver, 60).until(
                EC.presence_of_element_located(
                    (By.XPATH, '//div[@contenteditable="true"][@data-tab="3"]')
                )
            )
        except Exception:
            time.sleep(20)   # fallback si le sélecteur change
    else:
        driver = None
 
    # Comptage total pour la barre de progression
    total_to_send = 0
    for sheet, df in sheets.items():
        if 'statut' not in df.columns:
            df['statut'] = ''
        df = df.astype(object)
        nom_col = find_nom_column(df)
        for idx, row in df.iterrows():
            nom_cell = str(row.get(nom_col, '') or '').strip()
            num      = str(row.get('Telephone', '') or '').strip()
            stat     = str(row.get('statut', '') or '').lower()
            if not nom_cell or not num or stat in ('envoyé', 'envoye'):
                continue
            total_to_send += 1
        sheets[sheet] = df
 
    sent_count = 0
    start_time = time.time()
 
    # ── 5) Boucle d'envoi ─────────────────────────────────────────────────────
    for sheet, df in sheets.items():
        nom_col = find_nom_column(df)
        for idx, row in df.iterrows():
            nom_cell = str(row.get(nom_col, '') or '').strip()
            nom_key  = nom_cell.lower().replace(' ', '')
            num      = str(row.get('Telephone', '') or '').strip()
            stat     = str(row.get('statut', '') or '').lower()
 
            if not nom_cell or not num or stat in ('envoyé', 'envoye'):
                continue
 
            # Normalisation numéro tunisien
            if num.startswith('0'):
                num = num[1:]
            if not num.startswith('216'):
                num = '216' + num
 
            # ── Liens selon le mode choisi ────────────────────────────────
            mode_parts = send_mode.split("_") if send_mode != "both" else ["pdf","video","image","document","audio"]
            pdf_link      = pdf_links.get(nom_key)      if "pdf"      in mode_parts else None
            video_link    = video_links.get(nom_key)    if "video"    in mode_parts else None
            image_link    = image_links.get(nom_key)    if "image"    in mode_parts else None
            document_link = document_links.get(nom_key) if "document" in mode_parts else None
            audio_link    = audio_links.get(nom_key)    if "audio"    in mode_parts else None
 
            # Vérification PDF si requis
            if "pdf" in mode_parts:
                pdf_path = os.path.join(PDF_FOLDER, nom_cell + ".pdf")
                pdf_ok   = os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0
                if not pdf_link or not pdf_ok:
                    failed_entries.append({
                        'sheet': sheet, 'index': idx,
                        'nom'  : nom_cell, 'numero': num,
                        'cause': 'PDF introuvable'
                    })
                    df.at[idx, 'statut'] = 'PDF introuvable'
                    rapport.append(f"[ERREUR] {nom_cell} ({num}) : PDF introuvable")
                    continue
 
            # Vérification image si requis
            if 'image' in mode_parts:
                if not image_link:
                    failed_entries.append({
                        'sheet': sheet, 'index': idx,
                        'nom'  : nom_cell, 'numero': num,
                        'cause': 'Image introuvable'
                    })
                    df.at[idx, 'statut'] = 'Image introuvable'
                    rapport.append(f"[ERREUR] {nom_cell} ({num}) : Image introuvable")
                    continue

            # Vérification vidéo si requis
            if 'video' in mode_parts:
                if not video_link:
                    failed_entries.append({
                        'sheet': sheet, 'index': idx,
                        'nom'  : nom_cell, 'numero': num,
                        'cause': 'Vidéo introuvable'
                    })
                    df.at[idx, 'statut'] = 'Vidéo introuvable'
                    rapport.append(f"[ERREUR] {nom_cell} ({num}) : Vidéo introuvable")
                    continue
 
            custom_msg = messages.get(str(idx)) if messages else None
            msg        = build_message(nom_cell, pdf_link, video_link, custom_msg, global_message, image_link, document_link, audio_link)
 
            # Avancement temps réel
            eel.update_progress(sent_count, total_to_send, nom_cell, num)()
            elapsed   = time.time() - start_time
            avg_time  = elapsed / (sent_count + 1) if sent_count > 0 else 0
            remaining = int(avg_time * (total_to_send - sent_count - 1))
            eel.update_eta(remaining)()
 
            if not dry_run:
                driver.get(f"https://web.whatsapp.com/send?phone={num}&text={msg}")
                try:
                    box = WebDriverWait(driver, 30).until(
                        EC.presence_of_element_located(
                            (By.XPATH, '//div[@contenteditable="true"][@data-tab="10"]')
                        )
                    )
                    box.send_keys(Keys.ENTER)
                    time.sleep(5)
                    df.at[idx, 'statut'] = 'Envoyé'
                    has_video = " + vidéo" if video_link else ""
                    rapport.append(f"[OK] {nom_cell} ({num}) : Message envoyé (PDF{has_video})")
                except Exception:
                    failed_entries.append({
                        'sheet': sheet, 'index': idx,
                        'nom'  : nom_cell, 'numero': num,
                        'cause': 'Échec envoi'
                    })
                    df.at[idx, 'statut'] = 'Erreur'
                    rapport.append(f"[ERREUR] {nom_cell} ({num}) : Échec envoi WhatsApp")
            else:
                has_video = " + vidéo" if video_link else " (pas de vidéo)"
                rapport.append(f"[DRY-RUN] {nom_cell} ({num}) : {msg[:80]}...{has_video}")
 
            sent_count += 1
            eel.update_progress(sent_count, total_to_send, nom_cell, num)()
            eel.update_eta(
                0 if sent_count == total_to_send
                else int(avg_time * (total_to_send - sent_count))
            )()
 
        sheets[sheet] = df
 
    eel.enable_buttons()()
    if driver:
        driver.quit()
 
    # ── 6) Réécriture Excel ───────────────────────────────────────────────────
    if not dry_run:
        with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as w:
            for nm, dfx in sheets.items():
                dfx.to_excel(w, sheet_name=nm, index=False)
 
    nb_err = len(failed_entries)
    if dry_run:
        eel.show_toast('🧪 Simulation terminée (aucune modification faite)', 'success')()
        return '\n'.join(rapport)
    else:
        if nb_err == 0:
            eel.show_toast('✅ Tous les messages ont été envoyés avec succès !', 'success')()
        else:
            eel.show_toast(f'⚠️ Traitement terminé avec {nb_err} erreur(s).', 'error')()
        return "Envois terminés."
 
 
@eel.expose
def get_failed_entries():
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return []
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
        errors = []
        for sheet, df in sheets.items():
            if 'statut' not in df.columns:
                df['statut'] = ''
            nom_col = find_nom_column(df)
            for idx, row in df.iterrows():
                nom_cell = str(row.get(nom_col, '') or '').strip()
                num      = str(row.get('Telephone', '') or '').strip()
                stat     = str(row.get('statut', '') or '').lower()
                if not nom_cell or not num or stat in ('pdf introuvable', 'erreur', ''):
                    errors.append({
                        'sheet': sheet, 'index': idx,
                        'nom'  : nom_cell, 'numero': num,
                        'cause': stat if stat else 'À traiter'
                    })
        return errors
    except Exception:
        return []
 
 
@eel.expose
def retry_send(index, new_num, custom_msg=None):
    global failed_entries
    entry = next((e for e in failed_entries if e['index'] == index), None)
    if not entry:
        return "❌ Entrée introuvable."
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return "❌ Aucun fichier Excel sélectionné."
 
    sheets   = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
    sheet_nm = entry['sheet']
    if sheet_nm not in sheets:
        return f"❌ Feuille '{sheet_nm}' introuvable."
    df = sheets[sheet_nm]
    if entry['index'] not in df.index:
        return "❌ Ligne introuvable dans la feuille."
 
    nom_cell = str(df.at[entry['index'], find_nom_column(df)]).strip()
 
    pdf_path = os.path.join(PDF_FOLDER, nom_cell + ".pdf")
    if not os.path.exists(pdf_path) or os.path.getsize(pdf_path) == 0:
        return f"❌ PDF introuvable ou vide pour {nom_cell}."
 
    # auth_drive() appelé une seule fois pour PDF + vidéo
    drive       = None
    cache_dirty = False

    try:
        sha = sha256sum(pdf_path)
        if sha not in link_cache:
            drive = auth_drive()
            link_cache[sha] = upload_file_to_drive(drive, pdf_path, nom_cell + ".pdf", file_type='pdf')
            cache_dirty = True
            build_pdf_links_from_cache()

        # Vidéo optionnelle
        video_link = None
        for ext in VIDEO_EXTENSIONS:
            vpath = os.path.join(VIDEO_FOLDER, nom_cell + ext)
            if os.path.exists(vpath) and os.path.getsize(vpath) > 0:
                vsha = sha256sum(vpath)
                if vsha not in link_cache:
                    if drive is None:
                        drive = auth_drive()   # réutilise la session ouverte si déjà authentifié
                    link_cache[vsha] = upload_file_to_drive(drive, vpath, nom_cell + ext, file_type='video')
                    cache_dirty = True
                    build_pdf_links_from_cache()
                video_link = get_video_link_by_nom(nom_cell)
                break
    except Exception as e:
        return f"❌ Erreur synchronisation Drive : {e}"

    if cache_dirty:
        save_cache()
 
    opts           = Options()
    opts.add_argument(f"--user-data-dir={SELENIUM_PROFILE}")
    driver_browser = webdriver.Chrome(service=Service(CHROME_DRIVER), options=opts)
    try:
        pdf_link = get_pdf_link_by_nom(nom_cell)
        if not pdf_link:
            driver_browser.quit()
            return f"❌ PDF toujours introuvable pour {nom_cell}."
 
        msg = build_message(nom_cell, pdf_link, video_link, custom_msg)
        driver_browser.get(f"https://web.whatsapp.com/send?phone={new_num}&text={msg}")
        box = WebDriverWait(driver_browser, 30).until(
            EC.presence_of_element_located(
                (By.XPATH, "//div[@contenteditable='true'][@data-tab='10']")
            )
        )
        box.send_keys(Keys.ENTER)
        time.sleep(5)
 
        df.at[entry['index'], 'Telephone'] = new_num
        df.at[entry['index'], 'statut']    = 'Envoyé'
        with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as w:
            for nm, dfx in sheets.items():
                if nm == sheet_nm:
                    dfx = df
                dfx.to_excel(w, sheet_name=nm, index=False)
 
        failed_entries = [e for e in failed_entries if e['index'] != index]
        driver_browser.quit()
        has_video = " + vidéo incluse" if video_link else ""
        return f"✅ Renvoi OK pour {nom_cell}{has_video}."
    except Exception as e:
        driver_browser.quit()
        return f"❌ Échec renvoi : {e}"
 
 
@eel.expose
def map_pdf_entry(index, new_basename):
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return "❌ Aucun fichier Excel sélectionné."
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
    except Exception as e:
        return f"❌ Erreur lecture Excel : {e}"
    found  = False
    for sheet, df in sheets.items():
        if index in df.index:
            df.at[index, find_nom_column(df)] = new_basename
            sheets[sheet] = df
            found = True
            break
    if not found:
        return "❌ Entrée introuvable."
    try:
        with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as w:
            for nm, dfx in sheets.items():
                dfx.to_excel(w, sheet_name=nm, index=False)
    except PermissionError:
        return "❌ Fichier Excel ouvert dans une autre application. Fermez-le puis réessayez."
    except Exception as e:
        return f"❌ Erreur écriture Excel : {e}"

    pdf_path = os.path.join(PDF_FOLDER, new_basename + ".pdf")
    if not os.path.exists(pdf_path):
        return f"✅ Excel mis à jour → {new_basename}, mais aucun fichier {new_basename}.pdf trouvé dans pdfs/ (rien à synchroniser sur Drive)."
    sha = sha256sum(pdf_path)
    if sha in link_cache:
        return f"✅ NOM & Prénom mis à jour → {new_basename}.pdf (déjà présent sur Drive, aucun doublon créé)"
    try:
        drive = auth_drive()
        link_cache[sha] = upload_file_to_drive(drive, pdf_path, new_basename + ".pdf", file_type='pdf')
        save_cache()
        build_pdf_links_from_cache()
        return f"✅ NOM & Prénom mis à jour → {new_basename}.pdf (synchronisé avec Drive)"
    except Exception as e:
        return f"✅ Excel mis à jour → {new_basename}, mais échec synchronisation Drive : {e}"
 
 
@eel.expose
def rename_local_pdf_only(index, new_basename):
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return "❌ Aucun fichier Excel sélectionné."
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
    except Exception as e:
        return f"❌ Erreur lecture Excel : {e}"
    found_nom = None
    for sheet, df in sheets.items():
        if index in df.index:
            found_nom = str(df.at[index, find_nom_column(df)]).strip()
            break
    if not found_nom:
        return "❌ Entrée introuvable."

    old_path = os.path.join(PDF_FOLDER, found_nom + ".pdf")
    new_path = os.path.join(PDF_FOLDER, new_basename + ".pdf")
    if os.path.exists(old_path):
        try:
            os.rename(old_path, new_path)
        except PermissionError:
            return f"❌ Le fichier {found_nom}.pdf est ouvert dans une autre application. Fermez-le et réessayez."
        except Exception as e:
            return f"❌ Erreur renommage local : {e}"
    elif not os.path.exists(new_path):
        return f"❌ Aucun fichier {found_nom}.pdf trouvé dans pdfs/."

    sha_key = next(
        (sha for sha, info in link_cache.items()
         if found_nom.lower() in os.path.splitext(info['filename'])[0].lower()),
        None
    )
    if not sha_key:
        return f"✅ Fichier renommé localement → {new_basename}.pdf (jamais uploadé sur Drive, rien à synchroniser)."
    meta = link_cache[sha_key]
    try:
        drive = auth_drive()
        fdrv  = drive.CreateFile({'id': meta['id']})
        fdrv['title'] = new_basename + ".pdf"
        fdrv.Upload()
        time.sleep(1)
    except Exception as e:
        return f"✅ Fichier renommé localement → {new_basename}.pdf, mais échec synchronisation Drive : {e}"

    meta['filename'] = new_basename + ".pdf"
    save_cache()
    build_pdf_links_from_cache()
    return f"✅ Fichier renommé local + Drive → {new_basename}.pdf"
 
 

@eel.expose
def list_images():
    exts = ('.jpg','.jpeg','.png','.gif','.bmp','.webp')
    return sorted(f for f in os.listdir(IMAGE_FOLDER) if f.lower().endswith(exts))

@eel.expose
def list_documents():
    exts = ('.pdf','.doc','.docx','.xls','.xlsx','.ppt','.pptx','.txt')
    return sorted(f for f in os.listdir(DOCUMENT_FOLDER) if f.lower().endswith(exts))

@eel.expose
def list_audios():
    exts = ('.mp3','.wav','.ogg','.m4a','.aac','.flac')
    return sorted(f for f in os.listdir(AUDIO_FOLDER) if f.lower().endswith(exts))

@eel.expose
def rename_file_by_type(index, new_basename, file_type):
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return 'Aucun fichier Excel selectionne.'
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
    except Exception as e:
        return 'Erreur lecture Excel : ' + str(e)
    found_nom = None
    for sheet, df in sheets.items():
        if index in df.index:
            found_nom = str(df.at[index, find_nom_column(df)]).strip()
            break
    if not found_nom:
        return 'Entree introuvable.'
    folders = {'pdf': PDF_FOLDER, 'video': VIDEO_FOLDER, 'image': IMAGE_FOLDER, 'document': DOCUMENT_FOLDER, 'audio': AUDIO_FOLDER}
    folder = folders.get(file_type, PDF_FOLDER)
    all_files = os.listdir(folder)
    old_file = next((f for f in all_files if os.path.splitext(f)[0].lower() == found_nom.lower()), None)
    if not old_file:
        return 'Fichier introuvable pour : ' + found_nom + ' (dossier ' + file_type + 's/)'
    ext = os.path.splitext(old_file)[1]
    old_path = os.path.join(folder, old_file)
    new_path = os.path.join(folder, new_basename + ext)
    try:
        os.rename(old_path, new_path)
    except PermissionError:
        return 'Erreur : Fichier ouvert. Fermez-le et reessayez.'
    except Exception as e:
        return 'Erreur : ' + str(e)

    # Synchronisation Drive (meme logique que pour les PDF)
    sha_key = next(
        (sha for sha, info in link_cache.items()
         if found_nom.lower() in os.path.splitext(info['filename'])[0].lower()
         and info.get('type') == file_type),
        None
    )
    if not sha_key:
        return 'OK Fichier renomme localement : ' + new_basename + ext + ' (jamais uploade sur Drive, rien a synchroniser)'
    try:
        meta = link_cache[sha_key]
        drive = auth_drive()
        fdrv = drive.CreateFile({'id': meta['id']})
        fdrv['title'] = new_basename + ext
        fdrv.Upload()
        meta['filename'] = new_basename + ext
        save_cache()
        build_pdf_links_from_cache()
        return 'OK Fichier renomme local + Drive : ' + new_basename + ext
    except Exception as e:
        return 'OK Fichier renomme localement : ' + new_basename + ext + ', mais echec synchronisation Drive : ' + str(e)

@eel.expose
def map_file_entry(index, new_basename, file_type):
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return 'Aucun fichier Excel selectionne.'
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
    except Exception as e:
        return 'Erreur lecture Excel : ' + str(e)
    found = False
    for sheet, df in sheets.items():
        if index in df.index:
            df.at[index, find_nom_column(df)] = new_basename
            sheets[sheet] = df
            found = True
            break
    if not found:
        return 'Entree introuvable.'
    try:
        with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as w:
            for nm, dfx in sheets.items():
                dfx.to_excel(w, sheet_name=nm, index=False)
    except PermissionError:
        return 'Erreur : Fermez le fichier Excel avant de modifier !'
    except Exception as e:
        return 'Erreur : ' + str(e)

    # Synchronisation Drive (meme logique que pour les PDF)
    folders = {'pdf': PDF_FOLDER, 'video': VIDEO_FOLDER, 'image': IMAGE_FOLDER, 'document': DOCUMENT_FOLDER, 'audio': AUDIO_FOLDER}
    exts_by_type = {
        'pdf': ('.pdf',), 'video': VIDEO_EXTENSIONS, 'image': IMAGE_EXTENSIONS,
        'document': DOCUMENT_EXTENSIONS, 'audio': AUDIO_EXTENSIONS
    }
    folder = folders.get(file_type, PDF_FOLDER)
    exts = exts_by_type.get(file_type, ('.pdf',))
    matching_file = next(
        (f for f in os.listdir(folder)
         if os.path.splitext(f)[0].lower() == new_basename.lower() and f.lower().endswith(exts)),
        None
    )
    if not matching_file:
        return 'OK Excel mis a jour : ' + new_basename + ' (aucun fichier ' + new_basename + ' trouve dans ' + file_type + 's/, rien a synchroniser sur Drive)'
    full_path = os.path.join(folder, matching_file)
    sha = sha256sum(full_path)
    if sha in link_cache:
        return 'OK Excel mis a jour : ' + new_basename + ' (deja present sur Drive, aucun doublon cree)'
    try:
        drive = auth_drive()
        link_cache[sha] = upload_file_to_drive(drive, full_path, matching_file, file_type=file_type)
        save_cache()
        build_pdf_links_from_cache()
        return 'OK Excel mis a jour : ' + new_basename + ' (synchronise avec Drive)'
    except Exception as e:
        return 'OK Excel mis a jour : ' + new_basename + ', mais echec synchronisation Drive : ' + str(e)

@eel.expose
def delete_excel_row(index):
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return "❌ Aucun fichier Excel sélectionné."
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
        found  = False
        for sheet, df in sheets.items():
            if index in df.index:
                df = df.drop(index)
                df.reset_index(drop=True, inplace=True)
                sheets[sheet] = df
                found = True
        if not found:
            return "❌ Ligne non trouvée."
        try:
            with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as w:
                for nm, dfx in sheets.items():
                    dfx.to_excel(w, sheet_name=nm, index=False)
        except PermissionError:
            return "❌ Fichier Excel ouvert dans une autre application. Fermez-le puis réessayez."
        global failed_entries
        failed_entries = [e for e in failed_entries if e['index'] != index]
        return "Ligne supprimée du fichier Excel."
    except Exception as e:
        return f"❌ Erreur suppression : {e}"
 
 
@eel.expose
def add_excel_row(sheet, nom, num):
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return "❌ Aucun fichier Excel sélectionné."
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
        if sheet not in sheets:
            df = pd.DataFrame(columns=['NOM & Prénom', 'Telephone', 'statut'])
            sheets[sheet] = df
        df      = sheets[sheet]
        new_row = {'NOM & Prénom': nom, 'Telephone': num, 'statut': ''}
        df      = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
        sheets[sheet] = df
        try:
            with pd.ExcelWriter(EXCEL_FILE, engine='openpyxl', mode='w') as w:
                for nm, dfx in sheets.items():
                    dfx.to_excel(w, sheet_name=nm, index=False)
        except PermissionError:
            return "❌ Fichier Excel ouvert dans une autre application. Fermez-le puis réessayez."
        return f"Ligne ajoutée à la feuille '{sheet}'."
    except Exception as e:
        return f"❌ Erreur ajout : {e}"
 
 
@eel.expose
def list_excel_sheets():
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return []
    try:
        xl = pd.ExcelFile(EXCEL_FILE, engine='openpyxl')
        return xl.sheet_names
    except Exception:
        return []
 
 
# ─── Lancement ────────────────────────────────────────────────────────────────
# ═══════════════════════════════════════════════════════════════════════════
# Charger le cache Drive existant AU DEMARRAGE (avant toute action utilisateur)
# Sans ceci, chaque fonction de Gestion (Associer/Renommer) pense qu'aucun
# fichier n'a jamais ete uploade -> doublons sur Drive + "introuvable dans
# le cache" meme pour des fichiers deja synchronises.
# ═══════════════════════════════════════════════════════════════════════════
if os.path.exists(CACHE_FILE):
    try:
        with open(CACHE_FILE, 'r', encoding='utf-8') as _f:
            link_cache = json.load(_f)
        build_pdf_links_from_cache()
    except Exception:
        link_cache = {}

if __name__ == '__main__':
    eel.start('index.html', size=(800, 600), port=0)  # port=0 = port libre automatique


@eel.expose
def get_system_info():
    """Retourne RAM et espace disque du PC."""
    try:
        import psutil
        ram  = psutil.virtual_memory()
        disk = psutil.disk_usage(APP_DIR)
        return {
            'ram_used' : round(ram.used   / 1024**3, 1),
            'ram_total': round(ram.total  / 1024**3, 1),
            'disk_free': round(disk.free  / 1024**3, 1),
            'disk_total':round(disk.total / 1024**3, 1),
        }
    except Exception:
        return {'ram_used':0,'ram_total':0,'disk_free':0,'disk_total':0}


@eel.expose
def get_employees():
    """Retourne la liste des employés avec index, feuille, nom, numéro, statut."""
    if not EXCEL_FILE or not os.path.exists(EXCEL_FILE):
        return []
    try:
        sheets = pd.read_excel(EXCEL_FILE, sheet_name=None, engine='openpyxl', dtype={'Telephone': str})
        employees = []
        for sheet, df in sheets.items():
            nom_col = find_nom_column(df)
            for idx, row in df.iterrows():
                nom = str(row.get(nom_col, '') or '').strip()
                num = str(row.get('Telephone', '') or '').strip()
                stat = str(row.get('statut', '') or '').strip()
                if nom:
                    employees.append({
                        'sheet': sheet,
                        'index': idx,
                        'nom'  : nom,
                        'numero': num,
                        'statut': stat
                    })
        return employees
    except Exception:
        return []
# Build 20260511_132707


# ═══════════════════════════════════════════════════════════════════════════
# FORCER EXPOSITION EEL POUR PYINSTALLER
# ═══════════════════════════════════════════════════════════════════════════
eel._exposed_functions.update({
    'choose_excel_file': choose_excel_file,
    'launch_process': launch_process,
    'get_failed_entries': get_failed_entries,
    'retry_send': retry_send,
    'delete_excel_row': delete_excel_row,
    'list_excel_sheets': list_excel_sheets,
    'correct_excel_num': correct_excel_num,
    'add_excel_row': add_excel_row,
    'map_pdf_entry': map_pdf_entry,
    'rename_local_pdf_only': rename_local_pdf_only,
    'list_pdfs': list_pdfs,
    'check_chromedriver_update': check_chromedriver_update,
    'update_chromedriver': update_chromedriver,
    'get_system_info': get_system_info,
    'get_employees': get_employees,
    'list_images': list_images,
    'list_documents': list_documents,
    'list_audios': list_audios,
    'rename_file_by_type': rename_file_by_type,
    'map_file_entry': map_file_entry
})


