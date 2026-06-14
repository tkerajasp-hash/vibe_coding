"""
╔══════════════════════════════════════════════════════════════════════════════╗
║            SALARY SCRAPER — Data, Finance & Tech (France)                  ║
║   Sources  : Indeed · LinkedIn · Hellowork                                 ║
║   Output   : fichier Excel avec boxplots intégrés                           ║
╠══════════════════════════════════════════════════════════════════════════════╣
║  INSTALLATION (une seule fois) :                                            ║
║    pip install python-jobspy pandas openpyxl matplotlib                     ║
║    pip install undetected-chromedriver selenium                             ║
║                                                                             ║
║  LANCEMENT :   python salary_scraper.py                                     ║
║  REBUILD   :   python salary_scraper.py --rebuild chemin/vers/fichier.xlsx ║
║                                                                             ║
║  CONFIGURATION : tout est dans le bloc CONFIG dans main() en bas du fichier║
╚══════════════════════════════════════════════════════════════════════════════╝
"""

import io, json, logging, os, re, subprocess, sys, time, random
from datetime import datetime
from typing import Optional

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from urllib.parse import quote as _url_quote

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S")
log = logging.getLogger(__name__)


# ══════════════════════════════════════════════════════════════════════════════
# CATALOGUE COMPLET DES DOMAINES ET MÉTIERS
# ══════════════════════════════════════════════════════════════════════════════

ALL_DOMAINS = {
    "Data": {
        "color": "1565C0",
        "jobs": {
            "Data Analyst":         ["data analyst", "analyste données"],
            "Data Scientist":       ["data scientist"],
            "Data Engineer":        ["data engineer", "ingénieur data"],
            "Data Architect":       ["data architect", "architecte data"],
            "ML / AI Engineer":     ["machine learning engineer", "AI engineer", "MLOps"],
            "BI Developer":         ["power bi developer", "business intelligence developer"],
            "Data Manager":         ["data manager", "data governance"],
            "Analytics Engineer":   ["analytics engineer", "dbt developer"],
            "Data Product Manager": ["data product manager"],
        },
    },
    "Finance": {
        "color": "2E7D32",
        "jobs": {
            "Quant Analyst":         ["quantitative analyst", "quant developer"],
            "Risk Analyst":          ["risk analyst", "risk manager"],
            "Contrôleur de Gestion": ["contrôleur de gestion", "financial controller"],
            "Analyste Financier":    ["analyste financier", "financial analyst"],
            "Trader":                ["trader", "sales trader"],
            "Actuaire":              ["actuaire", "actuary"],
            "Compliance / AML":      ["compliance officer", "AML analyst"],
            "Analyste Crédit":       ["credit analyst", "analyste crédit"],
        },
    },
    "Tech / IT": {
        "color": "E65100",
        "jobs": {
            "Développeur Backend":   ["backend developer", "développeur backend"],
            "Développeur Frontend":  ["frontend developer", "développeur frontend"],
            "Développeur Fullstack": ["fullstack developer", "développeur fullstack"],
            "DevOps / SRE":          ["devops engineer", "SRE", "platform engineer"],
            "Cloud Engineer":        ["cloud engineer", "AWS architect"],
            "Cybersécurité":         ["cybersecurity analyst", "pentester"],
            "Product Manager":       ["product manager", "product owner"],
            "QA / Test Engineer":    ["QA engineer", "test engineer"],
        },
    },
    "Conseil / Strategy": {
        "color": "6A1B9A",
        "jobs": {
            "Consultant Strategy":   ["strategy consultant", "management consultant"],
            "Consultant Data":       ["data consultant", "consultant BI"],
            "Chef de Projet":        ["project manager", "chef de projet"],
            "Business Analyst":      ["business analyst", "analyste métier"],
        },
    },
}


# ══════════════════════════════════════════════════════════════════════════════
# CONVERSION SALAIRES — VERSION CORRIGÉE
# ══════════════════════════════════════════════════════════════════════════════

def _detect_interval(text: str) -> str:
    """
    Détecte la périodicité d'un salaire depuis son texte brut.
    Retourne : 'hourly' | 'daily' | 'monthly' | 'yearly'
    Ordre : du plus spécifique au plus général.
    """
    c = str(text).lower().replace("\u202f", "").replace("\xa0", "").replace(" ", "")
    if any(k in c for k in ["/h", "/heure", "horaire", "hourly", "parheure"]):
        return "hourly"
    if any(k in c for k in ["/j", "/jour", "journalier", "daily", "/day", "perjour",
                              "€/j", "€/jour", "/an\u00e9e"]):  # protection: /journée ≠ /jour
        # Vérifier que ce n'est pas "/journée" (= daily OK)
        return "daily"
    if any(k in c for k in ["/mois", "mensuel", "monthly", "parmoismois", "/month",
                              "€/mois", "parmois"]):
        return "monthly"
    # Par défaut : annuel
    return "yearly"


def _annualize(value: float, interval: str) -> float:
    """Convertit un salaire vers une base annuelle brute (€/an)."""
    if interval == "hourly":
        return value * 1820    # 35h × 52 semaines
    if interval == "daily":
        return value * 218     # ~218 jours travaillés/an (convention FR)
    if interval == "monthly":
        return value * 12
    return value               # yearly


def _extract_salary(row: pd.Series, annual_min: float, annual_max: float) -> Optional[float]:
    """
    Extrait un salaire annuel moyen depuis une ligne jobspy.
    Colonnes possibles : min_amount, max_amount, interval, salary (texte brut).
    Gère correctement horaire / journalier / mensuel / annuel.
    """
    s_min = row.get("min_amount")
    s_max = row.get("max_amount")
    interval_raw = str(row.get("interval", "") or "").lower().strip()

    # Mapper l'interval jobspy → notre nomenclature
    if "hour" in interval_raw:
        interval = "hourly"
    elif "day" in interval_raw or "daily" in interval_raw:
        interval = "daily"
    elif "week" in interval_raw:
        # jobspy retourne parfois weekly — on convertit en annuel directement
        def safe_ann_week(v): return float(v) * 52
    elif "month" in interval_raw:
        interval = "monthly"
    else:
        interval = "yearly"

    def safe_ann(v):
        if "week" in interval_raw:
            return float(v) * 52
        return _annualize(float(v), interval)

    if pd.notna(s_min) and pd.notna(s_max) and float(s_min) > 0 and float(s_max) > 0:
        avg = (safe_ann(s_min) + safe_ann(s_max)) / 2
        if annual_min <= avg <= annual_max:
            return avg
    elif pd.notna(s_min) and float(s_min) > 0:
        avg = safe_ann(s_min)
        if annual_min <= avg <= annual_max:
            return avg
    elif pd.notna(s_max) and float(s_max) > 0:
        avg = safe_ann(s_max)
        if annual_min <= avg <= annual_max:
            return avg

    # Fallback : champ texte "salary"
    raw = str(row.get("salary", "") or "")
    if raw and raw != "nan":
        return _parse_salary_text(raw, annual_min, annual_max)
    return None


def _parse_salary_text(text: str, annual_min: float, annual_max: float) -> Optional[float]:
    """
    Parse une fourchette texte et annualise correctement.
    Exemples : '40k–55k€/an', '3 500€/mois', '450€/jour', '22 €K/an',
               '43 000 - 48 000 € / an', '450 - 530 € / jour'
    """
    if not text or str(text).lower() in ("nan", "none", ""):
        return None

    original = str(text)
    interval = _detect_interval(original)

    # Normaliser
    clean = (original
             .replace("\u202f", "").replace("\xa0", "").replace("\u00a0", "")
             .replace(",", ".").replace(" ", "").lower())

    # Gérer "22€K/an" ou "22k€" → multiplier par 1000
    clean = re.sub(r"(\d+(?:\.\d+)?)€k", lambda m: str(float(m.group(1)) * 1000), clean)
    clean = re.sub(r"(\d+(?:\.\d+)?)k€", lambda m: str(float(m.group(1)) * 1000), clean)
    # Gérer "45k" isolé
    clean = re.sub(r"(\d+(?:\.\d+)?)k\b", lambda m: str(float(m.group(1)) * 1000), clean)

    # Extraire les nombres
    nums_raw = [float(n) for n in re.findall(r"\d+(?:\.\d+)?", clean)]

    if not nums_raw:
        return None

    # Filtrer les nombres parasites (ex: "2026", "35h", années...)
    # On garde ceux qui, une fois annualisés, tombent dans la fourchette
    annualized = []
    for v in nums_raw:
        # Ignorer les petits nombres qui ne peuvent pas être des salaires
        # même après annualisation (ex: "35" heures, "12" mois dans le texte)
        a = _annualize(v, interval)
        if annual_min <= a <= annual_max:
            annualized.append(a)

    if not annualized:
        return None
    if len(annualized) == 1:
        return annualized[0]
    return (min(annualized) + max(annualized)) / 2



# ══════════════════════════════════════════════════════════════════════════════
# SCRAPER LINKEDIN — undetected-chromedriver (Selenium)
# ══════════════════════════════════════════════════════════════════════════════

def scrape_linkedin_selenium(domain, job_title, queries, max_results, annual_min, annual_max,
                              delay, headless=True, browser_version=None, login_timeout_sec=600,
                              existing_driver=None):
    try:
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.common.exceptions import TimeoutException
    except ImportError:
        log.warning("  undetected-chromedriver non installé -> LinkedIn ignoré")
        return []

    records = []
    owns_driver = existing_driver is None
    driver = existing_driver
    try:
        if owns_driver:
            driver = _get_browser(headless, browser_version=browser_version)
            LI_BASE = "https://www.linkedin.com"
            LI_LOGIN_URL = "https://www.linkedin.com/login"
            LI_LOGGED_IN = "div.global-nav__me, img.global-nav__me-photo, a[href*='/feed/']"
            if not (_load_cookies(driver, "linkedin", LI_BASE) and _is_logged_in(driver, LI_LOGGED_IN)):
                _manual_login(driver, "LinkedIn", LI_LOGIN_URL, LI_LOGGED_IN, login_timeout_sec)
            else:
                log.info("    Session LinkedIn restaurée depuis les cookies OK")

        wait = WebDriverWait(driver, 25)
        driver.get("https://www.linkedin.com/jobs/")
        time.sleep(random.uniform(2, 3))

        for query in queries:
            log.info(f"    [LinkedIn/Selenium] '{query}'…")
            collected = 0
            start = 0
            while collected < max_results:
                url = (f"https://www.linkedin.com/jobs/search/?keywords={_url_quote(query)}"
                       f"&location=France&f_TPR=r2592000&start={start}")
                driver.get(url)
                time.sleep(random.uniform(3, 5))
                CARD_SEL = "li[data-occludable-job-id]"
                try:
                    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, CARD_SEL)))
                except TimeoutException:
                    log.warning(f"    LinkedIn timeout — {driver.title[:60]}")
                    break
                cards = driver.find_elements(By.CSS_SELECTOR, CARD_SEL)
                if not cards:
                    break
                page_kept = 0
                for card in cards:
                    try:
                        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", card)
                        time.sleep(0.3)
                        driver.execute_script("arguments[0].click();", card)
                        time.sleep(random.uniform(2, 3))
                        raw_salary = ""
                        SAL_SELS = [
                            ".job-details-jobs-unified-top-card__job-insight span",
                            ".jobs-unified-top-card__job-insight span",
                            "span.jobs-unified-top-card__salary-info",
                            "div.job-card-container__job-insight-text",
                            "div.job-card-list__insight span",
                            "div[class*='salary']", "span[class*='salary']", "span",
                        ]
                        for sel in SAL_SELS:
                            try:
                                els = driver.find_elements(By.CSS_SELECTOR, sel)
                                for el in els:
                                    txt = el.text.strip()
                                    if txt and any(x in txt for x in ["€", "K/an", "k/an"]) and len(txt) < 60:
                                        if any(skip in txt.lower() for skip in ["premium","essayer","voir","postuler","offres"]):
                                            continue
                                        raw_salary = txt
                                        break
                                if raw_salary:
                                    break
                            except Exception:
                                continue
                        if not raw_salary:
                            continue
                        raw_norm = raw_salary.replace("€K/an", "000 €/an").replace("€k/an", "000 €/an")
                        s_avg = _parse_salary_text(raw_norm, annual_min, annual_max)
                        if s_avg is None:
                            continue
                        def _safe_li(sel, attr=None):
                            try:
                                el = card.find_element(By.CSS_SELECTOR, sel)
                                return el.get_attribute(attr) if attr else el.text.strip()
                            except Exception:
                                return ""
                        company  = _safe_li(".job-card-container__company-name, span.job-card-container__primary-description")
                        location = _safe_li(".job-card-container__metadata-item")
                        job_url  = _safe_li("a.job-card-container__link, a[data-tracking-control-name]", "href") or driver.current_url
                        records.append({
                            "Domaine": domain, "Métier": job_title, "Source": "LinkedIn",
                            "Entreprise": company, "Localisation": location, "Contrat": "",
                            "Salaire Min (€/an)": round(s_avg), "Salaire Max (€/an)": round(s_avg),
                            "Salaire Moyen (€/an)": round(s_avg), "Salaire brut original": raw_salary,
                            "URL": job_url, "Scraped at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "Annonces visitées": None,
                        })
                        page_kept += 1
                        collected += 1
                        if collected >= max_results:
                            break
                    except Exception as e:
                        log.debug(f"    Carte LinkedIn ignorée : {e}")
                log.info(f"      -> page start={start} : {page_kept} salaires (/{len(cards)} cartes)")
                if page_kept == 0 or len(cards) < 5:
                    break
                start += 25
                time.sleep(random.uniform(*delay))
    except Exception as e:
        log.error(f"  LinkedIn Selenium ERREUR : {e}")
    finally:
        if owns_driver and driver:
            try: driver.quit()
            except Exception: pass
    log.info(f"  LinkedIn Selenium : {len(records)} salaires collectés")
    return records


# ══════════════════════════════════════════════════════════════════════════════
# SCRAPER HELLOWORK — Selenium
# ══════════════════════════════════════════════════════════════════════════════

def _detect_browser_version(binary_path):
    try:
        result = subprocess.run([binary_path, "--version"], capture_output=True, text=True, timeout=5)
        output = result.stdout.strip() or result.stderr.strip()
        match = re.search(r"(\d+)\.\d+\.\d+", output)
        if match:
            version = int(match.group(1))
            log.info(f"    Version détectée : {version} ({output})")
            return version
    except Exception as e:
        log.warning(f"    Impossible de détecter la version : {e}")
    return None


def _ensure_chromedriver(version):
    import urllib.request, zipfile, platform, shutil, stat
    system = platform.system()
    if system == "Darwin":
        cache_dir = os.path.join(os.path.expanduser("~"), "Library", "Application Support", "undetected_chromedriver")
    elif system == "Windows":
        cache_dir = os.path.join(os.path.expandvars("%APPDATA%"), "undetected_chromedriver")
    else:
        cache_dir = os.path.join(os.path.expanduser("~"), ".local", "share", "undetected_chromedriver")
    os.makedirs(cache_dir, exist_ok=True)
    driver_name = "undetected_chromedriver.exe" if system == "Windows" else "undetected_chromedriver"
    driver_path = os.path.join(cache_dir, driver_name)
    machine = platform.machine().lower()
    if system == "Darwin":
        try:
            rosetta = subprocess.run(["sysctl", "-n", "sysctl.proc_translated"], capture_output=True, text=True, timeout=3).stdout.strip()
            is_rosetta = rosetta == "1"
        except Exception:
            is_rosetta = False
        plat = "mac-arm64" if ("arm64" in machine and not is_rosetta) else "mac-x64"
    elif system == "Linux":
        plat = "linux64"
    else:
        plat = "win64" if "64" in machine else "win32"
    log.info(f"    OS: {system} | Architecture: {machine} | Plateforme chromedriver: {plat}")

    def _driver_is_valid(path, expected_version):
        if not os.path.exists(path): return False
        if system != "Windows":
            file_stat = os.stat(path)
            if not (file_stat.st_mode & stat.S_IXUSR):
                log.warning("    Chromedriver non exécutable → suppression")
                os.remove(path); return False
        try:
            result = subprocess.run([path, "--version"], capture_output=True, text=True, timeout=5)
            output = result.stdout.strip()
            match = re.search(r"(\d+)\.\d+", output)
            if match and int(match.group(1)) == expected_version:
                log.info(f"    Chromedriver v{expected_version} OK : {path}"); return True
            else:
                log.info(f"    Incompatible ({output}) → re-téléchargement"); return False
        except OSError as e:
            log.warning(f"    Chromedriver corrompu ({e}) → suppression et re-téléchargement")
            try: os.remove(path)
            except Exception: pass
            return False
        except Exception: return False

    if _driver_is_valid(driver_path, version):
        return driver_path
    log.info(f"    Téléchargement chromedriver v{version} pour {plat}...")
    try:
        api_url = "https://googlechromelabs.github.io/chrome-for-testing/known-good-versions-with-downloads.json"
        with urllib.request.urlopen(api_url, timeout=20) as resp:
            data = json.loads(resp.read())
        matching = [v for v in data["versions"]
                    if v["version"].startswith(f"{version}.") and "chromedriver" in v.get("downloads", {})]
        if not matching:
            log.warning(f"    Pas de chromedriver v{version} exact — recherche version proche...")
            all_versions = [v for v in data["versions"] if "chromedriver" in v.get("downloads", {})]
            def major(v): return int(v["version"].split(".")[0])
            matching = sorted(all_versions, key=lambda v: abs(major(v) - version))[:3]
        if not matching:
            log.error(f"    Aucun chromedriver trouvé (version {version})"); return None
        best = matching[-1]
        downloads = best["downloads"]["chromedriver"]
        dl_url = next((d["url"] for d in downloads if d["platform"] == plat), None)
        if not dl_url and plat == "mac-arm64":
            log.warning("    mac-arm64 non disponible → fallback mac-x64")
            dl_url = next((d["url"] for d in downloads if d["platform"] == "mac-x64"), None)
        if not dl_url:
            log.error(f"    Pas de téléchargement pour {plat}"); return None
        log.info(f"    Version : {best['version']} | URL : {dl_url}")
        zip_path = os.path.join(cache_dir, "chromedriver_tmp.zip")
        urllib.request.urlretrieve(dl_url, zip_path)
        try:
            with zipfile.ZipFile(zip_path, "r") as zf:
                names = zf.namelist()
                log.info(f"    Contenu zip : {names}")
                driver_members = [m for m in names if m.endswith("chromedriver") or m.endswith("chromedriver.exe")]
                if not driver_members:
                    log.error("    Chromedriver non trouvé dans le zip"); return None
                zf.extract(driver_members[0], cache_dir)
                import shutil as _shutil
                _shutil.move(os.path.join(cache_dir, driver_members[0]), driver_path)
        except zipfile.BadZipFile:
            log.error("    Zip corrompu"); return None
        finally:
            try: os.remove(zip_path)
            except Exception: pass
        for tmp in [f"chromedriver-{plat}", "chromedriver-mac-arm64", "chromedriver-mac-x64"]:
            tmp_dir = os.path.join(cache_dir, tmp)
            if os.path.isdir(tmp_dir):
                import shutil as _s; _s.rmtree(tmp_dir, ignore_errors=True)
        if system != "Windows":
            os.chmod(driver_path, 0o755)
        if _driver_is_valid(driver_path, version):
            log.info(f"    Chromedriver v{version} installé avec succès"); return driver_path
        else:
            log.error("    Validation échouée après installation"); return None
    except Exception as e:
        log.error(f"    Echec téléchargement chromedriver : {e}"); return None


def _cookies_path(site):
    cache_dir = os.path.join(os.path.expanduser("~"), ".salary_scraper_cookies")
    os.makedirs(cache_dir, exist_ok=True)
    return os.path.join(cache_dir, f"{site}_cookies.json")

def _save_cookies(driver, site):
    try:
        cookies = driver.get_cookies()
        with open(_cookies_path(site), "w") as f:
            json.dump(cookies, f)
        log.info(f"    Cookies {site} sauvegardés ({len(cookies)} cookies)")
    except Exception as e:
        log.warning(f"    Impossible de sauvegarder les cookies {site} : {e}")

def _load_cookies(driver, site, base_url):
    path = _cookies_path(site)
    if not os.path.exists(path): return False
    try:
        driver.get(base_url)
        time.sleep(2)
        with open(path) as f:
            cookies = json.load(f)
        for cookie in cookies:
            cookie.pop("sameSite", None); cookie.pop("expiry", None)
            try: driver.add_cookie(cookie)
            except Exception: pass
        driver.refresh(); time.sleep(2)
        log.info(f"    Cookies {site} chargés ({len(cookies)} cookies)")
        return True
    except Exception as e:
        log.warning(f"    Impossible de charger les cookies {site} : {e}")
        return False

def _is_logged_in(driver, logged_in_indicator):
    try:
        current_url = driver.current_url.lower()
        if "linkedin.com" in current_url:
            if any(x in current_url for x in ["/login", "/authwall", "/signup", "/checkpoint"]):
                return False
            if any(x in current_url for x in ["/feed", "/jobs", "/mynetwork", "/messaging"]):
                return True
        if "hellowork.com" in current_url:
            if "connexion" in current_url: return False
            if "mon-compte" in current_url: return True
        from selenium.webdriver.common.by import By
        driver.find_element(By.CSS_SELECTOR, logged_in_indicator)
        return True
    except Exception:
        return False

def _manual_login(driver, site, login_url, logged_in_indicator, login_timeout_sec=600):
    sep = "=" * 60
    log.info(f"\n{sep}")
    log.info(f"  Connexion {site} requise")
    log.info(f"  Le navigateur est ouvert — connectez-vous manuellement.")
    log.info(f"  Le script reprendra automatiquement après la connexion.")
    log.info(f"  (Timeout : {login_timeout_sec}s)")
    log.info(f"{sep}\n")
    driver.get(login_url)
    time.sleep(2)
    for i in range(login_timeout_sec):
        time.sleep(1)
        try:
            if _is_logged_in(driver, logged_in_indicator):
                log.info(f"  Connexion {site} détectée ! (après {i+1}s)")
                time.sleep(2)
                _save_cookies(driver, site.lower())
                return True
        except Exception: pass
        if i > 0 and i % 30 == 0:
            try: log.info(f"  En attente... URL actuelle : {driver.current_url[:80]}")
            except Exception: pass
    log.warning(f"  Timeout {site} — détection automatique échouée")
    try: log.warning(f"  URL finale : {driver.current_url[:80]}")
    except Exception: pass
    _save_cookies(driver, site.lower())
    return False

def _get_browser(headless, browser_version=None, use_profile=False):
    import undetected_chromedriver as uc
    import platform
    BROWSER_PATHS = [
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/usr/bin/google-chrome", "/usr/bin/brave-browser", "/usr/bin/chromium-browser",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe",
    ]
    options = uc.ChromeOptions()
    if headless: options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--lang=fr-FR")
    options.add_argument("--user-agent=Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
    detected_version = browser_version
    for p in BROWSER_PATHS:
        if os.path.exists(p):
            options.binary_location = p
            log.info(f"    Navigateur : {p}")
            if detected_version is None:
                detected_version = _detect_browser_version(p)
            break
    if use_profile:
        scraper_profile = os.path.join(os.path.expanduser("~"), ".salary_scraper_profile")
        os.makedirs(scraper_profile, exist_ok=True)
        options.add_argument(f"--user-data-dir={scraper_profile}")
        log.info(f"    Profil scraper dédié : {scraper_profile}")
    if detected_version:
        log.info(f"    Utilisation version_main={detected_version}")
    try:
        return uc.Chrome(options=options, version_main=detected_version)
    except Exception as e:
        log.warning(f"    Echec driver ({type(e).__name__}: {str(e)[:80]}) → nouvel essai sans profil")
        options2 = uc.ChromeOptions()
        if headless: options2.add_argument("--headless=new")
        options2.add_argument("--no-sandbox")
        options2.add_argument("--disable-dev-shm-usage")
        options2.add_argument("--window-size=1920,1080")
        options2.add_argument("--lang=fr-FR")
        for p in BROWSER_PATHS:
            if os.path.exists(p):
                options2.binary_location = p; break
        return uc.Chrome(options=options2, version_main=detected_version)


def scrape_hellowork_selenium(domain, job_title, queries, max_results, annual_min, annual_max,
                               delay, headless=True, browser_version=None, login_timeout_sec=600,
                               existing_driver=None):
    try:
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        from selenium.common.exceptions import TimeoutException
    except ImportError:
        log.warning("  undetected-chromedriver non installé -> Hellowork ignoré"); return []

    records = []
    owns_driver = existing_driver is None
    driver = existing_driver
    try:
        if owns_driver:
            driver = _get_browser(headless, browser_version=browser_version)
            HW_BASE = "https://www.hellowork.com"
            HW_LOGGED_IN = "a[href*='mon-compte'], div[class*='UserMenu'], span[class*='avatar']"
            if _load_cookies(driver, "hellowork", HW_BASE) and _is_logged_in(driver, HW_LOGGED_IN):
                log.info("    Session Hellowork restaurée depuis les cookies OK")
            else:
                driver.get(HW_BASE)
                time.sleep(random.uniform(2, 3))
                for ck_sel in ["button#didomi-notice-agree-button", "button[id*='accept']",
                                "button[class*='accept']", "button[aria-label*='Accepter']"]:
                    try:
                        driver.find_element(By.CSS_SELECTOR, ck_sel).click()
                        log.info("    Cookies RGPD Hellowork acceptés")
                        time.sleep(1); _save_cookies(driver, "hellowork"); break
                    except Exception: pass

        wait = WebDriverWait(driver, 25)
        SAL_SEL = "div.tw-readonly"

        for query in queries:
            log.info(f"    [Hellowork/Selenium] '{query}'…")
            collected = 0
            page = 1
            while collected < max_results:
                url = f"https://www.hellowork.com/fr-fr/emploi/recherche.html?k={_url_quote(query)}&l=France&p={page}"
                driver.get(url)
                time.sleep(random.uniform(3, 5))
                try:
                    wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, SAL_SEL)))
                except TimeoutException:
                    log.warning(f"    Hellowork timeout page {page} — {driver.title[:60]}"); break
                sal_elements = [el for el in driver.find_elements(By.CSS_SELECTOR, SAL_SEL) if "€" in el.text]
                if not sal_elements:
                    log.info(f"      → page {page} : 0 salaires"); break
                page_kept = 0
                for sal_el in sal_elements:
                    try:
                        raw_salary = sal_el.text.strip()
                        s_avg = _parse_salary_text(raw_salary, annual_min, annual_max)
                        if s_avg is None: continue
                        company, location, job_url = "", "", driver.current_url
                        try:
                            card = driver.execute_script("""
                                var el = arguments[0];
                                while (el && el.tagName !== 'LI' && el.tagName !== 'ARTICLE') { el = el.parentElement; }
                                return el;
                            """, sal_el)
                            if card:
                                from selenium.webdriver.common.by import By as _By
                                for t_sel in ["a[class*='title']","h3 a","h2 a","a[href*='/emploi/']"]:
                                    try: t = card.find_element(_By.CSS_SELECTOR, t_sel); job_url = t.get_attribute("href") or job_url; break
                                    except Exception: pass
                                for c_sel in ["p[class*='company']","span[class*='company']"]:
                                    try: company = card.find_element(_By.CSS_SELECTOR, c_sel).text.strip(); break
                                    except Exception: pass
                                for l_sel in ["p[class*='location']","span[class*='location']"]:
                                    try: location = card.find_element(_By.CSS_SELECTOR, l_sel).text.strip(); break
                                    except Exception: pass
                        except Exception: pass
                        if job_url.startswith("/"): job_url = "https://www.hellowork.com" + job_url
                        # Extraire min/max depuis le texte brut
                        nums = []
                        for n in re.findall(r"[\d\s]{4,}", raw_salary):
                            try:
                                v = float(n.replace(" ", "").replace("\u202f", ""))
                                if v > 1000: nums.append(v)
                            except Exception: pass
                        s_min = min(nums) if nums else s_avg
                        s_max = max(nums) if nums else s_avg
                        records.append({
                            "Domaine": domain, "Métier": job_title, "Source": "Hellowork",
                            "Entreprise": company, "Localisation": location, "Contrat": "",
                            "Salaire Min (€/an)": round(s_min), "Salaire Max (€/an)": round(s_max),
                            "Salaire Moyen (€/an)": round(s_avg), "Salaire brut original": raw_salary,
                            "URL": job_url, "Scraped at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                            "Annonces visitées": None,
                        })
                        page_kept += 1; collected += 1
                        if collected >= max_results: break
                    except Exception as e: log.debug(f"    Hellowork élément ignoré : {e}")
                log.info(f"      → page {page} : {page_kept} salaires (/{len(sal_elements)} affichés)")
                if page_kept == 0: break
                page += 1; time.sleep(random.uniform(*delay))
    except Exception as e:
        log.error(f"  Hellowork Selenium ERREUR : {e}")
    finally:
        if owns_driver and driver:
            try: driver.quit()
            except Exception: pass
    log.info(f"  Hellowork Selenium : {len(records)} salaires collectés")
    return records


# ══════════════════════════════════════════════════════════════════════════════
# SCRAPER JOBSPY (Indeed + autres)
# ══════════════════════════════════════════════════════════════════════════════

def scrape_jobs(domain, job_title, queries, sources, max_results, country, annual_min, annual_max, delay):
    try:
        from jobspy import scrape_jobs as _jobspy
    except ImportError:
        raise ImportError("jobspy non installé. Lancez : pip install python-jobspy")

    records = []
    for query in queries:
        try:
            log.info(f"    [{', '.join(sources)}] '{query}'…")
            df_jobs = _jobspy(site_name=sources, search_term=query, location=country,
                              results_wanted=max_results, country_indeed=country,
                              description_format="markdown", verbose=0)
            if df_jobs is None or len(df_jobs) == 0:
                log.info("      → 0 résultat"); continue

            total_seen = len(df_jobs)
            kept = 0
            for _, row in df_jobs.iterrows():
                s_avg = _extract_salary(row, annual_min, annual_max)
                if s_avg is None: continue

                s_min_raw = row.get("min_amount")
                s_max_raw = row.get("max_amount")
                interval_raw = str(row.get("interval", "") or "").lower()

                # Annualiser min/max avec la même logique corrigée
                def _ann_raw(v):
                    if "hour" in interval_raw: return float(v) * 1820
                    if "day" in interval_raw: return float(v) * 218
                    if "week" in interval_raw: return float(v) * 52
                    if "month" in interval_raw: return float(v) * 12
                    return float(v)

                s_min = _ann_raw(s_min_raw) if pd.notna(s_min_raw) and s_min_raw else s_avg
                s_max = _ann_raw(s_max_raw) if pd.notna(s_max_raw) and s_max_raw else s_avg

                records.append({
                    "Domaine": domain, "Métier": job_title,
                    "Source": str(row.get("site", "")).capitalize(),
                    "Entreprise": str(row.get("company", "") or ""),
                    "Localisation": str(row.get("location", "") or ""),
                    "Contrat": str(row.get("job_type", "") or ""),
                    "Salaire Min (€/an)": round(s_min),
                    "Salaire Max (€/an)": round(s_max),
                    "Salaire Moyen (€/an)": round(s_avg),
                    "Salaire brut original": f"{int(s_min_raw or 0)}–{int(s_max_raw or 0)} ({interval_raw})",
                    "URL": str(row.get("job_url", "") or ""),
                    "Scraped at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                    "Annonces visitées": total_seen,
                })
                kept += 1

            pct = round(kept / total_seen * 100) if total_seen else 0
            log.info(f"      → {total_seen} offres visitées, {kept} avec salaire ({pct}%)")
        except Exception as exc:
            log.error(f"      ERREUR jobspy ({query}) : {exc}")
        time.sleep(random.uniform(*delay))
    return records


def _scrape_one_job(args):
    from concurrent.futures import ThreadPoolExecutor
    domain = args["domain"]; job_title = args["job_title"]; queries = args["queries"]
    sources = args["sources"]; max_results = args["max_results"]; country = args["country"]
    annual_min = args["annual_min"]; annual_max = args["annual_max"]; delay = args["delay"]
    use_li = args["use_linkedin_selenium"]; li_headless = args["linkedin_headless"]
    li_max = args["linkedin_max_results"]; use_hw = args["use_hellowork_selenium"]
    hw_headless = args["hellowork_headless"]; hw_max = args["hellowork_max_results"]
    browser_version = args.get("browser_version"); login_timeout = args.get("login_timeout_sec", 600)
    li_driver = args.get("li_driver"); hw_driver = args.get("hw_driver")
    results = []; counts = {}
    JOBSPY_VALID = {"indeed", "glassdoor", "zip_recruiter", "google"}
    jobspy_sources = [s for s in sources if s in JOBSPY_VALID]
    if jobspy_sources:
        with ThreadPoolExecutor(max_workers=1) as ex:
            f = ex.submit(scrape_jobs, domain=domain, job_title=job_title, queries=queries,
                          sources=jobspy_sources, max_results=max_results, country=country,
                          annual_min=annual_min, annual_max=annual_max, delay=delay)
            try: recs = f.result(); results.extend(recs); counts["Indeed"] = len(recs)
            except Exception as exc: log.error(f"  Indeed ERREUR : {exc}"); counts["Indeed"] = 0
    if use_li and li_driver is not None:
        try:
            recs = scrape_linkedin_selenium(domain=domain, job_title=job_title, queries=queries,
                max_results=li_max, annual_min=annual_min, annual_max=annual_max, delay=delay,
                headless=li_headless, browser_version=browser_version,
                login_timeout_sec=login_timeout, existing_driver=li_driver)
            results.extend(recs); counts["LinkedIn"] = len(recs)
        except Exception as exc: log.error(f"  LinkedIn ERREUR : {exc}"); counts["LinkedIn"] = 0
    if use_hw and hw_driver is not None:
        try:
            recs = scrape_hellowork_selenium(domain=domain, job_title=job_title, queries=queries,
                max_results=hw_max, annual_min=annual_min, annual_max=annual_max, delay=delay,
                headless=hw_headless, browser_version=browser_version,
                login_timeout_sec=login_timeout, existing_driver=hw_driver)
            results.extend(recs); counts["Hellowork"] = len(recs)
        except Exception as exc: log.error(f"  Hellowork ERREUR : {exc}"); counts["Hellowork"] = 0
    parts = "  |  ".join(f"{k}: {v}" for k, v in counts.items())
    log.info(f"  -> {sum(counts.values())} total  [{parts}]  pour {job_title}")
    return results


def run_scraping(selected_domains, sources, max_results_per_query, max_queries_per_job,
                 country, annual_min, annual_max, delay, use_linkedin_selenium=False,
                 linkedin_headless=True, linkedin_max_results=30, use_hellowork_selenium=False,
                 hellowork_headless=True, hellowork_max_results=40, browser_version=None,
                 login_timeout_sec=600, use_browser_profile=True):
    all_records = []; total = sum(len(v["jobs"]) for v in selected_domains.values()); done = 0
    li_driver = None; hw_driver = None
    try:
        if use_linkedin_selenium:
            log.info("\nInitialisation driver LinkedIn (une seule connexion pour tous les métiers)...")
            li_driver = _get_browser(linkedin_headless, browser_version=browser_version, use_profile=use_browser_profile)
            from selenium.webdriver.common.by import By as _By2
            LI_BASE = "https://www.linkedin.com"; LI_LOGIN_URL = "https://www.linkedin.com/login"
            LI_LOGGED_IN = "div.global-nav__me, img.global-nav__me-photo, a[href*='/feed/']"
            if _load_cookies(li_driver, "linkedin", LI_BASE) and _is_logged_in(li_driver, LI_LOGGED_IN):
                log.info("    Session LinkedIn restaurée depuis les cookies OK")
            else:
                _manual_login(li_driver, "LinkedIn", LI_LOGIN_URL, LI_LOGGED_IN, login_timeout_sec)
            li_driver.get("https://www.linkedin.com/jobs/")
        if use_hellowork_selenium:
            log.info("\nInitialisation driver Hellowork...")
            hw_driver = _get_browser(hellowork_headless, browser_version=browser_version, use_profile=use_browser_profile)
            from selenium.webdriver.common.by import By as _By3
            HW_BASE = "https://www.hellowork.com"
            HW_LOGGED_IN = "a[href*='mon-compte'], div[class*='UserMenu']"
            if _load_cookies(hw_driver, "hellowork", HW_BASE) and _is_logged_in(hw_driver, HW_LOGGED_IN):
                log.info("    Session Hellowork restaurée depuis les cookies OK")
            else:
                hw_driver.get(HW_BASE); time.sleep(3)
                for ck_sel in ["button#didomi-notice-agree-button", "button[id*='accept']", "button[aria-label*='Accepter']"]:
                    try:
                        hw_driver.find_element(_By3.CSS_SELECTOR, ck_sel).click()
                        log.info("    Cookies RGPD Hellowork acceptés"); time.sleep(1)
                        _save_cookies(hw_driver, "hellowork"); break
                    except Exception: pass
        for domain_name, domain_info in selected_domains.items():
            for job_title, queries in domain_info["jobs"].items():
                done += 1; log.info(f"\n[{done}/{total}] {domain_name} > {job_title}")
                recs = _scrape_one_job({
                    "domain": domain_name, "job_title": job_title,
                    "queries": queries[:max_queries_per_job], "sources": sources,
                    "max_results": max_results_per_query, "country": country,
                    "annual_min": annual_min, "annual_max": annual_max, "delay": delay,
                    "use_linkedin_selenium": use_linkedin_selenium, "linkedin_headless": linkedin_headless,
                    "linkedin_max_results": linkedin_max_results,
                    "use_hellowork_selenium": use_hellowork_selenium, "hellowork_headless": hellowork_headless,
                    "hellowork_max_results": hellowork_max_results,
                    "browser_version": browser_version, "login_timeout_sec": login_timeout_sec,
                    "li_driver": li_driver, "hw_driver": hw_driver,
                })
                all_records.extend(recs)
    finally:
        if li_driver: _save_cookies(li_driver, "linkedin"); 
        if li_driver:
            try: li_driver.quit()
            except Exception: pass
        if hw_driver: _save_cookies(hw_driver, "hellowork");
        if hw_driver:
            try: hw_driver.quit()
            except Exception: pass
    return all_records


# ══════════════════════════════════════════════════════════════════════════════
# CHARTS
# ══════════════════════════════════════════════════════════════════════════════

SOURCE_COLORS = {"Indeed":"#1565C0","Glassdoor":"#6A1B9A","Linkedin":"#0A66C2",
                 "LinkedIn":"#0A66C2","Hellowork":"#00BCD4","Zip_recruiter":"#E65100"}
plt.rcParams.update({"font.family":"DejaVu Sans","axes.spines.top":False,"axes.spines.right":False})

def _fmt_k(x, _): return f"{int(x/1000)}k€" if x >= 1000 else f"{int(x)}€"
def _buf(fig):
    buf = io.BytesIO(); fig.savefig(buf, format="png", dpi=140, bbox_inches="tight")
    plt.close(fig); return buf.getvalue()

def chart_summary_bar(df):
    med = df.groupby("Domaine")["Salaire Moyen (€/an)"].median().sort_values()
    palette = {"Data":"#1565C0","Finance":"#2E7D32","Tech / IT":"#E65100","Conseil / Strategy":"#6A1B9A"}
    colors = [palette.get(d,"#607D8B") for d in med.index]
    fig, ax = plt.subplots(figsize=(9, max(3.5, len(med)*0.9+1.5)))
    bars = ax.barh(med.index, med.values, color=colors, alpha=0.82, height=0.55)
    ax.bar_label(bars, labels=[f"{int(v/1000)}k€" for v in med.values], padding=6, fontsize=11, fontweight="bold")
    ax.xaxis.set_major_formatter(plt.FuncFormatter(_fmt_k))
    ax.set_xlabel("Salaire annuel médian brut", fontsize=10)
    ax.set_title("Salaire médian par domaine", fontsize=13, fontweight="bold", pad=10)
    ax.grid(axis="x", linestyle="--", alpha=0.35); plt.tight_layout(); return _buf(fig)

def chart_domain_boxplot(df, domain, hex_color):
    sub = df[df["Domaine"] == domain]
    jobs = (sub.groupby("Métier")["Salaire Moyen (€/an)"].median().sort_values().index.tolist())
    if not jobs: return None
    fig, ax = plt.subplots(figsize=(13, max(4, len(jobs)*0.7+2.5)))
    data = [sub[sub["Métier"]==j]["Salaire Moyen (€/an)"].dropna().values for j in jobs]
    bp = ax.boxplot(data, vert=False, patch_artist=True,
                    medianprops=dict(color="white", linewidth=2.5),
                    whiskerprops=dict(color="#666"), capprops=dict(color="#666"),
                    flierprops=dict(marker="o", markerfacecolor=hex_color, alpha=0.4, markersize=4))
    for p in bp["boxes"]: p.set_facecolor(hex_color); p.set_alpha(0.72)
    ax.set_yticks(range(1, len(jobs)+1)); ax.set_yticklabels(jobs, fontsize=10)
    ax.xaxis.set_major_formatter(plt.FuncFormatter(_fmt_k))
    ax.set_xlabel("Salaire annuel brut (€)", fontsize=10)
    ax.set_title(f"Distribution salariale — {domain}", fontsize=13, fontweight="bold", pad=10)
    ax.grid(axis="x", linestyle="--", alpha=0.35)
    counts = sub.groupby("Métier")["Salaire Moyen (€/an)"].count()
    xlim_max = ax.get_xlim()[1]
    for i, j in enumerate(jobs):
        ax.text(xlim_max*0.995, i+1, f"n={counts.get(j,0)}", va="center", ha="right", fontsize=8, color="#777")
    plt.tight_layout(); return _buf(fig)

def chart_job_by_source(df, domain, job):
    sub = df[(df["Domaine"]==domain) & (df["Métier"]==job)]
    sources = sub["Source"].unique().tolist()
    if len(sources) < 1: return None
    colors = [SOURCE_COLORS.get(s, "#888") for s in sources]
    fig, ax = plt.subplots(figsize=(8, max(3.0, len(sources)*0.9+1.5)))
    data = [sub[sub["Source"]==s]["Salaire Moyen (€/an)"].dropna().values for s in sources]
    bp = ax.boxplot(data, vert=False, patch_artist=True,
                    medianprops=dict(color="white", linewidth=2),
                    whiskerprops=dict(color="#666"), capprops=dict(color="#666"),
                    flierprops=dict(marker="o", alpha=0.4, markersize=4))
    for p, c in zip(bp["boxes"], colors): p.set_facecolor(c); p.set_alpha(0.78)
    ax.set_yticks(range(1, len(sources)+1)); ax.set_yticklabels(sources, fontsize=10)
    ax.xaxis.set_major_formatter(plt.FuncFormatter(_fmt_k))
    ax.set_xlabel("Salaire annuel brut (€)", fontsize=9)
    ax.set_title(f"{job} — par source", fontsize=11, fontweight="bold")
    ax.grid(axis="x", linestyle="--", alpha=0.35); plt.tight_layout(); return _buf(fig)

def chart_coverage_by_source(df):
    pivot = df.groupby(["Source","Domaine"]).size().unstack(fill_value=0)
    if pivot.empty: return None
    palette = {"Data":"#1565C0","Finance":"#2E7D32","Tech / IT":"#E65100","Conseil / Strategy":"#6A1B9A"}
    fig, ax = plt.subplots(figsize=(11, max(4, len(pivot)*0.9+2)))
    x = range(len(pivot.index)); width = 0.7 / max(len(pivot.columns), 1)
    for i, col in enumerate(pivot.columns):
        offset = (i - len(pivot.columns)/2 + 0.5) * width
        bars = ax.bar([xi + offset for xi in x], pivot[col].values, width=width*0.9,
                      label=col, color=palette.get(col, "#607D8B"), alpha=0.82)
        ax.bar_label(bars, labels=[str(v) if v > 0 else "" for v in pivot[col].values], fontsize=8, padding=2)
    ax.set_xticks(list(x)); ax.set_xticklabels(pivot.index, rotation=15, ha="right", fontsize=10)
    ax.set_ylabel("Nombre d'offres avec salaire", fontsize=10)
    ax.set_title("Offres avec salaire par source et domaine", fontsize=12, fontweight="bold", pad=10)
    ax.legend(title="Domaine", fontsize=9, title_fontsize=9)
    ax.grid(axis="y", linestyle="--", alpha=0.35); plt.tight_layout(); return _buf(fig)

def chart_heatmap_job_source(df):
    df2 = df.rename(columns={"Métier": "Metier"})
    pivot = df2.groupby(["Metier","Source"]).size().unstack(fill_value=0)
    if pivot.empty: return None
    fig, ax = plt.subplots(figsize=(max(8, len(pivot.columns)*2.5), max(6, len(pivot)*0.5+2)))
    im = ax.imshow(pivot.values, aspect="auto", cmap="YlOrRd")
    ax.set_xticks(range(len(pivot.columns))); ax.set_yticks(range(len(pivot.index)))
    ax.set_xticklabels(pivot.columns, fontsize=10); ax.set_yticklabels(pivot.index, fontsize=9)
    for i in range(len(pivot.index)):
        for j in range(len(pivot.columns)):
            v = pivot.values[i, j]
            ax.text(j, i, str(v) if v > 0 else "0", ha="center", va="center", fontsize=9,
                    color="white" if v > pivot.values.max()*0.6 else "black")
    plt.colorbar(im, ax=ax, label="Nb offres avec salaire")
    ax.set_title("Offres avec salaire par métier et source", fontsize=12, fontweight="bold", pad=10)
    plt.tight_layout(); return _buf(fig)


# ══════════════════════════════════════════════════════════════════════════════
# EXCEL — helpers & feuilles (identiques à la version d'origine)
# ══════════════════════════════════════════════════════════════════════════════

DOMAIN_THEME = {
    "Data":              ("1565C0","E3F2FD"),
    "Finance":           ("2E7D32","E8F5E9"),
    "Tech / IT":         ("E65100","FFF3E0"),
    "Conseil / Strategy":("6A1B9A","F3E5F5"),
}
def _fill(h): return PatternFill("solid", fgColor=h.lstrip("#"))
def _fnt(bold=False, size=10, color="000000", italic=False):
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)
def _bdr():
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)
CA = Alignment(horizontal="center", vertical="center", wrap_text=True)
LA = Alignment(horizontal="left",   vertical="center", wrap_text=True)
def _hdr(ws, row, headers, bg="263238"):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=h)
        c.font=_fnt(bold=True,color="FFFFFF",size=10); c.fill=_fill(bg); c.alignment=CA; c.border=_bdr()
def _xl_img(png_bytes, w, h):
    img = XLImage(io.BytesIO(png_bytes)); img.width=w; img.height=h; return img

def _sheet_dashboard(wb, df):
    ws = wb.create_sheet("📊 Dashboard"); ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    ws.merge_cells("B2:J3"); c=ws["B2"]
    c.value="🔍  Analyse Salariale — Data, Finance & Tech (France)"
    c.font=_fnt(bold=True,size=15,color="FFFFFF"); c.fill=_fill("1A237E"); c.alignment=CA
    ws.row_dimensions[2].height=28; ws.row_dimensions[3].height=22
    ws.merge_cells("B4:J4"); s=ws["B4"]
    s.value=(f"Scraping du {datetime.now().strftime('%d/%m/%Y à %H:%M')}  ·  "
             f"Sources : {', '.join(df['Source'].unique())}  ·  {len(df)} offres avec salaire collectées")
    s.font=_fnt(italic=True,size=9,color="555555"); s.alignment=CA; ws.row_dimensions[4].height=16
    kpis=[("📋 Offres",len(df)),("🎯 Métiers",df["Métier"].nunique()),
          ("🏢 Domaines",df["Domaine"].nunique()),
          ("💶 Médiane", f"{int(df['Salaire Moyen (€/an)'].median()):,}€/an".replace(",", " "))]
    for (c1,c2),(lbl,val) in zip([("B","C"),("D","E"),("F","G"),("H","J")],kpis):
        ws.merge_cells(f"{c1}6:{c2}6"); ws.merge_cells(f"{c1}7:{c2}7")
        lc=ws[f"{c1}6"]; lc.value=lbl; lc.font=_fnt(bold=True,color="FFFFFF",size=10)
        lc.fill=_fill("283593"); lc.alignment=CA
        vc=ws[f"{c1}7"]; vc.value=val; vc.font=_fnt(bold=True,size=14,color="1A237E")
        vc.fill=_fill("E8EAF6"); vc.alignment=CA
    for r in (6,7): ws.row_dimensions[r].height=28
    ws["B9"].value="Résumé par domaine"; ws["B9"].font=_fnt(bold=True,size=11,color="1A237E")
    ws.row_dimensions[9].height=20
    _hdr(ws,10,["Domaine","Nb offres","Min (€/an)","Médiane (€/an)","Max (€/an)","Sources"],"283593")
    for c,w in zip(["B","C","D","E","F","G"],[22,10,14,16,14,40]): ws.column_dimensions[c].width=w
    row=11
    for dom in df["Domaine"].unique():
        dark,light=DOMAIN_THEME.get(dom,("333333","F5F5F5"))
        s=df[df["Domaine"]==dom]["Salaire Moyen (€/an)"].dropna()
        vals=[dom,len(s),
              f"{int(s.min()):,}€".replace(",", " ") if len(s) else "–",
              f"{int(s.median()):,}€".replace(",", " ") if len(s) else "–",
              f"{int(s.max()):,}€".replace(",", " ") if len(s) else "–",
              ", ".join(df[df["Domaine"]==dom]["Source"].unique())]
        for col,val in enumerate(vals,2):
            c=ws.cell(row=row,column=col,value=val); c.font=_fnt()
            c.fill=_fill(light if row%2==0 else "FFFFFF"); c.alignment=CA; c.border=_bdr()
        ws.row_dimensions[row].height=18; row+=1
    try:
        png = chart_summary_bar(df)
        ws.add_image(_xl_img(png,640,300),f"B{row+2}")
    except Exception as e: log.warning(f"Summary chart: {e}")

def _sheet_raw(wb, df):
    ws=wb.create_sheet("📄 Données brutes"); ws.sheet_view.showGridLines=False
    cols=["Domaine","Métier","Source","Entreprise","Localisation",
          "Salaire Min (€/an)","Salaire Max (€/an)","Salaire Moyen (€/an)",
          "Salaire brut original","Contrat","Annonces visitées","URL","Scraped at"]
    widths=[18,24,14,24,16,18,18,20,28,10,14,50,16]
    _hdr(ws,1,cols,"37474F")
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for i,(_, rec) in enumerate(df.iterrows(),2):
        _,light=DOMAIN_THEME.get(rec.get("Domaine",""),("333333","FFFFFF"))
        vals=[rec.get("Domaine",""),rec.get("Métier",""),rec.get("Source",""),
              rec.get("Entreprise",""),rec.get("Localisation",""),
              rec.get("Salaire Min (€/an)",""),rec.get("Salaire Max (€/an)",""),
              rec.get("Salaire Moyen (€/an)",""),rec.get("Salaire brut original",""),
              rec.get("Contrat",""),rec.get("Annonces visitées",""),
              rec.get("URL",""),rec.get("Scraped at","")]
        for j,v in enumerate(vals,1):
            c=ws.cell(row=i,column=j,value=v); c.font=_fnt(); c.alignment=LA; c.border=_bdr()
            if i%2==0: c.fill=_fill(light)
        ws.row_dimensions[i].height=15
    ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:{get_column_letter(len(cols))}1"

def _sheet_stats(wb, df):
    ws=wb.create_sheet("📈 Stats par métier"); ws.sheet_view.showGridLines=False
    cols=["Domaine","Métier","Nb offres","Min (€/an)","P25 (€/an)","Médiane (€/an)",
          "Moyenne (€/an)","P75 (€/an)","Max (€/an)","Sources"]
    widths=[18,26,10,14,14,15,14,14,14,35]
    _hdr(ws,1,cols,"1A237E")
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    row=2
    for dom in df["Domaine"].unique():
        dark,light=DOMAIN_THEME.get(dom,("333333","F5F5F5"))
        dom_df=df[df["Domaine"]==dom]
        for job in dom_df["Métier"].unique():
            s=dom_df[dom_df["Métier"]==job]["Salaire Moyen (€/an)"].dropna()
            if len(s)==0: continue
            vals=[dom,job,len(s),int(s.min()),int(s.quantile(0.25)),int(s.median()),
                  int(s.mean()),int(s.quantile(0.75)),int(s.max()),
                  ", ".join(dom_df[dom_df["Métier"]==job]["Source"].unique())]
            for j,v in enumerate(vals,1):
                c=ws.cell(row=row,column=j,value=v); c.font=_fnt(); c.alignment=CA; c.border=_bdr()
                if j in range(4,10): c.number_format='#,##0" €"'
                if row%2==0: c.fill=_fill(light)
            ws.row_dimensions[row].height=16; row+=1
    ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:{get_column_letter(len(cols))}1"

def _sheet_domain(wb, df, domain, jobs):
    emoji={"Data":"🔵","Finance":"🟢","Tech / IT":"🟠","Conseil / Strategy":"🟣"}.get(domain,"⚪")
    safe_title = f"{emoji} {domain}".replace("/", "-")[:31]
    ws=wb.create_sheet(safe_title); ws.sheet_view.showGridLines=False
    dark,light=DOMAIN_THEME.get(domain,("333333","EEEEEE"))
    ws.merge_cells("A1:L1"); c=ws["A1"]
    c.value=f"  {domain} — Distribution salariale"
    c.font=_fnt(bold=True,size=14,color="FFFFFF"); c.fill=_fill(dark); c.alignment=LA
    ws.row_dimensions[1].height=30
    dom_df=df[df["Domaine"]==domain]; cur=3
    try:
        png=chart_domain_boxplot(dom_df,domain,"#"+dark)
        if png:
            h=max(300,len(jobs)*60+80); ws.add_image(_xl_img(png,720,h),f"A{cur}")
            cur+=int(h/15)+4
    except Exception as e: log.warning(f"Boxplot {domain}: {e}"); cur+=20
    for job_title in jobs:
        job_df=dom_df[dom_df["Métier"]==job_title]
        if len(job_df)==0: continue
        ws.merge_cells(f"A{cur}:L{cur}"); h=ws[f"A{cur}"]
        h.value=f"  ▶  {job_title}"
        h.font=_fnt(bold=True,size=11,color="FFFFFF"); h.fill=_fill(dark); h.alignment=LA
        ws.row_dimensions[cur].height=22; cur+=1
        chart_rows=0
        try:
            png=chart_job_by_source(dom_df,domain,job_title)
            if png: ws.add_image(_xl_img(png,520,200),f"A{cur}"); chart_rows=int(200/15)+2
        except Exception: chart_rows=4
        s=job_df["Salaire Moyen (€/an)"].dropna()
        stats=[("Nb offres",len(s)),
               ("Minimum", f"{int(s.min()):,}€".replace(",", " ") if len(s) else "–"),
               ("P25",     f"{int(s.quantile(0.25)):,}€".replace(",", " ") if len(s) else "–"),
               ("Médiane", f"{int(s.median()):,}€".replace(",", " ") if len(s) else "–"),
               ("Moyenne", f"{int(s.mean()):,}€".replace(",", " ") if len(s) else "–"),
               ("P75",     f"{int(s.quantile(0.75)):,}€".replace(",", " ") if len(s) else "–"),
               ("Maximum", f"{int(s.max()):,}€".replace(",", " ") if len(s) else "–")]
        for i,(lbl,val) in enumerate(stats):
            lc=ws.cell(row=cur+i,column=11,value=lbl)
            lc.font=_fnt(bold=True); lc.fill=_fill(light); lc.alignment=LA; lc.border=_bdr()
            vc=ws.cell(row=cur+i,column=12,value=val)
            vc.font=_fnt(); vc.fill=_fill("FFFFFF"); vc.alignment=CA; vc.border=_bdr()
        cur+=max(chart_rows,len(stats)+1)+2
    for i in range(1,14): ws.column_dimensions[get_column_letter(i)].width=12
    ws.column_dimensions["A"].width=5

def _sheet_sources(wb, sources_used):
    ws=wb.create_sheet("ℹ️ Sources & Méthode"); ws.sheet_view.showGridLines=False
    for c,w in zip(["A","B","C","D"],[3,20,55,38]): ws.column_dimensions[c].width=w
    ws.merge_cells("B2:D2"); tc=ws["B2"]
    tc.value="Sources de données & Méthodologie"
    tc.font=_fnt(bold=True,size=13,color="FFFFFF"); tc.fill=_fill("37474F"); tc.alignment=CA
    ws.row_dimensions[2].height=28
    _hdr(ws,3,["Source","URL","Description"],"546E7A")
    all_src_info={
        "indeed":     ("Indeed.fr","https://fr.indeed.com","Meilleure couverture FR. Salaires estimés par Indeed (~30-50% des offres). Données provenant de l'API interne Indeed, pas toujours visibles sur la page publique."),
        "glassdoor":  ("Glassdoor.fr","https://www.glassdoor.fr","Données déclaratives anonymes + estimations."),
        "linkedin":   ("LinkedIn","https://www.linkedin.com","Large réseau pro. Salaires déclarés par l'employeur ou estimés."),
        "hellowork":  ("Hellowork","https://www.hellowork.com","Salaires déclarés par l'employeur (~40-60% des offres). Données fiables car explicitement renseignées."),
    }
    r=4
    for src_key in sources_used:
        info=all_src_info.get(src_key.lower(),(src_key,"–","Source utilisée."))
        ws.cell(r,2,info[0]).font=_fnt(bold=True)
        ws.cell(r,3,info[1]).font=_fnt(color="1565C0")
        dc=ws.cell(r,4,info[2]); dc.font=_fnt()
        dc.alignment=Alignment(wrap_text=True,vertical="top"); ws.row_dimensions[r].height=60; r+=1
    ws[f"B{r+1}"].value="Notes méthodologiques"
    ws[f"B{r+1}"].font=_fnt(bold=True,size=11,color="37474F")
    notes=[
        "• Indeed : salaires récupérés via l'API interne d'Indeed (estimations algorithmiques), pas toujours affichés sur la page publique.",
        "• LinkedIn & Hellowork : salaires déclarés explicitement par l'employeur dans l'annonce — données plus fiables.",
        "• Seules les offres mentionnant un salaire sont conservées.",
        "• Annualisation : horaire ×1820h (35h×52sem) · journalier ×218j (convention FR) · mensuel ×12.",
        "• Fourchettes (ex: 40 000–55 000€) : min, max et moyenne conservés. Aucune fourchette n'est écartée.",
        "• Filtre aberrations : < SALARY_MIN_FILTER ou > SALARY_MAX_FILTER écartés (défaut : 18 000€ / 350 000€).",
    ]
    for i,note in enumerate(notes,r+2):
        c=ws.cell(i,2,note); c.font=_fnt(); ws.row_dimensions[i].height=18

def _sheet_coverage(wb, df):
    ws = wb.create_sheet("📊 Couverture salaires"); ws.sheet_view.showGridLines = False
    ws.merge_cells("A1:L1"); c=ws["A1"]
    c.value = "Taux de couverture salariale — offres avec salaire affiché"
    c.font=_fnt(bold=True,size=13,color="FFFFFF"); c.fill=_fill("1A237E"); c.alignment=CA
    ws.row_dimensions[1].height=28
    ws["A3"].value="Par source"; ws["A3"].font=_fnt(bold=True,size=11,color="1A237E")
    _hdr(ws,4,["Source","Offres avec salaire","Offres visitées (estimé)","Taux couverture"],"283593")
    for c,w in zip(["A","B","C","D"],[16,20,24,18]): ws.column_dimensions[c].width=w
    row=5
    for src in sorted(df["Source"].unique()):
        sub=df[df["Source"]==src]; with_sal=len(sub)
        visited=sub["Annonces visitées"].dropna()
        total_vis=int(visited.max()) if len(visited)>0 and visited.max()>0 else "N/A"
        pct=f"{round(with_sal/total_vis*100)}%" if isinstance(total_vis,int) and total_vis>0 else "N/A"
        for col,val in enumerate([src,with_sal,total_vis,pct],1):
            c=ws.cell(row=row,column=col,value=val); c.font=_fnt(size=10); c.alignment=CA; c.border=_bdr()
            if row%2==0: c.fill=_fill("F5F5F5")
        row+=1
    start2=row+2; ws.cell(start2,1,"Par domaine").font=_fnt(bold=True,size=11,color="1A237E")
    _hdr(ws,start2+1,["Domaine","Offres avec salaire","% du total"],"283593")
    row=start2+2
    for dom in sorted(df["Domaine"].unique()):
        dark,light=DOMAIN_THEME.get(dom,("333333","F5F5F5"))
        sub=df[df["Domaine"]==dom]; with_sal=len(sub); total=len(df)
        pct=f"{round(with_sal/total*100)}%" if total>0 else "N/A"
        for col,val in enumerate([dom,with_sal,pct],1):
            c=ws.cell(row=row,column=col,value=val); c.font=_fnt(size=10)
            c.fill=_fill(light if row%2==0 else "FFFFFF"); c.alignment=CA; c.border=_bdr()
        row+=1
    start3=row+2; ws.cell(start3,1,"Par métier et source").font=_fnt(bold=True,size=11,color="1A237E")
    all_sources=sorted(df["Source"].unique())
    _hdr(ws,start3+1,["Domaine","Métier","Total"]+list(all_sources),"37474F")
    ws.column_dimensions["A"].width=20; ws.column_dimensions["B"].width=26; ws.column_dimensions["C"].width=10
    for i,_ in enumerate(all_sources,4): ws.column_dimensions[get_column_letter(i)].width=14
    row=start3+2
    for dom in sorted(df["Domaine"].unique()):
        dark,light=DOMAIN_THEME.get(dom,("333333","F5F5F5"))
        dom_df=df[df["Domaine"]==dom]
        for job in sorted(dom_df["Métier"].unique()):
            job_df=dom_df[dom_df["Métier"]==job]; total=len(job_df)
            row_vals=[dom,job,total]+[len(job_df[job_df["Source"]==src]) or "–" for src in all_sources]
            for col,val in enumerate(row_vals,1):
                c=ws.cell(row=row,column=col,value=val); c.font=_fnt(size=10); c.alignment=CA; c.border=_bdr()
                if row%2==0: c.fill=_fill(light)
            row+=1
    chart_row=row+2
    try:
        png=chart_coverage_by_source(df)
        if png: ws.add_image(_xl_img(png,680,320),f"A{chart_row}"); chart_row+=22
    except Exception as e: log.warning(f"chart_coverage_by_source: {e}")
    try:
        png2=chart_heatmap_job_source(df)
        if png2: ws.add_image(_xl_img(png2,680,max(300,len(df["Métier"].unique())*20+100)),f"A{chart_row}")
    except Exception as e: log.warning(f"chart_heatmap: {e}")


def build_excel(df, selected_domains, sources_used, output_path,
                include_raw=True, include_stats=True, include_domain_sheets=True, include_sources=True):
    if "Annonces visitées" not in df.columns: df["Annonces visitées"] = None
    wb=Workbook(); wb.remove(wb.active)
    log.info("  → Dashboard");         _sheet_dashboard(wb,df)
    if include_raw:   log.info("  → Données brutes");   _sheet_raw(wb,df)
    if include_stats: log.info("  → Stats par métier"); _sheet_stats(wb,df)
    log.info("  → Couverture");        _sheet_coverage(wb,df)
    if include_domain_sheets:
        for dom,info in selected_domains.items():
            log.info(f"  → Feuille {dom}"); _sheet_domain(wb,df,dom,list(info["jobs"].keys()))
    if include_sources: log.info("  → Sources"); _sheet_sources(wb,sources_used)
    wb.save(output_path)
    log.info(f"✅ Fichier sauvegardé : {output_path}")


# ══════════════════════════════════════════════════════════════════════════════
# MODE REBUILD — Reconstruire l'Excel depuis la feuille "Données brutes"
# ══════════════════════════════════════════════════════════════════════════════

def rebuild_from_excel(input_path: str, output_path: str = None):
    """
    Relit la feuille '📄 Données brutes' d'un Excel existant et
    reconstruit tous les dashboards, boxplots et graphiques.

    Usage :
        python salary_scraper.py --rebuild mon_fichier.xlsx
        python salary_scraper.py --rebuild mon_fichier.xlsx --output nouveau.xlsx
    """
    log.info(f"📂 Lecture du fichier : {input_path}")
    if not os.path.exists(input_path):
        log.error(f"Fichier introuvable : {input_path}"); return

    # Lire la feuille "Données brutes"
    try:
        xl = pd.ExcelFile(input_path)
        raw_sheet = None
        for name in xl.sheet_names:
            if "données brutes" in name.lower() or "donnees brutes" in name.lower() or "raw" in name.lower():
                raw_sheet = name; break
        if raw_sheet is None:
            log.error(f"Feuille 'Données brutes' introuvable. Feuilles disponibles : {xl.sheet_names}"); return
        log.info(f"  → Lecture feuille : '{raw_sheet}'")
        df = pd.read_excel(input_path, sheet_name=raw_sheet)
    except Exception as e:
        log.error(f"Erreur lecture Excel : {e}"); return

    # Vérifier les colonnes minimales requises
    required = ["Domaine", "Métier", "Source", "Salaire Moyen (€/an)"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        log.error(f"Colonnes manquantes : {missing}"); return

    # Nettoyer
    df["Salaire Moyen (€/an)"] = pd.to_numeric(df["Salaire Moyen (€/an)"], errors="coerce")
    df["Salaire Min (€/an)"]   = pd.to_numeric(df.get("Salaire Min (€/an)", df["Salaire Moyen (€/an)"]), errors="coerce")
    df["Salaire Max (€/an)"]   = pd.to_numeric(df.get("Salaire Max (€/an)", df["Salaire Moyen (€/an)"]), errors="coerce")
    df = df.dropna(subset=["Salaire Moyen (€/an)"])
    if "Annonces visitées" not in df.columns: df["Annonces visitées"] = None

    log.info(f"  → {len(df)} offres chargées")
    log.info(f"  → Domaines : {', '.join(df['Domaine'].unique())}")
    log.info(f"  → Sources  : {', '.join(df['Source'].unique())}")

    # Reconstruire le dict selected_domains depuis les données
    selected_domains = {}
    for dom in df["Domaine"].unique():
        if dom in ALL_DOMAINS:
            jobs_in_data = df[df["Domaine"]==dom]["Métier"].unique().tolist()
            dom_info = ALL_DOMAINS[dom]
            jobs_dict = {j: dom_info["jobs"].get(j, [j]) for j in jobs_in_data}
            selected_domains[dom] = {"color": dom_info["color"], "jobs": jobs_dict}
        else:
            jobs_in_data = df[df["Domaine"]==dom]["Métier"].unique().tolist()
            jobs_dict = {j: [j] for j in jobs_in_data}
            selected_domains[dom] = {"color": "607D8B", "jobs": jobs_dict}

    sources_used = df["Source"].str.lower().unique().tolist()

    # Fichier de sortie
    if output_path is None:
        base = os.path.splitext(input_path)[0]
        output_path = f"{base}_rebuilt_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

    log.info(f"\nGénération du fichier Excel…")
    build_excel(df=df, selected_domains=selected_domains, sources_used=sources_used,
                output_path=output_path)
    print(f"\n✅  Terminé !  →  {os.path.abspath(output_path)}\n")


# ══════════════════════════════════════════════════════════════════════════════
# CONFIGURATION & MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():

    # ── Mode REBUILD ──────────────────────────────────────────────────────────
    # Lancement : python salary_scraper.py --rebuild fichier.xlsx
    #         ou : python salary_scraper.py --rebuild fichier.xlsx --output nouveau.xlsx
    if "--rebuild" in sys.argv:
        idx = sys.argv.index("--rebuild")
        if idx + 1 >= len(sys.argv):
            print("Usage : python salary_scraper.py --rebuild <fichier.xlsx> [--output <sortie.xlsx>]")
            return
        input_file = sys.argv[idx + 1]
        output_file = None
        if "--output" in sys.argv:
            oidx = sys.argv.index("--output")
            if oidx + 1 < len(sys.argv):
                output_file = sys.argv[oidx + 1]
        rebuild_from_excel(input_file, output_file)
        return

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║                     📁  FICHIER DE SORTIE                          ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    OUTPUT_FILE_PREFIX = "salary_analysis"
    OUTPUT_DIR: Optional[str] = None

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               🌐  SOURCES À UTILISER                               ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    SOURCES = ["indeed"]

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║       🌐  NAVIGATEUR SELENIUM                                       ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    BROWSER_VERSION       = None
    CHROMEDRIVER_PLATFORM = None

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║  🍪  PROFIL SCRAPER DÉDIÉ                                          ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    USE_BROWSER_PROFILE = True

    # ── LinkedIn ──────────────────────────────────────────────────────────
    USE_LINKEDIN_SELENIUM = True
    LINKEDIN_MAX_RESULTS  = 40
    LINKEDIN_HEADLESS     = False   # False pour la 1ère connexion
    LOGIN_TIMEOUT_SEC     = 600

    # ── Hellowork ─────────────────────────────────────────────────────────
    USE_HELLOWORK_SELENIUM = True
    HELLOWORK_MAX_RESULTS  = 40
    HELLOWORK_HEADLESS     = False  # False pour le 1er lancement

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               🌍  LOCALISATION & PROFONDEUR                        ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    COUNTRY             = "France"
    MAX_RESULTS_PER_QUERY = 50
    MAX_QUERIES_PER_JOB   = 2
    DELAY_MIN = 2.0
    DELAY_MAX = 5.0

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║           📂  DOMAINES ET MÉTIERS À SCRAPER                        ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    SCRAPE_ALL_DOMAINS = False

    SELECTED_DOMAINS = {
        "Data": [
            "Data Analyst", "Data Scientist", "Data Engineer",
            "ML / AI Engineer", "BI Developer", "Analytics Engineer",
            "Data Architect", "Data Manager", "Data Product Manager",
        ],
        "Finance": [
            "Quant Analyst", "Risk Analyst", "Contrôleur de Gestion",
            "Analyste Financier", "Trader", "Actuaire", "Compliance / AML", "Analyste Crédit",
        ],
        "Tech / IT": [
            "Développeur Backend", "DevOps / SRE", "Cloud Engineer", "Product Manager",
            "Développeur Frontend", "Développeur Fullstack", "Cybersécurité", "QA / Test Engineer",
        ],
        # "Conseil / Strategy": None,
    }

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               🔎  FILTRES SUR LES SALAIRES                        ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    SALARY_MIN_FILTER = 18_000
    SALARY_MAX_FILTER = 350_000

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               📊  FEUILLES À INCLURE                               ║
    # ╚══════════════════════════════════════════════════════════════════════╝
    INCLUDE_RAW_DATA_SHEET = True
    INCLUDE_STATS_SHEET    = True
    INCLUDE_DOMAIN_SHEETS  = True
    INCLUDE_SOURCES_SHEET  = True

    # ══════════════════════════════════════════════════════════════════════
    # ▼▼▼  NE PAS MODIFIER EN DESSOUS  ▼▼▼
    # ══════════════════════════════════════════════════════════════════════
    try:
        import jobspy  # noqa
    except ImportError:
        print("\n❌  python-jobspy n'est pas installé !\n   Lancez : pip install python-jobspy\n"); return

    if SCRAPE_ALL_DOMAINS:
        domains_to_scrape = ALL_DOMAINS
    else:
        domains_to_scrape = {}
        for dom_name, job_filter in SELECTED_DOMAINS.items():
            if dom_name not in ALL_DOMAINS:
                log.warning(f"Domaine inconnu ignoré : '{dom_name}'"); continue
            info = ALL_DOMAINS[dom_name]
            if job_filter is None:
                domains_to_scrape[dom_name] = info
            else:
                fj = {j: info["jobs"][j] for j in job_filter if j in info["jobs"]}
                for u in [j for j in job_filter if j not in info["jobs"]]:
                    log.warning(f"Métier inconnu ignoré : '{u}'")
                if fj:
                    domains_to_scrape[dom_name] = {"color": info["color"], "jobs": fj}

    if not domains_to_scrape:
        log.error("Aucun domaine valide."); return

    n_jobs = sum(len(v["jobs"]) for v in domains_to_scrape.values())
    est = n_jobs * len(SOURCES) * MAX_QUERIES_PER_JOB * (DELAY_MIN + DELAY_MAX) / 2

    print("\n╔══════════════════════════════════════════════════════════════╗")
    print("║     SALARY SCRAPER — Data, Finance & Tech (France)          ║")
    print("╚══════════════════════════════════════════════════════════════╝")
    print(f"  Domaines       : {', '.join(domains_to_scrape)}")
    print(f"  Métiers        : {n_jobs}")
    print(f"  Sources        : {', '.join(SOURCES)}")
    print(f"  Offres/requête : {MAX_RESULTS_PER_QUERY}")
    print(f"  Durée estimée  : ~{int(est//60)}m {int(est%60)}s\n")

    if CHROMEDRIVER_PLATFORM:
        os.environ["CHROMEDRIVER_PLATFORM"] = CHROMEDRIVER_PLATFORM

    records = run_scraping(
        selected_domains=domains_to_scrape, sources=SOURCES,
        max_results_per_query=MAX_RESULTS_PER_QUERY, max_queries_per_job=MAX_QUERIES_PER_JOB,
        country=COUNTRY, annual_min=SALARY_MIN_FILTER, annual_max=SALARY_MAX_FILTER,
        delay=(DELAY_MIN, DELAY_MAX),
        use_linkedin_selenium=USE_LINKEDIN_SELENIUM, linkedin_headless=LINKEDIN_HEADLESS,
        linkedin_max_results=LINKEDIN_MAX_RESULTS,
        use_hellowork_selenium=USE_HELLOWORK_SELENIUM, hellowork_headless=HELLOWORK_HEADLESS,
        hellowork_max_results=HELLOWORK_MAX_RESULTS,
        browser_version=BROWSER_VERSION, login_timeout_sec=LOGIN_TIMEOUT_SEC,
        use_browser_profile=USE_BROWSER_PROFILE,
    )

    if not records:
        print("\n⚠  Aucune donnée collectée.\n"); return

    df = pd.DataFrame(records)
    print(f"\n{'─'*60}")
    print(f"  {len(df)} offres avec salaire retenues")
    print(f"{'─'*60}")
    summary = df.groupby(["Domaine","Métier","Source"]).size().reset_index(name="n")
    print(summary.to_string(index=False)); print()

    ts = datetime.now().strftime("%Y%m%d_%H%M")
    fname = f"{OUTPUT_FILE_PREFIX}_{ts}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, fname) if OUTPUT_DIR else fname

    log.info("\nGénération du fichier Excel…")
    build_excel(df=df, selected_domains=domains_to_scrape, sources_used=SOURCES,
                output_path=output_path, include_raw=INCLUDE_RAW_DATA_SHEET,
                include_stats=INCLUDE_STATS_SHEET, include_domain_sheets=INCLUDE_DOMAIN_SHEETS,
                include_sources=INCLUDE_SOURCES_SHEET)

    print(f"\n✅  Terminé !  →  {os.path.abspath(output_path)}\n")


if __name__ == "__main__":
    main()