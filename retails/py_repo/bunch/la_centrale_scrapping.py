#!/usr/bin/env python3
"""
=============================================================================
  GUIDE ACHAT VÉHICULE — Scraper La Centrale (VERSION SELENIUM)
=============================================================================
  Usage :
    python central.py
    python central.py --excel mon_fichier.xlsx
    python central.py --max 50
    python central.py --modeles "Yaris Cross" "RAV4"
    python central.py --visible      # Voir Brave s'ouvrir
    python central.py --dry-run      # Test sans écrire Excel
    python central.py --from-excel    # Régénère analyses depuis Excel existant (sans scraper)
=============================================================================
"""

import argparse
import json
import os
import re
import sys
import time
import random
from datetime import datetime, date
from pathlib import Path

from bs4 import BeautifulSoup
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
from collections import Counter

# ============================================================================
#  CONFIG — MODIFIEZ ICI
# ============================================================================

MODELES_A_SCRAPER = [
    {
        "marque": "Toyota",  "modele": "Yaris Cross",
        "url_slug": "TOYOTA%3AYARIS+CROSS",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 80000, "prix_max": 30000, "cote_ref": 19997,
    },
    {
        "marque": "Toyota",  "modele": "C-HR",
        "url_slug": "TOYOTA%3AC-HR",
        "energie": "3", "annee_min": 2023, "annee_max": 2025,
        "km_max": 80000, "prix_max": 40000, "cote_ref": 24000,
    },
    {
        "marque": "Toyota",  "modele": "RAV4",
        "url_slug": "TOYOTA%3ARAV4",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 90000, "prix_max": 55000, "cote_ref": 31000,
    },
    {
        "marque": "Lexus",   "modele": "UX 250h",
        "url_slug": "LEXUS%3AUX",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 80000, "prix_max": 45000, "cote_ref": 28000,
    },
    {
        "marque": "Lexus",   "modele": "NX 350h",
        "url_slug": "LEXUS%3ANX",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 80000, "prix_max": 65000, "cote_ref": 42000,
    },
    {
        "marque": "Dacia",   "modele": "Duster III",
        "url_slug": "DACIA%3ADUSTER",
        "energie": "3", "annee_min": 2024, "annee_max": 2026,
        "km_max": 50000, "prix_max": 35000, "cote_ref": 24900,
    },
    {
        "marque": "Dacia",   "modele": "Duster II",
        "url_slug": "DACIA%3ADUSTER",
        "energie": "2", "annee_min": 2022, "annee_max": 2024,
        "km_max": 80000, "prix_max": 25000, "cote_ref": 19500,
    },
    {
        "marque": "Hyundai", "modele": "Tucson",
        "url_slug": "HYUNDAI%3ATUCSON",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 90000, "prix_max": 40000, "cote_ref": 23262,
    },
    {
        "marque": "Hyundai", "modele": "Kona",
        "url_slug": "HYUNDAI%3AKONA",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 80000, "prix_max": 30000, "cote_ref": 19000,
    },
    {
        "marque": "Kia", "modele": "Niro",
        "url_slug": "KIA%3ANIRO",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 80000, "prix_max": 30000, "cote_ref": 19000,
    },
    {
        "marque": "Kia", "modele": "Sportage",
        "url_slug": "KIA%3ASPORTAGE",
        "energie": "3", "annee_min": 2022, "annee_max": 2025,
        "km_max": 80000, "prix_max": 38000, "cote_ref": 24000,
    },
    {
        "marque": "Toyota", "modele": "Corolla",
        "url_slug": "TOYOTA%3ACOROLLA",
        "energie": "3", "annee_min": 2018, "annee_max": 2025,
        "km_max": 150000, "prix_max": 38000, "cote_ref": 22000,
    },
    # ── VOLKSWAGEN ──────────────────────────────────────────────────────────
    {
        "marque": "Volkswagen", "modele": "Golf 7",
        "url_slug": "VOLKSWAGEN%3AGOLF",
        "energie": "3",          # hybride (GTE / e-Golf)
        "annee_min": 2013, "annee_max": 2021,
        "km_max": 100000, "prix_max": 25000,
        "cote_ref": 14000,
    },
]

EXCEL_FILE    = "tke_guide_achat_vehicule.xlsx"
MAX_ANNONCES  = 30
DELAI_MIN     = 3.0
DELAI_MAX     = 7.0
DELAI_MODELES = (8, 15)

# ============================================================================
# DÉPRÉCIATION
# ============================================================================

DEPRECIATION_COURBE = {
    "Toyota":  [0.20, 0.12, 0.10, 0.09, 0.08],
    "Lexus":   [0.18, 0.10, 0.09, 0.08, 0.07],
    "Dacia":   [0.07, 0.10, 0.11, 0.12, 0.12],
    "Hyundai": [0.20, 0.12, 0.11, 0.10, 0.09],
    "Kia":     [0.19, 0.12, 0.11, 0.10, 0.09],
    "Honda":   [0.20, 0.12, 0.10, 0.09, 0.08],
    "Mazda":   [0.21, 0.13, 0.11, 0.10, 0.09],
    "Peugeot": [0.23, 0.14, 0.12, 0.11, 0.10],
    "Renault": [0.24, 0.15, 0.13, 0.11, 0.10],
    "Volkswagen": [0.22, 0.13, 0.11, 0.10, 0.09],
    "default": [0.22, 0.13, 0.12, 0.11, 0.10],
}

AJUSTEMENT_ENERGIE = {
    "Hybride":      -0.02,
    "Hybride PHEV": -0.01,
    "Électrique":   +0.04,
    "Diesel":       +0.02,
    "Essence":       0.00,
}

# Taux d'entretien annuel estimé par marque (€/an)
ENTRETIEN = {
    "Toyota": 600, "Lexus": 900, "Dacia": 400,
    "Hyundai": 600, "Kia": 600, "Honda": 650,
    "Mazda": 650, "Peugeot": 700, "Renault": 700,
    "default": 650,
}

# ============================================================================
# LECTURE DES DONNÉES EXCEL
# ============================================================================

def lire_donnees(filepath):
    wb = load_workbook(filepath, data_only=True)
    ws = wb["LA CENTRALE Données brutes"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        try:
            prix = row[6]
            c30  = row[10]
            if not isinstance(prix, (int, float)):
                continue
            if not isinstance(c30, (int, float)):
                # Recalculer si formule non évaluée
                c30 = int(prix * 0.65)

            cote_ref = row[14] if isinstance(row[14], (int, float)) else None
            ecart = None
            if cote_ref and isinstance(cote_ref, (int, float)) and cote_ref > 0:
                ecart = round((prix - cote_ref) / cote_ref * 100, 1)

            rows.append({
                "modele":    str(row[0] or ""),
                "marque":    str(row[1] or ""),
                "annee":     int(row[2]) if row[2] else 2023,
                "km":        int(row[3] or 0),
                "energie":   str(row[4] or "Hybride"),
                "puissance": int(row[5]) if row[5] else 0,
                "prix":      int(prix),
                "c27":       int(row[7])  if isinstance(row[7],  (int, float)) else int(prix * 0.85),
                "c28":       int(row[8])  if isinstance(row[8],  (int, float)) else int(prix * 0.80),
                "c29":       int(row[9])  if isinstance(row[9],  (int, float)) else int(prix * 0.75),
                "c30":       int(c30),
                "age":       float(row[11]) if row[11] else None,
                "garantie":  str(row[12] or "N.A."),
                "provenance":str(row[13] or "Inconnu"),
                "cote_ref":  int(cote_ref) if cote_ref else None,
                "ecart":     ecart,
                "finition":  str(row[16] or "") if len(row) > 16 else "",
            })
        except Exception:
            continue
    return wb, rows

# ============================================================================
# CALCULS
# ============================================================================

def calc_score(d):
    """Score composite 0-100 : rétention valeur, prix, kilométrage."""
    ret = (d["c30"] / d["prix"]) * 100
    p   = max(0, 1 - (d["prix"] - 15000) / 40000)
    k   = max(0, 1 - d["km"] / 120000)
    return round(min(100, max(0, ret * 0.5 + p * 100 * 0.3 + k * 100 * 0.2)))

def calc_tco(d):
    """Coût total sur 4 ans : achat - revente + entretien."""
    entretien_annuel = ENTRETIEN.get(d["marque"], ENTRETIEN["default"])
    return d["prix"] - d["c30"] + entretien_annuel * 4

def calc_perte_annuelle(d):
    return round((d["prix"] - d["c30"]) / 4)

def agreger_par_modele(rows):
    """Moyenne par (marque, modele)."""
    map_ = {}
    for r in rows:
        key = (r["marque"], r["modele"])
        if key not in map_:
            map_[key] = {**r, "_n": 1}
        else:
            m = map_[key]
            for f in ("prix", "km", "c27", "c28", "c29", "c30"):
                m[f] += r[f]
            m["_n"] += 1
    result = []
    for key, m in map_.items():
        n = m["_n"]
        entry = {**m}
        for f in ("prix", "km", "c27", "c28", "c29", "c30"):
            entry[f] = round(m[f] / n)
        entry["count"] = n
        result.append(entry)
    return result

# ============================================================================
# EXCEL — PAGES ENRICHIES
# ============================================================================

def _fill(c):
    c = str(c).lstrip("#")
    return PatternFill("solid", start_color=c, fgColor=c)

def _font(bold=False, color="FFFFFF", sz=9, italic=False):
    color = str(color).lstrip("#")
    return Font(bold=bold, color=color, size=sz, italic=italic, name="Calibri")

def _al(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _border_bottom(color="DDDDDD"):
    s = Side(style="thin", color=color.lstrip("#"))
    return Border(bottom=s)

BRAND_COLORS_XL = {
    "Toyota": "E8463A", "Lexus": "7C3AED", "Dacia": "16A34A",
    "Hyundai": "D97706", "Kia": "EA580C", "Honda": "0EA5E9",
    "default": "4F9EFF",
}

def calc_valeur_residuelle(prix_achat, marque, annee_achat, annee_cible, energie="Hybride"):
    courbe = DEPRECIATION_COURBE.get(marque, DEPRECIATION_COURBE["default"])
    ajust  = AJUSTEMENT_ENERGIE.get(energie, 0.0)
    valeur = float(prix_achat)
    for an in range(annee_achat, annee_cible):
        age  = an - annee_achat
        idx  = min(age, len(courbe) - 1)
        taux = max(0.0, min(courbe[idx] + ajust, 0.40))
        valeur *= (1.0 - taux)
    return max(int(valeur), 500)

# ============================================================================
# DRIVER SELENIUM — BRAVE/CHROME AVEC QUARANTAINE MACOS CORRIGÉE
# ============================================================================

class ChromeDriver:

    CHROME_PATHS = {
        "darwin": [
            "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
            "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
            "/Applications/Chromium.app/Contents/MacOS/Chromium",
            "/usr/bin/google-chrome",
            "/usr/bin/chromium-browser",
        ],
        "linux": [
            "/usr/bin/brave-browser", "/usr/bin/brave",
            "/usr/bin/google-chrome", "/usr/bin/google-chrome-stable",
            "/usr/bin/chromium-browser", "/usr/bin/chromium", "/snap/bin/chromium",
        ],
        "win32": [
            r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe",
            r"C:\Program Files (x86)\BraveSoftware\Brave-Browser\Application\brave.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\BraveSoftware\Brave-Browser\Application\brave.exe"),
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        ],
    }

    def __init__(self, headless=True, browser_path=None):
        self.headless = headless
        self.browser_path = browser_path
        self.driver = None
        self._init_driver()

    def _trouver_chrome(self):
        import shutil
        if self.browser_path:
            browser_path = os.path.expanduser(os.path.expandvars(self.browser_path))
            if os.path.exists(browser_path):
                print(f"  🔍 Navigateur : {browser_path}")
                return browser_path
            print(f"❌ Navigateur introuvable : {browser_path}")
            sys.exit(1)

        for chemin in self.CHROME_PATHS.get(sys.platform, []):
            if os.path.exists(chemin):
                print(f"  🔍 Navigateur : {chemin}")
                return chemin
        for nom in ("brave", "google-chrome", "google-chrome-stable", "chromium"):
            found = shutil.which(nom)
            if found:
                return found
        return None

    def _retirer_quarantaine(self, path):
        """
        Retire la quarantaine macOS sur le chromedriver.
        C'est la cause principale du 'cannot connect' sur Mac avec Brave.
        """
        if sys.platform == "darwin" and path and os.path.exists(path):
            import subprocess
            # Retirer sur le fichier
            subprocess.run(["xattr", "-d", "com.apple.quarantine", path],
                           capture_output=True)
            # Retirer récursivement sur le dossier parent
            subprocess.run(["xattr", "-dr", "com.apple.quarantine", os.path.dirname(path)],
                           capture_output=True)
            # S'assurer que le fichier est exécutable
            os.chmod(path, os.stat(path).st_mode | 0o111)

    def _get_chromedriver(self, version_maj):
        """
        3 tentatives pour obtenir le chromedriver compatible.
        La quarantaine macOS est retirée dans tous les cas.
        """
        import stat as _stat

        # Tentative 1 : webdriver-manager version explicite
        try:
            from webdriver_manager.chrome import ChromeDriverManager
            path = ChromeDriverManager(driver_version=str(version_maj)).install()
            if os.path.exists(path):
                self._retirer_quarantaine(path)
                print(f"  ✅ ChromeDriver {version_maj} (webdriver-manager)")
                return path
        except Exception:
            pass

        # Tentative 2 : webdriver-manager version auto
        try:
            from webdriver_manager.chrome import ChromeDriverManager
            path = ChromeDriverManager().install()
            if os.path.exists(path):
                self._retirer_quarantaine(path)
                print(f"  ✅ ChromeDriver version auto")
                return path
        except Exception:
            pass

        # Tentative 3 : téléchargement direct API Chrome for Testing
        try:
            import urllib.request, zipfile, io

            cache_dir   = os.path.join(os.path.expanduser("~"), ".wdm", "brave_chromedriver")
            driver_file = os.path.join(cache_dir, "chromedriver")
            if sys.platform == "win32":
                driver_file += ".exe"

            # Supprimer un fichier potentiellement corrompu
            if os.path.exists(driver_file):
                os.remove(driver_file)
            os.makedirs(cache_dir, exist_ok=True)

            platform_map = {
                "darwin": "mac-arm64" if os.uname().machine == "arm64" else "mac-x64",
                "linux":  "linux64",
                "win32":  "win32",
            }
            plat = platform_map.get(sys.platform, "mac-arm64")
            print(f"  ⬇️  Téléchargement ChromeDriver v{version_maj} ({plat})...")

            api_url = "https://googlechromelabs.github.io/chrome-for-testing/known-good-versions-with-downloads.json"
            with urllib.request.urlopen(api_url, timeout=20) as resp:
                data = json.loads(resp.read())

            best_url = None
            for entry in reversed(data.get("versions", [])):
                if not entry.get("version", "").startswith(str(version_maj) + "."):
                    continue
                for dl in entry.get("downloads", {}).get("chromedriver", []):
                    if dl.get("platform") == plat:
                        best_url = dl["url"]
                        break
                if best_url:
                    break

            if not best_url:
                raise RuntimeError(f"Aucun chromedriver v{version_maj} pour {plat}")

            with urllib.request.urlopen(best_url, timeout=30) as resp:
                zf = zipfile.ZipFile(io.BytesIO(resp.read()))
                for name in zf.namelist():
                    if "chromedriver" in name.lower() and not name.endswith("/"):
                        with zf.open(name) as src, open(driver_file, "wb") as dst:
                            dst.write(src.read())
                        break

            os.chmod(driver_file,
                     os.stat(driver_file).st_mode | _stat.S_IEXEC | _stat.S_IXGRP | _stat.S_IXOTH)
            self._retirer_quarantaine(driver_file)

            print(f"  ✅ ChromeDriver téléchargé : {driver_file}")
            return driver_file

        except Exception as e:
            print(f"\n❌ Impossible de télécharger le ChromeDriver : {e}")
            print(f"   https://googlechromelabs.github.io/chrome-for-testing/")
            sys.exit(1)

    def _init_driver(self):
        try:
            from selenium import webdriver
            from selenium.webdriver.chrome.service import Service
            from selenium.webdriver.chrome.options import Options
        except ImportError:
            print("❌ pip install selenium webdriver-manager beautifulsoup4 lxml openpyxl")
            sys.exit(1)

        chrome_bin = self._trouver_chrome()
        if not chrome_bin:
            print("❌ Aucun navigateur Chrome/Brave trouvé.")
            sys.exit(1)

        import subprocess
        version_maj = 124
        try:
            r = subprocess.run([chrome_bin, "--version"], capture_output=True, text=True, timeout=5)
            version_str = r.stdout.strip() or r.stderr.strip()
            print(f"  ℹ️  {version_str}")
            m = re.search(r"(\d+)\.\d+\.\d+", version_str)
            if m:
                version_maj = int(m.group(1))
        except Exception:
            pass

        driver_path = self._get_chromedriver(version_maj)

        opts = Options()
        opts.binary_location = chrome_bin
        if self.headless:
            opts.add_argument("--headless=new" if version_maj >= 112 else "--headless")
        opts.add_argument("--no-sandbox")
        opts.add_argument("--disable-dev-shm-usage")
        opts.add_argument("--disable-blink-features=AutomationControlled")
        opts.add_argument("--disable-infobars")
        opts.add_argument("--disable-extensions")
        opts.add_argument("--window-size=1920,1080")
        opts.add_argument("--lang=fr-FR")
        opts.add_argument("--log-level=3")
        opts.add_experimental_option("excludeSwitches", ["enable-automation", "enable-logging"])
        opts.add_experimental_option("useAutomationExtension", False)
        opts.add_argument(
            f"--user-agent=Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
            f"AppleWebKit/537.36 (KHTML, like Gecko) Chrome/{version_maj}.0.0.0 Safari/537.36"
        )

        try:
            self.driver = webdriver.Chrome(service=Service(driver_path), options=opts)
        except Exception as e:
            err = str(e)
            if "cannot connect" in err.lower() or "refused" in err.lower():
                print(f"\n❌ Le chromedriver ne démarre pas. Supprimez le cache et relancez :")
                print(f"   rm -rf ~/.wdm")
                print(f"   Puis relancez le script.")
            else:
                print(f"\n❌ Erreur démarrage : {e}")
            sys.exit(1)

        try:
            self.driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
                "source": """
                    Object.defineProperty(navigator, 'webdriver', { get: () => undefined });
                    Object.defineProperty(navigator, 'plugins',   { get: () => [1, 2, 3] });
                    Object.defineProperty(navigator, 'languages', { get: () => ['fr-FR', 'fr'] });
                    window.chrome = { runtime: {} };
                """
            })
        except Exception:
            pass

        print("  ✅ Navigateur démarré" + (" (invisible)" if self.headless else " (visible)"))

    def get_page(self, url, wait_selector=None, timeout=15):
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        self.driver.get(url)
        self._accept_cookies()

        for sel in (wait_selector, "[data-cy='adCard']", "article", "#__NEXT_DATA__"):
            if not sel:
                continue
            try:
                WebDriverWait(self.driver, timeout).until(
                    EC.presence_of_element_located((By.CSS_SELECTOR, sel))
                )
                break
            except Exception:
                continue
        else:
            time.sleep(4)

        self._scroll_page()
        return BeautifulSoup(self.driver.page_source, "lxml")

    def _accept_cookies(self):
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        for sel in ["button#didomi-notice-agree-button", "button[id*='accept']",
                    "button[aria-label*='accepter' i]", "#onetrust-accept-btn-handler"]:
            try:
                btn = WebDriverWait(self.driver, 3).until(
                    EC.element_to_be_clickable((By.CSS_SELECTOR, sel))
                )
                btn.click()
                time.sleep(1)
                print("    🍪 Cookies acceptés")
                return
            except Exception:
                continue

    def _scroll_page(self):
        try:
            h = self.driver.execute_script("return document.body.scrollHeight")
            for pct in [0.3, 0.6, 0.9, 1.0]:
                self.driver.execute_script(f"window.scrollTo(0, {int(h * pct)});")
                time.sleep(0.4)
            self.driver.execute_script("window.scrollTo(0, 0);")
        except Exception:
            pass

    def quit(self):
        if self.driver:
            self.driver.quit()
            self.driver = None

# ============================================================================
# SCRAPER LA CENTRALE
# ============================================================================

class LaCentraleSeleniumScraper:
    BASE_URL = "https://www.lacentrale.fr/listing"

    def __init__(self, driver: ChromeDriver, max_annonces=30):
        self.driver = driver
        self.max_annonces = max_annonces

    def _build_url(self, m, page=1):
        params = [
            "makesModelsCommercialNames=" + m["url_slug"],
            "yearMin=" + str(m["annee_min"]),
            "yearMax=" + str(m["annee_max"]),
        ]
        if m.get("energie"):
            params.append("energy=" + m["energie"])
        if m.get("km_max") and m["km_max"] > 0:
            params.append("mileageMax=" + str(m["km_max"]))
        if m.get("prix_max") and m["prix_max"] > 0:
            params.append("priceMax=" + str(m["prix_max"]))
        if page > 1:
            params.append("page=" + str(page))
        return self.BASE_URL + "?" + "&".join(params)

    def _parse_next_data(self, soup):
        tag = soup.find("script", id="__NEXT_DATA__")
        if not tag or not tag.string:
            return []
        try:
            data = json.loads(tag.string)
        except json.JSONDecodeError:
            return []
        return self._find_listings_in_json(data)

    def _find_listings_in_json(self, obj, depth=0):
        if depth > 8:
            return []
        if isinstance(obj, list) and len(obj) >= 2:
            sample = obj[0] if isinstance(obj[0], dict) else {}
            if any(k in sample for k in ("price", "priceWithTaxes", "Prix")) and \
               any(k in sample for k in ("mileage", "year", "km")):
                result = [self._normalize_ad(i) for i in obj]
                result = [r for r in result if r]
                if result:
                    return result
        if isinstance(obj, dict):
            for key in ("listings", "ads", "vehicles", "results", "items", "data"):
                if key in obj:
                    found = self._find_listings_in_json(obj[key], depth + 1)
                    if found:
                        return found
            for v in obj.values():
                if isinstance(v, (dict, list)):
                    found = self._find_listings_in_json(v, depth + 1)
                    if found:
                        return found
        return []

    def _normalize_ad(self, item):
        if not isinstance(item, dict):
            return None
        try:
            prix = (item.get("price") or item.get("priceWithTaxes")
                    or (item.get("priceInfos") or {}).get("price"))
            km   = (item.get("mileage") or item.get("km")
                    or (item.get("characteristics") or {}).get("mileage"))
            annee_raw = (item.get("year") or item.get("registrationYear")
                         or (item.get("registrationDate") or "")[:4]
                         or (item.get("characteristics") or {}).get("year"))
            energie  = (item.get("fuelType") or item.get("energy") or "Hybride")
            puissance = (item.get("horsePower") or item.get("power")
                         or (item.get("characteristics") or {}).get("horsePower"))
            finition  = (item.get("version") or item.get("versionLabel")
                         or item.get("commercialName") or "")
            garantie  = item.get("warranty") or item.get("warrantyEndDate") or "N.A."
            provenance = item.get("country") or item.get("origin") or "Inconnu"

            if not prix or not annee_raw:
                return None
            annee_str = str(annee_raw)[:4]
            if not annee_str.isdigit() or not (2010 <= int(annee_str) <= 2030):
                return None

            return {
                "prix":       int(float(str(prix).replace(" ", "").replace(",", "."))),
                "km":         int(float(str(km).replace(" ", "").replace(",", "."))) if km else 0,
                "annee":      int(annee_str),
                "energie":    self._normaliser_energie(str(energie)),
                "puissance":  int(puissance) if puissance else None,
                "finition":   str(finition)[:80],
                "garantie":   str(garantie)[:30],
                "provenance": str(provenance)[:30],
            }
        except (ValueError, TypeError):
            return None

    def _normaliser_energie(self, raw):
        raw = raw.lower()
        if any(x in raw for x in ("hybrid", "hybride", "hev")):
            return "Hybride"
        if any(x in raw for x in ("phev", "rechargeable", "plug")):
            return "Hybride PHEV"
        if any(x in raw for x in ("diesel", "dci", "hdi")):
            return "Diesel"
        if any(x in raw for x in ("electric", "électrique", "bev")):
            return "Électrique"
        if any(x in raw for x in ("essence", "petrol", "tce")):
            return "Essence"
        return raw.capitalize() if raw else "Hybride"

    def _parse_html_cards(self, soup):
        annonces = []
        cards = []
        for attrs in [{"data-cy": "adCard"},
                      {"class": re.compile(r"AdCard|adCard|vehicle-card|listing-item", re.I)},
                      {"data-testid": re.compile(r"ad|card|vehicle", re.I)}]:
            cards = soup.find_all(True, attrs)
            if len(cards) >= 2:
                break
        if not cards:
            cards = [t for t in soup.find_all(["article", "li", "div"])
                     if t.find(string=re.compile(r"\d{4,6}\s*€"))
                     and t.find(string=re.compile(r"\d{2,6}\s*km", re.I))][:50]

        for card in cards:
            try:
                text = card.get_text(" ", strip=True)
                prix = None
                for pm in re.findall(r"([\d\s]{4,8})\s*€", text):
                    val = int(re.sub(r"\s", "", pm))
                    if 3000 <= val <= 150000:
                        prix = val
                        break
                km_m = re.search(r"([\d\s]{2,7})\s*km", text, re.I)
                km = int(re.sub(r"\s", "", km_m.group(1))) if km_m else 0
                an_m = re.search(r"\b(20\d{2})\b", text)
                annee = int(an_m.group()) if an_m else None
                puiss_m = re.search(r"(\d{2,3})\s*ch", text, re.I)
                puissance = int(puiss_m.group(1)) if puiss_m else None
                energie = "Hybride"
                for mot, label in [("hybride rechargeable", "Hybride PHEV"),
                                    ("hybride", "Hybride"), ("diesel", "Diesel"),
                                    ("essence", "Essence"), ("électrique", "Électrique")]:
                    if mot in text.lower():
                        energie = label
                        break
                if prix and annee and 2010 <= annee <= 2030:
                    annonces.append({"prix": prix, "km": km, "annee": annee,
                                     "energie": energie, "puissance": puissance,
                                     "finition": "", "garantie": "N.A.", "provenance": "Inconnu"})
            except Exception:
                continue
        return annonces

    def _has_next_page(self, soup):
        for attrs in [{"aria-label": re.compile(r"suivant|next", re.I)},
                      {"rel": "next"}, {"data-cy": re.compile(r"next|suivant", re.I)}]:
            btn = soup.find(["a", "button", "li"], attrs)
            if btn and "disabled" not in " ".join(btn.get("class", [])):
                return True
        pag = soup.find(["nav", "div", "ul"], class_=re.compile(r"pagination|pager", re.I))
        if pag:
            for lnk in pag.find_all("a"):
                if lnk.get_text(strip=True) in (">", "›", "»", "Suivant", "Next"):
                    return True
        return False

    def scraper_modele(self, modele_config):
        m = modele_config
        energie_label = {"2": "Essence", "3": "Hybride", "4": "Diesel",
                         "5": "Électrique", "": "Toutes"}.get(m.get("energie", ""), "")
        print(f"\n{'='*60}")
        print(f"  🔍 {m['marque']} {m['modele']} — {energie_label}")
        print(f"     {m['annee_min']}→{m['annee_max']} | max {m.get('km_max','∞')} km | max {m.get('prix_max','∞')} €")
        print(f"{'='*60}")

        toutes = []
        page = 1
        nb_pages_vides = 0

        while len(toutes) < self.max_annonces:
            url = self._build_url(m, page)
            print(f"  📄 Page {page} → {url[:75]}...")
            try:
                soup = self.driver.get_page(url)
            except Exception as e:
                print(f"  ⚠️  Erreur : {e}")
                break

            annonces_page = self._parse_next_data(soup)
            source = "JSON"
            if not annonces_page:
                annonces_page = self._parse_html_cards(soup)
                source = "HTML"

            if annonces_page:
                nb_pages_vides = 0
                print(f"  ✓  {len(annonces_page):3d} annonces extraites [{source}]")
                toutes.extend(annonces_page)
            else:
                nb_pages_vides += 1
                print(f"  ⚠️  Aucune annonce page {page} (tentative {nb_pages_vides}/2)")
                if nb_pages_vides >= 2:
                    print("  ℹ️  Arrêt — 2 pages vides consécutives")
                    break

            if not self._has_next_page(soup):
                print(f"  ℹ️  Dernière page atteinte ({page})")
                break

            delai = random.uniform(DELAI_MIN, DELAI_MAX)
            print(f"  ⏳ {delai:.1f}s...")
            time.sleep(delai)
            page += 1

        seen = set()
        uniques = []
        for a in toutes:
            key = (a["prix"], a.get("km", 0), a.get("annee"))
            if key not in seen:
                seen.add(key)
                uniques.append(a)

        uniques = uniques[:self.max_annonces]
        print(f"  ✅ {len(uniques)} annonces uniques pour {m['marque']} {m['modele']}")
        return uniques

# ============================================================================
# EXCEL
# ============================================================================

class ExcelUpdater:
    SHEET_DATA   = "LA CENTRALE Données brutes"
    SHEET_COMPAR = "📊 Comparatif Principal"
    SHEET_RECO   = "🏆 Recommandation 2030"

    def __init__(self, filepath):
        self.filepath = Path(filepath)
        if self.filepath.exists():
            self.wb = load_workbook(self.filepath)
            print(f"\n📂 Fichier chargé : {self.filepath.name}")
        else:
            self.wb = Workbook()
            print(f"\n📂 Nouveau fichier créé : {self.filepath.name}")

        if self.SHEET_DATA in self.wb.sheetnames:
            self.ws = self.wb[self.SHEET_DATA]
        else:
            self.ws = self.wb.active
            self.ws.title = self.SHEET_DATA
            self._init_feuille()

    def _init_feuille(self):
        if self.ws.max_row > 1:
            return
        headers = ["Modèle","Marque","Année","Km","Énergie","Puissance (ch)",
                   "Prix demandé (€)","Cote 2027 (€)","Cote 2028 (€)","Cote 2029 (€)",
                   "Cote 2030 (€)","Âge (ans)","Garantie","Provenance",
                   "Cote marché réf. (€)","Écart vs cote marché (%)","Finition","Maj"]
        self.ws.append(headers)
        for cell in self.ws[1]:
            cell.font      = Font(bold=True, color="FFFFFF")
            cell.fill      = PatternFill("solid", start_color="2E75B6")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        self.ws.row_dimensions[1].height = 20

    def _existing_keys(self):
        keys = set()
        for row in self.ws.iter_rows(min_row=2, values_only=True):
            if not row[0]:
                continue
            keys.add((str(row[1] or ""), str(row[0] or ""), row[2], row[3], row[6]))
        return keys

    def ajouter_annonces(self, annonces, modele_config):
        m = modele_config
        existing = self._existing_keys()
        nb_new, nb_dup = 0, 0

        for ann in annonces:
            key = (m["marque"], m["modele"], ann.get("annee"), ann.get("km"), ann["prix"])
            if key in existing:
                nb_dup += 1
                continue
            existing.add(key)

            row     = self.ws.max_row + 1
            prix    = ann["prix"]
            annee   = ann.get("annee") or datetime.now().year
            energie = ann.get("energie", "Hybride")
            cote_ref = m.get("cote_ref", 0)

            valeurs = [
                m["modele"], m["marque"], annee, ann.get("km", 0), energie,
                ann.get("puissance"), prix,
                calc_valeur_residuelle(prix, m["marque"], annee, 2027, energie),
                calc_valeur_residuelle(prix, m["marque"], annee, 2028, energie),
                calc_valeur_residuelle(prix, m["marque"], annee, 2029, energie),
                calc_valeur_residuelle(prix, m["marque"], annee, 2030, energie),
                round((datetime.now() - datetime(int(annee), 6, 1)).days / 365.25, 1),
                ann.get("garantie", "N.A."), ann.get("provenance", "Inconnu"),
                cote_ref if cote_ref else "N/D",
                None,
                ann.get("finition", ""),
                date.today().strftime("%d/%m/%Y"),
            ]

            for col, val in enumerate(valeurs, 1):
                self.ws.cell(row=row, column=col).value = val

            cell_p = self.ws.cell(row=row, column=16)
            if cote_ref and cote_ref > 0:
                cell_p.value         = f"=(G{row}-O{row})/O{row}"
                cell_p.number_format = "0.0%"
            else:
                cell_p.value = "N/D"

            for col_g in [7, 8, 9, 10, 11, 15]:
                self.ws.cell(row=row, column=col_g).number_format = "#,##0"

            if row % 2 == 0:
                fill = PatternFill("solid", start_color="EBF3FB")
                for c in range(1, 19):
                    self.ws.cell(row=row, column=c).fill = fill

            nb_new += 1

        print(f"  📝 +{nb_new} nouvelles lignes ({nb_dup} doublons ignorés)")
        return nb_new



    def sauvegarder(self):
        # ── Ajuster colonnes et options de base ──────────────────────────────
        for col_cells in self.ws.columns:
            max_len = max((len(str(c.value or "")) for c in col_cells), default=8)
            self.ws.column_dimensions[get_column_letter(col_cells[0].column)].width = min(max_len + 3, 32)
        self.ws.freeze_panes = "A2"
        self.ws.auto_filter.ref = self.ws.dimensions
        self.wb.save(self.filepath)
        total = self.ws.max_row - 1
        print(f"\n💾 Sauvegardé : {self.filepath.name}  ({total} annonces au total)")

        # ── Générer les analyses complètes ───────────────────────────────────
        print("\n  📊 Génération des analyses Excel...")
        _, rows = lire_donnees(self.filepath)
        if rows:
            generer_comparatif(self.wb, rows)
            generer_recommandation(self.wb, rows)
            generer_tco(self.wb, rows)
            self.wb.save(self.filepath)
            print(f"  💾 Excel avec analyses sauvegardé.")

        # ── Générer le dashboard HTML ─────────────────────────────────────────
        print("\n  📱 Génération du dashboard HTML...")
        if rows:
            html_path = self.filepath.with_suffix(".html")
            generer_html(rows, html_path)



# ============================================================================
# ANALYSES — FONCTIONS INTÉGRÉES
# ============================================================================

def lire_donnees(filepath):
    wb = load_workbook(filepath, data_only=True)
    ws = wb["LA CENTRALE Données brutes"]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row[0]:
            continue
        try:
            prix = row[6]
            c30  = row[10]
            if not isinstance(prix, (int, float)):
                continue
            if not isinstance(c30, (int, float)):
                # Recalculer si formule non évaluée
                c30 = int(prix * 0.65)

            cote_ref = row[14] if isinstance(row[14], (int, float)) else None
            ecart = None
            if cote_ref and isinstance(cote_ref, (int, float)) and cote_ref > 0:
                ecart = round((prix - cote_ref) / cote_ref * 100, 1)

            rows.append({
                "modele":    str(row[0] or ""),
                "marque":    str(row[1] or ""),
                "annee":     int(row[2]) if row[2] else 2023,
                "km":        int(row[3] or 0),
                "energie":   str(row[4] or "Hybride"),
                "puissance": int(row[5]) if row[5] else 0,
                "prix":      int(prix),
                "c27":       int(row[7])  if isinstance(row[7],  (int, float)) else int(prix * 0.85),
                "c28":       int(row[8])  if isinstance(row[8],  (int, float)) else int(prix * 0.80),
                "c29":       int(row[9])  if isinstance(row[9],  (int, float)) else int(prix * 0.75),
                "c30":       int(c30),
                "age":       float(row[11]) if row[11] else None,
                "garantie":  str(row[12] or "N.A."),
                "provenance":str(row[13] or "Inconnu"),
                "cote_ref":  int(cote_ref) if cote_ref else None,
                "ecart":     ecart,
                "finition":  str(row[16] or "") if len(row) > 16 else "",
            })
        except Exception:
            continue
    return wb, rows

# ============================================================================
# CALCULS
# ============================================================================

def calc_score(d):
    """Score composite 0-100 : rétention valeur, prix, kilométrage."""
    ret = (d["c30"] / d["prix"]) * 100
    p   = max(0, 1 - (d["prix"] - 15000) / 40000)
    k   = max(0, 1 - d["km"] / 120000)
    return round(min(100, max(0, ret * 0.5 + p * 100 * 0.3 + k * 100 * 0.2)))

def calc_tco(d):
    """Coût total sur 4 ans : achat - revente + entretien."""
    entretien_annuel = ENTRETIEN.get(d["marque"], ENTRETIEN["default"])
    return d["prix"] - d["c30"] + entretien_annuel * 4

def calc_perte_annuelle(d):
    return round((d["prix"] - d["c30"]) / 4)

def agreger_par_modele(rows):
    """Moyenne par (marque, modele)."""
    map_ = {}
    for r in rows:
        key = (r["marque"], r["modele"])
        if key not in map_:
            map_[key] = {**r, "_n": 1}
        else:
            m = map_[key]
            for f in ("prix", "km", "c27", "c28", "c29", "c30"):
                m[f] += r[f]
            m["_n"] += 1
    result = []
    for key, m in map_.items():
        n = m["_n"]
        entry = {**m}
        for f in ("prix", "km", "c27", "c28", "c29", "c30"):
            entry[f] = round(m[f] / n)
        entry["count"] = n
        result.append(entry)
    return result

# ============================================================================
# EXCEL — PAGES ENRICHIES
# ============================================================================

def _fill(c):
    c = str(c).lstrip("#")
    return PatternFill("solid", start_color=c, fgColor=c)

def _font(bold=False, color="FFFFFF", sz=9, italic=False):
    color = str(color).lstrip("#")
    return Font(bold=bold, color=color, size=sz, italic=italic, name="Calibri")

def _al(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _border_bottom(color="DDDDDD"):
    s = Side(style="thin", color=color.lstrip("#"))
    return Border(bottom=s)

BRAND_COLORS_XL = {
    "Toyota": "E8463A", "Lexus": "7C3AED", "Dacia": "16A34A",
    "Hyundai": "D97706", "Kia": "EA580C", "Honda": "0EA5E9",
    "default": "4F9EFF",
}

def generer_comparatif(wb, rows):
    """Crée/recrée la feuille Comparatif avec stats détaillées par modèle."""
    SHEET = "📊 Comparatif Principal"
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET, 1)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "4472C4"

    models = agreger_par_modele(rows)
    models_sorted = sorted(models, key=lambda m: calc_score(m), reverse=True)

    BG   = "0F1117"
    BG2  = "1A1D27"
    BG3  = "22263A"
    WHT  = "FFFFFF"
    GRY  = "8899AA"
    GRN  = "51D88A"
    AMB  = "FFD166"
    RED  = "FF6B6B"
    BLU  = "4F9EFF"

    # ── Largeurs colonnes ────────────────────────────────────────────────────
    col_widths = [2, 20, 10, 12, 10, 10, 10, 10, 10, 10, 12, 12, 14, 2]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # ── Bannière titre ───────────────────────────────────────────────────────
    for row in range(1, 5):
        ws.row_dimensions[row].height = 16
        for col in range(1, 15):
            ws.cell(row, col).fill = _fill(BG)

    ws.merge_cells("B2:M3")
    t = ws["B2"]
    t.value     = "📊  COMPARATIF PRINCIPAL — Guide Achat SUV Hybrides"
    t.font      = Font(bold=True, color=WHT, size=16, name="Calibri")
    t.fill      = _fill(BG)
    t.alignment = _al("left", "center")

    ws.merge_cells("B4:M4")
    sub = ws["B4"]
    sub.value = f"Analyse de {len(rows)} annonces · {len(models_sorted)} modèles · MAJ {date.today().strftime('%d/%m/%Y')}"
    sub.font  = _font(False, GRY, 9, True)
    sub.fill  = _fill(BG)
    ws.row_dimensions[5].height = 6

    # ── En-têtes colonnes ────────────────────────────────────────────────────
    headers = [
        ("Rang",         "center"), ("Modèle",        "left"),
        ("Marque",       "left"),   ("Prix moy. (€)", "right"),
        ("Km moy.",      "right"),  ("Année moy.",    "center"),
        ("Cote 2030 (€)","right"),  ("Rétention %",   "center"),
        ("Perte/an (€)", "right"),  ("TCO 4 ans (€)", "right"),
        ("Score /100",   "center"), ("Annonces",      "center"),
        ("Énergie",      "center"),
    ]
    r = 6
    ws.row_dimensions[r].height = 18
    for i, (h, al) in enumerate(headers):
        c = ws.cell(r, i + 2)
        c.value     = h
        c.font      = _font(True, "C8D8E8", 8)
        c.fill      = _fill("1E2A3A")
        c.alignment = _al(al, "center")
        c.border    = Border(bottom=Side(style="medium", color="4472C4"))

    # ── Données ──────────────────────────────────────────────────────────────
    medals = ["🥇", "🥈", "🥉"]
    for idx, m in enumerate(models_sorted):
        r += 1
        ws.row_dimensions[r].height = 16
        bg = BG2 if idx % 2 == 0 else BG3
        score  = calc_score(m)
        tco    = calc_tco(m)
        perte  = calc_perte_annuelle(m)
        ret    = round((m["c30"] / m["prix"]) * 100, 1)
        brand_col = BRAND_COLORS_XL.get(m["marque"], BRAND_COLORS_XL["default"])

        score_color = GRN if score >= 65 else (AMB if score >= 45 else RED)
        tco_color   = GRN if tco < 8000 else (AMB if tco < 15000 else RED)
        ret_color   = GRN if ret >= 60 else (AMB if ret >= 50 else RED)

        rang_txt = medals[idx] if idx < 3 else f"#{idx+1}"

        vals = [
            (rang_txt,           "center", WHT,        False, None),
            (m["modele"],        "left",   WHT,         idx<3, None),
            (m["marque"],        "left",   brand_col,  True,  None),
            (m["prix"],          "right",  WHT,        False, "#,##0"),
            (m["km"],            "right",  GRY,        False, "#,##0"),
            (m["annee"],         "center", GRY,        False, "0"),
            (m["c30"],           "right",  GRN,        False, "#,##0"),
            (ret / 100,          "center", ret_color,  True,  "0.0%"),
            (perte,              "right",  RED,        False, "#,##0"),
            (tco,                "right",  tco_color,  True,  "#,##0"),
            (score,              "center", score_color,True,  "0"),
            (m["count"],         "center", GRY,        False, "0"),
            (m["energie"],       "center", GRY,        False, None),
        ]

        for col_off, (val, h_al, col, bold, fmt) in enumerate(vals):
            c = ws.cell(r, col_off + 2)
            c.value     = val
            c.font      = _font(bold, col, 9)
            c.fill      = _fill(bg)
            c.alignment = _al(h_al, "center")
            c.border    = _border_bottom("2A3040")
            if fmt:
                c.number_format = fmt

    # ── Barre colorée score ── conditional formatting
    score_range = f"L7:L{r}"
    ws.conditional_formatting.add(score_range, ColorScaleRule(
        start_type="min", start_color="FF6B6B",
        mid_type="percentile", mid_value=50, mid_color="FFD166",
        end_type="max", end_color="51D88A"
    ))

    print(f"  ✅ Feuille '{SHEET}' créée ({len(models_sorted)} modèles)")
    return ws


def generer_recommandation(wb, rows):
    """Crée/recrée la feuille Recommandation avec analyse détaillée."""
    SHEET = "🏆 Recommandation 2030"
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET, 2)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "F59E0B"

    models = agreger_par_modele(rows)
    models_sorted = sorted(models, key=lambda m: calc_score(m), reverse=True)
    best         = models_sorted[0]
    best_tco     = sorted(models, key=calc_tco)[0]
    best_ret     = sorted(models, key=lambda m: m["c30"]/m["prix"], reverse=True)[0]
    sous_cote    = [r for r in rows if r["ecart"] is not None and r["ecart"] < -5]
    sur_cote     = [r for r in rows if r["ecart"] is not None and r["ecart"] > 5]
    marques_cnt  = Counter(r["marque"] for r in rows)

    BG = "0F1117"; BG2 = "1A1D27"; BG3 = "22263A"
    WHT = "FFFFFF"; GRY = "8899AA"; GRN = "51D88A"; AMB = "FFD166"; RED = "FF6B6B"

    for i, w in enumerate([2,28,22,16,16,16,2], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    def section_header(row, title, emoji, bg_color="1E2A3A"):
        ws.row_dimensions[row].height = 20
        ws.merge_cells(f"B{row}:G{row}")
        c = ws.cell(row, 2)
        c.value     = f"  {emoji}  {title}"
        c.font      = Font(bold=True, color=WHT, size=12, name="Calibri")
        c.fill      = _fill(bg_color)
        c.alignment = _al("left", "center")
        return row + 1

    def kv_row(row, label, value, value_color=WHT, bold_val=False):
        ws.row_dimensions[row].height = 15
        bg = BG2 if row % 2 == 0 else BG3
        c_lbl = ws.cell(row, 2)
        c_lbl.value = label; c_lbl.font = _font(False, GRY, 9)
        c_lbl.fill = _fill(bg); c_lbl.alignment = _al("left")
        ws.merge_cells(f"C{row}:G{row}")
        c_val = ws.cell(row, 3)
        c_val.value = value; c_val.font = _font(bold_val, value_color, 10)
        c_val.fill = _fill(bg); c_val.alignment = _al("left")
        return row + 1

    # Titre
    for row in range(1, 5):
        ws.row_dimensions[row].height = 16
        for col in range(1, 8):
            ws.cell(row, col).fill = _fill(BG)
    ws.merge_cells("B2:G3")
    t = ws["B2"]
    t.value = "🏆  RECOMMANDATION & SYNTHÈSE — Guide Achat SUV Hybrides"
    t.font  = Font(bold=True, color=WHT, size=15, name="Calibri")
    t.fill  = _fill(BG); t.alignment = _al("left", "center")
    ws.merge_cells("B4:G4")
    sub = ws["B4"]
    sub.value = f"{len(rows)} annonces analysées · {len(models)} modèles · {date.today().strftime('%d/%m/%Y')}"
    sub.font = _font(False, GRY, 9, True); sub.fill = _fill(BG)

    r = 6

    # ── TOP 3 PODIUM ─────────────────────────────────────────────────────────
    r = section_header(r, "PODIUM — Top 3 meilleurs scores", "🥇", "1E3A2A")
    for i, m in enumerate(models_sorted[:3]):
        medal = ["🥇 MEILLEUR", "🥈 2ème", "🥉 3ème"][i]
        r = kv_row(r, medal, f"{m['marque']} {m['modele']}  —  Score {calc_score(m)}/100  —  {m['prix']:,} €  —  Ret. {round(m['c30']/m['prix']*100)}%",
                   ["FFD700","C0C0C0","CD7F32"][i], True)
    r += 1

    # ── MEILLEUR TCO ─────────────────────────────────────────────────────────
    r = section_header(r, "COÛT TOTAL LE PLUS BAS (achat - revente + entretien 4 ans)", "💰", "1E2A1E")
    r = kv_row(r, "Modèle champion TCO", f"{best_tco['marque']} {best_tco['modele']}", GRN, True)
    r = kv_row(r, "Prix d'achat moyen", f"{best_tco['prix']:,} €")
    r = kv_row(r, "Valeur revente 2030", f"{best_tco['c30']:,} €")
    r = kv_row(r, "Perte de valeur", f"{best_tco['prix'] - best_tco['c30']:,} €")
    r = kv_row(r, "Entretien estimé (4 ans)", f"{ENTRETIEN.get(best_tco['marque'], 650) * 4:,} €")
    r = kv_row(r, "TCO total 4 ans", f"{calc_tco(best_tco):,} €", GRN, True)
    r += 1

    # ── MEILLEURE RETENTION ──────────────────────────────────────────────────
    r = section_header(r, "MEILLEURE RÉTENTION DE VALEUR EN 2030", "📈", "1E1E3A")
    r = kv_row(r, "Modèle champion rétention", f"{best_ret['marque']} {best_ret['modele']}", GRN, True)
    r = kv_row(r, "% valeur conservée en 2030", f"{round(best_ret['c30']/best_ret['prix']*100, 1)} %", GRN, True)
    r = kv_row(r, "Valeur achat → 2030", f"{best_ret['prix']:,} € → {best_ret['c30']:,} €")
    r += 1

    # ── OPPORTUNITÉS & ALERTES ────────────────────────────────────────────────
    r = section_header(r, "OPPORTUNITÉS SOUS LA COTE MARCHÉ (> 5% en dessous)", "🎯", "1A2E1A")
    if sous_cote:
        for ann in sorted(sous_cote, key=lambda x: x["ecart"])[:8]:
            r = kv_row(r, f"{ann['marque']} {ann['modele']} ({ann['annee']})",
                       f"{ann['prix']:,} €  |  Cote réf: {ann['cote_ref']:,} €  |  Écart: {ann['ecart']:+.1f}%  |  {ann['km']:,} km",
                       GRN)
    else:
        r = kv_row(r, "—", "Aucune annonce sous la cote détectée")
    r += 1

    r = section_header(r, "ANNONCES SURÉVALUÉES (> 5% au-dessus de la cote)", "⚠️", "2E1A1A")
    if sur_cote:
        for ann in sorted(sur_cote, key=lambda x: x["ecart"], reverse=True)[:5]:
            r = kv_row(r, f"{ann['marque']} {ann['modele']} ({ann['annee']})",
                       f"{ann['prix']:,} €  |  Cote réf: {ann['cote_ref']:,} €  |  Écart: {ann['ecart']:+.1f}%",
                       RED)
    else:
        r = kv_row(r, "—", "Aucune annonce surévaluée détectée")
    r += 1

    # ── STATS MARCHÉ ─────────────────────────────────────────────────────────
    r = section_header(r, "STATISTIQUES MARCHÉ", "📊", "1E2A3A")
    avg_prix = round(sum(d["prix"] for d in rows) / len(rows))
    avg_km   = round(sum(d["km"]   for d in rows) / len(rows))
    r = kv_row(r, "Nombre total d'annonces",  f"{len(rows)}")
    r = kv_row(r, "Nombre de modèles distincts", f"{len(models)}")
    r = kv_row(r, "Prix moyen toutes marques", f"{avg_prix:,} €")
    r = kv_row(r, "Kilométrage moyen", f"{avg_km:,} km")
    r = kv_row(r, "Marque la + représentée", f"{marques_cnt.most_common(1)[0][0]} ({marques_cnt.most_common(1)[0][1]} annonces)")
    r = kv_row(r, "Annonces sous la cote (>5%)", f"{len(sous_cote)} annonce(s)", GRN if sous_cote else GRY)
    r = kv_row(r, "Annonces sur la cote (>5%)", f"{len(sur_cote)} annonce(s)", RED if sur_cote else GRY)
    r += 1

    # ── CONSEILS D'ACHAT ──────────────────────────────────────────────────────
    r = section_header(r, "CONSEILS STRATÉGIQUES", "💡", "2A1E1A")
    conseils = [
        ("Millésime idéal",
         "Les 2022-2023 ont subi leur grosse décote an1 (−20%). Technologie récente, garantie souvent active, prix 25-30% sous le neuf."),
        ("Hybride vs Diesel",
         "Les hybrides décotent ~2% moins vite/an. Le diesel est sous pression ZFE — évitez les > 100 000 km en diesel."),
        ("Garanties constructeur",
         "Toyota/Lexus : batterie hybride 10 ans. Hyundai : 5 ans. Kia : 7 ans. Achetez toujours en garantie active si possible."),
        ("Négociation",
         f"Les {len(sur_cote)} annonce(s) au-dessus de la cote sont négociables. Ciblez en priorité les annonces sous la cote."),
        ("Coût réel vs prix d'achat",
         f"Le TCO sur 4 ans (achat−revente+entretien) est plus révélateur que le prix affiché. Champion TCO : {best_tco['marque']} {best_tco['modele']} à {calc_tco(best_tco):,} €."),
    ]
    for titre, texte in conseils:
        ws.row_dimensions[r].height = 14
        bg = BG2 if r % 2 == 0 else BG3
        c1 = ws.cell(r, 2); c1.value = titre; c1.font = _font(True, AMB, 9)
        c1.fill = _fill(bg); c1.alignment = _al("left")
        ws.merge_cells(f"C{r}:G{r}")
        c2 = ws.cell(r, 3); c2.value = texte; c2.font = _font(False, WHT, 9)
        c2.fill = _fill(bg); c2.alignment = _al("left", "center", True)
        ws.row_dimensions[r].height = 28
        r += 1

    r += 1
    ws.merge_cells(f"B{r}:G{r}")
    foot = ws.cell(r, 2)
    foot.value = f"⚡ Analyse générée le {datetime.now().strftime('%d/%m/%Y à %H:%M')}  —  Données La Centrale  —  À titre indicatif"
    foot.font = _font(False, GRY, 8, True)
    foot.fill = _fill(BG)
    foot.alignment = _al("center")

    print(f"  ✅ Feuille '{SHEET}' créée")
    return ws


def generer_tco(wb, rows):
    """Crée/recrée la feuille TCO détaillée."""
    SHEET = "🔢 Calcul TCO"
    if SHEET in wb.sheetnames:
        del wb[SHEET]
    ws = wb.create_sheet(SHEET, 3)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "10B981"

    models = agreger_par_modele(rows)
    models_sorted = sorted(models, key=calc_tco)

    BG = "0F1117"; BG2 = "1A1D27"; BG3 = "22263A"
    WHT = "FFFFFF"; GRY = "8899AA"; GRN = "51D88A"; AMB = "FFD166"; RED = "FF6B6B"

    col_widths = [2, 22, 12, 12, 12, 12, 12, 12, 14, 2]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Titre
    for row in range(1, 5):
        ws.row_dimensions[row].height = 16
        for col in range(1, 11):
            ws.cell(row, col).fill = _fill(BG)
    ws.merge_cells("B2:I3")
    t = ws["B2"]
    t.value = "🔢  COÛT TOTAL DE POSSESSION (TCO) — 4 ans"
    t.font = Font(bold=True, color=WHT, size=15, name="Calibri")
    t.fill = _fill(BG); t.alignment = _al("left", "center")
    ws.merge_cells("B4:I4")
    sub = ws["B4"]
    sub.value = "TCO = Prix d'achat − Valeur revente 2030 + Entretien estimé (4 ans)"
    sub.font = _font(False, GRY, 9, True); sub.fill = _fill(BG)

    r = 6
    ws.row_dimensions[r].height = 18
    headers = ["Modèle", "Marque", "Prix achat", "Valeur 2030", "Perte valeur",
               "Entretien 4 ans", "TCO total", "Perte/an"]
    for i, h in enumerate(headers):
        c = ws.cell(r, i + 2)
        c.value = h; c.font = _font(True, "C8D8E8", 8)
        c.fill = _fill("1E2A3A"); c.alignment = _al("center", "center")
        c.border = Border(bottom=Side(style="medium", color="10B981"))

    for idx, m in enumerate(models_sorted):
        r += 1
        ws.row_dimensions[r].height = 15
        bg = BG2 if idx % 2 == 0 else BG3
        entretien = ENTRETIEN.get(m["marque"], 650) * 4
        tco = calc_tco(m)
        perte_val = m["prix"] - m["c30"]
        perte_an  = calc_perte_annuelle(m)
        tco_color = GRN if tco < 8000 else (AMB if tco < 15000 else RED)
        brand_col = BRAND_COLORS_XL.get(m["marque"], BRAND_COLORS_XL["default"])

        vals = [
            (m["modele"],   "left",  WHT,       idx<3,  None),
            (m["marque"],   "left",  brand_col, True,   None),
            (m["prix"],     "right", WHT,       False,  "#,##0"),
            (m["c30"],      "right", GRN,       False,  "#,##0"),
            (perte_val,     "right", AMB,       False,  "#,##0"),
            (entretien,     "right", GRY,       False,  "#,##0"),
            (tco,           "right", tco_color, True,   "#,##0"),
            (perte_an,      "right", RED,       False,  "#,##0"),
        ]
        for col_off, (val, h_al, col, bold, fmt) in enumerate(vals):
            c = ws.cell(r, col_off + 2)
            c.value = val; c.font = _font(bold, col, 9)
            c.fill = _fill(bg); c.alignment = _al(h_al, "center")
            c.border = _border_bottom("2A3040")
            if fmt: c.number_format = fmt

    # Totaux / moyennes
    r += 2
    ws.row_dimensions[r].height = 16
    ws.merge_cells(f"B{r}:C{r}")
    avg_c = ws.cell(r, 2)
    avg_c.value = "Moyenne"; avg_c.font = _font(True, GRY, 9)
    avg_c.fill = _fill("1E2A3A"); avg_c.alignment = _al("right")

    avg_vals = [
        round(sum(m["prix"]           for m in models) / len(models)),
        round(sum(m["c30"]            for m in models) / len(models)),
        round(sum(m["prix"]-m["c30"]  for m in models) / len(models)),
        round(sum(ENTRETIEN.get(m["marque"],650)*4 for m in models) / len(models)),
        round(sum(calc_tco(m)         for m in models) / len(models)),
        round(sum(calc_perte_annuelle(m) for m in models) / len(models)),
    ]
    for i, v in enumerate(avg_vals):
        c = ws.cell(r, i + 4)
        c.value = v; c.font = _font(True, AMB, 9)
        c.fill = _fill("1E2A3A"); c.alignment = _al("right")
        c.number_format = "#,##0"

    ws.conditional_formatting.add(f"I7:I{r-2}", ColorScaleRule(
        start_type="min", start_color="51D88A",
        end_type="max", end_color="FF6B6B"
    ))

    print(f"  ✅ Feuille '{SHEET}' créée ({len(models_sorted)} modèles)")
    return ws

# ============================================================================
# DASHBOARD HTML
# ============================================================================

def generer_html(rows, html_path):
    """Génère un dashboard HTML complet et interactif pour smartphone."""
    models = agreger_par_modele(rows)
    # Sérialiser en JSON sécurisé — évite tout problème de guillemets/apostrophes
    # dans les données qui casseraient le JavaScript inline
    data_js     = json.dumps(rows, ensure_ascii=True)
    models_js   = json.dumps([{**m, "score": calc_score(m), "tco": calc_tco(m),
                                "perte_an": calc_perte_annuelle(m)}
                               for m in models], ensure_ascii=True)
    brands_js   = json.dumps(list(dict.fromkeys(r["marque"] for r in rows)),
                              ensure_ascii=True)
    maj         = datetime.now().strftime("%d/%m/%Y")
    nb          = len(rows)
    nb_models   = len(models)

    html = f"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0">
<title>Guide Achat SUV — Dashboard</title>
<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/4.4.1/chart.umd.min.js"></script>
<link href="https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Sans:wght@300;400;500;600&display=swap" rel="stylesheet">
<style>
:root{{
  --bg:#0d0f14;--surface:#161921;--card:#1c2030;--border:#252a3a;
  --accent:#4f9eff;--accent2:#ff6b6b;--accent3:#51d88a;--accent4:#ffd166;
  --text:#e8ecf4;--muted:#6b7591;
}}
*{{margin:0;padding:0;box-sizing:border-box;-webkit-tap-highlight-color:transparent;}}
body{{background:var(--bg);color:var(--text);font-family:'DM Sans',sans-serif;font-size:14px;overflow-x:hidden;}}
header{{padding:20px 16px 14px;background:linear-gradient(180deg,#111520 0%,transparent 100%);
  position:sticky;top:0;z-index:100;backdrop-filter:blur(12px);border-bottom:1px solid var(--border);}}
header h1{{font-family:'DM Serif Display',serif;font-size:20px;line-height:1.2;}}
header h1 span{{color:var(--accent);font-style:italic;}}
header p{{color:var(--muted);font-size:11px;margin-top:3px;}}
.tabs{{display:flex;gap:6px;padding:12px 16px;overflow-x:auto;scrollbar-width:none;border-bottom:1px solid var(--border);background:var(--surface);}}
.tabs::-webkit-scrollbar{{display:none;}}
.tab{{flex-shrink:0;padding:6px 14px;border-radius:20px;border:1px solid var(--border);
  background:transparent;color:var(--muted);font-size:11px;font-weight:500;cursor:pointer;white-space:nowrap;}}
.tab.active{{background:var(--accent);border-color:var(--accent);color:#fff;}}
.section{{display:none;padding:14px 16px 90px;}}
.section.active{{display:block;}}
.card{{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:16px;margin-bottom:12px;}}
.card-title{{font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:1px;color:var(--muted);margin-bottom:14px;}}
.filter-bar{{display:flex;gap:6px;margin-bottom:12px;overflow-x:auto;scrollbar-width:none;padding-bottom:2px;}}
.filter-bar::-webkit-scrollbar{{display:none;}}
.fbtn{{flex-shrink:0;padding:4px 12px;border-radius:10px;border:1px solid var(--border);
  background:transparent;color:var(--muted);font-size:10px;font-weight:500;cursor:pointer;}}
.fbtn.active{{color:#fff;border-color:transparent;background:var(--accent);}}
.vehicle-list{{display:flex;flex-direction:column;gap:8px;}}
.vc{{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:12px 14px;
  position:relative;overflow:hidden;}}
.vc-bar{{position:absolute;left:0;top:0;bottom:0;width:3px;}}
.vc-top{{display:flex;justify-content:space-between;align-items:flex-start;}}
.vc-name{{font-weight:600;font-size:13px;}}
.vc-sub{{font-size:10px;color:var(--muted);margin-top:1px;}}
.vc-prix{{font-family:'DM Serif Display',serif;font-size:17px;color:var(--accent);text-align:right;}}
.vc-prix small{{font-family:'DM Sans',sans-serif;font-size:9px;color:var(--muted);display:block;}}
.vc-stats{{display:grid;grid-template-columns:repeat(3,1fr);gap:6px;margin-top:10px;}}
.vc-stat{{text-align:center;}}
.vc-stat-v{{font-size:12px;font-weight:600;}}
.vc-stat-l{{font-size:9px;color:var(--muted);margin-top:1px;}}
.score-bar{{margin-top:10px;height:3px;background:var(--border);border-radius:3px;overflow:hidden;}}
.score-fill{{height:100%;border-radius:3px;}}
.score-lbl{{display:flex;justify-content:space-between;margin-top:3px;}}
.score-lbl span,.score-lbl b{{font-size:9px;color:var(--muted);}}
.badge{{display:inline-flex;padding:2px 7px;border-radius:6px;font-size:9px;font-weight:600;}}
.bg{{background:rgba(81,216,138,.15);color:var(--accent3);}}
.bw{{background:rgba(255,209,102,.15);color:var(--accent4);}}
.bb{{background:rgba(255,107,107,.15);color:var(--accent2);}}
.cw{{position:relative;height:200px;margin:2px 0;}}
.cwt{{position:relative;height:260px;margin:2px 0;}}
.tco-row{{display:flex;justify-content:space-between;align-items:center;
  padding:9px 0;border-bottom:1px solid rgba(37,42,58,.5);}}
.tco-row:last-child{{border-bottom:none;}}
.tco-val{{font-size:13px;font-weight:700;}}
.insight{{background:var(--surface);border:1px solid var(--border);border-radius:10px;
  padding:12px;margin-bottom:8px;display:flex;gap:10px;align-items:flex-start;}}
.ii{{width:34px;height:34px;border-radius:9px;display:flex;align-items:center;
  justify-content:center;font-size:17px;flex-shrink:0;background:rgba(79,158,255,.12);}}
.it{{font-size:12px;font-weight:600;margin-bottom:2px;}}
.ix{{font-size:11px;color:var(--muted);line-height:1.5;}}
.legend{{display:flex;flex-wrap:wrap;gap:8px;margin-top:10px;}}
.li{{display:flex;align-items:center;gap:4px;font-size:10px;color:var(--muted);}}
.ld{{width:7px;height:7px;border-radius:50%;}}
.bottom-nav{{position:fixed;bottom:0;left:0;right:0;background:rgba(13,15,20,.96);
  backdrop-filter:blur(16px);border-top:1px solid var(--border);
  display:flex;padding:6px 0 env(safe-area-inset-bottom,6px);z-index:200;}}
.ni{{flex:1;display:flex;flex-direction:column;align-items:center;gap:2px;
  padding:5px 0;cursor:pointer;color:var(--muted);}}
.ni.active{{color:var(--accent);}}
.ni-icon{{font-size:19px;line-height:1;}}
.ni-label{{font-size:8px;font-weight:500;text-transform:uppercase;letter-spacing:.5px;}}
.sl{{font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:1px;color:var(--muted);margin-bottom:10px;}}
.div{{height:1px;background:var(--border);margin:14px 0;}}
</style>
</head>
<body>
<header>
  <h1>Comparatif <span>SUV Hybrides</span></h1>
  <p>{nb} annonces · {nb_models} modèles · {maj}</p>
</header>
<div class="tabs">
  <div class="tab active" onclick="go('classement',this)">🏆 Classement</div>
  <div class="tab" onclick="go('prix',this)">💶 Prix</div>
  <div class="tab" onclick="go('decote',this)">📉 Décote</div>
  <div class="tab" onclick="go('tco',this)">🧮 TCO</div>
  <div class="tab" onclick="go('insights',this)">💡 Conseils</div>
</div>

<div id="s-classement" class="section active">
  <div class="filter-bar" id="fbar"></div>
  <div class="vehicle-list" id="vlist"></div>
</div>

<div id="s-prix" class="section">
  <div class="card"><div class="card-title">Prix moyen par modèle (€)</div><div class="cwt"><canvas id="cPrix"></canvas></div></div>
  <div class="card"><div class="card-title">Prix vs kilométrage — toutes annonces</div><div class="cwt"><canvas id="cScatter"></canvas></div></div>
  <div class="card"><div class="card-title">Répartition des annonces par marque</div><div class="cw"><canvas id="cDonut"></canvas></div></div>
</div>

<div id="s-decote" class="section">
  <div class="card"><div class="card-title">Courbes de valeur 2026 → 2030 par marque</div><div class="cwt"><canvas id="cDecote"></canvas></div><div class="legend" id="lDecote"></div></div>
  <div class="card"><div class="card-title">% valeur conservée en 2030 par modèle</div><div class="cwt"><canvas id="cRet"></canvas></div></div>
  <div class="card"><div class="card-title">Perte annuelle estimée (€/an)</div><div id="perte"></div></div>
</div>

<div id="s-tco" class="section">
  <div class="card"><div class="card-title">Coût total 4 ans (achat + entretien − revente)</div><div class="cwt"><canvas id="cTCO"></canvas></div><p style="font-size:9px;color:var(--muted);margin-top:6px">* Entretien estimé : Dacia 400€/an, Lexus 900€/an, autres 600€/an. Hors assurance et carburant.</p></div>
  <div class="card"><div class="card-title">Classement TCO — du moins au plus cher</div><div id="tcoList"></div></div>
</div>

<div id="s-insights" class="section"><div id="iContent"></div></div>

<div class="bottom-nav">
  <div class="ni active" onclick="go('classement',null,0)"><div class="ni-icon">🏆</div><div class="ni-label">Classement</div></div>
  <div class="ni" onclick="go('prix',null,1)"><div class="ni-icon">💶</div><div class="ni-label">Prix</div></div>
  <div class="ni" onclick="go('decote',null,2)"><div class="ni-icon">📉</div><div class="ni-label">Décote</div></div>
  <div class="ni" onclick="go('tco',null,3)"><div class="ni-icon">🧮</div><div class="ni-label">TCO</div></div>
  <div class="ni" onclick="go('insights',null,4)"><div class="ni-icon">💡</div><div class="ni-label">Conseils</div></div>
</div>

<script>
// Données injectées directement (placeholder remplacé à la génération)
const RAW=%%RAW%%;
const M=%%MODELS%%;
const BRANDS=%%BRANDS%%;
const ENTRETIEN={{Toyota:600,Lexus:900,Dacia:400,Hyundai:600,Kia:600,Honda:650,Mazda:650,Peugeot:700,Renault:700,default:650}};
const BC={{Toyota:"#e8463a",Lexus:"#a78bfa",Dacia:"#51d88a",Hyundai:"#ffd166",Kia:"#f97316",Honda:"#0ea5e9",Mazda:"#ec4899",Peugeot:"#10b981",Renault:"#fbbf24",default:"#4f9eff"}};
const BB={{Toyota:"rgba(232,70,58,.15)",Lexus:"rgba(167,139,250,.15)",Dacia:"rgba(81,216,138,.15)",Hyundai:"rgba(255,209,102,.15)",Kia:"rgba(249,115,22,.15)",Honda:"rgba(14,165,233,.15)",Mazda:"rgba(236,72,153,.15)",Peugeot:"rgba(16,185,129,.15)",Renault:"rgba(251,191,36,.15)",default:"rgba(79,158,255,.15)"}};
const bc=b=>BC[b]||BC.default, bb=b=>BB[b]||BB.default;
const fmt=n=>n.toLocaleString('fr-FR');
let ci={{}},ab="all";

function go(n,t,i){{
  document.querySelectorAll('.section').forEach(s=>s.classList.remove('active'));
  document.getElementById('s-'+n).classList.add('active');
  document.querySelectorAll('.tab').forEach(x=>x.classList.remove('active'));
  if(t)t.classList.add('active');
  else document.querySelectorAll('.tab')[i||0].classList.add('active');
  document.querySelectorAll('.ni').forEach((x,j)=>x.classList.toggle('active',j===(i??['classement','prix','decote','tco','insights'].indexOf(n))));
  if(!ci[n]){{ci[n]=1;setTimeout(()=>initS(n),60);}}
}}

// ── Classement ──────────────────────────────────────────────────────────────
function buildFilter(){{
  const b=document.getElementById('fbar');
  b.innerHTML='<button class="fbtn active" onclick="fb(\'all\',this)">Tous</button>'+
    BRANDS.map(x=>`<button class="fbtn" onclick="fb('${{x}}',this)">${{x}}</button>`).join('');
}}
function fb(br,btn){{
  ab=br;
  document.querySelectorAll('#fbar .fbtn').forEach(x=>x.classList.remove('active'));
  btn.classList.add('active');
  document.querySelectorAll('.vc').forEach(c=>{{c.style.display=(br==='all'||c.dataset.b===br)?'':'none';}});
}}
function buildClass(){{
  buildFilter();
  const l=document.getElementById('vlist');
  const ms=[...M].sort((a,b)=>b.score-a.score);
  ms.forEach((m,i)=>{{
    const r=Math.round(m.c30/m.prix*100);
    const e=m.cote_ref?Math.round((m.prix-m.cote_ref)/m.cote_ref*100):null;
    let badge='';
    if(e!==null){{
      if(e<-5)badge=`<span class="badge bg">↓${{Math.abs(e)}}% sous cote</span>`;
      else if(e>5)badge=`<span class="badge bb">↑${{e}}% sur cote</span>`;
      else badge=`<span class="badge bw">≈ cote marché</span>`;
    }}
    const sc=m.score>=65?'var(--accent3)':m.score>=45?'var(--accent4)':'var(--accent2)';
    const med=i===0?'🥇 ':i===1?'🥈 ':i===2?'🥉 ':'';
    l.innerHTML+=`<div class="vc" data-b="${{m.marque}}">
      <div class="vc-bar" style="background:${{bc(m.marque)}}"></div>
      <div style="padding-left:6px">
        <div class="vc-top">
          <div><div class="vc-name">${{med}}${{m.modele}}</div><div class="vc-sub">${{m.marque}} · ${{m.energie}} · ${{m.puissance}}ch · ${{m.count}} ann.</div></div>
          <div class="vc-prix">${{fmt(m.prix)}} €<small>prix moy.</small></div>
        </div>
        <div class="vc-stats">
          <div class="vc-stat"><div class="vc-stat-v">${{(m.km/1000).toFixed(0)}} k km</div><div class="vc-stat-l">Km moy.</div></div>
          <div class="vc-stat"><div class="vc-stat-v" style="color:var(--accent3)">${{r}}%</div><div class="vc-stat-l">Valeur 2030</div></div>
          <div class="vc-stat"><div class="vc-stat-v">${{fmt(m.tco)}} €</div><div class="vc-stat-l">TCO 4 ans</div></div>
        </div>
        <div class="score-bar"><div class="score-fill" style="width:${{m.score}}%;background:${{sc}}"></div></div>
        <div class="score-lbl"><span>${{badge}}</span><b>Score ${{m.score}}/100</b></div>
      </div>
    </div>`;
  }});
}}

// ── Init sections ───────────────────────────────────────────────────────────
function initS(n){{
  if(n==='prix')   initPrix();
  if(n==='decote') initDecote();
  if(n==='tco')    initTCO();
  if(n==='insights')buildInsights();
}}

// ── Prix ────────────────────────────────────────────────────────────────────
function initPrix(){{
  const ms=[...M].sort((a,b)=>a.prix-b.prix);
  new Chart(document.getElementById('cPrix').getContext('2d'),{{
    type:'bar',
    data:{{labels:ms.map(m=>m.modele),datasets:[{{data:ms.map(m=>m.prix),
      backgroundColor:ms.map(m=>bb(m.marque)),borderColor:ms.map(m=>bc(m.marque)),
      borderWidth:1.5,borderRadius:5}}]}},
    options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{display:false}},tooltip:{{callbacks:{{label:c=>` ${{fmt(c.raw)}} €`}}}}}},
      scales:{{
        x:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}},
        y:{{grid:{{display:false}},ticks:{{color:'#e8ecf4',font:{{size:10}}}}}}
      }}
    }}
  }});
  new Chart(document.getElementById('cScatter').getContext('2d'),{{
    type:'scatter',
    data:{{datasets:BRANDS.map(b=>{{return{{label:b,
      data:RAW.filter(d=>d.marque===b).map(d=>{{return{{x:d.km,y:d.prix,label:d.modele}}}}),
      backgroundColor:bb(b),borderColor:bc(b),pointRadius:5,pointHoverRadius:7}};}})}},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{labels:{{color:'#6b7591',font:{{size:9}},boxWidth:8,padding:8}}}},
        tooltip:{{callbacks:{{label:c=>`${{c.dataset.label}} — ${{fmt(c.raw.y)}}€ / ${{fmt(c.raw.x)}}km`}}}}}},
      scales:{{
        x:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k'}}}},
        y:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}}
      }}
    }}
  }});
  const cnt={{}};RAW.forEach(d=>{{cnt[d.marque]=(cnt[d.marque]||0)+1;}});
  new Chart(document.getElementById('cDonut').getContext('2d'),{{
    type:'doughnut',
    data:{{labels:Object.keys(cnt),datasets:[{{data:Object.values(cnt),
      backgroundColor:Object.keys(cnt).map(b=>bc(b)),
      borderColor:'#1c2030',borderWidth:2}}]}},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{position:'right',labels:{{color:'#6b7591',font:{{size:10}},padding:8}}}},
        tooltip:{{callbacks:{{label:c=>`${{c.label}}: ${{c.raw}} annonces`}}}}}}}}
  }});
}}

// ── Décote ──────────────────────────────────────────────────────────────────
function initDecote(){{
  const bm={{}};
  M.forEach(m=>{{
    if(!bm[m.marque])bm[m.marque]={{p:[],c27:[],c28:[],c29:[],c30:[]}};
    bm[m.marque].p.push(m.prix);bm[m.marque].c27.push(m.c27);
    bm[m.marque].c28.push(m.c28);bm[m.marque].c29.push(m.c29);bm[m.marque].c30.push(m.c30);
  }});
  const avg=a=>Math.round(a.reduce((x,y)=>x+y)/a.length);
  new Chart(document.getElementById('cDecote').getContext('2d'),{{
    type:'line',
    data:{{labels:['Achat (2026)','2027','2028','2029','2030'],
      datasets:Object.entries(bm).map(([b,d])=>{{return{{
        label:b,data:[avg(d.p),avg(d.c27),avg(d.c28),avg(d.c29),avg(d.c30)],
        borderColor:bc(b),backgroundColor:'transparent',tension:0.4,
        pointBackgroundColor:bc(b),pointRadius:4,borderWidth:2.5}};}})}},
    options:{{responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{display:false}},
        tooltip:{{callbacks:{{label:c=>`${{c.dataset.label}}: ${{fmt(c.raw)}} €`}}}}}},
      scales:{{
        x:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}}}}}},
        y:{{grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}}
      }}
    }}
  }});
  const lg=document.getElementById('lDecote');
  Object.keys(bm).forEach(b=>{{lg.innerHTML+=`<div class="li"><div class="ld" style="background:${{bc(b)}}"></div>${{b}}</div>`;}});
  const ms=[...M].sort((a,b)=>(b.c30/b.prix)-(a.c30/a.prix));
  new Chart(document.getElementById('cRet').getContext('2d'),{{
    type:'bar',
    data:{{labels:ms.map(m=>m.modele),datasets:[{{data:ms.map(m=>Math.round(m.c30/m.prix*100)),
      backgroundColor:ms.map(m=>bb(m.marque)),borderColor:ms.map(m=>bc(m.marque)),
      borderWidth:1.5,borderRadius:4}}]}},
    options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{display:false}},tooltip:{{callbacks:{{label:c=>`${{c.raw}}% conservé`}}}}}},
      scales:{{
        x:{{min:0,max:100,grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>v+'%'}}}},
        y:{{grid:{{display:false}},ticks:{{color:'#e8ecf4',font:{{size:9}}}}}}
      }}
    }}
  }});
  let ph='';
  [...M].sort((a,b)=>a.perte_an-b.perte_an).forEach(m=>{{
    const pct=Math.round((m.prix-m.c30)/m.prix*100);
    const col=m.perte_an<2000?'var(--accent3)':m.perte_an<4000?'var(--accent4)':'var(--accent2)';
    ph+=`<div class="tco-row">
      <div>
        <div style="font-size:11px;font-weight:600">
          <span style="display:inline-block;width:6px;height:6px;border-radius:50%;background:${{bc(m.marque)}};margin-right:5px;vertical-align:middle"></span>
          ${{m.modele}} <span style="color:var(--muted);font-weight:400">(${{m.marque}})</span>
        </div>
        <div style="font-size:9px;color:var(--muted)">${{pct}}% perdu sur 4 ans</div>
      </div>
      <div style="color:${{col}};font-weight:700;font-size:13px">${{fmt(m.perte_an)}} €/an</div>
    </div>`;
  }});
  document.getElementById('perte').innerHTML=ph;
}}

// ── TCO ─────────────────────────────────────────────────────────────────────
function initTCO(){{
  const ent=m=>(ENTRETIEN[m.marque]||ENTRETIEN.default)*4;
  const ms=[...M].sort((a,b)=>a.tco-b.tco);
  new Chart(document.getElementById('cTCO').getContext('2d'),{{
    type:'bar',
    data:{{labels:ms.map(m=>m.modele),datasets:[
      {{label:'Perte valeur',data:ms.map(m=>m.prix-m.c30),
        backgroundColor:ms.map(m=>bb(m.marque)),borderColor:ms.map(m=>bc(m.marque)),
        borderWidth:1.5,borderRadius:{{topLeft:0,topRight:0,bottomLeft:4,bottomRight:4}}}},
      {{label:'Entretien 4 ans',data:ms.map(m=>ent(m)),
        backgroundColor:'rgba(107,117,145,.2)',borderColor:'rgba(107,117,145,.5)',
        borderWidth:1,borderRadius:{{topLeft:4,topRight:4,bottomLeft:0,bottomRight:0}}}}
    ]}},
    options:{{indexAxis:'y',responsive:true,maintainAspectRatio:false,
      plugins:{{legend:{{labels:{{color:'#6b7591',font:{{size:9}},boxWidth:8}}}},
        tooltip:{{callbacks:{{label:c=>`${{c.dataset.label}}: ${{fmt(c.raw)}} €`}}}}}},
      scales:{{
        x:{{stacked:true,grid:{{color:'#252a3a'}},ticks:{{color:'#6b7591',font:{{size:9}},callback:v=>(v/1000)+'k€'}}}},
        y:{{stacked:true,grid:{{display:false}},ticks:{{color:'#e8ecf4',font:{{size:9}}}}}}
      }}
    }}
  }});
  let th='';
  ms.forEach((m,i)=>{{
    const col=m.tco<8000?'var(--accent3)':m.tco<15000?'var(--accent4)':'var(--accent2)';
    const med=i===0?'🥇 ':i===1?'🥈 ':i===2?'🥉 ':'';
    th+=`<div class="tco-row">
      <div>
        <div style="font-size:11px;font-weight:600">${{med}}
          <span style="display:inline-block;width:6px;height:6px;border-radius:50%;background:${{bc(m.marque)}};margin-right:4px;vertical-align:middle"></span>
          ${{m.modele}}
        </div>
        <div style="font-size:9px;color:var(--muted)">${{m.marque}} · achat ${{fmt(m.prix)}} € · revente ${{fmt(m.c30)}} €</div>
      </div>
      <div class="tco-val" style="color:${{col}}">${{fmt(m.tco)}} €</div>
    </div>`;
  }});
  document.getElementById('tcoList').innerHTML=th;
}}

// ── Insights ─────────────────────────────────────────────────────────────────
function buildInsights(){{
  const ms=[...M].sort((a,b)=>b.score-a.score);
  const best=ms[0], bestT=[...M].sort((a,b)=>a.tco-b.tco)[0];
  const bestR=[...M].sort((a,b)=>(b.c30/b.prix)-(a.c30/a.prix))[0];
  const sl=RAW.filter(d=>d.cote_ref&&d.ecart<-5);
  const su=RAW.filter(d=>d.cote_ref&&d.ecart>5);
  const avgPrix=Math.round(RAW.reduce((s,d)=>s+d.prix,0)/RAW.length);

  let html=`<div class="sl">Recommandations</div>`;
  const ins=[
    ['🏆','Meilleur score global',
     `<strong>${{best.modele}} (${{best.marque}})</strong> obtient le meilleur équilibre avec un score de <strong>${{best.score}}/100</strong>. Prix moyen : <strong>${{fmt(best.prix)}} €</strong> · Retient <strong>${{Math.round(best.c30/best.prix*100)}}%</strong> de valeur en 2030.`],
    ['💰','Coût total le plus bas sur 4 ans',
     `<strong>${{bestT.modele}} (${{bestT.marque}})</strong> coûte au total <strong>${{fmt(bestT.tco)}} €</strong> sur 4 ans (achat ${{fmt(bestT.prix)}} € − revente ${{fmt(bestT.c30)}} € + entretien).`],
    ['📈','Meilleure rétention de valeur',
     `<strong>${{bestR.modele}} (${{bestR.marque}})</strong> conserve <strong>${{Math.round(bestR.c30/bestR.prix*100)}}%</strong> de sa valeur en 2030. Idéal si vous revendez dans 4 ans.`],
    ['🎯',`${{sl.length}} annonce${{sl.length>1?'s':''}} sous la cote (>5%)`,
     sl.length>0?`Opportunités : ${{[...new Set(sl.map(d=>d.modele))].slice(0,4).join(', ')}}. Négociez encore — ces vendeurs sont ouverts.`:'Aucune annonce significativement sous la cote détectée actuellement.'],
    sl.length===0?null:['⚠️',`${{su.length}} annonce${{su.length>1?'s':''}} surévaluée${{su.length>1?'s':''}}`,
     `À éviter ou fortement négocier : ${{[...new Set(su.map(d=>d.modele))].slice(0,3).join(', ')}}.`],
  ].filter(Boolean);

  ins.forEach(([icon,title,text])=>{{
    html+=`<div class="insight"><div class="ii">${{icon}}</div><div><div class="it">${{title}}</div><div class="ix">${{text}}</div></div></div>`;
  }});

  html+=`<div class="div"></div><div class="sl">À savoir pour bien acheter</div>`;
  [
    ['📅','Millésime idéal : 2022-2023',
     'Ces années ont déjà absorbé la grosse décote de 1ère année (−20%). Technologie récente, garantie souvent encore active, prix 25-30% sous le neuf.'],
    ['🔋','Hybride vs Diesel',
     'Les hybrides décotent ~2% moins vite par an. Le diesel est sous pression ZFE — évitez les > 100 000 km ou les zones à circulation restreinte.'],
    ['🛡️','Garanties constructeur',
     'Toyota/Lexus : batterie hybride 10 ans. Hyundai : 5 ans. Kia : 7 ans. Un véhicule encore sous garantie se revend mieux et vous protège contre les pannes.'],
    ['📊','Prix moyen du marché',
     `Toutes marques confondues, le prix moyen des annonces analysées est de <strong>${{fmt(avgPrix)}} €</strong>. Référence utile pour négocier.`],
    ['🔍','Comment utiliser ce dashboard',
     'Onglet Classement : vue d\'ensemble avec score. Onglet Décote : choisissez ce qui perd le moins de valeur. Onglet TCO : le vrai coût. Les annonces sous la cote sont vos meilleures cibles.'],
  ].forEach(([icon,title,text])=>{{
    html+=`<div class="insight"><div class="ii">${{icon}}</div><div><div class="it">${{title}}</div><div class="ix">${{text}}</div></div></div>`;
  }});

  document.getElementById('iContent').innerHTML=html;
}}

// ── Init ────────────────────────────────────────────────────────────────────
Chart.defaults.color='#6b7591';
Chart.defaults.borderColor='#252a3a';
buildClass();
</script>
</body>
</html>"""


    # Injecter les données via remplacement de marqueurs
    # (évite tout problème de guillemets dans le f-string Python)
    html = html.replace("%%RAW%%",    data_js)
    html = html.replace("%%MODELS%%", models_js)
    html = html.replace("%%BRANDS%%", brands_js)


    html_path.write_text(html, encoding="utf-8")
    print(f"  ✅ Dashboard HTML : {html_path.name}  ({nb} annonces, {nb_models} modèles)")

# ============================================================================
# MAIN
# ============================================================================

# ============================================================================
# MAIN
# ============================================================================

def _build_parser():
    parser = argparse.ArgumentParser(description="Scraper La Centrale → Excel SUV hybrides")
    parser.add_argument("--excel",   default=EXCEL_FILE)
    parser.add_argument("--max",     type=int, default=MAX_ANNONCES)
    parser.add_argument("--modeles", nargs="*")
    parser.add_argument("--visible", action="store_true",
                        help="Ouvrir Brave en mode visible (recommandé si 0 résultats)")
    parser.add_argument("--headless", action="store_true",
                        help="Forcer le mode invisible")
    parser.add_argument("--browser-path",
                        help="Chemin complet vers Brave/Chrome (utile sur Mac ou si le navigateur n'est pas detecte)")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--from-excel", action="store_true",
                        help="Régénère HTML et pages Excel depuis le fichier existant, sans scraper")
    return parser


def init_main(
    excel=EXCEL_FILE,
    max_annonces=MAX_ANNONCES,
    modeles=None,
    visible=True,
    headless=False,
    browser_path=None,
    dry_run=False,
    from_excel=False,
):
    cli = ["--excel", str(excel), "--max", str(max_annonces)]
    if modeles:
        cli.append("--modeles")
        cli.extend(modeles if isinstance(modeles, list) else [str(modeles)])
    if visible:
        cli.append("--visible")
    if headless:
        cli.append("--headless")
    if browser_path:
        cli.extend(["--browser-path", str(browser_path)])
    if dry_run:
        cli.append("--dry-run")
    if from_excel:
        cli.append("--from-excel")
    return main(cli)


int_main = init_main


def main(argv=None):
    args = _build_parser().parse_args(argv)

    print("\n" + "█"*55)
    print("  GUIDE ACHAT VÉHICULE — Scraper Selenium")
    print(f"  Démarrage : {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    print("█"*55)

    modeles = MODELES_A_SCRAPER
    if args.modeles:
        filtres = [f.lower() for f in args.modeles]
        modeles = [m for m in MODELES_A_SCRAPER
                   if any(f in (m["marque"] + " " + m["modele"]).lower() for f in filtres)]
        if not modeles:
            print(f"\n⚠️  Aucun modèle trouvé. Disponibles :")
            for m in MODELES_A_SCRAPER:
                print(f"     • {m['marque']} {m['modele']}")
            sys.exit(1)
        print(f"\n  Modèles : {[m['marque']+' '+m['modele'] for m in modeles]}")

    mode_visible = args.visible or not args.headless
    print(f"  Mode : {'visible' if mode_visible else 'invisible — utilisez --visible si 0 résultats'}")
    print(f"  Max  : {args.max} annonces/modèle")

    # ── Mode --from-excel : régénère tout depuis l'Excel sans scraper ────────
    if args.from_excel:
        print(f"\n  📂 Mode --from-excel : lecture de {args.excel}")
        from openpyxl import load_workbook as _lw
        wb_fe, rows_fe = lire_donnees(Path(args.excel))
        print(f"  ✅ {len(rows_fe)} annonces chargées")
        print("  📊 Génération des analyses Excel...")
        generer_comparatif(wb_fe, rows_fe)
        generer_recommandation(wb_fe, rows_fe)
        generer_tco(wb_fe, rows_fe)
        wb_fe.save(args.excel)
        print("  📱 Génération du dashboard HTML...")
        generer_html(rows_fe, Path(args.excel).with_suffix(".html"))
        print(f"  ✅ Tout régénéré depuis {args.excel}\n")
        return

    # ⚠️  Si 0 résultats avec le mode invisible, relancez avec --visible
    chrome  = ChromeDriver(headless=not mode_visible, browser_path=args.browser_path)
    scraper = LaCentraleSeleniumScraper(chrome, max_annonces=args.max)
    updater = ExcelUpdater(args.excel) if not args.dry_run else None

    resultats = {}
    t_start = time.time()

    try:
        for i, modele_config in enumerate(modeles):
            label    = modele_config["marque"] + " " + modele_config["modele"]
            annonces = scraper.scraper_modele(modele_config)

            if args.dry_run:
                print(f"  [DRY RUN] {len(annonces)} annonces non écrites")
                resultats[label] = len(annonces)
            else:
                nb = updater.ajouter_annonces(annonces, modele_config)
                resultats[label] = nb

            if i < len(modeles) - 1:
                delai = random.uniform(*DELAI_MODELES)
                print(f"\n  ⏳ Pause {delai:.0f}s...")
                time.sleep(delai)

    except KeyboardInterrupt:
        print("\n\n⚠️  Interruption — sauvegarde en cours...")
    finally:
        chrome.quit()

    if not args.dry_run and updater:
        updater.sauvegarder()

    print("\n" + "═"*55)
    print("  RAPPORT FINAL")
    print("═"*55)
    total = 0
    for label, nb in resultats.items():
        print(f"  {label:<38}  +{nb:3d}")
        total += nb
    print("─"*55)
    print(f"  {'TOTAL':<38}  +{total:3d}")
    print(f"  Durée : {time.time()-t_start:.0f}s")
    print("═"*55)
    print(f"\n  ✅ Terminé à {datetime.now().strftime('%H:%M:%S')}\n")


if __name__ == "__main__":
    main()
