#!/usr/bin/env python3
"""
=============================================================================
  DASHBOARD OFFRES DATA/BI — Scraper LinkedIn (VERSION SELENIUM) v2
=============================================================================
  Scrape les offres d'emploi LinkedIn dans les domaines Data & BI,
  analyse les outils demandés, et génère un dashboard HTML + Excel.
  
  NOUVEAUTÉS v2 :
  - Section Salaires par domaine et par niveau (junior/confirmé/senior)
  - Box plots interactifs des fourchettes salariales
  - Indicateurs KPI salariaux
  - Sources documentées avec liens
  - Nouveau domaine : Data Project Manager / Chef de Projet Data

  Installation (une seule fois) :
    pip install selenium webdriver-manager beautifulsoup4 lxml openpyxl

  Prérequis : Google Chrome ou Brave installé.

  Usage :
    python linkedin_jobs_scraper_v2.py
    python linkedin_jobs_scraper_v2.py --max 200
    python linkedin_jobs_scraper_v2.py --visible
    python linkedin_jobs_scraper_v2.py --dry-run
=============================================================================
"""

import argparse
import json
import os
import re
import sys
import time
import random
import hashlib
from datetime import datetime, timedelta
from pathlib import Path
from collections import defaultdict, Counter

# ============================================================================
#  PARAMÈTRES
# ============================================================================

class PARAMS:
    DOSSIER_SORTIE  = "/Users/ericjasp/Documents/analyse_offre_emploi"
    NOM_HTML        = "linkedin_data_dashboard.html"
    NOM_EXCEL       = "linkedin_data_dashboard.xlsx"
    NOM_CACHE       = "linkedin_jobs_cache.json"
    MAX_OFFRES      = 300
    JOURS           = 60
    PAYS            = "France"
    DELAI_PAGES     = (3.0, 7.0)
    DELAI_DOMAINES  = (10, 20)
    GENERER_EXCEL   = True
    CHROME_VISIBLE  = False


# ============================================================================
#  DONNÉES SALARIALES PAR DOMAINE ET PAR NIVEAU (France 2025-2026, brut annuel €)
#  Sources documentées avec URLs
# ============================================================================

SALAIRES_DATA = {
    "bi": {
        "label": "Business Intelligence",
        "emoji": "📊",
        "couleur": "#6366f1",
        "niveaux": {
            "Junior (0-2 ans)":    {"min": 35000, "median": 40000, "max": 48000, "q1": 37000, "q3": 44000},
            "Confirmé (3-5 ans)":  {"min": 44000, "median": 52000, "max": 62000, "q1": 47000, "q3": 57000},
            "Senior (5+ ans)":     {"min": 58000, "median": 68000, "max": 82000, "q1": 62000, "q3": 75000},
        },
        "sources": [
            {"label": "Glassdoor BI Analyst France 2025", "url": "https://www.glassdoor.fr/Salaires/bi-analyst-salaire-SRCH_KO0,10.htm"},
            {"label": "Jeveuxetredatascientist.fr – Benchmark 2025-2026", "url": "https://www.jeveuxetredatascientist.fr/data-analyst-salaire-tout-savoir/"},
            {"label": "Licorne Society – Salaires Data 2026", "url": "https://www.licornesociety.com/blog/salaires-data"},
        ],
        "note": "Prime Paris ~12-15%. Finance/tech offrent +20%.",
    },
    "data_analyst": {
        "label": "Data Analyst",
        "emoji": "🔍",
        "couleur": "#8b5cf6",
        "niveaux": {
            "Junior (0-2 ans)":    {"min": 32000, "median": 41000, "max": 48000, "q1": 36000, "q3": 44000},
            "Confirmé (3-5 ans)":  {"min": 45000, "median": 52000, "max": 62000, "q1": 48000, "q3": 57000},
            "Senior (5+ ans)":     {"min": 58000, "median": 66500, "max": 80000, "q1": 62000, "q3": 73000},
        },
        "sources": [
            {"label": "Glassdoor – Data Analyst France Avr. 2026", "url": "https://www.glassdoor.fr/Salaires/data-analyst-salaire-SRCH_KO0,12.htm"},
            {"label": "La Capsule – Salaire Data Analyst 2025", "url": "https://www.lacapsule.academy/articles/salaire-data-analyst-ce-que-vous-devez-savoir-en-2025"},
            {"label": "Jeveuxetredatascientist.fr – Benchmark 2025-2026", "url": "https://www.jeveuxetredatascientist.fr/data-analyst-salaire-tout-savoir/"},
            {"label": "Coursera – Guide salaires Data Analyst 2026", "url": "https://www.coursera.org/fr-FR/articles/how-much-do-data-analysts-make-salary-guide"},
            {"label": "ESIEA – Grille salaires Data Analyst 2026", "url": "https://www.esiea.fr/salaire-data-analyst/"},
        ],
        "note": "Médiane Paris ≈ 54 487 € vs 37 798 € à Lyon (+27%). SQL/Python +10-20%.",
    },
    "data_engineering": {
        "label": "Data Engineering",
        "emoji": "⚙️",
        "couleur": "#0ea5e9",
        "niveaux": {
            "Junior (0-2 ans)":    {"min": 38000, "median": 44000, "max": 52000, "q1": 40000, "q3": 48000},
            "Confirmé (3-5 ans)":  {"min": 50000, "median": 58000, "max": 70000, "q1": 53000, "q3": 64000},
            "Senior (5+ ans)":     {"min": 65000, "median": 72000, "max": 90000, "q1": 68000, "q3": 82000},
        },
        "sources": [
            {"label": "Jedha – Salaire Data Engineer 2026", "url": "https://www.jedha.co/formation-data/salaire-data-engineer"},
            {"label": "Liora – Salaire Data Engineer 2026", "url": "https://liora.io/salaire-data-engineer"},
            {"label": "Jeveuxetredatascientist.fr – Benchmark 2025-2026", "url": "https://www.jeveuxetredatascientist.fr/data-analyst-salaire-tout-savoir/"},
            {"label": "Licorne Society – Salaires Data 2026", "url": "https://www.licornesociety.com/blog/salaires-data"},
        ],
        "note": "Métier le plus rémunérateur en moyenne (dépasse Data Scientist). Cloud +5-10%.",
    },
    "data_science": {
        "label": "Data Science",
        "emoji": "🤖",
        "couleur": "#10b981",
        "niveaux": {
            "Junior (0-2 ans)":    {"min": 38000, "median": 46000, "max": 55000, "q1": 41000, "q3": 50000},
            "Confirmé (3-5 ans)":  {"min": 50000, "median": 58000, "max": 72000, "q1": 53000, "q3": 65000},
            "Senior (5+ ans)":     {"min": 65000, "median": 75000, "max": 100000, "q1": 68000, "q3": 88000},
        },
        "sources": [
            {"label": "Data Recrutement – Salaire Data Scientist 2025", "url": "https://datarecrutement.fr/actualites/metiers/le-salaire-du-data-scientist-ml-ia-nlp-dl/"},
            {"label": "Coursera – Salaire Data Scientist France 2026", "url": "https://www.coursera.org/fr-FR/articles/how-much-do-data-analysts-make-salary-guide"},
            {"label": "Jeveuxetredatascientist.fr – Benchmark 2025-2026", "url": "https://www.jeveuxetredatascientist.fr/data-analyst-salaire-tout-savoir/"},
        ],
        "note": "Finance-tech : jusqu'à 100k€. +14% d'augmentation en 2025 (Data Recrutement).",
    },
    "data_governance": {
        "label": "Data Governance / Management",
        "emoji": "🛡️",
        "couleur": "#f59e0b",
        "niveaux": {
            "Junior (0-2 ans)":    {"min": 33000, "median": 38000, "max": 46000, "q1": 35000, "q3": 42000},
            "Confirmé (3-5 ans)":  {"min": 45000, "median": 53000, "max": 65000, "q1": 48000, "q3": 59000},
            "Senior (5+ ans)":     {"min": 58000, "median": 70000, "max": 90000, "q1": 62000, "q3": 80000},
        },
        "sources": [
            {"label": "Jedha – Salaire Data Manager 2026", "url": "https://www.jedha.co/formation-data/salaire-data-manager-2023"},
            {"label": "Data Recrutement – Salaire Data Manager", "url": "https://datarecrutement.fr/actualites/metiers/le-salaire-du-data-manager-sql-python/"},
            {"label": "Licorne Society – Salaires Data 2026", "url": "https://www.licornesociety.com/blog/salaires-data"},
        ],
        "note": "CDO/Head of Data : 80k-120k+. Poste pénurique surtout en senior.",
    },
    "analytics_engineer": {
        "label": "Analytics Engineering",
        "emoji": "🔧",
        "couleur": "#ec4899",
        "niveaux": {
            "Junior (0-2 ans)":    {"min": 38000, "median": 44000, "max": 52000, "q1": 40000, "q3": 48000},
            "Confirmé (3-5 ans)":  {"min": 50000, "median": 57000, "max": 68000, "q1": 53000, "q3": 63000},
            "Senior (5+ ans)":     {"min": 63000, "median": 72000, "max": 85000, "q1": 66000, "q3": 78000},
        },
        "sources": [
            {"label": "Jeveuxetredatascientist.fr – Analytics Engineer", "url": "https://www.jeveuxetredatascientist.fr/data-analyst-salaire-tout-savoir/"},
            {"label": "Licorne Society – Salaires Data 2026", "url": "https://www.licornesociety.com/blog/salaires-data"},
            {"label": "Ziggourat – Salaires Data 2025", "url": "https://www.ziggourat.com/b/data-et-ia/data-analyst-salaire/"},
        ],
        "note": "+5-10% vs Data Analyst standard. dbt + cloud très valorisés.",
    },
    "data_pm": {
        "label": "Data Project Manager",
        "emoji": "📋",
        "couleur": "#f97316",
        "niveaux": {
            "Junior (0-2 ans)":    {"min": 36000, "median": 42000, "max": 50000, "q1": 38000, "q3": 46000},
            "Confirmé (3-5 ans)":  {"min": 48000, "median": 56000, "max": 68000, "q1": 51000, "q3": 62000},
            "Senior (5+ ans)":     {"min": 62000, "median": 72000, "max": 90000, "q1": 65000, "q3": 82000},
        },
        "sources": [
            {"label": "Glassdoor – Chef de projet DATA France Avr. 2026", "url": "https://www.glassdoor.fr/Salaires/chef-de-projet-data-salaire-SRCH_KO0,19.htm"},
            {"label": "Glassdoor – Data Project Manager France 2026", "url": "https://www.glassdoor.fr/Salaires/data-project-manager-salaire-SRCH_KO0,20.htm"},
            {"label": "Talent.com – Data Project Manager France", "url": "https://fr.talent.com/salary?job=data+project+manager"},
            {"label": "Jedha – Salaire Data Manager 2026", "url": "https://www.jedha.co/formation-data/salaire-data-manager-2023"},
            {"label": "LearnThings – Salaire Chef de Projet 2025", "url": "https://www.learnthings.fr/quel-est-le-salaire-dun-chef-de-projet/"},
        ],
        "note": "Glassdoor : 51 320 € moyen (Chef de Projet DATA) / 56 900 € (Data PM). Certif PMP/Prince2 +10-20%.",
    },
}


# ============================================================================
#  DOMAINES & MOTS-CLÉS DE RECHERCHE
# ============================================================================

DOMAINES_CONFIG = [
    {
        "id":       "bi",
        "label":    "Business Intelligence",
        "emoji":    "📊",
        "couleur":  "#6366f1",
        "queries":  ["Business Intelligence analyst", "BI analyst", "BI developer"],
        "keywords": ["Power BI", "Tableau", "QlikSense", "Qlik", "Looker", "MicroStrategy",
                     "SSRS", "SSAS", "DAX", "MDX", "Cognos", "SAP BusinessObjects",
                     "Metabase", "Superset", "Grafana", "Sisense"],
    },
    {
        "id":       "data_analyst",
        "label":    "Data Analyst",
        "emoji":    "🔍",
        "couleur":  "#8b5cf6",
        "queries":  ["Data Analyst", "analyste données", "data analysis"],
        "keywords": ["SQL", "Python", "R", "Excel", "Power BI", "Tableau", "Pandas",
                     "NumPy", "Matplotlib", "Seaborn", "Plotly", "Google Analytics",
                     "BigQuery", "Looker", "dbt", "Jupyter", "SAS", "SPSS"],
    },
    {
        "id":       "data_engineering",
        "label":    "Data Engineering",
        "emoji":    "⚙️",
        "couleur":  "#0ea5e9",
        "queries":  ["Data Engineer", "ingénieur données", "data pipeline"],
        "keywords": ["Apache Spark", "Spark", "Kafka", "Airflow", "dbt", "Hadoop",
                     "Databricks", "Snowflake", "BigQuery", "Redshift", "PostgreSQL",
                     "Python", "Scala", "Java", "Docker", "Kubernetes", "Terraform",
                     "AWS", "Azure", "GCP", "Luigi", "Prefect", "Flink",
                     "Delta Lake", "Apache Iceberg", "Nifi"],
    },
    {
        "id":       "data_science",
        "label":    "Data Science",
        "emoji":    "🤖",
        "couleur":  "#10b981",
        "queries":  ["Data Scientist", "Machine Learning Engineer", "MLOps"],
        "keywords": ["Python", "R", "TensorFlow", "PyTorch", "Scikit-learn", "Keras",
                     "XGBoost", "LightGBM", "MLflow", "Kubeflow", "SageMaker",
                     "Hugging Face", "LangChain", "SQL", "Spark", "Databricks",
                     "Docker", "Kubernetes", "FastAPI", "NumPy", "Pandas",
                     "OpenCV", "NLTK", "spaCy"],
    },
    {
        "id":       "data_governance",
        "label":    "Data Governance / Management",
        "emoji":    "🛡️",
        "couleur":  "#f59e0b",
        "queries":  ["Data Governance", "Data Manager", "Chief Data Officer", "Data Steward"],
        "keywords": ["Collibra", "Alation", "Atlan", "DataHub", "Apache Atlas",
                     "Informatica", "Talend", "SQL", "Power BI", "Tableau",
                     "Microsoft Purview", "dbt", "Monte Carlo", "Great Expectations"],
    },
    {
        "id":       "analytics_engineer",
        "label":    "Analytics Engineering",
        "emoji":    "🔧",
        "couleur":  "#ec4899",
        "queries":  ["Analytics Engineer", "dbt developer", "data modeling"],
        "keywords": ["dbt", "SQL", "BigQuery", "Snowflake", "Redshift", "Looker",
                     "Metabase", "Python", "Airflow", "Fivetran", "Stitch",
                     "Databricks", "Terraform", "Git", "GitHub Actions"],
    },
    {
        "id":       "data_pm",
        "label":    "Data Project Manager",
        "emoji":    "📋",
        "couleur":  "#f97316",
        "queries":  ["Chef de projet data", "Data Project Manager", "Data Program Manager", "responsable projet data"],
        "keywords": ["SQL", "Power BI", "Tableau", "Jira", "Confluence", "Python",
                     "Agile", "Scrum", "Azure", "AWS", "dbt", "Snowflake",
                     "Talend", "Informatica", "SAP", "Excel", "PowerPoint"],
    },
]

# ============================================================================
#  OUTILS GLOBAUX À TRACKER
# ============================================================================

TOUS_OUTILS = sorted(set(
    tool for d in DOMAINES_CONFIG for tool in d["keywords"]
) | {
    "SQL", "Python", "R", "Git", "Docker", "Kubernetes", "AWS", "Azure", "GCP",
    "Spark", "Kafka", "Airflow", "dbt", "Snowflake", "BigQuery", "Databricks",
    "Power BI", "Tableau", "Looker", "Redshift", "PostgreSQL", "MySQL",
    "TensorFlow", "PyTorch", "Scikit-learn", "MLflow", "FastAPI",
    "Terraform", "Fivetran", "Stitch", "Monte Carlo",
})

# ============================================================================
#  DRIVER CHROME / BRAVE SELENIUM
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
            "/usr/bin/brave-browser",
            "/usr/bin/brave",
            "/usr/bin/google-chrome",
            "/usr/bin/google-chrome-stable",
            "/usr/bin/chromium-browser",
            "/usr/bin/chromium",
            "/snap/bin/chromium",
        ],
        "win32": [
            r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe",
            r"C:\Program Files (x86)\BraveSoftware\Brave-Browser\Application\brave.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\BraveSoftware\Brave-Browser\Application\brave.exe"),
            r"C:\Program Files\Google\Chrome\Application\chrome.exe",
            r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
            os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        ],
    }

    def __init__(self, headless=True):
        self.headless = headless
        self.driver = None
        self._init_driver()

    def _trouver_chrome(self):
        import shutil
        chemins = self.CHROME_PATHS.get(sys.platform, [])
        for c in chemins:
            if os.path.exists(c):
                print(f"  🔍 Navigateur : {c}")
                return c
        for nom in ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser", "brave"):
            found = shutil.which(nom)
            if found:
                return found
        return None

    def _get_version(self, chrome_bin):
        import subprocess
        try:
            r = subprocess.run([chrome_bin, "--version"], capture_output=True, text=True, timeout=5)
            m = re.search(r"(\d+)\.\d+\.\d+", r.stdout + r.stderr)
            if m:
                v = int(m.group(1))
                print(f"  ℹ️  Version navigateur : {m.group(0)}")
                return v
        except Exception:
            pass
        return 124

    def _get_chromedriver(self, version_maj):
        def _retirer_quarantaine(path):
            if sys.platform == "darwin" and os.path.exists(path):
                import subprocess
                subprocess.run(["xattr", "-dr", "com.apple.quarantine", path], capture_output=True)
                os.chmod(path, os.stat(path).st_mode | 0o111)

        try:
            from webdriver_manager.chrome import ChromeDriverManager
            path = ChromeDriverManager(driver_version=str(version_maj)).install()
            if os.path.exists(path):
                _retirer_quarantaine(path)
                _retirer_quarantaine(os.path.dirname(path))
                print(f"  ✅ ChromeDriver {version_maj} (webdriver-manager)")
                return path
        except Exception:
            pass

        try:
            from webdriver_manager.chrome import ChromeDriverManager
            path = ChromeDriverManager().install()
            if os.path.exists(path):
                _retirer_quarantaine(path)
                _retirer_quarantaine(os.path.dirname(path))
                print(f"  ✅ ChromeDriver version auto (webdriver-manager)")
                return path
        except Exception:
            pass

        try:
            import urllib.request, zipfile, io, stat as _stat
            cache_dir   = os.path.join(os.path.expanduser("~"), ".wdm", "brave_chromedriver")
            driver_file = os.path.join(cache_dir, "chromedriver")
            if sys.platform == "win32":
                driver_file += ".exe"

            if os.path.exists(driver_file) and os.access(driver_file, os.X_OK):
                print(f"  ✅ ChromeDriver en cache : {driver_file}")
                return driver_file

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
                v = entry.get("version", "")
                if not v.startswith(str(version_maj) + "."):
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

            if sys.platform == "darwin":
                import subprocess
                subprocess.run(["xattr", "-d", "com.apple.quarantine", driver_file], capture_output=True)

            print(f"  ✅ ChromeDriver téléchargé : {driver_file}")
            return driver_file

        except Exception as e:
            print(f"\n❌ Impossible de télécharger le ChromeDriver : {e}")
            sys.exit(1)

    def _init_driver(self):
        try:
            from selenium import webdriver
            from selenium.webdriver.chrome.service import Service
            from selenium.webdriver.chrome.options import Options
        except ImportError:
            print("❌ Selenium non installé. pip install selenium webdriver-manager beautifulsoup4 lxml openpyxl")
            sys.exit(1)

        chrome_bin = self._trouver_chrome()
        if not chrome_bin:
            print("❌ Aucun navigateur Chrome/Brave trouvé.")
            sys.exit(1)

        version_maj = self._get_version(chrome_bin)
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

        print(f"  ✅ Navigateur démarré {'(invisible)' if self.headless else '(visible)'}")

    def get_page_source(self, url, wait_sec=5):
        self.driver.get(url)
        self._accept_cookies()
        time.sleep(wait_sec)
        self._scroll()
        return self.driver.page_source

    def _accept_cookies(self):
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        sels = [
            "button#didomi-notice-agree-button",
            "button[data-tracking-control-name='ga-cookie.consent.accept.v4']",
            "button[action-type='ACCEPT']",
            ".artdeco-global-alert__action",
        ]
        for sel in sels:
            try:
                btn = WebDriverWait(self.driver, 3).until(EC.element_to_be_clickable((By.CSS_SELECTOR, sel)))
                btn.click()
                time.sleep(1)
                return
            except Exception:
                continue

    def _scroll(self):
        try:
            h = self.driver.execute_script("return document.body.scrollHeight")
            for p in [0.3, 0.6, 0.9]:
                self.driver.execute_script(f"window.scrollTo(0, {int(h*p)})")
                time.sleep(0.5)
        except Exception:
            pass

    def quit(self):
        if self.driver:
            self.driver.quit()


# ============================================================================
#  SCRAPER LINKEDIN JOBS
# ============================================================================

class LinkedInJobsScraper:
    BASE = "https://www.linkedin.com/jobs/search/"
    FILTRE_TEMPS = {7:"r604800", 14:"r1209600", 30:"r2592000", 60:"r5184000", 90:"r7776000", 180:"r15552000"}

    def __init__(self, driver, max_offres=100, jours=30, pays="France"):
        self.driver = driver
        self.max_offres = max_offres
        self.jours = jours
        self.pays = pays
        best = min(self.FILTRE_TEMPS.keys(), key=lambda x: abs(x - jours))
        self.f_tpr = self.FILTRE_TEMPS[best]

    def _url(self, query, page_start=0):
        q = query.replace(" ", "%20")
        return (f"{self.BASE}?keywords={q}&location={self.pays.replace(' ', '%20')}"
                f"&f_TPR={self.f_tpr}&start={page_start}&sortBy=DD")

    def _parse_offres(self, html):
        from bs4 import BeautifulSoup
        soup = BeautifulSoup(html, "lxml")
        offres = []
        cards = soup.find_all("div", class_=re.compile(r"base-card|job-search-card", re.I))
        if not cards:
            cards = soup.find_all("li", attrs={"data-entity-urn": True})
        if not cards:
            cards = soup.find_all(["article", "li"], class_=re.compile(r"job", re.I))

        for card in cards:
            try:
                titre_el = card.find(["h3", "h4", "a"], class_=re.compile(r"title|job-title", re.I))
                titre = titre_el.get_text(strip=True) if titre_el else ""
                entreprise_el = card.find(class_=re.compile(r"company|employer", re.I))
                entreprise = entreprise_el.get_text(strip=True) if entreprise_el else ""
                lieu_el = card.find(class_=re.compile(r"location|lieu", re.I))
                lieu = lieu_el.get_text(strip=True) if lieu_el else ""
                lien_el = card.find("a", href=re.compile(r"/jobs/view/"))
                lien = lien_el.get("href", "") if lien_el else ""
                date_el = card.find("time")
                date_str = date_el.get("datetime", "") if date_el else ""
                desc_el = card.find(class_=re.compile(r"description|snippet", re.I))
                desc = desc_el.get_text(" ", strip=True) if desc_el else ""
                texte_complet = card.get_text(" ", strip=True)
                if titre:
                    offres.append({
                        "titre": titre, "entreprise": entreprise, "lieu": lieu,
                        "lien": lien if lien.startswith("http") else f"https://www.linkedin.com{lien}",
                        "date": date_str, "description": (desc + " " + texte_complet).strip(), "outils": [],
                    })
            except Exception:
                continue
        return offres

    def _extraire_outils(self, texte):
        outils_trouves = []
        texte_lower = texte.lower()
        for outil in TOUS_OUTILS:
            pattern = r'(?<![a-z0-9])' + re.escape(outil.lower()) + r'(?![a-z0-9])'
            if re.search(pattern, texte_lower):
                outils_trouves.append(outil)
        return outils_trouves

    def scraper_domaine(self, domaine_config, delai_pages=(3.0, 7.0)):
        d = domaine_config
        print(f"\n{'='*60}\n  {d['emoji']} {d['label']}\n{'='*60}")
        toutes_offres = []
        vus = set()

        for query in d["queries"]:
            print(f"  🔎 Requête : «{query}»")
            page_start = 0
            pages_vides = 0

            while len(toutes_offres) < self.max_offres:
                url = self._url(query, page_start)
                print(f"  📄 start={page_start} → {url[:80]}...")
                try:
                    html = self.driver.get_page_source(url, wait_sec=5)
                except Exception as e:
                    print(f"  ⚠️  Erreur : {e}")
                    break

                offres_page = self._parse_offres(html)
                if not offres_page:
                    pages_vides += 1
                    if pages_vides >= 3:
                        break
                else:
                    pages_vides = 0
                    nouvelles = 0
                    for o in offres_page:
                        cle = hashlib.md5((o["titre"] + o["entreprise"]).encode()).hexdigest()
                        if cle not in vus:
                            vus.add(cle)
                            o["outils"] = self._extraire_outils(o["description"])
                            o["domaine_id"] = d["id"]
                            o["domaine_label"] = d["label"]
                            toutes_offres.append(o)
                            nouvelles += 1
                    print(f"  ✓  {nouvelles} nouvelles ({len(toutes_offres)} total)")

                if len(offres_page) < 20 or page_start >= 225:
                    break

                delai = random.uniform(*delai_pages)
                time.sleep(delai)
                page_start += 25

        print(f"  ✅ {len(toutes_offres)} offres — {d['label']}")
        return toutes_offres[:self.max_offres]


# ============================================================================
#  ANALYSE DES DONNÉES
# ============================================================================

def analyser(toutes_offres, domaines_config, jours):
    domaines_ids = {d["id"]: d for d in domaines_config}
    outils_par_domaine = defaultdict(Counter)
    outils_global = Counter()

    for offre in toutes_offres:
        did = offre.get("domaine_id", "inconnu")
        for outil in offre.get("outils", []):
            outils_par_domaine[did][outil] += 1
            outils_global[outil] += 1

    stats_domaines = {}
    for d in domaines_config:
        did = d["id"]
        offres_d = [o for o in toutes_offres if o.get("domaine_id") == did]
        nb = len(offres_d)
        if nb == 0:
            continue

        top_outils = outils_par_domaine[did].most_common(15)
        top_outils_pct = [{"outil": k, "count": v, "pct": round(v / nb * 100, 1)} for k, v in top_outils]

        villes = Counter()
        for o in offres_d:
            lieu = o.get("lieu", "").split(",")[0].strip()
            if lieu:
                villes[lieu] += 1

        stats_domaines[did] = {
            "label": d["label"], "emoji": d["emoji"], "couleur": d["couleur"],
            "nb_offres": nb, "top_outils": top_outils_pct,
            "top_villes": villes.most_common(8), "exemples": offres_d[:5],
        }

    nb_total = len(toutes_offres)
    top_global = [
        {
            "outil": k, "count": v, "pct": round(v / max(nb_total, 1) * 100, 1),
            "par_domaine": {
                did: {
                    "count": outils_par_domaine[did][k],
                    "pct": round(outils_par_domaine[did][k] / max(len([o for o in toutes_offres if o.get("domaine_id") == did]), 1) * 100, 1)
                }
                for did in domaines_ids
            }
        }
        for k, v in outils_global.most_common(30)
    ]

    return {
        "meta": {"date_maj": datetime.now().strftime("%d/%m/%Y à %H:%M"), "nb_total": nb_total, "jours": jours},
        "stats_domaines": stats_domaines,
        "top_global": top_global,
        "domaines_config": [{"id": d["id"], "label": d["label"], "emoji": d["emoji"], "couleur": d["couleur"]} for d in domaines_config],
        "salaires": SALAIRES_DATA,
    }


# ============================================================================
#  GÉNÉRATEUR HTML — SECTION SALAIRES
# ============================================================================

def _generer_section_salaires(salaires_data, domaines_config):
    """Génère la section HTML complète pour les salaires avec box plots SVG."""
    
    html = ""
    # Préparer les données pour le JS
    sal_json = json.dumps(salaires_data, ensure_ascii=False)

    # KPI salaires globaux
    all_medians_confirmee = []
    all_medians_senior = []
    all_medians_junior = []
    for did, s in salaires_data.items():
        for niveau, vals in s["niveaux"].items():
            if "confirmé" in niveau.lower() or "confirm" in niveau.lower():
                all_medians_confirmee.append(vals["median"])
            elif "senior" in niveau.lower():
                all_medians_senior.append(vals["median"])
            elif "junior" in niveau.lower():
                all_medians_junior.append(vals["median"])
    
    avg_junior = int(sum(all_medians_junior) / max(len(all_medians_junior), 1))
    avg_confirmee = int(sum(all_medians_confirmee) / max(len(all_medians_confirmee), 1))
    avg_senior = int(sum(all_medians_senior) / max(len(all_medians_senior), 1))

    # Trouver le domaine le plus rémunérateur (senior median)
    best_domain = max(
        [(did, max(v["median"] for v in s["niveaux"].values())) for did, s in salaires_data.items()],
        key=lambda x: x[1]
    )
    best_label = salaires_data[best_domain[0]]["label"]
    best_emoji = salaires_data[best_domain[0]]["emoji"]

    # KPI row salaires
    html += f"""
<div class="section-header" style="margin-top:3rem">
  <div class="section-title"><span class="dot" style="background:#f59e0b"></span>💰 Salaires par domaine & niveau (France 2025-2026, brut annuel)</div>
  <span style="font-size:0.75rem;color:var(--text2)">Sources vérifiées · Données consolidées</span>
</div>
<div class="kpi-row" style="margin-bottom:1.5rem">
  <div class="kpi-card" style="--accent-color:#f59e0b">
    <div class="kpi-label">Médiane Junior</div>
    <div class="kpi-value">{avg_junior//1000}k€</div>
    <div class="kpi-sub">0-2 ans · toutes filières</div>
  </div>
  <div class="kpi-card" style="--accent-color:#10b981">
    <div class="kpi-label">Médiane Confirmé</div>
    <div class="kpi-value">{avg_confirmee//1000}k€</div>
    <div class="kpi-sub">3-5 ans · toutes filières</div>
  </div>
  <div class="kpi-card" style="--accent-color:#6366f1">
    <div class="kpi-label">Médiane Senior</div>
    <div class="kpi-value">{avg_senior//1000}k€</div>
    <div class="kpi-sub">5+ ans · toutes filières</div>
  </div>
  <div class="kpi-card" style="--accent-color:#ec4899">
    <div class="kpi-label">Filière la + rémunératrice</div>
    <div class="kpi-value" style="font-size:1.2rem">{best_emoji} {best_label.split('/')[0].strip()}</div>
    <div class="kpi-sub">Senior médiane : {best_domain[1]//1000}k€</div>
  </div>
  <div class="kpi-card" style="--accent-color:#0ea5e9">
    <div class="kpi-label">Premium Paris</div>
    <div class="kpi-value">+12%</div>
    <div class="kpi-sub">vs moyenne nationale</div>
  </div>
</div>

<!-- Filtres niveaux -->
<div style="display:flex;gap:0.75rem;margin-bottom:1.5rem;flex-wrap:wrap;align-items:center">
  <span style="font-size:0.7rem;text-transform:uppercase;letter-spacing:0.1em;color:var(--text2);font-weight:500">Niveau ·</span>
  <button class="filter-btn active" onclick="filterSalNiveau('all', this)" id="salBtnAll">Tous les niveaux</button>
  <button class="filter-btn" onclick="filterSalNiveau('junior', this)" id="salBtnJunior" style="--accent:#f59e0b">Junior (0-2 ans)</button>
  <button class="filter-btn" onclick="filterSalNiveau('confirme', this)" id="salBtnConfirme" style="--accent:#10b981">Confirmé (3-5 ans)</button>
  <button class="filter-btn" onclick="filterSalNiveau('senior', this)" id="salBtnSenior" style="--accent:#6366f1">Senior (5+ ans)</button>
</div>

<!-- Box plots container -->
<div class="boxplot-grid" id="boxplotGrid">
"""

    # Générer un box plot par domaine
    for d in domaines_config:
        did = d["id"]
        if did not in salaires_data:
            continue
        s = salaires_data[did]
        niveaux = list(s["niveaux"].items())
        couleur = s.get("couleur", d["couleur"])
        note = s.get("note", "")
        sources = s.get("sources", [])

        sources_html = "".join([
            f'<a href="{src["url"]}" target="_blank" class="source-link" title="{src["label"]}">↗ {src["label"]}</a>'
            for src in sources
        ])

        # Données JSON pour ce domaine
        niveaux_json = json.dumps({n: v for n, v in niveaux}, ensure_ascii=False)

        html += f"""
  <div class="boxplot-card" data-domain="{did}">
    <div class="boxplot-header">
      <div>
        <div class="boxplot-title">{d['emoji']} {d['label']}</div>
        {f'<div class="boxplot-note">{note}</div>' if note else ''}
      </div>
      <div class="boxplot-legend">
        <span class="legend-item"><span class="legend-dot" style="background:#f59e0b"></span>Junior</span>
        <span class="legend-item"><span class="legend-dot" style="background:#10b981"></span>Confirmé</span>
        <span class="legend-item"><span class="legend-dot" style="background:#6366f1"></span>Senior</span>
      </div>
    </div>
    <svg class="boxplot-svg" id="bp_{did}" viewBox="0 0 700 200"
         data-niveaux='{niveaux_json}' data-couleur='{couleur}'></svg>
    <div class="boxplot-table" id="bt_{did}">
"""
        # Table des valeurs
        for niveau_name, vals in niveaux:
            niveau_class = "junior" if "junior" in niveau_name.lower() else ("confirme" if "confirmé" in niveau_name.lower() else "senior")
            niveau_color = {"junior": "#f59e0b", "confirme": "#10b981", "senior": "#6366f1"}.get(niveau_class, couleur)
            html += f"""
      <div class="sal-row sal-niveau-{niveau_class}">
        <span class="sal-level" style="color:{niveau_color}">{niveau_name}</span>
        <span class="sal-range">{vals['min']//1000}k – {vals['max']//1000}k €</span>
        <span class="sal-median" style="color:{niveau_color}">Méd. <strong>{vals['median']//1000}k€</strong></span>
        <span class="sal-q" style="color:var(--text2)">Q1: {vals['q1']//1000}k · Q3: {vals['q3']//1000}k</span>
      </div>"""
        
        html += f"""
    </div>
    <div class="sources-list">{sources_html}</div>
  </div>
"""

    html += "</div><!-- end boxplot-grid -->\n"

    # Ajouter le style CSS et le JS pour les box plots
    html += f"""
<style>
.boxplot-grid {{
  display:grid;
  grid-template-columns: repeat(auto-fit, minmax(340px, 1fr));
  gap:1.25rem;
  margin-bottom:2rem;
}}
.boxplot-card {{
  background:var(--bg3);
  border:1px solid var(--border);
  border-radius:var(--radius-lg);
  padding:1.5rem;
  transition:border-color 0.2s, transform 0.2s;
}}
.boxplot-card:hover {{
  border-color:rgba(255,255,255,0.18);
  transform:translateY(-2px);
}}
.boxplot-card.hidden {{ display:none; }}
.boxplot-header {{
  display:flex;
  justify-content:space-between;
  align-items:flex-start;
  margin-bottom:1rem;
  gap:0.5rem;
  flex-wrap:wrap;
}}
.boxplot-title {{
  font-family:var(--font-display);
  font-size:0.95rem;
  font-weight:700;
  color:var(--text);
}}
.boxplot-note {{
  font-size:0.72rem;
  color:var(--text2);
  margin-top:0.25rem;
  font-style:italic;
  max-width:260px;
}}
.boxplot-legend {{
  display:flex;
  gap:0.6rem;
  flex-shrink:0;
}}
.legend-item {{
  font-size:0.68rem;
  color:var(--text2);
  display:flex;
  align-items:center;
  gap:3px;
}}
.legend-dot {{
  width:8px; height:8px;
  border-radius:50%;
  display:inline-block;
}}
.boxplot-svg {{
  width:100%;
  height:auto;
  min-height:120px;
  display:block;
  margin-bottom:0.75rem;
}}
.boxplot-table {{
  border-top:1px solid var(--border);
  padding-top:0.75rem;
}}
.sal-row {{
  display:flex;
  gap:0.5rem;
  align-items:center;
  padding:0.3rem 0;
  border-bottom:1px solid rgba(255,255,255,0.04);
  flex-wrap:wrap;
  font-size:0.78rem;
  transition:opacity 0.2s;
}}
.sal-row.hidden {{ display:none; }}
.sal-row:last-child {{ border-bottom:none; }}
.sal-level {{ font-weight:600; width:140px; flex-shrink:0; }}
.sal-range {{ color:var(--text2); flex:1; min-width:100px; }}
.sal-median {{ font-weight:500; min-width:80px; }}
.sal-q {{ font-size:0.7rem; min-width:120px; }}
.sources-list {{
  margin-top:0.75rem;
  display:flex;
  flex-wrap:wrap;
  gap:0.4rem;
  border-top:1px solid var(--border);
  padding-top:0.6rem;
}}
.source-link {{
  font-size:0.65rem;
  color:var(--text2);
  text-decoration:none;
  background:rgba(255,255,255,0.04);
  border:1px solid var(--border);
  border-radius:4px;
  padding:0.15rem 0.4rem;
  transition:color 0.2s, border-color 0.2s;
  white-space:nowrap;
  overflow:hidden;
  text-overflow:ellipsis;
  max-width:220px;
}}
.source-link:hover {{
  color:var(--accent);
  border-color:var(--accent);
}}
</style>

<script>
// ─── Données salaires ─────────────────────────────────────────────────────
const SALAIRES = {sal_json};

// ─── Rendu Box Plots SVG ─────────────────────────────────────────────────
function renderBoxPlots() {{
  const svgs = document.querySelectorAll('.boxplot-svg');
  svgs.forEach(svg => {{
    const niveaux = JSON.parse(svg.dataset.niveaux);
    const couleur = svg.dataset.couleur;
    const entries = Object.entries(niveaux);
    const vw = 700, vh = 200;
    const padL = 40, padR = 20, padT = 20, padB = 30;
    const chartW = vw - padL - padR;
    const chartH = vh - padT - padB;

    // Calcul min/max global
    const allVals = entries.flatMap(([,v]) => [v.min, v.max]);
    const gMin = Math.min(...allVals) - 5000;
    const gMax = Math.max(...allVals) + 5000;
    const scale = v => padL + (v - gMin) / (gMax - gMin) * chartW;

    const niveauColors = ['#f59e0b','#10b981','#6366f1'];
    let svgContent = '';

    // Grille de fond
    const gridVals = [30000,40000,50000,60000,70000,80000,90000,100000].filter(v => v >= gMin && v <= gMax);
    gridVals.forEach(gv => {{
      const x = scale(gv);
      svgContent += `<line x1="${{x}}" y1="${{padT}}" x2="${{x}}" y2="${{padT+chartH}}" stroke="rgba(255,255,255,0.07)" stroke-width="1"/>`;
      svgContent += `<text x="${{x}}" y="${{padT+chartH+14}}" text-anchor="middle" fill="#555" font-size="9" font-family="DM Mono,monospace">${{gv/1000}}k</text>`;
    }});

    const rowH = chartH / entries.length;

    entries.forEach(([niveau, vals], i) => {{
      const color = niveauColors[i] || couleur;
      const y = padT + i * rowH + rowH / 2;
      const bpH = Math.min(rowH * 0.55, 28);
      const x_min    = scale(vals.min);
      const x_q1     = scale(vals.q1);
      const x_med    = scale(vals.median);
      const x_q3     = scale(vals.q3);
      const x_max    = scale(vals.max);

      // Whisker line
      svgContent += `<line x1="${{x_min}}" y1="${{y}}" x2="${{x_max}}" y2="${{y}}" stroke="${{color}}" stroke-width="1.5" stroke-dasharray="4,3" opacity="0.5"/>`;
      // Min whisker cap
      svgContent += `<line x1="${{x_min}}" y1="${{y - bpH*0.3}}" x2="${{x_min}}" y2="${{y + bpH*0.3}}" stroke="${{color}}" stroke-width="1.5" opacity="0.7"/>`;
      // Max whisker cap
      svgContent += `<line x1="${{x_max}}" y1="${{y - bpH*0.3}}" x2="${{x_max}}" y2="${{y + bpH*0.3}}" stroke="${{color}}" stroke-width="1.5" opacity="0.7"/>`;
      // IQR box
      svgContent += `<rect x="${{x_q1}}" y="${{y - bpH/2}}" width="${{x_q3 - x_q1}}" height="${{bpH}}" rx="4" fill="${{color}}" opacity="0.2" stroke="${{color}}" stroke-width="1.5"/>`;
      // Median line
      svgContent += `<line x1="${{x_med}}" y1="${{y - bpH/2}}" x2="${{x_med}}" y2="${{y + bpH/2}}" stroke="${{color}}" stroke-width="2.5"/>`;
      // Median label
      svgContent += `<text x="${{x_med}}" y="${{y - bpH/2 - 4}}" text-anchor="middle" fill="${{color}}" font-size="8.5" font-weight="bold" font-family="DM Mono,monospace">${{vals.median/1000}}k</text>`;
      // Axe label
      svgContent += `<text x="${{padL - 4}}" y="${{y + 3}}" text-anchor="end" fill="#666" font-size="8" font-family="DM Mono,monospace">${{i===0?'Jr':i===1?'Cf':'Sr'}}</text>`;
    }});

    svg.innerHTML = svgContent;
  }});
}}

// ─── Filtre par niveau ────────────────────────────────────────────────────
function filterSalNiveau(niveau, btn) {{
  document.querySelectorAll('[id^="salBtn"]').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  document.querySelectorAll('.sal-row').forEach(row => {{
    if (niveau === 'all') {{
      row.classList.remove('hidden');
    }} else {{
      const match = row.classList.contains('sal-niveau-' + niveau);
      row.classList.toggle('hidden', !match);
    }}
  }});
}}

// Lancer le rendu au chargement
document.addEventListener('DOMContentLoaded', () => {{
  renderBoxPlots();
  window.addEventListener('resize', renderBoxPlots);
}});
</script>
"""

    return html


# ============================================================================
#  GÉNÉRATEUR HTML PRINCIPAL
# ============================================================================

DASHBOARD_HTML_TEMPLATE = """<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Data & BI — Tableau de Bord Marché Emploi</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link href="https://fonts.googleapis.com/css2?family=Syne:wght@400;600;700;800&family=DM+Mono:wght@400;500&family=Inter:wght@300;400;500&display=swap" rel="stylesheet">
<style>
  :root {
    --bg:#0a0a0f;--bg2:#111118;--bg3:#18181f;--border:rgba(255,255,255,0.07);
    --text:#e8e8f0;--text2:#888899;--accent:#7c6af7;--accent2:#0ea5e9;
    --accent3:#10b981;--danger:#f43f5e;--warning:#f59e0b;--radius:12px;--radius-lg:20px;
    --font-display:'Syne',sans-serif;--font-mono:'DM Mono',monospace;--font-body:'Inter',sans-serif;
  }
  *{margin:0;padding:0;box-sizing:border-box;}
  body{background:var(--bg);color:var(--text);font-family:var(--font-body);min-height:100vh;overflow-x:hidden;}
  body::before{content:'';position:fixed;inset:0;background-image:url("data:image/svg+xml,%3Csvg viewBox='0 0 256 256' xmlns='http://www.w3.org/2000/svg'%3E%3Cfilter id='noise'%3E%3CfeTurbulence type='fractalNoise' baseFrequency='0.9' numOctaves='4' stitchTiles='stitch'/%3E%3C/filter%3E%3Crect width='100%25' height='100%25' filter='url(%23noise)' opacity='0.04'/%3E%3C/svg%3E");pointer-events:none;z-index:9999;opacity:0.6;}
  .header{padding:2rem 3rem 1.5rem;border-bottom:1px solid var(--border);display:flex;align-items:flex-end;justify-content:space-between;gap:2rem;background:linear-gradient(180deg,rgba(124,106,247,0.06) 0%,transparent 100%);}
  .header-left h1{font-family:var(--font-display);font-size:clamp(1.8rem,4vw,3rem);font-weight:800;letter-spacing:-0.03em;line-height:1;background:linear-gradient(135deg,#fff 0%,#a8a0ff 50%,#60a5fa 100%);-webkit-background-clip:text;-webkit-text-fill-color:transparent;background-clip:text;}
  .header-left p{margin-top:0.5rem;color:var(--text2);font-size:0.9rem;letter-spacing:0.05em;text-transform:uppercase;font-weight:300;}
  .header-meta{display:flex;gap:1.5rem;align-items:center;}
  .meta-badge{background:var(--bg3);border:1px solid var(--border);border-radius:8px;padding:0.5rem 1rem;font-family:var(--font-mono);font-size:0.75rem;color:var(--text2);display:flex;flex-direction:column;gap:2px;}
  .meta-badge strong{color:var(--text);font-size:1rem;}
  .filters-bar{padding:1.25rem 3rem;border-bottom:1px solid var(--border);display:flex;gap:0.75rem;flex-wrap:wrap;align-items:center;background:var(--bg2);position:sticky;top:0;z-index:100;}
  .filter-label{font-size:0.7rem;text-transform:uppercase;letter-spacing:0.1em;color:var(--text2);margin-right:0.5rem;font-weight:500;}
  .filter-btn{background:var(--bg3);border:1px solid var(--border);color:var(--text2);padding:0.4rem 0.9rem;border-radius:999px;font-size:0.8rem;cursor:pointer;transition:all 0.2s;font-family:var(--font-body);white-space:nowrap;}
  .filter-btn:hover{border-color:var(--accent);color:var(--text);}
  .filter-btn.active{background:var(--accent);border-color:var(--accent);color:#fff;font-weight:500;}
  .filter-separator{width:1px;height:24px;background:var(--border);margin:0 0.25rem;}
  .main{padding:2rem 3rem;max-width:1600px;margin:0 auto;}
  .kpi-row{display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:1rem;margin-bottom:2rem;}
  .kpi-card{background:var(--bg3);border:1px solid var(--border);border-radius:var(--radius);padding:1.25rem 1.5rem;position:relative;overflow:hidden;transition:border-color 0.2s;}
  .kpi-card::before{content:'';position:absolute;top:0;left:0;right:0;height:2px;background:var(--accent-color,var(--accent));}
  .kpi-card:hover{border-color:rgba(255,255,255,0.15);}
  .kpi-label{font-size:0.7rem;text-transform:uppercase;letter-spacing:0.1em;color:var(--text2);margin-bottom:0.5rem;font-weight:500;}
  .kpi-value{font-family:var(--font-display);font-size:2rem;font-weight:800;color:var(--text);line-height:1;}
  .kpi-sub{font-size:0.75rem;color:var(--text2);margin-top:0.4rem;}
  .section-header{display:flex;align-items:center;justify-content:space-between;margin:2.5rem 0 1.25rem;}
  .section-title{font-family:var(--font-display);font-size:1.1rem;font-weight:700;letter-spacing:-0.02em;display:flex;align-items:center;gap:0.5rem;}
  .section-title .dot{width:8px;height:8px;border-radius:50%;background:var(--accent);display:inline-block;}
  .tools-global{background:var(--bg3);border:1px solid var(--border);border-radius:var(--radius-lg);padding:1.5rem;margin-bottom:2rem;}
  .tool-row{display:flex;align-items:center;gap:0.75rem;padding:0.5rem 0.75rem;border-bottom:1px solid var(--border);transition:background 0.15s;border-radius:6px;cursor:pointer;}
  .tool-row:last-child{border-bottom:none;}
  .tool-row:hover{background:rgba(255,255,255,0.03);}
  .tool-row.hidden{display:none;}
  .tool-rank{font-family:var(--font-mono);font-size:0.7rem;color:var(--text2);width:1.5rem;text-align:right;flex-shrink:0;}
  .tool-name{font-size:0.85rem;font-weight:500;width:130px;flex-shrink:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
  .tool-bar-wrap{flex:1;height:6px;background:rgba(255,255,255,0.06);border-radius:3px;overflow:hidden;}
  .tool-bar{height:100%;border-radius:3px;transition:width 0.8s cubic-bezier(0.4,0,0.2,1);}
  .tool-count{font-family:var(--font-mono);font-size:0.75rem;color:var(--text2);width:3rem;text-align:right;flex-shrink:0;}
  .tool-pct{font-family:var(--font-mono);font-size:0.75rem;color:var(--accent);width:3.5rem;text-align:right;flex-shrink:0;}
  .tool-domains{display:flex;gap:3px;width:140px;flex-shrink:0;}
  .domain-pip{height:14px;border-radius:3px;flex:1;opacity:0.2;transition:opacity 0.2s;}
  .domain-pip.has-data{opacity:0.8;}
  .domain-pip:hover{opacity:1;}
  .domains-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(340px,1fr));gap:1.25rem;margin-bottom:2rem;}
  .domain-card{background:var(--bg3);border:1px solid var(--border);border-radius:var(--radius-lg);padding:1.5rem;position:relative;overflow:hidden;transition:border-color 0.2s,transform 0.2s;}
  .domain-card.hidden{display:none;}
  .domain-card:hover{border-color:rgba(255,255,255,0.15);transform:translateY(-2px);}
  .domain-card::after{content:'';position:absolute;top:0;left:0;right:0;bottom:0;background:radial-gradient(ellipse at 0% 0%,var(--dc,transparent) 0%,transparent 60%);opacity:0.06;pointer-events:none;}
  .domain-header{display:flex;align-items:flex-start;justify-content:space-between;margin-bottom:1.25rem;}
  .domain-label{font-family:var(--font-display);font-size:1rem;font-weight:700;line-height:1.2;}
  .domain-emoji{font-size:1.5rem;}
  .domain-count{font-family:var(--font-mono);font-size:0.75rem;color:var(--text2);margin-top:0.25rem;}
  .mini-bar-label{font-size:0.7rem;color:var(--text2);margin-bottom:0.5rem;text-transform:uppercase;letter-spacing:0.08em;font-weight:500;}
  .mini-tool-row{display:flex;align-items:center;gap:0.5rem;margin-bottom:0.4rem;}
  .mini-tool-name{font-size:0.78rem;width:100px;flex-shrink:0;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;color:var(--text);}
  .mini-bar-wrap{flex:1;height:4px;background:rgba(255,255,255,0.06);border-radius:2px;}
  .mini-bar{height:100%;border-radius:2px;}
  .mini-pct{font-family:var(--font-mono);font-size:0.7rem;color:var(--text2);width:2.5rem;text-align:right;flex-shrink:0;}
  .villes-chips{margin-top:1rem;display:flex;flex-wrap:wrap;gap:0.4rem;}
  .ville-chip{background:rgba(255,255,255,0.05);border:1px solid var(--border);border-radius:6px;padding:0.2rem 0.5rem;font-size:0.7rem;color:var(--text2);white-space:nowrap;}
  .ville-chip strong{color:var(--text);font-weight:500;}
  .heatmap-wrap{overflow-x:auto;background:var(--bg3);border:1px solid var(--border);border-radius:var(--radius-lg);padding:1.5rem;margin-bottom:2rem;}
  .heatmap-table{width:100%;border-collapse:separate;border-spacing:4px;min-width:600px;}
  .heatmap-table th{font-size:0.7rem;text-transform:uppercase;letter-spacing:0.07em;color:var(--text2);font-weight:500;padding:0.4rem 0.5rem;white-space:nowrap;text-align:center;}
  .heatmap-table th.tool-col{text-align:left;width:130px;color:var(--text);}
  .heatmap-cell{width:60px;height:28px;border-radius:6px;text-align:center;font-family:var(--font-mono);font-size:0.68rem;color:rgba(255,255,255,0.9);cursor:default;transition:transform 0.15s;}
  .heatmap-cell:hover{transform:scale(1.1);z-index:10;}
  .heatmap-tool-name{font-size:0.78rem;padding:0.3rem 0.5rem;color:var(--text);white-space:nowrap;}
  .exemples-section{margin-bottom:2rem;}
  .exemple-card{background:var(--bg3);border:1px solid var(--border);border-radius:var(--radius);padding:1rem 1.25rem;margin-bottom:0.75rem;display:flex;align-items:flex-start;gap:1rem;transition:border-color 0.2s;}
  .exemple-card:hover{border-color:rgba(255,255,255,0.15);}
  .exemple-dot{width:10px;height:10px;border-radius:50%;margin-top:4px;flex-shrink:0;}
  .exemple-titre{font-size:0.9rem;font-weight:500;margin-bottom:0.2rem;}
  .exemple-meta{font-size:0.75rem;color:var(--text2);display:flex;gap:0.75rem;flex-wrap:wrap;}
  .exemple-outils{margin-top:0.4rem;display:flex;flex-wrap:wrap;gap:0.3rem;}
  .outil-tag{background:rgba(124,106,247,0.12);border:1px solid rgba(124,106,247,0.25);border-radius:4px;padding:0.1rem 0.45rem;font-family:var(--font-mono);font-size:0.65rem;color:#a598f8;}
  .footer{border-top:1px solid var(--border);padding:1.5rem 3rem;color:var(--text2);font-size:0.75rem;display:flex;justify-content:space-between;align-items:center;gap:1rem;flex-wrap:wrap;}
  .footer a{color:var(--accent);text-decoration:none;}
  @keyframes fadeSlideUp{from{opacity:0;transform:translateY(20px);}to{opacity:1;transform:translateY(0);}}
  .kpi-card,.domain-card,.tools-global,.heatmap-wrap{animation:fadeSlideUp 0.5s ease forwards;}
  .domain-card:nth-child(2){animation-delay:0.05s;}.domain-card:nth-child(3){animation-delay:0.10s;}
  .domain-card:nth-child(4){animation-delay:0.15s;}.domain-card:nth-child(5){animation-delay:0.20s;}
  .domain-card:nth-child(6){animation-delay:0.25s;}
  @media(max-width:768px){.header,.filters-bar,.main{padding-left:1.25rem;padding-right:1.25rem;}.header{flex-direction:column;align-items:flex-start;}.kpi-row{grid-template-columns:repeat(2,1fr);}.domains-grid{grid-template-columns:1fr;}}
</style>
</head>
<body>
<header class="header">
  <div class="header-left">
    <h1>Data & BI<br>Marché Emploi</h1>
    <p>Analyse des offres LinkedIn · France · __PERIODE__</p>
  </div>
  <div class="header-meta">
    <div class="meta-badge"><span>Mise à jour</span><strong>__DATE_MAJ__</strong></div>
    <div class="meta-badge"><span>Offres analysées</span><strong>__NB_TOTAL__</strong></div>
    <div class="meta-badge"><span>Domaines</span><strong>__NB_DOMAINES__</strong></div>
  </div>
</header>
<div class="filters-bar" id="filtersBar">
  <span class="filter-label">Domaine ·</span>
  <button class="filter-btn active" onclick="filterDomain('all', this)">Tous</button>
  __DOMAIN_FILTERS__
  <div class="filter-separator"></div>
  <span class="filter-label">Top outils ·</span>
  <button class="filter-btn active" onclick="filterTopN(20, this)" id="topBtn20">Top 20</button>
  <button class="filter-btn" onclick="filterTopN(10, this)" id="topBtn10">Top 10</button>
  <button class="filter-btn" onclick="filterTopN(30, this)" id="topBtn30">Top 30</button>
</div>
<main class="main">
  <div class="kpi-row" id="kpiRow">__KPI_CARDS__</div>
  <div class="section-header">
    <div class="section-title"><span class="dot" style="background:#7c6af7"></span>Classement global des outils</div>
    <span style="font-size:0.75rem;color:var(--text2)">% = part des offres mentionnant l'outil</span>
  </div>
  <div class="tools-global" id="toolsGlobal">__TOOLS_GLOBAL_ROWS__</div>
  <div class="section-header">
    <div class="section-title"><span class="dot" style="background:#0ea5e9"></span>Heatmap outils × domaines</div>
    <span style="font-size:0.75rem;color:var(--text2)">% d'offres par domaine</span>
  </div>
  <div class="heatmap-wrap">__HEATMAP__</div>
  <div class="section-header">
    <div class="section-title"><span class="dot" style="background:#10b981"></span>Détail par domaine</div>
  </div>
  <div class="domains-grid" id="domainsGrid">__DOMAIN_CARDS__</div>
  __SALAIRES_SECTION__
  <div class="section-header">
    <div class="section-title"><span class="dot" style="background:#f59e0b"></span>Exemples d'offres récentes</div>
  </div>
  <div class="exemples-section" id="exemplesSection">__EXEMPLES__</div>
</main>
<footer class="footer">
  <span>📊 Dashboard généré automatiquement depuis les offres LinkedIn Jobs · France</span>
  <span>Source : <a href="https://www.linkedin.com/jobs/" target="_blank">linkedin.com/jobs</a> · Données à titre indicatif</span>
</footer>
<script>
const DATA = __JSON_DATA__;
let activeDomain = 'all';
let activeTopN = 20;

function filterDomain(domainId, btn) {
  activeDomain = domainId;
  document.querySelectorAll('#filtersBar .filter-btn:not([id^="top"]):not([id^="sal"])').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  document.querySelectorAll('.domain-card').forEach(card => {
    card.classList.toggle('hidden', domainId !== 'all' && card.dataset.domain !== domainId);
  });
  document.querySelectorAll('.boxplot-card').forEach(card => {
    card.classList.toggle('hidden', domainId !== 'all' && card.dataset.domain !== domainId);
  });
  updateToolsDisplay();
}

function filterTopN(n, btn) {
  activeTopN = n;
  document.querySelectorAll('[id^="topBtn"]').forEach(b => b.classList.remove('active'));
  btn.classList.add('active');
  updateToolsDisplay();
}

function updateToolsDisplay() {
  const rows = document.querySelectorAll('.tool-row');
  let shown = 0;
  rows.forEach((row, i) => {
    const tool = DATA.top_global[i];
    if (!tool) { row.classList.add('hidden'); return; }
    const domainOk = activeDomain === 'all' || tool.par_domaine[activeDomain] !== undefined;
    if (domainOk && shown < activeTopN) {
      row.classList.remove('hidden');
      const bar = row.querySelector('.tool-bar');
      const pctEl = row.querySelector('.tool-pct');
      const countEl = row.querySelector('.tool-count');
      if (activeDomain === 'all') {
        bar.style.width = tool.pct + '%';
        pctEl.textContent = tool.pct + '%';
        countEl.textContent = tool.count;
      } else {
        const pd = tool.par_domaine[activeDomain] || {pct:0, count:0};
        const maxPct = Math.max(...DATA.top_global.map(t => (t.par_domaine[activeDomain]||{pct:0}).pct));
        bar.style.width = (maxPct > 0 ? pd.pct / maxPct * 100 : 0) + '%';
        pctEl.textContent = pd.pct + '%';
        countEl.textContent = pd.count;
      }
      shown++;
    } else {
      row.classList.add('hidden');
    }
  });
}

document.addEventListener('DOMContentLoaded', () => {
  updateToolsDisplay();
  setTimeout(() => {
    document.querySelectorAll('.tool-bar, .mini-bar').forEach(bar => {
      const target = bar.dataset.width;
      if (target) bar.style.width = target;
    });
  }, 100);
});
</script>
</body>
</html>"""


def _hsl_from_hex(hex_color, alpha=1.0):
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return f"rgba({r},{g},{b},{alpha:.2f})"


def generer_dashboard(analyse, output_path):
    meta    = analyse["meta"]
    top_g   = analyse["top_global"]
    stats_d = analyse["stats_domaines"]
    dom_cfg = analyse["domaines_config"]
    salaires = analyse.get("salaires", {})

    max_count_global = top_g[0]["count"] if top_g else 1

    domain_filters = ""
    for d in dom_cfg:
        if d["id"] in stats_d:
            domain_filters += (
                f'<button class="filter-btn" '
                f'onclick="filterDomain(\'{d["id"]}\', this)" '
                f'style="--accent:{d["couleur"]}">'
                f'{d["emoji"]} {d["label"]}</button>\n'
            )

    kpi_cards = f"""
    <div class="kpi-card" style="--accent-color:#7c6af7">
      <div class="kpi-label">Total offres</div>
      <div class="kpi-value">{meta['nb_total']}</div>
      <div class="kpi-sub">sur {meta['jours']} jours</div>
    </div>"""
    for d in dom_cfg:
        if d["id"] in stats_d:
            s = stats_d[d["id"]]
            kpi_cards += f"""
    <div class="kpi-card" style="--accent-color:{d['couleur']}">
      <div class="kpi-label">{d['emoji']} {d['label']}</div>
      <div class="kpi-value">{s['nb_offres']}</div>
      <div class="kpi-sub">offres analysées</div>
    </div>"""

    tools_rows = ""
    for i, t in enumerate(top_g[:30]):
        bar_pct = round(t["count"] / max_count_global * 100, 1)
        pips = ""
        for d in dom_cfg:
            if d["id"] in stats_d:
                pd = t["par_domaine"].get(d["id"], {})
                has_data = "has-data" if pd.get("count", 0) > 0 else ""
                title = f'{d["label"]}: {pd.get("count",0)} offres ({pd.get("pct",0)}%)'
                pips += (f'<div class="domain-pip {has_data}" style="background:{d["couleur"]}" title="{title}"></div>')
        tools_rows += f"""
    <div class="tool-row" data-tool="{t['outil']}">
      <span class="tool-rank">#{i+1}</span>
      <span class="tool-name">{t['outil']}</span>
      <div class="tool-bar-wrap">
        <div class="tool-bar" data-width="{bar_pct}%" style="width:0%;background:linear-gradient(90deg,#7c6af7,#0ea5e9)"></div>
      </div>
      <div class="tool-domains">{pips}</div>
      <span class="tool-count">{t['count']}</span>
      <span class="tool-pct">{t['pct']}%</span>
    </div>"""

    top15_tools = [t["outil"] for t in top_g[:15]]
    dom_actifs  = [d for d in dom_cfg if d["id"] in stats_d]
    heatmap_headers = '<th class="tool-col">Outil</th>'
    for d in dom_actifs:
        heatmap_headers += f'<th title="{d["label"]}">{d["emoji"]}<br><small style="font-size:0.6rem">{d["label"].split()[0]}</small></th>'
    heatmap_rows = ""
    for outil in top15_tools:
        row_html = f'<tr><td class="heatmap-tool-name">{outil}</td>'
        for d in dom_actifs:
            pd = next((t["par_domaine"].get(d["id"], {}) for t in top_g if t["outil"] == outil), {})
            pct = pd.get("pct", 0)
            if pct == 0:
                bg = "rgba(255,255,255,0.03)"; txt_val = ""
            else:
                alpha = min(0.9, 0.15 + pct / 60)
                bg = _hsl_from_hex(d["couleur"], alpha); txt_val = f"{pct}%"
            row_html += f'<td class="heatmap-cell" style="background:{bg}" title="{d["label"]} · {outil}: {pct}%">{txt_val}</td>'
        row_html += "</tr>"
        heatmap_rows += row_html
    heatmap = f'<table class="heatmap-table"><thead><tr>{heatmap_headers}</tr></thead><tbody>{heatmap_rows}</tbody></table>'

    domain_cards = ""
    for d in dom_cfg:
        if d["id"] not in stats_d:
            continue
        s = stats_d[d["id"]]
        max_d = s["top_outils"][0]["count"] if s["top_outils"] else 1
        mini_bars = '<div class="mini-bar-label">Outils demandés</div>'
        for ot in s["top_outils"][:8]:
            bar_w = round(ot["count"] / max_d * 100)
            mini_bars += f"""
        <div class="mini-tool-row">
          <span class="mini-tool-name">{ot['outil']}</span>
          <div class="mini-bar-wrap"><div class="mini-bar" data-width="{bar_w}%" style="width:0%;background:{d['couleur']}"></div></div>
          <span class="mini-pct">{ot['pct']}%</span>
        </div>"""
        villes_html = ""
        for ville, cnt in s["top_villes"][:6]:
            villes_html += f'<span class="ville-chip">{ville} <strong>·{cnt}</strong></span>'
        domain_cards += f"""
    <div class="domain-card" data-domain="{d['id']}" style="--dc:{d['couleur']}">
      <div class="domain-header">
        <div><div class="domain-label">{d['label']}</div><div class="domain-count">{s['nb_offres']} offres analysées</div></div>
        <span class="domain-emoji">{d['emoji']}</span>
      </div>
      {mini_bars}
      <div class="villes-chips">{villes_html or '<span class="ville-chip" style="color:var(--text2)">Données insuffisantes</span>'}</div>
    </div>"""

    # Section salaires
    salaires_section = _generer_section_salaires(salaires, DOMAINES_CONFIG)

    exemples_html = ""
    for d in dom_cfg:
        if d["id"] not in stats_d:
            continue
        for offre in stats_d[d["id"]]["exemples"]:
            outils_tags = "".join(f'<span class="outil-tag">{o}</span>' for o in offre.get("outils", [])[:6])
            lien = offre.get("lien", "#"); titre = offre.get("titre", "Offre")
            ent = offre.get("entreprise", ""); lieu = offre.get("lieu", ""); date = offre.get("date", "")
            exemples_html += f"""
    <div class="exemple-card">
      <div class="exemple-dot" style="background:{d['couleur']}"></div>
      <div style="flex:1">
        <div class="exemple-titre"><a href="{lien}" target="_blank" style="color:var(--text);text-decoration:none">{titre}</a></div>
        <div class="exemple-meta">
          <span>{d['emoji']} {d['label']}</span>
          {'<span>🏢 ' + ent + '</span>' if ent else ''}
          {'<span>📍 ' + lieu + '</span>' if lieu else ''}
          {'<span>📅 ' + date[:10] + '</span>' if date else ''}
        </div>
        {'<div class="exemple-outils">' + outils_tags + '</div>' if outils_tags else ''}
      </div>
    </div>"""

    if not exemples_html:
        exemples_html = '<p style="color:var(--text2);font-size:0.85rem">Aucun exemple disponible.</p>'

    json_data = json.dumps({
        "top_global": top_g,
        "stats_domaines": {
            k: {"nb_offres": v["nb_offres"], "top_outils": v["top_outils"],
                "top_villes": [{"ville": c, "count": n} for c, n in v["top_villes"]]}
            for k, v in stats_d.items()
        },
        "domaines_config": dom_cfg,
    }, ensure_ascii=False)

    html = DASHBOARD_HTML_TEMPLATE
    html = html.replace("__PERIODE__",           f"{meta['jours']} derniers jours")
    html = html.replace("__DATE_MAJ__",          meta["date_maj"])
    html = html.replace("__NB_TOTAL__",          str(meta["nb_total"]))
    html = html.replace("__NB_DOMAINES__",       str(len(stats_d)))
    html = html.replace("__DOMAIN_FILTERS__",    domain_filters)
    html = html.replace("__KPI_CARDS__",         kpi_cards)
    html = html.replace("__TOOLS_GLOBAL_ROWS__", tools_rows)
    html = html.replace("__HEATMAP__",           heatmap)
    html = html.replace("__DOMAIN_CARDS__",      domain_cards)
    html = html.replace("__SALAIRES_SECTION__",  salaires_section)
    html = html.replace("__EXEMPLES__",          exemples_html)
    html = html.replace("__JSON_DATA__",         json_data)

    Path(output_path).write_text(html, encoding="utf-8")
    print(f"  ✅ Dashboard HTML : {output_path}")
    return output_path


# ============================================================================
#  GÉNÉRATEUR EXCEL (inchangé + feuille Salaires)
# ============================================================================

def generer_excel(analyse, output_path):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError:
        print("  ⚠️  openpyxl non installé. Exécutez : pip install openpyxl")
        return None

    meta    = analyse["meta"]
    top_g   = analyse["top_global"]
    stats_d = analyse["stats_domaines"]
    dom_cfg = analyse["domaines_config"]
    salaires = analyse.get("salaires", {})

    nb_total = meta["nb_total"]
    max_cnt  = top_g[0]["count"] if top_g else 1
    dom_actifs = [d for d in dom_cfg if d["id"] in stats_d]

    BG_DARK="0A0A1A"; BG_MID="12121F"; BG_CARD="1A1A2E"
    WHITE="FFFFFF"; GREY="888899"; GREY_L="C8C8D8"
    GREEN="6EE7B7"; AMBER="F59E0B"; PURPLE="6366F1"

    def ft(bold=False, color=WHITE, sz=9, italic=False):
        return Font(bold=bold, color=color.lstrip("#"), size=sz, italic=italic, name="Arial")
    def fill(c):
        c = c.lstrip("#")
        return PatternFill("solid", start_color=c, fgColor=c)
    def al(h="left", v="center", wrap=False):
        return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
    def cw(ws, col, w):
        ws.column_dimensions[get_column_letter(col)].width = w
    def rh(ws, row, h):
        ws.row_dimensions[row].height = h
    def dat(cell, val, bg=BG_CARD, color=WHITE, bold=False, fmt=None, h="right"):
        cell.value = val; cell.font = ft(bold, color)
        cell.fill = fill(bg); cell.alignment = al(h)
        if fmt: cell.number_format = fmt
    def mix_color(hex_c, alpha):
        hex_c = hex_c.lstrip("#")
        r_h,g_h,b_h = int(hex_c[0:2],16),int(hex_c[2:4],16),int(hex_c[4:6],16)
        br,bg_c,bb = 10,10,26
        r2=int(br+(r_h-br)*alpha); g2=int(bg_c+(g_h-bg_c)*alpha); b2=int(bb+(b_h-bb)*alpha)
        return f"{r2:02X}{g2:02X}{b2:02X}"
    def dark_bg(ws, max_row=None, max_col=16):
        mr = max_row or ws.max_row + 3
        for row in ws.iter_rows(min_row=1, max_row=mr, min_col=1, max_col=max_col):
            for cell in row:
                if cell.fill.patternType is None or cell.fill.fgColor.rgb in ("00000000","FFFFFFFF"):
                    cell.fill = fill(BG_DARK)

    wb = Workbook()
    wb.remove(wb.active)

    # ── Feuille 1 : Tableau de Bord ──────────────────────────────────────────
    ws = wb.create_sheet("📊 Tableau de Bord")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "6366F1"
    widths = [2,22,12,12,12,12,12,12,2,20,10,2,20,10,2]
    for i,w in enumerate(widths,1): cw(ws,i,w)
    for row in range(1,7):
        rh(ws,row,16)
        for col in range(1,16): ws.cell(row,col).fill = fill(BG_DARK)
    ws.merge_cells("B2:H5")
    t=ws["B2"]; t.value="DATA & BI — MARCHÉ EMPLOI FRANCE"
    t.font=Font(bold=True,color=WHITE,size=20,name="Arial"); t.fill=fill(BG_DARK); t.alignment=al("left","center")
    ws.merge_cells("J2:N3"); sub1=ws["J2"]
    sub1.value=f"📅 MAJ : {meta['date_maj']}"; sub1.font=ft(False,GREY_L,8); sub1.fill=fill(BG_DARK); sub1.alignment=al("center")
    ws.merge_cells("J4:N5"); sub2=ws["J4"]
    sub2.value=f"LinkedIn France · {nb_total} offres · {meta['jours']}j"
    sub2.font=ft(False,GREY,8,True); sub2.fill=fill(BG_DARK); sub2.alignment=al("center")
    rh(ws,6,8)
    kr=7; rh(ws,kr,14); rh(ws,kr+1,28); rh(ws,kr+2,16); rh(ws,kr+3,10)
    kpis=[((2,3),"TOTAL OFFRES",nb_total,"00C875","Toutes périodes"),
          ((5,6),"DOMAINES",len(dom_actifs),PURPLE,"Analysés"),
          ((8,9),"OUTILS TRACKÉS",len(top_g),"0EA5E9","Technologies"),
          ((11,12),"MOY. / DOMAINE",round(nb_total/max(len(dom_actifs),1)),"10B981","Offres"),
          ((14,15),"PÉRIODE",f"{meta['jours']}j",AMBER,"LinkedIn France")]
    for (c1,c2),label,val,col,sub in kpis:
        from openpyxl.styles import Border, Side
        lc=get_column_letter(c1); rc=get_column_letter(c2)
        for rr in [kr,kr+1,kr+2]:
            ws.merge_cells(f"{lc}{rr}:{rc}{rr}")
            ws.cell(rr,c1).fill=fill(BG_CARD)
        ws.cell(kr,c1).border=Border(top=Side(style="thick",color=col))
        lbl=ws.cell(kr,c1); lbl.value=label; lbl.font=ft(True,GREY_L,7); lbl.alignment=al("center")
        v=ws.cell(kr+1,c1); v.value=val; v.font=Font(bold=True,color=col,size=18,name="Arial"); v.alignment=al("center")
        s=ws.cell(kr+2,c1); s.value=sub; s.font=ft(False,GREY,7,True); s.alignment=al("center")
    rh(ws,kr+3,12)
    r=kr+4; rh(ws,r,18)
    ws.merge_cells(f"B{r}:G{r}")
    sh=ws[f"B{r}"]; sh.value="🏆  CLASSEMENT GLOBAL DES OUTILS"
    sh.font=ft(True,WHITE,11); sh.fill=fill("1E1E35"); sh.alignment=al("left")
    r+=1
    for ci,(hd,) in enumerate(zip(["Rang","Outil / Technologie","Nb offres","% marché","Barre","Score"]),2):
        c=ws.cell(r,ci); c.value=hd; c.font=ft(True,GREY_L,8); c.fill=fill("2A2A4A"); c.alignment=al("center")
    rh(ws,r,15)
    for i,t_item in enumerate(top_g[:20]):
        r+=1; rh(ws,r,14)
        outil=t_item["outil"]; cnt=t_item["count"]; pct=t_item["pct"]; score=round(cnt/max_cnt*100)
        bg="131325" if i%2==0 else "181830"
        rang_col=["FFD700","C0C0C0","CD7F32"]+["404060"]*20
        bar="█"*max(1,round(score/10))+"░"*(10-max(1,round(score/10)))
        vals=[(f"#{i+1}","center",rang_col[i],False,None),(outil,"left",WHITE,i<3,None),
              (cnt,"center",GREY_L,False,"#,##0"),(pct/100,"center",GREEN if pct>30 else GREY_L,False,"0.0%"),
              (bar[:10],"left",PURPLE,False,None),(score,"center",GREEN if score>70 else (AMBER if score>40 else GREY),True,None)]
        for ci,(v,h,col,bold,fmt) in enumerate(vals,2):
            c=ws.cell(r,ci); c.value=v; c.font=ft(bold,col,9); c.fill=fill(bg); c.alignment=al(h)
            if fmt: c.number_format=fmt
    dark_bg(ws)

    # ── Feuille 2 : Heatmap ─────────────────────────────────────────────────
    ws2=wb.create_sheet("🔥 Heatmap")
    ws2.sheet_view.showGridLines=False; ws2.sheet_properties.tabColor="EC4899"
    ws2.freeze_panes="B5"
    cw(ws2,1,24)
    for col in range(2,len(dom_actifs)+2): cw(ws2,col,16)
    ws2.merge_cells(f"A1:{get_column_letter(len(dom_actifs)+1)}1")
    t2=ws2["A1"]; t2.value="HEATMAP — Outils × Domaines (% offres par domaine)"
    t2.font=Font(bold=True,color=WHITE,size=13,name="Arial"); t2.fill=fill(BG_DARK); t2.alignment=al("center"); rh(ws2,1,22)
    ws2.merge_cells(f"A2:{get_column_letter(len(dom_actifs)+1)}2")
    s2=ws2["A2"]; s2.value=f"LinkedIn France · {nb_total} offres · {meta['date_maj']}"
    s2.font=ft(False,GREY,8,True); s2.fill=fill(BG_DARK); s2.alignment=al("center"); rh(ws2,2,14); rh(ws2,3,6)
    for col in range(1,len(dom_actifs)+2): ws2.cell(3,col).fill=fill(BG_DARK)
    r2=4; rh(ws2,r2,30)
    c2=ws2.cell(r2,1); c2.value="Outil / Technologie"; c2.font=ft(True,GREY_L,9); c2.fill=fill("1E1E35"); c2.alignment=al("left")
    for i,d in enumerate(dom_actifs):
        c=ws2.cell(r2,i+2); c.value=f"{d['emoji']}\n{d['label']}"
        c.font=ft(True,WHITE,8); c.fill=fill(d["couleur"])
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    top25=[t["outil"] for t in top_g[:25]]
    for ri,outil in enumerate(top25):
        r2+=1; rh(ws2,r2,15)
        bg="131325" if ri%2==0 else "181830"
        nc=ws2.cell(r2,1); nc.value=outil; nc.font=ft(False,WHITE,9); nc.fill=fill(bg); nc.alignment=al("left")
        for ci,d in enumerate(dom_actifs):
            did=d["id"]; nb_d=stats_d[did]["nb_offres"]
            cnt=next((t["par_domaine"].get(did,{}).get("count",0) for t in top_g if t["outil"]==outil),0)
            pct=round(cnt/nb_d*100,1) if cnt>0 else 0
            cell=ws2.cell(r2,ci+2)
            if pct==0:
                cell.value="—"; cell.font=ft(False,"2A2A4A",9); cell.fill=fill(bg)
            else:
                alpha=min(0.9,0.15+pct/60)
                cell.value=pct/100; cell.number_format="0%"
                cell.font=ft(bold=(pct>50),color=WHITE if pct>20 else GREY_L,sz=9)
                cell.fill=fill(mix_color(d["couleur"],alpha))
            cell.alignment=al("center")
    dark_bg(ws2,max_col=len(dom_actifs)+2)

    # ── Feuille 3 : 💰 Salaires ──────────────────────────────────────────────
    ws3=wb.create_sheet("💰 Salaires")
    ws3.sheet_view.showGridLines=False; ws3.sheet_properties.tabColor="F59E0B"
    ws3.freeze_panes="A4"
    col_widths=[2,26,22,14,14,14,14,14,24,2]
    for i,w in enumerate(col_widths,1): cw(ws3,i,w)
    ws3.merge_cells("A1:J1")
    t3=ws3["A1"]; t3.value="SALAIRES PAR DOMAINE & NIVEAU — France 2025-2026 (€ brut annuel)"
    t3.font=Font(bold=True,color=WHITE,size=13,name="Arial"); t3.fill=fill(BG_DARK); t3.alignment=al("center"); rh(ws3,1,22)
    ws3.merge_cells("A2:J2"); s3=ws3["A2"]
    s3.value=f"Sources : Glassdoor, Jedha, Jeveuxetredatascientist.fr, Licorne Society, Data Recrutement · MAJ {meta['date_maj']}"
    s3.font=ft(False,GREY,8,True); s3.fill=fill(BG_DARK); s3.alignment=al("center"); rh(ws3,2,14); rh(ws3,3,8)
    for col in range(1,11): ws3.cell(3,col).fill=fill(BG_DARK)
    r3=4; rh(ws3,r3,16)
    headers=["#","Domaine","Niveau","Min (k€)","Q1 (k€)","Médiane (k€)","Q3 (k€)","Max (k€)","Note / Source",""]
    for ci,h in enumerate(headers,1):
        c=ws3.cell(r3,ci); c.value=h; c.font=ft(True,GREY_L,9); c.fill=fill("1E1E35"); c.alignment=al("center")
    r3+=1; gi=1
    niveau_colors={"Junior":"F59E0B","Confirmé":"10B981","Senior":"6366F1"}
    for did,s in salaires.items():
        d_cfg=next((d for d in DOMAINES_CONFIG if d["id"]==did), None)
        if not d_cfg: continue
        dom_couleur=d_cfg["couleur"].lstrip("#")
        ws3.merge_cells(f"A{r3}:J{r3}")
        sep=ws3[f"A{r3}"]; sep.value=f"  {s['emoji']}  {s['label'].upper()}"
        sep.font=Font(bold=True,color=WHITE,size=9,name="Arial")
        sep.fill=fill(dom_couleur); sep.alignment=al("left"); rh(ws3,r3,14); r3+=1
        for niveau_name,vals in s["niveaux"].items():
            bg="131325" if gi%2==0 else "181830"; rh(ws3,r3,14)
            niveau_key=next((k for k in niveau_colors if k.lower() in niveau_name.lower()),"Junior")
            nc=niveau_colors[niveau_key]
            dat(ws3.cell(r3,1),gi,bg,GREY,False,None,"center")
            dat(ws3.cell(r3,2),f"{s['emoji']} {s['label']}",bg,dom_couleur.upper(),True,None,"left")
            dat(ws3.cell(r3,3),niveau_name,bg,nc,True,None,"left")
            dat(ws3.cell(r3,4),round(vals["min"]/1000,1),bg,GREY_L,False,"0.0","center")
            dat(ws3.cell(r3,5),round(vals["q1"]/1000,1),bg,GREY_L,False,"0.0","center")
            dat(ws3.cell(r3,6),round(vals["median"]/1000,1),bg,nc,True,"0.0","center")
            dat(ws3.cell(r3,7),round(vals["q3"]/1000,1),bg,GREY_L,False,"0.0","center")
            dat(ws3.cell(r3,8),round(vals["max"]/1000,1),bg,GREY_L,False,"0.0","center")
            note_src=s.get("note","")+" | "+s["sources"][0]["url"] if s.get("sources") else s.get("note","")
            dat(ws3.cell(r3,9),note_src[:120],bg,GREY,False,None,"left")
            r3+=1; gi+=1
    dark_bg(ws3,max_row=r3+3,max_col=10)

    # ── Feuille 4 : Données Brutes ────────────────────────────────────────────
    ws4=wb.create_sheet("📋 Données Brutes")
    ws4.sheet_view.showGridLines=False; ws4.sheet_properties.tabColor="F59E0B"
    ws4.freeze_panes="A3"
    for i,w in enumerate([3,22,10,10,18,18],1): cw(ws4,i,w)
    ws4.merge_cells("A1:F1"); t4=ws4["A1"]
    t4.value="DONNÉES BRUTES — Offres & Outils par Domaine"
    t4.font=Font(bold=True,color=WHITE,size=13,name="Arial"); t4.fill=fill(BG_DARK); t4.alignment=al("center"); rh(ws4,1,20)
    for ci,h in enumerate(["#","Domaine","Nb offres","Outils uniques","Outil #1","Outil #2"],1):
        c=ws4.cell(2,ci); c.value=h; c.font=ft(True,GREY_L,9); c.fill=fill("1E1E35"); c.alignment=al("center")
    rh(ws4,2,15)
    for i,d in enumerate(dom_actifs):
        r4=i+3; rh(ws4,r4,14)
        s=stats_d[d["id"]]; nb_d=s["nb_offres"]; top2=s["top_outils"][:2]
        bg="131325" if i%2==0 else "181830"
        dat(ws4.cell(r4,1),i+1,bg,GREY,False,None,"center")
        dat(ws4.cell(r4,2),f"{d['emoji']} {d['label']}",bg,d["couleur"].lstrip("#"),True,None,"left")
        dat(ws4.cell(r4,3),nb_d,bg,WHITE,True,"#,##0","center")
        dat(ws4.cell(r4,4),len(s["top_outils"]),bg,GREY_L,False,None,"center")
        for j,ot in enumerate(top2):
            dat(ws4.cell(r4,5+j),f"{ot['outil']} ({ot['pct']}%)",bg,GREEN,False,None,"left")
    dark_bg(ws4,max_row=len(dom_actifs)+6)

    # ── Feuille 5 : Exemples d'Offres ─────────────────────────────────────────
    ws5=wb.create_sheet("💼 Exemples d'Offres")
    ws5.sheet_view.showGridLines=False; ws5.sheet_properties.tabColor="8B5CF6"
    ws5.freeze_panes="A3"
    for i,w in enumerate([3,28,22,14,12,30],1): cw(ws5,i,w)
    ws5.merge_cells("A1:F1"); t5=ws5["A1"]
    t5.value="EXEMPLES D'OFFRES RÉCENTES — LinkedIn France"
    t5.font=Font(bold=True,color=WHITE,size=13,name="Arial"); t5.fill=fill(BG_DARK); t5.alignment=al("center"); rh(ws5,1,20)
    for ci,h in enumerate(["#","Intitulé","Entreprise","Localisation","Date","Outils détectés"],1):
        c=ws5.cell(2,ci); c.value=h; c.font=ft(True,GREY_L,9); c.fill=fill("1E1E35"); c.alignment=al("center")
    rh(ws5,2,15)
    r5=3; gi=1
    for d in dom_actifs:
        s=stats_d[d["id"]]; exemples=s.get("exemples",[])
        if not exemples: continue
        ws5.merge_cells(f"A{r5}:F{r5}")
        sep=ws5[f"A{r5}"]; sep.value=f"  {d['emoji']}  {d['label'].upper()}"
        sep.font=Font(bold=True,color=WHITE,size=9,name="Arial")
        sep.fill=fill(d["couleur"].lstrip("#")); sep.alignment=al("left"); rh(ws5,r5,14); r5+=1
        for i,offre in enumerate(exemples):
            bg="131325" if i%2==0 else "181830"; rh(ws5,r5,14)
            dat(ws5.cell(r5,1),gi,bg,GREY,False,None,"center")
            dat(ws5.cell(r5,2),offre.get("titre",""),bg,WHITE,True,None,"left")
            dat(ws5.cell(r5,3),offre.get("entreprise",""),bg,GREY_L,False,None,"left")
            dat(ws5.cell(r5,4),offre.get("lieu",""),bg,GREY_L,False,None,"center")
            dat(ws5.cell(r5,5),offre.get("date","")[:10] if offre.get("date") else "",bg,GREY,False,None,"center")
            outils_str=", ".join(offre.get("outils",[])) if isinstance(offre.get("outils",[]),list) else ""
            dat(ws5.cell(r5,6),outils_str,bg,d["couleur"].lstrip("#"),False,None,"left")
            r5+=1; gi+=1
    dark_bg(ws5,max_row=r5+3)

    Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)
    size_kb = Path(output_path).stat().st_size // 1024
    print(f"  ✅ Excel généré : {output_path} ({size_kb} KB)")
    return output_path


# ============================================================================
#  CACHE
# ============================================================================

def charger_cache(cache_path):
    p = Path(cache_path)
    if p.exists():
        try:
            with open(p, encoding="utf-8") as f:
                data = json.load(f)
                print(f"  📦 Cache chargé : {len(data.get('offres',[]))} offres ({data.get('ts','?')[:10]})")
                return data
        except Exception:
            pass
    return {"offres": [], "ts": ""}

def sauver_cache(cache_path, offres):
    p = Path(cache_path)
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump({"offres": offres, "ts": datetime.now().isoformat()}, f, ensure_ascii=False, indent=2)
    print(f"  💾 Cache sauvegardé : {len(offres)} offres → {cache_path}")


# ============================================================================
#  RAPPORT
# ============================================================================

def rapport(resultats, duree, html_path, excel_path=None):
    print("\n" + "═"*55)
    print("  RAPPORT FINAL")
    print("═"*55)
    total = 0
    for label, nb in resultats.items():
        print(f"  {label:<38}  {nb:3d} offres")
        total += nb
    print("─"*55)
    print(f"  {'TOTAL':<38}  {total:3d}")
    print(f"  Durée : {duree:.0f}s")
    print("═"*55)
    print(f"\n  📄 HTML   : {html_path}")
    if excel_path:
        print(f"  📊 Excel  : {excel_path}")
    print()


# ============================================================================
#  MAIN
# ============================================================================

def main():
    dossier      = "/Users/ericjasp/Documents/analyse_offre_emploi"
    nom_html     = "linkedin_data_dashboard.html"
    nom_excel    = "linkedin_data_dashboard.xlsx"
    nom_cache    = "linkedin_jobs_cache.json"
    max_offres   = 100
    jours        = 30
    pays         = "France"
    delai_pages  = (3.0, 7.0)
    delai_dom    = (10, 20)
    gen_excel    = True
    chrome_vis   = False

    parser = argparse.ArgumentParser(description="Scraper LinkedIn Jobs → Dashboard HTML + Excel Data & BI v2")
    parser.add_argument("--dossier",  default=dossier)
    parser.add_argument("--max",      type=int, default=max_offres)
    parser.add_argument("--jours",    type=int, default=jours)
    parser.add_argument("--domaines", nargs="*")
    parser.add_argument("--visible",  action="store_true", default=chrome_vis)
    parser.add_argument("--dry-run",  action="store_true")
    parser.add_argument("--no-cache", action="store_true")
    parser.add_argument("--no-excel", action="store_true")
    args = parser.parse_args()

    dossier_out = Path(args.dossier)
    html_path   = dossier_out / nom_html
    excel_path  = dossier_out / nom_excel
    cache_path  = dossier_out / nom_cache
    dossier_out.mkdir(parents=True, exist_ok=True)

    print("\n" + "█"*55)
    print("  DATA & BI — Scraper LinkedIn Jobs v2")
    print(f"  Démarrage : {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    print("█"*55)

    domaines = DOMAINES_CONFIG
    if args.domaines:
        filtres = [f.lower() for f in args.domaines]
        domaines = [d for d in DOMAINES_CONFIG if any(f in d["label"].lower() for f in filtres)]
        if not domaines:
            print(f"\n⚠️  Aucun domaine trouvé pour : {args.domaines}")
            for d in DOMAINES_CONFIG:
                print(f"     • {d['label']}")
            sys.exit(1)

    cache = charger_cache(str(cache_path)) if not args.no_cache else {"offres": [], "ts": ""}
    toutes_offres = cache.get("offres", [])
    resultats = {}
    t_start = time.time()

    if not args.dry_run:
        chrome = ChromeDriver(headless=not args.visible)
        scraper = LinkedInJobsScraper(chrome, max_offres=args.max, jours=args.jours, pays=pays)
        try:
            for i, domaine in enumerate(domaines):
                offres_dom = scraper.scraper_domaine(domaine, delai_pages=delai_pages)
                resultats[domaine["label"]] = len(offres_dom)
                existants = {hashlib.md5((o.get("titre","") + o.get("entreprise","")).encode()).hexdigest() for o in toutes_offres}
                nouvelles = [o for o in offres_dom if hashlib.md5((o.get("titre","") + o.get("entreprise","")).encode()).hexdigest() not in existants]
                toutes_offres.extend(nouvelles)
                if i < len(domaines) - 1:
                    delai = random.uniform(*delai_dom)
                    time.sleep(delai)
        except KeyboardInterrupt:
            print("\n\n⚠️  Interruption — génération avec données collectées...")
        finally:
            chrome.quit()
        sauver_cache(str(cache_path), toutes_offres)
    else:
        print(f"  [DRY-RUN] Cache uniquement ({len(toutes_offres)} offres)")
        for d in domaines:
            resultats[d["label"]] = sum(1 for o in toutes_offres if o.get("domaine_id") == d["id"])

    print(f"\n  🔬 Analyse de {len(toutes_offres)} offres...")
    analyse = analyser(toutes_offres, domaines, args.jours)
    generer_dashboard(analyse, str(html_path))

    excel_out = None
    if gen_excel and not args.no_excel:
        generer_excel(analyse, str(excel_path))
        excel_out = str(excel_path)

    rapport(resultats, time.time() - t_start, str(html_path), excel_out)
    print(f"  ✅ Terminé à {datetime.now().strftime('%H:%M:%S')}\n")


if __name__ == "__main__":
    main()