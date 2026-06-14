#!/usr/bin/env python3
"""
Scraper HelloWork orienté métiers Data/BI.

Objectif:
- récupérer des offres similaires à la version LinkedIn
- extraire des informations comparables pour aider au choix:
  titre, entreprise, lieu, contrat, salaire, télétravail, expérience,
  niveau d'études, date de publication, missions, profil, outils détectés
- exporter en JSON + CSV + Excel + Dashboard HTML (selon flags)

Installation:
  pip install requests beautifulsoup4 lxml openpyxl

================================================================
DEUX FAÇONS DE LANCER
================================================================

1) Depuis VSCode (recommandé pour itérer rapidement):
   - Modifie le bloc RUN_CONFIG ci-dessous selon tes besoins
   - Ouvre ce fichier dans VSCode et appuie sur F5 (ou clique sur le ▶
     "Run Python File" en haut à droite). Aucun argument CLI nécessaire.

2) Depuis le terminal (les args CLI écrasent RUN_CONFIG):
     python job_scrapper_hellowork.py
     python job_scrapper_hellowork.py --max 120
     python job_scrapper_hellowork.py --domaines data_analyst data_engineering
     python job_scrapper_hellowork.py --domaines data_engineering \\
         --pages-per-domain 30 --max 500 \\
         --no-json --no-csv --no-summary --no-html
"""

from __future__ import annotations

import argparse
import csv
import hashlib
import json
import random
import re
import time
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path
from typing import Iterable
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup


# ============================================================
# CONFIGURATION RAPIDE (utilisée quand on lance depuis VSCode)
# ------------------------------------------------------------
# Modifie ces valeurs puis appuie sur F5 dans VSCode.
# Si tu lances en CLI avec des arguments, ils prennent le dessus
# sur ces valeurs (les args CLI écrasent RUN_CONFIG).
# ============================================================
RUN_CONFIG = {
    # Dossier de sortie pour tous les fichiers générés
    "dossier": r"/Users/ericjasp/Documents/analyse_offre_emploi/output",

    # Plafond global du nombre d'offres collectées (toutes domaines confondus)
    "max": 500,

    # Profondeur de pagination PAR URL seed (et non plus globale).
    # Chaque domaine a maintenant plusieurs URLs seed (page métier +
    # mots-clés). On explore chacune indépendamment avec cette profondeur.
    # Plus c'est grand, plus on remonte loin dans le temps sur chaque seed.
    "pages_per_domain": 10,

    # Liste d'IDs de domaines à scraper (None = tous les domaines DOMAINES_CONFIG).
    # IDs disponibles: "bi", "data_analyst", "data_engineering",
    #                  "data_governance", "analytics_engineer", "data_pm"
    # Exemple un seul domaine: ["data_engineering"]
    # Exemple plusieurs:        ["data_analyst", "data_engineering"]
    "domaines": ["bi", "data_analyst", "data_engineering",
                     "data_governance", "analytics_engineer"],

    # Si True: ne scrape pas, ré-utilise simplement le cache existant
    "dry_run": False,

    # Si True: ignore le cache local (repart de zéro)
    "no_cache": False,

    # Quels fichiers GÉNÉRER (False = on génère, True = on ignore)
    # Exemple "Excel seulement": passer tous les autres à True
    "no_json": True,
    "no_csv": True,
    "no_summary": True,
    "no_html": True,
    "no_excel": False,
}


class PARAMS:
    DOSSIER_SORTIE = r"/Users/ericjasp/Documents/analyse_offre_emploi/output"
    NOM_JSON = "hellowork_jobs_data.json"
    NOM_CSV = "hellowork_jobs_data.csv"
    NOM_SUMMARY = "hellowork_jobs_summary.json"
    NOM_HTML = "hellowork_jobs_dashboard.html"
    NOM_EXCEL = "hellowork_jobs_dashboard.xlsx"
    NOM_CACHE = "hellowork_jobs_cache.json"
    MAX_OFFRES = 1000
    PAGES_PAR_DOMAINE = 10
    TIMEOUT = 25
    DELAI_REQUETES = (1.0, 2.2)


DOMAINES_CONFIG = [
    {
        "id": "bi",
        "label": "Business Intelligence",
        "emoji": "📊",
        "queries": ["business intelligence", "analyste business intelligence", "consultant bi"],
        "seed_urls": [
            # Pages métier officielles HelloWork
            "https://www.hellowork.com/fr-fr/emploi/metier_analyste-business-intelligence.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_ingenieur-decisionnel.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_chef-projet-decisionnel.html",
            # Recherches mot-clé (élargissement)
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_business-intelligence.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_consultant-bi.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_power-bi.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_tableau.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_qlik.html",
        ],
        "keywords": [
            "Power BI", "Tableau", "QlikSense", "Qlik", "Looker", "MicroStrategy",
            "SSRS", "SSAS", "DAX", "MDX", "Cognos", "SAP BusinessObjects",
            "Metabase", "Superset", "Grafana", "Sisense",
        ],
    },
    {
        "id": "data_analyst",
        "label": "Data Analyst",
        "emoji": "🔍",
        "queries": ["data analyst", "analyste données"],
        "seed_urls": [
            # Pages métier officielles HelloWork
            "https://www.hellowork.com/fr-fr/emploi/metier_data-analyst.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_analyste-de-donnees.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_business-analyst.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_analyste-bi.html",
            # Recherches mot-clé (élargissement)
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-analyst.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_analyste-donnees.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-analyste.html",
        ],
        "keywords": [
            "SQL", "Python", "R", "Excel", "Power BI", "Tableau", "Pandas",
            "NumPy", "Matplotlib", "Seaborn", "Plotly", "Google Analytics",
            "BigQuery", "Looker", "dbt", "Jupyter", "SAS", "SPSS",
        ],
    },
    {
        "id": "data_engineering",
        "label": "Data Engineering",
        "emoji": "⚙️",
        "queries": ["data engineer", "ingénieur données"],
        "seed_urls": [
            # Pages métier officielles HelloWork
            "https://www.hellowork.com/fr-fr/emploi/metier_data-engineer.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_ingenieur-big-data.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_data-engineer-ia.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_data-architect.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_consultant-big-data.html",
            # Recherches mot-clé (élargissement)
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-engineer.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_big-data.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_etl.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_databricks.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_snowflake.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-platform.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_ingenieur-data.html",
        ],
        "keywords": [
            "Apache Spark", "Spark", "Kafka", "Airflow", "dbt", "Hadoop",
            "Databricks", "Snowflake", "BigQuery", "Redshift", "PostgreSQL",
            "Python", "Scala", "Java", "Docker", "Kubernetes", "Terraform",
            "AWS", "Azure", "GCP", "Luigi", "Prefect", "Flink",
            "Delta Lake", "Apache Iceberg", "Nifi",
        ],
    },

    {
        "id": "data_governance",
        "label": "Data Governance / Management",
        "emoji": "🛡️",
        "queries": ["data governance", "data management", "data steward", "data manager"],
        "seed_urls": [
            # Pages métier officielles HelloWork
            "https://www.hellowork.com/fr-fr/emploi/metier_data-manager.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_responsable-data.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_data-protection-officer.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_chief-data-officer.html",
            # Recherches mot-clé (élargissement)
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-governance.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-management.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-steward.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_master-data.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-quality.html",
        ],
        "keywords": [
            "Collibra", "Alation", "Atlan", "DataHub", "Apache Atlas",
            "Informatica", "Talend", "SQL", "Power BI", "Tableau",
            "Microsoft Purview", "dbt", "Monte Carlo", "Great Expectations",
        ],
    },
    {
        "id": "analytics_engineer",
        "label": "Analytics Engineering",
        "emoji": "🔧",
        "queries": ["analytics engineer", "dbt developer", "data modeling"],
        "seed_urls": [
            # Recherches mot-clé (rôle relativement nouveau, peu de pages métier dédiées)
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_analytics-engineer.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_dbt.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-modeling.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_modelisation-donnees.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_looker.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_fivetran.html",
        ],
        "keywords": [
            "dbt", "SQL", "BigQuery", "Snowflake", "Redshift", "Looker",
            "Metabase", "Python", "Airflow", "Fivetran", "Stitch",
            "Databricks", "Terraform", "Git", "GitHub Actions",
        ],
    },
    {
        "id": "data_pm",
        "label": "Data Project Manager",
        "emoji": "📋",
        "queries": ["chef de projet data", "data project manager"],
        "seed_urls": [
            # Pages métier officielles HelloWork
            "https://www.hellowork.com/fr-fr/emploi/metier_chef-projet-data.html",
            "https://www.hellowork.com/fr-fr/emploi/metier_chef-projet-decisionnel.html",
            # Recherches mot-clé (élargissement)
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_chef-de-projet-data.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_data-project-manager.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_product-manager-data.html",
            "https://www.hellowork.com/fr-fr/emploi/mot-cle_product-owner-data.html",
        ],
        "keywords": [
            "SQL", "Power BI", "Tableau", "Jira", "Confluence", "Python",
            "Agile", "Scrum", "Azure", "AWS", "dbt", "Snowflake",
            "Talend", "Informatica", "SAP", "Excel", "PowerPoint",
        ],
    },
]

# {
#         "id": "data_science",
#         "label": "Data Science",
#         "emoji": "🤖",
#         "queries": ["data scientist", "machine learning engineer", "mlops"],
#         "seed_urls": [
#             "https://www.hellowork.com/fr-fr/emploi/metier_data-scientist.html",
#         ],
#         "keywords": [
#             "Python", "R", "TensorFlow", "PyTorch", "Scikit-learn", "Keras",
#             "XGBoost", "LightGBM", "MLflow", "Kubeflow", "SageMaker",
#             "Hugging Face", "LangChain", "SQL", "Spark", "Databricks",
#             "Docker", "Kubernetes", "FastAPI", "NumPy", "Pandas",
#             "OpenCV", "NLTK", "spaCy",
#         ],
#     },
TOUS_OUTILS = sorted(
    set(tool for domaine in DOMAINES_CONFIG for tool in domaine["keywords"]) | {
        "SQL", "Python", "R", "Git", "Docker", "Kubernetes", "AWS", "Azure", "GCP",
        "Spark", "Kafka", "Airflow", "dbt", "Snowflake", "BigQuery", "Databricks",
        "Power BI", "Tableau", "Looker", "Redshift", "PostgreSQL", "MySQL",
        "TensorFlow", "PyTorch", "Scikit-learn", "MLflow", "FastAPI",
        "Terraform", "Fivetran", "Stitch", "Talend", "Informatica", "Excel",
    }
)


CONTRATS = {
    "CDI", "CDD", "Intérim", "Stage", "Alternance", "Indépendant",
    "Franchise", "Associé", "Fonctionnaire", "Freelance", "Stage de lycée",
}

SECTION_HEADERS = {
    "missions": [
        "Les missions du poste", "Détail du poste", "Le job",
        "Mission", "Missions", "Vos missions", "Le poste",
    ],
    "profil": [
        "Le profil recherché", "Profil recherché", "Profil",
        "Votre profil", "Compétences requises", "Compétences",
        "Le candidat idéal", "Qualifications",
    ],
    "entreprise": [
        "L'entreprise", "À propos de l'entreprise", "À propos",
        "Présentation de l'entreprise", "Notre entreprise",
    ],
}

STOP_HEADERS = {
    "Le profil recherché",
    "Profil recherché",
    "L'entreprise",
    "Envoyez votre candidature",
    "Ces offres pourraient aussi",
    "Recherches similaires",
    "Créez votre compte Hellowork et activez votre alerte",
}

# ============================================================
# 2) detecter_outils — fix faux positifs sur "R"
#
# Validé sur :
#   ✅ R&D, RGPD, R.A.S., R.C.S., "Réf : R12345", "responsable. R"
#       → tous correctement rejetés
#   ✅ "langage R", "R/Python", "Python, R", "R Studio", "R Shiny",
#       "Environnement R", "Code en R" → tous correctement détectés
# ============================================================
OUTILS_AMBIGUS = {"R"}
 
# Inline flag (?i:...) : contexte insensible à la casse, mais le R reste majuscule.
# Cela évite de matcher tout les "r" minuscules dans le texte normal.
PATTERNS_AMBIGUS = {
    "R": [
        # "langage R", "programmation R", "code en R", "environnement R", etc.
        r"(?i:\b(?:langage|programmation|logiciel|d[ée]veloppement|maitris(?:e|er)|ma[îi]tris(?:e|er)|environnement|code\s+en|en))\s+R\b",
        # "R, Python" / "R/Python"
        r"\bR\s*[/,]\s*(?i:Python|SAS|SPSS|SQL|Julia|Matlab|Stata|Scala)\b",
        # "Python, R" / "Python/R"
        r"(?i:\b(?:Python|SAS|SPSS|SQL|Julia|Matlab|Stata|Scala))\s*[/,]\s*R\b",
        # "R Studio", "R Markdown", "R Shiny"
        r"\bR\s*(?i:Studio|Markdown|Shiny)\b",
    ],
}


# ============================================================
# 4) NOUVELLE méthode extraire_meta_haut_page (DANS la classe)
#
# Validée sur 4 cas réels :
#   ✅ Securitas (CDI, fourchette annuelle, lieu composé)
#   ✅ Coface (pas de salaire — bloc INSEE correctement ignoré)
#   ✅ 5 Degrés (CDI, télétravail, référence multi-segments)
#   ✅ Carrefour (CDD, salaire mensuel avec décimales)
# ============================================================
 
_CONTRATS_REGEX = (
    r"CDI|CDD|Intérim|Stage de lycée|Stage|Alternance|Indépendant|"
    r"Franchise|Associé|Fonctionnaire|Freelance"
)

def nettoyer_texte(texte: str) -> str:
    texte = re.sub(r"\s+", " ", texte or "").strip()
    return texte


def lignes_propres(node) -> list[str]:
    if not node:
        return []
    lignes = []
    for brut in node.get_text("\n", strip=True).splitlines():
        propre = nettoyer_texte(brut)
        if propre:
            lignes.append(propre)
    return lignes


def detecter_outils(texte: str) -> list[str]:
    """Détecte les outils/technos cités dans le texte d'une offre."""
    trouves: list[str] = []
    if not texte:
        return trouves
 
    texte_lower = texte.lower()
 
    # Détection standard pour outils non-ambigus
    for outil in TOUS_OUTILS:  # noqa : importé du module principal
        if outil in OUTILS_AMBIGUS:
            continue
        pattern = r"(?<![a-z0-9])" + re.escape(outil.lower()) + r"(?![a-z0-9])"
        if re.search(pattern, texte_lower):
            trouves.append(outil)
 
    # Détection contextuelle (case-aware) pour outils ambigus
    for outil in OUTILS_AMBIGUS:
        if outil not in TOUS_OUTILS:
            continue
        for pat in PATTERNS_AMBIGUS.get(outil, []):
            if re.search(pat, texte):
                trouves.append(outil)
                break
 
    return trouves


def parse_date_fr(date_str: str) -> datetime | None:
    try:
        return datetime.strptime(date_str, "%d/%m/%Y")
    except Exception:
        return None


def extraire_salaire_annuel(salaire: str) -> dict:
    texte = (salaire or "").replace("\xa0", " ")
    texte = re.sub(r"\s+", " ", texte).strip()
 
    if not texte or not re.search(r"€|\bEUR\b|k€|K€", texte, re.I):
        return {"min": None, "max": None, "median": None, "period": "", "raw": texte}
 
    texte_low = texte.lower()
    if re.search(r"/\s*mois|par\s+mois|\bmensuel|\bmensuelle\b", texte_low):
        period = "mois"
    elif re.search(r"/\s*heure|par\s+heure|\bhoraire\b|€\s*/\s*h\b|/h\b", texte_low):
        period = "heure"
    elif re.search(r"/\s*jour|par\s+jour|\btjm\b|\bjournalier\b|€\s*/\s*j\b|/j\b", texte_low):
        period = "jour"
    else:
        period = "an"
 
    a_des_k = bool(re.search(r"k€|K€|\d+\s*[kK]\b", texte))
    nombres = []
    for match in re.findall(r"\d[\d\s.,]*", texte):
        propre = match.replace(" ", "").replace(",", ".").rstrip(".")
        try:
            v = float(propre)
        except ValueError:
            continue
        if a_des_k and v < 1000:
            v *= 1000
        nombres.append(v)
 
    if not nombres:
        return {"min": None, "max": None, "median": None, "period": period, "raw": texte}
 
    multiplicateur = {"an": 1, "mois": 12, "heure": 1600, "jour": 220}[period]
    valeurs = [round(v * multiplicateur, 2) for v in nombres[:2]]
    if len(valeurs) == 1:
        vmin = vmax = valeurs[0]
    else:
        vmin, vmax = min(valeurs), max(valeurs)
 
    return {
        "min": vmin,
        "max": vmax,
        "median": round((vmin + vmax) / 2, 2),
        "period": period,
        "raw": texte,
    }
 

def detecter_seniorite(offre: dict) -> str:
    texte = " ".join(
        [
            offre.get("titre", ""),
            offre.get("experience", ""),
            offre.get("profil", ""),
            offre.get("missions", ""),
        ]
    ).lower()
    if any(x in texte for x in ["senior", "lead", "expert", "7 ans", "5 ans min", "confirmé"]):
        return "senior"
    if any(x in texte for x in ["junior", "alternance", "stage", "- 1 an", "0-2 ans", "débutant"]):
        return "junior"
    return "intermediaire"


def percent(part: int, total: int) -> float:
    return round(part / total * 100, 1) if total else 0.0


def median(values: list[float]) -> float | None:
    if not values:
        return None
    valeurs = sorted(values)
    n = len(valeurs)
    mid = n // 2
    if n % 2 == 1:
        return valeurs[mid]
    return round((valeurs[mid - 1] + valeurs[mid]) / 2, 2)


def fmt_k(amount: float | None) -> str:
    if amount is None:
        return "n/a"
    return f"{amount / 1000:.1f}k€"


def html_escape(value: str) -> str:
    return (
        str(value or "")
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


def js_escape(value: str) -> str:
    return str(value or "").replace("\\", "\\\\").replace("`", "\\`").replace("${", "\\${")


class HelloWorkScraper:
    def __init__(self, max_offres: int = 100, pages_par_domaine: int = 5):
        self.max_offres = max_offres
        self.pages_par_domaine = pages_par_domaine
        self.session = requests.Session()
        self.session.headers.update(
            {
                "User-Agent": (
                    "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                    "AppleWebKit/537.36 (KHTML, like Gecko) "
                    "Chrome/135.0.0.0 Safari/537.36"
                ),
                "Accept-Language": "fr-FR,fr;q=0.9,en;q=0.7",
            }
        )

    def _attendre(self) -> None:
        time.sleep(random.uniform(*PARAMS.DELAI_REQUETES))

    def fetch_soup(self, url: str) -> BeautifulSoup | None:
        try:
            response = self.session.get(url, timeout=PARAMS.TIMEOUT)
            response.raise_for_status()
            return BeautifulSoup(response.text, "lxml")
        except Exception as exc:
            print(f"  ⚠️  Impossible de charger {url} : {exc}")
            return None

    def extraire_liens_offres(self, soup: BeautifulSoup) -> list[str]:
        liens = []
        vus = set()
        for a in soup.find_all("a", href=True):
            href = a["href"].strip()
            if not re.search(r"/fr-fr/emplois/\d+\.html", href):
                continue
            lien = href if href.startswith("http") else urljoin("https://www.hellowork.com", href)
            if lien not in vus:
                vus.add(lien)
                liens.append(lien)
        return liens

    def extraire_liens_pagination(self, soup: BeautifulSoup, current_url: str) -> list[str]:
        liens = []
        vus = {current_url}
        for a in soup.find_all("a", href=True):
            libelle = nettoyer_texte(a.get_text())
            href = a["href"].strip()
            if not href:
                continue
            if not libelle.isdigit():
                continue
            lien = href if href.startswith("http") else urljoin("https://www.hellowork.com", href)
            if "hellowork.com/fr-fr/emploi/" not in lien:
                continue
            if lien not in vus:
                vus.add(lien)
                liens.append(lien)
        return liens

    def extraire_section(self, soup: BeautifulSoup, headers: Iterable[str]) -> str:
        for header in headers:
            titre = soup.find(lambda tag: tag.name in {"h2", "h3"} and nettoyer_texte(tag.get_text()) == header)
            if not titre:
                continue

            morceaux = []
            for sibling in titre.next_siblings:
                if getattr(sibling, "name", None) in {"h2", "h3"}:
                    texte_titre = nettoyer_texte(sibling.get_text())
                    if texte_titre in STOP_HEADERS:
                        break
                texte = ""
                if hasattr(sibling, "get_text"):
                    texte = nettoyer_texte(sibling.get_text("\n", strip=True))
                else:
                    texte = nettoyer_texte(str(sibling))
                if texte:
                    morceaux.append(texte)

            if morceaux:
                return nettoyer_texte("\n".join(morceaux))
        return ""

    def extraire_meta_haut_page(self, soup) -> dict:
        data = {
            "entreprise": "", "lieu": "", "contrat": "", "salaire": "",
            "teletravail": "", "niveau_etudes": "", "secteur": "",
            "experience": "", "duree": "", "date_publication": "",
            "reference": "",
        }
    
        # --- A) og:title : "Offre Emploi {CONTRAT} {TITRE} {LIEU(NN)} - Recrutement par {ENTREPRISE} | Hellowork"
        og_title = ""
        for m in soup.find_all("meta"):
            prop = (m.get("property") or m.get("name") or "").lower()
            if prop == "og:title":
                og_title = m.get("content", "")
                break
    
        if og_title:
            m = re.search(
                rf"Offre Emploi\s+(?:({_CONTRATS_REGEX})\s+)?(.+?)\s+-\s+Recrutement par\s+(.+?)\s*\|\s*Hellowork",
                og_title,
            )
            if m:
                if m.group(1):
                    data["contrat"] = m.group(1)
                data["entreprise"] = m.group(3).strip()
                rest = m.group(2).strip()
                # Lieu : "Ville [arr]" ou "Ville - Ville" + "(NN)" — non-greedy, ancré sur fin
                loc_m = re.search(
                    r"\s+([A-ZÀ-ÿ][\w\-'’]+(?:\s+\d+e)?(?:\s*-\s*[A-ZÀ-ÿ][\w\-'’]+){0,2})\s*\((\d{1,3})\)\s*$",
                    rest,
                )
                if loc_m:
                    # Conversion "Ville (NN)" → "Ville - NN" pour cohérence avec l'ancien format
                    data["lieu"] = f"{loc_m.group(1).strip()} - {loc_m.group(2)}"
    
        # --- B) Texte complet pour les autres champs
        inline_text = soup.get_text(" ", strip=True)
        full_text = soup.get_text("\n", strip=True)
    
        # Fallback contrat si pas trouvé via og:title
        if not data["contrat"]:
            c_m = re.search(rf"\b({_CONTRATS_REGEX})\b", inline_text[:1500])
            if c_m:
                data["contrat"] = c_m.group(1)
    
        # --- C) Salaire (en EXCLUANT le bloc "Cette estimation de salaire" / INSEE)
        estimation_idx = inline_text.find("Cette estimation de salaire")
        salary_search = inline_text[:estimation_idx] if estimation_idx > 0 else inline_text[:5000]
    
        sal_patterns = [
            # Fourchette annuelle/mensuelle/etc. : "30 000 - 42 000 € / an"
            r"\d[\d\s]{2,}(?:[.,]\d{1,2})?\s*(?:-|–|à)\s*\d[\d\s]{2,}(?:[.,]\d{1,2})?\s*€\s*(?:/|par)\s*(?:an|mois|jour|heure|h|j)\b",
            # Fourchette en k€ : "35K - 45K€ / an"
            r"\d+\s*[kK]\s*€?\s*(?:-|–|à)\s*\d+\s*[kK]\s*€\s*(?:/|par)?\s*(?:an|mois|jour|heure|h|j)?",
            # Valeur unique avec décimales : "3 336,75 € / mois"
            r"\d[\d\s]*(?:[.,]\d{1,2})?\s*€\s*(?:/|par)\s*(?:an|mois|jour|heure|h|j)\b",
            # "35K€ / an"
            r"\d+\s*[kK]\s*€\s*(?:/|par)\s*(?:an|mois|jour|heure|h|j)\b",
        ]
        for pat in sal_patterns:
            m = re.search(pat, salary_search, re.IGNORECASE)
            if m:
                data["salaire"] = re.sub(r"\s+", " ", m.group(0)).strip()
                break
    
        # --- D) Télétravail
        tt_m = re.search(
            r"Télétravail\s+(?:total|partiel|complet|occasionnel|fréquent|hybride|à\s+définir)",
            inline_text,
            re.IGNORECASE,
        )
        if tt_m:
            data["teletravail"] = tt_m.group(0).strip()
        elif re.search(r"\bTélétravail\b", inline_text):
            data["teletravail"] = "Télétravail"
    
        # --- E) Expérience (regex avec stop sur point/fin de ligne)
        exp_m = re.search(r"Exp\.\s+([^.\n]{1,35})(?:\.|$)", inline_text)
        if exp_m:
            data["experience"] = exp_m.group(0).strip()[:60]
    
        # --- F) Niveau d'études
        bac_m = re.search(r"Bac\s*(?:\+\s*\d+)?(?:\s*[/à]\s*Bac\s*\+\s*\d+)?", inline_text)
        if bac_m:
            data["niveau_etudes"] = bac_m.group(0).strip()
    
        # --- G) Date publication : "Publiée le DD/MM/YYYY" puis fallback "il y a X jours/heures"
        date_match = re.search(r"Publiée le (\d{2}/\d{2}/\d{4})", full_text)
        if date_match:
            data["date_publication"] = date_match.group(1)
        else:
            rel = re.search(
                r"il y a\s+(\d+)\s+(heure|heures|jour|jours|mois|an|ans|semaine|semaines)",
                full_text,
                re.IGNORECASE,
            )
            if rel:
                n = int(rel.group(1))
                unit = rel.group(2).lower()
                if "heure" in unit:
                    dt = datetime.now() - timedelta(hours=n)
                elif "jour" in unit:
                    dt = datetime.now() - timedelta(days=n)
                elif "semaine" in unit:
                    dt = datetime.now() - timedelta(weeks=n)
                elif "mois" in unit:
                    dt = datetime.now() - timedelta(days=n * 30)
                else:
                    dt = datetime.now() - timedelta(days=n * 365)
                data["date_publication"] = dt.strftime("%d/%m/%Y")
            elif re.search(r"plus de 1 mois|il y a plus d['’]un mois", full_text, re.IGNORECASE):
                dt = datetime.now() - timedelta(days=35)
                data["date_publication"] = dt.strftime("%d/%m/%Y")
    
        # --- H) Référence (autorise espaces et segments multiples, stop sur mot-clé)
        ref_match = re.search(
            r"Réf\s*:\s*([\w/\-]+(?:\s+[\w/\-]+){0,3})",
            full_text,
        )
        if ref_match:
            ref = ref_match.group(1).strip().rstrip("/")
            ref = re.split(
                r"\s+(?:Postuler|Cette|Voir|En tant|Notre|Soyez|Créez|Pour|Lire)\b",
                ref, 1,
            )[0].strip()
            data["reference"] = ref
    
        # --- I) Durée (CDD / intérim) — éviter "il y a X mois"
        duree_m = re.search(r"\b(\d{1,2})\s+(mois|ans?)\b(?!\s+(?:plus|tard))", inline_text)
        if duree_m:
            contexte_avant = inline_text[max(0, duree_m.start() - 25):duree_m.start()]
            if not re.search(r"il y a|publiée\s+il", contexte_avant, re.IGNORECASE):
                data["duree"] = duree_m.group(0)
    
        return data
    

    def parse_offre(self, url: str, domaine: dict) -> dict | None:
        soup = self.fetch_soup(url)
        if soup is None:
            return None
    
        h1 = soup.find("h1")
        if not h1:
            return None
    
        meta = self.extraire_meta_haut_page(soup)
    
        # Nettoyage du titre depuis H1 : "Data Analyst H/F Coface Super recruteur"
        # → on enlève "Super recruteur" puis "{entreprise}" en suffixe
        titre = nettoyer_texte(h1.get_text())  # noqa : module principal
        titre = re.sub(r"\s+Super recruteur\s*$", "", titre).strip()
        if meta.get("entreprise"):
            suffix_re = re.compile(r"\s+" + re.escape(meta["entreprise"]) + r"\s*$")
            titre = suffix_re.sub("", titre).strip()
    
        missions = self.extraire_section(soup, SECTION_HEADERS["missions"])
        profil = self.extraire_section(soup, SECTION_HEADERS["profil"])
        entreprise_desc = self.extraire_section(soup, SECTION_HEADERS["entreprise"])
    
        texte_analyse = " ".join(
            part for part in [titre, missions, profil, entreprise_desc, meta.get("secteur", "")]
            if part
        )
        outils = detecter_outils(texte_analyse)
    
        sal = extraire_salaire_annuel(meta["salaire"])
    
        return {
            "id": hashlib.md5(url.encode()).hexdigest(),
            "source": "HelloWork",
            "domaine_id": domaine["id"],
            "domaine_label": domaine["label"],
            "titre": titre,
            "entreprise": meta["entreprise"],
            "lieu": meta["lieu"],
            "contrat": meta["contrat"],
            "salaire": meta["salaire"],
            # NOUVEAU : 4 colonnes salaire annualisé
            "salaire_periode": sal["period"],
            "salaire_min_annualise": sal["min"],
            "salaire_max_annualise": sal["max"],
            "salaire_median_annualise": sal["median"],
            "teletravail": meta["teletravail"],
            "niveau_etudes": meta["niveau_etudes"],
            "experience": meta["experience"],
            "duree": meta["duree"],
            "secteur": meta["secteur"],
            "date_publication": meta["date_publication"],
            "reference": meta["reference"],
            "lien": url,
            "missions": missions,
            "profil": profil,
            "description_entreprise": entreprise_desc,
            "outils": outils,
            "query_hints": domaine["queries"],
            "scraped_at": datetime.now().isoformat(timespec="seconds"),
        }

        def scraper_domaine(self, domaine: dict) -> list[dict]:
            print(f"\n{'=' * 60}\n  {domaine['emoji']} {domaine['label']}\n{'=' * 60}")
            offres = []
            vus_offres = set()
            seed_urls = list(domaine.get("seed_urls", []))
            urls_vues_listing = set()
            print(f"  🌱 {len(seed_urls)} URL(s) seed à explorer (profondeur max {self.pages_par_domaine}/seed)")

            # On traite chaque seed indépendamment avec sa propre profondeur de pagination.
            # Comme ça, ajouter des seeds élargit vraiment la couverture au lieu de la diluer.
            for seed_url in seed_urls:
                if len(offres) >= self.max_offres:
                    break

                print(f"\n  🌱 Seed : {seed_url}")
                urls_a_visiter = [seed_url]
                pages_visitees_ce_seed = 0

                while urls_a_visiter and pages_visitees_ce_seed < self.pages_par_domaine and len(offres) < self.max_offres:
                    listing_url = urls_a_visiter.pop(0)
                    if listing_url in urls_vues_listing:
                        continue
                    urls_vues_listing.add(listing_url)
                    pages_visitees_ce_seed += 1
                    print(f"  📄 Listing [{pages_visitees_ce_seed}/{self.pages_par_domaine}] : {listing_url}")

                    soup = self.fetch_soup(listing_url)
                    if soup is None:
                        continue

                    liens_offres = self.extraire_liens_offres(soup)
                    nouveaux = [l for l in liens_offres if l not in vus_offres]
                    print(f"  🔗 {len(liens_offres)} liens d'offres ({len(nouveaux)} nouveaux après dédup)")

                    for lien in liens_offres:
                        if lien in vus_offres or len(offres) >= self.max_offres:
                            continue
                        self._attendre()
                        offre = self.parse_offre(lien, domaine)
                        if not offre:
                            continue
                        vus_offres.add(lien)
                        offres.append(offre)
                        print(
                            f"    ✓ {offre['titre'][:60]}"
                            f"{'...' if len(offre['titre']) > 60 else ''}"
                        )

                    # Ajout des pages de pagination de ce listing à la file (limité à ce seed)
                    for lien_page in self.extraire_liens_pagination(soup, listing_url):
                        if lien_page not in urls_vues_listing and lien_page not in urls_a_visiter:
                            urls_a_visiter.append(lien_page)

                    self._attendre()

            print(f"\n  ✅ {len(offres)} offres uniques récupérées sur {len(urls_vues_listing)} pages de listing visitées")
            return offres


def analyser(offres: list[dict], domaines_config: list[dict]) -> dict:
    outils_par_domaine = defaultdict(Counter)
    salaires_connus = Counter()
    teletravail = Counter()
    contrats = Counter()
    experience = Counter()
    seniorites = Counter()
    salaire_values = defaultdict(list)
    dates_valides = []
    entreprises = Counter()
    niveaux_etudes = Counter()
    lieux_global = Counter()

    for offre in offres:
        did = offre.get("domaine_id", "inconnu")
        for outil in offre.get("outils", []):
            outils_par_domaine[did][outil] += 1
        if offre.get("salaire"):
            salaires_connus[did] += 1
        if offre.get("teletravail"):
            teletravail[did] += 1
        if offre.get("contrat"):
            contrats[offre["contrat"]] += 1
        if offre.get("experience"):
            experience[offre["experience"]] += 1
        seniorite = detecter_seniorite(offre)
        seniorites[seniorite] += 1
        salaire_info = extraire_salaire_annuel(offre.get("salaire", ""))
        if salaire_info["median"] is not None:
            salaire_values[did].append(salaire_info["median"])
        dt = parse_date_fr(offre.get("date_publication", ""))
        if dt:
            dates_valides.append(dt)
        if offre.get("entreprise"):
            entreprises[offre["entreprise"]] += 1
        if offre.get("niveau_etudes"):
            niveaux_etudes[offre["niveau_etudes"]] += 1
        if offre.get("lieu"):
            lieux_global[offre["lieu"]] += 1

    stats_domaines = {}
    for domaine in domaines_config:
        did = domaine["id"]
        offres_d = [o for o in offres if o.get("domaine_id") == did]
        if not offres_d:
            continue
        nb = len(offres_d)
        lieux = Counter(o.get("lieu", "") for o in offres_d if o.get("lieu"))
        contrats_d = Counter(o.get("contrat", "") for o in offres_d if o.get("contrat"))
        seniorites_d = Counter(detecter_seniorite(o) for o in offres_d)
        stats_domaines[did] = {
            "label": domaine["label"],
            "emoji": domaine["emoji"],
            "nb_offres": nb,
            "offres_avec_salaire": salaires_connus[did],
            "offres_avec_teletravail": teletravail[did],
            "pct_teletravail": percent(teletravail[did], nb),
            "salaire_median_annuel": median(salaire_values[did]),
            "top_outils": [
                {"outil": k, "count": v, "pct": round(v / nb * 100, 1)}
                for k, v in outils_par_domaine[did].most_common(15)
            ],
            "contrats": contrats_d.most_common(),
            "seniorites": seniorites_d.most_common(),
            "top_lieux": lieux.most_common(10),
            "exemples": [
                {
                    "titre": o.get("titre", ""),
                    "entreprise": o.get("entreprise", ""),
                    "lieu": o.get("lieu", ""),
                    "contrat": o.get("contrat", ""),
                    "salaire": o.get("salaire", ""),
                    "teletravail": o.get("teletravail", ""),
                    "date_publication": o.get("date_publication", ""),
                    "lien": o.get("lien", ""),
                }
                for o in offres_d[:5]
            ],
        }

    outils_global = Counter()
    for did_counter in outils_par_domaine.values():
        outils_global.update(did_counter)

    domaines_tries = sorted(
        stats_domaines.items(),
        key=lambda item: item[1]["nb_offres"],
        reverse=True,
    )

    timeline = Counter(dt.strftime("%Y-%m-%d") for dt in dates_valides)
    timeline_rows = [{"date": d, "count": timeline[d]} for d in sorted(timeline)]
    salaires_globaux = [v for vals in salaire_values.values() for v in vals]

    return {
        "meta": {
            "date_maj": datetime.now().strftime("%d/%m/%Y à %H:%M"),
            "source": "HelloWork",
            "nb_total": len(offres),
            "nb_domaines_actifs": len(stats_domaines),
            "premiere_date": min(dates_valides).strftime("%d/%m/%Y") if dates_valides else "",
            "derniere_date": max(dates_valides).strftime("%d/%m/%Y") if dates_valides else "",
        },
        "stats_domaines": stats_domaines,
        "domaines_ranking": [
            {
                "id": did,
                "label": stats["label"],
                "emoji": stats["emoji"],
                "nb_offres": stats["nb_offres"],
                "pct_teletravail": stats["pct_teletravail"],
                "salaire_median_annuel": stats["salaire_median_annuel"],
            }
            for did, stats in domaines_tries
        ],
        "top_global": [
            {"outil": k, "count": v, "pct": round(v / max(len(offres), 1) * 100, 1)}
            for k, v in outils_global.most_common(30)
        ],
        "contrats": contrats.most_common(),
        "experience": experience.most_common(),
        "seniorites": seniorites.most_common(),
        "entreprises": entreprises.most_common(20),
        "niveaux_etudes": niveaux_etudes.most_common(15),
        "top_lieux_global": lieux_global.most_common(20),
        "timeline": timeline_rows,
        "salaire_global_median_annuel": median(salaires_globaux),
        "taux_salaire_renseigne": percent(sum(salaires_connus.values()), len(offres)),
        "taux_teletravail_renseigne": percent(sum(teletravail.values()), len(offres)),
    }


def generer_dashboard_html(summary: dict, offres: list[dict], output_path: Path) -> None:
    domaines_cards = []
    heatmap_rows = []
    exemples_rows = []
    for domaine in DOMAINES_CONFIG:
        did = domaine["id"]
        stats = summary["stats_domaines"].get(did)
        if not stats:
            continue
        top3 = ", ".join(x["outil"] for x in stats["top_outils"][:3]) or "n/a"
        domaines_cards.append(
            f"""
            <article class="domain-card" data-domain="{html_escape(stats['label'])}">
              <div class="domain-head">
                <h3>{domaine['emoji']} {html_escape(stats['label'])}</h3>
                <span>{stats['nb_offres']} offres</span>
              </div>
              <div class="domain-metrics">
                <div><strong>{stats['pct_teletravail']}%</strong><span>avec télétravail</span></div>
                <div><strong>{fmt_k(stats['salaire_median_annuel'])}</strong><span>salaire médian annualisé</span></div>
                <div><strong>{stats['offres_avec_salaire']}</strong><span>offres avec salaire</span></div>
              </div>
              <p class="muted">Top outils: {html_escape(top3)}</p>
            </article>
            """
        )
        for outil in summary["top_global"][:15]:
            count = next((x["count"] for x in stats["top_outils"] if x["outil"] == outil["outil"]), 0)
            pct = round(count / stats["nb_offres"] * 100, 1) if stats["nb_offres"] else 0
            intensity = min(0.95, 0.12 + pct / 100)
            heatmap_rows.append(
                f"""
                <tr data-domain="{html_escape(stats['label'])}">
                  <td>{domaine['emoji']} {html_escape(stats['label'])}</td>
                  <td>{html_escape(outil['outil'])}</td>
                  <td>
                    <div class="heat-cell">
                      <div class="heat-fill" style="width:{pct}%; opacity:{intensity}"></div>
                      <span>{pct}%</span>
                    </div>
                  </td>
                </tr>
                """
            )

        for exemple in stats["exemples"]:
            exemples_rows.append(
                f"""
                <tr data-domain="{html_escape(stats['label'])}">
                  <td>{domaine['emoji']} {html_escape(stats['label'])}</td>
                  <td><a href="{html_escape(exemple['lien'])}" target="_blank" rel="noopener">{html_escape(exemple['titre'])}</a></td>
                  <td>{html_escape(exemple['entreprise'])}</td>
                  <td>{html_escape(exemple['lieu'])}</td>
                  <td>{html_escape(exemple['contrat'])}</td>
                  <td>{html_escape(exemple['salaire'])}</td>
                  <td>{html_escape(exemple['date_publication'])}</td>
                </tr>
                """
            )

    contrats_rows = "".join(
        f"<tr><td>{html_escape(label)}</td><td>{count}</td><td>{percent(count, summary['meta']['nb_total'])}%</td></tr>"
        for label, count in summary["contrats"][:12]
    )
    exp_rows = "".join(
        f"<tr><td>{html_escape(label)}</td><td>{count}</td></tr>"
        for label, count in summary["experience"][:12]
    )
    seniorite_rows = "".join(
        f"<tr><td>{html_escape(label)}</td><td>{count}</td><td>{percent(count, summary['meta']['nb_total'])}%</td></tr>"
        for label, count in summary["seniorites"]
    )
    entreprise_rows = "".join(
        f"<tr><td>{html_escape(label)}</td><td>{count}</td></tr>"
        for label, count in summary["entreprises"][:15]
    )
    lieu_rows = "".join(
        f"<tr><td>{html_escape(label)}</td><td>{count}</td></tr>"
        for label, count in summary["top_lieux_global"][:15]
    )
    niveau_rows = "".join(
        f"<tr><td>{html_escape(label)}</td><td>{count}</td></tr>"
        for label, count in summary["niveaux_etudes"][:12]
    )

    dashboard_data = {
        "timeline": summary["timeline"],
        "domaines": summary["domaines_ranking"],
        "top_global": summary["top_global"],
        "offres": [
            {
                "domaine": o.get("domaine_label", ""),
                "titre": o.get("titre", ""),
                "entreprise": o.get("entreprise", ""),
                "lieu": o.get("lieu", ""),
                "contrat": o.get("contrat", ""),
                "salaire": o.get("salaire", ""),
                "teletravail": o.get("teletravail", ""),
                "experience": o.get("experience", ""),
                "date_publication": o.get("date_publication", ""),
                "outils": ", ".join(o.get("outils", [])),
                "lien": o.get("lien", ""),
                "salaire_num": extraire_salaire_annuel(o.get("salaire", "")).get("median"),
                "seniorite": detecter_seniorite(o),
            }
            for o in offres[:500]
        ],
    }

    html = f"""<!DOCTYPE html>
<html lang="fr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>HelloWork Jobs Dashboard</title>
  <style>
    :root {{
      --bg:#0f172a;
      --bg2:#111827;
      --bg3:#1f2937;
      --text:#e5eefb;
      --muted:#94a3b8;
      --line:#334155;
      --accent:#22c55e;
      --accent2:#38bdf8;
      --accent3:#f59e0b;
      --danger:#fb7185;
    }}
    * {{ box-sizing:border-box; }}
    body {{
      margin:0;
      font-family: ui-sans-serif, -apple-system, BlinkMacSystemFont, "Segoe UI", sans-serif;
      background: radial-gradient(circle at top left, #15314c, var(--bg) 35%), linear-gradient(180deg, var(--bg), #020617);
      color:var(--text);
    }}
    .wrap {{ max-width: 1500px; margin: 0 auto; padding: 28px; }}
    .hero {{
      display:grid;
      grid-template-columns: 2fr 1fr;
      gap:20px;
      margin-bottom:22px;
    }}
    .panel {{
      background: rgba(17,24,39,0.86);
      border:1px solid rgba(148,163,184,0.18);
      border-radius: 20px;
      padding: 20px;
      backdrop-filter: blur(14px);
      box-shadow: 0 20px 60px rgba(0,0,0,0.24);
    }}
    h1,h2,h3 {{ margin:0; }}
    h1 {{ font-size: 2.2rem; margin-bottom: 10px; }}
    .subtitle {{ color: var(--muted); max-width: 70ch; line-height: 1.5; }}
    .meta {{ display:flex; gap:10px; flex-wrap:wrap; margin-top: 16px; }}
    .chip {{
      display:inline-flex; align-items:center; gap:8px;
      border:1px solid rgba(148,163,184,0.18);
      background: rgba(15,23,42,0.55);
      border-radius:999px; padding:8px 12px; color:var(--muted); font-size:0.9rem;
    }}
    .kpis {{
      display:grid;
      grid-template-columns: repeat(4, 1fr);
      gap:16px; margin: 18px 0 26px;
    }}
    .kpi {{ background: var(--bg2); border:1px solid var(--line); border-radius: 18px; padding: 18px; }}
    .kpi .label {{ color: var(--muted); font-size: 0.85rem; margin-bottom: 8px; }}
    .kpi .value {{ font-size: 1.9rem; font-weight: 700; }}
    .kpi .sub {{ color: var(--muted); margin-top: 6px; font-size: 0.9rem; }}
    .grid-2 {{ display:grid; grid-template-columns: 1.1fr 0.9fr; gap:20px; margin-bottom:20px; }}
    .grid-3 {{ display:grid; grid-template-columns: repeat(3, 1fr); gap:20px; margin-bottom:20px; }}
    .domain-grid {{ display:grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap:16px; margin-top:16px; }}
    .domain-card {{ background: linear-gradient(180deg, rgba(30,41,59,0.9), rgba(15,23,42,0.9)); border:1px solid var(--line); border-radius:18px; padding:18px; }}
    .domain-head {{ display:flex; align-items:center; justify-content:space-between; gap:12px; margin-bottom:14px; }}
    .domain-head span {{ color:var(--accent2); font-weight:600; }}
    .domain-metrics {{ display:grid; grid-template-columns: repeat(3,1fr); gap:10px; }}
    .domain-metrics div {{ background: rgba(2,6,23,0.55); border-radius:14px; padding:12px; }}
    .domain-metrics strong {{ display:block; font-size:1.1rem; margin-bottom:4px; }}
    .domain-metrics span, .muted {{ color: var(--muted); font-size:0.88rem; }}
    table {{ width:100%; border-collapse:collapse; }}
    th, td {{ padding:10px 12px; border-bottom:1px solid rgba(148,163,184,0.12); text-align:left; vertical-align:top; }}
    th {{ color:#cbd5e1; font-size:0.82rem; text-transform:uppercase; letter-spacing:0.05em; }}
    td {{ font-size:0.95rem; }}
    a {{ color:#7dd3fc; text-decoration:none; }}
    a:hover {{ text-decoration:underline; }}
    .section-title {{ display:flex; align-items:center; justify-content:space-between; gap:10px; margin-bottom:16px; }}
    .legend {{ color:var(--muted); font-size:0.9rem; }}
    .chart {{ height:280px; display:flex; align-items:flex-end; gap:8px; padding-top:18px; }}
    .bar-wrap {{ flex:1; min-width:0; display:flex; flex-direction:column; justify-content:flex-end; gap:8px; }}
    .bar {{
      width:100%; border-radius:12px 12px 4px 4px; position:relative;
      background: linear-gradient(180deg, var(--accent2), #0ea5e9);
      min-height:4px;
    }}
    .bar.domain {{ background: linear-gradient(180deg, var(--accent), #16a34a); }}
    .bar-label, .bar-value {{
      font-size:0.78rem; color:var(--muted); text-align:center; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;
    }}
    .bar-value {{ color:#dbeafe; font-weight:600; }}
    .heat-cell {{
      position:relative; background:#0b1220; border-radius:999px; height:28px;
      overflow:hidden; border:1px solid rgba(148,163,184,0.15);
    }}
    .heat-fill {{
      position:absolute; inset:0 auto 0 0; background:linear-gradient(90deg, var(--accent3), var(--danger));
    }}
    .heat-cell span {{
      position:relative; z-index:1; display:flex; align-items:center; justify-content:center;
      height:100%; font-size:0.85rem;
    }}
    .toolbar {{ display:flex; gap:10px; flex-wrap:wrap; margin-bottom:14px; }}
    .toolbar input, .toolbar select {{
      background:#0b1220; color:var(--text); border:1px solid var(--line); border-radius:12px;
      padding:10px 12px; min-width:180px;
    }}
    .toolbar button {{
      background:linear-gradient(180deg, #1d4ed8, #1e40af);
      color:white; border:none; border-radius:12px; padding:10px 14px; cursor:pointer;
      font-weight:600;
    }}
    .toolbar button.secondary {{
      background:#1f2937;
      border:1px solid var(--line);
      color:var(--text);
    }}
    .scroll {{ max-height:460px; overflow:auto; }}
    .footer {{ color:var(--muted); font-size:0.88rem; margin-top:18px; }}
    .sort-hint {{ cursor:pointer; user-select:none; }}
    .stats-line {{ color:var(--muted); font-size:0.9rem; margin-bottom:10px; }}
    @media (max-width: 1100px) {{
      .hero, .grid-2, .grid-3 {{ grid-template-columns:1fr; }}
      .kpis {{ grid-template-columns: repeat(2,1fr); }}
    }}
    @media (max-width: 700px) {{
      .wrap {{ padding:16px; }}
      .kpis {{ grid-template-columns:1fr; }}
      .domain-metrics {{ grid-template-columns:1fr; }}
    }}
  </style>
</head>
<body>
  <div class="wrap">
    <section class="hero">
      <div class="panel">
        <h1>Dashboard HelloWork Data & BI</h1>
        <p class="subtitle">Vue consolidée des offres HelloWork pour comparer les métiers Data/BI, les compétences attendues, la structure du marché, la présence du télétravail et les signaux de rémunération.</p>
        <div class="meta">
          <span class="chip">Source: {html_escape(summary['meta']['source'])}</span>
          <span class="chip">Mise à jour: {html_escape(summary['meta']['date_maj'])}</span>
          <span class="chip">Période observée: {html_escape(summary['meta']['premiere_date'] or 'n/a')} → {html_escape(summary['meta']['derniere_date'] or 'n/a')}</span>
        </div>
      </div>
      <div class="panel">
        <div class="section-title">
          <h2>Lecture rapide</h2>
        </div>
        <p class="legend">Ce dashboard est autonome: tu peux l’ouvrir localement, le partager, et le régénérer après un nouveau scraping ou depuis le cache.</p>
      </div>
    </section>

    <section class="kpis">
      <div class="kpi"><div class="label">Offres totales</div><div class="value">{summary['meta']['nb_total']}</div><div class="sub">{summary['meta']['nb_domaines_actifs']} domaines actifs</div></div>
      <div class="kpi"><div class="label">Salaire renseigné</div><div class="value">{summary['taux_salaire_renseigne']}%</div><div class="sub">médiane annualisée: {fmt_k(summary['salaire_global_median_annuel'])}</div></div>
      <div class="kpi"><div class="label">Télétravail renseigné</div><div class="value">{summary['taux_teletravail_renseigne']}%</div><div class="sub">part des offres avec mention télétravail</div></div>
      <div class="kpi"><div class="label">Top outil</div><div class="value">{html_escape(summary['top_global'][0]['outil'] if summary['top_global'] else 'n/a')}</div><div class="sub">{summary['top_global'][0]['pct'] if summary['top_global'] else 0}% des offres</div></div>
    </section>

    <section class="panel">
      <div class="section-title">
        <h2>Domaines</h2>
        <span class="legend">Volume, télétravail, salaire et signaux principaux</span>
      </div>
      <div class="toolbar">
        <select id="globalDomainFilter">
          <option value="">Tous les domaines</option>
        </select>
      </div>
      <div class="domain-grid">
        {''.join(domaines_cards)}
      </div>
    </section>

    <section class="grid-2">
      <div class="panel">
        <div class="section-title"><h2>Top outils</h2><span class="legend">compétences les plus souvent citées</span></div>
        <div class="toolbar">
          <select id="toolsSortFilter">
            <option value="count_desc">Tri outils: occurrences décroissantes</option>
            <option value="count_asc">Occurrences croissantes</option>
            <option value="name_asc">Nom A → Z</option>
            <option value="name_desc">Nom Z → A</option>
            <option value="pct_desc">Part décroissante</option>
            <option value="pct_asc">Part croissante</option>
          </select>
        </div>
        <div class="scroll">
          <table>
            <thead><tr><th>#</th><th>Outil</th><th>Offres</th><th>Part</th></tr></thead>
            <tbody id="toolsBody"></tbody>
          </table>
        </div>
      </div>
      <div class="panel">
        <div class="section-title"><h2>Volumes par domaine</h2><span class="legend">comparaison des segments</span></div>
        <div id="domainChart" class="chart"></div>
      </div>
    </section>

    <section class="grid-3">
      <div class="panel">
        <div class="section-title"><h2>Contrats</h2><span class="legend">répartition globale</span></div>
        <table><thead><tr><th>Contrat</th><th>Offres</th><th>Part</th></tr></thead><tbody>{contrats_rows}</tbody></table>
      </div>
      <div class="panel">
        <div class="section-title"><h2>Séniorité</h2><span class="legend">détectée depuis les libellés</span></div>
        <table><thead><tr><th>Niveau</th><th>Offres</th><th>Part</th></tr></thead><tbody>{seniorite_rows}</tbody></table>
      </div>
      <div class="panel">
        <div class="section-title"><h2>Études</h2><span class="legend">niveaux les plus cités</span></div>
        <table><thead><tr><th>Niveau</th><th>Offres</th></tr></thead><tbody>{niveau_rows}</tbody></table>
      </div>
    </section>

    <section class="grid-2">
      <div class="panel">
        <div class="section-title"><h2>Publications dans le temps</h2><span class="legend">tendance visible selon les dates présentes</span></div>
        <div id="timelineChart" class="chart"></div>
      </div>
      <div class="panel">
        <div class="section-title"><h2>Expérience</h2><span class="legend">mentions d’expérience extraites</span></div>
        <div class="scroll">
          <table><thead><tr><th>Expérience</th><th>Offres</th></tr></thead><tbody>{exp_rows}</tbody></table>
        </div>
      </div>
    </section>

    <section class="grid-2">
      <div class="panel">
        <div class="section-title"><h2>Heatmap outils × domaines</h2><span class="legend">présence relative des outils majeurs par domaine</span></div>
        <div class="scroll">
          <table><thead><tr><th>Domaine</th><th>Outil</th><th>Couverture</th></tr></thead><tbody>{''.join(heatmap_rows)}</tbody></table>
        </div>
      </div>
      <div class="panel">
        <div class="section-title"><h2>Employeurs & lieux</h2><span class="legend">concentration des offres</span></div>
        <div class="grid-2">
          <div>
            <h3 style="margin-bottom:10px">Entreprises</h3>
            <div class="scroll"><table><thead><tr><th>Entreprise</th><th>Offres</th></tr></thead><tbody>{entreprise_rows}</tbody></table></div>
          </div>
          <div>
            <h3 style="margin-bottom:10px">Localisations</h3>
            <div class="scroll"><table><thead><tr><th>Lieu</th><th>Offres</th></tr></thead><tbody>{lieu_rows}</tbody></table></div>
          </div>
        </div>
      </div>
    </section>

    <section class="panel">
      <div class="section-title">
        <h2>Explorateur d’offres</h2>
        <span class="legend">filtres combinés + tri dynamique</span>
      </div>
      <div class="toolbar">
        <input id="searchInput" type="text" placeholder="Rechercher un titre, entreprise, outil...">
        <select id="domainFilter">
          <option value="">Tous les domaines</option>
        </select>
        <select id="contractFilter">
          <option value="">Tous les contrats</option>
        </select>
        <select id="remoteFilter">
          <option value="">Télétravail: tous</option>
          <option value="avec">Avec télétravail</option>
          <option value="sans">Sans télétravail mentionné</option>
        </select>
        <select id="seniorityFilter">
          <option value="">Séniorité: toutes</option>
          <option value="junior">Junior</option>
          <option value="intermediaire">Intermédiaire</option>
          <option value="senior">Senior</option>
        </select>
        <select id="sortFilter">
          <option value="date_desc">Tri: date décroissante</option>
          <option value="date_asc">Date croissante</option>
          <option value="salary_desc">Salaire décroissant</option>
          <option value="salary_asc">Salaire croissant</option>
          <option value="title_asc">Titre A → Z</option>
          <option value="company_asc">Entreprise A → Z</option>
          <option value="domain_asc">Domaine A → Z</option>
        </select>
        <button id="resetFilters" class="secondary" type="button">Réinitialiser</button>
      </div>
      <div id="offersStats" class="stats-line"></div>
      <div class="scroll">
        <table>
          <thead>
            <tr>
              <th class="sort-hint" data-sort="domain_asc">Domaine</th>
              <th class="sort-hint" data-sort="title_asc">Titre</th>
              <th class="sort-hint" data-sort="company_asc">Entreprise</th>
              <th>Lieu</th>
              <th>Contrat</th>
              <th class="sort-hint" data-sort="salary_desc">Salaire</th>
              <th>Télétravail</th>
              <th>Séniorité</th>
              <th>Expérience</th>
              <th>Outils</th>
              <th class="sort-hint" data-sort="date_desc">Date</th>
            </tr>
          </thead>
          <tbody id="offersBody"></tbody>
        </table>
      </div>
    </section>

    <section class="panel">
      <div class="section-title"><h2>Exemples d’offres</h2><span class="legend">échantillon par domaine</span></div>
      <div class="scroll">
        <table><thead><tr><th>Domaine</th><th>Titre</th><th>Entreprise</th><th>Lieu</th><th>Contrat</th><th>Salaire</th><th>Date</th></tr></thead><tbody>{''.join(exemples_rows)}</tbody></table>
      </div>
      <div class="footer">Fichiers sources associés: JSON, CSV, synthèse JSON et export Excel si disponible.</div>
    </section>
  </div>

  <script>
    const DATA = {json.dumps(dashboard_data, ensure_ascii=False)};

    function renderBars(targetId, rows, valueKey, labelKey, className) {{
      const target = document.getElementById(targetId);
      if (!target || !rows.length) return;
      const max = Math.max(...rows.map(r => Number(r[valueKey] || 0)), 1);
      target.innerHTML = rows.map(row => {{
        const value = Number(row[valueKey] || 0);
        const h = Math.max(6, Math.round((value / max) * 210));
        const label = String(row[labelKey] || "");
        const valueLabel = valueKey.includes("salaire") ? `${{(value/1000).toFixed(1)}}k€` : value;
        return `
          <div class="bar-wrap">
            <div class="bar-value">${{valueLabel}}</div>
            <div class="bar ${{className}}" style="height:${{h}}px"></div>
            <div class="bar-label" title="${{label}}">${{label}}</div>
          </div>
        `;
      }}).join("");
    }}

    function fillFilters() {{
      const domainFilter = document.getElementById("domainFilter");
      const contractFilter = document.getElementById("contractFilter");
      const globalDomainFilter = document.getElementById("globalDomainFilter");
      const domains = [...new Set(DATA.offres.map(o => o.domaine).filter(Boolean))].sort();
      const contracts = [...new Set(DATA.offres.map(o => o.contrat).filter(Boolean))].sort();
      domainFilter.innerHTML += domains.map(v => `<option value="${{v}}">${{v}}</option>`).join("");
      globalDomainFilter.innerHTML += domains.map(v => `<option value="${{v}}">${{v}}</option>`).join("");
      contractFilter.innerHTML += contracts.map(v => `<option value="${{v}}">${{v}}</option>`).join("");
    }}

    function filterGlobalSections() {{
      const selectedDomain = document.getElementById("globalDomainFilter").value;
      document.querySelectorAll(".domain-card").forEach(el => {{
        el.style.display = !selectedDomain || el.dataset.domain === selectedDomain ? "" : "none";
      }});
      document.querySelectorAll("tr[data-domain]").forEach(el => {{
        el.style.display = !selectedDomain || el.dataset.domain === selectedDomain ? "" : "none";
      }});
      renderToolsTable();
    }}

    function aggregateTools(domain) {{
      const filteredOffers = DATA.offres.filter(o => !domain || o.domaine === domain);
      const counts = new Map();
      filteredOffers.forEach(o => {{
        String(o.outils || "")
          .split(",")
          .map(x => x.trim())
          .filter(Boolean)
          .forEach(outil => counts.set(outil, (counts.get(outil) || 0) + 1));
      }});
      return Array.from(counts.entries()).map(([outil, count]) => {{
        const pct = filteredOffers.length ? Math.round((count / filteredOffers.length) * 1000) / 10 : 0;
        return {{ outil, count, pct }};
      }});
    }}

    function sortTools(rows, sortKey) {{
      const cloned = [...rows];
      switch (sortKey) {{
        case "count_asc":
          return cloned.sort((a, b) => a.count - b.count || a.outil.localeCompare(b.outil, "fr"));
        case "name_asc":
          return cloned.sort((a, b) => a.outil.localeCompare(b.outil, "fr"));
        case "name_desc":
          return cloned.sort((a, b) => b.outil.localeCompare(a.outil, "fr"));
        case "pct_asc":
          return cloned.sort((a, b) => a.pct - b.pct || a.outil.localeCompare(b.outil, "fr"));
        case "pct_desc":
          return cloned.sort((a, b) => b.pct - a.pct || a.outil.localeCompare(b.outil, "fr"));
        case "count_desc":
        default:
          return cloned.sort((a, b) => b.count - a.count || a.outil.localeCompare(b.outil, "fr"));
      }}
    }}

    function renderToolsTable() {{
      const selectedDomain = document.getElementById("globalDomainFilter").value;
      const sortKey = document.getElementById("toolsSortFilter").value;
      const baseRows = selectedDomain ? aggregateTools(selectedDomain) : [...DATA.top_global];
      const rows = sortTools(baseRows, sortKey).slice(0, 20);
      const body = document.getElementById("toolsBody");
      body.innerHTML = rows.map((item, i) => `
        <tr>
          <td>${{i + 1}}</td>
          <td>${{item.outil}}</td>
          <td>${{item.count}}</td>
          <td>${{item.pct}}%</td>
        </tr>
      `).join("");
    }}

    function parseDateFR(value) {{
      if (!value || !value.includes("/")) return 0;
      const [dd, mm, yyyy] = value.split("/");
      return new Date(`${{yyyy}}-${{mm}}-${{dd}}T00:00:00`).getTime() || 0;
    }}

    function compareOffers(a, b, sortKey) {{
      switch (sortKey) {{
        case "date_asc":
          return parseDateFR(a.date_publication) - parseDateFR(b.date_publication);
        case "date_desc":
          return parseDateFR(b.date_publication) - parseDateFR(a.date_publication);
        case "salary_asc":
          return (a.salaire_num ?? Number.POSITIVE_INFINITY) - (b.salaire_num ?? Number.POSITIVE_INFINITY);
        case "salary_desc":
          return (b.salaire_num ?? -1) - (a.salaire_num ?? -1);
        case "title_asc":
          return (a.titre || "").localeCompare(b.titre || "", "fr");
        case "company_asc":
          return (a.entreprise || "").localeCompare(b.entreprise || "", "fr");
        case "domain_asc":
          return (a.domaine || "").localeCompare(b.domaine || "", "fr");
        default:
          return 0;
      }}
    }}

    function renderOffers() {{
      const query = document.getElementById("searchInput").value.toLowerCase();
      const domain = document.getElementById("domainFilter").value;
      const contract = document.getElementById("contractFilter").value;
      const remote = document.getElementById("remoteFilter").value;
      const seniority = document.getElementById("seniorityFilter").value;
      const sortKey = document.getElementById("sortFilter").value;
      const rows = DATA.offres.filter(o => {{
        const haystack = Object.values(o).join(" ").toLowerCase();
        return (!query || haystack.includes(query))
          && (!domain || o.domaine === domain)
          && (!contract || o.contrat === contract)
          && (!seniority || o.seniorite === seniority)
          && (!remote || (remote === "avec" ? Boolean(o.teletravail) : !o.teletravail));
      }}).sort((a, b) => compareOffers(a, b, sortKey));
      const body = document.getElementById("offersBody");
      document.getElementById("offersStats").textContent = `${{rows.length}} offre(s) affichée(s) sur ${{DATA.offres.length}}`;
      body.innerHTML = rows.map(o => `
        <tr>
          <td>${{o.domaine}}</td>
          <td><a href="${{o.lien}}" target="_blank" rel="noopener">${{o.titre}}</a></td>
          <td>${{o.entreprise || ""}}</td>
          <td>${{o.lieu || ""}}</td>
          <td>${{o.contrat || ""}}</td>
          <td>${{o.salaire || ""}}</td>
          <td>${{o.teletravail || ""}}</td>
          <td>${{o.seniorite || ""}}</td>
          <td>${{o.experience || ""}}</td>
          <td>${{o.outils || ""}}</td>
          <td>${{o.date_publication || ""}}</td>
        </tr>
      `).join("");
    }}

    function resetFilters() {{
      document.getElementById("searchInput").value = "";
      document.getElementById("domainFilter").value = "";
      document.getElementById("contractFilter").value = "";
      document.getElementById("remoteFilter").value = "";
      document.getElementById("seniorityFilter").value = "";
      document.getElementById("sortFilter").value = "date_desc";
      renderOffers();
    }}

    renderBars("domainChart", DATA.domaines.slice(0, 10), "nb_offres", "label", "domain");
    renderBars("timelineChart", DATA.timeline.slice(-20), "count", "date", "");
    fillFilters();
    renderToolsTable();
    renderOffers();
    filterGlobalSections();
    document.getElementById("searchInput").addEventListener("input", renderOffers);
    document.getElementById("domainFilter").addEventListener("change", renderOffers);
    document.getElementById("contractFilter").addEventListener("change", renderOffers);
    document.getElementById("globalDomainFilter").addEventListener("change", filterGlobalSections);
    document.getElementById("toolsSortFilter").addEventListener("change", renderToolsTable);
    document.getElementById("remoteFilter").addEventListener("change", renderOffers);
    document.getElementById("seniorityFilter").addEventListener("change", renderOffers);
    document.getElementById("sortFilter").addEventListener("change", renderOffers);
    document.getElementById("resetFilters").addEventListener("click", resetFilters);
    document.querySelectorAll("[data-sort]").forEach(el => {{
      el.addEventListener("click", () => {{
        document.getElementById("sortFilter").value = el.dataset.sort;
        renderOffers();
      }});
    }});
  </script>
</body>
</html>
"""
    output_path.write_text(html, encoding="utf-8")
    print(f"  📄 Dashboard HTML : {output_path}")


def generer_excel(summary: dict, offres: list[dict], output_path: Path) -> None:
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
    except ImportError:
        print("  ⚠️  openpyxl non installé, export Excel ignoré")
        return

    wb = Workbook()
    ws = wb.active
    ws.title = "Vue d'ensemble"

    dark = PatternFill("solid", fgColor="0F172A")
    mid = PatternFill("solid", fgColor="1E293B")
    light = PatternFill("solid", fgColor="F8FAFC")
    head_font = Font(color="FFFFFF", bold=True)
    normal_font = Font(color="0F172A")
    secondary_font = Font(color="475569")

    for cell in ["A1", "A3", "D3"]:
        ws[cell].fill = dark

    ws["A1"] = "HelloWork Data & BI Dashboard"
    ws["A1"].font = Font(color="FFFFFF", bold=True, size=16)
    ws["A2"] = f"Mise à jour: {summary['meta']['date_maj']}"
    ws["A2"].font = secondary_font
    ws["A3"] = "Indicateur"
    ws["B3"] = "Valeur"
    ws["D3"] = "Top outils"
    ws["E3"] = "Occurrences"
    for cell in ["A3", "B3", "D3", "E3"]:
        ws[cell].fill = mid
        ws[cell].font = head_font

    metrics = [
        ("Offres totales", summary["meta"]["nb_total"]),
        ("Domaines actifs", summary["meta"]["nb_domaines_actifs"]),
        ("Taux salaire renseigné", f"{summary['taux_salaire_renseigne']}%"),
        ("Salaire médian annualisé", fmt_k(summary["salaire_global_median_annuel"])),
        ("Taux télétravail renseigné", f"{summary['taux_teletravail_renseigne']}%"),
        ("Première date", summary["meta"]["premiere_date"]),
        ("Dernière date", summary["meta"]["derniere_date"]),
    ]
    for idx, (label, value) in enumerate(metrics, start=4):
        ws[f"A{idx}"] = label
        ws[f"B{idx}"] = value
        ws[f"A{idx}"].fill = light
        ws[f"B{idx}"].fill = light
        ws[f"A{idx}"].font = normal_font
        ws[f"B{idx}"].font = normal_font

    for idx, item in enumerate(summary["top_global"][:20], start=4):
        ws[f"D{idx}"] = item["outil"]
        ws[f"E{idx}"] = item["count"]
        ws[f"D{idx}"].fill = light
        ws[f"E{idx}"].fill = light
        ws[f"D{idx}"].font = normal_font
        ws[f"E{idx}"].font = normal_font

    ws2 = wb.create_sheet("Domaines")
    headers = ["Domaine", "Offres", "% télétravail", "Salaire médian annualisé", "Offres avec salaire", "Top outils"]
    for col, header in enumerate(headers, start=1):
        cell = ws2.cell(1, col, header)
        cell.fill = mid
        cell.font = head_font
    for row, domaine in enumerate(summary["domaines_ranking"], start=2):
        stats = summary["stats_domaines"][domaine["id"]]
        values = [
            f"{domaine['emoji']} {domaine['label']}",
            stats["nb_offres"],
            stats["pct_teletravail"],
            fmt_k(stats["salaire_median_annuel"]),
            stats["offres_avec_salaire"],
            ", ".join(x["outil"] for x in stats["top_outils"][:8]),
        ]
        for col, value in enumerate(values, start=1):
            cell = ws2.cell(row, col, value)
            cell.font = normal_font
            cell.fill = light

    ws3 = wb.create_sheet("Offres")
    headers3 = [
        "Domaine", "Titre", "Entreprise", "Lieu", "Contrat", "Salaire",
        "Télétravail", "Niveau études", "Expérience", "Date", "Outils", "Lien",
    ]
    for col, header in enumerate(headers3, start=1):
        cell = ws3.cell(1, col, header)
        cell.fill = mid
        cell.font = head_font
    for row, offre in enumerate(offres, start=2):
        values = [
            offre.get("domaine_label", ""),
            offre.get("titre", ""),
            offre.get("entreprise", ""),
            offre.get("lieu", ""),
            offre.get("contrat", ""),
            offre.get("salaire", ""),
            offre.get("teletravail", ""),
            offre.get("niveau_etudes", ""),
            offre.get("experience", ""),
            offre.get("date_publication", ""),
            ", ".join(offre.get("outils", [])),
            offre.get("lien", ""),
        ]
        for col, value in enumerate(values, start=1):
            cell = ws3.cell(row, col, value)
            cell.font = normal_font
            cell.fill = light

    ws2.auto_filter.ref = ws2.dimensions
    ws3.auto_filter.ref = ws3.dimensions
    ws.freeze_panes = "A3"
    ws2.freeze_panes = "A2"
    ws3.freeze_panes = "A2"

    for worksheet in [ws, ws2, ws3]:
        for column in worksheet.columns:
            max_len = 0
            letter = column[0].column_letter
            for cell in column:
                try:
                    max_len = max(max_len, len(str(cell.value or "")))
                except Exception:
                    pass
            worksheet.column_dimensions[letter].width = min(max(max_len + 2, 12), 42)

    wb.save(output_path)
    print(f"  📗 Excel : {output_path}")


def charger_cache(cache_path: Path) -> dict:
    if cache_path.exists():
        try:
            return json.loads(cache_path.read_text(encoding="utf-8"))
        except Exception:
            return {"offres": [], "ts": ""}
    return {"offres": [], "ts": ""}


def sauver_cache(cache_path: Path, offres: list[dict]) -> None:
    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(
        json.dumps({"offres": offres, "ts": datetime.now().isoformat()}, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )


def sauver_json(output_path: Path, offres: list[dict]) -> None:
    output_path.write_text(json.dumps(offres, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"  💾 JSON : {output_path}")


d# ============================================================
# 6) sauver_csv — colonnes salaire annualisé ajoutées
# ============================================================
def sauver_csv(output_path: Path, offres: list[dict]) -> None:
    champs = [
        "source", "domaine_label", "titre", "entreprise", "lieu", "contrat",
        "salaire",
        # NOUVEAU
        "salaire_periode", "salaire_min_annualise", "salaire_max_annualise",
        "salaire_median_annualise",
        "teletravail", "niveau_etudes", "experience", "duree",
        "secteur", "date_publication", "reference", "outils", "lien",
        "missions", "profil",
    ]
    with output_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=champs)
        writer.writeheader()
        for offre in offres:
            row = dict(offre)
            row["outils"] = ", ".join(offre.get("outils", []))
            writer.writerow({k: row.get(k, "") for k in champs})
    print(f"  💾 CSV  : {output_path}")
 # ============================================================
# 7) generer_excel — modifier la feuille "Offres"
# ============================================================
# Dans generer_excel, REMPLACE la liste headers3 par :
HEADERS3_NEW = [
    "Domaine", "Titre", "Entreprise", "Lieu", "Contrat", "Salaire",
    # NOUVEAU
    "Période", "Salaire min annualisé (€)", "Salaire max annualisé (€)",
    "Salaire médian annualisé (€)",
    "Télétravail", "Niveau études", "Expérience", "Date", "Outils", "Lien",
]
 
# Et REMPLACE la liste `values = [...]` dans la boucle
# `for row, offre in enumerate(offres, start=2)` par :
def _build_excel_values(offre: dict) -> list:
    return [
        offre.get("domaine_label", ""),
        offre.get("titre", ""),
        offre.get("entreprise", ""),
        offre.get("lieu", ""),
        offre.get("contrat", ""),
        offre.get("salaire", ""),
        # NOUVEAU
        offre.get("salaire_periode", ""),
        offre.get("salaire_min_annualise") or "",
        offre.get("salaire_max_annualise") or "",
        offre.get("salaire_median_annualise") or "",
        offre.get("teletravail", ""),
        offre.get("niveau_etudes", ""),
        offre.get("experience", ""),
        offre.get("date_publication", ""),
        ", ".join(offre.get("outils", [])),
        offre.get("lien", ""),
    ]
 

def sauver_summary(output_path: Path, summary: dict) -> None:
    output_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"  📊 Synthèse : {output_path}")


def dedupe_offres(offres: list[dict]) -> list[dict]:
    uniques = {}
    for offre in offres:
        cle = offre.get("lien") or offre.get("id")
        uniques[cle] = offre
    return list(uniques.values())


def build_arg_parser() -> argparse.ArgumentParser:
    """Construit le parser CLI. Les valeurs de RUN_CONFIG servent de défauts,
    donc lancer le script sans argument utilise RUN_CONFIG tel quel.
    """
    parser = argparse.ArgumentParser(description="Scraper HelloWork Jobs Data/BI")
    parser.add_argument("--dossier", default=RUN_CONFIG["dossier"])
    parser.add_argument("--max", type=int, default=RUN_CONFIG["max"])
    parser.add_argument("--pages-per-domain", type=int, default=RUN_CONFIG["pages_per_domain"])
    parser.add_argument("--domaines", nargs="*", default=RUN_CONFIG["domaines"])
    parser.add_argument("--dry-run", action="store_true", default=RUN_CONFIG["dry_run"])
    parser.add_argument("--no-cache", action="store_true", default=RUN_CONFIG["no_cache"])
    parser.add_argument("--no-json", action="store_true", default=RUN_CONFIG["no_json"])
    parser.add_argument("--no-csv", action="store_true", default=RUN_CONFIG["no_csv"])
    parser.add_argument("--no-summary", action="store_true", default=RUN_CONFIG["no_summary"])
    parser.add_argument("--no-html", action="store_true", default=RUN_CONFIG["no_html"])
    parser.add_argument("--no-excel", action="store_true", default=RUN_CONFIG["no_excel"])
    return parser


def main() -> None:
    args = build_arg_parser().parse_args()

    dossier = Path(args.dossier)
    dossier.mkdir(parents=True, exist_ok=True)
    json_path = dossier / PARAMS.NOM_JSON
    csv_path = dossier / PARAMS.NOM_CSV
    summary_path = dossier / PARAMS.NOM_SUMMARY
    html_path = dossier / PARAMS.NOM_HTML
    excel_path = dossier / PARAMS.NOM_EXCEL
    cache_path = dossier / PARAMS.NOM_CACHE

    domaines = DOMAINES_CONFIG
    if args.domaines:
        ids = {x.lower() for x in args.domaines}
        domaines = [d for d in DOMAINES_CONFIG if d["id"].lower() in ids]
        if not domaines:
            raise SystemExit(f"Aucun domaine valide parmi: {', '.join(args.domaines)}")

    print("\n" + "█" * 60)
    print("  DATA & BI — Scraper HelloWork")
    print(f"  Démarrage : {datetime.now().strftime('%d/%m/%Y %H:%M')}")
    print(f"  Domaines  : {', '.join(d['id'] for d in domaines)}")
    print(f"  Max       : {args.max} offres")
    print(f"  Pages/dom.: {args.pages_per_domain}")
    sorties = []
    if not args.no_json: sorties.append("JSON")
    if not args.no_csv: sorties.append("CSV")
    if not args.no_summary: sorties.append("Summary")
    if not args.no_html: sorties.append("HTML")
    if not args.no_excel: sorties.append("Excel")
    print(f"  Sorties   : {', '.join(sorties) if sorties else '(aucune)'}")
    print("█" * 60)

    cache = {"offres": [], "ts": ""} if args.no_cache else charger_cache(cache_path)
    toutes_offres = cache.get("offres", [])

    if args.dry_run:
        print(f"  [DRY-RUN] {len(toutes_offres)} offres disponibles en cache")
    else:
        scraper = HelloWorkScraper(max_offres=args.max, pages_par_domaine=args.pages_per_domain)
        for domaine in domaines:
            offres_d = scraper.scraper_domaine(domaine)
            toutes_offres.extend(offres_d)
        toutes_offres = dedupe_offres(toutes_offres)
        sauver_cache(cache_path, toutes_offres)

    toutes_offres = dedupe_offres(toutes_offres)
    summary = analyser(toutes_offres, domaines)

    if not args.no_json:
        sauver_json(json_path, toutes_offres)
    if not args.no_csv:
        sauver_csv(csv_path, toutes_offres)
    if not args.no_summary:
        sauver_summary(summary_path, summary)
    if not args.no_html:
        generer_dashboard_html(summary, toutes_offres, html_path)
    if not args.no_excel:
        generer_excel(summary, toutes_offres, excel_path)

    print("\n" + "═" * 60)
    print("  RAPPORT")
    print("═" * 60)
    print(f"  Source          : HelloWork")
    print(f"  Offres totales  : {len(toutes_offres)}")
    print(f"  Domaines        : {len(domaines)}")
    if not args.no_json:
        print(f"  JSON            : {json_path}")
    if not args.no_csv:
        print(f"  CSV             : {csv_path}")
    if not args.no_summary:
        print(f"  Synthèse        : {summary_path}")
    if not args.no_html:
        print(f"  Dashboard HTML  : {html_path}")
    if not args.no_excel:
        print(f"  Excel           : {excel_path}")
    print("═" * 60 + "\n")


if __name__ == "__main__":
    main()