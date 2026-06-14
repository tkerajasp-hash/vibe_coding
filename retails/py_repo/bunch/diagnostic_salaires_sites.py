"""
SCRIPT DE DIAGNOSTIC — Hellowork & LinkedIn
============================================
Lance ce script AVANT de corriger les sélecteurs.
Il ouvre les sites avec Brave, récupère le HTML réel,
et affiche les sélecteurs CSS à utiliser.

Usage :
    python diagnostic.py

Il va sauvegarder hellowork_debug.html et linkedin_debug.html
dans le dossier courant pour inspection manuelle si besoin.
"""

import time, os, json, subprocess, re, sys

# ── Trouver Brave / Chrome ────────────────────────────────────────────────────
BROWSER_PATHS = [
    "/Applications/Brave Browser.app/Contents/MacOS/Brave Browser",
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Chromium.app/Contents/MacOS/Chromium",
    "/usr/bin/brave-browser",
    "/usr/bin/google-chrome",
]
browser_path = next((p for p in BROWSER_PATHS if os.path.exists(p)), None)
if not browser_path:
    print("❌ Navigateur non trouvé"); sys.exit(1)

# Détecter version
try:
    out = subprocess.run([browser_path, "--version"], capture_output=True, text=True, timeout=5)
    match = re.search(r"(\d+)\.\d+", out.stdout or out.stderr)
    version = int(match.group(1)) if match else None
    print(f"✅ Navigateur : {browser_path}")
    print(f"   Version    : {version}")
except Exception as e:
    print(f"❌ Impossible de détecter la version : {e}"); version = None

# ── Lancer le navigateur ──────────────────────────────────────────────────────
try:
    import undetected_chromedriver as uc
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
except ImportError:
    print("❌ Installez : pip install undetected-chromedriver selenium"); sys.exit(1)

options = uc.ChromeOptions()
options.binary_location = browser_path
options.add_argument("--window-size=1400,900")
options.add_argument("--lang=fr-FR")

print("\n🚀 Ouverture du navigateur (visible pour inspection)…")
driver = uc.Chrome(options=options, version_main=version, use_subprocess=True)


def analyse_page(url: str, wait_sec: int = 8) -> dict:
    """Charge une page et extrait la structure HTML utile."""
    print(f"\n📄 Chargement : {url}")
    driver.get(url)
    time.sleep(wait_sec)

    print(f"   Titre : {driver.title}")
    print(f"   URL finale : {driver.current_url}")

    html = driver.page_source

    from bs4 import BeautifulSoup
    soup = BeautifulSoup(html, "html.parser")

    results = {
        "url": driver.current_url,
        "title": driver.title,
        "card_candidates": [],
        "salary_candidates": [],
    }

    # Chercher des éléments qui ressemblent à des cartes d'offres
    print("\n   🔍 Candidats cartes d'offres :")
    seen = set()
    for tag in soup.find_all(True):
        cls  = " ".join(tag.get("class", []))
        tid  = tag.get("id", "")
        data = {k: v for k, v in tag.attrs.items() if k.startswith("data-")}
        key  = f"{tag.name}|{cls[:40]}"
        if key in seen: continue

        keywords = ["job","offer","offre","emploi","card","result","listing","annonce"]
        if any(k in (cls + tid).lower() for k in keywords) and tag.name in ["li","article","div","section"]:
            seen.add(key)
            selector = f"{tag.name}"
            if tag.get("class"):
                selector += "." + ".".join(tag["class"][:2])
            if data:
                first_data = list(data.items())[0]
                selector_data = f'{tag.name}[{first_data[0]}]'
            else:
                selector_data = selector

            # Compter combien d'éléments ce sélecteur trouve
            try:
                count = len(driver.find_elements(By.CSS_SELECTOR, selector_data))
            except Exception:
                count = 0

            if count > 0:
                info = f"  [{count:3d}x] <{tag.name} class='{cls[:50]}' data={list(data.keys())}>"
                print(info)
                results["card_candidates"].append({
                    "selector": selector_data,
                    "count": count,
                    "class": cls[:80],
                    "tag": tag.name,
                    "data_attrs": list(data.keys()),
                })

    # Chercher des salaires visibles
    print("\n   💶 Salaires visibles :")
    for el in soup.find_all(string=lambda t: t and any(c in str(t) for c in ["€","k€","K€","salary","salaire"])):
        txt = el.strip()
        if len(txt) < 3 or len(txt) > 100: continue
        parent = el.parent
        gp = parent.parent if parent.parent else parent
        cls = " ".join(parent.get("class", []))

        if parent.get("class"):
            sel = f"{parent.name}[class*='{parent['class'][0]}']"
        else:
            sel = parent.name

        try:
            count = len(driver.find_elements(By.CSS_SELECTOR, sel))
        except Exception:
            count = 0

        print(f"  '{txt[:50]}' → <{parent.name} class='{cls[:40]}'> [{count}x]")
        results["salary_candidates"].append({
            "text": txt[:60],
            "selector": sel,
            "class": cls[:80],
            "parent_tag": parent.name,
        })

    return results


# ══════════════════════════════════════════════════════════════════════════════
# DIAGNOSTIC HELLOWORK
# ══════════════════════════════════════════════════════════════════════════════
print("\n" + "="*60)
print("HELLOWORK")
print("="*60)

driver.get("https://www.hellowork.com")
time.sleep(4)
for ck_sel in [
    "button#didomi-notice-agree-button",
    "button[id*='accept']",
    "button[aria-label*='accepter']",
    "button[aria-label*='Accepter']",
]:
    try:
        driver.find_element(By.CSS_SELECTOR, ck_sel).click()
        print("✅ Cookies RGPD acceptés")
        time.sleep(2)
        break
    except Exception:
        pass

hw_results = analyse_page(
    "https://www.hellowork.com/fr-fr/emploi/recherche.html?k=data+analyst&l=France",
    wait_sec=6
)

with open("hellowork_debug.html", "w", encoding="utf-8") as f:
    f.write(driver.page_source)
print("\n💾 HTML sauvegardé : hellowork_debug.html")

# ══════════════════════════════════════════════════════════════════════════════
# DIAGNOSTIC LINKEDIN
# ══════════════════════════════════════════════════════════════════════════════
print("\n" + "="*60)
print("LINKEDIN")
print("="*60)
print("⚠️  Si LinkedIn demande une connexion, connectez-vous maintenant.")
input("   [Entrée pour continuer après connexion si nécessaire] ")

driver.get("https://www.linkedin.com/jobs/search/?keywords=data+analyst&location=France")
time.sleep(5)

li_results = analyse_page(driver.current_url, wait_sec=4)

with open("linkedin_debug.html", "w", encoding="utf-8") as f:
    f.write(driver.page_source)
print("\n💾 HTML sauvegardé : linkedin_debug.html")

# ══════════════════════════════════════════════════════════════════════════════
# RÉSUMÉ
# ══════════════════════════════════════════════════════════════════════════════
print("\n" + "="*60)
print("RÉSUMÉ — Sélecteurs recommandés")
print("="*60)

print("\n📌 HELLOWORK — Top 5 candidats cartes :")
for c in sorted(hw_results["card_candidates"], key=lambda x: -x["count"])[:5]:
    print(f"   [{c['count']:3d}x] {c['selector']}")

print("\n📌 HELLOWORK — Salaires trouvés :")
for s in hw_results["salary_candidates"][:5]:
    print(f"   '{s['text'][:40]}' → {s['selector']}")

print("\n📌 LINKEDIN — Top 5 candidats cartes :")
for c in sorted(li_results["card_candidates"], key=lambda x: -x["count"])[:5]:
    print(f"   [{c['count']:3d}x] {c['selector']}")

print("\n📌 LINKEDIN — Salaires trouvés :")
for s in li_results["salary_candidates"][:5]:
    print(f"   '{s['text'][:40]}' → {s['selector']}")

report = {"hellowork": hw_results, "linkedin": li_results}
with open("diagnostic_report.json", "w", encoding="utf-8") as f:
    json.dump(report, f, ensure_ascii=False, indent=2)

print("\n💾 Rapport complet : diagnostic_report.json")
print("\n📋 Copiez-collez le contenu du terminal ici pour que je corrige les sélecteurs !")

driver.quit()