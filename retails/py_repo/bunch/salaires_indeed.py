"""
╔══════════════════════════════════════════════════════════════════════════════╗
║            SALARY SCRAPER — Data, Finance & Tech (France)                  ║
║   Sources  : Indeed · Glassdoor · LinkedIn (via jobspy)                    ║
║   Output   : fichier Excel avec boxplots intégrés                           ║
╠══════════════════════════════════════════════════════════════════════════════╣
║  INSTALLATION (une seule fois) :                                            ║
║    pip install python-jobspy pandas openpyxl matplotlib                     ║
║                                                                             ║
║  LANCEMENT :   python salary_scraper.py                                     ║
║                                                                             ║
║  CONFIGURATION : tout est dans le bloc CONFIG dans main() en bas du fichier║
╚══════════════════════════════════════════════════════════════════════════════╝

  Pourquoi jobspy ?
  ─────────────────
  Les appels HTTP simples (requests) sont bloqués par Indeed, Glassdoor et
  Hellowork (HTTP 403 / Cloudflare). jobspy simule un vrai navigateur avec
  rotation de headers et gestion des cookies — il contourne ces protections
  de manière fiable.

  Sources disponibles dans jobspy :
    "indeed"    → meilleure couverture des salaires affichés
    "glassdoor" → données déclaratives
    "linkedin"  → salaires souvent estimés
    "zip_recruiter", "google" → bonus
"""

# ══════════════════════════════════════════════════════════════════════════════
# IMPORTS
# ══════════════════════════════════════════════════════════════════════════════

import io
import logging
import os
import re
import time
import random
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

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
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
# SCRAPING VIA JOBSPY
# ══════════════════════════════════════════════════════════════════════════════

def _extract_salary(row: pd.Series, annual_min: float, annual_max: float) -> Optional[float]:
    """
    Extrait un salaire annuel moyen depuis une ligne jobspy.
    Colonnes possibles : min_amount, max_amount, salary (texte brut).
    """
    # Colonnes numériques jobspy
    s_min = row.get("min_amount")
    s_max = row.get("max_amount")
    interval = str(row.get("interval", "")).lower()

    def annualize(v):
        if "hour"  in interval: return v * 1820
        if "month" in interval: return v * 12
        if "week"  in interval: return v * 52
        return v  # yearly par défaut

    if pd.notna(s_min) and pd.notna(s_max) and s_min > 0 and s_max > 0:
        avg = annualize((float(s_min) + float(s_max)) / 2)
        if annual_min <= avg <= annual_max:
            return avg
    elif pd.notna(s_min) and s_min > 0:
        avg = annualize(float(s_min))
        if annual_min <= avg <= annual_max:
            return avg
    elif pd.notna(s_max) and s_max > 0:
        avg = annualize(float(s_max))
        if annual_min <= avg <= annual_max:
            return avg

    # Fallback : champ texte "salary"
    raw = str(row.get("salary", "") or row.get("description", ""))
    if raw and raw != "nan":
        return _parse_salary_text(raw, annual_min, annual_max)

    return None


def _parse_salary_text(text: str, annual_min: float, annual_max: float) -> Optional[float]:
    """Parse une fourchette texte type '40k–55k€' ou '3 500€/mois'."""
    clean = (text.replace("\u202f","").replace("\xa0","").replace(" ","")
                 .replace(",",".").lower())
    is_monthly = any(k in clean for k in ["mois","/mois","mensuel","month"])
    is_hourly  = any(k in clean for k in ["/h","/heure","hourly","hour"])

    k_nums = re.findall(r"(\d+(?:\.\d+)?)\s*k", clean)
    nums = [float(n)*1000 for n in k_nums]
    if not nums:
        nums = [float(n) for n in re.findall(r"\d+(?:\.\d+)?", clean)]

    def ann(v):
        if is_hourly:  return v * 1820
        if is_monthly: return v * 12
        return v

    nums = [ann(n) for n in nums if annual_min <= ann(n) <= annual_max]
    if not nums:
        return None
    if len(nums) == 1:
        return nums[0]
    return (min(nums) + max(nums)) / 2


def scrape_jobs(
    domain: str,
    job_title: str,
    queries: list,
    sources: list,
    max_results: int,
    country: str,
    annual_min: float,
    annual_max: float,
    delay: tuple,
) -> list[dict]:
    """
    Appelle jobspy pour chaque requête et retourne une liste de dicts.
    """
    try:
        from jobspy import scrape_jobs as _jobspy
    except ImportError:
        raise ImportError(
            "jobspy non installé. Lancez : pip install python-jobspy"
        )

    records = []
    for query in queries:
        try:
            log.info(f"    [{', '.join(sources)}] '{query}'…")
            df_jobs = _jobspy(
                site_name=sources,
                search_term=query,
                location=country,
                results_wanted=max_results,
                country_indeed=country,
                description_format="markdown",
                verbose=0,
            )

            if df_jobs is None or len(df_jobs) == 0:
                log.info(f"      → 0 résultat")
                continue

            kept = 0
            for _, row in df_jobs.iterrows():
                s_avg = _extract_salary(row, annual_min, annual_max)
                if s_avg is None:
                    continue

                s_min_raw = row.get("min_amount")
                s_max_raw = row.get("max_amount")
                interval  = str(row.get("interval","")).lower()

                def ann(v):
                    if "hour"  in interval: return v * 1820
                    if "month" in interval: return v * 12
                    if "week"  in interval: return v * 52
                    return v

                s_min = ann(float(s_min_raw)) if pd.notna(s_min_raw) and s_min_raw else s_avg
                s_max = ann(float(s_max_raw)) if pd.notna(s_max_raw) and s_max_raw else s_avg

                records.append({
                    "Domaine":               domain,
                    "Métier":                job_title,
                    "Source":                str(row.get("site", "")).capitalize(),
                    "Entreprise":            str(row.get("company", "") or ""),
                    "Localisation":          str(row.get("location", "") or ""),
                    "Contrat":               str(row.get("job_type", "") or ""),
                    "Salaire Min (€/an)":    round(s_min),
                    "Salaire Max (€/an)":    round(s_max),
                    "Salaire Moyen (€/an)":  round(s_avg),
                    "Salaire brut original": (
                        f"{int(s_min_raw or 0)}–{int(s_max_raw or 0)} "
                        f"({interval})"
                    ),
                    "URL":                   str(row.get("job_url", "") or ""),
                    "Scraped at":            datetime.now().strftime("%Y-%m-%d %H:%M"),
                })
                kept += 1

            log.info(f"      → {len(df_jobs)} offres trouvées, {kept} avec salaire")

        except Exception as exc:
            log.error(f"      ERREUR jobspy ({query}) : {exc}")

        time.sleep(random.uniform(*delay))

    return records


def run_scraping(
    selected_domains: dict,
    sources: list,
    max_results_per_query: int,
    max_queries_per_job: int,
    country: str,
    annual_min: float,
    annual_max: float,
    delay: tuple,
) -> list[dict]:

    all_records = []
    total = sum(len(v["jobs"]) for v in selected_domains.values())
    done  = 0

    for domain_name, domain_info in selected_domains.items():
        for job_title, queries in domain_info["jobs"].items():
            done += 1
            log.info(f"\n[{done}/{total}] {domain_name} › {job_title}")
            recs = scrape_jobs(
                domain=domain_name,
                job_title=job_title,
                queries=queries[:max_queries_per_job],
                sources=sources,
                max_results=max_results_per_query,
                country=country,
                annual_min=annual_min,
                annual_max=annual_max,
                delay=delay,
            )
            all_records.extend(recs)
            log.info(f"  → {len(recs)} salaires collectés pour {job_title}")

    return all_records


# ══════════════════════════════════════════════════════════════════════════════
# CHARTS
# ══════════════════════════════════════════════════════════════════════════════

SOURCE_COLORS = {
    "Indeed":    "#1565C0",
    "Glassdoor": "#6A1B9A",
    "Linkedin":  "#0A66C2",
    "Zip_recruiter": "#E65100",
}

plt.rcParams.update({"font.family": "DejaVu Sans",
                     "axes.spines.top": False, "axes.spines.right": False})

def _fmt_k(x, _):
    return f"{int(x/1000)}k€" if x >= 1000 else f"{int(x)}€"

def _buf(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=140, bbox_inches="tight")
    plt.close(fig)
    return buf.getvalue()


def chart_domain_boxplot(df: pd.DataFrame, domain: str, hex_color: str) -> bytes:
    sub  = df[df["Domaine"] == domain]
    jobs = (sub.groupby("Métier")["Salaire Moyen (€/an)"]
               .median().sort_values().index.tolist())
    if not jobs:
        return None
    fig, ax = plt.subplots(figsize=(13, max(4, len(jobs)*0.7+2.5)))
    data = [sub[sub["Métier"]==j]["Salaire Moyen (€/an)"].dropna().values for j in jobs]
    bp = ax.boxplot(data, vert=False, patch_artist=True,
                    medianprops=dict(color="white", linewidth=2.5),
                    whiskerprops=dict(color="#666"), capprops=dict(color="#666"),
                    flierprops=dict(marker="o", markerfacecolor=hex_color, alpha=0.4, markersize=4))
    for p in bp["boxes"]:
        p.set_facecolor(hex_color); p.set_alpha(0.72)
    ax.set_yticks(range(1, len(jobs)+1)); ax.set_yticklabels(jobs, fontsize=10)
    ax.xaxis.set_major_formatter(plt.FuncFormatter(_fmt_k))
    ax.set_xlabel("Salaire annuel brut (€)", fontsize=10)
    ax.set_title(f"Distribution salariale — {domain}", fontsize=13, fontweight="bold", pad=10)
    ax.grid(axis="x", linestyle="--", alpha=0.35)
    counts = sub.groupby("Métier")["Salaire Moyen (€/an)"].count()
    xlim_max = ax.get_xlim()[1]
    for i, j in enumerate(jobs):
        ax.text(xlim_max*0.995, i+1, f"n={counts.get(j,0)}",
                va="center", ha="right", fontsize=8, color="#777")
    plt.tight_layout()
    return _buf(fig)


def chart_job_by_source(df: pd.DataFrame, domain: str, job: str) -> bytes:
    sub = df[(df["Domaine"]==domain) & (df["Métier"]==job)]
    sources = sub["Source"].unique().tolist()
    if len(sources) < 1:
        return None
    colors = [SOURCE_COLORS.get(s, "#888") for s in sources]
    fig, ax = plt.subplots(figsize=(8, max(3.0, len(sources)*0.9+1.5)))
    data = [sub[sub["Source"]==s]["Salaire Moyen (€/an)"].dropna().values for s in sources]
    bp = ax.boxplot(data, vert=False, patch_artist=True,
                    medianprops=dict(color="white", linewidth=2),
                    whiskerprops=dict(color="#666"), capprops=dict(color="#666"),
                    flierprops=dict(marker="o", alpha=0.4, markersize=4))
    for p, c in zip(bp["boxes"], colors):
        p.set_facecolor(c); p.set_alpha(0.78)
    ax.set_yticks(range(1, len(sources)+1)); ax.set_yticklabels(sources, fontsize=10)
    ax.xaxis.set_major_formatter(plt.FuncFormatter(_fmt_k))
    ax.set_xlabel("Salaire annuel brut (€)", fontsize=9)
    ax.set_title(f"{job} — par source", fontsize=11, fontweight="bold")
    ax.grid(axis="x", linestyle="--", alpha=0.35)
    plt.tight_layout()
    return _buf(fig)


def chart_summary_bar(df: pd.DataFrame) -> bytes:
    med = df.groupby("Domaine")["Salaire Moyen (€/an)"].median().sort_values()
    palette = {"Data":"#1565C0","Finance":"#2E7D32",
               "Tech / IT":"#E65100","Conseil / Strategy":"#6A1B9A"}
    colors = [palette.get(d,"#607D8B") for d in med.index]
    fig, ax = plt.subplots(figsize=(9, max(3.5, len(med)*0.9+1.5)))
    bars = ax.barh(med.index, med.values, color=colors, alpha=0.82, height=0.55)
    ax.bar_label(bars, labels=[f"{int(v/1000)}k€" for v in med.values],
                 padding=6, fontsize=11, fontweight="bold")
    ax.xaxis.set_major_formatter(plt.FuncFormatter(_fmt_k))
    ax.set_xlabel("Salaire annuel médian brut", fontsize=10)
    ax.set_title("Salaire médian par domaine", fontsize=13, fontweight="bold", pad=10)
    ax.grid(axis="x", linestyle="--", alpha=0.35)
    plt.tight_layout()
    return _buf(fig)


# ══════════════════════════════════════════════════════════════════════════════
# EXCEL — helpers
# ══════════════════════════════════════════════════════════════════════════════

DOMAIN_THEME = {
    "Data":              ("1565C0","E3F2FD"),
    "Finance":           ("2E7D32","E8F5E9"),
    "Tech / IT":         ("E65100","FFF3E0"),
    "Conseil / Strategy":("6A1B9A","F3E5F5"),
}

def _fill(h):  return PatternFill("solid", fgColor=h.lstrip("#"))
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
        c.font=_fnt(bold=True,color="FFFFFF",size=10)
        c.fill=_fill(bg); c.alignment=CA; c.border=_bdr()

def _xl_img(png_bytes, w, h):
    img = XLImage(io.BytesIO(png_bytes)); img.width=w; img.height=h; return img


# ══════════════════════════════════════════════════════════════════════════════
# EXCEL — feuilles
# ══════════════════════════════════════════════════════════════════════════════

def _sheet_dashboard(wb, df):
    ws = wb.create_sheet("📊 Dashboard")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3

    ws.merge_cells("B2:J3")
    c=ws["B2"]; c.value="🔍  Analyse Salariale — Data, Finance & Tech (France)"
    c.font=_fnt(bold=True,size=15,color="FFFFFF"); c.fill=_fill("1A237E"); c.alignment=CA
    ws.row_dimensions[2].height=28; ws.row_dimensions[3].height=22

    ws.merge_cells("B4:J4")
    s=ws["B4"]
    s.value=(f"Scraping du {datetime.now().strftime('%d/%m/%Y à %H:%M')}  ·  "
             f"Sources : {', '.join(df['Source'].unique())}  ·  "
             f"{len(df)} offres avec salaire collectées")
    s.font=_fnt(italic=True,size=9,color="555555"); s.alignment=CA
    ws.row_dimensions[4].height=16

    kpis=[("📋 Offres",len(df)),("🎯 Métiers",df["Métier"].nunique()),
          ("🏢 Domaines",df["Domaine"].nunique()),
          ("💶 Médiane", f"{int(df['Salaire Moyen (€/an)'].median()):,}€/an".replace(",", " "))]
    for (c1,c2),(lbl,val) in zip([("B","C"),("D","E"),("F","G"),("H","J")],kpis):
        ws.merge_cells(f"{c1}6:{c2}6"); ws.merge_cells(f"{c1}7:{c2}7")
        lc=ws[f"{c1}6"]; lc.value=lbl
        lc.font=_fnt(bold=True,color="FFFFFF",size=10); lc.fill=_fill("283593"); lc.alignment=CA
        vc=ws[f"{c1}7"]; vc.value=val
        vc.font=_fnt(bold=True,size=14,color="1A237E"); vc.fill=_fill("E8EAF6"); vc.alignment=CA
    for r in (6,7): ws.row_dimensions[r].height=28

    ws["B9"].value="Résumé par domaine"; ws["B9"].font=_fnt(bold=True,size=11,color="1A237E")
    ws.row_dimensions[9].height=20
    _hdr(ws,10,["Domaine","Nb offres","Min (€/an)","Médiane (€/an)","Max (€/an)","Sources"],"283593")
    for c,w in zip(["B","C","D","E","F","G"],[22,10,14,16,14,40]):
        ws.column_dimensions[c].width=w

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
            c=ws.cell(row=row,column=col,value=val)
            c.font=_fnt(); c.fill=_fill(light if row%2==0 else "FFFFFF")
            c.alignment=CA; c.border=_bdr()
        ws.row_dimensions[row].height=18; row+=1

    try:
        png = chart_summary_bar(df)
        ws.add_image(_xl_img(png,640,300),f"B{row+2}")
    except Exception as e:
        log.warning(f"Summary chart: {e}")


def _sheet_raw(wb, df):
    ws=wb.create_sheet("📄 Données brutes"); ws.sheet_view.showGridLines=False
    cols=["Domaine","Métier","Source","Entreprise","Localisation",
          "Salaire Min (€/an)","Salaire Max (€/an)","Salaire Moyen (€/an)",
          "Salaire brut original","Contrat","URL","Scraped at"]
    widths=[18,24,14,24,16,18,18,20,28,10,50,16]
    _hdr(ws,1,cols,"37474F")
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for i,(_, rec) in enumerate(df.iterrows(),2):
        _,light=DOMAIN_THEME.get(rec["Domaine"],("333333","FFFFFF"))
        vals=[rec["Domaine"],rec["Métier"],rec["Source"],rec["Entreprise"],rec["Localisation"],
              rec["Salaire Min (€/an)"],rec["Salaire Max (€/an)"],rec["Salaire Moyen (€/an)"],
              rec["Salaire brut original"],rec["Contrat"],rec["URL"],rec["Scraped at"]]
        for j,v in enumerate(vals,1):
            c=ws.cell(row=i,column=j,value=v)
            c.font=_fnt(); c.alignment=LA; c.border=_bdr()
            if i%2==0: c.fill=_fill(light)
        ws.row_dimensions[i].height=15
    ws.freeze_panes="A2"
    ws.auto_filter.ref=f"A1:{get_column_letter(len(cols))}1"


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
                c=ws.cell(row=row,column=j,value=v)
                c.font=_fnt(); c.alignment=CA; c.border=_bdr()
                if j in range(4,10): c.number_format='#,##0" €"'
                if row%2==0: c.fill=_fill(light)
            ws.row_dimensions[row].height=16; row+=1
    ws.freeze_panes="A2"
    ws.auto_filter.ref=f"A1:{get_column_letter(len(cols))}1"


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
    except Exception as e:
        log.warning(f"Boxplot {domain}: {e}"); cur+=20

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
            if png:
                ws.add_image(_xl_img(png,520,200),f"A{cur}")
                chart_rows=int(200/15)+2
        except Exception: chart_rows=4

        s=job_df["Salaire Moyen (€/an)"].dropna()
        stats=[
            ("Nb offres",   len(s)),
            ("Minimum",     f"{int(s.min()):,}€".replace(",", " ") if len(s) else "–"),
            ("P25",         f"{int(s.quantile(0.25)):,}€".replace(",", " ") if len(s) else "–"),
            ("Médiane",     f"{int(s.median()):,}€".replace(",", " ") if len(s) else "–"),
            ("Moyenne",     f"{int(s.mean()):,}€".replace(",", " ") if len(s) else "–"),
            ("P75",         f"{int(s.quantile(0.75)):,}€".replace(",", " ") if len(s) else "–"),
            ("Maximum",     f"{int(s.max()):,}€".replace(",", " ") if len(s) else "–"),
        ]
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
    for c,w in zip(["A","B","C","D"],[3,20,55,38]):
        ws.column_dimensions[c].width=w
    ws.merge_cells("B2:D2"); tc=ws["B2"]
    tc.value="Sources de données & Méthodologie"
    tc.font=_fnt(bold=True,size=13,color="FFFFFF"); tc.fill=_fill("37474F"); tc.alignment=CA
    ws.row_dimensions[2].height=28

    _hdr(ws,3,["Source","URL","Description"],"546E7A")
    all_src_info={
        "indeed":     ("Indeed.fr",    "https://fr.indeed.com",   "Meilleure couverture FR. Salaires affichés dans ~30-50% des offres selon le secteur."),
        "glassdoor":  ("Glassdoor.fr", "https://www.glassdoor.fr","Données déclaratives anonymes + estimations. Utile pour les postes sans salaire affiché."),
        "linkedin":   ("LinkedIn",     "https://www.linkedin.com","Large réseau pro. Salaires souvent estimés ou partiels."),
        "zip_recruiter":("ZipRecruiter","https://www.ziprecruiter.com","Source complémentaire, couverture internationale."),
    }
    r=4
    for src_key in sources_used:
        info=all_src_info.get(src_key.lower(), (src_key,"–","Source utilisée."))
        ws.cell(r,2,info[0]).font=_fnt(bold=True)
        ws.cell(r,3,info[1]).font=_fnt(color="1565C0")
        dc=ws.cell(r,4,info[2]); dc.font=_fnt()
        dc.alignment=Alignment(wrap_text=True,vertical="top")
        ws.row_dimensions[r].height=45; r+=1

    ws[f"B{r+1}"].value="Notes méthodologiques"
    ws[f"B{r+1}"].font=_fnt(bold=True,size=11,color="37474F")
    notes=[
        "• Scraping via python-jobspy (simule un vrai navigateur, contourne les protections 403).",
        "• Seules les offres avec un salaire explicite sont retenues.",
        "• Mensuel → annualisé ×12  ·  Horaire → annualisé ×1 820h (35h×52sem).",
        "• Filtres : salaire hors fourchette [MIN, MAX] écarté automatiquement.",
        "• Directive EU 2023/970 : affichage obligatoire du salaire avant juin 2026 → couverture croissante.",
        "• Tech/Finance 'col blanc' : < 25% des offres FR affichent un salaire (Indeed Hiring Lab 2025).",
    ]
    for i,note in enumerate(notes,r+2):
        c=ws.cell(i,2,note); c.font=_fnt(); ws.row_dimensions[i].height=18


def build_excel(df, selected_domains, sources_used, output_path,
                include_raw, include_stats, include_domain_sheets, include_sources):
    wb=Workbook(); wb.remove(wb.active)
    log.info("  → Dashboard");         _sheet_dashboard(wb,df)
    if include_raw:     log.info("  → Données brutes");    _sheet_raw(wb,df)
    if include_stats:   log.info("  → Stats par métier");  _sheet_stats(wb,df)
    if include_domain_sheets:
        for dom,info in selected_domains.items():
            log.info(f"  → Feuille {dom}");  _sheet_domain(wb,df,dom,info["jobs"])
    if include_sources: log.info("  → Sources");           _sheet_sources(wb,sources_used)
    wb.save(output_path)
    log.info(f"✅ Fichier sauvegardé : {output_path}")


# ══════════════════════════════════════════════════════════════════════════════
# ████████████████████████████████████████████████████████████████████████████
#
#                     ⚙️  ZONE DE CONFIGURATION
#              Tous les paramètres modifiables sont ici.
#
# ████████████████████████████████████████████████████████████████████████████
# ══════════════════════════════════════════════════════════════════════════════

def main():

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║                     📁  FICHIER DE SORTIE                          ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    OUTPUT_FILE_PREFIX = "salary_analysis"
    OUTPUT_DIR: Optional[str] = None      # None = dossier courant

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               🌐  SOURCES À UTILISER                               ║
    # ║                                                                     ║
    # ║  Valeurs possibles : "indeed", "glassdoor", "linkedin",            ║
    # ║                      "zip_recruiter", "google"                     ║
    # ║  ⚠ LinkedIn nécessite parfois un compte connecté.                  ║
    # ║  ⚠ Glassdoor peut nécessiter un compte selon les pays.             ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    #SOURCES = ["indeed", "glassdoor"]
    #SOURCES = ["linkedin"]                         # Indeed seulement (plus rapide)
    SOURCES = ["indeed", "linkedin"]  # Maximum de données

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               🌍  PARAMÈTRES DE LOCALISATION                       ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    COUNTRY = "France"    # Pays pour la recherche d'offres

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               🔍  PROFONDEUR DU SCRAPING                           ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    # Nombre d'offres à récupérer par requête (jobspy gère la pagination)
    MAX_RESULTS_PER_QUERY = 200   # augmenter pour plus de données (ex: 100, 200)

    # Nombre de variantes de requête à utiliser par métier
    MAX_QUERIES_PER_JOB = 5       # ex. "data analyst" + "analyste données"

    # Délai entre chaque appel jobspy (secondes) — respecte les serveurs
    DELAY_MIN = 2.0
    DELAY_MAX = 5.0

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║           📂  DOMAINES ET MÉTIERS À SCRAPER                        ║
    # ║                                                                     ║
    # ║  Option A — SCRAPE_ALL_DOMAINS = True  →  tout scraper             ║
    # ║  Option B — SCRAPE_ALL_DOMAINS = False →  choisir ci-dessous       ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    SCRAPE_ALL_DOMAINS = False

    # Domaines + métiers voulus. None = tous les métiers du domaine.
    # Commenter/décommenter les lignes pour activer/désactiver.
    SELECTED_DOMAINS = {

        "Data": [
            "Data Analyst",
            "Data Scientist",
            "Data Engineer",
            "ML / AI Engineer",
            "BI Developer",
            "Analytics Engineer",
             "Data Architect",
             "Data Manager",
             "Data Product Manager",
        ],

        "Finance": [
            "Quant Analyst",
            "Risk Analyst",
            "Contrôleur de Gestion",
            "Analyste Financier",
             "Trader",
             "Actuaire",
             "Compliance / AML",
             "Analyste Crédit",
        ],

        "Tech / IT": [
            "Développeur Backend",
            "DevOps / SRE",
            "Cloud Engineer",
            "Product Manager",
             "Développeur Frontend",
             "Développeur Fullstack",
             "Cybersécurité",
             "QA / Test Engineer",
        ],

        # "Conseil / Strategy": None,   # None = tous les métiers du domaine
    }

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               🔎  FILTRES SUR LES SALAIRES                        ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    SALARY_MIN_FILTER = 18_000   # €/an — offres en dessous écartées
    SALARY_MAX_FILTER = 350_000  # €/an — offres au-dessus écartées

    # ╔══════════════════════════════════════════════════════════════════════╗
    # ║               📊  FEUILLES À INCLURE DANS L'EXCEL                  ║
    # ╚══════════════════════════════════════════════════════════════════════╝

    INCLUDE_RAW_DATA_SHEET  = True   # Toutes les offres brutes
    INCLUDE_STATS_SHEET     = True   # Min / P25 / Médiane / Moyenne / P75 / Max
    INCLUDE_DOMAIN_SHEETS   = True   # Une feuille par domaine avec boxplots
    INCLUDE_SOURCES_SHEET   = True   # Méthodologie et sources

    # ══════════════════════════════════════════════════════════════════════
    # ▼▼▼  NE PAS MODIFIER EN DESSOUS DE CETTE LIGNE  ▼▼▼
    # ══════════════════════════════════════════════════════════════════════

    # Vérification de l'installation jobspy
    try:
        import jobspy  # noqa
    except ImportError:
        print("\n❌  python-jobspy n'est pas installé !")
        print("   Lancez : pip install python-jobspy\n")
        return

    # Construction du dict de domaines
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
        log.error("Aucun domaine valide. Vérifiez SELECTED_DOMAINS."); return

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

    records = run_scraping(
        selected_domains=domains_to_scrape,
        sources=SOURCES,
        max_results_per_query=MAX_RESULTS_PER_QUERY,
        max_queries_per_job=MAX_QUERIES_PER_JOB,
        country=COUNTRY,
        annual_min=SALARY_MIN_FILTER,
        annual_max=SALARY_MAX_FILTER,
        delay=(DELAY_MIN, DELAY_MAX),
    )

    if not records:
        print("\n⚠  Aucune donnée collectée.")
        print("   Conseils :")
        print("   → Vérifiez que python-jobspy est bien installé (pip install python-jobspy)")
        print("   → Essayez SOURCES = ['indeed'] seulement en premier")
        print("   → Augmentez MAX_RESULTS_PER_QUERY (ex: 100)")
        print("   → Vérifiez votre connexion internet\n")
        return

    df = pd.DataFrame(records)

    print(f"\n{'─'*60}")
    print(f"  {len(df)} offres avec salaire retenues")
    print(f"{'─'*60}")
    summary = df.groupby(["Domaine","Métier","Source"]).size().reset_index(name="n")
    print(summary.to_string(index=False))
    print()

    ts = datetime.now().strftime("%Y%m%d_%H%M")
    fname = f"{OUTPUT_FILE_PREFIX}_{ts}.xlsx"
    output_path = os.path.join(OUTPUT_DIR, fname) if OUTPUT_DIR else fname

    log.info("\nGénération du fichier Excel…")
    build_excel(
        df=df,
        selected_domains=domains_to_scrape,
        sources_used=SOURCES,
        output_path=output_path,
        include_raw=INCLUDE_RAW_DATA_SHEET,
        include_stats=INCLUDE_STATS_SHEET,
        include_domain_sheets=INCLUDE_DOMAIN_SHEETS,
        include_sources=INCLUDE_SOURCES_SHEET,
    )

    print(f"\n✅  Terminé !  →  {os.path.abspath(output_path)}\n")


if __name__ == "__main__":
    main()