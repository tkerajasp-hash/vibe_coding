from __future__ import annotations

import contextlib
import importlib.util
import io
import json
import threading
import traceback
import uuid
from datetime import datetime
from pathlib import Path
from typing import Any

from flask import Flask, jsonify, request, send_file


APP_TITLE = "Guide achat véhicules - Scraping"
BASE_DIR = Path(__file__).resolve().parent
SCRAPER_PATH = BASE_DIR / "leboncoin_guide_achat_vehicule.py"
OUTPUT_DIR = BASE_DIR / "sorties"
DEFAULT_EXCEL = OUTPUT_DIR / "tke_guide_achat_vehicule_leboncoin_detail.xlsx"

app = Flask(__name__)
jobs: dict[str, dict[str, Any]] = {}
jobs_lock = threading.Lock()


def load_scraper_module():
    spec = importlib.util.spec_from_file_location("leboncoin_guide_achat_vehicule", SCRAPER_PATH)
    if spec is None or spec.loader is None:
        raise RuntimeError(f"Impossible de charger le scraper : {SCRAPER_PATH}")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def default_models() -> list[dict[str, Any]]:
    module = load_scraper_module()
    return [dict(m) for m in module.MODELES_A_SCRAPER]


def normalize_bool(value: Any) -> bool:
    return value is True or str(value).lower() in {"1", "true", "yes", "on", "oui"}


def normalize_model(raw: dict[str, Any]) -> dict[str, Any]:
    def as_int(name: str, default: int = 0) -> int:
        value = raw.get(name, default)
        if value in (None, ""):
            return default
        return int(value)

    marque = str(raw.get("marque") or "").strip()
    modele = str(raw.get("modele") or "").strip()
    if not marque or not modele:
        raise ValueError("Chaque ligne modèle doit avoir une marque et un modèle.")

    return {
        "marque": marque,
        "modele": modele,
        "url_slug": str(raw.get("url_slug") or "").strip(),
        "energie": str(raw.get("energie") or "").strip(),
        "annee_min": as_int("annee_min", 2000),
        "annee_max": as_int("annee_max", datetime.now().year),
        "km_max": as_int("km_max", 0),
        "prix_max": as_int("prix_max", 0),
        "cote_ref": as_int("cote_ref", 0),
    }


def build_run_config(payload: dict[str, Any]) -> dict[str, Any]:
    excel = Path(str(payload.get("excel") or DEFAULT_EXCEL)).expanduser()
    if not excel.is_absolute():
        excel = BASE_DIR / excel

    models = [normalize_model(m) for m in payload.get("modeles", []) if isinstance(m, dict)]
    if not models and not normalize_bool(payload.get("from_excel")):
        raise ValueError("Ajoute au moins un modèle, ou active le mode 'Depuis Excel'.")

    visible = normalize_bool(payload.get("visible", True))
    headless = normalize_bool(payload.get("headless", False))
    if headless:
        visible = False

    return {
        "source": str(payload.get("source") or "leboncoin"),
        "excel": str(excel),
        "max_annonces": int(payload.get("max_annonces") or 30),
        "modeles_config": models,
        "owner_type": str(payload.get("owner_type") or "all"),
        "visible": visible,
        "headless": headless,
        "browser_path": str(payload.get("browser_path") or "").strip() or None,
        "dry_run": normalize_bool(payload.get("dry_run")),
        "from_excel": normalize_bool(payload.get("from_excel")),
    }


class JobLog(io.TextIOBase):
    def __init__(self, job_id: str):
        self.job_id = job_id
        self._buffer = ""

    def write(self, text: str) -> int:
        if not text:
            return 0
        with jobs_lock:
            job = jobs.get(self.job_id)
            if job is not None:
                self._buffer += text
                while "\n" in self._buffer:
                    line, self._buffer = self._buffer.split("\n", 1)
                    job["logs"].append(line)
                if len(job["logs"]) > 1200:
                    job["logs"] = job["logs"][-1200:]
        return len(text)

    def flush(self) -> None:
        with jobs_lock:
            job = jobs.get(self.job_id)
            if job is not None and self._buffer:
                job["logs"].append(self._buffer)
                self._buffer = ""


def run_job(job_id: str, config: dict[str, Any]) -> None:
    with jobs_lock:
        jobs[job_id]["status"] = "running"
        jobs[job_id]["started_at"] = datetime.now().isoformat(timespec="seconds")

    logger = JobLog(job_id)
    exit_code = 0
    try:
        module = load_scraper_module()
        with contextlib.redirect_stdout(logger), contextlib.redirect_stderr(logger):
            module.init_main(**config)
    except SystemExit as exc:
        exit_code = int(exc.code or 0) if isinstance(exc.code, int) else 1
    except Exception:
        exit_code = 1
        logger.write(traceback.format_exc())
    finally:
        logger.flush()
        excel_path = Path(config["excel"])
        html_path = excel_path.with_suffix(".html")
        csv_path = excel_path.with_suffix(".csv")
        with jobs_lock:
            jobs[job_id].update(
                {
                    "status": "success" if exit_code == 0 else "error",
                    "exit_code": exit_code,
                    "finished_at": datetime.now().isoformat(timespec="seconds"),
                    "excel_exists": excel_path.exists(),
                    "html_exists": html_path.exists(),
                    "csv_exists": csv_path.exists(),
                    "excel": str(excel_path),
                    "html": str(html_path),
                    "csv": str(csv_path),
                }
            )


@app.get("/")
def index():
    return HTML_PAGE


@app.get("/api/defaults")
def api_defaults():
    return jsonify(
        {
            "title": APP_TITLE,
            "excel": str(DEFAULT_EXCEL),
            "scraper": str(SCRAPER_PATH),
            "modeles": default_models(),
        }
    )


@app.post("/api/scrape")
def api_scrape():
    payload = request.get_json(force=True, silent=False)
    config = build_run_config(payload or {})
    job_id = str(uuid.uuid4())
    with jobs_lock:
        if any(j.get("status") == "running" for j in jobs.values()):
            return jsonify({"error": "Un scraping est déjà en cours."}), 409
        jobs[job_id] = {
            "id": job_id,
            "status": "queued",
            "created_at": datetime.now().isoformat(timespec="seconds"),
            "logs": [],
            "config": config,
        }
    thread = threading.Thread(target=run_job, args=(job_id, config), daemon=True)
    thread.start()
    return jsonify({"job_id": job_id})


@app.get("/api/jobs/<job_id>")
def api_job(job_id: str):
    with jobs_lock:
        job = jobs.get(job_id)
        if not job:
            return jsonify({"error": "Job introuvable."}), 404
        payload = dict(job)
        payload["logs"] = list(job["logs"])
    return jsonify(payload)


@app.get("/download/<job_id>/<kind>")
def download(job_id: str, kind: str):
    with jobs_lock:
        job = jobs.get(job_id)
        if not job:
            return jsonify({"error": "Job introuvable."}), 404
        if kind not in {"excel", "html", "csv"}:
            return jsonify({"error": "Type de fichier invalide."}), 400
        path = Path(job[kind])
    if not path.exists():
        return jsonify({"error": "Fichier introuvable."}), 404
    return send_file(path, as_attachment=True)


HTML_PAGE = r"""<!doctype html>
<html lang="fr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Guide achat vehicules - Scraping</title>
  <style>
    :root{--bg:#f5f7fb;--panel:#ffffff;--line:#d9e0ea;--text:#172033;--muted:#667085;--accent:#1769aa;--danger:#b42318;--ok:#067647}
    *{box-sizing:border-box}
    body{margin:0;background:var(--bg);color:var(--text);font:14px/1.45 Arial, sans-serif}
    header{padding:22px 28px;background:#102033;color:white}
    h1{margin:0;font-size:24px}
    header p{margin:5px 0 0;color:#cbd5e1}
    main{max-width:1280px;margin:0 auto;padding:22px}
    section{background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:18px;margin-bottom:16px}
    h2{font-size:17px;margin:0 0 14px}
    label{display:block;font-weight:700;font-size:12px;color:#344054;margin-bottom:5px}
    input,select{width:100%;border:1px solid #cbd5e1;border-radius:6px;padding:9px 10px;background:white;color:var(--text)}
    input[type=checkbox]{width:auto}
    .grid{display:grid;grid-template-columns:repeat(4,minmax(150px,1fr));gap:12px}
    .checks{display:flex;gap:18px;align-items:center;flex-wrap:wrap}
    .check{display:flex;gap:7px;align-items:center;font-weight:700;color:#344054}
    button{border:1px solid var(--accent);background:var(--accent);color:white;border-radius:6px;padding:9px 13px;font-weight:700;cursor:pointer}
    button.secondary{background:white;color:var(--accent)}
    button.danger{background:white;color:var(--danger);border-color:#fecdca}
    button:disabled{opacity:.55;cursor:not-allowed}
    table{width:100%;border-collapse:collapse}
    th,td{border-bottom:1px solid var(--line);padding:8px 6px;text-align:left;vertical-align:top}
    th{font-size:12px;color:#475467;background:#f8fafc}
    td input,td select{min-width:105px}
    .actions{display:flex;gap:10px;align-items:center;flex-wrap:wrap}
    .status{font-weight:800}
    .status.running{color:#b54708}.status.success{color:var(--ok)}.status.error{color:var(--danger)}
    pre{height:360px;overflow:auto;background:#101828;color:#e4e7ec;padding:14px;border-radius:8px;white-space:pre-wrap}
    .muted{color:var(--muted)}
    .links a{display:inline-block;margin-right:12px;color:var(--accent);font-weight:700;text-decoration:none}
    @media(max-width:900px){.grid{grid-template-columns:1fr 1fr}main{padding:12px}section{padding:14px}table{font-size:12px;display:block;overflow-x:auto}}
  </style>
</head>
<body>
  <header>
    <h1>Guide achat vehicules - Scraping</h1>
    <p>Interface HTML locale pour configurer et lancer le scraper Leboncoin.</p>
  </header>
  <main>
    <section>
      <h2>Parametres generaux</h2>
      <div class="grid">
        <div><label>Source</label><select id="source"><option value="leboncoin">Leboncoin</option><option value="lacentrale">La Centrale</option></select></div>
        <div><label>Fichier Excel de sortie (.csv/.html au meme endroit)</label><input id="excel" type="text"></div>
        <div><label>Max annonces / modele</label><input id="max_annonces" type="number" min="1" value="30"></div>
        <div><label>Type vendeur Leboncoin</label><select id="owner_type"><option value="all">Tous</option><option value="private">Particuliers</option><option value="pro">Professionnels</option></select></div>
        <div><label>Chemin Brave/Chrome optionnel</label><input id="browser_path" type="text" placeholder="/Applications/Brave Browser.app/..."></div>
      </div>
      <div class="checks" style="margin-top:14px">
        <label class="check"><input id="visible" type="checkbox" checked> Navigateur visible</label>
        <label class="check"><input id="headless" type="checkbox"> Forcer invisible</label>
        <label class="check"><input id="dry_run" type="checkbox"> Test sans ecrire Excel</label>
        <label class="check"><input id="from_excel" type="checkbox"> Regenerer depuis Excel sans scraper</label>
      </div>
    </section>

    <section>
      <div class="actions" style="justify-content:space-between;margin-bottom:12px">
        <h2 style="margin:0">Modeles a scraper</h2>
        <div class="actions">
          <button class="secondary" type="button" onclick="addModel()">Ajouter un modele</button>
          <button class="secondary" type="button" onclick="loadDefaults()">Recharger les modeles par defaut</button>
        </div>
      </div>
      <table>
        <thead><tr><th>Marque</th><th>Modele</th><th>Energie</th><th>Annee min</th><th>Annee max</th><th>Km max</th><th>Prix max</th><th>Cote ref</th><th></th></tr></thead>
        <tbody id="models"></tbody>
      </table>
      <p class="muted">Energie : vide = toutes, 2 = essence, 3 = hybride, 4 = diesel, 5 = electrique.</p>
    </section>

    <section>
      <div class="actions">
        <button id="run" type="button" onclick="startScrape()">Lancer le scraping</button>
        <span>Statut : <span id="status" class="status">pret</span></span>
      </div>
      <div id="links" class="links" style="margin-top:10px"></div>
      <pre id="logs"></pre>
    </section>
  </main>

<script>

let currentJob=null, pollTimer=null;

function modelRow(m={}){
  const tr=document.createElement('tr');
  tr.innerHTML=`
    <td><input data-k="marque" value="${esc(m.marque||'')}"></td>
    <td><input data-k="modele" value="${esc(m.modele||'')}"></td>
    <td><select data-k="energie">
      ${opt('', 'Toutes', m.energie)}${opt('2','Essence',m.energie)}${opt('3','Hybride',m.energie)}${opt('4','Diesel',m.energie)}${opt('5','Electrique',m.energie)}
    </select></td>
    <td><input data-k="annee_min" type="number" value="${m.annee_min||2022}"></td>
    <td><input data-k="annee_max" type="number" value="${m.annee_max||new Date().getFullYear()}"></td>
    <td><input data-k="km_max" type="number" value="${m.km_max||200000}"></td>
    <td><input data-k="prix_max" type="number" value="${m.prix_max||40000}"></td>
    <td><input data-k="cote_ref" type="number" value="${m.cote_ref||0}"></td>
    <td><button class="danger" type="button" onclick="this.closest('tr').remove()">Supprimer</button></td>`;
  return tr;
}
function opt(v,l,cur){return `<option value="${v}" ${String(cur||'')===v?'selected':''}>${l}</option>`}
function esc(v){return String(v).replace(/[&<>"']/g,s=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[s]))}
function addModel(m={}){document.getElementById('models').appendChild(modelRow(m))}

async function loadDefaults(){
  const r=await fetch('/api/defaults');
  const d=await r.json();
  document.getElementById('excel').value=d.excel;
  const body=document.getElementById('models');
  body.innerHTML='';
  d.modeles.forEach(addModel);
}

function collect(){
  const modeles=[...document.querySelectorAll('#models tr')].map(tr=>{
    const o={};
    tr.querySelectorAll('[data-k]').forEach(el=>o[el.dataset.k]=el.value);
    return o;
  });
  return {
    source:document.getElementById('source').value,
    excel:document.getElementById('excel').value,
    max_annonces:Number(document.getElementById('max_annonces').value||30),
    owner_type:document.getElementById('owner_type').value,
    browser_path:document.getElementById('browser_path').value,
    visible:document.getElementById('visible').checked,
    headless:document.getElementById('headless').checked,
    dry_run:document.getElementById('dry_run').checked,
    from_excel:document.getElementById('from_excel').checked,
    modeles
  };
}

async function startScrape(){
  document.getElementById('run').disabled=true;
  document.getElementById('logs').textContent='';
  document.getElementById('links').innerHTML='';
  setStatus('queued');
  try{
    const r=await fetch('/api/scrape',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(collect())});
    const d=await r.json();
    if(!r.ok) throw new Error(d.error||'Erreur lancement');
    currentJob=d.job_id;
    pollTimer=setInterval(poll,1000);
    poll();
  }catch(e){
    setStatus('error');
    document.getElementById('logs').textContent=e.message;
    document.getElementById('run').disabled=false;
  }
}

async function poll(){
  if(!currentJob)return;
  const r=await fetch('/api/jobs/'+currentJob);
  const j=await r.json();
  setStatus(j.status);
  document.getElementById('logs').textContent=(j.logs||[]).join('\n');
  const pre=document.getElementById('logs');
  pre.scrollTop=pre.scrollHeight;
  if(j.status==='success'||j.status==='error'){
    clearInterval(pollTimer);
    document.getElementById('run').disabled=false;
    let html='';
    if(j.excel_exists) html+=`<a href="/download/${currentJob}/excel">Telecharger Excel</a>`;
    if(j.csv_exists) html+=`<a href="/download/${currentJob}/csv">Telecharger CSV</a>`;
    if(j.html_exists) html+=`<a href="/download/${currentJob}/html">Telecharger dashboard HTML</a>`;
    document.getElementById('links').innerHTML=html;
  }
}
function setStatus(s){
  const el=document.getElementById('status');
  el.textContent=s;
  el.className='status '+s;
}
loadDefaults();
</script>
</body>
</html>
"""


if __name__ == "__main__":
    app.run(debug=False, host="127.0.0.1", port=8050, threaded=True)
