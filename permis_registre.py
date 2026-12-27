"""Page « Registre des permis de travail » : tous les permis du dossier PTW, avec les RFI qui les utilisent.
Le super admin peut modifier un permis : le PDF est refait avec le même n° (même modèle Word), l'ancienne
version est gardée dans le sous-dossier « anciennes versions » du dossier des permis.
"""
import datetime as dt
import json

import chemins
import os
import re
import shutil

from flask import jsonify, render_template_string, request

import auth
import ptw
import reseau

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DETAILS_PATH = os.path.join(APP_DIR, "ptw_details.json")
BACKUP_DIR = "anciennes versions"
D = r"(\d{1,2}/\d{1,2}/\d{4})"
H = r"(\d{1,2}\s*h\s*\d{0,2})"
# texte cherché sur la page pour trouver la case de chaque activité (« Entrée à l'espace confiné » est sur 3 lignes)
ACT_SEARCH = {"Travaux à chaud": "Travaux à chaud", "Travail en hauteur": "Travail en hauteur",
              "Travail électriques": "Travail électriques", "Excavations": "Excavations",
              "Radiographie": "Radiographie", "A froid": "A froid", "Opérations de levage": "Opérations de levage",
              "Entrée à l’espace confiné": "confiné"}
FIELDS = ("societe", "demande_par", "date_demande", "zone", "heure_debut", "date_debut", "heure_fin", "date_fin",
          "precautions", "date_autorisation", "heure_autorisation", "societe_autorisation", "societe_validation")


# ---------------------------------------------------------------- lecture d'un permis PDF
def lire_texte(t):
    """Champs du permis lus dans le texte du PDF (même modèle Word pour tous les permis)."""
    t = t.replace("\r", "")
    g = lambda rx: (lambda m: " ".join(m.group(1).split()) if m else "")(re.search(rx, t, re.S))
    v = {k: "" for k in FIELDS}
    v["societe"] = g(r"Demandeuse\s*:\s*(.*?)\s*Demandé par")
    v["demande_par"] = g(r"Demandé par\s*:\s*(.*?)\s*Date\b")
    v["date_demande"] = g(r"Demandé par\s*:.*?Date\s*:?\s*" + D + r"\s*\n?\s*Zone")
    v["zone"] = g(r"Zone de l.installation\s*:\s*(.*?)\s*Le permis est demandé")
    m = re.search(H + r"\s+" + D + r"\s+" + H + r"\s+" + D, t)
    if m:
        v["heure_debut"], v["date_debut"], v["heure_fin"], v["date_fin"] = ["".join(x.split()) for x in m.groups()]
    m = re.search(r"exhaustive\)\.?\s*\n(.*?)\n\s*C\.\s*Autorisation", t, re.S)
    lines = []
    for ln in (m.group(1).split("\n") if m else []):
        ln = ln.strip()
        if ln and (ln.startswith("-") or not lines):
            lines.append(ln)
        elif ln:
            lines[-1] += " " + ln  # ligne coupée par la largeur de la case
    v["precautions"] = "\n".join(lines)

    def sec(a, b):
        m = re.search(a + r"(.*?)" + b, t, re.S)
        return m.group(1) if m else ""
    m = re.search(D + r"\s+" + H + r"\s+([^\n]*)", sec(r"C\.\s*Autorisation", r"D\.\s*Acceptation"))
    if m:
        v["date_autorisation"], v["heure_autorisation"], v["societe_autorisation"] = m.group(1), "".join(m.group(2).split()), m.group(3).strip()
    else:
        m = re.search(H + r"\s+([^\n]+)", sec(r"C\.\s*Autorisation", r"D\.\s*Acceptation"))
        if m:
            v["heure_autorisation"], v["societe_autorisation"] = "".join(m.group(1).split()), m.group(2).strip()
    m = re.search(H + r"\s+([^\n]+)", sec(r"E\.\s*Validation", r"F\.\s*Finalisation"))
    if m:
        v["societe_validation"] = m.group(2).strip()
    return v


def activites_surlignees(path):
    """Activités dont la case est surlignée en orange sur la page 1 du PDF."""
    import pypdfium2 as pdfium
    pdf = pdfium.PdfDocument(path)
    try:
        page = pdf[0]
        s = 2.0
        img = page.render(scale=s).to_pil().convert("RGB")
        tp = page.get_textpage()
        ph = page.get_height()
        out = []
        for act, word in ACT_SEARCH.items():
            hit = tp.search(word, match_case=False).get_next()
            if not hit:
                continue
            boxes = [tp.get_charbox(k) for k in range(hit[0], hit[0] + hit[1])]
            x0 = max(int(min(b[0] for b in boxes) * s) - 6, 0)
            x1 = min(int(max(b[2] for b in boxes) * s) + 6, img.width)
            y0 = max(int((ph - max(b[3] for b in boxes)) * s) - 4, 0)
            y1 = min(int((ph - min(b[1] for b in boxes)) * s) + 4, img.height)
            crop = img.crop((x0, y0, x1, y1))
            px = list(crop.get_flattened_data() if hasattr(crop, "get_flattened_data") else crop.getdata())
            orange = sum(1 for (r, g, b) in px if r > 200 and 150 < g < 225 and b < 90)  # FFC000
            if px and orange / len(px) > 0.15:
                out.append(act)
        return out
    finally:
        pdf.close()


def type_precautions(txt):
    n = lambda s: re.sub(r"[\s-]+", " ", s or "").strip().lower()
    for k, lines in ptw.PRECAUTIONS.items():
        if n(txt) == n("\n".join(lines)):
            return k
    return "personnalisées" if (txt or "").strip() else ""


def details_all(folder):
    """Champs de chaque permis (cache par date de modification du PDF)."""
    import pypdf
    try:
        with open(DETAILS_PATH, encoding="utf-8") as f:
            cache = json.load(f)
    except (OSError, ValueError):
        cache = {}
    out, changed = [], False
    for p in ptw.existing_permits(folder):
        key = chemins.relatif(p["path"])  # relatif au dossier du générateur : le cache suit le dossier
        ent = cache.get(key) or cache.pop(p["path"], None)
        if not ent or ent.get("mtime") != p["mtime"]:
            try:
                t = "\n".join((pg.extract_text() or "") for pg in pypdf.PdfReader(p["path"]).pages[:1])
                ent = {"mtime": p["mtime"], **lire_texte(t), "lisible": True}
            except Exception:
                ent = {"mtime": p["mtime"], **{k: "" for k in FIELDS}, "lisible": False}
            changed = True
        if cache.get(key) is not ent:
            cache[key] = ent
            changed = True
        out.append({**p, **{k: v for k, v in ent.items() if k != "mtime"}})
    if changed:
        tmp = DETAILS_PATH + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
        os.replace(tmp, DETAILS_PATH)
    return out


def rfis_par_permis():
    """« 197/2026 » -> RFI créés par le générateur avec ce permis (journal des actions)."""
    out = {}
    try:
        with open(auth.JOURNAL_PATH, encoding="utf-8-sig") as f:
            lines = f.read().splitlines()
    except OSError:
        return out
    for ln in lines:
        parts = ln.split(";", 4)
        if len(parts) == 5 and parts[3] == "RFI créé":
            m = re.search(r"\|\s*permis\s+(\d+/\d{4})", parts[4])
            if m:
                rfi = parts[4].strip('"').split("|")[0].strip()
                lst = out.setdefault(m.group(1), [])
                if rfi not in lst:
                    lst.append(rfi)
    return out


def _date(s, champ):
    try:
        return dt.datetime.strptime(s, "%Y-%m-%d").date()
    except (TypeError, ValueError):
        raise ValueError(f"{champ} invalide")


def rewrite_permit(load_config, path, num, year, v):
    """Refait le PDF (et le Word) du permis au même endroit ; l'ancienne version est copiée avant."""
    folder, template = ptw.ptw_config(load_config)
    base = os.path.splitext(os.path.basename(path))[0]
    word_dir = os.path.join(folder, "word")
    keep = os.path.join(folder, BACKUP_DIR)
    os.makedirs(word_dir, exist_ok=True)
    os.makedirs(keep, exist_ok=True)
    stamp = dt.datetime.now().strftime("%d-%m-%Y %Hh%M")
    saved = os.path.join(keep, f"{base} (avant modif du {stamp}).pdf")
    shutil.copy2(path, saved)
    docx_path = os.path.join(word_dir, base + ".docx")
    if os.path.exists(docx_path):
        shutil.copy2(docx_path, os.path.join(keep, f"{base} (avant modif du {stamp}).docx"))
    tmp_docx = os.path.join(word_dir, base + " (modif en cours).docx")
    tmp_pdf = os.path.join(word_dir, base + " (modif en cours).pdf")
    try:
        ptw.fill_docx(template, tmp_docx, {**v, "num": num, "year": year})
        ptw.docx_to_pdf(tmp_docx, tmp_pdf)
        os.replace(tmp_pdf, path)       # le PDF n'est remplacé qu'une fois le nouveau réussi
        os.replace(tmp_docx, docx_path)
    finally:
        for p in (tmp_docx, tmp_pdf):
            if os.path.exists(p):
                os.remove(p)
    return saved


# ---------------------------------------------------------------- routes
def register(app, load_config):

    def permis(path):
        """Le permis demandé, seulement s'il est bien dans le dossier des permis."""
        folder, _ = ptw.ptw_config(load_config)
        want = os.path.normcase(os.path.abspath(path or ""))
        return next((p for p in ptw.existing_permits(folder) if os.path.normcase(os.path.abspath(p["path"])) == want), None)

    @app.route("/permis")
    def permis_registre_page():
        return render_template_string(PAGE)

    @app.route("/api/permis/liste")
    def api_permis_liste():
        folder, _ = ptw.ptw_config(load_config)
        rfis = rfis_par_permis()
        word_dir = os.path.join(folder, "word")
        out = []
        for p in details_all(folder):
            base = os.path.splitext(p["name"])[0]
            out.append({k: p[k] for k in ("num", "year", "name", "path", "mtime", "lisible") + FIELDS}
                       | {"type": type_precautions(p["precautions"]), "rfis": rfis.get(f"{p['num']}/{p['year']}", []),
                          "script": os.path.exists(os.path.join(word_dir, base + ".docx"))})
        return jsonify({"permis": out, "dossier": folder, "admin": auth.is_admin(), "zones": ptw.ZONES,
                        "precautions": {k: "\n".join(v) for k, v in ptw.PRECAUTIONS.items()}, "activites": ptw.ACTIVITES})

    @app.route("/api/permis/detail")
    def api_permis_detail():
        p = permis(request.args.get("path"))
        if not p:
            return jsonify({"error": "Permis introuvable dans le dossier des permis."}), 404
        folder, _ = ptw.ptw_config(load_config)
        d = next((x for x in details_all(folder) if x["path"] == p["path"]), p)
        try:
            acts = activites_surlignees(p["path"])
        except Exception:
            acts = []
        base = os.path.splitext(p["name"])[0]
        keep = os.path.join(folder, BACKUP_DIR)
        anciennes = sorted((os.path.join(keep, f) for f in os.listdir(keep) if f.startswith(base + " (avant modif"))
                           if os.path.isdir(keep) else [], key=os.path.getmtime, reverse=True)
        return jsonify({**{k: d.get(k, "") for k in FIELDS}, "num": p["num"], "year": p["year"], "name": p["name"],
                        "path": p["path"], "mtime": p["mtime"], "activites": acts,
                        "anciennes": [{"path": a, "name": os.path.basename(a)} for a in anciennes]})

    @app.route("/api/permis/modifier", methods=["POST"])
    def api_permis_modifier():
        if not auth.is_admin():
            return jsonify({"error": "Seul le super admin peut modifier un permis."}), 403
        d = request.get_json() or {}
        p = permis(d.get("path"))
        if not p:
            return jsonify({"error": "Permis introuvable dans le dossier des permis."}), 404
        if abs(p["mtime"] - float(d.get("mtime") or 0)) > 1:
            return jsonify({"error": "Ce permis a été modifié entre-temps : rouvrez-le avant d'enregistrer."}), 409
        txt = lambda k, n=200: " ".join(str(d.get(k) or "").split())[:n]
        try:
            start, end = _date(d.get("date_debut"), "Date de début"), _date(d.get("date_fin"), "Date de fin")
            dem = _date(d.get("date_demande"), "Date de la demande")
            aut = _date(d.get("date_autorisation"), "Date d'autorisation")
        except ValueError as e:
            return jsonify({"error": str(e)}), 400
        if end < start:
            return jsonify({"error": "La date de fin est avant la date de début."}), 400
        if (end - start).days > 7:
            return jsonify({"error": "Un permis est limité à 1 semaine maximum."}), 400
        if not txt("zone"):
            return jsonify({"error": "La zone est obligatoire."}), 400
        f = lambda x: x.strftime("%d/%m/%Y")
        v = {"societe": txt("societe", 80), "demande_par": txt("demande_par", 80), "date_demande": f(dem),
             "zone": txt("zone", 300), "heure_debut": txt("heure_debut", 10), "date_debut": f(start),
             "heure_fin": txt("heure_fin", 10), "date_fin": f(end),
             "precautions": "\n".join(l.rstrip() for l in str(d.get("precautions") or "").strip().splitlines())[:3000],
             "date_autorisation": f(aut), "heure_autorisation": txt("heure_autorisation", 10),
             "societe_autorisation": txt("societe_autorisation", 80), "societe_validation": txt("societe_validation", 80),
             "activites": [a for a in d.get("activites") or [] if a in ptw.ACTIVITES]}
        try:
            with reseau.LOCK:  # Word partagé avec la création des RFI et des permis
                saved = rewrite_permit(load_config, p["path"], p["num"], p["year"], v)
        except Exception as e:
            return jsonify({"error": f"Permis non modifié (l'ancien PDF est intact) : {e}"}), 500
        avant = {k: d.get("avant", {}).get(k, "") for k in FIELDS}
        chg = [k for k in FIELDS if k != "precautions" and str(avant.get(k) or "") != str(v[k])]
        if (avant.get("precautions") or "").split() != v["precautions"].split():
            chg.append("precautions")
        auth.log_action("permis modifié", f"{p['num']}/{p['year']} ({p['name']}) : " + (", ".join(chg) or "aucun champ changé")
                        + f" | ancienne version : {os.path.basename(saved)}")
        res = {"ok": True, "path": p["path"], "name": p["name"], "ancienne": saved}
        if d.get("ouvrir"):
            reseau.open_after(p["path"], res)
        return jsonify(res)


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Registre des permis de travail</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:10px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header a{color:#cfd6e4;text-decoration:none;border:1px solid #485166;border-radius:6px;padding:6px 10px}
main{max-width:1500px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 18px}
.filters{display:flex;gap:10px;flex-wrap:wrap;align-items:end;margin-bottom:10px}
.filters label,.f label{display:block;font-size:11.5px;color:var(--mut);font-weight:600;text-transform:uppercase;letter-spacing:.03em;margin-bottom:3px}
input,select,textarea{padding:7px 9px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff;color:inherit}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:8px 13px;font:inherit;font-weight:600;cursor:pointer}.btn:disabled{opacity:.5}
.btn.sec{background:#e8edf5;color:var(--ink)}.btn.s{padding:3px 9px;font-size:12px}
.small{font-size:12px;color:var(--mut)}
.stats{display:flex;gap:18px;flex-wrap:wrap;font-size:13px;color:var(--mut);margin-bottom:10px}.stats b{color:var(--ink)}
.wrap{overflow:auto;max-height:calc(100vh - 250px);border:1px solid var(--line);border-radius:8px}
table{width:100%;border-collapse:collapse;font-size:12.8px}
th{position:sticky;top:0;background:#f6f8fb;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:8px 6px;border-bottom:2px solid var(--line);white-space:nowrap;z-index:1}
td{padding:6px;border-bottom:1px solid var(--line);vertical-align:top}
td.n{white-space:nowrap;font-weight:600}td.d{white-space:nowrap;color:var(--mut)}
tr.encours td{background:#eef7f1}
.tag{display:inline-block;border-radius:4px;padding:0 6px;font-size:11.5px;font-weight:600;background:#eef3fb;color:#1d3f75;margin:1px 3px 1px 0}
.tag.w{background:#fff4e5;color:var(--warn)}
#dlg{position:fixed;inset:0;background:rgba(20,24,33,.45);display:none;align-items:flex-start;justify-content:center;padding:24px 12px;overflow:auto;z-index:30}
#dlg .box{background:#fff;border-radius:12px;max-width:820px;width:100%;padding:18px 20px}
#dlg h2{font-size:17px;margin:0 0 2px}
.grid{display:grid;gap:10px;margin-top:10px}.g2{grid-template-columns:1fr 1fr}.g3{grid-template-columns:1fr 1fr 1fr}.g4{grid-template-columns:repeat(4,1fr)}
@media(max-width:700px){.g2,.g3,.g4{grid-template-columns:1fr}}
.f input,.f select,.f textarea{width:100%}
.acts{display:flex;flex-wrap:wrap;gap:6px 16px;margin-top:4px}.acts label{display:flex;gap:6px;align-items:center;font-size:13px;text-transform:none;color:var(--ink);font-weight:400;letter-spacing:0}.acts input{width:auto}
.errm{color:var(--err);margin-top:8px;white-space:pre-line}.wbox{background:#fff4e5;color:var(--warn);border-radius:6px;padding:7px 10px;margin-top:10px;font-size:12.5px}
a.l{color:var(--acc);cursor:pointer;text-decoration:none}
</style></head><body>
<header><h1>Registre des permis de travail</h1><span class="small" id="dos" style="color:#aab3c5"></span><span class="sp"></span>
<a href="/">Générateur RFI</a><a href="/registre">Registre RFI</a><a href="/permis-rfi">Permis d'un RFI</a><a href="/ptw">Nouveau permis manuel</a><a href="/logout">Déconnexion</a></header>
<main><div class="card">
 <div class="filters">
  <div style="flex:1;min-width:220px"><label>Recherche</label><input id="q" placeholder="n°, zone, société, RFI…" style="width:100%"></div>
  <div><label>Année</label><select id="fY"><option value="">Toutes</option></select></div>
  <div><label>Valable le</label><input id="fJour" type="date" title="permis dont la période couvre ce jour"></div>
  <div><label>Précautions</label><select id="fT"><option value="">Toutes</option></select></div>
  <button class="btn sec" onclick="resetF()">Effacer</button><button class="btn sec" onclick="load()">Actualiser</button>
 </div>
 <div class="stats" id="stats"></div>
 <div class="wrap"><table><thead><tr><th>N°</th><th>Période</th><th>Zone de l'installation</th><th>Demandeur</th><th>Précautions</th><th>RFI créés avec ce permis</th><th></th></tr></thead>
 <tbody id="tb"><tr><td colspan="7" class="small">Lecture des permis… (la première fois, environ 30 secondes)</td></tr></tbody></table></div>
</div></main>
<div id="dlg" onclick="if(event.target===this)fermer()"><div class="box">
 <h2 id="eTitle"></h2><div class="small" id="eSub"></div>
 <div class="grid g2"><div class="f"><label>Société demandeuse</label><input id="societe"></div><div class="f"><label>Demandé par</label><input id="demande_par"></div></div>
 <div class="f" style="margin-top:10px"><label>Zone de l'installation</label><input id="zone" list="zones"><datalist id="zones"></datalist></div>
 <div class="grid g4"><div class="f"><label>Date début</label><input id="date_debut" type="date"></div><div class="f"><label>Heure début</label><input id="heure_debut"></div>
  <div class="f"><label>Date fin (max 1 sem.)</label><input id="date_fin" type="date"></div><div class="f"><label>Heure fin</label><input id="heure_fin"></div></div>
 <div class="f" style="margin-top:10px"><label>Activités à haut risque (case surlignée)</label><div class="acts" id="acts"></div></div>
 <div class="f" style="margin-top:10px"><label>Précautions</label><select id="precType" style="margin-bottom:6px"><option value="">— remplacer par une liste type —</option></select><textarea id="precautions" rows="6"></textarea></div>
 <div class="grid g3"><div class="f"><label>Date de la demande</label><input id="date_demande" type="date"></div><div class="f"><label>Date autorisation / validation</label><input id="date_autorisation" type="date"></div><div class="f"><label>Heure autorisation</label><input id="heure_autorisation"></div></div>
 <div class="grid g2"><div class="f"><label>Société autorisation (C)</label><input id="societe_autorisation"></div><div class="f"><label>Société validation (E)</label><input id="societe_validation"></div></div>
 <div id="eWarn"></div><div class="errm" id="eErr"></div>
 <div style="display:flex;gap:8px;justify-content:flex-end;align-items:center;margin-top:14px;flex-wrap:wrap">
  <label class="small" style="display:flex;gap:6px;align-items:center;margin-right:auto"><input type="checkbox" id="ouvrir" checked style="width:auto"> Ouvrir le PDF après</label>
  <button class="btn sec" onclick="fermer()">Annuler</button><button class="btn" id="eOk" onclick="enregistrer()">Enregistrer et refaire le PDF</button></div>
</div></div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login?next=/permis';throw new Error('Session expirée')}
  const j=await r.json();if(!r.ok)throw Object.assign(new Error(j.error||r.status),{status:r.status});return j};
const post=(u,b)=>api(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});
const op=p=>post('/api/ptw/open',{path:p}).then(r=>{if(r&&r.url)window.open(r.url,'_blank')}).catch(e=>alert(e.message));
const iso=d=>{const m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(d||'');return m?`${m[3]}-${m[2].padStart(2,'0')}-${m[1].padStart(2,'0')}`:''};
const auj=()=>{const d=new Date();return new Date(d.getTime()-d.getTimezoneOffset()*6e4).toISOString().slice(0,10)};
let L=null,P=[],ED=null;
const FIELDS=['societe','demande_par','date_demande','zone','heure_debut','date_debut','heure_fin','date_fin','precautions','date_autorisation','heure_autorisation','societe_autorisation','societe_validation'];
async function load(){
  try{L=await api('/api/permis/liste')}catch(e){$('tb').innerHTML=`<tr><td colspan="7" class="msg err">${esc(e.message)}</td></tr>`;return}
  P=L.permis.map(p=>({...p,d1:iso(p.date_debut),d2:iso(p.date_fin),txt:`${p.num}/${p.year} ${p.name} ${p.zone} ${p.societe} ${p.demande_par} ${p.rfis.join(' ')}`.toLowerCase()}));
  $('dos').textContent='Dossier : '+L.dossier;
  const opt=(id,vals)=>{const c=$(id).value;$(id).innerHTML=$(id).options[0].outerHTML+vals.map(v=>`<option>${esc(v)}</option>`).join('');$(id).value=c};
  opt('fY',[...new Set(P.map(p=>p.year))].sort().reverse());opt('fT',[...new Set(P.map(p=>p.type||'non lues'))].sort());
  $('zones').innerHTML=L.zones.map(z=>`<option value="${esc(z)}">`).join('');
  $('acts').innerHTML=L.activites.map(a=>`<label><input type="checkbox" value="${esc(a)}"> ${esc(a)}</label>`).join('');
  $('precType').innerHTML='<option value="">— remplacer par une liste type —</option>'+Object.keys(L.precautions).map(k=>`<option>${esc(k)}</option>`).join('');
  render();
}
function render(){
  const q=$('q').value.trim().toLowerCase().split(/\s+/).filter(Boolean),y=$('fY').value,j=$('fJour').value,t=$('fT').value,today=auj();
  const rows=P.filter(p=>(!y||String(p.year)===y)&&(!t||(p.type||'non lues')===t)&&(!j||(p.d1&&p.d2&&p.d1<=j&&j<=p.d2))&&q.every(w=>p.txt.includes(w)))
    .sort((a,b)=>b.year-a.year||b.num-a.num||a.name.localeCompare(b.name));
  const enc=rows.filter(p=>p.d1&&p.d2&&p.d1<=today&&today<=p.d2).length;
  $('stats').innerHTML=`<span><b>${rows.length}</b> permis affiché(s) sur ${P.length}</span><span><b style="color:var(--ok)">${enc}</b> valable(s) aujourd'hui</span><span><b>${rows.filter(p=>p.rfis.length).length}</b> utilisé(s) par des RFI du générateur</span>${L.admin?'<span>Vous êtes super admin : bouton ✎ pour modifier un permis.</span>':''}`;
  $('tb').innerHTML=rows.map(p=>`<tr class="${p.d1&&p.d2&&p.d1<=today&&today<=p.d2?'encours':''}">
    <td class="n"><a class="l" title="${esc(p.name)}" onclick='op(${JSON.stringify(p.path)})'>${p.num}/${p.year}</a>${p.name.replace(/\.pdf$/i,'').replace(/^(PTW\s*)?\d+\s*-\s*\d{4}\s*/i,'').trim()?`<div class="small" style="font-weight:400">${esc(p.name.replace(/\.pdf$/i,'').replace(/^(PTW\s*)?\d+\s*-\s*\d{4}\s*/i,'').trim())}</div>`:''}</td>
    <td class="d">${p.date_debut?`${esc(p.date_debut)} → ${esc(p.date_fin)}`:'<span class="tag w">sans dates</span>'}${p.heure_debut?`<div class="small">${esc(p.heure_debut)} – ${esc(p.heure_fin)}</div>`:''}</td>
    <td>${esc(p.zone)||'<span class="small">—</span>'}</td>
    <td class="d">${esc(p.societe)}${p.demande_par?`<div class="small">${esc(p.demande_par)}</div>`:''}</td>
    <td>${p.type?`<span class="tag${p.type==='personnalisées'?' w':''}">${esc(p.type)}</span>`:'<span class="small">—</span>'}</td>
    <td class="small">${p.rfis.map(r=>`<div>${esc(r)}</div>`).join('')}</td>
    <td style="white-space:nowrap"><button class="btn sec s" onclick='op(${JSON.stringify(p.path)})'>PDF</button>${L.admin?` <button class="btn s" title="Modifier ce permis (super admin)" onclick='modifier(${JSON.stringify(p.path)})'>✎ Modifier</button>`:''}</td></tr>`).join('')
    ||'<tr><td colspan="7" class="small">Aucun permis ne correspond.</td></tr>';
}
async function modifier(path){
  $('eErr').textContent='';$('eWarn').innerHTML='';$('eOk').disabled=true;
  $('eTitle').textContent='Lecture du permis…';$('eSub').textContent='';$('dlg').style.display='flex';
  try{ED=await api('/api/permis/detail?path='+encodeURIComponent(path))}catch(e){$('eErr').textContent=e.message;return}
  const p=P.find(x=>x.path===path)||{rfis:[]};
  $('eTitle').textContent=`Modifier le permis ${ED.num}/${ED.year}`;
  $('eSub').innerHTML=`${esc(ED.name)} · le n° ne change pas. L'ancienne version est gardée dans « anciennes versions ».${ED.anciennes.length?` Déjà modifié ${ED.anciennes.length} fois : <a class="l" onclick='op(${JSON.stringify(ED.anciennes[0].path)})'>version précédente</a>.`:''}`;
  for(const k of FIELDS){const el=$(k);el.value=el.type==='date'?iso(ED[k]):(ED[k]||'')}
  if(!$('date_demande').value)$('date_demande').value=$('date_debut').value;
  if(!$('date_autorisation').value)$('date_autorisation').value=$('date_debut').value;
  document.querySelectorAll('#acts input').forEach(i=>i.checked=ED.activites.includes(i.value));
  $('precType').value='';
  const w=[];
  if(p.rfis.length)w.push(`Ce permis est joint à ${p.rfis.length} RFI (${p.rfis.join(' ; ')}). Leurs PDF garderont l'ancienne version : recréez-les si besoin.`);
  if(!ED.date_debut)w.push('Ce permis n\'a pas de dates écrites : choisissez-les avant d\'enregistrer.');
  $('eWarn').innerHTML=w.map(x=>`<div class="wbox">${esc(x)}</div>`).join('');$('eOk').disabled=false;$('zone').focus();
}
$('precType').onchange=()=>{if($('precType').value)$('precautions').value=L.precautions[$('precType').value]};
$('date_debut').onchange=()=>{const d=new Date($('date_debut').value);if(isNaN(d))return;d.setDate(d.getDate()+5);if(!$('date_fin').value||$('date_fin').value<$('date_debut').value)$('date_fin').value=d.toISOString().slice(0,10)};
function fermer(){$('dlg').style.display='none';ED=null}
async function enregistrer(){
  if(!ED)return;$('eOk').disabled=true;$('eErr').textContent='';
  const b={path:ED.path,mtime:ED.mtime,ouvrir:$('ouvrir').checked,activites:[...document.querySelectorAll('#acts input:checked')].map(i=>i.value),avant:Object.fromEntries(FIELDS.map(k=>[k,ED[k]||'']))};
  for(const k of FIELDS){const el=$(k);b[k]=el.value}
  $('eOk').textContent='Word refait le PDF…';
  try{const r=await post('/api/permis/modifier',b);if(r.open_url)window.open(r.open_url,'_blank');fermer();await load();toast(`Permis ${r.name} modifié. Ancienne version gardée.`)}
  catch(e){$('eErr').textContent=e.message}
  finally{$('eOk').disabled=false;$('eOk').textContent='Enregistrer et refaire le PDF'}
}
function toast(t){let d=$('toast');if(!d){d=document.createElement('div');d.id='toast';d.style.cssText='position:fixed;bottom:20px;left:50%;transform:translateX(-50%);background:#1d2330;color:#fff;padding:9px 16px;border-radius:8px;z-index:40';document.body.appendChild(d)}
  d.textContent=t;d.hidden=false;clearTimeout(d._t);d._t=setTimeout(()=>d.hidden=true,4000)}
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&ED)fermer()});
function resetF(){for(const id of ['q','fY','fJour','fT'])$(id).value='';render()}
for(const id of ['fY','fJour','fT'])$(id).onchange=render;$('q').oninput=render;
load();
</script></body></html>"""
