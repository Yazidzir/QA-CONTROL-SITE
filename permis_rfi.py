"""Page « Permis d'un RFI » : on choisit un RFI du registre, le permis de travail est fait d'après sa date.

Même règle que pendant la création d'un RFI (ptw.permit_for_rfi) : semaine de chantier du samedi au jeudi
autour de la date du registre, zone tirée de l'emplacement du RFI ; si un permis couvre déjà cette zone ce
jour-là, il est réutilisé au lieu d'en créer un deuxième.
"""
import datetime as dt
import difflib
import os
import re

from flask import jsonify, render_template_string, request

import auth
import materiel
import ptw
import reseau
from non_faits import find_files


def _norm(t):
    t = str(t or "").lower().replace("é", "e").replace("è", "e").replace("_", " ")
    return " ".join(re.findall(r"[a-z0-9]+", t))


def register(app, load_config, register_entries, file_re, scan_rfi_files, template_info, permit_zone):

    def objet(e):
        return file_re.sub("", e["name"]).lstrip(" _-").strip() if file_re.search(e["name"]) else e["name"].strip()

    def entry(row, old_name=None):
        """Ligne du registre ; None si elle n'existe plus ou a changé depuis l'affichage de la page."""
        e = next((x for x in register_entries(load_config()) if x["row"] == row), None)
        if e is None or (old_name is not None and e["name"] != old_name):
            return None
        return e

    def emplacement(cfg, e):
        """(texte de la case Emplacement, fichier lu, True si c'est l'Excel du RFI lui-même).
        D'abord l'Excel du RFI ; si la case y est vide ou s'il n'existe pas, le RFI le plus ressemblant du même
        ouvrage (c'est aussi celui que le générateur proposerait comme modèle)."""
        want = _norm(objet(e))
        sim = lambda p: difflib.SequenceMatcher(None, _norm(file_re.sub("", os.path.splitext(os.path.basename(p))[0])), want).ratio()
        own = [p for p in find_files(cfg["dossier_rfi"], file_re).get((e["code"], e["num"]), {"xlsx": []})["xlsx"] if sim(p) >= 0.6]
        others = sorted((f["path"] for f in scan_rfi_files(cfg["dossier_rfi"]) if f["code"] == e["code"] and f["path"] not in own),
                        key=sim, reverse=True)
        for p in sorted(own, key=sim, reverse=True) + others[:8]:
            try:
                t = template_info(p)["emplacement"]
            except Exception:
                continue
            if t.split(":", 1)[-1].strip():
                return t, p, p in own
        return "", None, False

    def apercu(e):
        cfg = load_config()
        try:
            day = dt.datetime.strptime(e["date"], "%d/%m/%Y").date()
        except ValueError:
            return None, f"Pas de date valable au registre pour ce RFI (« {e['date'] or 'vide'} »)."
        obj = objet(e)
        kind = materiel.detect(e["code"], e["disc"], obj)
        empl, src, own = emplacement(cfg, e)
        if kind:
            zone, prec = materiel.ZONE, materiel.PRECAUTIONS
        else:
            zone = permit_zone(empl, obj, e["code"])
            if not empl.split(":", 1)[-1].strip() and zone == obj:
                zone = ""  # aucun emplacement trouvé : la zone est à écrire (pas l'objet du RFI à sa place)
            prec = "Ferraillage + bétonnage (ciment)" if re.search(r"(?i)b[ée]tonnage", obj) else ptw.DEFAULT_PRECAUTIONS
        start, end = ptw.week_bounds(day)
        f = lambda d: d.strftime("%d/%m/%Y")
        return {"row": e["row"], "name": e["name"], "objet": obj, "code": e["code"], "num": e["num"],
                "disc": e["disc"], "date": e["date"], "date_iso": day.isoformat(), "zone": zone,
                "emplacement": empl, "source": os.path.basename(src) if src else "", "source_rfi": own,
                "materiel": bool(kind), "precautions": prec, "debut": f(start), "fin": f(end),
                "existant": ptw.find_permit(load_config, day, zone),
                "autres": ptw.permits_on(load_config, day)}, None

    @app.route("/permis-rfi")
    def permis_rfi_page():
        return render_template_string(PAGE)

    @app.route("/api/permis_rfi/liste")
    def api_permis_rfi_liste():
        cfg = load_config()
        out = [{"row": e["row"], "name": e["name"], "objet": objet(e), "code": e["code"], "num": e["num"],
                "disc": e["disc"], "date": e["date"], "rouge": e["rouge"]}
               for e in register_entries(cfg) if e["name"].strip()]
        return jsonify({"entries": out, "precautions": list(ptw.PRECAUTIONS), "zones": ptw.ZONES,
                        "dossier": ptw.ptw_config(load_config)[0]})

    @app.route("/api/permis_rfi/apercu")
    def api_permis_rfi_apercu():
        e = entry(request.args.get("row", type=int) or 0)
        if not e:
            return jsonify({"error": "Ligne introuvable dans le registre (actualisez la page)."}), 404
        a, err = apercu(e)
        if err:
            return jsonify({"error": err}), 400
        return jsonify(a)

    @app.route("/api/permis_rfi/creer", methods=["POST"])
    def api_permis_rfi_creer():
        d = request.get_json() or {}
        e = entry(int(d.get("row") or 0), d.get("old_name"))
        if not e:
            return jsonify({"error": "Cette ligne du registre a changé depuis l'ouverture de la page : "
                                     "actualisez et choisissez le RFI à nouveau."}), 409
        try:
            day = dt.datetime.strptime(e["date"], "%d/%m/%Y").date()
        except ValueError:
            return jsonify({"error": "Pas de date valable au registre pour ce RFI."}), 400
        zone = " ".join(str(d.get("zone") or "").split())
        if not zone:
            return jsonify({"error": "La zone est obligatoire."}), 400
        key = d.get("precautions") if d.get("precautions") in ptw.PRECAUTIONS else ptw.DEFAULT_PRECAUTIONS
        try:
            with reseau.LOCK:  # Word et numérotation des permis partagés avec la création des RFI
                p = ptw.permit_for_rfi(load_config, day, zone, objet(e), force_new=bool(d.get("nouveau")),
                                       precaution_key=key)
        except Exception as ex:
            return jsonify({"error": f"Permis non créé : {ex}"}), 500
        p["name"] = os.path.basename(p["path"])
        if not p["reused"]:
            auth.log_action("permis créé", f"{p['num']}/{p['year']} {zone} | pour RFI {e['code']}-{e['num'] or 0:03d}")
        if d.get("ouvrir"):
            reseau.open_after(p["path"], p)
        return jsonify(p)


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Permis d'un RFI</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header a{color:#cfd6e4;text-decoration:none;border:1px solid #485166;border-radius:6px;padding:6px 10px}
main{max-width:1400px;margin:0 auto;padding:20px;display:grid;grid-template-columns:minmax(0,1.25fr) minmax(0,1fr);gap:20px;align-items:start}
@media(max-width:1000px){main{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 18px}
.card h2{font-size:15px;margin:0 0 12px;font-weight:600}
label.t{display:block;font-size:11.5px;color:var(--mut);font-weight:600;text-transform:uppercase;letter-spacing:.03em;margin:12px 0 4px}
input,select{padding:8px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff;color:inherit}
.filters{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:10px}.filters input[type=search]{flex:1;min-width:200px}
.chk{display:flex;gap:6px;align-items:center;font-size:13px}.chk input{width:auto}
.wrap{overflow:auto;max-height:calc(100vh - 230px);border:1px solid var(--line);border-radius:8px}
table{width:100%;border-collapse:collapse;font-size:12.8px}
th{position:sticky;top:0;background:#f6f8fb;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:8px 6px;border-bottom:2px solid var(--line)}
td{padding:6px;border-bottom:1px solid var(--line);vertical-align:top}
tbody tr{cursor:pointer}tbody tr:hover td{background:#f2f6fd}tr.sel td{background:#e3ecfb!important}
td.n{white-space:nowrap;font-weight:600}td.d{white-space:nowrap;color:var(--mut)}
.badge{display:inline-block;border-radius:5px;padding:1px 7px;font-size:11.5px;font-weight:600;white-space:nowrap;background:#fdecea;color:var(--err)}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:10px 16px;font:inherit;font-weight:600;cursor:pointer}.btn:disabled{opacity:.5;cursor:default}
.btn.sec{background:#e8edf5;color:var(--ink)}
.msg{padding:10px 12px;border-radius:6px;margin-top:12px;font-size:13px}.msg a{color:inherit;font-weight:600;cursor:pointer;text-decoration:underline}
.msg.ok{background:#e7f6ee;color:var(--ok)}.msg.err{background:#fdecea;color:var(--err)}.msg.warn{background:#fff4e5;color:var(--warn)}.msg.info{background:#eef3fb;color:#1d3f75}
.kv{display:grid;grid-template-columns:150px 1fr;gap:4px 10px;font-size:13px}.kv div:nth-child(odd){color:var(--mut)}
.small{font-size:12px;color:var(--mut)}
#zone{width:100%}#prec{width:100%}
.aside-sticky{position:sticky;top:16px}
</style></head><body>
<header><h1>Permis de travail d'un RFI</h1><span class="small" style="color:#aab3c5">cliquez sur un RFI : son permis est créé d'après sa date au registre</span><span class="sp"></span>
<a href="/">Générateur RFI</a><a href="/registre">Registre</a><a href="/ptw">Permis manuel</a><a href="/permis">Registre des permis</a><a href="/logout">Déconnexion</a></header>
<main>
<div class="card"><h2>1. Cliquez sur le RFI</h2>
 <div class="filters">
  <input type="search" id="q" placeholder="Rechercher : objet, 280-006, guérite, sous champ…" autofocus>
  <select id="fCode"><option value="">Tous les ouvrages</option></select>
  <label class="chk"><input type="checkbox" id="fNf"> Non faits seulement</label>
 </div>
 <div class="wrap"><table><thead><tr><th>Date</th><th>RFI</th><th>Objet</th><th></th></tr></thead>
 <tbody id="tb"><tr><td colspan="4" class="small">Lecture du registre…</td></tr></tbody></table></div>
 <div class="small" id="cnt" style="margin-top:6px"></div>
</div>
<div class="aside-sticky"><div class="card" id="side"><h2>2. Permis</h2><div class="small">Cliquez sur un RFI dans la liste : le permis est créé et ouvert aussitôt. Si un permis couvre déjà sa zone ce jour-là, c'est celui-là qui est ouvert (pas de doublon).</div></div></div>
</main>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const pad=n=>n==null||n===''?'':String(n).padStart(3,'0');
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login?next=/permis-rfi';throw new Error('Session expirée')}
  const j=await r.json();if(!r.ok)throw Object.assign(new Error(j.error||r.status),{status:r.status});return j};
const post=(u,b)=>api(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});
const op=p=>post('/api/ptw/open',{path:p}).then(r=>{if(r&&r.url)window.open(r.url,'_blank')}).catch(e=>alert(e.message));
const dkey=d=>{const m=/^(\d{2})\/(\d{2})\/(\d{4})$/.exec(d||'');return m?m[3]+m[2]+m[1]:''};
let L=null,E=[],SEL=null,A=null;
async function load(){
  L=await api('/api/permis_rfi/liste');
  E=L.entries.map(e=>({...e,k:dkey(e.date),txt:`${e.code}-${pad(e.num)} ${e.objet} ${e.name}`.toLowerCase()}))
    .sort((a,b)=>(b.k||'').localeCompare(a.k||'')||b.row-a.row);
  const codes=[...new Set(E.map(e=>e.code).filter(Boolean))].sort((a,b)=>(+a||1e9)-(+b||1e9));
  $('fCode').innerHTML='<option value="">Tous les ouvrages</option>'+codes.map(c=>`<option>${esc(c)}</option>`).join('');
  render();
  const r=+new URLSearchParams(location.search).get('row');if(r&&E.some(e=>e.row===r))choisir(r);
}
function render(){
  const q=$('q').value.trim().toLowerCase(),c=$('fCode').value,nf=$('fNf').checked;
  const words=q.split(/\s+/).filter(Boolean);
  const rows=E.filter(e=>(!c||e.code===c)&&(!nf||e.rouge)&&words.every(w=>e.txt.includes(w)));
  $('tb').innerHTML=rows.slice(0,400).map(e=>`<tr data-row="${e.row}" class="${SEL===e.row?'sel':''}" onclick="choisir(${e.row})">
    <td class="d">${esc(e.date)||'<span style="color:var(--err)">sans date</span>'}</td><td class="n">${esc(e.disc)} ${esc(e.code)}-${pad(e.num)}</td>
    <td>${esc(e.objet)}</td><td>${e.rouge?'<span class="badge">non fait</span>':''}</td></tr>`).join('')
    ||'<tr><td colspan="4" class="small">Aucun RFI ne correspond.</td></tr>';
  $('cnt').textContent=`${rows.length} RFI${rows.length>400?' (400 premiers affichés, précisez la recherche)':''}`;
}
async function choisir(row){
  SEL=row;A=null;document.querySelectorAll('#tb tr').forEach(t=>t.classList.toggle('sel',+t.dataset.row===row));
  const e=E.find(x=>x.row===row);
  $('side').innerHTML=`<h2>2. Permis</h2><div class="small">${esc(e.code)}-${pad(e.num)} · lecture du RFI et des permis existants…</div>`;
  try{A=await api('/api/permis_rfi/apercu?row='+row)}catch(x){if(SEL===row)$('side').innerHTML=`<h2>2. Permis</h2><div class="msg err">${esc(x.message)}</div>`;return}
  if(SEL!==row)return;
  const autres=A.autres.filter(p=>!A.existant||p.path!==A.existant.path);
  $('side').innerHTML=`<h2>2. Permis pour le RFI ${esc(A.code)}-${pad(A.num)}</h2>
   <div class="kv">
    <div>RFI</div><div><b>${esc(A.objet)}</b></div>
    <div>Date au registre</div><div><b>${esc(A.date)}</b> (ligne ${A.row})</div>
    <div>Période du permis</div><div><b>du ${esc(A.debut)} au ${esc(A.fin)}</b> <span class="small">(semaine du samedi au jeudi)</span></div>
    <div>Emplacement lu</div><div>${A.materiel?'réception matériel : zone de stockage':esc(A.emplacement)||'<span class="small">aucun</span>'} <span class="small">${A.source?'— '+(A.source_rfi?'Excel du RFI':'pris sur un RFI voisin : '+esc(A.source)):''}</span></div>
   </div>
   <label class="t" for="zone">Zone de l'installation</label><input id="zone" list="zones" value="${esc(A.zone)}" placeholder="aucun emplacement trouvé : écrivez ou choisissez la zone" oninput="zoneChangee()">
   <datalist id="zones">${L.zones.map(z=>`<option value="${esc(z)}">`).join('')}</datalist>
   <label class="t" for="prec">Précautions</label><select id="prec">${L.precautions.map(p=>`<option ${p===A.precautions?'selected':''}>${esc(p)}</option>`).join('')}</select>
   <div id="exist"></div>
   <div id="out"></div>
   <details style="margin-top:14px"><summary class="small" style="cursor:pointer">Modifier la zone ou les précautions, puis refaire le permis</summary>
   <label class="chk" style="margin-top:10px"><input type="checkbox" id="nouveau" onchange="bouton()"> Faire un nouveau permis même s'il en existe déjà un</label>
   <div style="margin-top:10px"><button class="btn sec" id="go" onclick="creer()"></button></div></details>
   ${autres.length?`<div class="small" style="margin-top:14px"><b>Autres permis valables ce jour-là</b> (autres zones) :
     ${autres.map(p=>`<div>• <a style="cursor:pointer;color:var(--acc)" onclick='op(${JSON.stringify(p.path)})'>${p.num}/${p.year}</a> — ${esc(p.zone)} (${esc(p.debut)} → ${esc(p.fin)})</div>`).join('')}</div>`:''}`;
  existant();bouton();
  if($('zone').value.trim())creer();  // un clic sur le RFI suffit : permis créé (ou existant réutilisé) et ouvert
  else $('out').innerHTML='<div class="msg warn">Aucun emplacement trouvé pour ce RFI : écrivez la zone dans « Modifier la zone… », puis cliquez sur le bouton.</div>';
}
// le permis existant ne vaut que pour la zone proposée : si la zone est modifiée, le serveur recherchera à nouveau
function zoneChangee(){existant();bouton()}
const memeZone=()=>A&&A.existant&&$('zone').value.trim().toLowerCase()===A.zone.trim().toLowerCase();
function existant(){
  $('exist').innerHTML='';
}
function bouton(){if(!$('go'))return;$('go').disabled=!$('zone').value.trim();$('go').textContent=memeZone()&&!$('nouveau').checked?`Utiliser le permis ${A.existant.num}/${A.existant.year}`:'Créer le permis (PDF)'}
async function creer(){
  const row=SEL;$('go').disabled=true;$('out').innerHTML=`<div class="msg warn">${memeZone()&&!$('nouveau').checked?'Ouverture du permis existant…':'Création du permis par Word (jusqu\'à 1 minute)…'}</div>`;
  try{const r=await post('/api/permis_rfi/creer',{row,old_name:A.name,zone:$('zone').value,precautions:$('prec').value,nouveau:$('nouveau').checked,ouvrir:true});
    if(SEL!==row)return;
    $('out').innerHTML=`<div class="msg ok">${r.reused?'✔ Ce RFI a déjà son permis (pas de doublon)':'✔ Permis créé'} : <b>${r.num}/${r.year}</b> — ${esc(r.zone)}, du ${esc(r.debut)} au ${esc(r.fin)}<br><a onclick='op(${JSON.stringify(r.path)})'>${esc(r.name)}</a></div>`;
    if(r.open_url)window.open(r.open_url,'_blank');
    if(!r.reused){A.existant={num:r.num,year:r.year,path:r.path,name:r.name,zone:r.zone,debut:r.debut,fin:r.fin};A.zone=$('zone').value;$('nouveau').checked=false;existant();bouton()}
  }catch(x){if(SEL===row)$('out').innerHTML=`<div class="msg err">${esc(x.message)}</div>`}
  finally{bouton()}
}
$('q').oninput=render;$('fCode').onchange=render;$('fNf').onchange=render;
load().catch(e=>$('tb').innerHTML=`<tr><td colspan="4" class="msg err">${esc(e.message)}</td></tr>`);
</script></body></html>"""
