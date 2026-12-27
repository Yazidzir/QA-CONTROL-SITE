"""Page « Guérites » : schéma des 32 guérites le long de la clôture (plan « 32 Guérite Model », C:\\Users\\hp\\Desktop\\PLANS)
coloré selon l'avancement d'après les RFI de l'ouvrage 280 du registre (créés / signés).

- guerites/schema.json : position de chaque guérite sur le schéma (relevée sur le plan, vue tournée pour lire les numéros)
- guerites/coordonnees.json : coordonnées d'implantation de chaque guérite (4 coins) et de son massif M1 (4 points),
  lues dans PLANS\\sentry_box.txt ; clôtures du DWG sentry_box-3. Numérotation du plan (guérite k du fichier = 34-k,
  la 1 reste la 1) ; « vue » = passage coordonnées réelles -> schéma
- guerites/affectation.json : guérites concernées par un RFI dont l'objet ne donne pas les numéros
  (ex. « Implantation topographique de 4 guerites »), saisies dans la page ; clé = n° du RFI (280-xxx)
"""
import json
import os
import re
import unicodedata

from flask import jsonify, render_template_string, request

import auth
import reseau
import signes

DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "guerites")
SCHEMA = os.path.join(DIR, "schema.json")
AFFECT = os.path.join(DIR, "affectation.json")
COORD = os.path.join(DIR, "coordonnees.json")  # implantation topo (sentry_box.txt), n° du plan
CODE = "280"
NB = 32

# étapes dans l'ordre d'exécution (la première expression qui correspond gagne)
# 5 étapes seulement : la guérite est préfabriquée, elle est posée sur le massif M1.
# La réception du fond de fouille fait partie de l'étape radier.
ETAPES = [
    ("implantation", "Implantation topographique", r"implant|topograph"),
    ("radier", "Radier", r"radier|fouille"),
    ("poteaux", "Poteaux", r"poteau"),
    ("massif", "Massif M1", r"massif"),
    ("longrines", "Longrines", r"longrine"),
]
ORDRE_AFFICHE = ["implantation", "radier", "poteaux", "longrines", "massif", "autre"]


def _n(s):
    return unicodedata.normalize("NFKD", str(s or "").lower()).encode("ascii", "ignore").decode()


def _load(p, default):
    try:
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def etape(name):
    t = _n(name)
    return next((k for k, _, rx in ETAPES if re.search(rx, t)), "autre")


def etapes_de(name):
    """Étapes couvertes par un RFI : un RFI de radier qui cite les massifs couvre aussi l'étape Massif M1."""
    e = etape(name)
    if e == "radier" and re.search(r"massif", _n(name)):
        return ["radier", "massif"]
    return [e]


def numeros(name):
    """N° des guérites écrits dans l'objet du RFI : « (08-09-10) », « guerite 12 ». « 4 guerites » n'en donne pas."""
    t = _n(re.sub(r"^RFI-[^_]*_", "", name))
    out = []
    for grp in re.findall(r"\(([\d\s,;/\-et]+)\)", t):
        out += [int(x) for x in re.findall(r"\d{1,2}", grp)]
    for m in re.finditer(r"gu[e]r+it+e?s?\s*(?:n\s*[°o]?\s*)?(\d{1,2})\b", t):
        out.append(int(m.group(1)))
    return sorted({n for n in out if 1 <= n <= NB})


def etat(register_entries, cfg, file_re, find_files):
    entries = [e for e in register_entries(cfg) if e["code"] == CODE]
    found = find_files(cfg["dossier_rfi"], file_re)
    aff = _load(AFFECT, {})
    rfis = []
    for e in entries:
        s = signes.lookup(e)
        f = found.get((e["code"], e["num"]), {"xlsx": [], "pdf": []})
        statut = "signe" if s else ("cree" if (f["xlsx"] or f["pdf"]) else "non_fait")
        key = f"{CODE}-{e['num']:03d}" if e["num"] is not None else f"ligne{e['row']}"
        lus = numeros(e["name"])
        nums = lus or [int(x) for x in aff.get(key, [])]
        objet = re.sub(r"^RFI-[^_]*_\s*", "", e["name"]).strip()
        rfis.append({"key": key, "row": e["row"], "num": e["num"], "date": e["date"], "objet": objet,
                     "etape": etape(e["name"]), "etapes": etapes_de(e["name"]), "statut": statut, "guerites": nums,
                     "source": "objet" if lus else ("saisie" if nums else "a_preciser"),
                     "nb_annonce": (lambda m: int(m.group(1)) if m else None)(re.search(r"(\d+)\s*gu[ée]r", objet, re.I)),
                     "signe": signes.view_url(s["path"]) if s else None})
    gs = {n: {"num": n, "etapes": {}} for n in range(1, NB + 1)}
    rang = {"signe": 3, "cree": 2, "non_fait": 1}
    for r in rfis:
        for n in r["guerites"]:
            for et in r["etapes"]:
                cur = gs[n]["etapes"].get(et)
                if not cur or rang[r["statut"]] > rang[cur["statut"]]:
                    gs[n]["etapes"][et] = {"statut": r["statut"], "rfi": r["key"], "date": r["date"]}
    return {"rfis": rfis, "guerites": list(gs.values()), "schema": _load(SCHEMA, {}), "coord": _load(COORD, None),
            "etapes": [{"key": k, "nom": nom} for k, nom, _ in ETAPES] + [{"key": "autre", "nom": "Autres travaux"}],
            "ordre": ORDRE_AFFICHE}


def register(app, load_config, register_entries, file_re, find_files):

    @app.route("/guerites")
    def guerites_page():
        return render_template_string(PAGE)

    @app.route("/api/guerites")
    def api_guerites():
        return jsonify(etat(register_entries, load_config(), file_re, find_files))

    @app.route("/api/guerites/coordonnees.xlsx")
    def api_guerites_coord_xlsx():
        """Coordonnées d'implantation (toutes les guérites, ou ?g=07-08 pour certaines)."""
        import io
        import openpyxl
        from flask import send_file
        from openpyxl.styles import Font, PatternFill, Alignment
        c = _load(COORD, None)
        if not c:
            return jsonify({"error": "coordonnées absentes"}), 404
        voulu = {int(x) for x in re.findall(r"\d{1,2}", request.args.get("g", ""))}
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Implantation guérites"
        ws.append(["Guérite", "Élément", "Point", "X (m)", "Y (m)", "Remarque"])
        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1D2330")
        for n in sorted(c["guerites"], key=int):
            if voulu and int(n) not in voulu:
                continue
            g = c["guerites"][n]
            for elem, cle in (("Guérite", "guerite"), ("Massif M1", "massif")):
                for p in g[cle]:
                    ws.append([f"G{int(n):02d}", elem, p["pt"], p["x"], p["y"],
                               g["note"] if elem == "Guérite" and p["pt"].startswith("(") else ""])
        for col, w in zip("ABCDEF", (10, 12, 12, 14, 14, 50)):
            ws.column_dimensions[col].width = w
        for row in ws.iter_rows(min_row=2, min_col=4, max_col=5):
            for cell in row:
                cell.number_format = "0.000"
        ws.freeze_panes = "A2"
        bio = io.BytesIO()
        wb.save(bio)
        bio.seek(0)
        nom = "Coordonnees guerites" + (" " + "-".join(f"{n:02d}" for n in sorted(voulu)) if voulu else "") + ".xlsx"
        return send_file(bio, as_attachment=True, download_name=nom,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    @app.route("/api/guerites/affecter", methods=["POST"])
    def api_guerites_affecter():
        """Guérites d'un RFI dont l'objet ne les nomme pas (ex. « 4 guerites »)."""
        d = request.get_json() or {}
        key = str(d.get("rfi", ""))
        if not re.fullmatch(r"280-\d{3}|ligne\d+", key):
            return jsonify({"error": "RFI inconnu"}), 400
        nums = sorted({int(x) for x in re.findall(r"\d{1,2}", str(d.get("guerites", ""))) if 1 <= int(x) <= NB})
        with reseau.LOCK:
            aff = _load(AFFECT, {})
            if nums:
                aff[key] = nums
            else:
                aff.pop(key, None)
            os.makedirs(DIR, exist_ok=True)
            with open(AFFECT, "w", encoding="utf-8") as f:
                json.dump(aff, f, ensure_ascii=False, indent=1)
        auth.log_action("guérites : affectation", f"{key} -> {', '.join(f'{n:02d}' for n in nums) or 'aucune'}")
        return jsonify({"ok": True})


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Guérites</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1400px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin-bottom:16px}
h2{font-size:16px;margin:0 0 8px}.small{color:var(--mut);font-size:12.5px}
.grid{display:grid;grid-template-columns:minmax(0,1fr) 340px;gap:16px;align-items:start}
@media(max-width:1100px){.grid{grid-template-columns:1fr}}
.stats{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:14px}
.st{background:#fff;border:1px solid var(--line);border-radius:8px;padding:8px 14px;min-width:120px;cursor:pointer}
.st.on{outline:2px solid var(--acc)}
.st .v{font-size:19px;font-weight:700}.st .l{font-size:11.5px;color:var(--mut)}
svg{width:100%;height:auto;display:block;background:#fbfcfe;border-radius:8px}
.g{cursor:pointer}.g:hover circle.c{stroke-width:3.5}
#tip{position:fixed;display:none;z-index:50;pointer-events:none;background:#fff;border:1px solid #c9cfd9;border-radius:8px;box-shadow:0 6px 20px #0003;padding:9px 12px;font-size:12.5px;width:max-content;max-width:95vw}
#tip table{border-collapse:collapse}#tip td{padding:2px 8px 2px 0;border:0;white-space:nowrap}#tip i{display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:6px;vertical-align:-1px}
.lg{display:flex;gap:14px;flex-wrap:wrap;font-size:12.5px;margin-top:10px;align-items:center}
.lg i{display:inline-block;width:14px;height:14px;border-radius:50%;vertical-align:-2px;margin-right:5px;border:1px solid #0002}
table{width:100%;border-collapse:collapse;font-size:13px}
th{text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:7px 6px;border-bottom:2px solid var(--line);white-space:nowrap}
td{padding:7px 6px;border-bottom:1px solid var(--line);vertical-align:top}
tr.sel td{background:#eef4ff}
.pill{display:inline-block;border-radius:999px;padding:1px 8px;font-size:11.5px;white-space:nowrap}
.p-signe{background:#e7f6ee;color:var(--ok)}.p-cree{background:#fff4e5;color:var(--warn)}.p-non_fait{background:#fdecea;color:var(--err)}
.cell{display:inline-block;width:22px;height:16px;border-radius:4px;border:1px solid var(--line);vertical-align:middle}
.cell.signe{background:#2e9e64;border-color:#2e9e64}.cell.cree{background:#f0a23b;border-color:#f0a23b}.cell.non_fait{background:#fff;border:2px dashed #e0574f}
a.l{color:var(--acc);cursor:pointer}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:6px 11px;font:inherit;font-size:12.5px;font-weight:600;cursor:pointer}
input{padding:6px 9px;border:1px solid var(--line);border-radius:6px;font:inherit}
.warn{background:#fff4e5;border:1px solid #f3d2a2;color:#7a4300;border-radius:8px;padding:10px 12px;margin-bottom:10px}
</style></head><body>
<header><h1>Guérites — avancement le long de la clôture</h1><span class="small" style="color:#aab3c5">d'après les RFI de l'ouvrage 280 (registre et versions signées)</span><span class="sp"></span>
<button onclick="location.href='/api/guerites/coordonnees.xlsx'">Coordonnées (Excel)</button><button onclick="location.href='/registre'">Registre</button><button onclick="location.href='/'">Générateur RFI</button></header>
<main>
<div class="stats" id="stats"></div>
<div id="aPreciser"></div>
<div class="grid">
 <div class="card"><h2>Schéma <span class="small" id="sub"></span></h2><div id="svgBox"></div>
  <div class="lg" id="legend"></div>
<div id="tip"></div>
  <p class="small" style="margin:8px 0 0">Contour épais : tous les RFI de la guérite sont signés · contour fin : au moins un RFI reste à faire signer (voir le tableau). Cliquez sur une guérite pour le détail.</p></div>
 <div class="card" id="det"><h2>Détail</h2><p class="small">Cliquez sur une guérite du schéma ou du tableau.</p></div>
</div>
<div class="card"><h2>Tableau d'avancement</h2><div style="overflow:auto"><table id="tab"></table></div>
 <div class="lg"><span><span class="cell signe"></span> RFI signé</span><span><span class="cell cree"></span> RFI créé, pas encore signé</span><span><span class="cell non_fait"></span> au registre, pas encore fait</span></div></div>
<div class="card"><h2>RFI des guérites (ouvrage 280)</h2><div style="overflow:auto"><table id="rfis"></table></div></div>
</main>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const pad=n=>String(n).padStart(2,'0'),p3=n=>String(n).padStart(3,'0');
const COUL={aucune:'#ffffff',implantation:'#ffe14d',radier:'#ff9f1c',poteaux:'#0096d6',longrines:'#7a3fd1',massif:'#1e9e4a',autre:'#9aa3b2'};
const STN={signe:'signé',cree:'créé, à faire signer',non_fait:'pas encore fait'};
let D=null,SEL=null,FILTRE=null;
const ETN=k=>(D.etapes.find(e=>e.key===k)||{nom:k}).nom;
const ET5=['implantation','radier','poteaux','longrines','massif'];
function derniere(g){let d=null;D.ordre.forEach(k=>{if(k!=='autre'&&g.etapes[k])d=k});return d}
// étape atteinte = dernière étape faite sans trou depuis l'implantation (une étape sautée arrête la progression)
function atteinte(g){let d=null;for(const k of ET5){if(g.etapes[k])d=k;else break}return d||(g.etapes.autre?'autre':null)}
const manquantes=g=>ET5.filter(k=>!g.etapes[k]);
function arcs(cx,cy,g){let s='';const r=21.5;ET5.forEach((k,i)=>{const a0=(-90+i*72+5)*Math.PI/180,a1=(-90+i*72+67)*Math.PI/180;
  s+=`<path d="M${cx+r*Math.cos(a0)},${cy+r*Math.sin(a0)} A${r},${r} 0 0 1 ${cx+r*Math.cos(a1)},${cy+r*Math.sin(a1)}" fill="none" stroke="${g.etapes[k]?COUL[k]:'#dde1e7'}" stroke-width="5" stroke-linecap="butt"></path>`});return s}
function anneau(g){const v=Object.values(g.etapes);if(!v.length)return null;return v.every(x=>x.statut==='signe')?'#16794a':'#e08a1e'}
function tipShow(ev,n){const g=D.guerites.find(x=>x.num===n);if(!g)return;const d=atteinte(g),m=manquantes(g);
  const lignes=ET5.map(k=>{const e=g.etapes[k];return `<tr><td><i style="background:${COUL[k]}"></i>${esc(ETN(k))}</td><td>${e?`<b style="color:#16794a">✔</b> RFI ${esc(e.rfi)} <span style="color:#6b7280">du ${esc(e.date)}</span> · ${e.statut==='signe'?'<b style="color:#16794a">signé</b>':'<span style="color:#b25b00">'+esc(STN[e.statut])+'</span>'}`:'<b style="color:#b42318">✘ pas fait</b>'}</td></tr>`}).join('');
  const autre=g.etapes.autre?`<tr><td>Autres travaux</td><td>RFI ${esc(g.etapes.autre.rfi)}</td></tr>`:'';
  const pied=!Object.keys(g.etapes).length?'Aucun RFI pour cette guérite.':(m.length?`<b style="color:#b42318">Manque : ${m.map(k=>esc(ETN(k))).join(', ')}</b>`:(ET5.every(k=>g.etapes[k].statut==='signe')?'<b style="color:#16794a">Toutes les étapes sont signées — prête pour la pose</b>':'<b style="color:#16794a">Toutes les étapes ont un RFI</b> <span style="color:#b25b00">— prête pour la pose une fois les RFI signés</span>'));
  const el=$('tip');el.innerHTML=`<div style="font-weight:700;font-size:14px;margin-bottom:4px">Guérite ${pad(n)}${d?` <span style="font-weight:400;color:#6b7280">· étape atteinte : ${esc(ETN(d))}</span>`:''}</div><table>${lignes}${autre}</table><div style="margin-top:5px">${pied}</div>`;
  el.style.display='block';tipMove(ev)}
function tipMove(ev){const el=$('tip');if(el.style.display!=='block')return;const w=el.offsetWidth,h=el.offsetHeight;
  let x=ev.clientX+16,y=ev.clientY+16;if(x+w>innerWidth-8)x=ev.clientX-w-16;if(y+h>innerHeight-8)y=ev.clientY-h-16;el.style.left=Math.max(8,x)+'px';el.style.top=Math.max(8,y)+'px'}
function tipHide(){$('tip').style.display='none'}
async function load(){D=await api('/api/guerites');render()}
function render(){
  const G=D.guerites,cols=D.ordre.filter(k=>k==='autre'?G.some(g=>g.etapes.autre):true).filter(k=>G.some(g=>g.etapes[k])||['implantation','radier','poteaux','longrines','massif'].includes(k));
  // compteurs : guérites ayant chaque étape
  const n=k=>G.filter(g=>g.etapes[k]).length;
  $('stats').innerHTML=`<div class="st ${FILTRE?'':'on'}" onclick="FILTRE=null;render()"><div class="v">${G.filter(g=>Object.keys(g.etapes).length).length} / ${G.length}</div><div class="l">guérites commencées</div></div>`+
    cols.map(k=>`<div class="st ${FILTRE===k?'on':''}" onclick="FILTRE=FILTRE==='${k}'?null:'${k}';render()" title="Mettre en évidence les guérites sans cette étape"><div class="v">${n(k)}</div><div class="l">${esc(ETN(k))}</div></div>`).join('');
  // RFI sans n° de guérite
  const ap=D.rfis.filter(r=>r.source!=='objet');
  $('aPreciser').innerHTML=ap.length?`<div class="warn"><b>${ap.filter(r=>r.source==='a_preciser').length?'Guérites à préciser':'Guérites saisies à la main'}</b> — l'objet de ces RFI ne donne pas les numéros des guérites :
    <table style="margin-top:6px">${ap.map(r=>`<tr><td><b>280-${p3(r.num)}</b> ${esc(r.objet)} <span class="small">(${esc(r.date)})</span></td>
    <td style="white-space:nowrap"><input id="af_${r.key}" value="${r.guerites.map(pad).join('-')}" placeholder="${r.nb_annonce?r.nb_annonce+' n° ex. 01-02-03-04':'ex. 01-02'}" size="18">
    <button class="btn" onclick="affecter('${r.key}')">Enregistrer</button> ${r.source==='saisie'?'<span class="pill p-signe">saisi</span>':'<span class="pill p-non_fait">à préciser</span>'}</td></tr>`).join('')}</table></div>`:'';
  drawSvg();
  // légende
  $('legend').innerHTML=['aucune',...cols.filter(k=>k!=='autre')].map(k=>`<span><i style="background:${COUL[k]}"></i>${k==='aucune'?'Pas commencée':esc(ETN(k))}</span>`).join('')+'<span class="small" style="flex-basis:100%">Rond = étape atteinte (sans étape sautée). Anneau autour = les 5 étapes dans l\'ordre en partant du haut : en couleur = faite, en gris = manque.</span>';
  $('sub').textContent=FILTRE?`· en rouge : guérites sans « ${ETN(FILTRE)} »`:'';
  // tableau
  $('tab').innerHTML=`<thead><tr><th>Guérite</th>${cols.map(k=>`<th>${esc(ETN(k))}</th>`).join('')}<th>Étape atteinte</th></tr></thead><tbody>`+
    G.map(g=>`<tr class="${SEL===g.num?'sel':''}" onclick="pick(${g.num})" style="cursor:pointer"><td><b>Guérite ${pad(g.num)}</b></td>${cols.map(k=>{const e=g.etapes[k];
      return `<td>${e?`<span class="cell ${e.statut}" title="${esc(e.rfi)} du ${esc(e.date)} — ${STN[e.statut]}"></span> <span class="small">${esc(e.rfi.replace('280-',''))}</span>`:'<span class="small">—</span>'}</td>`}).join('')}
      <td>${atteinte(g)?esc(ETN(atteinte(g))):'<span class="small">pas commencée</span>'}${atteinte(g)&&manquantes(g).length?` <span class="small">(manque : ${manquantes(g).map(k=>esc(ETN(k))).join(', ')})</span>`:''}</td></tr>`).join('')+'</tbody>';
  $('rfis').innerHTML=`<thead><tr><th>RFI</th><th>Date</th><th>Objet</th><th>Étape</th><th>Guérites</th><th>Statut</th></tr></thead><tbody>`+
    D.rfis.map(r=>`<tr><td><b>280-${p3(r.num)}</b></td><td>${esc(r.date)}</td><td>${esc(r.objet)}</td><td>${esc(ETN(r.etape))}</td>
    <td>${r.guerites.length?r.guerites.map(pad).join(', '):'<span class="pill p-non_fait">à préciser</span>'}${r.source==='saisie'?' <span class="small">(saisi)</span>':''}</td>
    <td><span class="pill p-${r.statut}">${STN[r.statut]}</span>${r.signe?` <a class="l" target="_blank" href="${esc(r.signe)}">voir signé</a>`:''}</td></tr>`).join('')+'</tbody>';
  if(SEL)detail(SEL);
}
// passage coordonnées réelles (m) -> schéma
const T=(x,y)=>{const v=D.coord.vue;return [x*v.m[0][0]+y*v.m[1][0]+v.t[0],x*v.m[0][1]+y*v.m[1][1]+v.t[1]]};
const centre=pts=>[pts.reduce((a,p)=>a+p.x,0)/pts.length,pts.reduce((a,p)=>a+p.y,0)/pts.length];
function positions(){
  if(!D.coord)return D.schema;
  const o={};for(const n in D.coord.guerites){const c=centre(D.coord.guerites[n].guerite);o[n]=T(c[0],c[1])}return o}
function drawSvg(){
  const S=positions(),ks=Object.keys(S).map(Number).sort((a,b)=>a-b);
  let xs=ks.map(k=>S[k][0]),ys=ks.map(k=>S[k][1]);
  const clo=D.coord?D.coord.cloture.map(ch=>ch.map(p=>T(p[0],p[1]))):[];
  clo.flat().forEach(p=>{xs.push(p[0]);ys.push(p[1])});
  const m=40,x0=Math.min(...xs)-m,y0=Math.min(...ys)-m,w=Math.max(...xs)-x0+m,h=Math.max(...ys)-y0+m;
  let s=`<svg viewBox="${x0} ${y0} ${w} ${h}" xmlns="http://www.w3.org/2000/svg">`;
  if(clo.length){
    // la plus longue chaîne fermée sert de fond ; chaque chaîne = une ligne de clôture du DWG
    const big=clo.slice().sort((a,b)=>b.length-a.length)[0];
    s+=`<polygon points="${big.map(p=>p.join(',')).join(' ')}" fill="#eef2f7" stroke="none"/>`;
    clo.forEach((ch,i)=>{s+=`<polyline points="${ch.map(p=>p.join(',')).join(' ')}" fill="none" stroke="${i?'#8a94a6':'#1d2330'}" stroke-width="${i?1.2:2.2}" stroke-linejoin="round"/>`});
  }else s+=`<polygon points="${ks.map(k=>S[k].join(',')).join(' ')}" fill="#eef2f7" stroke="#1d2330" stroke-width="2.2" stroke-linejoin="round"/>`;
  s+=`<text x="${x0+w/2}" y="${y0+h/2}" text-anchor="middle" font-size="16" fill="#9aa3b2">Centrale PV — clôture</text>`;
  for(const g of D.guerites){const p=S[g.num];if(!p)continue;const d=atteinte(g),an=anneau(g);
    const manque=FILTRE&&!g.etapes[FILTRE];
    s+=`<g class="g" onclick="pick(${g.num})" onmouseenter="tipShow(event,${g.num})" onmousemove="tipMove(event)" onmouseleave="tipHide()">
      ${SEL===g.num?`<circle cx="${p[0]}" cy="${p[1]}" r="28" fill="none" stroke="#1f5fbf" stroke-width="3" stroke-dasharray="4 3"/>`:''}
      ${arcs(p[0],p[1],g)}
      <circle class="c" cx="${p[0]}" cy="${p[1]}" r="16" fill="${COUL[d||'aucune']}" stroke="${manque?'#d92d20':'#1d2330'}" stroke-width="${manque?3:an==='#16794a'?3:1.2}"/>
      <text x="${p[0]}" y="${p[1]+4.5}" text-anchor="middle" font-size="12.5" font-weight="700" fill="${['poteaux','longrines','massif','autre'].includes(d)?'#fff':'#1d2330'}">${pad(g.num)}</text></g>`}
  $('svgBox').innerHTML=s+'</svg>';
}
function pick(n){SEL=n;render();if(innerWidth<1100)$('det').scrollIntoView({behavior:'smooth'})}
function detail(n){
  const g=D.guerites.find(x=>x.num===n),R=D.rfis.filter(r=>r.guerites.includes(n));
  $('det').innerHTML=`<h2>Guérite ${pad(n)}</h2><div class="small" style="margin-bottom:8px">${atteinte(g)?'Étape atteinte : <b>'+esc(ETN(atteinte(g)))+'</b>':'Aucun RFI pour cette guérite.'}${Object.keys(g.etapes).length&&manquantes(g).length?' · <b style="color:#b42318">Manque : '+manquantes(g).map(k=>esc(ETN(k))).join(', ')+'</b>':''}${['implantation','radier','poteaux','longrines','massif'].every(k=>g.etapes[k])?' · <b style="color:#2e9e64">Prête pour la pose de la guérite préfabriquée</b>':''}</div>
   <table><tbody>${D.ordre.filter(k=>k!=='autre'||g.etapes.autre).map(k=>{const e=g.etapes[k];const rs=R.filter(r=>r.etape===k);
     return `<tr><td style="width:44%"><b>${esc(ETN(k))}</b></td><td>${rs.length?rs.map(r=>`<div><span class="pill p-${r.statut}">${STN[r.statut]}</span> <b>280-${p3(r.num)}</b> <span class="small">du ${esc(r.date)}</span>${r.signe?` · <a class="l" target="_blank" href="${esc(r.signe)}">voir signé</a>`:''}${r.source==='saisie'?' <span class="small">(guérites saisies)</span>':''}</div>`).join(''):'<span class="small">—</span>'}</td></tr>`}).join('')}</tbody></table>${coordBloc(n)}`;
}
function miniPlan(c){
  const pts=[...c.guerite,...c.massif],xs=pts.map(p=>p.x),ys=pts.map(p=>p.y);
  const cx=(Math.min(...xs)+Math.max(...xs))/2,cy=(Math.min(...ys)+Math.max(...ys))/2,W=300,H=200,k=26;
  const P=p=>[W/2+(p.x-cx)*k,H/2-(p.y-cy)*k];
  const tour=a=>{const m=centre(a);return a.slice().sort((p,q)=>Math.atan2(p.y-m[1],p.x-m[0])-Math.atan2(q.y-m[1],q.x-m[0]))};
  const poly=(a,f,st)=>`<polygon points="${tour(a).map(p=>P(p).join(',')).join(' ')}" fill="${f}" stroke="${st}" stroke-width="1.6"/>`;
  const lab=(p,col)=>{const q=P(p),dx=q[0]<W/2?-4:4;return `<circle cx="${q[0]}" cy="${q[1]}" r="2.4" fill="${col}"/><text x="${q[0]+dx}" y="${q[1]+(q[1]<H/2?-5:12)}" font-size="10.5" text-anchor="${dx<0?'end':'start'}" fill="${col}">${esc(p.pt)}</text>`};
  return `<svg viewBox="0 0 ${W} ${H}" style="background:#fbfcfe;border:1px solid var(--line);max-width:${W}px">
    ${poly(c.guerite,'#dfe9fb','#1f5fbf')}${poly(c.massif,'#d7f0e2','#2e9e64')}
    ${c.guerite.map(p=>lab(p,'#1f5fbf')).join('')}${c.massif.map(p=>lab(p,'#16794a')).join('')}
    <g transform="translate(${W-18},22)"><path d="M0,-12 L5,4 L0,0 L-5,4Z" fill="#1d2330"/><text y="16" font-size="10" text-anchor="middle">N</text></g>
    <text x="6" y="${H-6}" font-size="10" fill="#6b7280">guérite 2,85 × 2,85 m · massif M1 1,20 × 1,80 m</text></svg>`}
function coordTable(c){
  const row=(e,p)=>`<tr><td class="small">${e}</td><td><b>${esc(p.pt)}</b></td><td style="font-family:Consolas,monospace">${p.x.toFixed(3)}</td><td style="font-family:Consolas,monospace">${p.y.toFixed(3)}</td></tr>`;
  return `<table style="margin-top:6px"><thead><tr><th></th><th>Point</th><th>X (m)</th><th>Y (m)</th></tr></thead><tbody>
   ${c.guerite.map(p=>row('Guérite',p)).join('')}${c.massif.map(p=>row('Massif M1',p)).join('')}</tbody></table>`}
function coordBloc(n){
  const c=D.coord&&D.coord.guerites[String(n)];if(!c)return '';
  return `<h2 style="margin-top:16px">Implantation topographique</h2>${miniPlan(c)}${c.note?`<div class="small" style="color:var(--warn)">${esc(c.note)}</div>`:''}
   ${coordTable(c)}<div style="margin-top:8px;display:flex;gap:8px;flex-wrap:wrap"><button class="btn" onclick="copierCoord(${n})">Copier les coordonnées</button>
   <a class="btn" style="text-decoration:none" href="/api/guerites/coordonnees.xlsx?g=${n}">Excel</a></div>
   <div class="small" style="margin-top:4px">Point du fichier sentry_box.txt (guérite n° ${c.num_fichier} dans le fichier).</div>`}
function copierCoord(n){const c=D.coord.guerites[String(n)];
  const txt=[...c.guerite.map(p=>['G'+pad(n),'Guérite',p.pt,p.x.toFixed(3),p.y.toFixed(3)]),...c.massif.map(p=>['G'+pad(n),'Massif M1',p.pt,p.x.toFixed(3),p.y.toFixed(3)])].map(r=>r.join('\t')).join('\n');
  navigator.clipboard.writeText(txt).then(()=>alert('Coordonnées copiées (collez-les dans Excel).'),()=>alert(txt))}
async function affecter(key){try{await api('/api/guerites/affecter',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({rfi:key,guerites:$('af_'+key).value})});await load()}catch(e){alert(e.message)}}
load().catch(e=>{$('svgBox').innerHTML=`<div style="color:var(--err)">${esc(e.message)}</div>`});
</script></body></html>"""
