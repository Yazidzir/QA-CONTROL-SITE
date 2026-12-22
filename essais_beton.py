"""Page « Essais béton » : PV d'écrasement du laboratoire (LTPS) classés par ouvrage selon la
« destination du béton ». Un PV peut avoir plusieurs destinations : il apparaît alors dans chaque
ouvrage concerné. Données dans essais_beton/essais.json (lues sur les scans), PDF dans essais_beton/pdf/,
corrections de classement faites dans la page dans essais_beton/corrections.json."""
import io
import json
import os
import re

from flask import jsonify, render_template_string, request, send_file

import auth
import reseau
import signes

DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "essais_beton")
PDF_DIR = os.path.join(DIR, "pdf")
DATA = os.path.join(DIR, "essais.json")
CORR = os.path.join(DIR, "corrections.json")

OUVRAGES = {
    "212": "Champ PV (micro-pieux)", "291": "Clôture Zimmerman", "270": "Poste de garde",
    "241": "Bâtiment administratif", "220": "Bâtiment auxiliaire", "242": "Bâtiment magasin / atelier",
    "230": "Poste d'évacuation 30 kV", "250": "Skids (transfo-onduleur)", "800": "Bâtiment de commande / relayage (220 kV)",
    "410": "Transformateurs 220/30 kV", "400": "Bâche à eau",
}


def _load_json(p, default):
    if os.path.exists(p):
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    return default


def load():
    items = _load_json(DATA, [])
    corr = _load_json(CORR, {})
    for it in items:
        c = corr.get(it["fichier"])
        if c:
            for i, p in enumerate(it["parties"]):
                if str(i) in c:
                    p["ouvrage"] = c[str(i)]
                    p["corrige"] = True
            it["ouvrages"] = sorted({p["ouvrage"] for p in it["parties"]})
        it["voir"] = signes.view_url(os.path.join(PDF_DIR, it["fichier"]))
    return items


def prelevements(items):
    """Regroupe le PV à 7 j et celui à 28 j d'un même prélèvement (même n° de base et même destination)."""
    groups = {}
    for it in items:
        key = (it["pv_base"], it["destination"])
        g = groups.setdefault(key, {"pv": it["pv_base"], "destination": it["destination"], "parties": it["parties"],
                                    "ouvrages": it["ouvrages"], "zones": it["zones"], "confection": "",
                                    "dosage": it.get("dosage", ""), "essais": []})
        g["essais"].append({k: it.get(k) for k in ("id", "pv", "date", "ecrasement", "age", "rc", "resistances",
                                                     "fichier", "voir")})
        if it.get("confection") and not g["confection"]:
            g["confection"] = it["confection"]
        if not g["dosage"]:
            g["dosage"] = it.get("dosage", "")
    out = list(groups.values())
    for g in out:
        g["essais"].sort(key=lambda e: e["age"] or 0)
    return out


def register(app):

    @app.route("/essais-beton")
    def essais_page():
        return render_template_string(PAGE)

    @app.route("/api/essais-beton")
    def api_essais():
        items = load()
        return jsonify({"prelevements": prelevements(items), "nb_pv": len(items), "ouvrages": OUVRAGES,
                        "dossier": PDF_DIR})

    @app.route("/api/essais-beton/classer", methods=["POST"])
    def api_essais_classer():
        d = request.get_json() or {}
        code = str(d.get("ouvrage", "")).strip()
        if code not in OUVRAGES:
            return jsonify({"error": "Ouvrage inconnu"}), 400
        fichiers = [os.path.basename(f) for f in d.get("fichiers", [])]
        partie = str(int(d.get("partie", 0)))
        with reseau.LOCK:
            corr = _load_json(CORR, {})
            for f in fichiers:
                corr.setdefault(f, {})[partie] = code
            with open(CORR, "w", encoding="utf-8") as fh:
                json.dump(corr, fh, ensure_ascii=False, indent=1)
        auth.log_action("essais béton : classement", f"{', '.join(fichiers)} partie {partie} -> {code}")
        return jsonify({"ok": True})

    @app.route("/api/essais-beton/excel")
    def api_essais_excel():
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
        code = request.args.get("ouvrage", "")
        items = load()
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Essais béton"
        head = ["Ouvrage", "Élément", "N° PV", "Date PV", "Destination du béton", "Coulage (confection)",
                "Écrasement", "Âge (j)", "R1 (MPa)", "R2 (MPa)", "R3 (MPa)", "RC moyenne (MPa)", "Dosage", "Fichier"]
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1D2330")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        rows = []
        for it in items:
            for p in it["parties"]:
                if code and p["ouvrage"] != code:
                    continue
                r = (it.get("resistances") or []) + [None, None, None]
                rows.append([f'{p["ouvrage"]} {OUVRAGES.get(p["ouvrage"], "")}', p["element"], it["pv"], it["date"],
                             it["destination"], it.get("confection", ""), it.get("ecrasement", ""), it.get("age"),
                             r[0], r[1], r[2], it.get("rc"), it.get("dosage", ""), it["fichier"]])
        rows.sort(key=lambda r: (r[0], r[1], _num(r[2])))
        for r in rows:
            ws.append(r)
        for col, w in zip("ABCDEFGHIJKLMN", (30, 16, 9, 11, 70, 12, 12, 7, 9, 9, 9, 11, 11, 60)):
            ws.column_dimensions[col].width = w
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        name = f"essais_beton{'_' + code if code else ''}.xlsx"
        return send_file(buf, as_attachment=True, download_name=name,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


def _num(pv):
    m = re.match(r"(\d+)", str(pv))
    return (int(m.group(1)) if m else 0, str(pv))


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Essais béton</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1350px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin-bottom:16px}
h2{font-size:16px;margin:0 0 4px}h3{font-size:14px;margin:18px 0 6px;color:#33415c}
.small{color:var(--mut);font-size:12.5px}
input,select{padding:7px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff}
label{font-size:12px;color:var(--mut);display:block;margin-bottom:3px}
.row{display:flex;gap:12px;align-items:flex-end;flex-wrap:wrap}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:7px 12px;font:inherit;font-size:12.5px;font-weight:600;cursor:pointer;white-space:nowrap;text-decoration:none}
.btn.sec{background:#eef2f7;color:var(--ink)}
.chips{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}
.oc{border:1px solid var(--line);background:#fff;border-radius:999px;padding:6px 13px;cursor:pointer;font-size:13px}
.oc.on{background:#1d2330;color:#fff;border-color:#1d2330}.oc b{color:var(--acc);margin-left:4px}.oc.on b{color:#9fc3ff}
.stats{display:flex;gap:12px;flex-wrap:wrap;margin:10px 0 4px}
.st{background:#f7f9fc;border:1px solid var(--line);border-radius:8px;padding:8px 14px;min-width:130px}
.st .v{font-size:19px;font-weight:700}.st .l{font-size:11.5px;color:var(--mut)}
table{width:100%;border-collapse:collapse;font-size:13px}
th{text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:7px 6px;border-bottom:2px solid var(--line);white-space:nowrap}
td{padding:7px 6px;border-bottom:1px solid var(--line);vertical-align:top}
tr:hover td{background:#fafbfd}
.rc{display:inline-block;min-width:118px;border:1px solid var(--line);border-radius:6px;padding:3px 7px;cursor:pointer;background:#fff;text-align:left}
.rc:hover{border-color:var(--acc)}.rc b{font-size:14px}.rc .small{display:block;font-size:11px}
.tag{display:inline-block;background:#fff4e5;color:var(--warn);border-radius:999px;padding:1px 8px;font-size:11.5px;margin:2px 4px 0 0;white-space:nowrap}
.tag.z{background:#e8f0fd;color:#1f4f9a}.tag.c{background:#e7f6ee;color:var(--ok)}
.part{display:block}.part.other{color:var(--mut)}
a.l{color:var(--acc);cursor:pointer;font-size:12px}
.none{color:var(--mut);font-style:italic}
</style></head><body>
<header><h1>Essais béton</h1><span class="small" style="color:#aab3c5">PV d'écrasement LTPS classés par destination du béton</span><span class="sp"></span>
<button onclick="location.href='/'">Générateur RFI</button><button onclick="location.href='/registre'">Registre</button><button onclick="location.href='/logout'">Déconnexion</button></header>
<main>
<div class="chips" id="ocs"></div>
<div class="card">
 <div class="row">
  <div style="flex:1;min-width:240px"><label>Rechercher (n° PV, destination, champ, tronçon…)</label><input id="q" style="width:100%" oninput="render()" placeholder="ex : 05A, C6-C5, skid 08, 178"></div>
  <div><label>Élément</label><select id="el" onchange="render()"></select></div>
  <div id="zoneBox"><label>Champ</label><select id="zo" onchange="render()"></select></div>
  <div><label>Trier par</label><select id="tri" onchange="render()"><option value="pv">N° de PV</option><option value="date">Date de coulage</option><option value="rc">Résistance 28 j</option></select></div>
  <a class="btn sec" id="xls" href="#">Exporter en Excel</a>
 </div>
 <div class="stats" id="stats"></div>
</div>
<div id="list"></div>
<p class="small">Chaque ligne est un prélèvement : son PV à 7 jours et son PV à 28 jours (n° avec « ' »). Cliquez sur une résistance pour voir le PV scanné.
Un PV qui a plusieurs destinations apparaît dans chaque ouvrage concerné (repère orange « aussi … »). Les PDF sont rangés dans <span id="dir"></span>.</p>
</main>
<div id="viewer" hidden style="position:fixed;inset:0;background:#0009;z-index:20" onclick="if(event.target===this)closeView()">
 <div style="background:#fff;border-radius:10px;width:min(1100px,96vw);height:94vh;margin:3vh auto;display:flex;flex-direction:column;overflow:hidden">
  <div style="display:flex;align-items:center;gap:10px;padding:10px 14px;border-bottom:1px solid var(--line)"><b id="vTitle" style="flex:1;font-size:13.5px"></b>
   <a id="vOpen" class="btn sec" target="_blank">Ouvrir dans un onglet</a><button class="btn" onclick="closeView()">Fermer</button></div>
  <iframe id="vFrame" style="flex:1;border:0;width:100%"></iframe></div></div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const J=s=>esc(JSON.stringify(s));
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
let D=null,CUR=localStorage.getItem('essais_ouv')||'';
function view(url,title){$('vTitle').textContent=title;$('vFrame').src=url;$('vOpen').href=url;$('viewer').hidden=false}
function closeView(){$('viewer').hidden=true;$('vFrame').src='about:blank'}
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeView()});
const num=s=>parseInt(String(s).match(/\d+/)||0);
const dkey=s=>s?s.split('/').reverse().join(''):'';
const r28=g=>{const e=g.essais.filter(e=>e.age>=20&&e.rc);return e.length?e[e.length-1].rc:null};
const r7=g=>{const e=g.essais.find(e=>e.age<20&&e.rc);return e?e.rc:null};
function partsOf(g){return CUR?g.parties.filter(p=>p.ouvrage===CUR):g.parties}
async function load(){D=await api('/api/essais-beton');$('dir').textContent=D.dossier;if(CUR&&!D.ouvrages[CUR])CUR='';render()}
function render(){
  const cnt={};D.prelevements.forEach(g=>g.ouvrages.forEach(o=>cnt[o]=(cnt[o]||0)+1));
  const codes=Object.keys(D.ouvrages).filter(c=>cnt[c]).sort((a,b)=>cnt[b]-cnt[a]);
  $('ocs').innerHTML=`<span class="oc ${CUR?'':'on'}" onclick="pick('')">Tous les ouvrages <b>${D.prelevements.length}</b></span>`+
    codes.map(c=>`<span class="oc ${c===CUR?'on':''}" onclick="pick('${c}')">${c} — ${esc(D.ouvrages[c])} <b>${cnt[c]}</b></span>`).join('');
  $('xls').href='/api/essais-beton/excel'+(CUR?'?ouvrage='+CUR:'');
  let G=D.prelevements.filter(g=>!CUR||g.ouvrages.includes(CUR));
  // listes de filtres
  const els=[...new Set(G.flatMap(g=>partsOf(g).map(p=>p.element)))].sort();
  const keepEl=$('el').value;$('el').innerHTML='<option value="">Tous</option>'+els.map(e=>`<option>${esc(e)}</option>`).join('');$('el').value=els.includes(keepEl)?keepEl:'';
  const zs=[...new Set(G.flatMap(g=>g.zones))].sort();
  $('zoneBox').style.display=zs.length?'':'none';
  const keepZo=$('zo').value;$('zo').innerHTML='<option value="">Tous</option>'+zs.map(z=>`<option>${z}</option>`).join('');$('zo').value=zs.includes(keepZo)?keepZo:'';
  const el=$('el').value,zo=$('zo').value,q=$('q').value.trim().toLowerCase().replace(/\s+/g,'');
  G=G.filter(g=>(!el||partsOf(g).some(p=>p.element===el))&&(!zo||g.zones.includes(zo))&&
    (!q||(g.pv+' '+g.destination+' '+g.zones.join(' ')+' '+g.essais.map(e=>e.pv).join(' ')).toLowerCase().replace(/\s+/g,'').includes(q)));
  const tri=$('tri').value;
  G.sort((a,b)=>tri==='date'?dkey(a.confection).localeCompare(dkey(b.confection)):tri==='rc'?(r28(a)??99)-(r28(b)??99):num(a.pv)-num(b.pv)||a.pv.localeCompare(b.pv));
  // stats
  const v28=G.map(r28).filter(v=>v!=null),v7=G.map(r7).filter(v=>v!=null);
  const avg=a=>a.length?(a.reduce((s,x)=>s+x,0)/a.length).toFixed(1):'–';
  const nPV=G.reduce((s,g)=>s+g.essais.length,0);
  $('stats').innerHTML=[[G.length,'prélèvements'],[nPV,'PV'],[avg(v7)+' MPa','moyenne à 7 j'],[avg(v28)+' MPa','moyenne à 28 j'],
    [(v28.length?Math.min(...v28).toFixed(1):'–')+' MPa','minimum à 28 j'],[G.filter(g=>!r28(g)).length,'sans résultat à 28 j']]
    .map(([v,l])=>`<div class="st"><div class="v">${v}</div><div class="l">${l}</div></div>`).join('');
  // groupement par ouvrage puis élément
  const groups={};
  G.forEach(g=>partsOf(g).forEach((p,i)=>{if(el&&p.element!==el)return;const k=(CUR?'':p.ouvrage+' — '+(D.ouvrages[p.ouvrage]||p.ouvrage)+' · ')+p.element;(groups[k]=groups[k]||[]).includes(g)||groups[k].push(g)}));
  const keys=Object.keys(groups).sort();
  if(!keys.length){$('list').innerHTML='<div class="card none">Aucun PV ne correspond.</div>';return}
  $('list').innerHTML=keys.map(k=>`<div class="card"><h2>${esc(k)} <span class="small">· ${groups[k].length} prélèvement(s)</span></h2>
   <table><thead><tr><th style="width:70px">PV</th><th>Destination du béton</th><th style="width:100px">Coulage</th><th style="width:140px">7 jours</th><th style="width:140px">28 jours</th><th style="width:90px">Dosage</th><th style="width:70px"></th></tr></thead><tbody>`+
   groups[k].map(row).join('')+'</tbody></table></div>').join('');
}
function pick(c){CUR=c;localStorage.setItem('essais_ouv',c);render();scrollTo(0,0)}
function rcCell(e){if(!e)return '<span class="none">—</span>';
  const t=`PV ${e.pv} du ${e.date}`;
  return `<span class="rc" onclick="view(${J(e.voir)},${J(t)})" title="Voir le PV scanné"><b>${e.rc!=null?e.rc.toFixed(1)+' MPa':'page 2 vide'}</b><span class="small">PV ${esc(e.pv)} · ${e.age??'?'} j${e.resistances&&e.resistances.length?' · '+e.resistances.map(x=>x.toFixed(1)).join(' / '):''}</span></span>`}
function row(g){
  const e7=g.essais.filter(e=>e.age<20),e28=g.essais.filter(e=>e.age>=20);
  const multi=g.parties.length>1;
  const dest=multi?g.parties.map((p,i)=>`<span class="part ${CUR&&p.ouvrage!==CUR?'other':''}">${i+1}. ${esc(p.texte)} ${p.ouvrage!==CUR&&CUR?`<span class="tag">aussi ${p.ouvrage} ${esc(D.ouvrages[p.ouvrage]||'')}</span>`:''}${p.corrige?'<span class="tag c">classement corrigé</span>':''}</span>`).join('')
    :esc(g.destination)+(g.parties[0].corrige?' <span class="tag c">classement corrigé</span>':'');
  const zt=g.zones.length&&(g.ouvrages.includes('212'))?'<br>'+g.zones.map(z=>`<span class="tag z">${z}</span>`).join(''):'';
  const multiTag=!CUR&&g.ouvrages.length>1?'<br>'+g.ouvrages.map(o=>`<span class="tag">${o} ${esc(D.ouvrages[o]||'')}</span>`).join(''):'';
  const cell=a=>a.length?a.map(rcCell).join('<br>'):'<span class="none">—</span>';
  return `<tr><td><b>${esc(g.pv)}</b></td><td>${dest}${zt}${multiTag}</td><td>${esc(g.confection)||'<span class="none">?</span>'}</td><td>${cell(e7)}</td><td>${cell(e28)}</td><td class="small">${esc(g.dosage)}</td>
   <td><a class="l" onclick='reclass(${J(g.essais.map(e=>e.fichier))},${J(g.parties)})'>Classer…</a></td></tr>`}
async function reclass(fichiers,parties){
  let i=0;
  if(parties.length>1){const s=prompt('Ce PV a plusieurs destinations :\n'+parties.map((p,k)=>`${k+1}. ${p.texte}  →  ${p.ouvrage}`).join('\n')+'\n\nNuméro de la destination à reclasser :','1');if(!s)return;i=parseInt(s)-1;if(!(i>=0&&i<parties.length))return}
  const list=Object.entries(D.ouvrages).map(([c,l])=>`${c} = ${l}`).join('\n');
  const c=prompt(`« ${parties[i].texte} »\nest classé dans l'ouvrage ${parties[i].ouvrage}.\n\nNouvel ouvrage (code) :\n${list}`,parties[i].ouvrage);
  if(!c||c===parties[i].ouvrage)return;
  try{await api('/api/essais-beton/classer',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fichiers,partie:i,ouvrage:c.trim()})});await load()}catch(e){alert(e.message)}
}
load().catch(e=>{$('list').innerHTML=`<div class="card" style="color:var(--err)">${esc(e.message)}</div>`});
</script></body></html>"""
