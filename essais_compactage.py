"""Page « Essais compactage » : PV de contrôle de compactage du laboratoire (LTPS, gamma-densimètre)
classés par ouvrage, bâtiment et couche. Chaque essai est souvent scanné en plusieurs exemplaires :
les copies identiques sont regroupées en un seul essai. Données dans essais_compactage/essais.json
(lues sur les scans de E:\\compactage), PDF remis à l'endroit dans essais_compactage/pdf/, corrections
de classement faites dans la page dans essais_compactage/corrections.json."""
import io
import json
import os

from flask import jsonify, render_template_string, request, send_file

import auth
import reseau
import signes

DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "essais_compactage")
PDF_DIR = os.path.join(DIR, "pdf")
DATA = os.path.join(DIR, "essais.json")
CORR = os.path.join(DIR, "corrections.json")

OUVRAGES = {
    "242": "Bâtiment magasin / atelier", "800": "Bâtiment de commande / relayage (220 kV)",
    "241": "Bâtiment administratif", "220": "Bâtiment auxiliaire", "270": "Poste de garde",
    "230": "Poste d'évacuation 30 kV", "250": "Skids (transfo-onduleur)", "212": "Champ PV",
    "291": "Clôture", "410": "Transformateurs 220/30 kV", "400": "Bâche à eau",
}
BATIMENTS = {"242": ["Magasin / atelier"], "800": ["Bâtiment de commande", "Bâtiment de relayage", "Poste 220 kV"]}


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
            it.update(ouvrage=c["ouvrage"], batiment=c["batiment"], corrige=True)
        it["voir"] = signes.view_url(os.path.join(PDF_DIR, it["fichier"]))
    return items


def essais(items):
    """Un essai = les copies scannées d'un même PV (même ouvrage, bâtiment, couche, date et mêmes mesures)."""
    groups = {}
    for it in items:
        key = (it["ouvrage"], it["batiment"], it["couche"], it["materiau"], it["date"], json.dumps(it["compacite"]))
        g = groups.get(key)
        if not g:
            g = groups[key] = {k: it.get(k) for k in (
                "ouvrage", "batiment", "couche", "materiau", "libelle", "date", "date_note", "controle", "points",
                "teneur", "densite", "densite_ref", "compacite", "compacite_min", "compacite_moy", "commentaire",
                "rfi", "corrige")}
            g["copies"] = []
        g["copies"].append({"fichier": it["fichier"], "original": it.get("original"), "voir": it["voir"]})
    return list(groups.values())


def register(app):

    @app.route("/essais-compactage")
    def compactage_page():
        return render_template_string(PAGE)

    @app.route("/api/essais-compactage")
    def api_compactage():
        items = load()
        return jsonify({"essais": essais(items), "nb_pv": len(items), "ouvrages": OUVRAGES, "batiments": BATIMENTS,
                        "dossier": PDF_DIR})

    @app.route("/api/essais-compactage/classer", methods=["POST"])
    def api_compactage_classer():
        d = request.get_json() or {}
        code = str(d.get("ouvrage", "")).strip()
        bat = str(d.get("batiment", "")).strip()[:80]
        if code not in OUVRAGES:
            return jsonify({"error": "Ouvrage inconnu"}), 400
        if not bat:
            return jsonify({"error": "Indiquez le bâtiment"}), 400
        fichiers = [os.path.basename(f) for f in d.get("fichiers", [])]
        with reseau.LOCK:
            corr = _load_json(CORR, {})
            for f in fichiers:
                corr[f] = {"ouvrage": code, "batiment": bat}
            with open(CORR, "w", encoding="utf-8") as fh:
                json.dump(corr, fh, ensure_ascii=False, indent=1)
        auth.log_action("essais compactage : classement", f"{', '.join(fichiers)} -> {code} {bat}")
        return jsonify({"ok": True})

    @app.route("/api/essais-compactage/excel")
    def api_compactage_excel():
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        code = request.args.get("ouvrage", "")
        E = [e for e in essais(load()) if not code or e["ouvrage"] == code]
        E.sort(key=lambda e: (e["ouvrage"], e["batiment"], e["materiau"] == "GNT", e["couche"]))
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Essais compactage"
        n = max([len(e["compacite"]) for e in E] + [1])
        head = ["Ouvrage", "Bâtiment", "Couche", "Matériau", "Date essai", "RFI", "Date RFI", "Nb points",
                "Densité réf. (t/m³)", "Compacité min (%)", "Compacité moy. (%)"] + \
               [f"Pt {i + 1} : W % / d / C %" for i in range(n)] + ["Commentaire labo", "Remarque", "Copies (fichiers)"]
        ws.append(head)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1D2330")
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for e in E:
            pts = []
            for i in range(n):
                if i < len(e["compacite"]):
                    w = e["teneur"][i] if i < len(e["teneur"]) else ""
                    dd = e["densite"][i] if i < len(e["densite"]) else ""
                    pts.append(f"{w} / {dd} / {e['compacite'][i]}")
                else:
                    pts.append("")
            r = e["rfi"] or {}
            ws.append([f'{e["ouvrage"]} {OUVRAGES.get(e["ouvrage"], "")}', e["batiment"], e["couche"], e["materiau"],
                       e["date"], r.get("code", ""), r.get("date", ""), e["points"], e["densite_ref"],
                       e["compacite_min"], e["compacite_moy"]] + pts +
                      [e["commentaire"], e.get("date_note") or "", ", ".join(c["fichier"] for c in e["copies"])])
        widths = [30, 22, 8, 10, 12, 14, 11, 9, 11, 11, 11] + [17] * n + [22, 50, 60]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return send_file(buf, as_attachment=True, download_name=f"essais_compactage{'_' + code if code else ''}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Essais compactage</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1350px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin-bottom:16px}
h2{font-size:16px;margin:0 0 8px}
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
td{padding:8px 6px;border-bottom:1px solid var(--line);vertical-align:top}
tr:hover td{background:#fafbfd}
.pts{display:flex;gap:4px;flex-wrap:wrap}
.pt{border:1px solid var(--line);border-radius:6px;padding:2px 6px;text-align:center;min-width:46px;background:#fff}
.pt b{display:block;font-size:13px}.pt span{display:block;font-size:10.5px;color:var(--mut);white-space:nowrap}
.tag{display:inline-block;border-radius:999px;padding:1px 8px;font-size:11.5px;margin:2px 4px 0 0;white-space:nowrap}
.tag.ok{background:#e7f6ee;color:var(--ok)}.tag.w{background:#fff4e5;color:var(--warn);white-space:normal;border-radius:6px;max-width:230px}
td:first-child{min-width:150px}.tag.r{background:#e8f0fd;color:#1f4f9a}.tag.c{background:#f1ecfb;color:#5b3aa0}
a.l{color:var(--acc);cursor:pointer;font-size:12px;display:inline-block;margin:1px 6px 1px 0}
.none{color:var(--mut);font-style:italic}
</style></head><body>
<header><h1>Essais compactage</h1><span class="small" style="color:#aab3c5">PV de contrôle de compactage LTPS (gamma-densimètre) classés par ouvrage, bâtiment et couche</span><span class="sp"></span>
<button onclick="location.href='/'">Générateur RFI</button><button onclick="location.href='/essais-beton'">Essais béton</button><button onclick="location.href='/logout'">Déconnexion</button></header>
<main>
<div class="chips" id="ocs"></div>
<div class="card">
 <div class="row">
  <div style="flex:1;min-width:220px"><label>Rechercher (couche, date, RFI…)</label><input id="q" style="width:100%" oninput="render()" placeholder="ex : 3e couche, 800-024, GNT"></div>
  <div><label>Bâtiment</label><select id="bat" onchange="render()"></select></div>
  <div><label>Matériau</label><select id="mat" onchange="render()"><option value="">Tous</option><option>Tuf</option><option>GNT</option></select></div>
  <a class="btn sec" id="xls" href="#">Exporter en Excel</a>
 </div>
 <div class="stats" id="stats"></div>
</div>
<div id="list"></div>
<p class="small">Chaque ligne est un essai (une couche contrôlée). Les mêmes PV scannés plusieurs fois sont regroupés : « copie 1, 2… » ouvre chaque scan.
W = teneur en eau (%), d = densité sèche mesurée (t/m³), C = compacité (%) = d / densité de référence. Les PDF remis à l'endroit sont dans <span id="dir"></span>.</p>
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
let D=null,CUR=localStorage.getItem('compactage_ouv')||'';
function view(url,title){$('vTitle').textContent=title;$('vFrame').src=url;$('vOpen').href=url;$('viewer').hidden=false}
function closeView(){$('viewer').hidden=true;$('vFrame').src='about:blank'}
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeView()});
const dkey=s=>s?s.split('/').reverse().join(''):'';
const fx=(v,n)=>v==null||v===''?'–':Number(v).toFixed(n);
async function load(){D=await api('/api/essais-compactage');$('dir').textContent=D.dossier;if(CUR&&!D.essais.some(e=>e.ouvrage===CUR))CUR='';render()}
function render(){
  const cnt={};D.essais.forEach(e=>cnt[e.ouvrage]=(cnt[e.ouvrage]||0)+1);
  $('ocs').innerHTML=`<span class="oc ${CUR?'':'on'}" onclick="pick('')">Tous les ouvrages <b>${D.essais.length}</b></span>`+
    Object.keys(cnt).sort().map(c=>`<span class="oc ${c===CUR?'on':''}" onclick="pick('${c}')">${c} — ${esc(D.ouvrages[c]||'')} <b>${cnt[c]}</b></span>`).join('');
  $('xls').href='/api/essais-compactage/excel'+(CUR?'?ouvrage='+CUR:'');
  let E=D.essais.filter(e=>!CUR||e.ouvrage===CUR);
  const bats=[...new Set(E.map(e=>e.batiment))].sort();
  const kb=$('bat').value;$('bat').innerHTML='<option value="">Tous</option>'+bats.map(b=>`<option>${esc(b)}</option>`).join('');$('bat').value=bats.includes(kb)?kb:'';
  const bat=$('bat').value,mat=$('mat').value,q=$('q').value.trim().toLowerCase().replace(/\s+/g,'');
  E=E.filter(e=>(!bat||e.batiment===bat)&&(!mat||e.materiau===mat)&&(!q||[e.libelle,e.date,e.batiment,e.materiau,e.rfi&&e.rfi.code,e.rfi&&e.rfi.nom,e.couche+'ecouche'].join(' ').toLowerCase().replace(/\s+/g,'').includes(q)));
  const cm=E.map(e=>e.compacite_min).filter(v=>v!=null);
  $('stats').innerHTML=[[E.length,'essais (couches)'],[E.reduce((s,e)=>s+e.copies.length,0),'PV scannés'],[E.reduce((s,e)=>s+(e.points||0),0),'points de mesure'],
    [(cm.length?Math.min(...cm):'–')+' %','compacité la plus faible'],[E.filter(e=>e.rfi).length+' / '+E.length,'rattachés à un RFI']]
    .map(([v,l])=>`<div class="st"><div class="v">${v}</div><div class="l">${l}</div></div>`).join('');
  const groups={};
  E.forEach(e=>{const k=(CUR?'':e.ouvrage+' — ')+e.batiment;(groups[k]=groups[k]||[]).push(e)});
  const keys=Object.keys(groups).sort();
  if(!keys.length){$('list').innerHTML='<div class="card none">Aucun essai ne correspond.</div>';return}
  $('list').innerHTML=keys.map(k=>{const G=groups[k].sort((a,b)=>(a.materiau==='GNT')-(b.materiau==='GNT')||a.couche-b.couche||dkey(a.date).localeCompare(dkey(b.date)));
    return `<div class="card"><h2>${esc(k)} <span class="small">· ${G.length} couche(s) contrôlée(s)</span></h2>
   <table><thead><tr><th>Couche</th><th>Date essai</th><th>RFI</th><th>Mesures par point (W % · d · C %)</th><th>Densité réf.</th><th>Compacité</th><th>Résultat labo</th><th>PV</th></tr></thead><tbody>`+
   G.map(row).join('')+'</tbody></table></div>'}).join('');
}
function pick(c){CUR=c;localStorage.setItem('compactage_ouv',c);render();scrollTo(0,0)}
function row(e){
  const pts=e.compacite.map((c,i)=>`<div class="pt" title="Point ${i+1}"><b>${c} %</b><span>W ${fx(e.teneur[i],2)}</span><span>d ${fx(e.densite[i],2)}</span></div>`).join('');
  const r=e.rfi?`<span class="tag r" title="${esc(e.rfi.nom)}">${esc(e.rfi.code)}</span><div class="small">du ${esc(e.rfi.date)}</div>`:'<span class="none">non trouvé</span>';
  const copies=e.copies.map((c,i)=>`<a class="l" onclick='view(${J(c.voir)},${J(e.libelle+" – "+e.batiment+" – "+c.fichier)})'>copie ${i+1}</a>`).join('');
  return `<tr><td><b>${esc(e.libelle)}</b>${e.corrige?'<br><span class="tag c">classement corrigé</span>':''}</td>
   <td>${esc(e.date)||'<span class="none">?</span>'}${e.date_note?`<br><span class="tag w" title="${esc(e.date_note)}">⚠ ${esc(e.date_note)}</span>`:''}</td>
   <td>${r}</td><td><div class="pts">${pts}</div></td><td>${fx(e.densite_ref,2)} t/m³</td>
   <td><b>min ${e.compacite_min} %</b><div class="small">moy. ${fx(e.compacite_moy,1)} %</div></td>
   <td><span class="tag ok">${esc(e.commentaire)}</span></td>
   <td>${copies}<br><a class="l" onclick='reclass(${J(e.copies.map(c=>c.fichier))},${J(e.ouvrage)},${J(e.batiment)})'>Classer…</a></td></tr>`}
async function reclass(fichiers,ouv,bat){
  const list=Object.entries(D.ouvrages).map(([c,l])=>`${c} = ${l}`).join('\n');
  const c=prompt(`Cet essai est classé dans l'ouvrage ${ouv} (${bat}).\n\nNouvel ouvrage (code) :\n${list}`,ouv);if(!c)return;
  const bs=(D.batiments[c.trim()]||[]);
  const b=prompt('Bâtiment / zone :'+(bs.length?'\n'+bs.join('\n'):''),c.trim()===ouv?bat:(bs[0]||''));if(!b)return;
  try{await api('/api/essais-compactage/classer',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({fichiers,ouvrage:c.trim(),batiment:b.trim()})});await load()}catch(e){alert(e.message)}
}
load().catch(e=>{$('list').innerHTML=`<div class="card" style="color:var(--err)">${esc(e.message)}</div>`});
</script></body></html>"""
