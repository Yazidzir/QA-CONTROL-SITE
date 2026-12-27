"""Page « Suivi des réceptions » : les 3 fichiers de suivi du rapport mensuel (structures porteuses galvanisées,
câbles, panneaux) affichés dans le navigateur, avec pour chaque livraison le RFI qui la couvre (structures),
et deux téléchargements Excel :
  - le fichier de suivi d'origine, tel quel ;
  - la liste affichée (livraisons + RFI, et pour les structures le récapitulatif reçu / projet par profil).
"""
import datetime as dt
import io
import os

from flask import jsonify, render_template_string, request, send_file

import structures
import suivi

NOMS = {"structure": "Structures porteuses galvanisées", "cable": "Câbles", "panneau": "Panneaux solaires"}


def _donnees(app, cfg, kind):
    path, items = suivi.livraisons(cfg, kind)
    if kind == "structure":
        f = app.extensions.get("suivi_structure_rfis")
        if f:
            suivi.mark_covered(items, f(cfg))
    items.sort(key=lambda x: x["date"], reverse=True)
    recap = []
    if kind == "structure":
        _, pro = structures.profils(cfg)
        recap = [{k: p.get(k) for k in ("code", "nom_fr", "longueur", "poids", "projet", "recu")} for p in pro]
    return path, items, recap


def _excel(kind, path, items, recap):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Livraisons"
    bold, head = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1D2330")
    jaune = PatternFill("solid", fgColor="FFF4CC")
    ws.append([f"Suivi des réceptions – {NOMS[kind]}"])
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([f"Source : {os.path.basename(path) if path else '—'} – extrait le {dt.datetime.now():%d/%m/%Y %H:%M}"])
    ws.append([])
    if kind == "structure":
        cols = ["Date", "Profil", "Désignation", "Quantité", "Unité", "Fournisseur", "RFI"]
        row = lambda it: [it["date"], it["code"], it["designation"], it["qty"], it["unit"], it.get("fournisseur", ""),
                          f"212-{it['rfi']}" if it.get("rfi") else "sans RFI"]
    elif kind == "cable":
        cols = ["Date", "Désignation", "Fourniture", "Quantité", "Unité", "Touret", "BL", "Fournisseur"]
        row = lambda it: [it["date"], it["designation"], it.get("fourniture", ""), it["qty"], it["unit"],
                          it.get("touret", ""), it.get("bl", ""), it.get("fournisseur", "")]
    else:
        cols = ["Date d'arrivée", "Lot", "Conteneur", "Palettes", "Modules", "Bon", "Retour conteneur"]
        row = lambda it: [it["date"], it.get("lot", ""), it.get("conteneur", ""), it["qty"], it.get("modules"),
                          it.get("bon_doc", ""), it.get("retour", "")]
    ws.append(cols)
    for c in ws[ws.max_row]:
        c.font, c.fill = bold, head
    for it in items:
        v = row(it)
        v[0] = dt.date.fromisoformat(v[0]) if v[0] else None
        if kind == "panneau" and v[-1]:
            try:
                v[-1] = dt.date.fromisoformat(v[-1])
            except ValueError:
                pass
        ws.append(v)
        for c in ws[ws.max_row]:
            if isinstance(c.value, dt.date):
                c.number_format = "DD/MM/YYYY"
        if kind == "structure" and v[-1] == "sans RFI":
            for c in ws[ws.max_row]:
                c.fill = jaune
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:{get_column_letter(len(cols))}{ws.max_row}"
    for i, _ in enumerate(cols, 1):
        L = get_column_letter(i)
        ws.column_dimensions[L].width = min(60, max(11, *(len(str(c.value or "")) + 2 for c in ws[L][3:])))
    if recap:
        r = wb.create_sheet("Récapitulatif profils")
        r.append(["Profil", "Pièce", "Longueur (mm)", "Poids unitaire (kg)", "Quantité projet", "Quantité reçue",
                  "Reste à recevoir", "% reçu", "Poids reçu (kg)"])
        for c in r[1]:
            c.font, c.fill = bold, head
        for p in recap:
            n = r.max_row + 1
            r.append([p["code"], p["nom_fr"], p["longueur"], p["poids"], p["projet"], p["recu"],
                      f"=E{n}-F{n}", f"=IF(E{n},F{n}/E{n},0)", f"=D{n}*F{n}"])
            r[f"H{n}"].number_format = "0.0%"
            r[f"I{n}"].number_format = "#,##0"
        n = r.max_row
        r.append(["TOTAL", "", "", "", f"=SUM(E2:E{n})", f"=SUM(F2:F{n})", f"=SUM(G2:G{n})",
                  f"=IF(E{n+1},F{n+1}/E{n+1},0)", f"=SUM(I2:I{n})"])
        for c in r[r.max_row]:
            c.font = Font(bold=True)
        r[f"H{r.max_row}"].number_format = "0.0%"
        r[f"I{r.max_row}"].number_format = "#,##0"
        for L, w in zip("ABCDEFGHI", (10, 22, 14, 18, 16, 16, 18, 10, 16)):
            r.column_dimensions[L].width = w
        for row_ in r.iter_rows(min_row=2):
            for c in row_:
                c.alignment = Alignment(horizontal="left" if c.column <= 2 else "right")
    bio = io.BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


def register(app, load_config):
    @app.route("/suivis")
    def suivis_page():
        return render_template_string(PAGE)

    @app.route("/api/suivis/<kind>")
    def api_suivis(kind):
        if kind not in NOMS:
            return jsonify({"error": "Type inconnu"}), 400
        path, items, recap = _donnees(app, load_config(), kind)
        return jsonify({"kind": kind, "nom": os.path.basename(path) if path else None, "fichier": path,
                        "modifie": dt.datetime.fromtimestamp(os.path.getmtime(path)).strftime("%d/%m/%Y %H:%M") if path else None,
                        "items": items, "recap": recap})

    @app.route("/api/suivis/<kind>/fichier")
    def api_suivis_fichier(kind):
        """Le fichier de suivi d'origine (lu en mémoire : marche même s'il est ouvert dans Excel)."""
        if kind not in NOMS:
            return jsonify({"error": "Type inconnu"}), 400
        path = suivi.find_file(load_config(), kind)
        if not path:
            return jsonify({"error": "Fichier de suivi introuvable"}), 404
        with open(path, "rb") as f:
            data = io.BytesIO(f.read())
        return send_file(data, as_attachment=True, download_name=os.path.basename(path),
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    @app.route("/api/suivis/<kind>/liste.xlsx")
    def api_suivis_liste(kind):
        if kind not in NOMS:
            return jsonify({"error": "Type inconnu"}), 400
        path, items, recap = _donnees(app, load_config(), kind)
        if request.args.get("sans_rfi") == "1" and kind == "structure":
            items = [it for it in items if not it.get("rfi")]
        nom = {"structure": "structures porteuses", "cable": "cables", "panneau": "panneaux"}[kind]
        return send_file(_excel(kind, path, items, recap), as_attachment=True,
                         download_name=f"Suivi réceptions {nom} au {dt.date.today():%d-%m-%Y}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Suivi des réceptions</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}
main{max-width:1300px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin-bottom:16px}
h2{font-size:16px;margin:0 0 10px}.small{color:var(--mut);font-size:12.5px}
.tabs{display:flex;gap:6px;margin-bottom:16px;border-bottom:1px solid var(--line)}
.tabs button{background:none;border:0;border-bottom:3px solid transparent;padding:9px 14px;font:inherit;font-weight:600;color:var(--mut);cursor:pointer}
.tabs button.on{color:var(--ink);border-bottom-color:var(--acc)}
.stats{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:14px}
.st{background:#fff;border:1px solid var(--line);border-radius:8px;padding:8px 14px;min-width:140px}
.st .v{font-size:19px;font-weight:700}.st .l{font-size:11.5px;color:var(--mut)}
.st.w .v{color:var(--warn)}
.bar{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
.btn{background:var(--acc);color:#fff;border:0;border-radius:7px;padding:8px 14px;font:inherit;font-weight:600;cursor:pointer;text-decoration:none;display:inline-block}
.btn.sec{background:#fff;color:var(--ink);border:1px solid var(--line)}
input,select{font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:7px;background:#fff}
table{width:100%;border-collapse:collapse;font-size:13px}
th{position:sticky;top:0;background:#f6f8fb;text-align:left;padding:6px 8px;border-bottom:1px solid var(--line);white-space:nowrap}
td{padding:5px 8px;border-top:1px solid #eef0f4}
td.n,th.n{text-align:right;white-space:nowrap}
tr.sans td{background:#fff8e1}
.tag{display:inline-block;border-radius:10px;padding:1px 8px;font-size:12px;font-weight:600}
.tag.ok{background:#e3f4ea;color:var(--ok)}.tag.no{background:#fdecc8;color:var(--warn)}
.scroll{max-height:560px;overflow:auto;border:1px solid var(--line);border-radius:8px}
.prog{height:8px;background:#eef0f4;border-radius:5px;overflow:hidden;min-width:90px}.prog i{display:block;height:100%;background:var(--ok)}
</style></head><body>
<header><h1>Suivi des réceptions</h1></header>
<main>
<div class="tabs" role="tablist">
 <button data-k="structure" onclick="charger('structure')">Structures porteuses galvanisées</button>
 <button data-k="cable" onclick="charger('cable')">Câbles</button>
 <button data-k="panneau" onclick="charger('panneau')">Panneaux solaires</button>
</div>
<div id="out" class="card">Chargement…</div>
</main>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const fr=n=>n==null||n===''?'':Number(n).toLocaleString('fr-FR',{maximumFractionDigits:1});
const jour=d=>d?d.split('-').reverse().join('/'):'';
let D=null,K='structure';
async function charger(k){K=k;history.replaceState(null,'','#'+k);
  document.querySelectorAll('.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.k===k));
  $('out').innerHTML='Chargement…';
  try{const r=await fetch('/api/suivis/'+k);D=await r.json();if(!r.ok)throw new Error(D.error||r.status)}
  catch(e){$('out').innerHTML='<span style="color:var(--err)">'+esc(e.message)+'</span>';return}
  rendre()}
function filtrer(){const p=$('fq').selectionStart;rendre();const f=$('fq');f.focus();f.setSelectionRange(p,p)}
function rendre(){
  if(!D.fichier){$('out').innerHTML='Aucun fichier de suivi trouvé (dossiers « RAPPORT MENT… » du Bureau).';return}
  const it=D.items,S=K==='structure';
  const q=($('fq')||{}).value||'',seul=($('fs')||{}).checked||false;
  const qn=q.toLowerCase();
  const rows=it.filter(x=>(!seul||!x.rfi)&&(!qn||JSON.stringify(x).toLowerCase().includes(qn)));
  const tot=it.reduce((a,x)=>a+(+x.qty||0),0),sans=it.filter(x=>!x.rfi).length;
  let st=`<div class="st"><div class="v">${it.length}</div><div class="l">livraisons</div></div>
   <div class="st"><div class="v">${fr(tot)}</div><div class="l">${S?'pièces reçues':K==='cable'?'mètres reçus':'palettes reçues'}</div></div>
   <div class="st"><div class="v">${jour(it.length?it[0].date:'')}</div><div class="l">dernière livraison</div></div>`;
  if(S){const kg=D.recap.reduce((a,p)=>a+(p.poids||0)*(p.recu||0),0),pj=D.recap.reduce((a,p)=>a+(p.projet||0),0),rc=D.recap.reduce((a,p)=>a+(p.recu||0),0);
    st+=`<div class="st"><div class="v">${fr(kg/1000)} t</div><div class="l">poids reçu (récapitulatif)</div></div>
     <div class="st"><div class="v">${pj?fr(rc/pj*100):0} %</div><div class="l">reçu / projet</div></div>
     <div class="st w"><div class="v">${sans}</div><div class="l">livraisons sans RFI</div></div>`}
  if(K==='panneau'){const m=it.reduce((a,x)=>a+(x.modules||0),0);st+=`<div class="st"><div class="v">${fr(m)}</div><div class="l">modules</div></div>`}
  let recap='';
  if(S&&D.recap.length){recap=`<h2 style="margin-top:18px">Récapitulatif par profil</h2><div class="scroll" style="max-height:none"><table>
    <tr><th>Profil</th><th>Pièce</th><th class="n">Long. (mm)</th><th class="n">kg/pièce</th><th class="n">Projet</th><th class="n">Reçu</th><th class="n">Reste</th><th>% reçu</th><th class="n">Poids reçu (kg)</th></tr>
    ${D.recap.map(p=>{const pc=p.projet?Math.min(100,p.recu/p.projet*100):0;return `<tr><td><b>${esc(p.code)}</b></td><td>${esc(p.nom_fr)}</td><td class="n">${fr(p.longueur)}</td><td class="n">${fr(p.poids)}</td><td class="n">${fr(p.projet)}</td><td class="n">${fr(p.recu)}</td><td class="n">${fr((p.projet||0)-(p.recu||0))}</td><td><div style="display:flex;gap:6px;align-items:center"><div class="prog"><i style="width:${pc}%"></i></div>${fr(pc)} %</div></td><td class="n">${fr((p.poids||0)*(p.recu||0))}</td></tr>`}).join('')}</table></div>`}
  const th=S?['Date','Profil','Désignation','Quantité','Fournisseur','RFI']:K==='cable'?['Date','Désignation','Quantité','Touret','BL','Fournisseur']:['Date','Lot','Conteneur','Palettes','Modules','Bon'];
  const td=x=>S?[jour(x.date),'<b>'+esc(x.code)+'</b>',esc(x.designation),fr(x.qty),esc(x.fournisseur),x.rfi?`<span class="tag ok">212-${esc(x.rfi)}</span>`:'<span class="tag no">sans RFI</span>']
   :K==='cable'?[jour(x.date),esc(x.designation),fr(x.qty)+' '+esc(x.unit),esc(x.touret),esc(x.bl),esc(x.fournisseur)]
   :[jour(x.date),esc(x.lot),esc(x.conteneur),fr(x.qty),fr(x.modules),esc(x.bon_doc)];
  const num=S?[3]:K==='cable'?[2]:[3,4];
  $('out').innerHTML=`<h2>${esc({structure:'Structures porteuses galvanisées',cable:'Câbles',panneau:'Panneaux solaires'}[K])}</h2>
   <div class="small" style="margin-bottom:12px">Fichier : ${esc(D.nom)} – modifié le ${esc(D.modifie)}</div>
   <div class="stats">${st}</div>
   <div class="bar"><a class="btn" href="/api/suivis/${K}/liste.xlsx">⬇ Télécharger cette liste (Excel)</a>
    <a class="btn sec" href="/api/suivis/${K}/fichier">⬇ Télécharger le fichier de suivi d'origine</a></div>
   ${recap}
   <h2 style="margin-top:18px">Livraisons</h2>
   <div class="bar"><input id="fq" placeholder="Rechercher (profil, fournisseur, touret, conteneur…)" style="flex:1;min-width:240px" value="${esc(q)}" oninput="filtrer()">
    ${S?`<label><input type="checkbox" id="fs" ${seul?'checked':''} onchange="rendre()"> seulement les livraisons sans RFI</label>`:''}
    <span class="small">${rows.length} ligne(s)</span></div>
   <div class="scroll"><table><tr>${th.map((h,i)=>`<th class="${num.includes(i)?'n':''}">${h}</th>`).join('')}</tr>
   ${rows.map(x=>`<tr class="${S&&!x.rfi?'sans':''}">${td(x).map((v,i)=>`<td class="${num.includes(i)?'n':''}">${v}</td>`).join('')}</tr>`).join('')}</table></div>
   ${S?'<div class="small" style="margin-top:8px">Le RFI d\'une livraison est retrouvé d\'après les RFI de réception de structures du registre (mêmes profils et quantités, reçus dans les 30 jours avant le RFI) ou d\'après la mention « RFI 212-… » écrite dans le fichier de suivi.</div>':''}`;
}
charger(['structure','cable','panneau'].includes(location.hash.slice(1))?location.hash.slice(1):'structure');
</script>
<script src="/menu.js"></script>
</body></html>"""
