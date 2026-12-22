"""Page « RFI non faits » : les lignes du registre de suivi dont le nom est surligné en rouge."""
import datetime as dt
import os

from flask import jsonify, render_template_string, request

import auth
import reseau
import signes


def find_files(root, file_re):
    """(code, num) -> {"xlsx": [...], "pdf": [...]} pour tous les RFI présents dans le dossier racine."""
    found = {}
    for dp, _, files in os.walk(root):
        for f in files:
            ext = os.path.splitext(f)[1].lower()
            if ext not in (".xlsx", ".pdf") or f.startswith("~$"):
                continue
            m = file_re.search(f)
            if m:
                found.setdefault((m.group(2), int(m.group(3))), {"xlsx": [], "pdf": []})[ext[1:]].append(os.path.join(dp, f))
    return found


def _norm(t):
    return " ".join(str(t).lower().replace("_", " ").split())


def warn_file(e, found, num_nom, file_re):
    """Excel du RFI signalé par ⚠ : parmi les fichiers des deux n° (celui du nom et celui de la colonne N°),
    celui dont l'objet correspond à la ligne du registre."""
    cands = found.get((e["code"], num_nom), {"xlsx": []})["xlsx"] + found.get((e["code"], e["num"]), {"xlsx": []})["xlsx"]
    import difflib
    objet = lambda t: _norm(file_re.sub("", t).replace("é", "e").replace("è", "e"))
    want = objet(e["name"])
    best, score = None, 0.0
    for p in dict.fromkeys(cands):
        r = difflib.SequenceMatcher(None, objet(os.path.splitext(os.path.basename(p))[0]), want).ratio()
        if r > score:
            best, score = p, r
    return best if score >= 0.75 else None  # sinon aucun fichier ne correspond vraiment à cette ligne


def register(app, load_config, register_entries, mark_done, file_re):

    @app.route("/non-faits")
    def non_faits_page():
        return render_template_string(PAGE)

    @app.route("/api/non_faits")
    def api_non_faits():
        cfg = load_config()
        reg = register_entries(cfg)
        found = find_files(cfg["dossier_rfi"], file_re) if os.path.isdir(cfg["dossier_rfi"]) else {}
        today = dt.date.today()
        out = []
        for e in reg:
            if not e["rouge"]:
                continue
            try:
                d = dt.datetime.strptime(e["date"], "%d/%m/%Y").date()
                jours = (today - d).days
                iso = d.isoformat()
            except ValueError:
                jours, iso = None, ""
            m = file_re.search(e["name"])
            num_nom = int(m.group(3)) if m else None
            f = found.get((e["code"], e["num"]), {"xlsx": [], "pdf": []})
            objet = file_re.sub("", e["name"]).lstrip(" _-").strip() if m else e["name"].strip()
            out.append({**e, "objet": objet, "jours": jours, "date_iso": iso,
                        "num_nom": num_nom if num_nom != e["num"] else None,
                        "xlsx": f["xlsx"], "pdf": f["pdf"],
                        "xlsx_warn": warn_file(e, found, num_nom, file_re) if num_nom not in (None, e["num"]) else None,
                        "signe": signes.view_url(signes.lookup(e)["path"]) if signes.lookup(e) else None})
        return jsonify(out)

    @app.route("/api/non_faits/fait", methods=["POST"])
    def api_non_fait_done():
        cfg = load_config()
        data = request.get_json() or {}
        try:
            row = int(data.get("row"))
        except (TypeError, ValueError):
            return jsonify({"error": "Ligne invalide"}), 400
        name = str(data.get("name") or "")
        try:
            with reseau.LOCK:
                mark_done(cfg, row, name)
        except RuntimeError as e:
            return jsonify({"error": str(e)}), 409
        auth.log_action("RFI marqué fait (registre)", f"ligne {row} : {name.strip()}")
        return jsonify({"ok": True})


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>RFI non faits</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1500px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px 20px;margin-bottom:20px}
.bar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:14px}
input,select{padding:7px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff}
.chips{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}
.chip{border:1px solid var(--line);background:#fff;border-radius:999px;padding:5px 12px;cursor:pointer;font-size:13px}
.chip b{color:var(--err)}.chip.on{background:#1d2330;color:#fff;border-color:#1d2330}.chip.on b{color:#ffb4ab}
table{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed}
.c-ouv{width:82px}.c-num{width:84px}.c-date{width:122px}.c-fic{width:38%}.c-act{width:128px}
th{text-align:left;font-size:11.5px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:8px;border-bottom:2px solid var(--line);cursor:pointer;white-space:nowrap}
td{padding:10px 8px;border-bottom:1px solid var(--line);vertical-align:top;overflow-wrap:anywhere}
td.n{white-space:nowrap;font-weight:600}td.d{white-space:nowrap;color:var(--mut)}
.age{display:inline-block;border-radius:5px;padding:1px 7px;font-weight:600;font-size:12px;white-space:nowrap}
.a0{background:#eef1f5;color:var(--mut)}.a1{background:#fff4e5;color:var(--warn)}.a2{background:#fdecea;color:var(--err)}
.tag{font-size:12px;margin-bottom:3px}.obj{font-size:13.5px;font-weight:600}.tag a{color:var(--acc);cursor:pointer;text-decoration:underline}
.warn{color:var(--warn);font-size:12px;white-space:normal}
tr.jaune td{background:#fff6bf}
.wl{color:var(--warn);cursor:pointer;text-decoration:underline dotted}.wl:hover{color:var(--err)}.rem{color:var(--mut);font-size:12px;font-style:italic}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:6px 11px;font:inherit;font-size:12.5px;font-weight:600;cursor:pointer;white-space:nowrap}
.btn.sec{background:#e8edf5;color:var(--ink)}.btn:disabled{opacity:.5}
.small{font-size:12px;color:var(--mut)}
td.act .btn{display:block;width:100%}td.act .btn+.btn{margin-top:5px}
@media(max-width:760px){
 main{padding:10px}.card{padding:14px 12px}#q{width:100%!important}
 table,tbody{display:block}colgroup,thead{display:none}
 tbody tr{display:flex;flex-wrap:wrap;gap:4px 14px;align-items:baseline;padding:12px 8px;border-bottom:1px solid var(--line)}
 tbody td{display:block;border:0;padding:0}td.n>div,td.d>div{display:inline-block;margin-left:6px}
 tr.jaune{background:#fff6bf}td.o,td.f,td.act{flex:0 0 100%}td.act{display:flex;gap:8px;margin-top:6px}td.act .btn,td.act .btn+.btn{margin:0;padding:9px}
}
#msg{margin-bottom:12px}.msg{padding:9px 12px;border-radius:6px;font-size:13px}.msg.ok{background:#e7f6ee;color:var(--ok)}.msg.err{background:#fdecea;color:var(--err)}
</style></head><body>
<header><h1>RFI non faits</h1><span class="small" style="color:#aab3c5">lignes en rouge dans le registre de suivi</span><span class="sp"></span>
<button onclick="location.href='/'">Générateur RFI</button><button onclick="location.href='/registre'">Registre</button><button onclick="location.href='/champ-pv'">Champ PV</button><button onclick="location.href='/ptw'">Permis de travail</button>
<button onclick="location.href='/logout'">Déconnexion</button></header>
<main><div class="card">
 <div class="bar"><h2 style="margin:0;font-size:16px;flex:1">RFI à faire <span class="small" id="sum"></span></h2>
  <input id="q" placeholder="Rechercher (objet, n°, remarque)…" style="width:260px">
  <button class="btn sec" onclick="load()">Actualiser</button></div>
 <div class="chips" id="chips"></div>
 <div id="msg"></div>
 <div style="overflow:auto"><table><colgroup><col class="c-ouv"><col class="c-num"><col class="c-date"><col><col class="c-fic"><col class="c-act"></colgroup><thead><tr>
  <th data-k="code">Ouvrage</th><th data-k="num">N°</th><th data-k="jours">Date registre</th><th data-k="objet">Objet</th><th>Fichiers trouvés</th><th></th>
 </tr></thead><tbody id="tb"><tr><td class="small">Lecture du registre…</td></tr></tbody></table></div>
 <p class="small" style="margin-bottom:0">« Créer ce RFI » ouvre le générateur avec l'ouvrage, le n° et l'objet déjà remplis, sans ajouter de nouvelle ligne au registre.
 « Marquer fait » enlève le rouge de la ligne dans le registre (une sauvegarde du registre est faite avant).</p>
</div></main>
<script>
const $=id=>document.getElementById(id);let L=[],CODE=new URLSearchParams(location.search).get('code')||'',SORT='jours',DIR=-1;
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login?next=/non-faits';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const pad=n=>String(n??'').padStart(3,'0');
const base=p=>p.split('\\').pop();
const openFile=p=>api('/api/open',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({path:p})}).then(r=>{if(r&&r.url)window.open(r.url,'_blank')}).catch(e=>alert(e.message));
async function load(){
  try{L=await api('/api/non_faits')}catch(e){$('tb').innerHTML=`<tr><td class="msg err">${esc(e.message)}</td></tr>`;return}
  render();
}
function age(j){
  if(j==null)return '';
  if(j<0)return `<span class="age a0">prévu dans ${-j} j</span>`;
  return `<span class="age ${j>14?'a2':j>7?'a1':'a0'}">${j===0?"aujourd'hui":j+' j'}</span>`;
}
function render(){
  const by={};L.forEach(e=>by[e.code]=(by[e.code]||0)+1);
  $('chips').innerHTML=`<span class="chip ${CODE?'':'on'}" data-c="">Tous <b>${L.length}</b></span>`+
    Object.keys(by).sort().map(c=>`<span class="chip ${CODE===c?'on':''}" data-c="${esc(c)}">${esc(c)} <b>${by[c]}</b></span>`).join('');
  document.querySelectorAll('.chip').forEach(ch=>ch.onclick=()=>{CODE=ch.dataset.c;history.replaceState(null,'',CODE?'?code='+CODE:'/non-faits');render()});
  const q=$('q').value.trim().toLowerCase();
  let rows=L.filter(e=>(!CODE||e.code===CODE)&&(!q||(e.name+' '+e.remarque+' '+pad(e.num)).toLowerCase().includes(q)));
  rows.sort((a,b)=>{const x=a[SORT]??-1e9,y=b[SORT]??-1e9;return (x>y?1:x<y?-1:0)*DIR||(a.row-b.row)});
  $('sum').textContent=`— ${rows.length} affiché(s) sur ${L.length}`;
  $('tb').innerHTML=rows.map(e=>{
    const files=[...e.xlsx.map(p=>`<div class="tag">📄 <a onclick='openFile(${JSON.stringify(p)})'>${esc(base(p))}</a></div>`),
                 ...e.pdf.map(p=>`<div class="tag">📕 <a onclick='openFile(${JSON.stringify(p)})'>${esc(base(p))}</a></div>`)].join('');
    const q=new URLSearchParams({sys:e.code,num:e.num??'',short:e.objet,date:e.date_iso,disc:e.disc,row:e.row,rname:e.name});
    return `<tr class="${e.signe?'jaune':''}">
     <td class="n">${esc(e.code)}<div class="small" style="font-weight:400">${esc(e.disc)}</div></td>
     <td class="n">${pad(e.num)}${e.num_nom!=null?`<div class="warn">${e.xlsx_warn?`<a class="wl" title="Ouvrir ${esc(base(e.xlsx_warn))}" onclick='openFile(${JSON.stringify(e.xlsx_warn)})'>⚠ le nom dit ${pad(e.num_nom)}</a>`:`⚠ le nom dit ${pad(e.num_nom)}`}</div>`:''}</td>
     <td class="d">${esc(e.date)}<div>${age(e.jours)}</div></td>
     <td class="o"><div class="obj">${esc(e.objet)}</div>${e.remarque?`<div class="rem">Remarque : ${esc(e.remarque)}</div>`:''}<div class="small">ligne ${e.row} du registre</div></td>
     <td class="f">${files||'<span class="small">aucun fichier</span>'}${e.signe?`<div class="tag" style="color:var(--ok);font-weight:600">✔ Version signée par le client : <a href="${esc(e.signe)}" target="_blank">voir</a> — à marquer fait</div>`:''}${e.xlsx.length?'<div class="warn">Un fichier porte ce n° : vérifiez l\'objet, puis marquez fait</div>':''}</td>
     <td class="act"><button class="btn" onclick="location.href='/?${q}'">Créer ce RFI</button>
      <button class="btn sec" onclick="done(${e.row},this)">Marquer fait</button></td></tr>`}).join('')
    ||'<tr><td class="small" colspan="6">Aucun RFI non fait 🎉</td></tr>';
}
async function done(row,btn){
  const e=L.find(x=>x.row===row);
  if(!confirm(`Marquer comme fait (enlever le rouge au registre) :\n${e.code}-${pad(e.num)} ${e.objet} ?`))return;
  btn.disabled=true;
  try{await api('/api/non_faits/fait',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({row,name:e.name})});
    $('msg').innerHTML=`<div class="msg ok">✔ ${esc(e.code)}-${pad(e.num)} marqué fait dans le registre.</div>`;await load()}
  catch(err){$('msg').innerHTML=`<div class="msg err">${esc(err.message)}</div>`;btn.disabled=false}
}
document.querySelectorAll('th[data-k]').forEach(th=>th.onclick=()=>{const k=th.dataset.k;DIR=SORT===k?-DIR:(k==='jours'?-1:1);SORT=k;render()});
$('q').oninput=render;
load();
</script></body></html>"""
