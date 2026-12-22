"""Page « Plans » : voir, ajouter, supprimer les plans joints aux RFI et choisir à quel ouvrage /
type de travaux ils servent. Les plans sont dans modeles/plans/<ouvrage>/, les associations dans modeles/plans.json."""
import collections
import json
import os
import re

from flask import jsonify, render_template_string, request

import auth
import modeles
import reseau
import signes

SPECIAL = [("*", "Tous les types de travaux (si aucun plan plus précis)"),
           ("coffrage", "Coffrage et ferraillage – tous les éléments")]


def register(app, load_config, scan_rfi_files, systems_summary):

    def codes_info():
        cfg = load_config()
        files = scan_rfi_files(cfg["dossier_rfi"]) if os.path.isdir(cfg["dossier_rfi"]) else []
        labels = {s["code"]: s["label"] for s in systems_summary(files)}
        types = collections.defaultdict(dict)  # code -> key -> [label, nb RFI]
        for f in files:
            short = f["name"].split("_", 1)[-1].rsplit(".", 1)[0]
            key, label = modeles.work_type(f["code"], short)
            types[f["code"]].setdefault(key, [label, 0])[1] += 1
        return files, labels, types

    @app.route("/plans")
    def plans_page():
        return render_template_string(PAGE)

    @app.route("/api/plans")
    def api_plans():
        _, labels, types = codes_info()
        data = modeles.load_plans()
        codes = set(labels) | {c for c in os.listdir(modeles.PLANS_DIR) if re.fullmatch(r"\d{3}", c)} \
            if os.path.isdir(modeles.PLANS_DIR) else set(labels)
        out = []
        for code in sorted(codes):
            m = data.get(code, {})
            tlist = [{"key": k, "label": lab, "n": n} for k, (lab, n) in
                     sorted(types.get(code, {}).items(), key=lambda kv: -kv[1][1])]
            known = {t["key"] for t in tlist}
            tlist += [{"key": k, "label": lab, "n": 0} for k, lab in SPECIAL]
            tlist += [{"key": k, "label": modeles.MASSIF_LABELS.get(k, k), "n": 0} for k in m if k not in known and k not in dict(SPECIAL)]
            for t in tlist:
                t["plans"] = [p for p in modeles.plans_for(code, t["key"])
                              if os.path.exists(os.path.join(modeles.PLANS_DIR, code, p))]
            plans = []
            for name in modeles.plan_files(code):
                p = os.path.join(modeles.PLANS_DIR, code, name)
                plans.append({"name": name, "keys": [k for k, v in m.items() if name in v],
                              "taille": os.path.getsize(p), "modifie": os.path.getmtime(p),
                              "voir": signes.view_url(p), "telecharger": reseau.file_url(p)})
            out.append({"code": code, "label": labels.get(code, ""), "plans": plans, "types": tlist})
        return jsonify({"ouvrages": out, "dossier": modeles.PLANS_DIR})

    def ok_code(c):
        c = str(c or "").strip()
        if not re.fullmatch(r"\d{3}", c):
            raise ValueError("Ouvrage invalide (3 chiffres, ex. 212)")
        return c

    def run(action, fn):
        try:
            with reseau.LOCK:
                res = fn()
            auth.log_action("plans : " + action[0], action[1])
            return jsonify({"ok": True, **(res or {})})
        except FileExistsError as e:
            return jsonify({"error": f"Existe déjà : {e}", "exists": True}), 409
        except FileNotFoundError as e:
            return jsonify({"error": f"Plan introuvable : {e}"}), 404
        except (ValueError, OSError) as e:
            return jsonify({"error": str(e)}), 400

    @app.route("/api/plans/upload", methods=["POST"])
    def api_plans_upload():
        try:
            code = ok_code(request.form.get("code"))
            keys = json.loads(request.form.get("keys") or "[]")
        except ValueError as e:
            return jsonify({"error": str(e)}), 400
        f = request.files.get("file")
        if not f or not f.filename:
            return jsonify({"error": "Aucun fichier"}), 400
        return run(("ajout", f"{code} {f.filename} -> {', '.join(keys)}"),
                   lambda: {"name": modeles.save_uploaded_plan(code, f, keys, request.form.get("overwrite") == "1")})

    @app.route("/api/plans/edit", methods=["POST"])
    def api_plans_edit():
        d = request.get_json() or {}
        try:
            code, name = ok_code(d.get("code")), os.path.basename(d.get("name", ""))
            act = d.get("action")
            if act == "keys":
                keys = [str(k) for k in d.get("keys", [])]
                return run(("types", f"{code} {name} -> {', '.join(keys) or 'aucun'}"),
                           lambda: modeles.set_plan_keys(code, name, keys))
            if act == "move":
                new = ok_code(d.get("new_code"))
                return run(("ouvrage changé", f"{code} -> {new} {name}"), lambda: modeles.move_plan(code, name, new))
            if act == "rename":
                return run(("renommé", f"{code} {name} -> {d.get('new_name')}"),
                           lambda: {"name": modeles.rename_plan(code, name, d.get("new_name", ""))})
            if act == "delete":
                return run(("supprimé", f"{code} {name}"), lambda: modeles.delete_plan(code, name))
        except ValueError as e:
            return jsonify({"error": str(e)}), 400
        return jsonify({"error": "Action inconnue"}), 400


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Plans</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1250px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin-bottom:16px}
h2{font-size:16px;margin:0 0 10px}h2 .small{font-weight:400}
.small{color:var(--mut);font-size:12.5px}
label{font-size:12px;color:var(--mut);display:block;margin-bottom:3px}
input,select{padding:7px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:6px 11px;font:inherit;font-size:12.5px;font-weight:600;cursor:pointer;white-space:nowrap}
.btn.sec{background:#eef2f7;color:var(--ink)}.btn.del{background:#fdecea;color:var(--err)}
.row{display:flex;gap:12px;align-items:flex-end;flex-wrap:wrap}
table{width:100%;border-collapse:collapse;font-size:13px}
th{text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:7px 6px;border-bottom:2px solid var(--line)}
td{padding:8px 6px;border-bottom:1px solid var(--line);vertical-align:top}
.chip{display:inline-flex;align-items:center;gap:4px;background:#e8f0fd;color:#1f4f9a;border-radius:999px;padding:2px 4px 2px 10px;margin:2px 4px 2px 0;font-size:12px}
.chip button{border:0;background:transparent;color:#1f4f9a;cursor:pointer;font-size:14px;line-height:1;padding:0 4px}
.chip button:hover{color:var(--err)}
.miss{color:var(--warn)}.okk{color:var(--ok)}
.chips{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}
.oc{border:1px solid var(--line);background:#fff;border-radius:999px;padding:5px 12px;cursor:pointer;font-size:13px}
.oc.on{background:#1d2330;color:#fff;border-color:#1d2330}.oc b{color:var(--ok)}.oc.on b{color:#9fe3bf}
.msg{padding:8px 12px;border-radius:6px;margin-top:10px;font-size:13px}.msg.ok{background:#e7f6ee;color:var(--ok)}.msg.err{background:#fdecea;color:var(--err)}
.types{column-width:300px;column-gap:24px;font-size:12.5px}.types div{break-inside:avoid;padding:2px 0}
a.l{color:var(--acc);cursor:pointer}
</style></head><body>
<header><h1>Plans</h1><span class="small" style="color:#aab3c5">plans joints automatiquement aux RFI, par ouvrage et type de travaux</span><span class="sp"></span>
<button onclick="location.href='/'">Générateur RFI</button><button onclick="location.href='/registre'">Registre</button>
<button onclick="location.href='/logout'">Déconnexion</button></header>
<main>
<div class="card"><h2>Ajouter un plan</h2>
 <div class="row">
  <div><label>Fichier PDF</label><input type="file" id="upFile" accept=".pdf,application/pdf"></div>
  <div><label>Ouvrage</label><select id="upCode" onchange="upTypes()"></select></div>
  <div style="flex:1;min-width:260px"><label>Joindre aux RFI de type (Ctrl + clic pour plusieurs)</label><select id="upKeys" multiple size="4" style="width:100%"></select></div>
  <button class="btn" onclick="upload()">Ajouter</button>
 </div><div id="upMsg"></div>
</div>
<div class="chips" id="ocs"></div>
<div id="list"></div>
<p class="small">Les plans sont rangés dans <span id="dir"></span>. « Supprimer » les met dans le sous-dossier <b>_corbeille</b> (récupérables).
Quand un type de travaux a plusieurs plans, ils sont tous joints au RFI ; sur la page du générateur vous pouvez encore décocher un plan avant de créer le RFI.</p>
</main>
<div id="viewer" hidden style="position:fixed;inset:0;background:#0009;z-index:20" onclick="if(event.target===this)closeView()">
 <div style="background:#fff;border-radius:10px;width:min(1200px,96vw);height:94vh;margin:3vh auto;display:flex;flex-direction:column;overflow:hidden">
  <div style="display:flex;align-items:center;gap:10px;padding:10px 14px;border-bottom:1px solid var(--line)"><b id="vTitle" style="flex:1;font-size:13.5px"></b>
   <a id="vOpen" class="btn sec" target="_blank" style="text-decoration:none">Ouvrir dans un onglet</a><button class="btn" onclick="closeView()">Fermer</button></div>
  <iframe id="vFrame" style="flex:1;border:0;width:100%"></iframe></div></div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw Object.assign(new Error(j.error||r.status),{status:r.status,data:j});return j};
const post=(u,b)=>api(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});
let D=null,CUR=localStorage.getItem('plans_code')||'';
function view(url,title){$('vTitle').textContent=title;$('vFrame').src=url;$('vOpen').href=url;$('viewer').hidden=false}
function closeView(){$('viewer').hidden=true;$('vFrame').src='about:blank'}
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeView()});
const O=c=>D.ouvrages.find(o=>o.code===c);
const olabel=o=>o.code+(o.label?' — '+o.label:'');
const tlabel=(o,k)=>{const t=o.types.find(t=>t.key===k);return t?t.label:k};
async function load(){
  D=await api('/api/plans');$('dir').textContent=D.dossier;
  if(!CUR||!O(CUR))CUR=(D.ouvrages.find(o=>o.plans.length)||D.ouvrages[0]||{}).code||'';
  const keep=$('upCode').value;
  $('upCode').innerHTML=D.ouvrages.map(o=>`<option value="${o.code}">${esc(olabel(o))}</option>`).join('');
  $('upCode').value=keep&&O(keep)?keep:CUR;upTypes();render();
}
function upTypes(){const o=O($('upCode').value);if(!o)return;
  $('upKeys').innerHTML=o.types.map(t=>`<option value="${esc(t.key)}">${esc(t.label)}${t.n?` (${t.n} RFI)`:''}</option>`).join('')}
function render(){
  $('ocs').innerHTML=D.ouvrages.map(o=>`<span class="oc ${o.code===CUR?'on':''}" onclick="CUR='${o.code}';localStorage.setItem('plans_code',CUR);render()">${esc(olabel(o))} <b>${o.plans.length||''}</b></span>`).join('');
  const o=O(CUR);if(!o){$('list').innerHTML='';return}
  const others=D.ouvrages.filter(x=>x.code!==o.code);
  let h=`<div class="card"><h2>${esc(olabel(o))} <span class="small">· ${o.plans.length} plan(s)</span></h2>`;
  h+=o.plans.length?`<table><thead><tr><th>Plan</th><th>Joint aux RFI de type</th><th style="width:330px">Actions</th></tr></thead><tbody>`+o.plans.map(p=>{
    const J=s=>esc(JSON.stringify(s));
    const avail=o.types.filter(t=>!p.keys.includes(t.key));
    return `<tr><td><a class="l" onclick="view(${J(p.voir)},${J(o.code+' — '+p.name)})"><b>${esc(p.name)}</b></a><div class="small">${(p.taille/1048576).toFixed(1)} Mo · ${new Date(p.modifie*1000).toLocaleDateString('fr-FR')}</div></td>
    <td>${p.keys.map(k=>`<span class="chip">${esc(tlabel(o,k))}<button title="Ne plus joindre à ce type" onclick="setKeys(${J(o.code)},${J(p.name)},${J(p.keys.filter(x=>x!==k))})">×</button></span>`).join('')||'<span class="miss small">joint à aucun RFI</span>'}
      ${avail.length?`<div style="margin-top:4px"><select onchange="if(this.value)setKeys(${J(o.code)},${J(p.name)},${J(p.keys)}.concat(this.value))"><option value="">+ ajouter un type de travaux…</option>${avail.map(t=>`<option value="${esc(t.key)}">${esc(t.label)}${t.n?` (${t.n} RFI)`:''}</option>`).join('')}</select></div>`:''}</td>
    <td><button class="btn sec" onclick="view(${J(p.voir)},${J(o.code+' — '+p.name)})">Voir</button>
      <button class="btn sec" onclick="rename(${J(o.code)},${J(p.name)})">Renommer</button>
      <select onchange="if(this.value)move(${J(o.code)},${J(p.name)},this.value);this.value=''" title="Changer d'ouvrage"><option value="">Changer d'ouvrage…</option>${others.map(x=>`<option value="${x.code}">${esc(olabel(x))}</option>`).join('')}</select>
      <button class="btn del" onclick="del(${J(o.code)},${J(p.name)})">Supprimer</button></td></tr>`}).join('')+'</tbody></table>'
    :'<p class="small">Aucun plan pour cet ouvrage. Ajoutez-en un avec le formulaire du haut.</p>';
  const real=o.types.filter(t=>t.n);
  if(real.length)h+=`<h2 style="margin-top:16px;font-size:14px">Types de travaux de cet ouvrage</h2><div class="types">`+real.map(t=>
    `<div>${t.plans.length?'<span class="okk">✔</span>':'<span class="miss">✘</span>'} ${esc(t.label)} <span class="small">(${t.n} RFI)</span>${t.plans.length?` → <span class="small">${t.plans.map(esc).join(', ')}</span>`:' <span class="small miss">pas de plan</span>'}</div>`).join('')+'</div>';
  $('list').innerHTML=h+'</div>';
}
async function act(b,msg){try{const r=await post('/api/plans/edit',b);await load();return r}catch(e){alert(e.message)}}
const setKeys=(code,name,keys)=>act({action:'keys',code,name,keys});
function move(code,name,nc){if(confirm(`Déplacer « ${name} » de l'ouvrage ${code} vers ${nc} ?`))act({action:'move',code,name,new_code:nc}).then(r=>{if(r){CUR=nc;render()}})}
function rename(code,name){const n=prompt('Nouveau nom du plan :',name);if(n&&n!==name)act({action:'rename',code,name,new_name:n.toLowerCase().endsWith('.pdf')?n:n+'.pdf'})}
function del(code,name){if(confirm(`Supprimer le plan « ${name} » (ouvrage ${code}) ?\n\nIl ne sera plus joint aux RFI. Le fichier est mis dans la corbeille des plans (récupérable).`))act({action:'delete',code,name})}
async function upload(overwrite=false){
  const f=$('upFile').files[0];if(!f){alert('Choisissez un fichier PDF');return}
  const keys=[...$('upKeys').selectedOptions].map(o=>o.value);
  if(!keys.length&&!confirm("Aucun type de travaux choisi : le plan sera rangé dans l'ouvrage mais joint à aucun RFI. Continuer ?"))return;
  const fd=new FormData();fd.append('file',f);fd.append('code',$('upCode').value);fd.append('keys',JSON.stringify(keys));if(overwrite)fd.append('overwrite','1');
  $('upMsg').innerHTML='<div class="msg">Envoi…</div>';
  try{const r=await api('/api/plans/upload',{method:'POST',body:fd});
    $('upMsg').innerHTML=`<div class="msg ok">✔ Plan « ${esc(r.name)} » ajouté à l'ouvrage ${esc($('upCode').value)}.</div>`;
    $('upFile').value='';CUR=$('upCode').value;localStorage.setItem('plans_code',CUR);await load();
  }catch(e){
    if(e.status===409&&confirm(`Un plan « ${f.name} » existe déjà pour cet ouvrage. Le remplacer ?`))return upload(true);
    $('upMsg').innerHTML=`<div class="msg err">${esc(e.message)}</div>`}
}
load().catch(e=>{$('list').innerHTML=`<div class="msg err">${esc(e.message)}</div>`});
</script></body></html>"""
