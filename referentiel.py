"""Ouvrages et types de travaux proposés dans l'app chantier.

- Automatiques : tirés des RFI existants (un ouvrage par code du dossier RFI, les types reconnus dans les noms de RFI).
- Ajoutés au bureau : ouvrages et types en plus (page /referentiel-chantier), gardés dans modeles/referentiel_chantier.json.
- Un élément automatique qui ne convient pas peut être masqué (et réaffiché).
"""
import json
import os
import re
import threading
import unicodedata

from flask import Response, jsonify, request

import auth
import modeles

PATH = os.path.join(modeles.DIR, "referentiel_chantier.json")
CODE_RE = re.compile(r"^[A-Za-z0-9-]{1,10}$")
TOUS = "*"  # types proposés pour tous les ouvrages
_lock = threading.Lock()


def load():
    try:
        with open(PATH, encoding="utf-8") as f:
            d = json.load(f)
    except (OSError, ValueError):
        d = {}
    d.setdefault("ouvrages", [])          # [{code, nom}]
    d.setdefault("types", {})             # {code ou "*": [{key, nom}]}
    d.setdefault("masques", {"ouvrages": [], "types": []})  # types : "code|clé"
    return d


def save(d):
    os.makedirs(os.path.dirname(PATH), exist_ok=True)
    tmp = PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(tmp, PATH)


def _slug(s):
    s = unicodedata.normalize("NFKD", s.lower()).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", s).strip("_")[:40] or "type"


def automatique(cfg, scan_rfi_files, systems_summary):
    """Ouvrages et types tirés des RFI existants : [{code, nom, types:[{key, nom}]}]."""
    files = scan_rfi_files(cfg["dossier_rfi"]) if os.path.isdir(cfg["dossier_rfi"]) else []
    types = {}
    for f in files:
        k, lab = modeles.work_type(f["code"], f["name"].split("_", 1)[-1].rsplit(".", 1)[0])
        if k != "autre":
            types.setdefault(f["code"], {}).setdefault(k, [lab, 0])[1] += 1
    return [{"code": s["code"], "nom": s["label"],
             "types": [{"key": k, "nom": v[0]} for k, v in sorted(types.get(s["code"], {}).items(), key=lambda kv: -kv[1][1])]}
            for s in systems_summary(files)]


def complet(cfg, scan_rfi_files, systems_summary, pour_telephone=True):
    """Liste fusionnée. Pour le téléphone : sans les éléments masqués. Pour le bureau : tout, avec l'origine."""
    d = load()
    m_ouv, m_typ = set(d["masques"]["ouvrages"]), set(d["masques"]["types"])
    out = []
    for o in automatique(cfg, scan_rfi_files, systems_summary):
        out.append({**o, "origine": "auto", "masque": o["code"] in m_ouv,
                    "types": [{**t, "origine": "auto", "masque": f"{o['code']}|{t['key']}" in m_typ} for t in o["types"]]})
    codes = {o["code"] for o in out}
    for o in d["ouvrages"]:
        if o["code"] not in codes:
            out.append({"code": o["code"], "nom": o["nom"], "origine": "ajout", "masque": False, "types": []})
            codes.add(o["code"])
    communs = [{**t, "origine": "ajout", "masque": False, "commun": True} for t in d["types"].get(TOUS, [])]
    for o in out:
        deja = {t["key"] for t in o["types"]}
        o["types"] += [{**t, "origine": "ajout", "masque": False} for t in d["types"].get(o["code"], []) if t["key"] not in deja]
        o["types"].sort(key=lambda t: t["origine"] == "ajout")  # automatiques d'abord (les plus utilisés en tête)
        if pour_telephone:
            o["types"] = [t for t in o["types"] if not t["masque"]] + [t for t in communs if t["key"] not in deja]
    out.sort(key=lambda o: (not o["code"].isdigit(), o["code"].zfill(6)))
    if pour_telephone:
        return [{"code": o["code"], "nom": o["nom"], "types": [{"key": t["key"], "nom": t["nom"]} for t in o["types"]]}
                for o in out if not o["masque"]]
    return {"ouvrages": out, "communs": communs}


def register(app, load_config, scan_rfi_files, systems_summary):
    auth.ENDPOINT_DROITS.update({"referentiel_page": {"traiter_declarations"}, "api_referentiel": {"traiter_declarations"}})

    @app.route("/referentiel-chantier")
    def referentiel_page():
        return Response(PAGE, mimetype="text/html")

    @app.route("/api/referentiel", methods=["GET", "POST"])
    def api_referentiel():
        if request.method == "POST":
            b = request.get_json() or {}
            act = b.get("action")
            nom = str(b.get("nom") or "").strip()
            code = str(b.get("code") or "").strip()
            with _lock:
                d = load()
                if act == "ajout_ouvrage":
                    if not CODE_RE.match(code):
                        return jsonify({"error": "Code invalide : chiffres ou lettres, 10 caractères au plus (ex. 450)."}), 400
                    existants = {o["code"] for o in complet(load_config(), scan_rfi_files, systems_summary, False)["ouvrages"]}
                    if code in existants:
                        return jsonify({"error": f"L'ouvrage {code} existe déjà."}), 400
                    if not 2 <= len(nom) <= 120:
                        return jsonify({"error": "Écrivez le nom de l'ouvrage."}), 400
                    d["ouvrages"].append({"code": code, "nom": nom})
                    detail = f"ouvrage {code} {nom}"
                elif act == "suppr_ouvrage":
                    d["ouvrages"] = [o for o in d["ouvrages"] if o["code"] != code]
                    d["types"].pop(code, None)
                    detail = f"ouvrage {code} supprimé"
                elif act == "ajout_type":
                    if code != TOUS and not CODE_RE.match(code):
                        return jsonify({"error": "Ouvrage invalide."}), 400
                    if not 2 <= len(nom) <= 120:
                        return jsonify({"error": "Écrivez le nom du type de travail."}), 400
                    key = "perso:" + _slug(nom)
                    liste = d["types"].setdefault(code, [])
                    full = complet(load_config(), scan_rfi_files, systems_summary, False)
                    deja = [t["nom"].lower() for o in full["ouvrages"] if o["code"] == code for t in o["types"]] + \
                        [t["nom"].lower() for t in full["communs"]]
                    if nom.lower() in deja or any(t["key"] == key for t in liste):
                        return jsonify({"error": f"« {nom} » existe déjà."}), 400
                    liste.append({"key": key, "nom": nom})
                    detail = f"type « {nom} » ({'tous les ouvrages' if code == TOUS else code})"
                elif act == "suppr_type":
                    key = str(b.get("key") or "")
                    d["types"][code] = [t for t in d["types"].get(code, []) if t["key"] != key]
                    if not d["types"][code]:
                        d["types"].pop(code)
                    detail = f"type {key} supprimé ({code})"
                elif act in ("masquer", "afficher"):
                    key = str(b.get("key") or "")
                    lst, item = (d["masques"]["types"], f"{code}|{key}") if key else (d["masques"]["ouvrages"], code)
                    if act == "masquer" and item not in lst:
                        lst.append(item)
                    if act == "afficher" and item in lst:
                        lst.remove(item)
                    detail = f"{act} {item}"
                else:
                    return jsonify({"error": "Action inconnue"}), 400
                save(d)
            auth.log_action("app chantier : ouvrages / types", detail)
        return jsonify(complet(load_config(), scan_rfi_files, systems_summary, False))


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Ouvrages et types de travaux – app chantier</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--err:#b42318;--ok:#16794a}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1000px;margin:0 auto;padding:20px;display:grid;gap:14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 18px}
input{font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:6px}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:7px 12px;font:inherit;font-weight:600;cursor:pointer}
.lien{background:none;border:0;color:var(--acc);cursor:pointer;font:inherit;padding:2px 4px}.lien.del{color:var(--err)}
.ouv{border-top:1px solid var(--line);padding:10px 0}.ouv:first-of-type{border-top:0}
.ouv>.h{display:flex;gap:10px;align-items:center;cursor:pointer}.ouv>.h b{min-width:60px}
.tag{font-size:11.5px;border-radius:5px;padding:1px 7px;background:#eef2f7;color:var(--mut)}.tag.aj{background:#e7f6ee;color:var(--ok)}.tag.ms{background:#fdecea;color:var(--err)}
.types{margin:8px 0 0 70px}.t{display:flex;gap:8px;align-items:center;padding:3px 0}.t.ms span:first-child,.ouv.ms>.h span.n{text-decoration:line-through;color:var(--mut)}
.small{color:var(--mut);font-size:12.5px}.msg{margin-top:8px}.err{color:var(--err)}.ok{color:var(--ok)}
.row{display:flex;gap:8px;flex-wrap:wrap;align-items:center}
</style></head><body>
<header><h1>Ouvrages et types de travaux</h1><span class="small" style="color:#aab3c5">listes proposées dans l'app chantier</span><span class="sp"></span>
<button onclick="location.href='/declarations'">← Déclarations</button></header>
<main>
 <div class="card small">Les ouvrages et types <span class="tag">automatique</span> viennent de vos RFI existants : ils se mettent à jour tout seuls. Ajoutez ici ce qui manque <span class="tag aj">ajouté</span>.
  Un élément automatique qui ne convient pas peut être masqué. Les téléphones reçoivent les listes à leur prochaine synchronisation (ouverture de l'app, bouton « Synchroniser » ou toutes les heures).</div>
 <div class="card"><b>Ajouter un ouvrage</b>
  <div class="row" style="margin-top:8px"><input id="oCode" placeholder="Code (ex. 450)" style="width:140px"><input id="oNom" placeholder="Nom (ex. Poste de livraison)" style="flex:1;min-width:220px"><button class="btn" onclick="act({action:'ajout_ouvrage',code:$('oCode').value,nom:$('oNom').value},'oMsg',()=>{$('oCode').value=$('oNom').value=''})">Ajouter</button></div>
  <div id="oMsg" class="msg"></div></div>
 <div class="card"><b>Types de travaux communs à tous les ouvrages</b>
  <div id="communs" style="margin-top:6px"></div>
  <div class="row" style="margin-top:8px"><input id="cNom" placeholder="ex. Réception des travaux de peinture" style="flex:1;min-width:260px"><button class="btn" onclick="act({action:'ajout_type',code:'*',nom:$('cNom').value},'cMsg',()=>$('cNom').value='')">Ajouter</button></div>
  <div id="cMsg" class="msg"></div></div>
 <div class="card"><b>Ouvrages</b> <span class="small">(cliquez pour voir et ajouter les types de travaux)</span><div id="list" style="margin-top:8px"></div></div>
</main>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
let R=null,OPEN=new Set();
async function api(b){const r=await fetch('/api/referentiel',b?{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)}:{});
  if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j}
async function act(b,msgId,ok){try{R=await api(b);render();if(ok)ok();if(msgId)$(msgId).innerHTML='<span class="ok">✔ Enregistré.</span>'}
  catch(e){if(msgId)$(msgId).innerHTML=`<span class="err">${esc(e.message)}</span>`;else alert(e.message)}}
const J=o=>esc(JSON.stringify(o));
function typeRow(code,t){
  const tag=t.origine==='auto'?(t.masque?'<span class="tag ms">masqué</span>':'<span class="tag">automatique</span>'):'<span class="tag aj">ajouté</span>';
  const b=t.origine==='auto'?(t.masque?`<button class="lien" onclick='act(${J({action:"afficher",code,key:t.key})})'>réafficher</button>`:`<button class="lien" onclick='act(${J({action:"masquer",code,key:t.key})})'>masquer</button>`)
    :`<button class="lien del" onclick='if(confirm(${J("Supprimer le type « "+t.nom+" » ?")}))act(${J({action:"suppr_type",code,key:t.key})})'>supprimer</button>`;
  return `<div class="t ${t.masque?'ms':''}"><span>${esc(t.nom)}</span>${tag}${b}</div>`}
function render(){
  $('communs').innerHTML=R.communs.map(t=>typeRow('*',t)).join('')||'<span class="small">Aucun.</span>';
  $('list').innerHTML=R.ouvrages.map(o=>{const op=OPEN.has(o.code);
    const tag=o.origine==='auto'?(o.masque?'<span class="tag ms">masqué</span>':'<span class="tag">automatique</span>'):'<span class="tag aj">ajouté</span>';
    const b=o.origine==='auto'?(o.masque?`<button class="lien" onclick='event.stopPropagation();act(${J({action:"afficher",code:o.code})})'>réafficher</button>`:`<button class="lien" onclick='event.stopPropagation();act(${J({action:"masquer",code:o.code})})'>masquer</button>`)
      :`<button class="lien del" onclick='event.stopPropagation();if(confirm(${J("Supprimer l'ouvrage "+o.code+" et ses types ajoutés ?")}))act(${J({action:"suppr_ouvrage",code:o.code})})'>supprimer</button>`;
    return `<div class="ouv ${o.masque?'ms':''}"><div class="h" onclick='tog(${J(o.code)})'><b>${esc(o.code)}</b><span class="n" style="flex:1">${esc(o.nom)}</span><span class="small">${o.types.filter(t=>!t.masque).length} type(s)</span>${tag}${b}<span class="small">${op?'▲':'▼'}</span></div>
     ${op?`<div class="types">${o.types.map(t=>typeRow(o.code,t)).join('')||'<span class="small">Aucun type propre à cet ouvrage (les types communs sont proposés).</span>'}
      <div class="row" style="margin-top:6px"><input id="t_${esc(o.code)}" placeholder="Nouveau type de travail pour ${esc(o.code)}" style="flex:1;min-width:240px">
      <button class="btn" onclick='addType(${J(o.code)})'>Ajouter</button></div><div id="m_${esc(o.code)}" class="msg"></div></div>`:''}</div>`}).join('');
}
function tog(c){OPEN.has(c)?OPEN.delete(c):OPEN.add(c);render()}
function addType(c){act({action:'ajout_type',code:c,nom:$('t_'+c).value},'m_'+c)}
api().then(j=>{R=j;if(location.hash)OPEN.add(location.hash.slice(1));render()}).catch(e=>$('list').innerHTML=`<span class="err">${esc(e.message)}</span>`);
</script></body></html>"""
