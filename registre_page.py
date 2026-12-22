"""Page « Registre » : consultation et modification du registre de suivi des RFI depuis le script."""
import collections
import os

from flask import jsonify, render_template_string, request

import reseau
import signes
from non_faits import find_files, warn_file


def cree_le(f):
    """Date de création du RFI : celle de son PDF, sinon celle de son Excel (fichiers des dossiers d'ouvrage)."""
    import datetime as dt
    for kind, label in (("pdf", "date du PDF"), ("xlsx", "date de l'Excel (pas de PDF)")):
        ts = []
        for p in f.get(kind) or []:
            try:
                ts.append(min(os.path.getctime(p), os.path.getmtime(p)))
            except OSError:
                pass
        if ts:
            d = dt.datetime.fromtimestamp(min(ts))
            return d.strftime("%d/%m/%Y"), d.strftime("%Y-%m-%d"), label
    return "", "", ""


SUPPR_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "registre_suppressions.json")


def load_suppressions():
    import json
    try:
        with open(SUPPR_PATH, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return []


def _add_suppression(entry):
    import json
    lst = load_suppressions()
    lst.append(entry)
    tmp = SUPPR_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(lst, f, ensure_ascii=False, indent=1)
    os.replace(tmp, SUPPR_PATH)


def register(app, load_config, register_entries, file_re, edit_row=None, delete_row=None):

    @app.route("/api/admin/suppressions")
    def api_admin_suppressions():
        """Liste des RFI supprimés du registre (réservé au super admin : chemin /api/admin)."""
        return jsonify(load_suppressions())

    @app.route("/api/registre/<int:row>/supprimer", methods=["POST"])
    def api_registre_delete(row):
        """Suppression d'une ligne du registre : demande le mot de passe de l'utilisateur connecté.
        Chaque suppression (et chaque mot de passe refusé) est enregistrée pour le super admin."""
        import datetime as dt
        import auth
        from werkzeug.security import check_password_hash
        b = request.get_json() or {}
        old = str(b.get("old_name") or "")
        ip = request.remote_addr
        ok, msg = auth.check_rate(ip)
        if not ok:
            return jsonify({"error": msg}), 429
        u = auth.current_user()
        if not u or not check_password_hash(u["hash"], str(b.get("mdp") or "")):
            auth.record_fail(ip)
            auth.log_action("registre : suppression refusée (mot de passe incorrect)", f"ligne {row} : {old[:200]}")
            return jsonify({"error": "Mot de passe incorrect : la ligne n'a pas été supprimée."}), 403
        auth.clear_fails(ip)
        try:
            vals, saved = delete_row(load_config(), row, old)
        except RuntimeError as e:
            return jsonify({"error": str(e)}), 409
        signes.row_deleted(row, old)
        motif = str(b.get("motif") or "").strip()[:300]
        _add_suppression({"le": dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S"), "par": u.get("nom", "?"), "adresse": ip,
                          "ligne": row, "rfi": vals, "motif": motif, "sauvegarde": saved})
        auth.log_action("registre : RFI supprimé",
                        f"ligne {row} : {vals.get('disc')}-{vals.get('code')}-{vals.get('num')} {vals.get('name', '')[:200]}"
                        + (f" — motif : {motif}" if motif else ""))
        return jsonify({"ok": True, "rfi": vals})

    @app.route("/api/registre/<int:row>", methods=["POST"])
    def api_registre_edit(row):
        """Modification d'une ligne du registre depuis la page (sauvegarde du fichier avant chaque écriture)."""
        import datetime as dt
        import re
        import auth
        b = request.get_json() or {}
        txt = lambda k, n: str(b.get(k) or "").strip()[:n]
        name = txt("name", 400)
        if not name:
            return jsonify({"error": "Le nom du RFI ne peut pas être vide."}), 400
        disc = txt("disc", 6).upper()
        if disc and not re.fullmatch(r"(P-)?[A-Z]{2,4}", disc):
            return jsonify({"error": "Discipline invalide (ex. GC, GM, RM, EL)."}), 400
        code, num, glob_ = txt("code", 6), txt("num", 4), txt("rfi_global", 12)
        if code and not code.isdigit():
            return jsonify({"error": "L'ouvrage doit être un nombre (ex. 212)."}), 400
        if num and not num.isdigit():
            return jsonify({"error": "Le n° doit être un nombre."}), 400
        date = None
        if txt("date", 10):
            try:
                date = dt.datetime.strptime(txt("date", 10), "%Y-%m-%d")
            except ValueError:
                return jsonify({"error": "Date invalide."}), 400
        vals = {"situation": txt("situation", 120) or None, "rfi_global": int(glob_) if glob_.isdigit() else (glob_ or None),
                "disc": disc or None, "code": int(code) if code else None, "num": int(num) if num else None,
                "date": date, "name": name, "remarque": txt("remarque", 1000) or None, "rouge": bool(b.get("rouge"))}
        old = str(b.get("old_name") or "")
        try:
            changes = edit_row(load_config(), row, old, vals)
        except RuntimeError as e:
            return jsonify({"error": str(e)}), 409
        if changes:
            signes.follow_row(row, old, name, code, int(num) if num else None)
            auth.log_action("registre modifié", f"ligne {row} : " + " ; ".join(f"{k} « {a} » → « {n} »" for k, (a, n) in changes.items())[:900])
        return jsonify({"ok": True, "changes": changes})

    @app.route("/registre")
    def registre_page():
        return render_template_string(PAGE)

    @app.route("/api/registre")
    def api_registre():
        cfg = load_config()
        reg = register_entries(cfg)
        found = find_files(cfg["dossier_rfi"], file_re) if os.path.isdir(cfg["dossier_rfi"]) else {}
        # nom de l'ouvrage = dossier où se trouvent la plupart de ses RFI
        folders = collections.defaultdict(collections.Counter)
        for (code, _), f in found.items():
            for p in f["xlsx"]:
                folders[code][os.path.basename(os.path.dirname(p))] += 1
        labels = {c: cnt.most_common(1)[0][0] for c, cnt in folders.items()}
        dup = collections.Counter((e["code"], e["num"]) for e in reg if e["code"] and e["num"] is not None)
        out = []
        for e in reg:
            s = signes.lookup(e)
            m = file_re.search(e["name"])
            mal = []  # raisons pour lesquelles la ligne est mal classée
            if not e["name"].strip():
                mal.append("nom vide")
            elif m:
                if int(m.group(3)) != e["num"]:
                    mal.append(f"n° {m.group(3)} dans le nom")
                if m.group(2) != str(e["code"]):
                    mal.append(f"ouvrage {m.group(2)} dans le nom")
                if m.group(1).upper().removeprefix("P-") != str(e["disc"]).upper().removeprefix("P-"):  # P-GC = GC
                    mal.append(f"discipline {m.group(1).upper()} dans le nom")
            if dup[(e["code"], e["num"])] > 1:
                mal.append(f"n° utilisé {dup[(e['code'], e['num'])]} fois")
            f = found.get((e["code"], e["num"]), {"xlsx": [], "pdf": []})
            cree = cree_le(f)
            out.append({**e, "cree": cree[0], "ckey": cree[1], "cree_src": cree[2],
                        "objet": file_re.sub("", e["name"]).lstrip(" _-").strip() if m else e["name"].strip(),
                        "num_nom": int(m.group(3)) if m and int(m.group(3)) != e["num"] else None,
                        "xlsx": f["xlsx"], "pdf": f["pdf"],
                        "xlsx_warn": warn_file(e, found, int(m.group(3)), file_re) if m and int(m.group(3)) != e["num"] else None,
                        "signe": signes.view_url(s["path"]) if s else None,
                        "signe_nom": os.path.basename(s["path"]) if s else "",
                        "signe_verif": s.get("verif", "") if s else "",
                        "mal": mal})
        return jsonify({"entries": out, "labels": labels, "fichier": os.path.basename(cfg["registre"]),
                        "chemin": cfg["registre"],
                        "modifie": os.path.getmtime(cfg["registre"]) if os.path.exists(cfg["registre"]) else None})


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Registre de suivi RFI</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1500px;margin:0 auto;padding:20px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 18px}
.filters{display:flex;gap:10px;flex-wrap:wrap;align-items:end;margin-bottom:12px}
.filters label{display:block;font-size:11.5px;color:var(--mut);font-weight:600;text-transform:uppercase;letter-spacing:.03em;margin-bottom:3px}
input,select{padding:7px 9px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff;color:inherit}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:8px 13px;font:inherit;font-weight:600;cursor:pointer}
.btn.sec{background:#e8edf5;color:var(--ink)}
.small{font-size:12px;color:var(--mut)}
.stats{display:flex;gap:18px;flex-wrap:wrap;font-size:13px;color:var(--mut);margin-bottom:10px}.stats b{color:var(--ink)}
.wrap{overflow:auto;max-height:calc(100vh - 290px);border:1px solid var(--line);border-radius:8px}
table{width:100%;border-collapse:collapse;font-size:12.8px}
th{position:sticky;top:0;background:#f6f8fb;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:8px 6px;border-bottom:2px solid var(--line);cursor:pointer;white-space:nowrap;z-index:1}
th.s::after{content:" ▾"}th.s.up::after{content:" ▴"}
td{padding:6px;border-bottom:1px solid var(--line);vertical-align:top}
td.n{white-space:nowrap;font-weight:600}td.d{white-space:nowrap;color:var(--mut)}
tr.rouge td.obj{background:#fdecea}
tr.jaune td{background:#fff6bf}tr.jaune td.obj{background:#ffe97a}
.mal span{display:inline-block;background:#ede4ff;color:#5b2fb0;border-radius:4px;padding:0 6px;margin:2px 4px 0 0;font-size:11.5px;font-weight:600}
.b-sig{background:#ffe97a;color:#7a5a00}
.badge{display:inline-block;border-radius:5px;padding:1px 7px;font-size:11.5px;font-weight:600;white-space:nowrap}
.b-nf{background:#fdecea;color:var(--err)}.b-ok{background:#e7f6ee;color:var(--ok)}
.f a{color:var(--acc);cursor:pointer;text-decoration:none;font-size:15px;margin-right:4px}
.ed{border:0;background:none;cursor:pointer;color:var(--acc);font-size:14px;padding:0 2px}.ed:hover{color:#0b3d91}
.ed.del{color:#c0392b;border:1px solid #f0c4bf;background:#fdf0ee;border-radius:5px;padding:2px 4px;margin-left:4px;vertical-align:middle;line-height:0}.ed.del:hover{background:#c0392b;color:#fff;border-color:#c0392b}.ed.del svg{width:14px;height:14px}
.btn.danger{background:#b42318;color:#fff}.dbox{background:#fdecea;border:1px solid #f3c3bd;border-radius:8px;padding:10px 12px;margin:10px 0;font-size:13px}
#dlg,#dlgDel{position:fixed;inset:0;background:rgba(20,24,33,.45);display:none;align-items:flex-start;justify-content:center;padding:30px 12px;overflow:auto;z-index:30}
#dlg .box,#dlgDel .box{background:#fff;border-radius:12px;max-width:720px;width:100%;padding:18px 20px}
#dlg h2,#dlgDel h2{font-size:17px;margin:0 0 2px}#dlg label,#dlgDel label{display:block;font-size:11.5px;color:var(--mut);font-weight:600;text-transform:uppercase;letter-spacing:.03em;margin:10px 0 3px}
#dlg input,#dlg textarea,#dlgDel input,#dlgDel textarea{width:100%}#dlg textarea,#dlgDel textarea{font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:6px}
#dlg .row,#dlgDel .row{display:flex;gap:10px}#dlg .row>div,#dlgDel .row>div{flex:1;min-width:0}
#dlg .chk,#dlgDel .chk{display:flex;gap:6px;align-items:center;text-transform:none;font-size:13px;color:var(--ink);font-weight:400;letter-spacing:0}#dlg .chk input,#dlgDel .chk input{width:auto}
.errm{color:var(--err);margin-top:8px;white-space:pre-line}.wbox{background:#fff4e5;color:var(--warn);border-radius:6px;padding:7px 10px;margin-top:8px;font-size:12.5px}
.warn{color:var(--warn);font-size:11.5px}.wl{color:var(--warn);cursor:pointer;text-decoration:underline dotted}.wl:hover{color:var(--err)}.rem{color:var(--mut);font-size:12px;font-style:italic}
</style></head><body>
<header><h1>Registre de suivi RFI</h1><span class="small" id="fic" style="color:#aab3c5"></span><span class="sp"></span>
<button onclick="location.href='/'">Générateur RFI</button><button onclick="location.href='/champ-pv'">Champ PV</button>
<button onclick="location.href='/non-faits'">RFI non faits</button><button onclick="location.href='/plans'">Plans</button><button onclick="location.href='/permis-rfi'">Permis d'un RFI</button><button onclick="location.href='/permis'">Registre des permis</button><button onclick="location.href='/logout'">Déconnexion</button></header>
<main><div class="card">
 <div class="filters">
  <div style="flex:1;min-width:220px"><label>Recherche</label><input id="q" placeholder="objet, n°, sous champ, remarque…" style="width:100%"></div>
  <div><label>Ouvrage</label><select id="fCode"><option value="">Tous</option></select></div>
  <div><label>Discipline</label><select id="fDisc"><option value="">Toutes</option></select></div>
  <div><label>Statut</label><select id="fStat"><option value="">Tous</option><option value="nf">Non faits (rouge)</option><option value="jaune">Signés mais non faits (jaune)</option><option value="mal">Mal classés</option><option value="ok">Faits</option><option value="sig">Signés par le client</option><option value="nosig">Faits mais pas de scan signé</option></select></div>
  <div><label>Entreprise</label><select id="fSit"><option value="">Toutes</option></select></div>
  <div><label>Du</label><input id="fFrom" type="date"></div>
  <div><label>Au</label><input id="fTo" type="date"></div>
  <button class="btn sec" onclick="resetF()">Effacer</button>
  <button class="btn sec" onclick="load()">Actualiser</button>
  <button class="btn" onclick="openFile(REG.chemin)">Ouvrir dans Excel</button>
 </div>
 <div class="stats" id="stats"></div>
 <div class="wrap"><table><thead><tr>
  <th data-k="row">Ligne</th><th data-k="situation">Entreprise</th><th data-k="rfi_global">N° RFI</th><th data-k="disc">Disc.</th>
  <th data-k="code">Ouvrage</th><th data-k="num">N°</th><th data-k="dkey">Date</th><th data-k="ckey" title="Date de création du PDF du RFI (sinon de son Excel)">Créé le</th><th data-k="objet">Objet</th><th data-k="rouge">Statut</th><th data-k="signe_nom">Signé</th><th>Fichiers</th>
 </tr></thead><tbody id="tb"><tr><td class="small" colspan="12">Lecture du registre…</td></tr></tbody></table></div>
 <div style="text-align:center;margin-top:10px"><button class="btn sec" id="more" hidden onclick="LIMIT+=300;render()">Afficher plus</button></div>
</div></main>
<div id="viewer" hidden style="position:fixed;inset:0;background:#0009;z-index:20;align-items:center;justify-content:center" onclick="if(event.target===this)closeView()">
 <div style="background:#fff;border-radius:10px;width:min(1100px,96vw);height:94vh;margin:3vh auto;display:flex;flex-direction:column;overflow:hidden">
  <div style="display:flex;align-items:center;gap:10px;padding:10px 14px;border-bottom:1px solid var(--line)"><b id="vTitle" style="flex:1;font-size:13.5px"></b>
   <a id="vOpen" class="btn sec" target="_blank" style="text-decoration:none">Ouvrir dans un onglet</a><button class="btn" onclick="closeView()">Fermer</button></div>
  <iframe id="vFrame" style="flex:1;border:0;width:100%"></iframe></div></div>
<div id="dlg" onclick="if(event.target===this)fermer()"><div class="box">
 <h2 id="eTitle">Modifier la ligne</h2><div class="small">Le registre Excel doit être fermé. Une copie de sauvegarde est faite avant chaque modification.</div>
 <div class="row"><div><label for="eSit">Entreprise</label><input id="eSit" maxlength="120"></div>
  <div style="flex:.6"><label for="eGlob">N° RFI (général)</label><input id="eGlob" maxlength="12"></div></div>
 <div class="row"><div><label for="eDisc">Discipline</label><input id="eDisc" maxlength="6" placeholder="GC, GM, RM…" oninput="majNom()"></div>
  <div><label for="eCode">Ouvrage</label><input id="eCode" maxlength="6" inputmode="numeric" oninput="majNom()"></div>
  <div><label for="eNum">N°</label><input id="eNum" maxlength="4" inputmode="numeric" oninput="majNom()"></div>
  <div style="flex:1.3"><label for="eDate">Date</label><input id="eDate" type="date"></div></div>
 <label for="eName">Nom du RFI</label><textarea id="eName" rows="3" maxlength="400" oninput="verifier()"></textarea>
 <label class="chk"><input type="checkbox" id="eSync" checked> Mettre à jour la référence RFI-xxx-… du nom quand je change la discipline, l'ouvrage ou le n°</label>
 <label for="eRem">Remarque</label><input id="eRem" maxlength="1000">
 <label class="chk" style="margin-top:12px"><input type="checkbox" id="eRouge"> Non fait (nom en rouge dans le registre)</label>
 <div id="eWarn"></div><div class="errm" id="eErr"></div>
 <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:14px">
  <button class="btn sec" onclick="fermer()">Annuler</button><button class="btn" id="eOk" onclick="enregistrer()">Enregistrer dans le registre</button></div>
</div></div>
<div id="dlgDel" onclick="if(event.target===this)fermerDel()"><div class="box">
 <h2 id="dTitle" style="color:#b42318">Supprimer ce RFI du registre ?</h2>
 <div class="dbox" id="dInfo"></div>
 <div class="small">La ligne est retirée du registre Excel et les lignes suivantes remontent d'une ligne. Les fichiers du RFI (Excel, PDF, version signée) ne sont <b>pas</b> supprimés.
 Une copie du registre est gardée avant la suppression, et la suppression est enregistrée (qui, quand, quoi) dans le panneau du super admin.</div>
 <label for="dMotif" style="margin-top:10px">Motif (facultatif)</label><input id="dMotif" maxlength="300" placeholder="ex : doublon de la ligne 512, RFI annulé…">
 <label for="dMdp">Votre mot de passe pour confirmer</label><input id="dMdp" type="password" autocomplete="current-password" onkeydown="if(event.key==='Enter')confirmerDel()">
 <div class="errm" id="dErr"></div>
 <div style="display:flex;gap:8px;justify-content:flex-end;margin-top:14px">
  <button class="btn sec" onclick="fermerDel()">Annuler</button><button class="btn danger" id="dOk" onclick="confirmerDel()">Supprimer définitivement</button></div>
</div></div>
<script>
let DEL=null;
function supprimer(row){
  DEL=E.find(x=>x.row===row);if(!DEL)return;
  $('dTitle').textContent=`Supprimer la ligne ${DEL.row} du registre ?`;
  $('dInfo').innerHTML=`<b>${esc(DEL.disc)}-${esc(DEL.code)}-${pad(DEL.num)}</b> · ${esc(DEL.date||'sans date')}<br>${esc(DEL.name)}`+
    (DEL.signe?'<br><b>Attention : ce RFI a une version signée.</b>':'')+(DEL.xlsx.length||DEL.pdf.length?'<br>Des fichiers existent pour ce RFI (ils seront conservés).':'');
  $('dMdp').value='';$('dMotif').value='';$('dErr').textContent='';
  $('dlgDel').style.display='flex';$('dMdp').focus();
}
function fermerDel(){$('dlgDel').style.display='none';DEL=null}
async function confirmerDel(){
  if(!DEL)return;if(!$('dMdp').value){$('dErr').textContent='Entrez votre mot de passe.';return}
  $('dOk').disabled=true;$('dErr').textContent='';
  try{
    await api('/api/registre/'+DEL.row+'/supprimer',{method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify({old_name:DEL.name,mdp:$('dMdp').value,motif:$('dMotif').value})});
    const t=`✔ Ligne ${DEL.row} supprimée du registre : ${DEL.disc}-${DEL.code}-${pad(DEL.num)}. Copie de sauvegarde faite.`;fermerDel();await load();toast(t,true);
  }catch(e){$('dErr').textContent=e.message;$('dMdp').value='';$('dMdp').focus()}finally{$('dOk').disabled=false}
}
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&DEL)fermerDel()});
function view(url,title){$('vTitle').textContent='Version signée — '+title;$('vFrame').src=url;$('vOpen').href=url;$('viewer').hidden=false}
function closeView(){$('viewer').hidden=true;$('vFrame').src='about:blank'}
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeView()});
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const pad=n=>n==null||n===''?'':String(n).padStart(3,'0');
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login?next=/registre';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const openFile=p=>api('/api/open',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({path:p})}).then(r=>{if(r&&r.url)window.open(r.url,'_blank')}).catch(e=>alert(e.message));
const base=p=>p.split('\\').pop();
let REG=null,E=[],SORT='row',DIR=-1,LIMIT=300;
const P=new URLSearchParams(location.search);
function creer(row){
  const e=E.find(x=>x.row===row);if(!e)return;
  if(!e.rouge&&(e.xlsx.length||e.pdf.length)&&!confirm(`Le RFI ${e.code}-${pad(e.num)} est déjà fait et a déjà un fichier.
Le recréer avec son dossier complet ?`))return;
  const q=new URLSearchParams({sys:e.code,num:e.num,short:e.objet,date:e.dkey||'',disc:((/RFI-\w+-((?:P-)?[A-Za-z]{2,4})-\d{3}-\d{3}/i.exec(e.name)||[])[1]||e.disc||'GC').toUpperCase(),row:e.row,rname:e.name,rouge:e.rouge?'1':'0',auto:'1'});
  window.open('/?'+q.toString(),'_blank');
}
function dkey(d){const m=/^(\d{2})\/(\d{2})\/(\d{4})$/.exec(d||'');return m?`${m[3]}-${m[2]}-${m[1]}`:''}
async function load(){
  try{REG=await api('/api/registre')}catch(e){$('tb').innerHTML=`<tr><td class="small" colspan="12">${esc(e.message)}</td></tr>`;return}
  E=REG.entries.map(e=>({...e,dkey:dkey(e.date)}));
  $('fic').textContent=REG.fichier+(REG.modifie?' · modifié le '+new Date(REG.modifie*1000).toLocaleString('fr-FR'):'');
  const opts=(id,vals,lab)=>{const cur=$(id).value;$(id).innerHTML=$(id).options[0].outerHTML+vals.map(v=>`<option value="${esc(v)}">${esc(lab?lab(v):v)}</option>`).join('');$(id).value=cur};
  const uniq=k=>[...new Set(E.map(e=>e[k]).filter(Boolean))];
  opts('fCode',uniq('code').sort((a,b)=>(+a||1e9)-(+b||1e9)||a.localeCompare(b)),c=>REG.labels[c]?`${c} — ${REG.labels[c]}`:c);
  opts('fDisc',uniq('disc').sort());opts('fSit',uniq('situation').sort());
  if(P.get('code')&&!$('fCode').dataset.init){$('fCode').value=P.get('code');$('fCode').dataset.init=1}
  render();
}
function filtered(){
  const q=$('q').value.trim().toLowerCase(),c=$('fCode').value,d=$('fDisc').value,s=$('fStat').value,si=$('fSit').value,f=$('fFrom').value,t=$('fTo').value;
  return E.filter(e=>(!c||e.code===c)&&(!d||e.disc===d)&&(!si||e.situation===si)&&(!s||(s==='mal'?e.mal.length>0:s==='jaune'?(e.rouge&&!!e.signe):s==='sig'?!!e.signe:s==='nosig'?(!e.signe&&!e.rouge):(s==='nf')===e.rouge))
    &&(!f||(e.dkey&&e.dkey>=f))&&(!t||(e.dkey&&e.dkey<=t))
    &&(!q||`${e.name} ${e.remarque} ${e.code}-${pad(e.num)} ${e.rfi_global} ${e.situation}`.toLowerCase().includes(q)));
}
function render(){
  const rows=filtered();
  rows.sort((a,b)=>{let x=a[SORT],y=b[SORT];if(x===''||x==null)x=SORT==='objet'?'':-1e9;if(y===''||y==null)y=SORT==='objet'?'':-1e9;
    if(typeof x==='string'&&typeof y==='string')return x.localeCompare(y,'fr',{numeric:true})*DIR||(b.row-a.row);return ((x>y)-(x<y))*DIR||(b.row-a.row)});
  const nf=rows.filter(e=>e.rouge).length,ns=rows.filter(e=>e.signe).length,nj=rows.filter(e=>e.rouge&&e.signe).length,nm=rows.filter(e=>e.mal.length).length;
  $('stats').innerHTML=`<span><b>${rows.length}</b> RFI affiché(s) sur ${E.length}</span><span><b style="color:var(--err)">${nf}</b> non fait(s)</span><span><b style="color:var(--ok)">${rows.length-nf}</b> fait(s)</span><span><b style="color:var(--acc)">${ns}</b> avec version signée</span>${nj?`<span style="background:#ffe97a;padding:0 6px;border-radius:4px"><b>${nj}</b> signé(s) mais non fait(s)</span>`:''}${nm?`<span style="background:#ede4ff;padding:0 6px;border-radius:4px;cursor:pointer" title="Afficher seulement les lignes mal classées" onclick="$('fStat').value='mal';render()"><b>${nm}</b> mal classé(s)</span>`:''}`;
  document.querySelectorAll('th[data-k]').forEach(th=>{th.classList.toggle('s',th.dataset.k===SORT);th.classList.toggle('up',th.dataset.k===SORT&&DIR===1)});
  $('tb').innerHTML=rows.slice(0,LIMIT).map(e=>`<tr class="${e.rouge&&e.signe?'jaune':e.rouge?'rouge':''}">
    <td class="d" style="white-space:nowrap">${e.row>0?`<button class="ed" title="Modifier cette ligne du registre" onclick='modifier(${e.row})'>✎</button><button class="ed del" title="Supprimer ce RFI du registre (mot de passe demandé)" onclick='supprimer(${e.row})'><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6M10 11v6M14 11v6"/></svg></button> ${e.row}`:`<span title="Feuille « Suivi RFI_ Signé » (lecture seule)">F1-${-e.row}</span>`}</td><td class="d">${esc(e.situation)}</td><td class="d">${esc(e.rfi_global)}</td><td class="n">${esc(e.disc)}</td>
    <td class="n" title="${esc(REG.labels[e.code]||'')}">${esc(e.code)}</td>
    <td class="n">${pad(e.num)}${e.num_nom!=null?`${e.xlsx_warn?`<div class="warn"><a class="wl" title="Le n° écrit dans le nom du RFI est différent — cliquer pour ouvrir ${esc(base(e.xlsx_warn))}" onclick='openFile(${JSON.stringify(e.xlsx_warn)})'>⚠ nom : ${pad(e.num_nom)}</a></div>`:`<div class="warn" title="Le n° écrit dans le nom du RFI est différent (aucun fichier Excel trouvé)">⚠ nom : ${pad(e.num_nom)}</div>`}`:''}</td>
    <td class="d">${esc(e.date)}</td>
    <td class="d" title="${esc(e.cree_src)}" style="${e.cree_src.startsWith('date du PDF')?'':'color:#8a93a6'}">${esc(e.cree)}</td>
    <td class="obj">${esc(e.objet)}${e.mal.length?`<div class="mal">${e.mal.map(m=>`<span>${esc(m)}</span>`).join('')}</div>`:''}${e.remarque?`<div class="rem">${esc(e.remarque)}</div>`:''}</td>
    <td>${e.rouge&&e.signe?'<span class="badge b-sig" title="Signé par le client mais encore en rouge au registre">signé, à marquer fait</span>':e.rouge?'<span class="badge b-nf">non fait</span>':'<span class="badge b-ok">fait</span>'}</td>
    <td>${e.signe?`<button class="btn sec" style="padding:3px 9px;font-size:12px" onclick='view(${JSON.stringify(e.signe)},${JSON.stringify(e.code+"-"+pad(e.num)+" "+e.objet)})'>Voir</button>`:''}</td>
    <td class="f">${e.code&&e.num!=null?`<button class="btn" style="padding:3px 9px;font-size:12px;margin-right:6px" title="Créer le RFI avec son dossier complet (RFI + permis + fiches + plans) en PDF" onclick='creer(${JSON.stringify(e.row)})'>Créer le RFI</button>`:''}${e.xlsx.map(p=>`<a title="${esc(base(p))}" onclick='openFile(${JSON.stringify(p)})'>📄</a>`).join('')}${e.pdf.map(p=>`<a title="${esc(base(p))}" onclick='openFile(${JSON.stringify(p)})'>📕</a>`).join('')}</td></tr>`).join('')
    ||'<tr><td class="small" colspan="12">Aucun RFI ne correspond aux filtres.</td></tr>';
  $('more').hidden=rows.length<=LIMIT;$('more').textContent=`Afficher plus (${rows.length-LIMIT} restants)`;
}
let ED=null;
const REF_RE=/(RFI-[A-Za-z0-9]+-)((?:P-)?[A-Za-z]{2,4})-(\d{3})-(\d{3})/i;
function modifier(row){
  ED=E.find(x=>x.row===row);if(!ED)return;
  $('eTitle').textContent=`Modifier la ligne ${ED.row} du registre`;
  $('eSit').value=ED.situation||'';$('eGlob').value=ED.rfi_global??'';$('eDisc').value=ED.disc||'';$('eCode').value=ED.code||'';
  $('eNum').value=ED.num??'';$('eDate').value=ED.dkey||'';$('eName').value=ED.name||'';$('eRem').value=ED.remarque||'';
  $('eRouge').checked=!!ED.rouge;$('eSync').checked=REF_RE.test(ED.name||'');$('eErr').textContent='';
  verifier();$('dlg').style.display='flex';$('eName').focus();
}
function majNom(){
  if($('eSync').checked){const d=$('eDisc').value.trim().toUpperCase(),c=$('eCode').value.trim(),n=$('eNum').value.trim();
    if(d&&/^\d{3}$/.test(c)&&/^\d{1,3}$/.test(n))$('eName').value=$('eName').value.replace(REF_RE,(m,a)=>a+d+'-'+c+'-'+pad(n));}
  verifier();
}
function verifier(){
  if(!ED)return;const w=[];const c=$('eCode').value.trim(),n=$('eNum').value.trim();
  const autre=E.find(x=>x.row!==ED.row&&x.code===c&&n!==''&&x.num===+n);
  if(autre)w.push(`Le n° ${c}-${pad(n)} est déjà utilisé à la ligne ${autre.row} (${autre.objet.slice(0,60)}).`);
  const m=REF_RE.exec($('eName').value);
  if(m&&(m[4]!==pad(n)||m[3]!==c))w.push(`La référence dans le nom (${m[3]}-${m[4]}) ne correspond pas à l'ouvrage / n° (${c}-${pad(n)}).`);
  if(ED.signe)w.push('Cette ligne a une version signée : elle restera attachée à la ligne.');
  $('eWarn').innerHTML=w.map(x=>`<div class="wbox">${esc(x)}</div>`).join('');
}
function fermer(){$('dlg').style.display='none';ED=null}
async function enregistrer(){
  $('eOk').disabled=true;$('eErr').textContent='';
  try{
    const r=await api('/api/registre/'+ED.row,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({old_name:ED.name,
      situation:$('eSit').value,rfi_global:$('eGlob').value,disc:$('eDisc').value,code:$('eCode').value,num:$('eNum').value,
      date:$('eDate').value,name:$('eName').value,remarque:$('eRem').value,rouge:$('eRouge').checked})});
    const nb=Object.keys(r.changes||{}).length;fermer();await load();
    toast(nb?`Registre enregistré (${nb} changement(s)).`:'Aucun changement.');
  }catch(e){$('eErr').textContent=e.message}finally{$('eOk').disabled=false}
}
function toast(t,ok){let d=$('toast');if(!d){d=document.createElement('div');d.id='toast';d.style.cssText='position:fixed;bottom:20px;left:50%;transform:translateX(-50%);background:#1d2330;color:#fff;padding:9px 16px;border-radius:8px;z-index:40';document.body.appendChild(d)}
  d.textContent=t;d.hidden=false;d.style.background=ok?'#1e8449':'#1d2330';d.style.fontSize=ok?'15px':'';d.style.padding=ok?'14px 22px':'9px 16px';
  d.style.boxShadow=ok?'0 6px 24px rgba(0,0,0,.25)':'';clearTimeout(d._t);d._t=setTimeout(()=>d.hidden=true,ok?9000:3500)}
document.addEventListener('keydown',e=>{if(e.key==='Escape'&&ED)fermer()});
function resetF(){for(const id of ['q','fCode','fDisc','fStat','fSit','fFrom','fTo'])$(id).value='';LIMIT=300;render()}
document.querySelectorAll('th[data-k]').forEach(th=>th.onclick=()=>{const k=th.dataset.k;DIR=SORT===k?-DIR:(['row','num','dkey','ckey','rfi_global'].includes(k)?-1:1);SORT=k;render()});
for(const id of ['fCode','fDisc','fStat','fSit','fFrom','fTo'])$(id).onchange=()=>{LIMIT=300;render()};
$('q').oninput=()=>{LIMIT=300;render()};
load();
</script></body></html>"""
