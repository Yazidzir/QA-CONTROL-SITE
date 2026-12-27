# -*- coding: utf-8 -*-
"""Connexion au générateur : comptes utilisateurs (mots de passe hachés), sessions, gestion des comptes, journal."""
import datetime as dt
import json
import os
import secrets
import threading
import time

from flask import jsonify, redirect, render_template_string, request, session, url_for
from werkzeug.security import check_password_hash, generate_password_hash

APP_DIR = os.path.dirname(os.path.abspath(__file__))
USERS_PATH = os.path.join(APP_DIR, "utilisateurs.json")
SECRET_PATH = os.path.join(APP_DIR, ".cle_session")
JOURNAL_PATH = os.path.join(APP_DIR, "journal.csv")

# compte créé au premier démarrage (mot de passe stocké uniquement sous forme hachée)
# Nom et mot de passe : variables d'environnement RFI_ADMIN / RFI_ADMIN_MDP, sinon « admin » et un mot de passe
# tiré au hasard, affiché une seule fois dans la fenêtre du serveur (aucun mot de passe écrit dans le code).
FIRST_ADMIN = (os.environ.get("RFI_ADMIN") or "admin", os.environ.get("RFI_ADMIN_MDP") or "")
OPEN_ENDPOINTS = {"login", "static"}
MAX_FAILS, LOCK_SECONDS = 5, 300

# Droits par utilisateur (cochés par le super admin sur la page Utilisateurs)
DROITS = [
    ("app_chantier", "App chantier : envoyer des demandes d'inspection et suivre leur état"),
    ("voir_declarations", "App chantier : voir les demandes de tous les ingénieurs (pas seulement les siennes)"),
    ("scan_panneaux", "App chantier : scanner les numéros de série des panneaux solaires installés"),
    ("generateur", "Bureau : générateur RFI, registre, plans, permis de travail, champ PV, contrôle"),
    ("traiter_declarations", "Bureau : traiter les déclarations du chantier (créer le RFI, refuser)"),
    ("suivi_panneaux", "Bureau : suivi des panneaux scannés et export Excel"),
    ("admin", "Super admin : gérer les utilisateurs et leurs droits"),
]
PROFILS = {
    "Ingénieur de chantier": ["app_chantier", "scan_panneaux"],
    "Chef de chantier": ["app_chantier", "voir_declarations", "scan_panneaux"],
    "Bureau technique": ["generateur", "traiter_declarations", "suivi_panneaux", "app_chantier", "voir_declarations",
                         "scan_panneaux"],
    "Super admin": [k for k, _ in DROITS],
}
# pages / API accessibles à tout compte connecté, quels que soient ses droits
COMMON_ENDPOINTS = {"logout", "api_me", "api_my_password"}
# pages / API réservées à un droit précis (les autres pages demandent « generateur »)
ENDPOINT_DROITS = {}

_lock = threading.Lock()
_fails = {}  # ip -> [nb échecs, heure du blocage]


# ---------------------------------------------------------------- comptes
def load_users():
    if not os.path.exists(USERS_PATH):
        name, pwd = FIRST_ADMIN
        if not pwd:
            import secrets
            pwd = secrets.token_urlsafe(9)
            print(f"\n  Premier compte administrateur : {name} / mot de passe : {pwd}\n  (à changer après la première connexion)\n")
        save_users({name.lower(): {"nom": name, "hash": generate_password_hash(pwd), "admin": True,
                                   "cree": dt.datetime.now().strftime("%d/%m/%Y %H:%M")}})
    with open(USERS_PATH, encoding="utf-8") as f:
        return json.load(f)


def save_users(users):
    tmp = USERS_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(users, f, ensure_ascii=False, indent=2)
    os.replace(tmp, USERS_PATH)


def current_user():
    u = session.get("user")
    return load_users().get(u) if u else None


def droits(u):
    """Droits d'un compte. Anciens comptes sans liste : administrateur = tout, sinon profil bureau."""
    if not u:
        return set()
    if "droits" in u:
        return set(u["droits"])
    return set(PROFILS["Super admin"] if u.get("admin") else PROFILS["Bureau technique"])


def has(droit, u=None):
    return droit in droits(u if u is not None else current_user())


def is_admin():
    return has("admin")


def log_action(action, detail="", user=None):
    """Journal des actions (qui a créé quel RFI / permis), lisible dans Excel."""
    u = user or session.get("user_nom", "?")
    line = f'{dt.datetime.now():%d/%m/%Y %H:%M:%S};{u};{request.remote_addr};{action};"{detail.replace(chr(34), chr(39))}"\n'
    with _lock:
        new = not os.path.exists(JOURNAL_PATH)
        with open(JOURNAL_PATH, "a", encoding="utf-8-sig") as f:
            if new:
                f.write("date;utilisateur;adresse;action;détail\n")
            f.write(line)


def home(u):
    """Page d'accueil selon les droits."""
    d = droits(u)
    if "generateur" in d:
        return "/"
    if "traiter_declarations" in d:
        return "/declarations"
    if "suivi_panneaux" in d:
        return "/panneaux"
    if "admin" in d:
        return "/admin/utilisateurs"
    return "/m"


def check_rate(ip):
    """(True, "") si l'adresse peut encore essayer un mot de passe, sinon (False, message)."""
    n, since = _fails.get(ip, (0, 0))
    if n >= MAX_FAILS and time.time() - since < LOCK_SECONDS:
        return False, f"Trop d'essais. Réessayez dans {int(LOCK_SECONDS - (time.time() - since)) // 60 + 1} min."
    return True, ""


def record_fail(ip):
    n, since = _fails.get(ip, (0, 0))
    _fails[ip] = (n + 1 if time.time() - since < LOCK_SECONDS else 1, time.time())


def clear_fails(ip):
    _fails.pop(ip, None)


def _secret_key():
    if not os.path.exists(SECRET_PATH):
        with open(SECRET_PATH, "w") as f:
            f.write(secrets.token_hex(32))
    with open(SECRET_PATH) as f:
        return f.read().strip()


# ---------------------------------------------------------------- branchement
def register(app):
    app.secret_key = _secret_key()
    app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Lax",
                      PERMANENT_SESSION_LIFETIME=dt.timedelta(hours=12))
    load_users()

    @app.before_request
    def require_login():
        if request.endpoint in OPEN_ENDPOINTS:
            return None
        u = current_user()
        if not u:
            session.clear()
            if request.path.startswith("/api/"):
                return jsonify({"error": "Session expirée : reconnectez-vous (rechargez la page)."}), 401
            return redirect(url_for("login", next=request.full_path if request.query_string else request.path))
        if request.endpoint in COMMON_ENDPOINTS:
            return None
        d = droits(u)
        if request.path.startswith("/admin") or request.path.startswith("/api/admin"):
            need = {"admin"}
        else:
            need = ENDPOINT_DROITS.get(request.endpoint, {"generateur"})
        if d & set(need):
            return None
        if request.path.startswith("/api/"):
            return jsonify({"error": "Votre compte n'a pas le droit d'utiliser cette fonction."}), 403
        return redirect(home(u))

    @app.route("/login", methods=["GET", "POST"])
    def login():
        error = ""
        nxt = request.values.get("next") or "/"
        if not nxt.startswith("/") or nxt.startswith("//"):
            nxt = "/"
        if request.method == "POST":
            ip = request.remote_addr
            n, since = _fails.get(ip, (0, 0))
            if n >= MAX_FAILS and time.time() - since < LOCK_SECONDS:
                error = f"Trop d'essais. Réessayez dans {int(LOCK_SECONDS - (time.time() - since)) // 60 + 1} min."
            else:
                name = (request.form.get("nom") or "").strip()
                pwd = request.form.get("mdp") or ""
                u = load_users().get(name.lower())
                if u and check_password_hash(u["hash"], pwd):
                    _fails.pop(ip, None)
                    session.clear()
                    session.permanent = True
                    session["user"], session["user_nom"] = name.lower(), u["nom"]
                    log_action("connexion")
                    if "generateur" not in droits(u) and nxt == "/":
                        nxt = home(u)
                    return redirect(nxt)
                n = n + 1 if time.time() - since < LOCK_SECONDS else 1
                _fails[ip] = (n, time.time())
                error = "Nom d'utilisateur ou mot de passe incorrect."
        return render_template_string(LOGIN_PAGE, error=error, nxt=nxt)

    @app.route("/logout")
    def logout():
        if session.get("user"):
            log_action("déconnexion")
        session.clear()
        return redirect(url_for("login"))

    @app.route("/api/me")
    def api_me():
        u = current_user()
        return jsonify({"nom": u["nom"], "admin": has("admin", u), "droits": sorted(droits(u))})

    @app.route("/api/me/password", methods=["POST"])
    def api_my_password():
        d = request.get_json()
        users = load_users()
        u = users[session["user"]]
        if not check_password_hash(u["hash"], d.get("ancien") or ""):
            return jsonify({"error": "Ancien mot de passe incorrect."}), 400
        err = _check_pwd(d.get("nouveau") or "")
        if err:
            return jsonify({"error": err}), 400
        u["hash"] = generate_password_hash(d["nouveau"])
        save_users(users)
        log_action("changement de mot de passe")
        return jsonify({"ok": True})

    # ------------------------------------------------ administration des comptes
    @app.route("/admin/utilisateurs")
    def admin_page():
        return ADMIN_PAGE

    @app.route("/api/admin/users", methods=["GET", "POST"])
    def admin_users():
        users = load_users()
        if request.method == "POST":
            d = request.get_json()
            name = (d.get("nom") or "").strip()
            if not name or len(name) > 40 or any(c in name for c in '<>"\';'):
                return jsonify({"error": "Nom invalide."}), 400
            key = name.lower()
            if key in users and not d.get("reset"):
                return jsonify({"error": "Cet utilisateur existe déjà."}), 400
            if d.get("reset") and key not in users:
                return jsonify({"error": "Utilisateur inconnu."}), 404
            err = _check_pwd(d.get("mdp") or "")
            if err:
                return jsonify({"error": err}), 400
            if d.get("reset"):
                users[key]["hash"] = generate_password_hash(d["mdp"])
                log_action("admin : mot de passe réinitialisé", name)
            else:
                dr = _clean_droits(d.get("droits"))
                if not dr:
                    return jsonify({"error": "Cochez au moins un droit."}), 400
                users[key] = {"nom": name, "hash": generate_password_hash(d["mdp"]), "admin": "admin" in dr,
                              "droits": dr, "cree": dt.datetime.now().strftime("%d/%m/%Y %H:%M")}
                log_action("admin : utilisateur créé", f"{name} ({', '.join(dr)})")
            save_users(users)
        return jsonify(_user_list(users))

    @app.route("/api/admin/droits")
    def admin_droits():
        return jsonify({"droits": [{"key": k, "nom": n} for k, n in DROITS], "profils": PROFILS})

    @app.route("/api/admin/users/<name>/droits", methods=["POST"])
    def admin_set_droits(name):
        users = load_users()
        key = name.lower()
        if key not in users:
            return jsonify({"error": "Utilisateur inconnu."}), 404
        dr = _clean_droits((request.get_json() or {}).get("droits"))
        if not dr:
            return jsonify({"error": "Cochez au moins un droit (sinon supprimez le compte)."}), 400
        if "admin" not in dr:
            if key == session["user"]:
                return jsonify({"error": "Vous ne pouvez pas retirer votre propre droit de super admin."}), 400
            if has("admin", users[key]) and sum(1 for u in users.values() if has("admin", u)) <= 1:
                return jsonify({"error": "Il doit rester au moins un super admin."}), 400
        users[key]["droits"], users[key]["admin"] = dr, "admin" in dr
        save_users(users)
        log_action("admin : droits modifiés", f"{users[key]['nom']} : {', '.join(dr)}")
        return jsonify(_user_list(users))

    @app.route("/api/admin/users/<name>", methods=["DELETE"])
    def admin_delete(name):
        users = load_users()
        key = name.lower()
        if key not in users:
            return jsonify({"error": "Utilisateur inconnu."}), 404
        if key == session["user"]:
            return jsonify({"error": "Vous ne pouvez pas supprimer votre propre compte."}), 400
        if has("admin", users[key]) and sum(1 for u in users.values() if has("admin", u)) <= 1:
            return jsonify({"error": "Il doit rester au moins un administrateur."}), 400
        del users[key]
        save_users(users)
        log_action("admin : utilisateur supprimé", name)
        return jsonify({"ok": True})


def _clean_droits(dr):
    keys = [k for k, _ in DROITS]
    return [k for k in keys if k in set(dr or [])]


def _profil(dr):
    for name, p in PROFILS.items():
        if set(p) == set(dr):
            return name
    return "Personnalisé"


def _user_list(users):
    out = []
    for u in sorted(users.values(), key=lambda u: u["nom"].lower()):
        dr = sorted(droits(u), key=[k for k, _ in DROITS].index)
        out.append({"nom": u["nom"], "admin": "admin" in dr, "droits": dr, "profil": _profil(dr), "cree": u.get("cree", "")})
    return out


def _check_pwd(p):
    if len(p) < 6:
        return "Le mot de passe doit faire au moins 6 caractères."
    return ""


# ---------------------------------------------------------------- pages
STYLE = """<style>
:root{--bg:#f4f6fa;--ink:#1c2533;--mut:#6b7689;--acc:#1f5fbf;--err:#b42318;--card:#fff;--line:#d9dee7}
*{box-sizing:border-box}body{margin:0;font-family:Segoe UI,system-ui,sans-serif;background:var(--bg);color:var(--ink);font-size:14px}
header{background:#1c2533;color:#fff;padding:12px 20px;display:flex;gap:12px;align-items:center}header h1{font-size:17px;margin:0;flex:1}
header a{color:#cfd8ea;text-decoration:none}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:22px}
label{display:block;font-size:12px;color:var(--mut);margin:12px 0 4px}
input{width:100%;padding:9px 10px;border:1px solid var(--line);border-radius:7px;font:inherit}
button{background:var(--acc);color:#fff;border:0;border-radius:7px;padding:9px 16px;font:inherit;cursor:pointer}
button.sec{background:#e8edf5;color:var(--ink)}button.del{background:#fbe9e7;color:var(--err)}
.err{color:var(--err);margin-top:12px}.ok{color:#1a7f37;margin-top:12px}
table{width:100%;border-collapse:collapse}td,th{padding:8px;border-bottom:1px solid var(--line);text-align:left}
</style>"""

LOGIN_PAGE = """<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Connexion – Générateur RFI</title>""" + STYLE + """</head><body>
<div style="max-width:360px;margin:12vh auto;padding:0 16px">
 <div class="card">
  <h1 style="font-size:19px;margin:0 0 4px">Générateur de RFI</h1>
  <div style="color:var(--mut);font-size:13px">Centrale PV 316,80 MW – Hassi Delaa</div>
  <form method="post" action="/login">
   <input type="hidden" name="next" value="{{ nxt }}">
   <label for="nom">Nom d'utilisateur</label><input id="nom" name="nom" autocomplete="username" required autofocus>
   <label for="mdp">Mot de passe</label><input id="mdp" name="mdp" type="password" autocomplete="current-password" required>
   <div style="margin-top:18px"><button style="width:100%">Se connecter</button></div>
   {% if error %}<div class="err">{{ error }}</div>{% endif %}
  </form>
 </div>
</div></body></html>"""

ADMIN_PAGE = """<!doctype html><html lang="fr"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Utilisateurs – Générateur RFI</title>""" + STYLE + r"""<style>
.dr{display:flex;gap:8px;align-items:flex-start;color:var(--ink);font-size:13px;margin:6px 0}.dr input{width:auto;margin-top:2px}
select{padding:8px 10px;border:1px solid var(--line);border-radius:7px;font:inherit;background:#fff}
.tag{display:inline-block;background:#eef2f7;border-radius:5px;padding:1px 7px;margin:2px 3px 2px 0;font-size:12px}
.edit{background:#f7f9fc;border:1px solid var(--line);border-radius:8px;padding:10px 12px;margin-top:6px}
</style></head><body>
<header><h1>Utilisateurs et droits</h1><a href="/">← Retour</a></header>
<div style="max-width:900px;margin:24px auto;padding:0 16px;display:grid;gap:18px">
 <div class="card"><h2 style="margin-top:0;font-size:16px">Comptes</h2><table id="list"></table><div id="lmsg"></div>
  <p style="color:var(--mut);font-size:12.5px;margin-bottom:0">Les droits changent tout de suite, sans que l'utilisateur ait à se reconnecter.
  Un ingénieur de chantier se connecte seulement sur l'app du téléphone (/m) ; s'il ouvre le générateur, il est renvoyé vers l'app.</p></div>
 <div class="card"><h2 style="margin-top:0;font-size:16px">RFI supprimés du registre</h2>
  <div style="color:var(--mut);font-size:12.5px;margin-bottom:8px">Qui a supprimé quel RFI, quand et depuis quel PC. Une copie du registre faite juste avant chaque suppression est gardée (colonne « Copie »).
  Les mots de passe refusés sont dans le journal (journal.csv).</div>
  <div id="supList" style="font-size:13px;max-height:420px;overflow:auto"></div></div>
 <div class="card" id="appCard"><h2 style="margin-top:0;font-size:16px">Application chantier (téléphones) : mises à jour</h2>
  <div id="appInfo" style="color:var(--mut);font-size:13px"></div>
  <label>Ce qui change (affiché sur le téléphone des ingénieurs)</label>
  <textarea id="appNotes" rows="3" style="width:100%;padding:9px 10px;border:1px solid var(--line);border-radius:7px;font:inherit" placeholder="ex. Nouveau : scan des panneaux. Correction de l'envoi des photos."></textarea>
  <div style="margin:8px 0"><label for="appType" style="font-size:13px;color:var(--mut)">Type de mise à jour</label>
   <select id="appType" style="display:block;margin-top:4px;padding:7px 9px;border:1px solid var(--line);border-radius:7px;font:inherit"></select></div>
  <label class="dr"><input type="checkbox" id="appOblig"> Mise à jour obligatoire (l'app reste bloquée tant que l'ingénieur n'a pas mis à jour ; les envois en attente sont conservés)</label>
  <div style="margin-top:10px"><button onclick="publier()">Publier la mise à jour</button></div><div id="appMsg"></div>
  <h3 style="font-size:14px;margin:18px 0 6px">Téléphones connectés</h3><table id="appTel"></table>
  <h3 style="font-size:14px;margin:18px 0 6px">Historique</h3><div id="appHist" style="font-size:13px"></div></div>
 <div class="card"><h2 style="margin-top:0;font-size:16px">Ajouter un utilisateur</h2>
  <label>Nom d'utilisateur</label><input id="n">
  <label>Mot de passe (6 caractères minimum)</label><input id="p" type="password" autocomplete="new-password">
  <label>Profil</label><div id="newDr"></div>
  <div style="margin-top:14px"><button onclick="add()">Créer le compte</button></div><div id="amsg"></div></div>
</div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api=async(u,o)=>{const r=await fetch(u,o);const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const send=(u,m,b)=>api(u,{method:m,headers:{'Content-Type':'application/json'},body:b?JSON.stringify(b):undefined});
let DR=[],PROF={},US=[];
const short={app_chantier:'App chantier',voir_declarations:'Voit toutes les demandes',generateur:'Générateur RFI',traiter_declarations:'Traite les déclarations',admin:'Super admin'};
// bloc « profil + cases à cocher » ; le profil coche les cases, les cases changent le profil en « Personnalisé »
function picker(box,sel){
  box.innerHTML=`<select>${Object.keys(PROF).map(p=>`<option>${esc(p)}</option>`).join('')}<option>Personnalisé</option></select>
   ${DR.map(d=>`<label class="dr"><input type="checkbox" value="${d.key}" ${sel.includes(d.key)?'checked':''}> ${esc(d.nom)}</label>`).join('')}`;
  const s=box.querySelector('select'),cb=[...box.querySelectorAll('input')];
  const sync=()=>{const v=cb.filter(c=>c.checked).map(c=>c.value).sort().join();s.value=Object.keys(PROF).find(p=>[...PROF[p]].sort().join()===v)||'Personnalisé'};
  s.onchange=()=>{if(PROF[s.value])cb.forEach(c=>c.checked=PROF[s.value].includes(c.value))};
  cb.forEach(c=>c.onchange=sync);sync();
  return ()=>cb.filter(c=>c.checked).map(c=>c.value);
}
let getNew;
function render(us){US=us;$('list').innerHTML='<tr><th>Nom</th><th>Profil / droits</th><th>Créé le</th><th></th></tr>'+us.map((u,i)=>
 `<tr><td><b>${esc(u.nom)}</b></td><td><div>${esc(u.profil)}</div>${u.droits.map(d=>`<span class="tag">${short[d]||d}</span>`).join('')}<div id="ed${i}"></div></td><td>${esc(u.cree)}</td>
 <td style="text-align:right;white-space:nowrap"><button class="sec" data-e="${i}">Droits</button> <button class="sec" data-r="${esc(u.nom)}">Nouveau mot de passe</button>
 <button class="del" data-d="${esc(u.nom)}">Supprimer</button></td></tr>`).join('');
 document.querySelectorAll('[data-e]').forEach(b=>b.onclick=()=>editDr(+b.dataset.e));
 document.querySelectorAll('[data-r]').forEach(b=>b.onclick=()=>reset(b.dataset.r));
 document.querySelectorAll('[data-d]').forEach(b=>b.onclick=()=>del(b.dataset.d,b));}
function editDr(i){const u=US[i],box=$('ed'+i);if(box.innerHTML){box.innerHTML='';return}
  box.innerHTML='<div class="edit"><div class="p"></div><button style="margin-top:8px">Enregistrer les droits</button></div>';
  const get=picker(box.querySelector('.p'),u.droits);
  box.querySelector('button').onclick=async()=>{try{render(await send('/api/admin/users/'+encodeURIComponent(u.nom)+'/droits','POST',{droits:get()}));
    $('lmsg').innerHTML=`<div class="ok">Droits de ${esc(u.nom)} enregistrés.</div>`}catch(e){$('lmsg').innerHTML=`<div class="err">${esc(e.message)}</div>`}}}
const load=()=>api('/api/admin/users').then(render).catch(e=>$('lmsg').innerHTML=`<div class="err">${esc(e.message)}</div>`);
async function add(){try{render(await send('/api/admin/users','POST',{nom:$('n').value,mdp:$('p').value,droits:getNew()}));
 $('amsg').innerHTML='<div class="ok">Compte créé.</div>';$('n').value=$('p').value='';getNew=picker($('newDr'),PROF['Ingénieur de chantier'])}
 catch(e){$('amsg').innerHTML=`<div class="err">${esc(e.message)}</div>`}}
async function reset(n){const row=[...document.querySelectorAll('[data-r]')].find(b=>b.dataset.r===n).closest('td');
 row.innerHTML=`<input type="password" placeholder="nouveau mot de passe" style="width:170px"> <button>OK</button>`;
 row.querySelector('button').onclick=async()=>{try{await send('/api/admin/users','POST',{nom:n,mdp:row.querySelector('input').value,reset:true});
 $('lmsg').innerHTML=`<div class="ok">Mot de passe de ${esc(n)} changé.</div>`;load()}catch(e){$('lmsg').innerHTML=`<div class="err">${esc(e.message)}</div>`}}}
async function del(n,b){if(b.dataset.c!=='1'){b.dataset.c='1';b.textContent='Confirmer ?';return}
 try{await send('/api/admin/users/'+encodeURIComponent(n),'DELETE');load()}catch(e){$('lmsg').innerHTML=`<div class="err">${esc(e.message)}</div>`}}
// ---- mises à jour de l'app chantier
const tel=ua=>{ua=ua||'';const os=/iPhone|iPad/.test(ua)?'iPhone':/Android/.test(ua)?'Android':/Windows/.test(ua)?'Windows':'?';
  const nav=/SamsungBrowser/.test(ua)?'Samsung Internet':/EdgA|Edg\//.test(ua)?'Edge':/CriOS|Chrome/.test(ua)?'Chrome':/FxiOS|Firefox/.test(ua)?'Firefox':/Safari/.test(ua)?'Safari':'';return os+(nav?' · '+nav:'')};
const fdt=s=>s?new Date(s).toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'short'}):'';
function renderApp(j){
  const ok=j.telephones.filter(t=>t.version===j.version).length;
  const sel=$('appType'),cur=sel.value||'fonction';sel.innerHTML=Object.entries(j.types||{}).map(([k,l])=>`<option value="${k}" ${k===cur?'selected':''}>${esc(l)} → ${esc(j.suivants[k])}</option>`).join('');
  $('appInfo').innerHTML=`Version actuelle : <b>${esc(j.nom||j.version)}</b> · ${ok} / ${j.telephones.length} téléphone(s) à jour`;
  $('appTel').innerHTML='<tr><th>Ingénieur</th><th>Téléphone</th><th>Version</th><th>Dernière activité</th></tr>'+j.telephones.map(t=>
    `<tr><td>${esc(t.nom)}</td><td>${esc(tel(t.appareil))}</td><td>${t.version===j.version?'<span class="ok" style="margin:0">✔ '+esc(t.version_nom||t.version)+'</span>':(t.version?'<span class="err" style="margin:0">'+esc(t.version_nom||t.version)+' (ancienne)</span>':'<span style="color:var(--mut)">inconnue</span>')}</td><td>${esc((t.vu||'').split('-').reverse().join('/'))}</td></tr>`).join('');
  $('appHist').innerHTML=j.historique.map(h=>`<div style="padding:6px 0;border-bottom:1px solid var(--line)"><b>Version ${esc(h.nom||h.version)}</b> · ${fdt(h.date)} · ${esc(h.par)}${h.obligatoire?' · <b style="color:var(--err)">obligatoire</b>':''}<div style="white-space:pre-line">${esc(h.notes)}</div></div>`).join('')||'<span style="color:var(--mut)">Aucune mise à jour publiée.</span>'}
async function publier(){const n=$('appNotes').value.trim();
  if(!n){$('appMsg').innerHTML='<div class="err">Écrivez ce qui change.</div>';return}
  if(!confirm('Publier la mise à jour ? Tous les téléphones des ingénieurs la verront à la prochaine ouverture de l\'app (ou dans les 5 minutes).'))return;
  try{renderApp(await send('/api/admin/app-chantier','POST',{notes:n,obligatoire:$('appOblig').checked,type:$('appType').value}));$('appNotes').value='';$('appOblig').checked=false;
    $('appMsg').innerHTML='<div class="ok">Mise à jour publiée.</div>'}catch(e){$('appMsg').innerHTML=`<div class="err">${esc(e.message)}</div>`}}
api('/api/admin/app-chantier').then(renderApp).catch(e=>$('appInfo').textContent=e.message);
setInterval(()=>api('/api/admin/app-chantier').then(renderApp).catch(()=>{}),60000);
api('/api/admin/suppressions').then(l=>{$('supList').innerHTML=l.length?'<table><tr><th>Le</th><th>Par</th><th>Ligne</th><th>RFI supprimé</th><th>Motif</th><th>Copie</th></tr>'+
  l.slice().reverse().map(x=>`<tr><td style="white-space:nowrap">${esc(x.le)}</td><td><b>${esc(x.par)}</b><div style="color:var(--mut);font-size:11.5px">${esc(x.adresse)}</div></td><td>${x.ligne}</td>
  <td><b>${esc(x.rfi.disc)}-${esc(x.rfi.code)}-${esc(String(x.rfi.num).padStart(3,'0'))}</b> ${esc(x.rfi.date)}${x.rfi.non_fait?' <span class="tag">non fait</span>':''}<div>${esc(x.rfi.name)}</div>${x.rfi.remarque?`<div style="color:var(--mut)">Remarque : ${esc(x.rfi.remarque)}</div>`:''}</td>
  <td>${esc(x.motif)||'<span style="color:var(--mut)">—</span>'}</td><td style="font-size:11.5px;color:var(--mut);word-break:break-all">${esc((x.sauvegarde||'').split('\\').pop())}</td></tr>`).join('')+'</table>'
  :'<span style="color:var(--mut)">Aucune suppression pour l\'instant.</span>'}).catch(e=>$('supList').textContent=e.message);
api('/api/admin/droits').then(j=>{DR=j.droits;PROF=j.profils;getNew=picker($('newDr'),PROF['Ingénieur de chantier']);load()});
</script></body></html>"""
