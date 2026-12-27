"""Page « Réglages » (super admin) : gérer le générateur.

Catégories : Général (dossier des RFI, registre), Notifications (activer / désactiver chaque type),
État du système (registre, suivi, accès Internet de l'app mobile, disque, sauvegardes, dossiers…).
"""
import datetime as dt
import glob
import json
import os
import re
import shutil
import subprocess
import sys
import time

from flask import jsonify, render_template_string, request

import auth
import chemins
import notification
import reseau

DEMARRE = dt.datetime.now()


def _taille(n):
    for u in ("o", "Ko", "Mo", "Go", "To"):
        if n < 1024 or u == "To":
            return f"{n:.0f} {u}" if u in ("o", "Ko") else f"{n:.1f} {u}".replace(".", ",")
        n /= 1024


def _quand(ts):
    if not ts:
        return "—"
    d = dt.datetime.fromtimestamp(ts) if isinstance(ts, (int, float)) else ts
    return d.strftime("%d/%m/%Y à %H:%M")


def _dossier(p):
    n, t = 0, 0
    for dp, _, fs in os.walk(p):
        for f in fs:
            n += 1
            try:
                t += os.path.getsize(os.path.join(dp, f))
            except OSError:
                pass
    return n, t


def _funnel():
    """Adresse Internet de l'app mobile (Tailscale Funnel) et réponse de la page /m."""
    exe = shutil.which("tailscale") or r"C:\Program Files\Tailscale\tailscale.exe"
    if not os.path.exists(exe):
        return "err", "Tailscale introuvable sur ce PC : l'app mobile ne peut pas joindre le bureau.", None
    try:
        out = subprocess.run([exe, "funnel", "status"], capture_output=True, text=True, timeout=15, errors="replace",
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout
    except Exception as e:
        return "err", f"Tailscale ne répond pas ({e}).", None
    m = re.search(r"(https://\S+)\s+\(Funnel on\)", out)
    if not m:
        return "err", "Funnel Tailscale arrêté : l'app mobile ne peut pas joindre le bureau.", None
    url = m.group(1)
    try:
        import urllib.request
        t = time.time()
        with urllib.request.urlopen(url + "/m", timeout=12) as r:
            code = r.status
        ms = int((time.time() - t) * 1000)
        if code == 200:
            return "ok", f"En ligne ({ms} ms) — {url}", url
        return "warn", f"Réponse inattendue ({code}) — {url}", url
    except Exception as e:
        return "warn", f"Funnel actif mais pas de réponse depuis Internet ({str(e)[:80]}) — {url}", url


def _toasts_windows():
    if sys.platform != "win32":
        return None
    try:
        import winreg
        k = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\PushNotifications")
        v, _ = winreg.QueryValueEx(k, "ToastEnabled")
        return bool(v)
    except OSError:
        return True  # valeur absente : notifications actives par défaut


def etat(load_config):
    import declarations
    import structures
    import suivi
    cfg = load_config()
    L = []

    def add(cat, nom, statut, detail):
        L.append({"cat": cat, "nom": nom, "statut": statut, "detail": detail})

    # --- générateur
    add("Générateur", "Serveur", "ok", f"démarré le {_quand(DEMARRE)} · port {os.environ.get('RFI_PORT') or 5000} · "
                                       f"Python {sys.version.split()[0]}")
    add("Générateur", "Dossier du générateur", "ok", chemins.APP_DIR)
    st, det, _ = _funnel()
    add("Générateur", "Accès Internet de l'app mobile", st, det)

    # --- registre
    reg = cfg.get("registre")
    if not reg or not os.path.exists(reg):
        add("Fichiers", "Registre des RFI", "err", f"introuvable : {reg}")
    else:
        ouvert = structures._locked(reg)
        add("Fichiers", "Registre des RFI", "warn" if ouvert else "ok",
            ("ouvert dans Excel : le générateur ne peut pas y ajouter de RFI tant qu'il est ouvert · " if ouvert else "")
            + f"{os.path.basename(reg)} · modifié le {_quand(os.path.getmtime(reg))}")

    # --- suivi Celik_Takip
    sp = suivi.find_file(cfg, "structure")
    att = structures.en_attente()
    if not sp:
        add("Fichiers", "Suivi des structures (Celik_Takip)", "err", "fichier introuvable")
    else:
        ouvert = structures._locked(sp)
        st = "err" if att and ouvert else "warn" if att or ouvert else "ok"
        det = (f"{len(att)} réception(s) en attente · " if att else "") + ("ouvert dans Excel · " if ouvert else "") \
            + f"{os.path.basename(sp)} · modifié le {_quand(os.path.getmtime(sp))}"
        add("Fichiers", "Suivi des structures (Celik_Takip)", st, det)

    # --- dossiers de données
    dossiers = [("Dossier des RFI", cfg.get("dossier_rfi")),
                ("Permis de travail", cfg.get("dossier_ptw") or os.path.join(chemins.DONNEES, "PTW", "PTW 2026")),
                ("Bons de réception", chemins.donnees("Bon de reception")),
                ("Fiches techniques", chemins.donnees("dossier et fiche technique")),
                ("RFI signés", os.path.join(chemins.APP_DIR, "signes")),
                ("Déclarations du chantier", os.path.join(chemins.APP_DIR, "declarations"))]
    dossiers += [(f"Rapports mensuels ({os.path.basename(d)})", d)
                 for d in sorted(glob.glob(chemins.donnees("RAPPORT MENT*")) + glob.glob(os.path.join(chemins.BUREAU, "RAPPORT MENT*")))
                 if os.path.isdir(d) and not os.path.islink(d) and not _jonction(d)]
    for nom, p in dossiers:
        if not p or not os.path.isdir(p):
            add("Dossiers", nom, "err", f"introuvable : {p}")
            continue
        n, t = _dossier(p)
        dedans = chemins.relatif(p) != p
        add("Dossiers", nom, "ok" if dedans else "warn",
            f"{n} fichiers · {_taille(t)} · " + (chemins.relatif(p) if dedans else
                                                f"{p} — hors du dossier du générateur (pas copié avec lui)"))

    # --- disque
    du = shutil.disk_usage(chemins.APP_DIR)
    libre = du.free / du.total
    add("PC", "Espace disque", "err" if du.free < 5 * 2 ** 30 else "warn" if libre < 0.1 else "ok",
        f"{_taille(du.free)} libres sur {_taille(du.total)} ({libre:.0%})")

    # --- sauvegardes
    for nom, d in (("Sauvegardes du registre", "sauvegardes_registre"), ("Sauvegardes du suivi", "sauvegardes_suivi"),
                   ("Sauvegardes du code", "sauvegardes_code")):
        p = os.path.join(chemins.APP_DIR, d)
        fs = [os.path.join(p, f) for f in os.listdir(p)] if os.path.isdir(p) else []
        last = max((os.path.getmtime(f) for f in fs), default=None)
        add("Sauvegardes", nom, "ok" if fs else "warn", f"{len(fs)} sauvegarde(s) · dernière le {_quand(last)}" if fs else "aucune")
    add("Sauvegardes", "Copie hors du PC (cloud)", "warn",
        "pas encore en place : si le disque du PC lâche, registre, scans signés et déclarations sont perdus")

    # --- chantier
    dec = [d for d in declarations.all_decl() if d.get("statut") == "recue"]
    vieux = [d for d in dec if d.get("recu") and dt.datetime.fromisoformat(d["recu"]) < dt.datetime.now() - dt.timedelta(hours=24)]
    add("Chantier", "Déclarations à valider", "warn" if vieux else "ok",
        f"{len(dec)} à valider" + (f", dont {len(vieux)} depuis plus de 24 h" if vieux else ""))
    t = _toasts_windows()
    if t is not None:
        r = notification.reglages()
        add("Chantier", "Notifications Windows", "ok" if t else "err",
            ("activées dans Windows" if t else "désactivées dans Windows (Paramètres > Système > Notifications)")
            + f" · {sum(r.values())}/{len(r)} types actifs dans le générateur")
    return L


def _jonction(p):
    try:
        return bool(os.readlink(p))
    except (OSError, ValueError):
        return False


def register(app, load_config, save_config):
    auth.ENDPOINT_DROITS.update({"reglages_page": {"admin"}, "api_reglages_etat": {"admin"},
                                 "api_reglages_notif": {"admin"}, "api_reglages_notif_essai": {"admin"}})

    @app.route("/reglages")
    def reglages_page():
        return render_template_string(PAGE)

    @app.route("/api/reglages/etat")
    def api_reglages_etat():
        return jsonify({"items": etat(load_config), "le": dt.datetime.now().strftime("%d/%m/%Y à %H:%M:%S")})

    @app.route("/api/reglages/notifications", methods=["GET", "POST"])
    def api_reglages_notif():
        if request.method == "POST":
            d = request.get_json(silent=True) or {}
            cfg = load_config()
            r = notification.reglages()
            for k, _, _ in notification.TYPES:
                if k in d:
                    r[k] = bool(d[k])
            cfg["notifications"] = r
            save_config(cfg)
            auth.log_action("réglages : notifications", ", ".join(f"{k}={'oui' if v else 'non'}" for k, v in r.items()))
        return jsonify({"reglages": notification.reglages(),
                        "types": [{"id": k, "nom": n, "detail": d} for k, n, d in notification.TYPES]})

    @app.route("/api/reglages/notifications/essai", methods=["POST"])
    def api_reglages_notif_essai():
        notification.envoyer("Notification d'essai du générateur RFI",
                             ["Si vous voyez ce message, les notifications Windows fonctionnent."],
                             notification.lien("/reglages"), tag="essai", bouton="Ouvrir les réglages")
        return jsonify({"ok": True})


PAGE = r"""<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>Réglages – Générateur RFI</title>
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
.wrap{max-width:1200px;margin:0 auto;padding:20px;display:grid;grid-template-columns:220px 1fr;gap:20px}
nav a{display:block;padding:10px 12px;border-radius:8px;color:var(--ink);text-decoration:none;margin-bottom:4px}
nav a.on{background:#fff;box-shadow:0 1px 2px #0001;font-weight:600;color:var(--acc)}nav a:hover{background:#fff}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px 20px;margin-bottom:16px}
h2{font-size:17px;margin:0 0 4px}.small{font-size:12.5px;color:var(--mut)}
label{display:block;font-weight:600;margin:12px 0 4px}input[type=text]{width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:7px;font:inherit}
.btn{background:var(--acc);color:#fff;border:0;border-radius:7px;padding:8px 14px;cursor:pointer;font:inherit}.btn.sec{background:#e8edf5;color:var(--ink)}
.btn:disabled{opacity:.5}
table{width:100%;border-collapse:collapse}td,th{padding:8px 10px;border-bottom:1px solid var(--line);text-align:left;vertical-align:top}
th{font-size:12px;color:var(--mut);font-weight:600;text-transform:uppercase;letter-spacing:.03em;background:#fafbfc}
.st{display:inline-block;width:10px;height:10px;border-radius:50%;margin-right:6px}.st.ok{background:var(--ok)}.st.warn{background:#e8a33d}.st.err{background:var(--err)}
.sum{display:flex;gap:12px;margin:10px 0 14px}.sum div{background:#fafbfc;border:1px solid var(--line);border-radius:8px;padding:8px 14px}
.sum b{font-size:20px;display:block}
.sw{display:flex;gap:14px;align-items:flex-start;padding:12px 0;border-bottom:1px solid var(--line)}.sw:last-child{border:0}
.sw input{width:20px;height:20px;margin-top:2px}.msg{padding:8px 12px;border-radius:7px;margin-top:10px}.msg.ok{background:#e6f4ec;color:var(--ok)}.msg.err{background:#fdecea;color:var(--err)}
.cat td{background:#f4f6fa;font-weight:600;color:#3b4456}
</style></head><body>
<header><h1>Réglages</h1><span class="small" style="color:#aab3c5">gérer le générateur</span><span class="sp"></span>
<button onclick="location.href='/'">← Générateur</button></header>
<div class="wrap">
<nav id="nav"></nav>
<main id="main"></main>
</div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
async function api(u,o){const r=await fetch(u,o);const j=await r.json().catch(()=>null);if(!r.ok)throw new Error((j&&j.error)||('Erreur '+r.status));return j}
const post=(u,b)=>api(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});
const CATS=[['general','⚙ Général'],['notifications','🔔 Notifications'],['etat','🩺 État du système'],['utilisateurs','👥 Utilisateurs']];
function nav(){const c=location.hash.slice(1)||'general';$('nav').innerHTML=CATS.map(([k,l])=>`<a href="#${k}" class="${k===c?'on':''}">${l}</a>`).join('');return c}
window.onhashchange=show;
async function show(){const c=nav();
  if(c==='utilisateurs'){location.href='/admin/utilisateurs';return}
  if(c==='general')return general();if(c==='notifications')return notifs();if(c==='etat')return etat()}
async function general(){const C=await api('/api/config');
  $('main').innerHTML=`<div class="card"><h2>Général</h2><div class="small">Emplacements utilisés par le générateur. Un chemin relatif (ex. donnees\\RFI impr) se lit à partir du dossier du générateur : il reste valable si vous copiez le dossier ailleurs.</div>
  ${C.local?'':'<div class="msg err">Ces réglages ne se changent que sur le PC principal.</div>'}
  <label>Dossier des RFI</label><input type="text" id="g_dir" value="${esc(C.dossier_rfi)}"> <div class="small">${C.dossier_existe?'✔ trouvé':'⚠ introuvable'}</div>
  <label>Registre des RFI (fichier Excel)</label><input type="text" id="g_reg" value="${esc(C.registre)}"> <div class="small">${C.registre_existe?'✔ trouvé':'⚠ introuvable'}</div>
  <label>Feuille du registre</label><input type="text" id="g_sheet" value="${esc(C.feuille_registre)}" style="max-width:240px">
  <div style="margin-top:16px"><button class="btn" ${C.local?'':'disabled'} onclick="saveGen()">Enregistrer</button></div><div id="gMsg"></div></div>
  ${C.adresses&&C.adresses.length?`<div class="card"><h2>Accès depuis les autres PC du réseau</h2>${C.adresses.map(a=>`<div><code>${esc(a)}</code></div>`).join('')}</div>`:''}`}
async function saveGen(){try{await post('/api/config',{dossier_rfi:$('g_dir').value,registre:$('g_reg').value,feuille_registre:$('g_sheet').value});
  $('gMsg').innerHTML='<div class="msg ok">✔ Enregistré.</div>';setTimeout(general,800)}catch(e){$('gMsg').innerHTML=`<div class="msg err">${esc(e.message)}</div>`}}
async function notifs(){const j=await api('/api/reglages/notifications');
  $('main').innerHTML=`<div class="card"><h2>Notifications Windows</h2><div class="small">Elles s'affichent sur ce PC (là où tourne le générateur), avec un son. Un clic ouvre la bonne page.</div>
  ${j.types.map(t=>`<div class="sw"><input type="checkbox" id="n_${t.id}" ${j.reglages[t.id]?'checked':''} onchange="saveNotif('${t.id}',this.checked)"><div><b>${esc(t.nom)}</b><div class="small">${esc(t.detail)}</div></div></div>`).join('')}
  <div style="margin-top:14px"><button class="btn sec" onclick="essai(this)">Envoyer une notification d'essai</button></div><div id="nMsg"></div></div>`}
async function saveNotif(k,v){try{await post('/api/reglages/notifications',{[k]:v});$('nMsg').innerHTML='<div class="msg ok">✔ Enregistré.</div>'}catch(e){$('nMsg').innerHTML=`<div class="msg err">${esc(e.message)}</div>`}}
async function essai(b){b.disabled=true;try{await post('/api/reglages/notifications/essai',{});$('nMsg').innerHTML='<div class="msg ok">✔ Envoyée : elle doit apparaître en bas à droite de l\'écran.</div>'}catch(e){$('nMsg').innerHTML=`<div class="msg err">${esc(e.message)}</div>`}b.disabled=false}
async function etat(){$('main').innerHTML='<div class="card"><h2>État du système</h2><div class="small">Vérification en cours…</div></div>';
  let j;try{j=await api('/api/reglages/etat')}catch(e){$('main').innerHTML=`<div class="card"><div class="msg err">${esc(e.message)}</div></div>`;return}
  const n=s=>j.items.filter(i=>i.statut===s).length;let cat='';
  $('main').innerHTML=`<div class="card"><div style="display:flex;align-items:center;gap:10px"><h2 style="flex:1">État du système</h2><span class="small">vérifié le ${esc(j.le)}</span><button class="btn sec" onclick="etat()">Actualiser</button></div>
  <div class="sum"><div><b style="color:var(--ok)">${n('ok')}</b>en ordre</div><div><b style="color:var(--warn)">${n('warn')}</b>à surveiller</div><div><b style="color:var(--err)">${n('err')}</b>problème(s)</div></div>
  <table>${j.items.map(i=>{const h=i.cat!==cat?`<tr class="cat"><td colspan="2">${esc(cat=i.cat)}</td></tr>`:'';
    return h+`<tr><td style="width:280px;white-space:nowrap"><span class="st ${i.statut}"></span>${esc(i.nom)}</td><td>${esc(i.detail)}</td></tr>`}).join('')}</table></div>`}
show();
</script></body></html>"""
