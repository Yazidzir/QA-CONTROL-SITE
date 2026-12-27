"""Déclarations de demande d'inspection envoyées depuis le chantier (app mobile /m).

- Accès Internet : un 2e port (config « port_internet », 5080 par défaut) écoute seulement sur ce PC ; le tunnel
  (Tailscale Funnel / Cloudflare) pointe dessus. Par ce port, SEULE l'app mobile répond (tout le reste : 404).
- Les téléphones s'identifient par un jeton (donné à la connexion, gardé dans le téléphone) : une déclaration en
  attente peut partir des jours plus tard sans que l'ingénieur se reconnecte.
- File d'attente dans le téléphone (IndexedDB + service worker) : si le PC ou Internet est coupé, la déclaration
  reste dans le téléphone et repart toute seule ; chaque déclaration a un identifiant créé par le téléphone,
  un renvoi ne crée donc jamais de doublon.
- Stockage : declarations/<id>/declaration.json + photos (jamais servi tel quel).
"""
import datetime as dt
import hashlib
import json
import os
import re
import secrets
import threading

from flask import Response, jsonify, request, send_file

import auth
import notification
import modeles
import reseau

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.join(APP_DIR, "declarations")
TOKENS = os.path.join(DIR, "_jetons.json")
ID_RE = re.compile(r"^[A-Za-z0-9-]{8,64}$")
INTERNET_PORT = 5080
MOBILE_ENDPOINTS = {"api_m_version", "m_page", "m_manifest", "m_sw", "m_icon", "api_m_login", "api_m_ref", "api_m_decl",
                    "api_m_mine", "api_m_photo", "api_m_logout", "api_m_decl_edit"}
_lock = threading.Lock()


def is_internet():
    return request.environ.get("SERVER_PORT") == str(INTERNET_PORT)


# ------------------------------------------------------------------ jetons des téléphones
def _h(tok):
    return hashlib.sha256(tok.encode()).hexdigest()


def _load_tokens():
    try:
        with open(TOKENS, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _save_tokens(t):
    os.makedirs(DIR, exist_ok=True)
    tmp = TOKENS + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(t, f, ensure_ascii=False, indent=1)
    os.replace(tmp, TOKENS)


VERSION_FILE = os.path.join(DIR, "_version.json")


def load_version():
    """Version de l'app chantier publiée par le super admin : {version, historique:[{version, date, par, notes, obligatoire}]}."""
    try:
        with open(VERSION_FILE, encoding="utf-8") as f:
            v = json.load(f)
        if isinstance(v.get("version"), int):
            return v
    except (OSError, ValueError):
        pass
    return {"version": 1, "historique": []}


def save_version(v):
    os.makedirs(DIR, exist_ok=True)
    tmp = VERSION_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(v, f, ensure_ascii=False, indent=1)
    os.replace(tmp, VERSION_FILE)


# Nom affiché des versions : MAJEUR.FONCTION.CORRECTIF ; la 1re version est 0.1.1.
# Le premier chiffre ne change que pour une mise à jour majeure. Le numéro entier « version » reste la référence interne.
PREMIER_NOM = "0.1.1"
TYPES_MAJ = {"correctif": "Correction (dernier chiffre)", "fonction": "Nouvelle fonction (chiffre du milieu)",
             "majeure": "Mise à jour majeure (premier chiffre)"}


def nom_version(n, v=None):
    """Nom affiché d'une version (entier) : celui enregistré à la publication."""
    if not n:
        return ""
    v = v or load_version()
    for h in v["historique"]:
        if h.get("version") == n and h.get("nom"):
            return h["nom"]
    return PREMIER_NOM if n == 1 else str(n)


def nom_suivant(nom, type_maj):
    try:
        a, b, c = (int(x) for x in nom.split("."))
    except ValueError:
        a, b, c = 0, 1, 1
    if type_maj == "majeure":
        return f"{a + 1}.0.0"
    if type_maj == "correctif":
        return f"{a}.{b}.{c + 1}"
    return f"{a}.{b + 1}.0"


def current_release():
    v = load_version()
    last = v["historique"][-1] if v["historique"] else {}
    return {"version": v["version"], "nom": nom_version(v["version"], v), "notes": last.get("notes", ""), "date": last.get("date", ""),
            "obligatoire": bool(last.get("obligatoire"))}


def token_user():
    tok = request.headers.get("X-Jeton", "")
    if not tok:
        return None
    with _lock:
        t = _load_tokens()
        info = t.get(_h(tok))
        if not info:
            return None
        users = auth.load_users()
        u = users.get(info["user"])
        if not u or not (auth.droits(u) & {"app_chantier", "scan_panneaux"}):  # compte supprimé ou droits retirés
            return None
        today = dt.date.today().isoformat()
        try:
            ver = int(request.headers.get("X-Version", "0"))
        except ValueError:
            ver = 0
        if info.get("vu") != today or (ver and info.get("version") != ver):
            info["vu"] = today
            if ver:
                info["version"] = ver
            _save_tokens(t)
    return {**info, "droits": auth.droits(u)}


def need_token(fn):
    """Route de l'app mobile : identifie le téléphone par son jeton et passe l'utilisateur à la fonction."""
    def wrapper(*a, **k):
        u = token_user()
        if not u:
            return jsonify({"error": "Reconnectez-vous", "jeton": False}), 401
        return fn(u, *a, **k)
    wrapper.__name__ = fn.__name__
    return wrapper


# ------------------------------------------------------------------ déclarations
def _path(did, *p):
    return os.path.join(DIR, did, *p)


def load(did):
    try:
        with open(_path(did, "declaration.json"), encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return None


def save(d):
    os.makedirs(_path(d["id"]), exist_ok=True)
    tmp = _path(d["id"], "declaration.json.tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(d, f, ensure_ascii=False, indent=1)
    os.replace(tmp, _path(d["id"], "declaration.json"))


def all_decl():
    out = []
    if os.path.isdir(DIR):
        for did in os.listdir(DIR):
            if ID_RE.match(did):
                d = load(did)
                if d:
                    out.append(d)
    out.sort(key=lambda d: d.get("recu", ""), reverse=True)
    return out


def date_du_jour(fait_le):
    """Date d'une déclaration du chantier = le jour où l'ingénieur l'a faite (heure du téléphone, envoyée même
    hors réseau). Si l'heure du téléphone est absente ou incohérente (future, ou plus de 3 jours avant la
    réception), on prend le jour de réception au bureau."""
    auj = dt.date.today()
    try:
        t = dt.datetime.fromisoformat(str(fait_le).replace("Z", "+00:00"))
        j = (t.astimezone() if t.tzinfo else t).date()
        if auj - dt.timedelta(days=3) <= j <= auj:
            return j.isoformat()
    except ValueError:
        pass
    return auj.isoformat()


def mark_rfi(did, rfi_name, user):
    """Appelé par le générateur quand le RFI d'une déclaration est créé."""
    if not did or not ID_RE.match(did):
        return
    with _lock:
        d = load(did)
        if d:
            d.update(statut="rfi", rfi=rfi_name, traite_le=dt.datetime.now().isoformat(timespec="seconds"),
                     traite_par=user)
            save(d)


def public(d, office=False):
    keys = ["id", "ouvrage", "ouvrage_nom", "type", "type_nom", "objet", "localisation", "date_souhaitee",
            "remarque", "gps", "fait_le", "recu", "statut", "rfi", "motif", "traite_le", "photos", "auteur_nom", "modifie_le", "modifie_par",
            "modifie_source"]
    return {k: d.get(k) for k in keys + (["auteur", "modifs", "traite_par"] if office else [])}


def _cle(d):
    t = lambda k: " ".join(str(d.get(k) or "").split()).lower()
    return tuple(t(k) for k in ("ouvrage", "type", "objet", "localisation", "remarque"))


def doublon(user, d, minutes=30):
    """Déclaration identique (même ingénieur, même texte) faite peu avant et pas encore traitée → elle-même."""
    try:
        t = dt.datetime.fromisoformat(str(d.get("fait_le") or "").replace("Z", "+00:00"))
    except ValueError:
        return None
    k = _cle(d)
    for o in all_decl():
        if o.get("auteur") != user or o.get("statut") != "recue" or _cle(o) != k:
            continue
        try:
            t0 = dt.datetime.fromisoformat(str(o.get("fait_le") or "").replace("Z", "+00:00"))
        except ValueError:
            continue
        if abs((t - t0).total_seconds()) <= minutes * 60:
            return o
    return None


def notifier(rec):
    """Notification Windows sur le PC du bureau : nouvelle déclaration d'un ingénieur."""
    try:
        j = rec.get("date_souhaitee") or ""
        j = dt.date.fromisoformat(j).strftime("%d/%m/%Y") if re.fullmatch(r"\d{4}-\d\d-\d\d", j) else j
        quoi = " – ".join(x for x in (rec.get("type_nom") or rec.get("type"), rec.get("ouvrage_nom") or rec.get("ouvrage")) if x)
        lien = f"http://127.0.0.1:{os.environ.get('RFI_PORT') or 5000}/declarations"
        n = count_new()
        qui = rec.get('auteur_nom') or rec.get('auteur')
        notification.grouper("decl-" + str(rec.get("auteur")), f"Nouvelle déclaration de {qui}",
                             [" ".join(str(rec.get("objet") or "").split())[:150] or quoi,
                              " · ".join(x for x in (rec.get("localisation"), "pour le " + j if j else "",
                                                     f"{n} déclaration(s) en attente" if n > 1 else "") if x)],
                             lien, "{n} nouvelles déclarations de " + str(qui), type_="declaration",
                             bouton="Ouvrir les déclarations")
    except Exception:
        pass


RAPPEL_24H = os.path.join(DIR, "_rappel_24h.json")


def rappel_24h():
    """Notification une seule fois pour chaque déclaration encore « à valider » plus de 24 h après sa réception."""
    try:
        with open(RAPPEL_24H, encoding="utf-8") as f:
            deja = set(json.load(f))
    except (OSError, ValueError):
        deja = set()
    limite = dt.datetime.now() - dt.timedelta(hours=24)
    att = [d for d in all_decl() if d.get("statut") == "recue"]
    vieilles = [d for d in att if d.get("recu") and dt.datetime.fromisoformat(d["recu"]) <= limite]
    nouv = [d for d in vieilles if d["id"] not in deja]
    if nouv:
        nouv.sort(key=lambda d: d["recu"])
        d0 = nouv[0]
        txt = " ".join(str(d0.get("objet") or "").split())[:120]
        titre = (f"Déclaration en attente depuis plus de 24 h" if len(nouv) == 1
                 else f"{len(nouv)} déclarations en attente depuis plus de 24 h")
        notification.envoyer(titre, [f"{d0.get('auteur_nom', '')} : {txt}",
                                     f"reçue le {dt.datetime.fromisoformat(d0['recu']):%d/%m/%Y à %H:%M} · "
                                     f"{len(att)} déclaration(s) à valider au total"],
                             notification.lien("/declarations"), tag="decl-24h", type_="declaration_24h",
                             bouton="Ouvrir les déclarations")
    garder = {d["id"] for d in att} & (deja | {d["id"] for d in vieilles})
    if garder != deja:
        tmp = RAPPEL_24H + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(sorted(garder), f)
        os.replace(tmp, RAPPEL_24H)
    return len(nouv)


def _boucle_rappel():
    import time
    time.sleep(60)
    while True:
        try:
            rappel_24h()
        except Exception:
            pass
        time.sleep(1800)


def count_new():
    return sum(1 for d in all_decl() if d.get("statut") == "recue")


# ------------------------------------------------------------------ icône de l'app
def _icon(size):
    p = os.path.join(DIR, f"_icone{size}.png")
    if not os.path.exists(p):
        from PIL import Image, ImageDraw, ImageFont
        os.makedirs(DIR, exist_ok=True)
        im = Image.new("RGB", (size, size), "#1f5fbf")
        dr = ImageDraw.Draw(im)
        try:
            font = ImageFont.truetype("segoeuib.ttf", int(size * 0.34))
        except OSError:
            font = ImageFont.load_default()
        dr.text((size / 2, size / 2), "RFI", fill="white", font=font, anchor="mm")
        im.save(p)
    return p


def register(app, load_config, scan_rfi_files, systems_summary):
    global INTERNET_PORT
    INTERNET_PORT = int(load_config().get("port_internet", INTERNET_PORT))
    reseau.INTERNET_PORT = INTERNET_PORT
    auth.OPEN_ENDPOINTS.update(MOBILE_ENDPOINTS)
    auth.ENDPOINT_DROITS.update({"decl_page": {"traiter_declarations"}, "api_decls": {"traiter_declarations"},
                                 "api_decl_update": {"traiter_declarations"},
                                 "api_decl_edit": {"traiter_declarations"},
                                 "api_decl_suppr": {"admin"},
                                 "api_decl_listes": {"traiter_declarations"},
                                 "api_decl_count": {"traiter_declarations", "generateur"}})

    def internet_gate():
        """Par le port Internet, seule l'app mobile répond."""
        if is_internet() and request.endpoint not in MOBILE_ENDPOINTS:
            if request.path in ("/", "/m/"):
                return Response(status=302, headers={"Location": "/m"})
            return Response("Introuvable", status=404)
        return None
    app.before_request_funcs.setdefault(None, []).insert(0, internet_gate)

    # ---------------- app mobile
    if not app.config.get("TESTING") and not os.environ.get("RFI_SANS_BOUCLE"):
        threading.Thread(target=_boucle_rappel, daemon=True, name="rappel-declarations").start()

    @app.route("/m")
    def m_page():
        r = Response(MOBILE_PAGE.replace("__APP_VERSION__", str(load_version()["version"]))
                     .replace("__APP_NOM__", nom_version(load_version()["version"])), mimetype="text/html")
        r.headers["Cache-Control"] = "no-cache"
        return r

    @app.route("/m/manifest.json")
    def m_manifest():
        r = jsonify({"id": "/m", "name": "RFI Terrain – chantier Hassi Delaa", "short_name": "RFI Terrain",
                     "description": "Demandes d'inspection et contrôle des panneaux installés, même sans réseau.",
                     "start_url": "/m", "scope": "/m", "display": "standalone", "orientation": "portrait",
                     "background_color": "#f4f5f7", "theme_color": "#1d2330", "lang": "fr", "dir": "ltr",
                     "categories": ["productivity", "business"],
                     "icons": [{"src": "/m/icone-192.png", "sizes": "192x192", "type": "image/png", "purpose": "any"},
                               {"src": "/m/icone-512.png", "sizes": "512x512", "type": "image/png", "purpose": "any"},
                               {"src": "/m/icone-512.png", "sizes": "512x512", "type": "image/png",
                                "purpose": "maskable"}]})
        r.mimetype = "application/manifest+json"
        return r

    @app.route("/m/icone-<int:size>.png")
    def m_icon(size):
        if size not in (192, 512):
            return Response("Introuvable", status=404)
        return send_file(_icon(size), mimetype="image/png")

    @app.route("/m/sw.js")
    def m_sw():
        r = Response(SERVICE_WORKER.replace("const CACHE='rfi-terrain-v2';",
                                            f"const CACHE='rfi-terrain-v2-{load_version()['version']}';"),
                     mimetype="application/javascript")
        r.headers["Cache-Control"] = "no-cache"
        r.headers["Service-Worker-Allowed"] = "/m"
        return r

    @app.route("/api/m/version")
    def api_m_version():
        """Dernière version publiée (sans connexion : le bandeau s'affiche même avant de se connecter)."""
        token_user()  # enregistre la version du téléphone s'il est connecté
        r = jsonify(current_release())
        r.headers["Cache-Control"] = "no-store"
        return r

    @app.route("/api/admin/app-chantier", methods=["GET", "POST"])
    def api_admin_app():
        """Super admin : publier une mise à jour de l'app chantier ; état des téléphones."""
        if request.method == "POST":
            b = request.get_json() or {}
            notes = str(b.get("notes") or "").strip()[:1500]
            if not notes:
                return jsonify({"error": "Écrivez ce qui change (les ingénieurs le verront)."}), 400
            with _lock:
                v = load_version()
                type_maj = b.get("type") if b.get("type") in TYPES_MAJ else "fonction"
                nom = nom_suivant(nom_version(v["version"], v), type_maj)
                v["version"] += 1
                v["historique"].append({"version": v["version"], "nom": nom, "type": type_maj,
                                        "date": dt.datetime.now().isoformat(timespec="seconds"),
                                        "par": (auth.current_user() or {}).get("nom", ""), "notes": notes,
                                        "obligatoire": bool(b.get("obligatoire"))})
                save_version(v)
            auth.log_action("mise à jour app chantier publiée", f"version {nom_version(v['version'], v)} : {notes[:80]}")
        v = load_version()
        tels = sorted(({"nom": i.get("nom"), "appareil": i.get("appareil", ""), "version": i.get("version"),
                        "version_nom": nom_version(i.get("version"), v),
                        "vu": i.get("vu"), "cree": i.get("cree")} for i in _load_tokens().values()),
                      key=lambda x: (x["nom"] or "").lower())
        hist = [{**h, "nom": nom_version(h["version"], v)} for h in v["historique"][::-1][:20]]
        return jsonify({"version": v["version"], "nom": nom_version(v["version"], v), "historique": hist, "telephones": tels,
                        "types": TYPES_MAJ, "suivants": {k: nom_suivant(nom_version(v["version"], v), k) for k in TYPES_MAJ}})

    @app.route("/api/m/login", methods=["POST"])
    def api_m_login():
        from werkzeug.security import check_password_hash
        d = request.get_json() or {}
        ip = request.remote_addr
        ok, msg = auth.check_rate(ip)
        if not ok:
            return jsonify({"error": msg}), 429
        name = (d.get("nom") or "").strip()
        u = auth.load_users().get(name.lower())
        if not (u and check_password_hash(u["hash"], d.get("mdp") or "")):
            auth.record_fail(ip)
            return jsonify({"error": "Nom d'utilisateur ou mot de passe incorrect."}), 401
        auth.clear_fails(ip)
        if not (auth.droits(u) & {"app_chantier", "scan_panneaux"}):
            return jsonify({"error": "Votre compte n'a pas accès à l'app chantier. Demandez-le à l'administrateur."}), 403
        tok = secrets.token_urlsafe(32)
        with _lock:
            t = _load_tokens()
            t[_h(tok)] = {"user": name.lower(), "nom": u["nom"], "cree": dt.datetime.now().isoformat(timespec="seconds"),
                          "appareil": (d.get("appareil") or request.headers.get("User-Agent", ""))[:120]}
            _save_tokens(t)
        auth.log_action("connexion app mobile", "", user=u["nom"])
        return jsonify({"jeton": tok, "nom": u["nom"], "droits": sorted(auth.droits(u))})

    @app.route("/api/m/logout", methods=["POST"])
    def api_m_logout():
        tok = request.headers.get("X-Jeton", "")
        with _lock:
            t = _load_tokens()
            if t.pop(_h(tok), None):
                _save_tokens(t)
        return jsonify({"ok": True})

    @app.route("/api/m/ref")
    @need_token
    def api_m_ref(u):
        """Ouvrages et types de travaux (gardés dans le téléphone pour travailler sans réseau)."""
        import champ_pv
        import referentiel
        ouv = referentiel.complet(load_config(), scan_rfi_files, systems_summary)
        c = champ_pv.load_cfg()
        return jsonify({"ouvrages": ouv, "nom": u["nom"], "droits": sorted(u["droits"]),
                        "champ": {"sous_champs": c.get("sous_champs", 36), "quarts": c.get("quarts", list("ABCD"))}})

    @app.route("/api/m/declaration", methods=["POST"])
    @need_token
    def api_m_decl(u):
        if "app_chantier" not in u["droits"]:
            return jsonify({"error": "Votre compte ne peut pas envoyer de demandes d'inspection."}), 403
        try:
            d = json.loads(request.form.get("data") or "{}")
        except ValueError:
            return jsonify({"error": "Données illisibles"}), 400
        did = str(d.get("id") or "")
        if not ID_RE.match(did):
            return jsonify({"error": "Identifiant invalide"}), 400
        with _lock:
            old = load(did)
            if old:  # renvoi de la même déclaration (le téléphone n'avait pas reçu la réponse) : pas de doublon
                return jsonify({"ok": True, "recu": old["recu"], "deja": True})
            jumelle = doublon(u["user"], d)
            if jumelle:  # même demande envoyée plusieurs fois (appuis répétés sur « Envoyer ») : une seule est gardée
                if not jumelle.get("photos") and request.files.getlist("photos"):
                    os.makedirs(_path(jumelle["id"], "photos"), exist_ok=True)
                    for i, f in enumerate(request.files.getlist("photos")[:20], 1):
                        f.save(_path(jumelle["id"], "photos", f"photo{i:02d}.jpg"))
                        jumelle.setdefault("photos", []).append(f"photo{i:02d}.jpg")
                    save(jumelle)
                auth.log_action("déclaration en double ignorée", f"{did} = {jumelle['id']} · {str(d.get('objet') or '')[:60]}", user=u["nom"])
                return jsonify({"ok": True, "recu": jumelle["recu"], "deja": True})
            os.makedirs(_path(did, "photos"), exist_ok=True)
            photos = []
            for i, f in enumerate(request.files.getlist("photos")[:20], 1):
                name = f"photo{i:02d}.jpg"
                f.save(_path(did, "photos", name))
                photos.append(name)
            txt = lambda k, n=500: str(d.get(k) or "").strip()[:n]
            jour = date_du_jour(txt("fait_le", 30))
            rec = {"id": did, "auteur": u["user"], "auteur_nom": u["nom"],
                   "ouvrage": txt("ouvrage", 10), "ouvrage_nom": txt("ouvrage_nom", 120),
                   "type": txt("type", 60), "type_nom": txt("type_nom", 120), "objet": txt("objet", 400),
                   "localisation": txt("localisation", 300), "date_souhaitee": jour,
                   "remarque": txt("remarque", 2000), "gps": d.get("gps") if isinstance(d.get("gps"), dict) else None,
                   "fait_le": txt("fait_le", 30), "recu": dt.datetime.now().isoformat(timespec="seconds"),
                   "statut": "recue", "photos": photos}
            save(rec)
        auth.log_action("déclaration reçue", f"{rec['ouvrage']} {rec['objet'][:80]}", user=u["nom"])
        notifier(rec)
        return jsonify({"ok": True, "recu": rec["recu"]})

    @app.route("/api/m/mes-declarations")
    @need_token
    def api_m_mine(u):
        if "app_chantier" not in u["droits"]:
            return jsonify([])
        tous = request.args.get("tous") == "1" and "voir_declarations" in u["droits"]
        return jsonify([public(d) for d in all_decl() if tous or d.get("auteur") == u["user"]][:300])

    @app.route("/api/m/photo/<did>/<name>")
    def api_m_photo(did, name):
        """Photo : par jeton (l'auteur) sur l'app mobile, ou par session au bureau."""
        if not ID_RE.match(did) or not re.fullmatch(r"photo\d{2}\.jpg", name):
            return Response("Introuvable", status=404)
        d = load(did)
        u = token_user()
        office = not is_internet() and auth.has("traiter_declarations")
        if not d or not (office or (u and (u["user"] == d.get("auteur") or "voir_declarations" in u["droits"]))):
            return Response("Introuvable", status=404)
        return send_file(_path(did, "photos", name), mimetype="image/jpeg")

    # ---------------- bureau
    @app.route("/declarations")
    def decl_page():
        return Response(OFFICE_PAGE, mimetype="text/html")

    @app.route("/api/declarations")
    def api_decls():
        return jsonify([public(d, True) for d in all_decl()])

    @app.route("/api/declarations/<did>", methods=["POST"])
    def api_decl_update(did):
        if not ID_RE.match(did):
            return jsonify({"error": "Identifiant invalide"}), 400
        b = request.get_json() or {}
        with _lock:
            d = load(did)
            if not d:
                return jsonify({"error": "Déclaration introuvable"}), 404
            if b.get("statut") in ("recue", "refusee", "rfi"):
                d["statut"] = b["statut"]
                d["motif"] = str(b.get("motif") or "")[:500] if b["statut"] == "refusee" else d.get("motif")
                if b["statut"] == "rfi" and b.get("rfi"):
                    d["rfi"] = str(b["rfi"])[:200]
                d["traite_le"] = dt.datetime.now().isoformat(timespec="seconds")
                d["traite_par"] = (auth.current_user() or {}).get("nom", "")
                save(d)
        auth.log_action("déclaration " + str(b.get("statut")), did)
        return jsonify(public(d, True))

    def _ingenieurs():
        return sorted(({"user": k, "nom": u.get("nom", k)} for k, u in auth.load_users().items()
                       if "app_chantier" in auth.droits(u)), key=lambda x: x["nom"].lower())

    @app.route("/api/declarations/listes")
    def api_decl_listes():
        """Pour le formulaire « Modifier » : ouvrages / types et ingénieurs."""
        import referentiel
        return jsonify({"ouvrages": referentiel.complet(load_config(), scan_rfi_files, systems_summary),
                        "ingenieurs": _ingenieurs()})

    def _appliquer(d, b, par, source, nouvelles=()):
        """Applique une correction (bureau ou ingénieur) à la déclaration d (déjà chargée, verrou pris).
        Retourne (champs modifiés, erreur). L'historique garde l'ancienne valeur ; les photos retirées sont
        rangées dans photos_retirees/ (jamais effacées)."""
        import referentiel
        did = d["id"]
        txt = lambda k, n: str(b.get(k) or "").strip()[:n]
        new = {"objet": txt("objet", 400), "localisation": txt("localisation", 300),
               "date_souhaitee": txt("date_souhaitee", 10), "remarque": txt("remarque", 2000)}
        if not new["objet"]:
            return None, "L'objet ne peut pas être vide."
        if source == "terrain":  # l'ingénieur ne choisit pas la date : c'est toujours le jour de la déclaration
            new["date_souhaitee"] = d.get("date_souhaitee") or ""
        if new["date_souhaitee"] and not re.fullmatch(r"\d{4}-\d{2}-\d{2}", new["date_souhaitee"]):
            return None, "Date souhaitée invalide."
        ref = referentiel.complet(load_config(), scan_rfi_files, systems_summary, pour_telephone=False)
        ouv = {o["code"]: o for o in ref["ouvrages"]}
        code = txt("ouvrage", 10)
        if code != d.get("ouvrage"):
            if code not in ouv:
                return None, "Ouvrage inconnu."
            new.update(ouvrage=code, ouvrage_nom=ouv[code]["nom"])
        o = ouv.get(code)
        key = txt("type", 60)
        if key != d.get("type") or "ouvrage" in new:
            types = {t["key"]: t["nom"] for t in ((o or {}).get("types", []) + ref["communs"])}
            if key == "autre":
                types["autre"] = "Autre"
            if key and key not in types:
                return None, "Type de travaux inconnu pour cet ouvrage."
            new.update(type=key, type_nom=types.get(key, ""))
        if source == "bureau":
            aut = txt("auteur", 80).lower()
            if aut and aut != d.get("auteur"):
                ing = {i["user"]: i["nom"] for i in _ingenieurs()}
                if aut not in ing:
                    return None, "Cet utilisateur n'a pas accès à l'app chantier."
                new.update(auteur=aut, auteur_nom=ing[aut])
        avant = list(d.get("photos") or [])
        suppr = [p for p in (b.get("photos_suppr") or []) if p in avant]
        champs = {k: [d.get(k), v] for k, v in new.items() if (d.get(k) or "") != (v or "")}
        apres = [p for p in avant if p not in suppr]
        if suppr:
            os.makedirs(_path(did, "photos_retirees"), exist_ok=True)
            for p in suppr:
                dst = _path(did, "photos_retirees", p)
                if os.path.exists(dst):  # même nom déjà retiré une fois : on garde les deux
                    dst = _path(did, "photos_retirees", dt.datetime.now().strftime("%Y%m%d%H%M%S_") + p)
                try:
                    os.replace(_path(did, "photos", p), dst)
                except OSError:
                    pass
        if nouvelles:
            os.makedirs(_path(did, "photos"), exist_ok=True)
            pris = set(os.listdir(_path(did, "photos")))
            n = 1
            for f in nouvelles:
                if len(apres) >= 20:
                    break
                while f"photo{n:02d}.jpg" in pris or os.path.exists(_path(did, "photos_retirees", f"photo{n:02d}.jpg")):
                    n += 1
                name = f"photo{n:02d}.jpg"
                f.save(_path(did, "photos", name))
                pris.add(name)
                apres.append(name)
        if apres != avant:
            champs["photos"] = [avant, apres]
        if not champs:
            return {}, None
        now = dt.datetime.now().isoformat(timespec="seconds")
        for k, (_, v) in champs.items():
            d[k] = v
        m = {"le": now, "par": par, "source": source, "champs": champs}
        if b.get("mid"):
            m["mid"] = str(b["mid"])[:64]
        d.setdefault("modifs", []).append(m)
        d["modifie_le"], d["modifie_par"], d["modifie_source"] = now, par, source
        return champs, None

    @app.route("/api/declarations/<did>/modifier", methods=["POST"])
    def api_decl_edit(did):
        """Correction d'une déclaration par le bureau (l'historique garde l'ancienne valeur)."""
        if not ID_RE.match(did):
            return jsonify({"error": "Identifiant invalide"}), 400
        b = request.get_json() or {}
        with _lock:
            d = load(did)
            if not d:
                return jsonify({"error": "Déclaration introuvable"}), 404
            champs, err = _appliquer(d, b, (auth.current_user() or {}).get("nom", ""), "bureau")
            if err:
                return jsonify({"error": err}), 400
            if champs:
                save(d)
        if champs:
            auth.log_action("déclaration modifiée", f"{did} : " + ", ".join(champs))
        return jsonify(public(d, True))

    @app.route("/api/declarations/<did>/supprimer", methods=["POST"])
    def api_decl_suppr(did):
        """Super admin : la déclaration quitte la liste. Elle est rangée dans declarations/_corbeille (jamais effacée)."""
        if not ID_RE.match(did):
            return jsonify({"error": "Identifiant invalide"}), 400
        with _lock:
            d = load(did)
            if not d:
                return jsonify({"error": "Déclaration introuvable"}), 404
            corb = os.path.join(DIR, "_corbeille")
            os.makedirs(corb, exist_ok=True)
            d["supprime_le"] = dt.datetime.now().isoformat(timespec="seconds")
            d["supprime_par"] = (auth.current_user() or {}).get("nom", "")
            save(d)
            os.replace(_path(did), os.path.join(corb, did + "_" + dt.datetime.now().strftime("%Y%m%d%H%M%S")))
        auth.log_action("déclaration supprimée", f"{did} : {d.get('auteur_nom', '')} · {d.get('objet', '')[:80]}")
        return jsonify({"ok": True})

    @app.route("/api/m/declaration/<did>/modifier", methods=["POST"])
    @need_token
    def api_m_decl_edit(u, did):
        """Modification de sa propre déclaration par l'ingénieur, depuis le téléphone.
        Possible tant que le RFI n'est pas créé ; une demande refusée modifiée repart « à valider »."""
        if "app_chantier" not in u["droits"]:
            return jsonify({"error": "Votre compte ne peut pas modifier de demandes."}), 403
        if not ID_RE.match(did):
            return jsonify({"error": "Identifiant invalide"}), 400
        try:
            b = json.loads(request.form.get("data") or "{}")
        except ValueError:
            return jsonify({"error": "Données illisibles"}), 400
        with _lock:
            d = load(did)
            if not d or d.get("auteur") != u["user"]:
                return jsonify({"error": "Cette demande n'est pas à votre nom.", "definitif": True}), 403
            mid = str(b.get("mid") or "")
            if mid and any(m.get("mid") == mid for m in d.get("modifs") or []):  # renvoi : déjà enregistrée
                return jsonify({"ok": True, "deja": True, "declaration": public(d)})
            if d.get("statut") == "rfi":
                return jsonify({"error": "Le RFI de cette demande est déjà créé : la modification n'a pas été prise "
                                         "en compte. Demandez la correction au bureau.", "definitif": True}), 409
            champs, err = _appliquer(d, b, u["nom"], "terrain", request.files.getlist("photos")[:20])
            if err:
                return jsonify({"error": err, "definitif": True}), 400
            renvoyee = bool(champs) and d.get("statut") == "refusee"
            if renvoyee:
                d["modifs"][-1]["champs"]["statut"] = ["refusee", "recue"]
                d["statut"] = "recue"
            if champs:
                save(d)
        if champs:
            auth.log_action("déclaration modifiée par l'ingénieur", f"{did} : " + ", ".join(champs)
                            + (" (demande refusée renvoyée)" if renvoyee else ""), user=u["nom"])
        return jsonify({"ok": True, "declaration": public(d), "renvoyee": renvoyee})

    @app.route("/api/declarations/nombre")
    def api_decl_count():
        return jsonify({"nouvelles": count_new() if auth.has("traiter_declarations") else 0})


# ====================================================================== pages
SERVICE_WORKER = r"""
// RFI Terrain : garde l'app disponible sans réseau et renvoie les déclarations en attente.
const CACHE='rfi-terrain-v2';
const SHELL=['/m','/m/manifest.json','/m/icone-192.png','/m/icone-512.png','/m/zxing.min.js'];
self.addEventListener('install',e=>{e.waitUntil(caches.open(CACHE).then(c=>c.addAll(SHELL)).then(()=>self.skipWaiting()))});
self.addEventListener('activate',e=>{e.waitUntil(caches.keys().then(ks=>Promise.all(ks.filter(k=>k!==CACHE).map(k=>caches.delete(k)))).then(()=>self.clients.claim()))});
self.addEventListener('fetch',e=>{
  const u=new URL(e.request.url);
  if(e.request.method!=='GET'||u.pathname.startsWith('/api/'))return;
  // page et icônes : réseau d'abord (mise à jour), sinon la copie gardée
  e.respondWith(fetch(e.request).then(r=>{const c=r.clone();caches.open(CACHE).then(x=>x.put(e.request,c));return r}).catch(()=>caches.match(e.request)));
});
// Android : renvoi même si l'app est fermée
// si le PC n'est pas joignable, l'échec est signalé : Android refera l'essai plus tard, même app fermée
self.addEventListener('sync',e=>{if(e.tag==='envoi-declarations')e.waitUntil(sendQueue().then(r=>{if(r.pending)throw new Error('PC injoignable')}))});
self.addEventListener('message',e=>{if(e.data==='envoyer')e.waitUntil(sendQueue())});
""" + r"""
let _db=null;
function idb(){return _db||(_db=new Promise((ok,ko)=>{const r=indexedDB.open('rfi-terrain',2);
  r.onupgradeneeded=()=>{const db=r.result;[['file','id'],['kv',null],['scans','id']].forEach(([n,k])=>{if(!db.objectStoreNames.contains(n))db.createObjectStore(n,k?{keyPath:k}:undefined)})};
  r.onsuccess=()=>{const db=r.result;db.onversionchange=()=>{db.close();_db=null};ok(db)};r.onerror=()=>{_db=null;ko(r.error)}}))}
function tx(db,store,mode,fn){return new Promise((ok,ko)=>{const t=db.transaction(store,mode);const s=t.objectStore(store);const res=fn(s);
  t.oncomplete=()=>ok(res&&res.result!==undefined?res.result:res);t.onerror=()=>ko(t.error)})}
let sending=null,sendingAt=0;
const limite=ms=>(self.AbortSignal&&AbortSignal.timeout)?AbortSignal.timeout(ms):undefined;  // une requête bloquée ne bloque pas la file
async function sendQueue(){
  if(sending&&Date.now()-sendingAt<180000)return sending;
  sendingAt=Date.now();
  sending=(async()=>{
    const db=await idb();
    const jeton=await tx(db,'kv','readonly',s=>s.get('jeton'));
    if(!jeton){(await self.clients.matchAll({type:'window',includeUncontrolled:true})).forEach(c=>c.postMessage({envoyees:0,pending:1,erreur:'Reconnectez-vous'}));return {sent:0,pending:1}}
    const items=await tx(db,'file','readonly',s=>s.getAll());
    let sent=0,pending=0,rapport=null,erreur='';
    // 1) scans des panneaux d'abord (petits, rapides), par lots de 200 ; ils ne sont plus bloqués par une déclaration en échec
    {
      const sc=await tx(db,'scans','readonly',s=>s.getAll())||[];
      // supprimé avant tout envoi : part quand même, marqué « supprimé », pour que le bureau le voie en rouge
      const aj=sc.filter(x=>x.etat==='attente'||(x.etat==='suppr'&&!x.recu)),su=sc.filter(x=>x.etat==='suppr'&&x.recu);
      for(let i=0;i<Math.max(aj.length,su.length);i+=200){
        const A=aj.slice(i,i+200),S=su.slice(i,i+200);
        let r;
        try{r=await fetch('/api/m/panneaux',{method:'POST',signal:limite(45000),headers:{'X-Jeton':jeton,'Content-Type':'application/json'},
          body:JSON.stringify({ajouts:A.map(x=>({id:x.id,serie:x.serie,sc:x.sc,quart:x.quart,scanne_le:x.scanne_le,gps:x.gps||null,liste:x.liste||'',
            supprime:x.etat==='suppr'?1:0,supprime_le:x.supprime_le||null,modif:x.modif||null})),suppressions:S.map(x=>x.id)})})}
        catch(e){pending=1;erreur='Bureau injoignable (réseau ou PC du bureau)';break}
        if(r.status===401){await tx(db,'kv','readwrite',s=>s.put(true,'reconnexion'));erreur='Reconnectez-vous';break}
        let j=null;try{j=await r.json()}catch(e){}
        if(!r.ok||!j){pending=1;erreur='Scans refusés par le bureau : '+((j&&j.error)||('erreur '+r.status));break}
        await new Promise((ok,ko)=>{const t=db.transaction('scans','readwrite'),st=t.objectStore('scans');
          for(const x of A){if(x.etat==='suppr')continue;const g=st.get(x.id);g.onsuccess=()=>{const cur=g.result;
            // supprimé par l'ingénieur pendant l'envoi : reste « suppr » et partira au prochain envoi
            if(!cur||cur.etat!=='attente')return;
            if(j.refus&&j.refus[x.id]){cur.etat='refuse';cur.refus=j.refus[x.id]}else{cur.etat='envoye';delete cur.modif;cur.recu=j.recu||new Date().toISOString();if(j.doublons&&j.doublons[x.id])cur.doublon=j.doublons[x.id]}
            st.put(cur)}}
          for(const id of (j.suppressions||[]))st.delete(id);
          t.oncomplete=ok;t.onerror=()=>ko(t.error)});
        if(j.rapport){rapport={...j.rapport,supprimes:(rapport&&rapport.supprimes||0)+(j.supprimes||0)};await tx(db,'kv','readwrite',s=>s.put(j.rapport,'pan_rapport'))}  // accusé de réception du bureau
        else if(j.supprimes)rapport={supprimes:(rapport&&rapport.supprimes||0)+j.supprimes};
        sent+=A.length+S.length;
      }
    }
    // 2) déclarations, modifications, cartons
    const pg=await tx(db,'kv','readonly',s=>s.get('envoi_page'));  // la page est déjà en train d'envoyer les demandes
    if(!/injoignable|Reconnectez/i.test(erreur)&&!(pg&&Date.now()-pg<360000))for(const it of items.filter(i=>i.etat!=='envoyee'&&i.etat!=='echec')){
      const fd=new FormData();fd.append('data',JSON.stringify(it.data));
      if(it.kind==='carton'){  // carton de panneaux abîmé (non ouvert)
        (it.photos||[]).forEach((b,i)=>fd.append('photos',b,'photo'+(i+1)+'.jpg'));
        [].concat(it.packing||[]).forEach((b,i)=>fd.append('packing',b,'packing'+(i+1)+'.jpg'));
        let r;
        try{r=await fetch('/api/m/panneaux/carton',{method:'POST',headers:{'X-Jeton':jeton},body:fd,signal:limite(120000)})}catch(e){pending=1;erreur='Bureau injoignable (réseau ou PC du bureau)';break}
        if(r.status===401){await tx(db,'kv','readwrite',s=>s.put(true,'reconnexion'));erreur='Reconnectez-vous';break}
        let j=null;try{j=await r.json()}catch(e){}
        if(!r.ok||!j){if(j&&j.definitif){it.etat='echec';it.photos=[]}it.erreur=(j&&j.error)||('Erreur '+r.status);await tx(db,'file','readwrite',s=>s.put(it));if(!j)pending=1;erreur=it.erreur;continue}
        it.etat='envoyee';it.recu=j.recu;it.nb_photos=(it.nb_old||0)+(it.photos||[]).length;it.photos=[];it.packing=null;delete it.erreur;
        await tx(db,'file','readwrite',s=>s.put(it));sent++;continue;
      }
      if(it.kind==='modif'){  // modification d'une demande déjà au bureau
        (it.photos||[]).forEach((b,i)=>fd.append('photos',b,'ajout'+(i+1)+'.jpg'));
        let r;
        try{r=await fetch('/api/m/declaration/'+encodeURIComponent(it.did)+'/modifier',{method:'POST',headers:{'X-Jeton':jeton},body:fd,signal:limite(120000)})}catch(e){pending=1;erreur='Bureau injoignable (réseau ou PC du bureau)';break}
        if(r.status===401){await tx(db,'kv','readwrite',s=>s.put(true,'reconnexion'));erreur='Reconnectez-vous';break}
        let j=null;try{j=await r.json()}catch(e){}
        if(!r.ok||!j){if(j&&j.definitif){it.etat='echec';it.photos=[]}it.erreur=(j&&j.error)||('Erreur '+r.status);await tx(db,'file','readwrite',s=>s.put(it));if(!j)pending=1;erreur=it.erreur;continue}
        await tx(db,'file','readwrite',s=>s.delete(it.id));sent++;continue;
      }
      (it.photos||[]).forEach((b,i)=>fd.append('photos',b,'photo'+(i+1)+'.jpg'));
      let r;
      try{r=await fetch('/api/m/declaration',{method:'POST',headers:{'X-Jeton':jeton},body:fd,signal:limite(120000)})}catch(e){pending=1;erreur='Bureau injoignable (réseau ou PC du bureau)';break}  // pas de réseau ou PC éteint : on réessaiera
      if(r.status===401){await tx(db,'kv','readwrite',s=>s.put(true,'reconnexion'));break}
      if(!r.ok){it.erreur='Erreur '+r.status;await tx(db,'file','readwrite',s=>s.put(it));erreur='Déclaration refusée par le bureau ('+it.erreur+')';continue}
      const j=await r.json();
      it.etat='envoyee';it.recu=j.recu;it.photos=[];it.nb_photos=(it.data.nb_photos||0);delete it.erreur;
      await tx(db,'file','readwrite',s=>s.put(it));sent++;
    }
    const cl=await self.clients.matchAll({type:'window',includeUncontrolled:true});cl.forEach(c=>c.postMessage({envoyees:sent,pending,rapport,erreur}));
    return {sent,pending};
  })().finally(()=>{sending=null});
  return sending;
}
"""

MOBILE_PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<meta name="theme-color" content="#1d2330"><link rel="manifest" href="/m/manifest.json">
<link rel="apple-touch-icon" href="/m/icone-192.png"><meta name="apple-mobile-web-app-capable" content="yes">
<meta name="mobile-web-app-capable" content="yes"><meta name="apple-mobile-web-app-title" content="RFI Terrain">
<meta name="apple-mobile-web-app-status-bar-style" content="black">
<title>RFI Terrain</title>
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#4b5563;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
body{margin:0;background:var(--bg);color:var(--ink);font:16px/1.4 -apple-system,"Segoe UI",Roboto,sans-serif;padding-bottom:env(safe-area-inset-bottom)}
header{background:#1d2330;color:#fff;padding:12px 16px;padding-top:calc(12px + env(safe-area-inset-top));display:flex;align-items:center;gap:10px;position:sticky;top:0;z-index:5}
header b{flex:1;font-size:17px}#net{font-size:12px;padding:3px 8px;border-radius:999px;background:#16794a}#net.off{background:#b42318}
main{padding:14px;max-width:640px;margin:0 auto}
.card{background:var(--card);border:1px solid var(--line);border-radius:12px;padding:14px;margin-bottom:14px}
label{display:block;font-size:15px;color:var(--mut);margin:14px 0 5px}
.req{color:var(--err);font-weight:700}.ferr{color:var(--err);font-size:14px;font-weight:600;margin-top:5px}.bad,.bad:focus{border-color:var(--err)!important;outline:2px solid var(--err);box-shadow:0 0 0 2px rgba(180,35,24,.2)}
.datev{padding:11px 12px;border:1px solid var(--line);border-radius:9px;background:#f4f5f7;font-weight:600}
.phb{display:flex;gap:8px}.phb label{margin:0;flex:2;text-align:center;color:#fff;font-size:16px}.phb label.sec{flex:1;color:var(--ink)}
.ban{padding:14px;border-radius:10px;margin-bottom:12px;font-size:16px;font-weight:600}.ban.ok{background:#e7f6ee;color:var(--ok)}.ban.wait{background:#fff4e5;color:var(--warn)}
input,select,textarea{width:100%;font:inherit;padding:11px 12px;border:1px solid var(--line);border-radius:9px;background:#fff;color:var(--ink)}
textarea{min-height:80px}
.btn{display:block;width:100%;border:0;border-radius:10px;padding:14px;font:inherit;font-weight:600;background:var(--acc);color:#fff;margin-top:14px}
.btn.sec{background:#e8edf5;color:var(--ink)}.btn:disabled{opacity:.5}
.tabs{display:flex;gap:8px;margin-bottom:14px}.tabs button{flex:1;padding:10px;border-radius:9px;border:1px solid var(--line);background:#fff;font:inherit}
.tabs button.on{background:#1d2330;color:#fff;border-color:#1d2330}
.ph{display:flex;gap:14px;flex-wrap:wrap;margin-top:10px}.ph div{display:flex;flex-direction:column;gap:6px;width:84px}.ph img{width:84px;height:84px;object-fit:cover;border-radius:8px}
.ph button{width:84px;min-height:44px;border-radius:8px;border:0;background:#fdecea;color:var(--err);font:inherit;font-size:14px;font-weight:600}
.it{border-bottom:1px solid var(--line);padding:10px 0}.it:last-child{border:0}
.tag{display:inline-block;font-size:12px;font-weight:600;border-radius:6px;padding:2px 8px}
.t-wait{background:#fff4e5;color:var(--warn)}.t-ok{background:#e7f6ee;color:var(--ok)}.t-rfi{background:#e8f0fd;color:#1f4f9a}.t-ko{background:#fdecea;color:var(--err)}
.small{font-size:14px;color:var(--mut)}.msg{padding:10px 12px;border-radius:9px;margin-top:10px;font-size:14px}
.msg.ok{background:#e7f6ee;color:var(--ok)}
.kp{display:grid;grid-template-columns:repeat(4,1fr);gap:6px;margin:8px 0;text-align:center}.kp b{display:block;font-size:22px}.kp span{font-size:13px;color:var(--mut)}
#rapToast{position:fixed;left:12px;right:12px;bottom:calc(16px + env(safe-area-inset-bottom));background:#16794a;color:#fff;padding:12px 14px;border-radius:10px;font-size:14.5px;z-index:60;box-shadow:0 4px 16px #0004}
.mono{font-family:ui-monospace,Consolas,monospace}
.sync{display:flex;gap:10px;align-items:center;margin-bottom:12px}
.sync button{flex:none;border:1px solid var(--line);background:#fff;border-radius:9px;padding:9px 14px;min-height:48px;font:inherit;font-weight:600;color:var(--ink)}
.sync button:disabled{opacity:.5}.sync span{font-size:12.5px;color:var(--mut);line-height:1.3}
#inst,#maj{max-width:640px;margin:0 auto;padding:14px 14px 0}#inst:empty,#maj:empty{display:none}
.maj{background:#1f5fbf;color:#fff;border-radius:12px;padding:12px 14px}.maj .small{color:#dbe6fa;white-space:pre-line}
.maj .btn{background:#fff;color:#1f5fbf;margin-top:10px}.maj.fait{background:#16794a}.maj .x{border:0;background:transparent;color:#fff;font-size:20px;padding:4px 8px;min-width:48px;min-height:48px;flex:none;align-self:flex-start}
#majBloc{position:fixed;inset:0;z-index:60;background:rgba(29,35,48,.92);display:flex;align-items:center;justify-content:center;padding:20px}
#majBloc .maj{max-width:420px;width:100%}
.inst{background:#fff;border:2px solid var(--acc);border-radius:12px;padding:12px 14px;box-shadow:0 2px 10px rgba(31,95,191,.15)}
.inst .x{border:0;background:transparent;font-size:20px;color:var(--mut);padding:4px 8px;min-width:48px;min-height:48px;align-self:flex-start;flex:none}
.inst ol{margin:10px 0 0;padding-left:20px}.inst li{margin:4px 0}
.inst .btn{margin-top:10px}
.del{border:0;background:#fdecea;color:var(--err);border-radius:8px;padding:10px 12px;font-size:16px}
#scan{position:fixed;inset:0;background:#000;z-index:50;display:flex;flex-direction:column}
#scan video{flex:1;width:100%;min-height:0;object-fit:cover}
#scan .frame{position:absolute;left:7%;right:7%;top:28%;height:22%;border:3px solid rgba(255,255,255,.9);border-radius:12px;box-shadow:0 0 0 9999px rgba(0,0,0,.35);pointer-events:none;transition:border-color .15s}
#scan .frame.ok{border-color:#2ecc71}#scan .frame.ko{border-color:#ff5a4f}
#scan .sbar{background:#1d2330;color:#fff;padding:12px 14px calc(12px + env(safe-area-inset-bottom))}
#scan .slast{font-family:ui-monospace,Consolas,monospace;padding:10px;border-radius:8px;margin:8px 0;background:#2b3446;word-break:break-all}
#scan .slast.ok{background:#16794a}#scan .slast.ko{background:#b42318}
.chips{display:flex;flex-wrap:wrap;gap:6px;margin:4px 0}
.chip{border:1px solid var(--line);background:#fff;border-radius:18px;padding:7px 12px;font:inherit;font-size:14px;color:var(--ink)}
.chip small{display:block;font-size:11px;color:var(--mut)}.chip.on{background:#1d2330;color:#fff;border-color:#1d2330}.chip.on small{color:#cfd6e4}
.btn.pm{width:52px;margin:0;font-size:22px;padding:8px 0}
#scan .btn{margin-top:0}.msg.err{background:#fdecea;color:var(--err)}.msg.warn{background:#fff4e5;color:var(--warn)}
</style></head><body>
<header><b>RFI Terrain</b><span id="net">en ligne</span></header>
<div id="maj"></div><div id="inst"></div>
<main id="app"></main>
<div style="text-align:center;color:#9aa3b2;font-size:12px;padding:6px 0 18px">RFI Terrain · version <span id="appNom"></span></div>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
// ---------- stockage dans le téléphone (même base que le service worker)
let _db=null;
function idb(){return _db||(_db=new Promise((ok,ko)=>{const r=indexedDB.open('rfi-terrain',2);
  r.onupgradeneeded=()=>{const db=r.result;[['file','id'],['kv',null],['scans','id']].forEach(([n,k])=>{if(!db.objectStoreNames.contains(n))db.createObjectStore(n,k?{keyPath:k}:undefined)})};
  r.onsuccess=()=>{const db=r.result;db.onversionchange=()=>{db.close();_db=null};ok(db)};r.onerror=()=>{_db=null;ko(r.error)}}))}
function tx(store,mode,fn){return idb().then(db=>new Promise((ok,ko)=>{const t=db.transaction(store,mode);const res=fn(t.objectStore(store));
  t.oncomplete=()=>ok(res&&res.result!==undefined?res.result:undefined);t.onerror=()=>ko(t.error)}))}
const kvGet=k=>tx('kv','readonly',s=>s.get(k)),kvSet=(k,v)=>tx('kv','readwrite',s=>s.put(v,k)),kvDel=k=>tx('kv','readwrite',s=>s.delete(k));
const enAttente=x=>x.etat!=='envoyee'&&x.etat!=='echec';
const uuid=()=>(crypto.randomUUID?crypto.randomUUID():Date.now().toString(36)+'-'+Math.random().toString(36).slice(2,12));
let JETON=null,NOM='',REF=null,TAB='new',PHOTOS=[],GPS=null;
if(navigator.storage&&navigator.storage.persist)navigator.storage.persist();  // demande au téléphone de ne pas effacer la file
// ---------- mises à jour publiées par le bureau
const APP_VERSION=parseInt('__APP_VERSION__',10)||1,APP_NOM='__APP_NOM__';
let MAJ=null;
async function checkMaj(){
  if(!navigator.onLine)return;
  try{const h={'X-Version':String(APP_VERSION)};if(JETON)h['X-Jeton']=JETON;
    const j=await (await fetch('/api/m/version',{cache:'no-store',headers:h})).json();
    if(j.version>APP_VERSION&&(!MAJ||MAJ.version!==j.version)){MAJ=j;showMaj();
      // notification du téléphone si l'app est en arrière-plan et que l'ingénieur l'a autorisée
      if(document.hidden&&'Notification' in window&&Notification.permission==='granted')
        try{(await navigator.serviceWorker.ready).showNotification('RFI Terrain : mise à jour disponible',{body:j.notes,icon:'/m/icone-192.png',tag:'maj'})}catch(e){}}
  }catch(e){}
}
function showMaj(){
  const b=$('maj');const old=$('majBloc');if(old)old.remove();
  if(!MAJ){b.innerHTML='';return}
  const html=`<div class="maj"><div style="display:flex;gap:8px"><div style="flex:1;min-width:0"><b>🔄 ${MAJ.obligatoire?'Mise à jour obligatoire':'Nouvelle version de l\'application'}${MAJ.nom?' – version '+esc(MAJ.nom):''}</b>
    <div class="small">Version actuelle du téléphone : ${esc(APP_NOM)}</div>
    <div class="small" style="margin-top:4px">${esc(MAJ.notes)}</div></div>
    ${MAJ.obligatoire?'':`<button class="x" onclick="MAJ=null;showMaj()" aria-label="Plus tard" title="Plus tard">✕</button>`}</div>
    <button class="btn" id="majGo" onclick="majNow()">Mettre à jour maintenant</button>
    <div class="small" style="margin-top:6px">Les demandes et scans en attente sont conservés.</div></div>`;
  if(MAJ.obligatoire){b.innerHTML='';const d=document.createElement('div');d.id='majBloc';d.innerHTML=html;document.body.appendChild(d)}
  else b.innerHTML=html;
}
async function majNow(){
  const f=$('fObj');
  if(TAB==='edit'&&!confirm('La modification en cours (pas encore enregistrée) sera perdue. Mettre à jour quand même ?'))return;
  if(TAB==='new'&&f&&f.dataset.edit&&f.value.trim()&&!confirm('La demande en cours de saisie (pas encore envoyée) sera perdue. Mettre à jour quand même ?'))return;
  if(SCAN)stopScan();
  const g=$('majGo');if(g){g.disabled=true;g.textContent='Mise à jour…'}
  localStorage.setItem('maj_depuis',String(APP_VERSION));
  try{const reg=await navigator.serviceWorker.getRegistration('/m');
    if(reg){await Promise.race([new Promise(ok=>{navigator.serviceWorker.addEventListener('controllerchange',ok,{once:true});reg.update().catch(ok)}),
                                 new Promise(ok=>setTimeout(ok,6000))])}}catch(e){}
  location.reload();
}
function majFaite(){  // après la mise à jour : ce qui a changé
  const dep=+localStorage.getItem('maj_depuis')||0;if(!dep||dep>=APP_VERSION)return;
  localStorage.removeItem('maj_depuis');
  fetch('/api/m/version',{cache:'no-store'}).then(r=>r.json()).then(j=>{if(j.version!==APP_VERSION)return;
    $('maj').innerHTML=`<div class="maj fait"><div style="display:flex;gap:8px"><div style="flex:1;min-width:0"><b>✔ Application mise à jour – version ${esc(APP_NOM)}</b>
      <div class="small" style="margin-top:4px">${esc(j.notes)}</div></div><button class="x" onclick="$('maj').innerHTML=''">✕</button></div></div>`}).catch(()=>{});
}
document.addEventListener('visibilitychange',()=>{if(!document.hidden)checkMaj()});
addEventListener('online',checkMaj);
majFaite();
$('appNom').textContent=APP_NOM;
// ---------- installation de l'app sur l'écran d'accueil (proposée à chaque ouverture dans le navigateur)
const STANDALONE=()=>matchMedia('(display-mode: standalone)').matches||navigator.standalone===true;
const UA=navigator.userAgent;
const IOS=/iPad|iPhone|iPod/.test(UA)||(navigator.platform==='MacIntel'&&navigator.maxTouchPoints>1);
const IOS_AUTRE=IOS&&/CriOS|FxiOS|EdgiOS|OPiOS/.test(UA);           // Chrome, Firefox… sur iPhone
const INTEGRE=/FBAN|FBAV|Instagram|Line\/|WhatsApp|Snapchat|; wv\)/.test(UA);  // navigateur intégré à une app (lien ouvert dans WhatsApp…)
let DEFER=null;
addEventListener('beforeinstallprompt',e=>{e.preventDefault();DEFER=e;showInstall()});
addEventListener('appinstalled',()=>{DEFER=null;sessionStorage.setItem('inst_ok','1');showInstall()});
function showInstall(){
  const b=$('inst');if(!b)return;
  if(STANDALONE()||sessionStorage.getItem('inst_non')){b.innerHTML='';return}
  if(sessionStorage.getItem('inst_ok')){b.innerHTML=`<div class="inst"><b>✔ Application installée</b>
    <div class="small">Fermez cette page et ouvrez « RFI Terrain » depuis l'écran d'accueil du téléphone.</div></div>`;return}
  const share='<svg width="16" height="18" viewBox="0 0 16 20" style="vertical-align:-3px" fill="none" stroke="#1f5fbf" stroke-width="1.8"><path d="M8 13V2M4 5.5 8 1.5l4 4M3 9H1.5v9.5h13V9H13"/></svg>';
  let how;
  if(DEFER)how=`<button class="btn" onclick="installer()">📲 Installer l'application</button>`;
  else if(INTEGRE)how=`<ol class="small"><li>Ouvrez le menu <b>⋮</b> ou <b>…</b> de cette fenêtre.</li>
    <li>Choisissez « <b>Ouvrir dans ${IOS?'Safari':'Chrome'}</b> » (ou « Ouvrir dans le navigateur »).</li><li>L'installation vous sera proposée là.</li></ol>`;
  else if(IOS)how=`<ol class="small">${IOS_AUTRE?'<li>De préférence, ouvrez cette page dans <b>Safari</b>.</li>':''}
    <li>Touchez le bouton <b>Partager</b> ${share} ${IOS_AUTRE?'':'en bas de l\'écran'}.</li>
    <li>Faites défiler et touchez « <b>Sur l'écran d'accueil</b> ».</li><li>Touchez « <b>Ajouter</b> » en haut à droite.</li></ol>`;
  else how=`<ol class="small"><li>Ouvrez le menu <b>⋮</b> du navigateur (en haut à droite).</li>
    <li>Touchez « <b>Installer l'application</b> » ou « <b>Ajouter à l'écran d'accueil</b> ».</li><li>Confirmez avec « <b>Installer</b> ».</li></ol>`;
  b.innerHTML=`<div class="inst"><div style="display:flex;gap:10px;align-items:center">
    <img src="/m/icone-192.png" width="46" height="46" style="border-radius:11px" alt="">
    <div style="flex:1;min-width:0"><b>Installez l'application RFI Terrain</b>
    <div class="small">Elle s'ouvre comme une vraie app depuis l'écran d'accueil, marche sans réseau et protège vos envois en attente${IOS?' (dans Safari, l\'iPhone peut effacer les données d\'un site inutilisé quelques jours)':''}.</div></div>
    <button class="x" onclick="sessionStorage.setItem('inst_non','1');showInstall()" aria-label="Plus tard" title="Plus tard">✕</button></div>${how}</div>`;
}
async function installer(){if(!DEFER)return;const d=DEFER;DEFER=null;d.prompt();
  try{const r=await d.userChoice;if(r.outcome==='accepted')sessionStorage.setItem('inst_ok','1')}catch(e){}showInstall()}
showInstall();
// ---------- réseau
function netState(){const on=navigator.onLine;$('net').textContent=on?'en ligne':'hors ligne';$('net').className=on?'':'off'}
addEventListener('online',()=>{netState();flush()});addEventListener('offline',netState);
// ---------- service worker
let SW=null;
if('serviceWorker' in navigator){navigator.serviceWorker.register('/m/sw.js',{scope:'/m'}).then(r=>{SW=r});
  navigator.serviceWorker.addEventListener('message',e=>{if(e.data&&e.data.envoyees!==undefined)afterFlush(e.data)})}
// envoi des scans directement par la page (ne dépend pas du service worker, qui peut rester bloqué sur certains téléphones)
let ENV=null;
function envoyerScans(){
  if(ENV)return ENV;
  ENV=(async()=>{
    if(!JETON||!navigator.onLine)return {n:0,err:navigator.onLine?'':'Pas de réseau'};
    const sc=await scansAll();
    const aj=sc.filter(x=>x.etat==='attente'||(x.etat==='suppr'&&!x.recu)),su=sc.filter(x=>x.etat==='suppr'&&x.recu);
    let n=0,rap=null,sup=0,err='';
    for(let i=0;i<Math.max(aj.length,su.length);i+=100){
      const A=aj.slice(i,i+100),S=su.slice(i,i+100);
      let r;
      try{r=await fetch('/api/m/panneaux',{method:'POST',headers:{'X-Jeton':JETON,'X-Version':String(APP_VERSION),'Content-Type':'application/json'},
        signal:AbortSignal.timeout?AbortSignal.timeout(60000):undefined,
        body:JSON.stringify({ajouts:A.map(x=>({id:x.id,serie:x.serie,sc:x.sc,quart:x.quart,scanne_le:x.scanne_le,gps:x.gps||null,liste:x.liste||'',
          supprime:x.etat==='suppr'?1:0,supprime_le:x.supprime_le||null,modif:x.modif||null})),suppressions:S.map(x=>x.id)})})}
      catch(e){err='Bureau injoignable (réseau ou PC du bureau)';break}
      if(r.status===401){err='Reconnectez-vous';break}
      let j=null;try{j=await r.json()}catch(e){}
      if(!r.ok||!j){err='Scans refusés par le bureau : '+((j&&j.error)||('erreur '+r.status));break}
      await tx('scans','readwrite',st=>{
        for(const x of A){if(x.etat==='suppr')continue;const g=st.get(x.id);g.onsuccess=()=>{const cur=g.result;if(!cur||cur.etat!=='attente')return;
          if(j.refus&&j.refus[x.id]){cur.etat='refuse';cur.refus=j.refus[x.id]}else{cur.etat='envoye';delete cur.modif;cur.recu=j.recu||new Date().toISOString();if(j.doublons&&j.doublons[x.id])cur.doublon=j.doublons[x.id]}
          st.put(cur)}}
        for(const id of (j.suppressions||[]))st.delete(id)});
      if(j.rapport){rap=j.rapport;await kvSet('pan_rapport',j.rapport)}
      sup+=j.supprimes||0;n+=A.length+S.length;
    }
    return {n,rap,sup,err};
  })().catch(e=>({n:0,err:String(e&&e.message||e)})).finally(()=>{ENV=null});
  return ENV}
// envoi des demandes, modifications et cartons (avec photos) directement par la page, une par une
let ENVF=null,PROG='';
function envoyerFile(){
  if(ENVF)return ENVF;
  ENVF=(async()=>{
    if(!JETON||!navigator.onLine)return {n:0,err:navigator.onLine?'':'Pas de réseau'};
    const items=((await tx('file','readonly',s=>s.getAll()))||[]).filter(enAttente);
    let n=0,err='',k=0;
    for(const it of items){
      k++;PROG=`Envoi ${k}/${items.length}…`;syncTxt();
      await kvSet('envoi_page',Date.now());  // le service worker ne renvoie pas en même temps
      const fd=new FormData();fd.append('data',JSON.stringify(it.data));let url;
      if(it.kind==='carton'){(it.photos||[]).forEach((b,i)=>fd.append('photos',b,'photo'+(i+1)+'.jpg'));
        [].concat(it.packing||[]).forEach((b,i)=>fd.append('packing',b,'packing'+(i+1)+'.jpg'));url='/api/m/panneaux/carton'}
      else if(it.kind==='modif'){(it.photos||[]).forEach((b,i)=>fd.append('photos',b,'ajout'+(i+1)+'.jpg'));url='/api/m/declaration/'+encodeURIComponent(it.did)+'/modifier'}
      else{(it.photos||[]).forEach((b,i)=>fd.append('photos',b,'photo'+(i+1)+'.jpg'));url='/api/m/declaration'}
      let r;
      try{r=await fetch(url,{method:'POST',headers:{'X-Jeton':JETON,'X-Version':String(APP_VERSION)},body:fd,signal:AbortSignal.timeout?AbortSignal.timeout(300000):undefined})}
      catch(e){err=navigator.onLine?'Bureau injoignable ou réseau trop lent pour les photos':'Pas de réseau';break}
      if(r.status===401){err='Reconnectez-vous';break}
      let j=null;try{j=await r.json()}catch(e){}
      if(!r.ok||!j){if(j&&j.definitif){it.etat='echec';it.photos=[]}it.erreur=(j&&j.error)||('Erreur '+r.status);await tx('file','readwrite',s=>s.put(it));err=it.erreur;continue}
      if(it.kind==='modif')await tx('file','readwrite',s=>s.delete(it.id));
      else{const nb=it.kind==='carton'?(it.nb_old||0)+(it.photos||[]).length:(it.data.nb_photos||(it.photos||[]).length);
        Object.assign(it,{etat:'envoyee',recu:j.recu,nb_photos:nb,photos:[]});if(it.kind==='carton')it.packing=null;delete it.erreur;
        await tx('file','readwrite',s=>s.put(it))}
      n++;
    }
    await kvDel('envoi_page');
    return {n,err};
  })().catch(e=>({n:0,err:String(e&&e.message||e)})).finally(()=>{ENVF=null;PROG=''});
  return ENVF}
async function flush(){
  if(!SYNC){const d=await envoyerScans();if(d.n)afterFlush({envoyees:d.n,pending:0,rapport:d.rap?{...d.rap,supprimes:d.sup}:(d.sup?{supprimes:d.sup}:null)})  // scans d'abord
    const f=await envoyerFile();if(f.n||f.err)afterFlush({envoyees:f.n,pending:f.err?1:0,erreur:f.err})}  // puis les demandes avec photos
  // demande l'envoi : synchro en arrière-plan (Android) + envoi immédiat par le service worker
  try{const r=await navigator.serviceWorker.ready;if(r.sync)await r.sync.register('envoi-declarations');
    (r.active||navigator.serviceWorker.controller)&&(r.active||navigator.serviceWorker.controller).postMessage('envoyer')}catch(e){}
}
function rapToast(r){let d=$('rapToast');if(!d){d=document.createElement('div');d.id='rapToast';d.onclick=()=>d.remove();document.body.appendChild(d)}
  d.innerHTML=(r.recu?'✔ '+(r.nom?'Liste « '+esc(r.nom)+' » reçue':'Rapport reçu')+' par le bureau à '+new Date(r.recu).toLocaleTimeString('fr-FR',{hour:'2-digit',minute:'2-digit'})+' : <b>'+r.n+'</b> panneau(x).':'✔ Reçu par le bureau.')+(r.supprimes?' <b style="color:#ffb4ab">'+r.supprimes+' supprimé(s)</b> signalé(s) au bureau.':'');
  clearTimeout(d._t);d._t=setTimeout(()=>d.remove(),6000)}
async function afterFlush(e){if(await kvGet('reconnexion')){await kvDel('reconnexion');await kvDel('jeton');JETON=null;return render()}
  if(e&&e.envoyees&&!e.pending&&!(await nbAttente()))localStorage.setItem('derniere_synchro',new Date().toISOString());
  if(e&&e.erreur&&!SYNC&&(await nbAttente()))SYNC_MSG=`<span style="color:var(--err)">⚠ Pas encore reçu par le bureau : ${esc(e.erreur)}</span>`;
  syncTxt();
  if(e&&e.rapport&&e.envoyees)rapToast(e.rapport);
  if(TAB==='list'&&!SCAN)render();if(TAB==='pan'&&!SCAN)viewPan();
  // des scans faits pendant l'envoi : nouvel envoi
  if(e&&e.envoyees&&navigator.onLine&&(await scansAll()).some(x=>x.etat==='attente'||x.etat==='suppr'))sendSoon()}
// ---------- synchronisation avec le bureau : bouton + automatique toutes les heures
const SYNC_AUTO=3600000;
let SYNC=false,SYNC_MSG='';
async function flushWait(){
  if(!('serviceWorker' in navigator))return {envoyees:0,pending:1,sansSw:true};
  const reg=await Promise.race([navigator.serviceWorker.ready,new Promise(ok=>setTimeout(ok,5000))]);
  if(!reg)return {envoyees:0,pending:1,sansSw:true};
  return new Promise(ok=>{let fini=false;
  const h=e=>{if(e.data&&e.data.envoyees!==undefined){fini=true;navigator.serviceWorker.removeEventListener('message',h);ok({envoyees:e.data.envoyees,pending:e.data.pending,erreur:e.data.erreur||''})}};
  navigator.serviceWorker.addEventListener('message',h);flush();
  setTimeout(()=>{if(!fini){navigator.serviceWorker.removeEventListener('message',h);ok({envoyees:0,pending:1,lent:true})}},30000)})}
async function nbAttente(){const q=await tx('file','readonly',s=>s.getAll())||[];const sc=await tx('scans','readonly',s=>s.getAll())||[];
  return q.filter(enAttente).length+sc.filter(x=>x.etat==='attente'||x.etat==='suppr').length}
async function syncTxt(){const el=$('syncTxt');if(!el)return;
  const d=localStorage.getItem('derniere_synchro'),att=await nbAttente();
  const quand=d?new Date(d).toLocaleString('fr-FR',{weekday:new Date(d).toDateString()===new Date().toDateString()?undefined:'short',hour:'2-digit',minute:'2-digit'}):'jamais';
  el.innerHTML=SYNC?'⏳ Synchronisation… '+PROG:(SYNC_MSG?SYNC_MSG+'<br>':'')+`Dernière synchro : ${quand}${att?` · <b style="color:var(--warn)">${att} en attente</b>`:''}`}
async function synchroniser(manuel){
  if(SYNC||!JETON)return;SYNC=true;SYNC_MSG='';syncTxt();
  const b=$('syncBtn');if(b)b.disabled=true;
  let res={envoyees:0,pending:0},joignable=false;
  let d={n:0};
  try{d=await envoyerScans();
    if(d.n&&(d.rap||d.sup))rapToast(d.rap?{...d.rap,supprimes:d.sup}:{supprimes:d.sup});
    const f=await envoyerFile();  // demandes avec photos : envoyées par la page, sans dépendre du service worker
    res={envoyees:d.n+f.n,pending:f.err?1:0,erreur:d.err||f.err||''};
    const r=await fetch('/api/m/version',{cache:'no-store',headers:{'X-Jeton':JETON,'X-Version':String(APP_VERSION)},signal:AbortSignal.timeout?AbortSignal.timeout(15000):undefined});joignable=r.ok;
    if(joignable){await loadRef();checkMaj()}}catch(e){joignable=false}
  const att=await nbAttente();
  if(joignable&&!att)localStorage.setItem('derniere_synchro',new Date().toISOString());
  SYNC=false;
  if(res.sansSw)SYNC_MSG='<span style="color:var(--err)">⚠ Envoi impossible dans ce navigateur : ouvrez l\'app par son adresse https.</span>';
  else if(!joignable)SYNC_MSG=`<span style="color:var(--err)">⚠ Bureau injoignable${navigator.onLine?' (PC éteint ou coupé)':' (pas de réseau)'} : rien n'est perdu, réessayez plus tard.</span>`;
  else if(att)SYNC_MSG=`<span style="color:var(--err)">⚠ ${att} élément(s) pas encore reçu(s) par le bureau${res.erreur?' : '+esc(res.erreur):res.lent?' : les déclarations avec photos partent lentement, l\'envoi continue en arrière-plan':''}.</span>`;
  else if(manuel||res.envoyees)SYNC_MSG=`<span style="color:var(--ok)">✔ ${res.envoyees?res.envoyees+' élément(s) envoyé(s) au bureau':'Tout est à jour'}</span>`;
  if(manuel&&navigator.vibrate)navigator.vibrate(joignable?40:[100,60,100]);
  if(!SCAN&&(TAB==='list'||TAB==='pan'))await render();else await syncTxt();
  if(b)b.disabled=false;
  if(SYNC_MSG&&joignable&&!att)setTimeout(()=>{SYNC_MSG='';syncTxt()},8000);
}
setInterval(()=>{if(navigator.onLine)synchroniser(false)},SYNC_AUTO);
// ---------- API
// PC du bureau éteint ou sans Internet : le tunnel répond par une page d'erreur (pas du JSON) ou ne répond pas
const MSG_INJOIGNABLE="Bureau injoignable : le PC du bureau est éteint ou n'a pas Internet. Réessayez plus tard. Vos envois en attente sont conservés dans le téléphone.";
const MSG_SANS_RESEAU="Pas de réseau sur ce téléphone. Réessayez quand vous avez du réseau (4G ou wifi).";
class Injoignable extends Error{}
async function appel(u,o={}){
  if(!navigator.onLine)throw new Injoignable(MSG_SANS_RESEAU);
  let r;try{r=await fetch(u,{...o,signal:AbortSignal.timeout?AbortSignal.timeout(20000):undefined})}
  catch(e){throw new Injoignable(navigator.onLine?MSG_INJOIGNABLE:MSG_SANS_RESEAU)}
  let j=null;try{j=await r.json()}catch(e){}
  if(!j||r.status>=500)throw new Injoignable(MSG_INJOIGNABLE);
  return {r,j};
}
async function api(u,o={}){o.headers={...(o.headers||{}),'X-Jeton':JETON,'X-Version':String(APP_VERSION)};const {r,j}=await appel(u,o);
  if(r.status===401){await kvDel('jeton');JETON=null;render();throw new Error('Reconnectez-vous')}
  if(!r.ok)throw new Error(j.error||r.status);return j}
async function loadRef(){try{REF=await api('/api/m/ref');await kvSet('ref',REF)}catch(e){REF=REF||await kvGet('ref')}}
// ---------- écrans
async function render(){
  netState();
  if(!JETON){$('app').innerHTML=`<div class="card"><h3 style="margin-top:0">Connexion</h3>
    <label>Nom d'utilisateur</label><input id="lNom" autocomplete="username"><label>Mot de passe</label><input id="lMdp" type="password" autocomplete="current-password">
    <button class="btn" onclick="login()">Se connecter</button><div id="lMsg"></div>
    <p class="small">Mêmes identifiants que le générateur RFI du bureau. Une seule connexion suffit : le téléphone reste connecté.</p></div>`;return}
  const q=await tx('file','readonly',s=>s.getAll());const wait=q.filter(enAttente).length;
  if(TAB!=='edit'&&EDIT){EDIT=null;PHOTOS=PH_NEW||[];PH_NEW=null}  // quitté la modification par un onglet
  if(!canDecl()&&TAB!=='pan')TAB='pan';
  if(!canScan()&&TAB==='pan')TAB='new';
  const tabs=[];
  if(canDecl())tabs.push(['new','Nouvelle demande'],['list',(peutVoirTout()?'Demandes':'Mes demandes')+(wait?` (${wait} ⏳)`:'')]);
  if(canScan())tabs.push(['pan','Panneaux']);
  $('app').innerHTML=`<div class="sync"><button id="syncBtn" onclick="synchroniser(true)" ${SYNC?'disabled':''}>🔄 Synchroniser</button><span id="syncTxt"></span></div>${tabs.length>1?`<div class="tabs">${tabs.map(([k,l])=>`<button class="${TAB===k?'on':''}" onclick="TAB='${k}';render()">${l}</button>`).join('')}</div>`:''}<div id="view"></div>`;
  await syncTxt();
  TAB==='pan'?viewPan():TAB==='new'?viewNew():TAB==='edit'&&EDIT?viewEdit():viewList(q);
}
function viewNew(){
  const O=(REF&&REF.ouvrages)||[];
  const last=localStorage.getItem('m_ouv')||'',lastOk=O.some(o=>o.code===last);
  $('view').innerHTML=`<div class="card">
   <div class="small">Les champs marqués <span class="req">*</span> sont obligatoires.</div>
   <label for="fOuv">Ouvrage <span class="req">*</span></label><select id="fOuv" onchange="fillTypes()">${O.length?(lastOk?'':'<option value="" selected>— choisir l\'ouvrage —</option>')+O.map(o=>`<option value="${o.code}" ${o.code===last?'selected':''}>${o.code} — ${esc(o.nom)}</option>`).join(''):'<option value="">(liste non chargée : connectez-vous une fois avec du réseau)</option>'}</select>
   <label for="fType">Type de travail <span class="req">*</span></label><select id="fType" onchange="suggest()"></select>
   <label for="fLoc">Localisation (sous-champ, lignes, axe, zone…)</label><input id="fLoc" placeholder="ex. sous champ 14 A lignes 01 à 05" oninput="suggest()">
   <label for="fObj">Objet de la demande d'inspection <span class="req">*</span></label><textarea id="fObj" oninput="this.dataset.edit=1"></textarea>
   <label>Date de la déclaration</label><div class="datev" id="fDateTxt"></div><input id="fDate" type="hidden">
   <label for="fRem">Remarque (facultatif)</label><textarea id="fRem" style="min-height:60px"></textarea>
   <label>Photos</label>${phPick()}
   <div class="ph" id="phs"></div>
   <div class="small" id="gpsTxt" style="margin-top:8px"></div>
   <button class="btn" id="go" onclick="submitDecl()">Envoyer la demande</button><div id="fMsg"></div></div>`;
  {const n=new Date();$('fDate').value=new Date(n.getTime()-n.getTimezoneOffset()*60000).toISOString().slice(0,10);$('fDateTxt').textContent='Date : '+frDate($('fDate').value)+' (aujourd\'hui)'}
  fillTypes();showPhotos();getGps();champsVivants();
}
const frDate=v=>v?v.split('-').reverse().join('/'):'';
// photos : un appui = une photo (appareil photo) ; « Galerie » pour en choisir plusieurs déjà prises
function phPick(){return `<div class="phb" id="fPhW"><label class="btn">📷 Prendre une photo<input type="file" accept="image/*" capture="environment" hidden onchange="addPhotos(this)"></label>
   <label class="btn sec">🖼 Galerie<input type="file" accept="image/*" multiple hidden onchange="addPhotos(this)"></label></div>`}
// erreurs affichées sous le champ concerné
function clrErr(el){(el?[el]:document.querySelectorAll('.bad')).forEach(e=>{e.classList.remove('bad');const n=e.nextElementSibling;if(n&&n.classList.contains('ferr'))n.remove()})}
function fErr(id,msg){clrErr();const e=$(id);if(!e)return;e.classList.add('bad');e.insertAdjacentHTML('afterend',`<div class="ferr" role="alert">⚠ ${esc(msg)}</div>`);
  e.scrollIntoView({behavior:'smooth',block:'center'});if(e.focus&&e.tagName!=='DIV')setTimeout(()=>e.focus({preventScroll:true}),300)}
function champsVivants(){['fOuv','fType','fObj'].forEach(id=>{const e=$(id);if(e){e.addEventListener('change',()=>clrErr(e));e.addEventListener('input',()=>clrErr(e))}})}
const PH_TOT=20,nbPh=()=>PHOTOS.length+(EDIT&&TAB==='edit'?EDIT.srvPh.length-EDIT.suppr.size:0);
function fillTypes(){const o=((REF&&REF.ouvrages)||[]).find(x=>x.code===$('fOuv').value);
  $('fType').innerHTML='<option value="">— choisir le type —</option>'+(o?o.types:[]).map(t=>`<option value="${esc(t.key)}">${esc(t.nom)}</option>`).join('')+'<option value="autre">Autre</option>';suggest()}
function suggest(){const f=$('fObj');if(f.dataset.edit)return;const t=$('fType').selectedOptions[0];
  const lab=t&&t.value&&t.value!=='autre'?t.textContent.replace(/\s*–\s*/,' ').toLowerCase():'';const loc=$('fLoc').value.trim();
  f.value=lab?('Réception '+lab+(loc?' '+loc:'')).replace(/réception réception/,'réception'):(loc?loc:'')}
function getGps(){if(!navigator.geolocation)return;navigator.geolocation.getCurrentPosition(p=>{GPS={lat:+p.coords.latitude.toFixed(6),lon:+p.coords.longitude.toFixed(6),precision:Math.round(p.coords.accuracy)};
  if($('gpsTxt'))$('gpsTxt').textContent=`📍 Position enregistrée (±${GPS.precision} m)`},()=>{},{enableHighAccuracy:true,timeout:15000,maximumAge:60000})}
async function addPhotos(inp){let trop=false;for(const f of inp.files){if(nbPh()>=PH_TOT){trop=true;break}try{PHOTOS.push(await shrink(f))}catch(e){}}inp.value='';showPhotos();
  if(trop)fErr('fPhW',PH_TOT+' photos au maximum : les autres n\'ont pas été ajoutées.');else clrErr($('fPhW'))}
function shrink(file){return new Promise((ok,ko)=>{const img=new Image();img.onload=()=>{const m=1600,k=Math.min(1,m/Math.max(img.width,img.height));
  const c=document.createElement('canvas');c.width=Math.round(img.width*k);c.height=Math.round(img.height*k);c.getContext('2d').drawImage(img,0,0,c.width,c.height);
  c.toBlob(b=>{URL.revokeObjectURL(img.src);b?ok(b):ko()},'image/jpeg',0.8)};img.onerror=ko;img.src=URL.createObjectURL(file)})}
function showPhotos(){if(!$('phs'))return;$('phs').innerHTML=PHOTOS.map((b,i)=>`<div><img src="${URL.createObjectURL(b)}"><button onclick="PHOTOS.splice(${i},1);showPhotos()" aria-label="Retirer la photo ${i+1}">✕ Retirer</button></div>`).join('')}
async function submitDecl(){
  const o=((REF&&REF.ouvrages)||[]).find(x=>x.code===$('fOuv').value),t=$('fType').selectedOptions[0];
  if(!o)return fErr('fOuv','Choisissez l\'ouvrage.');
  if(!$('fType').value)return fErr('fType','Choisissez le type de travail.');
  if(!$('fObj').value.trim())return fErr('fObj','Écrivez l\'objet de la demande.');
  if(PHOTOS.length>PH_TOT)return fErr('fPhW',PH_TOT+' photos au maximum.');
  if(window._envoi)return;window._envoi=true;const go=$('go');if(go){go.disabled=true;go.textContent='Envoi en cours…'}
  try{
  const data={id:uuid(),ouvrage:o.code,ouvrage_nom:o.nom,type:t?t.value:'',type_nom:t?t.textContent:'',objet:$('fObj').value.trim(),
    localisation:$('fLoc').value.trim(),date_souhaitee:$('fDate').value,remarque:$('fRem').value.trim(),gps:GPS,fait_le:new Date().toISOString(),nb_photos:PHOTOS.length};
  // 1) d'abord gardée dans le téléphone : rien n'est perdu, même si l'envoi échoue
  await tx('file','readwrite',s=>s.put({id:data.id,data,photos:PHOTOS.slice(),etat:'attente'}));
  localStorage.setItem('m_ouv',o.code);PHOTOS=[];
  // 2) puis envoi (tout de suite s'il y a du réseau, sinon dès qu'il revient)
  await flush();
  const it=await tx('file','readonly',s=>s.get(data.id));
  BAN=it&&it.etat==='envoyee'?{c:'ok',t:'✔ Demande envoyée au bureau.'}:{c:'wait',t:'⏳ Demande enregistrée dans le téléphone : elle partira toute seule dès qu\'il y aura du réseau.'};
  TAB='list';render();window.scrollTo(0,0);
  }finally{window._envoi=false;if(go&&document.body.contains(go)){go.disabled=false;go.textContent='Envoyer la demande'}}
}
let TOUS=false,BAN=null;
const peutVoirTout=()=>!!(REF&&(REF.droits||[]).includes('voir_declarations'));
async function viewList(q0){
  const q=q0.filter(x=>x.kind!=='modif'&&x.kind!=='carton'),QM={};
  q0.filter(x=>x.kind==='modif').forEach(x=>{(QM[x.did]=QM[x.did]||[]).push(x)});
  // demandes encore dans le téléphone + demandes déjà au bureau (dernière liste gardée pour l'affichage sans réseau)
  const key='srv'+(TOUS?'_tous':'');
  let srv=await kvGet(key)||[];
  try{if(navigator.onLine){srv=await api('/api/m/mes-declarations'+(TOUS?'?tous=1':''));await kvSet(key,srv);
    if(!TOUS&&srv.length<300){const ids=new Set(srv.map(d=>d.id)),parti=q.filter(it=>it.etat==='envoyee'&&!ids.has(it.data.id));  // supprimée par le bureau
      if(parti.length){await tx('file','readwrite',st=>parti.forEach(it=>st.delete(it.id)));q.splice(0,q.length,...q.filter(it=>!parti.includes(it)))}}}}catch(e){}
  const S=Object.fromEntries(srv.map(d=>[d.id,d]));
  const local=new Set(q.map(it=>it.data.id));
  const rows=[...q.map(it=>({it,d:S[it.data.id]?{...it.data,...S[it.data.id]}:it.data,s:S[it.data.id]})),
              ...srv.filter(d=>!local.has(d.id)).map(d=>({it:{etat:'envoyee'},d,s:d}))]
    .sort((a,b)=>String(b.d.fait_le||'').localeCompare(String(a.d.fait_le||'')));
  const fd=s=>s?new Date(s).toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'short'}):'';
  const tag=(it,s)=>it.etat!=='envoyee'?`<span class="tag t-wait">⏳ En attente d'envoi</span>${it.erreur?` <span class="small">${esc(it.erreur)}</span>`:''}`
    :s&&s.statut==='rfi'?`<span class="tag t-rfi">📄 RFI créé</span> <span class="small">${esc((s.rfi||'').split(/[\/]/).pop())}</span>`
    :s&&s.statut==='refusee'?`<span class="tag t-ko">Refusée</span> <span class="small">${esc(s.motif||'')}</span>`
    :`<span class="tag t-ok">✔ Reçue par le bureau</span> <span class="small">${fd((s||{}).recu||it.recu)}</span>`;
  const waiting=q0.filter(enAttente).length;
  LISTE=Object.fromEntries(rows.map(r=>[r.d.id,r]));
  const modTag=id=>(QM[id]||[]).map(m=>m.etat==='echec'
      ?`<div class="msg err" style="margin-top:6px">⚠ Votre modification n'a pas été prise en compte : ${esc(m.erreur||'')}<button class="btn sec" style="margin-top:8px;padding:9px" onclick="oublierModif('${m.id}')">J'ai compris</button></div>`
      :`<div class="small" style="color:var(--warn);margin-top:4px">✎ Modification en attente d'envoi${m.erreur?' · '+esc(m.erreur):''}</div>`).join('');
  const peutModifier=({it,d,s})=>it.etat!=='envoyee'||(s&&(s.statut==='recue'||s.statut==='refusee')&&(!TOUS||d.auteur_nom===NOM));
  const corr=s=>!s||!s.modifie_le?'':s.modifie_source==='terrain'
      ?`<div class="small" style="color:#5b3aa0">✎ Modifiée par ${TOUS&&s.modifie_par!==NOM?esc(s.modifie_par):'vous'} le ${fd(s.modifie_le)}</div>`
      :`<div class="small" style="color:#5b3aa0">✎ Corrigée par le bureau le ${fd(s.modifie_le)}</div>`;
  const n=k=>rows.filter(r=>r.it.etat==='envoyee'&&(r.s||{}).statut===k).length;
  const ban=BAN;BAN=null;
  $('view').innerHTML=`${ban?`<div class="ban ${ban.c}" role="status">${ban.t}</div>`:''}${peutVoirTout()?`<div class="tabs"><button class="${TOUS?'':'on'}" onclick="TOUS=false;render()">Les miennes</button><button class="${TOUS?'on':''}" onclick="TOUS=true;render()">Toutes les demandes</button></div>`:''}
   ${waiting?`<div class="msg warn">${waiting} envoi(s) pas encore arrivé(s) au bureau. Elles partiront toutes seules au retour de la connexion (nouvel essai chaque heure) ou avec « Synchroniser ». Ne désinstallez pas l'app et n'effacez pas les données du navigateur.</div>
`:''}
   <div class="small" style="margin:0 0 8px">${waiting?waiting+' en attente · ':''}${n('recue')} reçue(s) · ${n('rfi')} RFI créé(s) · ${n('refusee')} refusée(s)${navigator.onLine?'':' · hors ligne : dernier état connu'}</div>
   <div class="card">${rows.map(({it,d,s})=>`<div class="it"><b>${esc(d.ouvrage)} — ${esc(d.objet)}</b>
    <div class="small">${TOUS&&d.auteur_nom?'Par '+esc(d.auteur_nom)+' · ':''}Faite le ${fd(d.fait_le)}${(d.nb_photos||(d.photos||[]).length)?` · ${d.nb_photos||d.photos.length} photo(s)`:''}</div>${corr(s)}<div style="margin-top:4px">${tag(it,s)}</div>${modTag(d.id)}${peutModifier({it,d,s})?`<button class="btn sec" style="margin-top:8px;padding:9px" onclick="modifierDecl('${esc(d.id)}')">✎ Modifier</button>`:''}</div>`).join('')||'<span class="small">Aucune demande pour l\'instant.</span>'}</div>
   <button class="btn sec" onclick="logout()">Se déconnecter</button>`;
}
// ---------- modification d'une demande par l'ingénieur
// - pas encore envoyée : on corrige directement la demande gardée dans le téléphone
// - déjà au bureau (à valider ou refusée) : la modification est gardée dans le téléphone puis envoyée
//   (même sans réseau) ; une demande refusée modifiée repart « à valider » ; plus possible une fois le RFI créé
let LISTE={},EDIT=null,PH_NEW=null;
async function modifierDecl(id){
  const r=LISTE[id];if(!r)return;
  const q=await tx('file','readonly',s=>s.getAll())||[];
  const loc=q.find(x=>x.id===id&&x.kind!=='modif'&&x.kind!=='carton');
  const mod=q.filter(x=>x.kind==='modif'&&x.did===id&&x.etat!=='echec').pop();
  if(PH_NEW===null)PH_NEW=PHOTOS;  // garde les photos d'une nouvelle demande en cours de saisie
  if(loc&&loc.etat!=='envoyee'){EDIT={mode:'local',id,d:{...loc.data},srvPh:[],suppr:new Set()};PHOTOS=(loc.photos||[]).slice()}
  else{const d={...r.d,...(mod?mod.data:{})};
    EDIT={mode:'srv',id,d,statut:(r.s||{}).statut,motif:(r.s||{}).motif,srvPh:((r.s||{}).photos||[]).slice(),
          suppr:new Set(mod?mod.data.photos_suppr||[]:[]),old:mod?mod.id:null};
    PHOTOS=mod?(mod.photos||[]).slice():[]}
  TAB='edit';render();
}
function finEdit(){EDIT=null;PHOTOS=PH_NEW||[];PH_NEW=null;TAB='list';render()}
async function oublierModif(mid){await tx('file','readwrite',s=>s.delete(mid));render()}
function viewEdit(){
  const E=EDIT,d=E.d,O=(REF&&REF.ouvrages)||[];
  const opts=O.some(o=>o.code===d.ouvrage)?O:[{code:d.ouvrage,nom:d.ouvrage_nom||'',types:[]},...O];
  $('view').innerHTML=`<div class="card"><h3 style="margin:0 0 4px">✎ Modifier ma demande</h3>
   ${E.mode==='local'?'<div class="small">Pas encore envoyée : elle partira avec vos corrections.</div>'
     :E.statut==='refusee'?`<div class="msg warn">Cette demande a été refusée${E.motif?' : '+esc(E.motif):''}.<br>Après votre modification, elle repartira au bureau pour validation.</div>`
     :'<div class="small">Déjà reçue par le bureau : votre modification lui sera envoyée (même sans réseau, dès qu\'il revient).</div>'}
   <label for="fOuv">Ouvrage <span class="req">*</span></label><select id="fOuv" onchange="fillTypes()">${opts.map(o=>`<option value="${esc(o.code)}" ${o.code===d.ouvrage?'selected':''}>${esc(o.code)} — ${esc(o.nom)}</option>`).join('')}</select>
   <label for="fType">Type de travail <span class="req">*</span></label><select id="fType"></select>
   <label for="fLoc">Localisation (sous-champ, lignes, axe, zone…)</label><input id="fLoc">
   <label for="fObj">Objet de la demande d'inspection <span class="req">*</span></label><textarea id="fObj" data-edit="1"></textarea>
   <label>Date de la déclaration</label><div class="datev" id="fDateTxt"></div><input id="fDate" type="hidden">
   <label for="fRem">Remarque (facultatif)</label><textarea id="fRem" style="min-height:60px"></textarea>
   <label>Photos</label>${E.srvPh.length?`<div class="small">Photos déjà au bureau (touchez « Retirer » pour l'enlever) :</div><div class="ph" id="srvPh"></div>`:''}
   <div style="margin-top:8px">${phPick()}</div>
   <div class="ph" id="phs"></div>
   <button class="btn" id="go" onclick="saveEdit()">Enregistrer la modification</button>
   <button class="btn sec" onclick="finEdit()">Annuler</button><div id="fMsg"></div></div>`;
  fillTypes();
  const ft=$('fType');
  if(d.type&&![...ft.options].some(o=>o.value===d.type))ft.insertAdjacentHTML('afterbegin',`<option value="${esc(d.type)}">${esc(d.type_nom||d.type)}</option>`);
  ft.value=d.type||'autre';
  $('fLoc').value=d.localisation||'';$('fObj').value=d.objet||'';$('fDate').value=d.date_souhaitee||'';$('fRem').value=d.remarque||'';
  $('fDateTxt').textContent='Date : '+(frDate(d.date_souhaitee)||'—')+' (ne peut pas être changée)';
  showPhotos();showSrvPh();champsVivants();
}
const SRV_IMG={};
async function showSrvPh(){
  const b=$('srvPh');if(!b||!EDIT)return;const E=EDIT;
  b.innerHTML=E.srvPh.map(n=>`<div style="${E.suppr.has(n)?'opacity:.35':''}"><img data-n="${esc(n)}" alt="${esc(n)}" style="background:#e8edf5">
    <button onclick="togglePh('${esc(n)}')" aria-label="${E.suppr.has(n)?'Garder':'Retirer'} la photo">${E.suppr.has(n)?'↺ Garder':'✕ Retirer'}</button></div>`).join('');
  for(const img of b.querySelectorAll('img')){const n=img.dataset.n,k=E.id+'/'+n;
    if(!SRV_IMG[k]&&navigator.onLine)try{const r=await fetch('/api/m/photo/'+encodeURIComponent(E.id)+'/'+n,{headers:{'X-Jeton':JETON}});if(r.ok)SRV_IMG[k]=URL.createObjectURL(await r.blob())}catch(e){}
    if(SRV_IMG[k])img.src=SRV_IMG[k]}
}
function togglePh(n){if(!EDIT)return;EDIT.suppr.has(n)?EDIT.suppr.delete(n):EDIT.suppr.add(n);showSrvPh()}
async function saveEdit(){
  const E=EDIT;if(!E)return;
  const O=(REF&&REF.ouvrages)||[],code=$('fOuv').value,o=O.find(x=>x.code===code),t=$('fType').selectedOptions[0];
  if(!code)return fErr('fOuv','Choisissez l\'ouvrage.');
  if(!$('fType').value)return fErr('fType','Choisissez le type de travail.');
  if(!$('fObj').value.trim())return fErr('fObj','Écrivez l\'objet de la demande.');
  if(E.srvPh.length-E.suppr.size+PHOTOS.length>PH_TOT)return fErr('fPhW',PH_TOT+' photos au maximum : retirez-en quelques-unes.');
  const champs={ouvrage:code,ouvrage_nom:o?o.nom:E.d.ouvrage_nom,type:t?t.value:'',type_nom:t?t.textContent:'',objet:$('fObj').value.trim(),
    localisation:$('fLoc').value.trim(),date_souhaitee:E.d.date_souhaitee||'',remarque:$('fRem').value.trim()};
  $('go').disabled=true;
  if(E.mode==='local'){
    const it=await tx('file','readonly',s=>s.get(E.id));
    if(it&&it.etat!=='envoyee'){Object.assign(it.data,champs,{nb_photos:PHOTOS.length});it.photos=PHOTOS.slice();delete it.erreur;
      await tx('file','readwrite',s=>s.put(it));await flush();BAN={c:'ok',t:'✔ Modification enregistrée.'};finEdit();return}
    // partie au bureau pendant la saisie : on envoie les corrections comme modification
    alert('La demande vient d\'arriver au bureau : vos corrections lui sont envoyées comme modification.');
    PHOTOS=PHOTOS.slice((it&&it.nb_photos)||0);
  }
  const mid=uuid();
  if(E.old)await tx('file','readwrite',s=>s.delete(E.old));
  await tx('file','readwrite',s=>s.put({id:'mod-'+mid,kind:'modif',did:E.id,etat:'attente',fait_le:new Date().toISOString(),
    data:{...champs,mid,photos_suppr:[...E.suppr]},photos:PHOTOS.slice()}));
  await flush();const m=await tx('file','readonly',s=>s.get('mod-'+mid));
  BAN=m&&m.etat==='echec'?null:m?{c:'wait',t:'⏳ Modification enregistrée : elle partira au bureau dès qu\'il y aura du réseau.'}:{c:'ok',t:'✔ Modification envoyée au bureau.'};finEdit();
}
// ---------- contrôle des panneaux installés : scan des numéros de série
const canScan=()=>!REF||(REF.droits||[]).includes('scan_panneaux');
const canDecl=()=>!REF||(REF.droits||[]).includes('app_chantier');
let PSC=localStorage.getItem('p_sc')!==null?+localStorage.getItem('p_sc'):1,PQ=localStorage.getItem('p_q')||'A',SCAN=null,LAST={t:'',at:0};
// lieux hors champ PV : sous-champ 0 + code
const HC={QUARANTAINE:'Zone de quarantaine',STOCKAGE:'Zone de stockage'};
const zl=(sc,q)=>+sc===0?(HC[q]||q):sc+' '+q;
function setLieu(){const v=$('pLieu').value;if(v==='champ'){PSC=PSC||1;if(!PSC||HC[PQ]){PSC=+localStorage.getItem('p_sc_champ')||1;PQ=localStorage.getItem('p_q_champ')||'A'}}else{if(PSC){localStorage.setItem('p_sc_champ',PSC);localStorage.setItem('p_q_champ',PQ)}PSC=0;PQ=v}
  localStorage.setItem('p_sc',PSC);localStorage.setItem('p_q',PQ);viewPan()}
let PL=localStorage.getItem('p_liste')||'';  // nom de la liste en cours (donné par l'ingénieur)
function setListe(){PL=$('pList').value.replace(/\s+/g,' ').trim().slice(0,80);localStorage.setItem('p_liste',PL);const b=$('pListOk');if(b)b.textContent=PL?'✔ Les prochains scans iront dans « '+PL+' »':'Sans nom : les scans sont regroupés par envoi.'}
const scansAll=async()=>(await tx('scans','readonly',s=>s.getAll()))||[];
let _ss=null;function sendSoon(){clearTimeout(_ss);_ss=setTimeout(flush,3000)}
function setZone(){PSC=+$('pSc').value;PQ=$('pQ').value;localStorage.setItem('p_sc',PSC);localStorage.setItem('p_q',PQ);viewPan()}
async function viewPan(){
  const C=(REF&&REF.champ)||{sous_champs:36,quarts:['A','B','C','D']};
  if(PSC&&!C.quarts.includes(PQ))PQ=C.quarts[0];
  if(!PSC&&!HC[PQ]){PSC=1;PQ=C.quarts[0]}
  const all=await scansAll();
  const zone=all.filter(x=>x.sc===PSC&&x.quart===PQ&&x.etat!=='suppr').sort((a,b)=>b.scanne_le.localeCompare(a.scanne_le));
  const att=all.filter(x=>x.etat==='attente'||x.etat==='suppr').length;
  const fdt=s=>new Date(s).toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'medium'});
  const st=x=>x.etat==='attente'?'⏳ en attente d\'envoi':x.etat==='refuse'?`<span style="color:var(--err)">refusé : ${esc(x.refus)}</span>`:'✔ reçu au bureau'+(x.recu?' à '+new Date(x.recu).toLocaleTimeString('fr-FR',{hour:'2-digit',minute:'2-digit'}):'');
  // mes scans sur ce téléphone
  const mine=all.filter(x=>x.etat!=='suppr'),auj=new Date().toDateString();
  const nAuj=mine.filter(x=>new Date(x.scanne_le).toDateString()===auj).length;
  const nRecu=mine.filter(x=>x.etat==='envoye').length,nAtt=mine.filter(x=>x.etat==='attente').length;
  const rap=await kvGet('pan_rapport');
  const fh=s=>{const d=new Date(s);return (d.toDateString()===auj?"aujourd'hui":'le '+d.toLocaleDateString('fr-FR'))+' à '+d.toLocaleTimeString('fr-FR',{hour:'2-digit',minute:'2-digit'})};
  const rapTxt=r=>r?`📨 Dernier rapport reçu par le bureau ${fh(r.recu)} : <b>${r.n}</b> panneau(x)${r.vu_bureau?' · ✔ téléchargé par le bureau':''}`:'Aucun rapport encore reçu par le bureau.';
  $('view').innerHTML=`<div class="card">
   <label style="margin-top:0">Lieu</label><select id="pLieu" onchange="setLieu()"><option value="champ" ${PSC?'selected':''}>Champ PV (sous-champ / sous-sous-champ)</option>
    ${Object.entries(HC).map(([k,l])=>`<option value="${k}" ${!PSC&&PQ===k?'selected':''}>${l}</option>`).join('')}</select>
   ${PSC?`<div style="display:flex;gap:10px"><div style="flex:1"><label>Sous-champ</label><select id="pSc" onchange="setZone()">${Array.from({length:C.sous_champs},(_,i)=>`<option ${i+1===PSC?'selected':''}>${i+1}</option>`).join('')}</select></div>
   <div style="flex:1"><label>Sous-sous-champ</label><select id="pQ" onchange="setZone()">${C.quarts.map(q=>`<option ${q===PQ?'selected':''}>${q}</option>`).join('')}</select></div></div>`:''}
   <label>Nom de la liste</label><input id="pList" maxlength="80" placeholder="ex. ${PSC?'SC '+PSC+' '+PQ+' – lignes 1 à 5':esc(zl(PSC,PQ))+' – livraison du jour'}" value="${esc(PL)}" onchange="setListe()" onblur="setListe()">
   <div class="small" id="pListOk">${PL?'✔ Les prochains scans iront dans « '+esc(PL)+' »':'Sans nom : les scans sont regroupés par envoi.'}</div>
   <button class="btn" onclick="setListe();startScan()">📷 Scanner les panneaux${PSC?' de '+PSC+' '+PQ:' – '+esc(zl(PSC,PQ))}</button>
   <div style="display:flex;gap:8px;margin-top:10px"><input id="pMan" placeholder="ou taper le n° de série" autocapitalize="characters" autocomplete="off" onkeydown="if(event.key==='Enter')addManual()">
   <button class="btn sec" style="width:auto;margin:0" onclick="addManual()">Ajouter</button></div><div id="pMsg"></div></div>
   <div class="card"><button class="btn sec" style="margin:0" onclick="viewCarton()">📦 Carton abîmé (non ouvert)</button>
    <div class="small" style="margin-top:6px">Carton livré abîmé que vous n'ouvrez pas : déclarez-le avec votre estimation du nombre de panneaux abîmés.</div>
    <div id="ctMine"></div></div>
   <div class="card"><b>Mes scans</b>
    <div class="kp"><div><b>${nAuj}</b><span>aujourd'hui</span></div><div><b>${mine.length}</b><span>sur ce téléphone</span></div>
     <div><b style="color:${nAtt?'var(--warn)':'inherit'}">${nAtt}</b><span>en attente</span></div><div><b style="color:var(--ok)">${nRecu}</b><span>reçus au bureau</span></div></div>
    <div class="small" id="pMoi"></div><div class="small" id="pRap" style="margin-top:4px">${rapTxt(rap)}</div></div>
   ${att?`<div class="msg warn">${att} scan(s) pas encore arrivé(s) au bureau : ils partiront tout seuls au retour de la connexion (nouvel essai chaque heure) ou avec « Synchroniser ». N'effacez pas les données du navigateur.</div>`:''}
   <div class="card"><div style="display:flex;justify-content:space-between;align-items:baseline;gap:8px"><b>${zone.length} panneau(x) scanné(s) ${PSC?'en '+PSC+' '+PQ:'– '+esc(zl(PSC,PQ))}</b><span class="small" id="pSrv"></span></div>
   ${zone.map(x=>`<div class="it" style="display:flex;gap:10px;align-items:center"><div style="flex:1;min-width:0">
     <div class="mono" style="font-weight:600;word-break:break-all">${esc(x.serie)}</div>
     <div class="small">${x.liste?'📋 '+esc(x.liste)+' · ':''}${fdt(x.scanne_le)} · ${st(x)}${x.doublon?` · <span style="color:var(--err)">⚠ ${esc(x.doublon)}</span>`:''}</div></div>
     <button class="del" style="background:#e8f0fd;color:#1f4f9a" onclick="viewEditScan('${x.id}')" aria-label="Modifier">✏️</button><button class="del" onclick="delScan('${x.id}')" aria-label="Supprimer">🗑</button></div>`).join('')||'<span class="small">Aucun panneau scanné dans cette zone.</span>'}</div>`;
  if(navigator.onLine)api('/api/m/panneaux/zone?sc='+PSC+'&quart='+encodeURIComponent(PQ)).then(j=>{if(j.format)localStorage.setItem('p_format',JSON.stringify(j.format));if($('pSrv'))$('pSrv').textContent=`au bureau : ${j.total} (tous ingénieurs)`;
    if(j.moi&&$('pMoi'))$('pMoi').textContent=`Reçus au bureau à votre nom : ${j.moi.total} panneau(x), dont ${j.moi.aujourdhui} aujourd'hui (tous vos téléphones).`;
    if(j.dernier_rapport){kvSet('pan_rapport',j.dernier_rapport);if($('pRap'))$('pRap').innerHTML=rapTxt(j.dernier_rapport)}}).catch(()=>{});
  if(!GPS)getGps();
  mesCartons();
}
// ---------- carton de panneaux abîmé, non ouvert : estimation du nombre de panneaux abîmés
const PARTS=[['Un coin',0.1],['Un côté',0.25],['La moitié',0.5],['Presque tout',0.75],['Tout le carton',1]];
const DEGATS=['Carton écrasé','Carton déchiré / percé','Coin enfoncé (choc)','Carton mouillé','Cerclage cassé','Palette cassée','Bruit de verre cassé'];
let CT=null;
async function viewCarton(id){
  const it=id?((await tx('file','readonly',s=>s.getAll()))||[]).find(x=>x.id===id):null;if(id&&!it)return viewPan();
  const envoye=!!it&&it.etat==='envoyee';  // déjà au bureau : ses photos y restent, on peut en ajouter
  CT={par:it?(it.data.par_carton||0):(+localStorage.getItem('p_par')||36),part:'',est:'',deg:new Set(),ph:[],pk:[],edit:it,
      dejaPh:envoye?(it.nb_photos||0):(it&&it.nb_old)||0,dejaPk:envoye?(+it.data.packing||0):(it&&it.pk_old)||0};
  if(it&&!envoye){CT.ph=(it.photos||[]).slice();CT.pk=[].concat(it.packing||[])}
  window.scrollTo(0,0);
  $('view').innerHTML=`<div class="card"><h3 style="margin-top:0">📦 ${it?'✏ Modifier le carton abîmé':'Carton abîmé non ouvert'}</h3>
   ${it?zoneHtml(it.data.sc,it.data.quart):`<div class="small">Zone : <b>${esc(zl(PSC,PQ))}</b> (changez-la dans l'onglet panneaux si besoin)</div>`}
   <label>Code-barres de la packing list</label>
   <div style="display:flex;gap:8px"><input id="cNum" autocapitalize="characters" autocomplete="off" placeholder="scanner ou taper le code">
    <button type="button" class="btn" style="width:auto;margin:0;white-space:nowrap" onclick="startScan('carton')">📷 Scanner</button></div>
   <div class="small" id="cNumOk"></div>
   <label>Photos de la packing list <span id="nPk"></span></label>${CT.dejaPk?`<div class="small">📄 ${CT.dejaPk} photo(s) déjà au bureau (gardées). Ajoutez-en si besoin :</div>`:''}${phBtns('pk')}
   <div class="ph" id="cPk"></div>
   <label>Panneaux dans un carton plein</label><input id="cPar" type="number" inputmode="numeric" min="1" max="1000" value="${CT.par}" oninput="ctPar()">
   <label>Quelle partie du carton est touchée ?</label>
   <div class="chips">${PARTS.map(([l,k],i)=>`<button type="button" class="chip" data-i="${i}" onclick="ctPart(${i})">${l}<small>≈ ${Math.round(k*100)} %</small></button>`).join('')}</div>
   <label>Panneaux abîmés (votre estimation)</label>
   <div style="display:flex;gap:8px;align-items:center"><button type="button" class="btn sec pm" onclick="ctAdd(-1)">−</button>
    <input id="cEst" type="number" inputmode="numeric" min="0" max="1000" style="text-align:center;font-size:20px;font-weight:700" placeholder="?" oninput="ctAide()">
    <button type="button" class="btn sec pm" onclick="ctAdd(1)">+</button></div>
   <div class="small" id="cAide">Choisissez la partie touchée : l'estimation est calculée, vous pouvez la corriger avec − et +.</div>
   <label>Ce que vous voyez (plusieurs choix possibles)</label>
   <div class="chips">${DEGATS.map((d,i)=>`<button type="button" class="chip" data-d="${i}" onclick="ctDeg(${i})">${d}</button>`).join('')}</div>
   <label>Remarque (facultatif)</label><textarea id="cRem" style="min-height:60px" placeholder="ex. carton tombé du camion au déchargement"></textarea>
   <label>Photos des dommages remarqués <span id="nPh"></span></label>${CT.dejaPh?`<div class="small">📷 ${CT.dejaPh} photo(s) déjà au bureau (gardées). Ajoutez-en si besoin :</div>`:''}${phBtns('ph')}
   <div class="ph" id="cPhs"></div>
   <button class="btn" id="cGo" onclick="ctEnvoyer()">${it?'Enregistrer la modification':'Envoyer la déclaration'}</button>
   <button class="btn sec" onclick="CT=null;viewPan()">Annuler</button><div id="cMsg"></div></div>`;
  if(it){const d=it.data;ctCode(d.carton||'');$('cPar').value=d.par_carton||'';$('cRem').value=d.remarque||'';
    const pi=PARTS.findIndex(p=>p[0]===d.part);if(pi>=0){CT.part=pi;document.querySelectorAll('.chip[data-i]').forEach(b=>b.classList.toggle('on',+b.dataset.i===pi))}
    $('cEst').value=d.estimation;ctAide();
    String(d.degats||'').split(', ').forEach(x=>{const i=DEGATS.indexOf(x);if(i>=0)ctDeg(i)});
    ctShowPh('pk');ctShowPh('ph')}
  if(!GPS)getGps();
}
// photos : un appui = une photo ajoutée (appareil photo) ; « Galerie » pour en choisir plusieurs déjà prises
const PH_MAX={pk:5,ph:10};
function phBtns(k){return `<div style="display:flex;gap:8px">
   <label class="btn" style="margin:0;flex:2;text-align:center;color:#fff">📷 Prendre une photo<input type="file" accept="image/*" capture="environment" hidden onchange="ctAddPh('${k}',this)"></label>
   <label class="btn sec" style="margin:0;flex:1;text-align:center">🖼 Galerie<input type="file" accept="image/*" multiple hidden onchange="ctAddPh('${k}',this)"></label></div>`}
async function ctAddPh(k,inp){const L=CT[k];for(const f of inp.files){if(L.length>=PH_MAX[k])break;try{L.push(await shrink(f))}catch(e){}}inp.value='';ctShowPh(k)}
function ctShowPh(k){const el=$(k==='pk'?'cPk':'cPhs');if(!el)return;
  el.innerHTML=CT[k].map((b,i)=>`<div><img src="${URL.createObjectURL(b)}"><button onclick="CT.${k}.splice(${i},1);ctShowPh('${k}')" aria-label="Retirer la photo ${i+1}">✕ Retirer</button></div>`).join('');
  const n=$(k==='pk'?'nPk':'nPh');if(n)n.textContent=CT[k].length?'('+CT[k].length+'/'+PH_MAX[k]+')':''}
function ctCode(t){const v=String(t||'').replace(/[\r\n\t]+/g,' ').replace(/[^\x20-\x7e]/g,'').trim().slice(0,80);
  if($('cNum'))$('cNum').value=v;if($('cNumOk'))$('cNumOk').innerHTML=v?'✔ Code lu : <b>'+esc(v)+'</b>':''}
function ctPar(){CT.par=Math.max(0,parseInt($('cPar').value)||0);if(CT.par)localStorage.setItem('p_par',CT.par);if(CT.part!=='')ctPart(CT.part);else ctAide()}
function ctPart(i){CT.part=i;document.querySelectorAll('.chip[data-i]').forEach(b=>b.classList.toggle('on',+b.dataset.i===i));
  $('cEst').value=CT.par?Math.max(1,Math.round(CT.par*PARTS[i][1])):'';ctAide()}
function ctAdd(k){const v=Math.max(0,(parseInt($('cEst').value)||0)+k);$('cEst').value=CT.par?Math.min(v,CT.par):v;ctAide()}
function ctAide(){const v=parseInt($('cEst').value);const el=$('cAide');if(!el)return;
  if(isNaN(v)){el.textContent='Choisissez la partie touchée : l\'estimation est calculée, vous pouvez la corriger avec − et +.';return}
  el.innerHTML=CT.par?`<b>${v}</b> panneau(x) abîmé(s) sur ${CT.par} (${Math.round(v/CT.par*100)} %) · <b>${Math.max(0,CT.par-v)}</b> probablement bon(s)`+(v>CT.par?' <span style="color:var(--err)">: plus que le carton !</span>':''):`<b>${v}</b> panneau(x) abîmé(s)`}
function ctDeg(i){const d=DEGATS[i];CT.deg.has(d)?CT.deg.delete(d):CT.deg.add(d);document.querySelector(`.chip[data-d="${i}"]`).classList.toggle('on',CT.deg.has(d))}
async function ctEnvoyer(){
  const est=parseInt($('cEst').value);
  if(isNaN(est)){$('cMsg').innerHTML='<div class="msg err">Donnez votre estimation du nombre de panneaux abîmés.</div>';return}
  if(CT.par&&est>CT.par){$('cMsg').innerHTML='<div class="msg err">L\'estimation dépasse le nombre de panneaux du carton.</div>';return}
  if(!$('cNum').value.trim()&&!confirm('Pas de code de packing list. Envoyer quand même ?'))return;
  if(!CT.pk.length&&!CT.dejaPk&&!confirm('Pas de photo de la packing list. Envoyer quand même ?'))return;
  if(!CT.ph.length&&!CT.dejaPh&&!confirm('Pas de photo des dommages. Envoyer quand même ?'))return;
  const E=CT.edit,z=E?zoneLue():{sc:PSC,quart:PQ};
  const data={id:E?E.id:uuid(),sc:z.sc,quart:z.quart,carton:$('cNum').value.trim(),par_carton:CT.par,estimation:est,
    part:CT.part!==''?PARTS[CT.part][0]:'',degats:[...CT.deg].join(', '),remarque:$('cRem').value.trim(),gps:E?E.data.gps:GPS,
    fait_le:E?E.data.fait_le:new Date().toISOString(),packing:CT.dejaPk+CT.pk.length};
  // déjà au bureau : envoyé comme modification (nouvelle à chaque fois) ; pas encore parti : remplacé tel quel
  if(E&&(E.etat==='envoyee'||E.data.modif))data.modif=E.etat==='envoyee'?new Date().toISOString():E.data.modif;
  await tx('file','readwrite',s=>s.put({id:data.id,kind:'carton',data,photos:CT.ph.slice(),packing:CT.pk.slice(),etat:'attente',nb_old:CT.dejaPh,pk_old:CT.dejaPk}));
  CT=null;await viewPan();
  if($('pMsg'))$('pMsg').innerHTML=`<div class="msg ok">✔ Carton ${E?'modifié':'enregistré'} (${est} panneau(x) abîmé(s) estimé(s)). ${E?'La modification part':'Il part'} au bureau dès qu'il y a du réseau.</div>`;
  flush();syncTxt()}
async function mesCartons(){const el=$('ctMine');if(!el)return;
  const L=((await tx('file','readonly',s=>s.getAll()))||[]).filter(x=>x.kind==='carton').sort((a,b)=>b.data.fait_le.localeCompare(a.data.fait_le)).slice(0,10);
  el.innerHTML=L.length?'<div style="margin-top:8px">'+L.map(x=>`<div class="it" style="display:flex;gap:10px;align-items:center"><div style="flex:1;min-width:0"><b>${x.data.estimation}</b> panneau(x) abîmé(s) · ${esc(zl(x.data.sc,x.data.quart))}${x.data.carton?' · packing list '+esc(x.data.carton):''}${x.data.packing?' · 📄 '+x.data.packing:''}
    <div class="small">${new Date(x.data.fait_le).toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'short'})} · ${x.etat==='envoyee'?'✔ reçu au bureau':x.etat==='echec'?'<span style="color:var(--err)">refusé : '+esc(x.erreur||'')+'</span>':'⏳ en attente d\'envoi'}${x.data.modif?' · ✏ modifié':''}</div></div><button class="del" style="background:#e8f0fd;color:#1f4f9a" onclick="viewCarton('${x.id}')" aria-label="Modifier">✏️</button></div>`).join('')+'</div>':''}
// forme d'un n° de série : lettres -> A, chiffres -> 9 ; la référence vient du bureau (forme des panneaux déjà reçus),
// sinon de la forme la plus fréquente sur ce téléphone
const forme=s=>String(s).replace(/[A-Za-z]/g,'A').replace(/[0-9]/g,'9');
async function formatRef(){
  try{const f=JSON.parse(localStorage.getItem('p_format')||'null');if(f&&f.forme)return f}catch(e){}
  const c={};(await scansAll()).filter(x=>x.etat!=='suppr'&&/^[A-Za-z0-9]+$/.test(x.serie)).forEach(x=>{const f=forme(x.serie);c[f]=(c[f]||0)+1});
  const L=Object.entries(c).sort((a,b)=>b[1]-a[1]),tot=L.reduce((a,x)=>a+x[1],0);
  if(L.length&&L[0][1]>=5&&L[0][1]>=0.8*tot){const f=L[0][0];return {forme:f,n:f.length,lettres:(f.match(/A/g)||[]).length,chiffres:(f.match(/9/g)||[]).length}}
  return null}
async function codeIncoherent(serie){
  if(!serie)return 'Code manquant : rien n\'a été lu';
  if(!/^[A-Za-z0-9]+$/.test(serie))return 'Code illisible : « '+serie+' » (caractères anormaux). Rescannez le panneau.';
  const r=await formatRef();if(!r)return '';
  const f=forme(serie);
  if(f!==r.forme)return 'Code incohérent : « '+serie+' » a '+serie.length+' caractères ('+(f.match(/A/g)||[]).length+' lettres, '+(f.match(/9/g)||[]).length+' chiffres) au lieu de '+r.n+' ('+r.lettres+' lettres + '+r.chiffres+' chiffres). Rescannez le panneau.';
  return ''}
async function addScan(raw){
  const serie=String(raw||'').replace(/[\r\n\t]+/g,' ').replace(/[^\x20-\x7e]/g,'').trim();
  const inc=await codeIncoherent(serie);if(inc)return {err:inc};
  if(serie.length<3||serie.length>80)return {err:'Code illisible : '+serie};
  const d=(await scansAll()).find(x=>x.serie===serie&&x.etat!=='suppr');
  if(d)return {dup:d};
  const rec={id:uuid(),serie,sc:PSC,quart:PQ,scanne_le:new Date().toISOString(),etat:'attente',gps:GPS,liste:PL};
  await tx('scans','readwrite',s=>s.put(rec));
  sendSoon();return {ok:rec};
}
async function addManual(){const r=await addScan($('pMan').value);
  if(r.ok){beep(true);await viewPan();$('pMsg').innerHTML=`<div class="msg ok">✔ ${esc(r.ok.serie)} ajouté.</div>`;$('pMan').focus()}
  else $('pMsg').innerHTML=`<div class="msg err">${r.dup?`Déjà scanné : ${esc(r.dup.serie)} (${esc(zl(r.dup.sc,r.dup.quart))})`:esc(r.err)}</div>`}
// ---------- modification d'un panneau ou d'un carton (même déjà reçu au bureau)
function zoneHtml(sc,q){const C=(REF&&REF.champ)||{sous_champs:36,quarts:['A','B','C','D']};
  return `<label>Lieu</label><select id="eLieu" onchange="$('eZc').style.display=this.value==='champ'?'flex':'none'"><option value="champ" ${sc?'selected':''}>Champ PV (sous-champ / sous-sous-champ)</option>${Object.entries(HC).map(([k,l])=>`<option value="${k}" ${!sc&&q===k?'selected':''}>${l}</option>`).join('')}</select>
   <div id="eZc" style="display:${sc?'flex':'none'};gap:10px"><div style="flex:1"><label>Sous-champ</label><select id="eSc">${Array.from({length:C.sous_champs},(_,i)=>`<option ${i+1===+sc?'selected':''}>${i+1}</option>`).join('')}</select></div>
   <div style="flex:1"><label>Sous-sous-champ</label><select id="eQ">${C.quarts.map(x=>`<option ${x===q?'selected':''}>${x}</option>`).join('')}</select></div></div>`}
function zoneLue(){const v=$('eLieu').value;return v==='champ'?{sc:+$('eSc').value,quart:$('eQ').value}:{sc:0,quart:v}}
let ES=null;
async function viewEditScan(id){const x=(await scansAll()).find(s=>s.id===id);if(!x)return;ES=x;window.scrollTo(0,0);
  $('view').innerHTML=`<div class="card"><h3 style="margin-top:0">✏ Modifier le panneau</h3>
   <label>N° de série</label><div style="display:flex;gap:8px"><input id="cNum" class="mono" autocapitalize="characters" autocomplete="off" value="${esc(x.serie)}">
    <button type="button" class="btn" style="width:auto;margin:0;white-space:nowrap" onclick="startScan('carton')">📷 Rescanner</button></div><div class="small" id="cNumOk"></div>
   ${zoneHtml(x.sc,x.quart)}
   <label>Nom de la liste</label><input id="eListe" maxlength="80" value="${esc(x.liste||'')}">
   <div class="small" style="margin-top:8px">${x.etat==='envoye'?'Déjà reçu au bureau : la modification y sera envoyée.':'Pas encore envoyé : il partira avec la modification.'}</div>
   <button class="btn" onclick="saveScan()">Enregistrer</button><button class="btn sec" onclick="ES=null;viewPan()">Annuler</button><div id="eMsg"></div></div>`}
async function saveScan(){const x=ES;if(!x)return;
  const err=m=>{$('eMsg').innerHTML=`<div class="msg err">${esc(m)}</div>`};
  const serie=String($('cNum').value||'').replace(/[\r\n\t]+/g,' ').replace(/[^\x20-\x7e]/g,'').trim();
  const z=zoneLue(),liste=$('eListe').value.replace(/\s+/g,' ').trim().slice(0,80),ch={};
  if(serie!==x.serie){const inc=await codeIncoherent(serie);if(inc)return err(inc);
    const d=(await scansAll()).find(s=>s.serie===serie&&s.etat!=='suppr'&&s.id!==x.id);if(d)return err('Déjà scanné : '+serie+' ('+zl(d.sc,d.quart)+')');ch.serie=1}
  if(z.sc!==x.sc||z.quart!==x.quart)ch.sc=1;
  if(liste!==(x.liste||''))ch.liste=1;
  if(!Object.keys(ch).length){ES=null;return viewPan()}
  const cur=(await scansAll()).find(s=>s.id===x.id);if(!cur||cur.etat==='suppr'){ES=null;return viewPan()}
  const recu=cur.etat!=='attente'||cur.modif;  // déjà au bureau (ou refusé) : on envoie ce qui a changé
  Object.assign(cur,{serie,sc:z.sc,quart:z.quart,liste,etat:'attente'});delete cur.refus;delete cur.doublon;
  if(recu)cur.modif={...(cur.modif||{}),...ch};
  await tx('scans','readwrite',s=>s.put(cur));ES=null;
  await viewPan();
  $('pMsg').innerHTML=`<div class="msg ok">✔ ${esc(serie)} modifié${ch.sc?' : déplacé en '+esc(zl(z.sc,z.quart)):''}. La modification part au bureau dès qu'il y a du réseau.</div>`;
  sendSoon()}
async function delScan(id){const x=(await scansAll()).find(s=>s.id===id);if(!x)return;
  if(!confirm(`Supprimer le panneau n° ${x.serie} (${zl(x.sc,x.quart)}) ?\n\nIl sera aussi retiré au bureau.`))return;
  x.etat='suppr';x.supprime_le=new Date().toISOString();await tx('scans','readwrite',s=>s.put(x));sendSoon();viewPan()}
let AC=null;
function beep(ok){try{AC=AC||new (window.AudioContext||window.webkitAudioContext)();const o=AC.createOscillator(),g=AC.createGain();
  o.frequency.value=ok?1760:320;o.connect(g);g.connect(AC.destination);g.gain.value=.12;o.start();o.stop(AC.currentTime+(ok?.1:.35))}catch(e){}
  if(navigator.vibrate)navigator.vibrate(ok?60:[120,80,120])}
function loadZxing(){return window.ZXing?Promise.resolve():new Promise((ok,ko)=>{const s=document.createElement('script');s.src='/m/zxing.min.js';s.onload=ok;s.onerror=()=>ko(new Error('lecteur de code-barres non chargé'));document.head.appendChild(s)})}
async function startScan(mode){
  if(SCAN)return;
  const ov=document.createElement('div');ov.id='scan';
  if(mode==='carton'){  // un seul code : celui de la packing list du carton abîmé
    ov.innerHTML=`<video playsinline muted autoplay></video><div class="frame"></div><div class="sbar">
    <div><b>Packing list du carton abîmé</b></div><div id="sLast" class="slast">Visez le code-barres de la packing list</div>
    <div style="display:flex;gap:8px"><button class="btn sec" id="sTorch" style="display:none;width:auto" onclick="torch()">💡</button><button class="btn" onclick="stopScan(true)">Annuler</button></div></div>`;
  }else{
  const ZN=(await scansAll()).filter(x=>x.sc===PSC&&x.quart===PQ&&x.etat!=='suppr').length;
  ov.innerHTML=`<video playsinline muted autoplay></video><div class="frame"></div><div class="sbar">
    <div>Zone <b>${esc(zl(PSC,PQ))}</b> — <b id="sCnt">0</b> ajouté(s) · <b id="sZone">${ZN}</b> dans la zone</div><div id="sLast" class="slast">Visez le code-barres du panneau</div>
    <div style="display:flex;gap:8px"><button class="btn sec" id="sTorch" style="display:none;width:auto" onclick="torch()">💡</button><button class="btn" onclick="stopScan()">Terminer</button></div></div>`;
  }
  document.body.appendChild(ov);
  const v=ov.querySelector('video');SCAN={ov,v,n:0,stop:false,torch:false,mode:mode||''};
  try{
    if(!navigator.mediaDevices||!navigator.mediaDevices.getUserMedia)throw new Error("caméra non accessible (l'app doit être ouverte en https)");
    const st=await navigator.mediaDevices.getUserMedia({audio:false,video:{facingMode:{ideal:'environment'},width:{ideal:1920},height:{ideal:1080}}});
    if(!SCAN){st.getTracks().forEach(t=>t.stop());return}
    SCAN.stream=st;v.srcObject=st;await v.play().catch(()=>{});
    const tr=st.getVideoTracks()[0];SCAN.track=tr;
    try{const c=tr.getCapabilities?tr.getCapabilities():{};if(c.torch)$('sTorch').style.display='';
      if(c.focusMode&&c.focusMode.includes('continuous'))await tr.applyConstraints({advanced:[{focusMode:'continuous'}]})}catch(e){}
    let fm=[];try{if('BarcodeDetector' in window)fm=(await BarcodeDetector.getSupportedFormats()).filter(f=>f!=='unknown')}catch(e){}
    if(fm.length){  // Android : lecteur intégré au téléphone
      const det=new BarcodeDetector({formats:fm});
      const loop=async()=>{if(!SCAN||SCAN.stop)return;try{if(v.readyState>=2){const r=await det.detect(v);if(r.length)await onCode(r[0].rawValue)}}catch(e){}setTimeout(loop,120)};loop();
    }else{  // iPhone et autres : lecteur ZXing fourni par le PC
      await loadZxing();
      const hints=new Map();hints.set(ZXing.DecodeHintType.TRY_HARDER,true);
      SCAN.reader=new ZXing.BrowserMultiFormatReader(hints,150);
      SCAN.reader.decodeFromStream(st,v,res=>{if(res)onCode(res.getText())}).catch(()=>{});
    }
  }catch(e){const m=SCAN&&SCAN.mode;stopScan(m==='carton');const el=m==='carton'?$('cNumOk'):$('pMsg');if(el)el.innerHTML=`<div class="msg err">Caméra indisponible : ${esc(e.message||e.name)}. Autorisez la caméra pour cette app, ou tapez ${m==='carton'?'le code':'le n° de série'} à la main.</div>`}
}
async function onCode(t){
  t=String(t||'').trim();const now=Date.now();
  if(!SCAN||!t||SCAN.busy)return;
  if(t===LAST.t&&now-LAST.at<3000)return;  // le même code reste devant la caméra : ignoré
  LAST={t,at:now};
  if(SCAN.mode==='carton'){beep(true);stopScan(true);ctCode(t);return}
  SCAN.busy=true;
  const r=await addScan(t);if(!SCAN)return;SCAN.busy=false;
  const el=$('sLast'),fr=SCAN.ov.querySelector('.frame');
  if(r.ok){SCAN.n++;$('sCnt').textContent=SCAN.n;$('sZone').textContent=+$('sZone').textContent+1;beep(true);el.className='slast ok';el.textContent='✔ '+r.ok.serie}
  else{beep(false);el.className='slast ko';el.textContent=r.dup?`⚠ Déjà scanné : ${r.dup.serie} (${zl(r.dup.sc,r.dup.quart)})`:r.err}
  fr.className='frame '+(r.ok?'ok':'ko');setTimeout(()=>{if(SCAN)fr.className='frame'},600);
}
async function torch(){if(!SCAN||!SCAN.track)return;SCAN.torch=!SCAN.torch;try{await SCAN.track.applyConstraints({advanced:[{torch:SCAN.torch}]})}catch(e){}}
function stopScan(rester){if(!SCAN)return;const S=SCAN;SCAN=null;S.stop=true;
  try{S.reader&&S.reader.reset()}catch(e){}
  if(S.stream)S.stream.getTracks().forEach(t=>t.stop());
  S.ov.remove();if(!rester)viewPan()}
async function refreshCount(){}
async function login(){
  const b=document.querySelector('#app .btn');if(b){b.disabled=true;b.textContent='Connexion…'}
  $('lMsg').innerHTML='';
  try{const {r,j}=await appel('/api/m/login',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({nom:$('lNom').value,mdp:$('lMdp').value})});
    if(!r.ok)throw new Error(j.error||r.status);
    JETON=j.jeton;NOM=j.nom;await kvSet('jeton',JETON);await kvSet('nom',NOM);await loadRef();render();flush();
  }catch(e){
    $('lMsg').innerHTML=e instanceof Injoignable
      ?`<div class="msg warn"><b>${esc(e.message.split(' : ')[0].split('. ')[0])}</b><br>${esc(e.message.includes(' : ')?e.message.split(' : ').slice(1).join(' : '):e.message.split('. ').slice(1).join('. '))}<br><span class="small">La connexion se fait une seule fois : ensuite l'app marche même quand le bureau est coupé.</span></div>`
      :`<div class="msg err">${esc(e.message)}</div>`;
    if(b){b.disabled=false;b.textContent='Se connecter'}}
}
async function logout(){const q=await tx('file','readonly',s=>s.getAll());
  if(q.some(enAttente)&&!confirm('Des demandes ne sont pas encore envoyées. Elles resteront dans le téléphone et partiront après la prochaine connexion. Se déconnecter ?'))return;
  try{await api('/api/m/logout',{method:'POST'})}catch(e){}await kvDel('jeton');JETON=null;render()}
(async()=>{JETON=await kvGet('jeton');NOM=await kvGet('nom')||'';REF=await kvGet('ref');render();if(JETON){await loadRef();if(TAB==='new'&&!$('fOuv').options.length)render();synchroniser(false)}})();
</script></body></html>"""

OFFICE_PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Déclarations du chantier</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#5d6675;--line:#dfe3ea;--soft:#f8f9fb;--acc:#1f5fbf;--sel:#edf3fc;--ok:#16794a;--warn:#9a4d00;--err:#b42318}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
button,input,select,textarea{font:inherit;color:inherit}
button{cursor:pointer}
[hidden]{display:none!important}
:focus-visible{outline:2px solid var(--acc);outline-offset:2px}
header{background:#1d2330;color:#fff;padding:12px 24px;display:flex;align-items:center;gap:8px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px}
header button:hover{background:#2b3345;color:#fff}
main{max-width:1560px;margin:0 auto;padding:16px 24px 24px}

.tabs{display:flex;gap:4px;border-bottom:1px solid var(--line);overflow-x:auto}
.tabs button{background:none;border:0;border-bottom:3px solid transparent;padding:9px 14px;color:var(--mut);font-weight:600;white-space:nowrap}
.tabs button:hover{color:var(--ink)}
.tabs button[aria-selected=true]{color:var(--ink);border-bottom-color:var(--acc)}
.tabs button:focus-visible{outline-offset:-3px}
.tabs b{font-weight:600;margin-left:6px;color:var(--mut);font-variant-numeric:tabular-nums}
.tabs button[aria-selected=true] b{color:var(--acc)}

.filters{display:flex;gap:10px;align-items:center;flex-wrap:wrap;padding:12px 0}
.filters input,.filters select{border:1px solid #c9cfd9;border-radius:6px;background:#fff;padding:7px 10px;min-height:36px}
.filters input{flex:1 1 260px;max-width:420px}
.filters select{max-width:240px}
.filters .nb{margin-left:auto;color:var(--mut);font-size:13px}
.link{background:none;border:0;padding:4px;color:var(--acc);font-weight:600}.link:hover{text-decoration:underline}

.work{display:grid;grid-template-columns:minmax(0,1fr) 440px;gap:16px;align-items:start}
.panel{background:var(--card);border:1px solid var(--line);border-radius:8px}
.tw{overflow-x:auto;border-radius:7px}
table{width:100%;border-collapse:collapse}
th{text-align:left;font-size:12.5px;font-weight:600;color:var(--mut);background:var(--soft);border-bottom:1px solid var(--line);padding:0;white-space:nowrap}
th button{background:none;border:0;padding:9px 12px;font-weight:600;color:inherit;width:100%;text-align:left}
th button:hover{color:var(--ink)}th button:focus-visible{outline-offset:-3px}
th i{font-style:normal;display:inline-block;width:12px;margin-left:4px}
td{padding:11px 12px;border-bottom:1px solid #eceff3;vertical-align:top;white-space:nowrap;font-variant-numeric:tabular-nums}
tbody tr{cursor:pointer}tbody tr:hover td{background:var(--soft)}
tbody tr[aria-selected=true] td{background:var(--sel)}
tbody tr:last-child td{border-bottom:0}
td.obj{white-space:normal;min-width:230px;width:45%}
td.obj button{background:none;border:0;padding:0;text-align:left;font-weight:600;overflow-wrap:anywhere}
.sub{color:var(--mut);font-size:12.5px}
.late,.sub.late{color:var(--err);font-weight:600}
.st{display:inline-flex;align-items:center;gap:7px;font-weight:600;white-space:nowrap}
.st::before{content:"";width:8px;height:8px;border-radius:50%;background:currentColor}
.s-recue{color:var(--warn)}.s-rfi{color:var(--ok)}.s-refusee{color:var(--err)}
.empty{padding:44px 20px;text-align:center;color:var(--mut)}.empty b{display:block;color:var(--ink);font-size:15px;margin-bottom:4px}

#det{position:sticky;top:16px;max-height:calc(100vh - 32px);display:flex;flex-direction:column;overflow:hidden}
.dh{padding:16px 18px 12px;border-bottom:1px solid var(--line)}
.dh .top{display:flex;justify-content:space-between;gap:10px;align-items:center}
.dh h2{font-size:17px;line-height:1.35;margin:8px 0 2px;white-space:pre-line;overflow-wrap:anywhere}
.db{padding:14px 18px;overflow:auto;flex:1;min-height:0}
.df{padding:12px 18px;border-top:1px solid var(--line);display:flex;gap:8px;flex-wrap:wrap;background:var(--soft)}
dl{display:grid;grid-template-columns:120px minmax(0,1fr);gap:7px 12px;margin:0}
dt{color:var(--mut)}dd{margin:0;overflow-wrap:anywhere}
dd.txt{white-space:pre-line}
dd a{color:var(--acc)}
.db h3{font-size:13.5px;margin:18px 0 8px}
.phs{display:grid;grid-template-columns:repeat(3,1fr);gap:8px}
.phs.one{grid-template-columns:1fr}
.phs button{border:1px solid var(--line);border-radius:6px;background:var(--soft);padding:0;overflow:hidden;aspect-ratio:4/3;display:block}
.phs img{width:100%;height:100%;object-fit:cover;display:block}
.phs.one img{object-fit:contain}
.hist{margin:0;padding:0;list-style:none}.hist li{padding:8px 0;border-top:1px solid #eceff3}.hist li:first-child{border-top:0;padding-top:0}
.note{border:1px solid #f0d9b8;background:#fff8ee;color:#6f3b05;border-radius:6px;padding:9px 11px;margin-top:10px}
.note.bad{border-color:#f3cdc9;background:#fef4f3;color:#8c1d13}
.btn{background:var(--acc);color:#fff;border:1px solid var(--acc);border-radius:6px;padding:7px 14px;font-weight:600;min-height:36px}
.btn:hover{background:#194f9f}.btn:disabled{opacity:.55;cursor:default}
.btn.sec{background:#fff;color:var(--ink);border-color:#c9cfd9}.btn.sec:hover{background:#eef1f5}
.btn.del{background:#fff;color:var(--err);border-color:#e3b4af}.btn.del:hover{background:#fdecea}
.btn.red{background:var(--err);border-color:var(--err)}.btn.red:hover{background:#8f1b12}
.foot{color:var(--mut);font-size:12.5px;margin:14px 0 0;max-width:120ch}
.back{display:none}

dialog{border:0;border-radius:10px;padding:0;width:min(660px,calc(100vw - 24px));color:var(--ink);box-shadow:0 18px 50px rgba(20,24,33,.3)}
dialog::backdrop{background:rgba(20,24,33,.5)}
.mh{padding:16px 20px 0}.mh h2{font-size:17px;margin:0 0 2px}
.mb{padding:4px 20px 16px}.mf{padding:12px 20px;border-top:1px solid var(--line);display:flex;justify-content:flex-end;gap:8px;background:var(--soft)}
.mb label{display:block;font-weight:600;margin:12px 0 4px}
.mb input:not([type=checkbox]),.mb select,.mb textarea{width:100%;padding:7px 10px;border:1px solid #c9cfd9;border-radius:6px;background:#fff;min-height:36px}
.two{display:grid;grid-template-columns:1fr 1fr;gap:0 14px}
#ePh{display:flex;flex-wrap:wrap;gap:10px}#ePh label{font-weight:400;margin:0;font-size:13px}#ePh img{height:84px;border-radius:6px;display:block;margin-bottom:3px}
.err{color:var(--err);font-weight:600;margin-top:10px}.err:empty{display:none}
#vue{width:auto;max-width:none;max-height:none;background:transparent;box-shadow:none;margin:auto;overflow:visible}
#vue::backdrop{background:rgba(12,15,21,.88)}
#vue img{display:block;max-width:calc(100vw - 32px);max-height:calc(100vh - 110px);margin:0 auto;border-radius:6px}
#vue .bar{display:flex;gap:8px;justify-content:center;align-items:center;color:#fff;padding-top:12px}
#toast{position:fixed;left:50%;bottom:24px;transform:translateX(-50%);background:#1d2330;color:#fff;border-radius:8px;padding:10px 16px;max-width:calc(100vw - 32px);opacity:0;visibility:hidden;transition:opacity .15s,visibility .15s;z-index:9}
#toast.on{opacity:1;visibility:visible}#toast.bad{background:var(--err)}
@media(max-width:1240px){.work{grid-template-columns:minmax(0,1fr) 380px}.c-rec{display:none}}
@media(max-width:980px){
 main{padding:12px}header{padding:12px}
 .work{display:block}#det{position:static;max-height:none}
 .work.open .liste{display:none}.work:not(.open) #det{display:none}
 .back{display:inline-block}
}
@media(max-width:640px){
 header .sp{flex-basis:100%}.two{grid-template-columns:1fr}dl{grid-template-columns:104px minmax(0,1fr)}
 .filters select{flex:1 1 140px;max-width:none}.filters input{max-width:none;flex-basis:100%}
 .liste table,.liste tbody{display:block}.liste thead{display:none}
 .liste tbody tr{display:grid;grid-template-columns:1fr auto;border-bottom:1px solid #eceff3;padding:10px 12px;gap:4px 10px}
 .liste td{border:0;padding:0}.liste td.obj{grid-column:1/-1;grid-row:1;width:auto;min-width:0}
 .liste tbody tr:hover td{background:none}
 .c-ing{display:none}
}
@media(prefers-reduced-motion:reduce){#toast{transition:none}}
</style></head><body>
<header><h1>Déclarations du chantier</h1><span class="sp"></span>
<button onclick="location.href='/referentiel-chantier'">Ouvrages et types</button><button class="gen" onclick="location.href='/'">Générateur RFI</button><button class="gen" onclick="location.href='/registre'">Registre</button><button class="adm" onclick="location.href='/admin/utilisateurs'">Utilisateurs</button><button onclick="location.href='/logout'">Déconnexion</button></header>
<main>
 <div class="tabs" role="tablist" aria-label="Statut des déclarations" id="tabs"></div>
 <div class="filters">
  <input id="q" type="search" placeholder="Rechercher un objet, une localisation, un RFI" aria-label="Rechercher une déclaration" oninput="render()">
  <select id="fOuv" aria-label="Filtrer par ouvrage" onchange="render()"></select>
  <select id="fIng" aria-label="Filtrer par ingénieur" onchange="render()"></select>
  <button class="link" id="raz" onclick="effacer()" hidden>Effacer les filtres</button>
  <span class="nb" id="nb" aria-live="polite"></span>
 </div>
 <div class="work" id="work">
  <section class="panel liste" aria-label="Liste des déclarations"><div class="tw" id="list"><div class="empty">Chargement des déclarations…</div></div></section>
  <section class="panel" id="det" aria-label="Détail de la déclaration"></section>
 </div>
 <p class="foot">Les demandes d'inspection sont envoyées par les ingénieurs depuis l'app RFI Terrain. « Créer le RFI » ouvre le générateur avec l'ouvrage, l'objet et la date déjà remplis ; une fois le RFI créé, l'ingénieur le voit sur son téléphone.</p>
</main>

<dialog id="dlg" aria-labelledby="eTitre"><div class="mh"><h2 id="eTitre">Modifier la déclaration</h2><div class="sub" id="eInfo"></div></div>
 <div class="mb"><div id="eWarn"></div>
 <div class="two"><div><label for="eOuv">Ouvrage</label><select id="eOuv" onchange="fillTypes()"></select></div>
  <div><label for="eType">Type de travaux</label><select id="eType"></select></div></div>
 <label for="eObj">Objet de l'inspection</label><textarea id="eObj" rows="2" maxlength="400"></textarea>
 <div class="two"><div><label for="eLoc">Localisation</label><input id="eLoc" maxlength="300"></div>
  <div><label for="eDate">Date d'inspection souhaitée</label><input id="eDate" type="date"></div></div>
 <label for="eAut">Déclarée par</label><select id="eAut"></select>
 <label for="eRem">Remarque</label><textarea id="eRem" rows="3" maxlength="2000"></textarea>
 <div id="ePhW"><label>Photos à retirer</label><div id="ePh"></div></div>
 <div class="err" id="eErr" role="alert"></div></div>
 <div class="mf"><button class="btn sec" onclick="$('dlg').close()">Annuler</button><button class="btn" id="eOk" onclick="enregistrer()">Enregistrer</button></div>
</dialog>

<dialog id="dref" aria-labelledby="rTitre"><div class="mh"><h2 id="rTitre">Refuser la déclaration</h2><div class="sub" id="rObj"></div></div>
 <div class="mb"><label for="rMotif">Motif du refus</label><textarea id="rMotif" rows="3" maxlength="500" aria-describedby="rAide"></textarea>
 <div class="sub" id="rAide">L'ingénieur verra ce motif sur son téléphone.</div><div class="err" id="rErr" role="alert"></div></div>
 <div class="mf"><button class="btn sec" onclick="$('dref').close()">Annuler</button><button class="btn red" id="rOk" onclick="confirmerRefus()">Refuser la déclaration</button></div>
</dialog>

<dialog id="ddeja" aria-labelledby="jTitre"><div class="mh"><h2 id="jTitre">RFI déjà créé</h2><div class="sub" id="jObj"></div></div>
 <div class="mb"><label for="jSel">RFI qui couvre cette déclaration</label><select id="jSel" onchange="$('jAutre').hidden=this.value!=='*'"></select>
 <input id="jAutre" hidden maxlength="200" placeholder="ex. RFI-xxx-GC-280-013 ou 280-013" style="margin-top:8px">
 <div class="sub">La déclaration passe dans « RFI créé » ; l'ingénieur le voit sur son téléphone.</div><div class="err" id="jErr" role="alert"></div></div>
 <div class="mf"><button class="btn sec" onclick="$('ddeja').close()">Annuler</button><button class="btn" id="jOk" onclick="confirmerDeja()">Valider</button></div>
</dialog>

<dialog id="vue" aria-label="Photo"><img id="vImg" alt=""><div class="bar"><button class="btn sec" id="vPrec" onclick="photo(-1)">Précédente</button><span id="vNb"></span><button class="btn sec" id="vSuiv" onclick="photo(1)">Suivante</button><button class="btn sec" onclick="$('vue').close()">Fermer</button></div></dialog>
<div id="toast" role="status"></div>

<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const post=(u,b)=>api(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});
const ST={recue:'À valider',rfi:'RFI créé',refusee:'Refusée'};
const NOMS={ouvrage:'Ouvrage',ouvrage_nom:'Nom de l\'ouvrage',type:'Type',type_nom:'Type de travaux',objet:'Objet',localisation:'Localisation',date_souhaitee:'Date souhaitée',remarque:'Remarque',auteur:'Compte',auteur_nom:'Déclarée par',photos:'Photos',statut:'Statut'};
let L=[],BRUT='',F='recue',SEL=null,GEN=false,ADMIN=false,TRI=['recu',-1],LISTES=null,ED=null,REF=null,VUE=0,tT;
const etroit=matchMedia('(max-width:980px)');
const fd=s=>s?new Date(s).toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'short'}):'';
const jour=s=>s?s.split('-').reverse().join('/'):'';
const auj=()=>{const d=new Date();return d.getFullYear()+'-'+String(d.getMonth()+1).padStart(2,'0')+'-'+String(d.getDate()).padStart(2,'0')};
const retard=d=>d.statut==='recue'&&d.date_souhaitee&&d.date_souhaitee<auj();
const norm=s=>String(s??'').normalize('NFD').replace(/[̀-ͯ]/g,'').toLowerCase();
const src=(d,p)=>`/api/m/photo/${encodeURIComponent(d.id)}/${encodeURIComponent(p)}`;
const statut=d=>`<span class="st s-${esc(d.statut)}">${esc(ST[d.statut]||d.statut)}</span>`;
const fichier=p=>String(p||'').split(/[\\/]/).pop();
const trouver=id=>L.find(x=>x.id===id);
// « gueritte 280 » → « gueritte » : le code est déjà affiché à côté
const nomOuv=d=>String(d.ouvrage_nom||'').replace(new RegExp('\\s*\\b'+String(d.ouvrage||'').replace(/\W/g,'')+'\\b\\s*$'),'').trim();
function toast(m,bad){clearTimeout(tT);$('toast').textContent=m;$('toast').className='on'+(bad?' bad':'');tT=setTimeout(()=>$('toast').className='',bad?7000:3500)}

async function load(){
  let j;try{j=await api('/api/declarations')}catch(e){
    if(!BRUT)$('list').innerHTML=`<div class="empty"><b>Les déclarations n'ont pas pu être chargées</b>${esc(e.message)}<br><button class="link" onclick="load()">Réessayer</button></div>`;
    else toast('Actualisation impossible : '+e.message,true);return}
  const b=auj()+JSON.stringify(j);if(b===BRUT)return;   // rien de nouveau : on ne touche pas à l'affichage
  BRUT=b;L=j;listesFiltres();render();
}
function listesFiltres(){
  const remplir=(id,tous,m)=>{const v=$(id).value;$(id).innerHTML=`<option value="">${tous}</option>`+[...m].sort((a,b)=>a[1].localeCompare(b[1],'fr')).map(([k,n])=>`<option value="${esc(k)}">${esc(n)}</option>`).join('');if(m.has(v))$(id).value=v};
  remplir('fOuv','Tous les ouvrages',new Map(L.map(d=>[d.ouvrage,d.ouvrage+(nomOuv(d)?' – '+nomOuv(d):'')])));
  remplir('fIng','Tous les ingénieurs',new Map(L.map(d=>[d.auteur||d.auteur_nom,d.auteur_nom||d.auteur||''])));
}
function effacer(){$('q').value='';$('fOuv').value='';$('fIng').value='';render()}
function trier(k){TRI=TRI[0]===k?[k,-TRI[1]]:[k,k==='recu'?-1:1];render();document.querySelector(`th button[data-k="${k}"]`)?.focus()}
function onglet(k){F=k;SEL=null;render();document.querySelector('.tabs [aria-selected=true]')?.focus()}

function render(){
  const mots=norm($('q').value).split(/\s+/).filter(Boolean),o=$('fOuv').value,g=$('fIng').value;
  const texte=d=>norm([d.ouvrage,d.ouvrage_nom,d.objet,d.type_nom,d.localisation,d.remarque,d.auteur_nom,d.motif,fichier(d.rfi)].join(' '));
  const base=L.filter(d=>(!o||d.ouvrage===o)&&(!g||(d.auteur||d.auteur_nom)===g)&&(!mots.length||mots.every(m=>texte(d).includes(m))));
  const actif=!!(mots.length||o||g);$('raz').hidden=!actif;
  $('tabs').innerHTML=[['recue','À valider'],['rfi','RFI créé'],['refusee','Refusées'],['','Toutes']].map(([k,l])=>`<button role="tab" aria-selected="${F===k}" onclick="onglet('${k}')">${l}<b>${k?base.filter(d=>d.statut===k).length:base.length}</b></button>`).join('');
  const val=d=>TRI[0]==='date_souhaitee'?(d.date_souhaitee||'9999'):norm(d[TRI[0]]);
  const rows=base.filter(d=>!F||d.statut===F).sort((a,b)=>val(a).localeCompare(val(b),'fr',{numeric:true})*TRI[1]||String(b.recu).localeCompare(String(a.recu)));
  const nr=rows.filter(retard).length;
  $('nb').innerHTML=rows.length+(rows.length>1?' déclarations':' déclaration')+(nr?` · <span class="late">${nr} en retard</span>`:'');
  if(!rows.some(d=>d.id===SEL)){SEL=!etroit.matches&&rows.length?rows[0].id:null;$('work').classList.remove('open')}
  const th=(k,l,c='')=>`<th class="${c}" aria-sort="${TRI[0]===k?(TRI[1]>0?'ascending':'descending'):'none'}"><button data-k="${k}" onclick="trier('${k}')">${l}<i aria-hidden="true">${TRI[0]===k?(TRI[1]>0?'↑':'↓'):''}</i></button></th>`;
  $('list').innerHTML=rows.length?`<table><thead><tr>${th('objet','Objet')}${th('ouvrage','Ouvrage')}${th('auteur_nom','Ingénieur','c-ing')}${th('date_souhaitee','Inspection')}${th('recu','Reçue','c-rec')}${F?'':th('statut','Statut')}</tr></thead><tbody>`+rows.map(d=>{
    const n=(d.photos||[]).length,s=[d.type_nom,d.localisation,n?n+(n>1?' photos':' photo'):'',d.modifie_le?(d.modifie_source==='terrain'?'modifiée par l\'ingénieur':'corrigée'):''].filter(Boolean).map(esc).join(' · ');
    return `<tr data-id="${esc(d.id)}" aria-selected="${d.id===SEL}"><td class="obj"><button>${esc(d.objet)}</button><div class="sub">${s}</div></td>
     <td>${esc(d.ouvrage)}<div class="sub">${esc(nomOuv(d))}</div></td><td class="c-ing">${esc(d.auteur_nom)}</td>
     <td>${retard(d)?`<span class="late">${esc(jour(d.date_souhaitee))}</span><div class="sub late">En retard</div>`:esc(jour(d.date_souhaitee)||'Non précisée')}</td>
     <td class="c-rec">${fd(d.recu)}</td>${F?'':`<td>${statut(d)}</td>`}</tr>`}).join('')+'</tbody></table>'
   :`<div class="empty">${actif?`<b>Aucune déclaration ne correspond à ces filtres</b><button class="link" onclick="effacer()">Effacer les filtres</button>`:F==='recue'?'<b>Rien à valider</b>Les nouvelles demandes des ingénieurs apparaîtront ici.':'<b>Aucune déclaration</b>'}</div>`;
  detail();
}
$('list').addEventListener('click',e=>{const tr=e.target.closest('tr[data-id]');if(tr)choisir(tr.dataset.id)});
$('list').addEventListener('keydown',e=>{   // flèches : passer d'une déclaration à l'autre
  if(e.key!=='ArrowDown'&&e.key!=='ArrowUp')return;const tr=e.target.closest('tr[data-id]');if(!tr)return;
  const n=e.key==='ArrowDown'?tr.nextElementSibling:tr.previousElementSibling;
  if(n){e.preventDefault();choisir(n.dataset.id,true);n.querySelector('button').focus()}});
function choisir(id,clavier){SEL=id;document.querySelectorAll('#list tr[data-id]').forEach(t=>t.setAttribute('aria-selected',t.dataset.id===id));
  detail();if(!clavier){$('work').classList.add('open');if(etroit.matches)scrollTo(0,0)}}

function detail(){
  const d=trouver(SEL);$('det').hidden=!d&&!document.querySelector('#list tr');
  if(!d){$('det').innerHTML='<div class="empty">Sélectionnez une déclaration pour voir le détail.</div>';return}
  const li=(k,v,c='')=>v?`<dt>${k}</dt><dd class="${c}">${v}</dd>`:'',ph=d.photos||[],gps=d.gps&&isFinite(d.gps.lat)&&isFinite(d.gps.lon)?d.gps:null;
  const doublon=(m,k)=>(k==='ouvrage_nom'&&m.ouvrage)||(k==='type'&&m.type_nom)||(k==='auteur'&&m.auteur_nom);
  $('det').innerHTML=`<div class="dh"><div class="top">${statut(d)}<button class="link back" onclick="$('work').classList.remove('open')">Retour à la liste</button></div>
    <h2>${esc(d.objet)}</h2><div class="sub">${esc(d.type_nom||'Type de travaux non précisé')}</div></div>
   <div class="db"><dl>${li('Ouvrage',esc(d.ouvrage+(nomOuv(d)?' – '+nomOuv(d):'')))}${li('Localisation',esc(d.localisation),'txt')}
     ${li('Inspection',d.date_souhaitee?`<span class="${retard(d)?'late':''}">${esc(jour(d.date_souhaitee))}${retard(d)?' (en retard)':''}</span>`:'Date non précisée')}
     ${li('Remarque',esc(d.remarque),'txt')}${li('Déclarée par',esc(d.auteur_nom))}${li('Faite le',fd(d.fait_le))}${li('Reçue le',fd(d.recu))}
     ${gps?li('Position GPS',`<a target="_blank" rel="noopener" href="https://www.google.com/maps?q=${+gps.lat},${+gps.lon}">Ouvrir la carte</a>${gps.precision?` <span class="sub">(à ${Math.round(gps.precision)} m près)</span>`:''}`):''}
     ${d.statut==='rfi'?li('Fichier RFI',esc(fichier(d.rfi))):''}${d.statut!=='recue'&&d.traite_le?li(d.statut==='rfi'?'RFI créé le':'Refusée le',fd(d.traite_le)+(d.traite_par?' par '+esc(d.traite_par):'')):''}</dl>
    ${d.statut==='refusee'?`<div class="note bad"><b>Motif du refus :</b> ${esc(d.motif||'non précisé')}</div>`:''}
    ${ph.length?`<h3>Photos (${ph.length})</h3><div class="phs${ph.length===1?' one':''}">${ph.map((p,i)=>`<button onclick="ouvrirPhoto(${i})" aria-label="Agrandir la photo ${i+1}"><img src="${src(d,p)}" alt="Photo ${i+1}" loading="lazy"></button>`).join('')}</div>`:''}
    ${(d.modifs||[]).length?`<h3>Historique des corrections</h3><ul class="hist">${d.modifs.slice().reverse().map(m=>`<li><div class="sub">${fd(m.le)} par ${esc(m.par)}${m.source==='terrain'?' (depuis le téléphone)':''}</div>${Object.entries(m.champs).filter(([k])=>!doublon(m.champs,k)).map(([k,[a,b]])=>`<div><b>${esc(NOMS[k]||k)} :</b> ${k==='photos'?`${(a||[]).length} → ${(b||[]).length}`:k==='statut'?`${esc(ST[a]||a)} → ${esc(ST[b]||b)}`:`${esc(a||'vide')} → ${esc(b||'vide')}`}</div>`).join('')}</li>`).join('')}</ul>`:''}
   </div>
   <div class="df">${d.statut!=='rfi'&&GEN?'<button class="btn" onclick="creer()">Créer le RFI</button>':''}${d.statut!=='rfi'?'<button class="btn sec" onclick="dejaCree()">RFI déjà créé</button>':''}<button class="btn sec" onclick="modifier()">Modifier</button>
    ${ADMIN?'<button class="btn del" onclick="supprimerDecl()" title="Super admin : retire la déclaration (gardée dans la corbeille du PC)">Supprimer</button>':''}
    ${d.statut==='recue'?'<button class="btn del" onclick="refuser()">Refuser</button>':'<button class="btn sec" onclick="remettre()">Remettre à valider</button>'}</div>`;
}
function creer(){const d=trouver(SEL);
  const q=new URLSearchParams({sys:d.ouvrage,short:d.objet.replace(/\s+/g,' ').trim(),date:d.date_souhaitee||'',decl:d.id,decl_nom:d.auteur_nom});
  window.open('/?'+q.toString(),'_blank')}
async function supprimerDecl(){const d=trouver(SEL);if(!d)return;
  if(!confirm(`Supprimer la déclaration « ${d.objet} » de ${d.auteur_nom} ?\n\nElle disparaît de la liste et du téléphone de l'ingénieur. Elle reste gardée dans la corbeille du PC (dossier declarations\\_corbeille).`))return;
  try{await post('/api/declarations/'+encodeURIComponent(d.id)+'/supprimer',{});toast('Déclaration supprimée');SEL=null;load()}catch(e){toast(e.message,true)}}
async function remettre(){try{await post('/api/declarations/'+SEL,{statut:'recue'});toast('Déclaration remise à valider');load()}catch(e){toast(e.message,true)}}
async function dejaCree(){const d=trouver(SEL);REF=d.id;$('jObj').textContent=d.objet;$('jErr').textContent='';$('jAutre').value='';
  const sel=$('jSel');sel.innerHTML='<option value="">Chargement…</option>';$('jAutre').hidden=true;$('ddeja').showModal();
  let reg=[];try{reg=(await api('/api/system/'+encodeURIComponent(d.ouvrage))).registre||[]}catch(e){}
  sel.innerHTML=reg.map(r=>`<option value="${esc(r.name)}">${esc(r.code+'-'+String(r.num).padStart(3,'0'))}${r.date?' du '+esc(r.date):''} – ${esc(String(r.name).replace(/^RFI-[^_]*_/,''))}</option>`).join('')+'<option value="*">Autre (taper le numéro)…</option>';
  if(!reg.length){sel.value='*';$('jAutre').hidden=false;$('jAutre').focus()}else sel.focus()}
async function confirmerDeja(){const v=$('jSel').value==='*'?$('jAutre').value.trim():$('jSel').value;
  if(!v){$('jErr').textContent='Choisissez le RFI ou tapez son numéro.';return}
  $('jOk').disabled=true;
  try{await post('/api/declarations/'+REF,{statut:'rfi',rfi:v});$('ddeja').close();toast('Déclaration validée : RFI déjà créé');load()}
  catch(e){$('jErr').textContent=e.message}finally{$('jOk').disabled=false}}
function refuser(){const d=trouver(SEL);REF=d.id;$('rObj').textContent=d.objet;$('rMotif').value='';$('rErr').textContent='';$('dref').showModal();$('rMotif').focus()}
async function confirmerRefus(){$('rOk').disabled=true;
  try{await post('/api/declarations/'+REF,{statut:'refusee',motif:$('rMotif').value.trim()});$('dref').close();toast('Déclaration refusée');load()}
  catch(e){$('rErr').textContent=e.message}finally{$('rOk').disabled=false}}

let PV=null;
function ouvrirPhoto(i){PV=trouver(SEL);VUE=i;photo(0);$('vue').showModal()}
function photo(s){const n=PV.photos.length;VUE=(VUE+s+n)%n;$('vImg').src=src(PV,PV.photos[VUE]);$('vImg').alt=`Photo ${VUE+1} : ${PV.objet}`;
  $('vNb').textContent=`${VUE+1} / ${n}`;$('vPrec').hidden=$('vSuiv').hidden=n<2}
$('vue').addEventListener('keydown',e=>{if(e.key==='ArrowRight')photo(1);if(e.key==='ArrowLeft')photo(-1)});
$('vue').addEventListener('click',e=>{if(e.target===$('vue'))$('vue').close()});

function opt(v,l,sel){return `<option value="${esc(v)}"${v===sel?' selected':''}>${esc(l)}</option>`}
async function modifier(){
  const d=trouver(SEL);if(!d)return;
  try{LISTES=await api('/api/declarations/listes')}catch(e){toast(e.message,true);return}
  ED=d;const ouv=LISTES.ouvrages.slice();
  if(ED.ouvrage&&!ouv.some(o=>o.code===ED.ouvrage))ouv.unshift({code:ED.ouvrage,nom:ED.ouvrage_nom||'',types:[]});
  LISTES.ouvrages=ouv;
  $('eOuv').innerHTML=ouv.map(o=>opt(o.code,o.code+(o.nom?' – '+o.nom:''),ED.ouvrage)).join('');
  fillTypes(ED.type);
  $('eObj').value=ED.objet||'';$('eLoc').value=ED.localisation||'';$('eDate').value=ED.date_souhaitee||'';$('eRem').value=ED.remarque||'';
  const ing=LISTES.ingenieurs.slice();if(ED.auteur&&!ing.some(i=>i.user===ED.auteur))ing.unshift({user:ED.auteur,nom:ED.auteur_nom||ED.auteur});
  $('eAut').innerHTML=ing.map(i=>opt(i.user,i.nom,ED.auteur)).join('');
  $('ePhW').hidden=!(ED.photos||[]).length;
  $('ePh').innerHTML=(ED.photos||[]).map((p,i)=>`<label><img src="${src(ED,p)}" alt="Photo ${i+1}"><input type="checkbox" value="${esc(p)}"> Retirer</label>`).join('');
  $('eInfo').textContent='Envoyée par '+(ED.auteur_nom||'')+' le '+fd(ED.fait_le)+'. Les anciennes valeurs restent dans l\'historique.';
  $('eWarn').innerHTML=ED.statut==='rfi'?'<div class="note">Le RFI de cette déclaration est déjà créé. Cette correction ne modifie pas le fichier RFI : corrigez-le aussi dans le générateur si besoin.</div>':'';
  $('eErr').textContent='';$('dlg').showModal();$('eObj').focus();
}
function fillTypes(sel){
  const o=LISTES.ouvrages.find(x=>x.code===$('eOuv').value)||{types:[]};
  const t=o.types.slice();if(sel&&!t.some(x=>x.key===sel))t.unshift({key:sel,nom:ED.type_nom||sel});
  $('eType').innerHTML=opt('','Non précisé',sel||'')+t.map(x=>opt(x.key,x.nom,sel)).join('');
}
async function enregistrer(){
  const suppr=[...$('ePh').querySelectorAll('input:checked')].map(c=>c.value);
  if(suppr.length&&!confirm(`Retirer ${suppr.length} photo(s) de la déclaration ? Elles sont gardées à part sur le PC.`))return;
  $('eOk').disabled=true;$('eErr').textContent='';
  try{
    await post('/api/declarations/'+ED.id+'/modifier',{ouvrage:$('eOuv').value,type:$('eType').value,objet:$('eObj').value,localisation:$('eLoc').value,
      date_souhaitee:$('eDate').value,remarque:$('eRem').value,auteur:$('eAut').value,photos_suppr:suppr});
    $('dlg').close();toast('Déclaration enregistrée');load();
  }catch(e){$('eErr').textContent=e.message}finally{$('eOk').disabled=false}
}
api('/api/me').then(me=>{GEN=me.droits.includes('generateur');ADMIN=!!me.admin;
  document.querySelectorAll('.gen').forEach(b=>b.style.display=GEN?'':'none');
  document.querySelectorAll('.adm').forEach(b=>b.style.display=me.admin?'':'none');load()}).catch(e=>toast(e.message,true));
setInterval(load,30000);
</script></body></html>"""
