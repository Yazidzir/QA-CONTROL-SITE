"""Catégorie « Implantation » : remplit la fiche « Contrôle de l'implantation topographique »
(modèle Word de RFI impr\\topographe) pour un RFI d'implantation du registre, ou pour une fiche libre.

- implantation/fiches.json   : fiches enregistrées, clé = « code-num » du RFI (ex. 280-013) ou « libre-<n> »
- implantation/defauts.json  : dernières valeurs saisies (topographe, inspecteur, station…) et plans par ouvrage
- implantation/sorties/      : Word et PDF produits

Le générateur RFI reprend la fiche enregistrée d'un RFI (fiches.prepare -> remplir) au lieu du modèle de l'ouvrage.
"""
import copy
import datetime as dt
import glob
import json
import os
import re
import unicodedata

import docx
from flask import jsonify, render_template_string, request, send_file, session

import auth
import reseau

DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "implantation")
FICHES = os.path.join(DIR, "fiches.json")
DEFAUTS = os.path.join(DIR, "defauts.json")
SORTIES = os.path.join(DIR, "sorties")
MODELE_GLOB = "Fiche*implantation topographique*.docx"
EQUIPEMENTS = ["GPS", "Niveau optique / laser", "Prisme – Trépied – Mire", "Jalons, piquets, peinture"]
RX_IMPL = r"implant|topograph"


def _n(s):
    return unicodedata.normalize("NFKD", str(s or "").lower()).encode("ascii", "ignore").decode()


def _load(p, default):
    try:
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return default


def _save(p, data):
    os.makedirs(os.path.dirname(p), exist_ok=True)
    tmp = p + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, p)


def modele(root):
    """La fiche vierge de RFI impr\\topographe (sinon celle copiée dans implantation/)."""
    copie = os.path.join(DIR, "modele.docx")
    for f in sorted(glob.glob(os.path.join(root, "topographe", MODELE_GLOB))) if root else []:
        if not os.path.basename(f).startswith("~$"):
            # copie tenue à jour : le générateur (qui ne connaît pas RFI impr) s'en sert
            try:
                if not os.path.exists(copie) or os.path.getmtime(f) > os.path.getmtime(copie):
                    import shutil
                    os.makedirs(DIR, exist_ok=True)
                    shutil.copy2(f, copie)
            except OSError:
                pass
            return f
    f = copie
    return f if os.path.exists(f) else None


def fiche_enregistree(key):
    return _load(FICHES, {}).get(key)


def key_from_ref(rfi_ref):
    m = re.search(r"/(\d{3})/(\d+)\s*$", rfi_ref or "")
    return f"{m.group(1)}-{int(m.group(2)):03d}" if m else None


# ------------------------------------------------------------------ remplissage du Word
def _set_runs(p, texts):
    """Remplace le texte des runs de p (même nombre de runs) en gardant leur mise en forme."""
    for r, t in zip(p.runs, texts):
        if t is not None:
            r.text = t


def _box(b):
    return "☒" if b else "☐"


def _date_sig(s):
    m = re.match(r"\s*(\d{1,2})/(\d{1,2})/(\d{4})\s*$", s or "")
    return f"  {int(m.group(1)):02d} / {int(m.group(2)):02d} / {m.group(3)}  " if m else None


def remplir(data, out, modele_path, rfi_ref=None, date_str=None):
    """Produit la fiche Word remplie. rfi_ref / date_str (venant du générateur) passent avant la fiche
    si celle-ci ne les donne pas."""
    d = docx.Document(modele_path)
    P = d.paragraphs
    txt = lambda p: "".join(r.text for r in p.runs)
    find = lambda rx: next((p for p in P if re.search(rx, txt(p))), None)
    ref = (data.get("rfi_ref") or rfi_ref or "").strip()
    date = (data.get("date") or date_str or "").strip()

    p = find(r"FICHE D.INSPECTION")
    if p and p.runs:
        p.runs[-1].text = " " + ref if ref else p.runs[-1].text
    p = find(r"Ouvrage\s*/\s*B")
    if p:
        vals = {"Ouvrage": data.get("ouvrage", ""), "Date": date, "Topographe": data.get("topographe", ""),
                "Inspecteur": data.get("inspecteur", "")}
        runs = p.runs
        for i, r in enumerate(runs[:-1]):
            for k, v in vals.items():
                if r.text.strip().startswith(k) and r.text.strip().endswith(":") and runs[i + 1].text.strip() == "":
                    runs[i + 1].text = " " + v
    for rx, k in ((r"application\s*approuv|approuvé\s*:", "plan_application"), (r"Plan de masse", "plan_masse")):
        p = find(rx) if k != "plan_application" else next((q for q in P if "approuvé" in txt(q)), None)
        if p and data.get(k):
            t = txt(p)
            base = t[:t.index(":") + 1] if ":" in t else t
            _set_runs(p, [base + " " + data[k]] + [""] * (len(p.runs) - 1))
    p = find(r"ITPL")
    if p and data.get("itpl"):
        _set_runs(p, [p.runs[0].text] + [" "] + [data["itpl"]] + [""] * (len(p.runs) - 3))
    p = find(r"Station totale\s*:")
    if p:
        runs = p.runs
        if len(runs) >= 7:
            st = data.get("station", "")
            runs[1].text = ("   " + st + "   ").ljust(29) if st else runs[1].text
            et = data.get("etalonnage")
            runs[3].text = _box(et == "oui")
            runs[5].text = _box(et == "non")
    equip = set(data.get("equipements") or [])
    for p in P:
        t = txt(p).strip()
        if t in EQUIPEMENTS and p.runs:
            p.runs[0].text = f"{_box(t in equip)} " + p.runs[0].text
    p = find(r"Conforme.*Non conforme")
    if p and len(p.runs) >= 5:
        c = data.get("conclusion")
        p.runs[0].text = _box(c == "conforme")
        p.runs[4].text = _box(c == "non_conforme")
        if c == "non_conforme" and data.get("action"):
            p.runs[-1].text = p.runs[-1].text + " : " + data["action"]
    p = find(r"Chef\s*$|Topographe\s*:\s*_")
    if p is None:
        p = next((q for q in P if "Chef" in txt(q) and "Topographe" in txt(q)), None)
    if p:
        runs = p.runs
        sig = [("Topographe : ", data.get("sig_topographe") or data.get("topographe", ""), data.get("date_topographe")),
               ("Inspecteur QA/QC : ", data.get("sig_inspecteur") or data.get("inspecteur", ""), data.get("date_inspecteur")),
               ("Représentant Client / SE : ", data.get("sig_client", ""), data.get("date_client"))]
        # repère les runs « nom » (soulignés ____) et « date » (    /    /   ) dans l'ordre
        noms = [i for i, r in enumerate(runs) if "_" in r.text]
        dates = [i for i, r in enumerate(runs) if re.fullmatch(r"\s*/\s*/\s*", r.text)]
        groupes = []
        for i in noms:  # regroupe les runs ____ consécutifs d'une même ligne
            if groupes and i == groupes[-1][-1] + 1:
                groupes[-1].append(i)
            else:
                groupes.append([i])
        for (lib, nom, dte), g in zip(sig, groupes):
            if nom:
                for j in g:
                    t = runs[j].text
                    head = t[:t.index("_")] if "_" in t else ""
                    tail = t[len(t.rstrip(" ")):] if j == g[-1] else ""
                    runs[j].text = (head + nom + "   " + tail) if j == g[0] else ""
        for (lib, nom, dte), i in zip(sig, dates):
            ds = _date_sig(dte)
            if ds:
                runs[i].text = ds

    # tableau des coordonnées
    pts = [x for x in (data.get("points") or []) if any(str(x.get(k, "")).strip() for k in ("pt", "x", "y", "z"))]
    for t in d.tables:
        if not (t.rows and "Point de Rep" in t.rows[0].cells[0].text):
            continue
        body = list(t.rows[1:])
        if not pts:
            break
        modele_tr = body[0]._tr
        for r in body:
            t._tbl.remove(r._tr)
        for x in pts:
            tr = copy.deepcopy(modele_tr)
            t._tbl.append(tr)
            row = t.rows[-1]
            vals = [x.get("pt", ""), x.get("x", ""), x.get("y", ""), x.get("z", ""),
                    x.get("methode") or "Station totale"]
            for ci, v in enumerate(vals):
                ps = row.cells[ci].paragraphs
                runs = [r for q in ps for r in q.runs]
                if runs:
                    runs[0].text = str(v)
                    for r in runs[1:]:
                        r.text = ""
                elif v:
                    ps[0].add_run(str(v))
            res = row.cells[5].paragraphs[0].runs
            if len(res) >= 6:
                res[0].text = _box(x.get("res") == "C")
                res[5].text = _box(x.get("res") == "NC")
        break
    d.save(out)


def points_de_fiche(path):
    """Points du tableau d'une fiche Word existante (pour les reprendre)."""
    d = docx.Document(path)
    for t in d.tables:
        if t.rows and "Point de Rep" in t.rows[0].cells[0].text:
            out = []
            for r in t.rows[1:]:
                c = [x.text.strip() for x in r.cells]
                if c[1] or c[2]:
                    out.append({"pt": c[0], "x": c[1], "y": c[2], "z": c[3], "methode": c[4] or "Station totale",
                                "res": "C" if c[5].startswith("☒") else ("NC" if "☒" in c[5] else "")})
            return out
    return []


def register(app, load_config, register_entries, file_re, find_files, docx_to_pdf_many):
    try:
        modele(load_config()["dossier_rfi"])  # prépare la copie du modèle pour le générateur
    except Exception:
        pass

    def dossiers_ouvrages(root):
        """code -> dossier de l'ouvrage dans RFI impr (ex. 280 -> « gueritte 280 »)."""
        out = {}
        for f in os.listdir(root) if os.path.isdir(root) else []:
            m = re.search(r"\b(\d{3})\b", f)
            if m and os.path.isdir(os.path.join(root, f)):
                out.setdefault(m.group(1), os.path.join(root, f))
        return out

    def proposition(e, cfg):
        """Pré-remplissage d'une fiche pour un RFI du registre."""
        import fiches
        import guerites
        objet = re.sub(r"^RFI-[^_]*_\s*", "", e["name"]).strip()
        dfl = _load(DEFAUTS, {})
        code = e["code"]
        dos = dossiers_ouvrages(cfg["dossier_rfi"]).get(code)
        ouvrage = ""
        points = []
        if code == "800":
            ouvrage = fiches.ouvrage_800(objet) or "Zone Avant-Poste"
        elif code == guerites.CODE:
            rows, nums = fiches.coord_guerites(objet)
            if not nums and e["num"] is not None:
                # guérites saisies à la main dans la page Guérites (objet « 4 guerites »)
                aff = guerites._load(guerites.AFFECT, {}).get(f"{code}-{e['num']:03d}")
                if aff:
                    rows, nums = fiches.coord_guerites("(" + "-".join(str(n) for n in aff) + ")")
            if nums:
                ouvrage = "Guérite" + ("s " if len(nums) > 1 else " ") + "-".join(f"{n:02d}" for n in nums)
            points = [{"pt": a, "x": b, "y": c, "z": "", "methode": "Station totale", "res": ""} for a, b, c in rows]
        if not ouvrage and dos:
            ouvrage = re.sub(r"\s*\b\d{3}\b\s*", " ", os.path.basename(dos)).strip().capitalize()
        par_code = dfl.get("par_ouvrage", {}).get(code, {})
        return {"rfi_ref": f"      /{e['disc'] or 'GC'}/{code}/{e['num']:03d}" if e["num"] is not None else "",
                "objet": objet, "code": code, "date": e["date"], "ouvrage": ouvrage,
                "topographe": dfl.get("topographe", ""), "inspecteur": dfl.get("inspecteur", ""),
                "station": dfl.get("station", ""), "etalonnage": dfl.get("etalonnage", ""),
                "equipements": dfl.get("equipements", []),
                "plan_application": par_code.get("plan_application", ""), "plan_masse": par_code.get("plan_masse", ""),
                "itpl": par_code.get("itpl", "D-1"), "conclusion": "", "action": "",
                "points": points, "sig_client": dfl.get("sig_client", "")}

    def rfis(cfg):
        found = find_files(cfg["dossier_rfi"], file_re)
        fs = _load(FICHES, {})
        out = []
        for e in register_entries(cfg):
            if not re.search(RX_IMPL, _n(e["name"])) or e["num"] is None:
                continue
            key = f"{e['code']}-{e['num']:03d}"
            f = found.get((e["code"], e["num"]), {"xlsx": [], "pdf": []})
            out.append({"key": key, "code": e["code"], "num": e["num"], "date": e["date"],
                        "objet": re.sub(r"^RFI-[^_]*_\s*", "", e["name"]).strip(),
                        "cree": bool(f["xlsx"] or f["pdf"]), "fiche": key in fs,
                        "modifie": (fs.get(key) or {}).get("_modifie_le")})
        out.sort(key=lambda r: (r["code"], r["num"]), reverse=False)
        return out

    @app.route("/implantation")
    def implantation_page():
        return render_template_string(PAGE)

    @app.route("/api/implantation")
    def api_impl_liste():
        cfg = load_config()
        fs = _load(FICHES, {})
        libres = [{"key": k, "objet": v.get("objet") or v.get("ouvrage") or k, "date": v.get("date", ""),
                   "modifie": v.get("_modifie_le")} for k, v in fs.items() if k.startswith("libre-")]
        return jsonify({"rfis": rfis(cfg), "libres": libres, "modele": modele(cfg["dossier_rfi"]),
                        "equipements": EQUIPEMENTS})

    @app.route("/api/implantation/fiche")
    def api_impl_fiche():
        cfg = load_config()
        key = request.args.get("rfi", "")
        fs = _load(FICHES, {})
        if key in fs:
            return jsonify({"fiche": fs[key], "enregistree": True})
        if key.startswith("libre-") or key == "nouvelle":
            dfl = _load(DEFAUTS, {})
            return jsonify({"fiche": {"rfi_ref": "", "objet": "", "code": "", "date": dt.date.today().strftime("%d/%m/%Y"),
                                      "ouvrage": "", "topographe": dfl.get("topographe", ""),
                                      "inspecteur": dfl.get("inspecteur", ""), "station": dfl.get("station", ""),
                                      "etalonnage": dfl.get("etalonnage", ""), "equipements": dfl.get("equipements", []),
                                      "plan_application": "", "plan_masse": "", "itpl": "D-1", "conclusion": "",
                                      "action": "", "points": [], "sig_client": dfl.get("sig_client", "")},
                            "enregistree": False})
        for e in register_entries(cfg):
            if e["num"] is not None and f"{e['code']}-{e['num']:03d}" == key:
                return jsonify({"fiche": proposition(e, cfg), "enregistree": False})
        return jsonify({"error": "RFI introuvable au registre"}), 404

    @app.route("/api/implantation/fiches-existantes")
    def api_impl_existantes():
        """Fiches topo Word déjà présentes dans le dossier de l'ouvrage (pour reprendre leurs points)."""
        cfg = load_config()
        code = request.args.get("code", "")
        dos = dossiers_ouvrages(cfg["dossier_rfi"]).get(code)
        out = []
        if dos:
            for f in glob.glob(os.path.join(dos, "**", "*.docx"), recursive=True):
                b = os.path.basename(f)
                if b.startswith("~$") or not re.search(r"implantation|topograph|fiche1", _n(b)):
                    continue
                try:
                    n = len(points_de_fiche(f))
                except Exception:
                    continue
                if n:
                    out.append({"path": f, "nom": os.path.relpath(f, dos), "points": n,
                                "le": dt.datetime.fromtimestamp(os.path.getmtime(f)).strftime("%d/%m/%Y")})
        out.sort(key=lambda x: x["le"][6:] + x["le"][3:5] + x["le"][:2], reverse=True)
        return jsonify({"fichiers": out})

    @app.route("/api/implantation/points-fichier")
    def api_impl_points_fichier():
        cfg = load_config()
        path = request.args.get("path", "")
        root = os.path.normcase(os.path.abspath(cfg["dossier_rfi"]))
        if not os.path.normcase(os.path.abspath(path)).startswith(root) or not path.lower().endswith(".docx"):
            return jsonify({"error": "fichier non autorisé"}), 400
        return jsonify({"points": points_de_fiche(path)})

    @app.route("/api/implantation/guerites")
    def api_impl_guerites():
        import fiches
        nums = request.args.get("g", "")
        rows, ns = fiches.coord_guerites(f"({nums})")
        return jsonify({"points": [{"pt": a, "x": b, "y": c, "z": "", "methode": "Station totale", "res": ""}
                                   for a, b, c in rows], "guerites": ns})

    def _valider(d):
        f = {k: d.get(k) for k in ("rfi_ref", "objet", "code", "date", "ouvrage", "topographe", "inspecteur",
                                   "station", "etalonnage", "plan_application", "plan_masse", "itpl", "conclusion",
                                   "action", "sig_topographe", "sig_inspecteur", "sig_client", "date_topographe",
                                   "date_inspecteur", "date_client")}
        f = {k: (str(v).strip() if v is not None else "") for k, v in f.items()}
        f["equipements"] = [x for x in (d.get("equipements") or []) if x in EQUIPEMENTS]
        f["points"] = [{k: str(p.get(k, "")).strip() for k in ("pt", "x", "y", "z", "methode", "res")}
                       for p in (d.get("points") or [])][:400]
        f["points"] = [p for p in f["points"] if p["pt"] or p["x"] or p["y"]]
        for p in f["points"]:
            if p["res"] not in ("", "C", "NC"):
                p["res"] = ""
        if f["etalonnage"] not in ("", "oui", "non"):
            f["etalonnage"] = ""
        if f["conclusion"] not in ("", "conforme", "non_conforme"):
            f["conclusion"] = ""
        return f

    @app.route("/api/implantation/enregistrer", methods=["POST"])
    def api_impl_enregistrer():
        d = request.get_json() or {}
        key = str(d.get("key", ""))
        if key == "nouvelle":
            fs = _load(FICHES, {})
            i = 1
            while f"libre-{i}" in fs:
                i += 1
            key = f"libre-{i}"
        if not re.fullmatch(r"\d{3}-\d{3}|libre-\d+", key):
            return jsonify({"error": "fiche inconnue"}), 400
        f = _valider(d.get("fiche") or {})
        f["_modifie_le"] = dt.datetime.now().strftime("%d/%m/%Y %H:%M")
        f["_modifie_par"] = session.get("user", "")
        with reseau.LOCK:
            fs = _load(FICHES, {})
            fs[key] = f
            _save(FICHES, fs)
            dfl = _load(DEFAUTS, {})
            for k in ("topographe", "inspecteur", "station", "etalonnage", "sig_client"):
                if f.get(k):
                    dfl[k] = f[k]
            dfl["equipements"] = f["equipements"]
            if f.get("code"):
                po = dfl.setdefault("par_ouvrage", {}).setdefault(f["code"], {})
                for k in ("plan_application", "plan_masse", "itpl"):
                    if f.get(k):
                        po[k] = f[k]
            _save(DEFAUTS, dfl)
        auth.log_action("implantation : fiche enregistrée", f"{key} – {len(f['points'])} points")
        return jsonify({"ok": True, "key": key})

    @app.route("/api/implantation/supprimer", methods=["POST"])
    def api_impl_supprimer():
        key = str((request.get_json() or {}).get("key", ""))
        with reseau.LOCK:
            fs = _load(FICHES, {})
            if key not in fs:
                return jsonify({"error": "fiche inconnue"}), 404
            fs.pop(key)
            _save(FICHES, fs)
        auth.log_action("implantation : fiche retirée", key)
        return jsonify({"ok": True})

    @app.route("/api/implantation/document", methods=["POST"])
    def api_impl_document():
        """Word ou PDF de la fiche telle qu'elle est à l'écran (sans l'enregistrer)."""
        cfg = load_config()
        d = request.get_json() or {}
        fmt = d.get("format", "docx")
        m = modele(cfg["dossier_rfi"])
        if not m:
            return jsonify({"error": "modèle introuvable dans RFI impr\\topographe"}), 404
        f = _valider(d.get("fiche") or {})
        os.makedirs(SORTIES, exist_ok=True)
        nom = re.sub(r'[\\/:*?"<>|]+', " ", "Fiche implantation " + (d.get("key") or "") + " " + (f.get("ouvrage") or "")).strip()
        nom = re.sub(r"\s+", " ", nom)[:90]
        out = os.path.join(SORTIES, nom + ".docx")
        remplir(f, out, m)
        if fmt == "pdf":
            pdf = os.path.splitext(out)[0] + ".pdf"
            docx_to_pdf_many([(out, pdf)])
            if not os.path.exists(pdf):
                return jsonify({"error": "conversion PDF impossible (Word)"}), 500
            return send_file(pdf, as_attachment=True, download_name=os.path.basename(pdf))
        return send_file(out, as_attachment=True, download_name=os.path.basename(out))


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Implantation</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1500px;margin:0 auto;padding:20px;display:grid;grid-template-columns:360px minmax(0,1fr);gap:16px;align-items:start}
@media(max-width:1100px){main{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:16px 20px;margin-bottom:16px}
h2{font-size:16px;margin:0 0 10px}h3{font-size:13.5px;margin:18px 0 8px;color:#334}.small{color:var(--mut);font-size:12.5px}
.list{max-height:calc(100vh - 230px);overflow:auto;margin:0 -8px}
.it{padding:8px 10px;border-radius:7px;cursor:pointer;border:1px solid transparent}
.it:hover{background:#f3f6fb}.it.on{background:#eef4ff;border-color:#c9dafb}
.it b{font-size:13px}.it .o{font-size:12.5px;color:#334}
.pill{display:inline-block;border-radius:999px;padding:1px 8px;font-size:11px;white-space:nowrap}
.p-ok{background:#e7f6ee;color:var(--ok)}.p-no{background:#f1f2f4;color:var(--mut)}.p-w{background:#fff4e5;color:var(--warn)}
.f{display:grid;grid-template-columns:repeat(auto-fill,minmax(240px,1fr));gap:10px 14px}
label{display:block;font-size:12px;color:var(--mut);margin-bottom:3px}
input,select,textarea{width:100%;padding:7px 9px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff}
textarea{min-height:70px;font-family:Consolas,monospace;font-size:12.5px}
.chk{display:flex;gap:14px;flex-wrap:wrap}.chk label{display:flex;gap:6px;align-items:center;color:var(--ink);font-size:13px;margin:0}
.chk input{width:auto}
table{width:100%;border-collapse:collapse;font-size:13px}
th{text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:.03em;color:var(--mut);padding:6px 4px;border-bottom:2px solid var(--line)}
td{padding:3px 4px;border-bottom:1px solid var(--line)}td input,td select{padding:5px 6px}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:7px 12px;font:inherit;font-size:13px;font-weight:600;cursor:pointer}
.btn.s{background:#fff;color:var(--acc);border:1px solid #c9dafb}.btn.r{background:#fff;color:var(--err);border:1px solid #f3c0bb}
.bar{display:flex;gap:8px;flex-wrap:wrap;align-items:center}
.sticky{position:sticky;bottom:0;background:#fff;border-top:1px solid var(--line);margin:16px -20px -16px;padding:12px 20px;border-radius:0 0 10px 10px}
.x{color:var(--err);cursor:pointer;font-weight:700;padding:0 6px}
.note{background:#eef4ff;border:1px solid #c9dafb;border-radius:8px;padding:8px 12px;font-size:12.5px;margin-bottom:12px}
</style></head><body>
<header><h1>Implantation topographique — fiches de contrôle</h1><span class="small" style="color:#aab3c5" id="mod"></span><span class="sp"></span>
<button onclick="location.href='/registre'">Registre</button><button onclick="location.href='/'">Générateur RFI</button></header>
<main>
<div class="card"><h2>RFI d'implantation</h2>
 <div class="bar" style="margin-bottom:8px"><input id="q" placeholder="Rechercher (ouvrage, n°, objet)…" oninput="liste()" style="flex:1"><button class="btn s" onclick="ouvrir('nouvelle')">+ Fiche libre</button></div>
 <div class="chk" style="margin-bottom:8px"><label><input type="checkbox" id="fOnly" onchange="liste()"> fiches remplies seulement</label></div>
 <div class="list" id="list"></div></div>
<div class="card" id="form"><h2>Fiche</h2><p class="small">Choisissez un RFI à gauche, ou créez une fiche libre.</p></div>
</main>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const p3=n=>String(n).padStart(3,'0');
let L=null,KEY=null,F=null,MOD=false;
async function load(){L=await api('/api/implantation');$('mod').textContent=L.modele?'modèle : '+L.modele.split('\\').slice(-2).join('\\'):'⚠ modèle introuvable dans RFI impr\\topographe';liste()}
function liste(){
  const q=$('q').value.toLowerCase(),only=$('fOnly').checked;
  const it=[...L.libres.map(l=>({...l,libre:true,fiche:true})),...L.rfis].filter(r=>(!only||r.fiche)&&(!q||(r.key+' '+r.objet).toLowerCase().includes(q)));
  $('list').innerHTML=it.map(r=>`<div class="it ${KEY===r.key?'on':''}" onclick="ouvrir('${r.key}')">
    <div><b>${r.libre?'Fiche libre':'RFI '+esc(r.key)}</b> <span class="small">${esc(r.date||'')}</span>
    ${r.fiche?'<span class="pill p-ok">fiche remplie</span>':'<span class="pill p-no">à remplir</span>'}${!r.libre&&!r.cree?' <span class="pill p-w">RFI pas encore créé</span>':''}</div>
    <div class="o">${esc(r.objet)}</div></div>`).join('')||'<p class="small">Aucun RFI.</p>';
}
async function ouvrir(key){
  if(MOD&&!confirm('Les modifications de la fiche en cours ne sont pas enregistrées. Continuer ?'))return;
  const j=await api('/api/implantation/fiche?rfi='+encodeURIComponent(key));KEY=key;F=j.fiche;F.points=F.points||[];MOD=false;F._enr=j.enregistree;liste();form()}
const V=(k,lab,ph='')=>`<div><label>${lab}</label><input value="${esc(F[k]||'')}" placeholder="${esc(ph)}" oninput="F['${k}']=this.value;MOD=true"></div>`;
function form(){
  const eq=L.equipements.map(e=>`<label><input type="checkbox" ${F.equipements.includes(e)?'checked':''} onchange="tog('${esc(e)}',this.checked)"> ${esc(e)}</label>`).join('');
  $('form').innerHTML=`<h2>${KEY==='nouvelle'?'Nouvelle fiche libre':(KEY.startsWith('libre')?'Fiche libre':'RFI '+esc(KEY))} <span class="small">${esc(F.objet||'')}</span></h2>
  ${F._enr?`<div class="note">Fiche enregistrée${F._modifie_le?' le '+esc(F._modifie_le):''}. ${KEY.startsWith('libre')?'':'Le générateur RFI utilisera cette fiche quand il créera ce RFI.'}</div>`:`<div class="note">Fiche pré-remplie (à vérifier). ${KEY.startsWith('libre')||KEY==='nouvelle'?'':'Enregistrez-la : le générateur RFI la reprendra quand il créera ce RFI.'}</div>`}
  <h3>En-tête</h3><div class="f">${V('rfi_ref','RFI N°','ex. 663/GC/280/001')}${V('ouvrage','Ouvrage / Bâtiment')}${V('date','Date','jj/mm/aaaa')}${V('topographe','Topographe exécutant')}${V('inspecteur','Inspecteur QA/QC')}${KEY==='nouvelle'||KEY.startsWith('libre')?V('objet','Objet (pour la liste)'):''}</div>
  <h3>1. Documents de référence</h3><div class="f">${V('plan_application','Plan d’application approuvé','ex. LGH CQ 800 001')}${V('plan_masse','Plan de masse','ex. LGH GC 800 001')}${V('itpl','ITPL de l’implantation','D-1')}</div>
  <h3>2. Équipements</h3><div class="f">${V('station','Station totale : modèle / ID','ex. TS 06')}
   <div><label>Étalonnage valide</label><select onchange="F.etalonnage=this.value;MOD=true"><option value="">—</option><option value="oui" ${F.etalonnage==='oui'?'selected':''}>Oui</option><option value="non" ${F.etalonnage==='non'?'selected':''}>Non</option></select></div></div>
  <div class="chk" style="margin-top:8px">${eq}</div>
  <h3>3. Tableau des coordonnées <span class="small" id="nbp"></span></h3>
  <div class="bar" style="margin-bottom:8px">
   <button class="btn s" onclick="ajout()">+ Ligne</button>
   <button class="btn s" onclick="$('paste').style.display='block'">Coller depuis Excel</button>
   ${F.code==='280'||KEY==='nouvelle'||KEY.startsWith('libre')?'<button class="btn s" onclick="guer()">Points des guérites…</button>':''}
   ${F.code?'<button class="btn s" onclick="existantes()">Reprendre une fiche du dossier…</button>':''}
   <span class="sp" style="flex:1"></span>
   <button class="btn s" onclick="tous('C')">Tout conforme</button><button class="btn s" onclick="tous('')">Effacer résultats</button><button class="btn r" onclick="if(confirm('Vider le tableau ?')){F.points=[];MOD=true;pts()}">Vider</button></div>
  <div id="paste" style="display:none" class="note">Collez les lignes copiées depuis Excel : <b>Point · X · Y</b> (et Z si besoin), séparés par des tabulations ou des points-virgules.
   <textarea id="pasteT"></textarea><div class="bar" style="margin-top:6px"><button class="btn" onclick="coller(false)">Ajouter</button><button class="btn s" onclick="coller(true)">Remplacer le tableau</button><button class="btn s" onclick="$('paste').style.display='none'">Fermer</button></div></div>
  <div id="exist"></div>
  <div style="overflow:auto"><table><thead><tr><th style="width:24%">Point de repère</th><th>X (m)</th><th>Y (m)</th><th style="width:10%">Z (m)</th><th>Méthode</th><th style="width:90px">Résultat</th><th></th></tr></thead><tbody id="pts"></tbody></table></div>
  <h3>4. Conclusion</h3><div class="chk">
   <label><input type="radio" name="cc" ${F.conclusion===''?'checked':''} onchange="F.conclusion='';MOD=true;form()"> à remplir à la main</label>
   <label><input type="radio" name="cc" ${F.conclusion==='conforme'?'checked':''} onchange="F.conclusion='conforme';MOD=true;form()"> Conforme</label>
   <label><input type="radio" name="cc" ${F.conclusion==='non_conforme'?'checked':''} onchange="F.conclusion='non_conforme';MOD=true;form()"> Non conforme – action corrective requise</label></div>
  ${F.conclusion==='non_conforme'?`<div style="margin-top:8px">${V('action','Action corrective')}</div>`:''}
  <h3>6. Signatures <span class="small">(laisser vide pour signer à la main)</span></h3>
  <div class="f">${V('sig_topographe','Chef topographe',F.topographe||'')}${V('date_topographe','Date','jj/mm/aaaa')}
   ${V('sig_inspecteur','Inspecteur QA/QC',F.inspecteur||'')}${V('date_inspecteur','Date','jj/mm/aaaa')}
   ${V('sig_client','Représentant Client / SE')}${V('date_client','Date','jj/mm/aaaa')}</div>
  <div class="sticky bar"><button class="btn" onclick="enregistrer()">Enregistrer</button><button class="btn s" onclick="doc('docx')">Word</button><button class="btn s" onclick="doc('pdf')">PDF</button>
   ${F._enr?'<button class="btn r" onclick="retirer()">Retirer la fiche</button>':''}<span class="small" id="msg"></span></div>`;
  pts();
}
function tog(e,on){F.equipements=on?[...new Set([...F.equipements,e])]:F.equipements.filter(x=>x!==e);MOD=true}
function pts(){
  $('nbp').textContent=F.points.length?`(${F.points.length} points)`:'';
  $('pts').innerHTML=F.points.map((p,i)=>`<tr>${['pt','x','y','z','methode'].map(k=>`<td><input value="${esc(p[k]||(k==='methode'?'Station totale':''))}" oninput="F.points[${i}]['${k}']=this.value;MOD=true"></td>`).join('')}
   <td><select onchange="F.points[${i}].res=this.value;MOD=true"><option value=""></option><option value="C" ${p.res==='C'?'selected':''}>C</option><option value="NC" ${p.res==='NC'?'selected':''}>NC</option></select></td>
   <td><span class="x" title="Supprimer" onclick="F.points.splice(${i},1);MOD=true;pts()">×</span></td></tr>`).join('')||'<tr><td colspan="7" class="small">Aucun point : le tableau du modèle restera vide (ST1…ST4).</td></tr>';
}
function ajout(){const n=F.points.length+1;F.points.push({pt:'ST'+n,x:'',y:'',z:'',methode:'Station totale',res:''});MOD=true;pts()}
function tous(v){F.points.forEach(p=>p.res=v);MOD=true;pts()}
function coller(rempl){
  const rows=$('pasteT').value.split(/\r?\n/).map(l=>l.split(/\t|;/).map(s=>s.trim())).filter(c=>c.some(x=>x));
  const nv=rows.filter(c=>!/^point/i.test(c[0])).map(c=>{if(c.length===2||(c.length>=2&&/^-?\d+([.,]\d+)?$/.test(c[0])&&/^-?\d+([.,]\d+)?$/.test(c[1])&&c.length<4))c=['',...c];
    return {pt:c[0]||'',x:c[1]||'',y:c[2]||'',z:c[3]||'',methode:'Station totale',res:''}});
  nv.forEach((p,i)=>{if(!p.pt)p.pt=String((rempl?0:F.points.length)+i+1)});
  F.points=rempl?nv:[...F.points,...nv];MOD=true;$('pasteT').value='';$('paste').style.display='none';pts()}
async function guer(){const g=prompt('Numéros des guérites (ex. 05-06-07-08) :',(F.ouvrage.match(/\d{2}(?:-\d{2})*/)||[''])[0]);if(!g)return;
  const j=await api('/api/implantation/guerites?g='+encodeURIComponent(g));if(!j.points.length)return alert('Aucune coordonnée pour ces guérites.');
  const rempl=!F.points.length||confirm(`${j.points.length} points trouvés. Remplacer le tableau ? (Annuler = ajouter à la suite)`);
  F.points=rempl?j.points:[...F.points,...j.points];
  if(!F.ouvrage||/^gu[ée]rite/i.test(F.ouvrage))F.ouvrage='Guérite'+(j.guerites.length>1?'s ':' ')+j.guerites.map(n=>String(n).padStart(2,'0')).join('-');
  MOD=true;form()}
async function existantes(){const j=await api('/api/implantation/fiches-existantes?code='+F.code);
  $('exist').innerHTML=`<div class="note"><b>Fiches topo du dossier de l'ouvrage</b> — cliquez pour reprendre leurs points :
   ${j.fichiers.map((f,i)=>`<div><a href="#" onclick="reprendre(${i});return false">${esc(f.nom)}</a> <span class="small">${f.points} points · ${esc(f.le)}</span></div>`).join('')||'<div class="small">Aucune fiche avec des points.</div>'}
   <div style="margin-top:6px"><button class="btn s" onclick="$('exist').innerHTML=''">Fermer</button></div></div>`;window._EX=j.fichiers}
async function reprendre(i){const f=window._EX[i];const j=await api('/api/implantation/points-fichier?path='+encodeURIComponent(f.path));
  const rempl=!F.points.length||confirm(`${j.points.length} points. Remplacer le tableau ? (Annuler = ajouter à la suite)`);
  F.points=rempl?j.points:[...F.points,...j.points];MOD=true;$('exist').innerHTML='';pts()}
function msg(t,ok=true){$('msg').innerHTML=`<span style="color:${ok?'var(--ok)':'var(--err)'}">${esc(t)}</span>`}
async function enregistrer(){try{const j=await api('/api/implantation/enregistrer',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({key:KEY,fiche:F})});
  MOD=false;KEY=j.key;L=await api('/api/implantation');const k=KEY;await ouvrir(k);msg('Fiche enregistrée.')}catch(e){msg(e.message,false)}}
async function retirer(){if(!confirm('Retirer la fiche enregistrée ? (le générateur reprendra le modèle de l\'ouvrage)'))return;
  await api('/api/implantation/supprimer',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({key:KEY})});MOD=false;L=await api('/api/implantation');await ouvrir(KEY.startsWith('libre')?'nouvelle':KEY)}
async function doc(fmt){msg(fmt==='pdf'?'Conversion en PDF (Word)…':'Préparation…');
  try{const r=await fetch('/api/implantation/document',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({key:KEY,fiche:F,format:fmt})});
   if(!r.ok){const j=await r.json().catch(()=>({}));throw new Error(j.error||r.status)}
   const b=await r.blob(),cd=r.headers.get('Content-Disposition')||'',m=cd.match(/filename\*?=(?:UTF-8'')?"?([^";]+)/i);
   const a=document.createElement('a');a.href=URL.createObjectURL(b);a.download=m?decodeURIComponent(m[1]):'fiche.'+fmt;a.click();msg('Document prêt.')}catch(e){msg(e.message,false)}}
window.addEventListener('beforeunload',e=>{if(MOD){e.preventDefault();e.returnValue=''}});
load();
</script></body></html>"""
