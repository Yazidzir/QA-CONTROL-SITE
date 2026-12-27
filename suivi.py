"""Livraisons reçues, lues dans les fichiers de suivi du rapport mensuel (Bureau\\RAPPORT MENTUEL …) :
    Celik_Takip_PV_Mis_a_jour.xlsx            structures porteuses galvanisées (date, profil P1-01…, quantité)
    Suivi_Arrivages_Cables_Chantier.xlsx      câbles (touret, BL, mètres, fournisseur)
    Suivi_Conteneurs_Panneaux_Solaires.xlsx   panneaux (lot, conteneur, palettes)
Sert à remplir l'objet, la description et le bon de réception d'un RFI de réception matériel.
Pour les structures, les livraisons déjà reprises dans un RFI sont retrouvées (mêmes pièces, quantités et dates).
"""
import datetime as dt
import glob
import itertools
import os
import re
import unicodedata

import chemins
DESKTOP = os.path.join(os.path.expanduser("~"), "Desktop")
FILES = {"structure": "Celik_Takip_PV*.xlsx", "cable": "Suivi_Arrivages_Cables*.xlsx",
         "panneau": "Suivi_Conteneurs_Panneaux*.xlsx"}
MOIS = {m: i for i, m in enumerate(["janvier", "fevrier", "mars", "avril", "mai", "juin", "juillet", "aout",
                                     "septembre", "octobre", "novembre", "decembre"], 1)}
_cache = {}


def _n(s):
    return unicodedata.normalize("NFKD", str(s or "").lower()).encode("ascii", "ignore").decode()


def find_file(cfg, kind):
    """Fichier de suivi le plus récent : dossier configuré, sinon les dossiers « RAPPORT MENT… » du Bureau."""
    dirs = [cfg["dossier_suivi"]] if cfg.get("dossier_suivi") else \
        [d for d in glob.glob(chemins.donnees("RAPPORT MENT*")) if os.path.isdir(d)] + \
        [d for d in glob.glob(os.path.join(DESKTOP, "RAPPORT MENT*")) if os.path.isdir(d)]  # ancien emplacement
    files = [f for d in dirs for f in glob.glob(os.path.join(d, FILES[kind])) if not os.path.basename(f).startswith("~$")]
    return max(files, key=os.path.getmtime) if files else None


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = _n(v).strip()
    m = re.search(r"(\d{1,2})[/.,-](\d{1,2})[/.,-](\d{4})", s)
    if m:
        try:
            return dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    m = re.search(r"(\d{1,2})\s+([a-z]+)\s+(\d{4})", s)  # « samedi 29 juillet 2026 »
    if m and m.group(2) in MOIS:
        return dt.date(int(m.group(3)), MOIS[m.group(2)], int(m.group(1)))
    return None


def _num(v):
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else v
    s = re.sub(r"[\s ]", "", str(v or "")).replace(",", ".")
    try:
        f = float(s)
        return int(f) if f.is_integer() else f
    except ValueError:
        return None


def _load(path, reader):
    k = (path, os.path.getmtime(path), reader.__name__)  # une entrée par lecteur (livraisons ≠ récapitulatif)
    if k not in _cache:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            _cache[k] = reader(wb)
        finally:
            wb.close()
    return _cache[k]


# ------------------------------------------------------------------ lecture des 3 fichiers
def _read_structures(wb):
    ws = wb.worksheets[0]
    out, head = [], None
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        if head is None:
            if any("code profil" in _n(v) for v in r):
                head = [_n(v) for v in r]
            continue
        col = lambda key: next((j for j, h in enumerate(head) if key in h), None)
        c_date, c_code, c_qty, c_des = col("date"), col("code profil"), col("quantite"), col("designation ambar")
        c_rem = col("remarque")
        d, code, q = to_date(r[c_date]), str(r[c_code] or "").strip().upper(), _num(r[c_qty])
        if not d or not re.fullmatch(r"P\d{1,2}-\d{2}", code) or not q:
            continue
        it = {"id": f"s{i}", "date": d.isoformat(), "code": code, "qty": q, "unit": "U",
              "designation": str(r[c_des] or "").strip(), "fournisseur": ""}
        m = re.search(r"RFI\s*\d{3}-(\d+)(?:\s*-\s*(.+))?", str(r[c_rem] or "")) if c_rem is not None else None
        if m:  # ligne ajoutée par le générateur : « RFI 212-335 - fournisseur »
            it["rfi"] = int(m.group(1))
            it["fournisseur"] = (m.group(2) or "").strip()
        out.append(it)
    return out


def _read_cables(wb):
    out = []
    for ws in wb.worksheets:
        t = _n(ws.title)
        if "tableau de bord" in t or "registre global" in t:
            continue
        fourn, fourniture, head = "", "", None
        for i, r in enumerate(ws.iter_rows(values_only=True)):
            txt = " | ".join(str(v) for v in r if v is not None)
            if not head and "Fournisseur" in txt:
                m = re.search(r"Fournisseur\s*:\s*([^|]+)", txt)
                fourn = m.group(1).strip() if m else fourn
                m = re.search(r"Fourniture\s*:\s*([^|]+)", txt)
                fourniture = m.group(1).strip() if m else fourniture
            h = [_n(v) for v in r]
            if h and h[0].startswith("n") and any("quantit" in x for x in h) and any("date" in x for x in h):
                head = None if any("date mouvement" in x for x in h) else h  # table AMBAR : doublon des tourets
                continue
            if not head or not isinstance(r[0], (int, float)):
                continue
            col = lambda rx: next((j for j, x in enumerate(head) if re.search(rx, x)), None)
            c_des, c_date, c_qty = col("designation"), col("date"), col("quantit")
            c_unit, c_bl, c_tour = col("unite"), col(r"(^|\W)bl(\W|$)|belge|ref\. bon"), col("touret")
            d, q = to_date(r[c_date]), _num(r[c_qty])
            if not d or not q:
                continue
            out.append({"id": f"c{ws.title[:12]}-{i}", "date": d.isoformat(), "code": "", "qty": q,
                        "unit": str(r[c_unit] or "m") if c_unit is not None else "m",
                        "designation": str(r[c_des] or "").strip(), "fournisseur": fourn,
                        "fourniture": fourniture or ws.title,
                        "bl": str(r[c_bl] or "") if c_bl is not None else "",
                        "touret": str(r[c_tour] or "") if c_tour is not None else "", "feuille": ws.title})
    return out


def _read_panneaux(wb):
    ws = next((w for w in wb.worksheets if "global" in _n(w.title)), wb.worksheets[-1])
    out, head = [], None
    for i, r in enumerate(ws.iter_rows(values_only=True)):
        h = [_n(v) for v in r]
        if head is None:
            if any("conteneur" in x for x in h) and any("arrivee" in x for x in h):
                head = h
            continue
        col = lambda key: next((j for j, x in enumerate(head) if key in x), None)
        d = to_date(r[col("arrivee")])
        pal = _num(r[col("palettes")]) if col("palettes") is not None else None
        if not d or not r[col("conteneur")]:
            continue
        out.append({"id": f"p{i}", "date": d.isoformat(), "code": "", "qty": pal or 0, "unit": "palettes",
                    "designation": f"Panneaux solaires ({pal} palettes)", "conteneur": str(r[col("conteneur")]),
                    "lot": str(r[col("lot")] or ""), "bon_doc": str(r[col("doc")] or ""),
                    "retour": (to_date(r[col("retour")]) or "") and to_date(r[col("retour")]).isoformat(),
                    "modules": _num(r[col("modules")]) if col("modules") is not None else None, "fournisseur": ""})
    return out


READERS = {"structure": _read_structures, "cable": _read_cables, "panneau": _read_panneaux}


def livraisons(cfg, kind):
    path = find_file(cfg, kind)
    if not path:
        return None, []
    return path, [dict(x) for x in _load(path, READERS[kind])]


def kind_for(mat_kind, short):
    if mat_kind == "structure":
        return "structure"
    return "panneau" if re.search(r"panneau|module", _n(short)) else "cable"


# ------------------------------------------------------------------ livraisons déjà reprises dans un RFI (structures)
def mark_covered(items, rfis):
    """rfis : [(n° RFI, date, [(code P, quantité)])]. Chaque ligne du RFI est retrouvée comme une somme de
    1 à 4 livraisons du même profil, reçues dans les 30 jours avant le RFI et pas encore attribuées."""
    by_code = {}
    for it in items:
        by_code.setdefault(it["code"], []).append(it)
    tagged = {it["rfi"] for it in items if it.get("rfi")}  # lignes du suivi qui portent déjà leur n° de RFI
    for num, rdate, lines in sorted(rfis, key=lambda x: x[1]):
        if num in tagged:
            continue
        for code, qty in lines:
            cands = [it for it in by_code.get(code, []) if not it.get("rfi")
                     and rdate - dt.timedelta(days=30) <= dt.date.fromisoformat(it["date"]) <= rdate]
            cands.sort(key=lambda it: it["date"], reverse=True)
            cands = cands[:12]
            found = None
            for k in range(1, 5):
                found = next((c for c in itertools.combinations(cands, k) if sum(x["qty"] for x in c) == qty), None)
                if found:
                    break
            for it in found or ():
                it["rfi"] = num
    return items


# ------------------------------------------------------------------ texte du RFI et lignes du bon
def remplir(kind, items):
    items = sorted(items, key=lambda x: x["date"])
    if kind == "structure":
        tot = {}
        for it in items:
            tot[it["code"]] = tot.get(it["code"], 0) + it["qty"]
        codes = sorted(tot, key=lambda c: [int(x) for x in re.findall(r"\d+", c)])
        groups = "-".join(dict.fromkeys(c.split("-")[0] for c in codes))
        short = f"Réception Materiel Structure Porteuse ({groups})"
        desc = short + "\n" + "\n".join(f"-  {c} : {tot[c]} pièces" for c in codes)
        return {"short": short, "desc_long": desc, "bon": None}  # le bon se calcule depuis la description
    if kind == "cable":
        tot = {}
        for it in items:
            k = it["designation"]
            tot.setdefault(k, [0, 0, it["unit"]])
            tot[k][0] += it["qty"]
            tot[k][1] += 1
        fourn = sorted({it["fourniture"] for it in items})
        name = " et ".join(re.sub(r"\s*\(.*?\)", "", f).strip() for f in fourn) if len(fourn) <= 2 else "câbles"
        sup = sorted({it["fournisseur"] for it in items if it["fournisseur"]})
        short = f"Réception materiel {name[:1].lower() + name[1:]}" + (f" {', '.join(sup)}" if sup else "")
        desc = short + "\n" + "\n".join(f"- {k} quantité: {v[0]} {v[2]} ({v[1]} touret{'s' if v[1] > 1 else ''})"
                                         for k, v in tot.items())
        def bl(it):
            b = it.get("bl") or ""
            b = f"BL {b}" if b[:1].isdigit() else b
            return (b + " du " if b else "") + dt.date.fromisoformat(it["date"]).strftime("%d/%m/%Y")
        rows = [[it["designation"], it["qty"], it.get("touret", ""), bl(it)] for it in items]
        unit = items[0]["unit"] if items else "m"
        return {"short": short, "desc_long": desc,
                "bon": {"fourniture": name, "unite": unit, "rows": rows, "hdr": ["N° TOURET", "N° BL / DATE"]}}
    # panneaux
    lots = sorted({re.sub(r"(?i)^lot\s*(\d+).*", lambda m: f"Lot N° {int(m.group(1)):02d}", it["lot"])
                   for it in items if it["lot"]})
    pal = sum(it["qty"] for it in items)
    mods = sum(it.get("modules") or 0 for it in items)
    lot_txt = " et ".join(lots) if lots else ""
    short = f"Réception materiel Panneaux Photovoltaique {lot_txt}".strip()
    desc = (short + "\n" + f"- {len(items)} conteneurs, {pal} palettes" + (f", soit {mods} modules" if mods else ""))
    rows = [[it["designation"], it["qty"], it["conteneur"], dt.date.fromisoformat(it["date"]).strftime("%d/%m/%Y")]
            for it in items]
    return {"short": short, "desc_long": desc,
            "bon": {"fourniture": "Panneaux solaires photovoltaïques", "unite": "palettes", "rows": rows,
                    "hdr": ["N° CONTENEUR", "DATE D'ARRIVÉE"]}}


# ------------------------------------------------------------------ API
def register(app, load_config, scan_rfi_files, register_entries, template_info):
    import materiel
    from flask import jsonify, request
    rfi_cache = {}

    def structure_rfis(cfg):
        """RFI de réception de structures déjà faits : (n°, date du registre, [(P, quantité)])."""
        dates = {(e["code"], e["num"]): e["date"] for e in register_entries(cfg)}
        out = []
        for f in scan_rfi_files(cfg["dossier_rfi"]):
            if f["code"] != "212" or materiel.detect("212", "RM", f["name"].split("_", 1)[-1]) != "structure":
                continue
            d = to_date(dates.get(("212", f["num"]), ""))
            if not d:
                continue
            k = (f["path"], f["mtime"])
            if k not in rfi_cache:
                info = template_info(f["path"])
                rows = materiel.parse_bon("structure", info["short"], info["desc_long"])["rows"]
                rfi_cache[k] = [(re.sub(r"^VP-25-030-|-R20$", "", r[0]), r[1]) for r in rows]
            out.append((f["num"], d, rfi_cache[k]))
        return out

    app.extensions["suivi_structure_rfis"] = structure_rfis  # utilisé par la page « Suivis » (suivis_page.py)

    @app.route("/api/suivi")
    def api_suivi():
        cfg = load_config()
        kind = request.args.get("kind") or kind_for(request.args.get("mat"), request.args.get("short", ""))
        if kind not in READERS:
            return jsonify({"error": "Type inconnu"}), 400
        path, items = livraisons(cfg, kind)
        if kind == "structure":
            mark_covered(items, structure_rfis(cfg))
        items.sort(key=lambda x: x["date"], reverse=True)
        return jsonify({"kind": kind, "fichier": path, "nom": os.path.basename(path) if path else None,
                        "modifie": os.path.getmtime(path) if path else None, "items": items})

    @app.route("/api/suivi/remplir", methods=["POST"])
    def api_suivi_remplir():
        d = request.get_json() or {}
        kind = d.get("kind")
        if kind not in READERS:
            return jsonify({"error": "Type inconnu"}), 400
        ids = set(d.get("ids") or [])
        _, items = livraisons(load_config(), kind)
        sel = [it for it in items if it["id"] in ids]
        if not sel:
            return jsonify({"error": "Aucune livraison choisie"}), 400
        return jsonify(remplir(kind, sel))
