"""Dossier des RFI de réception matériel.

Ordre du PDF (demandé par l'utilisateur) :
    RFI → permis de travail (zone de stockage) → bon de réception
        → PV de réception (structures porteuses)  ou  fiche(s) technique(s) (câbles, autre matériel)
        → bons de livraison
Pas de fiche de contrôle Word ni de plan pour ces RFI.

- Bons de réception : fichiers Excel « Bon de reception… » préparés à la main (Bureau\\Bon de reception, Bureau…),
  convertis en PDF par Excel.
- Fiches techniques : bibliothèque modeles/fiches_techniques (réutilisables d'une livraison à l'autre).
- PV de réception : bibliothèque modeles/pv_reception + PV déjà joints aux anciens RFI, à choisir dans une liste
  (un PV importé est gardé dans la bibliothèque).
- Bons de livraison : importés à chaque RFI (PDF ou photo/scan JPG/PNG).
Les pièces utilisées sont copiées dans <dossier de l'ouvrage>/pieces jointes/<nom du RFI>/.
"""
import datetime as dt
import glob
import os
import re
import shutil
import unicodedata
import uuid

import modeles

APP_DIR = os.path.dirname(os.path.abspath(__file__))
FT_DIR = os.path.join(modeles.DIR, "fiches_techniques")
PV_DIR = os.path.join(modeles.DIR, "pv_reception")  # bibliothèque des PV de réception (réutilisables)
STAGING = os.path.join(APP_DIR, "pieces_importees")
DESKTOP = os.path.join(os.path.expanduser("~"), "Desktop")
import chemins
DEFAULT_BONS_DIRS = [chemins.donnees("Bon de reception"), chemins.donnees("dossier et fiche technique")]
FT_SEED = chemins.donnees("dossier et fiche technique")
ZONE = "champs photovoltaique (zone de stockage)"
PRECAUTIONS = "Chariot élévateur / déchargement"
EXTS = (".pdf", ".jpg", ".jpeg", ".png", ".xlsx")
INVALID = re.compile(r'[\\/:*?"<>|\r\n\t]')


def _n(s):
    return unicodedata.normalize("NFKD", str(s or "").lower()).encode("ascii", "ignore").decode()


def detect(code, disc, short):
    """'structure' (→ PV de réception), 'materiel' (→ fiche technique) ou None si ce n'est pas une réception matériel."""
    t = _n(short)
    if not re.search(r"reception|receptio", t):
        return None
    if re.search(r"coffrage|ferraill|fouille|implantation|compactage|betonnage|decoffrage|remblai|montage|levage", t):
        return None  # travaux, pas une réception de matériel
    is_rm = str(disc or "").upper().replace("P-", "") == "RM"
    if re.search(r"structure|support de montage", t) and (is_rm or "materiel" in t):
        return "structure"
    if is_rm or re.search(r"materiel|\bcables?\b|isolateur|panneau|module|fourniture|redresseur|batterie", t):
        return "materiel"
    return None


# ------------------------------------------------------------------ bons de réception
def bons_dirs(cfg):
    d = cfg.get("dossier_bons")
    return [d] if isinstance(d, str) and d else (d or DEFAULT_BONS_DIRS)


_bon_cache = {}


def _bon_number(path):
    if not path.lower().endswith(".xlsx"):
        return ""
    k = (path, os.path.getmtime(path))
    if k not in _bon_cache:
        _bon_cache[k] = _read_bon_number(path)
    return _bon_cache[k]


def _read_bon_number(path):
    try:
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.worksheets[0]
        for row in ws.iter_rows(min_row=1, max_row=14, max_col=8, values_only=True):
            for v in row:
                m = re.search(r"BON DE R.CEPTION\s*N\s*°?\s*(\d+)", str(v or ""), re.I)
                if m:
                    wb.close()
                    return m.group(1)
        wb.close()
    except Exception:
        pass
    return ""


def list_bons(cfg, num=None):
    out, seen = [], set()
    for d in bons_dirs(cfg):
        for p in glob.glob(os.path.join(d, "Bon*")):
            b = os.path.basename(p)
            if b.startswith("~$") or not b.lower().endswith((".xlsx", ".pdf")) or p in seen:
                continue
            seen.add(p)
            stem = os.path.splitext(b)[0].strip()
            out.append({"path": p, "name": b, "dossier": os.path.basename(d), "mtime": os.path.getmtime(p),
                        "bon": _bon_number(p),
                        "rfi": bool(num) and bool(re.search(rf"(?<!\d)0*{int(num)}$", stem))})
    out.sort(key=lambda x: (not x["rfi"], -x["mtime"]))
    return out


# ------------------------------------------------------------------ bon de réception créé depuis la description
BON_MODELE = os.path.join(modeles.DIR, "bon_reception_modele.xlsx")
BON_MODELE_SRC = chemins.donnees("Bon de reception", "Bon de reception structure porteuse galvanisé Avril234.xlsx")
STRUCT_REF = "VP-25-030-{}-R20"  # P4-01 → VP-25-030-P4-01-R20 (référence des pièces de structure sur les bons)
STRUCT_FOURNITURE = "Support de montage pour paneaux solaire photovoltaique"
_NUM = r"(\d[\d\s.]*\d|\d)"
_UNIT = r"(m[eèé]tres?|ml|m\b|pcs|pi[eèé]ces?|u\b|unit[eé]s?|tonnes?|t\b|kg)"


def _qty(s):
    s = re.sub(r"[\s.]", "", s)
    return int(s) if s.isdigit() else s


def _unit(u):
    u = _n(u)
    if u.startswith("m"):
        return "m"
    if u.startswith("t"):
        return "t"
    if u == "kg":
        return "kg"
    return "U"


def _objet(short):
    s = re.sub(r"(?i)^\s*r[ée]ception\s+(de\s+|du\s+)?(mat[ée]riels?\s+)?", "", short or "").strip(" _-")
    return s[:1].upper() + s[1:] if s else ""


def parse_bon(kind, short, desc):
    """Lignes du bon lues dans la description du RFI → {fourniture, unite, rows: [[désignation, quantité]]}."""
    desc = (desc or "").replace("\r", "")
    if kind == "structure":
        rows = [[STRUCT_REF.format(m.group(1).upper()), _qty(m.group(2))]
                for m in re.finditer(r"\b(P\d{1,2}-\d{2})\s*:\s*" + _NUM + r"\s*pi[eèé]ces?", desc, re.I)]
        rows.sort(key=lambda r: [int(x) for x in re.findall(r"P(\d+)-(\d+)", r[0])[0]])  # P1-01, P2-01… P4-08
        return {"fourniture": STRUCT_FOURNITURE, "unite": "U", "rows": rows}
    rows, unit = [], "U"
    for line in desc.split("\n"):
        m = re.match(r"\s*-\s*(.+?)\s*(?:quantit[ée]\s*:?|:)\s*" + _NUM + r"\s*" + _UNIT, line, re.I)
        if m:
            rows.append([m.group(1).strip(" ,;"), _qty(m.group(2))])
            unit = _unit(m.group(3))
    if not rows:
        m = re.search(r"(?:quantit[ée]\s*:?|[ée]quivalent\s+(?:[aà]\s+)+)\s*" + _NUM + r"\s*" + _UNIT, desc, re.I)
        if m:
            rows = [[_objet(short), _qty(m.group(1))]]
            unit = _unit(m.group(2))
    return {"fourniture": _objet(short), "unite": unit, "rows": rows}


def next_bon_number(cfg):
    nums = [int(b["bon"]) for b in list_bons(cfg) if b["bon"].isdigit()]
    return max(nums, default=0) + 1


def make_bon(cfg, kind, short, desc, date, rfi_num, info=None):
    """Crée l'Excel du bon (modèle = bon 234) dans le 1er dossier des bons. Retourne (chemin, n° de bon)."""
    import copy
    import openpyxl
    from openpyxl.styles import Alignment
    info = info or parse_bon(kind, short, desc)  # info donné : lignes reprises du fichier de suivi
    if not info["rows"]:
        raise ValueError("aucune quantité trouvée dans la description du RFI")
    if not os.path.exists(BON_MODELE):
        shutil.copy2(BON_MODELE_SRC, BON_MODELE)
    no = next_bon_number(cfg)
    wb = openpyxl.load_workbook(BON_MODELE, rich_text=True)
    ws = wb.worksheets[0]
    first, tpl_last, tpl_total = 14, 20, 21  # lignes du modèle : articles 14→20, total 21
    n = len(info["rows"])
    cap = tpl_last - first + 1
    if n < cap:
        ws.delete_rows(first + n, cap - n)
    elif n > cap:
        ws.insert_rows(tpl_total, n - cap)
        for r in range(tpl_total, tpl_total + n - cap):
            ws.row_dimensions[r].height = ws.row_dimensions[tpl_last].height
            for col in range(1, 6):
                src, dst = ws.cell(tpl_last, col), ws.cell(r, col)
                for attr in ("font", "border", "fill", "alignment", "number_format", "protection"):
                    setattr(dst, attr, copy.copy(getattr(src, attr)))
    for i, row in enumerate(info["rows"]):
        des, q = str(row[0]), row[1]
        r = first + i
        ws.cell(r, 1).value, ws.cell(r, 2).value, ws.cell(r, 5).value = i + 1, " " + des, q
        ws.cell(r, 3).value = row[2] if len(row) > 2 and row[2] else None
        ws.cell(r, 4).value = row[3] if len(row) > 3 and row[3] else None
        if len(des) > 30:
            ws.cell(r, 2).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    tot = first + n
    ws.cell(tot, 2).value, ws.cell(tot, 3).value, ws.cell(tot, 4).value = "Total", None, None
    ws.cell(tot, 5).value = f"=SUM(E{first}:E{tot - 1})"
    if info.get("total_d"):  # structures : poids total en colonne D
        ws.cell(tot, 4).value = info.get("total_d_value") or f"=SUM(D{first}:D{tot - 1})"  # total saisi ou somme
        for r in range(first, tot + 1):
            ws.cell(r, 3).number_format = "0.00"
            ws.cell(r, 4).number_format = "#,##0.0"
            if r == tot:
                ws.cell(r, 4).font = copy.copy(ws.cell(tot, 5).font)
    ws["E7"] = "Date:" + date.strftime("%d/%m/%Y")
    ws["A9"] = f"BON DE RÉCEPTION  N° {no}"
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    rt = ws["A10"].value  # « FOURNITURE » en gras souligné, puis le texte normal
    if isinstance(rt, CellRichText) and len(rt) >= 2 and isinstance(rt[1], TextBlock):
        ws["A10"].value = CellRichText(rt[0], TextBlock(rt[1].font, ": " + info["fourniture"]))
    else:
        ws["A10"] = "FOURNITURE: " + info["fourniture"]
    if len(info["fourniture"]) > 70:  # texte long : sur toute la largeur, retour à la ligne
        ws.merge_cells("A10:E10")
        ws["A10"].alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[10].height = 21 * (1 + len(info["fourniture"]) // 85)
    ws["E13"] = f"Quantité({info['unite']}) "
    if info.get("hdr"):  # colonnes C/D (masquées dans le modèle) : touret / conteneur, BL / date
        ws["C13"], ws["D13"] = info["hdr"][0], info["hdr"][1]
        for col, w in (("B", 46), ("C", 20), ("D", 24), ("E", 18)):
            ws.column_dimensions[col].hidden = False
            ws.column_dimensions[col].width = w
    ws.print_area = f"A1:E{tot}"
    out_dir = bons_dirs(cfg)[0]
    os.makedirs(out_dir, exist_ok=True)
    label = "structure porteuse galvanisé" if kind == "structure" else INVALID.sub(" ", info["fourniture"])[:50].strip()
    path = os.path.join(out_dir, f"Bon de reception {label} {rfi_num}.xlsx")
    k = 2
    while os.path.exists(path):
        path = os.path.join(out_dir, f"Bon de reception {label} {rfi_num} ({k}).xlsx")
        k += 1
    wb.save(path)
    return path, no


# ------------------------------------------------------------------ fiches techniques
def seed_library():
    """Au premier lancement : copie les fiches techniques du Bureau dans la bibliothèque."""
    if os.path.isdir(FT_DIR):
        return
    os.makedirs(FT_DIR, exist_ok=True)
    for p in glob.glob(os.path.join(FT_SEED, "*.pdf")):
        if re.search(r"(?i)fiche\s*technique", os.path.basename(p)):
            shutil.copy2(p, FT_DIR)


def list_ft(short=""):
    seed_library()
    words = {w for w in re.findall(r"[a-z0-9]{3,}", _n(short))} - {"reception", "materiel", "fiche", "technique"}
    out = []
    for p in sorted(glob.glob(os.path.join(FT_DIR, "*.pdf"))):
        n = os.path.basename(p)
        score = len(words & set(re.findall(r"[a-z0-9]{3,}", _n(n))))
        out.append({"path": p, "name": n, "score": score})
    out.sort(key=lambda x: (-x["score"], x["name"].lower()))
    return out


# fournisseurs des structures porteuses : nom affiché, motif cherché (texte sans accents, en minuscules)
FOURNISSEURS = [("Nedjma", r"nedj"), ("Comath", r"comath"), ("Metgav", r"metg"), ("Bordj Steel", r"bordj|b ?steel"),
                ("ACG", r"\ba\.? ?c\.? ?g\b"), ("Ozgun Vergo", r"vergo")]
PV_FOURN = os.path.join(PV_DIR, "fournisseurs.json")  # PV de la bibliothèque → fournisseur (lu sur le PV)


def fournisseur_de(text):
    t = _n(text)
    for nom, motif in FOURNISSEURS:
        if re.search(motif, t):
            return nom
    return ""


def _pv_fourn_map():
    try:
        import json
        with open(PV_FOURN, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def _pv_fourn_set(name, fournisseur):
    import json
    m = _pv_fourn_map()
    m[name] = fournisseur
    os.makedirs(PV_DIR, exist_ok=True)
    tmp = PV_FOURN + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(m, f, ensure_ascii=False, indent=1)
    os.replace(tmp, PV_FOURN)


_PV_PREFIX = re.compile(r"^2 PV de reception(?: \d+)? - ", re.I)
_PV_STOP = {"reception", "materiel", "structure", "porteuse", "des", "les", "pour", "pieces", "piece"}


def list_pv(cfg, short=""):
    """Anciens PV de réception : bibliothèque + PV joints aux RFI déjà faits (sans doublon).
    Les PV dont le nom partage un mot de l'objet (fournisseur : Comath, Bordj Steel, Nedjma…) sont en tête."""
    words = {w for w in re.findall(r"[a-z0-9]{3,}", _n(short))} - _PV_STOP
    seen, out = {}, []
    fmap = _pv_fourn_map()
    cands = [(p, "bibliothèque") for p in glob.glob(os.path.join(PV_DIR, "*")) if p.lower().endswith(EXTS[:4])]
    for p in glob.glob(os.path.join(cfg["dossier_rfi"], "*", "pieces jointes", "*", "2 PV de reception*")):
        if p.lower().endswith(EXTS[:4]):
            cands.append((p, os.path.basename(os.path.dirname(p))))
    for p, origine in cands:
        try:
            st = os.stat(p)
        except OSError:
            continue
        name = _PV_PREFIX.sub("", os.path.basename(p))
        key = (name.lower(), st.st_size)
        if key in seen:  # même PV utilisé par plusieurs RFI : une seule ligne, avec le RFI le plus récent
            o = seen[key]
            if origine != "bibliothèque" and o["origine"] != "bibliothèque" and st.st_mtime > o["mtime"]:
                m = re.search(r"RFI-[A-Za-z0-9]+-[A-Za-z-]+-\d{3}-\d{3}", origine)
                o.update(origine=origine, rfi=m.group(0) if m else "", mtime=st.st_mtime)
            continue
        m = re.search(r"RFI-[A-Za-z0-9]+-[A-Za-z-]+-\d{3}-\d{3}", origine)
        fourn = (fmap.get(os.path.basename(p)) if origine == "bibliothèque" else "") or fournisseur_de(name + " " + origine)
        o = {"path": p, "name": name, "origine": origine, "rfi": m.group(0) if m else "", "mtime": st.st_mtime,
             "fournisseur": fourn,
             "score": len(words & set(re.findall(r"[a-z0-9]{3,}", _n(name + " " + origine))))}
        seen[key] = o
        out.append(o)
    out.sort(key=lambda x: (-x["score"], -x["mtime"]))
    return out


# ------------------------------------------------------------------ fichiers importés
def save_upload(fs, kind, keep_ft=False, fournisseur=""):
    name = INVALID.sub(" ", os.path.basename(fs.filename or "")).strip()
    if not name.lower().endswith(EXTS):
        raise ValueError("Formats acceptés : PDF, JPG, PNG (et Excel pour le bon de réception)")
    if name.lower().endswith(".xlsx") and kind != "bon":
        raise ValueError("Seul le bon de réception peut être un fichier Excel")
    d = os.path.join(STAGING, dt.date.today().isoformat(), uuid.uuid4().hex[:8])
    os.makedirs(d, exist_ok=True)
    p = os.path.join(d, name)
    fs.save(p)
    if kind == "ft" and keep_ft and name.lower().endswith(".pdf"):
        os.makedirs(FT_DIR, exist_ok=True)
        dst = os.path.join(FT_DIR, name)
        if not os.path.exists(dst):
            shutil.copy2(p, dst)
            p = dst
    if kind == "pv" and keep_ft:  # PV importé : gardé dans la bibliothèque pour les prochains RFI
        os.makedirs(PV_DIR, exist_ok=True)
        dst = os.path.join(PV_DIR, name)
        if not os.path.exists(dst):
            shutil.copy2(p, dst)
            p = dst
            f = fournisseur_de(fournisseur or "") or fournisseur_de(name)
            if f:
                _pv_fourn_set(name, f)
    return p


def allowed(path, cfg):
    p = os.path.normcase(os.path.abspath(path))
    roots = [STAGING, FT_DIR, PV_DIR, cfg["dossier_rfi"]] + bons_dirs(cfg)
    ok = any(p.startswith(os.path.normcase(os.path.abspath(r)) + os.sep) for r in roots)
    return ok and os.path.isfile(path) and p.endswith(EXTS)


def to_pdf(path, work_dir, xlsx_to_pdf):
    """PDF d'une pièce : Excel → PDF (Excel), image → PDF (Pillow), PDF → tel quel."""
    low = path.lower()
    if low.endswith(".pdf"):
        return path
    os.makedirs(work_dir, exist_ok=True)
    out = os.path.join(work_dir, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    if low.endswith(".xlsx"):
        xlsx_to_pdf(path, out)
        return out
    from PIL import Image, ImageOps
    im = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
    im.save(out, "PDF", resolution=150)
    return out


def build(d, cfg, folder, base, xlsx_to_pdf, rfi=None):
    """Pièces du dossier matériel dans l'ordre : bon, PV ou fiches techniques, bons de livraison.
    d["bon"] == "auto" : le bon est créé depuis la description du RFI (rfi = {kind, short, desc, date, num}).
    Retourne (liste de PDF, notes). Copie les originaux dans <folder>/pieces jointes/<base>/."""
    notes, pdfs = [], []
    if d.get("bon") == "auto":
        try:
            d = {**d, "bon": None}
            path, no = make_bon(cfg, rfi["kind"], rfi["short"], rfi["desc"], rfi["date"], rfi["num"],
                                d.get("bon_info"))
            d["bon"] = path
            notes.append(f"Bon de réception N° {no} créé : {path}")
        except Exception as e:
            notes.append(f"Bon de réception non créé : {e}")
    keep = os.path.join(folder, "pieces jointes", base[:120].rstrip(" ."))
    work = os.path.join(keep, "pdf")
    groups = [("1 Bon de reception", [d["bon"]] if d.get("bon") else []),
              ("2 PV de reception", d.get("pv") or []),
              ("2 Fiche technique", d.get("ft") or []),
              ("3 Bon de livraison", d.get("bl") or [])]
    if not d.get("bon"):
        notes.append("Pas de bon de réception dans le dossier")
    if not d.get("bl"):
        notes.append("Pas de bon de livraison dans le dossier")
    for label, paths in groups:
        for i, p in enumerate(paths, 1):
            if not allowed(p, cfg):
                notes.append(f"{label} ignoré (fichier introuvable) : {os.path.basename(p)}")
                continue
            os.makedirs(keep, exist_ok=True)
            ext = os.path.splitext(p)[1]
            copy = os.path.join(keep, f"{label}{' ' + str(i) if len(paths) > 1 else ''} - "
                                      f"{os.path.splitext(os.path.basename(p))[0][:80]}{ext}")
            if os.path.normcase(copy) != os.path.normcase(p):
                shutil.copy2(p, copy)
            try:
                pdfs.append(to_pdf(copy, work, xlsx_to_pdf))
            except Exception as e:
                notes.append(f"{label} non converti en PDF ({os.path.basename(p)}) : {e}")
    return pdfs, notes


def register(app, load_config):
    from flask import jsonify, request

    @app.route("/api/materiel")
    def api_materiel():
        cfg = load_config()
        kind = detect(request.args.get("code"), request.args.get("disc"), request.args.get("short", ""))
        num = request.args.get("num")
        try:
            num = int(num)
        except (TypeError, ValueError):
            num = None
        return jsonify({"kind": kind, "zone": ZONE, "precautions": PRECAUTIONS,
                        "bons": list_bons(cfg, num) if kind else [],
                        "ft": list_ft(request.args.get("short", "")) if kind == "materiel" else [],
                        "pvs": list_pv(cfg, request.args.get("short", "")) if kind else [],
                        "fournisseurs": [{"nom": n, "re": r} for n, r in FOURNISSEURS]})

    @app.route("/api/materiel/bon_apercu", methods=["POST"])
    def api_bon_apercu():
        d = request.get_json() or {}
        info = parse_bon(d.get("kind"), d.get("short", ""), d.get("desc", ""))
        info["no"] = next_bon_number(load_config())
        return jsonify(info)

    import threading
    _lock = threading.Lock()  # pdfium n'est pas sûr en multi-thread

    @app.route("/materiel/voir")
    def materiel_voir():
        """Ouvre une pièce (PV, bon de livraison…) : PDF affiché page par page en images, photo telle quelle."""
        import html
        import urllib.parse
        from flask import Response
        path = request.args.get("path", "")
        if not allowed(path, load_config()) or path.lower().endswith(".xlsx"):
            return "Fichier introuvable", 404
        q = urllib.parse.quote(path)
        if path.lower().endswith(".pdf"):
            import pypdfium2 as pdfium
            with _lock:
                pdf = pdfium.PdfDocument(path)
                n = len(pdf)
                pdf.close()
            imgs = "".join(f'<img src="/api/materiel/voir_page?path={q}&p={i}" loading="lazy" alt="page {i + 1}">'
                           for i in range(n))
        else:
            n = 1
            imgs = f'<img src="/api/materiel/voir_page?path={q}&p=0" alt="photo">'
        name = html.escape(os.path.basename(path))
        return Response(f"""<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>{name}</title>
<style>body{{margin:0;background:#525659;font-family:Segoe UI,Arial,sans-serif}}
.bar{{position:sticky;top:0;background:#323639;color:#fff;padding:8px 12px;font-size:13px}}
img{{display:block;margin:12px auto;max-width:min(100%,1000px);background:#fff;box-shadow:0 2px 8px #0006}}</style></head>
<body><div class="bar">{name} — {n} page(s)</div>{imgs}</body></html>""", mimetype="text/html")

    @app.route("/api/materiel/voir_page")
    def materiel_voir_page():
        import io
        from flask import send_file
        path = request.args.get("path", "")
        if not allowed(path, load_config()) or path.lower().endswith(".xlsx"):
            return jsonify({"error": "Fichier introuvable"}), 404
        try:
            p = int(request.args.get("p", 0))
        except ValueError:
            p = 0
        if path.lower().endswith(".pdf"):
            import pypdfium2 as pdfium
            with _lock:
                pdf = pdfium.PdfDocument(path)
                try:
                    if not 0 <= p < len(pdf):
                        return jsonify({"error": "Page inexistante"}), 404
                    page = pdf[p]
                    w, h = page.get_size()
                    img = page.render(scale=min(150 / 72, 3000 / max(w, h))).to_pil().convert("RGB")
                finally:
                    pdf.close()
        else:
            from PIL import Image, ImageOps
            img = ImageOps.exif_transpose(Image.open(path)).convert("RGB")
            img.thumbnail((2400, 2400))
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=88)
        buf.seek(0)
        resp = send_file(buf, mimetype="image/jpeg")
        resp.headers["Cache-Control"] = "private, max-age=3600"
        return resp

    @app.route("/api/materiel/upload", methods=["POST"])
    def api_materiel_upload():
        f = request.files.get("file")
        kind = request.form.get("kind", "")
        if not f or kind not in ("bon", "pv", "ft", "bl"):
            return jsonify({"error": "Fichier ou type de pièce manquant"}), 400
        try:
            p = save_upload(f, kind, request.form.get("keep") == "1", request.form.get("fournisseur", ""))
        except (ValueError, OSError) as e:
            return jsonify({"error": str(e)}), 400
        return jsonify({"path": p, "name": os.path.basename(p)})
