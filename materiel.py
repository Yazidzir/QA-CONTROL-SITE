"""Dossier des RFI de réception matériel.

Ordre du PDF (demandé par l'utilisateur) :
    RFI → permis de travail (zone de stockage) → bon de réception
        → PV de réception (structures porteuses)  ou  fiche(s) technique(s) (câbles, autre matériel)
        → bons de livraison
Pas de fiche de contrôle Word ni de plan pour ces RFI.

- Bons de réception : fichiers Excel « Bon de reception… » préparés à la main (Bureau\\Bon de reception, Bureau…),
  convertis en PDF par Excel.
- Fiches techniques : bibliothèque modeles/fiches_techniques (réutilisables d'une livraison à l'autre).
- PV et bons de livraison : importés à chaque RFI (PDF ou photo/scan JPG/PNG).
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
STAGING = os.path.join(APP_DIR, "pieces_importees")
DESKTOP = os.path.join(os.path.expanduser("~"), "Desktop")
DEFAULT_BONS_DIRS = [os.path.join(DESKTOP, "Bon de reception"), DESKTOP,
                     os.path.join(DESKTOP, "dossier et fiche technique")]
FT_SEED = os.path.join(DESKTOP, "dossier et fiche technique")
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
BON_MODELE_SRC = os.path.join(DESKTOP, "Bon de reception", "Bon de reception structure porteuse galvanisé Avril234.xlsx")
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


# ------------------------------------------------------------------ fichiers importés
def save_upload(fs, kind, keep_ft=False):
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
    return p


def allowed(path, cfg):
    p = os.path.normcase(os.path.abspath(path))
    roots = [STAGING, FT_DIR, cfg["dossier_rfi"]] + bons_dirs(cfg)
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
                        "ft": list_ft(request.args.get("short", "")) if kind == "materiel" else []})

    @app.route("/api/materiel/bon_apercu", methods=["POST"])
    def api_bon_apercu():
        d = request.get_json() or {}
        info = parse_bon(d.get("kind"), d.get("short", ""), d.get("desc", ""))
        info["no"] = next_bon_number(load_config())
        return jsonify(info)

    @app.route("/api/materiel/upload", methods=["POST"])
    def api_materiel_upload():
        f = request.files.get("file")
        kind = request.form.get("kind", "")
        if not f or kind not in ("bon", "pv", "ft", "bl"):
            return jsonify({"error": "Fichier ou type de pièce manquant"}), 400
        try:
            p = save_upload(f, kind, request.form.get("keep") == "1")
        except (ValueError, OSError) as e:
            return jsonify({"error": str(e)}), 400
        return jsonify({"path": p, "name": os.path.basename(p)})
