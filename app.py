# -*- coding: utf-8 -*-
"""Générateur de RFI — application Flask locale.

Lancer :  python app.py   (ou double-clic sur lancer.bat)
Puis ouvrir http://127.0.0.1:5000
"""
import collections
import datetime as dt
import html
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import webbrowser
import zipfile
from copy import copy

import openpyxl
from openpyxl.styles import PatternFill
from flask import Flask, jsonify, render_template_string, request

import auth
import controle
import declarations
import essais_beton
import essais_compactage
import guerites
import implantation
import menu
import fiches
import champ_pv
import materiel
import modeles
import non_faits
import panneaux
import permis_rfi
import permis_registre
import referentiel
import plans_page
import registre_page
import signes
import suivi
import suivis_page
import structures
import chemins
import reglages
import ptw
import reseau

APP_DIR = os.path.dirname(os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, "config.json")
BACKUP_DIR = os.path.join(APP_DIR, "sauvegardes_registre")

# chemins relatifs au dossier du générateur (voir chemins.py) : le dossier peut être copié ailleurs tel quel
DEFAULT_CONFIG = {
    "dossier_rfi": os.path.join("donnees", "RFI impr"),
    "registre": "registre suivi RFI - copie du 10-12-2026.xlsx",
    "feuille_registre": "RFI_Att",
}
CHEMINS_CONFIG = ("dossier_rfi", "registre", "dossier_ptw", "modele_ptw", "dossier_suivi")

FILE_RE = re.compile(r"RFI-[A-Za-z0-9]+-((?:P-)?[A-Za-z]{2,4})-(\d{3})-(\d{3})", re.I)
INVALID_CHARS = re.compile(r'[\\/:*?"<>|\r\n\t]')

app = Flask(__name__)
auth.register(app)  # toutes les pages demandent une connexion (sauf /login)
EXPORT_DIR = os.path.join(APP_DIR, "controles")


# ---------------------------------------------------------------- config
def load_config():
    cfg = dict(DEFAULT_CONFIG)
    if os.path.exists(CONFIG_PATH):
        with open(CONFIG_PATH, encoding="utf-8") as f:
            cfg.update(json.load(f))
    else:
        save_config(cfg)
    for k in CHEMINS_CONFIG:
        if cfg.get(k):
            cfg[k] = chemins.absolu(cfg[k])
    # fichiers que le navigateur (PC principal ou autre PC du réseau) a le droit d'ouvrir
    reseau.set_roots([cfg["dossier_rfi"], cfg["registre"], cfg.get("dossier_ptw", ptw.DEFAULT_PTW_DIR),
                      modeles.DIR, EXPORT_DIR, os.path.join(APP_DIR, "test"), signes.DIR, essais_beton.DIR, essais_compactage.DIR])
    return cfg


def save_config(cfg):
    cfg = {k: (chemins.relatif(v) if k in CHEMINS_CONFIG and v else v) for k, v in cfg.items()}
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)


# ---------------------------------------------------------------- scan des RFI existants
def scan_rfi_files(root):
    """Retourne la liste des RFI .xlsx trouvés : dicts {path, name, disc, code, num, mtime}."""
    out = []
    for dp, _, files in os.walk(root):
        for f in files:
            if not f.lower().endswith(".xlsx") or f.startswith("~$"):
                continue
            m = FILE_RE.search(f)
            if not m:
                continue
            p = os.path.join(dp, f)
            out.append({
                "path": p, "name": f, "folder": dp,
                "disc": m.group(1).upper(), "code": m.group(2), "num": int(m.group(3)),
                "mtime": os.path.getmtime(p),
            })
    return out


def systems_summary(files):
    by_code = collections.defaultdict(list)
    for f in files:
        by_code[f["code"]].append(f)
    res = []
    for code, items in sorted(by_code.items()):
        folder = collections.Counter(i["folder"] for i in items).most_common(1)[0][0]
        res.append({"code": code, "folder": folder, "label": os.path.basename(folder),
                    "count": len(items), "max_num": max(i["num"] for i in items)})
    return res


# ---------------------------------------------------------------- registre
def register_entries(cfg):
    """Lit l'onglet du registre : liste de dicts {row, disc, code, num, date, name}."""
    path = cfg["registre"]
    if not os.path.exists(path):
        return []
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[cfg["feuille_registre"]]
    out = []
    for i, cells in enumerate(ws.iter_rows(min_row=2, max_col=8), start=2):
        cells = list(cells)
        r = [getattr(c, "value", None) for c in cells] + [None] * (8 - len(cells))
        disc, code, num, date, name = r[2], r[3], r[4], r[5], r[6]
        if code is None and name is None:
            continue
        m = FILE_RE.search(str(name or ""))
        if code is None and m:
            code = m.group(2)
        if not isinstance(num, (int, float)) and m:
            num = int(m.group(3))
        try:
            code = str(int(code))
        except (TypeError, ValueError):
            code = str(code or "").strip()
        out.append({"row": i, "disc": str(disc or "").strip(), "code": code,
                    "num": int(num) if isinstance(num, (int, float)) else None,
                    "date": date.strftime("%d/%m/%Y") if isinstance(date, dt.datetime) else (str(date) if date else ""),
                    "name": str(name or ""),
                    # nom du RFI surligné en rouge au registre = RFI pas encore fait
                    "rouge": any(is_red(c) for c in cells[1:7]),
                    "remarque": str(r[7] or "").strip(),
                    "situation": str(r[0] or "").strip(),
                    "rfi_global": int(r[1]) if isinstance(r[1], (int, float)) else (str(r[1]).strip() if r[1] else "")})
    # 1re feuille « Suivi RFI_ Signé » : les tout premiers RFI (n° général 1 à 32), absents de RFI_Att.
    # Lecture seule : n° de ligne négatif (-n = ligne n de cette feuille), jamais modifiée par le script.
    fs = cfg.get("feuille_signes", "Suivi RFI_ Signé")
    if fs in wb.sheetnames:
        # même RFI sur les deux feuilles = même discipline + ouvrage + n° (P-GC-825-001 ≠ IP-825-001)
        _d = lambda x: str(x or "").upper().replace("-", "").replace(" ", "")
        deja = {(_d(e["disc"]), e["code"], e["num"]) for e in out}
        for i, r in enumerate(wb[fs].iter_rows(min_row=2, max_col=6, values_only=True), start=2):
            r = list(r) + [None] * (6 - len(r))
            g, disc, code, num, date, name = r[:6]
            if code is None and name is None:
                continue
            try:
                code = str(int(code))
            except (TypeError, ValueError):
                code = str(code or "").strip()
            num = int(num) if isinstance(num, (int, float)) else None
            if (_d(disc), code, num) in deja:
                continue
            out.append({"row": -i, "disc": str(disc or "").strip(), "code": code, "num": num,
                        "date": date.strftime("%d/%m/%Y") if isinstance(date, dt.datetime) else (str(date) if date else ""),
                        "name": str(name or ""), "rouge": False, "remarque": "", "situation": "",
                        "rfi_global": int(g) if isinstance(g, (int, float)) else (str(g).strip() if g else ""),
                        "feuille": fs})
    wb.close()
    return out


def is_red(cell):
    """Remplissage rouge (FF0000, C00000…) : c'est ainsi que le registre marque un RFI non fait."""
    f = getattr(cell, "fill", None)
    if f is None or f.fill_type != "solid" or f.fgColor is None or f.fgColor.type != "rgb":
        return False
    rgb = str(f.fgColor.rgb)[-6:]
    try:
        r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
    except ValueError:
        return False
    return r >= 0xC0 and g <= 0x60 and b <= 0x60


def unred_row(ws, row):
    """Enlève le rouge d'une ligne : reprend le remplissage d'une cellule non rouge de la ligne."""
    base = next((ws.cell(row, c).fill for c in (6, 5, 4, 3, 2) if not is_red(ws.cell(row, c))), None)
    for col in range(1, 9):
        cell = ws.cell(row, col)
        if is_red(cell):
            cell.fill = copy(base) if base is not None else PatternFill(fill_type=None)


def backup_register(path):
    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    dest = os.path.join(BACKUP_DIR, f"registre_{stamp}.xlsx")
    shutil.copy2(path, dest)
    for old in sorted(f for f in os.listdir(BACKUP_DIR) if f.startswith("registre_"))[:-30]:
        os.remove(os.path.join(BACKUP_DIR, old))
    return dest


def delete_register_row(cfg, row, old_name):
    """Supprime la ligne `row` du registre (les lignes suivantes remontent d'un cran).
    Vérifie d'abord que la ligne contient toujours le même RFI. Sauvegarde le registre avant :
    la copie de la suppression est gardée à part (pas effacée par la rotation des 30 sauvegardes).
    Renvoie (contenu de la ligne supprimée, chemin de la sauvegarde)."""
    if int(row) <= 0:
        raise RuntimeError("Ligne de la feuille « Suivi RFI_ Signé » : à supprimer directement dans Excel.")
    path = cfg["registre"]
    with _reg_lock:
        if is_locked(path):
            raise RuntimeError("Le registre est ouvert dans Excel : fermez-le puis réessayez.")
        wb = openpyxl.load_workbook(path)
        ws = wb[cfg["feuille_registre"]]
        if row < 2 or row > ws.max_row or str(ws.cell(row, 7).value or "") != old_name:
            wb.close()
            raise RuntimeError("Le registre a changé depuis l'affichage de la page : actualisez puis recommencez.")
        show = lambda v: v.strftime("%d/%m/%Y") if isinstance(v, dt.datetime) else ("" if v is None else str(v))
        cols = {"situation": 1, "rfi_global": 2, "disc": 3, "code": 4, "num": 5, "date": 6, "name": 7, "remarque": 8}
        vals = {k: show(ws.cell(row, c).value) for k, c in cols.items()}
        vals["non_fait"] = any(is_red(ws.cell(row, c)) for c in range(2, 8))
        os.makedirs(os.path.join(BACKUP_DIR, "suppressions"), exist_ok=True)
        stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
        saved = os.path.join(BACKUP_DIR, "suppressions", f"registre_avant_suppression_ligne{row}_{stamp}.xlsx")
        shutil.copy2(path, saved)
        ws.delete_rows(row, 1)
        ref = ws.auto_filter.ref
        m = re.fullmatch(r"([A-Z]+)(\d+):([A-Z]+)(\d+)", ref or "")
        if m and int(m.group(4)) >= row:
            ws.auto_filter.ref = f"{m.group(1)}{m.group(2)}:{m.group(3)}{int(m.group(4)) - 1}"
        wb.save(path)
        return vals, saved


def mark_register_done(cfg, row, name):
    """Marque la ligne `row` du registre comme faite (enlève le rouge). Vérifie que c'est bien le même RFI."""
    if int(row) <= 0:
        raise RuntimeError("Ligne de la feuille « Suivi RFI_ Signé » : à modifier directement dans Excel.")
    path = cfg["registre"]
    if is_locked(path):
        raise RuntimeError("Le registre est ouvert dans Excel : fermez-le puis réessayez.")
    wb = openpyxl.load_workbook(path)
    ws = wb[cfg["feuille_registre"]]
    if str(ws.cell(row, 7).value or "") != name:
        wb.close()
        raise RuntimeError("Le registre a changé depuis l'affichage de la liste : actualisez la page.")
    backup_register(path)
    unred_row(ws, row)
    wb.save(path)


_reg_lock = threading.Lock()
RED_FILL = PatternFill(fill_type="solid", fgColor="FFFF0000")


def edit_register_row(cfg, row, old_name, vals):
    """Modifie la ligne `row` du registre (colonnes A-H + rouge « non fait »).
    Vérifie d'abord que la ligne contient toujours le même RFI. Renvoie {colonne: [ancien, nouveau]}."""
    if int(row) <= 0:
        raise RuntimeError("Ligne de la feuille « Suivi RFI_ Signé » : à modifier directement dans Excel.")
    path = cfg["registre"]
    with _reg_lock:
        if is_locked(path):
            raise RuntimeError("Le registre est ouvert dans Excel : fermez-le puis réessayez.")
        wb = openpyxl.load_workbook(path)
        ws = wb[cfg["feuille_registre"]]
        if row < 2 or row > ws.max_row or str(ws.cell(row, 7).value or "") != old_name:
            wb.close()
            raise RuntimeError("Le registre a changé depuis l'affichage de la page : actualisez puis recommencez.")
        cols = {"situation": 1, "rfi_global": 2, "disc": 3, "code": 4, "num": 5, "date": 6, "name": 7, "remarque": 8}
        show = lambda v: v.strftime("%d/%m/%Y") if isinstance(v, dt.datetime) else ("" if v is None else str(v))
        changes = {}
        for k, col in cols.items():
            if k not in vals:
                continue
            cell = ws.cell(row, col)
            if show(cell.value).strip() != show(vals[k]).strip():
                changes[k] = [show(cell.value), show(vals[k])]
                cell.value = vals[k]
        rouge = any(is_red(ws.cell(row, c)) for c in range(2, 8))
        if "rouge" in vals and bool(vals["rouge"]) != rouge:
            if vals["rouge"]:
                ws.cell(row, 7).fill = copy(RED_FILL)
            else:
                unred_row(ws, row)
            changes["statut"] = ["non fait" if rouge else "fait", "non fait" if vals["rouge"] else "fait"]
        if not changes:
            wb.close()
            return {}
        backup_register(path)
        wb.save(path)
        return changes


def is_locked(path):
    lock = os.path.join(os.path.dirname(path), "~$" + os.path.basename(path))
    if os.path.exists(lock):
        return True
    try:
        fd = os.open(path, os.O_RDWR)
        os.close(fd)
        return False
    except PermissionError:
        return True


def append_to_register(cfg, disc, code, num, date, name):
    path = cfg["registre"]
    if is_locked(path):
        raise RuntimeError("Le registre est ouvert dans Excel : fermez-le puis réessayez "
                           "(le RFI a bien été créé, seule la ligne du registre manque).")
    backup_register(path)

    wb = openpyxl.load_workbook(path)
    ws = wb[cfg["feuille_registre"]]
    last = 1
    for row in ws.iter_rows(min_row=2, min_col=3, max_col=7):
        if any(c.value not in (None, "") for c in row):
            last = row[0].row
    new = last + 1
    globals_ = [int(c.value) for (c,) in ws.iter_rows(min_row=2, max_row=last, min_col=2, max_col=2)
                if isinstance(c.value, (int, float)) or str(c.value or "").strip().isdigit()]
    for col in range(1, 9):
        src, dst = ws.cell(last, col), ws.cell(new, col)
        if src.has_style:
            dst._style = copy(src._style)
    unred_row(ws, new)  # le RFI vient d'être créé : ne pas reprendre le rouge « non fait » de la ligne copiée
    ws.cell(new, 2, max(globals_, default=0) + 1)  # N° RFI global : le plus grand + 1
    ws.cell(new, 3, disc)
    ws.cell(new, 4, int(code))
    ws.cell(new, 5, int(num))
    ws.cell(new, 6, dt.datetime.combine(date, dt.time()))
    ws.cell(new, 7, name)
    if ws.auto_filter.ref:
        m = re.match(r"([A-Z]+\d+):([A-Z]+)(\d+)", ws.auto_filter.ref)
        if m and int(m.group(3)) < new:
            ws.auto_filter.ref = f"{m.group(1)}:{m.group(2)}{new}"
    wb.save(path)
    return new


def register_global(cfg, row):
    if int(row) <= 0:
        return None
    try:
        wb = openpyxl.load_workbook(cfg["registre"], read_only=True)
        v = wb[cfg["feuille_registre"]].cell(row, 2).value
        wb.close()
        return v
    except Exception:
        return "?"


# ---------------------------------------------------------------- lecture / écriture XML du RFI
CELL_RE = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)


def col_idx(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letter(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def si_text(si_xml):
    return html.unescape("".join(re.findall(r"<t(?:\s[^>]*)?>(.*?)</t>", si_xml, re.S)))


def first_sheet_name(z):
    sheets = sorted(n for n in z.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
    return sheets[0]


def read_cells(z):
    sheet = z.read(first_sheet_name(z)).decode("utf-8")
    shared = []
    if "xl/sharedStrings.xml" in z.namelist():
        shared = [si_text(x) for x in re.findall(r"<si>(.*?)</si>", z.read("xl/sharedStrings.xml").decode("utf-8"), re.S)]
    cells = {}
    for m in CELL_RE.finditer(sheet):
        col, row, attrs, inner = m.group(1), int(m.group(2)), m.group(3), m.group(4) or ""
        is_formula = "<f" in inner
        v = re.search(r"<v>(.*?)</v>", inner, re.S)
        if 't="s"' in attrs and v:
            text = shared[int(v.group(1))]
        elif 't="inlineStr"' in attrs:
            text = si_text(inner)
        elif v:
            text = html.unescape(v.group(1))
        else:
            text = None
        cells[(col, row)] = {"text": text, "formula": is_formula}
    return sheet, cells


def find(cells, prefix, max_row=999):
    for (col, row), c in sorted(cells.items(), key=lambda kv: (kv[0][1], col_idx(kv[0][0]))):
        t = (c["text"] or "").strip()
        if not c["formula"] and row <= max_row and t.upper().startswith(prefix.upper()):
            return col, row
    return None


def locate_fields(cells):
    """Repère les cellules à modifier en se basant sur leur texte (les mises en page varient)."""
    f = {}
    f["rfi_no"] = find(cells, "RFI N", 20)
    f["demande"] = find(cells, "DEMANDE D", 20)
    f["application"] = find(cells, "Application N", 20)
    date_lbl = find(cells, "Date", 15)
    if date_lbl:
        f["date"] = (col_letter(col_idx(date_lbl[0]) + 1), date_lbl[1])
        if not f["application"]:
            # modèle sans « Application N° » (ex. guérites 280) : case vide au-dessus de la date
            for r in range(date_lbl[1] - 1, max(date_lbl[1] - 4, 0), -1):
                c = cells.get((date_lbl[0], r))
                # case réservée remplie d'espaces (les cellules vides d'une fusion sont ignorées)
                if c and not c["formula"] and c["text"] and not c["text"].strip():
                    f["application"] = (date_lbl[0], r)
                    break
    lbl = find(cells, "Descr")
    if lbl:
        for r in range(lbl[1] + 1, lbl[1] + 4):
            c = cells.get(("A", r))
            if c and c["text"] and c["text"].strip() and not c["formula"]:
                f["desc_long"] = ("A", r)
                break
    f["dessin"] = find(cells, "Dessin")
    pj = find(cells, "Pieces Jointes") or find(cells, "Pièces Jointes")
    if pj:
        f["pj"] = ("D", pj[1])
    f["emplacement"] = find(cells, "Emplacement")
    f["plan"] = find(cells, "N° du Plan")
    return {k: v for k, v in f.items() if v}


PLAN_NO_RE = re.compile(r"LGH[\s-]*GC[\s-]*(\d{3})[\s-]*(\d{3})", re.I)


def corriger_refs_plans(values, code, plans, notes):
    """« Dessin » et « N° du plan » repris d'un modèle d'un autre ouvrage (ex. 250 002 / 410 006 dans les guérites 280) :
    on les remplace par les n° des plans réellement joints."""
    joints = []
    for p in plans or []:
        m = PLAN_NO_RE.search(os.path.basename(p))
        if m:
            titre = os.path.splitext(os.path.basename(p))[0].split(" - ", 1)
            joints.append((f"LGH GC {m.group(1)} {m.group(2)}", titre[1].strip() if len(titre) > 1 else ""))
    if not joints:
        return
    nums = [n for n, _ in joints]
    if not (values.get("application") or "").strip():
        values["application"] = "Application N° : " + " ; ".join(f"{t} {n}".strip() for n, t in joints)
    for k in ("dessin", "plan"):
        refs = PLAN_NO_RE.findall(values.get(k) or "")
        if not refs or any(a == code for a, _ in refs):
            continue  # vide, ou déjà un plan de cet ouvrage : on n'y touche pas
        if k == "dessin":
            values[k] = "Dessin (DWG): " + " / ".join(nums)
        else:
            values[k] = "N° du Plan (DWG N°) : " + " ; ".join(f"{t} {n}".strip() for n, t in joints)
        notes.append(f"{'Dessin' if k == 'dessin' else 'N° du plan'} corrigé : le modèle citait "
                     + ", ".join(f"LGH GC {a} {b}" for a, b in refs) + " (autre ouvrage) → " + " / ".join(nums))


def template_info(path):
    with zipfile.ZipFile(path) as z:
        _, cells = read_cells(z)
    loc = locate_fields(cells)
    get = lambda k: (cells.get(loc[k], {}).get("text") or "") if k in loc else ""
    demande = get("demande")
    short = demande.split(":", 1)[1].strip() if ":" in demande else demande
    pj = get("pj").strip()
    m = FILE_RE.search(os.path.basename(path))
    return {
        "path": path,
        "disc": m.group(1).upper() if m else "GC",
        "rfi_no": get("rfi_no"),
        "short": short,
        "application": get("application"),
        "desc_long": get("desc_long"),
        "dessin": get("dessin"),
        "emplacement": get("emplacement"),
        "plan": get("plan"),
        "pj": pj if pj.isdigit() else "",
        "found": sorted(loc.keys()),
    }


def xml_text(s):
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    s = "".join(ch for ch in s if ch in "\n\t" or ord(ch) >= 32)
    return html.escape(s, quote=False)


def set_cell(sheet, col, row, value):
    """Remplace (ou insère) la cellule col+row ; conserve le style d'origine."""
    ref = f"{col}{row}"
    pat = re.compile(r'<c r="' + ref + r'"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
    m = pat.search(sheet)
    style = ""
    if m:
        s = re.search(r'\ss="(\d+)"', m.group(1))
        style = f' s="{s.group(1)}"' if s else ""
    if isinstance(value, (int, float)):
        new = f'<c r="{ref}"{style}><v>{value}</v></c>'
    else:
        new = f'<c r="{ref}"{style} t="inlineStr"><is><t xml:space="preserve">{xml_text(value)}</t></is></c>'
    if m:
        return sheet[:m.start()] + new + sheet[m.end():]
    rm = re.search(r'<row r="' + str(row) + r'"[^>]*?(?:/>|>(.*?)</row>)', sheet, re.S)
    if not rm:
        return sheet
    if rm.group(0).endswith("/>"):
        tag = rm.group(0)[:-2] + ">"
        return sheet[:rm.start()] + tag + new + "</row>" + sheet[rm.end():]
    inner_start = rm.start(1)
    for cm in CELL_RE.finditer(rm.group(1)):
        if col_idx(cm.group(1)) > col_idx(col):
            pos = inner_start + cm.start()
            return sheet[:pos] + new + sheet[pos:]
    pos = rm.end(1)
    return sheet[:pos] + new + sheet[pos:]


def update_cached_formulas(sheet, old, new):
    """Met à jour la valeur affichée des formules qui recopient un champ modifié (ex. =A7)."""
    if not old:
        return sheet
    old_x = xml_text(old)

    def repl(m):
        inner = m.group(0)
        if "<f" in inner and f"<v>{old_x}</v>" in inner:
            return inner.replace(f"<v>{old_x}</v>", f"<v>{xml_text(new)}</v>")
        return inner
    return re.sub(r'<c r="[A-Z]+\d+"[^>]*?t="str"[^>]*>.*?</c>', repl, sheet, flags=re.S)


MARGE_PAGE = 0.5 / 2.54  # 0,5 cm (Excel enregistre en pouces) sur les 4 côtés du RFI


def fit_two_pages(sheet):
    """Mise en page du RFI : toujours ajustée à la largeur, marges de 0,5 cm sur les 4 côtés. Selon l'écran ou
    l'imprimante, Excel fait des lignes jusqu'à 12 % plus hautes : xlsx_to_pdf(two_pages=True) réduit alors l'échelle."""
    if 'fitToPage="1"' not in sheet:
        tag = '<pageSetUpPr fitToPage="1"/>'
        if "<pageSetUpPr" in sheet:
            sheet = re.sub(r"<pageSetUpPr\b", '<pageSetUpPr fitToPage="1"', sheet, count=1)
        elif re.search(r"<sheetPr[^>]*/>", sheet):
            sheet = re.sub(r"<sheetPr([^>]*)/>", rf"<sheetPr\1>{tag}</sheetPr>", sheet, count=1)
        elif "</sheetPr>" in sheet:
            sheet = sheet.replace("</sheetPr>", tag + "</sheetPr>", 1)
        else:
            sheet = re.sub(r"(<worksheet\b[^>]*>)", rf"\1<sheetPr>{tag}</sheetPr>", sheet, count=1)

    m = f"{MARGE_PAGE:.8f}"
    return re.sub(r"<pageMargins[^>]*/>", f'<pageMargins left="{m}" right="{m}" top="{m}" bottom="{m}" header="0" footer="0"/>',
                  sheet, count=1)


def generate_rfi(template_path, out_path, values):
    with zipfile.ZipFile(template_path) as z:
        sheet_name = first_sheet_name(z)
        sheet, cells = read_cells(z)
        loc = locate_fields(cells)
        for key, val in values.items():
            if key not in loc or val is None:
                continue
            col, row = loc[key]
            old = cells.get((col, row), {}).get("text") or ""
            if key == "pj":
                if str(val).strip().isdigit():
                    sheet = set_cell(sheet, col, row, int(val))
                continue
            if val == old:
                continue
            sheet = set_cell(sheet, col, row, val)
            sheet = update_cached_formulas(sheet, old, val)
        sheet = fit_two_pages(sheet)
        wbxml = z.read("xl/workbook.xml").decode("utf-8")
        if "<calcPr" in wbxml:
            if "fullCalcOnLoad" not in wbxml:
                wbxml = wbxml.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1)
        else:
            wbxml = wbxml.replace("</workbook>", '<calcPr fullCalcOnLoad="1"/></workbook>')
        # fichier temporaire : le modèle peut être le fichier de sortie lui-même (« Recréer » un RFI existant)
        tmp_path = out_path + ".tmp"
        with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as out:
            for item in z.infolist():
                if item.filename == sheet_name:
                    out.writestr(item, sheet.encode("utf-8"))
                elif item.filename == "xl/workbook.xml":
                    out.writestr(item, wbxml.encode("utf-8"))
                else:
                    out.writestr(item, z.read(item.filename))
    os.replace(tmp_path, out_path)
    return loc


# ---------------------------------------------------------------- routes
def under_root(path, cfg):
    p = os.path.normcase(os.path.abspath(path))
    return any(p.startswith(os.path.normcase(os.path.abspath(r)) + os.sep) for r in (cfg["dossier_rfi"], modeles.DIR))


SUFFIXE = "de la centrale de production d’électricité photovoltaïque de 316,80 MW à Hassi Delaa, Wilaya de Laghouat"


def with_suffix(desc):
    """Description longue : toujours terminée par « de la centrale … Wilaya de Laghouat » (jamais en double).
    Une liste placée dessous (lignes « - P4-01 : 700 pièces », « Pour un total de … ») est gardée telle quelle."""
    desc = (desc or "").replace("\r", "")
    m = re.search(r"\n\s*(?:-\s*\S|pour un total)", desc, re.I)
    if m:
        tail = "\n".join(line.rstrip() for line in desc[m.start():].strip("\n").split("\n"))
        return with_suffix(desc[:m.start()]) + "\n" + tail
    d = " ".join(desc.split())
    m = re.search(r"\s*(de la )?centrale de production.*$", d, re.I)
    if m and "laghouat" in fiches._n(m.group(0)):
        d = d[:m.start()]
    d = d.rstrip(" ,.;")
    return f"{d} {SUFFIXE}" if d else SUFFIXE


@app.route("/")
def index():
    return render_template_string(PAGE)


@app.route("/api/config", methods=["GET", "POST"])
def api_config():
    cfg = load_config()
    if request.method == "POST":
        if not reseau.is_local():
            return jsonify({"error": "Les paramètres ne se changent que sur le PC principal."}), 403
        data = request.get_json()
        for k in ("dossier_rfi", "registre", "feuille_registre"):
            if data.get(k):
                cfg[k] = data[k].strip().strip('"')
        save_config(cfg)
    return jsonify({**cfg, "registre_existe": os.path.exists(cfg["registre"]),
                    "dossier_existe": os.path.isdir(cfg["dossier_rfi"]), "local": reseau.is_local(),
                    "adresses": [f"http://{ip}:{cfg.get('port', 5000)}" for ip in reseau.lan_ips()]
                    if cfg.get("acces_reseau", True) else []})


@app.route("/api/systems")
def api_systems():
    cfg = load_config()
    files = scan_rfi_files(cfg["dossier_rfi"])
    reg = register_entries(cfg)
    reg_max = collections.defaultdict(int)
    for e in reg:
        if e["num"]:
            reg_max[e["code"]] = max(reg_max[e["code"]], e["num"])
    systems = systems_summary(files)
    for s in systems:
        s["reg_max"] = reg_max.get(s["code"], 0)
        s["next"] = max(s["max_num"], s["reg_max"]) + 1
    return jsonify(systems)


@app.route("/api/system/<code>")
def api_system(code):
    cfg = load_config()
    files = [f for f in scan_rfi_files(cfg["dossier_rfi"]) if f["code"] == code]
    files.sort(key=lambda f: f["mtime"], reverse=True)
    reg = [e for e in register_entries(cfg) if e["code"] == code]
    folder = collections.Counter(f["folder"] for f in files).most_common(1)[0][0] if files else cfg["dossier_rfi"]
    file_max = max((f["num"] for f in files), default=0)
    reg_max = max((e["num"] or 0 for e in reg), default=0)
    return jsonify({
        "code": code, "folder": folder, "file_max": file_max, "reg_max": reg_max,
        "next": max(file_max, reg_max) + 1,
        "templates": [{"path": p, "name": os.path.splitext(os.path.basename(p))[0], "model": True}
                      for p in modeles.rfi_models(code)] +
                     [{"path": f["path"], "name": f["name"],
                       "date": dt.datetime.fromtimestamp(f["mtime"]).strftime("%d/%m/%Y")} for f in files[:60]],
        "registre": reg[-12:][::-1],
        "non_faits": [e["num"] for e in reg if e["rouge"] and e["num"]],
    })


@app.route("/api/template")
def api_template():
    cfg = load_config()
    path = request.args.get("path", "")
    if not under_root(path, cfg) or not os.path.exists(path):
        return jsonify({"error": "Modèle introuvable"}), 404
    try:
        return jsonify(template_info(path))
    except Exception as e:
        return jsonify({"error": f"Lecture du modèle impossible : {e}"}), 500


@app.route("/api/generate", methods=["POST"])
def api_generate():
    # une seule génération à la fois (Excel/Word, registre et numéros partagés entre tous les utilisateurs)
    with reseau.LOCK:
        return _generate()


def _generate():
    cfg = load_config()
    d = request.get_json()
    tpl = d.get("template", "")
    if not under_root(tpl, cfg) or not os.path.exists(tpl):
        return jsonify({"error": "Modèle introuvable"}), 400
    try:
        code = f"{int(d['code']):03d}"
        num = int(d["num"])
        date = dt.datetime.strptime(d["date"], "%Y-%m-%d").date()
    except (KeyError, ValueError):
        return jsonify({"error": "Code système, numéro ou date invalide"}), 400
    disc = (d.get("disc") or "GC").strip().upper()
    short = (d.get("short") or "").strip()
    if not short:
        return jsonify({"error": "La description est obligatoire"}), 400
    if (code == "280" and not d.get("sans_massif") and re.search(r"radier", short, re.I)
            and not re.search(r"massif", short, re.I)):
        # guérites : le radier et les massifs M1 des mêmes guérites sont réceptionnés dans le même RFI
        short = re.sub(r"(radiers?)", r"\1 et massifs M1", short, count=1, flags=re.I)
    folder = d.get("folder") or os.path.dirname(tpl)
    if not os.path.isdir(folder):
        return jsonify({"error": f"Dossier de sortie introuvable : {folder}"}), 400
    root = os.path.normcase(os.path.abspath(cfg["dossier_rfi"]))
    if os.path.normcase(os.path.abspath(folder)).startswith(os.path.normcase(modeles.DIR)):
        return jsonify({"error": "Le dossier de sortie doit être un dossier d'ouvrage (pas le dossier des modèles)."}), 400
    if not reseau.is_local() and not (os.path.normcase(os.path.abspath(folder)) + os.sep).startswith(root + os.sep):
        return jsonify({"error": f"Depuis le réseau, le dossier de sortie doit être dans {cfg['dossier_rfi']}"}), 400

    base = f"RFI-xxx-{disc}-{code}-{num:03d}_{short}"
    base = INVALID_CHARS.sub(" ", base).strip().rstrip(".")
    reg_name = base  # le registre garde l'objet complet, même si le nom du fichier doit être raccourci
    max_len = 240 - len(folder) - 6
    if len(base) > max_len:
        base = base[:max_len].rstrip()
    out_path = os.path.join(folder, base + ".xlsx")
    if d.get("register_row"):
        # RFI d'une ligne du registre : s'il existe déjà (même n°, même objet, nom parfois écrit un peu autrement),
        # on propose son PDF, et « Recréer » remplace ce fichier-là au lieu d'en faire un deuxième.
        import non_faits
        same = non_faits.warn_file({"code": code, "num": num, "name": f"RFI-xxx-{disc}-{code}-{num:03d}_{short}"},
                                   non_faits.find_files(cfg["dossier_rfi"], FILE_RE), num, FILE_RE)
        if same:
            if not d.get("overwrite"):
                pdf = os.path.splitext(same)[0] + ".pdf"
                return jsonify({"error": "Ce RFI existe déjà.", "exists": True, "same_rfi": True, "path": same,
                                "pdf": pdf if os.path.exists(pdf) else None}), 409
            out_path, folder = same, os.path.dirname(same)
            base = os.path.splitext(os.path.basename(same))[0]
    if os.path.exists(out_path) and not d.get("overwrite"):
        return jsonify({"error": "Un fichier portant ce nom existe déjà.", "exists": True, "path": out_path}), 409
    if not d.get("overwrite"):
        try:
            skip_row = int(d["register_row"]) if d.get("register_row") else None
        except ValueError:
            skip_row = None
        taken = controle.number_taken(sys.modules[__name__], cfg, code, num, skip_row)
        if taken:
            return jsonify({"error": f"Le n° {code}-{num:03d} est déjà utilisé : " + " ; ".join(taken[:3]),
                            "exists": True}), 409

    info = template_info(tpl)
    tpl_token = re.search(r"/([A-Za-z-]+)/\d{3}/\d{3}\s*$", info["rfi_no"] or "")
    token = tpl_token.group(1) if tpl_token and disc == info["disc"] else disc
    rfi_no = re.sub(r"/[A-Za-z-]+/\d{3}/\d{3}\s*$", f"/{token}/{code}/{num:03d}", info["rfi_no"]) \
        if tpl_token else f"RFI N°                      /{token}/{code}/{num:03d}"
    values = {
        "rfi_no": rfi_no,
        "demande": f"DEMANDE D'INSPECTION: {short}",
        "application": d.get("application"),
        "desc_long": with_suffix(d.get("desc_long") or short),
        "dessin": d.get("dessin"),
        "emplacement": d.get("emplacement"),
        "plan": d.get("plan"),
        "pj": d.get("pj"),
    }
    if d.get("write_date", False):
        values["date"] = date.strftime("%d/%m/%Y")
    else:
        values["date"] = ""  # date laissée vide sur la page 1 : écrite à la main (efface celle du modèle)

    attachments, fiche_notes, fiche_docs = [], [], []
    # réception matériel : bon de réception, PV / fiches techniques, bons de livraison (pas de fiche Word ni de plan)
    mat = d.get("materiel") if isinstance(d.get("materiel"), dict) else None
    if mat:
        try:
            mat_pdfs, mat_notes = materiel.build(mat, cfg, folder, base, xlsx_to_pdf, {
                "kind": materiel.detect(code, disc, short) or "materiel", "short": short,
                "desc": d.get("desc_long") or short, "date": date, "num": f"{num:03d}"})
            attachments += mat_pdfs
            fiche_notes += mat_notes
        except Exception as e:
            fiche_notes.append(f"Pièces de réception matériel non ajoutées : {e}")
    if d.get("with_fiches", True) and not mat:
        try:
            fplan = fiches.plan(code, short, folder, cfg["dossier_rfi"])
            if d.get("fiches_off"):
                fplan["fiches"] = [f for f in fplan["fiches"] if f["id"] not in d["fiches_off"]]
            fiche_pdfs, fiche_docs, fiche_notes = fiches.prepare(
                fplan, os.path.join(folder, "fiches"), base, f"      /{token}/{code}/{num:03d}",
                date.strftime("%d/%m/%Y"), short, (d.get("inspecteur") or "").strip(), ptw.docx_to_pdf_many)
            attachments += fiche_pdfs
        except Exception as e:
            fiche_notes.append(f"Fiches de contrôle non générées : {e}")
    plans = [] if mat else d.get("plans")
    prevus = [] if mat or plans else fiches.plan(code, short, folder, cfg["dossier_rfi"])["default_plans"]
    if plans is None:
        plans = prevus
    elif prevus and not plans:
        fiche_notes.append("Aucun plan n'est joint à ce RFI (case décochée). Plan prévu : " + " ; ".join(prevus))
    for p in plans:
        pp = modeles.plan_path(code, folder, p)
        if pp:
            attachments.append(pp)
        else:
            fiche_notes.append(f"Plan introuvable : {p}")
    corriger_refs_plans(values, code, plans, fiche_notes)
    # Permis d'abord : il fait partie des pièces jointes (tout ce qui suit les 2 pages du RFI)
    permit, ptw_error = None, None
    zone = materiel.ZONE if mat else permit_zone(d.get("emplacement"), short, code)
    if d.get("with_ptw", True):
        try:
            permit = ptw.permit_for_rfi(load_config, date, zone, short + " " + (d.get("desc_long") or ""),
                                        force_new=bool(d.get("ptw_new")),
                                        precaution_key=d.get("ptw_precautions") or (materiel.PRECAUTIONS if mat else None))
        except Exception as e:
            ptw_error = f"Permis de travail non créé : {e}"
    import pypdf
    joined = ([permit["path"]] if permit else []) + attachments
    if joined:
        values["pj"] = str(sum(len(pypdf.PdfReader(a).pages) for a in joined))

    try:
        generate_rfi(tpl, out_path, values)
    except Exception as e:
        return jsonify({"error": f"Erreur lors de la création du RFI : {e}"}), 500

    result = {"path": out_path, "name": os.path.basename(out_path), "registre": None}
    if permit:
        result["ptw"] = permit
    if ptw_error:
        result["ptw_error"] = ptw_error
    if d.get("add_register", True):
        try:
            reg_disc = disc[2:] if disc.startswith("P-") else disc
            row = append_to_register(cfg, reg_disc, code, num, date, reg_name)
            result["registre"] = f"Ajouté au registre (ligne {row}, N° RFI global {register_global(cfg, row)})"
        except Exception as e:
            result["registre_error"] = str(e)

    # structures porteuses : la réception est ajoutée au fichier de suivi Celik_Takip (avec « RFI 212-xxx »)
    if mat and isinstance(mat.get("suivi"), dict) and mat["suivi"].get("lignes"):
        try:
            sv = mat["suivi"]
            sdate = dt.date.fromisoformat(sv["date"]) if sv.get("date") else date
            ok, msg = structures.ecrire_ou_attendre(cfg, f"{code}-{num:03d}", sdate, sv["lignes"], sv.get("fournisseur", ""))
            result["suivi" if ok else "suivi_error"] = msg if ok else f"Tableau de suivi pas encore mis à jour : {msg}"
        except Exception as e:
            result["suivi_error"] = f"Tableau de suivi non mis à jour : {e}"

    to_open = out_path
    result["fiches"] = [os.path.basename(f) for f in fiche_docs]
    if reg_name != base:
        fiche_notes.append("Objet trop long pour Windows : le nom du fichier est raccourci, mais le registre et la fiche "
                           "gardent l'objet complet.")
    result["fiche_notes"] = fiche_notes
    result["pj"] = values.get("pj")
    if joined:
        try:
            combined = os.path.splitext(out_path)[0] + ".pdf"
            rfi_pdf(out_path, combined)
            rfi_pages = len(pypdf.PdfReader(combined).pages)
            if rfi_pages != 2:  # mise en page du modèle Excel coupée : on le signale sans fausser les pièces jointes
                fiche_notes.append(f"Attention : le RFI s'imprime sur {rfi_pages} pages au lieu de 2 — vérifiez la "
                                   f"mise en page (zone d'impression / sauts de page) du modèle {os.path.basename(tpl)}")
            merge_pdfs([combined] + joined, combined)
            try:
                pdf_en_images(combined)  # l'imprimante du chantier n'imprime que les PDF faits d'images
            except Exception as e:
                fiche_notes.append(f"PDF laissé en texte (conversion en images impossible : {e})")
            result["pdf"] = combined
            result["pdf_name"] = os.path.basename(combined)
            to_open = combined
        except Exception as e:
            result["ptw_error"] = f"RFI créé, mais le PDF complet n'a pas pu être fait : {e}"
    if d.get("open_after"):
        reseau.open_after(to_open, result)
    if d.get("decl"):
        declarations.mark_rfi(d["decl"], result["name"], auth.session.get("user_nom", ""))
    auth.log_action("RFI créé", f"{code}-{num:03d} {short}" + (f" | permis {permit['num']}/{permit['year']}" if permit else ""))
    return jsonify(result)


LOC_PATTERNS = [
    r"SKID\s*\d+",
    r"sous[- ]champs?\s+\d{1,2}(?:\s*[A-Z]\b)?(?:\s+lignes?\s+(?:de\s+)?\d+\s*(?:à|a|-)\s*\d+)?",
    r"\bzone\s*[A-Z]?\d+\s*(?:à|a|-)\s*[A-Z]?\d+",
    r"\bzone\s+[\w-]+",
    r"\b(?:axe|regard|chambre|tranch[ée]e?)\s+[A-Z]?\d+[\w-]*",
    r"\bmanholes?\s+\d+\s*(?:à|a|-)\s*\d+",
    r"\d+(?:[.,]\d+)?\s*(?:à|a|-)\s*\d+(?:[.,]\d+)?\s*m\b",
]


# ouvrages dont la case Emplacement est générique ("Champs Photovoltaiques") : on précise l'ouvrage
OUVRAGE_ZONE = {"100": "tranchées et manholes", "280": "guérites", "410": "fosses transformateurs 220/30 kV",
                "825": "ligne 220 kV"}


def permit_zone(emplacement, short, code=""):
    """Zone du permis = emplacement de l'ouvrage (case Emplacement du RFI) + endroit précis tiré de la description."""
    base = (emplacement or "").split(":", 1)[-1].strip()
    if code == "410" and re.search(r"(?i)pare[\s-]*(?:a[\s-]*)?feu|para[\s-]*feu|par\s+a\s+feu", short or ""):
        return "Zone Avant Poste (mur pare-feu transformateurs 220/30 kV)"  # le mur pare-feu est à l'avant-poste
    found = [OUVRAGE_ZONE[code]] if code in OUVRAGE_ZONE and re.search(r"(?i)champs?\s+photo|pv zone", base) else []
    for rx in LOC_PATTERNS:
        for m in re.finditer(rx, short, re.I):
            s = " ".join(m.group(0).split())
            if not any(s.lower() in f.lower() for f in found):
                found.append(s)
    detail = ", ".join(found)
    if not base:
        return detail or short
    if detail and detail.lower() not in base.lower():
        return f"{base} ({detail})"
    return base


def xlsx_to_pdf(xlsx_path, pdf_path, two_pages=False):
    """two_pages (RFI) : si Excel dépasse 2 pages, l'échelle est réduite peu à peu jusqu'à n'avoir que le saut de
    page prévu entre la page 1 et la page 2."""
    ps = (
        "$ErrorActionPreference='Stop';"
        "$x=New-Object -ComObject Excel.Application;$x.Visible=$false;$x.DisplayAlerts=$false;"
        "try{$wb=$x.Workbooks.Open($env:RFI_IN,0,$true);$wb.ExportAsFixedFormat(0,$env:RFI_OUT);"
        "if($env:RFI_2P -eq '1'){$s=$wb.Worksheets.Item(1);"
        "if($s.HPageBreaks.Count -gt 1 -or $s.VPageBreaks.Count -gt 0 -or $s.PageSetup.Pages.Count -gt 2){"
        "for($q=78;$q -ge 50;$q-=2){$s.PageSetup.Zoom=[int]$q;$wb.ExportAsFixedFormat(0,$env:RFI_OUT);"
        "if($s.HPageBreaks.Count -le 1 -and $s.VPageBreaks.Count -eq 0){break}}}};"
        "$wb.Close($false)}"
        "finally{$x.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($x)}"
    )
    env = dict(os.environ, RFI_IN=xlsx_path, RFI_OUT=pdf_path, RFI_2P="1" if two_pages else "0")
    res = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], env=env,
                         capture_output=True, text=True, errors="replace", timeout=180,
                         creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if res.returncode != 0 or not os.path.exists(pdf_path):
        raise RuntimeError("Conversion PDF par Excel impossible : " + (res.stderr or res.stdout).strip()[:300])


def _bornes_pdf(pdf):
    """Pour chaque page : (gauche, droite, haut, bas) du contenu imprimé, en points."""
    import pypdfium2
    out = []
    doc = pypdfium2.PdfDocument(pdf)
    try:
        for pg in doc:
            im = pg.render(scale=1).to_pil().convert("L")
            px, (W, H) = im.load(), im.size
            ys = [y for y in range(H) if any(px[x, y] < 200 for x in range(0, W, 2))]
            xs = [x for x in range(W) if any(px[x, y] < 200 for y in range(0, H, 2))]
            out.append((xs[0], xs[-1], ys[0], ys[-1], H) if ys else None)
    finally:
        doc.close()
    return out


def _hauteurs_lignes(xlsx, f1, f2, vides):
    """Multiplie la hauteur des lignes de la page 1 par f1, de la page 2 par f2 ; lignes `vides` à 1 pt."""
    with zipfile.ZipFile(xlsx) as z:
        name = first_sheet_name(z)
        items = [(it, z.read(it.filename)) for it in z.infolist()]
    return name, items


def _ecrire_hauteurs(xlsx, name, items, f1, f2, vides):
    s = dict((it.filename, d) for it, d in items)[name].decode("utf-8")
    brk = int(re.search(r'<brk id="(\d+)"', s).group(1))
    m = re.search(r'defaultRowHeight="([\d.]+)"', s)
    dflt = float(m.group(1)) if m else 15.0

    def fix(mo):
        r, attrs = int(mo.group(1)), mo.group(2)
        h = re.search(r'\bht="([\d.]+)"', attrs)
        nh = 1.0 if r in vides else min(409.0, (float(h.group(1)) if h else dflt) * (f1 if r <= brk else f2))
        attrs = re.sub(r'\bht="[\d.]+"', f'ht="{nh:.2f}"', attrs) if h else attrs + f' ht="{nh:.2f}"'
        if "customHeight" not in attrs:
            attrs += ' customHeight="1"'
        return f'<row r="{r}"{attrs}'
    s = re.sub(r'<row r="(\d+)"((?:\s+[^>]*?)?)(?=/?>)', fix, s)
    tmp = xlsx + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as w:
        for it, d in items:
            w.writestr(it, s.encode("utf-8") if it.filename == name else d)
    os.replace(tmp, xlsx)


def remplir_hauteur(xlsx, pdf):
    """Le RFI (2 pages, saut de page manuel) descend jusqu'à la marge du bas : les lignes vides en fin de page 1
    sont réduites, puis la hauteur des lignes de chaque page est agrandie (même largeur, toujours 2 pages).
    Renvoie False (fichier remis comme avant) si ce n'est pas possible."""
    name, items = _hauteurs_lignes(xlsx, 1, 1, ())
    if not re.search(rb'<brk id="\d+"', dict((it.filename, d) for it, d in items)[name]):
        return False
    wb = openpyxl.load_workbook(xlsx)
    ws = wb.worksheets[0]
    brk = ws.row_breaks.brk[0].id
    ncol = min(ws.max_column, 40)

    def pleine(r):
        return any(c.value not in (None, "") or any(getattr(c.border, k).style for k in ("top", "bottom", "left", "right"))
                   for c in ws[r][:ncol])
    remplies = [r for r in range(1, brk + 1) if pleine(r)]
    wb.close()
    if not remplies:
        return False
    vides = set(range(remplies[-1] + 1, brk + 1))
    orig = open(xlsx, "rb").read()
    try:
        _ecrire_hauteurs(xlsx, name, items, 1, 1, vides)
        xlsx_to_pdf(xlsx, pdf, two_pages=False)
        ref = _bornes_pdf(pdf)
        if len(ref) != 2 or not all(ref):
            raise ValueError
        bas = MARGE_PAGE * 72
        k = [max(1.0, min(1.6, (H - bas - top) / max(1, bot - top))) for _, _, top, bot, H in ref]
        for sec in (0.985, 0.96, 0.93, 0.90):
            _ecrire_hauteurs(xlsx, name, items, max(1.0, k[0] * sec), max(1.0, k[1] * sec), vides)
            xlsx_to_pdf(xlsx, pdf, two_pages=False)
            b = _bornes_pdf(pdf)
            if len(b) == 2 and all(b) and abs((b[0][1] - b[0][0]) - (ref[0][1] - ref[0][0])) <= 3:
                return True
        raise ValueError
    except Exception:
        with open(xlsx, "wb") as f:
            f.write(orig)
        return False


def rfi_pdf(xlsx, pdf):
    """PDF des 2 pages du RFI, qui remplit la feuille ; sinon mise en page normale (échelle réduite si besoin)."""
    if not remplir_hauteur(xlsx, pdf):
        xlsx_to_pdf(xlsx, pdf, two_pages=True)


A3_PT = (297 / 25.4 * 72, 420 / 25.4 * 72)


def reduire_a3(writer):
    """Ramène au format A3 (même sens) toute page plus grande (plans A0/A1) : l'imprimante ne fait pas plus grand."""
    n = 0
    for page in writer.pages:
        w, h = float(page.mediabox.width), float(page.mediabox.height)
        cw, ch = (A3_PT[1], A3_PT[0]) if w > h else A3_PT
        if w > cw * 1.02 or h > ch * 1.02:
            page.scale_by(min(cw / w, ch / h))
            n += 1
    return n


def pdf_en_images(path, dpi=200):
    """Remplace le PDF par une version où chaque page est une image (même format de page) : l'imprimante du chantier
    s'arrête sur les PDF mêlant pages Excel, permis scanné et plans vectoriels, mais imprime toujours les PDF images."""
    import io
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(path)
    try:
        imgs = [doc[i].render(scale=dpi / 72).to_pil().convert("RGB") for i in range(len(doc))]
    finally:
        doc.close()
    if not imgs:
        return
    buf = io.BytesIO()
    imgs[0].save(buf, format="PDF", save_all=True, append_images=imgs[1:], resolution=dpi, quality=90)
    with open(path, "wb") as f:
        f.write(buf.getvalue())


def merge_pdfs(paths, out_path):
    import io
    import pypdf
    writer = pypdf.PdfWriter()
    for p in paths:
        with open(p, "rb") as f:
            writer.append(pypdf.PdfReader(io.BytesIO(f.read())))
    reduire_a3(writer)
    buf = io.BytesIO()
    writer.write(buf)
    with open(out_path, "wb") as f:
        f.write(buf.getvalue())


@app.route("/api/fiches")
def api_fiches():
    cfg = load_config()
    folder = request.args.get("folder", "")
    if not os.path.isdir(folder) or (not reseau.is_local() and not reseau.allowed(folder)):
        return jsonify({"kind": None, "fiches": [], "plans": [], "default_plans": []})
    p = fiches.plan(request.args.get("code", ""), request.args.get("short", ""), folder, cfg["dossier_rfi"])
    for f in p["fiches"]:
        f["template"] = os.path.basename(os.path.dirname(f["template"])) + "\\" + os.path.basename(f["template"]) if f["template"] else None
    return jsonify(p)


@app.route("/api/controle")
def api_controle():
    cfg = load_config()
    issues = controle.run(sys.modules[__name__], cfg)
    try:
        issues += ptw.controle(load_config)
    except Exception as e:
        issues.append({"gravite": "info", "categorie": "Permis de travail", "code": "PTW", "num": None,
                       "message": f"Contrôle des permis impossible : {e}", "fichiers": []})
    if request.args.get("export"):
        os.makedirs(EXPORT_DIR, exist_ok=True)
        path = os.path.join(EXPORT_DIR, f"controle_RFI_{dt.datetime.now():%Y%m%d_%H%M}.xlsx")
        controle.export_xlsx(issues, path)
        return reseau.deliver(path)
    return jsonify(issues)


@app.route("/api/open", methods=["POST"])
def api_open():
    load_config()
    return reseau.deliver(request.get_json().get("path", ""))


@app.route("/api/open_folder", methods=["POST"])
@reseau.local_only
def api_open_folder():
    cfg = load_config()
    path = request.get_json().get("path", "")
    if (under_root(path, cfg) or os.path.normcase(path) == os.path.normcase(cfg["dossier_rfi"])) and os.path.isdir(path):
        os.startfile(path)
        return jsonify({"ok": True})
    return jsonify({"error": "Dossier introuvable"}), 404


ptw.register(app, load_config)
permis_rfi.register(app, load_config, register_entries, FILE_RE, scan_rfi_files, template_info, permit_zone)
permis_registre.register(app, load_config)
reseau.register(app)
non_faits.register(app, load_config, register_entries, mark_register_done, FILE_RE)
champ_pv.register(app, load_config, register_entries, FILE_RE)
registre_page.register(app, load_config, register_entries, FILE_RE, edit_register_row, delete_register_row)
signes.register(app)
plans_page.register(app, load_config, scan_rfi_files, systems_summary)
declarations.register(app, load_config, scan_rfi_files, systems_summary)
panneaux.register(app)
reglages.register(app, load_config, save_config)
referentiel.register(app, load_config, scan_rfi_files, systems_summary)
materiel.register(app, load_config)
structures.register(app, load_config)
essais_beton.register(app)
essais_compactage.register(app)
guerites.register(app, load_config, register_entries, FILE_RE, non_faits.find_files)
implantation.register(app, load_config, register_entries, FILE_RE, non_faits.find_files, ptw.docx_to_pdf_many)
menu.register(app)  # menu latéral commun à toutes les pages
suivi.register(app, load_config, scan_rfi_files, register_entries, template_info)
suivis_page.register(app, load_config)


# ---------------------------------------------------------------- page
PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Générateur RFI</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1200px;margin:0 auto;padding:20px;display:grid;grid-template-columns:minmax(0,1fr) 360px;gap:20px}
@media(max-width:900px){main{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px 20px;margin-bottom:20px}
.card h2{font-size:15px;margin:0 0 14px;font-weight:600}
label{display:block;font-size:12px;color:var(--mut);margin:0 0 4px;font-weight:600;text-transform:uppercase;letter-spacing:.03em}
input,select,textarea{width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff;color:inherit}
textarea{resize:vertical;min-height:60px}
input:focus,select:focus,textarea:focus{outline:2px solid #bcd3f5;border-color:var(--acc)}
.row{display:grid;gap:12px;margin-bottom:12px}.c2{grid-template-columns:1fr 1fr}.c4{grid-template-columns:2fr 1fr 1fr 1.3fr}
@media(max-width:600px){.c2,.c4{grid-template-columns:1fr}}
.f{margin-bottom:12px}
.chk{display:flex;gap:18px;flex-wrap:wrap;margin:6px 0 14px}.chk label{display:flex;gap:6px;align-items:center;text-transform:none;font-size:13px;color:var(--ink);font-weight:400;letter-spacing:0}
.chk input{width:auto}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:10px 18px;font:inherit;font-weight:600;cursor:pointer}
.btn:disabled{opacity:.5;cursor:default}.btn.sec{background:#e8edf5;color:var(--ink)}
.name{font-family:Consolas,monospace;font-size:12.5px;background:#f6f8fb;border:1px dashed var(--line);padding:8px 10px;border-radius:6px;word-break:break-all;margin-bottom:14px}
.msg{padding:10px 12px;border-radius:6px;margin-top:12px;font-size:13px}
.msg.ok{background:#e7f6ee;color:var(--ok)}.msg.err{background:#fdecea;color:var(--err)}.msg.warn{background:#fff4e5;color:var(--warn)}
.msg a{color:inherit;font-weight:600;cursor:pointer;text-decoration:underline}
.nums{display:flex;gap:8px;flex-wrap:wrap;font-size:12.5px;color:var(--mut);margin-top:6px}
.nums b{color:var(--ink)}
table{width:100%;border-collapse:collapse;font-size:12.5px}td{padding:6px 4px;border-bottom:1px solid var(--line);vertical-align:top}
td.n{white-space:nowrap;font-weight:600}td.d{white-space:nowrap;color:var(--mut)}
.small{font-size:12px;color:var(--mut)}
dialog{border:1px solid var(--line);border-radius:10px;width:min(640px,92vw)}dialog::backdrop{background:#0006}
#pjBox label{text-transform:none;letter-spacing:0;font-size:12.5px;font-weight:400}
</style></head><body>
<header><h1>Générateur de RFI</h1><span class="small" id="regInfo" style="color:#aab3c5"></span><span class="sp"></span>
<button onclick="location.href='/registre'">Registre</button><button onclick="location.href='/champ-pv'">Champ PV</button><button onclick="location.href='/plans'">Plans</button><button onclick="location.href='/essais-beton'">Essais béton</button><button onclick="location.href='/essais-compactage'">Essais compactage</button><button onclick="location.href='/non-faits'">RFI non faits <b id="nfCount" style="color:#ffb4ab"></b></button><button onclick="location.href='/declarations'">Déclarations chantier <b id="dcCount" style="color:#ffd58a"></b></button><button id="panBtn" onclick="location.href='/panneaux'">Panneaux scannés <b id="panCount" style="color:#ffd58a"></b></button><button onclick="location.href='/ptw'">Permis de travail</button><button onclick="location.href='/permis-rfi'">Permis d'un RFI</button><button onclick="location.href='/permis'">Registre des permis</button><button onclick="runCheck()">Contrôle de cohérence</button><button id="regBtn" style="display:none" onclick="location.href='/reglages'">⚙ Réglages</button>
<button id="adminBtn" style="display:none" onclick="location.href='/admin/utilisateurs'">Utilisateurs</button>
<span class="small" style="color:#aab3c5">👤 <b id="meName" style="color:#fff"></b></span>
<button onclick="$('pwdDlg').showModal()">Mot de passe</button><button onclick="location.href='/logout'">Déconnexion</button></header>
<div id="suiviBan" hidden style="margin:10px 16px 0;padding:10px 14px;border-radius:8px;background:#fdecea;border:1px solid #f1b0a8;color:#8a1c12;font-size:14px"></div>
<dialog id="pwdDlg" style="border:1px solid #d9dee7;border-radius:10px;padding:20px;width:min(360px,92vw)">
 <h3 style="margin-top:0">Changer mon mot de passe</h3>
 <label>Ancien mot de passe</label><input id="pwOld" type="password" autocomplete="current-password">
 <label>Nouveau mot de passe (6 caractères minimum)</label><input id="pwNew" type="password" autocomplete="new-password">
 <div id="pwMsg" class="small" style="margin-top:8px"></div>
 <div style="margin-top:14px;display:flex;gap:8px;justify-content:flex-end"><button class="btn sec" onclick="$('pwdDlg').close()">Fermer</button><button class="btn" onclick="changePwd()">Enregistrer</button></div>
</dialog>
<div id="netInfo" class="small" hidden style="background:#eef4ff;color:#23406e;padding:6px 20px"></div>
<div id="check" hidden style="max-width:1200px;margin:20px auto 0;padding:0 20px"><div class="card">
 <div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:12px">
  <h2 style="margin:0;flex:1">Contrôle de cohérence <span class="small" id="chkSum"></span></h2>
  <select id="chkGrav" style="width:auto"><option value="">Toutes gravités</option><option value="erreur">Erreurs</option><option value="attention">Attention</option><option value="info">Info</option></select>
  <select id="chkSys" style="width:auto"><option value="">Tous systèmes</option></select>
  <button class="btn sec" onclick="exportCheck()">Exporter en Excel</button>
  <button class="btn sec" onclick="$('check').hidden=true">Fermer</button></div>
 <div style="max-height:60vh;overflow:auto"><table id="chkTable"></table></div>
</div></div>
<main>
<div>
 <div class="card">
  <h2>1. Système et modèle</h2>
  <div class="row c2">
   <div><label>Système (code bâtiment)</label><select id="sys"></select>
     <div class="nums" id="nums"></div></div>
   <div><label>Modèle (RFI existant à copier)</label><select id="tpl"></select>
     <div class="small" style="margin-top:6px">Choisissez un RFI du même type de travaux : sa mise en page et ses textes sont repris.</div></div>
  </div>
 </div>
 <div class="card">
  <h2>2. Contenu du RFI</h2>
  <div class="row c4">
   <div><label>Discipline <span id="discHint" style="text-transform:none;letter-spacing:0;color:#1e8449;font-weight:600"></span></label><input id="disc"></div>
   <div><label>Code</label><input id="code" readonly></div>
   <div><label>N°</label><input id="num" type="number" min="1"></div>
   <div><label>Date</label><input id="date" type="date"></div>
  </div>
  <div class="f"><label>Objet / Demande d'inspection (sert aussi au nom du fichier)</label>
   <textarea id="short" rows="2" placeholder="ex. Réception travaux de bétonnage micropieux sous champ 13 D 19(01-02-03-04)…"></textarea></div>
  <div class="f"><label>Description d'inspection (texte complet)</label>
   <textarea id="desc_long" rows="3"></textarea>
   <div class="small">Se met à jour automatiquement depuis l'objet, tant que vous ne la modifiez pas à la main.</div></div>
  <details><summary class="small" style="cursor:pointer;margin-bottom:10px">Autres champs (repris du modèle)</summary>
   <div class="f"><label>Application N°</label><textarea id="application" rows="2"></textarea></div>
   <div class="f"><label>Dessin (DWG)</label><textarea id="dessin" rows="2"></textarea></div>
   <div class="row c2">
    <div><label>Emplacement</label><input id="emplacement"></div>
    <div><label>Pièces jointes (nombre)</label><input id="pj" type="number" min="0"></div>
   </div>
   <div class="f"><label>N° du plan</label><textarea id="plan" rows="2"></textarea></div>
   <div class="row c2">
    <div><label>Dossier de sortie</label><input id="folder"></div>
    <div><label>Inspecteur QA/QC (fiches de contrôle)</label><input id="inspecteur" placeholder="laisser vide pour l'écrire à la main"></div>
   </div>
   <div class="row c2">
    <div><label>Précautions du permis de travail</label><select id="ptw_precautions"><option value="">Ferraillage / coffrage (habituel)</option>
     <option>Ferraillage + bétonnage (ciment)</option><option>Général</option><option>Chariot élévateur / déchargement</option></select></div>
    <div class="chk" style="align-items:end"><label><input type="checkbox" id="ptw_new"> Nouveau permis même s'il en existe un pour cette zone cette semaine</label></div>
   </div>
  </details>
  <label>Nom du fichier</label><div class="name" id="fname"></div>
  <label>Pièces jointes ajoutées après le permis</label>
  <div id="pjBox" class="name" style="font-family:inherit;border-style:solid"></div>
  <div class="chk">
   <label><input type="checkbox" id="with_ptw" checked> PDF RFI + permis de travail</label>
   <label><input type="checkbox" id="add_register" checked> Ajouter au registre de suivi</label>
   <label><input type="checkbox" id="write_date"> Écrire la date dans le RFI <span class="small">(sinon case vide, à remplir à la main)</span></label>
   <label><input type="checkbox" id="open_after" checked> Ouvrir le RFI après création</label>
  </div>
  <button class="btn" id="go" onclick="generate()">Générer le RFI</button>
  <div id="out"></div>
 </div>
</div>
<aside>
 <div class="card"><h2>Derniers RFI au registre <span class="small" id="regSys"></span></h2>
  <table id="regTable"></table>
  <div style="margin-top:12px;display:flex;gap:8px;flex-wrap:wrap">
   <button class="btn sec localOnly" onclick="openFolder()">Ouvrir le dossier</button>
   <button class="btn sec" onclick="location.href='/registre?code='+$('sys').value">Consulter le registre</button>
   <button class="btn sec" onclick="openFile(CFG.registre)">Ouvrir dans Excel</button></div>
 </div>
</aside>
</main>
<dialog id="cfg"><h2 style="font-size:16px;margin-top:0">Paramètres</h2>
 <div class="f"><label>Dossier racine des RFI</label><input id="cfg_dir"></div>
 <div class="f"><label>Fichier registre de suivi (.xlsx)</label><input id="cfg_reg"></div>
 <div class="f"><label>Onglet du registre</label><input id="cfg_sheet"></div>
 <div style="display:flex;gap:8px;justify-content:flex-end"><button class="btn sec" onclick="cfg.close()">Annuler</button><button class="btn" onclick="saveCfg()">Enregistrer</button></div>
</dialog>
<script>
const $=id=>document.getElementById(id);let CFG={},SYS=null,TPL=null,longEdited=false;
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw Object.assign(new Error(j.error||r.status),{data:j,status:r.status});return j};
const post=(u,b)=>api(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const pad=n=>String(n).padStart(3,'0');

async function init(){
  $('date').value=new Date().toISOString().slice(0,10);
  CFG=await api('/api/config');
  const ME=await api('/api/me');window.ME_ADMIN=!!ME.admin;$('regBtn').style.display=ME.admin?'':'none';$('meName').textContent=ME.nom;$('adminBtn').style.display=ME.admin?'':'none';
  if(!ME.droits.includes('suivi_panneaux'))$('panBtn').style.display='none';
  else api('/api/panneaux/rapports').then(j=>$('panCount').textContent=j.nouveaux?'('+j.nouveaux+' rapport'+(j.nouveaux>1?'s':'')+')':'').catch(()=>{});
  if(!ME.droits.includes('traiter_declarations'))document.querySelector("[onclick=\"location.href='/declarations'\"]").style.display='none';
  $('regInfo').textContent=CFG.registre_existe?'Registre : '+CFG.registre.split('\\').pop():'⚠ Registre introuvable — voir Paramètres';
  document.querySelectorAll('.localOnly').forEach(e=>e.style.display=CFG.local?'':'none');
  if(CFG.local&&CFG.adresses.length){$('netInfo').hidden=false;$('netInfo').innerHTML='Accès depuis les autres PC du réseau : '+CFG.adresses.map(a=>`<b>${esc(a)}</b>`).join(' ou ')}
  else if(!CFG.local){$('netInfo').hidden=false;$('netInfo').textContent='Connecté au générateur partagé. Les fichiers créés s\'ouvrent dans un nouvel onglet (PDF) ou se téléchargent (Excel).'}
  const systems=await api('/api/systems');
  const last=localStorage.getItem('rfi_sys');
  $('sys').innerHTML=systems.map(s=>`<option value="${s.code}">${s.code} — ${esc(s.label)} (prochain : ${pad(s.next)})</option>`).join('');
  if(last&&systems.some(s=>s.code===last))$('sys').value=last;
  const P=new URLSearchParams(location.search);
  if(P.get('sys')&&systems.some(s=>s.code===P.get('sys')))$('sys').value=P.get('sys');
  await loadSystem();
  let AP=null;try{AP=JSON.parse(sessionStorage.getItem('rfi_apres')||'null');sessionStorage.removeItem('rfi_apres')}catch(e){}
  if(AP){history.replaceState(null,'','/');$('out').innerHTML=AP.h;
    if(AP.sys===$('sys').value&&[...$('tpl').options].some(o=>o.value===AP.tpl)){$('tpl').value=AP.tpl;await loadTemplate()}
    $('out').scrollIntoView({block:'center'})}
  else if(P.get('row')||P.get('short'))await prefillNonFait(P);
  api('/api/non_faits').then(l=>$('nfCount').textContent=l.length?'('+l.length+')':'').catch(()=>{});
  api('/api/declarations/nombre').then(j=>$('dcCount').textContent=j.nouvelles?'('+j.nouvelles+')':'').catch(()=>{});
  suiviBan();setInterval(suiviBan,120000);
  if(location.hash==='#controle'){history.replaceState(null,'','/');runCheck()}
}
// Réceptions de structures pas encore écrites dans le suivi Celik_Takip (fichier ouvert dans Excel…)
let SVA_V=false;
async function suiviBan(){let j;try{j=await api('/api/structures/attente')}catch(e){return}
  const b=$('suiviBan');b.hidden=!j.n;if(!j.n)return;
  const fr=d=>d.split('-').reverse().join('/');
  b.innerHTML=`<b>⚠ ${j.n} réception(s) de structures pas encore dans le suivi Celik_Takip</b> — le fichier était ouvert dans Excel. `
   +`Fermez-le : elles seront ajoutées automatiquement (essai toutes les 2 minutes). `
   +`<button class="sec" onclick="suiviEssai(this)">Réessayer maintenant</button> <a href="#" onclick="SVA_V=!SVA_V;suiviBan();return false">${SVA_V?'masquer':'voir la liste'}</a>`
   +(SVA_V?'<table style="margin-top:8px;background:#fff;color:#222">'+j.attente.map(x=>`<tr><td style="white-space:nowrap"><b>RFI ${esc(x.rfi)}</b></td><td style="white-space:nowrap">${fr(x.date)}</td><td>${esc(x.fournisseur||'')}</td><td class="small">${x.lignes.map(l=>esc(l[0])+' : '+l[1]).join(' · ')}</td>`
     +`<td class="small" style="color:#8a1c12">${esc(x.erreur||'')}</td>${window.ME_ADMIN?`<td><button class="sec" title="Ne plus l'ajouter (RFI annulé)" onclick="suiviRetirer('${esc(x.rfi)}')">retirer</button></td>`:''}</tr>`).join('')+'</table>':'')}
async function suiviEssai(btn){btn.disabled=true;btn.textContent='Écriture…';
  try{const r=await post('/api/structures/attente',{action:'essayer'});
    alert(r.ecrites?`${r.ecrites} réception(s) ajoutée(s) au suivi.`+(r.restantes?` ${r.restantes} encore en attente.`:''):'Rien n\'a pu être écrit : '+(r.message||'fichier de suivi ouvert'))}
  catch(e){alert(e.message)}suiviBan()}
async function suiviRetirer(rfi){if(!confirm(`Retirer le RFI ${rfi} de l'attente ? Il ne sera pas ajouté au suivi.`))return;
  try{await post('/api/structures/attente',{action:'retirer',rfi})}catch(e){alert(e.message)}suiviBan()}
// Ouvert depuis la page « RFI non faits » : reprend n°, date, objet ; la ligne existe déjà au registre.
let NF=null,DECL=null;
async function prefillNonFait(P){
  DECL=P.get('decl')?{id:P.get('decl'),nom:P.get('decl_nom')||''}:null;
  NF=P.get('row')?{row:+P.get('row'),name:P.get('rname')||'',rouge:P.get('rouge')!=='0'}:null;
  const auto=P.get('auto')==='1';
  const short=P.get('short')||'';
  // modèle : le RFI existant de cet ouvrage dont le nom ressemble le plus à l'objet
  const words=s=>new Set(s.toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g,'').split(/[^a-z0-9]+/).filter(w=>w.length>2));
  const W=words(short);let best=null,score=0;
  for(const o of $('tpl').querySelectorAll('option')){const n=[...words(o.textContent)].filter(w=>W.has(w)).length;if(n>score){score=n;best=o.value}}
  if(best&&best!==$('tpl').value){$('tpl').value=best;await loadTemplate()}
  if(P.get('num'))$('num').value=P.get('num');
  if(P.get('date'))$('date').value=P.get('date');
  if(P.get('disc')){$('disc').value=P.get('disc');discManual=true;$('discHint').textContent=''}
  $('short').value=short;syncLong();updateName();refreshFiches();
  if(NF){$('add_register').checked=false;
    $('out').innerHTML=`<div class="msg warn">RFI non fait du registre (ligne ${NF.row}) : n°, date et objet repris. « Ajouter au registre » est décoché car la ligne existe déjà. Vérifiez le modèle choisi, puis générez.</div>`}
  if(NF&&auto){history.replaceState(null,'','/');$('open_after').checked=true;
    $('out').innerHTML=`<div class="msg warn">Création du dossier complet du RFI ${esc($('code').value)}-${pad($('num').value)} (ligne ${NF.row} du registre) : RFI, permis, fiches et plans… environ 20 secondes.</div>`;
    return generate(false,true)}
  else if(DECL)$('out').innerHTML=`<div class="msg warn">Demande d'inspection de ${esc(DECL.nom)} (app chantier) : ouvrage, objet et date repris. Complétez la description si besoin, vérifiez le modèle choisi, puis générez. L'ingénieur verra « RFI créé » sur son téléphone.</div>`;
  else $('out').innerHTML=`<div class="msg warn">Objet repris du dessin du champ PV. Vérifiez le modèle choisi et le n° (${esc($('num').value)}), puis générez.</div>`;
  history.replaceState(null,'','/');
}
async function markNonFait(btn){
  btn.disabled=true;
  try{await post('/api/non_faits/fait',NF);btn.outerHTML='<b>✔ ligne du registre marquée faite</b>';NF=null;
    api('/api/non_faits').then(l=>$('nfCount').textContent=l.length?'('+l.length+')':'')}
  catch(e){alert(e.message);btn.disabled=false}
}
async function loadSystem(){
  const code=$('sys').value;localStorage.setItem('rfi_sys',code);
  SYS=await api('/api/system/'+code);
  $('code').value=code;$('num').value=SYS.next;$('folder').value=SYS.folder;
  const nf=SYS.non_faits||[];
  let w=nf.length?` <a href="/non-faits?code=${code}" style="color:var(--err)">⚠ ${nf.length} RFI non fait(s) au registre (en rouge) : ${nf.slice(0,8).map(pad).join(', ')}${nf.length>8?'…':''}</a>`
    :SYS.file_max!==SYS.reg_max?` <span style="color:var(--warn)">⚠ écart registre / fichiers, vérifiez le numéro</span>`:'';
  $('nums').innerHTML=`Dernier n° registre : <b>${pad(SYS.reg_max)}</b> · dernier n° fichier : <b>${pad(SYS.file_max)}</b>${w}`;
  const M=SYS.templates.filter(t=>t.model),F=SYS.templates.filter(t=>!t.model);
  $('tpl').innerHTML=(M.length?`<optgroup label="Modèles du script (un par type de travail)">${M.map(t=>`<option value="${esc(t.path)}">★ ${esc(t.name)}</option>`).join('')}</optgroup>`:'')
    +`<optgroup label="RFI existants (du plus récent au plus ancien)">${F.map(t=>`<option value="${esc(t.path)}">${esc(t.date)} · ${esc(t.name)}</option>`).join('')}</optgroup>`;
  if(F.length)$('tpl').value=F[0].path;
  $('regSys').textContent='('+code+')';
  $('regTable').innerHTML=SYS.registre.map(e=>`<tr><td class="n">${pad(e.num??0)}</td><td class="d">${esc(e.date)}</td><td>${esc(e.name.replace(/^RFI-\w+-[\w-]+?-\d{3}-\d{3}_?\s*/,''))}</td></tr>`).join('')||'<tr><td class="small">Aucune entrée</td></tr>';
  await loadTemplate();
}
async function loadTemplate(){
  if(!$('tpl').value)return;
  TPL=await api('/api/template?path='+encodeURIComponent($('tpl').value));
  for(const k of ['disc','application','dessin','emplacement','plan','pj'])$(k).value=TPL[k]||'';
  $('short').value=TPL.short;$('desc_long').value=TPL.desc_long;longEdited=false;discManual=false;
  $('short').select();autoDisc();updateName();refreshFiches();
}
function syncLong(){
  if(longEdited||!TPL)return;
  const s=$('short').value.trim();
  $('desc_long').value=(TPL.short&&TPL.desc_long.includes(TPL.short))?TPL.desc_long.replace(TPL.short,s):s;
}
// Réception matériel / câble / isolateur => discipline RM, même si le modèle copié est un GC
const RM_RE=/^\s*r[ée]ception\s+(?:de\s+|du\s+|des\s+|d['’]\s*)?(?:mat[ée]r|c[aâ]bles?\b|isolateurs?\b)/i;
let discManual=false;
function autoDisc(){
  const h=$('discHint');if(discManual||!TPL){h.textContent='';return}
  const base=(TPL.disc||'').trim().toUpperCase(),pre=base.startsWith('P-')?'P-':'';
  if(RM_RE.test($('short').value)){$('disc').value=pre+'RM';h.textContent=base.replace(/^P-/,'')!=='RM'?'→ RM (réception matériel)':''}
  else{$('disc').value=TPL.disc||'';h.textContent=''}
}
function updateName(){
  $('fname').textContent=`RFI-xxx-${$('disc').value.trim().toUpperCase()}-${$('code').value}-${pad($('num').value)}_${$('short').value.trim().replace(/[\\/:*?"<>|\r\n\t]/g,' ')}.xlsx`;
}
async function generate(overwrite=false,auto=false){
  $('go').disabled=true;await fichesPretes();$('go').disabled=false;  // la liste des fiches et plans doit correspondre à l'objet saisi
  const b={template:$('tpl').value,overwrite};
  if(NF)b.register_row=NF.row;
  if(DECL)b.decl=DECL.id;
  for(const k of ['disc','code','num','date','short','desc_long','application','dessin','emplacement','plan','pj','folder','ptw_precautions','inspecteur'])b[k]=$(k).value;
  for(const k of ['add_register','write_date','open_after','with_ptw','ptw_new'])b[k]=$(k).checked;
  b.fiches_off=[...document.querySelectorAll('#pjBox input[data-fiche]:not(:checked)')].map(i=>i.dataset.fiche);
  // liste non affichée : null = le serveur joint les plans prévus pour l'ouvrage
  b.plans=pjOk?[...document.querySelectorAll('#pjBox input[data-plan]:checked')].map(i=>i.dataset.plan):null;
  if(MAT.kind)b.materiel={bon:MAT.bon,pv:MAT.pv,ft:MAT.ft,bl:MAT.bl,bon_info:MAT.bon==='auto'?MAT.bonInfo||null:null,
    suivi:MAT.kind==='structure'&&MAT.sFill&&MAT.sWrite?{lignes:MAT.sFill.lignes,date:MAT.sDate||$('date').value,fournisseur:MAT.sFourn||''}:null};
  try{localStorage.setItem('rfi_inspecteur',b.inspecteur)}catch(e){}
  $('go').disabled=true;$('out').innerHTML=b.with_ptw?'<div class="msg warn">Création du RFI, du permis et du PDF (Excel et Word travaillent, environ 20 secondes)…</div>':'';
  try{
    const r=await post('/api/generate',b);
    let h=`<div class="msg ok">✔ RFI créé : <a onclick='openFile(${JSON.stringify(r.path)})'>${esc(r.name)}</a>${r.registre?'<br>✔ '+esc(r.registre):''}`;
    if(r.ptw){const p=r.ptw;
      h+=`<br>✔ Permis de travail <b>${p.num}/${p.year}</b> ${p.reused?'(existant, réutilisé)':'(nouveau, précautions : '+esc(p.precautions)+')'} — ${esc(p.zone)}, du ${esc(p.debut)} au ${esc(p.fin)}`;
    }
    if(r.fiches&&r.fiches.length)h+=`<br>✔ ${r.fiches.length} fiche(s) de contrôle remplie(s) (Word modifiable dans le sous-dossier « fiches »)`;
    if(r.pdf)h+=`<br>✔ PDF complet (${r.pj?r.pj+' pièce(s) jointe(s)':'sans pièce jointe'}) : <a onclick='openFile(${JSON.stringify(r.pdf)})'>${esc(r.pdf_name)}</a>`;
    h+='</div>';
    for(const n of (r.fiche_notes||[]))h+=`<div class="msg warn">⚠ ${esc(n)}</div>`;
    if(r.suivi)h+=`<div class="msg ok">✔ ${esc(r.suivi)}</div>`;
    if(r.suivi_error)h+=`<div class="msg warn">⚠ ${esc(r.suivi_error)}</div>`;
    if(r.ptw_error)h+=`<div class="msg warn">⚠ ${esc(r.ptw_error)}</div>`;
    if(r.registre_error)h+=`<div class="msg warn">⚠ ${esc(r.registre_error)}</div>`;
    else if(NF&&!b.add_register&&NF.rouge)h+=`<div class="msg warn">Registre non modifié : la ligne ${NF.row} est encore en rouge. <button class="btn" style="padding:5px 10px;margin-left:6px" onclick="markNonFait(this)">Marquer cette ligne comme faite</button></div>`;
    else if(!b.add_register)h+=`<div class="msg warn">Registre non modifié (case décochée).</div>`;
    $('out').innerHTML=h;
    if(r.open_url)window.open(r.open_url,'_blank');
    if(!h.includes('markNonFait')){  // page rechargée pour le RFI suivant ; le résultat reste affiché
      try{sessionStorage.setItem('rfi_apres',JSON.stringify({h,sys:$('sys').value,tpl:r.path}))}catch(e){}
      location.replace(location.pathname+'?sys='+encodeURIComponent($('sys').value));return}
    if(MAT.kind)Object.assign(MAT,{kind:null,bon:'',bonManual:false,pv:[],ft:[],bl:[],bonInfo:null,suivi:null,suiviOpen:false,sQ:{},sFill:null,sFourn:'',pvAll:false,sDate:'',sKg:''});  // pièces du RFI suivant à choisir à nouveau
    PJ_CHOIX={};  // le RFI suivant repart des pièces proposées
    const keep=$('tpl').value;await loadSystem();
    if([...$('tpl').options].some(o=>o.value===r.path))$('tpl').value=r.path; else $('tpl').value=keep;
    await loadTemplate();
  }catch(e){
    if(e.status===409&&e.data&&e.data.same_rfi){const x=e.data,nm=x.path.split(/[\\/]/).pop();
      if(x.pdf&&auto)openFile(x.pdf);
      $('out').innerHTML=`<div class="msg ok">Ce RFI existe déjà : <a onclick='openFile(${JSON.stringify(x.path)})'>${esc(nm)}</a>`
        +(x.pdf?`<br>📕 Dossier complet en PDF : <a onclick='openFile(${JSON.stringify(x.pdf)})'>${esc(x.pdf.split(/[\\/]/).pop())}</a>${auto?' (ouvert)':''}`:'<br>Pas encore de PDF complet pour ce RFI.')
        +`<br><button class="btn" style="margin-top:8px" onclick="generate(true)">${x.pdf?'Recréer le dossier complet':'Créer le PDF complet'}</button> <span class="small">(remplace l'Excel et le PDF de ce RFI)</span></div>`;
      return}
    if(e.status===409){$('out').innerHTML=`<div class="msg warn">${esc(e.message)} <a onclick="generate(true)">Remplacer</a></div>`}
    else $('out').innerHTML=`<div class="msg err">${esc(e.message)}</div>`;
  }finally{$('go').disabled=false}
}
async function changePwd(){
  try{await post('/api/me/password',{ancien:$('pwOld').value,nouveau:$('pwNew').value});
    $('pwMsg').style.color='var(--ok,#1a7f37)';$('pwMsg').textContent='Mot de passe changé.';$('pwOld').value=$('pwNew').value=''}
  catch(e){$('pwMsg').style.color='var(--err,#b42318)';$('pwMsg').textContent=e.message}
}
const gotoUrl=r=>{if(r&&r.url)window.open(r.url,'_blank')};
const openFile=p=>post('/api/open',{path:p}).then(gotoUrl).catch(e=>alert(e.message));
const openFolder=()=>post('/api/open_folder',{path:$('folder').value}).catch(e=>alert(e.message));
function openCfg(){$('cfg_dir').value=CFG.dossier_rfi;$('cfg_reg').value=CFG.registre;$('cfg_sheet').value=CFG.feuille_registre;$('cfg').showModal()}
async function saveCfg(){await post('/api/config',{dossier_rfi:$('cfg_dir').value,registre:$('cfg_reg').value,feuille_registre:$('cfg_sheet').value});$('cfg').close();init()}
let ISSUES=[];
const GCOL={erreur:'var(--err)',attention:'var(--warn)',info:'var(--mut)'};
async function runCheck(){
  $('check').hidden=false;$('chkTable').innerHTML='<tr><td class="small">Analyse de tous les RFI en cours (environ 30 secondes)…</td></tr>';
  try{ISSUES=await api('/api/controle')}catch(e){$('chkTable').innerHTML=`<tr><td class="msg err">${esc(e.message)}</td></tr>`;return}
  const n=g=>ISSUES.filter(i=>i.gravite===g).length;
  $('chkSum').textContent=`— ${n('erreur')} erreurs · ${n('attention')} à vérifier · ${n('info')} infos`;
  const codes=[...new Set(ISSUES.map(i=>i.code).filter(Boolean))].sort();
  $('chkSys').innerHTML='<option value="">Tous systèmes</option>'+codes.map(c=>`<option>${c}</option>`).join('');
  renderCheck();
}
function renderCheck(){
  const g=$('chkGrav').value,s=$('chkSys').value;
  const rows=ISSUES.filter(i=>(!g||i.gravite===g)&&(!s||i.code===s));
  $('chkTable').innerHTML=rows.map(i=>`<tr><td class="n" style="color:${GCOL[i.gravite]}">${esc(i.gravite)}</td><td class="d">${esc(i.categorie)}</td><td class="n">${esc(i.code||'')}${i.num?'-'+pad(i.num):''}</td><td>${esc(i.message)}${i.fichiers.map(f=>`<br><a class="small" style="cursor:pointer;text-decoration:underline" onclick='openFile(${JSON.stringify(CFG.dossier_rfi+'\\'+f)})'>${esc(f)}</a>`).join('')}</td></tr>`).join('')||'<tr><td class="small">Aucune incohérence</td></tr>';
}
const exportCheck=()=>api('/api/controle?export=1').then(gotoUrl).catch(e=>alert(e.message));
$('chkGrav').onchange=renderCheck;$('chkSys').onchange=renderCheck;
$('sys').onchange=loadSystem;$('tpl').onchange=loadTemplate;
// fSeq : numéro de la dernière demande (une réponse plus ancienne est ignorée) ; pjOk : la liste affichée est à jour ;
// PJ_CHOIX : cases changées à la main, gardées tant que l'ouvrage et le type de travail restent les mêmes
let fTimer=null,fRun=null,fSeq=0,pjOk=false,pjKey='',PJ_CHOIX={};
const pjCoche=(id,def)=>(id in PJ_CHOIX?PJ_CHOIX[id]:def)?'checked':'';
$('pjBox').addEventListener('change',e=>{const d=e.target.dataset,id=d.plan?'plan:'+d.plan:d.fiche?'fiche:'+d.fiche:'';if(id)PJ_CHOIX[id]=e.target.checked});
function refreshFiches(){fSeq++;pjOk=false;clearTimeout(fTimer);fTimer=setTimeout(runFiches,300)}
function runFiches(){
  clearTimeout(fTimer);fTimer=null;
  const run=loadFiches(++fSeq).catch(()=>{}).then(()=>{if(fRun===run)fRun=null});
  return fRun=run;
}
async function fichesPretes(){while(fTimer||fRun)await(fTimer?runFiches():fRun)}
async function loadFiches(seq){
  const q=new URLSearchParams({code:$('code').value,short:$('short').value,folder:$('folder').value});
  let p;try{p=await api('/api/fiches?'+q)}catch(e){return}
  if(seq!==fSeq)return;
  try{const m=await api('/api/materiel?'+new URLSearchParams({code:$('code').value,disc:$('disc').value,short:$('short').value,num:$('num').value}));
    if(seq!==fSeq)return;
    if(m.kind){const was=MAT.kind;Object.assign(MAT,{kind:m.kind,bons:m.bons,lib:m.ft,pvLib:m.pvs||[],fourn:m.fournisseurs||[]});
      try{MAT.auto=await post('/api/materiel/bon_apercu',{kind:m.kind,short:$('short').value,desc:$('desc_long').value})}catch(e){MAT.auto=null}
      if(seq!==fSeq)return;
      const star=(m.bons.find(x=>x.rfi)||{}).path||'',canAuto=!!(MAT.auto&&MAT.auto.rows.length);
      if(!was){MAT.bon=star||(canAuto?'auto':'');$('ptw_precautions').value=m.precautions}
      else if(MAT.bon==='auto'&&!canAuto&&!MAT.bonInfo)MAT.bon=star;
      else if(!MAT.bon&&canAuto&&!MAT.bonManual)MAT.bon='auto';
      renderMat();return}
    if(MAT.kind){MAT.kind=null;$('ptw_precautions').value=''}
  }catch(e){}
  const key=JSON.stringify([$('code').value,p.travail,p.default_plans]);if(key!==pjKey){pjKey=key;PJ_CHOIX={}}
  let h=p.fiches.length?p.fiches.map(f=>`<label class="small" style="display:block;color:var(--ink)"><input type="checkbox" style="width:auto" data-fiche="${esc(f.id)}" ${pjCoche('fiche:'+f.id,true)}> ${esc(f.label)}${f.template?` <span style="color:var(--mut)">(modèle : ${esc(f.template)})</span>`:''}${f.borrowed?' <span style="color:var(--warn)">⚠ modèle d\'un autre ouvrage</span>':''}</label>`).join(''):'<div class="small">Aucune fiche de contrôle pour ce type de travail.</div>';
  if(p.travail)h=`<div class="small">Type de travail détecté : <b>${esc(p.travail)}</b></div>`+h;
  if(p.plans.length)h+='<div class="small" style="margin-top:6px">Plans :</div>'+p.plans.map(n=>`<label class="small" style="display:block;color:var(--ink)"><input type="checkbox" style="width:auto" data-plan="${esc(n)}" ${pjCoche('plan:'+n,p.default_plans.includes(n))}> ${esc(n)}</label>`).join('');
  $('pjBox').innerHTML=h;pjOk=true;
}
// ---------- Réception matériel : bon de réception, PV / fiches techniques, bons de livraison
const MAT={kind:null,bon:'',bons:[],lib:[],pvLib:[],fourn:[],pvAll:false,pv:[],ft:[],bl:[]};
const sansAcc=s=>(s||'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
// fournisseur choisi (case « Fournisseur »), sinon lu dans l'objet du RFI
function pvFourn(){const t=sansAcc((MAT.sFourn||'').trim()||$('short').value);for(const f of MAT.fourn)if(new RegExp(f.re).test(t))return f.nom;return ''}
function pvHtml(){
  const F=pvFourn(),only=F&&!MAT.pvAll,L=MAT.pvLib.filter(o=>!MAT.pv.includes(o.path)&&(!only||o.fournisseur===F));
  const n=MAT.pvLib.filter(o=>o.fournisseur===F).length;
  const opt=L.map(o=>`<option value="${esc(o.path)}">${o.score?'★ ':''}${esc(o.name)}${only?'':' · '+esc(o.fournisseur||'fournisseur ?')} · ${esc(o.rfi||o.origine)} · ${new Date(o.mtime*1000).toLocaleDateString('fr-FR')}</option>`).join('');
  const info=F?(only?`Fournisseur <b>${esc(F)}</b> : ${n} PV · <a style="cursor:pointer;color:var(--acc)" onclick="MAT.pvAll=true;renderPv()">voir tous les PV</a>`
    :`Tous les fournisseurs · <a style="cursor:pointer;color:var(--acc)" onclick="MAT.pvAll=false;renderPv()">seulement ${esc(F)}</a>`):'Aucun fournisseur choisi : tous les PV sont proposés.';
  return `<div class="small">${info}</div><select style="max-width:100%;margin:4px 0" onchange="if(this.value){MAT.pv.push(this.value);renderMat()}"><option value="">— choisir un ancien PV (${L.length}) —</option>${opt}</select>`;
}
function renderPv(){const b=$('pvBox');if(b)b.innerHTML=pvHtml()}
const bn=p=>p.split(/[\\/]/).pop();
function renderMat(){
  const S=MAT.kind==='structure',J=x=>esc(JSON.stringify(x)),A=MAT.bonInfo?{...MAT.bonInfo,no:(MAT.auto||{}).no||'?'}:MAT.auto;
  const list=k=>MAT[k].filter(p=>k!=='ft'||!MAT.lib.some(l=>l.path===p)).map(p=>`<div class="small" style="color:var(--ink)">📎 ${esc(bn(p))} ${/\.xlsx$/i.test(p)?'':`<a style="color:var(--acc);cursor:pointer;margin-right:8px" href="/materiel/voir?path=${encodeURIComponent(p)}" target="_blank">ouvrir</a>`}<a style="color:var(--err);cursor:pointer" onclick='matDel(${J(k)},${J(p)})'>retirer</a></div>`).join('');
  const up=(k,acc,multi)=>`<input type="file" style="width:auto;font-size:12px" accept="${acc}" ${multi?'multiple':''} onchange="matUp(this,'${k}')">`;
  const pv=`<div style="margin-top:8px"><b>2. PV de réception</b>${S?'':' <span class="small">(si besoin)</span>'}${list('pv')}
    <div id="pvBox">${pvHtml()}</div>
    <div class="small">ou importer : ${up('pv','.pdf,.jpg,.jpeg,.png',1)} <label class="small" style="display:inline"><input type="checkbox" id="pvKeep" style="width:auto" checked> garder dans la bibliothèque</label></div></div>`;
  const ft=`<div style="margin-top:8px"><b>2. Fiche(s) technique(s)</b>${S?' <span class="small">(si besoin)</span>':''}
    <div style="max-height:130px;overflow:auto">${MAT.lib.map(l=>`<label class="small" style="display:block;color:var(--ink)"><input type="checkbox" style="width:auto" ${MAT.ft.includes(l.path)?'checked':''} onchange='matFt(${J(l.path)},this.checked)'> ${esc(l.name)}</label>`).join('')||'<span class="small">Bibliothèque vide.</span>'}</div>
    ${list('ft')}${up('ft','.pdf,.jpg,.jpeg,.png',1)} <label class="small" style="display:inline"><input type="checkbox" id="ftKeep" style="width:auto" checked> garder dans la bibliothèque</label></div>`;
  const suiviBox=`<details id="suiviBox" style="margin-top:8px" ${MAT.suiviOpen?'open':''} ontoggle="MAT.suiviOpen=this.open;if(this.open)loadSuivi()"><summary style="cursor:pointer"><b>0. Remplir depuis le suivi des livraisons</b> <span class="small">(rapport mensuel : structures, câbles, panneaux)</span></summary><div id="suiviIn" class="small">Chargement…</div></details>`;
  $('pjBox').innerHTML=`<div class="small">Réception matériel détectée : <b>${S?'structure porteuse':'câble / matériel'}</b>. Ordre du PDF : RFI → permis (zone de stockage) → bon de réception → ${S?'PV de réception':'fiche technique'} → bons de livraison. Pas de fiche de contrôle ni de plan.</div>${S?'<div id="structBox"></div>':''}${suiviBox}
   <div style="margin-top:8px"><b>1. Bon de réception</b><br><select id="matBon" style="max-width:100%" onchange="MAT.bon=this.value;MAT.bonManual=true;renderMat()"><option value="">— aucun —</option>${A&&A.rows.length?`<option value="auto" ${MAT.bon==='auto'?'selected':''}>✚ Créer le bon N° ${A.no} depuis la description du RFI</option>`:''}${MAT.bons.map(x=>`<option value="${esc(x.path)}" ${x.path===MAT.bon?'selected':''}>${x.rfi?'★ ':''}${esc(x.name)}${x.bon?' · bon N° '+esc(x.bon):''} · ${esc(x.dossier)} · ${new Date(x.mtime*1000).toLocaleDateString('fr-FR')}</option>`).join('')}</select>
   ${MAT.bon==='auto'&&A?`<table style="font-size:12px;margin:6px 0;border-collapse:collapse;width:100%"><tr><td colspan="3" class="small">Fourniture : ${esc(A.fourniture)} — date du RFI — enregistré dans le dossier des bons</td></tr>${A.rows.slice(0,40).map((r,i)=>`<tr><td style="padding:1px 6px;color:var(--mut)">${i+1}</td><td style="padding:1px 6px">${esc(r[0])}${r[2]||r[3]?` <span class="small">${esc([r[2],r[3]].filter(Boolean).join(' · '))}</span>`:''}</td><td style="padding:1px 6px;text-align:right">${esc(r[1])} ${esc(A.unite)}</td></tr>`).join('')}${A.rows.length>40?`<tr><td colspan="3" class="small">… ${A.rows.length-40} autres lignes</td></tr>`:''}${MAT.bonInfo?`<tr><td colspan="3" class="small">Lignes reprises du suivi. <a style="cursor:pointer;color:var(--acc)" onclick="MAT.bonInfo=null;renderMat()">Utiliser plutôt la description</a></td></tr>`:''}</table>`
     :(!(A&&A.rows.length)?'<div class="small" style="color:var(--warn)">Aucune quantité trouvée dans la description : choisissez ou importez le bon.</div>':'')}
   <div class="small">ou importer : ${up('bon','.xlsx,.pdf',0)}</div></div>
   ${S?pv+ft:ft+pv}
   <div style="margin-top:8px"><b>3. Bon(s) de livraison</b>${list('bl')}${up('bl','.pdf,.jpg,.jpeg,.png',1)}</div>`;
  if(MAT.suiviOpen)loadSuivi();
  if(S)renderStruct();
}
// ---------- structures porteuses : quantités par profil, poids, mise à jour du suivi
async function renderStruct(){
  const box=$('structBox');if(!box)return;
  if(!MAT.sPro){try{MAT.sPro=await api('/api/structures/profils')}catch(e){box.innerHTML=`<span style="color:var(--err)">${esc(e.message)}</span>`;return}}
  if(!$('structBox'))return;
  MAT.sQ=MAT.sQ||{};if(MAT.sWrite===undefined)MAT.sWrite=true;
  const P=MAT.sPro.profils,f0=n=>Number(n||0).toLocaleString('fr-FR');
  box.innerHTML=`<details open style="margin-top:8px"><summary style="cursor:pointer"><b>0. Pièces reçues (structure porteuse)</b> <span class="small">quantités → objet, description, bon de réception avec poids, tableau de suivi</span></summary>
   <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:6px 0" class="small">
    Fournisseur <input id="sFourn" list="sFournL" style="width:140px" value="${esc(MAT.sFourn||'')}" oninput="MAT.sFourn=this.value;MAT.pvAll=false;renderPv()"><datalist id="sFournL">${(MAT.fourn.length?MAT.fourn.map(f=>f.nom):['Nedjma','Comath','Metgav']).map(n=>`<option>${esc(n)}</option>`).join('')}</datalist>
    Date de livraison <input type="date" id="sDate" style="width:auto" value="${esc(MAT.sDate||$('date').value||'')}" onchange="MAT.sDate=this.value"></div>
   <div style="max-height:330px;overflow:auto;border:1px solid var(--line);border-radius:6px;background:#fff"><table style="width:100%;border-collapse:collapse;font-size:12px">
    <tr style="position:sticky;top:0;background:#f6f8fb"><th style="padding:3px 6px;text-align:left">Profil</th><th style="padding:3px 6px;text-align:left">Pièce</th><th style="padding:3px 6px;text-align:right">Long.</th><th style="padding:3px 6px;text-align:right">kg/pièce</th><th style="padding:3px 6px;text-align:right">Quantité</th><th style="padding:3px 6px;text-align:right">Poids (kg)</th><th style="padding:3px 6px;text-align:right" title="Reçu / projet (fichier de suivi)">Reçu / projet</th></tr>
    ${P.map(p=>`<tr style="border-top:1px solid var(--line)"><td style="padding:2px 6px"><b>${esc(p.code)}</b></td><td style="padding:2px 6px">${esc(p.nom_fr)}</td><td style="padding:2px 6px;text-align:right">${esc(p.longueur||'')}</td><td style="padding:2px 6px;text-align:right">${p.poids!=null?String(p.poids).replace('.',','):'?'}</td>
     <td style="padding:2px 6px;text-align:right"><input type="number" min="0" step="1" data-sq="${esc(p.code)}" style="width:90px;text-align:right" value="${MAT.sQ[p.code]||''}" oninput="structQ(this)"></td>
     <td style="padding:2px 6px;text-align:right" id="sw_${esc(p.code)}"></td><td style="padding:2px 6px;text-align:right;color:var(--mut);white-space:nowrap">${p.recu!=null?f0(p.recu)+' / '+f0(p.projet):''}</td></tr>`).join('')}
    <tr style="border-top:2px solid var(--line);background:#f6f8fb"><td colspan="4" style="padding:3px 6px"><b>Total</b></td><td style="padding:3px 6px;text-align:right" id="sTotQ"></td><td style="padding:3px 6px;text-align:right;white-space:nowrap"><input id="sKg" type="text" inputmode="decimal" style="width:100px;text-align:right;font-weight:bold" value="${esc(MAT.sKg||'')}" oninput="structKg(this)" title="Laisser vide pour le poids calculé"> kg<div class="small" id="sTotW"></div></td><td></td></tr>
   </table></div>
   <div class="small" style="margin:4px 0">Poids unitaires du fichier : ${esc(MAT.sPro.nom||'liste interne')}</div>
   <button class="btn" type="button" onclick="structFill()">Remplir l'objet, la description et le bon</button>
   <label class="small" style="display:inline;margin-left:8px"><input type="checkbox" style="width:auto" ${MAT.sWrite?'checked':''} onchange="MAT.sWrite=this.checked"> ajouter cette réception au tableau de suivi à la création du RFI</label>
   <div id="sFillMsg" class="small" style="margin-top:4px">${MAT.sFill?'✔ Rempli : '+MAT.sFill.lignes.length+' profil(s), '+f0(MAT.sFill.total_kg)+' kg'+(MAT.sFill.manuel?' (saisi à la main)':'')+'. Si vous changez les quantités, cliquez de nouveau sur « Remplir ».':''}</div></details>`;
  structTot();
}
function structQ(inp){const v=parseInt(inp.value,10);if(v>0)MAT.sQ[inp.dataset.sq]=v;else delete MAT.sQ[inp.dataset.sq];
  if(MAT.sFill){MAT.sFill=null;const m=$('sFillMsg');if(m)m.innerHTML='<span style="color:var(--warn)">Quantités changées : cliquez sur « Remplir ».</span>'}structTot()}
function structKg(inp){MAT.sKg=inp.value.trim();
  if(MAT.sFill){MAT.sFill=null;const m=$('sFillMsg');if(m)m.innerHTML='<span style="color:var(--warn)">Poids changé : cliquez sur « Remplir ».</span>'}structTot()}
function structTot(){
  if(!MAT.sPro)return;let q=0,w=0;
  for(const p of MAT.sPro.profils){const n=MAT.sQ[p.code]||0,kg=n*(p.poids||0);q+=n;w+=kg;const c=$('sw_'+p.code);if(c)c.textContent=n?kg.toLocaleString('fr-FR',{maximumFractionDigits:1}):''}
  if($('sTotQ'))$('sTotQ').innerHTML=`<b>${q.toLocaleString('fr-FR')}</b>`;
  const k=$('sKg'),man=parseFloat(String(MAT.sKg||'').replace(/\s/g,'').replace(',','.'));
  if(k)k.placeholder=w.toLocaleString('fr-FR',{maximumFractionDigits:1});
  if($('sTotW'))$('sTotW').innerHTML=man>0?`saisi à la main (${(man/1000).toLocaleString('fr-FR',{maximumFractionDigits:3})} t)<br>calculé : ${w.toLocaleString('fr-FR',{maximumFractionDigits:1})} kg`:`calculé (${(w/1000).toLocaleString('fr-FR',{maximumFractionDigits:3})} t)`;
}
async function structFill(){
  const lignes=Object.entries(MAT.sQ).filter(([,q])=>q>0);
  if(!lignes.length){alert('Saisissez au moins une quantité.');return}
  try{const r=await post('/api/structures/remplir',{lignes,fournisseur:MAT.sFourn||'',poids_total:MAT.sKg||''});
    $('short').value=r.short;$('desc_long').value=r.desc_long;longEdited=true;updateName();
    MAT.sFill=r;MAT.bonInfo=r.bon;MAT.bon='auto';MAT.bonManual=true;refreshFiches();
  }catch(e){alert(e.message)}
}
// ---------- livraisons lues dans les fichiers de suivi (Bureau\RAPPORT MENTUEL …)
const SK={structure:'Structures porteuses',cable:'Câbles',panneau:'Panneaux solaires'};
async function loadSuivi(kind){
  if(!$('suiviIn'))return;
  kind=kind||(MAT.suivi&&MAT.suivi.kind)||'';
  if(!MAT.suivi||MAT.suivi.kind!==kind||!kind){
    $('suiviIn').textContent='Chargement…';
    try{MAT.suivi=await api('/api/suivi?'+new URLSearchParams(kind?{kind}:{mat:MAT.kind,short:$('short').value}));MAT.suiviSel=new Set()}
    catch(e){$('suiviIn').innerHTML=`<span style="color:var(--err)">${esc(e.message)}</span>`;return}
  }
  renderSuivi();
}
function renderSuivi(){
  const D=MAT.suivi,box=$('suiviIn');if(!box||!D)return;
  if(!D.fichier){box.innerHTML='Aucun fichier de suivi trouvé (dossiers « RAPPORT MENT… » du Bureau).';return}
  const only=$('sOnly')?$('sOnly').checked:(D.kind==='structure'),f=$('sFrom')?$('sFrom').value:'',t=$('sTo')?$('sTo').value:'';
  const rows=D.items.filter(x=>(!only||!x.rfi)&&(!f||x.date>=f)&&(!t||x.date<=t));
  const fd=d=>d.split('-').reverse().join('/');
  const det=x=>[x.code,x.designation&&!x.code?x.designation:'',x.touret?'touret '+x.touret:'',x.bl&&D.kind==='cable'?'BL '+x.bl:'',x.conteneur,x.lot,x.fournisseur].filter(Boolean).join(' · ');
  box.innerHTML=`<div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin:6px 0">
    <select id="sKind" style="width:auto" onchange="loadSuivi(this.value)">${Object.entries(SK).map(([k,v])=>`<option value="${k}" ${k===D.kind?'selected':''}>${v}</option>`).join('')}</select>
    du <input type="date" id="sFrom" style="width:auto" value="${f}" onchange="renderSuivi()"> au <input type="date" id="sTo" style="width:auto" value="${t}" onchange="renderSuivi()">
    <label style="display:inline"><input type="checkbox" id="sOnly" style="width:auto" ${only?'checked':''} onchange="renderSuivi()"> seulement les livraisons sans RFI</label></div>
   <div>Fichier : ${esc(D.nom)} (modifié le ${new Date(D.modifie*1000).toLocaleDateString('fr-FR')})${D.kind==='structure'?'':' — pour les câbles et panneaux, le script ne sait pas encore quelles livraisons ont déjà un RFI.'}</div>
   <div style="max-height:260px;overflow:auto;border:1px solid var(--line);border-radius:6px;margin:6px 0;background:#fff"><table style="width:100%;border-collapse:collapse;font-size:12px">
    <tr style="position:sticky;top:0;background:#f6f8fb"><th style="padding:3px 6px"><input type="checkbox" style="width:auto" title="Tout cocher" onchange="suiviAll(this.checked)"></th><th style="padding:3px 6px;text-align:left">Date</th><th style="padding:3px 6px;text-align:left">Livraison</th><th style="padding:3px 6px;text-align:right">Quantité</th><th style="padding:3px 6px;text-align:left">RFI</th></tr>
    ${rows.slice(0,400).map(x=>`<tr style="border-top:1px solid var(--line)"><td style="padding:2px 6px"><input type="checkbox" style="width:auto" ${MAT.suiviSel.has(x.id)?'checked':''} onchange="suiviPick('${esc(x.id)}',this.checked)"></td><td style="padding:2px 6px;white-space:nowrap">${fd(x.date)}</td><td style="padding:2px 6px">${esc(det(x))}</td><td style="padding:2px 6px;text-align:right;white-space:nowrap">${esc(x.qty)} ${esc(x.unit)}</td><td style="padding:2px 6px">${x.rfi?`<span style="color:var(--ok)">RFI ${pad(x.rfi)}</span>`:''}</td></tr>`).join('')||'<tr><td colspan="5" style="padding:6px">Aucune livraison pour ces filtres.</td></tr>'}
   </table></div>
   <button class="btn" type="button" onclick="suiviFill()" ${MAT.suiviSel.size?'':'disabled'}>Remplir l'objet, la description et le bon (${MAT.suiviSel.size} livraison${MAT.suiviSel.size>1?'s':''})</button>`;
  MAT.suiviShown=rows.slice(0,400).map(x=>x.id);
}
function suiviPick(id,on){on?MAT.suiviSel.add(id):MAT.suiviSel.delete(id);renderSuivi()}
function suiviAll(on){for(const id of MAT.suiviShown||[])on?MAT.suiviSel.add(id):MAT.suiviSel.delete(id);renderSuivi()}
async function suiviFill(){
  try{const r=await post('/api/suivi/remplir',{kind:MAT.suivi.kind,ids:[...MAT.suiviSel]});
    $('short').value=r.short;$('desc_long').value=r.desc_long;longEdited=true;updateName();
    MAT.bonInfo=r.bon;MAT.bon='auto';MAT.bonManual=true;MAT.suiviOpen=false;refreshFiches();
  }catch(e){alert(e.message)}
}
async function matUp(inp,k){
  for(const f of inp.files){const fd=new FormData();fd.append('file',f);fd.append('kind',k);if((k==='ft'&&$('ftKeep')&&$('ftKeep').checked)||(k==='pv'&&$('pvKeep')&&$('pvKeep').checked))fd.append('keep','1');if(k==='pv')fd.append('fournisseur',pvFourn());
    try{const r=await api('/api/materiel/upload',{method:'POST',body:fd});
      if(k==='bon'){MAT.bons.unshift({path:r.path,name:r.name,dossier:'importé',mtime:Date.now()/1000,bon:'',rfi:true});MAT.bon=r.path}
      else if(!MAT[k].includes(r.path))MAT[k].push(r.path);
      if(k==='ft'&&r.path.includes('fiches_techniques')&&!MAT.lib.some(l=>l.path===r.path))MAT.lib.unshift({path:r.path,name:r.name});
      if(k==='pv'&&r.path.includes('pv_reception')&&!MAT.pvLib.some(l=>l.path===r.path))MAT.pvLib.unshift({path:r.path,name:r.name,origine:'bibliothèque',rfi:'',mtime:Date.now()/1000,score:0,fournisseur:pvFourn()});
    }catch(e){alert(f.name+' : '+e.message)}}
  renderMat();
}
function matDel(k,p){MAT[k]=MAT[k].filter(x=>x!==p);renderMat()}
function matFt(p,on){MAT.ft=MAT.ft.filter(x=>x!==p);if(on)MAT.ft.push(p)}
try{$('inspecteur').value=localStorage.getItem('rfi_inspecteur')||''}catch(e){}
$('short').oninput=()=>{syncLong();autoDisc();updateName();refreshFiches()};$('desc_long').oninput=()=>{longEdited=true;if(MAT.kind)refreshFiches()};
for(const k of ['disc','num'])$(k).oninput=()=>{if(k==='disc'){discManual=true;$('discHint').textContent=''}updateName();refreshFiches()};
init().catch(e=>$('out').innerHTML=`<div class="msg err">${esc(e.message)}</div>`);
</script></body></html>"""


def sync_modeles():
    """Complète le dossier modeles/ (sans écraser vos modèles) et met à jour PLANS_MANQUANTS.txt."""
    cfg = load_config()
    files = scan_rfi_files(cfg["dossier_rfi"])
    rep = modeles.sync(files, cfg["dossier_rfi"])
    names = {s["code"]: os.path.basename(s["folder"]) for s in systems_summary(files)}
    modeles.write_missing(files, names)
    return rep


@app.route("/api/sync_modeles", methods=["POST"])
@reseau.local_only
def api_sync_modeles():
    return jsonify(sync_modeles())


if __name__ == "__main__":
    load_config()
    try:
        sync_modeles()
    except Exception as e:
        print("Mise à jour du dossier modeles impossible :", e)
    cfg = load_config()
    port = int(cfg.get("port", 5000))
    reseau_on = cfg.get("acces_reseau", True)  # false dans config.json = accessible seulement depuis ce PC
    host = "0.0.0.0" if reseau_on else "127.0.0.1"
    print(f"\n  Générateur RFI démarré.\n  Sur ce PC : http://127.0.0.1:{port}")
    if reseau_on:
        for ip in reseau.lan_ips():
            print(f"  Depuis les autres PC du réseau : http://{ip}:{port}")
    port_net = declarations.INTERNET_PORT
    print(f"  App chantier (téléphones) : entrée Internet sur ce PC, port {port_net} (à relier au tunnel)")
    print("  (laisser cette fenêtre ouverte ; la fermer arrête le générateur pour tout le monde)\n")
    os.environ["RFI_PORT"] = str(port)  # lien des notifications Windows
    threading.Timer(1.0, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    try:
        from waitress import serve
        # 2e entrée, seulement sur ce PC : le tunnel Internet y arrive ; seule l'app mobile y répond.
        # L'adresse réelle du téléphone vient de l'en-tête X-Forwarded-For posé par le tunnel.
        serve(app, listen=f"{host}:{port} 127.0.0.1:{port_net}", threads=8,
              trusted_proxy="127.0.0.1", trusted_proxy_headers={"x-forwarded-for"}, trusted_proxy_count=1,
              clear_untrusted_proxy_headers=True)
    except ImportError:
        app.run(host=host, port=port, debug=False, threaded=True)
