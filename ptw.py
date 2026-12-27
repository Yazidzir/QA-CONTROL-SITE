# -*- coding: utf-8 -*-
"""Génération des permis de travail (PTW) : modèle Word rempli puis converti en PDF par Word."""
import datetime as dt
import os
import re
import subprocess
import unicodedata
from copy import deepcopy

import docx
from flask import Blueprint, jsonify, render_template_string, request

import reseau

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_TEMPLATE = os.path.join(APP_DIR, "modeles", "PTW_modele.docx")
import chemins
DEFAULT_PTW_DIR = chemins.donnees("PTW", "PTW 2026")

EERR = ("-Doit être joint une évaluation des risques (EERR) et/ou analyse de sécurité du travail (AST) "
        "à la demande du permis de travail sera jointe.")
PRECAUTIONS = {
    "Ferraillage / coffrage": [EERR,
        "-Porter gants anti-coupures, protéger les extrémités de barres (capuchons).",
        "-Maintenir zone de travail propre, éliminer clous et bois épars",
        "-Contrôle du port des EPI",
        "-Induction HSE obligatoire pour tout nouveau recruté"],
    "Ferraillage + bétonnage (ciment)": [EERR,
        "-Porter gants anti-coupures, protéger les extrémités de barres (capuchons).",
        "-Maintenir zone de travail propre, éliminer clous et bois épars",
        "-Contrôle du port des EPI",
        "-Manipuler le ciment avec gants étanches et lunettes",
        "-Induction HSE obligatoire pour tout nouveau recruté"],
    "Général": [EERR,
        "-Maintenir zone de travail propre, éliminer clous et bois épars",
        "-Contrôle du port des EPI",
        "-Induction HSE obligatoire pour tout nouveau recruté"],
    "Chariot élévateur / déchargement": [EERR,
        "-Contrôle journalier du chariot          -Utilisation de la ceinture de sécurité",
        "-Respect de la charge maximale          -Port obligatoire des EPI",
        "-Respect des voies de circulation        -Limitation de vitesse",
        "-Maintien des fourches basses en déplacement"],
}
ZONES = [
    "champ photovoltaique", "champ photovoltaique (skid)", "champs photovoltaique (zone de dechargement)",
    "champs photovoltaique (zone de stockage)", "champs photovoltaiques (traveaux de bétonage)",
    "Zone Avant Poste", "Poste 30Kv", "poste 220Kv Batiment de relayage", "Batiment de commande",
    "Clôture zimmerman (ferraillage et coffrage)", "Batiment Administratif (ferraillage et coffrage)",
    "batiment Auxiliaires", "Batiment poste de garde", "Batiment atelier magasin", "guerites",
    "Bache a Eau", "Fosse septique et fosse Vidangable", "Travaux de de montage pylone sur la ligne 220kv",
]
ACTIVITES = ["Travaux à chaud", "Travail en hauteur", "Travail électriques", "Excavations", "Radiographie",
             "A froid", "Opérations de levage", "Entrée à l’espace confiné"]
HIGHLIGHT = "FFC000"

bp = Blueprint("ptw", __name__)
PTW_FILE_RE = re.compile(r"^(?:PTW\s*)?(\d{1,4})\s*-\s*(\d{4})", re.I)


# ---------------------------------------------------------------- outils Word
def unique_cells(row):
    out, prev = [], None
    for c in row.cells:
        if c._tc is not prev:
            out.append(c)
        prev = c._tc
    return out


def set_cell_text(cell, text, ref_run=None):
    """Écrit `text` dans la cellule en gardant la mise en forme du premier run (ou de ref_run)."""
    lines = str(text).split("\n")
    paras = cell.paragraphs
    first = paras[0]
    for extra in paras[1:]:
        extra._p.getparent().remove(extra._p)
    rpr = None
    if first.runs and first.runs[0]._r.rPr is not None:
        rpr = deepcopy(first.runs[0]._r.rPr)
    elif ref_run is not None and ref_run._r.rPr is not None:
        rpr = deepcopy(ref_run._r.rPr)
    for r in list(first.runs):
        r._r.getparent().remove(r._r)
    for i, line in enumerate(lines):
        p = first if i == 0 else None
        if p is None:
            new_p = deepcopy(first._p)
            for r in new_p.findall(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r"):
                r.getparent().remove(r)
            cell._tc.append(new_p)
            p = docx.text.paragraph.Paragraph(new_p, cell)
        run = p.add_run(line)
        if rpr is not None:
            run._r.insert(0, deepcopy(rpr))


def shade(cell, color):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def find_row(table, prefix, start=0):
    for i, row in enumerate(table.rows):
        if i < start:
            continue
        cells = unique_cells(row)
        if cells and cells[0].text.strip().lower().startswith(prefix.lower()):
            return i
    raise ValueError(f"Ligne « {prefix} » introuvable dans le modèle")


def fill_docx(template, out_docx, v):
    d = docx.Document(template)
    t = d.tables[0]
    rows = t.rows
    ref = None
    for c in unique_cells(rows[find_row(t, "Société")]):
        if c.paragraphs and c.paragraphs[0].runs:
            ref = c.paragraphs[0].runs[0]
    num_txt = f"{v['num']}/{v['year']}"

    # En-tête « PT N xx/aaaa »
    for s in d.sections:
        for ht in s.header.tables:
            for row in ht.rows:
                for c in unique_cells(row):
                    if c.text.strip().upper().startswith("PT N"):
                        set_cell_text(c, f"PT N {num_txt}")

    r = find_row(t, "Nº Permis")
    for i in range(r, r + 2):
        cells = unique_cells(rows[i])
        if len(cells) > 1 and cells[0].text.strip().startswith("Nº Permis"):
            set_cell_text(cells[1], num_txt, ref)

    # Activités à haut risque : cellule surlignée
    for row in rows[:4]:
        for c in unique_cells(row):
            if c.text.strip() in v.get("activites", []):
                shade(c, HIGHLIGHT)

    c = unique_cells(rows[find_row(t, "Société")])
    set_cell_text(c[1], v["societe"], ref)
    set_cell_text(c[3], v["demande_par"], ref)
    set_cell_text(c[5], v["date_demande"], ref)

    set_cell_text(unique_cells(rows[find_row(t, "Zone de")])[1], v["zone"], ref)

    r = find_row(t, "Le permis est demandé")
    c = unique_cells(rows[r + 1])
    set_cell_text(c[1], v["heure_debut"], ref)
    set_cell_text(c[2], v["date_debut"], ref)
    set_cell_text(c[4], v["heure_fin"], ref)
    set_cell_text(c[5], v["date_fin"], ref)

    r = find_row(t, "B. Précautions")
    set_cell_text(unique_cells(rows[r + 1])[0], v["precautions"], ref)

    r = find_row(t, "Signé (contrôleur")
    c = unique_cells(rows[r + 1])
    set_cell_text(c[3], v["date_autorisation"], ref)
    set_cell_text(c[4], v["heure_autorisation"], ref)
    set_cell_text(c[5], v["societe_autorisation"], ref)

    r = find_row(t, "D. Acceptation")
    r = find_row(t, "Signé", r)
    set_cell_text(unique_cells(rows[r + 1])[5], v["societe"], ref)

    r = find_row(t, "Signé (Gestionnaire")
    c = unique_cells(rows[r + 1])
    set_cell_text(c[3], v["date_autorisation"], ref)
    set_cell_text(c[4], v["heure_autorisation"], ref)
    set_cell_text(c[5], v["societe_validation"], ref)

    # Word impose un paragraphe après le tableau : sans réduction il crée une page 2 vide
    from docx.shared import Pt
    from docx.enum.text import WD_LINE_SPACING
    last = d.paragraphs[-1]
    if not last.text.strip():
        pf = last.paragraph_format
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        pf.line_spacing = Pt(1)
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        rpr = last._p.get_or_add_pPr().find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            last._p.get_or_add_pPr().append(rpr)
        for tag in ("w:sz", "w:szCs"):
            el = OxmlElement(tag)
            el.set(qn("w:val"), "2")
            rpr.append(el)

    d.save(out_docx)


def docx_to_pdf_many(pairs):
    """Convertit plusieurs .docx en PDF dans une seule session Word."""
    import json
    import tempfile
    for _, pdf in pairs:
        if os.path.exists(pdf):
            os.remove(pdf)
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as f:
        json.dump([{"i": a, "o": b} for a, b in pairs], f)
        listing = f.name
    ps = (
        "$ErrorActionPreference='Stop';"
        "$items=Get-Content -Raw -Encoding UTF8 $env:PTW_LIST | ConvertFrom-Json;"
        "$w=New-Object -ComObject Word.Application;$w.Visible=$false;$w.DisplayAlerts=0;"
        "try{foreach($it in $items){$d=$w.Documents.Open($it.i,$false,$true);$d.SaveAs([ref]$it.o,[ref]17);$d.Close($false)}}"
        "finally{$w.Quit();[void][Runtime.InteropServices.Marshal]::ReleaseComObject($w)}"
    )
    try:
        res = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                             env=dict(os.environ, PTW_LIST=listing), capture_output=True, text=True, errors="replace",
                             timeout=60 + 60 * len(pairs), creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    finally:
        os.remove(listing)
    # Les anciens PDF sont effacés avant : un PDF présent vient d'être fait. Si Word signale une erreur après coup
    # (à sa fermeture, par exemple), on garde le PDF au lieu de perdre la fiche ou le permis.
    missing = [o for _, o in pairs if not os.path.exists(o) or os.path.getsize(o) == 0]
    if missing:
        raise RuntimeError("Conversion PDF par Word impossible : " + (res.stderr or res.stdout).strip()[:300])


def docx_to_pdf(docx_path, pdf_path):
    docx_to_pdf_many([(docx_path, pdf_path)])


# ---------------------------------------------------------------- numérotation
def existing_permits(folder):
    out = []
    if not os.path.isdir(folder):
        return out
    for f in os.listdir(folder):
        if not f.lower().endswith(".pdf"):
            continue
        m = PTW_FILE_RE.match(f.strip())
        if m:
            out.append({"num": int(m.group(1)), "year": int(m.group(2)), "name": f,
                        "path": os.path.join(folder, f), "mtime": os.path.getmtime(os.path.join(folder, f))})
    return out


def next_number(folder, year):
    nums = [p["num"] for p in existing_permits(folder) if p["year"] == year]
    return (max(nums) + 1) if nums else 1


def ptw_config(load_config):
    cfg = load_config()
    return cfg.get("dossier_ptw", DEFAULT_PTW_DIR), cfg.get("modele_ptw", DEFAULT_TEMPLATE)


# ---------------------------------------------------------------- permis associé à un RFI
def week_bounds(day):
    """Semaine de chantier : du samedi au jeudi (un RFI du vendredi étend la fin au vendredi)."""
    start = day - dt.timedelta(days=(day.weekday() - 5) % 7)
    end = start + dt.timedelta(days=5)
    if day > end:
        end = day
    return start, end


DEFAULT_PRECAUTIONS = "Ferraillage / coffrage"


def zone_key(z):
    z = unicodedata.normalize("NFKD", str(z or "").lower()).encode("ascii", "ignore").decode()
    words = re.findall(r"[a-z0-9]+", z)
    return " ".join(w[:-1] if len(w) > 3 and w.endswith("s") else w for w in words)


INDEX_PATH = os.path.join(APP_DIR, "ptw_index.json")


def permit_index(folder):
    """Lit zone et dates de chaque PDF de permis (avec cache sur la date de modification)."""
    import json
    import pypdf
    try:
        with open(INDEX_PATH, encoding="utf-8") as f:
            cache = json.load(f)
    except (OSError, ValueError):
        cache = {}
    out, changed = [], False
    for p in existing_permits(folder):
        key = chemins.relatif(p["path"])  # relatif au dossier du générateur : le cache suit le dossier
        ent = cache.get(key) or cache.pop(p["path"], None)
        if not ent or ent.get("mtime") != p["mtime"]:
            ent = {"mtime": p["mtime"], "zone": "", "debut": None, "fin": None}
            try:
                t = "\n".join((pg.extract_text() or "") for pg in pypdf.PdfReader(p["path"]).pages)
                z = re.search(r"Zone de l.installation\s*:\s*(.*?)\n\s*Le permis", t, re.S)
                ent["zone"] = " ".join(z.group(1).split()) if z else ""
                ds = re.findall(r"\b\d{1,2}/\d{1,2}/\d{4}\b", t)
                if len(ds) >= 3:
                    ent["debut"], ent["fin"] = ds[1], ds[2]
            except Exception:
                pass
            cache[key] = ent
            changed = True
        out.append({**p, **{k: ent[k] for k in ("zone", "debut", "fin")}})
    if changed:
        with open(INDEX_PATH, "w", encoding="utf-8") as f:
            json.dump(cache, f, ensure_ascii=False)
    return out


def _d(s):
    try:
        return dt.datetime.strptime(s, "%d/%m/%Y").date()
    except (TypeError, ValueError):
        return None


def create_permit(load_config, num, start, end, zone, precautions, activites=(), suffixe="",
                  societe="Ozgun", demande_par="", heure_debut="8h00", heure_fin="18h00",
                  heure_autorisation="08h00", societe_autorisation="Sonalgaz", societe_validation="Ozgun"):
    folder, template = ptw_config(load_config)
    suffixe = re.sub(r'[\\/:*?"<>|\r\n\t]', " ", (suffixe or "").strip())
    base = f"{num}-{start.year}" + (f" {suffixe}" if suffixe else "")
    pdf_path = os.path.join(folder, base + ".pdf")
    word_dir = os.path.join(folder, "word")
    os.makedirs(word_dir, exist_ok=True)
    docx_path = os.path.join(word_dir, base + ".docx")
    f = lambda x: x.strftime("%d/%m/%Y")
    fill_docx(template, docx_path, {
        "num": num, "year": start.year, "societe": societe, "demande_par": demande_par,
        "date_demande": f(start), "zone": zone, "heure_debut": heure_debut, "date_debut": f(start),
        "heure_fin": heure_fin, "date_fin": f(end), "precautions": precautions,
        "date_autorisation": f(start), "heure_autorisation": heure_autorisation,
        "societe_autorisation": societe_autorisation, "societe_validation": societe_validation,
        "activites": list(activites),
    })
    docx_to_pdf(docx_path, pdf_path)
    return pdf_path, docx_path


def permits_on(load_config, day):
    """Permis dont la période couvre ce jour (toutes zones), du plus récent au plus ancien."""
    folder, _ = ptw_config(load_config)
    out = []
    for p in sorted(permit_index(folder), key=lambda x: (x["year"], x["num"]), reverse=True):
        d1, d2 = _d(p["debut"]), _d(p["fin"])
        if d1 and d2 and d1 <= day <= d2:
            out.append({"num": p["num"], "year": p["year"], "path": p["path"], "name": p["name"],
                        "zone": p["zone"], "debut": p["debut"], "fin": p["fin"]})
    return out


def find_permit(load_config, day, zone):
    """Permis existant qui couvre ce jour pour cette zone (celui que le RFI réutilisera), sinon None."""
    zk = zone_key(zone)
    return next((p for p in permits_on(load_config, day) if zone_key(p["zone"]) == zk), None)


def permit_for_rfi(load_config, rfi_date, zone, description, force_new=False, precaution_key=None):
    """Retourne le permis couvrant la date du RFI pour cette zone ; le crée s'il n'existe pas."""
    folder, _ = ptw_config(load_config)
    start, end = week_bounds(rfi_date)
    if not force_new:
        p = find_permit(load_config, rfi_date, zone)
        if p:
            return {"num": p["num"], "year": p["year"], "path": p["path"], "reused": True,
                    "zone": p["zone"], "debut": p["debut"], "fin": p["fin"]}
    key = precaution_key if precaution_key in PRECAUTIONS else DEFAULT_PRECAUTIONS
    num = next_number(folder, start.year)
    pdf_path, _ = create_permit(load_config, num, start, end, zone, "\n".join(PRECAUTIONS[key]))
    return {"num": num, "year": start.year, "path": pdf_path, "reused": False, "zone": zone,
            "debut": start.strftime("%d/%m/%Y"), "fin": end.strftime("%d/%m/%Y"), "precautions": key}


# ---------------------------------------------------------------- contrôle des PDF existants
def controle(load_config):
    import pypdf
    folder, _ = ptw_config(load_config)
    issues = []
    for p in sorted(existing_permits(folder), key=lambda x: (x["year"], x["num"])):
        try:
            t = "\n".join((pg.extract_text() or "") for pg in pypdf.PdfReader(p["path"]).pages)
        except Exception as e:
            issues.append(("erreur", p, f"PDF illisible ({e})"))
            continue
        m = re.search(r"Permis\s*:\s*(\d+)\s*/\s*(\d{4})", t)
        if m and (int(m.group(1)), int(m.group(2))) != (p["num"], p["year"]):
            issues.append(("erreur", p, f"Le fichier s'appelle {p['num']}-{p['year']} mais le permis porte le n° {m.group(1)}/{m.group(2)}"))
        dates = re.findall(r"\b(\d{1,2})/(\d{1,2})/(\d{4})\b", t)
        if dates:
            try:
                first = dt.date(int(dates[0][2]), int(dates[0][1]), int(dates[0][0]))
                created = dt.date.fromtimestamp(p["mtime"])
                if (created - first).days > 20:
                    issues.append(("attention", p, f"Permis daté du {first:%d/%m/%Y} mais fichier enregistré le {created:%d/%m/%Y} : dates non mises à jour ?"))
            except ValueError:
                pass
    by_num = {}
    for p in existing_permits(folder):
        by_num.setdefault((p["num"], p["year"]), []).append(p)
    for (n, y), items in sorted(by_num.items()):
        if len(items) > 1:
            issues.append(("info", items[0], f"{len(items)} fichiers pour le n° {n}-{y} : " + " ; ".join(i["name"] for i in items)))
    for y in {p["year"] for p in existing_permits(folder)}:
        nums = sorted({p["num"] for p in existing_permits(folder) if p["year"] == y})
        missing = sorted(set(range(nums[0], nums[-1] + 1)) - set(nums))
        if missing:
            issues.append(("attention", {"num": None, "year": y, "path": folder},
                           f"Numéros de permis {y} absents du dossier : " + ", ".join(map(str, missing))))
    return [{"gravite": g, "categorie": "Permis de travail", "code": "PTW", "num": p["num"],
             "message": msg, "fichiers": [os.path.basename(p["path"])] if p["num"] else []} for g, p, msg in issues]


# ---------------------------------------------------------------- routes
def register(app, load_config):
    @bp.route("/ptw")
    def ptw_page():
        return render_template_string(PAGE)

    @bp.route("/api/ptw/init")
    def ptw_init():
        folder, template = ptw_config(load_config)
        year = dt.date.today().year
        recent = sorted(existing_permits(folder), key=lambda p: (p["year"], p["num"]), reverse=True)[:12]
        return jsonify({"folder": folder, "template": template, "template_ok": os.path.exists(template),
                        "next": next_number(folder, year), "year": year, "zones": ZONES,
                        "precautions": {k: "\n".join(v) for k, v in PRECAUTIONS.items()},
                        "activites": ACTIVITES,
                        "recent": [{"num": p["num"], "year": p["year"], "name": p["name"]} for p in recent]})

    @bp.route("/api/ptw/generate", methods=["POST"])
    def ptw_generate():
        folder, template = ptw_config(load_config)
        d = request.get_json()
        try:
            num = int(d["num"])
            start = dt.datetime.strptime(d["date_debut"], "%Y-%m-%d").date()
            end = dt.datetime.strptime(d["date_fin"], "%Y-%m-%d").date()
        except (KeyError, ValueError):
            return jsonify({"error": "Numéro ou dates invalides"}), 400
        if end < start:
            return jsonify({"error": "La date de fin est avant la date de début"}), 400
        if (end - start).days > 7:
            return jsonify({"error": "Un permis est limité à 1 semaine maximum"}), 400
        if not (d.get("zone") or "").strip():
            return jsonify({"error": "La zone est obligatoire"}), 400
        year = start.year
        if not d.get("overwrite"):
            clash = [p["name"] for p in existing_permits(folder) if p["num"] == num and p["year"] == year]
            if clash:
                return jsonify({"error": f"Le permis n° {num}/{year} existe déjà : {', '.join(clash)}", "exists": True}), 409
        opts = {k: d[k] for k in ("societe", "demande_par", "heure_debut", "heure_fin", "heure_autorisation",
                                  "societe_autorisation", "societe_validation") if d.get(k) is not None}
        try:
            with reseau.LOCK:  # Word (COM) et numérotation partagés avec la génération des RFI
                pdf_path, docx_path = create_permit(load_config, num, start, end, d["zone"].strip(),
                                                    d.get("precautions", "").strip(), d.get("activites", []),
                                                    d.get("suffixe", ""), **opts)
        except Exception as e:
            return jsonify({"error": str(e)}), 500
        res = {"path": pdf_path, "docx": docx_path, "name": os.path.basename(pdf_path)}
        import auth
        auth.log_action("permis créé", f"{num}/{year} {d['zone'].strip()}")
        if d.get("open_after"):
            reseau.open_after(pdf_path, res)
        return jsonify(res)

    @bp.route("/api/ptw/open", methods=["POST"])
    def ptw_open():
        load_config()
        return reseau.deliver(os.path.abspath(request.get_json().get("path", "")))

    app.register_blueprint(bp)


PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Permis de travail</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--ok:#16794a;--warn:#b25b00;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header a{color:#cfd6e4;text-decoration:none;border:1px solid #485166;border-radius:6px;padding:6px 10px}
header .sp{flex:1}
main{max-width:1200px;margin:0 auto;padding:20px;display:grid;grid-template-columns:minmax(0,1fr) 320px;gap:20px}
@media(max-width:900px){main{grid-template-columns:1fr}}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:18px 20px;margin-bottom:20px}
.card h2{font-size:15px;margin:0 0 14px;font-weight:600}
label{display:block;font-size:12px;color:var(--mut);margin:0 0 4px;font-weight:600;text-transform:uppercase;letter-spacing:.03em}
input,select,textarea{width:100%;padding:8px 10px;border:1px solid var(--line);border-radius:6px;font:inherit;background:#fff;color:inherit}
textarea{resize:vertical}
.row{display:grid;gap:12px;margin-bottom:12px}.c2{grid-template-columns:1fr 1fr}.c3{grid-template-columns:1fr 1fr 1fr}.c4{grid-template-columns:1fr 1fr 1fr 1fr}
@media(max-width:600px){.c2,.c3,.c4{grid-template-columns:1fr}}
.f{margin-bottom:12px}
.acts{display:flex;flex-wrap:wrap;gap:8px 16px;margin-bottom:12px}.acts label{display:flex;gap:6px;align-items:center;text-transform:none;font-size:13px;color:var(--ink);font-weight:400;letter-spacing:0}
.acts input{width:auto}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:10px 18px;font:inherit;font-weight:600;cursor:pointer}.btn:disabled{opacity:.5}
.msg{padding:10px 12px;border-radius:6px;margin-top:12px;font-size:13px}.msg a{color:inherit;font-weight:600;cursor:pointer;text-decoration:underline}
.msg.ok{background:#e7f6ee;color:var(--ok)}.msg.err{background:#fdecea;color:var(--err)}.msg.warn{background:#fff4e5;color:var(--warn)}
table{width:100%;border-collapse:collapse;font-size:12.5px}td{padding:6px 4px;border-bottom:1px solid var(--line)}
.small{font-size:12px;color:var(--mut)}
</style></head><body>
<header><h1>Permis de travail (PTW)</h1><span class="sp"></span><a href="/">← Générateur de RFI</a>&nbsp;&nbsp;<a href="/permis-rfi">Permis d'un RFI (depuis le registre)</a>&nbsp;&nbsp;<a href="/permis">Registre des permis</a>&nbsp;&nbsp;<a href="/logout">Déconnexion</a></header>
<main><div>
<div class="card"><h2>Nouveau permis</h2>
 <div class="row c4">
  <div><label>N° permis</label><input id="num" type="number" min="1"></div>
  <div><label>Date début</label><input id="date_debut" type="date"></div>
  <div><label>Date fin (max 1 sem.)</label><input id="date_fin" type="date"></div>
  <div><label>Suffixe du fichier</label><input id="suffixe" placeholder="ex. avant poste"></div>
 </div>
 <div class="f"><label>Zone de l'installation</label><input id="zone" list="zones" placeholder="ex. champ photovoltaique (skid)"><datalist id="zones"></datalist></div>
 <div class="row c3">
  <div><label>Société demandeuse</label><input id="societe" value="Ozgun"></div>
  <div><label>Demandé par</label><input id="demande_par"></div>
  <div><label>Heures</label><div style="display:flex;gap:6px"><input id="heure_debut" value="8h00"><input id="heure_fin" value="18h00"></div></div>
 </div>
 <label>Activités à haut risque (cellule surlignée sur le permis)</label><div class="acts" id="acts"></div>
 <div class="f"><label>Précautions</label><select id="precType" style="margin-bottom:6px"></select><textarea id="precautions" rows="6"></textarea></div>
 <details><summary class="small" style="cursor:pointer;margin-bottom:10px">Signatures (C. Autorisation / E. Validation)</summary>
  <div class="row c3"><div><label>Heure autorisation</label><input id="heure_autorisation" value="08h00"></div>
  <div><label>Société autorisation</label><input id="societe_autorisation" value="Sonalgaz"></div>
  <div><label>Société validation</label><input id="societe_validation" value="Ozgun"></div></div>
 </details>
 <div class="acts"><label><input type="checkbox" id="open_after" checked> Ouvrir le PDF après création</label></div>
 <button class="btn" id="go" onclick="gen()">Générer le permis (PDF)</button>
 <div id="out"></div>
</div></div>
<aside><div class="card"><h2>Derniers permis</h2><table id="recent"></table><div class="small" id="folder" style="margin-top:10px;word-break:break-all"></div></div></aside>
</main>
<script>
const $=id=>document.getElementById(id);let INIT;
const esc=s=>String(s??'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const api=async(u,o)=>{const r=await fetch(u,o);if(r.status===401){location.href='/login';throw new Error('Session expirée')}const j=await r.json();if(!r.ok)throw Object.assign(new Error(j.error||r.status),{status:r.status});return j};
const iso=d=>new Date(d.getTime()-d.getTimezoneOffset()*60000).toISOString().slice(0,10);
async function init(){
  INIT=await api('/api/ptw/init');
  $('num').value=INIT.next;
  const s=new Date();$('date_debut').value=iso(s);setEnd();
  $('zones').innerHTML=INIT.zones.map(z=>`<option value="${esc(z)}">`).join('');
  $('acts').innerHTML=INIT.activites.map(a=>`<label><input type="checkbox" value="${esc(a)}"> ${esc(a)}</label>`).join('');
  $('precType').innerHTML=Object.keys(INIT.precautions).map(k=>`<option>${esc(k)}</option>`).join('');
  $('precType').onchange=()=>$('precautions').value=INIT.precautions[$('precType').value];$('precType').onchange();
  $('recent').innerHTML=INIT.recent.map(p=>`<tr><td><b>${p.num}/${p.year}</b></td><td class="small">${esc(p.name)}</td></tr>`).join('');
  $('folder').textContent='Dossier : '+INIT.folder;
  if(!INIT.template_ok)$('out').innerHTML='<div class="msg err">Modèle Word introuvable : '+esc(INIT.template)+'</div>';
}
function setEnd(){const d=new Date($('date_debut').value);d.setDate(d.getDate()+5);$('date_fin').value=iso(d)}
$('date_debut').onchange=setEnd;
async function gen(overwrite=false){
  const b={overwrite,activites:[...document.querySelectorAll('#acts input:checked')].map(i=>i.value),open_after:$('open_after').checked};
  for(const k of ['num','date_debut','date_fin','suffixe','zone','societe','demande_par','heure_debut','heure_fin','precautions','heure_autorisation','societe_autorisation','societe_validation'])b[k]=$(k).value;
  $('go').disabled=true;$('out').innerHTML='<div class="msg warn">Création du PDF par Word…</div>';
  try{const r=await api('/api/ptw/generate',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b)});
    $('out').innerHTML=`<div class="msg ok">✔ Permis créé : <a onclick='op(${JSON.stringify(r.path)})'>${esc(r.name)}</a> · <a onclick='op(${JSON.stringify(r.docx)})'>version Word</a></div>`;
    if(r.open_url)window.open(r.open_url,'_blank');
    const keepZone=$('zone').value;await init();$('zone').value=keepZone;
  }catch(e){$('out').innerHTML=e.status===409?`<div class="msg warn">${esc(e.message)} <a onclick="gen(true)">Remplacer</a></div>`:`<div class="msg err">${esc(e.message)}</div>`}
  finally{$('go').disabled=false}
}
const op=p=>api('/api/ptw/open',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({path:p})}).then(r=>{if(r&&r.url)window.open(r.url,'_blank')}).catch(e=>alert(e.message));
init().catch(e=>$('out').innerHTML=`<div class="msg err">${esc(e.message)}</div>`);
</script></body></html>"""
