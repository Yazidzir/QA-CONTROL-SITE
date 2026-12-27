# -*- coding: utf-8 -*-
"""Fiches de contrôle QA/QC jointes au RFI : choix selon le type de travail, remplissage, conversion PDF."""
import glob
import os
import re
import unicodedata

import docx
import modeles
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt

APP_DIR = os.path.dirname(os.path.abspath(__file__))

PATTERNS = {
    "coffrage": "Fiche de contr*Coffrage*.docx",
    "topo": "Fiche*implantation topographique*.docx",
    "f1": "Fiche de contr*F1*.docx",
}
LABELS = {
    "coffrage": "Fiche d'inspection – Contrôle du coffrage et ferraillage",
    "topo": "Fiche d'inspection – Contrôle de l'implantation topographique",
    "f1": "Fiche d'inspection – Finitions superficielles du béton (F1)",
    "N01M": "Fiche de contrôle N°01 – Réception des modules photovoltaïques",
    "N01S": "Fiche de contrôle N°1 – Réception du matériel des structures porteuses",
    "N02": "Fiche de contrôle N°02 – Alignement des poteaux",
    "N03": "Fiche de contrôle N°03 – Montage des pannes",
    "N04": "Fiche de contrôle N°04 – Montage des traverses",
    "N05": "Fiche de contrôle N°05 – Connecteurs et bracons",
}
# les plans à joindre par type de travail sont dans modeles/plans.json (voir modeles.py)

CO = "☐ O ☐ N"
CHECKLISTS = {
    "N02": {
        "titre": ["FICHE DE CONTRÔLE N°02 – ALIGNEMENT DES POTEAUX"],
        "inspection": "Alignement et verticalité des poteaux",
        "head": ["Date", "Zone / Champ", "Inspecteur"],
        "cols": ["Point de Contrôle", "Méthode de Vérification", "Tolérance admise", "Résultat", "Conformité (O/N)"],
        "rows": [("Écart horizontal / planimétrie", "Mesure corde / ruban", "±10 mm"),
                 ("Inclinaison Est–Ouest", "Niveau à bulle", "±2°"),
                 ("Inclinaison Nord–Sud", "Niveau à bulle", "±2°"),
                 ("Hauteur (altimétrie)", "Mètre ruban / niveau", "±50 mm"),
                 ("Rotation / torsion", "Contrôle visuel / calibre d'angle", "≤7°")],
        "conclusion": ["Conforme", "Non conforme", "Correctif requis"],
    },
    "N03": {
        "titre": ["FICHE DE CONTRÔLE N°03 – MONTAGE DES PANNES"],
        "inspection": "Alignement et fixation des pannes",
        "head": ["Date", "Zone / Champ", "Inspecteur"],
        "cols": ["Point de Contrôle", "Méthode de Vérification", "Tolérance admise", "Résultat", "Conformité (O/N)"],
        "rows": [("Angle entre poteaux et panne", "Rapporteur / corde", "90° ±1°"),
                 ("Inclinaison de la panne", "Niveau à bulle", "±1°"),
                 ("Serrage des boulons M16", "Clé dynamométrique", "167 ±4 Nm"),
                 ("Alignement visuel", "Inspection visuel", "OK / NON OK")],
        "conclusion": ["Conforme", "Non conforme", "Correctif requis"],
    },
    "N04": {
        "titre": ["FICHE DE CONTRÔLE N°04 – MONTAGE DES TRAVERSES"],
        "inspection": "Alignement et fixation des Traverses",
        "head": ["Date", "Zone / Champ", "Inspecteur"],
        "cols": ["Point de Contrôle", "Méthode", "Tolérance", "Résultat", "Conformité"],
        "rows": [("Écart entre traverses", "Mètre ruban / JIG", "±5 mm"),
                 ("Serrage boulons M12", "Clé dynamométrique", "68 ±3 Nm"),
                 ("Alignement visuel", "Inspection visuelle", "Aucun écart"),
                 ("Propreté avant montage", "Inspection visuelle", "Conforme")],
        "conclusion": ["Conforme", "Non conforme", "Correctif requis"],
    },
    "N05": {
        "titre": ["FICHE DE CONTRÔLE N°05 – CONNECTEURS ET BRACONS"],
        "inspection": "Serrage et alignement des connecteurs et bracons",
        "head": ["Date", "Zone / Champ", "Inspecteur"],
        "cols": ["Point de Contrôle", "Méthode de Vérification", "Tolérance / Critère", "Résultat", "Conformité (O/N)"],
        "rows": [("Fixation des connecteurs U", "Inspection visuelle", "Aucun jeu / aligné"),
                 ("Serrage M12 connecteurs", "Clé dynamométrique", "68 ±3 Nm"),
                 ("Serrage M10 bracons", "Clé dynamométrique", "39 ±2 Nm"),
                 ("Angle bracon/panne", "Rapporteur", "±2°")],
        "conclusion": ["Conforme", "Non conforme", "Correctif requis"],
    },
    "N01S": {
        "titre": ["FICHE DE CONTRÔLE N°1 – RÉCEPTION DU MATÉRIEL DES STRUCTURES PORTEUSES"],
        "inspection": "Réception du matériel des structures porteuses",
        "head": ["Date", "Bon de livraison N°", "Zone de stockage", "Inspecteur"],
        "cols": ["Point de Contrôle", "Méthode de Vérification", "Critère", "Conformité (O/N)"],
        "rows": [("Quantités livrées", "Comptage / BL", "Conforme BL"),
                 ("Références poteaux / pannes / traverses", "Vérif. Marquage / FT", "Conforme plans approuvés"),
                 ("État général (chocs, déformations)", "Inspection visuelle", "Aucun défaut majeur"),
                 ("Revêtement / galvanisation", "Inspection visuelle", "Couche intacte, sans écaillage"),
                 ("Boulonnerie", "Vérif. Visuelle / FT", "Classe & dimensions conformes"),
                 ("Certificats matière / galvanisation", "Revue documentaire", "Fournis et valides"),
                 ("Conditions de stockage", "Inspection visuelle", "Hors sol, protégé")],
        "conclusion": ["Conforme", "Non conforme", "Mise en quarantaine requise"],
    },
    "N01M": {
        "titre": ["FICHE DE CONTRÔLE N°01", "RÉCEPTION DU MATÉRIEL – MODULES PHOTOVOLTAÏQUES"],
        "inspection": "Réception des modules photovoltaïques",
        "head": ["Date", "Fournisseur", "Bon de livraison N°", "Inspecteur"],
        "cols": ["Point de contrôle", "Méthode", "Critère / Tolérance", "Conformité"],
        "rows": [("Inspection visuelle modules (verre, cadre)", "Inspection visuelle", "Aucun dommage"),
                 ("Référence & modèle", "Datasheet / BL", "Conforme contrat"),
                 ("Puissance nominale", "Datasheet fabricant", "Conforme commande"),
                 ("Quantité livrée", "Packing list", "Conforme BL"),
                 ("État emballage", "Inspection visuelle", "Intacts"),
                 ("Certificats qualité", "Revue documentaire", "Fournis & valides"),
                 ("Conditions stockage", "Inspection", "Vertical / protégé")],
        "conclusion": ["Conforme", "Non conforme", "Correctif requis"],
    },
}


def _n(s):
    return unicodedata.normalize("NFKD", str(s or "").lower()).encode("ascii", "ignore").decode()


def detect(code, text):
    """Type de travail → (clé, liste de fiches). Les fiches 'docx:*' viennent des dossiers d'ouvrage."""
    t = _n(text)
    if code == "212":
        if "inspection mecanique" in t or "montage des structures" in t:
            return "gm", ["N03", "N04", "N05"]
        if "micropieux" in t and "fouille" not in t:  # fond de fouille : pas la fiche de bétonnage N°02
            return "micropieux", ["N02"]
        if "reception" in t and re.search(r"panneau|module", t):
            return "modules", ["N01M"]
        if "reception" in t and re.search(r"materiel|structure", t):
            return "structure", ["N01S"]
    if re.search(r"implantation|topograph", t):
        return "topo", ["docx:topo"]
    if re.search(r"decoffrage|superficiel|finition|surface", t):
        return "f1", ["docx:f1"]
    if re.search(r"coffrage|ferraill|longrine|semelle|radier|voile|dalle|poteau|acrot|chainage|embase", t):
        return "coffrage", ["docx:coffrage"]
    return None, []


def find_template(kind, folder, root, code=""):
    """Fiche Word : d'abord modeles/fiches/<code>, puis le dossier de l'ouvrage ;
    sinon celle d'un autre ouvrage (marquée 'empruntée')."""
    pat = PATTERNS[kind]
    own = modeles.fiche_templates(pat, code) if code else []
    own = own or [f for f in glob.glob(os.path.join(folder, pat)) if not os.path.basename(f).startswith("~$")]
    if own:
        return max(own, key=os.path.getmtime), False
    other = modeles.fiche_templates(pat) or \
        [f for f in glob.glob(os.path.join(root, "**", pat), recursive=True) if not os.path.basename(f).startswith("~$")]
    if other:
        return max(other, key=os.path.getmtime), True
    return None, False


def list_plans(folder, code=""):
    """Plans proposés : ceux de modeles/plans/<code> puis les PDF du dossier de l'ouvrage (hors RFI et fiches)."""
    out = modeles.plan_files(code) if code else []
    for f in sorted(os.listdir(folder)) if os.path.isdir(folder) else []:
        if f.lower().endswith(".pdf") and not re.match(r"(?i)(copie de )?rfi|.*fiche", f) and f not in out:
            out.append(f)
    return out


def zone_from_text(text):
    m = re.search(r"champs?\s+(\d{1,2}(?:\s*[A-Z]\b)?)", text)
    return " ".join(m.group(1).split()) if m else ""


def ouvrage_800(text):
    """Ligne « Ouvrage / Bâtiment » des fiches de l'ouvrage 800 selon le bâtiment cité dans l'objet du RFI,
    sinon None. Le bâtiment de commande et celui de relayage passent avant « poste 220 kV »
    (« bâtiment relayage poste 220kv » = bâtiment de relayage)."""
    t = _n(text)
    if "commande" in t:
        return "Zone Avant-Poste (Bâtiment de commande)"
    if "relayage" in t:
        return "Zone Avant-Poste (Bâtiment de relayage)"
    if re.search(r"220\s*kv|poste|\bfuts?\b|massif|\bm(pc|cp|pjdb)\b", t):
        return "Zone Avant-Poste (Poste 220 kV)"
    return None


def plan(code, short, folder, root):
    kind, fiches = detect(code, short)
    items = []
    for f in fiches:
        if f.startswith("docx:"):
            k = f[5:]
            path, borrowed = find_template(k, folder, root, code)
            if path:
                items.append({"id": f, "label": LABELS[k], "template": path, "borrowed": borrowed})
        else:
            items.append({"id": f, "label": LABELS[f], "template": None, "borrowed": False})
    plans = list_plans(folder, code)
    wkey, wlabel = modeles.work_type(code, short)
    return {"kind": kind, "fiches": items, "plans": plans, "travail": wlabel, "code": code,
            "ouvrage": ouvrage_800(short) if code == "800" else None,
            "default_plans": [p for p in modeles.plans_for(code, wkey) if p in plans]}


# ---------------------------------------------------------------- Word : remplacement en gardant la mise en forme
def all_paragraphs(d):
    for p in d.paragraphs:
        yield p
    for t in d.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    yield p


def sub_in_paragraph(p, pattern, repl):
    runs = p.runs
    text = "".join(r.text for r in runs)
    m = re.search(pattern, text)
    if not m:
        return False
    new = m.expand(repl)
    start, end = m.span()
    pos, first = 0, True
    for r in runs:
        t = r.text
        a, b = pos, pos + len(t)
        pos = b
        if b < start or a > end or (a == b):
            continue
        s0, e0 = max(start, a) - a, min(end, b) - a
        if first:
            r.text = t[:s0] + new + t[e0:]
            first = False
        else:
            r.text = t[:s0] + t[e0:]
    return True


def first_sub(d, pattern, repl):
    for p in all_paragraphs(d):
        if sub_in_paragraph(p, pattern, repl):
            return True
    return False


def coord_guerites(short):
    """Points d'implantation (4 coins de la guérite + 4 du massif M1) des guérites citées dans l'objet d'un RFI
    de l'ouvrage 280, d'après guerites/coordonnees.json. Retourne (lignes, numéros) ; lignes vides si l'objet
    ne donne pas les numéros (« 4 guerites »)."""
    import guerites
    nums = guerites.numeros(short)
    c = guerites._load(guerites.COORD, None)
    if not nums or not c:
        return [], nums
    rows = []
    for n in nums:
        g = c["guerites"].get(str(n))
        if not g:
            continue
        for elem, cle in (("G", "guerite"), ("M", "massif")):
            for p in g[cle]:
                pt = p["pt"] if not p["pt"].startswith("(") else "calculé"
                rows.append((f"{elem}{n:02d}-{pt}", f"{p['x']:.3f}", f"{p['y']:.3f}"))
    return rows, nums


def fill_coordinates(d, rows):
    """Remplit le tableau « Point de Repère / X / Y » : une ligne par point (les lignes du modèle sont reprises
    pour garder la mise en forme, et dupliquées au besoin)."""
    import copy
    for t in d.tables:
        if not (t.rows and "Point de Rep" in t.rows[0].cells[0].text):
            continue
        body = list(t.rows[1:])
        modele = body[0]._tr
        for r in body:
            t._tbl.remove(r._tr)
        for txt in rows:
            tr = copy.deepcopy(modele)
            t._tbl.append(tr)
            row = t.rows[-1]
            for ci, val in enumerate(txt):
                ps = row.cells[ci].paragraphs
                runs = [r for p in ps for r in p.runs]
                if runs:
                    runs[0].text = val
                    for r in runs[1:]:
                        r.text = ""
                else:
                    ps[0].add_run(val)
            for c in row.cells[3:4]:
                for p in c.paragraphs:
                    for r in p.runs:
                        r.text = ""
        return True
    return False


def fill_word_fiche(template, out, rfi_ref, date_str, skid=None, ouvrage=None, inspecteur=None, coords=None):
    d = docx.Document(template)
    notes = []
    first_sub(d, r"(RFI\s*N°\s*:?)[ \t /]*", r"\1 " + rfi_ref)
    first_sub(d, r"(Date\s*:)[ \t /\.\d]*", r"\1 " + date_str + " ")
    if ouvrage:
        first_sub(d, r"(Ouvrage\s*/\s*B[âa]timent\s*:)[^\n]*", r"\1 " + ouvrage)
    if inspecteur:
        first_sub(d, r"(Inspecteur QA/QC\s*:)[ \t \._]*(?=\n|$)", r"\1 " + inspecteur)
    if skid:
        for p in all_paragraphs(d):
            txt = "".join(r.text for r in p.runs)
            m = re.search(r"SKID\s*0?(\d+)", txt, re.I)
            if "Ouvrage" in txt and m:
                if int(m.group(1)) != int(skid):
                    sub_in_paragraph(p, r"SKID\s*0?\d+", f"SKID {int(skid):02d}")
                    clear_coordinates(d)
                    notes.append(f"Coordonnées vidées : le modèle était celui du SKID {m.group(1)}")
                break
    if coords is not None:
        if coords:
            fill_coordinates(d, coords)
            if len(coords) <= 10:
                compacter_fin(d)
        else:
            clear_coordinates(d)
    d.save(out)
    return notes


def compacter_fin(d):
    """Fiche d'une seule guérite : resserre la fin (paragraphes vides, interligne des signatures) pour que
    les signatures restent sur la même page que le tableau."""
    from docx.shared import Pt as _Pt
    vu_tableau = False
    for el in list(d.element.body.iterchildren()):
        tag = el.tag.split("}")[1]
        if tag == "tbl":
            vu_tableau = True
            continue
        if not vu_tableau or tag != "p":
            continue
        txt = "".join(x.text or "" for x in el.iter() if x.tag.endswith("}t")).strip()
        has_br = any(x.tag.endswith("}br") for x in el.iter())
        if not txt and not has_br:
            el.getparent().remove(el)
    for p in d.paragraphs:
        if "Chef Topographe" in p.text or "SIGNATURES" in p.text or "CONCLUSION" in p.text:
            pf = p.paragraph_format
            pf.space_before = _Pt(4)
            pf.space_after = _Pt(2)
            pf.line_spacing = 1.15


def clear_coordinates(d):
    for t in d.tables:
        if t.rows and "Point de Rep" in t.rows[0].cells[0].text:
            for row in t.rows[1:]:
                for c in row.cells[1:4]:
                    for p in c.paragraphs:
                        for r in p.runs:
                            r.text = ""


def build_checklist(key, out, date_str, zone, inspecteur):
    spec = CHECKLISTS[key]
    d = docx.Document()
    st = d.styles["Normal"]
    st.font.name = "Arial"
    st.font.size = Pt(10)
    sec = d.sections[0]
    sec.top_margin = sec.bottom_margin = Pt(50)
    for line in spec["titre"]:
        p = d.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(line)
        r.bold = True
        r.font.size = Pt(12)
    values = {"Date": date_str, "Zone / Champ": zone, "Zone de stockage": "", "Inspecteur": inspecteur or "",
              "Fournisseur": "", "Bon de livraison N°": ""}
    lines = [("Projet", "Hassi Delaa Photovoltaic Power Plant 316,80 MW"), ("Entreprise", "Özgün İnşaat"),
             ("Inspection", spec["inspection"])] + [(h, values.get(h) or "_" * 28) for h in spec["head"]]
    for k, v in lines:
        p = d.add_paragraph()
        p.paragraph_format.space_after = Pt(2)
        p.add_run(f"{k} : ").bold = True
        p.add_run(v)
    d.add_paragraph()
    t = d.add_table(rows=1, cols=len(spec["cols"]))
    t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, spec["cols"]):
        c.text = h
        c.paragraphs[0].runs[0].bold = True
    for row in spec["rows"]:
        cells = t.add_row().cells
        vals = list(row) + ([""] if len(spec["cols"]) == 5 else []) + [CO]
        for c, v in zip(cells, vals):
            c.text = v
    d.add_paragraph()
    p = d.add_paragraph()
    p.add_run("Observation / Commentaire :").bold = True
    d.add_paragraph("_" * 72)
    p = d.add_paragraph()
    p.add_run("Conclusion :").bold = True
    d.add_paragraph("        ".join("☐ " + c for c in spec["conclusion"]))
    p = d.add_paragraph()
    p.add_run("Signatures :").bold = True
    d.add_paragraph("Inspecteur QA/QC ______________   |   Chef de Chantier ______________   |   SE / Client ______________")
    d.save(out)


def prepare(fiche_plan, work_dir, base, rfi_ref, date_str, short, inspecteur, docx_to_pdf_many):
    """Crée les fiches Word remplies puis les convertit en PDF. Retourne (pdfs, docx, notes)."""
    os.makedirs(work_dir, exist_ok=True)
    pairs, notes, docs = [], [], []
    zone = zone_from_text(short)
    skid = re.search(r"SKID\s*0?(\d+)", short, re.I)
    for i, f in enumerate(fiche_plan["fiches"], 1):
        out_docx = os.path.join(work_dir, f"{base[:80]}_fiche{i}.docx")
        if f["template"]:
            ouvrage = fiche_plan.get("ouvrage")
            if fiche_plan.get("code") == "800" and not ouvrage:
                ouvrage = "Zone Avant-Poste"
                notes.append(f"{f['label']} : bâtiment non reconnu dans l'objet (commande, relayage ou poste 220 kV ?) "
                             "– la fiche indique seulement « Zone Avant-Poste », à compléter")
            if f["borrowed"]:
                notes.append(f"{f['label']} : pas de modèle dans le dossier de l'ouvrage, modèle repris de "
                             f"« {os.path.basename(os.path.dirname(f['template']))} » (vérifiez Ouvrage et PCQ)")
            if f["id"] == "docx:topo":
                import implantation
                k = implantation.key_from_ref(rfi_ref)
                saisie = implantation.fiche_enregistree(k) if k else None
                mod = implantation.modele(None) if saisie else None
                if saisie and mod:
                    implantation.remplir(saisie, out_docx, mod, rfi_ref=rfi_ref, date_str=date_str)
                    notes.append(f"{f['label']} : fiche remplie dans la page « Implantation » "
                                 f"({len(saisie.get('points') or [])} points)")
                    docs.append(out_docx)
                    pairs.append((out_docx, os.path.splitext(out_docx)[0] + ".pdf"))
                    continue
            coords = None
            if fiche_plan.get("code") == "280" and f["id"] == "docx:topo":
                coords, nums = coord_guerites(short)
                if coords:
                    notes.append(f"{f['label']} : une fiche par guérite ({', '.join(f'{n:02d}' for n in nums)}), "
                                 "coordonnées guérite + massif M1 reprises du fichier sentry_box.txt")
                    for n in nums:
                        lignes = [r for r in coords if r[0][1:3] == f"{n:02d}"]
                        if not lignes:
                            continue
                        out_g = os.path.join(work_dir, f"{base[:70]}_fiche{i}_G{n:02d}.docx")
                        notes += fill_word_fiche(f["template"], out_g, rfi_ref, date_str, ouvrage=f"Guérite {n:02d}",
                                                 inspecteur=inspecteur, coords=lignes)
                        docs.append(out_g)
                        pairs.append((out_g, os.path.splitext(out_g)[0] + ".pdf"))
                    continue
                else:
                    notes.append(f"{f['label']} : n° des guérites absents de l'objet – tableau des coordonnées vidé, "
                                 "à compléter (ou écrivez les n° dans l'objet, ex. « (05-06) »)")
            notes += fill_word_fiche(f["template"], out_docx, rfi_ref, date_str,
                                     skid=skid.group(1) if skid else None, ouvrage=ouvrage, inspecteur=inspecteur,
                                     coords=coords)
        else:
            build_checklist(f["id"], out_docx, date_str, zone, inspecteur)
        docs.append(out_docx)
        pairs.append((out_docx, os.path.splitext(out_docx)[0] + ".pdf"))
    if pairs:
        docx_to_pdf_many(pairs)
    return [p for _, p in pairs], docs, notes
