# -*- coding: utf-8 -*-
"""Dossier « modeles » du script : copies des modèles RFI, fiches de contrôle et plans par ouvrage.

modeles/
  PTW_modele.docx                 modèle du permis de travail
  rfi/<code>/<type de travail>.xlsx   un RFI de référence par ouvrage et par type de travail
  fiches/<code>/Fiche ….docx      fiches de contrôle Word de l'ouvrage
  plans/<code>/….pdf              plans à joindre
  plans.json                      quel plan joindre pour quel type de travail
  PLANS_MANQUANTS.txt             types de travaux pour lesquels aucun plan n'est encore enregistré
"""
import glob
import json
import os
import re
import shutil
import time
import unicodedata

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.join(APP_DIR, "modeles")
RFI_DIR = os.path.join(DIR, "rfi")
FICHES_DIR = os.path.join(DIR, "fiches")
PLANS_DIR = os.path.join(DIR, "plans")
PLANS_JSON = os.path.join(DIR, "plans.json")
MISSING_TXT = os.path.join(DIR, "PLANS_MANQUANTS.txt")

FICHE_PATTERNS = ["Fiche de contr*Coffrage*.docx", "Fiche*implantation topographique*.docx", "Fiche de contr*F1*.docx"]

# plans connus au départ (repris des RFI signés et des plans fournis)
DEFAULT_PLANS = {
    # micropieux : plan d'assemblage de la structure porteuse fourni le 10/12/2026 (D:\10.10.2026\212)
    "212": {"micropieux": ["212 STR PORT.pdf"], "gm": ["PV1.pdf"]},
    "250": {"coffrage:radier": ["PLAN SKID RADIER.pdf"], "coffrage:voiles": ["PLAN SKID RADIER.pdf"],
            "coffrage:dalle": ["PLAN SKID DALLE.pdf"]},
}


def _n(s):
    return unicodedata.normalize("NFKD", str(s or "").lower()).encode("ascii", "ignore").decode()


ELEMENTS = [  # (regex sur texte normalisé, nom affiché)
    (r"semelle", "semelles"), (r"longrine", "longrines"), (r"radier", "radier"), (r"voile", "voiles"),
    (r"dallage|dalle", "dalle"), (r"poteau|potaux|poteaux", "poteaux"), (r"acrot", "acrotère"),
    (r"chainage", "chaînage"), (r"embase", "embases"), (r"\bfuts?\b|\bfut\b", "fûts"),
    (r"caniveau", "caniveau"), (r"chambre de tirage", "chambre de tirage"), (r"regard", "regards"),
    (r"chambre d.armement", "chambre d'armement"),
]


# Massifs du poste 220 kV (ouvrage 800). Le registre les appelle « futs » (« 9 futs Tc », « 02 futs MPJDB 6 »…).
MASSIFS_800 = [  # (regex sur texte normalisé, clé, nom affiché) – le premier qui correspond gagne
    (r"\bmpc\b|portiques?.*couplage", "massif_portique_couplage", "massifs portiques couplage (MPC)"),
    (r"portiques?.*transfo", "massif_portique_transfo", "massifs portiques transfo"),
    (r"\bmpjdb\b|\bmpl\s*\d*\b|portiques?.*(ligne|jdb|jeux? de barre)", "massif_portique_ligne_jdb", "massifs portiques ligne et JDB (MPJDB)"),
    (r"\bdisj\w*\W+mono", "massif_disj_mono", "massifs disjoncteur monotripolaire"),
    (r"\bdisj", "massif_disj_tri", "massifs disjoncteur tripolaire"),
    (r"\bsect?\b.*(ligne|linge|malt)|\bsectionneurs?\b.*(ligne|linge|malt)", "massif_sect_ligne", "massifs sectionneur ligne + MALT"),
    (r"\bsect?\b.*jdb|\bsectionneurs?\b.*(jdb|jeux? de barre)", "massif_sect_jdb", "massifs sectionneur JDB"),
    (r"\bsup\w*\W*iso|isolateur", "massif_isolateur", "massifs support isolateur"),
    (r"\btt\W*ind", "massif_tt_inductif", "massifs TT inductif"),
    (r"\btt\W*(bar|jdb|jeux? de barre)", "massif_tt_jdb", "massifs TT JDB (TT barres)"),
    (r"\btt\W*(cb\b|ligne)", "massif_tt_ligne", "massifs TT ligne (TT+CB)"),
    (r"\btc\b", "massif_tc", "massifs TC"),
]
MASSIF_LABELS = {"coffrage:" + k: "Coffrage et ferraillage – " + lab for _, k, lab in MASSIFS_800}


def massif_800(t):
    """Massif d'appareil du poste 220 kV visé par un RFI de coffrage / ferraillage, sinon None (t : texte normalisé).
    Les fûts des bâtiments de commande et de relayage ne sont pas des massifs d'appareils."""
    if "decoffrage" in t or not re.search(r"coffrage|ferr?aill", t) or re.search(r"batiment|relayage|commande", t):
        return None
    if not re.search(r"\bfuts?\b|massif|semelle|\bmp(c|jdb)\b", t):
        return None
    return next(("coffrage:" + k for rx, k, _ in MASSIFS_800 if re.search(rx, t)), None)


def work_type(code, text):
    """Type de travail d'un RFI → (clé, libellé). Ex. ('coffrage:radier', 'Coffrage et ferraillage – radier')."""
    t = _n(text)
    if code == "212":
        if "inspection mecanique" in t or "montage des structures" in t:
            return "gm", "Inspection mécanique du montage des structures"
        if "micropieux" in t and "fouille" not in t:
            return "micropieux", "Bétonnage micropieux"
        if re.search(r"panneau|module", t):
            return "modules", "Réception matériel – panneaux / modules"
        if re.search(r"materiel|structure", t) and "reception" in t:
            return "structure", "Réception matériel – structures porteuses"
    if code == "400" and re.search(r"bache|reservoir", t):
        caps = {c for c, rx in (("70", r"(?<!\d)70(?!\d)"), ("40", r"(?<!\d)40(?!\d)")) if re.search(rx, t)}
        cap = caps.pop() if len(caps) == 1 else ""
        return ("bache:" + cap if cap else "bache"), "Bâche à eau" + (f" {cap} m³" if cap else " (40 et 70 m³)")
    if code == "800":
        k = massif_800(t)
        if k:
            return k, MASSIF_LABELS[k]
    if code == "280" and "massif" in t and "radier" not in t and re.search(r"coffrage|ferr?aill", t):
        return "coffrage:massifs", "Coffrage et ferraillage – massifs M1"
    if re.search(r"montage et levage|levage des", t):
        return "levage", "Montage et levage"
    if re.search(r"\bcables?\b|isolateur|redresseur|accessoires|materiel", t):
        return "materiel", "Réception matériel"
    if re.search(r"tranch|manhole", t):
        return "tranchee", "Tranchée / manholes"
    if re.search(r"gaine|plan electrique", t):
        return "electrique", "Vérification électrique (gaines)"
    if re.search(r"implantation|implanation|implontation|topograph", t):
        return "topo", "Implantation topographique"
    if re.search(r"fond des? fouilles?|fouille", t):
        return "fouille", "Fond de fouille"
    if re.search(r"compactage|couche|remblai", t):
        return "compactage", "Compactage / remblai"
    if re.search(r"decoffrage|superficiel|surface", t):
        return "surface", "Contrôle du béton après décoffrage"
    if re.search(r"coffrage|ferraill|feraill|ferraillge|radier|poteau|potaux|dallage|dalle|acrot|longrine", t):
        hits = [(m.start(), name) for rx, name in ELEMENTS for m in [re.search(rx, t)] if m]
        el = min(hits)[1] if hits else "général"
        return "coffrage:" + el.replace("è", "e").replace("î", "i").replace("û", "u").replace(" ", "_"), \
            f"Coffrage et ferraillage – {el}"
    return "autre", "Autre"


# ------------------------------------------------------------------ plans.json
def load_plans():
    if os.path.exists(PLANS_JSON):
        with open(PLANS_JSON, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_plans(data):
    os.makedirs(DIR, exist_ok=True)
    with open(PLANS_JSON, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def plans_for(code, key):
    """Plans (noms de fichiers) à joindre pour ce type de travail ; la clé 'coffrage' couvre tous les éléments."""
    m = load_plans().get(code, {})
    if key in m:
        return list(m[key])
    if key and key.startswith("coffrage:") and "coffrage" in m:
        return list(m["coffrage"])
    return list(m.get("*", []))


def plan_files(code):
    d = os.path.join(PLANS_DIR, code)
    return sorted(f for f in os.listdir(d) if f.lower().endswith(".pdf")) if os.path.isdir(d) else []


def plan_path(code, folder, name):
    """Chemin d'un plan : d'abord modeles/plans/<code>, sinon le dossier de l'ouvrage."""
    name = os.path.basename(name)
    for d in (os.path.join(PLANS_DIR, code), folder):
        p = os.path.join(d, name)
        if os.path.exists(p):
            return p
    return None


def add_plan(code, pdf, keys, name=None):
    """Enregistre un plan : copie dans modeles/plans/<code> et l'associe aux types de travaux donnés."""
    name = name or os.path.basename(pdf)
    dst_dir = os.path.join(PLANS_DIR, code)
    os.makedirs(dst_dir, exist_ok=True)
    shutil.copy2(pdf, os.path.join(dst_dir, name))
    data = load_plans()
    for k in keys:
        lst = data.setdefault(code, {}).setdefault(k, [])
        if name not in lst:
            lst.append(name)
    save_plans(data)
    return name


# ------------------------------------------------------------------ édition depuis la page « Plans »
# plans.json["_retires"] : associations par défaut (DEFAULT_PLANS) retirées par l'utilisateur,
# pour que sync() ne les remette pas au démarrage.
def _retire(data, code, key, name, on=True):
    tag = f"{code}|{key}|{name}"
    r = data.setdefault("_retires", [])
    if on and tag not in r and name in DEFAULT_PLANS.get(code, {}).get(key, []):
        r.append(tag)
    if not on and tag in r:
        r.remove(tag)


def plan_keys(code, name):
    return [k for k, names in load_plans().get(code, {}).items() if name in names]


def set_plan_keys(code, name, keys):
    """Types de travaux auxquels le plan est joint (remplace la liste)."""
    data = load_plans()
    m = data.setdefault(code, {})
    for k in list(m):
        if name in m[k] and k not in keys:
            m[k].remove(name)
            _retire(data, code, k, name)
            if not m[k]:
                del m[k]
    for k in keys:
        lst = m.setdefault(k, [])
        if name not in lst:
            lst.append(name)
        _retire(data, code, k, name, on=False)
    if not m:
        data.pop(code, None)
    save_plans(data)


def _safe_name(name):
    name = INVALID.sub(" ", os.path.basename(name or "")).strip()
    if not name.lower().endswith(".pdf"):
        raise ValueError("Le plan doit être un fichier PDF")
    return name


def save_uploaded_plan(code, file_storage, keys, overwrite=False):
    name = _safe_name(file_storage.filename)
    dst_dir = os.path.join(PLANS_DIR, code)
    dst = os.path.join(dst_dir, name)
    if os.path.exists(dst) and not overwrite:
        raise FileExistsError(name)
    os.makedirs(dst_dir, exist_ok=True)
    file_storage.save(dst)
    set_plan_keys(code, name, sorted(set(keys) | set(plan_keys(code, name))))
    return name


def move_plan(code, name, new_code):
    """Change l'ouvrage d'un plan (le fichier et ses types de travaux suivent)."""
    src = os.path.join(PLANS_DIR, code, name)
    dst = os.path.join(PLANS_DIR, new_code, name)
    if not os.path.isfile(src):
        raise FileNotFoundError(name)
    if os.path.exists(dst):
        raise FileExistsError(f"L'ouvrage {new_code} a déjà un plan nommé « {name} »")
    keys = plan_keys(code, name)
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.move(src, dst)
    set_plan_keys(code, name, [])
    set_plan_keys(new_code, name, keys)


def rename_plan(code, name, new_name):
    new_name = _safe_name(new_name)
    src, dst = os.path.join(PLANS_DIR, code, name), os.path.join(PLANS_DIR, code, new_name)
    if not os.path.isfile(src):
        raise FileNotFoundError(name)
    if os.path.exists(dst):
        raise FileExistsError(f"Un plan nommé « {new_name} » existe déjà")
    keys = plan_keys(code, name)
    os.rename(src, dst)
    set_plan_keys(code, name, [])
    set_plan_keys(code, new_name, keys)
    return new_name


def delete_plan(code, name):
    """Supprime un plan : il part dans modeles/plans/_corbeille (récupérable), ses associations sont retirées."""
    src = os.path.join(PLANS_DIR, code, name)
    if not os.path.isfile(src):
        raise FileNotFoundError(name)
    bin_dir = os.path.join(PLANS_DIR, "_corbeille", code)
    os.makedirs(bin_dir, exist_ok=True)
    stem, ext = os.path.splitext(name)
    shutil.move(src, os.path.join(bin_dir, f"{stem} (supprimé le {time.strftime('%d-%m-%Y %Hh%M')}){ext}"))
    set_plan_keys(code, name, [])


# ------------------------------------------------------------------ fiches
def fiche_templates(pattern, code=None):
    """Fiches Word du dossier modeles : celles de l'ouvrage si code donné, sinon toutes."""
    base = os.path.join(FICHES_DIR, code) if code else FICHES_DIR
    return [f for f in glob.glob(os.path.join(base, "**", pattern), recursive=True)
            if not os.path.basename(f).startswith("~$")]


# ------------------------------------------------------------------ RFI de référence
def rfi_models(code):
    d = os.path.join(RFI_DIR, code)
    if not os.path.isdir(d):
        return []
    return sorted(os.path.join(d, f) for f in os.listdir(d) if f.lower().endswith(".xlsx") and not f.startswith("~$"))


INVALID = re.compile(r'[\\/:*?"<>|]')


def sync(rfi_files, root, overwrite=False):
    """Copie dans modeles/ ce qui manque : RFI de référence (le plus récent par type), fiches, plans connus.
    Ne remplace jamais un modèle déjà présent (sauf overwrite=True) : vos corrections dans modeles/ sont gardées."""
    report = {"rfi": 0, "fiches": 0, "plans": 0}
    latest = {}
    for f in rfi_files:
        short = f["name"].split("_", 1)[-1].rsplit(".", 1)[0]
        if re.search(r"(?i)copie", short):
            continue
        key, label = work_type(f["code"], short)
        k = (f["code"], key)
        if k not in latest or f["mtime"] > latest[k][0]["mtime"]:
            latest[k] = (f, label)
    for (code, key), (f, label) in latest.items():
        d = os.path.join(RFI_DIR, code)
        os.makedirs(d, exist_ok=True)
        dst = os.path.join(d, INVALID.sub(" ", f"{code} - {label}") + ".xlsx")
        if overwrite or not os.path.exists(dst):
            shutil.copy2(f["path"], dst)
            report["rfi"] += 1
    # fiches Word : la plus récente de chaque sorte, prise seulement dans le dossier principal de l'ouvrage
    # (celui qui contient le plus de ses RFI ; un RFI rangé ailleurs ne doit pas ramener la fiche d'un autre ouvrage)
    cnt = {}
    for f in rfi_files:
        c = cnt.setdefault(f["code"], {})
        c[f["folder"]] = c.get(f["folder"], 0) + 1
    folders = {code: {max(c, key=c.get)} for code, c in cnt.items()}
    for code, fs in folders.items():
        for pat in FICHE_PATTERNS:
            cands = [p for fo in fs for p in glob.glob(os.path.join(fo, pat)) if not os.path.basename(p).startswith("~$")]
            if not cands:
                continue
            src = max(cands, key=os.path.getmtime)
            d = os.path.join(FICHES_DIR, code)
            os.makedirs(d, exist_ok=True)
            dst = os.path.join(d, os.path.basename(src))
            if not fiche_templates(pat, code) or (overwrite and not os.path.exists(dst)):
                shutil.copy2(src, dst)
                report["fiches"] += 1
    # plans connus
    data = load_plans()
    changed = False
    for code, m in DEFAULT_PLANS.items():
        for key, names in m.items():
            for name in names:
                if f"{code}|{key}|{name}" in data.get("_retires", []):
                    continue  # retiré par l'utilisateur dans la page « Plans »
                if os.path.exists(os.path.join(PLANS_DIR, code, name)):
                    pass
                else:
                    src = next((p for fo in folders.get(code, ()) for p in [os.path.join(fo, name)] if os.path.exists(p)), None)
                    if not src:
                        continue
                    os.makedirs(os.path.join(PLANS_DIR, code), exist_ok=True)
                    shutil.copy2(src, os.path.join(PLANS_DIR, code, name))
                    report["plans"] += 1
                lst = data.setdefault(code, {}).setdefault(key, [])
                if name not in lst:
                    lst.append(name)
                    changed = True
    if changed or not os.path.exists(PLANS_JSON):
        save_plans(data)
    write_missing(rfi_files)
    return report


def missing_plans(rfi_files):
    """{code: [(clé, libellé, nb de RFI)]} des types de travaux sans plan enregistré."""
    count = {}
    for f in rfi_files:
        short = f["name"].split("_", 1)[-1].rsplit(".", 1)[0]
        key, label = work_type(f["code"], short)
        c = count.setdefault(f["code"], {}).setdefault(key, [label, 0])
        c[1] += 1
    out = {}
    for code in sorted(count):
        for key, (label, n) in sorted(count[code].items(), key=lambda kv: -kv[1][1]):
            if not any(os.path.exists(os.path.join(PLANS_DIR, code, p)) for p in plans_for(code, key)):
                out.setdefault(code, []).append((key, label, n))
    return out


def write_missing(rfi_files, names=None):
    miss = missing_plans(rfi_files)
    lines = ["TYPES DE TRAVAUX SANS PLAN ENREGISTRÉ (liste mise à jour à chaque démarrage du script)",
             "Pour ajouter un plan : donnez le PDF en indiquant l'ouvrage et le(s) type(s) de travaux.", ""]
    for code, items in miss.items():
        lines.append(f"{code}{' – ' + names[code] if names and code in names else ''}")
        for key, label, n in items:
            lines.append(f"    - {label}   ({n} RFI)")
        lines.append("")
    os.makedirs(DIR, exist_ok=True)
    with open(MISSING_TXT, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return miss
