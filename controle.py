# -*- coding: utf-8 -*-
"""Détection des incohérences entre le registre de suivi, les noms de fichiers et le contenu des RFI."""
import collections
import difflib
import os
import re
import unicodedata
import zipfile

RFI_NO_RE = re.compile(r"/\s*([A-Za-z-]+)\s*/\s*(\d{3})\s*/\s*(\d{1,3})\s*$")


def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode().lower()
    s = re.sub(r"[^a-z0-9]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def desc_from_name(name):
    base = re.sub(r"\.xlsx$", "", name, flags=re.I)
    base = re.sub(r"^.*?RFI-\w+-(?:P-)?[A-Za-z]{2,4}-\d{3}-\d{3}\s*_?\s*", "", base, flags=re.I)
    return base.strip(" _-")


def similar(a, b):
    """Deux objets sont jugés cohérents si leurs nombres (champ, pylône, couche, cotes…) concordent.
    Les noms de fichiers étant parfois tronqués, on compare seulement la partie commune."""
    a, b = norm(a), norm(b)
    if not a or not b or a.startswith(b) or b.startswith(a):
        return True
    na = [int(x) for x in re.findall(r"\d+", a)]
    nb = [int(x) for x in re.findall(r"\d+", b)]
    k = min(len(na), len(nb))
    if k:
        if na[:k] == nb[:k]:
            return True
        # « 220/30KV » devient « 22030KV » dans un nom de fichier (le / y est interdit)
        sa, sb = "".join(map(str, na)), "".join(map(str, nb))
        m = min(len(sa), len(sb))
        return sa[:m] == sb[:m]
    if na or nb:
        return difflib.SequenceMatcher(None, a, b).ratio() >= 0.5
    return difflib.SequenceMatcher(None, a, b).ratio() >= 0.45


def compact(nums):
    """[1,2,3,7,8] -> '001-003, 007-008'"""
    nums, out, i = sorted(nums), [], 0
    while i < len(nums):
        j = i
        while j + 1 < len(nums) and nums[j + 1] == nums[j] + 1:
            j += 1
        out.append(f"{nums[i]:03d}" if i == j else f"{nums[i]:03d}-{nums[j]:03d}")
        i = j + 1
    return ", ".join(out)


def number_taken(app_mod, cfg, code, num, skip_row=None):
    """Indique si le n° code/num existe déjà dans les fichiers ou le registre.
    skip_row : ligne du registre pour laquelle on (re)crée le RFI, elle ne compte pas."""
    where = []
    for f in app_mod.scan_rfi_files(cfg["dossier_rfi"]):
        if f["code"] == code and f["num"] == num:
            where.append("fichier « " + f["name"][:80] + " »")
    for e in app_mod.register_entries(cfg):
        if e["code"] == code and e["num"] == num and e["row"] != skip_row:
            where.append(f"registre ligne {e['row']}" if e['row'] > 0 else f"registre feuille « Suivi RFI_ Signé » ligne {-e['row']}")
    return where


def export_xlsx(issues, path):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Incohérences"
    ws.append(["Gravité", "Catégorie", "Système", "N°", "Détail", "Fichier(s)"])
    fills = {"erreur": "FDECEA", "attention": "FFF4E5", "info": "EEF2F7"}
    for i in issues:
        ws.append([i["gravite"], i["categorie"], i["code"], f"{i['num']:03d}" if i["num"] else "",
                   i["message"], "\n".join(i["fichiers"])])
        for c in ws[ws.max_row]:
            c.fill = PatternFill("solid", fgColor=fills[i["gravite"]])
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for c in ws[1]:
        c.font = Font(bold=True)
    for col, w in zip("ABCDEF", (11, 28, 9, 7, 90, 70)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{ws.max_row}"
    wb.save(path)


def run(app_mod, cfg):
    """Retourne une liste de problèmes : {gravite, categorie, code, num, message, fichiers}."""
    files = app_mod.scan_rfi_files(cfg["dossier_rfi"])
    reg = app_mod.register_entries(cfg)
    root = cfg["dossier_rfi"]
    rel = lambda p: os.path.relpath(p, root)
    issues = []

    def add(gravite, cat, code, num, msg, paths=()):
        issues.append({"gravite": gravite, "categorie": cat, "code": code, "num": num,
                       "message": msg, "fichiers": [rel(p) for p in paths]})

    folder_of = {s["code"]: s["folder"] for s in app_mod.systems_summary(files)}
    real = [f for f in files if not re.match(r"(?i)copie de ", f["name"]) and " - Copie" not in f["name"]]

    # 1. Contenu du fichier vs nom du fichier
    for f in files:
        try:
            with zipfile.ZipFile(f["path"]) as z:
                _, cells = app_mod.read_cells(z)
        except Exception as e:
            add("erreur", "Fichier illisible", f["code"], f["num"], f"Impossible de lire le fichier ({e})", [f["path"]])
            continue
        loc = app_mod.locate_fields(cells)
        txt = lambda k: (cells.get(loc[k], {}).get("text") or "") if k in loc else ""
        m = RFI_NO_RE.search(txt("rfi_no").strip())
        if not m:
            add("attention", "N° RFI dans le fichier", f["code"], f["num"],
                f"N° RFI introuvable ou mal formé dans la fiche : « {txt('rfi_no').strip()} »", [f["path"]])
        else:
            code_in, num_in = m.group(2), int(m.group(3))
            if code_in != f["code"] or num_in != f["num"]:
                add("erreur", "N° RFI dans le fichier", f["code"], f["num"],
                    f"Le nom du fichier indique {f['code']}/{f['num']:03d} mais la fiche porte {code_in}/{num_in:03d}",
                    [f["path"]])
        demande = txt("demande")
        short = demande.split(":", 1)[1] if ":" in demande else demande
        short = desc_from_name(short.strip())
        if not similar(short, desc_from_name(f["name"])):
            add("attention", "Objet fichier ≠ objet fiche", f["code"], f["num"],
                f"Nom : « {desc_from_name(f['name'])[:90]} » / fiche : « {short.strip()[:90]} »", [f["path"]])
        for k, label in (("application", "Application N°"), ("dessin", "Dessin"), ("plan", "N° du plan")):
            refs = re.findall(r"LGH\s*[A-Z]{2}\s*(\d{3})\s*\d{3}", txt(k))
            if refs and f["code"] not in refs and not (f["code"] == "100" and "100" in refs):
                add("attention", "Référence de plan", f["code"], f["num"],
                    f"{label} cite le système {', '.join(sorted(set(refs)))} au lieu de {f['code']} : « {txt(k).strip()[:80]} »",
                    [f["path"]])

    # 2. Fichiers rangés dans le mauvais dossier
    for f in files:
        home = folder_of.get(f["code"])
        if home and os.path.normcase(f["folder"]) != os.path.normcase(home) \
                and not os.path.normcase(f["folder"]).startswith(os.path.normcase(home) + os.sep):
            add("info", "Fichier mal rangé", f["code"], f["num"],
                f"Système {f['code']} rangé dans « {rel(f['folder'])} » (dossier habituel : « {rel(home)} »)", [f["path"]])

    # 3. Doublons de numéro dans les fichiers
    by_key = collections.defaultdict(list)
    for f in real:
        by_key[(f["code"], f["num"])].append(f)
    for (code, num), items in sorted(by_key.items()):
        descs = {norm(desc_from_name(i["name"])) for i in items}
        if len(items) > 1 and len(descs) > 1:
            add("erreur", "Numéro utilisé deux fois", code, num,
                f"{len(items)} fichiers différents portent le n° {code}-{num:03d}", [i["path"] for i in items])
        elif len(items) > 1:
            add("info", "Fichier en double", code, num,
                f"{len(items)} copies du même RFI {code}-{num:03d}", [i["path"] for i in items])

    # 4. Registre : doublons, trous, dates, colonnes incohérentes
    reg_by_key = collections.defaultdict(list)
    for e in reg:
        if e["num"]:
            reg_by_key[(e["code"], e["num"])].append(e)
        m = app_mod.FILE_RE.search(e["name"])
        if not e["num"]:
            add("attention", "Registre incomplet", e["code"], None, f"Ligne {e['row']} : colonne N° vide ({e['name'][:70]})")
        if m:
            if m.group(2) != e["code"] or (e["num"] and int(m.group(3)) != e["num"]):
                add("erreur", "Registre : colonnes ≠ nom", e["code"], e["num"],
                    f"Ligne {e['row']} : colonnes {e['code']}/{e['num']} mais le nom indique {m.group(2)}/{m.group(3)}")
            disc_name = m.group(1).upper().replace("P-", "")
            if e["disc"] and e["disc"].upper() != disc_name:
                add("info", "Registre : discipline", e["code"], e["num"],
                    f"Ligne {e['row']} : discipline « {e['disc']} » mais le nom indique « {m.group(1)} »")
        elif e["name"]:
            add("attention", "Registre : nom mal formé", e["code"], e["num"], f"Ligne {e['row']} : « {e['name'][:80]} »")
    for (code, num), items in sorted(reg_by_key.items()):
        if len(items) > 1:
            add("erreur", "Registre : numéro en double", code, num,
                f"Lignes {', '.join(str(i['row']) for i in items)} portent le même n° {code}-{num:03d}")
    reg_codes = collections.defaultdict(list)
    for e in reg:
        if e["num"]:
            reg_codes[e["code"]].append(e)
    for code, items in sorted(reg_codes.items()):
        nums = sorted({i["num"] for i in items})
        missing = sorted(set(range(nums[0], nums[-1] + 1)) - set(nums))
        if missing:
            add("attention", "Registre : numéros manquants", code, None,
                f"Numéros absents du registre : {', '.join(f'{n:03d}' for n in missing[:30])}"
                + (" …" if len(missing) > 30 else ""))
        prev = None
        for e in sorted(items, key=lambda x: x["num"]):
            d = e["date"]
            try:
                dd = tuple(int(x) for x in d.split("/")[::-1])
            except ValueError:
                dd = None
            if prev and dd and prev[1] and dd < prev[1]:
                add("info", "Registre : date antérieure", code, e["num"],
                    f"N° {e['num']:03d} daté du {d}, avant le n° {prev[0]:03d} ({prev[2]})")
            prev = (e["num"], dd, d)

    # 5. Registre vs fichiers
    sans_fichier = collections.defaultdict(list)
    for (code, num), items in sorted(reg_by_key.items()):
        if (code, num) not in by_key:
            sans_fichier[code].append(num)
        else:
            fdesc = desc_from_name(by_key[(code, num)][0]["name"])
            rdesc = desc_from_name(items[0]["name"])
            if not similar(fdesc, rdesc):
                add("erreur", "Registre ≠ fichier", code, num,
                    f"Registre (ligne {items[0]['row']}) : « {rdesc[:80]} » / fichier : « {fdesc[:80]} »",
                    [by_key[(code, num)][0]["path"]])
    for code, nums in sorted(sans_fichier.items()):
        add("info", "Dans le registre, sans fichier", code, None,
            f"{len(nums)} RFI du registre sans fichier dans le dossier : {compact(nums)}")
    for (code, num), items in sorted(by_key.items()):
        if (code, num) not in reg_by_key:
            add("attention", "Fichier absent du registre", code, num, items[0]["name"][:110], [items[0]["path"]])

    order = {"erreur": 0, "attention": 1, "info": 2}
    issues.sort(key=lambda i: (order[i["gravite"]], i["categorie"], i["code"] or "", i["num"] or 0))
    return issues
