"""Contrôle des panneaux solaires installés : numéros de série scannés par les ingénieurs (app mobile /m).

- Le téléphone garde chaque scan (file d'attente) et l'envoie quand le PC est joignable ; chaque scan a un identifiant
  créé par le téléphone : un renvoi ne crée jamais de doublon.
- Stockage : panneaux/scans.db (SQLite ; ~300 000 panneaux sur la centrale). Une suppression faite par l'ingénieur
  est gardée en trace (supprime=1) mais n'apparaît plus nulle part.
- Bureau : /panneaux (avancement par sous-champ / quart, recherche, doublons) et export Excel.
"""
import datetime as dt
import io
import os
import re
import sqlite3
import threading

from flask import Response, jsonify, request, send_file

import auth
import notification
import champ_pv
import declarations

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.join(APP_DIR, "panneaux")
DB = os.path.join(DIR, "scans.db")
ZXING = os.path.join(APP_DIR, "static_m", "zxing.min.js")
ID_RE = re.compile(r"^[A-Za-z0-9-]{8,64}$")
SERIE_RE = re.compile(r"^[\x21-\x7e][\x20-\x7e]{2,79}$")  # caractères imprimables, 3 à 80
PROJET = "Centrale de production d'électricité photovoltaïque de 316,80 MW à Hassi Delaa, Wilaya de Laghouat"
_lock = threading.Lock()


def db():
    os.makedirs(DIR, exist_ok=True)
    c = sqlite3.connect(DB, timeout=30)
    c.row_factory = sqlite3.Row
    c.execute("""CREATE TABLE IF NOT EXISTS scans(
        id TEXT PRIMARY KEY, serie TEXT NOT NULL, sc INTEGER NOT NULL, quart TEXT NOT NULL,
        scanne_le TEXT, recu TEXT, auteur TEXT, auteur_nom TEXT, lat REAL, lon REAL,
        supprime INTEGER DEFAULT 0, supprime_le TEXT)""")
    c.execute("CREATE INDEX IF NOT EXISTS i_serie ON scans(serie)")
    c.execute("CREATE INDEX IF NOT EXISTS i_zone ON scans(sc, quart)")
    # « rapport » = ce qu'un ingénieur envoie en une synchronisation (lots regroupés s'ils arrivent à moins de 10 min)
    if "rapport" not in {r[1] for r in c.execute("PRAGMA table_info(scans)")}:
        c.execute("ALTER TABLE scans ADD COLUMN rapport TEXT")
    c.execute("CREATE INDEX IF NOT EXISTS i_rapport ON scans(rapport)")
    c.execute("""CREATE TABLE IF NOT EXISTS rapports(
        id TEXT PRIMARY KEY, auteur TEXT, auteur_nom TEXT, debut TEXT, recu TEXT,
        n INTEGER DEFAULT 0, n_supp INTEGER DEFAULT 0, telecharge_le TEXT, telecharge_par TEXT)""")
    # nom de la liste donné par l'ingénieur dans l'app (« SC 14 A lignes 1 à 5 »…)
    if "liste" not in {r[1] for r in c.execute("PRAGMA table_info(scans)")}:
        c.execute("ALTER TABLE scans ADD COLUMN liste TEXT")
    if "nom" not in {r[1] for r in c.execute("PRAGMA table_info(rapports)")}:
        c.execute("ALTER TABLE rapports ADD COLUMN nom TEXT")
    if "supprime_le" not in {r[1] for r in c.execute("PRAGMA table_info(rapports)")}:
        c.execute("ALTER TABLE rapports ADD COLUMN supprime_le TEXT")  # liste supprimée au bureau (restaurable)
        c.execute("ALTER TABLE rapports ADD COLUMN supprime_par TEXT")
    # suppression vue au bureau (bandeau rouge « panneaux supprimés » jusqu'au clic sur « Vu »)
    if "supp_vu" not in {r[1] for r in c.execute("PRAGMA table_info(scans)")}:
        c.execute("ALTER TABLE scans ADD COLUMN supp_vu TEXT")
    if "modifie_le" not in {r[1] for r in c.execute("PRAGMA table_info(scans)")}:
        c.execute("ALTER TABLE scans ADD COLUMN modifie_le TEXT")  # modifié par l'ingénieur depuis le téléphone
        c.execute("ALTER TABLE scans ADD COLUMN modif TEXT")  # ce qui a changé (« zone 2 C → Zone de quarantaine »…)
    # cartons livrés abîmés, pas encore ouverts : l'ingénieur estime le nombre de panneaux abîmés
    c.execute("""CREATE TABLE IF NOT EXISTS cartons(
        id TEXT PRIMARY KEY, auteur TEXT, auteur_nom TEXT, sc INTEGER, quart TEXT, carton TEXT,
        par_carton INTEGER, estimation INTEGER, part TEXT, degats TEXT, remarque TEXT, photos TEXT,
        lat REAL, lon REAL, fait_le TEXT, recu TEXT, supprime INTEGER DEFAULT 0)""")
    if "packing" not in {r[1] for r in c.execute("PRAGMA table_info(cartons)")}:
        c.execute("ALTER TABLE cartons ADD COLUMN packing TEXT")  # photo de la packing list (packing.jpg)
    if "modifie_le" not in {r[1] for r in c.execute("PRAGMA table_info(cartons)")}:
        c.execute("ALTER TABLE cartons ADD COLUMN modifie_le TEXT")
    return c


RAPPORT_FENETRE = dt.timedelta(minutes=10)


def _rapport(c, u, now, nom=""):
    """Rapport (liste) où ranger un scan.
    - liste nommée par l'ingénieur : sa liste de ce nom pas encore téléchargée par le bureau, sinon une nouvelle ;
    - sans nom : son dernier envoi sans nom reçu il y a moins de 10 min et pas encore téléchargé, sinon un nouveau."""
    nom = (nom or "").strip()
    if nom:
        r = c.execute("SELECT * FROM rapports WHERE auteur=? AND nom=? AND telecharge_le IS NULL "
                      "ORDER BY recu DESC, rowid DESC LIMIT 1", (u["user"], nom)).fetchone()
        if r:
            return r["id"]
    else:
        r = c.execute("SELECT * FROM rapports WHERE auteur=? AND COALESCE(nom,'')='' ORDER BY recu DESC, rowid DESC LIMIT 1",
                      (u["user"],)).fetchone()
        if r and not r["telecharge_le"] and dt.datetime.fromisoformat(r["recu"]) >= dt.datetime.fromisoformat(now) - RAPPORT_FENETRE:
            return r["id"]
    rid = dt.datetime.fromisoformat(now).strftime("%Y%m%d-%H%M%S-") + os.urandom(3).hex()
    c.execute("INSERT INTO rapports(id,auteur,auteur_nom,debut,recu,nom) VALUES(?,?,?,?,?,?)",
              (rid, u["user"], u["nom"], now, now, nom or None))
    return rid


def rapport_info(c, rid):
    r = c.execute("SELECT * FROM rapports WHERE id=?", (rid,)).fetchone()
    if not r:
        return None
    zones = [f"{zlabel(z[0], z[1])} ({z[2]})" for z in c.execute(
        "SELECT sc, quart, COUNT(*) FROM scans WHERE rapport=? AND supprime=0 GROUP BY sc, quart ORDER BY sc, quart", (rid,))]
    n = c.execute("SELECT COUNT(*) FROM scans WHERE rapport=? AND supprime=0", (rid,)).fetchone()[0]
    ns, apres = c.execute("SELECT COUNT(*), SUM(supprime_le>=?) FROM scans WHERE rapport=? AND supprime=1",
                          (r["telecharge_le"] or "9999", rid)).fetchone()
    # n_supp : panneaux de la liste supprimés ensuite par l'ingénieur ; supp_apres : après le téléchargement de l'Excel
    return {**dict(r), "n": n, "n_supp": ns or 0, "supp_apres": apres or 0, "zones": zones}


CARTONS_DIR = os.path.join(DIR, "cartons")


def cartons(sc=None, quart=None):
    where, args = "supprime=0", []
    if sc not in (None, ""):
        where += " AND sc=?"; args.append(int(sc))
    if quart:
        where += " AND quart=?"; args.append(quart)
    with db() as c:
        rows = [dict(r) for r in c.execute(f"SELECT * FROM cartons WHERE {where} ORDER BY fait_le DESC", args)]
    for r in rows:
        r["photos"] = [x for x in (r["photos"] or "").split("|") if x]
        r["packing"] = [x for x in (r.get("packing") or "").split("|") if x]
    return rows


def champ():
    c = champ_pv.load_cfg()
    return int(c.get("sous_champs", 36)), list(c.get("quarts", list("ABCD")))


# lieux hors champ PV : enregistrés avec sous-champ 0 et ce code à la place du sous-sous-champ
ZONES_HORS_CHAMP = {"QUARANTAINE": "Zone de quarantaine", "STOCKAGE": "Zone de stockage"}


def zone_ok(sc, q, nsc, quarts):
    return (1 <= sc <= nsc and q in quarts) or (sc == 0 and q in ZONES_HORS_CHAMP)


def zlabel(sc, q):
    return ZONES_HORS_CHAMP.get(q, q) if not sc else f"{sc} {q}"


# ---------------------------------------------------------------- format des numéros de série
# forme = lettres -> A, chiffres -> 9 (« LRPG11106260300408985 » -> AAAA99999999999999999)
def forme(serie):
    return re.sub(r"[0-9]", "9", re.sub(r"[A-Za-z]", "A", serie or ""))


_fmt = {"t": None, "v": None}


def format_ref():
    """Forme des numéros de série déjà reçus : la plus fréquente, si elle fait au moins 80 % (sur 10 panneaux minimum).
    Recalculée toutes les 10 minutes."""
    now = dt.datetime.now()
    if _fmt["t"] and now - _fmt["t"] < dt.timedelta(minutes=10):
        return _fmt["v"]
    from collections import Counter
    with db() as c:
        cnt = Counter(forme(r[0]) for r in c.execute("SELECT serie FROM scans WHERE supprime=0"))
    v = None
    if cnt:
        f, n = cnt.most_common(1)[0]
        tot = sum(cnt.values())
        if n >= 10 and n >= 0.8 * tot and re.fullmatch(r"[A9]+", f):
            v = {"forme": f, "n": len(f), "lettres": f.count("A"), "chiffres": f.count("9")}
    _fmt.update(t=now, v=v)
    return v


def code_incoherent(serie, ref=None):
    """Message d'erreur si le code est illisible ou n'a pas la forme des autres panneaux, sinon ''."""
    serie = (serie or "").strip()
    if not serie:
        return "Code manquant"
    if not re.fullmatch(r"[A-Za-z0-9]+", serie):
        return "Code illisible (caractères anormaux)"
    ref = ref if ref is not None else format_ref()
    if ref and forme(serie) != ref["forme"]:
        f = forme(serie)
        return (f"Code incohérent : {len(serie)} caractères ({f.count('A')} lettres, {f.count('9')} chiffres) "
                f"au lieu de {ref['n']} ({ref['lettres']} lettres + {ref['chiffres']} chiffres)")
    return ""


def _who(row):
    return f"{row['auteur_nom']} en {zlabel(row['sc'], row['quart'])} le " + \
        (dt.datetime.fromisoformat(row["recu"]).strftime("%d/%m/%Y %H:%M") if row["recu"] else "?")


# ====================================================================== Excel
def excel(sc=None, quart=None, rapport=None):
    """Classeur « professionnel » : Synthèse (avancement), Détail (liste filtrable), Doublons.
    `rapport` : seulement les panneaux reçus dans ce rapport (envoi d'un ingénieur)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.table import Table, TableStyleInfo

    nsc, quarts = champ()
    where, args = "supprime=0", []
    if sc not in (None, ""):
        where += " AND sc=?"; args.append(int(sc))
    if quart:
        where += " AND quart=?"; args.append(quart)
    rap = None
    if rapport:
        where += " AND rapport=?"; args.append(rapport)
    with db() as c:
        rows = c.execute(f"SELECT * FROM scans WHERE {where} ORDER BY sc, quart, scanne_le", args).fetchall()
        dup_series = {r[0] for r in c.execute(
            "SELECT serie FROM scans WHERE supprime=0 GROUP BY serie HAVING COUNT(*)>1")}
        if rapport:
            rap = rapport_info(c, rapport)
    portee = ("Toute la centrale" if sc in (None, "") else
              ZONES_HORS_CHAMP.get(quart, "Zones hors champ") if int(sc) == 0 else
              f"Sous-champ {sc}" + (f" – quart {quart}" if quart else ""))
    if rap:
        portee = (f"Liste « {rap['nom']} » – " if rap.get("nom") else "") + f"Rapport de {rap['auteur_nom']} reçu le {dt.datetime.fromisoformat(rap['recu']):%d/%m/%Y à %H:%M}"
        zs = sorted({r["sc"] for r in rows})
        if len(zs) == 1:
            sc = zs[0]  # tableau d'avancement limité au sous-champ du rapport
    now = dt.datetime.now()

    NAVY, BLUE, LIGHT, GREY = "1D2330", "1F5FBF", "EAF1FB", "F4F5F7"
    thin = Side(style="thin", color="C9D1DE")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    hdr_font, hdr_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=BLUE)
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    # ---------------- Synthèse
    ws = wb.active
    ws.title = "Synthèse"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 18
    for i in range(len(quarts) + 1):
        ws.column_dimensions[get_column_letter(2 + i)].width = 17
    last_col = get_column_letter(2 + len(quarts))
    ws.merge_cells(f"A1:{last_col}1")
    ws["A1"] = "Contrôle des panneaux solaires installés"
    ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor=NAVY)
    ws["A1"].alignment = Alignment(vertical="center", indent=1)
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last_col}2")
    ws["A2"] = "Relevé des numéros de série scannés sur site – " + PROJET
    ws["A2"].font = Font(italic=True, size=9, color="6B7280")
    ws["A2"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[2].height = 28
    info = [("Périmètre", portee), ("Édité le", now.strftime("%d/%m/%Y à %H:%M")),
            ("Panneaux scannés", len(rows)), ("Zones (sous-champ / quart) commencées", len({(r["sc"], r["quart"]) for r in rows})),
            ("Ingénieurs", len({r["auteur"] for r in rows})),
            ("Numéros de série en double", len({r["serie"] for r in rows} & dup_series))]
    for i, (k, v) in enumerate(info, start=4):
        ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=2)
        ws.cell(i, 1, k).font = Font(bold=True, color="374151")
        ws.merge_cells(start_row=i, start_column=3, end_row=i, end_column=2 + len(quarts))
        cell = ws.cell(i, 3, v)
        cell.alignment = Alignment(horizontal="left")
        if k.startswith("Numéros") and v:
            cell.font = Font(bold=True, color="B42318")
    # tableau d'avancement : sous-champ × quart
    r0 = 4 + len(info) + 1
    ws.cell(r0, 1, "Nombre de panneaux scannés par sous-champ et par quart").font = Font(bold=True, size=12, color=NAVY)
    r0 += 1
    heads = ["Sous-champ"] + [f"Quart {q}" for q in quarts] + ["Total"]
    for j, h in enumerate(heads, start=1):
        x = ws.cell(r0, j, h); x.font, x.fill, x.alignment, x.border = hdr_font, hdr_fill, center, box
    counts = {}
    for r in rows:
        counts[(r["sc"], r["quart"])] = counts.get((r["sc"], r["quart"]), 0) + 1
    scs = [int(sc)] if sc not in (None, "") and int(sc) > 0 else ([] if sc not in (None, "") else list(range(1, nsc + 1)))
    for i, s in enumerate(scs, start=r0 + 1):
        ws.cell(i, 1, s).alignment = center
        for j, q in enumerate(quarts, start=2):
            n = counts.get((s, q), 0)
            ws.cell(i, j, n if n else None).alignment = center
        x = ws.cell(i, 2 + len(quarts), f"=SUM(B{i}:{get_column_letter(1 + len(quarts))}{i})")
        x.font, x.alignment, x.number_format = Font(bold=True), center, '0;-0;""'
        for j in range(1, 3 + len(quarts)):
            ws.cell(i, j).border = box
            if i % 2 == 0:
                ws.cell(i, j).fill = PatternFill("solid", fgColor=GREY)
    tot = r0 + 1 + len(scs)
    if sc in (None, "") or int(sc) == 0:  # zones de quarantaine / de stockage (hors champ)
        for q, lab in ZONES_HORS_CHAMP.items():
            n = counts.get((0, q), 0)
            if (not n and sc in (None, "")) or (quart and q != quart):
                continue
            ws.cell(tot, 1, lab)
            x = ws.cell(tot, 2 + len(quarts), n)
            x.font, x.alignment = Font(bold=True), center
            for j in range(1, 3 + len(quarts)):
                ws.cell(tot, j).border = box
                ws.cell(tot, j).fill = PatternFill("solid", fgColor="FFF4E5")
            tot += 1
    ws.cell(tot, 1, "Total").font = Font(bold=True, color="FFFFFF")
    for j in range(1, 3 + len(quarts)):
        col = get_column_letter(j)
        x = ws.cell(tot, j)
        if j > 1:
            x.value = f"=SUM({col}{r0 + 1}:{col}{tot - 1})"
        x.font, x.fill, x.alignment, x.border = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY), center, box
    ws.conditional_formatting.add(f"B{r0 + 1}:{get_column_letter(1 + len(quarts))}{tot - 1}",
                                  ColorScaleRule(start_type="num", start_value=0, start_color="FFFFFF",
                                                 end_type="max", end_color="9CC3F5"))
    # par ingénieur
    r1 = tot + 2
    ws.cell(r1, 1, "Par ingénieur").font = Font(bold=True, size=12, color=NAVY)
    for j, h in enumerate(["Ingénieur", "Panneaux", "Premier scan", "Dernier scan"], start=1):
        x = ws.cell(r1 + 1, j, h); x.font, x.fill, x.alignment, x.border = hdr_font, hdr_fill, center, box
    per = {}
    for r in rows:
        p = per.setdefault(r["auteur_nom"], [0, r["scanne_le"], r["scanne_le"]])
        p[0] += 1; p[1] = min(p[1], r["scanne_le"]); p[2] = max(p[2], r["scanne_le"])
    for i, (nom, (n, a, b)) in enumerate(sorted(per.items(), key=lambda kv: -kv[1][0]), start=r1 + 2):
        for j, v in enumerate([nom, n, _dt(a), _dt(b)], start=1):
            x = ws.cell(i, j, v); x.border = box
            if j > 1:
                x.alignment = center
            if j > 2:
                x.number_format = "dd/mm/yyyy hh:mm"
    ws.freeze_panes = "A4"
    _print(ws, portee, landscape=False, one_page=True)

    # ---------------- Détail
    wd = wb.create_sheet("Détail")
    cols = [("N°", 7), ("Sous-champ", 12), ("Quart", 8), ("Zone", 9), ("N° de série", 30), ("Date et heure du scan", 20),
            ("Ingénieur", 20), ("Doublon", 10), ("Latitude", 11), ("Longitude", 11)]
    for j, (h, w) in enumerate(cols, start=1):
        wd.cell(1, j, h)
        wd.column_dimensions[get_column_letter(j)].width = w
    for i, r in enumerate(rows, start=2):
        vals = [i - 1, r["sc"], r["quart"], zlabel(r['sc'], r['quart']), r["serie"], _dt(r["scanne_le"]), r["auteur_nom"],
                "OUI" if r["serie"] in dup_series else "", r["lat"], r["lon"]]
        for j, v in enumerate(vals, start=1):
            wd.cell(i, j, v)
        for j in (1, 2, 3, 4, 6, 8):
            wd.cell(i, j).alignment = center
        wd.cell(i, 5).number_format = "@"
        wd.cell(i, 9).number_format = wd.cell(i, 10).number_format = "0.000000"
        wd.cell(i, 6).number_format = "dd/mm/yyyy hh:mm:ss"
        if r["serie"] in dup_series:
            wd.cell(i, 8).font = Font(bold=True, color="B42318")
    end = max(2, len(rows) + 1)
    t = Table(displayName="Panneaux", ref=f"A1:{get_column_letter(len(cols))}{end}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    wd.add_table(t)
    for j in range(1, len(cols) + 1):
        wd.cell(1, j).alignment = center
    wd.freeze_panes = "A2"
    _print(wd, portee, landscape=True, titles="1:1")

    # ---------------- Doublons
    dups = [r for r in rows if r["serie"] in dup_series]
    if dup_series:
        with db() as c:
            dups = c.execute("SELECT * FROM scans WHERE supprime=0 AND serie IN (SELECT serie FROM scans WHERE supprime=0 "
                             "GROUP BY serie HAVING COUNT(*)>1) ORDER BY serie, scanne_le").fetchall()
        dups = [r for r in dups if r["serie"] in {x["serie"] for x in rows}]
    if dups:
        wx = wb.create_sheet("Doublons")
        wx.sheet_properties.tabColor = "B42318"
        wx["A1"] = "Numéros de série scannés plusieurs fois – à vérifier sur site"
        wx["A1"].font = Font(bold=True, size=12, color="B42318")
        h = ["N° de série", "Zone", "Date et heure du scan", "Ingénieur"]
        for j, (x, w) in enumerate(zip(h, [30, 10, 20, 20]), start=1):
            c = wx.cell(3, j, x); c.font, c.fill, c.alignment, c.border = hdr_font, PatternFill("solid", fgColor="B42318"), center, box
            wx.column_dimensions[get_column_letter(j)].width = w
        for i, r in enumerate(dups, start=4):
            for j, v in enumerate([r["serie"], zlabel(r['sc'], r['quart']), _dt(r["scanne_le"]), r["auteur_nom"]], start=1):
                c = wx.cell(i, j, v); c.border = box
            wx.cell(i, 1).number_format = "@"
            wx.cell(i, 3).number_format = "dd/mm/yyyy hh:mm:ss"
        wx.freeze_panes = "A4"
        _print(wx, portee, landscape=False, titles="3:3")

    # ---------------- Panneaux supprimés par les ingénieurs (en rouge, hors totaux)
    w2, a2 = where.replace("supprime=0", "supprime=1"), args
    with db() as c:
        sup = c.execute(f"SELECT * FROM scans WHERE {w2} ORDER BY supprime_le DESC", a2).fetchall()
    if sup:
        red = Font(color="B42318")
        wsup = wb.create_sheet("Panneaux supprimés")
        wsup.sheet_properties.tabColor = "B42318"
        wsup["A1"] = "Panneaux scannés puis supprimés par l'ingénieur – non comptés dans les autres feuilles"
        wsup["A1"].font = Font(bold=True, size=12, color="B42318")
        wsup["A2"] = f"{len(sup)} panneau(x) supprimé(s)"
        h = ["N° de série", "Zone", "Liste", "Scanné le", "Supprimé le", "Ingénieur"]
        for j, (x, w) in enumerate(zip(h, [30, 10, 24, 18, 18, 20]), start=1):
            c = wsup.cell(4, j, x); c.font, c.fill, c.alignment, c.border = hdr_font, PatternFill("solid", fgColor="B42318"), center, box
            wsup.column_dimensions[get_column_letter(j)].width = w
        for i, r in enumerate(sup, start=5):
            for j, v in enumerate([r["serie"], zlabel(r['sc'], r['quart']), r["liste"] or "", _dt(r["scanne_le"]),
                                   _dt(r["supprime_le"]), r["auteur_nom"]], start=1):
                c = wsup.cell(i, j, v); c.border = box; c.font = red
            wsup.cell(i, 1).number_format = "@"
            wsup.cell(i, 4).number_format = wsup.cell(i, 5).number_format = "dd/mm/yyyy hh:mm"
        wsup.freeze_panes = "A5"
        _print(wsup, portee, landscape=False, titles="4:4")

    cts = cartons(sc, quart) if not rapport else []
    if cts:
        wk = wb.create_sheet("Cartons abîmés")
        wk.sheet_properties.tabColor = "B25B00"
        wk["A1"] = "Cartons livrés abîmés, non ouverts – nombre de panneaux abîmés estimé par l'ingénieur"
        wk["A1"].font = Font(bold=True, size=12, color="B25B00")
        wk["A2"] = f"{len(cts)} carton(s) – {sum(r['estimation'] or 0 for r in cts)} panneau(x) abîmé(s) estimé(s) – à confirmer à l'ouverture"
        h = ["Date", "Zone", "Code packing list", "Panneaux par carton", "Partie touchée", "Panneaux abîmés (estimation)",
             "Dégâts", "Remarque", "Photos dommages", "Photos packing list", "Ingénieur"]
        for j, (x, w) in enumerate(zip(h, [17, 12, 26, 11, 16, 14, 30, 34, 9, 10, 18]), start=1):
            c = wk.cell(4, j, x); c.font, c.fill, c.border = hdr_font, PatternFill("solid", fgColor="B25B00"), box
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            wk.column_dimensions[get_column_letter(j)].width = w
        for i, r in enumerate(cts, start=5):
            vals = [_dt(r["fait_le"]), zlabel(r['sc'], r['quart']), r["carton"] or "", r["par_carton"], r["part"] or "",
                    r["estimation"], r["degats"] or "", r["remarque"] or "", len(r["photos"]), len(r["packing"]), r["auteur_nom"]]
            for j, v in enumerate(vals, start=1):
                c = wk.cell(i, j, v); c.border = box; c.alignment = Alignment(vertical="top", wrap_text=j in (7, 8))
            wk.cell(i, 1).number_format = "dd/mm/yyyy hh:mm"
            wk.cell(i, 3).number_format = "@"
        n = 4 + len(cts)
        wk.cell(n + 1, 5, "TOTAL").font = Font(bold=True)
        t = wk.cell(n + 1, 6, f"=SUM(F5:F{n})"); t.font = Font(bold=True); t.border = box
        wk.freeze_panes = "A5"
        _print(wk, portee, landscape=True, titles="4:4")

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    if rap:
        qui = re.sub(r"[^A-Za-z0-9]+", "_", __import__("unicodedata").normalize("NFKD", rap["auteur_nom"]).encode("ascii", "ignore").decode()).strip("_")
        lst = re.sub(r"[^A-Za-z0-9]+", "_", __import__("unicodedata").normalize("NFKD", rap.get("nom") or "").encode("ascii", "ignore").decode()).strip("_")[:50]
        nom = f"Rapport_panneaux_{qui}_" + (f"{lst}_" if lst else "") + f"{dt.datetime.fromisoformat(rap['recu']):%Y%m%d_%H%M}.xlsx"
    else:
        nom = "Controle_panneaux_" + ("centrale" if sc in (None, "") else (quart or "hors_champ").lower() if int(sc) == 0
                                      else f"SC{int(sc):02d}" + (quart or "")) + f"_{now:%Y%m%d_%H%M}.xlsx"
    return out, nom


def _dt(s):
    if not s:
        return None
    try:
        d = dt.datetime.fromisoformat(s.replace("Z", "+00:00"))
        return d.astimezone().replace(tzinfo=None) if d.tzinfo else d
    except ValueError:
        return s


def _print(ws, portee, landscape, titles=None, one_page=False):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, (1 if one_page else 0)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    if titles:
        ws.print_title_rows = titles
    ws.oddHeader.left.text = "Contrôle des panneaux installés – " + portee
    ws.oddHeader.left.size = 8
    ws.oddHeader.right.text = "Hassi Delaa 316,80 MW"
    ws.oddHeader.right.size = 8
    ws.oddFooter.left.text = "Édité le &D à &T"
    ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Page &P / &N"
    ws.oddFooter.right.size = 8


# ====================================================================== routes
def register(app):
    mob = {"m_zxing", "api_m_panneaux", "api_m_panneaux_zone", "api_m_carton"}
    declarations.MOBILE_ENDPOINTS.update(mob)
    auth.OPEN_ENDPOINTS.update(mob)
    office = {"suivi_panneaux"}
    auth.ENDPOINT_DROITS.update({"panneaux_page": office, "api_panneaux_resume": office,
                                 "api_panneaux_liste": office, "api_panneaux_excel": office,
                                 "api_panneaux_rapports": office, "api_panneaux_cartons": office,
                                 "api_panneaux_carton_photo": office,
                                 "api_panneaux_supp_vu": office,
                                 "api_panneaux_scan_admin": {"admin"}, "api_panneaux_rapport_suppr": {"admin"},
                                 "api_panneaux_rapport_admin": {"admin"},
                                 "api_panneaux_carton_admin": {"admin"}})
    db().close()

    @app.route("/m/zxing.min.js")
    def m_zxing():
        r = send_file(ZXING, mimetype="application/javascript", max_age=86400)
        return r

    @app.route("/api/m/panneaux", methods=["POST"])
    @declarations.need_token
    def api_m_panneaux(u):
        """Lot de scans envoyé par le téléphone : {ajouts:[{id,serie,sc,quart,scanne_le,gps}], suppressions:[id]}."""
        if "scan_panneaux" not in u["droits"]:
            return jsonify({"error": "Votre compte ne peut pas scanner les panneaux."}), 403
        b = request.get_json(silent=True) or {}
        nsc, quarts = champ()
        now = dt.datetime.now().isoformat(timespec="seconds")
        ok, refus, doublons, n_supp, sup_ids, n_mod = [], {}, {}, 0, [], 0
        nouveaux, rids, info = {}, {}, None
        fref = format_ref()
        with _lock, db() as c:
            for s in (b.get("ajouts") or [])[:500]:
                sid, serie = str(s.get("id") or ""), str(s.get("serie") or "").strip()
                try:
                    sc = int(s.get("sc"))
                except (TypeError, ValueError):
                    sc = 0
                q = str(s.get("quart") or "")
                if not ID_RE.match(sid) or not SERIE_RE.match(serie) or not zone_ok(sc, q, nsc, quarts):
                    refus[sid] = "Scan invalide"
                    continue
                if not s.get("supprime"):
                    err = code_incoherent(serie, fref)
                    if err:
                        refus[sid] = err + " : rescannez le panneau"
                        continue
                g = s.get("gps") if isinstance(s.get("gps"), dict) else {}
                liste = " ".join(str(s.get("liste") or "").split())[:80]
                # modification d'un scan déjà reçu : seuls les champs changés sur le téléphone sont appliqués
                m = s.get("modif") if isinstance(s.get("modif"), dict) else None
                old = c.execute("SELECT * FROM scans WHERE id=?", (sid,)).fetchone() if m and not s.get("supprime") else None
                if old is not None:
                    if old["auteur"] != u["user"]:
                        refus[sid] = "Ce panneau n'est pas à votre nom"
                        continue
                    if old["supprime"]:
                        ok.append(sid)  # supprimé entre-temps : rien à modifier
                        continue
                    new = {"serie": serie if "serie" in m else old["serie"],
                           "sc": sc if ("sc" in m or "quart" in m) else old["sc"],
                           "quart": q if ("sc" in m or "quart" in m) else old["quart"],
                           "liste": (liste or None) if "liste" in m else old["liste"]}
                    if not zone_ok(new["sc"], new["quart"], nsc, quarts):
                        refus[sid] = "Zone invalide"
                        continue
                    ch = []
                    if new["serie"] != old["serie"]:
                        ch.append(f"n° {old['serie']} → {new['serie']}")
                    if (new["sc"], new["quart"]) != (old["sc"], old["quart"]):
                        ch.append(f"{zlabel(old['sc'], old['quart'])} → {zlabel(new['sc'], new['quart'])}")
                    rid = old["rapport"]
                    if (new["liste"] or "") != (old["liste"] or ""):
                        ch.append(f"liste « {old['liste'] or '—'} » → « {new['liste'] or '—'} »")
                        rid = _rapport(c, u, now, new["liste"] or "")
                        rids[new["liste"] or ""] = rid
                        nouveaux[rid] = nouveaux.get(rid, 0) + 1
                        if old["rapport"] and old["rapport"] not in rids.values():
                            rids["\0" + old["rapport"]] = old["rapport"]
                    if ch:
                        c.execute("UPDATE scans SET serie=?, sc=?, quart=?, liste=?, rapport=?, modifie_le=?, "
                                  "modif=TRIM(COALESCE(modif || ' ; ', '') || ?) WHERE id=?",
                                  (new["serie"], new["sc"], new["quart"], new["liste"], rid, now, ", ".join(ch), sid))
                        n_mod += 1
                    ok.append(sid)
                    other = c.execute("SELECT * FROM scans WHERE serie=? AND id<>? AND supprime=0 ORDER BY recu LIMIT 1",
                                      (new["serie"], sid)).fetchone()
                    if other:
                        doublons[sid] = "Déjà scanné par " + _who(other)
                    continue
                if liste not in rids:
                    rids[liste] = _rapport(c, u, now, liste)
                rid = rids[liste]
                # scanné puis supprimé sur le téléphone avant tout envoi : gardé au bureau comme « supprimé » (en rouge)
                sup = bool(s.get("supprime"))
                cur = c.execute("INSERT OR IGNORE INTO scans(id,serie,sc,quart,scanne_le,recu,auteur,auteur_nom,lat,lon,rapport,liste,"
                                "supprime,supprime_le) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                                (sid, serie, sc, q, str(s.get("scanne_le") or now)[:30], now, u["user"], u["nom"],
                                 g.get("lat"), g.get("lon"), rid, liste or None, 1 if sup else 0,
                                 (str(s.get("supprime_le") or now)[:30]) if sup else None))
                nouveaux[rid] = nouveaux.get(rid, 0) + cur.rowcount  # 0 si le téléphone renvoie un scan déjà reçu
                if sup:
                    if cur.rowcount:
                        n_supp += 1
                    else:  # déjà reçu (envoi précédent) : la suppression s'applique
                        n_supp += c.execute("UPDATE scans SET supprime=1, supprime_le=? WHERE id=? AND auteur=? AND supprime=0",
                                            (now, sid, u["user"])).rowcount
                    sup_ids.append(sid)
                    continue
                ok.append(sid)
                other = c.execute("SELECT * FROM scans WHERE serie=? AND id<>? AND supprime=0 ORDER BY recu LIMIT 1",
                                  (serie, sid)).fetchone()
                if other:
                    doublons[sid] = "Déjà scanné par " + _who(other)
            supp = list(sup_ids)
            for sid in (b.get("suppressions") or [])[:500]:
                sid = str(sid)
                if ID_RE.match(sid):
                    # seul l'auteur supprime ses scans ; un scan jamais arrivé est simplement confirmé
                    cur = c.execute("UPDATE scans SET supprime=1, supprime_le=? WHERE id=? AND auteur=? AND supprime=0",
                                    (now, sid, u["user"]))
                    supp.append(sid)
                    if cur.rowcount:
                        n_supp += 1
                        rid = c.execute("SELECT rapport FROM scans WHERE id=?", (sid,)).fetchone()[0]
                        if rid and rid not in rids.values():
                            rids["\0" + rid] = rid  # la liste touchée est renvoyée au téléphone
            infos = []
            for rid in rids.values():
                if not nouveaux.get(rid) and not c.execute("SELECT 1 FROM scans WHERE rapport=? LIMIT 1", (rid,)).fetchone():
                    c.execute("DELETE FROM rapports WHERE id=?", (rid,))  # que des renvois : pas de rapport vide
                    continue
                if nouveaux.get(rid):
                    c.execute("UPDATE rapports SET recu=? WHERE id=?", (now, rid))
                i = rapport_info(c, rid)
                c.execute("UPDATE rapports SET n=? WHERE id=?", (i["n"], rid))
                infos.append(i)
            info = infos[-1] if infos else None
        n_aj = len(ok) - n_mod
        if n_aj > 0 and info:
            notification.grouper("pan-" + u["user"], f"{u['nom']} a envoyé {n_aj} panneau(x) scanné(s)",
                                 [(f"Liste « {info['nom']} » · " if info.get("nom") else "") + f"{info['n']} panneau(x) dans la liste",
                                  ", ".join(info.get("zones") or [])[:120]],
                                 notification.lien("/panneaux"), f"{u['nom']} a envoyé des panneaux scannés ({{n}} envois)",
                                 delai=60, type_="panneaux", bouton="Ouvrir les panneaux")
        if ok or supp:
            auth.log_action("panneaux scannés", f"{len(ok) - n_mod} ajout(s), {len(supp)} suppression(s)"
                            + (f", {n_mod} modification(s)" if n_mod else ""), user=u["nom"])
        rap = {"id": info["id"], "recu": info["recu"], "n": info["n"], "nom": info.get("nom") or ""} if info else None
        return jsonify({"ok": ok, "refus": refus, "doublons": doublons, "suppressions": supp, "recu": now, "rapport": rap,
                        "supprimes": n_supp, "modifies": n_mod})

    @app.route("/api/m/panneaux/carton", methods=["POST"])
    @declarations.need_token
    def api_m_carton(u):
        """Carton livré abîmé, non ouvert : zone, n° du carton, panneaux par carton, estimation, dégâts, photos."""
        if "scan_panneaux" not in u["droits"]:
            return jsonify({"error": "Votre compte ne peut pas déclarer de panneaux."}), 403
        try:
            d = __import__("json").loads(request.form.get("data") or "{}")
        except ValueError:
            return jsonify({"error": "Données illisibles", "definitif": True}), 400
        cid = str(d.get("id") or "")
        nsc, quarts = champ()
        txt = lambda k, n: " ".join(str(d.get(k) or "").split())[:n]
        try:
            sc, par, est = int(d.get("sc")), int(d.get("par_carton") or 0), int(d.get("estimation"))
        except (TypeError, ValueError):
            return jsonify({"error": "Nombres invalides", "definitif": True}), 400
        q = str(d.get("quart") or "")
        if not ID_RE.match(cid) or not zone_ok(sc, q, nsc, quarts) or not 0 <= est <= 1000 or not 0 <= par <= 1000:
            return jsonify({"error": "Déclaration invalide", "definitif": True}), 400
        now = dt.datetime.now().isoformat(timespec="seconds")
        with _lock, db() as c:
            old = c.execute("SELECT * FROM cartons WHERE id=?", (cid,)).fetchone()
            if old and d.get("modif"):  # modification depuis le téléphone : champs remplacés, nouvelles photos ajoutées
                if old["auteur"] != u["user"]:
                    return jsonify({"error": "Ce carton n'est pas à votre nom.", "definitif": True}), 403
                if d.get("modif") == old["modifie_le"]:  # renvoi de la même modification
                    return jsonify({"ok": True, "deja": True, "recu": now})
                dd = os.path.join(CARTONS_DIR, cid)
                lists = {}
                for key, champ_, pref, mx in (("photos", "photos", "photo", 10), ("packing", "packing", "packing", 5)):
                    L = [x for x in (old[champ_] or "").split("|") if x]
                    garder = d.get(key + "_garder")  # photos déjà au bureau que l'ingénieur a gardées
                    if isinstance(garder, list):
                        L = [x for x in L if x in garder]
                    used = {x for x in os.listdir(dd)} if os.path.isdir(dd) else set()
                    for f in request.files.getlist(key):
                        if len(L) >= mx:
                            break
                        i = 1
                        while f"{pref}{i:02d}.jpg" in used:
                            i += 1
                        name = f"{pref}{i:02d}.jpg"
                        os.makedirs(dd, exist_ok=True)
                        f.save(os.path.join(dd, name))
                        used.add(name)
                        L.append(name)
                    lists[key] = L
                c.execute("UPDATE cartons SET sc=?, quart=?, carton=?, par_carton=?, estimation=?, part=?, degats=?, remarque=?, "
                          "photos=?, packing=?, modifie_le=? WHERE id=?",
                          (sc, q, txt("carton", 80), par, est, txt("part", 60), txt("degats", 200),
                           str(d.get("remarque") or "").strip()[:1000], "|".join(lists["photos"]),
                           "|".join(lists["packing"]) or None, str(d.get("modif"))[:40], cid))
                auth.log_action("carton abîmé modifié", f"{zlabel(sc, q)} : {est} panneau(x) estimé(s)", user=u["nom"])
                return jsonify({"ok": True, "recu": now, "modifie": True})
            if old:
                return jsonify({"ok": True, "deja": True, "recu": now})  # renvoi : déjà reçu
            dd = os.path.join(CARTONS_DIR, cid)
            photos = []
            for i, f in enumerate(request.files.getlist("photos")[:10], 1):
                os.makedirs(dd, exist_ok=True)
                name = f"photo{i:02d}.jpg"
                f.save(os.path.join(dd, name))
                photos.append(name)
            pks = []
            for i, f in enumerate(request.files.getlist("packing")[:5], 1):  # photos de la packing list
                os.makedirs(dd, exist_ok=True)
                name = f"packing{i:02d}.jpg"
                f.save(os.path.join(dd, name))
                pks.append(name)
            g = d.get("gps") if isinstance(d.get("gps"), dict) else {}
            c.execute("INSERT INTO cartons(id,auteur,auteur_nom,sc,quart,carton,par_carton,estimation,part,degats,remarque,"
                      "photos,lat,lon,fait_le,recu,packing) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
                      (cid, u["user"], u["nom"], sc, q, txt("carton", 80), par, est, txt("part", 60), txt("degats", 200),
                       str(d.get("remarque") or "").strip()[:1000], "|".join(photos), g.get("lat"), g.get("lon"),
                       txt("fait_le", 30) or now, now, "|".join(pks) or None))
        auth.log_action("carton abîmé déclaré", f"{sc} {q} : {est} panneau(x) estimé(s)", user=u["nom"])
        notification.envoyer(f"Carton abîmé déclaré par {u['nom']}",
                             [f"{zlabel(sc, q)} : environ {est} panneau(x) abîmé(s)" + (f" · carton {txt('carton', 80)}" if txt("carton", 80) else ""),
                              txt("degats", 200)], notification.lien("/panneaux"), tag="carton-" + cid, type_="panneaux",
                             bouton="Ouvrir les panneaux")
        return jsonify({"ok": True, "recu": now})

    @app.route("/api/panneaux/cartons")
    def api_panneaux_cartons():
        L = cartons()
        return jsonify({"cartons": L, "total": sum(r["estimation"] or 0 for r in L)})

    @app.route("/api/panneaux/carton/<cid>/<name>")
    def api_panneaux_carton_photo(cid, name):
        if not ID_RE.match(cid) or not re.fullmatch(r"photo\d{2}\.jpg|packing(\d{2})?\.jpg", name):
            return jsonify({"error": "Introuvable"}), 404
        p = os.path.join(CARTONS_DIR, cid, name)
        return send_file(p, mimetype="image/jpeg") if os.path.exists(p) else (jsonify({"error": "Introuvable"}), 404)

    @app.route("/api/m/panneaux/zone")
    @declarations.need_token
    def api_m_panneaux_zone(u):
        """Nombre de panneaux déjà reçus au bureau pour une zone (tous ingénieurs / les miens)."""
        try:
            sc = int(request.args.get("sc"))
        except (TypeError, ValueError):
            return jsonify({"error": "Sous-champ invalide"}), 400
        q = request.args.get("quart", "")
        with db() as c:
            tot = c.execute("SELECT COUNT(*) FROM scans WHERE supprime=0 AND sc=? AND quart=?", (sc, q)).fetchone()[0]
            mine = c.execute("SELECT COUNT(*) FROM scans WHERE supprime=0 AND sc=? AND quart=? AND auteur=?",
                             (sc, q, u["user"])).fetchone()[0]
            # tout ce que le bureau a reçu à mon nom (tous mes téléphones)
            moi = c.execute("SELECT COUNT(*), SUM(recu>=?) FROM scans WHERE supprime=0 AND auteur=?",
                            (dt.date.today().isoformat(), u["user"])).fetchone()
            r = c.execute("SELECT id FROM rapports WHERE auteur=? ORDER BY recu DESC, rowid DESC LIMIT 1", (u["user"],)).fetchone()
            der = rapport_info(c, r["id"]) if r else None
        return jsonify({"format": format_ref(), "total": tot, "miens": mine, "moi": {"total": moi[0] or 0, "aujourdhui": moi[1] or 0},
                        "dernier_rapport": {"recu": der["recu"], "n": der["n"], "vu_bureau": bool(der["telecharge_le"])} if der else None})

    # ---------------- bureau
    @app.route("/panneaux")
    def panneaux_page():
        return Response(OFFICE_PAGE, mimetype="text/html")

    @app.route("/api/panneaux/resume")
    def api_panneaux_resume():
        nsc, quarts = champ()
        with db() as c:
            grid = {f"{r[0]}{r[1]}": r[2] for r in c.execute(
                "SELECT sc, quart, COUNT(*) FROM scans WHERE supprime=0 GROUP BY sc, quart")}
            per = [dict(nom=r[0], n=r[1], dernier=r[2]) for r in c.execute(
                "SELECT auteur_nom, COUNT(*), MAX(recu) FROM scans WHERE supprime=0 GROUP BY auteur ORDER BY 2 DESC")]
            dups = c.execute("SELECT COUNT(*) FROM (SELECT serie FROM scans WHERE supprime=0 "
                             "GROUP BY serie HAVING COUNT(*)>1)").fetchone()[0]
            total = c.execute("SELECT COUNT(*) FROM scans WHERE supprime=0").fetchone()[0]
            today = c.execute("SELECT COUNT(*) FROM scans WHERE supprime=0 AND recu>=?",
                              (dt.date.today().isoformat(),)).fetchone()[0]
            supp = [dict(r) for r in c.execute(
                "SELECT s.id, s.serie, s.sc, s.quart, s.scanne_le, s.supprime_le, s.auteur_nom, s.liste, r.telecharge_le "
                "FROM scans s LEFT JOIN rapports r ON r.id=s.rapport WHERE s.supprime=1 AND s.supp_vu IS NULL "
                "ORDER BY s.supprime_le DESC LIMIT 500")]
        return jsonify({"sous_champs": nsc, "quarts": quarts, "grille": grid, "ingenieurs": per,
                        "doublons": dups, "total": total, "aujourdhui": today, "supprimes": supp})

    @app.route("/api/panneaux/supprimes/vu", methods=["POST"])
    def api_panneaux_supp_vu():
        """Le bureau a vu les suppressions : elles quittent le bandeau rouge (restent dans la liste et l'Excel)."""
        with _lock, db() as c:
            c.execute("UPDATE scans SET supp_vu=? WHERE supprime=1 AND supp_vu IS NULL",
                      (dt.datetime.now().isoformat(timespec="seconds"),))
        return jsonify({"ok": True})

    @app.route("/api/panneaux/liste")
    def api_panneaux_liste():
        # supprimés aussi (affichés en rouge), sauf filtre doublons
        where, args = (["supprime=0"] if request.args.get("doublons") == "1" or request.args.get("supp") == "0" else []), []
        if request.args.get("sc"):
            where.append("sc=?"); args.append(int(request.args["sc"]))
        if request.args.get("quart"):
            where.append("quart=?"); args.append(request.args["quart"])
        if request.args.get("q"):
            where.append("serie LIKE ?"); args.append("%" + request.args["q"].strip() + "%")
        if request.args.get("rapport"):
            where.append("rapport=?"); args.append(request.args["rapport"])
        if request.args.get("doublons") == "1":
            where.append("serie IN (SELECT serie FROM scans WHERE supprime=0 GROUP BY serie HAVING COUNT(*)>1)")
        with db() as c:
            rows = c.execute(f"SELECT id, serie, sc, quart, liste, scanne_le, recu, auteur_nom, supprime, supprime_le, modifie_le, modif FROM scans "
                             f"WHERE {' AND '.join(where) or '1=1'} "
                             "ORDER BY recu DESC, scanne_le DESC LIMIT " + ("5000" if request.args.get("rapport") else "500"), args).fetchall()
        return jsonify([dict(r) for r in rows])

    # ---------- super admin : modifier / supprimer n'importe quel scan, liste ou carton depuis le bureau
    def _par():
        return (auth.current_user() or {}).get("nom", "") or "bureau"

    @app.route("/api/panneaux/scan/<sid>", methods=["POST"])
    def api_panneaux_scan_admin(sid):
        b = request.get_json(silent=True) or {}
        act, now, par = b.get("action"), dt.datetime.now().isoformat(timespec="seconds"), _par()
        with _lock, db() as c:
            old = c.execute("SELECT * FROM scans WHERE id=?", (sid,)).fetchone()
            if not old:
                return jsonify({"error": "Panneau introuvable"}), 404
            if act == "supprimer":
                c.execute("UPDATE scans SET supprime=1, supprime_le=?, supp_vu=?, modif=TRIM(COALESCE(modif || ' ; ', '') || ?) "
                          "WHERE id=? AND supprime=0", (now, now, f"supprimé au bureau par {par}", sid))
                msg = f"{old['serie']} supprimé"
            elif act == "restaurer":
                c.execute("UPDATE scans SET supprime=0, supprime_le=NULL, modifie_le=?, "
                          "modif=TRIM(COALESCE(modif || ' ; ', '') || ?) WHERE id=?", (now, f"restauré au bureau par {par}", sid))
                msg = f"{old['serie']} restauré"
            elif act == "modifier":
                nsc, quarts = champ()
                serie = str(b.get("serie") or "").strip()
                try:
                    sc = int(b.get("sc"))
                except (TypeError, ValueError):
                    return jsonify({"error": "Sous-champ invalide"}), 400
                q, liste = str(b.get("quart") or ""), " ".join(str(b.get("liste") or "").split())[:80] or None
                if not SERIE_RE.match(serie):
                    return jsonify({"error": "N° de série invalide"}), 400
                if not zone_ok(sc, q, nsc, quarts):
                    return jsonify({"error": "Zone invalide"}), 400
                ch = []
                if serie != old["serie"]:
                    ch.append(f"n° {old['serie']} → {serie}")
                if (sc, q) != (old["sc"], old["quart"]):
                    ch.append(f"{zlabel(old['sc'], old['quart'])} → {zlabel(sc, q)}")
                rid = old["rapport"]
                if (liste or "") != (old["liste"] or ""):
                    ch.append(f"liste « {old['liste'] or '—'} » → « {liste or '—'} »")
                    rid = _rapport(c, {"user": old["auteur"], "nom": old["auteur_nom"]}, now, liste or "")
                if not ch:
                    return jsonify({"ok": True})
                c.execute("UPDATE scans SET serie=?, sc=?, quart=?, liste=?, rapport=?, modifie_le=?, "
                          "modif=TRIM(COALESCE(modif || ' ; ', '') || ?) WHERE id=?",
                          (serie, sc, q, liste, rid, now, ", ".join(ch) + f" (bureau, {par})", sid))
                if old["rapport"] and old["rapport"] != rid and not c.execute(
                        "SELECT 1 FROM scans WHERE rapport=? LIMIT 1", (old["rapport"],)).fetchone():
                    c.execute("DELETE FROM rapports WHERE id=?", (old["rapport"],))  # liste vidée
                msg = f"{old['serie']} : " + ", ".join(ch)
            else:
                return jsonify({"error": "Action inconnue"}), 400
        auth.log_action("panneau scanné (super admin)", msg)
        return jsonify({"ok": True})

    @app.route("/api/panneaux/rapports/<rid>/supprimer", methods=["POST"])
    def api_panneaux_rapport_suppr(rid):
        now, par = dt.datetime.now().isoformat(timespec="seconds"), _par()
        with _lock, db() as c:
            r = c.execute("SELECT * FROM rapports WHERE id=?", (rid,)).fetchone()
            if not r:
                return jsonify({"error": "Liste introuvable"}), 404
            n = c.execute("UPDATE scans SET supprime=1, supprime_le=?, supp_vu=?, modif=TRIM(COALESCE(modif || ' ; ', '') || ?) "
                          "WHERE rapport=? AND supprime=0", (now, now, f"liste supprimée au bureau par {par}", rid)).rowcount
            c.execute("UPDATE rapports SET supprime_le=?, supprime_par=? WHERE id=?", (now, par, rid))
        auth.log_action("liste de panneaux supprimée (super admin)", f"« {r['nom'] or 'sans nom'} » de {r['auteur_nom']} : {n} panneau(x)")
        return jsonify({"ok": True, "n": n})

    @app.route("/api/panneaux/rapports/<rid>", methods=["POST"])
    def api_panneaux_rapport_admin(rid):
        """Super admin : modifier une liste reçue (nom, ingénieur, zone de tous ses panneaux) ou restaurer une liste supprimée."""
        b = request.get_json(silent=True) or {}
        act, now, par = b.get("action"), dt.datetime.now().isoformat(timespec="seconds"), _par()
        with _lock, db() as c:
            r = c.execute("SELECT * FROM rapports WHERE id=?", (rid,)).fetchone()
            if not r:
                return jsonify({"error": "Liste introuvable"}), 404
            if act == "restaurer":
                if not r["supprime_le"]:
                    return jsonify({"error": "Cette liste n'est pas supprimée"}), 400
                n = c.execute("UPDATE scans SET supprime=0, supprime_le=NULL, modifie_le=?, modif=TRIM(COALESCE(modif || ' ; ', '') || ?) "
                              "WHERE rapport=? AND supprime=1 AND supprime_le=?",
                              (now, f"liste restaurée au bureau par {par}", rid, r["supprime_le"])).rowcount
                c.execute("UPDATE rapports SET supprime_le=NULL, supprime_par=NULL WHERE id=?", (rid,))
                msg = f"liste « {r['nom'] or 'sans nom'} » de {r['auteur_nom']} restaurée : {n} panneau(x)"
            elif act == "modifier":
                ch, ch_scan, args = [], [], []
                nom = " ".join(str(b.get("nom") or "").split())[:80] or None
                if (nom or "") != (r["nom"] or ""):
                    ch.append(f"nom « {r['nom'] or 'sans nom'} » → « {nom or 'sans nom'} »")
                    c.execute("UPDATE rapports SET nom=? WHERE id=?", (nom, rid))
                    ch_scan.append("liste=?"); args.append(nom)
                auteur = str(b.get("auteur") or r["auteur"])
                if auteur != r["auteur"]:
                    u = auth.load_users().get(auteur)
                    if not u:
                        return jsonify({"error": "Ingénieur inconnu"}), 400
                    unom = u.get("nom", auteur)
                    ch.append(f"ingénieur {r['auteur_nom']} → {unom}")
                    c.execute("UPDATE rapports SET auteur=?, auteur_nom=? WHERE id=?", (auteur, unom, rid))
                    ch_scan += ["auteur=?", "auteur_nom=?"]; args += [auteur, unom]
                if b.get("sc") not in (None, ""):  # déplacer tous les panneaux de la liste
                    nsc, quarts = champ()
                    try:
                        sc = int(b.get("sc"))
                    except (TypeError, ValueError):
                        return jsonify({"error": "Sous-champ invalide"}), 400
                    q = str(b.get("quart") or "")
                    if not zone_ok(sc, q, nsc, quarts):
                        return jsonify({"error": "Zone invalide"}), 400
                    ch.append(f"tous les panneaux → {zlabel(sc, q)}")
                    ch_scan += ["sc=?", "quart=?"]; args += [sc, q]
                if not ch:
                    return jsonify({"ok": True, "n": 0})
                n = c.execute(f"UPDATE scans SET {', '.join(ch_scan + ['modifie_le=?'])}, "
                              "modif=TRIM(COALESCE(modif || ' ; ', '') || ?) WHERE rapport=? AND supprime=0",
                              args + [now, "liste modifiée au bureau : " + ", ".join(ch) + f" ({par})", rid]).rowcount
                msg = f"liste « {r['nom'] or 'sans nom'} » de {r['auteur_nom']} : " + ", ".join(ch) + f" ({n} panneau(x))"
            else:
                return jsonify({"error": "Action inconnue"}), 400
        auth.log_action("liste de panneaux (super admin)", msg)
        return jsonify({"ok": True, "n": n})

    @app.route("/api/panneaux/cartons/<cid>", methods=["POST"])
    def api_panneaux_carton_admin(cid):
        b = request.get_json(silent=True) or {}
        act, now, par = b.get("action"), dt.datetime.now().isoformat(timespec="seconds"), _par()
        with _lock, db() as c:
            old = c.execute("SELECT * FROM cartons WHERE id=?", (cid,)).fetchone()
            if not old:
                return jsonify({"error": "Carton introuvable"}), 404
            if act == "supprimer":  # retiré de la liste et de l'Excel ; ligne et photos gardées sur le PC
                c.execute("UPDATE cartons SET supprime=1, modifie_le=? WHERE id=?", (now, cid))
                msg = f"carton {old['carton'] or cid} supprimé"
            elif act == "modifier":
                nsc, quarts = champ()
                txt = lambda k, n: " ".join(str(b.get(k) or "").split())[:n]
                try:
                    sc, par_c, est = int(b.get("sc")), int(b.get("par_carton") or 0), int(b.get("estimation"))
                except (TypeError, ValueError):
                    return jsonify({"error": "Nombres invalides"}), 400
                q = str(b.get("quart") or "")
                if not zone_ok(sc, q, nsc, quarts) or not 0 <= est <= 1000 or not 0 <= par_c <= 1000:
                    return jsonify({"error": "Valeurs invalides"}), 400
                c.execute("UPDATE cartons SET sc=?, quart=?, carton=?, par_carton=?, estimation=?, part=?, degats=?, remarque=?, "
                          "modifie_le=? WHERE id=?", (sc, q, txt("carton", 80), par_c, est, txt("part", 60), txt("degats", 200),
                                                      str(b.get("remarque") or "").strip()[:1000], now, cid))
                msg = f"carton {txt('carton', 80) or cid} modifié : {zlabel(sc, q)}, {est} panneau(x)"
            else:
                return jsonify({"error": "Action inconnue"}), 400
        auth.log_action("carton abîmé (super admin)", f"{msg} (par {par})")
        return jsonify({"ok": True})

    @app.route("/api/panneaux/rapports")
    def api_panneaux_rapports():
        """Rapports reçus des ingénieurs (le plus récent d'abord) ; « nouveau » = Excel pas encore téléchargé."""
        with db() as c:
            ids = [r[0] for r in c.execute("SELECT id FROM rapports WHERE supprime_le IS NULL ORDER BY recu DESC, rowid DESC LIMIT 100")]
            out = [rapport_info(c, i) for i in ids]
            sup = [rapport_info(c, r[0]) for r in c.execute(
                "SELECT id FROM rapports WHERE supprime_le IS NOT NULL ORDER BY supprime_le DESC LIMIT 50")]
        out = [r for r in out if r and (r["n"] or r["n_supp"])]
        ing = sorted(({"user": k, "nom": u.get("nom", k)} for k, u in auth.load_users().items()), key=lambda x: x["nom"].lower())
        return jsonify({"rapports": out, "nouveaux": sum(1 for r in out if not r["telecharge_le"]),
                        "supprimes": [r for r in sup if r], "ingenieurs": ing})

    @app.route("/api/panneaux/excel")
    def api_panneaux_excel():
        rid = request.args.get("rapport") or None
        if rid:
            with db() as c:
                if not c.execute("SELECT 1 FROM rapports WHERE id=?", (rid,)).fetchone():
                    return jsonify({"error": "Rapport introuvable"}), 404
        out, nom = excel(request.args.get("sc") or None, request.args.get("quart") or None, rid)
        if rid:
            with _lock, db() as c:
                c.execute("UPDATE rapports SET telecharge_le=COALESCE(telecharge_le,?), telecharge_par=COALESCE(telecharge_par,?) WHERE id=?",
                          (dt.datetime.now().isoformat(timespec="seconds"), (auth.current_user() or {}).get("nom", ""), rid))
        auth.log_action("export Excel panneaux", nom)
        return send_file(out, as_attachment=True, download_name=nom,
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


OFFICE_PAGE = r"""<!doctype html>
<html lang="fr"><head><meta charset="utf-8"><title>Contrôle des panneaux installés</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
:root{--bg:#f4f5f7;--card:#fff;--ink:#1d2330;--mut:#6b7280;--line:#dfe3ea;--acc:#1f5fbf;--err:#b42318}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font:14px/1.45 "Segoe UI",system-ui,sans-serif}
header{background:#1d2330;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
header h1{font-size:18px;margin:0;font-weight:600}header .sp{flex:1}
header button{background:transparent;color:#cfd6e4;border:1px solid #485166;border-radius:6px;padding:6px 10px;cursor:pointer}
main{max-width:1250px;margin:0 auto;padding:20px;display:grid;gap:14px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 18px}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(170px,1fr));gap:12px}
.kpi b{display:block;font-size:26px}.kpi span{color:var(--mut);font-size:12.5px}
.btn{background:var(--acc);color:#fff;border:0;border-radius:6px;padding:8px 12px;font:inherit;font-weight:600;cursor:pointer}
.btn.sec{background:#eef2f7;color:var(--ink)}
select,input{font:inherit;padding:7px 9px;border:1px solid var(--line);border-radius:6px;background:#fff}
.grid{display:grid;grid-template-columns:repeat(6,1fr);gap:8px}
.sc{border:1px solid var(--line);border-radius:8px;padding:6px 8px;cursor:pointer}.sc.on{outline:2px solid var(--acc)}
.sc .t{font-size:12px;color:var(--mut);display:flex;justify-content:space-between}
.qs{display:grid;grid-template-columns:1fr 1fr;gap:3px;margin-top:4px}
.q{border-radius:4px;text-align:center;font-size:12px;padding:3px 0}
table{width:100%;border-collapse:collapse}td,th{padding:6px 8px;border-bottom:1px solid var(--line);text-align:left}
th{font-size:12px;color:var(--mut);font-weight:600}.mono{font-family:Consolas,monospace}
.small{color:var(--mut);font-size:12.5px}.dup{color:var(--err);font-weight:600}
.new{background:#fff4e5;color:#b25b00;border-radius:5px;padding:1px 7px;font-size:12px;font-weight:600}
.seen{color:#16794a;font-size:12.5px}tr.nv td{background:#fffaf2}
.badge{background:#b42318;color:#fff;border-radius:999px;padding:1px 8px;font-size:12px;margin-left:4px}
tr.sup td{color:#b42318;background:#fff1f0}
.ab{border:1px solid var(--line);background:#fff;border-radius:6px;padding:3px 7px;cursor:pointer;font-size:13px}.ab:hover{background:#eef2f7}.ab.rm{color:#b42318}
dialog{border:0;border-radius:10px;padding:0;width:min(460px,94vw);box-shadow:0 10px 40px rgba(0,0,0,.25)}dialog::backdrop{background:rgba(20,25,35,.45)}
dialog form{padding:18px 20px;display:grid;gap:6px}dialog label{font-size:12.5px;color:var(--mut);margin-top:6px}dialog input,dialog select,dialog textarea{width:100%;font:inherit}
.adm{display:none}tr.sup td.mono{text-decoration:line-through}
.suppc{border:2px solid #b42318;background:#fff7f6}.suppc b.t{color:#b42318}.rs{color:#b42318;font-weight:600;font-size:12.5px}
</style></head><body>
<header><h1>Contrôle des panneaux installés</h1><span class="small" style="color:#aab3c5">numéros de série scannés sur site (app RFI Terrain)</span><span class="sp"></span>
<button class="gen" onclick="location.href='/'">Générateur RFI</button><button class="dec" onclick="location.href='/declarations'">Déclarations</button><button onclick="location.href='/logout'">Déconnexion</button></header>
<main>
 <div class="kpis" id="kpis"></div>
 <div class="card suppc" id="spCard" hidden><div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:6px">
   <b class="t" style="flex:1">⚠ Panneaux supprimés par les ingénieurs <span id="spN"></span></b>
   <span class="small">scannés puis retirés depuis le téléphone · non comptés · aussi dans l'Excel (feuille « Panneaux supprimés »)</span>
   <button class="btn sec" onclick="spVu()">✔ Vu</button></div>
  <table id="sps"></table></div>
 <div class="card"><div style="display:flex;gap:10px;align-items:baseline;flex-wrap:wrap;margin-bottom:6px">
   <b style="flex:1">Rapports reçus des ingénieurs <span id="rapN"></span></b><span class="small">un rapport = une liste nommée par l'ingénieur dans l'app (ou, sans nom, ce qu'il a envoyé en une synchronisation)</span></div>
  <table id="raps"></table><div class="small" id="rapMore"></div></div>
 <div class="card" id="ctCard" hidden><div style="display:flex;gap:10px;align-items:baseline;flex-wrap:wrap;margin-bottom:6px">
   <b style="flex:1">Cartons abîmés non ouverts <span id="ctN"></span></b><span class="small">estimation de l'ingénieur, à confirmer à l'ouverture · aussi dans l'Excel (feuille « Cartons abîmés »)</span></div>
  <table id="cts"></table></div>
 <div class="card"><div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:10px">
   <b style="flex:1">Avancement par sous-champ (cliquez pour filtrer)</b>
   <button class="btn" onclick="xl(false)">Excel – toute la centrale</button><button class="btn sec" id="xlSel" onclick="xl(true)" disabled>Excel – sélection</button></div>
  <div class="grid" id="grid"></div><div class="grid" id="gridHc" style="margin-top:8px"></div></div>
 <div class="card"><div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:8px">
   <b style="flex:1" id="lt">Derniers scans</b>
   <select id="fq" onchange="SEL.q=this.value;list();paint()"><option value="">Tous les quarts</option></select>
   <input id="fs" placeholder="Rechercher un n° de série" oninput="clearTimeout(window._t);window._t=setTimeout(list,300)">
   <label class="small"><input type="checkbox" id="fd" onchange="list()"> doublons seulement</label>
   <button class="btn sec" onclick="SEL={sc:'',q:''};$('fq').value='';list();paint()">Tout afficher</button></div>
  <table id="tbl"></table><div class="small" id="more"></div></div>
 <div class="card"><b>Par ingénieur</b><table id="per" style="margin-top:6px"></table></div>
</main>
<dialog id="dS"><form method="dialog" onsubmit="return false"><b>✏ Modifier le panneau <span class="small">(super admin)</span></b><div class="small" id="sInfo"></div>
 <label>N° de série</label><input id="sSerie" class="mono">
 <label>Lieu</label><select id="sLieu" onchange="$('sZc').style.display=this.value==='champ'?'flex':'none'"></select>
 <div id="sZc" style="display:flex;gap:8px"><div style="flex:1"><label>Sous-champ</label><select id="sSc"></select></div><div style="flex:1"><label>Quart</label><select id="sQ"></select></div></div>
 <label>Nom de la liste</label><input id="sListe" maxlength="80">
 <div class="small" id="sErr" style="color:var(--err)"></div>
 <div style="display:flex;gap:8px;margin-top:8px"><button class="btn" onclick="sEnr()">Enregistrer</button><button class="btn sec" onclick="$('dS').close()">Annuler</button></div></form></dialog>
<dialog id="dR"><form method="dialog" onsubmit="return false"><b>✏ Modifier la liste reçue <span class="small">(super admin)</span></b><div class="small" id="rInfo"></div>
 <label>Nom de la liste</label><input id="rNom" maxlength="80">
 <label>Ingénieur</label><select id="rAut"></select>
 <label>Zone de tous les panneaux de la liste</label><select id="rLieu" onchange="$('rZc').style.display=this.value==='champ'?'flex':'none'"></select>
 <div id="rZc" style="display:flex;gap:8px"><div style="flex:1"><label>Sous-champ</label><select id="rSc"></select></div><div style="flex:1"><label>Quart</label><select id="rQ"></select></div></div>
 <div class="small" id="rErr" style="color:var(--err)"></div>
 <div style="display:flex;gap:8px;margin-top:8px"><button class="btn" onclick="rEnr()">Enregistrer</button><button class="btn sec" onclick="$('dR').close()">Annuler</button></div></form></dialog>
<dialog id="dC"><form method="dialog" onsubmit="return false"><b>✏ Modifier le carton abîmé <span class="small">(super admin)</span></b><div class="small" id="cInfo"></div>
 <label>Lieu</label><select id="cLieu" onchange="$('cZc').style.display=this.value==='champ'?'flex':'none'"></select>
 <div id="cZc" style="display:flex;gap:8px"><div style="flex:1"><label>Sous-champ</label><select id="cSc"></select></div><div style="flex:1"><label>Quart</label><select id="cQ"></select></div></div>
 <label>Code de la packing list</label><input id="cCode" class="mono" maxlength="80">
 <div style="display:flex;gap:8px"><div style="flex:1"><label>Panneaux abîmés (estimation)</label><input id="cEst" type="number" min="0" max="1000"></div><div style="flex:1"><label>Panneaux par carton</label><input id="cPar" type="number" min="0" max="1000"></div></div>
 <label>Partie touchée</label><input id="cPart" maxlength="60"><label>Dégâts</label><input id="cDeg" maxlength="200"><label>Remarque</label><textarea id="cRem" rows="2"></textarea>
 <div class="small" id="cErr" style="color:var(--err)"></div>
 <div style="display:flex;gap:8px;margin-top:8px"><button class="btn" onclick="cEnr()">Enregistrer</button><button class="btn sec" onclick="$('dC').close()">Annuler</button></div></form></dialog>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api=async u=>{const r=await fetch(u);if(r.status===401){location.href='/login';throw 0}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const fd=s=>s?new Date(s).toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'short'}):'';
let R=null,SEL={sc:'',q:''},ADMIN=false,LS=[],LC=[];
const post=async(u,b)=>{const r=await fetch(u,{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(b||{})});let j={};try{j=await r.json()}catch(e){}if(!r.ok)throw new Error(j.error||('Erreur '+r.status));return j};
// super admin : choix du lieu dans les fenêtres de modification
function lieux(p,sc,q){$(p+'Lieu').innerHTML=`<option value="champ">Champ PV</option>`+Object.entries(HC).map(([k,l])=>`<option value="${k}">${l}</option>`).join('');
  $(p+'Lieu').value=+sc?'champ':q;$(p+'Sc').innerHTML=Array.from({length:R.sous_champs},(_,i)=>`<option>${i+1}</option>`).join('');$(p+'Sc').value=+sc||1;
  $(p+'Q').innerHTML=R.quarts.map(x=>`<option>${x}</option>`).join('');$(p+'Q').value=+sc?q:R.quarts[0];$(p+'Zc').style.display=+sc?'flex':'none'}
const lieuLu=p=>$(p+'Lieu').value==='champ'?{sc:+$(p+'Sc').value,quart:$(p+'Q').value}:{sc:0,quart:$(p+'Lieu').value};
let ES=null;
function sEdit(i){const r=LS[i];ES=r;$('sInfo').textContent=`Scanné par ${r.auteur_nom} le ${fd(r.scanne_le)}`;$('sSerie').value=r.serie;$('sListe').value=r.liste||'';$('sErr').textContent='';lieux('s',r.sc,r.quart);$('dS').showModal()}
async function sEnr(){try{await post('/api/panneaux/scan/'+encodeURIComponent(ES.id),{action:'modifier',serie:$('sSerie').value.trim(),...lieuLu('s'),liste:$('sListe').value});$('dS').close();load()}catch(e){$('sErr').textContent=e.message}}
async function sAct(i,act){const r=LS[i];
  if(!confirm(act==='supprimer'?`Supprimer le panneau ${r.serie} (${zl(r.sc,r.quart)}, scanné par ${r.auteur_nom}) ?\n\nIl n'est plus compté ; il reste visible en rouge et peut être restauré.`:`Restaurer le panneau ${r.serie} ?`))return;
  try{await post('/api/panneaux/scan/'+encodeURIComponent(r.id),{action:act});load()}catch(e){alert(e.message)}}
let ER=null;
function rEdit(i){const r=RAPS[i];ER=r;$('rInfo').textContent=`Reçue le ${fd(r.recu)} · ${r.n} panneau(x) · ${r.zones.join(' · ')}`;$('rNom').value=r.nom||'';
  $('rAut').innerHTML=RAP_ING.map(u=>`<option value="${esc(u.user)}">${esc(u.nom)}</option>`).join('');$('rAut').value=r.auteur;
  lieux('r',1,'');$('rLieu').insertAdjacentHTML('afterbegin','<option value="">— ne pas changer —</option>');$('rLieu').value='';$('rZc').style.display='none';$('rErr').textContent='';$('dR').showModal()}
async function rEnr(){const z=$('rLieu').value?lieuLu('r'):{};
  if(z.sc!==undefined&&!confirm(`Déplacer les ${ER.n} panneau(x) de la liste vers ${zl(z.sc,z.quart)} ?`))return;
  try{const j=await post('/api/panneaux/rapports/'+encodeURIComponent(ER.id),{action:'modifier',nom:$('rNom').value,auteur:$('rAut').value,...z});$('dR').close();load()}catch(e){$('rErr').textContent=e.message}}
async function rRest(i){const r=RAPS_SUP[i];if(!confirm(`Restaurer la liste « ${r.nom||'sans nom'} » de ${r.auteur_nom} et ses panneaux ?`))return;
  try{const j=await post('/api/panneaux/rapports/'+encodeURIComponent(r.id),{action:'restaurer'});alert(j.n+' panneau(x) restauré(s).');load()}catch(e){alert(e.message)}}
async function rSuppr(i){const r=RAPS[i];
  if(!confirm(`Supprimer toute la liste « ${r.nom||'sans nom'} » de ${r.auteur_nom} (${r.n} panneau(x)) ?\n\nLa liste disparaît et ses panneaux ne sont plus comptés. Elle reste récupérable avec « Rapports supprimés ».`))return;
  try{const j=await post('/api/panneaux/rapports/'+encodeURIComponent(r.id)+'/supprimer');alert(j.n+' panneau(x) supprimé(s).');load()}catch(e){alert(e.message)}}
let EC=null;
function cEdit(i){const r=LC[i];EC=r;$('cInfo').textContent=`Déclaré par ${r.auteur_nom} le ${fd(r.fait_le)}`;lieux('c',r.sc,r.quart);
  $('cCode').value=r.carton||'';$('cEst').value=r.estimation;$('cPar').value=r.par_carton||'';$('cPart').value=r.part||'';$('cDeg').value=r.degats||'';$('cRem').value=r.remarque||'';$('cErr').textContent='';$('dC').showModal()}
async function cEnr(){try{await post('/api/panneaux/cartons/'+encodeURIComponent(EC.id),{action:'modifier',...lieuLu('c'),carton:$('cCode').value,estimation:$('cEst').value,
  par_carton:$('cPar').value,part:$('cPart').value,degats:$('cDeg').value,remarque:$('cRem').value});$('dC').close();load()}catch(e){$('cErr').textContent=e.message}}
async function cSuppr(i){const r=LC[i];if(!confirm(`Supprimer le carton ${r.carton||''} (${r.estimation} panneau(x) estimé(s), déclaré par ${r.auteur_nom}) ?\n\nIl quitte la liste et l'Excel ; il reste gardé sur le PC.`))return;
  try{await post('/api/panneaux/cartons/'+encodeURIComponent(r.id),{action:'supprimer'});load()}catch(e){alert(e.message)}}
async function load(){R=await api('/api/panneaux/resume');
  if($('fq').options.length===1)R.quarts.forEach(q=>$('fq').insertAdjacentHTML('beforeend',`<option value="${q}">Quart ${q}</option>`));
  $('kpis').innerHTML=[[R.total.toLocaleString('fr-FR'),'panneaux scannés'],[R.aujourdhui.toLocaleString('fr-FR'),"reçus aujourd'hui"],
    [Object.keys(R.grille).length+' / '+R.sous_champs*R.quarts.length,'zones commencées (sous-champ × quart)'],
    [R.ingenieurs.length,'ingénieurs'],[`<span class="${R.doublons?'dup':''}">${R.doublons}</span>`,'n° de série en double']]
    .map(([v,l])=>`<div class="card kpi"><b>${v}</b><span>${l}</span></div>`).join('');
  $('per').innerHTML='<tr><th>Ingénieur</th><th>Panneaux</th><th>Dernier envoi</th></tr>'+R.ingenieurs.map(p=>`<tr><td>${esc(p.nom)}</td><td>${p.n.toLocaleString('fr-FR')}</td><td>${fd(p.dernier)}</td></tr>`).join('');
  sps();paint();list();raps();cts()}
function sps(){const L=R.supprimes||[];$('spCard').hidden=!L.length;if(!L.length)return;
  $('spN').innerHTML=`<span class="badge">${L.length}</span>`;
  $('sps').innerHTML='<tr><th>N° de série</th><th>Zone</th><th>Liste</th><th>Scanné le</th><th>Supprimé le</th><th>Ingénieur</th><th></th></tr>'+L.map(r=>`<tr class="sup">
   <td class="mono">${esc(r.serie)}</td><td>${esc(zl(r.sc,r.quart))}</td><td>${esc(r.liste||'')}</td><td>${fd(r.scanne_le)}</td><td>${fd(r.supprime_le)}</td><td>${esc(r.auteur_nom)}</td>
   <td>${r.telecharge_le&&r.supprime_le>=r.telecharge_le?'<b>⚠ supprimé après le téléchargement de l\'Excel</b>':''}</td></tr>`).join('')}
async function spVu(){await fetch('/api/panneaux/supprimes/vu',{method:'POST'});load()}
function paint(){const mx=Math.max(1,...Object.values(R.grille));
  $('grid').innerHTML=Array.from({length:R.sous_champs},(_,i)=>i+1).map(s=>{const tot=R.quarts.reduce((a,q)=>a+(R.grille[s+q]||0),0);
   return `<div class="sc ${String(SEL.sc)===String(s)?'on':''}" onclick="SEL={sc:SEL.sc==${s}?'':${s},q:SEL.sc==='0'?'':SEL.q};$('fq').value=SEL.q;list();paint()"><div class="t"><b style="color:var(--ink)">SC ${s}</b><span>${tot||''}</span></div>
    <div class="qs">${R.quarts.map(q=>{const n=R.grille[s+q]||0,a=n?0.15+0.85*n/mx:0;return `<div class="q" title="${s} ${q} : ${n} panneau(x)" style="background:rgba(31,95,191,${a});color:${a>.55?'#fff':'#374151'}">${q} ${n||'·'}</div>`}).join('')}</div></div>`}).join('');
  $('gridHc').innerHTML=Object.entries(HC).map(([q,l])=>{const n=R.grille['0'+q]||0,on=SEL.sc==='0'&&SEL.q===q;
   return `<div class="sc ${on?'on':''}" style="grid-column:span 3;background:#fff8ef" onclick="SEL=${on?"{sc:'',q:''}":`{sc:'0',q:'${q}'}`};list();paint()"><div class="t"><b style="color:#b25b00">${l}</b><span>${n||'·'} panneau(x)</span></div></div>`}).join('');
  $('xlSel').disabled=SEL.sc==='';$('xlSel').textContent='Excel – '+(SEL.sc==='0'?HC[SEL.q]:SEL.sc?'sous-champ '+SEL.sc+(SEL.q?' '+SEL.q:''):'sélection')}
const HC={QUARANTAINE:'Zone de quarantaine',STOCKAGE:'Zone de stockage'};
const zl=(sc,q)=>+sc===0?(HC[q]||q):sc+' '+q;
async function list(){const p=new URLSearchParams({sc:SEL.sc,quart:SEL.q,q:$('fs').value,doublons:$('fd').checked?'1':'',rapport:SEL.rap||''});
  const L=await api('/api/panneaux/liste?'+p);LS=L;
  $('lt').textContent=SEL.rap?`Lignes de la liste « ${SEL.rapNom} » (${L.length})`:(SEL.sc==='0'?HC[SEL.q]:SEL.sc?'Sous-champ '+SEL.sc+(SEL.q?' '+SEL.q:''):'Derniers scans')+' ('+L.length+(L.length===500?'+':'')+')';
  $('tbl').innerHTML='<tr><th>N° de série</th><th>Zone</th><th>Scanné le</th><th>Reçu le</th><th>Ingénieur</th>'+(ADMIN?'<th></th>':'')+'</tr>'+L.map((r,i)=>`<tr class="${r.supprime?'sup':''}" title="${r.supprime?'Supprimé le '+fd(r.supprime_le)+(r.modif?' · '+esc(r.modif):''):''}"><td class="mono">${esc(r.serie)}</td><td>${esc(zl(r.sc,r.quart))}${r.supprime?' · <b>SUPPRIMÉ</b>':''}${r.modifie_le?` <span style="color:#b25b00;font-size:12px" title="${esc(r.modif||'')}">✏ modifié</span>`:''}</td><td>${fd(r.scanne_le)}</td><td>${fd(r.recu)}${r.supprime?' · suppr. '+fd(r.supprime_le):''}</td><td>${esc(r.auteur_nom)}</td>${ADMIN?`<td style="white-space:nowrap;text-align:right">${r.supprime?`<button class="ab" onclick="sAct(${i},'restaurer')">↩ Restaurer</button>`:`<button class="ab" onclick="sEdit(${i})" title="Modifier">✏️</button> <button class="ab rm" onclick="sAct(${i},'supprimer')" title="Supprimer">🗑</button>`}</td>`:''}</tr>`).join('');
  $('more').textContent=L.length===500?'Seuls les 500 plus récents sont affichés : utilisez l\'export Excel pour la liste complète.':''}
let RAPS=[],RAP_ALL=false,RAPS_SUP=[],RAP_ING=[],RAP_SUPV=false;
async function raps(){const j=await api('/api/panneaux/rapports');RAPS=j.rapports;RAPS_SUP=j.supprimes||[];RAP_ING=j.ingenieurs||[];
  $('rapN').innerHTML=j.nouveaux?`<span class="badge">${j.nouveaux} nouveau(x)</span>`:'';
  const L=RAP_ALL?RAPS:RAPS.slice(0,8);
  $('raps').innerHTML=RAPS.length?'<tr><th>Reçu le</th><th>Liste</th><th>Ingénieur</th><th>Panneaux</th><th>Zones</th><th></th></tr>'+L.map(r=>`<tr class="${r.telecharge_le?'':'nv'}">
    <td style="white-space:nowrap">${fd(r.recu)}</td><td>${r.nom?'<b>'+esc(r.nom)+'</b>':'<span class="small">sans nom</span>'}</td><td>${esc(r.auteur_nom)}</td><td><b>${r.n.toLocaleString('fr-FR')}</b>${r.n_supp?` <span class="rs" title="${r.supp_apres?r.supp_apres+' supprimé(s) après le téléchargement : retéléchargez l\'Excel':''}">− ${r.n_supp} supprimé(s)${r.supp_apres?' ⚠':''}</span>`:''}</td>
    <td class="small">${esc(r.zones.join(' · '))}</td>
    <td style="text-align:right;white-space:nowrap">${r.telecharge_le?`<span class="seen" title="par ${esc(r.telecharge_par||'')}">✔ téléchargé le ${fd(r.telecharge_le)}</span> `:'<span class="new">nouveau</span> '}
     <button class="btn${r.telecharge_le?' sec':''}" style="padding:5px 10px" onclick='xlRap(${JSON.stringify(r.id)})'>⬇ Excel</button>${ADMIN&&r.n?` <button class="ab" onclick="rLignes(${RAPS.indexOf(r)})" title="Voir et corriger les lignes de l'Excel (n° de série, zone…)">📋 Lignes</button>`:''}${ADMIN&&r.n?` <button class="ab" onclick="rEdit(${RAPS.indexOf(r)})" title="Modifier la liste">✏</button> <button class="ab rm" onclick="rSuppr(${RAPS.indexOf(r)})" title="Supprimer toute la liste">🗑</button>`:''}</td></tr>`).join('')
    :'<tr><td class="small">Aucun rapport reçu pour l\'instant.</td></tr>';
  $('rapMore').innerHTML=(RAPS.length>8?`<a href="#" onclick="RAP_ALL=!RAP_ALL;raps();return false">${RAP_ALL?'Afficher moins':'Afficher les '+RAPS.length+' rapports'}</a>`:'')
    +(ADMIN&&RAPS_SUP.length?` ${RAPS.length>8?' · ':''}<a href="#" onclick="RAP_SUPV=!RAP_SUPV;raps();return false">${RAP_SUPV?'Masquer':'Rapports supprimés ('+RAPS_SUP.length+')'}</a>`
    +(RAP_SUPV?'<table style="margin-top:6px"><tr><th>Reçu le</th><th>Liste</th><th>Ingénieur</th><th>Panneaux</th><th>Supprimée le</th><th></th></tr>'+RAPS_SUP.map((r,i)=>`<tr class="sup"><td>${fd(r.recu)}</td><td>${esc(r.nom||'sans nom')}</td><td>${esc(r.auteur_nom)}</td><td>${r.n_supp}</td><td>${fd(r.supprime_le)} ${r.supprime_par?'par '+esc(r.supprime_par):''}</td><td><button class="ab" onclick="rRest(${i})" title="Restaurer la liste">↩</button></td></tr>`).join('')+'</table>':''):'')}
async function cts(){const j=await api('/api/panneaux/cartons');const L=j.cartons;LC=L;$('ctCard').hidden=!L.length;if(!L.length)return;
  $('ctN').innerHTML=`<span class="badge" style="background:#b25b00">${L.length} carton(s) · ≈ ${j.total} panneau(x)</span>`;
  $('cts').innerHTML='<tr><th>Date</th><th>Zone</th><th>Packing list</th><th>Panneaux abîmés (estim.)</th><th>Dégâts</th><th>Remarque</th><th>Photos des dommages</th><th>Ingénieur</th>'+(ADMIN?'<th></th>':'')+'</tr>'+L.map((r,i)=>`<tr>
   <td style="white-space:nowrap">${fd(r.fait_le)}${r.modifie_le?'<br><span class="small" style="color:#b25b00" title="Modifié">✏ modifié '+fd(r.modifie_le)+'</span>':''}</td><td>${esc(zl(r.sc,r.quart))}</td><td class="mono">${esc(r.carton||'—')}${r.packing.length?'<br>'+r.packing.map(p=>`<a target="_blank" href="/api/panneaux/carton/${encodeURIComponent(r.id)}/${p}"><img src="/api/panneaux/carton/${encodeURIComponent(r.id)}/${p}" style="width:46px;height:46px;object-fit:cover;border-radius:5px;border:2px solid #1f5fbf;margin:3px 3px 0 0" alt="packing list" title="Photo de la packing list"></a>`).join(''):''}</td>
   <td><b>${r.estimation}</b>${r.par_carton?' / '+r.par_carton:''}${r.part?` <span class="small">(${esc(r.part)})</span>`:''}</td><td>${esc(r.degats)}</td><td class="small">${esc(r.remarque)}</td>
   <td>${r.photos.map(p=>`<a target="_blank" href="/api/panneaux/carton/${encodeURIComponent(r.id)}/${p}"><img src="/api/panneaux/carton/${encodeURIComponent(r.id)}/${p}" style="width:46px;height:46px;object-fit:cover;border-radius:5px;margin-right:3px" alt="photo"></a>`).join('')}</td>
   <td>${esc(r.auteur_nom)}</td>${ADMIN?`<td style="white-space:nowrap"><button class="ab" onclick="cEdit(${i})" title="Modifier">✏️</button> <button class="ab rm" onclick="cSuppr(${i})" title="Supprimer">🗑</button></td>`:''}</tr>`).join('')}
function rLignes(i){const r=RAPS[i];SEL={sc:'',q:'',rap:r.id,rapNom:(r.nom||'sans nom')+' de '+r.auteur_nom};$('fq').value='';$('fs').value='';list();paint();$('tbl').scrollIntoView({behavior:'smooth',block:'start'})}
function xlRap(id){location.href='/api/panneaux/excel?rapport='+encodeURIComponent(id);setTimeout(raps,1500)}
function xl(sel){location.href='/api/panneaux/excel'+(sel&&SEL.sc!==''?'?'+new URLSearchParams({sc:SEL.sc,quart:SEL.q}):'')}
api('/api/me').then(me=>{if(me.admin&&!ADMIN){ADMIN=true;if(R){list();raps();cts()}}document.querySelectorAll('.gen').forEach(b=>b.style.display=me.droits.includes('generateur')?'':'none');
  document.querySelectorAll('.dec').forEach(b=>b.style.display=me.droits.includes('traiter_declarations')?'':'none')});
load();setInterval(load,60000);
</script></body></html>"""
