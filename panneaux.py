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
    return c


RAPPORT_FENETRE = dt.timedelta(minutes=10)


def _rapport(c, u, now):
    """Rapport en cours de l'ingénieur (dernier reçu il y a moins de 10 min et pas encore téléchargé), sinon un nouveau."""
    r = c.execute("SELECT * FROM rapports WHERE auteur=? ORDER BY recu DESC, rowid DESC LIMIT 1", (u["user"],)).fetchone()
    if r and not r["telecharge_le"] and dt.datetime.fromisoformat(r["recu"]) >= dt.datetime.fromisoformat(now) - RAPPORT_FENETRE:
        return r["id"]
    rid = dt.datetime.fromisoformat(now).strftime("%Y%m%d-%H%M%S-") + os.urandom(3).hex()
    c.execute("INSERT INTO rapports(id,auteur,auteur_nom,debut,recu) VALUES(?,?,?,?,?)", (rid, u["user"], u["nom"], now, now))
    return rid


def rapport_info(c, rid):
    r = c.execute("SELECT * FROM rapports WHERE id=?", (rid,)).fetchone()
    if not r:
        return None
    zones = [f"{z[0]} {z[1]} ({z[2]})" for z in c.execute(
        "SELECT sc, quart, COUNT(*) FROM scans WHERE rapport=? AND supprime=0 GROUP BY sc, quart ORDER BY sc, quart", (rid,))]
    n = c.execute("SELECT COUNT(*) FROM scans WHERE rapport=? AND supprime=0", (rid,)).fetchone()[0]
    return {**dict(r), "n": n, "zones": zones}


def champ():
    c = champ_pv.load_cfg()
    return int(c.get("sous_champs", 36)), list(c.get("quarts", list("ABCD")))


def _who(row):
    return f"{row['auteur_nom']} en {row['sc']} {row['quart']} le " + \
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
    if sc:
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
    portee = "Toute la centrale" if not sc else f"Sous-champ {sc}" + (f" – quart {quart}" if quart else "")
    if rap:
        portee = f"Rapport de {rap['auteur_nom']} reçu le {dt.datetime.fromisoformat(rap['recu']):%d/%m/%Y à %H:%M}"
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
    scs = [int(sc)] if sc else list(range(1, nsc + 1))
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
        vals = [i - 1, r["sc"], r["quart"], f"{r['sc']} {r['quart']}", r["serie"], _dt(r["scanne_le"]), r["auteur_nom"],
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
            for j, v in enumerate([r["serie"], f"{r['sc']} {r['quart']}", _dt(r["scanne_le"]), r["auteur_nom"]], start=1):
                c = wx.cell(i, j, v); c.border = box
            wx.cell(i, 1).number_format = "@"
            wx.cell(i, 3).number_format = "dd/mm/yyyy hh:mm:ss"
        wx.freeze_panes = "A4"
        _print(wx, portee, landscape=False, titles="3:3")

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    if rap:
        qui = re.sub(r"[^A-Za-z0-9]+", "_", __import__("unicodedata").normalize("NFKD", rap["auteur_nom"]).encode("ascii", "ignore").decode()).strip("_")
        nom = f"Rapport_panneaux_{qui}_{dt.datetime.fromisoformat(rap['recu']):%Y%m%d_%H%M}.xlsx"
    else:
        nom = "Controle_panneaux_" + ("centrale" if not sc else f"SC{int(sc):02d}" + (quart or "")) + f"_{now:%Y%m%d_%H%M}.xlsx"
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
    mob = {"m_zxing", "api_m_panneaux", "api_m_panneaux_zone"}
    declarations.MOBILE_ENDPOINTS.update(mob)
    auth.OPEN_ENDPOINTS.update(mob)
    office = {"suivi_panneaux"}
    auth.ENDPOINT_DROITS.update({"panneaux_page": office, "api_panneaux_resume": office,
                                 "api_panneaux_liste": office, "api_panneaux_excel": office,
                                 "api_panneaux_rapports": office})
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
        ok, refus, doublons = [], {}, {}
        nouveaux, rid, info = 0, None, None
        with _lock, db() as c:
            for s in (b.get("ajouts") or [])[:500]:
                sid, serie = str(s.get("id") or ""), str(s.get("serie") or "").strip()
                try:
                    sc = int(s.get("sc"))
                except (TypeError, ValueError):
                    sc = 0
                q = str(s.get("quart") or "")
                if not ID_RE.match(sid) or not SERIE_RE.match(serie) or not 1 <= sc <= nsc or q not in quarts:
                    refus[sid] = "Scan invalide"
                    continue
                g = s.get("gps") if isinstance(s.get("gps"), dict) else {}
                if rid is None:
                    rid = _rapport(c, u, now)
                cur = c.execute("INSERT OR IGNORE INTO scans(id,serie,sc,quart,scanne_le,recu,auteur,auteur_nom,lat,lon,rapport) "
                                "VALUES(?,?,?,?,?,?,?,?,?,?,?)",
                                (sid, serie, sc, q, str(s.get("scanne_le") or now)[:30], now, u["user"], u["nom"],
                                 g.get("lat"), g.get("lon"), rid))
                nouveaux += cur.rowcount  # 0 si le téléphone renvoie un scan déjà reçu
                ok.append(sid)
                other = c.execute("SELECT * FROM scans WHERE serie=? AND id<>? AND supprime=0 ORDER BY recu LIMIT 1",
                                  (serie, sid)).fetchone()
                if other:
                    doublons[sid] = "Déjà scanné par " + _who(other)
            supp = []
            for sid in (b.get("suppressions") or [])[:500]:
                sid = str(sid)
                if ID_RE.match(sid):
                    # seul l'auteur supprime ses scans ; un scan jamais arrivé est simplement confirmé
                    c.execute("UPDATE scans SET supprime=1, supprime_le=? WHERE id=? AND auteur=? AND supprime=0",
                              (now, sid, u["user"]))
                    supp.append(sid)
            if rid and not nouveaux and not c.execute("SELECT 1 FROM scans WHERE rapport=? LIMIT 1", (rid,)).fetchone():
                c.execute("DELETE FROM rapports WHERE id=?", (rid,))  # que des renvois : pas de rapport vide
                rid = None
            if rid:
                if nouveaux:
                    c.execute("UPDATE rapports SET recu=? WHERE id=?", (now, rid))
                info = rapport_info(c, rid)
                c.execute("UPDATE rapports SET n=? WHERE id=?", (info["n"], rid))
        if ok or supp:
            auth.log_action("panneaux scannés", f"{len(ok)} ajout(s), {len(supp)} suppression(s)", user=u["nom"])
        rap = {"id": info["id"], "recu": info["recu"], "n": info["n"]} if info else None
        return jsonify({"ok": ok, "refus": refus, "doublons": doublons, "suppressions": supp, "recu": now, "rapport": rap})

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
        return jsonify({"total": tot, "miens": mine, "moi": {"total": moi[0] or 0, "aujourdhui": moi[1] or 0},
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
        return jsonify({"sous_champs": nsc, "quarts": quarts, "grille": grid, "ingenieurs": per,
                        "doublons": dups, "total": total, "aujourdhui": today})

    @app.route("/api/panneaux/liste")
    def api_panneaux_liste():
        where, args = ["supprime=0"], []
        if request.args.get("sc"):
            where.append("sc=?"); args.append(int(request.args["sc"]))
        if request.args.get("quart"):
            where.append("quart=?"); args.append(request.args["quart"])
        if request.args.get("q"):
            where.append("serie LIKE ?"); args.append("%" + request.args["q"].strip() + "%")
        if request.args.get("doublons") == "1":
            where.append("serie IN (SELECT serie FROM scans WHERE supprime=0 GROUP BY serie HAVING COUNT(*)>1)")
        with db() as c:
            rows = c.execute(f"SELECT serie, sc, quart, scanne_le, recu, auteur_nom FROM scans WHERE {' AND '.join(where)} "
                             "ORDER BY recu DESC, scanne_le DESC LIMIT 500", args).fetchall()
        return jsonify([dict(r) for r in rows])

    @app.route("/api/panneaux/rapports")
    def api_panneaux_rapports():
        """Rapports reçus des ingénieurs (le plus récent d'abord) ; « nouveau » = Excel pas encore téléchargé."""
        with db() as c:
            ids = [r[0] for r in c.execute("SELECT id FROM rapports ORDER BY recu DESC, rowid DESC LIMIT 100")]
            out = [rapport_info(c, i) for i in ids]
        out = [r for r in out if r and r["n"]]
        return jsonify({"rapports": out, "nouveaux": sum(1 for r in out if not r["telecharge_le"])})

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
</style></head><body>
<header><h1>Contrôle des panneaux installés</h1><span class="small" style="color:#aab3c5">numéros de série scannés sur site (app RFI Terrain)</span><span class="sp"></span>
<button class="gen" onclick="location.href='/'">Générateur RFI</button><button class="dec" onclick="location.href='/declarations'">Déclarations</button><button onclick="location.href='/logout'">Déconnexion</button></header>
<main>
 <div class="kpis" id="kpis"></div>
 <div class="card"><div style="display:flex;gap:10px;align-items:baseline;flex-wrap:wrap;margin-bottom:6px">
   <b style="flex:1">Rapports reçus des ingénieurs <span id="rapN"></span></b><span class="small">un rapport = ce qu'un ingénieur a envoyé en une synchronisation</span></div>
  <table id="raps"></table><div class="small" id="rapMore"></div></div>
 <div class="card"><div style="display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:10px">
   <b style="flex:1">Avancement par sous-champ (cliquez pour filtrer)</b>
   <button class="btn" onclick="xl(false)">Excel – toute la centrale</button><button class="btn sec" id="xlSel" onclick="xl(true)" disabled>Excel – sélection</button></div>
  <div class="grid" id="grid"></div></div>
 <div class="card"><div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:8px">
   <b style="flex:1" id="lt">Derniers scans</b>
   <select id="fq" onchange="SEL.q=this.value;list();paint()"><option value="">Tous les quarts</option></select>
   <input id="fs" placeholder="Rechercher un n° de série" oninput="clearTimeout(window._t);window._t=setTimeout(list,300)">
   <label class="small"><input type="checkbox" id="fd" onchange="list()"> doublons seulement</label>
   <button class="btn sec" onclick="SEL={sc:'',q:''};$('fq').value='';list();paint()">Tout afficher</button></div>
  <table id="tbl"></table><div class="small" id="more"></div></div>
 <div class="card"><b>Par ingénieur</b><table id="per" style="margin-top:6px"></table></div>
</main>
<script>
const $=id=>document.getElementById(id);
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const api=async u=>{const r=await fetch(u);if(r.status===401){location.href='/login';throw 0}const j=await r.json();if(!r.ok)throw new Error(j.error||r.status);return j};
const fd=s=>s?new Date(s).toLocaleString('fr-FR',{dateStyle:'short',timeStyle:'short'}):'';
let R=null,SEL={sc:'',q:''};
async function load(){R=await api('/api/panneaux/resume');
  if($('fq').options.length===1)R.quarts.forEach(q=>$('fq').insertAdjacentHTML('beforeend',`<option value="${q}">Quart ${q}</option>`));
  $('kpis').innerHTML=[[R.total.toLocaleString('fr-FR'),'panneaux scannés'],[R.aujourdhui.toLocaleString('fr-FR'),"reçus aujourd'hui"],
    [Object.keys(R.grille).length+' / '+R.sous_champs*R.quarts.length,'zones commencées (sous-champ × quart)'],
    [R.ingenieurs.length,'ingénieurs'],[`<span class="${R.doublons?'dup':''}">${R.doublons}</span>`,'n° de série en double']]
    .map(([v,l])=>`<div class="card kpi"><b>${v}</b><span>${l}</span></div>`).join('');
  $('per').innerHTML='<tr><th>Ingénieur</th><th>Panneaux</th><th>Dernier envoi</th></tr>'+R.ingenieurs.map(p=>`<tr><td>${esc(p.nom)}</td><td>${p.n.toLocaleString('fr-FR')}</td><td>${fd(p.dernier)}</td></tr>`).join('');
  paint();list();raps()}
function paint(){const mx=Math.max(1,...Object.values(R.grille));
  $('grid').innerHTML=Array.from({length:R.sous_champs},(_,i)=>i+1).map(s=>{const tot=R.quarts.reduce((a,q)=>a+(R.grille[s+q]||0),0);
   return `<div class="sc ${String(SEL.sc)===String(s)?'on':''}" onclick="SEL.sc=SEL.sc==${s}?'':${s};list();paint()"><div class="t"><b style="color:var(--ink)">SC ${s}</b><span>${tot||''}</span></div>
    <div class="qs">${R.quarts.map(q=>{const n=R.grille[s+q]||0,a=n?0.15+0.85*n/mx:0;return `<div class="q" title="${s} ${q} : ${n} panneau(x)" style="background:rgba(31,95,191,${a});color:${a>.55?'#fff':'#374151'}">${q} ${n||'·'}</div>`}).join('')}</div></div>`}).join('');
  $('xlSel').disabled=!SEL.sc;$('xlSel').textContent='Excel – '+(SEL.sc?'sous-champ '+SEL.sc+(SEL.q?' '+SEL.q:''):'sélection')}
async function list(){const p=new URLSearchParams({sc:SEL.sc,quart:SEL.q,q:$('fs').value,doublons:$('fd').checked?'1':''});
  const L=await api('/api/panneaux/liste?'+p);
  $('lt').textContent=(SEL.sc?'Sous-champ '+SEL.sc+(SEL.q?' '+SEL.q:''):'Derniers scans')+' ('+L.length+(L.length===500?'+':'')+')';
  $('tbl').innerHTML='<tr><th>N° de série</th><th>Zone</th><th>Scanné le</th><th>Reçu le</th><th>Ingénieur</th></tr>'+L.map(r=>`<tr><td class="mono">${esc(r.serie)}</td><td>${r.sc} ${esc(r.quart)}</td><td>${fd(r.scanne_le)}</td><td>${fd(r.recu)}</td><td>${esc(r.auteur_nom)}</td></tr>`).join('');
  $('more').textContent=L.length===500?'Seuls les 500 plus récents sont affichés : utilisez l\'export Excel pour la liste complète.':''}
let RAPS=[],RAP_ALL=false;
async function raps(){const j=await api('/api/panneaux/rapports');RAPS=j.rapports;
  $('rapN').innerHTML=j.nouveaux?`<span class="badge">${j.nouveaux} nouveau(x)</span>`:'';
  const L=RAP_ALL?RAPS:RAPS.slice(0,8);
  $('raps').innerHTML=RAPS.length?'<tr><th>Reçu le</th><th>Ingénieur</th><th>Panneaux</th><th>Zones</th><th></th></tr>'+L.map(r=>`<tr class="${r.telecharge_le?'':'nv'}">
    <td style="white-space:nowrap">${fd(r.recu)}</td><td>${esc(r.auteur_nom)}</td><td><b>${r.n.toLocaleString('fr-FR')}</b></td>
    <td class="small">${esc(r.zones.join(' · '))}</td>
    <td style="text-align:right;white-space:nowrap">${r.telecharge_le?`<span class="seen" title="par ${esc(r.telecharge_par||'')}">✔ téléchargé le ${fd(r.telecharge_le)}</span> `:'<span class="new">nouveau</span> '}
     <button class="btn${r.telecharge_le?' sec':''}" style="padding:5px 10px" onclick='xlRap(${JSON.stringify(r.id)})'>⬇ Excel</button></td></tr>`).join('')
    :'<tr><td class="small">Aucun rapport reçu pour l\'instant.</td></tr>';
  $('rapMore').innerHTML=RAPS.length>8?`<a href="#" onclick="RAP_ALL=!RAP_ALL;raps();return false">${RAP_ALL?'Afficher moins':'Afficher les '+RAPS.length+' rapports'}</a>`:''}
function xlRap(id){location.href='/api/panneaux/excel?rapport='+encodeURIComponent(id);setTimeout(raps,1500)}
function xl(sel){location.href='/api/panneaux/excel'+(sel&&SEL.sc?'?'+new URLSearchParams({sc:SEL.sc,quart:SEL.q}):'')}
api('/api/me').then(me=>{document.querySelectorAll('.gen').forEach(b=>b.style.display=me.droits.includes('generateur')?'':'none');
  document.querySelectorAll('.dec').forEach(b=>b.style.display=me.droits.includes('traiter_declarations')?'':'none')});
load();setInterval(load,60000);
</script></body></html>"""
