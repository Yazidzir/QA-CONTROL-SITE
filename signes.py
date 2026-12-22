"""Versions signées des RFI (scans visés par le client) : index et accès depuis le script.

Les scans sont copiés et renommés dans signes/<ouvrage>/ :
    RFI-xxx-<DISC>-<code>-<num>_<objet>_SIGNE.pdf
signes/index.json décrit chaque fichier (source, vérification faite, date du scan).
"""
import collections
import json
import os

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DIR = os.path.join(APP_DIR, "signes")
INDEX = os.path.join(DIR, "index.json")

_cache = {"mtime": None, "map": ({}, {})}


def load_index():
    try:
        with open(INDEX, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {"items": []}


def _maps():
    try:
        mt = os.path.getmtime(INDEX)
    except OSError:
        return {}, {}
    if _cache["mtime"] != mt:
        rows, cn = {}, collections.defaultdict(list)
        for it in load_index().get("items", []):
            p = os.path.join(DIR, it["file"])
            if os.path.exists(p):
                it = {**it, "path": p}
                rows[it["row"]] = it
                cn[(str(it["code"]), it["num"])].append(it)
        _cache.update(mtime=mt, map=(rows, cn))
    return _cache["map"]


def lookup(e):
    """Version signée d'une ligne du registre : même ligne et même nom, sinon même ouvrage + n° (si unique)."""
    rows, cn = _maps()
    it = rows.get(e["row"])
    if it and it.get("reg_name") == e["name"]:
        return it
    lst = cn.get((e["code"], e["num"]), [])
    return lst[0] if len(lst) == 1 and lst[0].get("reg_name", "").strip() == e["name"].strip() else None


def follow_row(row, old_name, new_name, code, num):
    """La ligne du registre a été modifiée : la version signée reste attachée à cette ligne."""
    idx = load_index()
    hit = False
    for it in idx.get("items", []):
        if it.get("row") == row and it.get("reg_name") == old_name:
            it.update(reg_name=new_name, code=str(code), num=num)
            hit = True
    if hit:
        tmp = INDEX + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(idx, f, ensure_ascii=False, indent=1)
        os.replace(tmp, INDEX)
    return hit


def row_deleted(row, old_name):
    """Une ligne du registre a été supprimée : la version signée de cette ligne n'y est plus attachée
    (elle reste dans le dossier signes) et les lignes suivantes remontent d'un cran."""
    idx = load_index()
    changed = False
    for it in idx.get("items", []):
        r = it.get("row")
        if not isinstance(r, int) or r <= 0:
            continue
        if r == row and it.get("reg_name") == old_name:
            it["row"] = None
            it["ligne_supprimee"] = row
            changed = True
        elif r > row:
            it["row"] = r - 1
            changed = True
    if changed:
        tmp = INDEX + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(idx, f, ensure_ascii=False, indent=1)
        os.replace(tmp, INDEX)
    return changed


def _in_dir(path):
    """PDF visualisables : versions signées et plans du dossier modeles/plans."""
    p = os.path.normcase(os.path.abspath(path))
    roots = [os.path.normcase(DIR), os.path.normcase(os.path.join(APP_DIR, "modeles", "plans")),
             os.path.normcase(os.path.join(APP_DIR, "essais_beton", "pdf")),
             os.path.normcase(os.path.join(APP_DIR, "essais_compactage", "pdf"))]
    return any(p.startswith(r + os.sep) for r in roots) and p.lower().endswith(".pdf") and os.path.isfile(p)


def view_url(path):
    """Page de visualisation (images rendues par le serveur) : marche même si le navigateur télécharge les PDF."""
    import urllib.parse
    return "/signe?path=" + urllib.parse.quote(path)


def register(app):
    import html
    import io
    import threading
    import urllib.parse
    from flask import Response, jsonify, request, send_file
    import reseau

    lock = threading.Lock()  # pdfium n'est pas sûr en multi-thread

    @app.route("/api/signes")
    def api_signes():
        return jsonify(load_index())

    @app.route("/signe")
    def signe_page():
        path = request.args.get("path", "")
        if not _in_dir(path):
            return "Fichier introuvable", 404
        import pypdfium2 as pdfium
        with lock:
            pdf = pdfium.PdfDocument(path)
            n = len(pdf)
            pdf.close()
        q = urllib.parse.quote(path)
        imgs = "".join(f'<img src="/api/signe_page?path={q}&p={i}&c=1" loading="lazy" alt="page {i + 1}">'
                       for i in range(n))
        name = html.escape(os.path.basename(path))
        return Response(f"""<!doctype html><html lang="fr"><head><meta charset="utf-8"><title>{name}</title>
<style>body{{margin:0;background:#525659;font-family:Segoe UI,Arial,sans-serif}}
.bar{{position:sticky;top:0;background:#323639;color:#fff;padding:8px 12px;font-size:13px;display:flex;gap:10px;align-items:center}}
.bar span{{flex:1}} .bar a{{color:#fff;background:#1a73e8;padding:5px 10px;border-radius:5px;text-decoration:none}}
img{{display:block;margin:12px auto;max-width:min(100%,1000px);background:#fff;box-shadow:0 2px 8px #0006}}</style></head>
<body><div class="bar"><span>{name} — {n} page(s)</span><a href="{html.escape(reseau.file_url(path))}" download>Télécharger le PDF</a></div>
{imgs}</body></html>""", mimetype="text/html")

    @app.route("/api/signe_page")
    def signe_page_img():
        path = request.args.get("path", "")
        if not _in_dir(path):
            return jsonify({"error": "Fichier introuvable"}), 404
        import pypdfium2 as pdfium
        try:
            p = int(request.args.get("p", 0))
        except ValueError:
            p = 0
        with lock:
            pdf = pdfium.PdfDocument(path)
            try:
                if not 0 <= p < len(pdf):
                    return jsonify({"error": "Page inexistante"}), 404
                page = pdf[p]
                w, h = page.get_size()  # en points ; les plans A0/A1 sont limités à ~3000 px de large
                img = page.render(scale=min(150 / 72, 3000 / max(w, h))).to_pil().convert("RGB")
            finally:
                pdf.close()
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=88)  # en couleur (cachets, signatures)
        buf.seek(0)
        resp = send_file(buf, mimetype="image/jpeg")
        resp.headers["Cache-Control"] = "private, max-age=86400"
        return resp
