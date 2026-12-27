"""Réception matériel des structures porteuses : les 16 profils du chantier (P1-01 … P9-01), le calcul des poids,
le texte du RFI, les lignes du bon de réception et la mise à jour du fichier de suivi Celik_Takip_PV….xlsx.

Les profils (longueur, poids unitaire, quantité projet, quantité reçue) sont lus dans le tableau
« RÉCAPITULATIF DES PROFILS » du fichier de suivi ; sans fichier, la liste ci-dessous sert de secours.
Le fichier de suivi est modifié par Excel lui-même (il contient un tableau croisé dynamique et une image),
après une sauvegarde dans RFI_Generateur/sauvegardes_suivi. Chaque ligne ajoutée porte « RFI 212-xxx » dans la
colonne Remarques : si le RFI est refait, ses anciennes lignes sont remplacées (pas de doublon).
"""
import datetime as dt
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading

import suivi

APP_DIR = os.path.dirname(os.path.abspath(__file__))
BACKUP_DIR = os.path.join(APP_DIR, "sauvegardes_suivi")
# réceptions pas encore écrites dans le suivi (fichier ouvert dans Excel…) : refaites automatiquement
ATTENTE = os.path.join(APP_DIR, "suivi_structures_en_attente.json")
INTERVALLE = 120  # secondes entre deux essais automatiques
_verrou = threading.RLock()
REF_BON = "VP-25-030-{}-R20"            # référence sur le bon de réception
REF_AMBAR = "GALVANİZ ÇELİK VP-25-030-{}-R20"  # colonne « Désignation Ambar » du suivi
REF_TYPE = "VP 25 030 {} B RO "          # colonne « Type / Bon de livraison » du suivi

# code, nom, longueur (mm), poids unitaire (kg), quantité projet — repris du récapitulatif du 01/12/2026
DEFAUT = [
    ("P1-01", "Rear Pile", 2363, 12.47, 123612), ("P2-01", "Front Pile", 1667, 8.79, 123612),
    ("P3-01", "Girder", 3804, 21.2, 123612), ("P4-01", "Left Purlin", 3750, 12.45, 38300),
    ("P4-02", "Middle Purlin", 2700, 8.97, 153200), ("P4-03", "Middle Purlin", 3050, 10.13, 114900),
    ("P4-04", "Middle Purlin", 4752, 15.78, 38300), ("P4-05", "Right Purlin", 3850, 12.78, 38300),
    ("P4-06", "Left Purlin", 4950, 16.44, 3168), ("P4-07", "Middle Purlin", 2950, 9.8, 9504),
    ("P4-08", "Middle Purlin", 2800, 9.3, 9504), ("P4-09", "Middle Purlin", 4108, 13.64, 3168),
    ("P4-10", "Right Purlin", 4850, 16.1, 3168), ("P6-01", "Purlin Connector", 280, 0.98, 370044),
    ("P8-01", "Strut", 1190, 2.99, 123612), ("P9-01", "Strut Connector", 130, 0.94, 123612),
]
NOMS_FR = {"Rear Pile": "Pieu arrière", "Front Pile": "Pieu avant", "Girder": "Poutre",
           "Left Purlin": "Panne gauche", "Middle Purlin": "Panne milieu", "Right Purlin": "Panne droite",
           "Purlin Connector": "Connecteur de panne", "Strut": "Jambe de force",
           "Strut Connector": "Connecteur de jambe de force"}


def _key(code):
    return [int(x) for x in re.findall(r"\d+", code)]


def _poids_calc(h, w, w2, t, l, code):
    """Même formule que le fichier de suivi (acier 7,85)."""
    dev = h + 2 * w + 2 * w2 if w2 else (4 * h if code == "P8-01" else h + 2 * w)
    return round(dev * t * l * 7.85 / 1e6, 2)


def _read_recap(wb):
    ws = wb.worksheets[0]
    head, out = None, []
    for r in ws.iter_rows(values_only=True):
        cells = [suivi._n(v) for v in r]
        if head is None:
            j = next((i for i, v in enumerate(cells) if v == "code profil"), None)
            if j is not None and any("poids unitaire" in v for v in cells):
                head = (j, cells)
            continue
        j, h = head
        code = str(r[j] or "").strip().upper()
        if not re.fullmatch(r"P\d{1,2}-\d{2}", code):
            if out:
                break
            continue
        col = lambda key: next((i for i, v in enumerate(h) if key in v), None)
        num = lambda key: suivi._num(r[col(key)]) if col(key) is not None else None
        nom = re.sub(r"^.*?R0[_-]", "", str(r[col("designation")] or "")).strip()
        poids = num("poids unitaire")
        if not isinstance(poids, (int, float)):
            try:
                poids = _poids_calc(num("hauteur"), num("largeur"), num("retour") or 0, num("epaisseur"),
                                    num("longueur"), code)
            except TypeError:
                poids = None
        out.append({"code": code, "nom": nom, "longueur": num("longueur"), "poids": poids,
                    "projet": num("quantite projet"), "recu": num("quantite recue")})
    return out


def profils(cfg):
    path = suivi.find_file(cfg, "structure")
    lst = []
    if path:
        try:
            lst = suivi._load(path, _read_recap)
        except Exception:
            lst = []
    if not lst:
        lst = [{"code": c, "nom": n, "longueur": l, "poids": p, "projet": q, "recu": None} for c, n, l, p, q in DEFAUT]
    out = []
    for p in lst:
        p = dict(p)
        p["nom_fr"] = NOMS_FR.get(p["nom"], p["nom"])
        out.append(p)
    out.sort(key=lambda p: _key(p["code"]))
    return path, out


def _fmt(x, dec=0):
    s = f"{x:,.{dec}f}".replace(",", " ")
    return s.replace(".", ",") if dec else s


def liste_pieces(items):
    """Lignes « -  P4-02 : 560 pièces ». La case Description du RFI n'a de place que pour ~5 lignes sous le titre :
    au-delà de 4 profils, ils sont mis 3 par ligne pour que la ligne « Total … poids total » reste visible."""
    el = [f"-  {c} : {q} pièces" for c, q in items]
    if len(el) <= 4:
        return "\n".join(el)
    return "\n".join("     ".join(el[i:i + 3]) for i in range(0, len(el), 3))


def remplir(cfg, lignes, fournisseur="", poids_total=None):
    """lignes : [[code, quantité]] → objet, description, bon de réception (avec poids).
    poids_total (kg) : saisi à la main, il remplace le total calculé."""
    _, pro = profils(cfg)
    poids = {p["code"]: p["poids"] or 0 for p in pro}
    tot = {}
    for code, q in lignes:
        code = str(code).strip().upper()
        q = int(q or 0)
        if code in poids and q > 0:
            tot[code] = tot.get(code, 0) + q
    if not tot:
        raise ValueError("Aucune quantité saisie")
    codes = sorted(tot, key=_key)
    groups = "-".join(dict.fromkeys(c.split("-")[0] for c in codes))
    fournisseur = (fournisseur or "").strip()
    short = f"Réception Materiel Structure Porteuse ({groups})" + (f" {fournisseur}" if fournisseur else "")
    pt = {c: round(tot[c] * poids[c], 1) for c in codes}
    total_kg = round(sum(pt.values()), 1)
    try:
        manuel = float(str(poids_total).replace(" ", "").replace(",", ".")) if poids_total not in (None, "") else 0
    except ValueError:
        raise ValueError("Poids total invalide")
    if manuel > 0:
        total_kg = round(manuel, 1)
    desc = short + "\n" + liste_pieces([(c, tot[c]) for c in codes])  # poids : total seulement
    desc += f"\nTotal : {sum(tot.values())} pièces, poids total {_fmt(total_kg, 0 if float(total_kg).is_integer() else 1)} kg ({_fmt(total_kg / 1000, 3)} t)"
    rows = [[REF_BON.format(c), tot[c]] for c in codes]  # bon de réception : quantités seulement, pas de poids
    bon = {"fourniture": "Support de montage pour paneaux solaire photovoltaique", "unite": "U", "rows": rows}
    return {"short": short, "desc_long": desc, "bon": bon, "total_kg": total_kg, "manuel": manuel > 0,
            "lignes": [[c, tot[c]] for c in codes]}


# ------------------------------------------------------------------ mise à jour du fichier de suivi (par Excel)
PS_ECRIRE = r"""
$ErrorActionPreference='Stop'
$d = Get-Content -Raw -Encoding UTF8 $env:SUIVI_JSON | ConvertFrom-Json
$x = New-Object -ComObject Excel.Application; $x.Visible=$false; $x.DisplayAlerts=$false
try {
  $wb = $x.Workbooks.Open([string]$d.path)
  $ws = $wb.Worksheets.Item(1)
  $hr = 0; for ($r=1; $r -le 60; $r++) { if ([string]$ws.Cells.Item($r,4).Value2 -match '^Code Profil') { $hr=$r; break } }
  if ($hr -eq 0) { throw "en-tête « Code Profil » introuvable" }
  $tr = 0; for ($r=$hr+1; $r -le 5000; $r++) { if ([string]$ws.Cells.Item($r,1).Value2 -eq 'TOTAL') { $tr=$r; break } }
  if ($tr -eq 0) { throw "ligne TOTAL introuvable" }
  # anciennes lignes de ce RFI (RFI refait) : supprimées
  $removed = 0
  for ($r=$tr-1; $r -gt $hr; $r--) {
    if ([string]$ws.Cells.Item($r,9).Value2 -match ('(^|\s)' + [regex]::Escape($d.tag) + '(\s|$)')) { [void]$ws.Rows.Item($r).Delete(); $removed++ }
  }
  $tr -= $removed
  $last = $hr; for ($r=$hr+1; $r -lt $tr; $r++) { if ([string]$ws.Cells.Item($r,4).Value2 -ne '') { $last=$r } }
  if ($last -eq $hr) { throw "aucune ligne de livraison trouvée" }
  $n = $d.lignes.Count
  $free = $tr - 1 - $last
  if ($free -lt 1) { throw "pas de ligne vide entre la dernière livraison et la ligne TOTAL" }
  if ($free -lt $n + 1) {   # on insère au-dessus de la dernière ligne vide : SOMME et SOMME.SI s'agrandissent
    $k = $n + 1 - $free
    [void]$ws.Range("A$($tr-1):A$($tr-2+$k)").EntireRow.Insert()
    $tr += $k
  }
  $no = [double]$ws.Cells.Item($last,1).Value2
  $fF = $ws.Cells.Item($last,6).FormulaR1C1
  $dt = [datetime]::ParseExact($d.date, 'yyyy-MM-dd', $null)
  for ($i=0; $i -lt $n; $i++) {
    $r = $last + 1 + $i; $l = $d.lignes[$i]
    $ws.Cells.Item($r,1).Value2 = $no + 1 + $i
    $ws.Cells.Item($r,2).NumberFormat = $ws.Cells.Item($last,2).NumberFormat
    $ws.Cells.Item($r,2).Value2 = $dt.ToOADate()
    $ws.Cells.Item($r,3).Value2 = [string]$l.ambar
    $ws.Cells.Item($r,4).Value2 = [string]$l.code
    $ws.Cells.Item($r,5).Value2 = [string]$l.type
    if ($fF -like '=*') { $ws.Cells.Item($r,6).FormulaR1C1 = $fF }
    $ws.Cells.Item($r,8).Value2 = [double]$l.qty
    $ws.Cells.Item($r,9).Value2 = [string]$d.remarque
  }
  # numéros des lignes vides restantes
  for ($r=$last+1+$n; $r -lt $tr; $r++) { $ws.Cells.Item($r,1).Value2 = $no + 1 + ($r - $last - 1) }
  try { foreach ($pt in $ws.PivotTables()) { [void]$pt.PivotCache().Refresh() } } catch {}
  $wb.Save(); $wb.Close($false)
  Write-Output "OK $($last+1) $($last+$n) $removed"
} finally { $x.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($x) }
"""


def _locked(path):
    """Vrai si le fichier est ouvert par un autre programme (Excel…). On demande un accès exclusif à Windows :
    il est refusé tant que quelqu'un a le fichier ouvert. Un « ~$… » resté après un plantage d'Excel ne bloque plus."""
    if os.name == "nt":
        import ctypes
        from ctypes import wintypes
        k32 = ctypes.WinDLL("kernel32", use_last_error=True)
        k32.CreateFileW.restype = wintypes.HANDLE
        k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
                                    wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
        h = k32.CreateFileW(path, 0x80000000 | 0x40000000, 0, None, 3, 0x80, None)
        if h in (None, wintypes.HANDLE(-1).value):
            return True
        k32.CloseHandle(h)
        return False
    try:
        os.close(os.open(path, os.O_RDWR))
        return False
    except PermissionError:
        return True


# ---------------------------------------------------------------- file d'attente
def _lire_attente():
    try:
        with open(ATTENTE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return []


def _ecrire_attente(lst):
    tmp = ATTENTE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(lst, f, ensure_ascii=False, indent=1)
    os.replace(tmp, ATTENTE)


def mettre_en_attente(rfi, date, lignes, fournisseur="", erreur=""):
    """Garde la réception pour l'écrire plus tard ; un RFI refait remplace son ancienne attente."""
    if isinstance(date, dt.datetime):
        date = date.date()
    with _verrou:
        lst = [x for x in _lire_attente() if x["rfi"] != rfi]
        lst.append({"rfi": rfi, "date": date.isoformat() if hasattr(date, "isoformat") else str(date),
                    "lignes": [[str(c).strip().upper(), int(q)] for c, q in lignes if int(q or 0) > 0],
                    "fournisseur": fournisseur or "", "depuis": dt.datetime.now().isoformat(timespec="seconds"),
                    "erreur": str(erreur)[:300]})
        lst.sort(key=lambda x: (x["date"], x["rfi"]))
        _ecrire_attente(lst)


def en_attente():
    return _lire_attente()


def retirer_attente(rfi):
    with _verrou:
        lst = _lire_attente()
        reste = [x for x in lst if x["rfi"] != rfi]
        _ecrire_attente(reste)
        return len(lst) - len(reste)


def ecrire_ou_attendre(cfg, rfi, date, lignes, fournisseur=""):
    """Écrit tout de suite si possible ; sinon la réception est gardée et sera écrite dès que le fichier est fermé.
    Retourne (ok, message)."""
    with _verrou:
        try:
            msg = ecrire(cfg, rfi, date, lignes, fournisseur)
            retirer_attente(rfi)
            return True, msg
        except Exception as e:
            mettre_en_attente(rfi, date, lignes, fournisseur, e)
            try:
                import notification
                notification.envoyer(f"RFI {rfi} : réception pas encore dans le suivi Celik_Takip",
                                     [str(e)[:150], "Elle sera ajoutée automatiquement dès que le fichier sera fermé."],
                                     notification.lien("/"), tag="suivi-attente", type_="suivi", bouton="Ouvrir le générateur")
            except Exception:
                pass
            return False, (f"{e} — la réception est gardée en attente : elle sera ajoutée automatiquement "
                           "au suivi dès que le fichier sera fermé.")


def traiter_attente(cfg):
    """Écrit les réceptions en attente (plus anciennes d'abord). Retourne (écrites, restantes, message)."""
    with _verrou:
        lst = _lire_attente()
        if not lst:
            return 0, 0, ""
        path = suivi.find_file(cfg, "structure")
        if not path or _locked(path):
            return 0, len(lst), "fichier de suivi ouvert dans Excel" if path else "fichier de suivi introuvable"
        faites, msg = 0, ""
        for x in lst:
            try:
                ecrire(cfg, x["rfi"], dt.date.fromisoformat(x["date"]), x["lignes"], x.get("fournisseur", ""))
                retirer_attente(x["rfi"])
                faites += 1
            except Exception as e:
                msg = str(e)
                reste = _lire_attente()
                for y in reste:
                    if y["rfi"] == x["rfi"]:
                        y["erreur"] = msg[:300]
                _ecrire_attente(reste)
                break
        return faites, len(_lire_attente()), msg


def _boucle(load_config):
    import time
    while True:
        time.sleep(INTERVALLE)
        try:
            if _lire_attente():
                n, reste, _ = traiter_attente(load_config())
                if n:
                    import auth
                    import notification
                    auth.log_action("suivi structures : réceptions en attente écrites", f"{n} RFI ({reste} encore en attente)",
                                    user="automatique")
                    notification.envoyer(f"Suivi Celik_Takip mis à jour : {n} réception(s) ajoutée(s)",
                                         [f"{reste} encore en attente" if reste else "Plus aucune réception en attente."],
                                         notification.lien("/"), tag="suivi-ok", type_="suivi", bouton="Ouvrir le générateur")
        except Exception:
            pass


def ecrire(cfg, rfi, date, lignes, fournisseur=""):
    """Ajoute la réception au fichier de suivi. rfi = « 212-335 ». Retourne un message."""
    path = suivi.find_file(cfg, "structure")
    if not path:
        raise RuntimeError("fichier de suivi Celik_Takip… introuvable (dossiers « RAPPORT MENT… » du Bureau)")
    if _locked(path):
        raise RuntimeError(f"le fichier de suivi est ouvert dans Excel, fermez-le puis refaites le RFI : {path}")
    os.makedirs(BACKUP_DIR, exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(path, os.path.join(BACKUP_DIR, f"{stamp} avant RFI {rfi} - {os.path.basename(path)}"))
    if isinstance(date, dt.datetime):
        date = date.date()
    tag = f"RFI {rfi}"
    data = {"path": path, "date": date.isoformat(), "tag": tag,
            "remarque": tag + (f" - {fournisseur.strip()}" if fournisseur and fournisseur.strip() else ""),
            "lignes": [{"code": c, "qty": int(q), "ambar": REF_AMBAR.format(c), "type": REF_TYPE.format(c)}
                       for c, q in sorted(lignes, key=lambda x: _key(x[0])) if int(q or 0) > 0]}
    if not data["lignes"]:
        raise RuntimeError("aucune quantité")
    fd, js = tempfile.mkstemp(suffix=".json")
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=True)
    try:
        res = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", PS_ECRIRE],
                             env=dict(os.environ, SUIVI_JSON=js), capture_output=True, text=True,
                             errors="replace", timeout=240, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    finally:
        os.remove(js)
    out = (res.stdout or "").strip().splitlines()
    ok = next((l for l in out if l.startswith("OK ")), None)
    if res.returncode != 0 or not ok:
        raise RuntimeError("Excel n'a pas pu modifier le fichier de suivi : " + (res.stderr or res.stdout).strip()[:300])
    _, a, b, removed = ok.split()
    msg = f"Tableau de suivi mis à jour : {len(data['lignes'])} ligne(s) ajoutée(s) (lignes {a} à {b}) dans {path}"
    if int(removed):
        msg += f" — {removed} ancienne(s) ligne(s) de ce RFI remplacée(s)"
    return msg


def register(app, load_config):
    from flask import jsonify, request

    @app.route("/api/structures/profils")
    def api_struct_profils():
        path, pro = profils(load_config())
        return jsonify({"fichier": path, "nom": os.path.basename(path) if path else None, "profils": pro})

    @app.route("/api/structures/attente", methods=["GET", "POST"])
    def api_struct_attente():
        """GET : réceptions pas encore dans le suivi. POST {action: essayer | retirer, rfi}."""
        import auth
        if request.method == "POST":
            d = request.get_json(silent=True) or {}
            if d.get("action") == "retirer":
                if not auth.is_admin():
                    return jsonify({"error": "Réservé à l'administrateur"}), 403
                n = retirer_attente(str(d.get("rfi") or ""))
                auth.log_action("suivi structures : réception retirée de l'attente", str(d.get("rfi")))
                return jsonify({"ok": True, "n": n})
            n, reste, msg = traiter_attente(load_config())
            if n:
                auth.log_action("suivi structures : réceptions en attente écrites", f"{n} RFI ({reste} encore en attente)")
            return jsonify({"ok": True, "ecrites": n, "restantes": reste, "message": msg})
        lst = en_attente()
        return jsonify({"attente": lst, "n": len(lst)})

    if not app.config.get("TESTING") and not os.environ.get("RFI_SANS_BOUCLE"):
        threading.Thread(target=_boucle, args=(load_config,), daemon=True, name="suivi-attente").start()

    @app.route("/api/structures/remplir", methods=["POST"])
    def api_struct_remplir():
        d = request.get_json() or {}
        try:
            return jsonify(remplir(load_config(), d.get("lignes") or [], d.get("fournisseur", ""),
                                   d.get("poids_total")))
        except ValueError as e:
            return jsonify({"error": str(e)}), 400
