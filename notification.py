"""Notifications Windows sur le PC du bureau (là où tourne le générateur).

Rien à installer : la notification passe par Windows lui-même (PowerShell), en arrière-plan,
pour ne jamais ralentir ni bloquer la réception d'une déclaration.
Un clic sur la notification ouvre la page du générateur indiquée par `lien`.
"""
import json
import os
import subprocess
import sys
import threading
from xml.sax.saxutils import escape

# identifiant d'application déjà connu de Windows (PowerShell) : la notification s'affiche sans inscription préalable
APP_ID = r"{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\WindowsPowerShell\v1.0\powershell.exe"

PS = r"""
$ErrorActionPreference='Stop'
[void][Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType=WindowsRuntime]
[void][Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType=WindowsRuntime]
$x = New-Object Windows.Data.Xml.Dom.XmlDocument
$x.LoadXml($env:TOAST_XML)
$t = New-Object Windows.UI.Notifications.ToastNotification $x
$t.Tag = $env:TOAST_TAG; $t.Group = 'rfi'
[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($env:TOAST_APP).Show($t)
"""


def _xml(titre, lignes, lien, bouton_txt="Ouvrir"):
    txt = "".join(f"<text>{escape(l)}</text>" for l in lignes if l)[:4000]
    act = f' activationType="protocol" launch="{escape(lien, {chr(34): "&quot;"})}"' if lien else ""
    bouton = (f'<actions><action content="{escape(bouton_txt)}" activationType="protocol" '
              f'arguments="{escape(lien, {chr(34): "&quot;"})}"/></actions>') if lien else ""
    return (f'<toast{act} scenario="reminder"><visual><binding template="ToastGeneric"><text>{escape(titre)}</text>{txt}'
            f'</binding></visual><audio src="ms-winsoundevent:Notification.Default"/>{bouton}</toast>')


# types de notification (activables dans Réglages > Notifications) ; tous actifs par défaut
TYPES = [
    ("declaration", "Nouvelle déclaration d'un ingénieur", "dès qu'une demande d'inspection arrive du chantier"),
    ("declaration_24h", "Déclaration pas traitée depuis 24 h", "rappel une seule fois par déclaration restée « à valider »"),
    ("panneaux", "Panneaux scannés et cartons abîmés reçus", "quand un ingénieur envoie ses scans ou déclare un carton abîmé"),
    ("suivi", "Suivi Celik_Takip", "réception de structure pas encore écrite (fichier ouvert dans Excel), puis écrite"),
]
CONFIG = os.path.join(os.path.dirname(os.path.abspath(__file__)), "config.json")


def reglages():
    try:
        with open(CONFIG, encoding="utf-8") as f:
            r = json.load(f).get("notifications") or {}
    except (OSError, ValueError):
        r = {}
    return {k: bool(r.get(k, True)) for k, _, _ in TYPES}


def actif(type_):
    return not type_ or reglages().get(type_, True)


def lien(chemin="/"):
    return f"http://127.0.0.1:{os.environ.get('RFI_PORT') or 5000}{chemin}"


_attente, _verrou = {}, threading.Lock()


def grouper(cle, titre, lignes, lien, titre_groupe, delai=15, type_=None, bouton="Ouvrir"):
    """Attend `delai` secondes : si d'autres arrivent pour la même `cle`, une seule notification « N … »."""
    if not actif(type_):
        return
    with _verrou:
        e = _attente.get(cle)
        if e:
            e["n"] += 1
            e["dernier"] = (titre, lignes)
            return
        e = _attente[cle] = {"n": 1, "dernier": (titre, lignes)}

    def fin():
        with _verrou:
            e = _attente.pop(cle, None)
        if not e:
            return
        t, l = e["dernier"]
        if e["n"] > 1:
            t, l = titre_groupe.format(n=e["n"]), ["Dernière : " + (l[0] if l else "")] + list(l[1:])
        envoyer(t, l, lien, tag=cle, bouton=bouton)

    t = threading.Timer(delai, fin)
    t.daemon = True
    t.start()


def envoyer(titre, lignes=(), lien="", tag="rfi", type_=None, bouton="Ouvrir"):
    """Affiche une notification Windows (sans attendre). Ne lève jamais d'erreur."""
    if sys.platform != "win32" or os.environ.get("RFI_SANS_NOTIF") or not actif(type_):
        return

    def run():
        try:
            subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", PS],
                           env=dict(os.environ, TOAST_XML=_xml(titre, lignes, lien, bouton), TOAST_APP=APP_ID,
                                    TOAST_TAG=str(tag)[:60]),
                           capture_output=True, timeout=60,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except Exception:
            pass

    threading.Thread(target=run, daemon=True).start()
