"""Emplacements du générateur : tout est rangé dans le dossier du générateur, pour pouvoir le copier
tel quel sur un autre PC ou pour un autre projet.

- donnees/ : dossiers de travail (RFI impr, PTW, bons de réception, fiches techniques, rapports mensuels).
- Les chemins enregistrés (config.json, caches) sont relatifs au dossier du générateur quand ils sont dedans.
"""
import os

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DONNEES = os.path.join(APP_DIR, "donnees")
BUREAU = os.path.join(os.path.expanduser("~"), "Desktop")  # ancien emplacement, seulement en secours


def absolu(p):
    """Chemin relatif au dossier du générateur → chemin complet (un chemin complet reste tel quel)."""
    if not p:
        return p
    p = os.path.expandvars(str(p))
    return os.path.normpath(p if os.path.isabs(p) else os.path.join(APP_DIR, p))


def relatif(p):
    """Chemin dans le dossier du générateur → relatif à ce dossier ; ailleurs → inchangé."""
    if not p:
        return p
    a = os.path.normpath(os.path.abspath(str(p)))
    try:
        if os.path.commonpath([a.lower(), APP_DIR.lower()]) == APP_DIR.lower():
            return os.path.relpath(a, APP_DIR)
    except ValueError:  # autre disque
        pass
    return str(p)


def donnees(*parts):
    return os.path.join(DONNEES, *parts)
