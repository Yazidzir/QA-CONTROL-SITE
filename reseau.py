# -*- coding: utf-8 -*-
"""Accès depuis le réseau local : qui est sur le PC principal, envoi des fichiers, verrou de génération."""
import functools
import os
import socket
import threading
import urllib.parse

from flask import jsonify, request, send_file

# Excel / Word (COM), le registre et la numérotation ne supportent pas deux générations en même temps
LOCK = threading.Lock()

_roots = []  # dossiers dont les fichiers peuvent être ouverts / téléchargés


def set_roots(paths):
    _roots[:] = [os.path.normcase(os.path.abspath(p)) for p in paths if p]


def allowed(path):
    p = os.path.normcase(os.path.abspath(path))
    return any(p == r or p.startswith(r + os.sep) for r in _roots)


INTERNET_PORT = None  # port réservé au tunnel Internet (app mobile) : jamais considéré comme « ce PC »


def is_local():
    if INTERNET_PORT and request.environ.get("SERVER_PORT") == str(INTERNET_PORT):
        return False
    return request.remote_addr in ("127.0.0.1", "::1")


def local_only(fn):
    @functools.wraps(fn)
    def wrap(*a, **k):
        if not is_local():
            return jsonify({"error": "Action réservée au PC principal (où tourne le script)."}), 403
        return fn(*a, **k)
    return wrap


def file_url(path):
    return "/api/fichier?path=" + urllib.parse.quote(path)


def deliver(path):
    """PC principal : ouvre le fichier ; autre PC du réseau : renvoie le lien pour l'ouvrir dans le navigateur."""
    if not (allowed(path) and os.path.exists(path)):
        return jsonify({"error": "Fichier introuvable"}), 404
    if is_local():
        os.startfile(path)
        return jsonify({"ok": True})
    return jsonify({"url": file_url(path)})


def open_after(path, result):
    """Après une génération : ouvre sur le PC principal, sinon ajoute le lien au résultat."""
    if is_local():
        try:
            os.startfile(path)
        except OSError:
            pass
    else:
        result["open_url"] = file_url(path)


def register(app):
    @app.route("/api/fichier")
    def api_fichier():
        path = request.args.get("path", "")
        if not (allowed(path) and os.path.isfile(path)):
            return jsonify({"error": "Fichier introuvable"}), 404
        pdf = path.lower().endswith(".pdf")
        return send_file(path, as_attachment=not pdf, download_name=os.path.basename(path))


def lan_ips():
    ips = set()
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("10.255.255.255", 1))  # aucun paquet envoyé : sert seulement à trouver l'interface réseau
        ips.add(s.getsockname()[0])
        s.close()
    except OSError:
        pass
    try:
        for info in socket.getaddrinfo(socket.gethostname(), None, socket.AF_INET):
            ips.add(info[4][0])
    except OSError:
        pass
    return sorted(i for i in ips if not i.startswith("127."))
