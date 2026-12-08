"""
Application Flask — Dashboard de suivi clientèle (Licences & PS abonnés).

Sert le dashboard et expose les données extraites de l'Excel via /api/data.
Le fichier Excel peut être remplacé en ligne via /upload (protégé par un token),
ce qui met à jour le site SANS redéploiement — à condition d'avoir attaché un
volume Railway persistant (voir README).

Variables d'environnement :
  DATA_DIR      Répertoire de données persistant (Railway : /data). Défaut : ./data
  UPLOAD_TOKEN  Mot de passe pour la page d'upload. Si absent, l'upload est désactivé.
  USERS         Liste email:motdepasse séparés par des virgules. Ex: a@b.com:pass1,c@d.com:pass2
  SECRET_KEY    Clé secrète Flask pour signer les cookies de session.
  URL_PREFIX    Prefixe d'hebergement (ex. « dashboard »). Vide, l'application
                se sert a la racine. Renseigne, elle se sert sous ce chemin, ce
                qui permet au portail de la relayer derriere une authentification.
"""

import hashlib
import json
import os
from functools import wraps

from flask import Flask, jsonify, request, send_from_directory, Response, session, redirect, url_for
from werkzeug.middleware.dispatcher import DispatcherMiddleware
from werkzeug.security import check_password_hash, generate_password_hash

import dashboard_data

app = Flask(__name__, static_folder="static")
app.secret_key = os.environ.get("SECRET_KEY", os.urandom(32))

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BUNDLED_XLSX = os.path.join(BASE_DIR, "data", "source.xlsx")
DATA_DIR = os.environ.get("DATA_DIR", os.path.join(BASE_DIR, "data"))
UPLOAD_TOKEN = os.environ.get("UPLOAD_TOKEN")

# Prefixe d'hebergement. Vide : l'application se sert a la racine (comportement
# d'origine). Renseigne : elle se sert sous /<prefixe>, ce qui permet au portail
# de la relayer derriere une authentification.
PREFIXE = os.environ.get("URL_PREFIX", "").strip().strip("/")

os.makedirs(DATA_DIR, exist_ok=True)


def _load_users():
    """Parse USERS=email:pass,email:pass depuis les variables d'environnement."""
    raw = os.environ.get("USERS", "")
    users = {}
    for entry in raw.split(","):
        entry = entry.strip()
        if ":" in entry:
            email, pwd = entry.split(":", 1)
            users[email.strip().lower()] = pwd.strip()
    return users


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not _load_users():
            return f(*args, **kwargs)
        if not session.get("user"):
            return redirect(url_for("login", next=request.path))
        return f(*args, **kwargs)
    return decorated

# Cache mémoire : {hash: data}
_cache = {}

# Version du format de cache : a incrementer quand la logique de parsing
# change (ex. CUTOFF avancee), pour invalider les caches disque generes
# avec l'ancienne logique (sinon un cache.json encore valide en MD5 mais
# parse avec l'ancien CUTOFF serait resservi tel quel).
CACHE_VERSION = "2"


def active_xlsx():
    """Excel uploadé (volume) en priorité, sinon le fichier livré avec le projet."""
    uploaded = os.path.join(DATA_DIR, "source.xlsx")
    return uploaded if os.path.exists(uploaded) else BUNDLED_XLSX


def file_hash(path):
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def cache_write_path():
    return os.path.join(DATA_DIR, "cache.json")


def cache_read_paths():
    # 1) cache runtime (volume Railway)  2) cache livré avec le projet
    return [os.path.join(DATA_DIR, "cache.json"),
            os.path.join(BASE_DIR, "data", "cache.json")]


def get_data():
    """Renvoie les données extraites, avec cache par empreinte du fichier."""
    path = active_xlsx()
    digest = f"{CACHE_VERSION}:{file_hash(path)}"

    if digest in _cache:
        return _cache[digest]

    # cache disque (survit aux redémarrages ; le cache livré rend le 1er chargement instantané)
    for dc in cache_read_paths():
        if os.path.exists(dc):
            try:
                with open(dc, "r", encoding="utf-8") as f:
                    blob = json.load(f)
                if blob.get("hash") == digest:
                    _cache[digest] = blob["data"]
                    return blob["data"]
            except (json.JSONDecodeError, KeyError, OSError):
                pass

    # parse complet (lent : ~15 s sur le gros fichier) puis cache
    data = dashboard_data.extract(path)
    _cache[digest] = data
    try:
        with open(cache_write_path(), "w", encoding="utf-8") as f:
            json.dump({"hash": digest, "data": data}, f, ensure_ascii=False)
    except OSError:
        pass
    return data


LOGIN_PAGE = """<!doctype html><html lang=fr><head><meta charset=utf-8>
<meta name=viewport content="width=device-width,initial-scale=1">
<title>Connexion — Dashboard CGM</title>
<style>body{{font-family:-apple-system,Segoe UI,Roboto,sans-serif;background:#eef1f6;color:#1f2a44;
display:flex;min-height:100vh;align-items:center;justify-content:center;margin:0}}
.card{{background:#fff;padding:36px 32px;border-radius:14px;box-shadow:0 6px 24px rgba(20,40,80,.12);width:380px}}
.logo{{background:linear-gradient(135deg,#16294d,#2f5aa8);color:#fff;border-radius:10px;padding:12px 16px;margin-bottom:24px}}
.logo h1{{margin:0;font-size:17px;font-weight:700}}.logo p{{margin:4px 0 0;font-size:12px;opacity:.8}}
label{{font-size:13px;font-weight:600;display:block;margin:14px 0 6px}}
input{{width:100%;padding:10px 12px;border:1px solid #d8dee9;border-radius:8px;font-size:14px;box-sizing:border-box}}
input:focus{{outline:none;border-color:#2f5aa8;box-shadow:0 0 0 3px rgba(47,90,168,.12)}}
button{{margin-top:20px;width:100%;padding:11px;background:#2f5aa8;color:#fff;border:0;border-radius:8px;
font-size:15px;font-weight:600;cursor:pointer}}button:hover{{background:#1b3a6b}}
.err{{margin-top:14px;font-size:13.5px;color:#d1495b;background:#fff0f2;border:1px solid #f5c6cb;
border-radius:8px;padding:10px 12px}}</style></head>
<body><form class=card method=post>
<div class=logo><h1>Dashboard CGM</h1><p>Suivi clientèle — Licences &amp; PS abonnés</p></div>
<label>Adresse e-mail</label><input type=email name=email autocomplete=username required>
<label>Mot de passe</label><input type=password name=password autocomplete=current-password required>
<button type=submit>Se connecter</button>
{msg}
</form></body></html>"""


@app.route("/login", methods=["GET", "POST"])
def login():
    msg = ""
    if request.method == "POST":
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")
        users = _load_users()
        if email in users and users[email] == password:
            session["user"] = email
            session.permanent = True
            next_url = request.args.get("next") or "/"
            return redirect(next_url)
        msg = '<div class="err">Email ou mot de passe incorrect.</div>'
    return LOGIN_PAGE.format(msg=msg)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
@login_required
def index():
    """Sert le dashboard, en indiquant au navigateur ou se trouve la racine.

    La balise <base> permet aux chemins relatifs du front-end (api/data,
    static/..., upload) de rester justes quel que soit le prefixe, et meme si
    l'adresse ne se termine pas par une barre oblique.
    """
    base = f"/{PREFIXE}/" if PREFIXE else "/"
    with open(os.path.join(app.static_folder, "index.html"), encoding="utf-8") as f:
        page = f.read()
    return Response(page.replace("__BASE__", base), mimetype="text/html")


@app.route("/api/data")
@login_required
def api_data():
    data = get_data()
    meta = {
        "last": data["Total"]["labels"][-1] if data["Total"]["labels"] else None,
        "weeks": len(data["Total"]["labels"]),
        "source": "uploadé" if active_xlsx() != BUNDLED_XLSX else "livré",
    }
    return jsonify({"meta": meta, "data": data})


@app.route("/api/indicateurs")
def api_indicateurs():
    """Indicateurs agregees pour le tableau de bord general.

    Lecture seule, SANS authentification : appele de machine a machine par le
    service « tableau de bord » (reseau prive Railway). N'expose que des
    comptages agreges, jamais de detail nominal (RGPD).
    """
    data = get_data()
    total = data.get("Total", {})
    labels = total.get("labels", [])

    def dernier(metrique):
        serie = total.get(metrique, [])
        if not serie:
            return None
        v = serie[-1]
        return int(v) if v is not None else None

    def avant_dernier(metrique):
        serie = total.get(metrique, [])
        if len(serie) < 2:
            return None
        v = serie[-2]
        return int(v) if v is not None else None

    return jsonify({
        "semaine": labels[-1] if labels else None,
        # Parc abonnes (dernier releve)
        "abonnes_ps": dernier("ps_ab_base"),
        "abonnes_licences": dernier("lic_ab_base"),
        # Activite reelle sur 30 jours glissants (abonnes)
        "actifs_ps_30j": dernier("ps_ab_act"),
        "actifs_licences_30j": dernier("lic_ab_act"),
        # Compte de la semaine precedente (pour la tendance)
        "abonnes_licences_semaine_prec": avant_dernier("lic_ab_base"),
    })


UPLOAD_PAGE = """<!doctype html><html lang=fr><head><meta charset=utf-8>
<meta name=viewport content="width=device-width,initial-scale=1">
<title>Mettre à jour les données</title>
<style>body{{font-family:-apple-system,Segoe UI,Roboto,sans-serif;background:#eef1f6;color:#1f2a44;
display:flex;min-height:100vh;align-items:center;justify-content:center;margin:0}}
.card{{background:#fff;padding:32px;border-radius:14px;box-shadow:0 6px 24px rgba(20,40,80,.12);width:380px}}
h1{{font-size:19px;margin:0 0 6px}}p{{color:#6b7689;font-size:14px;line-height:1.5;margin:0 0 18px}}
label{{font-size:13px;font-weight:600;display:block;margin:14px 0 6px}}
input{{width:100%;padding:10px;border:1px solid #d8dee9;border-radius:8px;font-size:14px}}
button{{margin-top:20px;width:100%;padding:11px;background:#2f5aa8;color:#fff;border:0;border-radius:8px;
font-size:15px;font-weight:600;cursor:pointer}}.msg{{margin-top:16px;font-size:14px}}
.ok{{color:#1f9d8f}}.err{{color:#d1495b}}a{{color:#2f5aa8}}</style></head>
<body><form class=card method=post enctype=multipart/form-data>
<h1>Mettre à jour les données</h1>
<p>Dépose ton fichier Excel à jour. Le dashboard se mettra à jour immédiatement (le 1er chargement reparse le fichier, ~15 s).</p>
<label>Fichier Excel (.xlsx)</label><input type=file name=file accept=".xlsx" required>
<label>Mot de passe</label><input type=password name=token required>
<button type=submit>Mettre à jour</button>
{msg}
<p style=margin-top:18px><a href="{{base}}">← Retour au dashboard</a></p>
</form></body></html>"""


@app.route("/upload", methods=["GET", "POST"])
@login_required
def upload():
    if not UPLOAD_TOKEN:
        return Response(
            "Upload désactivé : définissez la variable d'environnement UPLOAD_TOKEN sur Railway.",
            status=503, mimetype="text/plain")

    msg = ""
    if request.method == "POST":
        if request.form.get("token") != UPLOAD_TOKEN:
            msg = '<div class="msg err">Mot de passe incorrect.</div>'
        else:
            f = request.files.get("file")
            if not f or not f.filename.lower().endswith(".xlsx"):
                msg = '<div class="msg err">Merci de fournir un fichier .xlsx.</div>'
            else:
                dest = os.path.join(DATA_DIR, "source.xlsx")
                f.save(dest)
                # invalide le cache et reparse immédiatement
                _cache.clear()
                try:
                    get_data()
                    msg = '<div class="msg ok">✓ Données mises à jour.</div>'
                except Exception as e:  # noqa: BLE001
                    msg = f'<div class="msg err">Fichier enregistré mais erreur de lecture : {e}</div>'
    return UPLOAD_PAGE.format(msg=msg, base=f"/{PREFIXE}/" if PREFIXE else "/")


@app.route("/healthz")
def healthz():
    return "ok", 200


# ── Montage sous un prefixe, si demande ──────────────────────────────────────
# /healthz doit rester joignable a la racine : Railway le verifie, et il
# repondrait 404 si l'application etait montee sans cette precaution.
def _racine(environ, start_response):
    """Ce qui reste accessible a la racine quand l'application est montee."""
    chemin = (environ.get("PATH_INFO") or "").rstrip("/")
    if chemin == "/healthz":
        start_response("200 OK", [("Content-Type", "text/plain; charset=utf-8")])
        return [b"ok"]
    start_response("404 NOT FOUND", [("Content-Type", "text/plain; charset=utf-8")])
    return [b"introuvable"]


if PREFIXE:
    app.wsgi_app = DispatcherMiddleware(_racine, {f"/{PREFIXE}": app.wsgi_app})


# ── DIAGNOSTIC TEMPORAIRE (structure + parse) ────────────────────────────────
import threading as _threading
import time as _time


def _diag_lancer():
    up = os.path.join(DATA_DIR, "source.xlsx")
    print(f"[DIAG2] DATA_DIR={DATA_DIR} fichier existe={os.path.exists(up)}", flush=True)
    try:
        import openpyxl
        import datetime as _dt
        _t0 = _time.time()
        wb = openpyxl.load_workbook(up, data_only=True)
        print(f"[DIAG2] workbook charge en {_time.time() - _t0:.1f}s — sheets={wb.sheetnames}", flush=True)
        for _n in wb.sheetnames:
            _ws = wb[_n]
            print(f"[DIAG2]   sheet {_n!r} max_row={_ws.max_row} max_col={_ws.max_column}", flush=True)
        if "Données" in wb.sheetnames:
            _ws = wb["Données"]
            _cells = []
            for _c in range(1, 7):
                _v = _ws.cell(row=1, column=_c).value
                _cells.append(f"c{_c}={_v!r}({type(_v).__name__})")
            print(f"[DIAG2] Donnees ligne1: {_cells}", flush=True)
            for _c in [2, 3, 100, _ws.max_column]:
                _v = _ws.cell(row=1, column=_c).value
                print(f"[DIAG2] Donnees ligne1 col{_c}={_v!r}({type(_v).__name__})", flush=True)
            for _r in [1, 44, 87, 130, 173, 215]:
                print(f"[DIAG2] Donnees ligne{_r} colA={_ws.cell(row=_r, column=1).value!r}", flush=True)
        wb.close()
    except Exception as _e:  # noqa: BLE001
        import traceback as _tb
        print(f"[DIAG2] inspection ERREUR : {type(_e).__name__}: {_e}", flush=True)
        _tb.print_exc()
    # parse via get_data (cache inclus)
    try:
        _t1 = _time.time()
        _d = get_data()
        _labels = _d.get("Total", {}).get("labels", [])
        print(f"[DIAG2] get_data OK en {_time.time() - _t1:.1f}s — {len(_labels)} semaines, dernier={_labels[-1] if _labels else None}", flush=True)
    except Exception as _e:  # noqa: BLE001
        import traceback as _tb
        print(f"[DIAG2] get_data ERREUR : {type(_e).__name__}: {_e}", flush=True)
        _tb.print_exc()


_threading.Thread(target=_diag_lancer, daemon=True).start()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    app.run(host="0.0.0.0", port=port, debug=True)
