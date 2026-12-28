# -*- coding: utf-8 -*-
"""
API Flask de Rapport Pro Web — fichier UNIQUE et autonome.

Pourquoi un seul fichier : le runtime Python serverless de Vercel ne
déploie, par défaut, que le fichier de la fonction elle-même
(api/index.py) et n'embarque PAS automatiquement les fichiers voisins
(un dossier api/_lib/, un dossier templates/ à la racine, etc.). Toute
tentative d'import de modules voisins (ex: "from _lib import db") ou de
lecture d'un fichier voisin sur le disque (le modèle Word) échoue donc en
production avec une erreur "ModuleNotFoundError" ou "FileNotFoundError",
même si tout fonctionne parfaitement en local. Pour éliminer ce risque
une fois pour toutes, toute la logique (base de données, authentification,
stockage des logos, génération du .docx, et même le modèle Word lui-même
encodé en base64) est regroupée ici, dans ce seul fichier que Vercel est
garanti de déployer intégralement.
"""
import os
import sys
import io
from datetime import datetime, timezone
import json
import time
import copy
import base64
import random
import sqlite3
import unicodedata
import re
import tempfile
import uuid
import math
import traceback
from urllib.parse import quote
from functools import wraps

from flask import Flask, request, jsonify, g, send_file, Response
import jwt
import requests
from werkzeug.security import generate_password_hash, check_password_hash
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image, ImageOps, ImageDraw

app = Flask(__name__)
IS_PROD = bool(os.environ.get("VERCEL"))


# ======================================================================
#  Base de données (PostgreSQL en production, SQLite de secours en local)
# ======================================================================
POSTGRES_DSN = os.environ.get("POSTGRES_URL") or os.environ.get("DATABASE_URL")
IS_POSTGRES = bool(POSTGRES_DSN)
SQLITE_PATH = os.environ.get("SQLITE_PATH", "/tmp/rapport_pro_dev.db")

_sqlite_initialized = False

_SQLITE_SCHEMA = """
CREATE TABLE IF NOT EXISTS users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    email TEXT UNIQUE NOT NULL,
    password_hash TEXT NOT NULL,
    role TEXT NOT NULL DEFAULT 'mounier',
    created_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS clients (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    nom TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS sites (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    client_id INTEGER NOT NULL,
    site TEXT,
    adresse TEXT,
    contact TEXT
);
CREATE TABLE IF NOT EXISTS techniciens (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    nom TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS charges_affaire (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    nom TEXT NOT NULL,
    email TEXT
);
CREATE TABLE IF NOT EXISTS logos (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    nom TEXT NOT NULL,
    url TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS brouillons (
    user_id INTEGER PRIMARY KEY,
    data TEXT NOT NULL DEFAULT '{}',
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS fonds_page (
    template_id TEXT PRIMARY KEY,
    header_b64 TEXT,
    footer_b64 TEXT,
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS email_modeles (
    template_id TEXT PRIMARY KEY,
    subject TEXT,
    body TEXT,
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS rapports_brouillons (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    titre TEXT NOT NULL DEFAULT '',
    template TEXT NOT NULL DEFAULT 'intervention',
    data TEXT NOT NULL DEFAULT '{}',
    taille INTEGER NOT NULL DEFAULT 0,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
    genere_le TEXT
);
CREATE INDEX IF NOT EXISTS idx_rapports_brouillons_user ON rapports_brouillons(user_id);
CREATE TABLE IF NOT EXISTS alertes_brouillons (
    user_id INTEGER PRIMARY KEY,
    last_sent TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS demandes_materiel (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    created_by INTEGER,
    created_by_email TEXT,
    affaire TEXT,
    demandeur TEXT,
    client TEXT,
    statut TEXT NOT NULL DEFAULT 'Brouillon',
    urgence TEXT,
    livraison TEXT,
    nb_lignes INTEGER DEFAULT 0,
    data TEXT NOT NULL DEFAULT '{}',
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS plannings (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    created_by INTEGER,
    created_by_email TEXT,
    projet TEXT,
    affaire TEXT,
    client TEXT,
    responsable TEXT,
    nb_taches INTEGER DEFAULT 0,
    avancement INTEGER DEFAULT 0,
    data TEXT NOT NULL DEFAULT '{}',
    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT DEFAULT CURRENT_TIMESTAMP
);
CREATE TABLE IF NOT EXISTS rapports (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    nom TEXT NOT NULL,
    client TEXT,
    date_rapport TEXT,
    url TEXT NOT NULL,
    taille_octets INTEGER,
    created_at TEXT DEFAULT CURRENT_TIMESTAMP
);
"""

_POSTGRES_SCHEMA_STATEMENTS = [
    """
    CREATE TABLE IF NOT EXISTS users (
        id SERIAL PRIMARY KEY,
        email TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'mounier',
        created_at TIMESTAMPTZ DEFAULT now()
    );
    """,
    # Migration des bases existantes : ajoute la colonne "role" si absente.
    "ALTER TABLE users ADD COLUMN IF NOT EXISTS role TEXT NOT NULL DEFAULT 'mounier';",
    """
    CREATE TABLE IF NOT EXISTS clients (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        nom TEXT NOT NULL
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS sites (
        id SERIAL PRIMARY KEY,
        client_id INTEGER NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
        site TEXT,
        adresse TEXT,
        contact TEXT
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS techniciens (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        nom TEXT NOT NULL
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS charges_affaire (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        nom TEXT NOT NULL,
        email TEXT
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS logos (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        nom TEXT NOT NULL,
        url TEXT NOT NULL
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS brouillons (
        user_id INTEGER PRIMARY KEY,
        data TEXT NOT NULL DEFAULT '{}',
        updated_at TIMESTAMPTZ DEFAULT now()
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS rapports_brouillons (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL,
        titre TEXT NOT NULL DEFAULT '',
        template TEXT NOT NULL DEFAULT 'intervention',
        data TEXT NOT NULL DEFAULT '{}',
        taille INTEGER NOT NULL DEFAULT 0,
        created_at TIMESTAMPTZ DEFAULT now(),
        updated_at TIMESTAMPTZ DEFAULT now(),
        genere_le TIMESTAMPTZ
    );
    """,
    "CREATE INDEX IF NOT EXISTS idx_rapports_brouillons_user ON rapports_brouillons(user_id);",
    """
    CREATE TABLE IF NOT EXISTS alertes_brouillons (
        user_id INTEGER PRIMARY KEY,
        last_sent TIMESTAMPTZ DEFAULT now()
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS email_modeles (
        template_id TEXT PRIMARY KEY,
        subject TEXT,
        body TEXT,
        updated_at TIMESTAMPTZ DEFAULT now()
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS fonds_page (
        template_id TEXT PRIMARY KEY,
        header_b64 TEXT,
        footer_b64 TEXT,
        updated_at TIMESTAMPTZ DEFAULT now()
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS demandes_materiel (
        id SERIAL PRIMARY KEY,
        created_by INTEGER,
        created_by_email TEXT,
        affaire TEXT,
        demandeur TEXT,
        client TEXT,
        statut TEXT NOT NULL DEFAULT 'Brouillon',
        urgence TEXT,
        livraison TEXT,
        nb_lignes INTEGER DEFAULT 0,
        data TEXT NOT NULL DEFAULT '{}',
        created_at TIMESTAMPTZ DEFAULT now(),
        updated_at TIMESTAMPTZ DEFAULT now()
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS plannings (
        id SERIAL PRIMARY KEY,
        created_by INTEGER,
        created_by_email TEXT,
        projet TEXT,
        affaire TEXT,
        client TEXT,
        responsable TEXT,
        nb_taches INTEGER DEFAULT 0,
        avancement INTEGER DEFAULT 0,
        data TEXT NOT NULL DEFAULT '{}',
        created_at TIMESTAMPTZ DEFAULT now(),
        updated_at TIMESTAMPTZ DEFAULT now()
    );
    """,
    """
    CREATE TABLE IF NOT EXISTS rapports (
        id SERIAL PRIMARY KEY,
        user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
        nom TEXT NOT NULL,
        client TEXT,
        date_rapport TEXT,
        url TEXT NOT NULL,
        taille_octets INTEGER,
        created_at TIMESTAMPTZ DEFAULT now()
    );
    """,
    "ALTER TABLE rapports ADD COLUMN IF NOT EXISTS technicien TEXT;",
    "CREATE INDEX IF NOT EXISTS idx_clients_user ON clients(user_id);",
    "CREATE INDEX IF NOT EXISTS idx_sites_client ON sites(client_id);",
    "CREATE INDEX IF NOT EXISTS idx_techniciens_user ON techniciens(user_id);",
    "CREATE INDEX IF NOT EXISTS idx_logos_user ON logos(user_id);",
    "CREATE INDEX IF NOT EXISTS idx_rapports_user ON rapports(user_id);",
]

_postgres_schema_ready = False


def _ensure_postgres_schema(conn):
    """
    Crée TOUTES les tables (users, clients, sites, techniciens, logos,
    rapports) au premier besoin si elles n'existent pas encore, pour que
    l'application fonctionne même sans exécuter schema.sql manuellement sur
    la base Postgres (CREATE TABLE IF NOT EXISTS est sans danger : ne
    touche à rien si la table existe déjà). Reçoit une connexion déjà
    ouverte pour éviter une connexion supplémentaire à chaque requête.
    """
    global _postgres_schema_ready
    if _postgres_schema_ready or not IS_POSTGRES:
        return
    cur = conn.cursor()
    for statement in _POSTGRES_SCHEMA_STATEMENTS:
        cur.execute(statement)
    conn.commit()
    _postgres_schema_ready = True


def _ensure_postgres_rapports_table():
    """Conservé pour compatibilité : le schéma complet est maintenant créé
    automatiquement par db_get_conn() dès la première connexion, donc cet
    appel ne fait plus rien de spécifique à `rapports` seul."""
    return


def _db_adapt(sql):
    return sql if IS_POSTGRES else sql.replace("%s", "?")


def _ensure_sqlite_schema():
    global _sqlite_initialized
    if _sqlite_initialized:
        return
    conn = sqlite3.connect(SQLITE_PATH)
    try:
        conn.executescript(_SQLITE_SCHEMA)
        try:  # migration des bases existantes
            conn.execute("ALTER TABLE users ADD COLUMN role TEXT NOT NULL DEFAULT 'mounier'")
        except sqlite3.OperationalError:
            pass
        try:
            conn.execute("ALTER TABLE rapports ADD COLUMN technicien TEXT")
        except sqlite3.OperationalError:
            pass
        conn.commit()
    finally:
        conn.close()
    _sqlite_initialized = True


def db_get_conn():
    if IS_POSTGRES:
        import psycopg2
        import psycopg2.extras
        conn = psycopg2.connect(POSTGRES_DSN, sslmode="require",
                                 cursor_factory=psycopg2.extras.RealDictCursor)
        if not _postgres_schema_ready:
            _ensure_postgres_schema(conn)
        return conn
    else:
        _ensure_sqlite_schema()
        conn = sqlite3.connect(SQLITE_PATH)
        conn.row_factory = sqlite3.Row
        return conn


def db_fetchall(sql, params=()):
    conn = db_get_conn()
    try:
        cur = conn.cursor()
        cur.execute(_db_adapt(sql), params)
        rows = cur.fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def db_fetchone(sql, params=()):
    rows = db_fetchall(sql, params)
    return rows[0] if rows else None


def db_execute(sql, params=()):
    conn = db_get_conn()
    try:
        cur = conn.cursor()
        cur.execute(_db_adapt(sql), params)
        conn.commit()
        return cur.rowcount
    finally:
        conn.close()


def db_insert_returning_id(sql, params=()):
    conn = db_get_conn()
    try:
        cur = conn.cursor()
        if IS_POSTGRES:
            if "returning" not in sql.lower():
                sql = sql.rstrip().rstrip(";") + " RETURNING id"
            cur.execute(_db_adapt(sql), params)
            row = cur.fetchone()
            conn.commit()
            return row["id"] if row else None
        else:
            cur.execute(_db_adapt(sql), params)
            conn.commit()
            return cur.lastrowid
    finally:
        conn.close()


# ======================================================================
#  Authentification (hachage de mot de passe + jetons de session JWT)
# ======================================================================
JWT_SECRET = os.environ.get("JWT_SECRET", "dev-secret-change-me-in-vercel-env")
JWT_ALGO = "HS256"
TOKEN_TTL_SECONDS = 60 * 60 * 24 * 30  # 30 jours


def auth_hash_password(password):
    return generate_password_hash(password)


def auth_verify_password(password, password_hash):
    return check_password_hash(password_hash, password)


def auth_create_token(user_id, email):
    now = int(time.time())
    # PyJWT >= 2.10 exige que "sub" soit une chaîne (RFC 7519).
    payload = {"sub": str(user_id), "email": email, "iat": now, "exp": now + TOKEN_TTL_SECONDS}
    return jwt.encode(payload, JWT_SECRET, algorithm=JWT_ALGO)


def auth_decode_token(token):
    try:
        data = jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALGO])
        data["sub"] = int(data["sub"])
        return data
    except Exception:
        return None


def _set_auth_cookie(resp, token):
    resp.set_cookie(
        "token", token,
        httponly=True,
        secure=IS_PROD,
        samesite="Lax",
        max_age=TOKEN_TTL_SECONDS,
        path="/",
    )


def _current_user_id():
    token = request.cookies.get("token")
    if not token:
        header = request.headers.get("Authorization", "")
        if header.startswith("Bearer "):
            token = header[7:]
    if not token:
        return None
    data = auth_decode_token(token)
    return data["sub"] if data else None


# ----------------------------------------------------------------------
#  Rôles : droits d'accès aux onglets (types de rapport)
# ----------------------------------------------------------------------
ALL_TEMPLATE_IDS = ("intervention", "verif_armoire", "prep_intervention", "crealis", "verif_armoire_crealis",
                    "demande_materiel_smati", "planning_smati")
ROLE_TEMPLATES = {
    "admin": ALL_TEMPLATE_IDS,
    "crealis": ("crealis",),
    "smati": ("verif_armoire_crealis", "demande_materiel_smati", "planning_smati"),
    "smati_armoire": ("verif_armoire_crealis",),
    "mounier": ("intervention", "verif_armoire", "prep_intervention"),
}
DEFAULT_ROLE = "mounier"


def _role_templates(role):
    return list(ROLE_TEMPLATES.get(role, ROLE_TEMPLATES[DEFAULT_ROLE]))


def _user_role(user_id):
    row = db_fetchone("SELECT role FROM users WHERE id = %s", (user_id,))
    return (row or {}).get("role") or DEFAULT_ROLE


def _check_template_allowed(payload):
    """Renvoie une réponse 403 si le rôle de l'utilisateur n'a pas accès à l'onglet demandé."""
    tpl = (payload or {}).get("template") or DEFAULT_TEMPLATE_ID
    if tpl not in _role_templates(_user_role(g.user_id)):
        return jsonify({"error": "Votre rôle n'autorise pas ce type de rapport."}), 403
    return None


def login_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        user_id = _current_user_id()
        if not user_id:
            return jsonify({"error": "Non authentifié"}), 401
        g.user_id = user_id
        return f(*args, **kwargs)
    return wrapper


# ======================================================================
#  Authentification admin (compte unique, séparé des comptes utilisateurs)
#
#  Identifiants définis par variables d'environnement Vercel (Project
#  Settings -> Environment Variables : ADMIN_USERNAME / ADMIN_PASSWORD),
#  donc stables d'un déploiement à l'autre — ils ne dépendent d'aucune
#  ligne en base de données et ne sont jamais réinitialisés en repoussant
#  du code. Des valeurs par défaut sont fournies pour que ça fonctionne
#  immédiatement sans configuration ; il est toutefois recommandé de les
#  redéfinir dans Vercel pour ne pas garder ce mot de passe par défaut.
# ======================================================================
ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME", "admin")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "17051992")


def auth_create_admin_token():
    now = int(time.time())
    payload = {"admin": True, "iat": now, "exp": now + TOKEN_TTL_SECONDS}
    return jwt.encode(payload, JWT_SECRET, algorithm=JWT_ALGO)


def _set_admin_auth_cookie(resp, token):
    resp.set_cookie(
        "admin_token", token,
        httponly=True,
        secure=IS_PROD,
        samesite="Lax",
        max_age=TOKEN_TTL_SECONDS,
        path="/",
    )


def _current_admin_authenticated():
    # Un compte utilisateur ayant le rôle « admin » accède aussi à l'administration.
    uid = _current_user_id()
    if uid and _user_role(uid) == "admin":
        return True
    token = request.cookies.get("admin_token")
    if not token:
        return False
    try:
        data = jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALGO])
    except Exception:
        return False
    return bool(data.get("admin"))


def admin_required(f):
    @wraps(f)
    def wrapper(*args, **kwargs):
        if not _current_admin_authenticated():
            return jsonify({"error": "Non authentifié (admin)"}), 401
        return f(*args, **kwargs)
    return wrapper


# ======================================================================
#  Stockage des logos (Vercel Blob en production, disque local en dev)
# ======================================================================
BLOB_TOKEN = os.environ.get("BLOB_READ_WRITE_TOKEN")
LOCAL_BLOB_DIR = os.environ.get("LOCAL_BLOB_DIR", "/tmp/rapport_pro_blobs")
BLOB_API_BASE = "https://blob.vercel-storage.com"


def blob_upload_bytes(data: bytes, filename_hint: str, content_type: str = "application/octet-stream") -> str:
    ext = os.path.splitext(filename_hint or "")[1] or ""
    key = f"{uuid.uuid4().hex}{ext}"

    if BLOB_TOKEN:
        resp = requests.put(
            f"{BLOB_API_BASE}/{key}",
            data=data,
            headers={
                "authorization": f"Bearer {BLOB_TOKEN}",
                "x-content-type": content_type,
                "x-add-random-suffix": "0",
            },
            timeout=30,
        )
        if not resp.ok:
            # On inclut le corps de la réponse Vercel Blob dans l'erreur : il
            # contient en général la vraie raison (jeton invalide, store
            # introuvable/suspendu, pathname refusé, etc.), bien plus utile
            # que le "500" générique de resp.raise_for_status().
            detail = (resp.text or "").strip()[:300]
            if "private store" in detail.lower():
                # Cas précis et non récupérable en changeant un paramètre :
                # le store Blob connecté au projet a été créé en accès
                # "Private" (mode fixé à la création, non modifiable).
                # L'appli a besoin d'URLs publiques directes (logos affichés
                # dans le navigateur, liens de téléchargement des rapports,
                # images réinjectées dans les rapports générés) : il faut un
                # store "Public" — recréer un store Blob dans Vercel en
                # choisissant explicitement l'accès Public, le connecter au
                # projet (ou mettre à jour BLOB_READ_WRITE_TOKEN avec son
                # jeton), puis redéployer.
                raise RuntimeError(
                    "Le store Vercel Blob connecté à ce projet est configuré en accès « Private », "
                    "or l'application a besoin d'un store « Public » (URLs directes pour les logos, "
                    "photos et rapports). L'accès d'un store ne peut pas être changé après coup : il "
                    "faut créer un NOUVEAU store Blob dans Vercel (Storage → Create → Blob → accès "
                    "« Public »), le connecter à ce projet (ou copier son BLOB_READ_WRITE_TOKEN dans "
                    "les variables d'environnement), puis redéployer."
                )
            raise RuntimeError(f"Échec de l'envoi vers Vercel Blob (HTTP {resp.status_code}) : {detail}")
        try:
            return resp.json().get("url") or f"{BLOB_API_BASE}/{key}"
        except ValueError:
            return f"{BLOB_API_BASE}/{key}"
    else:
        os.makedirs(LOCAL_BLOB_DIR, exist_ok=True)
        with open(os.path.join(LOCAL_BLOB_DIR, key), "wb") as f:
            f.write(data)
        return f"/local-blob/{key}"


def save_generated_report(user_id, filename, payload, file_bytes,
                           content_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document"):
    """
    Enregistre un rapport généré (Word ou PDF) dans « Tous les rapports » :
    le fichier part sur Vercel Blob (même mécanisme que les logos) et une
    ligne est ajoutée dans la table `rapports` pour pouvoir le retrouver
    plus tard, quel que soit le format utilisé pour le générer.
    """
    _ensure_postgres_rapports_table()
    url = blob_upload_bytes(file_bytes, filename, content_type)
    db_insert_returning_id(
        "INSERT INTO rapports (user_id, nom, client, technicien, date_rapport, url, taille_octets) "
        "VALUES (%s, %s, %s, %s, %s, %s, %s)",
        (user_id, filename, (payload.get("client") or "").strip(),
         (payload.get("technicien") or "").strip(),
         (payload.get("date") or "").strip(), url, len(file_bytes)),
    )


def blob_read_local(key: str):
    path = os.path.join(LOCAL_BLOB_DIR, key)
    if not os.path.exists(path):
        return None
    with open(path, "rb") as f:
        return f.read()


# ======================================================================
#  Envoi d'email (Resend) — pour envoyer un rapport généré directement
#  par email depuis l'application, en pièce jointe.
#
#  RESEND_API_KEY : clé API du compte Resend (Project Settings ->
#  Environment Variables sur Vercel). Sans elle, l'envoi est désactivé et
#  l'API renvoie une erreur claire plutôt que d'échouer silencieusement.
#  EMAIL_FROM : adresse d'expéditeur, sur un domaine vérifié dans Resend
#  (par défaut rapports@mouniersas.fr).
# ======================================================================
RESEND_API_KEY = os.environ.get("RESEND_API_KEY")
EMAIL_FROM = os.environ.get("EMAIL_FROM", "rapports@mouniersas.fr")

# User-Agent envoyé à OpenStreetMap (géocodage + tuiles de carte). Sa politique d'usage demande un
# contact : il n'est volontairement PAS codé en dur ici. Pour l'ajouter, définir la variable
# d'environnement OSM_CONTACT (email ou URL) dans Vercel.
_OSM_CONTACT = (os.environ.get("OSM_CONTACT") or "").strip()
OSM_USER_AGENT = "RapportPro/1.0" + (f" (contact: {_OSM_CONTACT})" if _OSM_CONTACT else "")
EMAIL_FROM_NAME = os.environ.get("EMAIL_FROM_NAME", "Mounier SAS — Rapports d'intervention")


# ======================================================================
#  Templates de rapport
#
#  Pour l'instant les 3 templates produisent exactement le même document
#  (seul le titre affiché change) : c'est la structure qui est posée ici
#  (un identifiant de template transite du formulaire jusqu'à la
#  génération du docx/pdf), pour pouvoir ensuite faire diverger le
#  contenu de chacun (champs différents, sections différentes) sans tout
#  réarchitecturer.
# ======================================================================
REPORT_TEMPLATES = {
    "intervention": {"label": "Rapport d'intervention", "doc_title": "RAPPORT D'INTERVENTION"},
    "verif_armoire": {"label": "Vérification Armoire Électrique", "doc_title": "VÉRIFICATION ARMOIRE ÉLECTRIQUE"},
    "prep_intervention": {"label": "Préparation Intervention", "doc_title": "PRÉPARATION INTERVENTION"},
    "verif_armoire_crealis": {"label": "Vérification Armoire Électrique SMATI", "doc_title": "VÉRIFICATION ARMOIRE ÉLECTRIQUE SMATI"},
    "crealis": {"label": "Compte Rendu Intervention Crealis", "doc_title": "COMPTE RENDU D'INTERVENTION CREALIS"},
    "demande_materiel_smati": {"label": "Demande de Matériel", "doc_title": "DEMANDE DE MATÉRIEL SMATI"},
    "planning_smati": {"label": "Planning de Réalisation", "doc_title": "PLANNING DE RÉALISATION SMATI"},
}
# Documents SMATI autonomes (contenu propre, sans le bloc « détails d'intervention »).
STANDALONE_TEMPLATE_IDS = ("demande_materiel_smati", "planning_smati")
DEFAULT_TEMPLATE_ID = "intervention"
# Modèles qui utilisent la grille de vérification armoire (et sa notation).
ARMOIRE_TEMPLATE_IDS = ("verif_armoire", "verif_armoire_crealis")


def get_template_doc_title(payload):
    tpl = REPORT_TEMPLATES.get(payload.get("template"), REPORT_TEMPLATES[DEFAULT_TEMPLATE_ID])
    return tpl["doc_title"]


# ----------------------------------------------------------------------
#  Modèle des e-mails d'envoi (paramétrable dans le menu admin)
#  Variables : {document} {societe} {client} {site} {date} {technicien} {auteur}
#  Une ligne dont toutes les variables sont vides est supprimée.
# ----------------------------------------------------------------------
EMAIL_VARIABLES = ("document", "societe", "client", "site", "date", "technicien", "auteur")
DEFAULT_EMAIL_SUBJECT = "{document} — {societe} — {client}"
DEFAULT_EMAIL_BODY = (
    "Bonjour,\n\nVeuillez trouver ci-joint le document : {document}.\n"
    "Client : {client}\nSite : {site}\nDate : {date}\n\nCordialement,\n{societe}"
)


def get_email_model(template_id):
    """(sujet, corps, personnalisé?) : modèle du type de rapport, sinon modèle « tous les types », sinon défaut."""
    try:
        for key in (template_id, "*"):
            row = db_fetchone("SELECT subject, body FROM email_modeles WHERE template_id = %s", (key,))
            if row and (row.get("subject") or row.get("body")):
                return (row.get("subject") or DEFAULT_EMAIL_SUBJECT, row.get("body") or DEFAULT_EMAIL_BODY, True)
    except Exception as e:
        print(f"Avertissement : modèle d'e-mail ignoré ({e})")
    return DEFAULT_EMAIL_SUBJECT, DEFAULT_EMAIL_BODY, False


def _fill_email_text(text, values):
    var_re = re.compile(r"\{(" + "|".join(EMAIL_VARIABLES) + r")\}")
    out = []
    for line in (text or "").split("\n"):
        names = var_re.findall(line)
        if names and not any(values.get(n) for n in names):
            continue          # ligne uniquement faite de variables vides : supprimée
        out.append(var_re.sub(lambda m: values.get(m.group(1)) or "", line))
    return "\n".join(out)


def render_email_model(template_id, values):
    subj_tpl, body_tpl, _ = get_email_model(template_id)
    subject = _fill_email_text(subj_tpl.replace("\n", " "), values)
    # Séparateurs orphelins quand une variable est vide (ex. « Doc — Société — »).
    subject = re.sub(r"(\s*[—–-]\s*)+$", "", subject)
    subject = re.sub(r"\s*([—–-])\s*(?:[—–-]\s*)+", r" \1 ", subject).strip()
    subject = subject or values.get("document") or "Rapport"
    body = _fill_email_text(body_tpl, values)
    body = re.sub(r"\n{3,}", "\n\n", body).strip()
    return subject, body


# Envoi via un compte Gmail : GMAIL_USER (adresse complète) + GMAIL_APP_PASSWORD (mot de passe
# d'application de 16 caractères, avec la validation en 2 étapes activée sur le compte Google).
GMAIL_USER = (os.environ.get("GMAIL_USER") or "").strip()
GMAIL_APP_PASSWORD = re.sub(r"\s+", "", os.environ.get("GMAIL_APP_PASSWORD") or "")   # les espaces d'affichage Google sont ignorés


def _send_via_gmail(to_email, subject, body_text, attachment_bytes, attachment_filename, attachment_mimetype, cc=None):
    import smtplib
    import ssl
    from email.message import EmailMessage
    from email.utils import formataddr

    msg = EmailMessage()
    msg["From"] = formataddr((EMAIL_FROM_NAME, GMAIL_USER))
    msg["To"] = ", ".join(to_email) if isinstance(to_email, (list, tuple)) else to_email
    if cc:
        msg["Cc"] = ", ".join(cc)
    msg["Subject"] = subject
    msg.set_content(body_text)
    if attachment_bytes is not None:
        maintype, _, subtype = (attachment_mimetype or "application/octet-stream").partition("/")
        msg.add_attachment(attachment_bytes, maintype=maintype or "application", subtype=subtype or "octet-stream",
                           filename=attachment_filename)
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ssl.create_default_context(), timeout=30) as smtp:
            smtp.login(GMAIL_USER, GMAIL_APP_PASSWORD)
            smtp.send_message(msg)
    except smtplib.SMTPAuthenticationError:
        raise RuntimeError(
            "Gmail a refusé la connexion : vérifiez GMAIL_USER et le mot de passe d'application "
            "GMAIL_APP_PASSWORD (16 caractères, validation en 2 étapes activée sur le compte Google)."
        )
    except smtplib.SMTPRecipientsRefused:
        raise RuntimeError("Adresse du destinataire refusée par Gmail.")
    except (smtplib.SMTPException, OSError) as e:
        raise RuntimeError(f"Échec de l'envoi via Gmail : {e}")


def send_email_with_attachment(to_email, subject, body_text, attachment_bytes, attachment_filename, attachment_mimetype, cc=None):
    """
    Envoie un email avec une pièce jointe via l'API Resend. Lève une
    exception avec un message clair en cas de problème (clé manquante,
    domaine non vérifié, adresse invalide, etc.), à charge de l'appelant
    de la transformer en réponse HTTP adaptée.
    """
    # Gmail (SMTP + mot de passe d'application) prioritaire s'il est configuré, sinon Resend.
    if GMAIL_USER and GMAIL_APP_PASSWORD:
        return _send_via_gmail(to_email, subject, body_text, attachment_bytes, attachment_filename, attachment_mimetype, cc=cc)

    if not RESEND_API_KEY:
        raise RuntimeError(
            "L'envoi par email n'est pas configuré sur le serveur : définissez les variables "
            "d'environnement GMAIL_USER et GMAIL_APP_PASSWORD (ou RESEND_API_KEY) dans Vercel."
        )

    resp = requests.post(
        "https://api.resend.com/emails",
        headers={
            "Authorization": f"Bearer {RESEND_API_KEY}",
            "Content-Type": "application/json",
        },
        json={
            "from": f"{EMAIL_FROM_NAME} <{EMAIL_FROM}>",
            "to": list(to_email) if isinstance(to_email, (list, tuple)) else [to_email],
            **({"cc": list(cc)} if cc else {}),
            "subject": subject,
            "html": body_text.replace("\n", "<br>"),
            **({"attachments": [{
                "filename": attachment_filename,
                "content": base64.b64encode(attachment_bytes).decode("ascii"),
            }]} if attachment_bytes is not None else {}),
        },
        timeout=30,
    )
    if not resp.ok:
        try:
            detail = resp.json().get("message", resp.text)
        except Exception:
            detail = resp.text
        raise RuntimeError(f"Resend a refusé l'envoi ({resp.status_code}) : {detail}")


# ======================================================================
#  Modèle Word (fond de page Mounier), embarqué en base64 pour ne
#  dépendre d'aucun fichier voisin sur le disque en production.
# ======================================================================
_TEMPLATE_DOCX_B64 = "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"

_template_bytes_cache = None


# Pied de page du modèle Word (coordonnées + logos MASE/Qualibat/...),
# rasterisé une fois pour toutes, afin que le PDF (reportlab) ait le même
# fond de page que le Word. L'en-tête est lu directement dans le modèle.
_PDF_FOOTER_PNG_B64 = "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BFZGYGbVYKCnr003JHCIRqLlBICFqlbtBrBAqyo7OGg9NMLUOltNLbHV1NTU1NTU1NTU1ByLptGlPpehhYcAAusBfhMlKKGELBT90MvXrlil4BLuD97x15sW9q5ftaaTJrEoEWM0lpgmO20idZw4ZRkIRNNG0kwnHBoepKAA7zVGgGCDFiYz8/me+3ZviplwMyl9njlrmY0KSySxICJmEY1BODO+FLI2dY0YqOdDu9k6Yf3xJp3oezQSR4nt530mZw2MgSiksi6RRhVAmMnHwMwGrKohhBijZXOAm48QK9+balQVgoChXPSDs4lhueG6ry0ubJrorMt524b1K887Z6Lo3zWxoluWswlW+rLbm5fHPvq4//z0bOl3dVpyz12btm05b/rMFYbLEHNR0dBD7Ka6kJh5nxriAZIyR9FpZK1oZqaaF1/6zCc++eyp9kLItzYzsIS8LJK0RSaJPoSyYA6qm49bfdxv/NqL/uUj3/j8V25DI8KDjW+16IJLLnzOcy48/nhflpsazUgsLFZiyMuylLzT6ZRlqRBUgWLfE5GXDpV9FQAikiTxZdcwIshadqphdudxNv/d1796ncMkYARlUTQa6figpUrBof0WRQMQj64lIRDBmNHvl2YRHkGLYh0Gt1XhfDoceBUHQom10+ljLjzn69d+u4xCllVgXPZg+yN0GIG4ZB1Uv7eVCVFk7WTaztIFlZLgNTohglFmIpSkLGqieiQ3b9659viVazKAyQls8HRgjcBQaoNopVgeuDjGWWIuY2BjokoB9pndEvH+//pq0Zwitnm312w143i2lEDEDCFV0igxJGxbzjqgIaUjSKxsqkHVKsCAUbAINJhK4mUabke0lthqaomtpqampqampqampuY7jW06rNA2dp/ocPROACUw21k/G1Sajcbx69cL+J8++S/fuvu2dMV0CcQYY9DUWssmdaaXDxybNE0MM3m11jUbU+32ZBg4BlWje5GcEEBwDZot9t1x322LYZ6tlKXOuKYOckQCQyMoYZsmThOnqYFTSXwwhjOyHbYNABMza1avP7sLYkUJNCzYJghejVQBWqxqDQMQrQpGTQCiEjEIZJ2zztGSubzquXvyVetDFKiyqlExDJIy9BZ2XHbp8Y+69BcjHMSwj5neSdirPvcRJZgQQrGnkzb+4DdfYhKNUlohxIGYHaJ9o0pCe3fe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"


def _pdf_letterhead_images():
    """Retourne (header_jpeg_bytes, footer_png_bytes) du fond de page."""
    header = None
    try:
        import zipfile as _zf
        with _zf.ZipFile(io.BytesIO(_get_template_bytes())) as z:
            header = z.read("word/media/image1.jpeg")
    except Exception:
        header = None
    return header, base64.b64decode(_PDF_FOOTER_PNG_B64)



def _get_template_bytes():
    global _template_bytes_cache
    if _template_bytes_cache is None:
        _template_bytes_cache = base64.b64decode(_TEMPLATE_DOCX_B64)
    return _template_bytes_cache


# Police "Liberation Sans Bold" (licence SIL Open Font License 1.1, libre
# de redistribution/incorporation) embarquée en base64 pour le tampon de
# résultat du contrôle (PNG généré via Pillow) : on évite ainsi toute
# dépendance à une police système, qui ne serait pas garantie présente
# sur l'environnement serverless de Vercel.
_STAMP_FONT_B64 = "AAEAAAATAQAABAAwRkZUTWie8yUAAhdAAAAAHEdERUYAJwLPAAIGfAAAACZHUE9T1SjxtQACBvQAABBKR1NVQpM8gksAAgakAAAAUE9TLzL4PoeWAAABuAAAAGBjbWFwBKCddwAADLAAAAbyY3Z0IF/iX4AAAB6YAAACSmZwZ21z0yOwAAATpAAABwVnYXNwABEACQACBmwAAAAQZ2x5ZtarPysAACY4AAGtaGhlYWT056peAAABPAAAADZoaGVhDooIYwAAAXQAAAAkaG10eMkJ9hgAAAIYAAAKlmtlcm7U1MvdAAHToAAAFVRsb2NhyaM6nAAAIOQAAAVUbWF4cAfqCKgAAAGYAAAAIG5hbWW+UvszAAHo9AAACI5wb3N0oy3RtQAB8YQAABTocHJlcDvrDG0AABqsAAAD6QABAAAAARHraqHjgF8PPPUAHwgAAAAAAL8a/4AAAAAAz5JOH/6H/ZMIfwhEAAEACAACAAAAAAAAAAEAAAc+/k4AQwjr/of+hwh/AAEAAAAAAAAAAAAAAAAAAAKiAAEAAAKpAVIAVACCAAUAAgAQAC8AWgAABHoGoQADAAIAAwTnArwABQAABZoFMwAAARsFmgUzAAAD0QBmAhIIBQILBwQCAgICAgSgAAKvUAB4+wAAAAAAAAAAMUFTQwAgACH7AgXT/lEBMwc+AbJgAACf39cAAAQ6BYEAAAAgAAIC7ABEAAAAAAKqAAACOQAAAqoAwQPLAIcEcwAjBHMAGwcdADMFxwBaAecAbQKqAGYCqgACAx0ABgSsAFYCOQCLAqoAUAI5AIsCOQAUBHMAUQRzAIEEcwBHBHMALwRzAB8EcwA/BHMASwRzAFgEcwBBBHMARwKqAMUCqgDDBKwAVgSsAFUErABWBOMAXgfNAHUFxwAzBccAiQXHAFQFxwCJBVYAiQTjAIkGOQBUBccAiQI5AIkEcwAfBccAiQTjAIkGqgCJBccAiQY5AFQFVgCJBjkAVAXHAIkFVgA7BOMAFwXHAHsFVgAOB40AAgVWABIFVgAjBOMAPQKqAHMCOQAVAqoAGQSsAC0Ec//sAqoAQgRzADwE4wCHBHMAUATjAFQEcwBQAqoAIwTjAFQE4wCPAjkAjwI5/+AEcwCPAjkAjwcdAIcE4wCHBOMAUATjAIcE4wBUAx0AhwRzAEgCqgAZBOMAfwRzAAgGOf/6BHMADgRzABAEAABEAx0AIQI9AJwDHQArBKwAUQKqAMIEcwAzBHMAFQRzADkEcwAIAj0AnARzADUCqgAQBeUAIAL2AC0EcwBcBKwAVAXlACAEa//vAzMAWgRkADECqgAzAqoALAKqAFcEnACGBHMARwI5AI0CqgBgAqoAUgLsAC0EcwBdBqwAXgasAF4GrABnBOMAcgXHADMFxwAzBccAMwXHADMFxwAzBccAMwgAAAQFxwBUBVYAiQVWAIkFVgCJBVYAiQI5/9gCOQBoAjn/qwI5/9cFxwAIBccAiQY5AFQGOQBUBjkAVAY5AFQGOQBUBKwAVgY5AFQFxwB7BccAewXHAHsFxwB7BVYAIwVWAIkE4wCPBHMANARzADQEcwA0BHMANARzADQEcwA0Bx0AQgRzAFAEcwBQBHMAUARzAFAEcwBQAjn/wAI5AHICOf+tAjn/2ATjAFAE4wCHBOMAUATjAFAE4wBQBOMAUATjAFAEZAAxBOMAAQTjAH8E4wB/BOMAfwTjAH8EcwAQBOMAjwRzABAFxwAzBHMAPAXHADMEcwA8BccAMwRzADwFxwBUBHMAUAXHAFQEcwBQBccAVARzAFAFxwBUBHMAUAXHAIkFwABUBccACATjAFQFVgCJBHMAUAVWAIkEcwBQBVYAiQRzAFAFVgCJBHMAUAVWAIkEcwBQBjkAVATjAFQGOQBUBOMAVAY5AFQE4wBUBjkAVATjAFQFxwCJBOMAjwXHAA4E4wAKAjn/mQI5/5kCOf/sAjn/7AI5/7wCOf+9AjkAWAI5AEUCOQCJAjkAkQZHAIkEcwCPBHMAHwI5/6YFxwCJBHMAjwRzAI8E4wCJAjkAagTjAIkCOQCPBOMAiQMVAI8E4wCJA9UAjwTjAAACOQASBccAiQTjAIcFxwCJBOMAhwXHAIkE4wCHBav/6gXJAIUE4wCHBjkAVATjAFAGOQBUBOMAUAY5AFQE4wBQCAAAVAeNAFAFxwCJAx0AhwXHAIkDHQCHBccAiQMdADgFVgA7BHMASAVWADsEcwBIBVYAOwRzAEgFVgA7BHMASATjABcCqgAZBOMAFwPVABkE4wAXAqoAGQXHAHsE4wB/BccAewTjAH8FxwB7BOMAfwXHAHsE4wB/BccAewTjAH8FxwB7BOMAfweNAAIGOf/6BVYAIwRzABAFVgAjBOMAPQQAAEQE4wA9BAAARATjAD0EAABEAjkAjgRzAKgFxwAzBHMAPAgAAAQHHQBCBjkAVATjAAEFVgA7BHMASATjABcCqgAZAqoAAAKqAAACqgAkAqr/xwKqAMgCqgAnAqoATAKq//ICqv+kAqoAuQO4AG4FxwAkAqoAxQbTAC4HPwAkA8oAJAaZ/+YHawCABrT/0AI5/6kFxwAzBccAiQTPAIkFwABTBVYAiQTjAD0FxwCJBjkAVAI5AIkFxwCJBVYADgaqAIkFxwCJBSYAVAY5AFQFxwCJBVYAiQTNAFoE4wAXBVYAIwaRAD8FVgASBnkAYAZqAFMCOf/XBVYAIwTrAFADnABNBOMAawI5AIkEqAB/BOsAUATiAI4EcwAIBNoAVgPMAE0DrwBCBOMAawRTAFoCOQCJBHYAjwRzAAkE5QCQBHMAAAOQAEIE4wBQBiAAKgTzAHkEKQBPBXkAUAOSABIEqAB/BbkAUASbAA0GBwCBBsIAUQI5/9kEqAB/BOMAUASoAH8GwgBRBVYAiQVaAIkHFQAXBIkAiQWxAFQFVgA7AjkAiQI1/9UEcwAfCMAACAiAAIkHAAAXBOIAiQXHAIgE+v/5BcAAiQXHADMFwACJBccAiQSJAIkFswASBVYAiQc7//oFAwAuBcAAiAXAAIgE4gCJBZ0ACAaqAIkFxwCJBjkAVAXAAIkFVgCJBccAVATjABcE+gABBtQARwVWABIF2ACJBZ8AbggKAIkIJwCJBvUAFgfVAIkFwACJBbEANghAAIkFwAAjBHMAPATxAF4E6wCPA1UAjwUUAA4EcwBQBaz/7wP6ADUE6wCOBOsAjgQBAI4FFQAVBesAjwTVAI8E4wBQBNUAjwTjAIcEcwBQA+sAOgRzABAHAABSBHMADgTrAI8EpQBTBqsAjwbAAI8F1QAmBtUAjwTrAI8EawA0BtUAjwSr//8EcwBQBHMAUATjAAoDVQCPBGsAUARzAEgCOQCPAkD/2gI5/+AHwAAVB0AAjwTjAAoEAQCOBOsAjgRzABAE1QCPBjkAVATjAFAD5QCJA5MAjweNAAIGOf/6B40AAgY5//oHjQACBjn/+gVWACMEcwAQAqoAUAKqAFAEcwA+CAAAAAgAAAAEa//sAjkAiwI5AIsCOQCKAjkAiwQAAJcEAACXBAAAlwRzAIoEcwCIAs0AQQgAAOEIAAApAesAVQPVAFUCqgBcAqoAXQTVAMECqv9+AVb+hwMrAGwEcwAHBHMAFQjAAJ4EcwAKBxUANgPpACkI6wCJCAAAfQYlAFUEzQBYBqwAcgasAFQGrABnBqwAowgAAaIEAAEQCAABogQAARAIAAGiBAABEAQAARAD9AA1BOUAKwaWAMwFtACGBKwAVQRkAAIFtABIB9UBmAXHARkCMf9/BGQAKwRkAB0EqwBkBGQAMQRkADEE1QCdBKwAZATVAiIE1QEFBav/9gUAAdgFqwKNBav/9gWrAo0Fq//2BasCjQWr//YFq//2Bav/9gWr//YFq//2BasB2QWrAo0FqwHZBasB2QWr//YFq//2Bav/9gWrAo0FqwHZBasB2QWr//YFq//2Bav/9gWrAo0FqwHZBasB2QWr//YFq//2Bav/9gWr//YFq//2Bav/9gWr//YFq//2Bav/9gWr//YFq//2Bav/9gWrAAAFqwAABasAAAWrAAAFqwLVBasAZwWrAAAF1QAABNUAewTVAAYC1gBtAtYAbQgAAAAH6wGeB+sBkQfrAZ4H6wGRA/QAAwTVAKcE1QCyBNUAKQTVACkC1gBzCCsBsQhrAdEHVQFGBgAB2gYAAVEEQAA7BUAAPATAAGYEFQBCBAAAxAYAARAGAAEQBOMAIwTjACMCqgCMAqoAjQKqAGcCqgAjAqoANQKqACsCqgAtAqr/vQHHAHEBxwBnAqoAVwBX/+X/5QAP/8//rv/7AAAAAAADAAAAAwAAABwAAQAAAAAE6AADAAEAAAAcAAQEzAAAAL4AgAAGAD4AfgF/AZIB/wIbAscCyQLdA34DigOMA6EDzgRfBHMEkR6FHvMgESAVIB4gIiAmIDAgMyA6IDwgPiBEIH8gpCCnIKwhBSETIRYhIiEmIS4hXiGVIagiAiIGIg8iEiIVIhoiHyIpIisiSCJhImUjAiMQIyElACUCJQwlECUUJRglHCUkJSwlNCU8JWwlgCWEJYgljCWTJaElrCWyJbolvCXEJcslzyXZJeYmPCZAJkImYCZjJmYmbPAC8AX7Av//AAAAIACgAZIB+gIYAsYCyQLYA34DhAOMA44DowQABHIEkB6AHvIgECATIBcgICAmIDAgMiA5IDwgPiBEIH8goyCnIKwhBSETIRYhIiEmIS4hWyGQIagiAiIGIg8iESIVIhkiHiIpIisiSCJgImQjAiMQIyAlACUCJQwlECUUJRglHCUkJSwlNCU8JVAlgCWEJYgljCWQJaAlqiWyJbolvCXEJcolzyXYJeYmOiZAJkImYCZjJmUmavAB8AX7Af///+MAAP+u/0f/L/6F/oT+dvyg/dD9z/3O/c39nP2K/W7jgOMU4fjh9+H24fXh8uHp4ejh4+Hi4eHh3OGi4X/hfeF54SHhFOES4QfhBOD94NHgoOCO4DXgMuAq4CngCwAA4B/gFuAV3/nf4t/g30TfN98o3UrdSd1A3T3dOt033TTdLd0m3R/dGN0F3PLc79zs3Onc5tza3NLczdzG3MXcvty53Lbcrtyi3E/cTNxL3C7cLNwr3CgSlBKSB5QAAQAAALwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAACIAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAwBiAGMAZABlAGYAZwBoAGkAagBrAGwAbQAQAG4AbwBwAHEAcgBzAHQAdQB2AHcAeAB5AHoAewB8AH0AfgB/AIAAgQCCAIMAhACFAIYAhwCIAIkAigCLAIwAjQCOAI8AkACRAJIAkwCUAJUAlgCXAJgAmQCaAJsAnACdAJ4AnwCgAKEAogCjAKQApQCmAKcAqACpAKoAqwCsAK0ArgCvALAAsQCyALMAtAC1ALYAtwC4ALkAugC7ALwAvQC+AL8AwADBAMIAwwDEAMUAxgDHAMgAyQDKAMsAzADNAM4AzwDQANEA0gDTANQA1QDWANcA2ADZANoA2wDcAN0A3gDfAOAA4QDiAOMA5ADlAOYA5wDoAOkA6gDrAOwA7QDuAO8A8ADxAPIA8wD0APUA9gD3APgA+QD6APsA/AD9AP4A/wEAAQEBAgEDAQQBBQEGAQcBCAEJAQoBCwEMAQ0BDgEPARABEQESARMBFAEVARYBFwEYARkBGgEbARwBHQEeAR8BIAEhASIBIwEkASUBJgEnASgBKQEqASsBLAEtAS4BLwEwATEBMgEzATQBNQE2ATcBOAE5AToBOwE8AT0BPgE/AHcCPAAGAgoAAAAAAQAAAQAAAAAAAAAAAAAAAAAAAAEAAgAAAAAAAAACAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEAAAAAAAMABAAFAAYABwAIAAkACgALAAwADQAOAA8AEAARABIAEwAUABUAFgAXABgAGQAaABsAHAAdAB4AHwAgACEAIgAjACQAJQAmACcAKAApACoAKwAsAC0ALgAvADAAMQAyADMANAA1ADYANwA4ADkAOgA7ADwAPQA+AD8AQABBAEIAQwBEAEUARgBHAEgASQBKAEsATABNAE4ATwBQAFEAUgBTAFQAVQBWAFcAWABZAFoAWwBcAF0AXgBfAGAAYQAAAIQAhQCHAIkAkQCWAJwAoQCgAKIApACjAKUApwCpAKgAqgCrAK0ArACuAK8AsQCzALIAtAC2ALUAugC5ALsAvAIVAHAAYwBkAGgCFwB2AJ8AbgBqAikAdABpAkIAhgCYAj0AcQJEAkUAZgB1AjcCOgI5AY0CQABrAHoBdgCmALgAfwBiAG0CPAFAAkECOABsAHsCGAADAIAAgwCVARIBEwIKAgsCEgITAg4CDwC3AoMAvwE4AiACJQIcAh0ClQKWAhYAdwIQAhQCGQCCAIoAgQCLAIgAjQCOAI8AjACTAJQAAACSAJoAmwCZAPEBSwFSAG8BTgFPAVAAeAFTAVEBTAAAQEVZWFVUU1JRUE9OTUxLSklIR0ZFRENCQUA/Pj08Ozo5ODc2NTEwLy4tLCgnJiUkIyIhHxgUERAPDg0LCgkIBwYFBAMCAQAsRSNGYCCwJmCwBCYjSEgtLEUjRiNhILAmYbAEJiNISC0sRSNGYLAgYSCwRmCwBCYjSEgtLEUjRiNhsCBgILAmYbAgYbAEJiNISC0sRSNGYLBAYSCwZmCwBCYjSEgtLEUjRiNhsEBgILAmYbBAYbAEJiNISC0sARAgPAA8LSwgRSMgsM1EIyC4AVpRWCMgsI1EI1kgsO1RWCMgsE1EI1kgsAQmUVgjILANRCNZISEtLCAgRRhoRCCwAWAgRbBGdmiKRWBELSwBsQsKQyNDZQotLACxCgtDI0MLLSwAsCgjcLEBKD4BsCgjcLECKEU6sQIACA0tLCBFsAMlRWFksFBRWEVEGyEhWS0sSbAOI0QtLCBFsABDYEQtLAGwBkOwB0NlCi0sIGmwQGGwAIsgsSzAioy4EABiYCsMZCNkYVxYsANhWS0sigNFioqHsBErsCkjRLApeuQYLSxFZbAsI0RFsCsjRC0sS1JYRUQbISFZLSxLUVhFRBshIVktLAGwBSUQIyCK9QCwAWAj7ewtLAGwBSUQIyCK9QCwAWEj7ewtLAGwBiUQ9QDt7C0sRiNGYIqKRiMgRopgimG4/4BiIyAQI4qxDAyKcEVgILAAUFiwAWG4/7qLG7BGjFmwEGBoATotLCBFsAMlRlJLsBNRW1iwAiVGIGhhsAMlsAMlPyMhOBshEVktLCBFsAMlRlBYsAIlRiBoYbADJbADJT8jITgbIRFZLSwAsAdDsAZDCy0sISEMZCNki7hAAGItLCGwgFFYDGQjZIu4IABiG7IAQC8rWbACYC0sIbDAUVgMZCNki7gVVWIbsgCALytZsAJgLSwMZCNki7hAAGJgIyEtLEtTWIqwBCVJZCNFabBAi2GwgGKwIGFqsA4jRCMQsA72GyEjihIRIDkvWS0sS1NYILADJUlkaSCwBSawBiVJZCNhsIBisCBharAOI0SwBCYQsA72ihCwDiNEsA72sA4jRLAO7RuKsAQmERIgOSMgOS8vWS0sRSNFYCNFYCNFYCN2aBiwgGIgLSywSCstLCBFsABUWLBARCBFsEBhRBshIVktLEWxMC9FI0VhYLABYGlELSxLUViwLyNwsBQjQhshIVktLEtRWCCwAyVFaVNYRBshIVkbISFZLSxFsBRDsABgY7ABYGlELSywL0VELSxFIyBFimBELSxFI0VgRC0sSyNRWLkAM//gsTQgG7MzADQAWURELSywFkNYsAMmRYpYZGawH2AbZLAgYGYgWBshsEBZsAFhWSNYZVmwKSNEIxCwKeAbISEhISFZLSywAkNUWEtTI0tRWlg4GyEhWRshISEhWS0ssBZDWLAEJUVksCBgZiBYGyGwQFmwAWEjWBtlWbApI0SwBSWwCCUIIFgCGwNZsAQlELAFJSBGsAQlI0I8sAQlsAclCLAHJRCwBiUgRrAEJbABYCNCPCBYARsAWbAEJRCwBSWwKeCwKSBFZUSwByUQsAYlsCngsAUlsAglCCBYAhsDWbAFJbADJUNIsAQlsAclCLAGJbADJbABYENIGyFZISEhISEhIS0sArAEJSAgRrAEJSNCsAUlCLADJUVIISEhIS0sArADJSCwBCUIsAIlQ0ghISEtLEUjIEUYILAAUCBYI2UjWSNoILBAUFghsEBZI1hlWYpgRC0sS1MjS1FaWCBFimBEGyEhWS0sS1RYIEWKYEQbISFZLSxLUyNLUVpYOBshIVktLLAAIUtUWDgbISFZLSywAkNUWLBGKxshISEhWS0ssAJDVFiwRysbISEhWS0ssAJDVFiwSCsbISEhIVktLLACQ1RYsEkrGyEhIVktLCCKCCNLU4pLUVpYIzgbISFZLSwAsAIlSbAAU1ggsEA4ERshWS0sAUYjRmAjRmEjIBAgRophuP+AYoqxQECKcEVgaDotLCCKI0lkiiNTWDwbIVktLEtSWH0belktLLASAEsBS1RCLSyxAgBCsSMBiFGxQAGIU1pYuRAAACCIVFiyAgECQ2BCWbEkAYhRWLkgAABAiFRYsgICAkNgQrEkAYhUWLICIAJDYEIASwFLUliyAggCQ2BCWRu5QAAAgIhUWLICBAJDYEJZuUAAAIBjuAEAiFRYsgIIAkNgQlm5QAABAGO4AgCIVFiyAhACQ2BCWblAAAIAY7gEAIhUWLICQAJDYEJZWVlZWS0sRRhoI0tRWCMgRSBksEBQWHxZaIpgWUQtLLAAFrACJbACJQGwASM+ALACIz6xAQIGDLAKI2VCsAsjQgGwASM/ALACIz+xAQIGDLAGI2VCsAcjQrABFgEtLHqKEEUj9RgtAAAAvwBQAQcAAQAvAQcAAQCvAQRARwHQ/QG//QEQ/QFv+wFA+wGA9ZD1oPUD8fA1Hy/wn/ACX+8BL+9f72/vn+/f7wXm5CAf5eQ9H+LgJx/h4D0f3z3dVd49A1XduAEesjwfL0ELAR4AAQAQAR4AIAEeAEABHgAD/8ABHkAoGRxG3AP/HwDbAdoEPB/U0hwf09ImH2DRkNHA0QNg0ZDRsNHA0eDRBbj/wLPRGR1GuP/AtNEKDUYPuAEWQA8Bv74mH0C7KUFGQLsiJ0a4ASFAI7Y9HwC4Abi3Ch8AtwEAtyC3QLdgt3C3BUC3YLeQt9C38LcFuAEgQA1IPR8AtWC1AqC10LUCuP/AQA61Cw5GD7JfsgKxAzwfL0ELARkAPwEZAE8BGQADAI8BGQABAEABGUAoJilGH68vrz+vn68ED68BQK8OFkYArXCtgK0D4K3wrQKrqjUfqlAmH7kBGwEasjwfALgBGrYBD6kBD6gBvAEXARMAPAAfARVAh1A8H56bJx+dmycfnJsnH4CbAZhGKB+fl6+XApZGNR8PlB+UApOQJh+SkSYfj4wLH46MJh8PjR+NAl+Nb41/jf+NBECNExdGD4wBQIwLD0YPiR+JAoaFDx9fhQE2gkaCAnZQJh91UCYfdFAmH3NQJh8pcAEbcAEDcAH0cAHWcOZwAmhwAVlwAbj/8EB0cAoNRm9uSB9uRjIfGgEYVRkzGFUHMwNVBgP/H2FQJh9gXzIfX1AmH15aSB9cRicfW1p4H1pGMR8TMhJVBQEDVQQyA1VvAwEPAz8DAl9TAUBTKCxGQFMeIkZAUxMYRlJRKB9RTxwfUE8cHxlPKU8CWU9pTwK4ARJAKUYlH0lGGR9IRiEfR0Y1H/hGAZhGARYyFVURAQ9VEDIPVQIBAFUBAP8fuAERshsJH7gBEEA9GwkfEBtAGwIQGyAbMBtwGwQfDz8PXw9/DwQPDy8PTw9vD48P3w//Dwc/D18Pfw/vDwRvAAFfAAGAFgEFAbgBkLFUUysrS7gH/1JLsAdQW7ABiLAlU7ABiLBAUVqwBoiwAFVaW1ixAQGOWYWNjQBCHUuwMlNYsGAdWUuwZFNYsEAdWUuwgFNYsBAdsRYAQllzdHN0dXN0KysrKysrKwFzdCsrKysAc3QrKysrKytzc3UrKysBKysrACsrKysrKysrASsrK3Nzc3N0dHQAKysrKwFzcytzACtzK3R1KysrK3MBK3MrAHMrKysrK3NzcysBKysAc3Qrc3Qrc3QrcwErc3QrAHN0dSt0KysrASsAcysrc3QBKysAK3MrK3N1KysrASsrACsrc3QBcysAc3Nzc3NzAXNzcxgAAAAFzAXMAH0FgQAVAHkFgQAVAAAAAAAAAAAAAAAAAAAEOgAUAHcAAP/sAAAAAP/sAAAAAP/sAAD+VwAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAgAAAAAAAEZASUA9QDrAAAAAAAAAAAAAADBANMAugCwAM8AAAAAAAAAAAAAAAABJwEpAQYAAAESAOQA9ADGAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAARkBHwFMAAAAAADfANEAxQC1AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAECAKkB/QDYARkAgAC3Af0AAAAAAT8A2wFdASUAqgCAAHUAjQH8AXkBIQCgARAAAAAAATEBGQEOAQQAAAAAAAAAAAAAAAAAAAAAAAABPQH/AOABBgCUAOAAlAFEAOAFcwMZAAAA2ALFAJwDgQLNAMsA9ABOAo0AAAD/ANcAzAEwAUUAcwC0AKYAAAAAAHMAgACNAAAAAAAAAAAAAAAAAwAAogCYAIMAjQAAAAAAAAAABa7+vAWBArYAEf/2ALYAvADGAAAAfwCKAGAAAAAAAAAAAADwAe4BkAAAAhkBCAEVAAAAAAAAAL4AAAAAAAAAAAdIA2oCtgIC/ZMAAACRAGcAkQBhAdkAAAKNA0EAAAAAAAAAAAAAAAAAAACq/m/+aAEFAJMAmADiAVEAjwC+AK7+uf6kAF4ArwLVAFUA8gCmAEQFEQGpAAAAAAAsACwALAAsAUYBeAIqAzIFlAZwBpoG1gcaB14HoAfMB+AH/AgkCHYItgkECZIJ+gp6CvoLMAvUDFoNMA4aDmIOmg7iD0AQSBHkElgSyhMkE2QTmhQYFFgUmhTaFUoVahbmF0QXwBgUGKgZEhmgGswbHBuSHTgdoB6MHtwfBB8qH1Ifih+gH8ogbiDiITAhoCIEIloi5iNKI4YkBiRqJJolQCWmJe4mbCbaJzYn1igmKIoorikEKYApuCn2KmIqiCr0K0gsGCx0LQYtgi4oLlwvQi+GMEAw4jFCMXAyIDI2Mpgy8jNKM8wz8jRSNJw0tjVENYQ16DZGNmQ2ejaYNwA3GDcwN0g3YDd6N5I4CjgeODY4TjhmOIA4mDiuOMY43jlQOWg5gDmYObA5yDniOkI7CjsiOzo7UjtsO4Q71DxsPIQ8nDy0PMw85j0APdI95j3+PhY+Lj5IPmA+dj6MPqQ/SD9gP3g/kD+oP8A/2kAcQKhAtEDAQMxA2EDkQVZBYkF6QZJBqkHCQdZB7EIEQhxCNEJMQmRCeEKQQqhCwELWQt5DckOKQ6JDukPSQ+pD/kQURC5ERkReRHZEjkSmRL5E1kTqRP5FGEUwRUhFpEYkRjpGUEZoRn5GlEaqRr5G0kbqRxZHMEdSR2pILkhGSFpIuEjQSOZI+kkMSSJJOElMSWRJokn4ShBKKEo8SlBKaEqASrBLKkuoS8BL2EvwTAhMIkw8TMJNVE1sTYRNmE2sTcRN3E30TgxOJE48TlBOZE58TpROoE6sTsRO3FAgUIRQnFCoUMBQzFDkUPBRClEWUTBRPFFUUWBReFGEUZxRqFHCUdpR8lIKUh5SNlJOUp5S9FMgU05TZlN+U5ZTrlO6U8ZT0lPeVDBUglS4VTZVTlWuVh5WwFb4VyRXdFqyWrpa3lsCWy5bXluSW8Jb2FvgW+hcDFxiXGpcclx6XQZdDl0WXYxdlF2cXd5d5l4OXhZeWF5gXmhgLmA2YgZikGKoYsJi2mXiZfpmEGYqZq5nPGg2aMJpRGnYakBqomr4a1ZsZmzkbjZu8m76b3Jv1nBScMBxLHGAcuRzenTwdoZ2oHa6dtJ26ncCdwp4Nni6fBh8mHygfKh9wH3Ifk5+qn78fxR/IH84gEiAUICogLCA0oEmgS6C+IOOg+qEAoRehLSEvITEhMyE8oT6hQKFCoV+hviHAIdEh4qI3IpwirqLEItii+CMYIzIjNCNRo26jeiOUo5aj6CQLJCEkJyQ+JFSknCStJK8kvCS+JMAlJKUmpaMlpSWzpcYmJCaDJpemsqbIJuIm/acWJxknH6dIp06naCdqJ3on7afvqBUoL6hRKFcoWihdKLqozajeKOmo96j9qQCpBqkJqRApEykZKRwpIykqKS8pNCk5KTwpSylXqWapcqmKKaApu6nJqd+p7yn/KqOqq6qwqr2qyqrQKtWq3irxqwerM6vGq/OsLCxOrHysoCzDLN0s5aztrPWs/60LLRatIi0trT+tUa1lrYktqC2xrcot0C3qrhIuGC4lrj2uZa6GLpUurK7Drs8u2K7mLvWu+68CLwqvEy8bryQvLa83L0CvSi9Wr2Avaq92L4IvkK+cL6gvtq/CL84v3K/oL/QwArAPsB0wLjA7MEkwWrBoMHUwhrCUMKEwszDFMNew7rD0sPqxALEGsQyxkrIJsnmyfTKFMowyljKZsp0yoLKkMqeyujLOstsy57L8MwyzOLNYs4SzozPJM+E0ArQXtCY0OTRGtFa0czSMtJ80pzSyNMc05DTwtRW1KrU1NT41RrVOtWA1bbV3tY61mrWtAACAEQAAAJkBVUAAwAHAC6xAQAvPLIHBCLtMrEGBdw8sgMCIu0yALEDAC88sgUEIu0ysgcGI/w8sgECIu0yMxEhESUhESFEAiD+JAGY/mgFVfqrRATNAAAAAgDBAAAB5wWBAAMABwIGQFsDAgeWBgQWBAILBAQJCJkJqQkCVglmCQIZCQGGCZYJxgnWCfYJBTkJSQlZCQMGCQHLmQnJCQJGCXYJhgkDxgnWCeYJAxkJSQmZCakJBAQJAfQJAbYJ1gnmCQMJuP+AQBOhpUhGCVYJAjQJASYJAQIJAZsJuP/AQAuXmkjECdQJ5AkDCbj/QLaPk0hkCQEJuP9AQC6JjUgECQH0CQHgCQHCCdIJArAJAYIJkgmiCQNUCWQJdAkDRgkBIgkyCQIWCQEJuP+AQElweEhyCQFECVQJZAkDMgkBFAkkCQICCQFo5An0CQLSCQGmCbYJxgkDcgmCCZIJA0QJVAlkCQM2CQEgCQEUCQEGCQH2CQHiCQEJuP+AQChQVUg2CVYJZgl2CQQiCQEBAAkQCQLwCQHUCeQJAsAJAZQJpAm0CQMJuP+AQBg7P0gECRQJJAkDOOQJ9AkCsAnACdAJAwm4/8BALSwxSCAJARQJAQAJAfAJAZQJxAnUCeQJBGAJcAkCRAlUCXQJhAmUCbQJxAkHCbj/wEASFxxIEAkBAgAJAQcBAQIDBZ0EAC/tPzkvAV5dX10rXXFxcXJycitycl5dK11dXV1xX3FxK3FxcnJycnJycnJyXl1dXV1dK3FxcXFxcXFxcXIrcityK15dXV1dK11dcXFxcnJeXV1dcXFxERI5L15d7TMyMTABIwMhAREhEQHH5iABJv7aASABqgPX+n8BDv7yAAAAAgCHA4IDRAWBAAMABwA2QCMCmI8DAS8DnwMCAAMBAweYzwYBAAYgBjAGQAYEBgQAqQYCAwA/M+0yAS9dce0vXV1x7TEwASMDIQEjAyEDJ9sbARP+OdsbAREDggH//gEB/wAAAAIAIwAABFIFcwAbAB8A8rUaIAkATRC4/8CzCgBNDLj/4EAmCQoATAQBABkYBRgWHx4HBhcGCB0cFRQJFBIPDgsKEwoFAVIXBhe4ARRADBgFFBgYBRMBUgkUCbgBFEATChMUChMJChQGFAYKGwMYIRAMCrj/wEAyCg1ICggEDK4NHQENHAAQrhEZFREPDa8NAs8N/w0CDxFPEa8RA88RAQ0RDREFFxOxCgUALzM/MxI5OS8vXXFdcREzMxDtMjIRMzMQ7TIyAS8rMzMQzDIyETk5Ly8QAMGHBSuHK8SHGBArhyvEMTAQh8DAwMAQh8DAwMAQh8DAwMAQh8DAwMABKysrAQMzFSMDIxMhAyMTIzUzEyM1MxMzAyETMwMzFSEDIRMDjUXX9lKcUP7NUJlPm7xGz+5UmVIBM1ScVKT9b0gBNUYDXv60lf6DAX3+gwF9lQFMlAGB/n8Bgf5/lP60AUwAAAAAAwAb/2gEVgXwADUAQABJATW5AC3/wLMLD0guuP/AQA4LD0gUQAsPSBNACw9INLj/0EAJCgBNGiAKAE0nuP/oQAkJAE0UQAkATTK4//i0CQoATAK4/+hAGgkKAEweCAkKAEwtIzYiIg0ARwYHEwcqbik7uP/4tQwPSDtuHLj/wEARGRxIAAcBHAcpKQccAw1BbgC4/8BAWyY1SABLDm6vDb8NAg1AFhxIDUAOEUgNRxN0CAAOEA4wDkAOgA6QDgYODgUIFEYuQC02CAwPSDZ1IR0qAQsqASoqJEZAIcAhAWAIcAiACAOgCLAIAgghCCEGIgYALy8SOTkvL11xXRI5OTIyL11dEO0rMhEzETMRMzMvXRDtMgEvKytd7RDeK+0SFzkvLy9dK+0rEO0RMxDNMhESOS8zzTIxMCsrACsBKysrKysrKysBFA4CBxUjNS4DJyUeAxcRLgEjLgM1ND4CNzUzFR4DFwUuAScRFjIXHgMBDgMVFB4CFwE0LgInET4BBFY4dbZ+bXKpd0kSAQAIHzZTPQMYBE6WdUhCd6VibWuWaEAV/vgPV1AFCwZWpYFP/bI1RywSHDJEKAFKIjxRLmpzAZxVi2U7Ba+sBDZijVsvME86JQYBhwIFEjVbi2hbg1YsBIaGBDBXf1QnV18L/qACAhQ2XJECnwQcKzceKzckGQ3+OjE9JhkN/pEHVgAABQAz//AG5wWRABMAFwArAD8AUwPVuQAb/+hAEQkKAEwpGAkKAEwlGAkKAEwfuP/otAkKAEwSuP/oQBEJCgBMDBgJCgBMCBgJCgBMArj/6EAQCQoATAkWARYXBhQBAxQVFbj/8EA0FxDnF/cXAgcXAQgVAQoXFRcVJwA2tAgKAQq1LLQYACgAAgBAFBlIAFVAtAcdAQ0dtUq0J7j/wED/FBlIJ0AQE0gn4lUB0VUBwlUBs1UBpFUBlVUBclWCVQJhVQFQVQFBVQEyVQETVSNVAgRVAfFVAdJV4lUCs1XDVQKiVQGTVQGEVQF1VQFmVQFBVVFVAjJVASNVARRVAQNVAcfjVfNVAtRVAbFVwVUColUBg1WTVQJ0VQFjVQFUVQFFVQE2VQEhVQESVQEDVQH0VQHVVeVVAsNVAbRVAaVVAZFVAYJVAXNVAWJVAVNVAURVATVVASZVAQVVFVUC8VUB4lUB01UBxFUBtVUBpFUBlVUBhlUBdVUBYVUBQlVSVQIzVQEkVQEVVQEGVQGX91UB5lUB1FUBwVUBslUBo1UBQP+EVZRVAnVVAWZVAUdVV1UCMlUBIVUBElUBA1UB9FUB5VUB1lUBx1UBtlUBp1UBlFUBg1UBVFVkVXRVA0VVASZVNlUCF1UB9FUB41UBANBVAcJVAaRVtFUCklUBhFUBdlUBYFUBUlUBMFVAVQIiVQEEVRRVAmfWVeZV9lUDwFUBslUBoFUBklUBhFUBclUBZFUBVlUBElUiVTJVAwRVAeJV8lUC1FUBtlXGVQKSVQGEVQFmVXZVAlBVAUJVATRVASZVAQJVAfJVAeRVAcZV1lUCpFW0VQKGVZZVAmJVAVRVASZVNlVGVQMUVQEGVQE3wlXSVQKkVbRVApZVAXlVAWa1VQFJVQFVuP+AQFsnKkj2VQG5VdlVAqJVAYRVlFUCZlV2VQI5VQEgVQESVQEBAFUB4FXwVQLUVQGrVbtVAp9VAVBVYFVwVQNEVQEbVQEPVQEHAk+2IrdFthgHFgYxtg+3O7YFGRUYAD8/7fTtPz/t9O0BX15dXV1dXV1dXXFfcXFxcXFxcXErcnJycnJyXl1dXV1dXV1dXV1xcXFxcXFxcXFxcXJycnJycnJycnJyXl1dXV1dXV1dXV1dX11dcXFxcXFxcXFxcXFxcnJycnJycnJycnJycnJeXV1dXV1dXV1dXV1dXV1dcXFxcXFxcXFxcXFxcXFycnJycnJycnJycnJyXl1dXV1dXV1dXV1dXV1xcXFxcXFxcXFxcXFxLysr7fReXe0Q3itd7fRd7RESOTkvL15dXXE4OBEzX10RM10xMCsrKysrKysrARQOAiMiLgI1ND4CMzIeAgEjATMlMh4CFRQOAiMiLgI1ND4CATQuAiMiDgIVFB4CMzI+AgE0LgIjIg4CFRQeAjMyPgIG5zhggUlLgV83N2CDTEiAXzf7Qc4DmNH71UiAYDg4YYJKSYFfNzZggwTEESIyIiU1IhEQIzQkITMjEvwPESIyIiU2IhERIzQkIjMjEQGwfaxpLi5prH2ErWcpKWet/cwFgRApZq2EfaxqLi5prH6ErWYp/B9XckMbG0RyVlRvRBwcQ3ACdVZxQxscQ3FVVHBEHRxEcQADAFr/7AWHBYkAOABGAFQAxUAfLhgJCgBMRygJCgBMSRgJCgBMGxgJCgBMBigJCgBMELj/6EAtCQoATAoYCQoATD9JCDlJEh1JHi8aRxdCSgUHCCESHh5ACw5ILxJPEgIwCAEIuP/AQA4OGEgIEh4eEggDACdWTbgBEkAjMAABAEoXBUIEDSRSTzQvRyEaBDRfHW8dAh0dDSo0FjxSDQQAP+0/MxI5L10SFzkQ7TIRFzkBL13tEM4RFzkvLy8rXV0rERI5ERc5EO0Q7RDtMTArKysrKysrEzQ+AjcuATU0PgIzMh4CFRQOAgceARc+ATcXDgEHHgEzMjY3FQYjIi4CJw4DIyIuAgE0JiMiBhUUFhc+AwMuAScOARUUHgIzMjZaM1p8SSAqKFqQZ1GFYDVCbY5LM3pHOEwa0SJeQS1aKyA7GjdMM15USB0hUV9tPX64djkDDExBTVEfFzNaQiZSTYo5U1kfPFs8QWkBgU+AaFMiQZRCQnZZNCdMbkhJcVtLI1qnT1WzY0Z1zmEmIwgIyxYUISwYGS8kFT5slAM0OUhWRzBkLRYtNT78v1a8ZydyUS5QOyIwAAEAbQOCAX0FgQADADZADQOYgAKQAqACA5ACAQK4/8CzHB9IArj/wEALCw5IAgIEBQCpAgMAP+0REgE5LysrXXHtMTABIwMhAWLbGgEQA4IB/wAAAAEAZv5XAqgFzAAVAC5AEADxFQrxYAsBcAsBCwsQ8QW4/8C3Cg1IBQoAABsAPz8BLyvtMy9dce3U7TEwAS4DNTQ+AjchDgMVFB4CFwGPTXBJIyNJcE0BGVBySSIiSXJQ/ldv3Oj7jo/559tvdOLo9YeI9ejhdQAAAAEAAv5XAkQFzAAVAD9AKRXxAAvxbwoBfwoBCgoQ8WAFkAUCTwUB7wUBMAWgBQIPBR8FAgUKAAAbAD8/AS9dXV1xce0yL11x7dTtMTATPgM1NC4CJyEeAxUUDgIHAlBySSIiSXJQARlNcEkjI0lwTf5XdeHo9YiH9ejidG/b5/mPjvvo3G8AAAABAAYChwMbBYEADgBLQCsICwQBAQMOBg0JCwcCCgACEAICAgQIAwkCCgELCwoJBggFDQcABQEFBQ0DAD8zL10zEhc5ETMRMxEzETMBL10vEhc5ETMRMzEwATcXBxcHJwcnNyc3FwMzAezrRPq6uJKVur76RO8S1wRvaMU91Xn8/HvTPcVoARIAAQBWAKEEWQSxAAsAUUAsCw4BBAIODwQfBAISAwQJAapABgICDA0CDgQHBQ4wBwGQB6AHAgcABK0JBbIAPzPtMsZdcSsAGBBN5hESATkvMxrtMsZfXl0rARgQTeYxMAERIxEhNSERMxEhFQLH4v5xAY/iAZICOf5oAZjgAZj+aOAAAAAAAQCL/sMBsAExAA4AIkASBQYMC5cAliAMMAwCDA2bBqgMAC/m7QEvXf3tEMYyMTAlFA4CByM+AzUjESEBsA8cKBm5HTAkFIEBIUJDbl1OIyNOUlIoATEAAAEAUAGZAlgCjQADAA+1AgAAugG8AD/tAS8vMTATNSEVUAIIAZn09AABAIsAAAGsATEAAwAcQA4DliAAMAACAAAFBAGbAAAv7RESATkvXe0xMDMRIRGLASEBMf7PAAAAAAEAFP/XAiUFzAADADC5AAP/8EASCgBNAQgJCgBMAQIQEAIBAgMAuP/wswABAAAALz8BLzgyL104MzEwKysXATMBFAEj7v7iKQX1+gsAAAAAAgBR/+wEHwWWABMAJwAmQBUUbs8AAQApHm5ACgEKGXMPByNzBRkAP+0/7QEvXe0Q3nHtMTABFAIOASMiLgECNTQSPgEzMh4BEgU0LgIjIg4CFRQeAjMyPgIEH0qDs2pqsoBIR4K1bmexgUn+5hYwTTc7UDEVFjBOOTdOMhcCwcr+66tLSqsBFcvVARemQ0Om/unVlcNzLi90w5ORwnUwMHXCAAABAIEAAAQ6BYEACgBTQB8kBTQFRAUDKwM7A0sDAwkJCG4CBA8BbwHPAQMBAQYCuP/AQBEKDUgCAgsMBQQDBgYIAXQAGAA/7TI/M80yERIBOS8rMzMvXTMQ7TIvMTAAXV0zNSERBTUlIREhFYEBXf6uAWEBCgFD0QPB093l+1DRAAEARwAABCEFlgAiADdAHQhvGRkhJA5uDw8gcF8AAQAIABQODgtzFAcgcwAYAD/tP+0zLxESOQEvXe0zL+0QzjIv7TEwMzU+BTU0JiMiBgclPgMzMh4CFRQOBAchFUcwipeVd0peW1pfDv7lCj5zrXhysHg+TnqVjHMcAo7DaamNeXFyQF5aYWEQU5JuPzVmk15joId2cHJB5wAAAAEAL//pBCkFlgA7AHVASyZuJzcaIG8xJxoxMRonAwoTbwA9C28KQA4VSAo2GXMaGhAsTyafJgImJiNzLAcQcwUgC2ALcAuwC8ALBTALQAuAC5AL0AsFCwsFGQA/My9dcRDtP+0zL10REjkv7TkBLyvtEN7tEhc5Ly8vEO0SORDtMTABFA4CIyIuAiclHgMzMjY1NC4CKwE1MzI+AjU0JiMiBgclPgMzMh4CFRQOAgcVHgMEKT9+u3yKvXk9CQEeBiE4UTdlcDVRXipiXCpXRixhXVdrCP7nDFWBqF58snI2JElyTleAUigBh2CZbDlGc5JLGS1LNh1kZz9MKQ7jECpLOldjYFgUY5JgLzxmiE0+a1U9DwQKO1hvAAAAAgAfAAAEaAWBAAoAFwB2QDoWPwVvBQIPBR8FPwVPBW8FjwWfBa8FzwXfBf8FCz8FTwVvBf8FBAVAEhZIBQUKCAFuFwaAAgGQAgECuP/AQBQKD0gCAhgZAAR0CAUWFgEQBgYBGAA/PzMSOS8zM+0yERIBOS8rXXEzM+0yMjMvK11xcjMxMAERIREhNQEhETMVATQ+AjcOAwcBIQOs/vT9fwJTATq8/jgBAwMCBRYbHQv+uQGcAR/+4QEf0wOP/G/RAp4RNzo1DwspLy4R/g8AAAEAP//sBDoFgQAoAIK5ACH/4LUKAE0gISG4/+BADxAZSB0bIQMcHxwfChNvALj/wEA0JjVIACoLbl8KbwoCChwcGHOPJN8kAu8kASQkECB0HQYQcwU/C48L3wsD7wsBQAsBCwsFGQA/My9dXXEQ7T/tEjkvXXHtMy8BL13tEN4r7RI5OS8vFzMrETMxMAArARQOAiMiLgInJR4DMzI2NTQuAiMiBgchEyEVIQM+ATMyHgIEOkOEw4B2sHlFDQEZCB00TDZpfR85UzVGWh/+7jEDT/2wFyqAVWikcjwB1Wqzg0k5ZYhOFyE+MB2GfjhaQCI1JgMZ0f6cJTVEeqsAAAACAEv/7AQpBZYAHgAwAGm5ABX/+EALCgBNEW4QEAgfbgC4/8BAMSYpSAAyFylv3wjvCP8IAwgkdBcQGgHfGu8aAlAaYBoCGhouFHMLUBEBERELBy5zBRkAP+0/My9dEO0SOS9dXXEz7QEvce0yEN4r7RI5L+0xMCsBFA4CIyIAERAAMzIeAhcFLgEjIgYVPgEzMh4CBTQuAiMiDgIVFB4CMzI2BCk8d7J1+f71AQ/8VIpsTBf+9xRaPHGBLaBlXZdrOv7mGjVOMyVKOiQeN04xX2oBzWqxf0cBXQFXAXkBfSNOe1glSkHi5ktQPXOmcDlbQCMYNVI6PGhNK4cAAAAAAQBYAAAEGQWBAA4ALkAaChgKAE0FbwYGDAsAEDAMQAwCDAAMcw0GBRgAPz/tMgEvXRDOMhE5L+0xMCsBBgoCFSE0GgI3ITUhBBlfqX5J/ttPiLRk/UQDwQSilv7m/uP+06inAS0BHgEXkecAAwBB/+wENAWWACkAPQBRAGVAGA8VPm8ANG8VJEgqbx9fH28fAhUfFR8KALj/wEAhJi9IAFNIb18KbwoCCkAmL0gKJA9DdTk5TS91GgdNdQUZAD/tP+0SOS/tOTkBLytd7RDOKxE5OS8vcRDtEjkQ7RDtETkxMAEUDgIjIi4CNTQ+Ajc1LgM1ND4CMzIeAhUUDgIHFR4DATQuAiMiDgIVFB4CMzI+AhM0LgIjIg4CFRQeAjMyPgIENDx8voOCv308MFBoNzteQiM9dq9ze7N0OCNCXzw+a04s/rwSKkc2NEYqEg8oSDk8SSYMIRMxVkI8UTEVFTNUPz9SMBMBjVuZbz4+b5haTXdWMwkEDTxUZzhUimI1N2OKUzdnVDoMBAo1VXcCOCpHMx0dM0cqJUg5JCQ6SP24K1A9JSU+US01WD8iI0BZAAAAAAIAR//sBCcFlgAkADgAYkA+DggKAE0RJW8ACW4ICBvQAOAA8AADADovb18bARtAJilIGzR0EW8WAQ8WHxYCFhYMKnMgBwxzAwAJAQkJAxkAPzMvcRDtP+0SOS9dcTPtAS8rXe0QznEROS/tEO0yMTArARAAIyIuAiclHgEzMj4CNw4DIyIuAjU0PgIzMh4BEiU0LgIjIg4CFRQeAjMyPgIEJ/7u/FuRbEsWAQgUW0U5WkAjARRCU14wXJZqOUN+t3R6u35B/tcbNk4zL0o0GxoyTDEnSzskAtf+if6MJlB+VyVLSDZuqXMnPCgVQXqtbXCweT9Trf73DzxpTSwjQl47N19FJxw4VQAAAAACAMUAAAHlBAoAAwAHAX9A/wMHlgAABBAEAgsEUAlgCQIPCR8JAsAJ0AngCQNPCV8JAgAJMAkCzt8J7wn/CQOgCbAJwAkDPwlvCQIQCSAJAuAJAZ8JrwkCUAlgCYAJAw8JHwkC7wkBwAnQCQJPCV8JAgAJEAkwCQOb3wnvCf8JA6AJsAnACQM/CW8JAhAJIAkC4AkBjwmfCa8JA1AJYAkCCUB2eUjACdAJAk8JXwmPCQMACTAJAmivCb8JzwkDcAmACZAJAw8JPwkC/wkB4AkBXwlvCX8JAyAJMAkCvwnfCe8JA5AJoAkCHwkvCQIACQE44AnwCQIJQC4xSFAJYAkCHwkB3wnvCQKQCcAJAj8JT0A1CV8JAwAJEAkgCQOfCb8JzwkDQAlQCXAJgAkEDwkBBwCcPwFfAX8BnwG/AQUBQBYiSAEFnAQAL+0vK13tAV5dXV1xcXFxcnIrcl5dXV1dcXFxcXJycl5dXV0rcXFxcnJycl5dXV1dcXFxcXJycnJeXV1dcXEvXl3E/cQxMBMRIREBESERxQEg/uABIALwARr+5v0QARn+5wAAAAIAw/7DAecECgADABIBjkD/ApYBCQoQD5cElgEAEBAQAgsQUBRgFAIPFB8UAsAU0BTgFANPFF8UAgAUMBQCzt8U7xT/FAOgFLAUwBQDPxRvFAIQFCAUAuAUAZ8UrxQCUBRgFIAUAw8UHxQC7xQBwBTQFAJPFF8UAgAUEBQwFAOb3xTvFP8UA6AUsBTAFAM/FG8UAhAUIBQC4BQBjxSfFK8UA1AUYBQCFEB2eUjAFNAUAk8UXxSPFAMAFDAUAmivFL8UzxQDcBSAFJAUAw8UPxQC/xQB4BQBXxRvFH8UAyAUMBQCvxTfFO8UA5AUoBQCHxQvFAIAFAE44BTwFAIUQC4xSFAUYBQCHxQB3xTvFAKQQD4UwBQCPxRPFF8UAwAUEBQgFAOfFL8UzxQDQBRQFHAUgBQEDxQBBwCcPwFfAX8BnwG/AQUBQBYiSAERnAqoEAAv5u0vK13tAV5dXV1xcXFxcnIrcl5dXV1dcXFxcXJycl5dXV0rcXFxcnJycl5dXV1dcXFxcXJycnJeXV1dcXEvXl3E/e0QxjIQ7TEwExEhGQEUDgIHIz4DNSMRIccBIA8cKBm4HDEkFIEBIALwARr+5v1SQ25dTiMjTlJSKAEZAAAAAAEAVgB9BFkEzQAGAGhAOAABUgUEBbAGABQGAAUGAQIBUgMEAQQDsAIBFAIBAwIGCAQAAQAEBAIFPwYBBgNfAgEgAgEPAgECAC9dXV0zL10zEjk9LzMzARgvMxDe1MGHBCsQAcGHBCsQxBABwYcEGCuHK8QxMBMRARUJARVWBAP8vwNBAgQBQgGH5P67/rzjAAIAVQEjBFgEKQADAAcASEAzBwIJBEABAQEFrd8EAQ8EHwQ/BE8EjwQFBEAUGUgEAK0wAXABAiABQAFgAXABoAHAAQYBAC9dce0vK11x7QEvXTMQzjIxMBM1IRUBNSEVVQQD+/0EAwNK39/92d3dAAABAFYAfQRZBM0ABgBoQDgGAVIBAgGwAAYUAAYBAAUEAVIDAgUCA7AEBRQEBQMEAgYIBAAGBQICA18EASAEAQ8EAQQBPwABAAAvXTIvXV1dMzk9LzMzARgvxBDOMhDBhwQrEAHBhwQrEMQQAcGHBBgrhyvEMTA3NQkBNQERVgNA/MAEA33jAUQBReT+ef6+AAACAF4AAARtBZYAIwAnAEJAHwknlgokJBoRlgApGZYgGjAaAhoRHwoKHyWdJBUZGRS4ARWxHwQAP+0zLz/tETkvEjkBL13tEN7tETkvM+0yMTABFA4GByE+BTU0JiMiDgIHJT4DMzIeAgERIREEbSM6Sk5LPCYC/vUFP1pmVzlzajNWQSoG/uMMS4K9fXi8g0X9SQEhBAJCZE8/ODY9STBVeVpHSlc8WGYfOFAwDFmcdEQ4aZb7oQEO/vIAAAIAdf68B1YFrgBfAHgA0EAXLBgKAE0HGAkATQgoCQoATAgoCQoATCO4/+izCQBNcrj/6EAhCQBNFRgJCgBMSEgKAGzSGCMn1ApgIgoYChgKVC/SAHo7uP/otgkKAEw70lS4/8BAOAkMSFRHR00qb9UTBRNl1SIdIR2vE78TzxMDAB0BMB1AHeAd8B0EEx0THUI0EAoATTTVW9pC1U3bAD/tP+0rEjk5Ly9dcV0RMxDE7REzEO0yEjkvAS8r7SsQ1u0ROTkvLxEzMxDtMhDtERI5LzEwACsrASsrACsBKysBFA4CIyIuAjU0NjcjDgMjIi4CNTQ+AjMyFhczNzMDDgEVFBYzMj4CNTQuAiMiDgQVFB4EMzI+AjcXDgMjIi4ENTQSPgIkMzIEFhIFNC4CIyIOBBUUFjMyPgI3PgMHVkyDr2MqRzIcAwMGFUZbbTtff0wgRIC6dmaCIAYnnHURFC8fO29YNVKg7JqF4LWJXS8iRWmOtW5WoJOHPT48iqK8boLcsYZaLT93q9kBA5LLASnBXf15HzhOMDdcSDYjEmFkMF9URRUFCQcEAtWQ76xgFStBKw4mDyxWQypEbopFc9ysaV1RmP4GT3wlMipMiLxwftieWj9ynr3WclejjnZULxgqOSB6IkAxHjlnkK7Ia4sBANy0gEZ2yP74ly9POSApRl1qcDVyhC5Zg1QSKyomAAIAMwAABZEFgQAHABQC4kBPEwIDBQFSAw0DXgQFFAQFAwQUAQAGAVIADQBeBwYUBwYNBAdAExZIBwcXBwILBxbHFtcWApgWAYYWAQcWFxYnFlcWdxYFlxanFrcW5xYEFrj/wED/ys1ICBYByMcW1xbnFgOYFgGGFgF3FgEoFgEHFhcWAvcWAcgWAbcWAaYWAZcWAXgWAUcWAbcW5xYCiBaYFgJnFncWAjgWARcWAQYWAZj2FgHUFuQWAsUWAbYWAZMWoxYChBYBZRZ1FgJUFgFDFgEkFjQWAhUWAQYWAfQWAeUWAdQWAbUWxRYCpBYBlRYBhhYBZBZ0FgJDFlMWAjQWASUWARYWAQIWAfMWAdQW5BYCxRYBthYBkxajFgKEFgF1FgFmFgFUFgFFFgEkFjQWAhUWAQQWAWjlFvUWAtQWAcUWAbMWAQCgFgGSFgF0FoQWAmIWAVAWATIWQhYCJBYBFhYBQNcCFgHwFgHiFgHEFtQWArIWAaQWAZAWAYIWAXQWAVIWYhYCRBYBNhYBJBYBEBYBAhYB5Bb0FgLWFgHEFgGiFrIWApQWAXYWhhYCZBYBUhYBNBZEFgImFgEUFgEGFgE48hYB5BYB1hYBwhYBtBYBphYBhBYBdhYBVBZkFgImFkYWAhIWAQEAFgHEFvQWAqAWsBYCZBZ0FpQWA1AWARQWNBZEFgOEFpQWtBbEFuQWBXAWAUQWZBYCEBYBAgAWAQiwBMAE0AQDBAcBAl8UGQ0BDQUTEwYFAwQAEgA/Mj8zOS8SOV0z7TIvAS9dXl1fXV1dXXFxcXFxcl9ycnJycnJycnJycl5dXV1dXV1dXV1dXV1xcXFxcXFxcXFxcXFxcXJycnJycnJycl9ycnJyXl1dXV1dXV1dXV1dXV1xcXFxcXFxcXFxcXFxcnJycnJycnJycnJyXl1dXV1dXXFxcXFxcXFycnJycnJeXStdcXFxcRDWXl0rETmHK4crxBDAwBAAwYcFGCuHK8QQwMAxMCEDIQMhASEJAS4DJw4DBwMhBG19/ed9/tkCAgFcAgD9kgwXEQsBAQoRFwyLAZUBaP6YBYH6fwPbI0c7JgIDJjpHI/5rAAAAAwCJAAAFagWBABIAGwAoAGRAFhAjE1tfDW8NAg0NIxxaACogKjAqAiq4/8BAJxwjSBgjWiAGMAYCBhAiXxAYAV8YbxiPGAPvGAEYGCMXXwcDI18GEgA/7T/tEjkvXXFy7TkBL13tMitdEN7tEjkvXe0SOTEwARQOAiMhESEyHgIVFAYHHgEBNCYjIREhMjYTNC4CIyERITI+AgVqVpXGb/0/AoV9w4ZFhYirs/6GeXf+sAFSfXFSLE1nPP6KAYE6ZEkqAZJrmWEtBYErWIVaeKUdFK8B1V9Q/qNX/gk4TC4U/mwTL1AAAAEAVP/sBY8FlgApAGO5ACj/+LQJCgBMIrj/+EA3CQoATBtcGhoFXAYrMCsBJVswEAEPEB8QAhAgXxUbGxUEIAUwBQIgBWAFoAXgBfAFBQUFAF8LEwA/7TMvXXE/My8Q7QEvXV3tXRDe7TMv7TEwKyslMj4CNwUOAyMiJCYCNTQSNiQzMh4CFwUuAyMiDgIVFB4CAxtTeVk7EwEBH2SWz4y3/vSvVVWsAQeyis+XYxz+/A46WXhMa5pjLy9kndQvTGAxYUyScEVtwwEMn6UBCrtlOmmPVkctU0AnRYCzb263hEoAAAIAiQAABXEFgQAMABkAWLkAGP/gtAkKAEwYuP/oQDEIAE0PIAoATQ84CQBNDxgIAE0NWwAbkBsBMBtAGwIUWgAGMAZABgMIBhNfBwMUXwYSAD/tP+0BL15d7V1xEN7tMTAAKysrKysBFAIOASMhESEyBBYSBTQuAisBETMyPgIFcWq4+5H9xgH+pAESxm7+10N4p2XR+lmXbz8Cy7D+9bRcBYFSqv76tHuwcTb8Rz57tgAAAAEAiQAABQYFgQALAFJANQ8DAQcDBwMJCg0gDTANQA0DBQlaIAAwAAIACF9fBW8FjwXfBf8FBe8FAQUFCQRfAQMJXwASAD/tP+0SOS9dce0BL13tMl0QzhE5OS8vcTEwMxEhFSERIRUhESEViQRU/NMC8P0QA1YFgeT+nuT+jeQAAQCJAAAEmAWBAAkAP0AmAwMFCAsgCzALAgEFWiAGMAYCBgRfLwEBAUAOMUgBAQUAXwcDBRIAPz/tEjkvK13tAS9d7TJdEM4ROS8xMAERIRUhESERIRUBsALR/S/+2QQPBJ3+TOT9+wWB5AAAAQBU/+wFugWWAC0AcLkALP/oswoATSy4//izCQBNJrj/6LMKAE0muP/4QC8JAE0fXB4HHgceKQZcCS8gLzAvAilbMBQBDxQfFAIUB18ICAAkXxkfHxkEAF8PEwA/7T8zLxDtEjkv7QEvXV3tXRDe7RI5OS8vEO0xMCsrKyslMj4CNzUhNSERDgMjIiQmAjU0EjYkMzIeAhcFLgMjIg4CFRQeAgMmQHZlURr+qAJmMIiqyXG7/vKuU1izAQ+3hc+baR/+8BI8WXVLbqBoMjNpoNMUISsXw9r9+jFZQyhtwwEMn6UBCrtlNGCHVFIsTzsjRYCzb264hEoAAAAAAQCJAAAFPQWBAAsATUAzCABa3wsBCw1QDWANcA0DgA2QDQIwDUANsA3QDQQHA1oABDAEQAQDCAQCYAcHCQUDBAASAD8yPzM5L+0BL15d7TJdcXIQ3nHtMjEwIREhESERIREhESERBBb9mv7ZAScCZgEnAlz9pAWB/c8CMfp/AAABAIkAAAGwBYEAAwBpQBhgBQEgBTAFQAVwBYAFwAXQBQfgBfAFAgW4/8BACzE0SJ8FAQAFAREFuP/AQCUUF0gDWgAAEAAgAANEAADAANAA4AAE8AABIAAwAOAAAwABAwASAD8/AS9dcXJeXe0rXl1dK11xcjEwMxEhEYkBJwWB+n8AAAABAB//7APnBYEAFwAwQBoQEAUPWhIZMBlwGQIGWgUQXxEDC18ABgYAEwA/Mi8Q7T/tAS/tcRDe7RE5LzEwBSIuAiclHgMzMjY1ESE1IREUDgICDGqmek8UASUKJDNCJ1hb/ucCPz55sRQsYJltKztRMxd2bgLj5/w9a615QQAAAAEAiQAABbQFgQALAKZAFQEAAVIBAgBeCwoUCwsKRAcBSQEBCrj/4LMKAE0KuP/gswoATQq4//hAGwkATQggCQoATAAYCQoATAoBCwgJEAkJAAsQC7j/wEAXCQxICwsNIA0wDQIHA1ogBDAEAgQCBwq4/+BADQkATQoBBwEIBQMEABIAPzI/Mzk5ETMrETMBL13tMl0RMy8rODMzLzgzETk5MTArKysrACtdXYcFECsIKxDEIQEHESERIREBIQkBBFj+Bq7+2QEnAnsBWP2mAosCh4X9/gWB/YECf/2s/NMAAQCJAAAEpAWBAAUAIkATBAdQBwEDWiAAMAACAAEDA18AEgA/7T8BL13tXRDOMTAzESERIRWJAScC9AWB+2PkAAEAiQAABiEFgQAwAlu2LiAJCgBMILj/4EALCQoATA8ICQoATA64//hA/wkKAEwPDiYmHi4GAFwwMssyAb0yAQGLMgF/MgE7MksyazIDLzIBGzIB+zIB7zIBqzLLMgKfMgFbMnsyizIDTzIBOzIBLzIBCzIBx+syAd8yAZsyuzLLMgOPMgFLMnsyAj8yAQsyKzIC+zIB7zIBuzLbMgKfMq8yAoQyAWsyAV8yAUsyATQyARsyAQ8yAfQyAcsyAb8yAaQyAXsyizICbzIBVDIBOzIBLzIBBDIBl+syAd8yAcsyAbQyAZsyAY8yAQsyKzJLMnsyBBsyOzJLMmsyizK7Mtsy+zII+zIB7zIBxDIBqzIBnzIBizIBdDIBWzIBTzIBNDIBCzIBZ/8yAUCv5DIBuzLLMgKvMgGUMgF7MgFvMgFEMgErMgEfMgELMgH0MgHbMgHPMgEbMjsySzJrMosyuzIGOzJbMnsyizKrMssy+zIHLzIBBDIBN8sy6zICtDIBmzIBdDIBSzIBJDIBCzIB+zIB1DIBuzIBrzIBhDIBazIBXzIBAkAyAR8yPzIC4DLwMgLPMgGgMgE/Mk8yfzIDADIgMgIHIBcdXCAeMB4CHgYXJhcmLh8DHg8AEgA/MjI/Mzk5Ly8zAS9d7TIyXl1dXV1dcXFfcXFxcXFxcXJycnJycnJeXV1dcXFxcXJycnJycnJycnJyXl1dXV1dXV1dXV1dcXJycnJycnJeXV1dXV1dXV1dXXFxcXFxcXFxcXFxcnJycnJycl5dXV1dXV1dXV1xcXFxcV9xcRDe7TIyEjkRMzMxMCsrKyshETQ2NzY3BgcOAwcDIwMuAycmJxYXHgEVESERIRMeARcWFzY3PgM3EyERBRsDAgMCFRMIEhEQBv7S/gYPERIJFBYDAwIE/voBi/wKFwsMDg4NBgwMDAX4AYkDVjNsLTUyT0ceQDw0E/zuAxITNDxAHkdPOjgwaif8qgWB/OwfWioxNTQwFSwqJg8DGfp/AAABAIkAAAU9BYEAEwBwQCQAGAkRSAALEVzPEgESFUAVUBVgFQNwFYAVAiAVMBWgFcAVBAq4/+hADgkRSAoBB1wgCDAIAggLuP/gQBQJCgBMASAJCgBMAQsBCxEJAwgAEgA/Mj8zOTkvLysrAS9d7TIyK11xchDece0yMisxMCEBFhceARURIREhASYnLgE1ESERA+P9mgUEBAX++gFRAm8FBAQFAQYEPSwsJlgo/MEFgfu6Ki4nYjIDM/p/AAIAVP/sBeMFlgATACcAd7kAJv/IswoATSa4/+CzCQBNILj/4LMKAE0guP/YQD4JAE0cGAoATRYYCgBNFFu/AM8AAgApMClAKWApcCmAKaApBiAp8CkCHlvACgEwCgEPCh8KAgoZXw8EI18FEwA/7T/tAS9dXXHtXXEQ3nHtMTAAKysrKysrARQCBgQjIiQmAjU0EjYkMzIEFhIFNC4CIyIOAhUUHgIzMj4CBeNiuP73p7H+97JZXbUBCaysAQm1Xv7TNWiZZWebaDQ1aJplbJxlMALHpf7ywGhtwwEMn6UBCrtlZrz+96Rvs4BFRYCzb263hEpLhbcAAgCJAAAFEAWBAA4AGQBOuQAM//hALwkATQ9bABswG2AbcBuAGwQfGwEUB1ogCDAIAggGXy8UARRADiFIFBQHE18JAwcSAD8/7RI5Lytd7QEvXe0ycXEQ3u0xMAArARQOAiMhESERITIeAgU0JiMhESEyPgIFED1+woX+ov7ZAnmHxoI//teDg/7PATlCXz8eA8NbqYJN/hAFgUF2pGhtcf43Ij5XAAAAAgBU/m0F4wWWACQAOACAQAk2CAkATRk2ATK4//hASgkATRUyARYsARkoARgTAR8OAQVbFg4WDhslW78AAQA6MDpAOmA6cDqAOgUgOvA6Ai9bMBsBDxsfGwIbKl8gBApfERE0XxYFBRYTAD8zLxDtMy/tP+0BL11d7V1xEN5x7RI5OS8v7TEwXV1dXV0rXSsBFA4CBx4DMzI2NwcOASMiLgInLgM1NBI2JDMyBBYSBTQuAiMiDgIVFB4CMzI+AgXjR4fCfBQ2RFAuHTweAjZ2Rl+OaUkbluGWS121AQmsrAEJtV7+0zVomWVnm2g0NWiaZWycZTACx43tt3kZOkkpDwUFygwQOWeRWA52vvyTpQEKu2VmvP73pG+zgEVFgLNvbriESkuFuAACAIkAAAWdBYEAEQAcAHBASwAoCQoATAEQAxJbCwAREA8RHxECERE/C08LAgsecB4BIB4wHqAeAxcDWiAEMAQCBBACX18Xbxd/F68XBBdAFiFIFxcAFl8FAwQAEgA/Mj/tEjkvK13tOQEvXe0yXXEQznEyL104MxDtEjk5MTArIQEhESERITIeAhUUDgIHCQE0JiMhESEyPgIEUf65/qb+2QLAhMWEQS9TckMBff6Rh33+hgGCQl89HgIX/ekFgTttm2FPg2ZFEP2wA9FnZP5gHzlOAAEAO//sBQYFlgA9AG25ADv/6EBCCQBNIRAJAE0qWikyWh8pHykfChNaAD8LWg8KHwpPCl8KbwoFChMyBS1fJCoqJAQQXwUQCyALMAsDMAtACwILCwUTAD8zL11xEO0/My8Q7RI5OQEvXe0Q3u0SOTkvLxDtEO0xMCsrARQOAiMiLgInJR4DMzI2NTQuAicuBTU0PgIzMh4CFwUuASMiDgIVFB4CFx4FBQZGk+WejNaZXxUBHQwuUXlWlp9AaopLPHhtXkUnVJXOeorFhU0S/uIWh35OZz0aMlp9S0KCdmZLKwGWYJ1wPTJikV4vL045H1thOkowIA8OHio6VXJNaZZfLCtYhVknW1wbLj0iNEMtHxAOHyo8V3gAAAAAAQAXAAAEzQWBAAcCMEB/Bw4BAgQOCwQBb2sEAQsEKwR7BIsEmwQFOwsEGwRbBGsEqwS7BAY7BHsEiwTLBNsEBRsEKwQ7BFsEawR7BKsE6wT7BAkEAVrLAtsC6wIDtAIBCwJLAlsCmwIEiwK7AssCAwJAKjRIBAIUAgILApAJAQQJdAmECQOkCbQJ9AkDCbj/wED/3uFIawl7CQJUCQE7CQEECSQJAszwCQHUCeQJArsJAYQJlAmkCQNrCQFUCQE7CQEECRQJAtsJ6wkCsAnACQIkCVQJZAl0CaQJBfsJAeAJAdQJAasJAZQJAVsJAUQJARsJKwkCBAkBmvsJAYQJtAnUCQNbCQE0CQELCQG7CQFACVAJAgQJJAk0CQPkCfQJAsAJAaQJtAkCiwkBcAkBVAlkCQI7CQEECSQJAmj7CQHkCQHLCQGQCaAJAgQJNAlECVQJhAkF9AkBywnbCQK0CQGLCQF0CQE7CVsJAiQJAQsJAesJ+wkC0AkBxAkBmwkBRAkBCwkbCQI39AkBewmLCZsJQDu7CcsJBW8JASsJOwlLCQMECQELCUsJWwmLCasJ2wkG/wkBAo8JzwnfCQMACSAJMAlwCQQHAARfBQMBEgA/P+0yAV5dXV9dcXJycnJyXl1dXV1dXXFxcXFxcXFxcnJycnJeXV1dXV1dXV1xcXFycnJycl5dXV1dXV1dXV1xcXFycnJycnJycl5dXV1dK11xcS9eXStdcXJy7cZdcXJeXXJeXSsBGBBN5jEwAREhESE1IRUDBf7Z/jkEtgSd+2MEneTkAAAAAQB7/+wFSgWBABkAS0A1E1rgFPAUAhQbQBtQG2AbA3AbgBsCIBswG6AbwBsEB1oPBgHvBv8GAiAGMAYCBhMGAw1fABMAP+0/MwEvXV1y7V1xchDeXe0xMAUiLgI1ESERFB4CMzI+AjURIREUDgIC04Tcn1kBJyxSdEdIeVcwASdeqOcUP4XQkANx/KZZgVMnKVaEWwNQ/J6R1ItDAAAAAAEADgAABUgFgQAQAKO1DxAKAE0DuP/wQA8JCgBMASAKAE0BGAkATQC4//CzCgBNALj/6EAxCQBNwBIBnxIBYBIBLxIBAQAJCQIPEBAvEF8QAnAQoBCwEOAQBBAQMBBgEMAQBBADArj/8EAhPwJvAn8CnwKvAr8C7wL/AggPAh8CnwIDAgkJAQ8CAwESAD8/MxI5LwEvXXE4My9dcXI4MxI5ETMzXV1dXTEwKysrKysrKQEBIQEeARcWFzY3PgE3ASEDQv7V/fcBNAEiDhoLDAsKCwobDgEhATEFgfx3LV4nLiopLSZfLwOJAAAAAQACAAAHiwWBADACprkAIf/oQBEJCgBMIBgJCgBMLxgJCgBMErj/6LQJCgBMD7j/8EARCQoATBAoCQoATAEQCQoATAC4/9hAIAkKAEwBACkhIAcQDxgYBykDES8wEAYwFjACCzAwMhIRuP/wQP95EbkRApkR2RECixEBCRFJEQIkEWsyATkyWTICKzIBGTIB6TIBxjIBSTJpMokyqTIEOzIBCTIpMgLPCTIBV4syAXkyAWYyAUkyATsyASYyAQkyAcb7MgHJMukyArsyAYkyqTICezIBGTI5MlkyaTIE2TL5MgLLMgGZMrkyAosyAX0yAQFbMgE/Mk8yAiQyAQsyAWsyizKrMssy6zIFXzIBGzIrMksyAw8yAZYEMgFXtDIBmzIBjzIBdDIBWzIBTzIBGzI7MgIPMgHbMvsyAs8yAWsyizKrMgNfMgE0MgEbMgH0MgHbMgHPMgG0MgGLMgEEMiQyRDJkMgRq+zIB1DJApAG7MgGQMgGEMgFrMgFQMgFEMgErMgEEMgHrMgHEMgGLMqsyAhQyNDJUMnQyBPsyAdQyAbsyAa8yAZQyAXsyAW8yAVAyAUQyASsyAQQyATm0MtQy9DIDmzIBdDIBSzJbMgIwMgEkMgELMgHwMgEC4DIBzzIBoDIBTzJvMo8yAxAyAfAyAd8yAbAyAZ8yAXAyAQ8yTzJfMgMIKRgHGAcvIBEDEAASAD8yPzMzOTkvLzMBXl1dXV1dXXFxcXFxX3FycnJycnJyXl1dXV1dXV1dXV1dcXFxcXJycnJycnJycnJeXV1dXV1dcXFxcXFxcnJycnJycnJeXV5dXV1dcXFxcV9xcXFxcXJycnJycl5dXV1dXV1dXl1eXV1dXV1xcXFxL15dXV1xODMRMy9eXTgzEhc5ETMzETMzETMzMTArKysrKysrKykBAy4BJyYnBgcOAwcDIQEhEx4BFxYXNjc+AzcTIRMeAxcWFzY3PgE3EyEGH/6ivwkVCQsJCwsFCgsJBb7+ov6VASuwDxoLDAoPDgYODQ0FrgFKsgYMDAwFDAwMDQscDqoBKwMvJWYwNzs7OBgzMSwS/NEFgfzwQHwxOTRKRh5APjkXAu79Ehg7Pz8eRkc4PDN6OQMQAAAAAAEAEgAABUQFgQALAI5AFxcGARcCARgAAQcECgMBAQsICQkQBgUFuP/wQCuwCQEJBQkFAAsQLwtfC48LAw8LPwtvC58Lzwv/CwbfCwEQCyALMAsDCwIDuP/wQBIPAx8DAgMKBwEEBAMIBQMDABIAPzI/MxI5GS8zMzMBGC9dODIvXV1xcjgzOTkvL3E4ETM4ETMROREXMzEwXV1dIQkBIQkBIQkBIQkBBA7+nv6e/sgB6P5BATgBOQE5ATb+VAHVAjH9zwLlApz+DgHy/WT9GwABACMAAAU1BYEACAGnQA0GAgcIEAgOAQIEDgUEuP/wQP8LBBsESwRbBIsEmwTLBNsECAsEGwQrBEsEWwRrBIsEmwSrBMsE2wQLBAFaBAIUAqQCAwsCKwo7ClsKAxQKAQsKOwpLCmsKewq7CssK+woIzhsKKwo7CmsKmwqrCvsKB7sK2wrrCgOUCgFLCnsKAgsKewqLCrsK6wr7Cgac+woB5AoBCwobCjsKSwqLCpsKywoH9AoBWwqrCtsKAwQKJAo0CgMEChQKNApECnQKhAqkCsQK9AoJbKQKtArUCuQKBIsKAXAKAQIACjAKYAoDsArgCvAKA58KAQAKQApwCoAKBPAKAd8KAQAKEAowCoAKkArACgY6/woBoArQCuAKA39ARAoBIApQCgIPCgGwCuAK8AoDjwoBYApwCgJPCgEwCgEfCgHACvAKAp8KAXAKgAoCXwoBAAowCkAKAwYGAAMDAQgEBwESAD8/MxI5LzMzLwFdXV1dXXFxcXFxcXJycnJyXl1dXXFxcXJfcnJyXl1xcXFycnJeXXFxcXJeXXFxL15d7cZdcTgyKwEYEE3mODISOTEwAREhEQEhCQEhAz/+2v4KATUBUgFWATUCQv2+AkIDP/2sAlQAAQA9AAAEqAWBAAkAcLkACP/gswoATQi4//BAEAkATQMoCgBNAyAJAE0DBwS4/8BADxIaSAQHBAcBAAuPCwECC7j/wEAZDRlICA8BHwECAUANEEgBBwRfBQMCCF8BEgA/7TI/7TIBLytdMytfcRDOETk5Ly8rETMxMCsrKyspATUBITUhFQEhBKj7lQL6/VID9v0GAyPRA8nnzfwzAAAAAAEAc/5XApEFzAAHACtAGQYQAgECAgXwHwABIAAwAAIABPUBAAX1ABsAP+0/7QEvXXHtMy9dxDEwExEhFSERIRVzAh7+7AEU/lcHdb76CL8AAQAV/9cCJgXNAAMALEATABAKAE0ACAkATQADEBADAQMCAbj/8LMBAQAAAC8/AS84My9dODMxMCsrBQEzAQEz/uLuASMpBfb6CgAAAAEAGf5XAjcFzAAHAClAGAQfAAEAAAfwIAIwAkACAwIE9QUAAfUAGwA/7T/tAS9d7TIvXcQxMBM1IREhNSERGQEW/uoCHv5XvwX4vviLAAAAAQAtAgIEfwWBAAYARbkABf/oQBQKAE0EGAoATQUEAQEDAAYQBggCA7j/8EAMA0AOFkgDAwAAAQQDAD8zMy8yAS8rODMQzjgyETk9LzMzMTArKwkCIwEhAQOa/rr+vOMBhwFCAYkCAgLw/RADf/yBAAH/7P8GBIX/VAADABK3AgAAuwABAQEAL3LtAS8vMTAHNSEVFASZ+k5OAAAAAQBCBJ8CPwXeAAUAMEAhAIMFhAOCcAKgAgICA4wPAAEPAC8APwBfAH8AnwDvAAcAAC9dce0BL13t/e0xMAkBNSETFQGW/qwBAvsEnwEUK/7gHwAAAgA8/+wEgAROADUARACJtjEYCQwATB+4//BAJQkATQcQCQBNAxgJCwBMNjILRiLAKdApAikpIka/RgFPRgEWRxe4/8BAKRUYSBcXPEcFQA0QSAU3UgoKHD8fFi8WfxaPFgQWFhFRHBAnP08yLwAWAD8yMu0yP+0zL10REjkv7QEvK+0zLyvtXXEQzDIvXRDtMjIxMCsrKysFIi4CNTQ+Aj8BNTQuAiMiDgIHJT4DMzIeAhURFB4CMzI3FQ4DIyImJyMOARMHDgMVFBYzMj4CNQGJTntWLkN0nFjpFSg7JiM3KBkF/tsMQHGlb2WebjoHEyMcIB4ZKCgtHmplCgY4r8qQLVE9JEc7Nlg9IhQrU3pOYINRJQEENztPMhUOIzstDkd1Vi8yY5Bf/nYmPCkVBpgGCgYEaGVlcAIJAgILI0I5TUsuS2IzAAIAh//sBI8FzAAkADQATUAUJUfPAN8AAgA2cDYBFgotRtAUARS4/8CzJChIFLj/wEASCQxIFChPHCAQFQARFTJPCgUWAD8z7T8/PzPtAS8rK13tMjJxEN5x7TEwARQOAiMiLgInIxQOAgchPgE1ESERFAYHBgczPgEzMh4CBTQmIyIOAhUUHgIzMjYEjzFmnWswYFZIGgIDBAUC/u8DBQEZAQEBAQQzsnVolmEu/ttscStUQigoQFQra3QCIXvPl1QULko2FTYzKAgjgVME1f5iID0aHhtwYFOVzHm4siJVj21qjFQisQABAFD/7AQ3BE4AIAA3QB4QRg8PG0ZPHAEcIhZHBRNPChAQChBAGwEbGxhPABYAP+0zL10/My8Q7QEv7RDeXe0zL+0xMAUiLgI1ND4CMzIeAhcFLgEjIgYVEDMyNjcFDgMCUoHBgEBGhMF7aaN2SQ7+5QxgWHFo3VBsDQEaCkd5rBRQks18h9ORTDhhhEwOU2O6sf6KZWQNS4lpPwACAFT/7ARcBcwAJAA1AERAKh8FJUbfIQEhQCQoSCE3cDcBL0fADtAOAjAOAQ4fACpPGBMQMU8FCRYAFQA/PzPtPzPtPwEvXXHtcRDeK13tMjIxMCEuAzUjDgEjIi4CNTQ+AjMyHgIXMzQmNCY1ESERFBYXATQuAiMiDgIVEDMyPgIDTAIFBQMEMa96ZpVhLzFmnWw1YlREGAIBAQEZBgL+4yhBUys2Uzkd3SpUQikIKTQ2FWlbVJbNeXvOlVQWLkgzCicyNhkBi/sgT3siAiNrjVMhKlqMY/6QJFaRAAAAAAIAUP/sBC0ETgAeACcAT7YZRhoaJUYQuP/AQCcnK0gQKS8pTylfKW8pnykFJBFHBRFSJCQWH1IKEBZRABAZARkZABYAPzIvXRDtP+0SOS/tAS/tMl0Q3ivtMy/tMTAFIi4CNTQ+AjMyHgIdASEUHgIzMjY3BQ4DAyIOAgchLgECSnW7hEZTjbhmgLV0Nv1KGDZWPUpeFAEJEkFsoXMrSzciAgGkCG4URY3Vj5vUgzpZoN+HCER1VTE/QhcuaFc5A7EdP2RGg4MAAQAjAAACrgXMABsAV7kACv/gQB0JCgBMvx0BgB0BGxtfDwEPDxkBRgIGAgQEMAIBArj/wEAQEBNIAhNRDAAABE8ZBQ8BFQA/PzPtMj/tAS8rcTMvETMQ7TIyL10zL11xMTAAKwERIREjNTM1ND4CMzIWFxUuASMiDgIdATMVAdn+6J6eHkh6WzBdJRItEyczHQzVA3z8hAN8vnE+aU4sCga1BAUQIDEgVb4AAAIAVP5OBFoETwAzAEUAVEAzJA40Rt8vAS9AJChIL0dwRwEGRgUFPkfAHNAcAjAcARwqDzlPJCEQQU8TFxUJUQAGBgAbAD8yLxDtPzPtPzPtPwEvXXHtMy/tcRDeK13tMjIxMAEiLgInJR4BMzI+AjU8ATc2NSMOASMiLgI1ND4CMzIWFzM0PgI3IQ4BFREUDgITNC4CIyIOAhUUFjMyPgICVGujc0UNARkPY1AyUzshAQECMbF6Z5ViLzJnnWxsqzAFAwQFAgEKAgREg79xKEBTKjZTOh5wbypTQij+TitNa0AhQUocQ25RHDoYHBppXlGRyXl9y5JPXGcVNzMoBySCVPzhdq90OgPeZohSIipYiF6vsiFTigABAI8AAARkBcwAHwBhuQAF/+BAJggATQpG4AnwCQIJIZAhoCECcCGQIaAhsCHwIQXvIQEaFkbQFwEXuP/AsyQoSBe4/8BADggMSBcYABcJFR8QUAMQAD/tMz8zPwEvKytd7TJdcXIQ3l3tMTAAKwE+ATMyHgIVESERNC4CIyIOAhURIREhERQOAgcBpDmsd2KHVSb+6BQuSjUzUzwh/ucBGQIDAgEDYnxwQHCYWP1SAl4/aUsqLVNzRf29Bcz+ayBBOS4NAAAAAAIAjwAAAagFzAADAAcAT0A2AQVGAr8GAXAGAd8GAQYJQAlQCQKgCbAJAn8JAWAJAR8JAe8JAYAJsAnACdAJBAUPBBUAUwEAAD/tPz8BXV1xcXFxchDeXXFxMu0yMTATNSEVAREhEY8BGf7nARkE/c/P+wMEOvvGAAL/4P5XAakFzAADABcArECFFiAJCgBMCAgBEUYCjxIBrxK/Eu8S/xIEYBIBzxIBABIBChIZsBnAGQKvGQEQGUAZUBmAGQRQGWAZkBnQGQTvGQEAGRAZQBlQGXAZgBmQGbAZwBkJOM8Z3xn/GQNgGaAZAg8ZPxl/GZ8ZvxkFoBnQGeAZAw8ZHxk/GQMHEQ8LUAQbAFMBAAA/7T/tPwFeXV1xcnJeXV1xcnJyEN5eXV1xcXIy7TIyLzEwACsTNSEVASImJzUeATMyPgI1ESERFA4CkAEZ/uE4Ux8NGgwnMBwKARkgRW0E/c/P+VoFBMYCAhAmPi4EdvtGQWxQLAAAAAABAI8AAAR1BcwACwCOQCQcAAEaAQFXCmcKAgUKAQoIAQoBCwgJJgA2AEYAlgAECQALEAu4/8BAEAkMSAsLDS8NAQcDRtAEAQS4/8CzJChIBLj/wEAcCQxIBHsBiwECASATGUgCBwoBAQcHCA8FAAQAFQA/Mj8/OS85ETMRMytdAS8rK13tMl0RMy8rODMzXREzETk5MTBdXV1dXSEBBxEhESERASEJAQNC/t95/ucBGQGCAS7+hAGZAepU/moFzPyuAcD+Wv1sAAEAjwAAAagFzAADAEVAMAFGvwIBcAIB3wIBAgVABVAFAqAFsAUCfwUBYAUBHwUB7wUBgAWwBcAF0AUEAQAAFQA/PwFdXXFxcXFyEN5dcXHtMTAzESERjwEZBcz6NAAAAAEAhwAABp4ETwA5AKi5ACj/8LQJCgBMH7j/4EBVCQoATCA5RgAADS1G5Cz0LAIsO1Q7hDvUO+Q7BDs7AZs7uzvbOwNUOwE7OwEvOwECHzsBADsBsDvQO+A7A587AWA7gDsCLzsBGQxGAA0gDTAN0A0EDbj/wEATJChIDTMGUBkhJgMdEBMPLQ0AFQA/MjI/Pxcz7TIBLytd7TJdXV1dcXFfcXFxcXJyEN5d7RE5L+0yMTAAKyshETQuAiMiDgIVESERNC4CJyEeAxUzPgEzMhYXMz4DMzIeAhURIRE0LgIjIg4CBxEDDBEnPy0rRjMc/ucBAwICAQwCBAQDBDSbbHyXGgYdQ1FfOFl7TSP+6REnPy0qRTMcAgJfP2lLKi1Tc0X9vANII0pDNQ0MNUBAFnxweXNDWjcYQHCYWP1RAl8/aUsqK09uQ/2vAAAAAQCHAAAEZARPACMAYbkAH//gQCYIAE0ARuAj8CMCIyWQJaAlAnAlkCWgJbAl8CUF7yUBGQxG0A0BDbj/wLMkKEgNuP/AQA4IDEgNGQZQHRATDw0AFQA/Mj8/7TMBLysrXe0yXXFyEN5d7TEwACshETQuAiMiDgIVESERNC4CJyEeAxUzPgEzMh4CFREDTBQuSjUzUzwh/ucBAwICAQwCBAQDBDmsd2KHVSYCXz9pSyotU3NF/bwDSCNKQzUNDDVAQBZ8cEBwmFj9UQAAAgBQ/+wEkwROABMAIwAkQBQURwAlYCVwJQIaRwoXTw8QH08FFgA/7T/tAS/tcRDe7TEwARQOAiMiLgI1ND4CMzIeAgU0JiMiBhUUHgIzMj4CBJNFis6JhMqJRkOIzoqSzoM9/tp+eHyEI0BaNj5hQiICHnzOlVNSlM99ec2WVFSVzXrBrrC/YYxaKytajAAAAgCH/lcEjwRRACQANgBduQAi/+BAHAgATQMgCABNJUfPAN8AAgA4cDgBLRwRRtASARK4/8CzJChIErj/wEASCAxIEihPHCAQFg8RGzJPCgUWAD8z7T8/PzPtAS8rK13tMjJxEN5x7TEwACsrARQOAiMiLgInIx4DFREhETQmJyEeAxUzPgEzMh4CBTQmIyIOAhUUHgIzMj4CBI8xZp1rMF9WSRoGAQICAf7nBQMBEQIFAwIEM7J1Z5ZhL/7bcG8qU0EpKEFSKjZUOR4CInvQllUULUk2BSg1Oxn+YQTqU4IkByg0OBVrXFSUzXq5syNVj21qjVQjK1uOAAAAAgBU/lcEWgRPACEAMgBEQCoiDBNG3xIBEkAkKEgSNHA0ASxHwADQAAIwAAEALk8ZHRYTGw4PJ08IBRAAPzPtPz8/M+0BL11x7XEQ3itd7TIyMTATND4CMzIWFzQ+AjchDgEVESERNDY3NjcjDgEjIi4CJTQuAiMiDgIVEDMyPgJUMmedbGyrMAMFBQIBDgIE/ukCAQEBAjG2emaVYS8C6yhAUyo2Uzoe3ypTQigCHHvPlVRcZxU3MygHJIJT+xYBwhw2FxoYaV9Uls1/bIxTISpajGL+kCRWkAAAAAEAhwAAAv4ETwAdAF65AA//6LQJCgBMFbj/wEAcCQxIFRUffx+fHwLQHwEvH18frx8DDB1G0AABALj/wLMkKEgAuP/AQA0JDEgAGVAMEhAHDwAVAD8/PzPtAS8rK13tMl1dcREzLysxMAArMxE0LgInIR4DFTM+AzMyFhcVLgEjIgYVEY8BAwICAQwCBAQDBBUqOVA7GTENGzcmaXUDPCNORzkNDDtGRRU7XUEjCQbrBgmqp/3tAAABAEj/7AQfBE8AOwCYuQA6/+hACgkATSEQCQoATAK4//BACgkATTJGHypGKR+4/8BARhkgSB8pHykKFUbPAN8AAk8AAQA9UD0BMD2wPQJAPQEvPQELRgoyFQUvUSTSKgFwKgEfKi8qAioqJBAQUQUQCyALAgsLBRYAPzMvXRDtPzMvXV1dEO0SOTkBL+1dXXFyEN5dce0SOTkvLysQ7RDtMTArKysBFA4CIyIuAic3HgMzMj4CNTQuAicuAzU0PgIzMh4CFwcuAyMiBhUUHgIXHgMEH0F8tHNnpn1UFfcMKj5TNTBTPSIxVXNBRIRoQDx0q29YmHhREPkHJDVGKmRkKUtnPUuRcUUBPE58Vy8eRW5RJS04HgoLGzElKjEfFw8PKkhvVU15VS0hR25OGiczHgszPCUsHRUPECtLdgAAAAEAGf/uApEFOAAXAFRAMwIoCQoATAwMXxQBFBQKDkYDBwMFBU8DXwNvAwMDQCYsSKADAQMNBU8GCgYICAYPEU8AFgA/7T8zLxEzEO0yAS9dK3EzLxEzEO0yMi9dMy8xMCsFIiY1ESM1MzczFTMVIxEUFjMyNjcVDgEBpHyGiZdYsM3NPD8aKho0dBKHiQJ+vv7+vv3OT0sIBq4REQAAAAABAH//7ARcBDoAIwBcQC4fEAkKAEwUC0bfDgEOQCQoSA4lkCWgJQJwJZAloCWwJfAlBe8lAQFG7yL/IgIiuP/AQA4JDEgiGQZQHRYUFQwADwA/Mj8/7TMBLytd7V1xchDeK13tMjEwACsBERQeAjMyPgI1ESERFB4CFyEuAzUjDgEjIi4CNREBmBQuSTUzUzwhARkBAwMB/vQBBQMDBTitd2GIVSYEOv2hP2lLKi1Tc0UCRPy4IktDNQ0MNUBAFntwQG+YWAKvAAEACAAABGoEOgAGAB4AsQQIP7EFDz+wATMBsAcvsAjWALEFBBESsAA5MDElASEBIQEhAjUBDwEm/nH+sP59ASnjA1f7xgQ6AAH/+gAABj0EOgAMAGwAsQoIP7EHCTMzsQsPP7IBAgQzMzMBsA0vsA7WsDYauT4N8FIKsAEuDrAAwLEIT/kFsAnAucHq8HYKsAcusQkICLAIwA6xA0/5BbACwAMAsgADCC4uLgG2AAECAwcICS4uLi4uLi6wQBoAMDEBEyEbASEBIQsBIQEhAbTRAS3PuAEE/uT+19vi/tf+6AEIAP8DO/zFAzv7xgNy/I4EOgABAA4AAARkBDoACwC6tggYCQoATAa4/+i0CQoATAK4/+hAMwkKAEwAGAkKAEwHAwgKCwYLAQkCBAMIAQoJAgkHBAMIAwcECgMBAQsDCAkACQsQkAsBC7j/wEALCg1ICwsNBgUFAgO4//BAHU8DnwMCA/ANAeANAU8Nnw0CAQcKAwQECAUPAwAVAD8yPzM5GS8XMwFdXXEYL104MzMRMxEzLytdODMzETMREjkRFzMQh8DAEIfAwAIIwAjAEIfACMAxMAErKysrIQsBIQkBIRsBIQkBAzP8/v7VAYz+hwEv5+YBMf6HAY8BiP54Ai8CC/6eAWL9+P3OAAEAEP5XBGgEOgATACMAuQAHASQ/sAzNsRIPP7ABMwGwFC+wFdYAsRIMERKwADkwMSUTIQEGBwYjIic1FjI2NzY/AQEhAkj6ASb+VFFXX5plTDVVQBozKRL+VAEp8QNJ+43FUlkNyAgSFSpmMAQvAAABAEQAAAPHBDoACQBQQDICRwYHRwHvBv8GAgMGAwYBCAgLQAsBwAvQCwJ/CwEPAR8BTwFfAQQBBgNQBA8BB1AAFQA/7TI/7TIBL11dcXIQzi8ROTkvL10Q7RDtMTAzNQEhNSEVASEVRAIc/g0DKf3nAkrHAqjLyf1czQAAAQAh/lcC8gXMAC0AV0A2AigJCgBMEygJCgBMIQsWLCwcKPAFXwsBCwsRjwWfBa8FAzAFUAUCBSIL9QwMKxj1FQAr9QAbAD/tP+0SOS/tOQEvXV0zMy9dEO0yMi8zETkxMCsAKwEiLgI1ETQuAic1PgM1ETQ2OwEVIyIGFREUDgIHFR4DFREUFjsBFQItRW1NKCA8VTQ1VTsgnYrFOltRIThMKitMOCBRWzr+VypNb0UBSD9XNhgBwwIZNlc/AUiSmb5oaf7TM1VAKwkECitBUzP+02pnvwAAAQCc/jkBogXMAAMALrIDqwC4/8BAEAkOSABABVAFgAWQBaAFBQW4/8C1Gx5IAQAAAC8/AStdLyvtMTATESERnAEG/jkHk/htAAAAAAEAK/5XAv4FzAAtAFq5ACn/2LQJCgBMGbj/2EAsCQoATAoEUCABICAbJ/AEFQAAEDAEQAQCDwQfBAIECiH1ICAWAPUtGxX1FgAAP+0/7RE5L+05AS9dXTMzLzMQ7TIyL10SOTEwKysXMzI2NRE0PgI3NS4DNRE0JisBNTMyFhURFB4CFxUOAxURFA4CKwErOV1PIThLKypLOSFPXTnFip0hPFU1NVU8IShNbUXF6mdqAS0zU0ErCgQJK0BVMwEtaWi+mZL+uD9XNhkCwwEYNlc//rhFb00qAAEAUQIEBF8DSAAfAEJAEgIQCgBNHjAJCgBMHTAJCgBMDLj/wEAWCQoATA0wCQoATBohCxoGrQ+vF60LAAAvMu397TMBLxDOMTArACsrKysBIiYnLgEjIg4CBzU+ATMyHgIXHgEzMjY3FQ4DA1RLkUtCbS4nQz06HjOIVClSUE4mLWswRIA0ID0/RgIEKhoXGAwXIBXVJi4NFRsNEBsyKtsWHxMIAAAAAAIAwv65AegEOgADAAcBc0D/BwQClgQBFAECCwEBCQg7CUsJWwl7CYsJuwkGCwkrCTsJawn7CQXKGwmrCesJ+wkEWwmbCasJuwnbCesJBgsJWwlrCYsJmwnLCQaaGwkrCUsJWwmLCQXLCQEJQNLWSAlAvsFICUCprEgJQJSXSLQJATsJAQlAf4JICUB2eUh/CQFkCQELCSsJOwlLCQRp+wkB1AkBCUBhZEh0CYQJAjsJASAJAQsJAfsJAeQJAYAJAVsJawl7CQMkCTQJAusJAdQJAbsJAZQJpAkCMAkBJAkBCwkbCQI4lAmkCeQJ9AkEewmLCQJUCWQJAhsJAfAJAQLgCQHfCQFACVAJkAnACQQ/QB8JAQAJEAkgCQPPCQEACUAJUAlwCYAJkAmwCQcHBQUEuAEaswCdAQ8AP+0/OS8BXl1dcXFxcXFfcXJycnJeXV1dXV1dXXFxcXFxcnJycitycl5dXV0rK3FxKysrK3FyXl1xcl5dcRESOS9eXe0zMjEwExEhEQETMxPIASD+2iDmIAMsAQ7+8vuNA9X8KwAAAgAz/+EERAWBAAcAJAA6ALEbAz8BsCUvsBbWsAXNsAUQsBHcsQAaMjKwEM2xCBwyMrAQELAK3LAiMrALzbAhMrALELAm1gAwMQERBgcGEBcWFzY3BQYHBgcVIzUmJyY1NDc2NzUzFRYXFhcFJicB+kMpQEIq4ngVARsVaXG5ot54cXd126Kvbmcb/uYXbgFgAqkVPFz+rls5FSyYDJJlbRW/vRWRh+PpjowYuLgTZF2RDogpAAAAAAEAFQAABF4FlgAwAJtAHwMQCQBNFCgJCgBMJQAjJ24QDBxuKRsBGwwbDAYwbgC4/8BANyY1SCkAAQAyDg4GQCY8SAZADh9IBiYOdSMvD38Prw8DD0AWGUgPDywfdRYcHBYHByx0BkAwATC4/8C2EhVIMDAGGAA/My8rXRDtMj8zLxDtEjkvK10z7TIBLysrMy8Q3l0r7RI5OS8vXe0QxP3EEjkxMCsAKwEOAyMhNT4DPQEjNTM1ND4CMzIeAhcHLgEjIgYdASEVIRUUDgIHITI2NwReDTxihlf9SidCLhq8sjBnoXJgiF89E+kVUkJbUAEe/uIZLkQrAXxoaxEBa0mEYzvNFjRHYEJcqvhcl2s6KUxrQy9NRnN94apaO11JOBhjXgACADkAqgQ5BKwAIgA2AFRANA4WLaofEgHAEtASAhI4BB8jqhAAAc8A3wACAAAgAAIAF08eAR4orU8aARoaDQUyrc8JAQkAL13txjIzL13txl0yAS9dcXLtxjIQ3HFy7cYyMTATNDY3JzcXPgEzMhYXNxcHHgEVFAYHFwcnBiMiJicHJzcuATcUHgIzMj4CNTQuAiMiDgKGHx2FnYMwcDw8bzCHnogdHx4chp6FZHk8cDCHnYccHuIhOUwrK0s5ISE5SysrTDkhAqw8cDGFnIUcHx4dh56HMG88PG0whaCHOx0ciZ6JMG8+K0w5ISE5TCsrTDkhITlMAAEACAAABGoFgQAWAPazABQBALj/6EAVCgBNERgKAE0MEAUBEAEWBBMBCRMSuP/wQGUPEgE7DxIfEq8SAy8SjxICTxKPEp8S3xIEEhIJCxUBCRUWEHAW8BYCUBbQFuAWAwAWEBZQFmAWoBbwFgYMFhYUBAAIXBENAAkBOwAJEAmgCQMgCYAJAjAJQAmQCdAJBAkJFxgHC7gBE7QMBAwDD7gBE0AWEBQAEE8MAQ8MHwwCDBAMEAgVEgMIEgA/PzMSOTkvL11xETMzEO0yETMQ7TIREgE5L11xcl5dMzPtMjI5Mi9eXXFyODNeXREzL11xcl5dODNeXRI5OREzETMxMCsrAF0BIRUhFSEVIRUhNSE1ITchNSEBIQkBIQL+ART+rgFS/q7+8P6wAVAC/q4BFP6UASEBDgESASECs5Kik+zsk6KSAs79rAJUAAAAAgCc/jkBogWuAAMABwA9tAcCqwQBuP/AQBAJDkgBQAlQCYAJkAmgCQUJuP/AQAsbHkgFAAUAAQQBAAA/LxI5OS8vAStdLysy7TIxMBMRIREBESERnAEG/voBBgKkAwr89vuVAwv89QACADX/GwQgBZMASwBdAMq5AFb/4LMKAE1XuP/gtAkKAEwfuP/gQAsJCgBMRhgJCgBMJLj/6EAgCQoATEooCQoATERRSUxIGDVIIgZIBQ5ISVkdIlRIP0m4/8BAHxIaSCIFST8/SQUiBCwYXy1ILEAOE0gsUURZHUQdADK4AQ9AEScQLeAtAi0tICcwJ0AnAycLuAEPtwDwBgEGBgAEAD8yL10Q7S9dMy9dEO0SOTkRMxEzAS8r7RDOERc5Ly8vLysQ7RE5ORDtEO0Q7RDtETk5MTArKysrACsrATIeAhcHLgMjIgYVFB4CFx4DFRQOAgceAxUUDgIjIi4CJzceAzMyNjU0LgInLgM1ND4CNy4DNTQ2ATQuAicOARUUHgIXPgMCP1eZeFEP7wcnOUkpcGkuTmc5VZdwQhozSS8pQy8aOni2fGenf1UV7QsuRFg1en4qVH5UP4ZtRx44TzAmRTMe6wHTIEdvTl1kMFFpOClINB4Fkx9CaEkZIjEfDztBJzUmGw0TMEpsUCxRRTYPEjA9TzJOf1oxHkRuUCUtPCQOQVAtOikhFA8tSGtOMVA/MBAQMUFQMJWk/MUnNikfDwtJRSc1JRsNAhEiNAAAAgAQBK8CmwWKAAMABwBjQEoQCQEgCVAJgAmwCeAJBQAJMAlgCZAJwAnwCQZBAIVfAwEDAweFBAUBjQRvAAEPAC8APwBfAH8A7wAGAEArPEgAQCEpSABAGh1IAAAvKysrXXEy7TIBL+0zL13tXl1xcjEwATUzFSE1MxUBwtn9ddYEr9vb29sAAAMAIP/wBcYFlgAZAC8AWQCBQFNHGAkKAExDGAkKAEwwxEU7O09PRV9Fb0UDRU9FTw4aww8AHwACAFsmww46NcpAVcpKUFBKQEBQQGBAA0BKAQ9KH0oC/0oBQEpASisfyBUEK8gHEwA/7T/tEjk5Ly9dcXJxETMvEO0Q7TMBL+0Q3l3tETk5Ly9dETMvEO0xMCsrARQOBCMiLgQ1ND4EMzIEFhIHNC4CIyIOBBUUHgIzMj4CJRQeAjMyPgI3Fw4DIyIuAjU0PgIzMh4CFwcuAyMiDgIFxjReg6G5ZGO5oIVeNDRehKG4ZJYBB8VxcGCm3n9Um4huUCtgpd1+f96mYPzKGzhUOSlAMCEKoBQ5VHRPaJhkMDBilWROdFM5E5wKIC8+KTpUNRkCw2S5oYNeNDReg6G5ZGS4oYReNHLE/vmWft2lYCxPb4ebVH/epmBgpt6BPmhLKhoqMxgvK1VEKT9xnFxgmms6JT9TLikYLiUWJ0hlAAIALQLVAvYFiwAyAEEAirkAHf/gQB8JCgBMBRgJCgBMAigJCgBMFOEVFQMJOOAo4CDwIAIguP/AQDQaHkgPIAEgQz/hbwN/AwIDQBIWSAM55gkJMxo/FAEPFJ8UAhRADxNIFBQP5BreLyMz5CwAuAEeAD8y7TIzP+0zLytxchESOS/tAS8rXe0Q3F0rXTLtMhE5L+0xMCsrKwEiJjU0PgI/ATU0LgIjIg4CByc+AzMyHgIdARQWMzI+AjcVDgEjIiYnIw4BJzI+Aj0BBw4DFRQWAQFhcy5OZzmTEBwmFhUlHhUDvggrS2pFQWlMKRIhBA4ODQQdPxtHUQUDIm8GIzcmFFwfNikYLgLVaWE8UDEVAQIqIy4bCwgVJB0JK0o3Hxw7WDztMDEBAgEBbQgKST1BSIMeLjkcGwIBBxUnISksAAAAAAIAXACNBBcDrAAIABEAcUBIA+sEAOsI7AbrHwIBXwJ/AgICQB0gSCACAQIM6w0J6xHsD+tAHwsBC0AdIEggCzALQAtgCwQfCwELDAPtCgsPAgEJAO0gDwbvABk/MxrtMjMzETMz7TIBGC9dXStxGu397dTtL10rXXHt/e3U7TEwJQE1ATMVAwEVIQE1ATMVAwEVAyf/AAEA7v4BAP1H/v4BAuz+AQCNAWlHAW8l/pL+lyMBaUcBbyX+kv6XIwAAAAEAVACNBFcDGQAFADtAKwGqBAcCDwAfAF8AbwCvAL8ABi8AfwC/AM8ABD8AjwCfAK8A3wAFAAKtA7IAP/3GXXFyAS8Q3u0xMCURITUhEQN3/N0EA40BrOD9dAAABAAg//AFxgWWABkALwA9AEYAlLkAOP/YQEEJCgBMOxgJCgBMMTw5QzPENDA9ED09OcQ+ND40Pg4aww8AHwACAEgmww4wNDwyyUNCyTVfNW81AjVAFxpIcDQBNLj/wEATGh9INEM1NUM0AysfyBUEK8gHEwA/7T/tEhc5Ly8vK10rcRDtEO05ETMBL+0Q3l3tETk5Ly8Q7TIvODMQ7TIROTkxMAArASsBFA4EIyIuBDU0PgQzMgQWEgc0LgIjIg4EFRQeAjMyPgIBAyMRIxEhMhYVFAYHEwM0JisBFTMyNgXGNF6DoblkY7mghV40NF6EobhklgEHxXFwYKbef1SbiG5QK2Cl3X5/3qZg/kWydbIBSpmYYE7V20tFhZBCQwLDZLmhg140NF6DoblkZLihhF40csT++ZZ+3aVgLE9vh5tUf96mYGCm3v7lATn+xwMvgXFedhn+sAI7OTz2RwAAAAH/7wWsBHwGCgADABGyAQACuQEcAAEAL+0BLy8xMAEhNSEEfPtzBI0FrF4AAgBaAxsC2wWRABMAJwBPuQAS/+i0CQoATAK4/+hALAkKAEwMGAkKAEwIGAkKAEwUrAAAHqwwCkAKYApwCpAKwAoGCiOuBQUZrg8EAD/tMy/tAS9d7TMv7TEwKysrKwEUDgIjIi4CNTQ+AjMyHgIHNC4CIyIOAhUUHgIzMj4CAtszV3VCQnVXMjJXdUJCdVcznhksOyMjPC0aGi08IyM7LBkEVkJzVTExVXNCQ3NVMDBVc0MjPS0ZGS09IyI9LhsbLj0AAAIAMQAABDQE9gALAA8AdUBFDwoOCgkBqgJADAUFAg4PBR8FLwVfBW8FfwUGDQMFBgICERANrQwCDgAErQVACQUHBQ7PBwEHQB0hSAfABQFfBQFABQEFAC9dXV3GK10rEQAzGhgQTf0y5i/tERIBOS8zxF9eXSsBEBjEGhBN/TIy9MQxMAERIxEhNSERMxEhFQE1IRUCouD+bwGR4AGS+/0EAwLD/qsBVd8BVP6s3/09398AAAEAMwK2An8FkgAhAEu5ABb/2EAqCQoATAjiGBgPIB8gAiAjDeIODh/iAAgAE18Nbw1/DQMNDQvkE94f5QDdAD/tP+0zL10REjkBL+0zL+0Qzl0yL+0xMCsTJz4FNTQmIyIHJz4DMzIeAhUUDgQHIRU1AhlLVFRDKicqVQrCBitIZkJHaUUiLERTTT8OAWoCtnk1UUA2MzgiKjFiBS5QPCIgOE0tNVBANTM0H4oAAAAAAQAsAqwCfgWSADUAbUBCIuEjMBYc4S0jFi0tFiMDCA/hADcJ4QgwFeQWFgwoDyKfIgL/IgEiQA8TSCIiH+Qo3gzkA4AJAVAJYAlwCQMJCQPfAD8zL11xEO0/7TMvK11xERI5L+05AS/tEN7tEhc5Ly8vEO0SORDtMTABFAYjIi4CJzceATMyNjU0LgIrATUzMj4CNTQmIyIGByc+AzMyHgIVFAYHFR4DAn6WilRxRyEFvQU3NjE1GykxFjgzFy0kFy4rKjMFugYyTWM5RGZDIklPLUEpFAN/Y3AkO0onDC0wLzEfJRMGfggUIxsnLCwtDDNNMxkdM0UnQFsQAgUfLjkAAAABAFcEnwJVBd4ABQAqQBwCggOEBYMAAowPBQEPBS8FPwVfBX8FnwXvBQcFAC9dce0BL+397TEwEzUTIRUBV/wBAv6sBJ8fASAr/uwAAQCG/lYEIQQ6ACcAR0AXAx9G7yL/IgIiKRUJEUbgEvASAuASARK4/8BAEQkMSBIgEw8SGxpQDAMJFgAVAD8/MzPtPz8zAS8rXXHtMjIQ3nHtMjEwIS4BNSMOAyMiJicjHgEVESERIREUHgIzMj4CNREhERQeAhcDFQMKAxMrMTohNFEXBAMB/ucBGRAoQzQyRCoSARkBAwMBF04rMUAlDjAqIDcc/oMF5P2jQGhLKS1Rc0YCQvy4IklDNg4AAAAAAQBH/vgELwWBABMAT0ArDggJAE0FlwAGAQYGAU8MXwwCDBMCl58BATABYAGAAQMBAAcQBwIHBwEABLgBF7MRAwYBAC8zP+0yEjkvXQEvXV3tMy9dEjkvXe0xMCsBESMRIxEjESIuAjU0PgIzIRUDrJzDm1GFYDUyX4pYAnUE8voGBfr6BgO+LViGWFSFXTKPAAAAAAEAjQITAa0DRAADABZACwOWIAAwAAIAAZsAAC/tAS9d7TEwExEhEY0BIAITATH+zwAAAAABAGD+VwH0AAAAGQDMuQAZ/9izCgBNArj/6EAlCgBNFEAJAE0WFxcVFBQHDogLAEsAAgA0BwELBwEKBxQbJBsCG7j/wEAvX2RI4BsBAiAbMBtQG2AbBAAbMBtgG3AbBDsAG3AboBuwGwSAG7AbwBvgG/AbBRu4/8CzU1hIG7j/wLNESkgbuP/AQCE1OEgfGwEAGwGQG8Ab8BsDLxsBABsBCBcREQUVFQuSBRsAP+0/EjkvzQFeXV1dcXErKytxcl5dcV9xK3IvXl1dL13tEjkvMzMRMzEwKysrBRQOAiMiJzUeATMyNjU0JiMqAQc3MwceAQH0H0d0VS04GSoRSz44Qg0ZDj6PIV5b6ydGMx4GdgUCJSAjIgKsUgVSAAEAUgK2AmoFhgAKAFS5AAX/4EAgERVIAyARFUiPCQEJCQjgAgQBAQYCAgsMBSAEMAQCBAO4/+BACwsQSAMG3AgB5ADdAD/tMj8zK81dMhESATkvMzMvMxDtMi9dMTAAKysTNTMRBzU3MxEzFVK4rbSvqgK2eQHUbHp1/al5AAAAAgAtAtUCyQWLABMAJwBRuQAR/+i0CQoATA24/+hAKQkKAEwHGAkKAEwDGAkKAEwU4g8AAQApHuJ/CgEKQBIWSAoZ5Q/eI+UFuAEeAD/tP+0BLytd7RDeXe0xMAArKysrARQOAiMiLgI1ND4CMzIeAgc0LgIjIg4CFRQeAjMyPgICyStVflRQe1QrKVN+VFh/USbIESExISEzIxMTIzAdITQjEwQxTYBcMzNbgE5Lf1w0NFx/SztOLxMUL046PFAwFBQwUAAAAAACAF0AjQQYA6wACAARAHFAJAvrD+wJDusNEeuwCQEgCYAJAgkC6wbsAAXrBAjrQIAAsAACALj/wEAcCxFIHwABABEI7RAPCwYHCwMOBe0gEA8LCwYC7wAZPxEzETMzGu0yFzMRMzPtMgEYL10rcRrt1O0Q/e0vXXHt1O0Q/e0xMDc1AQM1MwEVATM1AQM1MwEVAV0BAP7uAQD/ANsBAP7sAQL+/o0jAWkBbiX+kUf+lyMBaQFuJf6RR/6X//8AXgAABksFhhAmAHkMABAnAiAC0AAAEQcCmgOy/UsAGkAPAwIRGAFwDAFADAEQDAEMEV1dXTUAPzU1//8AXv//BkwFhhAmAHkMABAnAiACvAAAEQcAcgPN/UkAB7ICDxgAPzUAAAD//wBnAAAGSwWSECcCIALQAAAQJwKaA7L9SxEGAHM7AAAaQA8BAgYYAHABAUABARABAQERXV1dNQA/NTUAAgBy/qQEgQQ6ACMAJwBXtSIYCQBNA7j/8EAfCQBNCiSWCScnABmWGikRliAAMAACABEfCgomHxkZFLoBFQAfARuzJp0nDwA/7T/tMy8REjkvEjkBL13tEN7tETkvM+0yMTAAKwErNzQ+BjchDgUVFBYzMj4CNwUOAyMiLgIBESERciM6Sk5LPCYCAQsFP1pmVzlzajNWQSoGAR0MS4K9fXi8g0UCt/7fOEJkTz84Nj1JMFV4W0dKVj1YZh84UDAMWZx0RDhplgRf/vIBDgAA//8AMwAABZEHFxImACQAABEHAqEBVgAAABW0AhUFJgK4/8q0FhkEByUBKzUAKzUA//8AMwAABZEHFxImACQAABEHAqIB5gAAABNACwIVBSYCWhUYBAclASs1ACs1AAAA//8AMwAABZEHKxImACQAABEHAqMBjQAAABNACwIWBSYCABsVBAclASs1ACs1AAAA//8AMwAABZEHHxImACQAABEHAqYBjQAAABNACwIVBSYCACAwBAclASs1ACs1AAAA//8AMwAABZEG1RImACQAABEHAqUBjwAAABdADQMCFQUmAwIBGRcEByUBKzU1ACs1NQAAAP//ADMAAAWRBw4SJgAkAAARBwFQAb4AogAWQAwDAjgDAwIBHxUEByUBKzU1AD81NQACAAQAAAewBYEADwAYAJJAWwkNWgAYABcCAwUBUgMRA14EBRQEBAURBBsHASsLOwtLCwMACwcHCwADBA4ajxoBAj8aXxpvGgMEAl8XDF8JXwlvCY8J3wn/CQXvCQEXCRcJDQgRXwUDDV8DABIAPzLtP+0yEjk5Ly9dcRDtEO0BL11fcRDOERc5Ly8vXXESOYcQK4crxBDAwBEBMxgQ7TIxMCERIQMhASEVIREhFSERIRUBIw4DBwMhA6P+Pqz+zwK8BMf9QwJ//YEC5vvzPQQaHh0HvwFcAWj+mAWB4/6d3f6F4wSoCThDPg/+bwAAAP//AFT+VwWPBZYSJgAmAAARBwB4AekAAAALtgEhMSoQBiUBKzUAAAD//wCJAAAFBgcXEiYAKAAAEQcCoQE1AAAAFbQBDAUmAbj/w7QNEAAKJQErNQArNQD//wCJAAAFBgcXEiYAKAAAEQcCogGuAAAAE0ALAQwFJgE8DA8ACiUBKzUAKzUAAAD//wCJAAAFBgcrEiYAKAAAEQcCowFzAAAAE0ALAQ0FJgEBEgwACiUBKzUAKzUAAAD//wCJAAAFBgbVEiYAKAAAEQcCpQFzAAAAF0ANAgEMBSYCAQAQDgAKJQErNTUAKzU1AAAA////2AAAAdUHFxImACwAABEGAqGBAAAVtAEEBSYBuP+6tAUIAAIlASs1ACs1AAAA//8AaAAAAmYHFxImACwAABEGAqIRAAATQAsBBAUmAUoEBwACJQErNQArNQD///+rAAACjAcrEiYALAAAEQYCo8YAABW0AQUFJgG4//+0CgQAAiUBKzUAKzUAAAD////XAAACYgbVEiYALAAAEQYCpcgAABdADQIBBAUmAgEACAYAAiUBKzU1ACs1NQAAAgAIAAAFcQWBABAAIQB1QE4fEAkKAEwUEAkKAEwaGhwRWwAjgCMBGBxaBgoGCAgGGwhfGC8JfwmvCQMJQDM2SAlAKzFICUAkKUgJQB0iSAlAFhpICQkcF18LAxxfBhIAP+0/7RI5LysrKysrXTPtMgEvMy8RMxDtMnEQ3u0SOS8xMCsrARQCDgEjIREjNTMRITIEFhIFNC4CKwERIRUhETMyPgIFcWq4+5H9xoGBAf6kARLGbv7XQ3inZdEBZP6c+lmXbz8Cy7D+9bRcAlLbAlRSqv76tHuvcDX+k9v+lT16tQD//wCJAAAFPQcfEiYAMQAAEQcCpgGOAAAAE0ALARQFJgEAHy8IEiUBKzUAKzUAAAD//wBU/+wF4wcXEiYAMgAAEQcCoQHMAAAAE0ALAigFJgIGKSwKACUBKzUAKzUAAAD//wBU/+wF4wcXEiYAMgAAEQcCogIaAAAAE0ALAigFJgJUKCsKACUBKzUAKzUAAAD//wBU/+wF4wcrEiYAMgAAEQcCowHFAAAAFbQCKQUmArj//7QuKAoAJQErNQArNQD//wBU/+wF4wcfEiYAMgAAEQcCpgG+AAAAFbQCKAUmArj/+LQzQwoAJQErNQArNQD//wBU/+wF4wbVEiYAMgAAEQcCpQHGAAAAGbYDAigFJgMCuP//tCwqCgAlASs1NQArNTUAAAEAVgCoBFYEqgALAH25AAT/6EAXFCFIIwQzBEMEAwoYFCFILAo8CkwKAwe4/+hAOxQhSCMHMwdDBwMBGBQhSCwBPAFMAQMEIAowClAKAwoHEAEgAUABYAFwAZABwAEHAAEgAaABwAHwAQUBuP/AtA0QSAGyABk/K11xMwEvXTMxMF0rXSsAXStdKxMJATcJARcJAQcJAVYBZP6gngFgAWCe/qABYJ7+oP6cAUYBZgFgnP6iAWCe/p7+oqABYv6aAAMAVP+3BeQFwQAaACYAMgDouQAw//BAEwoATSoQCQBNJBAKAE0kCAkATR64//hACQkATRkYCQBNELj/8LMKAE0QuP/oQAoJAE0PIAkKAEwMuP/wQA4JAE0CEAoATQIgCQBNAbj/6LMKAE0BuP/wQAoJAE0ZEAkKAEwMuP/oswoATQy4//BAOwkATR4rHyoEJxtbDwwZAQQEDhI0J1sAMAQBDwQfBAIEHyoeKwQuIl8XDA8BGQQXCRoaFxMuXwkNDQkEAD8zLxDtPzMvERIXORDtERc5AS9dXTPtEN4yERc57REXOTEwACsrKwErKysrKysrKysrKysrKxc3JgI1NBI2JDMyFhc3MwcWEhUUAgYEIyInBwE0JicBHgEzMj4CJRQWFwEuASMiDgKTmm1sXbUBCaxnsUpSwY5wcmK4/van1JRbA2ErK/3jK2s/bJ1lMPzGKSsCGy1mPmebaDRJ2mMBIbKlAQq7ZScjdcte/uO0pf7ywGhNgQMPZKU+/PwaHUuFuGxjqEEDABkaRYCzAP//AHv/7AVKBxcSJgA4AAARBwKhAUkAAAAVtAEaBSYBuP+8tBseBRQlASs1ACs1AP//AHv/7AVKBxcSJgA4AAARBwKiAfkAAAATQAsBGgUmAWwaHQUUJQErNQArNQAAAP//AHv/7AVKBysSJgA4AAARBwKjAYsAAAAVtAEbBSYBuP/+tCAaBRQlASs1ACs1AP//AHv/7AVKBtUSJgA4AAARBwKlAY4AAAAXQA0CARoFJgIBAB4cBRQlASs1NQArNTUAAAD//wAjAAAFNQcXEiYAPAAAEQcCogG1AAAAE0ALAQkFJgFfCQwECCUBKzUAKzUAAAAAAgCJAAAFEAWBABAAGwBCQCcRWwAdFgsHWiAIMAgCCAZfFhVfC18WbxYCXwtvCwIWCxYLBwkDBxIAPz8SOTkvL11dEO0Q7QEvXe0yMhDe7TEwARQOAiMhESERIRUhMh4CBTQmIyERITI+AgUQPX7Chf6i/tkBJwFSh8aCP/7Xg4P+zwE5Ql8/HgLhW6V8Sv7lBYHpP3OiZ258/iUkQVgAAAEAj//sBKkFzAA/AIe5AD7/8EALCQoATBsQCQoATAK4//BALAkKAEw5RhgfRjIIQAsOSDJACQ9ICBgyMhgIAycRRgBBn0EBUEEBJkbQJwEnuP/AsyQoSCe4/8BAEgkMSCcROR8DBSJQLQAnDk8FFgA/7cQ/7RIXOQEvKytd7V1dEN7tEhc5Ly8vKysQ7RDtMTArKysBFA4CIyImJzUeAzMyNjU0LgQ1ND4ENTQmIyIGFREhETQ+AjMyHgIVFA4EFRQeBASpLF+SZkeBPhg8Pj0ZUUoyS1hLMiEyOTIhXVhnbP7nPHu6fnKobTUhMjsyITJKWEoyAThJelgxFBfOCxURCkU5LkQ7OUlfQi5FOjI1PihBTn+N/AsD72+xe0I2W3pENlVENi0pFBwxN0FVcf//ADT/7AR4Bd4SJgBE+AARBwBDAK4AAAAVtAJFESYCuP+ZtEZJBSklASs1ACs1AP//ADT/7AR4Bd4SJgBE+AARBwB0ASAAAAATQAsCRREmAiBFSAUpJQErNQArNQAAAP//ADT/7AR4BfkSJgBE+AARBwFLAMcAAAAVtAJGESYCuP/itEtFBSklASs1ACs1AP//ADT/7AR4BcQSJgBE+AARBwFSALAAAAAVtAJFESYCuP/StFBgBSklASs1ACs1AP//ADT/7AR4BYoSJgBE+AARBwBpANcAAAAZtgMCRREmAwK4/9e0SUcFKSUBKzU1ACs1NQD//wA0/+wEeAaVEiYARPgAEQcBUAEKACkAGbYDAkoRJgMCuP/ZtE9FBSklASs1NQArNTUAAAMAQv/sBsgETgA9AEwAVQCvQA0PGAkKAEwLGAkKAEwmuP/gQCYJCgBMAyZSMEcTREQNLzhGOTlTRr8vzy/fLwMvV19XASBXAR5HH7j/wEA3FRhIHx9KR08NXw1vDQMNRDBRE1JSPk0ZUSQpJB8eLx5/Ho8eBB4eJBA1Pk8IEDggOAI4OAAIFgA/MzMvXRDtMj8zL10RMxDtMhI5LzPtMgEvXe0zLyvtXV0Q3nHtMy/tERI5LzPtMjk5MTAAKwErKwUiJicOAyMiLgI1ND4CPwE1NC4CIyIOAgclPgMzMhc+ATMyHgIdASEUHgIzMjY3BQ4DJTI+Aj0BBw4DFRQWASIOAgchLgEE5ZfcPx1NZX9PT35YL0V4oFvwFis/KCU7KhsF/tsMQXKmctl0Ra1ggLV0Nv1KGjdVO0peFAEJEkFsofyYOVxCI5gwVUAmSwMzK0s3IgIBpAhuFHF0MlQ9IitTek5gglElAgQ3O08yFQ4jOy0OR3VWL2s5Mlmg34cTQXFTLz9CFy5oVznEMU9lMy0CAgsjQjlNSwLtHT9kRoODAAAA//8AUP5XBDcEThImAEYAABEHAHgBIwAAAAu2AQkoIQUcJQErNQAAAP//AFD/7AQtBd4SJgBIAAARBwBDAN0AAAAVtAIoESYCuP/ftCksBQ8lASs1ACs1AP//AFD/7AQtBd4SJgBIAAARBwB0AUsAAAATQAsCKBEmAmIoKwUPJQErNQArNQAAAP//AFD/7AQtBfkSJgBIAAARBwFLAN8AAAATQAsCKREmAhEuKAUPJQErNQArNQAAAP//AFD/7AQtBYoSJgBIAAARBwBpAPQAAAAXQA0DAigRJgMCCywqBQ8lASs1NQArNTUAAAD////AAAABvQXeEiYA8QAAEQcAQ/9+AAAAFbQBBBEmAbj/obQFCAACJQErNQArNQD//wByAAACcAXeEiYA8QAAEQYAdBsAABNACwEEESYBUwQHAAIlASs1ACs1AP///60AAAKOBfkSJgDxAAARBgFLrQAAE0ALAQURJgEACgQAAiUBKzUAKzUA////2AAAAmMFihImAPEAABEGAGnIAAAXQA0CAQQRJgIBAAgGAAIlASs1NQArNTUAAAIAUP/uBJMF3wAnADUAp7kAAv/4QAsJCgBMHEAJCgBMAbj/2LQJCgBMJbj/8LQJCgBMH7j/0EAYCQoATBguKEcGACUbHgQhJw8cHxwCHBwhuP/AQCwJD0ghJyEnEAY3LkcQJR4AGwQcJyYmIR0cGCtPFVAVYBUCHBUcFSEAM08LFgA/7T85OS8vXRDtOREzETMvMxIXOQEv7RDOETk5Ly8rMy9dERIXORDtETkxMCsAKwErACsrAR4DHQEUDgIjIi4CNTQ+AjMyFhcuAScFNTcuASchHgEXJRUDNCYjIgYVFB4CMzI2A1hFdFQuRInOiYTKikdDiM6KLlobIkYu/tymOYVEASUoUScBDGR+eHyEI0BaNn2GBPJGobXKbwR6zJNSSYO3bmu1hEoRD0huNXq4Ri5YKhQuHHG8/Lqgj5KdUHNLI5AAAP//AIcAAARkBcQSJgBRAAARBwFSAQoAAAATQAsBJBEmAQwvPxMiJQErNQArNQAAAP//AFD/7ASTBd4SJgBSAAARBwBDAQYAAAAVtAIkESYCuP/VtCUoCgAlASs1ACs1AP//AFD/7ASTBd4SJgBSAAARBwB0AXoAAAATQAsCJBEmAl4kJwoAJQErNQArNQAAAP//AFD/7ASTBfkSJgBSAAARBwFLAQAAAAAVtAIlESYCuP//tCokCgAlASs1ACs1AP//AFD/7ASTBcQSJgBSAAARBwFSAPgAAAAVtAIkESYCuP//tC8/CgAlASs1ACs1AP//AFD/7ASTBYoSJgBSAAARBwBpARwAAAAXQA0DAiQRJgMCACgmCgAlASs1NQArNTUAAAAAAwAxAKoENASqAAMABwALAE1AKAYOAgUBDg8FARMDBQEKAqoJAQEMDQmtQAgOBAEFDgCtoAEBAQStBbIAP+3WXe0rABgQTfYa7RESATkvxP3EEMZfXl0rARgQTeYxMAE1MxUBNSEVATUzFQG67v2JBAP9hu4Dwenp/njg4P5x6ekAAAAAAwAB/8kE2gRtABsAIwAvAIC5ABr/0EARCQoATAwwCQoATAcgCQoATBW4/9BACwkKAEwIIAkKAEwWuP/oswoATRa4/+BAKAkATScfKB4EHCRHGRYICwQOGAAxHEcKDigeJx8EKyFPFxMQK08JBRYAPzPtPzPtERc5AS8z7RDeMhEXOe0RFzkxMAArKysrKwErKwEUDgIjIiYnByM3LgE1ND4CMzIWFzczBx4BBRQXASYjIgYFNCYnAR4BMzI+AgSTRYrOiWOhQHG3xTs7Q4jOimijP2W4uDs2/OQRAZc8bHyEAfYICP5pIFIyPmFCIgIefM6VUy4rfNdJwXR5zZZUKyhyzkrEc1xHAc1FsL8vUSL+NCUjK1qM//8Af//sBFwF3hImAFgAABAHAEMA2QAA//8Af//sBFwF3hImAFgAABAHAHQBeAAA//8Af//sBFwF+RImAFgAABAHAUsA/AAA//8Af//sBFwFihImAFgAABAHAGkBGgAA//8AEP5XBGgF3hImAFwAABAHAHQBRgAAAAIAj/5XBI8FzAAiADIAT0ARI0fPEN8QAhA0KwEhRtAiASK4/8CzJChIIrj/wEAXCQxIIjBPGhUWJk8HC0A1O0gLECEbAAAAPz8/KzPtPzPtAS8rK13tMjIQ3nHtMTATIREUBgcGBzM+ATMyHgIVFA4CIyIuAicjHgMVESEBNCYjIg4CFRQeAjMyNo8BGQEBAQEEM7J1Z5ZhLzFmnWswX1ZJGgYBAgIB/ucC229wKlNBKShBUipsdQXM/jIePBgcGmtcUI7DdHXGkFEULUk2BSg1Oxn+YQOxrKYgT4ZlY4NOIKUA//8AEP5XBGgFihImAFwAABAHAGkA8QAA//8AMwAABZEGqRImACQAABEHAU0BjAFOABNACwIXBSYCABUWBAclASs1ACs1AAAA//8APP/sBIAFWxImAEQAABEHAU0A8wAAABW0AkcRJgK4/+u0RUYFKSUBKzUAKzUA//8AMwAABZEHEBImACQAABEHAqgBhgAAABNACwIVBSYCARomBAclASs1ACs1AAAA//8APP/sBIAF4hImAEQAABEHAU4BGwAAABW0AkURJgK4/+a0SlYFKSUBKzUAKzUA//8AM/5iBZEFgRImACQAABEHAVEDtQALAA65AAL/p7QgIAcHJQErNf//ADz+VwSABE4SJgBEAAARBwFRAmEAAAASswIPUAG4/2S0UFApKSUBK101//8AVP/sBY8HFxImACYAABEHAqICNQAAABNACwEqBSYBmSotEAYlASs1ACs1AAAA//8AUP/sBDcF3hImAEYAABEHAHQBZwAAABNACwEhESYBeSEkBRwlASs1ACs1AAAA//8AVP/sBY8HKxImACYAABEHAqMBzAAAABNACwErBSYBMDAqEAYlASs1ACs1AAAA//8AUP/sBDcF+RImAEYAABEHAUsA5gAAABNACwEiESYBEychBRwlASs1ACs1AAAA//8AVP/sBY8G2hImACYAABEHAU8BvgEOABNACwEqBSYBISosEAYlASs1ACs1AAAA//8AUP/sBDcFzBImAEYAABEHAU8BBAAAAAu2ARUhIwUcJQErNQAAAP//AFT/7AWPBysSJgAmAAARBwKkAbgAAAATQAsBKgUmARwsMhAGJQErNQArNQAAAP//AFD/7AQ3BfkSJgBGAAARBwFMANYAAAATQAsBIREmAQMjKQUcJQErNQArNQAAAP//AIkAAAVxBysSJgAnAAARBwKkAWYAAAAVtAIaBSYCuP+/tBwiBgAlASs1ACs1AP//AFT/7AXBBcwQJgBHAAARBwKfBFsASwASQAoCQQACeEBAICAlASs1AD81//8ACAAABXEFgRAGAJAAAAACAFT/7ATZBcwALAA9AHxANywsGSkQAC1GBwQEA98HAQdAJChIBz+PPwE3R8AZ0BkCMBkBGQYrUiwDLDJRHiMeAB4QHiAeAx64/8BAEQ4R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HLj/gLMwMEgcuP/Asy8vSBy4/4CzLi5IHLj/gLMtLUgcuP/AsywsSBy4/8CzKipIHLj/QLMpKUgcuP+AsygoSBy4/8CzJydIHLj/wLMkJEgcuP+AsyMjSBy4/4CzIiJIHLj/wLMhIUgcuP/Asx8fSBy4/8CzHh5IHLj/gLMdHUgcuP/AsxwcSBy4/8CzGxtIHLj/wLMZGUgcuP/AsxYWSBy4/8CzFBRIHLj/wLMTE0gcuP/AsxERSBy4/8CzEBBIHLj/gLMPD0gcuP/Asw4OSBy4/8CzDAxIHLj/gLMJCUgcuP/AsggISCsrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKysrKwErNQA/NQAA//8AxQITAeUDRBIGApg4AP//AC4AAAaDBYIQJwAoAX0AABEHAVT/df+eACyzAQ4DAbj/bkAWDw8BASUAoAABjwABTwABPwABLwABABFdXV1dXTUrNQA/Nf//ACQAAAa1BYIQJwArAXgAABEHAVT/a/+eACyzAQ4DAbj/aUAWDw8EBCUAzwABrwABTwABPwABLwABABFdXV1dXTUrNQA/Nf//ACQAAANBBYIQJwAsAZEAABEHAVT/a/+eADyzAQYDAbj/UEAiBwcAACUA8AAB7wABzwAB3wABjwABfwABQAABPwABAAABABFdXV1dXV1dXV01KzUAPzX////m/+wGQwWWECYAMmAAEQcBVP8t/54AQ7QCKgMCKLj/wLIJEUi4/zJAICgoCgolAQBvAAFvAAFfAAFPAAE/AAEPAAH/AAFgAAEAEV1dcXFxcXFxNTUrKzUAPzUAAAD//wCAAAAHSQWCECcAPAIUAAARBgFUx54ATLYBCwMBAAwBuP+PQCsMDAQEJQD/AAHQAAHPAAG/AAGQAAGPAAF/AAFQAAFPAAE/AAEQAAEPAAEAEV1dXV1dXV1dXV1dXTUrXTUAPzUAAP///9AAAAZhBZYQJgF2SgARBwFU/xf/ngBFQBABOAMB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AV8BlP+0AV8CD/+PAWEAD/8fAWEAEf8fAWEBX/8hAWEBYv8hAWEBaf8hAWEBfP++AWEBhv++AWEBlwBeAWIBZv/JAWIBbf/JAWIBcf9WAWIBcv9GAWIBeP9GAWYBX//JAWYBYv/JAWYBaf/JAWYBcv/HAWYBeP/HAWgBZv+iAWgBbf+iAWgBc/+iAWgBef/RAWgBfv/RAWgBgf/RAWgBg//RAWgBhf/RAWgBi//RAWgBjP/RAWgBkP/RAWgBk//RAWgBlv/RAWgBmf/RAWgBm//RAWkBZv/JAWkBbf/JAWkBcf9WAWkBcv9GAWkBeP9GAW0BX//JAW0BYv/JAW0Baf/JAW0Bcv/HAW0BeP/HAW8AD/76AW8AEf76AW8BX/9oAW8BYv9oAW8Baf9oAXABjf/dAXABkf/dAXEAD/8fAXEAEP+PAXEAEf8fAXEAHf8fAXEAHv8fAXEBXgDyAXEBX/9oAXEBYv9cAXEBZv/bAXEBaf9oAXEBbf/bAXEBc//JAXEBdv/bAXEBef9oAXEBev9oAXEBfv9oAXEBgP9oAXEBgf+sAXEBgv9oAXEBhP9oAXEBhv/bAXEBif9oAXEBiv9oAXEBjP9oAXEBkP9oAXEBkv9oAXEBk/9oAXEBlP+FAXEBlf9oAXEBlwBcAXEBmP9oAXEBmf9oAXEBmv9oAXIAD/8fAXIAEP+PAXIAEf8fAXIAHf9oAXIAHv9oAXIBXgEAAXIBX/9GAXIBYv9GAXIBZv+yAXIBaf9GAXIBbf+yAXIBc/+yAXIBdv+yAXIBef9oAXIBe/+0AXIBfP+0AXIBfv9oAXIBgP+sAXIBgf+0AXIBhP+0AXIBhv+0AXIBh/+0AXIBif+0AXIBjP9oAXIBkP9oAXIBk/9oAXIBlwBcAXIBmf9oAXMBX//JAXMBcf/JAXMBcv/HAXMBeP/HAXQBlv/lAXQBm//lAXUBef/bAXUBfv/bAXUBgf/bAXUBjP/bAXUBkP/bAXUBk//bAXUBlv/bAXUBmf/bAXUBm//bAXYBcv/HAXYBeP/HAXgBXgEAAXgBX/9GAXgBYv9GAXgBZv+yAXgBaf9GAXgBbf+yAXgBc/+yAXgBdv+yAXgBef9oAXgBe/+0AXgBfP+0AXgBfv9oAXgBgf+0AXgBhP+0AXgBhv+0AXgBh/+0AXgBif+0AXgBjP9oAXgBkP9oAXgBk/9oAXgBlwBcAXgBmf9oAYEBjf/HAYEBkf/HAYEBlP+2AYMBef+NAYMBe//PAYMBfv+NAYMBgP++AYMBgf+0AYMBhP/PAYMBhf+0AYMBhv/PAYMBh//PAYMBiv++AYMBjP+NAYMBjf+0AYMBkP+NAYMBkf+0AYMBk/+NAYMBlv+NAYMBmf+NAYMBm/+NAYcBef+8AYcBfv+8AYcBgf+8AYcBg/+8AYcBhf/jAYcBi/+8AYcBjP+8AYcBj/+8AYcBkP+8AYcBk/+8AYcBlv+8AYcBmf+8AYcBm/+8AYgBef/nAYgBff/hAYgBfv/nAYgBgf/nAYgBg//nAYgBi//nAYgBjP/nAYgBj//nAYgBkP/nAYgBkv/hAYgBk//nAYgBlv/nAYgBmP/hAYgBmf/nAYgBmv/hAYgBm//nAYsBef/nAYsBfv/nAYsBgf/nAYsBg//nAYsBi//nAYsBjP/nAYsBj//nAYsBkP/nAYsBk//nAYsBmf/nAYwBjf/HAYwBkf/HAYwBlP+2AY0Bef/HAY0Bfv/HAY0Bgf/HAY0Bg//HAY0BiP+0AY0BjP/HAY0Bj//HAY0BkP/HAY0Bk//HAY0Blv/HAY0Bm//HAY4Bjf/HAY4Bkf/HAZEBef/HAZEBfv/HAZEBgf/HAZEBg//HAZEBjP/HAZEBj//HAZEBkP/HAZEBk//HAZEBlv/HAZEBm//HAZMBiP/nAZMBjf/HAZMBkf/HAZMBlP+2AZQBef+2AZQBfv+2AZQBgf+2AZQBg/+2AZQBjP+2AZQBj/+2AZQBkP+2AZQBk/+2AZQBlv/VAZQBmf+2AZQBm//VAZYBjf/HAZYBkf/HAZYBlP/VAZkBjf/HAZkBkf/HAZkBlP+2AZsBjf/HAZsBkf/HAZsBlP/VAZ8AD/8ZAZ8AEf8AAZ8AHf/lAZ8AHv/lAZ8AbP+yAZ8Ae/+yAaUCD/8zAaYCD/8zAawBsABMAawBtwAZAawBuv/lAawBu//lAawBvf/NAawBvv+aAawBv/+yAawBwP/NAawBw/9kAawByf/NAawBzAAZAawBzf/lAawB3f/lAawB3v/lAawB6QAZAawCD/+YAa0BrP+yAa0Bsv/NAa0Bs//lAa0Bt//NAa0Bvf/lAa0Bvv/NAa0Bv//NAa0BwP/lAa0Bwf/NAa0Bw/+yAa0Bxv+yAa0Byf/NAa0By//NAa0B3//lAa4BrP+aAa4BsP/lAa4Bsv+yAa4Bs//lAa4Bt//NAa4Buv/NAa4Bvf+yAa4Bvv+yAa4Bv/+yAa4BwP/NAa4Bwf+yAa4Bw/+yAa4Bxv+aAa4By//NAa4B3v/lAa4B4f/lAa4B4/+yAa8AD/8ZAa8AEf8AAa8AHf/lAa8AHv/lAa8AbP+yAa8Ae/+yAa8BrP9/Aa8BsP/NAa8Bt//NAa8Buv/lAa8Bvf/lAa8BzP/lAa8Bzv/NAa8B0P+yAa8B0f+YAa8B1P/NAa8B1/+aAa8B2P+yAa8B2f/NAa8B2v+aAa8B3P+yAa8B3/+yAa8B5/+yAa8B6P+yAa8B6v+yAa8B6/+yAbABswAZAbABvwAZAbABwP/lAbABw//lAbAB0QAZAbAB0wAzAbAB2gAZAbAB3wAZAbIBswAZAbIBuv/lAbIBvf/NAbIBvgAzAbIBvwAzAbIBwwAZAbIBxgBMAbIBzAAZAbIB2v/lAbMBsv/NAbMBt//NAbMBuv/lAbMBvf/NAbMBvv+yAbMBv/+yAbMBwP/NAbMBw/+yAbMBy//NAbYBswBMAbYBvf/lAbYBvgAzAbYBvwAzAbYBwP/lAbYBwwAzAbYByQAZAbYBzAAZAbYB0wAZAbYB3f/lAbcBzAAzAbgBzAAZAbgB3f/lAbgB4//lAboBrP/NAboBsP/lAboBsv/lAboBt//NAboBv//NAboBwf+yAboBy//lAboB0P/NAboB1//lAbwAD/7lAbwAEf7NAbwAHf/lAbwAHv/lAbwBrP9MAbwBsP9/AbwBsv/lAbwBs//lAbwBt/9/AbwBuP/lAbwBuv/lAbwBvf/NAbwBvv/lAbwBv//lAbwBwP/lAbwBwf+yAbwBy//NAbwBzP/lAbwB0P9/AbwB0f/NAbwB2v/NAbwB6//lAb0BrP/NAb0BsP/lAb0Bs//lAb0Bt//NAb0BuP/lAb0Buv/NAb0Bvv/NAb0Bv//lAb0Bwf+yAb0Bw//NAb0Bxv/lAb0Byf/lAb0BzAAZAb0Bzf/lAb0B0gAZAb0B3f/lAb0B4P/lAb0B4//lAb4AD/8zAb4AEf8ZAb4AHf/lAb4AHv/lAb4AbP/NAb4BrP9/Ab4BsP/NAb4BsgAzAb4Bt//NAb4Buv/NAb4BwP+yAb4By//lAb4BzP/NAb4Bzv+yAb4B0f+aAb4B1P+yAb4B1v+yAb4B1/9/Ab4B2P+YAb4B2v9/Ab4B2//lAb4B3P+yAb4B3f9/Ab4B3/+yAb4B4f+yAb4B5f/lAb4B5//lAb4B6P/lAb4B6v/lAb4B6//NAb8AD/8ZAb8AEf8AAb8AHf/NAb8AHv/NAb8AbP+yAb8Ae/+yAb8BrP9mAb8BsP+YAb8Bt/+yAb8Buv/NAb8BwP+yAb8Byf/lAb8By//NAb8Bzf/NAb8Bzv+yAb8Bz/+yAb8B0P9/Ab8B0f9/Ab8B0v/lAb8B0/+aAb8B1P+yAb8B1f+yAb8B1v+yAb8B1/9/Ab8B2P+aAb8B2f+yAb8B2v9/Ab8B2/+yAb8B3P+yAb8B3f9/Ab8B4f/NAb8B4v+yAb8B5P+yAb8B5f+yAb8B6v+yAb8B6/+aAcABrP/NAcABsP+YAcABt/+yAcABvv+yAcABv/+yAcABwP/lAcABw//lAcABy//LAcAB1//NAcEBs//lAcEBuv/LAcEBvf+yAcEBwP+yAcEByf/NAcEB2v/lAcEB3//lAcIBzABMAcIB0QAZAcIB2gAZAcUBzAAZAcYBy/+yAcYCD/8zAcgBrP/NAcgBsP/lAcgBsv+yAcgBs//NAcgBt/+yAcgBuP/NAcgBuv/lAcgBvf/NAcgBvv8xAcgBwf+YAcgBw/9mAcgByf+yAcgBy/+yAcgCD/9mAckBsP/NAckBsv/NAckBs//lAckBt/+yAckBwP/lAckBwf/NAckBy//NAckB0P/lAckB0gAZAckB1//NAcoBrP/NAcoBsP/NAcoBsv/NAcoBt/+yAcoBvf/lAcoBvv/NAcoBwf+yAcoBw//lAcoB0P/NAcoB0gAZAcoB1//NAcwB0wAZAcwB4//NAc0B0P/NAc0B0v/lAc0B0//lAc0B1//NAc0B2P/lAc0B3f/lAc0B3//lAc0B4f/NAc0B4//NAc0B5v/lAc0B6f/lAc0B6//lAc4BzP/lAc4Bzf/lAc4B0f/lAc4B0v/lAc4B1//lAc4B2P/lAc4B2v/lAc4B3f/NAc4B3v/lAc4B3//NAc4B4P/lAc4B4/+yAc4B5v/NAc4B6//lAc8AD/9MAc8AEf8zAc8B0P+yAc8B1//NAc8B2v/lAc8B3f/lAdAB0wAZAdAB3f/lAdAB3wAZAdAB5v/lAdEBzf/lAdEB0v/lAdEB2P/lAdEB3f/lAdEB3v/lAdEB3//lAdEB4f/lAdEB4//NAdIBzAAZAdIB0f/lAdIB0wAZAdIB2v/NAdIB3f/lAdIB4//NAdMBzP/lAdMBzf/NAdMB0f/lAdMB0v/lAdMB0//lAdMB1//lAdMB2P/NAdMB2v/NAdMB3f/NAdMB3//NAdMB4P/lAdMB4/+yAdMB5v/NAdYB1wAZAdYB2v/lAdYB3f/lAdYB4P/lAdYB4//lAdYB6f/lAdcBzf/lAdcB0f/lAdcB2v/lAdcB3f/lAdcB3//lAdcB4//NAdgBzP/lAdgBzf/lAdgB0//lAdgB2v/lAdgB3f/lAdgB3//lAdgB4P/lAdgB6f/lAdoB0P/lAdoB0v/lAdoB0//lAdoB1//NAdoB2P/lAdoB3f/lAdoB3v/NAdoB3//lAdoB4f/NAdoB4//NAdoB6f/lAdoB6//lAdwB0P/NAdwB0v/lAdwB0//lAdwB1//NAdwB2P/lAdwB3v/lAdwB3//lAdwB4f/lAdwB4//NAdwB6f/lAdwB6//lAd0BzAAZAd0Bzf/lAd0B4f/lAd0B4//LAd0B5v/lAd4AD/9mAd4AEf9MAd4B0P/lAd4B0gAZAd4B1//lAd4B2v/lAd4B3f/lAd4B3wAzAd8AD/9mAd8AEf9MAd8AHf/lAd8AHv/lAd8AewAzAd8BzP/lAd8B0P/NAd8B0f/lAd8B0gAZAd8B0//lAd8B1//lAd8B2P/lAd8B2v/NAd8B3P/lAd8B3f/NAd8B3gAZAd8B4P/lAd8B4QAZAd8B6f/lAd8B6//lAeABzf/lAeAB0P/lAeAB0f/lAeAB1//NAeAB2P/lAeAB2v/lAeAB3v/lAeAB3//lAeAB4//NAeAB6//lAeEBzf/lAeEB0f/NAeEB0//lAeEB2v/NAeEB3f/NAeEB3wAZAeEB4P/lAeEB4//NAeEB6f/lAeIBzAAZAeIB0wAZAeIB3f/lAeUBzAAZAeUB2v/lAegB3v9MAegB4/9MAekBzf/lAekB0P/lAekB0v/lAekB0//lAekB1//NAekB2P/lAekB3f/lAekB3v/lAekB4f/lAekB6//lAeoBzf/lAeoB0P/lAeoB0v/lAeoB1//NAeoB2P/lAeoB3f/lAeoB3v/NAeoB4f/NAeoB4/+yAeoB6f/lAfoAD/9mAfoAEf9MAfoAHf/lAfoAHv/lAfoAbP/NAf4AD/9/Af4AEf9mAf4AHf/lAf4AHv/lAf4AbP/NAf4Ae//NAg4CDv+0Ag8AA/+PAg8AVv+0Ag8CD/+0AhQBnv8zAhQBp/8zAhQBvv9MAhQBw/8xAhQBxv9MAAAAHAFWAAEAAAAAAAAAYADCAAEAAAAAAAEADwFDAAEAAAAAAAIABAFdAAEAAAAAAAMAHwGiAAEAAAAAAAQAFAHsAAEAAAAAAAUADgIfAAEAAAAAAAYAEwJWAAEAAAAAAAcAegNgAAEAAAAAAAgAFAQFAAEAAAAAAAkADgQ4AAEAAAAAAAsAHASBAAEAAAAAAAwALgT8AAEAAAAAAA0AbwYLAAEAAAAAAA4APgb5AAMAAQQJAAAAwAAAAAMAAQQJAAEAHgEjAAMAAQQJAAIACAFTAAMAAQQJAAMAPgFiAAMAAQQJAAQAKAHCAAMAAQQJAAUAHAIBAAMAAQQJAAYAJgIuAAMAAQQJAAcA9AJqAAMAAQQJAAgAKAPbAAMAAQQJAAkAHAQaAAMAAQQJAAsAOARHAAMAAQQJAAwAXASeAAMAAQQJAA0A3gUrAAMAAQQJAA4AfAZ7AEMAbwBwAHkAcgBpAGcAaAB0ACAAKABjACkAIAAyADAAMAA3ACAAUgBlAGQAIABIAGEAdAAsACAASQBuAGMALgAgAEEAbABsACAAcgBpAGcAaAB0AHMAIAByAGUAcwBlAHIAdgBlAGQALgAgAEwASQBCAEUAUgBBAFQASQBPAE4AIABpAHMAIABhACAAdAByAGEAZABlAG0AYQByAGsAIABvAGYAIABSAGUAZAAgAEgAYQB0ACwAIABJAG4AYwAuAABDb3B5cmlnaHQgKGMpIDIwMDcgUmVkIEhhdCwgSW5jLiBBbGwgcmlnaHRzIHJlc2VydmVkLiBMSUJFUkFUSU9OIGlzIGEgdHJhZGVtYXJrIG9mIFJlZCBIYXQsIEluYy4AAEwAaQBiAGUAcgBhAHQAaQBvAG4AIABTAGEAbgBzAABMaWJlcmF0aW9uIFNhbnMAAEIAbwBsAGQAAEJvbGQAAEEAcwBjAGUAbgBkAGUAcgAgAC0AIABMAGkAYgBlAHIAYQB0AGkAbwBuACAAUwBhAG4AcwAgAEIAbwBsAGQAAEFzY2VuZGVyIC0gTGliZXJhdGlvbiBTYW5zIEJvbGQAAEwAaQBiAGUAcgBhAHQAaQBvAG4AIABTAGEAbgBzACAAQgBvAGwAZAAATGliZXJhdGlvbiBTYW5zIEJvbGQAAFYAZQByAHMAaQBvAG4AIAAxAC4AMAA3AC4ANAAAVmVyc2lvbiAxLjA3LjQAAEwAaQBiAGUAcgBhAHQAaQBvAG4AUwBhAG4AcwAtAEIAbwBsAGQAAExpYmVyYXRpb25TYW5zLUJvbGQAAEwAaQBiAGUAcgBhAHQAaQBvAG4AIABpAHMAIABhACAAdAByAGEAZABlAG0AYQByAGsAIABvAGYAIABSAGUAZAAgAEgAYQB0ACwAIABJAG4AYwAuACAAcgBlAGcAaQBzAHQAZQByAGUAZAAgAGkAbgAgAFUALgBTAC4AIABQAGEAdABlAG4AdAAgAGEAbgBkACAAVAByAGEAZABlAG0AYQByAGsAIABPAGYAZgBpAGMAZQAgAGEAbgBkACAAYwBlAHIAdABhAGkAbgAgAG8AdABoAGUAcgAgAGoAdQByAGkAcwBkAGkAYwB0AGkAbwBuAHMALgAATGliZXJhdGlvbiBpcyBhIHRyYWRlbWFyayBvZiBSZWQgSGF0LCBJbmMuIHJlZ2lzdGVyZWQgaW4gVS5TLiBQYXRlbnQgYW5kIFRyYWRlbWFyayBPZmZpY2UgYW5kIGNlcnRhaW4gb3RoZXIganVyaXNkaWN0aW9ucy4AAEEAcwBjAGUAbgBkAGUAcgAgAEMAbwByAHAAbwByAGEAdABpAG8AbgAAQXNjZW5kZXIgQ29ycG9yYXRpb24AAFMAdABlAHYAZQAgAE0AYQB0AHQAZQBzAG8AbgAAU3RldmUgTWF0dGVzb24AAGgAdAB0AHAAOgAvAC8AdwB3AHcALgBhAHMAYwBlAG4AZABlAHIAYwBvAHIAcAAuAGMAbwBtAC8AAGh0dHA6Ly93d3cuYXNjZW5kZXJjb3JwLmNvbS8AAGgAdAB0AHAAOgAvAC8AdwB3AHcALgBhAHMAYwBlAG4AZABlAHIAYwBvAHIAcAAuAGMAbwBtAC8AdAB5AHAAZQBkAGUAcwBpAGcAbgBlAHIAcwAuAGgAdABtAGwAAGh0dHA6Ly93d3cuYXNjZW5kZXJjb3JwLmNvbS90eXBlZGVzaWduZXJzLmh0bWwAAEwAaQBjAGUAbgBzAGUAZAAgAHUAbgBkAGUAcgAgAHQAaABlACAATABpAGIAZQByAGEAdABpAG8AbgAgAEYAbwBuAHQAcwAgAGwAaQBjAGUAbgBzAGUALAAgAHMAZQBlACAAaAB0AHQAcABzADoALwAvAGYAZQBkAG8AcgBhAHAAcgBvAGoAZQBjAHQALgBvAHIAZwAvAHcAaQBrAGkALwBMAGkAYwBlAG4AcwBpAG4AZwAvAEwAaQBiAGUAcgBhAHQAaQBvAG4ARgBvAG4AdABMAGkAYwBlAG4AcwBlAABMaWNlbnNlZCB1bmRlciB0aGUgTGliZXJhdGlvbiBGb250cyBsaWNlbnNlLCBzZWUgaHR0cHM6Ly9mZWRvcmFwcm9qZWN0Lm9yZy93aWtpL0xpY2Vuc2luZy9MaWJlcmF0aW9uRm9udExpY2Vuc2UAAGgAdAB0AHAAcwA6AC8ALwBmAGUAZABvAHIAYQBwAHIAbwBqAGUAYwB0AC4AbwByAGcALwB3AGkAawBpAC8ATABpAGMAZQBuAHMAaQBuAGcALwBMAGkAYgBlAHIAYQB0AGkAbwBuAEYAbwBuAHQATABpAGMAZQBuAHMAZQAAaHR0cHM6Ly9mZWRvcmFwcm9qZWN0Lm9yZy93aWtpL0xpY2Vuc2luZy9MaWJlcmF0aW9uRm9udExpY2Vuc2UAAAAAAgAAAAAAAP/+ANcAAAAAAAAAAAAAAAAAAAAAAAAAAAKpAAAAAQACAQIABAAFAAYABwAIAAkACgALAAwADQAOAA8BAwARABIAEwAUABUAFgAXABgAGQAaABsAHAAdAQQAHwAgACEAIgAjACQAJQAmACcAKAApACoAKwAsAC0ALgAvADAAMQAyADMANAA1ADYANwA4ADkAOgA7ADwAPQA+AD8AQABBAEIAQwBEAEUARgBHAEgASQBKAEsATABNAE4ATwBQAFEAUgBTAFQAVQBWAFcAWABZAFoAWwBcAF0AXgBfAGAAYQCjAIQAhQC9AJYA6ACGAI4AiwCdAKkApACKANoAgwCTAQUBBgCNAQcAiAEIAN4BCQCeAKoA9QD0APYAogCtAMkAxwCuAGIAYwCQAGQAywBlAMgAygDPAMwAzQDOAOkAZgDTANAA0QCvAGcA8ACRANYA1ADVAGgA6wDtAIkAagBpAGsAbQBsAG4AoABvAHEAcAByAHMAdQB0AHYAdwDqAHgAegB5AHsAfQB8ALgAoQB/AH4AgACBAOwA7gC6AQoBCwEMAQ0BDgEPAP0A/gEQAREBEgETAP8BAAEUARUBFgEBARcBGAEZARoBGwEcAR0BHgEfASABIQEiAPgA+QEjASQBJQEmAScBKAEpASoBKwEsAS0BLgEvATABMQEyAPoA1wEzATQBNQE2ATcBOAE5AToBOwE8AT0BPgE/AUABQQDiAOMBQgFDAUQBRQFGAUcBSAFJAUoBSwFMAU0BTgFPAVAAsACxAVEBUgFTAVQBVQFWAVcBWAFZAVoA+wD8AOQA5QFbAVwBXQFeAV8BYAFhAWIBYwFkAWUBZgFnAWgBaQFqAWsBbAFtAW4BbwFwALsBcQFyAXMBdADmAOcBdQCmAXYBdwF4AXkBegF7AXwBfQF+AX8A2ADhAYAA2wDcAN0A4ADZAN8BgQGCAYMBhAGFAYYBhwGIAYkBigGLAYwBjQGOAKgBjwGQAZEBkgGTAZQBlQGWAZcBmAGZAZoBmwGcAZ0BngGfAaABoQCfAaIBowGkAaUBpgGnAagBqQGqAasBrAGtAa4BrwGwAbEBsgGzAJcBtAG1AbYAmwG3AbgBuQG6AbsBvAG9Ab4BvwHAAcEBwgHDAcQBxQHGAccByAHJAcoBywHMAc0BzgHPAdAB0QHSAdMB1AHVAdYB1wHYAdkB2gHbAdwB3QHeAd8B4AHhAeIB4wHkAeUB5gHnAegB6QHqAesB7AHtAe4B7wHwAfEB8gHzAfQB9QH2AfcB+AH5AfoB+wH8Af0B/gH/AgACAQICAgMCBAIFAgYCBwIIAgkCCgILAgwCDQIOAg8CEAIRAhICEwIUAhUCFgIXAhgCGQIaAhsCHAIdAh4CHwIgAiECIgIjAiQCJQImAicCKAIpAioCKwIsAi0CLgIvAjACMQIyALIAswIzAjQAtgC3AMQCNQC0ALUAxQCCAMIAhwCrAMYCNgI3AL4AvwI4AjkCOgI7APcCPAI9Aj4CPwJAAkEAjAJCAkMCRAJFAkYCRwJIAkkCSgJLAkwCTQJOAJgCTwCaAJkA7wClAJICUAJRAJwApwCPAlIAlACVAlMCVAJVAlYCVwJYAlkCWgJbAlwCXQJeAl8CYAJhAmICYwJkAmUCZgJnAmgCaQJqAmsCbAJtAm4CbwJwAnECcgJzAnQCdQJ2AncCeAJ5AnoCewJ8An0CfgJ/AoACgQKCAoMChAKFAoYChwKIAokCigKLAowCjQKOAo8AuQKQApECkgKTApQClQKWApcCmAKZApoCmwKcAp0CngKfAqACoQKiAqMCpAKlAqYCpwKoAqkCqgKrAqwCrQKuAq8CsAKxArICswK0B3VuaTAwQTAHdW5pMDBBRAd1bmkwMzdFB3VuaTAwQjIHdW5pMDBCMwd1bmkwMEI1B3VuaTIyMTkHdW5pMDBCOQdBbWFjcm9uB2FtYWNyb24GQWJyZXZlBmFicmV2ZQdBb2dvbmVrB2FvZ29uZWsLQ2NpcmN1bWZsZXgLY2NpcmN1bWZsZXgKQ2RvdGFjY2VudApjZG90YWNjZW50BkRjYXJvbgZkY2Fyb24GRGNyb2F0B0VtYWNyb24HZW1hY3JvbgZFYnJldmUGZWJyZXZlCkVkb3RhY2NlbnQKZWRvdGFjY2VudAdFb2dvbmVrB2VvZ29uZWsGRWNhcm9uBmVjYXJvbgtHY2lyY3VtZmxleAtnY2lyY3VtZmxleApHZG90YWNjZW50Cmdkb3RhY2NlbnQMR2NvbW1hYWNjZW50DGdjb21tYWFjY2VudAtIY2lyY3VtZmxleAtoY2lyY3VtZmxleARIYmFyBGhiYXIGSXRpbGRlBml0aWxkZQdJbWFjcm9uB2ltYWNyb24GSWJyZXZlBmlicmV2ZQdJb2dvbmVrB2lvZ29uZWsCSUoCaWoLSmNpcmN1bWZsZXgLamNpcmN1bWZsZXgMS2NvbW1hYWNjZW50DGtjb21tYWFjY2VudAxrZ3JlZW5sYW5kaWMGTGFjdXRlBmxhY3V0ZQxMY29tbWFhY2NlbnQMbGNvbW1hYWNjZW50BkxjYXJvbgZsY2Fyb24ETGRvdARsZG90Bk5hY3V0ZQZuYWN1dGUMTmNvbW1hYWNjZW50DG5jb21tYWFjY2VudAZOY2Fyb24GbmNhcm9uC25hcG9zdHJvcGhlA0VuZwNlbmcHT21hY3JvbgdvbWFjcm9uBk9icmV2ZQZvYnJldmUNT2h1bmdhcnVtbGF1dA1vaHVuZ2FydW1sYXV0BlJhY3V0ZQZyYWN1dGUMUmNvbW1hYWNjZW50DHJjb21tYWFjY2VudAZSY2Fyb24GcmNhcm9uBlNhY3V0ZQZzYWN1dGULU2NpcmN1bWZsZXgLc2NpcmN1bWZsZXgMVGNvbW1hYWNjZW50DHRjb21tYWFjY2VudAZUY2Fyb24GdGNhcm9uBFRiYXIEdGJhcgZVdGlsZGUGdXRpbGRlB1VtYWNyb24HdW1hY3JvbgZVYnJldmUGdWJyZXZlBVVyaW5nBXVyaW5nDVVodW5nYXJ1bWxhdXQNdWh1bmdhcnVtbGF1dAdVb2dvbmVrB3VvZ29uZWsLV2NpcmN1bWZsZXgLd2NpcmN1bWZsZXgLWWNpcmN1bWZsZXgLeWNpcmN1bWZsZXgGWmFjdXRlBnphY3V0ZQpaZG90YWNjZW50Cnpkb3RhY2NlbnQFbG9uZ3MKQXJpbmdhY3V0ZQphcmluZ2FjdXRlB0FFYWN1dGUHYWVhY3V0ZQtPc2xhc2hhY3V0ZQtvc2xhc2hhY3V0ZQxTY29tbWFhY2NlbnQMc2NvbW1hYWNjZW50B3VuaTAyMUEHdW5pMDIxQgd1bmkwMkM5BXRvbm9zDWRpZXJlc2lzdG9ub3MKQWxwaGF0b25vcwlhbm90ZWxlaWEMRXBzaWxvbnRvbm9zCEV0YXRvbm9zCUlvdGF0b25vcwxPbWljcm9udG9ub3MMVXBzaWxvbnRvbm9zCk9tZWdhdG9ub3MRaW90YWRpZXJlc2lzdG9ub3MFQWxwaGEEQmV0YQVHYW1tYQdFcHNpbG9uBFpldGEDRXRhBVRoZXRhBElvdGEFS2FwcGEGTGFtYmRhAk11Ak51AlhpB09taWNyb24CUGkDUmhvBVNpZ21hA1RhdQdVcHNpbG9uA1BoaQNDaGkDUHNpDElvdGFkaWVyZXNpcw9VcHNpbG9uZGllcmVzaXMKYWxwaGF0b25vcwxlcHNpbG9udG9ub3MIZXRhdG9ub3MJaW90YXRvbm9zFHVwc2lsb25kaWVyZXNpc3Rvbm9zBWFscGhhBGJldGEFZ2FtbWEFZGVsdGEHZXBzaWxvbgR6ZXRhA2V0YQV0aGV0YQRpb3RhBWthcHBhBmxhbWJkYQJudQJ4aQdvbWljcm9uA3JobwZzaWdtYTEFc2lnbWEDdGF1B3Vwc2lsb24DcGhpA2NoaQNwc2kFb21lZ2EMaW90YWRpZXJlc2lzD3Vwc2lsb25kaWVyZXNpcwxvbWljcm9udG9ub3MMdXBzaWxvbnRvbm9zCm9tZWdhdG9ub3MHdW5pMDQwMAlhZmlpMTAwMjMJYWZpaTEwMDUxCWFmaWkxMDA1MglhZmlpMTAwNTMJYWZpaTEwMDU0CWFmaWkxMDA1NQlhZmlpMTAwNTYJYWZpaTEwMDU3CWFmaWkxMDA1OAlhZmlpMTAwNTkJYWZpaTEwMDYwCWFmaWkxMDA2MQd1bmkwNDBECWFmaWkxMDA2MglhZmlpMTAxNDUJYWZpaTEwMDE3CWFmaWkxMDAxOAlhZmlpMTAwMTkJYWZpaTEwMDIwCWFmaWkxMDAyMQlhZmlpMTAwMjIJYWZpaTEwMDI0CWFmaWkxMDAyNQlhZmlpMTAwMjYJYWZpaTEwMDI3CWFmaWkxMDAyOAlhZmlpMTAwMjkJYWZpaTEwMDMwCWFmaWkxMDAzMQlhZmlpMTAwMzIJYWZpaTEwMDMzCWFmaWkxMDAzNAlhZmlpMTAwMzUJYWZpaTEwMDM2CWFmaWkxMDAzNwlhZmlpMTAwMzgJYWZpaTEwMDM5CWFmaWkxMDA0MAlhZmlpMTAwNDEJYWZpaTEwMDQyCWFmaWkxMDA0MwlhZmlpMTAwNDQJYWZpaTEwMDQ1CWFmaWkxMDA0NglhZmlpMTAwNDcJYWZpaTEwMDQ4CWFmaWkxMDA0OQlhZmlpMTAwNjUJYWZpaTEwMDY2CWFmaWkxMDA2NwlhZmlpMTAwNjgJYWZpaTEwMDY5CWFmaWkxMDA3MAlhZmlpMTAwNzIJYWZpaTEwMDczCWFmaWkxMDA3NAlhZmlpMTAwNzUJYWZpaTEwMDc2CWFmaWkxMDA3NwlhZmlpMTAwNzgJYWZpaTEwMDc5CWFmaWkxMDA4MAlhZmlpMTAwODEJYWZpaTEwMDgyCWFmaWkxMDA4MwlhZmlpMTAwODQJYWZpaTEwMDg1CWFmaWkxMDA4NglhZmlpMTAwODcJYWZpaTEwMDg4CWFmaWkxMDA4OQlhZmlpMTAwOTAJYWZpaTEwMDkxCWFmaWkxMDA5MglhZmlpMTAwOTMJYWZpaTEwMDk0CWFmaWkxMDA5NQlhZmlpMTAwOTYJYWZpaTEwMDk3B3VuaTA0NTAJYWZpaTEwMDcxCWFmaWkxMDA5OQlhZmlpMTAxMDAJYWZpaTEwMTAxCWFmaWkxMDEwMglhZmlpMTAxMDMJYWZpaTEwMTA0CWFmaWkxMDEwNQlhZmlpMTAxMDYJYWZpaTEwMTA3CWFmaWkxMDEwOAlhZmlpMTAxMDkHdW5pMDQ1RAlhZmlpMTAxMTAJYWZpaTEwMTkzCWFmaWkxMDE0NwlhZmlpMTAxOTUJYWZpaTEwMDUwCWFmaWkxMDA5OAZXZ3JhdmUGd2dyYXZlBldhY3V0ZQZ3YWN1dGUJV2RpZXJlc2lzCXdkaWVyZXNpcwZZZ3JhdmUGeWdyYXZlB3VuaTIwMTAHdW5pMjAxMQlhZmlpMDAyMDgNdW5kZXJzY29yZWRibA1xdW90ZXJldmVyc2VkBm1pbnV0ZQZzZWNvbmQJZXhjbGFtZGJsB3VuaTIwM0UHdW5pMjIxNQd1bmkyMDdGBGxpcmEGcGVzZXRhBEV1cm8JYWZpaTYxMjQ4CWFmaWk2MTI4OQlhZmlpNjEzNTIHdW5pMjEyNgllc3RpbWF0ZWQJb25lZWlnaHRoDHRocmVlZWlnaHRocwtmaXZlZWlnaHRocwxzZXZlbmVpZ2h0aHMJYXJyb3dsZWZ0B2Fycm93dXAKYXJyb3dyaWdodAlhcnJvd2Rvd24JYXJyb3dib3RoCWFycm93dXBkbgxhcnJvd3VwZG5ic2UHdW5pMjIwNgpvcnRob2dvbmFsDGludGVyc2VjdGlvbgtlcXVpdmFsZW5jZQVob3VzZQ1yZXZsb2dpY2Fsbm90CmludGVncmFsdHAKaW50ZWdyYWxidAhTRjEwMDAwMAhTRjExMDAwMAhTRjAxMDAwMAhTRjAzMDAwMAhTRjAyMDAwMAhTRjA0MDAwMAhTRjA4MDAwMAhTRjA5MDAwMAhTRjA2MDAwMAhTRjA3MDAwMAhTRjA1MDAwMAhTRjQzMDAwMAhTRjI0MDAwMAhTRjUxMDAwMAhTRjUyMDAwMAhTRjM5MDAwMAhTRjIyMDAwMAhTRjIxMDAwMAhTRjI1MDAwMAhTRjUwMDAwMAhTRjQ5MDAwMAhTRjM4MDAwMAhTRjI4MDAwMAhTRjI3MDAwMAhTRjI2MDAwMAhTRjM2MDAwMAhTRjM3MDAwMAhTRjQyMDAwMAhTRjE5MDAwMAhTRjIwMDAwMAhTRjIzMDAwMAhTRjQ3MDAwMAhTRjQ4MDAwMAhTRjQxMDAwMAhTRjQ1MDAwMAhTRjQ2MDAwMAhTRjQwMDAwMAhTRjU0MDAwMAhTRjUzMDAwMAhTRjQ0MDAwMAd1cGJsb2NrB2RuYmxvY2sFYmxvY2sHbGZibG9jawdydGJsb2NrB2x0c2hhZGUFc2hhZGUHZGtzaGFkZQlmaWxsZWRib3gGSDIyMDczBkgxODU0MwZIMTg1NTEKZmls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AZr/aAAcAA//HwAQ/48AEf8fAB3/aAAe/2gBXgEAAV//RgFi/0YBZv+yAWn/RgFt/7IBc/+yAXb/sgF5/2gBe/+0AXz/tAF+/2gBgP+sAYH/tAGE/7QBhv+0AYf/tAGJ/7QBjP9oAZD/aAGT/2gBlwBcAZn/aAAEAV//yQFx/8kBcv/HAXj/xwACAZb/5QGb/+UACQF5/9sBfv/bAYH/2wGM/9sBkP/bAZP/2wGW/9sBmf/bAZv/2wADAY3/xwGR/8cBlP+2ABIBef+NAXv/zwF+/40BgP++AYH/tAGE/88Bhf+0AYb/zwGH/88Biv++AYz/jQGN/7QBkP+NAZH/tAGT/40Blv+NAZn/jQGb/40ADQF5/7wBfv+8AYH/vAGD/7wBhf/jAYv/vAGM/7wBj/+8AZD/vAGT/7wBlv+8AZn/vAGb/7wAEAF5/+cBff/hAX7/5wGB/+cBg//nAYv/5wGM/+cBj//nAZD/5wGS/+EBk//nAZb/5wGY/+EBmf/nAZr/4QGb/+cACgF5/+cBfv/nAYH/5wGD/+cBi//nAYz/5wGP/+cBkP/nAZP/5wGZ/+cACwF5/8cBfv/HAYH/xwGD/8cBiP+0AYz/xwGP/8cBkP/HAZP/xwGW/8cBm//HAAIBjf/HAZH/xwAKAXn/xwF+/8cBgf/HAYP/xwGM/8cBj//HAZD/xwGT/8cBlv/HAZv/xwAEAYj/5wGN/8cBkf/HAZT/tgALAXn/tgF+/7YBgf+2AYP/tgGM/7YBj/+2AZD/tgGT/7YBlv/VAZn/tgGb/9UAAwGN/8cBkf/HAZT/1QAGAA//GQAR/wAAHf/lAB7/5QBs/7IAe/+yAAECD/8zABABsABMAbcAGQG6/+UBu//lAb3/zQG+/5oBv/+yAcD/zQHD/2QByf/NAcwAGQHN/+UB3f/lAd7/5QHpABkCD/+YAA4BrP+yAbL/zQGz/+UBt//NAb3/5QG+/80Bv//NAcD/5QHB/80Bw/+yAcb/sgHJ/80By//NAd//5QARAaz/mgGw/+UBsv+yAbP/5QG3/80Buv/NAb3/sgG+/7IBv/+yAcD/zQHB/7IBw/+yAcb/mgHL/80B3v/lAeH/5QHj/7IAGgAP/xkAEf8AAB3/5QAe/+UAbP+yAHv/sgGs/38BsP/NAbf/zQG6/+UBvf/lAcz/5QHO/80B0P+yAdH/mAHU/80B1/+aAdj/sgHZ/80B2v+aAdz/sgHf/7IB5/+yAej/sgHq/7IB6/+yAAgBswAZAb8AGQHA/+UBw//lAdEAGQHTADMB2gAZAd8AGQAJAbMAGQG6/+UBvf/NAb4AMwG/ADMBwwAZAcYATAHMABkB2v/lAAkBsv/NAbf/zQG6/+UBvf/NAb7/sgG//7IBwP/NAcP/sgHL/80ACgGzAEwBvf/lAb4AMwG/ADMBwP/lAcMAMwHJABkBzAAZAdMAGQHd/+UAAQHMADMAAwHMABkB3f/lAeP/5QAJAaz/zQGw/+UBsv/lAbf/zQG//80Bwf+yAcv/5QHQ/80B1//lABYAD/7lABH+zQAd/+UAHv/lAaz/TAGw/38Bsv/lAbP/5QG3/38BuP/lAbr/5QG9/80Bvv/lAb//5QHA/+UBwf+yAcv/zQHM/+UB0P9/AdH/zQHa/80B6//lABIBrP/NAbD/5QGz/+UBt//NAbj/5QG6/80Bvv/NAb//5QHB/7IBw//NAcb/5QHJ/+UBzAAZAc3/5QHSABkB3f/lAeD/5QHj/+UAHgAP/zMAEf8ZAB3/5QAe/+UAbP/NAaz/fwGw/80BsgAzAbf/zQG6/80BwP+yAcv/5QHM/80Bzv+yAdH/mgHU/7IB1v+yAdf/fwHY/5gB2v9/Adv/5QHc/7IB3f9/Ad//sgHh/7IB5f/lAef/5QHo/+UB6v/lAev/zQAkAA//GQAR/wAAHf/NAB7/zQBs/7IAe/+yAaz/ZgGw/5gBt/+yAbr/zQHA/7IByf/lAcv/zQHN/80Bzv+yAc//sgHQ/38B0f9/AdL/5QHT/5oB1P+yAdX/sgHW/7IB1/9/Adj/mgHZ/7IB2v9/Adv/sgHc/7IB3f9/AeH/zQHi/7IB5P+yAeX/sgHq/7IB6/+aAAkBrP/NAbD/mAG3/7IBvv+yAb//sgHA/+UBw//lAcv/ywHX/80ABwGz/+UBuv/LAb3/sgHA/7IByf/NAdr/5QHf/+UAAwHMAEwB0QAZAdoAGQABAcwAGQACAcv/sgIP/zMADgGs/80BsP/lAbL/sgGz/80Bt/+yAbj/zQG6/+UBvf/NAb7/MQHB/5gBw/9mAcn/sgHL/7ICD/9mAAoBsP/NAbL/zQGz/+UBt/+yAcD/5QHB/80By//NAdD/5QHSABkB1//NAAsBrP/NAbD/zQGy/80Bt/+yAb3/5QG+/80Bwf+yAcP/5QHQ/80B0gAZAdf/zQACAdMAGQHj/80ADAHQ/80B0v/lAdP/5QHX/80B2P/lAd3/5QHf/+UB4f/NAeP/zQHm/+UB6f/lAev/5QAOAcz/5QHN/+UB0f/lAdL/5QHX/+UB2P/lAdr/5QHd/80B3v/lAd//zQHg/+UB4/+yAeb/zQHr/+UABgAP/0wAEf8zAdD/sgHX/80B2v/lAd3/5QAEAdMAGQHd/+UB3wAZAeb/5QAIAc3/5QHS/+UB2P/lAd3/5QHe/+UB3//lAeH/5QHj/80ABgHMABkB0f/lAdMAGQHa/80B3f/lAeP/zQANAcz/5QHN/80B0f/lAdL/5QHT/+UB1//lAdj/zQHa/80B3f/NAd//zQHg/+UB4/+yAeb/zQAGAdcAGQHa/+UB3f/lAeD/5QHj/+UB6f/lAAYBzf/lAdH/5QHa/+UB3f/lAd//5QHj/80ACAHM/+UBzf/lAdP/5QHa/+UB3f/lAd//5QHg/+UB6f/lAAwB0P/lAdL/5QHT/+UB1//NAdj/5QHd/+UB3v/NAd//5QHh/80B4//NAen/5QHr/+UACwHQ/80B0v/lAdP/5QHX/80B2P/lAd7/5QHf/+UB4f/lAeP/zQHp/+UB6//lAAUBzAAZAc3/5QHh/+UB4//LAeb/5QAIAA//ZgAR/0wB0P/lAdIAGQHX/+UB2v/lAd3/5QHfADMAFAAP/2YAEf9MAB3/5QAe/+UAewAzAcz/5QHQ/80B0f/lAdIAGQHT/+UB1//lAdj/5QHa/80B3P/lAd3/zQHeABkB4P/lAeEAGQHp/+UB6//lAAoBzf/lAdD/5QHR/+UB1//NAdj/5QHa/+UB3v/lAd//5QHj/80B6//lAAkBzf/lAdH/zQHT/+UB2v/NAd3/zQHfABkB4P/lAeP/zQHp/+UAAwHMABkB0wAZAd3/5QACAcwAGQHa/+UAAgHe/0wB4/9MAAoBzf/lAdD/5QHS/+UB0//lAdf/zQHY/+UB3f/lAd7/5QHh/+UB6//lAAoBzf/lAdD/5QHS/+UB1//NAdj/5QHd/+UB3v/NAeH/zQHj/7IB6f/lAAUAD/9mABH/TAAd/+UAHv/lAGz/zQAGAA//fwAR/2YAHf/lAB7/5QBs/80Ae//NAAECDv+0AAMAA/+PAFb/tAIP/7QABQGe/zMBp/8zAb7/TAHD/zEBxv9MAAEAZwADACQAKQAvADMANQA3ADkAOgA8AEkAVQBZAFoAXAFWAVsBXAFdAV8BYQFiAWYBaAFpAW0BbwFwAXEBcgFzAXQBdQF2AXgBgQGDAYcBiAGLAYwBjQGOAZEBkwGUAZYBmQGbAZ8BpQGmAawBrQGuAa8BsAGyAbMBtgG3AbgBugG8Ab0BvgG/AcABwQHCAcUBxgHIAckBygHMAc0BzgHPAdAB0QHSAdMB1gHXAdgB2gHcAd0B3gHfAeAB4QHiAeUB6AHpAeoB+gH+Ag4CDwIUAAAAAAABAAAAANnxpYUAAAAAvxr/gAAAAADPkk4f"
_stamp_font_bytes_cache = None


def _get_stamp_font_bytes():
    global _stamp_font_bytes_cache
    if _stamp_font_bytes_cache is None:
        _stamp_font_bytes_cache = base64.b64decode(_STAMP_FONT_B64)
    return _stamp_font_bytes_cache


# ======================================================================
#  Grille de vérification "Vérification Armoire Électrique"
#  (Fiche de contrôle armoire V2024) — rendu générique : le contenu de la
#  grille (libellés, sections) est entièrement piloté par le frontend
#  (public/app.js, ARMOIRE_CHECKLIST), le backend se contente de mettre
#  en forme ce que le payload["armoire"] contient.
# ======================================================================
_ARMOIRE_RESULT_LABELS = {"OK": "OK", "NOK": "NOK", "SO": "NC"}

# Barème de notation automatique : % de points "OK" par rapport au nombre
# de points évalués (OK + NOK), les points "NC" (non concerné) étant
# explicitement exclus du calcul, dans les deux sens (ni comptés au
# numérateur, ni au dénominateur).
_ARMOIRE_VERDICTS = {
    "CONFORME": {"label": "CONFORME", "color_hex": "10B981"},
    "ADMIS_SOUS_RESERVES": {"label": "ADMIS SOUS RÉSERVES", "color_hex": "F59E0B"},
    "REFUSE": {"label": "CONTRÔLE QUALITÉ REFUSÉ", "color_hex": "E11D48"},
}


def _compute_armoire_notation(armoire):
    """
    Calcule la notation automatique de la grille de vérification :
      - % conforme = (nb de points "OK") / (nb de points "OK" + "NOK"),
        les points "NC" étant exclus du calcul (ni au numérateur, ni au
        dénominateur) ;
      - 100 % de OK              -> Conforme
      - >= 80 % (mais < 100 %)   -> Admis sous réserves
      - <  80 %                  -> Contrôle qualité refusé
      - aucun point évalué (OK/NOK) -> notation indéterminée (verdict=None)
    """
    ok = nok = nc = 0
    for section in (armoire or {}).get("sections") or []:
        for item in section.get("items") or []:
            if item.get("type") == "text":
                continue
            value = item.get("value")
            if value == "OK":
                ok += 1
            elif value == "NOK":
                nok += 1
            elif value == "SO":
                nc += 1

    considered = ok + nok
    percentage = (ok / considered * 100.0) if considered else None
    if percentage is None:
        verdict = None
    elif percentage >= 100:
        verdict = "CONFORME"
    elif percentage >= 80:
        verdict = "ADMIS_SOUS_RESERVES"
    else:
        verdict = "REFUSE"

    meta = _ARMOIRE_VERDICTS.get(verdict)
    return {
        "ok": ok, "nok": nok, "nc": nc, "considered": considered,
        "percentage": percentage, "verdict": verdict,
        "verdict_label": meta["label"] if meta else "INDÉTERMINÉ",
        "verdict_color_hex": meta["color_hex"] if meta else "64748B",
    }


def _generate_stamp_png(text, color_hex):
    """
    Dessine l'image du tampon de résultat : rectangle à bord arrondi +
    texte en gras centré, le tout incliné façon tampon encreur, sur fond
    transparent. Dessiné bien plus grand que nécessaire puis réduit
    (sur-échantillonnage) pour un rendu net une fois inséré dans le
    document, quelle que soit sa taille d'affichage finale.
    """
    from PIL import ImageFont

    color_rgba = tuple(int(color_hex[i:i + 2], 16) for i in (0, 2, 4)) + (255,)

    scale = 4
    box_w, box_h = 640 * scale, 190 * scale
    pad = 50 * scale
    canvas_w, canvas_h = box_w + pad * 2, box_h + pad * 2

    layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(layer)
    draw.rounded_rectangle(
        [pad, pad, pad + box_w, pad + box_h],
        radius=22 * scale, outline=color_rgba, width=7 * scale,
    )
    # Second liseré, légèrement en retrait, pour un effet "double bordure"
    # plus proche d'un vrai tampon encreur.
    inset = 11 * scale
    draw.rounded_rectangle(
        [pad + inset, pad + inset, pad + box_w - inset, pad + box_h - inset],
        radius=16 * scale, outline=color_rgba, width=2 * scale,
    )

    font_bytes = _get_stamp_font_bytes()
    font_size = 78 * scale
    max_text_w = box_w - 70 * scale
    font = ImageFont.truetype(io.BytesIO(font_bytes), font_size)
    bbox = draw.textbbox((0, 0), text, font=font)
    while (bbox[2] - bbox[0]) > max_text_w and font_size > 20 * scale:
        font_size -= 2 * scale
        font = ImageFont.truetype(io.BytesIO(font_bytes), font_size)
        bbox = draw.textbbox((0, 0), text, font=font)

    text_w, text_h = bbox[2] - bbox[0], bbox[3] - bbox[1]
    tx = pad + (box_w - text_w) / 2 - bbox[0]
    ty = pad + (box_h - text_h) / 2 - bbox[1]
    draw.text((tx, ty), text, font=font, fill=color_rgba)

    rotated = layer.rotate(16, expand=True, resample=Image.BICUBIC)
    buf = io.BytesIO()
    rotated.save(buf, format="PNG")
    return buf.getvalue()


def _add_watermark_stamp_docx(doc, text, color_hex):
    """
    Ajoute le tampon de résultat (image PNG générée par
    `_generate_stamp_png`) en filigrane sur la première page du document,
    sous forme d'image flottante ("ancrée"), centrée sur la page, derrière
    le texte.

    Technique : l'image est d'abord insérée comme illustration normale
    ("inline") dans un nouveau paragraphe, puis son XML est transformé
    d'un ancrage "inline" vers un ancrage flottant ("wp:anchor"),
    positionné au centre de la page et placé derrière le texte
    (behindDoc="1"). Le paragraphe qui l'héberge est ensuite déplacé en
    tout début de document : une forme flottante ancrée "relativeFrom
    =page" s'affiche sur la page où se trouve son paragraphe hôte dans le
    flux, donc la placer en tête de document garantit qu'elle n'apparaît
    que sur la première page, sans toucher aux en-têtes/pieds de page.
    """
    try:
        png_bytes = _generate_stamp_png(text, color_hex)
        with Image.open(io.BytesIO(png_bytes)) as im:
            px_w, px_h = im.size

        width = Cm(15.5)
        height = Cm(15.5 * px_h / px_w)

        p = doc.add_paragraph()
        run = p.add_run()
        run.add_picture(io.BytesIO(png_bytes), width=width, height=height)

        drawing = run._element.find(qn("w:drawing"))
        inline = drawing.find(qn("wp:inline"))
        extent = inline.find(qn("wp:extent"))
        doc_pr = inline.find(qn("wp:docPr"))
        cnv_frame_pr = inline.find(qn("wp:cNvGraphicFramePr"))
        graphic = inline.find(qn("a:graphic"))

        anchor = OxmlElement("wp:anchor")
        for attr, val in {
            "distT": "0", "distB": "0", "distL": "0", "distR": "0", "simplePos": "0",
            "relativeHeight": "251659264", "behindDoc": "1", "locked": "0",
            "layoutInCell": "1", "allowOverlap": "1",
        }.items():
            anchor.set(attr, val)

        simple_pos = OxmlElement("wp:simplePos")
        simple_pos.set("x", "0")
        simple_pos.set("y", "0")

        pos_h = OxmlElement("wp:positionH")
        pos_h.set("relativeFrom", "page")
        align_h = OxmlElement("wp:align")
        align_h.text = "center"
        pos_h.append(align_h)

        pos_v = OxmlElement("wp:positionV")
        pos_v.set("relativeFrom", "page")
        align_v = OxmlElement("wp:align")
        align_v.text = "center"
        pos_v.append(align_v)

        effect_extent = OxmlElement("wp:effectExtent")
        for attr in ("l", "t", "r", "b"):
            effect_extent.set(attr, "0")

        wrap_none = OxmlElement("wp:wrapNone")

        anchor.append(simple_pos)
        anchor.append(pos_h)
        anchor.append(pos_v)
        anchor.append(extent)
        anchor.append(effect_extent)
        anchor.append(wrap_none)
        anchor.append(doc_pr)
        anchor.append(cnv_frame_pr)
        anchor.append(graphic)

        drawing.remove(inline)
        drawing.append(anchor)

        doc.element.body.remove(p._p)
        doc.element.body.insert(0, p._p)
    except Exception as e:
        print(f"Avertissement : filigrane du résultat du contrôle ignoré ({e})")


# ======================================================================
#  SMATI : « Demande de matériel » et « Planning de réalisation »
#  (documents autonomes : pas de bloc « détails d'intervention »)
# ======================================================================
_SMATI_RED = "D9251D"
_SMATI_ORANGE = "F6A53B"
_SMATI_TINT = "FCE9E3"
_MONTHS_FR = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."]
_GANTT_MAX_COLS = 60


def _parse_iso_date(s):
    import datetime
    try:
        return datetime.date.fromisoformat(str(s or "").strip())
    except ValueError:
        return None


def _fr_date(s):
    d = _parse_iso_date(s)
    return d.strftime("%d/%m/%Y") if d else (str(s or "").strip() or "N/C")


def _gantt_layout(tasks):
    """Même règle que le front (app.js, ganttLayout) : <= 45 jours -> colonnes
    « jour », sinon « semaine ». Renvoie None si aucune tâche datée valide."""
    import datetime
    one = datetime.timedelta(days=1)
    parsed = []
    for t in tasks:
        a, b = _parse_iso_date(t.get("debut")), _parse_iso_date(t.get("fin"))
        parsed.append((t, a, b, a is not None and b is not None and b >= a))
    valid = [p for p in parsed if p[3]]
    if not valid:
        return None
    lo = min(p[1] for p in valid)
    hi = max(p[2] for p in valid)
    mode = "day" if (hi - lo).days + 1 <= 45 else "week"
    step = 1 if mode == "day" else 7
    cursor = lo if mode == "day" else lo - datetime.timedelta(days=lo.weekday())
    cols = []
    while cursor <= hi and len(cols) < _GANTT_MAX_COLS:
        cols.append((cursor, cursor + datetime.timedelta(days=step - 1)))
        cursor += datetime.timedelta(days=step)
    rows = []
    for t, a, b, ok in parsed:
        idx = [i for i, (cs, ce) in enumerate(cols) if ok and a <= ce and b >= cs]
        if not idx:
            rows.append({"task": t, "from": -1, "to": -1, "done": 0})
            continue
        try:
            pct = max(0.0, min(100.0, float(t.get("avancement") or 0)))
        except (TypeError, ValueError):
            pct = 0.0
        rows.append({"task": t, "from": idx[0], "to": idx[-1], "done": round(len(idx) * pct / 100.0)})
    return {"mode": mode, "cols": cols, "rows": rows}


def _gantt_col_label(layout, col):
    if layout["mode"] == "day":
        return str(col[0].day)
    week = col[0].isocalendar()[1]
    return "S%d" % week if len(layout["cols"]) <= 26 else str(week)   # colonnes très étroites : numéro seul


def _month_text(label, span):
    """Libellé de mois adapté à la largeur disponible (span = nb de colonnes)."""
    if span >= 4:
        return label
    if span >= 2:
        return label.split(" ")[0]
    return label[:1].upper()


def _gantt_months(layout):
    """[(libellé, nb_colonnes)] pour la ligne d'en-tête des mois."""
    out = []
    for cs, _ in layout["cols"]:
        label = "%s %d" % (_MONTHS_FR[cs.month - 1], cs.year)
        if out and out[-1][0] == label:
            out[-1][1] += 1
        else:
            out.append([label, 1])
    return out


def _planning_summary(layout):
    valid = [r for r in layout["rows"] if r["from"] >= 0]
    pcts = []
    for r in valid:
        try:
            pcts.append(max(0.0, min(100.0, float(r["task"].get("avancement") or 0))))
        except (TypeError, ValueError):
            pcts.append(0.0)
    avg = round(sum(pcts) / len(pcts)) if pcts else 0
    lo = min(_parse_iso_date(r["task"]["debut"]) for r in valid) if valid else None
    hi = max(_parse_iso_date(r["task"]["fin"]) for r in valid) if valid else None
    return len(valid), lo, hi, avg


def _docx_shade(cell, hex_fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_fill)
    tcPr.append(shd)


def _docx_cell_text(cell, text, bold=False, size=9, color=None, align=None):
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    if align:
        p.alignment = align
    r = p.add_run(str(text))
    r.font.size = Pt(size)
    r.font.bold = bold
    if color:
        r.font.color.rgb = RGBColor.from_string(color)


def _docx_kv_table(doc, pairs):
    tbl = doc.add_table(rows=len(pairs), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    for i, (k, v) in enumerate(pairs):
        _docx_cell_text(tbl.rows[i].cells[0], k, bold=True)
        _docx_shade(tbl.rows[i].cells[0], _SMATI_TINT)
        _docx_cell_text(tbl.rows[i].cells[1], v or "N/C")
        tbl.rows[i].cells[0].width = Cm(5)
        tbl.rows[i].cells[1].width = Cm(12)
    return tbl


def _render_demande_docx(doc, d):
    _docx_kv_table(doc, [
        ("N° d'affaire :", d.get("affaire")),
        ("Date de la demande :", _fr_date(d.get("date"))),
        ("Demandeur :", d.get("demandeur")),
        ("Client :", d.get("client")),
        ("Chantier / site :", d.get("site")),
        ("Fournisseur :", d.get("fournisseur")),
        ("Livraison souhaitée le :", _fr_date(d.get("livraison")) if d.get("livraison") else "N/C"),
        ("Lieu de livraison :", d.get("lieu")),
        ("Urgence :", d.get("urgence") or "Normale"),
        ("Statut :", d.get("statut")),
        ("N° de commande :", (d.get("suivi") or {}).get("commande_num")),
    ])
    doc.add_paragraph()
    doc.add_heading("Matériel demandé", level=1)
    lignes = d.get("lignes") or []
    heads = ["Référence", "Désignation", "Qté", "Unité", "Observations"]
    widths = [Cm(2.8), Cm(6.4), Cm(1.4), Cm(1.6), Cm(4.8)]
    tbl = doc.add_table(rows=1 + max(len(lignes), 1), cols=5)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    for i, h in enumerate(heads):
        c = tbl.rows[0].cells[i]
        _docx_shade(c, _SMATI_RED)
        _docx_cell_text(c, h, bold=True, color="FFFFFF")
    if not lignes:
        _docx_cell_text(tbl.rows[1].cells[1], "Aucune ligne saisie.")
    for r, l in enumerate(lignes, start=1):
        vals = [l.get("ref", ""), l.get("designation", ""), l.get("qte", ""), l.get("unite", ""), l.get("observations", "")]
        for i, v in enumerate(vals):
            _docx_cell_text(tbl.rows[r].cells[i], v)
    for row in tbl.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = w
    doc.add_paragraph()
    doc.add_heading("Observations", level=1)
    doc.add_paragraph((d.get("observations") or "").strip() or "Aucune observation particulière.")


def _render_planning_docx(doc, pl):
    pl = _clean_planning(pl)   # mêmes règles que le stockage (liens http(s) uniquement, tailles bornées)
    _docx_kv_table(doc, [
        ("Projet / affaire :", pl.get("projet")),
        ("N° d'affaire :", pl.get("affaire")),
        ("Client :", pl.get("client")),
        ("Responsable du planning :", pl.get("responsable")),
    ])
    doc.add_paragraph()
    tasks = pl.get("taches") or []
    layout = _gantt_layout(tasks)
    doc.add_heading("Diagramme de Gantt", level=1)
    if not layout:
        doc.add_paragraph("Aucune tâche avec dates de début et de fin valides.")
        return
    n, lo, hi, avg = _planning_summary(layout)
    doc.add_paragraph("%d tâche(s) — du %s au %s — avancement global %d %%" % (n, lo.strftime("%d/%m/%Y"), hi.strftime("%d/%m/%Y"), avg))

    cols = layout["cols"]
    ncols = 2 + len(cols)
    tbl = doc.add_table(rows=2 + len(layout["rows"]), cols=ncols)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    tbl.autofit = False
    name_w, resp_w = Cm(3.8), Cm(1.8)
    grid_w = Cm(17.0) - name_w - resp_w
    col_w = int(grid_w / len(cols))
    tbl.columns[0].width = name_w
    tbl.columns[1].width = resp_w
    for i in range(len(cols)):
        tbl.columns[2 + i].width = col_w
    for row in tbl.rows:
        row.cells[0].width = name_w
        row.cells[1].width = resp_w
        for i in range(len(cols)):
            row.cells[2 + i].width = col_w
    tblPr = tbl._tbl.tblPr
    layout_el = OxmlElement("w:tblLayout")
    layout_el.set(qn("w:type"), "fixed")
    tblPr.append(layout_el)
    mar = OxmlElement("w:tblCellMar")      # marges réduites : les colonnes de dates sont très étroites
    for side, w in (("left", 20), ("right", 20)):
        m = OxmlElement("w:" + side)
        m.set(qn("w:w"), str(w))
        m.set(qn("w:type"), "dxa")
        mar.append(m)
    tblPr.append(mar)
    # En-têtes : ligne des mois (cellules fusionnées) + ligne des jours/semaines.
    a = tbl.cell(0, 0).merge(tbl.cell(1, 0))
    _docx_cell_text(a, "Tâche", bold=True, size=8, color="FFFFFF"); _docx_shade(a, _SMATI_RED)
    b = tbl.cell(0, 1).merge(tbl.cell(1, 1))
    _docx_cell_text(b, "Resp.", bold=True, size=8, color="FFFFFF"); _docx_shade(b, _SMATI_RED)
    pos = 2
    for label, span in _gantt_months(layout):
        c = tbl.cell(0, pos).merge(tbl.cell(0, pos + span - 1)) if span > 1 else tbl.cell(0, pos)
        _docx_cell_text(c, _month_text(label, span), bold=True, size=6.5, color="FFFFFF", align=WD_ALIGN_PARAGRAPH.CENTER)
        _docx_shade(c, _SMATI_RED)
        pos += span
    for i, col in enumerate(cols):
        c = tbl.cell(1, 2 + i)
        _docx_cell_text(c, _gantt_col_label(layout, col), bold=True, size=4.5, align=WD_ALIGN_PARAGRAPH.CENTER)
        _docx_shade(c, _SMATI_TINT)
    for r, row in enumerate(layout["rows"]):
        cells = tbl.rows[2 + r].cells
        _docx_cell_text(cells[0], row["task"].get("nom") or "—", size=7.5)
        _docx_cell_text(cells[1], row["task"].get("responsable") or "", size=7)
        for i in range(len(cols)):
            if row["from"] >= 0 and row["from"] <= i <= row["to"]:
                _docx_shade(cells[2 + i], _SMATI_RED if i - row["from"] < row["done"] else _SMATI_ORANGE)
            elif layout["mode"] == "day" and cols[i][0].weekday() >= 5:
                _docx_shade(cells[2 + i], "F3EEEC")
    leg = doc.add_paragraph()
    leg.add_run("■ ").font.color.rgb = RGBColor.from_string(_SMATI_RED)
    leg.add_run("Réalisé    ")
    leg.add_run("■ ").font.color.rgb = RGBColor.from_string(_SMATI_ORANGE)
    leg.add_run("Prévu")
    for r in leg.runs:
        r.font.size = Pt(8.5)

    doc.add_heading("Détail des tâches", level=1)
    dt = doc.add_table(rows=1 + len(tasks), cols=11)
    dt.alignment = WD_TABLE_ALIGNMENT.CENTER
    dt.style = "Table Grid"
    dt.autofit = False
    widths = [Cm(3.0), Cm(2.2), Cm(2.0), Cm(2.0), Cm(1.0), Cm(1.3)] + [Cm(1.0)] * 5
    for i, h in enumerate(["Tâche", "Responsable", "Début", "Fin", "Durée (j)", "Avanc."] + [_PLANNING_CHECK_SHORT[k] for k, _ in PLANNING_CHECKS]):
        _docx_shade(dt.rows[0].cells[i], _SMATI_RED)
        _docx_cell_text(dt.rows[0].cells[i], h, bold=True, size=7 if i >= 4 else 8, color="FFFFFF")
    for r, t in enumerate(tasks, start=1):
        a, b = _parse_iso_date(t.get("debut")), _parse_iso_date(t.get("fin"))
        dur = str((b - a).days + 1) if a and b and b >= a else "—"
        vals = [t.get("nom", ""), t.get("responsable", ""), _fr_date(t.get("debut")) if t.get("debut") else "", _fr_date(t.get("fin")) if t.get("fin") else "", dur, "%s %%" % (t.get("avancement") or 0)]
        for i, v in enumerate(vals):
            _docx_cell_text(dt.rows[r].cells[i], v, size=8)
        for j, (k, _label) in enumerate(PLANNING_CHECKS):
            cell = dt.rows[r].cells[6 + j]
            if t.get(k):
                _docx_shade(cell, _CHECK_GREEN)
                _docx_cell_text(cell, "OK", bold=True, size=7, color="FFFFFF", align=WD_ALIGN_PARAGRAPH.CENTER)
    for row in dt.rows:
        for i, w in enumerate(widths):
            row.cells[i].width = w

    docs_tasks = [t for t in tasks if t.get("docs") or t.get("notes")]
    if docs_tasks:
        doc.add_heading("Notes et documents associés", level=1)
        for t in docs_tasks:
            p = doc.add_paragraph()
            p.add_run(t.get("nom") or "Sans titre").bold = True
            if t.get("notes"):
                doc.add_paragraph(t["notes"])
            for d in t.get("docs") or []:
                doc.add_paragraph("• %s : %s" % (d.get("nom", ""), d.get("url", "")))


def _standalone_story_pdf(payload, style_h2, style_body, usable_w):
    """Contenu PDF (liste de flowables reportlab) des onglets SMATI autonomes."""
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.platypus import Paragraph, Spacer, Table, TableStyle

    red, orange, tint = colors.HexColor("#" + _SMATI_RED), colors.HexColor("#" + _SMATI_ORANGE), colors.HexColor("#" + _SMATI_TINT)
    grid = colors.HexColor("#E6C3B9")
    small = ParagraphStyle("sm", parent=style_body, fontSize=8, leading=10)
    head = ParagraphStyle("hd", parent=style_body, fontSize=8.5, leading=10, textColor=colors.white, fontName="Helvetica-Bold")
    story = []

    def kv_table(pairs):
        data = [[Paragraph("<b>%s</b>" % k, style_body), Paragraph(_xml_escape(v) or "N/C", style_body)] for k, v in pairs]
        t = Table(data, colWidths=[5 * cm, usable_w - 5 * cm])
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, grid), ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BACKGROUND", (0, 0), (0, -1), tint),
            ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        return t

    if payload.get("template") == "demande_materiel_smati":
        d = payload.get("demande") or {}
        story.append(kv_table([
            ("N° d'affaire :", d.get("affaire")), ("Date de la demande :", _fr_date(d.get("date"))),
            ("Demandeur :", d.get("demandeur")), ("Client :", d.get("client")),
            ("Chantier / site :", d.get("site")), ("Fournisseur :", d.get("fournisseur")),
            ("Livraison souhaitée le :", _fr_date(d.get("livraison")) if d.get("livraison") else "N/C"),
            ("Lieu de livraison :", d.get("lieu")), ("Urgence :", d.get("urgence") or "Normale"),
            ("Statut :", d.get("statut")), ("N° de commande :", (d.get("suivi") or {}).get("commande_num")),
        ]))
        story.append(Spacer(1, 8))
        story.append(Paragraph("Matériel demandé", style_h2))
        lignes = d.get("lignes") or []
        data = [[Paragraph(h, head) for h in ("Référence", "Désignation", "Qté", "Unité", "Observations")]]
        for l in lignes:
            data.append([Paragraph(_xml_escape(l.get(k, "")), small) for k in ("ref", "designation", "qte", "unite", "observations")])
        if not lignes:
            data.append(["", Paragraph("Aucune ligne saisie.", small), "", "", ""])
        w = [2.8 * cm, 6.4 * cm, 1.4 * cm, 1.6 * cm]
        t = Table(data, colWidths=w + [usable_w - sum(w)], repeatRows=1)
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, grid), ("BACKGROUND", (0, 0), (-1, 0), red),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(t)
        story.append(Spacer(1, 8))
        story.append(Paragraph("Observations", style_h2))
        story.append(Paragraph(_xml_escape((d.get("observations") or "").strip()) or "Aucune observation particulière.", style_body))
        return story

    pl = _clean_planning(payload.get("planning"))
    story.append(kv_table([
        ("Projet / affaire :", pl.get("projet")), ("N° d'affaire :", pl.get("affaire")),
        ("Client :", pl.get("client")), ("Responsable du planning :", pl.get("responsable")),
    ]))
    story.append(Spacer(1, 8))
    story.append(Paragraph("Diagramme de Gantt", style_h2))
    tasks = pl.get("taches") or []
    layout = _gantt_layout(tasks)
    if not layout:
        story.append(Paragraph("Aucune tâche avec dates de début et de fin valides.", style_body))
        return story
    n, lo, hi, avg = _planning_summary(layout)
    story.append(Paragraph("%d tâche(s) &mdash; du %s au %s &mdash; avancement global %d %%" % (n, lo.strftime("%d/%m/%Y"), hi.strftime("%d/%m/%Y"), avg), style_body))
    story.append(Spacer(1, 4))

    cols = layout["cols"]
    name_w, resp_w = 3.8 * cm, 1.8 * cm
    cw = (usable_w - name_w - resp_w) / len(cols)
    tiny = ParagraphStyle("tn", parent=style_body, fontSize=5.5, leading=6.5, alignment=1)
    row0 = [Paragraph("Tâche", head), Paragraph("Resp.", head)] + [""] * len(cols)
    row1 = ["", ""] + [Paragraph(_gantt_col_label(layout, c), tiny) for c in cols]
    data = [row0, row1]
    style = [
        ("GRID", (0, 0), (-1, -1), 0.25, grid),
        ("BACKGROUND", (0, 0), (-1, 0), red), ("BACKGROUND", (2, 1), (-1, 1), tint),
        ("SPAN", (0, 0), (0, 1)), ("SPAN", (1, 0), (1, 1)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 1), ("RIGHTPADDING", (0, 0), (-1, -1), 1),
        ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]
    pos = 2
    month_style = ParagraphStyle("mo", parent=head, fontSize=6.5, leading=8, alignment=1)
    for label, span in _gantt_months(layout):
        row0[pos] = Paragraph(_month_text(label, span), month_style)
        if span > 1:
            style.append(("SPAN", (pos, 0), (pos + span - 1, 0)))
        pos += span
    for r, row in enumerate(layout["rows"]):
        line = [Paragraph(_xml_escape(row["task"].get("nom") or "—"), small), Paragraph(_xml_escape(row["task"].get("responsable") or ""), ParagraphStyle("rs", parent=small, fontSize=7))] + [""] * len(cols)
        data.append(line)
        ri = 2 + r
        for i in range(len(cols)):
            if row["from"] >= 0 and row["from"] <= i <= row["to"]:
                style.append(("BACKGROUND", (2 + i, ri), (2 + i, ri), red if i - row["from"] < row["done"] else orange))
            elif layout["mode"] == "day" and cols[i][0].weekday() >= 5:
                style.append(("BACKGROUND", (2 + i, ri), (2 + i, ri), colors.HexColor("#F3EEEC")))
    gt = Table(data, colWidths=[name_w, resp_w] + [cw] * len(cols), repeatRows=2)
    gt.setStyle(TableStyle(style))
    story.append(gt)
    story.append(Spacer(1, 3))
    story.append(Paragraph('<font color="#%s">&#9632;</font> Réalisé &nbsp;&nbsp; <font color="#%s">&#9632;</font> Prévu' % (_SMATI_RED, _SMATI_ORANGE), small))
    story.append(Spacer(1, 8))
    story.append(Paragraph("Détail des tâches", style_h2))
    head_s = ParagraphStyle("hs", parent=head, fontSize=6.5, leading=7.5, alignment=1)
    data = [[Paragraph(h, head_s) for h in ("Tâche", "Responsable", "Début", "Fin")] + [Paragraph(h, head_s) for h in ("Durée (j)", "Avanc.")]
            + [Paragraph(_PLANNING_CHECK_SHORT[k], head_s) for k, _ in PLANNING_CHECKS]]
    ok_style = ParagraphStyle("ok", parent=small, fontSize=7, alignment=1, textColor=colors.white, fontName="Helvetica-Bold")
    green = colors.HexColor("#" + _CHECK_GREEN)
    extra = []
    for ri, t in enumerate(tasks, start=1):
        a, b = _parse_iso_date(t.get("debut")), _parse_iso_date(t.get("fin"))
        dur = str((b - a).days + 1) if a and b and b >= a else "—"
        row = [Paragraph(_xml_escape(t.get("nom", "")), small), Paragraph(_xml_escape(t.get("responsable", "")), small),
               _fr_date(t.get("debut")) if t.get("debut") else "", _fr_date(t.get("fin")) if t.get("fin") else "",
               dur, "%s %%" % (t.get("avancement") or 0)]
        for j, (k, _label) in enumerate(PLANNING_CHECKS):
            if t.get(k):
                row.append(Paragraph("OK", ok_style))
                extra.append(("BACKGROUND", (6 + j, ri), (6 + j, ri), green))
            else:
                row.append("")
        data.append(row)
    w = [3.3 * cm, 2.4 * cm, 1.9 * cm, 1.9 * cm, 1.1 * cm, 1.4 * cm] + [(usable_w - 12.0 * cm) / 5] * 5
    dt = Table(data, colWidths=w, repeatRows=1)
    dt.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, grid), ("BACKGROUND", (0, 0), (-1, 0), red),
        ("FONTSIZE", (0, 1), (-1, -1), 8), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
    ] + extra))
    story.append(dt)
    docs_tasks = [t for t in tasks if t.get("docs") or t.get("notes")]
    if docs_tasks:
        story.append(Spacer(1, 8))
        story.append(Paragraph("Notes et documents associés", style_h2))
        for t in docs_tasks:
            story.append(Paragraph("<b>%s</b>" % _xml_escape(t.get("nom") or "Sans titre"), style_body))
            if t.get("notes"):
                story.append(Paragraph(_xml_escape(t["notes"]).replace("\n", "<br/>"), small))
            for d in t.get("docs") or []:
                href = _xml_escape(d.get("url", "")).replace('"', "%22")
                story.append(Paragraph('&bull; <link href="%s" color="#A91B14">%s</link>' % (href, _xml_escape(d.get("nom") or d.get("url", ""))), small))
            story.append(Spacer(1, 3))
    return story


def _xml_escape(v):
    return str(v if v is not None else "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _render_armoire_section_docx(doc, armoire):
    doc.add_heading("Grille de vérification — Fiche de contrôle armoire V2024", level=1)

    meta = [
        ("N° d'Affaire :", armoire.get("affaire", "")),
        ("Identification de l'armoire :", armoire.get("identification", "")),
        ("Plan n° :", armoire.get("plan", "")),
        ("Indice :", armoire.get("indice", "")),
        ("Nom du câbleur :", armoire.get("cableur", "")),
        ("Nom du contrôleur :", armoire.get("controleur", "")),
        ("Type de contrôle :", "Réglementaire" if armoire.get("reglementaire") else "Non réglementaire"),
    ]
    tbl = doc.add_table(rows=len(meta), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = 'Table Grid'
    for i, (k, v) in enumerate(meta):
        tbl.rows[i].cells[0].text = k
        tbl.rows[i].cells[1].text = v or "N/C"
        tbl.rows[i].cells[0].paragraphs[0].runs[0].font.bold = True
    doc.add_paragraph()

    for section in armoire.get("sections") or []:
        doc.add_heading(section.get("title", ""), level=1)
        if section.get("note"):
            p_note = doc.add_paragraph()
            r_note = p_note.add_run(section["note"])
            r_note.font.italic = True
            r_note.font.size = Pt(8.5)

        check_items = [it for it in (section.get("items") or []) if it.get("type") != "text"]
        text_items = [it for it in (section.get("items") or []) if it.get("type") == "text"]

        if check_items:
            tbl_chk = doc.add_table(rows=len(check_items) + 1, cols=3)
            tbl_chk.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl_chk.style = 'Table Grid'
            headers = ["Point de contrôle", "Rés.", "Modification / problème constaté"]
            for i, h in enumerate(headers):
                cell = tbl_chk.rows[0].cells[i]
                cell.text = h
                cell.paragraphs[0].runs[0].font.bold = True
                if i == 1:
                    cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            # Colonne "Résultat" réduite au strict minimum (juste assez pour
            # "NOK" en gras, la plus longue des 3 valeurs possibles : OK,
            # NOK, NC) pour laisser le plus de place possible à "Point de
            # contrôle" et viser une seule ligne par point de contrôle.
            col_widths = [Inches(4.35), Inches(0.45), Inches(2.0)]
            tbl_chk.autofit = False
            tbl_chk.allow_autofit = False
            for i, w in enumerate(col_widths):
                tbl_chk.columns[i].width = w
                for row in tbl_chk.rows:
                    row.cells[i].width = w

            for r, item in enumerate(check_items, start=1):
                label = item.get("label", "")
                if item.get("reg"):
                    label += "  [Réglementaire]"
                tbl_chk.rows[r].cells[0].text = label

                value = item.get("value", "")
                cell_val = tbl_chk.rows[r].cells[1]
                cell_val.text = _ARMOIRE_RESULT_LABELS.get(value, "—")
                cell_val.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                run_val = cell_val.paragraphs[0].runs[0]
                run_val.font.bold = True
                if value == "NOK":
                    run_val.font.color.rgb = RGBColor(0xE1, 0x1D, 0x48)
                elif value == "OK":
                    run_val.font.color.rgb = RGBColor(0x10, 0x98, 0x81)

                tbl_chk.rows[r].cells[2].text = item.get("comment", "") or ""
            doc.add_paragraph()

        for item in text_items:
            p_text = doc.add_paragraph()
            r_label = p_text.add_run(f"{item.get('label', '')} : ")
            r_label.font.bold = True
            p_text.add_run(item.get("comment", "") or "—")
            doc.add_paragraph()

    notation = _compute_armoire_notation(armoire)
    if notation["verdict"]:
        p_pct = doc.add_paragraph()
        p_pct.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_pct = p_pct.add_run(
            f"Taux de conformité : {notation['percentage']:.0f} % "
            f"({notation['ok']} point(s) conforme(s) sur {notation['considered']} évalué(s), NC exclus)"
        )
        r_pct.font.size = Pt(9)
        r_pct.font.italic = True

        p_result = doc.add_paragraph()
        p_result.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_result = p_result.add_run(notation["verdict_label"])
        r_result.font.bold = True
        r_result.font.size = Pt(13)
        color = notation["verdict_color_hex"]
        r_result.font.color.rgb = RGBColor(int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16))
    doc.add_paragraph()
    return notation


# ======================================================================
#  Génération du rapport .docx (logique identique à l'application de
#  bureau, voir essais_pyqt6_secours.py)
# ======================================================================
def slugify(text):
    text = unicodedata.normalize("NFKD", text or "").encode("ascii", "ignore").decode("ascii")
    text = re.sub(r"[^a-zA-Z0-9]+", "_", text).strip("_").lower()
    return text or "fichier"


# ----------------------------------------------------------------------
#  Fonds de page personnalisables (menu admin) : en-tête et pied de page
#  (images pleine largeur) par type de rapport. Sans fond personnalisé,
#  c'est le fond Mounier du modèle Word qui s'applique.
# ----------------------------------------------------------------------
FOND_MAX_BYTES = 6 * 1024 * 1024


def get_custom_fond(template_id):
    """Renvoie {"header": bytes|None, "footer": bytes|None} (JPEG) pour ce type de rapport."""
    out = {"header": None, "footer": None}
    try:
        row = db_fetchone("SELECT header_b64, footer_b64 FROM fonds_page WHERE template_id = %s", (template_id,))
    except Exception as e:
        print(f"Avertissement : lecture du fond de page ignorée ({e})")
        return out
    if row:
        for part in ("header", "footer"):
            b64 = row.get(f"{part}_b64")
            if b64:
                try:
                    out[part] = base64.b64decode(b64)
                except Exception:
                    pass
    return out


def _normalize_fond_image(raw):
    """Image envoyée → JPEG RGB, largeur ≤ 2000 px (aplatit la transparence sur fond blanc)."""
    with Image.open(io.BytesIO(raw)) as im:
        im = ImageOps.exif_transpose(im)
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            bg.paste(im, mask=im.split()[-1])
            im = bg
        else:
            im = im.convert("RGB")
        if im.width > 2000:
            im = im.resize((2000, max(1, round(im.height * 2000 / im.width))), Image.LANCZOS)
        out = io.BytesIO()
        im.save(out, "JPEG", quality=88, optimize=True)
        return out.getvalue(), im.size


def apply_custom_fond(doc, fond, footer_title):
    """Remplace l'en-tête et/ou le pied de page du modèle Word par les images du fond personnalisé."""
    page_w_emu = 7560000   # 21 cm
    for section in doc.sections:
        if fond.get("header"):
            try:
                hdr_el = section.header._element
                blips = hdr_el.findall(".//" + qn("a:blip"))
                if blips:
                    rid = blips[0].get(qn("r:embed"))
                    part = section.header.part.related_parts[rid]
                    part._blob = fond["header"]
                    with Image.open(io.BytesIO(fond["header"])) as im:
                        w, h = im.size
                    cy = int(page_w_emu * h / w)
                    for ext in hdr_el.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent",
                                           "{http://schemas.openxmlformats.org/drawingml/2006/main}ext"):
                        if ext.get("cx"):
                            ext.set("cx", str(page_w_emu))
                            ext.set("cy", str(cy))
                    need = int(cy / 635) + 170          # EMU → twips (+ marge)
                    if section.top_margin is None or section.top_margin.twips < need:
                        from docx.shared import Twips
                        section.top_margin = Twips(need)
            except Exception as e:
                print(f"Avertissement : en-tête personnalisé ignoré ({e})")
        if fond.get("footer"):
            try:
                ft = section.footer
                for child in list(ft._element):
                    ft._element.remove(child)
                p = ft.add_paragraph()
                from docx.shared import Twips
                p.paragraph_format.tab_stops.add_tab_stop(Cm(17.5), alignment=2)  # 2 = droite
                r = p.add_run(footer_title or "")
                r.font.size = Pt(8)
                p.add_run("\t").font.size = Pt(8)

                def fld(instr):
                    rr = p.add_run()
                    rr.font.size = Pt(8)
                    for typ, txt in (("begin", None), (None, instr), ("separate", None), (None, "1"), ("end", None)):
                        if typ:
                            fc = OxmlElement("w:fldChar")
                            fc.set(qn("w:fldCharType"), typ)
                            rr._r.append(fc)
                        elif txt == instr:
                            it = OxmlElement("w:instrText")
                            it.set(qn("xml:space"), "preserve")
                            it.text = f" {instr} "
                            rr._r.append(it)
                        else:
                            t = OxmlElement("w:t")
                            t.text = txt
                            rr._r.append(t)
                rp = p.add_run("Page "); rp.font.size = Pt(8)
                fld("PAGE")
                rs = p.add_run(" / "); rs.font.size = Pt(8)
                fld("NUMPAGES")
                p2 = ft.add_paragraph()
                p2.paragraph_format.left_indent = -section.left_margin
                p2.paragraph_format.space_before = Pt(0)
                p2.paragraph_format.space_after = Pt(0)
                p2.add_run().add_picture(io.BytesIO(fond["footer"]), width=Emu(page_w_emu))
            except Exception as e:
                print(f"Avertissement : pied de page personnalisé ignoré ({e})")


def apply_dynamic_footer(doc, title_text):
    """
    Personnalise le pied de page du modèle pour ce rapport précis :
      1. Le champ FILENAME (titre figé du modèle) est remplacé par le
         titre du rapport en cours (ex: "Client - Équipement").
      2. Le total de pages, codé en dur ("/ 1"), est remplacé par un
         vrai champ NUMPAGES.
    Opération silencieuse : si la structure attendue n'est pas retrouvée,
    la fonction ne fait rien et le document reste tel quel.
    """
    try:
        for section in doc.sections:
            footer_elm = section.footer._element

            for fld in footer_elm.findall(".//" + qn("w:fldSimple")):
                instr = fld.get(qn("w:instr")) or ""
                if "FILENAME" not in instr:
                    continue
                inner_r = fld.find(qn("w:r"))
                rpr_copy = None
                if inner_r is not None:
                    rpr_el = inner_r.find(qn("w:rPr"))
                    if rpr_el is not None:
                        rpr_copy = copy.deepcopy(rpr_el)
                new_r = OxmlElement("w:r")
                if rpr_copy is not None:
                    new_r.append(rpr_copy)
                new_t = OxmlElement("w:t")
                new_t.set(qn("xml:space"), "preserve")
                new_t.text = title_text
                new_r.append(new_t)
                fld.getparent().replace(fld, new_r)

            for p in footer_elm.findall(".//" + qn("w:p")):
                runs = p.findall(qn("w:r"))
                sep_idx = next(
                    (i for i, r in enumerate(runs)
                     if (r.find(qn("w:t")) is not None and r.find(qn("w:t")).text == " / ")),
                    None
                )
                if sep_idx is None or sep_idx + 1 >= len(runs):
                    continue
                total_run = runs[sep_idx + 1]
                t_el = total_run.find(qn("w:t"))
                if t_el is None or not (t_el.text or "").strip().isdigit():
                    continue

                rpr_el = total_run.find(qn("w:rPr"))

                def make_run(build_fn):
                    r = OxmlElement("w:r")
                    if rpr_el is not None:
                        r.append(copy.deepcopy(rpr_el))
                    build_fn(r)
                    return r

                def add_fldchar(r, type_):
                    fc = OxmlElement("w:fldChar")
                    fc.set(qn("w:fldCharType"), type_)
                    r.append(fc)

                def add_instr(r, text):
                    it = OxmlElement("w:instrText")
                    it.set(qn("xml:space"), "preserve")
                    it.text = text
                    r.append(it)

                def add_text(r, text):
                    t = OxmlElement("w:t")
                    t.set(qn("xml:space"), "preserve")
                    t.text = text
                    r.append(t)

                cached_value = t_el.text
                new_runs = [
                    make_run(lambda r: add_fldchar(r, "begin")),
                    make_run(lambda r: add_instr(r, " NUMPAGES ")),
                    make_run(lambda r: add_fldchar(r, "separate")),
                    make_run(lambda r: add_text(r, cached_value)),
                    make_run(lambda r: add_fldchar(r, "end")),
                ]
                parent = total_run.getparent()
                insert_pos = list(parent).index(total_run)
                for offset, new_r in enumerate(new_runs):
                    parent.insert(insert_pos + offset, new_r)
                parent.remove(total_run)
    except Exception as e:
        print(f"Avertissement : personnalisation du pied de page ignorée ({e})")


def force_update_fields_on_open(doc):
    """
    Les champs Word (PAGE, NUMPAGES...) insérés par apply_dynamic_footer
    sont bien de VRAIS champs dynamiques, mais Word n'affiche par défaut
    que leur dernière valeur mise en cache tant qu'on ne les recalcule pas
    soi-même (sélection + F9, ou Fichier > Imprimer qui déclenche un
    recalcul). Beaucoup d'utilisateurs ne le savent pas, d'où l'impression
    que la pagination "ne s'incrémente pas".

    Cette fonction règle `updateFields` dans les paramètres du document
    (settings.xml) : Word recalcule alors TOUS les champs automatiquement
    dès l'ouverture du fichier, sans aucune action de l'utilisateur.
    """
    try:
        settings_el = doc.settings.element
        existing = settings_el.find(qn("w:updateFields"))
        if existing is None:
            existing = OxmlElement("w:updateFields")
            settings_el.insert(0, existing)
        existing.set(qn("w:val"), "true")
    except Exception as e:
        print(f"Avertissement : mise à jour automatique des champs ignorée ({e})")


def _prepare_image_bytes_for_jpeg(raw_bytes):
    with Image.open(io.BytesIO(raw_bytes)) as img:
        img = ImageOps.exif_transpose(img)
        width, height = img.size
        if img.mode in ("RGBA", "LA", "P"):
            rgba = img.convert("RGBA")
            background = Image.new("RGB", rgba.size, (255, 255, 255))
            background.paste(rgba, mask=rgba.split()[-1])
            img = background
        elif img.mode != "RGB":
            img = img.convert("RGB")
        buf = io.BytesIO()
        img.save(buf, format="JPEG", quality=90)
        return buf.getvalue(), width, height


def _decode_data_url_or_b64(value):
    if not value:
        return None
    if "," in value and value.strip().lower().startswith("data:"):
        value = value.split(",", 1)[1]
    return base64.b64decode(value)


def geocode_address(adresse):
    """
    Convertit une adresse texte en (latitude, longitude) via l'API de
    géocodage gratuite et sans clé de OpenStreetMap (Nominatim). Renvoie
    None si l'adresse est vide, introuvable, ou si le service est
    indisponible (la carte est alors simplement omise du rapport, sans
    bloquer sa génération).
    """
    adresse = (adresse or "").strip()
    if not adresse:
        return None
    try:
        resp = requests.get(
            "https://nominatim.openstreetmap.org/search",
            params={"q": adresse, "format": "json", "limit": 1},
            headers={"User-Agent": OSM_USER_AGENT},
            timeout=8,
        )
        resp.raise_for_status()
        results = resp.json()
        if not results:
            return None
        return float(results[0]["lat"]), float(results[0]["lon"])
    except Exception as e:
        print(f"Avertissement : géocodage de l'adresse ignoré ({e})")
        return None


def _latlon_to_pixel(lat, lon, zoom):
    """Coordonnées en pixels (projection Web Mercator / slippy map), sur
    la grille complète au niveau de zoom donné (256px par tuile)."""
    lat_rad = math.radians(lat)
    n = 2 ** zoom
    x = (lon + 180.0) / 360.0 * n * 256
    y = (1.0 - math.log(math.tan(lat_rad) + 1.0 / math.cos(lat_rad)) / math.pi) / 2.0 * n * 256
    return x, y


def build_static_map_image(adresse, width=700, height=420, zoom=16):
    """
    Construit une image PNG (bytes) d'une carte centrée sur l'adresse
    donnée, avec un repère, en assemblant les tuiles publiques et
    gratuites d'OpenStreetMap (aucune clé API requise). Renvoie None si
    l'adresse ne peut pas être localisée ou si le service de cartes est
    injoignable — la section carte est alors simplement omise.
    """
    coords = geocode_address(adresse)
    if not coords:
        return None
    lat, lon = coords

    try:
        px, py = _latlon_to_pixel(lat, lon, zoom)

        # Tuiles nécessaires pour couvrir width x height autour du point.
        tile_x0 = int((px - width / 2) // 256)
        tile_y0 = int((py - height / 2) // 256)
        tile_x1 = int((px + width / 2) // 256)
        tile_y1 = int((py + height / 2) // 256)

        n = 2 ** zoom
        mosaic_w = (tile_x1 - tile_x0 + 1) * 256
        mosaic_h = (tile_y1 - tile_y0 + 1) * 256
        mosaic = Image.new("RGB", (mosaic_w, mosaic_h), (226, 232, 240))

        headers = {"User-Agent": OSM_USER_AGENT}
        for tx in range(tile_x0, tile_x1 + 1):
            for ty in range(tile_y0, tile_y1 + 1):
                tx_wrapped = tx % n
                if ty < 0 or ty >= n:
                    continue
                try:
                    tile_resp = requests.get(
                        f"https://tile.openstreetmap.org/{zoom}/{tx_wrapped}/{ty}.png",
                        headers=headers, timeout=6,
                    )
                    tile_resp.raise_for_status()
                    tile_img = Image.open(io.BytesIO(tile_resp.content)).convert("RGB")
                    mosaic.paste(tile_img, ((tx - tile_x0) * 256, (ty - tile_y0) * 256))
                except Exception:
                    continue  # tuile manquante : on garde le fond gris clair

        # Découpe centrée sur le point exact, à la taille demandée.
        origin_x = tile_x0 * 256
        origin_y = tile_y0 * 256
        center_x = px - origin_x
        center_y = py - origin_y
        left = int(center_x - width / 2)
        top = int(center_y - height / 2)
        left = max(0, min(left, mosaic_w - width)) if mosaic_w > width else 0
        top = max(0, min(top, mosaic_h - height)) if mosaic_h > height else 0
        cropped = mosaic.crop((left, top, left + width, top + height))

        # Marqueur (épingle rouge) à l'emplacement exact de l'adresse.
        marker_x = int(center_x - left)
        marker_y = int(center_y - top)
        draw = ImageDraw.Draw(cropped)
        pin_r = 9
        draw.polygon(
            [(marker_x, marker_y + pin_r + 10), (marker_x - pin_r, marker_y - pin_r + 6),
             (marker_x + pin_r, marker_y - pin_r + 6)],
            fill="#DC2626",
        )
        draw.ellipse(
            [marker_x - pin_r, marker_y - pin_r - 6, marker_x + pin_r, marker_y + pin_r - 6],
            fill="#DC2626", outline="#7F1D1D", width=2,
        )
        draw.ellipse(
            [marker_x - 3, marker_y - 9, marker_x + 3, marker_y - 3],
            fill="#FFFFFF",
        )

        out_buf = io.BytesIO()
        cropped.save(out_buf, format="PNG")
        return out_buf.getvalue()
    except Exception as e:
        print(f"Avertissement : génération de la carte ignorée ({e})")
        return None


def build_report_docx(payload, photos, logo_bytes=None):
    """
    Construit le rapport .docx et renvoie ses bytes.

    payload : dict JSON envoyé par le frontend (voir public/app.js pour
    le détail exact des champs : folder, date, technicien, client, site,
    adresse, contact, equipement, serie, observations, items, content,
    signatures).
    photos : liste de bytes (une entrée par photo uploadée), référencée
    par "photo_index" dans payload["content"].
    logo_bytes : bytes du logo client (optionnel).
    """
    temp_files = []
    try:
        doc = Document(io.BytesIO(_get_template_bytes()))

        # Titre affiché dans le cartouche (pied de page) : le nom du compte
        # rendu tel que saisi/généré dans le champ "Nom du fichier" du
        # formulaire — c'est le nom qui identifie CE rapport précis. On ne
        # retombe sur "Client - Équipement" que si ce champ est vide.
        footer_title = (payload.get("filename") or "").strip()
        if not footer_title:
            footer_title_parts = [
                (payload.get("client") or "").strip(),
                (payload.get("equipement") or "").strip(),
            ]
            footer_title = " - ".join(part for part in footer_title_parts if part)
        if footer_title:
            apply_dynamic_footer(doc, footer_title)
        _fond = get_custom_fond(payload.get("template") or DEFAULT_TEMPLATE_ID)
        if _fond["header"] or _fond["footer"]:
            apply_custom_fond(doc, _fond, footer_title)
        force_update_fields_on_open(doc)

        if logo_bytes:
            logo_path = os.path.join(tempfile.gettempdir(), f"logo_{os.getpid()}_{random.randint(0, 999999)}.png")
            with open(logo_path, "wb") as f:
                f.write(logo_bytes)
            temp_files.append(logo_path)

            t = doc.add_table(rows=1, cols=1)
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            p = t.rows[0].cells[0].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            p.add_run().add_picture(logo_path, width=Inches(1.8))
            doc.add_paragraph()

        t_title = doc.add_heading(get_template_doc_title(payload), level=0)
        t_title.alignment = WD_ALIGN_PARAGRAPH.CENTER

        standalone = payload.get("template") in STANDALONE_TEMPLATE_IDS
        if payload.get("template") == "demande_materiel_smati":
            _render_demande_docx(doc, payload.get("demande") or {})
        elif payload.get("template") == "planning_smati":
            _render_planning_docx(doc, payload.get("planning") or {})
        else:
            tbl = doc.add_table(rows=9 + (1 if (payload.get("charge_affaire") or "").strip() else 0), cols=2)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl.style = 'Table Grid'

            meta = [
                ("N° Dossier :", payload.get("folder", "")),
                ("Date :", payload.get("date", "")),
                ("Technicien :", payload.get("technicien", "")),
                *((("Chargé d'affaire :", payload.get("charge_affaire", "").strip()),) if (payload.get("charge_affaire") or "").strip() else ()),
                ("Client :", payload.get("client", "")),
                ("Site :", payload.get("site", "")),
                ("Adresse Client :", payload.get("adresse", "")),
                ("Contact Client :", payload.get("contact", "")),
                ("Matériel :", payload.get("equipement", "")),
                ("N° de Série :", payload.get("serie", "")),
            ]
            for i, (k, v) in enumerate(meta):
                tbl.rows[i].cells[0].text = k
                tbl.rows[i].cells[1].text = v or "N/C"
                tbl.rows[i].cells[0].paragraphs[0].runs[0].font.bold = True

            doc.add_paragraph()

            if payload.get("include_map") and (payload.get("adresse") or "").strip():
                map_bytes = build_static_map_image(payload.get("adresse"))
                if map_bytes:
                    map_path = os.path.join(
                        tempfile.gettempdir(), f"map_{os.getpid()}_{random.randint(0, 999999)}.png"
                    )
                    with open(map_path, "wb") as f:
                        f.write(map_bytes)
                    temp_files.append(map_path)

                    doc.add_heading("Localisation", level=1)
                    p_map = doc.add_paragraph()
                    p_map.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_map.add_run().add_picture(map_path, width=Inches(6.0))
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    r_cap = p_cap.add_run(payload.get("adresse", ""))
                    r_cap.font.italic = True
                    r_cap.font.size = Pt(8.5)
                    doc.add_paragraph()

            doc.add_heading("Observations & Travaux", level=1)
            doc.add_paragraph((payload.get("observations") or "").strip() or "Aucune observation particulière.")

            armoire = payload.get("armoire") if payload.get("template") in ARMOIRE_TEMPLATE_IDS else None
            if armoire:
                notation = _render_armoire_section_docx(doc, armoire)
                if notation["verdict"]:
                    _add_watermark_stamp_docx(doc, notation["verdict_label"], notation["verdict_color_hex"])

            items = payload.get("items") or []
            if items and not armoire:
                doc.add_heading("Matériel & Prestations", level=1)
                tbl_item = doc.add_table(rows=len(items) + 2, cols=4)
                tbl_item.alignment = WD_TABLE_ALIGNMENT.CENTER
                tbl_item.style = 'Table Grid'

                headers = ["Désignation", "Qté", "P.U. HT", "Total HT"]
                for i, h in enumerate(headers):
                    cell = tbl_item.rows[0].cells[i]
                    cell.text = h
                    cell.paragraphs[0].runs[0].font.bold = True

                total_general_ht = 0.0
                for r, item in enumerate(items):
                    desig = str(item.get("designation", ""))
                    try:
                        qte = float(item.get("qte", 0) or 0)
                    except (TypeError, ValueError):
                        qte = 0.0
                    try:
                        pu = float(item.get("pu", 0) or 0)
                    except (TypeError, ValueError):
                        pu = 0.0
                    row_total = qte * pu
                    total_general_ht += row_total

                    tbl_item.rows[r + 1].cells[0].text = desig
                    tbl_item.rows[r + 1].cells[1].text = f"{qte:g}"
                    tbl_item.rows[r + 1].cells[2].text = f"{pu:.2f} €"
                    tbl_item.rows[r + 1].cells[3].text = f"{row_total:.2f} €"

                total_row = tbl_item.rows[len(items) + 1]
                total_row.cells[0].text = "TOTAL GENERAL HT"
                total_row.cells[0].paragraphs[0].runs[0].font.bold = True
                total_row.cells[3].text = f"{total_general_ht:.2f} €"
                total_row.cells[3].paragraphs[0].runs[0].font.bold = True

        content = payload.get("content") or []
        if content:
            doc.add_heading("Photos & remarques complémentaires", level=1)
            pending_pair = []

            def flush_pair():
                if not pending_pair:
                    return
                grid_table = doc.add_table(rows=1, cols=2)
                grid_table.alignment = WD_TABLE_ALIGNMENT.CENTER
                grid_table.autofit = False

                for col_idx, item in enumerate(pending_pair):
                    cell = grid_table.rows[0].cells[col_idx]
                    p = cell.paragraphs[0]
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

                    base_width = 2.3 if item["is_portrait"] else 2.9
                    width_spec = Inches(base_width * item.get("scale", 1.0))
                    p.add_run().add_picture(item["path"], width=width_spec)

                    if item["caption"]:
                        p_cap = cell.add_paragraph()
                        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        r_cap = p_cap.add_run(f"Figure : {item['caption']}")
                        r_cap.font.italic = True
                        r_cap.font.size = Pt(8.5)

                doc.add_paragraph()
                pending_pair.clear()

            for entry in content:
                if entry.get("type") == "photo":
                    idx = entry.get("photo_index")
                    if idx is None or idx < 0 or idx >= len(photos):
                        continue
                    raw_bytes = photos[idx]
                    jpeg_bytes, width, height = _prepare_image_bytes_for_jpeg(raw_bytes)
                    tmp_path = os.path.join(
                        tempfile.gettempdir(), f"photo_{os.getpid()}_{random.randint(0, 999999)}.jpg"
                    )
                    with open(tmp_path, "wb") as f:
                        f.write(jpeg_bytes)
                    temp_files.append(tmp_path)

                    pending_pair.append({
                        "path": tmp_path,
                        "caption": (entry.get("caption") or "").strip(),
                        "is_portrait": height > width,
                        "scale": float(entry.get("scale") or 1.0),
                    })
                    if len(pending_pair) == 2:
                        flush_pair()
                elif entry.get("type") == "text":
                    flush_pair()
                    text = (entry.get("text") or "").strip()
                    if text:
                        p_text = doc.add_paragraph()
                        p_text.add_run(text)

            flush_pair()

        sig_payload = payload.get("signatures") or {}
        sig_technicien = (sig_payload.get("technicien") or {}).get("nom") or payload.get("technicien", "")
        sig_client = (sig_payload.get("client") or {}).get("nom") or payload.get("client", "")
        sig_exterieur = (sig_payload.get("exterieur") or {}).get("nom") or ""

        doc.add_paragraph()
        doc.add_heading("Signatures", level=1)

        sig_table = doc.add_table(rows=2, cols=3)
        sig_table.alignment = WD_TABLE_ALIGNMENT.CENTER
        sig_table.style = 'Table Grid'

        columns = [
            ("Technicien", sig_technicien, (sig_payload.get("technicien") or {}).get("image")),
            ("Client", sig_client, (sig_payload.get("client") or {}).get("image")),
            ("Intervenant extérieur", sig_exterieur, (sig_payload.get("exterieur") or {}).get("image")),
        ]
        for col_idx, (label, name, _img) in enumerate(columns):
            header_cell = sig_table.rows[0].cells[col_idx]
            p_header = header_cell.paragraphs[0]
            p_header.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r_header = p_header.add_run(f"{label}\n{name or '—'}")
            r_header.font.bold = True
            r_header.font.size = Pt(10)

        sig_table.rows[1].height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
        sig_table.rows[1].height = Inches(0.9)

        for col_idx, (label, name, img_data) in enumerate(columns):
            img_bytes = _decode_data_url_or_b64(img_data)
            if not img_bytes:
                continue
            sig_png_path = os.path.join(
                tempfile.gettempdir(),
                f"signature_{slugify(label)}_{os.getpid()}_{random.randint(0, 999999)}.png"
            )
            with open(sig_png_path, "wb") as f:
                f.write(img_bytes)
            temp_files.append(sig_png_path)

            body_cell = sig_table.rows[1].cells[col_idx]
            p_body = body_cell.paragraphs[0]
            p_body.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_body = p_body.add_run()
            run_body.add_picture(sig_png_path, width=Inches(1.7))

        out_buf = io.BytesIO()
        doc.save(out_buf)
        return out_buf.getvalue()

    finally:
        for f in temp_files:
            if f and os.path.exists(f):
                try:
                    os.remove(f)
                except Exception:
                    pass


def build_report_pdf(payload, photos, logo_bytes=None):
    """
    Construit le rapport au format PDF, directement (sans passer par le
    modèle Word ni par une conversion externe), avec reportlab — une
    bibliothèque pure Python, sans dépendance système, donc compatible
    avec l'hébergement serverless de Vercel.

    Reprend les mêmes sections et les mêmes données que build_report_docx
    ci-dessus, mais avec sa propre mise en page (reportlab ne sait pas
    réutiliser le modèle Word : l'en-tête et le pied de page Mounier sont
    donc redessinés à partir des images du modèle, pour un rendu proche du .docx).
    """
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import cm
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_CENTER
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import (
        BaseDocTemplate, PageTemplate, Frame, Table, TableStyle,
        Paragraph, Spacer, Image as RLImage,
    )
    from reportlab.pdfgen.canvas import Canvas

    footer_title = (payload.get("filename") or "").strip()
    if not footer_title:
        footer_title_parts = [
            (payload.get("client") or "").strip(),
            (payload.get("equipement") or "").strip(),
        ]
        footer_title = " - ".join(part for part in footer_title_parts if part)
    footer_title = footer_title or "Rapport d'intervention"

    PAGE_W, PAGE_H = A4
    from reportlab.lib.utils import ImageReader
    letterhead = list(_pdf_letterhead_images())
    _fond = get_custom_fond(payload.get("template") or DEFAULT_TEMPLATE_ID)
    for _i, _part in enumerate(("header", "footer")):
        if _fond[_part]:
            letterhead[_i] = _fond[_part]

    def _ratio(raw, default):
        try:
            with Image.open(io.BytesIO(raw)) as _im:
                return _im.height / _im.width
        except Exception:
            return default
    HEADER_H = PAGE_W * _ratio(letterhead[0], 389.0 / 1821.0) if letterhead[0] else 0
    FOOTER_H = PAGE_W * _ratio(letterhead[1], 236.0 / 1654.0) if letterhead[1] else 1.5 * cm
    MARGIN = 2 * cm
    BOTTOM_MARGIN = FOOTER_H + 1.0 * cm   # place du pied de page
    TOP_MARGIN = HEADER_H + 0.3 * cm      # place de l'en-tête
    USABLE_W = PAGE_W - 2 * MARGIN

    styles = getSampleStyleSheet()
    style_h1 = ParagraphStyle(
        "RPTitle", parent=styles["Heading1"], alignment=TA_CENTER, fontSize=18, spaceAfter=14,
    )
    style_h2 = ParagraphStyle(
        "RPHeading", parent=styles["Heading2"], fontSize=12,
        textColor=colors.HexColor("#1D4ED8"), spaceBefore=12, spaceAfter=6,
    )
    style_body = ParagraphStyle("RPBody", parent=styles["Normal"], fontSize=10, leading=14)
    style_body_center = ParagraphStyle(
        "RPBodyCenter", parent=style_body, alignment=TA_CENTER, fontSize=9,
    )
    style_caption = ParagraphStyle(
        "RPCaption", parent=styles["Normal"], fontName="Helvetica-Oblique",
        fontSize=8, leading=10, alignment=TA_CENTER,
    )
    style_sig_label = ParagraphStyle(
        "RPSigLabel", parent=styles["Normal"], fontSize=9, alignment=TA_CENTER, leading=13,
    )
    style_th = ParagraphStyle(
        "RPTableHeader", parent=styles["Normal"], fontName="Helvetica-Bold",
        fontSize=9, leading=11, textColor=colors.white,
    )
    style_th_center = ParagraphStyle("RPTableHeaderCenter", parent=style_th, alignment=TA_CENTER)

    # Rempli plus loin si le rapport est une grille "verif_armoire" notée :
    # permet à NumberedCanvas (défini ici, avant que l'armoire ne soit
    # traitée plus bas) de savoir, au moment du rendu final, s'il doit
    # dessiner le tampon de résultat sur la première page.
    watermark_info = {"text": None, "color_hex": None}

    class NumberedCanvas(Canvas):
        """Canvas à deux passes : permet d'afficher « Page X / Y » en pied
        de page, Y (le nombre total de pages) n'étant connu qu'une fois le
        document entièrement généré."""
        def __init__(self, *args, **kwargs):
            Canvas.__init__(self, *args, **kwargs)
            self._saved_page_states = []

        def showPage(self):
            self._saved_page_states.append(dict(self.__dict__))
            self._startPage()

        def save(self):
            total_pages = len(self._saved_page_states)
            for state in self._saved_page_states:
                self.__dict__.update(state)
                self._draw_footer(total_pages)
                if self._pageNumber == 1:
                    self._draw_watermark()
                Canvas.showPage(self)
            Canvas.save(self)

        def _draw_footer(self, total_pages):
            self.saveState()
            # Fond de page Mounier (identique au modèle Word)
            if letterhead[0]:
                try:
                    self.drawImage(ImageReader(io.BytesIO(letterhead[0])), 0, PAGE_H - HEADER_H,
                                   width=PAGE_W, height=HEADER_H)
                except Exception:
                    pass
            if letterhead[1]:
                try:
                    self.drawImage(ImageReader(io.BytesIO(letterhead[1])), 0, 0,
                                   width=PAGE_W, height=FOOTER_H)
                except Exception:
                    pass
            fy = FOOTER_H + 0.25 * cm
            self.setStrokeColor(colors.black)
            self.setLineWidth(0.5)
            self.line(MARGIN, fy, PAGE_W - 1 * cm, fy)
            self.setFont("Times-Roman", 8)
            self.setFillColor(colors.black)
            self.drawString(MARGIN, fy + 0.15 * cm, footer_title)
            self.drawRightString(PAGE_W - 1 * cm, fy + 0.15 * cm, f"Page {self._pageNumber} / {total_pages}")
            self.restoreState()

        def _draw_watermark(self):
            """Tampon diagonal (façon filigrane) sur la première page
            uniquement, reprenant le verdict de la notation automatique."""
            text = watermark_info.get("text")
            if not text:
                return
            from reportlab.pdfbase.pdfmetrics import stringWidth
            color = colors.HexColor(f"#{watermark_info['color_hex']}")
            box_w, box_h = 13.5 * cm, 4.2 * cm
            font_name = "Helvetica-Bold"
            font_size = 26
            max_text_w = box_w - 1.2 * cm
            while font_size > 10 and stringWidth(text, font_name, font_size) > max_text_w:
                font_size -= 1

            self.saveState()
            self.translate(PAGE_W / 2, PAGE_H / 2)
            self.rotate(16)
            self.setStrokeColor(color)
            self.setLineWidth(3.2)
            self.roundRect(-box_w / 2, -box_h / 2, box_w, box_h, 14, stroke=1, fill=0)
            self.setFillColor(color)
            self.setFont(font_name, font_size)
            self.drawCentredString(0, -font_size * 0.32, text)
            self.restoreState()

    def scaled_image(raw_bytes, max_w, max_h):
        with Image.open(io.BytesIO(raw_bytes)) as im:
            im = ImageOps.exif_transpose(im)
            w, h = im.size
        ratio = min(max_w / w, max_h / h, 1.0) if w and h else 1.0
        return RLImage(io.BytesIO(raw_bytes), width=w * ratio, height=h * ratio)

    buf = io.BytesIO()
    doc = BaseDocTemplate(
        buf, pagesize=A4,
        leftMargin=MARGIN, rightMargin=MARGIN, topMargin=TOP_MARGIN, bottomMargin=BOTTOM_MARGIN,
    )
    frame = Frame(MARGIN, BOTTOM_MARGIN, USABLE_W, PAGE_H - TOP_MARGIN - BOTTOM_MARGIN, id="main")
    doc.addPageTemplates([PageTemplate(id="report", frames=[frame])])

    story = []

    if logo_bytes:
        try:
            img = scaled_image(logo_bytes, 4 * cm, 2.2 * cm)
            img.hAlign = "RIGHT"
            story.append(img)
            story.append(Spacer(1, 6))
        except Exception:
            pass

    story.append(Paragraph(get_template_doc_title(payload), style_h1))

    if payload.get("template") in STANDALONE_TEMPLATE_IDS:
        story.extend(_standalone_story_pdf(payload, style_h2, style_body, USABLE_W))
        armoire = None
    else:
        meta = [
            ("N° Dossier :", payload.get("folder", "")),
            ("Date :", payload.get("date", "")),
            ("Technicien :", payload.get("technicien", "")),
            *((("Chargé d'affaire :", payload.get("charge_affaire", "").strip()),) if (payload.get("charge_affaire") or "").strip() else ()),
            ("Client :", payload.get("client", "")),
            ("Site :", payload.get("site", "")),
            ("Adresse Client :", payload.get("adresse", "")),
            ("Contact Client :", payload.get("contact", "")),
            ("Matériel :", payload.get("equipement", "")),
            ("N° de Série :", payload.get("serie", "")),
        ]
        meta_data = [
            [Paragraph(f"<b>{k}</b>", style_body), Paragraph(v or "N/C", style_body)]
            for k, v in meta
        ]
        meta_table = Table(meta_data, colWidths=[4.5 * cm, USABLE_W - 4.5 * cm])
        meta_table.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F1F5F9")),
            ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        story.append(meta_table)
        story.append(Spacer(1, 6))

        if payload.get("include_map") and (payload.get("adresse") or "").strip():
            map_bytes = build_static_map_image(payload.get("adresse"))
            if map_bytes:
                story.append(Paragraph("Localisation", style_h2))
                map_img = scaled_image(map_bytes, USABLE_W, 9 * cm)
                map_img.hAlign = "CENTER"
                story.append(map_img)
                story.append(Paragraph(payload.get("adresse", ""), style_caption))
                story.append(Spacer(1, 6))

        story.append(Paragraph("Observations &amp; Travaux", style_h2))
        story.append(Paragraph(
            (payload.get("observations") or "").strip() or "Aucune observation particulière.",
            style_body,
        ))

        armoire = payload.get("armoire") if payload.get("template") in ARMOIRE_TEMPLATE_IDS else None
        if armoire:
            story.append(Paragraph("Grille de vérification &mdash; Fiche de contrôle armoire V2024", style_h2))

            meta_a = [
                ("N° d'Affaire :", armoire.get("affaire", "")),
                ("Identification de l'armoire :", armoire.get("identification", "")),
                ("Plan n° :", armoire.get("plan", "")),
                ("Indice :", armoire.get("indice", "")),
                ("Nom du câbleur :", armoire.get("cableur", "")),
                ("Nom du contrôleur :", armoire.get("controleur", "")),
                ("Type de contrôle :", "Réglementaire" if armoire.get("reglementaire") else "Non réglementaire"),
            ]
            meta_a_data = [
                [Paragraph(f"<b>{k}</b>", style_body), Paragraph(v or "N/C", style_body)]
                for k, v in meta_a
            ]
            meta_a_table = Table(meta_a_data, colWidths=[5.5 * cm, USABLE_W - 5.5 * cm])
            meta_a_table.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F1F5F9")),
                ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]))
            story.append(meta_a_table)
            story.append(Spacer(1, 8))

            result_colors = {"OK": "#10B981", "NOK": "#E11D48", "SO": "#64748B"}
            result_labels = {"OK": "OK", "NOK": "NOK", "SO": "NC"}

            for section in armoire.get("sections") or []:
                story.append(Paragraph(section.get("title", ""), style_h2))
                if section.get("note"):
                    story.append(Paragraph(section["note"], style_caption))
                    story.append(Spacer(1, 3))

                check_items = [it for it in (section.get("items") or []) if it.get("type") != "text"]
                text_items = [it for it in (section.get("items") or []) if it.get("type") == "text"]

                if check_items:
                    # Colonne "Résultat" réduite au minimum pour tenir sur "NOK"
                    # (la plus longue des 3 valeurs : OK, NOK, NC), le gain de
                    # place revient à "Point de contrôle" pour viser une seule
                    # ligne par point de contrôle. Les en-têtes passent par des
                    # Paragraph (comme le corps du tableau) pour que les plus
                    # longs ("Modification / problème constaté") se replient
                    # sur plusieurs lignes au lieu de déborder de la page.
                    label_w, result_w = 11.0 * cm, 1.1 * cm
                    comment_w = USABLE_W - label_w - result_w
                    data = [[
                        Paragraph("Point de contrôle", style_th),
                        Paragraph("Rés.", style_th_center),
                        Paragraph("Modification / problème constaté", style_th),
                    ]]
                    for item in check_items:
                        label = item.get("label", "")
                        if item.get("reg"):
                            label += ' <font color="#D97706">[Réglementaire]</font>'
                        value = item.get("value", "")
                        color = result_colors.get(value, "#94A3B8")
                        result_text = f'<font color="{color}"><b>{result_labels.get(value, "—")}</b></font>'
                        data.append([
                            Paragraph(label, style_body),
                            Paragraph(result_text, style_body_center),
                            Paragraph(item.get("comment", "") or "", style_body),
                        ])
                    chk_table = Table(data, colWidths=[label_w, result_w, comment_w], repeatRows=1)
                    chk_table.setStyle(TableStyle([
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")),
                        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                        ("FONTSIZE", (0, 0), (-1, -1), 9),
                        ("VALIGN", (0, 0), (-1, -1), "TOP"),
                        ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ]))
                    story.append(chk_table)
                    story.append(Spacer(1, 6))

                for item in text_items:
                    story.append(Paragraph(
                        f"<b>{item.get('label', '')} :</b> {item.get('comment', '') or '—'}", style_body,
                    ))
                    story.append(Spacer(1, 6))

            notation = _compute_armoire_notation(armoire)
            if notation["verdict"]:
                style_pct = ParagraphStyle(
                    "RPArmoirePct", parent=styles["Normal"], alignment=TA_CENTER, fontSize=9,
                    fontName="Helvetica-Oblique", textColor=colors.HexColor("#64748B"), spaceBefore=4,
                )
                story.append(Paragraph(
                    f"Taux de conformité : {notation['percentage']:.0f} % "
                    f"({notation['ok']} point(s) conforme(s) sur {notation['considered']} évalué(s), NC exclus)",
                    style_pct,
                ))
                style_result = ParagraphStyle(
                    "RPArmoireResult", parent=styles["Normal"], alignment=TA_CENTER, fontSize=13,
                    textColor=colors.HexColor(f"#{notation['verdict_color_hex']}"), spaceBefore=2, spaceAfter=6,
                )
                story.append(Paragraph(notation["verdict_label"], style_result))
                watermark_info["text"] = notation["verdict_label"]
                watermark_info["color_hex"] = notation["verdict_color_hex"]

        items = payload.get("items") or []
        if items and not armoire:
            story.append(Paragraph("Matériel &amp; Prestations", style_h2))
            qte_w, pu_w, total_w = 1.6 * cm, 2.6 * cm, 2.6 * cm
            desig_w = USABLE_W - (qte_w + pu_w + total_w)

            data = [["Désignation", "Qté", "P.U. HT", "Total HT"]]
            total_general_ht = 0.0
            for item in items:
                desig = str(item.get("designation", ""))
                try:
                    qte = float(item.get("qte", 0) or 0)
                except (TypeError, ValueError):
                    qte = 0.0
                try:
                    pu = float(item.get("pu", 0) or 0)
                except (TypeError, ValueError):
                    pu = 0.0
                row_total = qte * pu
                total_general_ht += row_total
                data.append([desig, f"{qte:g}", f"{pu:.2f} €", f"{row_total:.2f} €"])
            total_row_idx = len(data)
            data.append(["TOTAL GENERAL HT", "", "", f"{total_general_ht:.2f} €"])

            item_table = Table(data, colWidths=[desig_w, qte_w, pu_w, total_w], repeatRows=1)
            item_table.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1D4ED8")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("ALIGN", (1, 0), (-1, -1), "RIGHT"),
                ("ALIGN", (0, 0), (0, -1), "LEFT"),
                ("FONTSIZE", (0, 0), (-1, -1), 9),
                ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                ("SPAN", (0, total_row_idx), (2, total_row_idx)),
                ("FONTNAME", (0, total_row_idx), (-1, total_row_idx), "Helvetica-Bold"),
                ("BACKGROUND", (0, total_row_idx), (-1, total_row_idx), colors.HexColor("#EFF6FF")),
            ]))
            story.append(item_table)
            story.append(Spacer(1, 6))

    content = payload.get("content") or []
    if content:
        story.append(Paragraph("Photos &amp; remarques complémentaires", style_h2))
        pending_pair = []
        gap = 0.4 * cm
        cell_w = (USABLE_W - gap) / 2

        def flush_pair():
            if not pending_pair:
                return
            row_cells = []
            for item in pending_pair:
                try:
                    img = scaled_image(item["raw"], cell_w - 0.4 * cm, 7 * cm)
                    img.hAlign = "CENTER"
                except Exception:
                    continue
                cell_content = [img]
                if item["caption"]:
                    cell_content.append(Spacer(1, 3))
                    cell_content.append(Paragraph(f"Figure : {item['caption']}", style_caption))
                row_cells.append(cell_content)
            while len(row_cells) < 2:
                row_cells.append([Paragraph("", style_caption)])
            t = Table([row_cells], colWidths=[cell_w, cell_w])
            t.setStyle(TableStyle([
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
            ]))
            story.append(t)
            pending_pair.clear()

        for entry in content:
            if entry.get("type") == "photo":
                idx = entry.get("photo_index")
                if idx is None or idx < 0 or idx >= len(photos):
                    continue
                pending_pair.append({
                    "raw": photos[idx],
                    "caption": (entry.get("caption") or "").strip(),
                })
                if len(pending_pair) == 2:
                    flush_pair()
            elif entry.get("type") == "text":
                flush_pair()
                text = (entry.get("text") or "").strip()
                if text:
                    story.append(Paragraph(text, style_body))
                    story.append(Spacer(1, 6))
        flush_pair()

    sig_payload = payload.get("signatures") or {}
    sig_technicien = (sig_payload.get("technicien") or {}).get("nom") or payload.get("technicien", "")
    sig_client = (sig_payload.get("client") or {}).get("nom") or payload.get("client", "")
    sig_exterieur = (sig_payload.get("exterieur") or {}).get("nom") or ""

    story.append(Spacer(1, 4))
    story.append(Paragraph("Signatures", style_h2))

    columns = [
        ("Technicien", sig_technicien, (sig_payload.get("technicien") or {}).get("image")),
        ("Client", sig_client, (sig_payload.get("client") or {}).get("image")),
        ("Intervenant extérieur", sig_exterieur, (sig_payload.get("exterieur") or {}).get("image")),
    ]
    sig_col_w = USABLE_W / 3
    header_row, img_row = [], []
    for label, name, img_data in columns:
        header_row.append(Paragraph(f"<b>{label}</b><br/>{name or '—'}", style_sig_label))
        img_bytes = _decode_data_url_or_b64(img_data)
        if img_bytes:
            try:
                img = scaled_image(img_bytes, sig_col_w - 0.6 * cm, 2.3 * cm)
                img.hAlign = "CENTER"
                img_row.append(img)
                continue
            except Exception:
                pass
        img_row.append(Paragraph("", style_sig_label))

    sig_table = Table([header_row, img_row], colWidths=[sig_col_w] * 3, rowHeights=[None, 2.6 * cm])
    sig_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 0), (-1, -1), 6), ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    story.append(sig_table)

    doc.build(story, canvasmaker=NumberedCanvas)
    return buf.getvalue()


# ======================================================================
#  Routes Flask
# ======================================================================
@app.post("/api/auth/register")
def register():
    data = request.get_json(force=True, silent=True) or {}
    email = (data.get("email") or "").strip().lower()
    password = data.get("password") or ""
    if not email or "@" not in email or len(password) < 6:
        return jsonify({"error": "Email invalide ou mot de passe trop court (6 caractères minimum)."}), 400

    existing = db_fetchone("SELECT id FROM users WHERE email = %s", (email,))
    if existing:
        return jsonify({"error": "Un compte existe déjà avec cet email."}), 409

    user_id = db_insert_returning_id(
        "INSERT INTO users (email, password_hash) VALUES (%s, %s)",
        (email, auth_hash_password(password)),
    )
    token = auth_create_token(user_id, email)
    resp = jsonify({"id": user_id, "email": email, "role": DEFAULT_ROLE, "templates": _role_templates(DEFAULT_ROLE)})
    _set_auth_cookie(resp, token)
    return resp


@app.post("/api/auth/login")
def login():
    data = request.get_json(force=True, silent=True) or {}
    email = (data.get("email") or "").strip().lower()
    password = data.get("password") or ""

    user = db_fetchone("SELECT id, email, password_hash, role FROM users WHERE email = %s", (email,))
    if not user or not auth_verify_password(password, user["password_hash"]):
        return jsonify({"error": "Email ou mot de passe incorrect."}), 401

    token = auth_create_token(user["id"], user["email"])
    resp = jsonify({"id": user["id"], "email": user["email"], "role": user["role"], "templates": _role_templates(user["role"])})
    _set_auth_cookie(resp, token)
    return resp


@app.post("/api/auth/logout")
def logout():
    resp = jsonify({"ok": True})
    resp.set_cookie("token", "", expires=0, path="/")
    return resp


@app.get("/api/auth/me")
@login_required
def me():
    user = db_fetchone("SELECT id, email, role FROM users WHERE id = %s", (g.user_id,))
    if not user:
        return jsonify({"error": "Utilisateur introuvable"}), 404
    user["templates"] = _role_templates(user["role"])
    return jsonify(user)


@app.get("/api/clients")
@login_required
def list_clients():
    # Bibliothèque partagée entre tous les comptes : pas de filtre par
    # utilisateur, tout le monde voit (et peut gérer) les mêmes clients.
    clients = db_fetchall("SELECT id, nom FROM clients ORDER BY nom")
    for c in clients:
        c["sites"] = db_fetchall(
            "SELECT id, site, adresse, contact FROM sites WHERE client_id = %s ORDER BY id", (c["id"],)
        )
    return jsonify(clients)


@app.post("/api/clients")
@login_required
def create_client():
    data = request.get_json(force=True, silent=True) or {}
    nom = (data.get("nom") or "").strip()
    if not nom:
        return jsonify({"error": "Le nom du client est obligatoire."}), 400

    client_id = db_insert_returning_id(
        "INSERT INTO clients (user_id, nom) VALUES (%s, %s)", (g.user_id, nom)
    )
    site = (data.get("site") or "").strip()
    adresse = (data.get("adresse") or "").strip()
    contact = (data.get("contact") or "").strip()
    if site or adresse or contact:
        db_insert_returning_id(
            "INSERT INTO sites (client_id, site, adresse, contact) VALUES (%s, %s, %s, %s)",
            (client_id, site, adresse, contact),
        )
    return jsonify({"id": client_id, "nom": nom}), 201


@app.put("/api/clients/<int:client_id>")
@login_required
def update_client(client_id):
    owner = db_fetchone("SELECT id FROM clients WHERE id = %s", (client_id,))
    if not owner:
        return jsonify({"error": "Client introuvable."}), 404
    data = request.get_json(force=True, silent=True) or {}
    nom = (data.get("nom") or "").strip()
    if not nom:
        return jsonify({"error": "Le nom du client est obligatoire."}), 400
    db_execute("UPDATE clients SET nom = %s WHERE id = %s", (nom, client_id))
    return jsonify({"ok": True})


@app.put("/api/sites/<int:site_id>")
@login_required
def update_site(site_id):
    row = db_fetchone("SELECT id FROM sites WHERE id = %s", (site_id,))
    if not row:
        return jsonify({"error": "Site introuvable."}), 404
    data = request.get_json(force=True, silent=True) or {}
    db_execute(
        "UPDATE sites SET site = %s, adresse = %s, contact = %s WHERE id = %s",
        ((data.get("site") or "").strip(), (data.get("adresse") or "").strip(),
         (data.get("contact") or "").strip(), site_id),
    )
    return jsonify({"ok": True})


@app.post("/api/clients/<int:client_id>/sites")
@login_required
def add_site(client_id):
    owner = db_fetchone("SELECT id FROM clients WHERE id = %s", (client_id,))
    if not owner:
        return jsonify({"error": "Client introuvable."}), 404
    data = request.get_json(force=True, silent=True) or {}
    site_id = db_insert_returning_id(
        "INSERT INTO sites (client_id, site, adresse, contact) VALUES (%s, %s, %s, %s)",
        (client_id, (data.get("site") or "").strip(), (data.get("adresse") or "").strip(),
         (data.get("contact") or "").strip()),
    )
    return jsonify({"id": site_id}), 201


@app.delete("/api/clients/<int:client_id>")
@login_required
def delete_client(client_id):
    owner = db_fetchone("SELECT id FROM clients WHERE id = %s", (client_id,))
    if not owner:
        return jsonify({"error": "Client introuvable."}), 404
    db_execute("DELETE FROM sites WHERE client_id = %s", (client_id,))
    db_execute("DELETE FROM clients WHERE id = %s", (client_id,))
    return jsonify({"ok": True})


@app.delete("/api/sites/<int:site_id>")
@login_required
def delete_site(site_id):
    row = db_fetchone("SELECT id FROM sites WHERE id = %s", (site_id,))
    if not row:
        return jsonify({"error": "Site introuvable."}), 404
    db_execute("DELETE FROM sites WHERE id = %s", (site_id,))
    return jsonify({"ok": True})


@app.get("/api/techniciens")
@login_required
def list_techniciens():
    # Bibliothèque partagée entre tous les comptes.
    return jsonify(db_fetchall("SELECT id, nom FROM techniciens ORDER BY nom"))


@app.post("/api/techniciens")
@login_required
def create_technicien():
    data = request.get_json(force=True, silent=True) or {}
    nom = (data.get("nom") or "").strip()
    if not nom:
        return jsonify({"error": "Le nom du technicien est obligatoire."}), 400
    tech_id = db_insert_returning_id(
        "INSERT INTO techniciens (user_id, nom) VALUES (%s, %s)", (g.user_id, nom)
    )
    return jsonify({"id": tech_id, "nom": nom}), 201


@app.put("/api/techniciens/<int:tech_id>")
@login_required
def update_technicien(tech_id):
    owner = db_fetchone("SELECT id FROM techniciens WHERE id = %s", (tech_id,))
    if not owner:
        return jsonify({"error": "Technicien introuvable."}), 404
    data = request.get_json(force=True, silent=True) or {}
    nom = (data.get("nom") or "").strip()
    if not nom:
        return jsonify({"error": "Le nom du technicien est obligatoire."}), 400
    db_execute("UPDATE techniciens SET nom = %s WHERE id = %s", (nom, tech_id))
    return jsonify({"ok": True})


@app.delete("/api/techniciens/<int:tech_id>")
@login_required
def delete_technicien(tech_id):
    owner = db_fetchone("SELECT id FROM techniciens WHERE id = %s", (tech_id,))
    if not owner:
        return jsonify({"error": "Technicien introuvable."}), 404
    db_execute("DELETE FROM techniciens WHERE id = %s", (tech_id,))
    return jsonify({"ok": True})


def _clean_ca(data):
    nom = (data.get("nom") or "").strip()
    email = (data.get("email") or "").strip()
    if not nom:
        return None, None, "Le nom du chargé d'affaire est obligatoire."
    if email and not re.match(r"^[^@\s,;]+@[^@\s,;]+\.[^@\s,;]+$", email):
        return None, None, "L'adresse e-mail du chargé d'affaire n'est pas valide."
    return nom, email, None


@app.get("/api/charges-affaire")
@login_required
def list_charges_affaire():
    # Bibliothèque partagée entre tous les comptes (comme les techniciens).
    return jsonify(db_fetchall("SELECT id, nom, email FROM charges_affaire ORDER BY nom"))


@app.post("/api/charges-affaire")
@login_required
def create_charge_affaire():
    nom, email, err = _clean_ca(request.get_json(force=True, silent=True) or {})
    if err:
        return jsonify({"error": err}), 400
    ca_id = db_insert_returning_id(
        "INSERT INTO charges_affaire (user_id, nom, email) VALUES (%s, %s, %s)", (g.user_id, nom, email))
    return jsonify({"id": ca_id, "nom": nom, "email": email}), 201


@app.put("/api/charges-affaire/<int:ca_id>")
@login_required
def update_charge_affaire(ca_id):
    if not db_fetchone("SELECT id FROM charges_affaire WHERE id = %s", (ca_id,)):
        return jsonify({"error": "Chargé d'affaire introuvable."}), 404
    nom, email, err = _clean_ca(request.get_json(force=True, silent=True) or {})
    if err:
        return jsonify({"error": err}), 400
    db_execute("UPDATE charges_affaire SET nom = %s, email = %s WHERE id = %s", (nom, email, ca_id))
    return jsonify({"ok": True})


@app.delete("/api/charges-affaire/<int:ca_id>")
@login_required
def delete_charge_affaire(ca_id):
    if not db_fetchone("SELECT id FROM charges_affaire WHERE id = %s", (ca_id,)):
        return jsonify({"error": "Chargé d'affaire introuvable."}), 404
    db_execute("DELETE FROM charges_affaire WHERE id = %s", (ca_id,))
    return jsonify({"ok": True})


@app.get("/api/logos")
@login_required
def list_logos():
    # Bibliothèque partagée entre tous les comptes.
    return jsonify(db_fetchall("SELECT id, nom, url FROM logos ORDER BY nom"))


@app.post("/api/logos")
@login_required
def upload_logo():
    nom = (request.form.get("nom") or "").strip()
    file = request.files.get("fichier")
    if not nom or not file:
        return jsonify({"error": "Nom et fichier requis."}), 400

    try:
        url = blob_upload_bytes(file.read(), file.filename, file.mimetype or "image/png")
        logo_id = db_insert_returning_id(
            "INSERT INTO logos (user_id, nom, url) VALUES (%s, %s, %s)", (g.user_id, nom, url)
        )
    except Exception as e:
        # Message explicite (ex : store Blob « Private ») au lieu d'un 500 HTML
        # que le navigateur afficherait sous la forme « Erreur serveur (500) ».
        print(f"Échec de l'ajout du logo à la bibliothèque : {e}")
        traceback.print_exc()
        return jsonify({"error": f"Logo non enregistré : {e}"}), 502
    return jsonify({"id": logo_id, "nom": nom, "url": url}), 201


@app.patch("/api/logos/<int:logo_id>")
@login_required
def rename_logo(logo_id):
    nom = ((request.get_json(force=True, silent=True) or {}).get("nom") or "").strip()[:120]
    if not nom:
        return jsonify({"error": "Nom requis."}), 400
    if not db_fetchone("SELECT id FROM logos WHERE id = %s", (logo_id,)):
        return jsonify({"error": "Logo introuvable."}), 404
    db_execute("UPDATE logos SET nom = %s WHERE id = %s", (nom, logo_id))
    return jsonify({"ok": True})


@app.delete("/api/logos/<int:logo_id>")
@login_required
def delete_logo(logo_id):
    owner = db_fetchone("SELECT id FROM logos WHERE id = %s", (logo_id,))
    if not owner:
        return jsonify({"error": "Logo introuvable."}), 404
    db_execute("DELETE FROM logos WHERE id = %s", (logo_id,))
    return jsonify({"ok": True})


def _extract_technicien(data, is_pdf):
    """Retrouve le nom du technicien dans un rapport déjà généré (ligne « Technicien : … »)."""
    try:
        if is_pdf:
            from pypdf import PdfReader
            text = "\n".join((p.extract_text() or "") for p in PdfReader(io.BytesIO(data)).pages[:2])
            m = re.search(r"Technicien\s*:\s*([^\n]+)", text)
            return (m.group(1).strip() if m else "")[:120]
        doc = Document(io.BytesIO(data))
        for table in doc.tables:
            for row in table.rows:
                cells = [c.text.strip() for c in row.cells]
                for i, t in enumerate(cells[:-1]):
                    if re.fullmatch(r"Technicien\s*:?", t, re.I) and cells[i + 1] and cells[i + 1] != t:
                        return cells[i + 1][:120]
    except Exception as e:
        print(f"Avertissement : technicien non retrouvé ({e})")
    return ""


def _backfill_techniciens(limit=10):
    """Rapports générés avant l'enregistrement du technicien : on le relit dans le fichier (par lots)."""
    rows = db_fetchall("SELECT id, nom, url FROM rapports WHERE technicien IS NULL ORDER BY id DESC LIMIT %s", (limit,))
    for r in rows:
        value = ""
        try:
            url = r["url"] or ""
            if url.startswith("/local-blob/"):
                data = blob_read_local(url.rsplit("/", 1)[-1])
            else:
                resp = requests.get(url, timeout=8)
                resp.raise_for_status()
                data = resp.content
            if data:
                value = _extract_technicien(data, (r["nom"] or url).lower().endswith(".pdf"))
        except Exception as e:
            print(f"Avertissement : rapport {r.get('id')} illisible pour le technicien ({e})")
        db_execute("UPDATE rapports SET technicien = %s WHERE id = %s", (value, r["id"]))


@app.get("/api/rapports")
@login_required
def list_rapports():
    try:
        _backfill_techniciens()
    except Exception as e:
        print(f"Avertissement : récupération des techniciens ignorée ({e})")
    # Historique partagé : tous les rapports générés par n'importe quel
    # compte, visibles par tout le monde (plus seulement les siens).
    return jsonify(db_fetchall(
        "SELECT id, nom, client, technicien, date_rapport, url, taille_octets, created_at "
        "FROM rapports ORDER BY created_at DESC, id DESC"
    ))


@app.delete("/api/rapports/<int:rapport_id>")
@login_required
def delete_rapport(rapport_id):
    owner = db_fetchone("SELECT id FROM rapports WHERE id = %s", (rapport_id,))
    if not owner:
        return jsonify({"error": "Rapport introuvable."}), 404
    db_execute("DELETE FROM rapports WHERE id = %s", (rapport_id,))
    return jsonify({"ok": True})


# ======================================================================
#  Brouillon du rapport en cours (un par technicien) : repris plus tard,
#  même après fermeture du navigateur ou depuis un autre appareil.
# ======================================================================
DRAFT_MAX_BYTES = 1_500_000       # JSON du brouillon (les photos sont envoyées à part, vers Blob)
DRAFT_PHOTO_MAX_BYTES = int(4.3 * 1024 * 1024)


DRAFT_MAX_PER_USER = 20            # brouillons non générés par technicien
DRAFT_ALERT_THRESHOLD = 5          # au-delà : e-mail d'avertissement au technicien
DRAFT_ALERT_REPEAT_DAYS = 7        # rappel au plus une fois par semaine
DRAFT_PURGE_DAYS = 90              # brouillon non touché depuis N jours : supprimé
DRAFT_PURGE_GENERATED_DAYS = 14    # brouillon déjà généré : supprimé après N jours


def _draft_title(data, template):
    f = (data or {}).get("fields") or {}
    who = " — ".join(x.strip() for x in (f.get("fClient") or "", f.get("fSite") or f.get("fEquipement") or "") if x and x.strip())
    label = (REPORT_TEMPLATES.get(template) or {}).get("label", "Rapport")
    return (who or "Sans titre")[:120] + f" ({label})"


def _draft_purge(user_id):
    """Nettoyage paresseux des vieux brouillons de l'utilisateur."""
    try:
        for row in db_fetchall("SELECT id, updated_at, genere_le FROM rapports_brouillons WHERE user_id = %s", (user_id,)):
            age = _age_days(row.get("updated_at"))
            if age is None:
                continue
            if age > DRAFT_PURGE_DAYS or (row.get("genere_le") and age > DRAFT_PURGE_GENERATED_DAYS):
                db_execute("DELETE FROM rapports_brouillons WHERE id = %s AND user_id = %s", (row["id"], user_id))
    except Exception as e:
        print(f"Avertissement : purge des brouillons ignorée ({e})")


def _age_days(value):
    if not value:
        return None
    try:
        if isinstance(value, str):
            dt = datetime.fromisoformat(value.replace("Z", "+00:00").replace(" ", "T"))
        else:
            dt = value
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=timezone.utc)
        return (datetime.now(timezone.utc) - dt).total_seconds() / 86400.0
    except Exception:
        return None


def _draft_count(user_id):
    row = db_fetchone("SELECT COUNT(*) AS n FROM rapports_brouillons WHERE user_id = %s AND genere_le IS NULL", (user_id,))
    return int((row or {}).get("n") or 0)


def _check_draft_alert(user_id, send=True):
    """Plus de 5 rapports non générés → e-mail d'avertissement au technicien (au plus 1 par semaine)."""
    try:
        n = _draft_count(user_id)
        if n <= DRAFT_ALERT_THRESHOLD:
            db_execute("DELETE FROM alertes_brouillons WHERE user_id = %s", (user_id,))   # ré-armé pour la prochaine fois
            return False
        if not send:
            return False
        last = db_fetchone("SELECT last_sent FROM alertes_brouillons WHERE user_id = %s", (user_id,))
        age = _age_days((last or {}).get("last_sent")) if last else None
        if last and age is not None and age < DRAFT_ALERT_REPEAT_DAYS:
            return False
        if not ((GMAIL_USER and GMAIL_APP_PASSWORD) or RESEND_API_KEY):
            return False
        user = db_fetchone("SELECT email FROM users WHERE id = %s", (user_id,)) or {}
        email = (user.get("email") or "").strip()
        if "@" not in email:
            return False
        rows = db_fetchall("SELECT titre, updated_at FROM rapports_brouillons WHERE user_id = %s AND genere_le IS NULL "
                           "ORDER BY updated_at ASC", (user_id,))
        lines = [f"  - {r['titre']} (modifié le {str(r['updated_at'])[:10]})" for r in rows]
        body = (
            "Bonjour,\n\n"
            f"Vous avez actuellement {n} rapports commencés mais non générés (seuil d'alerte : {DRAFT_ALERT_THRESHOLD}) :\n\n"
            + "\n".join(lines) + "\n\n"
            "Pensez à les terminer et à les générer (Word ou PDF), ou à supprimer ceux qui ne sont plus utiles, "
            f"depuis le bouton « Mes brouillons » de l'application. Les brouillons sont supprimés automatiquement après {DRAFT_PURGE_DAYS} jours "
            f"sans modification, et vous êtes limité à {DRAFT_MAX_PER_USER} brouillons.\n\n"
            "Cordialement,\nMounier SAS — Rapports d'intervention"
        )
        send_email_with_attachment(email, f"{n} rapports non générés en attente", body, None, None, None)
        db_execute("DELETE FROM alertes_brouillons WHERE user_id = %s", (user_id,))
        db_execute("INSERT INTO alertes_brouillons (user_id) VALUES (%s)", (user_id,))
        return True
    except Exception as e:
        print(f"Avertissement : e-mail d'alerte des brouillons non envoyé ({e})")
        return False


def _migrate_old_draft(user_id):
    """Ancien brouillon unique (table `brouillons`) → premier brouillon de la nouvelle liste."""
    try:
        old = db_fetchone("SELECT data FROM brouillons WHERE user_id = %s", (user_id,))
        if not old:
            return
        data = json.loads(old.get("data") or "{}")
        tpl = data.get("template") or DEFAULT_TEMPLATE_ID
        raw = json.dumps(data, ensure_ascii=False)
        db_insert_returning_id(
            "INSERT INTO rapports_brouillons (user_id, titre, template, data, taille) VALUES (%s, %s, %s, %s, %s)",
            (user_id, _draft_title(data, tpl), tpl, raw, len(raw)))
        db_execute("DELETE FROM brouillons WHERE user_id = %s", (user_id,))
    except Exception as e:
        print(f"Avertissement : migration de l'ancien brouillon ignorée ({e})")


def _draft_json_body():
    raw = request.get_data(cache=True) or b""
    if len(raw) > DRAFT_MAX_BYTES:
        return None, (jsonify({"error": "Brouillon trop volumineux."}), 413)
    body = request.get_json(force=True, silent=True)
    if not isinstance(body, dict) or not isinstance(body.get("draft"), dict):
        return None, (jsonify({"error": "Brouillon invalide."}), 400)
    return body["draft"], None


@app.get("/api/drafts")
@login_required
def list_drafts():
    _migrate_old_draft(g.user_id)
    _draft_purge(g.user_id)
    rows = db_fetchall("SELECT id, titre, template, taille, created_at, updated_at, genere_le FROM rapports_brouillons "
                       "WHERE user_id = %s ORDER BY updated_at DESC", (g.user_id,))
    items = [{"id": r["id"], "titre": r["titre"], "template": r["template"],
              "template_label": (REPORT_TEMPLATES.get(r["template"]) or {}).get("label", r["template"]),
              "taille": int(r.get("taille") or 0), "updated_at": str(r.get("updated_at") or ""),
              "genere": bool(r.get("genere_le"))} for r in rows]
    pending = sum(1 for i in items if not i["genere"])
    return jsonify({"items": items, "pending": pending, "max": DRAFT_MAX_PER_USER,
                    "alert_threshold": DRAFT_ALERT_THRESHOLD})


@app.post("/api/drafts")
@login_required
def create_draft():
    draft, err = _draft_json_body()
    if err:
        return err
    if _draft_count(g.user_id) >= DRAFT_MAX_PER_USER:
        return jsonify({"error": f"Limite de {DRAFT_MAX_PER_USER} brouillons atteinte : générez ou supprimez-en avant d'en commencer un autre."}), 409
    tpl = draft.get("template") or DEFAULT_TEMPLATE_ID
    raw = json.dumps(draft, ensure_ascii=False)
    new_id = db_insert_returning_id(
        "INSERT INTO rapports_brouillons (user_id, titre, template, data, taille) VALUES (%s, %s, %s, %s, %s)",
        (g.user_id, _draft_title(draft, tpl), tpl, raw, len(raw)))
    alert = _check_draft_alert(g.user_id)
    return jsonify({"ok": True, "id": new_id, "pending": _draft_count(g.user_id), "alert_sent": alert}), 201


@app.get("/api/drafts/<int:draft_id>")
@login_required
def get_draft_by_id(draft_id):
    row = db_fetchone("SELECT data, updated_at FROM rapports_brouillons WHERE id = %s AND user_id = %s", (draft_id, g.user_id))
    if not row:
        return jsonify({"error": "Brouillon introuvable."}), 404
    try:
        draft = json.loads(row.get("data") or "null")
    except ValueError:
        draft = None
    return jsonify({"draft": draft, "updated_at": str(row.get("updated_at") or "")})


@app.put("/api/drafts/<int:draft_id>")
@login_required
def update_draft(draft_id):
    draft, err = _draft_json_body()
    if err:
        return err
    if not db_fetchone("SELECT id FROM rapports_brouillons WHERE id = %s AND user_id = %s", (draft_id, g.user_id)):
        return jsonify({"error": "Brouillon introuvable."}), 404
    tpl = draft.get("template") or DEFAULT_TEMPLATE_ID
    raw = json.dumps(draft, ensure_ascii=False)
    db_execute("UPDATE rapports_brouillons SET titre = %s, template = %s, data = %s, taille = %s, "
               "updated_at = CURRENT_TIMESTAMP WHERE id = %s AND user_id = %s",
               (_draft_title(draft, tpl), tpl, raw, len(raw), draft_id, g.user_id))
    return jsonify({"ok": True})


@app.delete("/api/drafts/<int:draft_id>")
@login_required
def delete_draft_by_id(draft_id):
    db_execute("DELETE FROM rapports_brouillons WHERE id = %s AND user_id = %s", (draft_id, g.user_id))
    _check_draft_alert(g.user_id, send=False)      # remet l'alerte à zéro si on repasse sous le seuil
    return jsonify({"ok": True, "pending": _draft_count(g.user_id)})


@app.post("/api/drafts/<int:draft_id>/duplicate")
@login_required
def duplicate_draft(draft_id):
    row = db_fetchone("SELECT titre, template, data, taille FROM rapports_brouillons WHERE id = %s AND user_id = %s",
                      (draft_id, g.user_id))
    if not row:
        return jsonify({"error": "Brouillon introuvable."}), 404
    if _draft_count(g.user_id) >= DRAFT_MAX_PER_USER:
        return jsonify({"error": f"Limite de {DRAFT_MAX_PER_USER} brouillons atteinte."}), 409
    new_id = db_insert_returning_id(
        "INSERT INTO rapports_brouillons (user_id, titre, template, data, taille) VALUES (%s, %s, %s, %s, %s)",
        (g.user_id, (row["titre"] + " — copie")[:140], row["template"], row["data"], row["taille"]))
    alert = _check_draft_alert(g.user_id)
    return jsonify({"ok": True, "id": new_id, "alert_sent": alert}), 201


@app.post("/api/drafts/<int:draft_id>/generated")
@login_required
def mark_draft_generated(draft_id):
    """Le rapport a été généré (Word / PDF / e-mail) : le brouillon ne compte plus comme « non généré »."""
    db_execute("UPDATE rapports_brouillons SET genere_le = CURRENT_TIMESTAMP WHERE id = %s AND user_id = %s",
               (draft_id, g.user_id))
    _check_draft_alert(g.user_id, send=False)
    return jsonify({"ok": True, "pending": _draft_count(g.user_id)})


@app.post("/api/draft/photo")
@login_required
def upload_draft_photo():
    """Photo (ou logo) du brouillon : envoyée vers Blob pour survivre à la fermeture de la page."""
    file = request.files.get("fichier")
    if not file:
        return jsonify({"error": "Aucun fichier reçu."}), 400
    data = file.read()
    if not data or len(data) > DRAFT_PHOTO_MAX_BYTES:
        return jsonify({"error": "Image vide ou trop volumineuse."}), 413
    ctype = (file.mimetype or "").lower()
    if ctype not in ("image/jpeg", "image/png", "image/webp", "image/gif"):
        return jsonify({"error": "Seules les images sont acceptées dans le brouillon."}), 400
    try:
        url = blob_upload_bytes(data, file.filename or "photo.jpg", ctype)
    except Exception as e:
        print(f"Échec de l'envoi de la photo du brouillon : {e}")
        return jsonify({"error": f"Photo non enregistrée : {e}"}), 502
    return jsonify({"url": url, "taille": len(data)}), 201


@app.get("/api/search-address")
@login_required
def search_address():
    """Recherche d'adresse par texte libre (OpenStreetMap / Nominatim) → liste de propositions."""
    q = (request.args.get("q") or "").strip()
    if len(q) < 3:
        return jsonify({"error": "Saisissez au moins 3 caractères."}), 400
    try:
        resp = requests.get(
            "https://nominatim.openstreetmap.org/search",
            params={"q": q[:200], "format": "jsonv2", "addressdetails": 1, "limit": 6,
                    "accept-language": "fr", "countrycodes": "fr,be,ch,lu,mc,it,es,de"},
            headers={"User-Agent": OSM_USER_AGENT},
            timeout=8,
        )
        resp.raise_for_status()
        results = []
        for item in resp.json():
            ad = item.get("address") or {}
            rue = " ".join(x for x in (ad.get("house_number"), ad.get("road") or ad.get("pedestrian")) if x)
            ville = ad.get("city") or ad.get("town") or ad.get("village") or ad.get("municipality") or ""
            cp_ville = " ".join(x for x in (ad.get("postcode"), ville) if x)
            adresse = ", ".join(x for x in (rue, cp_ville) if x) or item.get("display_name", "")
            if adresse:
                results.append({"adresse": adresse, "detail": item.get("display_name", "")})
        return jsonify({"results": results})
    except Exception as e:
        return jsonify({"error": f"Service de recherche indisponible ({e.__class__.__name__})."}), 502


@app.get("/api/reverse-geocode")
@login_required
def reverse_geocode():
    """Convertit une position GPS (lat, lon) en adresse postale (OpenStreetMap)."""
    try:
        lat = float(request.args.get("lat", ""))
        lon = float(request.args.get("lon", ""))
    except ValueError:
        return jsonify({"error": "Coordonnées invalides."}), 400
    if not (-90 <= lat <= 90 and -180 <= lon <= 180):
        return jsonify({"error": "Coordonnées invalides."}), 400
    try:
        resp = requests.get(
            "https://nominatim.openstreetmap.org/reverse",
            params={"lat": lat, "lon": lon, "format": "jsonv2", "zoom": 18,
                    "addressdetails": 1, "accept-language": "fr"},
            headers={"User-Agent": OSM_USER_AGENT},
            timeout=8,
        )
        resp.raise_for_status()
        data = resp.json()
        ad = data.get("address") or {}
        rue = " ".join(x for x in (ad.get("house_number"), ad.get("road") or ad.get("pedestrian")) if x)
        ville = ad.get("city") or ad.get("town") or ad.get("village") or ad.get("municipality") or ""
        cp_ville = " ".join(x for x in (ad.get("postcode"), ville) if x)
        adresse = ", ".join(x for x in (rue, cp_ville) if x) or data.get("display_name", "")
        if not adresse:
            return jsonify({"error": "Aucune adresse trouvée pour cette position."}), 404
        return jsonify({"adresse": adresse})
    except Exception as e:
        return jsonify({"error": f"Service d'adresse indisponible ({e.__class__.__name__})."}), 502


@app.get("/api/rapports/stats")
@login_required
def rapports_stats():
    """Mémoire occupée par les rapports générés (partagés entre tous les comptes)."""
    row = db_fetchone("SELECT COUNT(*) AS n, COALESCE(SUM(taille_octets), 0) AS total FROM rapports") or {}
    quota_mb = os.environ.get("STORAGE_QUOTA_MB")
    try:
        quota = int(float(quota_mb) * 1024 * 1024) if quota_mb else None
    except ValueError:
        quota = None
    return jsonify({"count": int(row.get("n") or 0), "total_bytes": int(row.get("total") or 0), "quota_bytes": quota})


@app.get("/local-blob/<key>")
def local_blob(key):
    """Secours UNIQUEMENT pour le développement local sans compte Vercel
    Blob. En production, les logos sont servis directement depuis l'URL
    Vercel Blob (CDN public), cette route n'est alors jamais utilisée."""
    data = blob_read_local(key)
    if data is None:
        return jsonify({"error": "Introuvable"}), 404
    mime = "application/pdf" if key.lower().endswith(".pdf") else "application/octet-stream"
    return send_file(io.BytesIO(data), mimetype=mime)


@app.post("/api/generate")
@login_required
def generate_report():
    raw_payload = request.form.get("payload")
    if not raw_payload:
        return jsonify({"error": "payload manquant"}), 400
    try:
        payload = json.loads(raw_payload)
    except ValueError:
        return jsonify({"error": "payload JSON invalide"}), 400
    denied = _check_template_allowed(payload)
    if denied:
        return denied

    photos = []
    i = 0
    while True:
        f = request.files.get(f"photo_{i}")
        if f is None:
            break
        photos.append(f.read())
        i += 1

    logo_file = request.files.get("logo")
    logo_bytes = logo_file.read() if logo_file else None

    try:
        docx_bytes = build_report_docx(payload, photos, logo_bytes=logo_bytes)
    except Exception as e:
        return jsonify({"error": f"Échec de la génération du rapport : {e}"}), 500

    filename = (payload.get("filename") or "rapport").strip() or "rapport"
    if not filename.lower().endswith(".docx"):
        filename += ".docx"

    # Sauvegarde best-effort dans "Mes rapports" (Vercel Blob + base de
    # données) : si ça échoue pour une raison quelconque (Blob non relié,
    # etc.), on ne bloque surtout pas le téléchargement du rapport, qui est
    # la chose prioritaire pour l'utilisateur à cet instant. On remonte
    # quand même la raison exacte au frontend via un en-tête (visible dans
    # l'app), en plus des logs serveur, pour ne plus échouer en silence.
    save_warning = None
    try:
        save_generated_report(g.user_id, filename, payload, docx_bytes)
    except Exception as e:
        save_warning = str(e)
        print(f"Avertissement : sauvegarde dans « Mes rapports » ignorée ({e})")
        traceback.print_exc()

    resp = Response(
        docx_bytes,
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
    if save_warning:
        resp.headers["X-Report-Save-Warning"] = quote(save_warning[:400], safe="")
    return resp


@app.post("/api/generate-pdf")
@login_required
def generate_report_pdf():
    raw_payload = request.form.get("payload")
    if not raw_payload:
        return jsonify({"error": "payload manquant"}), 400
    try:
        payload = json.loads(raw_payload)
    except ValueError:
        return jsonify({"error": "payload JSON invalide"}), 400
    denied = _check_template_allowed(payload)
    if denied:
        return denied

    photos = []
    i = 0
    while True:
        f = request.files.get(f"photo_{i}")
        if f is None:
            break
        photos.append(f.read())
        i += 1

    logo_file = request.files.get("logo")
    logo_bytes = logo_file.read() if logo_file else None

    try:
        pdf_bytes = build_report_pdf(payload, photos, logo_bytes=logo_bytes)
    except Exception as e:
        return jsonify({"error": f"Échec de la génération du PDF : {e}"}), 500

    filename = (payload.get("filename") or "rapport").strip() or "rapport"
    if not filename.lower().endswith(".pdf"):
        filename += ".pdf"

    # Sauvegarde best-effort dans « Tous les rapports », comme pour le
    # .docx (voir /api/generate) : si ça échoue, on ne bloque surtout pas
    # le téléchargement, mais on remonte la raison exacte au frontend.
    save_warning = None
    try:
        save_generated_report(g.user_id, filename, payload, pdf_bytes, content_type="application/pdf")
    except Exception as e:
        save_warning = str(e)
        print(f"Avertissement : sauvegarde dans « Tous les rapports » ignorée ({e})")
        traceback.print_exc()

    resp = Response(
        pdf_bytes,
        mimetype="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )
    if save_warning:
        resp.headers["X-Report-Save-Warning"] = quote(save_warning[:400], safe="")
    return resp


@app.post("/api/send-report-email")
@login_required
def send_report_email():
    raw_payload = request.form.get("payload")
    if not raw_payload:
        return jsonify({"error": "payload manquant"}), 400
    try:
        payload = json.loads(raw_payload)
    except ValueError:
        return jsonify({"error": "payload JSON invalide"}), 400
    denied = _check_template_allowed(payload)
    if denied:
        return denied

    # Plusieurs destinataires possibles (champs « destinataire » et « autres
    # destinataires »), séparés par une virgule, un point-virgule, un espace
    # ou un retour à la ligne.
    raw_to = (request.form.get("email_to") or "") + ";" + (request.form.get("email_to_more") or "")
    recipients, seen = [], set()
    for part in re.split(r"[,;\s]+", raw_to):
        part = part.strip().strip("<>")
        if not part:
            continue
        if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", part):
            return jsonify({"error": f"Adresse email invalide : {part}"}), 400
        if part.lower() not in seen:
            seen.add(part.lower())
            recipients.append(part)
    if not recipients:
        return jsonify({"error": "Adresse email du destinataire manquante ou invalide."}), 400
    if len(recipients) > 20:
        return jsonify({"error": "20 destinataires maximum."}), 400
    email_to = ", ".join(recipients)

    email_format = (request.form.get("email_format") or "docx").strip().lower()
    if email_format not in ("docx", "pdf"):
        email_format = "docx"      # Word par défaut, identique à « Générer le rapport »

    photos = []
    i = 0
    while True:
        f = request.files.get(f"photo_{i}")
        if f is None:
            break
        photos.append(f.read())
        i += 1

    logo_file = request.files.get("logo")
    logo_bytes = logo_file.read() if logo_file else None

    filename = (payload.get("filename") or "rapport").strip() or "rapport"
    try:
        if email_format == "pdf":
            file_bytes = build_report_pdf(payload, photos, logo_bytes=logo_bytes)
            mimetype = "application/pdf"
            if not filename.lower().endswith(".pdf"):
                filename += ".pdf"
        else:
            file_bytes = build_report_docx(payload, photos, logo_bytes=logo_bytes)
            mimetype = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
            if not filename.lower().endswith(".docx"):
                filename += ".docx"
    except Exception as e:
        return jsonify({"error": f"Échec de la génération du rapport : {e}"}), 500

    client = (payload.get("client") or "").strip()
    tpl_id = payload.get("template")
    company = "SMATI" if tpl_id in ("verif_armoire_crealis", "demande_materiel_smati", "planning_smati") else \
        "Climalife" if tpl_id == "crealis" else "Mounier SAS"
    doc_label = (REPORT_TEMPLATES.get(tpl_id) or REPORT_TEMPLATES[DEFAULT_TEMPLATE_ID])["label"]
    author = db_fetchone("SELECT email FROM users WHERE id = %s", (g.user_id,)) or {}
    subject, body_text = render_email_model(tpl_id, {
        "document": doc_label, "societe": company, "client": client,
        "site": (payload.get("site") or "").strip(), "date": (payload.get("date") or "").strip(),
        "technicien": (payload.get("technicien") or "").strip(),
        "auteur": (author.get("email") or "").strip(),
    })

    try:
        # L'auteur (identifiant = son adresse email) est mis en copie.
        author_email = (author.get("email") or "").strip()
        cc = [author_email] if "@" in author_email and author_email.lower() not in seen else None
        send_email_with_attachment(recipients, subject, body_text, file_bytes, filename, mimetype, cc=cc)
    except Exception as e:
        return jsonify({"error": str(e)}), 502

    # Sauvegarde best-effort dans « Tous les rapports » (Word ou PDF selon
    # le format choisi pour l'envoi), sans bloquer la confirmation d'envoi
    # si ça échoue.
    save_warning = None
    try:
        save_generated_report(g.user_id, filename, payload, file_bytes, content_type=mimetype)
    except Exception as e:
        save_warning = str(e)
        print(f"Avertissement : sauvegarde dans « Tous les rapports » ignorée ({e})")
        traceback.print_exc()

    return jsonify({"ok": True, "sent_to": email_to, "cc": cc, "save_warning": save_warning})


@app.post("/api/admin/login")
def admin_login():
    data = request.get_json(force=True, silent=True) or {}
    username = (data.get("username") or "").strip()
    password = data.get("password") or ""

    if username != ADMIN_USERNAME or password != ADMIN_PASSWORD:
        return jsonify({"error": "Identifiants incorrects."}), 401

    token = auth_create_admin_token()
    resp = jsonify({"ok": True})
    _set_admin_auth_cookie(resp, token)
    return resp


@app.post("/api/admin/logout")
def admin_logout():
    resp = jsonify({"ok": True})
    resp.set_cookie("admin_token", "", expires=0, path="/")
    return resp


@app.get("/api/admin/me")
def admin_me():
    return jsonify({"authenticated": _current_admin_authenticated()})


@app.get("/api/admin/stats")
@admin_required
def admin_stats():
    _ensure_postgres_rapports_table()

    def _count(table):
        row = db_fetchone(f"SELECT COUNT(*) AS n FROM {table}")
        return int(row["n"]) if row else 0

    storage_row = db_fetchone("SELECT COALESCE(SUM(taille_octets), 0) AS total FROM rapports")
    storage_bytes = int(storage_row["total"]) if storage_row else 0

    return jsonify({
        "users": _count("users"),
        "clients": _count("clients"),
        "sites": _count("sites"),
        "techniciens": _count("techniciens"),
        "logos": _count("logos"),
        "rapports": _count("rapports"),
        "storage_bytes": storage_bytes,
    })


_blob_usage_cache = {"t": 0.0, "bytes": None, "count": None}


def _blob_usage():
    """Taille totale réelle des fichiers dans Vercel Blob (liste paginée, mise en cache 5 min)."""
    import time
    if not BLOB_TOKEN:
        return None, None
    if _blob_usage_cache["bytes"] is not None and time.time() - _blob_usage_cache["t"] < 300:
        return _blob_usage_cache["bytes"], _blob_usage_cache["count"]
    total, count, cursor = 0, 0, None
    try:
        for _ in range(50):                      # 50 000 fichiers maximum
            params = {"limit": 1000}
            if cursor:
                params["cursor"] = cursor
            r = requests.get("https://blob.vercel-storage.com", params=params,
                             headers={"authorization": f"Bearer {BLOB_TOKEN}"}, timeout=15)
            r.raise_for_status()
            data = r.json()
            for b in data.get("blobs", []):
                total += int(b.get("size") or 0)
                count += 1
            if not data.get("hasMore"):
                break
            cursor = data.get("cursor")
    except Exception as e:
        print(f"Avertissement : lecture de l'usage Blob impossible ({e})")
        return None, None
    _blob_usage_cache.update(t=time.time(), bytes=total, count=count)
    return total, count


def _db_size_bytes():
    try:
        if IS_POSTGRES:
            row = db_fetchone("SELECT pg_database_size(current_database()) AS n")
            return int(row["n"]) if row else None
        return os.path.getsize(SQLITE_PATH)
    except Exception as e:
        print(f"Avertissement : taille de la base inconnue ({e})")
        return None


def _quota_bytes(*names, default_mb=None):
    for n in names:
        v = os.environ.get(n)
        if v:
            try:
                return int(float(v) * 1024 * 1024), "env"
            except ValueError:
                pass
    return (int(default_mb * 1024 * 1024), "defaut") if default_mb else (None, None)


@app.get("/api/admin/storage")
@admin_required
def admin_storage():
    """Occupation du stockage : fichiers (Vercel Blob) et base de données, avec % du quota."""
    rap = db_fetchone("SELECT COUNT(*) AS n, COALESCE(SUM(taille_octets), 0) AS t FROM rapports") or {}
    brou = db_fetchone("SELECT COUNT(*) AS n, COALESCE(SUM(taille), 0) AS t FROM rapports_brouillons") or {}
    blob_bytes, blob_count = _blob_usage()
    db_bytes = _db_size_bytes()
    blob_quota, blob_src = _quota_bytes("BLOB_QUOTA_MB", "STORAGE_QUOTA_MB", default_mb=1024)
    db_quota, db_src = _quota_bytes("DB_QUOTA_MB", default_mb=512)
    return jsonify({
        "blob": {"bytes": blob_bytes, "files": blob_count, "quota": blob_quota, "quota_source": blob_src,
                 "measured": blob_bytes is not None},
        "db": {"bytes": db_bytes, "quota": db_quota, "quota_source": db_src},
        "details": {"rapports": {"count": int(rap.get("n") or 0), "bytes": int(rap.get("t") or 0)},
                    "brouillons": {"count": int(brou.get("n") or 0), "bytes": int(brou.get("t") or 0)}},
    })


@app.get("/api/admin/users")
@admin_required
def admin_list_users():
    users = db_fetchall("SELECT id, email, role, created_at FROM users ORDER BY created_at DESC, id DESC")
    for u in users:
        counts = db_fetchone(
            "SELECT "
            "(SELECT COUNT(*) FROM clients WHERE user_id = %s) AS clients, "
            "(SELECT COUNT(*) FROM techniciens WHERE user_id = %s) AS techniciens, "
            "(SELECT COUNT(*) FROM logos WHERE user_id = %s) AS logos, "
            "(SELECT COUNT(*) FROM rapports WHERE user_id = %s) AS rapports",
            (u["id"], u["id"], u["id"], u["id"]),
        )
        u["clients"] = int(counts["clients"]) if counts else 0
        u["techniciens"] = int(counts["techniciens"]) if counts else 0
        u["logos"] = int(counts["logos"]) if counts else 0
        u["rapports"] = int(counts["rapports"]) if counts else 0
    return jsonify(users)


def _clean_email_password(data, need_password):
    email = (data.get("email") or "").strip().lower()
    password = data.get("password") or ""
    if email and ("@" not in email or " " in email):
        return None, None, "Adresse email invalide."
    if (need_password or password) and len(password) < 6:
        return None, None, "Mot de passe trop court (6 caractères minimum)."
    return email, password, None


@app.post("/api/admin/users")
@admin_required
def admin_create_user():
    data = request.get_json(force=True, silent=True) or {}
    email, password, err = _clean_email_password(data, need_password=True)
    if err or not email:
        return jsonify({"error": err or "Adresse email requise."}), 400
    role = (data.get("role") or DEFAULT_ROLE).strip().lower()
    if role not in ROLE_TEMPLATES:
        return jsonify({"error": "Rôle invalide."}), 400
    if db_fetchone("SELECT id FROM users WHERE email = %s", (email,)):
        return jsonify({"error": "Un compte existe déjà avec cet email."}), 409
    user_id = db_insert_returning_id(
        "INSERT INTO users (email, password_hash, role) VALUES (%s, %s, %s)",
        (email, auth_hash_password(password), role),
    )
    return jsonify({"ok": True, "id": user_id}), 201


@app.patch("/api/admin/users/<int:user_id>")
@admin_required
def admin_update_user(user_id):
    """Change l'adresse email (= identifiant) et/ou le mot de passe d'un utilisateur."""
    data = request.get_json(force=True, silent=True) or {}
    if not db_fetchone("SELECT id FROM users WHERE id = %s", (user_id,)):
        return jsonify({"error": "Utilisateur introuvable."}), 404
    email, password, err = _clean_email_password(data, need_password=False)
    if err:
        return jsonify({"error": err}), 400
    if not email and not password:
        return jsonify({"error": "Rien à modifier."}), 400
    if email:
        other = db_fetchone("SELECT id FROM users WHERE email = %s AND id <> %s", (email, user_id))
        if other:
            return jsonify({"error": "Cette adresse est déjà utilisée par un autre compte."}), 409
        db_execute("UPDATE users SET email = %s WHERE id = %s", (email, user_id))
    if password:
        db_execute("UPDATE users SET password_hash = %s WHERE id = %s", (auth_hash_password(password), user_id))
    return jsonify({"ok": True})


@app.patch("/api/admin/users/<int:user_id>/role")
@admin_required
def admin_set_user_role(user_id):
    data = request.get_json(force=True, silent=True) or {}
    role = (data.get("role") or "").strip().lower()
    if role not in ROLE_TEMPLATES:
        return jsonify({"error": "Rôle invalide."}), 400
    if not db_fetchone("SELECT id FROM users WHERE id = %s", (user_id,)):
        return jsonify({"error": "Utilisateur introuvable."}), 404
    db_execute("UPDATE users SET role = %s WHERE id = %s", (role, user_id))
    return jsonify({"ok": True, "role": role})


@app.delete("/api/admin/users/<int:user_id>")
@admin_required
def admin_delete_user(user_id):
    owner = db_fetchone("SELECT id FROM users WHERE id = %s", (user_id,))
    if not owner:
        return jsonify({"error": "Utilisateur introuvable."}), 404
    db_execute("DELETE FROM users WHERE id = %s", (user_id,))
    return jsonify({"ok": True})


@app.get("/api/admin/email-modeles")
@admin_required
def admin_list_email_models():
    rows = {r["template_id"]: r for r in db_fetchall("SELECT template_id, subject, body FROM email_modeles")}
    items = [{"template_id": "*", "label": "Tous les types (modèle par défaut)"}] + [
        {"template_id": tid, "label": t["label"]} for tid, t in REPORT_TEMPLATES.items()]
    for it in items:
        r = rows.get(it["template_id"])
        it["custom"] = bool(r and (r.get("subject") or r.get("body")))
        it["subject"] = (r or {}).get("subject") or ""
        it["body"] = (r or {}).get("body") or ""
    return jsonify({"items": items, "default_subject": DEFAULT_EMAIL_SUBJECT,
                    "default_body": DEFAULT_EMAIL_BODY, "variables": list(EMAIL_VARIABLES)})


@app.put("/api/admin/email-modeles/<template_id>")
@admin_required
def admin_set_email_model(template_id):
    if template_id != "*" and template_id not in REPORT_TEMPLATES:
        return jsonify({"error": "Type de rapport inconnu."}), 404
    data = request.get_json(force=True, silent=True) or {}
    subject = (data.get("subject") or "").strip()[:300]
    body = (data.get("body") or "").replace("\r\n", "\n").strip()[:5000]
    if not subject and not body:
        return jsonify({"error": "Sujet et message vides."}), 400
    if db_fetchone("SELECT template_id FROM email_modeles WHERE template_id = %s", (template_id,)):
        db_execute("UPDATE email_modeles SET subject = %s, body = %s, updated_at = CURRENT_TIMESTAMP WHERE template_id = %s",
                   (subject, body, template_id))
    else:
        db_execute("INSERT INTO email_modeles (template_id, subject, body) VALUES (%s, %s, %s)", (template_id, subject, body))
    return jsonify({"ok": True})


@app.delete("/api/admin/email-modeles/<template_id>")
@admin_required
def admin_reset_email_model(template_id):
    db_execute("DELETE FROM email_modeles WHERE template_id = %s", (template_id,))
    return jsonify({"ok": True})


# ----------------------------------------------------------------------
#  Admin : fonds de page (en-tête / pied de page) par type de rapport
# ----------------------------------------------------------------------
@app.get("/api/admin/fonds")
@admin_required
def admin_list_fonds():
    rows = {r["template_id"]: r for r in db_fetchall(
        "SELECT template_id, header_b64, footer_b64, updated_at FROM fonds_page")}
    out = []
    for tid, tpl in REPORT_TEMPLATES.items():
        r = rows.get(tid) or {}
        out.append({"template_id": tid, "label": tpl["label"],
                    "header": bool(r.get("header_b64")), "footer": bool(r.get("footer_b64")),
                    "updated_at": str(r.get("updated_at") or "")})
    return jsonify(out)


@app.get("/api/admin/fonds/<template_id>/<part>")
@admin_required
def admin_get_fond_image(template_id, part):
    """Image du fond (personnalisé s'il existe, sinon le fond Mounier par défaut), pour l'aperçu."""
    if template_id not in REPORT_TEMPLATES or part not in ("header", "footer"):
        return jsonify({"error": "Introuvable."}), 404
    custom = get_custom_fond(template_id)[part]
    if custom:
        return Response(custom, mimetype="image/jpeg", headers={"Cache-Control": "no-store"})
    header, footer = _pdf_letterhead_images()
    if part == "header":
        return Response(header or b"", mimetype="image/jpeg", headers={"Cache-Control": "no-store"})
    return Response(footer, mimetype="image/png", headers={"Cache-Control": "no-store"})


@app.put("/api/admin/fonds/<template_id>")
@admin_required
def admin_set_fond(template_id):
    if template_id not in REPORT_TEMPLATES:
        return jsonify({"error": "Type de rapport inconnu."}), 404
    new = {}
    for part in ("header", "footer"):
        f = request.files.get(part)
        if not f:
            continue
        raw = f.read()
        if not raw:
            continue
        if len(raw) > FOND_MAX_BYTES:
            return jsonify({"error": "Image trop volumineuse (6 Mo maximum)."}), 413
        try:
            jpeg, _ = _normalize_fond_image(raw)
        except Exception:
            return jsonify({"error": "Fichier image illisible (PNG, JPEG ou WebP attendu)."}), 400
        new[part] = base64.b64encode(jpeg).decode("ascii")
    if not new:
        return jsonify({"error": "Aucune image reçue."}), 400
    if db_fetchone("SELECT template_id FROM fonds_page WHERE template_id = %s", (template_id,)):
        for part, b64 in new.items():
            db_execute(f"UPDATE fonds_page SET {part}_b64 = %s, updated_at = CURRENT_TIMESTAMP WHERE template_id = %s",
                       (b64, template_id))
    else:
        db_execute("INSERT INTO fonds_page (template_id, header_b64, footer_b64) VALUES (%s, %s, %s)",
                   (template_id, new.get("header"), new.get("footer")))
    return jsonify({"ok": True})


@app.delete("/api/admin/fonds/<template_id>")
@admin_required
def admin_reset_fond(template_id):
    """Rétablit le fond par défaut (Mounier) : ?part=header|footer, sinon les deux."""
    part = request.args.get("part")
    if part in ("header", "footer"):
        db_execute(f"UPDATE fonds_page SET {part}_b64 = NULL WHERE template_id = %s", (template_id,))
    else:
        db_execute("DELETE FROM fonds_page WHERE template_id = %s", (template_id,))
    return jsonify({"ok": True})


# ======================================================================
#  SMATI : demandes de matériel (stockage partagé + suivi) et export Excel
# ======================================================================
DEMANDE_TEMPLATE_ID = "demande_materiel_smati"
DEMANDE_STATUTS = ["Brouillon", "À commander", "Commandée", "Expédiée", "Livrée partiellement", "Livrée", "Annulée"]


def demande_access_required(f):
    """login_required + le rôle de l'utilisateur doit donner accès à l'onglet « Demande de matériel »."""
    @wraps(f)
    @login_required
    def wrapper(*args, **kwargs):
        if DEMANDE_TEMPLATE_ID not in _role_templates(_user_role(g.user_id)):
            return jsonify({"error": "Votre rôle n'autorise pas l'accès aux demandes de matériel."}), 403
        return f(*args, **kwargs)
    return wrapper


def _num(v):
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return 0.0


def _clean_demande(d):
    """Normalise le contenu envoyé par le front avant stockage."""
    d = d or {}
    txt = lambda k, n=300: str(d.get(k) or "").strip()[:n]
    statut = d.get("statut") if d.get("statut") in DEMANDE_STATUTS else "Brouillon"
    suivi = d.get("suivi") or {}
    lignes = []
    for l in (d.get("lignes") or [])[:500]:
        ligne = {k: str(l.get(k) or "").strip()[:300] for k in ("ref", "designation", "qte", "unite", "observations", "recue")}
        if ligne["ref"] or ligne["designation"]:
            lignes.append(ligne)
    return {
        "affaire": txt("affaire"), "date": txt("date", 10), "demandeur": txt("demandeur"), "client": txt("client"),
        "site": txt("site"), "fournisseur": txt("fournisseur"), "livraison": txt("livraison", 10), "lieu": txt("lieu"),
        "urgence": d.get("urgence") if d.get("urgence") in ("Normale", "Urgente", "Très urgente") else "Normale",
        "observations": txt("observations", 5000), "statut": statut,
        "suivi": {
            "commande_num": str(suivi.get("commande_num") or "").strip()[:100],
            "commande_date": str(suivi.get("commande_date") or "").strip()[:10],
            "livraison_reelle": str(suivi.get("livraison_reelle") or "").strip()[:10],
            "commentaire": str(suivi.get("commentaire") or "").strip()[:2000],
        },
        "lignes": lignes,
    }


def _reception_pct(lignes):
    total = sum(_num(l.get("qte")) for l in lignes)
    recu = sum(min(_num(l.get("recue")), _num(l.get("qte"))) for l in lignes)
    return round(100 * recu / total) if total > 0 else 0


def _demande_row_to_dict(row, full=True):
    data = json.loads(row.get("data") or "{}")
    out = {
        "id": row["id"], "affaire": row.get("affaire"), "demandeur": row.get("demandeur"), "client": row.get("client"),
        "statut": row.get("statut"), "urgence": row.get("urgence"), "livraison": row.get("livraison"),
        "nb_lignes": row.get("nb_lignes") or 0, "created_by_email": row.get("created_by_email"),
        "created_at": str(row.get("created_at") or ""), "updated_at": str(row.get("updated_at") or ""),
        "reception_pct": _reception_pct(data.get("lignes") or []),
    }
    if full:
        out["demande"] = data
    return out


@app.get("/api/demandes-materiel")
@demande_access_required
def list_demandes():
    q = (request.args.get("q") or "").strip().lower()
    statut = (request.args.get("statut") or "").strip()
    rows = db_fetchall("SELECT * FROM demandes_materiel ORDER BY updated_at DESC, id DESC")
    out = []
    for r in rows:
        if statut and r.get("statut") != statut:
            continue
        if q and q not in " ".join(str(r.get(k) or "") for k in ("affaire", "demandeur", "client")).lower():
            continue
        out.append(_demande_row_to_dict(r, full=False))
    return jsonify(out)


@app.get("/api/demandes-materiel/<int:demande_id>")
@demande_access_required
def get_demande(demande_id):
    row = db_fetchone("SELECT * FROM demandes_materiel WHERE id = %s", (demande_id,))
    if not row:
        return jsonify({"error": "Demande introuvable."}), 404
    return jsonify(_demande_row_to_dict(row))


def _save_demande(demande_id=None):
    body = request.get_json(force=True, silent=True) or {}
    d = _clean_demande(body.get("demande"))
    if not (d["affaire"] or d["client"] or d["lignes"]):
        return None, (jsonify({"error": "Renseignez au moins le n° d'affaire, le client ou une ligne de matériel."}), 400)
    user = db_fetchone("SELECT email FROM users WHERE id = %s", (g.user_id,)) or {}
    now_iso = time.strftime("%Y-%m-%d %H:%M", time.gmtime())
    historique = []
    old_statut = None
    if demande_id:
        old = db_fetchone("SELECT * FROM demandes_materiel WHERE id = %s", (demande_id,))
        if not old:
            return None, (jsonify({"error": "Demande introuvable."}), 404)
        old_data = json.loads(old.get("data") or "{}")
        historique = old_data.get("historique") or []
        old_statut = old.get("statut")
    if old_statut != d["statut"]:
        historique.append({"date": now_iso, "statut": d["statut"], "par": user.get("email", "")})
    d["historique"] = historique[-200:]
    cols = (d["affaire"], d["demandeur"], d["client"], d["statut"], d["urgence"], d["livraison"], len(d["lignes"]), json.dumps(d, ensure_ascii=False))
    if demande_id:
        db_execute(
            "UPDATE demandes_materiel SET affaire=%s, demandeur=%s, client=%s, statut=%s, urgence=%s, livraison=%s, "
            "nb_lignes=%s, data=%s, updated_at=CURRENT_TIMESTAMP WHERE id=%s", cols + (demande_id,))
        new_id = demande_id
    else:
        new_id = db_insert_returning_id(
            "INSERT INTO demandes_materiel (affaire, demandeur, client, statut, urgence, livraison, nb_lignes, data, created_by, created_by_email) "
            "VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)", cols + (g.user_id, user.get("email", "")))
    row = db_fetchone("SELECT * FROM demandes_materiel WHERE id = %s", (new_id,))
    return _demande_row_to_dict(row), None


@app.post("/api/demandes-materiel")
@demande_access_required
def create_demande():
    result, err = _save_demande()
    return err if err else (jsonify(result), 201)


@app.put("/api/demandes-materiel/<int:demande_id>")
@demande_access_required
def update_demande(demande_id):
    result, err = _save_demande(demande_id)
    return err if err else jsonify(result)


@app.delete("/api/demandes-materiel/<int:demande_id>")
@demande_access_required
def delete_demande(demande_id):
    if not db_fetchone("SELECT id FROM demandes_materiel WHERE id = %s", (demande_id,)):
        return jsonify({"error": "Demande introuvable."}), 404
    db_execute("DELETE FROM demandes_materiel WHERE id = %s", (demande_id,))
    return jsonify({"ok": True})


@app.post("/api/export-materiel-xlsx")
@demande_access_required
def export_materiel_xlsx():
    """Excel contenant UNIQUEMENT la liste du matériel (pas l'en-tête de la demande)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    body = request.get_json(force=True, silent=True) or {}
    d = _clean_demande(body.get("demande"))
    wb = Workbook()
    ws = wb.active
    ws.title = "Liste matériel"
    heads = ["Référence", "Désignation", "Qté", "Unité", "Observations"]
    ws.append(heads)
    for l in d["lignes"]:
        q = _num(l["qte"])
        ws.append([l["ref"], l["designation"], (int(q) if q == int(q) else q) if l["qte"] != "" else None, l["unite"], l["observations"]])
    thin = Side(style="thin", color="E6C3B9")
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=_SMATI_RED)
        c.alignment = Alignment(vertical="center")
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=5):
        for c in row:
            c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
    for col, w in zip("ABCDE", (18, 50, 8, 10, 40)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:E%d" % max(ws.max_row, 1)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True, download_name="liste_materiel.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


# ======================================================================
#  SMATI : plannings de réalisation (stockage partagé)
# ======================================================================
PLANNING_TEMPLATE_ID = "planning_smati"
# Jalons à cocher de chaque tâche (clé, libellé complet, libellé court pour les documents)
PLANNING_CHECKS = [("schema", "Schéma"), ("materiel", "Matériel"), ("realisation", "Réalisation"),
                   ("controle", "Contrôle Qualité"), ("livraison", "Livraison")]
_PLANNING_CHECK_SHORT = {"schema": "Schéma", "materiel": "Matér.", "realisation": "Réalis.", "controle": "C. Qual.", "livraison": "Livr."}
_CHECK_GREEN = "3FB65F"


def planning_access_required(f):
    @wraps(f)
    @login_required
    def wrapper(*args, **kwargs):
        if PLANNING_TEMPLATE_ID not in _role_templates(_user_role(g.user_id)):
            return jsonify({"error": "Votre rôle n'autorise pas l'accès aux plannings."}), 403
        return f(*args, **kwargs)
    return wrapper


def _clean_planning(p):
    p = p or {}
    txt = lambda k, n=300: str(p.get(k) or "").strip()[:n]
    taches = []
    for t in (p.get("taches") or [])[:300]:
        tache = {k: str(t.get(k) or "").strip()[:300] for k in ("nom", "responsable", "debut", "fin", "avancement")}
        tache["debut"], tache["fin"] = tache["debut"][:10], tache["fin"][:10]
        for k, _label in PLANNING_CHECKS:
            tache[k] = bool(t.get(k))
        tache["notes"] = str(t.get("notes") or "").strip()[:3000]
        docs = []
        for d in (t.get("docs") or [])[:20]:
            url = str((d or {}).get("url") or "").strip()
            if url.startswith(("https://", "http://", "/local-blob/")):
                docs.append({"nom": str((d or {}).get("nom") or url).strip()[:200], "url": url[:1000]})
        tache["docs"] = docs
        if tache["nom"] or tache["debut"] or tache["fin"]:
            taches.append(tache)
    return {"projet": txt("projet"), "affaire": txt("affaire"), "client": txt("client"), "responsable": txt("responsable"), "taches": taches}


def _planning_avancement(taches):
    vals = [max(0.0, min(100.0, _num(t.get("avancement")))) for t in taches]
    return round(sum(vals) / len(vals)) if vals else 0


def _planning_row_to_dict(row, full=True):
    data = json.loads(row.get("data") or "{}")
    out = {
        "id": row["id"], "projet": row.get("projet"), "affaire": row.get("affaire"), "client": row.get("client"),
        "responsable": row.get("responsable"), "nb_taches": row.get("nb_taches") or 0, "avancement": row.get("avancement") or 0,
        "created_by_email": row.get("created_by_email"),
        "created_at": str(row.get("created_at") or ""), "updated_at": str(row.get("updated_at") or ""),
    }
    if full:
        out["planning"] = data
    return out


PDF_MAX_BYTES = int(4.3 * 1024 * 1024)   # marge sous la limite de 4,5 Mo des fonctions Vercel


@app.post("/api/plannings/upload-pdf")
@planning_access_required
def upload_planning_pdf():
    """Envoie un PDF (document d'une affaire) vers le stockage Blob et renvoie son lien."""
    file = request.files.get("fichier")
    if not file:
        return jsonify({"error": "Aucun fichier reçu."}), 400
    data = file.read()
    if not data.startswith(b"%PDF"):
        return jsonify({"error": "Le fichier n'est pas un PDF valide."}), 400
    if len(data) > PDF_MAX_BYTES:
        return jsonify({"error": "PDF trop volumineux (4,3 Mo maximum)."}), 413
    nom = re.sub(r"[\r\n]", " ", (file.filename or "document.pdf")).strip()[:200]
    try:
        url = blob_upload_bytes(data, nom if nom.lower().endswith(".pdf") else nom + ".pdf", "application/pdf")
    except Exception as e:
        print(f"Échec de l'envoi du PDF : {e}")
        traceback.print_exc()
        return jsonify({"error": f"PDF non enregistré : {e}"}), 502
    return jsonify({"nom": nom, "url": url}), 201


@app.get("/api/plannings")
@planning_access_required
def list_plannings():
    q = (request.args.get("q") or "").strip().lower()
    rows = db_fetchall("SELECT * FROM plannings ORDER BY updated_at DESC, id DESC")
    out = []
    for r in rows:
        if q and q not in " ".join(str(r.get(k) or "") for k in ("projet", "affaire", "client", "responsable")).lower():
            continue
        out.append(_planning_row_to_dict(r, full=False))
    return jsonify(out)


@app.get("/api/plannings/<int:planning_id>")
@planning_access_required
def get_planning(planning_id):
    row = db_fetchone("SELECT * FROM plannings WHERE id = %s", (planning_id,))
    if not row:
        return jsonify({"error": "Planning introuvable."}), 404
    return jsonify(_planning_row_to_dict(row))


def _save_planning(planning_id=None):
    body = request.get_json(force=True, silent=True) or {}
    p = _clean_planning(body.get("planning"))
    if not (p["projet"] or p["affaire"] or p["client"] or p["taches"]):
        return None, (jsonify({"error": "Renseignez au moins le projet, le n° d'affaire, le client ou une tâche."}), 400)
    cols = (p["projet"], p["affaire"], p["client"], p["responsable"], len(p["taches"]), _planning_avancement(p["taches"]), json.dumps(p, ensure_ascii=False))
    if planning_id:
        if not db_fetchone("SELECT id FROM plannings WHERE id = %s", (planning_id,)):
            return None, (jsonify({"error": "Planning introuvable."}), 404)
        db_execute(
            "UPDATE plannings SET projet=%s, affaire=%s, client=%s, responsable=%s, nb_taches=%s, avancement=%s, data=%s, "
            "updated_at=CURRENT_TIMESTAMP WHERE id=%s", cols + (planning_id,))
        new_id = planning_id
    else:
        user = db_fetchone("SELECT email FROM users WHERE id = %s", (g.user_id,)) or {}
        new_id = db_insert_returning_id(
            "INSERT INTO plannings (projet, affaire, client, responsable, nb_taches, avancement, data, created_by, created_by_email) "
            "VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)", cols + (g.user_id, user.get("email", "")))
    return _planning_row_to_dict(db_fetchone("SELECT * FROM plannings WHERE id = %s", (new_id,))), None


@app.post("/api/plannings")
@planning_access_required
def create_planning():
    result, err = _save_planning()
    return err if err else (jsonify(result), 201)


@app.put("/api/plannings/<int:planning_id>")
@planning_access_required
def update_planning(planning_id):
    result, err = _save_planning(planning_id)
    return err if err else jsonify(result)


@app.delete("/api/plannings/<int:planning_id>")
@planning_access_required
def delete_planning(planning_id):
    if not db_fetchone("SELECT id FROM plannings WHERE id = %s", (planning_id,)):
        return jsonify({"error": "Planning introuvable."}), 404
    db_execute("DELETE FROM plannings WHERE id = %s", (planning_id,))
    return jsonify({"ok": True})


@app.get("/api/health")
def health():
    return jsonify({
        "ok": True,
        "db": "postgres" if IS_POSTGRES else "sqlite (dev)",
        "blob": "vercel-blob" if BLOB_TOKEN else "local-tmp (non persistant)",
    })


# Point d'entrée WSGI utilisé par Vercel (runtime Python) et par un
# serveur de développement local (voir README_DEPLOIEMENT.md).
if __name__ == "__main__":
    app.run(debug=True, port=5000)
