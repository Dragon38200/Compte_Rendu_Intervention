-- Schéma PostgreSQL pour Rapport Pro Web.
-- À exécuter UNE SEULE FOIS sur votre base Vercel Postgres après l'avoir
-- créée et reliée au projet (onglet "Storage" -> votre base -> "Query",
-- ou via `psql` avec la chaîne de connexion fournie par Vercel).

CREATE TABLE IF NOT EXISTS users (
    id SERIAL PRIMARY KEY,
    email TEXT UNIQUE NOT NULL,
    password_hash TEXT NOT NULL,
    role TEXT NOT NULL DEFAULT 'mounier',
    created_at TIMESTAMPTZ DEFAULT now()
);
-- Bases existantes : ALTER TABLE users ADD COLUMN IF NOT EXISTS role TEXT NOT NULL DEFAULT 'mounier';

CREATE TABLE IF NOT EXISTS clients (
    id SERIAL PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    nom TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS sites (
    id SERIAL PRIMARY KEY,
    client_id INTEGER NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
    site TEXT,
    adresse TEXT,
    contact TEXT
);

CREATE TABLE IF NOT EXISTS techniciens (
    id SERIAL PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    nom TEXT NOT NULL
);

CREATE TABLE IF NOT EXISTS charges_affaire (
    id SERIAL PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    nom TEXT NOT NULL,
    email TEXT
);

CREATE TABLE IF NOT EXISTS logos (
    id SERIAL PRIMARY KEY,
    user_id INTEGER NOT NULL REFERENCES users(id) ON DELETE CASCADE,
    nom TEXT NOT NULL,
    url TEXT NOT NULL
);

-- Historique des rapports Word générés (un enregistrement par rapport
-- téléchargé), pour pouvoir les retrouver plus tard depuis "Mes rapports".
-- Note : cette table est aussi créée automatiquement au démarrage de
-- l'application si elle n'existe pas encore (CREATE TABLE IF NOT EXISTS
-- exécuté par index.py) — l'exécuter ici manuellement n'est donc pas
-- obligatoire, mais ne fait pas de mal si vous régénérez le schéma.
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

CREATE INDEX IF NOT EXISTS idx_clients_user ON clients(user_id);
CREATE INDEX IF NOT EXISTS idx_sites_client ON sites(client_id);
CREATE INDEX IF NOT EXISTS idx_techniciens_user ON techniciens(user_id);
CREATE INDEX IF NOT EXISTS idx_logos_user ON logos(user_id);
CREATE INDEX IF NOT EXISTS idx_rapports_user ON rapports(user_id);

-- Demandes de matériel SMATI (stockage partagé + suivi)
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

-- Plannings de réalisation SMATI (stockage partagé)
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

-- Brouillon du rapport en cours (un par utilisateur)
CREATE TABLE IF NOT EXISTS brouillons (
    user_id INTEGER PRIMARY KEY,
    data TEXT NOT NULL DEFAULT '{}',
    updated_at TIMESTAMPTZ DEFAULT now()
);

-- Fonds de page personnalisés (en-tête / pied de page, JPEG en base64) par type de rapport
CREATE TABLE IF NOT EXISTS fonds_page (
    template_id TEXT PRIMARY KEY,
    header_b64 TEXT,
    footer_b64 TEXT,
    updated_at TIMESTAMPTZ DEFAULT now()
);

-- Modèles d'e-mail d'envoi (sujet / message), par type de rapport ou '*' pour tous
CREATE TABLE IF NOT EXISTS email_modeles (
    template_id TEXT PRIMARY KEY,
    subject TEXT,
    body TEXT,
    updated_at TIMESTAMPTZ DEFAULT now()
);

-- Brouillons de rapports (plusieurs par technicien, non générés)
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
CREATE INDEX IF NOT EXISTS idx_rapports_brouillons_user ON rapports_brouillons(user_id);
CREATE TABLE IF NOT EXISTS alertes_brouillons (
    user_id INTEGER PRIMARY KEY,
    last_sent TIMESTAMPTZ DEFAULT now()
);

-- Technicien ayant rédigé le rapport (colonne ajoutée après coup)
ALTER TABLE rapports ADD COLUMN IF NOT EXISTS technicien TEXT;
