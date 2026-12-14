"""Connexion à la base en ligne (Neon / PostgreSQL).

L'adresse est lue dans la variable DATABASE_URL (serveur Render), sinon dans
le fichier neon.txt placé à côté du logiciel. Sans adresse, le logiciel garde
sa base locale SQLite.
"""
import os
import re

from sqlalchemy import create_engine, text


def lire_adresse(dossier: str):
    """Retourne l'adresse de la base en ligne, ou None pour la base locale."""
    brute = os.environ.get("DATABASE_URL", "").strip()
    if not brute:
        chemin = os.path.join(dossier, "neon.txt")
        if os.path.exists(chemin):
            with open(chemin, encoding="utf-8-sig") as fichier:
                brute = fichier.read().strip()
            if not brute:
                raise ValueError("Le fichier neon.txt est vide.")
    if not brute:
        # Sur Render le disque est effacé à chaque redémarrage : une base
        # locale y perdrait toutes les saisies.
        if os.environ.get("RENDER"):
            raise ValueError("DATABASE_URL n'est pas définie sur le serveur.")
        return None

    # Neon propose de copier « psql 'postgresql://...' » : on extrait l'adresse.
    trouvee = re.search(r"postgres(?:ql)?(?:\+\w+)?://[^\s'\"]+", brute)
    if not trouvee:
        raise ValueError("L'adresse doit commencer par postgresql://")
    return trouvee.group(0)


def creer_moteur(adresse: str):
    """Crée le moteur SQLAlchemy et vérifie tout de suite que la base répond."""
    adresse = re.sub(r"^postgres(?:ql)?(?:\+\w+)?://", "postgresql+psycopg://", adresse)
    locale = re.search(r"@(localhost|127\.0\.0\.1)[:/]", adresse)
    if not locale and "sslmode=" not in adresse:
        adresse += ("&" if "?" in adresse else "?") + "sslmode=require"
    moteur = create_engine(
        adresse,
        pool_pre_ping=True,      # Neon ferme les connexions inactives
        pool_recycle=280,
        connect_args={"connect_timeout": 15},
    )
    with moteur.connect() as connexion:
        connexion.execute(text("SELECT 1"))
    return moteur
