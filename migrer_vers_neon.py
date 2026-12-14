"""Copie la base locale (SQLite) vers la base en ligne (Neon).

Usage :
    python migrer_vers_neon.py [chemin\\vers\\fiches_bogota.db]

L'adresse de la base en ligne est lue dans neon.txt (ou DATABASE_URL).
La base locale est ouverte en lecture seule : elle n'est jamais modifiée.
"""
import getpass
import hashlib
import os
import sqlite3
import sys

os.environ["FICHE_NO_INIT"] = "1"   # créer les tables sans y ajouter de données

DOSSIER = os.path.dirname(os.path.abspath(__file__))
BASE_REELLE = r"D:\FicheTechnique-BOGOTA\fiches_bogota.db"
MDP_PAR_DEFAUT = hashlib.sha256(b"admin123").hexdigest()


def arret(message):
    sys.exit("ARRÊT : " + message)


def nouveau_mot_de_passe():
    mdp = os.environ.get("FICHE_ADMIN_PASSWORD", "")
    if not mdp:
        print("\nChoisissez le mot de passe administrateur de la version en ligne")
        print("(10 caractères minimum, il ne s'affiche pas pendant la saisie).")
        mdp = getpass.getpass("Nouveau mot de passe : ")
        if mdp != getpass.getpass("Confirmer           : "):
            arret("les deux saisies sont différentes.")
    if len(mdp) < 10 or mdp.lower() == "admin12345":
        arret("mot de passe trop court ou trop simple (10 caractères minimum).")
    return mdp


def convertir(valeur, type_python):
    """SQLite accepte n'importe quoi dans une colonne, PostgreSQL non."""
    if valeur is None:
        return None
    if type_python is str:
        texte = valeur.decode("utf-8", "replace") if isinstance(valeur, bytes) else str(valeur)
        return texte.replace("\x00", "")
    if valeur == "":
        return None
    try:
        nombre = float(str(valeur).replace(",", "."))
    except ValueError:
        return None
    return round(nombre) if type_python is int else nombre


def main():
    source = sys.argv[1] if len(sys.argv) > 1 else BASE_REELLE
    if not os.path.exists(source):
        arret(f"base locale introuvable : {source}")

    sys.path.insert(0, DOSSIER)
    import main as appli
    from sqlalchemy import func, select, text

    if not appli.EN_LIGNE:
        arret("aucune adresse de base en ligne. Créez le fichier neon.txt à côté de ce script.")

    local = sqlite3.connect(f"file:{source}?mode=ro", uri=True)
    local.row_factory = sqlite3.Row
    local.execute("BEGIN")          # une seule photographie de la base
    presentes = {r[0] for r in local.execute("SELECT name FROM sqlite_master WHERE type='table'")}

    tables = [t for t in appli.Base.metadata.sorted_tables
              if t.name != "user_sessions" and t.name in presentes]

    with appli.engine.connect() as cible:
        occupees = [t.name for t in tables
                    if cible.execute(select(func.count()).select_from(t)).scalar()]
    if occupees:
        arret("la base en ligne contient déjà des données (" + ", ".join(occupees) +
              "). Rien n'a été modifié.")

    print(f"Source : {source}")
    mdp = nouveau_mot_de_passe()

    identifiants = {}               # table -> clés copiées, pour les liens
    bilan, ignorees, desactives = [], {}, []

    with appli.engine.begin() as cible:      # tout ou rien
        for table in tables:
            colonnes = {r[1] for r in local.execute(f'PRAGMA table_info("{table.name}")')}
            lignes = []
            for enreg in local.execute(f'SELECT * FROM "{table.name}"'):
                ligne = {c.name: convertir(enreg[c.name], c.type.python_type)
                         for c in table.columns if c.name in colonnes}

                orpheline = False
                for cle in table.foreign_keys:
                    nom, parent = cle.parent.name, cle.column.table.name
                    if ligne.get(nom) not in (None, "") and ligne[nom] not in identifiants.get(parent, set()):
                        if nom == "categorie":
                            ligne[nom] = None       # la fiche est gardée, sans catégorie
                        else:
                            orpheline = True
                    elif nom == "categorie" and not ligne.get(nom):
                        ligne[nom] = None
                if orpheline:
                    ignorees[table.name] = ignorees.get(table.name, 0) + 1
                    continue

                if table.name == "users":
                    if ligne["role"] == "admin":
                        ligne["password_hash"] = appli.hash_password(mdp)
                    else:
                        # Les anciennes empreintes ont été publiées : à redéfinir.
                        ligne["is_active"] = 0
                        desactives.append(ligne["username"])
                lignes.append(ligne)

            if lignes:
                cible.execute(table.insert(), lignes)
            cles = list(table.primary_key.columns)
            if len(cles) == 1:
                identifiants[table.name] = {l.get(cles[0].name) for l in lignes}
            bilan.append((table, len(lignes)))

        # Les numéros automatiques reprennent après le plus grand copié.
        for table, _ in bilan:
            cles = list(table.primary_key.columns)
            if len(cles) == 1 and cles[0].type.python_type is int:
                cle = cles[0].name
                cible.execute(text(
                    f"SELECT setval(pg_get_serial_sequence('{table.name}', '{cle}'), "
                    f"COALESCE(MAX({cle}), 0) + 1, false) FROM {table.name}"))

        for table, attendu in bilan:
            obtenu = cible.execute(select(func.count()).select_from(table)).scalar()
            if obtenu != attendu:
                raise RuntimeError(f"{table.name} : {obtenu} lignes au lieu de {attendu}")

    print("\nTransfert terminé :")
    for table, nombre in bilan:
        print(f"  {table.name:<26} {nombre}")
    if ignorees:
        print("\nLignes sans fiche ni compte parent, non copiées :", ignorees)
    if desactives:
        print("\nComptes désactivés (donnez-leur un nouveau mot de passe dans "
              "Comptes & Accès) :", ", ".join(desactives))


if __name__ == "__main__":
    main()
