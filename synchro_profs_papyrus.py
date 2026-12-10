#!/usr/bin/env python3
"""
Synchronise les professeurs (extraits par extraire_professeurs.py) avec un
dépôt DSpace 7 via son API REST : crée les items "Person" manquants, met à
jour les existants (ORCID, fonction, etc.), et les lie à leur OrgUnit par
une vraie relation DSpace — le tout par correspondance de courriel.

Usage:
    python synchro_profs_papyrus.py fichier.txt --excel annuaire.xlsx
    python synchro_profs_papyrus.py fichier.txt --excel annuaire.xlsx --apply

Par défaut le script tourne en mode SIMULATION (affiche ce qu'il ferait sans
rien écrire dans DSpace). Ajoute --apply pour appliquer réellement les
créations/mises à jour.

Conçu pour tourner sur de gros volumes (plusieurs milliers d'entrées) :
reconnexion automatique si le jeton expire en cours de route, nouvelle
tentative avec délai croissant sur les erreurs réseau/serveur transitoires,
journal détaillé dans un fichier .log, et affichage périodique de la
progression. Le script est idempotent : le relancer ne crée jamais de
doublons, donc une interruption n'est jamais dangereuse, juste à refaire.

Dépendances : requests, openpyxl (pip install requests openpyxl si absents).
python-dotenv optionnel (pip install python-dotenv) pour charger un fichier
.env automatiquement — voir .env.example pour les variables reconnues.
Doit être exécuté depuis la racine du projet (extraire_professeurs.py est
importé depuis outils/, voir DOSSIER_OUTILS ci-dessous).
"""

import argparse
import logging
import glob
import os
import re
import sys
import time
import unicodedata
from datetime import datetime

import requests

# Dossier du script : sert de base à tous les chemins internes (.env, outils/,
# logs/, verrou) pour que le script marche quel que soit le dossier courant
# (ex. Planificateur de tâches Windows, qui démarre souvent dans System32).
DOSSIER_SCRIPT = os.path.dirname(os.path.abspath(__file__))

try:
    from dotenv import load_dotenv
    if not load_dotenv(os.path.join(DOSSIER_SCRIPT, ".env")):
        print("⚠ Aucun fichier .env trouvé (ou vide) — utilisation des valeurs par défaut "
              "codées en dur (voir .env.example pour en créer un).", file=sys.stderr)
except ImportError:
    print("⚠ python-dotenv n'est pas installé dans CET environnement Python — le fichier "
          ".env ne sera PAS chargé, les valeurs par défaut codées en dur seront utilisées. "
          "Installe-le avec : pip install python-dotenv", file=sys.stderr)

# extraire_professeurs.py vit dans outils/ (pas un package, juste un dossier
# de scripts) : on l'ajoute au chemin de recherche des modules pour pouvoir
# l'importer normalement, peu importe le dossier depuis lequel ce script est
# lancé.
DOSSIER_OUTILS = os.path.join(DOSSIER_SCRIPT, "outils")
sys.path.insert(0, DOSSIER_OUTILS)

from extraire_professeurs import (
    charger_orcid_depuis_excel,
    extraire_infos,
    filtrer_professeurs,
    lire_lignes,
    normaliser_courriel,
)

# =============================================================================
# CONFIGURATION
# Tout ce qui est propre à l'instance DSpace, à son modèle de données, ou au
# comportement du script sur de gros volumes est regroupé ici.
# =============================================================================

# --- Connexion à l'instance DSpace (surchargeables par --base-url/--user/--password) ---
# Valeurs par défaut lues depuis les variables d'environnement (voir .env.example) ;
# la ligne de commande (--base-url/--user/--password/--community) a toujours priorité.
BASE_URL_PAR_DEFAUT = os.environ.get("DSPACE_BASE_URL", "http://localhost:8080/server/api")
UTILISATEUR_PAR_DEFAUT = os.environ.get("DSPACE_USER", "dspace")
MOT_DE_PASSE_PAR_DEFAUT = os.environ.get("DSPACE_PASSWORD", "dspace")
# Paramètres de connexion qui doivent venir du .env (ou de la ligne de commande)
# en mode --apply : on refuse d'écrire avec les valeurs de secours codées en dur
# ci-dessus (signe que le .env n'a pas été chargé).
CONNEXION_OBLIGATOIRE = {"base_url": "DSPACE_BASE_URL", "user": "DSPACE_USER", "password": "DSPACE_PASSWORD"}

# --- Emplacement de dépôt (surchargeable par --community/--collection) ---
# UUID de la communauté où chercher automatiquement la collection Person.
COMMUNAUTE_PAR_DEFAUT = os.environ.get("DSPACE_COMMUNITY", "1acd99a0-6ffb-42f8-a261-30b96f3f2405")
# UUID de la collection Person à utiliser directement (facultatif) : si rempli,
# la communauté n'est plus consultée. Utile quand elle contient plusieurs collections.
COLLECTION_PAR_DEFAUT = os.environ.get("DSPACE_COLLECTION") or None

# --- Fichiers d'entrée ---
# Chaque fichier peut être donné comme un chemin de fichier, un dossier ou un
# motif avec * (ex. data/synchro_PERSONNEL_*.txt). Pour un dossier ou un motif,
# le fichier le plus récent est choisi (d'après la date AAAAMMJJ dans son nom,
# sinon sa date de modification). Pour un dossier, on y cherche le motif ci-dessous.
MOTIF_FICHIER_PERSONNEL = "synchro_PERSONNEL_*.txt"
MOTIF_FICHIER_ORCID = "SynchroORCID_*.xlsx"
# Fichiers utilisés quand la commande n'en donne pas : FICHIER_PERSONNEL et
# FICHIER_ORCID du .env, sinon les motifs ci-dessus dans data/. Un chemin
# relatif part du dossier du script (pas du dossier courant).
FICHIER_PERSONNEL_PAR_DEFAUT = os.environ.get("FICHIER_PERSONNEL") or os.path.join("data", MOTIF_FICHIER_PERSONNEL)
FICHIER_ORCID_PAR_DEFAUT = os.environ.get("FICHIER_ORCID") or os.path.join("data", MOTIF_FICHIER_ORCID)

# --- Noms des champs de métadonnées DSpace pour un item "Person" ---
CHAMP_TYPE_ENTITE = "dspace.entity.type"
VALEUR_TYPE_ENTITE = "Person"
CHAMP_NOM = "person.familyName"
CHAMP_PRENOM = "person.givenName"
CHAMP_COURRIEL = "person.email"
CHAMP_FONCTION = "person.jobTitle"
CHAMP_ORCID = "person.identifier.orcid"
# Champ portant le CodeUnite sur les items OrgUnit : sert uniquement à retrouver
# l'OrgUnit d'un prof. Il n'est plus écrit sur les fiches Person, et il est
# retiré des fiches Person qui le portent encore (voir operation_retrait_champ).
CHAMP_CODEUNITE = "organization.identifier.UdeM"

# --- Statut Actif/Inactif (présence dans la liste_personnel actuelle) ---
# "Actif" pour tout prof présent dans le fichier traité ; "Inactif" pour un
# item Person déjà dans DSpace mais absent du fichier (départ probable) —
# jamais retiré/supprimé automatiquement, juste marqué pour révision.
CHAMP_STATUT = "UdeM.statut"
VALEUR_STATUT_ACTIF = "Actif"
VALEUR_STATUT_INACTIF = "Inactif"

# --- Relation Person <-> OrgUnit ---
# Nom du relationshipType DSpace (tel qu'il apparaît en leftwardType ou
# rightwardType dans /core/relationshiptypes) décrivant le lien Person-OrgUnit.
# Créée via l'API dédiée /core/relationships (PAS une métadonnée) : c'est
# cette API qui fait apparaître le champ "relation.isOrgUnitOfPerson" —
# généré automatiquement et affiché en lecture seule sur la fiche Person.
NOM_RELATION_ORGUNIT = "isOrgUnitOfPerson"
VALEUR_TYPE_ENTITE_ORGUNIT = "OrgUnit"
# Prof qui change d'unité : retirer le lien vers l'ancienne OrgUnit (après
# création du nouveau). ATTENTION : retire aussi tout lien de ce type ajouté
# à la main vers une autre unité (ex. double affiliation) — mettre False pour
# ne jamais retirer de lien.
RETIRER_ANCIENNES_UNITES = True
# Prof absent de la liste (fiche Inactif) : retirer aussi ses liens vers une
# OrgUnit. Les fiches déjà Inactif qui ont encore un lien sont nettoyées aussi.
RETIRER_UNITE_SI_INACTIF = True

# --- Authentification DSpace (protocole JWT + double cookie CSRF) ---
COOKIE_CSRF = "DSPACE-XSRF-COOKIE"
EN_TETE_CSRF = "X-XSRF-TOKEN"
EN_TETE_AUTORISATION = "Authorization"

# --- Recherche d'un item existant ---
TAILLE_PAGE_RECHERCHE = 10  # nb de résultats examinés pour trouver une correspondance de courriel
MAX_PAGES_RECHERCHE_ORGUNIT = 20  # pages de 100 résultats parcourues au plus pour trouver une OrgUnit

# --- Codes HTTP considérés comme un succès pour une création/mise à jour ---
CODES_HTTP_SUCCES = (200, 201)

# --- Robustesse réseau (utile sur de gros volumes qui tournent longtemps) ---
NB_TENTATIVES_MAX = 3            # nb total d'essais avant d'abandonner un appel
DELAI_BACKOFF_SECONDES = 2       # délai de base, doublé à chaque nouvel essai (2s, 4s, 8s...)
CODES_HTTP_A_REESSAYER = {502, 503, 504}  # erreurs serveur considérées comme transitoires
# Délai max (connexion, lecture) en secondes pour chaque appel HTTP : sans ça,
# un serveur qui ne répond plus bloquerait le script indéfiniment.
TIMEOUT_HTTP = (10, 120)

# --- Garde-fous (exécution automatique sans surveillance) ---
# Protègent contre un fichier d'entrée vide/tronqué ou un index de recherche
# DSpace vide (ex. réindexation en cours). Désactivables avec --ignorer-seuils
# (ex. premier chargement complet, ou tests sur un petit fichier).
MIN_PROFESSEURS_ATTENDUS = 1500    # moins de profs dans le fichier -> arrêt avant toute écriture
SEUIL_MAX_CREATIONS = 100          # créations max par run -> au-delà, arrêt (doublons probables)
SEUIL_MAX_DEPARTS_POURCENT = 5     # % max de la collection marquable Inactif en un run
# Erreurs d'affilée avant d'abandonner le run (DSpace probablement en panne) :
# évite de passer des heures à échouer prof par prof. Indépendant de --ignorer-seuils.
MAX_ERREURS_CONSECUTIVES = 50

# --- Verrou : empêche deux synchronisations (--apply) de tourner en même temps ---
FICHIER_VERROU = os.path.join(DOSSIER_SCRIPT, ".synchro_profs_papyrus.lock")

# --- Codes de sortie (pour le planificateur de tâches / la supervision) ---
CODE_SORTIE_OK = 0
CODE_SORTIE_ERREUR_FATALE = 1       # rien ou presque n'a été fait (connexion, fichier, garde-fou...)
CODE_SORTIE_ERREURS_PARTIELLES = 2  # run terminé, mais avec des erreurs à examiner dans le .log
CODE_SORTIE_DEJA_EN_COURS = 3       # une autre synchronisation tient déjà le verrou

# --- Journalisation et suivi de progression ---
INTERVALLE_PROGRES = 100  # affiche un point d'étape tous les N professeurs traités
DOSSIER_LOGS = os.path.join(DOSSIER_SCRIPT, "logs")  # dossier des .log par défaut (créé si absent)


# =============================================================================
# JOURNALISATION
# Toutes les sorties du script passent par ce logger : elles apparaissent à
# la fois dans la console et dans un fichier .log horodaté, utile pour
# auditer après coup un run de plusieurs milliers d'entrées.
# =============================================================================

LOG = logging.getLogger("synchro_profs_papyrus")


def configurer_journalisation(chemin_log, verbose=False):
    """Le fichier .log garde TOUJOURS le détail complet (utile pour auditer
    après coup un run de plusieurs milliers d'entrées). La console, elle,
    n'affiche par défaut que les points d'étape et le résumé — le détail
    ligne par ligne (créations, mises à jour, liaisons) n'apparaît à l'écran
    qu'avec --verbose."""
    LOG.setLevel(logging.DEBUG)

    dossier = os.path.dirname(chemin_log)
    if dossier:
        os.makedirs(dossier, exist_ok=True)

    gestionnaire_fichier = logging.FileHandler(chemin_log, encoding="utf-8")
    gestionnaire_fichier.setLevel(logging.DEBUG)
    gestionnaire_fichier.setFormatter(logging.Formatter("%(asctime)s  %(message)s", "%Y-%m-%d %H:%M:%S"))
    LOG.addHandler(gestionnaire_fichier)

    gestionnaire_console = logging.StreamHandler()
    gestionnaire_console.setLevel(logging.DEBUG if verbose else logging.INFO)
    gestionnaire_console.setFormatter(logging.Formatter("%(message)s"))
    LOG.addHandler(gestionnaire_console)

    LOG.debug(f"Journal détaillé écrit dans : {chemin_log}")


# =============================================================================
# CLIENT REST DSPACE
# Encapsule l'authentification et les appels API. Aucune logique métier
# (quels champs comparer, etc.) ne devrait se retrouver ici.
# =============================================================================

class DSpaceClient:
    """Client REST pour DSpace 7 : authentification (avec reconnexion
    automatique si le jeton expire), recherche d'un item Person par courriel,
    création, mise à jour, et gestion des relations Person<->OrgUnit."""

    def __init__(self, base_url):
        self.base_url = base_url.rstrip("/")
        self.session = requests.Session()
        self._identifiants = None  # (utilisateur, mot_de_passe), mémorisés pour reconnexion auto
        self._cache_orgunits = {}  # code_unite -> (uuid, nom) ou None si introuvable
        self._filtre_entite_accepte = True  # f.entityType accepté par Discovery (sinon, recherche sans filtre)
        self._type_relation_orgunit = None  # (id, entite_gauche, entite_droite), résolu une fois

    def _jeton_csrf(self):
        return self.session.cookies.get(COOKIE_CSRF)

    def _requete(self, methode, url, csrf=False, _reessai_auth=True, **kwargs):
        """Point de passage unique pour tous les appels HTTP :
        - reconnexion automatique si le jeton a expiré (401) ;
        - nouvelle tentative avec délai croissant sur erreur réseau ou
          erreur serveur transitoire (502/503/504) ;
        - csrf=True : (ré)injecte un jeton CSRF à jour à chaque tentative
          (nécessaire après une reconnexion, qui en génère un nouveau).

        Une requête d'écriture (POST/PATCH) n'est relancée que si elle n'a
        jamais atteint le serveur (ConnectTimeout) : après une réponse perdue
        (délai de lecture dépassé, 502/504...), le serveur a pu l'appliquer
        quand même, et la relancer risquerait de créer un doublon. Elle compte
        alors comme une erreur, et le run suivant la rattrapera."""
        lecture_seule = methode.upper() == "GET"
        derniere_erreur = None
        for tentative in range(1, NB_TENTATIVES_MAX + 1):
            appel_kwargs = dict(kwargs)
            appel_kwargs.setdefault("timeout", TIMEOUT_HTTP)
            if csrf:
                en_tetes = dict(appel_kwargs.get("headers", {}))
                en_tetes[EN_TETE_CSRF] = self._jeton_csrf()
                appel_kwargs["headers"] = en_tetes

            try:
                r = self.session.request(methode, url, **appel_kwargs)
            except requests.exceptions.RequestException as e:
                derniere_erreur = e
                peut_reessayer = lecture_seule or isinstance(e, requests.exceptions.ConnectTimeout)
                if peut_reessayer and tentative < NB_TENTATIVES_MAX:
                    delai = DELAI_BACKOFF_SECONDES * (2 ** (tentative - 1))
                    LOG.warning(f"    (connexion échouée, nouvel essai dans {delai}s : {e})")
                    time.sleep(delai)
                    continue
                raise

            if r.status_code == 401 and _reessai_auth and self._identifiants:
                LOG.info("    (jeton expiré, reconnexion automatique...)")
                self._authentifier(*self._identifiants)
                return self._requete(methode, url, csrf=csrf, _reessai_auth=False, **kwargs)

            if r.status_code in CODES_HTTP_A_REESSAYER and lecture_seule and tentative < NB_TENTATIVES_MAX:
                delai = DELAI_BACKOFF_SECONDES * (2 ** (tentative - 1))
                LOG.warning(f"    (erreur serveur {r.status_code}, nouvel essai dans {delai}s)")
                time.sleep(delai)
                continue

            return r

        raise derniere_erreur

    def se_connecter(self, utilisateur, mot_de_passe):
        """Authentifie la session et mémorise les identifiants pour pouvoir
        se reconnecter automatiquement si le jeton expire en cours de route."""
        self._identifiants = (utilisateur, mot_de_passe)
        self._authentifier(utilisateur, mot_de_passe)

    def _authentifier(self, utilisateur, mot_de_passe):
        """Récupère le cookie CSRF, puis échange les identifiants contre un
        jeton JWT (conservé dans les en-têtes de session).

        allow_redirects=False : si le serveur répond par une redirection
        (301/302), 'requests' la suit par défaut en repassant la requête en
        GET, ce qui casse la connexion (DSpace exige explicitement un POST
        sur /authn/login). On détecte donc la redirection nous-mêmes et on
        renvoie le POST vers la nouvelle URL en gardant la méthode."""
        self.session.get(f"{self.base_url}/authn/status", timeout=TIMEOUT_HTTP).raise_for_status()

        url = f"{self.base_url}/authn/login"
        for _ in range(5):  # au cas où plusieurs redirections s'enchaînent
            r = self.session.post(
                url,
                data={"user": utilisateur, "password": mot_de_passe},
                headers={EN_TETE_CSRF: self._jeton_csrf()},
                allow_redirects=False,
                timeout=TIMEOUT_HTTP,
            )
            if r.status_code in (301, 302, 307, 308) and "Location" in r.headers:
                url = r.headers["Location"]
                continue
            break

        if r.status_code != 200:
            raise RuntimeError(f"Échec de connexion DSpace ({r.status_code}) : {r.text[:300]}")

        jeton_auth = r.headers.get(EN_TETE_AUTORISATION)
        if not jeton_auth:
            raise RuntimeError("Connexion réussie mais aucun jeton d'autorisation reçu.")
        self.session.headers[EN_TETE_AUTORISATION] = jeton_auth

    def resoudre_collection(self, communaute_uuid):
        """Trouve la collection à utiliser dans une communauté. S'il y en a
        plusieurs, les liste et demande à l'appelant de préciser --collection."""
        r = self._requete("GET", f"{self.base_url}/core/communities/{communaute_uuid}/collections")
        r.raise_for_status()
        collections = r.json().get("_embedded", {}).get("collections", [])

        if not collections:
            raise RuntimeError(f"Aucune collection trouvée dans la communauté {communaute_uuid}.")
        if len(collections) == 1:
            return collections[0]["uuid"]

        LOG.info("Plusieurs collections trouvées — précise --collection avec l'UUID voulu :")
        for c in collections:
            LOG.info(f"  {c['uuid']}  {c.get('name')}")
        sys.exit(1)

    def chercher_par_courriel(self, courriel):
        """Cherche un item existant dont CHAMP_COURRIEL correspond exactement
        (après normalisation) au courriel donné."""
        r = self._requete(
            "GET", f"{self.base_url}/discover/search/objects",
            params={"query": f'"{courriel}"', "dsoType": "item", "size": TAILLE_PAGE_RECHERCHE},
        )
        r.raise_for_status()
        objets = (r.json().get("_embedded", {}).get("searchResult", {})
                  .get("_embedded", {}).get("objects", []))

        cible = normaliser_courriel(courriel)
        for obj in objets:
            item = obj.get("_embedded", {}).get("indexableObject", {})
            valeurs = item.get("metadata", {}).get(CHAMP_COURRIEL, [])
            if any(normaliser_courriel(v.get("value", "")) == cible for v in valeurs):
                return item
        return None

    def chercher_orgunit_par_code(self, code_unite):
        """Cherche l'item OrgUnit dont CHAMP_CODEUNITE correspond exactement au
        code donné, et retourne (uuid, code) ou None si introuvable. Résultat
        mis en cache : plusieurs profs partagent souvent le même CodeUnite.
        Le 'code' sert juste à des fins d'affichage dans les logs (le lien
        lui-même ne repose que sur l'UUID)."""
        if code_unite in self._cache_orgunits:
            return self._cache_orgunits[code_unite]

        # Les anciennes fiches Person peuvent encore porter le CodeUnite (même
        # champ) tant qu'elles n'ont pas été nettoyées : sans filtre, une unité de 100+ profs voit son OrgUnit noyée parmi les Person dans
        # les résultats. On filtre donc sur le type d'entité OrgUnit, et on
        # parcourt toutes les pages au besoin.
        resultat = None
        cible = code_unite.strip()
        for page in range(MAX_PAGES_RECHERCHE_ORGUNIT):
            params = {"query": f'"{code_unite}"', "dsoType": "item", "size": 100, "page": page}
            if self._filtre_entite_accepte:
                params["f.entityType"] = f"{VALEUR_TYPE_ENTITE_ORGUNIT},equals"
            r = self._requete("GET", f"{self.base_url}/discover/search/objects", params=params)
            if r.status_code in (400, 422) and self._filtre_entite_accepte:
                # Filtre inconnu de cette instance DSpace : on s'en passe (les
                # pages suivantes compensent) et on ne le redemande plus.
                LOG.debug(f"Filtre f.entityType refusé ({r.status_code}) : recherche OrgUnit sans filtre.")
                self._filtre_entite_accepte = False
                self._cache_orgunits.pop(code_unite, None)
                return self.chercher_orgunit_par_code(code_unite)
            r.raise_for_status()
            resultat_recherche = r.json().get("_embedded", {}).get("searchResult", {})

            for obj in resultat_recherche.get("_embedded", {}).get("objects", []):
                item = obj.get("_embedded", {}).get("indexableObject", {})
                metadonnees = item.get("metadata", {})
                type_entite = metadonnees.get(CHAMP_TYPE_ENTITE, [{}])[0].get("value")
                valeurs_code = [v.get("value", "").strip() for v in metadonnees.get(CHAMP_CODEUNITE, [])]
                if type_entite == VALEUR_TYPE_ENTITE_ORGUNIT and cible in valeurs_code:
                    resultat = (item["uuid"], cible)
                    break

            if resultat or page + 1 >= resultat_recherche.get("page", {}).get("totalPages", 1):
                break

        self._cache_orgunits[code_unite] = resultat
        return resultat

    def _label_type_entite(self, href):
        """Suit un lien _links.leftType/rightType.href et retourne le 'label'
        de l'EntityType (ex: 'Person', 'OrgUnit')."""
        r = self._requete("GET", href)
        r.raise_for_status()
        return r.json().get("label")

    def resoudre_type_relation(self, nom_relation):
        """Trouve, dans /core/relationshiptypes, le type dont leftwardType OU
        rightwardType correspond à nom_relation, et retourne
        (type_id, entite_gauche, entite_droite). Mis en cache (au plus 3 appels
        API pour toute la durée du script : la liste + les 2 EntityType).

        On suit les liens _links.leftType/rightType.href directement (plutôt
        que de compter sur le paramètre 'embed', pas toujours honoré selon la
        configuration/version) pour être sûr d'obtenir le vrai label."""
        if self._type_relation_orgunit is not None:
            return self._type_relation_orgunit

        r = self._requete("GET", f"{self.base_url}/core/relationshiptypes", params={"size": 100})
        r.raise_for_status()
        types = r.json().get("_embedded", {}).get("relationshiptypes", [])

        for t in types:
            if nom_relation in (t.get("leftwardType"), t.get("rightwardType")):
                liens = t.get("_links", {})
                href_gauche = liens.get("leftType", {}).get("href")
                href_droite = liens.get("rightType", {}).get("href")
                gauche = self._label_type_entite(href_gauche) if href_gauche else None
                droite = self._label_type_entite(href_droite) if href_droite else None
                self._type_relation_orgunit = (t["id"], gauche, droite)
                return self._type_relation_orgunit

        raise RuntimeError(f"Type de relation '{nom_relation}' introuvable dans DSpace "
                            f"(vérifier /core/relationshiptypes).")

    def lister_relations(self, item_uuid):
        """Retourne les relations de item_uuid sous forme de dicts
        {id, autre_uuid, nom_type} : autre_uuid = l'item à l'autre bout (None
        si l'API ne l'a pas inclus), nom_type = (leftwardType, rightwardType)
        du relationshipType (None si non inclus)."""
        r = self._requete(
            "GET", f"{self.base_url}/core/items/{item_uuid}/relationships",
            params={"embed": "leftItem,rightItem,relationshipType", "size": 100},
        )
        r.raise_for_status()
        resultat = []
        for relation in r.json().get("_embedded", {}).get("relationships", []):
            embed = relation.get("_embedded", {})
            gauche = embed.get("leftItem", {}).get("uuid")
            droite = embed.get("rightItem", {}).get("uuid")
            type_relation = embed.get("relationshipType") or {}
            resultat.append({
                "id": relation.get("id"),
                "autre_uuid": droite if gauche == item_uuid else gauche,
                "nom_type": ((type_relation.get("leftwardType"), type_relation.get("rightwardType"))
                             if type_relation else None),
            })

        # Source de secours, plus fiable : les métadonnées virtuelles de l'item
        # (ex. relation.isOrgUnitOfPerson), générées par DSpace pour chaque
        # relation — valeur = UUID de l'OrgUnit, autorité = "virtual::<id relation>".
        # L'API /relationships n'inclut pas toujours les items liés (selon la
        # version/config) : sans ça, un lien existant passait inaperçu et sa
        # recréation échouait en 500.
        connus = {rel["id"] for rel in resultat}
        for rel in self._liens_virtuels(item_uuid, NOM_RELATION_ORGUNIT):
            if rel["id"] in connus:
                for existant in resultat:
                    if existant["id"] == rel["id"]:
                        existant["autre_uuid"] = existant["autre_uuid"] or rel["autre_uuid"]
                        existant["nom_type"] = existant["nom_type"] or rel["nom_type"]
            else:
                resultat.append(rel)
        return resultat

    def _liens_virtuels(self, item_uuid, nom_relation):
        """Lit les liens 'nom_relation' dans les métadonnées virtuelles
        relation.<nom_relation> de l'item. Retourne des dicts au même format
        que lister_relations."""
        r = self._requete("GET", f"{self.base_url}/core/items/{item_uuid}")
        r.raise_for_status()
        liens = []
        for valeur in r.json().get("metadata", {}).get(f"relation.{nom_relation}", []):
            autorite = valeur.get("authority") or ""
            if not autorite.startswith("virtual::"):
                continue
            try:
                relation_id = int(autorite.split("::", 1)[1])
            except ValueError:
                continue
            liens.append({"id": relation_id, "autre_uuid": valeur.get("value"),
                          "nom_type": (nom_relation,)})
        return liens

    def a_deja_une_relation_avec(self, item_uuid, autre_item_uuid):
        """Vérifie si item_uuid a déjà une relation (peu importe le type) avec
        autre_item_uuid, pour éviter de créer un doublon."""
        return any(rel["autre_uuid"] == autre_item_uuid for rel in self.lister_relations(item_uuid))

    def supprimer_relation(self, relation_id):
        r = self._requete("DELETE", f"{self.base_url}/core/relationships/{relation_id}", csrf=True)
        if r.status_code not in (200, 204):
            raise RuntimeError(f"Échec de suppression de la relation {relation_id} ({r.status_code}) : {r.text[:300]}")

    def creer_relation(self, type_id, item_gauche_uuid, item_droit_uuid):
        """Crée la relation via l'API dédiée (Content-Type: text/uri-list,
        un item par ligne : le premier est l'item 'gauche', le second le
        'droit', selon leftType/rightType du relationshipType)."""
        corps = f"{self.base_url}/core/items/{item_gauche_uuid}\n{self.base_url}/core/items/{item_droit_uuid}"
        r = self._requete(
            "POST", f"{self.base_url}/core/relationships",
            params={"relationshipType": type_id}, data=corps,
            headers={"Content-Type": "text/uri-list"}, csrf=True,
        )
        if r.status_code not in CODES_HTTP_SUCCES:
            raise RuntimeError(
                f"Échec de création de la relation ({r.status_code}) : {r.text[:300]}\n"
                f"    Requête envoyée : POST {self.base_url}/core/relationships?relationshipType={type_id}\n"
                f"    Corps (text/uri-list) :\n"
                f"      {self.base_url}/core/items/{item_gauche_uuid}\n"
                f"      {self.base_url}/core/items/{item_droit_uuid}"
            )
        return r.json()

    def creer_personne(self, collection_uuid, metadonnees, titre_affichage):
        r = self._requete(
            "POST", f"{self.base_url}/core/items",
            params={"owningCollection": collection_uuid},
            json={
                "name": titre_affichage,
                "metadata": metadonnees,
                "inArchive": True,
                "discoverable": True,
                "withdrawn": False,
                "type": "item",
            },
            headers={"Content-Type": "application/json"}, csrf=True,
        )
        if r.status_code not in CODES_HTTP_SUCCES:
            raise RuntimeError(f"Échec de création ({r.status_code}) : {r.text[:300]}")
        return r.json()

    def mettre_a_jour_personne(self, item_uuid, operations):
        r = self._requete(
            "PATCH", f"{self.base_url}/core/items/{item_uuid}",
            json=operations, headers={"Content-Type": "application/json"}, csrf=True,
        )
        if r.status_code not in CODES_HTTP_SUCCES:
            raise RuntimeError(f"Échec de mise à jour ({r.status_code}) : {r.text[:300]}")
        return r.json()

    def lister_items_de_la_collection(self, collection_uuid, taille_page=100):
        """Retourne TOUS les items d'une collection (pagine automatiquement),
        via l'API Discovery (scope=collection_uuid) — /core/collections/{uuid}/items
        n'existe pas dans l'API REST DSpace 7. Utilisé pour détecter les profs
        présents dans DSpace mais absents de la liste_personnel actuelle."""
        items = []
        page = 0
        while True:
            r = self._requete(
                "GET", f"{self.base_url}/discover/search/objects",
                params={"scope": collection_uuid, "dsoType": "item", "size": taille_page, "page": page},
            )
            r.raise_for_status()
            resultat_recherche = r.json().get("_embedded", {}).get("searchResult", {})
            objets = resultat_recherche.get("_embedded", {}).get("objects", [])
            for obj in objets:
                item = obj.get("_embedded", {}).get("indexableObject", {})
                if item:
                    items.append(item)

            info_page = resultat_recherche.get("page", {})
            if page + 1 >= info_page.get("totalPages", 1):
                break
            page += 1
        return items


# =============================================================================
# CONSTRUCTION DES MÉTADONNÉES / OPÉRATIONS JSON PATCH
# =============================================================================

# Correspondance Fonction (Synchro) -> forme à utiliser dans Papyrus (CHAMP_FONCTION)
CORRESPONDANCE_FONCTIONS = {
    "Prof agrégé(e) PTG SC Acad.": "Professeur.e agrégé.e (Plein temps géographique sous contrat)",
    "Prof agrégé(e) PTG SC Recherc.": "Professeur.e agrégé.e (Plein temps géographique sous contrat)",
    "Prof titulaire PTG SC Acad.": "Professeur.e titulaire (Plein temps géographique sous contrat)",
    "Prof. sous octroi titulaire": "Professeur.e sous octroi titulaire",
    "Professeur associé": "Professeur.e associé.e",
    "Professeur form. prat. titulai": "Professeur.e de formation pratique titulaire",
    "Professeur sous octroi adjoint": "Professeur.e sous octroi adjoint.e",
    "Professeur(e) adjoint(e)": "Professeur.e adjoint.e",
    "Professeur(e) agrégé(e)": "Professeur.e agrégé.e",
    "Professeur(e) form.prat agrég.": "Professeur.e de formation pratique agrégé.e",
    "Professeur(e) sous oct. agrég.": "Professeur.e sous octroi agrégé.e",
    "Professeur(e) titulaire": "Professeur.e titulaire",
    "Professeur/ chercheur adjoint": "Professeur.e / chercheur.e adjoint.e",
    "Professeur/ chercheur agrégé": "Professeur.e / chercheur.e agrégé.e",
    "Professeur/chercheur titulaire": "Professeur.e / chercheur.e titulaire",
    "V-doyen(ne)": "Vice-doyen.ne",
    "V-doyen(ne) recherche": "Vice-doyen.ne à la recherche",
}

# Fonction inclusive -> (féminin, masculin), colonne « affichage person.jobTitle »
# du tableau des fonctions. Le genre déjà présent sur une fiche est gardé : voir
# accorder_comme_la_fiche. Aussi utilisée par fonctions_normalisees_papyrus.py.
# Une fonction absente de la table reste telle quelle (forme de la Synchro).
FORMES_ACCORDEES = {
    "Professeur.e agrégé.e (Plein temps géographique sous contrat)":
        ("Professeure agrégée (Plein temps géographique sous contrat)",
         "Professeur agrégé (Plein temps géographique sous contrat)"),
    "Professeur.e titulaire (Plein temps géographique sous contrat)":
        ("Professeure titulaire (Plein temps géographique sous contrat)",
         "Professeur titulaire (Plein temps géographique sous contrat)"),
    "Professeur.e sous octroi titulaire": ("Professeure sous octroi titulaire", "Professeur sous octroi titulaire"),
    "Professeur.e associé.e": ("Professeure associée", "Professeur associé"),
    "Professeur.e de formation pratique titulaire":
        ("Professeure de formation pratique titulaire", "Professeur de formation pratique titulaire"),
    "Professeur.e sous octroi adjoint.e": ("Professeure sous octroi adjointe", "Professeur sous octroi adjoint"),
    "Professeur.e adjoint.e": ("Professeure adjointe", "Professeur adjoint"),
    "Professeur.e agrégé.e": ("Professeure agrégée", "Professeur agrégé"),
    "Professeur.e de formation pratique agrégé.e":
        ("Professeure de formation pratique agrégée", "Professeur de formation pratique agrégé"),
    "Professeur.e sous octroi agrégé.e": ("Professeure sous octroi agrégée", "Professeur sous octroi agrégé"),
    "Professeur.e titulaire": ("Professeure titulaire", "Professeur titulaire"),
    "Professeur.e / chercheur.e adjoint.e": ("Professeure / chercheure adjointe", "Professeur / chercheur adjoint"),
    "Professeur.e / chercheur.e agrégé.e": ("Professeure / chercheure agrégée", "Professeur / chercheur agrégé"),
    "Professeur.e / chercheur.e titulaire":
        ("Professeure / chercheure titulaire", "Professeur / chercheur titulaire"),
    # Hors Synchro (saisies à la main)
    "Professeur.e": ("Professeure", "Professeur"),
}


# Titres de rang (fonctions Synchro) : un seul à la fois sur une fiche. Quand
# la Synchro donne un de ces titres, il REMPLACE le titre de rang déjà sur la
# fiche (ex. promotion agrégé -> titulaire) ; les titres saisis à la main (hors
# de cette liste) sont gardés. Un titre Synchro hors liste (ex. Vice-doyen.ne)
# suit la logique d'origine : il remplace le premier titre de la fiche.
FONCTIONS_DE_RANG = [
    "Prof agrégé(e) PTG SC Acad.",
    "Prof agrégé(e) PTG SC Recherc.",
    "Prof titulaire PTG SC Acad.",
    "Prof. sous octroi titulaire",
    "Professeur associé",
    "Professeur form. prat. titulai",
    "Professeur sous octroi adjoint",
    "Professeur(e) adjoint(e)",
    "Professeur(e) agrégé(e)",
    "Professeur(e) form.prat agrég.",
    "Professeur(e) sous oct. agrég.",
    "Professeur(e) titulaire",
    "Professeur/ chercheur adjoint",
    "Professeur/ chercheur agrégé",
    "Professeur/chercheur titulaire",
]
# Formes reconnues sur une fiche comme « titre de rang » : la forme Papyrus,
# ses formes accordées (F/M), mais aussi les formes écrites par d'anciennes
# versions du script (titre Synchro brut, ou avec seulement « (e) » -> « .e »),
# pour les remplacer aussi.
TITRES_DE_RANG = ({CORRESPONDANCE_FONCTIONS[f] for f in FONCTIONS_DE_RANG}
                  | {forme for f in FONCTIONS_DE_RANG
                     for forme in FORMES_ACCORDEES.get(CORRESPONDANCE_FONCTIONS[f], ())}
                  | set(FONCTIONS_DE_RANG)
                  | {f.replace("(e)", ".e") for f in FONCTIONS_DE_RANG})

# Forme accordée -> 0 (féminin) ou 1 (masculin), pour lire le genre d'une fiche.
# « Professeur associé » (aussi le titre brut de la Synchro) compte comme
# masculin : il est gardé. fonctions_normalisees_papyrus.py le corrige d'après
# SADVR s'il est porté par une femme.
GENRE_DES_FORMES = {forme: i for paire in FORMES_ACCORDEES.values() for i, forme in enumerate(paire)}


_fonctions_inconnues = set()  # pour ne signaler chaque fonction inconnue qu'une fois

# Rapport des changements de titre (CHAMP_FONCTION) du run, affiché dans le
# résumé : (action, ancien, nouveau) -> nombre de fiches.
RAPPORT_TITRES = {}
DESCRIPTION_CHANGEMENT_TITRE = {
    "remplace": lambda ancien, nouveau: f"remplacé : '{ancien}' -> '{nouveau}'",
    "ajoute": lambda ancien, nouveau: f"ajouté : '{nouveau}'",
    "retire": lambda ancien, nouveau: f"de rang périmé retiré : '{ancien}'",
}


def formater_fonction(statut):
    """Met le titre au format attendu dans CHAMP_FONCTION selon
    CORRESPONDANCE_FONCTIONS. Une fonction absente de la table est envoyée
    telle quelle, avec « (e) » remplacé par « .e », et signalée au journal."""
    if not statut:
        return statut
    # NFC : un accent saisi en forme décomposée (ex. copié d'Excel) doit
    # quand même correspondre à la clé de la table.
    statut = " ".join(unicodedata.normalize("NFC", statut).split())
    if statut in CORRESPONDANCE_FONCTIONS:
        return CORRESPONDANCE_FONCTIONS[statut]
    if statut not in _fonctions_inconnues:
        _fonctions_inconnues.add(statut)
        LOG.warning(f"⚠ Fonction absente de CORRESPONDANCE_FONCTIONS, envoyée telle quelle : '{statut}'")
    return statut.replace("(e)", ".e")


def accorder_comme_la_fiche(titre, valeurs):
    """Titre de la Synchro mis au genre déjà présent sur la fiche : si un des
    titres de la fiche est une forme accordée (ex. « Professeure agrégée »),
    la fonction de la Synchro prend le même genre, en forme complète (ex.
    promotion -> « Professeure titulaire »). Sans genre sur la fiche (forme
    inclusive, choisie ou pas encore accordée), ou pour une fonction absente
    de FORMES_ACCORDEES, le titre reste celui de la Synchro."""
    if titre not in FORMES_ACCORDEES:
        return titre
    for valeur in valeurs:
        genre = GENRE_DES_FORMES.get(" ".join(unicodedata.normalize("NFC", valeur).split()))
        if genre is not None:
            return FORMES_ACCORDEES[titre][genre]
    return titre


def construire_metadonnees(nom, prenom, courriel, orcid, statut):
    """Construit le dict de métadonnées DSpace pour la création d'un item Person.
    Ne contient PAS la relation OrgUnit : elle est créée séparément via
    l'API /core/relationships (voir lier_orgunit)."""
    metadonnees = {
        CHAMP_TYPE_ENTITE: [{"value": VALEUR_TYPE_ENTITE}],
        CHAMP_NOM: [{"value": nom}],
        CHAMP_PRENOM: [{"value": prenom}],
        CHAMP_COURRIEL: [{"value": courriel}],
        CHAMP_STATUT: [{"value": VALEUR_STATUT_ACTIF}],
    }
    if statut:
        metadonnees[CHAMP_FONCTION] = [{"value": formater_fonction(statut)}]
    if orcid:
        metadonnees[CHAMP_ORCID] = [{"value": orcid}]
    return metadonnees


def operation_maj_champ(item_existant, champ, valeur):
    """Construit une opération JSON Patch pour ajouter ou remplacer un champ
    d'un item existant, ou None si la valeur est déjà à jour."""
    valeurs_actuelles = item_existant.get("metadata", {}).get(champ, [])
    if not valeurs_actuelles:
        return {"op": "add", "path": f"/metadata/{champ}", "value": [{"value": valeur}]}
    if valeurs_actuelles[0].get("value") != valeur:
        return {"op": "replace", "path": f"/metadata/{champ}/0", "value": {"value": valeur}}
    return None


def operation_retrait_champ(item_existant, champ):
    """Construit une opération JSON Patch qui retire toutes les valeurs d'un
    champ d'un item existant, ou None si le champ est déjà absent."""
    if item_existant.get("metadata", {}).get(champ):
        return {"op": "remove", "path": f"/metadata/{champ}"}
    return None


def operations_fonction(item_existant, titre):
    """Opérations JSON Patch pour CHAMP_FONCTION (voir TITRES_DE_RANG) :
    - titre hors liste -> logique d'origine : remplace le premier titre de la
      fiche s'il est différent (ou l'ajoute si le champ est vide) ;
    - titre de rang déjà sur la fiche -> rien (sauf d'autres titres de rang
      périmés, retirés) ;
    - titre de rang nouveau -> remplace le(s) titre(s) de rang de la fiche ;
      s'il n'y en a pas, il est ajouté à la suite. Les titres hors liste
      (saisis à la main) sont toujours gardés.
    Le titre prend d'abord le genre déjà présent sur la fiche (voir
    accorder_comme_la_fiche) : une fonction accordée n'est jamais remise en
    forme inclusive.
    Retourne (operations, changements) ; changements liste les modifications
    pour le rapport du journal : ("remplace", ancien, titre), ("ajoute", None,
    titre) ou ("retire", ancien, None)."""
    if not titre:
        return [], []
    valeurs = [v.get("value", "") for v in item_existant.get("metadata", {}).get(CHAMP_FONCTION, [])]
    titre = accorder_comme_la_fiche(titre, valeurs)

    if titre not in TITRES_DE_RANG:
        # Titre hors liste (ex. Vice-doyen.ne) : logique d'origine, le premier
        # titre de la fiche est remplacé s'il est différent.
        operation = operation_maj_champ(item_existant, CHAMP_FONCTION, titre)
        if not operation:
            return [], []
        changement = ("remplace", valeurs[0], titre) if valeurs else ("ajoute", None, titre)
        return [operation], [changement]

    chemin = f"/metadata/{CHAMP_FONCTION}"
    perimes = [i for i, v in enumerate(valeurs) if v in TITRES_DE_RANG and v != titre]

    operations = []
    changements = []
    if titre not in valeurs:
        if perimes:
            # Le premier titre de rang périmé est remplacé sur place (sa
            # position est gardée) ; les autres sont retirés ci-dessous.
            i = perimes.pop(0)
            operations.append({"op": "replace", "path": f"{chemin}/{i}", "value": {"value": titre}})
            changements.append(("remplace", valeurs[i], titre))
        elif valeurs:
            operations.append({"op": "add", "path": f"{chemin}/-", "value": {"value": titre}})
            changements.append(("ajoute", None, titre))
        else:
            operations.append({"op": "add", "path": chemin, "value": [{"value": titre}]})
            changements.append(("ajoute", None, titre))
    # Retraits du plus grand indice au plus petit : chaque retrait décale les
    # valeurs qui suivent, pas celles qui précèdent.
    for i in sorted(perimes, reverse=True):
        operations.append({"op": "remove", "path": f"{chemin}/{i}"})
        changements.append(("retire", valeurs[i], None))
    return operations, changements


def operations_maj_personne(item_existant, nom, prenom, statut, orcid):
    """Liste toutes les opérations JSON Patch nécessaires pour mettre à jour
    un item Person existant (seuls les champs différents génèrent une opération).
    La relation OrgUnit n'est PAS gérée ici, voir lier_orgunit. Retourne
    (operations, changements_titre), voir operations_fonction."""
    champs_a_verifier = [
        (CHAMP_NOM, nom),
        (CHAMP_PRENOM, prenom),
        (CHAMP_ORCID, orcid),
        (CHAMP_STATUT, VALEUR_STATUT_ACTIF),  # présent dans le fichier -> toujours Actif
    ]
    operations = []
    for champ, valeur in champs_a_verifier:
        if not valeur:
            continue
        operation = operation_maj_champ(item_existant, champ, valeur)
        if operation:
            operations.append(operation)
    operations_titre, changements_titre = operations_fonction(item_existant, formater_fonction(statut))
    operations += operations_titre
    # Le CodeUnite n'est plus porté par les fiches Person : on retire l'ancien.
    retrait = operation_retrait_champ(item_existant, CHAMP_CODEUNITE)
    if retrait:
        operations.append(retrait)
    return operations, changements_titre


def retirer_anciennes_unites(client, person_uuid, orgunit_uuid, relations, appliquer):
    """Retire les relations NOM_RELATION_ORGUNIT de la personne qui pointent
    vers une AUTRE OrgUnit que orgunit_uuid (prof qui a changé d'unité).
    Une relation n'est retirée que si son type ET l'item à l'autre bout sont
    connus avec certitude — dans le doute, on n'y touche pas. Retourne le
    nombre de relations retirées (ou qui le seraient, en simulation)."""
    if not RETIRER_ANCIENNES_UNITES:
        return 0
    anciennes = [rel for rel in relations
                 if rel["nom_type"] and NOM_RELATION_ORGUNIT in rel["nom_type"]
                 and rel["autre_uuid"] and rel["autre_uuid"] != orgunit_uuid]
    for rel in anciennes:
        LOG.debug(f"  ↳ retrait du lien vers l'ancienne OrgUnit {rel['autre_uuid']} (relation {rel['id']})")
        if appliquer:
            client.supprimer_relation(rel["id"])
    return len(anciennes)


def lier_orgunit(client, person_uuid, orgunit_uuid, appliquer):
    """Crée la relation Person<->OrgUnit si elle n'existe pas déjà, puis
    retire les liens vers une ancienne OrgUnit (voir retirer_anciennes_unites).
    Le nouveau lien est créé AVANT le retrait de l'ancien : la fiche n'est
    jamais sans unité. En simulation, seules des lectures sont faites.
    Retourne (statut, nb_retirees) où statut vaut 'lie' ou 'deja_lie' ;
    lève une exception en cas d'erreur."""
    relations = client.lister_relations(person_uuid)
    if any(rel["autre_uuid"] == orgunit_uuid for rel in relations):
        return "deja_lie", retirer_anciennes_unites(client, person_uuid, orgunit_uuid, relations, appliquer)

    if not appliquer:
        return "lie", retirer_anciennes_unites(client, person_uuid, orgunit_uuid, relations, appliquer)

    type_id, entite_gauche, entite_droite = client.resoudre_type_relation(NOM_RELATION_ORGUNIT)
    if entite_gauche == VALEUR_TYPE_ENTITE_ORGUNIT:
        item_gauche, item_droit = orgunit_uuid, person_uuid
    elif entite_droite == VALEUR_TYPE_ENTITE_ORGUNIT:
        item_gauche, item_droit = person_uuid, orgunit_uuid
    else:
        raise RuntimeError(f"Le type de relation '{NOM_RELATION_ORGUNIT}' ne concerne pas "
                            f"un {VALEUR_TYPE_ENTITE_ORGUNIT} (gauche={entite_gauche}, droite={entite_droite}).")

    try:
        client.creer_relation(type_id, item_gauche, item_droit)
    except Exception:
        # La création a échoué : avant de considérer ça comme une vraie
        # erreur, on revérifie si le lien existe déjà (ex: créé entre-temps,
        # ou un délai d'indexation côté serveur a empêché la première
        # vérification de le voir). Si c'est le cas -> pas une erreur, on
        # voulait ce lien et il y est déjà. Sinon -> vraie erreur, on la
        # laisse remonter telle quelle pour ne rien cacher.
        if not client.a_deja_une_relation_avec(person_uuid, orgunit_uuid):
            raise
    return "lie", retirer_anciennes_unites(client, person_uuid, orgunit_uuid, relations, appliquer)


def retirer_liens_orgunit(client, person_uuid, appliquer):
    """Retire tous les liens NOM_RELATION_ORGUNIT d'une fiche Person (seules
    les relations dont le type est connu avec certitude sont touchées).
    Retourne le nombre de liens retirés (ou qui le seraient, en simulation)."""
    liens = [rel for rel in client.lister_relations(person_uuid)
             if rel["nom_type"] and NOM_RELATION_ORGUNIT in rel["nom_type"] and rel["id"] is not None]
    for rel in liens:
        LOG.debug(f"  ↳ retrait du lien vers l'OrgUnit {rel['autre_uuid']} (relation {rel['id']})")
        if appliquer:
            client.supprimer_relation(rel["id"])
    return len(liens)


def signaler_doublons(items):
    """Avertit (sans rien modifier) si plusieurs fiches de la collection ont
    le même courriel : le script n'en crée pas, mais il peut en exister
    d'avant (saisie manuelle, ancien import). À fusionner/supprimer à la main."""
    uuids_par_courriel = {}
    for item in items:
        for valeur in item.get("metadata", {}).get(CHAMP_COURRIEL, [])[:1]:
            courriel = normaliser_courriel(valeur.get("value"))
            if courriel:
                uuids_par_courriel.setdefault(courriel, []).append(item.get("uuid"))
    doublons = {c: u for c, u in uuids_par_courriel.items() if len(u) > 1}
    if doublons:
        LOG.warning(f"⚠ {len(doublons)} courriel(s) présent(s) sur plusieurs fiches de la collection "
                     f"(doublons à fusionner à la main, détail dans le .log)")
        for courriel, uuids in sorted(doublons.items()):
            LOG.debug(f"  [DOUBLON] <{courriel}> : {', '.join(uuids)}")
    return len(doublons)


def marquer_departs(client, collection_uuid, courriels_actifs, appliquer, ignorer_seuils=False):
    """Parcourt tous les items Person de la collection et, pour ceux dont le
    courriel n'est PAS dans courriels_actifs (= absents de la liste_personnel
    actuelle) : marque CHAMP_STATUT='Inactif', retire CHAMP_CODEUNITE s'il est
    encore présent et, si RETIRER_UNITE_SI_INACTIF, retire leurs liens OrgUnit.
    La fiche elle-même n'est jamais supprimée.

    Garde-fou : si plus de SEUIL_MAX_DEPARTS_POURCENT % de la collection
    devrait passer Inactif d'un coup, rien n'est fait (fichier d'entrée
    probablement incomplet), sauf avec ignorer_seuils.

    Retourne (nb_departs, bloque, nb_erreurs, nb_liens_retires) : nb_departs =
    items nouvellement marqués Inactif (ou qui le seraient, en simulation / si bloqué)."""
    items = client.lister_items_de_la_collection(collection_uuid)
    signaler_doublons(items)
    absents = []  # (item, courriel, opération Inactif ou None, opération retrait CodeUnite ou None)
    nb_departs = 0
    for item in items:
        valeurs_courriel = item.get("metadata", {}).get(CHAMP_COURRIEL, [])
        courriel_item = normaliser_courriel(valeurs_courriel[0].get("value")) if valeurs_courriel else ""
        if courriel_item in courriels_actifs:
            continue  # présent dans la liste actuelle -> déjà traité comme Actif ailleurs

        operation = operation_maj_champ(item, CHAMP_STATUT, VALEUR_STATUT_INACTIF)
        retrait = operation_retrait_champ(item, CHAMP_CODEUNITE)
        if operation:
            nb_departs += 1
        elif not RETIRER_UNITE_SI_INACTIF and not retrait:
            continue  # déjà Inactif, rien d'autre à faire
        absents.append((item, courriel_item, operation, retrait))

    pourcentage = 100 * nb_departs / len(items) if items else 0
    if pourcentage > SEUIL_MAX_DEPARTS_POURCENT and not ignorer_seuils:
        LOG.error(f"GARDE-FOU : {nb_departs} départ(s) détecté(s) sur {len(items)} item(s) "
                   f"({pourcentage:.0f}% > {SEUIL_MAX_DEPARTS_POURCENT}%) — aucun n'est marqué Inactif. "
                   f"Vérifier le fichier d'entrée ; si ces départs sont réels, relancer avec --ignorer-seuils.")
        return nb_departs, True, 0, 0

    nb_erreurs = 0
    nb_liens_retires = 0
    for item, courriel_item, operation, retrait in absents:
        try:
            if operation:
                LOG.debug(f"[INACTIF] <{courriel_item or 'sans courriel'}> ({item.get('uuid')})")
            if retrait:
                LOG.debug(f"  ↳ retrait de {CHAMP_CODEUNITE} <{courriel_item or 'sans courriel'}>")
            operations = [op for op in (operation, retrait) if op]
            if operations and appliquer:
                client.mettre_a_jour_personne(item["uuid"], operations)
            if RETIRER_UNITE_SI_INACTIF:
                nb_liens_retires += retirer_liens_orgunit(client, item["uuid"], appliquer)
        except Exception as e:
            LOG.error(f"[ERREUR] passage Inactif de <{courriel_item}> : {e}")
            nb_erreurs += 1

    return nb_departs, False, nb_erreurs, nb_liens_retires


# =============================================================================
# SYNCHRONISATION D'UN PROFESSEUR (création ou mise à jour)
# =============================================================================

def synchroniser_professeur(client, collection_uuid, professeur, orcid, appliquer):
    """Crée ou met à jour un professeur dans DSpace, et s'assure qu'il est lié
    à son OrgUnit (relation créée séparément des métadonnées). Retourne
    (resultat, lien_echoue, orgunit_introuvable, nb_unites_retirees) où
    resultat est l'une des chaînes 'cree', 'maj', 'inchange'. Un échec de
    LIAISON OrgUnit n'interrompt
    jamais la création/mise à jour de la fiche Person elle-même ; le détail
    (créations, liaisons, avertissements) va dans le fichier .log mais pas la
    console par défaut (voir --verbose) — seule une vraie erreur sur la fiche
    Person lève une exception et s'affiche toujours."""
    nom, prenom, courriel, code_unite, statut = professeur
    item_existant = client.chercher_par_courriel(courriel)

    orgunit = client.chercher_orgunit_par_code(code_unite) if code_unite else None
    orgunit_introuvable = bool(code_unite and orgunit is None)
    if orgunit_introuvable:
        LOG.debug(f"  ⚠ Aucun OrgUnit trouvé pour le CodeUnite '{code_unite}' ({nom}, {prenom})")

    if item_existant is None:
        LOG.debug(f"[NOUVEAU] {nom}, {prenom} <{courriel}> ORCID={orcid or '—'}")
        person_uuid = None
        if appliquer:
            metadonnees = construire_metadonnees(nom, prenom, courriel, orcid, statut)
            person_uuid = client.creer_personne(collection_uuid, metadonnees, f"{nom}, {prenom}")["uuid"]
        lien_echoue = False
        if orgunit and person_uuid:
            try:
                statut_lien, _ = lier_orgunit(client, person_uuid, orgunit[0], appliquer)
                if statut_lien == "lie":
                    LOG.debug(f"  ↳ lié à l'OrgUnit '{orgunit[1]}'")
            except Exception as e:
                LOG.debug(f"  ⚠ liaison OrgUnit '{orgunit[1]}' échouée ({nom}, {prenom}) : {e}")
                lien_echoue = True
        return "cree", lien_echoue, orgunit_introuvable, 0

    operations, changements_titre = operations_maj_personne(item_existant, nom, prenom, statut, orcid)
    if operations:
        LOG.debug(f"[MISE À JOUR] {nom}, {prenom} <{courriel}> — {len(operations)} champ(s) à modifier")
        for action, ancien, nouveau in changements_titre:
            LOG.debug(f"  ↳ titre {DESCRIPTION_CHANGEMENT_TITRE[action](ancien, nouveau)}")
        if appliquer:
            client.mettre_a_jour_personne(item_existant["uuid"], operations)
        # Compté seulement si le PATCH a réussi (ou en simulation) : une erreur
        # lève une exception avant d'arriver ici.
        for changement in changements_titre:
            RAPPORT_TITRES[changement] = RAPPORT_TITRES.get(changement, 0) + 1

    resultat = "maj" if operations else "inchange"

    lien_echoue = False
    nb_retirees = 0
    if orgunit:
        try:
            statut_lien, nb_retirees = lier_orgunit(client, item_existant["uuid"], orgunit[0], appliquer)
            if statut_lien == "lie":
                LOG.debug(f"  ↳ lié à l'OrgUnit '{orgunit[1]}' ({nom}, {prenom})")
            if statut_lien == "lie" or nb_retirees:
                resultat = "maj"  # une relation a changé, même si aucune métadonnée n'a changé
        except Exception as e:
            LOG.debug(f"  ⚠ liaison OrgUnit '{orgunit[1]}' échouée ({nom}, {prenom}) : {e}")
            lien_echoue = True

    return resultat, lien_echoue, orgunit_introuvable, nb_retirees


# =============================================================================
# POINT D'ENTRÉE
# =============================================================================

def analyser_arguments():
    parser = argparse.ArgumentParser(
        description="Synchronise les professeurs extraits avec un dépôt DSpace 7 (crée/met à jour "
                     "les items Person par correspondance de courriel)."
    )
    parser.add_argument("fichier_txt", nargs="?",
                         help="Fichier Synchro (.txt à largeur fixe), dossier ou motif avec * (le plus "
                              "récent est choisi). Défaut : FICHIER_PERSONNEL du .env")
    parser.add_argument("--excel", metavar="FICHIER.xlsx",
                         help="Fichier Excel contenant les ORCID (colonnes 'Courriel' et 'ORCID'), dossier "
                              "ou motif avec * (le plus récent est choisi). Défaut : FICHIER_ORCID du .env")
    parser.add_argument("--base-url", help="URL de base de l'API REST DSpace (défaut : DSPACE_BASE_URL du .env)")
    parser.add_argument("--user", help="Utilisateur admin DSpace (défaut : DSPACE_USER du .env)")
    parser.add_argument("--password", help="Mot de passe admin DSpace (défaut : DSPACE_PASSWORD du .env)")
    parser.add_argument("--community", default=COMMUNAUTE_PAR_DEFAUT,
                         help="UUID de la communauté où chercher/créer la collection Person")
    parser.add_argument("--collection", default=COLLECTION_PAR_DEFAUT,
                         help="UUID de la collection cible, défaut : DSPACE_COLLECTION du .env (évite la résolution "
                                              "automatique via --community)")
    parser.add_argument("--apply", action="store_true",
                         help="Applique réellement les changements (sinon, mode simulation)")
    parser.add_argument("--limit", type=int, metavar="N",
                         help="Ne traite que les N premiers professeurs trouvés (utile pour tester) ; "
                              "l'étape de marquage des départs est alors sautée")
    parser.add_argument("--ignorer-seuils", action="store_true",
                         help=f"Désactive les garde-fous (min. {MIN_PROFESSEURS_ATTENDUS} profs dans le "
                              f"fichier, max. {SEUIL_MAX_CREATIONS} créations, max. "
                              f"{SEUIL_MAX_DEPARTS_POURCENT}%% de départs) — ex. premier chargement complet")
    parser.add_argument("--log-file", metavar="FICHIER.log",
                         help="Chemin du fichier de journal (par défaut : horodaté, dans logs/)")
    parser.add_argument("--verbose", action="store_true",
                         help="Affiche le détail ligne par ligne dans la console (par défaut, "
                              "seul le fichier .log le garde ; la console reste compacte)")
    args = parser.parse_args()

    # Paramètres de connexion venus ni de la ligne de commande ni du .env : le
    # script retombe sur les valeurs codées en dur (refusé en --apply, voir executer).
    args.connexion_par_defaut = [variable for option, variable in CONNEXION_OBLIGATOIRE.items()
                                 if getattr(args, option) is None and variable not in os.environ]
    args.base_url = args.base_url or BASE_URL_PAR_DEFAUT
    args.user = args.user or UTILISATEUR_PAR_DEFAUT
    args.password = args.password or MOT_DE_PASSE_PAR_DEFAUT

    # Fichiers absents de la commande : ceux du .env, relatifs au dossier du script.
    args.fichier_txt = args.fichier_txt or os.path.join(DOSSIER_SCRIPT, FICHIER_PERSONNEL_PAR_DEFAUT)
    args.excel = args.excel or os.path.join(DOSSIER_SCRIPT, FICHIER_ORCID_PAR_DEFAUT)
    return args


def acquerir_verrou(chemin):
    """Pose un verrou exclusif au niveau du système d'exploitation sur
    'chemin' et retourne le fichier ouvert (à garder ouvert pendant tout le
    run), ou None si une autre synchronisation le tient déjà. Le système
    libère ce verrou tout seul si le processus meurt (plantage, kill) : pas
    de verrou orphelin à nettoyer à la main."""
    f = open(chemin, "a+")
    try:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        f.close()
        return None
    return f


def date_du_fichier(chemin):
    """Date d'un fichier d'entrée : celle écrite dans son nom (AAAAMMJJ, ex.
    synchro_PERSONNEL_20261001.txt) si présente, sinon sa date de modification."""
    m = re.search(r"(\d{8})", os.path.basename(chemin))
    if m:
        try:
            return datetime.strptime(m.group(1), "%Y%m%d")
        except ValueError:
            pass
    return datetime.fromtimestamp(os.path.getmtime(chemin))


def resoudre_fichier_entree(chemin, motif):
    """Retourne 'chemin' tel quel si c'est un fichier ; si c'est un motif avec
    * (ou un dossier, où l'on cherche 'motif'), retourne le fichier
    correspondant le plus récent."""
    if os.path.isdir(chemin):
        chemin = os.path.join(chemin, motif)
    elif not glob.has_magic(chemin):
        return chemin
    candidats = [f for f in glob.glob(chemin) if os.path.isfile(f)]
    if not candidats:
        raise FileNotFoundError(f"aucun fichier ne correspond à '{chemin}'")
    return max(candidats, key=date_du_fichier)


def afficher_rapport_titres(appliquer):
    """Résume les changements de titre (CHAMP_FONCTION) du run, regroupés par
    changement, du plus fréquent au plus rare. Le détail par prof est dans le .log."""
    if not RAPPORT_TITRES:
        return
    total = {action: sum(n for (a, _, _), n in RAPPORT_TITRES.items() if a == action)
             for action in DESCRIPTION_CHANGEMENT_TITRE}
    verbe = "" if appliquer else " (à faire)"
    LOG.info(f"  Titres ({CHAMP_FONCTION}){verbe} : {total['remplace']} remplacé(s), "
              f"{total['ajoute']} ajouté(s), {total['retire']} titre(s) de rang périmé(s) retiré(s)")
    for (action, ancien, nouveau), n in sorted(RAPPORT_TITRES.items(), key=lambda e: -e[1]):
        LOG.info(f"    {n:>4} × {DESCRIPTION_CHANGEMENT_TITRE[action](ancien, nouveau)}")


def executer(args):
    """Déroule toute la synchronisation et retourne un code de sortie
    (CODE_SORTIE_*)."""
    if args.apply and args.connexion_par_defaut:
        LOG.error(f"Mode --apply refusé : {', '.join(args.connexion_par_defaut)} absent(s) du .env "
                   f"et de la ligne de commande (les valeurs de secours codées en dur ne sont "
                   f"jamais utilisées pour écrire). Vérifier que {os.path.join(DOSSIER_SCRIPT, '.env')} "
                   f"existe et que python-dotenv est installé.")
        return CODE_SORTIE_ERREUR_FATALE

    args.fichier_txt = resoudre_fichier_entree(args.fichier_txt, MOTIF_FICHIER_PERSONNEL)
    args.excel = resoudre_fichier_entree(args.excel, MOTIF_FICHIER_ORCID)
    LOG.info(f"Fichiers : {args.fichier_txt} | {args.excel}")

    lignes = lire_lignes(args.fichier_txt)
    professeurs_bruts = filtrer_professeurs(lignes)
    professeurs = [extraire_infos(ligne) + [statut] for ligne, statut in professeurs_bruts]
    orcid_par_courriel = charger_orcid_depuis_excel(args.excel)

    # Vérifié sur le fichier complet (avant --limit) : un fichier vide ou tronqué
    # ferait sinon passer presque toute la collection Inactif.
    if len(professeurs) < MIN_PROFESSEURS_ATTENDUS and not args.ignorer_seuils:
        LOG.error(f"GARDE-FOU : seulement {len(professeurs)} professeur(s) trouvé(s) dans "
                   f"'{args.fichier_txt}' (minimum attendu : {MIN_PROFESSEURS_ATTENDUS}) — fichier "
                   f"probablement vide, tronqué ou au mauvais format. Rien n'a été fait. "
                   f"Relancer avec --ignorer-seuils si c'est voulu.")
        return CODE_SORTIE_ERREUR_FATALE

    if args.limit is not None:
        professeurs = professeurs[:args.limit]

    total = len(professeurs)

    client = DSpaceClient(args.base_url)
    try:
        client.se_connecter(args.user, args.password)
    except Exception as e:
        LOG.error(f"Erreur de connexion à DSpace : {e}")
        return CODE_SORTIE_ERREUR_FATALE

    try:
        collection_uuid = args.collection or client.resoudre_collection(args.community)
    except Exception as e:
        LOG.error(f"Erreur lors de la résolution de la collection : {e}")
        return CODE_SORTIE_ERREUR_FATALE

    try:
        type_id, gauche, droite = client.resoudre_type_relation(NOM_RELATION_ORGUNIT)
        LOG.debug(f"Type de relation '{NOM_RELATION_ORGUNIT}' résolu : id={type_id}, "
                   f"gauche={gauche}, droite={droite}")
    except Exception as e:
        LOG.warning(f"Impossible de résoudre le type de relation '{NOM_RELATION_ORGUNIT}' : {e}")

    mode = "APPLICATION RÉELLE" if args.apply else "SIMULATION"
    limite = f", limité à {args.limit}" if args.limit is not None else ""
    LOG.info(f"{total} professeur(s){limite} | collection {collection_uuid} | mode {mode}\n")

    compteurs = {"cree": 0, "maj": 0, "inchange": 0, "erreur": 0, "liens_echoues": 0,
                 "orgunit_introuvable": 0, "unites_retirees": 0}
    heure_depart = time.time()
    arret_creations = False
    arret_erreurs = False
    erreurs_consecutives = 0

    for i, professeur in enumerate(professeurs, start=1):
        courriel = professeur[2]
        orcids = orcid_par_courriel.get(normaliser_courriel(courriel), [])
        orcid = orcids[0] if orcids else ""

        try:
            resultat, lien_echoue, orgunit_introuvable, nb_retirees = synchroniser_professeur(
                client, collection_uuid, professeur, orcid, args.apply
            )
            compteurs[resultat] += 1
            compteurs["unites_retirees"] += nb_retirees
            if lien_echoue:
                compteurs["liens_echoues"] += 1
            if orgunit_introuvable:
                compteurs["orgunit_introuvable"] += 1
            erreurs_consecutives = 0
        except Exception as e:
            LOG.error(f"[ERREUR] {courriel} : {e}")
            compteurs["erreur"] += 1
            erreurs_consecutives += 1

        if i % INTERVALLE_PROGRES == 0 or i == total:
            ecoule = time.time() - heure_depart
            rythme = i / ecoule if ecoule > 0 else 0
            restant = (total - i) / rythme if rythme > 0 else 0
            LOG.info(f"{i}/{total} ({100 * i / total:.0f}%) — "
                      f"{compteurs['cree']}c {compteurs['maj']}m {compteurs['inchange']}i "
                      f"{compteurs['erreur']}e — ~{restant / 60:.0f} min restantes")

        # Beaucoup de créations d'un coup = profs existants introuvables par la
        # recherche (index Discovery vide ou en reconstruction) -> on arrête avant
        # de créer des centaines de doublons.
        if args.apply and not args.ignorer_seuils and compteurs["cree"] >= SEUIL_MAX_CREATIONS:
            LOG.error(f"GARDE-FOU : {compteurs['cree']} création(s) atteintes (maximum "
                       f"{SEUIL_MAX_CREATIONS} par run) — synchronisation arrêtée après {i}/{total} "
                       f"prof(s). Vérifier que l'index de recherche DSpace est complet ; pour un "
                       f"premier chargement, relancer avec --ignorer-seuils.")
            arret_creations = True
            break

        if erreurs_consecutives >= MAX_ERREURS_CONSECUTIVES:
            LOG.error(f"ARRÊT : {erreurs_consecutives} erreurs d'affilée — DSpace semble indisponible. "
                       f"Synchronisation abandonnée après {i}/{total} prof(s) (le run suivant "
                       f"reprendra là où il faut, rien n'est perdu). Dernière erreur ci-dessus.")
            arret_erreurs = True
            break

    nb_departs, departs_bloques, erreurs_departs, departs_echoues, liens_inactifs = 0, False, 0, False, 0
    if arret_creations or arret_erreurs:
        LOG.warning("Marquage des départs sauté (synchronisation interrompue avant la fin).")
    elif args.limit is not None:
        LOG.info("Marquage des départs sauté (--limit : la liste traitée est incomplète).")
    else:
        courriels_actifs = {normaliser_courriel(p[2]) for p in professeurs}
        try:
            nb_departs, departs_bloques, erreurs_departs, liens_inactifs = marquer_departs(
                client, collection_uuid, courriels_actifs, args.apply, args.ignorer_seuils
            )
        except Exception as e:
            LOG.error(f"Impossible de vérifier les départs : {e}")
            departs_echoues = True

    LOG.info(f"\nRésumé : {compteurs['cree']} créé(s), {compteurs['maj']} mis à jour, "
              f"{compteurs['inchange']} inchangé(s), {compteurs['erreur']} erreur(s)")
    if nb_departs and not departs_bloques:
        verbe = "marqué(s)" if args.apply else "à marquer"
        LOG.info(f"  {nb_departs} prof(s) absent(s) de la liste_personnel {verbe} Inactif "
                  f"(présents dans DSpace mais plus dans le fichier)")
    if liens_inactifs:
        verbe = "retiré(s)" if args.apply else "à retirer"
        LOG.info(f"  {liens_inactifs} lien(s) OrgUnit {verbe} sur des fiches Inactif")
    if erreurs_departs:
        LOG.info(f"  {erreurs_departs} erreur(s) lors du marquage Inactif")
    if compteurs["liens_echoues"]:
        LOG.info(f"  {compteurs['liens_echoues']} liaison(s) OrgUnit échouée(s) (probablement déjà liées)")
    if compteurs["unites_retirees"]:
        verbe = "retiré(s)" if args.apply else "à retirer"
        LOG.info(f"  {compteurs['unites_retirees']} lien(s) vers une ancienne OrgUnit {verbe} (changement d'unité)")
    if compteurs["orgunit_introuvable"]:
        codes = sorted(code for code, trouve in client._cache_orgunits.items() if trouve is None)
        LOG.info(f"  {compteurs['orgunit_introuvable']} prof(s) non relié(s) à une unité : aucune OrgUnit "
                  f"dans DSpace pour {len(codes)} CodeUnite ({', '.join(codes)})")
    afficher_rapport_titres(args.apply)
    if not args.apply:
        if compteurs["cree"] >= SEUIL_MAX_CREATIONS and not args.ignorer_seuils:
            LOG.warning(f"  ⚠ {compteurs['cree']} création(s) prévue(s) : en mode --apply, le garde-fou "
                         f"arrêterait le run à {SEUIL_MAX_CREATIONS} (voir --ignorer-seuils).")
        LOG.info("Mode simulation : rien n'a été écrit dans DSpace. Relance avec --apply pour appliquer.")

    if (compteurs["erreur"] or erreurs_departs or departs_echoues
            or departs_bloques or arret_creations):
        if arret_erreurs:
            return CODE_SORTIE_ERREUR_FATALE
        return CODE_SORTIE_ERREURS_PARTIELLES
    return CODE_SORTIE_OK


def main():
    args = analyser_arguments()

    chemin_log = args.log_file or os.path.join(DOSSIER_LOGS, f"synchro_profs_papyrus_{datetime.now():%Y%m%d_%H%M%S}.log")
    configurer_journalisation(chemin_log, verbose=args.verbose)

    verrou = None
    if args.apply:
        verrou = acquerir_verrou(FICHIER_VERROU)
        if verrou is None:
            LOG.error(f"Une autre synchronisation est déjà en cours (verrou : {FICHIER_VERROU}) — "
                       f"abandon pour éviter des doublons.")
            sys.exit(CODE_SORTIE_DEJA_EN_COURS)

    try:
        code = executer(args)
    except Exception:
        # Toute erreur imprévue (fichier introuvable, Excel illisible...) est
        # écrite dans le .log avec sa trace, pas seulement à l'écran.
        LOG.exception("Erreur inattendue — synchronisation interrompue :")
        code = CODE_SORTIE_ERREUR_FATALE
    finally:
        if verrou:
            verrou.close()

    if code != CODE_SORTIE_OK:
        LOG.info(f"Code de sortie : {code} (détails dans {chemin_log})")
    sys.exit(code)


if __name__ == "__main__":
    main()
