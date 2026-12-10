#!/usr/bin/env python3
"""
Normalise la fonction des fiches Person de Papyrus (DSpace 9+), d'après le
tableau des fonctions Synchro :
  - person.jobTitle          : fonction complète, accordée selon le sexe ;
  - UdeM.FonctionNormalisee  : rang court, non accordé (pour filtrer).
Exemple : « Professeur.e agrégé.e (Plein temps géographique sous contrat) »
  -> jobTitle « Professeure agrégée (Plein temps géographique sous contrat) » (F)
     ou « Professeur agrégé (Plein temps géographique sous contrat) » (M) ;
  -> FonctionNormalisee « Professeur.e agrégé.e ».

Forme de la fonction dans person.jobTitle, par ordre de priorité :
  1. fichier manuel (courriel;sexe) : F, M, ou X pour garder la forme inclusive ;
  2. fonction déjà accordée sur la fiche : c'est un choix, jamais écrasé ;
  3. sexe SADVR (cache local, puis API) ;
  4. inconnue : person.jobTitle n'est pas touché (FonctionNormalisee, oui).
Une fiche Inactif n'est traitée que si la forme est connue.

Sexe SADVR : la liste /id/individu (téléchargée une fois, copie gardée dans
data/) donne l'idsadvr par courriel, puis /info/individu donne le sexe.
Chaque réponse est gardée dans le cache : SADVR n'est interrogé qu'une fois
par personne, et le script fonctionne encore quand SADVR ne répond plus.

À lancer après synchro_profs_papyrus.py : celle-ci réécrit person.jobTitle en
forme inclusive, ce script la remplace par la forme accordée.

Usage:
    python fonctions_normalisees_papyrus.py                      # simulation
    python fonctions_normalisees_papyrus.py --apply --limit 5    # essai réel sur 5 fiches
    python fonctions_normalisees_papyrus.py --apply
    python fonctions_normalisees_papyrus.py --rafraichir-sadvr   # retélécharge la liste SADVR

Réutilise la connexion DSpace, le .env, le journal et le verrou de
synchro_profs_papyrus.py.
"""

import argparse
import csv
import glob
import json
import os
import sys
import time
import unicodedata
from collections import Counter
from datetime import datetime

import requests

from synchro_profs_papyrus import (
    BASE_URL_PAR_DEFAUT,
    CHAMP_COURRIEL,
    CHAMP_FONCTION,
    CHAMP_NOM,
    CHAMP_PRENOM,
    CHAMP_STATUT,
    CODE_SORTIE_DEJA_EN_COURS,
    CODE_SORTIE_ERREUR_FATALE,
    CODE_SORTIE_ERREURS_PARTIELLES,
    CODE_SORTIE_OK,
    COLLECTION_PAR_DEFAUT,
    COMMUNAUTE_PAR_DEFAUT,
    CONNEXION_OBLIGATOIRE,
    CORRESPONDANCE_FONCTIONS,
    DELAI_BACKOFF_SECONDES,
    DOSSIER_LOGS,
    DOSSIER_SCRIPT,
    FICHIER_VERROU,
    INTERVALLE_PROGRES,
    LOG,
    MAX_ERREURS_CONSECUTIVES,
    MOT_DE_PASSE_PAR_DEFAUT,
    NB_TENTATIVES_MAX,
    UTILISATEUR_PAR_DEFAUT,
    VALEUR_STATUT_INACTIF,
    DSpaceClient,
    acquerir_verrou,
    configurer_journalisation,
)
from enrichir_orcid_papyrus import champ_existe
# Importé après synchro_profs_papyrus, qui ajoute outils/ au chemin des modules.
from extraire_professeurs import CSV_ENCODAGE, CSV_SEPARATEUR, normaliser_courriel

# =============================================================================
# CONFIGURATION
# =============================================================================

CHAMP_FONCTION_NORMALISEE = "UdeM.FonctionNormalisee"

# --- Fichiers du sexe (données personnelles : dans data/, exclu de Git) ---
FICHIER_CACHE_SEXE = os.path.join(
    DOSSIER_SCRIPT, os.environ.get("FICHIER_CACHE_SEXE") or os.path.join("data", "sadvr_sexe.csv"))
FICHIER_SEXE_MANUEL = os.path.join(
    DOSSIER_SCRIPT, os.environ.get("FICHIER_SEXE_MANUEL") or os.path.join("data", "sexe_manuel.csv"))
MOTIF_COPIE_LISTE = os.path.join(os.path.dirname(FICHIER_CACHE_SEXE), "sadvr_individus_*.json")
COLONNES_CACHE = ["courriel", "idsadvr", "sexe", "date"]

# --- API SADVR (adresses dans le .env ; absentes : seul le cache sert) ---
URL_SADVR_LISTE = os.environ.get("SADVR_URL_LISTE") or None
URL_SADVR_INFO = os.environ.get("SADVR_URL_INFO") or None
# Le serveur coupe parfois la connexion après le dernier octet de la liste :
# on vérifie donc le contenu reçu (JSON lisible, assez d'entrées).
MIN_INDIVIDUS_SADVR = 5000
TIMEOUT_SADVR = (10, 300)
DELAI_ENTRE_APPELS_SADVR = 0.2
# Au-delà, SADVR est considéré hors service pour le reste du run.
MAX_ERREURS_SADVR_CONSECUTIVES = 10

# =============================================================================
# TABLES DES FONCTIONS (tableau des fonctions Synchro)
# Clé : la fonction en forme inclusive, telle que la synchro l'écrit dans
# person.jobTitle (valeurs de CORRESPONDANCE_FONCTIONS), ou telle qu'elle est
# saisie à la main pour une fonction hors Synchro. Une fonction absente d'une
# table n'est pas traitée et figure dans le rapport de fin de journal.
# =============================================================================

# Colonne « affichage person.jobTitle » : fonction -> (féminin, masculin).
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

# Colonne « filtre UdeM.FonctionNormalisee » : fonction -> rang court non accordé.
FONCTIONS_NORMALISEES = {
    "Professeur.e agrégé.e (Plein temps géographique sous contrat)": "Professeur.e agrégé.e",
    "Professeur.e titulaire (Plein temps géographique sous contrat)": "Professeur.e titulaire",
    "Professeur.e sous octroi titulaire": "Professeur.e titulaire",
    "Professeur.e associé.e": "Professeur.e associé.e",
    "Professeur.e de formation pratique titulaire": "Professeur.e titulaire",
    "Professeur.e sous octroi adjoint.e": "Professeur.e adjoint.e",
    "Professeur.e adjoint.e": "Professeur.e adjoint.e",
    "Professeur.e agrégé.e": "Professeur.e agrégé.e",
    "Professeur.e de formation pratique agrégé.e": "Professeur.e agrégé.e",
    "Professeur.e sous octroi agrégé.e": "Professeur.e agrégé.e",
    "Professeur.e titulaire": "Professeur.e titulaire",
    "Professeur.e / chercheur.e adjoint.e": "Professeur.e adjoint.e",
    "Professeur.e / chercheur.e agrégé.e": "Professeur.e agrégé.e",
    "Professeur.e / chercheur.e titulaire": "Professeur.e titulaire",
    # Hors Synchro (saisies à la main)
    "Professeur.e": "Professeur.e",
}

SEXES = ("F", "M")  # ordre des paires de FORMES_ACCORDEES
# Valeur du fichier manuel qui garde la forme inclusive (ex. personne non
# binaire) : ce choix ne peut pas se lire sur la fiche, la synchro y écrit
# aussi la forme inclusive.
INCLUSIVE = "X"

# =============================================================================
# LIBELLÉS DU RAPPORT
# =============================================================================

MOTIFS_SEXE_INCONNU = {
    "sans_courriel": "fiche sans courriel",
    "hors_sadvr": "courriel absent de la liste SADVR",
    "courriel_ambigu": "courriel porté par plusieurs personnes dans SADVR",
    "sans_sexe": "SADVR ne donne pas de sexe",
    "non_verifie": "SADVR n'a pas répondu (sera réessayé au prochain run)",
    "liste_indisponible": "liste SADVR indisponible",
    "sadvr_non_configure": "SADVR_URL_INFO absent du .env (SADVR non interrogé)",
}

CATEGORIES_RAPPORT_FONCTIONS = {
    "inconnue": "absentes des listes de normalisation et d'accord (inconnues de la Synchro, "
                "ex. saisies à la main) — ni normalisées ni accordées",
    "sans_normalisation": "connues de la Synchro mais absentes de FONCTIONS_NORMALISEES "
                          f"(pas de valeur dans {CHAMP_FONCTION_NORMALISEE})",
    "sans_accord": "connues de la Synchro mais absentes de FORMES_ACCORDEES "
                   "(gardées telles quelles dans person.jobTitle)",
}
NB_EXEMPLES_RAPPORT = 3  # courriels donnés en exemple par fonction (dans le .log)


# =============================================================================
# OUTILS
# =============================================================================

def nettoyer(texte):
    """NFC et espaces simples : une saisie copiée d'Excel doit correspondre."""
    return " ".join(unicodedata.normalize("NFC", texte or "").split())


def cle_titre(texte):
    return nettoyer(texte).casefold()


def sans_doublon(valeurs):
    return list(dict.fromkeys(valeurs))


def valeurs_du_champ(item, champ):
    return [v.get("value", "") for v in item.get("metadata", {}).get(champ, [])]


def decrire_fiche(item):
    nom = " ".join(valeurs_du_champ(item, CHAMP_NOM))
    prenom = " ".join(valeurs_du_champ(item, CHAMP_PRENOM))
    courriel = ", ".join(valeurs_du_champ(item, CHAMP_COURRIEL)) or "sans courriel"
    return f"{nom}, {prenom} <{courriel}> ({item.get('uuid')})"


# =============================================================================
# FONCTIONS : RECONNAISSANCE, ACCORD, NORMALISATION
# =============================================================================

def indexer_titres():
    """Toute forme connue d'une fonction -> sa forme inclusive : inclusive,
    brute de la Synchro (aussi avec « (e) » -> « .e »), féminine, masculine.
    Les fonctions hors Synchro des tables sont reconnues aussi."""
    index = {}
    for brut, inclusive in CORRESPONDANCE_FONCTIONS.items():
        for forme in (inclusive, *FORMES_ACCORDEES.get(inclusive, ()), brut, brut.replace("(e)", ".e")):
            index.setdefault(cle_titre(forme), inclusive)
    for inclusive in (*FORMES_ACCORDEES, *FONCTIONS_NORMALISEES):
        for forme in (inclusive, *FORMES_ACCORDEES.get(inclusive, ())):
            index.setdefault(cle_titre(forme), inclusive)
    return index


# Formes accordées -> sexe. « Professeur associé » en est exclu : c'est aussi
# un titre brut de la Synchro (ancienne valeur commune aux deux sexes).
_FORMES_ACCORDEES_PAR_CLE = {
    cle_titre(forme): sexe
    for paire in FORMES_ACCORDEES.values() for sexe, forme in zip(SEXES, paire)
    if cle_titre(forme) not in {cle_titre(brut) for brut in CORRESPONDANCE_FONCTIONS}
}


def est_accordee(titre):
    return cle_titre(titre) in _FORMES_ACCORDEES_PAR_CLE


def forme_choisie(titres):
    """'F' ou 'M' si person.jobTitle porte déjà une fonction accordée, sinon ''."""
    for titre in titres:
        if est_accordee(titre):
            return _FORMES_ACCORDEES_PAR_CLE[cle_titre(titre)]
    return ""


def titres_a_jour(titres, index):
    """Titres de person.jobTitle sans les fonctions accordées périmées.
    La synchro ne reconnaît pas la forme accordée : après une promotion, la
    fiche porte « Professeur agrégé » (ancien) et « Professeur.e titulaire »
    (écrit par la synchro). Une fonction accordée est donc retirée quand la
    synchro a écrit une autre fonction sur la fiche."""
    titres = [t for t in map(nettoyer, titres) if t]
    de_la_synchro = {index[cle_titre(t)] for t in titres
                     if index.get(cle_titre(t)) in FORMES_ACCORDEES and not est_accordee(t)}
    if not de_la_synchro:
        return titres
    return [t for t in titres if not (est_accordee(t) and index[cle_titre(t)] not in de_la_synchro)]


def accorder(inclusive, forme):
    """Fonction inclusive -> forme 'F' ou 'M' (inchangée pour INCLUSIVE)."""
    return FORMES_ACCORDEES[inclusive][SEXES.index(forme)] if forme in SEXES else inclusive


def titres_accordes(titres, forme, index):
    """Valeurs de person.jobTitle : les fonctions de FORMES_ACCORDEES prennent
    la forme voulue, les autres titres sont gardés tels quels, à leur place."""
    nouveaux = []
    for titre in titres:
        inclusive = index.get(cle_titre(titre))
        nouveaux.append(accorder(inclusive, forme) if inclusive in FORMES_ACCORDEES else titre)
    return sans_doublon(nouveaux)


def rangs_de_la_fiche(titres, index):
    """Valeurs de UdeM.FonctionNormalisee : rangs courts non accordés."""
    rangs = [FONCTIONS_NORMALISEES.get(index.get(cle_titre(titre))) for titre in titres]
    return sans_doublon(filter(None, rangs))


# =============================================================================
# SEXE : FICHIER MANUEL, CACHE LOCAL ET API SADVR
# =============================================================================

def lire_csv_sexe(chemin):
    """courriel -> ligne (dict) d'un CSV courriel;...;sexe ({} si absent)."""
    if not os.path.isfile(chemin):
        return {}
    with open(chemin, newline="", encoding=CSV_ENCODAGE) as f:
        lignes = csv.DictReader(f, delimiter=CSV_SEPARATEUR)
        lignes.fieldnames = [(n or "").strip().lower() for n in (lignes.fieldnames or [])]
        if not {"courriel", "sexe"} <= set(lignes.fieldnames):
            raise RuntimeError(f"{chemin} : colonnes « courriel » et « sexe » attendues "
                               f"(séparateur « {CSV_SEPARATEUR} »), trouvé {lignes.fieldnames}")
        return {normaliser_courriel(l["courriel"]): l for l in lignes if (l.get("courriel") or "").strip()}


def lire_sexe_manuel(chemin):
    """courriel -> 'F', 'M' ou INCLUSIVE. Une autre valeur est signalée et ignorée."""
    manuel = {}
    for courriel, ligne in lire_csv_sexe(chemin).items():
        valeur = (ligne.get("sexe") or "").strip().upper()
        if valeur in (*SEXES, INCLUSIVE):
            manuel[courriel] = valeur
        else:
            LOG.warning(f"⚠ {chemin} : sexe invalide pour {courriel} (F, M ou {INCLUSIVE} attendu) — ignoré")
    return manuel


def verifier_cache_modifiable():
    """Lève PermissionError si le cache ne peut pas être écrit (sous Windows,
    le plus souvent parce qu'il est ouvert dans Excel)."""
    if os.path.isfile(FICHIER_CACHE_SEXE):
        with open(FICHIER_CACHE_SEXE, "a", encoding=CSV_ENCODAGE):
            pass


def normaliser_sexe(valeur):
    valeur = (valeur or "").strip().upper()
    return valeur if valeur in SEXES else ""


class SexesSADVR:
    """Forme du fichier manuel, et sexe SADVR (cache local, puis API ; chaque
    réponse de l'API est ajoutée au cache)."""

    def __init__(self, chemin_manuel, rafraichir):
        self.rafraichir = rafraichir
        self.session = requests.Session()
        self.session.headers["Accept"] = "application/json"
        self.manuel = lire_sexe_manuel(chemin_manuel)
        if self.manuel:
            LOG.info(f"Fichier manuel : {chemin_manuel} ({len(self.manuel)} personne(s))")
        self.cache = lire_csv_sexe(FICHIER_CACHE_SEXE)
        if not (URL_SADVR_LISTE and URL_SADVR_INFO):
            LOG.warning("⚠ SADVR_URL_LISTE / SADVR_URL_INFO absents du .env : SADVR ne sera pas "
                        "interrogé, seuls le cache et le fichier manuel donnent le sexe.")
        self.idsadvr = None  # courriel -> idsadvr (None : courriel en double), chargé au besoin
        self.liste_chargee = False
        self.sadvr_hors_service = False
        self._erreurs_consecutives = 0
        self._dernier_appel = 0.0
        self.nb_appels = 0

    def forme_manuelle(self, courriels):
        """'F', 'M' ou INCLUSIVE si un des courriels est dans le fichier manuel, sinon ''."""
        for courriel in map(normaliser_courriel, courriels):
            if courriel in self.manuel:
                return self.manuel[courriel]
        return ""

    def sexe(self, courriels):
        """(sexe, 'sadvr') d'après le cache ou l'API, sinon ('', motif de MOTIFS_SEXE_INCONNU)."""
        courriels = [c for c in map(normaliser_courriel, courriels) if c]
        if not courriels:
            return "", "sans_courriel"
        motif = None
        for courriel in courriels:
            ligne = self.cache.get(courriel)
            # --rafraichir-sadvr : on redemande ceux pour qui SADVR n'avait pas de sexe.
            if ligne is not None and (normaliser_sexe(ligne.get("sexe")) or not self.rafraichir):
                sexe = normaliser_sexe(ligne.get("sexe"))
                if sexe:
                    return sexe, "sadvr"
                motif = motif or "sans_sexe"
                continue
            sexe, motif_courriel = self._interroger_sadvr(courriel)
            if sexe:
                return sexe, "sadvr"
            motif = motif or motif_courriel
        return "", motif

    # --- API SADVR ---

    def _interroger_sadvr(self, courriel):
        """(sexe, None) ou ('', motif) pour un courriel absent du cache."""
        if not self.liste_chargee:
            self._charger_liste()
        if self.idsadvr is None:
            return "", "liste_indisponible"
        if courriel not in self.idsadvr:
            return "", "hors_sadvr"
        idsadvr = self.idsadvr[courriel]
        if idsadvr is None:
            return "", "courriel_ambigu"
        if not URL_SADVR_INFO:
            return "", "sadvr_non_configure"
        if self.sadvr_hors_service:
            return "", "non_verifie"
        try:
            sexe = self._lire_sexe(idsadvr)
            self._erreurs_consecutives = 0
        except Exception as e:
            LOG.warning(f"⚠ SADVR /info/individu échoué pour {idsadvr} ({courriel}) : {e}")
            self._erreurs_consecutives += 1
            if self._erreurs_consecutives >= MAX_ERREURS_SADVR_CONSECUTIVES:
                self.sadvr_hors_service = True
                LOG.error(f"SADVR ne répond plus ({self._erreurs_consecutives} erreurs d'affilée) : "
                          f"plus d'appel pour ce run, seul le cache sert.")
            return "", "non_verifie"
        self._ajouter_au_cache(courriel, idsadvr, sexe)
        LOG.debug(f"[SADVR] {courriel} -> {idsadvr} : sexe {sexe or 'non donné'}")
        return (sexe, None) if sexe else ("", "sans_sexe")

    def _charger_liste(self):
        """Index courriel -> idsadvr, depuis la copie locale la plus récente de
        la liste, ou téléchargée (pas de copie, ou --rafraichir-sadvr). Si le
        téléchargement échoue, la copie locale sert quand même."""
        self.liste_chargee = True
        copies = sorted(glob.glob(MOTIF_COPIE_LISTE))
        copie = copies[-1] if copies else None
        entrees = None
        if self.rafraichir or not copie:
            if URL_SADVR_LISTE:
                entrees = self._telecharger_liste()
            else:
                LOG.warning("⚠ SADVR_URL_LISTE absent du .env : la liste SADVR n'est pas téléchargée.")
            if entrees is None and copie:
                LOG.warning(f"⚠ Liste SADVR indisponible — utilisation de la copie locale {copie}")
        if entrees is None and copie:
            with open(copie, encoding="utf-8") as f:
                entrees = json.load(f).get("data") or []
            LOG.info(f"Liste SADVR : copie locale {copie} ({len(entrees)} personne(s))")
        if entrees is None:
            LOG.warning("⚠ Aucune liste SADVR (ni en ligne ni en copie locale) : seuls le cache "
                        "et le fichier manuel donnent le sexe.")
            return

        self.idsadvr = {}
        doublons = set()
        for entree in entrees:
            courriel = normaliser_courriel(entree.get("courriel") or "")
            idsadvr = (entree.get("idsadvr") or "").strip()
            if not courriel or not idsadvr:
                continue
            if self.idsadvr.get(courriel, idsadvr) != idsadvr:
                doublons.add(courriel)
            self.idsadvr[courriel] = idsadvr
        for courriel in doublons:
            self.idsadvr[courriel] = None
            LOG.debug(f"[SADVR] courriel porté par plusieurs personnes, ignoré : {courriel}")

    def _telecharger_liste(self):
        """Entrées de la liste SADVR (copie gardée dans data/), ou None après
        NB_TENTATIVES_MAX échecs."""
        for tentative in range(1, NB_TENTATIVES_MAX + 1):
            try:
                r = self.session.get(URL_SADVR_LISTE, stream=True, timeout=TIMEOUT_SADVR)
                r.raise_for_status()
                morceaux = []
                try:
                    for morceau in r.iter_content(64 * 1024):
                        morceaux.append(morceau)
                except requests.exceptions.RequestException as e:
                    LOG.debug(f"    (connexion SADVR coupée pendant le transfert : {e})")
                contenu = b"".join(morceaux)
                entrees = json.loads(contenu.decode("utf-8")).get("data") or []
                if len(entrees) < MIN_INDIVIDUS_SADVR:
                    raise RuntimeError(f"seulement {len(entrees)} personne(s) reçue(s) "
                                       f"(au moins {MIN_INDIVIDUS_SADVR} attendues)")
            except Exception as e:
                LOG.warning(f"⚠ Téléchargement de la liste SADVR échoué (essai {tentative}/"
                            f"{NB_TENTATIVES_MAX}) : {e}")
                if tentative < NB_TENTATIVES_MAX:
                    time.sleep(DELAI_BACKOFF_SECONDES * 2 ** (tentative - 1))
                continue
            copie = MOTIF_COPIE_LISTE.replace("*", f"{datetime.now():%Y%m%d}")
            os.makedirs(os.path.dirname(copie), exist_ok=True)
            with open(copie, "wb") as f:
                f.write(contenu)
            LOG.info(f"Liste SADVR téléchargée : {len(entrees)} personne(s), copie gardée dans {copie}")
            return entrees
        return None

    def _lire_sexe(self, idsadvr):
        """Sexe donné par /info/individu ('' s'il n'y en a pas). Lève une
        exception si SADVR ne répond pas correctement."""
        attente = DELAI_ENTRE_APPELS_SADVR - (time.time() - self._dernier_appel)
        if attente > 0:
            time.sleep(attente)
        for tentative in range(1, NB_TENTATIVES_MAX + 1):
            self._dernier_appel = time.time()
            self.nb_appels += 1
            try:
                r = self.session.get(URL_SADVR_INFO, params={"idsadvr": idsadvr}, timeout=TIMEOUT_SADVR)
                if r.status_code == 404:
                    return ""
                r.raise_for_status()
                personnes = r.json().get("data") or []
                break
            except Exception:
                if tentative == NB_TENTATIVES_MAX:
                    raise
                time.sleep(DELAI_BACKOFF_SECONDES * 2 ** (tentative - 1))
        for personne in personnes:
            if personne.get("idsadvr") == idsadvr:
                return normaliser_sexe(personne.get("sexe"))
        return ""

    def _ajouter_au_cache(self, courriel, idsadvr, sexe):
        """Écrit tout de suite : une interruption ne perd aucun appel déjà fait."""
        nouveau = not os.path.isfile(FICHIER_CACHE_SEXE)
        ligne = {"courriel": courriel, "idsadvr": idsadvr, "sexe": sexe, "date": f"{datetime.now():%Y-%m-%d}"}
        self.cache[courriel] = ligne
        os.makedirs(os.path.dirname(FICHIER_CACHE_SEXE), exist_ok=True)
        with open(FICHIER_CACHE_SEXE, "a", newline="", encoding=CSV_ENCODAGE) as f:
            writer = csv.DictWriter(f, fieldnames=COLONNES_CACHE, delimiter=CSV_SEPARATEUR)
            if nouveau:
                writer.writeheader()
            writer.writerow(ligne)


# =============================================================================
# MISE À JOUR D'UNE FICHE
# =============================================================================

def nouveau_suivi():
    """Données collectées pendant le run pour le résumé et le rapport."""
    return {
        "forme": Counter(),     # (forme, source) -> nb de fiches
        "motifs": Counter(),    # motif de sexe inconnu -> nb de fiches
        "sexe_inconnu": [],     # (fiche, motif), pour --csv-logs
        "non_traitees": {categorie: {} for categorie in CATEGORIES_RAPPORT_FONCTIONS},  # titre -> courriels
    }


def noter_fonctions_non_traitees(item, titres, index, suivi):
    """Ajoute au rapport les titres absents de FONCTIONS_NORMALISEES ou de FORMES_ACCORDEES."""
    courriel = ", ".join(valeurs_du_champ(item, CHAMP_COURRIEL)) or item.get("uuid", "")
    for titre in titres:
        inclusive = index.get(cle_titre(titre))
        if inclusive is None:
            categories = ["inconnue"]
        else:
            categories = [c for c, table in (("sans_normalisation", FONCTIONS_NORMALISEES),
                                             ("sans_accord", FORMES_ACCORDEES)) if inclusive not in table]
        for categorie in categories:
            suivi["non_traitees"][categorie].setdefault(titre, []).append(courriel)


def forme_de_la_fiche(sexes, item, titres):
    """(forme, source) : 'F', 'M' ou INCLUSIVE et 'manuel', 'fiche' ou 'sadvr' ;
    sinon ('', motif de MOTIFS_SEXE_INCONNU)."""
    courriels = valeurs_du_champ(item, CHAMP_COURRIEL)
    manuelle = sexes.forme_manuelle(courriels)
    if manuelle:
        return manuelle, "manuel"
    choisie = forme_choisie(titres)
    if choisie:
        return choisie, "fiche"
    return sexes.sexe(courriels)


def operations_remplacement(item, champ, valeurs):
    """JSON Patch qui remplace toutes les valeurs d'un champ ([] si déjà à jour).
    Un « add » avec plusieurs valeurs n'en garde que la première dans DSpace :
    les suivantes sont ajoutées une à une à la fin (/-)."""
    actuelles = valeurs_du_champ(item, champ)
    if actuelles == valeurs:
        return []
    chemin = f"/metadata/{champ}"
    operations = [{"op": "remove", "path": chemin}] if actuelles else []
    operations.append({"op": "add", "path": chemin, "value": [{"value": valeurs[0]}]})
    operations += [{"op": "add", "path": f"{chemin}/-", "value": {"value": v}} for v in valeurs[1:]]
    return operations


def traiter_fiche(client, sexes, index, item, appliquer, suivi):
    """Met à jour UdeM.FonctionNormalisee et person.jobTitle si besoin.
    Retourne 'maj', 'a_jour', 'sans_fonction', 'sans_rang' ou 'inactif_sexe_inconnu'."""
    titres_fiche = valeurs_du_champ(item, CHAMP_FONCTION)
    titres = titres_a_jour(titres_fiche, index)
    if not titres:
        return "sans_fonction"
    noter_fonctions_non_traitees(item, titres, index, suivi)
    rangs = rangs_de_la_fiche(titres, index)
    if not rangs:
        return "sans_rang"  # sans appel SADVR

    # Forme lue sur tous les titres : un choix reste valable après une promotion.
    forme, source = forme_de_la_fiche(sexes, item, titres_fiche)
    if not forme:
        suivi["motifs"][source] += 1
        suivi["sexe_inconnu"].append((item, source))
        if VALEUR_STATUT_INACTIF in valeurs_du_champ(item, CHAMP_STATUT):
            return "inactif_sexe_inconnu"

    changements = [(CHAMP_FONCTION_NORMALISEE, rangs)]
    if forme:
        suivi["forme"][(forme, source)] += 1
        changements.append((CHAMP_FONCTION, titres_accordes(titres, forme, index)))

    operations = []
    for champ, valeurs in changements:
        operations_champ = operations_remplacement(item, champ, valeurs)
        if operations_champ:
            avant = " | ".join(valeurs_du_champ(item, champ)) or "vide"
            LOG.debug(f"[MAJ] {decrire_fiche(item)} forme {forme or 'inconnue'} ({source}) — {champ} : "
                      f"'{avant}' -> '{' | '.join(valeurs)}'")
            operations += operations_champ
    if not operations:
        return "a_jour"
    if appliquer:
        client.mettre_a_jour_personne(item["uuid"], operations)
    return "maj"


# =============================================================================
# RAPPORT
# =============================================================================

def afficher_resume(compteurs, suivi, sexes, appliquer):
    verbe = "" if appliquer else " (à faire)"
    LOG.info(f"\nRésumé{verbe} : {compteurs['maj']} fiche(s) mise(s) à jour, {compteurs['a_jour']} déjà à jour, "
             f"{compteurs['erreur']} erreur(s)")
    forme = suivi["forme"]
    LOG.info(f"  Forme de person.jobTitle — fichier manuel : {forme[('F', 'manuel')]} F, "
             f"{forme[('M', 'manuel')]} M, {forme[(INCLUSIVE, 'manuel')]} inclusive ; "
             f"déjà choisie sur la fiche : {forme[('F', 'fiche')]} F, {forme[('M', 'fiche')]} M ; "
             f"SADVR : {forme[('F', 'sadvr')]} F, {forme[('M', 'sadvr')]} M")
    nb_inconnus = len(suivi["sexe_inconnu"])
    nb_inactifs = compteurs["inactif_sexe_inconnu"]
    LOG.info(f"  SEXE NON TROUVÉ : {nb_inconnus} prof(s) au total — {nb_inconnus - nb_inactifs} Actif "
             f"(FonctionNormalisee rempli, person.jobTitle pas accordé), {nb_inactifs} Inactif (pas touchées). "
             f"À compléter dans le fichier manuel, voir --csv-logs :")
    for motif, libelle in MOTIFS_SEXE_INCONNU.items():
        if suivi["motifs"][motif]:
            LOG.info(f"    {suivi['motifs'][motif]} : {libelle}")
    LOG.info(f"  {compteurs['sans_fonction']} fiche(s) sans person.jobTitle (pas touchées)")
    LOG.info(f"  {compteurs['sans_rang']} fiche(s) sans titre qui donne un rang, ex. Vice-doyen.ne (pas touchées)")
    LOG.info(f"  {sexes.nb_appels} appel(s) à SADVR /info/individu ; cache : {FICHIER_CACHE_SEXE}")
    if not appliquer:
        LOG.info("Mode simulation : rien n'a été écrit dans DSpace (le cache SADVR, lui, est rempli). "
                 "Relance avec --apply pour appliquer.")


def afficher_rapport_fonctions(suivi):
    """Fonctions à ajouter aux tables pour qu'elles soient traitées. Les
    courriels en exemple ne vont que dans le .log."""
    non_traitees = suivi["non_traitees"]
    LOG.info("\n" + "=" * 78)
    LOG.info("RAPPORT DES FONCTIONS NON NORMALISÉES / NON ACCORDÉES")
    LOG.info("=" * 78)
    if not any(non_traitees.values()):
        LOG.info("Toutes les fonctions rencontrées sont dans les listes de normalisation et d'accord.")
        return
    for categorie, libelle in CATEGORIES_RAPPORT_FONCTIONS.items():
        titres = non_traitees[categorie]
        if not titres:
            continue
        nb_fiches = sum(len(f) for f in titres.values())
        LOG.info(f"\n{len(titres)} fonction(s) {libelle} — {nb_fiches} fiche(s) :")
        for titre, fiches in sorted(titres.items(), key=lambda e: (-len(e[1]), e[0])):
            LOG.info(f"  {len(fiches):>5} × '{titre}'")
            suite = " …" if len(fiches) > NB_EXEMPLES_RAPPORT else ""
            LOG.debug(f"          ex. : {', '.join(fiches[:NB_EXEMPLES_RAPPORT])}{suite}")


def extraire_sexe_inconnu(fiches):
    """CSV horodaté (logs/) des fiches au sexe inconnu, au format du fichier manuel."""
    chemin = os.path.join(DOSSIER_LOGS, f"fonctions_sexe_inconnu_{datetime.now():%Y%m%d_%H%M%S}.csv")
    os.makedirs(DOSSIER_LOGS, exist_ok=True)
    with open(chemin, "w", newline="", encoding=CSV_ENCODAGE) as f:
        writer = csv.writer(f, delimiter=CSV_SEPARATEUR)
        writer.writerow(["courriel", "sexe", "nom", "prenom", "statut", "fonction", "motif", "uuid"])
        for item, motif in fiches:
            writer.writerow([
                ", ".join(valeurs_du_champ(item, CHAMP_COURRIEL)), "",
                " ".join(valeurs_du_champ(item, CHAMP_NOM)), " ".join(valeurs_du_champ(item, CHAMP_PRENOM)),
                ", ".join(valeurs_du_champ(item, CHAMP_STATUT)), " | ".join(valeurs_du_champ(item, CHAMP_FONCTION)),
                MOTIFS_SEXE_INCONNU.get(motif, motif), item.get("uuid", ""),
            ])
    LOG.info(f"Extrait des {len(fiches)} fiche(s) sans sexe connu : {chemin} "
             f"(remplir la colonne sexe et copier les lignes dans le fichier manuel)")


# =============================================================================
# PROGRAMME PRINCIPAL
# =============================================================================

def analyser_arguments():
    parser = argparse.ArgumentParser(
        description=f"Fonction accordée selon le sexe dans person.jobTitle, rang court non accordé "
                    f"dans {CHAMP_FONCTION_NORMALISEE}."
    )
    parser.add_argument("--base-url", help="URL de base de l'API REST DSpace (défaut : DSPACE_BASE_URL du .env)")
    parser.add_argument("--user", help="Utilisateur admin DSpace (défaut : DSPACE_USER du .env)")
    parser.add_argument("--password", help="Mot de passe admin DSpace (défaut : DSPACE_PASSWORD du .env)")
    parser.add_argument("--community", default=COMMUNAUTE_PAR_DEFAUT,
                        help="UUID de la communauté où chercher la collection Person")
    parser.add_argument("--collection", default=COLLECTION_PAR_DEFAUT,
                        help="UUID de la collection Person (défaut : DSPACE_COLLECTION du .env)")
    parser.add_argument("--apply", action="store_true",
                        help="Applique réellement les changements (sinon, mode simulation)")
    parser.add_argument("--limit", type=int, metavar="N",
                        help="Ne traite que les N premières fiches (utile pour tester)")
    parser.add_argument("--rafraichir-sadvr", action="store_true",
                        help="Retélécharge la liste SADVR et redemande le sexe des personnes qui n'en "
                             "avaient pas (sinon : copie locale de la liste et cache)")
    parser.add_argument("--sexe-manuel", metavar="FICHIER.csv", default=FICHIER_SEXE_MANUEL,
                        help="Fichier courriel;sexe (F, M ou X) qui passe avant tout (défaut : "
                             "FICHIER_SEXE_MANUEL du .env, sinon data/sexe_manuel.csv s'il existe)")
    parser.add_argument("--csv-logs", action="store_true",
                        help="Écrit les fiches sans sexe connu dans logs/fonctions_sexe_inconnu_<date>.csv")
    parser.add_argument("--log-file", metavar="FICHIER.log",
                        help="Chemin du fichier de journal (par défaut : horodaté, dans logs/)")
    parser.add_argument("--verbose", action="store_true",
                        help="Affiche le détail fiche par fiche dans la console")
    args = parser.parse_args()

    args.connexion_par_defaut = [variable for option, variable in CONNEXION_OBLIGATOIRE.items()
                                 if getattr(args, option) is None and variable not in os.environ]
    args.base_url = args.base_url or BASE_URL_PAR_DEFAUT
    args.user = args.user or UTILISATEUR_PAR_DEFAUT
    args.password = args.password or MOT_DE_PASSE_PAR_DEFAUT
    return args


def executer(args):
    """Déroule toute la mise à jour et retourne un code de sortie (CODE_SORTIE_*)."""
    if args.apply and args.connexion_par_defaut:
        LOG.error(f"Mode --apply refusé : {', '.join(args.connexion_par_defaut)} absent(s) du .env "
                  f"et de la ligne de commande.")
        return CODE_SORTIE_ERREUR_FATALE

    try:
        verifier_cache_modifiable()
    except PermissionError:
        LOG.error(f"Impossible d'écrire dans {FICHIER_CACHE_SEXE} : le fichier est probablement ouvert "
                  f"dans Excel. Le fermer, puis relancer. Rien n'a été fait.")
        return CODE_SORTIE_ERREUR_FATALE
    try:
        sexes = SexesSADVR(args.sexe_manuel, args.rafraichir_sadvr)
    except Exception as e:
        LOG.error(f"Lecture du cache ou du fichier manuel impossible : {e}")
        return CODE_SORTIE_ERREUR_FATALE
    index = indexer_titres()

    client = DSpaceClient(args.base_url)
    try:
        client.se_connecter(args.user, args.password)
        collection_uuid = args.collection or client.resoudre_collection(args.community)
    except Exception as e:
        LOG.error(f"Erreur de connexion à DSpace : {e}")
        return CODE_SORTIE_ERREUR_FATALE

    # Champ absent : chaque PATCH échouerait, mieux vaut s'arrêter tout de suite.
    existe = champ_existe(client, CHAMP_FONCTION_NORMALISEE)
    if existe is False:
        LOG.error(f"Le champ '{CHAMP_FONCTION_NORMALISEE}' n'existe pas dans le registre des métadonnées "
                  f"de DSpace — l'ajouter avant de relancer. Rien n'a été fait.")
        return CODE_SORTIE_ERREUR_FATALE
    if existe is None:
        LOG.warning(f"⚠ Impossible de vérifier que le champ '{CHAMP_FONCTION_NORMALISEE}' existe — on continue.")

    items = client.lister_items_de_la_collection(collection_uuid)
    if args.limit is not None:
        items = items[:args.limit]
    total = len(items)
    mode = "APPLICATION RÉELLE" if args.apply else "SIMULATION"
    limite = f", limité à {args.limit}" if args.limit is not None else ""
    LOG.info(f"{total} fiche(s) à traiter{limite} | collection {collection_uuid} | "
             f"{len(sexes.cache)} personne(s) en cache | mode {mode}\n")

    compteurs = Counter({"maj": 0, "a_jour": 0, "erreur": 0, "sans_fonction": 0, "sans_rang": 0,
                         "inactif_sexe_inconnu": 0})
    suivi = nouveau_suivi()
    heure_depart = time.time()
    erreurs_consecutives = 0
    arret_erreurs = False

    for i, item in enumerate(items, start=1):
        try:
            compteurs[traiter_fiche(client, sexes, index, item, args.apply, suivi)] += 1
            erreurs_consecutives = 0
        except Exception as e:
            LOG.error(f"[ERREUR] {decrire_fiche(item)} : {e}")
            compteurs["erreur"] += 1
            erreurs_consecutives += 1

        if i % INTERVALLE_PROGRES == 0 or i == total:
            ecoule = time.time() - heure_depart
            rythme = i / ecoule if ecoule > 0 else 0
            restant = (total - i) / rythme if rythme > 0 else 0
            LOG.info(f"{i}/{total} ({100 * i / total:.0f}%) — {compteurs['maj']}m {compteurs['a_jour']}i "
                     f"{compteurs['erreur']}e — {sexes.nb_appels} appel(s) SADVR — ~{restant / 60:.0f} min restantes")

        if erreurs_consecutives >= MAX_ERREURS_CONSECUTIVES:
            LOG.error(f"ARRÊT : {erreurs_consecutives} erreurs d'affilée — DSpace semble indisponible. "
                      f"Abandon après {i}/{total} fiche(s) (le run suivant reprendra, rien n'est perdu).")
            arret_erreurs = True
            break

    if args.csv_logs:
        extraire_sexe_inconnu(suivi["sexe_inconnu"])
    afficher_resume(compteurs, suivi, sexes, args.apply)
    afficher_rapport_fonctions(suivi)

    if arret_erreurs:
        return CODE_SORTIE_ERREUR_FATALE
    if compteurs["erreur"]:
        return CODE_SORTIE_ERREURS_PARTIELLES
    return CODE_SORTIE_OK


def main():
    args = analyser_arguments()
    chemin_log = args.log_file or os.path.join(
        DOSSIER_LOGS, f"fonctions_normalisees_papyrus_{datetime.now():%Y%m%d_%H%M%S}.log")
    configurer_journalisation(chemin_log, verbose=args.verbose)

    # Même verrou que les autres scripts : ils modifient les mêmes fiches.
    verrou = None
    if args.apply:
        verrou = acquerir_verrou(FICHIER_VERROU)
        if verrou is None:
            LOG.error(f"Une synchronisation est déjà en cours (verrou : {FICHIER_VERROU}) — abandon.")
            sys.exit(CODE_SORTIE_DEJA_EN_COURS)

    try:
        code = executer(args)
    except Exception:
        LOG.exception("Erreur inattendue — mise à jour des fonctions interrompue :")
        code = CODE_SORTIE_ERREUR_FATALE
    finally:
        if verrou:
            verrou.close()

    if code != CODE_SORTIE_OK:
        LOG.info(f"Code de sortie : {code} (détails dans {chemin_log})")
    sys.exit(code)


if __name__ == "__main__":
    main()
