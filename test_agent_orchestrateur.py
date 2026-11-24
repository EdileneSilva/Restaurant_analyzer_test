"""
Tests (IA-119, US-09) pour `agent_orchestrateur.traite_fichier` : vérifie les 3 critères
d'acceptation sur des fichiers réels (jamais inventés), sauf pour le cas "non formatable" où
aucun exemple réel n'est disponible dans ce dépôt (voir le test lui-même) — n'importe
`audit_general` (via audit_pipeline), donc à lancer séparément des autres suites comme les
deux tests de non-régression audit (catalogue_erreurs.md n°41).
"""

import os

import openpyxl

import agent_orchestrateur as ao
import pretraitement_a_formater as paf

DOSSIER_PRET_POUR_AUDIT = "pret_pour_audit"


def _lit(chemin):
    with open(chemin, "rb") as f:
        return f.read()


def test_fichier_deja_au_format_va_jusqu_a_laudit():
    # Critère 1 (branche "déjà au format") + critère 2 (appelle bien calcule_resultats :
    # resultat_audit est rempli). Totaux de référence (test_non_regression_audit_general.py)
    # montrent que ce fichier a des incohérences réelles, donc "a_corriger" est le résultat
    # honnête ici, pas "pret" (aucun des 7 fichiers connus n'a 0 incohérence à ce jour).
    nom = "2026 09 22 Base article groupement 1.xlsx"
    contenu = _lit(os.path.join(DOSSIER_PRET_POUR_AUDIT, nom))

    etat = ao.traite_fichier(nom, contenu)

    assert etat["statut_detection"] == "deja_au_format"
    assert etat["erreur_brute"] is None
    assert etat["decision_finale"] == "a_corriger"
    assert etat["resultat_audit"] is not None
    assert etat["resultat_audit"]["fichiers"][0]["resultats"]


def test_fichier_formatable_est_transforme_puis_audite():
    # Critère 1 (branche "formatable") + critère 2 (appelle bien transforme_automatiquement ET
    # calcule_resultats à la suite, sans réécrire leur logique).
    nom = "09_BPU DQE Taux de remise_2023_0498_Lot 5 Glaces et desserts.xlsx"
    contenu = _lit(os.path.join(paf.DOSSIER_ENTREE, nom))

    etat = ao.traite_fichier(nom, contenu)

    assert etat["erreur_brute"] is None
    assert etat["format_detecte"] == "a_formater"
    assert etat["nb_lignes"] == 38  # référence : test_non_regression_pretraitement.py
    assert etat["decision_finale"] in ("pret", "a_corriger")
    assert etat["resultat_audit"] is not None


def test_fichier_non_reconnu_est_signale_sans_planter():
    # Critère 1 (branche "non formatable"). Aucun fichier de ce type n'existe comme échantillon
    # réel dans ce dépôt (tous les fichiers reçus à ce jour sont déjà classés formatable/
    # canonique) — on construit donc ici le strict minimum structurel pour déclencher
    # honnêtement cette branche : un classeur dont aucun en-tête ne correspond à un format
    # connu. Ce n'est pas une donnée métier inventée, juste un classeur qui ne ressemble à rien.
    import io
    wb = openpyxl.Workbook()
    wb.active["A1"] = "Colonne inconnue"
    tampon = io.BytesIO()
    wb.save(tampon)

    etat = ao.traite_fichier("fichier_non_reconnu.xlsx", tampon.getvalue())

    assert etat["erreur_brute"] is None
    assert etat["statut_detection"] == "non_formatable"
    assert etat["decision_finale"] == "non_formatable"
    assert "non formatable" in etat["message"]


def test_fichier_corrompu_declenche_le_noeud_erreur_sans_exception():
    # Critère 3 (TT-22) : une erreur technique réelle (openpyxl ne sait pas lire ces octets) est
    # capturée et mise en forme, sans qu'une exception ne remonte à l'appelant.
    etat = ao.traite_fichier("corrompu.xlsx", b"ceci n'est pas un fichier xlsx valide")

    assert etat["decision_finale"] == "erreur"
    assert etat["erreur_brute"] is not None
    assert "Erreur technique" in etat["message"]


if __name__ == "__main__":
    import sys

    import pytest
    sys.exit(pytest.main([__file__, "-v"]))
