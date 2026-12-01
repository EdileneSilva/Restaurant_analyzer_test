"""
Tests de non-régression (TT-09) pour `audit_general.py`, sur les 7 fichiers de
`pret_pour_audit/`. Vérifie que les totaux ("lignes avec incohérence", "cellules marquées")
correspondent à ceux documentés dans `catalogue_erreurs.md` (section "Jeu de référence").

⚠️ IMPORTANT — ne JAMAIS importer `audit_general_commentaires` dans le même processus que ce
fichier (ni dans un `conftest.py` partagé, ni en lançant les deux fichiers de test dans la
même invocation sans isolation). Les deux scripts partagent le même moteur
`first_scripts/first_attempt_v2_prototype.py` (`motor`) et chacun écrase à l'import des
constantes globales dessus (`motor.CONTENANT_ABREGE`, `motor.TOLERANCE_RATIO`...) avec SES
PROPRES valeurs — le second import écrase silencieusement celles du premier. Vérifié : importer
les deux dans le même interpréteur change `motor.CONTENANT_ABREGE['colis']` de `'CARTON'`
(valeur d'`audit_general.py`) à `'COLIS'` (valeur d'`audit_general_commentaires.py`), ce qui
fausse silencieusement les résultats de `audit_general.py` sans aucune erreur. C'est pour cette
raison que ce fichier et `test_non_regression_audit_commentaires.py` sont deux fichiers séparés
plutôt qu'un seul paramétré par module : lancer `pytest` sur les deux en même temps démarre un
seul processus qui importerait les deux modules — utiliser `pytest -p no:randomly` n'y change
rien, il faut deux invocations séparées :

    pytest test_non_regression_audit_general.py -v
    pytest test_non_regression_audit_commentaires.py -v

(les lancer dans la même commande, ex. `pytest test_non_regression_audit_general.py
test_non_regression_audit_commentaires.py`, réintroduit le bug ci-dessus — à ne jamais faire).
"""

import os

import openpyxl
import pytest

import audit_general

DOSSIER_REFERENCE = audit_general.DOSSIER_ENTREE

# Totaux de référence mesurés le 2026-10-26 (catalogue_erreurs.md, section "Jeu de référence").
# Si un de ces nombres change sans raison identifiée après une modification du code, c'est une
# régression à investiguer — pas à corriger en silence en changeant juste le chiffre ici.
TOTAUX = {
    # (173, 799) -> (174, 800) le 2026-12-01 — voir règle n°102 ci-dessous : le signalement
    # "SOUS-groupe du conditionnement" (ligne 564, 'CARTON DE 3 X 18 PIECES') existait déjà mais
    # restait invisible, posé seulement sur D (jamais affiché quand D ne change pas réellement
    # de texte, ex: Unité de référence déjà 'PC') — désormais dupliqué sur M (toujours affiché).
    # (174, 800) -> (174, 806) le 2026-12-01 — voir règle n°107 : même Référence produit répétée
    # avec un prix de référence différent, jamais signalé avant (lignes 193/197, 263/279,
    # 274/357 — 3 paires, 6 cellules).
    "2026 09 22 Base article groupement 1.xlsx": (174, 806),
    # (293, 878) -> (293, 871) le 2026-11-30 — voir règle n°91 ci-dessous.
    # (293, 871) -> (293, 881) le 2026-12-01 — règle n°107 (5 paires, 10 cellules).
    "2026 09 22 Base article groupement 2.xlsx": (293, 881),
    # groupement 3 : (224, 1024) -> (217, 1017) le 2026-11-30 — voir règle n°90 ci-dessous.
    # (217, 1017) -> (217, 1007) le 2026-11-30 — voir règle n°91 ci-dessous.
    # (217, 1007) -> (217, 1017) le 2026-12-01 — règle n°107 (5 paires, 10 cellules).
    "2026 09 22 Base article groupement 3.xlsx": (217, 1017),
    # (191, 1003) -> (191, 993) le 2026-11-30 — voir règle n°91 ci-dessous.
    # (191, 993) -> (191, 1001) le 2026-12-01 — règle n°107 (4 paires, 8 cellules).
    "2026 09 22 Base article groupement 4.xlsx": (191, 1001),
    # (219, 889) -> (219, 865) le 2026-11-30 — voir règle n°91 ci-dessous.
    # (219, 865) -> (219, 869) le 2026-12-01 — règle n°107 (2 paires, 4 cellules).
    "2026 09 22 Base article groupement 5.xlsx": (219, 869),
    # groupement commun : (748, 1299) -> (744, 1295) le 2026-11-30 — voir règle n°85 ci-dessous.
    # (744, 1295) -> (744, 1287) le 2026-11-30 — voir règle n°90 ci-dessous.
    # (744, 1287) -> (744, 1280) le 2026-11-30 — voir règle n°91 ci-dessous.
    # (744, 1280) -> (743, 1279) le 2026-12-01 — voir règle n°99 : Poids à l'unité de référence
    # ne se remplit plus en silence quand la Désignation de l'article et la Désignation
    # fournisseur donnent chacune un poids incompatible (ligne 996 : 'BISCUIT COMMINGEOIS 170G'
    # vs 'BISCUIT PETIT BEURRE (100) 1.25KG' — 170g par biscuit impliquerait 17kg pour 100, pas
    # 1,25kg ; l'ancien comportement faisait confiance à la Désignation fournisseur sans jamais
    # vérifier l'autre source).
    # (743, 1279) -> (743, 1314) le 2026-12-01 — règle n°107 (17 paires/groupes, 35 cellules).
    "2026 09 22 Base article groupement commun.xlsx": (743, 1314),
    # MDC_IMPORT_MARCHE : (193, 721) -> (191, 704) le 2026-11-13 — demandé par l'utilisatrice :
    # quand Unité de référence = Unité de commande D'ORIGINE (même mot) ET Prix de référence =
    # Prix de commande, la quantité lue dans le Conditionnement ne doit plus être traitée comme
    # un multiplicateur/diviseur obligé du prix (ex: "Rôti de porc... 2,2kg" à 6.19€/kg, D=L=
    # 'kg', vendu ET commandé au poids — le "2,2kg" du Conditionnement ne fait que décrire la
    # taille typique de la pièce, pas un contenant à "déplier"). 2 lignes concernées dans ce
    # fichier (sur ~90 lignes D=L au total, la plupart déjà dans la tolérance avant ce
    # correctif) ; voir catalogue_erreurs.md, règle n°61.
    # (191, 704) -> (166, 677) le 2026-11-30 — même famille de règle, élargie à l'Unité de
    # commande elle-même (pas seulement le prix) : voir règle n°85.
    # (166, 677) -> (166, 676) le 2026-11-30 — voir règle n°90 ci-dessous (même famille,
    # élargie à "même CATÉGORIE d'unité de vente à la pièce", pas seulement le même texte).
    # (166, 676) -> (165, 673) le 2026-12-01 — voir règle n°99 : "LOT DE N" n'est plus proposé
    # quand l'Unité de commande est déjà une abréviation reconnue d'un récipient (ici 'BQT').
    # Lignes 55/56 ("petit suisse... pot 50g env" / "petit suisse nature 50g env", Cond='6 x
    # 60g', Unité de commande 'BQT') : l'ancienne règle masquait un vrai écart ('BQT' ne
    # correspond pas à 'pot', mentionné dans la Désignation de la ligne 55) derrière un
    # renommage forcé en "LOT DE 6" — la ligne 56 (dont la Désignation ne nomme aucun
    # récipient) redevient silencieuse, la ligne 55 signale maintenant ce vrai écart.
    # (165, 673) -> (165, 670) le 2026-12-01 — moteur partagé (first_attempt_v2_prototype.py) :
    # quand l'Unité de référence et l'Unité de commande sont physiquement incompatibles (kg vs
    # L) mais qu'un des deux côtés était déjà correct, seul le côté qui change réellement est
    # désormais coloré/commenté — l'ancien code colorait/commentait les DEUX côtés, même celui
    # qui restait identique (ex: lignes 142/143/145, Unité de référence déjà 'KG', mais
    # commentée "les deux unités sont uniformisées" comme si elle avait aussi changé).
    # (165, 670) -> (165, 672) le 2026-12-01 — règle n°107 (ligne 146/171, 1 paire, 2 cellules).
    "MDC_IMPORT_MARCHE - Lots frais 2026 exel.xlsx": (165, 672),
}
# Règle n°90 (2026-11-30) : "même Unité de référence/commande" accepte aussi deux ÉCRITURES
# différentes de la catégorie "vente à la pièce" (ex: 'PC'/'PIECE', 'PC'/'PCE', 'PIECE'/'PU') —
# motor.categorie_commande groupe déjà ces mots ensemble pour d'autres besoins. Avant cette
# règle, seule une égalité de texte BRUTE ('pc' == 'pc') déclenchait l'acceptation silencieuse de
# la règle n°85 — deux synonymes de la même catégorie avec un prix identique tombaient dans le
# traitement générique, qui signalait à tort une incohérence ET renommait l'Unité de commande
# vers le récipient du Conditionnement (trompeur quand le prix ne couvre qu'UNE pièce, pas tout
# le récipient). Voir catalogue_erreurs.md, règle n°90, pour le détail et l'exemple réel.
#
# Règle n°91 (2026-11-30) : `_pc_compatible` (utilisée par `verifie_unite_commande_etendue`)
# n'acceptait que 'pièce'/'piece'/'pot'/'sachet' sans condition, et 'boite'/'carton' seulement
# s'ils ne groupent pas plusieurs pièces — généralisée à N'IMPORTE QUEL mot de récipient connu
# (barquette, caisse, plaque, seau, bouteille, paquet...), avec la même condition "ne groupe pas
# plusieurs pièces". Voir catalogue_erreurs.md, règle n°91.


def _total_cellules_marquees(stats):
    return (stats["marques"] + stats["lignes_dupliquees"]
            + stats["copies_possibles"] + stats["champs_obligatoires_optionnels"])


@pytest.fixture(scope="module")
def indice_prix():
    return audit_general.construit_indice_prix(DOSSIER_REFERENCE)


@pytest.mark.parametrize("nom_fichier", sorted(TOTAUX))
def test_totaux_stables(nom_fichier, indice_prix):
    lignes_attendues, cellules_attendues = TOTAUX[nom_fichier]

    chemin = os.path.join(DOSSIER_REFERENCE, nom_fichier)
    wb_valeurs = openpyxl.load_workbook(chemin, data_only=True)
    wb = openpyxl.load_workbook(chemin, data_only=False)
    resultats = audit_general.audite_classeur(wb_valeurs, wb, indice_prix)

    lignes = sum(r["stats"]["lignes_avec_incoherence"] for r in resultats)
    cellules = sum(_total_cellules_marquees(r["stats"]) for r in resultats)

    assert lignes == lignes_attendues, (
        f"{nom_fichier} : {lignes} lignes avec incohérence (attendu {lignes_attendues})")
    assert cellules == cellules_attendues, (
        f"{nom_fichier} : {cellules} cellules marquées (attendu {cellules_attendues})")


if __name__ == "__main__":
    import sys
    sys.exit(pytest.main([__file__, "-v"]))
