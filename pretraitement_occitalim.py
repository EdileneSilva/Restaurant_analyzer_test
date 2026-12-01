"""
Transformation des fichiers Occit'Alim ("matrix supplier product") vers le format canonique
("format marché IAnord") — produit autonome, séparé du pipeline principal (voir CLAUDE.md,
section Architecture, et `mapping_colonnes_occitalim.md` pour le détail du mapping et les
décisions prises). N'importe QUE les parties de `pretraitement.py` déjà stables/réutilisables
(en-têtes, largeurs de colonnes, mise en forme) — jamais `audit_general.py` ni
`audit_general_commentaires.py`, pour ne jamais coupler ce produit au reste de l'outil.

N'écrit pas directement dans `ecrit_classeur_canonique` (`pretraitement.py`) : cette fonction
partagée n'écrit pas la colonne "Circuit court", que ce mapping utilise (dérivée du champ
`product_certification`) — un petit écrivain dédié est donc défini ici plutôt que de modifier
la fonction partagée pour un besoin propre à ce seul produit.
"""

import io
import unicodedata

import openpyxl

import notes_excel
import pretraitement as _p
from causes_format import CauseFormatInvalide

COL_CIRCUIT_COURT = _p.COL_FOURNISSEUR + 9

CHAMPS_SOURCE = {
    "marche": "product_quality",
    "lot": "product_subFamily",
    "designation": "product_label",
    "poids_piece_g": "product_weightProductionUnit",
    "fournisseur": "article_supplier",
    "conditionnement": "article_orderUnit",
    "desig_fournisseur": "article_label",
    "reference": "article_reference",
    "unite_facturation": "article_billingUnit",
    "prix_facturation": "article_priceBillingUnit",
    "ratio_facturation_commande": "article_nbBillingPerOrder",
    "certification": "product_certification",
    "allergenes": "product_allergen",
    "origine": "product_origin",
    "tva": "product_taxValue",
}

# Unités de facturation (article_billingUnit) qui correspondent directement à une unité de
# référence connue du format canonique — toute autre valeur devient le mot lui-même, en
# majuscules sans accent (ex. "bouteille" -> "BOUTEILLE", "boite" -> "BOITE").
UNITES_REFERENCE_CONNUES = {"kg": "KG", "litre": "L", "l": "L", "piece": "PC", "unite": "PC"}

# Vocabulaire restreint, propre à ce script — PAS le `MOTS_CONTENANT` de `audit_general.py`,
# pour ne pas coupler les deux produits (voir CLAUDE.md).
MOTS_CONTENANT_CONNUS = [
    "bouteille", "sachet", "boite", "seau", "caisse", "carton", "pack", "etui", "sac",
    "plaque", "pot",
]

# Vocabulaire exact du champ `product_allergen` (voir ligne 2 du fichier source,
# colonne L) -> nom de colonne canonique (`pretraitement.ALLERGENES`). Énuméré explicitement
# plutôt que dérivé par une règle de singulier/pluriel, pour ne rien deviner.
ALIAS_ALLERGENES = {
    "arachides": "Arachides", "crustaces": "Crustacés", "celeri": "Céleri",
    "fruits a coque": "Fruits à coques", "gluten": "Gluten", "lait (lactose)": "Lait",
    "lait": "Lait", "lupin": "Lupins", "mollusques": "Mollusques", "moutarde": "Moutarde",
    "oeuf": "Oeufs", "poisson": "Poissons", "soja": "Soja", "sulfites": "Sulfites",
    "sesame": "Sésame",
}

CERTIFICATION_BIO = "agriculture biologique"
CERTIFICATION_CIRCUIT_COURT = "direct avec le producteur - circuit court"


def _sans_accents(texte):
    return "".join(
        c for c in unicodedata.normalize("NFD", texte) if unicodedata.category(c) != "Mn"
    )


def _normalise(texte):
    if texte is None:
        return ""
    return _sans_accents(str(texte)).strip().lower()


def _trouve_colonnes(ws, noms_recherches):
    entetes = {}
    for c in range(1, ws.max_column + 1):
        texte = str(ws.cell(row=1, column=c).value or "").strip()
        if texte:
            entetes[texte] = c
    return {cle: entetes.get(nom) for cle, nom in noms_recherches.items()}


def _unite_reference(valeur_brute):
    norm = _normalise(valeur_brute)
    if not norm:
        return None
    if norm in UNITES_REFERENCE_CONNUES:
        return UNITES_REFERENCE_CONNUES[norm]
    return _sans_accents(str(valeur_brute)).strip().upper()


def _mot_contenant(texte, exclure):
    norm = _normalise(texte)
    for mot in MOTS_CONTENANT_CONNUS:
        if mot in norm and mot != exclure:
            return mot.upper()
    return None


def _formata_numero(n):
    if n is None:
        return ""
    if float(n) == int(n):
        return str(int(n))
    return str(n).replace(".", ",")


def _unite_et_conditionnement_commande(unite_reference, conditionnement_brut, ratio):
    """Voir mapping_colonnes_occitalim.md, point décidé n°3 : un contenant distinct cité dans
    le Conditionnement devient l'Unité de commande telle quelle ; sinon (aucun contenant
    distinct, ou même mot que l'Unité de référence) -> "LOT" nu (jamais "LOT 6" : la base
    d'intégration n'accepte que le code court "LOT", le nombre va dans le Conditionnement)."""
    exclure = _normalise(unite_reference)
    contenant = _mot_contenant(conditionnement_brut, exclure)
    if contenant:
        return contenant, conditionnement_brut
    suffixe = f", {conditionnement_brut}" if conditionnement_brut else ""
    return "LOT", f"LOT DE {_formata_numero(ratio)}{suffixe}"


def _bio_circuit_court_label(certification_brute):
    if not certification_brute:
        return None, None, None
    tokens = [t.strip() for t in str(certification_brute).split(";") if t.strip()]
    bio = None
    circuit_court = None
    autres = []
    for t in tokens:
        norm = _normalise(t)
        if norm == CERTIFICATION_BIO:
            bio = "X"
        elif norm == CERTIFICATION_CIRCUIT_COURT:
            circuit_court = "X"
        else:
            autres.append(t)
    label = " ; ".join(autres) if autres else None
    return bio, circuit_court, label


def _origine_et_local(valeur_brute):
    """Voir mapping_colonnes_occitalim.md, point décidé n°4 (2026-11-20) : Local = X
    uniquement quand la valeur source est EXACTEMENT "Région Occitanie" (comparaison sur la
    chaîne entière, pas une recherche de sous-chaîne) — "Départements Limitrophes" compte
    comme France mais pas comme Local, pour l'instant (à retrancher plus tard si besoin).
    Toute valeur sans correspondance fiable ("A renseigner", "Information non disponible",
    vide, autre) est laissée vide plutôt qu'inventée."""
    norm = _normalise(valeur_brute)
    if norm == "region occitanie":
        return "France", "X"
    if norm == "departements limitrophes":
        return "France", None
    if norm == "france":
        return "France", None
    if norm == "union europeenne":
        return "Union Européenne", None
    if norm == "hors union europeenne":
        return "Hors Union Européenne", None
    return None, None


def _allergenes(valeur_brute):
    resultat = {nom: None for nom in _p.ALLERGENES}
    if not valeur_brute:
        return resultat
    for token in str(valeur_brute).split(";"):
        nom_canonique = ALIAS_ALLERGENES.get(_normalise(token))
        if nom_canonique:
            resultat[nom_canonique] = "o"
    return resultat


def _dimensions_commentaire(texte):
    return notes_excel.dimensions_commentaire(texte)


def _ecrit_classeur_occitalim(lignes, chemin_sortie):
    """Écrivain dédié (voir docstring du module) — réutilise la mise en forme de
    `pretraitement.py` (en-têtes, largeurs, bordures) mais écrit aussi "Circuit court", que
    `pretraitement.ecrit_classeur_canonique` ne gère pas."""
    wb_dst = openpyxl.Workbook()
    ws_dst = wb_dst.active
    ws_dst.title = "Occitalim"
    _p._ecrit_ligne1_info(ws_dst)
    _p._ecrit_entetes(ws_dst)
    _p._applique_largeurs_colonnes(ws_dst)
    ws_dst.row_dimensions[1].height = 43.5
    ws_dst.row_dimensions[2].height = 57.65

    for i, ligne in enumerate(lignes):
        r = i + 3
        _p._ecrit(ws_dst, r, _p.COL_MARCHE, ligne["marche"])
        _p._ecrit(ws_dst, r, _p.COL_LOT, ligne["lot"])
        _p._ecrit(ws_dst, r, _p.COL_DESIGNATION, ligne["designation"])
        _p._ecrit(ws_dst, r, _p.COL_UNITE_REF, ligne["unite_ref"])
        if ligne["poids"] is not None:
            _p._ecrit(ws_dst, r, _p.COL_POIDS_REF, ligne["poids"])
        _p._ecrit(ws_dst, r, _p.COL_FOURNISSEUR, ligne["fournisseur"])
        _p._ecrit(ws_dst, r, _p.COL_COND, ligne["cond"])
        _p._ecrit(ws_dst, r, _p.COL_DESIG_FOURN, ligne["desig_fourn"])
        _p._ecrit(ws_dst, r, _p.COL_REF, ligne["ref"])
        _p._ecrit(ws_dst, r, _p.COL_PRIX_REF, ligne["prix_ref"])
        _p._ecrit(ws_dst, r, _p.COL_UNITE_CMD, ligne["unite_cmd"])
        _p._ecrit(ws_dst, r, _p.COL_PRIX_CMD, ligne["prix_cmd"])
        _p._ecrit(ws_dst, r, _p.COL_LOCAL, ligne["local"])
        _p._ecrit(ws_dst, r, _p.COL_BIO, ligne["bio"])
        _p._ecrit(ws_dst, r, COL_CIRCUIT_COURT, ligne["circuit_court"])
        _p._ecrit(ws_dst, r, _p.COL_LABEL, ligne["label"])
        _p._ecrit(ws_dst, r, _p.COL_ORIGINE, ligne["origine"])
        for nom in _p.ALLERGENES:
            _p._ecrit(ws_dst, r, _p.COL_GLUTEN + _p.ALLERGENES.index(nom), ligne["allergenes"][nom])
        _p._ecrit(ws_dst, r, _p.COL_TVA, ligne["tva"])

    if lignes:
        _p._applique_grille_complete(ws_dst, 3, 2 + len(lignes))

    dimensions_feuilles = notes_excel.recalcule_toutes_les_notes(wb_dst, _dimensions_commentaire)
    tampon = io.BytesIO()
    wb_dst.save(tampon)
    conteudo = notes_excel.corrige_ancrage_apres_sauvegarde(tampon.getvalue(), dimensions_feuilles)
    if hasattr(chemin_sortie, "write"):
        chemin_sortie.seek(0)
        chemin_sortie.truncate()
        chemin_sortie.write(conteudo)
        chemin_sortie.seek(0)
    else:
        with open(chemin_sortie, "wb") as f:
            f.write(conteudo)
    return len(lignes)


def transforme_occitalim(chemin_source, chemin_sortie):
    """Transforme un fichier Occit'Alim ("matrix supplier product", voir
    `mapping_colonnes_occitalim.md`) en fichier canonique. `chemin_source` : chemin disque ou
    objet fichier (bytes). `chemin_sortie` : chemin disque ou objet fichier ouvert en écriture
    binaire (ex. `io.BytesIO()`, pour un usage Streamlit en mémoire)."""
    wb_source = openpyxl.load_workbook(chemin_source, data_only=True)
    ws_source = wb_source.worksheets[0]

    colonnes = _trouve_colonnes(ws_source, CHAMPS_SOURCE)
    manquantes = [cle for cle, col in colonnes.items() if col is None]
    if manquantes:
        raise CauseFormatInvalide(
            "COLONNE_OBLIGATOIRE_ABSENTE",
            f"Colonne(s) source introuvable(s) pour {manquantes}",
            onglet=ws_source.title, colonne=", ".join(manquantes), cellule="ligne 1",
        )

    lignes = []
    for r in range(2, ws_source.max_row + 1):
        designation = ws_source.cell(row=r, column=colonnes["designation"]).value
        prix_ref = ws_source.cell(row=r, column=colonnes["prix_facturation"]).value
        if not designation or not isinstance(prix_ref, (int, float)):
            # Ignore toute ligne sans désignation, ou dont le prix n'est pas un nombre — ce
            # fichier source (CONSIGNES) a une ligne 2 de description métier (texte libre dans
            # chaque colonne), pas une ligne de données ; cette vérification l'ignore sans
            # dépendre d'un numéro de ligne fixe (un vrai fichier catalogue pourrait démarrer
            # ses données dès la ligne 2).
            continue

        unite_ref = _unite_reference(
            ws_source.cell(row=r, column=colonnes["unite_facturation"]).value
        )
        ratio = ws_source.cell(row=r, column=colonnes["ratio_facturation_commande"]).value
        cond_brut = ws_source.cell(row=r, column=colonnes["conditionnement"]).value
        unite_cmd, cond_final = _unite_et_conditionnement_commande(unite_ref, cond_brut, ratio)
        prix_cmd = prix_ref * ratio if (prix_ref is not None and ratio is not None) else prix_ref

        poids_g = ws_source.cell(row=r, column=colonnes["poids_piece_g"]).value
        poids_kg = (poids_g / 1000) if (unite_ref == "PC" and poids_g) else None

        bio, circuit_court, label = _bio_circuit_court_label(
            ws_source.cell(row=r, column=colonnes["certification"]).value
        )
        origine, local = _origine_et_local(
            ws_source.cell(row=r, column=colonnes["origine"]).value
        )

        lignes.append({
            "marche": ws_source.cell(row=r, column=colonnes["marche"]).value,
            "lot": ws_source.cell(row=r, column=colonnes["lot"]).value,
            "designation": designation,
            "unite_ref": unite_ref,
            "poids": poids_kg,
            "fournisseur": ws_source.cell(row=r, column=colonnes["fournisseur"]).value,
            "cond": cond_final,
            "desig_fourn": ws_source.cell(row=r, column=colonnes["desig_fournisseur"]).value,
            "ref": ws_source.cell(row=r, column=colonnes["reference"]).value,
            "prix_ref": prix_ref,
            "unite_cmd": unite_cmd,
            "prix_cmd": prix_cmd,
            "local": local,
            "bio": bio,
            "circuit_court": circuit_court,
            "label": label,
            "origine": origine,
            "allergenes": _allergenes(
                ws_source.cell(row=r, column=colonnes["allergenes"]).value
            ),
            "tva": ws_source.cell(row=r, column=colonnes["tva"]).value,
        })

    lignes.sort(key=lambda l: (
        _normalise(l["fournisseur"]), _normalise(l["marche"]), _normalise(l["lot"]),
    ))

    return _ecrit_classeur_occitalim(lignes, chemin_sortie)
