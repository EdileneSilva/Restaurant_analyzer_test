"""
Prétraitement — marché Vienne (AGAPE 86, groupement de commandes 2026-2028), IA-196.

Premier jet : PAS encore branché sur pretraitement_auto (détection automatique), ni déplacé
dans pret_pour_audit/ — à réviser résultat par résultat d'abord (comme a_formater_transforme/,
voir CLAUDE.md). « Marché » reste vide partout : pas récupérable depuis la source, en attente
d'un retour du métier (décidé explicitement avec l'utilisatrice).

Sept familles de fichiers sources (dossier vienne/, copie locale de
TR__Intégration_marché_Vienne/ — jamais poussé sur git, *.xlsx/*.xls sont dans .gitignore),
chacune avec sa propre fonction `_lignes_xxx` qui lit un fichier source et renvoie une liste de
« lignes » (dicts avec les mêmes clés que pretraitement.ecrit_classeur_canonique attend) :
  - porc fermier (BPU PORC FERMIER LOT 2 + BPU PORC LOT 1) : prix = dernière colonne de date
    non nulle/non vide ; Lot tiré du titre au-dessus de l'en-tête (secteur/sous-lot retirés).
  - laitiers : deux sous-familles distinctes (voir mapping_colonnes_vienne.md) —
    "industrielle" (un en-tête par feuille) et "fermière zonée" (plusieurs sections empilées
    dans une même feuille, une par secteur).
  - épicerie : 5 fournisseurs, en-tête commun mais Désignation fournisseur/Conditionnement/
    Origine extraits différemment selon le fournisseur (texte libre).
  - surgelés : 5 fournisseurs (dont 2 en .xls, lus via xlrd) — 2 variantes, avec ou sans
    colonne Conditionnement dédiée.
  - charcuterie / viande : une feuille par mois/trimestre (jamais plusieurs dates dans une
    même feuille) — on choisit la feuille dont la date réelle "Tarif du X au Y" est la plus
    récente, PAS son nom (un nom de feuille peut être erroné, voir n°196-1 plus bas).
"""

import io
import os
import re
from datetime import datetime
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation

import openpyxl
import xlrd

import notes_excel
import pretraitement as pt
from causes_format import CauseFormatInvalide

DOSSIER_ENTREE = "vienne"
DOSSIER_SORTIE = "vienne_transforme"

# pretraitement.py ne définit pas de constante pour cette colonne (jamais utilisée par REGAL) —
# "Nombre de pièces dans conditionnement" est bien la colonne 6 de l'en-tête canonique
# (pt.ENTETES), entre Poids à l'unité de référence (5) et Fournisseur 1 (7).
COL_NB_PIECES = 6


def _normalise(texte):
    """Comme pt._normalise, mais en plus réduit tout run d'espaces/retours à la ligne à un
    seul espace — nécessaire ici car beaucoup d'en-têtes sources sont multi-lignes
    ("Sous\\n lot", "Prix U. \\nH.T") alors que pt._normalise ne touche pas aux \\n."""
    return re.sub(r"\s+", " ", pt._normalise(texte)).strip()


RE_LOT_NUM = re.compile(r"\blot\s*0*(\d+)", re.I)

# Les 5 zones géographiques confirmées dans ce marché (map_zones.py, voir conversation) —
# retirées du Lot qu'elles soient précédées de "secteur", d'un tiret, des deux ou de rien du
# tout (ex: "SUD VIENNE" collé directement après la description, sans séparateur). Ordre
# important : "sud est vienne" avant "sud vienne" pour que l'alternative la plus longue gagne.
RE_ZONE_CONNUE = re.compile(
    r"\s*-?\s*(secteur\s+)?"
    r"(nord[\s-]vienne|sud[\s-]est[\s-]vienne|sud[\s-]vienne|poitiers[\s-]centre|poitiers[\s-]est)\b\.?",
    re.I,
)


def formate_lot(titre):
    """'LOT 2-1 PRODUIT FERMIER SECTEUR NORD VIENNE' -> 'lot 02 - produit fermier'
    'LOT 2-4 PRODUIT FERMIER SUD VIENNE' -> 'lot 02 - produit fermier' (zone collée, sans tiret)
    'LOT 1 OFFRE CONVENTIONNELLE' -> 'lot 01 - offre conventionnelle'
    ['LOT 4', 'YAOURTS'] -> 'lot 04 - yaourts'
    'LOT 9-2  YAOURTS FERMIERS - POITIERS CENTRE' -> 'lot 09 - yaourts fermiers'
    Règle confirmée le 2026-11-26 : enlève le numéro de sous-lot après le premier tiret, puis
    une des 5 zones connues (RE_ZONE_CONNUE) où qu'elle apparaisse — avec ou sans tiret ou
    "secteur" devant. Garde un filet de sécurité générique (2e tiret / mot "secteur") pour une
    zone qui ne serait pas dans la liste connue."""
    if not titre:
        return None
    texte = " ".join(str(t) for t in titre if t) if isinstance(titre, (list, tuple)) else str(titre)
    m = RE_LOT_NUM.search(texte)
    if not m:
        return None
    numero = int(m.group(1))
    reste = texte[m.end():]
    reste = re.sub(r"^\s*-\s*\d*\s*", "", reste)
    reste = RE_ZONE_CONNUE.sub("", reste)
    reste = re.split(r"\s-\s", reste, maxsplit=1)[0]  # filet de sécurité : 2e tiret = zone inconnue
    reste = re.split(r"\bsecteur\b", reste, flags=re.I)[0]
    description = reste.strip(" -:()").strip().lower()
    # "Lot" et la 1ère lettre après le tiret en majuscule — demandé le 2026-11-26, esthétique.
    if description:
        description = description[0].upper() + description[1:]
        return f"Lot {numero:02d} - {description}"
    return f"Lot {numero:02d}"


RE_BIO = re.compile(r"\bbio(?:logique)?\b", re.I)


def contient_bio(*textes):
    """Mot 'bio' isolé dans n'importe lequel des textes -> 'X'. Règle confirmée le 2026-11-26 :
    le texte source n'est jamais modifié, Bio est juste une colonne à part."""
    for t in textes:
        if t and RE_BIO.search(str(t)):
            return "X"
    return None


def arrondit_prix(valeur):
    """2 décimales, arrondi classique (half up) — demandé le 2026-11-26, PAS l'arrondi
    "au plus proche pair" par défaut de round() Python (round(2.005, 2) == 2.0, pas 2.01)."""
    if valeur is None or isinstance(valeur, str):
        return valeur
    try:
        return float(Decimal(str(valeur)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    except (InvalidOperation, ValueError, TypeError):
        return valeur


def _ligne_base(**kw):
    base = {
        "marche": None, "lot": None, "designation": None, "unite_ref": None, "poids": None,
        "nb_pieces": None,
        "commentaire_unite": None, "fournisseur": None, "cond": None, "desig_fourn": None,
        "ref": None, "prix_ref": None, "unite_cmd": None, "prix_cmd": None, "local": None,
        "bio": None, "label": None, "origine": None, "commentaire_origine": None,
        "allergenes": {nom: None for nom in pt.ALLERGENES}, "tva": None,
        "signale": False,
    }
    base.update(kw)
    base["prix_ref"] = arrondit_prix(base["prix_ref"])
    base["prix_cmd"] = arrondit_prix(base["prix_cmd"])
    return base


_COULEUR_LIGNE_SOURCE_ROUGE = "FFFF0000"


def _ligne_rouge_dans_la_source(ws, r, col_min=1, col_max=None):
    """Reproduit un marquage visuel déjà présent dans le fichier source (ex: Pomona
    Episaveurs LOT 2, lignes "ARRET FOURNISSEUR" — toute la ligne source est en rouge vif) —
    demandé le 2026-11-26 : les données de ces lignes sont réelles (pas inventées), seul le
    signalement visuel manquait dans la sortie."""
    for c in range(col_min, (col_max or ws.max_column) + 1):
        fill = ws.cell(row=r, column=c).fill
        rgb = fill.fgColor.rgb if fill and fill.fgColor else None
        if rgb == _COULEUR_LIGNE_SOURCE_ROUGE:
            return True
    return False


def _trouve_ligne(ws, mots_cles, ligne_initiale=1, max_lignes=30):
    """Trouve la ligne d'en-tête en cherchant des mots-clés normalisés — la position varie
    d'une feuille à l'autre (lignes de cotation/avertissement insérées avant), donc jamais de
    numéro de ligne fixe."""
    cible = {_normalise(t) for t in mots_cles}
    limite = min(ligne_initiale + max_lignes, ws.max_row)
    for r in range(ligne_initiale, limite + 1):
        valeurs = {_normalise(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)}
        if cible <= valeurs:
            return r
    return None


def _trouve_colonne(ws, ligne, cible, contient=False):
    cible_norm = _normalise(cible)
    for c in range(1, ws.max_column + 1):
        texte = _normalise(ws.cell(row=ligne, column=c).value)
        if not texte:
            continue
        if (cible_norm in texte) if contient else (texte == cible_norm):
            return c
    return None


def _derniere_valeur_non_nulle(ws, r, colonnes):
    """La règle confirmée partout dans ce marché : toujours la DERNIÈRE date remplie et
    différente de zéro, jamais une date fixe partagée entre fichiers/fournisseurs."""
    valeur = None
    for c in colonnes:
        v = ws.cell(row=r, column=c).value
        if isinstance(v, str):
            continue  # ex: "TNO (M)" (Œufs) — un espace réservé, pas un prix
        if v not in (None, "") and v != 0:
            valeur = v
    return valeur


def _titre_lot_au_dessus(ws, ligne_entete, max_colonnes=8):
    """Cherche, dans les lignes au-dessus de l'en-tête, la première cellule qui commence par
    "LOT N" — peut être une seule cellule ('LOT 2-1 PRODUIT FERMIER...') ou deux cellules
    côte à côte ('LOT 4' | 'YAOURTS')."""
    for r in range(1, ligne_entete):
        for c in range(1, min(max_colonnes, ws.max_column) + 1):
            v = ws.cell(row=r, column=c).value
            if v and RE_LOT_NUM.search(str(v).strip()):
                v2 = ws.cell(row=r, column=c + 1).value
                return [v, v2] if v2 else v
    return None


# --- 1. BPU PORC FERMIER LOT 2 + BPU PORC LOT 1 ------------------------------------------------
# Même structure pour les deux : Sous lot | Référence produit | DESIGNATION DE LA MARCHANDISE |
# Quantités en KG | [...cotation/coefficient...] | Prix <...> HT au <date> (x N, prefixe de
# colonne de prix différent entre les deux : "prix ht au" vs "prix du kg ht au").

def _lignes_porc(chemin, fournisseur, prefixe_prix):
    """Renvoie une liste (nom_onglet, lignes) — un onglet de sortie par onglet source, pour
    garder les zones séparées (ex: RESALIS a 4 onglets/zones)."""
    wb = openpyxl.load_workbook(chemin, data_only=True)
    onglets = []
    for nom_onglet in wb.sheetnames:
        ws = wb[nom_onglet]
        ligne_entete = _trouve_ligne(ws, ["sous lot", "designation de la marchandise"])
        if ligne_entete is None:
            continue
        lot = formate_lot(_titre_lot_au_dessus(ws, ligne_entete, max_colonnes=1))
        col_ref = _trouve_colonne(ws, ligne_entete, "reference produit")
        col_design = _trouve_colonne(ws, ligne_entete, "designation de la marchandise")
        col_prix = [c for c in range(1, ws.max_column + 1)
                    if _normalise(ws.cell(row=ligne_entete, column=c).value).startswith(prefixe_prix)]
        lignes = []
        r = ligne_entete + 1
        while r <= ws.max_row:
            designation = ws.cell(row=r, column=col_design).value
            if not designation:
                break  # fin du bloc de produits (jamais de trou interne, vu sur les vrais fichiers)
            prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
            lignes.append(_ligne_base(
                lot=lot, designation=designation, unite_ref="KG", fournisseur=fournisseur,
                desig_fourn=designation, ref=ws.cell(row=r, column=col_ref).value,
                prix_ref=prix_valeur, unite_cmd="KG", prix_cmd=prix_valeur, bio=contient_bio(designation),
            ))
            r += 1
        onglets.append((nom_onglet, lignes))
    return onglets


# --- 2. Laitiers : sous-famille "industrielle" -------------------------------------------------
# Sous lot | DESIGNATION DE LA MARCHANDISE | Unité | Quantités souscrites | Référence | Marque |
# Identité du produit | GRAMMAGE | [COTATION SNM|Coefficient appliqué] | Prix U. H.T |
# [cotation + PRIX HT AU <date> + cotation publiée] x N — une feuille par LOT, titre "LOT N" /
# "CATEGORIE" sur 2 cellules juste au-dessus.

def unite_reference_laitiers(unite_brute):
    norm = _normalise(unite_brute)
    if norm == "kg":
        return "KG"
    if norm == "litre":
        return "L"
    return "PC"  # "unité", "lot", "500g", vide (confirmé = pièce, ex: Sysco)...


RE_GRAMMAGE = re.compile(r"(\d+[.,]?\d*)\s*(kg|gr?s?)\b", re.I)


def grammage_vers_kg(texte):
    """'125 g' / '10 grs' / '5 kg' / '500 grs' / '30g' -> kg. Ne s'applique qu'aux lignes où
    l'unité de référence finit en PC (voir unite_reference_laitiers) — confirmé le
    2026-11-26 : "le grammage est le poids à l'unité de référence SI le prix est par
    pièce/unité, pas par kilo" ; donc jamais utilisé pour les lignes KG/L, même si leur
    GRAMMAGE contient une unité de masse (ex: beurre motte 5kg vendu au kg)."""
    if not texte:
        return None
    m = RE_GRAMMAGE.search(str(texte))
    if not m:
        return None
    valeur = float(m.group(1).replace(",", "."))
    unite = m.group(2).lower()
    return valeur if unite == "kg" else valeur / 1000


def _lignes_laitiers_industrielle(chemin, fournisseur):
    """Renvoie (nom_onglet, lignes) — un onglet de sortie par LOT source (ex: Passion Froid a
    LOT 1/3/7 sur des onglets séparés)."""
    wb = openpyxl.load_workbook(chemin, data_only=True)
    onglets = []
    for nom_onglet in wb.sheetnames:
        ws = wb[nom_onglet]
        ligne_entete = _trouve_ligne(ws, ["sous lot", "designation de la marchandise", "unite"])
        if ligne_entete is None:
            continue
        lot = formate_lot(_titre_lot_au_dessus(ws, ligne_entete))
        col_design = _trouve_colonne(ws, ligne_entete, "designation de la marchandise")
        col_unite = _trouve_colonne(ws, ligne_entete, "unite")
        col_ref = _trouve_colonne(ws, ligne_entete, "reference")
        col_identite = _trouve_colonne(ws, ligne_entete, "identite du produit")
        col_grammage = _trouve_colonne(ws, ligne_entete, "grammage")
        col_prix = [c for c in range(1, ws.max_column + 1)
                    if _normalise(ws.cell(row=ligne_entete, column=c).value).startswith("prix ht au")]

        lignes = []
        r = ligne_entete + 1
        while r <= ws.max_row:
            designation = ws.cell(row=r, column=col_design).value
            if not designation:
                break
            unite_brute = ws.cell(row=r, column=col_unite).value
            unite_ref = unite_reference_laitiers(unite_brute)
            identite = ws.cell(row=r, column=col_identite).value if col_identite else None
            poids = None
            if unite_ref == "PC" and col_grammage:
                poids = grammage_vers_kg(ws.cell(row=r, column=col_grammage).value)
            prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
            lignes.append(_ligne_base(
                lot=lot, designation=designation, unite_ref=unite_ref, poids=poids,
                fournisseur=fournisseur, desig_fourn=identite or designation,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_valeur,
                bio=contient_bio(designation, identite),
            ))
            r += 1
        onglets.append((nom_onglet, lignes))
    return onglets


# --- 2bis. Fichier isolé PRIX OEUFS NOVEMBRE 2026.xlsx -----------------------------------------
# Même en-tête que la sous-famille "industrielle", mais GRAMMAGE est un code calibre+conditionnement
# ("53/63 x90") et pas un poids nu — règle confirmée le 2026-11-26 : premier nombre / 1000 = poids,
# "xN" = conditionnement, prix de commande = prix unitaire x N. Hors de ce motif exact (ex: "<53x150",
# "6 x (90 g x 10)"), on ne devine rien : poids/conditionnement restent vides pour relecture.

RE_OEUFS_CALIBRE = re.compile(r"^\s*(\d+)\s*/\s*\d+\s*x\s*(\d+)\s*$", re.I)


def _lignes_oeufs(chemin, fournisseur_col="Marque"):
    wb = openpyxl.load_workbook(chemin, data_only=True)
    ws = wb[wb.sheetnames[0]]
    ligne_entete = _trouve_ligne(ws, ["sous lot", "designation de la marchandise", "unite"])
    lot = formate_lot(_titre_lot_au_dessus(ws, ligne_entete))
    col_design = _trouve_colonne(ws, ligne_entete, "designation de la marchandise")
    col_unite = _trouve_colonne(ws, ligne_entete, "unite")
    col_ref = _trouve_colonne(ws, ligne_entete, "reference")
    col_marque = _trouve_colonne(ws, ligne_entete, "marque")
    col_identite = _trouve_colonne(ws, ligne_entete, "identite du produit")
    col_grammage = _trouve_colonne(ws, ligne_entete, "grammage")
    col_prix = [c for c in range(1, ws.max_column + 1)
                if _normalise(ws.cell(row=ligne_entete, column=c).value).startswith("prix ht au")]

    lignes = []
    r = ligne_entete + 1
    while r <= ws.max_row:
        designation = ws.cell(row=r, column=col_design).value
        if not designation:
            break
        identite = ws.cell(row=r, column=col_identite).value if col_identite else None
        prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
        grammage_brut = ws.cell(row=r, column=col_grammage).value if col_grammage else None
        m = RE_OEUFS_CALIBRE.match(str(grammage_brut).strip()) if grammage_brut else None
        poids = cond = None
        prix_cmd = prix_valeur
        if m:
            poids = int(m.group(1)) / 1000
            n = int(m.group(2))
            cond = f"x{n}"
            prix_cmd = round(prix_valeur * n, 4) if prix_valeur else None
        lignes.append(_ligne_base(
            lot=lot, designation=designation, unite_ref="PC", poids=poids,
            fournisseur=ws.cell(row=r, column=col_marque).value if col_marque else fournisseur_col,
            cond=cond, desig_fourn=identite or designation,
            ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
            prix_ref=prix_valeur, unite_cmd=cond or "PC", prix_cmd=prix_cmd,
            bio=contient_bio(designation, identite),
        ))
        r += 1
    return [(ws.title, lignes)]


# --- 3. Laitiers : sous-famille "fermière zonée" ------------------------------------------------
# Plusieurs sections empilées DANS LA MÊME feuille, chacune : titre ("LOT 9-1 YAOURTS FERMIERS -
# SECTEUR NORD VIENNE") + en-tête + ~5 lignes de produit. SOUS-LOT | LIBELLE DE L'ARTICLE |
# UNITE prix au | QUANTITE PREVISIONNELLE ANNUELLE | REFERENCE de l'article | DESIGNATION DU
# PRODUIT (marque-libellé) | COTATION SNM | Prix Unitaire HT | [cotation+PRIX HT AU+cotation] x N

def _lignes_laitiers_zone(chemin, fournisseur):
    """Chaque section empilée (une par zone/secteur) devient son PROPRE onglet de sortie,
    nommé d'après son titre d'origine — demandé le 2026-11-26 : une fois la zone retirée du
    Lot (formate_lot), deux sections du même fichier partagent le même Lot ; sans onglets
    séparés leurs lignes se mélangeraient en doublons indiscernables."""
    wb = openpyxl.load_workbook(chemin, data_only=True)
    onglets = []
    for nom_onglet in wb.sheetnames:
        ws = wb[nom_onglet]
        r = 1
        while r <= ws.max_row:
            v1 = ws.cell(row=r, column=1).value
            if not (v1 and RE_LOT_NUM.search(str(v1).strip())):
                r += 1
                continue
            titre_section = str(v1).strip()
            m_sub = re.match(r"^\s*(lot\s*\d+(?:-\d+)?)\b", titre_section, re.I)
            nom_onglet_section = m_sub.group(1).upper() if m_sub else titre_section
            lot = formate_lot(v1)
            ligne_entete = _trouve_ligne(ws, ["sous-lot", "libelle de l'article"], ligne_initiale=r, max_lignes=8)
            if ligne_entete is None:
                r += 1
                continue
            col_libelle = _trouve_colonne(ws, ligne_entete, "libelle de l'article")
            col_design_produit = _trouve_colonne(ws, ligne_entete, "designation du produit", contient=True)
            col_unite = _trouve_colonne(ws, ligne_entete, "unite", contient=True)
            col_ref = _trouve_colonne(ws, ligne_entete, "reference de l'article")
            col_prix = [c for c in range(1, ws.max_column + 1)
                        if _normalise(ws.cell(row=ligne_entete, column=c).value).startswith("prix ht au")]

            lignes = []
            r2 = ligne_entete + 1
            while r2 <= ws.max_row:
                libelle = ws.cell(row=r2, column=col_libelle).value
                if not libelle:
                    break
                unite_brute = ws.cell(row=r2, column=col_unite).value if col_unite else None
                unite_ref = unite_reference_laitiers(unite_brute)
                desig_produit = ws.cell(row=r2, column=col_design_produit).value if col_design_produit else None
                prix_valeur = _derniere_valeur_non_nulle(ws, r2, col_prix)
                lignes.append(_ligne_base(
                    lot=lot, designation=libelle, unite_ref=unite_ref, fournisseur=fournisseur,
                    desig_fourn=desig_produit or libelle,
                    ref=ws.cell(row=r2, column=col_ref).value if col_ref else None,
                    prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_valeur,
                    bio=contient_bio(libelle, desig_produit),
                ))
                r2 += 1
            onglets.append((nom_onglet_section, lignes))
            r = r2
    return onglets


# --- 4. Épicerie ---------------------------------------------------------------------------
# Sous lot | DESIGNATION DE LA MARCHANDISE | Unité | Quantités souscrites | Référence | Marque |
# [Désignation du produit|Identité du produit|Désignation de l'article] |
# [PRIX HT AU <date> (+"prix du conditionnement..." pour Pomona) | TARIFS AU <date> (Pro A Pro)] x N

COND_KEYWORDS_RE = re.compile(
    r"^(bte|boite|boîte|pch|col|sea|seau|bid|bidon|sac|btl|bouteille|plst|stick|distrib|"
    r"doypack|coupelle|gourde|etui|carton|barquette|sachet|paq|paquet|pet|bib|vp|crt|s/v)",
    re.I,
)
QTY_CODE_RE = re.compile(r"^\(?\d+[,.]?\d*(/\d+)?\s*(g|kg|l|cl|ml)?(x\d+)?\)?,?$", re.I)
RE_TG_ORIGINE = re.compile(r"origine\s*:\s*([a-zàâäéèêëïîôöùûüç\- ]+)", re.I)
RE_TG_VENDU_PAR = re.compile(r"vendu par\s+(.+?)(?:\s+poids net|\s+origine|$)", re.I)


RE_FC_CARTON = re.compile(r"(\d+[.,]?\d*)\s*(kg|g)\s*\(?\s*crt\s*\*\s*(\d+)\)?", re.I)


def analyse_conditionnement_carton(cond):
    """France Culinaire : 'SEAU DE 800G(CRT*6)' -> ('carton', 4.8 kg) — poids de l'unité
    nommée avant "CRT" (ex: 800g) multiplié par le nombre après "CRT*". Demandé le
    2026-11-26 : Unité/Prix de commande doivent refléter ce calcul (prix au kg x 4,8), pas
    rester un simple copier du prix de référence. Hors de ce motif exact, renvoie (None, None)
    (pas de conversion inventée)."""
    if not cond:
        return None, None
    m = RE_FC_CARTON.search(cond)
    if not m:
        return None, None
    valeur = float(m.group(1).replace(",", "."))
    unite = m.group(2).lower()
    n = int(m.group(3))
    peso_kg = valeur if unite == "kg" else valeur / 1000
    return "carton", round(peso_kg * n, 4)


def decoupe_france_culinaire(texte):
    """Extrait le conditionnement mais NE TOUCHE PAS au texte de Désignation fournisseur —
    demandé le 2026-11-26 : l'info extraite ne doit jamais disparaître du texte source."""
    if not texte or "-" not in texte:
        return texte, None
    cond = texte.rsplit("-", 1)[-1].strip()
    return texte, cond


def decoupe_pro_a_pro(texte):
    if not texte or " - " not in texte:
        return texte, None
    cond, _reste = texte.split(" - ", 1)
    return texte, cond.strip()


_SUBSTITUTIONS_COND_POMONA = {"doypack": "sachet", "bte": "boite", "pch": "poche"}


def _traduit_abreviations_cond(cond):
    if not cond:
        return cond
    # "A10" et "3/1" sont le même format de boîte, "3/1" plus connu — demandé le 2026-11-26,
    # substitution AVANT le découpage par mot car "A10" est parfois collé ("A10x6").
    cond = re.sub(r"a10", "3/1", cond, flags=re.I)
    return " ".join(_SUBSTITUTIONS_COND_POMONA.get(p.lower(), p) for p in cond.split())


RE_AGXN = re.compile(r"\s*(\d+[.,]?\d*)\s*(g|kg)\s*x\s*(\d+)\s*", re.I)


def analyse_cond_agxn(cond):
    """'20Gx180' / '30Gx120' -> (poids_unitaire_kg, n) — UNIQUEMENT quand le conditionnement
    est PUREMENT ce motif (aucun mot de contenant devant, ex: pas 'sachet 2KGx4') : demandé le
    2026-11-27, ce motif nu signale une Unité d'origine générique (carton/barquette) à
    préciser, alors qu'un mot de contenant déjà identifié (sachet/sac/poche...) ne doit pas
    être remplacé. None, None si le motif ne couvre pas tout le texte."""
    if not cond:
        return None, None
    m = RE_AGXN.fullmatch(cond)
    if not m:
        return None, None
    valeur = float(m.group(1).replace(",", "."))
    unite = m.group(2).lower()
    poids_unitaire_kg = valeur if unite == "kg" else valeur / 1000
    return poids_unitaire_kg, int(m.group(3))


RE_POIDS_PIECE = re.compile(r"(\d+[.,]?\d*)\s*(kg|g)", re.I)


def poids_piece_depuis_cond(cond):
    """Poids d'UNE pièce en kg, trouvé n'importe où dans le texte de conditionnement (ex:
    'boite 115Gx24' -> 0.115, jamais multiplié par le nombre de pièces par boîte/carton) —
    demandé le 2026-11-27 : ce poids est écrit dans le conditionnement même quand un mot de
    contenant (boite/sachet/poche...) précède le motif numérique, donc même quand
    analyse_cond_agxn (qui exige l'absence totale de ce mot) ne s'applique pas."""
    if not cond:
        return None
    m = RE_POIDS_PIECE.search(cond)
    if not m:
        return None
    valeur = float(m.group(1).replace(",", "."))
    unite = m.group(2).lower()
    return round(valeur if unite == "kg" else valeur / 1000, 4)


RE_POMONA_QTD = re.compile(r"(\d+[.,]?\d*)\s*(kg|g|l|cl|ml)\s*(?:x\s*(\d+))?", re.I)
RE_AB = re.compile(r"^\s*(\d+/\d+)\s*$")
RE_POMONA_CAISSE_AB = re.compile(r"(\d+/\d+)\s*(?:x\s*(\d+))?", re.I)


def formate_unite_caisse(valeur):
    """'5/1' -> 'boite 5/1' — demandé le 2026-11-26 : un code caisse type a/b est toujours une
    boîte, même sans le mot "bte"/"boite" à côté."""
    if valeur is None:
        return valeur
    m = RE_AB.match(str(valeur))
    return f"boite {m.group(1)}" if m else valeur


def analyse_conditionnement_pomona(cond):
    """'sachet 2KGx4' -> ('sachet', 8 kg, facteur_est_un_poids) ; 'sac 500Gx6' -> ('sac', 3 kg) ;
    'sea 4,75KG' (sans multiplicateur) -> ('sea', 4.75 kg). 'boite 5/1x3' (code caisse a/b,
    demandé le 2026-11-26) -> ('boite 5/1', 3) — le facteur est alors un simple compte de
    pièces, pas un poids, mais sert pareil à multiplier le prix de référence. Rien de
    reconnaissable -> (container_brut, None), pas de conversion inventée."""
    if not cond:
        return None, None
    m = RE_POMONA_QTD.search(cond)
    if m:
        valeur = float(m.group(1).replace(",", "."))
        unite = m.group(2).lower()
        n = int(m.group(3)) if m.group(3) else 1
        if unite in ("kg", "g"):
            peso_kg = valeur if unite == "kg" else valeur / 1000
            return cond.split()[0], round(peso_kg * n, 4)
    m2 = RE_POMONA_CAISSE_AB.search(cond)
    if m2:
        n = int(m2.group(2)) if m2.group(2) else 1
        return f"boite {m2.group(1)}", n
    return (cond.split()[0] if cond.split() else None), None


def decoupe_pomona(texte):
    """Le conditionnement : si le motif identifié contient des parenthèses, on ne garde QUE ce
    qu'il y a dedans (demandé le 2026-11-26 — une marque collée juste après, ex:
    '(pch 4KGx3)Soulie', disparaissait mal avant ; isoler les parenthèses règle aussi ce cas).
    Sinon (pas de parenthèses, ex: 'bte 5/1x3 Daucy') on garde l'ancienne heuristique (dernier
    mot sans chiffre = marque, à enlever)."""
    if not texte:
        return texte, None
    mots = texte.split()
    idx_cond = None
    for i, p in enumerate(mots):
        mot_nettoye = p.strip("(),")
        # un nombre NU (ex: "4" dans "Cocktail 4 frt preserv...") ne compte pas comme début
        # de conditionnement — seulement un code avec fraction/unité/multiplicateur (ex:
        # "5/1x3", "2KGx4") ; sinon "4" tout seul déclenchait un faux début (vu le 2026-11-27).
        if COND_KEYWORDS_RE.match(mot_nettoye) or (
            any(ch.isdigit() for ch in p) and QTY_CODE_RE.match(p) and not p.isdigit()
        ):
            idx_cond = i
            break
    if idx_cond is None:
        return texte, None
    reste_texte = " ".join(mots[idx_cond:])
    m_parentheses = re.search(r"\(([^)]*)\)", reste_texte)
    if m_parentheses:
        cond = m_parentheses.group(1).strip()
    else:
        reste = mots[idx_cond:]
        if reste and not any(ch.isdigit() for ch in reste[-1]):
            cond = " ".join(reste[:-1])
        else:
            cond = " ".join(reste)
    return texte, _traduit_abreviations_cond(cond or None)


def decoupe_transgourmet(texte):
    if not texte:
        return texte, None, None
    origine_val = None
    m = RE_TG_ORIGINE.search(texte)
    if m:
        origine_val = m.group(1).strip().rstrip(".")
    cond = None
    m2 = RE_TG_VENDU_PAR.search(texte)
    if m2:
        cond = m2.group(1).strip()
    return texte, cond, origine_val


STYLES_EPICERIE = {
    "france_culinaire": decoupe_france_culinaire,
    "pro_a_pro": decoupe_pro_a_pro,
    "pomona": decoupe_pomona,
}


def _est_entete_prix_periode(valeur):
    """Un en-tête de colonne 'prix daté' — reconnaît les variantes vues chez Pomona Episaveurs
    au-delà de 'PRIX HT AU...' : 'PRIX AU...' (LOT 9, LOT 17 — 'HT' omis), 'PRIX UNITAIRE
    AU...' (LOT 11), 'Prix U. H.T' (LOT 14 — même libellé générique répété sans date dans
    l'en-tête). Exclut explicitement la colonne-sœur 'prix (ht) du conditionnement' (sinon elle
    serait aussi comptée comme prix de référence) — demandé le 2026-11-27, après avoir constaté
    que ces 4 lots ressortaient avec des prix vides."""
    n = _normalise(valeur)
    if not n or "conditionnement" in n:
        return False
    return n.startswith(("prix ht au", "tarifs au", "prix au", "prix unitaire au", "prix u. h.t", "prix u.h.t"))


def _lignes_epicerie(chemin, fournisseur, style):
    """Un onglet de sortie par LOT source (chaque fournisseur a plusieurs onglets LOT)."""
    wb = openpyxl.load_workbook(chemin, data_only=True)
    onglets = []
    for nom_onglet in wb.sheetnames:
        ws = wb[nom_onglet]
        ligne_entete = _trouve_ligne(ws, ["sous lot", "designation de la marchandise", "unite"])
        if ligne_entete is None:
            continue
        lot = formate_lot(_titre_lot_au_dessus(ws, ligne_entete))
        col_design = _trouve_colonne(ws, ligne_entete, "designation de la marchandise")
        col_unite = _trouve_colonne(ws, ligne_entete, "unite")
        col_ref = _trouve_colonne(ws, ligne_entete, "reference")
        col_identite = None
        for cible in ("designation du produit", "identite du produit", "designation de l'article"):
            col_identite = _trouve_colonne(ws, ligne_entete, cible)
            if col_identite:
                break
        col_prix = [c for c in range(1, ws.max_column + 1)
                    if _est_entete_prix_periode(ws.cell(row=ligne_entete, column=c).value)]
        col_prix_cond = {}
        for c in col_prix:
            if "conditionnement" in _normalise(ws.cell(row=ligne_entete, column=c + 1).value):
                col_prix_cond[c] = c + 1

        lignes = []
        r = ligne_entete + 1
        while r <= ws.max_row:
            design_marchandise = ws.cell(row=r, column=col_design).value
            if not design_marchandise:
                break
            identite = ws.cell(row=r, column=col_identite).value if col_identite else None
            unite_brute = ws.cell(row=r, column=col_unite).value
            norm_unite = _normalise(unite_brute)

            origine_val = None
            cond_extrait = None
            desig_fourn = identite or design_marchandise
            if style == "transgourmet":
                desig_fourn, cond_extrait, origine_val = decoupe_transgourmet(identite)
            elif style in STYLES_EPICERIE:
                desig_fourn, cond_extrait = STYLES_EPICERIE[style](identite)

            m_ab_unite = RE_AB.match(str(unite_brute).strip()) if unite_brute else None
            poids = None
            nb_pieces = None
            if style == "pomona":
                # Unité de référence : copie LITTÉRALE de ce que la personne a rempli dans la
                # source, jamais réduite à un "PC"/"KG"/"L" générique — demandé le 2026-11-27,
                # après avoir vu qu'une "boîte" (qui contient plusieurs pièces, LOT 14) se
                # faisait réduire au générique "PC", une catégorisation que la personne doit
                # encore valider avec le métier, pas inventer ici. Seule exception : le format
                # caisse a/b (ex: "5/1"), qui devient "boite a/b" (déjà établi le 2026-11-26).
                if m_ab_unite:
                    unite_ref = f"boite {m_ab_unite.group(1)}"
                else:
                    unite_ref = str(unite_brute).strip() if unite_brute not in (None, "") else None
                unite_cmd = unite_ref
                # Classification interne (jamais écrite telle quelle dans l'Unité de
                # référence), utilisée seulement plus bas pour le Poids/l'Unité de commande
                # quand une vraie donnée de conditionnement le justifie.
                categorie_piece = norm_unite not in ("kg", "kilos", "litre", "carton") and not m_ab_unite
                categorie_carton = norm_unite == "carton"
            elif norm_unite in ("kg", "kilos", "litre"):
                unite_ref = "KG" if norm_unite in ("kg", "kilos") else "L"
                unite_cmd = None
                categorie_piece = False
                categorie_carton = False
            elif norm_unite == "carton":
                unite_ref = "carton"
                unite_cmd = "carton"
                categorie_piece = False
                categorie_carton = True
            elif m_ab_unite:
                unite_ref = f"boite {m_ab_unite.group(1)}"
                unite_cmd = "carton"
                categorie_piece = False
                categorie_carton = False
            else:
                unite_ref = "PC"
                unite_cmd = formate_unite_caisse(unite_brute)
                categorie_piece = True
                categorie_carton = False

            meilleure_col = None
            for c in col_prix:
                v = ws.cell(row=r, column=c).value
                if v not in (None, "") and v != 0:
                    meilleure_col = c
            prix_valeur = ws.cell(row=r, column=meilleure_col).value if meilleure_col else None

            # Priorité absolue à la colonne "prix du conditionnement" DÉJÀ DANS LA SOURCE quand
            # elle existe (demandé le 2026-11-27 — elle passait avant sous un calcul inventé) ;
            # une cellule vide dans cette colonne veut dire "même prix que la référence", donc
            # prix_cmd reste = prix_valeur (déjà le cas par défaut ci-dessous), pas recalculé.
            prix_cmd = prix_valeur
            prix_cmd_de_la_source = False
            if meilleure_col in col_prix_cond:
                v_cond_prix = ws.cell(row=r, column=col_prix_cond[meilleure_col]).value
                if v_cond_prix not in (None, "", 0):
                    prix_cmd = v_cond_prix
                    prix_cmd_de_la_source = True

            poids_agxn, n_agxn = analyse_cond_agxn(cond_extrait)
            if n_agxn is not None:
                if categorie_carton:
                    # motif "aGxN" nu (sans mot de contenant) -> "carton" en Unité commande,
                    # demandé le 2026-11-27 : "en todos com o formato aGxn como carton".
                    unite_cmd = "carton"
                    poids = round(poids_agxn * n_agxn, 4)  # poids total du carton
                    nb_pieces = n_agxn
                elif categorie_piece:
                    poids = poids_agxn  # poids d'une seule pièce (ex: barquette)
                    # Unité de commande PAS forcée à "carton" ici — demandé le 2026-11-27 :
                    # quand l'Unité de référence est une simple pièce (aucun format reconnu
                    # dans la colonne Unité source), l'Unité de commande garde le texte
                    # d'origine (déjà posé plus haut), jamais une unité calculée ; elle sert à
                    # évaluer ensuite "à l'œil" si elle est cohérente avec la référence.

            # Poids d'une pièce écrit dans le conditionnement même avec un mot de contenant
            # devant (ex: "boite 115Gx24"), pas couvert par analyse_cond_agxn ci-dessus —
            # demandé le 2026-11-27, repéré sur LOT 8.
            if categorie_piece and poids is None:
                poids = poids_piece_depuis_cond(cond_extrait)

            # Conclusion du 2026-11-27, après comparaison des LOT 6/LOT 8 (qui ONT une vraie
            # colonne "prix du conditionnement") : cette colonne, quand elle existe et contient
            # une valeur, donne le Prix de commande (déjà fait ci-dessus) ET doit aussi
            # déterminer l'Unité de commande réelle (ex: "boite 5/1" pour une confiture, jamais
            # laissée vide) ; quand elle est vide (ou absente de tout le document, cas de
            # LOT 2/LOT 5 chez Pomona), on répète le même prix ET la même unité que la
            # référence — jamais un calcul inventé à partir du texte de conditionnement ("não
            # invente").
            if style == "france_culinaire":
                if not prix_cmd_de_la_source:
                    unite_cmd_carton, poids_cond_kg = analyse_conditionnement_carton(cond_extrait)
                    if poids_cond_kg is not None and prix_valeur is not None:
                        unite_cmd = unite_cmd_carton
                        prix_cmd = round(prix_valeur * poids_cond_kg, 2)
            elif style == "pomona" and not categorie_piece:
                # Quand l'Unité de référence est une simple pièce (ex: "boîte", "paquet"... —
                # copiée littéralement plus haut), l'Unité de commande garde toujours le texte
                # d'origine — demandé le 2026-11-27 : "mesmo que em unite de referencia algo
                # vire PC na unite de comande, deixe a original". Ici, norm_unite est déjà un
                # format reconnu (kg/kilos/litre/carton/boite a-b), donc une Unité de commande
                # dérivée a du sens.
                if prix_cmd_de_la_source:
                    if n_agxn is None:  # motif "aGxN" a déjà fixé "carton" ci-dessus
                        unite_cmd_cond, _ = analyse_conditionnement_pomona(cond_extrait)
                        if unite_cmd_cond:
                            unite_cmd = unite_cmd_cond
                else:
                    unite_cmd = unite_ref

            lignes.append(_ligne_base(
                lot=lot, designation=design_marchandise, unite_ref=unite_ref, poids=poids,
                nb_pieces=nb_pieces,
                fournisseur=fournisseur, cond=cond_extrait, desig_fourn=desig_fourn,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd=unite_cmd, prix_cmd=prix_cmd,
                bio=contient_bio(design_marchandise, identite), origine=origine_val,
                signale=_ligne_rouge_dans_la_source(ws, r),
            ))
            r += 1
        onglets.append((nom_onglet, lignes))
    return onglets


# --- 5. Surgelés ---------------------------------------------------------------------------
# Variante "simple" (Achille Bertrand, SIRF, Sysco .xlsx) : SOUS-LOT | LIBELLE DE L'ARTICLE |
# QUANTITE PREVISIONNELLE ANNUELLE | UNITE | REFERENCE... | DESIGNATION DU PRODUIT (libellé-
# grammage) | MARQUE | COTATION RNM/INDICE INSEE | [Prix initial|Coefficient|Prix Unitaire
# HT/KG|cotation] x N — Origine extraite du texte (France/UE...), pas de colonne dédiée.
# Variante "avec conditionnement" (Passion Froid, Pro à pro — .xls, lus via xlrd) : ajoute une
# colonne "Conditionnement (quantité d'articles)" dédiée + "Prix du conditionnement" apparié à
# chaque "Prix unitaire HT/KG".

RE_PAYS_SURGELES = re.compile(
    r"\b(France|UE|Belgique|Espagne|Pologne|Allemagne|Italie|Danemark|Pays-Bas)\b", re.I,
)


def extrait_origine_surgeles(texte):
    if not texte:
        return None
    m = RE_PAYS_SURGELES.search(texte)
    return m.group(1) if m else None


def _lignes_surgeles_simples(chemin, fournisseur):
    """Un onglet de sortie par LOT source."""
    wb = openpyxl.load_workbook(chemin, data_only=True)
    onglets = []
    for nom_onglet in wb.sheetnames:
        ws = wb[nom_onglet]
        ligne_entete = _trouve_ligne(ws, ["sous-lot", "libelle de l'article", "unite"])
        if ligne_entete is None:
            continue
        lot = formate_lot(_titre_lot_au_dessus(ws, ligne_entete, max_colonnes=1))
        col_libelle = _trouve_colonne(ws, ligne_entete, "libelle de l'article")
        col_unite = _trouve_colonne(ws, ligne_entete, "unite")
        col_ref = _trouve_colonne(ws, ligne_entete, "reference", contient=True)
        col_design_produit = _trouve_colonne(ws, ligne_entete, "designation du produit", contient=True)
        col_prix = [c for c in range(1, ws.max_column + 1)
                    if "prix unitaire" in _normalise(ws.cell(row=ligne_entete, column=c).value)]

        lignes = []
        r = ligne_entete + 1
        while r <= ws.max_row:
            libelle = ws.cell(row=r, column=col_libelle).value
            if not libelle:
                break
            desig_produit = ws.cell(row=r, column=col_design_produit).value if col_design_produit else None
            prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
            unite_brute = ws.cell(row=r, column=col_unite).value if col_unite else None
            unite_ref = "KG" if _normalise(unite_brute) == "kg" else (unite_brute or None)
            lignes.append(_ligne_base(
                lot=lot, designation=libelle, unite_ref=unite_ref, fournisseur=fournisseur,
                desig_fourn=desig_produit or libelle,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_valeur,
                bio=contient_bio(libelle, desig_produit), origine=extrait_origine_surgeles(desig_produit),
            ))
            r += 1
        onglets.append((nom_onglet, lignes))
    return onglets


def _lignes_surgeles_xls_avec_conditionnement(chemin, fournisseur):
    """Un onglet de sortie par LOT source."""
    wb = xlrd.open_workbook(chemin)
    onglets = []
    for nom_onglet in wb.sheet_names():
        ws = wb.sheet_by_name(nom_onglet)
        ligne_entete = None
        for r in range(min(20, ws.nrows)):
            valeurs = {_normalise(ws.cell_value(r, c)) for c in range(ws.ncols)}
            if {"sous-lot", "libelle de l'article", "unite*"} <= valeurs:
                ligne_entete = r
                break
        if ligne_entete is None:
            continue
        titre = None
        for r in range(ligne_entete):
            v = ws.cell_value(r, 0)
            if v and RE_LOT_NUM.search(str(v).strip()):
                titre = v
        lot = formate_lot(titre)

        entete_liste = [_normalise(ws.cell_value(ligne_entete, c)) for c in range(ws.ncols)]
        def _trouve(cible, contient=False):
            for i, h in enumerate(entete_liste):
                if (cible in h) if contient else (h == cible):
                    return i
            return None
        col_libelle = _trouve("libelle de l'article")
        col_unite = _trouve("unite*")
        col_ref = _trouve("reference", contient=True)
        col_design_produit = _trouve("designation du produit", contient=True)
        col_cond = _trouve("conditionnement", contient=True)
        cols_prix = [i for i, h in enumerate(entete_liste) if "prix unitaire" in h]
        cols_prix_cond = {}
        for i in cols_prix:
            if i + 1 < len(entete_liste) and "prix du conditionnement" in entete_liste[i + 1]:
                cols_prix_cond[i] = i + 1

        lignes = []
        for r in range(ligne_entete + 1, ws.nrows):
            libelle = ws.cell_value(r, col_libelle) if col_libelle is not None else None
            if not libelle:
                break
            meilleur = None
            for i in cols_prix:
                v = ws.cell_value(r, i)
                if isinstance(v, (int, float)) and v != 0:
                    meilleur = i
            prix_valeur = ws.cell_value(r, meilleur) if meilleur is not None else None
            prix_cmd = prix_valeur
            if meilleur in cols_prix_cond:
                v_cond = ws.cell_value(r, cols_prix_cond[meilleur])
                if isinstance(v_cond, (int, float)) and v_cond != 0:
                    prix_cmd = v_cond
            unite_brute = ws.cell_value(r, col_unite) if col_unite is not None else None
            unite_ref = "KG" if _normalise(unite_brute) == "kg" else "PC"
            desig_produit = ws.cell_value(r, col_design_produit) if col_design_produit is not None else None
            cond = ws.cell_value(r, col_cond) if col_cond is not None else None
            cond = str(cond).strip() if cond else None
            lignes.append(_ligne_base(
                lot=lot, designation=libelle, unite_ref=unite_ref, fournisseur=fournisseur,
                cond=cond, desig_fourn=desig_produit or libelle,
                ref=ws.cell_value(r, col_ref) if col_ref is not None else None,
                prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_cmd,
                bio=contient_bio(libelle, desig_produit), origine=extrait_origine_surgeles(desig_produit),
            ))
        onglets.append((nom_onglet, lignes))
    return onglets


# --- 6 et 7. Charcuterie / Viande : une feuille par mois/trimestre ------------------------------
# Les deux partagent le même principe : plusieurs feuilles "Tarif du X au Y", il faut choisir
# celle dont la date réelle (PAS le nom de la feuille — n°196-1 : un onglet nommé
# "01 au 30 11 2026 (2)" avait en réalité "Tarif du 01/12/2026", preuve d'une feuille dupliquée/
# mal renommée) est la plus récente.

RE_ANNEXE = re.compile(r"^ann\b", re.I)


def _trouve_onglet_plus_recent(wb):
    meilleur_onglet, meilleure_date = None, None
    for nom in wb.sheetnames:
        if RE_ANNEXE.match(nom.strip()):
            continue
        ws = wb[nom]
        date_fin = None
        for r in range(1, min(15, ws.max_row) + 1):
            for c in range(1, ws.max_column + 1):
                v = ws.cell(row=r, column=c).value
                if isinstance(v, datetime) and (date_fin is None or v > date_fin):
                    date_fin = v
        if date_fin and (meilleure_date is None or date_fin > meilleure_date):
            meilleure_date, meilleur_onglet = date_fin, nom
    return meilleur_onglet


def _lignes_charcuterie(chemin, fournisseur):
    wb = openpyxl.load_workbook(chemin, data_only=True)
    nom_onglet = _trouve_onglet_plus_recent(wb)
    if nom_onglet is None:
        return []
    ws = wb[nom_onglet]
    ligne_entete = _trouve_ligne(ws, ["article", "caracteristiques", "unite de vente"])
    if ligne_entete is None:
        return []
    lot = formate_lot(_titre_lot_au_dessus(ws, ligne_entete))

    col_article = _trouve_colonne(ws, ligne_entete, "article")
    col_caract = _trouve_colonne(ws, ligne_entete, "caracteristiques")
    col_unite = _trouve_colonne(ws, ligne_entete, "unite de vente", contient=True)
    col_label = _trouve_colonne(ws, ligne_entete, "label", contient=True)
    col_origine = _trouve_colonne(ws, ligne_entete, "origine", contient=True)
    col_tva = _trouve_colonne(ws, ligne_entete, "tva", contient=True)
    col_ref = None
    for cible in ("code sysco", "code article", "n°article"):
        col_ref = _trouve_colonne(ws, ligne_entete, cible, contient=True)
        if col_ref:
            break
    candidats_prix = [c for c in range(1, ws.max_column + 1)
                        if "prix" in _normalise(ws.cell(row=ligne_entete, column=c).value)
                        and "ht" in _normalise(ws.cell(row=ligne_entete, column=c).value)]
    col_prix_final = candidats_prix[-1] if candidats_prix else None

    lignes = []
    r = ligne_entete + 1
    while r <= ws.max_row:
        article = ws.cell(row=r, column=col_article).value if col_article else None
        # exige aussi UNITÉ DE VENTE remplie : certains fichiers (ex: LOT 7) ont des lignes de
        # sous-titre ("cours PORC (hachage)...") qui interrompent le bloc de produits SANS le
        # terminer — ARTICLE seul ne suffit pas à distinguer un sous-titre d'un vrai produit,
        # mais UNITÉ DE VENTE n'est jamais remplie ni pour un sous-titre ni pour le pied de page.
        unite_brute = ws.cell(row=r, column=col_unite).value if col_unite else None
        if article and unite_brute:
            caracteristiques = ws.cell(row=r, column=col_caract).value if col_caract else None
            prix_valeur = ws.cell(row=r, column=col_prix_final).value if col_prix_final else None
            lignes.append(_ligne_base(
                lot=lot, designation=article, unite_ref="KG", fournisseur=fournisseur,
                desig_fourn=caracteristiques or article,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd="KG", prix_cmd=prix_valeur,
                label=ws.cell(row=r, column=col_label).value if col_label else None,
                origine=ws.cell(row=r, column=col_origine).value if col_origine else None,
                tva=ws.cell(row=r, column=col_tva).value if col_tva else None,
                bio=contient_bio(article, caracteristiques),
            ))
        r += 1
    return [(nom_onglet, lignes)]


def _lignes_viande(chemin, fournisseur, label_fixe=None):
    wb = openpyxl.load_workbook(chemin, data_only=True)
    nom_onglet = _trouve_onglet_plus_recent(wb)
    if nom_onglet is None:
        return []
    ws = wb[nom_onglet]
    ligne_entete = _trouve_ligne(ws, ["article", "caracteristiques", "unite de vente"])
    if ligne_entete is None:
        return []
    lot = formate_lot(_titre_lot_au_dessus(ws, ligne_entete))

    col_article = _trouve_colonne(ws, ligne_entete, "article")
    col_caract = _trouve_colonne(ws, ligne_entete, "caracteristiques")
    col_unite = _trouve_colonne(ws, ligne_entete, "unite de vente", contient=True)
    col_origine = _trouve_colonne(ws, ligne_entete, "origine", contient=True)
    col_tva = _trouve_colonne(ws, ligne_entete, "tva", contient=True)
    col_ref = _trouve_colonne(ws, ligne_entete, "code article", contient=True)
    col_prix_final = None
    for c in range(1, ws.max_column + 1):
        if "pu ht" in _normalise(ws.cell(row=ligne_entete, column=c).value):
            col_prix_final = c
            break

    lignes = []
    r = ligne_entete + 1
    while r <= ws.max_row:
        article = ws.cell(row=r, column=col_article).value if col_article else None
        # même piège que charcuterie : le pied de page met parfois son texte dans la même
        # colonne qu'ARTICLE — exiger aussi UNITÉ DE VENTE (jamais remplie hors zone de
        # produits) pour ne pas le prendre pour un vrai article.
        unite_brute = ws.cell(row=r, column=col_unite).value if col_unite else None
        if article and unite_brute:
            caracteristiques = ws.cell(row=r, column=col_caract).value if col_caract else None
            prix_valeur = ws.cell(row=r, column=col_prix_final).value if col_prix_final else None
            lignes.append(_ligne_base(
                lot=lot, designation=article, unite_ref="KG", fournisseur=fournisseur,
                desig_fourn=caracteristiques or article,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd="KG", prix_cmd=prix_valeur, label=label_fixe,
                origine=ws.cell(row=r, column=col_origine).value if col_origine else None,
                tva=ws.cell(row=r, column=col_tva).value if col_tva else None,
                bio=contient_bio(article, caracteristiques),
            ))
        r += 1
    return [(nom_onglet, lignes)]


# --- Registre des fichiers réels (vienne/) -------------------------------------------------

def _registre(dossier_entree):
    """Chaque entrée : (chemin relatif du fichier SOURCE — mêmes dossiers/noms que
    TR__Intégration_marché_Vienne/, pour que la personne qui a envoyé les fichiers s'y
    retrouve facilement — , fonction qui lit ce fichier et renvoie ses lignes)."""
    j = lambda *p: os.path.join(dossier_entree, *p)
    return [
        (("BPU PORC FERMIER LOT 2", "BPU LOT 2-1 - la ferme de Bonneuil.xlsx"),
         lambda p: _lignes_porc(p, "LA FERME DE BONNEUIL", "prix ht au")),
        (("BPU PORC FERMIER LOT 2", "BPU Lots 2-2 à 2-6 - RESALIS.xlsx"),
         lambda p: _lignes_porc(p, "RESALIS", "prix ht au")),
        (("BPU PORC LOT 1 - novembre 2026", "BPU LOT 1 Bernard - novembre 2026.xlsx"),
         lambda p: _lignes_porc(p, "BERNARD", "prix du kg ht au")),

        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU GUILMOT GAUDAIS - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_industrielle(p, "GUILMOT GAUDAIS")),
        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU PASSION FROID - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_industrielle(p, "PASSION FROID")),
        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU PRO A PRO SODEGER - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_industrielle(p, "PRO A PRO SODEGER")),
        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU SYSCO - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_industrielle(p, "SYSCO")),
        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU LE PRE JOLY - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_zone(p, "LE PRE JOLY")),
        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU LA FERME DU MARAS - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_zone(p, "LA FERME DU MARAS")),
        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU LES PRAIRIES DE LA GARTEMPE - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_zone(p, "LES PRAIRIES DE LA GARTEMPE")),
        (("PRODUITS LAITIERS 1ER OCTOBRE 2026", "BPU PETIT SIGNE - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_laitiers_zone(p, "PETIT SIGNE")),
        (("PRIX OEUFS NOVEMBRE 2026.xlsx",),
         lambda p: _lignes_oeufs(p)),

        (("PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026", "FRANCE CULINAIRE - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_epicerie(p, "FRANCE CULINAIRE", "france_culinaire")),
        (("PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026", "POMONA EPISAVEURS - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_epicerie(p, "POMONA EPISAVEURS", "pomona")),
        (("PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026", "PRO A PRO - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_epicerie(p, "PRO A PRO", "pro_a_pro")),
        (("PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026", "SYSCO - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_epicerie(p, "SYSCO", "sysco")),
        (("PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026", "TRANSGOURMET - prix au 01.10.2026.xlsx"),
         lambda p: _lignes_epicerie(p, "TRANSGOURMET", "transgourmet")),

        (("Prix surgelés au 1er octobre 2026", "Prix au 1er octobre 2026", "BPU Achille Bertrand- Prix octobre 2026.xlsx"),
         lambda p: _lignes_surgeles_simples(p, "ACHILLE BERTRAND")),
        (("Prix surgelés au 1er octobre 2026", "Prix au 1er octobre 2026", "BPU SIRF - Prix octobre 2026.xlsx"),
         lambda p: _lignes_surgeles_simples(p, "SIRF")),
        (("Prix surgelés au 1er octobre 2026", "Prix au 1er octobre 2026", "BPU SYSCO - Prix octobre 2026.xlsx"),
         lambda p: _lignes_surgeles_simples(p, "SYSCO")),
        (("Prix surgelés au 1er octobre 2026", "Prix au 1er octobre 2026", "BPU Passion froid - Prix octobre 2026.xls"),
         lambda p: _lignes_surgeles_xls_avec_conditionnement(p, "PASSION FROID")),
        (("Prix surgelés au 1er octobre 2026", "Prix au 1er octobre 2026", "BPU Pro à pro - Prix octobre 2026.xls"),
         lambda p: _lignes_surgeles_xls_avec_conditionnement(p, "PRO A PRO")),

        (("TARIFS MENSUELS CHARCUTERIE", "LOT 5 Merguez.xlsx"),
         lambda p: _lignes_charcuterie(p, "SYSCO")),
        (("TARIFS MENSUELS CHARCUTERIE", "LOT 6 Charcuterie artisanale.xlsx"),
         lambda p: _lignes_charcuterie(p, "LE FARCI POITEVIN")),
        (("TARIFS MENSUELS CHARCUTERIE", "LOT 7 autres charcuteries QUALITE SUPERIEURE.xlsx"),
         lambda p: _lignes_charcuterie(p, "PASSION FROID")),

        (("TARIFS MENSUELS VIANDE", "LOT 1 BOEUF -4 sous lots.xlsx"),
         lambda p: _lignes_viande(p, "SA CHATEAUROUX-VIANDE")),
        (("TARIFS MENSUELS VIANDE", "LOT 2 VEAU.xlsx"),
         lambda p: _lignes_viande(p, "SA CHATEAUROUX-VIANDE")),
        (("TARIFS MENSUELS VIANDE", "LOT 4 BOEUF LABEL ROUGE.xlsx"),
         lambda p: _lignes_viande(p, "SOCOPA", label_fixe="Label Rouge")),
    ]


def _nom_sortie(nom_original):
    # toujours .xlsx en sortie, même pour les 2 sources .xls (surgelés Passion Froid/Pro à
    # pro) — le fichier écrit est toujours un vrai classeur canonique xlsx.
    base = os.path.splitext(nom_original)[0]
    return f"{base} (transformé).xlsx"


_REMPLISSAGE_LIGNE_SIGNALEE = pt.PatternFill(
    start_color=_COULEUR_LIGNE_SOURCE_ROUGE, end_color=_COULEUR_LIGNE_SOURCE_ROUGE, fill_type="solid",
)


def _ecrit_onglet(ws_dst, lignes):
    """Écrit une feuille canonique à partir de « lignes » — même logique cellule par cellule
    que pretraitement.ecrit_classeur_canonique, mais réutilisable pour plusieurs onglets dans
    UN SEUL classeur (celui-ci n'écrit qu'une feuille active)."""
    pt._ecrit_ligne1_info(ws_dst)
    pt._ecrit_entetes(ws_dst)
    pt._applique_largeurs_colonnes(ws_dst)
    ws_dst.row_dimensions[1].height = 43.5
    ws_dst.row_dimensions[2].height = 57.65
    for i, ligne in enumerate(lignes):
        r = i + 3
        pt._ecrit(ws_dst, r, pt.COL_MARCHE, ligne["marche"])
        pt._ecrit(ws_dst, r, pt.COL_LOT, ligne["lot"])
        pt._ecrit(ws_dst, r, pt.COL_DESIGNATION, ligne["designation"])
        cel_unite_ref = pt._ecrit(ws_dst, r, pt.COL_UNITE_REF, ligne["unite_ref"])
        if ligne["commentaire_unite"]:
            pt._pose_commentaire(cel_unite_ref, ligne["commentaire_unite"])
        if ligne["poids"] is not None:
            pt._ecrit(ws_dst, r, pt.COL_POIDS_REF, ligne["poids"])
        if ligne.get("nb_pieces") is not None:
            pt._ecrit(ws_dst, r, COL_NB_PIECES, ligne["nb_pieces"])
        pt._ecrit(ws_dst, r, pt.COL_FOURNISSEUR, ligne["fournisseur"])
        pt._ecrit(ws_dst, r, pt.COL_COND, ligne["cond"])
        pt._ecrit(ws_dst, r, pt.COL_DESIG_FOURN, ligne["desig_fourn"])
        pt._ecrit(ws_dst, r, pt.COL_REF, ligne["ref"])
        pt._ecrit(ws_dst, r, pt.COL_PRIX_REF, ligne["prix_ref"]).number_format = "0.00"
        pt._ecrit(ws_dst, r, pt.COL_UNITE_CMD, ligne["unite_cmd"])
        pt._ecrit(ws_dst, r, pt.COL_PRIX_CMD, ligne["prix_cmd"]).number_format = "0.00"
        pt._ecrit(ws_dst, r, pt.COL_LOCAL, ligne["local"])
        pt._ecrit(ws_dst, r, pt.COL_BIO, ligne["bio"])
        pt._ecrit(ws_dst, r, pt.COL_LABEL, ligne["label"])
        cel_origine = pt._ecrit(ws_dst, r, pt.COL_ORIGINE, ligne["origine"])
        if ligne["commentaire_origine"]:
            cel_origine.fill = pt.COULEUR_ORIGINE_INCERTAINE
            pt._pose_commentaire(cel_origine, ligne["commentaire_origine"])
        for j, nom in enumerate(pt.ALLERGENES):
            pt._ecrit(ws_dst, r, pt.COL_GLUTEN + j, ligne["allergenes"][nom])
        pt._ecrit(ws_dst, r, pt.COL_TVA, ligne["tva"])
        if ligne.get("signale"):
            # jusqu'à la colonne S (Indice I0, fin du bloc Fournisseur 1) — demandé le
            # 2026-11-26, pas toute la ligne (le reste, allergènes/TVA/Fournisseur 2-3, est
            # hors de propos ici).
            for c in range(1, pt.COL_FOURNISSEUR + 12 + 1):
                ws_dst.cell(row=r, column=c).fill = _REMPLISSAGE_LIGNE_SIGNALEE
    if lignes:
        pt._applique_grille_complete(ws_dst, 3, 2 + len(lignes))


_RE_NOM_ONGLET_INVALIDE = re.compile(r'[\\/*?:\[\]]')


def ecrit_classeur_multi_onglets(onglets, chemin_sortie):
    """onglets : liste de (nom_onglet, lignes) — un onglet de sortie par onglet/section source,
    SANS trier les lignes (ordre du fichier original conservé) — demandé le 2026-11-26."""
    wb_dst = openpyxl.Workbook()
    wb_dst.remove(wb_dst.active)
    noms_utilises = set()
    total = 0
    for nom_onglet, lignes in onglets:
        nom = _RE_NOM_ONGLET_INVALIDE.sub("-", str(nom_onglet or "Vienne")).strip()[:31] or "Vienne"
        base_nom, suffixe = nom, 2
        while nom in noms_utilises:
            nom = f"{base_nom[:28]} {suffixe}"
            suffixe += 1
        noms_utilises.add(nom)
        ws_dst = wb_dst.create_sheet(title=nom)
        _ecrit_onglet(ws_dst, lignes)
        total += len(lignes)

    dimensions_feuilles = notes_excel.recalcule_toutes_les_notes(wb_dst, pt._dimensions_commentaire)
    tampon = io.BytesIO()
    wb_dst.save(tampon)
    contenu = notes_excel.corrige_ancrage_apres_sauvegarde(tampon.getvalue(), dimensions_feuilles)
    with open(chemin_sortie, "wb") as f:
        f.write(contenu)
    return total


def transforme_dossier_vienne(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """Même arborescence de dossiers et mêmes noms de fichiers que le dossier source (plus
    " (transformé)" en fin de nom) — demandé le 2026-11-26 pour que la personne qui a envoyé
    les fichiers originaux s'y retrouve facilement. Un onglet de sortie par onglet/section
    source (pas d'aplatissement), ordre des produits inchangé (pas de tri)."""
    resultats = {}
    for parties, fonction in _registre(dossier_entree):
        chemin_entree = os.path.join(dossier_entree, *parties)
        pasta_saida = os.path.join(dossier_sortie, *parties[:-1])
        os.makedirs(pasta_saida, exist_ok=True)
        chemin_sortie = os.path.join(pasta_saida, _nom_sortie(parties[-1]))
        cle = os.path.join(*parties)
        try:
            onglets = fonction(chemin_entree)
        except Exception as exc:  # noqa: BLE001 — premier jet : on veut voir TOUTES les erreurs d'un coup
            resultats[cle] = f"ERRO: {exc!r}"
            continue
        resultats[cle] = ecrit_classeur_multi_onglets(onglets, chemin_sortie)
    return resultats


# --- Documents de comparaison Fournisseur1/Fournisseur2 (produits identiques entre 2 fichiers) --
# Demandé le 2026-11-26 : certains groupes de fichiers couvrent les MÊMES produits (même Lot,
# même Désignation de l'article) mais des zones géographiques différentes d'un même marché —
# ex: BPU PORC FERMIER LOT 2, où "la ferme de Bonneuil" couvre Nord Vienne et RESALIS couvre
# les 4 autres zones. Plutôt que deviner s'il s'agit de vraie concurrence sur le même article
# ou juste d'une répartition géographique, ce document les met côte à côte (Fournisseur1/
# Fournisseur2) pour que le métier décide.

def _regroupe_par_cle(onglets):
    par_cle = {}
    for _, lignes in onglets:
        for ligne in lignes:
            cle = (pt._normalise(ligne["lot"]), pt._normalise(ligne["designation"]))
            par_cle.setdefault(cle, ligne)
    return par_cle


def genere_comparaison_fournisseurs(paires, chemin_saida):
    """paires : liste de (lot, designation, ligne_fournisseur1, ligne_fournisseur2)."""
    OFFSET2 = 13
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Comparação"
    pt._ecrit_ligne1_info(ws)
    pt._ecrit_entetes(ws)
    pt._applique_largeurs_colonnes(ws)
    ws.row_dimensions[1].height = 43.5
    ws.row_dimensions[2].height = 57.65
    for i, (lot, designation, l1, l2) in enumerate(paires):
        r = i + 3
        pt._ecrit(ws, r, pt.COL_LOT, lot)
        pt._ecrit(ws, r, pt.COL_DESIGNATION, designation)
        pt._ecrit(ws, r, pt.COL_UNITE_REF, l1.get("unite_ref"))
        if l1.get("poids") is not None:
            pt._ecrit(ws, r, pt.COL_POIDS_REF, l1["poids"])
        for ligne, offset in ((l1, 0), (l2, OFFSET2)):
            pt._ecrit(ws, r, pt.COL_FOURNISSEUR + offset, ligne["fournisseur"])
            pt._ecrit(ws, r, pt.COL_COND + offset, ligne["cond"])
            pt._ecrit(ws, r, pt.COL_DESIG_FOURN + offset, ligne["desig_fourn"])
            pt._ecrit(ws, r, pt.COL_REF + offset, ligne["ref"])
            pt._ecrit(ws, r, pt.COL_PRIX_REF + offset, ligne["prix_ref"]).number_format = "0.00"
            pt._ecrit(ws, r, pt.COL_UNITE_CMD + offset, ligne["unite_cmd"])
            pt._ecrit(ws, r, pt.COL_PRIX_CMD + offset, ligne["prix_cmd"]).number_format = "0.00"
            pt._ecrit(ws, r, pt.COL_LOCAL + offset, ligne["local"])
            pt._ecrit(ws, r, pt.COL_BIO + offset, ligne["bio"])
            pt._ecrit(ws, r, pt.COL_LABEL + offset, ligne["label"])
            pt._ecrit(ws, r, pt.COL_ORIGINE + offset, ligne["origine"])
    if paires:
        pt._applique_grille_complete(ws, 3, 2 + len(paires))
    dimensions_feuilles = notes_excel.recalcule_toutes_les_notes(wb, pt._dimensions_commentaire)
    tampon = io.BytesIO()
    wb.save(tampon)
    contenu = notes_excel.corrige_ancrage_apres_sauvegarde(tampon.getvalue(), dimensions_feuilles)
    with open(chemin_saida, "wb") as f:
        f.write(contenu)
    return len(paires)


def genere_doublons_entre_fichiers(onglets_fournisseur1, onglets_fournisseur2, chemin_saida):
    par_cle_f2 = _regroupe_par_cle(onglets_fournisseur2)
    paires, vus = [], set()
    for _, lignes in onglets_fournisseur1:
        for l1 in lignes:
            cle = (pt._normalise(l1["lot"]), pt._normalise(l1["designation"]))
            if cle in par_cle_f2 and cle not in vus:
                vus.add(cle)
                paires.append((l1["lot"], l1["designation"], l1, par_cle_f2[cle]))
    return genere_comparaison_fournisseurs(paires, chemin_saida)


def genere_doublons_porc_fermier(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    onglets_bonneuil = _lignes_porc(
        os.path.join(dossier_entree, "BPU PORC FERMIER LOT 2", "BPU LOT 2-1 - la ferme de Bonneuil.xlsx"),
        "LA FERME DE BONNEUIL", "prix ht au",
    )
    onglets_resalis = _lignes_porc(
        os.path.join(dossier_entree, "BPU PORC FERMIER LOT 2", "BPU Lots 2-2 à 2-6 - RESALIS.xlsx"),
        "RESALIS", "prix ht au",
    )
    chemin = os.path.join(dossier_sortie, "BPU PORC FERMIER LOT 2", "_PRODUITS IDENTIQUES (Resalis=F1, Bonneuil=F2).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_doublons_entre_fichiers(onglets_resalis, onglets_bonneuil, chemin)


def genere_doublons_laitiers_lot9(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    # ordre alphabétique (demandé le 2026-11-26, pas de critère de couverture de zones comme
    # pour le porc fermier) : LE PRE JOLY < LES PRAIRIES DE LA GARTEMPE.
    dossier_relatif = os.path.join(dossier_entree, "PRODUITS LAITIERS 1ER OCTOBRE 2026")
    onglets_f1 = _lignes_laitiers_zone(os.path.join(dossier_relatif, "BPU LE PRE JOLY - prix au 01.10.2026.xlsx"), "LE PRE JOLY")
    onglets_f2 = _lignes_laitiers_zone(os.path.join(dossier_relatif, "BPU LES PRAIRIES DE LA GARTEMPE - prix au 01.10.2026.xlsx"), "LES PRAIRIES DE LA GARTEMPE")
    chemin = os.path.join(dossier_sortie, "PRODUITS LAITIERS 1ER OCTOBRE 2026",
                           "_PRODUITS IDENTIQUES LOT 9 (Le Pre Joly=F1, Les Prairies de la Gartempe=F2).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_doublons_entre_fichiers(onglets_f1, onglets_f2, chemin)


def genere_doublons_laitiers_lot10(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    # ordre alphabétique : LA FERME DU MARAS < PETIT SIGNE.
    dossier_relatif = os.path.join(dossier_entree, "PRODUITS LAITIERS 1ER OCTOBRE 2026")
    onglets_f1 = _lignes_laitiers_zone(os.path.join(dossier_relatif, "BPU LA FERME DU MARAS - prix au 01.10.2026.xlsx"), "LA FERME DU MARAS")
    onglets_f2 = _lignes_laitiers_zone(os.path.join(dossier_relatif, "BPU PETIT SIGNE - prix au 01.10.2026.xlsx"), "PETIT SIGNE")
    chemin = os.path.join(dossier_sortie, "PRODUITS LAITIERS 1ER OCTOBRE 2026",
                           "_PRODUITS IDENTIQUES LOT 10 (La Ferme du Maras=F1, Petit Signe=F2).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_doublons_entre_fichiers(onglets_f1, onglets_f2, chemin)


# --- Fichier final "lots empilés" (une seule feuille) ------------------------------------------
# Demandé le 2026-11-26 : en plus du fichier par onglet (pour l'analyse), un fichier final avec
# tous les lots empilés dans une seule feuille, comme les familles déjà closes avant le
# 2026-11-26 — "pour l'instant" seulement pour Pomona Episaveurs.

def genere_fichier_final_lots_empiles(onglets, chemin_saida, nom_onglet="Vienne"):
    lignes_concatenees = []
    for _, lignes in onglets:
        lignes_concatenees.extend(lignes)
    return ecrit_classeur_multi_onglets([(nom_onglet, lignes_concatenees)], chemin_saida)


def genere_final_pomona_episaveurs(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    dossier_relatif = os.path.join(dossier_entree, "PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026")
    onglets = _lignes_epicerie(os.path.join(dossier_relatif, "POMONA EPISAVEURS - prix au 01.10.2026.xlsx"), "POMONA EPISAVEURS", "pomona")
    chemin = os.path.join(dossier_sortie, "PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026",
                           "POMONA EPISAVEURS - prix au 01.10.2026 (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


if __name__ == "__main__":
    for nom, resultado in transforme_dossier_vienne().items():
        print(f"{nom}: {resultado}")
    print("duplicados porc fermier:", genere_doublons_porc_fermier())
    print("duplicados laitiers lot9:", genere_doublons_laitiers_lot9())
    print("duplicados laitiers lot10:", genere_doublons_laitiers_lot10())
    print("final pomona episaveurs:", genere_final_pomona_episaveurs())
