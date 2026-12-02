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

Convention — Unité de référence / Unité de commande (demandé le 2026-12-02) : toute unité
insérée ou modifiée par le code, dans L'UNE OU L'AUTRE de ces deux colonnes, doit être en
MAJUSCULES — peu importe si elle vient d'une copie littérale de la source, d'un mot isolé dans
le Conditionnement, ou d'une valeur calculée (CARTON, KG, BOITE 5/1, PC...). La seule exception
connue à ce jour est épicerie Pomona LOT 14 (`style == "pomona"` + `lot_num == 14`), où l'Unité
de commande dérivée du Conditionnement doit rester en minuscules — demande explicite et
ponctuelle de l'utilisatrice pour ce lot précis, pas la règle générale.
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
import pretraitement_a_formater as paf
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
    # Une parenthèse est toujours une précision annexe ("(de préférence sans additifs...)",
    # "(4 sous lots)"), jamais une partie du nom du lot à garder — corrigé le 2026-12-01, suite
    # à LOT 6 CHARCUTERIE ARTISANALE (de préférence sans additifs, sans conservateurs).
    reste = re.sub(r"\([^)]*\)?", "", reste)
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


def extrait_zone(titre):
    """Reprend RE_ZONE_CONNUE (déjà utilisé pour la nettoyer du Lot) pour nommer les onglets
    par zone — demandé le 2026-12-01, oublié sur Lot 9 et repéré sur Lot 10."""
    if not titre:
        return None
    m = RE_ZONE_CONNUE.search(str(titre))
    if not m:
        return None
    return m.group(2).replace("-", " ").title()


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
# Thème accent6 du classeur TRANSGOURMET réel (résolu depuis xl/theme/theme1.xml, pas inventé) —
# demandé le 2026-12-02 : certaines lignes y sont marquées en orange (produit discontinué),
# couleur de thème plutôt que RGB direct comme le rouge Pomona.
_COULEUR_THEME_ACCENT6_ORANGE = "FFF79646"


def _detecte_couleur_ligne(ws, r, col_min=1, col_max=None, colonne_identite_max=7):
    """Généralise l'ancien _ligne_rouge_dans_la_source (qui ne reconnaissait que le rouge
    Pomona) à N'IMPORTE QUELLE couleur de remplissage uniforme sur toute la ligne — demandé le
    2026-12-02, "copie as cores das linhas quando ela inteira esta pintada". Corrigé le même
    jour, "so nos casos de linha inteira pintada e nao so os precos" : exige aussi que la
    couleur apparaisse dans au moins une des colonnes 1..colonne_identite_max (Sous-lot à
    Identité du produit, avant les colonnes de prix) — sinon ce n'est qu'une période de prix
    mise en évidence (ex: TRANSGOURMET LOT 4 "ENTREMETS CHOCOLAT", seules les dernières colonnes
    de prix sont en ambre), pas un marquage de toute la ligne.

    Brièvement durci le 2026-12-02 (même jour, 2e passe) pour exiger que TOUTES les cellules non
    vides de 1..colonne_identite_max partagent la couleur (vu comme faux positif sur TRANSGOURMET
    LOT 19 "COMPOTE DE POMME..." et Pomona LOT 6/15/17, où seule la Référence était jaune) — puis
    annulé le même jour : la Référence seule peinte en jaune signale bien un changement de
    référence réel, et doit colorer toute la ligne de sortie comme les autres marquages. Revenu
    à la version d'origine : une seule des colonnes 1..colonne_identite_max colorée suffit.

    Re-corrigé le 2026-12-02 (3e passe) : la recherche de couleur ne regardait pas SEULEMENT les
    colonnes d'identité, elle regardait toute la ligne (y compris les colonnes de prix) puis
    vérifiait après coup qu'une des couleurs trouvées touchait l'identité — donc une ligne avec
    DEUX couleurs différentes (ex: TRANSGOURMET LOT 19 "COMPOTE DE POMMES allégée en sucre",
    Référence jaune réelle + une période de prix en ambre sans rapport) rendait les couleurs
    "mélangées" et renvoyait None à tort, alors que seule la couleur de l'identité compte. La
    recherche porte maintenant UNIQUEMENT sur 1..colonne_identite_max ; ce qui est colorié au-delà
    (périodes de prix) n'entre plus du tout en ligne de compte. Renvoie le code couleur (ARGB) si
    une seule couleur couvre les cellules colorées de ce bloc d'identité, sinon None (couleurs
    mélangées DANS l'identité, ou rien de coloré dans l'identité — jamais deviné)."""
    couleurs = set()
    limite = min(col_max or ws.max_column, colonne_identite_max)
    for c in range(col_min, limite + 1):
        fill = ws.cell(row=r, column=c).fill
        if not (fill and fill.patternType):
            continue
        fg = fill.fgColor
        couleur = None
        if fg.type == "rgb" and fg.rgb and fg.rgb != "00000000":
            couleur = fg.rgb
        elif fg.type == "theme" and fg.theme == 9:
            couleur = _COULEUR_THEME_ACCENT6_ORANGE
        if couleur:
            couleurs.add(couleur)
    if len(couleurs) != 1:
        return None
    return next(iter(couleurs))


def _ligne_rouge_dans_la_source(ws, r, col_min=1, col_max=None):
    """Reproduit un marquage visuel déjà présent dans le fichier source (ex: Pomona
    Episaveurs LOT 2, lignes "ARRET FOURNISSEUR" — toute la ligne source est en rouge vif) —
    demandé le 2026-11-26 : les données de ces lignes sont réelles (pas inventées), seul le
    signalement visuel manquait dans la sortie."""
    return _detecte_couleur_ligne(ws, r, col_min, col_max) == _COULEUR_LIGNE_SOURCE_ROUGE


RE_NOTE_REMPLACEMENT = re.compile(r"^\s*(suite changement|produit de remplacement)\b", re.I)


def _resout_ligne_remplacement(design_brute, unite_brute, ref_brute, lignes, autorise_ligne_vide=True):
    """Généralisé à TOUS les fichiers Vienne le 2026-12-02 (déjà posé au cas par cas pour
    TRANSGOURMET LOT 4/LOT 7) : une ligne source peut annoncer qu'un article en remplace un
    autre de deux façons — soit une note administrative explicite dans la Désignation ("Suite
    changement de PCB", "Produit de remplacement à compter du...", LOT 4), soit AUCUN texte du
    tout dans Désignation/Unité, seulement une Référence/Marque/Identité réelles (LOT 7, ligne
    35 — la note l'expliquant est écrite ailleurs, hors tableau). Dans les deux cas : elle
    hérite de la Désignation de la ligne précédente (jamais inventée), et si son Unité est AUSSI
    vide, elle hérite aussi de l'Unité de référence (déjà canonique, MAJUSCULES) de cette même
    ligne précédente — le reste (Prix, Référence, Identité...) reste le sien, réel.

    `autorise_ligne_vide=False` désactive SEULEMENT le 1er cas (Désignation totalement vide) —
    demandé le 2026-12-02 après avoir vu un faux positif dans TARIFS MENSUELS CHARCUTERIE/VIANDE :
    leur colonne Référence ("CODE ARTICLE") contient aussi, hors zone de produits, des libellés
    de bas de page ("Cachet", "Signature") qui ressemblent à tort à une "vraie Référence" sur une
    ligne à Désignation vide. Ces deux familles gardent déjà leur propre garde-fou plus sûr
    (exiger UNITÉ DE VENTE remplie) — le 2e cas (note de remplacement textuelle explicite, jamais
    sur une Désignation vide) reste actif dans tous les cas.

    Renvoie (design, unite_brute, arrete) : `arrete` est True seulement quand la Désignation est
    vide ET qu'il n'y a ni ligne précédente ni Référence réelle sur CETTE ligne (ou que
    `autorise_ligne_vide` est False) — c'est alors la vraie fin du tableau, pas une ligne de
    remplacement, et l'appelant doit arrêter la boucle comme avant."""
    if not design_brute:
        if autorise_ligne_vide and lignes and ref_brute not in (None, ""):
            design_herite = lignes[-1]["designation"]
            unite_heritee = unite_brute if unite_brute not in (None, "") else lignes[-1]["unite_ref"]
            return design_herite, unite_heritee, False
        return design_brute, unite_brute, True
    if lignes and RE_NOTE_REMPLACEMENT.match(str(design_brute)):
        design_herite = lignes[-1]["designation"]
        unite_heritee = unite_brute if unite_brute not in (None, "") else lignes[-1]["unite_ref"]
        return design_herite, unite_heritee, False
    return design_brute, unite_brute, False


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


def _titre_lot_annexe_bpu(wb):
    """Le titre du Lot au-dessus de l'onglet mensuel choisi (_trouve_onglet_plus_recent) peut
    contenir du texte annexe non pertinent (ex: LOT 1 BOEUF "LOT 1 VIANDE DE BŒUF RAV -SOUS LOT
    1 CENTRE se référer à la liste des adhérents jointe" sur les onglets mensuels) — l'onglet
    "ANN 3 BPU" (parfois suffixé, ex: "ANN 3 BPU (2)") a la version propre du titre — demandé le
    2026-12-02 : ne garder que ce qui précède le premier "-"."""
    for nom in wb.sheetnames:
        if _normalise(nom).startswith("ann 3 bpu"):
            ws = wb[nom]
            ligne_entete = _trouve_ligne(ws, ["article", "caracteristiques", "unite de vente"])
            titre = _titre_lot_au_dessus(ws, ligne_entete or 30, max_colonnes=8)
            if titre:
                return str(titre).split("-", 1)[0].strip()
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
            ref_brute = ws.cell(row=r, column=col_ref).value if col_ref else None
            designation, _, arrete = _resout_ligne_remplacement(designation, None, ref_brute, lignes)
            if arrete:
                break  # fin du bloc de produits (jamais de trou interne, vu sur les vrais fichiers)
            prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
            lignes.append(_ligne_base(
                lot=lot, designation=designation, unite_ref="KG", fournisseur=fournisseur,
                desig_fourn=designation, ref=ws.cell(row=r, column=col_ref).value,
                prix_ref=prix_valeur, unite_cmd="KG", prix_cmd=prix_valeur, bio=contient_bio(designation),
                signale=_detecte_couleur_ligne(ws, r, colonne_identite_max=4),
            ))
            r += 1
        onglets.append((nom_onglet, lignes))
    return onglets


# --- 2. Laitiers : sous-famille "industrielle" -------------------------------------------------
# Sous lot | DESIGNATION DE LA MARCHANDISE | Unité | Quantités souscrites | Référence | Marque |
# Identité du produit | GRAMMAGE | [COTATION SNM|Coefficient appliqué] | Prix U. H.T |
# [cotation + PRIX HT AU <date> + cotation publiée] x N — une feuille par LOT, titre "LOT N" /
# "CATEGORIE" sur 2 cellules juste au-dessus.

RE_GRAMMAGE = re.compile(r"(\d+[.,]?\d*)\s*(kg|gr?s?)\b", re.I)

# Unité de référence/de commande : copie LITTÉRALE de ce que la source écrit ("unité", "lot",
# "KG", "litre", "Bte", "seau"...), jamais devinée/réduite à un KG/L/PC générique — décidé le
# 2026-12-01 ("só vou saber o ideal depois da reunião métier, pode ser tratado no audit
# depois"), généralisant à tout le fichier la règle déjà posée pour Pomona le 2026-11-27. Seule
# exception : quand un poids/volume est carrément MÉLANGÉ au mot dans la même cellule (ex:
# "500g" seul, ou "barquette 2,4 kg" chez Pomona) — ce nombre sort de l'Unité et va dans Poids,
# l'Unité ne gardant que le mot restant (vide si rien ne reste, ex: "500g" seul).
RE_UNITE_AVEC_POIDS = re.compile(r"(\d+[.,]?\d*)\s*(kgs?|kilos?|gr?s?)\b", re.I)


def separe_poids_de_unite(unite_brute):
    if not unite_brute:
        return (unite_brute, None)
    texte = str(unite_brute).strip()
    m = RE_UNITE_AVEC_POIDS.search(texte)
    if not m:
        return (texte, None)
    valeur = float(m.group(1).replace(",", "."))
    unite_mot = m.group(2).lower()
    poids = valeur if unite_mot.startswith(("kg", "kilo")) else valeur / 1000
    reste = (texte[:m.start()] + texte[m.end():]).strip(" -,")
    return (reste or None, poids)

# Quand Unité = "lot" (confirmé par le prix : il porte sur le lot entier, pas sur 1 pièce — ex:
# GUILMOT GAUDAIS "Petits-suisses natures 40% MG 30gx6", Prix U. HT ~0,74€, jamais crédible pour
# 1 seul pot de 30g), GRAMMAGE ne donne que le poids d'UNE pièce ("30 g"), pas celui du lot
# entier — il faut le multiplier par le "xN" lu dans la Désignation ("30gx6" -> x6). Seulement
# appliqué quand ce nombre retrouvé dans la Désignation correspond exactement au grammage
# cité (évite de mal interpréter un format plus complexe/ambigu, ex: PRO A PRO SODEGER
# "8x(60 g x 6)" avec Désignation "6x60g" — ordre inversé, ne matche pas ce motif, laissé tel
# quel pour relecture). Corrigé le 2026-12-01.
RE_LOT_MULTIPLICATEUR = re.compile(r"(\d+)\s*g\s*[xX]\s*(\d+)\b", re.I)


def ajuste_poids_lot(poids, unite_brute, designation):
    if poids is None or _normalise(unite_brute) != "lot" or not designation:
        return poids
    m = RE_LOT_MULTIPLICATEUR.search(str(designation))
    if m and int(m.group(1)) == round(poids * 1000):
        return round(poids * int(m.group(2)), 4)
    return poids


# 3e forme de GRAMMAGE, celle-ci imbriquée (ex: PRO A PRO SODEGER "8x(60 g x 6)") : le nombre
# qui compte TOUJOURS est celui DANS la parenthèse (le "6" ci-dessus), jamais le multiplicateur
# de devant (le "8", un niveau de conditionnement au-dessus, ex: nombre de lots par carton, pas
# pertinent ici) — demandé le 2026-12-01, "o lot é sempre essa quantidade interna". Quand Unité
# = "lot", ce nombre interne devient Nombre de pièces ET multiplie le Poids (poids d'une pièce
# × N = poids du lot entier, même principe que RE_LOT_MULTIPLICATEUR) ; sinon (Unité = "unité"
# ou autre), seul le poids d'UNE pièce (le nombre AVANT "g"/"kg" dans la parenthèse) compte,
# le "N" interne et tout multiplicateur extérieur sont ignorés (le prix est déjà au prix
# pièce).
RE_GRAMMAGE_IMBRIQUE = re.compile(r"\(\s*(\d+[.,]?\d*)\s*(kg|gr?s?)\s*[xX]\s*(\d+)\s*\)", re.I)

# GRAMMAGE peut aussi être un volume nu ("2,2 L"), jamais reconnu par grammage_vers_kg (qui ne
# connaît que kg/g) — repéré le 2026-12-01 sur PRO A PRO SODEGER LOT 5 "Oeufs à la neige
# barquette 2,2 litres" (le volume est écrit à la fois dans la Désignation et ici).
RE_VOLUME_SEUL = re.compile(r"^\s*(\d+[.,]?\d*)\s*(l|litres?)\s*$", re.I)


def analyse_grammage(grammage_brut, unite_brute, designation):
    """Renvoie (nb_pieces, poids) à partir du texte GRAMMAGE (quand il existe) et/ou de la
    Désignation (repli "(par N)", ex: PASSION FROID LOT 3 sans colonne GRAMMAGE du tout) —
    jamais appelé pour les lignes KG/litre (voir appelant)."""
    nb_pieces = poids = None
    if grammage_brut:
        m_imbrique = RE_GRAMMAGE_IMBRIQUE.search(str(grammage_brut))
        if m_imbrique:
            valeur = float(m_imbrique.group(1).replace(",", "."))
            poids_piece = valeur if m_imbrique.group(2).lower().startswith("kg") else valeur / 1000
            n_interne = int(m_imbrique.group(3))
            if _normalise(unite_brute) == "lot":
                return (n_interne, round(poids_piece * n_interne, 4))
            return (None, poids_piece)
        poids = grammage_vers_kg(grammage_brut)
        poids = ajuste_poids_lot(poids, unite_brute, designation)
        if poids is None:
            m_vol = RE_VOLUME_SEUL.match(str(grammage_brut).strip())
            if m_vol:
                poids = float(m_vol.group(1).replace(",", "."))
    if poids is None and _normalise(unite_brute) == "lot":
        nb_pieces, poids = extrait_lot_par_n(designation)
    return (nb_pieces, poids)


# 2e façon dont "lot" apparaît (sans GRAMMAGE cette fois, ex: PASSION FROID LOT 3 "Lait UHT
# demi-écrémé 20cl aromatisé chocolat (par 6)") : le nombre de pièces est écrit "(par N)" dans
# la Désignation, et le volume d'UNE pièce est aussi dans la Désignation ("20cl") — Poids =
# volume × N (demandé le 2026-12-01, "se tem 20cl, o poids é 1,2" = 0,2 L × 6).
RE_PAR_N = re.compile(r"\(\s*par\s+(\d+)\s*\)", re.I)
RE_VOLUME = re.compile(r"(\d+[.,]?\d*)\s*(cl|centilitres?|ml|millilitres?|l|litres?)\b", re.I)


def extrait_lot_par_n(designation):
    if not designation:
        return (None, None)
    m_n = RE_PAR_N.search(str(designation))
    m_vol = RE_VOLUME.search(str(designation))
    if not m_n or not m_vol:
        return (None, None)
    n = int(m_n.group(1))
    valeur = float(m_vol.group(1).replace(",", "."))
    unite_mot = m_vol.group(2).lower()
    if unite_mot.startswith(("cl", "centilitre")):
        volume_l = valeur / 100
    elif unite_mot.startswith(("ml", "millilitre")):
        volume_l = valeur / 1000
    else:
        volume_l = valeur
    return (n, round(volume_l * n, 4))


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
            unite_brute = ws.cell(row=r, column=col_unite).value
            ref_brute = ws.cell(row=r, column=col_ref).value if col_ref else None
            designation, unite_brute, arrete = _resout_ligne_remplacement(designation, unite_brute, ref_brute, lignes)
            if arrete:
                break
            unite_ref, poids_embed = separe_poids_de_unite(unite_brute)
            identite = ws.cell(row=r, column=col_identite).value if col_identite else None
            grammage_brut = ws.cell(row=r, column=col_grammage).value if col_grammage else None
            # Conditionnement : texte brut de GRAMMAGE tel quel — demandé le 2026-12-01, jamais
            # récupéré jusqu'ici dans cette famille.
            cond = str(grammage_brut).strip() if grammage_brut not in (None, "") else None
            poids = None
            nb_pieces = None
            if _normalise(unite_brute) not in ("kg", "litre"):
                nb_pieces, poids = analyse_grammage(grammage_brut, unite_brute, designation)
            if poids is None:
                poids = poids_embed
            if unite_ref is None and poids is not None:
                # Rien ne reste du mot après avoir sorti le poids de l'Unité (ex: "500g" seul) :
                # le produit est bien vendu à la pièce/au conditionnement entier, Unité de
                # référence devient "PC" plutôt que rester vide — demandé le 2026-12-01.
                unite_ref = "PC"
            prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
            lignes.append(_ligne_base(
                lot=lot, designation=designation, unite_ref=unite_ref, poids=poids,
                nb_pieces=nb_pieces, cond=cond,
                fournisseur=fournisseur, desig_fourn=identite or designation,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_valeur,
                bio=contient_bio(designation, identite),
                signale=_detecte_couleur_ligne(ws, r),
            ))
            r += 1
        onglets.append((nom_onglet, lignes))
    return onglets


# --- 2bis. Fichier isolé PRIX OEUFS NOVEMBRE 2026.xlsx -----------------------------------------
# Même en-tête que la sous-famille "industrielle", mais GRAMMAGE est un code calibre+conditionnement
# ("53/63 x90") et pas un poids nu — règle corrigée le 2026-12-01 : premier nombre / 1000 = poids,
# "xN" = Conditionnement (texte libre), mais un seul prix existe dans la source (PRIX HT AU ...,
# déjà par unité/œuf) donc Unité/Prix de commande répètent directement Unité/Prix de référence,
# comme partout ailleurs dans ce fichier quand il n'y a qu'un seul prix — pas de multiplication
# par N (l'ancienne version traitait "xN" comme une Unité de commande valide et multipliait le
# prix par N, ce qui n'a pas de sens : "x90" n'est pas une unité BPU). Hors de ce motif exact
# (ex: "<53x150", "6 x (90 g x 10)"), on ne devine rien : poids/conditionnement restent vides
# pour relecture.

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
        unite_brute_avant = ws.cell(row=r, column=col_unite).value if col_unite else None
        ref_brute = ws.cell(row=r, column=col_ref).value if col_ref else None
        designation, unite_brute_avant, arrete = _resout_ligne_remplacement(designation, unite_brute_avant, ref_brute, lignes)
        if arrete:
            break
        identite = ws.cell(row=r, column=col_identite).value if col_identite else None
        prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
        unite_brute = unite_brute_avant
        grammage_brut = ws.cell(row=r, column=col_grammage).value if col_grammage else None
        m = RE_OEUFS_CALIBRE.match(str(grammage_brut).strip()) if grammage_brut else None
        poids = cond = None
        if m:
            poids = int(m.group(1)) / 1000
            cond = f"x{m.group(2)}"
        unite_ref = str(unite_brute).strip() if unite_brute not in (None, "") else None
        lignes.append(_ligne_base(
            lot=lot, designation=designation, unite_ref=unite_ref, poids=poids,
            fournisseur=ws.cell(row=r, column=col_marque).value if col_marque else fournisseur_col,
            cond=cond, desig_fourn=identite or designation,
            ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
            prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_valeur,
            bio=contient_bio(designation, identite),
            signale=_detecte_couleur_ligne(ws, r),
        ))
        r += 1
    return [(ws.title, lignes)]


# --- 3. Laitiers : sous-famille "fermière zonée" ------------------------------------------------
# Plusieurs sections empilées DANS LA MÊME feuille, chacune : titre ("LOT 9-1 YAOURTS FERMIERS -
# SECTEUR NORD VIENNE") + en-tête + ~5 lignes de produit. SOUS-LOT | LIBELLE DE L'ARTICLE |
# UNITE prix au | QUANTITE PREVISIONNELLE ANNUELLE | REFERENCE de l'article | DESIGNATION DU
# PRODUIT (marque-libellé) | COTATION SNM | Prix Unitaire HT | [cotation+PRIX HT AU+cotation] x N

# Même produit chez les 2 fournisseurs comparés du Lot 9/10, mais texte légèrement différent
# d'un fichier à l'autre — empêchait _regroupe_par_cle de les reconnaître comme identiques —
# demandé le 2026-12-01, "adicione o que falta e tire o que tem de diferença deles" : PETIT
# SIGNE a un espace manquant (typo réel, comparé à LA FERME DU MARAS qui l'a) ; LES PRAIRIES DE
# LA GARTEMPE liste un parfum ("caramel") en plus de LE PRE JOLY — retiré pour faire matcher
# les deux.
_CORRECTIONS_DESIGNATION_LAITIERS_ZONE = {
    ("PETIT SIGNE", "Mothais ou fromage rond180 à 220g environ"): "Mothais ou fromage rond 180 à 220g environ",
    ("LES PRAIRIES DE LA GARTEMPE", "Crème dessert 125g (vanille, chocolat, caramel)"): "Crème dessert 125g (vanille, chocolat)",
}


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
            zone = extrait_zone(titre_section)
            if m_sub:
                nom_onglet_section = f"{m_sub.group(1).upper()} {zone}" if zone else m_sub.group(1).upper()
            else:
                nom_onglet_section = titre_section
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
                unite_brute = ws.cell(row=r2, column=col_unite).value if col_unite else None
                ref_brute = ws.cell(row=r2, column=col_ref).value if col_ref else None
                libelle, unite_brute, arrete = _resout_ligne_remplacement(libelle, unite_brute, ref_brute, lignes)
                if arrete:
                    break
                libelle = _CORRECTIONS_DESIGNATION_LAITIERS_ZONE.get((fournisseur, libelle), libelle)
                unite_ref, poids = separe_poids_de_unite(unite_brute)
                desig_produit = ws.cell(row=r2, column=col_design_produit).value if col_design_produit else None
                prix_valeur = _derniere_valeur_non_nulle(ws, r2, col_prix)
                # Pour les lignes "unité" : Désignation fournisseur = Désignation de l'article
                # (LIBELLE), pas DESIGNATION DU PRODUIT — demandé le 2026-12-01, ce dernier
                # n'étant qu'un préfixe "Le Pré Joly - " + quasi le même texte, rien d'utile en
                # plus. Les lignes KG gardent DESIGNATION DU PRODUIT (texte réellement
                # différent, ex: "Fromage Blanc Battu BIO").
                if _normalise(unite_brute) == "unite":
                    desig_fourn = libelle
                else:
                    desig_fourn = desig_produit or libelle
                lignes.append(_ligne_base(
                    lot=lot, designation=libelle, unite_ref=unite_ref, poids=poids, fournisseur=fournisseur,
                    desig_fourn=desig_fourn,
                    ref=ws.cell(row=r2, column=col_ref).value if col_ref else None,
                    prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_valeur,
                    bio=contient_bio(libelle, desig_produit),
                    signale=_detecte_couleur_ligne(ws, r2),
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
    r"doypack|coupelle|gourde|etui|carton|barquette|sachet|paq|paquet|pet|bib|vp|crt|s/v)"
    r"(?![a-zàâäéèêëïîôöùûüç])",
    re.I,
)
QTY_CODE_RE = re.compile(r"^\(?\d+[,.]?\d*(/\d+)?\s*(g|kg|l|cl|ml)?(x\d+)?\)?,?$", re.I)
RE_TG_ORIGINE = re.compile(r"origine\s*:\s*([a-zàâäéèêëïîôöùûüç\- ]+)", re.I)
RE_TG_VENDU_PAR = re.compile(r"vendu par\s+(.+?)(?:\s+poids net|\s+origine|$)", re.I)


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


RE_POMONA_VOLUME_DESIGNATION = re.compile(r"(\d+[.,]?\d*)\s*(cl|litres?)\b", re.I)
RE_NB_SACHETS = re.compile(r"(\d+)\s*sachets?\b", re.I)


def volume_litres_depuis_designation(texte):
    """LOT 15 Pomona (boissons) : volume d'une pièce (bouteille/gourde) en litres, écrit en
    toutes lettres dans la DESIGNATION DE LA MARCHANDISE (ex: "VIN ROSE AOC 0,75 LITRE" -> 0.75,
    "...en gourde ou brique 20 cl environ" -> 0.2) — jamais dans la cellule Unité elle-même (qui
    ne contient que le mot "Bouteille"/"gourde ou brique"). Demandé le 2026-12-02. Rien reconnu
    -> None (pas de conversion inventée)."""
    if not texte:
        return None
    m = RE_POMONA_VOLUME_DESIGNATION.search(texte)
    if not m:
        return None
    valeur = float(m.group(1).replace(",", "."))
    unite = m.group(2).lower()
    return round(valeur / 100, 4) if unite == "cl" else round(valeur, 4)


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
            unite_brute = ws.cell(row=r, column=col_unite).value
            ref_brute = ws.cell(row=r, column=col_ref).value if col_ref else None
            design_marchandise, unite_brute, arrete = _resout_ligne_remplacement(
                design_marchandise, unite_brute, ref_brute, lignes)
            if arrete:
                break
            identite = ws.cell(row=r, column=col_identite).value if col_identite else None
            norm_unite = _normalise(unite_brute)

            origine_val = None
            cond_extrait = None
            desig_fourn = identite or design_marchandise
            if style == "transgourmet":
                desig_fourn, cond_extrait, origine_val = decoupe_transgourmet(identite)
            elif style in STYLES_EPICERIE:
                desig_fourn, cond_extrait = STYLES_EPICERIE[style](identite)

            if (
                style == "pomona" and identite
                and bool(RE_LOT_NUM.search(nom_onglet))
                and int(RE_LOT_NUM.search(nom_onglet).group(1)) == 17
            ):
                # LOT 17 (GATEAUX) : demandé le 2026-12-02 — decoupe_pomona (heuristique par
                # mot-clé) rate certaines lignes ici (ex: "Galet pep choc ChookieREG(30Gx180)
                # Kercad", marque collée sans espace des deux côtés du groupe entre parenthèses,
                # aucun mot reconnu par COND_KEYWORDS_RE juste avant). Plus simple et toujours
                # présent dans ce lot : prendre directement ce qu'il y a entre parenthèses dans
                # l'Identité du produit brute.
                m_identite_paren = re.search(r"\(([^)]*)\)", identite)
                if m_identite_paren:
                    cond_extrait = m_identite_paren.group(1)

            m_ab_unite = RE_AB.match(str(unite_brute).strip()) if unite_brute else None
            poids = None
            nb_pieces = None
            if style == "pomona":
                # Unité de référence : copie LITTÉRALE de ce que la personne a rempli dans la
                # source, jamais réduite à un "PC" générique — demandé le 2026-11-27, après
                # avoir vu qu'une "boîte" (qui contient plusieurs pièces, LOT 14) se faisait
                # réduire au générique "PC", une catégorisation que la personne doit encore
                # valider avec le métier, pas inventer ici. Uniformisée le 2026-12-02 : tout en
                # MAJUSCULES, noms complets ("CARTON", "BARQUETTE"...) sauf kilo/litre, qui
                # restent abrégés "KG"/"L". Le format caisse a/b (ex: "5/1") devient "BOITE
                # a/b" (déjà établi le 2026-11-26, juste uniformisé en majuscules ici).
                est_boite = bool(m_ab_unite)
                if norm_unite in ("kg", "kilo", "kilos"):
                    unite_ref = "KG"
                elif norm_unite == "litre":
                    unite_ref = "L"
                elif m_ab_unite:
                    unite_ref = f"BOITE {m_ab_unite.group(1)}"
                elif "ou sachet" in norm_unite:
                    # "5/1 ou sachet" etc (LOT 18) : l'Identité du produit (déjà analysée plus
                    # haut en cond_extrait) dit souvent explicitement le format réel ("bte
                    # 5/1x3" -> boîte ; "pch 2,25KGx4" -> pas une boîte) — demandé le
                    # 2026-12-02, "leia se tem menção ao formato".
                    contenant_identifie, _ = analyse_conditionnement_pomona(cond_extrait)
                    if contenant_identifie and _normalise(contenant_identifie).startswith("boite"):
                        unite_ref = contenant_identifie.upper()
                        est_boite = True
                    else:
                        unite_ref = "SACHET"
                else:
                    # Un poids/volume carrément mélangé au mot dans la cellule Unité (ex:
                    # "barquette 2,4 kg", LOT 2 Pomona) en sort et va dans Poids — demandé le
                    # 2026-12-01 — l'Unité ne garde que le mot restant.
                    unite_ref, poids = separe_poids_de_unite(unite_brute)
                    if unite_ref:
                        unite_ref = unite_ref.upper()
                unite_cmd = unite_ref
                # Classification interne (jamais écrite telle quelle dans l'Unité de
                # référence), utilisée seulement plus bas pour le Poids/l'Unité de commande
                # quand une vraie donnée de conditionnement le justifie.
                categorie_piece = norm_unite not in ("kg", "kilo", "kilos", "litre", "carton") and not est_boite
                categorie_carton = norm_unite == "carton"
            elif style == "transgourmet":
                # Copie littérale de l'Unité source, en MAJUSCULES, dans Unité de référence ET
                # de commande — demandé le 2026-12-02, "tenho que verificar as regras métier
                # para mudar isso depois" : rien d'autre n'est deviné ici pour l'instant. Seule
                # exception, déjà établie : le format caisse a/b (ex: "5/1") devient "BOITE
                # a/b", pas gardé tel quel.
                if m_ab_unite:
                    unite_ref = f"BOITE {m_ab_unite.group(1)}"
                else:
                    unite_ref = str(unite_brute).strip().upper() if unite_brute not in (None, "") else None
                # Unité de commande : corrigé le 2026-12-02 — "eu errei... na verdade para o
                # lot 7 vira CARTON pois esta no titulo da coluna" : LOT 7 a une colonne "prix
                # du conditionnement AU CARTON" répétée à chaque période — l'unité est donc
                # fixe, écrite dans le TITRE de la colonne, jamais à deviner ligne par ligne.
                # "e no lot 19 pegue o que tem no conditionnement, e se for x pieces vira
                # carton" : LOT 19 n'a qu'un "Prix HT du conditionnement" générique (pas
                # d'unité dans le titre) — l'Identité du produit dit souvent "VENDU PAR 1 COLIS
                # de N portions" (ex: "colis de 120"), auquel cas Unité de commande = CARTON ;
                # sinon (ex: "VENDU PAR 1 BOITE", pas de "colis de N") reste l'Unité de
                # référence, comme les autres Lots de ce fournisseur pour l'instant.
                m_lot_num = RE_LOT_NUM.search(nom_onglet)
                lot_num = int(m_lot_num.group(1)) if m_lot_num else None
                if lot_num == 19:
                    m_colis = re.search(r"colis\s+de\s+\d+|\d+\s*pi[eè]ces?\b", str(identite), re.I) if identite else None
                    unite_cmd = "CARTON" if m_colis else unite_ref
                else:
                    # LOT 7 : corrigé le 2026-12-02, "segue sempre a mesma regra, se os preços
                    # sao iguais, copiar a unidade de reference" — PAS toujours "CARTON" comme
                    # d'abord écrit ; Prix de commande n'est fixé que plus bas (colonne "prix du
                    # conditionnement au carton"), donc la vraie décision est reportée après son
                    # calcul (voir plus bas, "repli_lot7_transgourmet").
                    unite_cmd = unite_ref
                categorie_piece = not m_ab_unite
                categorie_carton = False
            elif style == "pro_a_pro" and "ou sachet" in norm_unite:
                # Même ambiguïté "X/Y ou sachet" que Pomona (ex: "5/1 ou sachet"), mais ici
                # l'Identité du produit commence DIRECTEMENT par le code ("5/1 - Haricots
                # verts..." — déjà isolé par decoupe_pro_a_pro dans cond_extrait), jamais un
                # mot "bte"/"pch" à chercher — demandé le 2026-12-02, même principe que Pomona.
                contenant_identifie, _ = analyse_conditionnement_pomona(cond_extrait)
                est_boite_pap = bool(contenant_identifie) and _normalise(contenant_identifie).startswith("boite")
                unite_ref = contenant_identifie.upper() if est_boite_pap else "SACHET"
                unite_cmd = unite_ref
                categorie_piece = not est_boite_pap
                categorie_carton = False
            elif style == "sysco":
                # SYSCO : demandé le 2026-12-02, "deixe exatamente o que tem, so deixe
                # maiusculo" — copie LITTÉRALE de l'Unité source (y compris le format caisse a/b
                # "3/1"/"4/4", jamais transformé en "BOITE a/b" ici comme pour les autres
                # styles), juste mise en MAJUSCULES. Seul changement réel observé : le mot
                # "sachet" de la source finissait écrasé en générique "PC" par le motif de repli
                # ci-dessous — ici il reste "SACHET" tel quel, comme toute autre Unité littérale.
                # Unité de commande répète l'Unité de référence : aucune colonne "prix du
                # conditionnement" distincte dans ce fichier, les prix sont partout identiques.
                unite_ref = str(unite_brute).strip().upper() if unite_brute not in (None, "") else None
                unite_cmd = unite_ref
                categorie_piece = True
                categorie_carton = False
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
                    unite_cmd = "CARTON"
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

            # LOT 15 (boissons) : demandé le 2026-12-02 — le volume d'une bouteille/gourde
            # (BOUTEILLE, GOURDE OU BRIQUE) n'est jamais dans le Conditionnement de façon fiable
            # (ex: "Cremant...AOC(75CLx6)JRoche", collé sans espace, non reconnu par
            # decoupe_pomona), mais toujours écrit en toutes lettres dans la DESIGNATION DE LA
            # MARCHANDISE elle-même (ex: "0,75 LITRE", "20 cl environ").
            if (
                style == "pomona" and categorie_piece and poids is None
                and bool(RE_LOT_NUM.search(nom_onglet))
                and int(RE_LOT_NUM.search(nom_onglet).group(1)) == 15
            ):
                poids = volume_litres_depuis_designation(design_marchandise)

            # LOT 14 : demandé le 2026-12-02 — "as boites de chá tem 100 saquinhos" : le Nombre
            # de pièces d'une boîte de thé (BOÎTE, catégorie pièce) n'est pas dans le
            # Conditionnement de façon exploitable ("100s fraich", marque tronquée) mais écrit
            # en toutes lettres dans la DESIGNATION DE LA MARCHANDISE elle-même (ex: "Thé boîte
            # 100 sachets individuels" -> 100).
            if (
                style == "pomona" and categorie_piece and nb_pieces is None
                and bool(RE_LOT_NUM.search(nom_onglet))
                and int(RE_LOT_NUM.search(nom_onglet).group(1)) == 14
            ):
                m_nb_sachets = RE_NB_SACHETS.search(design_marchandise) if design_marchandise else None
                if m_nb_sachets:
                    nb_pieces = int(m_nb_sachets.group(1))

            # Conclusion du 2026-11-27, après comparaison des LOT 6/LOT 8 (qui ONT une vraie
            # colonne "prix du conditionnement") : cette colonne, quand elle existe et contient
            # une valeur, donne le Prix de commande (déjà fait ci-dessus) ET doit aussi
            # déterminer l'Unité de commande réelle (ex: "boite 5/1" pour une confiture, jamais
            # laissée vide) ; quand elle est vide (ou absente de tout le document, cas de
            # LOT 2/LOT 5 chez Pomona), on répète le même prix ET la même unité que la
            # référence — jamais un calcul inventé à partir du texte de conditionnement ("não
            # invente").
            if style == "france_culinaire":
                # Annulé le 2026-12-02 : le fichier source n'a aucune colonne "prix du
                # conditionnement" (seulement des prix au kg période par période) — le calcul
                # prix_valeur * poids_du_carton produisait un prix de commande qui n'existe nulle
                # part dans le fichier d'origine ("não invente"). Répète donc Prix/Unité de
                # référence comme pour les autres styles sans donnée de commande réelle.
                unite_cmd = unite_ref
            elif style == "pomona" and bool(RE_LOT_NUM.search(nom_onglet)) and int(RE_LOT_NUM.search(nom_onglet).group(1)) == 6:
                # LOT 6 (CONFITURES ET MIEL) : demandé le 2026-12-02, puis corrigé le même jour
                # ("desculpe errei") — règle propre à ce lot (s'applique même aux pièces type
                # BARQUETTE, pas seulement aux formats kg/litre/carton) : si "prix du
                # conditionnement" est vide dans la source, l'Unité de commande répète l'Unité
                # de référence (Prix de commande = Prix de référence, déjà le cas par défaut).
                # Sinon (prix de conditionnement rempli, donc un vrai prix DIFFÉRENT existe pour
                # l'ensemble vendu) : si le Conditionnement contient un vrai code caisse a/b
                # (ex: "boite 5/1x3" -> boite 5/1, qui pour la confiture fait 5kg et correspond
                # à l'autre format déjà cité dans la Désignation "seau 3 KG ou 5/1" — le "x3" ici
                # vient de ce 3 kg, pas d'un compte de pièces), Unité de commande = "BOITE a/b" ;
                # sinon (ex: barquettes "30Gx120" — là le nombre après "x" est bien un compte de
                # pièces par carton, pas un format de caisse reconnu), Unité de commande =
                # CARTON, puisque le prix rempli est celui du carton entier, pas d'une barquette.
                if prix_cmd_de_la_source:
                    m_caisse_ab = RE_POMONA_CAISSE_AB.search(cond_extrait) if cond_extrait else None
                    unite_cmd = f"BOITE {m_caisse_ab.group(1)}" if m_caisse_ab else "CARTON"
                else:
                    unite_cmd = unite_ref
            elif style == "pomona" and bool(RE_LOT_NUM.search(nom_onglet)) and int(RE_LOT_NUM.search(nom_onglet).group(1)) == 8:
                # LOT 8 (CONSERVES VIANDE ET SALADES PIQUE-NIQUES) : demandé le 2026-12-02 — les
                # 3 salades pique-nique ont une Unité de référence "UNITÉ" copiée littéralement,
                # mais un "Prix du conditionnement" réel et différent existe dans la source
                # (24,48 contre 1,02) : l'Unité de commande ne peut plus être la même que
                # l'Unité de référence dans ce cas. On reprend alors le mot-contenant déjà isolé
                # en tête du Conditionnement (ex: "boite 115Gx24" -> "boite"), jamais inventé —
                # si le prix du conditionnement est vide, Unité de commande reste l'Unité de
                # référence comme d'habitude (déjà le cas par défaut).
                if prix_cmd_de_la_source and cond_extrait:
                    premier_mot = cond_extrait.split()[0] if cond_extrait.split() else None
                    if premier_mot:
                        unite_cmd = premier_mot.upper()
            elif style == "pomona" and bool(RE_LOT_NUM.search(nom_onglet)) and int(RE_LOT_NUM.search(nom_onglet).group(1)) == 14:
                # LOT 14 (CONFISERIE/CEREALES/SUCRE...) : demandé le 2026-12-02 — même principe
                # que LOT 8 : quand "Prix du conditionnement" est rempli (donc différent du Prix
                # de référence), l'Unité de commande ne peut plus être la même que l'Unité de
                # référence. Ici : copier le mot-contenant trouvé en tête du Conditionnement
                # s'il y en a un (ex: "boite 600Gx12 Miel" -> "boite"), EN MINUSCULE ; s'il n'y a
                # que le code numérique seul (ex: "500Gx8", sans mot devant), c'est un carton
                # quand il y a un facteur multiplicateur "x" (poids d'une pièce x nombre de
                # pièces), sinon (juste un poids/volume seul, ex: "4,75KG", pas de "x") c'est
                # une pièce ("piece"). Si le prix du conditionnement est vide, Unité de commande
                # reste l'Unité de référence comme d'habitude (déjà le cas par défaut).
                if prix_cmd_de_la_source and cond_extrait:
                    premier_mot = cond_extrait.split()[0] if cond_extrait.split() else None
                    if premier_mot and premier_mot[0].isalpha():
                        unite_cmd = premier_mot.lower()
                    elif "x" in cond_extrait.lower():
                        unite_cmd = "carton"
                    else:
                        unite_cmd = "piece"
            elif style == "pomona" and bool(RE_LOT_NUM.search(nom_onglet)) and int(RE_LOT_NUM.search(nom_onglet).group(1)) == 17:
                # LOT 17 (GATEAUX) : demandé le 2026-12-02 — les 6 produits ont un "Prix du
                # conditionnement" réel et différent du Prix de référence, donc l'Unité de
                # commande ne peut plus être la même que l'Unité de référence (SACHET). Le
                # Conditionnement (déjà corrigé ci-dessus via les parenthèses de l'Identité) est
                # partout une pure multiplication poids x nombre de pièces (ex: "30Gx180"),
                # jamais un mot de contenant -> Unité de commande = CARTON.
                if prix_cmd_de_la_source:
                    unite_cmd = "CARTON"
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
            elif style == "transgourmet" and lot_num == 7:
                # Corrigé le 2026-12-02 : même règle que partout ailleurs, pas "toujours
                # CARTON" — la colonne "prix du conditionnement au carton" (prix_cmd_de_la_source)
                # n'a de valeur que pour les lignes coupelle/gourde (prix réellement différent) ;
                # les lignes boîte 5/1 (jamais de prix de conditionnement rempli) répètent le
                # Prix ET l'Unité de référence comme d'habitude.
                unite_cmd = "CARTON" if prix_cmd_de_la_source else unite_ref

            # La Désignation/Unité d'une éventuelle ligne de remplacement a déjà été héritée en
            # tête de boucle (_resout_ligne_remplacement) — le signalement de couleur suit
            # toujours la règle normale, sur CETTE ligne (ses propres cellules), généralisé à
            # tous les fichiers Vienne le 2026-12-02.
            couleur_signalee = _detecte_couleur_ligne(ws, r)

            lignes.append(_ligne_base(
                lot=lot, designation=design_marchandise, unite_ref=unite_ref, poids=poids,
                nb_pieces=nb_pieces,
                fournisseur=fournisseur, cond=cond_extrait, desig_fourn=desig_fourn,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd=unite_cmd, prix_cmd=prix_cmd,
                bio=contient_bio(design_marchandise, identite), origine=origine_val,
                signale=couleur_signalee,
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
            unite_brute = ws.cell(row=r, column=col_unite).value if col_unite else None
            ref_brute = ws.cell(row=r, column=col_ref).value if col_ref else None
            libelle, unite_brute, arrete = _resout_ligne_remplacement(libelle, unite_brute, ref_brute, lignes)
            if arrete:
                break
            desig_produit = ws.cell(row=r, column=col_design_produit).value if col_design_produit else None
            prix_valeur = _derniere_valeur_non_nulle(ws, r, col_prix)
            unite_ref = str(unite_brute).strip() if unite_brute not in (None, "") else None
            lignes.append(_ligne_base(
                lot=lot, designation=libelle, unite_ref=unite_ref, fournisseur=fournisseur,
                desig_fourn=desig_produit or libelle,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd=unite_ref, prix_cmd=prix_valeur,
                bio=contient_bio(libelle, desig_produit), origine=extrait_origine_surgeles(desig_produit),
                signale=_detecte_couleur_ligne(ws, r, colonne_identite_max=8),
            ))
            r += 1
        onglets.append((nom_onglet, lignes))
    return onglets


# Conditionnement de ce fichier (ex: LOT 6 "PREPARATIONS ALIMENTAIRES ELABOREES") — demandé le
# 2026-12-02 : quand Unité = "UNITE" (prix à la pièce), le nombre collé à un "G" isolé dans le
# Conditionnement (ex: "(90Gx12x2)" -> 90, jamais le "x12x2" qui suit) est le poids d'une pièce.
# Quand Unité = "PLATEAU", le Conditionnement a 2 informations distinctes séparées par "/" :
# le nombre de pièces AVANT le mot "pces" (ex: "56 pces /750G") ou, à défaut, APRÈS un "x" (ex:
# "(17Gx80)/1,36KG" -> 80, pas de mot "pces" ici) ; le poids est TOUJOURS après le "/" (750G,
# 1,36KG). Rien n'est deviné pour Unité = "KG" (déjà au kg, le Poids n'a pas de sens ici).
# "G" toujours en majuscule dans cette colonne (jamais "Gr"/"Grs") et jamais précédé d'un
# espace, donc une majuscule suffit — pas de \b en fin de motif : le "x" du multiplicateur qui
# suit souvent ("90Gx12x2") n'est PAS une frontière de mot pour \b (G et x sont tous deux des
# caractères "mot"), ce qui ratait la plupart des cas avant correction.
RE_SURG_POIDS_G = re.compile(r"(\d+[.,]?\d*)\s*G")
# LOT 7 (glaces, Pro à Pro) : le poids d'une pièce est en "ml", pas "G" — repéré le 2026-12-02
# ("o poids está do lado de ml e não g"). "ml" est toujours suivi d'un espace dans ce fichier
# (jamais collé à un "x" comme "G"), donc \b suffit ici.
RE_SURG_POIDS_ML = re.compile(r"(\d+[.,]?\d*)\s*ml\b", re.I)
RE_SURG_PLATEAU_PCES = re.compile(r"(\d+)\s*pc(?:es?)?\b", re.I)
RE_SURG_PLATEAU_X = re.compile(r"[xX]\s*(\d+)")
RE_SURG_PLATEAU_POIDS = re.compile(r"/\s*(\d+[.,]?\d*)\s*(kg|g)\b", re.I)


def analyse_conditionnement_surgeles(unite_ref, cond):
    if not cond:
        return (None, None)
    norm_unite = _normalise(unite_ref)
    if norm_unite == "unite":
        m = RE_SURG_POIDS_G.search(cond) or RE_SURG_POIDS_ML.search(cond)
        return (float(m.group(1).replace(",", ".")) / 1000, None) if m else (None, None)
    if norm_unite == "plateau":
        m_pieces = RE_SURG_PLATEAU_PCES.search(cond) or RE_SURG_PLATEAU_X.search(cond)
        nb_pieces = int(m_pieces.group(1)) if m_pieces else None
        m_poids = RE_SURG_PLATEAU_POIDS.search(cond)
        poids = None
        if m_poids:
            valeur = float(m_poids.group(1).replace(",", "."))
            poids = valeur if m_poids.group(2).lower() == "kg" else valeur / 1000
        return (poids, nb_pieces)
    return (None, None)


# Unité de commande : dérivée du Conditionnement lui-même (il n'y a pas de colonne dédiée) —
# demandé le 2026-12-02. Un mot au début (ex: "BTE (60ml x 16)", "CRT (120ml x 36)" — LOT 7)
# donne directement l'unité, abréviation traduite (BTE -> boite, CRT -> carton). Sans mot devant
# (LOT 6, ex: "2KG", "(1KGx8)") : un nombre NU sans multiplicateur ("2KG") veut dire "une seule
# pièce" -> PC ; un format "NxM" (plusieurs valeurs écrites, ex: "1KGx8") veut dire plusieurs
# pièces dans un même colis -> carton.
_ABREV_CONTENANT_SURGELES = {"bte": "BOITE", "crt": "CARTON"}


def derive_unite_commande_surgeles(cond):
    if not cond:
        return None
    texte = cond.strip()
    m_prefixe = re.match(r"^([A-Za-zÀ-ÿ]+)\b", texte)
    if m_prefixe:
        return _ABREV_CONTENANT_SURGELES.get(_normalise(m_prefixe.group(1)))
    return "CARTON" if re.search(r"[xX]", texte) else "PC"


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
        # Chaque période a 3 colonnes adjacentes dans cet ordre fixe (vérifié sur toutes les
        # périodes du fichier) : [Prix natif — au kg/à l'unité/au plateau SUIVANT L'UNITÉ
        # recensée] [Prix unitaire HT/KG — toujours normalisé au kg] [Prix du conditionnement].
        # Demandé le 2026-12-02 : Prix de référence = le prix NATIF (cohérent avec l'Unité de
        # référence restée telle quelle, "KG"/"UNITE"/"PLATEAU"), repéré via la colonne du
        # milieu ("prix unitaire", seule au texte stable d'une période à l'autre) puis -1 ;
        # Prix de commande = Prix du conditionnement (+1), tel quel dans la source — aucune
        # colonne "Unité de commande" n'existe pour lui (juste le texte libre de
        # Conditionnement, déjà repris dans Cond), donc Unité de commande reste vide plutôt que
        # d'être devinée.
        cols_prix_unitaire = [i for i, h in enumerate(entete_liste) if "prix unitaire" in h]

        lignes = []
        for r in range(ligne_entete + 1, ws.nrows):
            libelle = ws.cell_value(r, col_libelle) if col_libelle is not None else None
            unite_brute_avant = ws.cell_value(r, col_unite) if col_unite is not None else None
            ref_brute = ws.cell_value(r, col_ref) if col_ref is not None else None
            libelle, unite_brute_avant, arrete = _resout_ligne_remplacement(libelle, unite_brute_avant, ref_brute, lignes)
            if arrete:
                break
            meilleur = None
            for i in cols_prix_unitaire:
                v = ws.cell_value(r, i)
                if isinstance(v, (int, float)) and v != 0:
                    meilleur = i
            prix_ref = ws.cell_value(r, meilleur - 1) if meilleur is not None else None
            if not isinstance(prix_ref, (int, float)) or prix_ref == 0:
                prix_ref = None
            prix_cmd = None
            if meilleur is not None and meilleur + 1 < ws.ncols:
                v_cond = ws.cell_value(r, meilleur + 1)
                if isinstance(v_cond, (int, float)) and v_cond != 0:
                    prix_cmd = v_cond
            unite_brute = unite_brute_avant
            unite_ref = str(unite_brute).strip() if unite_brute not in (None, "") else None
            desig_produit = ws.cell_value(r, col_design_produit) if col_design_produit is not None else None
            cond = ws.cell_value(r, col_cond) if col_cond is not None else None
            cond = str(cond).strip() if cond else None
            poids, nb_pieces = analyse_conditionnement_surgeles(unite_ref, cond)
            # Unité de commande : priorité à la règle déjà en place (Prix de commande = Prix de
            # référence -> répéter l'Unité de référence telle quelle) ; seulement si les prix
            # diffèrent, dérivée du Conditionnement (voir derive_unite_commande_surgeles),
            # seulement pour KG/UNITE — demandé le 2026-12-02 ("essa vem antes da regra PC").
            # PLATEAU exclu de cette dérivation (le motif "a x b" cible un colis EN PLUS du
            # produit de base, ce qui n'a pas de sens ici : le Conditionnement y décrit déjà LE
            # plateau lui-même).
            unite_cmd = None
            if prix_ref is not None and prix_cmd == prix_ref:
                unite_cmd = unite_ref
            elif _normalise(unite_ref) in ("kg", "unite"):
                unite_cmd = derive_unite_commande_surgeles(cond)
            lignes.append(_ligne_base(
                lot=lot, designation=libelle, unite_ref=unite_ref, poids=poids, nb_pieces=nb_pieces,
                fournisseur=fournisseur,
                cond=cond, desig_fourn=desig_produit or libelle,
                ref=ws.cell_value(r, col_ref) if col_ref is not None else None,
                prix_ref=prix_ref, unite_cmd=unite_cmd, prix_cmd=prix_cmd,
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
    # "ht" doit rester reconnu même écrit "H.T." (LOT 7 : "Prix unitaire H.T. applicable..." —
    # corrigé le 2026-12-01, sinon aucune colonne ne correspond et le prix reste vide alors
    # qu'il est bien présent dans la source).
    candidats_prix = [c for c in range(1, ws.max_column + 1)
                        if "prix" in _normalise(ws.cell(row=ligne_entete, column=c).value)
                        and "ht" in _normalise(ws.cell(row=ligne_entete, column=c).value).replace(".", "")]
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
        ref_brute = ws.cell(row=r, column=col_ref).value if col_ref else None
        article, unite_brute, _ = _resout_ligne_remplacement(article, unite_brute, ref_brute, lignes, autorise_ligne_vide=False)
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
                signale=_detecte_couleur_ligne(ws, r, colonne_identite_max=8),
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
    lot = formate_lot(_titre_lot_annexe_bpu(wb) or _titre_lot_au_dessus(ws, ligne_entete))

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
        ref_brute = ws.cell(row=r, column=col_ref).value if col_ref else None
        article, unite_brute, _ = _resout_ligne_remplacement(article, unite_brute, ref_brute, lignes, autorise_ligne_vide=False)
        if article and unite_brute:
            # CARACTÉRISTIQUES décrit le format de découpe/taille de pièce/emballage (ex: "SP /
            # pièces de 60 g (+/- 10%)/ sous vide", "PARE ET EPLUCHE / pièces de 100 à 120g /
            # sous vide") — c'est le Conditionnement, pas un nom commercial du fournisseur (pas
            # de colonne distincte pour ça dans cette source) — corrigé le 2026-12-01, voir
            # catalogue IA-196.
            caracteristiques = ws.cell(row=r, column=col_caract).value if col_caract else None
            prix_valeur = ws.cell(row=r, column=col_prix_final).value if col_prix_final else None
            lignes.append(_ligne_base(
                lot=lot, designation=article, unite_ref="KG", fournisseur=fournisseur,
                cond=caracteristiques,
                ref=ws.cell(row=r, column=col_ref).value if col_ref else None,
                prix_ref=prix_valeur, unite_cmd="KG", prix_cmd=prix_valeur, label=label_fixe,
                origine=ws.cell(row=r, column=col_origine).value if col_origine else None,
                tva=ws.cell(row=r, column=col_tva).value if col_tva else None,
                bio=contient_bio(article, caracteristiques),
                signale=_detecte_couleur_ligne(ws, r, colonne_identite_max=7),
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


def _ecrit_ligne_canonique(ws_dst, r, ligne):
    """Une ligne, bloc Fournisseur 1 seulement — extrait de _ecrit_onglet le 2026-12-02 pour
    être réutilisable par le fichier global (qui ajoute un bloc Fournisseur 2 pour les lignes
    Lot 9/10 "produits identiques", voir _ecrit_onglet_avec_paires)."""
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
    couleur_signalee = ligne.get("signale")
    if couleur_signalee:
        # jusqu'à la colonne S (Indice I0, fin du bloc Fournisseur 1) — demandé le
        # 2026-11-26, pas toute la ligne (le reste, allergènes/TVA/Fournisseur 2-3, est
        # hors de propos ici). Couleur reprise telle que détectée dans la source (plus
        # seulement le rouge Pomona) — demandé le 2026-12-02.
        remplissage = pt.PatternFill(start_color=couleur_signalee, end_color=couleur_signalee, fill_type="solid")
        for c in range(1, pt.COL_FOURNISSEUR + 12 + 1):
            ws_dst.cell(row=r, column=c).fill = remplissage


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
        _ecrit_ligne_canonique(ws_dst, i + 3, ligne)
    if lignes:
        pt._applique_grille_complete(ws_dst, 3, 2 + len(lignes))


def _ecrit_onglet_avec_paires(ws_dst, items):
    """Comme _ecrit_onglet, mais accepte en plus des paires (lot, designation, l1, l2) — un
    bloc Fournisseur 2 s'ajoute alors (même principe que genere_comparaison_fournisseurs) pour
    les produits identiques entre 2 fournisseurs (Lot 9/10) — demandé le 2026-12-02, pour le
    fichier global de tout un dossier."""
    OFFSET2 = 13
    pt._ecrit_ligne1_info(ws_dst)
    pt._ecrit_entetes(ws_dst)
    pt._applique_largeurs_colonnes(ws_dst)
    ws_dst.row_dimensions[1].height = 43.5
    ws_dst.row_dimensions[2].height = 57.65
    for i, item in enumerate(items):
        r = i + 3
        if isinstance(item, tuple):
            lot, designation, l1, l2 = item
            ligne_principale = dict(l1)
            ligne_principale["lot"] = lot
            ligne_principale["designation"] = designation
        else:
            ligne_principale, l2 = item, None
        _ecrit_ligne_canonique(ws_dst, r, ligne_principale)
        if l2 is not None:
            pt._ecrit(ws_dst, r, pt.COL_FOURNISSEUR + OFFSET2, l2["fournisseur"])
            pt._ecrit(ws_dst, r, pt.COL_COND + OFFSET2, l2["cond"])
            pt._ecrit(ws_dst, r, pt.COL_DESIG_FOURN + OFFSET2, l2["desig_fourn"])
            pt._ecrit(ws_dst, r, pt.COL_REF + OFFSET2, l2["ref"])
            pt._ecrit(ws_dst, r, pt.COL_PRIX_REF + OFFSET2, l2["prix_ref"]).number_format = "0.00"
            pt._ecrit(ws_dst, r, pt.COL_UNITE_CMD + OFFSET2, l2["unite_cmd"])
            pt._ecrit(ws_dst, r, pt.COL_PRIX_CMD + OFFSET2, l2["prix_cmd"]).number_format = "0.00"
            pt._ecrit(ws_dst, r, pt.COL_LOCAL + OFFSET2, l2["local"])
            pt._ecrit(ws_dst, r, pt.COL_BIO + OFFSET2, l2["bio"])
            pt._ecrit(ws_dst, r, pt.COL_LABEL + OFFSET2, l2["label"])
            pt._ecrit(ws_dst, r, pt.COL_ORIGINE + OFFSET2, l2["origine"])
    if items:
        pt._applique_grille_complete(ws_dst, 3, 2 + len(items))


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
    # Accepte aussi bien un chemin sur disque (CLI) qu'un fichier en mémoire (BytesIO,
    # app.py/pretraitement_auto) — même convention que pretraitement.py/pretraitement_a_formater.py
    # — demandé le 2026-12-02 pour brancher la Vienne sur pretraitement_auto.
    if hasattr(chemin_sortie, "write"):
        chemin_sortie.seek(0)
        chemin_sortie.truncate()
        chemin_sortie.write(contenu)
        chemin_sortie.seek(0)
    else:
        with open(chemin_sortie, "wb") as f:
            f.write(contenu)
    return total


def trouve_entree_connue(nom_fichier_ou_chemin):
    """Retrouve la clé exacte (tuple de parties de chemin) d'une des entrées de `_registre` à
    partir d'un simple nom de fichier, en comparant SANS l'extension — même principe que
    `pretraitement_a_formater.trouve_entree_connue` : un fichier déposé en mémoire (app.py,
    BytesIO) arrive ici sans dossier parent, donc on compare seulement le DERNIER segment de
    chaque clé du registre. Demandé le 2026-12-02 pour brancher la Vienne sur
    `pretraitement_auto` (« como a_formater »). Renvoie la clé (tuple) si reconnue, sinon None."""
    stem = pt._normalise(paf._sans_extension_xlsx(os.path.basename(str(nom_fichier_ou_chemin))))
    for chave, _fonction in _registre(DOSSIER_ENTREE):
        if pt._normalise(paf._sans_extension_xlsx(os.path.basename(chave[-1]))) == stem:
            return chave
    return None


def transforme_fichier_connu(chemin_source, chemin_sortie, cle_registre):
    """Transforme UN SEUL fichier déjà reconnu par `trouve_entree_connue` — le pendant, pour la
    Vienne, de `pretraitement_a_formater.transforme_fichier_connu`. `chemin_source` peut être un
    chemin sur disque (CLI) ou un fichier en mémoire (BytesIO, app.py/pretraitement_auto) : les
    fonctions `_lignes_*` appellent `openpyxl.load_workbook` dessus, qui accepte les deux sans
    changement. Limite connue : les 2 entrées encore en vrai `.xls`
    (`_lignes_surgeles_xls_avec_conditionnement`, via `xlrd`) ne fonctionnent, pour l'instant,
    que depuis un chemin sur disque — `pretraitement_auto` convertit déjà tout `.xls` déposé en
    `.xlsx` AVANT la détection de format, donc ce cas précis n'est pas encore validé en direct
    depuis l'app (seulement en CLI)."""
    for chave, fonction in _registre(DOSSIER_ENTREE):
        if chave == cle_registre:
            onglets = fonction(chemin_source)
            return ecrit_classeur_multi_onglets(onglets, chemin_sortie)
    raise ValueError(f"clé de registre Vienne inconnue : {cle_registre!r}")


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


def genere_comparaison_fournisseurs(paires, chemin_saida, solos=()):
    """paires : liste de (lot, designation, ligne_fournisseur1, ligne_fournisseur2).
    solos : lignes qui n'existent que chez un seul des deux fournisseurs comparés — ajoutées en
    dessous des paires, côté Fournisseur 1 seulement (Fournisseur 2 vide) — demandé le
    2026-12-01 : ce n'est pas une erreur, juste un produit que ce fournisseur-là est seul à
    proposer."""
    OFFSET2 = 13
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Comparaison"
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
    for j, ligne in enumerate(solos):
        r = 3 + len(paires) + j
        pt._ecrit(ws, r, pt.COL_LOT, ligne["lot"])
        pt._ecrit(ws, r, pt.COL_DESIGNATION, ligne["designation"])
        pt._ecrit(ws, r, pt.COL_UNITE_REF, ligne.get("unite_ref"))
        if ligne.get("poids") is not None:
            pt._ecrit(ws, r, pt.COL_POIDS_REF, ligne["poids"])
        pt._ecrit(ws, r, pt.COL_FOURNISSEUR, ligne["fournisseur"])
        pt._ecrit(ws, r, pt.COL_COND, ligne["cond"])
        pt._ecrit(ws, r, pt.COL_DESIG_FOURN, ligne["desig_fourn"])
        pt._ecrit(ws, r, pt.COL_REF, ligne["ref"])
        pt._ecrit(ws, r, pt.COL_PRIX_REF, ligne["prix_ref"]).number_format = "0.00"
        pt._ecrit(ws, r, pt.COL_UNITE_CMD, ligne["unite_cmd"])
        pt._ecrit(ws, r, pt.COL_PRIX_CMD, ligne["prix_cmd"]).number_format = "0.00"
        pt._ecrit(ws, r, pt.COL_LOCAL, ligne["local"])
        pt._ecrit(ws, r, pt.COL_BIO, ligne["bio"])
        pt._ecrit(ws, r, pt.COL_LABEL, ligne["label"])
        pt._ecrit(ws, r, pt.COL_ORIGINE, ligne["origine"])
    total = len(paires) + len(solos)
    if total:
        pt._applique_grille_complete(ws, 3, 2 + total)
    dimensions_feuilles = notes_excel.recalcule_toutes_les_notes(wb, pt._dimensions_commentaire)
    tampon = io.BytesIO()
    wb.save(tampon)
    contenu = notes_excel.corrige_ancrage_apres_sauvegarde(tampon.getvalue(), dimensions_feuilles)
    with open(chemin_saida, "wb") as f:
        f.write(contenu)
    return len(paires)


def _calcule_paires_et_solos(onglets_fournisseur1, onglets_fournisseur2):
    """Extrait le 2026-12-02 de genere_doublons_entre_fichiers pour être réutilisé par le
    fichier global (même calcul, sans écrire de fichier)."""
    par_cle_f1 = _regroupe_par_cle(onglets_fournisseur1)
    par_cle_f2 = _regroupe_par_cle(onglets_fournisseur2)
    paires, vus = [], set()
    for _, lignes in onglets_fournisseur1:
        for l1 in lignes:
            cle = (pt._normalise(l1["lot"]), pt._normalise(l1["designation"]))
            if cle in par_cle_f2 and cle not in vus:
                vus.add(cle)
                paires.append((l1["lot"], l1["designation"], l1, par_cle_f2[cle]))
    solos = [ligne for cle, ligne in par_cle_f1.items() if cle not in par_cle_f2]
    solos += [ligne for cle, ligne in par_cle_f2.items() if cle not in par_cle_f1]
    return paires, solos


def genere_doublons_entre_fichiers(onglets_fournisseur1, onglets_fournisseur2, chemin_saida):
    paires, solos = _calcule_paires_et_solos(onglets_fournisseur1, onglets_fournisseur2)
    return genere_comparaison_fournisseurs(paires, chemin_saida, solos=solos)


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
# RÈGLE (confirmée le 2026-12-01, généralise ce qui existait "pour l'instant" seulement pour
# Pomona Episaveurs depuis le 2026-11-26) : quand un fichier source a plusieurs Lots, chacun sur
# son propre onglet, le fichier transformé correspondant les empile dans une SEULE feuille — en
# plus (jamais à la place) du fichier par onglet, gardé pour l'analyse détaillée/les
# comparaisons (genere_doublons_*). S'applique à tout fichier multi-Lots rencontré, pas
# seulement ceux déjà listés ci-dessous.

def genere_fichier_final_lots_empiles(onglets, chemin_saida, nom_onglet="Vienne"):
    lignes_concatenees = []
    for _, lignes in onglets:
        lignes_concatenees.extend(lignes)
    # Triées par numéro de Lot — demandé le 2026-12-02 (oublié la première fois sur le fichier
    # global laitiers).
    def _numero_lot(ligne):
        m = RE_LOT_NUM.search(str(ligne["lot"])) if ligne["lot"] else None
        return int(m.group(1)) if m else 999
    lignes_concatenees.sort(key=_numero_lot)
    return ecrit_classeur_multi_onglets([(nom_onglet, lignes_concatenees)], chemin_saida)


def genere_fichier_combine_laitiers_lot9(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """Lot 9 Yaourts fermiers : LE PRE JOLY (zones 9-1/9-3) et LES PRAIRIES DE LA GARTEMPE
    (zones 9-2/9-4) couvrent le même Lot, même produits, juste des zones différentes — demandé
    le 2026-12-01 : un seul fichier, un onglet par zone (comme RESALIS le fait déjà en interne
    avec ses propres zones), pas une fusion/empilement dans une seule feuille."""
    dossier_relatif = os.path.join(dossier_entree, "PRODUITS LAITIERS 1ER OCTOBRE 2026")
    onglets_f1 = _lignes_laitiers_zone(os.path.join(dossier_relatif, "BPU LE PRE JOLY - prix au 01.10.2026.xlsx"), "LE PRE JOLY")
    onglets_f2 = _lignes_laitiers_zone(os.path.join(dossier_relatif, "BPU LES PRAIRIES DE LA GARTEMPE - prix au 01.10.2026.xlsx"), "LES PRAIRIES DE LA GARTEMPE")
    chemin = os.path.join(dossier_sortie, "PRODUITS LAITIERS 1ER OCTOBRE 2026",
                           "LOT 9 YAOURTS FERMIERS (toutes zones, Le Pre Joly + Les Prairies de la Gartempe).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return ecrit_classeur_multi_onglets(onglets_f1 + onglets_f2, chemin)


def genere_final_passion_froid_laitiers(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """PASSION FROID (laitiers) a 3 Lots (1/3/7) dans le même fichier source — demandé le
    2026-12-01 : un fichier à part avec les 3 empilés dans une seule feuille."""
    dossier_relatif = os.path.join(dossier_entree, "PRODUITS LAITIERS 1ER OCTOBRE 2026")
    onglets = _lignes_laitiers_industrielle(os.path.join(dossier_relatif, "BPU PASSION FROID - prix au 01.10.2026.xlsx"), "PASSION FROID")
    chemin = os.path.join(dossier_sortie, "PRODUITS LAITIERS 1ER OCTOBRE 2026",
                           "BPU PASSION FROID - prix au 01.10.2026 (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


def genere_final_pro_a_pro_sodeger_laitiers(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """PRO A PRO SODEGER (laitiers) a 3 Lots (2/5/8) dans le même fichier source — demandé le
    2026-12-01 : un fichier à part avec les 3 empilés dans une seule feuille."""
    dossier_relatif = os.path.join(dossier_entree, "PRODUITS LAITIERS 1ER OCTOBRE 2026")
    onglets = _lignes_laitiers_industrielle(os.path.join(dossier_relatif, "BPU PRO A PRO SODEGER - prix au 01.10.2026.xlsx"), "PRO A PRO SODEGER")
    chemin = os.path.join(dossier_sortie, "PRODUITS LAITIERS 1ER OCTOBRE 2026",
                           "BPU PRO A PRO SODEGER - prix au 01.10.2026 (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


def genere_final_charcuterie(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """TARIFS MENSUELS CHARCUTERIE a 3 Lots (5/6/7), mais chacun dans son PROPRE fichier source
    (pas un seul fichier à onglets multiples comme les laitiers) — demandé le 2026-12-02, "faça
    o mesmo em charcuterie" : un fichier à part avec les 3 empilés dans une seule feuille,
    triés par Lot."""
    dossier_relatif = os.path.join(dossier_entree, "TARIFS MENSUELS CHARCUTERIE")
    onglets = []
    for nom, fournisseur in (
        ("LOT 5 Merguez.xlsx", "SYSCO"),
        ("LOT 6 Charcuterie artisanale.xlsx", "LE FARCI POITEVIN"),
        ("LOT 7 autres charcuteries QUALITE SUPERIEURE.xlsx", "PASSION FROID"),
    ):
        onglets.extend(_lignes_charcuterie(os.path.join(dossier_relatif, nom), fournisseur))
    chemin = os.path.join(dossier_sortie, "TARIFS MENSUELS CHARCUTERIE",
                           "TARIFS MENSUELS CHARCUTERIE (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


def genere_final_viande(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """TARIFS MENSUELS VIANDE a 3 Lots (1/2/4), chacun dans son PROPRE fichier source — demandé
    le 2026-12-02, même principe que charcuterie : un fichier à part, 3 Lots empilés dans une
    seule feuille, triés par Lot."""
    dossier_relatif = os.path.join(dossier_entree, "TARIFS MENSUELS VIANDE")
    onglets = []
    for nom, fournisseur, kw in (
        ("LOT 1 BOEUF -4 sous lots.xlsx", "SA CHATEAUROUX-VIANDE", {}),
        ("LOT 2 VEAU.xlsx", "SA CHATEAUROUX-VIANDE", {}),
        ("LOT 4 BOEUF LABEL ROUGE.xlsx", "SOCOPA", {"label_fixe": "Label Rouge"}),
    ):
        onglets.extend(_lignes_viande(os.path.join(dossier_relatif, nom), fournisseur, **kw))
    chemin = os.path.join(dossier_sortie, "TARIFS MENSUELS VIANDE",
                           "TARIFS MENSUELS VIANDE (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


def genere_final_surgeles(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """Prix surgelés : 7 Lots (1 à 7), chacun dans son PROPRE fichier source (Achille Bertrand
    en a même 2 — Lot 1 et Lot 4 — sur des onglets séparés du même classeur) — demandé le
    2026-12-02 : un fichier à part, les 7 Lots empilés dans une seule feuille, triés par Lot."""
    dossier_relatif = os.path.join(dossier_entree, "Prix surgelés au 1er octobre 2026", "Prix au 1er octobre 2026")
    onglets = []
    for nom, fournisseur, fonction in (
        ("BPU Achille Bertrand- Prix octobre 2026.xlsx", "ACHILLE BERTRAND", _lignes_surgeles_simples),
        ("BPU SIRF - Prix octobre 2026.xlsx", "SIRF", _lignes_surgeles_simples),
        ("BPU SYSCO - Prix octobre 2026.xlsx", "SYSCO", _lignes_surgeles_simples),
        ("BPU Passion froid - Prix octobre 2026.xls", "PASSION FROID", _lignes_surgeles_xls_avec_conditionnement),
        ("BPU Pro à pro - Prix octobre 2026.xls", "PRO A PRO", _lignes_surgeles_xls_avec_conditionnement),
    ):
        onglets.extend(fonction(os.path.join(dossier_relatif, nom), fournisseur))
    chemin = os.path.join(dossier_sortie, "Prix surgelés au 1er octobre 2026",
                           "Prix surgelés au 1er octobre 2026 (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


def genere_final_pomona_episaveurs(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    dossier_relatif = os.path.join(dossier_entree, "PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026")
    onglets = _lignes_epicerie(os.path.join(dossier_relatif, "POMONA EPISAVEURS - prix au 01.10.2026.xlsx"), "POMONA EPISAVEURS", "pomona")
    chemin = os.path.join(dossier_sortie, "PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026",
                           "POMONA EPISAVEURS - prix au 01.10.2026 (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


def genere_final_epicerie(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """Épicerie : 20 Lots au total (1 à 20), répartis entre 5 fournisseurs chacun dans son
    PROPRE fichier source (Pomona Episaveurs en a 14 à lui seul, sur des onglets séparés du même
    classeur) — demandé le 2026-12-02 : un fichier à part, les 20 Lots empilés dans une seule
    feuille, triés par Lot."""
    dossier_relatif = os.path.join(dossier_entree, "PRIX EPICERIE AU 1ER OCTOBRE 2026", "PRIX AU 1ER OCTOBRE 2026")
    onglets = []
    for nom, fournisseur, style in (
        ("FRANCE CULINAIRE - prix au 01.10.2026.xlsx", "FRANCE CULINAIRE", "france_culinaire"),
        ("POMONA EPISAVEURS - prix au 01.10.2026.xlsx", "POMONA EPISAVEURS", "pomona"),
        ("PRO A PRO - prix au 01.10.2026.xlsx", "PRO A PRO", "pro_a_pro"),
        ("SYSCO - prix au 01.10.2026.xlsx", "SYSCO", "sysco"),
        ("TRANSGOURMET - prix au 01.10.2026.xlsx", "TRANSGOURMET", "transgourmet"),
    ):
        onglets.extend(_lignes_epicerie(os.path.join(dossier_relatif, nom), fournisseur, style))
    chemin = os.path.join(dossier_sortie, "PRIX EPICERIE AU 1ER OCTOBRE 2026",
                           "PRIX EPICERIE AU 1ER OCTOBRE 2026 (final, lots empilés).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    return genere_fichier_final_lots_empiles(onglets, chemin)


def genere_fichier_global_laitiers(dossier_entree=DOSSIER_ENTREE, dossier_sortie=DOSSIER_SORTIE):
    """Tout PRODUITS LAITIERS 1ER OCTOBRE 2026 dans un seul fichier, une seule feuille — demandé
    le 2026-12-02. Lot 9 et Lot 10 (répartis entre 2 fichiers chacun) y entrent sous la forme
    "produits identiques" déjà construite (paires Fournisseur1/Fournisseur2 + lignes solo), pas
    comme des lignes indépendantes par fournisseur — redondant avec le produit déjà représenté
    une fois dans la paire."""
    dossier_relatif = os.path.join(dossier_entree, "PRODUITS LAITIERS 1ER OCTOBRE 2026")
    j = lambda nom: os.path.join(dossier_relatif, nom)

    items = []
    for nom, fournisseur in (
        ("BPU GUILMOT GAUDAIS - prix au 01.10.2026.xlsx", "GUILMOT GAUDAIS"),
        ("BPU PASSION FROID - prix au 01.10.2026.xlsx", "PASSION FROID"),
        ("BPU PRO A PRO SODEGER - prix au 01.10.2026.xlsx", "PRO A PRO SODEGER"),
        ("BPU SYSCO - prix au 01.10.2026.xlsx", "SYSCO"),
    ):
        for _, lignes in _lignes_laitiers_industrielle(j(nom), fournisseur):
            items.extend(lignes)

    onglets_f1_lot9 = _lignes_laitiers_zone(j("BPU LE PRE JOLY - prix au 01.10.2026.xlsx"), "LE PRE JOLY")
    onglets_f2_lot9 = _lignes_laitiers_zone(j("BPU LES PRAIRIES DE LA GARTEMPE - prix au 01.10.2026.xlsx"), "LES PRAIRIES DE LA GARTEMPE")
    onglets_f1_lot10 = _lignes_laitiers_zone(j("BPU LA FERME DU MARAS - prix au 01.10.2026.xlsx"), "LA FERME DU MARAS")
    onglets_f2_lot10 = _lignes_laitiers_zone(j("BPU PETIT SIGNE - prix au 01.10.2026.xlsx"), "PETIT SIGNE")
    for onglets_f1, onglets_f2 in ((onglets_f1_lot9, onglets_f2_lot9), (onglets_f1_lot10, onglets_f2_lot10)):
        paires, solos = _calcule_paires_et_solos(onglets_f1, onglets_f2)
        items.extend(paires)
        items.extend(solos)

    def _numero_lot(item):
        lot = item[0] if isinstance(item, tuple) else item["lot"]
        m = RE_LOT_NUM.search(str(lot)) if lot else None
        return int(m.group(1)) if m else 999
    items.sort(key=_numero_lot)

    chemin = os.path.join(dossier_sortie, "PRODUITS LAITIERS 1ER OCTOBRE 2026",
                           "PRODUITS LAITIERS 1ER OCTOBRE 2026 (fichier global, tous lots).xlsx")
    os.makedirs(os.path.dirname(chemin), exist_ok=True)
    wb_dst = openpyxl.Workbook()
    ws_dst = wb_dst.active
    ws_dst.title = "Vienne"
    _ecrit_onglet_avec_paires(ws_dst, items)
    dimensions_feuilles = notes_excel.recalcule_toutes_les_notes(wb_dst, pt._dimensions_commentaire)
    tampon = io.BytesIO()
    wb_dst.save(tampon)
    contenu = notes_excel.corrige_ancrage_apres_sauvegarde(tampon.getvalue(), dimensions_feuilles)
    with open(chemin, "wb") as f:
        f.write(contenu)
    return len(items)


if __name__ == "__main__":
    for nom, resultado in transforme_dossier_vienne().items():
        print(f"{nom}: {resultado}")
    print("duplicados porc fermier:", genere_doublons_porc_fermier())
    print("duplicados laitiers lot9:", genere_doublons_laitiers_lot9())
    print("duplicados laitiers lot10:", genere_doublons_laitiers_lot10())
    print("combine laitiers lot9:", genere_fichier_combine_laitiers_lot9())
    print("final passion froid laitiers:", genere_final_passion_froid_laitiers())
    print("final pro a pro sodeger laitiers:", genere_final_pro_a_pro_sodeger_laitiers())
    print("final charcuterie:", genere_final_charcuterie())
    print("final viande:", genere_final_viande())
    print("final surgeles:", genere_final_surgeles())
    print("final pomona episaveurs:", genere_final_pomona_episaveurs())
    print("final epicerie:", genere_final_epicerie())
    print("fichier global laitiers:", genere_fichier_global_laitiers())
