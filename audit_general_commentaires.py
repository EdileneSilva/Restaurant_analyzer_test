"""
Audit de cohérence unités/prix — VERSION "COMMENTAIRES SEULEMENT"
================================================================================

Variante de `audit_general.py` demandée pour une version du fichier destinée à quelqu'un qui
ne travaille pas avec ce fichier au quotidien. Règle générale : toute DÉCISION DE CONTENU
(l'unité de référence/de commande semble incohérente avec le conditionnement et le ratio, un
prix semble faux...) n'est que surlignée avec un commentaire en langage courant expliquant
simplement ce qu'on pense que la valeur devrait être — rien n'est changé, à valider par une
personne. Sauf pour une liste précise de corrections purement MÉCANIQUES, qui ne demandent
aucun jugement et sont donc écrites directement, sans surlignage ni commentaire (exactement
comme dans `audit_general.py`) :
  - le "X" de Bio et le nom du label (ex: "LABEL ROUGE", "CE2") quand ils sont trouvés dans
    le texte ;
  - le numéro de Lot (zéro ajouté devant 1-9) ;
  - les synonymes déjà reconnus d'une unité (kilo/kilogramme -> KG, litre -> L, pièce/piece ->
    PC — SAUF "Unité", qui reste tel quel : c'est un code à part entière accepté par la base,
    pas une simple variante de "pièce") ;
    une abréviation déjà reconnue d'un récipient déjà correct (ex: "BQT" -> "BARQUETTE") ;
  - les petites fautes de frappe de récipient (ex: "BARQUETE" -> "BARQUETTE"), le "VRAC" d'un
    conditionnement vide mais confirmé par les prix, et une plage de cellules Excel collée par
    erreur au milieu du texte.
Exception inverse : "Poids à l'unité de référence", quand la case est vide, est rempli
directement MAIS avec un commentaire expliquant pourquoi (contrairement à `audit_general.py`,
silencieux sur ce point précis) — et l'unité de référence/de commande n'est JAMAIS signalée
comme "champ obligatoire vide" : laisser l'unité correcte est la responsabilité de l'équipe
d'audit, pas de la personne qui remplit le fichier ; cette version ne vérifie l'unité que pour
sa cohérence avec le conditionnement et le ratio. Autre différence : le remplacement d'un mot
non reconnu par la base par son équivalent officiel (ex: "COLIS" -> "CARTON") ne s'applique
PAS ici — cette préoccupation d'intégration technique ne concerne que `audit_general.py`.

Lit les mêmes fichiers que `audit_general.py` (dossier `pret_pour_audit/`), mais écrit dans un
dossier séparé (`commented_files/`) pour ne jamais mélanger les deux versions.

Usage :
    python audit_general_commentaires.py
    (lit tous les .xlsx de pret_pour_audit/, écrit les fichiers commentés + rapports dans
    commented_files/)
"""

import io
import os
import re
import statistics
import sys
import unicodedata
from decimal import Decimal, ROUND_HALF_UP

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import first_scripts.first_attempt_v2_prototype as motor  # noqa: E402  (règles de cohérence déjà validées)

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill, Font, Alignment

import notes_excel

# ============================================================================
# DOSSIERS
# ============================================================================

DOSSIER_PROJET = os.path.dirname(os.path.abspath(__file__))
DOSSIER_ENTREE = os.path.join(DOSSIER_PROJET, "pret_pour_audit")
DOSSIER_SORTIE = os.path.join(DOSSIER_PROJET, "commented_files")

# ============================================================================
# EXTENSION DE VOCABULAIRE — récipients, unités et fautes de frappe fréquentes,
# accumulées au fil des fichiers déjà traités (fruits/légumes/viande ET laitier/traiteur).
# Ces objets surchargent ceux importés de first_attempt_v2_prototype.py, sans modifier ce
# fichier source partagé.
# ============================================================================

MOTS_CONTENANT = ["sac", "seau", "brique", "barquette", "barq", "bq", "bidon", "outre", "colis",
                  "pot", "sachet", "carton",
                  "ct",  # abréviation de "carton" trouvée par centaines dans un fichier réel
                         # (LOIRET, Conditionnement du type "ct x N pc X g") — demandé le
                         # 2026-11-27.
                  "bt",  # abréviation de "boite" (PAS "bouteille", comme cru à tort règle n°88 —
                         # voir CONTENANT_ABREGE et catalogue n°93) dans le même fichier LOIRET,
                         # même format ("bt x N pc X g/ml") — demandé le 2026-11-30.
                  "poche", "cageot", "boite", "boîte", "filet",
                  "bouteille",
                  "bouteile",  # faute de frappe fréquente ('BOUTEILES', 1 seul L)
                  "caisse", "plaque", "plateau", "clayette", "pack", "gourde", "botte",
                  "bac", "coffret", "plaquette", "paquet", "etui", "étui", "bombe",
                  "bocal", "flacon", "tube",
                  # "Bib" (Bag-in-Box, ex: "Bib 10kg", "Bib de 5L") : récipient réellement
                  # nommé dans le Conditionnement de la famille Webgerest CD45, mais sans
                  # équivalent officiel connu — reconnu tel quel (jamais substitué), en
                  # attendant une décision métier. Demandé le 2026-11-13.
                  "bib"]
_MOTS_REGEX = "pi[eè]ce|" + "|".join(MOTS_CONTENANT)

# "GR" (abréviation très fréquente de gramme) est absent du vocabulaire d'origine, qui ne
# connaît que "g"/"gramme" — ce qui faisait échouer le parsing de la plupart des
# conditionnements ('COLIS DE 10 X 250 GR'...). "gr" doit être listé AVANT "g" dans
# l'alternance (sinon "g" seul matche et laisse le "r" de côté, ce qui fait échouer
# l'ancrage de fin de motif).
_UNITES_REGEX = "kg|kilo|gr|g|gramme|l|litre|ml|cl|mg"
motor.FACTEUR_VERS_KG_OU_L["gr"] = 0.001
motor.base_depuis_unite = lambda unite: (
    "kg" if unite.lower() in ("kg", "kilo", "g", "gr", "gramme", "mg", "k") else "l")

# Tolérance utilisée partout pour valider un ratio Prix commande ÷ Prix référence contre une
# quantité attendue (5 % jugé trop permissif, 2 % trop strict — des cas réels ne passaient pas
# à très peu près — stabilisé à 3 %).
motor.TOLERANCE_RATIO = 0.03

# Palette de couleurs simplifiée (demandée pour remplacer les 8 couleurs d'origine, dont
# certaines se recouvraient sémantiquement) :
# - Mudança direta / changement confirmé (D/K/L recalculés OU LOT confirmé par le ratio,
#   mêmes conventions, aucune vraie différence) : une seule couleur.
# - Signalements "incohérence" / "sans explication" : chacun sa couleur, mais fusionnés entre
#   les variantes qui ne faisaient de toute façon que des doublons historiques.
# - Cellule vide / aucune conversion fiable : gris neutre.
# - Copie possible (même Référence+prix, ou même Désignation de l'article) : une seule couleur.
# - Ligne dupliquée entière : reste en rouge plein (inchangé).
#
# IMPORTANT : ces constantes restent LOGIQUES, pas seulement d'affichage — plusieurs endroits du
# code (ex. reconsidere_prix_inexplique, et son équivalent dans le moteur partagé) comparent
# `resultat.couleur_m == motor.COULEUR_PRIX_INEXPLIQUE` pour savoir QUELLE règle a posé cette
# couleur, pas seulement pour l'affichage. Les rendre identiques entre elles (ex: confondre
# COULEUR_PRIX_INEXPLIQUE et COULEUR_RATIO_SUSPECT) casse ces comparaisons et fait
# déclencher/annuler la mauvaise règle sur la mauvaise ligne — régression trouvée en validant
# (fichier LOIRET lignes 408/410/411/412, catalogue n°108). La palette "sémaphore" à 4 couleurs
# demandée le 2026-12-01 est appliquée séparément, uniquement à l'AFFICHAGE (voir
# PALETTE_AFFICHAGE_SEMAPHORE et _couleur_affichage plus bas) — ces constantes-ci restent
# distinctes entre elles comme avant.
motor.COULEUR_LOT_CONFIRME = motor.COULEUR_UNITE_TRANSFORMEE = "FF93CDDC"
motor.COULEUR_A_VERIFIER = "FFBFBFBF"
motor.COULEUR_RATIO_SUSPECT = motor.COULEUR_COMMANDE_SUSPECTE = "FFD5A6BD"
motor.COULEUR_COUSTERON = motor.COULEUR_PRIX_INEXPLIQUE = "FF92D050"
motor.COULEUR_COPIE_POSSIBLE = "FFFF6969"
# Champ obligatoire vide (bloque l'intégration en base) — distinct des 6 couleurs ci-dessus,
# qui parlent toutes de cohérence/changement, jamais de complétude. Les champs optionnels vides
# réutilisent le gris existant (COULEUR_A_VERIFIER), déjà "cellule vide" partout ailleurs.
COULEUR_CHAMP_OBLIGATOIRE_VIDE = "FFFABF8F"
# Prix à 0€ (règle n°46) : distinct du gris générique (COULEUR_A_VERIFIER, "cellule vide/aucune
# conversion fiable", utilisé partout ailleurs) pour qu'un prix à 0€ reste repérable à l'œil
# parmi toutes les autres cellules grises de la feuille — mais reste discret (couleur pâle,
# pas aussi voyante que l'orange "champ obligatoire" ou le rose "ratio suspect"), car c'est une
# donnée probablement manquante plutôt qu'une vraie incohérence à corriger. Demandé par
# l'utilisateur le 2026-11-10.
COULEUR_PRIX_ZERO = "FFD9D2E9"

# Palette "sémaphore" à 4 couleurs, demandée le 2026-12-01 : la simplification ci-dessus (8
# couleurs visuellement distinctes) restait encore jugée confuse — en plus, le vert choisi pour
# "prix inexpliqué"/"cousteron" était contre-intuitif (le vert signale d'habitude "tout va
# bien", pas un problème). Organisée par ACTION à faire plutôt que par origine technique,
# puisque c'est ce que lit quelqu'un qui ne travaille pas avec ce fichier au quotidien :
#   🟢 vert   — déjà ajusté automatiquement (mécanique) : rien à décider, juste confirmer.
#   🟡 jaune  — ambigu, une question pour la personne : rien n'a changé, à elle de décider
#               (couvre aussi les champs OPTIONNELS vides — pas bloquant, juste à vérifier).
#   🟠 orange — il manque quelque chose (champ OBLIGATOIRE vide, ou prix à 0€) : bloque ou
#               retarde l'intégration.
#   🔴 rouge  — un vrai problème : incohérence confirmée, copie possible, ou ligne dupliquée/
#               résiduelle (celle-ci reste en rouge plein distinct, COULEUR_DUPLICATA plus bas —
#               même famille de couleur, juste plus saturée pour une ligne entière).
# Appliquée UNIQUEMENT à l'affichage (voir _couleur_affichage, appelé par marque() et par les
# rares endroits qui posent un fill sans passer par marque()) — jamais aux constantes logiques
# ci-dessus, qui doivent rester distinctes pour les comparaisons internes.
# Tons plus saturés (demandé le 2026-12-01 : les premiers tons pastel passaient trop
# inaperçus) — mêmes 4 couleurs logiques, juste plus vives.
PALETTE_AFFICHAGE_SEMAPHORE = {
    motor.COULEUR_LOT_CONFIRME: "FF70AD47",          # vert
    motor.COULEUR_A_VERIFIER: "FFFFC000",            # jaune/or
    motor.COULEUR_RATIO_SUSPECT: "FFFF0000",         # rouge
    motor.COULEUR_COUSTERON: "FFFF0000",             # rouge
    motor.COULEUR_COPIE_POSSIBLE: "FFFF0000",        # rouge
    COULEUR_CHAMP_OBLIGATOIRE_VIDE: "FFED7D31",      # orange
    COULEUR_PRIX_ZERO: "FFED7D31",                   # orange
}


def _couleur_affichage(couleur):
    """Convertit une couleur LOGIQUE (voir le commentaire plus haut) vers sa couleur d'AFFICHAGE
    dans la palette sémaphore à 4 couleurs — ne change jamais la couleur logique elle-même,
    seulement ce qui est effectivement peint dans la cellule."""
    return PALETTE_AFFICHAGE_SEMAPHORE.get(couleur, couleur)
# 'unité'/'UNITÉ' manquait de CATEGORIES_COMMANDE (seuls 'piece'/'pièce'/'pot'/'pu' y
# pointaient vers 'pc') : categorie_commande('unité') renvoyait donc 'unite' tel quel, une
# catégorie que verifie_unite_commande_etendue ne traite dans AUCUNE de ses exceptions
# ("cat == 'pc' and ..."), faute de connaître l'existence de 'unite'. Résultat : une Unité de
# commande 'unité' se faisait signaler à tort comme incohérente dès qu'un SEUL mot de
# contenant (ex: 'boîte') apparaissait n'importe où dans la Désignation, même sans rapport
# avec la quantité commandée (ex: 'poudre de tomates - boîte de 900 g', Conditionnement déjà
# 'unité' tout court — vu sur Base IANOR AGAPE 16 Epicerie, ligne 40). Trouvé le 2026-11-10.
motor.CATEGORIES_COMMANDE = {
    **motor.CATEGORIES_COMMANDE,
    "unite": "pc",
    # 'pce' (abréviation très fréquente de "pièce", ex: fichier LOIRET) manquait aussi —
    # categorie_commande('PCE') renvoyait 'pce' tel quel, jamais regroupé avec 'pc'/'piece'/
    # 'unite', alors que 'pce' est déjà reconnu comme abréviation de "pièce" ailleurs
    # (ABREVIATIONS_CONTENANT_RECONNUES). Trouvé le 2026-11-30 (catalogue n°88/90).
    "pce": "pc",
    # Même bug que "unite" ci-dessus, pour les mots en toutes lettres de kg/L : seuls les
    # codes courts "kg"/"l" étaient reconnus, jamais "litre(s)"/"kilo(s)"/"kilogramme(s)" —
    # categorie_commande("litre") renvoyait donc "litre" tel quel, une catégorie qu'aucune
    # exception de verifie_unite_commande_etendue ne traite ("cat in ('kg','l')" échoue sur
    # "litre" ≠ "l") : une Unité de commande "litre" se faisait signaler à tort comme
    # incohérente dès qu'un mot de contenant apparaissait dans le Conditionnement, même pour
    # un contenant d'UNE seule unité (ex: "bouteille de 1 l", Conditionnement et Unité de
    # commande déjà cohérents). Trouvé le 2026-11-10 sur Base IANOR AGAPE 16 Epicerie, ligne
    # 115 ("extrait de vanille", Unité de commande "litre", Conditionnement "bouteille de 1 l").
    "litre": "l", "litres": "l",
    "kilo": "kg", "kilos": "kg", "kilogramme": "kg", "kilogrammes": "kg",
}

motor.PACKAGE_TYPES = tuple(MOTS_CONTENANT)
# Un ou plusieurs mots qualificatifs (matière, ou...) insérés entre le récipient et sa
# quantité ('CAISSE BOIS 10 KG', 'CAGEOT BOIS OU CARTON 5KG', 'COLIS NUE 2 KG'...) — observé
# dans des fichiers réels, mots variables (bois/carton/nue/poly/verre/ou...), jamais une liste
# fermée à maintenir : on tolère n'importe quelle suite de mots ALPHABÉTIQUES à cet endroit
# (jamais "de" lui-même, pour ne pas interférer avec l'alternative "(?:de\s+)?" déjà
# existante). Le récipient retenu reste le premier mot (groupe 1, ancré en ^) : les mots
# suivants ne sont que des qualificatifs de matière, jamais un second récipient. Un marqueur
# de comptage collé 'x<N>' ('COLIS X960 5 KG' : un colis de 960 pièces, 5 kg au total) est
# toléré ici de la même façon — il décrit le nombre de pièces, une information à part du poids
# total qui suit, pas un second récipient non plus.
_MOT_QUALIFICATIF = r"(?:(?!de\b)(?:[A-Za-zÀ-ÿ]+|x\d+)\s+)*"
motor.RE_TYPE = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+{_MOT_QUALIFICATIF}(?:de\s+)?([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)
motor.RE_CONTENANT_MULTIPLIE = re.compile(
    rf"^\s*(\d+)\s*({_MOTS_REGEX})s?\s+{_MOT_QUALIFICATIF}(?:de\s+)?([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)
motor.RE_TRIPLE = re.compile(
    rf"^\s*(\d+)\s*x\s*(\d+)\s*x\s*([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)
# "k" seul (sans le "g") accepté UNIQUEMENT dans motor.RE_DOUBLE (format bare 'N x QTY' du
# Conditionnement, ex: '1x10k' pour '1x10kg') — jamais dans _UNITES_REGEX lui-même, qui est
# aussi utilisé par des motifs qui scannent la DÉSIGNATION fournisseur (RE_LIBRE,
# RE_QUANTITE_DESIGNATION) : ce même fichier LOIRET écrit des poids comme '3K1' (= 3,1 kg, 'K'
# sert ici de séparateur décimal) ou '1K5'/'2K593' en Désignation fournisseur — y reconnaître
# "k" comme une unité ferait lire "3K1" comme "3 kg" (en ignorant le "1" final), une fausse
# lecture trouvée en validant (ligne 317, 'BRIE 24% LP 3K1', cassée par une première version de
# cette règle qui ajoutait "k" à _UNITES_REGEX globalement). Demandé le 2026-12-01 (catalogue
# n°98, fichier LOIRET ligne 263 : Conditionnement '1x10k', ratio Prix commande ÷ Prix
# référence = 10.0, confirme exactement cette lecture).
motor.FACTEUR_VERS_KG_OU_L["k"] = 1
motor.RE_DOUBLE = re.compile(
    rf"^\s*(\d+)\s*x\s*([\d,.]+)\s*({_UNITES_REGEX}|k)\s*$", re.I)
motor.RE_LIBRE = re.compile(rf"([\d,.]+)\s*({_UNITES_REGEX})\b", re.I)
# Comme RE_LIBRE, mais tolère un multiplicateur 'x' collé juste après l'unité, sans espace
# ('1,2KGx6') — fréquent dans la Désignation fournisseur (texte libre), contrairement au
# Conditionnement, plus structuré, où RE_LIBRE (avec \b) suffit.
RE_QUANTITE_DESIGNATION = re.compile(rf"([\d,.]+)\s*({_UNITES_REGEX})(?![a-wyzà-öø-ÿ])", re.I)

# Même multiplicateur collé ('125GX4'), mais en capturant aussi le nombre lui-même (pas
# seulement poids+unité comme RE_QUANTITE_DESIGNATION ci-dessus) : utile quand le Conditionnement
# ne nomme qu'un "lot" sans en préciser la taille (ex: '12x1lot') — la vraie taille du lot (ici
# 4) ne se lit alors QUE dans la Désignation fournisseur/de l'article, collée juste après le
# poids d'une pièce. Demandé le 2026-12-01 (catalogue n°101, fichier LOIRET lignes 378/380/382
# et plusieurs autres : Conditionnement '12x1lot', Désignation fournisseur '...125GX4' — le
# ratio (48) correspond à 12 lots × 4 pièces, jamais confirmé jusqu'ici faute de connaître la
# taille du lot).
RE_MULTIPLICATEUR_COLLE_DESIGNATION = re.compile(rf"([\d,.]+)\s*({_UNITES_REGEX})x(\d+)\b", re.I)
# Mot de récipient trouvé dans le Conditionnement -> mot écrit dans l'Unité de commande. Pour
# un mot déjà dans la liste d'unités acceptées par la base (voir la feuille 'Unités' du
# fichier de référence métier), on garde ce mot tel quel (juste la bonne orthographe/casse).
# Pour un mot identifié comme NON reconnu par la base (catalogue
# unites_commande_non_reconnues.xlsx, colonne "Unité de remplacement", remplie par le métier),
# on écrit directement le remplacement officiel au lieu du mot d'origine — ex: 'COLIS' (non
# reconnu) devient 'CARTON', 'PLAQUE' devient 'PLATEAU', 'PACK' devient 'LOT'. Ne concerne QUE
# l'Unité de commande (seul endroit où ce dictionnaire est utilisé dans ce fichier) — l'Unité
# de référence n'y touche jamais (voir plus haut dans ce fichier : son vocabulaire reste
# volontairement simple, PC/KG/L, jamais un nom de contenant).
# VERSION "COMMENTAIRES SEULEMENT" : contrairement à audit_general.py, ce dictionnaire ne
# remplace PAS les mots non reconnus par la base (COLIS -> CARTON, PLAQUE -> PLATEAU...) — ce
# remplacement est une préoccupation d'intégration technique, pas une erreur de contenu. Cette
# version se contente de corriger la graphie/les abréviations (bouteile -> BOUTEILLE, bq/barq
# -> BARQUETTE), chaque mot restant sinon lui-même : si la personne a écrit 'COLIS' et que ça
# correspond bien au conditionnement et au ratio, ce n'est pas à elle de connaître le code
# officiel de la base — on ne touche à rien.
motor.CONTENANT_ABREGE = {
    # Casse exacte vérifiée le 2026-11-12 contre la liste officielle fournie par
    # l'utilisatrice (capture d'écran de la feuille "Unités" du fichier de référence métier) :
    # presque tout est en MAJUSCULES, SAUF "Poche" et "Unité" (voir EQUIVALENTS_OFFICIELS_BASE
    # plus bas) — seule la 1ère lettre en majuscule.
    "sac": "SAC", "piece": "PIECE", "seau": "SEAU",
    "barquette": "BARQUETTE", "barq": "BARQUETTE", "bq": "BARQUETTE",
    "bidon": "BIDON", "pot": "POT", "sachet": "SACHET",
    "carton": "CARTON", "ct": "CARTON",
    "poche": "Poche", "bouteille": "BOUTEILLE", "bouteile": "BOUTEILLE",
    "boite": "BOITE", "boîte": "BOITE",
    # "bt" : abréviation de "boite" (PAS "bouteille", comme supposé à tort dans la règle n°88)
    # — confirmé le 2026-11-30 sur 7 lignes réelles du fichier LOIRET où l'Unité de commande
    # D'ORIGINE était déjà 'BOITE' avec un Conditionnement "bt x N pc ...". Catalogue n°93.
    "bt": "BOITE",
    "plateau": "PLATEAU", "paquet": "PAQUET", "botte": "BOTTE",
    "colis": "COLIS", "cageot": "CAGEOT", "caisse": "CAISSE", "filet": "FILET",
    "etui": "ETUI", "étui": "ETUI", "plaque": "PLAQUE", "pack": "PACK",
    "brique": "BRIQUE", "coffret": "COFFRET", "clayette": "CLAYETTE", "gourde": "GOURDE",
    "bocal": "BOCAL", "outre": "OUTRE", "flacon": "FLACON", "plaquette": "PLAQUETTE",
    "tube": "TUBE", "bombe": "BOMBE", "bac": "BAC",
}

# Exception demandée au principe ci-dessus : utilisé UNIQUEMENT pour reconnaître qu'une unité
# de commande DÉJÀ écrite correspond déjà à l'équivalent officiellement accepté par la base
# (ex: conditionnement parle de 'colis', mais la case dit déjà 'CARTON', qui EST le
# remplacement officiel de 'colis') — jamais pour proposer activement ce remplacement. Si
# c'est déjà écrit comme ça, c'est justement le résultat recherché : rien à signaler.
EQUIVALENTS_OFFICIELS_BASE = {
    "colis": "CARTON", "cageot": "PLATEAU", "caisse": "CARTON", "filet": "SAC",
    "etui": "PAQUET", "étui": "PAQUET", "plaque": "PLATEAU", "pack": "LOT",
    "brique": "Unité", "coffret": "BOITE", "clayette": "PLATEAU", "gourde": "SACHET",
    "bocal": "POT", "outre": "BIDON", "flacon": "BOUTEILLE", "plaquette": "PLATEAU",
    "tube": "Unité", "bombe": "Unité", "bac": "BOITE",
}

# Abréviations déjà utilisées telles quelles dans certains fichiers sources (ex: le fichier
# MDC abrège systématiquement "barquette" en "BQT") — on uniformise vers le mot en entier
# (standardisation voulue), mais SANS marquer la cellule : ce n'est pas une incohérence,
# juste une autre façon d'écrire la même chose. Complétée le 2026-11-27 (fichier réel LOIRET,
# 'C'/'SACH'/'BTL'/'BID'/'BARQ'/'PCE' trouvés par centaines dans la colonne Unité de commande) :
# ces codes courts sont déjà des unités acceptées par la base (feuille "Unités" du fichier de
# référence métier), pas des fautes de frappe à signaler à chaque fois.
ABREVIATIONS_CONTENANT_RECONNUES = {
    "bqt": "barquette", "c": "carton", "sach": "sachet", "btl": "bouteille",
    "bid": "bidon", "barq": "barquette", "pce": "piece",
}


def abrege_deja_ecrit_resolu(unite_cmd_normalisee):
    """Si l'Unité de commande (déjà normalisée via motor.normalise_texte) est une abréviation
    reconnue (ex: 'c'), renvoie sa forme canonique ('CARTON') — même forme que renverrait
    motor.CONTENANT_ABREGE pour le mot trouvé dans le Conditionnement, pour comparer les deux
    même quand ils utilisent deux abréviations DIFFÉRENTES du même contenant (ex: 'c' et 'ct',
    tous deux 'carton' — demandé le 2026-11-30, voir catalogue_erreurs.md n°83/84). Renvoie None
    si l'unité de commande n'est pas une abréviation reconnue."""
    mot_plein = ABREVIATIONS_CONTENANT_RECONNUES.get(unite_cmd_normalisee)
    if not mot_plein:
        return None
    return motor.CONTENANT_ABREGE.get(mot_plein, mot_plein.upper())


# "SV" / "S/V" (sous-vide) apparaît comme mot inséré entre le récipient et sa quantité
# ('PIECE SV DE 7 KG') — on le retire avant toute analyse du Conditionnement, ce qui
# simplifie tous les motifs ci-dessous.
RE_SV = re.compile(r"\bS\s*/?\s*V\b", re.I)

# Qualificatifs de matière/texture parfois insérés entre le récipient et sa quantité
# ('CARTON DE 10 SACHETS KRAFT DE 1KG') et qui n'apportent aucune information de quantité —
# on les retire aussi avant toute analyse, comme pour "S/V".
RE_QUALIFICATIF_CONTENANT = re.compile(r"\bKRAFT\b", re.I)

# "- PRECO Nj" (délai de préavis de commande en jours, ex: '1x5kg - PRECO 5J') : annotation de
# délai de livraison, aucun rapport avec la quantité — mais SA SEULE PRÉSENCE cassait déjà tous
# les motifs propres de Conditionnement (ancrés en fin de chaîne avec `$`), forçant ~168 lignes
# du fichier LOIRET (sur ~1060) dans le repli en texte libre, moins fiable. Retiré ici, comme
# "SV"/"KRAFT" ci-dessus, avant toute analyse. Demandé le 2026-12-01 (catalogue n°99, en
# investigant les lignes 276/291/305/314... signalées par l'utilisatrice).
RE_PRECO = re.compile(r"\s*-\s*preco\s*\d+\s*j\.?\s*$", re.I)

# Référence de plage de cellules Excel collée par erreur au milieu du texte (ex: une personne
# a sélectionné "H33:H66" et l'a collée dans la cellule par inadvertance), ce qui casse
# complètement la lecture du Conditionnement — ex: 'CARTON DE 4 POCHES H33:H66DE 5 KG' au lieu
# de 'CARTON DE 4 POCHES DE 5 KG'. Pas de \b de fin : la plage colle parfois directement au mot
# suivant, sans espace.
RE_PLAGE_CELLULE_COLLEE = re.compile(r"\b[A-Z]{1,3}\d{1,7}\s*:\s*[A-Z]{1,3}\d{1,7}")


def formate_prix(valeur):
    """Arrondi "classique" à 2 décimales pour tout prix affiché dans un commentaire (ex: 0,5
    arrondit toujours vers le haut) — PAS le round() de Python, qui utilise l'arrondi au pair
    le plus proche ("banker's rounding", ex: round(0.225, 2) vaut 0.23 mais round(2.675, 2) vaut
    2.67 à cause de l'imprécision binaire de 2.675 en float). Passe par `str(valeur)` avant
    `Decimal` : c'est la représentation décimale la plus courte qui redonne exactement ce float
    (l'algorithme `repr` de Python), donc ce qu'une personne a réellement voulu dire, plutôt que
    la valeur binaire exacte (légèrement différente) que donnerait `Decimal(valeur)` direct.
    Renvoie une chaîne à exactement 2 décimales (ex: "2.50", jamais "2.5"). Demandé par
    l'utilisateur le 2026-11-10 : toute mention ou suggestion de prix dans un commentaire doit
    utiliser cet arrondi, jamais un nombre à plus de 2 décimales."""
    arrondi = Decimal(str(valeur)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return f"{arrondi:.2f}"


def nettoie_conditionnement(texte):
    if not isinstance(texte, str):
        return texte
    propre = RE_SV.sub("", texte)
    propre = RE_QUALIFICATIF_CONTENANT.sub("", propre)
    propre = RE_PRECO.sub("", propre)
    # Parenthèse finale purement informative (ex: '(15 TR)' pour 'tranches'), sans aucune
    # quantité reconnue dedans — on la retire : elle casse sinon la détection du motif propre,
    # qui doit se terminer exactement après la quantité (ex: 'POCHE SV DE 1KG (15 TR)'). Si la
    # parenthèse contient elle-même une quantité reconnue (ex: '(2,2L)'), on la laisse — elle
    # porte potentiellement une information utile ailleurs.
    m_parenthese = re.search(r"\s*\(([^()]*)\)\s*$", propre)
    if m_parenthese and not motor.RE_LIBRE.search(m_parenthese.group(1)):
        propre = propre[:m_parenthese.start()]
    propre = re.sub(r"\s{2,}", " ", propre).strip(" ,")
    return propre


def retire_plage_cellule_collee(conditionnement):
    """Repère une plage de cellules Excel ('H33:H66') collée par erreur dans le
    Conditionnement et la retire. Renvoie (texte_nettoyé, True) si une correction a été
    faite, sinon (texte_inchangé, False)."""
    if not isinstance(conditionnement, str) or not RE_PLAGE_CELLULE_COLLEE.search(conditionnement):
        return conditionnement, False
    nettoye = RE_PLAGE_CELLULE_COLLEE.sub(" ", conditionnement)
    nettoye = re.sub(r"\s{2,}", " ", nettoye).strip(" ,")
    return nettoye, True


# Formats absents du vocabulaire d'origine, fréquents dans les fichiers fruits/légumes/viande :
#   "CARTON DE 2 POCHES DE 4 KG" (récipient contenant N sous-récipients d'une quantité donnée)
#   "CARTON DE 3 X 2 KG"         (récipient puis multiplicateur "N x Qté")
RE_CONTENANT_IMBRIQUE = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+(?:de\s+)?(\d+)\s*({_MOTS_REGEX})s?\s+(?:de\s+)?"
    rf"([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)
RE_CONTENANT_PUIS_MULT = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+(?:de\s+)?(\d+)\s*x\s*([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)

# Même chose que RE_CONTENANT_PUIS_MULT, mais avec 'x' (pas 'de') AVANT le premier nombre, et
# un mot 'ST'/'SACHET(S)' collé juste après ce nombre ('CARTON X 5 ST X 1 KG' : un carton de 5
# sachets de 1 kg chacun, 5 kg au total) — 'st' n'est PAS ajouté au vocabulaire général des
# récipients (trop court, risque de faux positifs ailleurs) : il n'est reconnu qu'à cette
# position précise, entre le nombre de sous-unités et le second 'x'.
RE_CONTENANT_PUIS_MULT_SACHET = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+(?:de|x)\s+(\d+)\s*(?:st|sachets?)\.?\s*x\s*([\d,.]+)\s*({_UNITES_REGEX})\s*$",
    re.I)

# Même chose que RE_CONTENANT_PUIS_MULT_SACHET, mais généralisée à N'IMPORTE QUEL récipient
# déjà reconnu (pas seulement 'st'/'sachet') au niveau intermédiaire — ex: 'CT X 3 BQ X 2 KG'
# (un carton de 3 barquettes de 2 kg chacune, 6 kg au total). Le mot intermédiaire est capturé
# (contrairement au cas trivial PC ci-dessous) mais PAS vérifié ici contre l'Unité de commande :
# cette fonction ne renvoie que la quantité TOTALE (le récipient EXTÉRIEUR), la lecture
# "sous-niveau" (si jamais l'Unité de commande nommait le récipient intermédiaire plutôt que
# l'extérieur) n'est pas encore prise en charge, faute d'exemple réel l'exigeant à ce jour.
# Demandé le 2026-12-01 (catalogue n°98, fichier LOIRET ligne 261).
RE_CONTENANT_PUIS_MULT_SOUS_CONTENANT = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+(?:de|x)\s+(\d+)\s*(st|sachets?|{'|'.join(MOTS_CONTENANT)})s?\.?"
    rf"\s*x\s*([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)

# Même chose que RE_CONTENANT_PUIS_MULT, mais avec le mot 'PC' (abréviation de "pièce") collé
# entre le nombre de pièces et leur poids unitaire, SANS second 'x' ('CT X 160 PC 25 G' : un
# carton de 160 pièces de 25g chacune, 4 kg au total) — format très fréquent dans un fichier réel
# (LOIRET, 78 lignes), jusqu'ici non reconnu par aucun motif (ni RE_CONTENANT_PUIS_MULT, qui
# n'accepte pas le mot 'pc' à cette position, ni RE_CONTENANT_PUIS_MULT_SACHET, qui exige un
# second 'x'). Un 'env.'/'environ' final (approximation de calibre) est toléré et ignoré, comme
# pour les autres motifs ancrés en fin de chaîne. Demandé le 2026-11-30 (catalogue n°88).
RE_CONTENANT_PUIS_MULT_PC = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+(?:de|x)\s+(\d+)\s*pc\.?\s*([\d,.]+)\s*({_UNITES_REGEX})"
    rf"\s*(?:env(?:iron)?\.?)?\s*$", re.I)

# Triple imbrication du même format, UNIQUEMENT quand le niveau intermédiaire est un compte
# TRIVIAL (= 1, donc sans incidence sur la quantité totale) inséré entre le récipient extérieur
# et le "X N PC QTY" ('CT X 1 PL X 54 PC 12 G ENV.' : 1 carton, 1 plateau, 54 pièces de 12g —
# 0,648 kg au total). Le mot intermédiaire ('pl'/'plateau' ici) n'est volontairement PAS
# capturé/vérifié (seul le total importe pour confirmer le prix ; l'Unité de commande, déjà
# 'PLATEAU' dans l'unique cas réel observé, n'a pas besoin d'être retouchée) — n'importe quel mot
# alphabétique à cette position est accepté. Le "1" est OBLIGATOIRE (pas un nombre quelconque) :
# avec un vrai sous-compte (ex: 'CT X 2 BQ X 25 PC 50 G', 'CT X 4 ST X 50 PC 40 G'), le niveau
# intermédiaire est un VRAI récipient (barquette/sachet) et le prix peut correspondre à CE
# sous-niveau, pas au total multiplié — un N1 > 1 traité comme ici casserait ces cas (trouvé en
# validant : lignes 220/258 du même fichier, qui ont chacune leur propre lecture déjà correcte,
# cassées par une première version de ce motif qui acceptait n'importe quel N1). Avant ce motif,
# aucune règle ne reconnaissait ce format précis : le repli en texte libre
# (reconsidere_prix_inexplique) ignorait complètement le multiplicateur "1 PL X 54", ne retenant
# que le poids d'UNE pièce (12g) comme si c'était le total, et signalait à tort une incohérence
# de prix alors que le ratio confirme exactement 54 × 12g. Demandé le 2026-11-30 (catalogue
# n°94, fichier LOIRET ligne 195, seule occurrence connue de ce format précis).
RE_CONTENANT_TRIPLE_PUIS_MULT_PC = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+x\s+1\s+[A-Za-zÀ-ÿ]+\s+x\s+(\d+)\s*pc\.?\s*([\d,.]+)\s*"
    rf"({_UNITES_REGEX})\s*(?:env(?:iron)?\.?)?\s*$", re.I)

# Même format, mais avec un VRAI sous-compte au niveau intermédiaire (N1 > 1, pas seulement 1) —
# ex: 'CT X 2 BQ X 25 PC 50 G' (carton de 2 barquettes de 25 pièces de 50g chacune, 2,5 kg au
# total), 'CT X 4 ST X 50 PC 40 G' (carton de 4 sachets de 50 pièces de 40g chacune, 8 kg au
# total). Contrairement au cas trivial ci-dessus, le niveau intermédiaire EST ici un vrai
# récipient vendable à part (barquette/sachet) : le mot est donc capturé, pour permettre à la
# logique appelante de distinguer trois lectures possibles du même prix de commande — à la
# pièce individuelle, au sous-niveau (barquette/sachet), ou au récipient extérieur entier (voir
# le bloc consommateur de determine_base_et_quantite()). Demandé le 2026-12-01 (catalogue n°98,
# fichier LOIRET lignes 220/258 — jusqu'ici volontairement exclues de RE_CONTENANT_TRIPLE_PUIS_
# MULT_PC ci-dessus, en l'absence de cette prise en charge dédiée).
RE_CONTENANT_TRIPLE_PUIS_MULT_PC_SOUS_NIVEAU = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+x\s+(\d+)\s*(st|sachets?|{'|'.join(MOTS_CONTENANT)})s?\s+x\s+"
    rf"(\d+)\s*pc\.?\s*([\d,.]+)\s*({_UNITES_REGEX})\s*(?:env(?:iron)?\.?)?\s*$", re.I)

# Même chose que RE_CONTENANT_PUIS_MULT, mais dans l'ordre inverse — le poids D'UNE pièce
# d'abord, puis le nombre de pièces collé en 'x<N>' ('COLIS 30 G X144' : 144 pièces de 30 g
# chacune, pas 30 g au total) — observé dans les mêmes fichiers que le motif 'CONTENANT x<N>
# POIDS' ci-dessus (voir _MOT_QUALIFICATIF), juste avec le poids et le compte intervertis.
RE_CONTENANT_POIDS_PUIS_X = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+(?:de\s+)?([\d,.]+)\s*({_UNITES_REGEX})\s*x\s*(\d+)\s*$", re.I)

# Triple imbrication ("CARTON DE 8 PACKS DE 4 GOURDES DE 90 GR" : un carton de 8 packs,
# chaque pack contenant 4 gourdes de 90g) — la "pièce" vendue est le niveau INTERMÉDIAIRE (le
# pack), pas le carton entier ni la gourde individuelle ; voir piece_carton_candidats().
RE_CONTENANT_TRIPLE_IMBRIQUE = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+(?:de\s+)?(\d+)\s*({_MOTS_REGEX})s?\s+(?:de\s+)?(\d+)\s*"
    rf"({_MOTS_REGEX})s?\s+(?:de\s+)?([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)

# Unité de référence elle-même écrite comme "CONTENANT DE N" (ex: 'plateau de 60', 'caisse de
# 180') — observé dans Base IANOR AGAPE 16 (œufs), où ce texte est à la fois l'unité de
# référence ET le conditionnement, sans aucun poids. Contrairement à tous les motifs ci-dessus
# (qui s'appliquent au Conditionnement quand l'unité de référence est DÉJÀ 'PC'), celui-ci
# s'applique à l'unité de référence elle-même : N vient directement de ce texte (pas d'un ratio
# de prix à confirmer) et devient le nombre de pièces (colonne F), l'unité de référence étant
# alors précisée en 'PAQUET' (voir _traite_ligne_etendue_nucleo).
RE_CONTENANT_SEUL_SANS_POIDS = re.compile(rf"^\s*({_MOTS_REGEX})s?\s+de\s+(\d+)\s*$", re.I)

# "2 PIECES DE 2 KG" (= 4 kg au total) : aucun récipient n'est nommé, la ligne commence
# directement par "N PIECES DE Qté" — quand l'unité de référence est au kg/L, le nombre de
# pièces sert de multiplicateur du poids (contrairement à piece_carton_candidats(), qui
# s'applique quand l'unité de référence est déjà à la pièce).
RE_N_PIECES_DE_QTY = re.compile(
    rf"^\s*(\d+)\s*pi[eè]ces?\s+(?:de\s+)?([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)

# Conditionnement qui est JUSTE une quantité, sans récipient ni multiplicateur ('1,425KG',
# '1,5KG') — fréquent en charcuterie/traiteur. Sans ce motif, ces lignes ne passent par AUCUNE
# des vérifications ci-dessus (ni piece_carton_candidats, ni determine_base_et_quantite), donc
# un prix de référence resté identique au prix de commande (copié tel quel au lieu d'être
# divisé par le poids réel du conditionnement) n'était jamais recalculé ni signalé.
RE_QUANTITE_SEULE = re.compile(rf"^\s*([\d,.]+)\s*({_UNITES_REGEX})\s*$", re.I)

# Conditionnement qui est un nombre NU, sans la moindre unité ni le moindre mot de récipient
# (ex: '6,000', recopié tel quel de la source quand aucun code/mot n'a permis de l'interpréter
# — voir _unite_commande_ardeche dans pretraitement_a_formater.py) : un nombre différent de 1
# ici est un multiplicateur dont personne n'a vérifié s'il affecte déjà le prix — à distinguer
# de RE_QUANTITE_SEULE ci-dessus (qui, lui, a une unité). Demandé le 2026-11-09.
RE_NOMBRE_SEUL_SANS_UNITE = re.compile(r"^\s*(\d+(?:[.,]\d+)?)\s*$")

_extraire_quantite_original = motor.extraire_quantite


def extraire_quantite_etendue(texte):
    texte = nettoie_conditionnement(texte)
    if texte:
        m = RE_CONTENANT_IMBRIQUE.match(texte)
        if m:
            _mot_ext, n, _mot_int, qty, unite = m.groups()
            total = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
            return total, motor.base_depuis_unite(unite), True
        m = RE_CONTENANT_PUIS_MULT.match(texte)
        if m:
            _mot_ext, n, qty, unite = m.groups()
            total = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
            return total, motor.base_depuis_unite(unite), True
        m = RE_N_PIECES_DE_QTY.match(texte)
        if m:
            n, qty, unite = m.groups()
            total = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
            return total, motor.base_depuis_unite(unite), True
    return _extraire_quantite_original(texte)


motor.extraire_quantite = extraire_quantite_etendue


def extraire_quantite_designation_etendue(designation):
    """Comme motor.extraire_quantite_designation, mais tolère un multiplicateur collé juste
    après l'unité sans espace ('750GX8', '100Gx28'), fréquent dans la Désignation de
    l'article/fournisseur — motor.extraire_quantite_designation (avec RE_LIBRE, qui exige un
    \\b) ne voit alors rien du tout."""
    if not designation:
        return None, None
    m = RE_QUANTITE_DESIGNATION.search(str(designation))
    if m:
        qty, unite = m.groups()
        return motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], motor.base_depuis_unite(unite)
    return None, None


motor.extraire_quantite_designation = extraire_quantite_designation_etendue


def extraire_dernier_poids_designation(designation):
    """Comme extraire_quantite_designation_etendue, mais renvoie le DERNIER nombre+unité
    trouvé, pas le premier — utile quand la désignation détaille d'abord un poids PAR PIÈCE
    avant de donner le poids TOTAL du contenant entier (ex: 'GALETTES (100X15GR) 1.5 KG' :
    15GR est le poids d'une galette, 1.5KG est le poids total des 100 — c'est ce dernier qu'il
    faut retenir quand le ratio confirme que le prix est pour le contenant entier, pas pour une
    pièce)."""
    if not designation:
        return None, None
    trouvailles = RE_QUANTITE_DESIGNATION.findall(str(designation))
    if not trouvailles:
        return None, None
    qty, unite = trouvailles[-1]
    return motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], motor.base_depuis_unite(unite)

_mot_type_conditionnement_original = motor.mot_type_conditionnement


def mot_type_conditionnement_etendu(texte):
    """Comme mot_type_conditionnement, mais reconnaît aussi le récipient EXTÉRIEUR des
    formats imbriqué/multiplié ('CARTON DE 2 POCHES DE 4 KG' ou 'CARTON DE 3 X 2 KG' ->
    'CARTON'), et le format sans récipient 'N PIECES DE Qté' -> 'N PIECES'."""
    texte = nettoie_conditionnement(texte)
    if texte:
        for regex in (RE_CONTENANT_IMBRIQUE, RE_CONTENANT_PUIS_MULT):
            m = regex.match(texte)
            if m:
                mot_ext = m.group(1)
                return motor.CONTENANT_ABREGE.get(motor.normalise_texte(mot_ext), mot_ext.upper())
        m = RE_N_PIECES_DE_QTY.match(texte)
        if m:
            return f"{m.group(1)} PIECES"
    return _mot_type_conditionnement_original(texte)


motor.mot_type_conditionnement = mot_type_conditionnement_etendu

_recipient_conditionnement_original = motor.recipient_conditionnement


def recipient_conditionnement_etendu(texte):
    """Comme motor.recipient_conditionnement, mais ne force PAS 'LOT DE N' quand un nom de
    récipient est présent dans le conditionnement (ex: '4 BARQUETTES DE 500G' -> 'BARQUETTE',
    pas 'LOT DE 4') — l'original le faisait pour TOUT ce qui correspond à
    'N contenant DE qté unité', même quand ce "contenant" est un vrai nom (barquette, pot...),
    perdant l'information. 'LOT DE N' reste utilisé quand le mot est le générique 'pièce'
    (qui ne nomme rien de spécifique), ou quand aucun nom n'est trouvé du tout."""
    if not texte:
        return None
    texte_propre = nettoie_conditionnement(str(texte).strip())
    m = motor.RE_CONTENANT_MULTIPLIE.match(texte_propre)
    if m:
        n, mot, _qty, _unite = m.groups()
        if motor.normalise_texte(mot) == "piece":
            return f"LOT DE {int(n)}"
        return motor.CONTENANT_ABREGE.get(motor.normalise_texte(mot), mot.upper())
    return _recipient_conditionnement_original(texte_propre)


motor.recipient_conditionnement = recipient_conditionnement_etendu

# Alias d'unité de référence : certains fichiers utilisent "PC" là où le vocabulaire
# d'origine attend "unité"/"pièce". On substitue avant l'appel puis on restitue le texte
# d'origine dans les commentaires, pour ne pas modifier le fichier source partagé.
ALIAS_UNITE_REF = {"pc": "unité"}

# Mot de comptage final ('pièces', 'tranches', 'portions', 'biscuits'...) : jamais une liste
# fermée à maintenir (le mot varie selon le produit : tranches de pain, biscuits, galettes...),
# donc on accepte N'IMPORTE QUEL mot à cet endroit — SAUF une unité de poids/volume reconnue
# ('kg', 'g'...), qui doit rester traitée par les motifs dédiés au poids (RE_TYPE,
# RE_CONTENANT_MULTIPLIE...), jamais confondue avec un simple compte de pièces. Le 's?' couvre
# le pluriel ('litres', 'kilos'...) : sans lui, 'litres' passait le négatif (le \b échoue entre
# 'litre' et le 's' collé) et 'SEAU DE 5 LITRES' était pris à tort pour '5 pièces'.
_MOT_COMPTAGE_FINAL = rf"(?!(?:{_UNITES_REGEX})s?\b)[A-Za-zÀ-ÿ]+"

RE_CONTENANT_NX_M_PIECES = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+{_MOT_QUALIFICATIF}(?:de\s+)?(\d+)\s*x\s*(\d+)\s*{_MOT_COMPTAGE_FINAL}\s*$", re.I)

# Même format "N1 x N2 <mot de comptage>", mais SANS aucun récipient nommé devant (ex:
# '12x8portions', '6x1piece') — jusqu'ici non reconnu par piece_carton_candidats() (qui exige un
# mot de _MOTS_REGEX au tout début), ces lignes tombaient dans le repli générique du moteur
# partagé (motor.traite_ligne), qui forçait à tort l'unité de référence vers 'KG' via un poids
# par pièce lu dans la Désignation fournisseur — alors que le ratio Prix commande ÷ Prix
# référence confirmait déjà directement N1, N2, ou N1×N2 (la pièce reste la bonne unité). Les
# mots de récipient réels (ex: 'pot', 'sachet'...) restent exclus de ce motif générique : ils
# doivent continuer à passer par les motifs dédiés ci-dessus/ci-dessous, où le récipient devient
# l'Unité de commande — "piece"/"pièce" n'en fait PAS partie (voir _MOTS_CONTENANT_CANONIQUES/
# MOTS_CONTENANT, qui l'excluent déjà). Demandé le 2026-12-01 (catalogue n°99, fichier LOIRET
# lignes 273, 279-291 notamment).
_MOT_COMPTAGE_FINAL_SANS_CONTENANT = (
    rf"(?!(?:{_UNITES_REGEX})s?\b)(?!(?:{'|'.join(MOTS_CONTENANT)})s?\b)[A-Za-zÀ-ÿ]+")
# Le mot de comptage lui-même est capturé (3e groupe) depuis le 2026-12-01 (catalogue n°101) :
# distinguer "lot" (une taille cachée, voir RE_MULTIPLICATEUR_COLLE_DESIGNATION) des autres mots
# de comptage génériques (portions, tranches...), qui n'ont pas cette ambiguïté.
RE_PIECES_NX_M_SANS_CONTENANT = re.compile(
    rf"^\s*(\d+)\s*x\s*(\d+)\s*({_MOT_COMPTAGE_FINAL_SANS_CONTENANT})\s*$", re.I)

# Même format "N1 x N2 <récipient>", mais SANS aucun poids/volume donné (ex: '6x1barquette',
# '8x1sachet') — ici le récipient nommé EST un vrai récipient connu (pas un mot de comptage
# générique). Utile uniquement quand ce récipient est EXACTEMENT celui déjà écrit en Unité de
# référence (ex: D='BARQUETTE') : aucun poids n'étant donné, ni piece_carton_candidats() (qui
# exige D déjà 'PC'/'pièce'/'unité') ni determine_base_et_quantite() (qui exige un poids/volume
# en fin de motif) ne reconnaissaient ce format — il tombait dans le moteur partagé, qui forçait
# à tort D vers 'KG' via un poids par pièce lu dans la Désignation fournisseur. Demandé le
# 2026-12-01 (catalogue n°99 suite, fichier LOIRET lignes 294/312 : "6x1barquette"/"8x1sachet",
# D déjà 'BARQUETTE'/'SACHET', Unité de commande déjà 'BARQ'/'PCE', prix quasi identiques).
RE_CONTENANT_UNIQUE_SANS_POIDS = re.compile(
    rf"^\s*(\d+)\s*x\s*(\d+)\s*({'|'.join(MOTS_CONTENANT)})s?\s*$", re.I)

# "N1 LOTS x N2 PIECES" collé (ex: '12lotsx4pièces', sans le moindre espace entre le nombre et
# 'lots') : contrairement à "N x 1 LOT" (catalogue n°101, où la taille du lot est cachée dans la
# Désignation), ici les DEUX nombres sont déjà dans le Conditionnement lui-même — N1 et N2 sont
# directement exploitables comme candidats. Demandé le 2026-12-01 (catalogue n°102, fichier
# LOIRET ligne 422).
RE_LOT_X_PIECES = re.compile(rf"^\s*(\d+)\s*lots?\s*x\s*(\d+)\s*pi[eè]ces?\s*$", re.I)

# "COLIS DE 12 BARQUETTES", "COLIS DE 12 BOTTES" : récipient extérieur contenant N récipients
# nommés (pas littéralement "pièces"), sans aucun poids donné. Le récipient intérieur EST la
# pièce vendue (comme 'sachet' dans 'CARTON 14 SACHETS DE 350 GR'), le récipient extérieur est
# ce qui se commande.
RE_CONTENANT_PUIS_CONTENANT_SEUL = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+{_MOT_QUALIFICATIF}(?:de\s+)?(\d+)\s*({_MOTS_REGEX})s?\s*$", re.I)

# Plusieurs références dans une même cellule (une ligne par référence séparée par une
# virgule ou un retour à la ligne, ex: '43582, 4353, 43521, 43619' ou '813072 - Mexicaine\n
# 813064 -Provençale') — à séparer/vérifier par une personne, jamais deviné automatiquement.
RE_REFERENCES_MULTIPLES = re.compile(r"[,\n]")


def piece_carton_candidats(unite_ref, conditionnement):
    """Si l'unité de référence est déjà à la pièce ('PC'/'pièce'/'unité'), renvoie
    (candidats, mot_piece, poids_piece, base_unite) :
      'CARTON DE 6 PIECES DE 420 GR' -> ([6], 'piece', 0.42, 'kg')
      'CARTON 14 SACHETS DE 350 GR'  -> ([14], 'sachet', 0.35, 'kg') (le "sachet" EST la pièce)
      'CARTON 6 BOUTEILLES DE 75 CL' -> ([6], 'bouteille', 0.75, 'l')
      'CARTON DE 10 X 250 GR'        -> ([10], None, 0.25, 'kg')
      'CARTON DE 3 X 18 PIECES'      -> ([3, 18, 54], None, None, None) (pas de poids donné)
    'candidats' est la liste des nombres qui devraient correspondre au ratio Prix commande ÷
    Prix référence — le DERNIER est toujours le nombre total de pièces. 'mot_piece',
    'poids_piece' et 'base_unite' identifient ce qu'EST une pièce et son poids/volume, pour
    renseigner la colonne Poids à l'unité de référence quand c'est fiable. Renvoie None si
    aucun motif ne correspond."""
    if motor.normalise_texte(unite_ref) not in ("pc", "piece", "pièce", "unite", "unité"):
        return None
    if not conditionnement:
        return None
    m = RE_CONTENANT_TRIPLE_IMBRIQUE.match(conditionnement)
    if m:
        # "CARTON DE 8 PACKS DE 4 GOURDES DE 90 GR" : la "pièce" vendue est le pack
        # (niveau intermédiaire), pas la gourde individuelle ni le carton entier — le nombre
        # total de packs (N) est ce qui doit correspondre au ratio, et son poids est celui
        # de ses M gourdes de qty chacune. mot_ext (carton) et m_inner (nombre de gourdes par
        # pack) sont renvoyés en plus pour permettre, UNIQUEMENT dans ce cas précis confirmé
        # par le ratio, de préciser l'unité de référence/commande au lieu de 'PC' générique
        # (voir useful_stuff/Exemples unités et prix 6.xlsx, "CAS 3") — jamais pour les autres
        # motifs ci-dessous, où 'PC' générique reste correct (un seul niveau de contenant).
        mot_ext, n, mot_piece, m_inner, _mot_inner, qty, unite = m.groups()
        poids_piece = round(int(m_inner) * motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        return ([int(n)], motor.normalise_texte(mot_piece), poids_piece, motor.base_depuis_unite(unite),
                motor.normalise_texte(mot_ext), int(m_inner))
    m = RE_CONTENANT_IMBRIQUE.match(conditionnement)
    if m:
        mot_ext, n, mot_piece, qty, unite = m.groups()
        poids_piece = round(motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        # '1' est ajouté comme candidat valable (contenant entier vendu en un seul morceau,
        # ex: ratio = 1 malgré un conditionnement qui détaille N pièces de tel poids) — même
        # logique que RE_CONTENANT_PIECES_SEULEMENT plus bas. Le récipient EXTÉRIEUR (mot_ext,
        # ex: 'carton') n'est renvoyé en 5e position (comme pour RE_CONTENANT_TRIPLE_IMBRIQUE)
        # QUE si le récipient intérieur est RÉEL (ex: 'bouteille' dans 'CARTON 6 BOUTEILLES DE
        # 75 CL') : c'est alors lui l'unité de référence et le récipient extérieur l'unité de
        # commande (même logique CAS-3 que le triple niveau). Quand l'intérieur n'est que
        # 'piece'/'pièce' (compte générique, ex: 'CARTON 12 PIECES DE 500 GR'), mot_ext_imbrique
        # reste None comme avant : sinon la détection "vendu au poids total, pas à la pièce"
        # plus haut (qui exige justement 'not mot_ext_imbrique') ne s'appliquerait plus.
        mot_piece_norm = motor.normalise_texte(mot_piece)
        mot_ext_imbrique = motor.normalise_texte(mot_ext) if mot_piece_norm not in ("piece", "pièce") else None
        return ([1, int(n)], mot_piece_norm, poids_piece, motor.base_depuis_unite(unite),
                mot_ext_imbrique, None)
    m = RE_CONTENANT_PUIS_MULT.match(conditionnement)
    if m:
        mot_ext, n, qty, unite = m.groups()
        poids_piece = round(motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        # Le récipient nommé ('CARTON DE 8 X 250 GR') garde son nom en unité de commande —
        # "LOT DE N" est réservé aux formats SANS aucun nom de récipient ('100 x 10g').
        return [1, int(n)], motor.normalise_texte(mot_ext), poids_piece, motor.base_depuis_unite(unite), None, None
    # Même motif, mais avec le mot 'PC' collé entre le nombre et le poids unitaire ('CT X 160 PC
    # 25 G') — voir RE_CONTENANT_PUIS_MULT_PC (catalogue n°88).
    m = RE_CONTENANT_PUIS_MULT_PC.match(conditionnement)
    if m:
        mot_ext, n, qty, unite = m.groups()
        poids_piece = round(motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        return [1, int(n)], motor.normalise_texte(mot_ext), poids_piece, motor.base_depuis_unite(unite), None, None
    m = RE_CONTENANT_POIDS_PUIS_X.match(conditionnement)
    if m:
        mot_ext, qty, unite, n = m.groups()
        poids_piece = round(motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        return [1, int(n)], motor.normalise_texte(mot_ext), poids_piece, motor.base_depuis_unite(unite), None, None
    m = motor.RE_CONTENANT_MULTIPLIE.match(conditionnement)
    if m:
        n, mot_piece, qty, unite = m.groups()
        poids_piece = round(motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        return [int(n)], motor.normalise_texte(mot_piece), poids_piece, motor.base_depuis_unite(unite), None, None
    m = RE_CONTENANT_NX_M_PIECES.match(conditionnement)
    if m:
        mot_ext, n1, n2 = m.group(1), int(m.group(2)), int(m.group(3))
        return [n1, n2, n1 * n2], motor.normalise_texte(mot_ext), None, None, None, None
    m = RE_PIECES_NX_M_SANS_CONTENANT.match(conditionnement)
    if m:
        n1, n2 = int(m.group(1)), int(m.group(2))
        mot_comptage = motor.normalise_texte(m.group(3))
        # "lot" est gardé (pas réduit à None comme les autres mots de comptage génériques) : il
        # signale au consommateur (_traite_ligne_etendue_nucleo) qu'un "lot" est une taille
        # CACHÉE, pas une pièce atomique — voir RE_MULTIPLICATEUR_COLLE_DESIGNATION, catalogue
        # n°101.
        mot_piece_nx_m = mot_comptage if mot_comptage in ("lot", "lots") else None
        return [n1, n2, n1 * n2], mot_piece_nx_m, None, None, None, None
    # Même format "N1 x N2 <récipient CONNU>" (ex: '6x4pots'), mais avec l'Unité de référence
    # DÉJÀ à la pièce (D='PC', pas le récipient lui-même — voir RE_CONTENANT_UNIQUE_SANS_POIDS
    # plus haut pour ce cas-là) : le récipient devient mot_piece, comme pour tout autre format où
    # un récipient est nommé — même traitement que 'CARTON 14 SACHETS DE 350 GR' plus bas, juste
    # sans poids connu depuis le Conditionnement lui-même (poids_piece=None). Demandé le
    # 2026-12-01 (catalogue n°101, fichier LOIRET lignes 377/379/389/393 : "6x4pots"/"12x4pots",
    # D déjà 'PC', ratio = N1×N2 confirmé).
    m = RE_CONTENANT_UNIQUE_SANS_POIDS.match(conditionnement)
    if m:
        n1, n2, mot = int(m.group(1)), int(m.group(2)), m.group(3)
        return [n1, n2, n1 * n2], motor.normalise_texte(mot), None, None, None, None
    # "N1 LOTS x N2 PIECES" collé, les deux nombres déjà dans le Conditionnement (voir
    # RE_LOT_X_PIECES) : contrairement à "N x 1 LOT", la taille du lot (N2) n'a pas besoin
    # d'être cherchée dans la Désignation, elle est directement candidate. Demandé le
    # 2026-12-01 (catalogue n°102, fichier LOIRET ligne 422).
    m = RE_LOT_X_PIECES.match(conditionnement)
    if m:
        n1, n2 = int(m.group(1)), int(m.group(2))
        return [n1, n2, n1 * n2], None, None, None, None, None
    # Récipient extérieur contenant N récipients intérieurs NOMMÉS ('CARTON DE 12 PLAQUES',
    # 'COLIS DE 12 BARQUETTES') : vérifié AVANT RE_CONTENANT_PIECES_SEULEMENT ci-dessous,
    # devenu généraliste (n'importe quel mot de comptage final) — sinon ce motif plus
    # spécifique (récipient intérieur réellement nommé) ne serait jamais atteint.
    m = RE_CONTENANT_PUIS_CONTENANT_SEUL.match(conditionnement)
    if (m and motor.normalise_texte(m.group(1)) != motor.normalise_texte(m.group(3))
            and motor.normalise_texte(m.group(3)) not in ("piece", "pièce")):
        mot_ext, n, mot_int = m.group(1), int(m.group(2)), m.group(3)
        # Même logique que RE_CONTENANT_PIECES_SEULEMENT (1 = contenant entier vendu en un
        # seul morceau, n = pièces séparées), mais avec un récipient intérieur nommé (pas
        # juste "pièces") : il devient l'unité de référence si confirmé, le récipient
        # extérieur reste l'unité de commande (imbrication à UN SEUL niveau, pas de poids
        # connu). 'n' (pièces intérieures par récipient extérieur, ex: 12 plaques par carton)
        # N'EST PAS un nombre de sous-pièces internes au récipient intérieur lui-même (ici,
        # une plaque n'est composée d'aucune sous-pièce) — le dernier élément du tuple reste
        # donc None, pas 'n' : le réutiliser ferait croire à tort à un troisième niveau
        # d'imbrication (nb_pieces_internes), ce qui ferait choisir 'PAQUET' au lieu de 'PC'
        # pour l'unité de référence, et remplirait la colonne F avec une valeur qui ne décrit
        # pas ce qu'elle est censée décrire (pièces par UNITÉ DE RÉFÉRENCE, pas par récipient
        # extérieur).
        return ([1, n], motor.normalise_texte(mot_int), None, None,
                motor.normalise_texte(mot_ext), None)
    # Récipient nommé contenant SEULEMENT un nombre de pièces, sans poids ('CAGEOT DE 30
    # PIECES', 'SAC DE 100 BISCUITS') : le poids réel est inconnu (souvent variable), mais le
    # nombre de pièces suffit à vérifier le ratio — pas besoin de deviner un poids via la
    # désignation pour expliquer le prix (ce qui donnerait un résultat en €/kg non pertinent
    # ici).
    m = RE_CONTENANT_PIECES_SEULEMENT.match(conditionnement)
    if m:
        mot_ext, n = m.group(1), int(m.group(2))
        # Deux lectures possibles, selon ce que confirme le ratio : soit N exemplaires séparés
        # (ratio = N, ex: 'CAGEOT DE 30 PIECES' d'œufs vendus à l'unité), soit UN SEUL
        # contenant divisé en N parts (ratio = 1, ex: 'PLAQUE DE 30 PIECES' = un gâteau coupé
        # en 30 parts, vendu entier) — le 1 est ajouté comme candidat valable lui aussi.
        return [1, n], motor.normalise_texte(mot_ext), None, None, None, None
    m = RE_LOT_PIECES_SEULEMENT.match(conditionnement)
    if m:
        # "LOT DE 4 PIECES" : aucun récipient nommé, juste un comptage — le marqueur 'lot'
        # n'est PAS un contenant (volontairement absent de CONTENANT_ABREGE) : les chemins qui
        # décident de l'unité de commande doivent le traiter comme équivalent à "pas de mot_piece
        # du tout", pour que 'LOT DE N' soit proposé normalement.
        return [1, int(m.group(1))], "lot", None, None, None, None
    # Multiplicateur SANS récipient nommé ('100 x 10g', '4 x 125g') : quand l'unité de
    # référence est déjà à la pièce, c'est N qui doit correspondre au ratio (comparaison par
    # pièce), PAS un total en kg/L à recalculer — contrairement à determine_base_et_quantite(),
    # qui suppose au contraire que l'unité de référence devrait être en kg/L.
    m = motor.RE_TRIPLE.match(conditionnement)
    if m:
        n1, n2, qty, unite = m.groups()
        poids_piece = round(motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        n1, n2 = int(n1), int(n2)
        return [n1, n2, n1 * n2], None, poids_piece, motor.base_depuis_unite(unite), None, None
    m = motor.RE_DOUBLE.match(conditionnement)
    if m:
        n, qty, unite = m.groups()
        poids_piece = round(motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()], 3)
        return [int(n)], None, poids_piece, motor.base_depuis_unite(unite), None, None
    return None


def determine_base_et_quantite(conditionnement):
    """Cherche, dans le conditionnement, un récipient de quantité TOTALE connue, via un motif
    PROPREMENT reconnu (pas une recherche floue en texte libre) :
      'Seau de 5L'                 -> ('l', 5.0, 'seau')
      'Sachet 500g'                -> ('kg', 0.5, 'sachet')
      '6 x 1L'                     -> ('l', 6.0, None)          (pas de récipient nommé)
      'CARTON DE 2 POCHES DE 4 KG' -> ('kg', 8.0, 'carton')
      'CARTON DE 3 X 2 KG'         -> ('kg', 6.0, 'carton')
    Renvoie None si aucun motif propre ne correspond (ex: 'SAC KRAFT DE 5 KG', où le mot en
    trop 'KRAFT' casse tous ces motifs — ce cas reste géré par la recherche floue, moins
    fiable, dans reconsidere_prix_inexplique)."""
    if not conditionnement:
        return None
    # "pièce" n'est PAS un récipient : "2 PIECES DE 2 KG" ne veut pas dire "un récipient
    # nommé PIECE contenant 2 kg" (ce qui donnerait, à tort, une unité de commande 'PIECE' au
    # singulier) mais bien "2 pièces, 2 kg au total" — ce format reste géré plus loin par
    # motor.traite_ligne (via mot_type_conditionnement_etendu, qui renvoie '2 PIECES').
    m = RE_CONTENANT_IMBRIQUE.match(conditionnement)
    if m and motor.normalise_texte(m.group(1)) != "piece":
        mot_ext, n, _mot_int, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = RE_CONTENANT_PUIS_MULT.match(conditionnement)
    if m and motor.normalise_texte(m.group(1)) != "piece":
        mot_ext, n, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = RE_CONTENANT_PUIS_MULT_SACHET.match(conditionnement)
    if m:
        mot_ext, n, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = RE_CONTENANT_PUIS_MULT_SOUS_CONTENANT.match(conditionnement)
    if m:
        mot_ext, n, _mot_int, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = RE_CONTENANT_PUIS_MULT_PC.match(conditionnement)
    if m:
        mot_ext, n, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = RE_CONTENANT_TRIPLE_PUIS_MULT_PC.match(conditionnement)
    if m:
        mot_ext, n2, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n2)
        # 'mot' renvoyé à None (pas mot_ext) : le niveau intermédiaire (déjà nommé dans l'Unité
        # de commande, ex: 'PLATEAU') est le bon niveau à commander, PAS le récipient EXTÉRIEUR
        # ('ct'/CARTON) — renvoyer mot_ext ferait renommer l'Unité de commande vers CARTON par
        # la logique générique plus bas, alors qu'elle est déjà correcte.
        return motor.base_depuis_unite(unite), quantite, None
    m = RE_CONTENANT_TRIPLE_PUIS_MULT_PC_SOUS_NIVEAU.match(conditionnement)
    if m:
        mot_ext, n1, _mot_int, n2, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n2) * int(n1)
        # 'mot' renvoyé ICI (contrairement au cas trivial ci-dessus) : le récipient extérieur
        # reste une lecture valable du prix de commande (le total), à départager plus bas du
        # sous-niveau/de la pièce individuelle via le mot intermédiaire capturé (voir le bloc
        # consommateur de cette fonction, catalogue n°98).
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = motor.RE_CONTENANT_MULTIPLIE.match(conditionnement)
    if m and motor.normalise_texte(m.group(2)) != "piece":
        n, mot_ext, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = motor.RE_TYPE.match(conditionnement)
    if m:
        mot_ext, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()]
        return motor.base_depuis_unite(unite), quantite, motor.normalise_texte(mot_ext)
    m = motor.RE_DOUBLE.match(conditionnement)
    if m:
        n, qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()] * int(n)
        return motor.base_depuis_unite(unite), quantite, None
    m = RE_QUANTITE_SEULE.match(conditionnement)
    if m:
        qty, unite = m.groups()
        quantite = motor._nombre(qty) * motor.FACTEUR_VERS_KG_OU_L[unite.lower()]
        return motor.base_depuis_unite(unite), quantite, None
    return None


_MOTS_CONTENANT_CANONIQUES = [
    "sac", "seau", "brique", "barquette", "bq", "bidon", "outre", "colis", "pot", "sachet",
    "carton", "ct", "poche", "cageot", "boite", "boîte", "filet", "bouteille", "caisse", "plaque",
    "plateau", "clayette", "bac", "coffret", "plaquette", "paquet", "etui", "étui", "bombe",
    "bocal", "flacon", "tube", "bib",
    "piece",
]
_MOTS_CONTENANT_CONNUS = set(MOTS_CONTENANT) | {"piece", "pièce"}


def mot_contenant_dans_conditionnement(conditionnement):
    """Cherche, par limite de mot (pas une sous-chaîne), le premier mot de récipient connu
    explicitement nommé dans le Conditionnement — ex: 'COLIS DE 60 PIECES' -> 'colis' (le mot
    le plus à gauche dans le texte l'emporte quand plusieurs sont présents, le reste n'étant
    souvent qu'un qualificatif de matière). 'piece'/'pièce' est volontairement exclu : dans '60
    PIECES', ce n'est pas un récipient mais un simple compte. Renvoie None si aucun mot net ne
    ressort."""
    if not conditionnement:
        return None
    texte = motor.normalise_texte(conditionnement)
    meilleure_position, meilleur_mot = None, None
    for mot in _MOTS_CONTENANT_CANONIQUES:
        if mot == "piece":
            continue
        m = re.search(rf"\b{re.escape(mot)}s?\b", texte)
        if m and (meilleure_position is None or m.start() < meilleure_position):
            meilleure_position, meilleur_mot = m.start(), mot
    return meilleur_mot


def _distance_un(a, b):
    """Vrai si a et b sont à une lettre près l'un de l'autre (insertion, suppression ou
    substitution d'une seule lettre) — suffisant pour repérer une faute de frappe simple."""
    if a == b:
        return True
    if abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(1 for x, y in zip(a, b) if x != y) <= 1
    long, court = (a, b) if len(a) > len(b) else (b, a)
    i = j = diff = 0
    while i < len(long) and j < len(court):
        if long[i] == court[j]:
            i += 1
            j += 1
        else:
            i += 1
            diff += 1
            if diff > 1:
                return False
    return True


def corrige_faute_frappe_contenant(conditionnement):
    """Repère un mot du Conditionnement qui ne correspond à AUCUN mot de contenant connu mais
    qui est à une seule lettre près d'un mot connu (lettre manquante/en trop/substituée) — ex:
    'BARQUETE' (un seul T) au lieu de 'BARQUETTE'. Renvoie (texte_corrigé, (mot_original,
    mot_corrigé)) si une correction a été trouvée, sinon (texte, None). N'est appelé qu'en
    dernier recours, quand l'analyse normale (motifs propres) a déjà échoué."""
    if not conditionnement:
        return conditionnement, None
    for mot in re.findall(r"[A-ZÀ-Ÿ]{4,}", conditionnement.upper()):
        mot_normalise = motor.normalise_texte(mot)
        # Pluriel simple ('PIECES' -> 'piece') : ce n'est pas une faute de frappe, donc on
        # vérifie le mot SANS son éventuel 's' final avant de chercher une faute de frappe.
        mot_singulier = mot_normalise[:-1] if (mot_normalise.endswith("s")
                                                and len(mot_normalise) > 4) else mot_normalise
        if mot_normalise in _MOTS_CONTENANT_CONNUS or mot_singulier in _MOTS_CONTENANT_CONNUS:
            continue
        for canonique in _MOTS_CONTENANT_CANONIQUES:
            if _distance_un(mot_singulier, canonique):
                corrige = re.sub(rf"\b{re.escape(mot)}\b", canonique.upper(), conditionnement,
                                  count=1, flags=re.I)
                return corrige, (mot, canonique.upper())
    return conditionnement, None


RE_FORMAT_BOITE = re.compile(r"\bboi?tes?\s*(\d+)\s*/\s*(\d+)\b", re.I)

# Forme abrégée du même format, écrite directement comme Unité de référence/de commande
# ('B5/1', 'B3/1'...) plutôt qu'avec le mot complet 'BOITE' — voir RE_FORMAT_BOITE_ABREGE dans
# first_scripts/first_attempt_v2_prototype.py (copie, même raison que les autres doublons de
# motifs dans ce fichier : les deux moteurs ne peuvent jamais être importés ensemble).
RE_FORMAT_BOITE_ABREGE = re.compile(r"^b\s*(\d+)\s*/\s*(\d+)$", re.I)

# "Boîte A<N>" (ex: 'boîte A10') : codification historique de conserverie, équivalente à un
# format 'N/M' normalisé — seule l'équivalence confirmée avec l'utilisatrice le 2026-12-01 est
# incluse (catalogue n°105, fichier LOIRET lignes 443/444 : Conditionnement 'boîte A10', Unité
# de référence/de commande déjà 'B3/1' des deux côtés). À compléter si d'autres codes 'A<N>'
# sont confirmés plus tard — ne pas deviner les autres correspondances.
RE_FORMAT_BOITE_A = re.compile(r"\bboi?tes?\s*a\s*(\d+)\b", re.I)
EQUIVALENCES_BOITE_A = {"10": "3/1"}


def _format_boite_depuis_texte(texte):
    """Cherche un format de boîte normalisé ('N/M') dans un texte libre — soit écrit tel quel
    ('boîte 5/1'), soit via un code 'A<N>' équivalent connu ('boîte A10' -> '3/1'). Renvoie la
    chaîne 'N/M' ou None."""
    texte_norm = motor.normalise_texte(texte)
    m = RE_FORMAT_BOITE.search(texte_norm)
    if m:
        return f"{m.group(1)}/{m.group(2)}"
    m_a = RE_FORMAT_BOITE_A.search(texte_norm)
    if m_a:
        return EQUIVALENCES_BOITE_A.get(m_a.group(1))
    return None


def reconsidere_format_boite(resultat, conditionnement, unite_cmd):
    """Les formats de boîte de conserve normalisés ('BOITE 5/1', 'BOITE 3/1', 'BOITE 4/4'...)
    sont des unités à part entière reconnues par la base (feuille 'Unités' du fichier de
    référence métier), distinctes d'une 'BOITE' générique. Quand le conditionnement précise ce
    format (ou un code 'A<N>' équivalent, ex: 'boîte A10' = '3/1') mais que l'unité de commande
    (actuelle, ou déjà proposée par les règles précédentes) ne retient que 'BOITE' nue, on
    récupère le format."""
    if not conditionnement:
        return
    format_boite = _format_boite_depuis_texte(conditionnement)
    if not format_boite:
        return
    valeur_actuelle = resultat.nouveau_l if resultat.nouveau_l is not None else unite_cmd
    if not valeur_actuelle or motor.normalise_texte(valeur_actuelle) != "boite":
        return  # déjà précisé, ou pas une 'BOITE' du tout : rien à faire
    resultat.nouveau_l = f"BOITE {format_boite}"
    resultat.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
    resultat.commentaire_l = (
        f"Unité de commande précisée en 'BOITE {format_boite}' : le conditionnement "
        f"('{conditionnement}') indique ce format normalisé de boîte, une unité à part "
        "entière distincte de 'BOITE' générique.")


def reconsidere_poids_piece_existant(resultat, poids_ref, unite_ref, conditionnement,
                                      designation, desig_fourn):
    """'Poids à l'unité de référence' (E) n'est rempli AUTOMATIQUEMENT que quand il est vide —
    s'il contient déjà une valeur, le moteur partagé part du principe qu'elle est bonne et ne
    la recalcule ni ne la vérifie JAMAIS (motor.Resultat.nouveau_e = 'GARDER' dans ce cas). Si
    le conditionnement (ou, à défaut, la désignation) permet de déduire indépendamment un poids
    par pièce différent, on le signale — jamais modifié automatiquement, comme pour tout
    prix/poids : une personne valide toujours elle-même."""
    if not poids_ref:
        return
    d_final = resultat.nouveau_d if resultat.nouveau_d is not None else unite_ref
    base_d = motor.normalise_texte(d_final) if d_final else None
    if not base_d or base_d in ("kg", "l", "litre"):
        return  # ce poids ne concerne que les unités comptées (PC ou un récipient nommé),
        # jamais une unité déjà au poids/volume
    try:
        poids_ref_num = float(str(poids_ref).replace(",", "."))
    except (TypeError, ValueError):
        return
    if poids_ref_num <= 0:
        return

    poids_detecte, source = None, None
    if base_d == "pc":
        resultat_pieces = piece_carton_candidats(unite_ref, conditionnement)
        if resultat_pieces and resultat_pieces[2] and resultat_pieces[3] == "kg":
            poids_detecte = resultat_pieces[2]
            source = f"le conditionnement ('{conditionnement}')"
    if poids_detecte is None:
        # Format simple 'PIECE DE 2KG' ou 'BARQUETTE DE 300G' (un seul niveau, pas de
        # décompte) : passe par determine_base_et_quantite(), pas piece_carton_candidats()
        # (qui ne reconnaît pas ce motif sans compte, et exige de toute façon que l'unité de
        # référence soit déjà 'PC'). Le mot retenu doit correspondre à l'unité de référence
        # elle-même — 'piece'/'pièce' quand D='PC', ou le même récipient que D (ex:
        # 'barquette' quand D='Barquette') — sinon la quantité trouvée est le poids du
        # contenant ENTIER (ex: un autre récipient imbriqué), pas celui d'UNE unité de
        # référence, et ce serait une mauvaise comparaison.
        info = determine_base_et_quantite(nettoie_conditionnement(conditionnement))
        if info and info[0] == "kg" and info[2]:
            mot_norm = motor.normalise_texte(info[2])
            # Si D='PC' vient d'une unité de référence d'origine qui nommait elle-même un
            # récipient (ex: 'Barquette' collapsé en 'PC' par le ratio≈1 du moteur partagé —
            # voir first_attempt_v2_prototype.py), le mot d'origine reste valide pour la
            # comparaison, pas seulement 'piece'/'pièce' générique.
            mots_valides = ({"piece", "pièce", motor.normalise_texte(unite_ref)} if base_d == "pc"
                             else {base_d})
            if mot_norm in mots_valides:
                poids_detecte = info[1]
                source = f"le conditionnement ('{conditionnement}')"
    if poids_detecte is None and base_d == "pc":
        for texte, nom_source in ((designation, "la désignation de l'article"),
                                   (desig_fourn, "la désignation fournisseur")):
            if not texte or RE_QUANTITE_APPROXIMATIVE.search(texte) or re.search(r"calibr", texte, re.I):
                # Poids calibré/variable (ex: 'calibrés 53/63g') : plusieurs valeurs valables
                # selon le calibre réellement livré, pas UN poids précis à comparer — le
                # premier nombre trouvé par le regex ('63g') ne serait qu'une des bornes,
                # pas forcément "la bonne", une fausse alerte de précision.
                continue
            poids, base = extraire_quantite_designation_etendue(texte)
            if poids and base == "kg":
                poids_detecte = poids
                source = f"{nom_source} ('{texte}')"
                break
    if poids_detecte is None or poids_detecte <= 0:
        return
    if abs(poids_ref_num - poids_detecte) <= motor.TOLERANCE_RATIO * poids_detecte:
        return  # cohérent, rien à signaler

    resultat.couleur_e = motor.COULEUR_RATIO_SUSPECT
    resultat.commentaire_e = (
        f"Il y a déjà un poids écrit ici ({poids_ref_num} kg), mais {source} donne plutôt "
        f"à penser que le poids d'une pièce est de {round(poids_detecte, 4)} kg — à vérifier, "
        "rien n'est changé automatiquement.")


RE_N_PIECES_UNITE_CMD = re.compile(r"^(\d+)\s*pi[eè]ces?$", re.I)


def reconsidere_lot_pieces_brutes(resultat, unite_cmd):
    """Quand l'unité de commande finalement proposée n'est qu'un décompte brut recopié du
    conditionnement (ex: '2 PIECES', sans aucun récipient nommé — cf. '2 PIECES DE 2 KG') : ce
    n'est pas une vraie unité, juste le texte du conditionnement répété. On la fait passer par
    le même traitement que 'LOT DE N' (voir RE_LOT_DE_N_UNITE_CMD dans audite_fournisseur) en
    la réécrivant dans ce format, pour que l'unité de commande finale devienne 'LOT' et que le
    nombre reste visible dans le Conditionnement."""
    valeur = resultat.nouveau_l
    if not isinstance(valeur, str):
        return
    m = RE_N_PIECES_UNITE_CMD.match(valeur.strip())
    if not m:
        return
    if motor.normalise_texte(unite_cmd) == "lot":
        # Déjà 'LOT' tel quel à l'origine : ce serait déjà la forme finale normale, rien à
        # signaler.
        resultat.nouveau_l = None
        resultat.couleur_l = None
        resultat.commentaire_l = None
        return
    resultat.nouveau_l = f"LOT DE {m.group(1)}"
    resultat.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
    resultat.commentaire_l = (
        f"Unité de commande '{valeur}' n'est qu'un décompte recopié du conditionnement, pas "
        "une vraie unité — regroupée sous 'LOT' (le nombre reste visible dans le "
        "Conditionnement).")


RE_NOMBRE_PIECES_LIBRE = re.compile(rf"(\d+)\s*(?:(?:{_MOTS_REGEX})s?|u\.?|unit[eé]s?)\b", re.I)


def reconsidere_contenant_texte_libre(resultat, unite_ref, unite_cmd, conditionnement,
                                       prix_ref, prix_cmd):
    """Dernier recours, quand aucun motif propre (piece_carton_candidats /
    determine_base_et_quantite) n'a permis de décider l'unité de commande — le conditionnement
    a une forme trop irrégulière pour être compris d'un bloc (ex: 'COLIS BOIS 5 KG 14 PIECES' :
    poids ET nombre de pièces mélangés sans connecteur, le mot qualificatif 'BOIS' cassant le
    motif strict). On cherche quand même le premier mot de récipient nommé dans le texte, et on
    vérifie si le ratio Prix commande ÷ Prix référence correspond À UN DES NOMBRES présents
    (poids si l'unité de référence finit en kg/L, nombre de pièces si elle est à la pièce) :
    si oui, ce mot devient l'unité de commande (son remplacement officiel s'il n'est pas
    reconnu par la base).

    `resultat.couleur_l is not None` fait aussi partie du garde-fou (pas seulement
    `nouveau_l is not None`) : une règle plus précoce a pu déjà poser une simple QUESTION de
    vérification sur L sans proposer de nouvelle valeur (ex: 'CARTON DE 4 X 2,5 KG' avec Unité
    de commande 'SACH' — voir plus haut dans _traite_ligne_etendue_nucleo) — ce dernier recours,
    plus générique, écraserait sinon cette question déjà posée avec sa propre lecture, moins
    précise. Corrigé le 2026-11-30.

    `getattr(resultat, "ratio_pc_deja_confirme", False)` couvre un 3e cas, découvert le
    2026-11-30 (catalogue n°92) : le ratio a déjà confirmé que l'Unité de commande est cohérente
    (format "CT X N PC QTY", voir plus haut) SANS qu'aucune couleur/valeur ne soit posée (rien à
    signaler, l'Unité de référence reste KG/L) — un `Resultat()` qui reste "vide" dans ce cas
    précis ne suffit pas à bloquer ce dernier recours, qui peut retomber sur la MÊME quantité
    (ex: '1.12' dans 'ct x 8 pc 1.12 kg') via sa propre recherche libre et écraser l'Unité de
    commande avec une conclusion redondante, moins précise."""
    if (resultat.nouveau_l is not None or resultat.couleur_l is not None
            or getattr(resultat, "ratio_pc_deja_confirme", False)
            or not conditionnement or not prix_ref or not prix_cmd):
        return
    mot = mot_contenant_dans_conditionnement(conditionnement)
    if not mot:
        return
    d_final = resultat.nouveau_d if resultat.nouveau_d is not None else unite_ref
    base_d = motor.normalise_texte(d_final) if d_final else None
    ratio = prix_cmd / prix_ref
    confirme = False
    if base_d in ("kg", "l", "litre"):
        for qty_str, unite_str in motor.RE_LIBRE.findall(conditionnement):
            if motor.base_depuis_unite(unite_str) != ("kg" if base_d == "kg" else "l"):
                continue
            try:
                valeur = motor._nombre(qty_str)
            except (KeyError, ValueError):
                continue
            # valeur == 1 exclue : un ratio de 1 confirmé par un nombre de 1 ne révèle rien
            # (prix de commande déjà égal au prix de référence, récipient d'une seule unité —
            # ex: 'BRIQUE DE 1L' avec Prix cmd = Prix réf) — proposer quand même le mot de
            # récipient ici serait une fausse incohérence, pas une vraie confirmation. Demandé
            # le 2026-11-09 (vu sur "Lait fermenté ... brique 1 lt").
            if valeur > 1 and abs(ratio - valeur) <= motor.TOLERANCE_RATIO * valeur:
                confirme = True
                break
    elif base_d == "pc":
        # Le mot de comptage n'est pas toujours 'pièces' littéralement — '6 BOTTES', '8U'
        # (unités), 'X20 U' sont tout aussi valables.
        for n_str in RE_NOMBRE_PIECES_LIBRE.findall(conditionnement):
            valeur = int(n_str)
            if valeur > 1 and abs(ratio - valeur) <= motor.TOLERANCE_RATIO * valeur:
                confirme = True
                break
    if not confirme:
        return
    l_novo = motor.CONTENANT_ABREGE.get(mot, mot.upper())
    if motor.normalise_texte(l_novo) == motor.normalise_texte(unite_cmd):
        return
    resultat.nouveau_l = l_novo
    resultat.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
    resultat.commentaire_l = (
        f"Unité de commande précisée en '{l_novo}' : le ratio Prix commande ÷ Prix référence "
        f"({prix_cmd} ÷ {prix_ref} = {round(ratio, 3)}) correspond à un nombre présent dans le "
        f"conditionnement ('{conditionnement}'), même si son écriture inhabituelle (mot "
        "qualificatif, poids et nombre de pièces mélangés...) empêche de le reconnaître comme "
        "un motif strict.")


def reconsidere_deja_bonne_unite_officielle(resultat, conditionnement, unite_cmd):
    """Exception au principe 'cette version ignore les unités permises par la base' : si
    l'unité de commande DÉJÀ écrite correspond exactement à l'équivalent officiel attendu par
    la base pour le mot trouvé dans le conditionnement (ex: conditionnement parle de 'colis',
    mais la case dit déjà 'CARTON' — qui EST le remplacement officiel de 'colis'), il n'y a
    rien à signaler : c'est précisément le résultat recherché. On annule toute proposition de
    changement dans ce cas précis, pour ne pas suggérer à tort de remplacer 'CARTON' par
    'COLIS' alors que 'CARTON' était déjà le bon choix."""
    if resultat.nouveau_l is None or not conditionnement:
        return
    mot = mot_contenant_dans_conditionnement(conditionnement)
    if not mot:
        return
    equivalent_officiel = EQUIVALENTS_OFFICIELS_BASE.get(mot)
    if not equivalent_officiel:
        return  # mot déjà accepté tel quel par la base, rien de spécial à vérifier ici
    if motor.normalise_texte(equivalent_officiel) == motor.normalise_texte(unite_cmd):
        resultat.nouveau_l = None
        resultat.couleur_l = None
        resultat.commentaire_l = None


def reconsidere_nombre_sans_unite(resultat, conditionnement):
    """Conditionnement laissé comme un nombre nu, sans la moindre unité ni le moindre mot de
    récipient (ex: '6,000', recopié tel quel de la source faute d'avoir pu l'interpréter — voir
    _unite_commande_ardeche dans pretraitement_a_formater.py) : signale explicitement le nombre
    lui-même, plutôt que de compter sur la seule incohérence, plus vague, de l'unité de
    référence/commande pour alerter indirectement — un nombre différent de 1 ici peut être un
    multiplicateur du prix que personne n'a vérifié. N'écrase pas un signalement déjà posé sur
    le Conditionnement par une autre règle. Demandé le 2026-11-09."""
    if getattr(resultat, "flag_conditionnement", None) or not conditionnement:
        return
    m = RE_NOMBRE_SEUL_SANS_UNITE.match(conditionnement)
    if not m:
        return
    valeur = motor._nombre(m.group(1))
    if not valeur or abs(valeur - 1) <= 0.01:
        return
    valeur_affichee = int(valeur) if valeur == int(valeur) else round(valeur, 3)
    resultat.flag_conditionnement = (
        motor.COULEUR_A_VERIFIER,
        f"Le conditionnement indique seulement un nombre ({valeur_affichee}), sans unité ni "
        "récipient reconnu — ce nombre peut être un multiplicateur du prix qui n'a pas été pris "
        "en compte ; vérifier à la main si le prix de commande/référence en tient déjà compte "
        "avant de valider.")


def traite_ligne_etendue(unite_ref, poids_ref, designation, conditionnement, unite_cmd,
                          prix_ref, prix_cmd, desig_fourn=None):
    """Délègue à _traite_ligne_etendue_nucleo. La correction d'une éventuelle faute de frappe
    sur un mot de contenant est faite en amont, directement sur la cellule Conditionnement
    (voir audite_fournisseur) — ce que cette fonction reçoit est donc déjà la version
    corrigée."""
    resultat = _traite_ligne_etendue_nucleo(unite_ref, poids_ref, designation, conditionnement,
                                             unite_cmd, prix_ref, prix_cmd, desig_fourn)
    reconsidere_format_boite(resultat, conditionnement, unite_cmd)
    reconsidere_lot_pieces_brutes(resultat, unite_cmd)
    reconsidere_poids_piece_existant(resultat, poids_ref, unite_ref, conditionnement,
                                      designation, desig_fourn)
    reconsidere_contenant_texte_libre(resultat, unite_ref, unite_cmd, conditionnement,
                                       prix_ref, prix_cmd)
    reconsidere_deja_bonne_unite_officielle(resultat, conditionnement, unite_cmd)
    reconsidere_nombre_sans_unite(resultat, conditionnement)

    # "Même unité" accepte aussi deux ÉCRITURES différentes de la catégorie "vente à la pièce"
    # (ex: Unité de référence 'PC', Unité de commande 'PCE' ou 'PIECE') — motor.categorie_commande
    # groupe déjà 'pc'/'piece'/'pièce'/'unite'/'pu'/'pot'/'pce' ensemble pour d'autres besoins
    # (verifie_unite_commande_etendue). Sans ce cas, 'PC' et 'PCE' avec des prix identiques
    # n'étaient JAMAIS reconnus comme "la même unité" ici (comparaison de texte brut, 'pc' ≠
    # 'pce') et tombaient dans le traitement générique (piece_carton_candidats), qui signalait
    # l'incohérence à tort ET renommait l'Unité de commande vers le récipient du Conditionnement
    # (trompeur : le prix ne couvre pas tout ce récipient, juste une pièce). Demandé le
    # 2026-11-30 (catalogue n°90, fichier LOIRET lignes 151/152 : 'PC'/'PCE', prix identiques).
    memes_unites = (unite_ref and unite_cmd
                    and (motor.normalise_texte(unite_ref) == motor.normalise_texte(unite_cmd)
                         or (motor.categorie_commande(unite_ref) == "pc"
                             and motor.categorie_commande(unite_cmd) == "pc")))
    if (memes_unites
            and prix_ref is not None and prix_cmd is not None
            and abs(prix_ref - prix_cmd) < 0.005):
        # Même unité des deux côtés (quelle qu'elle soit — pas seulement KG/L) ET même prix :
        # la personne a délibérément choisi de vendre dans cette unité, et l'égalité des prix
        # confirme qu'aucune conversion n'est nécessaire — accepté tel quel, sans regarder le
        # Conditionnement, quoi qu'il suggère. Demandé explicitement le 2026-11-30 ("aceite
        # todos os casos que isso aconteça não importa a unidade inserida"). La colonne E (poids
        # à l'unité de référence, via reconsidere_poids_piece_existant ci-dessus) reste traitée
        # normalement — question indépendante de la décision "cette unité/ce prix sont acceptés
        # tels quels".
        #
        # Étendu à l'Unité de référence (D) elle-même le 2026-12-01 (catalogue n°104, fichier
        # LOIRET lignes 624/625/629-662 : D='Colis'/'BOITE', L identique, K=M — forcé vers 'KG'
        # quand même, ce qui n'a pas de sens puisque la personne a déjà choisi cette unité des
        # deux côtés) : une 1ère version de cette règle (2026-11-30) ne protégeait que L/K/M,
        # laissant D subir sa propre conversion forcée comme si de rien n'était.
        #
        # `ratio_pc_deja_confirme` posé ici empêche aussi la vérification finale et
        # indépendante de l'Unité de commande (verifie_unite_commande_etendue, dans
        # audite_fournisseur) de revenir sur cette décision après coup : cette remise à None
        # seule ne suffisait pas, cette vérification ne connaît que le texte du Conditionnement/
        # de la Désignation, pas la décision déjà prise ici — elle renommait quand même L vers
        # le mot de récipient trouvé dans le Conditionnement (lignes 673-677 : 'BOITE' -> aucune
        # question au-delà de 'bouteille' trouvée dans '1x1seau'... ; lignes 755-759 : 'BTL' ->
        # 'CARTON' d'après 'Colis de 12 bouteilles', alors que le ratio = 1 confirme déjà que
        # c'est vendu à la bouteille, pas au colis de 12).
        #
        # D n'est réinitialisé que si une couleur avait été posée (un VRAI changement signalé,
        # ex: conversion forcée vers KG) : une normalisation purement orthographique sans
        # couleur (ex: 'PIECE'/'pièce'/'UNITE' -> 'PC', même catégorie, voir motor.
        # categorie_commande) n'est pas concernée par cette décision et doit continuer à
        # s'appliquer — sans cette distinction, une 1ère version annulait AUSSI cette
        # normalisation silencieuse, régression trouvée en validant sur Base article
        # groupement 3 (lignes 67-70/74) et MDC_IMPORT_MARCHE (lignes 235-243).
        #
        # Exclut aussi `resultat.nouveau_d == "PC"` : c'est la signature d'une règle DIFFÉRENTE
        # et toujours valable (plus haut dans cette fonction) — l'Unité de référence écrite
        # comme un mot de récipient libre ('SEAU', 'SAC', 'BOCAL'...) n'est de toute façon
        # JAMAIS une valeur BPU acceptée, qu'elle soit ou non identique à l'Unité de commande ;
        # elle doit devenir 'PC' même dans ce cas. Sans cette exclusion, une 1ère version de ce
        # correctif laissait aussi D à 'SEAU'/'SAC'/'BOCAL'... (régression trouvée en validant
        # sur le fichier LOIRET, ex. lignes 439/522/542/562/602/665/705/725/765/785/805/845).
        if resultat.couleur_d is not None and resultat.nouveau_d != "PC":
            resultat.nouveau_d = None
            resultat.couleur_d = None
            resultat.commentaire_d = None
        resultat.nouveau_l = None
        resultat.couleur_l = None
        resultat.commentaire_l = None
        resultat.nouveau_k = None
        resultat.couleur_k = None
        resultat.commentaire_k = None
        resultat.couleur_m = None
        resultat.commentaire_m = None
        resultat.flag_conditionnement = None
        resultat.ratio_pc_deja_confirme = True

    # Garde-fou : une couleur posée sans commentaire (oubli dans motor.traite_ligne, ex: la
    # conversion PC -> KG par poids de référence ne renseigne que commentaire_k) rendrait la
    # cellule changée SANS AUCUN signe visible (marque() a besoin des deux). On synthétise un
    # commentaire minimal plutôt que de laisser passer un changement invisible.
    for champ, valeur_ancienne in (("d", unite_ref), ("l", unite_cmd), ("k", prix_ref), ("m", prix_cmd)):
        couleur = getattr(resultat, f"couleur_{champ}")
        if couleur and not getattr(resultat, f"commentaire_{champ}"):
            nouvelle_valeur = getattr(resultat, f"nouveau_{champ}", None)
            setattr(resultat, f"commentaire_{champ}",
                    f"Valeur changée de '{valeur_ancienne}' vers '{nouvelle_valeur}'." if nouvelle_valeur is not None
                    else "Incohérence détectée — à vérifier manuellement.")
    return resultat


def _traite_ligne_etendue_nucleo(unite_ref, poids_ref, designation, conditionnement, unite_cmd,
                                  prix_ref, prix_cmd, desig_fourn=None):
    conditionnement = nettoie_conditionnement(conditionnement)

    # Unité de référence écrite directement comme "CONTENANT DE N" (ex: 'plateau de 60'),
    # sans aucun poids — seul cas où l'unité de référence elle-même (pas le conditionnement)
    # porte ce motif. Même convention que le cas "PAQUET" (CAS 3, double imbrication, règle
    # n°10, voir piece_carton_candidats plus bas) : un niveau qui regroupe plusieurs pièces
    # individuelles n'est pas une pièce atomique ('PC'), donc l'unité de référence devient le
    # terme générique 'PAQUET' plutôt que le nom précis du contenant (le métier recommande de
    # garder l'unité de référence simple) — avec le nombre de pièces précisé à part (colonne
    # F). Révisé le 2026-11-10 : la 1ère version mettait l'unité de référence à 'PC' (prix par
    # pièce individuelle recalculé) tout en remplissant quand même la colonne F — contradiction
    # relevée par l'utilisatrice avec la définition même de cette colonne (nombre de pièces
    # DANS UNE unité de référence : si l'unité de référence est déjà 'PC', soit 1 pièce, un
    # F=60 n'a pas de sens). Conséquence : "Poids à l'unité de référence" ne se remplit plus
    # avec le calibre d'œuf non plus (ancienne fonction _poids_calibre_oeuf, supprimée) — cette
    # colonne ne se remplit que si Unité de référence = 'PC' (format_cible.md), plus le cas ici
    # puisque 'PC' n'est plus l'unité choisie, exactement comme pour 'PAQUET'/GOURDE POMME (qui
    # la laisse vide aussi). Court-circuite le reste de la fonction : ce motif est trop
    # spécifique pour interagir avec piece_carton_candidats, qui suppose que l'unité de
    # référence est déjà 'PC'.
    m_unite_seule = RE_CONTENANT_SEUL_SANS_POIDS.match(unite_ref) if unite_ref else None
    if m_unite_seule and prix_ref and prix_cmd:
        mot_contenant, n_texte = m_unite_seule.groups()
        n = int(n_texte)
        mot_contenant = motor.normalise_texte(mot_contenant)
        r = motor.Resultat()
        r.nouveau_d = "PAQUET"
        r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
        r.commentaire_d = (
            f"Unité de référence précisée en 'PAQUET' : l'unité de référence d'origine "
            f"('{unite_ref}') décrit en fait un contenant qui regroupe {n} pièces "
            "individuelles, pas une pièce atomique ni une unité de mesure (KG/L/PC).")
        r.nouveau_l = mot_contenant.upper()
        r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
        r.commentaire_l = (
            f"Unité de commande précisée en '{mot_contenant.upper()}' (contenant tel que décrit "
            "dans l'unité de référence d'origine).")
        r.nouveau_f = n
        r.commentaire_f = f"Renseigné à {n} : nombre de pièces dans ce '{mot_contenant}'."
        r.contenant_imbrique_confirme = True  # pour valider l'unité de commande CORRIGÉE, pas l'ancienne

        # Prix de référence et Prix de commande décrivent maintenant le même niveau (le
        # 'PAQUET', nommé '{mot_contenant}' en unité de commande) : contrairement à la 1ère
        # version (prix par PIÈCE individuelle, qui nécessitait de diviser par n), il n'y a
        # plus de calcul à faire — les deux prix doivent simplement être égaux, comme pour
        # toute unité identique des deux côtés. verifie_coherence_unite_prix_identiques ne
        # couvre pas ce cas (elle exige une égalité TEXTUELLE entre unité de référence et
        # unité de commande finales, qui diffèrent ici par construction : 'PAQUET' générique
        # contre le nom précis du contenant), d'où ce contrôle dédié.
        if abs(prix_ref - prix_cmd) > 0.005:
            r.couleur_k = motor.COULEUR_RATIO_SUSPECT
            r.commentaire_k = (
                f"Prix de référence ({formate_prix(prix_ref)}€) ≠ Prix de commande "
                f"({formate_prix(prix_cmd)}€), alors que les deux décrivent le même contenant "
                f"('{unite_ref}') : ils devraient être égaux. À vérifier, rien n'est modifié "
                "automatiquement. (ratio Prix commande ÷ Prix référence = "
                f"{prix_cmd} ÷ {prix_ref} = {round(prix_cmd / prix_ref, 3)}).")
        return r

    # Conditionnement bare "N1 x N2 <récipient>" (ex: '6x1barquette'), SANS aucun poids donné,
    # où le récipient nommé est EXACTEMENT celui déjà écrit en Unité de référence (ex:
    # D='BARQUETTE') : voir RE_CONTENANT_UNIQUE_SANS_POIDS. Si en plus le ratio Prix commande ÷
    # Prix référence ≈ 1 (le produit est vendu et payé au récipient entier, le conditionnement
    # ne fait que préciser son compte), D devient 'PC' — même logique que le cas "ratio ≈ 1" de
    # determine_base_et_quantite(), mais sans passer par cette fonction puisqu'aucun poids n'est
    # disponible ici : contrairement à ce cas-là, le Poids à l'unité de référence (E) n'est donc
    # PAS rempli automatiquement (aucune valeur fiable à en déduire). Demandé le 2026-12-01
    # (catalogue n°99 suite, fichier LOIRET lignes 294/312).
    m_contenant_unique = RE_CONTENANT_UNIQUE_SANS_POIDS.match(conditionnement) if conditionnement else None
    if (m_contenant_unique and prix_ref and prix_cmd
            and motor.normalise_texte(m_contenant_unique.group(3)) == motor.normalise_texte(unite_ref)
            and abs(prix_cmd / prix_ref - 1) <= motor.TOLERANCE_RATIO):
        r = motor.Resultat()
        r.nouveau_d = "PC"
        r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
        r.commentaire_d = (
            f"Unité de référence changée de '{unite_ref}' vers 'PC' : le prix de commande "
            f"({prix_cmd}) est égal au prix de référence ({prix_ref}), le produit est vendu/"
            f"payé au récipient entier ('{unite_ref}' n'est de toute façon pas une unité BPU "
            f"valide). Conditionnement ('{conditionnement}') confirmé au niveau du compte, sans "
            "poids connu — Poids à l'unité de référence non rempli automatiquement. (ratio Prix "
            f"commande ÷ Prix référence = {prix_cmd} ÷ {prix_ref} = "
            f"{round(prix_cmd / prix_ref, 3)}).")
        # Pas de renommage vers le récipient précis (ex: 'SACHET') si l'Unité de commande
        # ACTUELLE désigne déjà, en synonyme, la même catégorie générique que le nouveau D
        # ('PC') — ex: 'PCE' (catégorie 'pc', voir motor.CATEGORIES_COMMANDE) : D devient déjà
        # 'PC' générique, pas le récipient précis, donc L n'a pas à devenir plus précis que D
        # lui-même. Demandé le 2026-12-01 (catalogue n°99 suite, fichier LOIRET ligne 312 :
        # D='SACHET'->'PC', Unité de commande déjà 'PCE' — déjà cohérent, pas de renommage).
        if motor.categorie_commande(unite_cmd) != "pc":
            l_novo = motor.CONTENANT_ABREGE.get(motor.normalise_texte(unite_ref), unite_ref.upper())
            if motor.normalise_texte(l_novo) != motor.normalise_texte(unite_cmd):
                r.nouveau_l = l_novo
                if abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd)) != l_novo:
                    r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
                    r.commentaire_l = (
                        f"Unité de commande changée en '{l_novo}' d'après le conditionnement "
                        f"('{conditionnement}').")
        r.ratio_pc_deja_confirme = True
        return r

    # Même motif bare "N1 x N2 <récipient>", mais avec l'Unité de référence DÉJÀ kg/L (pas le
    # récipient lui-même — ce cas-là est traité juste au-dessus) et un Poids à l'unité de
    # référence (E) déjà rempli : si le ratio Prix commande ÷ Prix référence confirme ce poids
    # (le prix de commande couvre le récipient entier décrit), D/K restent inchangés (déjà
    # cohérents), seule l'Unité de commande est précisée vers le nom du récipient si elle ne le
    # nomme pas déjà. Demandé le 2026-12-01 (catalogue n°102, fichier LOIRET ligne 423 :
    # Conditionnement '1x1seau', D déjà 'KG', E=5 kg confirmé par la Désignation fournisseur
    # ('...5K'), Unité de commande 'PCE' — devrait être 'SEAU').
    if (m_contenant_unique and prix_ref and prix_cmd and poids_ref
            and motor.normalise_texte(unite_ref) in ("kg", "l", "litre")):
        try:
            poids_ref_num = float(str(poids_ref).replace(",", "."))
        except (TypeError, ValueError):
            poids_ref_num = 0
        if poids_ref_num > 0 and abs(prix_cmd / prix_ref - poids_ref_num) <= motor.TOLERANCE_RATIO * poids_ref_num:
            r = motor.Resultat()
            mot = m_contenant_unique.group(3)
            l_novo = motor.CONTENANT_ABREGE.get(motor.normalise_texte(mot), mot.upper())
            if motor.normalise_texte(l_novo) != motor.normalise_texte(unite_cmd):
                r.nouveau_l = l_novo
                if abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd)) != l_novo:
                    r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
                    r.commentaire_l = (
                        f"Unité de commande changée en '{l_novo}' : le conditionnement "
                        f"('{conditionnement}') nomme ce récipient, et le ratio Prix commande ÷ "
                        f"Prix référence ({prix_cmd} ÷ {prix_ref} = "
                        f"{round(prix_cmd / prix_ref, 3)}) confirme exactement son poids déjà "
                        f"connu ({poids_ref_num} {unite_ref}).")
            r.ratio_pc_deja_confirme = True
            return r

    resultat_pieces = piece_carton_candidats(unite_ref, conditionnement)
    if resultat_pieces and prix_ref and prix_cmd:
        candidats_pieces, mot_piece, poids_piece, base_unite, mot_ext_imbrique, nb_pieces_internes = resultat_pieces
        ratio = prix_cmd / prix_ref
        r = motor.Resultat()
        total_pieces = candidats_pieces[-1]
        candidat_ok = next((c for c in candidats_pieces if abs(ratio - c) <= motor.TOLERANCE_RATIO * c), None)

        # Conditionnement du type "N x 1 LOT" (mot_piece == 'lot') : le "1" n'est qu'un
        # compte de lots, pas la taille du lot elle-même — celle-ci n'est écrite NULLE PART
        # dans le Conditionnement, seulement collée après le poids d'une pièce dans la
        # Désignation fournisseur/de l'article (ex: '125GX4' -> 1 lot = 4 pièces de 125g).
        # Si le ratio ne colle à rien de connu jusqu'ici, on cherche cette taille cachée avant
        # de signaler une incohérence. Demandé le 2026-12-01 (catalogue n°101, fichier LOIRET
        # lignes 378/380/382/383/385... : Conditionnement '12x1lot', Désignation fournisseur
        # '...125GX4', ratio = 48 = 12 lots × 4 pièces).
        if candidat_ok is None and mot_piece in ("lot", "lots"):
            for texte in (desig_fourn, designation):
                m_lot = RE_MULTIPLICATEUR_COLLE_DESIGNATION.search(texte or "")
                if not m_lot:
                    continue
                qty_str, unite_str, taille_lot_str = m_lot.groups()
                try:
                    poids_lot = motor._nombre(qty_str) * motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()]
                except (KeyError, ValueError):
                    continue
                taille_lot = int(taille_lot_str)
                # Le poids collé doit rester DANS LE MÊME ORDRE DE GRANDEUR que le poids d'une
                # pièce déjà connu (E, colonne Poids à l'unité de référence) — sinon ce nombre
                # pourrait décrire tout autre chose (ex: un poids total, une référence) et le
                # confondre avec la taille du lot serait une pure coïncidence. Tolérance large
                # (20 %, pas la tolérance standard à 3 %) : ce n'est qu'un garde-fou de
                # vraisemblance, la confirmation déterminante reste le ratio Prix commande ÷
                # Prix référence testé juste en dessous — deux Désignations (article vs
                # fournisseur) peuvent légitimement arrondir le poids d'une pièce différemment
                # (ex: 90g contre 100g annoncés pour le même flan — règle n°101 initiale trop
                # stricte ici, ratée sur la ligne 385 malgré un ratio = 48.0 exact).
                if poids_ref:
                    try:
                        poids_ref_num = float(str(poids_ref).replace(",", "."))
                    except (TypeError, ValueError):
                        continue
                    if abs(poids_lot - poids_ref_num) > max(0.02, 0.2 * poids_ref_num):
                        continue
                total_pieces_etendu = total_pieces * taille_lot
                if abs(ratio - total_pieces_etendu) <= motor.TOLERANCE_RATIO * total_pieces_etendu:
                    total_pieces = total_pieces_etendu
                    candidat_ok = total_pieces_etendu
                    candidats_pieces = [c * taille_lot for c in candidats_pieces]
                elif abs(ratio - taille_lot) <= motor.TOLERANCE_RATIO * taille_lot:
                    # Le Prix de commande ne couvre qu'UN seul lot (confirmé par le ratio), pas
                    # tous les lots du conditionnement — le total "vrai" (N1 × taille_lot) sert
                    # toujours de référence pour reconnaître qu'il s'agit d'un SOUS-groupe (voir
                    # la branche candidat_ok != total_pieces plus bas, qui explique déjà bien ce
                    # cas : "le prix semble être au prix du sous-lot, pas à la pièce"). Demandé
                    # le 2026-12-01 (catalogue n°102, fichier LOIRET lignes 422/426 : ratio = 4 =
                    # taille du lot trouvée dans la Désignation fournisseur, pas 12 × 4 = 48).
                    total_pieces = total_pieces_etendu
                    candidat_ok = taille_lot
                break

        # Le ratio ne confirme aucun nombre de pièces, mais le poids d'une pièce est connu —
        # teste si le ratio correspond plutôt au POIDS TOTAL (total_pieces × poids d'une
        # pièce) : le produit est alors vendu/comparé au poids, pas à la pièce (ex: miel en
        # carton de 12 pots de 500g, prix déjà au kilo) — le prix de référence n'est PAS
        # recalculé (même nombre, juste réinterprété en kg/L), seule l'unité change.
        if candidat_ok is None and poids_piece and not mot_ext_imbrique:
            poids_total = round(total_pieces * poids_piece, 6)
            if poids_total > 0 and abs(ratio - poids_total) <= motor.TOLERANCE_RATIO * poids_total:
                r2 = motor.Resultat()
                r2.nouveau_d = base_unite.upper()
                r2.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                r2.commentaire_d = (
                    f"Unité de référence changée de '{unite_ref}' vers '{base_unite.upper()}' : "
                    f"le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                    f"{round(ratio, 3)}) ne correspond à aucun nombre de pièces, mais correspond "
                    f"exactement au poids total du conditionnement ('{conditionnement}') : "
                    f"{total_pieces} × {poids_piece} = {poids_total} {base_unite}. Le prix de "
                    f"référence ({prix_ref}) n'est pas recalculé, juste réinterprété au "
                    f"{base_unite}.")
                return r2

            # Ni le nombre de pièces, ni le poids total ne confirment le ratio — mais si l'Unité
            # de commande est déjà 'KG'/'L' (un choix métier valide : commander au poids plutôt
            # qu'à la pièce), le ratio peut confirmer ce poids-là directement : M (prix au kg) ÷
            # K (prix à la pièce) devrait valoir 1 ÷ poids_piece. Même famille que la règle n°95
            # (moteur partagé), mais ici le Conditionnement EST reconnu par un motif strict (donc
            # intercepté plus tôt, par piece_carton_candidats, avant que la règle n°95 ait sa
            # chance) — un garde-fou séparé est nécessaire ici. Demandé le 2026-11-30 (catalogue
            # n°97, fichier LOIRET ligne 237 : K=2,12€/pièce de 120g, L déjà 'KG', M=17,65€/kg —
            # 1 ÷ 0,12 = 8,333, très proche du ratio observé 8,325, à 0,1% près).
            base_cmd_norm = motor.normalise_texte(unite_cmd) if unite_cmd else None
            if (base_cmd_norm == base_unite and poids_piece > 0
                    and abs(ratio - (1 / poids_piece)) <= motor.TOLERANCE_RATIO * (1 / poids_piece)):
                r3 = motor.Resultat()
                r3.ratio_pc_deja_confirme = True
                return r3

        if (mot_ext_imbrique and mot_piece not in ("piece", "pièce")
                and candidat_ok is not None and candidat_ok == total_pieces):
            # Contenant à double imbrication confirmé par le ratio des prix (ex: "CARTON DE 8
            # PACKS DE 4 GOURDES DE 90 GR", 8 packs/carton confirmé ; ou "CARTON 6 BOUTEILLES DE
            # 75 CL", 6 bouteilles confirmé) — règle métier documentée dans
            # useful_stuff/Exemples unités et prix 6.xlsx ("CAS 3"). Exclu quand le récipient
            # intérieur n'est que 'piece'/'pièce' (compte générique, pas un vrai récipient, ex:
            # 'CARTON 6 PIECES DE 300 GR') : D doit rester 'PC' générique, seul le récipient
            # extérieur (mot_ext_imbrique) reste pertinent pour L, géré dans le 'else' ci-dessous.
            #
            # Le nom précis du contenant intermédiaire (pack, bouteille...) n'est PAS repris tel
            # quel en D : le métier recommande de garder l'unité de référence simple (PC/KG/L —
            # voir la note dans la feuille 'Unités' du fichier de référence). Deux cas :
            #   - le contenant intermédiaire n'a AUCUNE subdivision interne (nb_pieces_internes
            #     vide, ex: une bouteille) : il EST la pièce atomique -> 'PC' suffit.
            #   - le contenant intermédiaire regroupe lui-même N pièces (nb_pieces_internes
            #     rempli, ex: un pack de 4 gourdes) : 'PC' serait trompeur (une seule pièce qui
            #     en contient plusieurs) -> 'PAQUET' (terme générique, accepté par la base)
            #     décrit mieux ce niveau, le nombre de pièces restant précisé à part.
            mot_ext_novo = motor.CONTENANT_ABREGE.get(mot_ext_imbrique, mot_ext_imbrique.upper())
            if nb_pieces_internes:
                r.nouveau_d = "PAQUET"
                r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                r.commentaire_d = (
                    f"Unité de référence précisée en 'PAQUET' : ce niveau ('{mot_piece}') n'est "
                    f"pas une pièce atomique, il regroupe lui-même {nb_pieces_internes} pièces "
                    f"individuelles, d'après le conditionnement ('{conditionnement}') — le ratio "
                    f"Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                    f"{round(ratio, 3)}) confirme {total_pieces} {mot_piece}s par "
                    f"{mot_ext_imbrique} au total.")
                r.nouveau_f = nb_pieces_internes
                r.commentaire_f = (
                    f"Renseigné à {nb_pieces_internes} : nombre d'éléments individuels par "
                    f"'{mot_piece}', d'après le conditionnement ('{conditionnement}').")
            else:
                r.nouveau_d = "PC"
                if motor.normalise_texte(unite_ref) not in ("pc", "piece", "pièce", "unite", "unité"):
                    r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                    r.commentaire_d = f"Unité de référence normalisée de '{unite_ref}' vers 'PC'."
            r.nouveau_l = mot_ext_novo
            r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
            r.commentaire_l = (
                f"Unité de commande précisée en '{mot_ext_novo}' pour correspondre "
                f"au contenant extérieur décrit dans le conditionnement ('{conditionnement}').")
            r.contenant_imbrique_confirme = True
        else:
            # L'unité de référence est bien à la pièce ici (pas un poids à recalculer en
            # kg/L) — toujours normaliser en 'PC', silencieusement si c'était déjà une variante
            # de 'pc'/'piece'/'pièce'/'unite'/'unité' (simple nomenclature, pas un changement
            # d'unité réel).
            r.nouveau_d = "PC"
            if motor.normalise_texte(unite_ref) not in ("pc", "piece", "pièce", "unite", "unité"):
                r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                r.commentaire_d = f"Unité de référence normalisée de '{unite_ref}' vers 'PC'."
            if mot_ext_imbrique:
                # Le ratio ne confirme pas le nombre de pièces intérieures, mais le récipient
                # EXTÉRIEUR décrit dans le conditionnement reste fiable (texte explicite) —
                # on le reprend quand même en unité de commande, que candidat_ok soit 1 (tout
                # le contenant vendu en un seul morceau) ou ne corresponde à rien.
                l_novo = motor.CONTENANT_ABREGE.get(mot_ext_imbrique, mot_ext_imbrique.upper())
                if motor.normalise_texte(l_novo) != motor.normalise_texte(unite_cmd):
                    r.nouveau_l = l_novo
                    # Abréviation déjà reconnue du bon récipient (ex: 'C' pour 'carton') :
                    # uniformise en silence, pas une incohérence. Comparaison sur la forme
                    # CANONIQUE (pas le mot brut) : accepte aussi deux abréviations différentes
                    # du même contenant (ex: 'C' en commande et 'ct' au conditionnement).
                    if abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd)) != l_novo:
                        r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
                        r.commentaire_l = (
                            f"Unité de commande changée en '{l_novo}' d'après le conditionnement "
                            f"('{conditionnement}').")

        if (candidat_ok is not None and candidat_ok == total_pieces
                and mot_piece in (None, "lot")
                and motor.normalise_texte(unite_cmd) not in (f"lot de {total_pieces}", "lot")
                # Unité de commande ACTUELLE déjà une abréviation reconnue d'un vrai récipient
                # de groupage (ex: 'C' pour 'carton') : pas une unité vague à préciser, juste
                # une autre façon, déjà correcte, de nommer l'emballage groupé — proposer "LOT
                # DE N" à la place perdrait cette information sans raison. Demandé le 2026-12-01
                # (catalogue n°99, fichier LOIRET lignes 273/279-291 : "6x1piece"/"12x8portions",
                # Unité de commande déjà 'C').
                and not abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd))):
            # Aucun récipient PHYSIQUE nommé dans le conditionnement — soit aucun mot du tout
            # ('100 x 10g', '4 x 125g'), soit le marqueur 'lot' ('LOT DE 4 PIECES', qui ne
            # désigne pas un récipient mais directement un lot) — le ratio confirme bien un
            # LOT de N pièces, pas un poids total à recalculer. Exclut aussi 'unite_cmd' déjà
            # à 'LOT' tout court : ce serait déjà la forme finale normale, rien à signaler.
            r.nouveau_l = f"LOT DE {total_pieces}"
            r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
            r.commentaire_l = (
                f"Unité de commande précisée en 'LOT DE {total_pieces}' : le ratio Prix "
                f"commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = {round(ratio, 3)}) "
                f"correspond au conditionnement ('{conditionnement}'), sans récipient nommé.")
        elif (candidat_ok is not None and candidat_ok == total_pieces
                and mot_piece in (None, "lot")
                and motor.normalise_texte(unite_cmd) in ("c", "ct", "carton")):
            # Même cas que ci-dessus (aucun récipient PHYSIQUE nommé, ratio confirmant le total)
            # mais l'Unité de commande est déjà 'C'/'CT'/'CARTON' : rien à changer (un carton
            # générique de plusieurs articles reste une façon valide de le dire). Encore
            # fallait-il empêcher la vérification finale indépendante
            # (verifie_unite_commande_etendue, dans audite_fournisseur) de revenir dessus : elle
            # ne connaît que le texte brut du Conditionnement/de la Désignation, pas cette
            # confirmation par le ratio, et signalait À TORT (ex: '6x1piece' ne contient pas
            # littéralement le mot 'carton') — demandé le 2026-12-01 (catalogue n°103, fichier
            # LOIRET lignes 273/332/344/356/367/369/396).
            #
            # Limité à 'C'/'CT'/'CARTON' (pas à toute abréviation reconnue en général, ex:
            # 'BQT') : 'carton' est un groupage générique de plusieurs articles, toujours
            # accepté par l'utilisatrice dans ce cas précis — une abréviation plus PRÉCISE
            # ('BQT' pour barquette) peut légitimement entrer en conflit avec un autre mot
            # trouvé dans la Désignation (catalogue n°99, MDC_IMPORT_MARCHE lignes 55/56 : 'BQT'
            # vs 'pot' mentionné dans la Désignation), ce qui doit rester visible — élargir
            # cette protection à toute abréviation reconnue silencerait aussi ce cas-là.
            r.ratio_pc_deja_confirme = True
        elif (mot_piece and mot_piece not in ("lot", "piece", "pièce") and not mot_ext_imbrique):
            # Récipient nommé dans le conditionnement ('COLIS DE 15 PIECES' -> 'colis') : on le
            # reprend dans l'unité de commande, QUE LE RATIO confirme ou non le nombre de
            # pièces — le nom du récipient vient directement du texte (fiable), indépendamment
            # de la cohérence du prix (qui reste signalée séparément si besoin). 'piece'/'pièce'
            # est exclu : ce n'est pas un récipient réel (juste un compte générique, ex: 'CARTON
            # 6 PIECES DE 300 GR' où RE_CONTENANT_IMBRIQUE renvoie 'piece' comme mot_piece faute
            # de récipient intérieur nommé) — l'imposer en L écraserait à tort un vrai récipient
            # déjà correct ('CARTON').
            l_novo = motor.CONTENANT_ABREGE.get(mot_piece, mot_piece.upper())
            # Abréviation déjà reconnue du bon récipient (ex: 'SACH' pour 'sachet', 'CT' pour
            # 'carton') : résolue sur la forme canonique (abrege_deja_ecrit_resolu), pas le
            # texte brut, pour reconnaître aussi deux abréviations différentes du même mot.
            deja_equivalent = abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd))
            if (motor.normalise_texte(l_novo) != motor.normalise_texte(unite_cmd)
                    # Unité de commande ACTUELLE déjà une abréviation reconnue d'un AUTRE
                    # récipient de groupage (ex: déjà 'C' pour 'carton', alors que mot_piece ne
                    # décrit ici que la PIÈCE individuelle, ex: 'pot' dans '6x4pots', sans nom
                    # séparé pour le regroupement lui-même, mot_ext_imbrique vide) : ce n'est
                    # pas une unité vague à préciser avec le mot de la pièce — juste une autre
                    # façon, déjà correcte, de nommer l'emballage groupé, qu'on n'écrase pas.
                    # Même garde-fou que pour "LOT DE N" (catalogue n°99). Ne bloque PAS la
                    # simple uniformisation d'abréviation ci-dessous (même récipient, texte
                    # différent) — seulement un changement vers un récipient VRAIMENT différent.
                    # Demandé le 2026-12-01 (catalogue n°101 suite, fichier LOIRET lignes
                    # 377/379/389/393... : 'pot' est la pièce, pas le nom du regroupement —
                    # 'C'/'CARTON' reste correct).
                    and not (deja_equivalent and deja_equivalent != l_novo)):
                r.nouveau_l = l_novo
                # Même abréviation déjà reconnue du bon récipient : uniformise en silence, pas
                # une incohérence.
                if deja_equivalent != l_novo:
                    r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
                    r.commentaire_l = (
                        f"Unité de commande changée en '{l_novo}' d'après le conditionnement "
                        f"('{conditionnement}').")
            elif deja_equivalent and deja_equivalent != l_novo:
                # Le renommage a été sciemment évité ci-dessus (Unité de commande déjà un
                # récipient de groupage valide, juste différent du mot de la pièce) — le ratio
                # confirme déjà que ce regroupement entier (candidat_ok == total_pieces) est
                # bien ce qui est vendu : la passe finale de vérification (verifie_unite_
                # commande_etendue, qui ne connaît pas le prix) ne doit pas re-signaler cette
                # même Unité de commande comme incohérente avec un mot trouvé ailleurs (ex: la
                # Désignation) — même mécanisme que la règle n°96. Limité à CE cas précis (pas
                # un sentinel général pour toute la fonction) : un désaccord Désignation/Unité
                # de commande qui reste indépendant du nombre de pièces (ex: catalogue n°99,
                # lignes 55/56 du fichier MDC_IMPORT_MARCHE) continue d'être signalé normalement.
                # Demandé le 2026-12-01 (catalogue n°101 suite, fichier LOIRET lignes
                # 377/379/389/393... : "Unité de commande ('C') ressemble à une faute de frappe
                # de 'L'" réapparaissait une fois le renommage vers 'POT' annulé).
                r.ratio_pc_deja_confirme = True

        if poids_piece and not poids_ref:
            # Le poids d'UNE pièce est écrit explicitement dans le conditionnement (ex: 'DE
            # 500 GR'), indépendamment du nombre total de pièces — ce n'est pas une déduction
            # à partir du ratio des prix, donc on la renseigne même quand le ratio ne confirme
            # PAS le nombre total de pièces (ça reste une incohérence de prix/quantité à
            # signaler séparément, mais le poids d'une pièce, lui, n'est pas en cause).
            r.nouveau_e = poids_piece
            unite_confirmation = f"{mot_piece}s" if mot_ext_imbrique else "pièces"
            confirmation = (
                f"Confirmé par le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ "
                f"{prix_ref} = {round(ratio, 3)}) qui correspond bien à {total_pieces} "
                f"{unite_confirmation}."
                if candidat_ok == total_pieces else
                "Le nombre total de pièces n'est en revanche pas confirmé par le ratio des "
                "prix — voir le signalement correspondant.")
            if mot_ext_imbrique:
                unite_designee = mot_piece
                precision_quantite = f"(sur {total_pieces} {mot_piece}s par {mot_ext_imbrique})"
            else:
                unite_designee = "pièce"
                precision_quantite = f"(sur {total_pieces} au total dans ce {mot_piece or 'conditionnement'})"
            r.explication_e = (
                f"Poids à l'unité de référence renseigné à partir du conditionnement "
                f"('{conditionnement}') : {poids_piece} {base_unite.upper()} par {unite_designee} "
                f"{precision_quantite}. {confirmation}")
        elif (mot_piece and candidat_ok == total_pieces and not poids_ref):
            # Récipient nommé ('COLIS DE 32 PIECES', 'COFFRET DE 100 PIECES'...) ou marqueur
            # 'lot' ('LOT DE N PIECES') ne donnant aucun poids — mais une fois le nombre de
            # pièces confirmé par le ratio (donc la pièce elle-même bien identifiée), le poids
            # unitaire se lit souvent dans la Désignation (fournisseur ou article), ex:
            # '(125Gx4)x12', '(100Gx4x8)' -> 0.125/0.100 kg par pièce (seul le PREMIER poids
            # trouvé compte : c'est celui d'une pièce, pas le poids total du contenant).
            poids_trouve, base_trouvee = motor.extraire_quantite_designation(desig_fourn or "")
            if not poids_trouve:
                poids_trouve, base_trouvee = motor.extraire_quantite_designation(designation or "")
            if poids_trouve and base_trouvee == "kg":
                r.nouveau_e = round(poids_trouve, 3)
                r.explication_e = (
                    f"Poids à l'unité de référence renseigné à {round(poids_trouve, 3)} kg "
                    f"d'après la désignation, confirmé par le ratio Prix commande ÷ Prix "
                    f"référence ({prix_cmd} ÷ {prix_ref} = {round(ratio, 3)}) qui correspond "
                    f"bien à {total_pieces} pièces.")

        if candidat_ok is None:
            r.couleur_m = motor.COULEUR_RATIO_SUSPECT
            # Affichage lisible de la liste de candidats ('12, 1 ou 12' au lieu du repr Python
            # brut '[12, 1, 12]', qui apparaissait depuis que le format bare 'NxM<mot>' est
            # reconnu — catalogue n°99). Les doublons (ex: N1 == N1×N2 quand N2 = 1) ne sont
            # listés qu'une fois.
            candidats_lisibles = " ou ".join(
                str(c) for i, c in enumerate(candidats_pieces) if c not in candidats_pieces[:i])
            r.commentaire_m = (
                f"Le conditionnement ('{conditionnement}') indique {candidats_lisibles} "
                f"pièce(s) possibles, et l'unité de référence est déjà à la pièce "
                f"('{unite_ref}') — le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ "
                f"{prix_ref} = {round(ratio, 3)}) ne correspond à aucun d'eux. À vérifier "
                "manuellement.")
        elif candidat_ok == 1 and candidat_ok != total_pieces:
            # Le ratio confirme que c'est le CONTENANT ENTIER (pas chacune de ses parts) qui
            # est vendu (ex: 'PLAQUE DE 30 PIECES' = un gâteau entier coupé en 30 parts, 'COLIS
            # 30 G X100' = un colis de 100 pièces de 30 g). Si le poids d'UNE pièce est déjà
            # connu depuis le conditionnement lui-même (poids_piece, ex: les '30 G' de 'COLIS 30
            # G X100'), le poids total du contenant entier se déduit directement (poids_piece ×
            # total_pieces) — bien plus fiable qu'une recherche en texte libre, qui confondrait
            # ce poids PAR pièce avec le poids total recherché ici. On ne cherche dans la
            # désignation qu'à défaut (ex: 'PLAQUE DE 30 PIECES', qui ne donne aucun poids).
            if poids_piece:
                poids_trouve, base_trouvee = round(poids_piece * total_pieces, 3), base_unite
                desaccord_designations = False
            else:
                # On prend le DERNIER nombre trouvé, pas le premier : la désignation détaille
                # parfois d'abord un poids PAR PIÈCE avant de donner le poids total (ex:
                # '(100X15GR) 1.5 KG' — 15GR est le poids d'une galette, 1.5KG le poids des 100,
                # celui qu'il faut ici puisque le prix est pour le tout).
                poids_desigfourn, base_desigfourn = extraire_dernier_poids_designation(desig_fourn or "")
                poids_designation, base_designation = extraire_dernier_poids_designation(designation or "")
                poids_trouve, base_trouvee = (
                    (poids_desigfourn, base_desigfourn) if (poids_desigfourn and base_desigfourn == "kg")
                    else (poids_designation, base_designation))
                # Désaccord détecté sur le PREMIER nombre de chaque source (motor.extraire_
                # quantite_designation), PAS le dernier utilisé ci-dessus pour la valeur
                # elle-même : comparer les DERNIERS nombres de deux sources différentes donnerait
                # de faux désaccords quand une seule des deux détaille en plus un poids total
                # après le poids par pièce (ex: Désignation '...720GX10' seul premier/dernier =
                # 720g ; Désignation fournisseur '...720GX10/7,2KG', dernier = 7,2kg, le total
                # DÉJÀ EXPLIQUÉ par ce même 720g — pas un désaccord, juste plus de détail d'un
                # côté). Le PREMIER nombre, lui, décrit la même chose des deux côtés (le poids
                # par pièce) et reste comparable. Trouvé en validant : la toute première version
                # de ce garde-fou (comparaison sur le dernier nombre des deux côtés) cassait ce
                # cas réel sur 5 des 7 fichiers de référence. Demandé le 2026-12-01 (catalogue
                # n°99 suite, fichier LOIRET ligne 315 : Désignation '...450g', Désignation
                # fournisseur 'RICOTTA 12% 250G' — ici les PREMIERS nombres des deux côtés
                # désaccordent réellement, contrairement au cas ci-dessus).
                premier_desigfourn, premier_base_desigfourn = motor.extraire_quantite_designation(desig_fourn or "")
                premier_designation, premier_base_designation = motor.extraire_quantite_designation(designation or "")
                desaccord_designations = (
                    premier_desigfourn and premier_base_desigfourn == "kg" and premier_designation
                    and premier_base_designation == "kg"
                    and abs(premier_desigfourn - premier_designation)
                    > max(0.01, 0.03 * premier_designation))
            if poids_trouve and base_trouvee == "kg" and not poids_ref and not desaccord_designations:
                r.nouveau_e = round(poids_trouve, 3)
                r.explication_e = (
                    f"Poids à l'unité de référence renseigné à {round(poids_trouve, 3)} kg : le "
                    f"conditionnement ('{conditionnement}') décrit {total_pieces} parts, mais "
                    f"le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                    f"{round(ratio, 3)}) confirme que le prix est pour le contenant ENTIER, pas "
                    "pour une part individuelle — poids trouvé dans la désignation.")
            elif desaccord_designations and not poids_ref:
                r.couleur_d = motor.COULEUR_A_VERIFIER
                r.commentaire_d = (
                    f"Le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                    f"{round(ratio, 3)}) confirme que le prix est pour le contenant entier "
                    f"({total_pieces} parts du conditionnement '{conditionnement}') — mais la "
                    f"Désignation de l'article ('{designation}', {round(premier_designation, 3)} "
                    f"kg) et la Désignation fournisseur ('{desig_fourn}', "
                    f"{round(premier_desigfourn, 3)} kg) ne s'accordent pas sur le poids : "
                    "Poids à l'unité de référence non rempli automatiquement, à vérifier "
                    "manuellement.")
            # Indépendamment du poids ci-dessus (qui peut rester vide si poids_ref était déjà
            # rempli) : le ratio ne confirme PAS que le Prix de commande reflète les
            # total_pieces pièces du conditionnement (ratio = 1, pas total_pieces). Signalé
            # SEULEMENT quand l'unité de commande D'ORIGINE n'était ni le mot du récipient qui
            # compte ici (mot_ext_imbrique s'il existe — le contenant EXTÉRIEUR d'un contenant
            # imbriqué, ex: 'colis' dans 'COLIS DE 12 BOTTES' — sinon mot_piece directement),
            # ni son équivalent officiel déjà reconnu (CONTENANT_ABREGE, ex: 'CARTON' pour
            # 'colis') : dans ces deux cas, la personne qui a rempli le fichier avait déjà
            # choisi elle-même ce récipient comme unité de commande, ce n'est pas une
            # inférence de ce moteur à partir du seul texte du conditionnement, donc rien à
            # vérifier (ex: 'COLIS DE 12 BOTTES' avec unité de commande déjà 'CARTON' —
            # l'équivalent officiel de 'colis' ; ou 'PLAQUE DE 30 PIECES' avec unité de
            # commande déjà 'PLAQUE' — même mot, littéralement). Voir Base article groupement
            # 2 ligne 588 (brownie, plaque entière à 19,85€ coupée en 30 parts, prix cohérent
            # tel quel) et groupement commun lignes 296/685 (persil/brownie en colis, prix
            # déjà celui du colis entier) : aucun alarme à poser là. Contrairement à Base IANOR
            # AGAPE 16 Epicerie, lignes 77-83, où l'unité de commande SOURCE était 'unité', pas
            # 'carton'/'paquet' — là, c'est bien CE MOTEUR qui vient d'inférer le changement
            # (r.nouveau_l posé juste au-dessus) : décidé avec l'utilisateur le 2026-11-10
            # après qu'elle ait demandé si l'unité de commande source était déjà le contenant
            # ou non, dans le cas du "bolo" (groupement 2, ligne 588) — affiné en 2 temps :
            # comparer seulement à mot_piece ratait le cas imbriqué 'COLIS DE 12 BOTTES' (le
            # mot qui compte pour l'unité de commande y est 'colis', pas 'botte', la pièce
            # comptée) ; se fier seulement à r.nouveau_l ratait à son tour le cas 'PLAQUE' (son
            # équivalent officiel 'PLATEAU' diffère du mot déjà écrit, donc r.nouveau_l est
            # posé même si rien n'a été réellement inféré).
            mot_qui_compte = mot_ext_imbrique or mot_piece
            # Deux tables différentes, pour deux raisons différentes (même logique que dans
            # verifie_unite_commande_etendue) : CONTENANT_ABREGE reconnaît une abréviation du
            # MÊME récipient (ex: 'bq' -> 'BARQUETTE') ; EQUIVALENTS_OFFICIELS_BASE reconnaît
            # qu'un mot non reconnu par la base a déjà été remplacé par son équivalent officiel
            # (ex: 'colis' -> 'CARTON', un choix différent mais correct) — ce 2e cas n'est PAS
            # couvert par CONTENANT_ABREGE dans ce moteur (qui n'y force justement pas la
            # conversion, voir son usage ailleurs), d'où le besoin des deux ici.
            equivalents_deja_ecrits = {
                motor.normalise_texte(mot_qui_compte),
                motor.normalise_texte(motor.CONTENANT_ABREGE.get(mot_qui_compte, mot_qui_compte)),
                motor.normalise_texte(EQUIVALENTS_OFFICIELS_BASE.get(mot_qui_compte, mot_qui_compte)),
            } if mot_qui_compte else set()
            if (mot_qui_compte and total_pieces > 1
                    and motor.normalise_texte(unite_cmd) not in equivalents_deja_ecrits):
                r.couleur_k = motor.COULEUR_RATIO_SUSPECT
                r.commentaire_k = (
                    f"Le conditionnement ('{conditionnement}') indique {total_pieces} pièces, "
                    f"mais le Prix de commande ({formate_prix(prix_cmd)}€) est égal au Prix de "
                    f"référence ({formate_prix(prix_ref)}€) — rien n'indique qu'il couvre bien "
                    f"les {total_pieces} pièces plutôt qu'une seule. Vérifiez si le Prix de "
                    f"commande et/ou l'Unité de commande "
                    f"('{r.nouveau_l or mot_qui_compte.upper()}') reflètent bien tout le "
                    "conditionnement, ou seulement une pièce. (ratio Prix commande ÷ Prix "
                    f"référence = {prix_cmd} ÷ {prix_ref} = {round(ratio, 3)}).")
        elif candidat_ok != total_pieces:
            # Le ratio confirme un SOUS-groupe intermédiaire (ex: 'CARTON DE 12 X 36
            # TRANCHES' : ratio = 12, le carton contient 12 paquets de 36 tranches chacun — le
            # prix est pour UN paquet, pas pour une tranche ni pour le carton entier) : on
            # cherche le poids de CE sous-groupe dans la désignation (premier nombre trouvé,
            # comme pour le cas 'pièce individuelle' ci-dessus — pas de poids total en jeu ici)
            # avant de se contenter de signaler l'incohérence.
            poids_desigfourn, base_desigfourn = motor.extraire_quantite_designation(desig_fourn or "")
            poids_designation, base_designation = motor.extraire_quantite_designation(designation or "")
            poids_trouve, base_trouvee = (
                (poids_desigfourn, base_desigfourn) if (poids_desigfourn and base_desigfourn == "kg")
                else (poids_designation, base_designation))
            # Les deux sources (Désignation de l'article ET Désignation fournisseur) donnent
            # chacune un poids exploitable, mais ELLES NE S'ACCORDENT PAS (au-delà d'un simple
            # arrondi) : aucune des deux n'est alors plus fiable que l'autre a priori — remplir E
            # avec l'une ou l'autre serait un choix arbitraire, pas une déduction fiable. Ne rien
            # remplir, juste signaler le désaccord. Demandé le 2026-12-01 (catalogue n°99 suite,
            # fichier LOIRET ligne 315 : Désignation '...450g', Désignation fournisseur
            # 'RICOTTA 12% 250G' — remplissait 0.25 kg en silence, sans jamais signaler que
            # l'autre source disait 0.45 kg).
            desaccord_designations = (
                poids_desigfourn and base_desigfourn == "kg" and poids_designation
                and base_designation == "kg"
                and abs(poids_desigfourn - poids_designation) > max(0.01, 0.03 * poids_designation))
            if poids_trouve and base_trouvee == "kg" and not poids_ref and not desaccord_designations:
                r.nouveau_e = round(poids_trouve, 3)
                r.explication_e = (
                    f"Poids à l'unité de référence renseigné à {round(poids_trouve, 3)} kg : le "
                    f"ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                    f"{round(ratio, 3)}) correspond à {candidat_ok}, un sous-groupe du "
                    f"conditionnement ('{conditionnement}') — poids trouvé dans la désignation "
                    "pour ce sous-groupe.")
            elif desaccord_designations:
                r.couleur_d = motor.COULEUR_A_VERIFIER
                r.commentaire_d = (
                    f"Le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                    f"{round(ratio, 3)}) correspond à {candidat_ok}, un sous-groupe du "
                    f"conditionnement ('{conditionnement}') — mais la Désignation de l'article "
                    f"('{designation}', {round(poids_designation, 3)} kg) et la Désignation "
                    f"fournisseur ('{desig_fourn}', {round(poids_desigfourn, 3)} kg) ne "
                    "s'accordent pas sur le poids d'une pièce : Poids à l'unité de référence "
                    "non rempli automatiquement, à vérifier manuellement.")
            else:
                r.couleur_d = motor.COULEUR_RATIO_SUSPECT
                r.commentaire_d = (
                    f"L'unité de référence est déclarée à la pièce ('{unite_ref}'), mais le "
                    f"ratio observé ({prix_cmd} ÷ {prix_ref} = {round(ratio, 3)}) correspond à "
                    f"{candidat_ok}, un SOUS-groupe du conditionnement ('{conditionnement}'), "
                    f"pas au nombre total de pièces ({total_pieces}). Le prix de référence "
                    f"semble être au prix du sous-lot de {candidat_ok}, pas à la pièce "
                    "individuelle — à vérifier.")
                # Signalement DUPLIQUÉ sur M (toujours affiché, jamais filtré par
                # audite_fournisseur) : le signalement ci-dessus sur D n'est affiché QUE si D
                # change réellement de texte (ex: unite_ref était 'unité' -> 'PC' changerait le
                # texte) — or ici, unite_ref est déjà littéralement 'PC'/'pièce'/'unité', donc D
                # ne change jamais et le signalement restait invisible malgré couleur_d/
                # commentaire_d posés (catalogue_erreurs.md n°102, fichier LOIRET lignes
                # 422/426 : conditionnement donnant un sous-groupe découvert seulement via la
                # Désignation fournisseur, cf. "lot caché").
                r.couleur_m = motor.COULEUR_RATIO_SUSPECT
                r.commentaire_m = r.commentaire_d
        return r  # cohérent (ou signalé ci-dessus) — le poids par pièce n'est pas utilisé

    # Unité de référence en kg/L (ou nommant elle-même un récipient, ex: 'seau', 'barquette')
    # ET le conditionnement identifie PROPREMENT (motif reconnu, pas une recherche floue) un
    # récipient de quantité connue -> le prix de commande (M, toujours considéré comme réel)
    # sert à RECALCULER le prix de référence (K = M / quantité), l'unité de référence devient
    # KG/L, et l'unité de commande devient le nom du récipient. Un format flou (ex: 'SAC KRAFT
    # DE 5 KG', où un mot en trop casse le motif propre) ne passe PAS par ici — il reste
    # seulement signalé (voir reconsidere_prix_inexplique), jamais recalculé automatiquement.
    #
    # Exception : si l'unité de référence et l'unité de commande sont physiquement
    # INCOMPATIBLES (l'une en kg, l'autre en L — ex: D='KG' mais L='L'), ce bloc ne sait pas
    # traiter ce cas correctement (il changerait D silencieusement d'après le conditionnement,
    # sans jamais regarder si le prix de commande confirme vraiment la bonne base). On laisse
    # directement la main à motor.traite_ligne, qui a une règle dédiée à ce cas précis
    # (Priorité 0) : KG/L si K = M, sinon cherche une confirmation dans le conditionnement,
    # sinon signale l'incohérence sans rien changer.
    base_ref_norm_precoce = motor.normalise_texte(unite_ref)
    base_cmd_norm_precoce = motor.normalise_texte(unite_cmd) if unite_cmd else None
    kg_l_incompatibles = (
        (base_ref_norm_precoce == "kg" and base_cmd_norm_precoce in ("l", "litre"))
        or (base_ref_norm_precoce in ("l", "litre") and base_cmd_norm_precoce == "kg"))

    # Remarque : quand l'unité de référence est déjà à la pièce ('PC'/'pièce'/'unité'), on
    # laisse quand même ce bloc s'en charger si le Conditionnement décrit un récipient UNIQUE
    # de quantité connue (ex: 'CARTON DE 2,5 KG') — piece_carton_candidats() a la priorité et a
    # déjà renvoyé None (donc ce n'est pas un format de comptage de pièces ambigu) ; ici, le
    # prix de commande (M, toujours fiable) donne un prix par kg/L cohérent avec le prix par
    # pièce d'origine. Ne PAS le faire mélangerait un prix "par pièce" avec un poids total de
    # récipient sans rapport (ex: diviser un prix-par-pièce par le poids TOTAL d'un carton de
    # plusieurs pièces), ce qui donnerait un prix au kilo n'importe quoi.
    if prix_ref and prix_cmd and not kg_l_incompatibles:
        info_contenant = determine_base_et_quantite(conditionnement)
        if info_contenant:
            base, quantite, mot = info_contenant
            # Quand l'unité de commande dit déjà qu'on vend à l'unité individuelle ('UNITÉ',
            # 'PIECE', 'PC'), le récipient trouvé ici (ex: 'pot') ne groupe pas plusieurs ventes
            # : le "N" lu dans un texte comme '48 POTS DE 125G' n'est que le nombre de pots
            # dans le carton, pas un multiplicateur du prix de commande (déjà au pot) —
            # `quantite` (= N × qté par pot, le seul total que determine_base_et_quantite sait
            # renvoyer) ne doit alors pas servir de diviseur du prix, seule la qté PAR POT
            # compte. Retrouve N directement via la même regex qui l'a reconnu (determine_base_
            # et_quantite ne renvoie que le total, pas N séparément). Demandé le 2026-11-09 (vu
            # sur "Yaourt ... pot carton (x48) 125 g", qui suggérait à tort de passer le prix de
            # référence de 3.04€ à 0.0633€, alors que 3.04€ est déjà le bon prix par pot/125g).
            # 'pce' ajouté à cette liste (déjà reconnu comme abréviation de "pièce" ailleurs,
            # voir ABREVIATIONS_CONTENANT_RECONNUES) : sans lui, une Unité de commande 'PCE'
            # restait traitée comme un récipient classique (prix divisé par le poids TOTAL du
            # conditionnement, pas par pièce) — trouvé avec le format 'PC' ci-dessous (catalogue
            # n°88), confirmé sans impact sur aucun autre format déjà pris en charge (aucune
            # ligne des 7 fichiers de référence, ni des autres formats du fichier LOIRET, n'a ce
            # mot comme Unité de commande ET un Conditionnement déjà reconnu).
            # Catalogue n°98 (2026-12-01) : généralisation à DEUX autres formats, où le même
            # "N" doit diviser `quantite` pour la même raison (le prix de commande ne couvre
            # qu'UN sous-niveau, pas le récipient extérieur entier) :
            #  - Conditionnement SANS aucun récipient nommé ('40X250G', juste un multiplicateur
            #    nu — `mot` est alors None) : `quantite` ne peut venir que de motor.RE_DOUBLE,
            #    seule source possible dans ce cas, donc N s'y retrouve directement.
            #  - Format triple (RE_CONTENANT_TRIPLE_PUIS_MULT_PC_SOUS_NIVEAU, ex: 'CT X 4 ST X
            #    50 PC 40 G') où l'Unité de commande ne nomme ni la pièce ni le récipient
            #    extérieur, mais le NIVEAU INTERMÉDIAIRE lui-même (ex: déjà 'SACHET') : le prix
            #    couvre alors ce sous-niveau (N1 sous-niveaux dans le récipient extérieur), pas
            #    le total. `m_n_mode` retient laquelle de ces deux lectures a été retenue (sinon
            #    None pour les formats déjà gérés avant cette règle) : les deux bypassent, plus
            #    bas, le même renommage générique de l'Unité de commande vers le récipient
            #    extérieur (déjà fait pour le format PC simple ci-dessous), qui serait erroné
            #    ici puisque l'Unité de commande désigne déjà le bon niveau.
            m_n = None
            m_n_mode = None
            base_cmd_norm_precoce2 = motor.normalise_texte(unite_cmd) if unite_cmd else None
            cmd_deja_a_la_piece = base_cmd_norm_precoce2 in (
                "unite", "unité", "pc", "piece", "pièce", "pce")
            if cmd_deja_a_la_piece and mot:
                m_n = (motor.RE_CONTENANT_MULTIPLIE.match(conditionnement)
                       or RE_CONTENANT_PUIS_MULT_PC.match(conditionnement))
                if m_n:
                    n_conteneurs = int(m_n.group(2) if m_n.re is RE_CONTENANT_PUIS_MULT_PC
                                        else m_n.group(1))
                else:
                    m_n = RE_CONTENANT_TRIPLE_PUIS_MULT_PC_SOUS_NIVEAU.match(conditionnement)
                    if m_n:
                        n_conteneurs = int(m_n.group(2)) * int(m_n.group(4))
                        m_n_mode = "piece"
            elif cmd_deja_a_la_piece and mot is None:
                m_n = motor.RE_DOUBLE.match(conditionnement)
                if m_n:
                    n_conteneurs = int(m_n.group(1))
            elif mot:
                m_triple = RE_CONTENANT_TRIPLE_PUIS_MULT_PC_SOUS_NIVEAU.match(conditionnement)
                if m_triple:
                    mot_int_norm = motor.normalise_texte(m_triple.group(3))
                    mot_int_canonique = "sachet" if mot_int_norm in ("st", "sts") else (
                        mot_int_norm[:-1] if (mot_int_norm.endswith("s") and len(mot_int_norm) > 1)
                        else mot_int_norm)
                    l_du_sous_niveau = motor.CONTENANT_ABREGE.get(
                        mot_int_canonique, mot_int_canonique.upper())
                    if base_cmd_norm_precoce2 == motor.normalise_texte(l_du_sous_niveau):
                        n_conteneurs = int(m_triple.group(2))
                        m_n = m_triple
                        m_n_mode = "sous_niveau"
            if m_n:
                if n_conteneurs > 0:
                    quantite = quantite / n_conteneurs
                else:
                    m_n = None
            if quantite and quantite > 0:
                r = motor.Resultat()

                # Garde-fou : une quantité par récipient inférieure à 1 gramme/1 mL est
                # physiquement improbable pour un produit alimentaire — signe quasi certain
                # d'une confusion d'unité dans le Conditionnement (GR écrit au lieu de KG, ou
                # ML au lieu de L). On ne recalcule rien automatiquement dans ce cas, on se
                # contente de signaler le Conditionnement lui-même.
                if quantite < 0.001:
                    r.flag_conditionnement = (
                        motor.COULEUR_RATIO_SUSPECT,
                        f"Le conditionnement ('{conditionnement}') indique une quantité de "
                        f"{quantite} {base} par récipient, ce qui est physiquement improbable "
                        "pour un produit alimentaire — probable confusion d'unité (GR écrit au "
                        "lieu de KG, ou ML au lieu de L). À vérifier avant de valider ; rien n'a "
                        "été recalculé automatiquement.")
                    return r

                ratio_prix = prix_cmd / prix_ref
                # Alignée sur motor.TOLERANCE_RATIO (2%, la tolérance standard du projet) —
                # c'était à tort 5% ici (0.05 * quantite), ce qui laissait passer en silence des
                # écarts entre 2% et 5% (ex: ratio=5 vs quantité réelle=4.8, 4% d'écart). Le
                # plancher absolu (0.05 kg/L) reste séparé : il évite de signaler un simple bruit
                # d'arrondi sur de très petites quantités, quel que soit le pourcentage retenu.
                tolerance_qte = max(0.05, motor.TOLERANCE_RATIO * quantite)

                # Format "CT X N PC QTY UNITE" (catalogue n°88) : le ratio confirme le poids
                # d'UNE pièce (quantite déjà divisée par N ci-dessus), pas le poids total du
                # récipient EXTÉRIEUR nommé ('mot', ex: 'ct'/'carton') — le produit est vendu/payé
                # à la pièce, pas au poids du carton entier. Contrairement au cas "Yaourt ... pot
                # carton (x48) 125 g" (règle n°44, via motor.RE_CONTENANT_MULTIPLIE), où le mot
                # trouvé ('pot') EST la pièce vendue (le renommer en Unité de commande est donc
                # correct), ici 'mot' ne désigne que l'EMBALLAGE extérieur : le reprendre en
                # Unité de commande serait trompeur (le prix ne couvre pas tout le carton, juste
                # une pièce). L'Unité de commande reste telle quelle (déjà à la pièce, catégorie
                # confirmée plus haut) — pas de renommage vers le récipient extérieur. Demandé le
                # 2026-11-30 (fichier LOIRET, ex. ligne 148 : 'ct x 10 pc 250 g', ratio = 2.23 ÷
                # 8.93 = 0.25, correspond exactement au poids d'UNE pièce, pas aux 2,5 kg du
                # carton de 10).
                #
                # L'Unité de référence (D), elle, ne devient 'PC' QUE si elle n'est pas déjà une
                # unité BPU valide (kg/L) — si D est déjà 'KG'/'L' (ex: 8,93€/kg, un prix de
                # référence tout à fait plausible pour le produit), elle reste inchangée, SANS
                # aucun signalement : K (prix au kg) et M (prix à la pièce) sont déjà cohérents
                # entre eux via le poids d'une pièce, rien à corriger. Erreur corrigée le
                # 2026-11-30 (la version précédente de cette règle forçait D vers 'PC' même dans
                # ce cas, alors que 'KG' était le bon choix — relevé par l'utilisatrice sur les
                # mêmes lignes 148/150/159... : "para isso estar certo a unite de referencia tem
                # que ser por quilo"). Même logique que le cas "ratio ≈ 1" juste en dessous, qui
                # ne force D vers 'PC' que si l'unité d'origine n'est pas déjà kg/L.
                if (m_n is not None
                        and (m_n.re is RE_CONTENANT_PUIS_MULT_PC or m_n_mode is not None)
                        and abs(ratio_prix - quantite) <= tolerance_qte):
                    r = motor.Resultat()
                    # Protège contre reconsidere_contenant_texte_libre (dernier recours générique
                    # plus bas) : sans ce signal, quand D reste KG/L (rien à afficher), un retour
                    # de Resultat() "vide" ne l'empêche PAS de reprendre sa propre recherche libre
                    # et d'écraser l'Unité de commande avec une conclusion moins précise — trouvé
                    # le 2026-11-30 (ligne 174, 'ct x 8 pc 1.12 kg' : le nombre "1.12" déjà utilisé
                    # ici est retrouvé une seconde fois par cette recherche libre, qui renomme
                    # alors l'Unité de commande vers 'CARTON' comme si de rien n'était).
                    r.ratio_pc_deja_confirme = True
                    # Formulation adaptée à la lecture retenue : "pièce individuelle" (cas
                    # d'origine + m_n_mode == "piece") ou "sous-niveau" (m_n_mode == "sous_niveau",
                    # ex: un sachet parmi plusieurs dans le carton — catalogue n°98). Aucun
                    # exemple réel connu à ce jour ne combine m_n_mode == "sous_niveau" avec une
                    # Unité de référence pas déjà kg/L (toutes les lignes validées l'ont déjà) —
                    # ce texte reste écrit correctement par anticipation, sans inventer de
                    # comportement non testé par ailleurs.
                    desc_niveau = ("ce sous-niveau du conditionnement" if m_n_mode == "sous_niveau"
                                    else "d'UNE pièce")
                    if base_ref_norm_precoce not in ("kg", "l", "litre"):
                        r.nouveau_d = "PC"
                        if base_ref_norm_precoce not in ("pc", "pièce", "piece", "unite", "unité"):
                            r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                            r.commentaire_d = (
                                f"Unité de référence changée de '{unite_ref}' vers 'PC' : le "
                                f"ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                                f"{round(ratio_prix, 3)}) correspond au poids {desc_niveau} du "
                                f"conditionnement ('{conditionnement}'), pas au poids total du "
                                f"récipient entier — le produit est vendu/payé par ce niveau.")
                        # Poids à l'unité de référence (E) : ne concerne que les unités comptées
                        # (D devenu 'PC' ci-dessus) — jamais une unité déjà au poids/volume (D
                        # resté 'KG'/'L'), où cette colonne n'a pas de sens (voir
                        # reconsidere_poids_piece_existant, même garde-fou).
                        if not poids_ref:
                            r.nouveau_e = round(quantite, 3)
                            r.explication_e = (
                                f"Poids à l'unité de référence renseigné à {round(quantite, 3)} "
                                f"{base} d'après le conditionnement ('{conditionnement}') : le "
                                f"ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                                f"{round(ratio_prix, 3)}) confirme ce poids pour {desc_niveau}.")
                    return r

                # Ratio ≈ 1 (prix de commande = prix de référence) avec une unité de référence
                # à la pièce : confirmé à plusieurs reprises sur des fichiers réels (ex: 'PIECE
                # DE 2KG', 'BARQUETTE DE 300G' dont le prix de référence et le prix de commande
                # sont identiques) — le produit est vendu et payé à la pièce/au récipient entier,
                # le conditionnement ne fait que PRÉCISER son poids, ce n'est pas un prix au
                # poids à recalculer. On renseigne juste le poids (E) si absent, sans toucher
                # K/L. Inclut aussi le cas où l'unité de référence d'ORIGINE est elle-même un
                # mot de récipient (ex: D='Barquette', pas une valeur BPU valide) : même
                # logique, sauf que D doit alors être corrigé vers 'PC' (couleur, car ce n'est
                # plus une simple nomenclature équivalente).
                # D déjà 'PC'/'pièce'/'unité', AVEC un poids à l'unité de référence (E) déjà
                # rempli, ET l'Unité de commande déjà dans la MÊME base que le conditionnement
                # (kg/L) : avant de forcer D vers cette base à partir du seul conditionnement
                # (plus bas), vérifier si le prix est déjà cohérent via ce poids connu (Prix de
                # référence ÷ E ≈ Prix de commande) — même famille que la règle n°95 (moteur
                # partagé) et n°97 (piece_carton_candidats), mais ici pour ce bloc générique, qui
                # ne le vérifiait pas du tout avant de forcer la conversion. Demandé le
                # 2026-12-01 (catalogue n°99, fichier LOIRET lignes 905/906/909/918/921/923,
                # ex: D='PC', E=0,14 kg, K=0,83€/pièce, Conditionnement '2,8kg', Unité de
                # commande déjà 'KG', Prix de commande 5,95€/kg — 0,83 ÷ 0,14 = 5,93€/kg, déjà
                # cohérent avec 5,95€/kg).
                if (base_ref_norm_precoce in ("pc", "piece", "pièce", "unite", "unité")
                        and poids_ref and prix_ref and base_cmd_norm_precoce == base):
                    try:
                        poids_ref_num = float(str(poids_ref).replace(",", "."))
                    except (TypeError, ValueError):
                        poids_ref_num = 0
                    if poids_ref_num > 0:
                        prix_par_base = prix_ref / poids_ref_num
                        if abs(prix_cmd - prix_par_base) <= motor.TOLERANCE_RATIO * prix_par_base:
                            r = motor.Resultat()
                            r.ratio_pc_deja_confirme = True
                            return r

                if ((base_ref_norm_precoce in ("pc", "pièce", "piece", "unite", "unité")
                     or base_ref_norm_precoce in _MOTS_CONTENANT_CONNUS)
                        and abs(ratio_prix - 1) <= motor.TOLERANCE_RATIO):
                    r = motor.Resultat()
                    r.nouveau_d = "PC"
                    if base_ref_norm_precoce not in ("pc", "pièce", "piece", "unite", "unité"):
                        r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                        r.commentaire_d = (
                            f"Unité de référence changée de '{unite_ref}' vers 'PC' : le prix "
                            f"de commande ({prix_cmd}) est égal au prix de référence "
                            f"({prix_ref}), le produit est vendu à la pièce/au récipient entier "
                            f"('{unite_ref}' n'est de toute façon pas une unité BPU valide). "
                            "(ratio Prix commande ÷ Prix référence = "
                            f"{prix_cmd} ÷ {prix_ref} = {round(ratio_prix, 3)}).")
                    # Normalise L vers le récipient nommé dans le conditionnement, si différent
                    # — sinon les deux restent incohérents entre eux sans raison (ex: 'UNITE'/
                    # 'PU' au lieu de 'PC'/'PIECE').
                    if mot:
                        l_novo = motor.CONTENANT_ABREGE.get(mot, mot.upper())
                        if motor.normalise_texte(l_novo) != motor.normalise_texte(unite_cmd):
                            r.nouveau_l = l_novo
                            # Abréviation déjà reconnue du bon récipient (ex: 'BQT' pour
                            # 'barquette') : uniformise en silence, pas une incohérence.
                            # Comparaison sur la forme canonique (voir
                            # abrege_deja_ecrit_resolu).
                            if abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd)) != l_novo:
                                r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
                                r.commentaire_l = (
                                    f"Unité de commande changée en '{l_novo}' d'après le "
                                    f"conditionnement ('{conditionnement}').")
                    if not poids_ref:
                        r.nouveau_e = round(quantite, 3)
                        r.explication_e = (
                            f"Poids à l'unité de référence renseigné à {round(quantite, 3)} "
                            f"{base} d'après le conditionnement ('{conditionnement}') : le prix "
                            f"de commande ({prix_cmd}) est égal au prix de référence ({prix_ref}), "
                            "le produit est donc vendu à la pièce/au récipient entier, pas au "
                            f"{base}. (ratio Prix commande ÷ Prix référence = "
                            f"{prix_cmd} ÷ {prix_ref} = {round(ratio_prix, 3)}).")
                    return r

                # La "Désignation fournisseur" confirme parfois une AUTRE quantité que celle
                # lue dans le Conditionnement (ex: Conditionnement 'PIECE DE 2,1 KG' saisi avec
                # les chiffres inversés, alors que la Désignation fournisseur dit '...1,2KGx6...'
                # et que le ratio Prix commande ÷ Prix référence vaut justement 1,2) : dans ce
                # cas, on fait confiance au ratio (confirmé par la désignation), pas au
                # Conditionnement, et on ne recalcule rien automatiquement.
                quantite_desig = None
                for qty_str, unite_str in RE_QUANTITE_DESIGNATION.findall(desig_fourn or ""):
                    if motor.base_depuis_unite(unite_str) != base:
                        continue
                    try:
                        quantite_desig = motor._nombre(qty_str) * motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()]
                    except (KeyError, ValueError):
                        continue
                    break

                if (quantite_desig and abs(quantite_desig - quantite) > tolerance_qte
                        and abs(ratio_prix - quantite_desig) <= max(0.05, 0.05 * quantite_desig)):
                    r.flag_conditionnement = (
                        motor.COULEUR_RATIO_SUSPECT,
                        f"Le conditionnement ('{conditionnement}') indique {round(quantite, 3)} "
                        f"{base}, mais le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ "
                        f"{prix_ref} = {round(ratio_prix, 3)}) correspond en fait à "
                        f"{round(quantite_desig, 3)} {base}, ce que confirme la désignation "
                        f"fournisseur ('{desig_fourn}'). Le conditionnement semble contenir une "
                        "erreur de saisie — à vérifier. Prix de référence non recalculé "
                        "automatiquement dans ce cas.")
                    return r

                # Si le ratio observé est un nombre ENTIER (différent de 1) mais ne correspond
                # pas à la quantité lue dans le Conditionnement, le ratio (basé sur M, toujours
                # considéré comme réel) est plus digne de confiance qu'un Conditionnement qui
                # semble incohérent avec lui — on ne divise pas automatiquement, on laisse un
                # commentaire sur le prix de commande pour qu'une personne vérifie le
                # Conditionnement. Le cas ratio = 1 est volontairement EXCLU de cette règle : il
                # correspond le plus souvent à une confusion kilo/récipient réel (ex: prix
                # donné par 'seau' recopié tel quel au lieu d'être divisé) — ce cas-là doit être
                # recalculé normalement plus bas (K = M ÷ quantité), pas juste signalé.
                ratio_entier = round(ratio_prix)
                if (ratio_entier != 0 and ratio_entier != 1
                        and abs(ratio_prix - ratio_entier) < 0.02
                        and abs(ratio_prix - quantite) > tolerance_qte):
                    # Avant de se contenter de signaler : si le conditionnement est justement
                    # écrit 'CONTENANT DE N X QTÉ UNITÉ' (ex: 'CARTON DE 9 X 500 GR') et que ce
                    # N littéral correspond exactement au ratio entier observé, le prix n'est
                    # pas incohérent — il est simplement donné par SOUS-paquet (ici 500 g), pas
                    # au kilo : l'unité de référence devient 'PC', le poids d'un sous-paquet
                    # (quantité totale ÷ N) renseigne E, et les prix restent intouchés (ils
                    # étaient déjà corrects pour cette lecture-là). motor.RE_DOUBLE (format bare
                    # 'NxQTÉ', sans aucun récipient nommé, ex: '6x2L') ajouté le 2026-12-01
                    # (catalogue n°99, fichier LOIRET ligne 272) : jusqu'ici ce format bare n'était
                    # testé que contre la quantité TOTALE (6x2L = 12L), jamais contre N seul (6),
                    # alors que le ratio pouvait confirmer que le prix de référence était déjà
                    # celui d'UNE pièce du lot (ici 2L), pas du litre.
                    m_mult = (RE_CONTENANT_PUIS_MULT.match(conditionnement)
                              or motor.RE_CONTENANT_MULTIPLIE.match(conditionnement)
                              or motor.RE_DOUBLE.match(conditionnement))
                    n_texte = None
                    if m_mult:
                        n_texte = int(m_mult.group(2) if m_mult.re is RE_CONTENANT_PUIS_MULT
                                      else m_mult.group(1))
                    if n_texte == ratio_entier:
                        poids_sous_paquet = round(quantite / ratio_entier, 3)
                        r.nouveau_d = "PC"
                        r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                        r.commentaire_d = (
                            f"Unité de référence changée de '{unite_ref}' vers 'PC' : le "
                            f"conditionnement ('{conditionnement}') décrit {ratio_entier} "
                            f"sous-paquets de {poids_sous_paquet} {base} chacun, et le ratio "
                            f"Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                            f"{round(ratio_prix, 3)}) confirme que le prix de référence est déjà "
                            "celui d'UN sous-paquet, pas du kilo. Prix inchangés.")
                        if not poids_ref:
                            r.nouveau_e = poids_sous_paquet
                        return r
                    r.couleur_m = motor.COULEUR_RATIO_SUSPECT
                    r.commentaire_m = (
                        f"Le ratio Prix commande ÷ Prix référence ({prix_cmd} ÷ {prix_ref} = "
                        f"{round(ratio_prix, 3)}) suggère une "
                        f"quantité réelle de {ratio_entier} {base} par récipient, alors que le "
                        f"conditionnement ('{conditionnement}') indique {round(quantite, 3)} "
                        f"{base}. Vérifiez si le conditionnement est correct avant de valider — "
                        "prix de référence non recalculé automatiquement dans ce cas.")
                    return r

                # Ratio qui ne correspond ni à 1 ni à la quantité TOTALE du conditionnement
                # ('CARTON DE 4 X 2,5 KG' = 10 kg), mais au SOUS-niveau lui-même (ici 2,5 kg) —
                # ET l'unité de commande déjà écrite ne nomme pas le récipient EXTÉRIEUR (ex:
                # 'SACH', pas 'CARTON') : la personne a vraisemblablement voulu désigner ce
                # sous-niveau (un sachet de 2,5 kg), pas le carton entier. Contrairement à la
                # règle ci-dessus (ratio_entier, qui détecte un sous-niveau compté EN PIÈCES et
                # bascule D en 'PC'), ici le sous-niveau est lui-même un POIDS/VOLUME : D reste
                # KG/L (toujours vendu au poids, juste par sachet plutôt que par carton entier),
                # seule l'unité de commande est en question. Le prix est déjà cohérent avec cette
                # lecture — on ne touche ni K ni L, on pose juste une question de vérification.
                # Demandé le 2026-11-30 (fichier LOIRET, lignes 50+, Conditionnement "Carton de 4
                # x 2,5 kg", Unité de commande 'SACH').
                m_sous_niveau = (RE_CONTENANT_PUIS_MULT.match(conditionnement)
                                 or RE_CONTENANT_PUIS_MULT_SACHET.match(conditionnement))
                if (m_sous_niveau and mot
                        and motor.normalise_texte(unite_cmd) != motor.normalise_texte(mot)):
                    _, _n_sous_texte, qty_sous_texte, unite_sous = m_sous_niveau.groups()
                    quantite_sous = round(
                        motor._nombre(qty_sous_texte) * motor.FACTEUR_VERS_KG_OU_L[unite_sous.lower()], 4)
                    tolerance_sous = max(0.05, motor.TOLERANCE_RATIO * quantite_sous)
                    if (abs(quantite_sous - quantite) > tolerance_qte
                            and abs(ratio_prix - quantite_sous) <= tolerance_sous):
                        # Cas particulier : RE_CONTENANT_PUIS_MULT_SACHET nomme TOUJOURS
                        # explicitement 'st'/'sachet(s)' au niveau intermédiaire (le mot est fixé
                        # dans le motif lui-même, voir sa définition) — contrairement au cas
                        # générique ci-dessus (RE_CONTENANT_PUIS_MULT, où seule la QUANTITÉ du
                        # sous-niveau est connue, jamais son nom), une Unité de commande déjà
                        # 'SACHET'/'ST' confirme ici TOTALEMENT cette lecture, rien à vérifier
                        # davantage. Demandé le 2026-12-01 (catalogue n°98, fichier LOIRET ligne
                        # 252 : "ct x 2 st x 2.5 kg", Unité de commande déjà 'SACHET').
                        if (m_sous_niveau.re is RE_CONTENANT_PUIS_MULT_SACHET
                                and motor.normalise_texte(unite_cmd) in ("sachet", "st")):
                            r.ratio_pc_deja_confirme = True
                            return r
                        r.couleur_l = motor.COULEUR_A_VERIFIER
                        r.commentaire_l = (
                            f"Prix déjà cohérent (ratio Prix commande ÷ Prix référence = "
                            f"{round(ratio_prix, 3)}) avec le sous-niveau du conditionnement "
                            f"('{conditionnement}' = {quantite_sous} {base} chacun), pas avec le "
                            f"récipient extérieur en entier ({round(quantite, 3)} {base}) — "
                            f"l'unité de commande ('{unite_cmd}') désigne-t-elle bien un seul "
                            f"de ces sous-niveaux ({quantite_sous} {base}) ? À vérifier, rien "
                            "n'est changé automatiquement.")
                        return r

                base_ref_norm = motor.normalise_texte(unite_ref)
                d_novo = base.upper()
                d_change = base_ref_norm not in ("kg", "l", "litre")

                # Avant de confirmer le passage en kg/L : si l'unité de référence d'origine
                # était déjà à la pièce, et que la Désignation (article ou fournisseur)
                # mentionne un poids PAR PIÈCE (ex: 'CHOUQUETTE CRÈME 18,5 GR') qui, divisé dans
                # le poids total du conditionnement ('CARTON DE 2,5 KG', qui ne donne qu'un
                # poids total, aucun compte), retombe sur le ratio Prix commande ÷ Prix
                # référence observé : l'unité de référence à la pièce était la bonne lecture, le
                # conditionnement ne révèle juste pas directement le nombre de pièces. Repris
                # pour l'instant seulement de la Désignation (pas du Conditionnement, qui a déjà
                # été examiné en vain par piece_carton_candidats()/determine_base_et_quantite()).
                if d_change:
                    for texte_desig in (designation, desig_fourn):
                        poids_piece_desig, base_poids_desig = extraire_quantite_designation_etendue(texte_desig)
                        if not poids_piece_desig or base_poids_desig != base:
                            continue
                        candidat_pieces = quantite / poids_piece_desig
                        if abs(ratio_prix - candidat_pieces) <= motor.TOLERANCE_RATIO * candidat_pieces:
                            r2 = motor.Resultat()
                            r2.nouveau_d = "PC"
                            if not poids_ref:
                                r2.nouveau_e = round(poids_piece_desig, 4)
                                r2.explication_e = (
                                    f"Le poids d'une pièce semble être {round(poids_piece_desig, 4)} "
                                    f"kg, d'après la désignation ('{texte_desig}').")
                            return r2

                nouveau_k = round(prix_cmd / quantite, 4)
                diff_relative = abs(nouveau_k - prix_ref) / prix_ref if prix_ref else abs(nouveau_k - prix_ref)
                # Alignée sur motor.TOLERANCE_RATIO (2%, la tolérance standard du projet) —
                # c'était à tort 5% ici, ce qui laissait passer en silence des écarts entre 2%
                # et 5% (ex: 'COLIS DE 2 X 2,2 KG' avec un ratio de 4.6 au lieu de 4.4, 4.5%
                # d'écart). En dessous de ce seuil, le prix de référence reste quasi identique
                # (arrondis, centimes) — ne rien changer évite de déranger pour rien.
                k_change = diff_relative > motor.TOLERANCE_RATIO
                # Unité de référence et Unité de commande D'ORIGINE déjà identiques (même mot,
                # ex: 'KG'='KG'), ET prix déjà égaux : rien d'ambigu à soulever — voir le même
                # garde-fou dans audit_general.py pour le détail (demandé par l'utilisatrice le
                # 2026-11-13, vu sur BPF Lot 11, Webgerest CD45).
                if abs(prix_ref - prix_cmd) < 0.005 and motor.normalise_texte(unite_cmd) == base_ref_norm:
                    k_change = False
                l_novo = motor.CONTENANT_ABREGE.get(mot, mot.upper()) if mot else None
                # Aucun récipient nommé ('6 x 1L'...), mais chaque unité fait exactement 1
                # kg/L : comme pour les produits à la pièce, on précise "LOT DE N" plutôt que de
                # laisser l'unité de commande telle quelle — confirmé sur fichiers réels (ex:
                # lait vendu en 'LOT DE 6' bouteilles de 1L chacune). SAUF si l'Unité de commande
                # ACTUELLE (avant toute correction) est déjà une abréviation reconnue d'un vrai
                # récipient de groupage (ex: 'C' pour 'carton') : ce n'est alors pas une unité
                # vague à préciser, juste une autre façon, déjà correcte, de nommer l'emballage
                # groupé — forcer "LOT DE N" à la place perdrait cette information sans raison.
                # Demandé le 2026-12-01 (catalogue n°99, fichier LOIRET ligne 271 : "6x1L",
                # Unité de commande déjà 'C' — "o carton está ok ser embalagem de grupo").
                if l_novo is None and not abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd)):
                    m_double = motor.RE_DOUBLE.match(conditionnement)
                    if m_double:
                        n_unites, qte_unite, _unite_texte = m_double.groups()
                        if abs(motor._nombre(qte_unite) - 1) < 0.01:
                            l_novo = f"LOT DE {int(n_unites)}"
                l_change = l_novo and motor.normalise_texte(l_novo) != motor.normalise_texte(unite_cmd)
                # Récipient d'une seule unité de référence (quantité = 1, ex: "SACHET DE 1 KG"
                # ou "BRIQUE DE 1 L"), ET prix déjà cohérent (pas besoin de k_change), ET unité
                # de commande déjà identique à l'unité de référence ('KG'='KG', 'L'='L') : rien
                # à corriger dans aucun sens, que l'unité de commande actuelle soit déjà le nom
                # du récipient (laissé tel quel) ou encore la seule unité de mesure (pas la peine
                # de proposer le récipient) — un contenant d'UNE unité ne groupe rien, nommer le
                # récipient n'apporte aucune information de plus que l'unité de mesure déjà là.
                # Règle symétrique demandée explicitement le 2026-11-09 ("vale pra os dois
                # lados"), confirmée après avoir montré le contre-exemple 'SACHET DE 1 KG' (déjà
                # suggéré dans les fichiers de référence) : la même règle s'applique aux deux,
                # les totaux de non-régression sont mis à jour en conséquence.
                if (l_change and not k_change and abs(quantite - 1) < 0.01
                        and motor.normalise_texte(unite_ref) == motor.normalise_texte(unite_cmd)):
                    l_change = False
                l_change_silencieux = False
                if l_change and mot:
                    # L'unité de commande actuelle est déjà une abréviation reconnue du BON
                    # récipient (ex: 'BQT' pour 'barquette') — pas une incohérence, juste une
                    # autre façon d'écrire la même chose : on uniformise vers le mot en entier,
                    # mais silencieusement (pas de couleur/commentaire pour une simple réécriture).
                    # Comparaison sur la forme canonique (voir abrege_deja_ecrit_resolu) :
                    # accepte aussi deux abréviations différentes du même contenant.
                    if (abrege_deja_ecrit_resolu(motor.normalise_texte(unite_cmd))
                            == motor.CONTENANT_ABREGE.get(mot, mot.upper())):
                        l_change_silencieux = True

                r.nouveau_d = d_novo
                if d_change:
                    r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                    r.commentaire_d = (
                        f"Unité de référence changée de '{unite_ref}' vers '{d_novo}' : le "
                        f"conditionnement ('{conditionnement}') décrit un récipient, pas "
                        "directement une unité de mesure.")

                if k_change:
                    r.nouveau_k = nouveau_k
                    r.couleur_k = motor.COULEUR_RATIO_SUSPECT
                    qte_affichee = round(quantite, 6) if quantite < 1 else round(quantite, 3)
                    # Deux lectures possibles, on ne sait pas laquelle est la bonne (ni quel
                    # champ a l'erreur) : soit le Prix de commande couvre tout le conditionnement
                    # et le Prix de référence doit être divisé par la quantité, soit le Prix de
                    # référence est déjà correct et c'est le Prix de commande qui devrait être
                    # multiplié par la quantité — demandé par l'utilisateur le 2026-11-10, pour
                    # ne pas affirmer une seule direction de correction sans savoir laquelle des
                    # deux valeurs est fautive.
                    r.commentaire_k = (
                        f"Incohérence : Prix de référence ({formate_prix(prix_ref)}€) ≠ Prix "
                        f"de commande ({formate_prix(prix_cmd)}€) ÷ quantité du conditionnement "
                        f"('{conditionnement}' = {qte_affichee} {base}). Deux lectures "
                        f"possibles : Prix de référence = {formate_prix(nouveau_k)}€ "
                        f"({formate_prix(prix_cmd)}€ ÷ {qte_affichee} {base}), ou Prix de "
                        f"commande = {formate_prix(prix_ref * quantite)}€ "
                        f"({formate_prix(prix_ref)}€ × {qte_affichee}) — à vérifier, rien "
                        f"n'est modifié automatiquement. (ratio = {round(ratio_prix, 3)}).")
                    # 3e piste : le ratio réel colle à un AUTRE entier que celui lu dans le
                    # Conditionnement — signe possible que c'est le Conditionnement lui-même
                    # qui est faux/périmé (pas les prix). Demandé par l'utilisatrice le
                    # 2026-11-13 (LOGIFRAIS Lot 13, lignes 12-18) pour expliquer explicitement
                    # d'où vient l'ambiguïté plutôt que de juste proposer deux prix sans dire
                    # pourquoi.
                    entier_proche = round(ratio_prix)
                    if (entier_proche >= 1
                            and abs(ratio_prix - entier_proche) <= motor.TOLERANCE_RATIO * entier_proche
                            and abs(entier_proche - quantite) > 0.01):
                        r.commentaire_k += (
                            f" Autre piste : le ratio réel ({round(ratio_prix, 3)}) colle "
                            f"plutôt à {entier_proche}, pas à {qte_affichee} — c'est peut-être "
                            f"le Conditionnement qui devrait indiquer {entier_proche}.")
                    if mot in ("piece", "pièce"):
                        # 'piece' générique (pas un vrai récipient nommé) : l'incohérence peut
                        # aussi bien venir d'une Unité de référence mal choisie (l'article est
                        # peut-être vendu à la pièce, pas au kg/L) que d'un prix de référence
                        # erroné — les deux pistes sont à vérifier, pas seulement le prix.
                        r.commentaire_k += (
                            f" Autre piste : vendu à la pièce ? L'Unité de référence "
                            f"('{unite_ref}') devrait alors devenir 'PC', pas le prix.")

                if l_change:
                    r.nouveau_l = l_novo
                    if not l_change_silencieux:
                        r.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
                        r.commentaire_l = (
                            f"Unité de commande changée en '{l_novo}' d'après le conditionnement "
                            f"('{conditionnement}').")

                # Le ratio a confirmé la quantité du Conditionnement (pas de k_change) : le prix
                # confirme déjà que l'Unité de commande (nouvelle ou déjà correcte) correspond au
                # Conditionnement — la vérification finale indépendante (qui ne compare qu'au
                # texte de la Désignation, sans connaître le prix) n'a pas à ajouter un
                # avertissement par-dessus. Demandé le 2026-11-30 (catalogue n°96, ex. lignes
                # 191/194 : 'BOITE' confirmé par 'bt x 57 pc 14 g' + le prix, peu importe qu'un
                # mot différent — 'plateau' — apparaisse dans la Désignation).
                if not k_change:
                    r.ratio_pc_deja_confirme = True
                return r  # coherent ou signalé ci-dessus — D/K/L déjà tranchés ici
        else:
            # Conditionnement non reconnu par determine_base_et_quantite (ex: 'sac de 450
            # gx12', un multiplicateur collé à l'unité que ce motif ne prévoit pas) : la
            # question "D est-il une unité BPU valide" ne dépend pourtant pas de cette analyse
            # du Conditionnement — seulement d'une comparaison directe Prix de référence/Prix
            # de commande (même test que ci-dessus, plus haut dans ce bloc). Sans ce repli, le
            # même cas exact (D='SAC'/'COLIS'/'BOITE', ratio = 1) restait signalé ou pas selon
            # que le Conditionnement se laisse analyser ou non — une incohérence trouvée par
            # l'utilisatrice ("tem sac que tem alarme e outros não"). Demandé le 2026-12-01
            # (catalogue n°110, fichier LOIRET ligne 481 : Conditionnement 'sac de 450 gx12',
            # D='SAC', K=M=2.02€ — jamais signalé, contrairement à la ligne 475 toute proche,
            # structurellement identique mais avec un Conditionnement reconnu).
            #
            # Exclut le cas où le Conditionnement décrit un NOMBRE DE PIÈCES reconnu (ex: 'Seau
            # de 75 pièces', 'Colis de 4 x 10 pièces') : ce cas est mieux traité plus loin, par
            # le moteur partagé (motor.traite_ligne, branche PACKAGE_TYPES) — message plus
            # précis ("reprend le contenant d'origine", prix par pièce). Sans cette exclusion,
            # ce repli interceptait le cas AVANT que le moteur partagé ne soit jamais appelé,
            # remplaçant son message par le générique ci-dessous — régression trouvée en
            # validant (fichier MDC_IMPORT_MARCHE, lignes 138-141).
            if motor.extraire_nombre_pieces(conditionnement) is None:
                ratio_prix_repli = prix_cmd / prix_ref
                if ((base_ref_norm_precoce in ("pc", "piece", "pièce", "unite", "unité")
                     or base_ref_norm_precoce in _MOTS_CONTENANT_CONNUS)
                        and abs(ratio_prix_repli - 1) <= motor.TOLERANCE_RATIO
                        and base_ref_norm_precoce not in ("pc", "pièce", "piece", "unite", "unité")):
                    r = motor.Resultat()
                    r.nouveau_d = "PC"
                    r.couleur_d = motor.COULEUR_UNITE_TRANSFORMEE
                    r.commentaire_d = (
                        f"Unité de référence changée de '{unite_ref}' vers 'PC' : le prix "
                        f"de commande ({prix_cmd}) est égal au prix de référence "
                        f"({prix_ref}), le produit est vendu à la pièce/au récipient entier "
                        f"('{unite_ref}' n'est de toute façon pas une unité BPU valide). "
                        "(ratio Prix commande ÷ Prix référence = "
                        f"{prix_cmd} ÷ {prix_ref} = {round(ratio_prix_repli, 3)}).")
                    return r

    # Compte nu abrégé ('Pot ind x24pc', 'x24pc'... — voir RE_MULTIPLICATEUR_BARE) quand
    # l'unité de référence est déjà à la pièce/l'unité ET qu'un poids par pièce est déjà connu
    # (poids_ref, rempli par le prétraitement depuis la Désignation) : avant de laisser le
    # reste du moteur partagé convertir D en KG (branche 'unite'/'piece' de
    # motor.traite_ligne, qui ne reconnaît pas ce format et suppose à tort un prix au poids —
    # aucune règle nulle part ne compare au nombre de pièces dans ce cas), on vérifie d'abord
    # si le ratio confirme plutôt N pièces. Si oui : D reste 'PC', rien n'est renommé
    # automatiquement, on pose juste une question de vérification sur l'unité de commande (le
    # contenant pourrait désigner UNE pièce ou le groupe de N — on ne sait pas lequel, donc on
    # ne devine rien). Demandé le 2026-11-13 (LOGIFRAIS Lot 13, lignes 5-6 : 'Pot ind x24pc',
    # ratio 23.88 ≈ 24, Unité de commande 'POT').
    if (motor.normalise_texte(unite_ref) in ("pc", "piece", "pièce", "unite", "unité")
            and poids_ref and prix_ref and prix_cmd):
        m_bare_pc = RE_MULTIPLICATEUR_BARE.match(conditionnement or "")
        if m_bare_pc:
            n_bare_pc = int(m_bare_pc.group(2))
            ratio_pc = prix_cmd / prix_ref
            if n_bare_pc > 1 and abs(ratio_pc - n_bare_pc) <= motor.TOLERANCE_RATIO * n_bare_pc:
                r = motor.Resultat()
                r.couleur_l = motor.COULEUR_A_VERIFIER
                r.commentaire_l = (
                    f"Unité de référence ('{unite_ref}') et Conditionnement "
                    f"('{conditionnement}') cohérents avec le prix : le ratio Prix commande ÷ "
                    f"Prix référence ({round(ratio_pc, 3)}) correspond exactement aux "
                    f"{n_bare_pc} unités du conditionnement — rien à corriger côté prix. Mais "
                    f"l'unité de commande ('{unite_cmd}') désigne-t-elle bien ce groupe de "
                    f"{n_bare_pc}, ou une seule unité ? À vérifier, rien n'est changé "
                    "automatiquement.")
                return r

    alias = ALIAS_UNITE_REF.get(motor.normalise_texte(unite_ref))
    resultat = motor.traite_ligne(alias or unite_ref, poids_ref, designation, conditionnement,
                                   unite_cmd, prix_ref, prix_cmd)
    if alias:
        for attribut in ("commentaire_d", "commentaire_k", "commentaire_l", "commentaire_m"):
            texte = getattr(resultat, attribut)
            if texte:
                setattr(resultat, attribut, texte.replace(f"'{alias}'", f"'{unite_ref}'"))
    reconsidere_contenant_seul_deja_coherent(resultat, unite_ref, unite_cmd, conditionnement,
                                              prix_ref, prix_cmd)
    reconsidere_prix_inexplique(resultat, unite_ref, conditionnement, unite_cmd, prix_ref, prix_cmd,
                                 designation, desig_fourn)
    reconsidere_recipient_de_1_unite(resultat, unite_ref, unite_cmd, conditionnement)
    reconsidere_ratio_un_contre_contenant(resultat, unite_ref, unite_cmd, conditionnement, prix_ref, prix_cmd)
    reconsidere_contenant_nombre_pieces(resultat, unite_ref, conditionnement)
    return resultat


def reconsidere_contenant_seul_deja_coherent(resultat, unite_ref, unite_cmd, conditionnement,
                                              prix_ref, prix_cmd):
    """Voir audit_general.py pour le détail complet — même correction, même raison (demandé
    par l'utilisatrice le 2026-11-13, vu sur POMONA Lot 7, Webgerest CD45, ligne 60). Quand
    motor.traite_ligne (branche PACKAGE_TYPES) a posé 'PC' + un prix par pièce suggéré à partir
    d'une Unité de référence qui est elle-même un mot de récipient, et que l'Unité de commande
    D'ORIGINE disait déjà EXACTEMENT le même mot avec le même prix des deux côtés : annule la
    suggestion de prix (rien d'incohérent, cohérent par construction) et la remplace par une
    simple question sur l'Unité de référence, sans rien changer."""
    if resultat.nouveau_d != "PC" or resultat.nouveau_k is None:
        return
    if not unite_cmd or motor.normalise_texte(unite_cmd) != motor.normalise_texte(unite_ref):
        return
    if prix_ref is None or prix_cmd is None or abs(prix_ref - prix_cmd) > 0.005:
        return
    resultat.nouveau_d = None
    resultat.nouveau_k = None
    resultat.couleur_k = None
    resultat.commentaire_k = None
    # 'unite_ref' (pas None) : empêche les règles suivantes de la chaîne (ex:
    # reconsidere_mot_litteral_non_reconnu, qui ne vérifie QUE 'nouveau_l is not None') de
    # proposer quand même un remplacement officiel sur l'Unité de commande — texte identique à
    # l'original, donc rien à voir ni à écrire de nouveau, juste un verrou.
    resultat.nouveau_l = unite_ref
    resultat.couleur_l = None
    resultat.commentaire_l = None
    resultat.couleur_d = motor.COULEUR_A_VERIFIER
    n = motor.extraire_nombre_pieces(conditionnement)
    suggestion = (f"'PAQUET' (avec Nombre de pièces renseigné à {n}) serait peut-être plus "
                  f"précis que de garder '{unite_ref}' tel quel" if n else
                  f"'PC'/'KG'/'L' serait peut-être plus précis que de garder '{unite_ref}' tel "
                  "quel")
    resultat.commentaire_d = (
        f"Unité de référence et Unité de commande identiques ('{unite_ref}'), avec le même "
        f"prix des deux côtés ({formate_prix(prix_ref)}€) — cohérent, rien à corriger côté "
        f"prix. Mais le Conditionnement ('{conditionnement}') pourrait justifier une unité "
        f"plus précise : {suggestion} — êtes-vous sûr(e) que '{unite_ref}' est la bonne unité "
        "de référence ? Rien n'est changé automatiquement.")


def reconsidere_contenant_nombre_pieces(resultat, unite_ref, conditionnement):
    """Cas 'nombre de pièces' du moteur de base (ex: œufs, 'Colis de 60 pièces') : l'unité de
    commande reprend telle quelle l'ancienne unité de référence ('Poche', 'Carton'...) au lieu
    du récipient réellement nommé dans le conditionnement ('Colis'). Si le conditionnement
    nomme clairement un récipient reconnu, on le préfère à ce texte recopié."""
    if resultat.nouveau_d != "PC" or resultat.nouveau_l != unite_ref:
        return
    mot = mot_contenant_dans_conditionnement(conditionnement)
    if not mot:
        return
    l_novo = motor.CONTENANT_ABREGE.get(mot, mot.upper())
    if motor.normalise_texte(l_novo) == motor.normalise_texte(unite_ref):
        return
    resultat.nouveau_l = l_novo
    resultat.commentaire_l = (
        f"Unité de commande précisée en '{l_novo}' d'après le conditionnement "
        f"('{conditionnement}'), plutôt que l'ancienne unité de référence ('{unite_ref}').")


def reconsidere_ratio_un_contre_contenant(resultat, unite_ref, unite_cmd, conditionnement, prix_ref, prix_cmd):
    """Cas 'SAC KRAFT DE 5 KG' avec K = M (ratio = 1) : le motif propre échoue (mot en trop),
    donc determine_base_et_quantite() ne l'a pas recalculé, et le ratio ≈ 1 fait que le
    correcteur d'origine se contente de relabelliser l'unité de commande vers KG/L, sans
    remarquer que le conditionnement suggère une quantité (5 kg) totalement différente du
    ratio observé (1). On cherche cette quantité en texte libre, et si elle contredit
    nettement le ratio, on remplace le relabel par un signalement clair du prix incohérent —
    SAUF quand l'unité de commande d'origine était dans une base physiquement DIFFÉRENTE de
    l'unité de référence (ex: D='KG', L='L') : dans ce cas, le relabel (vers le récipient,
    ex: 'SACHET') corrige une vraie incohérence physique et doit être gardé, même si le prix
    est EN PLUS signalé comme suspect."""
    base_cible = motor.normalise_texte(unite_ref)
    if base_cible not in ("kg", "l", "litre") or not conditionnement or not prix_ref or not prix_cmd:
        return
    ratio_observe = prix_cmd / prix_ref
    if abs(ratio_observe - 1) > motor.TOLERANCE_RATIO:
        return  # ce cas ne concerne que K = M

    base_cmd = motor.normalise_texte(unite_cmd) if unite_cmd else None
    base_cmd = "kg" if base_cmd == "kg" else ("l" if base_cmd in ("l", "litre") else None)
    # Ne garde le relabel que si l'unité de commande d'ORIGINE était dans l'AUTRE base kg/L
    # (vraie incompatibilité physique, ex: D='KG' et L='L' d'origine). Si elle n'était ni kg
    # ni L (ex: déjà 'POCHE', pas reconnue proprement par recipient_conditionnement à cause
    # d'un format inhabituel), on garde l'ancien comportement (annule le relabel, signale
    # juste le prix) plutôt que de la remplacer par 'KG'/'L' au passage.
    annule_relabel = base_cmd is None or base_cmd == base_cible

    # Calibre/poids approximatif ou variable d'une pièce à l'autre (ex: '110g environ',
    # 'calibres 90 et 110g') : ne décrit pas une quantité totale, et quand l'unité de commande
    # est déjà dans la même base que l'unité de référence, ratio ≈ 1 est justement le résultat
    # ATTENDU (achat au poids) — rien à signaler, ce nombre ne doit pas être traité comme une
    # quantité à multiplier.
    if base_cmd == base_cible and RE_QUANTITE_APPROXIMATIVE.search(conditionnement):
        return

    # D'abord un multiplicateur explicite devant un mot de récipient en texte libre (ex: '4
    # barquettes de 400g'), sinon un simple nombre + unité isolé.
    candidats_libres = []
    for n_str, qty_str, unite_str in RE_MULTIPLICATEUR_CONTENANT_LIBRE.findall(conditionnement):
        try:
            candidats_libres.append((
                motor._nombre(qty_str) * motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()] * int(n_str),
                unite_str))
        except (KeyError, ValueError):
            continue
    if not candidats_libres:
        for qty_str, unite_str in motor.RE_LIBRE.findall(conditionnement):
            try:
                candidats_libres.append((
                    motor._nombre(qty_str) * motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()],
                    unite_str))
            except (KeyError, ValueError):
                continue

    candidats_pertinents = [
        quantite for quantite, unite_str in candidats_libres
        if motor.base_depuis_unite(unite_str) == ("kg" if base_cible == "kg" else "l") and quantite > 0]

    # Si au moins un nombre du texte CONFIRME déjà le ratio (ex: 'SACHET DE 1 KG, PIECE DE 120
    # GR' — le '1 KG' confirme, le '120 GR' n'est qu'un détail par pièce qu'il ne faut pas
    # traiter comme une quantité totale contredisant le premier) : rien à signaler. On en
    # profite pour préciser l'unité de commande avec le récipient nommé dans le texte (même
    # recherche que reconsidere_contenant_nombre_pieces, insensible aux virgules), si elle
    # n'était encore qu'un simple rappel de la base kg/L.
    if any(abs(quantite - 1) <= motor.TOLERANCE_RATIO for quantite in candidats_pertinents):
        if base_cmd == base_cible:
            mot = mot_contenant_dans_conditionnement(conditionnement)
            if mot:
                l_novo = motor.CONTENANT_ABREGE.get(mot, mot.upper())
                if motor.normalise_texte(l_novo) != motor.normalise_texte(unite_cmd):
                    resultat.nouveau_l = l_novo
                    resultat.couleur_l = motor.COULEUR_UNITE_TRANSFORMEE
                    resultat.commentaire_l = (
                        f"Unité de commande précisée en '{l_novo}' d'après le conditionnement "
                        f"('{conditionnement}').")
        return

    # Aucun nombre ne confirme le ratio : on signale avec le PREMIER trouvé (comportement
    # d'origine, inchangé).
    for quantite in candidats_pertinents:
        if abs(quantite - 1) > motor.TOLERANCE_RATIO:
            if annule_relabel:
                resultat.nouveau_l = None
                resultat.couleur_l = None
                resultat.commentaire_l = None
            resultat.couleur_m = motor.COULEUR_RATIO_SUSPECT
            resultat.commentaire_m = (
                f"Le conditionnement ('{conditionnement}') suggère {round(quantite, 3)} "
                f"{base_cible}, ce qui voudrait dire que le prix de commande ({prix_cmd}) "
                f"devrait valoir environ {round(prix_ref * quantite, 4)} (soit {round(quantite, 3)} "
                f"fois le prix de référence {prix_ref}) — au lieu de ça il est identique au prix "
                "de référence (ratio = 1). Un des deux prix semble incorrect — à vérifier "
                "manuellement.")
            return


def recipient_est_exactement_1_unite(conditionnement, base_cible):
    """Vrai si le Conditionnement décrit un récipient contenant EXACTEMENT 1 unité de base
    (ex: 'SACHET DE 1 KG', 'BARQUETTE DE 1 L')."""
    if not conditionnement:
        return False
    m = motor.RE_TYPE.match(conditionnement)
    if not m:
        return False
    _mot, qty, unite = m.groups()
    if motor.base_depuis_unite(unite) != base_cible:
        return False
    return abs(motor._nombre(qty) - 1) < 0.01


def reconsidere_recipient_de_1_unite(resultat, unite_ref, unite_cmd, conditionnement):
    """Quand le récipient contient EXACTEMENT 1 kg/L et que l'unité de commande était DÉJÀ
    dans la MÊME base que l'unité de référence (ex: les deux en kg), les deux conventions
    (garder KG/L, ou préciser le récipient) sont aussi valables l'une que l'autre — ce n'est
    pas une incohérence à signaler. Si l'unité de commande était dans une base DIFFÉRENTE
    (kg vs L), en revanche, ce n'était pas qu'une question de convention mais une vraie
    incohérence physique que le récipient vient de corriger — on ne l'annule pas."""
    if resultat.couleur_l is None or not resultat.nouveau_l:
        return
    base_cible = motor.normalise_texte(unite_ref)
    base_cible = "kg" if base_cible == "kg" else ("l" if base_cible in ("l", "litre") else None)
    base_cmd = motor.normalise_texte(unite_cmd)
    base_cmd = "kg" if base_cmd == "kg" else ("l" if base_cmd in ("l", "litre") else None)
    if not base_cible or base_cmd != base_cible:
        return
    if recipient_est_exactement_1_unite(conditionnement, base_cible):
        resultat.nouveau_l = None
        resultat.couleur_l = None
        resultat.commentaire_l = None


RE_CONTENANT_PIECES_SEULEMENT = re.compile(
    rf"^\s*({_MOTS_REGEX})s?\s+{_MOT_QUALIFICATIF}(?:de\s+)?(\d+)\s*{_MOT_COMPTAGE_FINAL}\s*$", re.I)

# Compte NU, sans aucun poids/volume dans le Conditionnement lui-même : un mot de récipient
# optionnel (ex: 'Carton x6Bt', 'Colis x6Bt'), ou rien du tout (ex: 'x6bt', déjà résolu en
# 'CARTON' par le prétraitement des fichiers Webgerest CD45 — voir
# pretraitement_a_formater.py), suivi de 'x<N>' puis un code abrégé quelconque (bt, pc...),
# jamais utilisé ici (seul N compte). Le poids/volume PAR UNITÉ, lui, ne vient alors que de la
# Désignation (ex: '... 1L', '... 750mL') — voir son usage dans reconsidere_prix_inexplique.
# Demandé le 2026-11-13 (LOGIFRAIS Lot 13, lignes 8/30/40).
RE_MULTIPLICATEUR_BARE = re.compile(
    rf"^\s*(?:({_MOTS_REGEX})s?\s+{_MOT_QUALIFICATIF})?x\s*(\d+)\s*[a-zà-ÿ]*\.?\s*$", re.I)

# "LOT DE N PIECES" (ex: yaourts vendus en lot de 2/4/6/8) : même logique que ci-dessus, mais
# "lot" n'est volontairement PAS un récipient physique (pas dans _MOTS_REGEX) — c'est un
# simple marqueur de comptage, jamais un nom à reprendre tel quel dans l'unité de commande
# (voir le marqueur spécial 'lot' dans piece_carton_candidats()).
RE_LOT_PIECES_SEULEMENT = re.compile(r"^\s*lots?\s+(?:de\s+)?(\d+)\s*pi[eè]ces?\s*$", re.I)

# Détecte 'LOT DE N' écrit tel quel en unité de commande (toutes origines confondues — piece_
# carton_candidats, le relabel kg/L 'N x 1kg/1L'...) : l'unité de commande elle-même ne garde
# que 'LOT' (le nombre n'est pas vraiment une unité), et le nombre est reporté au début du
# Conditionnement à la place (voir le point d'écriture de L dans audite_fournisseur).
RE_LOT_DE_N_UNITE_CMD = re.compile(r"^lot\s+de\s+(\d+)$", re.I)

# Multiplicateur explicite devant un mot de récipient, n'importe où dans un texte libre non
# structuré (ex: 'sous-atmosphère - 4 barquettes de 400g') — contrairement aux motifs stricts
# ci-dessus (ancrés en ^...$), celui-ci sert à la recherche de dernier recours dans
# reconsidere_prix_inexplique(), sur du texte qui ne respecte aucun format propre.
RE_MULTIPLICATEUR_CONTENANT_LIBRE = re.compile(
    rf"(\d+)\s*(?:{_MOTS_REGEX})s?\s+de\s+([\d,.]+)\s*({_UNITES_REGEX})", re.I)

# Même idée, mais pour le format "CONTENANT NxPOIDS[/POIDS2]UNITÉ" (compte collé au 'x', ex:
# 'Barquette 25x130gr', 'Barquette 10x140/150gr') — ordre inverse de
# RE_MULTIPLICATEUR_CONTENANT_LIBRE (ici le compte vient AVANT le poids, pas après "de"). Pas
# ancré en fin de chaîne (comme RE_CONTENANT_PUIS_MULT) : un 'env'/'environ' qui suit ne casse
# donc rien, cette recherche en texte libre l'ignore simplement. Le 2e poids (optionnel) gère
# une fourchette ('140/150gr' : une pièce pèse entre 140 et 150g) — les DEUX bornes deviennent
# des candidats séparés, le reste du code essaie chacune contre le ratio observé plutôt que de
# deviner une moyenne. Demandé le 2026-11-13 (LOGIFRAIS Lot 13, lignes 45/46/52).
RE_MULTIPLICATEUR_CONTENANT_X_LIBRE = re.compile(
    rf"(?:{_MOTS_REGEX})s?\s+{_MOT_QUALIFICATIF}(\d+)\s*x\s*([\d,.]+)(?:\s*[/-]\s*([\d,.]+))?"
    rf"\s*({_UNITES_REGEX})\b", re.I)

# Même chose, ordre "CONTENANT (de)? POIDS[/POIDS2]UNITÉ x N" (poids avant le compte, ex: 'POT
# de 500 g x 5') — symétrique de RE_CONTENANT_POIDS_PUIS_X, mais en texte libre (pas ancré).
RE_MULTIPLICATEUR_CONTENANT_X_LIBRE_INVERSE = re.compile(
    rf"(?:{_MOTS_REGEX})s?\s+(?:de\s+)?([\d,.]+)(?:\s*[/-]\s*([\d,.]+))?\s*({_UNITES_REGEX})"
    rf"\s*x\s*(\d+)\b", re.I)

# Fourchette de poids/volume (ex: 'PIECE DE 1,5 A 2,5 KG', '1-3KG') — poids variable d'une
# pièce à l'autre, précisé par une plage plutôt qu'un nombre unique.
RE_PLAGE_LIBRE = re.compile(rf"([\d,.]+)\s*(?:[aà]|-)\s*([\d,.]+)\s*({_UNITES_REGEX})\b", re.I)

# Calibre/poids approximatif ou variable d'une pièce à l'autre (ex: '110g environ', '100g et
# plus', 'calibres 90 et 110g') — décrit la taille indicative d'UNE pièce, pas une quantité
# totale à multiplier (voir reconsidere_prix_inexplique).
RE_QUANTITE_APPROXIMATIVE = re.compile(r"\benviron\b|\bet\s+plus\b|^\s*calibres?\b", re.I)


def _cherche_candidats_quantite_libre(texte, base_cible):
    """Cherche, dans un texte libre (Conditionnement OU Désignation), toute quantité
    exploitable dans la base visée (kg/L) : d'abord une fourchette ('1,5 A 2,5 KG'), puis un
    multiplicateur devant un mot de récipient ('4 barquettes de 400g'), puis un simple nombre
    + unité isolé. Renvoie (candidats, plage) où 'plage' est (basse, haute) si une fourchette a
    été trouvée (sinon None) et 'candidats' la liste des quantités uniques trouvées."""
    if not texte:
        return [], None
    m_plage = RE_PLAGE_LIBRE.search(texte)
    if m_plage:
        borne_basse, borne_haute, unite_str = m_plage.groups()
        if motor.base_depuis_unite(unite_str) == ("kg" if base_cible == "kg" else "l"):
            try:
                facteur = motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()]
                basse = motor._nombre(borne_basse) * facteur
                haute = motor._nombre(borne_haute) * facteur
                return [], (min(basse, haute), max(basse, haute))
            except (KeyError, ValueError):
                pass

    candidats = []
    for n_str, qty_str, unite_str in RE_MULTIPLICATEUR_CONTENANT_LIBRE.findall(texte):
        if motor.base_depuis_unite(unite_str) != ("kg" if base_cible == "kg" else "l"):
            continue
        try:
            candidats.append(motor._nombre(qty_str) * motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()]
                              * int(n_str))
        except (KeyError, ValueError):
            continue
    for n_str, qty_str, qty2_str, unite_str in RE_MULTIPLICATEUR_CONTENANT_X_LIBRE.findall(texte):
        if motor.base_depuis_unite(unite_str) != ("kg" if base_cible == "kg" else "l"):
            continue
        try:
            facteur = motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()] * int(n_str)
            candidats.append(motor._nombre(qty_str) * facteur)
            if qty2_str:
                candidats.append(motor._nombre(qty2_str) * facteur)
        except (KeyError, ValueError):
            continue
    for qty_str, qty2_str, unite_str, n_str in RE_MULTIPLICATEUR_CONTENANT_X_LIBRE_INVERSE.findall(texte):
        if motor.base_depuis_unite(unite_str) != ("kg" if base_cible == "kg" else "l"):
            continue
        try:
            facteur = motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()] * int(n_str)
            candidats.append(motor._nombre(qty_str) * facteur)
            if qty2_str:
                candidats.append(motor._nombre(qty2_str) * facteur)
        except (KeyError, ValueError):
            continue
    if not candidats:
        for qty_str, unite_str in motor.RE_LIBRE.findall(texte):
            if motor.base_depuis_unite(unite_str) != ("kg" if base_cible == "kg" else "l"):
                continue
            try:
                candidats.append(motor._nombre(qty_str) * motor.FACTEUR_VERS_KG_OU_L[unite_str.lower()])
            except (KeyError, ValueError):
                continue
    return [c for c in candidats if c > 0], None


def reconsidere_prix_inexplique(resultat, unite_ref, conditionnement, unite_cmd, prix_ref,
                                 prix_cmd, designation=None, desig_fourn=None):
    """Quand le BPU est au kg/L et que rien dans le conditionnement n'a pu expliquer le
    ratio Prix commande ÷ BPU via les motifs reconnus, plusieurs cas différents :
    1. Le conditionnement ne donne qu'un NOMBRE DE PIÈCES sans poids ('CAGEOT DE 6 PIECES')
       et la commande se fait dans ce même récipient : le poids réel est inconnu (souvent
       variable) — impossible de vérifier, donc pas d'incohérence à signaler.
    2. Un mot ou code non reconnu casse le motif ('SAC KRAFT DE 5 KG'), ou la quantité n'est
       écrite que dans la Désignation (de l'article ou du fournisseur), pas le Conditionnement
       ('SEAU CONSIGNÉ' + désignation '... SEAU 5L') — on cherche quand même, en texte libre,
       une quantité qui explique le ratio observé.
    3. Rien nulle part (ni Conditionnement ni Désignation) ne permet de vérifier quoi que ce
       soit — impossible de confirmer OU d'infirmer, donc pas d'incohérence à signaler non
       plus (juste un signalement vague ne ferait qu'ajouter du bruit sans aide réelle)."""
    if resultat.couleur_m != motor.COULEUR_PRIX_INEXPLIQUE:
        return
    base_cible = motor.normalise_texte(unite_ref)
    if base_cible not in ("kg", "l", "litre") or not prix_ref:
        return

    m = RE_CONTENANT_PIECES_SEULEMENT.match(conditionnement or "")
    if m and unite_cmd and motor.normalise_texte(unite_cmd) == motor.normalise_texte(m.group(1)):
        resultat.couleur_m = None
        resultat.commentaire_m = None
        nb_pieces = int(m.group(2))
        if prix_cmd:
            ratio_piece = prix_cmd / prix_ref
            base_cmp = "kg" if base_cible == "kg" else "l"
            # Avant de suggérer de changer l'unité de référence : la Désignation (article ou
            # fournisseur) donne-t-elle un poids/volume PAR PIÈCE qui, multiplié par le nombre
            # de pièces du conditionnement, explique déjà le ratio observé ? Si oui, l'unité de
            # référence ('KG'/'L') est la bonne lecture — le conditionnement ne nommait juste
            # pas le poids lui-même. Rien à signaler. Demandé le 2026-11-13 (LOGIFRAIS Lot 13,
            # ligne 7 : 'Carton 6 bouteilles' + désignation '... 1L', 6 × 1L = 6 = ratio exact,
            # alors que le conditionnement seul ne révèle qu'un compte de 6 bouteilles).
            for texte_desig in (designation, desig_fourn):
                if not texte_desig:
                    continue
                poids_unite, base_poids = extraire_quantite_designation_etendue(texte_desig)
                if not poids_unite or base_poids != base_cmp:
                    continue
                attendu = nb_pieces * poids_unite
                if attendu > 0 and abs(ratio_piece - attendu) <= motor.TOLERANCE_RATIO * attendu:
                    return
            if abs(ratio_piece - nb_pieces) <= motor.TOLERANCE_RATIO * nb_pieces:
                # Aucun poids n'est donné nulle part (impossible de vérifier un recalcul en
                # kg/L), mais le ratio Prix commande ÷ Prix référence colle exactement au
                # nombre de pièces annoncé par le conditionnement — signe que le prix de
                # référence pourrait en réalité être un prix à la pièce, étiqueté à tort en
                # kg/L. Simple suggestion à vérifier par une personne, jamais changé seul (le
                # poids réel d'une pièce reste inconnu, donc pas de recalcul automatique).
                resultat.couleur_d = motor.COULEUR_RATIO_SUSPECT
                resultat.commentaire_d = (
                    f"Le conditionnement ('{conditionnement}') ne donne que {nb_pieces} pièces, "
                    "sans aucun poids, et le prix semble correspondre exactement à ce nombre de "
                    f"pièces. L'unité de référence devrait peut-être être 'PC' plutôt que "
                    f"'{unite_ref}' — à vérifier.")
        return

    ratio_observe = prix_cmd / prix_ref

    # Compte nu (ex: 'x6bt', 'Carton x6Bt' — voir RE_MULTIPLICATEUR_BARE) : le Conditionnement
    # ne donne qu'un nombre d'unités, sans poids/volume — mais si la Désignation (article ou
    # fournisseur) donne un poids/volume PAR UNITÉ dans la même base, et que ce nombre multiplié
    # par ce poids explique déjà le ratio observé, l'unité de référence/le conditionnement sont
    # cohérents : rien à signaler. Demandé le 2026-11-13 (LOGIFRAIS Lot 13, lignes 8/30/40 —
    # ex: 'Colis x6Bt' + désignation '... 1L', 6 × 1L = 6 = ratio exact).
    m_bare = RE_MULTIPLICATEUR_BARE.match(conditionnement or "")
    if m_bare:
        n_bare = int(m_bare.group(2))
        base_cmp = "kg" if base_cible == "kg" else "l"
        for texte_desig in (designation, desig_fourn):
            if not texte_desig:
                continue
            poids_unite, base_poids = extraire_quantite_designation_etendue(texte_desig)
            if not poids_unite or base_poids != base_cmp:
                continue
            attendu = n_bare * poids_unite
            if attendu > 0 and abs(ratio_observe - attendu) <= motor.TOLERANCE_RATIO * attendu:
                resultat.couleur_m = None
                resultat.commentaire_m = None
                return

    # Calibre/poids APPROXIMATIF ou variable d'une pièce à l'autre (ex: '110g environ',
    # '120-130g environ', '100g et plus', 'calibres 90 et 110g') : ce nombre décrit la taille
    # indicative d'UNE pièce/filet (poisson...), pas une quantité totale à multiplier — la
    # recherche libre ci-dessous s'y tromperait (elle traiterait '110g environ' comme si
    # c'était la quantité totale du conditionnement). Quand l'unité de commande est déjà dans
    # la MÊME base que l'unité de référence (les deux en kg, ou les deux en L), le prix devrait
    # être identique des deux côtés (achat au poids, peu importe la taille exacte de la pièce) —
    # ratio attendu = 1, sinon incohérence claire de prix/unité, sans rapport avec ce calibre.
    if conditionnement and RE_QUANTITE_APPROXIMATIVE.search(conditionnement):
        base_cmd = motor.normalise_texte(unite_cmd) if unite_cmd else None
        base_cmd = "kg" if base_cmd == "kg" else ("l" if base_cmd in ("l", "litre") else None)
        if base_cmd == base_cible:
            if abs(ratio_observe - 1) <= motor.TOLERANCE_RATIO:
                resultat.couleur_m = None
                resultat.commentaire_m = None
            else:
                resultat.commentaire_m = (
                    f"Le conditionnement ('{conditionnement}') ne donne qu'un calibre/poids "
                    f"approximatif (pas une quantité à multiplier) : l'unité de référence et "
                    f"l'unité de commande sont toutes les deux en {base_cible}, donc le prix "
                    f"devrait être identique des deux côtés, mais le prix de référence "
                    f"({prix_ref}) et le prix de commande ({prix_cmd}) diffèrent (ratio = "
                    f"{round(ratio_observe, 3)}). Incohérence de prix/unité à vérifier "
                    "manuellement.")
            return

    texte_designation = " ".join(t for t in (designation, desig_fourn) if t)

    for source, texte in (("Conditionnement", conditionnement), ("Désignation", texte_designation)):
        candidats, plage = _cherche_candidats_quantite_libre(texte, base_cible)
        if plage:
            if plage[0] <= ratio_observe <= plage[1]:
                resultat.couleur_m = None
                resultat.commentaire_m = None
                base_cmd = motor.normalise_texte(unite_cmd) if unite_cmd else None
                if base_cmd not in ("kg", "l", "litre"):
                    # Le poids de la pièce varie dans un intervalle (pas une valeur fixe) :
                    # payer un prix fixe par pièce suppose un poids moyen, alors que le poids
                    # réellement livré peut être n'importe où dans l'intervalle — une Unité de
                    # commande au kg/L (même prix que l'Unité de référence, facturé sur le
                    # poids réellement pesé/livré) serait plus fidèle.
                    resultat.couleur_l = motor.COULEUR_A_VERIFIER
                    resultat.commentaire_l = (
                        f"Le poids d'une pièce varie dans une fourchette "
                        f"({plage[0]}-{plage[1]} {base_cible}), pas un poids fixe — le poids "
                        "réellement livré peut varier. À considérer : passer cette colonne en "
                        f"'{base_cible.upper()}' (avec le même prix que l'Unité de référence) "
                        "serait peut-être plus juste qu'un prix fixe par pièce.")
                return
            continue
        for valeur_kg in candidats:
            if abs(ratio_observe - valeur_kg) <= motor.TOLERANCE_RATIO * valeur_kg:
                resultat.couleur_m = None
                resultat.commentaire_m = None
                return
        if candidats:
            # Une quantité est bien trouvée (dans le Conditionnement ou la Désignation), mais
            # le ratio observé ne correspond à aucune d'elles — trop incertain pour recalculer
            # automatiquement, mais le message pointe directement le problème : un des deux
            # prix semble faux, pas juste "pas d'explication".
            quantite = candidats[0]
            resultat.commentaire_m = (
                f"Le {source.lower()} ('{texte}') suggère {round(quantite, 3)} {base_cible} "
                f"— dans ce cas le prix de commande devrait valoir {round(quantite, 3)} fois le "
                f"prix de référence, soit {round(prix_ref * quantite, 4)}, mais il vaut "
                f"{prix_cmd} (ratio observé = {round(ratio_observe, 3)}). Un des deux prix "
                "semble incorrect — à vérifier manuellement (pas recalculé automatiquement, le "
                "format n'est pas standard).")
            return

    # Rien trouvé nulle part pour vérifier quoi que ce soit — un signalement vague n'aiderait
    # pas, on reste silencieux plutôt que d'ajouter du bruit.
    resultat.couleur_m = None
    resultat.commentaire_m = None


# ============================================================================
# ORIGINE — contrairement à pretraitement.py (qui corrige automatiquement une valeur non
# reconnue en 'France'), l'audit ne modifie JAMAIS la valeur : seulement un signalement, à
# charge d'une personne de corriger. Liste de pays volontairement plus large que celle de
# pretraitement.py (observée directement dans les fichiers de référence).
# ============================================================================
ORIGINES_LARGES = {"france", "ue", "union europeenne", "hors ue", "hors union europeenne", "monde"}
# Synchronisé manuellement avec PAYS_UE/PAYS_HORS_UE de pretraitement_a_formater.py (et avec la
# copie équivalente dans audit_general.py — les deux moteurs ne peuvent pas s'importer l'un
# l'autre, voir catalogue_erreurs.md n°41) — demandé le 2026-10-30 après qu'un audit ait rejeté
# comme "non reconnue" une Origine qu'un pays déjà ajouté là-bas. _normalise_origine ne touche
# ni aux tirets ni aux apostrophes (contrairement à _normalise_pays, côté prétraitement), donc
# certains pays apparaissent ici sous 2 formes (espace/tiret) pour couvrir les deux écritures
# réellement vues dans les fichiers sources.
PAYS_ORIGINE_CONNUS = {
    "espagne", "italie", "belgique", "chine", "royaume-uni", "royaume uni", "chili", "perou",
    "irlande", "egypte", "asie", "allemagne", "portugal", "pays-bas", "pays bas", "maroc",
    "pologne", "canada", "costa rica", "inde", "malaisie", "norvege", "bangladesh", "bresil",
    "usa", "etats-unis", "nouvelle zelande", "nouvelle-zelande", "islande", "grece",
    "autriche", "bulgarie", "chypre", "croatie", "danemark", "estonie", "finlande", "hollande",
    "hongrie", "lettonie", "lituanie", "luxembourg", "malte", "rep tcheque", "rep. tcheque",
    "republique tcheque", "tchequie", "roumanie", "slovaquie", "slovenie", "suede",
    "suisse", "russie", "cote divoire", "cote d'ivoire", "equateur", "el salvador",
    "ile maurice", "turquie", "uk", "ecosse", "indonesie", "thailande", "mexique", "vietnam",
    "serbie", "ukraine", "liechtenstein", "macedoine", "bosnie herzegovine",
    "bosnie-herzegovine", "afrique du sud", "bolivie", "tunisie",
}


# BIO/Label détectés depuis la Désignation quand mentionnés explicitement (voir
# audite_fournisseur) — vocabulaire volontairement restreint à des mentions non ambiguës.
# Négation ('NON BIO', 'SANS BIO') explicitement exclue pour ne pas marquer l'inverse.
RE_BIO_DETECTE = re.compile(r"\bbio(?:logique)?\b", re.I)
RE_BIO_NEGATION = re.compile(r"\b(?:non|sans)[\s-]+bio(?:logique)?\b", re.I)
RE_LABEL_DETECTE = re.compile(r"\blabel\s+rouge\b|\baop\b|\baoc\b|\bigp\b|\bstg\b|\bce2\b", re.I)


def _normalise_origine(valeur):
    texte = re.sub(r"\(.*?\)", "", str(valeur)).strip().lower()  # retire qualificatif entre parenthèses, ex: "France (79)"
    texte = "".join(c for c in unicodedata.normalize("NFD", texte) if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", texte).strip()


def verifie_origine(valeur):
    """Vérifie qu'Origine est soit une des 4 grandes catégories (France/UE/Hors UE/Monde),
    soit un seul pays reconnu. Renvoie (True, None) si reconnu/vide, (False, message) sinon —
    ne modifie jamais la valeur, juste un signalement."""
    if not valeur:
        return True, None  # vide : optionnelle (cf. format_cible.md), pas le rôle de cette règle
    norm = _normalise_origine(valeur)
    if norm in ORIGINES_LARGES or norm in PAYS_ORIGINE_CONNUS:
        return True, None
    if any(sep in norm for sep in (",", "/")):
        return False, (
            f"Origine ('{valeur}') semble combiner plusieurs valeurs — préciser laquelle "
            "s'applique réellement à ce produit (une seule valeur attendue).")
    return False, (
        f"Origine ('{valeur}') non reconnue : ni une des 4 catégories (France, UE, Hors UE, "
        "Monde), ni un pays de la liste connue. Si ce n'est pas un pays, c'est probablement une "
        "région ou un département français (ex: 'Charente') plutôt qu'un pays mal orthographié "
        "— auquel cas Origine devrait plutôt être 'France' — à vérifier avant de corriger.")


_UNITES_POIDS_VOLUME_SEULES = ("g", "gr", "gramme", "grammes", "kg", "kilo", "kilos",
                                "kilogramme", "kilogrammes", "l", "lt", "litre", "litres",
                                "ml", "cl")


def _boite_ou_carton_groupe_plusieurs_pieces(mot, texte_combine):
    """'boite'/'carton' ne sont PAS, contrairement à 'pot'/'sachet'/'pièce', traités par
    défaut comme une pièce vendue à l'unité (voir l'exception 'cat == pc' juste en dessous) :
    le plus souvent, une 'boîte'/un 'carton' regroupe PLUSIEURS pièces plus petites (ex:
    'carton de 6 boîtes'). Mais ce n'est pas systématique : 'boîte de 900 g' décrit une seule
    boîte (un poids, pas un compte). Cherche le nombre qui suit directement le mot : s'il est
    suivi d'une unité de poids/volume reconnue (ex: 'g', 'kg'), c'est un poids -> une seule
    pièce (renvoie False, "ne groupe pas") ; sinon (rien après le nombre, ou un autre mot
    comme 'boîtes'/'pièces') -> un compte de plusieurs pièces (renvoie True). Absence totale
    de nombre après le mot -> pas de groupement détecté non plus (False, par défaut). Demandé
    par l'utilisateur le 2026-11-10, vu sur Base IANOR AGAPE 16 Epicerie, ligne 40 ('poudre de
    tomates - boîte de 900 g', Conditionnement déjà 'unité' seul)."""
    m = re.search(rf"\b{re.escape(mot)}\w*\s+de\s+(\d+(?:[.,]\d+)?)\s*([a-z]*)",
                  texte_combine, re.I)
    if not m:
        return False
    return motor.normalise_texte(m.group(2)) not in _UNITES_POIDS_VOLUME_SEULES


def _pc_compatible(trouve, texte_combine):
    """Les mots trouvés dans Conditionnement+Désignation sont-ils compatibles avec une Unité
    de commande à la pièce/l'unité ('pc') ? 'pièce'/'piece'/'pot'/'sachet' le sont toujours ;
    n'importe quel AUTRE mot de récipient connu (boite/carton/barquette/caisse/plaque/seau/
    bouteille...) seulement s'IL NE GROUPE PAS plusieurs pièces (voir
    _boite_ou_carton_groupe_plusieurs_pieces, qui malgré son nom s'applique à n'importe quel mot)
    — si AU MOINS un des mots trouvés groupe réellement (ex: 'carton de 6 boîtes', 'cageot de 12
    bottes'), ce n'est plus compatible, même si un autre mot, pris isolément, semblait l'être.
    Généralisé au-delà de 'boite'/'carton' le 2026-11-30 (catalogue n°91) : un récipient d'UNE
    seule pièce (ex: 'barquette de 250 gr', 'plaque de pain de mie', 'seau de 5 kg') est tout
    aussi compatible avec une vente à la pièce que 'boite'/'carton' — rien ne justifiait de ne
    généraliser qu'à ces deux mots-là."""
    if any(m in ("pièce", "piece", "pot", "sachet") for m in trouve):
        return True
    candidats = [m for m in trouve if m not in ("pièce", "piece", "pot", "sachet")]
    return bool(candidats) and not any(
        _boite_ou_carton_groupe_plusieurs_pieces(m, texte_combine) for m in candidats)


def verifie_unite_commande_etendue(unite_cmd, conditionnement, designation):
    """Copie de motor.verifie_unite_commande, avec des corrections :
    1. Vocabulaire étendu (cageot/boite/filet/caisse/plaque/plateau/clayette...) ;
    2. Un mot de récipient qui s'auto-désigne est reconnu comme cohérent pour N'IMPORTE
       QUEL mot de la liste (pas seulement barquette/sac/bouteille comme à l'origine) ;
    3. "N PIECES" (comme dans '2 PIECES DE 2 KG') est équivalent à "pièce"."""
    if not unite_cmd:
        return False, "Unité de commande vide."

    conditionnement = nettoie_conditionnement(conditionnement)
    cat = motor.categorie_commande(unite_cmd)
    if RE_FORMAT_BOITE.fullmatch(cat) or RE_FORMAT_BOITE_ABREGE.fullmatch(cat):
        # 'BOITE 5/1', 'BOITE 3/1'... (ou sa forme abrégée 'B5/1', 'B3/1'...) : format de boîte
        # normalisé (voir reconsidere_format_boite) — reste une 'boite' pour la comparaison
        # ci-dessous avec le mot trouvé dans le conditionnement/la désignation. Sans la forme
        # abrégée (ajoutée le 2026-12-01, catalogue n°105), 'B5/1' ne correspondait à aucune
        # catégorie connue et était rejeté comme ne correspondant pas au contenant décrit dans
        # le conditionnement, qui écrit lui le mot complet ('boîte 5/1') — l'unité de commande
        # était alors renommée à tort vers 'BOITE' générique, perdant le format précis.
        cat = "boite"
    cond = motor.normalise_texte(conditionnement)
    desig = motor.normalise_texte(designation)
    texte_combine = f"{cond} {desig}"

    if not conditionnement and not designation:
        return True, None
    if cat in ("kg", "l"):
        return True, None
    # Faute de frappe sur le code de base lui-même (ex: 'plitre' pour 'litre', 'kgg' pour
    # 'kg') : sans ce contrôle, une Unité de commande ainsi mal orthographiée ne correspond à
    # aucune catégorie connue, mais si le Conditionnement ne nomme non plus aucun mot de
    # récipient (ex: '1 litre', un simple nombre+unité, pas 'carton'/'pot'...), la suite de
    # cette fonction ne trouve rien à comparer et conclut à tort que tout est cohérent — la
    # faute de frappe passe alors totalement inaperçue, sans aucun signalement. Trouvé par
    # l'utilisateur le 2026-11-10 sur Base IANOR AGAPE 16 Produits laitiers, ligne 35
    # ("plitre" en Unité de commande, Conditionnement "1 litre", rien n'était signalé).
    for base in ("kg", "l", "litre", "kilo", "kilogramme"):
        if _distance_un(cat, base):
            return False, (
                f"Unité de commande ('{unite_cmd}') ressemble à une faute de frappe de "
                f"'{base.upper()}' — vérifier l'orthographe.")
    if re.match(r"^\d+\s*pi[eè]ces?$", cat):
        return True, None
    if cat == "lot" and re.search(r"\blots?\b", cond):
        # 'LOT' nu (pas 'LOT DE N') : c'est la forme finale normale une fois le nombre reporté
        # dans le Conditionnement — le nombre ne vit plus dans l'unité de commande elle-même,
        # donc pas la peine de le retrouver ici : la présence du mot 'lot' dans le
        # conditionnement suffit à confirmer.
        return True, None
    m_lot = re.match(r"^lot de (\d+)$", cat)
    if m_lot:
        n = int(m_lot.group(1))
        # Le nombre N n'est pas toujours écrit tel quel (ex: '12 x 4 x 100g' pour un lot de 48 :
        # 48 = 12 × 4, jamais écrit littéralement) — on accepte aussi le produit de deux
        # nombres présents dans le conditionnement.
        nombres = [int(x) for x in re.findall(r"\d+", cond)]
        if n in nombres or any(a * b == n for i, a in enumerate(nombres) for b in nombres[i + 1:]):
            return True, None

    mots_types = ["sac", "pièce", "piece", "seau", "brique", "barquette", "barq", "bq", "bidon",
                  "outre", "colis", "pot", "sachet", "carton", "poche", "bouteille", "bouteile",
                  "cageot", "boite", "boîte", "filet", "caisse", "plaque", "plateau", "clayette",
                  "bac", "coffret", "plaquette", "paquet", "etui", "étui", "bombe",
                  "bocal", "flacon", "tube", "bib"]
    trouve = [m for m in mots_types if m in texte_combine]
    if not trouve:
        return True, None

    cat_singulier = cat[:-1] if cat.endswith("s") and cat[:-1] in mots_types else cat
    if cat_singulier in trouve:
        return True, None
    # Exception demandée : l'unité de commande actuelle est peut-être DÉJÀ l'équivalent
    # officiellement accepté par la base pour le mot trouvé (ex: conditionnement parle de
    # 'colis', mais la case dit déjà 'CARTON', qui EST le remplacement officiel de 'colis') —
    # c'est justement le résultat recherché, pas une incohérence. Comparé au texte normalisé de
    # l'unité de commande elle-même, pas à 'cat' : categorie_commande() regroupe certains mots
    # dans une catégorie plus large (ex: 'POT' -> 'pc'), ce qui ferait rater la comparaison
    # exacte dont on a besoin ici.
    # Deux dictionnaires différents, pour deux raisons différentes : CONTENANT_ABREGE reconnaît
    # une abréviation du MÊME récipient (ex: 'bq' -> 'BARQUETTE', toujours le même objet, juste
    # écrit en raccourci) ; EQUIVALENTS_OFFICIELS_BASE reconnaît qu'un mot non reconnu par la
    # base a déjà été remplacé par son équivalent officiel (ex: 'colis' -> 'CARTON', un choix
    # différent mais correct). Les deux comptent comme "ça correspond", pas une incohérence.
    remplacements_trouves = {motor.normalise_texte(motor.CONTENANT_ABREGE.get(m, m)) for m in trouve}
    remplacements_trouves |= {motor.normalise_texte(EQUIVALENTS_OFFICIELS_BASE.get(m, m)) for m in trouve}
    if motor.normalise_texte(unite_cmd) in remplacements_trouves:
        return True, None
    if cat == "pc" and _pc_compatible(trouve, texte_combine):
        return True, None
    if cat == "barquette" and any(m in ("barquette", "barq") for m in trouve):
        return True, None
    if cat == "sac" and "sac" in trouve:
        return True, None
    if cat == "bouteille" and any(m in ("bouteille", "brique") for m in trouve):
        return True, None

    # Avant de conclure à une incohérence, vérifie si un mot du Conditionnement est juste une
    # faute de frappe d'un contenant connu (ex: 'BARQUETE') — dans ce cas, la faute est déjà
    # signalée séparément sur le Conditionnement ; pas la peine de signaler AUSSI l'unité de
    # commande comme incohérente avec elle.
    conditionnement_corrige, typo = corrige_faute_frappe_contenant(conditionnement)
    if typo:
        cond_corrige = motor.normalise_texte(conditionnement_corrige)
        texte_combine_corrige = f"{cond_corrige} {desig}"
        trouve_corrige = [m for m in mots_types if m in texte_combine_corrige]
        if cat_singulier in trouve_corrige or (
                cat == "pc" and _pc_compatible(trouve_corrige, texte_combine_corrige)) or (
                cat == "barquette" and any(m in ("barquette", "barq") for m in trouve_corrige)) or (
                cat == "sac" and "sac" in trouve_corrige) or (cat == "bouteille" and any(
                m in ("bouteille", "brique") for m in trouve_corrige)):
            return True, None

    source = "Conditionnement" if any(m in cond for m in trouve) else "Désignation de l'article"
    texte_source = conditionnement if source == "Conditionnement" else designation
    return False, (f"L'unité de commande ('{unite_cmd}') ne semble pas correspondre au "
                    f"type de contenant décrit dans « {source} » ('{texte_source}').")


# ============================================================================
# DÉTECTION AUTOMATIQUE DES COLONNES — par en-tête, pas par numéro. C'est ce qui permet à
# ce même script de traiter des fichiers dont la mise en page diffère légèrement (colonne
# "Circuit court" présente ou non, 1 à 3 blocs Fournisseur...).
# ============================================================================

def _normalise_entete(valeur):
    if valeur is None:
        return ""
    return re.sub(r"\s+", " ", str(valeur)).strip().lower()


def localise_feuille_et_colonnes(ws):
    """Cherche, dans les 5 premières lignes de la feuille, la ligne d'en-têtes contenant
    'désignation de l'article' et 'unité de référence'. Si trouvée, renvoie un dict avec la
    ligne de début des données et les colonnes repérées (Lot, Désignation, Unité de
    référence, Poids à l'unité de référence, et la liste des blocs Fournisseur remplis avec
    leurs 6 colonnes : conditionnement, désignation fournisseur, référence, prix de
    référence, unité de commande, prix de commande). Renvoie None si cette feuille ne
    correspond pas au format attendu (ex: la feuille 'lot 3 Produits élaborés')."""
    ligne_entete = None
    for r in range(1, 6):
        textes = [_normalise_entete(ws.cell(row=r, column=c).value) for c in range(1, ws.max_column + 1)]
        if any("désignation de l'article" in t for t in textes) and \
           any("unité de référence" in t for t in textes):
            ligne_entete = r
            break
    if ligne_entete is None:
        return None

    col_marche = col_lot = col_designation = col_unite_ref = col_poids_ref = col_nb_pieces = None
    fournisseurs_col = []  # [(numero, colonne_du_label_fournisseur)]
    for c in range(1, ws.max_column + 1):
        texte = _normalise_entete(ws.cell(row=ligne_entete, column=c).value)
        if texte == "marché":
            col_marche = c
        elif texte == "lot":
            col_lot = c
        elif "désignation de l'article" in texte:
            col_designation = c
        elif texte.startswith("poids"):
            # Match par préfixe (pas juste "poids à l'unité de référence" en substring) :
            # certains fichiers (ex: Base IANOR AGAPE 16) utilisent un texte différent ("Poids
            # de la PC (si Unité de référence = PC)") qui contient lui-même la phrase "unité de
            # référence" entre parenthèses — une recherche en substring sur "unité de
            # référence" matchait alors À TORT cette colonne Poids comme étant la colonne
            # Unité de référence (jamais la bonne colonne 4, toujours vide ensuite).
            col_poids_ref = c
        elif "nombre de" in texte and "pièces" in texte:
            col_nb_pieces = c
        elif texte.startswith("unité") and "référence" in texte:
            # Préfixe "unité" (pas substring "unité de référence") pour couvrir aussi le texte
            # "Unité Référence (BPU)..." (sans "de") observé dans Base IANOR AGAPE 16, sans
            # jamais matcher la colonne Poids ci-dessus (qui commence par "poids", pas "unité").
            col_unite_ref = c
        else:
            m = re.match(r"fournisseur\s*(\d+)", texte)
            if m:
                fournisseurs_col.append((int(m.group(1)), c))

    if col_designation is None or col_unite_ref is None or not fournisseurs_col:
        return None

    fournisseurs = []
    cols_fournisseur_triees = sorted(c for _, c in fournisseurs_col)
    for numero, col in sorted(fournisseurs_col):
        # Origine n'est pas à un décalage fixe par rapport au bloc : le bloc Fournisseur 3 n'a
        # pas de colonne "Circuit court", ce qui décale toutes les colonnes suivantes d'une
        # position par rapport aux blocs 1/2 — on la retrouve donc par son texte d'en-tête,
        # cherchée seulement dans la plage de colonnes de CE bloc (jusqu'au bloc suivant).
        prochaine_col = next((c2 for c2 in cols_fournisseur_triees if c2 > col), ws.max_column + 1)
        col_origine = col_bio = col_label = None
        for c2 in range(col + 1, prochaine_col):
            texte_c2 = _normalise_entete(ws.cell(row=ligne_entete, column=c2).value)
            if texte_c2 == "origine":
                col_origine = c2
            elif texte_c2.startswith("bio"):
                col_bio = c2
            elif texte_c2.startswith("label"):
                col_label = c2
        fournisseurs.append({
            "nom": f"Fournisseur {numero}",
            "cond": col + 1, "desig_fourn": col + 2, "ref": col + 3,
            "prix_ref": col + 4, "unite_cmd": col + 5, "prix_cmd": col + 6,
            "origine": col_origine, "bio": col_bio, "label": col_label,
        })

    derniere_colonne_cle = max(f["prix_cmd"] for f in fournisseurs) + 6  # marge (Local/Bio/.../Indice I0)

    return {
        "ligne_debut_donnees": ligne_entete + 1,
        "col_marche": col_marche,
        "col_lot": col_lot,
        "col_designation": col_designation,
        "col_unite_ref": col_unite_ref,
        "col_poids_ref": col_poids_ref,
        "col_nb_pieces": col_nb_pieces,
        "fournisseurs": fournisseurs,
        "derniere_colonne_cle_doublon": derniere_colonne_cle,
    }


def _base_comparable(unite):
    """Regroupe les unités comparables entre elles pour la comparaison de prix : KG, L, et
    PC/pièce/unité (toutes regroupées sous 'pc', car le prix y est déjà par pièce, comme en
    kg/L). Renvoie None si l'unité n'est pas de celles-là (pas comparable directement)."""
    base = motor.normalise_texte(unite)
    if base == "kg":
        return "kg"
    if base in ("l", "litre"):
        return "l"
    if base in ("pc", "piece", "pièce", "unite", "unité"):
        return "pc"
    return None


def reconsidere_recalcul_k_vs_indice_prix(resultat, indice_prix, designation, lot_valor,
                                           prix_ref, prix_cmd):
    """Avant d'appliquer un recalcul de K proposé par le bloc 'conditionnement' (K = prix de
    commande ÷ quantité), vérifie que ce nouveau K est bien PLUS plausible que l'ancien, selon
    l'indice de prix comparables — pas l'inverse. Cas typique : le prix de référence (K) est
    déjà cohérent avec les produits comparables, mais le prix de commande (M) contient une
    erreur de saisie (ex: deux zéros oubliés) ; le recalcul, qui suppose M toujours fiable,
    donne alors un K ABSURDE alors que l'ancien était bon. Dans ce cas, on annule le recalcul
    et on signale plutôt le prix de commande, en expliquant à quoi il devrait ressembler."""
    if not indice_prix or resultat.nouveau_k is None or not prix_ref:
        return
    base_final = _base_comparable(resultat.nouveau_d) if resultat.nouveau_d else None
    if base_final not in ("kg", "l"):
        return

    stats = indice_prix["produit"].get((base_final, motor.normalise_pour_doublon(designation)))
    portee = f"des lignes comparables pour '{designation}'"
    if not stats and lot_valor:
        stats = indice_prix["categorie"].get((base_final, motor.normalise_pour_doublon(lot_valor)))
        portee = f"la catégorie '{lot_valor}'"
    if not stats:
        return
    mediane, n_observations = stats

    ancien_plausible = (mediane / 3) <= prix_ref <= (mediane * 3)
    nouveau_implausible = not ((mediane / 5) <= resultat.nouveau_k <= (mediane * 5))
    if not (ancien_plausible and nouveau_implausible):
        return

    quantite = prix_cmd / resultat.nouveau_k
    prix_cmd_attendu = round(prix_ref * quantite, 2)
    resultat.nouveau_k = None
    resultat.couleur_k = None
    resultat.commentaire_k = None
    resultat.couleur_m = motor.COULEUR_RATIO_SUSPECT
    resultat.commentaire_m = (
        f"Le prix de référence actuel ({prix_ref}) est cohérent avec {portee} "
        f"({n_observations} lignes, médiane {round(mediane, 4)} / {base_final}), mais le prix "
        f"de commande ({prix_cmd}) ne correspond pas à la quantité du conditionnement "
        f"({round(quantite, 3)} {base_final}) : attendu environ {prix_cmd_attendu}. "
        "Vérifiez le prix de commande (ex: zéro(s) oublié(s) lors de la saisie) — le prix de "
        "référence n'a PAS été recalculé, il semble déjà correct.")


def construit_indice_prix_depuis_classeurs(classeurs):
    """Cœur de construit_indice_prix(), séparé pour pouvoir être appelé aussi bien depuis des
    fichiers sur disque (CLI) que depuis des classeurs déjà en mémoire (ex: fichiers déposés
    dans l'application Streamlit). 'classeurs' est une liste de classeurs openpyxl ouverts
    avec data_only=True. Voir construit_indice_prix() pour le détail du résultat."""
    brut_produit = {}
    brut_categorie = {}
    for wb in classeurs:
        for nom_feuille in wb.sheetnames:
            ws = wb[nom_feuille]
            info = localise_feuille_et_colonnes(ws)
            if info is None:
                continue
            col_designation = info["col_designation"]
            col_unite_ref = info["col_unite_ref"]
            col_lot = info["col_lot"]
            for ligne in range(info["ligne_debut_donnees"], ws.max_row + 1):
                designation = ws.cell(row=ligne, column=col_designation).value
                unite_ref = ws.cell(row=ligne, column=col_unite_ref).value
                base = _base_comparable(unite_ref) if unite_ref else None
                if not designation or not base:
                    continue
                cle_produit = (base, motor.normalise_pour_doublon(designation))
                lot_valor = ws.cell(row=ligne, column=col_lot).value if col_lot else None
                cle_categorie = (base, motor.normalise_pour_doublon(lot_valor)) if lot_valor else None
                for fournisseur in info["fournisseurs"]:
                    prix_ref = ws.cell(row=ligne, column=fournisseur["prix_ref"]).value
                    if isinstance(prix_ref, (int, float)) and prix_ref > 0:
                        brut_produit.setdefault(cle_produit, []).append(float(prix_ref))
                        if cle_categorie:
                            brut_categorie.setdefault(cle_categorie, []).append(float(prix_ref))

    # Réduit directement aux statistiques utiles (médiane, nombre d'observations) : inutile
    # de garder toutes les valeurs brutes une fois la médiane calculée.
    def resume(brut, minimum):
        return {cle: (statistics.median(prix), len(prix))
                for cle, prix in brut.items() if len(prix) >= minimum}

    return {"produit": resume(brut_produit, 3), "categorie": resume(brut_categorie, 8)}


def construit_indice_prix(dossier_entree):
    """Parcourt, EN LECTURE SEULE, tous les fichiers de pret_pour_audit/ pour relever tous les prix
    de référence (BPU) observés, toutes lignes et tous fournisseurs confondus, dans tous les
    fichiers, regroupés de deux façons :
      - 'produit' : (unité de base, désignation de l'article normalisée) — comparaison la
        plus précise (même produit exact), mais parfois trop peu d'observations ;
      - 'categorie' : (unité de base, Lot normalisé, ex: '13 - charcuterie') — bien plus
        d'observations, utile quand le produit exact est unique dans les fichiers (donc
        jamais comparé à rien), au prix d'une comparaison moins précise (produits différents
        dans un même Lot).
    Sert à repérer un prix par kg/L/pièce très éloigné de celui des produits comparables
    (ex : un facteur ×10 ou ×100, souvent le signe d'une erreur de saisie plutôt que d'un
    vrai écart de prix)."""
    if not os.path.isdir(dossier_entree):
        return {"produit": {}, "categorie": {}}
    classeurs = []
    for nom_fichier in sorted(os.listdir(dossier_entree)):
        if not nom_fichier.lower().endswith(".xlsx") or nom_fichier.startswith("~$"):
            continue
        try:
            classeurs.append(openpyxl.load_workbook(os.path.join(dossier_entree, nom_fichier), data_only=True))
        except Exception:
            continue
    resultat = construit_indice_prix_depuis_classeurs(classeurs)
    for wb in classeurs:
        wb.close()
    return resultat


# ============================================================================
# MARQUAGE — couleurs et commentaires (jamais de prix modifié, sauf les 2 exceptions notées
# en tête de fichier).
# ============================================================================

AUTEUR_COMMENTAIRE = "Audit de cohérence (lecture seule)"
COULEUR_DUPLICATA = "FFFF0000"  # rouge plein — toute la ligne, pas juste une cellule


def _dimensions_commentaire(texte):
    """Taille de bulle de commentaire Excel adaptée à la longueur du texte — demandé par
    l'utilisatrice le 2026-11-13 : la personne qui ouvre le fichier doit voir le texte COMPLET
    tout de suite en survolant la cellule, sans avoir à agrandir la bulle à la main à chaque
    fois. openpyxl pose sinon une taille fixe (79 x 144 points) quel que soit le texte, bien
    trop petite dès qu'un commentaire dépasse une ou deux courtes phrases — fréquent ici, vu
    que plusieurs règles peuvent s'accumuler sur la même cellule (voir _pose_commentaire).
    Formule centralisée dans `notes_excel.py` (avec la police fixe des commentaires, demandée
    le 2026-11-18)."""
    return notes_excel.dimensions_commentaire(texte)


def _pose_commentaire(cel, texte):
    """Crée le commentaire d'une cellule, ou complète le texte d'un commentaire déjà posé par
    une règle précédente (une même cellule peut accumuler plusieurs messages, séparés par une
    ligne vide) — centralisé ici pour que la taille de la bulle (_dimensions_commentaire) soit
    toujours recalculée sur le texte FINAL, quel que soit l'appelant."""
    if cel.comment:
        cel.comment.text = cel.comment.text + "\n\n" + texte
    else:
        cel.comment = Comment(texte, AUTEUR_COMMENTAIRE)
    cel.comment.width, cel.comment.height = _dimensions_commentaire(cel.comment.text)

COULEURS_INCOHERENCE = {
    motor.COULEUR_UNITE_TRANSFORMEE,
    motor.COULEUR_A_VERIFIER,
    motor.COULEUR_RATIO_SUSPECT,
    motor.COULEUR_COMMANDE_SUSPECTE,
    motor.COULEUR_PRIX_INEXPLIQUE,
    motor.COULEUR_COUSTERON,
}


def normalise_ecriture_unite_ref(valeur):
    """Pure synonymie 'pièce'/'piece' -> 'PC' pour l'Unité de référence (D) — seule valeur
    acceptée par format_cible.md pour une unité comptée à la pièce (jamais juste le mot
    'PIÈCE'/'Pièce', qui n'est pas un code reconnu par la base d'intégration). Trouvé le
    2026-11-09 : cette conversion était déjà documentée plus haut comme une exception pure
    (pas une décision de fond, donc appliquée sans surlignage ni commentaire même dans ce
    moteur), mais ne se déclenchait que comme sous-produit du recalcul de prix — jamais pour
    les lignes où ce recalcul n'a pas lieu (ex: BPUR FRESCA, qui n'a jamais de prix de
    commande), laissant 'Pièce' tel quel indéfiniment. JAMAIS marqué. Renvoie None si rien à
    changer."""
    if not isinstance(valeur, str):
        return None
    if motor.normalise_texte(valeur) in ("pc", "piece", "pièce") and valeur != "PC":
        return "PC"
    return None


def marque(cel, couleur, fournisseur_nom, texte):
    # `fournisseur_nom` n'est plus utilisé dans le texte : redondant, déjà clair depuis le
    # fichier (demandé par l'utilisatrice le 2026-11-18) — gardé en paramètre pour ne pas
    # devoir changer tous les appels existants.
    couleur_affichee = _couleur_affichage(couleur)
    cel.fill = PatternFill(start_color=couleur_affichee, end_color=couleur_affichee, fill_type="solid")
    _pose_commentaire(cel, texte)


RE_CATEGORIE_LEGUME = re.compile(r"l[ée]gume|verdure|fruit", re.I)


def applique_defaut_legume(resultat, lot_valor, designation, conditionnement, unite_cmd,
                            prix_ref=None, prix_cmd=None, unite_ref=None):
    """Pour un produit de catégorie légume/verdure/fruit : si rien (ni le conditionnement, ni
    E) n'a permis d'expliquer le ratio des prix (couleur_m = prix inexpliqué), OU si l'unité
    de commande reste un simple 'KG'/'L' alors que le ratio Prix commande ÷ Prix référence est
    clairement différent de 1 (un conditionnement bare comme '12 KG' donne un calcul cohérent,
    mais 'KG' comme unité de commande n'a pas de sens pour un prix qui est en réalité celui
    d'un lot/sac de 12 kg, pas d'un seul kilo) — et qu'aucun mot de récipient n'est
    identifiable dans le conditionnement, on regarde la désignation ; si elle non plus ne
    donne rien, on suppose 'SAC' par défaut (l'emballage le plus courant pour ces produits) —
    à confirmer, mais ça évite de laisser la case avec une unité qui ne veut rien dire.

    Exclu quand l'unité de référence est 'L'/'litre' : le nom du Lot peut contenir 'fruit'
    sans que le produit soit une vraie denrée en vrac (ex: 'JUS DE FRUIT', un liquide
    embouteillé) — 'SAC' n'a alors aucun sens comme contenant par défaut. Trouvé le
    2026-11-13 sur LOGIFRAIS Lot 13, ligne 8 ('Jus de pommes bio 1L', Lot 'JUS DE FRUIT',
    Conditionnement 'x6bt' déjà résolu en 'CARTON' par le prétraitement — la règle proposait
    quand même 'SAC' par défaut, sans rapport avec le produit réel)."""
    if unite_ref and motor.normalise_texte(unite_ref) in ("l", "litre"):
        return
    prix_inexplique = resultat.couleur_m == motor.COULEUR_PRIX_INEXPLIQUE
    label_kg_l_malgre_ratio = (
        resultat.nouveau_l is None
        and motor.normalise_texte(unite_cmd) in ("kg", "l", "litre")
        and prix_ref and prix_cmd
        and abs(prix_cmd / prix_ref - 1) > motor.TOLERANCE_RATIO)
    if not (prix_inexplique or label_kg_l_malgre_ratio):
        return
    if not lot_valor or not RE_CATEGORIE_LEGUME.search(str(lot_valor)):
        return
    # 'motor.mot_type_conditionnement' n'utilise que des motifs stricts (toute la chaîne doit
    # correspondre) : un texte irrégulier ('COLIS BOIS 4 KG 12 PIECES', qualificatif + poids ET
    # nombre de pièces mélangés) le fait échouer à tort, alors que le récipient ('colis') est
    # bel et bien nommé — 'mot_contenant_dans_conditionnement' (recherche en texte libre, pas
    # de motif strict) le retrouve. Sans cette deuxième vérification, on devinerait 'SAC' par
    # défaut alors qu'un vrai récipient est déjà écrit.
    if motor.mot_type_conditionnement(conditionnement) or mot_contenant_dans_conditionnement(conditionnement):
        return  # le conditionnement donne déjà un mot de récipient, pas besoin de deviner
    mot_designation = motor.cherche_unite_designation(designation)
    nouveau_l = mot_designation or "SAC"
    if motor.normalise_texte(nouveau_l) == motor.normalise_texte(unite_cmd):
        return
    resultat.couleur_m = None
    resultat.nouveau_l = nouveau_l
    resultat.couleur_l = motor.COULEUR_A_VERIFIER
    origine = "la désignation" if mot_designation else "aucune information disponible (par défaut)"
    raison = (f"prix non expliqué par le conditionnement ('{conditionnement}')" if prix_inexplique
              else f"le conditionnement ('{conditionnement}') ne nomme aucun récipient, et le "
                   "ratio Prix commande ÷ Prix référence est différent de 1 — 'KG' seul n'a pas "
                   "de sens comme unité de commande dans ce cas")
    resultat.commentaire_l = (
        f"Catégorie légume/fruit, {raison} — unité de commande proposée d'après {origine} : "
        f"'{nouveau_l}'. À confirmer.")


def verifie_coherence_unite_prix_identiques(resultat, unite_ref, unite_cmd, prix_ref, prix_cmd,
                                             conditionnement):
    """Règle simple et TOUJOURS vérifiée, même quand le Conditionnement semble expliquer
    mathématiquement un écart : si l'Unité de référence et l'Unité de commande FINALES (après
    toute correction automatique déjà décidée par le reste du moteur) sont le même texte, les
    deux prix doivent être égaux. Les laisser différents alors que l'unité affichée est
    identique est trompeur (ex: 'L' des deux côtés alors que le prix de commande couvre en
    fait un seau de 10L) — même si le Conditionnement justifie le facteur, l'étiquette d'unité
    elle-même devrait alors être plus précise ('SEAU', pas juste 'L'), donc ça reste à
    signaler. Demandé explicitement par l'utilisateur le 2026-11-09 : contrairement au reste
    du moteur, qui accepte silencieusement un écart expliqué par le Conditionnement, cette
    règle-ci ne connaît pas d'exception. Renvoie le message si incohérence, sinon None.

    Si resultat.couleur_m est déjà posé, le reste du moteur a déjà détecté et va déjà signaler
    ce même cas (même unité des deux côtés, ratio ≠ 1, rien dans le conditionnement ne
    l'explique) : ne rien ajouter, pour ne pas dupliquer le même constat sur la même cellule."""
    if resultat is not None and resultat.couleur_m is not None:
        return None
    if prix_ref is None or prix_cmd is None:
        return None
    d_final = (resultat.nouveau_d if resultat is not None and resultat.nouveau_d is not None
               else unite_ref)
    l_final = (resultat.nouveau_l if resultat is not None and resultat.nouveau_l is not None
               else unite_cmd)
    if not d_final or not l_final:
        return None
    if motor.normalise_texte(d_final) != motor.normalise_texte(l_final):
        return None  # unités différentes : cette règle ne s'applique pas

    if abs(prix_ref - prix_cmd) > 0.005:
        # Cas d'origine de la règle : les prix RÉELS (pas une suggestion) diffèrent alors que
        # l'unité affichée est identique des deux côtés.
        ratio_affiche = f"{prix_cmd} ÷ {prix_ref} = {round(prix_cmd / prix_ref, 3)}" if prix_ref else "indisponible (Prix de référence = 0)"
        return (
            f"Unité de référence et Unité de commande identiques ('{l_final}'), donc les deux "
            f"prix devraient être égaux — mais Prix de référence ({formate_prix(prix_ref)}€) ≠ "
            f"Prix de commande ({formate_prix(prix_cmd)}€). Vérifiez le prix, ou si l'Unité de "
            f"commande devrait plutôt nommer le conditionnement réel ('{conditionnement}'). "
            f"(ratio Prix commande ÷ Prix référence = {ratio_affiche})."
        )

    # Les prix RÉELS sont déjà égaux ici (sinon le cas ci-dessus aurait déjà renvoyé un
    # message) : la règle de base ("même unité -> même prix") est respectée. Mais si une autre
    # règle a par ailleurs calculé un prix de référence suggéré différent (nouveau_k) à partir
    # du Conditionnement, c'est que ce dernier décrit une quantité réelle différente de 1 (ex:
    # Conditionnement "10KG" avec Unité de référence ET de commande déjà 'KG' toutes les deux à
    # 2.25€) : la relation prix/unité affichée est cohérente EN APPARENCE, mais recopier le même
    # prix sur les deux colonnes alors que le Conditionnement dit qu'il y a 10 kg dedans reste
    # suspect — à vérifier différemment du cas ci-dessus : ne JAMAIS prétendre que les prix
    # diffèrent alors qu'ils sont identiques (bug trouvé le 2026-11-10 en testant Vivalya, ligne
    # 92 : le message disait "Prix de référence (0.225) ≠ Prix de commande (2.25)" en utilisant
    # la suggestion nouveau_k à la place du prix de référence réel, qui valait en fait aussi
    # 2.25 — contradictoire et faux).
    if (resultat is not None and resultat.nouveau_k is not None
            and abs(resultat.nouveau_k - prix_cmd) > 0.005):
        # Deux lectures possibles ici aussi (voir le commentaire juste au-dessus sur le bug du
        # 2026-11-10) : on ne sait pas si c'est le Prix de référence/commande (déjà égaux) qui
        # devrait baisser vers nouveau_k, ou le Conditionnement/Unité de commande qui est mal
        # nommé et le prix est en fait correct pour tout le conditionnement.
        facteur = prix_cmd / resultat.nouveau_k if resultat.nouveau_k else None
        prix_alternatif = prix_cmd * facteur if facteur else None
        indication_alternative = (
            f", soit le Prix de commande devrait être {formate_prix(prix_alternatif)}€"
            if prix_alternatif is not None else ""
        )
        ratio_affiche = f"{prix_cmd} ÷ {prix_ref} = {round(prix_cmd / prix_ref, 3)}" if prix_ref else "indisponible (Prix de référence = 0)"
        return (
            f"Unité de référence et Unité de commande identiques ('{l_final}'), et Prix de "
            f"référence = Prix de commande ({formate_prix(prix_cmd)}€) — cette relation est "
            f"correcte. Mais le Conditionnement ('{conditionnement}') indique en fait une "
            f"quantité différente de 1 : impossible de savoir laquelle des deux valeurs est "
            f"fautive — soit le Prix de référence devrait être proche de "
            f"{formate_prix(resultat.nouveau_k)}€{indication_alternative}. Vérifiez si l'Unité "
            "de commande et/ou le Prix de commande reflètent bien tout le conditionnement, ou "
            f"seulement une partie. (ratio Prix commande ÷ Prix référence = {ratio_affiche})."
        )
    return None


def audite_fournisseur(ws, ws_valeurs, ligne, designation, unite_ref, poids_ref, fournisseur,
                        col_poids_ref, lot_valor=None, indice_prix=None, col_nb_pieces=None):
    conditionnement = ws_valeurs.cell(row=ligne, column=fournisseur["cond"]).value
    desig_fourn = ws_valeurs.cell(row=ligne, column=fournisseur["desig_fourn"]).value
    reference = ws_valeurs.cell(row=ligne, column=fournisseur["ref"]).value
    unite_cmd = ws_valeurs.cell(row=ligne, column=fournisseur["unite_cmd"]).value
    prix_ref = ws_valeurs.cell(row=ligne, column=fournisseur["prix_ref"]).value
    prix_cmd = ws_valeurs.cell(row=ligne, column=fournisseur["prix_cmd"]).value

    # Un prix écrit en texte (ex: '104.5' saisi comme chaîne, pas comme nombre) fait planter
    # tous les calculs (prix_cmd / prix_ref) plus loin — on tente de le convertir, et si ce
    # n'est vraiment pas un nombre, on le signale au lieu de planter.
    total_prix_texte = 0
    for champ, valeur in (("prix_ref", prix_ref), ("prix_cmd", prix_cmd)):
        if isinstance(valeur, str):
            try:
                convertie = motor._nombre(valeur)
            except ValueError:
                marque(ws.cell(row=ligne, column=fournisseur[champ]), motor.COULEUR_A_VERIFIER,
                       fournisseur["nom"],
                       f"Valeur ('{valeur}') écrite en texte et pas reconnue comme un nombre.")
                total_prix_texte += 1
                convertie = None
            if champ == "prix_ref":
                prix_ref = convertie
            else:
                prix_cmd = convertie

    if reference is None and conditionnement is None and prix_ref is None and prix_cmd is None:
        return total_prix_texte  # ce fournisseur n'est simplement pas renseigné pour cette ligne

    total = total_prix_texte

    # Produit vendu au poids sans conditionnement fixe (CAS 2 documenté par le métier dans
    # useful_stuff/Exemples unités et prix 6.xlsx — viandes/poissons/fromages/fruits et
    # légumes) : Conditionnement vide, Unité de référence = Unité de commande (KG ou L), et
    # prix de référence = prix de commande (aucune conversion nécessaire) — ce n'est pas une
    # donnée manquante, juste l'absence de récipient fixe. Rempli à 'VRAC' pour le distinguer
    # d'une vraie case vide (qui, elle, reste un problème potentiel à vérifier manuellement).
    if (not conditionnement and prix_ref is not None and prix_cmd is not None
            and unite_ref and motor.normalise_texte(unite_ref) in ("kg", "l", "litre")
            and unite_cmd and motor.normalise_texte(unite_cmd) == motor.normalise_texte(unite_ref)
            and prix_ref == prix_cmd):
        # Correction mécanique écrite directement, sans surlignage ni commentaire (comme dans
        # audit_general.py) : ce n'est pas une décision à valider, juste une convention
        # d'écriture pour une case vide dont le sens est déjà confirmé par les prix.
        ws.cell(row=ligne, column=fournisseur["cond"]).value = "VRAC"
        conditionnement = "VRAC"

    # Référence de plage de cellules Excel ('H33:H66') collée par erreur au milieu du
    # Conditionnement : correction purement mécanique, écrite directement, sans surlignage ni
    # commentaire (comme dans audit_general.py).
    if conditionnement:
        conditionnement_sans_plage, corrige = retire_plage_cellule_collee(conditionnement)
        if corrige:
            ws.cell(row=ligne, column=fournisseur["cond"]).value = conditionnement_sans_plage
            conditionnement = conditionnement_sans_plage

    # Faute de frappe sur un mot de contenant (ex: 'BARQUETE' au lieu de 'BARQUETTE') :
    # seulement quand l'analyse normale échouerait sinon (pas de faux positif sur un mot qui
    # se trouve juste être proche d'un contenant connu par coïncidence). Correction purement
    # orthographique, sans ambiguïté sur le fond — écrite directement, sans surlignage ni
    # commentaire (comme dans audit_general.py).
    if conditionnement and unite_ref:
        conditionnement_propre = nettoie_conditionnement(conditionnement)
        if (piece_carton_candidats(unite_ref, conditionnement_propre) is None
                and determine_base_et_quantite(conditionnement_propre) is None):
            conditionnement_corrige, typo = corrige_faute_frappe_contenant(conditionnement_propre)
            if typo:
                ws.cell(row=ligne, column=fournisseur["cond"]).value = conditionnement_corrige
                conditionnement = conditionnement_corrige

    # Cellule vide : la couleur seule suffit, pas de commentaire (allège le fichier).
    if prix_ref is None:
        cel = ws.cell(row=ligne, column=fournisseur["prix_ref"])
        couleur_affichee = _couleur_affichage(motor.COULEUR_A_VERIFIER)
        cel.fill = PatternFill(start_color=couleur_affichee,
                                end_color=couleur_affichee, fill_type="solid")
        total += 1
    if prix_cmd is None:
        cel = ws.cell(row=ligne, column=fournisseur["prix_cmd"])
        couleur_affichee = _couleur_affichage(motor.COULEUR_A_VERIFIER)
        cel.fill = PatternFill(start_color=couleur_affichee,
                                end_color=couleur_affichee, fill_type="solid")
        total += 1

    # Prix à 0€ : impossible pour un article réellement vendu (presque toujours une donnée
    # manquante côté fournisseur, pas un vrai prix nul) — signalé explicitement sur sa propre
    # cellule. N'a pas de sens de pousser plus loin l'analyse de cohérence unité/prix sur cette
    # ligne (tous les ratios/calculs qui suivent sont basés sur une division par le prix, qui
    # perd tout son sens à 0 — ex: "le prix de référence devrait être X€" n'importe quoi quand
    # le prix de départ est déjà 0) : demandé explicitement par l'utilisateur le 2026-11-10,
    # après l'avoir vu sur de nombreuses lignes du fichier Vivalya MP ARDECHE 24 (prix non
    # communiqués par le fournisseur, visiblement, mais recopiés tels quels comme "0,000 €" par
    # pretraitement_a_formater.py plutôt que laissés vides).
    prix_zero = (prix_ref == 0) or (prix_cmd == 0)
    if prix_ref == 0:
        marque(ws.cell(row=ligne, column=fournisseur["prix_ref"]), COULEUR_PRIX_ZERO,
               fournisseur["nom"],
               "Un prix de 0€ est impossible pour un article réellement vendu — vérifier la "
               "saisie (prix non communiqué par le fournisseur, ou erreur d'export).")
        total += 1
    if prix_cmd == 0:
        marque(ws.cell(row=ligne, column=fournisseur["prix_cmd"]), COULEUR_PRIX_ZERO,
               fournisseur["nom"],
               "Un prix de 0€ est impossible pour un article réellement vendu — vérifier la "
               "saisie (prix non communiqué par le fournisseur, ou erreur d'export).")
        total += 1

    resultat = None
    if unite_ref and prix_ref is not None and prix_cmd is not None and not prix_zero:
        resultat = traite_ligne_etendue(unite_ref, poids_ref, designation, conditionnement,
                                         unite_cmd, prix_ref, prix_cmd, desig_fourn)

        applique_defaut_legume(resultat, lot_valor, designation, conditionnement, unite_cmd,
                                prix_ref, prix_cmd, unite_ref)

        flag_cond = getattr(resultat, "flag_conditionnement", None)
        if flag_cond:
            couleur_cond, texte_cond = flag_cond
            marque(ws.cell(row=ligne, column=fournisseur["cond"]), couleur_cond,
                   fournisseur["nom"], texte_cond)
            total += 1

        # Comparaison du prix à la médiane des autres lignes/catégories désactivée à la
        # demande — seule la cohérence interne de la ligne (unité/prix/conditionnement) reste
        # vérifiée.
        # reconsidere_recalcul_k_vs_indice_prix(resultat, indice_prix, designation, lot_valor,
        #                                        prix_ref, prix_cmd)

        d_final = resultat.nouveau_d if resultat.nouveau_d is not None else unite_ref
        base_final_d = motor.normalise_texte(d_final) if d_final else None

        if col_poids_ref and base_final_d in ("kg", "l", "litre"):
            # L'unité de référence semble être en kg/L — la colonne Poids à l'unité de
            # référence ne sert QUE pour les unités à la pièce. Rien n'est effacé dans cette
            # version (on ne touche à aucune cellule) : juste un repère si une valeur y
            # traîne déjà et n'aurait plus de sens une fois l'unité de référence changée.
            cel_e = ws.cell(row=ligne, column=col_poids_ref)
            if cel_e.value is not None:
                marque(cel_e, motor.COULEUR_A_VERIFIER, fournisseur["nom"],
                       "Le produit semble être vendu au kilo ou au litre — si l'unité de "
                       "référence est corrigée dans ce sens, cette valeur ne servira plus à "
                       "rien et devrait être supprimée.")
                total += 1
        else:
            if col_poids_ref and resultat.nouveau_e not in ("GARDER", "VIDER", None):
                cel_e = ws.cell(row=ligne, column=col_poids_ref)
                if cel_e.value is None:
                    # Case vide : remplie directement (comme pour le numéro de lot), avec une
                    # explication en plus (contrairement à audit_general.py, qui se contente de
                    # la couleur) — cette version s'adresse à quelqu'un qui a besoin de
                    # comprendre pourquoi la case s'est remplie.
                    cel_e.value = resultat.nouveau_e
                    marque(cel_e, motor.COULEUR_UNITE_TRANSFORMEE, fournisseur["nom"],
                           f"Poids rempli à {resultat.nouveau_e} kg : c'est le poids d'une "
                           "pièce déduit de l'emballage (conditionnement) ou de la désignation "
                           "du fournisseur/de l'article.")
                    total += 1
            # Poids à l'unité de référence DÉJÀ rempli (pas vide) : jamais recalculé ni vérifié
            # par le moteur partagé (il part du principe que la valeur existante est bonne) —
            # reconsidere_poids_piece_existant() comble ce manque en le confrontant à ce que le
            # conditionnement/la désignation suggèrent indépendamment.
            couleur_e = getattr(resultat, "couleur_e", None)
            commentaire_e = getattr(resultat, "commentaire_e", None)
            if col_poids_ref and couleur_e and commentaire_e:
                marque(ws.cell(row=ligne, column=col_poids_ref), couleur_e,
                       fournisseur["nom"], commentaire_e)
                total += 1

        nouveau_f = getattr(resultat, "nouveau_f", None)
        if col_nb_pieces and nouveau_f is not None:
            cel_f = ws.cell(row=ligne, column=col_nb_pieces)
            if cel_f.value is None:
                marque(cel_f, motor.COULEUR_UNITE_TRANSFORMEE, fournisseur["nom"],
                       f"Le nombre de pièces semble être {nouveau_f}, d'après l'emballage "
                       "(conditionnement).")
                total += 1

        d_differe = (resultat.nouveau_d is not None
                     and motor.normalise_texte(resultat.nouveau_d) != motor.normalise_texte(unite_ref))
        l_differe = (resultat.nouveau_l is not None
                     and motor.normalise_texte(resultat.nouveau_l) != motor.normalise_texte(unite_cmd))
        k_differe = (resultat.nouveau_k is not None
                     and abs(resultat.nouveau_k - prix_ref) > 0.0005)

        # VERSION "COMMENTAIRES SEULEMENT" : aucune cellule D/K/L n'est modifiée, même quand
        # le script est confiant. On se contente d'un commentaire simple, en langage courant,
        # expliquant ce qu'on pense que la valeur devrait être.
        #
        # EXCEPTION pour D : une simple synonymie déjà reconnue (kilo/kilogramme -> KG, litre
        # -> L, pièce/piece -> PC) n'est pas une décision de fond, juste une question
        # d'écriture — écrite directement, sans surlignage ni commentaire. Cas particulier :
        # 'Unité'/'unite' n'est PAS converti en 'PC' ici, même en silence : 'Unité' est un code
        # accepté par la base à part entière (voir la feuille 'Unités' du fichier de
        # référence), pas juste une autre façon d'écrire 'pièce' — on le laisse tel quel.
        orig_d_norm = motor.normalise_texte(unite_ref) if unite_ref else None
        cible_d_norm = motor.normalise_texte(resultat.nouveau_d) if resultat.nouveau_d else None
        synonyme_pur_d = (
            (cible_d_norm == "kg" and orig_d_norm in ("kg", "kilo", "kilogramme"))
            or (cible_d_norm == "l" and orig_d_norm in ("l", "litre"))
            or (cible_d_norm == "pc" and orig_d_norm in ("pc", "piece", "pièce")))
        if d_differe and orig_d_norm in ("unite", "unité") and cible_d_norm == "pc":
            d_differe = False  # 'Unité' reste tel quel, rien à faire ni à dire
        elif d_differe and synonyme_pur_d:
            ws.cell(row=ligne, column=fournisseur["_col_unite_ref"]).value = resultat.nouveau_d
            d_differe = False  # déjà écrit silencieusement, pas de commentaire en plus
        if d_differe:
            marque(ws.cell(row=ligne, column=fournisseur["_col_unite_ref"]),
                   motor.COULEUR_UNITE_TRANSFORMEE, fournisseur["nom"],
                   f"D'après la comparaison des prix et l'emballage, l'unité de référence "
                   f"semble plutôt être '{resultat.nouveau_d}' (ici : '{unite_ref}').")
            total += 1
        # EXCEPTION pour L : une unité de commande déjà correcte mais écrite en abréviation
        # reconnue (ex: 'BQT' pour 'barquette') est uniformisée directement, sans surlignage ni
        # commentaire — ce n'est pas une incohérence, juste une autre façon d'écrire la même
        # chose (voir ABREVIATIONS_CONTENANT_RECONNUES).
        if l_differe:
            abrege_reconnu = ABREVIATIONS_CONTENANT_RECONNUES.get(motor.normalise_texte(unite_cmd))
            if (abrege_reconnu and isinstance(resultat.nouveau_l, str)
                    and motor.normalise_texte(abrege_reconnu) == motor.normalise_texte(resultat.nouveau_l)):
                ws.cell(row=ligne, column=fournisseur["unite_cmd"]).value = resultat.nouveau_l.upper()
                l_differe = False
        if l_differe:
            # Cas particulier 'LOT DE N' : expliqué directement dans le Conditionnement
            # (jamais écrit, juste commenté), pas la peine de le répéter sur l'unité de
            # commande avec le même niveau de détail.
            valeur_l_affichee = resultat.nouveau_l.upper() if isinstance(resultat.nouveau_l, str) else resultat.nouveau_l
            m_lot = RE_LOT_DE_N_UNITE_CMD.match(valeur_l_affichee) if isinstance(valeur_l_affichee, str) else None
            if m_lot:
                n_lot = m_lot.group(1)
                texte_cond_actuel = ws.cell(row=ligne, column=fournisseur["cond"]).value
                if not (texte_cond_actuel and re.search(r"\blot\b", str(texte_cond_actuel), re.I)):
                    marque(ws.cell(row=ligne, column=fournisseur["cond"]),
                           motor.COULEUR_UNITE_TRANSFORMEE, fournisseur["nom"],
                           f"On dirait que ce produit se commande par lot de {n_lot} pièces.")
                    total += 1
                marque(ws.cell(row=ligne, column=fournisseur["unite_cmd"]),
                       motor.COULEUR_UNITE_TRANSFORMEE, fournisseur["nom"],
                       f"L'unité de commande semble être un lot de {n_lot} pièces (ici : "
                       f"'{unite_cmd}').")
            else:
                marque(ws.cell(row=ligne, column=fournisseur["unite_cmd"]),
                       motor.COULEUR_UNITE_TRANSFORMEE, fournisseur["nom"],
                       f"D'après l'emballage, l'unité de commande semble plutôt être "
                       f"'{resultat.nouveau_l}' (ici : '{unite_cmd}').")
            total += 1

        if resultat.couleur_d in COULEURS_INCOHERENCE and resultat.commentaire_d and (
                not d_differe) and resultat.nouveau_d is None:
            # Réutilise resultat.commentaire_d tel quel (même correction que pour K et L dans
            # cette fonction, le 2026-11-13) — jeter ce texte spécifique pour un texte générique
            # a déjà fait perdre des explications utiles à plusieurs reprises (voir plus haut).
            marque(ws.cell(row=ligne, column=fournisseur["_col_unite_ref"]),
                   resultat.couleur_d, fournisseur["nom"], resultat.commentaire_d)
            total += 1
        if k_differe:
            # Réutilise resultat.commentaire_k tel quel (comme le fait déjà le 'elif' juste
            # en dessous pour le cas couleur_k sans nouveau_k) — AVANT le 2026-11-13, ce bloc
            # reconstruisait son propre texte générique ("d'après la comparaison des prix"),
            # qui jetait l'explication déjà écrite par la règle d'origine (ex: le détail du
            # calcul "Prix de commande ÷ quantité du conditionnement", qui dit explicitement
            # POURQUOI deux lectures sont possibles — demandé par l'utilisatrice sur
            # LOGIFRAIS Lot 13, lignes 12-18, où le texte générique ne mentionnait jamais le
            # Conditionnement). resultat.commentaire_k est garanti non vide ici : la boucle de
            # garde-fou dans traite_ligne_etendue() synthétise un texte minimal dès qu'une
            # couleur est posée sans commentaire.
            marque(ws.cell(row=ligne, column=fournisseur["prix_ref"]),
                   resultat.couleur_k or motor.COULEUR_RATIO_SUSPECT, fournisseur["nom"],
                   resultat.commentaire_k)
            total += 1
        elif resultat.couleur_k in COULEURS_INCOHERENCE and resultat.commentaire_k:
            # Réutilise le texte déjà préparé (resultat.commentaire_k), spécifique à la règle
            # qui a posé ce signalement — jamais un texte générique à la place : ce dernier
            # existe toujours dès qu'on arrive ici (la condition l'exige déjà), donc le
            # remplacer par un texte générique ne faisait que jeter une explication utile déjà
            # écrite (même bug que celui corrigé le 2026-11-10 sur le message "comparaison des
            # prix" de k_differe, juste au-dessus). Repéré en ajoutant la nouvelle règle
            # "Conditionnement indique N pièces, mais Prix de commande = Prix de référence" :
            # le texte spécifique disparaissait ici, remplacé par "ne semble pas correspondre à
            # l'emballage..." qui ne dit rien sur le N pièces en cause.
            marque(ws.cell(row=ligne, column=fournisseur["prix_ref"]),
                   resultat.couleur_k, fournisseur["nom"], resultat.commentaire_k)
            total += 1
        if (resultat.couleur_l in COULEURS_INCOHERENCE and resultat.commentaire_l
                and (not l_differe) and resultat.nouveau_l is None):
            # Le 'resultat.nouveau_l is None' est important (même garde-fou déjà en place
            # pour D juste au-dessus) : sans lui, une règle qui propose une valeur pour L mais
            # qui se trouve être DÉJÀ la bonne (nouveau_l == unite_cmd, donc l_differe=False)
            # tombait quand même ici et affichait à tort "ne correspond pas", alors que rien
            # n'est incohérent — ex: un contenant extérieur confirmé qui s'appelait déjà
            # correctement 'CARTON'.
            # Réutilise resultat.commentaire_l tel quel (même correction que pour K ci-dessus,
            # le 2026-11-13) — ex: la question de vérification posée par
            # reconsidere_contenant_seul_deja_coherent ('Pot ind x24pc', ratio ≈ 24 confirmé,
            # mais est-ce 1 pièce ou le groupe de 24 ?) disparaissait ici, remplacée par ce
            # texte générique qui ne dit rien du tout sur le ratio confirmé.
            marque(ws.cell(row=ligne, column=fournisseur["unite_cmd"]),
                   resultat.couleur_l, fournisseur["nom"], resultat.commentaire_l)
            total += 1
        if resultat.couleur_m in COULEURS_INCOHERENCE and resultat.commentaire_m:
            # Réutilise resultat.commentaire_m tel quel (même correction que pour K/D/L
            # ci-dessus, le 2026-11-13).
            marque(ws.cell(row=ligne, column=fournisseur["prix_cmd"]),
                   resultat.couleur_m, fournisseur["nom"], resultat.commentaire_m)
            total += 1

        # Signalement des prix "outliers" (comparés à la médiane des autres lignes/catégories)
        # désactivé à la demande — seule la cohérence interne de la ligne reste vérifiée.
        # if indice_prix:
        #     base_final = _base_comparable(resultat.nouveau_d or unite_ref)
        #     k_final = resultat.nouveau_k if resultat.nouveau_k is not None else prix_ref
        #     if base_final in ("kg", "l") and k_final and k_final > 0:
        #         def signale_prix_outlier(stats_groupe, seuil, portee, origine):
        #             mediane, n_observations = stats_groupe
        #             ratio = k_final / mediane
        #             if ratio <= seuil and ratio >= (1 / seuil):
        #                 return 0
        #             comparaison = (f"×{round(ratio, 1)}" if ratio >= 1
        #                             else f"÷{round(1 / ratio, 1)}")
        #             marque(ws.cell(row=ligne, column=fournisseur["prix_ref"]),
        #                    motor.COULEUR_PRIX_OUTLIER, fournisseur["nom"],
        #                    f"Prix de référence ({k_final} / {base_final}) très éloigné de "
        #                    f"{portee} ({n_observations} lignes comparables{origine}) : médiane "
        #                    f"{round(mediane, 4)} / {base_final}, soit un facteur {comparaison}. "
        #                    "Peut être une erreur de saisie (zéro en trop/en moins, confusion "
        #                    "d'unité...) ou un vrai écart de prix — à vérifier.")
        #             return 1
        #
        #         stats_produit = indice_prix["produit"].get(
        #             (base_final, motor.normalise_pour_doublon(designation)))
        #         if stats_produit:
        #             total += signale_prix_outlier(
        #                 stats_produit, 3, f"celui des autres lignes de '{designation}'", "")
        #
        #         if lot_valor:
        #             stats_categorie = indice_prix["categorie"].get(
        #                 (base_final, motor.normalise_pour_doublon(lot_valor)))
        #             if stats_categorie:
        #                 total += signale_prix_outlier(
        #                     stats_categorie, 5, f"celui de la catégorie '{lot_valor}'",
        #                     f", catégorie '{lot_valor}'")
    else:
        # Prix manquant(s) : aucune analyse de cohérence n'est possible, mais la pure
        # synonymie 'pièce'/'piece' -> 'PC' reste appliquée (voir normalise_ecriture_unite_ref)
        # — sinon elle ne se déclenche jamais pour les fichiers sans prix de commande (ex:
        # BPUR FRESCA). JAMAIS marqué (pas de couleur ni de commentaire).
        maj_d = normalise_ecriture_unite_ref(unite_ref)
        if maj_d:
            ws.cell(row=ligne, column=fournisseur["_col_unite_ref"]).value = maj_d

    # Si l'unité de commande vient d'être corrigée automatiquement (mot repris du
    # conditionnement, contenant à double imbrication, 'LOT DE N'...), valider contre la
    # NOUVELLE valeur, pas l'ancienne — sinon on re-signale à tort ce qui vient justement
    # d'être corrigé.
    unite_cmd_a_verifier = (resultat.nouveau_l
                             if resultat is not None and resultat.nouveau_l is not None
                             else unite_cmd)
    # Une règle plus précoce a pu déjà poser une simple QUESTION de vérification sur L SANS
    # proposer de nouvelle valeur (couleur_l posée, nouveau_l resté None — ex: 'CARTON DE 4 X
    # 2,5 KG' avec Unité de commande 'SACH', ou 'Pot ind x24pc') : cette vérification finale,
    # qui ne sait que comparer l'unité de commande au conditionnement depuis zéro, écraserait
    # sinon cette question déjà posée avec sa propre lecture (souvent moins précise, le
    # récipient EXTÉRIEUR plutôt que le sous-niveau visé). Corrigé le 2026-11-30.
    deja_signale_sans_valeur = (resultat is not None and resultat.couleur_l is not None
                                 and resultat.nouveau_l is None)
    # Le ratio Prix commande ÷ Prix référence a déjà confirmé que l'Unité de commande actuelle
    # correspond au Conditionnement (règle n°88/92, ex: 'BOITE' confirmé par 'bt x 57 pc 14 g') —
    # cette vérification finale, qui ne compare qu'au texte de la Désignation sans connaître le
    # prix, ne doit pas ajouter un avertissement par-dessus une correspondance déjà confirmée
    # mathématiquement (ex: 'BOITE' qui "ne semble pas correspondre" à un mot 'plateau' trouvé
    # dans la Désignation, alors que le prix confirme déjà 'BOITE'). Demandé le 2026-11-30
    # (catalogue n°96, lignes 191/194 : la correspondance au Conditionnement et au prix prime sur
    # un simple mot de la Désignation qui ne concorde pas).
    ratio_deja_confirme_prix = resultat is not None and getattr(resultat, "ratio_pc_deja_confirme", False)
    if unite_cmd_a_verifier and not deja_signale_sans_valeur and not ratio_deja_confirme_prix:
        ok, message = verifie_unite_commande_etendue(unite_cmd_a_verifier, conditionnement,
                                                       designation)
        if not ok:
            # Le récipient nommé dans le Conditionnement reste fiable même quand la quantité
            # ne peut pas être confirmée (ex: 'CARTON 10 POCHE', aucun poids donné) — on le
            # reprend directement, sauf quand l'unité de commande actuelle est déjà KG/L
            # (commander au poids reste un choix valable, voir plus haut dans cette fonction).
            base_cmd_actuelle = motor.normalise_texte(unite_cmd_a_verifier)
            mot_trouve = (None if base_cmd_actuelle in ("kg", "l", "litre")
                          else mot_contenant_dans_conditionnement(conditionnement))
            abrege = motor.CONTENANT_ABREGE.get(mot_trouve, mot_trouve.upper()) if mot_trouve else None
            cel_l = ws.cell(row=ligne, column=fournisseur["unite_cmd"])
            if abrege and motor.normalise_texte(abrege) != base_cmd_actuelle:
                # Abréviation déjà reconnue du bon récipient (ex: 'BTL' pour 'bouteille') :
                # pas une incohérence, rien à signaler. Comparaison sur la forme canonique
                # (voir abrege_deja_ecrit_resolu).
                if abrege_deja_ecrit_resolu(base_cmd_actuelle) != abrege:
                    marque(cel_l, motor.COULEUR_UNITE_TRANSFORMEE, fournisseur["nom"],
                           f"D'après l'emballage, l'unité de commande semble plutôt être "
                           f"'{abrege}'.")
                    total += 1
            else:
                marque(cel_l, motor.COULEUR_A_VERIFIER, fournisseur["nom"],
                       "L'unité de commande ne semble pas correspondre à l'emballage — à "
                       "vérifier à la main.")
                total += 1

    col_origine = fournisseur.get("origine")
    if col_origine:
        valeur_origine = ws_valeurs.cell(row=ligne, column=col_origine).value
        ok, message = verifie_origine(valeur_origine)
        if not ok:
            marque(ws.cell(row=ligne, column=col_origine), motor.COULEUR_A_VERIFIER,
                   fournisseur["nom"], message)
            total += 1

    # Bio/Label détectés depuis la Désignation (article ou fournisseur) quand mentionnés
    # explicitement — ne remplit que des cellules vides, ne déduit jamais rien. Une cellule
    # vide ne veut donc dire QUE "non détecté dans le texte", pas "confirmé non bio/non
    # labellisé" — colorée (comme les autres remplissages automatiques) mais sans commentaire.
    def _case_vide(valeur):
        # Une case vidée au clavier garde parfois une chaîne vide ('') plutôt que None — à
        # traiter comme vide elle aussi, sinon le remplissage automatique ne se déclenche
        # jamais sur ces cases-là (ex: 'CE2' jamais rempli dans Label alors que la case
        # affichait vide, parce qu'elle contenait '' et pas None).
        return valeur is None or (isinstance(valeur, str) and not valeur.strip())

    texte_bio_label = f"{designation or ''} {desig_fourn or ''}"
    col_bio = fournisseur.get("bio")
    if col_bio:
        cel_bio = ws.cell(row=ligne, column=col_bio)
        if (_case_vide(cel_bio.value) and RE_BIO_DETECTE.search(texte_bio_label)
                and not RE_BIO_NEGATION.search(texte_bio_label)):
            cel_bio.value = "X"
            couleur_affichee = _couleur_affichage(motor.COULEUR_UNITE_TRANSFORMEE)
            cel_bio.fill = PatternFill(start_color=couleur_affichee,
                                        end_color=couleur_affichee, fill_type="solid")
    col_label = fournisseur.get("label")
    if col_label:
        cel_label = ws.cell(row=ligne, column=col_label)
        if _case_vide(cel_label.value):
            m_label = RE_LABEL_DETECTE.search(texte_bio_label)
            if m_label:
                cel_label.value = m_label.group().upper()
                couleur_affichee = _couleur_affichage(motor.COULEUR_UNITE_TRANSFORMEE)
                cel_label.fill = PatternFill(start_color=couleur_affichee,
                                              end_color=couleur_affichee, fill_type="solid")

    if reference and RE_REFERENCES_MULTIPLES.search(str(reference)):
        marque(ws.cell(row=ligne, column=fournisseur["ref"]), motor.COULEUR_A_VERIFIER,
               fournisseur["nom"],
               f"Plusieurs références semblent présentes dans cette cellule ('{reference}'). "
               "Vérifiez laquelle est la bonne, ou s'il s'agit de plusieurs produits "
               "différents, séparez-les en une ligne par article/référence.")
        total += 1

    message_unite_prix = verifie_coherence_unite_prix_identiques(
        resultat, unite_ref, unite_cmd, prix_ref, prix_cmd, conditionnement)
    if message_unite_prix:
        marque(ws.cell(row=ligne, column=fournisseur["prix_cmd"]), motor.COULEUR_RATIO_SUSPECT,
               fournisseur["nom"], message_unite_prix)
        total += 1

    return total


def detecte_lignes_dupliquees(ws_valeurs, ligne_debut, col_designation, derniere_colonne):
    """Repère les lignes STRICTEMENT dupliquées : toutes les colonnes identiques, Désignation
    de l'article comprise (tolère juste un espace en trop/la casse, via normalise_pour_doublon).
    Une même Référence + même prix mais une Désignation réellement différente (ex: 'BIO' vs
    'LR') n'est PAS une duplicata complète — ce cas reste couvert par
    signale_copies_possibles_fournisseur()/signale_designation_dupliquee(), qui ne se
    trompent pas sur un simple écart de référence/prix entre deux produits distincts. Exige un
    minimum de valeurs réellement remplies pour éviter que deux lignes très peu renseignées
    (juste Marché/Lot/Fournisseur) ne soient prises pour des doublons."""
    MINIMUM_CHAMPS_REMPLIS = 8

    colonnes_cle = list(range(1, derniere_colonne + 1))
    lignes_vues = {}
    for ligne in range(ligne_debut, ws_valeurs.max_row + 1):
        designation = ws_valeurs.cell(row=ligne, column=col_designation).value
        if not designation:
            continue
        valeurs = [ws_valeurs.cell(row=ligne, column=c).value for c in colonnes_cle]
        if sum(1 for v in valeurs if v not in (None, "")) < MINIMUM_CHAMPS_REMPLIS:
            continue
        cle = tuple(motor.normalise_pour_doublon(v) for v in valeurs)
        lignes_vues.setdefault(cle, []).append(ligne)

    doublons = {}
    for lignes in lignes_vues.values():
        if len(lignes) < 2:
            continue
        for ligne in lignes:
            doublons[ligne] = ([l for l in lignes if l != ligne], True)
    return doublons


def marque_lignes_dupliquees(ws, doublons, col_designation):
    total = 0
    for ligne, (autres, _designations_identiques) in doublons.items():
        premiere_occurrence = min([ligne] + autres)
        if ligne == premiere_occurrence:
            continue

        fill_rouge = PatternFill(start_color=COULEUR_DUPLICATA, end_color=COULEUR_DUPLICATA,
                                  fill_type="solid")
        # 'ws.max_column' scanne TOUTES les cellules déjà touchées de la feuille à chaque
        # accès (propriété non mise en cache d'openpyxl) — le ressortir du 'for ligne'
        # transformerait un simple O(lignes dupliquées) en O(lignes × cellules de la feuille),
        # déjà vu provoquer un ralentissement de plusieurs dizaines de secondes par fichier.
        derniere_colonne = ws.max_column
        for colonne in range(1, derniere_colonne + 1):
            ws.cell(row=ligne, column=colonne).fill = fill_rouge

        cel = ws.cell(row=ligne, column=col_designation)
        texte = (f"Ligne strictement dupliquée (contenu identique) de la ligne "
                 f"{premiere_occurrence}. Toute la ligne est surlignée en rouge — ce "
                 "script ne supprime rien, à vous de choisir laquelle garder.")
        _pose_commentaire(cel, texte)
        total += 1
    return total


def signale_designation_dupliquee(ws, ws_valeurs, ligne_debut, col_designation, fournisseurs,
                                   lignes_a_exclure, col_lot=None):
    """Signale les lignes qui partagent exactement la même Désignation de l'article qu'une
    autre ligne, sur deux plans indépendants (une ligne peut recevoir les deux signalements) :
      1. Au moins un même fournisseur (même produit décrit deux fois chez le MÊME fournisseur —
         pas besoin que le reste de la ligne diffère aussi, juste que ce ne soit pas déjà un
         doublon complet). Même désignation mais fournisseurs totalement différents n'est PAS
         signalé pour ce premier cas : avoir le même produit chez différents fournisseurs est
         normal, pas une entrée en double.
      2. Un Lot DIFFÉRENT (quand renseigné des deux côtés) : deux lots distincts ne devraient
         pas décrire le même produit avec un texte rigoureusement identique — il manque
         forcément une information distinctive (variété, poids, origine, label...) dans au
         moins l'une des deux désignations, sinon rien ne permet de les différencier.
    'lignes_a_exclure' : lignes qui font partie d'un doublon COMPLET (toute la ligne identique,
    pas seulement la désignation) — déjà repeintes en rouge par ailleurs, elles ne comptent
    pas ici."""
    groupes = {}
    for ligne in range(ligne_debut, ws_valeurs.max_row + 1):
        if ligne in lignes_a_exclure:
            continue
        designation = ws_valeurs.cell(row=ligne, column=col_designation).value
        if designation:
            groupes.setdefault(motor.normalise_pour_doublon(designation), []).append(ligne)

    def noms_fournisseurs(ligne):
        noms = set()
        for f in fournisseurs:
            valeur = ws_valeurs.cell(row=ligne, column=f["cond"] - 1).value
            if valeur:
                noms.add(motor.normalise_pour_doublon(valeur))
        return noms

    def lot_de(ligne):
        if not col_lot:
            return None
        valeur = ws_valeurs.cell(row=ligne, column=col_lot).value
        return str(valeur).strip() if valeur else None

    total = 0
    for lignes in groupes.values():
        if len(lignes) < 2:
            continue
        noms_par_ligne = {l: noms_fournisseurs(l) for l in lignes}
        lots_par_ligne = {l: lot_de(l) for l in lignes}
        for ligne in lignes:
            marque_ici = False

            autres_fournisseur = [l for l in lignes if l != ligne
                                   and (noms_par_ligne[l] & noms_par_ligne[ligne])]
            if autres_fournisseur:
                marque(ws.cell(row=ligne, column=col_designation), motor.COULEUR_COPIE_POSSIBLE,
                       None,
                       f"Même Désignation de l'article que la ligne "
                       f"{' et '.join(str(l) for l in autres_fournisseur)} (même fournisseur) — "
                       "à comparer, peut être une vraie variante ou une entrée en double.")
                marque_ici = True

            if lots_par_ligne[ligne]:
                autres_lot = [(l, lots_par_ligne[l]) for l in lignes
                              if l != ligne and lots_par_ligne[l]
                              and lots_par_ligne[l] != lots_par_ligne[ligne]]
                if autres_lot:
                    marque(ws.cell(row=ligne, column=col_designation), motor.COULEUR_RATIO_SUSPECT,
                           None,
                           "Même Désignation de l'article que la ligne "
                           f"{' et '.join(str(l) for l, _ in autres_lot)}, mais un Lot différent "
                           f"({' , '.join(sorted({lo for _, lo in autres_lot}))} au lieu de "
                           f"'{lots_par_ligne[ligne]}') — deux lots distincts ne peuvent pas "
                           "partager une désignation rigoureusement identique : il manque une "
                           "information distinctive (variété, poids, origine, label...) dans au "
                           "moins l'une des deux lignes.")
                    marque_ici = True

            if marque_ici:
                total += 1
    return total


def signale_champs_obligatoires_optionnels(ws, ligne_debut, col_marche, col_lot,
                                            col_designation, col_unite_ref, fournisseurs,
                                            lignes_a_supprimer):
    """Pour chaque ligne qui contient AU MOINS une donnée (une ligne totalement vide est déjà
    gérée ailleurs comme candidate à la suppression, et une ligne entièrement repeinte en rouge
    — doublon complet ou résiduelle sans désignation ni prix — est ignorée ici via
    'lignes_a_supprimer', pour ne pas recouvrir partiellement ce rouge) :
      - signale en orange les champs OBLIGATOIRES vides (Marché, Lot, Désignation de
        l'article, Unité de référence, et par bloc Fournisseur : le nom du fournisseur, l'Unité
        de commande, le Prix de référence, le Prix de commande) — sans eux, l'intégration dans
        la base ne sera pas possible ;
      - signale en gris les champs OPTIONNELS vides, par bloc Fournisseur : Conditionnement,
        Désignation fournisseur, Référence produit — conseillés, pas bloquants.
    Un bloc Fournisseur N entièrement vide n'est jamais signalé : il n'a simplement pas
    participé à cette ligne (le bloc Fournisseur 2/3 n'existe que pour comparaison avec le 1,
    pas un champ à remplir systématiquement). Lit l'état FINAL des cellules (ws, pas ws_valeurs)
    : exécuté en tout dernier, après tout remplissage automatique (Marché/Lot recopiés, Unité de
    référence déduite...), pour ne signaler que ce qui reste réellement vide."""
    def vide(valeur):
        return valeur is None or (isinstance(valeur, str) and valeur.strip() == "")

    total = 0

    def marque_champ(ligne, colonne, obligatoire, nom_champ):
        nonlocal total
        if obligatoire:
            # Voir le commentaire équivalent dans audit_general.py : le préfixe "Champ
            # obligatoire vide" est ce que calcule_categories_rapport recherche pour classer
            # ce commentaire dans la bonne catégorie (bug trouvé le 2026-10-30).
            marque(ws.cell(row=ligne, column=colonne), COULEUR_CHAMP_OBLIGATOIRE_VIDE, None,
                   f"Champ obligatoire vide : sans {nom_champ} de l'article, l'intégration ne "
                   "sera pas possible.")
        else:
            marque(ws.cell(row=ligne, column=colonne), motor.COULEUR_A_VERIFIER, None,
                   f"Champ optionnel vide : sans {nom_champ} de l'article, l'intégration sera "
                   "possible mais il est conseillé de le renseigner pour une meilleure qualité "
                   "des données.")
        total += 1

    for ligne in range(ligne_debut, ws.max_row + 1):
        if ligne in lignes_a_supprimer:
            continue

        marche_val = ws.cell(row=ligne, column=col_marche).value if col_marche else None
        lot_val = ws.cell(row=ligne, column=col_lot).value if col_lot else None
        designation_val = ws.cell(row=ligne, column=col_designation).value
        unite_ref_val = ws.cell(row=ligne, column=col_unite_ref).value

        blocs = []
        for f in fournisseurs:
            valeurs = {
                "nom": ws.cell(row=ligne, column=f["cond"] - 1).value,
                "cond": ws.cell(row=ligne, column=f["cond"]).value,
                "desig_fourn": ws.cell(row=ligne, column=f["desig_fourn"]).value,
                "ref": ws.cell(row=ligne, column=f["ref"]).value,
                "prix_ref": ws.cell(row=ligne, column=f["prix_ref"]).value,
                "unite_cmd": ws.cell(row=ligne, column=f["unite_cmd"]).value,
                "prix_cmd": ws.cell(row=ligne, column=f["prix_cmd"]).value,
            }
            blocs.append((f, valeurs))

        ligne_a_des_donnees = (
            not vide(marche_val) or not vide(lot_val) or not vide(designation_val)
            or not vide(unite_ref_val)
            or any(any(not vide(v) for v in valeurs.values()) for _, valeurs in blocs))
        if not ligne_a_des_donnees:
            continue  # ligne totalement vide : gérée ailleurs (candidate à la suppression)

        if col_marche and vide(marche_val):
            marque_champ(ligne, col_marche, True, "le Marché")
        if col_lot and vide(lot_val):
            marque_champ(ligne, col_lot, True, "le Lot")
        if vide(designation_val):
            marque_champ(ligne, col_designation, True, "la Désignation")
        if vide(unite_ref_val):
            marque_champ(ligne, col_unite_ref, True, "l'Unité de référence")

        for f, valeurs in blocs:
            if not any(not vide(v) for v in valeurs.values()):
                continue  # bloc Fournisseur entièrement vide : n'a pas participé, on l'ignore
            if vide(valeurs["nom"]):
                marque_champ(ligne, f["cond"] - 1, True, f"le nom du {f['nom']}")
            if vide(valeurs["unite_cmd"]):
                marque_champ(ligne, f["unite_cmd"], True, "l'Unité de commande")
            if vide(valeurs["prix_ref"]):
                marque_champ(ligne, f["prix_ref"], True, "le Prix de référence")
            if vide(valeurs["prix_cmd"]):
                marque_champ(ligne, f["prix_cmd"], True, "le Prix de commande")
            if vide(valeurs["cond"]):
                marque_champ(ligne, f["cond"], False, "le Conditionnement")
            if vide(valeurs["desig_fourn"]):
                marque_champ(ligne, f["desig_fourn"], False, "la Désignation fournisseur")
            if vide(valeurs["ref"]):
                marque_champ(ligne, f["ref"], False, "la Référence produit")
    return total


def signale_copies_possibles_fournisseur(ws, ws_valeurs, ligne_debut, fournisseur,
                                          lignes_a_exclure=()):
    """'lignes_a_exclure' : lignes qui font partie d'un doublon COMPLET (toute la ligne
    identique) — déjà repeintes en rouge par ailleurs, avec un commentaire qui ne laisse aucune
    ambiguïté. Les exclure ici évite de suggérer une 'comparaison' entre deux lignes dont on
    sait déjà avec certitude qu'elles sont identiques."""
    groupes = {}
    groupes_ref_seule = {}
    for ligne in range(ligne_debut, ws_valeurs.max_row + 1):
        if ligne in lignes_a_exclure:
            continue
        ref = ws_valeurs.cell(row=ligne, column=fournisseur["ref"]).value
        k = ws_valeurs.cell(row=ligne, column=fournisseur["prix_ref"]).value
        if ref and k:
            groupes.setdefault((ref, k), []).append(ligne)
        if ref:
            groupes_ref_seule.setdefault(ref, []).append((ligne, k))

    total = 0
    lignes_deja_marquees = set()
    for (ref, k), lignes in groupes.items():
        if len(lignes) < 2:
            continue
        for ligne in lignes:
            autres = [str(l) for l in lignes if l != ligne]
            marque(ws.cell(row=ligne, column=fournisseur["ref"]), motor.COULEUR_COPIE_POSSIBLE,
                   fournisseur["nom"],
                   f"Copie possible : même Référence produit ({ref}) et même prix de "
                   f"référence ({k}) que la ligne {' et '.join(autres)}. À comparer — peut "
                   "être une simple variante/faute de frappe de désignation.")
            total += 1
            lignes_deja_marquees.add(ligne)

    # Même Référence produit répétée, mais avec un prix de référence DIFFÉRENT — demandé le
    # 2026-12-01. Jusqu'ici, ce n'était signalé QUE quand référence ET prix étaient identiques
    # ensemble (ci-dessus) : une référence dupliquée avec un prix différent passait inaperçue,
    # alors que c'est potentiellement plus préoccupant (confusion de code produit entre deux
    # articles distincts, ou prix mis à jour sur une seule des lignes). COULEUR_A_VERIFIER (pas
    # COULEUR_RATIO_SUSPECT) : ambigu, pas forcément une erreur — un même code peut légitimement
    # réapparaître avec un prix différent dans certains contextes métier, à vérifier soi-même.
    # Exclut les lignes déjà marquées ci-dessus (même référence ET même prix qu'une autre
    # ligne) : cette ligne a déjà son signalement, pas la peine d'en ajouter un second qui ne
    # ferait que répéter la même référence avec un angle différent.
    for ref, occurrences in groupes_ref_seule.items():
        prix_distincts = {k for _, k in occurrences if k is not None}
        if len(prix_distincts) < 2:
            continue
        for ligne, k in occurrences:
            if ligne in lignes_deja_marquees or k is None:
                continue
            autres = [(l, kk) for l, kk in occurrences if l != ligne and kk != k]
            if not autres:
                continue
            autres_txt = ", ".join(f"ligne {l} ({kk})" for l, kk in autres)
            marque(ws.cell(row=ligne, column=fournisseur["ref"]), motor.COULEUR_A_VERIFIER,
                   fournisseur["nom"],
                   f"Même Référence produit ({ref}) qu'une autre ligne ({autres_txt}), mais "
                   f"avec un prix de référence différent ici ({k}) — vérifier s'il s'agit "
                   "d'une confusion de code produit entre deux articles distincts, ou d'un "
                   "prix pas mis à jour.")
            total += 1
    return total


def comble_marche_lot(ws, ws_valeurs, ligne_debut, col_designation, col_marche, col_lot):
    """Quand une ligne a tout de rempli SAUF Marché et Lot : si la ligne juste au-dessus et
    celle juste en-dessous ont le MÊME Marché/Lot, on les recopie (ligne "sandwich"). Sinon,
    la cellule est surlignée pour demander de préciser le Marché/Lot correspondant."""
    if not col_marche and not col_lot:
        return 0, 0
    total_rempli = total_signale = 0
    for ligne in range(max(ligne_debut + 1, ligne_debut), ws_valeurs.max_row):
        if not ws_valeurs.cell(row=ligne, column=col_designation).value:
            continue
        marche_vide = col_marche and not ws_valeurs.cell(row=ligne, column=col_marche).value
        lot_vide = col_lot and not ws_valeurs.cell(row=ligne, column=col_lot).value
        if not (marche_vide or lot_vide):
            continue

        marche_dessus = ws_valeurs.cell(row=ligne - 1, column=col_marche).value if col_marche else None
        marche_dessous = ws_valeurs.cell(row=ligne + 1, column=col_marche).value if col_marche else None
        lot_dessus = ws_valeurs.cell(row=ligne - 1, column=col_lot).value if col_lot else None
        lot_dessous = ws_valeurs.cell(row=ligne + 1, column=col_lot).value if col_lot else None

        marche_ok = (not col_marche) or (marche_dessus is not None and marche_dessus == marche_dessous)
        lot_ok = (not col_lot) or (lot_dessus is not None and lot_dessus == lot_dessous)

        if marche_ok and lot_ok:
            if col_marche and marche_vide:
                marque(ws.cell(row=ligne, column=col_marche), motor.COULEUR_UNITE_TRANSFORMEE,
                       None,
                       f"Les lignes juste au-dessus et en-dessous ont le même Marché "
                       f"('{marche_dessus}') — celui-ci devrait sans doute être le même.")
            if col_lot and lot_vide:
                marque(ws.cell(row=ligne, column=col_lot), motor.COULEUR_UNITE_TRANSFORMEE,
                       None,
                       f"Les lignes juste au-dessus et en-dessous ont le même Lot "
                       f"('{lot_dessus}') — celui-ci devrait sans doute être le même.")
            total_rempli += 1
        else:
            if col_marche and marche_vide:
                marque(ws.cell(row=ligne, column=col_marche), motor.COULEUR_A_VERIFIER, None,
                       "Le Marché est vide, et les lignes voisines ne permettent pas de "
                       "deviner lequel mettre — à préciser à la main.")
            if col_lot and lot_vide:
                marque(ws.cell(row=ligne, column=col_lot), motor.COULEUR_A_VERIFIER, None,
                       "Le Lot est vide, et les lignes voisines ne permettent pas de deviner "
                       "lequel mettre — à préciser à la main.")
            total_signale += 1
    return total_rempli, total_signale


def applique_formatage_uniforme(ws, ligne_debut):
    """Même police (Calibri 11) et même alignement (aligné à gauche, horizontal et vertical) pour
    toutes les colonnes, à partir de la ligne de données — calqué sur le style déjà utilisé
    dans les fichiers 'groupement'. N'affecte ni les couleurs de fond ni les commentaires.
    Garde le retour à la ligne automatique (wrap_text) de chaque cellule tel qu'il était : une
    cellule avec un texte long (ex: 'Lot' avec la liste des établissements) peut avoir une
    hauteur de ligne déjà fixée en fonction de ce retour à la ligne — l'écraser en imposant
    wrap_text=False laisserait le texte sur une seule ligne dans une ligne restée très haute,
    donnant l'impression d'un espacement énorme entre les lignes."""
    fonte = Font(name="Calibri", size=11)
    # 'ws.max_column' n'est pas mis en cache par openpyxl : le ressortir du 'for ligne'
    # recalculerait la borne à chaque ligne en reparcourant toutes les cellules déjà touchées
    # de la feuille (O(lignes × cellules) au lieu de O(lignes × colonnes) — c'était la cause
    # principale d'un ralentissement de plusieurs dizaines de secondes par fichier).
    derniere_ligne = ws.max_row
    derniere_colonne = ws.max_column
    for ligne in range(ligne_debut, derniere_ligne + 1):
        for colonne in range(1, derniere_colonne + 1):
            cel = ws.cell(row=ligne, column=colonne)
            cel.font = fonte
            wrap_text = cel.alignment.wrap_text if cel.alignment else None
            cel.alignment = Alignment(horizontal="left", vertical="center", wrap_text=wrap_text)


def desocculte_lignes_et_colonnes(ws):
    """Réaffiche toutes les lignes ET colonnes masquées — résidu fréquent d'un filtre
    automatique (lignes) ou d'un masquage manuel de colonne (ex: une colonne 'Désignation
    fournisseur' repliée pour gagner de la place à l'écran), tous deux laissés actifs à
    l'enregistrement. Une ligne/colonne masquée contient souvent une donnée bien réelle (pas
    vide), invisible à la relecture si elle n'est pas réaffichée. Purement cosmétique : ne
    touche à aucune donnée, et ne modifie pas les boutons de filtre eux-mêmes (une personne peut
    toujours filtrer/masquer à nouveau si besoin)."""
    total = 0
    for dim in ws.row_dimensions.values():
        if dim.hidden:
            dim.hidden = False
            total += 1
    for dim in ws.column_dimensions.values():
        if dim.hidden:
            dim.hidden = False
            total += 1
    return total


def normalise_lots(ws, ws_valeurs, ligne_debut, col_lot):
    if not col_lot:
        return 0
    total = 0
    for ligne in range(ligne_debut, ws_valeurs.max_row + 1):
        valeur = ws_valeurs.cell(row=ligne, column=col_lot).value
        nouvelle_valeur = motor.normalise_numero_lot(valeur)
        if nouvelle_valeur != valeur:
            # Correction mécanique demandée en écriture directe, sans surlignage ni
            # commentaire (comme dans audit_general.py) : ce n'est pas une décision à valider,
            # juste une convention d'écriture (zéro devant 1-9).
            ws.cell(row=ligne, column=col_lot).value = nouvelle_valeur
            total += 1
    return total


RE_DOUBLON_LOT_NUMERO = re.compile(r"(\d+)")


def _normalise_espace_casse(texte):
    """Strip + collapse des espaces + minuscules — ne touche à AUCUN autre caractère (jamais à
    un chiffre), pour ne jamais risquer de confondre deux valeurs réellement différentes (ex:
    Lot 5 et Lot 6 restent toujours deux valeurs distinctes, jamais fusionnées)."""
    return re.sub(r"\s+", " ", str(texte).strip()).casefold()


def _separe_numero_description_lot(valeur):
    """Repère le premier nombre dans une valeur de Lot et renvoie (numero_int, description),
    `description` étant le texte après ce nombre (ponctuation/espace de liaison immédiats
    retirés), normalisé espace/casse. Renvoie (None, None) si aucun nombre n'est trouvé — ces
    valeurs ne participent pas à la comparaison inter-numéro de corrige_doublons_texte."""
    m = RE_DOUBLON_LOT_NUMERO.search(str(valeur))
    if not m:
        return None, None
    reste = re.sub(r"^[\s:.\-–]+", "", str(valeur)[m.end():])
    return int(m.group(1)), (_normalise_espace_casse(reste) or None)


def corrige_doublons_texte(ws, ligne_debut, colonne, verifie_numero_lot=False):
    """Repère, dans une colonne de texte libre (Lot ou nom de Fournisseur) — lue sur `ws`,
    donc après tout remplissage/normalisation déjà appliqué (Marché/Lot recopiés, numéro de
    lot zéro-préfixé) —, des valeurs qui devraient être identiques mais ne le sont pas
    exactement : espace en trop ou casse différente (ex: 'Lot 05 ' vs 'Lot 05', 'DOYEN' vs
    'Doyen'). CORRIGÉES automatiquement : toutes les cellules d'un même groupe sont réécrites
    vers la forme la plus fréquente du groupe (égalité départagée par la forme la plus courte,
    puis par ordre alphabétique).

    Si verifie_numero_lot=True (colonne Lot uniquement), repère EN PLUS des lignes avec un
    numéro de lot DIFFÉRENT mais la même description après le numéro (espace/casse ignorés
    aussi dans cette comparaison) — ex: 'LOT 05 : Saucisserie' et 'LOT 06 : saucisserie' :
    signe probable qu'une ligne a glissé vers le mauvais numéro (ex: un tri/déplacement de
    ligne dans Excel). Ce 2e cas n'est QUE signalé, jamais corrigé seul — impossible de deviner
    lequel des deux numéros est le bon sans risquer de fusionner deux Lots réellement
    différents. Renvoie (nb_corrections, avertissements) où avertissements est une liste de
    messages texte, vide si rien à signaler."""
    if not colonne:
        return 0, []

    valeurs_par_ligne = {}
    for ligne in range(ligne_debut, ws.max_row + 1):
        valeur = ws.cell(row=ligne, column=colonne).value
        if valeur is None or str(valeur).strip() == "":
            continue
        valeurs_par_ligne[ligne] = str(valeur)

    groupes = {}
    for ligne, valeur in valeurs_par_ligne.items():
        groupes.setdefault(_normalise_espace_casse(valeur), []).append((ligne, valeur))

    nb_corrections = 0
    for occurrences in groupes.values():
        formes = {}
        for _, valeur in occurrences:
            formes[valeur] = formes.get(valeur, 0) + 1
        if len(formes) <= 1:
            continue  # déjà uniforme dans ce groupe
        forme_canonique = max(formes.items(), key=lambda t: (t[1], -len(t[0]), t[0]))[0]
        for ligne, valeur in occurrences:
            if valeur != forme_canonique:
                ws.cell(row=ligne, column=colonne).value = forme_canonique
                valeurs_par_ligne[ligne] = forme_canonique
                nb_corrections += 1

    avertissements = []
    if verifie_numero_lot:
        par_description = {}
        for valeur in valeurs_par_ligne.values():
            numero, description = _separe_numero_description_lot(valeur)
            if numero is None or not description:
                continue
            par_description.setdefault(description, set()).add(numero)
        for description, numeros in sorted(par_description.items()):
            if len(numeros) > 1:
                avertissements.append(
                    f"Lots {sorted(numeros)} partagent la même description "
                    f"(« {description} ») — vérifier qu'aucune ligne n'a glissé vers le "
                    "mauvais numéro de Lot."
                )

    return nb_corrections, avertissements


TITRES_CATEGORIES_RAPPORT = {
    "doublons": "Lignes strictement dupliquées (ou candidates à la suppression)",
    "references_doublon": "Références en double (même référence + même prix)",
    "designation_dupliquee": "Même désignation qu'une autre ligne (même fournisseur, ou Lot différent)",
    "champs_obligatoires_vides": "Champs obligatoires vides (bloquent l'intégration)",
    "champs_optionnels_vides": "Champs optionnels vides (conseillés)",
    "unite_ref": "Unité de référence incohérente",
    "prix_ref": "Prix de référence (BPU) incohérent / suggéré",
    "unite_cmd": "Unité de commande incohérente",
    "prix_cmd": "Prix de commande incohérent / inexpliqué",
    "conditionnement": "Conditionnement — signalement ou complément",
    "poids_rempli": "Poids à l'unité de référence — suggestion (rien n'est rempli)",
    "origine": "Origine non reconnue / ambiguë",
}


def calcule_categories_rapport(ws, ws_valeurs, ligne_debut, col_designation, col_unite_ref,
                                col_poids_ref, fournisseurs):
    """Relit les commentaires posés sur la feuille et les classe par catégorie — séparé de
    genere_rapport() pour que l'application Streamlit puisse aussi construire sa propre
    présentation (titres + compteurs, détails repliés) à partir des mêmes données.
    Les champs obligatoires/optionnels vides (signale_champs_obligatoires_optionnels) sont
    repérés par leur TEXTE en premier, avant tout classement par colonne : ce signalement peut
    tomber sur n'importe quelle colonne concernée (Marché, Lot, nom du Fournisseur, Désignation
    fournisseur...), dont certaines n'ont par ailleurs aucune autre catégorie dédiée."""
    categories = {cle: [] for cle in TITRES_CATEGORIES_RAPPORT}

    colonnes_ref = {f["ref"] for f in fournisseurs}
    colonnes_prix_ref = {f["prix_ref"] for f in fournisseurs}
    colonnes_unite_cmd = {f["unite_cmd"] for f in fournisseurs}
    colonnes_prix_cmd = {f["prix_cmd"] for f in fournisseurs}
    colonnes_cond = {f["cond"] for f in fournisseurs}
    colonnes_origine = {f["origine"] for f in fournisseurs if f.get("origine")}

    # Mis en cache hors de la boucle : voir la note dans applique_formatage_uniforme (même
    # piège de performance avec 'ws.max_column'/'ws.max_row' non mis en cache par openpyxl).
    derniere_ligne = ws.max_row
    derniere_colonne = ws.max_column
    for ligne in range(ligne_debut, derniere_ligne + 1):
        designation = ws_valeurs.cell(row=ligne, column=col_designation).value
        for colonne in range(1, derniere_colonne + 1):
            cel = ws.cell(row=ligne, column=colonne)
            if not cel.comment:
                continue
            texte = cel.comment.text

            if "Champ obligatoire vide" in texte:
                categories["champs_obligatoires_vides"].append((ligne, designation, texte))
            elif "Champ optionnel vide" in texte:
                categories["champs_optionnels_vides"].append((ligne, designation, texte))
            elif colonne == col_designation and (
                    "dupliquée" in texte or "probablement à supprimer" in texte):
                categories["doublons"].append((ligne, designation, texte))
            elif colonne == col_designation and (
                    "(même fournisseur)" in texte or "Lot différent" in texte):
                categories["designation_dupliquee"].append((ligne, designation, texte))
            elif colonne in colonnes_ref and "Copie possible" in texte:
                categories["references_doublon"].append((ligne, designation, texte))
            elif colonne == col_unite_ref:
                categories["unite_ref"].append((ligne, designation, texte))
            elif col_poids_ref and colonne == col_poids_ref:
                categories["poids_rempli"].append((ligne, designation, texte))
            elif colonne in colonnes_prix_ref:
                categories["prix_ref"].append((ligne, designation, texte))
            elif colonne in colonnes_unite_cmd:
                categories["unite_cmd"].append((ligne, designation, texte))
            elif colonne in colonnes_prix_cmd:
                categories["prix_cmd"].append((ligne, designation, texte))
            elif colonne in colonnes_cond:
                categories["conditionnement"].append((ligne, designation, texte))
            elif colonne in colonnes_origine:
                categories["origine"].append((ligne, designation, texte))

    return categories


def calcule_valeurs_uniques(ws_valeurs, ligne_debut, colonne):
    """Compte les valeurs EXACTEMENT distinctes d'une colonne (espaces en début/fin compris —
    aucune normalisation) : deux cellules qui semblent identiques à l'œil mais diffèrent par un
    espace en trop restent deux valeurs séparées ici, justement pour que ça se voie. Renvoie une
    liste de (valeur, longueur, nombre d'occurrences), triée alphabétiquement pour que deux
    variantes très proches (ex: avec/sans espace final) se retrouvent l'une à côté de l'autre."""
    if not colonne:
        return []
    compte = {}
    for ligne in range(ligne_debut, ws_valeurs.max_row + 1):
        valeur = ws_valeurs.cell(row=ligne, column=colonne).value
        if valeur is None or str(valeur) == "":
            continue
        valeur = str(valeur)
        compte[valeur] = compte.get(valeur, 0) + 1
    return sorted(((v, len(v), n) for v, n in compte.items()), key=lambda t: t[0])


def genere_rapport(ws, ws_valeurs, nom_feuille, ligne_debut, col_designation, col_unite_ref,
                    col_poids_ref, fournisseurs, categories=None, col_lot=None,
                    doublons_corriges=0, doublons_a_verifier=None):
    if categories is None:
        categories = calcule_categories_rapport(ws, ws_valeurs, ligne_debut, col_designation,
                                                 col_unite_ref, col_poids_ref, fournisseurs)

    total_general = sum(len(v) for v in categories.values())
    lignes_sortie = [
        f"# Rapport d'audit — {nom_feuille}",
        "",
        f"Total d'éléments signalés : **{total_general}**",
        "",
    ]

    # Valeurs uniques de Lot, en premier et triées par ordre CROISSANT du numéro de lot (pas
    # alphabétique : sinon '12.' passerait avant '4.') — espaces comptés, aucune normalisation,
    # pour repérer à l'œil des variantes qui devraient être identiques mais ne le sont pas
    # exactement (espace en trop, casse différente...).
    valeurs_lot = calcule_valeurs_uniques(ws_valeurs, ligne_debut, col_lot)

    def _cle_tri_lot(item):
        valeur = item[0]
        m = re.match(r"\s*(\d+)", valeur)
        return (int(m.group(1)), valeur) if m else (float("inf"), valeur)

    valeurs_lot.sort(key=_cle_tri_lot)
    lignes_sortie.append(f"## Valeurs uniques — Lot ({len(valeurs_lot)}, espaces comptés)")
    lignes_sortie.append("")
    if not valeurs_lot:
        lignes_sortie.append("_(aucune colonne Lot repérée)_")
    else:
        lignes_sortie.append("| Valeur | Longueur | Occurrences |")
        lignes_sortie.append("|---|---|---|")
        for valeur, longueur, occurrences in valeurs_lot:
            lignes_sortie.append(f"| `{valeur}` | {longueur} | {occurrences} |")
    lignes_sortie.append("")

    # Doublons Lot/Fournisseur dus à un espace en trop ou une casse différente : déjà corrigés
    # automatiquement par corrige_doublons_texte avant d'arriver ici (voir traite_feuille) —
    # ce qui suit n'est qu'un compte-rendu de ce qui a été fait, pas une nouvelle vérification.
    doublons_a_verifier = doublons_a_verifier or []
    lignes_sortie.append("## Doublons Lot/Fournisseur (espace ou casse)")
    lignes_sortie.append("")
    if doublons_corriges:
        lignes_sortie.append(
            f"**{doublons_corriges}** cellule(s) corrigée(s) automatiquement (espace en trop "
            "ou casse différente, même valeur sinon)."
        )
    else:
        lignes_sortie.append("Rien à corriger (aucun doublon d'espace/casse détecté).")
    if doublons_a_verifier:
        lignes_sortie.append("")
        lignes_sortie.append(
            "À vérifier manuellement (même description de Lot, numéro différent — "
            "possible ligne glissée vers le mauvais numéro) :"
        )
        for message in doublons_a_verifier:
            lignes_sortie.append(f"- {message}")
    lignes_sortie.append("")

    for cle, titre in TITRES_CATEGORIES_RAPPORT.items():
        elements = categories[cle]
        lignes_sortie.append(f"## {titre} ({len(elements)})")
        lignes_sortie.append("")
        if not elements:
            lignes_sortie.append("_(aucun)_")
        for ligne, designation, texte in elements:
            desig_courte = (designation or "").strip()
            lignes_sortie.append(f"- **Ligne {ligne}** — {desig_courte}")
            lignes_sortie.append(f"  {texte}")
        lignes_sortie.append("")

    for f in fournisseurs:
        valeurs_fourn = calcule_valeurs_uniques(ws_valeurs, ligne_debut, f["cond"] - 1)
        lignes_sortie.append(
            f"## Valeurs uniques — {f['nom']} ({len(valeurs_fourn)}, espaces comptés)")
        lignes_sortie.append("")
        if not valeurs_fourn:
            lignes_sortie.append("_(aucune valeur)_")
        else:
            lignes_sortie.append("| Valeur | Longueur | Occurrences |")
            lignes_sortie.append("|---|---|---|")
            for valeur, longueur, occurrences in valeurs_fourn:
                lignes_sortie.append(f"| `{valeur}` | {longueur} | {occurrences} |")
        lignes_sortie.append("")

    return "\n".join(lignes_sortie)


RE_FORMULE_EXTERNE = re.compile(r"^=.?\[\d+\]")


def gele_formules_externes(ws, ws_valeurs):
    """Certaines cellules contiennent une formule pointant vers un classeur EXTERNE
    (ex: "='[1]BPU '!B4"), dont le lien n'est plus disponible. openpyxl ne sait pas
    réenregistrer ce type de lien correctement (il perd une des relations internes du
    fichier), ce qui transforme ces cellules en #NAME? à l'ouverture — alors qu'on n'a
    jamais touché à ces cellules. On fige donc leur dernière valeur calculée (déjà
    présente dans ws_valeurs, lu avec data_only=True) à la place de la formule, pour que
    la valeur reste visible et correcte."""
    total = 0
    for row in ws.iter_rows():
        for cel in row:
            if cel.data_type == "f" and isinstance(cel.value, str) and RE_FORMULE_EXTERNE.match(cel.value):
                valeur = ws_valeurs.cell(row=cel.row, column=cel.column).value
                ws.cell(row=cel.row, column=cel.column).value = valeur
                total += 1
    return total


def derive_unite_ref_vide(ws_valeurs, ligne, fournisseurs):
    """Quand l'unité de référence est vide, tente de la déduire d'un Conditionnement propre
    (motif reconnu, pas une recherche floue) dont la quantité est EXACTEMENT confirmée par le
    ratio Prix de commande ÷ Prix de référence d'un fournisseur rempli. Si plusieurs
    fournisseurs sont remplis et se contredisent (bases différentes), on ne déduit rien —
    mieux vaut laisser vide à compléter que de deviner sur un désaccord. Renvoie (base, détails)
    où 'détails' = (nom du fournisseur, conditionnement, quantité, prix de référence, prix de
    commande) qui a confirmé la base — pour pouvoir expliquer la déduction en commentaire."""
    confirmations = {}
    for f in fournisseurs:
        conditionnement = ws_valeurs.cell(row=ligne, column=f["cond"]).value
        prix_ref = ws_valeurs.cell(row=ligne, column=f["prix_ref"]).value
        prix_cmd = ws_valeurs.cell(row=ligne, column=f["prix_cmd"]).value
        if not conditionnement or not prix_ref or not prix_cmd:
            continue
        info = determine_base_et_quantite(nettoie_conditionnement(conditionnement))
        if not info:
            continue
        base, quantite, _mot = info
        if not quantite or quantite <= 0:
            continue
        try:
            ratio = prix_cmd / prix_ref
        except (TypeError, ZeroDivisionError):
            continue
        if abs(ratio - quantite) <= motor.TOLERANCE_RATIO * quantite:
            confirmations.setdefault(base, (f["nom"], conditionnement, quantite, prix_ref, prix_cmd))
    if len(confirmations) == 1:
        base, details = next(iter(confirmations.items()))
        return base, details
    return None, None


def traite_feuille(ws, ws_valeurs, info, indice_prix=None):
    gele_formules_externes(ws, ws_valeurs)
    ligne_debut = info["ligne_debut_donnees"]
    col_marche = info["col_marche"]
    col_lot = info["col_lot"]
    col_designation = info["col_designation"]
    col_unite_ref = info["col_unite_ref"]
    col_poids_ref = info["col_poids_ref"]
    col_nb_pieces = info["col_nb_pieces"]
    fournisseurs = info["fournisseurs"]
    for f in fournisseurs:
        f["_col_unite_ref"] = col_unite_ref  # utilisé par audite_fournisseur

    # Colonnes de prix toujours au même format monétaire (2 décimales, "€" à la fin), même
    # quand la valeur n'a pas été modifiée par l'audit — les fichiers sources mélangent des
    # formats différents d'une ligne à l'autre.
    for ligne in range(ligne_debut, ws_valeurs.max_row + 1):
        for f in fournisseurs:
            ws.cell(row=ligne, column=f["prix_ref"]).number_format = '0.00"€"'
            ws.cell(row=ligne, column=f["prix_cmd"]).number_format = '0.00"€"'

    stats = {"lignes_avec_incoherence": 0, "marques": 0, "unite_ref_vide": 0,
              "lignes_dupliquees": 0, "copies_possibles": 0, "lots_normalises": 0,
              "marche_lot_rempli": 0, "marche_lot_signale": 0, "lignes_vides_a_supprimer": 0,
              "doublons_texte_corriges": 0, "doublons_texte_a_verifier": [],
              "lignes_demasquees": desocculte_lignes_et_colonnes(ws)}

    # Calculé tôt (pas seulement en fin de fonction) pour que signale_designation_dupliquee()
    # puisse exclure les lignes déjà couvertes par le doublon de ligne COMPLÈTE (repeint en
    # rouge plus bas, avec ce même dict). Note : la détection par Référence+Conditionnement+
    # Prix (en ignorant la désignation) n'alimente plus ce rouge — elle faisait doublon avec
    # signale_copies_possibles_fournisseur()/signale_designation_dupliquee() (rose), qui
    # couvrent déjà ce cas sans supposer à tort que la désignation ne diffère que légèrement
    # (ex: 'BIO' vs 'LR' sont des produits différents, pas une faute de frappe).
    doublons = detecte_lignes_dupliquees(ws_valeurs, ligne_debut, col_designation,
                                         info["derniere_colonne_cle_doublon"])

    stats["marche_lot_rempli"], stats["marche_lot_signale"] = comble_marche_lot(
        ws, ws_valeurs, ligne_debut, col_designation, col_marche, col_lot)

    stats["lots_normalises"] = normalise_lots(ws, ws_valeurs, ligne_debut, col_lot)

    # Lu sur `ws` (pas ws_valeurs) et appelé APRÈS comble_marche_lot/normalise_lots ci-dessus :
    # ces deux fonctions viennent d'écrire dans la colonne Lot, donc corrige_doublons_texte doit
    # voir leur résultat final pour corriger/comparer sur l'état le plus à jour, pas l'original.
    nb_corr_lot, avertissements_doublons = corrige_doublons_texte(
        ws, ligne_debut, col_lot, verifie_numero_lot=True)
    nb_corr_fournisseurs = sum(
        corrige_doublons_texte(ws, ligne_debut, f["cond"] - 1)[0] for f in fournisseurs)
    stats["doublons_texte_corriges"] = nb_corr_lot + nb_corr_fournisseurs
    stats["doublons_texte_a_verifier"] = avertissements_doublons

    for fournisseur in fournisseurs:
        stats["copies_possibles"] += signale_copies_possibles_fournisseur(
            ws, ws_valeurs, ligne_debut, fournisseur, set(doublons))

    stats["copies_possibles"] += signale_designation_dupliquee(
        ws, ws_valeurs, ligne_debut, col_designation, fournisseurs, set(doublons), col_lot)

    def _vide(valeur):
        return valeur is None or (isinstance(valeur, str) and valeur.strip() == "")

    def _bloc_fournisseur_rempli(f, ligne):
        # Même définition que dans signale_champs_obligatoires_optionnels() : le nom du
        # fournisseur compte comme participation, au même titre que les 6 autres champs du
        # bloc — pour ne pas avoir deux notions différentes de "bloc vide" dans le même audit.
        champs = (f["cond"] - 1, f["cond"], f["desig_fourn"], f["ref"], f["prix_ref"],
                  f["unite_cmd"], f["prix_cmd"])
        return any(not _vide(ws_valeurs.cell(row=ligne, column=c).value) for c in champs)

    # Mis en cache hors de la boucle (voir la note dans applique_formatage_uniforme) : la
    # propriété 'max_column' d'openpyxl n'est jamais mise en cache, elle reparcourt toutes les
    # cellules déjà touchées de la feuille à chaque accès.
    derniere_colonne_feuille = ws.max_column
    lignes_a_supprimer = set()
    for ligne in range(ligne_debut, ws_valeurs.max_row + 1):
        designation = ws_valeurs.cell(row=ligne, column=col_designation).value
        if not designation:
            # Pas de désignation : si en plus AUCUN fournisseur n'a les DEUX prix (de référence
            # ET de commande) remplis, cette ligne ne peut de toute façon pas être auditée (ni
            # servir à rien en l'état) — mais seulement si AUCUN bloc Fournisseur n'a non plus
            # la moindre donnée (même définition de "bloc vide" que pour les champs
            # obligatoires/optionnels, ci-dessous) : une ligne avec un conditionnement/une
            # référence/une unité de commande déjà renseignés pour un fournisseur n'est pas un
            # résidu à supprimer, juste une fiche incomplète — ses champs obligatoires vides
            # (désignation, prix...) seront signalés individuellement plus bas, pas la ligne
            # entière peinte en rouge.
            aucun_prix_complet = all(
                ws_valeurs.cell(row=ligne, column=f["prix_ref"]).value is None
                or ws_valeurs.cell(row=ligne, column=f["prix_cmd"]).value is None
                for f in fournisseurs)
            aucun_bloc_fournisseur_rempli = not any(
                _bloc_fournisseur_rempli(f, ligne) for f in fournisseurs)
            # Le "any(...)" ci-dessous reste nécessaire : sans lui, une ligne TOTALEMENT vide
            # (aucune cellule renseignée nulle part, ex: une des nombreuses lignes vides en fin
            # de feuille au-delà des données réelles) remplirait trivialement les deux
            # conditions ci-dessus et serait peinte en rouge — des centaines de fois, ce qui
            # ralentit tout pour rien en plus d'être inutile (rien à supprimer, il n'y a rien).
            if (aucun_prix_complet and aucun_bloc_fournisseur_rempli and any(
                    ws_valeurs.cell(row=ligne, column=c).value is not None
                    for c in range(1, info["derniere_colonne_cle_doublon"] + 1))):
                # Toute la ligne en rouge, comme pour les doublons — candidate à la
                # suppression, pas seulement une cellule signalée.
                fill_rouge = PatternFill(start_color=COULEUR_DUPLICATA, end_color=COULEUR_DUPLICATA,
                                          fill_type="solid")
                for colonne in range(1, derniere_colonne_feuille + 1):
                    ws.cell(row=ligne, column=colonne).fill = fill_rouge
                marque(ws.cell(row=ligne, column=col_designation), COULEUR_DUPLICATA, None,
                       "Ligne sans désignation, et sans prix de référence ET de commande "
                       "réunis pour aucun fournisseur — probablement à supprimer (ligne "
                       "résiduelle/incomplète).")
                stats["marques"] += 1
                stats["lignes_avec_incoherence"] += 1
                stats["lignes_vides_a_supprimer"] += 1
                lignes_a_supprimer.add(ligne)
            continue

        unite_ref = ws_valeurs.cell(row=ligne, column=col_unite_ref).value
        poids_ref = ws_valeurs.cell(row=ligne, column=col_poids_ref).value if col_poids_ref else None
        lot_valor = ws_valeurs.cell(row=ligne, column=col_lot).value if col_lot else None

        # "Poids à l'unité de référence" écrit en texte libre (ex: 'seau de 5 kg', '100 g')
        # au lieu d'un nombre : réutilise le même parseur que pour le Conditionnement (même
        # vocabulaire de récipients) pour en extraire la valeur numérique. Sans ça, le texte
        # est traité comme "déjà rempli" (il n'est pas vide), ce qui masquait silencieusement
        # une vraie incohérence de type.
        poids_texte_marque = False
        if poids_ref and not isinstance(poids_ref, (int, float)):
            resultat_texte = determine_base_et_quantite(nettoie_conditionnement(str(poids_ref)))
            cel_poids = ws.cell(row=ligne, column=col_poids_ref)
            if resultat_texte and resultat_texte[0] in ("kg", "l", "litre"):
                quantite_texte = round(resultat_texte[1], 3)
                marque(cel_poids, motor.COULEUR_UNITE_TRANSFORMEE, None,
                       f"Ce texte semble vouloir dire {quantite_texte} kg/L.")
                poids_ref = quantite_texte
            else:
                marque(cel_poids, motor.COULEUR_A_VERIFIER, None,
                       f"Poids à l'unité de référence ('{poids_ref}') est du texte, pas un "
                       "nombre, et on n'arrive pas à deviner lequel — à convertir à la main "
                       "en kg/L.")
            stats["marques"] += 1
            poids_texte_marque = True

        if not unite_ref:
            base_deduite, details = derive_unite_ref_vide(ws_valeurs, ligne, fournisseurs)
            if base_deduite:
                # Conditionnement + ratio de prix confirment exactement la base — mais dans
                # cette version, on ne remplit rien : on utilise cette valeur pour la suite de
                # l'analyse de la ligne SANS l'écrire, et on commente juste la case.
                unite_ref = base_deduite.upper()
                nom_f, cond_confirme, _quantite_confirmee, _prix_ref_confirme, _prix_cmd_confirme = details
                marque(ws.cell(row=ligne, column=col_unite_ref), motor.COULEUR_UNITE_TRANSFORMEE,
                       nom_f,
                       f"D'après l'emballage ('{cond_confirme}') et la comparaison des prix, "
                       f"l'unité de référence semble être '{unite_ref}'.")
                stats["marques"] += 1
            else:
                marque(ws.cell(row=ligne, column=col_unite_ref), motor.COULEUR_A_VERIFIER, None,
                       "Cette case est vide — sans elle, impossible de comparer le prix entre "
                       "fournisseurs.")
                stats["unite_ref_vide"] += 1
                stats["marques"] += 1
                continue

        ligne_a_un_probleme = poids_texte_marque
        for fournisseur in fournisseurs:
            n = audite_fournisseur(ws, ws_valeurs, ligne, designation, unite_ref, poids_ref,
                                    fournisseur, col_poids_ref, lot_valor, indice_prix,
                                    col_nb_pieces)
            if n:
                ligne_a_un_probleme = True
                stats["marques"] += n
        if ligne_a_un_probleme:
            stats["lignes_avec_incoherence"] += 1

    # Appliqué en dernier pour que le rouge des lignes dupliquées ne soit jamais recouvert par
    # une autre couleur posée cellule par cellule plus haut (doublons calculé plus haut).
    stats["lignes_dupliquees"] = marque_lignes_dupliquees(ws, doublons, col_designation)

    for ligne, (autres, _designations_identiques) in doublons.items():
        if ligne != min([ligne] + autres):
            lignes_a_supprimer.add(ligne)

    # Tout en dernier : lit l'état FINAL des cellules (après tout remplissage automatique
    # ci-dessus), et ignore les lignes déjà entièrement repeintes en rouge (doublon complet ou
    # résiduelle sans désignation ni prix) pour ne pas recouvrir ce rouge.
    stats["champs_obligatoires_optionnels"] = signale_champs_obligatoires_optionnels(
        ws, ligne_debut, col_marche, col_lot, col_designation, col_unite_ref, fournisseurs,
        lignes_a_supprimer)

    applique_formatage_uniforme(ws, ligne_debut)

    return stats



def audite_classeur(wb_valeurs, wb, indice_prix=None):
    """Audite TOUTES les feuilles reconnues d'un classeur déjà ouvert (data_only=True pour
    wb_valeurs, data_only=False pour wb, le classeur réellement modifié) — cœur partagé par
    main() (fichiers sur disque) et par l'application Streamlit (fichiers déposés en mémoire).
    Modifie wb sur place (couleurs, commentaires, Lot, Poids à l'unité de référence) et
    renvoie la liste des feuilles traitées : [{"nom", "fournisseurs", "stats", "rapport",
    "categories"}, ...] ("categories" : mêmes données que le rapport, mais sous forme de
    dict {cle: [(ligne, designation, texte), ...]}, utile pour un affichage interactif comme
    celui de l'application Streamlit). Liste vide si aucune feuille de ce classeur n'a le
    format attendu."""
    resultats = []
    for nom_feuille in wb.sheetnames:
        ws_valeurs = wb_valeurs[nom_feuille]
        ws = wb[nom_feuille]
        info = localise_feuille_et_colonnes(ws_valeurs)
        if info is None:
            continue  # feuille dans un format différent (ex: 'lot 3 Produits élaborés')

        stats = traite_feuille(ws, ws_valeurs, info, indice_prix)
        categories = calcule_categories_rapport(ws, ws_valeurs, info["ligne_debut_donnees"],
                                                  info["col_designation"], info["col_unite_ref"],
                                                  info["col_poids_ref"], info["fournisseurs"])
        rapport = genere_rapport(ws, ws_valeurs, nom_feuille, info["ligne_debut_donnees"],
                                  info["col_designation"], info["col_unite_ref"],
                                  info["col_poids_ref"], info["fournisseurs"], categories,
                                  info["col_lot"], stats["doublons_texte_corriges"],
                                  stats["doublons_texte_a_verifier"])
        resultats.append({
            "nom": nom_feuille,
            "fournisseurs": [f["nom"] for f in info["fournisseurs"]],
            "stats": stats,
            "rapport": rapport,
            "categories": categories,
        })
    return resultats


def main():
    if not os.path.isdir(DOSSIER_ENTREE):
        print(f"Dossier introuvable : {DOSSIER_ENTREE}")
        return
    os.makedirs(DOSSIER_SORTIE, exist_ok=True)

    fichiers = sorted(f for f in os.listdir(DOSSIER_ENTREE) if f.lower().endswith(".xlsx")
                       and not f.startswith("~$"))
    if not fichiers:
        print(f"Aucun fichier .xlsx trouvé dans {DOSSIER_ENTREE}")
        return

    print("Construction de l'indice de prix comparables (lecture de tous les fichiers)...")
    indice_prix = construit_indice_prix(DOSSIER_ENTREE)
    print(f"  {len(indice_prix['produit'])} produits comparables (≥ 3 lignes) et "
          f"{len(indice_prix['categorie'])} catégories comparables (≥ 8 lignes) repérés.")

    for nom_fichier in fichiers:
        chemin_entree = os.path.join(DOSSIER_ENTREE, nom_fichier)
        print(f"\n=== {nom_fichier} ===")
        try:
            wb_valeurs = openpyxl.load_workbook(chemin_entree, data_only=True)
            wb = openpyxl.load_workbook(chemin_entree, data_only=False)
        except Exception as exc:
            print(f"  Impossible d'ouvrir ce fichier : {exc}")
            continue

        nom_base = os.path.splitext(nom_fichier)[0]
        resultats = audite_classeur(wb_valeurs, wb, indice_prix)

        if not resultats:
            print("  Aucune feuille reconnue dans ce fichier (format inattendu) — ignoré.")
            continue

        for resultat in resultats:
            nom_feuille = resultat["nom"]
            stats = resultat["stats"]
            print(f"  Feuille '{nom_feuille}' : colonnes repérées ({', '.join(resultat['fournisseurs'])})")

            total_marques = (stats["marques"] + stats["lignes_dupliquees"]
                              + stats["copies_possibles"] + stats["champs_obligatoires_optionnels"])
            print(f"    Lignes/colonnes masquées réaffichées : {stats['lignes_demasquees']}")
            print(f"    Marché/Lot recopiés (lignes voisines identiques) : {stats['marche_lot_rempli']}")
            print(f"    Marché/Lot signalés (à préciser manuellement) : {stats['marche_lot_signale']}")
            print(f"    Lignes vides (ni désignation ni prix) peintes en rouge : {stats['lignes_vides_a_supprimer']}")
            print(f"    Numéros de lot normalisés : {stats['lots_normalises']}")
            print(f"    Unité de référence vide : {stats['unite_ref_vide']}")
            print(f"    Lignes dupliquées peintes en rouge : {stats['lignes_dupliquees']}")
            print(f"    Références en double : {stats['copies_possibles']}")
            print(f"    Champs obligatoires/optionnels vides signalés : {stats['champs_obligatoires_optionnels']}")
            print(f"    Lignes avec incohérence signalée : {stats['lignes_avec_incoherence']}")
            print(f"    Total de cellules marquées : {total_marques}")

            nom_rapport = f"{nom_base} - rapport_commenté.md" if len(wb.sheetnames) <= 2 else \
                f"{nom_base} - {nom_feuille} - rapport_commenté.md"
            with open(os.path.join(DOSSIER_SORTIE, nom_rapport), "w", encoding="utf-8") as f:
                f.write(resultat["rapport"])

        chemin_sortie = os.path.join(DOSSIER_SORTIE, f"{nom_base} - audit_commenté.xlsx")
        dimensions_feuilles = notes_excel.recalcule_toutes_les_notes(wb, _dimensions_commentaire)
        tampon = io.BytesIO()
        wb.save(tampon)
        with open(chemin_sortie, "wb") as f:
            f.write(notes_excel.corrige_ancrage_apres_sauvegarde(tampon.getvalue(), dimensions_feuilles))
        print(f"  Fichier enregistré : {chemin_sortie}")

    print("\nTerminé. Seules les corrections mécaniques (sans aucune décision de contenu) sont "
          "écrites directement : le 'X' de Bio et le nom du label, le numéro de lot (zéro "
          "devant 1-9), le poids d'une pièce quand la case était vide, les petites fautes de "
          "frappe/graphie déjà confirmées (abréviations, synonymes kg/L/pièce). Tout le reste "
          "n'est que surlignage + commentaire en langage simple, à valider par une personne.")


if __name__ == "__main__":
    main()
