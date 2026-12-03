# Marché Vienne (AGAPE 86, IA-196) — règles générales communes à toutes les familles

Ce document rassemble les règles **transversales**, valables pour n'importe quelle famille de
fichiers du marché Vienne (`pretraitement_vienne.py`), pour éviter de les réinventer au cas par
cas à chaque nouveau fichier/lot rencontré. Les règles spécifiques à une famille ou à un lot
précis restent documentées en commentaire, à l'endroit du code où elles s'appliquent.

## 1. Unité de référence / Unité de commande

- **Toujours en MAJUSCULES**, que ce soit une copie littérale de la source, un mot isolé dans
  le Conditionnement, ou une valeur calculée (`CARTON`, `KG`, `BOITE 5/1`, `PC`...) — voir
  `CLAUDE.md`, règle 5. Seule exception connue à ce jour : Pomona Episaveurs LOT 14, minuscule
  par demande ponctuelle explicite (`style == "pomona" and lot_num == 14`).
- **Jamais devinée/réduite à un générique** (ex: ne pas réduire "boîte"/"sachet" à "PC") sauf si
  le fichier n'offre vraiment aucun autre mot exploitable — copier le texte brut de la source
  autant que possible.
- **L'Unité de commande ne peut pas simplement répéter l'Unité de référence si un vrai Prix de
  commande distinct existe dans la source** (CLAUDE.md, règle 6) :
  - Prix de commande vide/absent dans la source → Unité de commande **répète** l'Unité de
    référence, et le Prix de commande répète le Prix de référence. C'est le cas par défaut.
  - Prix de commande réel ET différent → dériver l'Unité de commande, en général à partir du
    Conditionnement :
    - un mot-contenant trouvé en tête (ex: "boite 115Gx24" -> "BOITE") → le reprendre ;
    - un format caisse a/b reconnu (ex: "boite 5/1x3", code standard du métier) → "BOITE a/b" ;
    - une pure multiplication poids-par-pièce × nombre-de-pièces sans mot-contenant (ex:
      "500Gx8", "30Gx180") → "CARTON" (le prix rempli est celui du carton entier, pas d'une
      pièce) ;
    - rien de reconnaissable → ne pas inventer, laisser vide ou garder l'Unité de référence
      selon ce qui est le plus sûr pour le cas précis (voir discussion au cas par cas).

## 2. Signalement visuel (couleur de ligne) — `_detecte_couleur_ligne`

Un marquage visuel déjà présent dans le fichier source (ligne entière peinte, ou au moins la
Référence, pour signaler un changement/arrêt réel) doit être **reproduit dans la sortie**
(champ `signale`, remplissage de la ligne entière à l'écriture) — ce n'est jamais une donnée
inventée, seulement un signalement déjà présent qui manquait à la sortie.

- Couleurs reconnues : RGB direct (`fg.rgb`), et couleur de thème `theme == 9` (accent6 — orange
  dans les classeurs TRANSGOURMET, résolu depuis le vrai `theme1.xml`, jamais deviné). `theme ==
  0` (`lt1`, blanc pur avec `tint == 0.0`) est ignoré : ce n'est pas une vraie couleur.
- La recherche porte **UNIQUEMENT sur les colonnes d'identité** (Sous-lot à
  Identité/Désignation du produit, jamais les colonnes de prix) — sinon une période de prix
  mise en évidence pour une tout autre raison fausse la détection (couleurs "mélangées" à tort,
  vu sur TRANSGOURMET LOT 19).
- **Une seule des colonnes d'identité colorée suffit** (ex: seule la Référence en jaune, qui
  signale un changement de référence réel) — ne pas exiger que la ligne entière soit peinte,
  demande explicite du 2026-12-02 après une fausse piste plus stricte.
- Chaque famille a son propre nombre de colonnes d'identité avant les prix
  (`colonne_identite_max`, voir tableau ci-dessous) — ne pas réutiliser 7 partout sans vérifier
  le vrai en-tête du fichier.
- **Limite connue** : seuls les fichiers `.xlsx` lus par `openpyxl` sont couverts. Les fichiers
  `.xls` lus via `xlrd` (surgelés Passion Froid/Pro à Pro) utilisent une API de couleur
  complètement différente (`cell_xf_index`/`xf_list`/`colour_map`) — non implémentée ici.
  Vérifié le 2026-12-02 sur ces deux fichiers : la seule coloration trouvée est un blanc pur
  appliqué uniformément à des colonnes entières (décoratif, pas un vrai signalement), donc pas
  de perte connue à ce jour, mais à re-vérifier si un vrai signalement apparaît dans un futur
  fichier `.xls`.

## 3. Ligne de remplacement sans vrai article — `_resout_ligne_remplacement`

Une ligne source peut annoncer qu'un article en remplace un autre de deux façons :
1. Une **note administrative explicite** dans la Désignation ("Suite changement de PCB",
   "Produit de remplacement à compter du...") — la Désignation n'est pas vide, juste un texte
   non pertinent.
2. **Aucun texte du tout** dans Désignation/Unité — seulement une Référence/Marque/Identité
   réelles, la note l'expliquant étant parfois écrite ailleurs, hors tableau (ex: TRANSGOURMET
   LOT 7, ligne 35 : note tout en bas du fichier, après le bloc signature).

Dans les deux cas : la ligne hérite de la Désignation de la ligne précédente (jamais inventée),
et si son Unité est AUSSI vide, elle hérite aussi de l'Unité de référence (déjà canonique,
MAJUSCULES) de cette même ligne précédente — le reste (Prix, Référence, Identité, couleur...)
reste le sien, réel ; le signalement de couleur suit la règle normale sur CETTE ligne (pas de
suppression spéciale : si la ligne de remplacement porte sa propre couleur réelle, elle reste
signalée ; si c'est la ligne au-dessus qui est colorée, c'est elle qui reste signalée).

**Piège connu, `autorise_ligne_vide=False`** : dans certaines familles, la colonne Référence
sert aussi, hors zone de produits, à porter des libellés de bas de page ("Cachet", "Signature",
"Nom du signataire"...) — une Désignation vide + ce genre de texte dans Référence ressemble à
tort à une ligne de remplacement. TARIFS MENSUELS CHARCUTERIE/VIANDE ont déjà leur propre
garde-fou plus sûr (exiger que UNITÉ DE VENTE soit aussi remplie, jamais le cas en bas de page)
et appellent `_resout_ligne_remplacement(..., autorise_ligne_vide=False)` pour désactiver
seulement le 1er cas (Désignation totalement vide) ; le 2e cas (note textuelle explicite) reste
actif dans tous les cas, puisqu'il ne peut pas se produire sur une ligne de bas de page (qui n'a
jamais ce texte précis dans la Désignation).

## 4. Colonnes d'identité par famille (avant les colonnes de prix)

| Famille / fonction | Colonnes (dans l'ordre) | `colonne_identite_max` |
|---|---|---|
| Porc fermier (`_lignes_porc`) | Sous lot, Référence produit, Désignation, Quantités | 4 |
| Laitiers industrielle (`_lignes_laitiers_industrielle`) | Sous lot, Désignation, Unité, Quantités, Référence, Marque, Identité du produit | 7 |
| Œufs (`_lignes_oeufs`) | (même en-tête que laitiers industrielle) | 7 |
| Laitiers zone (`_lignes_laitiers_zone`) | Sous-lot, Libellé, Unité, Quantité, Référence, Désignation du produit, Cotation SNM | 7 |
| Épicerie (`_lignes_epicerie`, tous styles) | Sous lot, Désignation, Unité, Quantités, Référence, Marque, Identité/Désignation produit | 7 |
| Surgelés simples (`_lignes_surgeles_simples`) | Sous-lot, Libellé, Quantité, Unité, Référence, Désignation du produit, Marque, Cotation | 8 |
| Surgelés avec conditionnement (`_lignes_surgeles_xls_avec_conditionnement`) | — | non couvert (.xls, voir §2) |
| Charcuterie (`_lignes_charcuterie`) | N°article, Code article, A échantillonner, Article, Caractéristiques, Unité de vente, Label, Éligibilité EGAlim | 8 |
| Viande (`_lignes_viande`) | Code article, Article, Caractéristiques, Unité de vente, Race, Département d'origine, Nombre d'intermédiaires | 7 |

## 5. Rappel — "n'invente pas"

Toute règle ci-dessus a été validée contre les vrais fichiers de `vienne/` avant d'être codée
(jamais une supposition). Avant d'appliquer une de ces règles à un nouveau fichier/lot, vérifier
quand même les vraies données de CE fichier — les conventions d'un fournisseur peuvent différer
légèrement d'un lot à l'autre (voir les nombreuses exceptions par lot déjà documentées en
commentaire dans `pretraitement_vienne.py`, ex: Pomona LOT 6/8/14/17, TRANSGOURMET LOT 7/19).
