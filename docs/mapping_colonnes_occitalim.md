# Mapping colonnes — Occit'Alim → format canonique (IANORD)

Document dédié au produit séparé "transformation Occit'Alim" (voir `CLAUDE.md`, section
Architecture, et `Occit'Atlim/`). Contrairement à `mapping_colonnes_a_formater.md`, ce fichier
ne concerne QUE ce produit autonome — pas les scripts `pretraitement*.py`/`audit_general*.py`
existants, qu'il ne doit jamais importer ni modifier.

**Source analysée** : `Occit'Atlim/2023-08_CONSIGNES supplier-product.xlsx` — c'est un fichier
de SPÉCIFICATION du format source (pas un catalogue réel à transformer) : ligne 1 = code
technique du champ, ligne 2 = description métier + valeurs autorisées, lignes 3-9 = 7 exemples
illustratifs. Un seul fichier de ce type a été fourni pour le moment — ce mapping devra être
revérifié dès qu'un vrai fichier catalogue (plusieurs centaines de lignes) sera disponible, au
cas où il révèle des cas non couverts par ces 7 exemples.

**Légende** : `Confiance` = Haute (correspondance directe, peu d'ambiguïté) / Moyenne (dérivation
nécessaire mais règle proposée) / **Ouverte** (décision métier nécessaire avant d'écrire le
script — voir section finale). `—` = aucun champ source équivalent trouvé.

## Bloc commun (colonnes 1 à 6)

| # | Colonne IANORD | Champ Occit'Alim | Confiance | Remarque |
|---|---|---|---|---|
| 1 | Marché | `product_quality` (R) | **Décidé (2026-11-20)** | Deux valeurs possibles (`"Occitalim marché"` / `"Occitalim catalogue"`) — recopiées telles quelles. |
| 2 | Lot | `product_subFamily` (I) | **Décidé (2026-11-20)** | 14 valeurs (VIANDES, PORC-CHARCUTERIES, FRUITS & LEGUMES, ...). |
| 3 | Désignation de l'article | `product_label` (C) — "Nom du produit industriel" | Haute | Correspondance directe. |
| 4 | Unité de référence (BPU) | `article_billingUnit` (W), normalisé | **Décidé (2026-11-20)** | Voir point n°3 ci-dessous — W est bien la bonne colonne, confirmé par analyse croisée avec X/Y/AA. |
| 5 | Poids à l'unité de référence | `product_weightProductionUnit` (O), ÷1000 | Moyenne | O = "poids de la pièce en grammes" pour les produits piécés — conversion g→kg nécessaire. Vide/0 quand non applicable (ex. produits déjà vendus au kg/litre). |
| 6 | Nombre de pièces dans conditionnement | — | Haute | Pas de colonne équivalente fiable (à ne pas confondre avec `article_nbBillingPerOrder`, qui sert au découpage Unité de référence/commande — point n°3). Laissé vide, comme pour les autres familles déjà transformées (BPU DQE, Passion Froid...). |

## Bloc Fournisseur (un seul bloc — pas de Fournisseur 2/3)

Occit'Alim n'a qu'un seul fournisseur par ligne (`article_supplier`) — pas de comparaison
multi-fournisseurs comme dans le format canonique multi-blocs. Un seul bloc "Fournisseur" est
rempli, les blocs 2/3 restent entièrement vides (comportement déjà normal du format canonique,
voir `format_cible.md` : "un bloc Fournisseur N entièrement vide n'est jamais signalé").

| Colonne IANORD | Champ Occit'Alim | Confiance | Remarque |
|---|---|---|---|
| Fournisseur (nom) | `article_supplier` (AL) | Haute | Ex. `"[O] Biofinesse"` — à garder tel quel ou retirer le préfixe `[O]` ? Détail mineur, pas bloquant (proposition : garder tel quel, c'est le libellé fournisseur fourni). |
| Conditionnement | `article_orderUnit` (Y) | Haute | Déjà au format texte libre attendu (ex. `"6 bouteilles 75cl"`, `"12 sachets de 250g"`, `"boîte de 350 unités"`, `"Sachet de 2 pièces"`) — correspondance directe, aucune reconstruction nécessaire contrairement aux autres familles de `a_formater/`. |
| Désignation fournisseur | `article_label` (V) | Haute | "Libellé du produit fournisseur, en général = colonne C" — correspondance directe (souvent identique à la colonne 3, comme pour Passion Froid/Episaveurs déjà traités). |
| Référence produit | `article_reference` (U) | Haute | "Référence du produit chez le fournisseur" — correspondance directe. |
| PRIX UNITE REFERENCE (BPU) | `article_priceBillingUnit` (X) | **Décidé (2026-11-20)** | = prix par unité de facturation (W), confirmé = Unité de référence (point n°3). |
| UNITE COMMANDE | `LOT` (bare — sans numéro) si pas de contenant distinct dans `article_orderUnit` (Y), sinon le mot de contenant trouvé dans Y | **Décidé (2026-11-20)** | Voir point n°3. **Important (demandé explicitement)** : la valeur écrite est `LOT` tout court, jamais `LOT 6`/`LOT6` — la base d'intégration n'accepte que la liste fermée de codes courts (`LOT` en fait partie, voir `unites_commande_non_reconnues.md`), un numéro collé au code ne serait pas reconnu. Le nombre (`AA`) va dans le Conditionnement ("LOT DE 6, ..."), jamais dans cette colonne. |
| PRIX UNITE COMMANDE | `article_priceBillingUnit` (X) × `article_nbBillingPerOrder` (AA) | **Décidé (2026-11-20)** | Prix total de la commande = prix par unité de facturation × nombre d'unités de facturation dans la commande. |
| Local (X si local) | dérivé de `product_origin` (G) | **Décidé (2026-11-20)** | Voir point n°4 — `X` seulement si exactement "Région Occitanie". |
| Bio (X si bio) | `product_certification` (K) contient "Agriculture Biologique" | Moyenne | K est une liste de labels séparés par `" ; "` (ex. `"Agriculture Biologique;Commerce Equitable"`) — recherche du libellé exact dans la liste. |
| Circuit court | `product_certification` (K) contient "Direct avec le producteur - circuit court" | Moyenne | Même logique que Bio, sur le même champ K. |
| Label | `product_certification` (K), reste de la liste (hors Bio/Circuit court déjà extraits) | Moyenne | Les autres libellés de K (AOP/AOC, HVE, IGP, Label Rouge, MSC pêche, Produit fermier, STG, Sud de France, Viande française...) rejoints en texte libre, séparés par " ; " comme dans le format canonique existant. |
| Origine | dérivé de `product_origin` (G) | **Décidé (2026-11-20)** | Voir point n°4 (même champ source que Local). |
| Indice I0 | — | Haute | Aucun champ équivalent, laissé vide (comme pour toutes les autres familles déjà transformées). |

## Bloc Allergènes (14 colonnes)

| Colonnes IANORD | Champ Occit'Alim | Confiance | Remarque |
|---|---|---|---|
| Gluten, Crustacés, Oeufs, Poissons, Arachides, Soja, Lait, Fruits à coques, Céleri, Moutarde, Sésame, Sulfites, Lupins, Mollusques | `product_allergen` (L) | Moyenne | L est UNE SEULE colonne, liste de noms séparés par `" ; "` (vocabulaire source : ARACHIDES, CRUSTACES, CÉLERI, FRUITS A COQUE, GLUTEN, LAIT (LACTOSE), LUPIN, MOLLUSQUES, MOUTARDE, OEUF, POISSON, SOJA, SULFITES, SÉSAME — singulier, en majuscules, accents parfois mal encodés dans le fichier). À parser (normaliser accents/casse/singulier-pluriel) et éclater sur les 14 colonnes cibles, convention `"o"` si présent sinon vide (confirmée dans `pretraitement.py`, `ALLERGENES`/`COL_GLUTEN`). `article_allergen` (AH) existe aussi, redondant avec L d'après la remarque "= colonne L" en AH2 — utiliser L uniquement. |

## Divers (fin de ligne)

| Colonne IANORD | Champ Occit'Alim | Confiance | Remarque |
|---|---|---|---|
| TAUX TVA | `product_taxValue` (Q) | Haute | Correspondance directe (ex. `5.5`). |
| Code RNM / ITAVI | — | Haute | Aucun équivalent, laissé vide. |
| (colonne sans nom, 61) | — | Haute | Idem fichiers existants, laissé vide. |
| ID_AURA | — | Haute | Aucun équivalent (spécifique à un autre dispositif régional), laissé vide. |

## Décisions actées (2026-11-20)

1. **Marché** = `product_quality` (R), recopié tel quel (`"Occitalim marché"` /
   `"Occitalim catalogue"`).

2. **Lot** = `product_subFamily` (I), recopié tel quel (14 valeurs).

3. **Unité de référence / Unité de commande / les deux prix** — résolu par analyse croisée de
   `W` (`article_billingUnit`), `X` (`article_priceBillingUnit`), `Y` (`article_orderUnit`) et
   `AA` (`article_nbBillingPerOrder`) : `AA` = quantité totale de l'article, exprimée dans
   l'unité de facturation (`W`), contenue dans UNE commande (`Y`). Vérifié ligne par ligne sur
   6 des 7 exemples (3, 4, 5, 7, 8, 9) — correspondance exacte à chaque fois. Règle retenue :
   - **Unité de référence** = `W` normalisé (bouteille→BOUTEILLE, kg→KG, unité/pièce→PC,
     boite→BOITE...).
   - **PRIX UNITE REFERENCE (BPU)** = `X` directement.
   - **Unité de commande** = le mot de contenant trouvé dans `Y`, SI distinct de l'unité de
     référence (ex. ligne 9 → SACHET, ligne 8 → CAISSE, ligne 4 → SACHET) ; sinon (aucun
     contenant distinct cité, ou même mot que l'unité de référence, ex. ligne 3 "bouteilles" =
     bouteille, ligne 7 "60x100g" sans contenant nommé) → `LOT` **bare, sans numéro** (demandé
     explicitement : la base d'intégration n'accepte que le code court `LOT`, jamais `LOT 6`/
     `LOT6` — le nombre va dans le Conditionnement, "LOT DE 6, ...", jamais collé au code).
   - **PRIX UNITE COMMANDE** = `X` × `AA`.
   - Vocabulaire de mots de contenant utilisé pour cette extraction : liste restreinte propre à
     ce script (seau, sachet, caisse, boîte/boite, bouteille, pot, carton, pack, étui, sac,
     plaque...) — PAS d'import de `MOTS_CONTENANT` (`audit_general.py`), pour ne pas coupler les
     deux produits.
   - **Anomalie non résolue (à surveiller)** : ligne 6 ("2 seaux de 5kg", AA=5) ne suit pas la
     règle (attendu 10 = 2×5kg). Probablement un résidu de numérotation ("2." d'une liste
     d'exemples) collé par erreur dans ce fichier de CONSIGNES, puisque "seaux de 5kg" seul (=5)
     correspond exactement à AA. Traité pour l'instant comme un artefact de l'exemple, pas comme
     une règle à coder — à re-vérifier dès qu'un vrai fichier catalogue sera disponible : si ce
     motif ("N {contenant} de {poids}") revient avec un N>1 qui ne colle jamais au calcul attendu,
     il faudra une règle explicite (actuellement non traitée, le script devra au moins
     signaler/logger l'écart plutôt que choisir silencieusement une interprétation).

## Autres décisions actées (2026-11-20, suite de la discussion)

4. **Local / Origine** — tous deux dérivés de `product_origin` (G), qui prend l'une de ces
   valeurs : `Région Occitanie`, `Départements Limitrophes`, `France`, `Union Européenne`, `Hors
   union européenne`, `A renseigner`, `Information non disponible`. Le format canonique existant
   définit "Local" uniquement pour la région AURA (Auvergne-Rhône-Alpes, voir
   `mapping_colonnes_a_formater.md` note 8) — **sans rapport avec Occitanie**, donc une
   définition propre à ce produit était nécessaire. **Décidé** : `Local = X` uniquement quand G
   est EXACTEMENT (comparaison sur la chaîne entière, pas une recherche de sous-chaîne)
   `"Région Occitanie"` — "Départements Limitrophes" compte comme `Origine = France` mais PAS
   comme Local, pour l'instant. **Ouvert, à retrancher plus tard si besoin** : est-ce que
   "Départements Limitrophes" devrait aussi compter comme Local ?
   `"A renseigner"`/`"Information non disponible"`/valeur vide/non reconnue → Origine ET Local
   laissés vides (pas de correspondance fiable, rien n'est inventé — voir point 5).

5. **Principe général retenu pour tout champ sans correspondance fiable** : laissé vide,
   jamais une valeur par défaut devinée (contrairement à `pretraitement.py`/`traite_origine`,
   qui, pour le format REGAL, remplace une valeur d'origine non reconnue par "France" + un
   commentaire de vérification — ce choix n'est PAS repris ici, sur demande explicite). Cela
   s'applique en particulier à :
   - **Dates de validité** (`article_lowerDateValid`/`article_upperDateValid`, AJ/AK) — aucune
     colonne canonique équivalente dans le bloc Fournisseur actuel, ignorées.
   - **Indice I0, Code RNM / ITAVI, colonne 61 sans nom, ID_AURA** — aucune colonne source
     équivalente, laissées vides (comme pour les autres familles déjà transformées).
   - Toute valeur de `product_origin` (G) hors des 5 cas listés au point 4.

## Contexte métier complémentaire (`RDV Ianord - 091126.pdf`, réunion IANORD/Webgerest du 2026-11-09)

Lu après les décisions ci-dessus (n'a donc pas servi à les prendre), mais utile pour la suite :

- Occit'Alim (GIP créé en 2025) est une centrale d'achat/marketplace de produits locaux/bio pour
  la restauration collective publique en région Occitanie — le fichier "matrix supplier
  product" analysé ici est confirmé être la base commune utilisée à la fois par l'outil
  "Easilys" (logiciel des collèges) et par le site `occitalim.fr`, mise à jour au minimum tous
  les 15 jours.
- **Attention terminologique** : dans ce PDF, "le Lot" désigne le département français du Lot
  (n°46, un des adhérents d'Occit'Alim), **pas** la notion de "Lot" du format canonique IANORD
  (mappée ici sur `product_subFamily`) — deux sens différents du même mot, sans rapport.
  Le fournisseur de l'exemple analysé (`"[O] Biofinesse"`) apparaît bien dans la liste réelle
  des titulaires de marché du Lot présentée dans ce PDF, ce qui confirme que l'échantillon
  analysé est cohérent avec de vraies données Occit'Alim.
- Le PDF liste lui-même, parmi ses questions ouvertes côté IANORD/Webgerest : **"Gestion
  nomenclatures différentes ? (familles de produits, label, origine, etc.)"** — confirme que les
  points ouverts de ce document (Marché, Lot, Local/Origine...) sont des questions encore
  réellement en discussion côté métier, pas seulement une incertitude de cette analyse.

Le script `pretraitement_occitalim.py` et l'app `app_occitalim.py` (voir `CLAUDE.md`) ont été
écrits en suivant ce mapping, et validés contre ce même fichier d'exemple (3 lignes de données
réelles produites, conformes ligne par ligne à ce document) — à revalider dès qu'un vrai fichier
catalogue (plusieurs centaines de lignes) sera disponible.
