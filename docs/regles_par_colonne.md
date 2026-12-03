# Règles par colonne (audit_general.py / audit_general_commentaires.py)

Résumé de ce que chaque colonne du format canonique subit AUJOURD'HUI dans les moteurs
d'audit — à consulter avant de modifier une règle existante, pour savoir ce qu'elle fait déjà
réellement (pas une supposition) et ne pas casser un comportement voisin par accident. Ceci est
un résumé transversal, organisé par colonne — pas un historique chronologique (ça, c'est
`catalogue_erreurs.md`, organisé par numéro de règle) ni un ensemble de patterns génériques
(ça, c'est la skill `convencoes-audit`).

**Si une règle décrite ici change**, mettre à jour ce fichier dans le même commit — sinon il
devient trompeur plutôt qu'utile. Vérifié en lisant le code réel le 2026-12-01 ; si le code a
changé depuis sans que ce fichier ait été mis à jour, faire confiance au code, pas à ce fichier.

## Marché

La colonne Marché est complétée automatiquement quand elle est vide entre deux lignes
identiques, sinon signalée comme champ obligatoire manquant.

## Lot

- Case vide : recopiée si les lignes voisines concordent, sinon signalée comme obligatoire
  manquante.
- Numéro reformaté pour un tri correct (01, 02...09).
- Écriture uniformisée entre lignes similaires.
- Alerte si un numéro semble avoir glissé sur la mauvaise ligne.
- Sert à repérer les désignations dupliquées entre deux Lots différents.

## Désignation de l'article

- Champ obligatoire : signalée si vide.
- Ligne strictement dupliquée (toutes les colonnes identiques) : toute la ligne surlignée en
  rouge, un seul commentaire sur cette colonne.
- Même désignation qu'une autre ligne chez le même fournisseur : signalée comme copie possible
  (variante ou doublon à vérifier).
- Même désignation qu'une ligne d'un Lot différent : signalée (deux lots ne devraient pas
  partager un texte rigoureusement identique).
- Ligne sans désignation ni aucun prix complet nulle part : toute la ligne surlignée,
  probablement résiduelle à supprimer.

## Unité de référence (D)

- Vide : champ obligatoire, signalée.
- Normalisée en 'PC' (silencieux) quand elle n'est qu'une variante d'écriture (pièce/unité/
  pu...).
- Forcée vers KG/L quand le Conditionnement donne une quantité fiable et rien ne confirme déjà
  le contraire (ratio, poids déjà cohérent, abréviation déjà reconnue...).
- Mot de récipient libre (SEAU/SAC/BOCAL...) toujours renvoyé vers 'PC' — jamais une valeur BPU
  valide, même si le prix est déjà cohérent.
- Formats de boîte normalisés ('BOITE 5/1', ou l'abrégé 'B5/1') acceptés tels quels, jamais
  signalés "inhabituels".
- Sinon ("inhabituelle") : signalée à vérifier manuellement, jamais convertie automatiquement.

## Poids à l'unité de référence (E)

- Rempli automatiquement depuis le Conditionnement/la Désignation quand vide et que D est à la
  pièce.
- Vidé automatiquement quand D passe en KG/L (ne sert plus).
- Déjà rempli : jamais recalculé, mais confronté au Conditionnement/Désignation — signalé si
  les deux sources se contredisent.

## Nombre de pièces dans le conditionnement (F)

- Rempli automatiquement, sans commentaire, uniquement quand un contenant à double imbrication
  confirmé (ex: carton de packs) le renseigne et que la case est vide.

## Conditionnement

- Vide + Unité de référence = Unité de commande + prix identiques : rempli à 'VRAC' (vendu au
  poids sans contenant fixe), coloré sans commentaire.
- Référence de plage Excel collée par erreur ('H33:H66') : nettoyée automatiquement.
- Faute de frappe sur un mot de contenant connu : corrigée silencieusement.
- Nombre seul sans unité ni récipient : signalé comme multiplicateur potentiel non pris en
  compte.
- Quantité par récipient physiquement improbable (<1g/1mL) : signalée comme probable confusion
  d'unité.
- Chiffres probablement inversés, contredits par la Désignation fournisseur et le ratio des
  prix : signalé.

## Désignation fournisseur

- Champ optionnel : signalée en gris si vide, jamais bloquant.
- Pas de règle de cohérence propre — utilisée comme source de texte pour déduire le poids/la
  quantité ailleurs (D, E, Conditionnement).

## Référence produit

- Champ optionnel : signalée si vide.
- Plusieurs références dans la même cellule : signalée à séparer en plusieurs lignes.
- Même référence + même prix de référence qu'une autre ligne : signalée comme copie possible.

## Prix de référence (K)

- Vide ou à 0€ : champ obligatoire, signalée (0€ jugé impossible pour un produit réellement
  vendu).
- Jamais réécrit automatiquement, seulement surligné + commenté avec le prix suggéré (recalculé
  via le poids/Conditionnement), à valider soi-même.

## Unité de commande (L)

- Vide : champ obligatoire, signalée.
- Abréviation déjà reconnue d'un récipient (ex: 'C' pour carton, 'BTL' pour bouteille) :
  uniformisée silencieusement vers sa forme canonique.
- Renommée vers le récipient nommé dans le Conditionnement quand elle ne correspond pas et
  qu'un mot fiable est trouvé.
- Sinon signalée comme ne correspondant pas à l'emballage décrit — jamais devinée au hasard.
- Jamais remise en question quand le ratio des prix a déjà confirmé la lecture actuelle
  (sentinel `ratio_pc_deja_confirme`).

## Prix de commande (M)

- Vide ou à 0€ : champ obligatoire, signalée.
- Jamais recalculé automatiquement ; surligné + commenté quand le ratio Prix commande ÷ Prix
  référence ne correspond à aucune lecture plausible du Conditionnement.
- Message prudent avec meilleure estimation (pas de changement) quand rien ne confirme NI
  n'infirme à quoi correspond le ratio.

## Bio

- Case vide complétée automatiquement (coché 'X') quand "bio" est mentionné dans la Désignation
  (article ou fournisseur) sans négation — jamais déduit, jamais retiré si déjà coché.

## Label

- Case vide complétée automatiquement avec le label détecté (Label Rouge/AOP/AOC/IGP/STG/CE2)
  dans la Désignation — même logique que Bio.

## Origine

- Vérifiée seulement si remplie (optionnelle) : doit être une des 4 catégories (France/UE/Hors
  UE/Monde) ou un pays reconnu, sinon signalée (plusieurs valeurs combinées, ou valeur non
  reconnue, avec suggestion si ça ressemble à une région française).

## Local, Circuit court, Gluten, TVA

- Aucune règle de cohérence dans ce moteur — colonnes ignorées par l'audit (pas tracées comme
  champs distincts ici).
