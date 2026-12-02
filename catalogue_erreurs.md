# Catalogue d'erreurs (TT-05)

Un bloc par type d'erreur : description, exemple réel (extrait des fichiers canoniques
confirmés dans `pret_pour_audit/`), gravité pressentie, et si une règle existe déjà dans
`audit_general.py` ou non. Base pour TT-06 (implémentation), TT-08 (seuils) et TT-09 (tests).

## Index (règles numérotées, par ordre croissant — chercher avec `grep -n "^### N\."`)

- 1. Lignes strictement dupliquées (`doublons`)
- 2. Références en double, même prix (`references_doublon`)
- 3. Unité de référence vide (`unite_ref_vide`)
- 4. Unité de référence incohérente (`unite_ref`)
- 5. Prix de référence incohérent (`prix_ref`)
- 6. Unité de commande incohérente (`unite_cmd`)
- 7. Prix de commande incohérent / inexpliqué (`prix_cmd`)
- 8. Poids à l'unité de référence rempli automatiquement (`poids_rempli`)
- 9. Valeurs manquantes (`valeurs_manquantes`)
- 10. Contenant à double imbrication, unité de référence 'PC' imprécise (CAS 3)
- 11. Ligne entièrement vide en fin de tableau (artefact Excel)
- 12. Colonne d'en-tête sans nom
- 13. Colonne obligatoire manquante dans le fichier
- 14. Cellules fusionnées dans la zone d'en-tête (format BPU DQE)
- 15. Bug de détection de colonne sur en-tête au texte différent (corrigé)
- 16. Unité de référence = contenant + quantité, sans poids (ex: œufs "plateau de 60")
- 17. Conditionnement vide pour un produit vendu au poids (CAS 2, "VRAC")
- 18. Désignation fournisseur vide (prix renseigné malgré tout)
- 19. Origine non reconnue ou ambiguë
- 20. Poids à l'unité de référence écrit en texte libre au lieu d'un nombre
- 21. Palette de couleurs consolidée (8 → 6, + 1 nouvelle)
- 22. Le prix de référence (K) n'est JAMAIS écrit automatiquement
- 23. Vocabulaire de récipients très étendu
- 24. Formats de conditionnement supplémentaires reconnus
- 25. "LOT DE N" : l'unité de commande ne garde que "LOT"
- 26. Lignes et colonnes masquées (résidu de filtre Excel) réaffichées automatiquement
- 27. Champs obligatoires / optionnels vides, signalés explicitement
- 28. Même Désignation de l'article, mais Lot différent
- 29. Rapport `.md` : catégories manquantes ou jamais remplies, corrigées
- 30. Tolérance de ratio resserrée de 5 % à 2 %, puis réélargie à 3 %
- 31. Bug corrigé — doublon complet qui ignorait la Désignation
- 32. Bug corrigé — "pièce"/"pièce" jamais utilisé comme nom de récipient réel
- 33. Mot de récipient non reconnu par la base : remplacement automatique (`audit_general.py` seulement)
- 34. Format "BOITE N/M" reconnu comme catégorie de récipient à part entière
- 35. "LOT DE N" : affinage et garde-fou contre la répétition
- 36. Validation d'un "Poids à l'unité de référence" déjà rempli (nouveau — avant, seule la case VIDE était vérifiée)
- 37. Bug corrigé — mauvaise suggestion "SAC" par défaut sur légumes/fruits quand un vrai récipient figurait dans un texte "sale"
- 38. Bugs de double-commentaire corrigés (plusieurs cas indépendants)
- 39. Performance — propriétés `max_column`/`max_row` d'openpyxl recalculées à chaque ligne
- 40. `audit_general_commentaires.py` : liste d'exceptions mécaniques étendue
- 41. ⚠️ Danger découvert en écrivant les tests (TT-09) — importer les deux scripts dans le même processus corrompt silencieusement leurs résultats
- 42. Même unité des deux côtés → mêmes prix, sans exception (`verifie_coherence_unite_prix_identiques`)
- 43. Conditionnement réduit à un nombre nu, sans unité ni récipient (`reconsidere_nombre_sans_unite`)
- 44. Faux signalement de prix sur un contenant pluriel d'unités déjà vendues à l'unité
- 45. Récipient d'une seule unité de référence : aucune correction proposée, dans aucun sens
- 46. Prix à 0€ : alarme dédiée, et analyse de cohérence unité/prix désactivée pour la ligne
- 47. Suggestions de prix reformulées : direction de la correction présentée comme incertaine
- 48. "unité"/"UNITÉ" manquait de la table des catégories de commande ; "boîte"/"carton" ambigus
- 49. Prix figé alors que le conditionnement décrit plusieurs pièces (vendu "à la pièce")
- 50. Bug corrigé — format "BOITE N/M" jamais récupéré quand "boîte" est écrit avec son accent
- 51. "Poids à l'unité de référence" en texte libre : silencieux quand c'est une simple conversion d'unité (`audit_general.py` seulement)
- 52. "litre"/"kilo"/"kilogramme" (en toutes lettres) manquaient de la table des catégories de commande
- 53. Origine non reconnue : message explicite sur l'hypothèse la plus probable (région française)
- 54. Bug corrigé — faute de frappe sur "kg"/"litre" en Unité de commande jamais détectée
- 55. Nouveau statut `incomplet` — fichier canonique auquel il manque une colonne structurelle
- 56. Cas "contenant seul sans poids" (œufs) affiné : poids par calibre + prix confirmé avec confiance
- 57. Colonne insérée par la règle n°55 sans aucune mise en forme
- 58. Même contradiction que la règle n°16, trouvée dans le moteur partagé (`first_scripts/first_attempt_v2_prototype.py`)
- 59. Casse exacte de deux mots acceptés par la base ("Poche"/"Unité"), jamais vérifiée lettre par lettre
- 60. Taille des bulles de commentaire Excel, jusque-là fixe et trop petite pour le texte
- 61. Conditionnement traité comme un diviseur/multiplicateur obligé du prix, même quand Unité de référence = Unité de commande (brutes) et prix déjà identiques
- 62. Même contradiction sur un contenant nommé (pas une unité de poids), avec substitution automatique en plus du prix
- 63. "Bib" (Bag-in-Box) non reconnu comme contenant, signalé à tort comme ne correspondant pas à l'emballage
- 64. "Catégorie légume/fruit → SAC par défaut" appliquée à tort à un liquide embouteillé
- 65. Messages D/K/L/M génériques qui jettent l'explication déjà écrite par la règle d'origine
- 66. Comptage × poids d'un conditionnement jamais multiplié quand l'ordre ou le format est inhabituel
- 67. Comptage du Conditionnement jamais confronté au poids/volume unitaire donné par la Désignation
- 68. "PC"/"unité" avec un comptage abrégé non reconnu ('xNpc') : conversion KG proposée sans aucune base
- 69. La taille de bulle (règle n°60) ne se voyait pas dans Excel desktop, et se perdait dès que le fichier était rouvert
- 70. Préfixe "[Fournisseur N]" dans chaque commentaire, redondant avec la position de la cellule dans le fichier
- 71. Police des commentaires fixée (Calibri, 8 puis 9 pt) et bulle recalculée en conséquence, hauteur proportionnelle au texte
- 72. Bulle de commentaire encore trop haute une fois testée dans Excel (règle n°71) : calibration théorique remplacée par un retour direct
- 73. `<x:Anchor>` (règle n°69) toujours calculé avec des largeurs de colonnes PAR DÉFAUT, fausses pour la plupart des colonnes réelles
- 74. Règle n°73 a exposé un manque de hauteur déjà présent depuis la règle n°72 (masqué jusque-là par la largeur par défaut, trop généreuse)
- 75. Largeur de bulle augmentée de 25% (demande explicite, sans attendre de test de l'assistant)
- 76. Largeur encore trop étroite après la règle n°75 : +25% supplémentaire ; hauteur +10%
- 77. Estimation en caractères/ligne (règles n°71-76) remplacée par une mesure réelle de la largeur du texte (Pillow + police Carlito)
- 78. Marge fixe (règle n°77) pesant disproportionnellement sur les commentaires courts/moyens
- 79. Règle n°78 trop agressive : texte TRONQUÉ (dernière ligne coupée) sur plusieurs colonnes
- 80. Vraie cause de l'excès d'espace (E/M/R) : `<x:Anchor>` ignorait la largeur réelle des colonnes VOISINES (pas seulement la colonne du commentaire)
- 81. Texte encore coupé sur un AUTRE poste Windows (écran différent) — colonnes I et M, largeur réelle pourtant correcte
- 82. Abréviations d'Unité de commande déjà acceptées par la base ('C', 'SACH', 'BTL', 'BID', 'BARQ', 'PCE') signalées à chaque fois comme une incohérence
- 83. "CT" (abréviation de "carton" dans le Conditionnement) non reconnu — l'Unité de commande 'C' correspondante était signalée comme une faute de frappe de 'L'
- 84. Commentaire redondant non supprimé quand Unité de commande et Conditionnement utilisent deux abréviations DIFFÉRENTES du même contenant (ex: 'C' et 'ct', tous deux "carton")
- 85. Unité de commande encore renommée d'après le Conditionnement (et prix encore signalé) même quand Unité de référence = Unité de commande et que les deux prix sont déjà identiques, quelle que soit l'unité
- 86. Conditionnement imbriqué ('CARTON DE 4 X 2,5 KG') : l'Unité de commande était forcée vers le récipient EXTÉRIEUR et le prix signalé à tort, alors que le ratio confirme le SOUS-niveau (ex: 'SACH' = 2,5 kg)
- 87. Unité de référence = récipient (ex: 'BIDON', 'SACHET') convertie à tort en KG, alors que le ratio confirme une vente À LA PIÈCE ('Carton de 6 x 1 pièce')
- 88. Conditionnement 'CT X 160 PC 25 G' (compte collé au mot 'PC', sans second 'x') jamais reconnu : ni le poids rempli, ni le prix confirmé, ni l'unité de commande corrigée
- 89. Le ratio Prix commande ÷ Prix référence n'était pas toujours affiché dans les commentaires qui comparent les deux prix
- 90. La règle "même unité + même prix = accepté" (n°85) n'acceptait que l'égalité de TEXTE brut ('PC' ≠ 'PCE'/'PIECE'/'PU'), pas la même catégorie "vente à la pièce"
- 91. `verifie_unite_commande_etendue` ne reconnaissait que 'boite'/'carton' (sous condition) comme compatibles avec une vente à la pièce — jamais 'plaque'/'barquette'/'caisse'/'seau'/'bouteille'/'paquet'...
- 92. Règle n°88 : l'Unité de référence était forcée vers 'PC' même quand elle était déjà 'KG'/'L' (un choix déjà valide et cohérent) ; un 2e bug découvert en corrigeant celui-ci, qui écrasait quand même l'Unité de commande dans ce cas
- 93. "BT" cru à tort être l'abréviation de "bouteille" (règle n°88) alors que c'est "boite"
- 94. Conditionnement à triple imbrication avec un niveau intermédiaire trivial (compte = 1) jamais reconnu : 'CT X 1 PL X 54 PC 12 G ENV.' ignorait le multiplicateur, signalant un faux écart de prix
- 95. Moteur partagé : Unité de référence 'PC'/'unité' silencieusement convertie en 'KG' même quand l'Unité de commande était déjà 'KG' et déjà cohérente avec le prix via le poids d'une pièce
- 96. La vérification finale (Unité de commande vs mot de récipient dans la Désignation) ajoutait un avertissement même quand le Conditionnement et le prix avaient déjà confirmé l'Unité de commande
- 97. Unité de référence 'PC' + Unité de commande déjà 'KG' signalée à tort comme incohérente, alors que le ratio confirme exactement le prix au kg via le poids d'une pièce (même famille que la règle n°95, mais pour un Conditionnement reconnu par un motif strict)
- 98. Prix de commande couvrant un SOUS-niveau du conditionnement (une pièce individuelle, un sachet/barquette intermédiaire, ou un format "NxQTÉ" sans récipient nommé) signalé à tort comme incohérent, alors qu'il correspondait déjà exactement à ce sous-niveau — plusieurs formats de Conditionnement jamais reconnus ou mal interprétés
- 99. "- PRECO Nj" (délai de livraison) cassait silencieusement ~168 lignes du fichier LOIRET ; formats "N1xN2<comptage>"/"NxN2<contenant>" sans récipient nommé jamais reconnus ; Unité de référence à la pièce déjà cohérente via son poids forcée à tort vers KG
- 100. Moteur partagé : Unité de référence et Unité de commande physiquement incompatibles (kg vs L) — le côté déjà correct était coloré/commenté comme "uniformisé" même quand il n'avait pas changé
- 101. Deux formats "NxN2<mot>" supplémentaires jamais reconnus : récipient CONNU avec Unité de référence déjà 'PC' (ratio = N1×N2) ; "lot" dont la taille n'est écrite que dans la Désignation fournisseur
- 102. Ratio non confirmé par aucun format reconnu : message prudent avec suggestion plutôt que forcer la conversion vers KG ; Unité de commande déjà kg/L reconnue, seul le nom du récipient manquait ; conditionnement "NlotsxMpièces" collé jamais reconnu ; ratio confirmant un SOUS-groupe restait invisible quand l'Unité de référence était déjà 'PC'
- 103. `categorie_commande` ne reconnaissait pas 'C'/'CARTON' comme un contenant connu : Unité de commande 'C' signalée à tort comme faute de frappe de 'L' dès que le Conditionnement décrit clairement plusieurs articles
- 104. Règle "même unité + même prix = accepté tel quel" (n°85/90/91) ne protégeait que l'Unité de commande et les prix, jamais l'Unité de référence elle-même, et ne bloquait pas la vérification finale indépendante
- 105. Format de boîte de conserve abrégé ('B5/1', 'B3/1'...) jamais reconnu comme équivalent à 'BOITE N/M' ; code historique 'boîte A10' jamais mappé à son format normalisé '3/1'
- 106. 'kilo'/'kilogramme' jamais reconnus comme synonymes de 'KG' par le moteur partagé (contrairement à 'litre'/L) — tombaient dans le garde-fou générique "Unité de référence inhabituelle"
- 107. Référence produit répétée avec un Prix de référence DIFFÉRENT : jamais signalé (seul le cas "référence ET prix identiques" l'était)
- 108. Palette de couleurs du moteur "commentaires seulement" réduite à 4 couleurs sémaphore (vert/jaune/orange/rouge) ; régression trouvée en implémentant : des comparaisons internes se fiaient à l'égalité entre constantes de couleur, pas seulement à l'affichage
- 109. Multiplicateur isolé en fin de Conditionnement sans aucun chiffre avant lui ('SOUS ATH X 40') déjà confirmant le ratio, mais signalé comme "rien ne le confirme" (message prudent de la règle n°102)
- 110. "Unité de référence libre non valide (SAC/COLIS/BOITE...) → PC" (règle n°104/99) n'était vérifiée QUE si le Conditionnement se laisse analyser par determine_base_et_quantite — le même cas structurel restait invisible sinon
- 111. Marché Vienne (IA-196, `pretraitement_vienne.py`) branché sur `pretraitement_auto`/Streamlit, « como a_formater » — nécessitait aussi `ecrit_classeur_multi_onglets` accepte un BytesIO et `pretraitement_vienne.py`/`xlrd` ajoutés au Dockerfile/requirements.txt (absents, faisaient planter l'app en silence derrière un HTTP 200 trompeur)

**En ajoutant une règle n°82+ : ajouter aussi une ligne ici**, dans l'ordre numérique, sinon
l'index devient faux et inutile.

## Erreurs déjà couvertes par le code (`audit_general.py`)

### 1. Lignes strictement dupliquées (`doublons`)
- **Exemple réel** : `2026 09 22 Base article groupement 1.xlsx`, ligne 71, "MELANGE COUSCOUS" —
  identique à la ligne 68. Toute la ligne est surlignée en rouge.
- **Gravité pressentie** : avertissement — à trancher par une personne avant import (laquelle
  garder), le script ne supprime rien.
- **Couverte par le code** : oui.

### 2. Références en double, même prix (`references_doublon`)
- **Exemple réel** : même fichier, ligne 68, "MELANGE COUSCOUS" — même Référence produit
  (000013) et même prix de référence (4.33) que la ligne 71.
- **Gravité pressentie** : avertissement (peut être une simple variante de désignation).
- **Couverte par le code** : oui.

### 3. Unité de référence vide (`unite_ref_vide`)
- **Exemple réel** : ligne 50, "ECHALOTTE EMINCEE" — unité de référence vide, à compléter
  manuellement.
- **Gravité pressentie** : bloquante — sans cette valeur, impossible de comparer prix/unité.
- **Couverte par le code** : oui.
- **Mise à jour 2026-10-22** : cette catégorie de rapport (`unite_ref_vide`) n'existe plus en
  tant que telle — fusionnée dans la nouvelle catégorie n°27 ("Champs obligatoires vides"),
  marquée en orange avec un commentaire explicite au lieu d'une simple couleur grise muette.

### 4. Unité de référence incohérente (`unite_ref`)
- **Exemple réel** : ligne 369, "ANETH" — unité changée de 'PC' vers 'KG' car le
  conditionnement ("SACHET DE 250 GR") décrit un récipient, pas une unité de mesure directe.
- **Gravité pressentie** : avertissement (changement déjà expliqué et tracé, à confirmer).
- **Couverte par le code** : oui.

### 5. Prix de référence incohérent (`prix_ref`)
- **Exemple réel** : ligne 212, "TRAVERS DE PORC TRANCHE FERMIER" — prix recalculé
  (22.15 ÷ 0.5 kg = 44.3) ET signalé comme très éloigné de la médiane des lignes comparables
  (×5.0 d'écart).
- **Gravité pressentie** : bloquante quand l'écart est fort (facteur ×5 ici) — probable
  erreur de saisie (zéro en trop/en moins).
- **Couverte par le code** : oui.

### 6. Unité de commande incohérente (`unite_cmd`)
- **Exemple réel** : ligne 30, "NAVET ROND VIOLET CAT.1" — unité changée en 'CAGEOT' d'après
  le conditionnement, car 'CARTON' (valeur source) ne correspond pas au contenant décrit.
- **Gravité pressentie** : avertissement.
- **Couverte par le code** : oui.

### 7. Prix de commande incohérent / inexpliqué (`prix_cmd`)
- **Exemple réel** : ligne 104, "FARINE DE MAÏS" — prix de référence cohérent avec la
  catégorie, mais prix de commande (5.9) ne correspond pas à la quantité du conditionnement
  (attendu ~29.5) — le script ne recalcule PAS ce prix, juste signale.
- **Gravité pressentie** : bloquante — prix probablement faux (zéro oublié), à corriger avant
  import.
- **Couverte par le code** : oui.

### 8. Poids à l'unité de référence rempli automatiquement (`poids_rempli`)
- **Exemple réel** : ligne 107, "HUILE D'OLIVE VIERGE EXTRA" — poids déduit du
  conditionnement (0.75 L par pièce), confirmé par le ratio des prix (×12 pièces).
- **Gravité pressentie** : information, pas une erreur — seule valeur que le script écrit
  automatiquement (toujours avec confirmation par ratio de prix).
- **Couverte par le code** : oui.

### 9. Valeurs manquantes (`valeurs_manquantes`)
- **Exemple réel** : ligne 200, "EMINCE DE PORC FERMIER" — prix de commande manquant.
- **Gravité pressentie** : bloquante.
- **Couverte par le code** : oui.
- **Mise à jour 2026-10-22** : en réalité, cette catégorie de rapport n'a jamais été remplie
  (aucun code ne produisait le mot "manquant" dans un commentaire — un prix vide était
  seulement colorié en gris, sans texte). Catégorie supprimée, remplacée par la n°27 ("Champs
  obligatoires vides"), qui elle couvre vraiment ce cas.

### 10. Contenant à double imbrication, unité de référence 'PC' imprécise (CAS 3)
- **Exemple réel** : `Base article groupement 1.xlsx` et `2.xlsx`, lignes "GOURDE
  POMME/FRAISE/POIRE/PECHE" (8 lignes au total, 4 par fichier) — conditionnement "CARTON DE 8
  PACKS DE 4 GOURDES DE 90 GR" : unité de référence source 'PC' générique, alors que le vrai
  niveau vendu est le pack (contenant intermédiaire). Règle métier documentée dans
  `useful_stuff/Exemples unités et prix 6.xlsx` ("CAS 3" : colisage défini → le nom du
  contenant devient l'unité de référence/commande, avec poids et nombre de pièces
  obligatoires).
- **Correction appliquée** (uniquement quand le ratio Prix commande ÷ Prix référence confirme
  exactement le nombre de contenants intermédiaires, ex. 8 packs/carton) : Unité de référence
  → 'PACK', Poids à l'unité de référence → 0.36 (kg), Nombre de pièces dans conditionnement →
  4, Unité de commande → 'CARTON'.
- **Gravité pressentie** : information (correction automatique fiable, confirmée par le prix),
  pas une erreur à signaler à une personne.
- **Couverte par le code** : oui (ajouté le 2026-10-15 — motif volontairement très strict,
  limité aux 8 lignes exactes ci-dessus sur l'ensemble des 11 fichiers testés, voir
  `piece_carton_candidats` / `_traite_ligne_etendue_nucleo` dans `audit_general.py`).

### 15. Bug de détection de colonne sur en-tête au texte différent (corrigé)
- **Découvert en creusant le cas des œufs ci-dessous** : `localise_feuille_et_colonnes`
  repérait la colonne "Unité de référence" par une recherche en substring
  (`"unité de référence" in texte`). Les 6 fichiers `Base IANOR AGAPE 16 ...` utilisent un
  texte différent pour leurs colonnes 4 ("Unité Référence", sans "de") et 5 ("Poids de la PC
  (si Unité de référence = PC)") — cette dernière contient, à l'intérieur de sa parenthèse,
  la phrase exacte "unité de référence", ce qui faisait pointer `col_unite_ref` à TORT sur la
  colonne Poids (toujours vide) dans les 6 fichiers, au lieu de la vraie colonne 4. Résultat
  avant correction : TOUTES les lignes de ces 6 fichiers étaient signalées "Unité de référence
  vide", quelle que soit leur vraie valeur.
- **Gravité** : bloquante (cassait l'audit entier de 6 fichiers sur 11, pas juste quelques
  lignes).
- **Corrigé le 2026-10-15** : détection par préfixe (`texte.startswith("poids")` /
  `texte.startswith("unité") and "référence" in texte`) au lieu d'une recherche en substring —
  couvre les deux formulations sans ambiguïté. Zéro impact sur les 5 fichiers de référence
  (vérifié, mêmes totaux avant/après).

### 16. Unité de référence = contenant + quantité, sans poids (ex: œufs "plateau de 60")
- **Exemple réel** : `Base IANOR AGAPE 16 Produits laitiers (2).xlsx`, lignes 104-106 — unité
  de référence directement écrite "plateau de 60" / "caisse de 180" / "caisse de 360", prix de
  référence toujours égal au prix de commande (jamais divisé par le nombre de pièces).
- **Besoin métier** : pouvoir comparer le prix à l'unité (par œuf) entre fournisseurs, quel
  que soit le conditionnement (un plateau de 60 n'est pas comparable à une caisse de 360 sans
  ramener au prix par pièce).
- **Correction appliquée (version d'origine, 2026-10-15)** : Unité de référence → 'PC', Prix de
  référence recalculé par pièce (prix de commande ÷ N), Unité de commande → nom du contenant
  seul ('PLATEAU'/'CAISSE'), Nombre de pièces dans conditionnement → N (seulement si la colonne
  existe dans le fichier — absente des fichiers IANOR AGAPE, voir erreur n°13).
- **Gravité pressentie** : bloquante avant correction (prix non comparable / prix de référence
  copié du prix de commande sans division) ; information une fois corrigé.
- **Couverte par le code** : oui (ajouté le 2026-10-15, motif strict limité à "CONTENANT DE N"
  sans aucun poids — 3 lignes concernées sur les 11 fichiers testés, voir
  `RE_CONTENANT_SEUL_SANS_POIDS` dans `audit_general.py`).
- **Révision (2026-11-10)** : une fois la colonne "Nombre de pièces" réellement disponible
  (règle n°55) et testée de bout en bout (règle n°56), l'utilisatrice a relevé une contradiction
  entre "Unité de référence → 'PC'" et "Nombre de pièces → N" : la colonne F se définit comme
  le nombre de pièces contenues dans **UNE** unité de référence (`format_cible.md`, colonne 6) —
  si l'unité de référence est déjà 'PC' (une seule pièce), un N=60 n'a pas de sens. Remplacé par
  la même convention que le cas "PAQUET" déjà en place pour les contenants à double imbrication
  (règle n°10, GOURDE POMME) : Unité de référence → 'PAQUET' (terme générique, pas 'PC' ni le
  nom précis du contenant), Unité de commande → nom du contenant ('PLATEAU'/'CAISSE', inchangé),
  Nombre de pièces → N (inchangé). Conséquences : plus de recalcul de prix par pièce — Prix de
  référence et Prix de commande décrivent maintenant le même niveau, ils doivent simplement être
  égaux (sinon signalé, sans jamais écrire — règle n°22) ; "Poids à l'unité de référence" ne se
  remplit plus avec le calibre d'œuf (règle n°56, partie 3, retirée) — cette colonne ne se
  remplit que si Unité de référence = 'PC' (`format_cible.md`), qui n'est plus le cas ici, comme
  pour 'PAQUET'/GOURDE POMME qui la laisse vide aussi. Revalidé sur les mêmes 6 fichiers AGAPE et
  les 3 suites de non-régression (aucun changement de total, ce chemin de code n'étant exercé
  par aucun des 7 fichiers de référence).

### 17. Conditionnement vide pour un produit vendu au poids (CAS 2, "VRAC")
- **Exemple réel** : `Base IANOR AGAPE 16 Viandes fraiches (1).xlsx` (29 lignes, 5-38) et
  `Base IANOR AGAPE 16 Volailles (1) (1).xlsx` (28 lignes, 3-28) — Conditionnement vide, mais
  Unité de référence = Unité de commande (KG), et prix de référence = prix de commande
  exactement : pas une donnée manquante, le produit est vendu au poids sans récipient fixe
  (CAS 2 documenté dans `useful_stuff/Exemples unités et prix 6.xlsx` — viandes, poissons,
  fromages, fruits et légumes).
- **Correction appliquée** : Conditionnement rempli à `'VRAC'`, avec commentaire expliquant
  pourquoi (pas une anomalie, juste l'absence de récipient).
- **Gravité pressentie** : information, pas une erreur.
- **Couverte par le code** : oui (ajouté le 2026-10-16).

### 18. Désignation fournisseur vide (prix renseigné malgré tout)
- **Exemple réel** : `MDC_IMPORT_MARCHE - Lots frais 2026 exel.xlsx`, 260 occurrences — semble
  être une convention de ce fichier (colonne jugée redondante avec Désignation de l'article),
  pas un oubli systématique.
- **Décision provisoire** : copier la valeur de Désignation de l'article en attendant une
  clarification avec le métier — **pas encore implémenté**, à faire une fois la discussion
  métier tranchée.
- **Gravité pressentie** : avertissement.
- **Couverte par le code** : non (décision en attente).

### 19. Origine non reconnue ou ambiguë
- **Exemple réel** : 88 occurrences sur les 11 fichiers testés — régions au lieu d'un pays
  ("Charente", "Sud-Ouest"), valeurs combinées ("FRANCE, UE", "UE/non UE", "Islande/Iles
  féroé"), faute de frappe ("Esspagne"), qualificatif non standard ("transformé en France").
- **Gravité pressentie** : avertissement (ambiguïté à clarifier par une personne, jamais
  corrigée automatiquement — contrairement à `pretraitement.traite_origine`, qui lui réécrit
  en 'France').
- **Couverte par le code** : oui (ajouté le 2026-10-16, `verifie_origine` dans
  `audit_general.py` — liste de pays volontairement élargie par rapport à celle de
  `pretraitement.py`, observée directement dans les fichiers réels).

### 20. Poids à l'unité de référence écrit en texte libre au lieu d'un nombre
- **Exemple réel** : 219 lignes sur les fichiers `Base IANOR AGAPE 16 Epicerie/Produits
  laitiers/Surgelé.xlsx` (+ 1 ligne dans `MDC_IMPORT_MARCHE`, ligne 91, "unité") — au lieu
  d'un nombre, la cellule contient du texte comme `'seau de 5 kg'`, `'100 g'`, `'boîte 3/1'`.
  Avant correction, ce texte était traité comme "déjà rempli" (il n'est pas vide), masquant
  silencieusement une vraie incohérence de type.
- **Correction appliquée** : réutilisation du même parseur que pour le Conditionnement (même
  vocabulaire de récipients) — 152 valeurs converties automatiquement en nombre (kg/L), 67
  non convertibles (codes de contenance "boîte N/N" sans équivalent poids connu, ou "unité")
  signalées pour correction manuelle.
- **Bug corrigé au passage** : "boîte" (avec accent) ne correspondait à aucun mot de récipient
  connu (liste écrite sans accent, "boite") — corrigé, les deux formes sont maintenant
  reconnues.
- **Gravité pressentie** : bloquante avant correction (problème de type non détecté) ;
  information pour les 152 converties, avertissement pour les 67 restantes.
- **Couverte par le code** : oui (ajouté le 2026-10-16).

## Erreurs observées (TT-03/TT-04) mais PAS ENCORE couvertes par le code

### 11. Ligne entièrement vide en fin de tableau (artefact Excel)
- **Exemple réel** : `Base IANOR AGAPE 16 Epicerie.xlsx`, ligne 236 — toutes les colonnes
  vides, y compris Marché/Lot qui sont sinon toujours remplis.
- **Gravité pressentie** : avertissement (ligne à ignorer/supprimer, pas une vraie donnée).
- **Couverte par le code** : non — pas de règle dédiée pour détecter une ligne 100% vide au
  milieu/fin de la zone utilisée.

### 12. Colonne d'en-tête sans nom
- **Exemple réel** : colonne 61 du modèle (en-tête vide, entre "Code RNM / ITAVI" et
  "ID_AURA"), détectée par pandas comme `Unnamed: 57` dans les fichiers IANOR AGAPE.
- **Gravité pressentie** : avertissement — à clarifier avec le métier (usage réel ou
  colonne à supprimer du modèle).
- **Couverte par le code** : non.

### 13. Colonne obligatoire manquante dans le fichier
- **Exemple réel** : les 6 fichiers `Base IANOR AGAPE 16 ...` n'ont pas la colonne 6
  ("Nombre de Pièces dans conditionnement"), présente dans le modèle de référence.
- **Gravité pressentie** : bloquante — fichier incomplet par rapport au format cible.
- **Couverte par le code** : non — `pretraitement_auto.detecte_format` ne vérifie
  actuellement ni le nombre de colonnes ni leur contenu exact (voir note dans
  `format_cible.md`).

### 14. Cellules fusionnées dans la zone d'en-tête (format BPU DQE)
- **Exemple réel** : onglet "Page de Garde" des fichiers `a_formater/`, 20 à 24 plages
  fusionnées — texte libre, pas de données tabulaires.
- **Gravité pressentie** : sans objet pour l'audit (onglet à exclure), mais bloquant pour
  un futur script de transformation de ce format s'il n'est pas anticipé.
- **Couverte par le code** : non applicable (format pas encore pris en charge).

### 58. Même contradiction que la règle n°16, trouvée dans le moteur partagé (`first_scripts/first_attempt_v2_prototype.py`)
- **Découvert le 2026-11-10** en recherchant d'autres cas semblables à celui corrigé dans la
  règle n°16 (Unité de référence → 'PC' alors qu'un vrai décompte de pièces est connu et
  mériterait plutôt 'PAQUET' + colonne F, voir la révision de la règle n°16). Même contradiction,
  déclenchée différemment : ici, c'est l'Unité de référence qui est déjà un simple mot de
  récipient ("Seau", "Colis", "Carton"...), et le **Conditionnement** qui porte le décompte
  ("Seau de 75 pièces") — fonction `traite_ligne` (`PACKAGE_TYPES` / `extraire_nombre_pieces`,
  lignes ~800-852).
- **Exemple réel** : `pret_pour_audit/MDC_IMPORT_MARCHE - Lots frais 2026 exel.xlsx`, lignes
  138-141 (toutes des œufs) :
  | Ligne | Unité réf | Conditionnement | Prix réf = Prix cmd | D actuel | K suggéré actuel |
  |---|---|---|---|---|---|
  | 138 | Seau | "Seau de 75 pièces" | 17,57€ | PC | 17,57÷75=0,2343€ |
  | 139 | Poche | "Colis de 4 x 10 pièces" | 13,63€ | PC | 13,63÷40=0,3407€ |
  | 140 | Colis | "Colis de 100 pièces" | 44,60€ | PC | 44,60÷100=0,446€ |
  | 141 | Carton | "Colis de 60 pièces" | 26,94€ | PC | 26,94÷60=0,449€ |

  Dans les 4 cas, Prix de référence est déjà égal à Prix de commande (exactement comme le cas
  œufs de la règle n°16) — le décompte (75/40/100/60) sert uniquement à calculer une suggestion
  de prix par pièce, puis est perdu : il n'est jamais écrit dans "Nombre de pièces" (F reste
  `None`).
- **Correction envisagée** (même principe que la révision de la règle n°16, PAS encore
  appliquée) : Unité de référence → 'PAQUET' (au lieu de 'PC'), Nombre de pièces → le décompte
  (75/40/100/60), plus de recalcul de prix par pièce (Prix de référence = Prix de commande déjà,
  comme pour le cas œufs de la règle n°16).
- **Gravité pressentie** : information (prix déjà cohérents une fois corrigé, rien à corriger
  en urgence) — mais incohérence identique à celle déjà corrigée ailleurs, laissée ici pour que
  le constat ne se perde pas.
- **Couverte par le code** : **non, volontairement reporté** — ce code vit dans le moteur
  partagé par les deux engines (`motor`, importé par `audit_general.py` ET
  `audit_general_commentaires.py` — voir le danger de la règle n°41) et touche l'un des 7
  fichiers de référence (donc les totaux de non-régression changeraient) : l'utilisatrice a
  préféré laisser tel quel pour l'instant plutôt que de corriger dans la foulée de la règle
  n°16, le temps de revoir ça plus posément.

## Erreurs et règles ajoutées depuis (2026-10-20 à 2026-10-22)

Le jeu de fichiers de référence est passé de 5 à **7 fichiers** (ajout de
`2026 09 22 Base article groupement 5.xlsx` et `2026 09 22 Base article groupement
commun.xlsx`). Les règles ci-dessous ont été ajoutées ou corrigées en les auditant.

### 21. Palette de couleurs consolidée (8 → 6, + 1 nouvelle)

Les couleurs historiques, qui se recoupaient sémantiquement, ont été fusionnées en 6, plus
une 7e ajoutée depuis pour un besoin différent (complétude, pas cohérence) :

| Catégorie | Couleur (ARGB) |
|---|---|
| Changement confirmé (D/L recalculés avec confirmation par le ratio des prix) | `FF93CDDC` (bleu) |
| Cellule vide / aucune conversion fiable / champ optionnel vide | `FFBFBFBF` (gris) |
| Incohérence (prix suggéré non appliqué, unité de commande suspecte...) | `FFD5A6BD` (rose/mauve) |
| Prix sans aucune explication dans le texte | `FF92D050` (vert) |
| Copie possible (même Référence+prix, ou même Désignation) | `FFFF6969` (rouge clair) |
| Ligne strictement dupliquée (ligne entière) | `FFFF0000` (rouge vif) |
| **Champ obligatoire vide** (nouveau, n°27 ci-dessous) | `FFFABF8F` (orange) |

### 22. Le prix de référence (K) n'est JAMAIS écrit automatiquement

Avant : quand le script était confiant dans un recalcul de prix de référence, il écrivait la
nouvelle valeur (couleur bleue). **Décision changée** : même un recalcul confiant n'est plus
jamais appliqué automatiquement — seulement surligné en rose + commenté ("Prix de référence
suggéré : ... — à vérifier, non modifié automatiquement"), exactement comme une incohérence.
Une personne valide toujours elle-même un changement de prix. Modifié à la fois dans
`audit_general.py` et dans le moteur partagé `first_scripts/first_attempt_v2_prototype.py`.

### 23. Vocabulaire de récipients très étendu

`MOTS_CONTENANT` est passé de ~22 à 32 mots, au fil des fichiers réels rencontrés : ajout de
`bac`, `coffret`, `plaquette`, `paquet`, `etui`/`étui`, `bombe` (+ `bouteile`, faute de frappe
fréquente à un seul L, déjà tolérée). Une seconde liste séparée (`mots_types` dans
`verifie_unite_commande_etendue`) doit être tenue à jour EN PARALLÈLE à chaque ajout — sinon
l'unité de commande fraîchement confirmée est re-signalée à tort comme incohérente juste
après (bug trouvé et corrigé plusieurs fois ce lot-ci).

### 24. Formats de conditionnement supplémentaires reconnus

- `CARTON 6 PIECES DE 300 GR` (sans "DE" entre le récipient et le nombre).
- `COLIS 30 G X100` / `COLIS X960 5 KG` (poids et compte dans n'importe quel ordre, séparés
  par "X" collé au nombre).
- `CARTON X 5 ST X 1 KG` (sachet abrégé en "ST", reconnu UNIQUEMENT à cette position précise
  — pas ajouté au vocabulaire général des récipients, trop court et ambigu ailleurs).
- `PIECE DE 8 PORTIONS` (le mot de comptage final n'est plus limité à une liste fermée :
  "pièces"/"u"/"portions"/"tranches", ou n'importe quel autre mot qui n'est pas lui-même une
  unité de poids/volume reconnue — ex: "CAGEOT BOIS 12 U", "CARTON 14 SACHETS").
- Qualificatifs de matière à un ou plusieurs mots entre le récipient et sa quantité
  ("CAISSE BOIS 10 KG", "CAGEOT BOIS OU CARTON 5KG").
- `CONTENANT DE N X QTÉ UNITÉ` dont le ratio confirme N exactement (pas la quantité totale) :
  réinterprété comme "prix par sous-paquet", Unité de référence devient `PC`, le poids d'un
  sous-paquet renseigne la colonne 5, prix inchangés (ex: "CARTON DE 9 X 500 GR" avec ratio=9).

### 25. "LOT DE N" : l'unité de commande ne garde que "LOT"

Avant : l'unité de commande pouvait devenir "LOT DE 4". **Décision changée** : elle ne garde
que `LOT` (le nombre n'est pas vraiment une unité), et le nombre est reporté en préfixe du
Conditionnement ("LOT DE 4, 4 x 125g") — sauf si le mot "lot" y figure déjà sous une forme ou
une autre, pour ne pas le répéter. Centralisé au point d'écriture unique de la colonne Unité
de commande dans `audite_fournisseur`.

### 26. Lignes et colonnes masquées (résidu de filtre Excel) réaffichées automatiquement

Une personne qui remplit le fichier applique parfois un filtre automatique pour ne voir qu'un
sous-ensemble de produits, puis enregistre le fichier dans cet état : les lignes (voire une
colonne) masquées contiennent souvent un produit bien réel, invisible à la relecture si elles
ne sont pas réaffichées. `desocculte_lignes_et_colonnes` les réaffiche systématiquement, pour
tous les fichiers — purement cosmétique, ne touche aucune donnée. Trouvé sur
`2026 09 22 Base article groupement 5.xlsx` (577 lignes masquées) et
`MDC_IMPORT_MARCHE...xlsx` (1 colonne, Désignation fournisseur du Fournisseur 1).

### 27. Champs obligatoires / optionnels vides, signalés explicitement

Nouvelle règle (`signale_champs_obligatoires_optionnels`), appliquée uniquement sur une ligne
qui contient déjà au moins une donnée (une ligne totalement vide reste gérée par la règle n°11
ci-dessous, candidate à la suppression) :
- **Obligatoires** (orange, "bloque l'intégration") : Marché, Lot, Désignation de l'article,
  Unité de référence, et par bloc Fournisseur : son nom, l'Unité de commande, le Prix de
  référence, le Prix de commande.
- **Optionnels** (gris, "conseillé") : par bloc Fournisseur : Conditionnement, Désignation
  fournisseur, Référence produit.
- Un bloc Fournisseur N entièrement vide n'est jamais signalé (il n'a simplement pas
  participé à cette ligne — le bloc Fournisseur 2/3 n'existe que pour comparaison avec le 1).

**Mise à jour (2026-11-09)** : `audit_general_commentaires.py` avait une exception volontaire
qui n'existe plus — Unité de référence et Unité de commande vides n'y étaient jamais signalées
comme "champ obligatoire vide" (contrairement à `audit_general.py`), au motif que choisir la
bonne unité serait la responsabilité de l'équipe d'audit, pas de la personne qui remplit le
fichier. Retiré à la demande de l'utilisateur : la règle doit être identique dans les deux
moteurs, peu importe la raison pour laquelle une colonne est vide — voir les totaux mis à jour
dans « Jeu de référence » plus bas.

### 28. Même Désignation de l'article, mais Lot différent

Deux lots distincts ne devraient pas décrire le même produit avec un texte de désignation
rigoureusement identique — signe qu'il manque une information distinctive (variété, poids,
origine, label...) dans au moins l'une des deux lignes. Fusionné dans
`signale_designation_dupliquee` (même fonction que la règle n°2, juste un second signalement
indépendant sur la même colonne — une ligne peut recevoir les deux à la fois).

### 29. Rapport `.md` : catégories manquantes ou jamais remplies, corrigées

En relisant les nouveaux signalements ci-dessus, plusieurs trous ont été trouvés dans
`calcule_categories_rapport` (qui classe les commentaires posés sur la feuille par catégorie
pour le rapport `.md` et l'app Streamlit) : le signalement "même Désignation, même
fournisseur" (règle n°2 originale) n'apparaissait dans AUCUNE catégorie du rapport (invisible,
bien que marqué dans le fichier) ; "Unité de référence vide" et "Valeurs manquantes"
n'étaient, elles, jamais remplies du tout (aucun code ne produit le mot "manquant" dans un
commentaire) — supprimées, remplacées par les nouvelles catégories n°27/28 ci-dessus, plus
cohérentes. Un oubli similaire existait dans `app.py` (total de cellules marquées affiché dans
l'app, pas mis à jour avec la nouvelle règle n°27) — corrigé aussi.

Le rapport `.md` liste maintenant, tout en haut, les valeurs UNIQUES de Lot (triées par ordre
croissant du numéro de lot) et de chaque Fournisseur (espaces de début/fin comptés, pour
repérer une variante qui devrait être identique à une autre mais ne l'est pas exactement).

### 30. Tolérance de ratio resserrée de 5 % à 2 %, puis réélargie à 3 %

`TOLERANCE_RATIO` (utilisée partout pour confirmer qu'un ratio Prix commande ÷ Prix référence
correspond à une quantité attendue) est passée de 5 % à 2 % le 2026-10-22, jugée trop
permissive. Conséquence mesurée : 5 cellules en plus signalées sur `groupement 1` (des cas à
2-3,5 % d'écart, auparavant acceptés en silence), aucune perte de confirmation déjà posée
ailleurs.

**Mise à jour (2026-10-22, plus tard le même jour)** : 2 % s'est révélé trop strict à l'usage
inverse — plusieurs cas réels avec un écart de 2-3 % (arrondis de pesée, conditionnement
légèrement variable) étaient signalés à tort comme incohérents alors qu'ils sont normaux côté
métier. Remontée à **3 %**, valeur actuelle de `motor.TOLERANCE_RATIO`, utilisée de façon
identique dans `audit_general.py` et `audit_general_commentaires.py`. (Deux commentaires de
code mentionnant encore "2%" à titre d'exemple historique subsistent dans `audit_general.py` —
lignes ~1268 et ~1439 — ils documentent le raisonnement d'origine, pas la valeur actuellement
appliquée ; à corriger si le code est retouché pour une autre raison.)

### 31. Bug corrigé — doublon complet qui ignorait la Désignation

`detecte_lignes_dupliquees` comparait toutes les colonnes SAUF la Désignation de l'article
pour décider qu'une ligne entière est un doublon strict — deux produits réellement différents
(ex: "SAUTE VEAU BIO" vs "SAUTE VEAU LR", même référence/conditionnement/prix) étaient peints
en rouge vif à tort. Corrigé : la Désignation fait maintenant partie de la clé de
comparaison — seules les VRAIES duplicatas restent en rouge vif ; la fonction séparée qui
servait de redondance partielle à ce cas (`detecte_doublons_par_reference`) a été supprimée.

### 32. Bug corrigé — "pièce"/"pièce" jamais utilisé comme nom de récipient réel

Plusieurs motifs de conditionnement utilisent "pièce" comme marqueur de comptage générique
("CARTON 6 PIECES DE 300 GR", "CARTON DE 40 PIECES") — ce n'est jamais un vrai récipient à
reprendre tel quel dans l'unité de commande ou de référence. Corrigé à trois endroits
différents du code (trouvé un par un, le même bug reproduit par plusieurs règles
indépendantes) : la substitution directe de l'unité de commande, le cas "contenant à double
imbrication" (CAS 3, règle n°10), et la détection de récipient imbriqué de premier niveau.

## Erreurs et règles ajoutées depuis (2026-10-22 à 2026-10-26)

### 33. Mot de récipient non reconnu par la base : remplacement automatique (`audit_general.py` seulement)

Avant, un mot comme "COLIS" ou "CAGEOT" (absent de la liste fermée acceptée par la base
d'intégration, voir `unites_commande_non_reconnues.md`) était seulement confirmé comme cohérent
avec le conditionnement, jamais corrigé. **Décision métier appliquée** : dans
`audit_general.py` uniquement, l'Unité de commande (et, le cas échéant, l'Unité de référence)
est maintenant réécrite directement par son équivalent officiel (`motor.CONTENANT_ABREGE`,
construit à partir de la colonne "Unité de remplacement" de `unites_commande_non_reconnues.xlsx`
— ex. `colis → CARTON`, `cageot → PLATEAU`, `caisse → CARTON`, `pack → LOT`), avec un
commentaire explicite ("'COLIS' n'étant pas reconnu par la base, remplacé par son équivalent
officiel 'CARTON'"). Une abréviation d'un récipient déjà correct (ex. `bq → BARQUETTE`) est
traitée pareil, dans le même dictionnaire.
- **Choix volontaire et explicite** : cette règle ne s'applique **que** dans
  `audit_general.py`. Dans `audit_general_commentaires.py` (version destinée à une personne non
  technique), elle est désactivée : "la responsabilité de laisser l'unité correcte est celle de
  l'équipe d'audit, pas de la personne qui remplit le fichier" — voir le docstring de ce
  fichier et `format_cible.md`. La seule chose que `audit_general_commentaires.py` reconnaît,
  c'est quand la personne a DÉJÀ écrit le mot officiellement correct (ex. "CARTON" alors que le
  conditionnement dit "colis") : dans ce cas, aucune incohérence n'est signalée — c'est déjà le
  résultat recherché.
- **Gravité pressentie** : information (correction fiable, motivée par l'intégration, pas une
  erreur de saisie).
- **Couverte par le code** : oui, `audit_general.py` seulement (ajoutée le 2026-10-26).

### 34. Format "BOITE N/M" reconnu comme catégorie de récipient à part entière

- **Exemple réel** : conditionnement du type "BOITE 4/1", "BOITE 5/1" — avant, ce format
  n'était rattaché à aucune catégorie connue et pouvait déclencher une incohérence Unité de
  commande à tort, en plus du signalement légitime posé ailleurs.
- **Correction appliquée** : `RE_FORMAT_BOITE` reconnaît ce motif et le rattache à la catégorie
  "boite", qui est désormais acceptée comme cohérente avec une Unité de commande "BOITE".
- **Gravité pressentie** : correction technique (évite un double-commentaire contradictoire sur
  la même cellule), pas une erreur en soi.
- **Couverte par le code** : oui (ajoutée le 2026-10-22, `reconsidere_format_boite`).

### 35. "LOT DE N" : affinage et garde-fou contre la répétition

Suite de la règle n°25 : l'Unité de commande "N PIECES" écrite telle quelle par le fournisseur
(ex. "12 PIECES") est maintenant reconnue et convertie en "LOT DE N" **sauf si** l'Unité de
commande actuelle est déjà "LOT" ou "LOT DE N" sous une autre forme — dans ce cas, aucun
changement n'est proposé (évite de transformer une valeur déjà correcte en une formulation
légèrement différente, qui serait un changement sans réel apport). Détection des comptages de
pièces élargie à des formats libres ("6 BOTTES", "8U", "X20 U"), pas seulement "N pièces"/"N
pieces" au sens strict.
- **Gravité pressentie** : information (correction fiable).
- **Couverte par le code** : oui.

### 36. Validation d'un "Poids à l'unité de référence" déjà rempli (nouveau — avant, seule la case VIDE était vérifiée)

- **Avant** : le script ne remplissait le "Poids à l'unité de référence" que lorsqu'il était
  vide ; une valeur déjà présente n'était jamais recoupée avec le conditionnement ou la
  désignation.
- **Correction appliquée** : `reconsidere_poids_piece_existant` recoupe maintenant une valeur
  déjà présente avec le poids déductible du conditionnement/de la désignation ; en cas d'écart,
  la cellule est surlignée avec un commentaire ("le poids attendu semble plutôt être...") — la
  valeur n'est JAMAIS réécrite automatiquement dans ce cas (contrairement au remplissage d'une
  case vide, qui lui reste une écriture directe si confirmé par le ratio de prix).
- **Gravité pressentie** : avertissement — à vérifier par une personne.
- **Couverte par le code** : oui (ajoutée le 2026-10-22).

### 37. Bug corrigé — mauvaise suggestion "SAC" par défaut sur légumes/fruits quand un vrai récipient figurait dans un texte "sale"

- **Exemple réel** : `2026 09 22 Base article groupement commun.xlsx`, lignes 58-60 et 63 —
  conditionnement du type "COLIS BOIS 4 KG 12 PIECES". `applique_defaut_legume` ne regardait que
  le motif STRICT (`motor.mot_type_conditionnement`), qui échoue sur un texte aussi irrégulier,
  concluait à tort "aucun récipient trouvé" et proposait "SAC" par défaut — alors qu'un
  récipient ("COLIS") était bien nommé, juste dans un texte au format inhabituel.
- **Correction appliquée** : le garde-fou vérifie maintenant AUSSI le motif souple
  (`mot_contenant_dans_conditionnement`, recherche n'importe où dans le texte) avant de
  conclure à l'absence de récipient — corrigé à la fois dans `audit_general.py` et
  `audit_general_commentaires.py`.
- **Gravité** : le changement erroné écrasait une Unité de commande déjà correcte
  ("COLIS"/devenu "CARTON" une fois la règle n°33 appliquée) par "SAC", avec un commentaire
  contradictoire — corrigé.
- **Couverte par le code** : oui (corrigée le 2026-10-26).

### 38. Bugs de double-commentaire corrigés (plusieurs cas indépendants)

Motif récurrent ce lot-ci : deux mécanismes indépendants (le chemin principal qui décide d'un
changement, et le garde-fou de fin de fonction `verifie_unite_commande_etendue`/
`audite_fournisseur` qui revérifie la cohérence) arrivaient chacun à une conclusion différente
sur la MÊME cellule, produisant deux commentaires empilés et contradictoires. Cas trouvés et
corrigés un par un, par enrichissement du garde-fou (reconnaît maintenant aussi l'abréviation
d'un récipient déjà correct, en plus du remplacement officiel pour un récipient non reconnu) :
format BOITE N/M (règle n°34), BOCAL/POT (comparaison sur le texte littéral de l'Unité de
commande, pas sur la catégorie regroupée qui aurait fait rater la comparaison), LOT/LOT DE N
(règle n°35), et COLIS/CARTON/BARQUETTE (règles n°33 et 37 combinées — dernier cas trouvé :
`audit_general_commentaires.py`, groupement commun ligne 7, "BQ DE 125 GR X 12" confirmé en
"BARQUETTE", mais revérifié à tort contre une liste qui ne couvrait que les remplacements
officiels, pas les abréviations).
- **Couverte par le code** : oui, dans les deux fichiers, au fil des cas trouvés par tests de
  non-régression sur les 7 fichiers (aucune duplication de commentaire restante au 2026-10-26,
  vérifié par balayage automatique de tous les commentaires posés).

### 39. Performance — propriétés `max_column`/`max_row` d'openpyxl recalculées à chaque ligne

Bug de performance pur (zéro impact sur le résultat) : plusieurs fonctions
(`marque_lignes_dupliquees`, `applique_formatage_uniforme`, `calcule_categories_rapport`, et le
repérage des lignes vides dans `traite_feuille`) relisaient `ws.max_column`/`ws.max_row` à
CHAQUE itération de leur boucle sur les lignes — ces propriétés ne sont pas mises en cache par
openpyxl, chaque accès reparcourt toutes les cellules de la feuille. Sur les plus gros fichiers,
le temps total des 7 fichiers combinés était passé d'environ 20 secondes à près de 2 minutes.
Corrigé en mettant `max_column`/`max_row` dans une variable locale une seule fois avant chaque
boucle. Ce même correctif technique a été appliqué dans les deux fichiers.

### 40. `audit_general_commentaires.py` : liste d'exceptions mécaniques étendue

Au-delà des corrections mécaniques déjà listées dans son propre docstring (voir le fichier
lui-même, en-tête), deux écritures silencieuses supplémentaires ont été ajoutées ce lot-ci,
dans le même esprit ("aucun jugement de contenu requis") : le remplissage du "Poids à l'unité
de référence" vide (déjà silencieux dans `audit_general.py`, désormais avec un commentaire
explicatif ici, par transparence envers un lecteur non technique) et la normalisation d'un
synonyme pur d'unité de référence déjà dans la liste acceptée (kilo/kilogramme → KG, litre → L,
pièce/piece → PC — jamais "Unité", qui reste un code à part entière). Le remplacement
"mot non reconnu → équivalent officiel de la base" (règle n°33) reste volontairement exclu de
ce fichier — seule son exception inverse (reconnaître que le mot déjà écrit EST l'équivalent
officiel, et donc ne rien signaler) y est présente.

### 41. ⚠️ Danger découvert en écrivant les tests (TT-09) — importer les deux scripts dans le même processus corrompt silencieusement leurs résultats

`audit_general.py` et `audit_general_commentaires.py` partagent le même moteur
(`first_scripts/first_attempt_v2_prototype.py`, importé comme `motor`) et **chacun écrase, dès
son import, des constantes globales dessus** (`motor.CONTENANT_ABREGE`, `motor.TOLERANCE_RATIO`,
etc. — voir en tête de chaque fichier, juste après les imports) avec SES PROPRES valeurs.
Problème : comme `motor` n'est chargé qu'une seule fois par processus Python (mécanisme normal
de `sys.modules`), si un même programme importe les DEUX scripts, le second import écrase
silencieusement les constantes posées par le premier — sans aucune erreur, aucun avertissement.

- **Repéré comment** : en écrivant un premier jet de tests de non-régression qui importait les
  deux scripts dans le même fichier de test. Les totaux de `audit_general.py` tombaient de 234 à
  204 lignes avec incohérence sur `groupement 3` (et des écarts similaires sur 3 autres
  fichiers) selon que le test tournait seul ou après avoir importé
  `audit_general_commentaires`.
- **Confirmé** : `motor.CONTENANT_ABREGE['colis']` vaut `'CARTON'` juste après `import
  audit_general`, mais devient `'COLIS'` dès qu'`audit_general_commentaires` est importé
  ensuite dans le même interpréteur — alors que la variable manipulée est littéralement le même
  objet Python (`ag.motor is agc.motor` → `True`).
- **Pas un bug dans la logique métier des deux scripts** : chacun, utilisé seul (en CLI, ou
  importé seul comme le fait `app.py`), se comporte correctement. Le risque n'existe que si un
  même processus Python importe les deux.
- **Mitigation appliquée** : `test_non_regression_audit_general.py` et
  `test_non_regression_audit_commentaires.py` sont deux fichiers de test séparés, chacun
  n'important qu'un seul des deux scripts, à lancer dans deux invocations `pytest` distinctes —
  jamais ensemble.
- **Point de vigilance pour la suite** : tout futur code qui aurait besoin des deux en même
  temps (ex. un agent qui orchestrerait les deux versions, ou un test qui les comparerait) devra
  isoler chaque appel dans son propre processus (`subprocess`, ou deux process `multiprocessing`
  séparés) plutôt que de les importer tous les deux dans le même interpréteur.

### 42. Même unité des deux côtés → mêmes prix, sans exception (`verifie_coherence_unite_prix_identiques`)

Nouvelle règle inconditionnelle (les deux moteurs) : quand l'Unité de référence et l'Unité de
commande finales sont le même texte, les deux prix (référence et commande) DOIVENT être
égaux — signalé systématiquement, même quand le Conditionnement semble expliquer
mathématiquement l'écart (contrairement au reste du moteur, qui acceptait ce cas en silence).
Garde-fou contre le doublon : si `resultat.couleur_m` est déjà posé (le moteur partagé a déjà
détecté ce même cas via son propre canal "même unité, ratio ≠ 1, rien ne l'explique"), la
nouvelle règle ne rajoute rien, pour ne pas signaler deux fois la même cellule (trouvé via
`test_sans_doublon_de_commentaire`). N'affecte que "MDC_IMPORT_MARCHE" parmi les 7 fichiers de
référence — exemple réel : ligne 163 "pâté de foie supérieur", KG des deux côtés, 0,6667€
contre 0,95€.

**Bug corrigé (2026-11-10)** : la comparaison utilisait `resultat.nouveau_k` (une simple
SUGGESTION de recalcul, jamais écrite dans la cellule — voir règle n°22, "le prix de référence
n'est JAMAIS écrit automatiquement") à la place du Prix de référence RÉEL, ce qui pouvait
produire un message contradictoire : "les deux prix devraient être égaux... mais Prix de
référence (0.225) ≠ Prix de commande (2.25)" alors que le Prix de référence RÉEL affiché dans
la cellule valait en fait aussi 2.25€ (donc déjà égal). Trouvé par l'utilisateur en testant le
fichier Vivalya MP ARDECHE 24 (ligne 92, "Pomme de terre crue épluchée cube... 5 kg", Unité de
référence = Unité de commande = 'KG', Prix de référence = Prix de commande = 2,25€,
Conditionnement = "10KG"). Corrigé en séparant deux cas : (1) les prix RÉELS diffèrent → message
d'origine, avec les vraies valeurs ; (2) les prix réels sont déjà égaux, mais une suggestion de
recalcul (`nouveau_k`) existe quand même, parce que le Conditionnement indique une quantité
réelle différente de 1 (ex: "10KG") → nouveau message, qui ne prétend plus que les prix
diffèrent : "cette relation est correcte. Mais le Conditionnement... indique en fait une
quantité différente de 1... vérifiez si l'Unité de commande et/ou le Prix de commande
reflètent bien tout le conditionnement, ou seulement une partie." Aucun changement de total
(même cellule marquée avant/après, seul le texte était faux).

### 43. Conditionnement réduit à un nombre nu, sans unité ni récipient (`reconsidere_nombre_sans_unite`)

Un Conditionnement recopié tel quel depuis la source quand aucun code/mot n'a permis de
l'interpréter (ex: "6,000", vu sur `pretraitement_a_formater.transforme_ardeche` quand le code
source "UC" n'est ni KG/L/UN ni un mot de contenant reconnu dans la désignation) passait
inaperçu : aucune règle ne signalait ce nombre, alors qu'un nombre différent de 1 peut être un
multiplicateur de prix jamais vérifié. Nouvelle règle, les deux moteurs : un nombre nu ≠ 1 dans
le Conditionnement est désormais signalé explicitement sur sa propre cellule ("ce nombre peut
être un multiplicateur du prix qui n'a pas été pris en compte"). Un nombre = 1 reste muet (rien
à multiplier). Exemple réel : DADS MP ARDECHE 24 Lot 06, "Lait 1/2 écrémé UHT BIO", UC="BT"
(aucun mot de contenant dans la désignation), Conditionnement="6,000".

### 44. Faux signalement de prix sur un contenant pluriel d'unités déjà vendues à l'unité

Quand le Conditionnement nomme un récipient trouvé dans la désignation ET que l'Unité de
commande dit déjà qu'on vend à l'unité individuelle ("UNITÉ", "PIECE", "PC"), le nombre lu
devant ce récipient (ex: "48" dans "48 POTS DE 125G") n'est qu'un compte de récipients dans un
emballage plus grand, PAS un multiplicateur du prix de commande (déjà au récipient). Avant
cette règle, `determine_base_et_quantite` traitait ce nombre comme un total à diviser
(48 × 125 g = 6 kg), suggérant à tort un prix de référence 48 fois trop petit. Corrigé en
retrouvant le nombre N séparément (même regex que celle qui l'a reconnu) et en divisant la
quantité par N avant le calcul du ratio, uniquement quand l'Unité de commande indique déjà une
vente à l'unité. La suggestion "l'unité de commande semble plutôt être '<récipient>'" (utile,
correcte) n'est pas affectée, seule la suggestion de prix erronée disparaît. Exemple réel :
DADS MP ARDECHE 24 Lot 06, "Yaourt 1/2 écrémé nature pot carton (x48) 125 g", Unité de
commande="UNITÉ", Conditionnement="48 POTS DE 125G", Prix de référence=3,04€/kg (correct) —
suggérait à tort 0,0633€/kg avant correction.

### 45. Récipient d'une seule unité de référence : aucune correction proposée, dans aucun sens

Quand l'Unité de référence et l'Unité de commande sont déjà identiques, que le Prix de
référence est déjà égal au Prix de commande (rien à recalculer), et que le Conditionnement ne
décrit qu'UNE seule unité de référence (ex: "BRIQUE DE 1 L" ou "SACHET DE 1 KG", quantité = 1),
plus aucune suggestion de changer l'Unité de commande n'est faite — ni vers le mot du récipient
(le nommer n'apporte aucune information de plus que l'unité de mesure déjà écrite), ni dans
l'autre sens. Règle symétrique demandée explicitement par l'utilisateur ("vale pra os dois
lados"), confirmée après lui avoir montré, comme contre-exemple, le cas réel "SACHET DE 1 KG"
(`2026 09 22 Base article groupement 1.xlsx`, lignes 183-191, ex: STEAK HACHE DE BOEUF) —
structurellement identique au cas "BRIQUE DE 1 L" qu'elle avait signalé (DADS MP ARDECHE 24
Lot 06) : la même règle s'applique aux deux, pas de garder un cas en exception. Pour une
quantité ≠ 1 (ex: "SEAU DE 10 L"), la suggestion continue d'apparaître normalement — voir les
totaux de non-régression mis à jour ci-dessous.

### 46. Prix à 0€ : alarme dédiée, et analyse de cohérence unité/prix désactivée pour la ligne

Un Prix de référence ou un Prix de commande valant exactement 0€ est désormais signalé
explicitement sur sa propre cellule ("Un prix de 0€ est impossible pour un article réellement
vendu — vérifier la saisie..."), au lieu de passer inaperçu ou de produire un signalement
inadapté (un ratio/calcul de prix basé sur une division par 0 n'a aucun sens). Quand l'un des
deux prix vaut 0, toute la suite de l'analyse de cohérence unité/prix pour cette ligne
(`traite_ligne_etendue`, `verifie_coherence_unite_prix_identiques`, etc.) est sautée : demandé
explicitement par l'utilisateur, qui a jugé que "não fará muito sentido" de comparer des
unités/prix quand le prix de départ est déjà 0. Trouvé sur le fichier Vivalya MP ARDECHE 24
(beaucoup de lignes à "0,000 €" côté source, probablement des prix non communiqués par le
fournisseur plutôt que des cases vides) — n'affecte aucun des 7 fichiers de référence (aucun
prix à 0€ exact dedans), donc aucun total de non-régression à mettre à jour.

**Mise à jour (2026-11-10, couleur)** : d'abord posée avec le gris générique
(`COULEUR_A_VERIFIER`, "FFBFBFBF" — utilisé partout ailleurs pour "cellule vide/aucune
conversion fiable"), ce qui rendait l'alarme indiscernable des dizaines d'autres cellules
grises d'une feuille sans rapport avec un prix à 0€. Remplacée par une couleur dédiée
(`COULEUR_PRIX_ZERO`, "FFD9D2E9", un lavande pâle) : repérable à l'œil, mais volontairement
discrète (pas aussi voyante que l'orange "champ obligatoire" ou le rose "ratio suspect"),
puisqu'il s'agit probablement d'une donnée manquante plutôt que d'une vraie incohérence à
corriger — demandé explicitement par l'utilisateur, qui a aussi proposé l'option inverse
(garder le gris et changer tous les autres usages) ; option écartée ici pour ne pas toucher à
la dizaine d'autres cas qui réutilisent légitimement ce gris générique ailleurs dans le code.

### 47. Suggestions de prix reformulées : direction de la correction présentée comme incertaine

Les messages qui suggéraient un recalcul de prix (ex: "Prix de référence suggéré : X ÷ N = Y")
affirmaient une seule direction de correction, celle qui divise le Prix de commande — jamais
l'inverse (multiplier le Prix de référence). Rien dans les données ne permet pourtant de savoir
lequel des deux prix contient réellement l'erreur : le Conditionnement confirme juste qu'un
FACTEUR existe entre les deux valeurs attendues, pas lequel des deux champs a été mal saisi.
Reformulé (3 messages distincts, dans les deux moteurs) pour présenter les deux lectures
possibles sans trancher : "soit le Prix de référence devrait être X÷N, soit le Prix de commande
devrait être Y×N — à vérifier." Demandé explicitement par l'utilisateur le 2026-11-10, après
avoir vu le message affirmer "le prix de référence devrait être 0.225€" sur un cas où le Prix
de commande (2.25€, pour un conditionnement "10KG") aurait tout aussi bien pu être celui qui
avait l'erreur (devrait être 22.5€, si le Prix de référence à 2.25€ était en fait déjà
correct). Aucun changement de total (même cellule marquée avant/après, seul le texte change).

**Mise à jour (2026-11-10, arrondi)** : tout prix mentionné ou suggéré dans un commentaire
passe maintenant par une nouvelle fonction `formate_prix()` (les deux moteurs) — arrondi
"classique" à 2 décimales (0,5 arrondit toujours vers le haut) et toujours affiché avec le
symbole "€", plutôt que le `round(x, 4)` utilisé jusque-là (ex: "0.225€" ou "22.5€", avec un
nombre de décimales incohérent d'un message à l'autre). Important : n'utilise PAS le `round()`
natif de Python, qui arrondit au pair le plus proche ("banker's rounding") et souffre en plus de
l'imprécision binaire des float (`round(2.675, 2)` vaut 2.67 en Python, pas 2.68) —
`formate_prix()` passe par `Decimal(str(valeur))` (la représentation décimale la plus courte qui
redonne exactement ce float) avant d'arrondir avec `ROUND_HALF_UP`, pour un résultat qui
correspond à ce qu'une personne attend d'un arrondi classique. Demandé explicitement par
l'utilisateur. Aucun changement de total de non-régression (l'arrondi touche uniquement
l'affichage dans le texte des commentaires, jamais les valeurs numériques utilisées pour décider
si une cellule est marquée ou non).

### 48. "unité"/"UNITÉ" manquait de la table des catégories de commande ; "boîte"/"carton" ambigus

`categorie_commande("unité")` renvoyait "unite" tel quel (catégorie jamais traitée par aucune
exception de `verifie_unite_commande_etendue`), faute d'entrée dans `CATEGORIES_COMMANDE` (qui
ne connaissait que "piece"/"pièce"/"pot"/"pu" → "pc"). Conséquence : une Unité de commande
"unité" se faisait signaler à tort comme incohérente dès qu'UN SEUL mot de contenant
apparaissait n'importe où dans le Conditionnement/la Désignation, même sans rapport avec la
quantité réellement commandée. Trouvé par l'utilisateur sur `Base IANOR AGAPE 16 Epicerie.xlsx`,
ligne 40 ("poudre de tomates - boîte de 900 g", Conditionnement déjà "unité" seul, Unité de
commande "unité" signalée "ne semble pas correspondre à l'emballage"). Corrigé : ajout de
"unite" → "pc" dans `CATEGORIES_COMMANDE` (les deux moteurs, par surcharge comme les autres
constantes du moteur partagé).

Une fois cette catégorie reconnue, un second problème est apparu : "boîte"/"carton" n'étaient
pas dans la liste des mots déjà acceptés comme équivalents à "pc" (seuls "pièce"/"pot"/"sachet"
l'étaient) — ces deux mots désignent le plus souvent un contenant qui GROUPE plusieurs pièces
(ex: "carton de 6 boîtes"), donc l'exception ne les couvrait pas par défaut. Mais "boîte de
900 g" (notre cas réel) ne groupe rien : c'est une seule boîte, le nombre qui suit est un
poids, pas un compte. Nouvelle fonction `_boite_ou_carton_groupe_plusieurs_pieces()` (les deux
moteurs) : cherche le nombre qui suit directement "boîte"/"carton" — s'il est suivi d'une unité
de poids/volume reconnue (g, kg, L...), c'est un poids → traité comme une pièce unique
(compatible avec "pc") ; sinon (rien, ou un autre mot comme "boîtes"/"pièces") → c'est un
compte de plusieurs pièces → reste incompatible, signalé normalement (ex: "carton de 6
boîtes", "boîte de 12"). Si "boîte" et "carton" apparaissent tous les deux dans le même texte,
il suffit qu'UN SEUL des deux groupe réellement pour que l'ensemble reste incompatible (évite
qu'un "carton de 6 boîtes" soit validé à tort via le mot "boîte" isolé, qui lui n'a pas son
propre nombre adjacent). Choix fait parmi 3 options proposées à l'utilisateur (traiter
boîte/carton comme toujours équivalents à "pc" ; seulement selon le nombre adjacent ; ou ne pas
y toucher) — elle a choisi l'option intermédiaire. Aucun changement de total de non-régression
sur les 7 fichiers de référence.

### 49. Prix figé alors que le conditionnement décrit plusieurs pièces (vendu "à la pièce")

Quand l'Unité de référence est déjà à la pièce ('PC') et que le ratio Prix commande ÷ Prix
référence confirme candidat_ok = 1 (le CONTENANT ENTIER est vendu, pas chacune de ses N
pièces — règle existante, voir "PLAQUE DE 30 PIECES" = un gâteau entier coupé en 30 parts),
rien n'était signalé dès que le Poids à l'unité de référence était déjà rempli — l'unité de
commande se faisait renommer d'après le récipient du conditionnement, sans jamais questionner
si le Prix de commande (identique au Prix de référence, donc jamais multiplié par N) a vraiment
un sens pour ce récipient. Nouveau signalement sur le Prix de référence : "Le conditionnement
indique N pièces, mais le Prix de commande est égal au Prix de référence — rien n'indique
qu'il couvre bien les N pièces plutôt qu'une seule."

Signalé SEULEMENT quand c'est le moteur qui vient d'inférer/changer l'unité de commande à
partir du conditionnement — jamais quand la personne qui a rempli le fichier avait déjà écrit
elle-même ce récipient (ou son équivalent officiel déjà reconnu) comme unité de commande :
une confirmation humaine, pas une inférence. Trouvé par l'utilisateur sur Base IANOR AGAPE 16
Epicerie, lignes 77-83 ("carton de 120 pièces" avec unité de commande SOURCE = 'unité', prix
jamais multiplié). Distingué, après qu'elle ait demandé si l'unité de commande source était
déjà le contenant ou non dans un cas de "bolo" (gâteau), de deux faux positifs rencontrés en
testant sur les 7 fichiers de référence : "PLAQUE DE 30 PIECES" (groupement 2, ligne 588,
unité de commande SOURCE déjà 'PLAQUE') et "COLIS DE 12 BOTTES" (groupement commun, lignes
296/297/433, unité de commande SOURCE déjà 'CARTON', l'équivalent officiel de 'colis') — dans
les deux cas, une plaque/un colis entier à un prix plausible, déjà confirmé par la personne qui
a rempli le fichier, pas une inférence à vérifier. Exige de comparer l'unité de commande
D'ORIGINE au bon mot : celui du récipient EXTÉRIEUR d'un contenant imbriqué (mot_ext_imbrique,
ex: "colis" dans "COLIS DE 12 BOTTES") s'il existe, sinon le mot du récipient trouvé
directement (mot_piece) — et à la fois le mot brut ET son équivalent officiel reconnu
(CONTENANT_ABREGE, et dans `audit_general_commentaires.py` aussi EQUIVALENTS_OFFICIELS_BASE,
qui couvre des cas que CONTENANT_ABREGE ne couvre pas dans ce moteur spécifiquement).

Au passage, bug corrigé dans `audit_general_commentaires.py` : le signalement générique du
Prix de référence (`elif resultat.couleur_k in COULEURS_INCOHERENCE and resultat.commentaire_k`)
remplaçait TOUJOURS le texte déjà préparé par un message générique ("ne semble pas correspondre
à l'emballage ou au prix de commande"), alors que `resultat.commentaire_k` est toujours déjà
rempli à ce stade (la condition l'exige) — jetait donc systématiquement une explication utile
déjà écrite. Réutilise maintenant `resultat.commentaire_k`/`resultat.couleur_k` directement,
comme le fait déjà `audit_general.py` pour le même cas.

N'affecte qu'une seule ligne parmi les 7 fichiers de référence : "Base article groupement
commun", ligne 828 ("LEVURE BOULANGER 42 G X12", Conditionnement "BARQUETTE 42 G X12", unité de
commande SOURCE = "COLIS" — ne correspond ni à "barquette" ni à son équivalent officiel, donc
une vraie inférence de ce moteur, à juste titre signalée). Totaux mis à jour : +1 cellule
marquée dans les deux moteurs (lignes avec incohérence inchangées, cette ligne était déjà
signalée pour une autre raison).

### 50. Bug corrigé — format "BOITE N/M" jamais récupéré quand "boîte" est écrit avec son accent

`reconsidere_format_boite` (règle n°34) cherchait le motif "BOITE N/M" directement dans le
texte BRUT du Conditionnement, avec une regex qui ne reconnaît que des variantes SANS accent
("boite"/"boites"/"bote"/"botes"). Dans un vrai fichier ("î" accentué, l'orthographe standard
du mot en français), la regex ne correspondait donc JAMAIS, et le format N/M n'était jamais
récupéré : l'Unité de commande restait "BOITE" générique au lieu de "BOITE 5/1"/"BOITE 3/1"
etc., silencieusement, sans même un signalement — un vrai regroupement perdu, pas juste un
cas "à vérifier". Trouvé par l'utilisateur sur `Base IANOR AGAPE 16 Epicerie.xlsx`, lignes 3
à 218 (plus de 60 lignes, "boîte 3/1"/"boîte 4/4"/"boîte 5/1"... partout dans le fichier).

Corrigé en cherchant le motif sur le texte NORMALISÉ (accents retirés via
`motor.normalise_texte`), pas sur le texte brut — fonctionne aussi bien pour "boîte" (accentué,
la graphie la plus courante dans les fichiers réels) que pour "boite" (déjà sans accent,
parfois vu aussi), sans avoir à dupliquer le motif pour chaque variante d'accentuation.
Aucun changement de total de non-régression sur les 7 fichiers de référence (aucun n'a cet
accent sur ce mot précis).

### 51. "Poids à l'unité de référence" en texte libre : silencieux quand c'est une simple conversion d'unité (`audit_general.py` seulement)

Un "Poids à l'unité de référence" écrit en texte libre (ex: "475 g") était systématiquement
signalé (couleur + commentaire "interprété à partir du texte d'origine"), même quand
`determine_base_et_quantite` ne reconnaît ici qu'un NOMBRE NU avec son unité (aucun récipient,
3e élément du résultat = `None`) — un pur changement d'écriture ("475 g" -> 0.475), rien de
réellement décidé ou deviné. Désormais silencieux dans ce cas précis (comme les autres
uniformisations purement mécaniques déjà silencieuses ailleurs — pièce -> PC, casse...) : la
valeur est quand même écrite dans la cellule, mais sans couleur, sans commentaire, et sans
compter la ligne comme "à problème". Un vrai récipient trouvé dans le texte (ex: "seau de
5 kg", 3e élément = "seau") reste signalé normalement : c'est une interprétation à vérifier,
pas une simple conversion d'unité. Demandé par l'utilisateur le 2026-11-10, vu sur Base IANOR
AGAPE 16 Epicerie, lignes 85-86 ("475 g"/"550 g").

Appliqué SEULEMENT à `audit_general.py` : dans `audit_general_commentaires.py`, la valeur
n'est jamais écrite dans la cellule (ce moteur ne corrige jamais, il commente seulement) — le
commentaire y est le SEUL signal que le texte a été compris, donc le retirer ferait disparaître
toute trace de la conversion (la cellule resterait "475 g" sans aucune indication). Décidé avec
l'utilisateur après lui avoir signalé cette asymétrie : le silence ne s'applique qu'une fois la
correction réellement appliquée ailleurs. Aucun changement de total de non-régression sur les 7
fichiers de référence.

### 52. "litre"/"kilo"/"kilogramme" (en toutes lettres) manquaient de la table des catégories de commande

Même bug que la règle n°48 ("unité" absente de `CATEGORIES_COMMANDE`), cette fois pour les mots
en toutes lettres de kg/L : seuls les codes courts "kg"/"l" étaient reconnus par
`categorie_commande`, jamais "litre(s)"/"kilo(s)"/"kilogramme(s)". Conséquence :
`categorie_commande("litre")` renvoyait "litre" tel quel, une catégorie qu'aucune exception de
`verifie_unite_commande_etendue` ne traite — en particulier, `cat in ("kg", "l")` (la toute
première exemption, "déjà au bon format, rien à signaler") échoue sur "litre" ≠ "l". Une Unité
de commande "litre" se faisait donc signaler à tort comme incohérente dès qu'un mot de
contenant apparaissait dans le Conditionnement, même pour un contenant d'UNE SEULE unité où
Unité de référence = Unité de commande = "litre" et les deux prix déjà identiques (la règle
n°45 sur les contenants d'1 unité ne pouvait pas s'appliquer non plus, puisqu'elle dépend du
même mécanisme en amont). Trouvé par l'utilisateur sur Base IANOR AGAPE 16 Epicerie, ligne 115
("extrait de vanille", Unité de commande "litre", Conditionnement "bouteille de 1 l") — elle
avait l'impression de redemander la même règle que n°45 sans comprendre pourquoi elle
continuait d'apparaître : la cause réelle était différente à chaque fois (un mot non reconnu
par la table de catégories), le symptôme seul se ressemblait.

Corrigé en ajoutant "litre"/"litres" -> "l" et "kilo"/"kilos"/"kilogramme"/"kilogrammes" -> "kg"
à `CATEGORIES_COMMANDE` (les deux moteurs, même surcharge que pour "unite"). "litre" est
confirmé présent dans 3 fichiers réels (Base IANOR AGAPE 16 Epicerie, Base IANOR AGAPE 16
Produits laitiers, et MDC_IMPORT_MARCHE parmi les 7 fichiers de référence) ; "kilo"/"kilogramme"
ajoutés par anticipation (même risque, pas encore vus en pratique). Aucun changement de total
de non-régression sur les 7 fichiers de référence.

### 53. Origine non reconnue : message explicite sur l'hypothèse la plus probable (région française)

`verifie_origine` signalait une valeur d'Origine non reconnue (ni une des 4 catégories France/
UE/Hors UE/Monde, ni un pays de `PAYS_ORIGINE_CONNUS`) avec un message générique ("vérifier
l'orthographe, ou que ce pays existe bien"), sans jamais dire QUOI vérifier en premier. Dans la
pratique, l'écrasante majorité de ces valeurs non reconnues sont des noms de région ou de
département français (ex: "Charente", vu sur `Base IANOR AGAPE 16 Produits laitiers.xlsx`,
lignes 112-138, et `Base IANOR AGAPE 16 Charcuterie.xlsx`/`Base IANOR AGAPE 16 Epicerie.xlsx`) —
pas des pays mal orthographiés. Demandé par l'utilisateur le 2026-11-10 : rendre cette
hypothèse explicite dans le message plutôt que de laisser deviner.

Message reformulé (les deux moteurs) : "Si ce n'est pas un pays, c'est probablement une région
ou un département français... auquel cas Origine devrait plutôt être 'France'... à vérifier
avant de corriger." Reste une simple REFORMULATION du signalement, pas un changement de
comportement : `verifie_origine` ne modifie toujours jamais la valeur elle-même (documenté
dans son propre docstring) — contrairement à `pretraitement_a_formater._origine_bpu` (famille
MP ARDECHE 24), qui, elle, réécrit automatiquement vers "France" pour les régions de
`REGIONS_FRANCE` (une liste précise et validée, propre à cette famille de fichiers) ; aucune
liste équivalente n'existe pour l'ensemble des ~100 départements français, donc pas de
réécriture automatique ici, seulement le signalement explicite. Aucun changement de total de
non-régression sur les 7 fichiers de référence (texte du message changé, pas son déclenchement).

### 54. Bug corrigé — faute de frappe sur "kg"/"litre" en Unité de commande jamais détectée

`verifie_unite_commande_etendue` ne compare l'Unité de commande qu'à un mot de récipient
trouvé dans le Conditionnement/la Désignation (ex: "carton", "pot"...) ; quand ni l'un ni
l'autre n'en nomme aucun (ex: Conditionnement = "1 litre", un simple nombre + unité, sans
récipient), la fonction n'a rien à comparer et conclut par défaut que tout est cohérent — même
si l'Unité de commande elle-même est une faute de frappe pure et simple du code de base (ex:
"plitre" pour "litre"), ça passait totalement inaperçu, sans le moindre signalement. Trouvé
par l'utilisateur sur `Base IANOR AGAPE 16 Produits laitiers.xlsx`, ligne 35 ("plitre" en
Unité de commande, Conditionnement "1 litre", Unité de référence "litre" — rien n'était
signalé alors que l'Unité de commande ne veut rien dire).

Corrigé en ajoutant un contrôle dédié (les deux moteurs), réutilisant `_distance_un` (déjà
utilisée pour les fautes de frappe de mots de récipient, ex: "BARQUETE") : si l'Unité de
commande est à une seule lettre près de "kg"/"l"/"litre"/"kilo"/"kilogramme", elle est
signalée explicitement ("ressemble à une faute de frappe de 'LITRE'..."), avant même de
chercher un mot de récipient à comparer. Aucun changement de total de non-régression sur les 7
fichiers de référence (aucune Unité de commande de ce type n'y est mal orthographiée).

### 55. Nouveau statut `incomplet` — fichier canonique auquel il manque une colonne structurelle

`pretraitement_auto.detecte_format()` considérait un fichier "canonique" dès qu'il trouvait
les deux en-têtes ancres ("désignation de l'article" + "unité de référence"), sans jamais
vérifier si les AUTRES colonnes du bloc commun (format_cible.md) existent vraiment. Les 6
fichiers `Base IANOR AGAPE 16 ...` n'ont pas de colonne "Nombre de pièces dans
conditionnement" — ils étaient donc traités en silence exactement comme un fichier `deja_au_
format` complet, sans que la personne qui dépose le fichier en soit informée. Demandé par
l'utilisateur le 2026-11-10 (voir aussi `detection_format_causes.md`, section 4, et
`format_cible.md`, "Note technique" : ce même écart y était déjà documenté comme "à corriger
séparément" depuis le 2026-10-30, jamais traité jusqu'ici).

Nouveau 4e statut externe `incomplet` (`canonique_incomplet` en interne) : un fichier
canonique SANS cette colonne reçoit ce statut plutôt que `deja_au_format`, pour que
`audit_pipeline.py` puisse en informer la personne plutôt que de rester silencieux.

**Mise à jour (2026-11-10, le jour même)** : un premier essai se contentait de SIGNALER
l'absence (fichier passé tel quel à l'audit, `col_nb_pieces` restant `None`) — l'utilisateur a
jugé que ce n'était pas une bonne idée : toute la famille de fichiers canoniques doit partager
exactement la même structure. Remplacé par une vraie correction : `transforme_automatiquement`
appelle désormais `complete_colonnes_canonique_incomplet()`, qui INSÈRE réellement la colonne
"Nombre de pièces dans conditionnement" (en-tête + cellules vides, aucune donnée n'existe pour
ce champ dans ces fichiers — rien à inventer, juste la structure), à la bonne position (juste
après "Poids à l'unité de référence", repérée par texte d'en-tête, pas par position fixe)
— via `ws.insert_cols`, qui décale nativement tout le contenu/style des colonnes suivantes.
Le fichier produit est désormais un VRAI fichier canonique complet, identique en structure à
tous les autres. `nb_lignes` n'est donc plus `None` pour ce cas (136 lignes de données pour
l'exemple "Produits laitiers", comptées sur la colonne Désignation) : `audit_pipeline.py`
l'affiche comme une transformation réelle ("reconnu comme format canonique, mais incomplet —
corrigé automatiquement avant l'audit : ..."), avec le fichier "formaté" téléchargeable comme
pour les autres familles transformées (REGAL/GRADA/a_formater). Validé en relisant le fichier
produit : la colonne apparaît à la bonne position, toutes les données suivantes (Fournisseur,
Conditionnement, Origine...) sont décalées d'une colonne sans aucune perte, et l'audit continue
de les localiser correctement (lecture par texte d'en-tête). Aucun changement de total de
non-régression sur les 7 fichiers `pret_pour_audit/` de référence (déjà complets, jamais
concernés par ce chemin de code) ; validé sur les 6 fichiers `Base IANOR AGAPE 16` de
`a_inspecter/`.

### 56. Cas "contenant seul sans poids" (œufs) affiné : poids par calibre + prix confirmé avec confiance

Suite directe de la règle n°55 (colonne "Nombre de pièces" désormais réellement disponible) :
l'utilisateur a demandé pourquoi la case "Nombre de pièces" restait vide pour les œufs
("plateau de 60") et pourquoi le Prix de référence suggéré ("Le Prix de référence... Deux
lectures possibles...") restait présenté comme une devinette à 50/50. Discussion menée avant
d'implémenter (demandé explicitement par l'utilisateur) :

1. **"Nombre de pièces" (déjà résolu par la règle n°55)** : le mécanisme (`resultat.nouveau_f`
   → `col_nb_pieces`) existait déjà dans le code (branche "contenant seul sans poids", ex:
   "plateau de 60") — il manquait juste la colonne réelle pour écrire dedans. Rien à changer
   ici, confirmé par un test de bout en bout (colonne "Nombre de pièces" remplie à 60).
2. **Prix de référence, direction confirmée plutôt qu'incertaine** : contrairement au cas
   générique de la règle n°47 (direction vraiment inconnue), ici l'Unité de commande D'ORIGINE
   (avant toute correction) disait déjà exactement la même chose que l'Unité de référence
   d'origine ("plateau de 60" des deux côtés, même prix) — la personne qui a rempli le fichier
   a donc confirmé elle-même, avec le même prix pour le même contenant décrit deux fois, que ce
   prix est bien celui du contenant ENTIER. Le message passe d'un "deux lectures possibles" à
   une suggestion confiante ("confirmé par l'Unité de commande d'origine..."), avec une couleur
   différente (bleu "changement confirmé" au lieu de rose "ratio suspect") — mais le prix de
   référence n'est **toujours jamais écrit automatiquement** (règle n°22), seule la formulation
   change.
3. **Poids à l'unité de référence, calibre d'œuf** : la désignation donne souvent un calibre en
   grammes sous forme de fourchette (ex: "53/63" = 53 à 63 g) plutôt qu'un poids unique.
   Nouvelle fonction `_poids_calibre_oeuf()`, strictement réservée aux désignations mentionnant
   "œuf"/"oeuf" (confirmé par l'utilisateur : ce format "N/M" n'apparaît QUE pour les œufs dans
   les fichiers vus jusqu'ici — ailleurs, "N/M" veut dire autre chose, ex: "BOITE 5/1") : retient
   la BORNE BASSE (53 g ici), le poids minimum garanti pour ce calibre — jamais une moyenne ni
   une estimation inventée.

Trouvé par l'utilisateur sur `Base IANOR AGAPE 16 Produits laitiers.xlsx`, ligne 104 ("œufs BIO
frais de poule 53/63 cat.A", "plateau de 60" des deux côtés, 26,28€ des deux côtés) — après
correction, Poids à l'unité de référence = 0,053 kg, Nombre de pièces = 60, Prix de référence
suggéré avec confiance = 26,28 ÷ 60 = 0,44€. Aucun changement de total de non-régression sur
les 7 fichiers de référence (aucun n'a ce motif "contenant seul sans poids").

**Révision (2026-11-10, le jour même) — points 2 et 3 remplacés, voir règle n°16** :
l'utilisatrice a relevé que le point 1 ("Nombre de pièces" rempli à 60) et l'ancienne
Unité de référence 'PC' (une seule pièce) du point 2 se contredisaient — la colonne F se
définit comme le nombre de pièces dans UNE unité de référence, ce qui suppose que l'unité de
référence soit le contenant (ici, le paquet/plateau), pas 'PC'. Aligné sur la convention déjà
en place pour les contenants à double imbrication (règle n°10, "PAQUET") : Unité de référence
→ 'PAQUET' au lieu de 'PC'. Conséquences directes :
- Plus de recalcul de prix par pièce ni de distinction confirmé/incertain (point 2 ci-dessus,
  retiré) : Prix de référence et Prix de commande décrivent maintenant le même niveau (le
  paquet/plateau), ils doivent simplement être égaux — sur la ligne 104, c'est déjà le cas
  (26,28€ des deux côtés), donc plus aucune suggestion de prix sur cette ligne précise.
- `_poids_calibre_oeuf()` (point 3 ci-dessus) supprimée : "Poids à l'unité de référence" ne se
  remplit que si Unité de référence = 'PC' (`format_cible.md`), qui n'est plus le cas ici,
  exactement comme pour 'PAQUET'/GOURDE POMME (qui la laisse vide aussi) — demandé
  explicitement par l'utilisatrice plutôt que de faire une exception à cette règle pour les
  œufs. Revalidé sur les 6 fichiers AGAPE et les 3 suites de non-régression (aucun changement
  de total).

### 57. Colonne insérée par la règle n°55 sans aucune mise en forme

L'utilisateur a relu un fichier AGAPE transformé et signalé que la colonne "Nombre de pièces
dans conditionnement", insérée par `complete_colonnes_canonique_incomplet()` (règle n°55), avait
une police/un fond ne correspondant pas au format canonique, et surtout aucune bordure — alors
que tout le reste du document en a. Cause : `ws.insert_cols()` décale bien le CONTENU et le
STYLE des colonnes suivantes (comme documenté règle n°55), mais la colonne vide qu'il crée à
l'emplacement d'insertion, elle, n'hérite d'aucun style — ni de celui d'une colonne voisine ni
d'un style par défaut cohérent avec le document. Ce manque n'avait pas été vérifié visuellement
lors de la validation de la règle n°55 (seuls le contenu et le décalage des autres colonnes
avaient été vérifiés).

Corrigé en copiant explicitement, ligne par ligne (en-tête inclus), le style (police, fond,
bordure, alignement, format de nombre) de la colonne juste à gauche ("Poids à l'unité de
référence", non touchée par l'insertion) vers la nouvelle colonne — confirmé identique au
modèle de référence (`2026 09 22 Base article groupement 1.xlsx`, qui a déjà cette colonne) :
même police/fond/bordure que "Poids..." sur chaque ligne, en-tête comme données.

**Exception trouvée en validant sur les 6 fichiers AGAPE réels** : sur ces fichiers précis, la
colonne "Poids de la PC (si Unité de référence = PC)" a elle-même perdu sa bordure sur TOUTES
les lignes de données — un défaut déjà présent dans le fichier source (visible en comparant
avec les colonnes autour, qui ont toutes une bordure fine complète), pas introduit par cet
outil. Copier aveuglément son style aurait donc reproduit ce défaut sur la colonne neuve, au
lieu de l'habillage cohérent avec le reste du document que l'utilisateur demandait. Repli
ajouté : si la bordure de la colonne modèle est entièrement absente sur une ligne donnée, la
bordure est reprise sur la colonne encore à gauche ("Unité de référence"), qui l'a de façon
fiable sur ce fichier.

Validé sur les 6 fichiers `a_inspecter/Base IANOR AGAPE 16 ...` (toujours le même nombre de
lignes qu'avant ce correctif — aucune régression de contenu) : la colonne insérée a désormais
une bordure fine complète sur toutes les lignes de données, et la même police rouge grasse +
fond que les colonnes voisines sur l'en-tête. Aucun changement de total de non-régression sur
les 7 fichiers de référence (chemin de code non concerné, déjà complets).

### 59. Casse exacte de deux mots acceptés par la base ("Poche"/"Unité"), jamais vérifiée lettre par lettre

En préparant la transformation d'une nouvelle famille de fichiers bruts (13 fichiers "BPU DQE"
pour l'intégration Webgerest CD45), l'utilisatrice a fourni une capture d'écran de la liste
officielle complète des unités acceptées par la base (feuille "Unités" du fichier de référence
métier, déjà citée dans plusieurs règles ci-dessus mais jamais confrontée lettre par lettre à
ce qu'écrit `CONTENANT_ABREGE`). Comparaison faite le 2026-11-12 : presque tout est bien en
MAJUSCULES dans le code (confirmé correct, y compris "BOITE" sans accent), mais deux mots
étaient faux :
- "Poche" (seule la 1ère lettre en majuscule) — le code écrivait "POCHE".
- "Unité" (seule la 1ère lettre en majuscule, avec l'accent) — le code écrivait "UNITÉ" (utilisé
  pour "brique"/"tube"/"bombe", les contenants remplacés par cet équivalent officiel).

Corrigé dans `audit_general.py` (`CONTENANT_ABREGE`) et `audit_general_commentaires.py`
(`CONTENANT_ABREGE` et `EQUIVALENTS_OFFICIELS_BASE`). Un 3e cas examiné mais PAS corrigé :
"BIDON" — la liste officielle affiche "BIDON 10 L", mais l'utilisatrice a confirmé que les
suffixes de taille/format listés avec certains mots (ex: aussi "BOITE 3/1", "BOITE 4/1") sont
censés rester dans le Conditionnement, pas être recopiés dans l'Unité de commande — le code
écrivait déjà "BIDON" tout court, donc rien à changer ici. **Exception confirmée par
l'utilisatrice** : la règle n°34 ("BOITE 5/1"/"BOITE 3/1"/"BOITE 4/4", `reconsidere_format_boite`)
reste inchangée malgré cette clarification générale — ces formats de boîte de conserve sont
traités comme des codes à part entière acceptés par la base, pas comme "BOITE" + une taille à
retirer, décision déjà validée avant et reconfirmée explicitement ici.

Validé : les 2 suites de non-régression concernées (`audit_general`/`audit_commentaires` —
`CONTENANT_ABREGE` n'intervient pas dans le prétraitement) passent sans changement de total (la
casse de ces deux mots ne change aucune décision de couleur/colonne, seulement le texte final
écrit).

### 60. Taille des bulles de commentaire Excel, jusque-là fixe et trop petite pour le texte

Demandé par l'utilisatrice le 2026-11-13, pour la personne du métier qui relit les fichiers
audités : openpyxl pose une taille de bulle FIXE (79 × 144 points) pour tout commentaire créé
avec `Comment(...)`, quel que soit le texte — beaucoup trop petit dès qu'un commentaire dépasse
une ou deux courtes phrases, ce qui est fréquent ici (plusieurs règles peuvent accumuler
plusieurs messages sur la même cellule, séparés par une ligne vide). Résultat avant correction :
la personne devait agrandir la bulle à la main à chaque fois pour lire le texte en entier au
survol.

Corrigé en calculant la taille (largeur fixe 320 points, hauteur proportionnelle au nombre de
lignes estimées, 58 caractères par ligne à cette largeur) à chaque fois qu'un commentaire est
posé OU complété — centralisé dans une nouvelle fonction `_pose_commentaire()` (`audit_general.py`,
`audit_general_commentaires.py`, `pretraitement.py`), qui remplace tous les endroits qui
créaient/complétaient un commentaire à la main (dont `marque()`, le point d'entrée le plus
utilisé). `pretraitement_a_formater.py` réutilise `pt._pose_commentaire` au lieu d'une 4e copie.

Validé sur un fichier réel (`2026 09 22 Base article groupement 1.xlsx`) : 686 commentaires
posés par l'audit ont tous une largeur de 320 (au lieu de 144), et une hauteur qui grandit bien
avec le texte (79 pour les plus courts, jusqu'à 188 pour un commentaire de 687 caractères) — les
deux commentaires du MODÈLE lui-même (déjà présents dans le fichier source, en ligne 2
d'en-tête, jamais touchés par ce code) restent à la taille d'origine, comme attendu. Les 3
suites de non-régression passent sans changement de total (la taille de la bulle n'influence
aucune décision de couleur/colonne).

### 61. Conditionnement traité comme un diviseur/multiplicateur obligé du prix, même quand Unité de référence = Unité de commande (brutes) et prix déjà identiques

Demandé par l'utilisatrice le 2026-11-13, sur `MDC_IMPORT_MARCHE - Lots frais 2026 exel.xlsx` :
des lignes comme "Emincé épaule de porc - sachet 2kg" (BPF Lot 11-style, Unité de référence et
Unité de commande BRUTES valant toutes les deux "kg", Prix de référence = Prix de commande =
6,05€, Conditionnement "2kg") étaient signalées à tort — la colonne K (Prix de référence) ET la
colonne M (Prix de commande) recevaient chacune un message redondant ("deux lectures possibles")
proposant de diviser/multiplier le prix par le poids lu dans le Conditionnement, alors que
l'unité de référence et l'unité de commande sont déjà le même mot et que le prix est déjà
cohérent des deux côtés. Le "2kg" du Conditionnement ne fait ici que décrire le poids typique de
la pièce vendue au kilo, pas un contenant group dont il faudrait "déplier" le prix.

Règle demandée : quand Unité de référence et Unité de commande (telles qu'écrites dans le
fichier, avant toute normalisation/substitution) sont le même mot ET que Prix de référence =
Prix de commande, ne plus proposer de changement de prix basé sur le Conditionnement — seules
des suggestions d'unité plus précise (KG/L selon le Conditionnement, PIECE, ou PAQUET avec
Nombre de pièces à remplir) restent pertinentes, jamais un recalcul de prix.

Corrigé dans `_traite_ligne_etendue_nucleo` (`audit_general.py` et
`audit_general_commentaires.py`, même structure de code dans les deux) : juste après le calcul
de `k_change = diff_relative > TOLERANCE_RATIO`, ajout d'un garde-fou qui le remet à `False`
quand `abs(prix_ref - prix_cmd) < 0.005` ET que l'Unité de commande brute normalisée est égale à
l'Unité de référence brute normalisée. Ce seul changement éteint aussi, par ricochet, le message
redondant que posait `verifie_coherence_unite_prix_identiques` (règle du 2026-11-09 ci-dessus)
sur la même cellule, puisque son déclencheur (`resultat.nouveau_k is not None`) devient
naturellement `False`.

Validé sur les lignes réelles concernées de `MDC_IMPORT_MARCHE` : plus aucun commentaire sur K
ni sur M pour ces cas. Sur ~90 lignes de ce fichier où Unité de référence = Unité de commande
(brutes), seules 2 lignes avaient `diff_relative > TOLERANCE_RATIO` et étaient donc réellement
affectées par ce correctif (les autres étaient déjà dans la tolérance avant, donc invisibles).
`TOTAUX["MDC_IMPORT_MARCHE..."]` passe de `(193, 721)` à `(191, 704)` dans
`test_non_regression_audit_general.py`, `TOTAUX_CELLULES["MDC_IMPORT_MARCHE..."]` de `744` à
`727` dans `test_non_regression_audit_commentaires.py`. Les 6 autres fichiers de référence
restent strictement identiques (aucune ligne chez eux avec Unité de référence = Unité de
commande brutes ET prix déjà identiques ET hors tolérance). Les 3 suites de non-régression
passent ; Docker reconstruit, HTTP 200 vérifié.

### 62. Même contradiction sur un contenant nommé (pas une unité de poids), avec substitution automatique en plus du prix

Signalé par l'utilisatrice le même jour (2026-11-13), cas distinct de la règle n°61 ci-dessus
bien que de la même famille de symptôme : `POMONA EPISAVEUR - LOT 7`, ligne 60, "Caissettes
muffin x300" — Unité de référence = Unité de commande (brutes) = "Colis", Prix de référence =
Prix de commande = 24,89€, Conditionnement "Colis de 300 pièces". Ce cas passe par un chemin de
code différent de la règle n°61 : le moteur partagé (`first_scripts/first_attempt_v2_prototype.py`,
branche `PACKAGE_TYPES`, déjà documentée comme règle n°58 non résolue — voir plus haut, les 4
exemples de cette règle ont Unité de référence ≠ Unité de commande brutes et restent donc hors
de ce correctif) proposait `nouveau_d="PC"` + un nouveau prix (prix/300) + `nouveau_l` = l'unité
de référence brute, et la fonction existante `reconsidere_contenant_nombre_pieces` (qui se
déclenche dès que `nouveau_d=="PC"` et `nouveau_l` == unité de référence brute) renommait ensuite
L en "CARTON" via la substitution officielle CONTENANT_ABREGE (colis→CARTON, substitution déjà
établie ailleurs dans ce moteur — pas concernée par la règle mémoire "pas de substitution pour
Webgerest CD45", qui ne s'applique qu'à l'étape de transformation de cette famille-là, pas à la
logique propre d'`audit_general.py`).

Demande de l'utilisatrice : annuler entièrement la proposition de prix, ne RIEN renommer (ni D
ni L), et à la place poser uniquement une question sur D (Unité de référence) — "êtes-vous
sûr(e) ?" — en suggérant PAQUET (avec Nombre de pièces à remplir) si le Conditionnement révèle un
comptage de pièces.

Implémenté : nouvelle fonction `reconsidere_contenant_seul_deja_coherent(resultat, unite_ref,
unite_cmd, conditionnement, prix_ref, prix_cmd)` dans les deux moteurs, appelée en tout premier
parmi les fonctions `reconsidere_*`, juste après `motor.traite_ligne()` — avant
`reconsidere_prix_inexplique`, `reconsidere_recipient_de_1_unite`,
`reconsidere_ratio_un_contre_contenant` et `reconsidere_contenant_nombre_pieces`. Condition :
`resultat.nouveau_d == "PC"`, `resultat.nouveau_k is not None`, Unité de commande brute
normalisée == Unité de référence brute normalisée, et prix identiques (±0,005€). Action :
remet `nouveau_d`/`nouveau_k`/`couleur_k`/`commentaire_k` à `None`, et — point important trouvé
en déboguant — fixe explicitement `resultat.nouveau_l = unite_ref` (la valeur brute inchangée,
PAS `None`) : mettre `nouveau_l` à `None` ne suffisait pas, car cela laissait passer
`reconsidere_mot_litteral_non_reconnu` (garde-fou : `if resultat.nouveau_l is not None: return`),
une fonction indépendante qui renommait alors L en "CARTON" par son propre chemin, sans rapport
avec `reconsidere_contenant_nombre_pieces`. Fixer `nouveau_l` à la valeur brute inchangée bloque
ce garde-fou tout en n'écrivant visuellement aucun changement. Pose `couleur_d =
motor.COULEUR_A_VERIFIER` et un nouveau commentaire sur D expliquant : unité de référence et de
commande identiques, même prix, rien à corriger côté prix — mais le Conditionnement pourrait
justifier PAQUET + Nombre de pièces (compte extrait via `motor.extraire_nombre_pieces` sur le
Conditionnement, ou suggestion générique KG/L/PC si aucun compte n'est trouvé) ; demande
explicitement confirmation, rien n'est changé automatiquement.

Validé sur la ligne réelle (`POMONA EPISAVEUR - LOT 7`, ligne 60) : D reste "COLIS" (normalisation
majuscule déjà existante, sans rapport avec ce correctif) avec la nouvelle question en
commentaire ; L reste "COLIS" sans aucun commentaire ; K n'a plus aucun commentaire. Les 3 suites
de non-régression passent SANS AUCUN changement de total sur les 7 fichiers de référence (les 4
exemples de la règle n°58 dans MDC_IMPORT_MARCHE ont Unité de référence ≠ Unité de commande
brutes, donc ce correctif, volontairement étroit, ne les touche pas — la règle n°58 reste donc
non résolue). Docker reconstruit, HTTP 200 vérifié.

### 63. "Bib" (Bag-in-Box) non reconnu comme contenant, signalé à tort comme ne correspondant pas à l'emballage

Signalé par l'utilisatrice le 2026-11-13 sur `LOGIFRAIS - LOT 13`, ligne 3 : Conditionnement
"Bib 10kg", Unité de commande "Bib" (littéral) — l'audit disait "l'unité de commande ne semble
pas correspondre à l'emballage", alors que "Bib" est bel et bien écrit dans le Conditionnement.
Cause : "bib" était simplement absent de toutes les listes de mots de contenant reconnus
(`MOTS_CONTENANT`, `_MOTS_CONTENANT_CANONIQUES`, `mots_types` dans
`verifie_unite_commande_etendue`, les deux moteurs). Corrigé en l'ajoutant à ces listes, SANS
l'ajouter à `CONTENANT_ABREGE` — "Bib" reste donc écrit tel quel, jamais substitué
automatiquement (cohérent avec la règle mémoire "Webgerest CD45 sans substitution" : la
décision d'un éventuel équivalent officiel est différée, pas prise ici). Validé : plus aucun
commentaire sur cette ligne. Les 3 suites de non-régression passent sans changement de total.

### 64. "Catégorie légume/fruit → SAC par défaut" appliquée à tort à un liquide embouteillé

Signalé le même jour sur `LOGIFRAIS - LOT 13`, ligne 8 : "Jus de pommes bio 1L", Lot "JUS DE
FRUIT", Conditionnement "x6bt" (déjà résolu en "CARTON" par le prétraitement) — `applique_defaut_
legume` (règle du 2026-11-10 : quand rien n'explique le prix pour un produit "légume/fruit",
deviner "SAC" par défaut) s'est déclenchée uniquement parce que le nom du Lot contient le mot
"fruit", sans rapport avec le fait que ce soit une vraie denrée en vrac — un jus de fruit en
bouteille n'a aucune raison d'être dans un "SAC". Corrigé en ajoutant un paramètre `unite_ref` à
cette fonction (les deux moteurs) et en l'excluant totalement quand l'unité de référence est
'L'/'litre' (les liquides ne sont jamais vendus "au sac"). Validé sur la ligne réelle : plus de
proposition "SAC". Les 3 suites de non-régression passent sans changement de total (aucune ligne
des 7 fichiers de référence n'est une catégorie légume/fruit en L).

### 65. Messages D/K/L/M génériques qui jettent l'explication déjà écrite par la règle d'origine

Trouvé en creusant les lignes 5-6/12-18 de `LOGIFRAIS - LOT 13` (`audit_general_commentaires.py`
seulement — `audit_general.py` ne fait pas cette erreur, il réutilise déjà `resultat.commentaire_
*` partout) : quatre blocs de la boucle d'audit principale (D, le "if k_differe" de K, L, M)
reconstruisaient leur propre texte générique ("D'après la comparaison des prix...", "ne semble
pas correspondre à l'emballage...") au lieu de reprendre `resultat.commentaire_d/k/l/m`, déjà
préparé par la règle qui a posé le signalement et contenant l'explication précise (le calcul
exact, le Conditionnement en cause, une question de vérification ciblée...). Ce même bug avait
déjà été identifié et corrigé une fois pour K (2026-11-10, voir le commentaire resté dans le
code à l'endroit du `elif`), mais seulement sur UNE des deux branches qui gèrent K, jamais sur
D/L/M. Conséquence concrète : la question de vérification posée par la nouvelle règle n°68
ci-dessous (ligne 5-6, "Pot ind x24pc") disparaissait complètement, remplacée par "L'unité de
commande ('POT') ne semble pas correspondre à l'emballage — à vérifier à la main", qui ne dit
rien du ratio pourtant confirmé.

Corrigé en supprimant la reconstruction de texte dans les 4 blocs et en réutilisant directement
`resultat.couleur_d/k/l/m` + `resultat.commentaire_d/k/l/m` — sûr car `traite_ligne_etendue()`
garantit déjà, via sa boucle de garde-fou finale, qu'un commentaire minimal existe dès qu'une
couleur est posée (donc jamais de commentaire vide affiché). Validé : les lignes 12-18
expliquent maintenant explicitement le calcul par le Conditionnement (voir règle n°66 ci-dessous
pour le contenu exact), la ligne 5-6 affiche la vraie question de vérification. Les 3 suites de
non-régression passent SANS AUCUN changement de total sur les 7 fichiers de référence (le
contenu du texte change, jamais la couleur posée sur la cellule ni le fait qu'un commentaire
existe).

### 66. Comptage × poids d'un conditionnement jamais multiplié quand l'ordre ou le format est inhabituel

Quatre formats de Conditionnement, tous réels (`LOGIFRAIS - LOT 13`, lignes 30/40/45/46/52),
n'étaient reconnus par AUCUNE fonction d'extraction de quantité, laissant le prix signalé à tort
comme "inexpliqué" alors que le calcul colle exactement :
- "Carton x6Bt"/"Colis x6Bt" (compte collé au "x", sans poids dans le Conditionnement lui-même
  — voir aussi la règle n°67 pour le poids pris dans la Désignation).
- "Barquette 25x130gr env" : la quantité (25×130g = 3,25kg) n'était jamais multipliée — seul le
  poids d'UNE pièce (130g) était trouvé par la recherche en texte libre, et le "env" final
  cassait de toute façon les motifs stricts ancrés en fin de chaîne (`RE_CONTENANT_PUIS_MULT`
  attend `$` juste après l'unité).
- "Barquette 10x140/150gr env" : même problème, plus une fourchette de poids ("140/150") que
  rien ne savait découper.
- "POT de 500 g x 5" (compte APRÈS le poids, pas avant) : aucun motif ne gère cet ordre pour un
  calcul de quantité TOTALE (seul `RE_CONTENANT_POIDS_PUIS_X`, utilisé ailleurs pour le poids
  PAR PIÈCE quand l'unité de référence est déjà "PC", existait dans cet ordre).

Corrigé en ajoutant deux nouvelles regex de recherche libre (pas ancrées en `$`, donc un "env"
final ne casse plus rien) à `_cherche_candidats_quantite_libre` (les deux moteurs) :
`RE_MULTIPLICATEUR_CONTENANT_X_LIBRE` ("CONTENANT Nx POIDS[/POIDS2]UNITÉ") et son symétrique
`..._INVERSE` ("CONTENANT (de)? POIDS[/POIDS2]UNITÉ x N"). Une fourchette ("140/150") ajoute LES
DEUX bornes comme candidats séparés (10×140g=1,4kg ET 10×150g=1,5kg), plutôt que de deviner une
moyenne — le reste du code (déjà écrit pour essayer plusieurs candidats) teste chacune contre le
ratio observé et retient celle qui colle, sans qu'aucune tolérance n'ait besoin d'être élargie
(la borne haute de "140/150gr" colle à 0,02% du ratio réel de la ligne 46).

Validé sur les 4 lignes réelles : plus aucun signalement de prix inexpliqué, dans les deux
moteurs. Les 3 suites de non-régression passent sans changement de total sur les 7 fichiers de
référence (aucun d'eux n'a de Conditionnement dans ces formats précis).

### 67. Comptage du Conditionnement jamais confronté au poids/volume unitaire donné par la Désignation

Deux cas réels distincts, mais la même cause : le Conditionnement donne un NOMBRE d'unités sans
aucun poids/volume, et c'est la Désignation (article ou fournisseur) qui précise le poids/volume
d'UNE unité — jamais rapprochés l'un de l'autre avant ce correctif.
- `LOGIFRAIS - LOT 13`, ligne 7 : "Carton 6 bouteilles" (6 pièces, aucun poids) + désignation
  "Jus de poires HVE 1L" (1L par bouteille) → 6 × 1L = 6, exactement le ratio Prix commande ÷
  Prix référence observé (18€ ÷ 3€). Avant ce correctif, `reconsidere_prix_inexplique`
  concluait directement "L'unité de référence devrait peut-être être 'PC' plutôt que 'L'" sans
  avoir cherché le poids par pièce dans la Désignation — une fausse piste, alors que 'L' était
  déjà la bonne lecture.
- Lignes 8/30/40 : Conditionnement en compte nu ("x6bt", "Carton x6Bt", "Colis x6Bt" — voir la
  nouvelle regex `RE_MULTIPLICATEUR_BARE`, un mot de contenant optionnel + "x" + N + un code
  abrégé quelconque jamais utilisé) combiné à "... 1L"/"... 750mL" dans la Désignation : 6×1L=6
  ou 6×0,75L=4,5, collant exactement aux ratios observés (lignes 8, 40 et 30 respectivement).

Corrigé à deux endroits (les deux moteurs) : (1) dans la branche `RE_CONTENANT_PIECES_SEULEMENT`
de `reconsidere_prix_inexplique`, le nombre de pièces du Conditionnement est maintenant multiplié
par le poids/volume unitaire trouvé dans la Désignation AVANT de conclure que l'unité de
référence devrait changer — si ça colle, rien n'est signalé du tout ; (2) un nouveau bloc,
juste après le calcul du ratio, essaie `RE_MULTIPLICATEUR_BARE` (Conditionnement) × le
poids/volume unitaire (Désignation) en premier recours, avant toute autre recherche.

Validé sur les 4 lignes réelles : ligne 7 ne signale plus rien (D reste 'L') ; lignes 8/30/40 ne
signalent plus rien non plus. Les 3 suites de non-régression passent sans changement de total.

### 68. "PC"/"unité" avec un comptage abrégé non reconnu ('xNpc') : conversion KG proposée sans aucune base

Signalé le 2026-11-13 sur `LOGIFRAIS - LOT 13`, lignes 5-6 : Unité de référence "PC" (alias
interne "unité"), Conditionnement "Pot ind x24pc", poids par pièce déjà renseigné (0,11 kg,
extrait de la Désignation par le prétraitement). Le ratio Prix commande ÷ Prix référence
(21,97€ ÷ 0,92€ = 23,88) est à moins de 0,5% de 24 — exactement le compte du Conditionnement —
mais AUCUNE règle nulle part ne reconnaissait ce format abrégé ("x24pc", sans espace, "pc" pas
"pièces") comme un comptage de pièces : la branche `'unite'/'piece'` du moteur partagé
(`ALIAS_UNITE_REF`) ne connaît que la conversion en KG via le poids déjà rempli en E, et
proposait donc de changer l'unité de référence en 'KG' et de recalculer un prix de référence —
sans aucune base textuelle pour ce choix, l'utilisatrice l'a confirmé ("não tem nada que te
permita dizer isso").

Corrigé en ajoutant, juste avant l'appel à `ALIAS_UNITE_REF`/`motor.traite_ligne`, une
vérification avec la nouvelle regex `RE_MULTIPLICATEUR_BARE` (voir règle n°67) : si elle trouve
un compte N et que le ratio colle à N (tolérance standard), on NE propose ni KG ni aucun
renommage automatique — l'unité de référence reste 'PC', et on pose une question de
vérification sur l'unité de commande ("'POT' désigne-t-il bien ce groupe de 24, ou une seule
unité ?"), sans deviner de réponse (même esprit que la règle n°62 : le prix est cohérent, c'est
le NOM du contenant qui reste à vérifier par une personne).

Validé sur les 2 lignes réelles (5 et 6, mêmes Conditionnement/ratio) : D reste 'PC', K n'a plus
de suggestion de prix, L porte la question de vérification — visible seulement grâce à la
règle n°65 ci-dessus (sans elle, le message restait caché derrière le texte générique). Les 3
suites de non-régression passent sans changement de total (aucune ligne des 7 fichiers de
référence n'a ce format de Conditionnement). Les 13 fichiers réels Webgerest CD45 ont été
repassés en entier dans le pipeline complet (prétraitement + audit) après ces 6 règles
(n°63-68) : aucune erreur, totaux de cellules marquées cohérents (`webgerest_cd45_commentado/`).

### 69. La taille de bulle (règle n°60) ne se voyait pas dans Excel desktop, et se perdait dès que le fichier était rouvert

Signalé par l'utilisatrice le 2026-11-18 : la règle n°60 (taille de bulle adaptée au texte)
n'avait aucun effet visible dans Excel desktop sur le fichier réel téléchargé depuis Streamlit,
alors qu'elle fonctionnait en test direct. Deux causes distinctes, trouvées en inspectant le
XML du `.xlsx` généré :

1. openpyxl n'écrit la taille voulue QUE dans le style VML (`width:...px;height:...px`), lu par
   LibreOffice et Excel Online — mais pas par Excel desktop, qui se base sur l'élément
   `<x:Anchor>` du VML pour la taille réelle de la bulle. openpyxl n'écrit JAMAIS cet élément
   (vérifié dans son code source, `openpyxl.comments.shape_writer._shape_factory`) : sans lui,
   Excel desktop retombe sur une taille par défaut quelle que soit la taille demandée.
2. openpyxl ne conserve PAS `comment.width`/`comment.height` quand il RELIT un fichier déjà
   sauvegardé (vérifié directement : une bulle sauvegardée à 320×150 revient à 144×79, les
   valeurs par défaut, dès le premier rechargement) — or le pipeline réel sauvegarde deux fois
   de suite (prétraitement, puis audit qui rouvre ce même fichier) : toute bulle posée par le
   prétraitement perd donc sa taille avant même que le code de l'audit ne s'exécute, que la
   cellule soit retouchée par l'audit ou non.

Corrigé dans un nouveau module `notes_excel.py` : `recalcule_toutes_les_notes()` recalcule la
taille de TOUTES les bulles du classeur juste avant chaque sauvegarde finale (pas seulement
celles que le script courant vient de modifier — répare la cause 2) ; `corrige_ancrage_apres_
sauvegarde()` relit le `.xlsx` déjà sauvegardé et injecte un `<x:Anchor>` calculé pour chaque
bulle (répare la cause 1), avec la même formule (largeur de colonne/hauteur de ligne PAR DÉFAUT
d'Excel, en pixels) que la bibliothèque XlsxWriter utilise pour ses propres bulles de
commentaire — approximatif si le fichier a des largeurs de colonne personnalisées (non prises
en compte, pour rester simple), mais largement suffisant pour que le texte ne soit plus coupé.
Branché aux 7 points de sauvegarde finale réels du pipeline : `pretraitement.py`
(`ecrit_classeur_canonique`), `pretraitement_auto.py` (complétion de colonne), `pretraitement_
a_formater.py` (commentaire Local), `audit_pipeline.py` (`calcule_resultats`, utilisé par
Streamlit), `audit_commentaires_worker.py` (sous-processus utilisé par Streamlit pour l'autre
moteur), et les deux `main()` CLI de `audit_general.py`/`audit_general_commentaires.py`.

Validé bout en bout avec de vrais fichiers, en passant par le même chemin de code que
Streamlit (`audit_pipeline.calcule_resultats`/`calcule_resultats_commentaires`) : sur `2026 09
22 Base article groupement 1.xlsx`, 686 bulles (moteur général) et 676 bulles (moteur
commentaires) ont toutes un `<x:Anchor>` cohérent avec leur taille, et le fichier se rouvre
sans erreur dans openpyxl. Sur un fichier Episaveurs réel (`a_formater/`) et un fichier
Webgerest CD45 réel (download "formaté" seul, avant tout audit), les bulles posées par le
prétraitement (Unité/Origine/Local) ont également leur `<x:Anchor>`. Les 13 fichiers réels
Webgerest CD45 ont été repassés en entier dans les deux moteurs sans erreur. Les 3 suites de
non-régression passent sans changement de total (la taille/l'ancrage de la bulle n'influence
aucune décision de couleur/colonne).

### 70. Préfixe "[Fournisseur N]" dans chaque commentaire, redondant avec la position de la cellule dans le fichier

Demandé par l'utilisatrice le 2026-11-18 : `marque()` préfixait systématiquement le texte du
commentaire avec `[Fournisseur N]` (le nom du bloc Fournisseur concerné) — inutile, puisque la
cellule commentée est déjà, par construction, dans les colonnes du bloc Fournisseur en
question : la personne qui relit le fichier voit déjà de quelles données il s'agit sans ce
rappel. Corrigé en retirant ce préfixe dans `marque()` (`audit_general.py`,
`audit_general_commentaires.py`) ; le paramètre `fournisseur_nom` reste accepté (pour ne pas
devoir changer tous les appels existants) mais n'est plus utilisé dans le texte. Validé sur un
fichier réel (`2026 09 22 Base article groupement 1.xlsx`) : plus aucun commentaire ne contient
"[Fournisseur". Les 3 suites de non-régression passent sans changement de total.

### 71. Police des commentaires fixée (Calibri, 8 puis 9 pt) et bulle recalculée en conséquence, hauteur proportionnelle au texte

Demandé par l'utilisatrice le 2026-11-18, après la règle n°69 : plutôt que de dépendre du
réglage "police des commentaires" de l'Excel de qui ouvre le fichier (variable d'un poste à
l'autre — important puisqu'elle teste en parallèle sur un PC Windows), fixer la police à
Calibri pour tout le monde, et recalculer la taille de bulle pour cette police (plus compacte
qu'avec la police par défaut, plus grande, utilisée jusque-là). openpyxl n'offre aucune API
pour écrire la police d'un commentaire (`Comment` n'écrit jamais de run enrichi `<r><rPr>` dans
`xl/comments/*.xml`, seulement un `<t>` nu) : ajouté à `notes_excel.py`
(`_applique_police_comments_xml()`, appelé par `corrige_ancrage_apres_sauvegarde()`), qui
enveloppe le texte de chaque commentaire déjà sauvegardé dans un run avec `rFont="Calibri"`/
`sz` fixé.

Taille de bulle recalculée en conséquence dans `notes_excel.dimensions_commentaire()` (nouvelle
fonction centralisée, dont délèguent maintenant les 3 `_dimensions_commentaire()` locaux de
`pretraitement.py`, `audit_general.py`, `audit_general_commentaires.py` — plus de triple
duplication des constantes de taille). Calibration basée sur un point réel : l'utilisatrice a
confirmé que l'ANCIENNE bulle (320 px, 58 caractères/ligne, règle n°60) s'affichait en Calibri
11 → ~320/58 ≈ 5,52 px/caractère à 11 pt (PAS la largeur du chiffre XlsxWriter, ~7px à 11pt :
plus large que la moyenne des lettres d'un texte normal). Essayé d'abord à 8 pt (~4,01
px/caractère) le même jour, mais jugé trop petit à l'usage une fois testé dans Excel : repassé
à 9 pt (~4,52 px/caractère) toujours le 2026-11-18. Proportion de la bulle ajustée à la demande
explicite de l'utilisatrice : plus étroite et plus haute que l'originale, largeur FIXE (200 px,
44 caractères/ligne à 9 pt) — seule la hauteur varie selon la longueur du texte (75→84 de base,
16→18 px par ligne de texte estimée, à 8→9 pt). Validé sur un fichier réel (686 commentaires) :
hauteur variant de 84 px (commentaire de 35 caractères) à 396 px (commentaire de 902
caractères), en passant par 12 paliers intermédiaires — bien proportionnelle, pas une taille
unique. Ces constantes restent faciles à réajuster si une nouvelle vérification visuelle dans
Excel (Windows) en montre le besoin.

Validé bout en bout avec un fichier réel (`2026 09 22 Base article groupement 1.xlsx`), par le
même chemin de code que Streamlit : 686 commentaires ont tous `rFont="Calibri"`/`sz="9"` dans
`xl/comments/comment1.xml` ET `<x:Anchor>` dans la VML, le fichier se rouvre sans erreur dans
openpyxl. Les 13 fichiers réels Webgerest CD45 passent sans erreur dans les deux moteurs. Les 3
suites de non-régression passent sans changement de total (aucune de ces tests n'appelle le
chemin de sauvegarde finale où `notes_excel` intervient — la police/taille de bulle n'influence
de toute façon aucune décision de couleur/colonne).

### 72. Bulle de commentaire encore trop haute une fois testée dans Excel (règle n°71) : calibration théorique remplacée par un retour direct

Signalé par l'utilisatrice le 2026-11-18 (même jour que la règle n°71), après test réel dans
Excel sur PC Windows : la hauteur de bulle était "au moins le double" de ce qu'il faudrait,
partout — exemple vérifié sur `BPF - LOT 5 - BPU DQE - BEURRE OVOPRODUIT FROMAGE.xlsx`, ligne
11, commentaire de 337 caractères ("Le conditionnement ('6x1L')...") : bulle à 162 px de haut
alors qu'il en fallait environ la moitié. La mise à l'échelle théorique de la règle n°71 (à
partir du point de calibration 320 px/58 caractères à 11 pt) s'est donc avérée insuffisante une
fois réellement affichée dans Excel desktop — contrairement à la taille de bulle elle-même
(largeur/`<x:Anchor>`, règle n°69), qui elle était correcte, seule la hauteur par ligne
estimée était trop généreuse.

Plutôt que de retenter une nouvelle mise à l'échelle théorique (qui a déjà raté deux fois : 8pt
puis 9pt), les constantes de hauteur ont été recalées directement sur ce retour chiffré (grosso
modo divisées par 2) : `_HAUTEUR_BASE_PX` 84→50, `_HAUTEUR_PAR_LIGNE_PX`/`_HAUTEUR_SURCHARGE_PX`
18→7. Largeur réduite à 150 px (demande explicite, supplémentaire à la correction de hauteur) ;
caractères/ligne recalculés pour la même largeur de caractère qu'avant (33, pour 150 px à ~4,5
px/caractère — cette partie n'avait pas été signalée comme fausse, seule la hauteur l'était).

Vérifié sur les 3 exemples réels déjà connus (règle n°71) : 337 caractères passe de 162 à 84 px
(÷1,93), 902 caractères passe de 396 à 203 px (÷1,95), 35 caractères passe de 84 à 50 px (÷1,68,
plus proche du plancher) — cohérent avec le "au moins le double" rapporté. Les 3 suites de
non-régression passent sans changement de total. Docker reconstruit, HTTP 200 vérifié. **Encore
à confirmer visuellement par l'utilisatrice dans Excel (Windows)** — ces constantes restent
faciles à ajuster une nouvelle fois si besoin.

### 73. `<x:Anchor>` (règle n°69) toujours calculé avec des largeurs de colonnes PAR DÉFAUT, fausses pour la plupart des colonnes réelles

Signalé par l'utilisatrice le 2026-11-18 (même jour que les règles n°71-72), après un nouveau
test dans Excel (Windows) : plusieurs colonnes importantes (D, E, J, K, M, R — K et M étant les
colonnes de PRIX) n'avaient apparemment aucun changement de taille de bulle, et le texte des
commentaires n'y apparaissait pas en entier ; à l'inverse, en colonne H, une bulle de
commentaire court apparaissait anormalement LARGE. Contrairement à ce qu'affirmait (à tort) la
règle n°72, l'ancrage `<x:Anchor>` n'était PAS correct dans tous les cas : il utilisait des
largeurs de colonne/hauteurs de ligne PAR DÉFAUT uniformes (64 px / 8.43 caractères, 20 px / 15
pt) pour calculer combien de colonnes/lignes l'ancre devait couvrir — alors que les vraies
colonnes d'un fichier canonique varient énormément (vérifié sur `BPF - LOT 5` : H fait ~31.8
caractères de large, presque 4× le défaut, quand D/E/J/K/L/M/R vont de ~11.8 à ~15.3
caractères). Pour H (bien plus large que supposé), l'ancre calculait qu'il fallait s'étendre
sur PLUSIEURS colonnes pour couvrir 150 px, alors qu'une seule suffisait en réalité — d'où une
bulle bien plus large que prévu. Pour les autres colonnes (plus étroites que H mais toujours
différentes du défaut), le nombre de colonnes réellement couvertes était simplement faux dans
l'autre sens, d'où l'impression d'absence de changement et de texte tronqué.

Corrigé en lisant les largeurs/hauteurs RÉELLES du classeur au lieu de valeurs par défaut :
`recalcule_toutes_les_notes()` (seul endroit qui a encore accès à l'objet `Workbook` avant sa
sauvegarde finale) calcule désormais, par feuille, la largeur réelle de chaque colonne
commentée (`ws.column_dimensions`, sinon la largeur par défaut de la feuille, sinon le défaut
Excel — même formule que XlsxWriter) et la hauteur réelle de chaque ligne commentée, et les
renvoie à l'appelant. `corrige_ancrage_apres_sauvegarde()` reçoit maintenant ce résultat en 2e
paramètre et l'utilise pour chaque bulle — en identifiant d'abord à quelle FEUILLE appartient
chaque `xl/drawings/*.vml` (nouvelle fonction `_vml_par_feuille()`, qui suit la chaîne de
relations OOXML `workbook.xml` → `workbook.xml.rels` → `sheetN.xml` → `sheetN.xml.rels`, le
seul moyen fiable — la numérotation des fichiers ne correspond pas forcément à l'ordre des
feuilles si certaines n'ont pas de commentaire). Les 7 points d'appel du pipeline mis à jour
pour transmettre ce résultat.

Validé sur `BPF - LOT 5` : les ancres de D/H/J/K/L/M/R couvrent maintenant un nombre de
colonnes différent et cohérent avec leur vraie largeur (H reste sur une seule colonne, les
autres s'étendent de 1 à 2 colonnes selon leur largeur réelle — plus jamais la même valeur
uniforme pour toutes). Les 13 fichiers réels Webgerest CD45 et les 7 fichiers de
`pret_pour_audit/` repassent sans erreur dans les deux moteurs (fichiers audités re-ouverts
sans erreur dans openpyxl). Les 3 suites de non-régression passent sans changement de total.
Docker reconstruit, import vérifié à l'intérieur du conteneur, HTTP 200 vérifié. **Encore à
confirmer visuellement par l'utilisatrice dans Excel (Windows), notamment sur les colonnes
D/E/J/K/M/R qu'elle avait signalées.**

### 74. Règle n°73 a exposé un manque de hauteur déjà présent depuis la règle n°72 (masqué jusque-là par la largeur par défaut, trop généreuse)

Signalé par l'utilisatrice le 2026-11-18 (même jour) : après la règle n°73, "nenhum comentario
mais longo aparece inteiro" — pire qu'avant, alors que la règle n°73 ne touchait QUE l'ancrage
horizontal (largeur/colonnes), pas la hauteur. Elle a remis en question l'approche ("porque
voce esta usando a largura da coluna para decidir a largura do comentario?"), confirmée par
l'assistant comme la seule façon pour `<x:Anchor>` d'exprimer une largeur en pixels (il ne
prend que des cellules de début/fin + décalages, pas une largeur directe — voir règle n°69).

En creusant : la largeur EST correcte après la règle n°73 (vérifié : la colonne H, par exemple,
tient maintenant exactement dans ses 150 px voulus, dans une seule colonne). Le vrai problème
était la HAUTEUR par ligne (règle n°72 : 7 px/ligne) — beaucoup trop petite pour une ligne de
texte à 9 pt, qui a besoin d'au moins ~12-14 px. Avant la règle n°73, la largeur par défaut
(64 px, bien en dessous de la plupart des vraies colonnes) faisait que l'ancre s'étendait sur
PLUS de colonnes que nécessaire pour couvrir 150 px — rendant la bulle accidentellement plus
grande que prévu dans les deux sens (largeur ET, par ricochet visuel, l'impression de hauteur
suffisante). Une fois la largeur corrigée (plus précise, donc moins généreuse), le manque de
hauteur — déjà présent, mais caché — est devenu visible partout.

Revu sur une base physique plutôt que sur un nouveau découpage par 2 : `_HAUTEUR_PAR_LIGNE_PX`
7→13 (≈ 9 pt × 1,2 d'interligne usuel × 96/72 pour convertir en pixels ≈ 14, et proche aussi de
la mise à l'échelle de la règle n°71 depuis le point de calibration à 11 pt, 14×9/11≈11,45 — 13
est à mi-chemin des deux). `_HAUTEUR_BASE_PX`/`_HAUTEUR_SURCHARGE_PX` 50/7→60/13 dans la même
proportion. Largeur (150 px) inchangée. **1ère tentative sur cette nouvelle base physique, pas
encore confirmée visuellement** — contrairement aux deux essais précédents (règles n°71-72),
basés sur un seul retour qualitatif ("trop petit"/"le double"), celui-ci part d'un calcul de
hauteur de ligne réel, pour éviter un 3e aller-retour.

Les 3 suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200
vérifié.

### 75. Largeur de bulle augmentée de 25% (demande explicite, sans attendre de test de l'assistant)

Demandé par l'utilisatrice le 2026-11-18 (même jour), après la règle n°74 : augmenter la
largeur d'au moins 25%, en précisant qu'elle valide elle-même visuellement (pas besoin de
nouveau test détaillé de l'assistant avant publication). `_LARGEUR_BULLE_PX` 150→188 (+25,3%),
`_CARACTERES_PAR_LIGNE` recalculé dans la même proportion (33→41, même ~4,5 px/caractère à
9 pt). Hauteur (règle n°74) inchangée.

Les 3 suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200
vérifié.

### 76. Largeur encore trop étroite après la règle n°75 : +25% supplémentaire ; hauteur +10%

Signalé par l'utilisatrice le 2026-11-18 (même jour), toujours trop étroit après la règle n°75
: nouvelle augmentation de 25% (`_LARGEUR_BULLE_PX` 188→235), `_CARACTERES_PAR_LIGNE` recalculé
dans la même proportion (41→51). Hauteur (règle n°74) augmentée de 10% en plus, également
demandé explicitement : `_HAUTEUR_BASE_PX` 60→66, `_HAUTEUR_PAR_LIGNE_PX`/
`_HAUTEUR_SURCHARGE_PX` 13→14.

Les 3 suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200
vérifié.

### 77. Estimation en caractères/ligne (règles n°71-76) remplacée par une mesure réelle de la largeur du texte (Pillow + police Carlito)

Signalé par l'utilisatrice le 2026-11-18 (même jour) : même après plusieurs réglages des
constantes (règles n°71-76), certaines bulles restaient trop grandes et d'autres trop petites,
sans qu'aucune valeur unique de "caractères par ligne" ne convienne à tous les commentaires.
Cause de fond : cette estimation supposait une largeur de caractère MOYENNE, alors qu'un
caractère large ('W') et un caractère étroit ('i') n'occupent pas du tout la même largeur à
l'écran — vérifié : à 9 pt, une chaîne de 'i' occupe environ 2,75 px/caractère quand la même
longueur en 'W' en occupe environ 10,67, un rapport de presque 4. Le texte réel des
commentaires n'a pas une composition de lettres constante d'un cas à l'autre, donc aucune
moyenne fixe ne peut convenir à tous.

Remplacé par une mesure RÉELLE de la largeur du texte avec Pillow (`PIL.ImageFont`), en
simulant le retour à la ligne mot par mot (comme le ferait Excel) plutôt que de diviser le
nombre de caractères par une constante. Police utilisée pour la mesure : **Carlito**
(`fonts-crosextra-carlito`), une police libre spécifiquement conçue pour être métriquement
identique à Calibri (mêmes largeurs de caractère) — fiable comme substitut puisque Calibri
elle-même n'est pas une police libre disponible sur le serveur. Hauteur de ligne également
mesurée sur la police (`font.getmetrics()`, ascent + descent) plutôt qu'estimée. Nouvelles
dépendances : `Pillow` (déjà listé dans `requirements.txt`, juste en dessous de la version max
compatible avec `streamlit` 1.39.0 : 10.4.0, pas 11+) et `fonts-crosextra-carlito` (ajouté à
`Dockerfile` et `packages.txt`, déjà disponible normalement via la dépendance LibreOffice mais
rendu explicite pour ne pas en dépendre implicitement).

`_CARACTERES_PAR_LIGNE` et `_HAUTEUR_PAR_LIGNE_PX` (les deux anciennes constantes basées sur
une moyenne) supprimés — la largeur/hauteur de bulle (`_LARGEUR_BULLE_PX`, `_MARGE_
HORIZONTALE_PX`, `_HAUTEUR_BASE_PX`, `_HAUTEUR_SURCHARGE_PX`) restent les seules constantes
ajustables, désormais indépendantes de la composition du texte.

Validé : rechargé dans un conteneur Docker reconstruit (vérifie que Pillow et Carlito sont bien
présents dans l'environnement de déploiement, pas seulement en local) — `notes_excel.
dimensions_commentaire()` fonctionne et renvoie des hauteurs variées et cohérentes sur un
fichier réel (`BPF - LOT 5`, 52 commentaires : de 66 px pour le plus court à 174 px pour le
plus long, 7 paliers intermédiaires, chacun basé sur la mesure réelle de SON texte). Les 13
fichiers Webgerest CD45 passent sans erreur dans les deux moteurs (y compris le moteur
"commentaires", qui tourne dans un SOUS-PROCESSUS séparé — la police s'y charge aussi
correctement). Les 3 suites de non-régression passent sans changement de total. Docker
reconstruit, HTTP 200 vérifié, chargement de la police confirmé à l'intérieur du conteneur.

### 78. Marge fixe (règle n°77) pesant disproportionnellement sur les commentaires courts/moyens

Signalé par l'utilisatrice le 2026-11-18 (même jour), après la règle n°77 : "tous couberam"
(plus de texte coupé), mais certaines bulles restaient visiblement plus grandes que le texte
ne le justifiait — colonne R (bulle à moitié vide), cellules M107/M108 (environ 1/3 vide),
ligne 163 colonne K (environ 1/3 en trop), alors qu'un long commentaire de la colonne H ne
débordait que peu. Exemple vérifié : `K163` (`BPF - LOT 5`), 4 lignes mesurées comme déjà
remplies à 93-99% de la largeur disponible (pas un problème de retour à la ligne) — donc la
cause n'était pas la largeur, mais la hauteur : `_HAUTEUR_SURCHARGE_PX` (14 px) était une marge
FIXE ajoutée à CHAQUE bulle quelle que soit sa longueur. Sur un commentaire à 1-2 lignes, 14 px
représente une grande partie de la hauteur totale ; sur un commentaire à 10+ lignes, une part
négligeable — exactement le gradient rapporté (R et le court commentaire de H les plus vides,
le long commentaire de H presque pas affecté).

Corrigé en supprimant cette marge fixe (`_HAUTEUR_SURCHARGE_PX` 14→0) et en réduisant un peu la
hauteur de ligne mesurée elle-même (`_FACTEUR_HAUTEUR_LIGNE = 0.8125` appliqué à ascent+descent
— un peu généreuse, elle aussi, par rapport au retour direct). Plancher (`_HAUTEUR_BASE_PX`)
réduit de 66 à 26 px (juste au-dessus d'une seule ligne), pour la même raison que la règle
n°78 vise : un plancher trop haut pèse disproportionnellement sur les commentaires courts.

Vérifié sur l'exemple exact rapporté : `K163` passe de 78 à 52 px (-33%, exactement la
proportion signalée). `M107`/`M108` passent de 190/174 à 143/130 px (-25%, dans le même sens,
même si la règle n°77 n'avait pas listé ces chiffres précis — à confirmer si -25% suffit ou
s'il faut encore ajuster). Un commentaire court d'une ligne passe de 66 à 26 px. Les 3 suites
de non-régression passent sans changement de total. Docker reconstruit, HTTP 200 vérifié.
**Encore à confirmer visuellement — ces 3 constantes restent faciles à réajuster.**

### 79. Règle n°78 trop agressive : texte TRONQUÉ (dernière ligne coupée) sur plusieurs colonnes

Signalé par l'utilisatrice le 2026-11-18 (même jour), après vérification colonne par colonne :
"a maior parte melhorou", mais colonnes D/K/L (dernière ligne manquante, "comme si une ligne a
disparu"), H (bulles bleues : dernière ligne coupée en deux ; bulle rose : même problème que
D), J (même problème, avec en plus le haut des lettres de la ligne suivante qui dépasse) —
texte tronqué, PIRE que le léger surplus resté acceptable sur E ("tudo bem"), M (bulles violette
et roses "parfaites", le reste un peu grand) et R ("ficou maior, parecido com E").

Cause : la règle n°78 avait supprimé la marge de sécurité fixe en même temps que réduit la
hauteur de ligne mesurée elle-même (`_FACTEUR_HAUTEUR_LIGNE = 0.8125`) — trop agressif cumulé,
plusieurs bulles se sont retrouvées tout juste trop courtes pour leur dernier retour à la
ligne. Un texte tronqué étant pire qu'un peu d'espace en trop (toléré par l'utilisatrice sur
E/M/R), priorité donnée à ne plus jamais couper : `_FACTEUR_HAUTEUR_LIGNE` revenu à 1.0 (pleine
hauteur ascent+descent de la police, sans réduction), une marge de sécurité réintroduite mais
petite (`_HAUTEUR_SURCHARGE_PX` 0→6, loin des 14 px d'origine). `_HAUTEUR_BASE_PX` (26, visant
les commentaires très courts) inchangé — aucune troncature ne lui avait été attribuée.

Vérifié sur les mêmes exemples que la règle n°78 : `K163` 78→70 px (-10%, beaucoup plus
prudent que les -33% précédents, qui coupaient le texte), `M107`/`M108` 190/174→182/166 px
(-4%), un commentaire court d'une ligne 66→38 px. Les 3 suites de non-régression passent sans
changement de total. Docker reconstruit, HTTP 200 vérifié. **Encore à confirmer visuellement —
priorité donnée à l'absence de troncature plutôt qu'à la compacité maximale.**

### 80. Vraie cause de l'excès d'espace (E/M/R) : `<x:Anchor>` ignorait la largeur réelle des colonnes VOISINES (pas seulement la colonne du commentaire)

Signalé par l'utilisatrice le 2026-11-18 (même jour), après vérification détaillée colonne par
colonne avec un comptage précis des lignes : "les corrigées (D/H/J/K/L) sont parfaites, mais
les autres (E/M/R) sont devenues plus grandes dans TOUS les cas" — avec des proportions vides
très variables (E : moitié vide pour 2 lignes écrites ; M vert : 3-4 lignes vides sur 7 ; R :
autant de vide que de texte). Elle-même a suggéré la bonne piste : "plus les notes sont
larges, plus l'erreur d'espace est grande" — et cette largeur variait beaucoup d'une bulle à
l'autre alors que `_LARGEUR_BULLE_PX` est une CONSTANTE unique (235 px) censée être identique
partout.

Cause confirmée : la règle n°73 ne mémorisait la largeur RÉELLE d'une colonne que si elle-même
portait un commentaire (`colonnes.setdefault(cel.column, ...)`, construit en itérant les
cellules COMMENTÉES). Pour les colonnes voisines (sans commentaire) que l'ancre doit parfois
"traverser" pour couvrir ses 235 px, le calcul retombait sur la largeur par défaut d'Excel
(64 px) — très en dessous de la plupart des colonnes réelles. Résultat : le calcul avançait
trop vite à travers des colonnes supposées étroites, débordant plus loin que nécessaire ; or
Excel rend l'ancre avec la largeur RÉELLE des colonnes traversées (pas la supposition de ce
module), donc la bulle finissait bien plus large que prévu. Vérifié précisément sur `R4`
(`BPF - LOT 5`) : l'ancien calcul donnait une bulle réellement large de **404 px** pour une
largeur voulue de 235 px (+72%). Comme Excel reflue le texte selon la largeur RÉELLE de la
bulle (pas les 235 px supposés au moment de calculer la hauteur), le même texte tient alors en
moins de lignes que prévu — d'où l'espace vide en bas, proportionnel à l'écart de largeur :
exactement le gradient rapporté (R, le plus large en trop, le plus vide ; H, déjà large par
elle-même donc débordant peu sur ses voisines, presque pas affectée).

Corrigé en mémorisant la largeur RÉELLE de **toutes** les colonnes ayant une largeur
personnalisée dans la feuille (`ws.column_dimensions`, qu'elles portent un commentaire ou non)
— pas seulement celles portant un commentaire — et de même pour les hauteurs de ligne
(`ws.row_dimensions`). Vérifié sur `BPF - LOT 5` : `R4`, `E11`, `M107`, `M108`, `K163`, `H11`
rendent maintenant TOUS exactement 235 px de large (recalculé avec les largeurs réelles des
colonnes traversées) — plus aucun écart. Les 3 suites de non-régression passent sans
changement de total. Les 13 fichiers Webgerest CD45 passent sans erreur dans les deux moteurs.
Docker reconstruit, HTTP 200 vérifié. **Encore à confirmer visuellement, mais la cause de fond
du "largeur variable" est désormais éliminée — les anciens ajustements de hauteur (règles
n°78-79) restent valables, cette règle ne corrige que la largeur réellement rendue.**

### 81. Texte encore coupé sur un AUTRE poste Windows (écran différent) — colonnes I et M, largeur réelle pourtant correcte

Signalé par l'utilisatrice le 2026-11-18 (même jour), après avoir ouvert le fichier sur un
deuxième poste Windows (écran nettement plus grand que le sien, version d'Excel inconnue) :
texte encore coupé en milieu de phrase sur les colonnes I ("Désignation fournisseur" —
`COL_DESIG_FOURN`, message "Champ optionnel vide") et M ("Prix de commande" —
`COL_PRIX_CMD`). Vérifié que ce n'est PAS le bug de la règle n°80 : les deux colonnes ont bien
une largeur personnalisée explicite dans `LARGEURS_COLONNES` (`pretraitement.py` : I = 30.82
caractères, M = 13.18), donc correctement lues par le correctif de cette règle.

Cause retenue : ce module mesure le texte avec Carlito (métriquement très proche de Calibri,
pas identique au pixel près — voir règle n°77) à 96 DPI. Le second poste a un Excel/Windows
différent et un écran différent (donc peut-être une échelle d'affichage différente) — le rendu
réel de Calibri y varie forcément un peu, et un mot tout juste à la limite du retour à la
ligne peut basculer d'un poste à l'autre. Comme il est impossible de garantir un rendu
identique au pixel près sur *tous* les postes Windows ("imprescindível que funcione em
qualquer lugar"), une estimation parfaitement exacte sur UN poste ne suffit pas.

Corrigé en ajoutant une marge de sécurité à la largeur utilisée pour SIMULER le retour à la
ligne (`_MARGE_SECURITE_RETOUR_LIGNE = 0.90`, appliquée uniquement au calcul de
`dimensions_commentaire()` — la largeur AFFICHÉE de la bulle reste 235 px, inchangée) : chaque
ligne est considérée pleine 10% avant la vraie limite mesurée, ajoutant une ligne de plus que
nécessaire dans les cas limites plutôt que de risquer d'en manquer une. Contrepartie acceptée :
un peu plus d'espace vide dans certains cas, en échange de ne plus jamais couper de texte,
quel que soit le poste.

Vérifié sur les exemples réels connus : `K163` 70→86 px (+23%), `M107`/`M108` 182/166→198 px.
Les 3 suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200
vérifié. **Encore à confirmer sur le poste qui posait problème — cette marge (0.90) peut être
resserrée ou élargie si nécessaire.**

Les 7 fichiers de `pret_pour_audit/` (5x "Base article groupement" + "Base article
groupement commun" + "MDC_IMPORT_MARCHE") ont des résultats connus et stables. **Valeurs
actuelles (2026-11-09, après toutes les règles ci-dessus, y compris la dernière du
2026-11-09)** — ce sont exactement celles vérifiées par `test_non_regression_audit_general.py`
(`TOTAUX`) aujourd'hui ; l'historique des changements successifs (règle par règle, avec la
raison et l'exemple réel qui l'a motivée) est détaillé dans les paragraphes "Mise à jour"
ci-dessous, du plus ancien au plus récent :

| Fichier | Lignes avec incohérence | Cellules marquées |
|---|---|---|
| Base article groupement 1 | 173 | 799 |
| Base article groupement 2 | 293 | 878 |
| Base article groupement 3 | 224 | 1024 |
| Base article groupement 4 | 191 | 1003 |
| Base article groupement 5 | 219 | 889 |
| Base article groupement commun | 748 | 1298 |
| MDC_IMPORT_MARCHE | 193 | 721 |

Ces chiffres (`audit_general.py`, sortie dans `transformed_files/`) servent de résultat attendu
pour TT-09 (tests de non-régression) : si une future modification du code change ces totaux
sans raison identifiée, c'est un signal de régression à investiguer — voir
`test_non_regression_audit_general.py`, qui vérifie ces totaux automatiquement.

> **Mise à jour (2026-10-30)** : "Base article groupement commun" baisse de 772→760 lignes et
> 1348→1310 cellules suite à l'élargissement de `PAYS_ORIGINE_CONNUS` (synchronisé avec
> `PAYS_UE`/`PAYS_HORS_UE` de `pretraitement_a_formater.py`, demandé le même jour) : 14 valeurs
> d'Origine réellement présentes dans ce fichier (AUTRICHE, BULGARIE, COTE D'IVOIRE, EQUATEUR,
> LITUANIE, NOUVELLE-ZÉLANDE, PAYS BAS, ROUMANIE, SUEDE, THAILANDE, TUNISIE, TURQUIE, VIETNAM)
> étaient signalées à tort comme "non reconnue" — ce n'était pas une régression du code
> d'audit, juste une liste de pays trop courte. Vérifié en comparant ligne par ligne les
> résultats avant/après sur ce même fichier (seules ces 14 valeurs changent de statut).

> `audit_general_commentaires.py` (sortie dans `commented_files/`) a ses propres totaux,
> structurellement différents puisque cette version ne prend presque jamais de décision de
> contenu (voir son docstring). **Valeurs actuelles (2026-11-09)**, vérifiées par
> `test_non_regression_audit_commentaires.py` (`TOTAUX_CELLULES`) : 756 / 827 / 987 / 955 /
> 864 / 955 / 744 cellules marquées, dans le même ordre de fichiers que ci-dessus. Historique :
> au 2026-10-26, 664 / 737 / 855 / 811 / 754 / 965 / 738
> cellules marquées, dans le même ordre de fichiers que ci-dessus (total 5271 sur les 7
> fichiers). Zéro doublon de commentaire et zéro changement sans effet réel (no-op) vérifiés
> par balayage automatique sur les 7 fichiers à cette date. **Mise à jour (2026-10-30)** :
> "Base article groupement commun" passe de 965 à 927 cellules marquées, même cause que
> ci-dessus (liste de pays élargie, identique dans les deux moteurs).
>
> **Mise à jour (2026-11-09)** : `signale_champs_obligatoires_optionnels` (dans
> `audit_general_commentaires.py`) avait une exception volontaire, documentée dans son propre
> code mais jamais dans ce fichier : Unité de référence et Unité de commande vides n'étaient
> JAMAIS signalées comme "champ obligatoire vide" dans ce moteur (contrairement à
> `audit_general.py`), au motif que "laisser l'unité correcte est notre responsabilité
> (l'équipe d'audit), pas celle de la personne qui remplit le fichier". Retiré à la demande de
> l'utilisateur, qui a établi une règle contraire : la règle obligatoire/optionnel doit être
> identique partout, peu importe la raison pour laquelle une colonne est vide. Conséquence
> attendue : tous les totaux de cellules montent, puisque bien plus de lignes ont ces deux
> champs vides par construction (ex: BPUR FRESCA, qui n'a jamais d'Unité de commande). Nouveaux
> totaux, même ordre de fichiers : 766 / 837 / 997 / 962 / 871 / 967 / 743.

> **Mise à jour (2026-11-09, plus tard le même jour)** : nouvelle règle
> `verifie_coherence_unite_prix_identiques` (les deux moteurs), demandée explicitement par
> l'utilisateur : quand l'Unité de référence et l'Unité de commande finales sont le même
> texte, les deux prix DOIVENT être égaux — signalé systématiquement, même quand le
> Conditionnement semble expliquer mathématiquement l'écart (contrairement au reste du moteur,
> qui acceptait ce cas en silence). N'affecte que "MDC_IMPORT_MARCHE" parmi les 7 fichiers de
> référence : 194→198 lignes et 720→726 cellules (`audit_general.py`), 743→749 cellules
> (`audit_general_commentaires.py`). Les 6 autres fichiers restent strictement identiques.
> Vérifié ligne par ligne : les nouvelles lignes signalées sont de vrais cas où Prix de
> référence ≠ Prix de commande malgré une unité identique (ex: ligne 163 "pâté de foie
> supérieur", KG des deux côtés, 0,6667€ contre 0,95€). Garde-fou ajouté dans la même règle :
> si `resultat.couleur_m` est déjà posé (le moteur partagé a déjà détecté ce même cas via son
> propre canal "même unité, ratio ≠ 1, rien ne l'explique" — ex: lignes 244-259, calibres
> approximatifs comme "100g et plus"), la nouvelle règle ne rajoute rien, pour ne pas dupliquer
> le même constat deux fois sur la même cellule (trouvé via `test_sans_doublon_de_commentaire`,
> qui a immédiatement attrapé le problème).

> **Mise à jour (2026-11-09, encore plus tard le même jour)** : nouvelle règle symétrique
> (les deux moteurs) — quand l'Unité de référence et l'Unité de commande sont déjà identiques,
> que le Prix de référence est déjà égal au Prix de commande (rien à recalculer), et que le
> Conditionnement ne décrit qu'UNE seule unité de référence (ex: "SACHET DE 1 KG" ou "BRIQUE DE
> 1 L"), la suggestion "l'unité de commande semble plutôt être '<mot du conditionnement>'"
> n'est plus faite, dans AUCUN sens — un contenant d'une seule unité ne groupe rien, nommer le
> récipient n'apporte aucune information de plus que l'unité de mesure déjà écrite. Demandée
> explicitement par l'utilisateur ("vale pra os dois lados"), confirmée après lui avoir montré
> le cas réel "SACHET DE 1 KG" (groupement 1, lignes 183-191, ex: STEAK HACHE DE BOEUF) comme
> contre-exemple structurellement identique au cas qu'elle avait signalé ("BRIQUE DE 1 L",
> vu sur DADS MP ARDECHE 24 Lot 06, "Lait fermenté ... brique 1 lt") : elle a choisi d'appliquer
> la même règle aux deux, pas de garder un cas en exception. Nouveaux totaux (`audit_general.py`
> "lignes avec incohérence" / "cellules marquées", même ordre de fichiers) : 173/799, 293/878,
> 224/1024, 191/1003, 219/889, 748/1298, 193/721 — baisse partout sauf groupement 5 (inchangé,
> aucune ligne concernée). `audit_general_commentaires.py` (cellules marquées seulement) :
> 756, 827, 987, 955, 864, 955, 744. Vérifié que les lignes qui perdent leur signalement sont
> bien toutes des cas "contenant d'1 seule unité, prix déjà cohérent" (ex: groupement 1
> lignes 183-191, "SACHET DE 1 KG" avec Unité de commande déjà 'KG' et Prix identique des deux
> côtés) — pas un effet de bord sur un autre cas.

> Historique : les totaux de cellules marquées de groupement 1 et 2 sont passés de 247→255
> et 419→427 le 2026-10-15, suite à l'ajout de la règle n°10 ci-dessus (contenant à double
> imbrication, 8 lignes concernées, +1 cellule par ligne pour la nouvelle colonne "Nombre de
> pièces" + 1 cellule pour la correction de l'unité de commande). "Lignes avec incohérence"
> n'a pas changé (ces lignes étaient déjà signalées avant, juste avec une valeur moins
> précise) — seul le nombre de cellules marquées a augmenté. Groupement 3, 4 et
> MDC_IMPORT_MARCHE sont restés strictement identiques (aucune ligne concernée par cette
> règle), confirmant qu'elle n'a aucun effet de bord ailleurs.

> Historique (2026-10-16) : groupement 1 (255→256, 124→125) et groupement 4 (301→302,
> 147→148) suite à l'ajout de la règle n°19 (Origine non reconnue/ambiguë) : chacun a 1 ligne
> avec Origine "FRANCE, UE" (valeur combinée). MDC_IMPORT_MARCHE (351→352, 213→214) suite à
> la règle n°20 (Poids en texte libre) : ligne 91, "unité". Groupement 2 et 3 inchangés. La
> règle n°17 (VRAC) ne touche aucun des 5 fichiers de référence — elle ne concerne que les
> fichiers IANOR AGAPE (Viandes fraîches, Volailles), donc pas de ligne dans ce tableau pour
> elle.

> **Mise à jour (2026-11-13)** : règle n°61 (Conditionnement traité à tort comme diviseur/
> multiplicateur du prix quand Unité de référence = Unité de commande brutes et prix déjà
> identiques). Seul "MDC_IMPORT_MARCHE" change parmi les 7 fichiers de référence :
> `audit_general.py` 193/721 → 191/704 ("lignes avec incohérence"/"cellules marquées") ;
> `audit_general_commentaires.py` 744 → 727 cellules marquées. Les 6 autres fichiers restent
> strictement identiques. La règle n°62 (même jour, cas "Colis"/PAQUET sur POMONA EPISAVEUR —
> LOT 7, hors des 7 fichiers de référence) n'a entraîné AUCUN changement de total sur ces 7
> fichiers.

### 82. Abréviations d'Unité de commande déjà acceptées par la base ('C', 'SACH', 'BTL', 'BID', 'BARQ', 'PCE') signalées à chaque fois comme une incohérence

Signalé par l'utilisatrice le 2026-11-27, après avoir passé un fichier réel (INTEGRATION
COMPLETE LOIRET, hors de `pret_pour_audit/`) dans Streamlit : la colonne Unité de commande
contient par centaines des codes courts déjà acceptés par la base (feuille "Unités" du fichier
de référence métier) — 'C' (143 occurrences), 'SACH' (64), 'BTL' (20), 'PCE' (118), 'BARQ' (3),
'BID' (1) — mais le code les traitait comme une incohérence à chaque fois qu'ils apparaissaient,
générant le commentaire "D'après l'emballage, l'unité de commande semble plutôt être 'X' (ici :
'Y')" même quand X et Y désignent le même récipient.

Cause : `ABREVIATIONS_CONTENANT_RECONNUES` (dans `audit_general.py` ET
`audit_general_commentaires.py` — dictionnaire dupliqué, les deux fichiers ne peuvent jamais
être importés ensemble, voir règle n°41) ne contenait qu'une seule entrée (`{"bqt":
"barquette"}`), utilisée pour reconnaître silencieusement qu'une abréviation déjà écrite
correspond au bon récipient. Les autres abréviations réellement utilisées dans des fichiers
réels n'y étaient jamais ajoutées. De plus, cette vérification n'était faite qu'à 2 des 5-6
endroits du code qui génèrent ce type de commentaire — 3 autres endroits (la branche
`mot_ext_imbrique`, la branche `mot_piece`, et la vérification finale `verifie_unite_commande_
etendue`) changeaient/signalaient la cellule sans jamais consulter ce dictionnaire.

Corrigé : complété `ABREVIATIONS_CONTENANT_RECONNUES` avec `c`→carton, `sach`→sachet,
`btl`→bouteille, `bid`→bidon, `barq`→barquette, `pce`→piece (même entrée dans les deux
fichiers), et ajouté la même vérification (silence si l'abréviation déjà écrite correspond au
récipient trouvé dans le Conditionnement) aux 3 endroits qui ne la faisaient pas encore, dans
`audit_general.py` ET `audit_general_commentaires.py`.

Validé sur le fichier réel LOIRET (1057 lignes, hors `pret_pour_audit/`) : comparaison stricte
avant/après sur les 2 moteurs — seules 62 cellules changent de comportement par moteur (124 au
total), toutes des cas où l'abréviation correspondait déjà au Conditionnement (le nouveau
commentaire redondant disparaît ; `audit_general_commentaires.py` écrit même directement le mot
en entier, silencieusement, pour les cas où tout concorde exactement — même mécanisme déjà
existant pour "BQT"). Les cas où l'abréviation NE correspond PAS au Conditionnement (ex: 'BTL'
avec Conditionnement "Colis de 12 bouteilles", qui se commande par colis, pas par bouteille)
restent signalés à raison — pas une régression. Repéré en même temps, mais HORS PÉRIMÈTRE de
cette correction : les formats de boîte abrégés ('B5/1', 'B3/1', 'B4/4'...) perdent leur chiffre
et deviennent 'BOITE' générique (bug séparé dans `reconsidere_format_boite`), et les
Conditionnements écrits sans espace ('6x1piece', '16x1barquette') ne sont pas reconnus par
l'extraction de mot-contenant — à traiter séparément.

Les 3 suites de non-régression passent sans changement de total (les 7 fichiers de
`pret_pour_audit/` ne contiennent aucune de ces abréviations courtes). Docker reconstruit, HTTP
200 vérifié.

### 83. "CT" (abréviation de "carton" dans le Conditionnement) non reconnu — l'Unité de commande 'C' correspondante était signalée comme une faute de frappe de 'L'

Signalé par l'utilisatrice le 2026-11-27, juste après la règle n°82 : dans le même fichier réel
LOIRET, 117 lignes ont un Conditionnement qui commence par "ct" (abréviation de "carton", ex:
"ct x 160 pc 25 g", "ct x 5 st x 2,5 kg") — "ct" n'était présent dans AUCUN vocabulaire de
récipients d'`audit_general.py`/`audit_general_commentaires.py` (seulement dans
`pretraitement_a_formater.py`, qui ne s'applique pas à ce fichier, déjà canonique). Conséquence :
`mot_contenant_dans_conditionnement` ne trouvait aucun récipient, et le code retombait sur une
comparaison floue hors-sujet, produisant par exemple "Unité de commande ('C') ressemble à une
faute de frappe de 'L' — vérifier l'orthographe" — alors que 'C' (carton) était en fait correct.

Corrigé en ajoutant "ct" → "CARTON" à `MOTS_CONTENANT`, `_MOTS_CONTENANT_CANONIQUES` et
`CONTENANT_ABREGE`, dans les deux fichiers. Validé sur le fichier réel : 48 cellules par moteur
changent de comportement, toutes vers la bonne valeur ('CARTON', confirmée par le
Conditionnement) — y compris des cas où l'Unité de commande actuelle (KG, BARQUETTE, PCE,
SACHET...) était auparavant acceptée sans signalement faute de savoir que "ct" décrivait un
niveau de contenant supérieur. Vérifié que ce changement suit exactement la même logique déjà
appliquée pour "CARTON" en toutes lettres (ex: "Carton de 5 kg" avec Unité de commande 'KG'
préexistante était DÉJÀ changée en 'CARTON' avant cette correction — comportement établi, pas
une nouveauté introduite ici).

Reste ouvert (pas corrigé ici) : quand l'Unité de commande ET le Conditionnement utilisent deux
abréviations différentes du même mot (ex: 'C' et 'ct', tous deux "carton"), le commentaire
redondant de la règle n°82 n'est pas supprimé — la comparaison ne reconnaît que l'égalité du mot
BRUT trouvé, pas son équivalent déjà résolu. Impact mineur (le résultat final reste correct),
pas traité par manque de demande explicite.

Les 3 suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200
vérifié.

### 84. Commentaire redondant non supprimé quand Unité de commande et Conditionnement utilisent deux abréviations DIFFÉRENTES du même contenant (ex: 'C' et 'ct', tous deux "carton")

Suite directe du "Reste ouvert" de la règle n°83, demandée par l'utilisatrice le 2026-11-30 :
dans le fichier réel LOIRET, 25 lignes ont à la fois Unité de commande = 'C' (abréviation
reconnue de "carton", règle n°82) ET Conditionnement commençant par "ct" (autre abréviation de
"carton", règle n°83) — ex. ligne 139, Conditionnement "ct x 160 pc 25 g", Unité de commande 'C'.

Cause : les 5 endroits qui comparent "l'Unité de commande actuelle est-elle déjà une
abréviation reconnue du BON récipient ?" (`ABREVIATIONS_CONTENANT_RECONNUES.get(unite_cmd)`)
comparaient le résultat (le mot PLEIN, ex: "carton") directement au mot BRUT trouvé dans le
Conditionnement (ex: "ct") — `"carton" != "ct"` étant toujours vrai même quand les deux
désignent le même contenant, la comparaison échouait et un commentaire "Unité de commande
changée en 'CARTON' d'après le conditionnement..." était ajouté à chaque fois, en plus du
commentaire (parfois déjà présent) de la vérification finale — redondant, jamais une
incohérence réelle.

Corrigé en ajoutant une fonction `abrege_deja_ecrit_resolu(unite_cmd_normalisee)` (dans les deux
fichiers, juste après `ABREVIATIONS_CONTENANT_RECONNUES`) qui résout l'abréviation DÉJÀ ÉCRITE
jusqu'à sa forme CANONIQUE via `motor.CONTENANT_ABREGE` (ex: 'c' -> "carton" -> "CARTON"), pour
comparer deux formes déjà normalisées au lieu du mot brut. Les 5 comparaisons concernées (branches
`mot_ext_imbrique`, `mot_piece`, la branche "vendu à la pièce", le cas `l_change_silencieux`, et
la vérification finale dans `audite_fournisseur`) ont été mises à jour pour utiliser cette
fonction. La 6ème comparaison existante (l'exception silencieuse qui écrit directement le mot
complet dans la cellule, ~ligne 3101 historique) n'a pas eu besoin d'être touchée : elle compare
déjà le mot PLEIN résolu (ex: "carton") à `resultat.nouveau_l` (déjà canonique, ex: "CARTON") via
`motor.normalise_texte` des deux côtés — elle fonctionnait déjà correctement par construction.

Validé sur le fichier réel : 25 cellules par moteur changent de comportement (50 au total) —
dans TOUS les cas, SEUL le commentaire change (aucune valeur de cellule ne change), passant d'un
commentaire dupliqué ou redondant à un seul commentaire correct. Confirmé ligne par ligne qu'il
ne s'agit jamais d'une perte d'information : le commentaire supprimé était toujours une répétition
de ce que confirmait déjà la vérification finale (ou le commentaire historique déjà présent dans
le fichier source). Aucune valeur changée, aucune fausse acceptation introduite (vérifié que les
cas de vrai désaccord, ex: Unité de commande 'SACH' avec Conditionnement "carton", continuent à
être signalés normalement).

Les 3 suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200
vérifié.

### 85. Unité de commande encore renommée d'après le Conditionnement (et prix encore signalé) même quand Unité de référence = Unité de commande et que les deux prix sont déjà identiques, quelle que soit l'unité

Demandé explicitement par l'utilisatrice le 2026-11-30 : élargit les règles n°61/62 (qui ne
touchaient que le PRIX, K/M) à l'Unité de commande (L) elle-même. Principe : quand Unité de
référence = Unité de commande (telles qu'écrites dans le fichier) ET Prix de référence = Prix de
commande, la personne a délibérément choisi de vendre dans cette unité — quelle qu'elle soit, pas
seulement KG/L — et l'égalité des prix confirme qu'aucune conversion n'est nécessaire. Avant
cette règle, le moteur continuait quand même à relire le Conditionnement et à proposer un
contenant plus précis (ex: 'SEAU', 'PIECE', 'SACHET', 'CARTON') à la place, même quand rien dans
les prix ne le justifiait.

Exemples réels (`MDC_IMPORT_MARCHE - Lots frais 2026 exel.xlsx`) :
- Ligne 40, "fromage blanc... seau de 5kg" : D=L='KG', Prix de référence = Prix de commande =
  14,58€ — L était renommé en 'SEAU' avec le commentaire "Unité de commande changée en 'SEAU'
  d'après le conditionnement..." Accepté par l'utilisatrice en connaissance de cause : même si
  "Seau de 5Kg" à prix identique au kg ressemble à une erreur de prix possible (oubli de
  multiplier par 5), elle a choisi explicitement d'accepter aussi ce type de cas plutôt que de le
  garder signalé.
- Ligne 174, "En vrac par 5kg" : Prix de référence = Prix de commande = 3,95€ — la colonne Prix de
  commande recevait un commentaire "...devrait valoir environ 19,75 (soit 5.0 fois le prix de
  référence)... Un des deux prix semble incorrect" malgré l'égalité des prix.
- `2026 09 22 Base article groupement 2.xlsx`, lignes 90/92/93/94/96/98/99 : D=L='PC', prix
  identiques, Conditionnement "CAISSE CONSIGNÉE (50 POTS MAXI)" — L était renommé en 'CARTON'.

Corrigé dans `traite_ligne_etendue` (`audit_general.py` et `audit_general_commentaires.py`,
même structure) : après l'exécution normale de `_traite_ligne_etendue_nucleo` et de tous les
`reconsidere_*` (donc APRÈS, pas à la place — voir ci-dessous pourquoi), si Unité de référence et
Unité de commande normalisées sont égales ET que les deux prix sont déjà identiques (tolérance
`< 0.005`, même seuil que la règle n°61), on remet à `None` uniquement `nouveau_l`, `couleur_l`,
`commentaire_l`, `couleur_k`, `commentaire_k`, `couleur_m`, `commentaire_m` et
`flag_conditionnement` — jamais `nouveau_d`/`couleur_d`/`commentaire_d` (Unité de référence) ni
`nouveau_e`/`couleur_e`/`commentaire_e` (Poids à l'unité de référence, colonne E), qui restent
traités normalement : ce sont des questions indépendantes de la décision "cette unité/ce prix
sont acceptés tels quels".

Piège trouvé et corrigé en cours de route : une première version mettait la garde EN TÊTE de
`traite_ligne_etendue`, retournant directement un `Resultat()` neuf sans appeler
`_traite_ligne_etendue_nucleo` ni les `reconsidere_*` — plus simple, mais ça empêchait aussi
`reconsidere_poids_piece_existant` (colonne E, totalement indépendante de L/K/M) de s'exécuter,
détecté par le diff réel avant/après (`2026 09 22 Base article groupement 2.xlsx`, lignes 90-99 :
colonne E passait de 0.12 à 0.14 sans aucune raison liée à cette règle). Déplacer la garde APRÈS
tous les appels, et ne réinitialiser que les champs L/K/M, corrige ça sans rien perdre d'autre.

2ème piège, trouvé en conditions réelles (Streamlit/Docker, fichier `INTEGRATION COMPLETE
LOIRET 241126.xlsx`) : la 2ème version réinitialisait bien `couleur_k`/`commentaire_k` mais PAS
`nouveau_k` — `audite_fournisseur` calcule `k_differe` uniquement à partir de `resultat.nouveau_k`
(indépendamment de `couleur_k`/`commentaire_k`), et `audit_general_commentaires.py` a une branche
`if k_differe:` qui réutilise `resultat.commentaire_k` EN PARTANT DU PRINCIPE qu'il est "garanti
non vide" (vrai avant cette règle, car le garde-fou de `traite_ligne_etendue` synthétise toujours
un commentaire dès qu'une couleur est posée — mais plus vrai ici, puisque `couleur_k` était
remis à `None` alors que `nouveau_k` restait rempli) — plantage `AttributeError: 'NoneType'
object has no attribute 'split'` dans `notes_excel.dimensions_commentaire` à chaque ligne D=L et
prix identiques où une règle antérieure avait proposé un `nouveau_k`. Corrigé en ajoutant
`resultat.nouveau_k = None` à la liste des champs réinitialisés, dans les deux fichiers.

Validé sur les 7 fichiers réels de `pret_pour_audit/` (diff cellule à cellule avant/après,
colonnes 1 à ~44, toutes lignes) : 62 cellules changent au total (31 par moteur), UNIQUEMENT
dans les colonnes 12 (Unité de commande, L) et 13 (Prix de commande, M) — aucune autre colonne
touchée. Pour la colonne 12 : la valeur revient à l'unité d'origine (ex: 'SEAU'→'KG',
'CARTON'→'PC') et le commentaire disparaît. Pour la colonne 13 : seul le commentaire disparaît,
jamais la valeur (le prix de commande n'est de toute façon jamais réécrit automatiquement).

Impact sur les totaux de référence (intentionnel, pas une régression) :
`test_non_regression_audit_general.py` : "2026 09 22 Base article groupement commun.xlsx"
(748, 1299) -> (744, 1295), "MDC_IMPORT_MARCHE..." (191, 704) -> (166, 677).
`test_non_regression_audit_commentaires.py` : "...groupement commun.xlsx" 956 -> 952,
"MDC_IMPORT_MARCHE..." 727 -> 700. Les 5 autres fichiers de référence restent strictement
identiques (aucune ligne chez eux avec Unité de référence = Unité de commande ET prix déjà
identiques qui était encore affectée par une relecture du Conditionnement). Après correction du
2ème piège, le diff réel sur les 7 fichiers reste rigoureusement identique (62 cellules,
colonnes 12/13 uniquement) — la réinitialisation de `nouveau_k` ne change aucune sortie
observable sur ces fichiers, elle élimine seulement le plantage. Revalidé aussi directement sur
le fichier réel `INTEGRATION COMPLETE LOIRET 241126.xlsx` (celui qui avait fait planter l'audit
dans Streamlit) : les deux moteurs tournent maintenant sans erreur dessus.

Les 3 suites de non-régression passent (totaux mis à jour ci-dessus). Docker reconstruit, HTTP
200 vérifié.

### 86. Conditionnement imbriqué ('CARTON DE 4 X 2,5 KG') : l'Unité de commande était forcée vers le récipient EXTÉRIEUR et le prix signalé à tort, alors que le ratio confirme le SOUS-niveau (ex: 'SACH' = 2,5 kg)

Signalé par l'utilisatrice le 2026-11-30 sur le fichier réel `INTEGRATION COMPLETE LOIRET
241126.xlsx` : à partir de la ligne 50, de nombreuses lignes ont Unité de référence='KG',
Conditionnement='Carton de 4 x 2,5 kg' (ou variantes 'ct x 2 st x 2,5 kg'), Unité de commande
déjà écrite='SACH'/'SACHET'. Le ratio Prix commande ÷ Prix référence vaut exactement 2,5 (ex:
ligne 50 : 3.65 ÷ 1.46 = 2.5) — le SOUS-niveau du conditionnement (2,5 kg, après le "x"), PAS le
total du carton entier (4 × 2,5 = 10 kg). Logique confirmée par l'utilisatrice : si l'unité de
commande était effectivement 'CARTON', le ratio attendu serait bien 10 (le carton entier) ; mais
comme le mot déjà écrit ('SACH') est différent du récipient extérieur nommé ('carton'), il désigne
forcément un niveau intermédiaire — ici, un sachet de 2,5 kg.

Avant cette règle, le moteur (fonction `determine_base_et_quantite`, qui ne renvoie que le récipient
extérieur et la quantité TOTALE) forçait quand même l'Unité de commande vers 'CARTON' ET signalait
le Prix de référence comme incohérent par rapport au total de 10 kg — alors que le prix était déjà
cohérent avec la bonne lecture (2,5 kg).

Corrigé dans `_traite_ligne_etendue_nucleo` (les deux fichiers) : nouvelle vérification, juste
après la règle `ratio_entier` (qui gère le cas symétrique où le sous-niveau est un COMPTE de
pièces, pas un poids/volume) — si le Conditionnement matche `RE_CONTENANT_PUIS_MULT` ou
`RE_CONTENANT_PUIS_MULT_SACHET`, que l'Unité de commande déjà écrite ne nomme PAS le récipient
extérieur, et que le ratio correspond au SOUS-niveau (pas au total), on ne touche ni K ni L — on
pose juste une question de vérification sur L (couleur `COULEUR_A_VERIFIER`, sans changer la
valeur), demandant de confirmer que l'unité de commande désigne bien ce sous-niveau. L'Unité de
référence (D) reste inchangée (toujours vendue au poids, contrairement à la règle `ratio_entier`
qui bascule D en 'PC' — ici le sous-niveau est lui-même un poids, pas un compte).

Piège trouvé et corrigé en cours de route : poser seulement `couleur_l`/`commentaire_l` sur ce
`Resultat` SANS fixer `nouveau_l` (pour ne rien changer) laissait la porte ouverte à DEUX autres
endroits qui ignorent `couleur_l` et ne regardent que `nouveau_l is None` pour décider s'ils
doivent encore intervenir : `reconsidere_contenant_texte_libre` (dernier recours générique, qui
retrouvait "carton" dans le texte libre et écrasait la question déjà posée) et la vérification
finale de `audite_fournisseur` (`verifie_unite_commande_etendue`, qui repart de l'Unité de
commande D'ORIGINE quand `nouveau_l` est resté vide). Les deux ont été corrigés pour aussi
respecter `couleur_l is not None` (une question déjà posée, même sans nouvelle valeur) — ce qui
corrige par la même occasion un risque dormant équivalent pour la règle "Pot ind x24pc" (même
motif : couleur posée, nouveau_l laissé vide).

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet (toutes colonnes, toutes lignes) : **aucune des 7 fichiers de
référence ne change** (confirmé : aucune de ces 7 lignes-test n'a ce motif précis) ; sur le
fichier LOIRET, 108 cellules changent par moteur (216 au total), uniquement dans les colonnes 11
(Prix de référence, K) et 12 (Unité de commande, L) : 54 valeurs de L reviennent à l'original
('CARTON' → 'SACH'/'SACHET', la correction précédente annulée), et le reste est un changement de
commentaire seul (le message confus sur 10 kg disparaît du Prix de référence). Les deux moteurs
tournent désormais sans erreur sur le fichier réel complet. Les 3 suites de non-régression
passent sans changement de total (aucun des 7 fichiers de référence n'est concerné). Docker
reconstruit, HTTP 200 vérifié.

### 87. Unité de référence = récipient (ex: 'BIDON', 'SACHET') convertie à tort en KG, alors que le ratio confirme une vente À LA PIÈCE ('Carton de 6 x 1 pièce')

Signalé par l'utilisatrice le 2026-11-30 sur le fichier réel LOIRET, lignes 108 et 125 : Unité de
référence='BIDON' (ligne 108) ou 'SACHET' (ligne 125) — un mot de récipient, pas une unité BPU
valide, donc censé être reconsidéré. Conditionnement='Carton de 6 x 1 pièce' (108) / 'Carton de
8 x 1 sachet 250g' (125). Le moteur partagé (branche `PACKAGE_TYPES` de `motor.traite_ligne`,
`first_scripts/first_attempt_v2_prototype.py`) convertissait silencieusement l'Unité de
référence en 'KG', en déduisant un poids via la Désignation ("500 g")/le Conditionnement
("250g") — alors que le ratio Prix commande ÷ Prix référence vaut exactement 6.0 et 8.0
respectivement, soit EXACTEMENT le nombre d'unités du conditionnement (pas un poids) : le
produit est vendu à la pièce, pas au poids total. Confirmé par l'utilisatrice : diviser le prix
de commande par ce nombre retombe exactement sur le prix de référence actuel (18.84÷6=3.14€,
17.36÷8=2.17€) — preuve mathématique que la lecture "pièce" est la bonne, pas "poids".

Cause précise : une règle existante (`extraire_nombre_pieces`, même fichier) reconnaît déjà ce
cas et route correctement vers 'PC' — mais seulement pour "{récipient} de {N} x {M} pièces" (au
PLURIEL) ou "{récipient} de {N} pièces". Les deux formats réels ("...x 1 pièce" au singulier,
et "...x 1 sachet 250g" avec un poids collé après un récipient intérieur) ne matchent aucun des
deux motifs, et retombent donc sur la conversion KG générique.

Décision prise avec l'utilisatrice : NE PAS basculer automatiquement vers 'PC' (la décision
métier — garder le récipient tel quel, ou le remplacer par 'PC' — n'est pas encore tranchée côté
métier) ; seulement ARRÊTER de proposer la conversion en KG, qui contredit le ratio. Corrigé en
ajoutant, dans la branche `PACKAGE_TYPES` de `motor.traite_ligne`, juste après le cas
`extraire_nombre_pieces` existant et avant la conversion KG générique : si le ratio correspond
exactement au premier nombre du Conditionnement suivi de "x" (motif large, pas limité au mot
"pièce"), on laisse l'Unité de référence inchangée avec un commentaire neutre expliquant la
décision métier en attente, sans proposer ni KG ni PC.

Effet positif inattendu confirmé : avant ce correctif, la conversion (erronée) vers KG
déclenchait aussi l'effacement de la colonne E (Poids à l'unité de référence), qui contenait déjà
la bonne valeur (0.5 kg / 0.25 kg, pré-remplie dans le fichier source) — cette valeur correcte
est maintenant préservée.

Validé : recherche exhaustive dans les 7 fichiers réels de `pret_pour_audit/` + le fichier réel
LOIRET complet (Unité de référence = mot de récipient ET ratio proche d'un entier ≥ 2) : exactement
2 lignes concernées (108 et 125), toutes deux dans le fichier LOIRET — aucune des 7 fichiers de
référence n'a ce motif. Diff cellule à cellule avant/après : 6 cellules changent par moteur (12 au
total), seulement sur ces 2 lignes, colonnes D/E/K — aucune autre ligne ni fichier touché. Les 3
suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200 vérifié.

### 88. Conditionnement 'CT X 160 PC 25 G' (compte collé au mot 'PC', sans second 'x') jamais reconnu : ni le poids rempli, ni le prix confirmé, ni l'unité de commande corrigée

Signalé par l'utilisatrice le 2026-11-30 sur le fichier réel LOIRET, lignes 139-141 : Conditionnement
du type "ct x 160 pc 25 g" (un carton de 160 pièces de 25g chacune, 4 kg au total) — l'utilisatrice
remarque que le ratio Prix commande ÷ Prix référence correspond exactement (ou presque, dans la
tolérance de 3 % déjà en place) à ce que décrit le conditionnement, mais que rien ne le confirme
automatiquement.

Cause : aucun motif reconnu par `determine_base_et_quantite`/`piece_carton_candidats` n'acceptait le
mot "PC" (abréviation de "pièce") collé entre le nombre de pièces et leur poids unitaire, sans
second "x" (`RE_CONTENANT_PUIS_MULT` exige "de"/"x" direct avant le poids ; la variante "sachet"
exige un second "x"). Conséquence, pour les 78 lignes du fichier LOIRET qui suivent exactement ce
format : rien n'était rempli ni vérifié — ni la colonne Poids à l'unité de référence (E), ni le Prix
de référence (K, jamais recalculé mais au moins confirmé/signalé d'habitude), ni l'Unité de commande
(L, qui aurait dû refléter le récipient nommé).

Corrigé en ajoutant une nouvelle regex `RE_CONTENANT_PUIS_MULT_PC` (sœur de `RE_CONTENANT_PUIS_MULT`,
mêmes groupes), tolérant aussi un "env."/"environ" final, branchée aux deux mêmes endroits que les
motifs analogues déjà en place :
- `piece_carton_candidats` (quand l'Unité de référence est déjà 'PC') — exactement comme
  `RE_CONTENANT_PUIS_MULT` y est déjà branché.
- `determine_base_et_quantite` (quand l'Unité de référence est en KG/L) — idem, comme
  `RE_CONTENANT_PUIS_MULT_SACHET`.

Deux ajustements supplémentaires, nécessaires pour que le résultat soit correct sur TOUTES les
variantes réelles trouvées, et vérifiés sans impact ailleurs :
- Mot "BT" (abréviation de "bouteille", 14 lignes dans LOIRET, même format "bt x N pc X ml") ajouté
  à `MOTS_CONTENANT`, même logique que "ct" (règle n°83).
- "PCE" ajouté à la petite liste d'Unité de commande "déjà à la pièce" qui, dans le bloc
  `determine_base_et_quantite`, décide de diviser le poids par le nombre de récipients au lieu de
  garder le poids total (ex: 'Yaourt ... pot carton (x48) 125 g' avec Unité de commande 'PU'/'PC') —
  "PCE" est déjà reconnu comme abréviation de "pièce" ailleurs dans le code
  (`ABREVIATIONS_CONTENANT_RECONNUES`), mais manquait spécifiquement ici. Sans cet ajout, une Unité
  de commande 'PCE' restait traitée comme si le prix de commande portait sur le récipient ENTIER, pas
  sur une seule pièce. Vérifié exhaustivement : aucune ligne des 7 fichiers de référence, ni aucune
  ligne du fichier LOIRET en dehors de ce nouveau format, n'a 'PCE' en Unité de commande ET un
  Conditionnement déjà reconnu par ailleurs — zéro effet de bord possible.

Effet positif inattendu confirmé en validant : pour plusieurs de ces 78 lignes, l'Unité de référence
('PC') était auparavant basculée SILENCIEUSEMENT vers 'KG' par un mécanisme de repli flou
(recherche libre dans la Désignation), avec un commentaire disant seulement "Valeur changée de 'PC'
vers 'KG'" — sans jamais signaler explicitement cette conversion comme discutable. Une fois le
format reconnu proprement, l'Unité de référence reste 'PC' (sa valeur d'origine), le poids par pièce
est rempli correctement en colonne E (ex: 0,065 kg au lieu de 0,06 kg trouvé par une recherche floue
dans une fourchette de poids de la Désignation, "entre 50 et 60mL" — plus précis), et l'Unité de
commande est correctement alignée sur le récipient nommé ('CARTON'/'BT'), sans plus jamais changer
silencieusement l'Unité de référence.

Une seule ligne (237 : Conditionnement "ct x 20 pc 120 g", Unité de référence 'PC', Unité de
commande 'KG') ne correspond à aucun candidat valable (ni 1, ni 20, ni le poids total) — reste
correctement signalée comme une anomalie réelle à vérifier manuellement, pas silencieusement
acceptée.

Hors scope, volontairement non traité ici (formats trop variés pour une validation sûre en une
fois) : 28 autres lignes du même fichier avec des variantes plus complexes (double contenant
imbriqué, ex: "ct x 14 bq x 6 pc 45 g env.", comptage entre parenthèses, ex: "ct x 2 kg (165 pc)
8/14 g env.", ordre inversé "pc x 1.6 kg", qualificatifs "mini."/"min.").

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet (toutes colonnes, toutes lignes, moteurs "complet" et "commentaires"
séparément) : **aucune des 7 fichiers de référence ne change** (zéro ligne y a ce motif). Sur le
fichier LOIRET : 160 cellules changent (moteur "complet"), 182 (moteur "commentaires"), réparties
sur 73-74 lignes distinctes — colonnes D (reverts KG→PC, 20 lignes), E (poids rempli ou précisé,
jamais une valeur déjà présente dans le fichier source qui soit écrasée), K et M (commentaires
seulement, jamais la valeur — conforme à la règle n°22) et L (Unité de commande alignée sur le
récipient nommé). Les 3 suites de non-régression passent sans changement de total. Docker
reconstruit, HTTP 200 vérifié.

**Complément du 2026-11-30 (même jour)** : l'utilisatrice a relevé que, parmi les lignes
corrigées ci-dessus, 13 avaient leur Unité de référence (D) forcée vers 'KG' alors que le ratio
Prix commande ÷ Prix référence correspond en fait exactement au poids d'UNE SEULE pièce (pas au
poids total du récipient) — ex. ligne 148 : "ct x 10 pc 250 g" (carton de 10 pièces de 250g),
Prix de référence 8,93€/kg, Prix de commande 2,23€ pour l'Unité de commande 'PCE' — 2,23 ÷ 8,93 =
0,25, exactement le poids d'UNE pièce (250g), pas les 2,5 kg du carton entier. Dans ce cas,
l'Unité de référence doit devenir 'PC', pas rester/devenir 'KG'.

Cause : le bloc qui divise `quantite` par N quand l'Unité de commande est déjà à la pièce
(ajouté plus haut pour éviter un faux signalement sur K) ne faisait QUE corriger ce calcul
interne — il laissait ensuite le reste du code traiter la ligne comme n'importe quel autre
récipient à convertir en KG/L, avec l'Unité de commande renommée vers le récipient EXTÉRIEUR
('CARTON'). Or le prix ne couvre pas tout le carton, juste une pièce : renommer l'Unité de
commande vers 'CARTON' contredit le fait déjà établi que le prix est par pièce.

Différence avec le cas déjà validé "Yaourt ... pot carton (x48) 125 g" (règle n°44) : là, le mot
trouvé ('pot') EST la pièce vendue (le renommer en Unité de commande est donc juste) ; ici, le
mot trouvé ('ct'/'carton') ne désigne que l'EMBALLAGE extérieur, pas la pièce vendue.

Corrigé en ajoutant, juste après le calcul de `ratio_prix`/`tolerance_qte` (et avant la règle
"ratio ≈ 1" déjà existante), un nouveau cas dédié : quand la division par N vient justement
d'être appliquée pour ce format "PC" ET que le ratio confirme bien ce poids par pièce, l'Unité de
référence devient 'PC' (même logique que "ratio ≈ 1"), le poids par pièce renseigne E si vide,
**mais l'Unité de commande n'est PAS renommée vers le récipient extérieur** — elle reste telle
quelle.

Validé : diff cellule à cellule avant/après (7 fichiers de référence + LOIRET complet, 2
moteurs) : **aucune des 7 fichiers de référence ne change**. Sur LOIRET : exactement les 13
lignes concernées (148, 150, 159, 174, 175, 186, 189, 196, 197, 225, 236, 259, 260) changent, 40
cellules par moteur — D (KG→PC dans le moteur "complet" ; reste 'KG' mais avec un commentaire
consultatif dans le moteur "commentaires", qui ne modifie jamais le contenu — comportement
differencié voulu entre les deux moteurs), E (poids par pièce rempli) et L (le renommage erroné
vers 'CARTON' disparaît, 12 des 13 lignes reviennent à leur Unité de commande d'origine sans
aucun commentaire). K : seule la valeur reste inchangée (règle n°22), un commentaire confus
disparaît sur 1 ligne (196).

Cas particulier trouvé et volontairement non corrigé ici (hors du périmètre de cette demande) :
la ligne 148 garde quand même 'CARTON' en L, avec un avertissement séparé ("l'Unité de commande
ne semble pas correspondre au type de contenant décrit dans la Désignation de l'article, 'Plaque
de pain de mie 250g'"). Cause : une vérification finale, indépendante de tout ce qui précède
(`verifie_unite_commande_etendue`, dans `audite_fournisseur`), compare l'Unité de commande au
premier mot de récipient trouvé dans le Conditionnement OU la Désignation — et 'PCE' n'est pas
reconnu par cette vérification comme équivalent à "vente à la pièce" (`motor.categorie_commande`
ne mappe pas 'PCE' vers la catégorie 'pc', contrairement à 'PC'/'PIECE'/'UNITE' qui le sont déjà).
Comme le mot "plaque" apparaît dans la Désignation de cette ligne précise (les 12 autres n'ont
aucun mot de récipient reconnu dans leur Désignation), c'est la SEULE des 13 lignes où cette
vérification indépendante se déclenche. Possible qu'une vraie question métier existe ici (le
produit est-il vendu en 'PLAQUE', pas en pièces génériques ?) — distinct de la question de prix
déjà résolue ; laissé en l'état, à traiter séparément si demandé.

Les 3 suites de non-régression passent sans changement de total. Docker reconstruit, HTTP 200
vérifié.

### 89. Le ratio Prix commande ÷ Prix référence n'était pas toujours affiché dans les commentaires qui comparent les deux prix

Demandé par l'utilisatrice le 2026-11-30, suite à la discussion sur la règle n°88 : "independente
do comentario eu gostaria que o ratio do preço sempre estivesse nele, para eu poder decidir as
coisas melhor". Portée explicitement étendue à TOUT le moteur (pas seulement aux lignes "ct x N
pc..."), après confirmation.

Recherche exhaustive (par recherche ciblée, sans lire les fichiers en entier) dans les deux
moteurs (`audit_general.py`/`audit_general_commentaires.py`) : 17 formulations différentes
affichent déjà le ratio (ex: "ratio Prix commande ÷ Prix référence (X ÷ Y = Z)"), ainsi que les 7
formulations du moteur partagé (`first_scripts/first_attempt_v2_prototype.py`) — aucune n'a eu
besoin d'être touchée. 8 formulations, identiques dans les deux fichiers `audit_general*.py`,
comparaient les deux prix SANS jamais montrer le ratio calculé (seulement les deux prix bruts, ou
un "prix suggéré" recalculé) :
1. Contenant à double imbrication confirmé mais prix différents ("Pot ind x24pc").
2. Contenant confirmé par le ratio = 1 (prix de commande = prix de référence) — K signalé quand
   l'Unité de commande ne reflète peut-être pas tout le conditionnement.
3 et 4. Ratio ≈ 1 avec Unité de référence qui devient 'PC' (le commentaire de D, et celui de E).
5. Incohérence générale du Prix de référence (deux lectures possibles, D/K recalculés).
6. `verifie_coherence_unite_prix_identiques` — Unité de référence = Unité de commande, prix
   différents (c'est celle qui s'est déclenchée sur l'exemple réel de la ligne 237, LOIRET).
7. Même fonction, deuxième cas (prix déjà égaux, mais le conditionnement suggère une autre
   quantité).

Un 9e point (`reconsidere_recalcul_k_vs_indice_prix`, comparaison à la médiane des prix) a été
volontairement laissé de côté : cette fonction est désactivée (appel commenté dans
`audite_fournisseur`, "désactivée à la demande"), aucune ligne réelle ne peut l'atteindre
aujourd'hui — décision explicite de l'utilisatrice de ne pas y toucher tant que ce n'est pas
réactivé.

Corrigé en ajoutant, à la fin de chacun des 8 messages (14 endroits au total, 7 par fichier), la
même formule que les 17 déjà existantes : "(ratio Prix commande ÷ Prix référence = {prix_cmd} ÷
{prix_ref} = {ratio arrondi à 3 décimales})" — format confirmé par l'utilisatrice avant
implémentation. Pour les deux cas de `verifie_coherence_unite_prix_identiques`, un garde-fou gère
Prix de référence = 0€ (division impossible) : affiche "indisponible (Prix de référence = 0)" au
lieu de planter.

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — 557 cellules changent au total (tous
les 8 fichiers sont concernés cette fois, puisque ces 8 formulations ne sont pas propres au
fichier LOIRET). **Aucune valeur de cellule ne change, seulement le texte des commentaires déjà
posés** (vérifié explicitement : 0 changement de valeur sur les 557). Les 3 suites de
non-régression passent sans changement de total (elles comptent des cellules marquées, pas le
contenu des commentaires). Docker reconstruit, HTTP 200 vérifié.

Point cosmétique relevé en validant, non corrigé ici (préexistant, pas introduit par cette
règle) : dans de rares cas, le prix brut affiché tel quel dans la formule du ratio (ex:
"1.9849999999999999") montre un artefact d'imprécision flottante au lieu d'un nombre rond — les
17 formulations déjà existantes qui affichent le ratio ont exactement le même comportement (elles
utilisent aussi le prix brut, pas `formate_prix()`), donc ce n'est pas une régression introduite
ici, juste une limite déjà présente dans tout le moteur. À corriger séparément si demandé (il
faudrait alors uniformiser les 25 formulations à la fois, pour rester cohérent).

### 90. La règle "même unité + même prix = accepté" (n°85) n'acceptait que l'égalité de TEXTE brut ('PC' ≠ 'PCE'/'PIECE'/'PU'), pas la même catégorie "vente à la pièce"

Signalé par l'utilisatrice le 2026-11-30, après la règle n°88 : fichier réel LOIRET, lignes 151 et
152 ("Fonds de tartelettes sucrés/brisés"), Unité de référence 'PC', Unité de commande 'PCE',
Prix de référence = Prix de commande (0,34€ les deux) — devrait être accepté silencieusement par
la règle n°85 ("si les unités sont égales et les prix aussi, accepte"), mais ne l'était pas.

Cause : le garde-fou de la règle n°85 (dans `traite_ligne_etendue`) compare `unite_ref` et
`unite_cmd` par ÉGALITÉ DE TEXTE normalisé (`motor.normalise_texte(unite_ref) ==
motor.normalise_texte(unite_cmd)`) — 'pc' et 'pce' sont deux textes différents, même s'ils
désignent la même catégorie "vente à la pièce" (déjà regroupée ailleurs dans le code via
`motor.categorie_commande`, utilisée par exemple pour `verifie_unite_commande_etendue`). Sans
reconnaissance de cette équivalence, la ligne tombait dans le traitement générique
(`piece_carton_candidats`), qui signalait K à tort ET renommait l'Unité de commande vers le
récipient du Conditionnement ('CARTON') — trompeur, puisque le prix ne couvre qu'UNE pièce, pas
tout le carton.

Recherche exhaustive dans les 7 fichiers de référence + LOIRET (varrage complet, pas seulement
les lignes mentionnées) : 195 lignes au total ont une Unité de référence/commande de catégorie
"vente à la pièce" avec une grafia différente et des prix identiques — réparties ainsi par paire
de mots : PC/PIECE (137), PC/PCE (31), PIECE/PCE (17), PC/POT (9), UNITE/PU (1). Présenté à
l'utilisatrice avant d'implémenter : scope élargi à TOUTE la famille (pas seulement PC/PCE),
confirmé explicitement, puisque tous ces mots sont déjà traités comme équivalents ailleurs dans
le code.

Corrigé en deux temps :
1. Ajout de `"pce": "pc"` à la surcharge de `motor.CATEGORIES_COMMANDE` (même endroit et même
   logique que l'ajout précédent de `"unite": "pc"`, catalogue n°entrée précédente sur ce
   dictionnaire) — 'pce' est déjà reconnu comme abréviation de "pièce" ailleurs
   (`ABREVIATIONS_CONTENANT_RECONNUES`), mais manquait spécifiquement ici.
2. Le garde-fou de la règle n°85 accepte désormais l'égalité de texte OU l'égalité de catégorie
   "pc" (`motor.categorie_commande(unite_ref) == motor.categorie_commande(unite_cmd) == "pc"`),
   dans les deux fichiers `audit_general.py`/`audit_general_commentaires.py`.

Correction apportée ici (2026-11-30, après coup) : cette entrée affirmait à tort que ce correctif
réglait "en bonus" le cas particulier de la ligne 148 (le mot "plaque" dans la Désignation,
relevé dans la règle n°88) — affirmation non vérifiée avant d'être écrite, et fausse : testé a
posteriori, la ligne 148 restait inchangée. La cause réelle, distincte, est documentée et
corrigée dans la règle n°91 ci-dessous.

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — 186 cellules changent au total, 93
par moteur, réparties sur 3 fichiers de référence (`groupement 3`, `groupement commun`,
`MDC_IMPORT_MARCHE`) + LOIRET. Les 41 changements de VALEUR (toujours en colonne L) sont tous des
retours à l'Unité de commande D'ORIGINE du fichier (ex: 'PLATEAU'→'PIECE', 'SACHET'→'PIECE',
'CARTON'→'PCE', 'BT'→'PCE'), jamais une nouvelle transformation inattendue — vérifié
explicitement. Aucune valeur de K/M ne change (règle n°22). Totaux de non-régression mis à jour
intentionnellement (documentés avec la date et la raison dans les deux fichiers de test, comme
pour la règle n°85) : `groupement 3` (224,1024)→(217,1017), `groupement commun`
(744,1295)→(744,1287), `MDC_IMPORT_MARCHE` (166,677)→(166,676) ; côté "commentaires" :
`groupement 3` 987→980, `groupement commun` 952→944, `MDC_IMPORT_MARCHE` 700→699. Docker
reconstruit, HTTP 200 vérifié.

### 91. `verifie_unite_commande_etendue` ne reconnaissait que 'boite'/'carton' (sous condition) comme compatibles avec une vente à la pièce — jamais 'plaque'/'barquette'/'caisse'/'seau'/'bouteille'/'paquet'...

Suite directe de la règle n°90 : l'utilisatrice a demandé pourquoi la ligne 148 (LOIRET,
"ct x 10 pc 250 g", "Plaque de pain de mie 250g") affichait encore 'CARTON' en Unité de commande
après la règle n°90. Vérification faite (chose que j'aurais dû faire AVANT d'écrire l'entrée
n°90, voir la correction ajoutée ci-dessus) : la règle n°90 ne suffisait pas, un second problème,
distinct, restait entier.

Cause : `_pc_compatible` (utilisée par `verifie_unite_commande_etendue`, la vérification finale
qui compare l'Unité de commande au premier mot de récipient trouvé dans le Conditionnement ou la
Désignation) n'acceptait SANS CONDITION que les mots 'pièce'/'piece'/'pot'/'sachet', et
'boite'/'carton' seulement si le texte ne montre pas qu'ils groupent plusieurs pièces (ex:
'carton de 6 boîtes'). Tout autre mot de récipient connu (dont 'plaque') était toujours traité
comme incompatible, même seul, sans aucun compte à côté — "Plaque de pain de mie 250g" ne
contient aucun groupement, c'est juste le nom du produit, mais le mot "plaque" suffisait à faire
échouer la vérification.

Recherche exhaustive dans les 7 fichiers de référence + LOIRET (toutes lignes où l'Unité de
commande est de catégorie "pc") : 82 lignes se font signaler par cette vérification, réparties
sur seulement 23 Conditionnements uniques. Revue un par un avant d'implémenter (demandé par
l'utilisatrice, qui a choisi la généralisation complète après avoir vu le risque) :
- 20 des 23 sont des récipients d'UNE seule unité, vendus/comptés à la pièce (ex: 'barquette de
  250 gr', 'bouteille de 1 kg', 'plaquette de 250 gr', 'seau de 5 kg', les formats "ct x N pc
  ..." de la règle n°88, les caisses/clayettes CONSIGNÉES de yaourts où le mot "de N" ne suit pas
  immédiatement le récipient) — tous doivent cesser d'être signalés.
- 2 des 23 continuent, à raison, d'être signalés même après généralisation ('cageot de 12
  bottes', 'colis de 2 x 2,3 kg' — le texte confirme un vrai groupement).
- 1 cas ambigu relevé et signalé à l'utilisatrice sans le corriger spécifiquement : 3 lignes
  LOIRET (1035-1037, "Colis au kg", Désignation "Filet mignon de porc bio"/"Roti filet de porc
  bio...") cessent elles aussi d'être signalées, mais via une correspondance qui semble fortuite
  — le mot "filet" dans "Filet mignon" n'a rien à voir avec un récipient (c'est une pièce de
  viande), et "Colis au kg" lui-même dit explicitement que le prix est AU KILO, ce qui est en
  tension avec une Unité de commande 'PIECE'. Laissé tel quel (comportement déjà identique à
  avant pour les 80 autres lignes, et ce point touche une faiblesse préexistante — la recherche
  de mots de récipient ne tient pas compte des limites de mot, "filet" dans "filet mignon" est
  trouvé comme s'il s'agissait du récipient "filet" — non corrigée ici, hors demande).

Corrigé en généralisant `_pc_compatible` (les deux fichiers `audit_general.py`/
`audit_general_commentaires.py`) : au lieu de ne considérer que 'boite'/'carton' comme candidats
conditionnels, TOUS les mots de récipient trouvés (sauf les 4 toujours-compatibles) passent
désormais par la même vérification "groupe-t-il plusieurs pièces ?" (`_boite_ou_carton_groupe_
plusieurs_pieces`, déjà générique dans son implémentation malgré son nom).

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — 72 cellules changent par moteur (144
au total), sur 6 des 8 fichiers (tous sauf `groupement 1` et `MDC_IMPORT_MARCHE`, qui n'ont aucun
de ces motifs). Les 67 changements de valeur sont tous des retours à l'Unité de commande
D'ORIGINE du fichier (ex: 'CARTON'→'PIECE'/'PCE', 'PLATEAU'→'PIECE', 'BOUTEILLE'→'PIECE',
'PAQUET'→'PIECE'), jamais une nouvelle transformation inattendue. Totaux de non-régression mis à
jour et documentés (date + raison) dans les deux fichiers de test : `groupement 2` 878→871,
`groupement 3` 1017→1007, `groupement 4` 1003→993, `groupement 5` 889→865, `groupement commun`
1287→1280 (moteur "complet") ; mêmes fichiers côté "commentaires" : 827→820, 980→970, 955→945,
864→840, 944→937. Les lignes avec incohérence (`lignes_avec_incoherence`) ne changent pour aucun
fichier — seules des cellules supplémentaires à l'intérieur de lignes déjà signalées pour
d'autres raisons disparaissent. Docker reconstruit, HTTP 200 vérifié.

### 92. Règle n°88 : l'Unité de référence était forcée vers 'PC' même quand elle était déjà 'KG'/'L' (un choix déjà valide et cohérent) ; un 2e bug découvert en corrigeant celui-ci, qui écrasait quand même l'Unité de commande dans ce cas

Signalé par l'utilisatrice le 2026-11-30, sur les mêmes lignes LOIRET que la règle n°88 (148,
150, 159...) : "o preço por quilo esta certo, e o preço da commande por piece esta certo, e para
isso estar certo a unite de referencia tem que ser por quilo". Vérifié sur la ligne 148 : Prix de
référence 8,93€/kg (un prix au kilo tout à fait plausible pour du pain de mie), Prix de commande
2,23€ pour l'Unité de commande 'PCE' — 2,23 ÷ 8,93 = 0,25, qui correspond exactement au poids
d'UNE pièce (250 g). Les deux prix sont déjà cohérents entre eux via ce facteur : rien ne
justifiait de changer l'Unité de référence, qui était déjà un choix valide ('KG').

Cause : la règle n°88 forçait `resultat.nouveau_d = "PC"` inconditionnellement dès que le ratio
confirmait le poids d'une pièce, sans vérifier si l'Unité de référence d'origine était déjà une
unité BPU valide (kg/L) — contrairement à la règle symétrique "ratio ≈ 1" (juste en dessous dans
le même fichier), qui ne force D vers 'PC' QUE si l'unité d'origine n'est pas déjà kg/L. Vérifié
sur les 13 lignes concernées par la règle n°88 : les 13 avaient une Unité de référence D'ORIGINE
déjà 'KG' — aucune n'avait besoin de changer.

Corrigé en ajoutant la même condition que pour "ratio ≈ 1" : `nouveau_d` (et la colonne E, qui ne
concerne que les unités comptées, jamais une unité déjà au poids/volume) ne sont renseignés que
si l'Unité de référence d'origine n'est pas déjà 'KG'/'L'/'LITRE'.

Un 2e bug, distinct, a été découvert EN VALIDANT ce premier correctif (ligne 174, "ct x 8 pc 1.12
kg", Flan en bande 1kg) : renvoyer un `Resultat()` "vide" (rien à signaler, cas déjà cohérent) ne
suffisait pas à empêcher `reconsidere_contenant_texte_libre` (le dernier recours générique, plus
loin dans le pipeline) de reprendre sa PROPRE recherche libre dans le texte et d'écraser quand
même l'Unité de commande ('PCE' → 'CARTON') — car le nombre "1.12" (le poids d'une pièce, déjà
utilisé par la règle n°88 pour confirmer la cohérence) est aussi retrouvé indépendamment par
cette recherche libre, qui n'a aucune idée qu'une règle plus précoce a déjà tranché la question.
Corrigé en ajoutant un signal dédié (`resultat.ratio_pc_deja_confirme`), posé par la règle n°88
dès que le ratio confirme la cohérence (que D change ou non), et vérifié par le garde-fou de
`reconsidere_contenant_texte_libre` — même principe que `couleur_l is not None`, déjà utilisé
pour un cas analogue (règles n°86/87), mais nécessaire ici en plus car aucune couleur n'est posée
quand rien ne change.

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — **aucune des 7 fichiers de référence
ne change**. Sur LOIRET : exactement les 13 lignes de la règle n°88 changent, 26 cellules par
moteur, seulement en colonnes D (PC→KG, retour à l'Unité de référence d'origine) et E (vidée,
puisqu'elle ne concerne plus une unité comptée) — **la colonne L ne change plus du tout** (avant
ce correctif, la ligne 174 en particulier montrait encore un changement incorrect en L).
Confirmé explicitement que la ligne 237 (seule anomalie réelle de la règle n°88, qui ne
correspond à aucun candidat) reste inchangée et correctement signalée. Les 3 suites de
non-régression passent sans changement de total. Docker reconstruit, HTTP 200 vérifié.

### 93. "BT" cru à tort être l'abréviation de "bouteille" (règle n°88) alors que c'est "boite"

Signalé par l'utilisatrice le 2026-11-30, fichier LOIRET lignes 191-194 : "bt" ajouté à
`MOTS_CONTENANT` dans la règle n°88, avec le commentaire "abréviation de bouteille" — jamais
vérifié contre un exemple réel où l'Unité de commande D'ORIGINE était déjà correcte. Vérifié en
creusant : 7 lignes réelles (139... non, 191, 192, 193, 194, 201, 207, 208) ont toutes une Unité
de commande D'ORIGINE déjà 'BOITE', avec un Conditionnement "bt x N pc ...". "bt" = "boite",
jamais "bouteille".

Cause : "bt" avait bien été ajouté à `MOTS_CONTENANT` (donc reconnu comme un mot de récipient),
mais AUCUNE entrée `CONTENANT_ABREGE["bt"]` n'existait — `CONTENANT_ABREGE.get("bt", "bt".upper())`
retombait donc sur le mot brut en majuscules ("BT"), ni "BOITE" ni "BOUTEILLE". Conséquence : les
7 lignes avec Unité de commande déjà correcte ('BOITE') se faisaient renommer à tort vers 'BT'.

Corrigé en ajoutant `"bt": "BOITE"` à `CONTENANT_ABREGE` (les deux fichiers), au même endroit que
les autres abréviations déjà normalisées ("ct": "CARTON", "bq": "BARQUETTE"...). Commentaires
erronés ("abréviation de bouteille") corrigés dans `MOTS_CONTENANT`.

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — **aucune des 7 fichiers de référence
ne change** (le mot "bt" n'apparaît nulle part ailleurs). Sur LOIRET : exactement les 7 lignes
reviennent de 'BT' à 'BOITE', le reste de la ligne ne change pas (le commentaire disparaît dans 3
cas, reste comme simple avertissement Désignation/Conditionnement dans 2 autres — un signalement
indépendant, pas affecté par ce correctif).

### 94. Conditionnement à triple imbrication avec un niveau intermédiaire trivial (compte = 1) jamais reconnu : 'CT X 1 PL X 54 PC 12 G ENV.' ignorait le multiplicateur, signalant un faux écart de prix

Signalé par l'utilisatrice le 2026-11-30, fichier LOIRET ligne 195 : Conditionnement "ct x 1 pl
x 54 pc 12 g env." (1 carton, 1 plateau, 54 pièces de 12g — 0,648 kg au total), Prix de référence
35,19€/kg, Prix de commande 22,8€. Ratio = 22,8 ÷ 35,19 = 0,648, qui correspond EXACTEMENT à
54 × 12g — mais le moteur signalait une incohérence de prix.

Cause : aucun motif reconnu n'acceptait ce format à trois niveaux. Le repli en texte libre
(`reconsidere_prix_inexplique`) ne reconnaît que des mots de récipient réels comme déclencheurs
de multiplicateur — "pc" n'en est pas un — donc il ignorait complètement le "1 PL X 54" et ne
retenait que le dernier nombre isolé trouvé (12g), comme si le conditionnement ne décrivait qu'UNE
pièce de 12g, pas 54.

Corrigé en ajoutant un nouveau motif (`RE_CONTENANT_TRIPLE_PUIS_MULT_PC`), UNIQUEMENT quand le
niveau intermédiaire a un compte trivial (= 1 exactement) — le mot intermédiaire lui-même
('pl'/'plateau') n'est pas vérifié, seul le total compte, et l'Unité de commande n'est pas
retouchée (le niveau intermédiaire, déjà correctement nommé 'PLATEAU' dans le seul cas réel
observé, n'est PAS le récipient extérieur 'carton'/'ct'). Piège trouvé et corrigé en cours de
route : une première version acceptait n'importe quel N1 (pas seulement 1), ce qui cassait DEUX
autres lignes réelles du même fichier (220 : "ct x 2 bq x 25 pc 50 g", où le prix correspond en
fait à UNE pièce, pas au total ; 258 : "ct x 4 st x 50 pc 40 g", où le prix correspond à UN
sachet, pas au total) — ces deux cas ont chacun leur propre lecture déjà correcte (candidat_ok
confirmé ailleurs, ou sous-niveau de la règle n°86), qu'un N1 > 1 traité comme un simple
multiplicateur trivial aurait écrasée à tort. Restreint à N1 = 1 exactement pour éliminer ce
risque — seule la ligne 195 correspond à ce format précis dans tout le fichier.

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — **aucune des 7 fichiers de référence
ne change**. Sur LOIRET : seule la ligne 195 change (le commentaire confus sur M disparaît),
confirmé que les lignes 220 et 258 restent identiques à avant (leur propre lecture déjà correcte
préservée). Les 3 suites de non-régression passent sans changement de total. Docker reconstruit,
HTTP 200 vérifié.

### 95. Moteur partagé : Unité de référence 'PC'/'unité' silencieusement convertie en 'KG' même quand l'Unité de commande était déjà 'KG' et déjà cohérente avec le prix via le poids d'une pièce

Suite directe de l'investigation du point 3 ("(N pc)" entre parenthèses) : parmi les 16 lignes de
cette famille, 6 (230, 231, 244, 245, 246, 247) ont une Unité de référence 'PC' et une Unité de
commande DÉJÀ 'KG' — ex. ligne 230 : D='PC', Prix de référence 0,47€ (par pièce), L='KG', Prix de
commande 4,68€/kg, Poids à l'unité de référence déjà rempli à 0,1 kg. 0,47 ÷ 0,1 = 4,70€/kg,
cohérent à 0,4% près avec 4,68€ — rien n'est incohérent. Pourtant le moteur changeait D en 'KG',
videait la colonne E (déjà correctement remplie), et un signalement supplémentaire apparaissait
ensuite sur le Prix de commande ("Unité de référence et Unité de commande identiques ('KG'), prix
différents") — faux, puisque la seule vraie "différence" venait du changement de D non
nécessaire.

Cause : contrairement aux règles n°88/92 (dans `audit_general.py`/`audit_general_commentaires.py`,
propres au format "CT X N PC QTY"), celle-ci vit dans le MOTEUR PARTAGÉ
(`first_scripts/first_attempt_v2_prototype.py`, fonction `traite_ligne`, branche `ur in ("unite",
"piece")` — où 'PC' arrive aliasé en 'unité' avant l'appel). Dès qu'un poids fiable est trouvé
(dans le Poids à l'unité de référence déjà rempli, le Conditionnement, ou la Désignation), cette
branche convertit TOUJOURS l'Unité de référence vers 'KG', sans jamais vérifier si l'Unité de
commande est déjà 'KG'/'L' ET déjà cohérente avec le prix via ce même poids.

Corrigé en ajoutant un garde-fou, au même endroit, juste avant la conversion : si l'Unité de
commande est déjà 'KG'/'L' ET que le Prix de commande correspond déjà (à la tolérance standard du
projet près) au prix suggéré par ce poids, rien n'est changé — ni D, ni E, ni aucun signalement.
Modifié UNE SEULE FOIS dans le moteur partagé (utilisé par les deux moteurs `audit_general.py` et
`audit_general_commentaires.py` sans duplication).

Validé avec la rigueur requise pour tout changement au moteur partagé (catalogue n°41) : diff
cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le fichier réel
LOIRET complet, les deux moteurs séparément — **aucune des 7 fichiers de référence ne change**.
Sur LOIRET : la portée réelle dépasse les 6 lignes repérées au départ — **16 lignes au total**
(230, 231, 241, 244, 245, 246, 247, 254, 905, 906, 909, 918, 919, 920, 921, 923) suivent
exactement le même schéma : D revient de 'KG' à 'PC' (son origine), E retrouve sa valeur déjà
correcte (auparavant vidée à tort), K et M restent inchangés en valeur (seul le commentaire
disparaît). Vérifié explicitement que les anomalies réelles restent signalées : 5 lignes (155,
908, 922, 924, 925) où le prix ne correspond PAS au poids retenu continuent de déclencher la
conversion et le signalement, sans changement de comportement. Les 3 suites de non-régression
passent sans changement de total. Docker reconstruit, HTTP 200 vérifié.

Hors scope, volontairement non traité ici : 3 lignes du même fichier (147, 216, 240) avec un
format encore différent (contenant intermédiaire "st"/sachet réellement compté, imbriqué avant le
"(N pc)") — nécessitent leur propre analyse, pas couvertes par ce correctif.

### 96. La vérification finale (Unité de commande vs mot de récipient dans la Désignation) ajoutait un avertissement même quand le Conditionnement et le prix avaient déjà confirmé l'Unité de commande

Signalé par l'utilisatrice le 2026-11-30, fichier LOIRET lignes 191/194 : Conditionnement "bt x
57 pc 14 g env."/"bt x 48 pc 14 g", Unité de commande déjà 'BOITE' — confirmée par le ratio
Prix commande ÷ Prix référence (correspond exactement au poids total du conditionnement). Un
avertissement supplémentaire apparaissait quand même : "L'unité de commande ('BOITE') ne semble
pas correspondre au type de contenant décrit dans la Désignation de l'article" (le mot "plateau"
apparaît dans la Désignation). Principe demandé : "se o que tem ali já corresponde ao
conditionnement, e os preços batem ali também, não tem problema se está escrito diferente em
designation" — la correspondance Conditionnement + prix doit l'emporter sur un simple mot de la
Désignation qui ne concorde pas.

Cause : la vérification finale (`verifie_unite_commande_etendue`, dans `audite_fournisseur`) ne
connaît ni le prix ni le ratio — elle compare seulement l'Unité de commande au premier mot de
récipient trouvé dans le Conditionnement OU la Désignation, sans savoir qu'une règle plus précoce
a déjà confirmé mathématiquement que l'Unité de commande actuelle est correcte. Un garde-fou
existait déjà pour un cas voisin (règle n°88/92 : `ratio_pc_deja_confirme`, posé quand le ratio
confirme le format "CT X N PC QTY" spécifiquement), mais ne couvrait pas le cas plus général où
la quantité du Conditionnement confirme déjà l'Unité de commande par la voie générique
(`determine_base_et_quantite`, sans passer par le format "PC").

Corrigé en posant `resultat.ratio_pc_deja_confirme = True` aussi à la fin de cette voie générique,
dès que le ratio confirme la quantité lue dans le Conditionnement (`not k_change`) — et en
étendant le garde-fou de la vérification finale pour respecter ce signal, qu'il vienne de la
règle spécifique n°88/92 ou de cette voie générique.

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — **aucune des 7 fichiers de référence
ne change**. Sur LOIRET : seules les lignes 191 et 194 changent (l'avertissement disparaît),
aucune autre ligne touchée malgré la portée volontairement large du garde-fou (toute ligne où le
Conditionnement+prix confirment déjà l'Unité de commande) — confirmé qu'aucune ligne légitimement
incohérente n'est désormais silencieuse à tort. Les 3 suites de non-régression passent sans
changement de total. Docker reconstruit, HTTP 200 vérifié.

Recherche complémentaire demandée par l'utilisatrice (combien de lignes comme la 200 dans tout le
fichier) : seulement **4 lignes au total** dans LOIRET passent encore par le repli en texte libre
générique (`reconsidere_contenant_texte_libre`, le message "écriture inhabituelle... empêche de
le reconnaître comme un motif strict") — 200 et 257 (famille "(N PC)"/poids+pièces mélangés), et
1006, 1046 (format différent, plus simple : "colis 5kg - PRECO 12J", "Colis X6l - PRECO 12J").
Dans les 4 cas, la valeur finale (Unité de commande) est déjà correcte, confirmée par le ratio —
aucune n'est une incohérence réelle, seule la formulation du commentaire est moins soignée qu'un
motif reconnu proprement. Non corrigé ici (purement cosmétique, pas une erreur de valeur) — à
reprendre séparément si demandé.

### 97. Unité de référence 'PC' + Unité de commande déjà 'KG' signalée à tort comme incohérente, alors que le ratio confirme exactement le prix au kg via le poids d'une pièce (même famille que la règle n°95, mais pour un Conditionnement reconnu par un motif strict)

Signalé par l'utilisatrice le 2026-11-30, fichier LOIRET ligne 237 : "Galette sarrasin jambon
fromage 120g", Unité de référence 'PC', Prix de référence 2,12€ (par pièce), Poids à l'unité de
référence déjà rempli à 0,12 kg, Unité de commande déjà 'KG', Prix de commande 17,65€/kg. Message
exact de l'utilisatrice : "o preço da peça é 2.12 e isso equivale a 120g, logo o valor do quilo
esta certo, se isso é como queremos não sei, mas errado não está" — 2,12 ÷ 0,12 = 17,667€/kg,
cohérent à 0,1% près avec les 17,65€ déjà écrits. Le moteur signalait pourtant une incohérence et
renommait l'Unité de commande vers 'CARTON'.

Cause : même famille que la règle n°95 (prix au kg confirmé par l'inverse du poids d'une pièce),
mais ici le Conditionnement ("ct x 20 pc 120 g") EST reconnu par un motif strict
(`RE_CONTENANT_PUIS_MULT_PC`) — la ligne est donc interceptée plus tôt, par
`piece_carton_candidats` (dans `audit_general.py`/`audit_general_commentaires.py`), AVANT de
jamais atteindre le moteur partagé où la règle n°95 a été corrigée. La logique de
`piece_carton_candidats` ne savait tester le ratio que contre deux lectures : le nombre de pièces,
ou le poids TOTAL du conditionnement (règle existante) — jamais contre l'inverse du poids d'UNE
pièce, pertinent uniquement quand l'Unité de commande est déjà 'KG'/'L'.

Corrigé en ajoutant un 3e test, au même endroit que celui du poids total : si l'Unité de commande
est déjà 'KG'/'L' (même base que le poids trouvé) ET que le ratio correspond à 1 ÷ poids_piece
(à la tolérance standard près), rien n'est changé ni signalé — le signal `ratio_pc_deja_confirme`
(règle n°96) est posé pour que la vérification finale ne rajoute pas non plus d'avertissement.
Décision métier explicitement laissée ouverte (comme pour la règle n°87, BIDON/SACHET) : ce
correctif n'affirme PAS que 'KG' est le "bon" choix définitif, seulement qu'il n'est pas faux —
la question de savoir si l'Unité de commande devrait un jour devenir 'PC' reste en attente d'une
décision métier externe.

Validé : diff cellule à cellule avant/après sur les 7 fichiers réels de `pret_pour_audit/` + le
fichier réel LOIRET complet, les deux moteurs séparément — **aucune des 7 fichiers de référence
ne change**. Sur LOIRET : seule la ligne 237 change (4 cellules au total, 2 par moteur) — l'Unité
de commande revient de 'CARTON' (forcé à tort) à 'KG' (son origine, déjà correcte), le
signalement sur le Prix de commande disparaît. Aucune autre ligne touchée : ce motif précis
(Conditionnement reconnu + Unité de commande déjà kg/L cohérente avec l'inverse du poids d'une
pièce) n'existe nulle part ailleurs dans les 8 fichiers testés. Les 3 suites de non-régression
passent sans changement de total. Docker reconstruit, HTTP 200 vérifié.

### 98. Prix de commande couvrant un SOUS-niveau du conditionnement (une pièce individuelle, un sachet/barquette intermédiaire, ou un format "NxQTÉ" sans récipient nommé) signalé à tort comme incohérent, alors qu'il correspondait déjà exactement à ce sous-niveau — plusieurs formats de Conditionnement jamais reconnus ou mal interprétés

Signalé par l'utilisatrice le 2026-12-01, fichier LOIRET, plusieurs lignes à la fois : "na linha
252 o valor equivale a 2,5kg que é justamente o st ou seja sachet, Linha 258 tambem é o preço do
sachet 50 pc 40g ou seja 50 peças de 40g, totalizando 2kg, precisamente o ratio encontrado, 261 o
ratio corresponde exatamente ao carton ou seja 3 * 2kg, linha 263 o ratio é 10, a unica coisa é que
esta 10k, acho que aqui poderia ser corrigido automaticamente para 10kg, e tudo bem o C ser
sinalizado pois nao tem em lugar nenhum, a mensagem nas linhas 264-266 e 268 com o conditionnement
nao deveriam aparecer, pois acho que tenho que tirar por enquanto a obrigaçao do preço de commande
significar o todo, nesse caso ele diz a piece que é o que esta em gramas, entao parece ok, a
mensagem deveria ser se nao parte nem com a parte ou com o todo, e omesmo esta acontecendo em 267,
mas aqui a mensagem nao esta em condicionnement mas no preço, mas é a mesma coisa". Demande
explicite de principe, généralisée à tout le fichier : **le Prix de commande n'est plus supposé
représenter obligatoirement le conditionnement ENTIER** — il peut tout aussi bien représenter une
seule pièce, ou un sous-niveau intermédiaire (sachet/barquette), et un signalement n'est justifié
que si le ratio ne correspond NI à la pièce, NI au sous-niveau, NI au total.

Quatre causes racines distinctes, derrière les mêmes symptômes :

1. **Format "NxQTÉ" sans aucun récipient nommé** (ex: '40x250g', '6x2kg') : `determine_base_et_
   quantite()` renvoyait bien la quantité TOTALE (via `motor.RE_DOUBLE`), mais rien ne testait
   ensuite si l'Unité de commande désignait en réalité une seule pièce (déjà 'PCE'/'PC'/'PIECE'/
   'UNITE') — le garde-fou existant qui divise `quantite` par N dans ce cas (catalogue n°88/90)
   exigeait un `mot` (récipient nommé) non vide, absent par construction dans ce format. Rows
   264-268 du fichier LOIRET (+ ~30 autres lignes de la même section beurre/fromage une fois le
   correctif généralisé, ex. lignes 299-429).
2. **Triple imbrication avec un VRAI sous-compte au niveau intermédiaire** (N1 > 1, ex: 'CT X 4 ST
   X 50 PC 40 G', 'CT X 2 BQ X 25 PC 50 G') : volontairement EXCLUE de `RE_CONTENANT_TRIPLE_PUIS_
   MULT_PC` (règle n°94, qui n'accepte que N1 = 1) faute, à l'époque, d'une prise en charge dédiée
   — ces lignes (220, 258) tombaient dans le repli en texte libre `reconsidere_prix_inexplique`,
   qui ne retenait que le poids d'UNE pièce (ex: 40g) comme s'il s'agissait du total, ratant la
   bonne lecture (50 pièces × 40g = 2kg par sachet, confirmé par le ratio).
3. **Sous-niveau nommé explicitement 'sachet'/'st' dans le motif lui-même**
   (`RE_CONTENANT_PUIS_MULT_SACHET`, ex: 'ct x 2 st x 2.5 kg') : déjà détecté comme plausible
   (catalogue antérieur), mais seulement signalé "à vérifier" — alors que le mot sous-jacent EST
   toujours 'sachet' par construction du motif, une Unité de commande déjà 'SACHET'/'ST' le
   confirme donc TOTALEMENT, sans ambiguïté réelle (ligne 252).
4. **Format bare "NxQTÉ" avec un "k" sans le "g"** (faute de frappe, ex: '1x10k' pour '1x10kg',
   ligne 263) : "k" seul n'était reconnu par aucun motif de quantité (`_UNITES_REGEX` ne connaît
   que "kg"/"kilo"/"g"/etc.), donc tout le Conditionnement restait non reconnu malgré un ratio
   (10.0) qui confirmait exactement cette lecture.
5. **Double imbrication avec un récipient intermédiaire autre que 'sachet'** (ex: 'CT X 3 BQ X 2
   KG' — un carton de 3 barquettes de 2 kg chacune) : `RE_CONTENANT_PUIS_MULT_SACHET` n'acceptait
   que 'st'/'sachet(s)' à cette position, aucun motif ne reconnaissait les AUTRES récipients
   (barquette, pot, etc.) dans ce rôle — le Conditionnement restait non reconnu, tombant dans le
   même repli en texte libre défaillant que la cause 2 (ligne 261).

Corrections apportées, dans `audit_general.py` ET `audit_general_commentaires.py` :

- Nouveau motif `RE_CONTENANT_PUIS_MULT_SOUS_CONTENANT` : généralise `RE_CONTENANT_PUIS_MULT_
  SACHET` à N'IMPORTE QUEL récipient déjà connu (pas seulement 'st'/'sachet') au niveau
  intermédiaire — couvre la cause 5.
- Nouveau motif `RE_CONTENANT_TRIPLE_PUIS_MULT_PC_SOUS_NIVEAU` : même format que `RE_CONTENANT_
  TRIPLE_PUIS_MULT_PC` (règle n°94), mais avec N1 > 1 ET le mot intermédiaire capturé (pas
  ignoré) — couvre la cause 2.
- `determine_base_et_quantite()` enregistre ces deux nouveaux motifs (quantité TOTALE renvoyée,
  comme les motifs existants).
- Logique consommatrice (le bloc principal de `determine_base_et_quantite`) généralisée à trois
  lectures possibles du même ratio, chacune bypassant silencieusement le renommage générique de
  l'Unité de commande (qui serait trompeur dans les deux derniers cas) :
  - **Pièce individuelle** : Unité de commande déjà 'PCE'/'PC'/'PIECE'/'UNITE' — `quantite` est
    divisée par le nombre total de pièces (N, ou N1×N2 pour le format triple), que le
    Conditionnement nomme ou non un récipient extérieur (couvre les causes 1 et 2).
  - **Sous-niveau intermédiaire** : Unité de commande déjà égale au mot intermédiaire capturé
    (ex: 'SACHET') — `quantite` divisée par N1 seulement (couvre la cause 2, lecture alternative).
  - **Récipient extérieur entier** : inchangé (comportement par défaut), désormais aussi
    atteignable pour la cause 5 une fois le Conditionnement reconnu.
- Cas 'sachet' déjà nommé explicitement dans le motif (cause 3) : l'ancien signalement "à
  vérifier" devient une confirmation silencieuse quand l'Unité de commande est déjà 'SACHET'/
  'ST'.
- "k" (sans "g") accepté comme synonyme de "kg", mais **UNIQUEMENT** dans `motor.RE_DOUBLE`
  (format bare 'NxQTÉ' du Conditionnement) — PAS dans `_UNITES_REGEX` lui-même, qui est partagé
  avec des motifs scannant la DÉSIGNATION fournisseur (`RE_LIBRE`, `RE_QUANTITE_DESIGNATION`) :
  ce même fichier LOIRET y écrit des poids comme '3K1' (= 3,1 kg, 'K' sert de séparateur
  décimal, pas d'unité) — une première version de ce correctif, qui ajoutait "k" partout,
  cassait la ligne 317 ('BRIE 24% LP 3K1', lu à tort comme "3 kg" au lieu de 3,1 kg) ; trouvé en
  validant, corrigé en restreignant "k" au seul `motor.RE_DOUBLE`.

Décision explicite de l'utilisatrice, à respecter telle quelle : le Prix de commande n'a plus À
représenter obligatoirement le conditionnement entier — un signalement ne reste justifié que si
AUCUNE des trois lectures (pièce, sous-niveau, total) ne colle au ratio observé.

Validé : avant/après cellule à cellule sur les 7 fichiers réels de `pret_pour_audit/` + le fichier
réel LOIRET complet, les deux moteurs séparément — **aucun des 7 fichiers de référence ne
change** (totaux inchangés dans les deux fichiers de test). Sur LOIRET : 40 lignes affectées (81
cellules au total dans les deux moteurs), **toutes** des faux signalements qui disparaissent
(confirmé ligne par ligne : le ratio recalculé correspond exactement, à la tolérance standard
près, à la lecture retenue) — zéro nouveau signalement introduit. Seule exception cosmétique :
ligne 261, Unité de commande uniformisée en silence de 'C' vers 'CARTON' (abréviation déjà
reconnue, comportement établi — catalogue n°83/84 — désormais atteint pour cette ligne une fois
son Conditionnement reconnu). Les 3 suites de non-régression passent sans changement de total.
Docker reconstruit, HTTP 200 vérifié.

### 99. "- PRECO Nj" (délai de livraison) cassait silencieusement ~168 lignes du fichier LOIRET ; formats "N1xN2<comptage>"/"NxN2<contenant>" sans récipient nommé jamais reconnus ; Unité de référence à la pièce déjà cohérente via son poids forcée à tort vers KG

Signalé par l'utilisatrice le 2026-12-01, fichier LOIRET, lignes 271 à 315 puis élargi à tout le
fichier : "linha 271, na parte de comentarios nao é obrigatorio que o 6x1L vire lot, e o carton
esta ok ser embalagem de grupo... linha 272, a divisao da 6 e isso significa que é o
multiplicador de peças, logo nesse caso a unite BPU teria que ser piece... na linha 273 o ratio
ta certo, a unite bpu ta certa... nas linhas 279-291 o ratio nao da exato mas esta dentro dos 3%
e esta certo o piece unite bpu... quando a multiplicacao dos numeros presentes em
conditionnement dar o valor do ratio esta ok a unite de commande ser C ou carton".

Quatre causes racines, découvertes en creusant ces exemples :

1. **"- PRECO Nj"** (délai de préavis de commande en jours, ex: '1x5kg - PRECO 5J') : une simple
   annotation de délai de livraison, mais sa seule présence en fin de Conditionnement cassait
   TOUS les motifs propres (ancrés avec `$`), forçant **~168 lignes sur ~1060** du fichier
   LOIRET dans le repli en texte libre, nettement moins fiable. Jamais remarqué jusqu'ici car
   chaque ligie individuelle semblait juste "un format non standard de plus".
2. **Format "N1 x N2 <mot de comptage>" sans récipient nommé devant** (ex: '12x8portions',
   '6x1piece') : `piece_carton_candidats()` exigeait déjà un mot de `_MOTS_REGEX` au tout début
   (`RE_CONTENANT_NX_M_PIECES`) — sans lui, ces lignes tombaient dans le moteur partagé, qui
   forçait à tort l'Unité de référence vers 'KG' via un poids par pièce lu dans la Désignation
   fournisseur, alors que le ratio confirmait déjà directement N1, N2, ou N1×N2 (la pièce reste
   la bonne unité). Lignes 273, 279-291 notamment (et bien d'autres une fois combiné avec la
   cause 1 : "12x1lot - PRECO 3J", etc.)
3. **Format bare "NxQTÉ" (ligne 272, sans récipient nommé)** : déjà reconnu pour la quantité
   TOTALE, mais jamais testé contre N seul — alors que le ratio pouvait confirmer que le prix de
   référence était déjà celui d'UNE pièce du lot (sous-paquet), pas du total.
4. **Unité de référence déjà 'PC'/'pièce', poids (E) déjà rempli, Unité de commande déjà dans
   la même base (kg/L) que le Conditionnement** : le bloc générique de `determine_base_et_
   quantite()` forçait la conversion de D vers cette base SANS JAMAIS vérifier si le prix était
   déjà cohérent via ce poids connu (Prix de référence ÷ E ≈ Prix de commande) — même famille
   que les règles n°95/97, mais ce bloc-ci ne la vérifiait pas du tout. Lignes 905/906/909/
   918/921/923 (révélées par la levée de la cause 1 sur ces mêmes lignes).

Corrections, dans `audit_general.py` ET `audit_general_commentaires.py` :

- `nettoie_conditionnement()` retire désormais "- PRECO Nj" (nouveau `RE_PRECO`), comme elle le
  faisait déjà pour "SV"/"KRAFT".
- Nouveau motif `RE_PIECES_NX_M_SANS_CONTENANT` ("N1 x N2 <mot>", sans récipient nommé devant,
  mot de comptage EXCLUANT les unités de poids/volume ET les vrais récipients connus — ceux-ci
  restent gérés par les motifs dédiés existants) enregistré dans `piece_carton_candidats()`.
- `motor.RE_DOUBLE` (format bare 'NxQTÉ') ajouté à la liste des motifs testés dans la règle du
  "ratio entier confirme un sous-paquet" (catalogue antérieur), pour couvrir la ligne 272.
- Nouveau garde-fou en tête du bloc `determine_base_et_quantite`-consommateur : si D est déjà
  'PC'/'pièce'/'unité' avec un poids (E) déjà rempli, et que l'Unité de commande est déjà dans
  la même base que le Conditionnement, et que Prix de référence ÷ E ≈ Prix de commande (à la
  tolérance standard près) : rien n'est changé ni signalé — couvre les lignes 905/906/909/
  918/921/923.
- "LOT DE N" (déjà proposé quand aucun récipient n'est nommé et que le ratio confirme un compte
  de pièces) n'est plus proposé quand l'Unité de commande ACTUELLE est déjà une abréviation
  reconnue d'un vrai récipient de groupage (ex: 'C' pour 'carton', via `abrege_deja_ecrit_
  resolu`) — ce n'est alors pas une unité vague à préciser, juste une autre façon, déjà
  correcte, de nommer l'emballage groupé. Corrigé aux DEUX endroits où "LOT DE N" était proposé
  (le bloc générique `determine_base_et_quantite`, ligne 271 ; et `piece_carton_candidats`,
  lignes 273/279-291). Effet de bord découvert en validant sur le fichier de référence MDC_
  IMPORT_MARCHE (lignes 55/56, Unité de commande déjà 'BQT') : l'ancien comportement masquait un
  vrai écart ('BQT' ne correspond pas à 'pot', mentionné dans la Désignation de la ligne 55)
  derrière le renommage forcé — ce vrai écart est maintenant signalé (ligne 56, dont la
  Désignation ne nomme aucun récipient, redevient silencieuse).
- Correction cosmétique en passant : le message "ratio ne correspond à aucun candidat" affichait
  le repr Python brut de la liste de candidats (ex: "indique [12, 1, 12] pièce(s) possibles")
  depuis que ce format bare est reconnu — reformaté en "12, 1 ou 12" (doublons retirés).

Décision explicite de l'utilisatrice, reprise ici : le Prix de commande n'a pas À représenter
obligatoirement le conditionnement entier — une pièce individuelle ou un sous-niveau sont des
lectures tout aussi valables, confirmées par le ratio.

Validé (1ère partie) : avant/après cellule à cellule sur les 7 fichiers réels de
`pret_pour_audit/` + le fichier réel LOIRET complet, les deux moteurs séparément. **Aucun
changement de valeur sur les 7 fichiers de référence** — seule MDC_IMPORT_MARCHE a un changement
de COMPORTEMENT réel (lignes 55/56, voir ci-dessus), TOTAUX/TOTAUX_CELLULES mis à jour dans les
deux fichiers de test (groupement 1-5/commun n'ont qu'un changement cosmétique de texte, mêmes
cellules, mêmes totaux). Sur LOIRET : 563 cellules changées au total ; très grande majorité des
signalements qui disparaissent (faux positifs supprimés) ou se reformulent plus précisément ;
une poignée de nouveaux signalements, tous vérifiés manuellement comme des incohérences RÉELLES
déjà présentes dans les données sources, invisibles jusqu'ici à cause de la cause 1 (ex: lignes
998-1011/1043, écarts Sac/Carton/Barquette vs ratio réel ; lignes 378-426, "NxM lot" ne
correspondant à aucun nombre de pièces simple). Les 3 suites de non-régression passent. Docker
reconstruit, HTTP 200 vérifié.

**Suite (même jour) — traitement des lignes 294/312/315**, laissées en suspens ci-dessus :

Deux causes supplémentaires, découvertes en creusant ces trois lignes :

6. **Conditionnement bare "N1 x N2 <récipient CONNU>" SANS aucun poids** (ex: '6x1barquette',
   '8x1sachet'), où le récipient nommé est EXACTEMENT celui déjà écrit en Unité de référence
   (D='BARQUETTE'/'SACHET') : ni `piece_carton_candidats()` (qui exige D déjà 'PC'/'pièce'/
   'unité') ni `determine_base_et_quantite()` (qui exige un poids/volume en fin de motif,
   absent ici) ne reconnaissaient ce format — il tombait dans le moteur partagé, qui forçait à
   tort D vers 'KG' via un poids par pièce lu dans la Désignation fournisseur. Lignes 294, 312,
   et une 3e occurrence trouvée en validant (ligne 353, "Tranche raclette", '16x1barquette').
7. **Poids à l'unité de référence (E) rempli depuis la Désignation fournisseur SANS jamais
   vérifier si la Désignation de l'article donne un poids DIFFÉRENT** : deux branches du
   consommateur de `piece_carton_candidats` (candidat_ok == total_pieces, et candidat_ok == 1)
   faisaient systématiquement confiance à la première source qui donnait un nombre exploitable,
   sans jamais comparer à l'autre source. Ligne 315 : Désignation de l'article '...450g' contre
   Désignation fournisseur 'RICOTTA 12% 250G' — un désaccord réel, jamais signalé, E rempli à
   0,25 kg en silence alors que l'autre source disait 0,45 kg.

Corrections :

- Nouveau motif `RE_CONTENANT_UNIQUE_SANS_POIDS` ("N1 x N2 <récipient>", bare, sans poids) : si
  le récipient capturé correspond EXACTEMENT (normalisé) à l'Unité de référence d'origine ET que
  le ratio Prix commande ÷ Prix référence ≈ 1, D devient 'PC' (le produit est vendu/payé au
  récipient entier), L est uniformisé vers le récipient si besoin (silencieusement si déjà une
  abréviation reconnue), mais **E n'est volontairement PAS rempli** (aucun poids fiable n'est
  disponible depuis ce seul motif — mieux vaut laisser vide que deviner). Pas de renommage de L
  vers le récipient précis quand l'Unité de commande désigne déjà, en synonyme, la même
  catégorie générique que le nouveau D (ex: 'PCE', catégorie 'pc') : D devient 'PC' générique,
  L n'a pas à devenir plus précis que D lui-même (ligne 312 : L reste 'PCE', pas renommé en
  'SACHET').
- Dans les deux branches citées en cause 7 : comparaison du PREMIER nombre trouvé dans chaque
  source (`motor.extraire_quantite_designation`, pas le dernier utilisé pour la valeur
  elle-même) — si les deux s'accordent (à la tolérance standard de 3 % près), on remplit E comme
  avant ; si elles désaccordent, on NE remplit RIEN et on signale le désaccord explicitement sur
  D. Le choix du PREMIER nombre (plutôt que le dernier, utilisé pour l'extraction) est
  déterminant : comparer les DERNIERS nombres de deux sources différentes donnait de faux
  désaccords dès qu'une seule des deux détaillait en plus un poids total après le poids par
  pièce (ex: Désignation '...720GX10' seule, contre Désignation fournisseur '...720GX10/7,2KG',
  où le 7,2kg est justement le total DÉJÀ EXPLIQUÉ par ce même 720g — pas un désaccord) — trouvé
  en validant, cette première version cassait ce cas réel sur 5 des 7 fichiers de référence
  ET sur le fichier groupement commun (ligne 996, cas symétrique : 'BISCUIT COMMINGEOIS 170G'
  contre Désignation fournisseur '...(100) 1.25KG', un VRAI désaccord cette fois — 170g par
  biscuit impliquerait 17 kg pour 100, pas 1,25 kg).

Validé (2e partie) : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux
moteurs séparément. **groupement commun change réellement** (règle n°99 suite) : ligne 996,
Poids à l'unité de référence ne se remplit plus en silence (désaccord réel entre les deux
sources) — TOTAUX/TOTAUX_CELLULES mis à jour ((744, 1280) → (743, 1279) ;
937 → 936). Les 6 autres fichiers de référence inchangés. Sur LOIRET : 27 cellules changées —
294/312/353 (nouvelle famille reconnue, D devient 'PC' sans alerte), 315/323/327 (désaccord
Désignation/Désignation fournisseur signalé au lieu d'un remplissage silencieux arbitraire,
vérifié manuellement sur chacune des trois). Les 3 suites de non-régression passent. Docker
reconstruit, HTTP 200 vérifié.

### 100. Moteur partagé : Unité de référence et Unité de commande physiquement incompatibles (kg vs L) — le côté déjà correct était coloré/commenté comme "uniformisé" même quand il n'avait pas changé

Signalé par l'utilisatrice le 2026-12-01, fichier LOIRET lignes 274/277/278 : "o que exatamente
você implementou para as linhas 274,277,278 pois o comentário da unidade de comando parece
estranho, não seria o caso de avaliar qual é a justa e nesse caso por exemplo assinalar somente
unidade de referência que foge de tudo que tem a ver com o formato do produto". Trois lignes de
crème (liquide ou liée), Unité de référence 'KG' (faux, le produit est liquide), Unité de
commande déjà 'L' (juste, cohérent avec le Conditionnement "5x1L"/"6x1L"), Prix de référence =
Prix de commande. Le message affiché sur les DEUX colonnes disait "Les deux unités sont
uniformisées" — alors que seule D avait réellement besoin de changer, L était déjà correcte.

Cause : dans le moteur partagé (`first_scripts/first_attempt_v2_prototype.py`, "Priorité 0 :
D et L physiquement incompatibles", fonction `traite_ligne`), les trois branches de ce cas
(récipient nommé + ratio ≈ 1 ; "N x 1kg/1L" → LOT DE N ; cas générique) coloraient et
commentaient systématiquement LES DEUX côtés (`couleur_d`/`couleur_l`, avec le même texte
`commentaire_d`/`commentaire_l`), sans jamais vérifier si `nouveau_d`/`nouveau_l` avait
réellement été posé pour chacun. Code pré-existant, pas touché lors des règles 95/97/98/99
(qui portaient sur d'autres parties du moteur) — resurgi visible sur ces lignes une fois le
Conditionnement correctement lu par ailleurs.

Corrigé dans les trois branches : calcul explicite de `d_change`/`l_change` (le côté change
réellement ou non), et coloration/commentaire posés SEULEMENT pour le(s) côté(s) qui change(nt).
Quand seul un côté change, le texte le dit explicitement ("l'unité de commande/référence était
déjà correcte, elle n'est pas modifiée") au lieu de prétendre que les deux ont été uniformisés.

Validé : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux moteurs
séparément. **MDC_IMPORT_MARCHE change réellement** (lignes 142/143/145 : Unité de référence
déjà 'KG', faussement colorée "uniformisée" — ne l'est plus ; ligne 145 : le commentaire sur
l'Unité de commande devient explicite sur le fait que l'Unité de référence était déjà bonne) —
TOTAUX/TOTAUX_CELLULES mis à jour ((165, 673) → (165, 670) ; 696 → 693). Les 6 autres fichiers
de référence inchangés. Sur LOIRET : lignes 274/277/278 corrigées comme demandé (seule D est
colorée/commentée désormais, L reste intacte). Les 3 suites de non-régression passent. Docker
reconstruit, HTTP 200 vérifié.

### 101. Deux formats "NxN2<mot>" supplémentaires jamais reconnus : récipient CONNU avec Unité de référence déjà 'PC' (ratio = N1×N2) ; "lot" dont la taille n'est écrite que dans la Désignation fournisseur

Signalé par l'utilisatrice le 2026-12-01, fichier LOIRET : "linha 377, 379, 389, 393 etc... na
verdade tudo está correto, o ratio é exatamente o valor da multiplicação do conditionnement, e
logo o preço é por peça, pois note que tem pot como unidade e não kg... o caso 378, 380, 382,
383, 385 e outros parecidos é um pouco mais especial, ele mostra o preço de 12 lots, porém só da
pra saber que o lot tem 4 na designation fournisseur, tem vários desse tipo nesse arquivo".

Deux causes, toutes les deux des variantes du format bare "N1 x N2 <mot>" déjà généralisé en
partie par la règle n°99 (catalogue n°99, `RE_PIECES_NX_M_SANS_CONTENANT`) :

1. **Récipient CONNU (ex: 'pot') au lieu d'un mot de comptage générique, avec Unité de référence
   déjà 'PC'** (ex: '6x4pots', '12x4pots') : `RE_PIECES_NX_M_SANS_CONTENANT` exclut déjà
   volontairement les vrais récipients connus (voir règle n°99) — mais rien ne les reconnaissait
   NON PLUS quand l'Unité de référence était déjà à la pièce (contrairement à `RE_CONTENANT_
   UNIQUE_SANS_POIDS`, règle n°99 suite, qui ne couvrait que le cas où le récipient EST
   l'Unité de référence elle-même, ex: D='BARQUETTE'). La ligne tombait dans le moteur
   partagé, qui forçait à tort D vers 'KG' — alors que le ratio confirmait déjà exactement
   N1×N2 (le nombre total de récipients), D restant 'PC' à juste titre.
2. **"N x 1 LOT"** (ex: '12x1lot') : le "1" n'est qu'un compte de lots, pas la taille du lot —
   celle-ci n'est écrite NULLE PART dans le Conditionnement, seulement collée après le poids
   d'une pièce dans la Désignation fournisseur/de l'article (ex: '125GX4' → 1 lot = 4 pièces de
   125g). Le ratio (12 × 4 = 48) ne pouvait donc jamais être confirmé par le Conditionnement
   seul, menant au même forçage erroné vers 'KG'.

Corrections, dans `audit_general.py` ET `audit_general_commentaires.py` :

- `piece_carton_candidats()` reconnaît maintenant aussi le format bare "N1 x N2 <récipient
  connu>" (réutilise `RE_CONTENANT_UNIQUE_SANS_POIDS`, déjà défini pour la règle n°99 suite) —
  le récipient devient `mot_piece`, exactement comme pour tout autre format où un récipient est
  nommé (même traitement que 'CARTON 14 SACHETS DE 350 GR').
- `RE_PIECES_NX_M_SANS_CONTENANT` capture maintenant aussi le mot de comptage lui-même (3e
  groupe), pour distinguer "lot"/"lots" (une taille cachée) des autres mots génériques.
- Nouveau motif `RE_MULTIPLICATEUR_COLLE_DESIGNATION` ('125GX4') : quand le mot de comptage est
  "lot" et qu'aucun candidat ne confirme déjà le ratio, cherche ce motif dans la Désignation
  fournisseur puis l'article, vérifie que le poids collé correspond au poids d'une pièce déjà
  connu (colonne E, à la tolérance standard près — sinon ce nombre pourrait décrire tout autre
  chose), et teste le ratio contre N1 × (taille du lot trouvée). Si confirmé, le total de pièces
  est mis à jour en conséquence pour tout le reste du traitement (silencieux, comme tout autre
  format déjà reconnu).

Validé (1ère partie) : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux
moteurs séparément. **Aucun changement sur les 7 fichiers de référence**. Sur LOIRET : 200
cellules changées (100 par moteur) — 120 signalements supprimés (faux positifs : D forcé à tort
vers 'KG'), 0 nouveau signalement, 36 commentaires reformulés plus précisément. Parmi ceux-ci, 18
lignes (famille "récipient connu") voyaient en plus leur Unité de commande renommée de 'C' vers
'POT' — corrigé dans la 2e partie ci-dessous, suite au retour de l'utilisatrice.

**Suite (même jour)** — retour de l'utilisatrice : "o único problema é que agora você está
dizendo que deveria ser pots na unite de commande, mas na verdade pot é a piece e ela já está em
unite de commande, aproveitando isso, já aplique que todos os lugares com múltiplos produtos
dentro, e que não tem nome para essa multiplicação, se estiver c ou carton em unite de commande
você pode deixar como esta, e porque na linha 385 ainda tem o problema da quantidade?"

Deux corrections supplémentaires :

1. **Renommage de l'Unité de commande vers le mot de la PIÈCE** (ex: 'POT') **alors qu'aucun nom
   n'existe pour le REGROUPEMENT lui-même** (ex: '6x4pots' : 'pot' est la pièce individuelle, pas
   le nom du carton qui en contient 24) : la branche qui renomme L vers `mot_piece` (dans
   `piece_carton_candidats`, partagée avec d'autres formats déjà validés, ex: 'CARTON 14 SACHETS
   DE 350 GR') ne vérifiait pas si l'Unité de commande ACTUELLE était déjà une abréviation
   reconnue d'un AUTRE récipient de groupage valable (ex: 'C' pour 'carton'). Corrigé : la
   simple uniformisation d'abréviation du MÊME récipient (ex: 'CT' → 'CARTON', déjà silencieuse)
   reste inchangée — seul un changement vers un récipient VRAIMENT différent (ex: 'C'/'CARTON'
   → 'POT') est maintenant bloqué, même garde-fou que pour "LOT DE N" (règle n°99).
2. **Ligne 385 toujours signalée malgré un ratio exact (48.0)** : le garde-fou de vraisemblance
   comparant le poids collé trouvé dans la Désignation fournisseur ('100GX4') au poids déjà
   connu (E = 0,09 kg) était trop strict (tolérance 3 %/10g, alors que l'écart réel ici est
   justement de 10g pile — raté par imprécision de virgule flottante en plus). Assoupli à 20 %
   (ce garde-fou n'est qu'une vraisemblance, la confirmation déterminante reste le ratio testé
   juste après) : deux Désignations peuvent légitimement arrondir le poids d'une pièce
   différemment (90g contre 100g annoncés pour le même flan).

Validé (2e partie) : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux
moteurs séparément. **Aucun changement sur les 7 fichiers de référence** (la simple
uniformisation d'abréviation déjà silencieuse, ex: ligne-type "ct x N pc X g" avec Unité de
commande 'C'→'CARTON', continue de fonctionner normalement — vérifié explicitement, c'est ce qui
avait régressé dans une 1ère version de ce correctif). Sur LOIRET : 38 cellules changées — les 18
lignes "récipient connu" gardent leur Unité de commande d'origine ('C') sans renommage vers
'POT' ; ligne 385 devient silencieuse. Les 3 suites de non-régression passent. Docker
reconstruit, HTTP 200 vérifié.

**Suite (même jour)** — retour de l'utilisatrice : "você não tirou as marcações de C quando tem
axb pieces, axb pots, axb lots. igual eu pedi, não?" Les 18 lignes "récipient connu" gardaient
bien leur 'C' intact (corrigé ci-dessus), mais une AUTRE vérification, indépendante, continuait
de les signaler séparément : "Unité de commande ('C') ressemble à une faute de frappe de 'L'" —
`verifie_unite_commande_etendue` compare le code 'C' (normalisé 'c') aux unités de base connues
('kg', 'l'...) à 1 lettre d'écart près, et 'c'/'l' ne diffèrent que d'une lettre, sans jamais
consulter la table des abréviations de récipients déjà reconnues (`ABREVIATIONS_CONTENANT_
RECONNUES`, où 'c' → 'carton').

Corrigé en posant le sentinel `ratio_pc_deja_confirme` (même mécanisme que la règle n°96) à
l'endroit précis où le renommage vers `mot_piece` est sciemment évité (ci-dessus, 2e partie) :
le ratio a déjà confirmé que ce regroupement entier (candidat_ok == total_pieces) est bien ce
qui est vendu, donc la passe finale de vérification n'a plus besoin de re-comparer l'Unité de
commande à autre chose. **Volontairement limité à ce cas précis** (pas un sentinel général pour
toute la fonction `piece_carton_candidats`) : une 1ère version, posant le sentinel sur le retour
final de la fonction entière, silençait aussi la ligne 55/56 du fichier de référence MDC_IMPORT_
MARCHE (catalogue n°99 : Unité de commande 'BQT' ne correspondant pas à 'pot' mentionné dans la
Désignation — un désaccord réel, indépendant du nombre de pièces, volontairement gardé visible)
— régression trouvée en validant, corrigée en ciblant le sentinel sur la seule branche concernée.

Validé (3e partie) : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux
moteurs séparément. **Aucun changement sur les 7 fichiers de référence** (ligne 55/56 de MDC_
IMPORT_MARCHE toujours signalée, comme voulu). Sur LOIRET : 18 cellules changées — les 18
lignes "récipient connu" n'affichent plus aucun signalement sur l'Unité de commande. Les 3
suites de non-régression passent. Docker reconstruit, HTTP 200 vérifié.

### 102. Ratio non confirmé par aucun format reconnu : message prudent avec suggestion plutôt que forcer la conversion vers KG ; Unité de commande déjà kg/L reconnue, seul le nom du récipient manquait ; conditionnement "NlotsxMpièces" collé jamais reconnu ; ratio confirmant un SOUS-groupe restait invisible quand l'Unité de référence était déjà 'PC'

Demandé le 2026-12-01, fichier LOIRET, 5 cas distincts observés par l'utilisatrice sur les
lignes 402/403, 422, 423 et 426 :

**a) Lignes 402/403/889/897 — ratio entier propre, mais rien (Conditionnement vide ou non
reconnu, Désignation muette) ne confirme NI n'infirme à quoi il correspond.** Exemple ligne 402 :
Unité de référence 'PC', Poids = 0,1 kg, Conditionnement vide, Désignation "Riz au lait... 100g",
Prix réf = 0,24€, Prix cmd = 2,88€ (ratio = 12,0). L'ancien code (branche `ur in ("unite",
"piece")` du moteur partagé, `first_scripts/first_attempt_v2_prototype.py`) forçait
silencieusement l'Unité de référence vers 'KG' dès qu'un ratio entier propre était trouvé — alors
que rien ne dit si ce "12" correspond à 12 pièces, et pas par exemple à un format de
conditionnement non reconnu. Demande explicite : "não achou nada em nenhum lugar que justifique
o ratio, somente coloque no preço de commande que não é possível saber exatamente ao que o preço
corresponde, e talvez coloque algo como 'provavelmente 12 pieces'". Corrigé en ajoutant, avant le
forçage KG existant, un nouveau cas qui laisse D intact et pose sur M (toujours affiché, jamais
filtré) un message prudent avec suggestion ("suggère probablement N pièces", ou "N kg" si
l'Unité de référence était déjà en kg/L) au lieu de modifier quoi que ce soit automatiquement.

**b) Ligne 423 — Unité de référence déjà correctement en KG, seul le nom du récipient en Unité
de commande manquait.** Conditionnement "1x1seau", Poids = 5 kg (déjà rempli), Prix réf =
2,895€, Prix cmd = 14,475€ (ratio = 5,0, confirme exactement le poids déjà connu). Unité de
commande = 'PCE' au lieu de 'SEAU'. L'ancien code ne traitait ce cas qu'en kg/L non reconnu
(générait un message "le prix de référence était en fait pour 5 kg" trompeur, puisque le poids
EST déjà correct). Ajouté dans `audit_general.py`/`audit_general_commentaires.py` (juste après le
cas "récipient unique sans poids" existant) un contrôle dédié : quand l'Unité de référence est
déjà kg/L, le Conditionnement nomme un récipient unique ("N1xN2<récipient>") et le ratio confirme
exactement le poids déjà rempli, l'Unité de commande est renommée vers ce récipient ('SEAU'),
rien d'autre n'est touché.

**c) Ligne 422 — format "NlotsxMpièces" collé (ex: "12lotsx4pièces") jamais reconnu.** Même
famille que la règle n°101 ("lot" dont la taille est cachée dans la Désignation fournisseur),
mais ici les DEUX nombres sont donnés directement dans le Conditionnement, sans qu'il faille
chercher dans la désignation. Nouveau regex `RE_LOT_X_PIECES` enregistré dans
`piece_carton_candidats`, donnant directement `[N1, N2, N1×N2]` — le ratio (4,0) est alors
reconnu comme le SOUS-groupe "N2" (4 pièces par lot), pas le total (48).

**d) Lignes 426 (+ 410/412 de la même famille, découvertes en validant) — même format "lot
caché" que la règle n°101, mais le ratio ne confirme que la TAILLE DU LOT seule, pas
Total_pieces × taille_lot.** Conditionnement "12x1lot", taille de lot (4) trouvée uniquement
dans la Désignation fournisseur ("115GX4"). L'ancienne recherche "lot caché" ne testait que
`ratio ≈ N1 × taille_lot` (48) ; étendue avec un `elif ratio ≈ taille_lot` (4 seul) qui route
vers la branche "SOUS-groupe" existante.

**Régression trouvée en validant (avant/après cellule à cellule) :** le signalement
"SOUS-groupe" (texte "le ratio... correspond à un SOUS-groupe... pas au nombre total") existe
depuis une règle antérieure et est posé sur `commentaire_d`/`couleur_d` — mais `audite_fournisseur`
n'affiche ce signalement QUE si D change réellement de texte (`d_differe`, pour éviter de marquer
une cellule qui n'a pas bougé). Or quand l'Unité de référence est déjà littéralement 'PC' (le cas
le plus courant), D ne change jamais — le signalement restait donc **invisible**, y compris pour
un cas PRÉEXISTANT retrouvé dans un fichier de référence réel (groupement 1, ligne 564 : "CARTON
DE 3 X 18 PIECES", ratio = 3, jamais affiché avant ce correctif). Corrigé en dupliquant ce
signalement sur `commentaire_m`/`couleur_m` (toujours affiché, jamais filtré par `d_differe`),
en plus de `commentaire_d` (qui reste affiché quand D change réellement).

Validé : appel direct de `traite_ligne_etendue` sur les 9 lignes réelles concernées (402, 403,
410, 412, 422, 423, 426, 889, 897) avec les valeurs exactes lues dans le fichier LOIRET —
comportement conforme à la demande dans chaque cas. Avant/après cellule à cellule sur les 7
fichiers réels + LOIRET, les deux moteurs séparément : **1 cellule affectée sur les fichiers de
référence** (groupement 1, ligne 564 — signalement préexistant rendu visible, voir ci-dessus,
TOTAUX mis à jour (173, 799) → (174, 800) / 756 → 757) ; sur LOIRET, 58 cellules changées
(complet + commentaires), conformes aux 4 cas (a-d) décrits ci-dessus. Les 3 suites de
non-régression passent. Docker reconstruit, HTTP 200 vérifié.

### 103. `categorie_commande` ne reconnaissait pas 'C'/'CARTON' comme un contenant connu : Unité de commande 'C' signalée à tort comme faute de frappe de 'L' dès que le Conditionnement décrit clairement plusieurs articles

Demandé le 2026-12-01, fichier LOIRET : "voce ainda nao tirou as mensagens para quando a unite
de commmande é C quando tem os casos que sao varias unidades dentro... tire o alarme para
quando a multiplicacao bate com o total dos numeros do conditionnement e claramente tem varias
itens dentro."

Cause racine : `CATEGORIES_COMMANDE` (moteur partagé, `first_scripts/first_attempt_v2_
prototype.py`) ne contenait aucune entrée pour 'c' — `categorie_commande('C')` renvoyait donc
littéralement 'c'. Dans `verifie_unite_commande_etendue`, le test de faute de frappe
(`_distance_un(cat, base)` contre 'kg'/'l'/'litre'...) s'exécute AVANT toute comparaison avec le
texte du Conditionnement — 'c' et 'l' ne différant que d'une lettre, TOUTE ligne avec Unité de
commande 'C' non protégée par ailleurs (`ratio_pc_deja_confirme`) était signalée "ressemble à
une faute de frappe de 'L'", y compris quand le Conditionnement décrit clairement plusieurs
articles ('12x1lot', '6x4pieces'...). 52 lignes (et plus, voir ci-dessous) du fichier LOIRET
concernées.

Corrigé en ajoutant `"c": "carton"` à `CATEGORIES_COMMANDE` — `cat` devient alors 'carton',
passe le test de faute de frappe (trop différent de kg/L) et rejoint la comparaison normale avec
les mots du Conditionnement/de la Désignation.

**Effet de bord trouvé en validant** : un Conditionnement contenant littéralement le mot
'carton' (ex: ligne 108, "Carton de 6 x 1 pièce") faisait auparavant échouer le test de faute de
frappe (ok=False), ce qui déclenchait — comme sous-produit, pas intentionnellement — l'
uniformisation silencieuse existante 'C' -> 'CARTON' dans `audite_fournisseur`. Une fois `cat`
reconnu comme 'carton' dès le départ, la comparaison renvoie directement "cohérent" (ok=True) et
cette uniformisation n'était plus jamais atteinte, laissant la cellule à 'C' au lieu de
'CARTON'. Corrigé en sortant ce test d'uniformisation du `if not ok:` (il ne dépendait déjà que
du Conditionnement, pas du résultat de `verifie_unite_commande_etendue`) — testé AVANT l'appel à
cette fonction dans `audit_general.py` (pas nécessaire dans `audit_general_commentaires.py`, qui
n'écrit déjà jamais cette valeur silencieusement, seulement en commentaire).

**2e effet de bord, trouvé en validant contre MDC_IMPORT_MARCHE (régression potentielle)** :
quand le Conditionnement ne nomme AUCUN récipient physique (ex: '6x1piece', '1x12pièces') et que
le ratio confirme exactement le nombre total de pièces, la règle existante (catalogue n°99)
laisse déjà l'Unité de commande 'C' intacte (elle est déjà une abréviation reconnue d'un
groupage valide) — mais sans jamais poser `ratio_pc_deja_confirme`, donc la vérification finale
indépendante (`verifie_unite_commande_etendue`) revenait quand même dessus et la signalait (avec
le nouveau message plus juste, mais toujours un signalement en trop). Ajouté un `elif` posant ce
sentinel, **limité à 'C'/'CT'/'CARTON' explicitement** (pas à toute abréviation reconnue en
général) : un carton générique de plusieurs articles est toujours accepté dans ce cas précis,
mais une abréviation plus précise ('BQT' pour barquette) peut légitimement entrer en conflit
avec un autre mot trouvé dans la Désignation — exactement le cas déjà validé du fichier
MDC_IMPORT_MARCHE lignes 55/56 ('BQT' vs 'pot' mentionné dans la Désignation, catalogue n°99),
qui doit rester signalé. Une version limitée à "toute abréviation reconnue" silençait aussi ces
deux lignes — régression trouvée et corrigée en validant avant commit.

Validé : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux moteurs
séparément. **Aucun changement sur les 7 fichiers de référence** (MDC_IMPORT_MARCHE lignes 55/56
toujours signalées, confirmé par appel direct). Sur LOIRET : le faux signalement "faute de
frappe de L" disparaît pour les lignes où le Conditionnement décrit clairement plusieurs
articles ; parmi les lignes où un signalement subsiste (Conditionnement décrivant un
SOUS-groupe seulement, ou prix manquant), le message devient plus juste ("ne correspond pas au
type de contenant décrit...") au lieu de la fausse accusation de faute de frappe. Les 3 suites
de non-régression passent. Docker reconstruit, HTTP 200 vérifié.

### 104. Règle "même unité + même prix = accepté tel quel" (n°85/90/91) ne protégeait que l'Unité de commande et les prix, jamais l'Unité de référence elle-même, et ne bloquait pas la vérification finale indépendante

Demandé le 2026-12-01, fichier LOIRET : "Porque na 624,625 e nas linhas a partir de 629-662 que
fala que o preço deveria ser quilo, se as duas unidades sao iguais e os preços iguais, porque
voce diz que deveria ser quilo? nao faz sentido." + "linhas 673-677 dica pedindo para mudar para
L sem ter nenhuma razao" + "linhas 755-759 fala que tem que ser colis mas nao esta segundi a
regra que se o ratio é um e as unidades sao iguais nao deveria aparecer esse problema."

La règle `memes_unites` (`audit_general.py`/`audit_general_commentaires.py`, dans
`traite_ligne_etendue`), ajoutée le 2026-11-30 pour accepter "n'importe quelle unité, si les
deux côtés (D et L) sont identiques ET les deux prix (K et M) sont identiques", ne réinitialisait
QUE L/K/M quand elle se déclenchait — l'Unité de référence (D), elle, continuait sa propre
conversion forcée (vers KG/L, ou vers 'PC' si ce n'est pas une valeur BPU valide) comme si rien
n'avait été décidé. Exemples réels : lignes 624/625/629-662 (D='Colis'/'BOITE', L identique,
K=M, forcé vers 'KG' quand même) ; lignes 673-677 (idem, forcé vers 'L').

En plus, cette règle ne posait jamais `ratio_pc_deja_confirme` : la vérification finale
indépendante de l'Unité de commande (`verifie_unite_commande_etendue`), qui ne connaît que le
texte du Conditionnement/de la Désignation, pas cette décision déjà prise, revenait dessus et
renommait quand même L vers le mot de récipient trouvé dans le Conditionnement — lignes 755-759
('BTL', ratio=1, renommé en 'CARTON' d'après 'Colis de 12 bouteilles', alors que le ratio=1
confirme déjà que c'est vendu à la bouteille, pas au colis de 12).

Corrigé en étendant le bloc `memes_unites` : il réinitialise maintenant aussi D (`nouveau_d`/
`couleur_d`/`commentaire_d`) et pose `ratio_pc_deja_confirme = True`.

**Régression trouvée en validant (1ère version)** : réinitialiser D sans condition annulait
AUSSI la normalisation purement orthographique silencieuse (sans couleur, ex: 'PIECE'/'pièce'/
'UNITE' -> 'PC', même catégorie) qui n'a rien à voir avec cette décision — trouvé sur Base
article groupement 3 (lignes 67-70/74) et MDC_IMPORT_MARCHE (lignes 235-243). Corrigé en ne
réinitialisant D que si une couleur avait réellement été posée (`resultat.couleur_d is not
None`).

**2e régression trouvée en validant** : réinitialiser D dès qu'une couleur est posée touchait
AUSSI une règle différente et toujours valable (plus haut dans la même fonction) : l'Unité de
référence écrite comme un mot de récipient libre ('SEAU', 'SAC', 'BOCAL', 'FLACON'...) n'est de
toute façon JAMAIS une valeur BPU acceptée, et doit devenir 'PC' même quand elle est identique à
l'Unité de commande avec un prix identique — trouvé sur de nombreuses lignes du fichier LOIRET
(439/522/542/562/582/602/665/705/725/765/785/805/845). Corrigé en excluant aussi le cas où
`resultat.nouveau_d == "PC"` de la réinitialisation.

Validé : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux moteurs
séparément, à chaque itération du correctif (3 versions). **Aucun changement sur les 7 fichiers
de référence** (vérifié aux 3 étapes). Sur LOIRET : les lignes 624/625/629-662/673-677/755-759
ne sont plus forcées vers KG/L/CARTON alors que D=L et K=M, les lignes 439/522/542/etc.
restent forcées vers 'PC' comme avant (règle différente, non concernée). Les 3 suites de
non-régression passent. Docker reconstruit, HTTP 200 vérifié.

### 105. Format de boîte de conserve abrégé ('B5/1', 'B3/1'...) jamais reconnu comme équivalent à 'BOITE N/M' ; code historique 'boîte A10' jamais mappé à son format normalisé '3/1'

Demandé le 2026-12-01, fichier LOIRET (feuille "BPU - LOT 1", lignes 442-470, 731-843) : "Sobre
o formato B5/1, b3/1... se tem no conditionnement ele deve ser mapeado e equivalente a boite 5/1
etc, e lembre que boite a10 é o mesmo que boite 3/1 e entao b3/1."

Confirmé sur données réelles : Unité de référence ET Unité de commande déjà écrites sous forme
abrégée ('B5/1', 'B3/1', 'B4/4'...), Conditionnement écrivant le mot complet ('boîte 5/1'), ou
le code historique de conserverie 'boîte A10' (lignes 443/444, confirmé par l'utilisatrice
équivalent à '3/1'). Deux symptômes :
- D ('B5/1') tombait dans le garde-fou final du moteur partagé ("Unité de référence inhabituelle
  — non convertie automatiquement"), alors que ce format est une unité à part entière reconnue
  par la base métier (voir `reconsidere_format_boite`, déjà en place pour la forme complète).
- L ('B5/1') était renommé à tort vers 'BOITE' générique par la vérification finale
  (`verifie_unite_commande_etendue`) : `categorie_commande('B5/1')` ne correspondant à aucune
  catégorie connue, la comparaison échouait et la forme précise ('5/1') était perdue.

Corrigé :
1. Nouveau `RE_FORMAT_BOITE_ABREGE` (`^b\s*(\d+)\s*/\s*(\d+)$`) : dans le moteur partagé, un
   retour précoce (`traite_ligne`) laisse D intact dès qu'il correspond à ce format. Dans
   `verifie_unite_commande_etendue` (audit_general.py/commentaires.py), `cat` est traité comme
   'boite' dès qu'il correspond à cette forme abrégée, rejoignant la comparaison déjà en place
   pour 'BOITE N/M'.
2. Nouveau `RE_FORMAT_BOITE_A` + `EQUIVALENCES_BOITE_A = {"10": "3/1"}` : `reconsidere_format_
   boite` reconnaît maintenant aussi 'boîte A<N>' dans le Conditionnement, via la fonction
   partagée `_format_boite_depuis_texte`. **Volontairement limité à 'A10' = '3/1'**, la seule
   équivalence confirmée avec l'utilisatrice — ne pas deviner d'autres codes 'A<N>'.

Validé : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux moteurs
séparément. **Aucun changement sur les 7 fichiers de référence** (aucun ne contient ce format).
Sur LOIRET : les lignes 442-470/731-843 (feuille "BPU - LOT 1") n'affichent plus "Unité de
référence inhabituelle" sur D, et L garde son format précis ('B5/1', 'B3/1'...) au lieu d'être
réduit à 'BOITE' générique. Les 3 suites de non-régression passent. Docker reconstruit, HTTP 200
vérifié.

### 106. 'kilo'/'kilogramme' jamais reconnus comme synonymes de 'KG' par le moteur partagé (contrairement à 'litre'/L) — tombaient dans le garde-fou générique "Unité de référence inhabituelle"

Demandé le 2026-12-01, en préparant un document de présentation listant les règles du moteur
"commentaires seulement" par colonne. Une 1ère rédaction de ce document affirmait, d'après le
code lu statiquement, que 'kilo'/'kilogramme' étaient silencieusement normalisés vers 'KG' —
l'utilisatrice a demandé confirmation ("voce tem certeza que faz isso?"). **Vérifié par
exécution réelle** (pas seulement lu) : faux. Le moteur partagé (`first_scripts/first_attempt_
v2_prototype.py`, fonction `traite_ligne`) ne reconnaît QUE `ur == "kg"` ou `ur in ("l",
"litre")` comme unités déjà au poids/volume — 'kilo'/'kilogramme' ne correspondent à aucun des
deux, tombent dans le garde-fou final de la fonction ("Unité de référence inhabituelle (...) —
non convertie automatiquement"), et ne sont donc jamais convertis, contrairement à ce qu'un
commentaire du code (dans `audit_general_commentaires.py`) laissait penser.

Corrigé en étendant à "kilo"/"kilogramme" partout où `ur`/`uc` sont comparés à "kg" dans cette
fonction (4 endroits : l'incompatibilité kg/L — Priorité 0 —, le test "déjà kg/L" — Priorité B —,
et les deux vérifications "l'Unité de commande est-elle déjà kg/L" qui en dépendent), pour que
'kilo'/'kilogramme' se comportent exactement comme 'litre' le fait déjà pour 'l'. Vérifié que le
cas d'incompatibilité physique (ex: D='kilo', L='litre') reste correctement détecté après le
correctif (pas juste silencieusement avalé par le nouveau cas "déjà kg").

Validé : appel direct + classeur réel construit pour l'occasion (aucun des 7 fichiers de
référence ni LOIRET ne contient "kilo"/"kilogramme" littéralement — confirmé par recherche
exhaustive). 'kilo'/'kilogramme' seuls → normalisés en 'KG' silencieusement, dans les deux
moteurs. 'kilo' vs 'litre' (incompatibles) → toujours détecté et signalé correctement. **Aucun
changement sur les 7 fichiers de référence** (absence totale de la graphie dans ces fichiers).
Les 3 suites de non-régression passent. Docker reconstruit, HTTP 200 vérifié.

### 107. Référence produit répétée avec un Prix de référence DIFFÉRENT : jamais signalé (seul le cas "référence ET prix identiques" l'était)

Demandé le 2026-12-01, en relisant le même document de présentation : "para a reference, nao
tem tambem a opcao de so a referencia sozinha ser a mesma para verificar se nao é copia?"
Vérifié par exécution réelle avant de répondre : `signale_copies_possibles_fournisseur` ne
groupait que par `(référence, prix de référence)` ensemble — deux lignes avec la MÊME référence
mais un prix DIFFÉRENT ne produisaient aucun signalement, alors que ce cas est potentiellement
plus préoccupant que l'inverse (confusion de code produit entre deux articles distincts, ou
prix mis à jour sur une seule des deux lignes).

Ajouté un second regroupement, par référence SEULE : quand une référence apparaît avec au moins
deux prix de référence distincts, chaque ligne dont le prix diffère d'au moins une autre est
signalée avec `COULEUR_A_VERIFIER` (pas `COULEUR_RATIO_SUSPECT` — ambigu, pas forcément une
erreur, à l'utilisatrice de juger). Les lignes déjà signalées par le mécanisme existant (même
référence ET même prix qu'une autre ligne) sont exclues de ce second signalement, pour ne pas
empiler deux commentaires redondants sur la même cellule.

Validé : cas construit à la main (3 lignes, même référence, 2 à 5,0€ + 1 à 7,5€) — les 2 lignes
à 5,0€ gardent seulement "copie possible" entre elles, la ligne à 7,5€ reçoit le nouveau
signalement citant les deux autres. Avant/après cellule à cellule sur les 7 fichiers réels +
LOIRET, les deux moteurs séparément : **impact réel sur les 7 fichiers de référence** (cas
jamais rencontré avant, car jamais recherché) — totaux mis à jour dans les 3 fichiers de test
(voir leurs commentaires inline, dates 2026-12-01, règle n°107) : groupement 1 (174,800)→
(174,806)/757→763, groupement 2 (293,871)→(293,881)/820→830, groupement 3 (217,1007)→
(217,1017)/970→980, groupement 4 (191,993)→(191,1001)/945→953, groupement 5 (219,865)→
(219,869)/840→844, groupement commun (743,1279)→(743,1314)/936→971, MDC (165,670)→(165,672)/
693→695. Chaque nouvelle paire/groupe vérifiée individuellement (toutes des références
réellement répétées avec des prix réellement différents, aucun faux positif trouvé). Les 3
suites de non-régression passent (après mise à jour des totaux). Docker reconstruit, HTTP 200
vérifié.

### 108. Palette de couleurs du moteur "commentaires seulement" réduite à 4 couleurs sémaphore (vert/jaune/orange/rouge) ; régression trouvée en implémentant : des comparaisons internes se fiaient à l'égalité entre constantes de couleur, pas seulement à l'affichage

Demandé le 2026-12-01 : "quero que voce reavalie o codigo de cores para este que so tem
comentarios, pois me parece meio confuso. Pense num modo logico e simples de entender." Une 1ère
simplification (antérieure à cette session) avait déjà réduit 12 constantes nommées à 8 couleurs
visuellement distinctes — encore trop pour quelqu'un qui ne travaille pas avec ce fichier au
quotidien, et le vert choisi pour "prix inexpliqué"/"cousteron" (un vrai problème) restait
contre-intuitif (le vert signale d'habitude "tout va bien").

Analysé les 8 couleurs par CE QU'IL FAUT FAIRE (pas par origine technique) et proposé 4
catégories, validées avec l'utilisatrice avant d'implémenter :
- 🟢 vert — déjà ajusté automatiquement (mécanique), rien à décider.
- 🟡 jaune — ambigu, une question pour la personne (couvre aussi les champs optionnels vides).
- 🟠 orange — il manque quelque chose (champ obligatoire vide, ou prix à 0€).
- 🔴 rouge — un vrai problème (incohérence, copie possible, ligne dupliquée/résiduelle).

**Régression trouvée en implémentant (1ère version)** : fusionner directement les constantes
`motor.COULEUR_*`/locales vers les 4 couleurs d'affichage (ex: `motor.COULEUR_RATIO_SUSPECT =
motor.COULEUR_PRIX_INEXPLIQUE = "FFFFC7CE"`) cassait des comparaisons internes qui se fient à
l'ÉGALITÉ entre ces constantes pour savoir QUELLE règle a posé la couleur sur une cellule — pas
seulement pour l'affichage (ex: `reconsidere_prix_inexplique` : `if resultat.couleur_m !=
motor.COULEUR_PRIX_INEXPLIQUE: return`, deux endroits du moteur partagé avec la même logique).
Une fois `COULEUR_PRIX_INEXPLIQUE` rendue égale à `COULEUR_RATIO_SUSPECT`, cette fonction se
déclenchait aussi sur des lignes où c'est une règle complètement différente (le signalement
"SOUS-groupe du conditionnement", catalogue n°102) qui avait posé cette couleur sur M — et
l'effaçait à tort. Trouvé en validant (fichier LOIRET lignes 408/410/411/412 : le commentaire
"SOUS-groupe" sur M disparaissait, remplacé par un commentaire différent et incorrect sur L).

Corrigé en séparant clairement les deux rôles : les constantes `motor.COULEUR_*`/locales
restent LOGIQUES (chacune sa valeur distincte, comme avant — aucune comparaison interne
cassée), et une nouvelle fonction `_couleur_affichage()` + `PALETTE_AFFICHAGE_SEMAPHORE`
convertit vers l'une des 4 couleurs d'affichage UNIQUEMENT au moment de poser le remplissage
Excel (dans `marque()`, et aux quelques endroits qui posent un fill sans passer par `marque()` :
champs vides, Bio, Label). `COULEUR_DUPLICATA` (ligne entière, rouge plein) reste inchangée —
déjà dans la bonne famille de couleur, juste plus saturée pour une ligne entière.

Limité à `audit_general_commentaires.py` : `audit_general.py` ("complet") n'est pas concerné,
demandé explicitement pour "este que só tem comentários".

Validé : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux moteurs
séparément, aux deux versions du correctif. **1ère version** : lignes 408/410/411/412 du
fichier LOIRET montraient un vrai changement de commentaire (pas seulement de couleur) — la
régression ci-dessus. **Version corrigée** : 0 changement de valeur ou de commentaire nulle
part (7 fichiers de référence + LOIRET) — uniquement des couleurs, et seulement dans
`audit_general_commentaires.py` (`audit_general.py` : 0 changement, confirmé). 6478 cellules
recolorées sur LOIRET, toutes les transitions de couleur vérifiées correspondre exactement aux
4 couleurs attendues. Les 3 suites de non-régression passent (aucun total à mettre à jour — la
couleur ne compte pas dans les totaux). Docker reconstruit, HTTP 200 vérifié.

### 109. Multiplicateur isolé en fin de Conditionnement sans aucun chiffre avant lui ('SOUS ATH X 40') déjà confirmant le ratio, mais signalé comme "rien ne le confirme" (message prudent de la règle n°102)

Demandé le 2026-12-01, fichier LOIRET lignes 889/897 : "Para as linhas 889 e 897... a divisao
da exatamente o numero de pieces no conditionnement, nesse caso nenhum erro deveria ser
destacado." Vérifié : Unité de référence 'PC', Conditionnement 'SOUS ATH X 40'/'SOUS ATH X 10',
ratio Prix commande ÷ Prix référence = 40.0/10.0 exactement — le "40"/"10" du Conditionnement
EST le nombre de pièces, mais le message prudent de la règle n°102 ("rien dans le
Conditionnement ni la Désignation ne le confirme") l'affirmait quand même, car cette règle ne
vérifiait jamais si un nombre du Conditionnement confirmait déjà le ratio avant d'afficher ce
message.

Corrigé en ajoutant `RE_MULTIPLICATEUR_FINAL_SANS_CHIFFRE` (`^[^\d]+x\s*(\d+)\s*$`) : reconnaît
un multiplicateur isolé en toute fin de Conditionnement, à condition qu'AUCUN chiffre
n'apparaisse avant le 'x' (exclut volontairement tous les formats à poids déjà reconnus
ailleurs, ex: '125GX4', '2,5KGx6', qui ont toujours un chiffre avant le 'x' final). Quand ce
nombre correspond exactement au ratio entier déjà calculé, la ligne est confirmée en silence
(`ratio_pc_deja_confirme`) au lieu d'afficher le message prudent.

Validé : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux moteurs
séparément. **Aucun changement sur les 7 fichiers de référence** (ce format n'y apparaît pas).
Sur LOIRET : exactement 2 cellules changées (lignes 889 et 897, colonne Prix de commande,
message retiré) — aucun autre effet de bord malgré un motif volontairement large (recherché
contre toutes les occurrences du fichier avant d'implémenter : les autres correspondances
('100GX4', '2,5KGx6'...) ont toutes un chiffre avant le 'x', donc exclues par construction).
Les 3 suites de non-régression passent. Docker reconstruit, HTTP 200 vérifié.

### 110. "Unité de référence libre non valide (SAC/COLIS/BOITE...) → PC" (règle n°104/99) n'était vérifiée QUE si le Conditionnement se laisse analyser par determine_base_et_quantite — le même cas structurel restait invisible sinon

Demandé le 2026-12-01 : "tem sac que tem alarme e outros não, tem colis que tem alarme e
outros não, investigue o motivo." Vérifié par traçage d'exécution (`sys.settrace`) entre deux
lignes réelles structurellement identiques : ligne 475 (D='SAC', Conditionnement='SAC DE 1 Kg',
K=M=4,77€) signalée correctement ; ligne 481 (D='SAC', Conditionnement='sac de 450 gx12',
K=M=2,02€) jamais signalée. Cause : la règle "D est un mot de récipient libre, jamais une
unité BPU valide, devient PC quand le ratio ≈ 1" (catalogue n°99/104) est nichée à l'intérieur
d'un `if info_contenant:` — `info_contenant = determine_base_et_quantite(conditionnement)` —
qui ne réussit QUE pour les formats de poids reconnus ('SAC DE 1 Kg'). Pour '450 gx12' (un
multiplicateur collé après l'unité, motif jamais prévu par cette fonction), `info_contenant`
est `None`, et toute la règle — qui ne dépend pourtant QUE d'une comparaison directe Prix de
référence/Prix de commande, pas du Conditionnement — n'était simplement jamais atteinte.

Corrigé en ajoutant un `else:` au `if info_contenant:`, répétant la même vérification de façon
indépendante de l'analyse du Conditionnement.

**Régression trouvée en validant (1ère version)** : le nouveau repli interceptait AUSSI des
lignes où le Conditionnement décrit un NOMBRE DE PIÈCES reconnu par une fonction différente
(`extraire_nombre_pieces`, ex: 'Seau de 75 pièces') — ces lignes étaient auparavant transmises
plus loin, au moteur partagé (`motor.traite_ligne`, branche PACKAGE_TYPES), qui donne un
message bien plus précis ("le conditionnement décrit N pièces... l'unité de commande reprend
le contenant d'origine"). Le nouveau repli, posé avant que ce moteur partagé ne soit jamais
appelé, remplaçait ce message précis par le message générique — trouvé sur le fichier de
référence MDC_IMPORT_MARCHE, lignes 138-141. Corrigé en excluant ce cas du repli
(`motor.extraire_nombre_pieces(conditionnement) is None` en garde).

Validé : avant/après cellule à cellule sur les 7 fichiers réels + LOIRET, les deux moteurs
séparément, aux deux versions du correctif. **1ère version** : 8-12 cellules changées sur
MDC_IMPORT_MARCHE (régression ci-dessus). **Version corrigée** : **aucun changement sur les 7
fichiers de référence** (confirmé : lignes 138-141 de MDC_IMPORT_MARCHE inchangées). Sur
LOIRET : 121 lignes, 141 cellules changées (complet et commentaires séparément) — échantillon
vérifié en détail (SAC/COLIS/POCHE/BRIQUE/PAQUET/BOUTEILLE, tous avec ratio Prix commande ÷
Prix référence = 1 exactement, tous correctement reconnus comme "pas une unité BPU valide").
Les 3 suites de non-régression passent. Docker reconstruit, HTTP 200 vérifié.

### 111. Marché Vienne (IA-196) branché sur `pretraitement_auto`/Streamlit — Dockerfile/requirements.txt incomplets faisaient planter l'app en silence derrière un HTTP 200 trompeur

Demandé le 2026-12-02, « como a_formater (recomendado) » : les 28 fichiers connus du marché
Vienne (`pretraitement_vienne._registre`) doivent désormais être détectés et transformés par
`pretraitement_auto.transforme_automatiquement` — donc utilisables depuis l'app Streamlit,
comme les 5 familles de `a_formater/` — sans pour autant entrer directement dans
`pret_pour_audit/`/l'indice de prix partagé (le fichier reste un « premier jet », révision
résultat par résultat avant tout déplacement manuel, voir `pretraitement_vienne.py` et le
nouveau `mapping_colonnes_vienne.md`).

Ajouté, même principe que `pretraitement_a_formater.trouve_entree_connue`/
`transforme_fichier_connu` : `pretraitement_vienne.trouve_entree_connue` (reconnaît un nom de
fichier sans dossier parent ni extension — 28 clés, aucune collision de nom après
normalisation) et `pretraitement_vienne.transforme_fichier_connu` (lit directement le
`chemin_source` donné, chemin disque ou BytesIO — les fonctions `_lignes_*` basées sur
`openpyxl` n'ont besoin d'aucun changement, `openpyxl.load_workbook` acceptant déjà les deux).
`pretraitement_auto.py` : import de `pretraitement_vienne`, nouveau format `'vienne'` dans
`detecte_format`/`_STATUT_EXTERNE` (-> `'formatable'`)/`transforme_automatiquement`.

**Corrections nécessaires, trouvées en validant** :
1. `pretraitement_vienne.ecrit_classeur_multi_onglets` écrivait toujours via
   `open(chemin_sortie, "wb")` — jamais appelée avec un BytesIO avant (seulement la CLI, un
   vrai chemin disque). Corrigée pour accepter les deux, même convention que
   `pretraitement.py`/`pretraitement_a_formater.py` (`hasattr(chemin_sortie, "write")`).
2. **Le premier `docker compose up -d --build` + `curl` HTTP 200 est passé À TORT** : le
   Dockerfile ne copiait pas `pretraitement_vienne.py` dans l'image (liste de fichiers
   explicite, pas de wildcard) et `requirements.txt` n'avait pas `xlrd` (utilisé par
   `_lignes_surgeles_xls_avec_conditionnement`) — `import pretraitement_vienne` plantait donc à
   l'intérieur du conteneur. Le HTTP 200 ne l'a pas révélé : Streamlit sert la coquille HTML
   même quand le script plante à l'exécution (l'erreur n'apparaît que côté client, via
   websocket, jamais dans une requête `curl` nue sur `/`). Trouvé en testant explicitement
   `docker compose exec ... python -c "import pretraitement_auto"` à l'intérieur du conteneur —
   **le simple code HTTP ne suffit pas à valider un import cassé, toujours vérifier l'import
   réel dans le conteneur après un changement touchant les dépendances Python.** Corrigé :
   `pretraitement_vienne.py` ajouté à la liste `COPY` du Dockerfile, `xlrd==2.0.2` ajouté à
   `requirements.txt` (même version que dans `venv/`).

**Limite connue, non corrigée ici** : les 2 entrées encore en vrai `.xls`
(`_lignes_surgeles_xls_avec_conditionnement`, lues via `xlrd.open_workbook`) ne sont validées
qu'en CLI (chemin disque réel) — `pretraitement_auto` convertit déjà tout `.xls` déposé en
`.xlsx` AVANT la détection de format, donc ce cas précis arriverait en réalité déjà converti ;
pas encore testé en direct depuis l'app.

Validé : les 28 clés du registre reconnues sans collision ; bout en bout avec BytesIO en
mémoire (hors conteneur) sur POMONA EPISAVEURS (171 lignes) et TRANSGOURMET (53 lignes,
identique à la CLI) ; **puis à nouveau à l'intérieur du conteneur reconstruit** via
`docker compose exec ... python -c "import audit_pipeline; ..."` et un vrai appel à
`audit_pipeline._pretraite_fichiers` sur TRANSGOURMET (0 erreur, note de transformation
correcte, 53 lignes). Les 3 suites de non-régression passent séparément. Docker reconstruit
une 2e fois après les corrections, HTTP 200 ET import réel vérifiés cette fois.
