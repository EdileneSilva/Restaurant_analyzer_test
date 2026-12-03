# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Standing rules (never change, always apply)

These were established explicitly and repeatedly by the user over many sessions. Follow them
without being asked again.

1. **"não invente"** — never fabricate values, totals, or behavior. Every claim about what the
   code does, and every change to it, must be validated against the REAL sample files in
   `pret_pour_audit/` / `a_formater/`, not assumed or estimated.

2. **Git remotes — `origin` vs `github` are NOT equivalent:**
   - `origin` → `sources.ianord.fr` (Gitea). **NEVER push here.** "os pushs sou eu quem faz" —
     pushes to `origin` are the user's own responsibility. Only commit locally for it.
   - `github` → `github.com/EdileneSilva/Restaurant_analyzer_test`. Push freely here, to both
     `feat/format_and_audit` and `dev`, without asking each time — this is an established
     standing exception. **`dev` on `github` is what the Streamlit Cloud deployment tracks**,
     so a fix isn't "shipped" until it's merged forward into `github/dev`, not just committed
     on `feat/format_and_audit`.
   - Standard sync sequence after a validated commit on local `feat/format_and_audit`:
     ```
     git push github feat/format_and_audit
     git fetch github && git checkout -B dev-sync-temp github/dev
     git merge feat/format_and_audit --no-edit
     # re-validate on the merged branch (see workflow below) before pushing
     git push github dev-sync-temp:dev
     git checkout feat/format_and_audit && git branch -D dev-sync-temp
     ```

3. **Mandatory workflow for every behavior change** (to `audit_general.py`,
   `audit_general_commentaires.py`, `pretraitement*.py`, `notes_excel.py`, or anything that
   changes output on real files) — do not skip steps or reorder them:
   1. Validate against real files first (manual inspection / targeted script), never assume.
   2. Run the 3 non-regression suites **separately**, never in the same `pytest` invocation:
      ```
      pytest test_non_regression_pretraitement.py
      pytest test_non_regression_audit_general.py
      pytest test_non_regression_audit_commentaires.py
      ```
      Running `audit_general` and `audit_general_commentaires` tests together produces false
      failures (shared mutable module-level `motor` state — see docs/catalogue_erreurs.md n°41).
      `test_non_regression_pretraitement.py` is independent and can be combined with either.
   3. Rebuild and smoke-test the Docker image, confirm it actually serves:
      ```
      docker compose up -d --build
      curl -s -o /dev/null -w "%{http_code}\n" http://localhost:8501   # expect 200
      ```
   4. Add a new dated, numbered entry to `docs/catalogue_erreurs.md` documenting the real example,
      root cause, fix, and before/after reference totals — this file is the living audit trail
      and non-regression baseline, treat it as part of the change, not optional documentation.
   5. Commit locally, then push to `github` (both branches, per the sequence above). Never to
      `origin`.

4. User communicates in Portuguese; code, comments, docs, and commit messages in this repo are
   in French (matches the business domain). Follow existing language conventions per file.

5. **Unité de référence / Unité de commande — always UPPERCASE.** Whenever code inserts or
   changes a unit value, in EITHER of these two columns, across any `pretraitement*.py` script,
   it must be written in UPPERCASE — whether it's a literal copy from the source, a word
   isolated from a Conditionnement/packaging text, or a computed/derived value (`CARTON`, `KG`,
   `BOITE 5/1`, `PC`...). Deviate from this only on an explicit, scoped request for one specific
   case (e.g. `pretraitement_vienne.py`, Pomona Episaveurs LOT 14, where the user asked for
   lowercase specifically for that lot's derived Unité de commande) — never as a new default.

6. **Unité de commande can't just repeat Unité de référence when the commande price is real and
   different.** If a genuine, distinct "prix de commande"/"prix du conditionnement" exists in
   the source (different from the reference price — i.e. not just an empty cell defaulting to
   a repeat), Unité de commande must NOT be left equal to Unité de référence: derive the real
   commande unit instead, usually from the Conditionnement/packaging text (a literal container
   word found there, e.g. "boite"/"sac"; or `CARTON` when the Conditionnement is a bare
   weight-per-piece × count-per-box pattern with no container word, e.g. "30Gx180"). Only when
   the commande price is empty/absent (so it just repeats the reference price) should Unité de
   commande repeat Unité de référence.

## Commands

```bash
docker compose up -d --build        # build + run the Streamlit app (localhost:8501)
pytest test_non_regression_pretraitement.py        # always separate — see rule 3 above
pytest test_non_regression_audit_general.py        # NEVER combined with _commentaires in one invocation
pytest test_non_regression_audit_commentaires.py
pytest test_non_regression_pretraitement.py::test_name   # single test
python audit_general.py               # CLI: pret_pour_audit/ -> transformed_files/
python audit_general_commentaires.py  # CLI: pret_pour_audit/ -> commented_files/
python pretraitement_a_formater.py    # CLI: a_formater/ -> a_formater_transforme/ (review before moving into pret_pour_audit/)
```

No lint/format tooling is configured in this repo.

## Architecture

**Pipeline:** files land in `a_inspecter/` → `pretraitement_auto.transforme_automatiquement()`
(the single detection+transformation entry point used by `app.py`) classifies each file as
`deja_au_format` / `incomplet` / `formatable` / `non_formatable` and routes it through the right
`pretraitement*.py` script → canonical-format files go to `pret_pour_audit/` → audited by one of
two independently-selectable engines, invoked via `audit_pipeline.py`.

**The two audit engines are mutually exclusive in a process, by design:**
- `audit_general.py` — "complet" mode: makes mechanical corrections + highlights cells.
- `audit_general_commentaires.py` — "comments only" mode for non-technical reviewers: never
  changes content (except a fixed list of purely mechanical corrections documented in its
  docstring), only adds plain-language cell comments explaining each flagged decision.
- They share and mutate the same module-level constants in the common rules engine
  (`first_scripts/first_attempt_v2_prototype.py`), so **they must never be imported into the
  same Python process** (docs/catalogue_erreurs.md n°41). `audit_pipeline.py` enforces this: the
  "comments only" engine always runs in a separate subprocess via
  `audit_commentaires_worker.py`, never imported directly alongside `audit_general`. This is
  also why the two non-regression test files must be run as separate `pytest` invocations.
- `audit_pipeline.py` itself imports neither Streamlit nor either audit engine's reciprocal —
  it's the reusable, interface-agnostic seam between `app.py` and any future caller (US-09):
  takes `(nom, contenu_bytes)` tuples in, no server-side writes, everything in memory.

**Prétraitement scripts**, each converting one family of source formats to the canonical format:
`pretraitement.py` (REGAL), `pretraitement_grada.py` (GRADA family: AGRICOURT/VDR/Boucherie),
`pretraitement_a_formater.py` (BPU DQE, Passion Froid, Episaveurs, BPUR FRESCA, MP ARDECHE 24 —
CLI output goes to `a_formater_transforme/`, never directly to `pret_pour_audit/`, so a file can
be reviewed before it affects the shared price index built by
`audit_general.construit_indice_prix()`). All of them raise `causes_format.CauseFormatInvalide`
(a separate module, to avoid a circular import) to report an invalid format with a structured
location instead of just crashing.

**Canonical column layout** (`pretraitement.py`, also used throughout `audit_general*.py`):
offsets are relative to `COL_FOURNISSEUR` since a file can repeat the Fournisseur block multiple
times (one block per supplier compared).
```
COL_MARCHE=1  COL_LOT=2  COL_DESIGNATION=3  COL_UNITE_REF=4  COL_POIDS_REF=5
COL_FOURNISSEUR=7 (Fournisseur 1 block start)
  +1 COL_COND  +2 COL_DESIG_FOURN(=I)  +3 COL_REF  +4 COL_PRIX_REF  +5 COL_UNITE_CMD
  +6 COL_PRIX_CMD(=M)  +7 COL_LOCAL  +8 COL_BIO  +10 COL_LABEL  +11 COL_ORIGINE(=R)
COL_GLUTEN=45  COL_TVA=59
```
`LARGEURS_COLONNES` (`pretraitement.py`) gives the explicit per-column width (in Excel character
units) applied to every column 1–62 on save — this is also the source of truth
`notes_excel.py` reads back to size comment bubbles correctly (see below).

**Excel comment bubbles** (`notes_excel.py`) — exists because openpyxl itself cannot size or
anchor comment bubbles correctly for Excel desktop: `Comment.width/height` is lost on reload,
and openpyxl never writes the `<x:Anchor>` VML element Excel desktop needs. `notes_excel.py`
post-processes the raw `.xlsx` zip after `wb.save()`:
- Measures real text width with Pillow + the Carlito font (metrically Calibri-compatible,
  installed via `fonts-crosextra-carlito`) to size each bubble, with a safety margin
  (`_MARGE_SECURITE_RETOUR_LIGNE`) for cross-machine/cross-Excel-version rendering variance.
- Injects `<x:Anchor>` into `xl/drawings/*.vml`, computed from the REAL column widths/row
  heights of the sheet (via `ws.column_dimensions`/`ws.row_dimensions`, converted with
  XlsxWriter's pixel formulas) — must account for every explicitly-styled neighboring column a
  wide bubble spans through, not just the comment's own column (docs/catalogue_erreurs.md n°80).
- Wraps `<t>` in `xl/comments/*.xml` with an explicit `<r><rPr>` run so the font renders as
  fixed Calibri 9pt regardless of the opener's Excel defaults.
- Single entry point: `corrige_ancrage_apres_sauvegarde(contenu_xlsx, dimensions_feuilles)`,
  called from all 7 real terminal-save call sites (`pretraitement*.py`, `audit_general*.py`,
  `audit_pipeline.py`, `audit_commentaires_worker.py`) right after `wb.save()`. No-op if the
  workbook has no comments. See docs/catalogue_erreurs.md n°69–81 for the full history of fixes.

## Working efficiently in this repo

- `audit_general.py` and `audit_general_commentaires.py` are each ~4300 lines / ~270KB, with
  ~77 functions. **Never read either in full.** Grep for the specific rule/keyword (French
  domain term, e.g. "conditionnement", "Désignation fournisseur") or function name first, then
  read only that function's range with `offset`/`limit`.
- Same for `docs/catalogue_erreurs.md` — use its `## Index` (see below), don't read the whole file.

## Produit séparé — Occit'Alim

`app_occitalim.py` + `pretraitement_occitalim.py` + `docs/mapping_colonnes_occitalim.md` forment un
produit autonome, demandé explicitement à part du reste (« não quero que ele brigue com o que
tem dos outros ») : transformer les fichiers Occit'Alim (marketplace régionale Occitanie pour la
restauration collective — voir `Occit'Atlim/`, contient le seul échantillon fourni à ce jour,
un fichier "CONSIGNES" avec 3 vraies lignes d'exemple) vers le format canonique, rien de plus.
Règles de ce produit :
- N'importe QUE `pretraitement.py` (en-têtes/largeurs/mise en forme, jugées stables) et
  `causes_format.py` — jamais `audit_general.py`/`audit_general_commentaires.py`.
- `app_occitalim.py` a sa propre charte graphique (rouge/vert/violet/jaune, relevée sur
  `RDV Ianord - 091126.pdf`), différente de celle de `app.py` (IANORD, bleu).
- Tout champ sans correspondance fiable côté source est laissé vide, jamais deviné (principe
  explicitement différent de `pretraitement.py`/`traite_origine`, qui devine "France" par
  défaut) — voir `docs/mapping_colonnes_occitalim.md` pour le détail et les points encore ouverts
  (ex. si "Départements Limitrophes" doit aussi compter comme Local).
- À revalider dès qu'un vrai fichier catalogue (plusieurs centaines de lignes, pas seulement
  l'échantillon "CONSIGNES" à 3 lignes) sera disponible.

## Orchestration — `agent_orchestrateur.py` (US-09, IA-119)

Graphe LangGraph déterministe (aucun appel LLM) qui enchaîne détection + formatage + audit pour
UN fichier, via 3 outils `@tool` qui enveloppent `pretraitement_auto.detecte_statut`/
`transforme_automatiquement` et `audit_pipeline.calcule_resultats` sans les réécrire. Point
d'entrée : `traite_fichier(nom_fichier, contenu) -> EtatTraitement`, `decision_finale` parmi
`pret`/`a_corriger`/`non_formatable`/`erreur`. N'importe `audit_pipeline` (donc indirectement
`audit_general`) : `test_agent_orchestrateur.py` doit être lancé séparément des deux suites
d'audit, comme les autres fichiers qui importent `audit_general` (règle 3 / n°41).

## Key reference docs (read before changing related code)

- `docs/catalogue_erreurs.md` — numbered catalogue of every coherence rule coded in the audit
  engines, each with a real example and the non-regression reference totals on the 7 files in
  `pret_pour_audit/`. This is both the changelog and the spec — a rule not in here isn't
  considered settled. **It's large (1800+ lines): don't read it in full.** It has an `## Index`
  right after the intro with a one-line title per rule number — `grep -n "^### N\."` (or the
  title text) to jump straight to one entry instead. To add rule 82+, append at the end AND add
  one line to the index, in order, or the index goes stale. The CURRENT reference totals (the
  numbers a non-regression run must match) live as plain dicts in the 3 test files themselves
  (e.g. `TOTAUX` in `test_non_regression_pretraitement.py`), not in the catalogue — check those
  directly rather than hunting through catalogue history for "the latest number".
- `docs/format_cible.md` — canonical format schema, column by column.
- `docs/regles_par_colonne.md` — cross-cutting summary of what each canonical column currently does
  in the audit engines (what gets auto-filled, flagged, left alone), organized by column rather
  than chronologically. Read this before changing an existing audit rule, to know what it
  actually does today — `docs/catalogue_erreurs.md` has the chronological "why", this has the
  current "what". Keep it in sync when a rule described here changes.
- `docs/mapping_colonnes_a_formater.md` — column mapping decisions per supplier format in
  `a_formater/`.
- `docs/detection_format_causes.md` — US-06 status vocabulary (`deja_au_format`/`incomplet`/
  `formatable`/`non_formatable`) and cause catalogue.
