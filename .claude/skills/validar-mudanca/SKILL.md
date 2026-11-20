---
name: validar-mudanca
description: Checklist obrigatório de validação para qualquer mudança de comportamento neste repositório (audit_general.py, audit_general_commentaires.py, pretraitement*.py, notes_excel.py). Use sempre antes de considerar uma mudança pronta para commit/push.
---

# Validação obrigatória de mudança

Este checklist é a regra fixa deste repositório (ver também `CLAUDE.md`, seção "Standing
rules"). Não pular etapas, não reordenar, não marcar como concluído sem ter rodado de fato.

1. **Validar contra arquivo real primeiro.** Nunca assumir ou estimar um comportamento —
   inspecionar o resultado em um arquivo real de `pret_pour_audit/` ou `a_formater/` ("não
   invente").

2. **Rodar as 3 suítes de não-regressão SEPARADAMENTE** (nunca na mesma invocação de pytest —
   `audit_general` e `audit_general_commentaires` compartilham estado mutável de módulo, ver
   `catalogue_erreurs.md` n°41):
   ```bash
   pytest test_non_regression_pretraitement.py
   pytest test_non_regression_audit_general.py
   pytest test_non_regression_audit_commentaires.py
   ```

3. **Rebuild do Docker + smoke test:**
   ```bash
   docker compose up -d --build
   curl -s -o /dev/null -w "%{http_code}\n" http://localhost:8501   # esperado: 200
   ```

4. **Atualizar `catalogue_erreurs.md`** com uma nova entrada numerada e datada: exemplo real,
   causa raiz, correção, totais de referência antes/depois.

5. **Commit local, depois push para `github`** (nunca `origin` — isso é responsabilidade da
   usuária). Se a mudança precisa valer para o deploy do Streamlit Cloud, sincronizar também
   `github/dev`:
   ```bash
   git push github feat/format_and_audit
   git fetch github && git checkout -B dev-sync-temp github/dev
   git merge feat/format_and_audit --no-edit
   # revalidar (passos 2-3) no branch mergeado antes de empurrar
   git push github dev-sync-temp:dev
   git checkout feat/format_and_audit && git branch -D dev-sync-temp
   ```
