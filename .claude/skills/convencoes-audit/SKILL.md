---
name: convencoes-audit
description: Convenções e padrões recorrentes dos engines de auditoria (audit_general.py, audit_general_commentaires.py) — tolerância padrão, significado das cores, equivalência de abreviações/recipientes, e os erros de design que já se repetiram várias vezes (forçar uma correção sem checar se já está coerente). Use antes de implementar qualquer regra de coerência nova ou mexer numa regra existente, para não reinventar um padrão que já existe ou reintroduzir um bug já corrigido antes. Complementa (não substitui) `validar-mudanca` (fluxo obrigatório de validação) e `catalogue_erreurs.md` (histórico numerado das regras específicas).
---

# Convenções dos engines de auditoria

Isto não é uma lista de regras específicas (isso é o `catalogue_erreurs.md` — veja o índice no
topo dele, `grep -n "^### N\."`). É o conjunto de padrões que se repetem TRANSVERSALMENTE a
várias regras, e que valem a pena ter em mente antes de escrever uma regra nova — pra não
reinventar um mecanismo que já existe, ou reintroduzir um bug de design já corrigido antes.

## 1. Tolerância padrão

`motor.TOLERANCE_RATIO = 0.03` (3%) é o limiar usado em quase toda comparação "o ratio Prix
commande ÷ Prix référence bate com tal quantidade esperada?". Já foi 2% e 5% no passado — os
dois mostraram falso-negativo/falso-positivo em casos reais, 3% é o valor estabilizado. Quando a
quantidade esperada é muito pequena, normalmente também há um piso absoluto somado
(`max(0.05, TOLERANCE_RATIO * quantite)` ou `max(0.01, 0.03 * poids)`) pra não disparar por
simples arredondamento. Reusar esse valor em vez de inventar um novo limiar.

## 2. Cores e o que cada uma significa

- `COULEUR_UNITE_TRANSFORMEE` — uma mudança real e confirmada (D/K/L recalculado, ou o ratio
  confirma um LOT/sous-paquet). A pessoa não precisa desconfiar, só confirmar visualmente.
- `COULEUR_RATIO_SUSPECT` — incoerência real: o ratio não bate com nada plausível. A pessoa
  precisa investigar e decidir manualmente.
- `COULEUR_A_VERIFIER` — ambíguo, não necessariamente errado (ex: duas fontes de texto
  discordam, ou uma leitura alternativa existe mas não foi confirmada). Mais fraco que
  RATIO_SUSPECT de propósito — não acusa um erro, só pede uma olhada.
- `COULEUR_PRIX_ZERO` — provável dado faltante (preço zerado), não uma incoerência de verdade.

Usar a cor errada (ex: RATIO_SUSPECT quando é só ambíguo) já foi motivo de correção mais de uma
vez — pensar em qual das quatro descreve melhor a situação antes de escolher.

## 3. "Prix de commande não precisa representar o conditionnement inteiro"

Princípio explícito da usuária (catalogue n°98/99): o Prix de commande (M) pode representar o
conditionnement inteiro, OU um sub-nível dele (um sachê/barquette dentro de um carton maior), OU
uma única peça — as três leituras são igualmente válidas. Um sinal só é incoerência de verdade
quando o ratio não bate com NENHUMA das três. Ao escrever uma regra nova que lê um
Conditionnement com mais de um nível (`N1 x N2 ...`, `CONTENANT DE N X QTÉ`, etc.), testar as
leituras possíveis (peça individual, sub-nível, total) antes de marcar como suspeito — não supor
que só o total conta.

## 4. Antes de forçar uma correção, checar se já está coerente

A causa mais repetida de regressão nesta sessão: um bloco de código decide que D/K/L "deveria"
virar outra coisa a partir do Conditionnement, sem antes checar se os valores JÁ escritos são
internamente consistentes entre si (via o ratio, via o poids por peça já preenchido em E, via
uma abreviação já reconhecida do mesmo recipiente). Isso já exigiu correção em pelo menos 4
lugares diferentes do código (moteur partilhado, `piece_carton_candidats`, o bloco genérico de
`determine_base_et_quantite`, e de novo nesse mesmo bloco pra um caso ligeiramente diferente).
Antes de propor uma mudança em D/K/L a partir só do Conditionnement: calcular se a leitura ATUAL
(sem mudar nada) já bate com o ratio, dentro da tolerância — se bater, não mudar nada, só marcar
`r.ratio_pc_deja_confirme = True` (ver item 5).

## 5. Sentinel `ratio_pc_deja_confirme`

Atributo ad-hoc (não declarado na classe `Resultat`, só setado quando precisa) que sinaliza "esta
linha já foi conferida e está correta, não deixe nenhum passo posterior reabrir o caso". Sem
ele, funções que rodam depois no pipeline (`reconsidere_contenant_texte_libre`, a verificação
final em `audite_fournisseur`) podem re-derivar uma conclusão diferente (e pior) a partir do
mesmo texto livre, sobrescrevendo um resultado já correto. Sempre que um bloco novo decidir "está
tudo bem, não mexer em nada" a partir de uma leitura do ratio, setar esse sentinel antes de
retornar — não basta devolver um `Resultat()` vazio.

## 6. Equivalência de abreviações/recipientes

Várias regras (83, 84, 90, 91, 93, 99) tiveram que lidar com o mesmo problema: duas formas de
escrever o MESMO recipiente/unidade parecem, num primeiro olhar de texto puro, incoerentes entre
si. O mecanismo já existe, não reinventar comparação de texto bruto:

- `motor.CONTENANT_ABREGE` — mapeia um recipiente (normalizado) pro nome canônico que a base
  aceita (ex: `"ct"` → `"CARTON"`).
- `ABREVIATIONS_CONTENANT_RECONNUES` — abreviações já usadas nos arquivos fonte, mapeadas pra
  sua forma plena (ex: `"c"` → `"carton"`, `"pce"` → `"piece"`).
- `abrege_deja_ecrit_resolu(unite_cmd_normalizada)` — resolve uma Unité de commande já escrita
  (inclusive abreviada) pra forma canônica, pra comparar contra `CONTENANT_ABREGE.get(mot, ...)`
  mesmo quando os dois lados usam abreviações DIFERENTES do mesmo recipiente.
- `motor.categorie_commande(unite)` / `motor.CATEGORIES_COMMANDE` — agrupa sinônimos da
  categoria "vendido à peça" (`pc`, `piece`, `pièce`, `unite`, `pce`...). Útil quando D vira
  genérico `'PC'` e L já é um sinônimo dessa categoria — nesse caso não renomear L pra algo mais
  específico que o próprio D.

## 7. Conditionnement: texto ruidoso e regexes ancoradas

`nettoie_conditionnement()` já tira "SV"/"S/V", qualificativos como "KRAFT", parênteses finais
sem quantidade, e "- PRECO Nj" (prazo de entrega) antes de qualquer análise — mas a maioria dos
motifs de reconhecimento são ANCORADOS (`^...$`), então UM token inesperado qualquer quebra o
reconhecimento inteiro da linha (foi assim que "- PRECO Nj" quebrou ~168 linhas de um arquivo
real sem que ninguém percebesse — catalogue n°99). Ao investigar uma linha que "deveria" bater
um motif e não bate, primeiro suspeitar de um token sobrando no início/fim do texto antes de
assumir que o motif em si está errado.

## 8. Onde procurar antes de escrever algo novo

- Procurar um motif/regex parecido já existente: `grep -n "^RE_" audit_general.py` — a família
  de nomes já é grande (`RE_CONTENANT_PUIS_MULT`, `RE_CONTENANT_PUIS_MULT_PC`,
  `RE_CONTENANT_PUIS_MULT_SOUS_CONTENANT`, `RE_PIECES_NX_M_SANS_CONTENANT`...) e um motif novo
  quase sempre é uma variação de um já existente, não algo do zero.
- Procurar uma regra já catalogada sobre o mesmo tema: `catalogue_erreurs.md`, seção `## Index`
  no topo, ou `grep -n "^### " catalogue_erreurs.md`.
- As duas engines (`audit_general.py` e `audit_general_commentaires.py`) compartilham quase todo
  o código, mas NUNCA podem ser importadas no mesmo processo (catalogue n°41) — toda mudança
  feita num arquivo tem que ser replicada manualmente no outro.
