"""
Orchestration détection -> formatage -> audit avec décision automatique (US-09, IA-119) :
enchaîne les 3 étapes déjà existantes (`pretraitement_auto.detecte_statut`,
`pretraitement_auto.transforme_automatiquement`, `audit_pipeline.calcule_resultats`) sans les
réécrire (critère d'acceptation 2), et choisit la suite à donner à UN fichier sans action
manuelle entre les étapes.

100% déterministe : aucun appel à un LLM ici (voir plan `nested-seeking-scott.md`) — `@tool`
sert uniquement à exposer ces 3 étapes dans un format uniforme et testable indépendamment
(IA-148), pas à les faire choisir par un agent conversationnel (ça, c'est l'US-14, plus tard).

Graphe (voir le plan pour le raisonnement complet) :
    START -> détection -> (non_formatable | erreur | formatage)
                            formatage -> (non_formatable | erreur | audit)
                                          audit -> (erreur | FIN)
4 issues finales dans `decision_finale` : "pret", "a_corriger", "non_formatable", "erreur"
(TT-22 : une erreur technique du script est capturée dans `erreur_brute` par le nœud où elle
survient, puis mise en forme pour l'utilisateur par le nœud "erreur" dédié — jamais une
exception qui remonte et plante l'agent, critère d'acceptation 3).

Les issues "pret"/"a_corriger" n'ont pas de nœud dédié : contrairement à "erreur" (qui fait un
vrai travail, traduire l'exception brute en message lisible) ou "non_formatable" (qui compose
un message à partir des causes), décider pret/a_corriger ne fait que relire un compteur déjà
calculé par l'audit — ça n'a pas plus besoin d'un nœud dédié qu'un nœud de classification n'a
besoin d'exister quand le calcul tient dans la fonction de routage.
"""

import io
from typing import Optional, TypedDict

from langchain_core.tools import tool
from langgraph.graph import END, START, StateGraph

import audit_pipeline
import pretraitement_auto


# --- IA-148 : les 3 outils --------------------------------------------------------------------

@tool
def outil_detection(nom_fichier: str, contenu: bytes) -> str:
    """Détecte le statut US-06 d'un fichier déposé (deja_au_format / incomplet / formatable /
    non_formatable), sans le transformer. Enveloppe pretraitement_auto.detecte_statut."""
    return pretraitement_auto.detecte_statut(io.BytesIO(contenu), nom_fichier=nom_fichier)


@tool
def outil_formatage(nom_fichier: str, contenu: bytes) -> dict:
    """Transforme un fichier vers le format canonique si besoin (ou le laisse tel quel s'il
    l'est déjà). Enveloppe pretraitement_auto.transforme_automatiquement. Renvoie
    {format, nb_lignes, causes, contenu_formate} : contenu_formate est None quand format est
    None (fichier réellement non formatable, même si la détection rapide avait dit autre chose
    — voir le docstring de transforme_automatiquement)."""
    tampon_sortie = io.BytesIO()
    format_detecte, nb_lignes, causes = pretraitement_auto.transforme_automatiquement(
        io.BytesIO(contenu), tampon_sortie, nom_fichier=nom_fichier
    )
    contenu_formate = None
    if format_detecte is not None:
        # nb_lignes vaut None : rien n'a été écrit dans tampon_sortie (déjà au format
        # canonique, réutiliser le contenu déposé tel quel) — même logique que
        # audit_pipeline._pretraite_fichiers.
        contenu_formate = tampon_sortie.getvalue() if nb_lignes is not None else contenu
    return {
        "format": format_detecte,
        "nb_lignes": nb_lignes,
        "causes": causes,
        "contenu_formate": contenu_formate,
    }


@tool
def outil_audit(nom_fichier: str, contenu: bytes) -> dict:
    """Audite un fichier déjà au format canonique (moteur 'complet', audit_general). Enveloppe
    audit_pipeline.calcule_resultats pour un seul fichier. Renvoie telle quelle la structure de
    calcule_resultats (erreurs, fichiers[0] avec resultats/stats, xlsx_bytes...)."""
    return audit_pipeline.calcule_resultats([(nom_fichier, contenu)])


# --- IA-149 : état + graphe -------------------------------------------------------------------

class EtatTraitement(TypedDict):
    nom_fichier: str
    contenu: bytes
    statut_detection: Optional[str]
    format_detecte: Optional[str]
    nb_lignes: Optional[int]
    causes_formatage: list
    contenu_formate: Optional[bytes]
    resultat_audit: Optional[dict]
    decision_finale: Optional[str]
    message: Optional[str]
    erreur_brute: Optional[str]


def noeud_detection(etat: EtatTraitement) -> dict:
    try:
        statut = outil_detection.invoke({
            "nom_fichier": etat["nom_fichier"], "contenu": etat["contenu"],
        })
    except Exception as exc:
        return {"erreur_brute": str(exc)}
    return {"statut_detection": statut}


def route_apres_detection(etat: EtatTraitement) -> str:
    if etat.get("erreur_brute"):
        return "erreur"
    if etat["statut_detection"] == "non_formatable":
        return "non_formatable"
    # "deja_au_format" et "incomplet" passent aussi par formatage : transforme_automatiquement
    # sait déjà gérer les deux correctement (passage tel quel, ou ajout de la colonne
    # manquante) — pas besoin de dupliquer cette logique ici.
    return "formater"


def noeud_formatage(etat: EtatTraitement) -> dict:
    try:
        resultat = outil_formatage.invoke({
            "nom_fichier": etat["nom_fichier"], "contenu": etat["contenu"],
        })
    except Exception as exc:
        return {"erreur_brute": str(exc)}
    if resultat["format"] is None:
        return {"format_detecte": None, "causes_formatage": resultat["causes"]}
    return {
        "format_detecte": resultat["format"],
        "nb_lignes": resultat["nb_lignes"],
        "causes_formatage": resultat["causes"],
        "contenu_formate": resultat["contenu_formate"],
    }


def route_apres_formatage(etat: EtatTraitement) -> str:
    if etat.get("erreur_brute"):
        return "erreur"
    if etat["format_detecte"] is None:
        return "non_formatable"
    return "auditer"


def noeud_audit(etat: EtatTraitement) -> dict:
    # DETTE TECHNIQUE (connue, acceptée pour l'instant — revue de code du 2026-11-24) :
    # outil_audit appelle audit_pipeline.calcule_resultats, qui relance lui-même en interne
    # tout le pipeline détection + formatage (_pretraite_fichiers) sur un contenu qu'on a DÉJÀ
    # détecté et formaté juste au-dessus (noeud_detection/noeud_formatage). Le fichier est donc
    # analysé 3 fois (une par nœud) au lieu d'une seule, et le classeur est rouvert 2 fois en
    # plus par openpyxl rien que pour l'audit — aucun impact sur le résultat (le contenu déjà
    # canonique se redétecte comme tel et passe tel quel), juste du temps de calcul perdu.
    # Pas corrigé maintenant : ce module n'est pas encore branché sur app.py, aucun fichier réel
    # n'a montré de lenteur, et la correction connue (un paramètre optionnel sur
    # calcule_resultats pour sauter _pretraite_fichiers) toucherait audit_pipeline.py, partagé
    # avec app.py — à ne faire que si ce module est réellement branché, ou si un fichier réel
    # devient visiblement lent.
    try:
        resultat = outil_audit.invoke({
            "nom_fichier": etat["nom_fichier"], "contenu": etat["contenu_formate"],
        })
    except Exception as exc:
        return {"erreur_brute": str(exc)}
    if resultat["erreurs"]:
        return {"erreur_brute": " ; ".join(resultat["erreurs"])}

    fichier = resultat["fichiers"][0]
    a_des_incoherences = any(
        feuille["stats"].get("lignes_avec_incoherence", 0) > 0
        for feuille in fichier["resultats"]
    )
    decision = "a_corriger" if a_des_incoherences else "pret"
    return {
        "resultat_audit": resultat,
        "decision_finale": decision,
        "message": (
            "Fichier prêt, aucune incohérence détectée." if decision == "pret"
            else "Fichier audité, des lignes à corriger ont été détectées."
        ),
    }


def route_apres_audit(etat: EtatTraitement) -> str:
    return "erreur" if etat.get("erreur_brute") else "fin"


def noeud_non_formatable(etat: EtatTraitement) -> dict:
    causes = etat.get("causes_formatage") or []
    if causes:
        detail = " ; ".join(f"[{c['code']}] {c['message']}" for c in causes)
    else:
        detail = "format non reconnu."
    return {"decision_finale": "non_formatable", "message": f"Fichier non formatable : {detail}"}


def noeud_erreur(etat: EtatTraitement) -> dict:
    return {
        "decision_finale": "erreur",
        "message": f"Erreur technique pendant le traitement : {etat['erreur_brute']}",
    }


def _construit_graphe():
    graphe = StateGraph(EtatTraitement)
    graphe.add_node("detection", noeud_detection)
    graphe.add_node("formatage", noeud_formatage)
    graphe.add_node("audit", noeud_audit)
    graphe.add_node("non_formatable", noeud_non_formatable)
    graphe.add_node("erreur", noeud_erreur)

    graphe.add_edge(START, "detection")
    graphe.add_conditional_edges("detection", route_apres_detection, {
        "erreur": "erreur", "non_formatable": "non_formatable", "formater": "formatage",
    })
    graphe.add_conditional_edges("formatage", route_apres_formatage, {
        "erreur": "erreur", "non_formatable": "non_formatable", "auditer": "audit",
    })
    graphe.add_conditional_edges("audit", route_apres_audit, {
        "erreur": "erreur", "fin": END,
    })
    graphe.add_edge("non_formatable", END)
    graphe.add_edge("erreur", END)
    return graphe.compile()


_GRAPHE = _construit_graphe()


def traite_fichier(nom_fichier: str, contenu: bytes) -> EtatTraitement:
    """Point d'entrée : exécute le graphe pour UN fichier, renvoie l'état final (dict avec
    toutes les clés d'EtatTraitement, dont `decision_finale` : "pret" / "a_corriger" /
    "non_formatable" / "erreur")."""
    etat_initial: EtatTraitement = {
        "nom_fichier": nom_fichier,
        "contenu": contenu,
        "statut_detection": None,
        "format_detecte": None,
        "nb_lignes": None,
        "causes_formatage": [],
        "contenu_formate": None,
        "resultat_audit": None,
        "decision_finale": None,
        "message": None,
        "erreur_brute": None,
    }
    return _GRAPHE.invoke(etat_initial)
