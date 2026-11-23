"""
Application Streamlit dédiée — transformation Occit'Alim -> format marché IAnord.

Produit à part, séparé de `app.py` : une seule fonction, transformer un fichier Occit'Alim
("matrix supplier product") au format canonique. N'importe pas `audit_general.py` ni
`audit_general_commentaires.py` (voir CLAUDE.md, section Architecture). Mapping détaillé :
`mapping_colonnes_occitalim.md`.
"""

import io

import streamlit as st

from causes_format import CauseFormatInvalide
from pretraitement_occitalim import transforme_occitalim

# Charte graphique Occit'Alim (relevée sur le support de réunion IANORD/Webgerest du
# 2026-11-09, `RDV Ianord - 091126.pdf`) — volontairement différente de celle de `app.py`
# (IANORD), ce produit est autonome.
ROUGE = "#E2231A"
VERT = "#4C9A2A"
VIOLET = "#6B2156"
JAUNE = "#F2B705"

st.set_page_config(page_title="Occit'Alim -> format IAnord", page_icon="🥕", layout="centered")

st.markdown(
    f"""
    <style>
    .bandeau-titre {{
        background: {ROUGE}; color: white; padding: 1.1rem 1.4rem; border-radius: 10px;
        font-size: 1.6rem; font-weight: 800; margin-bottom: 0;
    }}
    .bandeau-sous-titre {{
        background: {VERT}; color: white; padding: 0.7rem 1.4rem; border-radius: 0 0 10px 10px;
        font-size: 0.95rem; margin-top: 0;
    }}
    .bulle-violette {{
        background: {VIOLET}; color: white; padding: 0.9rem 1.2rem; border-radius: 10px;
        font-weight: 700; margin: 1.2rem 0 0.6rem 0;
    }}
    .stButton > button, .stDownloadButton > button {{
        background: {JAUNE}; color: {VIOLET}; font-weight: 700; border: none; border-radius: 8px;
    }}
    </style>
    <div class="bandeau-titre">🥕 OCCIT'ALIM → format marché IAnord</div>
    <div class="bandeau-sous-titre">
        Transforme un fichier Occit'Alim ("matrix supplier product") au format canonique
        IAnord — rien d'autre.
    </div>
    """,
    unsafe_allow_html=True,
)

st.markdown('<div class="bulle-violette">1. Dépose le fichier Occit\'Alim</div>', unsafe_allow_html=True)
fichier_depose = st.file_uploader("Fichier Occit'Alim (.xlsx)", type=["xlsx"], label_visibility="collapsed")

st.markdown('<div class="bulle-violette">2. Transforme</div>', unsafe_allow_html=True)
lancer = st.button("Transformer au format IAnord", disabled=not fichier_depose, type="primary")

if lancer and fichier_depose:
    with st.spinner("Transformation en cours..."):
        try:
            tampon_sortie = io.BytesIO()
            nb_lignes = transforme_occitalim(fichier_depose, tampon_sortie)
            st.session_state["occitalim_resultat"] = tampon_sortie.getvalue()
            st.session_state["occitalim_nb_lignes"] = nb_lignes
            st.session_state["occitalim_erreur"] = None
        except CauseFormatInvalide as erro:
            st.session_state["occitalim_resultat"] = None
            st.session_state["occitalim_erreur"] = erro.cause()

erreur = st.session_state.get("occitalim_erreur")
resultado = st.session_state.get("occitalim_resultat")

if erreur:
    st.error(f"Fichier non reconnu : {erreur['message']}")
elif resultado:
    st.success(f"{st.session_state['occitalim_nb_lignes']} ligne(s) transformée(s).")
    st.download_button(
        "Télécharger le fichier au format IAnord",
        data=resultado,
        file_name="occitalim_format_ianord.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )

st.caption(
    "Mapping et décisions détaillées : voir `mapping_colonnes_occitalim.md`. Les champs sans "
    "correspondance dans Occit'Alim (dates de validité, Indice I0, Code RNM/ITAVI...) sont "
    "laissés vides."
)
