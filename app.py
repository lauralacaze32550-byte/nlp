import io
from pathlib import Path
import pandas as pd
import streamlit as st
import re
import os
from pathlib import Path

os.chdir(Path(__file__).resolve().parent)

try:
    from docx import Document
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False


# Mise en Page de l'application
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Newsreader:ital,opsz,wght@0,6..72,400;0,6..72,600;1,6..72,400&family=Inter:wght@400;500;600&display=swap');

    html, body, .stApp {
        font-family: 'Inter', sans-serif !important;
        color: #18181B;
        background-color: #FAFAFA;
    }

    /* Même police que la page 1 pour tous les titres */
    h1, h2, h3, h4,
    h1 *, h2 *, h3 *, h4 *,
    [data-testid="stHeading"] * {
        font-family: 'Newsreader', Georgia, serif !important;
        font-weight: 600 !important;
        letter-spacing: -0.02em !important;
        color: #18181B !important;
        text-align: left !important;
        justify-content: flex-start !important;
    }

    /* Tailles : grands titres (h1, h2) vs sous-titres (h3, h4) */
    h1, h2,
    h1 *, h2 * {
        font-size: 2rem !important;
    }
    h3, h4,
    h3 *, h4 * {
        font-size: 1.35rem !important;
    }

    /* Centrage uniquement si vous ajoutez class="titre-centre" */
    .titre-centre,
    .titre-centre * {
        text-align: center !important;
        justify-content: center !important;
    }

    /* Texte courant en Inter */
    p, span, div, label {
        font-family: 'Inter', sans-serif;
    }
    </style>
    """,
    unsafe_allow_html=True,
)
# Titre de l'application

st.markdown("""<style>h1 {text-align: center;}h1 > div {justify-content: center;}</style>""",unsafe_allow_html=True,)
st.title("Projet NLP : Analyse du droit des femmes dans le monde")

# Navigation par onglet
tab_presentation,tab_visuels, tab_rapport, tab_stats = st.tabs(
    ["Présentation de notre projet","Visuels", "Rapport écrit", "Statistiques"]
)
# 1. Présentation 
with tab_presentation :
    st.header("Comment le monde parle-t-il des droits des femmes ?")

    col1, col2, col3 = st.columns(3)
    col1.metric("Articles couverts", "112 147")
    col2.metric("Jours analysés", "43")
    col3.metric("Articles par jour", "≈ 2 600")
    st.caption("Période : 1er septembre → 13 octobre 2026")

    st.markdown("""
Les droits des femmes font l'actualité partout dans le monde, mais pas partout
de la même manière. **Quels sujets dominent ? Quels pays sont mis en lumière,
et lesquels restent dans l'ombre ? Sur quel ton en parle-t-on ?**

Grâce au **traitement automatique du langage (NLP)**, nous transformons une
grande masse d'articles en informations lisibles sur les thèmes abordés,
les pays concernés et la tonalité de la couverture.
""")

    st.subheader("Explorer le projet")
    st.markdown("""
- **Visuels** : les résultats en images
- **Rapport écrit** : leur interprétation
- **Statistiques** : leurs chiffres détaillés
""")
    st.markdown("**Auteures :** Laura Lacaze et Flavie Laurent")
# 2. Onglet Visuels
with tab_visuels:
    st.subheader("Statistiques descriptives")
    ## Figure 1
    st.subheader("1.  Première Statistiques")
    st.image("stats_visu.png", width="stretch")
    ## Figure 2
    st.subheader("2. Mots et thèmes")
    st.image("mot_thèmes.png", width="stretch")
    ## Figure 3
    st.subheader("3. Distribution du ton")
    st.image("distribution_ton.png", width="stretch")
    ## Figure 4
    st.subheader("4. Ton par sous-thème")
    st.image("ton_sous_themes.png",width="stretch")
    ## Figure 5
    st.subheader("5. Ton par pays")
    st.image("ton_pays.png",width="stretch")
    ## Figure 6
    st.subheader("6. Ton quotidien")
    st.image("ton_quotidien.png",width="stretch")
    ## Figure 7
    st.subheader("7. Volume et ton hebdomadaire")
    st.image("volume_ton_hebdo.png",width="stretch")

# Onglet rapport
with tab_rapport:
    rapport_path = Path("rapport.md")
    if rapport_path.exists():
        st.markdown(rapport_path.read_text(encoding="utf-8"))
    else:
        st.warning("Le fichier `rapport.md` est introuvable.")

# Onglet rapport des statistiques descriptives
with tab_stats:
    st.subheader("Rapport de statistiques descriptives")
    docx_path = Path("Stat_descr.docx")
    if not docx_path.exists():
        st.warning("Le fichier `Stat_descr.docx` est introuvable.")
    elif not HAS_DOCX:
        st.info("Installez `python-docx` (`pip install python-docx`).")
    else:
        from docx.table import Table

        doc = Document(io.BytesIO(docx_path.read_bytes()))

        # titres à reconnaître même sans style "Titre" dans Word
        SOUS_TITRES = {"Top 3 des articles", "Matrice de confusion","Similarité entre articles",
                         "Mots les plus discriminants",
                         "Performance du classifieur"}

        entete, donnees, apres_entete = None, [], False

        # parcourt paragraphes ET tableaux dans l'ordre du document
        for bloc in doc.iter_inner_content():
            if isinstance(bloc, Table):
                rows = [[c.text.strip() for c in r.cells] for r in bloc.rows]
                if len(rows) > 1:
                    st.dataframe(pd.DataFrame(rows[1:], columns=rows[0]),
                                 hide_index=True, width="stretch")
                continue

            style = bloc.style.name

            for ligne in bloc.text.splitlines():
                ligne = ligne.strip()

                if not ligne or ligne.startswith("shape:") or set(ligne) == {"="}:
                    continue

                if ligne.startswith("┌"):
                    entete, donnees, apres_entete = None, [], False
                elif ligne.startswith("╞"):
                    apres_entete = True
                elif ligne.startswith("│"):
                    cellules = [c.strip() for c in ligne.strip("│").split("┆")]
                    if apres_entete:
                        donnees.append(cellules)
                    elif entete is None:
                        entete = cellules
                elif ligne.startswith("└"):
                    st.dataframe(pd.DataFrame(donnees, columns=entete),
                                 hide_index=True, width="stretch")
                elif (style.startswith("Heading") or ligne in SOUS_TITRES
                      or ligne.startswith("---")):
                    st.subheader(ligne.strip("- "))
                else:
                    st.write(ligne)