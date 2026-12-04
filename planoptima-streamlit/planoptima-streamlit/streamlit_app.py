# -*- coding: utf-8 -*-
"""PlanOptima — version Streamlit.

Deux modules (hôpital & examens universitaires) branchés sur les mêmes moteurs
OR-Tools CP-SAT que la version Flask : moteur_hopital.py et moteur_examens.py.
Contextes par défaut pré-remplis, navigation verrouillée par validation et
export Excel via st.download_button.
"""
from __future__ import annotations

import copy
from datetime import date

import pandas as pd
import streamlit as st

import moteur_hopital as mh
import moteur_examens as me

st.set_page_config(
    page_title="PlanOptima — Planification & Ordonnancement",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

JOURS_FR = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

# ---------------------------------------------------------------------------
# Contextes par défaut (mêmes établissements que la version web)
# ---------------------------------------------------------------------------
HOP_NOMS = [
    "Ngo Bassong A.", "Mbarga Atangana P.", "Fotso Kamdem B.", "Essomba Ngo C.",
    "Tchoua Fouda D.", "Nkoulou Biyiha E.", "Abega Eboa F.", "Hiol Gwet G.",
    "Dikongue M.", "Eboa Fotso H.",
]


def hop_defauts_pour(noms, besoin, effectif_max, marge, nb_spec):
    return {
        "nb_personnel": len(noms),
        "nb_specialistes": nb_spec,
        "noms": list(noms),
        "besoin": dict(besoin),
        "effectif_max": dict(effectif_max),
        "specialiste_requis": ["J", "G"],
        "marge": dict(marge),
        "jours_repos_min": 2,
        "max_jours_consecutifs": 5,
        "semaine_cyclique": True,
        "conges": [[noms[5], "Ven"], [noms[5], "Sam"]],
        "souhaits_repos": [[noms[1], 2], [noms[2], 1], [noms[6], 3], [noms[7], 0]],
        "poids_marge": 20,
        "poids_equite": 5,
        "poids_preference": 2,
        "temps_max": 30,
    }


HOP_CONTEXTES = {
    "hcy": {
        "label": "Hôpital Central de Yaoundé — Service de Médecine",
        "court": "Hôpital Central de Yaoundé",
        "etab": "Hôpital Central de Yaoundé · Service de Médecine",
        "params": hop_defauts_pour(
            HOP_NOMS[:8], {"J": 3, "G": 2}, {"J": 4, "G": 3}, {"J": 0, "G": 1}, 4
        ),
    },
    "hgy": {
        "label": "Hôpital Général de Yaoundé — Service des Urgences",
        "court": "Hôpital Général de Yaoundé",
        "etab": "Hôpital Général de Yaoundé · Service des Urgences",
        "params": hop_defauts_pour(
            HOP_NOMS[:10], {"J": 4, "G": 3}, {"J": 5, "G": 4}, {"J": 1, "G": 1}, 5
        ),
    },
}

EX_CONTEXTES = {
    "issea": {
        "label": "ISSEA — Institut Sous-régional de Statistique et d'Économie Appliquée (Yaoundé)",
        "court": "ISSEA · Ingénieur Financier et Actuaire",
        "etab": {
            "nom": "ISSEA — Institut Sous-régional de Statistique et d'Économie Appliquée",
            "annee": "2026-2027",
            "type": "Session normale",
        },
        "params": {"date_debut": "2026-12-14", "nb_jours": 10},
        "donnees": me.donnees_exemple(),
    },
    "uy1": {
        "label": "Université de Yaoundé I — Faculté des Sciences",
        "court": "UY1 · Faculté des Sciences",
        "etab": {
            "nom": "Université de Yaoundé I — Faculté des Sciences",
            "annee": "2026-2027",
            "type": "Session normale",
        },
        "params": {"date_debut": "2026-12-14", "nb_jours": 8},
        "donnees": {
            "examens": [
                {"matiere": m, "promotion": p, "effectif": e, "enseignant": t}
                for m, p, e, t in [
                    ("Analyse I", "L1 Informatique", 150, "Pr. Nkoulou"),
                    ("Algèbre I", "L1 Informatique", 150, "Dr. Mbarga"),
                    ("Introduction à la programmation", "L1 Informatique", 150, "Dr. Essomba"),
                    ("Physique générale", "L1 Informatique", 150, "Dr. Fotso"),
                    ("Structures de données", "L2 Informatique", 90, "Dr. Mbarga"),
                    ("Bases de données", "L2 Informatique", 90, "Dr. Tchoua"),
                    ("Systèmes d'exploitation", "L2 Informatique", 90, "Pr. Atangana"),
                    ("Probabilités", "L2 Informatique", 90, "Pr. Fouda"),
                    ("Analyse III", "L3 Mathématiques", 60, "Pr. Nkoulou"),
                    ("Algèbre III", "L3 Mathématiques", 60, "Dr. Ndongo"),
                    ("Topologie", "L3 Mathématiques", 60, "Pr. Atangana"),
                    ("Statistique inférentielle", "L3 Mathématiques", 60, "Pr. Fouda"),
                ]
            ],
            "salles": [
                {"nom": "Amphi 500", "capacite": 500},
                {"nom": "Amphi 200", "capacite": 200},
                {"nom": "Salle 101", "capacite": 80},
                {"nom": "Salle 102", "capacite": 80},
                {"nom": "Salle 201", "capacite": 60},
            ],
            "surveillants": [
                {"nom": n}
                for n in [
                    "Pr. Nkoulou", "Dr. Mbarga", "Dr. Essomba", "Dr. Fotso",
                    "Dr. Tchoua", "Pr. Atangana", "Pr. Fouda", "Dr. Ndongo",
                    "M. Abega", "Mme Biyiha", "M. Eboa", "Mme Fotso",
                ]
            ],
            "indispo": [],
        },
    },
}

ETAPES = [
    ("Session", "Établissement, année, dates"),
    ("Créneaux", "Durée & horaires"),
    ("Promotions & examens", "Matières, effectifs"),
    ("Salles", "Capacités"),
    ("Surveillants", "Indisponibilités"),
    ("Contraintes", "Règles & priorités"),
    ("Génération", "Lancement du calcul"),
]


# ---------------------------------------------------------------------------
# État & chargement des contextes
# ---------------------------------------------------------------------------
def nouvel_exam(ctx: str) -> dict:
    c = EX_CONTEXTES[ctx]
    params = copy.deepcopy(me.DEFAUTS)
    params.update(copy.deepcopy(c["params"]))
    return {
        "contexte": ctx,
        "step": 1,
        "etab": copy.deepcopy(c["etab"]),
        "params": params,
        "donnees": copy.deepcopy(c["donnees"]),
        "result": None,
        "resultats": None,
        "excel": None,
    }


def nouveau_hop(ctx: str) -> dict:
    c = HOP_CONTEXTES[ctx]
    return {
        "contexte": ctx,
        "etab": c["etab"],
        "params": copy.deepcopy(c["params"]),
        "result": None,
        "tableau": None,
        "excel": None,
    }


def init_state():
    if "exam" not in st.session_state:
        st.session_state.exam = nouvel_exam("issea")
    if "hop" not in st.session_state:
        st.session_state.hop = nouveau_hop("hcy")
    if "exam_epoch" not in st.session_state:
        st.session_state.exam_epoch = 0
    if "hop_epoch" not in st.session_state:
        st.session_state.hop_epoch = 0


def charger_exam(ctx: str):
    st.session_state.exam = nouvel_exam(ctx)
    st.session_state.exam_epoch += 1


def charger_hop(ctx: str):
    st.session_state.hop = nouveau_hop(ctx)
    st.session_state.hop_epoch += 1


# ---------------------------------------------------------------------------
# Validation examens (miroir de la version web)
# ---------------------------------------------------------------------------
def ex_horaires(p: dict):
    h, out = float(p["heure_debut"]), []
    while h + float(p["duree_creneau_h"]) <= float(p["heure_fin"]) + 1e-9:
        out.append((h, h + float(p["duree_creneau_h"])))
        h += float(p["duree_creneau_h"]) + float(p["pause_h"])
    return out


def ex_jours(p: dict):
    try:
        return me.generer_jours(p)
    except Exception:
        return []


def ex_controles(E: dict):
    p, d = E["params"], E["donnees"]
    jours = ex_jours(p)
    err = []
    if not d["examens"]:
        err.append("Aucun examen saisi (étape 3).")
    if not d["salles"]:
        err.append("Aucune salle saisie (étape 4).")
    if not ex_horaires(p) or not jours:
        err.append("Aucun créneau d'examen : vérifiez les jours travaillés et les horaires (étapes 1 et 2).")
    caps = sorted((int(s["capacite"] * p["taux_occupation"]) for s in d["salles"]), reverse=True)
    cap_max = sum(caps[: int(p["max_salles_par_examen"])])
    for ex in d["examens"]:
        if ex["effectif"] > cap_max:
            err.append(
                f"L'examen « {ex['matiere']} » ({ex['effectif']} étudiants) dépasse la capacité "
                f"des {p['max_salles_par_examen']} plus grandes salles ({cap_max} places)."
            )
    comptes = {}
    for ex in d["examens"]:
        comptes[ex["promotion"]] = comptes.get(ex["promotion"], 0) + 1
    for pr, n in comptes.items():
        if n > len(jours) * int(p["max_examens_par_jour_promo"]):
            err.append(
                f"La promotion « {pr} » a {n} examens mais la session ne permet que "
                f"{len(jours) * int(p['max_examens_par_jour_promo'])} épreuves pour elle : augmentez le nombre de jours."
            )
    if len(d["surveillants"]) < int(p["nb_surveillants_par_salle"]):
        err.append("Pas assez de surveillants pour couvrir une seule salle.")
    return err


def ex_validation_etape(n: int, E: dict):
    p, d, m = E["params"], E["donnees"], []
    if n == 1:
        if not str(E["etab"]["nom"]).strip():
            m.append("Nom de l'établissement")
        if not str(E["etab"]["annee"]).strip():
            m.append("Année académique")
        if not E["etab"]["type"]:
            m.append("Type de session")
        if not p["date_debut"]:
            m.append("Date de début")
        if not int(p["nb_jours"]) >= 1:
            m.append("Nombre de jours d'examen (≥ 1)")
        if not p["jours_travailles"]:
            m.append("Au moins un jour travaillé")
    elif n == 2:
        if not float(p["duree_creneau_h"]) > 0:
            m.append("Durée d'un créneau (> 0)")
        if not float(p["heure_fin"]) > float(p["heure_debut"]):
            m.append("Heure de fin postérieure à l'heure de début")
        if not ex_horaires(p):
            m.append("Au moins un créneau possible")
    elif n == 3:
        if not d["examens"]:
            m.append("Au moins un examen")
        for i, e in enumerate(d["examens"]):
            if not str(e.get("matiere", "")).strip():
                m.append(f"Examen {i + 1} : intitulé")
            if not str(e.get("promotion", "")).strip():
                m.append(f"Examen {i + 1} : promotion")
            if not (e.get("effectif") or 0) >= 1:
                m.append(f"Examen {i + 1} : effectif (≥ 1)")
    elif n == 4:
        if not d["salles"]:
            m.append("Au moins une salle")
        for i, s in enumerate(d["salles"]):
            if not str(s.get("nom", "")).strip():
                m.append(f"Salle {i + 1} : nom")
            if not (s.get("capacite") or 0) >= 1:
                m.append(f"Salle {i + 1} : capacité (≥ 1)")
    elif n == 5:
        if len(d["surveillants"]) < int(p["nb_surveillants_par_salle"]):
            m.append(f"Au moins {p['nb_surveillants_par_salle']} surveillants")
        for i, s in enumerate(d["surveillants"]):
            if not str(s.get("nom", "")).strip():
                m.append(f"Surveillant {i + 1} : nom")
    elif n == 6:
        if not int(p["nb_surveillants_par_salle"]) >= 1:
            m.append("Surveillants par salle (≥ 1)")
        if not int(p["max_examens_par_jour_promo"]) >= 1:
            m.append("Examens max / jour / promotion (≥ 1)")
        if not int(p["max_salles_par_examen"]) >= 1:
            m.append("Salles max par examen (≥ 1)")
        if not int(p["max_surveillances_par_jour"]) >= 1:
            m.append("Surveillances max / jour (≥ 1)")
        if not (0 < float(p["taux_occupation"]) <= 1):
            m.append("Taux d'occupation (entre 0 et 100 %)")
    elif n == 7:
        m.extend(ex_controles(E))
        if not int(p["temps_max"]) >= 5:
            m.append("Temps de calcul (≥ 5 s)")
    return m


def ex_peut_aller_a(n: int, E: dict):
    return all(not ex_validation_etape(k, E) for k in range(1, n))


# ---------------------------------------------------------------------------
# Helpers d'affichage
# ---------------------------------------------------------------------------
def banner_validation(n: int, E: dict):
    m = ex_validation_etape(n, E)
    if not m:
        st.success("Étape complète. Toutes les informations requises sont saisies — vous pouvez continuer.")
    else:
        st.error("Pour quitter cette étape, complétez :\n" + "\n".join(f"- {x}" for x in m))


def df_to_records(df: pd.DataFrame):
    if df is None or df.empty:
        return []
    df = df.where(pd.notnull(df), None)
    return df.to_dict("records")


def make_df(records, schema: dict) -> pd.DataFrame:
    """DataFrame typé pour st.data_editor (évite les colonnes float vides)."""
    df = pd.DataFrame(records)
    for col, dtype in schema.items():
        if col not in df.columns:
            df[col] = pd.Series(dtype=dtype)
        else:
            df[col] = df[col].astype(dtype)
    return df[list(schema.keys())]


EXAMENS_SCHEMA = {"matiere": "object", "promotion": "object", "effectif": "float", "enseignant": "object"}
SALLES_SCHEMA = {"nom": "object", "capacite": "float"}
SURV_SCHEMA = {"nom": "object"}
INDISPO_SCHEMA = {"surveillant": "object", "date": "object", "creneau": "float"}
CONGES_SCHEMA = {"nom": "object", "jour": "object"}


def exam_excel_bytes(E: dict) -> bytes:
    meta = {
        "statut": (E.get("result") or {}).get("statut", "MANUEL"),
        "objectif": (E.get("result") or {}).get("objectif", 0),
        "temps": (E.get("result") or {}).get("temps", 0),
    }
    return me.exporter_excel(E["params"], E["donnees"], E["resultats"], meta).getvalue()


def hop_excel_bytes(H: dict) -> bytes:
    penalite = (H.get("result") or {}).get("penalite")
    return mh.exporter_excel(H["params"], H["tableau"], penalite).getvalue()


def generer_examens():
    E = st.session_state.exam
    with st.spinner("Génération du planning en cours (OR-Tools CP-SAT)…"):
        res = me.session_complete(E["params"], E["donnees"])
    E["result"] = res
    if res.get("ok"):
        E["resultats"] = copy.deepcopy(res["resultats"])
        E["excel"] = exam_excel_bytes(E)
        st.success(
            f"Planning généré : {res['statut']} · {len(res['resultats'])} examens placés · "
            f"objectif {res['objectif']} · {res['temps']} s"
        )
    else:
        E["resultats"] = None
        E["excel"] = None
        st.error("\n".join(res.get("erreurs", ["Aucun planning trouvé."])))


def generer_hopital():
    H = st.session_state.hop
    with st.spinner("Génération du planning hospitalier (OR-Tools CP-SAT)…"):
        res = mh.resoudre(H["params"])
    H["result"] = res
    if res.get("ok"):
        H["tableau"] = copy.deepcopy(res["tableau"])
        H["excel"] = hop_excel_bytes(H)
        st.success(f"Planning généré : {res['statut']} · pénalité {res['penalite']} · {res['temps']} s")
    else:
        H["tableau"] = None
        H["excel"] = None
        st.error("\n".join(res.get("erreurs", ["Aucune solution."])))


# ---------------------------------------------------------------------------
# Module EXAMENS — assistant 7 étapes
# ---------------------------------------------------------------------------
def render_examens():
    E = st.session_state.exam
    epoch = st.session_state.exam_epoch
    step = E["step"]
    st.header("🎓 Planning des examens universitaires")
    st.caption(EX_CONTEXTES[E["contexte"]]["label"])
    st.progress(step / 7, text=f"Étape {step}/7 — {ETAPES[step - 1][0]}")

    if step > 1:
        if st.button("← Précédent", key=f"ex_prev_{epoch}_{step}"):
            E["step"] -= 1
            st.rerun()

    banner_validation(step, E)
    submitted = False
    vals = {}

    with st.form(key=f"ex_form_{epoch}_{step}"):
        if step == 1:
            vals["nom"] = st.text_input("Nom de l'établissement", value=E["etab"]["nom"], key=f"ex_nom_{epoch}")
            vals["annee"] = st.text_input("Année académique", value=E["etab"]["annee"], key=f"ex_annee_{epoch}")
            types = ["Session normale", "Session de rattrapage", "Session spéciale"]
            idx = types.index(E["etab"]["type"]) if E["etab"]["type"] in types else 0
            vals["type"] = st.selectbox("Type de session", types, index=idx, key=f"ex_type_{epoch}")
            vals["date_debut"] = st.date_input(
                "Date de début", value=date.fromisoformat(E["params"]["date_debut"]), key=f"ex_date_{epoch}"
            )
            vals["nb_jours"] = st.number_input(
                "Nombre de jours d'examen", min_value=1, max_value=60,
                value=int(E["params"]["nb_jours"]), step=1, key=f"ex_nbj_{epoch}"
            )
            vals["jours_travailles"] = st.multiselect(
                "Jours travaillés", options=list(range(7)), default=E["params"]["jours_travailles"],
                format_func=lambda i: JOURS_FR[i], key=f"ex_jours_{epoch}"
            )
            vals["feries"] = st.text_area(
                "Jours fériés (AAAA-MM-JJ, un par ligne)",
                value="\n".join(E["params"].get("jours_feries", [])), key=f"ex_feries_{epoch}"
            )
        elif step == 2:
            vals["duree"] = st.number_input(
                "Durée d'un créneau (h)", min_value=0.5, max_value=8.0,
                value=float(E["params"]["duree_creneau_h"]), step=0.5, key=f"ex_duree_{epoch}"
            )
            vals["debut"] = st.number_input(
                "Heure de début", min_value=0.0, max_value=23.0,
                value=float(E["params"]["heure_debut"]), step=0.5, key=f"ex_debut_{epoch}"
            )
            vals["fin"] = st.number_input(
                "Heure de fin", min_value=0.0, max_value=24.0,
                value=float(E["params"]["heure_fin"]), step=0.5, key=f"ex_fin_{epoch}"
            )
            vals["pause"] = st.number_input(
                "Pause entre créneaux (h)", min_value=0.0, max_value=4.0,
                value=float(E["params"]["pause_h"]), step=0.25, key=f"ex_pause_{epoch}"
            )
            horaires = ex_horaires({
                "duree_creneau_h": vals["duree"], "heure_debut": vals["debut"],
                "heure_fin": vals["fin"], "pause_h": vals["pause"],
            })
            st.info(
                "Créneaux : " + (" | ".join(f"{int(a):02d}h{int(round((a % 1) * 60)):02d}-"
                                           f"{int(b):02d}h{int(round((b % 1) * 60)):02d}" for a, b in horaires)
                                if horaires else "aucun")
            )
        elif step == 3:
            df = make_df(E["donnees"]["examens"], EXAMENS_SCHEMA)
            vals["examens"] = st.data_editor(
                df, num_rows="dynamic", width="stretch", key=f"ex_examens_{epoch}",
                column_config={
                    "matiere": st.column_config.TextColumn("Matière", required=True),
                    "promotion": st.column_config.TextColumn("Promotion", required=True),
                    "effectif": st.column_config.NumberColumn("Effectif", min_value=1, step=1, required=True),
                    "enseignant": st.column_config.TextColumn("Enseignant"),
                },
            )
        elif step == 4:
            df = make_df(E["donnees"]["salles"], SALLES_SCHEMA)
            vals["salles"] = st.data_editor(
                df, num_rows="dynamic", width="stretch", key=f"ex_salles_{epoch}",
                column_config={
                    "nom": st.column_config.TextColumn("Salle", required=True),
                    "capacite": st.column_config.NumberColumn("Capacité", min_value=1, step=1, required=True),
                },
            )
        elif step == 5:
            df = make_df(E["donnees"]["surveillants"], SURV_SCHEMA)
            vals["surveillants"] = st.data_editor(
                df, num_rows="dynamic", width="stretch", key=f"ex_surv_{epoch}",
                column_config={"nom": st.column_config.TextColumn("Surveillant", required=True)},
            )
            di = make_df(E["donnees"].get("indispo", []), INDISPO_SCHEMA)
            vals["indispo"] = st.data_editor(
                di, num_rows="dynamic", width="stretch", key=f"ex_indispo_{epoch}",
                column_config={
                    "surveillant": st.column_config.TextColumn("Surveillant"),
                    "date": st.column_config.TextColumn("Date (AAAA-MM-JJ)"),
                    "creneau": st.column_config.NumberColumn("Créneau (1, 2… ou vide = journée)", min_value=1, step=1),
                },
            )
        elif step == 6:
            vals["nb_surv_salle"] = st.number_input(
                "Surveillants par salle", min_value=1, max_value=10,
                value=int(E["params"]["nb_surveillants_par_salle"]), step=1, key=f"ex_nbsurv_{epoch}"
            )
            vals["max_surv_jour"] = st.number_input(
                "Surveillances max / jour", min_value=1, max_value=10,
                value=int(E["params"]["max_surveillances_par_jour"]), step=1, key=f"ex_maxsurv_{epoch}"
            )
            vals["max_ex_jour_promo"] = st.number_input(
                "Examens max / jour / promotion", min_value=1, max_value=5,
                value=int(E["params"]["max_examens_par_jour_promo"]), step=1, key=f"ex_maxex_{epoch}"
            )
            vals["max_salles"] = st.number_input(
                "Salles max par examen", min_value=1, max_value=10,
                value=int(E["params"]["max_salles_par_examen"]), step=1, key=f"ex_maxsalles_{epoch}"
            )
            vals["taux"] = st.slider(
                "Taux d'occupation des salles (%)", min_value=10, max_value=100,
                value=int(round(float(E["params"]["taux_occupation"]) * 100)), step=5, key=f"ex_taux_{epoch}"
            )
            vals["inter_consec_promo"] = st.checkbox(
                "Interdire les examens consécutifs pour une promotion",
                value=bool(E["params"]["interdire_consecutifs_promo"]), key=f"ex_consec_{epoch}"
            )
            vals["inter_consec_surv"] = st.checkbox(
                "Interdire les surveillances consécutives",
                value=bool(E["params"]["interdire_surveillances_consecutives"]), key=f"ex_consecsurv_{epoch}"
            )
        elif step == 7:
            vals["temps_max"] = st.number_input(
                "Temps de calcul max (s)", min_value=5, max_value=300,
                value=int(E["params"]["temps_max"]), step=5, key=f"ex_temps_{epoch}"
            )
            with st.expander("Pondérations de l'objectif (avancé)"):
                for k, label in [
                    ("poids_jours_utilises", "Jours utilisés"),
                    ("poids_dernier_creneau", "Dernier créneau"),
                    ("poids_samedi", "Samedi"),
                    ("poids_salle_utilisee", "Salle utilisée"),
                    ("poids_place_perdue", "Place perdue"),
                    ("poids_equilibre_charge", "Équilibre de charge"),
                    ("poids_jours_consecutifs_promo", "Jours consécutifs promotion"),
                ]:
                    vals[k] = st.number_input(
                        label, min_value=0, max_value=500, value=int(E["params"][k]), step=1,
                        key=f"ex_{k}_{epoch}"
                    )
            errs = ex_controles(E)
            if errs:
                st.error("Contrôles bloquants :\n" + "\n".join(f"- {x}" for x in errs))
            else:
                st.success("Contrôles de faisabilité validés. Vous pouvez générer le planning.")

        submitted = st.form_submit_button(
            "Suivant →" if step < 7 else "🚀 Générer le planning",
            type="primary", width="stretch",
        )

    if submitted:
        if step == 1:
            E["etab"]["nom"] = vals["nom"]
            E["etab"]["annee"] = vals["annee"]
            E["etab"]["type"] = vals["type"]
            E["params"]["date_debut"] = vals["date_debut"].isoformat()
            E["params"]["nb_jours"] = int(vals["nb_jours"])
            E["params"]["jours_travailles"] = vals["jours_travailles"]
            E["params"]["jours_feries"] = [x.strip() for x in vals["feries"].splitlines() if x.strip()]
        elif step == 2:
            E["params"]["duree_creneau_h"] = float(vals["duree"])
            E["params"]["heure_debut"] = float(vals["debut"])
            E["params"]["heure_fin"] = float(vals["fin"])
            E["params"]["pause_h"] = float(vals["pause"])
        elif step == 3:
            recs = df_to_records(vals["examens"])
            for r in recs:
                if r.get("effectif") is not None:
                    r["effectif"] = int(r["effectif"])
            E["donnees"]["examens"] = recs
        elif step == 4:
            recs = df_to_records(vals["salles"])
            for r in recs:
                if r.get("capacite") is not None:
                    r["capacite"] = int(r["capacite"])
            E["donnees"]["salles"] = recs
        elif step == 5:
            E["donnees"]["surveillants"] = df_to_records(vals["surveillants"])
            recs = df_to_records(vals["indispo"])
            for r in recs:
                if r.get("creneau") is not None:
                    r["creneau"] = int(r["creneau"])
            E["donnees"]["indispo"] = recs
        elif step == 6:
            E["params"]["nb_surveillants_par_salle"] = int(vals["nb_surv_salle"])
            E["params"]["max_surveillances_par_jour"] = int(vals["max_surv_jour"])
            E["params"]["max_examens_par_jour_promo"] = int(vals["max_ex_jour_promo"])
            E["params"]["max_salles_par_examen"] = int(vals["max_salles"])
            E["params"]["taux_occupation"] = float(vals["taux"]) / 100.0
            E["params"]["interdire_consecutifs_promo"] = bool(vals["inter_consec_promo"])
            E["params"]["interdire_surveillances_consecutives"] = bool(vals["inter_consec_surv"])
        elif step == 7:
            E["params"]["temps_max"] = int(vals["temps_max"])
            for k in [
                "poids_jours_utilises", "poids_dernier_creneau", "poids_samedi",
                "poids_salle_utilisee", "poids_place_perdue", "poids_equilibre_charge",
                "poids_jours_consecutifs_promo",
            ]:
                E["params"][k] = int(vals[k])

        manquants = ex_validation_etape(step, E)
        if manquants:
            st.error("Informations manquantes :\n" + "\n".join(f"- {x}" for x in manquants))
        elif step < 7:
            E["step"] += 1
            st.rerun()
        else:
            generer_examens()

    if E.get("resultats"):
        st.divider()
        st.subheader("Résultats")
        res = E["result"]
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Statut", res["statut"])
        c2.metric("Examens placés", len(E["resultats"]))
        c3.metric("Jours utilisés", res["jours_utilises"])
        c4.metric("Salles utilisées", res["salles_utilisees"])
        lignes = []
        for r in sorted(E["resultats"], key=lambda x: (x["t"], x["promotion"])):
            for s in r["salles"]:
                lignes.append({
                    "Date": r["date"], "Horaire": r["horaire"], "Matière": r["matiere"],
                    "Promotion": r["promotion"], "Salle": s["nom"], "Étudiants": s["etudiants"],
                    "Surveillants": ", ".join(s["surveillants"]),
                })
        st.dataframe(pd.DataFrame(lignes), width="stretch", hide_index=True)
        if not E.get("excel"):
            E["excel"] = exam_excel_bytes(E)
        st.download_button(
            "📊 Télécharger le planning Excel", data=E["excel"],
            file_name="planning_examens.xlsx", mime=XLSX_MIME, type="primary",
            width="stretch",
        )


# ---------------------------------------------------------------------------
# Module HÔPITAL
# ---------------------------------------------------------------------------
def render_hopital():
    H = st.session_state.hop
    epoch = st.session_state.hop_epoch
    p = H["params"]
    st.header("🏥 Planning hospitalier")
    st.caption(HOP_CONTEXTES[H["contexte"]]["label"])

    H["etab"] = st.text_input("Établissement / service", value=H["etab"], key=f"hop_etab_{epoch}")

    tab_params, tab_personnel, tab_gen = st.tabs(["Paramètres", "Personnel & congés", "Contrôle & génération"])

    with tab_params:
        c1, c2, c3 = st.columns(3)
        with c1:
            st.subheader("Besoin minimal")
            p["besoin"]["J"] = st.number_input("Jour (J)", min_value=0, max_value=50, value=int(p["besoin"]["J"]), key=f"hop_bj_{epoch}")
            p["besoin"]["G"] = st.number_input("Garde (G)", min_value=0, max_value=50, value=int(p["besoin"]["G"]), key=f"hop_bg_{epoch}")
        with c2:
            st.subheader("Effectif maximal")
            p["effectif_max"]["J"] = st.number_input("Jour (J) ", min_value=0, max_value=50, value=int(p["effectif_max"]["J"]), key=f"hop_mj_{epoch}")
            p["effectif_max"]["G"] = st.number_input("Garde (G) ", min_value=0, max_value=50, value=int(p["effectif_max"]["G"]), key=f"hop_mg_{epoch}")
        with c3:
            st.subheader("Marge de sécurité")
            p["marge"]["J"] = st.number_input("Jour (J)  ", min_value=0, max_value=20, value=int(p["marge"]["J"]), key=f"hop_marj_{epoch}")
            p["marge"]["G"] = st.number_input("Garde (G)  ", min_value=0, max_value=20, value=int(p["marge"]["G"]), key=f"hop_marg_{epoch}")
        p["specialiste_requis"] = st.multiselect(
            "Créneaux nécessitant un spécialiste", ["J", "G"], default=p["specialiste_requis"], key=f"hop_spec_{epoch}"
        )
        c4, c5, c6 = st.columns(3)
        p["jours_repos_min"] = c4.number_input("Repos min / semaine", min_value=0, max_value=6, value=int(p["jours_repos_min"]), key=f"hop_repos_{epoch}")
        p["max_jours_consecutifs"] = c5.number_input("Jours consécutifs max", min_value=1, max_value=7, value=int(p["max_jours_consecutifs"]), key=f"hop_consec_{epoch}")
        p["semaine_cyclique"] = c6.checkbox("Semaine cyclique", value=bool(p["semaine_cyclique"]), key=f"hop_cyc_{epoch}")
        c7, c8, c9, c10 = st.columns(4)
        p["poids_marge"] = c7.number_input("Poids marge", min_value=0, max_value=200, value=int(p["poids_marge"]), key=f"hop_pm_{epoch}")
        p["poids_equite"] = c8.number_input("Poids équité", min_value=0, max_value=200, value=int(p["poids_equite"]), key=f"hop_pe_{epoch}")
        p["poids_preference"] = c9.number_input("Poids préférences", min_value=0, max_value=200, value=int(p["poids_preference"]), key=f"hop_pp_{epoch}")
        p["temps_max"] = c10.number_input("Temps max (s)", min_value=5, max_value=300, value=int(p["temps_max"]), step=5, key=f"hop_temps_{epoch}")

    with tab_personnel:
        noms_txt = st.text_area(
            "Personnel (un nom par ligne)", value="\n".join(p["noms"]), height=220, key=f"hop_noms_{epoch}"
        )
        noms = [x.strip() for x in noms_txt.splitlines() if x.strip()]
        p["noms"] = noms
        p["nb_personnel"] = len(noms)
        p["nb_specialistes"] = st.number_input(
            "Nombre de spécialistes (premiers de la liste)", min_value=0, max_value=100,
            value=int(p["nb_specialistes"]), key=f"hop_nbspec_{epoch}"
        )
        st.caption("Les spécialistes sont les premiers noms de la liste.")
        conges_df = make_df(p["conges"], CONGES_SCHEMA)
        conges_edit = st.data_editor(
            conges_df, num_rows="dynamic", width="stretch", key=f"hop_conges_{epoch}",
            column_config={
                "nom": st.column_config.SelectboxColumn("Personnel", options=noms, required=True),
                "jour": st.column_config.SelectboxColumn("Jour", options=mh.JOURS, required=True),
            },
        )
        p["conges"] = [[r["nom"], r["jour"]] for r in df_to_records(conges_edit) if r.get("nom") and r.get("jour")]
        souhaits_df = make_df([[n, mh.JOURS[int(j)]] for n, j in p["souhaits_repos"]], CONGES_SCHEMA)
        souhaits_edit = st.data_editor(
            souhaits_df, num_rows="dynamic", width="stretch", key=f"hop_souhaits_{epoch}",
            column_config={
                "nom": st.column_config.SelectboxColumn("Personnel", options=noms, required=True),
                "jour": st.column_config.SelectboxColumn("Jour", options=mh.JOURS, required=True),
            },
        )
        p["souhaits_repos"] = [
            [r["nom"], mh.JOURS.index(r["jour"])]
            for r in df_to_records(souhaits_edit) if r.get("nom") and r.get("jour") in mh.JOURS
        ]

    with tab_gen:
        ctrl = mh.controler(p)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Personnel", ctrl["personnel"])
        c2.metric("Besoin hebdo", ctrl["besoin_hebdo"])
        c3.metric("Capacité", ctrl["capacite"])
        c4.metric("Capacité spécialistes", ctrl["capacite_specialistes"])
        erreurs = list(ctrl["erreurs"])
        if not noms:
            erreurs.append("Ajoutez au moins un membre du personnel.")
        if int(p["nb_specialistes"]) > len(noms):
            erreurs.append("Le nombre de spécialistes dépasse l'effectif.")
        if erreurs:
            st.error("Génération bloquée :\n" + "\n".join(f"- {x}" for x in erreurs))
        else:
            st.success("Contrôle de faisabilité validé. Vous pouvez générer le planning.")
        if st.button("🚀 Générer le planning", type="primary", disabled=bool(erreurs), width="stretch"):
            generer_hopital()

    if H.get("result") and H["result"].get("ok") and H.get("tableau") is not None:
        st.divider()
        st.subheader("Résultats")
        res = H["result"]
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Statut", res["statut"])
        c2.metric("Pénalité", res["penalite"])
        c3.metric("Temps (s)", res["temps"])
        c4.metric("Écart-type gardes", res["ecart_type_gardes"])
        grid = pd.DataFrame(H["tableau"], index=res["personnel"], columns=mh.JOURS)
        edited = st.data_editor(
            grid, width="stretch", key=f"hop_grid_{epoch}",
            column_config={j: st.column_config.SelectboxColumn(j, options=["J", "G", "-", "C"], required=True) for j in mh.JOURS},
        )
        H["tableau"] = edited.values.tolist()
        stats = pd.DataFrame(res["stats"])
        st.dataframe(stats, width="stretch", hide_index=True)
        H["excel"] = hop_excel_bytes(H)
        st.download_button(
            "📊 Télécharger le planning Excel", data=H["excel"],
            file_name="planning_hopital.xlsx", mime=XLSX_MIME, type="primary",
            width="stretch",
        )


# ---------------------------------------------------------------------------
# Sidebar & routeur
# ---------------------------------------------------------------------------
def main():
    init_state()
    st.sidebar.title("📊 PlanOptima")
    module = st.sidebar.radio(
        "Module", ["Planning des examens", "Planning hospitalier"], key="module_radio"
    )
    st.sidebar.divider()
    if module == "Planning des examens":
        ctx = st.sidebar.selectbox(
            "Contexte par défaut", list(EX_CONTEXTES.keys()),
            format_func=lambda k: EX_CONTEXTES[k]["court"],
            index=list(EX_CONTEXTES.keys()).index(st.session_state.exam["contexte"]),
            key="exam_ctx_select",
        )
        if ctx != st.session_state.exam["contexte"]:
            charger_exam(ctx)
            st.rerun()
        if st.sidebar.button("Réinitialiser le contexte", width="stretch"):
            charger_exam(st.session_state.exam["contexte"])
            st.rerun()
        st.sidebar.caption("Toutes les étapes sont pré-remplies : cliquez simplement sur « Suivant ».")
        render_examens()
    else:
        ctx = st.sidebar.selectbox(
            "Contexte par défaut", list(HOP_CONTEXTES.keys()),
            format_func=lambda k: HOP_CONTEXTES[k]["court"],
            index=list(HOP_CONTEXTES.keys()).index(st.session_state.hop["contexte"]),
            key="hop_ctx_select",
        )
        if ctx != st.session_state.hop["contexte"]:
            charger_hop(ctx)
            st.rerun()
        if st.sidebar.button("Réinitialiser le contexte ", width="stretch"):
            charger_hop(st.session_state.hop["contexte"])
            st.rerun()
        render_hopital()
    st.sidebar.divider()
    st.sidebar.caption("Moteur : OR-Tools CP-SAT · Python")


if __name__ == "__main__":
    main()
