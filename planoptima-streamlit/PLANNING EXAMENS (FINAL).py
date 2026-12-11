import os
import platform
import subprocess
import sys
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta

import pandas as pd
from ortools.sat.python import cp_model
from openpyxl import Workbook
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# 1. PARAMETRES A MODIFIER
FICHIER_DONNEES = "donnees_examens.xlsx"
FICHIER_SORTIE = "planning_examens.xlsx"

DUREE_CRENEAU_H = 3          # <<< DUREE D'UN CRENEAU EN HEURES (2, 3, 2.5, ...)
HEURE_DEBUT_JOURNEE = 8.0    # premiere epreuve a 8h00
HEURE_FIN_JOURNEE = 19.0     # aucune epreuve ne finit apres 19h00
PAUSE_ENTRE_CRENEAUX_H = 1.0 # pause entre deux creneaux d'une meme journee

# Session 
DATE_DEBUT_SESSION = date(2026, 12, 14)
NB_JOURS_SESSION = 10            # nombre de jours d'examens (jours travailles)
JOURS_TRAVAILLES = [0, 1, 2, 3, 4, 5]   # 0 = lundi ... 5 = samedi, 6 = dimanche
JOURS_FERIES = []                # ex. [date(2026, 12, 25)]

#  Salles 
TAUX_OCCUPATION_SALLE = 1.0   # 0.5 = une place sur deux (espacement entre etudiants)
MAX_SALLES_PAR_EXAMEN = 3     # un examen peut etre reparti sur 3 salles au plus

#  Promotions 
MAX_EXAMENS_PAR_JOUR_PROMO = 1               # max d'examens par jour pour une promotion
INTERDIRE_CRENEAUX_CONSECUTIFS_PROMO = True  # pas deux examens d'affilee pour une promotion

#  Surveillance 
NB_SURVEILLANTS_PAR_SALLE = 2
MAX_SURVEILLANCES_PAR_JOUR = 2
INTERDIRE_SURVEILLANCES_CONSECUTIVES = True  # comme "pas deux gardes consecutives"

#  Objectif (poids des criteres souples) 
POIDS_JOURS_UTILISES = 100     # session la plus courte possible
POIDS_DERNIER_CRENEAU = 3      # eviter le dernier creneau de la journee
POIDS_SAMEDI = 8               # eviter le samedi
POIDS_SALLE_UTILISEE = 10      # limiter le nombre de salles par examen
POIDS_PLACE_PERDUE = 1         # limiter les places vides
POIDS_EQUILIBRE_CHARGE = 20    # equilibrer la charge de surveillance
POIDS_JOURS_CONSECUTIFS_PROMO = 15   # laisser un jour de repos aux promotions

TEMPS_MAX_SECONDES = 60        # duree maximale de la recherche
OUVRIR_EXCEL_A_LA_FIN = True


# 2. OUTILS

JOURS_FR = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]


def fmt_h(h):
    heures = int(h)
    minutes = int(round((h - heures) * 60))
    return f"{heures:02d}h{minutes:02d}"


def vide(v):
    if v is None:
        return True
    if isinstance(v, str):
        return v.strip() == ""
    try:
        return bool(pd.isna(v))
    except (TypeError, ValueError):
        return False


def generer_jours():
    jours = []
    d = DATE_DEBUT_SESSION
    while len(jours) < NB_JOURS_SESSION:
        if d.weekday() in JOURS_TRAVAILLES and d not in JOURS_FERIES:
            jours.append(d)
        d += timedelta(days=1)
    return jours


def generer_creneaux(jours):
    horaires = []
    h = HEURE_DEBUT_JOURNEE
    while h + DUREE_CRENEAU_H <= HEURE_FIN_JOURNEE + 1e-9:
        horaires.append((h, h + DUREE_CRENEAU_H))
        h += DUREE_CRENEAU_H + PAUSE_ENTRE_CRENEAUX_H
    if not horaires:
        raise ValueError("Aucun creneau possible : verifier DUREE_CRENEAU_H et les heures de la journee.")
    creneaux = []
    for di, d in enumerate(jours):
        for k, (a, b) in enumerate(horaires):
            creneaux.append({
                "t": len(creneaux), "jour": di, "pos": k, "date": d,
                "debut": a, "fin": b, "label": f"{fmt_h(a)} - {fmt_h(b)}",
            })
    return horaires, creneaux

# 3. DONNEES

def creer_donnees_exemple():
    """Cree un fichier d'exemple (donnees fictives) pour tester le programme."""
    exemples = [
        # matiere, promotion, effectif, enseignant
        ("Programmation VBA", "IFA 3", 120, "Mme CHASSEUP"),
        ("Algebre lineaire", "IFA 3", 120, "Dr. Ndongo"),
        ("Introduction a la finance", "IFA 3", 120, "Dr. Essomba"),
        ("Programmation Python", "IFA 3", 120, "Dr. Mbarga"),
        ("Comptabilite generale", "IFA 3", 120, "Dr. Tchoua"),
        ("Probabilites", "IFA 4", 85, "Pr. Fouda"),
        ("Statistique descriptive", "IFA 4", 85, "Dr. Ndongo"),
        ("Microeconomie", "IFA 4", 85, "Dr. Tchoua"),
        ("Mathematiques financieres", "IFA 4", 85, "Dr. Essomba"),
        ("Algorithmique", "IFA 4", 85, "Dr. Mbarga"),
        ("Probabilite et statistique inferentielle", "IFA 5", 45, "Pr. Atangana"),
        ("Conception des bases de donnees", "IFA 5", 45, "Dr. Mbarga"),
        ("Recherche operationnelle", "IFA 5", 45, "Dr. Nkoulou"),
        ("Econometrie", "IFA 5", 45, "Pr. Fouda"),
        ("Theorie du portefeuille", "IFA 5", 45, "Dr. Essomba"),
        ("Econometrie des series temporelles", "Master Recherche IFA", 30, "Pr. Fouda"),
        ("Econometrie des panels", "Master Recherche IFA", 30, "Dr. Nkoulou"),
        ("Methodes bayesiennes", "Master Recherche IFA", 30, "Pr. Atangana"),
        ("Economie du developpement", "Master Recherche IFA", 30, "Dr. Tchoua"),
        ("Mathematiques appliquees", "Master Recherche IFA", 30, "Dr. Ndongo"),
    ]
    examens = pd.DataFrame(exemples, columns=["matiere", "promotion", "effectif", "enseignant"])
    salles = pd.DataFrame([
        ("Amphi 250", 250), ("Amphi 150", 150), ("Salle A101", 60),
        ("Salle A102", 60), ("Salle B201", 80), ("Salle B202", 40),
    ], columns=["salle", "capacite"])
    noms = ["Dr. Mbarga", "Dr. Nkoulou", "Pr. Fouda", "Dr. Essomba",
            "M. Abega", "Mme Biyiha", "M. Chindji", "Mme Dikongue",
            "M. Eboa", "Mme Fotso", "M. Gwet", "Mme Hiol"]
    surveillants = pd.DataFrame(noms, columns=["nom"])
    jours = generer_jours()
    indispo = pd.DataFrame([
        ("M. Abega", jours[0], None),
        ("Mme Fotso", jours[1], 1),
    ], columns=["surveillant", "date", "creneau"])
    with pd.ExcelWriter(FICHIER_DONNEES, engine="openpyxl") as w:
        examens.to_excel(w, sheet_name="Examens", index=False)
        salles.to_excel(w, sheet_name="Salles", index=False)
        surveillants.to_excel(w, sheet_name="Surveillants", index=False)
        indispo.to_excel(w, sheet_name="Indisponibilites", index=False)
    print(f"[info] Fichier d'exemple cree : {FICHIER_DONNEES} (modifiez-le avec vos vraies donnees).")


def lire_donnees():
    if not os.path.exists(FICHIER_DONNEES):
        creer_donnees_exemple()
    xl = pd.ExcelFile(FICHIER_DONNEES)


    def feuille(nom):
        df = pd.read_excel(xl, sheet_name=nom)
        df.columns = [str(c).strip().lower() for c in df.columns]
        return df

    examens = []
    for r in feuille("Examens").to_dict("records"):
        if vide(r.get("matiere")):
            continue
        examens.append({
            "matiere": str(r["matiere"]).strip(),
            "promotion": str(r["promotion"]).strip(),
            "effectif": int(r["effectif"]),
            "enseignant": "" if vide(r.get("enseignant")) else str(r["enseignant"]).strip(),
        })
    salles = []
    for r in feuille("Salles").to_dict("records"):
        if vide(r.get("salle")):
            continue
        salles.append({"nom": str(r["salle"]).strip(), "capacite": int(r["capacite"])})
    surveillants = []
    for r in feuille("Surveillants").to_dict("records"):
        if vide(r.get("nom")):
            continue
        surveillants.append({"nom": str(r["nom"]).strip()})
    if "Indisponibilites" in xl.sheet_names:
        indispo = feuille("Indisponibilites")
    else:
        indispo = pd.DataFrame(columns=["surveillant", "date", "creneau"])
    return examens, salles, surveillants, indispo


def construire_disponibilites(surveillants, creneaux, indispo):
    index = {s["nom"]: p for p, s in enumerate(surveillants)}
    dispo = [[True] * len(creneaux) for _ in surveillants]
    for r in indispo.to_dict("records"):
        nom = "" if vide(r.get("surveillant")) else str(r["surveillant"]).strip()
        if nom not in index:
            if nom:
                print(f"[attention] Indisponibilite ignoree : surveillant inconnu '{nom}'.")
            continue
        if vide(r.get("date")):
            continue
        d = pd.to_datetime(r["date"]).date()
        pos = r.get("creneau")
        for c in creneaux:
            if c["date"] == d and (vide(pos) or c["pos"] == int(pos) - 1):
                dispo[index[nom]][c["t"]] = False
    return dispo


def verifier_donnees(examens, salles, surveillants, nb_jours):
    erreurs = []
    caps = sorted((int(s["capacite"] * TAUX_OCCUPATION_SALLE) for s in salles), reverse=True)
    cap_max = sum(caps[:MAX_SALLES_PAR_EXAMEN])
    for ex in examens:
        if ex["effectif"] > cap_max:
            erreurs.append(f"L'examen '{ex['matiere']}' ({ex['effectif']} etudiants) depasse la capacite "
                           f"des {MAX_SALLES_PAR_EXAMEN} plus grandes salles ({cap_max} places).")
    for promo, n in Counter(ex["promotion"] for ex in examens).items():
        if n > nb_jours * MAX_EXAMENS_PAR_JOUR_PROMO:
            erreurs.append(f"La promotion '{promo}' a {n} examens mais la session ne permet que "
                           f"{nb_jours * MAX_EXAMENS_PAR_JOUR_PROMO} epreuves pour elle : augmenter NB_JOURS_SESSION.")
    if len(surveillants) < NB_SURVEILLANTS_PAR_SALLE:
        erreurs.append("Pas assez de surveillants pour couvrir une seule salle.")
    return erreurs

# 4. MODELE CP-SAT

def resoudre(examens, salles, surveillants, creneaux, dispo):
    E, S, T, P = len(examens), len(salles), len(creneaux), len(surveillants)
    nb_jours = max(c["jour"] for c in creneaux) + 1
    cap = [int(s["capacite"] * TAUX_OCCUPATION_SALLE) for s in salles]
    t_du_jour = defaultdict(list)
    date_du_jour = {}
    for c in creneaux:
        t_du_jour[c["jour"]].append(c["t"])
        date_du_jour[c["jour"]] = c["date"]
    dernier_pos = max(c["pos"] for c in creneaux)

    m = cp_model.CpModel()

    #  Variables 
    # x[e,t] : l'examen e a lieu au creneau t
    x = {(e, t): m.NewBoolVar(f"x_{e}_{t}") for e in range(E) for t in range(T)}
    # y[e,s,t] : l'examen e utilise la salle s au creneau t (un examen peut avoir plusieurs salles)
    y = {(e, s, t): m.NewBoolVar(f"y_{e}_{s}_{t}")
         for e in range(E) for s in range(S) for t in range(T)}
    # z[p,e,t] : le surveillant p surveille l'examen e au creneau t (seulement si disponible)
    z = {}
    for p in range(P):
        for e in range(E):
            for t in range(T):
                if dispo[p][t]:
                    z[(p, e, t)] = m.NewBoolVar(f"z_{p}_{e}_{t}")

    #  Contraintes sur les examens et les salles 
    for e in range(E):
        m.Add(sum(x[e, t] for t in range(T)) == 1)                       # un seul creneau
        m.Add(sum(cap[s] * y[e, s, t] for s in range(S) for t in range(T))
              >= examens[e]["effectif"])                                  # capacite suffisante
        for t in range(T):
            nb_salles = sum(y[e, s, t] for s in range(S))
            m.Add(nb_salles >= x[e, t])                                   # au moins une salle
            m.Add(nb_salles <= MAX_SALLES_PAR_EXAMEN * x[e, t])           # pas trop de salles
            for s in range(S):
                m.AddImplication(y[e, s, t], x[e, t])

    for s in range(S):
        for t in range(T):
            m.Add(sum(y[e, s, t] for e in range(E)) <= 1)                 # pas de chevauchement en salle

    #  Promotions 
    promos = defaultdict(list)
    enseignants = defaultdict(list)
    for e, ex in enumerate(examens):
        promos[ex["promotion"]].append(e)
        if ex["enseignant"]:
            enseignants[ex["enseignant"]].append(e)

    termes = []
    for promo, liste in promos.items():
        for t in range(T):                                                # jamais deux examens en meme temps
            m.Add(sum(x[e, t] for e in liste) <= 1)
        for d in range(nb_jours):
            m.Add(sum(x[e, t] for e in liste for t in t_du_jour[d]) <= MAX_EXAMENS_PAR_JOUR_PROMO)
        if INTERDIRE_CRENEAUX_CONSECUTIFS_PROMO:
            for t in range(T - 1):
                if creneaux[t]["jour"] == creneaux[t + 1]["jour"]:
                    m.Add(sum(x[e, t] + x[e, t + 1] for e in liste) <= 1)
        # souple : eviter des examens deux jours calendaires de suite
        a_examen = []
        for d in range(nb_jours):
            h = m.NewBoolVar(f"has_{promo}_{d}")
            total = sum(x[e, t] for e in liste for t in t_du_jour[d])
            m.Add(total >= 1).OnlyEnforceIf(h)
            m.Add(total == 0).OnlyEnforceIf(h.Not())
            a_examen.append(h)
        for d in range(nb_jours - 1):
            if (date_du_jour[d + 1] - date_du_jour[d]).days == 1:
                c = m.NewBoolVar(f"conseq_{promo}_{d}")
                m.Add(a_examen[d] + a_examen[d + 1] - 1 <= c)
                termes.append(POIDS_JOURS_CONSECUTIFS_PROMO * c)

    #  Enseignants : jamais a deux endroits en meme temps
    for nom, liste in enseignants.items():
        if len(liste) > 1:
            for t in range(T):
                m.Add(sum(x[e, t] for e in liste) <= 1)

    #  Surveillance 
    for e in range(E):
        for t in range(T):
            nb_salles = sum(y[e, s, t] for s in range(S))
            tous = [z[(p, e, t)] for p in range(P) if (p, e, t) in z]
            m.Add(sum(tous) == NB_SURVEILLANTS_PAR_SALLE * nb_salles)
            for p in range(P):
                if (p, e, t) in z:
                    m.AddImplication(z[(p, e, t)], x[e, t])

    termes_surv = {}   # (p,t) -> liste de variables z du surveillant p au creneau t
    for p in range(P):
        for t in range(T):
            termes_surv[(p, t)] = [z[(p, e, t)] for e in range(E) if (p, e, t) in z]
            if termes_surv[(p, t)]:
                m.Add(sum(termes_surv[(p, t)]) <= 1)                      # une seule salle a la fois

    for p in range(P):
        for d in range(nb_jours):
            lst = [v for t in t_du_jour[d] for v in termes_surv[(p, t)]]
            if lst:
                m.Add(sum(lst) <= MAX_SURVEILLANCES_PAR_JOUR)
        if INTERDIRE_SURVEILLANCES_CONSECUTIVES:
            for t in range(T - 1):
                if creneaux[t]["jour"] == creneaux[t + 1]["jour"]:
                    lst = termes_surv[(p, t)] + termes_surv[(p, t + 1)]
                    if lst:
                        m.Add(sum(lst) <= 1)

    # un enseignant-surveillant n'est pas libre quand son propre examen a lieu
    index_surv = {s["nom"]: p for p, s in enumerate(surveillants)}
    for nom, liste in enseignants.items():
        if nom in index_surv:
            p = index_surv[nom]
            for t in range(T):
                autres = [z[(p, e, t)] for e in range(E) if e not in liste and (p, e, t) in z]
                m.Add(sum(x[e, t] for e in liste) + sum(autres) <= 1)

    #  Objectif 
    for d in range(nb_jours):                                             # session courte
        u = m.NewBoolVar(f"jour_utilise_{d}")
        m.Add(sum(x[e, t] for e in range(E) for t in t_du_jour[d]) <= E * u)
        termes.append(POIDS_JOURS_UTILISES * u)
    for c in creneaux:                                                    # creneaux peu appreciés
        cout = 0
        if c["pos"] == dernier_pos and dernier_pos > 0:
            cout += POIDS_DERNIER_CRENEAU
        if c["date"].weekday() == 5:
            cout += POIDS_SAMEDI
        if cout:
            for e in range(E):
                termes.append(cout * x[e, c["t"]])
    for e in range(E):                                                    # salles et places perdues
        for s in range(S):
            for t in range(T):
                termes.append((POIDS_SALLE_UTILISEE + POIDS_PLACE_PERDUE * cap[s]) * y[e, s, t])

    charges = []                                                          # equilibre des surveillances
    for p in range(P):
        lst = [v for t in range(T) for v in termes_surv[(p, t)]]
        if lst:
            ch = m.NewIntVar(0, T, f"charge_{p}")
            m.Add(ch == sum(lst))
            charges.append(ch)
    if charges:
        cmax = m.NewIntVar(0, T, "charge_max")
        cmin = m.NewIntVar(0, T, "charge_min")
        for ch in charges:
            m.Add(ch <= cmax)
            m.Add(ch >= cmin)
        termes.append(POIDS_EQUILIBRE_CHARGE * (cmax - cmin))

    m.Minimize(sum(termes))

    #  Resolution 
    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = TEMPS_MAX_SECONDES
    solver.parameters.num_workers = max(1, min(8, os.cpu_count() or 4))
    print(f"[info] Resolution en cours ({E} examens, {S} salles, {P} surveillants, {T} creneaux)...")
    statut = solver.Solve(m)
    nom_statut = solver.StatusName(statut)
    if statut not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return {"statut": nom_statut, "solution": None}

    solution = []
    for e in range(E):
        t = next(t for t in range(T) if solver.Value(x[e, t]))
        solution.append({
            "e": e, "t": t,
            "salles": [s for s in range(S) if solver.Value(y[e, s, t])],
            "surveillants": [p for p in range(P) if (p, e, t) in z and solver.Value(z[(p, e, t)])],
        })
    return {
        "statut": nom_statut, "solution": solution,
        "objectif": solver.ObjectiveValue(), "temps": solver.WallTime(),
    }

# 5. MISE EN FORME DES RESULTATS
def repartir(examen, salles_idx, surv_idx, salles, surveillants):
    """Repartit les etudiants (au prorata des capacites) et les surveillants par salle."""
    cap = {s: int(salles[s]["capacite"] * TAUX_OCCUPATION_SALLE) for s in salles_idx}
    total = sum(cap.values())
    base = {s: examen["effectif"] * cap[s] // total for s in salles_idx}
    reste = examen["effectif"] - sum(base.values())
    for s in sorted(salles_idx, key=lambda s: -cap[s]):
        if reste <= 0:
            break
        if base[s] < cap[s]:
            base[s] += 1
            reste -= 1
    ordre_salles = sorted(salles_idx, key=lambda s: -cap[s])
    surv_tries = sorted(surv_idx, key=lambda p: surveillants[p]["nom"])
    par_salle = {s: [] for s in ordre_salles}
    for i, p in enumerate(surv_tries):
        par_salle[ordre_salles[i % len(ordre_salles)]].append(p)
    return [{
        "s": s, "nom": salles[s]["nom"], "capacite": salles[s]["capacite"],
        "etudiants": base[s], "surveillants": [surveillants[p]["nom"] for p in par_salle[s]],
    } for s in ordre_salles]


def preparer_resultats(solution, examens, salles, surveillants, creneaux):
    resultats = []
    for item in solution:
        ex = examens[item["e"]]
        c = creneaux[item["t"]]
        resultats.append({
            "e": item["e"], "matiere": ex["matiere"], "promotion": ex["promotion"],
            "enseignant": ex["enseignant"], "effectif": ex["effectif"],
            "t": c["t"], "jour": c["jour"], "pos": c["pos"], "date": c["date"], "horaire": c["label"],
            "debut": c["debut"],
            "salles": repartir(ex, item["salles"], item["surveillants"], salles, surveillants),
        })
    resultats.sort(key=lambda r: (r["t"], r["promotion"]))
    return resultats


#  styles 
PALETTE = [("BDD7EE", "2E75B6"), ("C6E0B4", "548235"), ("FFE699", "BF8F00"), ("F8CBAD", "C55A11"),
           ("D9C3E8", "7030A0"), ("B7E1E1", "1F7A7A"), ("F4B6C2", "C0395B"), ("D0CECE", "595959")]
BLEU_NUIT = "1F3864"
GRIS_CLAIR = "F2F2F2"
FIN = Side(style="thin", color="A6A6A6")
EPAIS = Side(style="medium", color="1F3864")
BORD = Border(left=FIN, right=FIN, top=FIN, bottom=FIN)
CENTRE = Alignment(horizontal="center", vertical="center", wrap_text=True)
GAUCHE = Alignment(horizontal="left", vertical="center", wrap_text=True)


def fond(couleur):
    return PatternFill("solid", fgColor=couleur)


def entete(ws, ligne, titres, couleur=BLEU_NUIT):
    for i, titre in enumerate(titres, start=1):
        c = ws.cell(row=ligne, column=i, value=titre)
        c.font = Font(bold=True, color="FFFFFF", size=11)
        c.fill = fond(couleur)
        c.alignment = CENTRE
        c.border = BORD
    ws.row_dimensions[ligne].height = 30


def largeurs(ws, valeurs):
    for i, v in enumerate(valeurs, start=1):
        ws.column_dimensions[get_column_letter(i)].width = v


def titre_jour(d):
    return f"{JOURS_FR[d.weekday()]}\n{d:%d/%m/%Y}"


def feuille_resume(wb, res, resultats, examens, salles, surveillants, jours, horaires, couleurs):
    ws = wb.active
    ws.title = "Résumé"
    ws.sheet_view.showGridLines = False
    largeurs(ws, [34, 42, 4, 24, 14])
    ws.merge_cells("A1:E1")
    c = ws["A1"]
    c.value = "PLANNING DES EXAMENS"
    c.font = Font(bold=True, size=20, color="FFFFFF")
    c.fill = fond(BLEU_NUIT)
    c.alignment = CENTRE
    ws.row_dimensions[1].height = 42
    jours_utilises = len({r["jour"] for r in resultats})
    salles_utilisees = len({s["s"] for r in resultats for s in r["salles"]})
    infos = [
        ("Période de la session", f"{jours[0]:%d/%m/%Y} au {jours[-1]:%d/%m/%Y}"),
        ("Durée d'un créneau", f"{DUREE_CRENEAU_H} h"),
        ("Créneaux par jour", " | ".join(f"{fmt_h(a)}-{fmt_h(b)}" for a, b in horaires)),
        ("Nombre d'examens", len(examens)),
        ("Jours d'examens utilisés", f"{jours_utilises} sur {len(jours)}"),
        ("Salles utilisées", f"{salles_utilisees} sur {len(salles)}"),
        ("Surveillants", len(surveillants)),
        ("Surveillants par salle", NB_SURVEILLANTS_PAR_SALLE),
        ("Statut du solveur", res["statut"] + (" (meilleure solution trouvée)" if res["statut"] == "FEASIBLE" else "")),
        ("Valeur de l'objectif", round(res["objectif"], 1)),
        ("Temps de calcul", f"{res['temps']:.1f} s"),
        ("Généré le", datetime.now().strftime("%d/%m/%Y à %H:%M")),
    ]
    ligne = 3
    for k, v in infos:
        a = ws.cell(row=ligne, column=1, value=k)
        b = ws.cell(row=ligne, column=2, value=v)
        a.font = Font(bold=True)
        a.fill = fond("D9E1F2")
        for cell in (a, b):
            cell.border = BORD
            cell.alignment = GAUCHE
        ligne += 1
    ligne += 1
    ws.cell(row=ligne, column=1, value="LÉGENDE DES PROMOTIONS").font = Font(bold=True, size=12, color=BLEU_NUIT)
    ligne += 1
    for promo, (clair, fonce) in couleurs.items():
        a = ws.cell(row=ligne, column=1, value=promo)
        a.fill = fond(clair)
        a.font = Font(bold=True, color=fonce)
        a.border = BORD
        nb = sum(1 for r in resultats if r["promotion"] == promo)
        b = ws.cell(row=ligne, column=2, value=f"{nb} examen(s)")
        b.border = BORD
        ligne += 1


def feuille_planning(wb, resultats, couleurs):
    ws = wb.create_sheet("Planning général")
    titres = ["Date", "Jour", "Horaire", "Matière", "Promotion", "Enseignant",
              "Salle", "Capacité", "Étudiants", "Occupation", "Surveillants"]
    entete(ws, 1, titres)
    largeurs(ws, [12, 12, 15, 38, 20, 20, 16, 10, 10, 12, 45])
    ligne = 2
    date_prec = None
    for r in resultats:
        clair = couleurs[r["promotion"]][0]
        for s in sorted(r["salles"], key=lambda s: s["nom"]):
            taux = s["etudiants"] / s["capacite"] if s["capacite"] else 0
            valeurs = [r["date"], JOURS_FR[r["date"].weekday()], r["horaire"], r["matiere"], r["promotion"],
                       r["enseignant"], s["nom"], s["capacite"], s["etudiants"], taux, ", ".join(s["surveillants"])]
            for i, v in enumerate(valeurs, start=1):
                c = ws.cell(row=ligne, column=i, value=v)
                c.fill = fond(clair)
                c.border = BORD
                c.alignment = CENTRE if i not in (4, 11) else GAUCHE
                if r["date"] != date_prec:
                    c.border = Border(left=FIN, right=FIN, bottom=FIN, top=EPAIS)
            ws.cell(row=ligne, column=1).number_format = "DD/MM/YYYY"
            occ = ws.cell(row=ligne, column=10)
            occ.number_format = "0%"
            occ.fill = fond("C6EFCE" if taux <= 0.7 else ("FFEB9C" if taux <= 0.9 else "F8CBAD"))
            date_prec = r["date"]
            ligne += 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(titres))}{ligne - 1}"


def feuille_grille_promotions(wb, resultats, jours, horaires, couleurs):
    ws = wb.create_sheet("Grille par promotion")
    ws.sheet_view.showGridLines = False
    nb_j = len(jours)
    ws.column_dimensions["A"].width = 20
    for j in range(nb_j):
        ws.column_dimensions[get_column_letter(2 + j)].width = 27
    index = {(r["promotion"], r["jour"], r["pos"]): r for r in resultats}
    ligne = 1
    for promo, (clair, fonce) in couleurs.items():
        for col in range(1, nb_j + 2):
            ws.cell(row=ligne, column=col).fill = fond(fonce)
        ws.merge_cells(start_row=ligne, start_column=1, end_row=ligne, end_column=nb_j + 1)
        t = ws.cell(row=ligne, column=1, value=f"PROMOTION : {promo}")
        t.font = Font(bold=True, size=14, color="FFFFFF")
        t.alignment = CENTRE
        ws.row_dimensions[ligne].height = 26
        ligne += 1
        entete(ws, ligne, ["Horaire"] + [titre_jour(d) for d in jours])
        ws.row_dimensions[ligne].height = 34
        ligne += 1
        for k, (a, b) in enumerate(horaires):
            h = ws.cell(row=ligne, column=1, value=f"{fmt_h(a)}\n{fmt_h(b)}")
            h.font = Font(bold=True)
            h.fill = fond("D9E1F2")
            h.alignment = CENTRE
            h.border = BORD
            for j in range(nb_j):
                r = index.get((promo, j, k))
                c = ws.cell(row=ligne, column=2 + j)
                c.border = BORD
                c.alignment = CENTRE
                if r:
                    salles_txt = " + ".join(s["nom"] for s in r["salles"])
                    c.value = f"{r['matiere']}\n{salles_txt}\n{r['enseignant']}".strip()
                    c.fill = fond(clair)
                    c.font = Font(bold=True, color=fonce)
                else:
                    c.fill = fond(GRIS_CLAIR)
            ws.row_dimensions[ligne].height = 66
            ligne += 1
        ligne += 1


def feuille_occupation(wb, resultats, salles, creneaux, couleurs):
    ws = wb.create_sheet("Occupation des salles")
    titres = ["Date", "Horaire"] + [s["nom"] for s in salles]
    entete(ws, 1, titres)
    largeurs(ws, [16, 15] + [24] * len(salles))
    occ = {}
    for r in resultats:
        for s in r["salles"]:
            occ[(r["t"], s["s"])] = (r, s)
    ligne = 2
    debut_jour = 2
    for c in creneaux:
        a = ws.cell(row=ligne, column=1, value=titre_jour(c["date"]))
        a.alignment = CENTRE
        a.font = Font(bold=True)
        a.fill = fond("D9E1F2")
        h = ws.cell(row=ligne, column=2, value=c["label"])
        h.alignment = CENTRE
        h.fill = fond("D9E1F2")
        h.border = BORD
        for si in range(len(salles)):
            cell = ws.cell(row=ligne, column=3 + si)
            cell.border = BORD
            cell.alignment = CENTRE
            if (c["t"], si) in occ:
                r, s = occ[(c["t"], si)]
                clair, fonce = couleurs[r["promotion"]]
                cell.value = f"{r['matiere']}\n({r['promotion']})\n{s['etudiants']} étudiants"
                cell.fill = fond(clair)
                cell.font = Font(bold=True, color=fonce, size=10)
            else:
                cell.value = "libre"
                cell.font = Font(italic=True, color="A6A6A6")
                cell.fill = fond(GRIS_CLAIR)
        ws.row_dimensions[ligne].height = 52
        dernier = (c["pos"] == max(x["pos"] for x in creneaux))
        if dernier:
            ws.merge_cells(start_row=debut_jour, start_column=1, end_row=ligne, end_column=1)
            for rr in range(debut_jour, ligne + 1):
                for cc in range(1, len(titres) + 1):
                    cell = ws.cell(row=rr, column=cc)
                    cell.border = Border(left=FIN, right=FIN, top=FIN if rr != debut_jour else EPAIS,
                                         bottom=EPAIS if rr == ligne else FIN)
            debut_jour = ligne + 1
        ligne += 1
    ws.freeze_panes = "C2"


def feuille_surveillants(wb, resultats, surveillants, couleurs):
    ws = wb.create_sheet("Surveillants")
    titres = ["Surveillant", "Date", "Jour", "Horaire", "Matière", "Promotion", "Salle"]
    entete(ws, 1, titres)
    largeurs(ws, [22, 14, 12, 15, 38, 20, 16])
    lignes = []
    for r in resultats:
        for s in r["salles"]:
            for nom in s["surveillants"]:
                lignes.append((nom, r, s))
    lignes.sort(key=lambda l: (l[0], l[1]["t"]))
    ligne = 2
    prec = None
    for nom, r, s in lignes:
        valeurs = [nom, r["date"], JOURS_FR[r["date"].weekday()],
                   r["horaire"], r["matiere"], r["promotion"], s["nom"]]
        for i, v in enumerate(valeurs, start=1):
            c = ws.cell(row=ligne, column=i, value=v)
            c.border = BORD if nom == prec else Border(left=FIN, right=FIN, bottom=FIN, top=EPAIS)
            c.alignment = CENTRE if i != 5 else GAUCHE
            if i == 1:
                c.fill = fond("DDEBF7")
                c.font = Font(bold=True)
            else:
                c.fill = fond(couleurs[r["promotion"]][0])
        ws.cell(row=ligne, column=2).number_format = "DD/MM/YYYY"
        prec = nom
        ligne += 1
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(titres))}{max(ligne - 1, 1)}"

    ws2 = wb.create_sheet("Charge surveillants")
    entete(ws2, 1, ["Surveillant", "Nombre de surveillances", "Heures de surveillance"])
    largeurs(ws2, [22, 24, 24])
    compte = Counter(nom for nom, _, _ in lignes)
    classement = sorted(surveillants, key=lambda s: (-compte[s["nom"]], s["nom"]))
    for i, s in enumerate(classement, start=2):
        valeurs = [s["nom"], compte[s["nom"]], compte[s["nom"]] * DUREE_CRENEAU_H]
        for j, v in enumerate(valeurs, start=1):
            c = ws2.cell(row=i, column=j, value=v)
            c.border = BORD
            c.alignment = CENTRE
    ws2.conditional_formatting.add(
        f"B2:B{len(classement) + 1}",
        DataBarRule(start_type="num", start_value=0, end_type="max", color="5B9BD5", showValue=True))
    ws2.freeze_panes = "A2"


def exporter(res, resultats, examens, salles, surveillants, jours, horaires, creneaux):
    promotions = sorted({ex["promotion"] for ex in examens})
    couleurs = {p: PALETTE[i % len(PALETTE)] for i, p in enumerate(promotions)}
    wb = Workbook()
    feuille_resume(wb, res, resultats, examens, salles, surveillants, jours, horaires, couleurs)
    feuille_planning(wb, resultats, couleurs)
    feuille_grille_promotions(wb, resultats, jours, horaires, couleurs)
    feuille_occupation(wb, resultats, salles, creneaux, couleurs)
    feuille_surveillants(wb, resultats, surveillants, couleurs)
    chemin = FICHIER_SORTIE
    try:
        wb.save(chemin)
    except PermissionError:
        base, ext = os.path.splitext(FICHIER_SORTIE)
        chemin = f"{base}_{datetime.now():%H%M%S}{ext}"
        wb.save(chemin)
        print(f"[attention] Le fichier etait ouvert dans Excel ; sauvegarde sous : {chemin}")
    return os.path.abspath(chemin)


def ouvrir_fichier(chemin):
    try:
        if platform.system() == "Windows":
            os.startfile(chemin)
        elif platform.system() == "Darwin":
            subprocess.Popen(["open", chemin])
        else:
            subprocess.Popen(["xdg-open", chemin])
    except Exception as err:
        print(f"[info] Ouverture automatique impossible ({err}). Ouvrez le fichier manuellement.")

# 6. PROGRAMME PRINCIPAL
def main():
    jours = generer_jours()
    horaires, creneaux = generer_creneaux(jours)
    print(f"[info] Creneaux de {DUREE_CRENEAU_H} h : "
          + " | ".join(f"{fmt_h(a)}-{fmt_h(b)}" for a, b in horaires)
          + f"  ({len(creneaux)} creneaux sur {len(jours)} jours)")

    examens, salles, surveillants, indispo = lire_donnees()
    dispo = construire_disponibilites(surveillants, creneaux, indispo)

    erreurs = verifier_donnees(examens, salles, surveillants, len(jours))
    if erreurs:
        print("\n[ERREUR] Donnees incompatibles avec les parametres :")
        for e in erreurs:
            print("  -", e)
        sys.exit(1)

    res = resoudre(examens, salles, surveillants, creneaux, dispo)
    if res["solution"] is None:
        print(f"\n[ERREUR] Aucun planning trouve (statut : {res['statut']}).")
        print("Pistes : augmenter NB_JOURS_SESSION, ajouter des salles ou des surveillants, "
              "autoriser MAX_EXAMENS_PAR_JOUR_PROMO = 2, desactiver INTERDIRE_SURVEILLANCES_CONSECUTIVES, "
              "ou augmenter TEMPS_MAX_SECONDES.")
        sys.exit(1)

    resultats = preparer_resultats(res["solution"], examens, salles, surveillants, creneaux)
    chemin = exporter(res, resultats, examens, salles, surveillants, jours, horaires, creneaux)
    print(f"\n[OK] Statut : {res['statut']} | objectif : {res['objectif']:.0f} | temps : {res['temps']:.1f} s")
    print(f"[OK] Planning enregistre dans : {chemin}")
    if OUVRIR_EXCEL_A_LA_FIN:
        ouvrir_fichier(chemin)


if __name__ == "__main__":
    main()

