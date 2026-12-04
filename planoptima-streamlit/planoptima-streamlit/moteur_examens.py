# -*- coding: utf-8 -*-
"""
Moteur examens — adaptation web du code source « PLANNING EXAMENS (FINAL).py ».
Modèle CP-SAT identique (examens, salles multiples, promotions, enseignants,
surveillance), mêmes objectifs pondérés et même export Excel 6 feuilles.
Les constantes du script deviennent des paramètres reçus de l'interface.
"""
from collections import Counter, defaultdict
from datetime import date, datetime, timedelta
from io import BytesIO

from ortools.sat.python import cp_model
from openpyxl import Workbook
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

JOURS_FR = ["Lundi", "Mardi", "Mercredi", "Jeudi", "Vendredi", "Samedi", "Dimanche"]

DEFAUTS = {
    "duree_creneau_h": 3.0,
    "heure_debut": 8.0,
    "heure_fin": 19.0,
    "pause_h": 1.0,
    "date_debut": "2026-12-14",
    "nb_jours": 10,
    "jours_travailles": [0, 1, 2, 3, 4, 5],
    "jours_feries": [],
    "taux_occupation": 1.0,
    "max_salles_par_examen": 3,
    "max_examens_par_jour_promo": 1,
    "interdire_consecutifs_promo": True,
    "nb_surveillants_par_salle": 2,
    "max_surveillances_par_jour": 2,
    "interdire_surveillances_consecutives": True,
    "poids_jours_utilises": 100,
    "poids_dernier_creneau": 3,
    "poids_samedi": 8,
    "poids_salle_utilisee": 10,
    "poids_place_perdue": 1,
    "poids_equilibre_charge": 20,
    "poids_jours_consecutifs_promo": 15,
    "temps_max": 60,
}


def _params(p):
    d = dict(DEFAUTS)
    d.update(p or {})
    return d


def fmt_h(h):
    heures = int(h)
    minutes = int(round((h - heures) * 60))
    return f"{heures:02d}h{minutes:02d}"


def _date(v):
    if isinstance(v, date):
        return v
    return date.fromisoformat(str(v)[:10])


def generer_jours(d):
    jours = []
    dd = _date(d["date_debut"])
    feries = {_date(f) for f in d["jours_feries"]}
    while len(jours) < int(d["nb_jours"]):
        if dd.weekday() in d["jours_travailles"] and dd not in feries:
            jours.append(dd)
        dd += timedelta(days=1)
    return jours


def generer_creneaux(jours, d):
    horaires = []
    h = float(d["heure_debut"])
    while h + float(d["duree_creneau_h"]) <= float(d["heure_fin"]) + 1e-9:
        horaires.append((h, h + float(d["duree_creneau_h"])))
        h += float(d["duree_creneau_h"]) + float(d["pause_h"])
    if not horaires:
        raise ValueError("Aucun créneau possible : vérifiez la durée et les heures de la journée.")
    creneaux = []
    for di, dd in enumerate(jours):
        for k, (a, b) in enumerate(horaires):
            creneaux.append({
                "t": len(creneaux), "jour": di, "pos": k, "date": dd,
                "debut": a, "fin": b, "label": f"{fmt_h(a)} - {fmt_h(b)}",
            })
    return horaires, creneaux


def construire_disponibilites(surveillants, creneaux, indispo):
    index = {s["nom"]: p for p, s in enumerate(surveillants)}
    dispo = [[True] * len(creneaux) for _ in surveillants]
    for r in indispo or []:
        nom = str(r.get("surveillant", "")).strip()
        if nom not in index:
            continue
        if not r.get("date"):
            continue
        dd = _date(r["date"])
        pos = r.get("creneau")
        for c in creneaux:
            if c["date"] == dd and (pos in (None, "", 0) or c["pos"] == int(pos) - 1):
                dispo[index[nom]][c["t"]] = False
    return dispo


def verifier_donnees(examens, salles, surveillants, nb_jours, d):
    erreurs = []
    caps = sorted((int(s["capacite"] * float(d["taux_occupation"])) for s in salles), reverse=True)
    cap_max = sum(caps[: int(d["max_salles_par_examen"])])
    for ex in examens:
        if ex["effectif"] > cap_max:
            erreurs.append(f"L'examen '{ex['matiere']}' ({ex['effectif']} étudiants) dépasse la capacité "
                           f"des {d['max_salles_par_examen']} plus grandes salles ({cap_max} places).")
    for promo, n in Counter(ex["promotion"] for ex in examens).items():
        if n > nb_jours * int(d["max_examens_par_jour_promo"]):
            erreurs.append(f"La promotion '{promo}' a {n} examens mais la session ne permet que "
                           f"{nb_jours * int(d['max_examens_par_jour_promo'])} épreuves pour elle : "
                           f"augmenter le nombre de jours.")
    if len(surveillants) < int(d["nb_surveillants_par_salle"]):
        erreurs.append("Pas assez de surveillants pour couvrir une seule salle.")
    return erreurs


def resoudre(examens, salles, surveillants, creneaux, dispo, d):
    """Modèle CP-SAT — identique au code source fourni."""
    E, S, T, P = len(examens), len(salles), len(creneaux), len(surveillants)
    nb_jours = max(c["jour"] for c in creneaux) + 1
    taux = float(d["taux_occupation"])
    max_salles = int(d["max_salles_par_examen"])
    max_par_jour_promo = int(d["max_examens_par_jour_promo"])
    nb_surv_par_salle = int(d["nb_surveillants_par_salle"])
    max_surv_jour = int(d["max_surveillances_par_jour"])
    cap = [int(s["capacite"] * taux) for s in salles]
    t_du_jour = defaultdict(list)
    date_du_jour = {}
    for c in creneaux:
        t_du_jour[c["jour"]].append(c["t"])
        date_du_jour[c["jour"]] = c["date"]
    dernier_pos = max(c["pos"] for c in creneaux)

    m = cp_model.CpModel()
    x = {(e, t): m.NewBoolVar(f"x_{e}_{t}") for e in range(E) for t in range(T)}
    y = {(e, s, t): m.NewBoolVar(f"y_{e}_{s}_{t}")
         for e in range(E) for s in range(S) for t in range(T)}
    z = {}
    for p in range(P):
        for e in range(E):
            for t in range(T):
                if dispo[p][t]:
                    z[(p, e, t)] = m.NewBoolVar(f"z_{p}_{e}_{t}")

    # Contraintes sur les examens et les salles
    for e in range(E):
        m.Add(sum(x[e, t] for t in range(T)) == 1)
        m.Add(sum(cap[s] * y[e, s, t] for s in range(S) for t in range(T))
              >= examens[e]["effectif"])
        for t in range(T):
            nb_salles = sum(y[e, s, t] for s in range(S))
            m.Add(nb_salles >= x[e, t])
            m.Add(nb_salles <= max_salles * x[e, t])
            for s in range(S):
                m.AddImplication(y[e, s, t], x[e, t])
    for s in range(S):
        for t in range(T):
            m.Add(sum(y[e, s, t] for e in range(E)) <= 1)

    # Promotions
    promos = defaultdict(list)
    enseignants = defaultdict(list)
    for e, ex in enumerate(examens):
        promos[ex["promotion"]].append(e)
        if ex["enseignant"]:
            enseignants[ex["enseignant"]].append(e)

    termes = []
    for promo, liste in promos.items():
        for t in range(T):
            m.Add(sum(x[e, t] for e in liste) <= 1)
        for dd in range(nb_jours):
            m.Add(sum(x[e, t] for e in liste for t in t_du_jour[dd]) <= max_par_jour_promo)
        if d["interdire_consecutifs_promo"]:
            for t in range(T - 1):
                if creneaux[t]["jour"] == creneaux[t + 1]["jour"]:
                    m.Add(sum(x[e, t] + x[e, t + 1] for e in liste) <= 1)
        a_examen = []
        for dd in range(nb_jours):
            h = m.NewBoolVar(f"has_{promo}_{dd}")
            total = sum(x[e, t] for e in liste for t in t_du_jour[dd])
            m.Add(total >= 1).OnlyEnforceIf(h)
            m.Add(total == 0).OnlyEnforceIf(h.Not())
            a_examen.append(h)
        for dd in range(nb_jours - 1):
            if (date_du_jour[dd + 1] - date_du_jour[dd]).days == 1:
                c = m.NewBoolVar(f"conseq_{promo}_{dd}")
                m.Add(a_examen[dd] + a_examen[dd + 1] - 1 <= c)
                termes.append(int(d["poids_jours_consecutifs_promo"]) * c)

    # Enseignants
    for nom, liste in enseignants.items():
        if len(liste) > 1:
            for t in range(T):
                m.Add(sum(x[e, t] for e in liste) <= 1)

    # Surveillance
    for e in range(E):
        for t in range(T):
            nb_salles = sum(y[e, s, t] for s in range(S))
            tous = [z[(p, e, t)] for p in range(P) if (p, e, t) in z]
            m.Add(sum(tous) == nb_surv_par_salle * nb_salles)
            for p in range(P):
                if (p, e, t) in z:
                    m.AddImplication(z[(p, e, t)], x[e, t])
    termes_surv = {}
    for p in range(P):
        for t in range(T):
            termes_surv[(p, t)] = [z[(p, e, t)] for e in range(E) if (p, e, t) in z]
            if termes_surv[(p, t)]:
                m.Add(sum(termes_surv[(p, t)]) <= 1)
    for p in range(P):
        for dd in range(nb_jours):
            lst = [v for t in t_du_jour[dd] for v in termes_surv[(p, t)]]
            if lst:
                m.Add(sum(lst) <= max_surv_jour)
        if d["interdire_surveillances_consecutives"]:
            for t in range(T - 1):
                if creneaux[t]["jour"] == creneaux[t + 1]["jour"]:
                    lst = termes_surv[(p, t)] + termes_surv[(p, t + 1)]
                    if lst:
                        m.Add(sum(lst) <= 1)
    index_surv = {s["nom"]: p for p, s in enumerate(surveillants)}
    for nom, liste in enseignants.items():
        if nom in index_surv:
            p = index_surv[nom]
            for t in range(T):
                autres = [z[(p, e, t)] for e in range(E) if e not in liste and (p, e, t) in z]
                m.Add(sum(x[e, t] for e in liste) + sum(autres) <= 1)

    # Objectif
    for dd in range(nb_jours):
        u = m.NewBoolVar(f"jour_utilise_{dd}")
        m.Add(sum(x[e, t] for e in range(E) for t in t_du_jour[dd]) <= E * u)
        termes.append(int(d["poids_jours_utilises"]) * u)
    for c in creneaux:
        cout = 0
        if c["pos"] == dernier_pos and dernier_pos > 0:
            cout += int(d["poids_dernier_creneau"])
        if c["date"].weekday() == 5:
            cout += int(d["poids_samedi"])
        if cout:
            for e in range(E):
                termes.append(cout * x[e, c["t"]])
    for e in range(E):
        for s in range(S):
            for t in range(T):
                termes.append((int(d["poids_salle_utilisee"])
                               + int(d["poids_place_perdue"]) * cap[s]) * y[e, s, t])
    charges = []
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
        termes.append(int(d["poids_equilibre_charge"]) * (cmax - cmin))
    m.Minimize(sum(termes))

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = float(d["temps_max"])
    solver.parameters.num_workers = 2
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
    return {"statut": nom_statut, "solution": solution,
            "objectif": solver.ObjectiveValue(), "temps": solver.WallTime()}


def repartir(examen, salles_idx, surv_idx, salles, surveillants, taux):
    cap = {s: int(salles[s]["capacite"] * taux) for s in salles_idx}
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


def preparer_resultats(solution, examens, salles, surveillants, creneaux, taux):
    resultats = []
    for item in solution:
        ex = examens[item["e"]]
        c = creneaux[item["t"]]
        resultats.append({
            "e": item["e"], "matiere": ex["matiere"], "promotion": ex["promotion"],
            "enseignant": ex["enseignant"], "effectif": ex["effectif"],
            "t": c["t"], "jour": c["jour"], "pos": c["pos"], "date": c["date"], "horaire": c["label"],
            "debut": c["debut"],
            "salles": repartir(ex, item["salles"], item["surveillants"], salles, surveillants, taux),
        })
    resultats.sort(key=lambda r: (r["t"], r["promotion"]))
    return resultats


def session_complete(p, donnees):
    """Génère jours + créneaux, contrôle les données, résout, prépare les résultats."""
    d = _params(p)
    examens = donnees.get("examens", [])
    salles = donnees.get("salles", [])
    surveillants = donnees.get("surveillants", [])
    indispo = donnees.get("indispo", [])
    jours = generer_jours(d)
    horaires, creneaux = generer_creneaux(jours, d)
    erreurs = verifier_donnees(examens, salles, surveillants, len(jours), d)
    base = {
        "jours": [j.isoformat() for j in jours],
        "horaires": [{"debut": a, "fin": b, "label": f"{fmt_h(a)} - {fmt_h(b)}"} for a, b in horaires],
        "creneaux": [{"t": c["t"], "jour": c["jour"], "pos": c["pos"], "date": c["date"].isoformat(),
                      "debut": c["debut"], "fin": c["fin"], "label": c["label"]} for c in creneaux],
        "promotions": sorted({ex["promotion"] for ex in examens}),
    }
    if erreurs:
        return {"ok": False, "erreurs": erreurs, **base}
    dispo = construire_disponibilites(surveillants, creneaux, indispo)
    res = resoudre(examens, salles, surveillants, creneaux, dispo, d)
    if res["solution"] is None:
        return {"ok": False, "statut": res["statut"],
                "erreurs": ["Aucun planning trouvé (statut : %s)." % res["statut"],
                            "Pistes : augmenter le nombre de jours, ajouter des salles ou des surveillants, "
                            "autoriser 2 examens/jour/promotion, désactiver l'interdiction des surveillances "
                            "consécutives, ou augmenter le temps de calcul."],
                **base}
    resultats = preparer_resultats(res["solution"], examens, salles, surveillants, creneaux,
                                   float(d["taux_occupation"]))
    charges = Counter()
    for r in resultats:
        for s in r["salles"]:
            for nom in s["surveillants"]:
                charges[nom] += 1
    out = []
    for r in resultats:
        rr = dict(r)
        rr["date"] = r["date"].isoformat()
        out.append(rr)
    return {
        "ok": True, "statut": res["statut"], "objectif": round(res["objectif"], 1),
        "temps": round(res["temps"], 1), "resultats": out,
        "charges": [{"nom": s["nom"], "n": charges[s["nom"]],
                     "heures": round(charges[s["nom"]] * float(d["duree_creneau_h"]), 1)}
                    for s in sorted(surveillants, key=lambda s: (-charges[s["nom"]], s["nom"]))],
        "jours_utilises": len({r["jour"] for r in resultats}),
        "salles_utilisees": len({s["s"] for r in resultats for s in r["salles"]}),
        **base,
    }


def donnees_exemple():
    """Données fictives du script source (creer_donnees_exemple)."""
    exemples = [
        ("Programmation VBA", "IFA 3", 120, "Mme CHASSEUP"),
        ("Algèbre linéaire", "IFA 3", 120, "Dr. Ndongo"),
        ("Introduction à la finance", "IFA 3", 120, "Dr. Essomba"),
        ("Programmation Python", "IFA 3", 120, "Dr. Mbarga"),
        ("Comptabilité générale", "IFA 3", 120, "Dr. Tchoua"),
        ("Probabilités", "IFA 4", 85, "Pr. Fouda"),
        ("Statistique descriptive", "IFA 4", 85, "Dr. Ndongo"),
        ("Microéconomie", "IFA 4", 85, "Dr. Tchoua"),
        ("Mathématiques financières", "IFA 4", 85, "Dr. Essomba"),
        ("Algorithmique", "IFA 4", 85, "Dr. Mbarga"),
        ("Probabilité et statistique inférentielle", "IFA 5", 45, "Pr. Atangana"),
        ("Conception des bases de données", "IFA 5", 45, "Dr. Mbarga"),
        ("Recherche opérationnelle", "IFA 5", 45, "Dr. Nkoulou"),
        ("Économétrie", "IFA 5", 45, "Pr. Fouda"),
        ("Théorie du portefeuille", "IFA 5", 45, "Dr. Essomba"),
        ("Économétrie des séries temporelles", "Master Recherche IFA", 30, "Pr. Fouda"),
        ("Économétrie des panels", "Master Recherche IFA", 30, "Dr. Nkoulou"),
        ("Méthodes bayésiennes", "Master Recherche IFA", 30, "Pr. Atangana"),
        ("Économie du développement", "Master Recherche IFA", 30, "Dr. Tchoua"),
        ("Mathématiques appliquées", "Master Recherche IFA", 30, "Dr. Ndongo"),
    ]
    examens = [{"matiere": m, "promotion": p, "effectif": e, "enseignant": t}
               for m, p, e, t in exemples]
    salles = [{"nom": "Amphi 250", "capacite": 250}, {"nom": "Amphi 150", "capacite": 150},
              {"nom": "Salle A101", "capacite": 60}, {"nom": "Salle A102", "capacite": 60},
              {"nom": "Salle B201", "capacite": 80}, {"nom": "Salle B202", "capacite": 40}]
    noms = ["Dr. Mbarga", "Dr. Nkoulou", "Pr. Fouda", "Dr. Essomba",
            "M. Abega", "Mme Biyiha", "M. Chindji", "Mme Dikongue",
            "M. Eboa", "Mme Fotso", "M. Gwet", "Mme Hiol"]
    surveillants = [{"nom": n} for n in noms]
    return {"examens": examens, "salles": salles, "surveillants": surveillants, "indispo": []}


# ------------------------------------------------------------------
# EXPORT EXCEL — reprise fidèle des 6 feuilles du code source
# ------------------------------------------------------------------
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


def titre_jour(dd):
    return f"{JOURS_FR[dd.weekday()]}\n{dd:%d/%m/%Y}"


def feuille_resume(wb, res, resultats, examens, salles, surveillants, jours, horaires, couleurs, d):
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
        ("Durée d'un créneau", f"{d['duree_creneau_h']} h"),
        ("Créneaux par jour", " | ".join(f"{fmt_h(a)}-{fmt_h(b)}" for a, b in horaires)),
        ("Nombre d'examens", len(examens)),
        ("Jours d'examens utilisés", f"{jours_utilises} sur {len(jours)}"),
        ("Salles utilisées", f"{salles_utilisees} sur {len(salles)}"),
        ("Surveillants", len(surveillants)),
        ("Surveillants par salle", d["nb_surveillants_par_salle"]),
        ("Statut du solveur", res["statut"] + (" (meilleure solution trouvée)" if res["statut"] == "FEASIBLE" else "")),
        ("Valeur de l'objectif", round(res.get("objectif", 0), 1)),
        ("Temps de calcul", f"{res.get('temps', 0):.1f} s"),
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
        entete(ws, ligne, ["Horaire"] + [titre_jour(dd) for dd in jours])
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


def feuille_surveillants(wb, resultats, surveillants, couleurs, duree):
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
        valeurs = [s["nom"], compte[s["nom"]], compte[s["nom"]] * duree]
        for j, v in enumerate(valeurs, start=1):
            c = ws2.cell(row=i, column=j, value=v)
            c.border = BORD
            c.alignment = CENTRE
    ws2.conditional_formatting.add(
        f"B2:B{len(classement) + 1}",
        DataBarRule(start_type="num", start_value=0, end_type="max", color="5B9BD5", showValue=True))
    ws2.freeze_panes = "A2"


def exporter_excel(p, donnees, resultats, meta):
    """resultats : liste (éventuellement réordonnée par glisser-déposer) avec dates ISO."""
    d = _params(p)
    examens = donnees.get("examens", [])
    salles = donnees.get("salles", [])
    surveillants = donnees.get("surveillants", [])
    jours = generer_jours(d)
    horaires, creneaux = generer_creneaux(jours, d)
    res = []
    for r in resultats:
        rr = dict(r)
        rr["date"] = _date(r["date"])
        res.append(rr)
    res.sort(key=lambda r: (r["t"], r["promotion"]))
    promotions = sorted({ex["promotion"] for ex in examens})
    couleurs = {pp: PALETTE[i % len(PALETTE)] for i, pp in enumerate(promotions)}
    wb = Workbook()
    feuille_resume(wb, meta, res, examens, salles, surveillants, jours, horaires, couleurs, d)
    feuille_planning(wb, res, couleurs)
    feuille_grille_promotions(wb, res, jours, horaires, couleurs)
    feuille_occupation(wb, res, salles, creneaux, couleurs)
    feuille_surveillants(wb, res, surveillants, couleurs, float(d["duree_creneau_h"]))
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
