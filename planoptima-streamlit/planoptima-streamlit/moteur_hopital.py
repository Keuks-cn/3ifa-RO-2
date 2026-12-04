# -*- coding: utf-8 -*-
"""
Moteur hospitalier — adaptation web du code source « planning_hopital.py ».
Modèle CP-SAT identique : contraintes C1..C8, objectifs souples S1..S3,
mêmes pondérations et même export Excel (palette, formules, mise en forme).
Seule différence : les constantes sont remplacées par des paramètres reçus
de l'interface, et le résultat est renvoyé en JSON au lieu d'être imprimé.
"""
from datetime import datetime
from io import BytesIO

import pandas as pd
from ortools.sat.python import cp_model
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule

JOURS = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"]
CRENEAUX = ["J", "G"]
HORAIRES = {"J": "7h30-15h30", "G": "15h30-7h30"}

DEFAUTS = {
    "nb_personnel": 8,
    "nb_specialistes": 4,
    "besoin": {"J": 3, "G": 2},
    "effectif_max": {"J": 4, "G": 3},
    "specialiste_requis": ["J", "G"],
    "marge": {"J": 0, "G": 1},
    "jours_repos_min": 2,
    "max_jours_consecutifs": 5,
    "semaine_cyclique": True,
    "conges": [["Pers6", "Ven"], ["Pers6", "Sam"]],
    "souhaits_repos": [],          # [[nom, index_jour], ...]
    "poids_marge": 20,
    "poids_equite": 5,
    "poids_preference": 2,
    "temps_max": 30,
}


def _params(p):
    d = dict(DEFAUTS)
    d.update(p or {})
    return d


def _personnel(d):
    noms = d.get("noms") or [f"Pers{i + 1}" for i in range(int(d["nb_personnel"]))]
    return list(noms)


def controler(d):
    """Contrôle rapide de faisabilité (identique au script d'origine)."""
    personnel = _personnel(d)
    specialistes = set(personnel[: int(d["nb_specialistes"])])
    jours_repos_min = int(d["jours_repos_min"])
    max_jours_semaine = len(JOURS) - jours_repos_min
    conges_idx = {(personnel.index(n), JOURS.index(j)) for n, j in d["conges"]
                  if n in personnel and j in JOURS}
    jours_dispo = {
        p: min(max_jours_semaine, len(JOURS) - sum(1 for (q, _) in conges_idx if q == p))
        for p in range(len(personnel))
    }
    besoin_total = len(JOURS) * sum(int(v) for v in d["besoin"].values())
    capacite = sum(jours_dispo.values())
    nb_spec_requis = len(JOURS) * len(d["specialiste_requis"])
    capacite_spec = sum(jours_dispo[p] for p in range(len(personnel))
                        if personnel[p] in specialistes)
    erreurs = []
    if capacite < besoin_total:
        erreurs.append("Personnel insuffisant : augmente NB_PERSONNEL ou réduis BESOIN.")
    if capacite_spec < nb_spec_requis:
        erreurs.append("Pas assez de spécialistes : augmente NB_SPECIALISTES.")
    return {
        "personnel": len(personnel), "besoin_hebdo": besoin_total, "capacite": capacite,
        "specialistes": len(specialistes), "besoin_specialistes": nb_spec_requis,
        "capacite_specialistes": capacite_spec,
        "faisable": not erreurs, "erreurs": erreurs,
    }


def resoudre(p):
    d = _params(p)
    personnel = _personnel(d)
    specialistes = set(personnel[: int(d["nb_specialistes"])])
    besoin = {k: int(v) for k, v in d["besoin"].items()}
    effectif_max = {k: int(v) for k, v in d["effectif_max"].items()}
    specialiste_requis = set(d["specialiste_requis"])
    marge = {k: int(v) for k, v in d["marge"].items()}
    jours_repos_min = int(d["jours_repos_min"])
    max_jours_semaine = len(JOURS) - jours_repos_min
    max_jours_consecutifs = int(d["max_jours_consecutifs"])
    semaine_cyclique = bool(d["semaine_cyclique"])
    conges_idx = {(personnel.index(n), JOURS.index(j)) for n, j in d["conges"]
                  if n in personnel and j in JOURS}
    souhaits = {(personnel.index(n), int(j)) for n, j in d["souhaits_repos"]
                if n in personnel and 0 <= int(j) < len(JOURS)}
    poids_marge = int(d["poids_marge"])
    poids_equite = int(d["poids_equite"])
    poids_preference = int(d["poids_preference"])

    ctrl = controler(d)
    if ctrl["erreurs"]:
        return {"ok": False, "erreurs": ctrl["erreurs"], "controle": ctrl}

    # ---------------- MODÈLE (identique au source) ----------------
    P, J, S = len(personnel), len(JOURS), len(CRENEAUX)
    model = cp_model.CpModel()
    x = {}
    for pp in range(P):
        for j in range(J):
            for s in range(S):
                x[pp, j, s] = model.NewBoolVar(f"x_{pp}_{j}_{s}")

    SUIVANTS = [(j, (j + 1) % J) for j in range(J if semaine_cyclique else J - 1)]
    iG, iJ = CRENEAUX.index("G"), CRENEAUX.index("J")

    # C1 - Couverture
    for j in range(J):
        for s, cr in enumerate(CRENEAUX):
            model.Add(sum(x[pp, j, s] for pp in range(P)) >= besoin[cr])
            model.Add(sum(x[pp, j, s] for pp in range(P)) <= effectif_max[cr])
    # C2 - Compétences
    for j in range(J):
        for s, cr in enumerate(CRENEAUX):
            if cr in specialiste_requis:
                model.Add(sum(x[pp, j, s] for pp in range(P)
                              if personnel[pp] in specialistes) >= 1)
    # C3 - Un seul créneau par personne et par jour
    for pp in range(P):
        for j in range(J):
            model.Add(sum(x[pp, j, s] for s in range(S)) <= 1)
    # C4 - Congés
    for (pp, j) in conges_idx:
        model.Add(sum(x[pp, j, s] for s in range(S)) == 0)
    # C5 - Repos après une garde
    for pp in range(P):
        for j, suivant in SUIVANTS:
            model.Add(x[pp, j, iG] + x[pp, suivant, iJ] <= 1)
    # C6 - Pas deux gardes consécutives
    for pp in range(P):
        for j, suivant in SUIVANTS:
            model.Add(x[pp, j, iG] + x[pp, suivant, iG] <= 1)
    # C7 - Deux jours de repos par semaine
    for pp in range(P):
        model.Add(sum(x[pp, j, s] for j in range(J) for s in range(S)) <= max_jours_semaine)
    # C8 - Maximum de jours consécutifs
    fen = max_jours_consecutifs + 1
    debuts = range(J) if semaine_cyclique else range(J - fen + 1)
    for pp in range(P):
        for debut in debuts:
            jours_fenetre = [(debut + k) % J for k in range(fen)]
            model.Add(sum(x[pp, j, s] for j in jours_fenetre for s in range(S))
                      <= max_jours_consecutifs)

    # ---------------- OBJECTIFS SOUPLES ----------------
    penalites = []
    # S1 - Marge de sécurité
    for j in range(J):
        for s, cr in enumerate(CRENEAUX):
            cible = min(besoin[cr] + marge[cr], effectif_max[cr])
            manque = model.NewIntVar(0, cible, f"manque_{j}_{s}")
            model.Add(manque >= cible - sum(x[pp, j, s] for pp in range(P)))
            penalites.append(poids_marge * manque)
    # S2 - Équité des gardes
    gardes = []
    for pp in range(P):
        n = model.NewIntVar(0, J, f"gardes_{pp}")
        model.Add(n == sum(x[pp, j, iG] for j in range(J)))
        gardes.append(n)
    g_max = model.NewIntVar(0, J, "gardes_max")
    g_min = model.NewIntVar(0, J, "gardes_min")
    model.AddMaxEquality(g_max, gardes)
    model.AddMinEquality(g_min, gardes)
    penalites.append(poids_equite * (g_max - g_min))
    # S3 - Souhaits de repos
    for (pp, j) in souhaits:
        travaille = sum(x[pp, j, s] for s in range(S))
        penalites.append(poids_preference * travaille)
    model.Minimize(sum(penalites))

    solver = cp_model.CpSolver()
    solver.parameters.max_time_in_seconds = float(d["temps_max"])
    solver.parameters.num_workers = 2
    statut = solver.Solve(model)
    if statut not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
        return {"ok": False, "statut": solver.StatusName(statut),
                "erreurs": ["Aucune solution : vérifie que les besoins sont réalisables."],
                "controle": ctrl}

    tableau = [["-"] * J for _ in range(P)]
    for (pp, j) in conges_idx:
        tableau[pp][j] = "C"
    for pp in range(P):
        for j in range(J):
            for s, cr in enumerate(CRENEAUX):
                if solver.Value(x[pp, j, s]):
                    tableau[pp][j] = cr

    stats = []
    for pp, nom in enumerate(personnel):
        ligne = tableau[pp]
        trav = sum(1 for v in ligne if v in ("J", "G"))
        stats.append({
            "nom": nom,
            "specialiste": nom in specialistes,
            "jours_travailles": trav,
            "gardes": sum(1 for v in ligne if v == "G"),
            "repos": sum(1 for v in ligne if v in ("-", "C")),
            "week_ends": sum(1 for v in ligne[5:7] if v in ("J", "G")),
        })
    effectifs = {cr: [sum(1 for pp in range(P) if tableau[pp][j] == cr) for j in range(J)]
                 for cr in CRENEAUX}
    g = [s["gardes"] for s in stats]
    ecart = float(pd.Series(g).std()) if len(g) > 1 else 0.0
    return {
        "ok": True,
        "statut": solver.StatusName(statut),
        "penalite": round(solver.ObjectiveValue(), 2),
        "temps": round(solver.WallTime(), 2),
        "personnel": personnel,
        "specialistes": sorted(specialistes),
        "tableau": tableau,
        "stats": stats,
        "effectifs": effectifs,
        "ecart_type_gardes": round(ecart, 2),
        "controle": ctrl,
        "params": {k: d[k] for k in ("besoin", "effectif_max", "marge", "specialiste_requis",
                                     "jours_repos_min", "max_jours_consecutifs", "semaine_cyclique")},
    }


# ------------------------------------------------------------------
# EXPORT EXCEL — reprise fidèle de ecrire_excel() du code source
# ------------------------------------------------------------------
BLEU_FONCE, BLEU_MOYEN = "1F3864", "2E74B5"
GRIS_CLAIR, GRIS_TEXTE = "F2F2F2", "808080"
COULEURS = {"J": "FFD966", "G": "8EA9DB", "-": "EDEDED", "C": "F4B183"}
NOMS = {"J": "Jour (7h30-15h30)", "G": "Garde (15h30-7h30)", "-": "Repos", "C": "Congé"}


def fond(couleur):
    return PatternFill("solid", start_color=couleur, end_color=couleur)


fin = Side(style="thin", color="BFBFBF")
cadre = Border(left=fin, right=fin, top=fin, bottom=fin)
centre = Alignment(horizontal="center", vertical="center")
gauche = Alignment(horizontal="left", vertical="center", indent=1)


def exporter_excel(p, tableau, penalite=None):
    """tableau : grille (éventuellement modifiée à la main) de codes J/G/-/C."""
    d = _params(p)
    personnel = _personnel(d)
    specialistes = set(personnel[: int(d["nb_specialistes"])])
    besoin = {k: int(v) for k, v in d["besoin"].items()}
    jours_repos_min = int(d["jours_repos_min"])
    semaine_cyclique = bool(d["semaine_cyclique"])
    P, J = len(personnel), len(JOURS)
    df = pd.DataFrame(tableau, index=personnel, columns=JOURS)
    travaille = df.isin(["J", "G"])
    stats = pd.DataFrame({
        "Jours travaillés": travaille.sum(axis=1),
        "Gardes": (df == "G").sum(axis=1),
        "Jours de repos": (~travaille).sum(axis=1),
        "Week-ends travaillés": travaille[["Sam", "Dim"]].sum(axis=1),
    })
    if penalite is None:
        penalite = 0
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        # ---------- Feuille INDICATEURS ----------
        stats.to_excel(writer, sheet_name="Indicateurs", startrow=3)
        wi = writer.sheets["Indicateurs"]
        wi.sheet_view.showGridLines = False
        nb_c = stats.shape[1] + 1
        wi.merge_cells(start_row=1, start_column=1, end_row=1, end_column=nb_c)
        t = wi.cell(row=1, column=1, value="INDICATEURS DU PLANNING")
        t.font = Font(bold=True, size=16, color="FFFFFF")
        t.fill = fond(BLEU_FONCE)
        t.alignment = centre
        wi.row_dimensions[1].height = 32
        wi.column_dimensions["A"].width = 16
        for k in range(2, nb_c + 1):
            wi.column_dimensions[chr(64 + k)].width = 22
        for c in wi[4]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = fond(BLEU_MOYEN)
            c.alignment = centre
            c.border = cadre
        for r in range(5, 5 + P):
            for c in wi[r]:
                c.border = cadre
                c.alignment = centre
                if r % 2 == 0:
                    c.fill = fond(GRIS_CLAIR)
            wi.cell(row=r, column=1).font = Font(bold=True)
            wi.cell(row=r, column=1).alignment = gauche
        ligne = 5 + P + 1
        wi.cell(row=ligne, column=1, value="Écart-type des gardes").font = Font(bold=True)
        wi.cell(row=ligne, column=2, value=round(float(stats["Gardes"].std()), 2))
        wi.cell(row=ligne + 1, column=1, value="Pénalité totale").font = Font(bold=True)
        wi.cell(row=ligne + 1, column=2, value=round(float(penalite), 2))

        # ---------- Feuille PLANNING ----------
        ws = writer.book.create_sheet("Planning", 0)
        writer.book.active = 0
        ws.sheet_view.showGridLines = False
        n_cols = 2 + J + 3
        premiere, derniere = 5, 4 + P
        col_j0, col_jn = 3, 2 + J
        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 13
        for k in range(col_j0, col_jn + 1):
            ws.column_dimensions[chr(64 + k)].width = 9
        for k in range(n_cols - 2, n_cols + 1):
            ws.column_dimensions[chr(64 + k)].width = 12
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        t = ws.cell(row=1, column=1, value="PLANNING DU PERSONNEL HOSPITALIER")
        t.font = Font(bold=True, size=18, color="FFFFFF")
        t.fill = fond(BLEU_FONCE)
        t.alignment = centre
        ws.row_dimensions[1].height = 36
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
        cycle = "cyclique" if semaine_cyclique else "type"
        st = ws.cell(row=2, column=1,
                     value=f"Semaine {cycle}  |  {P} personnes dont {len(specialistes)} spécialistes  |  "
                           f"Généré le {datetime.now():%d/%m/%Y à %H:%M}")
        st.font = Font(italic=True, color=GRIS_TEXTE)
        st.alignment = centre
        entetes = ["Personnel", "Profil"] + JOURS + ["Jours trav.", "Gardes", "Repos"]
        for k, h in enumerate(entetes, start=1):
            c = ws.cell(row=4, column=k, value=h)
            c.font = Font(bold=True, color="FFFFFF")
            week_end = h in ("Sam", "Dim")
            c.fill = fond("C55A11" if week_end else BLEU_MOYEN)
            c.alignment = centre
            c.border = cadre
        ws.row_dimensions[4].height = 24
        for i, nom in enumerate(personnel):
            r = premiere + i
            ws.row_dimensions[r].height = 24
            a = ws.cell(row=r, column=1, value=nom)
            a.font = Font(bold=True)
            a.alignment = gauche
            a.border = cadre
            profil = ws.cell(row=r, column=2,
                             value="Spécialiste" if nom in specialistes else "Généraliste")
            profil.alignment = centre
            profil.border = cadre
            profil.font = (Font(bold=True, color="7F6000") if nom in specialistes
                           else Font(color=GRIS_TEXTE))
            for j in range(J):
                c = ws.cell(row=r, column=col_j0 + j, value=df.iloc[i, j])
                c.alignment = centre
                c.border = cadre
                c.font = Font(bold=True, size=12)
            plage = f"{chr(64 + col_j0)}{r}:{chr(64 + col_jn)}{r}"
            c1 = ws.cell(row=r, column=n_cols - 2,
                         value=f'=COUNTIF({plage},"J")+COUNTIF({plage},"G")')
            c2 = ws.cell(row=r, column=n_cols - 1, value=f'=COUNTIF({plage},"G")')
            c3 = ws.cell(row=r, column=n_cols,
                         value=f'=COUNTIF({plage},"-")+COUNTIF({plage},"C")')
            for c in (c1, c2, c3):
                c.alignment = centre
                c.border = cadre
                c.font = Font(bold=True)
        zone = f"{chr(64 + col_j0)}{premiere}:{chr(64 + col_jn)}{derniere}"
        for code, coul in COULEURS.items():
            regle_fill = PatternFill(start_color=coul, end_color=coul, fill_type="solid")
            police = Font(color=GRIS_TEXTE) if code == "-" else Font(bold=True)
            ws.conditional_formatting.add(
                zone, CellIsRule(operator="equal", formula=[f'"{code}"'],
                                 fill=regle_fill, font=police))
        col_repos = chr(64 + n_cols)
        ws.conditional_formatting.add(
            f"{col_repos}{premiere}:{col_repos}{derniere}",
            CellIsRule(operator="lessThan", formula=[str(jours_repos_min)],
                       fill=PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")))
        r0 = derniere + 2
        ws.merge_cells(start_row=r0, start_column=1, end_row=r0, end_column=n_cols)
        b = ws.cell(row=r0, column=1, value="EFFECTIFS PRÉSENTS PAR CRÉNEAU (vert = besoin couvert)")
        b.font = Font(bold=True, color="FFFFFF")
        b.fill = fond(BLEU_FONCE)
        b.alignment = centre
        for k, cr in enumerate(CRENEAUX):
            r = r0 + 1 + k
            ws.row_dimensions[r].height = 22
            la = ws.cell(row=r, column=1, value=NOMS[cr])
            la.font = Font(bold=True)
            la.fill = fond(COULEURS[cr])
            la.alignment = gauche
            la.border = cadre
            be = ws.cell(row=r, column=2, value=besoin[cr])
            be.alignment = centre
            be.border = cadre
            be.font = Font(italic=True, color=GRIS_TEXTE)
            for j in range(J):
                col = chr(64 + col_j0 + j)
                c = ws.cell(row=r, column=col_j0 + j,
                            value=f'=COUNTIF({col}${premiere}:{col}${derniere},"{cr}")')
                c.alignment = centre
                c.border = cadre
            rng = f"{chr(64 + col_j0)}{r}:{chr(64 + col_jn)}{r}"
            ws.conditional_formatting.add(rng, CellIsRule(
                operator="greaterThanOrEqual", formula=[f"$B{r}"],
                fill=PatternFill(start_color="C6E0B4", end_color="C6E0B4", fill_type="solid")))
            ws.conditional_formatting.add(rng, CellIsRule(
                operator="lessThan", formula=[f"$B{r}"],
                fill=PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")))
        ws.cell(row=r0 + 1 + len(CRENEAUX), column=2, value="(colonne B = besoin)").font = Font(
            italic=True, size=9, color=GRIS_TEXTE)
        rl = r0 + len(CRENEAUX) + 3
        ws.cell(row=rl, column=1, value="Légende").font = Font(bold=True)
        for k, code in enumerate(["J", "G", "-", "C"]):
            c0 = col_j0 + 2 * k
            ws.merge_cells(start_row=rl, start_column=c0, end_row=rl, end_column=c0 + 1)
            c = ws.cell(row=rl, column=c0, value=f"{code} = {NOMS[code]}")
            c.fill = fond(COULEURS[code])
            c.alignment = centre
            c.font = Font(size=9, bold=True)
            ws.cell(row=rl, column=c0 + 1).fill = fond(COULEURS[code])
        ws.freeze_panes = "C5"
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
    buf.seek(0)
    return buf
