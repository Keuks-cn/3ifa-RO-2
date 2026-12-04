from ortools.sat.python import cp_model
import pandas as pd

# ------------------------------------------------------------------
# 1. DONNÉES (fictives mais réalistes - à adapter et à justifier)
# ------------------------------------------------------------------
# >>> PARAMÈTRES À MODIFIER <<<
NB_PERSONNEL = 8       # nombre total de personnel
NB_SPECIALISTES = 4    # nombre de spécialistes parmi eux

# Le personnel est créé automatiquement : Pers1, Pers2, ...
# (pour utiliser de vrais prénoms, remplace cette ligne par une liste)
PERSONNEL = [f"Pers{i + 1}" for i in range(NB_PERSONNEL)]
SPECIALISTES = set(PERSONNEL[:NB_SPECIALISTES])   # les premiers sont spécialistes

JOURS = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"]
CRENEAUX = ["J", "G"]   # J = Jour (7h30-15h30), G = Garde (15h30-7h30, finit le lendemain)
HORAIRES = {"J": "7h30-15h30", "G": "15h30-7h30"}

# --- Ressources limitées : effectif minimum et maximum par créneau ---
BESOIN = {"J": 3, "G": 2}          # effectif minimum
EFFECTIF_MAX = {"J": 4, "G": 3}    # capacité finie (postes, lits, matériel)

# --- Compétences : créneaux où au moins 1 spécialiste (personnel habilité) est exigé ---
SPECIALISTE_REQUIS = {"J", "G"}

# --- Incertitude : marge de sécurité (urgences, absences, retards) ---
# Effectif visé = BESOIN + MARGE (dans la limite de EFFECTIF_MAX et du personnel disponible)
MARGE_SECURITE = {"J": 0, "G": 1}

# --- Contraintes légales et sociales ---
JOURS_REPOS_MIN = 2                               # 2 jours de repos par semaine
MAX_JOURS_SEMAINE = len(JOURS) - JOURS_REPOS_MIN  # donc 5 jours travaillés au maximum
MAX_JOURS_CONSECUTIFS = 5
CONGES = {("Pers6", "Ven"), ("Pers6", "Sam")}     # congés validés : (personnel, jour)

# --- Organisation : planning cyclique ---
# True : la semaine se répète, donc Dimanche est suivi de Lundi
# (pas de garde le dimanche puis le lundi, pas de service de jour le lundi après une garde le dimanche)
SEMAINE_CYCLIQUE = True

# Préférences : (personnel, jour) où la personne souhaite ne pas travailler
# Générés au hasard (graine fixe : mêmes résultats à chaque exécution).
# Chaque personne a 40 % de chances de demander un jour de repos.
import random
random.seed(42)
SOUHAITS_REPOS = {
    (nom, random.randrange(7))
    for nom in PERSONNEL
    if random.random() < 0.4
}

# Pondérations de la fonction objectif, hiérarchisées (approche multicritère) :
# 1) sécurité des patients (marge), 2) équité des gardes, 3) satisfaction du personnel
POIDS_MARGE = 20
POIDS_EQUITE_GARDES = 5
POIDS_PREFERENCE = 2

# ------------------------------------------------------------------
# 2. MODÈLE
# ------------------------------------------------------------------
P, J, S = len(PERSONNEL), len(JOURS), len(CRENEAUX)
model = cp_model.CpModel()

# Contrôle rapide : le personnel est-il suffisant ?
conges_idx = {(PERSONNEL.index(nom), JOURS.index(jour)) for nom, jour in CONGES}
jours_dispo = {
    p: min(MAX_JOURS_SEMAINE, J - sum(1 for (q, _) in conges_idx if q == p))
    for p in range(P)
}
besoin_total = J * sum(BESOIN.values())
capacite = sum(jours_dispo.values())
print(f"Besoin hebdomadaire : {besoin_total} affectations | Capacité : {capacite}")
if capacite < besoin_total:
    raise SystemExit("Personnel insuffisant : augmente NB_PERSONNEL ou réduis BESOIN.")
nb_specialiste_requis = J * len(SPECIALISTE_REQUIS)
capacite_specialistes = sum(jours_dispo[p] for p in range(P) if PERSONNEL[p] in SPECIALISTES)
if capacite_specialistes < nb_specialiste_requis:
    raise SystemExit("Pas assez de spécialistes : augmente NB_SPECIALISTES.")

# x[p, j, s] = 1 si la personne p travaille le jour j au créneau s
x = {}
for p in range(P):
    for j in range(J):
        for s in range(S):
            x[p, j, s] = model.NewBoolVar(f"x_{p}_{j}_{s}")

# Paires de jours successifs (j, lendemain)
SUIVANTS = [(j, (j + 1) % J) for j in range(J if SEMAINE_CYCLIQUE else J - 1)]
iG, iJ = CRENEAUX.index("G"), CRENEAUX.index("J")

# ------------------------------------------------------------------
# 3. CONTRAINTES DURES
# ------------------------------------------------------------------
# C1 - Couverture : entre BESOIN et EFFECTIF_MAX personnes par jour et par créneau
for j in range(J):
    for s, cr in enumerate(CRENEAUX):
        model.Add(sum(x[p, j, s] for p in range(P)) >= BESOIN[cr])
        model.Add(sum(x[p, j, s] for p in range(P)) <= EFFECTIF_MAX[cr])

# C2 - Compétences : au moins un spécialiste sur les créneaux sensibles
for j in range(J):
    for s, cr in enumerate(CRENEAUX):
        if cr in SPECIALISTE_REQUIS:
            model.Add(
                sum(x[p, j, s] for p in range(P) if PERSONNEL[p] in SPECIALISTES) >= 1
            )

# C3 - Un seul créneau par personne et par jour
for p in range(P):
    for j in range(J):
        model.Add(sum(x[p, j, s] for s in range(S)) <= 1)

# C4 - Congés : aucune affectation les jours de congé
for (p, j) in conges_idx:
    model.Add(sum(x[p, j, s] for s in range(S)) == 0)

# C5 - Repos après une garde : pas de service de Jour le lendemain d'une Garde
# (la garde finit à 7h30, le jour commence à 7h30 : aucun repos entre les deux)
for p in range(P):
    for j, suivant in SUIVANTS:
        model.Add(x[p, j, iG] + x[p, suivant, iJ] <= 1)

# C6 - Pas deux gardes consécutives (Garde un jour, puis Garde le lendemain)
for p in range(P):
    for j, suivant in SUIVANTS:
        model.Add(x[p, j, iG] + x[p, suivant, iG] <= 1)

# C7 - Deux jours de repos par semaine (soit 5 jours travaillés au maximum)
for p in range(P):
    model.Add(
        sum(x[p, j, s] for j in range(J) for s in range(S)) <= MAX_JOURS_SEMAINE
    )

# C8 - Maximum de jours consécutifs (fenêtre glissante, cyclique si SEMAINE_CYCLIQUE)
fen = MAX_JOURS_CONSECUTIFS + 1
debuts = range(J) if SEMAINE_CYCLIQUE else range(J - fen + 1)
for p in range(P):
    for debut in debuts:
        jours_fenetre = [(debut + k) % J for k in range(fen)]
        model.Add(
            sum(x[p, j, s] for j in jours_fenetre for s in range(S))
            <= MAX_JOURS_CONSECUTIFS
        )

# ------------------------------------------------------------------
# 4. CONTRAINTES SOUPLES -> termes de l'objectif
# ------------------------------------------------------------------
penalites = []

# S1 - Marge de sécurité : effectif visé = BESOIN + MARGE (priorité 1)
for j in range(J):
    for s, cr in enumerate(CRENEAUX):
        cible = min(BESOIN[cr] + MARGE_SECURITE[cr], EFFECTIF_MAX[cr])
        manque = model.NewIntVar(0, cible, f"manque_{j}_{s}")
        model.Add(manque >= cible - sum(x[p, j, s] for p in range(P)))
        penalites.append(POIDS_MARGE * manque)

# S2 - Équité des gardes : minimiser l'écart max - min (priorité 2)
gardes = []
for p in range(P):
    n = model.NewIntVar(0, J, f"gardes_{p}")
    model.Add(n == sum(x[p, j, iG] for j in range(J)))
    gardes.append(n)

g_max = model.NewIntVar(0, J, "gardes_max")
g_min = model.NewIntVar(0, J, "gardes_min")
model.AddMaxEquality(g_max, gardes)
model.AddMinEquality(g_min, gardes)
penalites.append(POIDS_EQUITE_GARDES * (g_max - g_min))

# S3 - Respect des souhaits de repos (priorité 3)
for (nom, j) in SOUHAITS_REPOS:
    p = PERSONNEL.index(nom)
    travaille = sum(x[p, j, s] for s in range(S))
    penalites.append(POIDS_PREFERENCE * travaille)

model.Minimize(sum(penalites))

# ------------------------------------------------------------------
# 5. RÉSOLUTION
# ------------------------------------------------------------------
solver = cp_model.CpSolver()
solver.parameters.max_time_in_seconds = 30
statut = solver.Solve(model)

print("Statut :", solver.StatusName(statut))
if statut not in (cp_model.OPTIMAL, cp_model.FEASIBLE):
    raise SystemExit("Aucune solution : vérifie que les besoins sont réalisables.")

print("Pénalité totale :", solver.ObjectiveValue())
print("Temps de calcul : %.2f s" % solver.WallTime())

# ------------------------------------------------------------------
# 6. AFFICHAGE ET EXPORT
# ------------------------------------------------------------------
tableau = pd.DataFrame("-", index=PERSONNEL, columns=JOURS)
for (p, j) in conges_idx:
    tableau.iloc[p, j] = "C"
for p in range(P):
    for j in range(J):
        for s, cr in enumerate(CRENEAUX):
            if solver.Value(x[p, j, s]):
                tableau.iloc[p, j] = cr

print("\nPLANNING (J = jour 7h30-15h30, G = garde 15h30-7h30, - = repos, C = congé)\n")
print(tableau)

# Indicateurs pour le rapport
travaille = tableau.isin(["J", "G"])
stats = pd.DataFrame({
    "Jours travaillés": travaille.sum(axis=1),
    "Gardes": (tableau == "G").sum(axis=1),
    "Jours de repos": (~travaille).sum(axis=1),
    "Week-ends travaillés": travaille[["Sam", "Dim"]].sum(axis=1),
})
print("\nINDICATEURS\n")
print(stats)
print("\nÉcart-type du nombre de gardes : %.2f" % stats["Gardes"].std())

import os
import sys
import subprocess
from datetime import datetime
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import CellIsRule

# --- Palette -------------------------------------------------------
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


def ecrire_excel(nom_fichier):
    with pd.ExcelWriter(nom_fichier, engine="openpyxl") as writer:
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
        wi.cell(row=ligne + 1, column=2, value=round(solver.ObjectiveValue(), 2))

        # ---------- Feuille PLANNING ----------
        ws = writer.book.create_sheet("Planning", 0)
        writer.book.active = 0
        ws.sheet_view.showGridLines = False
        n_cols = 2 + J + 3          # Personnel, Profil, jours, Jours trav., Gardes, Repos
        premiere, derniere = 5, 4 + P
        col_j0, col_jn = 3, 2 + J   # colonnes des jours (C..I)

        ws.column_dimensions["A"].width = 20
        ws.column_dimensions["B"].width = 13
        for k in range(col_j0, col_jn + 1):
            ws.column_dimensions[chr(64 + k)].width = 9
        for k in range(n_cols - 2, n_cols + 1):
            ws.column_dimensions[chr(64 + k)].width = 12

        # Titre
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        t = ws.cell(row=1, column=1, value="PLANNING DU PERSONNEL HOSPITALIER")
        t.font = Font(bold=True, size=18, color="FFFFFF")
        t.fill = fond(BLEU_FONCE)
        t.alignment = centre
        ws.row_dimensions[1].height = 36

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n_cols)
        cycle = "cyclique" if SEMAINE_CYCLIQUE else "type"
        st = ws.cell(
            row=2, column=1,
            value=f"Semaine {cycle}  |  {P} personnes dont {len(SPECIALISTES)} spécialistes  |  "
                  f"Généré le {datetime.now():%d/%m/%Y à %H:%M}",
        )
        st.font = Font(italic=True, color=GRIS_TEXTE)
        st.alignment = centre

        # En-têtes
        entetes = ["Personnel", "Profil"] + JOURS + ["Jours trav.", "Gardes", "Repos"]
        for k, h in enumerate(entetes, start=1):
            c = ws.cell(row=4, column=k, value=h)
            c.font = Font(bold=True, color="FFFFFF")
            week_end = h in ("Sam", "Dim")
            c.fill = fond("C55A11" if week_end else BLEU_MOYEN)
            c.alignment = centre
            c.border = cadre
        ws.row_dimensions[4].height = 24

        # Lignes du personnel
        for i, nom in enumerate(PERSONNEL):
            r = premiere + i
            ws.row_dimensions[r].height = 24
            a = ws.cell(row=r, column=1, value=nom)
            a.font = Font(bold=True)
            a.alignment = gauche
            a.border = cadre
            profil = ws.cell(row=r, column=2,
                             value="Spécialiste" if nom in SPECIALISTES else "Généraliste")
            profil.alignment = centre
            profil.border = cadre
            profil.font = (Font(bold=True, color="7F6000") if nom in SPECIALISTES
                           else Font(color=GRIS_TEXTE))
            for j in range(J):
                c = ws.cell(row=r, column=col_j0 + j, value=tableau.iloc[i, j])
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

        # Couleurs automatiques (se mettent à jour si tu modifies une case)
        zone = f"{chr(64 + col_j0)}{premiere}:{chr(64 + col_jn)}{derniere}"
        for code, coul in COULEURS.items():
            regle_fill = PatternFill(start_color=coul, end_color=coul, fill_type="solid")
            police = Font(color=GRIS_TEXTE) if code == "-" else Font(bold=True)
            ws.conditional_formatting.add(
                zone,
                CellIsRule(operator="equal", formula=[f'"{code}"'], fill=regle_fill, font=police),
            )

        # Repos : rouge si moins de JOURS_REPOS_MIN jours de repos
        col_repos = chr(64 + n_cols)
        ws.conditional_formatting.add(
            f"{col_repos}{premiere}:{col_repos}{derniere}",
            CellIsRule(operator="lessThan", formula=[str(JOURS_REPOS_MIN)],
                       fill=PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")),
        )

        # Bloc EFFECTIFS PAR CRÉNEAU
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
            be = ws.cell(row=r, column=2, value=BESOIN[cr])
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

        # Légende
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


nom_fichier = os.path.abspath("planning_hopital.xlsx")
try:
    ecrire_excel(nom_fichier)
except PermissionError:
    # Le fichier est déjà ouvert dans Excel : on crée une copie horodatée
    nom_fichier = os.path.abspath(f"planning_hopital_{datetime.now():%H%M%S}.xlsx")
    ecrire_excel(nom_fichier)

print("\nFichier généré :", nom_fichier)

# Ouverture automatique dans Excel
try:
    if sys.platform.startswith("win"):
        os.startfile(nom_fichier)
    elif sys.platform == "darwin":
        subprocess.run(["open", nom_fichier])
    else:
        subprocess.run(["xdg-open", nom_fichier])
except Exception as err:
    print("Ouverture automatique impossible :", err)
