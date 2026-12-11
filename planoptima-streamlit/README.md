# PlanOptima — version Streamlit

Version Streamlit des deux modules **Planning hospitalier** et **Planning des examens universitaires**, branchée sur les mêmes moteurs OR-Tools CP-SAT que la version Flask :

- `moteur_hopital.py`
- `moteur_examens.py`

## Contenu

```
planoptima-streamlit/
├── streamlit_app.py          ← point d'entrée Streamlit
├── moteur_hopital.py         ← moteur hospitalier (inchangé)
├── moteur_examens.py         ← moteur examens (inchangé)
├── requirements.txt          ← streamlit, ortools, pandas, openpyxl
├── .streamlit/config.toml    ← thème PlanOptima
├── .gitignore
├── source_originale_hopital.py   ← référence
└── source_originale_examens.py   ← référence
```

## Fonctionnalités

- Deux modules accessibles depuis la barre latérale.
- Contextes par défaut pré-remplis :
  - Examens : **ISSEA** (20 examens) et **UY1 — Faculté des Sciences** (12 examens).
  - Hôpital : **Hôpital Central de Yaoundé** et **Hôpital Général de Yaoundé**.
- Assistant examens en 7 étapes avec validation : on ne passe à l'étape suivante que si les informations requises sont saisies.
- Contrôle de faisabilité hospitalier avant génération.
- Génération OR-Tools CP-SAT.
- Export Excel via bouton de téléchargement :
  - `planning_hopital.xlsx` : feuilles Planning + Indicateurs.
  - `planning_examens.xlsx` : 6 feuilles (Résumé, Planning général, Grille par promotion, Occupation des salles, Surveillants, Charge surveillants).

## Lancer en local

```bash
cd planoptima-streamlit
pip install -r requirements.txt
streamlit run streamlit_app.py
```

Puis ouvrir `http://localhost:8501`.

## Déployer sur Streamlit Community Cloud (lien permanent)

1. Créez un dépôt GitHub, par exemple `planoptima-streamlit`.
2. Déposez-y **tout le contenu de ce dossier** (pas le dossier parent).
3. Allez sur https://share.streamlit.io et connectez-vous avec GitHub.
4. Cliquez **Create app** → « Yup, I have an app ».
5. Renseignez :
   - **Repository** : `votre-compte/planoptima-streamlit`
   - **Branch** : `main`
   - **Main file path** : `streamlit_app.py`
6. Dans **App URL**, choisissez un sous-domaine, par exemple `planoptima`.
7. **Advanced settings** → Python `3.12`.
8. Cliquez **Deploy**.

Après quelques minutes, le lien permanent sera :

```
https://planoptima.streamlit.app
```

ou, si le sous-domaine est déjà pris :

```
https://<votre-compte>-planoptima-streamlit-<hash>.streamlit.app
```

## Notes

- Le dépôt doit être public pour que l'application soit publique par défaut ; sinon utilisez **Share → Make this app public**.
- Les applications Community Cloud sans trafic pendant 12 h peuvent s'endormir ; un visiteur peut les réveiller.
- Les calculs examens peuvent prendre jusqu'à 60 s par défaut ; le temps max est réglable à l'étape 7.
- Aucun serveur Flask n'est nécessaire : Streamlit exécute directement les moteurs Python.
