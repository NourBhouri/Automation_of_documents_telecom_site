# Telecom Inmen — Système de Gestion des Consultations

## Prérequis

```bash
pip install flask python-docx
```

## Lancer l'application

```bash
cd telecom_app
python app.py
```

Ouvrir http://localhost:5050 dans le navigateur.

## Déploiement public gratuit sur Render

Si vous voulez un lien qui marche sans lancer Flask sur votre PC, déployez l'app sur Render.

1. Poussez ce dossier sur GitHub.
2. Créez un compte gratuit sur Render.
3. Cliquez sur **New +** puis **Web Service**.
4. Connectez votre dépôt GitHub.
5. Render va utiliser le fichier `render.yaml` déjà présent.
6. Une fois déployé, Render vous donne une URL publique que tout le monde peut ouvrir.

Commandes utilisées par Render :

```bash
pip install -r requirements.txt
gunicorn app:app
```

Remarque : les fichiers uploadés et générés sont stockés localement sur l'hébergement. Pour une démo publique simple, c'est suffisant. Si vous voulez une conservation durable des fichiers, il faudra ajouter un stockage persistant.

---

## Comment utiliser les templates DOCX

Pour que le remplissage automatique fonctionne, ajoutez des **marqueurs** dans vos fichiers Word :

| Marqueur                   | Description                                     |
| -------------------------- | ----------------------------------------------- |
| `{{N_CONSULTATION}}`       | N° de la consultation (ex: 11/SA/DAF/DRTS/2026) |
| `{{OBJET_N}}`              | N° de l'objet                                   |
| `{{NOM_FOURNISSEUR}}`      | Nom du fournisseur / titulaire                  |
| `{{DATE}}`                 | Date du document                                |
| `{{DATE_LIMITE}}`          | Date limite de réception                        |
| `{{DATE_OUVERTURE}}`       | Date d'ouverture des plis                       |
| `{{OBJET_CONSULTATION}}`   | Objet complet de la consultation                |
| `{{BUDGET_ALLOUE}}`        | Budget alloué (ex: 42 000 DT)                   |
| `{{RUBRIQUE_BUDGETAIRE}}`  | Rubrique budgétaire                             |
| `{{COMMISSION_PRESIDENT}}` | Président de la commission                      |
| `{{DIRECTEUR_REGIONAL}}`   | Directeur Régional                              |
| `{{NB_LETTRES}}`           | Nombre de lettres envoyées                      |
| `{{TODAY}}`                | Date d'aujourd'hui                              |

## Workflow (3 étapes)

1. **Étape 1** : Saisir Objet N° + Nom fournisseur → les autres champs se remplissent auto depuis les fichiers
2. **Étape 2** : Uploader les 7 fichiers DOCX templates
3. **Étape 3** : Vérifier le tableau des lettres + observations
4. **Étape 4** : Générer → ZIP téléchargé automatiquement

## Structure du projet

```
telecom_app/
├── app.py              # Serveur Flask
├── requirements.txt
├── templates/
│   └── index.html      # Interface web
├── uploads/            # Fichiers uploadés (temporaire)
└── output/             # Fichiers générés
```
