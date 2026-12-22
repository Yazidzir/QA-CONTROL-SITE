# QA CONTROL SITE

Application web (Flask) de suivi qualité de chantier : génération des RFI (demandes d'inspection) et de leurs
fiches de contrôle, registre, permis de travail, application mobile des ingénieurs de site, suivi des essais
et des ouvrages.

## Démarrage

```
pip install -r requirements.txt
python app.py        (ou lancer.bat)
```

Puis ouvrir http://127.0.0.1:5000. Au premier démarrage, un compte administrateur est créé et son mot de passe
s'affiche dans la fenêtre du serveur (ou définir les variables RFI_ADMIN / RFI_ADMIN_MDP avant le lancement).

## Données

Ce dépôt ne contient que le code. Les données (registre, modèles Excel/Word, documents signés, essais,
déclarations, comptes, configuration `config.json`) restent sur le poste et ne doivent jamais être ajoutées :
le fichier `.gitignore` n'autorise que le code.