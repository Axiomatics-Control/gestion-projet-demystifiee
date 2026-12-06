# La gestion de projet démystifiée

Formation pratique à la gestion de projet d'ingénierie EIA, sur un projet suivi de bout en bout
(retrofit d'une ligne de conditionnement, CAPEX 420 k€, arrêt de 3 semaines).
Chaque module : le cas, la méthode, un outil, un exercice corrigé, une fiche récap.

**Application :** https://axiomatics-control.github.io/gestion-projet-demystifiee/

## Installer

- **iPhone, iPad** : ouvrir l'adresse dans Safari → bouton Partager → « Sur l'écran d'accueil ».
- **PC Windows, Mac** : ouvrir l'adresse dans Edge ou Chrome → icône « Installer » dans la barre d'adresse.
- **Android** : Chrome → menu → « Installer l'application ».

Une fois installée, l'application fonctionne hors ligne.

## Mises à jour (façon App Store)

À chaque ouverture, l'application compare sa version à `version.json`. Si une version plus récente
est publiée, un bandeau « Mise à jour disponible » affiche les nouveautés et un bouton
« Mettre à jour ». Après la mise à jour, un écran « Quoi de neuf » s'affiche une fois.
La progression dans les modules est conservée. Page « Mises à jour » : bouton de version en haut à droite.

### Publier une nouvelle version

```
python outils/publier.py 1.1.0 "Modules 4 et 5 : ressources et budget CAPEX."
git commit -am "Version 1.1.0" && git push
```

Le script met à jour `index.html` (version + historique), `sw.js` (cache) et `version.json`.

## Contenu

| Module | État |
|---|---|
| 1. Découper le projet (WBS) | disponible |
| 2. Estimer | disponible |
| 3. Planifier | disponible |
| 4. Ressources | disponible |
| 5. Budget CAPEX | disponible |
| 6. Suivre le réel | disponible |
| 7. Risques et modifications | disponible |
| 8. Piloter et clôturer | disponible |
| Mon guide (le pas-à-pas du chef de projet) | disponible |

### Documents types

Le dossier `modeles/` contient 21 modèles prêts à remplir (11 Word, 10 Excel), chacun avec un exemple tiré du projet L3 :
fiche projet, liste des lots (WBS), RACI, cahier des charges de consultation, comparaison des offres, registre des risques,
suivi des commandes, analyse fonctionnelle, fiche de modification, compte rendu, rapport de comité, suivi du CAPEX,
valeur acquise, cahier de recette, PV de FAT, planning d’arrêt, go / no-go, plan de retour arrière, suivi des réserves,
PV de réception, retour d’expérience. Ils sont proposés phase par phase dans « Mon guide ».

Pour les régénérer : `node outils/modeles/docs.js modeles` (Word, paquet npm `docx`) et
`python3 outils/modeles/sheets.py modeles` (Excel, `openpyxl`), puis recalculer les classeurs dans Excel ou LibreOffice.

Ratios et taux horaires : ordres de grandeur pédagogiques, à recaler sur son propre historique.
Police Schibsted Grotesk sous licence SIL OFL (`fonts/OFL.txt`).
