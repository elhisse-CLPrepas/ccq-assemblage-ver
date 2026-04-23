# CCQ — Assemblage V5.1 Premium

## Objectif

Cette version 5.1 assemble le livre **Conscience Collective Quantique** à partir de :

- `assemblage_v2_BACK.zip`
- `assemblage_v3_14_04_2026.zip`

Elle privilégie les contenus V3 pour le corps du livre et applique une harmonisation plus forte.

## Ce que change la V5.1

- sommaire court avec **titres de chapitres seulement**
- dans le corps :
  - `Chapitre 1`
  - puis juste dessous le **vrai titre du chapitre**
- suppression des répétitions et blocs parasites :
  - `Ouverture du chapitre`
  - `Enjeu, question centrale et promesse`
  - `Chapô`
  - `Chapô du chapitre`
  - `Version V3 optimisée pour édition imprimée`
  - `Conscience Collective Quantique`
  - `Physique quantique, champ d'information et devenir collectif de l'humanité`
  - lignes auteur répétées en tête de chapitre
- réduction des blancs inutiles dans le corps par nettoyage des paragraphes vides et resserrement des espacements
- harmonisation des styles de chapitre, sous-titre et intertitres

## Dépendances

Dans votre terminal VS Code :

```powershell
py -m pip install python-docx docxcompose lxml
```

## Commande recommandée

```powershell
py .\merge_livre_docx_v5_1_premium.py `
  --v2 .\assemblage_v2_BACK.zip `
  --v3 .\assemblage_v3_14_04_2026.zip `
  --output .\sortie\CCQ-Livre-v5_1-premium-A5.docx `
  --manifest .\sortie\ccq_manifest_v5_1.json `
  --toc-mode chapter-only `
  --body-chapter-heading chapter-and-title `
  --font-name Garamond
```

## Résultat attendu

- sommaire court
- introduction et conclusion conservées
- chapitres numérotés avec présentation uniforme
- pagination liminaires / corps conservée
- manifeste JSON des sources retenues

## Conseil après ouverture dans Word

Faites :

- `Ctrl + A`
- puis `F9`

pour actualiser les champs.
