# CCQ — Assemblage V5.1.1 Premium

## Correction du bug V5.1

Cette version corrige deux points pratiques :

- le script peut maintenant se lancer **sans arguments**
- le lanceur Windows crée automatiquement **`.venv`**, installe les dépendances, puis exécute l’assemblage

## Lancement recommandé sous Windows

Double-cliquez sur :

- `build_ccq_v5_1_1_premium.bat`

ou lancez dans PowerShell :

```powershell
.\build_ccq_v5_1_1_premium.bat
```

## Ce que le script détecte automatiquement

S’il est lancé sans arguments, il cherche automatiquement :

- `assemblage_v2_BACK.zip`
- `assemblage_v3_14_04_2026.zip`

Dans :

- le dossier courant
- le dossier du script
- le dossier parent

## Sorties par défaut

Si vous ne donnez aucun argument, la sortie sera créée ici :

```text
sortie\CCQ-Livre-v5_1_1-premium-A5.docx
```

et le manifeste ici :

```text
sortie\ccq_manifest_v5_1_1.json
```

## Lancement direct du script Python

Cette commande fonctionne désormais même sans arguments si les deux archives sont placées dans le même dossier que le script :

```powershell
python .\merge_livre_docx_v5_1_1_premium.py
```

Vous pouvez aussi forcer les chemins :

```powershell
python .\merge_livre_docx_v5_1_1_premium.py `
  --v2 .\assemblage_v2_BACK.zip `
  --v3 .\assemblage_v3_14_04_2026.zip `
  --output .\sortie\CCQ-Livre-v5_1_1-premium-A5.docx
```

## Résultat éditorial

La logique V5.1 est conservée :

- sommaire court avec chapitres seulement
- dans le corps : `Chapitre X` puis le vrai titre du chapitre
- suppression des blocs répétitifs et parasites
- réduction des blancs inutiles
- harmonisation renforcée des styles

## Après ouverture dans Word

Faites :

- `Ctrl + A`
- `F9`

pour actualiser les champs.
