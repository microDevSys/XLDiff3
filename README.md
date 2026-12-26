# XLDiff3

XLDiff3 est un outil VB.NET de comparaison de deux feuilles Excel utilisant `Microsoft.Office.Interop.Excel`. Les lignes sont rapprochées via une **clé située en colonne A**, puis les cellules sont colorées directement dans les feuilles pour visualiser les différences.

## Fonctionnement

La comparaison est réalisée par `ExcelComparerWithColor.CompareAndColor(sheet1, sheet2)` (`Diff/ExcelComparer.vb`), qui retourne un objet `DiffResult`.

1. **Lecture** : chaque feuille est lue en tableau 2D via `ExcelSheetReader.ReadSheet` (index 0-based, la ligne 0 est l'en-tête).
2. **Indexation** : les clés de la colonne A de chaque fichier sont indexées. Les clés vides sont ignorées. Une clé déjà rencontrée est un doublon, et sa position est mémorisée.
3. **Comparaison fichier 1 → fichier 2** : pour chaque clé du fichier 1,
   - présente dans les deux fichiers : comparaison cellule par cellule ;
   - absente du fichier 2 : toute la ligne est colorée.
4. **Lignes présentes uniquement dans le fichier 2** : toute la ligne est colorée.
5. **Doublons** : la cellule de la colonne A est colorée en orange **en dernier**, pour ne pas être écrasée par les autres colorations.

## Légende des couleurs

| Couleur | Signification |
|---|---|
| Vert (`MediumSpringGreen`) | Cellule identique dans les deux fichiers |
| Rouge | Cellule différente entre les deux fichiers |
| Bleu clair (`LightBlue`) | Ligne présente dans le fichier 1 uniquement |
| Jaune | Ligne présente dans le fichier 2 uniquement |
| Orange | Clé en doublon (colonne A uniquement) |

## Résultat de la comparaison (`DiffResult`)

| Propriété | Description |
|---|---|
| `Commun` | Clés dont toutes les cellules sont identiques |
| `PartielF1` / `PartielF2` | Clés présentes dans les deux fichiers avec au moins une différence |
| `PresentF1AbsentF2` | Clés présentes uniquement dans le fichier 1 |
| `PresentF2AbsentF1` | Clés présentes uniquement dans le fichier 2 |
| `DoublonsF1` / `DoublonsF2` | Clés en doublon dans chaque fichier |
| `DoublonsF1Positions` / `DoublonsF2Positions` | Index (0-based) des lignes en doublon, utilisés pour la coloration finale |

## Structure

```
XLDiff3
└── Diff
    ├── ExcelComparer.vb   ' Comparaison et coloration
    └── DiffResult.vb      ' Résultat de la comparaison
```

## Notes techniques

- Les index des tableaux de données sont 0-based, alors que ceux d'Excel (`Cells`) sont 1-based : `+ 1` lors de la conversion.
- Seules les colonnes réellement présentes dans chaque fichier sont colorées.

## Prérequis

- Windows avec Microsoft Excel installé
- .NET avec référence à `Microsoft.Office.Interop.Excel`
- Visual Studio 2022

## Installation

Pour installer XLDiff3, clonez le dépôt et ouvrez le projet dans Visual Studio 2022. Assurez-vous que toutes les dépendances sont correctement référencées avant de compiler.