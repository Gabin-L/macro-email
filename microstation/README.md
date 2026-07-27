# Automatisation nomenclature / table de débit — MicroStation V8i (BE STIA)

Palier 1 de la stratégie proposée : faire porter la donnée nomenclature
*par* les isométriques (Tags MicroStation), plutôt que de la recompter à
la main après coup. Ce dossier contient les deux premières macros VBA et
le schéma de tags qu'elles supposent.

## Contenu

```
microstation/
  README.md                          <- ce fichier
  vba/modSTIA_Extraction.bas         <- nomenclature d'UN isométrique -> Excel
  vba/modSTIA_BatchExtraction.bas    <- table de débit consolidée de TOUT un dossier -> Excel
```

## 1. Pré-requis : définir les Tag Sets (une seule fois)

À faire dans MicroStation V8i via le dialogue natif **Element > Tags >
Define** (le libellé exact peut varier légèrement selon votre
configuration/workspace — cherchez "Tag" dans le menu Element si
l'emplacement diffère). Le plus simple est de le faire une fois dans un
fichier **modèle/seed** que vous dupliquerez pour chaque nouvel
isométrique, plutôt que de le refaire à chaque fichier.

**Définir tous les champs en type "Character" (texte)**, y compris ceux
qui sont numériques (DN, LONGUEUR, QTE, KG) : ça simplifie la lecture VBA,
qui fait elle-même la conversion numérique à l'extraction.

### Tag Set `STIA_ENTETE` — 1 instance, attachée au cartouche/bordure

| Champ | Contenu |
|---|---|
| NLIGNE | N° de ligne complet (ex: `50-EPC-001-SS`) |
| CLASSE | Classe de tuyauterie (ex: `A1B`) |
| FLUIDE | Code fluide (ex: `EPC`) |
| PDESIGN | Pression de conception |
| TDESIGN | Température de conception |
| MATIERE | Matière du tube (ex: `316L`) |
| SCHEDULE | Schedule (ex: `10S`) |
| TEST | Type/pression d'essai |
| NORME | Norme de référence (ex: `ASME B31.3-2022`) |

### Tag Set `STIA_COMPOSANT` — 1 instance par composant placé

| Champ | Contenu |
|---|---|
| DESCRIPTION | Ex: `Coude 90 LR BW`, `Tube`, `Bride col. lev. RF PN16` |
| DN | Diamètre nominal |
| SCH | Schedule |
| MATIERE | Matière |
| NASTM | N° ASTM (ex: `SA-312 TP316L`) |
| LONGUEUR | Longueur en mm (tronçons de tube ; laisser vide pour les raccords) |
| QTE | Quantité représentée par cette instance (laisser vide = 1) |
| KG | Masse unitaire en kg (laissez vide pour un tronçon de tube : elle est recalculée automatiquement depuis l'abaque DN/SCH) |

La saisie elle-même se fait avec l'outil natif **Element > Tags >
Attach** — pas besoin de code pour ça, seule l'extraction est automatisée
ici.

## 2. Installation des macros

1. Dans MicroStation : **Tools/Utilities > Macro > Visual Basic Editor**
   (ou keyin `vba edit`).
2. Créer un nouveau projet VBA si besoin (`vba project new`), lui donner
   un nom (ex: `STIA_Nomenclature`).
3. **File > Import File...** et importer `modSTIA_Extraction.bas`.
4. Recommencer pour `modSTIA_BatchExtraction.bas` (dans le **même**
   projet : ce module appelle des fonctions publiques du premier).
5. Enregistrer le projet VBA (`.mvba`).

## 3. Utilisation

### Nomenclature d'un isométrique (fichier actif)

Ouvrir l'isométrique concerné, puis lancer :

```
vba run modSTIA_Extraction.GenererNomenclatureFichierActif
```

Un classeur Excel s'ouvre avec l'en-tête de ligne et le tableau de
nomenclature (quantités et longueurs regroupées, masses calculées).

### Table de débit consolidée d'un projet entier

```
vba run modSTIA_BatchExtraction.GenererTableDeDebitProjet
```

Indiquer le chemin du dossier contenant les `.dgn` du projet. La macro
ouvre chaque fichier, génère son onglet, puis produit un onglet **"Table
debit consolidee"** qui regroupe tous les composants identiques (même
description/DN/SCH/matière/N° ASTM) sur l'ensemble du dossier, avec
quantité, longueur et masse totales.

**Recommandé avant un lancement en série** : tester d'abord sur une copie
d'un petit dossier de 2-3 fichiers.

## 4. Fiabilité — ce qui est vérifié, ce qui ne l'est pas

Ce code a été écrit à partir de la documentation officielle de l'API VBA
MicroStation, sans accès à une installation MicroStation pour l'exécuter
réellement dans cet environnement de développement. Deux catégories :

**Confirmé par la documentation Bentley / LA Solutions** :
`Element.HasAnyTags`, `Element.GetTags()`, `TagElement.Value`,
`TagElement.TagSetName`, `TagElement.TagDefinitionName`,
`ElementScanCriteria` + `ActiveModelReference.Scan(...)` +
`ElementEnumerator.MoveNext`/`.Current`.

**À vérifier en priorité sur votre poste** (dans l'éditeur VBA : `F2`
Object Browser, rechercher "DesignFile", "TagElement") avant un usage en
série :
- `Application.OpenDesignFile(chemin)` et `DesignFile.Close` — signature
  exacte à confirmer (nom de paramètres, valeur de retour).
- Le comportement de `ElementScanCriteria` par défaut (sans restriction de
  type) sur un fichier volumineux — peut être lent ; si besoin, restreindre
  avec `.IncludeType` une fois que vous savez si vos composants tagués
  sont bien des `msdElementTypeCellHeader`.

Si une de ces lignes ne compile pas ou plante à l'exécution, c'est
probablement un nom de méthode/propriété légèrement différent dans votre
version V8i — l'Object Browser donnera le nom exact à corriger.

## 5. Prochaines étapes possibles

- Scripter la création des Tag Sets eux-mêmes (actuellement : dialogue
  natif, une fois par fichier modèle) une fois la syntaxe `.Add` confirmée
  dans votre Object Browser.
- Formulaire de saisie dédié pour accélérer l'attache des tags sur les
  composants les plus fréquents.
- Palier 2 : bascule vers un linkage base de données (ODBC) pour
  interroger la nomenclature sans repasser par MicroStation.
- Optimisation du débit (nesting) : à partir de l'onglet consolidé,
  calculer un plan de découpe optimisé sur barres commerciales (6 m/12 m)
  par un algorithme simple (First-Fit-Decreasing).
