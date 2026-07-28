# Fusion annuaire fournisseurs / sous-traitants — BE STIA

Fusionne sans doublon les 3 fichiers fournisseurs de l'entreprise
(Listing_Fournisseur__Sous_traitant.xlsx, Contacts_fournisseurs_Anthony.xlsx,
Fournisseurs_Fusion.xlsx) en un annuaire consolidé : contact, email,
téléphone, secteur d'activité, spécificité/compétences, avec vérification
croisée des informations.

## Contenu

```
fournisseurs/
  README.md                                 <- ce fichier
  vba/modSTIA_FusionFournisseurs.bas        <- macro Excel : refait la fusion depuis 3 fichiers source
  scripts/parse_sources.py                  <- parsing des 3 fichiers sources -> lignes normalisées
  scripts/build_directory.py                <- regroupement/dédoublonnage -> fiches fournisseur
  scripts/build_workbook.py                 <- génération du classeur Excel final (4 feuilles)
  output/Annuaire_Fournisseurs_STIA.xlsx    <- résultat de la fusion (livraison du 28/07/2026)
```

## 1. Le livrable : Annuaire_Fournisseurs_STIA.xlsx

Classeur à jour, prêt à l'emploi, 4 feuilles :

- **Annuaire Fournisseurs** — 167 fiches fournisseur/sous-traitant/prestataire
  uniques (sur 451 lignes sources fusionnées), triées par ordre alphabétique.
  Colonnes : Entreprise, Contact(s), Email(s), Téléphone(s), Secteur
  d'activité, Spécificité / Domaine de compétences, Type, Localisation
  (sous-traitants), Sources, Notes de vérification.
- **Synthèse par secteur** — nombre de fournisseurs par secteur d'activité
  (39 secteurs), formules `SUMPRODUCT`/`SEARCH` dynamiques sur la feuille
  Annuaire.
- **Sous-traitants – Procédés** — matrice des procédés (découpe laser,
  pliage, usinage, cintrage, emboutissage, métallerie/soudure) pour les 13
  sous-traitants industriels de la zone Derval (44), avec ville/distance.
- **Vérification croisée** — méthode de fusion appliquée, et détail des 26
  fiches concernées par une fusion, une correction, ou un point à vérifier
  manuellement (voir §3).

## 2. La macro : refaire la fusion depuis des fichiers mis à jour

`vba/modSTIA_FusionFournisseurs.bas` reproduit le socle mécanique de cette
fusion directement dans Excel, pour la relancer quand Listing_Fournisseur,
Contacts_Anthony ou Fournisseurs_Fusion auront été mis à jour.

### Installation

1. Dans Excel : **Développeur > Visual Basic** (`Alt+F11`). Si l'onglet
   Développeur n'est pas visible : **Fichier > Options > Personnaliser le
   ruban**, cocher "Développeur".
2. **Fichier > Importer un fichier...** et importer
   `modSTIA_FusionFournisseurs.bas`.
3. Enregistrer le classeur contenant la macro au format **.xlsm**
   (macro-enabled).

### Utilisation

`Alt+F8` > `FusionnerFournisseurs` > Exécuter — ou F5 dans l'éditeur VBA
avec le curseur dans `FusionnerFournisseurs`.

La macro demande successivement les 3 fichiers source (dans l'ordre :
Listing_Fournisseur, Contacts_Anthony, Fournisseurs_Fusion), puis génère un
nouveau classeur avec l'onglet **Annuaire Fournisseurs** consolidé.

**Vérification après exécution** : la macro affiche le nombre de fiches
générées. Comparer ce nombre aux ~167 fiches de la livraison initiale — un
écart important (à la baisse comme à la hausse) signale probablement une
nouvelle variante de nom d'entreprise à ajouter à la table
`ALIAS_CONFIRMES` en tête du module, ou une nouvelle société réellement
ajoutée aux fichiers source.

### Limites connues (par rapport au classeur livré)

La macro applique la même méthode que la fusion initiale (regroupement par
nom normalisé, fusion automatique par email identique, table d'alias
confirmés, exclusion des identifiants/mots de passe), mais **pour rester
lisible en VBA** :

- Le dictionnaire de mots-clés secteur est un sous-ensemble (~20 entrées)
  de celui utilisé pour la livraison initiale (~60 entrées) — des produits
  très spécifiques peuvent rester "non catégorisés".
- Elle ne refait pas le rapprochement orthographique par similarité
  (difflib) ni le recoupement automatique par domaine mail générique/non
  générique : ces deux étapes ont servi à *découvrir* les alias actuels,
  qui sont maintenant figés dans `ALIAS_CONFIRMES`. Une **nouvelle**
  variante de nom (pas encore connue) devra être identifiée à la main et
  ajoutée à la table.
- Elle ne génère pas les feuilles Synthèse / Sous-traitants-Procédés /
  Vérification croisée (uniquement l'annuaire consolidé).

Pour une fusion aussi complète que la livraison initiale (nouvelles
sociétés, nouveaux secteurs, nouvelle revue croisée complète), relancer la
même analyse que celle documentée ci-dessous (§4) plutôt que la seule
macro.

## 3. Résumé des corrections apportées lors de la fusion initiale

Voir le détail complet (26 fiches) dans la feuille **Vérification croisée**
du classeur. En résumé :

- **1 identifiant/mot de passe exclu** : la ligne GEODIS de
  Contacts_fournisseurs_Anthony.xlsx contenait un identifiant et un mot de
  passe internes (portail transporteur) mélangés aux colonnes
  Contact/Email — exclus de l'annuaire, les 2 contacts GEODIS réels ont été
  conservés.
- **1 coquille de contact corrigée** : "FRIGENT David" (Contacts Anthony /
  Fournisseurs Fusion) → "PRIGENT David", confirmé par 2 occurrences
  concordantes dans Listing_Fournisseur et par l'email
  david.prigent@mecaprotec.com.
- **6 fusions de variantes de nom confirmées** par recoupement email/
  domaine/téléphone (ex DOLOGRAPHIC = HD SIGNALETIQUE, FRANS BOHNOMME =
  CHAUSSON, SONAFI = TRANSFLEX, MICHAUD CHAILLY = MICHAUD & CHAILLY, NEWLOK
  = NEW LOC, TEKNI-LEV = TECKNI-LEV), en plus des fusions automatiques par
  email strictement identique (CAMPBON MECANIQUE, DELTA MECA, SERIC,
  MECAPROTEC, MECATLANTIQUE).
- **Environ 8 signalements "à vérifier"** laissés en l'état plutôt que
  fusionnés faute de certitude suffisante (ex groupe Émile Maurin : 3
  divisions à contacts distincts sur le même domaine mail ; DIS ACIER /
  PROLIANS VAMA et OREXAD / RUBIX : même domaine mail, agences
  potentiellement distinctes ; GODET : une ligne source utilise un domaine
  mail différent, à vérifier).
- Numéros de téléphone et adresses email nettoyés (espaces/points/tirets
  variés normalisés, adresses malformées corrigées, ex un ">" parasite en
  fin d'adresse).

## 4. Reproduire l'analyse complète en Python (scripts/)

Les scripts `scripts/parse_sources.py` → `scripts/build_directory.py` →
`scripts/build_workbook.py` (dans cet ordre) reproduisent l'intégralité de
l'analyse utilisée pour la livraison initiale (dédoublonnage par nom
normalisé + email + domaine + téléphone + rapprochement orthographique,
classification secteur par ~60 mots-clés, génération des 4 feuilles).
Dépendances : `openpyxl`. Les chemins des 3 fichiers source sont en tête de
`parse_sources.py` — à adapter si les fichiers sont déplacés.

## 5. Fiabilité — ce qui est vérifié, ce qui ne l'est pas

La macro VBA a été écrite à partir de la documentation officielle de l'API
VBA Excel (`Workbooks.Open`, `Range`, `Scripting.Dictionary`,
`VBScript.RegExp`, `Application.GetOpenFilename`), mais **n'a pas pu être
exécutée dans cet environnement de développement, faute d'Excel installé**.
À valider sur les 3 fichiers réels avant un usage récurrent : ouvrir
d'abord une copie des 3 fichiers, lancer la macro, et comparer le nombre de
fiches obtenu (~167 attendu sur le jeu de données actuel) et quelques
fiches au hasard contre `output/Annuaire_Fournisseurs_STIA.xlsx`.

Les scripts Python (§4), eux, ont été exécutés et vérifiés dans cet
environnement : c'est la méthode qui a produit le classeur livré.
