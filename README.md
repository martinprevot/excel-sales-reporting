# Reporting commercial sous Excel — tableau de bord interactif & analyse des ventes

Un classeur Excel de reporting commercial, prêt à être utilisé par une équipe de vente ou un contrôleur de gestion. Il est construit **100 % en formules, sans macro** : quand on change l'année, la région ou la catégorie dans les listes déroulantes, ou quand les données sont mises à jour, tout se recalcule.

**→ Télécharger le classeur : [`Superstore_Reporting.xlsx`](Superstore_Reporting.xlsx)**

![Tableau de bord](docs/screenshots/02_tableau_de_bord.png)

## Contenu du classeur

| Onglet | Rôle |
|---|---|
| **Accueil** | Navigation par liens hypertexte, légende des couleurs, liste des fonctions utilisées |
| **Tableau de bord** | 3 listes déroulantes (année, région, catégorie) → 7 KPI avec comparaison N-1, évolution mensuelle, CA et profit par catégorie, top et flop 5 des sous-catégories |
| **Analyse** | CA et marge par région × année, objectifs vs réalisé, impact des remises, rentabilité des 17 sous-catégories, taux de retour |
| **TCD** | Tableau croisé dynamique : CA et profit par région × année, filtrable par catégorie et segment |
| **Hypothèses** | Objectifs de croissance par région et seuil de remise (cellules jaunes à saisir) |
| **Données** | Table structurée `tblVentes` : 9 994 lignes de commande et 9 colonnes calculées |
| **Retours**, **Responsables** | Tables de référence utilisées par les recherches |

## Compétences Excel mises en œuvre

| Domaine | Mise en œuvre |
|---|---|
| **Agrégation conditionnelle** | `SOMME.SI.ENS`, `NB.SI.ENS`, `MOYENNE.SI.ENS` sur plusieurs critères, avec le joker `"*"` pour l'option « Toutes » |
| **Recherche** | `INDEX` + `EQUIV` (catégorie d'une sous-catégorie, responsable d'une région, objectifs), `NB.SI` pour repérer les commandes retournées |
| **Classement dynamique** | Top et flop 5 avec `GRANDE.VALEUR` et `PETITE.VALEUR` sur une clé unique (départage des ex-aequo), puis `INDEX`/`EQUIV`, et `RANG` |
| **Logique** | `SI` imbriqués (tranches de remise), `ET`, `OU`, `SIERREUR`, gestion des divisions par zéro |
| **Dates** | `ANNEE`, `MOIS`, délai d'expédition par différence de dates |
| **Modélisation** | Plages nommées (`d_CA`, `d_Region`…) qui rendent les formules lisibles, onglet d'hypothèses séparé des calculs, colonnes calculées dans la table source |
| **Comptage distinct sans macro** | Données triées par commande et indicateur « nouvelle commande » pour compter les commandes uniques, y compris par catégorie |
| **Outils** | Tableau structuré, tableau croisé dynamique, validation de données (listes déroulantes), mise en forme conditionnelle (échelles de couleurs, règles par formule), graphiques, liens hypertexte, volets figés, zones d'impression |

Exemple de formule du tableau de bord, chiffre d'affaires de la sélection :

```
=SOMME.SI.ENS(d_CA; d_Annee; $C$4; d_Region; $F$5; d_Categorie; $F$6)
```

où `$F$5 = SI(C5="Toutes"; "*"; C5)` transforme le choix « Toutes » en critère joker.

## Ce que montrent les chiffres

![Analyse](docs/screenshots/03_analyse.png)

- **Croissance :** le CA passe de 484 k$ (2014) à 733 k$ (2017), soit +14,8 % par an en moyenne. 2017 progresse de +20,4 %.
- **Les remises détruisent la marge.** Sans remise, la marge est de 29,5 %. Elle tombe à −15 % entre 21 et 40 % de remise, et à −77 % au-delà. Les 1 393 lignes remisées à plus de 20 % génèrent 363 k$ de CA mais **perdent 135 k$**.
- **Central est la région à surveiller.** C'est celle qui pratique le plus de remises : 5,1 % de marge en 2017 contre 17,5 % pour West, et seulement 91 % de son objectif 2017 atteint.
- **Trois sous-catégories sont déficitaires** sur 2014-2017 : Tables (−17,7 k$), Bookcases (−3,5 k$) et Supplies (−1,2 k$). Toutes appartiennent au mobilier, sauf Supplies.
- **Les retours sont concentrés à l'Ouest :** 11,7 % des commandes, contre 3 % ailleurs.

**Recommandation :** plafonner les remises à 20 % (seuil paramétrable dans l'onglet Hypothèses) et revoir la politique tarifaire des Tables, en priorité dans la région Central.

## Structure du dépôt

```
├── Superstore_Reporting.xlsx      # le livrable
├── data/raw/superstore_source.xlsx
├── scripts/
│   ├── build_workbook.py          # génère le classeur (openpyxl) : formules, mise en forme, graphiques
│   └── add_pivot.py               # insère le tableau croisé dynamique (LibreOffice / API UNO)
└── docs/screenshots/
```

Le classeur peut être régénéré à l'identique avec `python scripts/build_workbook.py` (nécessite Python, openpyxl, pandas et LibreOffice). Il s'utilise ensuite seul, sans Python.

## Captures

| Accueil | Tableau croisé dynamique | Hypothèses |
|---|---|---|
| ![](docs/screenshots/01_accueil.png) | ![](docs/screenshots/04_tcd.png) | ![](docs/screenshots/05_hypotheses.png) |

*Captures générées avec LibreOffice. Dans Excel, le tableau croisé dynamique s'actualise à l'ouverture et affiche les libellés en français.*

## Données
**Sample Superstore**, jeu de données d'exemple fourni par Tableau : un distributeur américain **fictif** de fournitures de bureau, mobilier et matériel high-tech. 9 994 lignes de commande 2014-2017, en dollars US. Les objectifs de croissance de l'onglet Hypothèses sont des valeurs de démonstration.
