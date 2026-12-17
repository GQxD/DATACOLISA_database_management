# Fichiers d'exemple — test de la Création UUID

Trois classeurs au format **« COLISA en cours »**, avec la structure réelle produite
par le logiciel (41 ou 42 colonnes, onglets `Type echantillon`, `Espèces`, `Stade`…).

Ils contiennent les mêmes 12 échantillons, répartis sur 4 poissons :

| Numéro individu | Espèce | Échantillons | Ce qu'il illustre |
|---|---|---|---|
| 4471 | SAT | EB, EC, OT, EP, NN | une famille complète + deux indépendants |
| 4472 | SAT | EB, OT | une famille réduite |
| 4473 | BRO | EB, EC, MU | une famille + un muscle indépendant |
| 4474 | SAT | NN, CHL | **aucune** écaille : que des indépendants |

Rappel de la règle : **EB + EC + OT** d'un même individu partagent un UUID.
`EP`, `NN`, `MU`, `CHL` et tous les autres types reçoivent chacun le leur.

---

## Exemple 1 — sans colonne UUID

**41 colonnes**, la dernière est `Otolithes`. C'est le cas d'un fichier d'avant
l'arrivée des UUID — le plus courant.

Attendu après traitement :

- une colonne `UUID` est **créée en 42ᵉ position**
- `T8956`, `T8957`, `T8958` (EB/EC/OT du poisson 4471) reçoivent **le même** UUID
- `T8959` (EP) et `T8960` (NN) reçoivent chacun le leur
- `T8961`, `T8962` (4472) partagent un UUID, différent de celui du 4471
- `T8963`, `T8964` (4473) partagent, `T8965` (MU) est seul
- `T8966`, `T8967` (4474) sont seuls chacun

Compte rendu : *12 UUID écrits, 4 hérités d'une famille, 8 créés, colonne UUID créée*

---

## Exemple 2 — UUID partiels

**42 colonnes.** Deux UUID sont déjà posés : sur l'écaille brute du 4471 (`T8956`)
et sur l'otolithe du 4472 (`T8962`).

Attendu :

- les deux UUID existants sont **conservés à l'identique**
- `T8957` et `T8958` **héritent** de l'UUID de `T8956`
- `T8961` hérite de l'UUID de `T8962` — la transmission marche aussi
  **du fils vers le parent**, pas seulement l'inverse
- tout le reste est complété normalement

Compte rendu : *10 UUID écrits, 4 hérités d'une famille, 6 créés, 2 déjà présents, conservés*

---

## Exemple 3 — conflit à arbitrer

**42 colonnes.** L'écaille brute `T8956` et l'écaille montée `T8957` du **même
poisson 4471** portent déjà **deux UUID différents** — une incohérence.

Attendu :

- les deux UUID en conflit sont **laissés tels quels**, rien n'est écrasé
- `T8958` (l'otolithe de cette famille) est **laissé vide** : le logiciel ne
  devine pas lequel des deux lui appliquer
- le conflit est signalé dans le compte rendu, avec les deux valeurs
- **les autres poissons du fichier sont traités normalement**

Compte rendu : *9 UUID écrits, …, 1 laissé vide (conflit)* + le détail du conflit

C'est à toi de trancher dans Excel, puis de relancer l'outil : il complétera
la ligne restée vide.

---

## Comment tester

1. Lancer l'application
2. Cliquer sur **Creation UUID**
3. Choisir **Un fichier**, puis l'un des trois exemples
   — ou **Un dossier** et pointer ce dossier-ci pour traiter les trois d'un coup

Chaque fichier est **copié avant toute écriture**, en
`<nom>_avant_uuid_<date>_<heure>.xlsx`, dans le même dossier.

> Pour recommencer à zéro, supprime les fichiers traités et renomme les
> sauvegardes. Ou demande-moi de régénérer les exemples.
