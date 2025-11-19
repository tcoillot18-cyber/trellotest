# trellotest

Ce dépôt minimal sert uniquement de vérification : il confirme que je peux modifier les fichiers directement depuis cet environnement de développement à distance.

## Modèle VBA pour suivre le portefeuille projets

Le dépôt contient désormais un module VBA (`PortfolioTemplate.bas`) qui construit automatiquement un classeur Excel répondant aux spécifications suivantes :

- 9 colonnes successives pour suivre l'avancement : `Non démarré`, `Cadrage`, `Étude détaillée`, `Achats`, `Réalisation`, `Poste-réalisation`, `Clôturé`, `Abandon`, `Report`.
- Trois colonnes d'identification (Département, Direction, Service) alimentées par listes déroulantes reprenant l'organisation fournie.
- Colonnes pour l'axe stratégique, le programme, le nom du projet, le chef de projet, les actions à réaliser et les points de vigilance.
- Mise en couleur automatique de la colonne « Axe stratégique » selon les quatre axes :
  - Modernisation de l'action publique (bleu clair)
  - Une ville au service de ses usagers (vert clair)
  - Une ville innovante (violet clair)
  - Une infratstructure IT moderne (orange clair)
- Listes déroulantes pour les programmes, les chefs de projet et l'état de chaque étape (`Prévu`, `En cours`, `Terminé`, `Bloqué`).

### Comment générer le classeur

1. Créez un nouveau classeur Excel (de préférence au format `.xlsm`) puis ouvrez l'éditeur VBA (`Alt` + `F11`).
2. Dans l'éditeur, importez le fichier `PortfolioTemplate.bas` (menu **Fichier > Importer un fichier...**).
3. Revenez à Excel, autorisez les macros si nécessaire puis exécutez la macro `ConstruirePortefeuille` (par exemple via `Alt` + `F8`).
4. Le classeur crée automatiquement deux onglets :
   - **Portefeuille** : feuille principale avec la table structurée, les listes déroulantes, le gel du bandeau d'entête et les zones pour les actions / points de vigilance.
   - **Référentiels** : feuille qui centralise toutes les listes (départements, directions, services, axes, programmes, chefs de projet et valeurs de suivi).

### Personnalisation

- Pour ajouter ou modifier des départements/directions/services, mettez à jour la table des colonnes A à C dans l'onglet **Référentiels** puis relancez la macro (ou mettez simplement à jour les listes nommées si vous maîtrisez Excel).
- Ajoutez de nouveaux programmes, axes ou chefs de projet en complétant les listes correspondantes (colonnes E, G et I). Les listes nommées sont recréées à chaque exécution.
- Les colonnes « Actions à réaliser » et « Points de vigilance » acceptent du texte multiligne (retour à la ligne avec `Alt` + `Entrée`).
- Les colonnes de suivi (Non démarré → Report) proposent les valeurs `Prévu`, `En cours`, `Terminé`, `Bloqué`. Utilisez la valeur qui convient pour visualiser facilement l'avancement.

Bonne journée et bonne gestion de portefeuille !
