# Consignes pour Claude

Projet : classeur Excel `VBA_maquette_SGO.xlsm` (à la racine) avec macros VBA, versionné sur Git. Utilisateur francophone : répondre en français.

- Le code VBA de référence est dans `src/` (UTF-8, sans en-têtes `Attribute VB_...`, un fichier par module). On modifie le code **uniquement là**.
- Ne pas modifier le `.xlsm` pour changer du code : l'utilisateur réimporte `src/` avec la macro `ImporterVBA` (`outils/VbaSync.bas`).
- Quand l'utilisateur ajoute ou met à jour un `.xlsm` et que `src/` n'est pas à jour, réextraire avec :
  `pip install oletools && python outils/extraire_vba.py <classeur>.xlsm`
  puis vérifier le diff avant de commiter.
- Modifier des feuilles, formules ou mises en forme (openpyxl avec `keep_vba=True`) seulement sur demande explicite, en prévenant des risques (graphiques, contrôles ActiveX…).
- Pour ajouter un module, créer le fichier `.bas` ou `.cls` dans `src/`. Pour un nouveau UserForm, l'utilisateur doit d'abord le créer dans Excel.
- `outils/VbaSync.bas` est importé tel quel par Excel (lu en ANSI) : n'y mettre que des caractères ASCII.
- Règles métier de l'outil d'origine (standards, conformité, 4 cas, conditions `<>` = contient / `=` = égal) : voir `docs/analyse_existant.md`. Cadrage et décisions : `docs/cadrage.md`.
- Ne jamais commiter le classeur d'origine `02_PhaseElaborationOffre_*.xlsm` tel quel : il contient un identifiant de connexion (feuille 10-Entreprises Sourcées).
- Référentiel : `referentiel/*.csv` est **généré** par `python outils/migrer_referentiel.py <classeur d'origine>.xlsm` (ne pas l'éditer à la main) ; le script écrit aussi `docs/rapport_migration.md` et vérifie l'équivalence avec les formules d'origine (0 écart attendu).
- Moteur de règles : `src/SGO_Moteur.bas` et `outils/moteur.py` sont des copies conformes ; toute règle modifiée l'est dans les deux.
- Écrans réels (`frmGarde`, `frmSaisie`) : formulaires vides construits par code ; l'utilisateur les crée avec la macro `CreerFormulairesSGO`. Dans un événement, ne jamais supprimer le contrôle qui le déclenche (risque de plantage d'Excel) : mettre à jour sur place ou rouvrir la fenêtre.
- Vérifier le VBA avant de commiter (pas de compilation possible ici) : blocs, déclarations, identifiants, caractères cp1252.
- Nouveau classeur d'origine fourni : relancer `migrer_referentiel.py` puis `lister_anomalies.py` (procédure : `docs/anomalies_referentiel.md`) ; vérifier dans le rapport les changements par rapport à la version précédente.
- Points en attente : lire `docs/points_en_attente.md` au début de chaque itération ; quand un sujet listé est abordé, faire la modification et la cocher. Toute proposition restée sans réponse de l'utilisateur (« Je le fais ? » suivi d'un autre sujet) y est notée aussitôt.
- Vocabulaire des écrans (décision du 10/11/2026) : dire « DCO » et non « dossier » dans tous les textes visibles (messages, page d'accueil, page de garde, futurs écrans). Décision du 07/12/2026 : de même, l'outil s'appelle « DCO » et non « SGO » dans tous les textes visibles (titres des fenêtres, messages). Les noms techniques du code ne changent pas.
