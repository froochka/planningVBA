# Journal des itérations

Une itération = un objectif, un livrable testable et des décisions prises avec le chef de projet.
Ce fichier sert aussi de point de reprise d'une session à l'autre.

---

## Itération 1 : mise en place du travail sous Git (01 → 02/10/2026)
- **Livré** : dépôt, `outils/VbaSync.bas` (ImporterVBA / ExporterVBA), extraction du code de la maquette dans `src/`.
- **Validé** : l'aller-retour Excel ↔ Git fonctionne. Premier correctif : l'ordre de tabulation de UserForm1.
- **Décisions** : le code de référence est dans `src/` ; la maquette s'appelle `VBA_maquette_SGO.xlsm`.

## Itération 2 : cadrage (02 → 05/10/2026)
- **Livré** : `docs/cadrage.md` (propositions P1 à P12, questions ouvertes).
- **Décisions** :
  - architecture : un `.xlam` pour le code et un `.xlsx` sans macro par offre (la DSI validera le `.xlam`) ;
  - priorité à l'outil acheteur ; l'administration vient ensuite ;
  - une seule fenêtre de saisie ; la page de garde reste une boîte de dialogue séparée.

## Itération 3 : maquettes des écrans v1 → v3 (05 → 06/10/2026)
- **Livré** : `src/Maquette_Ecrans.bas` (écrans construits par code, contrôles MSForms uniquement), captures dans `docs/maquettes/`.
- **Validé** :
  - l'écran s'adapte à la résolution du poste ;
  - navigation chapitres > thèmes (TabStrip) > sous-thèmes (TabStrip boutons), détail en MultiPage ;
  - taille de texte pilotée par le code (base 10 pt), style modernisé, bloc Réponse aéré, bouton « Page de garde ».
- **Décisions** :
  - recherche dans tout le dossier, avec un panneau de résultats sous la barre (pas une nouvelle fenêtre) ;
  - par défaut, les éléments masqués disparaissent et une ligne d'information le signale.

## Analyse de l'existant (06/10/2026)
- **Livré** : `docs/analyse_existant.md`, à partir du classeur d'origine et des modes opératoires utilisateur et admin.
- **Corrections** :
  - opérateur de condition `<>` = « contient », `=` = égalité stricte ;
  - la conformité est **calculée** ;
  - les quatre cas (standard / Sp × identique / différent).
- **Décision** : l'administration sera un **complément séparé `SGO_Admin.xlam`**, avec un socle de code commun ; pas d'accès réservé dans l'outil acheteur. Ordre de développement : socle → acheteur → admin.

## Itération 4 : maquette conforme aux règles métier (en cours, 06/10/2026)
- **Objectif** : présenter au chef de projet un écran fidèle au mode opératoire.
- **Livré** (`src/Maquette_Ecrans.bas` v4, `docs/maquettes/v4_*.png`) :
  - conformité **affichée et calculée**, plus de boutons à cocher ;
  - **différence avec l'offre précédente** (Identique / Différente) pour les questions Sp ;
  - justification selon le cas : ② dérogation ou ④ cas différenciant ;
  - bouton **Non concerné** ;
  - page **Commentaires** : officiel / intra, nature, destinataire, réponse, statut ;
  - deux exemples : macros `MaquetteCasStandard` (cas ②) et `MaquetteCasSpecifique` (cas ④).
  - **page de garde refaite** à partir de l'écran validé avec le chef de projet (`UserForm1`) :
    - N° et libellé de la procédure ;
    - 6 noms de l'équipe projet, dans l'ordre de tabulation validé ;
    - direction achat, standard de direction, standard d'univers ;
    - « Conserver les réponses déjà saisies », Valider / Annuler.
    - Le bouton ADMIN est retiré : l'administration sera un outil séparé.
- **Décision (Q1, lots)** : les lots ne sont **pas** dans la page de garde ni dans la saisie des questions. Dans l'outil d'origine, une macro génère une feuille avec une ligne par lot, à partir du nombre de lots. Ce sera **intégré après la saisie des questions**, dans une itération ultérieure. Les lots sont retirés de la maquette.
- **Q13 tranchée** : pas de fonction relecteur dans l'outil (ES-15).
- **À valider avec le chef de projet** : 27 points (page de garde PG-1 à PG-6, écran de saisie ES-1 à ES-18, transverses TR-1 à TR-3), présentés avec capture, contexte et options dans la page de validation https://claude.ai/artifact/XPFB27aRZgxGY1i91PCVBV. Les décisions saisies dans la page sont enregistrées et relues par Claude.

### Décisions du chef de projet (06/10/2026), relevées dans la page de validation
| Point | Décision | Écart avec la proposition |
|---|---|---|
| PG-1 | Liste des 8 champs complète | |
| PG-2 | **Listes ouvertes** pour direction achat, standard de direction et d'univers, comme UserForm1 | ⚠️ proposition : listes déroulantes |
| PG-3 | Champs obligatoires : direction achat + standards uniquement | |
| PG-4 | **Pas de pré-remplissage** du nom de l'acheteur | ⚠️ proposition : pré-remplir |
| PG-5 | « Conserver les réponses » cochée par défaut ; les réponses dont le standard change passent « À revoir » | |
| PG-6 | Bouton ADMIN retiré (outil d'administration séparé) | |
| ES-1 | Une seule fenêtre | |
| ES-2 | Chapitres en onglets verticaux avec statut et pourcentage | |
| ES-3 | Navigation thèmes / sous-thèmes OK. Note : *indiquer de façon discrète la notion de thème et de sous-thème* | |
| ES-4 | **Éléments masqués visibles, grisés et non modifiables** | ⚠️ proposition : les faire disparaître |
| ES-5 | Recherche sur les identifiants et les libellés | |
| ES-6 | Réponses **pré-remplies avec le standard** au chargement, comme l'outil d'origine | |
| ES-7 | Conformité calculée, seulement affichée | |
| ES-8 | « Différence vs offre précédente » affichée en option discrète pour les questions avec standard | |
| ES-9 | « Identique » par défaut, revue obligatoire | |
| ES-10 | Justification non bloquante (statut « À justifier ») | |
| ES-11 | Bouton « Non concerné », même règle que l'origine | |
| ES-12 | Pas de précisions séparées : zone de réponse sans limite | |
| ES-13 | Enregistrement automatique | |
| ES-14 | **Zone de commentaire simple de 5 000 caractères** (option a : pas de type, nature, destinataire ni statut) | ⚠️ proposition : commentaires structurés |
| ES-15 | Relecteurs (Q13) : **pas de fonction relecteur** dans l'outil | ⚠️ hypothèse : ils commentent dans l'outil |
| ES-16 | **Onglet « Standards » seulement**, onglet « Historique » retiré | ⚠️ proposition : les deux |
| ES-17 | Texte 10 pt + A− / A+ | |
| ES-18 | Couleurs neutres actuelles, pas de charte | |
| TR-1 | Gestion des données en deux temps (conversion automatique, puis outil d'administration) | |
| TR-2 | CCAP dans une version ultérieure | |
| TR-3 | Contact DSI : le développeur. **Le complément `.xlam` sera validé par la DSI** | |

## Itération 5 : maquette v5, décisions du chef de projet appliquées
Modifications dans `src/Maquette_Ecrans.bas` (même mode de test : `MaquetteEcranSaisie`, `MaquettePageGarde`, puis `MaquetteNettoyer`) :
- **PG-2** : direction achat, standard de direction et standard d'univers en **listes ouvertes** ;
- **PG-4** : nom de l'acheteur vide ;
- **ES-3** : intitulés discrets « Thèmes » et « Sous-thèmes » au-dessus des barres de navigation ;
- **ES-4** : les éléments masqués restent visibles, **grisés et non modifiables** (onglet de sous-thème « ⊘ 03.2.3 », question El78a), le lien « Afficher les éléments masqués » est supprimé et le symbole ⊘ est ajouté à la légende ;
- **ES-8** : « Différence avec l'offre précédente (facultatif) » en option discrète pour les questions avec standard ;
- **ES-14** : page **Commentaire** réduite à une zone de texte de 5 000 caractères, avec compteur ;
- **ES-16** : onglet « Historique » retiré, il reste Réponse, Standards et Commentaire ;
- bouton « Rétablir les standards du sous-thème ».

## Itération 6 : la saisie sur les vraies données (15/10/2026)
- **Recentrage décidé avec l'utilisateur** : priorité à la saisie. L'écran **Revue** (les 5 synthèses de l'outil d'origine) et les **exports** (PDF / HTML pour présenter l'offre à la direction, **avec le logo de l'UGAP**) viendront une fois la saisie terminée.
- **Décisions** :
  - « Différence avec l'offre précédente » : **déclarative**, comme l'outil d'origine (pas de comparaison automatique avec l'offre précédente) ;
  - une question fille qui redevient masquée : ses réponses sont **mises en sommeil** (conservées, ignorées, reprises si la condition redevient vraie), avec une confirmation avant de masquer des questions déjà renseignées (cadrage P5) ;
  - filtre de l'écran de saisie : Toutes / Sans réponse / Justification manquante / **Standard modifié** (remplace « À revoir ») / Non conformes au standard ;
  - info-bulles et texte « Dépend de la réponse à El77 » ou « Sans standard pour votre direction/univers » sur les éléments grisés ; mention « Conditionne : … » sur les questions mères.
- **Livré** :
  - **référentiel migré** (`referentiel/R_*.csv`, modèle du cadrage P4) par `outils/migrer_referentiel.py`, avec `docs/rapport_migration.md` (comptages, anomalies) ;
  - **preuve d'équivalence** : 60 711 comparaisons avec les formules de l'outil d'origine, **0 écart** (`outils/moteur.py`) ;
  - **moteur VBA** (`SGO_Moteur.bas`) : standard, réponse pré-remplie, conformité, conditions mère/fille (y compris sur des thèmes et sous-thèmes entiers), masquage, statuts, avancement ;
  - **dossier d'offre** `.xlsx` sans macro (`SGO_Dossier.bas`) : feuilles Offre, Reponses, Archives ; enregistrement à chaque changement de question ;
  - **page de garde** réelle (`frmGarde`) et **écran de saisie** réel (`frmSaisie`) ;
  - **tests dans Excel** (`TesterMoteur`) : rejoue les valeurs attendues et des scénarios de conditions ;
  - corrections de la maquette (libellés du filtre, info-bulles, « Conditionne : »).
- **Validé dans Excel (15/10/2026)** : `TesterMoteur` → plus de 14 000 vérifications, **0 écart**, en 1 seconde. Le moteur VBA donne les mêmes résultats que l'outil d'origine.
- **Premier test de l'écran de saisie** : pas de bug. Retour d'ergonomie : libellés des questions tronqués (la liste manque de largeur, pas de hauteur ; 55 % des libellés dépassent 60 caractères). Corrigé, en gardant les 3 blocs côte à côte (décision ES-2 conservée) :
  - listes des chapitres et des questions refaites en lignes de texte qui passent à la ligne (2 lignes pour les chapitres, 3 pour les questions), avec un **vrai grisé** des éléments sans objet et la ligne choisie surlignée ;
  - la bande réservée aux sous-thèmes est récupérée quand le thème n'en a qu'un ;
  - largeurs rééquilibrées : le détail garde une largeur de lecture, la liste prend le reste.
- **Présentation modernisée** (maquette `docs/maquettes/v7_presentation_proposee.png`, validée par l'utilisateur) : code couleur unique des statuts (vert conforme, rouge à justifier, bleu spécifique, gris à saisir / sans objet), chapitre ouvert sur fond blanc avec mini-barres d'avancement, fil d'Ariane, étiquettes identifiant / mode, standard en « carte de référence », pastille « modifiée par rapport au standard », bandeau de conformité avec icône, titre et explication, zone de justification obligatoire en jaune et orange, confirmation « El78a enregistrée ».
- **À tester** : l'écran de saisie (macro `SGO`), voir « Tester l'itération 6 » dans `README.md`.
- **Découvertes de la migration** (détail dans le rapport) :
  - des conditions masquent des **thèmes et sous-thèmes entiers** (exemple : 03.2.3 « Offre exécutée » dépend de El77) ;
  - les chapitres 08 et 09 n'ont pas de thème : un thème « implicite » est créé ;
  - 8 conditions ont un critère absent des choix de leur question mère (la fille ne peut s'afficher que par une saisie libre) ;
  - 3 conditions visent des questions qui n'existent plus (El323, El323b, El323c) et 1 une mère inconnue (El335b).

## Décisions du 22/10/2026 (pour les itérations suivantes)
- **Dossier d'offre réservé à l'outil** : une feuille d'accueil visible (message « Ce fichier s'ouvre avec l'outil SGO » et résumé de l'offre), données en feuilles très masquées, structure protégée par mot de passe ; lecture robuste avec contrôle à l'ouverture ; sauvegarde automatique (cadrage P1, P4).
- **Export XLSX à plat** en fin de projet, en plus des PDF / HTML ; réimportation seulement si le besoin est confirmé (cadrage P10).
- **Ruban** : onglet « SGO » du `.xlam` (Nouveau dossier, Ouvrir / récents, Saisir, Page de garde, Revue, Exporter, Aide), le dossier visé étant le **classeur actif** ; à faire avec la preuve de concept `.xlam`. D'ici là, la macro `SGO` reste le point d'entrée.
- Avancement des thèmes et sous-thèmes : on garde les pictogrammes et les info-bulles (pas de barres).

## Itération 7 : fiabiliser le dossier (en cours, 22/10/2026)
- **Livré** (`SGO_Dossier.bas`, format de dossier 2) :
  - une seule feuille visible, **Accueil** : résumé de l'offre (n°, libellé, direction, standards, avancement, dernière modification et auteur) et message « Ce fichier s'ouvre avec l'outil SGO » ;
  - feuilles Offre, Reponses, Archives **très masquées**, structure du classeur **protégée** par mot de passe, marqueur interne `SGO_Dossier` ;
  - **lecture robuste** : colonnes retrouvées par leur en-tête, colonnes en plus ignorées, colonnes manquantes recréées, doublons signalés ; **rapport de contrôle** affiché à l'ouverture si besoin ;
  - **copie de sauvegarde** à chaque ouverture, dans le sous-dossier « Sauvegardes SGO » (5 dernières) ;
  - les dossiers créés à l'itération 6 sont **convertis automatiquement** à leur première ouverture.
- **Livré pour le CDP** : `docs/anomalies_referentiel.xlsx` (100 anomalies à trancher, 267 corrections automatiques), procédure d'intégration dans `docs/anomalies_referentiel.md`.
- **Décision** : les numéros de cas ①②③④ sont conservés à l'écran.
- **Version de test pour le CDP** (0.7) : macro `PreparerVersionTest` (page « Démarrer » à 3 boutons, feuille « Remarques », feuilles techniques masquées) et fiche `docs/fiche_test_CDP.pdf`.
- **Listes de choix** : listes nommées `ListeElxxx` en priorité, comme l'outil d'origine ; référentiel version 2 ; jusqu'à 12 choix affichés en entier.

## Retours du CDP sur la version de test 0.7 (lignes 2 à 30 du fichier « remarques CDP.xlsx », vus le 09/11/2026)
- **Livré** (version de test 0.8) :
  - **vocabulaire** : « DCO » au lieu de « dossier » dans tous les textes visibles (règle pour les futurs écrans) ; « puis saisie des réponses » ; sous-dossier « Sauvegardes DCO » ; nom proposé `DCO_AO_<n° de procédure>.xlsx` ;
  - **filtre** : Toutes les questions / En attente de réponse / Dérogation à justifier / Dérogation au standard ; « Standard modifié » et la flèche ↻ supprimés (aussi dans « Question suivante à traiter ») ;
  - **légende** en deux parties : questions (conforme, dérogation à justifier, spécifique offre, en attente de réponse, non concerné) et rubriques (complété, en cours, à compléter) ;
  - **« Non concerné »** remplace « sans objet » partout, avec deux pictos : ⊘ question grisée, – réponse « Non concerné » de l'acheteur ;
  - **libellés** : « Dérogation au standard », « Question précédente / suivante / suivante à traiter », « Comparaison avec l'offre précédente » ; mentions sur l'offre précédente retirées ;
  - **thème choisi grisé**, comme le sous-thème ;
  - **règle** : justification obligatoire uniquement pour une dérogation au standard (cas ②) ; le cas ④ n'en demande plus ;
  - **écran non bloquant** : Excel reste accessible pendant la saisie (un seul écran à la fois) ; plein écran par défaut, bouton « Réduire » (petite fenêtre en bas à droite d'Excel) ; A+ / A- sans écran blanc.
- **Retours de l'utilisateur (12/11/2026)** : justification de la dérogation placée au-dessus de la comparaison avec l'offre précédente ; « Différente » affiche « Justifiez le cas différenciant dans l'onglet Commentaire » (orange tant que le commentaire est vide, sans blocage) ; **poignées** pour régler la largeur des zones (glisser, double-clic pour revenir aux largeurs par défaut, largeurs mémorisées) ; bouton « Réduire » avec texte ; correction : l'écran de saisie s'affiche au premier plan.
- **Réponse du CDP (12/11/2026) sur la comparaison avec l'offre précédente** : questions spécifiques, Identique (par défaut) / Différente ; questions avec standard, Non concerné (par défaut) / Identique / Différente, que la réponse soit conforme ou en dérogation ; mention « (justifier la différence dans l'onglet Commentaire) » à côté de « Différente » ; rappel orange si le commentaire est vide. Fait.
- **Correction (12/11/2026)** : l'écran de saisie disparaissait après une modification suivie d'un changement de chapitre (le DCO était réaffiché puis remasqué à chaque enregistrement). Le DCO n'est plus masqué : il reste ouvert derrière l'écran, et sa fermeture est refusée pendant la saisie. Idée de l'utilisateur : l'écran passe **automatiquement en mode réduit** quand une autre fenêtre Excel est activée (module `cAppSGO`).
- **En attente du CDP** : absence de copie de sauvegarde sur le Bureau (message vu ?).
- **Lignes 31 et suivantes** : à voir plus tard (`docs/points_en_attente.md`).

## Remarques du CDP sur la version 0.7 (« REMARQUES_TEST_DCO.pdf », 16/11/2026)
- **Corrigé** :
  - **bug** : un standard se terminant par un espace (44 cas, El7, El94…) rendait « non conforme » une réponse choisie dans la liste. La comparaison réponse / standard ignore désormais les espaces en début et en fin (moteurs VBA et Python, écart volontaire avec l'outil d'origine) ;
  - **bug** : la règle de masquage par le standard visait tout standard contenant « non applicable ». Elle masquait donc El445 (« Non, ce chapitre est non applicable »), et avec elle tout le chapitre 05 Garantie pour DAI / Matériel et Prestations. Seul « Standard non applicable pour cette offre… » masque désormais une question (valeurs attendues des tests recalculées : 7 changements) ;
  - **bug d'affichage** : barre de défilement de l'onglet Réponse absente tant qu'on ne changeait pas d'onglet ; libellé de la question limité à 6 lignes ;
  - « Rétablir le standard » ; « Non concerné pour votre direction/univers… l'onglet Réponse n'est pas modifiable » ; mention sur la page de garde (ne pas enregistrer le DCO sur le Bureau) ; **marque-page** : le DCO se rouvre sur la dernière question consultée.
- **Aussi fait le 16/11** : n° 14a (liste des choix « maison », choix longs sur plusieurs lignes), n° 12 (bouton « Agrandir » pour la réponse texte et la justification), n° 16 (El222 et 9 autres questions : référentiel version 3), avertissement si le DCO a été rempli avec un référentiel plus récent que celui de l'outil.
- **Restent** (voir `docs/points_en_attente.md`) : n° 4, 10, 14b, 15.
- **17/11/2026** : le bloc « Justification de la dérogation » n'apparaît plus qu'en cas de dérogation au standard, ou si un texte a déjà été saisi (mention « plus nécessaire : la réponse est conforme ») ; il apparaît et disparaît sur place pendant la saisie. Proposition faite plus tôt à l'utilisateur, restée sans réponse et oubliée : désormais, ce type de proposition est noté dans `docs/points_en_attente.md`.

## Corrections du CDP du 02/12/2026 (« DCO-Corrections_02122026.xlsx », 80 lignes)
- **Référentiel version 4**, généré depuis le classeur d'origine mis à jour par le CDP : 48 questions et 4 standards modifiés ; équivalence avec les formules d'origine : 60 711 comparaisons, 0 écart.
- **Script de migration corrigé** : il lit maintenant les deux formes récentes de listes déroulantes d'Excel (liste avec guillemets, El132 ; liste vers une autre feuille, El73 qui gagne « Autres »), et repère le bloc des directions par son titre (Non_standardisé était perdu après l'insertion d'une ligne).
- Lignes du fichier « ADMIN » (mise en forme, colonne H) : sans effet sur SGO ; lignes hors outil (mot de passe, autres onglets) : non reprises.

## Remarques du CDP sur la version 0.9 (« REMARQUES_TEST_DCO_V9.docx », 07/12/2026)
- **Fait (programme)** :
  - n° 1 : « Cette réponse se renseigne dans l'annexe… » ;
  - n° 3 : « DCO » au lieu de « SGO » dans tous les textes visibles (titres des fenêtres, messages, page d'accueil du DCO) ; règle ajoutée à `CLAUDE.md` ;
  - n° 4 et 7 : une réponse « Non concerné » de l'acheteur donne toujours le statut « Non concerné » (icône « – »), sans justification, que la question ait un standard ou soit spécifique (écart volontaire avec l'outil d'origine, moteurs VBA et Python) ;
  - n° 5 : El161c, standards lus en pourcentage (60 % et non 0.6) ; saisie libre limitée à un pourcentage entre 0 et 100 % ; deux pourcentages se comparent en nombres (160 % n'est plus conforme à 60 %) ;
  - n° 10, 11, 15 : listes à choix multiple reprises de la liste nommée lue par la fenêtre « Multilist » de l'outil d'origine (El224a, El224c, El316a, El506a, El510a) ;
  - n° 16 : mode « Liste de choix ou texte » (El161c, El325) : choix visibles (liste « maison ») + champ « Autre valeur ».
- **Référentiel version 5** (classeur du 02/12 ; 60 711 comparaisons, 0 écart).
- **Contrôle de cohérence standards / choix** sur toutes les questions à liste : 25 cas sans choix conforme (A) et 13 cas de standard non coché (B), à corriger par le CDP dans sa matrice (décision du 07/12/2026).
- **En attente du classeur corrigé du CDP** : n° 2, 6, 8, 9, 13, 14, 17 (le n° 12 est réglé par le référentiel version 4).

## Bouton « Concerné » (demande du CDP du 11/12/2026, fait le 23/12/2026)
- Besoin : certains acheteurs ne peuvent pas répondre à une question masquée par les règles alors qu'elle les concerne ; le CDP pourra ensuite corriger le paramétrage.
- Version simple retenue : sur une question masquée par la matrice ou par ses conditions, « Non concerné » devient « Concerné ». La question devient visible, **spécifique à l'offre** (sans comparaison au standard ni justification), vide tant que l'acheteur n'a pas répondu ; ses questions filles en tiennent compte. « Non concerné » la remet masquée. Pas de forçage pour une question dont la rubrique est non concernée.
- Moteurs VBA et Python (copies conformes), colonne `concerne_force` du DCO, encadré « Question rendue concernée par vous », info-bulles du bouton (celle de « Non concerné » ne cite plus l'outil d'origine), tests unitaires VBA. Référentiel inchangé (version 5), équivalence : 0 écart.

## Écran « Détail des lots » : analyse et maquette (28/12/2026)
- **Analyse** de l'onglet « 10-Détail_Lots » de l'outil d'origine et de la macro `MettreAJourAllotissement` : une ligne par lot, environ 77 colonnes ; 27 questions de l'Élaboration recopiées dans chaque lot (ligne technique 5), 30 questions « Annexe 10 - Détail lots » qui renvoient au détail par lot (rattachement aux colonnes souvent flou), une trentaine de colonnes propres au lot.
- **Principe retenu** : la réponse générale reste dans l'Élaboration ; l'écran ne sert qu'à ce qui varie d'un lot à l'autre. Réponse générale recopiée et modifiable par lot (« Différent pour ce lot », lien vivant) ; un champ par lot pour chaque question de renvoi ; champs propres au lot ; champs affichés selon les réponses (exemple : « Nombre de titulaires » seulement pour un lot en multi attribution).
- **Maquette** `frmLots` (données d'exemple, non reliée au DCO) : liste des lots à gauche (écarts avec l'Élaboration), thèmes en onglets, détail du lot, vue tableau (tous les lots côte à côte), ajout et retrait de lots. Macro `MaquetteDetailLots`.
- **Maquette, version 2 (grands nombres de lots)** : saisie uniquement par l'écran (pas de feuille modifiable : contrôles et lien avec l'Élaboration garantis) ; liste des lots dans une ListBox avec recherche, filtre « différents de l'Élaboration » et sélection multiple (Ctrl / Maj + clic, ou plage « 1-50, 75 ») ; **saisie groupée** sur les lots sélectionnés ; vue tableau avec une ligne par lot ; bouton « Simuler 300 lots » qui affiche les temps. Export / import Excel contrôlé à prévoir plus tard pour la saisie en masse. En saisie groupée, un champ dont les lots sélectionnés n'ont pas tous la même valeur est vide, avec la mention « Plusieurs valeurs : … (n lots) » ; la case « Différent pour ce lot » est à moitié cochée quand seule une partie des lots est différenciée (un clic la coche pour tous) ; rien ne change tant qu'on ne saisit pas.

## Prochaines itérations (indicatif)
| N° | Contenu |
|---|---|
| 7 | **Fiabiliser le dossier** : feuille d'accueil, feuilles très masquées, protection, lecture robuste et contrôle à l'ouverture, sauvegarde automatique. Retours sur la saisie réelle. **Anomalies du référentiel** soumises au CDP (`docs/anomalies_referentiel.xlsx`), décisions intégrées par `referentiel/corrections.csv` |
| 8 | **Preuve de concept `.xlam`** : code et référentiel dans `SGO.xlam`, **onglet SGO du ruban** (dossier = classeur actif, dossiers récents) ; adapter VbaSync ; test d'installation sur un poste de la DSI |
| 9 | Écran **Revue** (les 5 synthèses), puis **exports** PDF / HTML avec le logo de l'UGAP |
| 10 | **Outil d'administration `SGO_Admin.xlam`, v1** (pour le CDP) : questions (libellé, mode, liste de choix, ordre, désactivation), chapitres / thèmes / sous-thèmes, éditeur de conditions avec contrôles (boucles, mères inconnues, critères impossibles), grille des standards, directions et univers, **publication** d'une version numérotée du référentiel (cadrage P2, P11) |
| 11 | **Mise à jour du référentiel dans les dossiers existants** (cadrage P3 : rapport des changements, réponses conservées, « À revoir ») ; commentaires officiels / intra si besoin |
| 12+ | **Lots** (feuille Détail des lots générée à partir du nombre de lots), annexes, **export XLSX à plat**, administration v2 si besoin |
