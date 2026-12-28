# Points en attente (à traiter quand le sujet sera abordé)

Mémo des modifications décidées ou repérées, mais **volontairement non faites**.
À relire au début de chaque itération : quand un sujet ci-dessous est abordé,
faire la modification, puis la cocher ici (date + commit).

## Référentiel : résidus repérés en vérifiant les corrections du CDP (02/11/2026)

Contexte : la liste des corrections du CDP (DCO des 15/04/26, 17/04/26 et 07/07/26)
a été vérifiée contre la base convertie (référentiel version 2, DCO du 07/07/26).
Bilan : toutes les corrections vérifiables y sont déjà. Les points suivants restent.

**Où les traiter** : par `referentiel/corrections.csv` (pas dans les CSV générés),
au moment où les décisions du CDP sur `docs/anomalies_referentiel.xlsx` seront intégrées,
ou dans l'outil d'administration (SGO_Admin) s'il existe d'ici là.
Les ajouter d'abord à `docs/anomalies_referentiel.xlsx` pour validation par le CDP.

- [ ] Faute « outer » (pour « outre ») : 1 occurrence restante, hors de El317a.
- [ ] Faute « applicabe » (pour « applicable ») : 1 occurrence restante, hors du libellé de El392.
- [ ] El151 : standard de l'univers Services_aux_batiments (« Oui, Facturation dépendante d'un échéancier ») absent des choix de la question.
- [ ] El313b : standards d'univers avec « relivraisons » au pluriel et « ; » final, alors que les choix sont au singulier.
- [ ] El507 : standard « Renseigner valeur! » pour Services_aux_batiments (valeur de remplissage à remplacer).
- [ ] El392 : question en mode Texte mais avec des choix « Oui | acompte… » (mode ou choix à revoir).
- [ ] El325 : ni liste déroulante ni liste nommée dans le classeur d'origine (source de ses choix à confirmer).

Non vérifiables sans l'ancienne version du DCO (à revoir si le CDP la fournit) :
standards PII / Logiciels de El111, El112b, El116 ; standards Santé de El150, El151 ;
lien de la cartographie 2026 (El1b, aucun lien stocké dans la base).

Hors périmètre (feuilles non reprises dans SGO) : 10-Entreprises sourcées, 10-Criticité, 10-Planning.

> Sécurité : ne jamais recopier ici, ni ailleurs dans le dépôt, le mot de passe de la feuille
> « 10-Entreprises sourcées » présent dans la liste du CDP.

## Retours du CDP (fichier « remarques CDP.xlsx », 10/11/2026)

- [x] Lignes 31 et 32 du fichier : « Rétablir le standard » (fait le 16/11/2026) et justification remontée (fait le 12/11/2026). Les lignes suivantes ont été reprises dans « REMARQUES_TEST_DCO.pdf » (16/11/2026).
- [ ] Onglet « Standards » de l'écran de saisie : à garder pendant le développement, **à retirer en production**.
- [x] Zone « Comparaison avec l'offre précédente » : tranchée par le CDP le 12/11/2026 (questions spécifiques : Identique par défaut / Différente ; questions avec standard : Non concerné par défaut / Identique / Différente ; mention « (justifier la différence dans l'onglet Commentaire) » à côté de « Différente » ; rappel si le commentaire est vide).
- [x] Pas de copie de sauvegarde quand le DCO est sur le Bureau : réglé avec le CDP (28/12/2026) : il a vu le message ; l'utilisateur lui a expliqué que sur OneDrive, SharePoint et autres dossiers synchronisés, la copie de sauvegarde n'a pas lieu d'être.

## Remarques du CDP « REMARQUES_TEST_DCO.pdf » (16/11/2026, testé sur la version 0.7)

- [x] 1, 2, 3, 5, 6, 11, 13 : faits le 16/11/2026 (7, 8, 9 déjà réglés en 0.8).
- [x] 4 : « Rétablir les standards du sous-thème » supprimé (décision du CDP, 25/11/2026).
- [ ] 10 : liens vers les autres onglets (cartographie ORECA, annexes) : à cadrer avec les annexes.
- [x] 12 : bouton « Agrandir » sous la réponse texte et la justification (16/11/2026).
- [x] 14a : liste des choix « maison », les choix longs passent à la ligne (16/11/2026).
- [x] 14b : « Autres » ajouté aux choix de El73 (02/12/2026 : liste déroulante du classeur du CDP, lue correctement ; référentiel version 4).
- [x] 15 : « Valider et suivante » supprimé ; Question précédente / suivante / suivante à traiter / Non concerné sous la réponse (décision du CDP, 25/11/2026).
- [x] 16 : El222 corrigé (deux listes déroulantes se chevauchaient dans l'outil d'origine ; la plus précise est retenue) ; 9 autres questions corrigées au passage. Référentiel version 3 (16/11/2026).

## Passage en production (.xlam) : à prévoir (16/11/2026)

- [ ] Itération 8 : **lanceur avec copie locale**. Un petit complément installé une fois par poste copie au démarrage la dernière version de `SGO.xlam` depuis le partage vers le profil de l'utilisateur, puis l'ouvre. Le fichier du partage n'est donc jamais verrouillé et l'administrateur peut le remplacer à tout moment. À inclure dans le test d'installation avec la DSI.
- [ ] Itération 8 : message « DCO plus récent que l'outil » : remplacer la mention « macro ImporterReferentiel » (développement) par « Votre outil SGO n'est pas à jour : contactez … ».
- [ ] Itération 10 : **référentiel séparé du code**. Fichier de données publié par le CDP sur le partage, lu au démarrage puis refermé, pour corriger une question ou un standard sans republier le complément.
- [ ] Itération 11 : rapport des changements de référentiel à l'ouverture d'un DCO, avec les questions concernées marquées « À revoir » (cadrage P3).

## Remarques du CDP du 25/11/2026 (« REMARQUES_TEST_DCO_du_25_nov.docx »)

- [x] Page Démarrer : texte sur l'emplacement du DCO (hors Bureau connecté à OneDrive).
- [x] Boutons sous la réponse, « Valider et suivante » et « Rétablir les standards du sous-thème » supprimés.
- [x] Légende « non concerné (réponse) » : remplacée par la décision du 07/12/2026 (remarques V9, points 4 et 7) : on garde l'icône « – » pour le Non concerné de l'acheteur.
- [ ] Atelier : questions avec un lien vers un autre onglet Excel (cartographie ORECA, annexes).
- [x] El73 : « Autres » présent (02/12/2026, référentiel version 4).
- [ ] Chapitre 05 Garantie (El445) : la matrice dit « Non, ce chapitre est non applicable » pour **tous** les univers DAI ; en 0.9 le chapitre est fermé par défaut et s'ouvre si l'acheteur répond « Oui » à El445. Question au CDP : est-ce le comportement voulu, ou faut-il corriger la matrice (El445 = « Oui » par défaut pour DAI / Matériel et Prestations) ? **Avis de l'utilisateur (28/12/2026) : comportement normal, à reconfirmer avec le CDP.**
- [ ] Bloc « Justification » : quand le texte est effacé après retour au standard, il reste visible jusqu'à l'action suivante (choix de l'utilisateur, 25/11/2026). Option possible si le CDP le demande : le masquer dès qu'on quitte la zone.
- [ ] PreparerVersionTest : comparer la version du référentiel du classeur (R_Version) à celle de `referentiel\R_Version.csv` et refuser de générer la copie si elles diffèrent (copie CDP du 25/11 générée avec le référentiel version 1).

## Corrections du CDP du 02/12/2026 (« DCO-Corrections_02122026.xlsx », classeur d'origine du 02/12)

- [x] Référentiel version 4 généré depuis le classeur du 02/12 (60 711 comparaisons, 0 écart) : 48 questions et 4 standards modifiés (coquilles, listes de choix El132, El220, El84b, El84c, El327…, El263 Non_standardisé, El510c en texte libre).
- [x] Script de migration : lecture des listes déroulantes enregistrées par les versions récentes d'Excel (liste avec guillemets : El132 ; liste renvoyant à une autre feuille : El73), et des directions repérées par leur titre « Direction Achats » (une ligne avait été insérée au-dessus).
- [ ] Réserves envoyées au CDP dans « DCO-Corrections_02122026_retour FL.xlsx » (02/12/2026), en attente de réponse. Standards qui ne correspondent à aucun choix (réponse jamais conforme) : El103 Mobilier_scolaire (« Indeminité ») ; El311 BureauWEB ; El82 VL, BureauWEB, GAUSS ; El181b Logiciels (« à distance ») ; El493, El494 et El152b Services_aux_batiments (« Terme échu » et « mensuelle » inversés ?) ; El343 Offres_Financieres et Laboratoire. Coquilles restantes : El125 « dématerialisation », El181b « bénéficiare », El339c « Non absence ». Question : garder « Non concerné pour l'offre » dans les listes d'El370, El152, El152b, El327 ?
- [ ] Version de test 0.10 : à faire **après le point avec le CDP du lundi 07/12/2026** (validation des réserves du retour FL). Si le CDP corrige son classeur, refaire d'abord la migration (référentiel version 5), puis passer VERSION_TEST à « 0.10 ».
- [ ] Information au CDP (rien à corriger côté SGO) : la liste nommée `ListeEl132` du classeur d'origine pointe encore sur les choix d'El327 ; SGO utilise la liste déroulante de la cellule, qui est juste.

## Remarques du CDP sur la version 0.9 (« REMARQUES_TEST_DCO_V9.docx », 07/12/2026)

Points listés au fur et à mesure de leur examen avec l'utilisateur.

- [x] 1 (programme, fait le 07/12/2026) : questions renseignées dans une annexe : « Cette question se renseigne dans l'annexe… » devient « Cette réponse se renseigne dans l'annexe… » (`src/frmSaisie.frm`, un seul texte pour toutes ces questions).
- [ ] 2 (classeur du CDP) : El71, « AC-Bons de commande » en double. Origine : cellule K93 de « 120-REF Listes » (liste nommée ListeEl71 = K93:K95) ; la colonne H indique « AC-Marchés subséquents » à cette place. Conséquence : le choix « AC-Marchés subséquents » seul n'existe pas, et les questions El78c, El78e, El78h, El78i, El78j (condition « contient Marchés subséquents ») ne s'affichent que pour le choix mixte. À corriger par le CDP en K93, puis nouvelle migration.
- [x] 3 (programme, fait le 07/12/2026) : page d'accueil du DCO, « SGO » devient « DCO » : « Élaboration de l'offre · outil DCO », « Ce fichier s'ouvre avec l'outil DCO. », « Dans l'outil DCO : … » (`src/SGO_Dossier.bas`, cellules B3, B11, B12) ; idem dans le message « Ce classeur n'est pas un DCO créé avec l'outil SGO ». Décision du 07/12/2026 : « SGO » devient « DCO » **dans tous les textes visibles** (titres des fenêtres, messages, pages) ; les noms techniques du code ne changent pas.
- [x] 4 et 7 (programme, moteur VBA et Python, fait le 07/12/2026) : réponse « Non concerné » de l'acheteur (bouton « Non concerné »). Attendu : statut « Non concerné », icône « – » dans la liste des questions de gauche (légende « non concerné (réponse) »), sans dérogation ni justification obligatoire, **que la question ait un standard (point 4, El82) ou non (point 7, El490, spécifique)**. Aujourd'hui : question avec standard → « Dérogation au standard » et « ! » (règle de l'outil d'origine : réponse « Non concerné » ≠ standard = non conforme) ; question spécifique → « Spécifique offre » et « ◆ » (le cas « Sp » est traité avant le cas « Non concerné » dans `Conformite` / `conformite`). Écart volontaire avec l'outil d'origine, à documenter ; valeurs attendues des tests à recalculer. Décision du 07/12/2026 : règle unique, toute réponse commençant par « Non concerné » (bouton, choix d'une liste ou standard pré-rempli) donne le statut « Non concerné » et l'icône « – », sans aucune justification ; le masquage par la matrice (⊘, non modifiable) ne change pas.
- [x] 5 (script de migration et programme, fait le 07/12/2026 ; référentiel version 5) : El161c, standards au format pourcentage lus comme nombres (0.3 / 0.6 / 0.7 au lieu de 30 % / 60 % / 70 %). Corriger `migrer_referentiel.py` pour appliquer le format % de la cellule de 140-Standards (seule question concernée), puis nouvelle migration. Comportement d'origine confirmé et repris par SGO : liste « 30%,60%,70% » avec saisie libre possible (ex. 33%). Décision du 07/12/2026 (la comparaison « contient » jugeait 160% conforme à 60%) : pour une question dont tous les choix sont des pourcentages (El161c), la saisie libre n'accepte qu'un **pourcentage entre 0 et 100 %** (« 33 », « 33% », « 33,5 % » ; enregistré sous la forme « 33% ») ; une autre saisie est refusée avec un message ; la conformité compare les **nombres** (33 % = 33 %), et non plus le texte. À faire dans `frmSaisie` (contrôle de saisie) et dans le moteur VBA et Python (comparaison).
- [ ] 6, 12, 17 (classeur du CDP) : standard non coché à l'écran (El199b, El164a…) : le texte du standard n'est égal à aucun choix, mais un choix le contient. **Décision du 07/12/2026 : pas de changement de programme ; le CDP recopie dans la matrice le texte exact du choix** pour les 13 cas de la catégorie B du fichier « Coherence_standards_choix.xlsx », et corrige les 25 cas de la catégorie A (aucun choix conforme). Règle commune : standard = texte exact d'un choix. Après la migration du classeur corrigé, relancer le contrôle de cohérence (0 cas A et B attendu). Le n° 12 (El311) est déjà réglé par le référentiel version 4. El316 sera passé en spécifique (n° 14).
- [ ] Contrôle de cohérence standards / choix : le script n'existe que dans l'espace de travail temporaire de Claude ; proposition (07/12/2026) de le verser dans `outils/` pour pouvoir le relancer (aussi depuis le poste de l'utilisateur, `py`).
- [ ] 8, 9 (classeur du CDP) : coquilles El266 « logiciesl » (choix et standards de 6 univers) et El308 « intermédiationsur ». Pas de correction côté SGO : les CSV du référentiel sont générés (pas d'édition à la main) et le mécanisme `referentiel/corrections.csv` n'existe pas encore. Reprises à la prochaine migration, une fois corrigées par le CDP.
- [x] 10, 11, 15 (script de migration, erreur de Claude ; corrigé le 07/12/2026, référentiel version 5) : listes à choix multiple fausses (El224a, El224c, El506a, et aussi El316a, El510a). L'outil d'origine (fenêtre « Multilist ») lit la liste nommée `ListeElxxx` ; `migrer_referentiel.py` prend d'abord la liste déroulante de la cellule, qui pour ces 5 cellules est une liste parasite (« Oui,Non » ou « Oui, les modalités… »). Correction : pour le mode « Liste choix multiple », lire d'abord la liste nommée, puis nouvelle migration. Rien à faire côté CDP.
- [ ] 14 (classeur du CDP) : El316 (« Quelles sont les modalités de variation des prix ? ») passe en spécifique dans la matrice (orientation du CDP, 07/12/2026), au lieu du standard Établissement « Révisable », qui ne correspond à aucun choix exact (3 choix « Prix révisables… » le contiennent). Conséquence acceptée : « Prix fermes » ne sera plus signalé comme dérogation. Reprise à la prochaine migration.
- [x] 16 (programme, fait le 07/12/2026) : mode « Liste de choix ou texte » (El161c, El325) : remplacer la liste déroulante par la liste « maison » (choix visibles, ronds à cocher, comme les listes à choix unique) + un champ « Autre valeur » en dessous pour la saisie libre. Cocher un choix vide le champ ; saisir dans le champ décoche les choix ; une réponse égale à un choix s'affiche cochée, sinon dans le champ. Pour El161c, le champ applique le contrôle du point 5 (pourcentage entre 0 et 100 %).
- [ ] 13 (classeur du CDP) : El314, retirer de la liste les choix « Non concerné pour la direction/univers » et « Non concerné pour l'offre » (la colonne H n'indique que « Sur devis ; Inclus dans les prix »). Facultatif : 17 autres listes contiennent « Non concerné pour l'offre » (onglet « Autres points » du fichier de cohérence), doublon du bouton « Non concerné ».

## Demande du CDP du 11/12/2026 (pense-bête, à discuter à la prochaine session)

- [x] Bouton « Concerné » (fait le 23/12/2026, version simple validée par l'utilisateur) : sur une question masquée par la matrice ou par ses propres conditions, le bouton « Non concerné » devient « Concerné » ; la question redevient visible et modifiable, toujours **spécifique à l'offre** (pas de comparaison au standard, pas de justification), vide tant que l'acheteur n'a pas répondu ; ses questions filles en tiennent compte. « Non concerné » la remet masquée (réponse conservée). Pas de forçage quand c'est la rubrique qui est non concernée. Enregistré dans la colonne `concerne_force` du DCO (anciens DCO : colonne ajoutée sans message).
- [ ] Bouton « Concerné », suite possible (non demandée) : remontée au CDP de la liste des questions rendues concernées (écran Revue ou exports, itération 9), pour corriger le paramétrage dans l'administration. L'information est déjà enregistrée dans le DCO.

## Nouvel écran « Détail des lots » (analyse du 28/12/2026)

- [x] Maquette `frmLots` (28/12/2026) : données d'exemple (3 lots), non reliée au DCO ni au moteur. Lancement : `CreerFormulairesSGO` (crée le formulaire vide), `ImporterVBA`, puis macro `MaquetteDetailLots`. À faire valider par le CDP.
- [ ] Après validation de la maquette : rattachement définitif des 30 questions « renvoi » aux champs (par défaut, un champ par question), place des « marchés précédents » (colonnes A à I), conformité par lot (non prévue en première version), lien avec le CCAP (onglet 200).
- [ ] Proposition (28/12/2026) : gestion des lots complète, au lieu de « Retirer le dernier lot » : retirer les lots sélectionnés (avec renumérotation, après confirmation), insérer un lot, dupliquer un lot (avec ses réponses) ; nombre de lots tenu égal à la réponse El88b.
- [ ] Proposition (28/12/2026) : lien avec l'écran de saisie : bouton « Renseigner par lot » sur les 30 questions « Annexe 10 - Détail lots » (ouvre l'écran sur le bon thème) et bouton général « Détail des lots » ; réponses générales lues en direct dans le DCO ; masquage repris du moteur ; retour dans l'Élaboration (« différent pour 2 lots », « renseigné pour 3 lots sur 5 ») ; nouvelle feuille « Lots » dans le DCO.
- [ ] Questions à poser au CDP pour valider la maquette (liste du 28/12/2026, voir la réponse de Claude) : principe général, champs retenus, questions de renvoi, marchés précédents, calculs, conformité par lot, règles d'affichage, gestion et numérotation des lots, volumes, exports et CCAP, saisie en masse.

- [ ] Proposition restée sans réponse : enregistrer l'analyse de l'onglet « 10-Détail_Lots » et de la macro `MettreAJourAllotissement` dans `docs/analyse_detail_lots.md`.
- [ ] Proposition restée sans réponse : tableau Excel de rapprochement à valider avec le CDP (une ligne par colonne de l'onglet : en-tête, question recopiée de la ligne 5, question « renvoi vers l'annexe » qui s'y rattache).
