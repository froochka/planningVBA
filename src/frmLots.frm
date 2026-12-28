Option Explicit

' =============================================================================
' Maquette de l'écran « Détail des lots » (28/12/2026), à valider avec le CDP.
' Formulaire vide dans le classeur (macro CreerFormulairesSGO) : tout est construit
' par ce code. Lancement : macro MaquetteDetailLots (module Maquette_Lots).
' Données d'exemple : rien n'est lu ni enregistré dans un DCO.
'
' Principe : la réponse générale reste dans l'Élaboration ; cet écran ne sert
' qu'à ce qui varie d'un lot à l'autre. Trois sortes de champs :
'   R : réponse générale d'une question de l'Élaboration, recopiée dans chaque
'       lot et modifiable pour un lot (« Différent pour ce lot ») ;
'   V : question de l'Élaboration qui renvoie au détail par lot (« préciser par
'       lot ») : un champ par lot ;
'   L : champ propre au lot (objet, montants...) ; C : calcul ; M : remarque.
'
' Grands nombres de lots (version 2 de la maquette) : liste des lots dans une
' ListBox (recherche, filtre, sélection multiple, plage « 1-50 »), saisie groupée
' sur les lots sélectionnés, vue tableau avec une ligne par lot, bouton
' « Simuler 300 lots » pour mesurer les temps d'affichage.
' =============================================================================

Private Const MAX_LOTS As Long = 999
Private Const NB_SIMULATION As Long = 300
Private Const THEMES As String = "Lot et montants;Durée;Attribution;Pénalités;Garantie;Politiques publiques"

Private WithEvents tsTheme As MSForms.TabStrip
Private WithEvents lstLots As MSForms.ListBox
Private WithEvents txtRecherche As MSForms.TextBox
Private WithEvents chkEcarts As MSForms.CheckBox
Private WithEvents txtPlage As MSForms.TextBox
Private WithEvents btnPlage As MSForms.Label
Private WithEvents btnAjouter As MSForms.Label
Private WithEvents btnRetirer As MSForms.Label
Private WithEvents btnSimuler As MSForms.Label
Private WithEvents btnVue As MSForms.Label
Private WithEvents btnFermer As MSForms.Label
Private fraDet As Object

' Champs
Private nF As Long
Private fTheme() As Long, fGenre() As String, fId() As String, fLib() As String
Private fGeneral() As String, fChoix() As String, fCondId() As String, fCondVal() As String

' Lots et réponses
Private nLots As Long, lotSel As Long, themeSel As Long, vueTableau As Boolean
Private vals As Object                  ' "lot|champ" -> valeur
Private diff As Object                  ' "lot|champ" -> True : différent de la réponse générale
Private sel As Collection               ' lots sélectionnés (numéros) ; lotSel = le premier
Private lotsAffiches() As Long          ' ligne de la liste -> numéro du lot
Private nAffiches As Long
Private champs As Collection            ' événements des champs (cChampLot)
Private chargement As Boolean, majListe As Boolean
Private M As Single, LH As Single, yDebut As Single

' -----------------------------------------------------------------------------
' Construction
' -----------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    On Error GoTo erreur
    UIInit
    M = UI_MARGE: LH = UILigneH()
    InitDonnees
    Construire
    Exit Sub
erreur:
    MsgBox "Erreur à l'ouverture de la maquette : " & Err.Description, vbExclamation, "DCO"
End Sub

Private Sub Construire()
    Dim W As Single, H As Single, wL As Single, xD As Single, wD As Single, y As Single, yBas As Single
    Dim c As Object, t As Variant

    Me.Caption = "DCO - Détail des lots   (maquette : données d'exemple)"
    Me.BackColor = uiCoulFond
    UIDimensionner Me, 0.92, 760, 560, 1500, 950
    W = Me.InsideWidth: H = Me.InsideHeight
    wL = UIBorne(W * 0.26, 230, 330)
    xD = M + wL + 16: wD = W - xD - M

    UIFond Me, "lblBandeau", 0, 0, W, 44, uiBandeau
    UILbl Me, "lblTitre", "Détail des lots  ·  AO26U000 · Systèmes de téléphonie", M + 4, 10, W - 2 * M, UILigneH(4), True, 4, uiBlanc

    ' Nombre de lots et boutons
    y = 54
    UILbl Me, "lblNbLots", "", M + 4, y + 6, 300, LH, True
    Set btnAjouter = UIBouton(Me, "btnAjouter", "+  Ajouter un lot", M + 310, y, 130, 28, 0)
    Set btnRetirer = UIBouton(Me, "btnRetirer", "Retirer le dernier lot", M + 448, y, 150, 28, 0)
    Set btnSimuler = UIBouton(Me, "btnSimuler", "Simuler " & NB_SIMULATION & " lots", M + 606, y, 140, 28, 0)
    btnSimuler.ControlTipText = "Remplace les lots par " & NB_SIMULATION & " lots d'exemple, pour mesurer les temps d'affichage"
    Set btnVue = UIBouton(Me, "btnVue", "Vue tableau", W - M - 150, y, 150, 28, 2)
    btnVue.ControlTipText = "Tous les lots, une ligne par lot, pour le thème choisi"

    ' Légende des trois sortes de champs
    y = y + 38
    Legende Me, "lgR", M + 4, y, uiBleuStatut, "Réponse générale de l'Élaboration, modifiable pour un lot"
    Legende Me, "lgV", M + 4 + 330, y, uiOrange, "Question de l'Élaboration à préciser par lot"
    Legende Me, "lgL", M + 4 + 620, y, uiGris, "Propre au lot"
    Set c = UILbl(Me, "lblPerf", "", W - M - 300, y, 300, LH, False, -1, uiGris)
    c.TextAlign = 3                                  ' à droite

    ' Liste des lots (gauche) : recherche, filtre, liste, sélection par plage
    y = y + LH + 14
    yBas = H - 52
    UISection Me, "secLots", "LOTS", M, y, wL
    UILbl Me, "lblRecherche", "Rechercher un lot (numéro ou mot de l'objet)", M, y + 22, wL, LH, False, -1, uiGris
    Set txtRecherche = UITxt(Me, "txtRecherche", "", M, y + 22 + LH + 2, wL, LH + 8)
    Set chkEcarts = UICtl(Me, "Forms.CheckBox.1", "chkEcarts", M, y + 22 + 2 * LH + 14, wL, LH + 4)
    chkEcarts.Caption = "Lots différents de l'Élaboration seulement"
    chkEcarts.BackStyle = 0
    Set lstLots = UIListe(Me, "lstLots", M, y + 22 + 3 * LH + 24, wL, _
                          yBas - 2 * LH - 34 - (y + 22 + 3 * LH + 24), "50 pt;" & CLng(wL - 150) & " pt;55 pt")
    ' Largeur des colonnes inférieure à la place disponible (barre de défilement
    ' comprise) : sinon une barre horizontale apparaît et cache la dernière ligne
    lstLots.MultiSelect = 2                          ' étendue : Ctrl + clic, Maj + clic
    lstLots.ControlTipText = "Ctrl + clic ou Maj + clic : plusieurs lots (saisie groupée)"
    UILbl Me, "lblPlage", "Sélectionner les lots :", M, yBas - 2 * LH - 22, 130, LH, False, -1, uiGris
    Set txtPlage = UITxt(Me, "txtPlage", "", M + 130, yBas - 2 * LH - 26, wL - 130 - 96, LH + 8)
    txtPlage.ControlTipText = "Exemple : 1-50, 75, 80-90"
    Set btnPlage = UIBouton(Me, "btnPlage", "Sélectionner", M + wL - 90, yBas - 2 * LH - 26, 90, LH + 8, 0)
    UILbl Me, "lblAide", "Exemple : 1-50, 75 ; ou Ctrl / Maj + clic dans la liste", M, yBas - LH - 10, wL, LH, False, -2, uiGrisClair

    ' Thèmes et détail (droite)
    Set fraDet = Nothing
    Set tsTheme = UICtl(Me, "Forms.TabStrip.1", "tsTheme", xD, y, wD, LH + 12)
    tsTheme.Style = 1                                ' boutons, comme l'écran de saisie
    tsTheme.Tabs.Clear
    For Each t In Split(THEMES, ";")
        tsTheme.Tabs.Add "t" & tsTheme.Tabs.Count, CStr(t)
    Next t
    Set fraDet = Cadre(Me, "fraDet", xD, y + LH + 16, wD, yBas - (y + LH + 16))

    ' Pied de page
    UILbl Me, "lblMaquette", "Maquette : données d'exemple, rien n'est enregistré. Les réponses générales viennent " & _
          "de l'Élaboration ; les champs affichés suivent ses réponses (exemple : « Nombre de titulaires » " & _
          "n'apparaît que pour un lot en multi attribution).", M + 4, H - 44, W - 2 * M - 140, 2 * UILigneH(-1) + 4, _
          False, -1, uiGris
    Set btnFermer = UIBouton(Me, "btnFermer", "Fermer", W - M - 120, H - 40, 120, 30, 1)

    themeSel = 0
    Set sel = New Collection: sel.Add 1: lotSel = 1
    RemplirListe
    ConstruireDetail
End Sub

Private Function Cadre(ByVal parent As Object, nom As String, ByVal l As Single, ByVal t As Single, _
                       ByVal w As Single, ByVal h As Single) As Object
    Dim c As Object
    Set c = UICtl(parent, "Forms.Frame.1", nom, l, t, w, h)
    c.Caption = ""
    c.SpecialEffect = 0
    c.BorderStyle = 1
    c.BorderColor = uiLigne
    c.BackColor = uiBlanc
    c.ScrollBars = 2                                 ' vertical
    c.KeepScrollBarsVisible = 0
    Set Cadre = c
End Function

Private Sub Legende(ByVal parent As Object, nom As String, ByVal l As Single, ByVal t As Single, _
                    ByVal couleur As Long, texte As String)
    UIFond parent, nom & "_barre", l, t + 2, 4, LH - 2, couleur
    UILbl parent, nom, texte, l + 10, t, 310, LH, False, -1, uiGris
End Sub

' -----------------------------------------------------------------------------
' Données d'exemple
' -----------------------------------------------------------------------------
Private Sub InitDonnees()
    Set vals = CreateObject("Scripting.Dictionary"): vals.CompareMode = vbTextCompare
    Set diff = CreateObject("Scripting.Dictionary"): diff.CompareMode = vbTextCompare
    nF = 0

    ' Thème 0 : lot et montants (champs propres au lot)
    Champ 0, "L", "", "Objet du lot"
    Champ 0, "L", "", "Montant estimé, toutes reconductions comprises (€ HT)"
    Champ 0, "L", "", "Coefficient multiplicateur"
    Champ 0, "C", "max", "Montant maximum (montant estimé × coefficient)"
    Champ 0, "L", "", "Montant minimum (€ HT)"
    ' Thème 1 : durée
    Champ 1, "R", "El80a", "Durée initiale du marché", "48 mois"
    Champ 1, "R", "El84b", "Nombre de reconductions", "2 reconductions", _
          "1 reconduction|2 reconductions|3 reconductions|4 reconductions|5 reconductions"
    Champ 1, "R", "El84c", "Durée de chaque reconduction", "12 mois", "12 mois|6 mois|5 mois|4 mois|3 mois"
    Champ 1, "V", "El84e", "Modalités particulières de reconduction de ce lot"
    ' Thème 2 : attribution
    Champ 2, "R", "El71", "Type d'accord-cadre", "AC-Bons de commande", _
          "AC-Bons de commande|AC-Marchés subséquents|AC-Marchés subséquents et Bons de commande"
    Champ 2, "R", "El72", "Modalités d'attribution", "Mono attribué", "Mono attribué|Multi attribué"
    Champ 2, "V", "El73g", "Nombre de titulaires", "", "", "El72", "Multi attribué"
    ' Thème 3 : pénalités
    Champ 3, "L", "", "Montant moyen d'une commande (A, € HT)"
    Champ 3, "L", "", "Taux de pénalité par jour de retard (B, en %)"
    Champ 3, "C", "pen", "Pénalité par jour de retard (A × B)"
    Champ 3, "R", "El208", "Pénalités pour non respect de la GTI/GTR", _
          "Non, absence de pénalités pour non respect de la GTI/GTR", _
          "Oui, existence de pénalités pour non respect de la GTI/GTR|Non, absence de pénalités pour non respect de la GTI/GTR"
    ' Thème 4 : garantie
    Champ 4, "R", "El488", "Durée de garantie minimum standard (2 ans pour les produits neufs, 1 an pour les reconditionnés)", _
          "Oui, durée standard applicable", "Oui, durée standard applicable|Non, durée spécifique applicable"
    Champ 4, "V", "El181", "Durée et conditions de garantie de ce lot", "", "", "El488", "Non, durée spécifique applicable"
    Champ 4, "M", "", "Garantie du véhicule complet, garantie de la batterie, garantie anticorrosion (El183l, El183e, " & _
          "El183g) : non affichées, non concernées pour votre direction/univers."
    ' Thème 5 : politiques publiques
    Champ 5, "R", "El260a", "Produits issus du réemploi ou de la réutilisation", _
          "Non, l'offre n'intègre pas des produits issus du réemploi/réutilisation", _
          "Oui, l'offre/les lots intègre(nt) des produits issus du réemploi/réutilisation|" & _
          "Non, l'offre n'intègre pas des produits issus du réemploi/réutilisation"
    Champ 5, "V", "El258b", "Considération environnementale applicable à ce lot"

    nLots = 3
    Remplir 1, Array(1, "Téléphonie fixe et standards", 2, "1 200 000", 3, "1,5", 5, "200 000", 13, "5 000", 14, "0,1")
    Remplir 2, Array(1, "Téléphonie mobile", 2, "800 000", 3, "1,5", 5, "100 000", 13, "2 000", 14, "0,1", _
                     9, "Reconduction expresse, notifiée trois mois avant l'échéance")
    Remplir 3, Array(1, "Maintenance des installations", 2, "300 000", 3, "2", 13, "1 500", 14, "0,2", _
                     12, "2 titulaires", 18, "Garantie de 3 ans, pièces et main-d'oeuvre, sur site")
    Differencier 2, 7, "3 reconductions"
    Differencier 3, 6, "36 mois"
    Differencier 3, 11, "Multi attribué"
    Differencier 3, 17, "Non, durée spécifique applicable"
End Sub

Private Sub Champ(ByVal theme As Long, genre As String, id As String, libelle As String, _
                  Optional general As String = "", Optional choix As String = "", _
                  Optional condId As String = "", Optional condVal As String = "")
    nF = nF + 1
    ReDim Preserve fTheme(1 To nF): ReDim Preserve fGenre(1 To nF): ReDim Preserve fId(1 To nF)
    ReDim Preserve fLib(1 To nF): ReDim Preserve fGeneral(1 To nF): ReDim Preserve fChoix(1 To nF)
    ReDim Preserve fCondId(1 To nF): ReDim Preserve fCondVal(1 To nF)
    fTheme(nF) = theme: fGenre(nF) = genre: fId(nF) = id: fLib(nF) = libelle
    fGeneral(nF) = general: fChoix(nF) = choix: fCondId(nF) = condId: fCondVal(nF) = condVal
End Sub

Private Sub Remplir(ByVal k As Long, ByVal paires As Variant)
    Dim j As Long
    For j = 0 To UBound(paires) Step 2
        vals(k & "|" & paires(j)) = CStr(paires(j + 1))
    Next j
End Sub

Private Sub Differencier(ByVal k As Long, ByVal i As Long, ByVal valeur As String)
    diff(k & "|" & i) = True
    vals(k & "|" & i) = valeur
End Sub

' 300 lots d'exemple : la plupart suivent l'Élaboration, quelques-uns s'en écartent
Private Sub Simuler()
    Dim k As Long
    vals.RemoveAll: diff.RemoveAll
    nLots = NB_SIMULATION
    For k = 1 To nLots
        Remplir k, Array(1, "Prestation n° " & k & IIf(k Mod 3 = 0, " - maintenance", IIf(k Mod 3 = 1, " - fourniture", " - service")), _
                         2, CStr(10000 * (k Mod 50 + 1)), 3, "1,5", 13, CStr(100 * (k Mod 20 + 1)), 14, "0,1")
        If k Mod 7 = 0 Then Differencier k, 7, "3 reconductions"
        If k Mod 10 = 0 Then
            Differencier k, 11, "Multi attribué"
            vals(k & "|12") = "2 titulaires"
        End If
        If k Mod 25 = 0 Then Differencier k, 17, "Non, durée spécifique applicable"
    Next k
End Sub

' -----------------------------------------------------------------------------
' Règles
' -----------------------------------------------------------------------------
Private Function Valeur(ByVal k As Long, ByVal i As Long) As String
    Dim cle As String
    cle = k & "|" & i
    If fGenre(i) = "C" Then
        Valeur = Calcul(k, i)
    ElseIf fGenre(i) = "R" And Not EstDifferent(k, i) Then
        Valeur = fGeneral(i)
    ElseIf vals.Exists(cle) Then
        Valeur = vals(cle)
    End If
End Function

Private Function EstDifferent(ByVal k As Long, ByVal i As Long) As Boolean
    If fGenre(i) <> "R" Then Exit Function
    If diff.Exists(k & "|" & i) Then EstDifferent = diff(k & "|" & i)
End Function

' Réponse du lot différente de la réponse générale (et pas seulement cochée)
Private Function Ecart(ByVal k As Long, ByVal i As Long) As Boolean
    If EstDifferent(k, i) Then Ecart = (StrComp(Trim$(Valeur(k, i)), Trim$(fGeneral(i)), vbTextCompare) <> 0)
End Function

' Un champ ne s'affiche pour un lot que si sa condition est remplie pour ce lot
Private Function ChampVisible(ByVal k As Long, ByVal i As Long) As Boolean
    Dim j As Long
    If fCondId(i) = "" Then ChampVisible = True: Exit Function
    For j = 1 To nF
        If StrComp(fId(j), fCondId(i), vbTextCompare) = 0 Then
            ChampVisible = (StrComp(Valeur(k, j), fCondVal(i), vbTextCompare) = 0)
            Exit Function
        End If
    Next j
End Function

Private Function CompterEcarts(ByVal k As Long) As Long
    Dim i As Long
    For i = 1 To nF
        If Ecart(k, i) Then CompterEcarts = CompterEcarts + 1
    Next i
End Function

Private Function Nombre(ByVal s As String, ByRef v As Double) As Boolean
    s = Replace(Replace(Replace(Replace(Trim$(s), " ", ""), ChrW(160), ""), ChrW(8239), ""), "€", "")
    s = Replace(Replace(s, "%", ""), ",", ".")
    If s = "" Then Exit Function
    If Not (Left$(s, 1) Like "#") Then Exit Function
    v = Val(s)                                       ' Val lit toujours le point décimal
    Nombre = True
End Function

Private Function Calcul(ByVal k As Long, ByVal i As Long) As String
    Dim a As Double, b As Double
    Select Case fId(i)
        Case "max"
            If Nombre(Valeur(k, 2), a) And Nombre(Valeur(k, 3), b) Then
                Calcul = Format$(a * b, "#,##0") & " € HT"
            Else
                Calcul = "(renseignez le montant estimé et le coefficient)"
            End If
        Case "pen"
            If Nombre(Valeur(k, 13), a) And Nombre(Valeur(k, 14), b) Then
                Calcul = Format$(a * b / 100, "#,##0.00") & " € par jour"
            Else
                Calcul = "(renseignez le montant moyen et le taux)"
            End If
    End Select
End Function

Private Function EstSelectionne(ByVal k As Long) As Boolean
    Dim v As Variant
    For Each v In sel
        If v = k Then EstSelectionne = True: Exit Function
    Next v
End Function

' -----------------------------------------------------------------------------
' Liste des lots (gauche) : ListBox, rapide même avec des centaines de lots
' -----------------------------------------------------------------------------
Private Sub RemplirListe()
    Dim k As Long, n As Long, r As Long, filtre As String, objet As String, garder As Boolean, ecarts As Long
    Dim t() As Variant
    filtre = LCase$(Trim$(txtRecherche.Text))
    ReDim lotsAffiches(1 To nLots + 1)
    ' 1. lots retenus par la recherche et le filtre
    n = 0
    For k = 1 To nLots
        garder = True
        If filtre <> "" Then garder = (CStr(k) = filtre) Or (InStr(1, LCase$(Valeur(k, 1)), filtre) > 0)
        If garder And chkEcarts.Value Then garder = (CompterEcarts(k) > 0)
        If garder Then n = n + 1: lotsAffiches(n) = k
    Next k
    nAffiches = n
    ' 2. lignes de la liste, envoyées en une fois (rapide même avec des centaines de lots)
    majListe = True
    lstLots.Clear
    If n > 0 Then
        ReDim t(0 To n - 1, 0 To 2)
        For r = 1 To n
            k = lotsAffiches(r)
            objet = Valeur(k, 1)
            ecarts = CompterEcarts(k)
            t(r - 1, 0) = "Lot " & k
            t(r - 1, 1) = IIf(objet = "", "(objet à renseigner)", objet)
            t(r - 1, 2) = IIf(ecarts = 0, "", ecarts & " écart" & IIf(ecarts > 1, "s", ""))
        Next r
        lstLots.List = t
        For r = 0 To n - 1
            If EstSelectionne(lotsAffiches(r + 1)) Then lstLots.Selected(r) = True
        Next r
    End If
    majListe = False
    Me.Controls("lblNbLots").Caption = "Nombre de lots : " & nLots & IIf(n < nLots, "  (" & n & " affichés)", "") & _
                                       "   ·   question El88b"
    UIBoutonActif Me, "btnAjouter", nLots < MAX_LOTS
    UIBoutonActif Me, "btnRetirer", nLots > 1
End Sub


' Mise à jour sur place des lignes des lots sélectionnés (objet, écarts)
Private Sub MajLignesSelection()
    Dim r As Long, k As Long, objet As String, ecarts As Long
    majListe = True
    For r = 1 To nAffiches
        k = lotsAffiches(r)
        If EstSelectionne(k) Then
            objet = Valeur(k, 1)
            ecarts = CompterEcarts(k)
            lstLots.List(r - 1, 1) = IIf(objet = "", "(objet à renseigner)", objet)
            lstLots.List(r - 1, 2) = IIf(ecarts = 0, "", ecarts & " écart" & IIf(ecarts > 1, "s", ""))
        End If
    Next r
    majListe = False
End Sub

Private Sub lstLots_Change()
    Dim r As Long
    If majListe Then Exit Sub
    Set sel = New Collection
    For r = 0 To lstLots.ListCount - 1
        If lstLots.Selected(r) Then sel.Add lotsAffiches(r + 1)
    Next r
    If sel.Count = 0 Then Exit Sub                   ' rien de sélectionné : on garde le détail affiché
    lotSel = sel(1)
    If Not vueTableau Then ConstruireDetail
End Sub

Private Sub txtRecherche_Change()
    RemplirListe
    If vueTableau Then ConstruireDetail
End Sub

Private Sub chkEcarts_Click()
    RemplirListe
    If vueTableau Then ConstruireDetail
End Sub

' Sélection par plage : « 1-50, 75, 80-90 »
Private Sub btnPlage_Click()
    Dim morceau As Variant, a As Long, b As Long, k As Long, p As Variant, r As Long, vus As Object
    Set vus = CreateObject("Scripting.Dictionary")
    For Each morceau In Split(Replace(txtPlage.Text, ";", ","), ",")
        p = Split(Trim$(CStr(morceau)), "-")
        If UBound(p) >= 0 Then
            a = Val(p(0)): b = IIf(UBound(p) >= 1, Val(p(UBound(p))), a)
            If a > b Then k = a: a = b: b = k
            If a < 1 Then a = 1
            If b > nLots Then b = nLots
            For k = a To b
                vus(k) = True
            Next k
        End If
    Next morceau
    If vus.Count = 0 Then
        MsgBox "Aucun lot reconnu. Exemple : 1-50, 75, 80-90", vbInformation, "DCO"
        Exit Sub
    End If
    ' La plage porte sur tous les lots : recherche et filtre sont retirés
    majListe = True
    txtRecherche.Text = ""
    chkEcarts.Value = False
    majListe = False
    Set sel = New Collection
    For Each p In vus.Keys
        sel.Add CLng(p)
    Next p
    lotSel = sel(1)
    RemplirListe
    ConstruireDetail
End Sub

' -----------------------------------------------------------------------------
' Détail du lot choisi, pour le thème choisi (droite)
' -----------------------------------------------------------------------------
Private Sub ConstruireDetail()
    Dim debut As Single
    If fraDet Is Nothing Then Exit Sub
    debut = Timer
    chargement = True
    LibererChamps                                    ' avant d'effacer les contrôles qu'ils écoutent
    fraDet.Controls.Clear
    Set champs = New Collection
    fraDet.ScrollTop = 0
    If vueTableau Then
        ConstruireTableau
    Else
        ConstruireChamps
        Placer
    End If
    chargement = False
    Me.Controls("lblPerf").Caption = "Affiché en " & Format$(Timer - debut, "0.00") & " s"
End Sub

Private Function LargeurUtile() As Single
    LargeurUtile = UIBorne(fraDet.InsideWidth - 2 * M - 20, 300, 1200)
End Function

' Titre du détail : le lot, ou les lots sélectionnés (saisie groupée)
Private Function TitreSelection() As String
    Dim v As Variant, txt As String, n As Long
    If sel.Count <= 1 Then
        TitreSelection = "Lot " & lotSel & IIf(Valeur(lotSel, 1) = "", "", "  ·  " & Valeur(lotSel, 1))
        Exit Function
    End If
    For Each v In sel
        n = n + 1
        If n <= 6 Then txt = txt & IIf(txt = "", "", ", ") & v
    Next v
    TitreSelection = sel.Count & " lots sélectionnés (" & txt & IIf(sel.Count > 6, ", ...", "") & ")"
End Function

Private Sub ConstruireChamps()
    Dim i As Long, wI As Single, c As Object, h As cChampLot, coul As Long, sousTitre As String
    Dim etat As Long, mult As Boolean, txtMult As String
    wI = LargeurUtile()
    UILbl fraDet, "lblLot", TitreSelection(), M, 8, wI, UILigneH(2), True, 2
    yDebut = 8 + UILigneH(2) + 8
    If sel.Count > 1 Then
        Set c = UILbl(fraDet, "lblGroupe", "Saisie groupée : chaque modification s'applique aux " & sel.Count & _
                      " lots sélectionnés. « Plusieurs valeurs » : les lots sélectionnés n'ont pas tous la même réponse ; " & _
                      "elle ne change que si vous en saisissez une.", M, yDebut, wI, 2 * LH, False, -1, uiOrange)
        yDebut = yDebut + 2 * LH + 6
    End If
    yDebut = yDebut + 6
    For i = 1 To nF
        If fTheme(i) = themeSel Then
            EtatSelection i, etat, mult, txtMult
            Select Case fGenre(i)
                Case "R": coul = uiBleuStatut
                    sousTitre = "Réponse générale de l'Élaboration (" & fId(i) & "), modifiable pour ce lot"
                Case "V": coul = uiOrange
                    sousTitre = "Question " & fId(i) & " de l'Élaboration : à préciser pour chaque lot"
                Case "C": coul = uiGris: sousTitre = "Calcul automatique"
                Case Else: coul = uiGris: sousTitre = "Propre au lot"
            End Select
            Set c = UIFond(fraDet, "F" & i & "_barre", M, 0, 4, 10, coul): c.Tag = i & ";barre"
            If fGenre(i) = "M" Then
                Set c = UILbl(fraDet, "F" & i & "_lib", fLib(i), M + 12, 0, wI - 12, 2 * LH, False, -1, uiGris)
                c.Font.Italic = True: c.Tag = i & ";lib"
            Else
                Set c = UILbl(fraDet, "F" & i & "_lib", fLib(i), M + 12, 0, wI - 12, LH, True): c.Tag = i & ";lib"
                Set c = UILbl(fraDet, "F" & i & "_st", sousTitre, M + 12, 0, wI - 12, LH, False, -2, coul): c.Tag = i & ";st"
                Set c = UILbl(fraDet, "F" & i & "_mult", "", M + 12, 0, wI - 12, 2 * LH, False, -1, uiOrange)
                c.Tag = i & ";mult"
                Set h = New cChampLot
                Set h.Formulaire = Me: h.Index = i
                Select Case fGenre(i)
                    Case "R"
                        Set c = UILbl(fraDet, "F" & i & "_gen", "Réponse générale : " & fGeneral(i), M + 12, 0, wI - 210, 2 * LH)
                        c.Tag = i & ";gen"
                        Set c = UICtl(fraDet, "Forms.CheckBox.1", "F" & i & "_chk", M + wI - 190, 0, 190, LH + 4)
                        c.Caption = "Différent pour ce lot": c.BackStyle = 0
                        If etat = -1 Then
                            c.TripleState = True: c.Value = Null           ' différent pour une partie de la sélection
                        Else
                            c.Value = (etat = 1)
                        End If
                        c.Tag = i & ";chk"
                        Set h.Chk = c
                        Set c = Saisie(i, wI, mult)
                        c.Tag = i & ";in"
                    Case "C"
                        Set c = UILbl(fraDet, "F" & i & "_val", "", M + 12, 0, wI - 12, LH, True)
                        c.Tag = i & ";val"
                    Case Else
                        Set c = Saisie(i, wI, mult)
                        c.Tag = i & ";in"
                End Select
                If fGenre(i) <> "C" Then
                    If TypeName(c) = "ComboBox" Then Set h.Cbo = c Else Set h.Txt = c
                End If
                champs.Add h
            End If
            Set c = UIFond(fraDet, "F" & i & "_sep", M, 0, wI, 1, uiLigne): c.Tag = i & ";sep"
        End If
    Next i
    UILbl fraDet, "lblMasques", "", M + 12, 0, wI - 12, LH, False, -1, uiGris
End Sub

' État d'un champ sur la sélection : etat = 1 tous les lots différenciés, 0 aucun,
' -1 une partie ; mult = les lots visibles n'ont pas tous la même valeur, avec
' le détail dans txt (« 2 reconductions (40 lots), 3 reconductions (10 lots) »)
Private Sub EtatSelection(ByVal i As Long, ByRef etat As Long, ByRef mult As Boolean, ByRef txt As String)
    Dim v As Variant, k As Long, nDiff As Long, nVus As Long, cpt As Object, cle As Variant, s As String, j As Long
    Dim cles As Variant, maxi As Long, iMax As Long, valeurs As String
    Set cpt = CreateObject("Scripting.Dictionary")
    For Each v In sel
        k = v
        If EstDifferent(k, i) Then nDiff = nDiff + 1
        If ChampVisible(k, i) Then
            nVus = nVus + 1
            s = Trim$(Valeur(k, i))
            cpt(s) = cpt(s) + 1
        End If
    Next v
    If nDiff = 0 Then
        etat = 0
    ElseIf nDiff = sel.Count Then
        etat = 1
    Else
        etat = -1
    End If
    mult = (cpt.Count > 1)
    txt = ""
    If Not mult Then Exit Sub
    If cpt.Count > 3 Then
        txt = "Plusieurs valeurs : " & cpt.Count & " réponses différentes selon les lots."
        Exit Sub
    End If
    ' Les valeurs, de la plus fréquente à la moins fréquente
    cles = cpt.Keys
    For j = 1 To cpt.Count
        maxi = -1
        For k = 0 To UBound(cles)
            If Not IsEmpty(cles(k)) Then
                If cpt(cles(k)) > maxi Then maxi = cpt(cles(k)): iMax = k
            End If
        Next k
        s = cles(iMax)
        valeurs = valeurs & IIf(valeurs = "", "", ", ") & IIf(s = "", "(vide)", Abreger(s, 45)) & _
                  " (" & maxi & " lot" & IIf(maxi > 1, "s", "") & ")"
        cles(iMax) = Empty
    Next j
    txt = "Plusieurs valeurs : " & valeurs
End Sub

Private Function Abreger(ByVal s As String, ByVal n As Long) As String
    If Len(s) > n Then Abreger = Left$(s, n - 1) & ChrW(&H2026) Else Abreger = s
End Function

' Zone de saisie : liste si la question a des choix, sinon texte. Vide quand les
' lots sélectionnés n'ont pas tous la même valeur.
Private Function Saisie(ByVal i As Long, ByVal wI As Single, ByVal mult As Boolean) As Object
    Dim c As Object, v As String
    If Not mult Then v = Valeur(lotSel, i)
    If fChoix(i) <> "" Then
        Set c = UICombo(fraDet, "F" & i & "_in", M + 12, 0, UIBorne(wI - 12, 200, 620), LH + 8, Split(fChoix(i), "|"))
        On Error Resume Next                         ' valeur absente de la liste : laissée vide
        c.Value = v
        On Error GoTo 0
    Else
        Set c = UITxt(fraDet, "F" & i & "_in", v, M + 12, 0, UIBorne(wI - 12, 200, 620), LH + 8)
    End If
    Set Saisie = c
End Function

' Place les champs du thème. Chaque contrôle porte dans Tag son champ et son rôle
' (lib, st, mult, gen, chk, in, val, barre, sep) ; la hauteur d'une ligne dépend
' de la mention « Plusieurs valeurs » et de la zone de saisie d'une réponse
' générale différenciée. Les contrôles sont déplacés ou masqués, jamais supprimés
' (ils peuvent être à l'origine de l'événement en cours).
Private Sub Placer()
    Dim c As Object, p As Variant, i As Long, y As Single, nMasques As Long, conditions As String, v As Variant
    Dim etat As Long, mult As Boolean, txtMult As String, cur As Single, ecartSel As Boolean
    Dim tops() As Single, haut() As Single, visibles() As Boolean, montrerIn() As Boolean, multi() As Boolean
    Dim yMult() As Single, yGen() As Single, yIn() As Single, textes() As String, ecarts() As Boolean
    ReDim tops(1 To nF): ReDim haut(1 To nF): ReDim visibles(1 To nF): ReDim montrerIn(1 To nF)
    ReDim multi(1 To nF): ReDim yMult(1 To nF): ReDim yGen(1 To nF): ReDim yIn(1 To nF)
    ReDim textes(1 To nF): ReDim ecarts(1 To nF)
    y = yDebut
    For i = 1 To nF
        If fTheme(i) = themeSel Then
            ' visible si le champ concerne au moins un des lots sélectionnés
            visibles(i) = False: ecartSel = False
            For Each v In sel
                If ChampVisible(CLng(v), i) Then visibles(i) = True
                If Ecart(CLng(v), i) Then ecartSel = True
            Next v
            If visibles(i) Then
                EtatSelection i, etat, mult, txtMult
                multi(i) = mult: textes(i) = txtMult: ecarts(i) = ecartSel
                tops(i) = y
                If fGenre(i) = "M" Then
                    cur = y + 2 * LH + 4
                Else
                    cur = y + 2 * LH + 6
                    If mult Then yMult(i) = cur: cur = cur + 2 * LH + 2
                    Select Case fGenre(i)
                        Case "R"
                            yGen(i) = cur: cur = cur + 2 * LH + 4
                            montrerIn(i) = (etat = 1)
                            If montrerIn(i) Then yIn(i) = cur: cur = cur + LH + 14
                        Case "C"
                            yIn(i) = cur: cur = cur + LH + 4
                        Case Else
                            montrerIn(i) = True
                            yIn(i) = cur: cur = cur + LH + 12
                    End Select
                End If
                haut(i) = cur - y + 4
                y = y + haut(i) + 12
            Else
                nMasques = nMasques + 1
                conditions = conditions & IIf(conditions = "", "", ", ") & fCondId(i)
            End If
        End If
    Next i
    For Each c In fraDet.Controls
        If c.Tag <> "" Then
            p = Split(c.Tag, ";")
            i = CLng(p(0))
            c.Visible = visibles(i)
            Select Case p(1)
                Case "barre"
                    c.Top = tops(i): c.Height = haut(i)
                    If fGenre(i) = "R" Then c.BackColor = IIf(ecarts(i), uiOrangeVif, uiBleuStatut)
                Case "lib": c.Top = tops(i)
                Case "st": c.Top = tops(i) + LH + 2
                Case "mult"
                    c.Top = yMult(i): c.Visible = visibles(i) And multi(i): c.Caption = textes(i)
                Case "gen": c.Top = yGen(i)
                Case "chk": c.Top = yGen(i) - 2
                Case "in": c.Top = yIn(i): c.Visible = visibles(i) And montrerIn(i)
                Case "val"
                    c.Top = yIn(i)
                    If multi(i) Then c.Caption = "" Else c.Caption = Calcul(lotSel, i)
                Case "sep": c.Top = tops(i) + haut(i) + 4
            End Select
        End If
    Next c
    With fraDet.Controls("lblMasques")
        .Top = y
        .Visible = (nMasques > 0)
        .Caption = nMasques & " champ" & IIf(nMasques > 1, "s", "") & " non affiché" & IIf(nMasques > 1, "s", "") & _
                   IIf(sel.Count > 1, " pour les lots sélectionnés", " pour ce lot") & " : non concerné" & _
                   IIf(nMasques > 1, "s", "") & " au regard de la réponse à " & conditions & "."
    End With
    fraDet.ScrollHeight = y + LH + 24
End Sub

' Événement d'un champ (cChampLot) : appliqué à tous les lots sélectionnés
Public Sub ChampModifie(ByVal i As Long, ByVal quoi As String)
    Dim cle As String, ctl As Object, chk As Object, v As Variant, coche As Boolean, valeurSaisie As String
    Dim etat As Long, mult As Boolean, txtMult As String
    If chargement Then Exit Sub
    Set ctl = fraDet.Controls("F" & i & "_in")
    If quoi = "chk" Then
        Set chk = fraDet.Controls("F" & i & "_chk")
        EtatSelection i, etat, mult, txtMult        ' état avant le clic
        If etat = -1 Or IsNull(chk.Value) Then
            ' Case à moitié cochée (une partie des lots différenciés) : le premier clic
            ' la coche pour tous les lots sélectionnés
            coche = True
        Else
            coche = CBool(chk.Value)
        End If
        chargement = True
        chk.TripleState = False: chk.Value = coche
        chargement = False
        For Each v In sel
            cle = v & "|" & i
            diff(cle) = coche
            If coche And Not vals.Exists(cle) Then vals(cle) = fGeneral(i)
        Next v
        EtatSelection i, etat, mult, txtMult
        chargement = True
        If mult Then ctl.Value = "" Else ctl.Value = Valeur(lotSel, i)
        chargement = False
    Else
        valeurSaisie = CStr(ctl.Value)
        For Each v In sel
            vals(v & "|" & i) = valeurSaisie
        Next v
    End If
    Placer
    MajLignesSelection
    If i = 1 Then fraDet.Controls("lblLot").Caption = TitreSelection()
End Sub

' Vue tableau : une ligne par lot (lots affichés dans la liste), une colonne par
' champ du thème. Lecture seule ; rapide même avec des centaines de lots.
Private Sub ConstruireTableau()
    Dim lst As Object, i As Long, r As Long, k As Long, wI As Single, larg As String, v As String, c As Object
    Dim cols() As Long, nc As Long, t() As Variant, j As Long
    wI = LargeurUtile()
    For i = 1 To nF
        If fTheme(i) = themeSel And fGenre(i) <> "M" Then
            nc = nc + 1
            ReDim Preserve cols(1 To nc)
            cols(nc) = i
        End If
    Next i
    Set c = UILbl(fraDet, "lblTab", "Thème « " & Split(THEMES, ";")(themeSel) & " » : " & nAffiches & " lot" & _
                  IIf(nAffiches > 1, "s", "") & ". « (différent) » : réponse différente de l'Élaboration. " & _
                  "Pour modifier : « Vue par lot ».", M, 8, wI, 2 * LH, False, -1, uiGris)
    larg = "55 pt"
    For j = 1 To nc
        larg = larg & ";" & CLng(UIBorne((wI - 60) / nc, 80, 400)) & " pt"
    Next j
    Set lst = UIListe(fraDet, "lstTab", M, 8 + 2 * LH + 8, wI, fraDet.InsideHeight - (2 * LH + 32), larg)
    ReDim t(0 To nAffiches, 0 To nc)
    t(0, 0) = "LOT"
    For j = 1 To nc
        t(0, j) = UCase$(fLib(cols(j)))
    Next j
    For r = 1 To nAffiches
        k = lotsAffiches(r)
        t(r, 0) = "Lot " & k
        For j = 1 To nc
            i = cols(j)
            If Not ChampVisible(k, i) Then
                v = "(non concerné)"
            Else
                v = Valeur(k, i)
                If Ecart(k, i) Then v = v & "  (différent)"
            End If
            t(r, j) = v
        Next j
    Next r
    lst.List = t
End Sub

' -----------------------------------------------------------------------------
' Boutons
' -----------------------------------------------------------------------------
' L'ajout du premier onglet déclenche cet événement pendant la construction,
' avant que le cadre du détail existe : on l'ignore alors
Private Sub tsTheme_Change()
    If fraDet Is Nothing Then Exit Sub
    themeSel = tsTheme.Value
    ConstruireDetail
End Sub

Private Sub btnVue_Click()
    vueTableau = Not vueTableau
    Me.Controls("btnVue_txt").Caption = IIf(vueTableau, "Vue par lot", "Vue tableau")
    ConstruireDetail
End Sub

Private Sub btnAjouter_Click()
    If nLots >= MAX_LOTS Then Exit Sub
    nLots = nLots + 1
    Set sel = New Collection: sel.Add nLots: lotSel = nLots
    RemplirListe
    ConstruireDetail
End Sub

Private Sub btnRetirer_Click()
    Dim i As Long
    If nLots <= 1 Then Exit Sub
    If MsgBox("Retirer le lot " & nLots & " et ses réponses ?", vbYesNo + vbQuestion, "DCO") = vbNo Then Exit Sub
    For i = 1 To nF
        If vals.Exists(nLots & "|" & i) Then vals.Remove nLots & "|" & i
        If diff.Exists(nLots & "|" & i) Then diff.Remove nLots & "|" & i
    Next i
    nLots = nLots - 1
    Set sel = New Collection: sel.Add IIf(lotSel > nLots, nLots, lotSel): lotSel = sel(1)
    RemplirListe
    ConstruireDetail
End Sub

Private Sub btnSimuler_Click()
    Dim debut As Single
    If MsgBox("Remplacer les lots par " & NB_SIMULATION & " lots d'exemple ?", vbYesNo + vbQuestion, "DCO") = vbNo Then Exit Sub
    debut = Timer
    Simuler
    Set sel = New Collection: sel.Add 1: lotSel = 1
    RemplirListe
    ConstruireDetail
    Me.Controls("lblPerf").Caption = NB_SIMULATION & " lots générés et affichés en " & Format$(Timer - debut, "0.00") & " s"
End Sub

Private Sub btnFermer_Click()
    Unload Me
End Sub

' Les objets d'événements (cChampLot) gardent une référence aux contrôles et au
' formulaire : on les libère avant d'effacer le cadre (sinon Controls.Clear
' échoue), et à la fermeture
Private Sub LibererChamps()
    Dim i As Long
    If champs Is Nothing Then Exit Sub
    For i = champs.Count To 1 Step -1
        Set champs(i).Formulaire = Nothing
        Set champs(i).Chk = Nothing
        Set champs(i).Cbo = Nothing
        Set champs(i).Txt = Nothing
        champs.Remove i
    Next i
End Sub

Private Sub UserForm_Terminate()
    LibererChamps
End Sub
