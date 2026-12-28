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
' =============================================================================

Private Const MAX_LOTS As Long = 8
Private Const THEMES As String = "Lot et montants;Durée;Attribution;Pénalités;Garantie;Politiques publiques"

Private WithEvents tsTheme As MSForms.TabStrip
Private WithEvents btnAjouter As MSForms.Label
Private WithEvents btnRetirer As MSForms.Label
Private WithEvents btnVue As MSForms.Label
Private WithEvents btnFermer As MSForms.Label
Private fraLots As Object
Private fraDet As Object

' Champs
Private nF As Long
Private fTheme() As Long, fGenre() As String, fId() As String, fLib() As String
Private fGeneral() As String, fChoix() As String, fCondId() As String, fCondVal() As String

' Lots et réponses
Private nLots As Long, lotSel As Long, themeSel As Long, vueTableau As Boolean
Private vals As Object                  ' "lot|champ" -> valeur
Private diff As Object                  ' "lot|champ" -> True : différent de la réponse générale
Private lignes As Collection            ' lignes cliquables de la liste des lots (cClicLigne)
Private champs As Collection            ' événements des champs (cChampLot)
Private chargement As Boolean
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
    Dim W As Single, H As Single, wL As Single, xD As Single, wD As Single, y As Single, c As Object, t As Variant

    Me.Caption = "DCO - Détail des lots   (maquette : données d'exemple)"
    Me.BackColor = uiCoulFond
    UIDimensionner Me, 0.92, 760, 520, 1500, 950
    W = Me.InsideWidth: H = Me.InsideHeight
    wL = UIBorne(W * 0.22, 190, 280)
    xD = M + wL + 16: wD = W - xD - M

    UIFond Me, "lblBandeau", 0, 0, W, 44, uiBandeau
    UILbl Me, "lblTitre", "Détail des lots  ·  AO26U000 · Systèmes de téléphonie", M + 4, 10, W - 2 * M, UILigneH(4), True, 4, uiBlanc

    ' Nombre de lots et boutons
    y = 54
    UILbl Me, "lblNbLots", "", M + 4, y + 6, 330, LH, True
    Set btnAjouter = UIBouton(Me, "btnAjouter", "+  Ajouter un lot", M + 340, y, 140, 28, 0)
    Set btnRetirer = UIBouton(Me, "btnRetirer", "Retirer le dernier lot", M + 488, y, 160, 28, 0)
    Set btnVue = UIBouton(Me, "btnVue", "Vue tableau", W - M - 150, y, 150, 28, 2)
    btnVue.ControlTipText = "Tous les lots côte à côte pour le thème choisi"

    ' Légende des trois sortes de champs
    y = y + 38
    Legende Me, "lgR", M + 4, y, uiBleuStatut, "Réponse générale de l'Élaboration, modifiable pour un lot"
    Legende Me, "lgV", M + 4 + 330, y, uiOrange, "Question de l'Élaboration à préciser par lot"
    Legende Me, "lgL", M + 4 + 620, y, uiGris, "Propre au lot"

    ' Liste des lots (gauche)
    y = y + LH + 14
    UISection Me, "secLots", "LOTS", M, y, wL
    Set fraLots = Cadre(Me, "fraLots", M, y + 22, wL, H - (y + 22) - 52)

    ' Thèmes et détail (droite)
    Set tsTheme = UICtl(Me, "Forms.TabStrip.1", "tsTheme", xD, y, wD, LH + 12)
    tsTheme.Style = 1                                ' boutons, comme l'écran de saisie
    tsTheme.Tabs.Clear
    For Each t In Split(THEMES, ";")
        tsTheme.Tabs.Add "t" & tsTheme.Tabs.Count, CStr(t)
    Next t
    Set fraDet = Cadre(Me, "fraDet", xD, y + LH + 16, wD, H - (y + LH + 16) - 52)

    ' Pied de page
    UILbl Me, "lblMaquette", "Maquette : données d'exemple, rien n'est enregistré. Les réponses générales viennent " & _
          "de l'Élaboration ; les champs affichés suivent ses réponses (exemple : « Nombre de titulaires » " & _
          "n'apparaît que pour un lot en multi attribution).", M + 4, H - 44, W - 2 * M - 140, 2 * UILigneH(-1) + 4, _
          False, -1, uiGris
    Set btnFermer = UIBouton(Me, "btnFermer", "Fermer", W - M - 120, H - 40, 120, 30, 1)

    lotSel = 1: themeSel = 0
    ConstruireListeLots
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

' -----------------------------------------------------------------------------
' Liste des lots (gauche)
' -----------------------------------------------------------------------------
Private Sub ConstruireListeLots()
    Dim k As Long, y As Single, w As Single, h As Single, ligne As cClicLigne, c As Object
    LibererLots                                      ' avant d'effacer les contrôles qu'elles écoutent
    fraLots.Controls.Clear
    Set lignes = New Collection
    w = fraLots.InsideWidth - 4
    h = 3 * LH + 12
    y = 0
    For k = 1 To nLots
        UIFond fraLots, "L" & k & "_fond", 0, y, w, h, uiBlanc
        UIFond fraLots, "L" & k & "_barre", 0, y, 4, h, uiBlanc
        UILbl fraLots, "L" & k & "_t", "Lot " & k, 12, y + 4, w - 16, LH, True
        UILbl fraLots, "L" & k & "_o", "", 12, y + 4 + LH, w - 16, LH, False, -1, uiGris
        UILbl fraLots, "L" & k & "_i", "", 12, y + 6 + 2 * LH, w - 16, LH, False, -2, uiGris
        UIFond fraLots, "L" & k & "_trait", 0, y + h - 1, w, 1, uiLigne
        Set ligne = New cClicLigne
        Set ligne.Zone = UILbl(fraLots, "L" & k & "_zone", "", 0, y, w, h)
        Set ligne.Formulaire = Me
        ligne.Liste = "L"
        ligne.Index = k
        lignes.Add ligne
        y = y + h
    Next k
    fraLots.ScrollHeight = y + 4
    Me.Controls("lblNbLots").Caption = "Nombre de lots : " & nLots & "   (question El88b de l'Élaboration)"
    UIBoutonActif Me, "btnAjouter", nLots < MAX_LOTS
    UIBoutonActif Me, "btnRetirer", nLots > 1
    MajListeLots
End Sub

' Mise à jour sur place (couleurs, objet, écarts) : la liste n'est pas reconstruite
Private Sub MajListeLots()
    Dim k As Long, n As Long, objet As String
    On Error Resume Next
    For k = 1 To nLots
        objet = Valeur(k, 1)
        n = CompterEcarts(k)
        fraLots.Controls("L" & k & "_fond").BackColor = IIf(k = lotSel, uiBleuClair, uiBlanc)
        fraLots.Controls("L" & k & "_barre").BackColor = IIf(k = lotSel, uiAction, uiBlanc)
        fraLots.Controls("L" & k & "_o").Caption = IIf(objet = "", "(objet à renseigner)", objet)
        fraLots.Controls("L" & k & "_i").Caption = IIf(n = 0, "Identique à l'Élaboration", _
                                                       n & " réponse" & IIf(n > 1, "s", "") & " différente" & _
                                                       IIf(n > 1, "s", "") & " de l'Élaboration")
        fraLots.Controls("L" & k & "_i").ForeColor = IIf(n = 0, uiGris, uiOrange)
    Next k
End Sub

' Clic sur un lot (cClicLigne)
Public Sub LigneCliquee(ByVal liste As String, ByVal index As Long)
    If liste <> "L" Or index = lotSel Then Exit Sub
    lotSel = index
    MajListeLots
    If Not vueTableau Then ConstruireDetail
End Sub

' -----------------------------------------------------------------------------
' Détail du lot choisi, pour le thème choisi (droite)
' -----------------------------------------------------------------------------
Private Sub ConstruireDetail()
    If fraDet Is Nothing Then Exit Sub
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
End Sub

Private Function LargeurUtile() As Single
    LargeurUtile = UIBorne(fraDet.InsideWidth - 2 * M - 20, 300, 1200)
End Function

Private Sub ConstruireChamps()
    Dim i As Long, wI As Single, c As Object, h As cChampLot, objet As String, coul As Long, sousTitre As String
    wI = LargeurUtile()
    objet = Valeur(lotSel, 1)
    UILbl fraDet, "lblLot", "Lot " & lotSel & IIf(objet = "", "", "  ·  " & objet), M, 8, wI, UILigneH(2), True, 2
    yDebut = 8 + UILigneH(2) + 14
    For i = 1 To nF
        If fTheme(i) = themeSel Then
            Select Case fGenre(i)
                Case "R": coul = uiBleuStatut
                    sousTitre = "Réponse générale de l'Élaboration (" & fId(i) & "), modifiable pour ce lot"
                Case "V": coul = uiOrange
                    sousTitre = "Question " & fId(i) & " de l'Élaboration : à préciser pour chaque lot"
                Case "C": coul = uiGris: sousTitre = "Calcul automatique"
                Case Else: coul = uiGris: sousTitre = "Propre au lot"
            End Select
            Set c = UIFond(fraDet, "F" & i & "_barre", M, 0, 4, 10, coul): c.Tag = i & ";0;B"
            If fGenre(i) = "M" Then
                Set c = UILbl(fraDet, "F" & i & "_lib", fLib(i), M + 12, 0, wI - 12, 2 * LH, False, -1, uiGris)
                c.Font.Italic = True: c.Tag = i & ";0;"
            Else
                Set c = UILbl(fraDet, "F" & i & "_lib", fLib(i), M + 12, 0, wI - 12, LH, True): c.Tag = i & ";0;"
                Set c = UILbl(fraDet, "F" & i & "_st", sousTitre, M + 12, 0, wI - 12, LH, False, -2, coul)
                c.Tag = i & ";" & Pos(LH + 2) & ";"
                Set h = New cChampLot
                Set h.Formulaire = Me: h.Index = i
                Select Case fGenre(i)
                    Case "R"
                        Set c = UILbl(fraDet, "F" & i & "_gen", "Réponse générale : " & fGeneral(i), M + 12, 0, wI - 210, 2 * LH)
                        c.Tag = i & ";" & Pos(2 * LH + 6) & ";"
                        Set c = UICtl(fraDet, "Forms.CheckBox.1", "F" & i & "_chk", M + wI - 190, 0, 190, LH + 4)
                        c.Caption = "Différent pour ce lot": c.BackStyle = 0
                        c.Value = EstDifferent(lotSel, i)
                        c.Tag = i & ";" & Pos(2 * LH + 4) & ";"
                        Set h.Chk = c
                        Set c = Saisie(i, wI)
                        c.Tag = i & ";" & Pos(4 * LH + 10) & ";D"
                    Case "C"
                        Set c = UILbl(fraDet, "F" & i & "_val", Calcul(lotSel, i), M + 12, 0, wI - 12, LH, True)
                        c.Tag = i & ";" & Pos(2 * LH + 6) & ";"
                    Case Else
                        Set c = Saisie(i, wI)
                        c.Tag = i & ";" & Pos(2 * LH + 6) & ";"
                End Select
                If fGenre(i) <> "C" Then
                    If TypeName(c) = "ComboBox" Then Set h.Cbo = c Else Set h.Txt = c
                End If
                champs.Add h
            End If
            Set c = UIFond(fraDet, "F" & i & "_sep", M, 0, wI, 1, uiLigne): c.Tag = i & ";S;"
        End If
    Next i
    UILbl fraDet, "lblMasques", "", M + 12, 0, wI - 12, LH, False, -1, uiGris
End Sub

' Écart vertical d'un contrôle dans sa ligne, écrit avec un point (relu par Val)
Private Function Pos(ByVal dy As Single) As String
    Pos = Trim$(Str$(dy))
End Function

' Zone de saisie du lot : liste si la question a des choix, sinon texte
Private Function Saisie(ByVal i As Long, ByVal wI As Single) As Object
    Dim c As Object, v As String
    v = Valeur(lotSel, i)
    If fGenre(i) = "R" And Not EstDifferent(lotSel, i) Then v = fGeneral(i)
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

Private Function HauteurChamp(ByVal i As Long, ByVal different As Boolean) As Single
    Select Case fGenre(i)
        Case "R": HauteurChamp = 4 * LH + 8 + IIf(different, LH + 16, 0)
        Case "C": HauteurChamp = 3 * LH + 10
        Case "M": HauteurChamp = 2 * LH + 4
        Case Else: HauteurChamp = 3 * LH + 18
    End Select
End Function

' Place les champs du thème : masque ceux dont la condition n'est pas remplie pour
' le lot, et la zone de saisie d'une réponse générale non différenciée. Les
' contrôles sont déplacés ou masqués, jamais supprimés (ils peuvent être à
' l'origine de l'événement en cours).
Private Sub Placer()
    Dim c As Object, p As Variant, i As Long, y As Single, vis As Boolean, nMasques As Long, conditions As String
    Dim tops() As Single, visibles() As Boolean, diffs() As Boolean
    ReDim tops(1 To nF): ReDim visibles(1 To nF): ReDim diffs(1 To nF)
    y = yDebut
    For i = 1 To nF
        If fTheme(i) = themeSel Then
            visibles(i) = ChampVisible(lotSel, i)
            diffs(i) = EstDifferent(lotSel, i)
            If visibles(i) Then
                tops(i) = y
                y = y + HauteurChamp(i, diffs(i)) + 12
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
            vis = visibles(i)
            If p(2) = "D" Then vis = vis And diffs(i)
            c.Visible = vis
            If p(1) = "S" Then
                c.Top = tops(i) + HauteurChamp(i, diffs(i)) + 4
            Else
                c.Top = tops(i) + Val(p(1))
            End If
            If p(2) = "B" Then
                c.Height = HauteurChamp(i, diffs(i))
                If fGenre(i) = "R" Then c.BackColor = IIf(Ecart(lotSel, i), uiOrangeVif, uiBleuStatut)
            End If
        End If
    Next c
    With fraDet.Controls("lblMasques")
        .Top = y
        .Visible = (nMasques > 0)
        .Caption = nMasques & " champ" & IIf(nMasques > 1, "s", "") & " non affiché" & IIf(nMasques > 1, "s", "") & _
                   " pour ce lot : non concerné" & IIf(nMasques > 1, "s", "") & " au regard de la réponse à " & conditions & "."
    End With
    fraDet.ScrollHeight = y + LH + 24
End Sub

' Événement d'un champ (cChampLot)
Public Sub ChampModifie(ByVal i As Long, ByVal quoi As String)
    Dim cle As String, ctl As Object
    If chargement Then Exit Sub
    cle = lotSel & "|" & i
    Set ctl = fraDet.Controls("F" & i & "_in")
    If quoi = "chk" Then
        diff(cle) = CBool(fraDet.Controls("F" & i & "_chk").Value)
        If diff(cle) And Not vals.Exists(cle) Then vals(cle) = fGeneral(i)
        chargement = True
        ctl.Value = IIf(diff(cle), vals(cle), fGeneral(i))
        chargement = False
    Else
        vals(cle) = CStr(ctl.Value)
    End If
    MajCalculs
    Placer
    MajListeLots
    If i = 1 Then fraDet.Controls("lblLot").Caption = "Lot " & lotSel & IIf(Valeur(lotSel, 1) = "", "", "  ·  " & Valeur(lotSel, 1))
End Sub

Private Sub MajCalculs()
    Dim i As Long
    On Error Resume Next
    For i = 1 To nF
        If fTheme(i) = themeSel And fGenre(i) = "C" Then fraDet.Controls("F" & i & "_val").Caption = Calcul(lotSel, i)
    Next i
End Sub

' Vue tableau : tous les lots côte à côte pour le thème choisi (lecture seule)
Private Sub ConstruireTableau()
    Dim lst As Object, i As Long, k As Long, wI As Single, wCol As Single, larg As String, v As String, c As Object
    wI = LargeurUtile()
    Set c = UILbl(fraDet, "lblTab", "Vue d'ensemble du thème « " & Split(THEMES, ";")(themeSel) & " ». " & _
                  "« (différent) » : réponse différente de l'Élaboration. Pour modifier un lot : « Vue par lot ».", _
                  M, 8, wI, 2 * LH, False, -1, uiGris)
    wCol = UIBorne((wI - 230) / nLots, 90, 400)
    larg = "230 pt"
    For k = 1 To nLots
        larg = larg & ";" & CLng(wCol) & " pt"
    Next k
    Set lst = UIListe(fraDet, "lstTab", M, 8 + 2 * LH + 8, wI, fraDet.InsideHeight - (2 * LH + 32), larg)
    lst.AddItem "CHAMP"
    For k = 1 To nLots
        lst.List(0, k) = UCase$("Lot " & k)
    Next k
    For i = 1 To nF
        If fTheme(i) = themeSel And fGenre(i) <> "M" Then
            lst.AddItem fLib(i)
            For k = 1 To nLots
                If Not ChampVisible(k, i) Then
                    v = "(non concerné)"
                Else
                    v = Valeur(k, i)
                    If Ecart(k, i) Then v = v & "  (différent)"
                End If
                lst.List(lst.ListCount - 1, k) = v
            Next k
        End If
    Next i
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
    lotSel = nLots
    ConstruireListeLots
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
    If lotSel > nLots Then lotSel = nLots
    ConstruireListeLots
    ConstruireDetail
End Sub

Private Sub btnFermer_Click()
    Unload Me
End Sub

' Les objets d'événements (cClicLigne, cChampLot) gardent une référence aux
' contrôles et au formulaire : on les libère avant d'effacer un cadre (sinon
' Controls.Clear échoue), et à la fermeture
Private Sub LibererLots()
    Dim i As Long
    If lignes Is Nothing Then Exit Sub
    For i = lignes.Count To 1 Step -1
        Set lignes(i).Formulaire = Nothing
        Set lignes(i).Zone = Nothing
        lignes.Remove i
    Next i
End Sub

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
    LibererLots
End Sub
