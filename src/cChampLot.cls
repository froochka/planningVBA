Option Explicit

' =============================================================================
' Un champ de l'écran « Détail des lots » (frmLots, maquette du 28/12/2026).
' Les contrôles sont créés par code : cette classe relaie leurs événements au
' formulaire (ChampModifie).
' =============================================================================

Public WithEvents Chk As MSForms.CheckBox       ' « Différent pour ce lot »
Public WithEvents Cbo As MSForms.ComboBox       ' valeur choisie dans une liste
Public WithEvents Txt As MSForms.TextBox        ' valeur saisie
Public Formulaire As Object
Public Index As Long                            ' numéro du champ

Private Sub Chk_Click()
    Formulaire.ChampModifie Index, "chk"
End Sub

Private Sub Cbo_Change()
    Formulaire.ChampModifie Index, "val"
End Sub

Private Sub Txt_Change()
    Formulaire.ChampModifie Index, "val"
End Sub
