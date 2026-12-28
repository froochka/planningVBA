Option Explicit

' =============================================================================
' Maquette de l'écran « Détail des lots » (28/12/2026), pour validation de
' l'interface avec le CDP. Données d'exemple : rien n'est lu ni enregistré dans
' un DCO, l'écran n'est relié ni au moteur ni à la page « Démarrer ».
'
'   Alt+F8 > MaquetteDetailLots
'
' Le formulaire vide « frmLots » doit exister : macro CreerFormulairesSGO, puis
' ImporterVBA pour y mettre son code.
' =============================================================================

Public Sub MaquetteDetailLots()
    Dim f As Object
    On Error GoTo absent
    UIInit
    Set f = VBA.UserForms.Add("frmLots")              ' liaison tardive : pas d'erreur de compilation si absent
    On Error GoTo 0
    f.Show
    Exit Sub
absent:
    MsgBox "L'écran « frmLots » n'existe pas encore dans ce classeur." & vbCrLf & vbCrLf & _
           "Lancez la macro CreerFormulairesSGO, puis ImporterVBA, puis relancez MaquetteDetailLots.", _
           vbExclamation, "DCO"
End Sub
