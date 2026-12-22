Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub optNeuMitglied_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmMitglieder", acNormal, , , acFormAdd
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optÄndern_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmMitgliedsdatenÄndern"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optBeenden_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmMitgliedschaftBeenden"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdZurück_Click()
    On Error GoTo ErrorHandler
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "frmÜbersicht"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub
