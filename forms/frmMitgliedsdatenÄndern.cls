Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub optDatenÄndern_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmUnterMitgliedÄndern"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optDatenKorrektur_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmUnterMitgliedKorrektur"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdZurück_Click()
    On Error GoTo ErrorHandler
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "frmMitgliedBearbeiten"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub
