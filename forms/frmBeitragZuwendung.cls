Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub optEingangsübersicht_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmEingangsübersicht"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optGesamtbetrag_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmGesamtbetrag"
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
