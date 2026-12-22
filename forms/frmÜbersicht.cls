Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub optMitglied_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmMitgliedBearbeiten"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optBeitrag_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmBeitragZuwendung"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optAbfragen_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmAbfragen"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optBerichte_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmBerichte"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub optSonstiges_Click()
    On Error GoTo ErrorHandler
    DoCmd.OpenForm "frmSonstiges"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub
