Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub OeffneAbfrage(ByVal abfrageName As String)
    On Error GoTo ErrorHandler
    DoCmd.OpenQuery abfrageName, acViewNormal
    Exit Sub
ErrorHandler:
    MsgBox "Fehler beim Öffnen von " & abfrageName & ": " & Err.Description, vbCritical
End Sub

Private Sub optAktiveMitglieder_Click()
    OeffneAbfrage "qry_Aktive_Mitglieder"
End Sub

Private Sub optAusgetreten_Click()
    OeffneAbfrage "qry_Ausgetreten_Mitglieder"
End Sub

Private Sub optGekuendigt_Click()
    OeffneAbfrage "qry_Mitglieder_Gekündigt"
End Sub

Private Sub optBeitraegeNachJahr_Click()
    OeffneAbfrage "qry_Beiträge_Nach_Jahr"
End Sub

Private Sub optBeitraegeOffen_Click()
    OeffneAbfrage "qry_Beiträge_Offen"
End Sub

Private Sub optBeitraegeBezahlt_Click()
    OeffneAbfrage "qry_Beiträge_Bezahlt"
End Sub

Private Sub optNachMitgliedsgruppe_Click()
    OeffneAbfrage "qry_Mitglieder_Nach_Mitgliedsgruppe"
End Sub

Private Sub optJahresstatistik_Click()
    OeffneAbfrage "qry_Jahresstatistik"
End Sub

Private Sub cmdZurück_Click()
    On Error GoTo ErrorHandler
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "frmÜbersicht"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub
