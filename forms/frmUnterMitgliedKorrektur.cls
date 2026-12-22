Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database


Private Sub Form_Load()
    On Error GoTo ErrorHandler

    ' RecordSource auf leere Abfrage setzen
    Me.RecordSource = "SELECT * FROM tbl_Mitglieder WHERE 1=0"

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in Form_Load: " & Err.Description, vbCritical
End Sub

Private Sub cmdSuchen_Click()
    On Error GoTo ErrorHandler

    Dim suchText As String
    suchText = Trim(Me.txtSucheMitgliedsnummer.value)

    If suchText = "" Then
        MsgBox "Bitte Mitgliedsnummer eingeben!", vbExclamation
        Me.txtSucheMitgliedsnummer.SetFocus
        Exit Sub
    End If

    ' Formular filtern
    Me.RecordSource = "SELECT * FROM tbl_Mitglieder WHERE Mitgliedsnummer = '" & suchText & "'"
    Me.Requery

    ' Überprüfen, ob Datensatz gefunden wurde
    If Me.RecordsetClone.recordCount = 0 Then
        MsgBox "Mitgliedsnummer nicht gefunden!", vbExclamation
        Me.RecordSource = "SELECT * FROM tbl_Mitglieder WHERE 1=0"
        Me.Requery
        Me.txtSucheMitgliedsnummer.SetFocus
    Else
        MsgBox "Mitglied gefunden!", vbInformation
    End If

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in cmdSuchen_Click: " & Err.Description, vbCritical
End Sub

Private Sub cmdSpeichern_Click()
    On Error GoTo ErrorHandler

    ' Überprüfen, ob ein Datensatz geladen ist
    If Me.RecordsetClone.recordCount = 0 Then
        MsgBox "Bitte zuerst ein Mitglied suchen!", vbExclamation
        Exit Sub
    End If

    ' Pflichtfelder prüfen
    If IsNull(Me.txtGeburtstag.value) Or Me.txtGeburtstag.value = "" Then
        MsgBox "Geburtstag erforderlich!", vbExclamation
        Me.txtGeburtstag.SetFocus
        Exit Sub
    End If

    If IsNull(Me.cmbGeschlecht.value) Or Me.cmbGeschlecht.value = "" Then
        MsgBox "Geschlecht erforderlich!", vbExclamation
        Me.cmbGeschlecht.SetFocus
        Exit Sub
    End If

    If IsNull(Me.txtEintrittsdatum.value) Or Me.txtEintrittsdatum.value = "" Then
        MsgBox "Eintrittsdatum erforderlich!", vbExclamation
        Me.txtEintrittsdatum.SetFocus
        Exit Sub
    End If

    ' Speichern
    If Me.Dirty Then
        Me.Dirty = False
        DoCmd.RunCommand acCmdSaveRecord
    End If

    MsgBox "Änderungen gespeichert!", vbInformation

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in cmdSpeichern_Click: " & Err.Description, vbCritical
End Sub

Private Sub cmdZurück_Click()
    On Error GoTo ErrorHandler

    If Me.Dirty Then
        If MsgBox("Änderungen speichern?", vbQuestion + vbYesNo) = vbYes Then
            DoCmd.RunCommand acCmdSaveRecord
        End If
    End If

    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "frmMitgliedsdatenÄndern"

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in cmdZurück_Click: " & Err.Description, vbCritical
End Sub
