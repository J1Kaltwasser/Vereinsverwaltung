Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Form_Load()
    On Error GoTo ErrorHandler

    ' Wertlisten füllen
    Me.lstMitgliedsgruppe.RowSourceType = "Table/Query"
    Me.lstMitgliedsgruppe.RowSource = "SELECT Mitgliedsgruppe FROM tbl_Mitgliedsgruppen WHERE IsAktiv = True ORDER BY SortOrder;"
    Me.lstMitgliedstyp.RowSourceType = "Table/Query"
    Me.lstMitgliedstyp.RowSource = "SELECT Mitgliedstyp FROM tbl_Mitgliedstypen WHERE IsAktiv = True ORDER BY Mitgliedstyp;"
    Me.lstGeschlecht.RowSourceType = "Table/Query"
    Me.lstGeschlecht.RowSource = "SELECT Geschlecht FROM tbl_Geschlecht WHERE IsAktiv = True ORDER BY Geschlecht;"

    ' Nur Neuanlage: bestehende Datensätze nicht bearbeiten
    Me.DataEntry = True
    Me.AllowEdits = True
    Me.AllowDeletions = False

    DoCmd.GoToRecord , , acNewRec
    Exit Sub
ErrorHandler:
    MsgBox "Fehler in Form_Load: " & Err.Description, vbCritical
End Sub

Private Sub Form_BeforeUpdate(Cancel As Integer)
    On Error GoTo ErrorHandler

    ' Mitgliedsnummer
    If Len(Trim(Me.Mitgliedsnummer & "")) = 0 Then
        MsgBox "Mitgliedsnummer ist erforderlich!", vbExclamation
        Cancel = True
        Exit Sub
    End If

    ' Pflichtfelder Gruppe und Typ
    If IsNull(Me.lstMitgliedsgruppe) Or IsNull(Me.lstMitgliedstyp) Then
        MsgBox "Mitgliedsgruppe und Mitgliedstyp sind Pflichtfelder!", vbExclamation
        Cancel = True
        Exit Sub
    End If

    ' Geschlecht nur Pflicht bei Privatpersonen
    If Me.lstMitgliedsgruppe = "Privatpersonen" And IsNull(Me.lstGeschlecht) Then
        MsgBox "Bei Privatpersonen ist das Geschlecht erforderlich!", vbExclamation
        Cancel = True
        Exit Sub
    End If

    ' Mindestbeitrag 30,00 €
    If Nz(Me.Beitrag, 0) < 30 Then
        MsgBox "Der Beitrag muss mindestens 30,00 € betragen!", vbExclamation
        Cancel = True
        Exit Sub
    End If

    ' E-Mail-Prüfung
    If Len(Trim(Me.Email & "")) > 0 Then
        If InStr(Me.Email, "@") = 0 Then
            MsgBox "Die E-Mail-Adresse muss das Zeichen '@' enthalten!", vbExclamation
            Cancel = True
            Exit Sub
        End If
    End If

    Exit Sub
ErrorHandler:
    MsgBox "Fehler bei der Prüfung: " & Err.Description, vbCritical
    Cancel = True
End Sub

Private Sub cmdSpeichern_Click()
    On Error GoTo ErrorHandler

    If Me.Dirty Then DoCmd.RunCommand acCmdSaveRecord

    If Nz(DCount("*", "tbl_Mitglied_Adressen", "MitgliedID=" & Me.MitgliedID), 0) = 0 Then
        MsgBox "Bitte mindestens eine Adresse erfassen (Schaltfläche 'Adresse erfassen')!", vbExclamation
        Exit Sub
    End If

    MsgBox "Mitglied gespeichert!", vbInformation
    DoCmd.GoToRecord , , acNewRec
    Exit Sub
ErrorHandler:
    MsgBox "Fehler beim Speichern: " & Err.Description, vbCritical
End Sub

Private Sub cmdAdressen_Click()
    On Error GoTo ErrorHandler

    If Me.Dirty Then DoCmd.RunCommand acCmdSaveRecord
    If IsNull(Me.MitgliedID) Then
        MsgBox "Bitte zuerst das Mitglied speichern.", vbExclamation
        Exit Sub
    End If
    Me.subfrmMitgliedAdressen.SetFocus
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

Private Sub Email_BeforeUpdate(Cancel As Integer)
    On Error GoTo ErrorHandler
    If Len(Trim(Me.Email & "")) > 0 Then
        If InStr(Me.Email, "@") = 0 Then
            MsgBox "Die E-Mail-Adresse muss das Zeichen '@' enthalten!", vbExclamation
            Cancel = True
        End If
    End If
    Exit Sub
ErrorHandler:
    MsgBox "Fehler bei der E-Mail-Prüfung: " & Err.Description, vbCritical
End Sub
