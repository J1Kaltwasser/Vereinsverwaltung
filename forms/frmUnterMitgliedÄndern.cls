Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Form_Load()
    On Error GoTo ErrorHandler

    ' RecordSource auf leere Abfrage setzen (behält die Feldstruktur)
    Me.RecordSource = "SELECT * FROM tbl_Mitglieder WHERE 1=0"

    ' Komboboxen füllen
    Me.cmbMitgliedsgruppe.RowSource = "SELECT Mitgliedsgruppe FROM tbl_Mitgliedsgruppen WHERE IsAktiv = TRUE ORDER BY SortOrder"
    Me.cmbMitgliedstyp.RowSource = "SELECT Mitgliedstyp FROM tbl_Mitgliedstypen WHERE IsAktiv = TRUE ORDER BY Mitgliedstyp"
    Me.cmbStatus.RowSource = "Aktiv;Inaktiv;Ausgeschieden"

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
        Me.RecordSource = "SELECT * FROM tbl_Mitglieder WHERE 1=0"  ' WICHTIG: Nicht ""!
        Me.Requery
        Me.txtSucheMitgliedsnummer.SetFocus
    Else
        MsgBox "Mitglied gefunden!", vbInformation

        ' Subform requerieren
        DoCmd.Requery Me.subfrmAdressen.Name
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
    If Len(Trim(Me.txtVorname.value)) = 0 Then
        MsgBox "Vorname erforderlich!", vbExclamation
        Me.txtVorname.SetFocus
        Exit Sub
    End If

    If Len(Trim(Me.txtNachname_Name.value)) = 0 Then
        MsgBox "Nachname erforderlich!", vbExclamation
        Me.txtNachname_Name.SetFocus
        Exit Sub
    End If

    ' Email validieren
    If Me.txtEmail.value <> "" Then
        If InStr(Me.txtEmail.value, "@") = 0 Then
            MsgBox "E-Mail-Adresse ungültig!", vbExclamation
            Me.txtEmail.SetFocus
            Exit Sub
        End If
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

Private Sub txtEmail_BeforeUpdate(Cancel As Integer)
    If Me.txtEmail.value <> "" Then
        If InStr(Me.txtEmail.value, "@") = 0 Then
            MsgBox "E-Mail-Adresse ungültig!", vbExclamation
            Cancel = True
        End If
    End If
End Sub

Private Sub txtTelefon_BeforeUpdate(Cancel As Integer)
    If Me.txtTelefon.value <> "" Then
        If Len(Replace(Me.txtTelefon.value, " ", "")) < 7 Then
            MsgBox "Telefonnummer ungültig!", vbExclamation
            Cancel = True
        End If
    End If
End Sub
