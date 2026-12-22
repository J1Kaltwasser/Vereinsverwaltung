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
    If IsNull(Me.lstStatus.value) Or Me.lstStatus.value = "" Then
        MsgBox "Status erforderlich!", vbExclamation
        Me.lstStatus.SetFocus
        Exit Sub
    End If

    ' Status darf nicht "Aktiv" sein
    If Me.lstStatus.value = "Aktiv" Then
        MsgBox "Status kann nicht 'Aktiv' sein, wenn Mitgliedschaft beendet wird!", vbExclamation
        Me.lstStatus.SetFocus
        Exit Sub
    End If

    ' Validierung für "Ausgetreten"
    If Me.lstStatus.value = "Ausgetreten" Then
        If IsNull(Me.txtAustrittsdatum.value) Or Me.txtAustrittsdatum.value = "" Then
            MsgBox "Bei Status 'Ausgetreten' ist das Austrittsdatum erforderlich!", vbExclamation
            Me.txtAustrittsdatum.SetFocus
            Exit Sub
        End If

        If IsNull(Me.lstAusscheidungsgrund.value) Or Me.lstAusscheidungsgrund.value = "" Then
            MsgBox "Bei Status 'Ausgetreten' ist der Ausscheidungsgrund erforderlich!", vbExclamation
            Me.lstAusscheidungsgrund.SetFocus
            Exit Sub
        End If

        ' Austrittsdatum darf nicht in der Zukunft liegen
        If Me.txtAustrittsdatum.value > Date Then
            MsgBox "Bei Status 'Ausgetreten' darf das Austrittsdatum nicht in der Zukunft liegen!" & vbCrLf & _
                   "Verwenden Sie Status 'Gekündigt' für zukünftige Austritte.", vbExclamation
            Me.txtAustrittsdatum.SetFocus
            Exit Sub
        End If

        ' Todesfall: Todesdatum = Austrittsdatum
        If Me.lstAusscheidungsgrund.value = "Todesfall" Then
            MsgBox "Im Todesfall ist das Todesdatum gleich dem Austrittsdatum.", vbInformation
        End If

        ' AktivBeiKündigung auf Nein setzen
        Me.AktivBeiKündigung.value = 0
    End If

    ' Validierung für "Gekündigt"
    If Me.lstStatus.value = "Gekündigt" Then
        If IsNull(Me.txtKündigungsdatum.value) Or Me.txtKündigungsdatum.value = "" Then
            MsgBox "Bei Status 'Gekündigt' ist das Kündigungsdatum erforderlich!", vbExclamation
            Me.txtKündigungsdatum.SetFocus
            Exit Sub
        End If

        If IsNull(Me.lstAusscheidungsgrund.value) Or Me.lstAusscheidungsgrund.value = "" Then
            MsgBox "Bei Status 'Gekündigt' ist der Ausscheidungsgrund erforderlich!", vbExclamation
            Me.lstAusscheidungsgrund.SetFocus
            Exit Sub
        End If

        ' Kündigungsdatum darf nicht in der Zukunft liegen
        If Me.txtKündigungsdatum.value > Date Then
            MsgBox "Das Kündigungsdatum kann nicht in der Zukunft liegen! Es muss heute oder früher sein.", vbExclamation
            Me.txtKündigungsdatum.SetFocus
            Exit Sub
        End If

        ' Austrittsdatum MUSS in der Zukunft liegen
        If IsNull(Me.txtAustrittsdatum.value) Or Me.txtAustrittsdatum.value = "" Then
            MsgBox "Bei Status 'Gekündigt' ist das (zukünftige) Austrittsdatum erforderlich!", vbExclamation
            Me.txtAustrittsdatum.SetFocus
            Exit Sub
        End If

        ' Austrittsdatum muss in der Zukunft liegen
        If Me.txtAustrittsdatum.value <= Date Then
            MsgBox "Bei Status 'Gekündigt' muss das Austrittsdatum in der Zukunft liegen!" & vbCrLf & _
                   "Das heutige Datum ist: " & Format(Date, "dd.mm.yyyy"), vbExclamation
            Me.txtAustrittsdatum.SetFocus
            Exit Sub
        End If

        ' NEUE RESTRIKTION: Austrittsdatum muss 31.12. eines Jahres sein
        If Day(Me.txtAustrittsdatum.value) <> 31 Or Month(Me.txtAustrittsdatum.value) <> 12 Then
            MsgBox "Kündigungen können nur zu einem Jahresende erfolgen!" & vbCrLf & _
                   "Das Austrittsdatum muss ein 31.12. sein.", vbExclamation
            Me.txtAustrittsdatum.SetFocus
            Exit Sub
        End If

        ' Austrittsdatum muss mindestens 6 Monate nach Kündigungsdatum liegen
        Dim mindestensAustrittsdatum As Date
        mindestensAustrittsdatum = DateAdd("m", 6, Me.txtKündigungsdatum.value)

        If Me.txtAustrittsdatum.value < mindestensAustrittsdatum Then
            MsgBox "Das Austrittsdatum muss mindestens 6 Monate nach dem Kündigungsdatum liegen!" & vbCrLf & _
                   "Kündigungsdatum: " & Format(Me.txtKündigungsdatum.value, "dd.mm.yyyy") & vbCrLf & _
                   "Frühestens Austrittsdatum: " & Format(mindestensAustrittsdatum, "dd.mm.yyyy"), vbExclamation
            Me.txtAustrittsdatum.SetFocus
            Exit Sub
        End If

        ' AktivBeiKündigung auf Ja setzen (Mitgliedschaft bleibt aktiv bis Austrittsdatum)
        Me.AktivBeiKündigung.value = 1
    End If

    ' Validierung für "Inaktiv"
    If Me.lstStatus.value = "Inaktiv" Then
        ' Inaktiv erfordert keine weiteren Daten
        Me.AktivBeiKündigung.value = 0
    End If

    ' Speichern
    If Me.Dirty Then
        Me.Dirty = False
        DoCmd.RunCommand acCmdSaveRecord
    End If

    MsgBox "Mitgliedschaft beendet und Änderungen gespeichert!", vbInformation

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
    DoCmd.OpenForm "frmMitgliedBearbeiten"

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in cmdZurück_Click: " & Err.Description, vbCritical
End Sub

Private Sub txtAustrittsdatum_BeforeUpdate(Cancel As Integer)
    On Error GoTo ErrorHandler

    If Me.txtAustrittsdatum.value <> "" Then
        If Not IsDate(Me.txtAustrittsdatum.value) Then
            MsgBox "Austrittsdatum muss ein gültiges Datum sein (z.B. 01.01.2024)!", vbExclamation
            Cancel = True
        End If
    End If

    Exit Sub
ErrorHandler:
    On Error Resume Next
End Sub

Private Sub txtKündigungsdatum_BeforeUpdate(Cancel As Integer)
    On Error GoTo ErrorHandler

    If Me.txtKündigungsdatum.value <> "" Then
        If Not IsDate(Me.txtKündigungsdatum.value) Then
            MsgBox "Kündigungsdatum muss ein gültiges Datum sein (z.B. 01.01.2024)!", vbExclamation
            Cancel = True
            Exit Sub
        End If

        ' Kündigungsdatum darf nicht in der Zukunft liegen
        If Me.txtKündigungsdatum.value > Date Then
            MsgBox "Das Kündigungsdatum kann nicht in der Zukunft liegen!", vbExclamation
            Cancel = True
        End If
    End If

    Exit Sub
ErrorHandler:
    On Error Resume Next
End Sub
