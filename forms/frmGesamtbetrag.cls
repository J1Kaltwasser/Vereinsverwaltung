Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub Form_Load()
    On Error GoTo ErrorHandler

    ' Felder leeren
    Forms!frmGesamtbetrag.Kategorie = ""
    Forms!frmGesamtbetrag.Jahr = ""
    Forms!frmGesamtbetrag.txtGesamtbetrag = ""


    Exit Sub

ErrorHandler:
    MsgBox "Fehler in Form_Load: " & Err.Description, vbCritical
End Sub


Private Sub cmdBerechnenGesamtbetrag_Click()
    On Error GoTo ErrorHandler

    ' Felder überprüfen
    If IsNull(Forms!frmGesamtbetrag.Kategorie) Or Forms!frmGesamtbetrag.Kategorie = "" Then
        MsgBox "Kategorie erforderlich!", vbExclamation
        Forms!frmGesamtbetrag.Kategorie.SetFocus
        Exit Sub
    End If

    If IsNull(Forms!frmGesamtbetrag.Jahr) Or Forms!frmGesamtbetrag.Jahr = "" Then
        MsgBox "Jahr erforderlich!", vbExclamation
        Forms!frmGesamtbetrag.Jahr.SetFocus
        Exit Sub
    End If

    ' SQL-Abfrage erstellen
    Dim sql As String
    sql = "SELECT SUM(Betrag) AS Gesamtbetrag FROM tbl_Zuwendungen WHERE Zuwendungsart='" & Forms!frmGesamtbetrag.Kategorie & "' AND Year(Eingangsdatum)=" & Forms!frmGesamtbetrag.Jahr

    ' Datensatz ausführen und Ergebnis anzeigen
    Dim rs As DAO.Recordset
    Set rs = CurrentDb.OpenRecordset(sql)

    If Not rs.EOF Then
        If Not IsNull(rs("Gesamtbetrag")) Then
            Forms!frmGesamtbetrag.txtGesamtbetrag.value = rs("Gesamtbetrag")
            MsgBox "Gesamtbetrag für " & Forms!frmGesamtbetrag.Kategorie & " im Jahr " & Forms!frmGesamtbetrag.Jahr & " ist: " & Format(rs("Gesamtbetrag"), "#,##0.00 €"), vbInformation
        Else
            Forms!frmGesamtbetrag.txtGesamtbetrag.value = 0
            MsgBox "Kein Datensatz gefunden!", vbExclamation
        End If
    Else
        Forms!frmGesamtbetrag.txtGesamtbetrag.value = 0
        MsgBox "Kein Datensatz gefunden!", vbExclamation
    End If

    rs.Close
    Set rs = Nothing

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in cmdBerechnenGesamtbetrag_Click: " & Err.Description, vbCritical
End Sub

Private Sub cmdZurück_Click()
    On Error GoTo ErrorHandler
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "frmBeitragZuwendung"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub
