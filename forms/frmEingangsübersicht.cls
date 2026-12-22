Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

' Globale Variablen
Dim currentPage As Integer
Dim recordsPerPage As Integer
Dim zuwendungsartFilter As String
Dim statusFilter As String

Private Sub Form_Load()
    On Error GoTo ErrorHandler

    ' Initialisierung
    recordsPerPage = 10
    currentPage = 1
    zuwendungsartFilter = ""
    statusFilter = ""

    ' Erste Seite anzeigen
    ShowPage

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in Form_Load: " & Err.Description, vbCritical
End Sub

Private Sub ShowPage()
    On Error GoTo ErrorHandler

    Dim sql As String
    Dim whereClause As String
    Dim startRecord As Integer

    ' Berechne Startsatz
    startRecord = (currentPage - 1) * recordsPerPage

    ' WHERE-Klausel zusammenstellen
    whereClause = ""

    If zuwendungsartFilter <> "" Then
        whereClause = whereClause & "[Zuwendungsart]='" & zuwendungsartFilter & "'"
    End If

    If statusFilter <> "" Then
        If whereClause <> "" Then
            whereClause = whereClause & " AND [Status]='" & statusFilter & "'"
        Else
            whereClause = "[Status]='" & statusFilter & "'"
        End If
    End If

    ' SQL-Abfrage
    sql = "SELECT Betrag, Eingangsdatum, Zuwendungsart, Status FROM tbl_Zuwendungen"

    If whereClause <> "" Then
        sql = sql & " WHERE " & whereClause
    End If

    sql = sql & " ORDER BY Eingangsdatum DESC"

    ' Datenquelle aktualisieren
    Me.RecordSource = sql
    Me.Requery

    ' Seitenzahl aktualisieren
    Me.txtSeite = "Seite " & currentPage

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in ShowPage: " & Err.Description, vbCritical
End Sub

' Bestehende Zuwendungsart-Filter
Private Sub cmdNurBeiträge_Click()
    On Error GoTo ErrorHandler
    zuwendungsartFilter = "Beitrag"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdNurSpenden_Click()
    On Error GoTo ErrorHandler
    zuwendungsartFilter = "Spende"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdNurZweckzuwendungen_Click()
    On Error GoTo ErrorHandler
    zuwendungsartFilter = "Zweckzuwendung"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdAlle_Click()
    On Error GoTo ErrorHandler
    zuwendungsartFilter = ""
    statusFilter = ""
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

' Neue Status-Filter
Private Sub cmdErfasst_Click()
    On Error GoTo ErrorHandler
    statusFilter = "Erfasst"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdNachAnforderung_Click()
    On Error GoTo ErrorHandler
    statusFilter = "Eingang nach Anforderung"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdBeiDauerauftrag_Click()
    On Error GoTo ErrorHandler
    statusFilter = "Eingang bei Dauerauftrag"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdBeiEinzug_Click()
    On Error GoTo ErrorHandler
    statusFilter = "Eingang bei Einzug"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdOhneAnforderung_Click()
    On Error GoTo ErrorHandler
    statusFilter = "Eingang ohne Anforderung"
    currentPage = 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

' Navigation
Private Sub cmdVorwärts_Click()
    On Error GoTo ErrorHandler
    currentPage = currentPage + 1
    ShowPage
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdRückwärts_Click()
    On Error GoTo ErrorHandler
    If currentPage > 1 Then
        currentPage = currentPage - 1
        ShowPage
    Else
        MsgBox "Sie befinden sich bereits auf der ersten Seite!", vbInformation
    End If
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub

Private Sub cmdZurück_Click()
    On Error GoTo ErrorHandler
    DoCmd.Close acForm, Me.Name
    DoCmd.OpenForm "frmBeitragZuwendung"
    Exit Sub
ErrorHandler:
    MsgBox "Fehler: " & Err.Description, vbCritical
End Sub
