Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Compare Database

Private Sub cmdDatum_Click()
    On Error GoTo ErrorHandler

    ' Datum eingeben
    Dim datum As Date
    datum = InputBox("Geben Sie ein Datum ein (TT.MM.JJJJ):", "Datum eingeben")

    If datum = "" Then
        Exit Sub
    End If

    ' Filter anwenden
    Me.Filter = "[Eingangsdatum] = #" & Format(datum, "yyyy-mm-dd") & "#"
    Me.FilterOn = True
    Me.Requery

    MsgBox "Filter: Zuwendungen am " & Format(datum, "TT.MM.JJJJ"), vbInformation

    Exit Sub

ErrorHandler:
    MsgBox "Fehler in cmdDatum_Click: " & Err.Description, vbCritical
End Sub
