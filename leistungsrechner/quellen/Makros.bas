Option Explicit

' Alle Makros sind reine Bedienhilfen. Die Berechnung laeuft vollstaendig ueber Formeln.

Public Sub GeheZuPersonen()
    Springe "nav_Personen"
End Sub

Public Sub GeheZuUnterkunft()
    Springe "nav_Unterkunft"
End Sub

Public Sub GeheZuEinkommen()
    Springe "nav_Einkommen"
End Sub

Public Sub GeheZuAbzuege()
    Springe "nav_Abzuege"
End Sub

Public Sub GeheZuErgebnis()
    Springe "nav_Ergebnis"
End Sub

Private Sub Springe(ByVal Ziel As String)
    Dim z As Range
    Set z = ThisWorkbook.Names(Ziel).RefersToRange
    z.Worksheet.Activate
    If ActiveWindow.FreezePanes Then ActiveWindow.ScrollRow = z.Row - 1
    z.Select
End Sub

' Leert alle Eingabezellen (= nicht gesperrte Zellen) des Blatts Eingabe.
Public Sub NeuerFall()
    Dim ws As Worksheet, c As Range
    If MsgBox("Alle Eingaben löschen und einen neuen Fall beginnen?", _
              vbQuestion + vbYesNo + vbDefaultButton2, "Neuer Fall") <> vbYes Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Eingabe")
    On Error GoTo Ende
    Application.ScreenUpdating = False
    For Each c In ws.UsedRange.Cells
        If Not c.Locked Then
            If c.MergeArea.Cells(1, 1).Address = c.Address Then c.MergeArea.ClearContents
        End If
    Next c
    ws.Range("in_Monat").Value = DateSerial(Year(Date), Month(Date), 1)
    ws.Range("in_ErsteRolle").Value = "Antragsteller/in"
    ws.Activate
    ws.Range("in_Aktenzeichen").Select
Ende:
    Application.ScreenUpdating = True
    If Err.Number <> 0 Then MsgBox "Fehler: " & Err.Description, vbExclamation
End Sub

' Speichert das Ergebnisblatt als PDF.
Public Sub ErgebnisAlsPDF()
    Dim pfad As Variant
    pfad = Application.GetSaveAsFilename("Leistungsvergleich.pdf", "PDF (*.pdf), *.pdf")
    If VarType(pfad) = vbBoolean Then Exit Sub
    On Error GoTo Fehler
    ThisWorkbook.Worksheets("Ergebnis").ExportAsFixedFormat Type:=xlTypePDF, Filename:=CStr(pfad)
    MsgBox "PDF gespeichert.", vbInformation
    Exit Sub
Fehler:
    MsgBox "PDF konnte nicht gespeichert werden: " & Err.Description, vbExclamation
End Sub
