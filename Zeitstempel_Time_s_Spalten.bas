Sub Zeitstempel_Time_s_Spalten()
    Dim suchBegriff As String
    Dim foundCell As Range
    Dim ersteAdresse As String
    Dim spalte As Integer
    Dim letzteZeile As Long
    Dim i As Long
    Dim zelle As Range
    Dim gesamt As String
    Dim teile() As String, d() As String, zeitKomponenten() As String
    Dim monat As Integer, tag As Integer, jahr As Integer
    Dim stunde As Integer, minute As Integer
    Dim minMitPunkt As String
    Dim datumZeitWert As Date
    
    suchBegriff = "Time_s_*"   ' Alle Überschriften, die mit "Time_s_" beginnen
    
    ' Suche starten in Zeile 1 über die gesamte Zeile
    On Error Resume Next
    Set foundCell = Rows(1).Find(What:=suchBegriff, LookAt:=xlPart, MatchCase:=False)
    On Error GoTo 0
    
    If foundCell Is Nothing Then
        MsgBox "Keine Spalte mit 'Time_s_' in Zeile 1 gefunden."
        Exit Sub
    End If
    
    ersteAdresse = foundCell.Address
    
    Do
        ' Spaltennummer der gefundenen Zelle
        spalte = foundCell.Column
        
        ' Letzte belegte Zeile in dieser Spalte ermitteln
        letzteZeile = Cells(Rows.Count, spalte).End(xlUp).Row
        
        ' Alle Zellen ab Zeile 2 bearbeiten
        For i = 2 To letzteZeile
            Set zelle = Cells(i, spalte)
            If zelle.Value <> "" Then
                gesamt = Trim(zelle.Value)
                
                On Error Resume Next
                teile = Split(gesamt, " ")
                If UBound(teile) < 1 Then GoTo Weiter
                
                d = Split(teile(0), "/")
                If UBound(d) < 2 Then GoTo Weiter
                monat = CInt(d(0))
                tag = CInt(d(1))
                jahr = CInt(d(2))
                
                zeitKomponenten = Split(teile(1), ":")
                If UBound(zeitKomponenten) < 1 Then GoTo Weiter
                stunde = CInt(zeitKomponenten(0))
                minMitPunkt = zeitKomponenten(1)
                
                If InStr(minMitPunkt, ".") > 0 Then
                    minute = CInt(Left(minMitPunkt, InStr(minMitPunkt, ".") - 1))
                Else
                    minute = CInt(minMitPunkt)
                End If
                
                datumZeitWert = DateSerial(jahr, monat, tag) + TimeSerial(stunde, minute, 0)
                
                zelle.Value = datumZeitWert
                zelle.NumberFormat = "yyyy-mm-dd hh:mm"
                
Weiter:
                On Error GoTo 0
            End If
        Next i
        
        ' Nächste Fundstelle suchen
        Set foundCell = Rows(1).FindNext(foundCell)
    Loop While Not foundCell Is Nothing And foundCell.Address <> ersteAdresse
    
    MsgBox "Alle Spalten mit 'Time_s_' wurden umgewandelt."
End Sub