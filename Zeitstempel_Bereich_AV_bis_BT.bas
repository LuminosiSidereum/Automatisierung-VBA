Sub Zeitstempel_Bereich_AV_bis_BT()
    Dim startSpalte As Integer, endSpalte As Integer
    Dim letzteZeile As Long
    Dim i As Long, j As Integer
    Dim zelle As Range
    Dim gesamt As String
    Dim teile() As String, d() As String, zeitKomponenten() As String
    Dim monat As Integer, tag As Integer, jahr As Integer
    Dim stunde As Integer, minute As Integer
    Dim minMitPunkt As String
    Dim datumZeitWert As Date
    
    ' Spaltennummern: AV = 48, BT = 71
    startSpalte = 48
    endSpalte = 71
    
    ' Letzte Zeile im gesamten Blatt ermitteln (um den Bereich einzugrenzen)
    letzteZeile = Cells(Rows.Count, startSpalte).End(xlUp).Row
    
    ' Über alle relevanten Spalten und Zeilen iterieren
    For j = startSpalte To endSpalte
        For i = 2 To letzteZeile   ' Beginn in Zeile 2 (angenommen Zeile 1 = Überschrift)
            Set zelle = Cells(i, j)
            If zelle.Value <> "" Then
                gesamt = Trim(zelle.Value)
                
                On Error Resume Next
                ' Datum und Uhrzeit trennen
                teile = Split(gesamt, " ")
                If UBound(teile) < 1 Then GoTo Weiter
                
                ' Datumsteil: MM/TT/JJJJ
                d = Split(teile(0), "/")
                If UBound(d) < 2 Then GoTo Weiter
                monat = CInt(d(0))
                tag = CInt(d(1))
                jahr = CInt(d(2))
                
                ' Uhrzeit: hh:mm.xxxx
                zeitKomponenten = Split(teile(1), ":")
                If UBound(zeitKomponenten) < 1 Then GoTo Weiter
                stunde = CInt(zeitKomponenten(0))
                minMitPunkt = zeitKomponenten(1)
                
                ' Minuten vor dem Punkt extrahieren
                If InStr(minMitPunkt, ".") > 0 Then
                    minute = CInt(Left(minMitPunkt, InStr(minMitPunkt, ".") - 1))
                Else
                    minute = CInt(minMitPunkt)
                End If
                
                ' Excel-Zeitwert erstellen
                datumZeitWert = DateSerial(jahr, monat, tag) + TimeSerial(stunde, minute, 0)
                
                ' Zelle überschreiben und formatieren
                zelle.Value = datumZeitWert
                zelle.NumberFormat = "yyyy-mm-dd hh:mm"
                
Weiter:
                On Error GoTo 0
            End If
        Next i
    Next j
    
    MsgBox "Umwandlung in den Spalten AV bis BT abgeschlossen."
End Sub