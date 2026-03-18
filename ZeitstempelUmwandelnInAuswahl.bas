Sub ZeitstempelUmwandelnInAuswahl()
    Dim selectedRange As Range
    Dim rng As Range
    Dim area As Range
    Dim zelle As Range
    Dim gesamt As String
    Dim teile() As String
    Dim datumTeil As String, zeitTeil As String
    Dim d() As String
    Dim monat As Integer, tag As Integer, jahr As Integer
    Dim zeitKomponenten() As String
    Dim stunde As Integer, minute As Integer
    Dim minMitPunkt As String
    Dim datumZeitWert As Date
    
    ' Prüfen, ob eine Auswahl existiert
    If TypeName(Selection) <> "Range" Then
        MsgBox "Bitte markieren Sie einen Zellbereich mit den zu konvertierenden Zeitstempeln."
        Exit Sub
    End If
    
    ' Auswahl auf den tatsächlich verwendeten Bereich beschränken (vermeidet Endlosschleifen bei ganzen Spalten)
    Set selectedRange = Intersect(Selection, Selection.Parent.UsedRange)
    If selectedRange Is Nothing Then
        MsgBox "Die Auswahl enthält keine Zellen mit Daten."
        Exit Sub
    End If
    
    ' Über alle Teilbereiche (Areas) der Auswahl iterieren
    For Each area In selectedRange.Areas
        For Each zelle In area.Cells
            ' Nur nicht-leere Zellen bearbeiten
            If zelle.Value <> "" Then
                gesamt = Trim(zelle.Value)
                
                ' Fehlerbehandlung für unerwartete Formate
                On Error Resume Next
                
                ' Datum und Uhrzeit trennen (am ersten Leerzeichen)
                teile = Split(gesamt, " ")
                If UBound(teile) < 1 Then GoTo Weiter
                datumTeil = teile(0)
                zeitTeil = teile(1)
                
                ' Datum zerlegen: Monat/Tag/Jahr
                d = Split(datumTeil, "/")
                If UBound(d) < 2 Then GoTo Weiter
                monat = CInt(d(0))
                tag = CInt(d(1))
                jahr = CInt(d(2))
                
                ' Uhrzeit zerlegen: Stunden und Minuten (vor dem Punkt)
                zeitKomponenten = Split(zeitTeil, ":")
                If UBound(zeitKomponenten) < 1 Then GoTo Weiter
                stunde = CInt(zeitKomponenten(0))
                minMitPunkt = zeitKomponenten(1)
                
                ' Minutenwert vor dem Punkt extrahieren
                If InStr(minMitPunkt, ".") > 0 Then
                    minute = CInt(Left(minMitPunkt, InStr(minMitPunkt, ".") - 1))
                Else
                    minute = CInt(minMitPunkt)
                End If
                
                ' Excel-Zeitwert erstellen (Datum + Minuten)
                datumZeitWert = DateSerial(jahr, monat, tag) + TimeSerial(stunde, minute, 0)
                
                ' Zelle mit dem neuen Wert überschreiben
                zelle.Value = datumZeitWert
                ' Benutzerdefiniertes Format setzen (Anzeige wie gewünscht)
                zelle.NumberFormat = "yyyy-mm-dd hh:mm"
                
Weiter:
                On Error GoTo 0
            End If
        Next zelle
    Next area
    
    MsgBox "Umwandlung abgeschlossen. Die ausgewählten Zellen enthalten jetzt Datums-/Zeitwerte im gewünschten Format."
End Sub