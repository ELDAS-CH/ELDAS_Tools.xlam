Attribute VB_Name = "modLogisticsSplitting"
Option Explicit

' Ausfuehrung aus ELDAS_Tools.xlam auf dem aktiven Datenblatt.
' Quelle: AP:AS, Ueberschriften in Zeile 1; Ausgabe vor dem bisherigen AT.

Public Sub Logistik_Verpackungen_Aufteilen()
    Dim ws As Worksheet
    Dim meldung As String
    Dim erfolgreich As Boolean

    If Not TypeOf Application.ActiveSheet Is Worksheet Then
        MsgBox "Bitte zuerst das EDA-Datenblatt aktivieren.", vbExclamation, "Logistik-Splitting"
        Exit Sub
    End If
    Set ws = Application.ActiveSheet
    If ws.Parent Is ThisWorkbook Then
        MsgBox "Bitte das EDA-Datenblatt statt des Add-ins aktivieren.", _
               vbExclamation, "Logistik-Splitting"
        Exit Sub
    End If

    erfolgreich = LS_Aufteilen(ws, meldung)
    If erfolgreich Then
        MsgBox meldung, vbInformation, "Logistik-Splitting"
    Else
        MsgBox meldung, vbExclamation, "Logistik-Splitting"
    End If
End Sub

Private Function LS_Aufteilen(ByVal ws As Worksheet, ByRef meldung As String) As Boolean
    Const QUELLSPALTE As Long = 42    ' AP
    Const ZIELSPALTE As Long = 46     ' AT: direkt nach AS

    Dim erwartet As Variant, quelle As Variant
    Dim zeilen() As Variant, varianten As Variant, ausgabe() As Variant
    Dim letzteZelle As Range, ziel As Range
    Dim letzteZeile As Long, letzteSpalte As Long, anzahlZeilen As Long
    Dim r As Long, c As Long, v As Long, n As Long
    Dim maxVarianten As Long, neueSpalten As Long, artikel As Long
    Dim zusatz As String, grund As String, fehler As String
    Dim eingefuegt As Boolean, zustandGesichert As Boolean
    Dim vorherScreen As Boolean, vorherEvents As Boolean
    Dim vorherTitelhoehe As Double

    On Error GoTo Fehlerbehandlung

    If ws.ProtectContents Then
        meldung = "Das Datenblatt ist geschuetzt. Bitte zuerst den Blattschutz aufheben."
        Exit Function
    End If

    erwartet = Array("Artikelcode_der_kleinsten_Verpackungseinheit", _
        "Artikelcodetyp_der_kleinsten_Verpackungseinheit", _
        "UNECE_Code_der_kleinsten_Verpackungseinheit", _
        "Anzahl_Bestelleinheiten_pro_Verpackungseinheit")

    For c = 0 To 3
        If IsError(ws.Cells(1, QUELLSPALTE + c).Value2) Then
            meldung = "Ungueltige Ueberschrift in AP:AS. Es wurde nichts geaendert."
            Exit Function
        End If
        If StrComp(Trim$(CStr(ws.Cells(1, QUELLSPALTE + c).Value2)), _
                   erwartet(c), vbTextCompare) <> 0 Then
            meldung = "Die Ausgangsspalten AP:AS entsprechen nicht dem erwarteten EDA-Format." & _
                      vbCrLf & "Erwartet: " & erwartet(c) & vbCrLf & "Es wurde nichts geaendert."
            Exit Function
        End If
    Next c

    If IsError(ws.Cells(1, ZIELSPALTE).Value2) Then
        meldung = "Ungueltige Ueberschrift in AT. Es wurde nichts geaendert."
        Exit Function
    End If
    If StrComp(Trim$(CStr(ws.Cells(1, ZIELSPALTE).Value2)), _
               "Anzahl (kleinste)", vbTextCompare) = 0 Or _
       StrComp(Trim$(CStr(ws.Cells(1, ZIELSPALTE).Value2)), _
               "Einheit (kleinste)", vbTextCompare) = 0 Then
        meldung = "Die Logistik-Spalten sind bereits vorhanden." & vbCrLf & _
                  "Fuer eine Neuberechnung zuerst die erzeugten Dreierbloecke entfernen."
        Exit Function
    End If
    If StrComp(Trim$(CStr(ws.Cells(1, ZIELSPALTE).Value2)), _
               "ETIM_Klasse", vbTextCompare) <> 0 Then
        meldung = "In AT wird ETIM_Klasse erwartet. Bitte die Spaltenstruktur pruefen." & _
                  vbCrLf & "Es wurde nichts geaendert."
        Exit Function
    End If

    Set letzteZelle = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), _
        LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If letzteZelle Is Nothing Then
        meldung = "Es wurden keine Daten gefunden."
        Exit Function
    End If
    letzteZeile = letzteZelle.Row
    If letzteZeile < 2 Then
        meldung = "Es wurden keine Datenzeilen gefunden."
        Exit Function
    End If

    anzahlZeilen = letzteZeile - 1
    quelle = ws.Range(ws.Cells(2, QUELLSPALTE), ws.Cells(letzteZeile, QUELLSPALTE + 3)).Value2
    ReDim zeilen(1 To anzahlZeilen)

    ' Alle Datensaetze pruefen und sortieren, bevor Spalten eingefuegt werden.
    For r = 1 To anzahlZeilen
        If Not LS_Zeile(quelle, r, varianten, grund) Then
            meldung = "Zeile " & (r + 1) & ": " & grund & vbCrLf & "Es wurde nichts geaendert."
            Exit Function
        End If
        zeilen(r) = varianten
        If Not IsEmpty(varianten) Then
            n = UBound(varianten, 1)
            If n > maxVarianten Then maxVarianten = n
            artikel = artikel + 1
        End If
    Next r

    If maxVarianten = 0 Then
        meldung = "In AP:AS sind keine Verpackungsdaten vorhanden."
        Exit Function
    End If
    neueSpalten = maxVarianten * 3
    Set letzteZelle = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), _
        LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, _
        SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    letzteSpalte = letzteZelle.Column
    If letzteSpalte > ws.Columns.Count - neueSpalten Then
        meldung = "Rechts sind nicht genug freie Spalten vorhanden. Es wurde nichts geaendert."
        Exit Function
    End If

    ReDim ausgabe(1 To anzahlZeilen + 1, 1 To neueSpalten)
    For v = 1 To maxVarianten
        If v = 1 Then zusatz = " (kleinste)" Else zusatz = " (" & v & ")"
        c = (v - 1) * 3
        ausgabe(1, c + 1) = "Einheit" & zusatz
        ausgabe(1, c + 2) = "Anzahl" & zusatz
        ausgabe(1, c + 3) = "Artikelcode" & zusatz
    Next v
    For r = 1 To anzahlZeilen
        varianten = zeilen(r)
        If Not IsEmpty(varianten) Then
            For v = 1 To UBound(varianten, 1)
                c = (v - 1) * 3
                ausgabe(r + 1, c + 1) = varianten(v, 2)
                ausgabe(r + 1, c + 2) = varianten(v, 1)
                ausgabe(r + 1, c + 3) = varianten(v, 3)
            Next v
        End If
    Next r

    vorherScreen = Application.ScreenUpdating
    vorherEvents = Application.EnableEvents
    vorherTitelhoehe = ws.Rows(1).RowHeight
    zustandGesichert = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    ' Ganze Spalten einfuegen: vorhandene ETIM- und Folgespalten wandern nach rechts.
    ws.Columns(ZIELSPALTE).Resize(, neueSpalten).Insert _
        Shift:=xlToRight, CopyOrigin:=xlFormatFromLeftOrAbove
    eingefuegt = True
    Set ziel = ws.Range(ws.Cells(1, ZIELSPALTE), _
                        ws.Cells(letzteZeile, ZIELSPALTE + neueSpalten - 1))

    ' Codes und Einheiten als Text erhalten, Mengen als echte Zahlen schreiben.
    ziel.NumberFormat = "@"
    For v = 1 To maxVarianten
        c = ZIELSPALTE + (v - 1) * 3
        ws.Columns(c + 1).NumberFormatLocal = CStr(Application.International(xlGeneralFormatName))
        ws.Columns(c).Resize(, 3).ColumnWidth = 15
        ws.Range(ws.Cells(2, c), ws.Cells(letzteZeile, c + 1)).HorizontalAlignment = xlRight
        ws.Range(ws.Cells(2, c + 2), ws.Cells(letzteZeile, c + 2)).HorizontalAlignment = xlLeft
    Next v
    ziel.Value2 = ausgabe

    With ziel.Rows(1)
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(0, 97, 0)
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
        .WrapText = False
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlCenter
    End With
    ws.Columns(ZIELSPALTE + neueSpalten).HorizontalAlignment = xlLeft
    ws.Rows(1).RowHeight = vorherTitelhoehe

    Application.EnableEvents = vorherEvents
    Application.ScreenUpdating = vorherScreen
    zustandGesichert = False
    meldung = artikel & " Artikel aufgeteilt: " & maxVarianten & _
              " Verpackungsvarianten, " & neueSpalten & " neue Spalten." & vbCrLf & _
              "Die Ausgangswerte in AP:AS wurden beibehalten."
    LS_Aufteilen = True
    Exit Function

Fehlerbehandlung:
    fehler = Err.Description
    On Error Resume Next
    If eingefuegt Then
        Err.Clear
        ws.Columns(ZIELSPALTE).Resize(, neueSpalten).Delete
        If Err.Number <> 0 Then
            fehler = fehler & vbCrLf & "Die eingefuegten Spalten konnten nicht entfernt werden."
        End If
    End If
    If zustandGesichert Then
        ws.Rows(1).RowHeight = vorherTitelhoehe
        Application.EnableEvents = vorherEvents
        Application.ScreenUpdating = vorherScreen
    End If
    On Error GoTo 0
    meldung = "Logistik-Splitting abgebrochen: " & fehler
End Function

Private Function LS_Zeile(ByRef quelle As Variant, ByVal r As Long, _
                          ByRef varianten As Variant, ByRef grund As String) As Boolean
    Dim text(0 To 3) As String, teile(0 To 3) As Variant
    Dim werte() As Variant, menge As Double, temp As Variant
    Dim c As Long, i As Long, j As Long, n As Long
    Dim code As String, typ As String

    varianten = Empty
    grund = vbNullString
    For c = 0 To 3
        If IsError(quelle(r, c + 1)) Then
            grund = "Eine der Quellzellen AP:AS enthaelt einen Excel-Fehler."
            Exit Function
        End If
        text(c) = Trim$(CStr(quelle(r, c + 1)))
    Next c
    If Len(text(0) & text(1) & text(2) & text(3)) = 0 Then
        LS_Zeile = True
        Exit Function
    End If

    ' Split erhaelt auch leere Positionen und abschliessende Semikolons.
    For c = 0 To 3
        If Len(text(c)) = 0 Then teile(c) = Array("") Else teile(c) = Split(text(c), ";")
    Next c
    n = UBound(teile(3)) + 1
    For c = 0 To 3
        ' Vollstaendig leere Code-/Typfelder bedeuten: keine Codes fuer alle Varianten.
        If c < 2 And Len(text(c)) = 0 Then
            ReDim temp(0 To n - 1)
            teile(c) = temp
            Erase temp
        ElseIf UBound(teile(c)) + 1 <> n Then
            grund = "Die Anzahl der Eintraege in AP, AQ, AR und AS stimmt nicht ueberein."
            Exit Function
        End If
    Next c

    ReDim werte(1 To n, 1 To 3)
    For i = 1 To n
        If Not LS_Menge(CStr(teile(3)(i - 1)), menge) Then
            grund = "Ungueltige Anzahl in AS, Verpackungsvariante " & i & "."
            Exit Function
        End If
        werte(i, 1) = menge
        werte(i, 2) = Trim$(CStr(teile(2)(i - 1)))
        code = Trim$(CStr(teile(0)(i - 1)))
        typ = Trim$(CStr(teile(1)(i - 1)))
        If Len(typ) > 0 And Len(code) > 0 Then
            werte(i, 3) = typ & ": " & code
        Else
            werte(i, 3) = typ & code
        End If
    Next i

    ' Stabil aufsteigend sortieren; gleiche Mengen behalten ihre Reihenfolge.
    For i = 2 To n
        j = i
        Do While j > 1
            If werte(j - 1, 1) <= werte(j, 1) Then Exit Do
            For c = 1 To 3
                temp = werte(j - 1, c)
                werte(j - 1, c) = werte(j, c)
                werte(j, c) = temp
            Next c
            j = j - 1
        Loop
    Next i
    varianten = werte
    LS_Zeile = True
End Function

Private Function LS_Menge(ByVal text As String, ByRef menge As Double) As Boolean
    Dim i As Long, stellen As Long, ziffern As Long
    Dim zeichen As String, dezimal As String

    On Error GoTo Ungueltig
    text = Trim$(text)
    If Len(text) = 0 Then Exit Function
    For i = 1 To Len(text)
        zeichen = Mid$(text, i, 1)
        Select Case zeichen
            Case "0" To "9": ziffern = ziffern + 1
            Case ".", ",": stellen = stellen + 1
            Case Else: Exit Function
        End Select
    Next i
    If ziffern = 0 Or stellen > 1 Then Exit Function

    ' Der Export verwendet einen Dezimalpunkt: 12.000 entspricht 12.
    ' CStr(1.5) liefert das von VBA verwendete regionale Dezimalzeichen.
    dezimal = Mid$(CStr(1.5), 2, 1)
    text = Replace(Replace(text, ",", "."), ".", dezimal)
    menge = CDbl(text)
    LS_Menge = True
    Exit Function
Ungueltig:
    LS_Menge = False
End Function


' Bearbeitete Dreierbloecke Einheit / Anzahl / Artikelcode nach AP:AS zurueckschreiben.
Public Sub Logistik_Verpackungen_Zurueckschreiben()
    Dim ws As Worksheet
    Dim meldung As String, erfolgreich As Boolean

    If Not TypeOf Application.ActiveSheet Is Worksheet Then
        MsgBox "Bitte zuerst das EDA-Datenblatt aktivieren.", vbExclamation, "Logistik-Zusammenfuehrung"
        Exit Sub
    End If
    Set ws = Application.ActiveSheet
    If ws.Parent Is ThisWorkbook Then
        MsgBox "Bitte das EDA-Datenblatt statt des Add-ins aktivieren.", _
               vbExclamation, "Logistik-Zusammenfuehrung"
        Exit Sub
    End If

    erfolgreich = LS_Zurueckschreiben(ws, meldung)
    If erfolgreich Then
        MsgBox meldung, vbInformation, "Logistik-Zusammenfuehrung"
    Else
        MsgBox meldung, vbExclamation, "Logistik-Zusammenfuehrung"
    End If
End Sub

Private Function LS_Zurueckschreiben(ByVal ws As Worksheet, ByRef meldung As String) As Boolean
    Const ZIELSPALTE As Long = 42      ' AP:AS
    Const ERSTER_BLOCK As Long = 46    ' AT

    Dim erwartet As Variant, blockNamen As Variant, daten As Variant
    Dim rueckgabe As Variant, ausgabe() As Variant
    Dim ziel As Range, kopf As Range, bereich As Range, letzteZelle As Range
    Dim letzteSpalte As Long, letzteZeile As Long, etimSpalte As Long
    Dim anzahlZeilen As Long, anzahlBloecke As Long
    Dim r As Long, c As Long, v As Long, basis As Long
    Dim zusatz As String, grund As String, fehler As String
    Dim alteWerte As Variant, alteFormeln As Variant
    Dim alteFormate() As String, warFormel() As Boolean
    Dim alteTitel(1 To 4, 1 To 6) As Variant
    Dim vorherScreen As Boolean, vorherEvents As Boolean, vorherTitelhoehe As Double
    Dim zustandGesichert As Boolean, geaendert As Boolean

    On Error GoTo Fehlerbehandlung
    If ws.ProtectContents Then
        meldung = "Das Datenblatt ist geschuetzt. Bitte zuerst den Blattschutz aufheben."
        Exit Function
    End If

    erwartet = Array("Artikelcode_der_kleinsten_Verpackungseinheit", _
        "Artikelcodetyp_der_kleinsten_Verpackungseinheit", _
        "UNECE_Code_der_kleinsten_Verpackungseinheit", _
        "Anzahl_Bestelleinheiten_pro_Verpackungseinheit")
    For c = 0 To 3
        If Not LS_TitelPasst(ws.Cells(1, ZIELSPALTE + c), CStr(erwartet(c))) Then
            meldung = "Die Zielspalten AP:AS entsprechen nicht dem erwarteten EDA-Format." & _
                      vbCrLf & "Erwartet: " & erwartet(c) & vbCrLf & "Es wurde nichts geaendert."
            Exit Function
        End If
    Next c

    ' Die unveraenderte ETIM-Spalte begrenzt die bearbeiteten Dreierbloecke.
    letzteSpalte = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    For c = ERSTER_BLOCK To letzteSpalte
        If LS_TitelPasst(ws.Cells(1, c), "ETIM_Klasse") Then
            etimSpalte = c
            Exit For
        End If
    Next c
    If etimSpalte <= ERSTER_BLOCK Then
        meldung = "Es wurden keine vollstaendigen Logistik-Bloecke vor ETIM_Klasse gefunden."
        Exit Function
    End If
    If (etimSpalte - ERSTER_BLOCK) Mod 3 <> 0 Then
        meldung = "Zwischen AT und ETIM_Klasse werden vollstaendige Dreierbloecke erwartet."
        Exit Function
    End If
    anzahlBloecke = (etimSpalte - ERSTER_BLOCK) \ 3
    blockNamen = Array("Einheit", "Anzahl", "Artikelcode")
    For v = 1 To anzahlBloecke
        If v = 1 Then zusatz = " (kleinste)" Else zusatz = " (" & v & ")"
        basis = ERSTER_BLOCK + (v - 1) * 3
        For c = 0 To 2
            If Not LS_TitelPasst(ws.Cells(1, basis + c), CStr(blockNamen(c)) & zusatz) Then
                meldung = "Unerwartete Logistik-Ueberschrift. Erwartet: " & blockNamen(c) & zusatz & _
                          vbCrLf & "Es wurde nichts geaendert."
                Exit Function
            End If
        Next c
    Next v

    Set bereich = ws.Range(ws.Cells(1, 1), ws.Cells(ws.Rows.Count, etimSpalte))
    Set letzteZelle = bereich.Find(What:="*", After:=bereich.Cells(1, 1), _
        LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, _
        SearchDirection:=xlPrevious, MatchCase:=False, SearchFormat:=False)
    If letzteZelle Is Nothing Then
        meldung = "Es wurden keine Daten gefunden."
        Exit Function
    End If
    letzteZeile = letzteZelle.Row
    If letzteZeile < 2 Then
        meldung = "Es wurden keine Datenzeilen gefunden."
        Exit Function
    End If
    Set bereich = ws.Range(ws.Cells(1, ZIELSPALTE), ws.Cells(letzteZeile, etimSpalte - 1))
    If IsNull(bereich.MergeCells) Then
        meldung = "Bitte zuerst die verbundenen Zellen im Logistik-Bereich aufheben."
        Exit Function
    ElseIf bereich.MergeCells Then
        meldung = "Bitte zuerst die verbundenen Zellen im Logistik-Bereich aufheben."
        Exit Function
    End If

    anzahlZeilen = letzteZeile - 1
    daten = ws.Range(ws.Cells(2, ERSTER_BLOCK), ws.Cells(letzteZeile, etimSpalte - 1)).Value2
    ReDim ausgabe(1 To anzahlZeilen, 1 To 4)

    ' Vollstaendige Pruefung vor dem ersten Schreibzugriff.
    For r = 1 To anzahlZeilen
        If Not LS_RueckZeile(daten, r, anzahlBloecke, rueckgabe, grund) Then
            meldung = "Zeile " & (r + 1) & ": " & grund & vbCrLf & "Es wurde nichts geaendert."
            Exit Function
        End If
        For c = 1 To 4
            ausgabe(r, c) = rueckgabe(c - 1)
        Next c
    Next r

    Set ziel = ws.Range(ws.Cells(2, ZIELSPALTE), ws.Cells(letzteZeile, ZIELSPALTE + 3))
    Set kopf = ws.Range(ws.Cells(1, ZIELSPALTE), ws.Cells(1, ZIELSPALTE + 3))

    ' Vorherige Inhalte und Darstellung fuer einen moeglichen Fehlerfall sichern.
    alteWerte = ziel.Value2
    alteFormeln = ziel.Formula
    ReDim alteFormate(1 To anzahlZeilen, 1 To 4)
    ReDim warFormel(1 To anzahlZeilen, 1 To 4)
    For r = 1 To anzahlZeilen
        For c = 1 To 4
            alteFormate(r, c) = ziel.Cells(r, c).NumberFormat
            warFormel(r, c) = ziel.Cells(r, c).HasFormula
        Next c
    Next r
    For c = 1 To 4
        With kopf.Cells(1, c)
            alteTitel(c, 1) = .Interior.Color
            alteTitel(c, 2) = .Interior.Pattern
            alteTitel(c, 3) = .Interior.TintAndShade
            alteTitel(c, 4) = .Font.Color
            alteTitel(c, 5) = .Font.Bold
            alteTitel(c, 6) = .Font.TintAndShade
        End With
    Next c
    vorherTitelhoehe = ws.Rows(1).RowHeight
    vorherScreen = Application.ScreenUpdating
    vorherEvents = Application.EnableEvents
    zustandGesichert = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    geaendert = True
    ziel.NumberFormat = "@"
    ziel.Value2 = ausgabe
    With kopf
        .Interior.Pattern = xlSolid
        .Interior.Color = RGB(92, 51, 23)
        .Interior.TintAndShade = 0
        .Font.Color = RGB(255, 255, 255)
        .Font.TintAndShade = 0
        .Font.Bold = True
    End With
    ws.Rows(1).RowHeight = vorherTitelhoehe

    Application.EnableEvents = vorherEvents
    Application.ScreenUpdating = vorherScreen
    zustandGesichert = False
    meldung = anzahlZeilen & " Zeilen nach AP:AS zurueckgeschrieben." & vbCrLf & _
              "Die Titelzellen AP1:AS1 sind nun dunkelbraun." & vbCrLf & _
              "Die aufgeteilten Spalten bleiben zur Kontrolle erhalten."
    LS_Zurueckschreiben = True
    Exit Function

Fehlerbehandlung:
    fehler = Err.Description
    On Error Resume Next
    Err.Clear
    If geaendert Then
        ziel.NumberFormat = "@"
        ziel.Value2 = alteWerte
        For r = 1 To anzahlZeilen
            For c = 1 To 4
                ziel.Cells(r, c).NumberFormat = alteFormate(r, c)
                If warFormel(r, c) Then ziel.Cells(r, c).Formula = alteFormeln(r, c)
            Next c
        Next r
        For c = 1 To 4
            With kopf.Cells(1, c)
                .Interior.Color = alteTitel(c, 1)
                .Interior.TintAndShade = alteTitel(c, 3)
                .Interior.Pattern = alteTitel(c, 2)
                .Font.Color = alteTitel(c, 4)
                .Font.TintAndShade = alteTitel(c, 6)
                .Font.Bold = alteTitel(c, 5)
            End With
        Next c
        ws.Rows(1).RowHeight = vorherTitelhoehe
        If Err.Number <> 0 Then
            fehler = fehler & vbCrLf & "Bitte AP:AS pruefen: Die Wiederherstellung war nicht vollstaendig moeglich."
        End If
    End If
    If zustandGesichert Then
        Application.EnableEvents = vorherEvents
        Application.ScreenUpdating = vorherScreen
    End If
    On Error GoTo 0
    meldung = "Zusammenfuehrung abgebrochen: " & fehler
End Function

Private Function LS_TitelPasst(ByVal zelle As Range, ByVal erwartet As String) As Boolean
    If IsError(zelle.Value2) Then Exit Function
    LS_TitelPasst = (StrComp(Trim$(CStr(zelle.Value2)), erwartet, vbTextCompare) = 0)
End Function

Private Function LS_RueckZeile(ByRef daten As Variant, ByVal r As Long, ByVal bloecke As Long, _
                              ByRef rueckgabe As Variant, ByRef grund As String) As Boolean
    Dim codes() As String, typen() As String, einheiten() As String, mengen() As String
    Dim teile(0 To 2) As String
    Dim v As Long, c As Long, basis As Long, n As Long, trenner As Long
    Dim code As String, typ As String, anzahl As String

    grund = vbNullString
    ReDim codes(0 To bloecke - 1)
    ReDim typen(0 To bloecke - 1)
    ReDim einheiten(0 To bloecke - 1)
    ReDim mengen(0 To bloecke - 1)
    For v = 1 To bloecke
        basis = (v - 1) * 3
        For c = 0 To 2
            If IsError(daten(r, basis + c + 1)) Then
                grund = "Verpackungsvariante " & v & " enthaelt einen Excel-Fehler."
                Exit Function
            End If
            teile(c) = Trim$(CStr(daten(r, basis + c + 1)))
        Next c
        If Len(teile(0) & teile(1) & teile(2)) > 0 Then
            If Len(teile(0)) = 0 Or Len(teile(1)) = 0 Then
                grund = "Verpackungsvariante " & v & ": Einheit und Anzahl muessen ausgefuellt sein."
                Exit Function
            End If
            If InStr(teile(0), ";") > 0 Or InStr(teile(2), ";") > 0 Then
                grund = "Verpackungsvariante " & v & ": Einzelwerte duerfen kein Semikolon enthalten."
                Exit Function
            End If
            If Not LS_ExportAnzahl(teile(1), anzahl) Then
                grund = "Verpackungsvariante " & v & ": Ungueltige Anzahl (maximal drei Nachkommastellen)."
                Exit Function
            End If
            code = vbNullString
            typ = vbNullString
            If Len(teile(2)) > 0 Then
                trenner = InStr(teile(2), ":")
                If trenner < 2 Then
                    grund = "Verpackungsvariante " & v & ": Artikelcode bitte als Typ: Code eingeben."
                    Exit Function
                End If
                typ = Trim$(Left$(teile(2), trenner - 1))
                code = Trim$(Mid$(teile(2), trenner + 1))
                If Len(typ) = 0 Or Len(code) = 0 Then
                    grund = "Verpackungsvariante " & v & ": Codetyp und Artikelcode muessen beide vorhanden sein."
                    Exit Function
                End If
            End If
            codes(n) = code
            typen(n) = typ
            einheiten(n) = teile(0)
            mengen(n) = anzahl
            n = n + 1
        End If
    Next v

    If n = 0 Then
        rueckgabe = Array("", "", "", "")
    Else
        ReDim Preserve codes(0 To n - 1)
        ReDim Preserve typen(0 To n - 1)
        ReDim Preserve einheiten(0 To n - 1)
        ReDim Preserve mengen(0 To n - 1)
        rueckgabe = Array(Join(codes, ";"), Join(typen, ";"), Join(einheiten, ";"), Join(mengen, ";"))
    End If
    For c = 0 To 3
        If Len(rueckgabe(c)) > 32767 Then
            grund = "Eine kombinierte Liste ueberschreitet die maximale Excel-Zelllaenge."
            Exit Function
        End If
    Next c
    LS_RueckZeile = True
End Function

Private Function LS_ExportAnzahl(ByVal text As String, ByRef ausgabe As String) As Boolean
    Dim menge As Double, punkt As Long
    Dim ganz As String, nachkomma As String

    text = Trim$(text)
    If Not LS_Menge(text, menge) Then Exit Function
    text = Replace(text, ",", ".")
    punkt = InStr(text, ".")
    If punkt > 0 Then
        ganz = Left$(text, punkt - 1)
        nachkomma = Mid$(text, punkt + 1)
    Else
        ganz = text
    End If
    ' Niemals unbemerkt auf drei Nachkommastellen runden.
    If Len(nachkomma) > 3 Then
        If Len(Replace(Mid$(nachkomma, 4), "0", "")) > 0 Then Exit Function
    End If
    Do While Len(ganz) > 1
        If Left$(ganz, 1) <> "0" Then Exit Do
        ganz = Mid$(ganz, 2)
    Loop
    If Len(ganz) = 0 Then ganz = "0"
    ausgabe = ganz & "." & Left$(nachkomma & "000", 3)
    LS_ExportAnzahl = True
End Function
