Attribute VB_Name = "modQStool"
Option Explicit


' =========================================================
' =========================================================
' BEMERKUNGEN / LOG
' =========================================================
' =========================================================
'
' IDENTIFIKATION:
'
' NORMALE BLÄTTER:
'     Sheet + ELDAS-Nr + Fehler
'     Wenn eine Sprachspalte vorhanden ist, zusätzlich + LANG
'
' MEDIA ASSETS:
'     Sheet + ELDAS-Nr + Fehler
'           + BESCH
'           + MIME_DESCRIPTION_TEXT
'           + LANG
'
' PREISE:
'     Arbeitsauftrag + ELDAS-Nr + Fehlerart + Fehler + Regel-ID
'     + EC Klasse + Betrag + Gebühren Betrag + Gebühren Klasse + Gebühren Typ
'
' WICHTIG:
'
' - Die Daten im Python-Report beginnen ab Spalte H.
' - Deshalb werden Header nur ab Spalte H gesucht.
' - "Fehler" wird EXAKT gesucht.
' - "Fehlerart" wird dadurch NICHT mehr versehentlich verwendet.
' - Der Zeitstempel YYYYMMDD_HHMM wird aus dem Reportnamen
'   entfernt, damit mehrere neu erzeugte Reports dieselbe
'   LOG-Datei benutzen können.
'
' Beispiel:
'
' QS_sandric_12345_20260914_0851.xlsx
'
' und
'
' QS_sandric_12345_20260914_0945.xlsx
'
' verwenden beide:
'
' QS_sandric_12345_Bemerkungen_Log.xlsx
'
' =========================================================


Private Const HEADER_ROW As Long = 1
Private Const DATA_START_COLUMN As Long = 8     ' Excel-Spalte H
Private Const FIRST_DATA_ROW As Long = 2


' =========================================================
' TEXT SICHER LESEN
' =========================================================

Private Function SafeText(ByVal value As Variant) As String

    If IsError(value) Then
        SafeText = ""
        Exit Function
    End If

    If IsNull(value) Or IsEmpty(value) Then
        SafeText = ""
        Exit Function
    End If

    SafeText = CStr(value)

End Function


' =========================================================
' TEXT FÜR KEY BEREINIGEN
' =========================================================

Private Function CleanKey(ByVal value As Variant) As String

    Dim text As String

    text = SafeText(value)

    text = Replace(text, vbCrLf, " ")
    text = Replace(text, vbCr, " ")
    text = Replace(text, vbLf, " ")
    text = Replace(text, vbTab, " ")

    text = Trim$(text)

    ' Mehrfache Leerzeichen entfernen
    Do While InStr(text, "  ") > 0
        text = Replace(text, "  ", " ")
    Loop

    CleanKey = LCase$(text)

End Function


' =========================================================
' MEDIA-ASSETS-BLATT?
' =========================================================

Private Function IsMediaAssetsSheet( _
    ByVal ws As Worksheet _
) As Boolean

    IsMediaAssetsSheet = _
        (LCase$(Trim$(ws.name)) = "media assets")

End Function
' =========================================================
' PREISE-BLATT?
' =========================================================

Private Function IsPreiseSheet( _
    ByVal ws As Worksheet _
) As Boolean

    IsPreiseSheet = _
        (LCase$(Trim$(ws.name)) = "preise")

End Function


' =========================================================
' BEMERKUNGS-KEY ERSTELLEN
' =========================================================
'
' NORMAL:
' Sheet + ELDAS-Nr + Fehler
' + LANG, falls eine Sprachspalte vorhanden ist
'
' MEDIA ASSETS:
' Sheet + ELDAS-Nr + Fehler + BESCH + MIME + LANG
'
' Chr(30) dient nur als unsichtbarer Trenner.
'
' =========================================================

Private Function BuildBemerkungKey( _
    ByVal sheetName As String, _
    ByVal eno As String, _
    ByVal fehler As String, _
    ByVal besch As String, _
    ByVal mimeText As String, _
    ByVal lang As String, _
    Optional ByVal arbeitsauftrag As String = "", _
    Optional ByVal fehlerart As String = "", _
    Optional ByVal regelID As String = "", _
    Optional ByVal ecKlasse As String = "", _
    Optional ByVal betrag As String = "", _
    Optional ByVal gebBetrag As String = "", _
    Optional ByVal gebKlasse As String = "", _
    Optional ByVal gebTyp As String = "" _
) As String

    Dim key As String


    ' =====================================================
    ' PREISE
    '
    ' Primary Key:
    '
    ' Arbeitsauftrag
    ' + ELDAS-Nr
    ' + Fehlerart
    ' + Fehler
    ' + Regel-ID
    ' + EC Klasse
    ' + Betrag
    ' + Gebühren Betrag
    ' + Gebühren Klasse
    ' + Gebühren Typ
    ' =====================================================

    If LCase$(Trim$(sheetName)) = "preise" Then

        key = _
            CleanKey(sheetName) & Chr$(30) & _
            CleanKey(arbeitsauftrag) & Chr$(30) & _
            CleanKey(eno) & Chr$(30) & _
            CleanKey(fehlerart) & Chr$(30) & _
            CleanKey(fehler) & Chr$(30) & _
            CleanKey(regelID) & Chr$(30) & _
            CleanKey(ecKlasse) & Chr$(30) & _
            CleanKey(betrag) & Chr$(30) & _
            CleanKey(gebBetrag) & Chr$(30) & _
            CleanKey(gebKlasse) & Chr$(30) & _
            CleanKey(gebTyp)

        BuildBemerkungKey = key
        Exit Function

    End If


    ' =====================================================
    ' NORMALE BLÄTTER
    ' =====================================================

    key = _
        CleanKey(sheetName) & Chr$(30) & _
        CleanKey(eno) & Chr$(30) & _
        CleanKey(fehler)


    ' =====================================================
    ' MEDIA ASSETS
    ' =====================================================

    If LCase$(Trim$(sheetName)) = "media assets" Then

        key = _
            key & Chr$(30) & _
            CleanKey(besch) & Chr$(30) & _
            CleanKey(mimeText)

    End If


    ' =====================================================
    ' SPRACHE
    ' =====================================================

    If Trim$(lang) <> "" Then

        key = _
            key & Chr$(30) & _
            CleanKey(lang)

    End If


    BuildBemerkungKey = key

End Function


' =========================================================
' DATEIENDUNG ENTFERNEN
' =========================================================

Private Function RemoveExcelExtension( _
    ByVal fileName As String _
) As String

    Dim result As String

    result = fileName

    result = Replace( _
        result, _
        ".xlsx", _
        "", _
        1, _
        -1, _
        vbTextCompare _
    )

    result = Replace( _
        result, _
        ".xlsm", _
        "", _
        1, _
        -1, _
        vbTextCompare _
    )

    result = Replace( _
        result, _
        ".xlsb", _
        "", _
        1, _
        -1, _
        vbTextCompare _
    )

    RemoveExcelExtension = result

End Function


' =========================================================
' ZEITSTEMPEL AUS REPORTNAMEN ENTFERNEN
' =========================================================
'
' Beispiel:
'
' QS_sandric_12345_20260914_0851
'
' wird:
'
' QS_sandric_12345
'
' =========================================================

Private Function RemoveReportTimestamp( _
    ByVal baseName As String _
) As String

    Dim regex As Object

    Set regex = CreateObject("VBScript.RegExp")

    With regex

        .Pattern = "_[0-9]{8}_[0-9]{4}$"
        .Global = False
        .IgnoreCase = True

    End With

    RemoveReportTimestamp = _
        regex.Replace(baseName, "")

End Function


' =========================================================
' LOG-PFAD
' =========================================================

Private Function GetLogPath( _
    ByVal wb As Workbook _
) As String

    Dim baseName As String
    Dim folderPath As String

    folderPath = wb.Path
    baseName = wb.name

    baseName = RemoveExcelExtension(baseName)

    ' Falls versehentlich bereits Log-Datei verwendet wurde
    baseName = Replace( _
        baseName, _
        "_Bemerkungen_Log", _
        "", _
        1, _
        -1, _
        vbTextCompare _
    )

    ' Zeitstempel des Python-Reports entfernen
    baseName = RemoveReportTimestamp(baseName)

    GetLogPath = _
        folderPath & "\" & _
        baseName & "_Bemerkungen_Log.xlsx"

End Function


' =========================================================
' IST DIESE MAPPE EINE DATENMAPPE?
' =========================================================

Private Function IsDataWorkbookCandidate( _
    ByVal wb As Workbook _
) As Boolean

    Dim lowerName As String

    If wb Is Nothing Then Exit Function

    lowerName = LCase$(wb.name)

    If lowerName = "personal.xlsb" Then Exit Function

    If InStr( _
        1, _
        lowerName, _
        "_bemerkungen_log", _
        vbTextCompare _
    ) > 0 Then
        Exit Function
    End If

    If wb.Path = "" Then Exit Function

    IsDataWorkbookCandidate = True

End Function


' =========================================================
' DATEN-WORKBOOK FINDEN
' =========================================================

Private Function GetDataWorkbook() As Workbook

    Dim wb As Workbook

    ' Zuerst aktive Mappe bevorzugen
    If Not ActiveWorkbook Is Nothing Then

        If IsDataWorkbookCandidate(ActiveWorkbook) Then

            Set GetDataWorkbook = ActiveWorkbook
            Exit Function

        End If

    End If

    ' Danach alle geöffneten Arbeitsmappen durchsuchen
    For Each wb In Application.Workbooks

        If IsDataWorkbookCandidate(wb) Then

            Set GetDataWorkbook = wb
            Exit Function

        End If

    Next wb

End Function


' =========================================================
' SPALTE EXAKT FINDEN
' =========================================================
'
' WICHTIG:
' Nur ab Spalte H suchen.
'
' Dadurch werden Zusammenfassungen links vom Datenbereich
' ignoriert.
'
' =========================================================

Private Function FindColExact( _
    ByVal ws As Worksheet, _
    ByVal header As String _
) As Long

    Dim c As Long
    Dim lastCol As Long
    Dim cellText As String

    lastCol = ws.Cells( _
        HEADER_ROW, _
        ws.Columns.count _
    ).End(xlToLeft).Column

    If lastCol < DATA_START_COLUMN Then
        FindColExact = 0
        Exit Function
    End If

    For c = DATA_START_COLUMN To lastCol

        cellText = Trim$( _
            SafeText( _
                ws.Cells(HEADER_ROW, c).value _
            ) _
        )

        If StrComp( _
            cellText, _
            header, _
            vbTextCompare _
        ) = 0 Then

            FindColExact = c
            Exit Function

        End If

    Next c

    FindColExact = 0

End Function


' =========================================================
' ERSTE PASSENDE SPALTE AUS MEHREREN NAMEN
' =========================================================

Private Function FindColAnyExact( _
    ByVal ws As Worksheet, _
    ByVal names As Variant _
) As Long

    Dim item As Variant
    Dim col As Long

    For Each item In names

        col = FindColExact( _
            ws, _
            CStr(item) _
        )

        If col > 0 Then

            FindColAnyExact = col
            Exit Function

        End If

    Next item

    FindColAnyExact = 0

End Function


' =========================================================
' SPALTE NACH PREFIX FINDEN
' =========================================================
'
' Beispiel:
'
' Bemerkung sandric
'
' wird durch Prefix
'
' Bemerkung
'
' gefunden.
'
' =========================================================

Private Function FindColStartsWith( _
    ByVal ws As Worksheet, _
    ByVal headerPrefix As String _
) As Long

    Dim c As Long
    Dim lastCol As Long
    Dim cellText As String

    lastCol = ws.Cells( _
        HEADER_ROW, _
        ws.Columns.count _
    ).End(xlToLeft).Column

    If lastCol < DATA_START_COLUMN Then Exit Function

    For c = DATA_START_COLUMN To lastCol

        cellText = Trim$( _
            SafeText( _
                ws.Cells(HEADER_ROW, c).value _
            ) _
        )

        If LCase$(Left$( _
            cellText, _
            Len(headerPrefix) _
        )) = LCase$(headerPrefix) Then

            FindColStartsWith = c
            Exit Function

        End If

    Next c

End Function


' =========================================================
' ELDAS-SPALTE FINDEN
' =========================================================

Private Function FindEldasColumn( _
    ByVal ws As Worksheet _
) As Long

    FindEldasColumn = FindColAnyExact( _
        ws, _
        Array( _
            "ELDAS-Nr", _
            "ELDAS-NR", _
            "ELDAS-Nummer", _
            "ELDAS Nummer", _
            "eno" _
        ) _
    )

End Function


' =========================================================
' FEHLER-SPALTE FINDEN
' =========================================================
'
' Ganz wichtig:
'
' NUR "Fehler".
'
' NICHT "Fehlerart".
'
' =========================================================

Private Function FindFehlerColumn( _
    ByVal ws As Worksheet _
) As Long

    FindFehlerColumn = FindColExact( _
        ws, _
        "Fehler" _
    )

End Function


' =========================================================
' BEMERKUNGS-SPALTE FINDEN
' =========================================================

Private Function FindBemerkungColumn( _
    ByVal ws As Worksheet _
) As Long

    FindBemerkungColumn = _
        FindColStartsWith(ws, "Bemerkung")

End Function


' =========================================================
' ALLGEMEINE SPRACHSPALTE FINDEN
' =========================================================
' Wird nicht nur bei Media Assets verwendet. Im Blatt Texte
' muss die Sprache Bestandteil des Bemerkungs-Keys sein,
' damit DE/FR/IT getrennt gespeichert und geladen werden.
' =========================================================

Private Function FindLanguageColumn( _
    ByVal ws As Worksheet _
) As Long

    FindLanguageColumn = FindColAnyExact( _
        ws, _
        Array( _
            "Sprache", _
            "LANG", _
            "language", _
            "language_tag" _
        ) _
    )

End Function


' =========================================================
' MEDIA-ASSETS BESCHREIBUNGSSPALTE
' =========================================================

Private Function FindMediaBeschColumn( _
    ByVal ws As Worksheet _
) As Long

    FindMediaBeschColumn = FindColAnyExact( _
        ws, _
        Array( _
            "BESCH", _
            "Beschreibung", _
            "MD Bezeichnung", _
            "mime_description_type_name" _
        ) _
    )

End Function


' =========================================================
' MEDIA-ASSETS MIME-TEXT
' =========================================================

Private Function FindMediaMimeColumn( _
    ByVal ws As Worksheet _
) As Long

    FindMediaMimeColumn = FindColAnyExact( _
        ws, _
        Array( _
            "MIME_DESCRIPTION_TEXT", _
            "mime_description_text", _
            "MD Text" _
        ) _
    )

End Function


' =========================================================
' MEDIA-ASSETS SPRACHE
' =========================================================

Private Function FindMediaLanguageColumn( _
    ByVal ws As Worksheet _
) As Long

    FindMediaLanguageColumn = FindColAnyExact( _
        ws, _
        Array( _
            "LANG", _
            "language", _
            "Sprache" _
        ) _
    )

End Function


' =========================================================
' GEÖFFNETE MAPPE NACH VOLLEM PFAD FINDEN
' =========================================================

Private Function FindOpenWorkbookByPath( _
    ByVal fullPath As String _
) As Workbook

    Dim wb As Workbook

    For Each wb In Application.Workbooks

        If wb.Path <> "" Then

            If StrComp( _
                wb.fullName, _
                fullPath, _
                vbTextCompare _
            ) = 0 Then

                Set FindOpenWorkbookByPath = wb
                Exit Function

            End If

        End If

    Next wb

End Function


' =========================================================
' LOG-WORKBOOK ERSTELLEN
' =========================================================

Private Function CreateLogWorkbook( _
    ByVal wb As Workbook _
) As Workbook

    Dim logWb As Workbook
    Dim logWs As Worksheet
    Dim logPath As String

    logPath = GetLogPath(wb)

    Set logWb = Workbooks.Add(xlWBATWorksheet)
    Set logWs = logWb.Worksheets(1)

    logWs.name = "Bemerkungen_Log"

    logWs.Range("A1:J1").value = Array( _
        "Zeit", _
        "Sheet", _
        "ELDAS-Nr", _
        "Fehler", _
        "BESCH", _
        "MIME_DESCRIPTION_TEXT", _
        "LANG", _
        "Bemerkung", _
        "User", _
        "Key" _
    )

    With logWs.Range("A1:J1")

        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)

    End With

    logWs.Columns("A:I").AutoFit
    logWs.Columns("J").Hidden = True

    Application.DisplayAlerts = False

    logWb.SaveAs _
        fileName:=logPath, _
        FileFormat:=xlOpenXMLWorkbook

    Application.DisplayAlerts = True

    Set CreateLogWorkbook = logWb

End Function


' =========================================================
' LOG-WORKBOOK ÖFFNEN
' =========================================================

Private Function OpenLogWorkbook( _
    ByVal wb As Workbook, _
    Optional ByVal readOnly As Boolean = False _
) As Workbook

    Dim logPath As String
    Dim existingWb As Workbook

    logPath = GetLogPath(wb)

    Set existingWb = _
        FindOpenWorkbookByPath(logPath)

    If Not existingWb Is Nothing Then

        Set OpenLogWorkbook = existingWb
        Exit Function

    End If

    If Dir(logPath) = "" Then

        If readOnly Then

            Set OpenLogWorkbook = Nothing

        Else

            Set OpenLogWorkbook = _
                CreateLogWorkbook(wb)

        End If

    Else

        Set OpenLogWorkbook = Workbooks.Open( _
            fileName:=logPath, _
            readOnly:=readOnly _
        )

    End If

End Function


' =========================================================
' NEUES LOG-FORMAT PRÜFEN
' =========================================================

Private Function IsNewLogFormat( _
    ByVal ws As Worksheet _
) As Boolean

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 1).value)), _
        "Zeit", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 2).value)), _
        "Sheet", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 3).value)), _
        "ELDAS-Nr", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    ' Alte Logs mit Überschrift FEHL ebenfalls akzeptieren
    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 4).value)), _
        "Fehler", _
        vbTextCompare _
    ) <> 0 And _
       StrComp( _
        Trim$(SafeText(ws.Cells(1, 4).value)), _
        "FEHL", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 5).value)), _
        "BESCH", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 6).value)), _
        "MIME_DESCRIPTION_TEXT", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 7).value)), _
        "LANG", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 8).value)), _
        "Bemerkung", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 9).value)), _
        "User", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    If StrComp( _
        Trim$(SafeText(ws.Cells(1, 10).value)), _
        "Key", _
        vbTextCompare _
    ) <> 0 Then Exit Function

    IsNewLogFormat = True

End Function



' =========================================================
' PREIS-KEY-SPALTEN FINDEN
' =========================================================

Private Sub FindPreiseKeyColumns( _
    ByVal ws As Worksheet, _
    ByRef arbeitsauftragCol As Long, _
    ByRef fehlerartCol As Long, _
    ByRef regelIDCol As Long, _
    ByRef ecKlasseCol As Long, _
    ByRef betragCol As Long, _
    ByRef gebBetragCol As Long, _
    ByRef gebKlasseCol As Long, _
    ByRef gebTypCol As Long _
)

    arbeitsauftragCol = 0
    fehlerartCol = 0
    regelIDCol = 0
    ecKlasseCol = 0
    betragCol = 0
    gebBetragCol = 0
    gebKlasseCol = 0
    gebTypCol = 0

    If Not IsPreiseSheet(ws) Then Exit Sub

    arbeitsauftragCol = FindColAnyExact(ws, Array( _
        "Arbeitsauftrag", _
        "Auftrag", _
        "Auftragsnummer" _
    ))

    fehlerartCol = FindColAnyExact(ws, Array( _
        "Fehlerart", _
        "Fehler Art" _
    ))

    regelIDCol = FindColAnyExact(ws, Array( _
        "Regel-ID", _
        "Regel ID", _
        "RegelID" _
    ))

    ecKlasseCol = FindColAnyExact(ws, Array( _
        "EC Klasse", _
        "EC-Klasse", _
        "ETIM-Klasse", _
        "ETIM Klasse" _
    ))

    betragCol = FindColExact(ws, "Betrag")

    gebBetragCol = FindColAnyExact(ws, Array( _
        "Gebühren Betrag", _
        "Gebührenbetrag" _
    ))

    gebKlasseCol = FindColAnyExact(ws, Array( _
        "Gebühren Klasse", _
        "Gebührenklasse" _
    ))

    gebTypCol = FindColAnyExact(ws, Array( _
        "Gebühren Typ", _
        "Gebührentyp" _
    ))

End Sub



' =========================================================
' PREIS-KEY-WERTE AUS EINER ZEILE LESEN
' =========================================================

Private Sub ReadPreiseKeyValues( _
    ByVal ws As Worksheet, _
    ByVal rowNumber As Long, _
    ByVal arbeitsauftragCol As Long, _
    ByVal fehlerartCol As Long, _
    ByVal regelIDCol As Long, _
    ByVal ecKlasseCol As Long, _
    ByVal betragCol As Long, _
    ByVal gebBetragCol As Long, _
    ByVal gebKlasseCol As Long, _
    ByVal gebTypCol As Long, _
    ByRef arbeitsauftrag As String, _
    ByRef fehlerart As String, _
    ByRef regelID As String, _
    ByRef ecKlasse As String, _
    ByRef betrag As String, _
    ByRef gebBetrag As String, _
    ByRef gebKlasse As String, _
    ByRef gebTyp As String _
)

    arbeitsauftrag = ""
    fehlerart = ""
    regelID = ""
    ecKlasse = ""
    betrag = ""
    gebBetrag = ""
    gebKlasse = ""
    gebTyp = ""

    If Not IsPreiseSheet(ws) Then Exit Sub

    If arbeitsauftragCol > 0 Then
        arbeitsauftrag = SafeText(ws.Cells(rowNumber, arbeitsauftragCol).value)
    End If

    If fehlerartCol > 0 Then
        fehlerart = SafeText(ws.Cells(rowNumber, fehlerartCol).value)
    End If

    If regelIDCol > 0 Then
        regelID = SafeText(ws.Cells(rowNumber, regelIDCol).value)
    End If

    If ecKlasseCol > 0 Then
        ecKlasse = SafeText(ws.Cells(rowNumber, ecKlasseCol).value)
    End If

    If betragCol > 0 Then
        betrag = SafeText(ws.Cells(rowNumber, betragCol).value)
    End If

    If gebBetragCol > 0 Then
        gebBetrag = SafeText(ws.Cells(rowNumber, gebBetragCol).value)
    End If

    If gebKlasseCol > 0 Then
        gebKlasse = SafeText(ws.Cells(rowNumber, gebKlasseCol).value)
    End If

    If gebTypCol > 0 Then
        gebTyp = SafeText(ws.Cells(rowNumber, gebTypCol).value)
    End If

End Sub


' =========================================================
' =========================================================
' BEMERKUNGEN SPEICHERN
' =========================================================
' =========================================================

Public Sub QS_Bemerkungen_Speichern()

    Dim wb As Workbook
    Dim logWb As Workbook
    Dim logWs As Worksheet
    Dim ws As Worksheet

    Dim enoCol As Long
    Dim fehlerCol As Long
    Dim bemCol As Long
    Dim beschCol As Long
    Dim mimeCol As Long
    Dim langCol As Long

    Dim arbeitsauftragCol As Long
    Dim fehlerartCol As Long
    Dim regelIDCol As Long
    Dim ecKlasseCol As Long
    Dim betragCol As Long
    Dim gebBetragCol As Long
    Dim gebKlasseCol As Long
    Dim gebTypCol As Long

    Dim lastRow As Long
    Dim lastLogRow As Long
    Dim NextRow As Long
    Dim r As Long
    Dim i As Long

    Dim eno As String
    Dim fehler As String
    Dim bemerkung As String
    Dim besch As String
    Dim mimeText As String
    Dim lang As String

    Dim arbeitsauftrag As String
    Dim fehlerart As String
    Dim regelID As String
    Dim ecKlasse As String
    Dim betrag As String
    Dim gebBetrag As String
    Dim gebKlasse As String
    Dim gebTyp As String

    Dim key As String
    Dim existingKey As String

    Dim savedCount As Long
    Dim newCount As Long
    Dim updatedCount As Long
    Dim processedSheets As Long
    Dim skippedSheets As Long
    Dim logWasAlreadyOpen As Boolean

    On Error GoTo Fehlerbehandlung

    Set wb = GetDataWorkbook()

    If wb Is Nothing Then
        MsgBox "Keine Daten-Arbeitsmappe gefunden.", vbCritical
        Exit Sub
    End If

    Set logWb = FindOpenWorkbookByPath(GetLogPath(wb))
    logWasAlreadyOpen = Not logWb Is Nothing

    If logWb Is Nothing Then
        Set logWb = OpenLogWorkbook(wb, False)
    End If

    Set logWs = logWb.Worksheets(1)
    logWs.Columns("J").Hidden = True

    If Not IsNewLogFormat(logWs) Then
        If Not logWasAlreadyOpen Then logWb.Close False

        MsgBox _
            "Die vorhandene Log-Datei hat nicht das erwartete Format." _
            & vbCrLf & vbCrLf & GetLogPath(wb), _
            vbCritical
        Exit Sub
    End If

    For Each ws In wb.Worksheets

        If ws.Visible <> xlSheetVisible Then GoTo NextSheet
        If LCase$(Trim$(ws.name)) = "übersicht" Then GoTo NextSheet

        enoCol = FindEldasColumn(ws)
        fehlerCol = FindFehlerColumn(ws)
        bemCol = FindBemerkungColumn(ws)

        beschCol = 0
        mimeCol = 0
        langCol = FindLanguageColumn(ws)

        If IsMediaAssetsSheet(ws) Then
            beschCol = FindMediaBeschColumn(ws)
            mimeCol = FindMediaMimeColumn(ws)

            If langCol = 0 Then
                langCol = FindMediaLanguageColumn(ws)
            End If
        End If

        Call FindPreiseKeyColumns( _
            ws, _
            arbeitsauftragCol, _
            fehlerartCol, _
            regelIDCol, _
            ecKlasseCol, _
            betragCol, _
            gebBetragCol, _
            gebKlasseCol, _
            gebTypCol _
        )

        If enoCol = 0 Or _
           bemCol = 0 Or _
           (fehlerCol = 0 And Not IsMediaAssetsSheet(ws)) Then

            skippedSheets = skippedSheets + 1
            Debug.Print _
                "ÜBERSPRUNGEN: " & ws.name & _
                " | ELDAS=" & enoCol & _
                " | FEHLER=" & fehlerCol & _
                " | BEMERKUNG=" & bemCol
            GoTo NextSheet
        End If

        

        processedSheets = processedSheets + 1

        lastRow = ws.Cells(ws.rows.count, enoCol).End(xlUp).Row
        If lastRow < FIRST_DATA_ROW Then GoTo NextSheet

        For r = FIRST_DATA_ROW To lastRow

            bemerkung = Trim$(SafeText(ws.Cells(r, bemCol).value))

            If bemerkung <> "" Then

                eno = SafeText(ws.Cells(r, enoCol).value)

                fehler = ""
                If fehlerCol > 0 Then
                    fehler = SafeText(ws.Cells(r, fehlerCol).value)
                End If

                If Trim$(eno) = "" Then GoTo NextRowSave

                If Not IsMediaAssetsSheet(ws) And Trim$(fehler) = "" Then
                    GoTo NextRowSave
                End If

                besch = ""
                mimeText = ""
                lang = ""

                If IsMediaAssetsSheet(ws) Then
                    If beschCol > 0 Then
                        besch = SafeText(ws.Cells(r, beschCol).value)
                    End If

                    If mimeCol > 0 Then
                        mimeText = SafeText(ws.Cells(r, mimeCol).value)
                    End If
                End If

                If langCol > 0 Then
                    lang = SafeText(ws.Cells(r, langCol).value)
                End If

                Call ReadPreiseKeyValues( _
                    ws, _
                    r, _
                    arbeitsauftragCol, _
                    fehlerartCol, _
                    regelIDCol, _
                    ecKlasseCol, _
                    betragCol, _
                    gebBetragCol, _
                    gebKlasseCol, _
                    gebTypCol, _
                    arbeitsauftrag, _
                    fehlerart, _
                    regelID, _
                    ecKlasse, _
                    betrag, _
                    gebBetrag, _
                    gebKlasse, _
                    gebTyp _
                )

                key = BuildBemerkungKey( _
                    ws.name, _
                    eno, _
                    fehler, _
                    besch, _
                    mimeText, _
                    lang, _
                    arbeitsauftrag, _
                    fehlerart, _
                    regelID, _
                    ecKlasse, _
                    betrag, _
                    gebBetrag, _
                    gebKlasse, _
                    gebTyp _
                )

                lastLogRow = logWs.Cells(logWs.rows.count, 10).End(xlUp).Row
                NextRow = 0

                If lastLogRow >= 2 Then
                    For i = 2 To lastLogRow
                        existingKey = SafeText(logWs.Cells(i, 10).value)

                        If StrComp(existingKey, key, vbTextCompare) = 0 Then
                            NextRow = i
                            Exit For
                        End If
                    Next i
                End If

                If NextRow = 0 Then
                    NextRow = logWs.Cells(logWs.rows.count, 1).End(xlUp).Row + 1
                    newCount = newCount + 1
                Else
                    updatedCount = updatedCount + 1
                End If

                logWs.Cells(NextRow, 1).value = Now
                logWs.Cells(NextRow, 2).value = ws.name
                logWs.Cells(NextRow, 3).value = eno
                logWs.Cells(NextRow, 4).value = fehler
                logWs.Cells(NextRow, 5).value = besch
                logWs.Cells(NextRow, 6).value = mimeText
                logWs.Cells(NextRow, 7).value = lang
                logWs.Cells(NextRow, 8).value = bemerkung
                logWs.Cells(NextRow, 9).value = Environ$("Username")
                logWs.Cells(NextRow, 10).value = key

                savedCount = savedCount + 1
            End If

NextRowSave:
        Next r

NextSheet:
    Next ws

    logWs.Columns("A:I").AutoFit
    logWs.Columns("J").Hidden = True
    logWb.Save

    If Not logWasAlreadyOpen Then logWb.Close False

    MsgBox _
        savedCount & " Bemerkungen verarbeitet." _
        & vbCrLf & vbCrLf _
        & "Neue Einträge: " & newCount _
        & vbCrLf _
        & "Aktualisierte Einträge: " & updatedCount _
        & vbCrLf & vbCrLf _
        & "Verarbeitete Blätter: " & processedSheets _
        & vbCrLf _
        & "Übersprungene Blätter: " & skippedSheets _
        & vbCrLf & vbCrLf _
        & "Log-Datei:" _
        & vbCrLf _
        & GetLogPath(wb), _
        vbInformation

    Exit Sub

Fehlerbehandlung:
    Dim saveError As String
    saveError = Err.Description

    On Error Resume Next
    If Not logWb Is Nothing Then
        If Not logWasAlreadyOpen Then logWb.Close False
    End If
    On Error GoTo 0

    MsgBox _
        "Fehler beim Speichern der Bemerkungen:" _
        & vbCrLf & vbCrLf & saveError, _
        vbCritical

End Sub


' =========================================================
' =========================================================
' BEMERKUNGEN LADEN
' =========================================================
' =========================================================

Public Sub QS_Bemerkungen_Laden()
    Dim datenMappe As Workbook
    Set datenMappe = GetDataWorkbook()
    If datenMappe Is Nothing Then
        MsgBox "Keine Daten-Arbeitsmappe gefunden.", vbCritical
        Exit Sub
    End If
    Call QS_Bemerkungen_Laden_Internal(datenMappe, True)
End Sub

Private Function QS_Bemerkungen_Laden_Internal(ByVal wb As Workbook, ByVal meldungAnzeigen As Boolean) As Boolean

    Dim logWb As Workbook
    Dim logWs As Worksheet
    Dim ws As Worksheet
    Dim logPath As String

    Dim enoCol As Long
    Dim fehlerCol As Long
    Dim bemCol As Long
    Dim beschCol As Long
    Dim mimeCol As Long
    Dim langCol As Long

    Dim arbeitsauftragCol As Long
    Dim fehlerartCol As Long
    Dim regelIDCol As Long
    Dim ecKlasseCol As Long
    Dim betragCol As Long
    Dim gebBetragCol As Long
    Dim gebKlasseCol As Long
    Dim gebTypCol As Long

    Dim lastLogRow As Long
    Dim lastDataRow As Long
    Dim i As Long
    Dim r As Long

    Dim eno As String
    Dim fehler As String
    Dim besch As String
    Dim mimeText As String
    Dim lang As String

    Dim arbeitsauftrag As String
    Dim fehlerart As String
    Dim regelID As String
    Dim ecKlasse As String
    Dim betrag As String
    Dim gebBetrag As String
    Dim gebKlasse As String
    Dim gebTyp As String

    Dim logBemerkung As String
    Dim dataKey As String
    Dim logKey As String
    Dim dict As Object

    Dim loadedCount As Long
    Dim notFoundCount As Long
    Dim processedSheets As Long
    Dim skippedSheets As Long
    Dim logWasAlreadyOpen As Boolean

    On Error GoTo Fehlerbehandlung

    logPath = GetLogPath(wb)

    If Dir(logPath) = "" Then
        MsgBox _
            "Keine Log-Datei gefunden:" _
            & vbCrLf & vbCrLf & logPath _
            & vbCrLf & vbCrLf _
            & "Bitte zuerst Bemerkungen_Speichern ausführen.", _
            vbExclamation
        Exit Function
    End If

    Set logWb = FindOpenWorkbookByPath(logPath)
    logWasAlreadyOpen = Not logWb Is Nothing

    If logWb Is Nothing Then
        Set logWb = Workbooks.Open( _
            fileName:=logPath, _
            readOnly:=True _
        )
    End If

    Set logWs = logWb.Worksheets(1)
    logWs.Columns("J").Hidden = True

    If Not IsNewLogFormat(logWs) Then
        If Not logWasAlreadyOpen Then logWb.Close False

        MsgBox _
            "Die Log-Datei hat nicht das erwartete Format." _
            & vbCrLf & vbCrLf & logPath, _
            vbCritical
        Exit Function
    End If

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    lastLogRow = logWs.Cells(logWs.rows.count, 10).End(xlUp).Row

    For i = 2 To lastLogRow

        logBemerkung = SafeText(logWs.Cells(i, 8).value)
        logKey = SafeText(logWs.Cells(i, 10).value)

        If Trim$(logBemerkung) <> "" And Trim$(logKey) <> "" Then
            If dict.Exists(logKey) Then
                dict(logKey) = logBemerkung
            Else
                dict.Add logKey, logBemerkung
            End If
        End If

    Next i

    For Each ws In wb.Worksheets

        If ws.Visible <> xlSheetVisible Then GoTo NextSheetLoad
        If LCase$(Trim$(ws.name)) = "übersicht" Then GoTo NextSheetLoad

        enoCol = FindEldasColumn(ws)
        fehlerCol = FindFehlerColumn(ws)
        bemCol = FindBemerkungColumn(ws)

        beschCol = 0
        mimeCol = 0
        langCol = FindLanguageColumn(ws)

        If IsMediaAssetsSheet(ws) Then
            beschCol = FindMediaBeschColumn(ws)
            mimeCol = FindMediaMimeColumn(ws)

            If langCol = 0 Then
                langCol = FindMediaLanguageColumn(ws)
            End If
        End If

        Call FindPreiseKeyColumns( _
            ws, _
            arbeitsauftragCol, _
            fehlerartCol, _
            regelIDCol, _
            ecKlasseCol, _
            betragCol, _
            gebBetragCol, _
            gebKlasseCol, _
            gebTypCol _
        )

        If enoCol = 0 Or _
           bemCol = 0 Or _
           (fehlerCol = 0 And Not IsMediaAssetsSheet(ws)) Then

            skippedSheets = skippedSheets + 1
            Debug.Print _
                "ÜBERSPRUNGEN: " & ws.name & _
                " | ELDAS=" & enoCol & _
                " | FEHLER=" & fehlerCol & _
                " | BEMERKUNG=" & bemCol
            GoTo NextSheetLoad
        End If

        

        processedSheets = processedSheets + 1

        lastDataRow = ws.Cells(ws.rows.count, enoCol).End(xlUp).Row
        If lastDataRow < FIRST_DATA_ROW Then GoTo NextSheetLoad

        For r = FIRST_DATA_ROW To lastDataRow

            eno = SafeText(ws.Cells(r, enoCol).value)

            fehler = ""
            If fehlerCol > 0 Then
                fehler = SafeText(ws.Cells(r, fehlerCol).value)
            End If

            If Trim$(eno) = "" Then GoTo NextRowLoad

            If Not IsMediaAssetsSheet(ws) And Trim$(fehler) = "" Then
                GoTo NextRowLoad
            End If

            besch = ""
            mimeText = ""
            lang = ""

            If IsMediaAssetsSheet(ws) Then
                If beschCol > 0 Then
                    besch = SafeText(ws.Cells(r, beschCol).value)
                End If

                If mimeCol > 0 Then
                    mimeText = SafeText(ws.Cells(r, mimeCol).value)
                End If
            End If

            If langCol > 0 Then
                lang = SafeText(ws.Cells(r, langCol).value)
            End If

            Call ReadPreiseKeyValues( _
                ws, _
                r, _
                arbeitsauftragCol, _
                fehlerartCol, _
                regelIDCol, _
                ecKlasseCol, _
                betragCol, _
                gebBetragCol, _
                gebKlasseCol, _
                gebTypCol, _
                arbeitsauftrag, _
                fehlerart, _
                regelID, _
                ecKlasse, _
                betrag, _
                gebBetrag, _
                gebKlasse, _
                gebTyp _
            )

            dataKey = BuildBemerkungKey( _
                ws.name, _
                eno, _
                fehler, _
                besch, _
                mimeText, _
                lang, _
                arbeitsauftrag, _
                fehlerart, _
                regelID, _
                ecKlasse, _
                betrag, _
                gebBetrag, _
                gebKlasse, _
                gebTyp _
            )

            If dict.Exists(dataKey) Then
                ws.Cells(r, bemCol).value = dict(dataKey)
                loadedCount = loadedCount + 1
            Else
                notFoundCount = notFoundCount + 1
            End If

NextRowLoad:
        Next r

NextSheetLoad:
    Next ws

    If Not logWasAlreadyOpen Then logWb.Close False

    QS_Bemerkungen_Laden_Internal = True
    If meldungAnzeigen Then MsgBox _
        loadedCount & " Bemerkungen erfolgreich geladen." _
        & vbCrLf & vbCrLf _
        & "Keine passende Bemerkung: " & notFoundCount _
        & vbCrLf & vbCrLf _
        & "Verarbeitete Blätter: " & processedSheets _
        & vbCrLf _
        & "Übersprungene Blätter: " & skippedSheets _
        & vbCrLf & vbCrLf _
        & "Verwendete Log-Datei:" _
        & vbCrLf _
        & logPath, _
        vbInformation

    Exit Function

Fehlerbehandlung:
    Dim loadError As String
    loadError = Err.Description

    On Error Resume Next
    If Not logWb Is Nothing Then
        If Not logWasAlreadyOpen Then logWb.Close False
    End If
    On Error GoTo 0

    If meldungAnzeigen Then MsgBox _
        "Fehler beim Laden der Bemerkungen:" _
        & vbCrLf & vbCrLf & loadError, _
        vbCritical

End Function



' ============================================================
' QS BEMERKUNGEN-LOG PER OUTLOOK SENDEN
' ============================================================

Public Sub QS_Bemerkungen_Log_Senden()
    Const EMPFAENGER As String = "auftrag@eldas.ch"
    Dim wb As Workbook
    Dim auftragsnummer As String
    Dim dateipfad As String
    Dim dateiname As String
    Dim outlookApp As Object
    Dim outlookMail As Object
    Dim fehlerText As String

    On Error GoTo fehler
    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        MsgBox "Bitte zuerst den QS-Bericht in Excel öffnen.", vbExclamation, "QS-Bericht fehlt"
        Exit Sub
    End If
    If Not IsDataWorkbookCandidate(wb) Then
        MsgBox "Die aktive Arbeitsmappe ist kein QS-Bericht. Bitte den QS-Bericht aktivieren.", vbExclamation
        Exit Sub
    End If
    auftragsnummer = GetAuftragsnummer(wb.name)
    If auftragsnummer = "" Then
        MsgBox "Keine Auftragsnummer im Dateinamen gefunden (A-...).", vbExclamation
        Exit Sub
    End If
    If Len(wb.Path) = 0 Then
        MsgBox "Bitte den QS-Bericht zuerst speichern.", vbExclamation
        Exit Sub
    End If
    If wb.readOnly Then
        MsgBox "Der QS-Bericht ist schreibgeschuetzt. Versand abgebrochen.", vbExclamation
        Exit Sub
    End If
    dateipfad = wb.fullName
    dateiname = wb.name

    ' Bemerkungen aus dem passenden Log in den ORIGINALBERICHT uebernehmen.
    ' Bei fehlendem/ungueltigem Log oder Ladefehler wird nicht versendet.
    If Not QS_Bemerkungen_Laden_Internal(wb, False) Then
        MsgBox "Bemerkungen konnten nicht vollstaendig geladen werden. " & _
               "Der QS-Bericht wurde nicht versendet. Bitte Log-Datei und Bericht pruefen.", _
               vbCritical, "Versand abgebrochen"
        Exit Sub
    End If

    ' Original speichern; erst nach erfolgreichem Speichern versenden.
    wb.Save

    ' Die gespeicherte Originaldatei vor dem Versand schliessen.
    ' Der Pfad und Dateiname wurden vorher gesichert.
    wb.Close SaveChanges:=False
    Set wb = Nothing

    On Error Resume Next
    Set outlookApp = GetObject(, "Outlook.Application")
    If outlookApp Is Nothing Then Set outlookApp = CreateObject("Outlook.Application")
    On Error GoTo fehler
    If outlookApp Is Nothing Then
        MsgBox "Outlook konnte nicht gestartet werden. Der QS-Bericht wurde gespeichert, aber nicht versendet.", vbCritical
        Exit Sub
    End If

    Set outlookMail = outlookApp.CreateItem(0)
    With outlookMail
        .To = EMPFAENGER
        .Subject = auftragsnummer & " – QSTool Report"
        .Body = "Report aus QSTool zu " & auftragsnummer
        .Attachments.Add dateipfad
        .Send
    End With

    MsgBox dateiname & " wurde mit den geladenen Bemerkungen gespeichert, geschlossen und auftrag@eldas.ch gesendet.", vbInformation, "QS-Bericht gesendet"

    ' Nur Excel dieser Instanz beenden, wenn keine weiteren Benutzerdateien
    ' mehr offen sind. Andere Excel-Prozesse werden nicht beruehrt.
    ' Auch versteckte Arbeitsmappen (ausser PERSONAL.XLSB) verhindern das Beenden.
    Dim andereMappe As Workbook
    For Each andereMappe In Application.Workbooks
        If Not andereMappe.IsAddin Then
            If StrComp(andereMappe.name, "PERSONAL.XLSB", vbTextCompare) <> 0 Then
                Exit Sub
            End If
        End If
    Next andereMappe

    ' Kann eine normale Excel-Speichernachfrage ausloesen, z.B. fuer PERSONAL.XLSB.
    ' Keine DisplayAlerts-Unterdrueckung: andere Dateien nie stillschweigend schliessen.
    Application.Quit
    Exit Sub
fehler:
    fehlerText = "Fehler " & Err.Number & ": " & Err.Description
    MsgBox "Der Versand wurde nicht abgeschlossen." & vbCrLf & vbCrLf & fehlerText, vbCritical, "Fehler"
End Sub



' ============================================================
' AUFTRAGSNUMMER AUS DATEINAMEN ERMITTELN
'
' Die Anzahl der Stellen nach A- ist egal.
'
' Beispiele:
'
' A-1
' A-123
' A-13619
' A-123456789
'
' werden alle erkannt.
' ============================================================

Private Function GetAuftragsnummer(ByVal dateiname As String) As String

    Dim startPos As Long
    Dim pos As Long
    Dim zeichen As String
    Dim nummer As String


    GetAuftragsnummer = ""


    ' A- im Dateinamen suchen

    startPos = InStr(1, dateiname, "A-", vbTextCompare)

    If startPos = 0 Then
        Exit Function
    End If


    ' Position direkt hinter A-

    pos = startPos + 2


    ' Alle nachfolgenden Ziffern lesen

    Do While pos <= Len(dateiname)

        zeichen = Mid$(dateiname, pos, 1)

        If zeichen >= "0" And zeichen <= "9" Then
            nummer = nummer & zeichen
        Else
            Exit Do
        End If

        pos = pos + 1

    Loop


    ' Es muss mindestens eine Ziffer vorhanden sein

    If nummer = "" Then
        Exit Function
    End If


    GetAuftragsnummer = "A-" & nummer

End Function



' ============================================================
' PRÜFEN, OB DIE LOG-DATEI IN EXCEL GEÖFFNET IST
' ============================================================

Private Function BemerkungenLogIstGeoeffnet(ByVal auftragsnummer As String) As Boolean

    Dim wb As Workbook
    Dim gesuchterName As String


    gesuchterName = "QS_" & auftragsnummer & "_Bemerkungen_Log"

    BemerkungenLogIstGeoeffnet = False


    For Each wb In Application.Workbooks

        If InStr(1, wb.name, gesuchterName, vbTextCompare) > 0 Then
            BemerkungenLogIstGeoeffnet = True
            Exit Function
        End If

    Next wb

End Function



' ============================================================
' PRÜFEN, OB DIE DATEI GESPERRT IST
'
' Damit wird auch erkannt, wenn die Datei beispielsweise
' in einer zweiten Excel-Instanz geöffnet wurde.
' ============================================================

Private Function DateiIstGesperrt(ByVal dateipfad As String) As Boolean

    Dim fileNr As Integer
    Dim fehlerNummer As Long


    DateiIstGesperrt = False

    fileNr = FreeFile


    On Error Resume Next

    Open dateipfad For Binary Access Read Write Lock Read Write As #fileNr

    fehlerNummer = Err.Number


    If fehlerNummer = 0 Then
        Close #fileNr
    Else
        DateiIstGesperrt = True
    End If


    Err.Clear

    On Error GoTo 0

End Function




