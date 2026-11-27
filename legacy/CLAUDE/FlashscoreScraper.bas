'=====================================================================
' Flashscore Feed Scraper - Macro VBA per Excel
'=====================================================================
' Questa macro chiama direttamente il feed Flashscore e importa
' i dati delle partite nel foglio attivo di Excel.
'
' SETUP:
'   1. Apri Excel e premi Alt+F11 per aprire l'editor VBA
'   2. Menu Strumenti > Riferimenti, attiva:
'      - Microsoft WinHTTP Services, version 5.1
'      (oppure Microsoft XML, v6.0 se preferisci XMLHTTP)
'   3. Inserisci > Modulo, incolla questo codice
'   4. Chiudi l'editor e premi Alt+F8 per eseguire "ImportaFlashscore"
'
' NOTA: Se "Microsoft WinHTTP Services" non è disponibile,
'       il codice usa MSXML2.XMLHTTP come fallback.
'=====================================================================

Option Explicit

' ─── Costanti ─────────────────────────────────────────────────────
Private Const FEED_URL As String = "https://www.flashscore.com/x/feed/f_1_-4_2_ru_1"
Private Const FSIGN_HEADER As String = "SW9D1eZo"

' ─── Entry Point ──────────────────────────────────────────────────
Public Sub ImportaFlashscore()

    Dim http As Object
    Dim rawResponse As String
    Dim ws As Worksheet

    Application.ScreenUpdating = False
    Application.StatusBar = "Scaricamento dati da Flashscore..."

    ' Crea oggetto HTTP
    On Error Resume Next
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    If http Is Nothing Then
        Set http = CreateObject("MSXML2.XMLHTTP")
    End If
    On Error GoTo ErrorHandler

    If http Is Nothing Then
        MsgBox "Impossibile creare l'oggetto HTTP." & vbCrLf & _
               "Verifica che WinHTTP o MSXML2 siano disponibili.", _
               vbCritical, "Errore"
        GoTo Cleanup
    End If

    ' Esegui la richiesta
    http.Open "GET", FEED_URL, False
    http.setRequestHeader "X-Fsign", FSIGN_HEADER
    http.setRequestHeader "User-Agent", "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    http.setRequestHeader "Accept", "*/*"
    http.setRequestHeader "Accept-Language", "en-US,en;q=0.9"
    http.setRequestHeader "Referer", "https://www.flashscore.com/"
    http.send

    ' Controlla risposta
    If http.Status <> 200 Then
        MsgBox "Errore HTTP: " & http.Status & " - " & http.statusText, _
               vbCritical, "Errore"
        GoTo Cleanup
    End If

    rawResponse = http.responseText

    If Len(rawResponse) = 0 Then
        MsgBox "Il feed ha restituito una risposta vuota.", _
               vbExclamation, "Attenzione"
        GoTo Cleanup
    End If

    Application.StatusBar = "Parsing dei dati..."

    ' Prepara il foglio
    Set ws = PrepareSheet()

    ' Parsa e scrivi i dati
    Dim matchCount As Long
    matchCount = ParseAndWrite(rawResponse, ws)

    ' Formattazione finale
    FormatSheet ws, matchCount

    Application.StatusBar = False
    MsgBox "Importazione completata!" & vbCrLf & _
           "Partite trovate: " & matchCount, _
           vbInformation, "Flashscore Scraper"

    GoTo Cleanup

ErrorHandler:
    MsgBox "Errore: " & Err.Description & " (Codice: " & Err.Number & ")", _
           vbCritical, "Errore"

Cleanup:
    Set http = Nothing
    Application.ScreenUpdating = True
    Application.StatusBar = False

End Sub


' ─── Prepara il foglio con gli header ────────────────────────────
Private Function PrepareSheet() As Worksheet

    Dim ws As Worksheet

    ' Crea o pulisci il foglio "Flashscore"
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Flashscore")
    On Error GoTo 0

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add
        ws.Name = "Flashscore"
    Else
        ws.Cells.Clear
    End If

    ' Header
    Dim headers As Variant
    headers = Array("Paese", "Campionato", "Data/Ora", "Casa", _
                    "Gol Casa", "Gol Ospite", "Ospite", "Stato", _
                    "HT Casa", "HT Ospite", "Minuto", "ID Partita")

    Dim i As Long
    For i = 0 To UBound(headers)
        ws.Cells(1, i + 1).Value = headers(i)
    Next i

    ' Stile header
    With ws.Range("A1:L1")
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(43, 87, 151)
        .HorizontalAlignment = xlCenter
    End With

    ' Larghezza colonne
    ws.Columns("A").ColumnWidth = 18  ' Paese
    ws.Columns("B").ColumnWidth = 30  ' Campionato
    ws.Columns("C").ColumnWidth = 18  ' Data/Ora
    ws.Columns("D").ColumnWidth = 25  ' Casa
    ws.Columns("E").ColumnWidth = 10  ' Gol Casa
    ws.Columns("F").ColumnWidth = 10  ' Gol Ospite
    ws.Columns("G").ColumnWidth = 25  ' Ospite
    ws.Columns("H").ColumnWidth = 16  ' Stato
    ws.Columns("I").ColumnWidth = 10  ' HT Casa
    ws.Columns("J").ColumnWidth = 10  ' HT Ospite
    ws.Columns("K").ColumnWidth = 10  ' Minuto
    ws.Columns("L").ColumnWidth = 20  ' ID Partita

    Set PrepareSheet = ws

End Function


' ─── Parser del feed ─────────────────────────────────────────────
Private Function ParseAndWrite(rawText As String, ws As Worksheet) As Long

    Dim lines() As String
    Dim currentLeague As String
    Dim currentCountry As String
    Dim row As Long
    Dim i As Long

    row = 2  ' Prima riga dati (sotto header)
    currentLeague = ""
    currentCountry = ""

    ' Il feed usa diversi possibili separatori di riga
    ' Prova prima con "~" preceduto/seguito da chr(172) = ¬
    Dim separator As String
    separator = "~"

    ' Sostituisci le varianti di separatore
    rawText = Replace(rawText, ChrW(172) & "~", "~")
    rawText = Replace(rawText, "~" & ChrW(172), "~")

    lines = Split(rawText, "~")

    For i = 0 To UBound(lines)
        Dim line As String
        line = Trim(lines(i))

        If Len(line) = 0 Then GoTo NextLine

        ' Estrai i campi dalla riga
        Dim fields As Object
        Set fields = ExtractFields(line)

        If fields.Count = 0 Then GoTo NextLine

        ' Se è un header di campionato
        If fields.Exists("ZA") Or fields.Exists("AJ") Then
            If fields.Exists("ZA") Then currentLeague = fields("ZA")
            If fields.Exists("AJ") Then currentLeague = fields("AJ")
            If fields.Exists("ZB") Then currentCountry = fields("ZB")
            If fields.Exists("AN") Then currentCountry = fields("AN")
            GoTo NextLine
        End If

        ' Se è una partita (ha almeno una squadra)
        If fields.Exists("AE") Or fields.Exists("AF") Then

            ws.Cells(row, 1).Value = currentCountry                  ' Paese
            ws.Cells(row, 2).Value = currentLeague                   ' Campionato

            ' Data/Ora da timestamp Unix
            If fields.Exists("AD") Then
                On Error Resume Next
                Dim ts As Double
                ts = CDbl(fields("AD"))
                If ts > 0 Then
                    ws.Cells(row, 3).Value = DateAdd("s", ts, #1/1/1970#)
                    ws.Cells(row, 3).NumberFormat = "dd/mm/yyyy hh:mm"
                End If
                On Error GoTo 0
            End If

            If fields.Exists("AE") Then ws.Cells(row, 4).Value = fields("AE")   ' Casa
            If fields.Exists("AG") Then ws.Cells(row, 5).Value = fields("AG")   ' Gol Casa
            If fields.Exists("AH") Then ws.Cells(row, 6).Value = fields("AH")   ' Gol Ospite
            If fields.Exists("AF") Then ws.Cells(row, 7).Value = fields("AF")   ' Ospite

            ' Stato
            If fields.Exists("AI") Then
                ws.Cells(row, 8).Value = TranslateStatus(fields("AI"))
            End If

            If fields.Exists("AO") Then ws.Cells(row, 9).Value = fields("AO")   ' HT Casa
            If fields.Exists("AP") Then ws.Cells(row, 10).Value = fields("AP")  ' HT Ospite
            If fields.Exists("AR") Then ws.Cells(row, 11).Value = fields("AR")  ' Minuto
            If fields.Exists("AA") Then ws.Cells(row, 12).Value = fields("AA")  ' ID

            row = row + 1
        End If

NextLine:
    Next i

    ParseAndWrite = row - 2  ' Numero partite

End Function


' ─── Estrae i campi CODICE÷VALORE da una riga ───────────────────
Private Function ExtractFields(line As String) As Object

    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")

    Dim parts() As String
    Dim j As Long
    Dim sep As String

    ' Il separatore di campo è ¬ (chr 172) oppure il carattere ÷ separa codice da valore
    sep = ChrW(172)  ' ¬

    ' Rimuovi caratteri iniziali/finali
    line = Replace(line, vbCr, "")
    line = Replace(line, vbLf, "")

    parts = Split(line, sep)

    For j = 0 To UBound(parts)
        Dim part As String
        part = Trim(parts(j))

        If Len(part) > 2 Then
            ' Cerca il separatore ÷ (ChrW(247))
            Dim divPos As Long
            divPos = InStr(part, ChrW(247))

            If divPos > 0 Then
                Dim code As String
                Dim value As String
                code = Left(part, divPos - 1)
                value = Mid(part, divPos + 1)

                If Len(code) = 2 And code Like "[A-Z][A-Z]" Then
                    If Not dict.Exists(code) Then
                        dict.Add code, value
                    End If
                End If
            End If
        End If
    Next j

    Set ExtractFields = dict

End Function


' ─── Traduce i codici stato ──────────────────────────────────────
Private Function TranslateStatus(statusCode As String) As String

    Select Case statusCode
        Case "1": TranslateStatus = "Non iniziata"
        Case "2": TranslateStatus = "In corso"
        Case "3": TranslateStatus = "Terminata"
        Case "4": TranslateStatus = "Dopo supplementari"
        Case "5": TranslateStatus = "Dopo rigori"
        Case "6": TranslateStatus = "Sospesa"
        Case "7": TranslateStatus = "Interrotta"
        Case "8": TranslateStatus = "Cancellata"
        Case "9": TranslateStatus = "Rinviata"
        Case "10": TranslateStatus = "Abbandonata"
        Case "11": TranslateStatus = "Walkover"
        Case "12": TranslateStatus = "Da confermare"
        Case "17": TranslateStatus = "Primo tempo"
        Case "18": TranslateStatus = "Intervallo"
        Case "19": TranslateStatus = "Secondo tempo"
        Case "20": TranslateStatus = "1° supplementare"
        Case "21": TranslateStatus = "2° supplementare"
        Case "22": TranslateStatus = "Rigori"
        Case Else: TranslateStatus = statusCode
    End Select

End Function


' ─── Formattazione finale del foglio ─────────────────────────────
Private Sub FormatSheet(ws As Worksheet, matchCount As Long)

    If matchCount = 0 Then Exit Sub

    Dim lastRow As Long
    lastRow = matchCount + 1

    ' Righe alternate
    Dim r As Long
    For r = 2 To lastRow
        If r Mod 2 = 0 Then
            ws.Range("A" & r & ":L" & r).Interior.Color = RGB(242, 242, 242)
        End If
    Next r

    ' Bordi sottili
    With ws.Range("A1:L" & lastRow).Borders
        .LineStyle = xlContinuous
        .Weight = xlThin
        .Color = RGB(204, 204, 204)
    End With

    ' Allineamento punteggi al centro
    ws.Range("E2:F" & lastRow).HorizontalAlignment = xlCenter
    ws.Range("I2:K" & lastRow).HorizontalAlignment = xlCenter

    ' Filtro automatico
    ws.Range("A1:L" & lastRow).AutoFilter

    ' Blocca prima riga
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = True

    ' Aggiorna timestamp
    ws.Range("A" & lastRow + 2).Value = "Ultimo aggiornamento: " & Format(Now, "dd/mm/yyyy hh:mm:ss")
    ws.Range("A" & lastRow + 2).Font.Italic = True
    ws.Range("A" & lastRow + 2).Font.Color = RGB(128, 128, 128)

End Sub
