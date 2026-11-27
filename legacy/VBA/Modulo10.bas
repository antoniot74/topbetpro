Attribute VB_Name = "Modulo10"
Dim fs_rows_length As Long, cntx As Long, fine As Boolean
Public fs_input, http
Dim rwwww As Integer: Dim n As Integer
    Dim tmr As Single
    Sub howlong(tempp As Boolean)
    If tempp = True Then: tmr = Timer: Else: tm = Timer - tmr: MsgBox tm
    End Sub
Sub writer(temp As Variant, openwrite As Boolean)
    If openwrite = True Then
    ff = FreeFile: Open ThisWorkbook.Path & "\myFile1.txt" For Output As ff: Write #ff, temp: Close ff
    Else: Set ws = CreateObject("WScript.Shell"): ws.Run ThisWorkbook.Path & "\myFile1.txt": Set ws = Nothing
    End If
End Sub
Sub optimize(n_optimize As Boolean)
    Select Case n_optimize
    Case True: Application.ScreenUpdating = False: Application.StatusBar = False: Application.Calculation = xlManual: Application.EnableEvents = False
    Case False: Application.ScreenUpdating = True: Application.StatusBar = True: Application.Calculation = xlAutomatic: Application.EnableEvents = True
    End Select
End Sub
Sub Download_site(site, library As Boolean, temp)
    Select Case library
    Case True: Set http = CreateObject("MSXML2.XMLHTTP"): Case False: End Select
    http.Open "GET", site, False
    http.Send
    temp = http.responseText
End Sub
Sub getMS_Corner()
 Dim match_id As String
 On Error Resume Next
    optimize (True)
    clearParsed1 'Get Matches
    Call Download_site(Sheets("SET").Range("D1").Value, True, fs_input)
    Application.Calculation = xlCalculationManual
    Set objRegExp = CreateObject("VBScript.RegExp")
    objRegExp.Global = True: objRegExp.MultiLine = True
    objRegExp.Pattern = "<iframe (.*?)data-orig-src=""(.*?)"""
    If objRegExp.Test(fs_input) = True Then
            Set objMatches = objRegExp.Execute(fs_input)
            g_table = objMatches.Item(0).submatches(1)
        End If
    Call Download_site(g_table, True, fs_input)
            objRegExp.Pattern = "T MC.*?sheet-button-(.*?)'"
    If objRegExp.Test(fs_input) = True Then
            Set objMatches1 = objRegExp.Execute(fs_input)
            tabless = objMatches1.Item(0).submatches(0)
        End If
        objRegExp.Pattern = "div id=""" & tabless & """(.*?)</table>"
    If objRegExp.Test(fs_input) = True Then
            Set objMatches = objRegExp.Execute(fs_input)
            tablesss = objMatches.Item(0).submatches(0)
        End If
        objRegExp.Pattern = "<td.*?>(.*?)</td>"
        If objRegExp.Test(tablesss) = True Then
            Set objMatches3 = objRegExp.Execute(tablesss)
            cntx2 = objMatches3.Count
            n = 0: rwwww = 1
            Sheets("T1").Select
                For m1 = 24 To cntx2 - 1
                n = n + 1
                    If objMatches3.Item(m1).submatches(0) <> "" Then
                    Sheets("T1").Cells(rwwww, n).Value = objMatches3.Item(m1).submatches(0)
                    Else
                    n = n - 1
                    End If
                    If n = 12 Then n = 0: rwwww = rwwww + 1
                Next m1
        End If
                      objRegExp.Pattern = "COR F.*?sheet-button-(.*?)'"
    If objRegExp.Test(fs_input) = True Then
            Set objMatches1 = objRegExp.Execute(fs_input)
            tabless = objMatches1.Item(0).submatches(0)
        End If
        objRegExp.Pattern = "div id=""" & tabless & """(.*?)</table>"
    If objRegExp.Test(fs_input) = True Then
            Set objMatches = objRegExp.Execute(fs_input)
            tablesss = objMatches.Item(0).submatches(0)
        End If
        objRegExp.Pattern = "<td.*?>(.*?)</td>"
        If objRegExp.Test(tablesss) = True Then
            Set objMatches3 = objRegExp.Execute(tablesss)
            cntx2 = objMatches3.Count
            n = 0: rwwww = 1
            Sheets("T2").Select
                For m1 = 24 To cntx2 - 1
                n = n + 1
                    If objMatches3.Item(m1).submatches(0) <> "" Then
                    Sheets("T2").Cells(rwwww, n).Value = objMatches3.Item(m1).submatches(0)
                    Else
                    n = n - 1
                    End If
                    If n = 12 Then n = 0: rwwww = rwwww + 1
                Next m1
            
        End If
                      objRegExp.Pattern = "COR A.*?sheet-button-(.*?)'"
    If objRegExp.Test(fs_input) = True Then
            Set objMatches1 = objRegExp.Execute(fs_input)
            tabless = objMatches1.Item(0).submatches(0)
        End If
        objRegExp.Pattern = "div id=""" & tabless & """(.*?)</table>"
    If objRegExp.Test(fs_input) = True Then
            Set objMatches = objRegExp.Execute(fs_input)
            tablesss = objMatches.Item(0).submatches(0)
        End If
        objRegExp.Pattern = "<td.*?>(.*?)</td>"
        If objRegExp.Test(tablesss) = True Then
            Set objMatches3 = objRegExp.Execute(tablesss)
            cntx2 = objMatches3.Count
            n = 0: rwwww = 1
            Sheets("T3").Select
                For m1 = 24 To cntx2 - 1
                n = n + 1
                    If objMatches3.Item(m1).submatches(0) <> "" Then
                    Sheets("T3").Cells(rwwww, n).Value = objMatches3.Item(m1).submatches(0)
                    Else
                    n = n - 1
                    End If
                    If n = 12 Then n = 0: rwwww = rwwww + 1
                Next m1
            
        End If
    Sheets("T1").Visible = xlSheetVeryHidden
    Sheets("T2").Visible = xlSheetVeryHidden
    Sheets("T3").Visible = xlSheetVeryHidden
    Sheets("SET").Visible = xlSheetVeryHidden
    Sheets("LINK").Visible = xlSheetVeryHidden
    Sheets("LISTE").Select
    optimize (False)
End Sub

Sub clearParsed1()
    Sheets("T1").Visible = True
    Sheets("T2").Visible = True
    Sheets("T3").Visible = True
    Sheets("SET").Visible = True
    Sheets("LINK").Visible = True
    Sheets("T1").Range("A1:L50").ClearContents
    Sheets("T2").Range("A1:L50").ClearContents
    Sheets("T3").Range("A1:L50").ClearContents
End Sub

Sub NascondiTuttiIFogli()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Sheets
        If (ws.Name <> "LISTE") And (ws.Name <> "TIPS") Then ws.Visible = xlSheetVeryHidden
    Next ws
End Sub

Sub Row_Succ_Filtro()
    Dim ws As Worksheet
    Dim rng As Range
    Dim cell As Range
    Dim nextCell As Range
    Dim totalRighe As Long

    Set ws = ActiveSheet
    Set rng = ws.AutoFilter.Range.SpecialCells(xlCellTypeVisible)
    
    For Each cell In rng
        If cell.Row > ActiveCell.Row Then
            Set nextCell = cell
            Exit For
        End If
    Next cell

    If Not nextCell Is Nothing Then
        nextCell.Select
    Else
        fine = True
        
    End If
  Sheets("LISTE").Select
   If ActiveCell.Column = 1 Then ActiveCell.Offset(, 8).Select
   If ActiveCell.Column <> 1 Then
    Cells(ActiveCell.Row, 9).Select
   End If
End Sub

Sub ContaRigheSelezionate()
    Dim ws As Worksheet
    Dim rng As Range
    Dim righeSelezionate As Long
    Dim cella As Range

    Set ws = ActiveSheet
    Set rng = Selection ' Ottiene la selezione corrente

    righeSelezionate = 0
    For i = 1 To 5000
        SpostarsiRigaSuccessiva
    righeSelezionate = i
     If fine = True Then Exit For
    Next i

    MsgBox "Totale righe selezionate visibili: " & righeSelezionate
End Sub
