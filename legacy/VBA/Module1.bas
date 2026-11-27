Attribute VB_Name = "Module1"
Public fs_input, http, howlongg As Long, h_a(4, 1), sourcer, suffix, responseText, howlongg15
Dim fs_rows_length As Long
Dim cntx As Long
Sub getMS()
    On Error Resume Next
    optimize (True)
    clearParsed
    clearMain
    Columns("E:H").Hidden = False
    Sheets("LISTE").Range("Y1").Value = id
    timezone = Sheets("LISTE").Range("X2").Value - 1
    dayzone = Sheets("LISTE").Range("Z2").Value - 8
    sourcer = Sheets("LISTE").Range("AB2").Value
    If sourcer = 1 Then
        sourcer = "flashscore.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 2 Then
        sourcer = "soccer24.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 3 Then
        sourcer = "flashfootball.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 4 Then
        sourcer = "flashscorekz.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 5 Then
        sourcer = "livescore.in/ru/"
        suffix = "_ru_1"
    ElseIf sourcer = 6 Then
        sourcer = "livesport.com/ru/"
        suffix = "_ru_1"
    End If
    a = 2
    
    'Get Matches
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", "https://www." & sourcer & "x/feed/f_1_" & dayzone & "_" & timezone & "_ru_1", False
    http.setRequestHeader "X-Fsign", "SW9D1eZo"
    http.Send
    fs_input = http.responseText
    fs_rows = Split(fs_input, "¬~")
    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
    Call Show_PrBar_Or_No(fs_rows_length, "Load Matches...")
    For i = 0 To fs_rows_length - 4
        If bShowBar Then Call MyProgresBar
        fs_row = Split(fs_rows(i), "¬")
        fs_row_length = UBound(fs_row) - LBound(fs_row)
        fs_index = Split(fs_row(0), ChrW(&HF7))
        If IsArray(fs_index) Then
            fs_index_name = fs_index(0)
            fs_index_value = fs_index(1)
        End If
        If fs_index_name = "SA" Then
            sport_id = fs_index_value
        ElseIf fs_index_name = "ZA" Then
            tour_name = ""
            home_name = ""
            For j = 0 To fs_row_length - 1
                fs_row_parts = Split(fs_row(j), ChrW(&HF7))
                If fs_row_parts(0) = "ZA" Then tour_name = fs_row_parts(1)
                If fs_row_parts(0) = "ZB" Then country_id = fs_row_parts(1)
                If fs_row_parts(0) = "ZC" Then tour_id = fs_row_parts(1)
            Next j
        ElseIf fs_index_name = "AA" Then
            home_name = "": Dim home_scored_first As Integer: Dim away_scored_first As Integer: Dim home_scored_second As Integer: Dim away_scored_second As Integer:
            home_scored_first = 0: away_scored_first = 0: home_scored_second = 0: away_scored_second = 0
            For j = 0 To fs_row_length - 1
                fs_row_parts = Split(fs_row(j), ChrW(&HF7))
                If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
                If fs_row_parts(0) = "AD" Then
                    date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
                    date_match = DateAdd("h", timezone, date_match)
                    date_match = Format(date_match, "yyyy/mm/dd hh:mm")
                End If
                If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
                If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
                If fs_row_parts(0) = "AB" Then status_game = fs_row_parts(1)
                If fs_row_parts(0) = "AC" Then status_game_code = fs_row_parts(1)
                If fs_row_parts(0) = "AT" Then home_scored_first = fs_row_parts(1)
                If fs_row_parts(0) = "AU" Then away_scored_first = fs_row_parts(1)
                If fs_row_parts(0) = "BC" Then home_scored_second = fs_row_parts(1)
                If fs_row_parts(0) = "BD" Then away_scored_second = fs_row_parts(1)
                Set objRegExp = CreateObject("VBScript.RegExp")
                objRegExp.Pattern = "\s\(...\)"
                home_name = objRegExp.Replace(home_name, "")
                away_name = objRegExp.Replace(away_name, "")
            Next j
            Call getScoreHT(home_scored_first, away_scored_first, home_scored_second, away_scored_second)
        End If
        If tour_name = "" Or home_name = "" Then
        Else
            Sheets("LISTE").Range("A" & a).Value = tour_name
            Sheets("LISTE").Range("B" & a).Value = date_match
            Sheets("LISTE").Range("C" & a).Value = home_name
            Sheets("LISTE").Range("D" & a).Value = away_name
            Sheets("LISTE").Range("E" & a).Value = match_id
            Sheets("LISTE").Range("F" & a).Value = country_id
            If status_game_code = "4" Then Sheets("LISTE").Range("j" & a).Value = "Post."
            If status_game_code = "5" Then Sheets("LISTE").Range("j" & a).Value = "Canc."
            If status_game_code = "9" Then Sheets("LISTE").Range("j" & a).Value = "Camb."
            If status_game = 3 And (status_game_code = 3 Or status_game_code = 10 Or status_game_code = 11) Then
                Sheets("LISTE").Range("J" & a).NumberFormat = "@": Sheets("LISTE").Range("J" & a).Font.Bold = True
                Sheets("LISTE").Range("J" & a).Value = home_scored_first + home_scored_second & " : " & away_scored_first + away_scored_second
                Sheets("LISTE").Range("K" & a).NumberFormat = "@"
                Sheets("LISTE").Range("K" & a).Value = home_scored_first & " : " & away_scored_first
            End If
            Sheets("LISTE").Hyperlinks.Add Anchor:=Sheets("LISTE").Range("I" & a), Address:="", TextToDisplay:="Incarca meci"
            Sheets("LISTE").Range("U" & a).Value = tour_id
            a = a + 1
        End If
    Next i
    If bShowBar Then Unload frmStatusBar
    Sheets("LISTE").Range("A:U").Sort Key1:=Sheets("LISTE").Columns("B"), Header:=xlYes, Order1:=xlAscending

    'Get Odds
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", "https://www.livescore.in/ru/x/feed/fo_1_" & dayzone & "_" & timezone & "_ru_1_0", False
    http.setRequestHeader "X-Fsign", "SW9D1eZo"
    http.Send
    fs_input = http.responseText
    fs_rows = Split(fs_input, "¬~")
    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
    Call Show_PrBar_Or_No(fs_rows_length, "Loading Odds...")
    For i = 0 To fs_rows_length - 1
      If bShowBar Then Call MyProgresBar
     fs_row = Split(fs_rows(i), "¬")
     fs_row_length = UBound(fs_row) - LBound(fs_row)
     fs_index = Split(fs_row(0), ChrW(&HF7))
      If IsArray(fs_index) Then
       fs_index_name = fs_index(0)
       fs_index_value = fs_index(1)
      End If
      If fs_index_name = "AA" Then
       home_name = "": start_home = 0: start_draw = 0: start_away = 0: current_home = 0: current_draw = 0: current_away = 0
        For j = 0 To fs_row_length
         fs_row_parts = Split(fs_row(j), ChrW(&HF7))
          If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
          If fs_row_parts(0) = "AD" Then
           date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
           date_match = DateAdd("h", timezone, date_match)
           date_match = Format(date_match, "dd/mm/yyyy hh:mm")
          End If
          If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
          If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
          If fs_row_parts(0) = "XA" Then start_home = fs_row_parts(1)
          If fs_row_parts(0) = "XB" Then start_draw = fs_row_parts(1)
          If fs_row_parts(0) = "XC" Then start_away = fs_row_parts(1)
          If fs_row_parts(0) = "YA" Then current_home = fs_row_parts(1)
          If fs_row_parts(0) = "YB" Then current_draw = fs_row_parts(1)
          If fs_row_parts(0) = "YC" Then current_away = fs_row_parts(1)
        Next j
      End If
      If match_id = "" Then
      Else
        If start_home > 0 Then
         Set rFndRng = Sheets("LISTE").Columns("E").Find(match_id, , xlValues, xlWhole)
         rFndRng.Offset(, 7).Value = start_home
         rFndRng.Offset(, 8).Value = start_draw
         rFndRng.Offset(, 9).Value = start_away
         rFndRng.Offset(, 10).Value = current_home
         rFndRng.Offset(, 11).Value = current_draw
         rFndRng.Offset(, 12).Value = current_away
        End If
      End If
    Next i
    If bShowBar Then Unload frmStatusBar
    Columns("E:H").Hidden = True
   optimize (False)
End Sub

Sub getMS_Weekend()
  On Error Resume Next
  optimize (True)
  clearParsed
  clearMain
  Columns("E:H").Hidden = False
   For T = 0 To 4
    If T <> 0 Then
     optimize (True)
     clearParsed
    End If
      Sheets("LISTE").Range("Y1").Value = id
      timezone = Sheets("LISTE").Range("X2").Value - 1
      dayzone = Sheets("LISTE").Range("Z2").Value + T - 8
      sourcer = Sheets("LISTE").Range("AB2").Value
       If sourcer = 1 Then
          sourcer = "flashscore.com/"
          suffix = "_en_1_"
       ElseIf sourcer = 2 Then
          sourcer = "soccer24.com/"
          suffix = "_en_1_"
       ElseIf sourcer = 3 Then
          sourcer = "flashfootball.com/"
          suffix = "_en_1_"
       ElseIf sourcer = 4 Then
          sourcer = "flashscorekz.com/"
          suffix = "_en_1_"
       ElseIf sourcer = 5 Then
          sourcer = "livescore.in/ru/"
          suffix = "_ru_1"
       ElseIf sourcer = 6 Then
          sourcer = "livesport.com/ru/"
          suffix = "_ru_1"
       End If
      Range("A1").Select
      Application.GoTo Reference:="R9999C1"
      Selection.End(xlUp).Select
      a = ActiveCell.Offset(1, 0).Range("A1").Row
      'A = 2
      
      'Get Matches
      Set http = CreateObject("MSXML2.XMLHTTP")
      http.Open "GET", "https://www." & sourcer & "x/feed/f_1_" & dayzone & "_" & timezone & "_ru_1", False
      http.setRequestHeader "X-Fsign", "SW9D1eZo"
      http.Send
      fs_input = http.responseText
      fs_rows = Split(fs_input, "¬~")
      fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
      Call Show_PrBar_Or_No(fs_rows_length, "Load match ....")
       For i = 0 To fs_rows_length - 4
         If bShowBar Then Call MyProgresBar
        fs_row = Split(fs_rows(i), "¬")
        fs_row_length = UBound(fs_row) - LBound(fs_row)
        fs_index = Split(fs_row(0), ChrW(&HF7))
         If IsArray(fs_index) Then
          fs_index_name = fs_index(0)
          fs_index_value = fs_index(1)
         End If
         If fs_index_name = "SA" Then
          sport_id = fs_index_value
         ElseIf fs_index_name = "ZA" Then
          tour_name = ""
          home_name = ""
         For j = 0 To fs_row_length - 1
          fs_row_parts = Split(fs_row(j), ChrW(&HF7))
           If fs_row_parts(0) = "ZA" Then tour_name = fs_row_parts(1)
           If fs_row_parts(0) = "ZB" Then country_id = fs_row_parts(1)
           If fs_row_parts(0) = "ZC" Then tour_id = fs_row_parts(1)
         Next j
         ElseIf fs_index_name = "AA" Then
            home_name = "": Dim home_scored_first As Integer: Dim away_scored_first As Integer: Dim home_scored_second As Integer: Dim away_scored_second As Integer:
            home_scored_first = 0: away_scored_first = 0: home_scored_second = 0: away_scored_second = 0
            For j = 0 To fs_row_length - 1
                fs_row_parts = Split(fs_row(j), ChrW(&HF7))
                If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
                If fs_row_parts(0) = "AD" Then
                    date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
                    date_match = DateAdd("h", timezone, date_match)
                    date_match = Format(date_match, "yyyy/mm/dd hh:mm")
                End If
                If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
                If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
                If fs_row_parts(0) = "AB" Then status_game = fs_row_parts(1)
                If fs_row_parts(0) = "AC" Then status_game_code = fs_row_parts(1)
                If fs_row_parts(0) = "AT" Then home_scored_first = fs_row_parts(1)
                If fs_row_parts(0) = "AU" Then away_scored_first = fs_row_parts(1)
                If fs_row_parts(0) = "BC" Then home_scored_second = fs_row_parts(1)
                If fs_row_parts(0) = "BD" Then away_scored_second = fs_row_parts(1)
                Set objRegExp = CreateObject("VBScript.RegExp")
                objRegExp.Pattern = "\s\(...\)"
                home_name = objRegExp.Replace(home_name, "")
                away_name = objRegExp.Replace(away_name, "")
            Next j
            Call getScoreHT(home_scored_first, away_scored_first, home_scored_second, away_scored_second)
        End If
        If tour_name = "" Or home_name = "" Then
        Else
            Sheets("LISTE").Range("A" & a).Value = tour_name
            Sheets("LISTE").Range("B" & a).Value = date_match
            Sheets("LISTE").Range("C" & a).Value = home_name
            Sheets("LISTE").Range("D" & a).Value = away_name
            Sheets("LISTE").Range("E" & a).Value = match_id
            Sheets("LISTE").Range("F" & a).Value = country_id
            If status_game_code = "4" Then Sheets("LISTE").Range("j" & a).Value = "Post."
            If status_game_code = "5" Then Sheets("LISTE").Range("j" & a).Value = "Canc."
            If status_game_code = "9" Then Sheets("LISTE").Range("j" & a).Value = "Camb."
            If status_game = 3 And (status_game_code = 3 Or status_game_code = 10 Or status_game_code = 11) Then
                Sheets("LISTE").Range("J" & a).NumberFormat = "@": Sheets("LISTE").Range("J" & a).Font.Bold = True
                Sheets("LISTE").Range("J" & a).Value = home_scored_first + home_scored_second & " : " & away_scored_first + away_scored_second
                Sheets("LISTE").Range("K" & a).NumberFormat = "@"
                Sheets("LISTE").Range("K" & a).Value = home_scored_first & " : " & away_scored_first
            End If
            Sheets("LISTE").Hyperlinks.Add Anchor:=Sheets("LISTE").Range("I" & a), Address:="", TextToDisplay:="Incarca meci"
            Sheets("LISTE").Range("U" & a).Value = tour_id
            a = a + 1
        End If
    Next i
    If bShowBar Then Unload frmStatusBar
    Sheets("LISTE").Range("A:U").Sort Key1:=Sheets("LISTE").Columns("B"), Header:=xlYes, Order1:=xlAscending

    'Get Odds
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", "https://www.livescore.in/ru/x/feed/fo_1_" & dayzone & "_" & timezone & "_ru_1_0", False
    http.setRequestHeader "X-Fsign", "SW9D1eZo"
    http.Send
    fs_input = http.responseText
    fs_rows = Split(fs_input, "¬~")
    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
    Call Show_PrBar_Or_No(fs_rows_length, "Loading Quote...")
    For i = 0 To fs_rows_length - 1
      If bShowBar Then Call MyProgresBar
     fs_row = Split(fs_rows(i), "¬")
     fs_row_length = UBound(fs_row) - LBound(fs_row)
     fs_index = Split(fs_row(0), ChrW(&HF7))
      If IsArray(fs_index) Then
       fs_index_name = fs_index(0)
       fs_index_value = fs_index(1)
      End If
      If fs_index_name = "AA" Then
       home_name = "": start_home = 0: start_draw = 0: start_away = 0: current_home = 0: current_draw = 0: current_away = 0
        For j = 0 To fs_row_length
         fs_row_parts = Split(fs_row(j), ChrW(&HF7))
          If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
          If fs_row_parts(0) = "AD" Then
           date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
           date_match = DateAdd("h", timezone, date_match)
           date_match = Format(date_match, "dd/mm/yyyy hh:mm")
          End If
          If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
          If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
          If fs_row_parts(0) = "XA" Then start_home = fs_row_parts(1)
          If fs_row_parts(0) = "XB" Then start_draw = fs_row_parts(1)
          If fs_row_parts(0) = "XC" Then start_away = fs_row_parts(1)
          If fs_row_parts(0) = "YA" Then current_home = fs_row_parts(1)
          If fs_row_parts(0) = "YB" Then current_draw = fs_row_parts(1)
          If fs_row_parts(0) = "YC" Then current_away = fs_row_parts(1)
        Next j
      End If
      If match_id = "" Then
      Else
        If start_home > 0 Then
         Set rFndRng = Sheets("LISTE").Columns("E").Find(match_id, , xlValues, xlWhole)
          rFndRng.Offset(, 7).Value = start_home
          rFndRng.Offset(, 8).Value = start_draw
          rFndRng.Offset(, 9).Value = start_away
          rFndRng.Offset(, 10).Value = current_home
          rFndRng.Offset(, 11).Value = current_draw
          rFndRng.Offset(, 12).Value = current_away
        End If
      End If
    Next i
    If bShowBar Then Unload frmStatusBar
 Next T
 Columns("E:H").Hidden = True
   optimize (False)
 AddFilter_TOP
End Sub

Sub getGameFiltro()
 Sheets("LISTE").Range("A1").Select
  For i = 1 To Sheets("LISTE").Range("DG1").Value
   Row_Succ_Filtro
   getGame (Sheets("LISTE").Range("E" & ActiveCell.Row).Value)
  Next i
End Sub

'Sub getGame(id As String)
'   Dim soloData As Date
'   optimize (True)
'    Sheets("LISTE").Range("Y1").Value = id
'    timezone = Sheets("LISTE").Range("X2").Value - 1
'    dayzone = Sheets("LISTE").Range("Z2").Value - 8
'    sourcer = Sheets("LISTE").Range("AB2").Value
'   If sourcer = 1 Then
'        sourcer = "flashscore.com/"
'        suffix = "_en_1_"
'    ElseIf sourcer = 2 Then
'        sourcer = "soccer24.com/"
'        suffix = "_en_1_"
'    ElseIf sourcer = 3 Then
'        sourcer = "flashfootball.com/"
'        suffix = "_en_1_"
'    ElseIf sourcer = 4 Then
'        sourcer = "flashscorekz.com/"
'        suffix = "_en_1_"
'    ElseIf sourcer = 5 Then
'        sourcer = "livescore.in/ru/"
'        suffix = "_ru_1"
'    ElseIf sourcer = 6 Then
'        sourcer = "livesport.com/ru/"
'        suffix = "_ru_1"
'    End If
'   clearParsed
'
'    'Get Teams ID
'    Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
'    oXMLHTTP.Open "GET", "https://www." & sourcer & "match/" & id & "/", False
'    oXMLHTTP.Send
'    response = oXMLHTTP.responseText
'    Set objRegExp = CreateObject("VBScript.RegExp"): objRegExp.Global = True: objRegExp.MultiLine = True
'    objRegExp.Pattern = """id"":\""(\w\w\w\w\w\w\w\w)\"""
'    If objRegExp.Test(response) = True Then
'        Set objMatches = objRegExp.Execute(response)
'        participantEncodedIds1 = objMatches.Item(0).submatches(0)
'        participantEncodedIds2 = objMatches.Item(1).submatches(0)
'        ActiveCell.Offset(, -2).Value = participantEncodedIds1
'        ActiveCell.Offset(, -1).Value = participantEncodedIds2
'        country_id = 0
'    End If
'    objRegExp.Pattern = """tournamentStage"":\""(\w\w\w\w\w\w\w\w)\"""
'    If objRegExp.Test(response) = True Then
'        Set objMatches = objRegExp.Execute(response)
'        tournamentStageEncodedId = objMatches.Item(0).submatches(0)
'    End If
'    objRegExp.Pattern = """tournament"":\""(\w\w\w\w\w\w\w\w)\"""
'    If objRegExp.Test(response) = True Then
'        Set objMatches = objRegExp.Execute(response)
'        tournamentEncodedId = objMatches.Item(0).submatches(0)
'    End If
'    Set oXMLHTTP = Nothing
'    rowindx = 2
'
'
'
'    Sheets("TotalH2H").Range("A1").Value = ActiveCell.Offset(, -6).Value
'    Sheets("TotalH2H").Range("B1").Value = ActiveCell.Offset(, -5).Value
'    Sheets("H2H").Range("A1").Value = ActiveCell.Offset(, -6).Value
'    Sheets("H2H").Range("B1").Value = ActiveCell.Offset(, -5).Value
'
'    Sheets("lorinzo").Range("DS2").Value = ActiveCell.Offset(, -6).Value
'    Sheets("lorinzo").Range("DU2").Value = ActiveCell.Offset(, -5).Value
'    Sheets("lorinzo").Range("DO2").Value = Left(ActiveCell.Offset(, -8).Value, InStr(1, ActiveCell.Offset(, -8).Value, ":") - 1)
'    Sheets("lorinzo").Range("DP2").Value = Right(ActiveCell.Offset(, -8).Value, Len(ActiveCell.Offset(, -8).Value) - InStr(1, ActiveCell.Offset(, -8).Value, ":") - 1)
'    soloData = DateValue(ActiveCell.Offset(, -7).Value)
'    Sheets("lorinzo").Range("DQ2").Value = soloData
'    Sheets("lorinzo").Range("DQ2").NumberFormat = "dd/mm/yyyy"
'    Sheets("lorinzo").Range("DR2").Value = Right(ActiveCell.Offset(, -7).Value, Len(ActiveCell.Offset(, -7).Value) - InStr(1, ActiveCell.Offset(, -7).Value, " "))
'
'    Sheets("lorinzo").Range("FZ2").Value = ActiveCell.Offset(, 3).Value
'    Sheets("lorinzo").Range("GA2").Value = ActiveCell.Offset(, 4).Value
'    Sheets("lorinzo").Range("GB2").Value = ActiveCell.Offset(, 5).Value
'    Sheets("lorinzo").Range("GC2").Value = ActiveCell.Offset(, 6).Value
'    Sheets("lorinzo").Range("GD2").Value = ActiveCell.Offset(, 7).Value
'    Sheets("lorinzo").Range("GE2").Value = ActiveCell.Offset(, 8).Value
'
'    Sheets("SET").Range("C1").Value = ActiveCell.Offset(, -8).Value
'    Sheets("SET").Calculate
'    Sheets("LINK").Range("N1").Value = ActiveCell.Offset(, -6).Value
'    Sheets("LINK").Range("N2").Value = ActiveCell.Offset(, -5).Value
'
'    'Get H2H
'    temp_hh = 0: temp_hh1 = 0
'    Call Download_site("https://www." & sourcer & "x/feed/df_hh_1_" & id & suffix, fs_input)
'
''    Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
''    oXMLHTTP.Open "GET", "https://www." & sourcer & "x/feed/df_hh_1_" & id & suffix, False
''    oXMLHTTP.setRequestHeader "X-Fsign", "SW9D1eZo"
''    oXMLHTTP.send
''    response = oXMLHTTP.responseText
'    Set objRegExp = CreateObject("VBScript.RegExp")
'    fs_rows = Split(fs_input, "~"): fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
'    Call Show_PrBar_Or_No(fs_rows_length, "Update H2H ....")
'    For i = 0 To fs_rows_length - 3
'        If bShowBar Then Call MyProgresBar
'        fs_row = Split(fs_rows(i), "¬"): fs_row_length = UBound(fs_row) - LBound(fs_row): fs_index = Split(fs_row(0), ChrW(&HF7))
'        If IsArray(fs_index) Then: fs_index_name = fs_index(0): fs_index_value = fs_index(1)
'
'        If fs_index_name = "KA" Then
'            temp_hh = temp_hh + 1
'        ElseIf fs_index_name = "KB" Then
'            temp_hh1 = temp_hh1 + 1
'        ElseIf temp_hh = 1 And temp_hh1 = 3 Then
'            For J = 0 To fs_row_length - 1
'                fs_row_parts = Split(fs_row(J), ChrW(&HF7))
'                Select Case fs_row_parts(0)
'                    Case "KH": tour_name1 = fs_row_parts(1)
'                    Case "KF": tour_name2 = fs_row_parts(1)
'                    Case "KC": date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
'                    date_match = DateAdd("h", timezone, date_match): date_match = Format(date_match, "yyyy/mm/dd hh:mm")
'                    Case "KJ": home_name = fs_row_parts(1)
'                    Case "KK": away_name = fs_row_parts(1)
'                    Case "KU": home_first = fs_row_parts(1)
'                    Case "KT": away_first = fs_row_parts(1)
'                End Select
'            Next J
'            tour_name = tour_name1 & ": " & tour_name2
'            home_name = Replace(home_name, "*", ""): away_name = Replace(away_name, "*", "")
'            hh_m = Array(tour_name, date_match, home_name, away_name, home_first, away_first)
'            Sheets("TotalH2H").Range("A" & rowindx & ":F" & rowindx).Value = hh_m
'            If home_name = Sheets("TotalH2H").Range("A1").Value Then: Sheets("H2H").Range("A" & rowindx & ":F" & rowindx).Value = hh_m
'            rowindx = rowindx + 1
'        End If
'    Next i
'    If bShowBar Then Unload frmStatusBar
'    Sheets("TotalH2H").Range("A:F").Sort Key1:=Sheets("TotalH2H").Columns("B"), Header:=xlYes, Order1:=xlDescending
'    Sheets("H2H").Range("A:F").Sort Key1:=Sheets("H2H").Columns("B"), Header:=xlYes, Order1:=xlDescending
'    h_a(0, 0) = home_id: h_a(1, 0) = home_id2: h_a(2, 0) = "Home": h_a(3, 0) = "HomeHome": h_a(4, 0) = "HomeAway"
'    h_a(0, 1) = away_id: h_a(1, 1) = away_id2: h_a(2, 1) = "Away": h_a(3, 1) = "AwayAway": h_a(4, 1) = "AwayHome"
'    Set oXMLHTTP = Nothing
'    rowindx = 2
'
'    'Get Home Matches
'     Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
'    oXMLHTTP.Open "GET", "https://www." & sourcer & "x/feed/pr_1_" & country_id & "_" & participantEncodedIds1 & "_0_0_ru_1", False
'    oXMLHTTP.setRequestHeader "X-Fsign", "SW9D1eZo"
'    oXMLHTTP.Send
'    response = oXMLHTTP.responseText
'    fs_rows = Split(response, "¬~")
'    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
'    Call Show_PrBar_Or_No(fs_rows_length, " Update Home data...")
'     For i = 0 To fs_rows_length - 4
'       If bShowBar Then Call MyProgresBar
'      fs_row = Split(fs_rows(i), "¬")
'      fs_row_length = UBound(fs_row) - LBound(fs_row)
'      fs_index = Split(fs_row(0), ChrW(&HF7))
'       If IsArray(fs_index) Then
'        fs_index_name = fs_index(0)
'        fs_index_value = fs_index(1)
'       End If
'       If fs_index_name = "SA" Then
'        sport_id = fs_index_value
'       ElseIf fs_index_name = "ZA" Then
'        tour_name = ""
'        home_name = ""
'         For J = 0 To fs_row_length - 1
'          fs_row_parts = Split(fs_row(J), ChrW(&HF7))
'           If fs_row_parts(0) = "ZA" Then tour_name = fs_row_parts(1)
'           If fs_row_parts(0) = "ZB" Then country_id = fs_row_parts(1)
'           If fs_row_parts(0) = "ZC" Then tour_id = fs_row_parts(1)
'         Next J
'       ElseIf fs_index_name = "AA" Then
'        home_name = "": home_first = "": away_first = "": home_second = "": away_second = ""
'         For J = 0 To fs_row_length - 1
'          fs_row_parts = Split(fs_row(J), ChrW(&HF7))
'           If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
'           If fs_row_parts(0) = "AD" Then
'            date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
'            date_match = DateAdd("h", timezone, date_match)
'            date_match = Format(date_match, "yyyy/mm/dd hh:mm")
'           End If
'           If fs_row_parts(0) = "AA" Then idios = fs_row_parts(1)
'           If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
'           If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
'           If fs_row_parts(0) = "AT" Then home_first = fs_row_parts(1)
'           If fs_row_parts(0) = "AU" Then away_first = fs_row_parts(1)
'           If fs_row_parts(0) = "BC" Then home_second = fs_row_parts(1)
'           If fs_row_parts(0) = "BD" Then away_second = fs_row_parts(1)
'           If fs_row_parts(0) = "PX" Then participantEncodedIds12 = fs_row_parts(1)
'          Set oRegExp = CreateObject("VBScript.RegExp")
'          oRegExp.Pattern = "\s\(...\)"
'          home_name = oRegExp.Replace(home_name, "")
'          away_name = oRegExp.Replace(away_name, "")
'         Next J
'        Call getScoreHT(home_first, away_first, home_second, away_second)
'       End If
'       If tour_name = "" Or home_name = "" Then
'       Else
''        Set oRegExp = CreateObject("VBScript.RegExp")
''        oRegExp.Pattern = "\s\(...\)"
''        home_name = oRegExp.Replace(home_name, "")
''        away_name = oRegExp.Replace(away_name, "")
'        Sheets("Home").Range("A" & rowindx).Value = tour_name
'        Sheets("Home").Range("B" & rowindx).Value = date_match
'        Sheets("Home").Range("C" & rowindx).Value = home_name
'        Sheets("Home").Range("D" & rowindx).Value = away_name
'        Sheets("Home").Range("E" & rowindx).Value = home_first
'        Sheets("Home").Range("F" & rowindx).Value = away_first
'        Sheets("Home").Range("G" & rowindx).Value = home_second
'        Sheets("Home").Range("H" & rowindx).Value = away_second
'         If participantEncodedIds12 = participantEncodedIds1 Then
'          Sheets("Home").Range("I" & rowindx).Value = "Home"
'          Sheets("HomeHome").Range("A" & rowindx).Value = tour_name
'          Sheets("HomeHome").Range("B" & rowindx).Value = date_match
'          Sheets("HomeHome").Range("C" & rowindx).Value = home_name
'          Sheets("HomeHome").Range("D" & rowindx).Value = away_name
'          Sheets("HomeHome").Range("E" & rowindx).Value = home_first
'          Sheets("HomeHome").Range("F" & rowindx).Value = away_first
'          Sheets("HomeHome").Range("G" & rowindx).Value = home_second
'          Sheets("HomeHome").Range("H" & rowindx).Value = away_second
'          Sheets("HomeHome").Range("I" & rowindx).Value = "Home"
'         Else
'          Sheets("Home").Range("I" & rowindx).Value = "Away"
'          Sheets("HomeAway").Range("A" & rowindx).Value = tour_name
'          Sheets("HomeAway").Range("B" & rowindx).Value = date_match
'          Sheets("HomeAway").Range("C" & rowindx).Value = home_name
'          Sheets("HomeAway").Range("D" & rowindx).Value = away_name
'          Sheets("HomeAway").Range("E" & rowindx).Value = home_first
'          Sheets("HomeAway").Range("F" & rowindx).Value = away_first
'          Sheets("HomeAway").Range("G" & rowindx).Value = home_second
'          Sheets("HomeAway").Range("H" & rowindx).Value = away_second
'          Sheets("HomeAway").Range("I" & rowindx).Value = "Away"
'         End If
'        rowindx = rowindx + 1
'       End If
'     Next i
'     If bShowBar Then Unload frmStatusBar
'    Sheets("Home").Range("A:I").Sort Key1:=Sheets("Home").Columns("B"), Header:=xlYes, Order1:=xlDescending
'    Sheets("HomeHome").Range("A:I").Sort Key1:=Sheets("HomeHome").Columns("B"), Header:=xlYes, Order1:=xlDescending
'    Sheets("HomeAway").Range("A:I").Sort Key1:=Sheets("HomeAway").Columns("B"), Header:=xlYes, Order1:=xlDescending
'    rowindx = 2
'
'    'Get Away Macthes
'    Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
'    oXMLHTTP.Open "GET", "https://www." & sourcer & "x/feed/pr_1_" & country_id & "_" & participantEncodedIds2 & "_0_0_ru_1", False
'    oXMLHTTP.setRequestHeader "X-Fsign", "SW9D1eZo"
'    oXMLHTTP.Send
'    response = oXMLHTTP.responseText
'    fs_rows = Split(response, "¬~")
'    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
'    Call Show_PrBar_Or_No(fs_rows_length, "Incarca meci oaspeti ....")
'     For i = 0 To fs_rows_length - 4
'       If bShowBar Then Call MyProgresBar
'      fs_row = Split(fs_rows(i), "¬")
'      fs_row_length = UBound(fs_row) - LBound(fs_row)
'      fs_index = Split(fs_row(0), ChrW(&HF7))
'       If IsArray(fs_index) Then
'        fs_index_name = fs_index(0)
'        fs_index_value = fs_index(1)
'       End If
'       If fs_index_name = "SA" Then
'        sport_id = fs_index_value
'       ElseIf fs_index_name = "ZA" Then
'        tour_name = ""
'        home_name = ""
'         For J = 0 To fs_row_length - 1
'          fs_row_parts = Split(fs_row(J), ChrW(&HF7))
'           If fs_row_parts(0) = "ZA" Then tour_name = fs_row_parts(1)
'           If fs_row_parts(0) = "ZB" Then country_id = fs_row_parts(1)
'           If fs_row_parts(0) = "ZC" Then tour_id = fs_row_parts(1)
'         Next J
'       ElseIf fs_index_name = "AA" Then
'        home_name = ""
'         For J = 0 To fs_row_length - 1
'          fs_row_parts = Split(fs_row(J), ChrW(&HF7))
'           If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
'           If fs_row_parts(0) = "AD" Then
'            date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
'            date_match = DateAdd("h", timezone, date_match)
'            date_match = Format(date_match, "yyyy/mm/dd hh:mm")
'           End If
'           If fs_row_parts(0) = "AA" Then idios = fs_row_parts(1)
'           If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
'           If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
'           If fs_row_parts(0) = "AT" Then home_first = fs_row_parts(1)
'           If fs_row_parts(0) = "AU" Then away_first = fs_row_parts(1)
'           If fs_row_parts(0) = "BC" Then home_second = fs_row_parts(1)
'           If fs_row_parts(0) = "BD" Then away_second = fs_row_parts(1)
'           If fs_row_parts(0) = "PY" Then participantEncodedIds22 = fs_row_parts(1)
'          Set oRegExp = CreateObject("VBScript.RegExp")
'          oRegExp.Pattern = "\s\(...\)"
'          home_name = oRegExp.Replace(home_name, "")
'          away_name = oRegExp.Replace(away_name, "")
'         Next J
'        Call getScoreHT(home_first, away_first, home_second, away_second)
'       End If
'       If tour_name = "" Or home_name = "" Then
'       Else
''        Set oRegExp = CreateObject("VBScript.RegExp")
''        oRegExp.Pattern = "\s\(...\)"
''        home_name = oRegExp.Replace(home_name, "")
''        away_name = oRegExp.Replace(away_name, "")
'        Sheets("Away").Range("A" & rowindx).Value = tour_name
'        Sheets("Away").Range("B" & rowindx).Value = date_match
'        Sheets("Away").Range("C" & rowindx).Value = home_name
'        Sheets("Away").Range("D" & rowindx).Value = away_name
'        Sheets("Away").Range("E" & rowindx).Value = home_first
'        Sheets("Away").Range("F" & rowindx).Value = away_first
'        Sheets("Away").Range("G" & rowindx).Value = home_second
'        Sheets("Away").Range("H" & rowindx).Value = away_second
'         If participantEncodedIds22 = participantEncodedIds2 Then
'          Sheets("Away").Range("I" & rowindx).Value = "Away"
'          Sheets("AwayAway").Range("A" & rowindx).Value = tour_name
'          Sheets("AwayAway").Range("B" & rowindx).Value = date_match
'          Sheets("AwayAway").Range("C" & rowindx).Value = home_name
'          Sheets("AwayAway").Range("D" & rowindx).Value = away_name
'          Sheets("AwayAway").Range("E" & rowindx).Value = home_first
'          Sheets("AwayAway").Range("F" & rowindx).Value = away_first
'          Sheets("AwayAway").Range("G" & rowindx).Value = home_second
'          Sheets("AwayAway").Range("H" & rowindx).Value = away_second
'          Sheets("AwayAway").Range("I" & rowindx).Value = "Away"
'         Else
'          Sheets("Away").Range("I" & rowindx).Value = "Home"
'          Sheets("AwayHome").Range("A" & rowindx).Value = tour_name
'          Sheets("AwayHome").Range("B" & rowindx).Value = date_match
'          Sheets("AwayHome").Range("C" & rowindx).Value = home_name
'          Sheets("AwayHome").Range("D" & rowindx).Value = away_name
'          Sheets("AwayHome").Range("E" & rowindx).Value = home_first
'          Sheets("AwayHome").Range("F" & rowindx).Value = away_first
'          Sheets("AwayHome").Range("G" & rowindx).Value = home_second
'          Sheets("AwayHome").Range("H" & rowindx).Value = away_second
'          Sheets("AwayHome").Range("I" & rowindx).Value = "Home"
'         End If
'        rowindx = rowindx + 1
'       End If
'     Next i
'     If bShowBar Then Unload frmStatusBar
'    Sheets("Away").Range("A:I").Sort Key1:=Sheets("Away").Columns("B"), Header:=xlYes, Order1:=xlDescending
'    Sheets("AwayHome").Range("A:I").Sort Key1:=Sheets("AwayHome").Columns("B"), Header:=xlYes, Order1:=xlDescending
'    Sheets("AwayAway").Range("A:I").Sort Key1:=Sheets("AwayAway").Columns("B"), Header:=xlYes, Order1:=xlDescending
'
'    'Table Overall
'    b1 = 2
'    standings = getTable(id, sourcer, "table_overall")
'    For Each submatches In standings
'        If IsEmpty(submatches) Then Exit For
'        ThisWorkbook.Sheets("Table").Range("A" & b1).Value = submatches(0)
'        ThisWorkbook.Sheets("Table").Range("B" & b1).Value = submatches(3)
'        ThisWorkbook.Sheets("Table").Range("C" & b1).Value = submatches(6)
'        ThisWorkbook.Sheets("Table").Range("D" & b1).Value = submatches(9)
'        ThisWorkbook.Sheets("Table").Range("E" & b1).Value = submatches(12)
'        ThisWorkbook.Sheets("Table").Range("F" & b1).Value = submatches(15)
'        ThisWorkbook.Sheets("Table").Range("G" & b1).Value = submatches(18)
'        ThisWorkbook.Sheets("Table").Range("H" & b1).Value = submatches(19)
'        ThisWorkbook.Sheets("Table").Range("I" & b1).Value = submatches(25)
'        b1 = b1 + 1
'    Next submatches
'
'    'Table home
'    b1 = 2
'    standings = getTable(id, sourcer, "table_home")
'    For Each submatches In standings
'        If IsEmpty(submatches) Then Exit For
'        ThisWorkbook.Sheets("Table").Range("K" & b1).Value = submatches(0)
'        ThisWorkbook.Sheets("Table").Range("L" & b1).Value = submatches(3)
'        ThisWorkbook.Sheets("Table").Range("M" & b1).Value = submatches(6)
'        ThisWorkbook.Sheets("Table").Range("N" & b1).Value = submatches(9)
'        ThisWorkbook.Sheets("Table").Range("O" & b1).Value = submatches(12)
'        ThisWorkbook.Sheets("Table").Range("P" & b1).Value = submatches(15)
'        ThisWorkbook.Sheets("Table").Range("Q" & b1).Value = submatches(18)
'        ThisWorkbook.Sheets("Table").Range("R" & b1).Value = submatches(19)
'        ThisWorkbook.Sheets("Table").Range("S" & b1).Value = submatches(25)
'        b1 = b1 + 1
'    Next submatches
'
'    'Table Away
'    b1 = 2
'    standings = getTable(id, sourcer, "table_away")
'    For Each submatches In standings
'        If IsEmpty(submatches) Then Exit For
'        ThisWorkbook.Sheets("Table").Range("U" & b1).Value = submatches(0)
'        ThisWorkbook.Sheets("Table").Range("V" & b1).Value = submatches(3)
'        ThisWorkbook.Sheets("Table").Range("W" & b1).Value = submatches(6)
'        ThisWorkbook.Sheets("Table").Range("X" & b1).Value = submatches(9)
'        ThisWorkbook.Sheets("Table").Range("Y" & b1).Value = submatches(12)
'        ThisWorkbook.Sheets("Table").Range("Z" & b1).Value = submatches(15)
'        ThisWorkbook.Sheets("Table").Range("AA" & b1).Value = submatches(18)
'        ThisWorkbook.Sheets("Table").Range("AB" & b1).Value = submatches(19)
'        ThisWorkbook.Sheets("Table").Range("AC" & b1).Value = submatches(25)
'        b1 = b1 + 1
'    Next submatches
'
'    'Form Overall
'    b1 = 2
'    standings = getTable(id, sourcer, "form_overall")
'    For Each submatches In standings
'        If IsEmpty(submatches) Then Exit For
'        ThisWorkbook.Sheets("FORM").Range("A" & b1).Value = submatches(0)
'        ThisWorkbook.Sheets("FORM").Range("B" & b1).Value = submatches(3)
'        ThisWorkbook.Sheets("FORM").Range("C" & b1).Value = submatches(6)
'        ThisWorkbook.Sheets("FORM").Range("D" & b1).Value = submatches(9)
'        ThisWorkbook.Sheets("FORM").Range("E" & b1).Value = submatches(12)
'        ThisWorkbook.Sheets("FORM").Range("F" & b1).Value = submatches(15)
'        ThisWorkbook.Sheets("FORM").Range("G" & b1).Value = submatches(18)
'        ThisWorkbook.Sheets("FORM").Range("H" & b1).Value = submatches(19)
'        ThisWorkbook.Sheets("FORM").Range("I" & b1).Value = submatches(25)
'        b1 = b1 + 1
'    Next submatches
'
'    'Form home
'    b1 = 2
'    standings = getTable(id, sourcer, "form_home")
'    For Each submatches In standings
'        If IsEmpty(submatches) Then Exit For
'        ThisWorkbook.Sheets("FORM").Range("K" & b1).Value = submatches(0)
'        ThisWorkbook.Sheets("FORM").Range("L" & b1).Value = submatches(3)
'        ThisWorkbook.Sheets("FORM").Range("M" & b1).Value = submatches(6)
'        ThisWorkbook.Sheets("FORM").Range("N" & b1).Value = submatches(9)
'        ThisWorkbook.Sheets("FORM").Range("O" & b1).Value = submatches(12)
'        ThisWorkbook.Sheets("FORM").Range("P" & b1).Value = submatches(15)
'        ThisWorkbook.Sheets("FORM").Range("Q" & b1).Value = submatches(18)
'        ThisWorkbook.Sheets("FORM").Range("R" & b1).Value = submatches(19)
'        ThisWorkbook.Sheets("FORM").Range("S" & b1).Value = submatches(25)
'        b1 = b1 + 1
'    Next submatches
'
'    'Form Away
'    b1 = 2
'    standings = getTable(id, sourcer, "form_away")
'    For Each submatches In standings
'        If IsEmpty(submatches) Then Exit For
'        ThisWorkbook.Sheets("FORM").Range("U" & b1).Value = submatches(0)
'        ThisWorkbook.Sheets("FORM").Range("V" & b1).Value = submatches(3)
'        ThisWorkbook.Sheets("FORM").Range("W" & b1).Value = submatches(6)
'        ThisWorkbook.Sheets("FORM").Range("X" & b1).Value = submatches(9)
'        ThisWorkbook.Sheets("FORM").Range("Y" & b1).Value = submatches(12)
'        ThisWorkbook.Sheets("FORM").Range("Z" & b1).Value = submatches(15)
'        ThisWorkbook.Sheets("FORM").Range("AA" & b1).Value = submatches(18)
'        ThisWorkbook.Sheets("FORM").Range("AB" & b1).Value = submatches(19)
'        ThisWorkbook.Sheets("FORM").Range("AC" & b1).Value = submatches(25)
'        b1 = b1 + 1
'    Next submatches
'
'    getMS_Corner
'    Application.StatusBar = True
'    getOdds (id)
'    Insert_PRONO
'    optimize (False)
'End Sub


Sub getGame(id As String)
   Dim soloData As Date
    optimize (True)
    Sheets("LISTE").Range("Y1").Value = id
    timezone = Sheets("LISTE").Range("X2").Value - 1
    dayzone = Sheets("LISTE").Range("Z2").Value - 8
    sourcer = Sheets("LISTE").Range("AB2").Value
    If sourcer = 1 Then
    sourcer = "flashscore.com/"
    suffix = "_en_1_"
    ElseIf sourcer = 2 Then
    sourcer = "soccer24.com/"
    suffix = "_en_1_"
    ElseIf sourcer = 3 Then
    sourcer = "flashfootball.com/"
    suffix = "_en_1_"
    ElseIf sourcer = 4 Then
    sourcer = "flashscorekz.com/"
    suffix = "_en_1_"
    ElseIf sourcer = 5 Then
    sourcer = "livescore.in/ru/"
    suffix = "_ru_1"
    ElseIf sourcer = 6 Then
    sourcer = "livesport.com/ru/"
    suffix = "_ru_1"
    End If
    clearParsed

    'Get Teams ID
    Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
    oXMLHTTP.Open "GET", "https://www." & sourcer & "match/" & id & "/", False
    oXMLHTTP.Send
    response = oXMLHTTP.responseText
    Set oRegExp = CreateObject("VBScript.RegExp"): oRegExp.Global = True: oRegExp.MultiLine = True
    oRegExp.Pattern = "participantsData(.*?)home(.*?)id(.*?)sport_id(.*?)name(.*?)(.*?)image_path"
     If oRegExp.Test(response) = True Then
      Set oMatches = oRegExp.Execute(response)
      ActiveCell.Offset(, -2).Value = oMatches.Item(0).submatches(2)
      participantEncodedIds1 = oMatches.Item(0).submatches(2)
      a = Split(participantEncodedIds1, ",")
      participantEncodedIds1 = a(0)
      participantEncodedIds1 = Replace(participantEncodedIds1, Chr(34), "")
      participantEncodedIds1 = Replace(participantEncodedIds1, Chr(44), "")
      participantEncodedIds1 = Replace(participantEncodedIds1, Chr(58), "")
     End If
    oRegExp.Pattern = "participantsData(.*?)away(.*?)id(.*?)sport_id(.*?)name(.*?)(.*?)image_path"
     If oRegExp.Test(response) = True Then
      Set oMatches = oRegExp.Execute(response)
      ActiveCell.Offset(, -1).Value = oMatches.Item(0).submatches(2)
      participantEncodedIds2 = oMatches.Item(0).submatches(2)
      a = Split(participantEncodedIds2, ",")
      participantEncodedIds2 = a(0)
      participantEncodedIds2 = Replace(participantEncodedIds2, Chr(34), "")
      participantEncodedIds2 = Replace(participantEncodedIds2, Chr(44), "")
      participantEncodedIds2 = Replace(participantEncodedIds2, Chr(58), "")
     End If
    country_id = 0
    oRegExp.Pattern = "initialDataLayer(.*?)stage(.*?)tournament(.*?)country"
     If oRegExp.Test(response) = True Then
      Set oMatches = oRegExp.Execute(response)
      tournamentEncodedId = oMatches.Item(0).submatches(2)
      tournamentEncodedId = Replace(tournamentEncodedId, Chr(34), "")
      tournamentEncodedId = Replace(tournamentEncodedId, Chr(44), "")
      tournamentEncodedId = Replace(tournamentEncodedId, Chr(58), "")
      tournamentEncodedId = Replace(tournamentEncodedId, Chr(92), "")
      tournamentStageEncodedId = oMatches.Item(0).submatches(1)
      tournamentStageEncodedId = Replace(tournamentStageEncodedId, Chr(34), "")
      tournamentStageEncodedId = Replace(tournamentStageEncodedId, Chr(44), "")
      tournamentStageEncodedId = Replace(tournamentStageEncodedId, Chr(58), "")
      tournamentStageEncodedId = Replace(tournamentStageEncodedId, Chr(92), "")
     End If
    country_id = 0
    a = 2
        
    Sheets("TotalH2H").Range("A1").Value = ActiveCell.Offset(, -6).Value
    Sheets("TotalH2H").Range("B1").Value = ActiveCell.Offset(, -5).Value
    Sheets("H2H").Range("A1").Value = ActiveCell.Offset(, -6).Value
    Sheets("H2H").Range("B1").Value = ActiveCell.Offset(, -5).Value
    
    Sheets("lorinzo").Range("DS2").Value = ActiveCell.Offset(, -6).Value
    Sheets("lorinzo").Range("DU2").Value = ActiveCell.Offset(, -5).Value
    Sheets("lorinzo").Range("DO2").Value = Left(ActiveCell.Offset(, -8).Value, InStr(1, ActiveCell.Offset(, -8).Value, ":") - 1)
    Sheets("lorinzo").Range("DP2").Value = Right(ActiveCell.Offset(, -8).Value, Len(ActiveCell.Offset(, -8).Value) - InStr(1, ActiveCell.Offset(, -8).Value, ":") - 1)
    soloData = DateValue(ActiveCell.Offset(, -7).Value)
    Sheets("lorinzo").Range("DQ2").Value = soloData
    Sheets("lorinzo").Range("DQ2").NumberFormat = "dd/mm/yyyy"
    Sheets("lorinzo").Range("DR2").Value = Right(ActiveCell.Offset(, -7).Value, Len(ActiveCell.Offset(, -7).Value) - InStr(1, ActiveCell.Offset(, -7).Value, " "))

    Sheets("lorinzo").Range("FZ2").Value = ActiveCell.Offset(, 3).Value
    Sheets("lorinzo").Range("GA2").Value = ActiveCell.Offset(, 4).Value
    Sheets("lorinzo").Range("GB2").Value = ActiveCell.Offset(, 5).Value
    Sheets("lorinzo").Range("GC2").Value = ActiveCell.Offset(, 6).Value
    Sheets("lorinzo").Range("GD2").Value = ActiveCell.Offset(, 7).Value
    Sheets("lorinzo").Range("GE2").Value = ActiveCell.Offset(, 8).Value

    Sheets("SET").Range("C1").Value = ActiveCell.Offset(, -8).Value
    Sheets("SET").Calculate
    Sheets("LINK").Range("N1").Value = ActiveCell.Offset(, -6).Value
    Sheets("LINK").Range("N2").Value = ActiveCell.Offset(, -5).Value
    
    'Get H2H
    temp_hh = 0: temp_hh1 = 0
    Call Download_site("https://www." & sourcer & "x/feed/df_hh_1_" & id & suffix, fs_input)
    Set objRegExp = CreateObject("VBScript.RegExp")
    fs_rows = Split(fs_input, "~"): fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
    Call Show_PrBar_Or_No(fs_rows_length, " NORAM_2025_H2H_ÝNDÝRÝLÝYOR... ")
    For i = 0 To fs_rows_length - 3
    If bShowBar Then Call MyProgresBar
    fs_row = Split(fs_rows(i), "¬"): fs_row_length = UBound(fs_row) - LBound(fs_row): fs_index = Split(fs_row(0), ChrW(&HF7))
    If IsArray(fs_index) Then: fs_index_name = fs_index(0): fs_index_value = fs_index(1)
    If fs_index_name = "KA" Then
    temp_hh = temp_hh + 1
    ElseIf fs_index_name = "KB" Then
    temp_hh1 = temp_hh1 + 1
    ElseIf temp_hh = 1 And temp_hh1 = 3 Then
    For j = 0 To fs_row_length - 1
    fs_row_parts = Split(fs_row(j), ChrW(&HF7))
    Select Case fs_row_parts(0)
    Case "KH": tour_name1 = fs_row_parts(1)
    Case "KF": tour_name2 = fs_row_parts(1)
    Case "KC": date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
    date_match = DateAdd("h", timezone, date_match): date_match = Format(date_match, "dd.mm.yyyy hh:mm")
    Case "KJ": home_name = fs_row_parts(1)
    Case "KK": away_name = fs_row_parts(1)
    Case "KU": home_first = fs_row_parts(1)
    Case "KT": away_first = fs_row_parts(1)
    End Select
    Next j
    tour_name = tour_name1 & ": " & tour_name2
    home_name = Replace(home_name, "*", ""): away_name = Replace(away_name, "*", "")
    hh_m = Array(tour_name, date_match, home_name, away_name, home_first, away_first)
    Sheets("TotalH2H").Range("A" & a & ":F" & a).Value = hh_mm
    If home_name = Sheets("TotalH2H").Range("A1").Value Then: Sheets("H2H").Range("A" & a & ":F" & a).Value = hh_m
    a = a + 1
    End If
    Next i
    If bShowBar Then Unload frmStatusBar
    Sheets("TotalH2H").Range("A:F").Sort Key1:=Sheets("TotalH2H").Columns("B"), Header:=xlYes, Order1:=xlDescending
    Sheets("H2H").Range("A:F").Sort Key1:=Sheets("H2H").Columns("B"), Header:=xlYes, Order1:=xlDescending
    h_a(0, 0) = home_id: h_a(1, 0) = home_id2: h_a(2, 0) = "Home": h_a(3, 0) = "HomeHome": h_a(4, 0) = "HomeAway"
    h_a(0, 1) = away_id: h_a(1, 1) = away_id2: h_a(2, 1) = "Away": h_a(3, 1) = "AwayAway": h_a(4, 1) = "AwayHome"
    rowindx = 2
    
    'Get Home Matches
    Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
    oXMLHTTP.Open "GET", "https://www." & sourcer & "x/feed/pr_1_" & country_id & "_" & participantEncodedIds1 & "_0_0_ru_1", False
    oXMLHTTP.setRequestHeader "X-Fsign", "SW9D1eZo"
    oXMLHTTP.Send
    response = oXMLHTTP.responseText
    fs_rows = Split(response, "¬~")
    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
    Call Show_PrBar_Or_No(fs_rows_length, " NORAM_2025_EV_ÝNDÝRÝLÝYOR...")
     For i = 0 To fs_rows_length - 4
       If bShowBar Then Call MyProgresBar
      fs_row = Split(fs_rows(i), "¬")
      fs_row_length = UBound(fs_row) - LBound(fs_row)
      fs_index = Split(fs_row(0), ChrW(&HF7))
       If IsArray(fs_index) Then
        fs_index_name = fs_index(0)
        fs_index_value = fs_index(1)
       End If
       If fs_index_name = "SA" Then
        sport_id = fs_index_value
       ElseIf fs_index_name = "ZA" Then
        tour_name = ""
        home_name = ""
         For j = 0 To fs_row_length - 1
          fs_row_parts = Split(fs_row(j), ChrW(&HF7))
           If fs_row_parts(0) = "ZA" Then tour_name = fs_row_parts(1)
           If fs_row_parts(0) = "ZB" Then country_id = fs_row_parts(1)
           If fs_row_parts(0) = "ZC" Then tour_id = fs_row_parts(1)
         Next j
       ElseIf fs_index_name = "AA" Then
        home_name = "": home_first = "": away_first = "": home_second = "": away_second = ""
         For j = 0 To fs_row_length - 1
          fs_row_parts = Split(fs_row(j), ChrW(&HF7))
           If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
           If fs_row_parts(0) = "AD" Then
            date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
            date_match = DateAdd("h", timezone, date_match)
            date_match = Format(date_match, "dd.mm.yyyy hh:mm")
           End If
           If fs_row_parts(0) = "AA" Then idios = fs_row_parts(1)
           If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
           If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
           If fs_row_parts(0) = "AT" Then home_first = fs_row_parts(1)
           If fs_row_parts(0) = "AU" Then away_first = fs_row_parts(1)
           If fs_row_parts(0) = "BC" Then home_second = fs_row_parts(1)
           If fs_row_parts(0) = "BD" Then away_second = fs_row_parts(1)
           If fs_row_parts(0) = "PX" Then participantEncodedIds12 = fs_row_parts(1)
          Set oRegExp = CreateObject("VBScript.RegExp")
          oRegExp.Pattern = "\s\(...\)"
          home_name = oRegExp.Replace(home_name, "")
          away_name = oRegExp.Replace(away_name, "")
         Next j
        Call getScoreHT(home_first, away_first, home_second, away_second)
       End If
       If tour_name = "" Or home_name = "" Then
       Else
        Sheets("Home").Range("A" & rowindx).Value = tour_name
        Sheets("Home").Range("B" & rowindx).Value = date_match
        Sheets("Home").Range("C" & rowindx).Value = home_name
        Sheets("Home").Range("D" & rowindx).Value = away_name
        Sheets("Home").Range("E" & rowindx).Value = home_first
        Sheets("Home").Range("F" & rowindx).Value = away_first
        Sheets("Home").Range("G" & rowindx).Value = home_second
        Sheets("Home").Range("H" & rowindx).Value = away_second
         If participantEncodedIds12 = participantEncodedIds1 Then
          Sheets("Home").Range("I" & rowindx).Value = "Home"
          Sheets("HomeHome").Range("A" & rowindx).Value = tour_name
          Sheets("HomeHome").Range("B" & rowindx).Value = date_match
          Sheets("HomeHome").Range("C" & rowindx).Value = home_name
          Sheets("HomeHome").Range("D" & rowindx).Value = away_name
          Sheets("HomeHome").Range("E" & rowindx).Value = home_first
          Sheets("HomeHome").Range("F" & rowindx).Value = away_first
          Sheets("HomeHome").Range("G" & rowindx).Value = home_second
          Sheets("HomeHome").Range("H" & rowindx).Value = away_second
          Sheets("HomeHome").Range("I" & rowindx).Value = "Home"
         Else
          Sheets("Home").Range("I" & rowindx).Value = "Away"
          Sheets("HomeAway").Range("A" & rowindx).Value = tour_name
          Sheets("HomeAway").Range("B" & rowindx).Value = date_match
          Sheets("HomeAway").Range("C" & rowindx).Value = home_name
          Sheets("HomeAway").Range("D" & rowindx).Value = away_name
          Sheets("HomeAway").Range("E" & rowindx).Value = home_first
          Sheets("HomeAway").Range("F" & rowindx).Value = away_first
          Sheets("HomeAway").Range("G" & rowindx).Value = home_second
          Sheets("HomeAway").Range("H" & rowindx).Value = away_second
          Sheets("HomeAway").Range("I" & rowindx).Value = "Away"
         End If
        rowindx = rowindx + 1
       End If
     Next i
     If bShowBar Then Unload frmStatusBar
    Sheets("Home").Range("A:I").Sort Key1:=Sheets("Home").Columns("B"), Header:=xlYes, Order1:=xlDescending
    Sheets("HomeHome").Range("A:I").Sort Key1:=Sheets("HomeHome").Columns("B"), Header:=xlYes, Order1:=xlDescending
    Sheets("HomeAway").Range("A:I").Sort Key1:=Sheets("HomeAway").Columns("B"), Header:=xlYes, Order1:=xlDescending
    rowindx = 2
    
    'Get Away Macthes
    Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
    oXMLHTTP.Open "GET", "https://www." & sourcer & "x/feed/pr_1_" & country_id & "_" & participantEncodedIds2 & "_0_0_ru_1", False
    oXMLHTTP.setRequestHeader "X-Fsign", "SW9D1eZo"
    oXMLHTTP.Send
    response = oXMLHTTP.responseText
    fs_rows = Split(response, "¬~")
    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
    Call Show_PrBar_Or_No(fs_rows_length, "  NORAM_2025_DEP_ÝNDÝRÝLÝYOR... ")
    For i = 0 To fs_rows_length - 4
    If bShowBar Then Call MyProgresBar
    fs_row = Split(fs_rows(i), "¬")
    fs_row_length = UBound(fs_row) - LBound(fs_row)
    fs_index = Split(fs_row(0), ChrW(&HF7))
    If IsArray(fs_index) Then
    fs_index_name = fs_index(0)
    fs_index_value = fs_index(1)
    End If
    If fs_index_name = "SA" Then
    sport_id = fs_index_value
    ElseIf fs_index_name = "ZA" Then
    tour_name = ""
    home_name = ""
    For j = 0 To fs_row_length - 1
    fs_row_parts = Split(fs_row(j), ChrW(&HF7))
    If fs_row_parts(0) = "ZA" Then tour_name = fs_row_parts(1)
    If fs_row_parts(0) = "ZB" Then country_id = fs_row_parts(1)
    If fs_row_parts(0) = "ZC" Then tour_id = fs_row_parts(1)
    Next j
    ElseIf fs_index_name = "AA" Then
    home_name = ""
    home_first = "": away_first = "": home_second = "": away_second = ""
    For j = 0 To fs_row_length - 1
    fs_row_parts = Split(fs_row(j), ChrW(&HF7))
    If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
    If fs_row_parts(0) = "AD" Then
    date_match = DateAdd("s", fs_row_parts(1), "01/01/1970")
    date_match = DateAdd("h", timezone, date_match)
    date_match = Format(date_match, "dd.mm.yyyy hh:mm")
    End If
    If fs_row_parts(0) = "AA" Then idios = fs_row_parts(1)
    If fs_row_parts(0) = "AE" Then home_name = fs_row_parts(1)
    If fs_row_parts(0) = "AF" Then away_name = fs_row_parts(1)
    If fs_row_parts(0) = "AT" Then home_first = fs_row_parts(1)
    If fs_row_parts(0) = "AU" Then away_first = fs_row_parts(1)
    If fs_row_parts(0) = "BC" Then home_second = fs_row_parts(1)
    If fs_row_parts(0) = "BD" Then away_second = fs_row_parts(1)
    If fs_row_parts(0) = "PY" Then participantEncodedIds22 = fs_row_parts(1)
    Set oRegExp = CreateObject("VBScript.RegExp")
    oRegExp.Pattern = "\s\(...\)"
    home_name = oRegExp.Replace(home_name, "")
    away_name = oRegExp.Replace(away_name, "")
    Next j
    Call getScoreHT(home_first, away_first, home_second, away_second)
    End If
    If tour_name = "" Or home_name = "" Then
    Else
    Sheets("Away").Range("A" & rowindx).Value = tour_name
    Sheets("Away").Range("B" & rowindx).Value = date_match
    Sheets("Away").Range("C" & rowindx).Value = home_name
    Sheets("Away").Range("D" & rowindx).Value = away_name
    Sheets("Away").Range("E" & rowindx).Value = home_first
    Sheets("Away").Range("F" & rowindx).Value = away_first
    Sheets("Away").Range("G" & rowindx).Value = home_second
    Sheets("Away").Range("H" & rowindx).Value = away_second
    If participantEncodedIds22 = participantEncodedIds2 Then
    Sheets("Away").Range("I" & rowindx).Value = "Away"
    Sheets("AwayAway").Range("A" & rowindx).Value = tour_name
    Sheets("AwayAway").Range("B" & rowindx).Value = date_match
    Sheets("AwayAway").Range("C" & rowindx).Value = home_name
    Sheets("AwayAway").Range("D" & rowindx).Value = away_name
    Sheets("AwayAway").Range("E" & rowindx).Value = home_first
    Sheets("AwayAway").Range("F" & rowindx).Value = away_first
    Sheets("AwayAway").Range("G" & rowindx).Value = home_second
    Sheets("AwayAway").Range("H" & rowindx).Value = away_second
    Sheets("AwayAway").Range("I" & rowindx).Value = "Away"
    Else
    Sheets("Away").Range("I" & rowindx).Value = "Home"
    Sheets("AwayHome").Range("A" & rowindx).Value = tour_name
    Sheets("AwayHome").Range("B" & rowindx).Value = date_match
    Sheets("AwayHome").Range("C" & rowindx).Value = home_name
    Sheets("AwayHome").Range("D" & rowindx).Value = away_name
    Sheets("AwayHome").Range("E" & rowindx).Value = home_first
    Sheets("AwayHome").Range("F" & rowindx).Value = away_first
    Sheets("AwayHome").Range("G" & rowindx).Value = home_second
    Sheets("AwayHome").Range("H" & rowindx).Value = away_second
    Sheets("AwayHome").Range("I" & rowindx).Value = "Home"
    End If
    rowindx = rowindx + 1
    End If
    Next i
    If bShowBar Then Unload frmStatusBar
    Sheets("Away").Range("A:I").Sort Key1:=Sheets("Away").Columns("B"), Header:=xlYes, Order1:=xlDescending
    Sheets("AwayHome").Range("A:I").Sort Key1:=Sheets("AwayHome").Columns("B"), Header:=xlYes, Order1:=xlDescending
    Sheets("AwayAway").Range("A:I").Sort Key1:=Sheets("AwayAway").Columns("B"), Header:=xlYes, Order1:=xlDescending
    rowindx = 2
    Set oXMLHTTP = CreateObject("MSXML2.XMLHTTP")
    Set oRegExp = CreateObject("VBScript.RegExp"): oRegExp.Global = True: oRegExp.MultiLine = True
    
    'Table Overall
    oXMLHTTP.Open "GET", "https://www." & sourcer & "x/feed/ss_1_" & tournamentEncodedId & "_" & tournamentStageEncodedId & "_table_overall?hp1=" & participantEncodedIds1 & "&hp2=" & participantEncodedIds2 & "&e=" & id, False
    oXMLHTTP.setRequestHeader "X-Fsign", "SW9D1eZo": oXMLHTTP.Send: response = oXMLHTTP.responseText
    response = Replace(response, Chr(9), ""): response = Replace(response, Chr(10), ""): response = Replace(response, Chr(13), "")
    oRegExp.Pattern = ">(\d+)" & Chr(46) & "<(.*?)team_name(.*?)\;" & Chr(34) & ">(.*?)<(.*?)matches(.*?)>(.*?)<(.*?)>(.*?)>(.*?)<(.*?)>(.*?)>(.*?)<(.*?)>(.*?)>(.*?)<(.*?)>(.*?)>(.*?):(.*?)<(.*?)>(.*?)>(.*?)<(.*?)>(.*?)>(.*?)<"
    If oRegExp.Test(response) = True Then
    Set oMatches = oRegExp.Execute(response): rowindx = 2
    cntx = oMatches.Count
    Call Show_PrBar_Or_No(cntx, "  NORAM_2025_GENEL_PUAN_ÝNDÝRÝLÝYOR..")
    For Each m In oMatches
    If bShowBar Then Call MyProgresBar
    ThisWorkbook.Sheets("Table").Range("A" & rowindx).Value = m.submatches(0)
    ThisWorkbook.Sheets("Table").Range("B" & rowindx).Value = m.submatches(3)
    ThisWorkbook.Sheets("Table").Range("C" & rowindx).Value = m.submatches(6)
    ThisWorkbook.Sheets("Table").Range("D" & rowindx).Value = m.submatches(9)
    ThisWorkbook.Sheets("Table").Range("E" & rowindx).Value = m.submatches(12)
    ThisWorkbook.Sheets("Table").Range("F" & rowindx).Value = m.submatches(15)
    ThisWorkbook.Sheets("Table").Range("G" & rowindx).Value = m.submatches(18)
    ThisWorkbook.Sheets("Table").Range("H" & rowindx).Value = m.submatches(19)
    ThisWorkbook.Sheets("Table").Range("I" & rowindx).Value = m.submatches(25)
    rowindx = rowindx + 1
    Next
    If bShowBar Then Unload frmStatusBar
    End If
    
    'Table Overall
    b1 = 2
    standings = getTable(id, sourcer, "table_overall")
    For Each submatches In standings
        If IsEmpty(submatches) Then Exit For
        ThisWorkbook.Sheets("Table").Range("A" & b1).Value = submatches(0)
        ThisWorkbook.Sheets("Table").Range("B" & b1).Value = submatches(3)
        ThisWorkbook.Sheets("Table").Range("C" & b1).Value = submatches(6)
        ThisWorkbook.Sheets("Table").Range("D" & b1).Value = submatches(9)
        ThisWorkbook.Sheets("Table").Range("E" & b1).Value = submatches(12)
        ThisWorkbook.Sheets("Table").Range("F" & b1).Value = submatches(15)
        ThisWorkbook.Sheets("Table").Range("G" & b1).Value = submatches(18)
        ThisWorkbook.Sheets("Table").Range("H" & b1).Value = submatches(19)
        ThisWorkbook.Sheets("Table").Range("I" & b1).Value = submatches(25)
        b1 = b1 + 1
    Next submatches

    'Table home
    b1 = 2
    standings = getTable(id, sourcer, "table_home")
    For Each submatches In standings
        If IsEmpty(submatches) Then Exit For
        ThisWorkbook.Sheets("Table").Range("K" & b1).Value = submatches(0)
        ThisWorkbook.Sheets("Table").Range("L" & b1).Value = submatches(3)
        ThisWorkbook.Sheets("Table").Range("M" & b1).Value = submatches(6)
        ThisWorkbook.Sheets("Table").Range("N" & b1).Value = submatches(9)
        ThisWorkbook.Sheets("Table").Range("O" & b1).Value = submatches(12)
        ThisWorkbook.Sheets("Table").Range("P" & b1).Value = submatches(15)
        ThisWorkbook.Sheets("Table").Range("Q" & b1).Value = submatches(18)
        ThisWorkbook.Sheets("Table").Range("R" & b1).Value = submatches(19)
        ThisWorkbook.Sheets("Table").Range("S" & b1).Value = submatches(25)
        b1 = b1 + 1
    Next submatches

    'Table Away
    b1 = 2
    standings = getTable(id, sourcer, "table_away")
    For Each submatches In standings
        If IsEmpty(submatches) Then Exit For
        ThisWorkbook.Sheets("Table").Range("U" & b1).Value = submatches(0)
        ThisWorkbook.Sheets("Table").Range("V" & b1).Value = submatches(3)
        ThisWorkbook.Sheets("Table").Range("W" & b1).Value = submatches(6)
        ThisWorkbook.Sheets("Table").Range("X" & b1).Value = submatches(9)
        ThisWorkbook.Sheets("Table").Range("Y" & b1).Value = submatches(12)
        ThisWorkbook.Sheets("Table").Range("Z" & b1).Value = submatches(15)
        ThisWorkbook.Sheets("Table").Range("AA" & b1).Value = submatches(18)
        ThisWorkbook.Sheets("Table").Range("AB" & b1).Value = submatches(19)
        ThisWorkbook.Sheets("Table").Range("AC" & b1).Value = submatches(25)
        b1 = b1 + 1
    Next submatches

    'Form Overall
    b1 = 2
    standings = getTable(id, sourcer, "form_overall")
    For Each submatches In standings
        If IsEmpty(submatches) Then Exit For
        ThisWorkbook.Sheets("FORM").Range("A" & b1).Value = submatches(0)
        ThisWorkbook.Sheets("FORM").Range("B" & b1).Value = submatches(3)
        ThisWorkbook.Sheets("FORM").Range("C" & b1).Value = submatches(6)
        ThisWorkbook.Sheets("FORM").Range("D" & b1).Value = submatches(9)
        ThisWorkbook.Sheets("FORM").Range("E" & b1).Value = submatches(12)
        ThisWorkbook.Sheets("FORM").Range("F" & b1).Value = submatches(15)
        ThisWorkbook.Sheets("FORM").Range("G" & b1).Value = submatches(18)
        ThisWorkbook.Sheets("FORM").Range("H" & b1).Value = submatches(19)
        ThisWorkbook.Sheets("FORM").Range("I" & b1).Value = submatches(25)
        b1 = b1 + 1
    Next submatches

    'Form home
    b1 = 2
    standings = getTable(id, sourcer, "form_home")
    For Each submatches In standings
        If IsEmpty(submatches) Then Exit For
        ThisWorkbook.Sheets("FORM").Range("K" & b1).Value = submatches(0)
        ThisWorkbook.Sheets("FORM").Range("L" & b1).Value = submatches(3)
        ThisWorkbook.Sheets("FORM").Range("M" & b1).Value = submatches(6)
        ThisWorkbook.Sheets("FORM").Range("N" & b1).Value = submatches(9)
        ThisWorkbook.Sheets("FORM").Range("O" & b1).Value = submatches(12)
        ThisWorkbook.Sheets("FORM").Range("P" & b1).Value = submatches(15)
        ThisWorkbook.Sheets("FORM").Range("Q" & b1).Value = submatches(18)
        ThisWorkbook.Sheets("FORM").Range("R" & b1).Value = submatches(19)
        ThisWorkbook.Sheets("FORM").Range("S" & b1).Value = submatches(25)
        b1 = b1 + 1
    Next submatches

    'Form Away
    b1 = 2
    standings = getTable(id, sourcer, "form_away")
    For Each submatches In standings
        If IsEmpty(submatches) Then Exit For
        ThisWorkbook.Sheets("FORM").Range("U" & b1).Value = submatches(0)
        ThisWorkbook.Sheets("FORM").Range("V" & b1).Value = submatches(3)
        ThisWorkbook.Sheets("FORM").Range("W" & b1).Value = submatches(6)
        ThisWorkbook.Sheets("FORM").Range("X" & b1).Value = submatches(9)
        ThisWorkbook.Sheets("FORM").Range("Y" & b1).Value = submatches(12)
        ThisWorkbook.Sheets("FORM").Range("Z" & b1).Value = submatches(15)
        ThisWorkbook.Sheets("FORM").Range("AA" & b1).Value = submatches(18)
        ThisWorkbook.Sheets("FORM").Range("AB" & b1).Value = submatches(19)
        ThisWorkbook.Sheets("FORM").Range("AC" & b1).Value = submatches(25)
        b1 = b1 + 1
    Next submatches

    getMS_Corner
    Application.StatusBar = True
    getOdds (id)
    Insert_PRONO
    optimize (False)
End Sub

Sub getOdds(id As String)
    optimize (True)
    timezone = Sheets("LISTE").Range("X2").Value - 1
    dayzone = Sheets("LISTE").Range("Z2").Value - 8
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", "https://www.livescore.in/ru/x/feed/fo_1_" & dayzone & "_" & timezone & "_ru_1_0", False
    'http.Open "GET", "http://d.soccer24.com/x/feed/d_od_" & id & "_en_2_eu", False
    http.setRequestHeader "X-Fsign", "SW9D1eZo"
    http.Send
    fs_input = http.responseText
    Set objRegExp = CreateObject("VBScript.RegExp")
    '1X2
    objRegExp.Pattern = "block-1x2-ft(.*?)bookmaker(.*?)bet365(.*?)odds-wrap(.*?)alt=" & Chr(34) & "(.*?):" & Chr(34) & ">(.*?)<\/span>(.*?)odds-wrap(.*?)alt=" & Chr(34) & "(.*?):" & Chr(34) & ">(.*?)<\/span>(.*?)odds-wrap(.*?)alt=" & Chr(34) & "(.*?):" & Chr(34) & ">(.*?)<\/span>"
    If objRegExp.Test(fs_input) = True Then
        Set objMatches = objRegExp.Execute(fs_input)
        objRegExp.Pattern = "(.*)\[(.*)\](.*)"
        If objRegExp.Test(objMatches.Item(0).submatches(4)) = True Then
            Set objMatches2 = objRegExp.Execute(objMatches.Item(0).submatches(4))
            Sheets("base").Range("A2").Value = "Ï1"
            Sheets("base").Range("B2").Value = objMatches2.Item(0).submatches(0)
            Sheets("base").Range("C2").Value = objMatches2.Item(0).submatches(2)
        Else
            Sheets("base").Range("A2").Value = "Ï1"
            Sheets("base").Range("B2").Value = objMatches.Item(0).submatches(5)
            Sheets("base").Range("C2").Value = objMatches.Item(0).submatches(5)
        End If
        If objRegExp.Test(objMatches.Item(0).submatches(8)) = True Then
            Set objMatches2 = objRegExp.Execute(objMatches.Item(0).submatches(8))
            Sheets("base").Range("A3").Value = "X"
            Sheets("base").Range("B3").Value = objMatches2.Item(0).submatches(0)
            Sheets("base").Range("C3").Value = objMatches2.Item(0).submatches(2)
        Else
            Sheets("base").Range("A3").Value = "X"
            Sheets("base").Range("B3").Value = objMatches.Item(0).submatches(9)
            Sheets("base").Range("C3").Value = objMatches.Item(0).submatches(9)
        End If
        If objRegExp.Test(objMatches.Item(0).submatches(12)) = True Then
            Set objMatches2 = objRegExp.Execute(objMatches.Item(0).submatches(12))
            Sheets("base").Range("A4").Value = "Ï2"
            Sheets("base").Range("B4").Value = objMatches2.Item(0).submatches(0)
            Sheets("base").Range("C4").Value = objMatches2.Item(0).submatches(2)
        Else
            Sheets("base").Range("A4").Value = "Ï2"
            Sheets("base").Range("B4").Value = objMatches.Item(0).submatches(13)
            Sheets("base").Range("C4").Value = objMatches.Item(0).submatches(13)
        End If
    End If
    'Total2.5
    objRegExp.Pattern = "odds_ou_2.5(.*?)bookmaker(.*?)bet365(.*?)odds-wrap(.*?)alt=" & Chr(34) & "(.*?):" & Chr(34) & ">(.*?)<\/span>(.*?)odds-wrap(.*?)alt=" & Chr(34) & "(.*?):" & Chr(34) & ">(.*?)<\/span>"
    If objRegExp.Test(fs_input) = True Then
        Set objMatches = objRegExp.Execute(fs_input)
        objRegExp.Pattern = "(.*)\[(.*)\](.*)"
        If objRegExp.Test(objMatches.Item(0).submatches(4)) = True Then
            Set objMatches2 = objRegExp.Execute(objMatches.Item(0).submatches(4))
            Sheets("base").Range("A5").Value = "ÒÁ2.5"
            Sheets("base").Range("B5").Value = objMatches2.Item(0).submatches(0)
            Sheets("base").Range("C5").Value = objMatches2.Item(0).submatches(2)
        Else
            Sheets("base").Range("A5").Value = "ÒÁ2.5"
            Sheets("base").Range("B5").Value = objMatches.Item(0).submatches(5)
            Sheets("base").Range("C5").Value = objMatches.Item(0).submatches(5)
        End If
        If objRegExp.Test(objMatches.Item(0).submatches(8)) = True Then
            Set objMatches2 = objRegExp.Execute(objMatches.Item(0).submatches(8))
            Sheets("base").Range("A6").Value = "ÒÌ2.5"
            Sheets("base").Range("B6").Value = objMatches2.Item(0).submatches(0)
            Sheets("base").Range("C6").Value = objMatches2.Item(0).submatches(2)
        Else
            Sheets("base").Range("A6").Value = "ÒÌ2.5"
            Sheets("base").Range("B6").Value = objMatches.Item(0).submatches(9)
            Sheets("base").Range("C6").Value = objMatches.Item(0).submatches(9)
        End If
    End If
    'BTS
    objRegExp.Pattern = "odds_both_teams_to_score(.*?)bookmaker(.*?)bet365(.*?)odds-wrap(.*?)alt=" & Chr(34) & "(.*?):" & Chr(34) & ">(.*?)<\/span>(.*?)odds-wrap(.*?)alt=" & Chr(34) & "(.*?):" & Chr(34) & ">(.*?)<\/span>"
    If objRegExp.Test(fs_input) = True Then
        Set objMatches = objRegExp.Execute(fs_input)
        objRegExp.Pattern = "(.*)\[(.*)\](.*)"
        If objRegExp.Test(objMatches.Item(0).submatches(4)) = True Then
            Set objMatches2 = objRegExp.Execute(objMatches.Item(0).submatches(4))
            Sheets("base").Range("A7").Value = "ÎÇ"
            Sheets("base").Range("B7").Value = objMatches2.Item(0).submatches(0)
            Sheets("base").Range("C7").Value = objMatches2.Item(0).submatches(2)
        Else
            Sheets("base").Range("A7").Value = "ÎÇ"
            Sheets("base").Range("B7").Value = objMatches.Item(0).submatches(5)
            Sheets("base").Range("C7").Value = objMatches.Item(0).submatches(5)
        End If
        If objRegExp.Test(objMatches.Item(0).submatches(8)) = True Then
            Set objMatches2 = objRegExp.Execute(objMatches.Item(0).submatches(8))
            Sheets("base").Range("A8").Value = "ÎÍÇ"
            Sheets("base").Range("B8").Value = objMatches2.Item(0).submatches(0)
            Sheets("base").Range("C8").Value = objMatches2.Item(0).submatches(2)
        Else
            Sheets("base").Range("A8").Value = "ÎÍÇ"
            Sheets("base").Range("B8").Value = objMatches.Item(0).submatches(9)
            Sheets("base").Range("C8").Value = objMatches.Item(0).submatches(9)
        End If
    End If
    optimize (False)
End Sub

Sub getResults()
    On Error Resume Next
    lRetVal = MsgBox("Äàòó âûáðàëè?", vbYesNo + vbQuestion, "Ïðîâåðüòå äàòó...")
    If lRetVal = vbNo Then
        Exit Sub
    End If
        If Worksheets("LISTE").AutoFilterMode = True Then
        Worksheets("LISTE").Rows.AutoFilter
        Else
        End If
    timezone = Sheets("LISTE").Range("X2").Value - 1
    dayzone = Sheets("LISTE").Range("Z2").Value - 8
    sourcer = Sheets("LISTE").Range("AB2").Value

    If sourcer = 1 Then
        sourcer = "flashscore.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 2 Then
        sourcer = "soccer24.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 3 Then
        sourcer = "flashfootball.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 4 Then
        sourcer = "flashscorekz.com/"
        suffix = "_en_1_"
    ElseIf sourcer = 5 Then
        sourcer = "livescore.in/ru/"
        suffix = "_ru_1"
    ElseIf sourcer = 6 Then
        sourcer = "livesport.com/ru/"
        suffix = "_ru_1"
    End If
    Set http = CreateObject("MSXML2.XMLHTTP")
    http.Open "GET", "https://www." & sourcer & "x/feed/f_1_" & dayzone & "_" & timezone & suffix, False
    http.setRequestHeader "X-Fsign", "SW9D1eZo"
    http.Send
    fs_input = http.responseText
    fs_rows = Split(fs_input, "¬~")
    fs_rows_length = UBound(fs_rows) - LBound(fs_rows)
    For i = 0 To fs_rows_length - 4
        fs_row = Split(fs_rows(i), "¬")
        fs_row_length = UBound(fs_row) - LBound(fs_row)
        fs_index = Split(fs_row(0), ChrW(&HF7))
        If IsArray(fs_index) Then
            fs_index_name = fs_index(0)
            fs_index_value = fs_index(1)
        End If
        If fs_index_name = "SA" Then
            sport_id = fs_index_value
        ElseIf fs_index_name = "ZA" Then
            For j = 0 To fs_row_length - 1
                fs_row_parts = Split(fs_row(j), ChrW(&HF7))
                If fs_row_parts(0) = "ZA" Then tour_name = fs_row_parts(1)
                If fs_row_parts(0) = "ZB" Then country_id = fs_row_parts(1)
            Next j
        ElseIf fs_index_name = "AA" Then
            first_home = "": first_away = "": second_home = "": second_away = ""
            For j = 0 To fs_row_length - 1
                fs_row_parts = Split(fs_row(j), ChrW(&HF7))
                If fs_row_parts(0) = "AA" Then match_id = fs_row_parts(1)
                If fs_row_parts(0) = "AT" Then first_home = fs_row_parts(1)
                If fs_row_parts(0) = "AU" Then first_away = fs_row_parts(1)
                If fs_row_parts(0) = "BC" Then second_home = fs_row_parts(1)
                If fs_row_parts(0) = "BD" Then second_away = fs_row_parts(1)
                If fs_row_parts(0) = "AB" Then status_game = fs_row_parts(1)
                If fs_row_parts(0) = "AC" Then status_game_code = fs_row_parts(1)
            Next j
            Call getScoreHT(first_home, first_away, second_home, second_away)
            Set fcell = ThisWorkbook.Sheets("LISTE").Columns("E:E").Find(match_id)
            rowindx = CStr(fcell.Row)
            If status_game = 3 And (status_game_code = 3 Or status_game_code = 10 Or status_game_code = 11) And first_home <> "" And second_home <> "" Then
                Sheets("LISTE").Range("k" & rowindx).Value = first_home & " : " & first_away
                Sheets("LISTE").Range("j" & rowindx).Value = (Val(first_home) + Val(second_home)) & " : " & (Val(first_away) + Val(second_away))

            End If
        End If
    rowindx = 0
    Next i
    Call FILTR
End Sub

Function getTable(id, sourcer, table_name)
    Dim table(33) As Variant
    Dim game(25) As Variant
    
    Select Case table_name:
        Case "table_overall": table_index = 1: my_temper = "0"
        Case "table_home": table_index = 2: my_temper = "0"
        Case "table_away": table_index = 3: my_temper = "0"
        Case "form_overall": table_index = 5: my_temper = "0"
        Case "form_home": table_index = 8: my_temper = "0"
        Case "form_away": table_index = 9: my_temper = "0"
        Case "over_under_overall": table_index = 6: my_temper = "2.5"
        Case "over_under_home": table_index = 17: my_temper = "2.5"
        Case "over_under_away": table_index = 18: my_temper = "2.5"
    End Select
    
    T = 0
    Set objHttp = CreateObject("MSXML2.XMLHTTP")
    objHttp.Open "GET", "https://www." & sourcer & "x/feed/df_to_1_" & id & "_" & table_index, False
    objHttp.setRequestHeader "X-Fsign", "SW9D1eZo"
    objHttp.Send
    fs_input = objHttp.responseText
    fs_rows = Split(fs_input, "¬~")
    fs_rows_len = UBound(fs_rows) - LBound(fs_rows)
    For i = 0 To fs_rows_len - 1
        fs_row = Split(fs_rows(i), "¬")
        fs_row_len = UBound(fs_row) - LBound(fs_row)
        fs_index = Split(fs_row(0), ChrW(&HF7))
        If IsArray(fs_index) Then
            fs_index_name = fs_index(0)
            fs_index_value = fs_index(1)
        End If
        If fs_index_name = "TR" And temper = True Then
            Erase game
            For j = 0 To fs_row_len
                fs_row_parts = Split(fs_row(j), ChrW(&HF7))
                Select Case fs_row_parts(0):
                    Case "TR": game(0) = fs_row_parts(1)
                    Case "TN": game(3) = fs_row_parts(1)
                    Case "TM":
                        f = fs_row_parts(1)
                        game(6) = f
                    Case "TWR", "OUO": game(9) = fs_row_parts(1)
                    Case "TDR", "OUU": game(12) = fs_row_parts(1)
                    Case "TLR": If IsEmpty(game(15)) Then game(15) = fs_row_parts(1)
                    Case "TG":
                        gols = Split(fs_row_parts(1), ":")
                        If IsEmpty(game(15)) Then game(15) = gols(0)
                        game(16) = gols(1)
                        game(18) = gols(0)
                        game(19) = gols(1)
                    Case "TP": game(25) = fs_row_parts(1)
                End Select
                    
            Next j
            If (table_index = 5 Or table_index = 8 Or table_index = 9) And f < 5 Then GoTo next_item
            If T > 33 Then GoTo return_table
            table(T) = game
            T = T + 1
        ElseIf fs_index_name = "ETI" Then
            temper = False
            If fs_index_value = my_temper Then temper = True
        End If
next_item:
    Next i
return_table:
    getTable = table
End Function

Sub Download_site(str, responseText)
    On Error Resume Next
    Dim i, myHTTP As Object
    myHTTP.responseText = Empty
    If myHTTP Is Nothing Then: Set myHTTP = CreateObject("MSXML2.XMLHTTP")
    myHTTP.Open "GET", str, False: myHTTP.setRequestHeader "X-Fsign", "SW9D1eZo": myHTTP.Send: responseText = myHTTP.responseText
    i = 1
    Do While responseText = Empty
    Application.Wait Now + TimeSerial(0, 0, 1): myHTTP.Send: i = i + 1
    If i = 10 Then
    MsgBox "error": Exit Sub
    End If
    Loop
End Sub


