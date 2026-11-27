Attribute VB_Name = "Module2"
Sub clearParsed()
    Sheets("TotalH2H").Columns("A:F").Clear
    Sheets("H2H").Columns("A:F").Clear

    Sheets("Home").Columns("A:I").Clear
    Sheets("Home").Range("A1").Value = "Liga"
    Sheets("Home").Range("B1").Value = "Data/Ora"
    Sheets("Home").Range("C1").Value = "Home"
    Sheets("Home").Range("D1").Value = "Away"
    Sheets("Home").Range("E1").Value = "Home/HT1"
    Sheets("Home").Range("F1").Value = "Away/HT1"
    Sheets("Home").Range("G1").Value = "Home/HT2"
    Sheets("Home").Range("H1").Value = "Away/HT2"
    Sheets("Home").Range("I1").Value = "Home/Away"
    
    Sheets("HomeHome").Columns("A:I").Clear
    Sheets("HomeHome").Range("A1").Value = "Liga"
    Sheets("HomeHome").Range("B1").Value = "Data/Ora"
    Sheets("HomeHome").Range("C1").Value = "Home"
    Sheets("HomeHome").Range("D1").Value = "Away"
    Sheets("HomeHome").Range("E1").Value = "Home/HT1"
    Sheets("HomeHome").Range("F1").Value = "Away/HT1"
    Sheets("HomeHome").Range("G1").Value = "Home/HT2"
    Sheets("HomeHome").Range("H1").Value = "Away/HT2"
    Sheets("HomeHome").Range("I1").Value = "Home/Away"
    
    Sheets("HomeAway").Columns("A:I").Clear
    Sheets("HomeAway").Range("A1").Value = "Liga"
    Sheets("HomeAway").Range("B1").Value = "Data/Ora"
    Sheets("HomeAway").Range("C1").Value = "Home"
    Sheets("HomeAway").Range("D1").Value = "Away"
    Sheets("HomeAway").Range("E1").Value = "Home/HT1"
    Sheets("HomeAway").Range("F1").Value = "Away/HT1"
    Sheets("HomeAway").Range("G1").Value = "Home/HT2"
    Sheets("HomeAway").Range("H1").Value = "Away/HT2"
    Sheets("HomeAway").Range("I1").Value = "Home/Away"
    
    Sheets("Away").Columns("A:I").Clear
    Sheets("Away").Range("A1").Value = "Liga"
    Sheets("Away").Range("B1").Value = "Data/Ora"
    Sheets("Away").Range("C1").Value = "Home"
    Sheets("Away").Range("D1").Value = "Away"
    Sheets("Away").Range("E1").Value = "Home/HT1"
    Sheets("Away").Range("F1").Value = "Away/HT1"
    Sheets("Away").Range("G1").Value = "Home/HT2"
    Sheets("Away").Range("H1").Value = "Away/HT2"
    Sheets("Away").Range("I1").Value = "Home/Away"
    
    Sheets("AwayHome").Columns("A:I").Clear
    Sheets("AwayHome").Range("A1").Value = "Liga"
    Sheets("AwayHome").Range("B1").Value = "Data/Ora"
    Sheets("AwayHome").Range("C1").Value = "Home"
    Sheets("AwayHome").Range("D1").Value = "Away"
    Sheets("AwayHome").Range("E1").Value = "Home/HT1"
    Sheets("AwayHome").Range("F1").Value = "Away/HT1"
    Sheets("AwayHome").Range("G1").Value = "Home/HT2"
    Sheets("AwayHome").Range("H1").Value = "Away/HT2"
    Sheets("AwayHome").Range("I1").Value = "Home/Away"
    
    Sheets("AwayAway").Columns("A:I").Clear
    Sheets("AwayAway").Range("A1").Value = "Liga"
    Sheets("AwayAway").Range("B1").Value = "Data/Ora"
    Sheets("AwayAway").Range("C1").Value = "Home"
    Sheets("AwayAway").Range("D1").Value = "Away"
    Sheets("AwayAway").Range("E1").Value = "Home/HT1"
    Sheets("AwayAway").Range("F1").Value = "Away/HT1"
    Sheets("AwayAway").Range("G1").Value = "Home/HT2"
    Sheets("AwayAway").Range("H1").Value = "Away/HT2"
    Sheets("AwayAway").Range("I1").Value = "Home/Away"
    
    Sheets("Table").Columns("A:AC").Clear
    Sheets("Table").Range("A1").Value = "Loc"
    Sheets("Table").Range("B1").Value = "Echipe"
    Sheets("Table").Range("C1").Value = "MJ"
    Sheets("Table").Range("D1").Value = "W"
    Sheets("Table").Range("E1").Value = "D"
    Sheets("Table").Range("F1").Value = "L"
    Sheets("Table").Range("G1").Value = "GM"
    Sheets("Table").Range("H1").Value = "GP"
    Sheets("Table").Range("I1").Value = "PCT."
    Sheets("Table").Range("K1").Value = "Loc"
    Sheets("Table").Range("L1").Value = "Echipe"
    Sheets("Table").Range("M1").Value = "MJ"
    Sheets("Table").Range("N1").Value = "W"
    Sheets("Table").Range("O1").Value = "D"
    Sheets("Table").Range("P1").Value = "L"
    Sheets("Table").Range("Q1").Value = "GM"
    Sheets("Table").Range("R1").Value = "GP"
    Sheets("Table").Range("S1").Value = "PCT."
    Sheets("Table").Range("U1").Value = "Loc"
    Sheets("Table").Range("V1").Value = "Echipe"
    Sheets("Table").Range("W1").Value = "MJ"
    Sheets("Table").Range("X1").Value = "W"
    Sheets("Table").Range("Y1").Value = "D"
    Sheets("Table").Range("Z1").Value = "L"
    Sheets("Table").Range("AA1").Value = "GM"
    Sheets("Table").Range("AB1").Value = "GP"
    Sheets("Table").Range("AC1").Value = "PCT."
    
    Sheets("FORM").Columns("A:AC").Clear
    Sheets("FORM").Range("A1").Value = "Loc"
    Sheets("FORM").Range("B1").Value = "Echipe"
    Sheets("FORM").Range("C1").Value = "MJ"
    Sheets("FORM").Range("D1").Value = "W"
    Sheets("FORM").Range("E1").Value = "D"
    Sheets("FORM").Range("F1").Value = "L"
    Sheets("FORM").Range("G1").Value = "GM"
    Sheets("FORM").Range("H1").Value = "GP"
    Sheets("FORM").Range("I1").Value = "PCT."
    Sheets("FORM").Range("K1").Value = "Loc"
    Sheets("FORM").Range("L1").Value = "Echipe"
    Sheets("FORM").Range("M1").Value = "MJ"
    Sheets("FORM").Range("N1").Value = "W"
    Sheets("FORM").Range("O1").Value = "D"
    Sheets("FORM").Range("P1").Value = "L"
    Sheets("FORM").Range("Q1").Value = "GM"
    Sheets("FORM").Range("R1").Value = "GP"
    Sheets("FORM").Range("S1").Value = "PCT."
    Sheets("FORM").Range("U1").Value = "Loc"
    Sheets("FORM").Range("V1").Value = "Echipe"
    Sheets("FORM").Range("W1").Value = "MJ"
    Sheets("FORM").Range("X1").Value = "W"
    Sheets("FORM").Range("Y1").Value = "D"
    Sheets("FORM").Range("Z1").Value = "L"
    Sheets("FORM").Range("AA1").Value = "GM"
    Sheets("FORM").Range("AB1").Value = "GP"
    Sheets("FORM").Range("AC1").Value = "PCT."
    
    Sheets("base").Columns("A:C").Clear
    Sheets("base").Range("A1").Value = "Идентификатор"
    Sheets("base").Range("B1").Value = "Стартовый"
    Sheets("base").Range("C1").Value = "Текущий"
    
    Sheets("LISTE").Select
End Sub

Sub clearMain()
    Sheets("LISTE").Columns("A:Q").ClearContents
    Sheets("LISTE").Columns("U").ClearContents
    Sheets("LISTE").Range("A1").Value = "COUNTRY AND LEAGUE"
    Sheets("LISTE").Range("B1").Value = "DATA/ORA"
    Sheets("LISTE").Range("C1").Value = "HOME"
    Sheets("LISTE").Range("D1").Value = "AWAY"
    Sheets("LISTE").Range("E1").Value = "Match_ID"
    Sheets("LISTE").Range("F1").Value = "Country_ID"
    Sheets("LISTE").Range("G1").Value = "home_ID"
    Sheets("LISTE").Range("H1").Value = "away_ID"
    Sheets("LISTE").Range("I1").Value = "STUDY"
    Sheets("LISTE").Range("J1").Value = "FT"
    Sheets("LISTE").Range("K1").Value = "HT"
    Sheets("LISTE").Range("L1").Value = "1"
    Sheets("LISTE").Range("M1").Value = "X"
    Sheets("LISTE").Range("N1").Value = "2"
    Sheets("LISTE").Range("O1").Value = "1"
    Sheets("LISTE").Range("P1").Value = "X"
    Sheets("LISTE").Range("Q1").Value = "2"
    Sheets("LISTE").Range("R1").Value = "1"
    Sheets("LISTE").Range("S1").Value = "X"
    Sheets("LISTE").Range("T1").Value = "2"
    Sheets("LISTE").Range("A:U").AutoFilter
    Sheets("LISTE").Select
End Sub

Sub clearAll()
    clearParsed
    clearMain
    refreshAll
End Sub

Sub Pulisci()
    Sheets("ARSIF").Range("B3:BL1002").ClearContents
End Sub

Sub Insert_PRONO()
  Dim a As String
    optimize (True)
    Sheets("lorinzo").Visible = True
    Sheets("lorinzo").Select
    Range("DO2:FY2").Select
    Selection.Copy
    Sheets("ARSIF").Select
    a = Sheets("ARSIF").Range("B1:B1002").Cells.SpecialCells(xlCellTypeConstants).Count + 2
    Range("B" & a).Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    ActiveCell.Offset(1, 0).Range("A1").Select
    Application.CutCopyMode = False
    Range("D" & a).Value = DateValue(Range("D" & a).Value)
    Sheets("lorinzo").Visible = xlSheetHidden
    Sheets("LISTE").Select
End Sub

Sub FiltroP()
    Dim ws As Worksheet
    
    Set ws = ActiveSheet
    ultRiga = Worksheets("ARSIF").Cells(Rows.Count, "B").End(xlUp).Row + 1
    
     
'     ' Converte il testo in data reale (DMY = Day Month Year)
'    With ws.Range("D3:D" & ultRiga)
'        .TextToColumns Destination:=ws.Range("D3"), DataType:=xlDelimited, _
'            FieldInfo:=Array(1, xlDMYFormat)
'        ' Forza il formato visivo italiano
'        .NumberFormat = "dd/mm/yyyy"
'    End With
'     ' --- FASE 1: CONVERSIONE TESTO IN DATA ---
'    ' Seleziona la colonna D (Data) e forza la conversione
'    With ws.Range("D3:D" & ultRiga)
'        .TextToColumns Destination:=ws.Range("D3"), DataType:=xlDelimited, _
'            TextQualifier:=xlDoubleQuote, ConsecutiveDelimiter:=False, Tab:=True, _
'            Semicolon:=False, Comma:=False, Space:=False, Other:=False, _
'            FieldInfo:=Array(1, xlDMYFormat), TrailingMinusNumbers:=True
'    End With
    
    Range("B2:BL" & ultRiga).Select
    Range(Selection, ActiveCell.SpecialCells(xlLastCell)).Select
    Range(Selection, Cells(1)).Select
    Range("A2:BL" & ultRiga).Select
    Range("B2").Activate
    ActiveWindow.LargeScroll ToRight:=1
    Range("B2:BL" & ultRiga).Select
    ActiveWindow.SmallScroll ToRight:=-3
    ActiveWorkbook.Worksheets("ARSIF").Sort.SortFields.Clear
    ActiveWorkbook.Worksheets("ARSIF").Sort.SortFields.Add2 Key:=Range("B3:B" & ultRiga) _
        , SortOn:=xlSortOnValues, Order:=xlAscending, CustomOrder:= _
        "ITALY,ENGLAND,GERMANY,SPAIN,FRANCE,NETHERLANDS,PORTUGAL,SCOTLAND,SWITZERLAND,BELGIUM,AUSTRIA,POLAND,TURKEY,SERBIA,CROATIA,DENMARK,SWEDEN,NORWAY,WALES,CYPRUS,CZECH REPUBLIC,GREECE,SOUTH AFRICA,ROMANIA,MOROCCO,ISRAEL,EUROPE" _
        , DataOption:=xlSortNormal
    ActiveWorkbook.Worksheets("ARSIF").Sort.SortFields.Add2 Key:=Range("C3:C" & ultRiga) _
        , SortOn:=xlSortOnValues, Order:=xlAscending, CustomOrder:= _
        "Serie A,Serie B,Serie C - Group A,Serie C - Group B,Serie C - Group C,Premier League,Championship,League One,League Two,National League,National League North,National League South,Bundesliga,2. Bundesliga,3. Liga,LaLiga,LaLiga2,Ligue 1,Ligue 2,Ligue 3,Eredivisie,Eerste Divisie,Tweede Divisie,Liga Portugal,Liga Portugal 2,Premiership,Championship,League One,League Two,Super " & _
        "League,Challenge League,Jupiler Pro League,Challenger Pro League,Bundesliga,2. Liga,Ekstraklasa,Division 1,Division 2,Super Lig,1. Lig,2. Lig Red Group,2. Lig White Group,Super Liga,Prva Liga,HNL,Prva NL,Superliga,1st Division,Allsvenskan,Eliteserien,OBOS-ligaen,Cymru Premier,Cyprus League,Chance Liga,ChNL,Super League,Premiership,Motsepe Foundation Championship,Lig" & _
        "a 1,Liga 2,Botola Pro,Botola 2,Ligat ha'Al,Leumit League,Champions League - League phase,Europa League - League phase,Conference League - League phase" & _
        "", DataOption:=xlSortNormal
    ActiveWorkbook.Worksheets("ARSIF").Sort.SortFields.Add2 Key:=Range("D3:D" & ultRiga) _
        , SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    ActiveWorkbook.Worksheets("ARSIF").Sort.SortFields.Add2 Key:=Range("E3:E" & ultRiga) _
        , SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
    With ActiveWorkbook.Worksheets("ARSIF").Sort
        .SetRange Range("B2:BR" & ultRiga)
        .Header = xlYes
        .MatchCase = False
        .Orientation = xlTopToBottom
        .SortMethod = xlPinYin
        .Apply
    End With
    ActiveWindow.SmallScroll Down:=-21
    Range("B3").Select
End Sub

Sub OrdinaDatiCalcio_Finale()
    Dim ws As Worksheet
    Dim lastRow As Long
    
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    
    If lastRow < 2 Then Exit Sub
    
    Application.ScreenUpdating = False
    
    ' Converte il testo in data reale (DMY = Day Month Year)
    With ws.Range("D2:D" & lastRow)
        .TextToColumns Destination:=ws.Range("D2"), DataType:=xlDelimited, _
            FieldInfo:=Array(1, xlDMYFormat)
        ' Forza il formato visivo italiano
        .NumberFormat = "dd/mm/yyyy"
    End With

    ' Ordinamento
    With ws.Sort
        .SortFields.Clear
        .SortFields.Add Key:=ws.Range("D1:D" & lastRow), Order:=xlAscending
        .SortFields.Add Key:=ws.Range("E1:E" & lastRow), Order:=xlAscending
        .SetRange ws.Range("A1:S" & lastRow)
        .Header = xlYes
        .Apply
    End With
    
    Application.ScreenUpdating = True
End Sub

