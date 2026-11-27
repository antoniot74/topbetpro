Attribute VB_Name = "Module4"
 Sub AddFilter_TOP()
    Dim ws As Worksheet
    Set ws = ActiveSheet  ' Use the active sheet

    ' Check if AutoFilter is already applied
    ' Apply filter to the header row (assumed to be row 1)
    If ws.AutoFilterMode = False Then ws.Range("A1:U1").AutoFilter
   ActiveSheet.Range("$A$1:$U$10000").AutoFilter Field:=1, Criteria1:=Array( _
        "ENGLAND: Premier League", "ENGLAND: Championship", _
        "ENGLAND: League One", "ENGLAND: League Two", "ENGLAND: National League", _
        "ENGLAND: National League North", "ENGLAND: National League South", _
        "FRANCE: Ligue 1", "FRANCE: Ligue 2", "FRANCE: Ligue 3", _
        "GERMANY: Bundesliga", "GERMANY: 2. Bundesliga", "GERMANY: 3. Liga", _
        "ITALY: Serie A", "ITALY: Serie B", "ITALY: Serie C - Group A", _
        "ITALY: Serie C - Group B", "ITALY: Serie C - Group C", _
        "NETHERLANDS: Eredivisie", "NETHERLANDS: Eerste Divisie", "NETHERLANDS: Tweede Divisie", _
        "PORTUGAL: Liga Portugal", "PORTUGAL: Liga Portugal 2", "SPAIN: LaLiga", "SPAIN: LaLiga2"), Operator:=xlFilterValues
End Sub
 
Sub AddFilter_Completo()
    Dim ws As Worksheet
    Set ws = ActiveSheet  ' Use the active sheet

    ' Check if AutoFilter is already applied
    ' Apply filter to the header row (assumed to be row 1)
    If ws.AutoFilterMode = False Then ws.Range("A1:U1").AutoFilter
'
'
'    Else
'        MsgBox "Filter is already applied!", vbInformation, "Info"
'    End If
   ActiveSheet.Range("$A$1:$U$10000").AutoFilter Field:=1, Criteria1:=Array( _
        "AUSTRIA: 2. Liga", "AUSTRIA: Bundesliga", "BELGIUM: Challenger Pro League", _
        "BELGIUM: Jupiler Pro League", "CROATIA: HNL", "CROATIA: Prva NL", _
        "CYPRUS: Cyprus League", "CZECH REPUBLIC: Chance Liga", "DENMARK: 1st Division", _
        "DENMARK: Superliga", "EGYPT: Premier League", "ENGLAND: Championship", _
        "ENGLAND: League One", "ENGLAND: League Two", "ENGLAND: National League", _
        "ENGLAND: National League North", "ENGLAND: National League South", _
        "ENGLAND: Premier League", "FRANCE: Ligue 1", "FRANCE: Ligue 2", _
        "FRANCE: Ligue 3", "GERMANY: 2. Bundesliga", "GERMANY: 3. Liga", _
        "GERMANY: Bundesliga", "GREECE: Super League", "ISRAEL: Leumit League", _
        "ISRAEL: Ligat ha'Al", "ITALY: Serie A", "ITALY: Serie B", _
        "ITALY: Serie C - Group A", "ITALY: Serie C - Group B", _
        "ITALY: Serie C - Group C", "MOROCCO: Botola 2", "MOROCCO: Botola Pro", _
        "NETHERLANDS: Eerste Divisie", "NETHERLANDS: Eredivisie", _
        "NETHERLANDS: Tweede Divisie", "POLAND: Division 1", "POLAND: Division 2", "POLAND: Ekstraklasa", _
        "PORTUGAL: Liga Portugal", "PORTUGAL: Liga Portugal 2", "ROMANIA: Liga 2", _
        "ROMANIA: Superliga", "SCOTLAND: Championship", "SCOTLAND: League One", _
        "SCOTLAND: League Two", "SCOTLAND: Premiership", "SERBIA: Prva Liga", _
        "SERBIA: Super Liga", "SOUTH AFRICA: Motsepe Foundation Championship", _
        "SOUTH AFRICA: Premiership", "SPAIN: LaLiga", "SPAIN: LaLiga2", _
        "SWITZERLAND: Challenge League", "SWITZERLAND: Super League", "TURKEY: 1. Lig", _
        "TURKEY: Super Lig"), Operator:=xlFilterValues
End Sub
 
 
Sub ClearFilter()
    Dim ws As Worksheet
    Set ws = ActiveSheet  ' Use the active sheet

    ' Check if AutoFilter is active
    If ws.AutoFilterMode Then
        ws.AutoFilterMode = False ' Remove all filters
    Else
        MsgBox "No filter is applied!", vbInformation, "Info"
    End If
End Sub
 
