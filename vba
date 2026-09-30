Sub SplitAndCreateHyperlinkIndex()
    Dim wsSource As Worksheet
    Dim wsIndex As Worksheet
    Dim wsNew As Worksheet
    Dim rngData As Range
    Dim dict As Object
    Dim lastRow As Long, lastCol As Long
    Dim i As Long, rowNum As Long
    Dim hostName As String
    Dim safeName As String
    Dim ColNum As Integer
    
    ' 호스트명이 있는 열 번호 지정 (예: A열=1, B열=2, C열=3 ...)
    ColNum = 3 
    
    Set wsSource = ActiveSheet
    
    ' 에러 방지를 위해 기존에 '목차' 시트가 있다면 삭제하고 새로 생성
    On Error Resume Next
    Application.DisplayAlerts = False
    Worksheets("목차").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsIndex = Worksheets.Add(Before:=wsSource)
    wsIndex.Name = "목차"
    wsIndex.Range("A1").Value = "호스트명 목차"
    wsIndex.Range("A1").Font.Bold = True
    wsIndex.Range("A1").Font.Size = 14
    wsIndex.Range("A3").Value = "호스트 명"
    wsIndex.Range("B3").Value = "바로가기"
    wsIndex.Range("A3:B3").Font.Bold = True
    
    lastRow = wsSource.Cells(wsSource.Rows.Count, ColNum).End(xlUp).Row
    lastCol = wsSource.Cells(1, wsSource.Columns.Count).End(xlToLeft).Column
    Set rngData = wsSource.Range(wsSource.Cells(1, 1), wsSource.Cells(lastRow, lastCol))
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' 중복 없는 호스트명 수집
    For i = 2 To lastRow
        hostName = wsSource.Cells(i, ColNum).Value
        If Not dict.exists(hostName) And hostName <> "" Then
            dict.Add hostName, True
        End If
    Next i
    
    ' 호스트별 시트 생성 및 목차 링크 연결
    Application.ScreenUpdating = False
    rowNum = 4 ' 목차 시작 행
    
    For Each hostName In dict.keys
        ' 엑셀 시트 이름 규칙에 맞게 특수문자 치환 (최대 31자)
        safeName = Left(Replace(Replace(Replace(hostName, "|", "_"), "/", "_"), "\", "_"), 31)
        
        Set wsNew = Worksheets.Add(After:=Worksheets(Worksheets.Count))
        wsNew.Name = safeName
        
        ' 데이터 필터링 및 복사
        rngData.AutoFilter Field:=ColNum, Criteria1:=hostName
        rngData.SpecialCells(xlCellTypeVisible).Copy wsNew.Range("A1")
        wsSource.AutoFilterMode = False
        
        ' 목차 시트에 항목 추가 및 하이퍼링크 생성
        wsIndex.Cells(rowNum, 1).Value = hostName
        wsIndex.Hyperlinks.Add Anchor:=wsIndex.Cells(rowNum, 2), _
            Address:="", _
            SubAddress:="'" & safeName & "'!A1", _
            TextToDisplay:="[시트 이동]"
            
        rowNum = rowNum + 1
    Next hostName
    
    wsIndex.Columns("A:B").AutoFit
    Application.ScreenUpdating = True
    
    MsgBox "호스트별 시트 분리 및 목차 생성이 완료되었습니다!", vbInformation
End Sub
