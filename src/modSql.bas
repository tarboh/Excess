Attribute VB_Name = "modSql"
'==============================================================================
' Excess - SQL シート（好きな SQL を 1 文実行して結果を見る）
'==============================================================================
Option Explicit

Public Const SQL_TEXT_CELL As String = "B4"
Public Const SQL_STATUS_CELL As String = "B13"
Public Const SQL_RESULT_ROW As Long = 15
Private Const SQL_MAX_ROWS As Long = 100000

Public Sub Excess_RunSql()
    Dim cn As Object
    On Error GoTo EH
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    RunSqlCore cn, GetSheet(SH_SQL)
    CloseConn cn
    EndBusy
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Dim ws As Worksheet
    Set ws = GetSheet(SH_SQL)
    ws.Range(SQL_STATUS_CELL).Value = "エラー: " & ehMsg
    ws.Range(SQL_STATUS_CELL).Font.Color = RGB(192, 0, 0)
    WriteLog "エラー", ehMsg
    Notify "SQL の実行でエラーが起きました。" & vbCrLf & ehMsg, vbExclamation
End Sub

'------------------------------------------------------------------------------
' SQL の枠。1 セルには 32,767 字までしか入らないので、長い SQL は右の枠へ続ける
'   （B4 → L4 → V4 の順につなげて 1 つの SQL として読む。Access のクエリの上限 64,000 字より多く入る）
'------------------------------------------------------------------------------
Private Function SqlBoxes() As Variant
    SqlBoxes = Array("B4:J11", "L4:T11", "V4:AD11")
End Function

Public Sub FormatSqlBox(ByVal ws As Worksheet, ByVal i As Long)
    With ws.Range(SqlBoxes()(i))
        .Merge
        .WrapText = True
        .VerticalAlignment = xlTop
        .Interior.Color = CLR_INPUT
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(200, 200, 200)
        .Font.Name = "Consolas"
        .NumberFormat = "@"
    End With
    If i > 0 Then
        With ws.Range(SqlBoxes()(i)).Cells(1, 1).Offset(-1, 0)
            .Value = "SQL の続き（" & (i + 1) & "）"
            .Font.Size = 9
            .Font.Color = RGB(110, 110, 110)
        End With
    End If
End Sub

' SQL を枠に入れる（長ければ続きの枠を作って分けて入れる）
Public Sub PutSheetSql(ByVal ws As Worksheet, ByVal sql As String)
    Dim parts As Collection, boxes As Variant, i As Long
    boxes = SqlBoxes()
    Set parts = SplitForCells(sql)
    If parts.Count > UBound(boxes) + 1 Then
        Err.Raise vbObjectError + 3101, "Excess", "SQL が長すぎて SQL シートに入りません（" & Format$(Len(sql), "#,##0") & " 字）。"
    End If
    For i = 1 To UBound(boxes)
        With ws.Range(boxes(i))
            .UnMerge
            .Clear
            .Cells(1, 1).Offset(-1, 0).Clear
        End With
    Next
    For i = 1 To parts.Count
        If i > 1 Then FormatSqlBox ws, i - 1
        ws.Range(boxes(i - 1)).Cells(1, 1).Value = parts(i)
    Next
End Sub

' 枠の SQL をつないだもの（前後の空白・改行・最後の ; を除く）
Private Function SheetSql(ByVal ws As Worksheet) As String
    Dim sql As String, b As Variant
    For Each b In SqlBoxes()
        sql = sql & CStr(ws.Range(b).Cells(1, 1).Value)
    Next
    sql = Trim$(sql)
    Do While Right$(sql, 1) = ";" Or Right$(sql, 1) = vbLf Or Right$(sql, 1) = vbCr
        sql = Trim$(Left$(sql, Len(sql) - 1))
    Loop
    SheetSql = sql
End Function

'------------------------------------------------------------------------------
' B4 の SELECT 文を、DB のクエリとして保存する（Access のクエリとして残る）
'   デザインはないので、一覧から開くと DB の SQL をそのまま実行する
'------------------------------------------------------------------------------
Public Sub Excess_SaveSqlToDb()
    Dim qn As String
    If Denied(CanCreateTables(), "クエリの DB への保存") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    If Len(SheetSql(GetSheet(SH_SQL))) = 0 Then Notify "SQL を " & SQL_TEXT_CELL & " セルに書いてください。", vbExclamation: Exit Sub
    qn = AskName("DB に保存するクエリの名前を入れてください。" & vbCrLf & "（同じ名前のクエリが DB にあれば上書きします）")
    If Len(qn) > 0 Then SaveSqlToDbCore qn
End Sub

Public Function SaveSqlToDbCore(ByVal qn As String) As Boolean
    Dim cn As Object, ws As Worksheet, sql As String, p As String, rs As Object, v As Variant, exists As Boolean
    On Error GoTo EH
    If Denied(CanCreateTables(), "クエリの DB への保存") Then Exit Function
    If Not RequireDb() Then Exit Function
    Set ws = GetSheet(SH_SQL)
    sql = SheetSql(ws)
    If Len(sql) = 0 Then Notify "SQL を " & SQL_TEXT_CELL & " セルに書いてください。", vbExclamation: Exit Function
    If Not IsReadOnlySql(sql) Then
        Notify "DB のクエリとして保存できるのは SELECT 文だけです（SELECT ... INTO も不可）。", vbExclamation
        Exit Function
    End If
    p = NameProblem(qn)
    If Len(p) > 0 Then Notify "クエリ名: " & p, vbExclamation: Exit Function
    If Not FindQuerySheet(qn) Is Nothing Then
        Notify "ブックに同じ名前のクエリのシート（" & FindQuerySheet(qn).Name & "）があります。別の名前にしてください。", vbExclamation
        Exit Function
    End If
    BeginBusy
    Set cn = OpenConn()
    If TableExists(cn, qn) Then
        CloseConn cn
        EndBusy
        Notify "DB に同じ名前のテーブル「" & qn & "」があるので保存できません。", vbExclamation
        Exit Function
    End If
    ' 先に試しに実行して、通る SQL だけを保存する
    Set rs = CreateObject("ADODB.Recordset")
    On Error Resume Next
    rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText
    If Err.Number <> 0 Then
        p = Err.Description
        On Error GoTo 0
        CloseConn cn
        EndBusy
        ws.Range(SQL_STATUS_CELL).Value = "エラー: " & p
        ws.Range(SQL_STATUS_CELL).Font.Color = RGB(192, 0, 0)
        Notify "SQL を実行できなかったので、保存していません。" & vbCrLf & p, vbExclamation
        Exit Function
    End If
    rs.Close
    On Error GoTo EH
    For Each v In GetViewNames(cn)
        If StrComp(v, qn, vbTextCompare) = 0 Then exists = True: qn = v
    Next
    If exists Then
        EndBusy
        If Ask("DB にはもうクエリ「" & qn & "」があります。上書きしますか？", vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then CloseConn cn: Exit Function
        BeginBusy
    End If
    PutDbQuery cn, qn, sql
    DeleteQueryDesign cn, qn          ' 前にデザインごと保存していても、今の中身は SQL だけ
    WriteLog "クエリ保存", qn & "（SQL シート）: " & sql
    RefreshNavIfShown cn
    CloseConn cn
    EndBusy
    ws.Range(SQL_STATUS_CELL).Value = "クエリ「" & qn & "」として DB に保存しました（" & Format$(Now, "hh:nn:ss") & "）"
    ws.Range(SQL_STATUS_CELL).Font.Color = RGB(0, 97, 0)
    Notify "クエリ「" & qn & "」を DB に保存しました。一覧から開けます。Access で開くと、同じ名前のクエリとして使えます。"
    SaveSqlToDbCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "クエリを保存できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Private Sub RunSqlCore(ByVal cn As Object, ByVal ws As Worksheet)
    Dim sql As String, head As String, rs As Object, n As Long, nR As Long

    sql = SheetSql(ws)
    If Len(sql) = 0 Then Notify "SQL を " & SQL_TEXT_CELL & " セルに書いてください。", vbExclamation: Exit Sub

    If Not CanRunAnySql() Then
        If Not IsReadOnlySql(sql) Then
            Notify "この " & EditionName() & " では SELECT 文だけ実行できます（SELECT ... INTO も不可）。", vbExclamation
            Exit Sub
        End If
    End If

    ClearSqlResult ws
    ws.Range(SQL_STATUS_CELL).Font.Color = RGB(0, 97, 0)

    head = UCase$(Left$(LTrim$(Replace(Replace(sql, vbCr, " "), vbLf, " ")), 9))
    If Left$(head, 6) = "SELECT" Or Left$(head, 9) = "TRANSFORM" Or Left$(head, 1) = "(" Then
        Set rs = CreateObject("ADODB.Recordset")
        rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText
        WriteLog "SQL", sql
        If rs.State <> adStateOpen Then
            ws.Range(SQL_STATUS_CELL).Value = "実行しました（" & Format$(Now, "hh:nn:ss") & "）"
            RefreshNavIfShown cn
            Exit Sub
        End If
        nR = WriteRecordset(rs, ws, SQL_RESULT_ROW, SQL_MAX_ROWS)
        ws.Range(SQL_STATUS_CELL).Value = nR & " 件" & IIf(nR >= SQL_MAX_ROWS, "（" & SQL_MAX_ROWS & " 件で打ち切り）", "") & _
                                          "（" & Format$(Now, "hh:nn:ss") & "）"
        rs.Close
    Else
        ExecSql cn, sql, n
        ws.Range(SQL_STATUS_CELL).Value = "実行しました。対象 " & n & " 件（" & Format$(Now, "hh:nn:ss") & "）"
        RefreshNavIfShown cn
    End If
End Sub

Public Sub ClearSqlResult(ByVal ws As Worksheet)
    ws.Range(SQL_STATUS_CELL).Value = ""
    With ws.Range(ws.Cells(SQL_RESULT_ROW, 1), ws.Cells(ws.Rows.Count, ws.Columns.Count))
        .Clear
    End With
End Sub

Public Sub Excess_ClearSql()
    ClearSqlResult GetSheet(SH_SQL)
End Sub
