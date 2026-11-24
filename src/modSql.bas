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
    EndBusy
    CloseConn cn
    Dim ws As Worksheet
    Set ws = GetSheet(SH_SQL)
    ws.Range(SQL_STATUS_CELL).Value = "エラー: " & Err.Description
    ws.Range(SQL_STATUS_CELL).Font.Color = RGB(192, 0, 0)
    WriteLog "エラー", Err.Description
    Notify "SQL の実行でエラーが起きました。" & vbCrLf & Err.Description, vbExclamation
End Sub

Private Sub RunSqlCore(ByVal cn As Object, ByVal ws As Worksheet)
    Dim sql As String, head As String, rs As Object, n As Long, data As Variant, out() As Variant
    Dim nR As Long, nC As Long, i As Long, j As Long, v As Variant, f As Long

    sql = Trim$(CStr(ws.Range(SQL_TEXT_CELL).Value))
    Do While Right$(sql, 1) = ";" Or Right$(sql, 1) = vbLf Or Right$(sql, 1) = vbCr
        sql = Trim$(Left$(sql, Len(sql) - 1))
    Loop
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
            RefreshTableListCore cn
            Exit Sub
        End If
        nC = rs.Fields.Count
        For f = 0 To nC - 1
            With ws.Cells(SQL_RESULT_ROW, f + 1)
                .Value = "'" & rs.Fields(f).Name
                .Interior.Color = CLR_HEADER
                .Font.Color = CLR_HEADER_FONT
                .Font.Bold = True
            End With
        Next
        If Not rs.EOF Then
            data = rs.GetRows(SQL_MAX_ROWS)
            nR = UBound(data, 2) + 1
            ReDim out(1 To nR, 1 To nC)
            For i = 1 To nR
                For j = 1 To nC
                    v = data(j - 1, i - 1)
                    If IsNull(v) Then
                        out(i, j) = Empty
                    ElseIf VarType(v) = vbString Then
                        If Len(v) > 32767 Then v = Left$(v, 32767)
                        out(i, j) = "'" & v
                    ElseIf VarType(v) = vbDecimal Then
                        out(i, j) = CDbl(v)
                    ElseIf IsArray(v) Then
                        out(i, j) = "(バイナリ)"
                    Else
                        out(i, j) = v
                    End If
                Next
            Next
            ws.Cells(SQL_RESULT_ROW + 1, 1).Resize(nR, nC).Value = out
        End If
        ws.Range(SQL_STATUS_CELL).Value = nR & " 件" & IIf(nR >= SQL_MAX_ROWS, "（" & SQL_MAX_ROWS & " 件で打ち切り）", "") & _
                                          "（" & Format$(Now, "hh:nn:ss") & "）"
        rs.Close
    Else
        ExecSql cn, sql, n
        ws.Range(SQL_STATUS_CELL).Value = "実行しました。対象 " & n & " 件（" & Format$(Now, "hh:nn:ss") & "）"
        RefreshTableListCore cn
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
