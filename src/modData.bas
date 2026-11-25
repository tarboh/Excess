Attribute VB_Name = "modData"
'==============================================================================
' Excess - データ入力シート（D_テーブル名）の作成・DB への投入・DB からの読込
'==============================================================================
Option Explicit

Public Const DATA_HINT_ROW As Long = 4
Public Const DATA_HEAD_ROW As Long = 5
Public Const DATA_FIRST_ROW As Long = 6
Public Const MODE_APPEND As String = "追加"
Public Const MODE_REPLACE As String = "全件入替"
Public Const MODE_UPSERT As String = "主キーで更新"
Private Const MAX_ERRORS As Long = 200

'==============================================================================
' 入力シートを作る
'==============================================================================
Public Function CreateDataSheetCore(ByVal cn As Object, ByVal tableName As String, ByVal overwrite As Boolean) As Worksheet
    Dim ws As Worksheet, nm As String, infos As Collection
    If Not TableExists(cn, tableName) Then Err.Raise vbObjectError + 2001, "Excess", "テーブル「" & tableName & "」が DB にありません。"
    nm = DataSheetName(tableName)
    Set ws = GetSheet(nm)
    If Not ws Is Nothing And Not overwrite Then
        If Ask("「" & nm & "」シートはもうあります。作り直しますか？" & vbCrLf & "（入力済みのデータは消えます。［いいえ］ならそのシートを開きます）", _
               vbYesNo Or vbDefaultButton2, vbNo) = vbNo Then
            ws.Activate
            Set CreateDataSheetCore = ws
            Exit Function
        End If
    End If
    If ws Is Nothing Then Set ws = EnsureSheet(nm)
    Set infos = GetColumnInfos(cn, tableName)
    BuildDataLayout ws, tableName, infos, MODE_APPEND
    WriteLog "入力シート作成", nm
    Set CreateDataSheetCore = ws
End Function

Public Sub BuildDataLayout(ByVal ws As Worksheet, ByVal tableName As String, ByVal infos As Collection, ByVal mode As String)
    Dim info As Variant, c As Long, hint As String, typ As String, body As Range

    On Error Resume Next
    ws.Cells.Validation.Delete
    ws.Cells.ClearComments
    On Error GoTo 0
    ws.Cells.Clear
    DeleteShapes ws
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(112, 173, 71)

    ws.Range("A1").Value = "テーブル"
    ws.Range("A1").Font.Color = RGB(128, 128, 128)
    ws.Range("B1").Value = tableName
    ws.Range("B1").Font.Bold = True
    ws.Range("B1").Font.Size = 14

    ws.Range("A3").Value = "投入モード"
    ws.Range("A3").Font.Color = RGB(128, 128, 128)
    With ws.Range("B3")
        .Value = mode
        .Interior.Color = CLR_INPUT
        .Font.Bold = True
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=MODE_APPEND & "," & MODE_REPLACE & "," & MODE_UPSERT
    End With
    ws.Range("C3").Value = "追加＝行を足す ／ 全件入替＝テーブルを空にしてから入れる ／ 主キーで更新＝同じ主キーの行は上書き（空欄の列は変えない）"
    ws.Range("C3").Font.Color = RGB(128, 128, 128)
    ws.Range("C3").Font.Size = 9

    c = 0
    For Each info In infos
        c = c + 1
        typ = TypeLabelFromInfo(info)
        hint = typ
        If typ = "テキスト" Then hint = hint & "(" & info("size") & ")"
        If typ = "10進数" Then hint = hint & "(" & info("precision") & "," & info("scale") & ")"
        If info("pk") Then hint = hint & " 主キー"
        If info("autoinc") Then
            hint = hint & " 空欄で自動"
        ElseIf Not info("nullable") And Not info("hasDefault") And typ <> "Yes/No" Then
            hint = hint & " 必須"
        End If
        If info("hasDefault") Then hint = hint & " 既定=" & info("default")
        ws.Cells(DATA_HINT_ROW, c).Value = "'" & hint
        ws.Cells(DATA_HEAD_ROW, c).Value = "'" & info("name")
        If Len(info("desc")) > 0 Then
            ws.Cells(DATA_HEAD_ROW, c).AddComment info("desc")
        End If

        Set body = ws.Range(ws.Cells(DATA_FIRST_ROW, c), ws.Cells(ws.Rows.Count, c))
        Select Case typ
            Case "テキスト", "長いテキスト", "GUID": body.NumberFormat = "@"
            Case "日付/時刻": body.NumberFormat = "yyyy/mm/dd hh:mm:ss"
            Case "通貨": body.NumberFormat = "#,##0.####"
            Case Else: body.NumberFormat = "General"
        End Select
        ws.Columns(c).ColumnWidth = Application.WorksheetFunction.Max(10, Application.WorksheetFunction.Min(40, LenB(StrConv(info("name"), vbFromUnicode)) + 4))
        If typ = "日付/時刻" Then ws.Columns(c).ColumnWidth = Application.WorksheetFunction.Max(ws.Columns(c).ColumnWidth, 19)
        If typ = "長いテキスト" Then ws.Columns(c).ColumnWidth = 40
    Next
    If c > 0 Then
        With ws.Range(ws.Cells(DATA_HINT_ROW, 1), ws.Cells(DATA_HINT_ROW, c))
            .Interior.Color = CLR_HINT
            .Font.Size = 8
            .Font.Color = RGB(89, 89, 89)
            .WrapText = True
        End With
        ws.Rows(DATA_HINT_ROW).RowHeight = 24
        With ws.Range(ws.Cells(DATA_HEAD_ROW, 1), ws.Cells(DATA_HEAD_ROW, c))
            .Interior.Color = CLR_HEADER
            .Font.Color = CLR_HEADER_FONT
            .Font.Bold = True
        End With
    End If
    ws.Columns(1).ColumnWidth = Application.WorksheetFunction.Max(ws.Columns(1).ColumnWidth, 12)

    ' ボタンは列幅を決めた後に置く
    ws.Rows(2).RowHeight = 26
    AddButton ws, "DBへ投入", "Excess_InsertActiveSheet", ws.Range("A2"), 90, 0
    AddButton ws, "DBから読込", "Excess_LoadActiveSheet", ws.Range("A2"), 90, 96
    AddButton ws, "列を更新", "Excess_RefreshColumnsActiveSheet", ws.Range("A2"), 90, 192
    AddButton ws, "入力をクリア", "Excess_ClearActiveSheet", ws.Range("A2"), 90, 288, CLR_BUTTON_DANGER
    AddButton ws, "メニューへ", "Excess_GoMenu", ws.Range("A2"), 80, 384, RGB(110, 110, 110)

    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Range("A" & DATA_FIRST_ROW).Select
    ActiveWindow.FreezePanes = True
    On Error GoTo 0
End Sub

'==============================================================================
' ボタン：DB へ投入
'==============================================================================
Public Sub Excess_InsertActiveSheet()
    Dim cn As Object, ws As Worksheet
    On Error GoTo EH
    Set ws = ActiveSheet
    If Not IsDataSheet(ws) Then Notify "入力シート（D_ で始まるシート）を開いてから押してください。", vbExclamation: Exit Sub
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    InsertCore cn, ws
    CloseConn cn
    EndBusy
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    WriteLog "エラー", ehMsg
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Private Sub InsertCore(ByVal cn As Object, ByVal ws As Worksheet)
    Dim t As String, mode As String, infos As Collection, byName As Object, info As Variant
    Dim lastCol As Long, lastRow As Long, c As Long, r As Long, h As String
    Dim colInfo() As Object, seen As Object, pkIdx As New Collection
    Dim vals As Variant, conv() As Variant, used() As Boolean, nRows As Long
    Dim errs As New Collection, emsg As String, firstErr As Range, rng As Range
    Dim cache As Object, inTrans As Boolean, curRow As Long
    Dim nIns As Long, nUpd As Long, nSame As Long, cnt As Long, msg As String, pkv As Variant

    t = CStr(ws.Range("B1").Value)
    mode = Trim$(CStr(ws.Range("B3").Value))
    If Len(mode) = 0 Then mode = MODE_APPEND
    If mode <> MODE_APPEND And mode <> MODE_REPLACE And mode <> MODE_UPSERT Then
        Notify "投入モード「" & mode & "」はわかりません。B3 で選び直してください。", vbExclamation: Exit Sub
    End If
    If Not TableExists(cn, t) Then Notify "テーブル「" & t & "」が DB にありません。", vbExclamation: Exit Sub

    Set infos = GetColumnInfos(cn, t)
    Set byName = NewDict()
    For Each info In infos
        Set byName(info("name")) = info
    Next

    ' 見出しと列を対応させる
    lastCol = ws.Cells(DATA_HEAD_ROW, ws.Columns.Count).End(xlToLeft).Column
    ReDim colInfo(1 To lastCol)
    Set seen = NewDict()
    For c = 1 To lastCol
        h = Trim$(CStr(ws.Cells(DATA_HEAD_ROW, c).Value))
        If Len(h) > 0 Then
            If Not byName.Exists(h) Then
                Notify "見出しの「" & h & "」はテーブル「" & t & "」にない列です。" & vbCrLf & "［列を更新］で見出しを DB に合わせてください。", vbExclamation
                Exit Sub
            End If
            If seen.Exists(h) Then Notify "見出しの「" & h & "」が 2 回出てきます。", vbExclamation: Exit Sub
            seen(h) = True
            Set colInfo(c) = byName(h)
            If colInfo(c)("pk") Then pkIdx.Add c
        End If
    Next

    If mode = MODE_UPSERT Then
        cnt = 0
        For Each info In infos
            If info("pk") Then cnt = cnt + 1
        Next
        If cnt = 0 Then Notify "このテーブルには主キーがないので「主キーで更新」は使えません。", vbExclamation: Exit Sub
        If pkIdx.Count <> cnt Then Notify "「主キーで更新」には主キーの列がすべて必要です。", vbExclamation: Exit Sub
    End If

    lastRow = LastDataRow(ws, lastCol)
    If lastRow < DATA_FIRST_ROW Then Notify "投入するデータがありません（" & DATA_FIRST_ROW & " 行目から入力します）。", vbExclamation: Exit Sub

    Set rng = ws.Range(ws.Cells(DATA_FIRST_ROW, 1), ws.Cells(lastRow, lastCol))
    rng.Interior.Pattern = xlNone
    vals = ReadValues(rng)
    nRows = lastRow - DATA_FIRST_ROW + 1
    ReDim conv(1 To nRows, 1 To lastCol)
    ReDim used(1 To nRows)

    ' 1) まずすべての値を確かめる（DB にはまだ触らない）
    For r = 1 To nRows
        For c = 1 To lastCol
            If Not colInfo(c) Is Nothing Then
                If Not IsBlankValue(vals(r, c)) Then used(r) = True
            End If
        Next
        If used(r) Then
            For c = 1 To lastCol
                If Not colInfo(c) Is Nothing Then
                    Set info = colInfo(c)
                    emsg = ""
                    If IsBlankValue(vals(r, c)) Then
                        conv(r, c) = Empty
                        If mode = MODE_UPSERT Then
                            If info("pk") Then emsg = "主キーが空です"
                        ElseIf Not info("nullable") And Not info("autoinc") And Not info("hasDefault") And info("adoType") <> adBoolean Then
                            emsg = "必須の列が空です"
                        End If
                    Else
                        conv(r, c) = ConvertValue(info, vals(r, c), emsg)
                    End If
                    If Len(emsg) > 0 Then
                        If errs.Count < MAX_ERRORS Then errs.Add ws.Cells(DATA_FIRST_ROW + r - 1, c).Address(False, False) & "（" & info("name") & "）: " & emsg
                        ws.Cells(DATA_FIRST_ROW + r - 1, c).Interior.Color = CLR_ERROR
                        If firstErr Is Nothing Then Set firstErr = ws.Cells(DATA_FIRST_ROW + r - 1, c)
                    End If
                End If
            Next
        End If
    Next
    If errs.Count > 0 Then
        EndBusy
        On Error Resume Next
        firstErr.Select
        On Error GoTo 0
        Notify "入力に問題があるので、DB には何も入れていません（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Sub
    End If

    ' 2) DB に入れる（1 つのトランザクション。失敗したら全部取り消す）
    Set cache = NewDict()
    On Error GoTo DbErr
    cn.BeginTrans
    inTrans = True
    If mode = MODE_REPLACE Then ExecSql cn, "DELETE FROM " & Q(t)
    For r = 1 To nRows
        If used(r) Then
            curRow = DATA_FIRST_ROW + r - 1
            If mode = MODE_UPSERT Then
                cnt = ExecCount(cn, cache, t, colInfo, conv, r, pkIdx)
                If cnt > 0 Then
                    If ExecUpdate(cn, cache, t, colInfo, conv, r, pkIdx) Then nUpd = nUpd + 1 Else nSame = nSame + 1
                Else
                    ExecInsert cn, cache, t, colInfo, conv, r, lastCol
                    nIns = nIns + 1
                End If
            Else
                ExecInsert cn, cache, t, colInfo, conv, r, lastCol
                nIns = nIns + 1
            End If
        End If
    Next
    cn.CommitTrans
    inTrans = False
    On Error GoTo 0

    msg = "「" & t & "」に投入しました（" & mode & "）。" & vbCrLf & "追加: " & nIns & " 件"
    If mode = MODE_UPSERT Then msg = msg & " ／ 更新: " & nUpd & " 件" & IIf(nSame > 0, " ／ 変更なし: " & nSame & " 件", "")
    WriteLog "データ投入", Replace(msg, vbCrLf, " ")
    EndBusy
    Notify msg
    Exit Sub

DbErr:
    emsg = Err.Description
    If inTrans Then
        On Error Resume Next
        cn.RollbackTrans
        On Error GoTo 0
    End If
    WriteLog "エラー", "データ投入 " & t & " 行 " & curRow & ": " & emsg
    EndBusy
    If curRow > 0 Then
        ws.Range(ws.Cells(curRow, 1), ws.Cells(curRow, lastCol)).Interior.Color = CLR_ERROR
        On Error Resume Next
        ws.Cells(curRow, 1).Select
        On Error GoTo 0
        Notify curRow & " 行目で DB がエラーを返したので、今回の投入はすべて取り消しました。" & vbCrLf & vbCrLf & emsg, vbExclamation
    Else
        Notify "DB がエラーを返したので、今回の投入はすべて取り消しました。" & vbCrLf & vbCrLf & emsg, vbExclamation
    End If
End Sub

'--- INSERT -------------------------------------------------------------------
Private Sub ExecInsert(ByVal cn As Object, ByVal cache As Object, ByVal t As String, colInfo() As Object, _
                       conv() As Variant, ByVal r As Long, ByVal lastCol As Long)
    Dim c As Long, key As String, cols As New Collection, cmd As Object, names As New Collection, marks As New Collection, i As Long
    For c = 1 To lastCol
        If Not colInfo(c) Is Nothing Then
            If Not IsEmpty(conv(r, c)) Then cols.Add c
        End If
    Next
    key = "I"
    For i = 1 To cols.Count
        key = key & "," & cols(i)
    Next
    If cache.Exists(key) Then
        Set cmd = cache(key)
    Else
        For i = 1 To cols.Count
            names.Add Q(colInfo(cols(i))("name"))
            marks.Add "?"
        Next
        If cols.Count = 0 Then
            Set cmd = NewCommand(cn, "INSERT INTO " & Q(t) & " DEFAULT VALUES")
        Else
            Set cmd = NewCommand(cn, "INSERT INTO " & Q(t) & " (" & JoinCollection(names, ", ") & ") VALUES (" & JoinCollection(marks, ", ") & ")")
        End If
        For i = 1 To cols.Count
            AddParam cmd, colInfo(cols(i))
        Next
        Set cache(key) = cmd
    End If
    For i = 1 To cols.Count
        SetParam cmd.Parameters(i - 1), colInfo(cols(i)), conv(r, cols(i))
    Next
    cmd.Execute , , adExecuteNoRecords
End Sub

'--- 主キーで探す -------------------------------------------------------------
Private Function ExecCount(ByVal cn As Object, ByVal cache As Object, ByVal t As String, colInfo() As Object, _
                           conv() As Variant, ByVal r As Long, ByVal pkIdx As Collection) As Long
    Dim cmd As Object, rs As Object, i As Long, conds As New Collection
    If cache.Exists("S") Then
        Set cmd = cache("S")
    Else
        For i = 1 To pkIdx.Count
            conds.Add Q(colInfo(pkIdx(i))("name")) & " = ?"
        Next
        Set cmd = NewCommand(cn, "SELECT COUNT(*) FROM " & Q(t) & " WHERE " & JoinCollection(conds, " AND "))
        For i = 1 To pkIdx.Count
            AddParam cmd, colInfo(pkIdx(i))
        Next
        Set cache("S") = cmd
    End If
    For i = 1 To pkIdx.Count
        SetParam cmd.Parameters(i - 1), colInfo(pkIdx(i)), conv(r, pkIdx(i))
    Next
    Set rs = cmd.Execute
    ExecCount = CLng(rs.Fields(0).Value)
    rs.Close
End Function

'--- UPDATE（空欄の列は変えない） ---------------------------------------------
Private Function ExecUpdate(ByVal cn As Object, ByVal cache As Object, ByVal t As String, colInfo() As Object, _
                            conv() As Variant, ByVal r As Long, ByVal pkIdx As Collection) As Boolean
    Dim c As Long, key As String, cols As New Collection, cmd As Object, sets As New Collection, conds As New Collection, i As Long, n As Long
    For c = LBound(colInfo) To UBound(colInfo)
        If Not colInfo(c) Is Nothing Then
            If Not colInfo(c)("pk") And Not IsEmpty(conv(r, c)) Then cols.Add c
        End If
    Next
    If cols.Count = 0 Then Exit Function
    key = "U"
    For i = 1 To cols.Count
        key = key & "," & cols(i)
    Next
    If cache.Exists(key) Then
        Set cmd = cache(key)
    Else
        For i = 1 To cols.Count
            sets.Add Q(colInfo(cols(i))("name")) & " = ?"
        Next
        For i = 1 To pkIdx.Count
            conds.Add Q(colInfo(pkIdx(i))("name")) & " = ?"
        Next
        Set cmd = NewCommand(cn, "UPDATE " & Q(t) & " SET " & JoinCollection(sets, ", ") & " WHERE " & JoinCollection(conds, " AND "))
        For i = 1 To cols.Count
            AddParam cmd, colInfo(cols(i))
        Next
        For i = 1 To pkIdx.Count
            AddParam cmd, colInfo(pkIdx(i))
        Next
        Set cache(key) = cmd
    End If
    n = 0
    For i = 1 To cols.Count
        SetParam cmd.Parameters(n), colInfo(cols(i)), conv(r, cols(i)): n = n + 1
    Next
    For i = 1 To pkIdx.Count
        SetParam cmd.Parameters(n), colInfo(pkIdx(i)), conv(r, pkIdx(i)): n = n + 1
    Next
    cmd.Execute , , adExecuteNoRecords
    ExecUpdate = True
End Function

Public Function NewCommand(ByVal cn As Object, ByVal sql As String) As Object
    Dim cmd As Object
    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandText = sql
    cmd.CommandType = adCmdText
    Set NewCommand = cmd
End Function

Public Sub AddParam(ByVal cmd As Object, ByVal info As Object)
    Dim p As Object
    Set p = cmd.CreateParameter("p" & cmd.Parameters.Count, ParamType(info), adParamInput)
    Select Case ParamType(info)
        Case adVarWChar
            p.Size = IIf(info("size") > 0, info("size"), 255)
        Case adLongVarWChar
            p.Size = 1073741823   ' 途中でサイズを変えると ACE がエラーにするので最初から最大にする
        Case adNumeric
            p.Precision = IIf(info("precision") > 0, info("precision"), 18)
            p.NumericScale = info("scale")
        Case adGUID
            p.Size = 38
    End Select
    cmd.Parameters.Append p
End Sub

Public Sub SetParam(ByVal p As Object, ByVal info As Object, ByVal v As Variant)
    ' 一度実行すると ADO が長いテキストのパラメータを普通のテキスト（255 文字）に
    ' 書き換えてしまうので、毎回型とサイズを付け直す
    If ParamType(info) = adLongVarWChar Then
        p.Type = adLongVarWChar
        p.Size = 1073741823
    End If
    p.Value = v
End Sub

Public Function ParamType(ByVal info As Object) As Long
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar
            If info("isLong") Then ParamType = adLongVarWChar Else ParamType = adVarWChar
        Case Else
            ParamType = info("adoType")
    End Select
End Function

'==============================================================================
' セルの値を列の型に合わせる。だめなら emsg に理由を入れる
'==============================================================================
Public Function ConvertValue(ByVal info As Object, ByVal v As Variant, ByRef emsg As String) As Variant
    Dim s As String, d As Double
    If IsError(v) Then emsg = "セルがエラー値です": Exit Function
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar
            If VarType(v) = vbDate Then s = Format$(v, "yyyy/mm/dd hh:nn:ss") Else s = CStr(v)
            If Not info("isLong") And info("size") > 0 And Len(s) > info("size") Then
                emsg = "文字数 " & Len(s) & " が上限 " & info("size") & " を超えています"
            End If
            ConvertValue = s
        Case adSmallInt, adInteger, adUnsignedTinyInt
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "整数を入れてください": Exit Function
            d = CDbl(v)
            If d <> Int(d) Then emsg = "整数を入れてください": Exit Function
            Select Case info("adoType")
                Case adSmallInt
                    If d < -32768# Or d > 32767# Then emsg = "-32768～32767 の範囲で入れてください": Exit Function
                    ConvertValue = CInt(d)
                Case adUnsignedTinyInt
                    If d < 0 Or d > 255 Then emsg = "0～255 の範囲で入れてください": Exit Function
                    ConvertValue = CByte(d)
                Case Else
                    If d < -2147483648# Or d > 2147483647# Then emsg = "長整数の範囲を超えています": Exit Function
                    ConvertValue = CLng(d)
            End Select
        Case adDouble, adSingle
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "数値を入れてください": Exit Function
            If info("adoType") = adSingle Then ConvertValue = CSng(v) Else ConvertValue = CDbl(v)
        Case adCurrency
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "数値を入れてください": Exit Function
            ConvertValue = CCur(v)
        Case adNumeric
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "数値を入れてください": Exit Function
            ConvertValue = CDec(v)
        Case adDate
            If VarType(v) = vbDate Then
                ConvertValue = v
            ElseIf IsDate(v) Then
                ConvertValue = CDate(v)
            ElseIf IsNumeric(v) And VarType(v) <> vbString Then
                ConvertValue = CDate(CDbl(v))
            Else
                emsg = "日付として読めません"
            End If
        Case adBoolean
            If VarType(v) = vbBoolean Then
                ConvertValue = v
            Else
                Select Case LCase$(Trim$(CStr(v)))
                    Case "○", "〇", "true", "yes", "y", "はい", "1", "-1", "on": ConvertValue = True
                    Case "×", "false", "no", "n", "いいえ", "0", "off": ConvertValue = False
                    Case Else: emsg = "○／×、TRUE／FALSE、1／0 のどれかで入れてください"
                End Select
            End If
        Case adGUID
            s = Trim$(CStr(v))
            If Left$(s, 1) <> "{" Then s = "{" & s & "}"
            If Not (s Like "{????????-????-????-????-????????????}") Then
                emsg = "GUID の形ではありません"
            Else
                ConvertValue = UCase$(s)
            End If
        Case Else
            emsg = "この型（" & info("adoType") & "）の列には入れられません"
    End Select
End Function

'==============================================================================
' ボタン：DB から読込
'==============================================================================
Public Sub Excess_LoadActiveSheet()
    Dim cn As Object, ws As Worksheet
    On Error GoTo EH
    Set ws = ActiveSheet
    If Not IsDataSheet(ws) Then Notify "入力シート（D_ で始まるシート）を開いてから押してください。", vbExclamation: Exit Sub
    If Not RequireDb() Then Exit Sub
    If LastDataRow(ws, LastHeadCol(ws)) >= DATA_FIRST_ROW Then
        If Ask("シートの今のデータを消して、DB の内容を読み込みます。よろしいですか？", vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then Exit Sub
    End If
    BeginBusy
    Set cn = OpenConn()
    LoadCore cn, ws
    CloseConn cn
    EndBusy
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    WriteLog "エラー", ehMsg
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Public Sub LoadCore(ByVal cn As Object, ByVal ws As Worksheet)
    Dim t As String, mode As String, infos As Collection, info As Variant, names As New Collection, pks As New Collection
    Dim sql As String, rs As Object, data As Variant, out() As Variant, nR As Long, nC As Long, i As Long, j As Long
    Dim v As Variant, cut As Long, k As Long, isText() As Boolean

    t = CStr(ws.Range("B1").Value)
    mode = CStr(ws.Range("B3").Value)
    If Not TableExists(cn, t) Then Notify "テーブル「" & t & "」が DB にありません。", vbExclamation: Exit Sub
    Set infos = GetColumnInfos(cn, t)
    BuildDataLayout ws, t, infos, IIf(Len(mode) > 0, mode, MODE_APPEND)

    nC = infos.Count
    ReDim isText(1 To nC)
    k = 0
    For Each info In infos
        k = k + 1
        names.Add Q(info("name"))
        If info("pk") Then pks.Add Q(info("name"))
        isText(k) = (info("adoType") = adWChar Or info("adoType") = adVarWChar Or info("adoType") = adLongVarWChar Or info("adoType") = adGUID)
    Next
    sql = "SELECT " & JoinCollection(names, ", ") & " FROM " & Q(t)
    If pks.Count > 0 Then sql = sql & " ORDER BY " & JoinCollection(pks, ", ")

    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText
    If rs.EOF Then
        rs.Close
        Notify "「" & t & "」にはまだデータがありません。"
        Exit Sub
    End If
    data = rs.GetRows()
    rs.Close

    nR = UBound(data, 2) + 1
    ReDim out(1 To nR, 1 To nC)
    For i = 1 To nR
        For j = 1 To nC
            v = data(j - 1, i - 1)
            If IsNull(v) Then
                out(i, j) = Empty
            ElseIf isText(j) Then
                If Len(v) > 32767 Then v = Left$(v, 32767): cut = cut + 1
                out(i, j) = CStr(v)
            ElseIf VarType(v) = vbDecimal Then
                out(i, j) = CDbl(v)
            Else
                out(i, j) = v
            End If
        Next
    Next
    ws.Cells(DATA_FIRST_ROW, 1).Resize(nR, nC).Value = out
    WriteLog "データ読込", t & " " & nR & " 件"
    Notify "「" & t & "」から " & nR & " 件読み込みました。" & IIf(cut > 0, vbCrLf & "（32767 文字を超えるため途中で切った値が " & cut & " 個あります）", "")
End Sub

'==============================================================================
' ボタン：列を更新（DB の列に合わせて見出しを作り直し、同じ名前の列のデータは残す）
'==============================================================================
Public Sub Excess_RefreshColumnsActiveSheet()
    Dim cn As Object, ws As Worksheet, t As String, mode As String, infos As Collection
    Dim lastCol As Long, lastRow As Long, saved As Object, c As Long, h As String, info As Variant, k As Long
    On Error GoTo EH
    Set ws = ActiveSheet
    If Not IsDataSheet(ws) Then Notify "入力シート（D_ で始まるシート）を開いてから押してください。", vbExclamation: Exit Sub
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    t = CStr(ws.Range("B1").Value)
    mode = CStr(ws.Range("B3").Value)
    If Not TableExists(cn, t) Then Err.Raise vbObjectError + 2002, "Excess", "テーブル「" & t & "」が DB にありません。"
    Set infos = GetColumnInfos(cn, t)

    lastCol = LastHeadCol(ws)
    lastRow = LastDataRow(ws, lastCol)
    Set saved = NewDict()
    If lastRow >= DATA_FIRST_ROW Then
        For c = 1 To lastCol
            h = Trim$(CStr(ws.Cells(DATA_HEAD_ROW, c).Value))
            If Len(h) > 0 Then saved(h) = ReadValues(ws.Range(ws.Cells(DATA_FIRST_ROW, c), ws.Cells(lastRow, c)))
        Next
    End If
    BuildDataLayout ws, t, infos, IIf(Len(mode) > 0, mode, MODE_APPEND)
    k = 0
    For Each info In infos
        k = k + 1
        If saved.Exists(info("name")) Then
            ws.Cells(DATA_FIRST_ROW, k).Resize(lastRow - DATA_FIRST_ROW + 1, 1).Value = saved(info("name"))
        End If
    Next
    CloseConn cn
    EndBusy
    Notify "見出しを DB の列に合わせました。"
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

'==============================================================================
' ボタン：入力をクリア
'==============================================================================
Public Sub Excess_ClearActiveSheet()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If Not IsDataSheet(ws) Then Notify "入力シート（D_ で始まるシート）を開いてから押してください。", vbExclamation: Exit Sub
    If Ask("このシートの入力データ（" & DATA_FIRST_ROW & " 行目から下）を消します。DB は変わりません。よろしいですか？", _
           vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then Exit Sub
    With ws.Range(ws.Cells(DATA_FIRST_ROW, 1), ws.Cells(ws.Rows.Count, ws.Columns.Count))
        .ClearContents
        .Interior.Pattern = xlNone
    End With
End Sub

Public Sub Excess_GoMenu()
    GetSheet(SH_MENU).Activate
End Sub

'------------------------------------------------------------------------------
Public Function LastHeadCol(ByVal ws As Worksheet) As Long
    LastHeadCol = ws.Cells(DATA_HEAD_ROW, ws.Columns.Count).End(xlToLeft).Column
End Function

Public Function LastDataRow(ByVal ws As Worksheet, ByVal lastCol As Long) As Long
    Dim f As Range
    Set f = ws.Range(ws.Cells(DATA_FIRST_ROW, 1), ws.Cells(ws.Rows.Count, lastCol)).Find( _
            What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then LastDataRow = DATA_FIRST_ROW - 1 Else LastDataRow = f.Row
End Function

' 1 セルでも必ず 2 次元配列で返す
Public Function ReadValues(ByVal rng As Range) As Variant
    Dim a() As Variant
    If rng.Cells.Count = 1 Then
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = rng.Value
        ReadValues = a
    Else
        ReadValues = rng.Value
    End If
End Function
