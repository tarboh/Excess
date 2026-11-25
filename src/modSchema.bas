Attribute VB_Name = "modSchema"
'==============================================================================
' Excess - テーブル定義シート → CREATE TABLE、DB → テーブル定義シート
'==============================================================================
Option Explicit

' テーブル定義シートの位置
Public Const DEF_HEAD_ROW As Long = 5
Public Const DEF_FIRST_ROW As Long = 6
Public Const DC_TABLE As Long = 1
Public Const DC_COL As Long = 2
Public Const DC_TYPE As Long = 3
Public Const DC_SIZE As Long = 4
Public Const DC_SCALE As Long = 5
Public Const DC_PK As Long = 6
Public Const DC_REQ As Long = 7
Public Const DC_UNIQUE As Long = 8
Public Const DC_INDEX As Long = 9
Public Const DC_DEFAULT As Long = 10
Public Const DC_REF As Long = 11
Public Const DC_DESC As Long = 12
Public Const DC_LAST As Long = 12

Public Const TYPE_LIST As String = "テキスト,長いテキスト,長整数,整数,バイト,倍精度,単精度,通貨,10進数,日付/時刻,Yes/No,オートナンバー,GUID"

'==============================================================================
' ボタン：テーブルを作成
'==============================================================================
Public Sub Excess_CreateTables()
    Dim cn As Object
    On Error GoTo EH
    If Denied(CanCreateTables(), "テーブルの作成") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    CreateTablesCore cn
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

Public Sub CreateTablesCore(ByVal cn As Object)
    Dim ws As Worksheet, defs As Object, errs As New Collection
    Dim existing As New Collection, t As Variant, ans As VbMsgBoxResult
    Dim toCreate As New Collection, created As New Collection, skipped As New Collection
    Dim failed As New Collection, warnings As New Collection, dropped As Collection
    Dim s As Variant, sql As String, tbl As Object, msg As String

    Set ws = GetSheet(SH_DEF)
    Set defs = ReadDefinitions(ws, errs)
    If errs.Count > 0 Then
        Notify "テーブル定義に問題があります（赤い行）。直してからもう一度押してください。" & vbCrLf & vbCrLf & _
               JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Sub
    End If
    If defs.Count = 0 Then
        Notify "テーブル定義シートに定義がありません。", vbExclamation
        Exit Sub
    End If

    For Each t In defs.Keys
        If TableExists(cn, t) Then existing.Add t
    Next

    If existing.Count > 0 And Not CanDropTables() Then
        ' 削除が使えない版：今あるテーブルはそのまま
        If Ask("次のテーブルはもう DB にあります。" & vbCrLf & JoinCollection(existing, "、", 15) & vbCrLf & vbCrLf & _
               "今あるテーブルはそのままにして、ないものだけ作ります。よろしいですか？", _
               vbOKCancel, vbOK) <> vbOK Then Exit Sub
    ElseIf existing.Count > 0 Then
        ans = Ask("次のテーブルはもう DB にあります。" & vbCrLf & JoinCollection(existing, "、", 15) & vbCrLf & vbCrLf & _
                  "［はい］削除して作り直す（中のデータは消えます）" & vbCrLf & _
                  "［いいえ］今あるテーブルはそのままにして、ないものだけ作る" & vbCrLf & _
                  "［キャンセル］やめる", vbYesNoCancel Or vbDefaultButton2, vbNo)
        If ans = vbCancel Then Exit Sub
        If ans = vbYes Then
            Set dropped = DropForeignKeysAround(cn, existing)
            For Each s In dropped
                warnings.Add "リレーションを削除しました: " & s
            Next
            For Each t In existing
                ExecSql cn, "DROP TABLE " & Q(t)
            Next
        End If
    End If

    For Each t In defs.Keys
        If TableExists(cn, t) Then
            skipped.Add t
        Else
            toCreate.Add t
        End If
    Next

    ' テーブルとインデックス
    For Each t In toCreate
        Set tbl = defs(t)
        On Error Resume Next
        ExecSql cn, BuildCreateSql(tbl)
        If Err.Number <> 0 Then
            failed.Add t & ": " & Err.Description
            WriteLog "エラー", t & ": " & Err.Description
            Err.Clear
            On Error GoTo 0
        Else
            On Error GoTo 0
            created.Add t
            For Each s In BuildIndexSqls(tbl)
                On Error Resume Next
                ExecSql cn, s
                If Err.Number <> 0 Then warnings.Add "インデックスを作れませんでした（" & t & "）: " & Err.Description
                Err.Clear
                On Error GoTo 0
            Next
        End If
    Next

    ' リレーション（外部キー）は全部のテーブルができてから
    For Each t In created
        For Each s In BuildFkSqls(defs(t))
            On Error Resume Next
            ExecSql cn, s
            If Err.Number <> 0 Then warnings.Add "リレーションを作れませんでした（" & t & "）: " & Err.Description
            Err.Clear
            On Error GoTo 0
        Next
    Next

    ' 説明（フィールドの Description）
    For Each t In created
        ApplyDescriptions cn, defs(t), warnings
    Next

    RefreshTableListCore cn

    msg = "作成: " & created.Count & " テーブル"
    If created.Count > 0 Then msg = msg & "（" & JoinCollection(created, "、", 15) & "）"
    If skipped.Count > 0 Then msg = msg & vbCrLf & "そのまま: " & JoinCollection(skipped, "、", 15)
    If failed.Count > 0 Then msg = msg & vbCrLf & vbCrLf & "失敗:" & vbCrLf & JoinCollection(failed, vbCrLf, 10)
    If warnings.Count > 0 Then msg = msg & vbCrLf & vbCrLf & "注意:" & vbCrLf & JoinCollection(warnings, vbCrLf, 10)
    WriteLog "テーブル作成", Replace(msg, vbCrLf, " / ")

    If failed.Count > 0 Then
        Notify msg, vbExclamation
    ElseIf created.Count > 0 Then
        If Ask(msg & vbCrLf & vbCrLf & "作ったテーブルの入力シートを作りますか？", vbYesNo, vbNo) = vbYes Then
            For Each t In created
                CreateDataSheetCore cn, CStr(t), False
            Next
            GetSheet(SH_DEF).Activate
        End If
    Else
        Notify msg
    End If
End Sub

'==============================================================================
' ボタン：DDL をプレビュー
'==============================================================================
Public Sub Excess_PreviewDdl()
    Dim ws As Worksheet, defs As Object, errs As New Collection, out As Worksheet
    Dim t As Variant, s As Variant, r As Long
    On Error GoTo EH
    Set ws = GetSheet(SH_DEF)
    Set defs = ReadDefinitions(ws, errs)
    If errs.Count > 0 Then
        Notify "テーブル定義に問題があります（赤い行）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Sub
    End If
    Application.ScreenUpdating = False
    Set out = EnsureSheet(SH_DDL)
    out.Cells.Clear
    out.Range("A1").Value = "テーブル定義シートから作られる SQL（実行はしていません）"
    out.Range("A1").Font.Bold = True
    r = 3
    For Each t In defs.Keys
        out.Cells(r, 1).Value = "'" & BuildCreateSql(defs(t)) & ";": r = r + 1
        For Each s In BuildIndexSqls(defs(t))
            out.Cells(r, 1).Value = "'" & s & ";": r = r + 1
        Next
    Next
    For Each t In defs.Keys
        For Each s In BuildFkSqls(defs(t))
            out.Cells(r, 1).Value = "'" & s & ";": r = r + 1
        Next
    Next
    out.Columns(1).ColumnWidth = 160
    out.Columns(1).WrapText = True
    out.Columns(1).Font.Name = "Consolas"
    out.Activate
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Application.ScreenUpdating = True
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

'==============================================================================
' ボタン：DB から定義を読み込む
'==============================================================================
Public Sub Excess_LoadDefinitions()
    Dim cn As Object
    On Error GoTo EH
    If Not RequireDb() Then Exit Sub
    If DefRowCount(GetSheet(SH_DEF)) > 0 Then
        If Ask("テーブル定義シートの今の内容を消して、DB の定義で置き換えます。よろしいですか？", _
               vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then Exit Sub
    End If
    BeginBusy
    Set cn = OpenConn()
    LoadDefinitionsCore cn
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

Private Sub LoadDefinitionsCore(ByVal cn As Object)
    Dim ws As Worksheet, t As Variant, infos As Collection, info As Variant, r As Long, first As Boolean
    Dim idx As Object, fkMap As Object, fkNames As Object, fk As Variant, rs As Object
    Dim key As String, idxCols As Object, idxUnique As Object, idxName As Variant, nTables As Long, typ As String

    Set ws = GetSheet(SH_DEF)
    ClearDefinitions ws

    ' 外部キー
    Set fkMap = NewDict(): Set fkNames = NewDict()
    For Each fk In GetForeignKeys(cn)
        fkMap(fk("fkTable") & "|" & fk("fkCol")) = fk("pkTable") & "." & fk("pkCol")
        fkNames(fk("fkTable") & "|" & fk("name")) = True
    Next

    r = DEF_FIRST_ROW
    For Each t In GetTableNames(cn)
        nTables = nTables + 1
        ' 1 列だけのインデックスを調べる（主キーとリレーション用のものは除く）
        Set idxCols = NewDict(): Set idxUnique = NewDict()
        Set rs = cn.OpenSchema(adSchemaIndexes, Array(Empty, Empty, Empty, Empty, t))
        Do Until rs.EOF
            If Not CBool(rs.Fields("PRIMARY_KEY").Value) And Not fkNames.Exists(t & "|" & rs.Fields("INDEX_NAME").Value) Then
                key = CStr(rs.Fields("INDEX_NAME").Value)
                If idxCols.Exists(key) Then
                    idxCols(key) = ""   ' 複数列のインデックスは表せないので外す
                Else
                    idxCols(key) = CStr(rs.Fields("COLUMN_NAME").Value)
                    idxUnique(key) = CBool(rs.Fields("UNIQUE").Value)
                End If
            End If
            rs.MoveNext
        Loop
        rs.Close
        Set idx = NewDict()
        For Each idxName In idxCols.Keys
            If Len(idxCols(idxName)) > 0 Then
                If idxUnique(idxName) Then
                    idx(idxCols(idxName)) = "U"
                ElseIf Not idx.Exists(idxCols(idxName)) Then
                    idx(idxCols(idxName)) = "I"
                End If
            End If
        Next

        Set infos = GetColumnInfos(cn, CStr(t))
        first = True
        For Each info In infos
            If first Then ws.Cells(r, DC_TABLE).Value = t
            first = False
            typ = TypeLabelFromInfo(info)
            ws.Cells(r, DC_COL).Value = info("name")
            ws.Cells(r, DC_TYPE).Value = typ
            Select Case typ
                Case "テキスト": ws.Cells(r, DC_SIZE).Value = info("size")
                Case "10進数"
                    ws.Cells(r, DC_SIZE).Value = info("precision")
                    ws.Cells(r, DC_SCALE).Value = info("scale")
            End Select
            If info("pk") Then ws.Cells(r, DC_PK).Value = "○"
            If Not info("nullable") And Not info("pk") And typ <> "Yes/No" And typ <> "オートナンバー" Then ws.Cells(r, DC_REQ).Value = "○"
            If idx.Exists(info("name")) Then
                If idx(info("name")) = "U" Then ws.Cells(r, DC_UNIQUE).Value = "○" Else ws.Cells(r, DC_INDEX).Value = "○"
            End If
            If info("hasDefault") Then ws.Cells(r, DC_DEFAULT).Value = "'" & info("default")
            If fkMap.Exists(t & "|" & info("name")) Then ws.Cells(r, DC_REF).Value = fkMap(t & "|" & info("name"))
            If Len(info("desc")) > 0 Then ws.Cells(r, DC_DESC).Value = info("desc")
            r = r + 1
        Next
        ws.Range(ws.Cells(r - infos.Count, 1), ws.Cells(r - infos.Count, DC_LAST)).Borders(8).Weight = xlThin ' xlEdgeTop
    Next
    WriteLog "定義読込", nTables & " テーブル"
    ws.Activate
    Notify nTables & " テーブルの定義を読み込みました。"
End Sub

'==============================================================================
' ボタン：定義をクリア
'==============================================================================
Public Sub Excess_ClearDefinitions()
    If Ask("テーブル定義シートの入力内容をすべて消します。よろしいですか？", vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then Exit Sub
    ClearDefinitions GetSheet(SH_DEF)
End Sub

Public Sub ClearDefinitions(ByVal ws As Worksheet)
    With ws.Range(ws.Cells(DEF_FIRST_ROW, 1), ws.Cells(ws.Rows.Count, DC_LAST))
        .ClearContents
        .Interior.Pattern = xlNone
        .Borders(8).LineStyle = xlNone
        .Borders(12).LineStyle = xlNone
    End With
End Sub

Public Function DefRowCount(ByVal ws As Worksheet) As Long
    Dim last As Long
    last = Application.WorksheetFunction.Max(ws.Cells(ws.Rows.Count, DC_TABLE).End(xlUp).Row, _
                                             ws.Cells(ws.Rows.Count, DC_COL).End(xlUp).Row)
    If last >= DEF_FIRST_ROW Then DefRowCount = last - DEF_FIRST_ROW + 1
End Function

'==============================================================================
' 定義シートを読む
'   戻り値: Dictionary(テーブル名 → Dictionary(name, row, cols(Collection)))
'   問題があれば errs に入れ、行を赤くする
'==============================================================================
Public Function ReadDefinitions(ByVal ws As Worksheet, ByRef errs As Collection) As Object
    Dim defs As Object, last As Long, r As Long, cur As String, v As Variant
    Dim tbl As Object, col As Object, p As String, rowErr As String, typ As String
    Dim colNames As Object, autoCount As Object, n As Long, rowHasData As Boolean, c As Long

    Set defs = NewDict()
    Set colNames = NewDict()
    Set autoCount = NewDict()
    If ws Is Nothing Then Set ReadDefinitions = defs: Exit Function

    n = DefRowCount(ws)
    last = DEF_FIRST_ROW + n - 1
    If n > 0 Then
        ws.Range(ws.Cells(DEF_FIRST_ROW, 1), ws.Cells(last, DC_LAST)).Interior.Pattern = xlNone
    End If
    v = ws.Range(ws.Cells(DEF_FIRST_ROW, 1), ws.Cells(Application.WorksheetFunction.Max(last, DEF_FIRST_ROW), DC_LAST)).Value

    For r = 1 To n
        rowErr = ""
        rowHasData = False
        For c = 1 To DC_LAST
            If Not IsBlankValue(v(r, c)) Then rowHasData = True
        Next
        If Not rowHasData Then GoTo NextRow

        If Not IsBlankValue(v(r, DC_TABLE)) Then cur = Trim$(CStr(v(r, DC_TABLE)))
        If Len(cur) = 0 Then
            rowErr = "テーブル名がありません"
        Else
            p = NameProblem(cur)
            If Len(p) > 0 Then rowErr = "テーブル名: " & p
        End If

        Set col = NewDict()
        col("row") = DEF_FIRST_ROW + r - 1
        col("table") = cur
        col("name") = Trim$(CStr(v(r, DC_COL)))
        typ = Trim$(CStr(v(r, DC_TYPE)))
        col("type") = typ
        col("size") = 0
        col("scale") = 0
        col("pk") = IsFlag(v(r, DC_PK))
        col("req") = IsFlag(v(r, DC_REQ))
        col("unique") = IsFlag(v(r, DC_UNIQUE))
        col("index") = IsFlag(v(r, DC_INDEX))
        col("default") = DefaultText(v(r, DC_DEFAULT))
        col("ref") = Trim$(CStr(v(r, DC_REF)))
        col("desc") = Trim$(CStr(v(r, DC_DESC)))

        If Len(rowErr) = 0 Then
            p = NameProblem(col("name"))
            If Len(p) > 0 Then rowErr = "列名: " & p
        End If
        If Len(rowErr) = 0 And colNames.Exists(cur & "|" & col("name")) Then rowErr = "列名「" & col("name") & "」が重なっています"
        If Len(cur) > 0 And Len(col("name")) > 0 Then colNames(cur & "|" & col("name")) = True
        If Len(rowErr) = 0 And InStr("," & TYPE_LIST & ",", "," & typ & ",") = 0 Then rowErr = "データ型「" & typ & "」は使えません（一覧から選んでください）"

        If Len(rowErr) = 0 Then
            Select Case typ
                Case "テキスト"
                    If IsBlankValue(v(r, DC_SIZE)) Then
                        col("size") = 255
                    ElseIf Not IsWholeNumber(v(r, DC_SIZE), 1, 255) Then
                        rowErr = "テキストのサイズは 1～255 で指定してください"
                    Else
                        col("size") = CLng(v(r, DC_SIZE))
                    End If
                Case "10進数"
                    If IsBlankValue(v(r, DC_SIZE)) Then
                        col("size") = 18
                    ElseIf Not IsWholeNumber(v(r, DC_SIZE), 1, 28) Then
                        rowErr = "10進数の精度は 1～28 で指定してください"
                    Else
                        col("size") = CLng(v(r, DC_SIZE))
                    End If
                    If Len(rowErr) = 0 And Not IsBlankValue(v(r, DC_SCALE)) Then
                        If Not IsWholeNumber(v(r, DC_SCALE), 0, col("size")) Then
                            rowErr = "10進数の小数桁は 0～精度 で指定してください"
                        Else
                            col("scale") = CLng(v(r, DC_SCALE))
                        End If
                    End If
                Case "長いテキスト"
                    If col("pk") Or col("unique") Or col("index") Then rowErr = "長いテキストは主キー・一意・インデックスにできません"
                Case "オートナンバー"
                    autoCount(cur) = autoCount(cur) + 1
                    If autoCount(cur) > 1 Then rowErr = "オートナンバーは 1 テーブルに 1 つだけです"
            End Select
        End If
        If Len(rowErr) = 0 And Len(col("ref")) > 0 Then
            If UBound(Split(col("ref"), ".")) <> 1 Then
                rowErr = "参照先は「テーブル名.列名」の形で書いてください"
            End If
        End If

        If Len(rowErr) > 0 Then
            errs.Add "行 " & col("row") & ": " & rowErr
            ws.Range(ws.Cells(col("row"), 1), ws.Cells(col("row"), DC_LAST)).Interior.Color = CLR_ERROR
        Else
            If Not defs.Exists(cur) Then
                Set tbl = NewDict()
                tbl("name") = cur
                tbl("row") = col("row")
                Set tbl("cols") = New Collection
                Set defs(cur) = tbl
            End If
            defs(cur)("cols").Add col
        End If
NextRow:
    Next
    Set ReadDefinitions = defs
End Function

Private Function IsWholeNumber(ByVal v As Variant, ByVal lo As Long, ByVal hi As Long) As Boolean
    If Not IsNumeric(v) Then Exit Function
    If CDbl(v) <> Int(CDbl(v)) Then Exit Function
    IsWholeNumber = (CDbl(v) >= lo And CDbl(v) <= hi)
End Function

Private Function DefaultText(ByVal v As Variant) As String
    If IsBlankValue(v) Then Exit Function
    If VarType(v) = vbDate Then
        DefaultText = "#" & Format$(v, "yyyy/mm/dd hh:nn:ss") & "#"
    ElseIf VarType(v) = vbBoolean Then
        If v Then DefaultText = "True" Else DefaultText = "False"
    Else
        DefaultText = Trim$(CStr(v))
    End If
End Function

'==============================================================================
' SQL を組み立てる
'==============================================================================
Public Function BuildCreateSql(ByVal tbl As Object) As String
    Dim col As Variant, parts As New Collection, pkCols As New Collection, s As String
    For Each col In tbl("cols")
        s = Q(col("name")) & " " & DdlType(col)
        If col("req") Or col("pk") Or col("type") = "オートナンバー" Then s = s & " NOT NULL"
        If Len(col("default")) > 0 And col("type") <> "オートナンバー" Then s = s & " DEFAULT " & DefaultSql(col)
        parts.Add s
        If col("pk") Then pkCols.Add Q(col("name"))
    Next
    If pkCols.Count > 0 Then parts.Add "CONSTRAINT " & Q("PK_" & tbl("name")) & " PRIMARY KEY (" & JoinCollection(pkCols, ", ") & ")"
    For Each col In tbl("cols")
        If col("unique") And Not (col("pk") And pkCols.Count = 1) Then
            parts.Add "CONSTRAINT " & Q(Left$("UQ_" & tbl("name") & "_" & col("name"), 64)) & " UNIQUE (" & Q(col("name")) & ")"
        End If
    Next
    BuildCreateSql = "CREATE TABLE " & Q(tbl("name")) & " (" & JoinCollection(parts, ", ") & ")"
End Function

Public Function BuildIndexSqls(ByVal tbl As Object) As Collection
    Dim col As Variant, c As New Collection
    For Each col In tbl("cols")
        If col("index") And Not col("unique") And Not col("pk") Then
            c.Add "CREATE INDEX " & Q(Left$("IX_" & tbl("name") & "_" & col("name"), 64)) & " ON " & Q(tbl("name")) & " (" & Q(col("name")) & ")"
        End If
    Next
    Set BuildIndexSqls = c
End Function

Public Function BuildFkSqls(ByVal tbl As Object) As Collection
    Dim col As Variant, c As New Collection, a() As String
    For Each col In tbl("cols")
        If Len(col("ref")) > 0 Then
            a = Split(col("ref"), ".")
            c.Add "ALTER TABLE " & Q(tbl("name")) & " ADD CONSTRAINT " & Q(Left$("FK_" & tbl("name") & "_" & col("name"), 64)) & _
                  " FOREIGN KEY (" & Q(col("name")) & ") REFERENCES " & Q(Trim$(a(0))) & " (" & Q(Trim$(a(1))) & ")"
        End If
    Next
    Set BuildFkSqls = c
End Function

Private Function DdlType(ByVal col As Object) As String
    Select Case col("type")
        Case "テキスト": DdlType = "TEXT(" & col("size") & ")"
        Case "長いテキスト": DdlType = "LONGTEXT"
        Case "長整数": DdlType = "LONG"
        Case "整数": DdlType = "SHORT"
        Case "バイト": DdlType = "BYTE"
        Case "倍精度": DdlType = "DOUBLE"
        Case "単精度": DdlType = "SINGLE"
        Case "通貨": DdlType = "CURRENCY"
        Case "10進数": DdlType = "DECIMAL(" & col("size") & "," & col("scale") & ")"
        Case "日付/時刻": DdlType = "DATETIME"
        Case "Yes/No": DdlType = "YESNO"
        Case "オートナンバー": DdlType = "COUNTER"
        Case "GUID": DdlType = "GUID"
    End Select
End Function

' 既定値を SQL に書ける形にする
Private Function DefaultSql(ByVal col As Object) As String
    Dim d As String, f As String
    d = col("default")
    f = Left$(d, 1)
    Select Case col("type")
        Case "テキスト", "長いテキスト", "GUID"
            If f = "'" Or f = """" Or f = "=" Then
                DefaultSql = d
            Else
                DefaultSql = SqlStr(d)
            End If
        Case "Yes/No"
            If IsFlag(d) And LCase$(d) <> "true" Then d = "True"
            If Not IsFlag(d) Then d = "False"
            DefaultSql = d
        Case "日付/時刻"
            If f <> "#" And InStr(d, "(") = 0 And IsDate(d) Then
                DefaultSql = "#" & Format$(CDate(d), "yyyy/mm/dd hh:nn:ss") & "#"
            Else
                DefaultSql = d
            End If
        Case Else
            DefaultSql = d
    End Select
    If Left$(DefaultSql, 1) = "=" Then DefaultSql = Mid$(DefaultSql, 2)
End Function

' フィールドの説明を ADOX で入れる
Private Sub ApplyDescriptions(ByVal cn As Object, ByVal tbl As Object, ByVal warnings As Collection)
    Dim cat As Object, col As Variant
    For Each col In tbl("cols")
        If Len(col("desc")) > 0 Then
            If cat Is Nothing Then
                Set cat = CreateObject("ADOX.Catalog")
                Set cat.ActiveConnection = cn
            End If
            On Error Resume Next
            cat.Tables(tbl("name")).Columns(col("name")).Properties("Description").Value = col("desc")
            If Err.Number <> 0 Then warnings.Add "説明を入れられませんでした（" & tbl("name") & "." & col("name") & "）: " & Err.Description
            Err.Clear
            On Error GoTo 0
        End If
    Next
End Sub
