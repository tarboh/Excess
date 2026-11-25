Attribute VB_Name = "modQuery"
'==============================================================================
' Excess - クエリ定義シート（リレーションをたどって SELECT を組み立てる）と
'          クエリ結果シート（Q_クエリ名）
'
'   クエリ定義シート: 1 行に 1 列。「テーブル.列」を並べると、テーブル同士の
'   リレーション（外部キー）をたどって LEFT JOIN を自動で組み立てる。
'==============================================================================
Option Explicit

Public Const QDEF_HEAD_ROW As Long = 5
Public Const QDEF_FIRST_ROW As Long = 6
Public Const QC_NAME As Long = 1
Public Const QC_COL As Long = 2
Public Const QC_LABEL As Long = 3
Public Const QC_AGG As Long = 4
Public Const QC_SORT As Long = 5
Public Const QC_SORTNO As Long = 6
Public Const QC_COND As Long = 7
Public Const QC_HIDE As Long = 8
Public Const QC_NOTE As Long = 9
Public Const QC_LAST As Long = 9

Public Const AGG_GROUP As String = "グループ化"
Public Const AGG_LIST As String = "グループ化,合計,平均,件数,最大,最小"
Public Const SORT_ASC As String = "昇順"
Public Const SORT_DESC As String = "降順"

' 結果シート（Q_クエリ名）
Public Const QR_SQL_ROW As Long = 3      ' 非表示：SQL
Public Const QR_SRC_ROW As Long = 4      ' 非表示：各列の元（テーブル.列）
Public Const QR_HEAD_ROW As Long = 5
Public Const QR_FIRST_ROW As Long = 6
Private Const QR_MAX_ROWS As Long = 100000

Public Const NM_COLLIST As String = "Excess_ColList"

'==============================================================================
' ボタン
'==============================================================================
' クエリを実行（定義シートではカーソルのあるクエリ、結果シートではそのクエリ）
Public Sub Excess_RunQuery()
    Dim qn As String, ws As Worksheet
    Set ws = ActiveSheet
    If IsQuerySheet(ws) Then
        qn = CStr(ws.Range("B1").Value)
    ElseIf ws.Name = SH_QDEF Then
        qn = CurrentQueryName(ws)
        If Len(qn) = 0 Then Exit Sub
    Else
        Notify "「クエリ定義」シートか、クエリの結果シートで押してください。", vbExclamation
        Exit Sub
    End If
    If RunQueryNamed(qn) Then GetSheet(QuerySheetName(qn)).Activate
End Sub

' クエリを名前で実行して結果シートに出す（テストからも呼ぶ）
Public Function RunQueryNamed(ByVal qn As String) As Boolean
    Dim cn As Object, sql As String, sources As Collection, errs As New Collection, defs As Object, ws As Worksheet
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    Set defs = ReadQueryDefs(GetSheet(SH_QDEF), errs)
    If defs.Exists(qn) Then
        If errs.Count = 0 Then sql = BuildQuerySql(cn, defs(qn), sources, errs)
        If errs.Count > 0 Then
            CloseConn cn
            EndBusy
            Notify "クエリ定義に問題があります（赤い行）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
            Exit Function
        End If
    Else
        ' 定義がなければ、結果シートに残っている SQL で実行する
        Set ws = GetSheet(QuerySheetName(qn))
        If ws Is Nothing Then Err.Raise vbObjectError + 3001, "Excess", "クエリ「" & qn & "」の定義がありません。"
        sql = CStr(ws.Cells(QR_SQL_ROW, 1).Value)
        Set sources = New Collection
    End If
    WriteQueryResult cn, qn, sql, sources
    CloseConn cn
    EndBusy
    RunQueryNamed = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    WriteLog "エラー", qn & ": " & ehMsg
    Notify "クエリ「" & qn & "」を実行できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

' SQL を「SQL」シートに出す（そこで手直しして実行もできる）
Public Sub Excess_PreviewQuerySql()
    Dim cn As Object, qn As String, defs As Object, errs As New Collection, sources As Collection, sql As String, ws As Worksheet
    On Error GoTo EH
    Set ws = GetSheet(SH_QDEF)
    qn = CurrentQueryName(ws)
    If Len(qn) = 0 Then Exit Sub
    If Not RequireDb() Then Exit Sub
    Set cn = OpenConn()
    Set defs = ReadQueryDefs(ws, errs)
    If errs.Count = 0 Then sql = BuildQuerySql(cn, defs(qn), sources, errs)
    CloseConn cn
    If errs.Count > 0 Then
        Notify "クエリ定義に問題があります（赤い行）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Sub
    End If
    With GetSheet(SH_SQL)
        .Range(SQL_TEXT_CELL).Value = sql
        ClearSqlResult GetSheet(SH_SQL)
        .Range(SQL_STATUS_CELL).Value = "クエリ「" & qn & "」の SQL です。［実行］で結果を見られます。"
        .Activate
    End With
    g_LastMessage = sql
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

' すべてのクエリを DB に保存する（Access のクエリとして残る）
Public Sub Excess_SaveQueriesToDb()
    Dim cn As Object, cat As Object, cmd As Object, defs As Object, errs As New Collection, sources As Collection
    Dim qn As Variant, sql As String, saved As New Collection, failed As New Collection, msg As String
    On Error GoTo EH
    If Denied(CanCreateTables(), "クエリの DB への保存") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    Set defs = ReadQueryDefs(GetSheet(SH_QDEF), errs)
    If errs.Count = 0 Then
        For Each qn In defs.Keys
            Call BuildQuerySql(cn, defs(qn), sources, errs)
        Next
    End If
    If errs.Count > 0 Then
        CloseConn cn
        EndBusy
        Notify "クエリ定義に問題があります（赤い行）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Sub
    End If
    If defs.Count = 0 Then
        CloseConn cn
        EndBusy
        Notify "クエリ定義シートに定義がありません。", vbExclamation
        Exit Sub
    End If

    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    For Each qn In defs.Keys
        sql = BuildQuerySql(cn, defs(qn), sources, errs)
        If TableExists(cn, CStr(qn)) Then
            failed.Add qn & ": 同じ名前のテーブルがあります"
        Else
            On Error Resume Next
            cat.Views.Delete CStr(qn)
            cat.Procedures.Delete CStr(qn)
            Err.Clear
            Set cmd = CreateObject("ADODB.Command")
            cmd.CommandText = sql
            cat.Views.Append CStr(qn), cmd
            If Err.Number <> 0 Then
                failed.Add qn & ": " & Err.Description
            Else
                saved.Add qn
                WriteLog "クエリ保存", qn & ": " & sql
            End If
            Err.Clear
            On Error GoTo EH
        End If
    Next
    Set cat = Nothing
    CloseConn cn
    EndBusy
    msg = "DB に保存したクエリ: " & saved.Count & " 個"
    If saved.Count > 0 Then msg = msg & "（" & JoinCollection(saved, "、", 15) & "）"
    If failed.Count > 0 Then msg = msg & vbCrLf & vbCrLf & "保存できなかったもの:" & vbCrLf & JoinCollection(failed, vbCrLf, 10)
    If saved.Count > 0 Then msg = msg & vbCrLf & vbCrLf & "Access で開くと、同じ名前のクエリとして使えます。"
    Notify msg, IIf(failed.Count > 0, vbExclamation, vbInformation)
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    Set cat = Nothing
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Public Sub Excess_ClearQueryDefs()
    Dim ws As Worksheet
    If Ask("クエリ定義シートの入力内容をすべて消します。よろしいですか？", vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then Exit Sub
    Set ws = GetSheet(SH_QDEF)
    With ws.Range(ws.Cells(QDEF_FIRST_ROW, 1), ws.Cells(ws.Rows.Count, QC_LAST))
        .ClearContents
        .Interior.Pattern = xlNone
        .Borders.LineStyle = xlNone
    End With
End Sub

Public Sub Excess_GoQueryDef()
    GetSheet(SH_QDEF).Activate
End Sub

'==============================================================================
' 定義を読む
'==============================================================================
Public Function QDefLastRow(ByVal ws As Worksheet) As Long
    Dim f As Range
    Set f = ws.Range(ws.Cells(QDEF_FIRST_ROW, 1), ws.Cells(ws.Rows.Count, QC_LAST)).Find( _
            What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then QDefLastRow = QDEF_FIRST_ROW - 1 Else QDefLastRow = f.Row
End Function

Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    CellText = Trim$(CStr(v))
End Function

' クエリ名 → 行の Collection（各行は Dictionary: row, src, label, agg, sort, sortNo, cond, hide）
Public Function ReadQueryDefs(ByVal ws As Worksheet, ByRef errs As Collection) As Object
    Dim defs As Object, last As Long, r As Long, v As Variant, cur As String, nm As String
    Dim it As Object, i As Long, p As String, emsg As String

    Set defs = NewDict()
    Set ReadQueryDefs = defs
    If ws Is Nothing Then Exit Function
    last = QDefLastRow(ws)
    If last < QDEF_FIRST_ROW Then Exit Function
    With ws.Range(ws.Cells(QDEF_FIRST_ROW, 1), ws.Cells(last, QC_LAST))
        .Interior.Pattern = xlNone
        v = .Value
    End With

    For i = 1 To UBound(v, 1)
        r = QDEF_FIRST_ROW + i - 1
        emsg = ""
        nm = CellText(v(i, QC_NAME))
        If Len(nm) > 0 Then
            cur = nm
            p = NameProblem(nm)
            If Len(p) > 0 Then emsg = "クエリ名: " & p
        End If
        If Len(CellText(v(i, QC_COL))) = 0 Then
            If Len(nm) > 0 And Len(emsg) = 0 Then emsg = "列（テーブル.列）が空です"
            If Len(emsg) = 0 Then GoTo NextRow
        End If
        If Len(emsg) = 0 And Len(cur) = 0 Then emsg = "クエリ名がありません（最初の行に書いてください）"
        If Len(emsg) = 0 Then
            Set it = NewDict()
            it("row") = r
            it("src") = CellText(v(i, QC_COL))
            it("label") = CellText(v(i, QC_LABEL))
            it("agg") = CellText(v(i, QC_AGG))
            it("sort") = CellText(v(i, QC_SORT))
            If IsNumeric(v(i, QC_SORTNO)) And Len(CellText(v(i, QC_SORTNO))) > 0 Then
                it("sortNo") = CDbl(v(i, QC_SORTNO))
            Else
                it("sortNo") = 1000000# + i
            End If
            it("cond") = CellText(v(i, QC_COND))
            it("hide") = IsFlag(v(i, QC_HIDE))
            If Len(it("agg")) > 0 And InStr("," & AGG_LIST & ",", "," & it("agg") & ",") = 0 Then
                emsg = "集計「" & it("agg") & "」はわかりません（" & AGG_LIST & "）"
            ElseIf Len(it("sort")) > 0 And it("sort") <> SORT_ASC And it("sort") <> SORT_DESC Then
                emsg = "並べ替えは「昇順」か「降順」です"
            ElseIf Len(it("label")) > 0 Then
                p = NameProblem(it("label"))
                If Len(p) > 0 Then emsg = "表示名: " & p
            End If
            If Len(emsg) = 0 Then
                If Not defs.Exists(cur) Then defs.Add cur, New Collection
                defs(cur).Add it
            End If
        End If
        If Len(emsg) > 0 Then
            errs.Add "行 " & r & ": " & emsg
            ws.Range(ws.Cells(r, 1), ws.Cells(r, QC_LAST)).Interior.Color = CLR_ERROR
        End If
NextRow:
    Next
End Function

' アクティブセルのあるクエリの名前（上へたどる）。なければメッセージを出して空文字
Public Function CurrentQueryName(ByVal ws As Worksheet) As String
    Dim r As Long, last As Long, names As New Collection
    last = QDefLastRow(ws)
    If ActiveSheet Is ws Then
        r = ActiveCell.Row
        If r >= QDEF_FIRST_ROW And r <= last Then
            Do While r >= QDEF_FIRST_ROW
                If Len(CellText(ws.Cells(r, QC_NAME).Value)) > 0 Then
                    CurrentQueryName = CellText(ws.Cells(r, QC_NAME).Value)
                    Exit Function
                End If
                r = r - 1
            Loop
        End If
    End If
    ' カーソルが定義の外なら、クエリが 1 つだけのときはそれ
    For r = QDEF_FIRST_ROW To last
        If Len(CellText(ws.Cells(r, QC_NAME).Value)) > 0 Then names.Add CellText(ws.Cells(r, QC_NAME).Value)
    Next
    If names.Count = 1 Then
        CurrentQueryName = names(1)
    ElseIf names.Count = 0 Then
        Notify "クエリ定義シートにクエリがありません。", vbExclamation
    Else
        Notify "実行するクエリの行のセルを選んでから押してください。", vbExclamation
    End If
End Function

'==============================================================================
' SQL を組み立てる
'   sources には、表示する列ごとに元の「テーブル.列」（集計や式なら空）を入れて返す
'==============================================================================
Public Function BuildQuerySql(ByVal cn As Object, ByVal items As Collection, ByRef sources As Collection, _
                              ByRef errs As Collection) As String
    Dim tables As Collection, canon As Object, colCache As Object, t As Variant
    Dim parts As New Collection, part As Object, it As Variant, s As String, tn As String, cn_ As String
    Dim infos As Collection, info As Variant, needed As Object, neededOrder As New Collection
    Dim base As String, fromSql As String, sel As New Collection, wh As New Collection, hv As New Collection
    Dim grp As New Collection, ord As Collection, outNames As Object, outName As String
    Dim hasAgg As Boolean, e As String, condSql_ As String, emsg As String, errCount As Long
    Dim i As Long

    Set sources = New Collection
    errCount = errs.Count
    Set tables = GetTableNames(cn)
    Set canon = NewDict()
    For Each t In tables
        canon(t) = t
    Next
    Set colCache = NewDict()
    Set needed = NewDict()

    ' --- 行を「部品」にする -----------------------------------------------------
    For Each it In items
        s = it("src")
        If ParseTableCol(s, tn, cn_) Then
            If Not canon.Exists(tn) Then
                errs.Add "行 " & it("row") & ": テーブル「" & tn & "」は DB にありません"
                GoTo NextItem
            End If
            tn = canon(tn)
            If Not colCache.Exists(tn) Then colCache.Add tn, GetColumnInfos(cn, tn)
            Set infos = colCache(tn)
            If Not needed.Exists(tn) Then needed(tn) = True: neededOrder.Add tn
            If cn_ = "*" Then
                If Len(it("agg")) > 0 Or Len(it("cond")) > 0 Or Len(it("sort")) > 0 Then
                    errs.Add "行 " & it("row") & ": 「" & tn & ".*」には集計・並べ替え・条件を付けられません"
                    GoTo NextItem
                End If
                For Each info In infos
                    parts.Add NewPart(it, Q(tn) & "." & Q(info("name")), tn, info, True)
                Next
            Else
                Set info = FindInfo(infos, cn_)
                If info Is Nothing Then
                    errs.Add "行 " & it("row") & ": 列「" & tn & "." & cn_ & "」は DB にありません"
                    GoTo NextItem
                End If
                parts.Add NewPart(it, Q(tn) & "." & Q(info("name")), tn, info, False)
            End If
        Else
            ' 式（[テーブル].[列] の形で書いたテーブルは結合に入れる）
            If Len(it("label")) = 0 And Not it("hide") Then
                errs.Add "行 " & it("row") & ": 式の列には表示名を付けてください"
                GoTo NextItem
            End If
            For Each t In tables
                If InStr(1, s, "[" & t & "].", vbTextCompare) > 0 Then
                    If Not needed.Exists(t) Then needed(t) = True: neededOrder.Add t
                End If
            Next
            parts.Add NewPart(it, s, "", Nothing, False)
        End If
NextItem:
    Next
    If errs.Count > errCount Then Exit Function
    If neededOrder.Count = 0 Then
        errs.Add "クエリにテーブルの列がありません（テーブル.列 の形で書いてください）"
        Exit Function
    End If

    ' --- FROM（リレーションをたどって LEFT JOIN） ------------------------------
    base = neededOrder(1)
    fromSql = BuildFrom(cn, base, neededOrder, errs)
    If errs.Count > errCount Then Exit Function

    ' --- SELECT ----------------------------------------------------------------
    For Each part In parts
        If IsAggPart(part) Then hasAgg = True
    Next
    Set outNames = NewDict()
    For Each part In parts
        If Not part("hide") Then
            e = SelectExpr(part)
            outName = part("label")
            If Len(outName) = 0 Then
                If IsAggPart(part) Then
                    outName = part("col") & "の" & part("agg")
                Else
                    outName = part("col")
                    If outNames.Exists(outName) Then outName = part("table") & "_" & part("col")
                End If
            End If
            If outNames.Exists(outName) Then
                errs.Add "行 " & part("row") & ": 表示名「" & outName & "」が重なっています（表示名を付けてください）"
            ElseIf IsAggPart(part) And StrComp(outName, part("col"), vbTextCompare) = 0 Then
                errs.Add "行 " & part("row") & ": 集計した列の表示名に、元の列名「" & outName & "」と同じ名前は使えません"
            Else
                outNames(outName) = True
                If part("info") Is Nothing Or IsAggPart(part) Or StrComp(outName, part("col"), vbTextCompare) <> 0 Then
                    sel.Add e & " AS " & Q(outName)
                Else
                    sel.Add e
                End If
                If IsAggPart(part) Or part("info") Is Nothing Then
                    sources.Add ""
                Else
                    sources.Add part("table") & "." & part("col")
                End If
                If hasAgg And Not IsAggPart(part) Then grp.Add part("expr")
            End If
        End If
    Next
    ' 集計するときは、並べ替えに使う非表示の列もグループ化に入れる
    If hasAgg Then
        For Each part In parts
            If part("hide") And Not IsAggPart(part) And Len(part("sort")) > 0 Then grp.Add part("expr")
        Next
    End If
    If sel.Count = 0 Then errs.Add "表示する列がありません（すべて非表示になっています）"
    If errs.Count > errCount Then Exit Function

    ' --- WHERE / HAVING --------------------------------------------------------
    For Each part In parts
        If Len(part("cond")) > 0 Then
            emsg = ""
            condSql_ = CondSql(IIf(IsAggPart(part), SelectExpr(part), part("expr")), part("cond"), part("info"), emsg)
            If Len(emsg) > 0 Then
                errs.Add "行 " & part("row") & ": 条件 " & emsg
            ElseIf IsAggPart(part) Then
                hv.Add condSql_
            Else
                wh.Add "(" & condSql_ & ")"
            End If
        End If
    Next
    If errs.Count > errCount Then Exit Function

    ' --- ORDER BY --------------------------------------------------------------
    Set ord = SortedParts(parts)

    BuildQuerySql = "SELECT " & JoinCollection(sel, ", ") & vbCrLf & "FROM " & fromSql
    If wh.Count > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "WHERE " & JoinCollection(wh, " AND ")
    If grp.Count > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "GROUP BY " & JoinCollection(grp, ", ")
    If hv.Count > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "HAVING " & JoinCollection(hv, " AND ")
    If ord.Count > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "ORDER BY " & JoinCollection(ord, ", ")
End Function

Private Function NewPart(ByVal it As Object, ByVal expr As String, ByVal tn As String, ByVal info As Object, ByVal fromStar As Boolean) As Object
    Dim p As Object
    Set p = NewDict()
    p("row") = it("row")
    p("expr") = expr
    p("table") = tn
    Set p("info") = info
    If info Is Nothing Then p("col") = it("label") Else p("col") = info("name")
    If fromStar Then
        p("label") = "": p("agg") = "": p("sort") = "": p("cond") = "": p("hide") = it("hide")
        p("sortNo") = it("sortNo")
    Else
        p("label") = it("label"): p("agg") = it("agg"): p("sort") = it("sort")
        p("cond") = it("cond"): p("hide") = it("hide"): p("sortNo") = it("sortNo")
    End If
    Set NewPart = p
End Function

Private Function IsAggPart(ByVal part As Object) As Boolean
    IsAggPart = (Len(part("agg")) > 0 And part("agg") <> AGG_GROUP)
End Function

Private Function SelectExpr(ByVal part As Object) As String
    Select Case part("agg")
        Case "合計": SelectExpr = "Sum(" & part("expr") & ")"
        Case "平均": SelectExpr = "Avg(" & part("expr") & ")"
        Case "件数": SelectExpr = "Count(" & part("expr") & ")"
        Case "最大": SelectExpr = "Max(" & part("expr") & ")"
        Case "最小": SelectExpr = "Min(" & part("expr") & ")"
        Case Else: SelectExpr = part("expr")
    End Select
End Function

Private Function SortedParts(ByVal parts As Collection) As Collection
    Dim arr() As Object, n As Long, i As Long, j As Long, p As Variant, tmp As Object, c As New Collection, e As String
    For Each p In parts
        If Len(p("sort")) > 0 Then
            ReDim Preserve arr(0 To n)
            Set arr(n) = p
            n = n + 1
        End If
    Next
    For i = 0 To n - 2
        For j = i + 1 To n - 1
            If arr(j).Item("sortNo") < arr(i).Item("sortNo") Then Set tmp = arr(i): Set arr(i) = arr(j): Set arr(j) = tmp
        Next
    Next
    For i = 0 To n - 1
        e = SelectExpr(arr(i))
        If arr(i).Item("sort") = SORT_DESC Then e = e & " DESC"
        c.Add e
    Next
    Set SortedParts = c
End Function

' 「テーブル.列」「[テーブル].[列]」なら True。テーブル名・列名を返す
Public Function ParseTableCol(ByVal s As String, ByRef tn As String, ByRef col As String) As Boolean
    Dim p As Long, ch As Variant
    s = Trim$(s)
    If s Like "[[]*].[[]*]" Then
        p = InStr(s, "].[")
        tn = Mid$(s, 2, p - 2)
        col = Mid$(s, p + 3, Len(s) - p - 3)
        If InStr(tn, "]") > 0 Or InStr(col, "[") > 0 Then Exit Function
        If col = "*" Then ParseTableCol = True: Exit Function
        ParseTableCol = (Len(tn) > 0 And Len(col) > 0)
        Exit Function
    End If
    If s Like "[[]*].[*]" Then
        ' [テーブル].* の形
        p = InStr(s, "].")
        tn = Mid$(s, 2, p - 2)
        col = Mid$(s, p + 2)
        ParseTableCol = (col = "*" And Len(tn) > 0)
        Exit Function
    End If
    p = InStr(s, ".")
    If p <= 1 Or p = Len(s) Then Exit Function
    If InStr(p + 1, s, ".") > 0 Then Exit Function
    For Each ch In Array(" ", "(", ")", "+", "-", "*", "/", "&", ",", "'", """", "<", ">", "=", "[", "]")
        If ch = "*" Then
            If InStr(Left$(s, p), "*") > 0 Then Exit Function
        ElseIf InStr(s, ch) > 0 Then
            Exit Function
        End If
    Next
    tn = Left$(s, p - 1)
    col = Mid$(s, p + 1)
    If InStr(col, "*") > 0 And col <> "*" Then Exit Function
    ParseTableCol = True
End Function

Public Function FindInfo(ByVal infos As Collection, ByVal colName As String) As Object
    Dim info As Variant
    For Each info In infos
        If StrComp(info("name"), colName, vbTextCompare) = 0 Then Set FindInfo = info: Exit Function
    Next
End Function

' base から、needed のテーブルへリレーションをたどって FROM 句を作る（幅優先＝いちばん近い道）
Private Function BuildFrom(ByVal cn As Object, ByVal base As String, ByVal needed As Collection, ByRef errs As Collection) As String
    Dim fks As Collection, fk As Variant, adj As Object, k As String
    Dim visited As Object, parentOf As Object, onOf As Object, queue As New Collection, order As New Collection
    Dim cur As String, e As Variant, other As String, t As Variant, include As Object, s As String, n As Long, x As String

    Set fks = GetForeignKeys(cn)
    Set adj = NewDict()
    For Each fk In fks
        AddEdge adj, fk("fkTable"), fk("pkTable"), Q(fk("fkTable")) & "." & Q(fk("fkCol")) & " = " & Q(fk("pkTable")) & "." & Q(fk("pkCol"))
        AddEdge adj, fk("pkTable"), fk("fkTable"), Q(fk("fkTable")) & "." & Q(fk("fkCol")) & " = " & Q(fk("pkTable")) & "." & Q(fk("pkCol"))
    Next

    Set visited = NewDict(): Set parentOf = NewDict(): Set onOf = NewDict()
    visited(base) = True
    queue.Add base
    Do While queue.Count > 0
        cur = queue(1)
        queue.Remove 1
        order.Add cur
        If adj.Exists(cur) Then
            For Each e In adj(cur)
                other = e(0)
                If Not visited.Exists(other) Then
                    visited(other) = True
                    parentOf(other) = cur
                    onOf(other) = e(1)
                    queue.Add other
                End If
            Next
        End If
    Loop

    Set include = NewDict()
    For Each t In needed
        If Not visited.Exists(t) Then
            errs.Add "テーブル「" & t & "」は「" & base & "」とリレーションでつながっていません（テーブル定義の「参照先」でリレーションを作ってください）"
        Else
            x = t
            Do While StrComp(x, base, vbTextCompare) <> 0
                include(x) = True
                x = parentOf(x)
            Loop
        End If
    Next
    If errs.Count > 0 Then Exit Function

    s = Q(base)
    For Each t In order
        If include.Exists(t) Then
            If n > 0 Then s = "(" & s & ")"
            s = s & " LEFT JOIN " & Q(CStr(t)) & " ON " & onOf(t)
            n = n + 1
        End If
    Next
    BuildFrom = s
End Function

Private Sub AddEdge(ByVal adj As Object, ByVal a As String, ByVal b As String, ByVal onSql As String)
    If StrComp(a, b, vbTextCompare) = 0 Then Exit Sub   ' 自分自身への参照は結合に使わない
    If Not adj.Exists(a) Then adj.Add a, New Collection
    adj(a).Add Array(b, onSql)
End Sub

' 条件をSQLにする。「= 'x'」「>= 10」「Like '*x*'」などはそのまま、値だけなら = にする
Private Function CondSql(ByVal e As String, ByVal cond As String, ByVal info As Object, ByRef emsg As String) As String
    Dim c As String, u As String, k As Variant
    c = Trim$(cond)
    u = UCase$(c)
    If Left$(c, 1) = "=" Or Left$(c, 1) = "<" Or Left$(c, 1) = ">" Then CondSql = e & " " & c: Exit Function
    ' Like は * ? のワイルドカードでも書けるように ALike（% _）にする
    If Left$(u, 5) = "LIKE " Then CondSql = e & " ALike " & WildToAnsi(Mid$(c, 6)): Exit Function
    If Left$(u, 9) = "NOT LIKE " Then CondSql = "NOT (" & e & " ALike " & WildToAnsi(Mid$(c, 10)) & ")": Exit Function
    For Each k In Array("IN ", "IN(", "BETWEEN ", "IS ", "NOT ")
        If Left$(u, Len(k)) = k Then CondSql = e & " " & c: Exit Function
    Next
    If info Is Nothing Then
        If IsNumeric(c) Then CondSql = e & " = " & c Else CondSql = e & " = " & SqlStr(c)
        Exit Function
    End If
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar, adGUID
            If InStr(c, "*") > 0 Or InStr(c, "?") > 0 Then
                CondSql = e & " ALike " & WildToAnsi(SqlStr(c))
            Else
                CondSql = e & " = " & SqlStr(c)
            End If
        Case adDate
            If IsDate(c) Then
                CondSql = e & " = " & DateLiteral(CDate(c))
            Else
                emsg = "「" & c & "」は日付として読めません"
            End If
        Case adBoolean
            CondSql = e & " = " & IIf(IsFlag(c), "True", "False")
        Case Else
            If IsNumeric(c) Then
                CondSql = e & " = " & c
            Else
                emsg = "「" & c & "」は数値ではありません（演算子から書くこともできます: >= 10 など）"
            End If
    End Select
End Function

' 文字列リテラルの中の * ? を % _ にする
Private Function WildToAnsi(ByVal s As String) As String
    Dim i As Long, ch As String, inLit As Boolean, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch = "'" Then inLit = Not inLit
        If inLit And ch = "*" Then ch = "%"
        If inLit And ch = "?" Then ch = "_"
        out = out & ch
    Next
    WildToAnsi = Trim$(out)
End Function

Public Function DateLiteral(ByVal d As Date) As String
    DateLiteral = "#" & Format$(d, "yyyy\-mm\-dd hh\:nn\:ss") & "#"
End Function

'==============================================================================
' 結果シート
'==============================================================================
Public Function QuerySheetName(ByVal qn As String) As String
    QuerySheetName = SafeSheetName(QUERY_PREFIX & qn)
End Function

Public Function IsQuerySheet(ByVal ws As Worksheet) As Boolean
    IsQuerySheet = (CStr(ws.Range("A1").Value) = "クエリ" And Left$(ws.Name, Len(QUERY_PREFIX)) = QUERY_PREFIX)
End Function

Private Sub WriteQueryResult(ByVal cn As Object, ByVal qn As String, ByVal sql As String, ByVal sources As Collection)
    Dim ws As Worksheet, rs As Object, n As Long, i As Long, nC As Long, prev As Worksheet

    ' 先に実行してみて、エラーならシートはそのまま
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText

    Set prev = ActiveSheet
    Set ws = GetSheet(QuerySheetName(qn))
    If ws Is Nothing Then
        Set ws = EnsureSheet(QuerySheetName(qn))
        prev.Activate
    End If
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Cells.Clear
    DeleteShapes ws
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(91, 155, 213)

    ws.Range("A1").Value = "クエリ"
    ws.Range("A1").Font.Color = RGB(128, 128, 128)
    ws.Range("B1").Value = "'" & qn
    ws.Range("B1").Font.Bold = True
    ws.Range("B1").Font.Size = 14
    ws.Cells(QR_SQL_ROW, 1).Value = "'" & sql
    ws.Rows(QR_SQL_ROW).Hidden = True

    n = WriteRecordset(rs, ws, QR_HEAD_ROW, QR_MAX_ROWS)
    rs.Close
    nC = ws.Cells(QR_HEAD_ROW, ws.Columns.Count).End(xlToLeft).Column
    For i = 1 To sources.Count
        ws.Cells(QR_SRC_ROW, i).Value = "'" & sources(i)
    Next
    ws.Rows(QR_SRC_ROW).Hidden = True

    ws.Range("A2").Value = n & " 件（" & Format$(Now, "yyyy/mm/dd hh:nn:ss") & " 時点）" & _
                           IIf(HasFormFor(sources), "　行をダブルクリックすると、その行のデータの画面を開きます", "")
    ws.Range("A2").Font.Color = RGB(110, 110, 110)
    ws.Range("A2").Font.Size = 9

    If nC >= 1 And Len(CStr(ws.Cells(QR_HEAD_ROW, 1).Value)) > 0 Then
        ws.Range(ws.Cells(QR_HEAD_ROW, 1), ws.Cells(QR_HEAD_ROW + Application.WorksheetFunction.Max(n, 1), nC)).AutoFilter
        ws.Range(ws.Cells(QR_HEAD_ROW, 1), ws.Cells(QR_HEAD_ROW + Application.WorksheetFunction.Max(n, 1), nC)).Columns.AutoFit
        For i = 1 To nC
            If ws.Columns(i).ColumnWidth > 50 Then ws.Columns(i).ColumnWidth = 50
            If ws.Columns(i).ColumnWidth < 10 Then ws.Columns(i).ColumnWidth = 10
        Next
    End If

    ' ボタンは列幅を決めた後に置く（1 行目の右側）
    ws.Rows(1).RowHeight = 28
    AddButton ws, "再実行", "Excess_RunQuery", ws.Range("D1"), 80, 0
    AddButton ws, "クエリ定義へ", "Excess_GoQueryDef", ws.Range("D1"), 90, 86, RGB(110, 110, 110)
    AddButton ws, "メニューへ", "Excess_GoMenu", ws.Range("D1"), 80, 182, RGB(110, 110, 110)

    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ws.Cells(QR_FIRST_ROW, 1).Select
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True
    On Error GoTo 0

    g_LastMessage = qn & ": " & n & " 件"
    WriteLog "クエリ", qn & ": " & n & " 件"
End Sub

Private Function HasFormFor(ByVal sources As Collection) As Boolean
    Dim s As Variant
    For Each s In sources
        If Len(s) > 0 Then
            If Not GetSheet(LayoutSheetName(Left$(s, InStr(s, ".") - 1))) Is Nothing Then HasFormFor = True: Exit Function
        End If
    Next
End Function

' Recordset を headRow から下に書く（見出し付き）。書いた件数を返す
Public Function WriteRecordset(ByVal rs As Object, ByVal ws As Worksheet, ByVal headRow As Long, ByVal maxRows As Long) As Long
    Dim nC As Long, nR As Long, f As Long, i As Long, j As Long, data As Variant, out() As Variant, v As Variant
    Dim hasTime() As Boolean, typ() As Long

    nC = rs.Fields.Count
    If nC = 0 Then Exit Function
    ReDim hasTime(1 To nC): ReDim typ(1 To nC)
    For f = 0 To nC - 1
        typ(f + 1) = rs.Fields(f).Type
        With ws.Cells(headRow, f + 1)
            .Value = "'" & rs.Fields(f).Name
            .Interior.Color = CLR_HEADER
            .Font.Color = CLR_HEADER_FONT
            .Font.Bold = True
        End With
    Next
    If Not rs.EOF Then
        data = rs.GetRows(maxRows)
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
                ElseIf VarType(v) = vbDate Then
                    If CDbl(v) <> Int(CDbl(v)) Then hasTime(j) = True
                    out(i, j) = v
                ElseIf IsArray(v) Then
                    out(i, j) = "(バイナリ)"
                Else
                    out(i, j) = v
                End If
            Next
        Next
        ws.Cells(headRow + 1, 1).Resize(nR, nC).Value = out
        For j = 1 To nC
            With ws.Range(ws.Cells(headRow + 1, j), ws.Cells(headRow + nR, j))
                Select Case typ(j)
                    Case adDate, 133, 135
                        .NumberFormat = IIf(hasTime(j), "yyyy/mm/dd hh:mm", "yyyy/mm/dd")
                    Case adCurrency
                        .NumberFormat = "#,##0"
                End Select
            End With
        Next
    End If
    WriteRecordset = nR
End Function

'------------------------------------------------------------------------------
' 列の候補（クエリ定義のプルダウン）。テーブル一覧の更新のときに呼ぶ
'------------------------------------------------------------------------------
Public Sub UpdateColumnList(ByVal items As Collection)
    Dim ws As Worksheet, i As Long, n As Long
    Set ws = ListSheet()
    ws.Range(ws.Cells(1, 1), ws.Cells(ws.Rows.Count, 1)).ClearContents
    ws.Cells(1, 1).Value = "列の候補"
    For i = 1 To items.Count
        ws.Cells(i + 1, 1).Value = "'" & items(i)
    Next
    n = Application.WorksheetFunction.Max(items.Count, 1)
    On Error Resume Next
    ThisWorkbook.Names(NM_COLLIST).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=NM_COLLIST, RefersTo:="='" & SH_LIST & "'!$A$2:$A$" & (n + 1), Visible:=False
End Sub

' 非表示のリスト用シート（プルダウンの元）
Public Function ListSheet() As Worksheet
    Dim ws As Worksheet, prev As Object
    Set ws = GetSheet(SH_LIST)
    If ws Is Nothing Then
        Set prev = ActiveSheet
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SH_LIST
        ws.Visible = xlSheetVeryHidden
        If Not prev Is Nothing Then prev.Activate
    End If
    Set ListSheet = ws
End Function
