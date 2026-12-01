Attribute VB_Name = "modQueryCond"
'==============================================================================
' Excess - クエリの左側の表（Q_ シートの A～F 列。上から SQL の順）
'
'   ［列］        表示名   | 列（テーブル.列 か式） | 集計 |      |           | メモ   → SELECT / GROUP BY
'   ［結合］      テーブル | つなぐ相手 | 結合の種類 | ON（つなぐ列） |  | メモ        → FROM
'   ［グループ］  グループ | つなぎ方 | 否定 |      |           | メモ
'   ［条件］      グループ | 列       | 比べ方 | 値 | 値（まで） | メモ                → WHERE / HAVING
'   ［並べ替え］  向き     | 列（テーブル.列・表示名・式） |  |  |  | メモ           → ORDER BY（上の行から）
'
'   表と表の間は 1 行あける。表の範囲は A 列の見出し（［列］など）から決める（行は固定しない）。
'   ［結合］は［実行］のたびに、使った結合を Excess が書き出す（行の数が変われば、下の表を押し上げ・押し下げる）。
'   つなぎ方の候補が 2 つ以上あるテーブルは ON のセルをプルダウンにして選べるようにし、
'   選んだものは次の実行でも使う（デザインと一緒に保存する）。
'
'   グループの名前は「-」で区切って入れ子にする（A, A-1, A-1-a …）。
'   グループ欄が空か「（全体）」なら根。表に書いていない親は AND とみなす。
'   1 つのグループの中では、そのグループの条件と子のグループを「つなぎ方」で結ぶ。
'
'   値は、列の型に合わせて Excess が SQL にする（セルの文字を SQL として貼らない）。
'   「式（そのまま）」だけは値を SQL としてそのまま使う（列を書けば「列 値」）。
'==============================================================================
Option Explicit

Public Const QC_COL_LAST As Long = 6
Public Const QC_COLS_MARK As String = "［列］"
Public Const QC_GROUP_MARK As String = "［グループ］"
Public Const QC_COND_MARK As String = "［条件］"
Public Const QC_SORT_MARK As String = "［並べ替え］"
Public Const QC_JOIN_MARK As String = "［結合］"
Public Const QC_ROOT As String = "（全体）"
Public Const JOIN_BASE As String = "（起点）"
Public Const OP_EXPR As String = "式（そのまま）"
Public Const OP_LIST As String = "等しい,等しくない,より小さい,以下,より大きい,以上,含む,含まない,で始まる,で終わる,あいまい（* ?）,範囲,いずれか,いずれでもない,空,空でない,式（そのまま）"
Public Const CONN_LIST As String = "AND,OR"

'==============================================================================
' 表の位置
'==============================================================================
Private Function IsMark(ByVal s As String) As Boolean
    Select Case s
        Case QC_COLS_MARK, QC_GROUP_MARK, QC_COND_MARK, QC_SORT_MARK, QC_JOIN_MARK: IsMark = True
    End Select
End Function

' A 列の見出しの行（見出し → 行）。A 列はまとめて読む
Private Function MarkRows(ByVal ws As Worksheet) As Object
    Dim d As Object, v As Variant, r As Long, n As Long, s As String
    Set d = NewDict()
    Set MarkRows = d
    n = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    If n < 2 Then Exit Function
    v = ws.Range(ws.Cells(1, 1), ws.Cells(n, 1)).Value
    For r = 1 To n
        If Not IsError(v(r, 1)) Then
            s = CStr(v(r, 1))
            If IsMark(s) Then
                If Not d.Exists(s) Then d(s) = r
            End If
        End If
    Next
End Function

Public Function FindCondMark(ByVal ws As Worksheet, ByVal mark As String) As Long
    Dim d As Object
    Set d = MarkRows(ws)
    If d.Exists(mark) Then FindCondMark = d(mark)
End Function

' 入力欄の行か（色が付いているか、何か書いてある）
Private Function IsEntryRow(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    Dim clr As Long
    clr = ws.Cells(r, 1).Interior.Color
    If clr = CLR_INPUT Or clr = CLR_ERROR Then IsEntryRow = True: Exit Function
    IsEntryRow = Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, 1), ws.Cells(r, QC_COL_LAST))) > 0
End Function

' 見出し mark の表の行（first～last。行がなければ last < first）。見出しがなければ False
'   次の見出しの手前まで（間の空き行は入れない）。下に見出しがなければ、入力欄の行が続くところまで
Public Function SectionRows(ByVal ws As Worksheet, ByVal mark As String, ByRef first As Long, ByRef last As Long) As Boolean
    Dim d As Object, m As Long, nxt As Long, k As Variant, r As Long
    Set d = MarkRows(ws)
    If Not d.Exists(mark) Then Exit Function
    m = d(mark)
    first = m + 2
    For Each k In d.Keys
        If d(k) > m And (nxt = 0 Or d(k) < nxt) Then nxt = d(k)
    Next
    If nxt > 0 Then
        last = nxt - 1
        Do While last >= first
            If IsEntryRow(ws, last) Then Exit Do
            last = last - 1
        Loop
    Else
        r = first
        Do While IsEntryRow(ws, r) And r < first + 5000
            r = r + 1
        Loop
        last = r - 1
    End If
    SectionRows = True
End Function

' グループの表の行（gFirst～gLast）と条件の表の行（cFirst～cLast）。見出しがなければ False
Public Function CondTableRows(ByVal ws As Worksheet, ByRef gFirst As Long, ByRef gLast As Long, _
                              ByRef cFirst As Long, ByRef cLast As Long) As Boolean
    If Not SectionRows(ws, QC_GROUP_MARK, gFirst, gLast) Then Exit Function
    If Not SectionRows(ws, QC_COND_MARK, cFirst, cLast) Then Exit Function
    CondTableRows = True
End Function

' 結合の表の行（jFirst～jLast。行がなければ jLast < jFirst）。見出しがなければ False
Public Function JoinTableRows(ByVal ws As Worksheet, ByRef jFirst As Long, ByRef jLast As Long) As Boolean
    Dim jm As Long, r As Long
    jm = FindCondMark(ws, QC_JOIN_MARK)
    If jm = 0 Then Exit Function
    jFirst = jm + 2
    r = jFirst
    Do While Len(CellStr(ws.Cells(r, 1).Value)) > 0 And r < jFirst + 1000
        r = r + 1
    Loop
    jLast = r - 1
    JoinTableRows = True
End Function

'==============================================================================
' 表を作る（CreateQuerySheet から）
'   cols  : Array(列, 表示名, 集計, メモ)
'   groups: Array(グループ, つなぎ方, 否定, メモ)　conds: Array(グループ, 列, 比べ方, 値, 値（まで）, メモ)
'   sorts : Array(列, 向き, メモ)
'   joins : Array(テーブル, ON)（前に選んだ結合。次の［実行］で書き直す）
'==============================================================================
Public Sub WriteQueryTables(ByVal ws As Worksheet, ByVal top As Long, ByVal cols As Collection, ByVal groups As Collection, _
                            ByVal conds As Collection, ByVal sorts As Collection, ByVal joins As Collection)
    Dim nL As Long, nG As Long, nC As Long, nS As Long, r As Long, a As Variant, hasRoot As Boolean, k As Long
    Dim gm As Long, cm As Long, sm As Long, jm As Long, nJ As Long

    ' ［列］
    If Not cols Is Nothing Then nL = cols.Count + 3
    If nL < 8 Then nL = 8
    MarkRow ws, top, QC_COLS_MARK
    HeadRow ws, top + 1, Array("表示名", "列（テーブル.列 か式）", "集計", "", "", "メモ")
    FormatColRows ws, top + 2, top + 1 + nL
    r = top + 2
    If Not cols Is Nothing Then
        For Each a In cols
            ws.Cells(r, 1).Value = CStr(a(1))
            ws.Cells(r, 2).Value = CStr(a(0))
            ws.Cells(r, 3).Value = CStr(a(2))
            ws.Cells(r, 6).Value = CStr(a(3))
            r = r + 1
        Next
    End If

    ' ［結合］（前に選んだ結合。次の［実行］で書き直す）
    jm = top + 2 + nL + 1
    WriteJoinHead ws, jm
    nJ = 0
    r = jm + 2
    If Not joins Is Nothing Then
        For Each a In joins
            If Len(CStr(a(0))) > 0 Then
                ws.Cells(r, 1).Value = "'" & CStr(a(0))
                ws.Cells(r, 4).Value = "'" & CStr(a(1))
                FormatJoinRow ws, r, Len(CStr(a(1))) > 0
                r = r + 1
                nJ = nJ + 1
            End If
        Next
    End If
    If nJ = 0 Then FormatJoinRow ws, r, False: nJ = 1        ' 空の 1 行（［実行］で書き出す）

    ' ［グループ］
    If Not groups Is Nothing Then
        For Each a In groups
            If NormGroup(CStr(a(0))) = QC_ROOT Then hasRoot = True
        Next
        nG = groups.Count
    End If
    If Not hasRoot Then nG = nG + 1
    If nG < 3 Then nG = 3
    gm = jm + 2 + nJ + 1
    MarkRow ws, gm, QC_GROUP_MARK
    HeadRow ws, gm + 1, Array("グループ", "つなぎ方", "否定", "", "", "メモ")
    FormatGroupRows ws, gm + 2, gm + 1 + nG
    r = gm + 2
    If Not hasRoot Then
        ws.Cells(r, 1).Value = QC_ROOT
        ws.Cells(r, 2).Value = "AND"
        r = r + 1
    End If
    If Not groups Is Nothing Then
        For Each a In groups
            ws.Cells(r, 1).Value = CStr(a(0))
            ws.Cells(r, 2).Value = CStr(a(1))
            ws.Cells(r, 3).Value = CStr(a(2))
            ws.Cells(r, 6).Value = CStr(a(3))
            r = r + 1
        Next
    End If

    ' ［条件］
    If Not conds Is Nothing Then nC = conds.Count + 3
    If nC < 8 Then nC = 8
    cm = gm + 2 + nG + 1
    MarkRow ws, cm, QC_COND_MARK
    HeadRow ws, cm + 1, Array("グループ", "列", "比べ方", "値", "値（まで）", "メモ")
    FormatCondRows ws, cm + 2, cm + 1 + nC
    r = cm + 2
    If Not conds Is Nothing Then
        For Each a In conds
            For k = 0 To 5
                ws.Cells(r, 1 + k).Value = CStr(a(k))
            Next
            r = r + 1
        Next
    End If

    ' ［並べ替え］
    If Not sorts Is Nothing Then nS = sorts.Count + 1
    If nS < 3 Then nS = 3
    sm = cm + 2 + nC + 1
    MarkRow ws, sm, QC_SORT_MARK
    HeadRow ws, sm + 1, Array("向き", "列（テーブル.列・表示名・式）", "", "", "", "メモ")
    FormatSortRows ws, sm + 2, sm + 1 + nS
    r = sm + 2
    If Not sorts Is Nothing Then
        For Each a In sorts
            ws.Cells(r, 1).Value = CStr(a(1))
            ws.Cells(r, 2).Value = CStr(a(0))
            ws.Cells(r, 6).Value = CStr(a(2))
            r = r + 1
        Next
    End If

    PlaceCondButtons ws
End Sub

Private Sub WriteJoinHead(ByVal ws As Worksheet, ByVal jm As Long)
    MarkRow ws, jm, QC_JOIN_MARK
    With ws.Cells(jm, 2)
        .Value = "［実行］のたびに、使った結合を書き出します。候補が 2 つ以上あるときは ON のセルで選べます"
        .Font.Size = 8
        .Font.Color = RGB(128, 128, 128)
    End With
    HeadRow ws, jm + 1, Array("テーブル", "つなぐ相手", "結合の種類", "ON（つなぐ列）", "", "メモ")
End Sub

Private Sub FormatJoinRow(ByVal ws As Worksheet, ByVal r As Long, ByVal choosable As Boolean)
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, QC_COL_LAST))
        .NumberFormat = "@"
        .Interior.Color = CLR_HINT
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(220, 220, 220)
        .Font.Size = 9
    End With
    If choosable Then ws.Cells(r, 4).Interior.Color = CLR_INPUT
End Sub

' ［結合］の表を、今回使った結合で書き直す（BuildQuerySql から）
'   rows: Dictionary(table, parent, kind, label, cands（ON の候補の Collection）, note)
Public Sub WriteJoinTable(ByVal ws As Worksheet, ByVal rows As Collection)
    Dim d As Object, jm As Long, nxt As Long, k As Variant, f As Long, l As Long, cur As Long, need As Long
    Dim last As Long, x As Long, r As Long, it As Variant, lst As String, c As Variant, okList As Boolean
    Set d = MarkRows(ws)
    If d.Exists(QC_JOIN_MARK) Then
        jm = d(QC_JOIN_MARK)
    Else
        ' 表がなければ［列］の下に作る
        If Not SectionRows(ws, QC_COLS_MARK, f, l) Then Exit Sub
        If l < f Then l = f
        jm = l + 2
        ws.Range(ws.Cells(jm, 1), ws.Cells(jm + 2, QC_COL_LAST)).Insert Shift:=xlShiftDown
        ws.Range(ws.Cells(jm, 1), ws.Cells(jm + 2, QC_COL_LAST)).Clear
        WriteJoinHead ws, jm
        Set d = MarkRows(ws)
    End If
    For Each k In d.Keys
        If d(k) > jm And (nxt = 0 Or d(k) < nxt) Then nxt = d(k)
    Next
    need = rows.Count
    If nxt > 0 Then
        ' 行の数を合わせる（左の A～F だけをずらす。間の 1 行の空きは残す）
        cur = nxt - jm - 3
        If cur < 0 Then cur = 0
        If need > cur Then
            ws.Range(ws.Cells(jm + 2 + cur, 1), ws.Cells(jm + 1 + need, QC_COL_LAST)).Insert Shift:=xlShiftDown
        ElseIf need < cur Then
            ws.Range(ws.Cells(jm + 2 + need, 1), ws.Cells(jm + 1 + cur, QC_COL_LAST)).Delete Shift:=xlShiftUp
        End If
        last = jm + 1 + need
    Else
        last = jm + 2
        For k = 1 To QC_COL_LAST
            x = ws.Cells(ws.Rows.Count, k).End(xlUp).Row
            If x > last Then last = x
        Next
    End If
    With ws.Range(ws.Cells(jm + 2, 1), ws.Cells(last, QC_COL_LAST))
        .Validation.Delete
        .Clear
        .Font.Name = "Meiryo UI"
        .Font.Size = 10
    End With
    r = jm + 2
    For Each it In rows
        ws.Cells(r, 1).Value = "'" & it("table")
        ws.Cells(r, 2).Value = "'" & it("parent")
        ws.Cells(r, 3).Value = it("kind")
        ws.Cells(r, 4).Value = "'" & it("label")
        ws.Cells(r, 6).Value = it("note")
        FormatJoinRow ws, r, it("cands").Count > 1
        If it.Exists("err") Then ws.Cells(r, 4).Interior.Color = CLR_ERROR    ' ここに ON を書いてもらう
        If it("cands").Count > 1 Then
            lst = "": okList = True
            For Each c In it("cands")
                If InStr(c, ",") > 0 Then okList = False
                lst = lst & IIf(Len(lst) > 0, ",", "") & c
            Next
            If okList And Len(lst) <= 255 Then
                With ws.Cells(r, 4).Validation
                    .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=lst
                    .InputTitle = "ON（つなぐ列）"
                    .InputMessage = "候補から選ぶか、「表.列 = 表.列」と書けます。次の［実行］から使います。"
                    .ShowInput = True
                End With
            End If
        End If
        r = r + 1
    Next
    PlaceCondButtons ws
End Sub

' ［結合］の表で選んである ON（テーブル名の小文字 → 「表.列 = 表.列」）
Public Function ReadJoinChoices(ByVal ws As Worksheet) As Object
    Dim d As Object, jF As Long, jL As Long, r As Long, t As String, lbl As String
    Set d = NewDict()
    Set ReadJoinChoices = d
    If Not JoinTableRows(ws, jF, jL) Then Exit Function
    For r = jF To jL
        t = CellStr(ws.Cells(r, 1).Value)
        lbl = CellStr(ws.Cells(r, 4).Value)
        If Len(t) > 0 And Len(lbl) > 0 Then d(LCase$(t)) = lbl
    Next
End Function

Private Sub MarkRow(ByVal ws As Worksheet, ByVal r As Long, ByVal mark As String)
    ws.Cells(r, 1).Value = mark
    ws.Cells(r, 1).Font.Bold = True
    ws.Rows(r).RowHeight = 22
End Sub

Private Sub HeadRow(ByVal ws As Worksheet, ByVal r As Long, ByVal labels As Variant)
    Dim k As Long
    For k = 0 To UBound(labels)
        ws.Cells(r, 1 + k).Value = labels(k)
    Next
    With ws.Range(ws.Cells(r, 1), ws.Cells(r, QC_COL_LAST))
        .Interior.Color = CLR_LABEL
        .Font.Size = 9
        .Font.Color = RGB(64, 64, 64)
    End With
End Sub

Private Sub FormatEntryRows(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    With ws.Range(ws.Cells(r1, 1), ws.Cells(r2, QC_COL_LAST))
        .NumberFormat = "@"
        .Interior.Color = CLR_INPUT
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(220, 220, 220)
        .Font.Size = 9
        .Validation.Delete
    End With
End Sub

' 列名を書く欄（プルダウンに テーブル.列 の候補。ほかの文字も書ける）
Private Sub ColListValidation(ByVal rg As Range)
    With rg.Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:="=" & NM_COLLIST
        .ShowError = False
    End With
End Sub

Public Sub FormatColRows(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    If r2 < r1 Then Exit Sub
    FormatEntryRows ws, r1, r2
    ws.Range(ws.Cells(r1, 4), ws.Cells(r2, 5)).Interior.Color = CLR_HINT
    ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2)).Font.Bold = True
    ColListValidation ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2))
    ws.Range(ws.Cells(r1, 3), ws.Cells(r2, 3)).Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=AGG_LIST
End Sub

Public Sub FormatGroupRows(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    If r2 < r1 Then Exit Sub
    FormatEntryRows ws, r1, r2
    ws.Range(ws.Cells(r1, 4), ws.Cells(r2, 5)).Interior.Color = CLR_HINT
    ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2)).Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=CONN_LIST
    With ws.Range(ws.Cells(r1, 3), ws.Cells(r2, 3))
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:="○"
        .HorizontalAlignment = xlCenter
    End With
End Sub

Public Sub FormatCondRows(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    If r2 < r1 Then Exit Sub
    FormatEntryRows ws, r1, r2
    ColListValidation ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2))
    With ws.Range(ws.Cells(r1, 3), ws.Cells(r2, 3)).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=OP_LIST
        .ShowError = False          ' = や <> などの記号を書いてもよい
    End With
End Sub

Public Sub FormatSortRows(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    If r2 < r1 Then Exit Sub
    FormatEntryRows ws, r1, r2
    ws.Range(ws.Cells(r1, 3), ws.Cells(r2, 5)).Interior.Color = CLR_HINT
    ws.Range(ws.Cells(r1, 1), ws.Cells(r2, 1)).Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, _
        Formula1:=SORT_ASC & "," & SORT_DESC
    ColListValidation ws.Range(ws.Cells(r1, 2), ws.Cells(r2, 2))
End Sub

' 前のエラーの色を消して、入力欄の色に戻す
Private Sub ResetSectionColors(ByVal ws As Worksheet, ByVal mark As String, ByVal r1 As Long, ByVal r2 As Long)
    Dim r As Long
    For r = r1 To r2
        If IsEntryRow(ws, r) Then
            ws.Range(ws.Cells(r, 1), ws.Cells(r, QC_COL_LAST)).Interior.Color = CLR_INPUT
            Select Case mark
                Case QC_COLS_MARK, QC_GROUP_MARK: ws.Range(ws.Cells(r, 4), ws.Cells(r, 5)).Interior.Color = CLR_HINT
                Case QC_SORT_MARK: ws.Range(ws.Cells(r, 3), ws.Cells(r, 5)).Interior.Color = CLR_HINT
            End Select
        End If
    Next
End Sub

' 見出しの行は高く（ボタンを置く）、ほかの行はふつうの高さに。左の表をずらすと、行の高さは付いてこないため
Private Sub FixMarkHeights(ByVal ws As Worksheet, ByVal d As Object)
    Dim r As Long, lastR As Long, k As Variant, isMark As Object
    Set isMark = NewDict()
    For Each k In d.Keys
        isMark(CStr(d(k))) = True
        If d(k) > lastR Then lastR = d(k)
    Next
    For r = QL_TOP To lastR
        If isMark.Exists(CStr(r)) Then
            If ws.Rows(r).RowHeight <> 22 Then ws.Rows(r).RowHeight = 22
        ElseIf ws.Rows(r).RowHeight = 22 Then
            ws.Rows(r).AutoFit
        End If
    Next
End Sub

' ［列を追加］などを見出しの行に置き直す（ボタンはセルと一緒に動かないので）
Public Sub PlaceCondButtons(ByVal ws As Worksheet)
    Dim i As Long, d As Object, a As String, k As Variant, cap As String, mac As String
    For i = ws.Shapes.Count To 1 Step -1
        a = ShapeAction(ws.Shapes(i))
        If InStr(a, "Excess_AddCondGroup") > 0 Or InStr(a, "Excess_AddCondRow") > 0 Or _
           InStr(a, "Excess_AddQueryColRow") > 0 Or InStr(a, "Excess_AddSortRow") > 0 Then ws.Shapes(i).Delete
    Next
    Set d = MarkRows(ws)
    FixMarkHeights ws, d
    For Each k In d.Keys
        cap = "": mac = ""
        Select Case k
            Case QC_COLS_MARK: cap = "列を追加": mac = "Excess_AddQueryColRow"
            Case QC_GROUP_MARK: cap = "グループを追加": mac = "Excess_AddCondGroup"
            Case QC_COND_MARK: cap = "条件を追加": mac = "Excess_AddCondRow"
            Case QC_SORT_MARK: cap = "並べ替えを追加": mac = "Excess_AddSortRow"
        End Select
        If Len(mac) > 0 Then AddButton ws, cap, mac, ws.Cells(d(k), 2), 96, 0, CLR_BUTTON_SUB
    Next
End Sub

'==============================================================================
' ボタン: 行を足す（左の A～F だけをずらす。右の結果は動かさない）
'==============================================================================
Private Function ActiveQueryWs() As Worksheet
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Function
    If IsQuerySheet(ActiveSheet) Then Set ActiveQueryWs = ActiveSheet
End Function

Public Sub Excess_AddQueryColRow()
    If ActiveQueryWs() Is Nothing Then Exit Sub
    AddSectionRowsCore ActiveSheet, QC_COLS_MARK, 3
End Sub

Public Sub Excess_AddCondGroup()
    If ActiveQueryWs() Is Nothing Then Exit Sub
    AddCondGroupCore ActiveSheet
End Sub

Public Sub Excess_AddCondRow()
    If ActiveQueryWs() Is Nothing Then Exit Sub
    AddCondRowCore ActiveSheet
End Sub

Public Sub Excess_AddSortRow()
    If ActiveQueryWs() Is Nothing Then Exit Sub
    AddSectionRowsCore ActiveSheet, QC_SORT_MARK, 2
End Sub

Public Sub AddCondGroupCore(ByVal ws As Worksheet)
    AddSectionRowsCore ws, QC_GROUP_MARK, 1
End Sub

Public Sub AddCondRowCore(ByVal ws As Worksheet, Optional ByVal n As Long = 5)
    AddSectionRowsCore ws, QC_COND_MARK, n
End Sub

' 表の最後の行の下に n 行入れる（下の表は押し下げる）
Public Sub AddSectionRowsCore(ByVal ws As Worksheet, ByVal mark As String, ByVal n As Long)
    Dim f As Long, l As Long
    If Not SectionRows(ws, mark, f, l) Then Exit Sub
    ws.Range(ws.Cells(l + 1, 1), ws.Cells(l + n, QC_COL_LAST)).Insert Shift:=xlShiftDown
    Select Case mark
        Case QC_COLS_MARK: FormatColRows ws, l + 1, l + n
        Case QC_GROUP_MARK: FormatGroupRows ws, l + 1, l + n
        Case QC_COND_MARK: FormatCondRows ws, l + 1, l + n
        Case QC_SORT_MARK: FormatSortRows ws, l + 1, l + n
    End Select
    PlaceCondButtons ws
    ws.Cells(l + 1, 1).Select
End Sub

'==============================================================================
' ［列］と［並べ替え］を読む
'   列     : Collection of Dictionary(pos, row, src, label, agg)
'   並べ替え: Collection of Dictionary(col, dir（"" か "DESC"）, row)
'==============================================================================
Public Function ReadQueryGrid(ByVal ws As Worksheet, ByRef errs As Collection) As Collection
    Dim out As New Collection, f As Long, l As Long, r As Long, it As Object, p As String, emsg As String
    Set ReadQueryGrid = out
    If Not SectionRows(ws, QC_COLS_MARK, f, l) Then Exit Function
    ResetSectionColors ws, QC_COLS_MARK, f, l
    For r = f To l
        Set it = NewDict()
        it("row") = r
        it("pos") = "列（" & r & " 行目）"
        it("label") = CellStr(ws.Cells(r, 1).Value)
        it("src") = CellStr(ws.Cells(r, 2).Value)
        it("agg") = CellStr(ws.Cells(r, 3).Value)
        If Len(it("src") & it("label") & it("agg")) > 0 Then
            emsg = ""
            If Len(it("src")) = 0 Then
                emsg = "「列」が空です"
            ElseIf Len(it("agg")) > 0 And InStr("," & AGG_LIST & ",", "," & it("agg") & ",") = 0 Then
                emsg = "集計「" & it("agg") & "」はわかりません（" & AGG_LIST & "）"
            ElseIf Len(it("label")) > 0 Then
                p = NameProblem(it("label"))
                If Len(p) > 0 Then emsg = "表示名: " & p
            End If
            If Len(emsg) > 0 Then
                CondError ws, errs, r, it("pos") & ": " & emsg
            Else
                out.Add it
            End If
        End If
    Next
End Function

Public Function ReadQuerySorts(ByVal ws As Worksheet, ByRef errs As Collection) As Collection
    Dim out As New Collection, f As Long, l As Long, r As Long, so As Object, dirn As String
    Set ReadQuerySorts = out
    If Not SectionRows(ws, QC_SORT_MARK, f, l) Then Exit Function
    ResetSectionColors ws, QC_SORT_MARK, f, l
    For r = f To l
        dirn = CellStr(ws.Cells(r, 1).Value)
        If Len(dirn & CellStr(ws.Cells(r, 2).Value)) > 0 Then
            Set so = NewDict()
            so("row") = r
            so("col") = CellStr(ws.Cells(r, 2).Value)
            If Len(so("col")) = 0 Then
                CondError ws, errs, r, "並べ替え（" & r & " 行目）: 列を書いてください"
            ElseIf Len(dirn) > 0 And dirn <> SORT_ASC And dirn <> SORT_DESC Then
                CondError ws, errs, r, "並べ替え（" & r & " 行目）: 向きは「昇順」か「降順」です"
            Else
                so("dir") = IIf(dirn = SORT_DESC, "DESC", "")
                out.Add so
            End If
        End If
    Next
End Function

'==============================================================================
' 読む
'   返す Dictionary:
'     groups: 名前 → Dictionary(conn, neg, row)
'     conds : Collection of Dictionary(group, col, op, v1, v2, row)
'     ws    : シート（エラーの色付けに使う）
'     joins : ［結合］の表で選んである ON（テーブル名の小文字 → ON）
'     sorts : ［並べ替え］の行（ReadQuerySorts）
'==============================================================================
Public Function ReadQueryConds(ByVal ws As Worksheet, ByRef errs As Collection) As Object
    Dim d As Object, groups As Object, conds As New Collection, g As Object, c As Object
    Dim gF As Long, gL As Long, cF As Long, cL As Long, r As Long, nm As String, cn_ As String, emsg As String

    Set d = NewDict()
    Set groups = NewDict()
    Set d("groups") = groups
    Set d("conds") = conds
    Set d("ws") = ws
    Set d("joins") = ReadJoinChoices(ws)
    Set d("sorts") = ReadQuerySorts(ws, errs)
    Set ReadQueryConds = d
    If Not CondTableRows(ws, gF, gL, cF, cL) Then Exit Function

    ' 前のエラーの色を消す
    ResetSectionColors ws, QC_GROUP_MARK, gF, gL
    ResetSectionColors ws, QC_COND_MARK, cF, cL

    For r = gF To gL
        If Len(CellStr(ws.Cells(r, 1).Value) & CellStr(ws.Cells(r, 2).Value) & CellStr(ws.Cells(r, 3).Value)) > 0 Then
            emsg = ""
            nm = NormGroup(CellStr(ws.Cells(r, 1).Value))
            cn_ = NormConn(CellStr(ws.Cells(r, 2).Value))
            If Len(cn_) = 0 Then
                emsg = "つなぎ方は AND か OR です"
            ElseIf groups.Exists(nm) Then
                emsg = "グループ「" & nm & "」が 2 回書いてあります"
            ElseIf Right$(nm, 1) = "-" Or InStr(nm, "--") > 0 Then
                emsg = "グループの名前「" & nm & "」の区切り（-）の位置がおかしいです"
            End If
            If Len(emsg) > 0 Then
                CondError ws, errs, r, "グループ（" & r & " 行目）: " & emsg
            Else
                Set g = NewDict()
                g("conn") = cn_
                g("neg") = IsFlag(ws.Cells(r, 3).Value)
                g("row") = r
                Set groups(nm) = g
            End If
        End If
    Next

    For r = cF To cL
        If Len(CellStr(ws.Cells(r, 1).Value) & CellStr(ws.Cells(r, 2).Value) & CellStr(ws.Cells(r, 3).Value) & _
               CellStr(ws.Cells(r, 4).Value) & CellStr(ws.Cells(r, 5).Value)) > 0 Then
            Set c = NewDict()
            c("group") = NormGroup(CellStr(ws.Cells(r, 1).Value))
            c("col") = CellStr(ws.Cells(r, 2).Value)
            c("op") = NormOp(CellStr(ws.Cells(r, 3).Value))
            c("v1") = CellText(ws.Cells(r, 4).Value)
            c("v2") = CellText(ws.Cells(r, 5).Value)
            c("row") = r
            emsg = ""
            If Len(c("op")) = 0 Then
                If Len(CellStr(ws.Cells(r, 3).Value)) = 0 Then
                    emsg = "比べ方を選んでください"
                Else
                    emsg = "比べ方「" & CellStr(ws.Cells(r, 3).Value) & "」はわかりません"
                End If
            ElseIf Len(c("col")) = 0 And c("op") <> OP_EXPR Then
                emsg = "列を書いてください（テーブル.列 か、［列］の表示名）"
            ElseIf Len(c("v1")) = 0 And c("op") <> "空" And c("op") <> "空でない" Then
                emsg = "値を書いてください"
            ElseIf c("op") = "範囲" And Len(c("v2")) = 0 Then
                emsg = "範囲は「値」と「値（まで）」の両方を書いてください"
            ElseIf Right$(c("group"), 1) = "-" Or InStr(c("group"), "--") > 0 Then
                emsg = "グループの名前「" & c("group") & "」の区切り（-）の位置がおかしいです"
            End If
            If Len(emsg) > 0 Then
                CondError ws, errs, r, "条件（" & r & " 行目）: " & emsg
            Else
                conds.Add c
            End If
        End If
    Next
End Function

' 値のセル（前後の空白だけ取る。改行は残す）
Private Function CellText(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then Exit Function
    CellText = Trim$(CStr(v))
End Function

Public Sub CondError(ByVal ws As Worksheet, ByVal errs As Collection, ByVal r As Long, ByVal msg As String)
    errs.Add msg
    If r > 0 Then ws.Range(ws.Cells(r, 1), ws.Cells(r, QC_COL_LAST)).Interior.Color = CLR_ERROR
End Sub

' グループの名前をそろえる（全角の－も区切り。空・全体は根）
Public Function NormGroup(ByVal s As String) As String
    s = Trim$(s)
    s = Replace(Replace(s, "－", "-"), "‐", "-")
    Do While InStr(s, " -") > 0: s = Replace(s, " -", "-"): Loop
    Do While InStr(s, "- ") > 0: s = Replace(s, "- ", "-"): Loop
    Select Case s
        Case "", QC_ROOT, "(全体)", "全体"
            NormGroup = QC_ROOT
        Case Else
            NormGroup = s
    End Select
End Function

Private Function NormConn(ByVal s As String) As String
    Select Case UCase$(StrConv(Trim$(s), vbNarrow))
        Case "", "AND", "かつ": NormConn = "AND"
        Case "OR", "または": NormConn = "OR"
    End Select
End Function

' 比べ方をそろえる（記号でも書ける）。わからなければ空文字
Public Function NormOp(ByVal s As String) As String
    Dim t As String, v As Variant
    t = Trim$(s)
    Select Case StrConv(t, vbNarrow)
        Case "=", "==": NormOp = "等しい": Exit Function
        Case "<>", "!=", "≠": NormOp = "等しくない": Exit Function
        Case "<": NormOp = "より小さい": Exit Function
        Case "<=", "≦": NormOp = "以下": Exit Function
        Case ">": NormOp = "より大きい": Exit Function
        Case ">=", "≧": NormOp = "以上": Exit Function
    End Select
    If t = "あいまい" Then NormOp = "あいまい（* ?）": Exit Function
    If t = "式" Then NormOp = OP_EXPR: Exit Function
    For Each v In Split(OP_LIST, ",")
        If t = v Then NormOp = t: Exit Function
    Next
End Function

'==============================================================================
' SQL にする
'   BuildQuerySql が各条件に expr（列の式。式（そのまま）で列がなければ空）、
'   kind（text / num / date / bool / guess）、place（W = WHERE / H = HAVING）を入れてから呼ぶ
'==============================================================================
Public Sub CompileConds(ByVal d As Object, ByRef errs As Collection, ByRef whereSql As String, ByRef havingSql As String)
    Dim c As Variant, emsg As String, errCount As Long, nodes As Object, order As New Collection
    Dim g As Variant, nm As String

    whereSql = "": havingSql = ""
    errCount = errs.Count
    For Each c In d("conds")
        emsg = ""
        c("sql") = LeafSql(c, emsg)
        If Len(emsg) > 0 Then CondError d("ws"), errs, c("row"), "条件（" & c("row") & " 行目）: " & emsg
    Next
    If errs.Count > errCount Then Exit Sub

    ' グループの木（条件と、表のグループと、その親たち）
    Set nodes = NewDict()
    AddNode nodes, order, QC_ROOT
    For Each g In d("groups").Keys
        AddNodeWithParents nodes, order, CStr(g)
    Next
    For Each c In d("conds")
        AddNodeWithParents nodes, order, c("group")
    Next
    NodeSql d, order, QC_ROOT, errs, whereSql, havingSql
End Sub

Private Sub AddNode(ByVal nodes As Object, ByVal order As Collection, ByVal nm As String)
    If nodes.Exists(nm) Then Exit Sub
    nodes(nm) = True
    order.Add nm
End Sub

Private Sub AddNodeWithParents(ByVal nodes As Object, ByVal order As Collection, ByVal nm As String)
    If nm <> QC_ROOT Then AddNodeWithParents nodes, order, ParentGroup(nm)
    AddNode nodes, order, nm
End Sub

Public Function ParentGroup(ByVal nm As String) As String
    Dim p As Long
    p = InStrRev(nm, "-")
    If p > 1 Then ParentGroup = Left$(nm, p - 1) Else ParentGroup = QC_ROOT
End Function

' 1 つのグループを SQL にする。w に WHERE の分、h に HAVING の分
'   AND で否定なしなら、WHERE と HAVING に分けて上へ渡せる。OR か否定のときは混ぜられない
Private Sub NodeSql(ByVal d As Object, ByVal order As Collection, ByVal nm As String, ByVal errs As Collection, _
                    ByRef w As String, ByRef h As String)
    Dim conn As String, neg As Boolean, ws_ As New Collection, hs_ As New Collection, c As Variant, child As Variant
    Dim cw As String, ch As String, s As String, r As Long

    conn = "AND"
    If d("groups").Exists(nm) Then
        conn = d("groups")(nm)("conn")
        neg = d("groups")(nm)("neg")
        r = d("groups")(nm)("row")
    End If
    For Each c In d("conds")
        If StrComp(c("group"), nm, vbTextCompare) = 0 Then
            If c("place") = "H" Then hs_.Add c("sql") Else ws_.Add c("sql")
        End If
    Next
    For Each child In order
        If child <> QC_ROOT Then
            If StrComp(ParentGroup(CStr(child)), nm, vbTextCompare) = 0 Then
                cw = "": ch = ""
                NodeSql d, order, CStr(child), errs, cw, ch
                If Len(cw) > 0 Then ws_.Add cw
                If Len(ch) > 0 Then hs_.Add ch
            End If
        End If
    Next

    w = "": h = ""
    If conn = "AND" And Not neg Then
        w = JoinParen(ws_, " AND ")
        h = JoinParen(hs_, " AND ")
        Exit Sub
    End If
    If ws_.Count > 0 And hs_.Count > 0 Then
        CondError d("ws"), errs, r, "グループ「" & nm & "」: 集計した列の条件（HAVING）と集計しない列の条件（WHERE）は、" & _
                                  IIf(neg, "否定", "OR") & "のグループに混ぜられません（別のグループに分けてください）"
        Exit Sub
    End If
    If hs_.Count > 0 Then s = JoinParen(hs_, " " & conn & " ") Else s = JoinParen(ws_, " " & conn & " ")
    If neg And Len(s) > 0 Then s = "NOT (" & s & ")"
    If hs_.Count > 0 Then h = s Else w = s
End Sub

Private Function JoinParen(ByVal items As Collection, ByVal sep As String) As String
    Dim v As Variant, s As String
    If items.Count = 1 Then JoinParen = items(1): Exit Function
    For Each v In items
        If Len(s) > 0 Then s = s & sep
        s = s & "(" & v & ")"
    Next
    JoinParen = s
End Function

' 1 つの条件を SQL にする
Private Function LeafSql(ByVal c As Object, ByRef emsg As String) As String
    Dim e As String, k As String, op As String, v1 As String, v2 As String, s As String, lits As String, v As Variant
    e = c("expr"): k = c("kind"): op = c("op"): v1 = c("v1"): v2 = c("v2")
    Select Case op
        Case "等しい", "等しくない", "より小さい", "以下", "より大きい", "以上"
            s = Lit(v1, k, emsg)
            LeafSql = e & " " & OpSymbol(op) & " " & s
        Case "含む"
            LeafSql = e & " ALike " & SqlStr("%" & EscLike(v1) & "%")
        Case "含まない"
            LeafSql = "NOT (" & e & " ALike " & SqlStr("%" & EscLike(v1) & "%") & ")"
        Case "で始まる"
            LeafSql = e & " ALike " & SqlStr(EscLike(v1) & "%")
        Case "で終わる"
            LeafSql = e & " ALike " & SqlStr("%" & EscLike(v1))
        Case "あいまい（* ?）"
            LeafSql = e & " ALike " & SqlStr(WildPattern(v1))
        Case "範囲"
            LeafSql = e & " Between " & Lit(v1, k, emsg) & " And " & Lit(v2, k, emsg)
        Case "いずれか", "いずれでもない"
            For Each v In SplitValues(v1)
                If Len(lits) > 0 Then lits = lits & ", "
                lits = lits & Lit(CStr(v), k, emsg)
                If Len(emsg) > 0 Then Exit Function     ' 型に合わない値（「…は数値ではありません」など）をそのまま知らせる
            Next
            If Len(lits) = 0 Then emsg = "値がありません（1 つでもかまいません。いくつか書くときはカンマか改行で区切ります）": Exit Function
            LeafSql = e & IIf(op = "いずれか", " In (", " Not In (") & lits & ")"
        Case "空"
            If k = "text" Then LeafSql = "(" & e & " Is Null Or " & e & " = '')" Else LeafSql = e & " Is Null"
        Case "空でない"
            If k = "text" Then LeafSql = "(" & e & " Is Not Null And " & e & " <> '')" Else LeafSql = e & " Is Not Null"
        Case OP_EXPR
            If Len(e) > 0 Then LeafSql = e & " " & v1 Else LeafSql = v1
    End Select
End Function

Private Function OpSymbol(ByVal op As String) As String
    Select Case op
        Case "等しい": OpSymbol = "="
        Case "等しくない": OpSymbol = "<>"
        Case "より小さい": OpSymbol = "<"
        Case "以下": OpSymbol = "<="
        Case "より大きい": OpSymbol = ">"
        Case "以上": OpSymbol = ">="
    End Select
End Function

' 値を、列の型に合わせた SQL の値にする（文字は '' で囲む。セルの文字を SQL として使わない）
Private Function Lit(ByVal v As String, ByVal kind As String, ByRef emsg As String) As String
    Dim t As String
    t = Trim$(v)
    If kind = "guess" Then
        If IsNumeric(t) And InStr(t, ",") = 0 Then
            kind = "num"
        ElseIf IsDate(t) And (InStr(t, "/") > 0 Or InStr(t, "-") > 0 Or InStr(t, "年") > 0) Then
            kind = "date"
        Else
            kind = "text"
        End If
    End If
    Select Case kind
        Case "num"
            If IsNumeric(t) Then
                Lit = Trim$(Str$(CDbl(t)))
            Else
                emsg = "「" & t & "」は数値ではありません"
            End If
        Case "date"
            If IsDate(t) Then
                Lit = DateLiteral(CDate(t))
            Else
                emsg = "「" & t & "」は日付として読めません"
            End If
        Case "bool"
            Lit = IIf(IsFlag(t), "True", "False")
        Case Else
            Lit = SqlStr(v)
    End Select
End Function

' ALike の % _ [ を、ふつうの文字として扱うように囲む
Private Function EscLike(ByVal s As String) As String
    s = Replace(s, "[", "[[]")
    s = Replace(s, "%", "[%]")
    s = Replace(s, "_", "[_]")
    EscLike = s
End Function

' * ? のワイルドカードを ALike の % _ にする（もとの % _ [ はふつうの文字）
Private Function WildPattern(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case "*": out = out & "%"
            Case "?", "？": out = out & "_"
            Case "＊": out = out & "%"
            Case "%", "_", "[": out = out & "[" & ch & "]"
            Case Else: out = out & ch
        End Select
    Next
    WildPattern = out
End Function

' 「いずれか」の値: 改行があれば改行で、なければカンマ（、も可）で分ける
Private Function SplitValues(ByVal s As String) As Collection
    Dim c As New Collection, v As Variant, parts As Variant
    s = Replace(s, vbCr, "")
    If InStr(s, vbLf) > 0 Then
        parts = Split(s, vbLf)
    Else
        parts = Split(Replace(s, "、", ","), ",")
    End If
    For Each v In parts
        If Len(Trim$(v)) > 0 Then c.Add Trim$(v)
    Next
    Set SplitValues = c
End Function

' 列の情報（GetColumnInfos の 1 件）から、値の扱い
Public Function KindOfInfo(ByVal info As Object) As String
    If info Is Nothing Then KindOfInfo = "guess": Exit Function
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar, adGUID: KindOfInfo = "text"
        Case adDate, 133, 134, 135: KindOfInfo = "date"
        Case adBoolean: KindOfInfo = "bool"
        Case adSmallInt, adInteger, adSingle, adDouble, adCurrency, adUnsignedTinyInt, adNumeric, 14, 20, 3: KindOfInfo = "num"
        Case Else: KindOfInfo = "text"
    End Select
End Function

'==============================================================================
' 前の形（デザインの「条件」の行）の条件を、新しい条件の行にする
'   src: 列（テーブル.列 か式）、label: 表示名、agg: 集計、cond: 前の条件の文字
'   返す: Array(グループ, 列, 比べ方, 値, 値（まで）, メモ)
'==============================================================================
Public Function MigrateOldCond(ByVal src As String, ByVal label As String, ByVal agg As String, ByVal cond As String) As Variant
    Dim c As String, u As String, col As String, tn As String, cn_ As String, op As String, rest As String, v As String, k As Variant
    Const MEMO As String = "前の形の条件から移しました"
    c = Trim$(cond)
    u = UCase$(c)
    ' どの列への条件か（集計した列は表示名で指す＝HAVING のまま）
    If Len(agg) > 0 And agg <> AGG_GROUP Then
        If Len(label) > 0 Then
            col = label
        ElseIf ParseTableCol(src, tn, cn_) Then
            col = cn_ & "の" & agg
        End If
    ElseIf ParseTableCol(src, tn, cn_) Then
        col = src
    Else
        col = label
    End If
    If Len(col) = 0 Then
        MigrateOldCond = Array("", "", OP_EXPR, "(" & src & ") " & c, "", MEMO)
        Exit Function
    End If

    For Each k In Array("<>", "<=", ">=", "=", "<", ">")
        If Left$(c, Len(k)) = k Then
            op = NormOp(CStr(k))
            rest = Trim$(Mid$(c, Len(k) + 1))
            If UnquoteLiteral(rest, v) Then
                MigrateOldCond = Array("", col, op, v, "", MEMO)
            Else
                MigrateOldCond = Array("", col, OP_EXPR, c, "", MEMO)
            End If
            Exit Function
        End If
    Next
    If Left$(u, 5) = "LIKE " Then
        If UnquoteLiteral(Trim$(Mid$(c, 6)), v) Then
            MigrateOldCond = Array("", col, "あいまい（* ?）", v, "", MEMO)
            Exit Function
        End If
    End If
    For Each k In Array("IN ", "IN(", "BETWEEN ", "IS ", "NOT ", "LIKE ")
        If Left$(u, Len(k)) = k Then
            MigrateOldCond = Array("", col, OP_EXPR, c, "", MEMO)
            Exit Function
        End If
    Next
    If InStr(c, "*") > 0 Or InStr(c, "?") > 0 Then
        MigrateOldCond = Array("", col, "あいまい（* ?）", c, "", MEMO)
    Else
        MigrateOldCond = Array("", col, "等しい", c, "", MEMO)
    End If
End Function

' 'abc'（'' は ' に）、数値、#日付# なら True で中身を返す
Private Function UnquoteLiteral(ByVal s As String, ByRef v As String) As Boolean
    Dim inner As String
    s = Trim$(s)
    If Len(s) >= 2 And Left$(s, 1) = "'" And Right$(s, 1) = "'" Then
        inner = Mid$(s, 2, Len(s) - 2)
        If InStr(Replace(inner, "''", ""), "'") > 0 Then Exit Function
        v = Replace(inner, "''", "'")
        UnquoteLiteral = True
    ElseIf Len(s) >= 2 And Left$(s, 1) = "#" And Right$(s, 1) = "#" Then
        v = Mid$(s, 2, Len(s) - 2)
        UnquoteLiteral = IsDate(v)
    ElseIf IsNumeric(s) And Len(s) > 0 Then
        v = s
        UnquoteLiteral = True
    End If
End Function
