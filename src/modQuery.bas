Attribute VB_Name = "modQuery"
'==============================================================================
' Excess - クエリのシート（Q_クエリ名）と、結果を出す別シート（R_クエリ名）
'
'   左（A～F 列）が条件、右（H 列が見出し、I 列から）がデザインと結果。
'   条件は下へ伸び、結果も下へ伸びる。左右で行を共有するので、Q_ シートの
'   結果にはオートフィルターを付けない（絞って眺めたいときは［結果を別シートに］。
'   R_ シートでは結果を Excel のテーブルにする）。
'
'   右のデザイン（Access のデザイングリッドと同じく、シートの 1 列が結果の 1 列）:
'        5 ［列］ / 6 列 / 7 表示名 / 8 集計 / 9 並べ替え / 10 並べ順 / 11 非表示 / 12 メモ
'        13 DB の SQL（DB だけのクエリのとき） / 14 結果の見出し / 15～ 結果
'   ウィンドウ枠は結果の見出しまで（1～14 行と A～H 列）を固定する。
'   左の条件は modQueryCond（［グループ］と［条件］の 2 つの表）。
'   「テーブル.列」を並べると、テーブル同士のリレーション（外部キー）をたどって
'   LEFT JOIN を自動で組み立てる（条件だけに出てくるテーブルも結合に入れる）。
'
'   SQL と各列の元（テーブル.列）は、非表示のシート「_クエリ情報」にしまう（下の SH_QINFO）。
'==============================================================================
Option Explicit

Public Const QG_MARK As Long = 5        ' ［列］の見出し（左の［グループ］と同じ行）
Public Const QG_SRC As Long = 6
Public Const QG_LABEL As Long = 7
Public Const QG_AGG As Long = 8
Public Const QG_SORT As Long = 9
Public Const QG_SORTNO As Long = 10
Public Const QG_HIDE As Long = 11
Public Const QG_NOTE As Long = 12
Public Const QG_HEADCOL As Long = 8      ' H: デザインの見出し
Public Const QG_COL0 As Long = 9         ' I: デザインの最初の列
Private Const QG_NCOLS As Long = 30

Public Const AGG_GROUP As String = "グループ化"
Public Const AGG_LIST As String = "グループ化,合計,平均,件数,最大,最小"
Public Const SORT_ASC As String = "昇順"
Public Const SORT_DESC As String = "降順"

Public Const QR_DBSQL_ROW As Long = 13   ' DB のクエリを開いたとき: 戻したデザインの説明か、DB の SQL
Public Const QR_HEAD_ROW As Long = 14
Public Const QR_FIRST_ROW As Long = 15
Public Const QR_COL0 As Long = 9
Private Const QR_MAX_ROWS As Long = 100000

' SQL と各列の元は、非表示のシート「_クエリ情報」に 1 クエリ 1 行でしまう
'   （A 種類 Q/R、B クエリ名、C 列の元、D～ SQL。1 セルに入らない SQL は右のセルへ分ける）。
'   Q_・R_ シートには持たせない: 非表示の列（オートフィルターのあるシートで列を非表示にしてからシートを消すと
'   Excel が落ちる）も、シートのカスタムプロパティ（それのある Q_ シートができた後、modRecordForm の
'   マクロを呼ぶと Excel がときどき落ちる）も使わない
Public Const SH_QINFO As String = "_クエリ情報"
Private Const QI_KIND As Long = 1
Private Const QI_NAME As Long = 2
Private Const QI_SOURCES As Long = 3
Private Const QI_SQL As Long = 4
Private Const QI_CHUNK As Long = 30000
Private Const OLD_META_COL As Long = 300 ' ひとつ前の形で使っていた非表示の列（300 = 列の元、301～ = SQL）

Public Const RESULT_PREFIX As String = "R_"
Public Const RR_HEAD_ROW As Long = 5     ' R_ シートの結果の見出し（A 列から）

Public Const NM_COLLIST As String = "Excess_ColList"

Public Const QDESIGN_TABLE As String = "USysExcessQueries"   ' DB に保存したクエリのデザインを覚えておくテーブル
Private Const GRID_COL_SEP As String = vbFormFeed            ' デザインを文字にするときの行の区切り（Chr(12)）
Private Const GRID_CELL_SEP As String = vbVerticalTab        ' セルの区切り（Chr(11)）
Private Const DESIGN_V2 As String = "EXQ2"                   ' 今の形のデザインの印（印がなければ前の形）

Public Function QuerySheetName(ByVal qn As String) As String
    QuerySheetName = SafeSheetName(QUERY_PREFIX & qn)
End Function

Public Function IsQuerySheet(ByVal ws As Worksheet) As Boolean
    IsQuerySheet = (CStr(ws.Range("A1").Value) = "クエリ" And Left$(ws.Name, Len(QUERY_PREFIX)) = QUERY_PREFIX)
End Function

Public Function SheetQueryName(ByVal ws As Worksheet) As String
    SheetQueryName = CStr(ws.Range("B1").Value)
End Function

Public Function FindQuerySheet(ByVal qn As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsQuerySheet(ws) Then
            If StrComp(SheetQueryName(ws), qn, vbTextCompare) = 0 Then Set FindQuerySheet = ws: Exit Function
        End If
    Next
End Function

' ブックにあるクエリの名前（シートの順）
Public Function GetQuerySheetNames() As Collection
    Dim ws As Worksheet, c As New Collection
    For Each ws In ThisWorkbook.Worksheets
        If IsQuerySheet(ws) Then c.Add SheetQueryName(ws)
    Next
    Set GetQuerySheetNames = c
End Function

Private Function ActiveQuerySheet() As Worksheet
    If TypeName(ActiveSheet) = "Worksheet" Then
        If IsQuerySheet(ActiveSheet) Then Set ActiveQuerySheet = ActiveSheet: Exit Function
    End If
    Notify "クエリのシート（Q_ で始まるシート）で押してください。", vbExclamation
End Function

'--- 結果の別シート（R_） ------------------------------------------------------
Public Function ResultSheetName(ByVal qn As String) As String
    ResultSheetName = SafeSheetName(RESULT_PREFIX & qn)
End Function

Public Function IsResultSheet(ByVal ws As Worksheet) As Boolean
    IsResultSheet = (CStr(ws.Range("A1").Value) = "クエリの結果" And Left$(ws.Name, Len(RESULT_PREFIX)) = RESULT_PREFIX)
End Function

Public Function FindResultSheet(ByVal qn As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IsResultSheet(ws) Then
            If StrComp(CStr(ws.Range("B1").Value), qn, vbTextCompare) = 0 Then Set FindResultSheet = ws: Exit Function
        End If
    Next
End Function

Public Sub DeleteResultSheet(ByVal qn As String)
    Dim ws As Worksheet
    Set ws = FindResultSheet(qn)
    If ws Is Nothing Then Exit Sub
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
    DeleteQueryInfo "R", qn
End Sub

Public Sub RenameResultSheet(ByVal qn As String, ByVal nm As String)
    Dim ws As Worksheet, target As String
    Set ws = FindResultSheet(qn)
    If ws Is Nothing Then Exit Sub
    target = ResultSheetName(nm)
    If StrComp(ws.Name, target, vbTextCompare) <> 0 And GetSheet(target) Is Nothing Then ws.Name = target
    ws.Range("B1").Value = "'" & nm
    RenameQueryInfo "R", qn, nm
End Sub

'--- しまっておく SQL と列の元 -------------------------------------------------
Public Sub PutQueryMeta(ByVal ws As Worksheet, ByVal sql As String, ByVal sources As Collection)
    Dim src As String
    If Not sources Is Nothing Then
        If sources.Count > 0 Then src = JoinCollection(sources, vbLf)
    End If
    WriteQueryInfo ws, src, sql
End Sub

' 前に実行した SQL（DB だけのクエリなら SELECT * FROM [クエリ]）
Public Function QuerySqlOf(ByVal ws As Worksheet) As String
    QuerySqlOf = ReadQueryInfo(ws, QI_SQL)
End Function

' 結果の idx 番目（1 から）の列の元（テーブル.列。集計や式なら空）
Public Function ResultSourceAt(ByVal ws As Worksheet, ByVal idx As Long) As String
    Dim parts As Variant
    parts = Split(ReadQueryInfo(ws, QI_SOURCES), vbLf)
    If idx >= 1 And idx - 1 <= UBound(parts) Then ResultSourceAt = parts(idx - 1)
End Function

'--- 非表示のシート「_クエリ情報」 -----------------------------------------------
Private Function QueryInfoKind(ByVal ws As Worksheet) As String
    If IsResultSheet(ws) Then QueryInfoKind = "R" Else QueryInfoKind = "Q"
End Function

Private Function QueryInfoSheet(ByVal create As Boolean) As Worksheet
    Dim ws As Worksheet, prev As Object
    Set ws = GetSheet(SH_QINFO)
    If ws Is Nothing And create Then
        Set prev = ActiveSheet
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = SH_QINFO
        ws.Range("A1:D1").Value = Array("種類", "クエリ", "列の元", "SQL（長いときは右へ続く）")
        ws.Visible = xlSheetVeryHidden
        If Not prev Is Nothing Then prev.Activate
    End If
    Set QueryInfoSheet = ws
End Function

Private Function QueryInfoRow(ByVal qi As Worksheet, ByVal kind As String, ByVal qn As String) As Long
    Dim r As Long, last As Long
    last = qi.Cells(qi.Rows.Count, QI_NAME).End(xlUp).Row
    For r = 2 To last
        If CStr(qi.Cells(r, QI_KIND).Value) = kind Then
            If StrComp(CStr(qi.Cells(r, QI_NAME).Value), qn, vbTextCompare) = 0 Then QueryInfoRow = r: Exit Function
        End If
    Next
End Function

' ws（Q_ か R_）の行を書き直す。クエリ名は ws の B1
Private Sub WriteQueryInfo(ByVal ws As Worksheet, ByVal sources As String, ByVal sql As String)
    Dim qi As Worksheet, r As Long, kind As String, qn As String, i As Long, c As Long
    kind = QueryInfoKind(ws)
    qn = CStr(ws.Range("B1").Value)
    If Len(qn) = 0 Then Exit Sub
    Set qi = QueryInfoSheet(True)
    r = QueryInfoRow(qi, kind, qn)
    If r = 0 Then r = qi.Cells(qi.Rows.Count, QI_NAME).End(xlUp).Row + 1
    qi.Rows(r).ClearContents
    qi.Cells(r, QI_KIND).Value = kind
    qi.Cells(r, QI_NAME).Value = "'" & qn
    If Len(sources) > 0 Then qi.Cells(r, QI_SOURCES).Value = "'" & sources
    c = QI_SQL
    For i = 1 To Len(sql) Step QI_CHUNK
        qi.Cells(r, c).Value = "'" & Mid$(sql, i, QI_CHUNK)
        c = c + 1
    Next
End Sub

Private Function ReadQueryInfo(ByVal ws As Worksheet, ByVal part As Long) As String
    Dim qi As Worksheet, r As Long, c As Long, s As String, v As String
    Set qi = QueryInfoSheet(False)
    If qi Is Nothing Then Exit Function
    r = QueryInfoRow(qi, QueryInfoKind(ws), CStr(ws.Range("B1").Value))
    If r = 0 Then Exit Function
    If part = QI_SOURCES Then
        ReadQueryInfo = CStr(qi.Cells(r, QI_SOURCES).Value)
    Else
        c = QI_SQL
        Do
            v = CStr(qi.Cells(r, c).Value)
            If Len(v) = 0 Then Exit Do
            s = s & v
            c = c + 1
        Loop
        ReadQueryInfo = s
    End If
End Function

' クエリの名前を変えたとき（kind: Q か R）
Public Sub RenameQueryInfo(ByVal kind As String, ByVal qn As String, ByVal nm As String)
    Dim qi As Worksheet, r As Long
    Set qi = QueryInfoSheet(False)
    If qi Is Nothing Then Exit Sub
    If StrComp(qn, nm, vbTextCompare) <> 0 Then DeleteQueryInfo kind, nm   ' 新しい名前の古い行は捨てる
    r = QueryInfoRow(qi, kind, qn)
    If r > 0 Then qi.Cells(r, QI_NAME).Value = "'" & nm
End Sub

' クエリのシートを消したとき（kind: Q か R）
Public Sub DeleteQueryInfo(ByVal kind As String, ByVal qn As String)
    Dim qi As Worksheet, r As Long
    Set qi = QueryInfoSheet(False)
    If qi Is Nothing Then Exit Sub
    Do
        r = QueryInfoRow(qi, kind, qn)
        If r = 0 Then Exit Do
        qi.Rows(r).Delete
    Loop
End Sub

' 結果の見出しの行と最初の列（Q_ と R_ のシート）
Public Function ResultLayout(ByVal ws As Worksheet, ByRef headRow As Long, ByRef col0 As Long) As Boolean
    If IsQuerySheet(ws) Then
        headRow = QR_HEAD_ROW: col0 = QR_COL0
        ResultLayout = True
    ElseIf IsResultSheet(ws) Then
        headRow = RR_HEAD_ROW: col0 = 1
        ResultLayout = True
    End If
End Function

' Q_ シートの結果を消す（右の結果と列の元。デザイン・条件・SQL は残す）
Public Sub ClearQueryResult(ByVal ws As Worksheet)
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(QR_HEAD_ROW, QG_HEADCOL), ws.Cells(ws.Rows.Count, ws.Columns.Count)).Clear
    ws.Cells(QR_HEAD_ROW, QG_HEADCOL).Value = "結果"
    ws.Cells(QR_HEAD_ROW, QG_HEADCOL).Font.Bold = True
    WriteQueryInfo ws, "", QuerySqlOf(ws)
End Sub

'==============================================================================
' クエリのシートを作る
'   cols  : 列ごとの Array(列, 表示名, 集計, 並べ替え, 並べ順, 非表示, メモ)（Nothing なら空）
'   groups: Array(グループ, つなぎ方, 否定, メモ)
'   conds : Array(グループ, 列, 比べ方, 値, 値（まで）, メモ)
'==============================================================================
Public Function CreateQuerySheet(ByVal qn As String, ByVal cols As Collection, Optional ByVal groups As Collection = Nothing, _
                                 Optional ByVal conds As Collection = Nothing, Optional ByVal sql As String = "", _
                                 Optional ByVal joins As Collection = Nothing) As Worksheet
    Dim ws As Worksheet, labels As Variant, i As Long, x As Single, prev As Object, w As Variant
    Set prev = ActiveSheet
    Set ws = FindQuerySheet(qn)
    If ws Is Nothing Then
        If Not GetSheet(QuerySheetName(qn)) Is Nothing Then Err.Raise vbObjectError + 3002, "Excess", "「" & QuerySheetName(qn) & "」という別のシートがあります。"
        Set ws = EnsureSheet(QuerySheetName(qn))
    End If
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    On Error Resume Next
    ws.Cells.Validation.Delete
    On Error GoTo 0
    ws.Cells.Clear
    ws.Rows.Hidden = False
    ws.Columns.Hidden = False
    ws.Rows.UseStandardHeight = True
    DeleteShapes ws
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(91, 155, 213)
    i = 1
    For Each w In Array(10, 16, 11, 16, 9, 10, 1.5, 9)        ' A～F 条件、G すき間、H 見出し
        ws.Columns(i).ColumnWidth = w
        i = i + 1
    Next
    ws.Range(ws.Columns(QG_COL0), ws.Columns(QG_COL0 + QG_NCOLS)).ColumnWidth = 16

    ws.Range("A1").Value = "クエリ"
    ws.Range("A1").Font.Color = RGB(128, 128, 128)
    ws.Range("A1").Font.Size = 9
    ws.Range("B1").Value = "'" & qn
    ws.Range("B1").Font.Bold = True
    ws.Range("B1").Font.Size = 14
    ws.Rows(1).RowHeight = 26
    ws.Rows(2).RowHeight = 28                 ' 行の高さはボタンを置く前に決める（ボタンはセルと一緒に動かない）

    ws.Range("A3").Value = "［実行］で結果を出します"
    ws.Range("A3").Font.Color = RGB(110, 110, 110)
    ws.Range("A3").Font.Size = 9
    ws.Range("A4").Value = "左で条件、右で列を組みます。右の「列」に「テーブル.列」を並べると、リレーションをたどってテーブルを自動で結合します（使った結合は左下の［結合］に出ます）。" & _
                           "条件の値は列の型に合わせて Excess が SQL にします（文字を ' で囲むなどは要りません）。"
    ws.Range("A4").Font.Size = 8
    ws.Range("A4").Font.Color = RGB(128, 128, 128)

    ' 右: デザイン
    ws.Cells(QG_MARK, QG_HEADCOL).Value = "［列］"
    ws.Cells(QG_MARK, QG_HEADCOL).Font.Bold = True
    labels = Array("列", "表示名", "集計", "並べ替え", "並べ順", "非表示", "メモ")
    For i = 0 To UBound(labels)
        ws.Cells(QG_SRC + i, QG_HEADCOL).Value = labels(i)
    Next
    With ws.Range(ws.Cells(QG_SRC, QG_HEADCOL), ws.Cells(QG_NOTE, QG_HEADCOL))
        .Interior.Color = CLR_LABEL
        .Font.Size = 9
        .Font.Color = RGB(64, 64, 64)
    End With
    ws.Cells(QG_SRC, QG_HEADCOL).Font.Bold = True
    With ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_NOTE, QG_COL0 + QG_NCOLS))
        .NumberFormat = "@"
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(220, 220, 220)
        .Font.Size = 9
    End With
    ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_SRC, QG_COL0 + QG_NCOLS)).Interior.Color = CLR_INPUT
    ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_SRC, QG_COL0 + QG_NCOLS)).Font.Bold = True
    With ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_SRC, QG_COL0 + QG_NCOLS)).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:="=" & NM_COLLIST
        .ShowError = False
    End With
    ws.Range(ws.Cells(QG_AGG, QG_COL0), ws.Cells(QG_AGG, QG_COL0 + QG_NCOLS)).Validation.Add _
        Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=AGG_LIST
    ws.Range(ws.Cells(QG_SORT, QG_COL0), ws.Cells(QG_SORT, QG_COL0 + QG_NCOLS)).Validation.Add _
        Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=SORT_ASC & "," & SORT_DESC
    With ws.Range(ws.Cells(QG_HIDE, QG_COL0), ws.Cells(QG_HIDE, QG_COL0 + QG_NCOLS))
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:="○"
        .HorizontalAlignment = xlCenter
    End With
    If Not cols Is Nothing Then WriteQueryGrid ws, cols

    ' 左: 条件
    WriteCondTables ws, QG_MARK, groups, conds, joins

    ws.Cells(QR_HEAD_ROW, QG_HEADCOL).Value = "結果"
    ws.Cells(QR_HEAD_ROW, QG_HEADCOL).Font.Bold = True
    PutQueryMeta ws, sql, Nothing

    x = PlaceButton(ws, "実行", "Excess_RunQuery", ws.Range("A2"), 70, 2)
    x = PlaceButton(ws, "SQLを見る", "Excess_PreviewQuerySql", ws.Range("A2"), 80, x, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "結果を別シートに", "Excess_QueryToSheet", ws.Range("A2"), 110, x, CLR_BUTTON_SUB)
    If CanCreateTables() Then x = PlaceButton(ws, "DBに保存", "Excess_SaveQueryToDb", ws.Range("A2"), 80, x, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "一覧へ", "Excess_GoList", ws.Range("A2"), 64, x + 10, CLR_BUTTON_SUB)

    ' 上のボタンと左の条件を固定する（結果を右・下へ動かしても条件が見える）
    PlaceCondButtons ws
    ws.Activate
    ApplyQueryFreeze ws
    If Not prev Is Nothing Then
        If Not prev Is ws Then prev.Activate
    End If
    Set CreateQuerySheet = ws
End Function

Private Sub ApplyQueryFreeze(ByVal ws As Worksheet)
    ' 枠の固定は画面のためのもの。画面に出ていない Excel（自動処理）では触らない
    '   （画面のない Excel で枠を固定したシートを消すと、後で Excel が落ちることがあるため）
    If Not Application.Visible Then Exit Sub
    On Error Resume Next
    ActiveWindow.FreezePanes = False
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Cells(QR_FIRST_ROW, QG_COL0).Select       ' 1～14 行（ボタン・デザイン・結果の見出し）と A～H 列を固定
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True
End Sub

' デザインに列を書く
Public Sub WriteQueryGrid(ByVal ws As Worksheet, ByVal cols As Collection)
    Dim i As Long, k As Long, a As Variant
    i = 0
    For Each a In cols
        For k = 0 To QG_NOTE - QG_SRC
            If k <= UBound(a) Then
                If Len(CStr(a(k))) > 0 Then ws.Cells(QG_SRC + k, QG_COL0 + i).Value = CStr(a(k))
            End If
        Next
        i = i + 1
    Next
End Sub

' 前の形（B 列からのデザインに「条件」の行があった）のシートを、今の形に作り直す
Public Sub UpgradeQuerySheet(ByVal ws As Worksheet)
    Dim raw As New Collection, last As Long, r As Long, c As Long, k As Long, a() As Variant, blank As Boolean
    Dim cols As Collection, conds As Collection, sql As String, dbNote As String, qn As String
    If CStr(ws.Cells(5, QG_HEADCOL).Value) = "列" Then UpgradeQuerySheetV2 ws: Exit Sub
    If CStr(ws.Range("A5").Value) <> "列" Or CStr(ws.Range("A10").Value) <> "条件" Then Exit Sub
    qn = SheetQueryName(ws)
    last = 1
    For r = 5 To 12
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > last Then last = c
    Next
    For c = 2 To last
        ReDim a(0 To 7)
        blank = True
        For k = 0 To 7
            a(k) = CellStr(ws.Cells(5 + k, c).Value)
            If Len(a(k)) > 0 Then blank = False
        Next
        If Not blank Then raw.Add a
    Next
    OldColumnsToNew raw, cols, conds
    sql = GetTextFromRow(ws, 14, 1)
    If CStr(ws.Range("A13").Value) = "DB の SQL" Then dbNote = CStr(ws.Range("B13").Value)
    CreateQuerySheet qn, cols, Nothing, conds, sql
    If Len(dbNote) > 0 Then
        ws.Cells(QR_DBSQL_ROW, QG_HEADCOL).Value = "DB の SQL"
        ws.Cells(QR_DBSQL_ROW, QG_COL0).Value = "'" & dbNote
    End If
    ws.Range("A3").Value = "前の形のデザインを、今の形（左に条件、右に列と結果）に直しました。［実行］で結果を出します。"
End Sub

' ひとつ前の形（右のデザインが 5 行目から、見出しなし）のシートを、今の形に作り直す
Private Sub UpgradeQuerySheetV2(ByVal ws As Worksheet)
    Dim cols As New Collection, groups As New Collection, conds As New Collection, a() As Variant
    Dim last As Long, r As Long, c As Long, k As Long, blank As Boolean, gF As Long, gL As Long, cF As Long, cL As Long
    Dim sql As String, dbNote As String, note As String, noteColor As Long, qn As String
    qn = SheetQueryName(ws)
    last = QG_COL0 - 1
    For r = 5 To 11
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > last Then last = c
    Next
    For c = QG_COL0 To last
        ReDim a(0 To 6)
        For k = 0 To 6
            a(k) = CellStr(ws.Cells(5 + k, c).Value)
        Next
        cols.Add a                                 ' 空の列も位置を残す
    Next
    If CondTableRows(ws, gF, gL, cF, cL) Then
        For r = gF To gL
            ReDim a(0 To 3)
            a(0) = CellStr(ws.Cells(r, 1).Value): a(1) = CellStr(ws.Cells(r, 2).Value)
            a(2) = CellStr(ws.Cells(r, 3).Value): a(3) = CellStr(ws.Cells(r, 6).Value)
            If Len(a(0) & a(1) & a(2) & a(3)) > 0 Then groups.Add a
        Next
        For r = cF To cL
            ReDim a(0 To 5)
            blank = True
            For k = 0 To 5
                If IsError(ws.Cells(r, 1 + k).Value) Then a(k) = "" Else a(k) = Trim$(CStr(ws.Cells(r, 1 + k).Value))
                If Len(a(k)) > 0 Then blank = False
            Next
            If Not blank Then conds.Add a
        Next
    End If
    sql = GetTextFromRow(ws, 1, OLD_META_COL + 1)          ' ひとつ前の形は非表示の列にしまっていた
    If CStr(ws.Cells(12, QG_HEADCOL).Value) = "DB の SQL" Then dbNote = CStr(ws.Cells(12, QG_COL0).Value)
    note = CStr(ws.Range("A4").Value)
    noteColor = ws.Range("A4").Font.Color
    CreateQuerySheet qn, cols, groups, conds, sql
    If Len(dbNote) > 0 Then
        ws.Cells(QR_DBSQL_ROW, QG_HEADCOL).Value = "DB の SQL"
        ws.Cells(QR_DBSQL_ROW, QG_HEADCOL).Interior.Color = CLR_LABEL
        ws.Cells(QR_DBSQL_ROW, QG_COL0).Value = "'" & dbNote
        ws.Cells(QR_DBSQL_ROW, QG_COL0).Font.Name = "Consolas"
        ws.Cells(QR_DBSQL_ROW, QG_COL0).Font.Size = 9
        ws.Range("A4").Value = note
        ws.Range("A4").Font.Color = noteColor
    End If
    ws.Range("A3").Value = "シートの配置を直しました。［実行］で結果を出します。"
End Sub

' 前の形の列（Array(列, 表示名, 集計, 並べ替え, 並べ順, 条件, 非表示, メモ)）を、今の形の列と条件に分ける
Private Sub OldColumnsToNew(ByVal raw As Collection, ByRef cols As Collection, ByRef conds As Collection)
    Dim a As Variant
    Set cols = New Collection
    Set conds = New Collection
    For Each a In raw
        cols.Add Array(a(0), a(1), a(2), a(3), a(4), a(6), a(7))
        If Len(a(5)) > 0 Then conds.Add MigrateOldCond(CStr(a(0)), CStr(a(1)), CStr(a(2)), CStr(a(5)))
    Next
End Sub

'==============================================================================
' ボタン
'==============================================================================
Public Sub Excess_RunQuery()
    Dim ws As Worksheet
    Set ws = ActiveQuerySheet()
    If ws Is Nothing Then Exit Sub
    RunQueryNamed SheetQueryName(ws)
End Sub

' デザイン（右）と条件（左）から SQL を作る。どちらも空なら noDesign = True で空文字
Private Function DesignSql(ByVal cn As Object, ByVal ws As Worksheet, ByRef sources As Collection, _
                           ByRef errs As Collection, ByRef noDesign As Boolean) As String
    Dim items As Collection, cd As Object
    noDesign = False
    Set sources = New Collection
    Set items = ReadQueryGrid(ws, errs)
    Set cd = ReadQueryConds(ws, errs)
    If errs.Count > 0 Then Exit Function
    If items.Count = 0 Then
        If cd("conds").Count > 0 Then
            errs.Add "条件はありますが、右のデザインの「列」に テーブル.列 がありません"
        Else
            noDesign = True
        End If
        Exit Function
    End If
    DesignSql = BuildQuerySql(cn, items, cd, sources, errs)
End Function

' クエリを名前で実行して結果を出す（テストからも呼ぶ）
'   シートがなく、DB に同じ名前のクエリがあれば、それを開くシートを作る
Public Function RunQueryNamed(ByVal qn As String) As Boolean
    Dim cn As Object, sql As String, sources As Collection, errs As New Collection, ws As Worksheet, v As Variant, noDesign As Boolean
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    Set ws = FindQuerySheet(qn)
    If ws Is Nothing Then
        For Each v In GetViewNames(cn)
            If StrComp(v, qn, vbTextCompare) = 0 Then
                qn = CStr(v)
                Set ws = SheetFromDbQuery(cn, qn)
            End If
        Next
        If ws Is Nothing Then Err.Raise vbObjectError + 3001, "Excess", "クエリ「" & qn & "」がありません。"
    End If
    UpgradeQuerySheet ws
    sql = DesignSql(cn, ws, sources, errs, noDesign)
    If errs.Count > 0 Then
        CloseConn cn
        EndBusy
        ws.Activate
        Notify "クエリ「" & qn & "」のデザインに問題があります（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Function
    End If
    If noDesign Then
        ' デザインが空なら、前に使った SQL（DB のクエリを開いたときなど）
        sql = QuerySqlOf(ws)
        If Len(sql) = 0 Then
            CloseConn cn
            EndBusy
            ws.Activate
            Notify "クエリ「" & qn & "」に列がありません。右のデザインの「列」の行に テーブル.列 を書いてください。", vbExclamation
            Exit Function
        End If
    End If
    WriteQueryResult cn, ws, qn, sql, sources
    RefreshNavIfShown cn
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

' DB にクエリ（ビュー）を入れる。同じ名前のものがあれば置き換える
Public Sub PutDbQuery(ByVal cn As Object, ByVal qn As String, ByVal sql As String)
    Dim cat As Object, cmd As Object
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    On Error Resume Next
    cat.Views.Delete qn
    cat.Procedures.Delete qn
    Err.Clear
    On Error GoTo 0
    Set cmd = CreateObject("ADODB.Command")
    cmd.CommandText = sql
    cat.Views.Append qn, cmd
End Sub

'==============================================================================
' DB に保存したクエリのデザイン
'   ［DBに保存］のとき、デザイン・グループ・条件と SQL を USysExcessQueries に入れておく。
'   シートのないクエリを開くとき、DB のクエリの SQL が保存したときのままならデザインを戻す。
'   デザインがない（Access で作った）か、SQL が変わっている（Access で直した）ときは、
'   DB の SQL をそのまま実行し、その SQL を 12 行目に見せる。
'==============================================================================
Private Function DesignTableExists(ByVal cn As Object) As Boolean
    Dim rs As Object
    Set rs = cn.OpenSchema(adSchemaTables, Array(Empty, Empty, QDESIGN_TABLE, "TABLE"))
    DesignTableExists = Not rs.EOF
    rs.Close
End Function

Private Function SecSep() As String
    SecSep = ChrW(30)
End Function

' デザイン（右の 5～11 行）・グループ・条件を文字にする（空の列も位置を残す）
Public Function SerializeQueryDesign(ByVal ws As Worksheet) As String
    Dim last As Long, r As Long, c As Long, cells() As String, cols() As String, grid As String
    Dim gF As Long, gL As Long, cF As Long, cL As Long, gtxt As String, ctxt As String, jF As Long, jL As Long, jtxt As String
    last = QG_COL0 - 1
    For r = QG_SRC To QG_NOTE
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > last Then last = c
    Next
    If last >= QG_COL0 Then
        ReDim cols(0 To last - QG_COL0)
        For c = QG_COL0 To last
            ReDim cells(0 To QG_NOTE - QG_SRC)
            For r = QG_SRC To QG_NOTE
                cells(r - QG_SRC) = CellStr(ws.Cells(r, c).Value)
            Next
            cols(c - QG_COL0) = Join(cells, GRID_CELL_SEP)
        Next
        grid = Join(cols, GRID_COL_SEP)
    End If
    If CondTableRows(ws, gF, gL, cF, cL) Then
        gtxt = RowsText(ws, gF, gL, Array(1, 2, 3, 6))
        ctxt = RowsText(ws, cF, cL, Array(1, 2, 3, 4, 5, 6))
    End If
    If JoinTableRows(ws, jF, jL) Then
        If jL >= jF Then jtxt = RowsText(ws, jF, jL, Array(1, 4))     ' 結合: テーブルと ON（選んだつなぎ方）
    End If
    SerializeQueryDesign = DESIGN_V2 & SecSep() & grid & SecSep() & gtxt & SecSep() & ctxt & SecSep() & jtxt
End Function

Private Function RowsText(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal colNos As Variant) As String
    Dim r As Long, k As Long, cells() As String, blank As Boolean, s As String
    For r = r1 To r2
        ReDim cells(0 To UBound(colNos))
        blank = True
        For k = 0 To UBound(colNos)
            If IsError(ws.Cells(r, colNos(k)).Value) Then cells(k) = "" Else cells(k) = Trim$(CStr(ws.Cells(r, colNos(k)).Value))
            If Len(cells(k)) > 0 Then blank = False
        Next
        If Not blank Then
            If Len(s) > 0 Then s = s & GRID_COL_SEP
            s = s & Join(cells, GRID_CELL_SEP)
        End If
    Next
    RowsText = s
End Function

' 文字にしたデザインを、CreateQuerySheet に渡す形にする（前の形なら条件を移す）
Public Sub ParseQueryDesign(ByVal s As String, ByRef cols As Collection, ByRef groups As Collection, ByRef conds As Collection, _
                            Optional ByRef joins As Collection)
    Dim secs As Variant, raw As Collection
    Set cols = New Collection
    Set groups = New Collection
    Set conds = New Collection
    Set joins = New Collection
    If Len(s) = 0 Then Exit Sub
    If Left$(s, Len(DESIGN_V2) + 1) = DESIGN_V2 & SecSep() Then
        secs = Split(s, SecSep())
        Set cols = SplitRows(secs(1), QG_NOTE - QG_SRC + 1)
        If UBound(secs) >= 2 Then Set groups = SplitRows(secs(2), 4)
        If UBound(secs) >= 3 Then Set conds = SplitRows(secs(3), 6)
        If UBound(secs) >= 4 Then Set joins = SplitRows(secs(4), 2)
    Else
        Set raw = SplitRows(s, 8)
        OldColumnsToNew raw, cols, conds
    End If
End Sub

Private Function SplitRows(ByVal s As String, ByVal n As Long) As Collection
    Dim c As New Collection, row As Variant, parts() As String, a() As Variant, k As Long
    Set SplitRows = c
    If Len(s) = 0 Then Exit Function
    For Each row In Split(s, GRID_COL_SEP)
        parts = Split(row, GRID_CELL_SEP)
        ReDim a(0 To n - 1)
        For k = 0 To n - 1
            a(k) = ""
            If k <= UBound(parts) Then a(k) = parts(k)
        Next
        c.Add a
    Next
End Function

Public Sub SaveQueryDesign(ByVal cn As Object, ByVal qn As String, ByVal design As String, ByVal sql As String)
    Dim cmd As Object
    If Not DesignTableExists(cn) Then
        ExecSql cn, "CREATE TABLE " & Q(QDESIGN_TABLE) & " ([名前] TEXT(64) NOT NULL, [デザイン] LONGTEXT, [SQL] LONGTEXT, " & _
                    "CONSTRAINT [PK_USysExcessQueries] PRIMARY KEY ([名前]))"
    End If
    DeleteQueryDesign cn, qn
    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandText = "INSERT INTO " & Q(QDESIGN_TABLE) & " ([名前], [デザイン], [SQL]) VALUES (?, ?, ?)"
    cmd.Parameters.Append cmd.CreateParameter("n", adVarWChar, adParamInput, 64, qn)
    cmd.Parameters.Append cmd.CreateParameter("d", adLongVarWChar, adParamInput, Len(design) + 1, design)
    cmd.Parameters.Append cmd.CreateParameter("s", adLongVarWChar, adParamInput, Len(sql) + 1, sql)
    cmd.Execute , , adCmdText Or adExecuteNoRecords
End Sub

' 覚えておいたデザイン（なければ空）。savedSql には保存したときの SQL
Public Function LoadQueryDesign(ByVal cn As Object, ByVal qn As String, ByRef savedSql As String) As String
    Dim rs As Object
    savedSql = ""
    If Not DesignTableExists(cn) Then Exit Function
    Set rs = cn.Execute("SELECT [デザイン], [SQL] FROM " & Q(QDESIGN_TABLE) & " WHERE [名前] = " & SqlText(qn))
    If Not rs.EOF Then
        LoadQueryDesign = NzStr(rs.Fields(0).Value)
        savedSql = NzStr(rs.Fields(1).Value)
    End If
    rs.Close
End Function

Public Sub DeleteQueryDesign(ByVal cn As Object, ByVal qn As String)
    If Not DesignTableExists(cn) Then Exit Sub
    ExecSql cn, "DELETE FROM " & Q(QDESIGN_TABLE) & " WHERE [名前] = " & SqlText(qn)
End Sub

' 空白・改行・最後の ; の違いは同じとみなして比べるための形
Private Function NormSql(ByVal s As String) As String
    s = Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    s = Trim$(s)
    Do While Right$(s, 1) = ";"
        s = Trim$(Left$(s, Len(s) - 1))
    Loop
    NormSql = LCase$(s)
End Function

' DB のクエリを開くシートを作る（デザインを戻せれば戻し、戻せなければ DB の SQL を見せる）
Private Function SheetFromDbQuery(ByVal cn As Object, ByVal qn As String) As Worksheet
    Dim design As String, savedSql As String, viewSql As String, ws As Worksheet, why As String
    Dim cols As Collection, groups As Collection, conds As Collection, joins As Collection
    design = LoadQueryDesign(cn, qn, savedSql)
    viewSql = ViewSqlText(cn, qn)
    If Len(design) > 0 And NormSql(savedSql) = NormSql(viewSql) Then
        ParseQueryDesign design, cols, groups, conds, joins
        Set ws = CreateQuerySheet(qn, cols, groups, conds, savedSql, joins)
        With ws.Cells(QR_DBSQL_ROW, QG_COL0)
            .Value = "（DB に保存したときのデザインを戻しました）"
            .Font.Size = 8
            .Font.Color = RGB(128, 128, 128)
        End With
    Else
        Set ws = CreateQuerySheet(qn, Nothing, Nothing, Nothing, "SELECT * FROM " & Q(qn))
        If Len(design) > 0 Then
            why = "このクエリは DB に保存した後で（Access などで）SQL が変わっているので、デザインは戻さず、DB のクエリをそのまま実行しています。"
        Else
            why = "このクエリには Excess のデザインがありません（Access で作ったものなど）。DB のクエリをそのまま実行しています。"
        End If
        ws.Range("A4").Value = why & "右のデザインの「列」に列を書いて［実行］すると、デザインのほうで実行します（［DBに保存］で上書きもできます）。"
        ws.Range("A4").Font.Color = RGB(192, 80, 0)
        ws.Cells(QR_DBSQL_ROW, QG_HEADCOL).Value = "DB の SQL"
        ws.Cells(QR_DBSQL_ROW, QG_HEADCOL).Font.Size = 9
        ws.Cells(QR_DBSQL_ROW, QG_HEADCOL).Font.Color = RGB(64, 64, 64)
        ws.Cells(QR_DBSQL_ROW, QG_HEADCOL).Interior.Color = CLR_LABEL
        With ws.Cells(QR_DBSQL_ROW, QG_COL0)
            .Font.Size = 9
            .Font.Name = "Consolas"
            .Font.Color = RGB(64, 64, 64)
            .WrapText = False
        End With
        If Len(viewSql) > 0 Then ShowDbSql ws, viewSql Else ws.Cells(QR_DBSQL_ROW, QG_COL0).Value = "（SQL を読めませんでした）"
    End If
    Set SheetFromDbQuery = ws
End Function

' 12 行目に DB の SQL を 1 行にして見せる（長いものは頭だけ。全文は［SQLを見る］で SQL シートに出す）
Private Sub ShowDbSql(ByVal ws As Worksheet, ByVal sql As String)
    Const MAX_SHOW As Long = 500
    sql = Replace(Replace(Replace(sql, vbCr, " "), vbLf, " "), vbTab, " ")
    Do While InStr(sql, "  ") > 0
        sql = Replace(sql, "  ", " ")
    Loop
    sql = Trim$(sql)
    If Len(sql) > MAX_SHOW Then sql = Left$(sql, MAX_SHOW) & " …（全 " & Format$(Len(sql), "#,##0") & " 字。全文は［SQLを見る］で SQL シートに出します）"
    ws.Cells(QR_DBSQL_ROW, QG_COL0).Value = "'" & sql
End Sub

' SQL を「SQL」シートに出す（そこで手直しして実行もできる）
Public Sub Excess_PreviewQuerySql()
    Dim ws As Worksheet
    Set ws = ActiveQuerySheet()
    If ws Is Nothing Then Exit Sub
    PreviewQuerySqlCore ws
End Sub

Public Function PreviewQuerySqlCore(ByVal ws As Worksheet) As String
    Dim cn As Object, qn As String, errs As New Collection, sources As Collection, sql As String, dbSql As String, noDesign As Boolean
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    UpgradeQuerySheet ws
    qn = SheetQueryName(ws)
    Set cn = OpenConn()
    sql = DesignSql(cn, ws, sources, errs, noDesign)
    If noDesign Then
        ' デザインのない DB のクエリは「SELECT * FROM [クエリ]」で実行しているので、DB に入っている中身の SQL を見せる
        dbSql = ViewSqlText(cn, qn)
        If Len(dbSql) > 0 Then
            sql = dbSql
            ShowDbSql ws, dbSql                 ' 12 行目も今の中身にそろえる
        Else
            sql = QuerySqlOf(ws)
        End If
    End If
    CloseConn cn
    If errs.Count > 0 Then
        Notify "クエリのデザインに問題があります（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Function
    End If
    If Len(sql) = 0 Then Notify "クエリ「" & qn & "」に列がありません。右のデザインの「列」の行に テーブル.列 を書いてください。", vbExclamation: Exit Function
    With GetSheet(SH_SQL)
        PutSheetSql GetSheet(SH_SQL), sql
        ClearSqlResult GetSheet(SH_SQL)
        .Range(SQL_STATUS_CELL).Value = "クエリ「" & qn & "」の SQL です" & IIf(Len(dbSql) > 0, "（DB に保存されている中身）", "") & "。［実行］で結果を見られます。"
        .Activate
    End With
    g_LastMessage = sql
    PreviewQuerySqlCore = sql
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Function

' このクエリを DB に保存する（Access のクエリとして残る）
Public Sub Excess_SaveQueryToDb()
    Dim ws As Worksheet
    Set ws = ActiveQuerySheet()
    If ws Is Nothing Then Exit Sub
    SaveQueryToDbCore SheetQueryName(ws)
End Sub

Public Function SaveQueryToDbCore(ByVal qn As String) As Boolean
    Dim cn As Object, errs As New Collection, sources As Collection, noDesign As Boolean
    Dim sql As String, ws As Worksheet, v As Variant, exists As Boolean
    On Error GoTo EH
    If Denied(CanCreateTables(), "クエリの DB への保存") Then Exit Function
    If Not RequireDb() Then Exit Function
    Set ws = FindQuerySheet(qn)
    If ws Is Nothing Then Notify "クエリ「" & qn & "」のシートがありません。", vbExclamation: Exit Function
    UpgradeQuerySheet ws
    BeginBusy
    Set cn = OpenConn()
    sql = DesignSql(cn, ws, sources, errs, noDesign)
    If noDesign Then errs.Add "右のデザインの「列」の行に テーブル.列 を書いてください"
    If errs.Count > 0 Then
        CloseConn cn
        EndBusy
        Notify "クエリのデザインに問題があります（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Function
    End If
    If TableExists(cn, qn) Then
        CloseConn cn
        EndBusy
        Notify "DB に同じ名前のテーブル「" & qn & "」があるので保存できません。", vbExclamation
        Exit Function
    End If
    For Each v In GetViewNames(cn)
        If StrComp(v, qn, vbTextCompare) = 0 Then exists = True
    Next
    If exists Then
        EndBusy
        If Ask("DB にはもうクエリ「" & qn & "」があります。上書きしますか？", vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then CloseConn cn: Exit Function
        BeginBusy
    End If
    PutDbQuery cn, qn, sql
    ' デザインも覚えておく（シートがなくても、一覧から開いたときに戻せるように）
    '   SQL は DB が書き方を整え直すので、入れた後に読み直したものを覚えて、あとで変わったかを比べる
    SaveQueryDesign cn, qn, SerializeQueryDesign(ws), ViewSqlText(cn, qn)
    WriteLog "クエリ保存", qn & ": " & sql
    RefreshNavIfShown cn
    CloseConn cn
    EndBusy
    Notify "クエリ「" & qn & "」を DB に保存しました。Access で開くと、同じ名前のクエリとして使えます。"
    SaveQueryToDbCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "クエリを保存できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'==============================================================================
' デザインを読む
'   列ごとの Dictionary: pos, src, label, agg, sort, sortNo, hide
'==============================================================================
Public Function ReadQueryGrid(ByVal ws As Worksheet, ByRef errs As Collection) As Collection
    Dim out As New Collection, last As Long, r As Long, c As Long, it As Object, p As String, emsg As String, blank As Boolean

    Set ReadQueryGrid = out
    last = QG_COL0 - 1
    For r = QG_SRC To QG_NOTE
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > last Then last = c
    Next
    If last < QG_COL0 Then Exit Function
    ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_NOTE, last)).Interior.Pattern = xlNone
    ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_SRC, last)).Interior.Color = CLR_INPUT

    For c = QG_COL0 To last
        blank = True
        For r = QG_SRC To QG_NOTE
            If Len(CellStr(ws.Cells(r, c).Value)) > 0 Then blank = False
        Next
        If blank Then GoTo NextCol
        emsg = ""
        Set it = NewDict()
        it("pos") = ColLetter(c) & " 列"
        it("src") = CellStr(ws.Cells(QG_SRC, c).Value)
        it("label") = CellStr(ws.Cells(QG_LABEL, c).Value)
        it("agg") = CellStr(ws.Cells(QG_AGG, c).Value)
        it("sort") = CellStr(ws.Cells(QG_SORT, c).Value)
        If IsNumeric(ws.Cells(QG_SORTNO, c).Value) And Len(CellStr(ws.Cells(QG_SORTNO, c).Value)) > 0 Then
            it("sortNo") = CDbl(ws.Cells(QG_SORTNO, c).Value)
        Else
            it("sortNo") = 1000000# + c
        End If
        it("hide") = IsFlag(ws.Cells(QG_HIDE, c).Value)
        If Len(it("src")) = 0 Then
            If Len(it("label") & it("agg") & it("sort")) = 0 Then GoTo NextCol   ' メモだけの列
            emsg = "「列」が空です"
        ElseIf Len(it("agg")) > 0 And InStr("," & AGG_LIST & ",", "," & it("agg") & ",") = 0 Then
            emsg = "集計「" & it("agg") & "」はわかりません（" & AGG_LIST & "）"
        ElseIf Len(it("sort")) > 0 And it("sort") <> SORT_ASC And it("sort") <> SORT_DESC Then
            emsg = "並べ替えは「昇順」か「降順」です"
        ElseIf Len(it("label")) > 0 Then
            p = NameProblem(it("label"))
            If Len(p) > 0 Then emsg = "表示名: " & p
        End If
        If Len(emsg) > 0 Then
            errs.Add it("pos") & ": " & emsg
            ws.Range(ws.Cells(QG_SRC, c), ws.Cells(QG_NOTE, c)).Interior.Color = CLR_ERROR
        Else
            out.Add it
        End If
NextCol:
    Next
End Function

'==============================================================================
' SQL を組み立てる
'   cd は ReadQueryConds の結果（Nothing なら条件なし）
'   sources には、表示する列ごとに元の「テーブル.列」（集計や式なら空）を入れて返す
'==============================================================================
Public Function BuildQuerySql(ByVal cn As Object, ByVal items As Collection, ByVal cd As Object, ByRef sources As Collection, _
                              ByRef errs As Collection) As String
    Dim tables As Collection, canon As Object, colCache As Object, t As Variant
    Dim parts As New Collection, part As Object, it As Variant, s As String, tn As String, cn_ As String
    Dim infos As Collection, info As Variant, needed As Object, neededOrder As New Collection
    Dim base As String, fromSql As String, sel As New Collection
    Dim grp As New Collection, ord As Collection, outNames As Object, outName As String
    Dim hasAgg As Boolean, e As String, errCount As Long
    Dim c As Variant, byName As Object, whSql As String, hvSql As String, joinRows As Collection, choices As Object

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
                errs.Add it("pos") & ": テーブル「" & tn & "」は DB にありません"
                GoTo NextItem
            End If
            tn = canon(tn)
            If Not colCache.Exists(tn) Then colCache.Add tn, GetColumnInfos(cn, tn)
            Set infos = colCache(tn)
            If Not needed.Exists(tn) Then needed(tn) = True: neededOrder.Add tn
            If cn_ = "*" Then
                If Len(it("agg")) > 0 Or Len(it("sort")) > 0 Then
                    errs.Add it("pos") & ": 「" & tn & ".*」には集計・並べ替えを付けられません"
                    GoTo NextItem
                End If
                For Each info In infos
                    parts.Add NewPart(it, Q(tn) & "." & Q(info("name")), tn, info, True)
                Next
            Else
                Set info = FindInfo(infos, cn_)
                If info Is Nothing Then
                    errs.Add it("pos") & ": 列「" & tn & "." & cn_ & "」は DB にありません"
                    GoTo NextItem
                End If
                parts.Add NewPart(it, Q(tn) & "." & Q(info("name")), tn, info, False)
            End If
        Else
            ' 式（[テーブル].[列] の形で書いたテーブルは結合に入れる）
            If Len(it("label")) = 0 And Not it("hide") Then
                errs.Add it("pos") & ": 式の列には表示名を付けてください"
                GoTo NextItem
            End If
            AddExprTables s, tables, needed, neededOrder
            parts.Add NewPart(it, s, "", Nothing, False)
        End If
NextItem:
    Next
    If errs.Count > errCount Then Exit Function

    ' --- 条件の列（テーブル.列 は、選んでいないテーブルでも結合に入れる） --------
    If Not cd Is Nothing Then
        For Each c In cd("conds")
            c("expr") = "": c("kind") = "guess": c("place") = "W": c("byName") = False
            If c("op") = OP_EXPR Then AddExprTables c("v1"), tables, needed, neededOrder
            If Len(c("col")) > 0 Then
                If ParseTableCol(c("col"), tn, cn_) Then
                    If Not canon.Exists(tn) Then
                        CondError cd("ws"), errs, c("row"), "条件（" & c("row") & " 行目）: テーブル「" & tn & "」は DB にありません"
                    ElseIf cn_ = "*" Then
                        CondError cd("ws"), errs, c("row"), "条件（" & c("row") & " 行目）: 「" & tn & ".*」には条件を付けられません"
                    Else
                        tn = canon(tn)
                        If Not colCache.Exists(tn) Then colCache.Add tn, GetColumnInfos(cn, tn)
                        Set info = FindInfo(colCache(tn), cn_)
                        If info Is Nothing Then
                            CondError cd("ws"), errs, c("row"), "条件（" & c("row") & " 行目）: 列「" & tn & "." & cn_ & "」は DB にありません"
                        Else
                            If Not needed.Exists(tn) Then needed(tn) = True: neededOrder.Add tn
                            c("expr") = Q(tn) & "." & Q(info("name"))
                            c("kind") = KindOfInfo(info)
                        End If
                    End If
                Else
                    c("byName") = True       ' デザインの列の表示名（SELECT を作った後で決める）
                End If
            End If
        Next
    End If
    If errs.Count > errCount Then Exit Function
    If neededOrder.Count = 0 Then
        errs.Add "クエリにテーブルの列がありません（テーブル.列 の形で書いてください）"
        Exit Function
    End If

    ' --- FROM（リレーションをたどって LEFT JOIN） ------------------------------
    base = neededOrder(1)
    Set joinRows = New Collection
    If cd.Exists("joins") Then Set choices = cd("joins") Else Set choices = Nothing
    fromSql = BuildFrom(cn, base, neededOrder, errs, choices, joinRows)
    If errs.Count > errCount Then Exit Function
    If cd.Exists("ws") Then WriteJoinTable cd("ws"), joinRows     ' 使った結合を左下の［結合］に出す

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
                errs.Add part("pos") & ": 表示名「" & outName & "」が重なっています（表示名を付けてください）"
            ElseIf IsAggPart(part) And StrComp(outName, part("col"), vbTextCompare) = 0 Then
                errs.Add part("pos") & ": 集計した列の表示名に、元の列名「" & outName & "」と同じ名前は使えません"
            Else
                outNames(outName) = True
                part("out") = outName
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

    ' --- WHERE / HAVING（左の条件） ---------------------------------------------
    If Not cd Is Nothing Then
        Set byName = NewDict()
        For Each part In parts
            If Len(part("label")) > 0 Then
                If Not byName.Exists(part("label")) Then Set byName(part("label")) = part
            End If
            If Len(part("out")) > 0 Then
                If Not byName.Exists(part("out")) Then Set byName(part("out")) = part
            End If
        Next
        For Each c In cd("conds")
            If c("byName") Then
                If byName.Exists(c("col")) Then
                    Set part = byName(c("col"))
                    If IsAggPart(part) Then
                        c("expr") = SelectExpr(part)
                        c("place") = "H"
                        Select Case part("agg")
                            Case "件数", "合計", "平均": c("kind") = "num"
                            Case Else: c("kind") = KindOfInfo(part("info"))
                        End Select
                    Else
                        c("expr") = part("expr")
                        c("kind") = KindOfInfo(part("info"))
                    End If
                Else
                    CondError cd("ws"), errs, c("row"), "条件（" & c("row") & " 行目）: 列「" & c("col") & "」がありません（テーブル.列 か、右のデザインの列の表示名を書いてください）"
                End If
            End If
        Next
        If errs.Count > errCount Then Exit Function
        CompileConds cd, errs, whSql, hvSql
        If errs.Count > errCount Then Exit Function
    End If

    ' --- ORDER BY --------------------------------------------------------------
    Set ord = SortedParts(parts)

    BuildQuerySql = "SELECT " & JoinCollection(sel, ", ") & vbCrLf & "FROM " & fromSql
    If Len(whSql) > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "WHERE " & whSql
    If grp.Count > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "GROUP BY " & JoinCollection(grp, ", ")
    If Len(hvSql) > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "HAVING " & hvSql
    If ord.Count > 0 Then BuildQuerySql = BuildQuerySql & vbCrLf & "ORDER BY " & JoinCollection(ord, ", ")
End Function

' 式の中に [テーブル]. と書いてあるテーブルを、結合するテーブルに足す
Private Sub AddExprTables(ByVal s As String, ByVal tables As Collection, ByVal needed As Object, ByVal neededOrder As Collection)
    Dim t As Variant
    For Each t In tables
        If InStr(1, s, "[" & t & "].", vbTextCompare) > 0 Then
            If Not needed.Exists(t) Then needed(t) = True: neededOrder.Add t
        End If
    Next
End Sub

Private Function NewPart(ByVal it As Object, ByVal expr As String, ByVal tn As String, ByVal info As Object, ByVal fromStar As Boolean) As Object
    Dim p As Object
    Set p = NewDict()
    p("pos") = it("pos")
    p("expr") = expr
    p("table") = tn
    Set p("info") = info
    p("out") = ""
    If info Is Nothing Then p("col") = it("label") Else p("col") = info("name")
    If fromStar Then
        p("label") = "": p("agg") = "": p("sort") = "": p("hide") = it("hide")
        p("sortNo") = it("sortNo")
    Else
        p("label") = it("label"): p("agg") = it("agg"): p("sort") = it("sort")
        p("hide") = it("hide"): p("sortNo") = it("sortNo")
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
'   choices : ［結合］の表で選んである ON（テーブル名の小文字 → 「表.列 = 表.列」）。選んであれば、そのリレーションでつなぐ
'   joinRows: ［結合］の表に書き出す行（Dictionary: table, parent, kind, label, cands, note）
Private Function BuildFrom(ByVal cn As Object, ByVal base As String, ByVal needed As Collection, ByRef errs As Collection, _
                           ByVal choices As Object, ByVal joinRows As Collection) As String
    Dim fks As Collection, fk As Variant, adj As Object, lbl As String, onSql As String
    Dim visited As Object, parentOf As Object, onOf As Object, labelOf As Object, queue As New Collection, order As New Collection
    Dim cur As String, e As Variant, other As String, t As Variant, include As Object, s As String, n As Long, x As String
    Dim chosen As Object, notes As Object, k As Variant, walk As Object, ok As Boolean, again As Boolean
    Dim placed As Object, seq As New Collection, progress As Boolean, it As Object, cands As Collection, found As Boolean

    Set fks = GetRelations(cn)          ' リレーションと、リンクのテーブルへの制約なしの参照
    Set adj = NewDict()
    For Each fk In fks
        lbl = fk("fkTable") & "." & fk("fkCol") & " = " & fk("pkTable") & "." & fk("pkCol")
        onSql = Q(fk("fkTable")) & "." & Q(fk("fkCol")) & " = " & Q(fk("pkTable")) & "." & Q(fk("pkCol"))
        AddEdge adj, fk("fkTable"), fk("pkTable"), onSql, lbl
        AddEdge adj, fk("pkTable"), fk("fkTable"), onSql, lbl
    Next

    Set visited = NewDict(): Set parentOf = NewDict(): Set onOf = NewDict(): Set labelOf = NewDict()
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
                    labelOf(other) = e(2)
                    queue.Add other
                End If
            Next
        End If
    Loop

    ' ［結合］の表で選んであるつなぎ方（今もあるリレーションだけ）
    Set chosen = NewDict(): Set notes = NewDict()
    If Not choices Is Nothing Then
        For Each t In order
            k = LCase$(CStr(t))
            If choices.Exists(k) And StrComp(CStr(t), base, vbTextCompare) <> 0 Then
                found = False
                For Each e In adj(CStr(t))
                    If StrComp(e(2), choices(k), vbTextCompare) = 0 Then
                        chosen(CStr(t)) = e
                        found = True
                        Exit For
                    End If
                Next
                If Not found Then notes(CStr(t)) = "選んであった「" & choices(k) & "」は今はないので、自動に戻しました"
            End If
        Next
    End If

    For Each t In needed
        If Not visited.Exists(t) Then
            errs.Add "テーブル「" & t & "」は「" & base & "」とリレーションでつながっていません（テーブルのシートの「参照先」でリレーションを作ってください）"
        End If
    Next
    If errs.Count > 0 Then Exit Function

    ' 要るテーブルから base までたどって、通るテーブルを集める。選んだつなぎ方で base に戻れない（輪になる）ときは、
    ' その道の選択をやめて自動に戻し、はじめから集め直す
    Do
        again = False
        Set include = NewDict()
        For Each t In needed
            Set walk = NewDict()
            x = CStr(t)
            ok = True
            Do While StrComp(x, base, vbTextCompare) <> 0
                If walk.Exists(x) Then ok = False: Exit Do
                walk(x) = True
                If chosen.Exists(x) Then x = chosen(x)(0) Else x = parentOf(x)
            Loop
            If Not ok Then
                For Each k In walk.Keys
                    If chosen.Exists(k) Then
                        chosen.Remove k
                        notes(k) = "選んだつなぎ方では「" & base & "」までたどれないので、自動に戻しました"
                    End If
                Next
                again = True
                Exit For
            End If
            For Each k In walk.Keys
                include(k) = True
            Next
        Next
    Loop While again

    ' つなぐ相手が先に出てくる順に並べる
    Set placed = NewDict()
    placed(base) = True
    Do
        progress = False
        For Each t In order
            If include.Exists(t) And Not placed.Exists(t) Then
                If chosen.Exists(t) Then x = chosen(t)(0) Else x = parentOf(t)
                If placed.Exists(x) Then
                    placed(t) = True
                    seq.Add CStr(t)
                    progress = True
                End If
            End If
        Next
    Loop While progress

    s = Q(base)
    Set it = NewDict()
    it("table") = base: it("parent") = JOIN_BASE: it("kind") = "": it("label") = "": it("note") = ""
    Set it("cands") = New Collection
    joinRows.Add it
    For Each t In seq
        If chosen.Exists(t) Then
            x = chosen(t)(0): onSql = chosen(t)(1): lbl = chosen(t)(2)
        Else
            x = parentOf(t): onSql = onOf(t): lbl = labelOf(t)
        End If
        If n > 0 Then s = "(" & s & ")"
        s = s & " LEFT JOIN " & Q(CStr(t)) & " ON " & onSql
        n = n + 1
        ' 候補: このテーブルと、base からたどれるテーブルとのリレーション
        Set cands = New Collection
        For Each e In adj(CStr(t))
            If visited.Exists(e(0)) Then cands.Add e(2)
        Next
        Set it = NewDict()
        it("table") = CStr(t): it("parent") = x: it("kind") = "LEFT JOIN": it("label") = lbl
        Set it("cands") = cands
        If notes.Exists(CStr(t)) Then
            it("note") = notes(CStr(t))
        ElseIf cands.Count > 1 Then
            it("note") = "候補 " & cands.Count & " 件（ON のセルで選べます）"
        Else
            it("note") = ""
        End If
        joinRows.Add it
    Next
    BuildFrom = s
End Function

Private Sub AddEdge(ByVal adj As Object, ByVal a As String, ByVal b As String, ByVal onSql As String, ByVal lbl As String)
    Dim e As Variant
    If StrComp(a, b, vbTextCompare) = 0 Then Exit Sub   ' 自分自身への参照は結合に使わない
    If Not adj.Exists(a) Then adj.Add a, New Collection
    For Each e In adj(a)
        If StrComp(e(2), lbl, vbTextCompare) = 0 Then Exit Sub   ' 同じリレーションは 1 つだけ
    Next
    adj(a).Add Array(b, onSql, lbl)
End Sub

Public Function DateLiteral(ByVal d As Date) As String
    DateLiteral = "#" & Format$(d, "yyyy\-mm\-dd hh\:nn\:ss") & "#"
End Function

'==============================================================================
' 結果（Q_ シートの右側。オートフィルターは付けない）
'==============================================================================
Private Sub WriteQueryResult(ByVal cn As Object, ByVal ws As Worksheet, ByVal qn As String, ByVal sql As String, ByVal sources As Collection)
    Dim rs As Object, n As Long, lastC As Long, gridLast As Long, r As Long, c As Long

    ' 先に実行してみて、エラーならシートはそのまま
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText

    ClearQueryResult ws
    PutQueryMeta ws, sql, sources
    n = WriteRecordset(rs, ws, QR_HEAD_ROW, QR_MAX_ROWS, QR_COL0)
    rs.Close
    lastC = ws.Cells(QR_HEAD_ROW, ws.Columns.Count).End(xlToLeft).Column

    ws.Range("A3").Value = n & " 件（" & Format$(Now, "yyyy/mm/dd hh:nn:ss") & " 時点）" & _
                           IIf(HasFormFor(sources), "　行をダブルクリックすると、その行のデータの画面を開きます", "")
    ws.Range("A3").Font.Color = RGB(110, 110, 110)
    ws.Range("A3").Font.Size = 9

    If lastC >= QR_COL0 Then
        ' 列幅は結果に合わせる（14～50）。デザインの列も同じ幅
        gridLast = lastC
        For r = QG_SRC To QG_NOTE
            c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
            If c > gridLast Then gridLast = c
        Next
        FitResultWidths ws, QR_HEAD_ROW, QR_COL0, lastC, n, gridLast
    End If

    On Error Resume Next
    ws.Activate
    ws.Cells(QR_FIRST_ROW, QR_COL0).Select
    On Error GoTo 0

    g_LastMessage = qn & ": " & n & " 件"
    WriteLog "クエリ", qn & ": " & n & " 件"
End Sub

Private Sub FitResultWidths(ByVal ws As Worksheet, ByVal headRow As Long, ByVal col0 As Long, ByVal lastC As Long, _
                            ByVal n As Long, ByVal gridLast As Long)
    Dim i As Long
    ws.Range(ws.Cells(headRow, col0), ws.Cells(headRow + Application.WorksheetFunction.Min(Application.WorksheetFunction.Max(n, 1), 500), lastC)).Columns.AutoFit
    For i = col0 To gridLast
        If ws.Columns(i).ColumnWidth > 50 Then ws.Columns(i).ColumnWidth = 50
        If ws.Columns(i).ColumnWidth < 14 Then ws.Columns(i).ColumnWidth = 14
    Next
End Sub

Private Function HasFormFor(ByVal sources As Collection) As Boolean
    Dim s As Variant
    If sources Is Nothing Then Exit Function
    For Each s In sources
        If Len(s) > 0 Then
            If Not GetSheet(LayoutSheetName(Left$(s, InStr(s, ".") - 1))) Is Nothing Then HasFormFor = True: Exit Function
        End If
    Next
End Function

' Recordset を headRow から下に書く（見出し付き、startCol の列から）。書いた件数を返す
Public Function WriteRecordset(ByVal rs As Object, ByVal ws As Worksheet, ByVal headRow As Long, ByVal maxRows As Long, _
                               Optional ByVal startCol As Long = 1) As Long
    Dim nC As Long, nR As Long, f As Long, i As Long, j As Long, data As Variant, out() As Variant, v As Variant
    Dim hasTime() As Boolean, typ() As Long

    nC = rs.Fields.Count
    If nC = 0 Then Exit Function
    ReDim hasTime(1 To nC): ReDim typ(1 To nC)
    For f = 0 To nC - 1
        typ(f + 1) = rs.Fields(f).Type
        With ws.Cells(headRow, startCol + f)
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
        ws.Cells(headRow + 1, startCol).Resize(nR, nC).Value = out
        For j = 1 To nC
            With ws.Range(ws.Cells(headRow + 1, startCol + j - 1), ws.Cells(headRow + nR, startCol + j - 1))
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

'==============================================================================
' 結果を別シート（R_クエリ名）に出す。Excel のテーブルにして、フィルターで絞って眺める用
'==============================================================================
Public Sub Excess_QueryToSheet()
    Dim ws As Worksheet
    Set ws = ActiveQuerySheet()
    If ws Is Nothing Then Exit Sub
    ResultToSheetCore SheetQueryName(ws)
End Sub

Public Sub Excess_ResultRerun()
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    If Not IsResultSheet(ActiveSheet) Then Notify "結果のシート（R_ で始まるシート）で押してください。", vbExclamation: Exit Sub
    ResultToSheetCore CStr(ActiveSheet.Range("B1").Value)
End Sub

Public Sub Excess_ResultGoQuery()
    Dim qn As String, ws As Worksheet
    If TypeName(ActiveSheet) <> "Worksheet" Then Exit Sub
    If Not IsResultSheet(ActiveSheet) Then Exit Sub
    qn = CStr(ActiveSheet.Range("B1").Value)
    Set ws = FindQuerySheet(qn)
    If ws Is Nothing Then OpenQueryNamed qn Else ws.Activate
End Sub

' 結果を R_ シートに出す（テストからも呼ぶ）。前の絞り込みは見出しの名前で付け直す
Public Function ResultToSheetCore(ByVal qn As String) As Boolean
    Dim cn As Object, qs As Worksheet, rws As Worksheet, sql As String, sources As Collection, errs As New Collection
    Dim noDesign As Boolean, rs As Object, n As Long, filters As Collection, lastC As Long, v As Variant, x As Single, lo As Object
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    Set qs = FindQuerySheet(qn)
    If Not qs Is Nothing Then
        UpgradeQuerySheet qs
        sql = DesignSql(cn, qs, sources, errs, noDesign)
        If errs.Count > 0 Then
            CloseConn cn
            EndBusy
            qs.Activate
            Notify "クエリ「" & qn & "」のデザインに問題があります（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
            Exit Function
        End If
        If noDesign Then sql = QuerySqlOf(qs)
    Else
        ' シートのない DB のクエリ（R_ だけ残っているときなど）
        For Each v In GetViewNames(cn)
            If StrComp(v, qn, vbTextCompare) = 0 Then qn = CStr(v): sql = "SELECT * FROM " & Q(qn)
        Next
        If Len(sql) = 0 Then Err.Raise vbObjectError + 3001, "Excess", "クエリ「" & qn & "」がありません。"
    End If
    If Len(sql) = 0 Then Err.Raise vbObjectError + 3003, "Excess", "クエリ「" & qn & "」に列がありません。"
    If sources Is Nothing Then Set sources = New Collection

    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText

    Set rws = FindResultSheet(qn)
    If rws Is Nothing Then
        If Not GetSheet(ResultSheetName(qn)) Is Nothing Then Err.Raise vbObjectError + 3004, "Excess", "「" & ResultSheetName(qn) & "」という別のシートがあります。"
        If qs Is Nothing Then
            Set rws = EnsureSheet(ResultSheetName(qn))
        Else
            Set rws = ThisWorkbook.Worksheets.Add(After:=qs)
            rws.Name = ResultSheetName(qn)
        End If
    End If
    Set filters = SaveFilters(rws)
    Do While rws.ListObjects.Count > 0
        rws.ListObjects(1).Unlist                ' テーブルをふつうの範囲に戻してから消す
    Loop
    If rws.AutoFilterMode Then rws.AutoFilterMode = False
    rws.Cells.Clear
    rws.Columns.Hidden = False
    DeleteShapes rws
    rws.Cells.Font.Name = "Meiryo UI"
    rws.Cells.Font.Size = 10
    rws.Tab.Color = RGB(155, 194, 230)
    rws.Range("A1").Value = "クエリの結果"
    rws.Range("A1").Font.Color = RGB(128, 128, 128)
    rws.Range("A1").Font.Size = 9
    rws.Range("B1").Value = "'" & qn
    rws.Range("B1").Font.Bold = True
    rws.Range("B1").Font.Size = 14
    rws.Rows(1).RowHeight = 26
    rws.Rows(2).RowHeight = 28
    x = PlaceButton(rws, "再実行", "Excess_ResultRerun", rws.Range("A2"), 70, 2)
    x = PlaceButton(rws, "クエリへ", "Excess_ResultGoQuery", rws.Range("A2"), 72, x, CLR_BUTTON_SUB)
    x = PlaceButton(rws, "一覧へ", "Excess_GoList", rws.Range("A2"), 64, x + 10, CLR_BUTTON_SUB)

    n = WriteRecordset(rs, rws, RR_HEAD_ROW, QR_MAX_ROWS, 1)
    rs.Close
    PutQueryMeta rws, sql, sources
    rws.Range("A3").Value = n & " 件（" & Format$(Now, "yyyy/mm/dd hh:nn:ss") & " 時点）" & _
                            IIf(HasFormFor(sources), "　行をダブルクリックすると、その行のデータの画面を開きます", "") & _
                            "　［再実行］で今のデザインで取り直します（絞り込みは残ります）"
    rws.Range("A3").Font.Color = RGB(110, 110, 110)
    rws.Range("A3").Font.Size = 9
    lastC = rws.Cells(RR_HEAD_ROW, rws.Columns.Count).End(xlToLeft).Column
    If Len(CStr(rws.Cells(RR_HEAD_ROW, 1).Value)) > 0 Then
        ' 結果は Excel のテーブルにする（見出しにフィルターのボタンが付く）
        Set lo = rws.ListObjects.Add(1, rws.Range(rws.Cells(RR_HEAD_ROW, 1), rws.Cells(RR_HEAD_ROW + Application.WorksheetFunction.Max(n, 1), lastC)), , 1)
        lo.TableStyle = "TableStyleLight9"
        lo.ShowTableStyleRowStripes = True
        RestoreFilters lo, filters
        FitResultWidths rws, RR_HEAD_ROW, 1, lastC, n, lastC
    End If
    ' 見出しまでを固定する（画面の更新を止めたまま。画面に出ていない Excel では固定しない）
    On Error Resume Next
    rws.Activate
    If Application.Visible Then
        ActiveWindow.FreezePanes = False
        ActiveWindow.ScrollRow = 1
        ActiveWindow.ScrollColumn = 1
        rws.Cells(RR_HEAD_ROW + 1, 1).Select
        ActiveWindow.FreezePanes = True
        ActiveWindow.DisplayGridlines = True
    End If
    rws.Cells(RR_HEAD_ROW + 1, 1).Select
    On Error GoTo EH
    CloseConn cn
    EndBusy

    g_LastMessage = qn & ": " & n & " 件"
    WriteLog "クエリ", qn & ": " & n & " 件（" & rws.Name & "）"
    ResultToSheetCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    WriteLog "エラー", qn & ": " & ehMsg
    Notify "クエリ「" & qn & "」の結果を別シートに出せませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

' 結果のテーブルの絞り込みを、見出しの名前ごとに覚える: Array(見出し, Criteria1, Operator, Criteria2, Criteria2 があるか)
Private Function SaveFilters(ByVal ws As Worksheet) As Collection
    Dim c As New Collection, i As Long, f As Object, c1 As Variant, c2 As Variant, op As Long, hn As String, has2 As Boolean, lo As Object
    Set SaveFilters = c
    If ws.ListObjects.Count = 0 Then Exit Function
    Set lo = ws.ListObjects(1)
    If lo.AutoFilter Is Nothing Then Exit Function
    On Error Resume Next
    For i = 1 To lo.AutoFilter.Filters.Count
        Set f = lo.AutoFilter.Filters(i)
        If f.On Then
            hn = CStr(lo.HeaderRowRange.Cells(1, i).Value)
            c1 = Empty: c2 = Empty: op = 0: has2 = False
            c1 = f.Criteria1
            op = f.Operator
            Err.Clear
            c2 = f.Criteria2
            has2 = (Err.Number = 0)
            Err.Clear
            c.Add Array(hn, c1, op, c2, has2)
        End If
    Next
End Function

Private Sub RestoreFilters(ByVal lo As Object, ByVal filters As Collection)
    Dim a As Variant, j As Long
    If filters Is Nothing Then Exit Sub
    On Error Resume Next
    For Each a In filters
        For j = 1 To lo.HeaderRowRange.Columns.Count
            If StrComp(CStr(lo.HeaderRowRange.Cells(1, j).Value), a(0), vbBinaryCompare) = 0 Then
                Err.Clear
                If a(4) And (a(2) = xlAnd Or a(2) = xlOr) Then
                    lo.Range.AutoFilter Field:=j, Criteria1:=a(1), Operator:=a(2), Criteria2:=a(3)
                ElseIf a(2) = 0 Or a(2) = xlAnd Or a(2) = xlOr Then
                    lo.Range.AutoFilter Field:=j, Criteria1:=a(1)
                Else
                    lo.Range.AutoFilter Field:=j, Criteria1:=a(1), Operator:=a(2)
                End If
                If Err.Number <> 0 Then
                    Err.Clear
                    lo.Range.AutoFilter Field:=j, Criteria1:=a(1)
                End If
                Exit For
            End If
        Next
    Next
    Err.Clear
End Sub

'------------------------------------------------------------------------------
' 列の候補（デザインの「列」と条件の「列」のプルダウン）。一覧の更新のときに呼ぶ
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
