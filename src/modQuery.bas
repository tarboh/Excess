Attribute VB_Name = "modQuery"
'==============================================================================
' Excess - クエリのシート（Q_クエリ名）
'
'   上がデザイン（Access のクエリのデザイングリッドと同じく、シートの 1 列が
'   結果の 1 列）、下が結果。「テーブル.列」を並べると、テーブル同士の
'   リレーション（外部キー）をたどって LEFT JOIN を自動で組み立てる。
'
'   行:  1 クエリ名 / 2 ボタン / 3 件数など / 5 列 / 6 表示名 / 7 集計 / 8 並べ替え
'        9 並べ順 / 10 条件 / 11 非表示 / 12 メモ / 14 SQL（非表示）
'        15 結果の列の元（非表示） / 16 結果の見出し / 17～ 結果
'   列:  A 見出し / B～ クエリの列
'==============================================================================
Option Explicit

Public Const QG_SRC As Long = 5
Public Const QG_LABEL As Long = 6
Public Const QG_AGG As Long = 7
Public Const QG_SORT As Long = 8
Public Const QG_SORTNO As Long = 9
Public Const QG_COND As Long = 10
Public Const QG_HIDE As Long = 11
Public Const QG_NOTE As Long = 12
Public Const QG_COL0 As Long = 2

Public Const AGG_GROUP As String = "グループ化"
Public Const AGG_LIST As String = "グループ化,合計,平均,件数,最大,最小"
Public Const SORT_ASC As String = "昇順"
Public Const SORT_DESC As String = "降順"

Public Const QR_SQL_ROW As Long = 14     ' 非表示：SQL
Public Const QR_SRC_ROW As Long = 15     ' 非表示：各列の元（テーブル.列）
Public Const QR_HEAD_ROW As Long = 16
Public Const QR_FIRST_ROW As Long = 17
Public Const QR_COL0 As Long = 2
Private Const QR_MAX_ROWS As Long = 100000

Public Const NM_COLLIST As String = "Excess_ColList"

Public Const QR_DBSQL_ROW As Long = 13   ' DB のクエリを開いたとき: 戻したデザインの説明か、DB の SQL
Public Const QDESIGN_TABLE As String = "USysExcessQueries"   ' DB に保存したクエリのデザインを覚えておくテーブル
Private Const GRID_COL_SEP As String = vbFormFeed            ' デザインを文字にするときの列の区切り（Chr(12)）
Private Const GRID_CELL_SEP As String = vbVerticalTab        ' 行の区切り（Chr(11)）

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

'==============================================================================
' クエリのシートを作る
'   cols: 列ごとの Array(列, 表示名, 集計, 並べ替え, 並べ順, 条件, 非表示, メモ)（Nothing なら空）
'==============================================================================
Public Function CreateQuerySheet(ByVal qn As String, ByVal cols As Collection, Optional ByVal sql As String = "") As Worksheet
    Dim ws As Worksheet, labels As Variant, i As Long, x As Single, prev As Object
    Set ws = FindQuerySheet(qn)
    If ws Is Nothing Then
        If Not GetSheet(QuerySheetName(qn)) Is Nothing Then Err.Raise vbObjectError + 3002, "Excess", "「" & QuerySheetName(qn) & "」という別のシートがあります。"
        Set prev = ActiveSheet
        Set ws = EnsureSheet(QuerySheetName(qn))
    End If
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    On Error Resume Next
    ws.Cells.Validation.Delete
    On Error GoTo 0
    ws.Cells.Clear
    ws.Rows.Hidden = False
    DeleteShapes ws
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(91, 155, 213)
    ws.Columns(1).ColumnWidth = 10
    ws.Range(ws.Columns(QG_COL0), ws.Columns(QG_COL0 + 30)).ColumnWidth = 16

    ws.Range("A1").Value = "クエリ"
    ws.Range("A1").Font.Color = RGB(128, 128, 128)
    ws.Range("A1").Font.Size = 9
    ws.Range("B1").Value = "'" & qn
    ws.Range("B1").Font.Bold = True
    ws.Range("B1").Font.Size = 14
    ws.Rows(1).RowHeight = 26

    ws.Range("A4").Value = "デザイン"
    ws.Range("A4").Font.Bold = True
    ws.Range("B4").Value = "列に「テーブル.列」を並べると、リレーションをたどってテーブルを自動で結合します。条件の例: 対応中 ／ <> '完了' ／ >= 100 ／ 山田* ／ Between #2026/01/01# And #2026/03/31#"
    ws.Range("B4").Font.Size = 8
    ws.Range("B4").Font.Color = RGB(128, 128, 128)
    labels = Array("列", "表示名", "集計", "並べ替え", "並べ順", "条件", "非表示", "メモ")
    For i = 0 To UBound(labels)
        ws.Cells(QG_SRC + i, 1).Value = labels(i)
    Next
    With ws.Range(ws.Cells(QG_SRC, 1), ws.Cells(QG_NOTE, 1))
        .Interior.Color = CLR_LABEL
        .Font.Size = 9
        .Font.Color = RGB(64, 64, 64)
    End With
    ws.Cells(QG_SRC, 1).Font.Bold = True
    With ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_NOTE, QG_COL0 + 30))
        .NumberFormat = "@"
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(220, 220, 220)
        .Font.Size = 9
    End With
    ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_SRC, QG_COL0 + 30)).Interior.Color = CLR_INPUT
    ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_SRC, QG_COL0 + 30)).Font.Bold = True
    With ws.Range(ws.Cells(QG_SRC, QG_COL0), ws.Cells(QG_SRC, QG_COL0 + 30)).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:="=" & NM_COLLIST
        .ShowError = False
    End With
    ws.Range(ws.Cells(QG_AGG, QG_COL0), ws.Cells(QG_AGG, QG_COL0 + 30)).Validation.Add _
        Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=AGG_LIST
    ws.Range(ws.Cells(QG_SORT, QG_COL0), ws.Cells(QG_SORT, QG_COL0 + 30)).Validation.Add _
        Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=SORT_ASC & "," & SORT_DESC
    With ws.Range(ws.Cells(QG_HIDE, QG_COL0), ws.Cells(QG_HIDE, QG_COL0 + 30))
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:="○"
        .HorizontalAlignment = xlCenter
    End With
    If Not cols Is Nothing Then WriteQueryGrid ws, cols

    PutTextInRow ws, QR_SQL_ROW, 1, sql          ' 長い SQL は右のセルへ続ける
    ws.Rows(QR_SQL_ROW).Hidden = True
    ws.Rows(QR_SRC_ROW).Hidden = True
    ws.Range("A3").Value = "［実行］で結果を出します"
    ws.Range("A3").Font.Color = RGB(110, 110, 110)
    ws.Range("A3").Font.Size = 9
    ws.Cells(QR_HEAD_ROW, 1).Value = "結果"
    ws.Cells(QR_HEAD_ROW, 1).Font.Bold = True

    ws.Rows(2).RowHeight = 28
    x = PlaceButton(ws, "実行", "Excess_RunQuery", ws.Range("A2"), 70, 2)
    x = PlaceButton(ws, "SQLを見る", "Excess_PreviewQuerySql", ws.Range("A2"), 80, x, CLR_BUTTON_SUB)
    If CanCreateTables() Then x = PlaceButton(ws, "DBに保存", "Excess_SaveQueryToDb", ws.Range("A2"), 80, x, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "一覧へ", "Excess_GoList", ws.Range("A2"), 64, x + 10, CLR_BUTTON_SUB)
    If Not prev Is Nothing Then prev.Activate
    Set CreateQuerySheet = ws
End Function

' デザインに列を書く
Public Sub WriteQueryGrid(ByVal ws As Worksheet, ByVal cols As Collection)
    Dim i As Long, k As Long, a As Variant
    i = 0
    For Each a In cols
        For k = 0 To 7
            If Len(CStr(a(k))) > 0 Then ws.Cells(QG_SRC + k, QG_COL0 + i).Value = CStr(a(k))
        Next
        i = i + 1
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

' クエリを名前で実行して結果を出す（テストからも呼ぶ）
'   シートがなく、DB に同じ名前のクエリがあれば、それを開くシートを作る
Public Function RunQueryNamed(ByVal qn As String) As Boolean
    Dim cn As Object, sql As String, sources As Collection, errs As New Collection, items As Collection, ws As Worksheet, v As Variant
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
    Set items = ReadQueryGrid(ws, errs)
    If errs.Count = 0 And items.Count > 0 Then sql = BuildQuerySql(cn, items, sources, errs)
    If errs.Count > 0 Then
        CloseConn cn
        EndBusy
        ws.Activate
        Notify "クエリ「" & qn & "」のデザインに問題があります（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Function
    End If
    If items.Count = 0 Then
        ' デザインが空なら、前に使った SQL（DB のクエリを開いたときなど）
        sql = GetTextFromRow(ws, QR_SQL_ROW, 1)
        If Len(sql) = 0 Then
            CloseConn cn
            EndBusy
            ws.Activate
            Notify "クエリ「" & qn & "」に列がありません。「列」の行に テーブル.列 を書いてください。", vbExclamation
            Exit Function
        End If
        Set sources = New Collection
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
'   ［DBに保存］のとき、デザインの行の中身と SQL を USysExcessQueries に入れておく。
'   シートのないクエリを開くとき、DB のクエリの SQL が保存したときのままならデザインを戻す。
'   デザインがない（Access で作った）か、SQL が変わっている（Access で直した）ときは、
'   DB の SQL をそのまま実行し、その SQL を 13 行目に見せる。
'==============================================================================
Private Function DesignTableExists(ByVal cn As Object) As Boolean
    Dim rs As Object
    Set rs = cn.OpenSchema(adSchemaTables, Array(Empty, Empty, QDESIGN_TABLE, "TABLE"))
    DesignTableExists = Not rs.EOF
    rs.Close
End Function

' デザインの行（5～12 行）を文字にする（空の列も位置を残す）
Public Function SerializeQueryGrid(ByVal ws As Worksheet) As String
    Dim last As Long, r As Long, c As Long, cells() As String, cols() As String
    last = QG_COL0 - 1
    For r = QG_SRC To QG_NOTE
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > last Then last = c
    Next
    If last < QG_COL0 Then Exit Function
    ReDim cols(0 To last - QG_COL0)
    For c = QG_COL0 To last
        ReDim cells(0 To QG_NOTE - QG_SRC)
        For r = QG_SRC To QG_NOTE
            cells(r - QG_SRC) = CellStr(ws.Cells(r, c).Value)
        Next
        cols(c - QG_COL0) = Join(cells, GRID_CELL_SEP)
    Next
    SerializeQueryGrid = Join(cols, GRID_COL_SEP)
End Function

' 文字にしたデザインを、WriteQueryGrid に渡す形（列ごとの Array）にする
Public Function ParseQueryGrid(ByVal s As String) As Collection
    Dim c As New Collection, col As Variant, parts() As String, a() As Variant, k As Long
    Set ParseQueryGrid = c
    If Len(s) = 0 Then Exit Function
    For Each col In Split(s, GRID_COL_SEP)
        parts = Split(col, GRID_CELL_SEP)
        ReDim a(0 To QG_NOTE - QG_SRC)
        For k = 0 To UBound(a)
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
    design = LoadQueryDesign(cn, qn, savedSql)
    viewSql = ViewSqlText(cn, qn)
    If Len(design) > 0 And NormSql(savedSql) = NormSql(viewSql) Then
        Set ws = CreateQuerySheet(qn, ParseQueryGrid(design), savedSql)
        With ws.Cells(QR_DBSQL_ROW, QG_COL0)
            .Value = "（DB に保存したときのデザインを戻しました）"
            .Font.Size = 8
            .Font.Color = RGB(128, 128, 128)
        End With
    Else
        Set ws = CreateQuerySheet(qn, Nothing, "SELECT * FROM " & Q(qn))
        If Len(design) > 0 Then
            why = "このクエリは DB に保存した後で（Access などで）SQL が変わっているので、デザインは戻さず、DB のクエリをそのまま実行しています。"
        Else
            why = "このクエリには Excess のデザインがありません（Access で作ったものなど）。DB のクエリをそのまま実行しています。"
        End If
        ws.Range("B4").Value = why & "デザインの行に列を書いて［実行］すると、デザインのほうで実行します（［DBに保存］で上書きもできます）。"
        ws.Range("B4").Font.Color = RGB(192, 80, 0)
        ws.Cells(QR_DBSQL_ROW, 1).Value = "DB の SQL"
        ws.Cells(QR_DBSQL_ROW, 1).Font.Size = 9
        ws.Cells(QR_DBSQL_ROW, 1).Font.Color = RGB(64, 64, 64)
        ws.Cells(QR_DBSQL_ROW, 1).Interior.Color = CLR_LABEL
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

' 13 行目に DB の SQL を 1 行にして見せる（長いものは頭だけ。全文は［SQLを見る］で SQL シートに出す）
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
    Dim cn As Object, qn As String, items As Collection, errs As New Collection, sources As Collection, sql As String, dbSql As String
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    qn = SheetQueryName(ws)
    Set cn = OpenConn()
    Set items = ReadQueryGrid(ws, errs)
    If errs.Count = 0 And items.Count > 0 Then sql = BuildQuerySql(cn, items, sources, errs)
    If items.Count = 0 And errs.Count = 0 Then
        ' デザインのない DB のクエリは「SELECT * FROM [クエリ]」で実行しているので、DB に入っている中身の SQL を見せる
        dbSql = ViewSqlText(cn, qn)
        If Len(dbSql) > 0 Then
            sql = dbSql
            ShowDbSql ws, dbSql                 ' 13 行目も今の中身にそろえる
        Else
            sql = GetTextFromRow(ws, QR_SQL_ROW, 1)
        End If
    End If
    CloseConn cn
    If errs.Count > 0 Then
        Notify "クエリのデザインに問題があります（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Function
    End If
    If Len(sql) = 0 Then Notify "クエリ「" & qn & "」に列がありません。「列」の行に テーブル.列 を書いてください。", vbExclamation: Exit Function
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
    Dim cn As Object, cat As Object, cmd As Object, items As Collection, errs As New Collection, sources As Collection
    Dim sql As String, ws As Worksheet, v As Variant, exists As Boolean
    On Error GoTo EH
    If Denied(CanCreateTables(), "クエリの DB への保存") Then Exit Function
    If Not RequireDb() Then Exit Function
    Set ws = FindQuerySheet(qn)
    If ws Is Nothing Then Notify "クエリ「" & qn & "」のシートがありません。", vbExclamation: Exit Function
    BeginBusy
    Set cn = OpenConn()
    Set items = ReadQueryGrid(ws, errs)
    If errs.Count = 0 And items.Count > 0 Then sql = BuildQuerySql(cn, items, sources, errs)
    If items.Count = 0 And errs.Count = 0 Then errs.Add "「列」の行に テーブル.列 を書いてください"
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
    SaveQueryDesign cn, qn, SerializeQueryGrid(ws), ViewSqlText(cn, qn)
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
    Set cat = Nothing
    CloseConn cn
    Notify "クエリを保存できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'==============================================================================
' デザインを読む
'   列ごとの Dictionary: pos, src, label, agg, sort, sortNo, cond, hide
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
        it("cond") = CellStr(ws.Cells(QG_COND, c).Value)
        it("hide") = IsFlag(ws.Cells(QG_HIDE, c).Value)
        If Len(it("src")) = 0 Then
            If Len(it("label") & it("agg") & it("sort") & it("cond")) = 0 Then GoTo NextCol   ' メモだけの列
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
                errs.Add it("pos") & ": テーブル「" & tn & "」は DB にありません"
                GoTo NextItem
            End If
            tn = canon(tn)
            If Not colCache.Exists(tn) Then colCache.Add tn, GetColumnInfos(cn, tn)
            Set infos = colCache(tn)
            If Not needed.Exists(tn) Then needed(tn) = True: neededOrder.Add tn
            If cn_ = "*" Then
                If Len(it("agg")) > 0 Or Len(it("cond")) > 0 Or Len(it("sort")) > 0 Then
                    errs.Add it("pos") & ": 「" & tn & ".*」には集計・並べ替え・条件を付けられません"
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
                errs.Add part("pos") & ": 表示名「" & outName & "」が重なっています（表示名を付けてください）"
            ElseIf IsAggPart(part) And StrComp(outName, part("col"), vbTextCompare) = 0 Then
                errs.Add part("pos") & ": 集計した列の表示名に、元の列名「" & outName & "」と同じ名前は使えません"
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
                errs.Add part("pos") & ": 条件 " & emsg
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
    p("pos") = it("pos")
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

    Set fks = GetRelations(cn)          ' リレーションと、リンクのテーブルへの制約なしの参照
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
            errs.Add "テーブル「" & t & "」は「" & base & "」とリレーションでつながっていません（テーブルのシートの「参照先」でリレーションを作ってください）"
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
' 結果
'==============================================================================
Private Sub WriteQueryResult(ByVal cn As Object, ByVal ws As Worksheet, ByVal qn As String, ByVal sql As String, ByVal sources As Collection)
    Dim rs As Object, n As Long, i As Long, lastC As Long, gridLast As Long, r As Long, c As Long

    ' 先に実行してみて、エラーならシートはそのまま
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Range(ws.Cells(QR_SQL_ROW, 1), ws.Cells(ws.Rows.Count, ws.Columns.Count)).Clear
    PutTextInRow ws, QR_SQL_ROW, 1, sql
    ws.Cells(QR_HEAD_ROW, 1).Value = "結果"
    ws.Cells(QR_HEAD_ROW, 1).Font.Bold = True

    n = WriteRecordset(rs, ws, QR_HEAD_ROW, QR_MAX_ROWS, QR_COL0)
    rs.Close
    lastC = ws.Cells(QR_HEAD_ROW, ws.Columns.Count).End(xlToLeft).Column
    For i = 1 To sources.Count
        ws.Cells(QR_SRC_ROW, QR_COL0 + i - 1).Value = "'" & sources(i)
    Next

    ws.Range("A3").Value = n & " 件（" & Format$(Now, "yyyy/mm/dd hh:nn:ss") & " 時点）" & _
                           IIf(HasFormFor(sources), "　行をダブルクリックすると、その行のデータの画面を開きます", "")
    ws.Range("A3").Font.Color = RGB(110, 110, 110)
    ws.Range("A3").Font.Size = 9

    If lastC >= QR_COL0 Then
        ws.Range(ws.Cells(QR_HEAD_ROW, QR_COL0), ws.Cells(QR_HEAD_ROW + Application.WorksheetFunction.Max(n, 1), lastC)).AutoFilter
        ' 列幅は結果に合わせる（14～50）。デザインの列も同じ幅
        gridLast = lastC
        For r = QG_SRC To QG_NOTE
            c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
            If c > gridLast Then gridLast = c
        Next
        ws.Range(ws.Cells(QR_HEAD_ROW, QR_COL0), ws.Cells(QR_HEAD_ROW + Application.WorksheetFunction.Min(Application.WorksheetFunction.Max(n, 1), 500), lastC)).Columns.AutoFit
        For i = QR_COL0 To gridLast
            If ws.Columns(i).ColumnWidth > 50 Then ws.Columns(i).ColumnWidth = 50
            If ws.Columns(i).ColumnWidth < 14 Then ws.Columns(i).ColumnWidth = 14
        Next
    End If

    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.DisplayGridlines = True
    ws.Cells(QR_FIRST_ROW, QR_COL0).Select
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

'------------------------------------------------------------------------------
' 列の候補（デザインの「列」のプルダウン）。一覧の更新のときに呼ぶ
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
