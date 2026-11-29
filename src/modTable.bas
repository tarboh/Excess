Attribute VB_Name = "modTable"
'==============================================================================
' Excess - テーブル管理シート（T_テーブル名）
'
'   上に列の定義（横向き。シートの 1 列が DB の 1 列）、下にレコード。
'   定義を書き換えて［定義を反映］、データを書き換えて［データを保存］。
'   列の順番は［列を左へ］［列を右へ］でシートの上で入れ替え、［定義を反映］で DB の順番も変える。
'
'   行:  1 テーブル名 / 2 ボタン / 3 案内 / 4 元の列名（非表示）
'        5 データ型 / 6 サイズ / 7 主キー / 8 必須 / 9 インデックス / 10 既定値
'        11 参照先 / 12 説明 / 13 列名（＝レコードの見出し） / 14～ レコード
'   列:  A 見出し・状態（削除の印など） / B 読み込んだときの主キー（非表示） / C～ DB の列
'==============================================================================
Option Explicit

Public Const TR_ORIG As Long = 4
Public Const TR_TYPE As Long = 5
Public Const TR_SIZE As Long = 6
Public Const TR_PK As Long = 7
Public Const TR_REQ As Long = 8
Public Const TR_IDX As Long = 9
Public Const TR_DEFAULT As Long = 10
Public Const TR_REF As Long = 11
Public Const TR_DESC As Long = 12
Public Const TR_NAME As Long = 13
Public Const TR_FIRST As Long = 14
Public Const TC_STATUS As Long = 1
Public Const TC_KEY As Long = 2
Public Const TC_FIRST As Long = 3

Public Const ST_CHANGED As String = "変更"
Public Const ST_NEW As String = "追加"
Public Const ST_DELETE As String = "削除"

Private Const T_MAX_ROWS As Long = 100000
Private Const NO_KEY As String = "-"          ' 主キーのないテーブルの、読み込んだ行の印
Private Const MAX_ERRORS As Long = 200
Private Const LK_DEF As String = "def"        ' データを変更中なので、定義をロック
Private Const LK_DATA As String = "data"      ' 定義を変更中なので、データをロック

Public Const SH_LOOKUP As String = "_参照候補"   ' 参照の列のプルダウンの候補（非表示）。1 行目は「シート名|列名」
Private g_StatusSet As Boolean                ' ステータスバーに参照先の名前を出しているか

Private g_DefCache As Object                 ' シート名 → （列名 → DB の列の定義）。変えたセルの判定に使う

Public Function TableSheetName(ByVal t As String) As String
    TableSheetName = SafeSheetName(TABLE_PREFIX & t)
End Function

Public Function IsTableSheet(ByVal ws As Worksheet) As Boolean
    IsTableSheet = (CStr(ws.Range("A1").Value) = "テーブル" And Left$(ws.Name, Len(TABLE_PREFIX)) = TABLE_PREFIX _
                    And Len(CStr(ws.Range("B1").Value)) > 0)
End Function

Public Function SheetTableName(ByVal ws As Worksheet) As String
    SheetTableName = CStr(ws.Range("B1").Value)
End Function

' 今の DB とは別の DB から読み込んだシートか
Public Function SheetFromOtherDb(ByVal ws As Worksheet) As Boolean
    SheetFromOtherDb = (StrComp(CStr(ws.Range("B3").Value), GetDbPath(), vbTextCompare) <> 0)
End Function

Private Function RefuseOtherDb(ByVal ws As Worksheet) As Boolean
    If Not SheetFromOtherDb(ws) Then Exit Function
    Notify "このシートは別の DB から読み込んだものです。" & vbCrLf & CStr(ws.Range("B3").Value) & vbCrLf & vbCrLf & _
           "［再読込］で今の DB から読み直してください。", vbExclamation
    RefuseOtherDb = True
End Function

' リンクのテーブルのシートか（B5 にリンク先のファイルを書いておく）
Public Function IsLinkSheet(ByVal ws As Worksheet) As Boolean
    IsLinkSheet = (Len(CStr(ws.Range("B5").Value)) > 0)
End Function

Private Function RefuseLink(ByVal ws As Worksheet) As Boolean
    If Not IsLinkSheet(ws) Then Exit Function
    Notify "「" & SheetTableName(ws) & "」はリンクのテーブルです。列の定義は、リンク先の DB で変えてください。" & vbCrLf & _
           CStr(ws.Range("B5").Value), vbExclamation
    RefuseLink = True
End Function

Private Function ActiveTableSheet() As Worksheet
    If TypeName(ActiveSheet) = "Worksheet" Then
        If IsTableSheet(ActiveSheet) Then
            Set ActiveTableSheet = ActiveSheet
            If ActiveSheet.ProtectContents Then ProtectTableSheet ActiveSheet   ' マクロから書けるように
            Exit Function
        End If
    End If
    Notify "テーブルのシート（T_ で始まるシート）で押してください。", vbExclamation
End Function

'==============================================================================
' シートを開く・作り直す
'==============================================================================
' テーブルのシートを開く（なければ作って DB から読み込む）
Public Function OpenTableSheet(ByVal cn As Object, ByVal t As String) As Worksheet
    Dim ws As Worksheet
    Set ws = GetSheet(TableSheetName(t))
    If Not ws Is Nothing Then
        If Not IsTableSheet(ws) Then Err.Raise vbObjectError + 2003, "Excess", "「" & ws.Name & "」という別のシートがあります。名前を変えてください。"
        If SheetFromOtherDb(ws) Then RenderTableSheet cn, ws, t
    Else
        Set ws = EnsureSheet(TableSheetName(t))
        RenderTableSheet cn, ws, t
    End If
    ws.Activate
    Set OpenTableSheet = ws
End Function

' DB の定義とデータでシートを作り直す
Public Sub RenderTableSheet(ByVal cn As Object, ByVal ws As Worksheet, ByVal t As String)
    Dim cols As Collection, infos As Collection, col As Variant, info As Variant, c As Long, n As Long, i As Long, j As Long
    Dim canEdit As Boolean, names As New Collection, pkIdx As New Collection, rs As Object, sql As String
    Dim data As Variant, out() As Variant, keys() As Variant, nR As Long, nC As Long, v As Variant, k As String
    Dim kp As Variant, cut As Long, truncated As Boolean, labels As Variant, typ As String, folded As Boolean
    Dim msg As String, x As Single, lastC As Long, linkSrc As String

    If Not TableExists(cn, t) Then Err.Raise vbObjectError + 2001, "Excess", "テーブル「" & t & "」が DB にありません。"
    Set cols = DbTableDef(cn, t)
    RememberDef ws, cols
    Set infos = GetColumnInfos(cn, t)
    linkSrc = LinkSource(cn, t)
    canEdit = CanCreateTables() And Len(linkSrc) = 0      ' リンクのテーブルの定義は変えられない
    folded = (CStr(ws.Range("B2").Value) = "1")

    If ws.ProtectContents Then ws.Unprotect          ' 読み直すと、保存していない変更はなくなるのでロックも外す
    On Error Resume Next
    ws.Cells.Validation.Delete
    ws.Cells.ClearComments
    On Error GoTo 0
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Cells.Clear
    ws.Rows.Hidden = False
    ws.Columns.Hidden = False
    DeleteShapes ws
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(112, 173, 71)

    ' --- 見出し --------------------------------------------------------------
    ws.Range("A1").Value = "テーブル"
    ws.Range("A1").Font.Color = RGB(128, 128, 128)
    ws.Range("A1").Font.Size = 9
    ws.Range("B1").Value = "'" & t
    With ws.Cells(1, TC_FIRST)
        .Value = "'" & t
        .Font.Bold = True
        .Font.Size = 14
    End With
    ws.Rows(1).RowHeight = 26
    If folded Then ws.Range("B2").Value = "1"
    ws.Range("B3").Value = "'" & GetDbPath()     ' どの DB から読み込んだか
    If Len(linkSrc) > 0 Then ws.Range("B5").Value = "'" & linkSrc   ' リンクのテーブルなら、リンク先

    ws.Range(ws.Rows(TR_ORIG), ws.Rows(TR_NAME)).NumberFormat = "@"
    labels = Array("元の列名", "データ型", "サイズ", "主キー（組合せ可）", "必須", "インデックス", "既定値", "参照先", "説明", "列名")
    For i = 0 To UBound(labels)
        ws.Cells(TR_ORIG + i, TC_STATUS).Value = labels(i)
    Next
    With ws.Range(ws.Cells(TR_TYPE, TC_STATUS), ws.Cells(TR_DESC, TC_STATUS))
        .Interior.Color = CLR_LABEL
        .Font.Size = 9
        .Font.Color = RGB(64, 64, 64)
    End With

    ' --- 列の定義 ------------------------------------------------------------
    n = cols.Count
    c = TC_FIRST
    For Each col In cols
        PutText ws.Cells(TR_ORIG, c), col("name")
        PutText ws.Cells(TR_NAME, c), col("name")
        ws.Cells(TR_TYPE, c).Value = col("type")
        PutText ws.Cells(TR_SIZE, c), SizeTextOf(col)
        If col("pk") Then ws.Cells(TR_PK, c).Value = "○"
        If ReqOf(col) Then ws.Cells(TR_REQ, c).Value = "○"
        ws.Cells(TR_IDX, c).Value = IdxTextOf(col)
        PutText ws.Cells(TR_DEFAULT, c), col("default")   ' 'abc' のような値の先頭の ' が消えないように
        PutText ws.Cells(TR_REF, c), col("ref")
        PutText ws.Cells(TR_DESC, c), col("desc")
        c = c + 1
    Next
    lastC = TC_FIRST + n - 1
    If n > 0 Then
        With ws.Range(ws.Cells(TR_TYPE, TC_FIRST), ws.Cells(TR_DESC, lastC))
            .Interior.Color = IIf(canEdit, CLR_INPUT, CLR_HINT)
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(210, 210, 210)
            .Font.Size = 9
        End With
        ws.Range(ws.Cells(TR_PK, TC_FIRST), ws.Cells(TR_REQ, lastC)).HorizontalAlignment = xlCenter
    End If
    With ws.Range(ws.Cells(TR_NAME, TC_STATUS), ws.Cells(TR_NAME, Application.WorksheetFunction.Max(lastC, TC_STATUS)))
        .Interior.Color = CLR_HEADER
        .Font.Color = CLR_HEADER_FONT
        .Font.Bold = True
    End With
    If canEdit Then
        ' 右の空いた列に書けば列を足せるように、少し先まで選べるようにしておく
        With ws.Range(ws.Cells(TR_TYPE, TC_FIRST), ws.Cells(TR_TYPE, lastC + 30))
            .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=TYPE_LIST
        End With
        With ws.Range(ws.Cells(TR_PK, TC_FIRST), ws.Cells(TR_PK, lastC + 30)).Validation
            .Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:="○"
            .InputTitle = "主キー"
            .InputMessage = "○を付けた列が主キーになります。" & vbLf & _
                            "複数の列に○を付けると、それらの組み合わせで 1 つの主キー（複合主キー）になります。" & vbLf & _
                            "（複合主キーの 1 列だけを、ほかのテーブルの参照先にはできません）"
            .ShowInput = True
        End With
        ws.Range(ws.Cells(TR_REQ, TC_FIRST), ws.Cells(TR_REQ, lastC + 30)).Validation.Add _
            Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:="○"
        With ws.Range(ws.Cells(TR_REF, TC_FIRST), ws.Cells(TR_REF, lastC + 30)).Validation
            .Add Type:=xlValidateInputOnly
            .InputTitle = "参照先"
            .InputMessage = "「テーブル名.列名」の形で書くと、リレーションを作ります。" & vbLf & _
                            "参照できるのは、1 列だけの主キーか、一意のインデックスがある列です。"
            .ShowInput = True
        End With
        ws.Range(ws.Cells(TR_IDX, TC_FIRST), ws.Cells(TR_IDX, lastC + 30)).Validation.Add _
            Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=IDX_LIST
    End If

    ' --- レコード ------------------------------------------------------------
    nC = infos.Count
    j = 0
    For Each info In infos
        j = j + 1
        names.Add Q(info("name"))
        If info("pk") Then pkIdx.Add j
    Next
    If nC > 0 Then
        sql = "SELECT " & JoinCollection(names, ", ") & " FROM " & Q(t)
        If pkIdx.Count > 0 Then
            sql = sql & " ORDER BY "
            For i = 1 To pkIdx.Count
                sql = sql & IIf(i > 1, ", ", "") & names(pkIdx(i))
            Next
        End If
        Set rs = CreateObject("ADODB.Recordset")
        rs.Open sql, cn, adOpenForwardOnly, adLockReadOnly, adCmdText
        If Not rs.EOF Then data = rs.GetRows(T_MAX_ROWS + 1)
        rs.Close
    End If

    ' 列ごとの表示形式（レコードの部分）
    j = 0
    For Each info In infos
        j = j + 1
        c = TC_FIRST + j - 1
        typ = TypeLabelFromInfo(info)
        With ws.Range(ws.Cells(TR_FIRST, c), ws.Cells(ws.Rows.Count, c))
            Select Case typ
                Case "テキスト", "長いテキスト", "GUID": .NumberFormat = "@"
                Case "日付/時刻": .NumberFormat = "yyyy/mm/dd hh:mm"
                Case "通貨": .NumberFormat = "#,##0"
                Case Else: .NumberFormat = "General"
            End Select
        End With
    Next
    ws.Range(ws.Cells(TR_FIRST, TC_KEY), ws.Cells(ws.Rows.Count, TC_KEY)).NumberFormat = "@"

    If IsArray(data) Then
        nR = UBound(data, 2) + 1
        If nR > T_MAX_ROWS Then nR = T_MAX_ROWS: truncated = True
        ReDim out(1 To nR, 1 To nC)
        ReDim keys(1 To nR, 1 To 1)
        For i = 1 To nR
            For j = 1 To nC
                v = data(j - 1, i - 1)
                If IsNull(v) Then
                    out(i, j) = Empty
                ElseIf VarType(v) = vbString Then
                    If Len(v) > 32767 Then v = Left$(v, 32767): cut = cut + 1
                    out(i, j) = CStr(v)
                ElseIf VarType(v) = vbDecimal Then
                    out(i, j) = CDbl(v)
                ElseIf IsArray(v) Then
                    out(i, j) = "(バイナリ)"
                Else
                    out(i, j) = v
                End If
            Next
            If pkIdx.Count = 0 Then
                keys(i, 1) = NO_KEY
            Else
                k = ""
                For Each kp In pkIdx
                    If kp <> pkIdx(1) Then k = k & vbTab
                    k = k & KeyPart(data(kp - 1, i - 1))
                Next
                keys(i, 1) = k
            End If
        Next
        ws.Cells(TR_FIRST, TC_FIRST).Resize(nR, nC).Value = out
        ws.Cells(TR_FIRST, TC_KEY).Resize(nR, 1).Value = keys
        ' 日付は時刻のある値があるときだけ時刻も、通貨は端数があるときだけ小数も出す
        j = 0
        For Each info In infos
            j = j + 1
            Select Case info("adoType")
                Case adDate
                    ws.Range(ws.Cells(TR_FIRST, TC_FIRST + j - 1), ws.Cells(ws.Rows.Count, TC_FIRST + j - 1)).NumberFormat = _
                        IIf(ColumnHasFraction(data, j - 1, nR), "yyyy/mm/dd hh:mm", "yyyy/mm/dd")
                Case adCurrency
                    If ColumnHasFraction(data, j - 1, nR) Then _
                        ws.Range(ws.Cells(TR_FIRST, TC_FIRST + j - 1), ws.Cells(ws.Rows.Count, TC_FIRST + j - 1)).NumberFormat = "#,##0.00##"
            End Select
        Next
    End If

    ' オートナンバーの列: 見出しに「（自動）」と出し（中身は列名のまま）、データは灰色にする
    j = 0
    For Each info In infos
        j = j + 1
        If info("autoinc") Then ws.Cells(TR_NAME, TC_FIRST + j - 1).NumberFormat = "@""（自動）"""
    Next
    PaintAutoColumns ws

    ' 参照先のある列は、参照先の「キー : 名前」から選べるようにする
    SetupRefLists cn, ws, cols

    ' 列幅は中身に合わせる（8～40）
    If nC > 0 Then
        ws.Range(ws.Cells(TR_TYPE, TC_FIRST), ws.Cells(TR_FIRST + Application.WorksheetFunction.Min(nR, 300), TC_FIRST + nC - 1)).Columns.AutoFit
        j = 0
        For Each info In infos
            j = j + 1
            c = TC_FIRST + j - 1
            If ws.Columns(c).ColumnWidth < 8 Then ws.Columns(c).ColumnWidth = 8
            If ws.Columns(c).ColumnWidth > 40 Or TypeLabelFromInfo(info) = "長いテキスト" Then ws.Columns(c).ColumnWidth = 40
        Next
    End If

    ' 状態の列（削除の印）
    With ws.Range(ws.Cells(TR_FIRST, TC_STATUS), ws.Cells(ws.Rows.Count, TC_STATUS))
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:=ST_DELETE
        .Validation.ShowError = False
        .Font.Color = RGB(192, 80, 0)
        .Font.Size = 9
        .HorizontalAlignment = xlCenter
    End With
    ws.Columns(TC_STATUS).ColumnWidth = 15
    ws.Columns(TC_KEY).ColumnWidth = 6

    ' --- 案内とボタン（列幅を決めた後に置く） -------------------------------
    msg = nR & " 件" & IIf(truncated, "（" & T_MAX_ROWS & " 件まで表示）", "") & "（" & Format$(Now, "hh:nn:ss") & " 時点）"
    If Len(linkSrc) > 0 Then msg = "リンク: " & linkSrc & "（定義はリンク先で変えます）　" & msg
    If pkIdx.Count = 0 And nC > 0 Then msg = msg & "　主キーがないので、読み込んだ行は変えられません（下に書いて追加はできます）"
    If cut > 0 Then msg = msg & "　※ 32767 文字を超える値は途中まで表示しています（その列を変えなければ DB はそのまま）"
    If AutoColumns(ws).Count > 0 Then msg = msg & "　灰色の（自動）の列は、新しい行では空欄のままに（保存のときに番号が振られます）"
    ws.Cells(3, TC_FIRST).Value = msg
    ws.Cells(3, TC_FIRST).Font.Color = RGB(110, 110, 110)
    ws.Cells(3, TC_FIRST).Font.Size = 9
    ws.Range("A3").Value = "削除はA列で"
    ws.Range("A3").Font.Size = 8
    ws.Range("A3").Font.Color = RGB(150, 150, 150)

    ws.Rows(2).RowHeight = 28
    x = PlaceButton(ws, "データを保存", "Excess_SaveTableData", ws.Range("A2"), 96, 2)
    x = PlaceButton(ws, "再読込", "Excess_ReloadTable", ws.Range("A2"), 64, x, CLR_BUTTON_SUB)
    If canEdit Then
        x = PlaceButton(ws, "定義を反映", "Excess_ApplyTableDef", ws.Range("A2"), 88, x + 10, RGB(237, 125, 49))
        x = PlaceButton(ws, "列を追加", "Excess_AddTableColumn", ws.Range("A2"), 70, x, RGB(237, 125, 49))
        x = PlaceButton(ws, "← 列を左へ", "Excess_MoveColumnLeft", ws.Range("A2"), 76, x, RGB(237, 125, 49))
        x = PlaceButton(ws, "列を右へ →", "Excess_MoveColumnRight", ws.Range("A2"), 76, x, RGB(237, 125, 49))
    End If
    If CanDropTables() And Len(linkSrc) = 0 Then x = PlaceButton(ws, "列を削除", "Excess_DropTableColumn", ws.Range("A2"), 70, x, CLR_BUTTON_DANGER)
    x = PlaceButton(ws, IIf(folded, "定義をひらく", "定義をたたむ"), "Excess_ToggleTableDef", ws.Range("A2"), 88, x + 10, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "画面を開く", "Excess_OpenFormFromTable", ws.Range("A2"), 80, x + 10, CLR_BUTTON_FORM)
    x = PlaceButton(ws, "一覧へ", "Excess_GoList", ws.Range("A2"), 64, x, CLR_BUTTON_SUB)

    ws.Rows(TR_ORIG).Hidden = True
    ws.Columns(TC_KEY).Hidden = True
    If folded Then ws.Range(ws.Rows(TR_TYPE), ws.Rows(TR_DESC)).Hidden = True

    On Error Resume Next
    ws.Activate
    ActiveWindow.FreezePanes = False
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ws.Cells(TR_FIRST, TC_FIRST).Select
    ActiveWindow.FreezePanes = True
    ActiveWindow.DisplayGridlines = True
    On Error GoTo 0
    ' リンクのテーブルは、定義の行をいつも保護しておく
    If Len(linkSrc) > 0 Then SetTableLock ws, LK_DEF
    g_LastMessage = t & ": " & nR & " 件"
End Sub

Private Function KeyPart(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        KeyPart = Format$(v, "yyyy/mm/dd hh:nn:ss")
    Else
        KeyPart = CStr(v)
    End If
End Function

' DB にあるオートナンバーの列（の列番号）
Private Function AutoColumns(ByVal ws As Worksheet) As Collection
    Dim c As Long, out As New Collection
    For c = TC_FIRST To LastDbCol(ws)
        If CStr(ws.Cells(TR_TYPE, c).Value) = "オートナンバー" And Len(CStr(ws.Cells(TR_ORIG, c).Value)) > 0 Then out.Add c
    Next
    Set AutoColumns = out
End Function

' データの部分の色を消して、オートナンバーの列だけ灰色にする
Private Sub PaintAutoColumns(ByVal ws As Worksheet, Optional ByVal clearFirst As Boolean = False)
    Dim c As Variant
    If clearFirst Then ws.Range(ws.Cells(TR_FIRST, TC_FIRST), ws.Cells(ws.Rows.Count, ws.Columns.Count)).Interior.Pattern = xlNone
    For Each c In AutoColumns(ws)
        With ws.Range(ws.Cells(TR_FIRST, c), ws.Cells(ws.Rows.Count, c))
            .Interior.Color = CLR_AUTO
            .Font.Color = RGB(89, 89, 89)
        End With
    Next
End Sub

' 文字のままセルに書く（先頭の ' や = もそのまま残す）
Private Sub PutText(ByVal cell As Range, ByVal s As String)
    If Len(s) = 0 Then
        cell.ClearContents
    Else
        cell.Value = "'" & s
    End If
End Sub

' 列 j の値に端数（日付なら時刻）があるか
Private Function ColumnHasFraction(ByVal data As Variant, ByVal j As Long, ByVal nR As Long) As Boolean
    Dim i As Long, v As Variant
    For i = 0 To nR - 1
        v = data(j, i)
        If Not IsNull(v) Then
            If CDbl(v) <> Int(CDbl(v)) Then ColumnHasFraction = True: Exit Function
        End If
    Next
End Function

' 定義の右端の列（なければ TC_FIRST - 1）
Public Function LastDefCol(ByVal ws As Worksheet) As Long
    Dim r As Long, c As Long
    LastDefCol = TC_FIRST - 1
    For r = TR_ORIG To TR_NAME
        c = ws.Cells(r, ws.Columns.Count).End(xlToLeft).Column
        If c > LastDefCol And Len(CStr(ws.Cells(r, c).Value)) > 0 Then LastDefCol = c
    Next
End Function

' DB の列（元の列名がある列）の右端
Private Function LastDbCol(ByVal ws As Worksheet) As Long
    Dim c As Long
    c = ws.Cells(TR_ORIG, ws.Columns.Count).End(xlToLeft).Column
    If c < TC_FIRST Then c = TC_FIRST - 1
    LastDbCol = c
End Function

Private Function LastRecordRow(ByVal ws As Worksheet, ByVal lastC As Long) As Long
    Dim f As Range
    If lastC < TC_FIRST Then lastC = TC_FIRST
    Set f = ws.Range(ws.Cells(TR_FIRST, 1), ws.Cells(ws.Rows.Count, lastC)).Find( _
            What:="*", LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If f Is Nothing Then LastRecordRow = TR_FIRST - 1 Else LastRecordRow = f.Row
End Function

'==============================================================================
' シートの変更に印を付ける（ThisWorkbook の Workbook_SheetChange から呼ぶ）
'==============================================================================
Public Sub Excess_OnSheetChange(ByVal Sh As Object, ByVal Target As Range)
    Dim ws As Worksheet, rng As Range, area As Range, r As Long, lastC As Long, lastR As Long
    Dim autoCols As Collection, ac As Variant, note As String, lockNote As String, undone As Boolean
    On Error GoTo Done
    If TypeName(Sh) <> "Worksheet" Then Exit Sub
    Set ws = Sh
    If Not IsTableSheet(ws) Then Exit Sub
    Application.EnableEvents = False
    If ws.ProtectContents Then ProtectTableSheet ws     ' 開き直した後でもマクロから書けるように

    ' 定義とデータを一度に変えたら（列ごと消したなど）、取り消す
    If Not Intersect(Target, ws.Range(ws.Rows(TR_TYPE), ws.Rows(TR_NAME))) Is Nothing And _
       Not Intersect(Target, ws.Range(ws.Rows(TR_FIRST), ws.Rows(ws.Rows.Count))) Is Nothing Then
        On Error Resume Next
        Application.Undo
        undone = (Err.Number = 0)
        On Error GoTo Done
        If undone Then
            Notify "列の定義とレコードは、一度にまとめては変えられません。" & vbCrLf & _
                   "定義を変えて［定義を反映］、データを変えて［データを保存］と、片方ずつ進めてください。", vbExclamation
            GoTo Done
        End If
    End If

    ' 参照の列でプルダウンから選んだ「キー : 名前」は、キーだけにする
    If LastDbCol(ws) >= TC_FIRST Then Set rng = Intersect(Target, ws.Range(ws.Cells(TR_FIRST, TC_FIRST), ws.Cells(ws.Rows.Count, LastDbCol(ws))))
    If Not rng Is Nothing Then
        If rng.Cells.CountLarge <= 100000 Then StripLookupLabels ws, rng
    End If

    ' 定義の部分は、DB の定義と違うセルを橙にする（同じに戻したら橙を消す）
    Set rng = Intersect(Target, ws.Range(ws.Cells(TR_TYPE, TC_FIRST), _
              ws.Cells(TR_NAME, Application.WorksheetFunction.Max(LastDefCol(ws), LastDbCol(ws)) + 30)))
    If Not rng Is Nothing Then
        If rng.Cells.CountLarge <= 10000 Then MarkDefCells ws, rng
    End If

    ' レコードの部分は、A 列に「変更」「追加」の印
    lastC = LastDbCol(ws)
    Set autoCols = AutoColumns(ws)
    If lastC >= TC_FIRST Then
        Set rng = Intersect(Target, ws.Range(ws.Cells(TR_FIRST, TC_FIRST), ws.Cells(ws.Rows.Count, ws.Columns.Count)))
        If Not rng Is Nothing Then
            lastR = LastRecordRow(ws, lastC)
            For Each area In rng.Areas
                For r = area.Row To Application.WorksheetFunction.Min(area.Row + area.Rows.Count - 1, lastR)
                    If CStr(ws.Cells(r, TC_STATUS).Value) <> ST_DELETE Then
                        If Len(CStr(ws.Cells(r, TC_KEY).Value)) > 0 Then
                            ws.Cells(r, TC_STATUS).Value = ST_CHANGED
                        ElseIf Application.WorksheetFunction.CountA(ws.Range(ws.Cells(r, TC_FIRST), ws.Cells(r, lastC))) > 0 Then
                            ws.Cells(r, TC_STATUS).Value = ST_NEW
                        End If
                    End If
                    ' オートナンバーの列に書いたら、3 行目で知らせる（止めはしない）
                    For Each ac In autoCols
                        If Not Intersect(Target, ws.Cells(r, ac)) Is Nothing Then
                            If Len(CStr(ws.Cells(r, TC_KEY).Value)) > 0 Then
                                note = ColLetter(CLng(ac)) & " 列（" & ws.Cells(TR_ORIG, ac).Value & "）はオートナンバーなので、読み込んだ行の番号は変えられません（保存するとエラーになります。［再読込］で戻せます）。"
                            ElseIf Not IsBlankValue(ws.Cells(r, ac).Value) Then
                                note = ColLetter(CLng(ac)) & " 列（" & ws.Cells(TR_ORIG, ac).Value & "）はオートナンバーです。空欄のままにすると、保存のときに自動で番号が振られます（書いた番号はそのまま使います）。"
                            End If
                        End If
                    Next
                Next
            Next
        End If
    End If
    ' 定義かデータの片方を変えたら、もう片方にロックをかける
    If Not Intersect(Target, ws.Range(ws.Rows(TR_TYPE), ws.Rows(ws.Rows.Count))) Is Nothing Then lockNote = UpdateTableLock(ws)
    If Len(lockNote) > 0 And Len(note) > 0 Then note = lockNote & "　" & note Else note = lockNote & note
    If Len(note) > 0 Then
        With ws.Cells(3, TC_FIRST)
            .Value = note
            .Font.Color = RGB(192, 80, 0)
        End With
    End If
Done:
    Application.EnableEvents = True
End Sub

'==============================================================================
' 参照の列のプルダウン
'   参照先の「キー : 名前」を非表示のシートに書き、入力規則のリストにする。
'   選ぶと変更のイベントでキーだけに直す（DB に入るのはキー）。キーを直接打ってもよい。
'   入れた後は、セルを選ぶとステータスバーに「キー : 名前」を出す。
'==============================================================================
Private Function LookupSheet() As Worksheet
    Dim lk As Worksheet, prev As Object
    Set lk = GetSheet(SH_LOOKUP)
    If lk Is Nothing Then
        Set prev = ActiveSheet
        Set lk = EnsureSheet(SH_LOOKUP)
        lk.Cells.NumberFormat = "@"
        lk.Visible = xlSheetVeryHidden
        On Error Resume Next
        prev.Activate
        On Error GoTo 0
    End If
    Set LookupSheet = lk
End Function

' 候補のシートで、このシートのこの列の候補がある列（なければ 0）
Private Function LookupColumn(ByVal lk As Worksheet, ByVal ws As Worksheet, ByVal colName As String) As Long
    Dim m As Variant
    m = Application.Match(ws.Name & "|" & colName, lk.Rows(1), 0)
    If Not IsError(m) Then LookupColumn = CLng(m)
End Function

Private Sub SetupRefLists(ByVal cn As Object, ByVal ws As Worksheet, ByVal cols As Collection)
    Dim lk As Worksheet, col As Variant, a() As String, items As Collection, map As Object, it As Variant
    Dim c As Long, lc As Long, lastLc As Long, n As Long, i As Long, out() As Variant, pre As String

    ' このシートの古い候補を消す
    Set lk = GetSheet(SH_LOOKUP)
    pre = ws.Name & "|"
    If Not lk Is Nothing Then
        lastLc = lk.Cells(1, lk.Columns.Count).End(xlToLeft).Column
        For c = 1 To lastLc
            If Left$(CStr(lk.Cells(1, c).Value), Len(pre)) = pre Then lk.Columns(c).ClearContents
        Next
    End If

    c = TC_FIRST
    For Each col In cols
        If Len(col("ref")) > 0 Then
            a = Split(col("ref"), ".")
            Set items = Nothing
            If UBound(a) = 1 Then
                On Error Resume Next
                If TableExists(cn, Trim$(a(0))) Then Set items = LookupItemsBy(cn, Trim$(a(0)), Trim$(a(1)), map)
                If Err.Number <> 0 Then Set items = Nothing
                On Error GoTo 0
            End If
            If Not items Is Nothing Then
                If items.Count > 0 Then
                    If lk Is Nothing Then Set lk = LookupSheet()
                    ' 空いている列を使う
                    lastLc = lk.Cells(1, lk.Columns.Count).End(xlToLeft).Column
                    For lc = 1 To lastLc + 1
                        If Len(CStr(lk.Cells(1, lc).Value)) = 0 Then Exit For
                    Next
                    n = items.Count
                    ReDim out(1 To n + 1, 1 To 1)
                    out(1, 1) = pre & col("name")
                    i = 1
                    For Each it In items
                        i = i + 1
                        out(i, 1) = it
                    Next
                    lk.Cells(1, lc).Resize(n + 1, 1).Value = out
                    With ws.Range(ws.Cells(TR_FIRST, c), ws.Cells(ws.Rows.Count, c)).Validation
                        .Delete
                        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, _
                             Formula1:="='" & SH_LOOKUP & "'!" & lk.Range(lk.Cells(2, lc), lk.Cells(n + 1, lc)).Address
                        .IgnoreBlank = True
                        .ShowError = False
                    End With
                End If
            End If
        End If
        c = c + 1
    Next
End Sub

' プルダウンで選んだ「キー : 名前」を、キーだけにする（変更のイベントから）
Private Sub StripLookupLabels(ByVal ws As Worksheet, ByVal rng As Range)
    Dim cell As Range, s As String
    For Each cell In rng.Cells
        If VarType(cell.Value) = vbString Then
            s = cell.Value
            If InStr(s, LIST_SEP) > 0 Then
                If Len(CStr(ws.Cells(TR_REF, cell.Column).Value)) > 0 Then cell.Value = ParseKeyText(s)
            End If
        End If
    Next
End Sub

' 参照の列のセルなら、参照先の「キー : 名前」（なければ空）
Public Function RefCaption(ByVal ws As Worksheet, ByVal Target As Range) As String
    Dim ref As String, lk As Worksheet, hc As Long, k As String, m As Variant, pat As String
    If Target.CountLarge <> 1 Then Exit Function
    If Target.Row < TR_FIRST Or Target.Column < TC_FIRST Then Exit Function
    ref = CStr(ws.Cells(TR_REF, Target.Column).Value)
    If Len(ref) = 0 Or IsBlankValue(Target.Value) Then Exit Function
    Set lk = GetSheet(SH_LOOKUP)
    If lk Is Nothing Then Exit Function
    hc = LookupColumn(lk, ws, CStr(ws.Cells(TR_ORIG, Target.Column).Value))
    If hc = 0 Then Exit Function
    k = KeyText(Target.Value)
    pat = Replace(Replace(Replace(k, "~", "~~"), "*", "~*"), "?", "~?")
    m = Application.Match(pat & LIST_SEP & "*", lk.Columns(hc), 0)
    If IsError(m) Then m = Application.Match(pat, lk.Columns(hc), 0)
    If IsError(m) Then
        RefCaption = ref & " に「" & k & "」はありません（参照先に足したばかりなら［再読込］で候補が新しくなります）"
    Else
        RefCaption = CStr(ws.Cells(TR_ORIG, Target.Column).Value) & " → " & ref & "　" & CStr(lk.Cells(CLng(m), hc).Value)
    End If
End Function

' セルを選んだとき（ThisWorkbook の Workbook_SheetSelectionChange から呼ぶ）
Public Sub Excess_OnSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    Dim s As String
    On Error GoTo Done
    If TypeName(Sh) = "Worksheet" Then
        If IsTableSheet(Sh) Then s = RefCaption(Sh, Target)
    End If
Done:
    On Error Resume Next
    If Len(s) > 0 Then
        Application.StatusBar = s
        g_StatusSet = True
    ElseIf g_StatusSet Then
        Application.StatusBar = False
        g_StatusSet = False
    End If
End Sub

'==============================================================================
' 定義の変えたセルの印
'   読み込んだときの DB の定義を覚えておき、それと違うセルだけを橙にする。
'   （空のセルで Del を押しただけ、などは変更にしない）
'==============================================================================
Private Sub RememberDef(ByVal ws As Worksheet, ByVal cols As Collection)
    Dim d As Object, col As Variant
    If g_DefCache Is Nothing Then Set g_DefCache = CreateObject("Scripting.Dictionary")
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    For Each col In cols
        Set d(CStr(col("name"))) = col
    Next
    Set g_DefCache(ws.Name) = d
End Sub

' 読み込んだときの定義（ブックを開き直した後などで覚えていなければ DB から読む。読めなければ Nothing）
Private Function RememberedDef(ByVal ws As Worksheet) As Object
    Dim cn As Object
    If Not g_DefCache Is Nothing Then
        If g_DefCache.Exists(ws.Name) Then Set RememberedDef = g_DefCache(ws.Name): Exit Function
    End If
    If SheetFromOtherDb(ws) Then Exit Function
    On Error GoTo EH
    Set cn = OpenConn()
    If TableExists(cn, SheetTableName(ws)) Then RememberDef ws, DbTableDef(cn, SheetTableName(ws))
    CloseConn cn
    If Not g_DefCache Is Nothing Then
        If g_DefCache.Exists(ws.Name) Then Set RememberedDef = g_DefCache(ws.Name)
    End If
    Exit Function
EH:
    CloseConn cn
End Function

' 定義の行 r に、DB の定義 col を書いたときの文字
Private Function DefCellText(ByVal col As Object, ByVal r As Long) As String
    Select Case r
        Case TR_TYPE: DefCellText = col("type")
        Case TR_SIZE: DefCellText = SizeTextOf(col)
        Case TR_PK: If col("pk") Then DefCellText = "○"
        Case TR_REQ: If ReqOf(col) Then DefCellText = "○"
        Case TR_IDX: DefCellText = IdxTextOf(col)
        Case TR_DEFAULT: DefCellText = col("default")
        Case TR_REF: DefCellText = col("ref")
        Case TR_DESC: DefCellText = col("desc")
        Case TR_NAME: DefCellText = col("name")
    End Select
End Function

' 定義のセルの、変えていないときの色
Private Sub PaintDefBase(ByVal cell As Range, ByVal isDbCol As Boolean)
    If Not isDbCol Then
        cell.Interior.Pattern = xlNone
    ElseIf cell.Row = TR_NAME Then
        cell.Interior.Color = CLR_HEADER
    Else
        cell.Interior.Color = IIf(CanCreateTables(), CLR_INPUT, CLR_HINT)
    End If
End Sub

Private Sub MarkDefCells(ByVal ws As Worksheet, ByVal rng As Range)
    Dim defs As Object, cell As Range, orig As String, changed As Boolean
    Set defs = RememberedDef(ws)
    If defs Is Nothing Then rng.Interior.Color = CLR_CHANGED: Exit Sub   ' 比べられないときは、変えた扱い
    For Each cell In rng.Cells
        orig = CStr(ws.Cells(TR_ORIG, cell.Column).Value)
        If Len(orig) = 0 Then
            changed = Not IsBlankValue(cell.Value)                ' 新しい列: 何か書いてあれば変更
        ElseIf defs.Exists(orig) Then
            changed = (CStr(cell.Value) <> DefCellText(defs(orig), cell.Row))
        Else
            changed = True
        End If
        If changed Then
            cell.Interior.Color = CLR_CHANGED
        Else
            PaintDefBase cell, Len(orig) > 0
        End If
    Next
    If Not Intersect(rng, ws.Rows(TR_NAME)) Is Nothing Then PaintOrderMarks ws   ' 順番を変えた列の印は残す
End Sub

' 定義の印をすべて消す（［定義を反映］で変更がなかったときなど）
Private Sub ClearDefMarks(ByVal ws As Worksheet)
    Dim c As Long, r As Long, lastC As Long
    lastC = Application.WorksheetFunction.Max(LastDefCol(ws) + 1, LastDbCol(ws) + 30)
    For c = TC_FIRST To lastC
        For r = TR_TYPE To TR_NAME
            If ws.Cells(r, c).Interior.Color = CLR_CHANGED Then PaintDefBase ws.Cells(r, c), Len(CStr(ws.Cells(TR_ORIG, c).Value)) > 0
        Next
    Next
End Sub

'==============================================================================
' 定義とデータの相互ロック
'   データに保存していない変更（A 列の印）があるあいだは、定義の行（5～13 行）を保護する。
'   定義に反映していない変更（橙のセル）があるあいだは、レコードの行（14 行～）を保護する。
'   保護はパスワードなし。どちらの変更もなくなる（保存・反映・再読込）と外す。
'   今のロックは B4（非表示）に覚えておく: LK_DEF 定義をロック / LK_DATA データをロック
'==============================================================================

' A 列に「変更」「追加」「削除」の印がある行があるか
Public Function TableDataDirty(ByVal ws As Worksheet) As Boolean
    Dim r As Range
    Set r = ws.Range(ws.Cells(TR_FIRST, TC_STATUS), ws.Cells(ws.Rows.Count, TC_STATUS))
    With Application.WorksheetFunction
        TableDataDirty = (.CountIf(r, ST_CHANGED) + .CountIf(r, ST_NEW) + .CountIf(r, ST_DELETE)) > 0
    End With
End Function

' 定義の部分に、変えた印（橙）のセルがあるか
Public Function TableDefDirty(ByVal ws As Worksheet) As Boolean
    Dim r As Long, c As Long, lastC As Long
    lastC = Application.WorksheetFunction.Max(LastDefCol(ws) + 1, LastDbCol(ws) + 30)
    For c = TC_FIRST To lastC
        For r = TR_TYPE To TR_NAME
            If ws.Cells(r, c).Interior.Color = CLR_CHANGED Then TableDefDirty = True: Exit Function
        Next
    Next
End Function

Public Function TableLockMode(ByVal ws As Worksheet) As String
    If ws.ProtectContents Then TableLockMode = CStr(ws.Cells(TR_ORIG, TC_KEY).Value)
End Function

' 今の変更に合わせてロックをかけ直す。ロックが変わったときは、3 行目に出す案内を返す
Public Function UpdateTableLock(ByVal ws As Worksheet) As String
    Dim d As Boolean, f As Boolean, mode As String
    If IsLinkSheet(ws) Then                ' リンクのテーブルは、定義をいつもロック
        If TableLockMode(ws) <> LK_DEF Then SetTableLock ws, LK_DEF
        Exit Function
    End If
    d = TableDefDirty(ws)
    f = TableDataDirty(ws)
    If d And f Then Exit Function          ' 両方変わっている（ロックの前からなど）ときは今のまま
    If f Then
        mode = LK_DEF
    ElseIf d Then
        mode = LK_DATA
    End If
    If mode = TableLockMode(ws) Then Exit Function
    SetTableLock ws, mode
    Select Case mode
        Case LK_DEF: UpdateTableLock = "データを変更中です。［データを保存］か［再読込］をするまで、列の定義は変えられません。"
        Case LK_DATA: UpdateTableLock = "列の定義を変更中です。［定義を反映］か［再読込］をするまで、レコードは変えられません。"
        Case Else: UpdateTableLock = "保存していない変更はなくなりました。定義もデータも変えられます。"
    End Select
End Function

Private Sub SetTableLock(ByVal ws As Worksheet, ByVal mode As String)
    Dim ev As Boolean
    ev = Application.EnableEvents
    Application.EnableEvents = False
    ws.Unprotect
    ws.Cells.Locked = True
    If Len(mode) = 0 Then
        ws.Cells(TR_ORIG, TC_KEY).ClearContents
    Else
        ws.Cells(TR_ORIG, TC_KEY).Value = mode
        If mode = LK_DEF Then
            ws.Range(ws.Rows(TR_FIRST), ws.Rows(ws.Rows.Count)).Locked = False
        Else
            ws.Range(ws.Rows(TR_TYPE), ws.Rows(TR_NAME)).Locked = False
        End If
        ProtectTableSheet ws
    End If
    Application.EnableEvents = ev
End Sub

' シートを保護する（マクロからは書ける。書式・行の挿入と削除・並べ替え・フィルターは使える）
'   UserInterfaceOnly はブックを開き直すと外れるので、開いたときや変更のたびにかけ直す
Public Sub ProtectTableSheet(ByVal ws As Worksheet)
    ws.Protect DrawingObjects:=False, Contents:=True, Scenarios:=False, UserInterfaceOnly:=True, _
               AllowFormattingCells:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True, _
               AllowInsertingRows:=True, AllowDeletingRows:=True, AllowSorting:=True, AllowFiltering:=True
End Sub

' ブックを開いたとき（ThisWorkbook の Workbook_Open から呼ぶ）
Public Sub Excess_OnOpen()
    Dim ws As Worksheet
    On Error Resume Next
    For Each ws In ThisWorkbook.Worksheets
        If IsTableSheet(ws) Then
            If ws.ProtectContents Then ProtectTableSheet ws
        ElseIf IsQuerySheet(ws) Then
            UpgradeQuerySheet ws          ' 前の形のクエリのシートを今の形にする
        End If
    Next
End Sub

'==============================================================================
' ボタン
'==============================================================================
Public Sub Excess_ReloadTable()
    Dim ws As Worksheet
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    ReloadTableCore ws
End Sub

Public Function ReloadTableCore(ByVal ws As Worksheet) As Boolean
    Dim cn As Object, t As String
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    t = SheetTableName(ws)
    If Not SheetFromOtherDb(ws) And TableExists(cn, t) Then
        If HasUnsavedChanges(cn, ws, t) Then
            EndBusy
            If Ask("保存していない変更（定義かデータ）があります。DB から読み直すと、その変更は消えます。よろしいですか？", _
               vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then CloseConn cn: Exit Function
            BeginBusy
        End If
    End If
    RenderTableSheet cn, ws, t
    CloseConn cn
    EndBusy
    ReloadTableCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "読み込めませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Public Sub Excess_SaveTableData()
    Dim ws As Worksheet
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    SaveTableDataCore ws
End Sub

Public Sub Excess_ApplyTableDef()
    Dim ws As Worksheet
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    ApplyTableDefCore ws
End Sub

' 列を足す（右の空いた列に名前と型を書くだけ。［定義を反映］で DB に入る）
Public Sub Excess_AddTableColumn()
    Dim ws As Worksheet, nm As String
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    If Denied(CanCreateTables(), "列の追加") Then Exit Sub
    nm = AskName("足す列の名前を入れてください。")
    If Len(nm) = 0 Then Exit Sub
    AddColumnDraft ws, nm
End Sub

Public Function AddColumnDraft(ByVal ws As Worksheet, ByVal nm As String) As Long
    Dim c As Long, ev As Boolean
    If RefuseLink(ws) Then Exit Function
    If TableDataDirty(ws) Then
        Notify "保存していないデータの変更があります（A 列に「変更」「追加」「削除」の印がある行）。" & vbCrLf & _
               "先に［データを保存］するか、［再読込］で元に戻してから、列を足してください。", vbExclamation
        Exit Function
    End If
    c = LastDefCol(ws) + 1
    ev = Application.EnableEvents
    Application.EnableEvents = False
    ws.Cells(TR_NAME, c).Value = nm
    ws.Cells(TR_TYPE, c).Value = "テキスト"
    ws.Cells(TR_SIZE, c).Value = "255"
    ws.Range(ws.Cells(TR_TYPE, c), ws.Cells(TR_NAME, c)).Interior.Color = CLR_CHANGED
    ws.Cells(TR_NAME, c).Font.Bold = True
    ws.Columns(c).ColumnWidth = 14
    ws.Activate
    ws.Cells(TR_TYPE, c).Select
    UpdateTableLock ws
    With ws.Cells(3, TC_FIRST)
        .Value = ColLetter(c) & " 列に「" & nm & "」を足しました。型などを決めて［定義を反映］を押すと DB に入ります（それまでレコードは変えられません）。"
        .Font.Color = RGB(192, 80, 0)
    End With
    Application.EnableEvents = ev
    AddColumnDraft = c
End Function

Public Sub Excess_DropTableColumn()
    Dim ws As Worksheet, nm As String
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    If Denied(CanDropTables(), "列の削除") Then Exit Sub
    nm = CStr(ws.Cells(TR_ORIG, ActiveCell.Column).Value)
    If ActiveCell.Column < TC_FIRST Then nm = ""
    If Len(nm) = 0 Then
        If ActiveCell.Column >= TC_FIRST And Len(CStr(ws.Cells(TR_NAME, ActiveCell.Column).Value)) > 0 Then
            ' まだ DB に入れていない列は、シートから消すだけ
            Application.EnableEvents = False
            ws.Range(ws.Cells(TR_TYPE, ActiveCell.Column), ws.Cells(TR_NAME, ActiveCell.Column)).ClearContents
            ws.Range(ws.Cells(TR_TYPE, ActiveCell.Column), ws.Cells(TR_NAME, ActiveCell.Column)).Interior.Pattern = xlNone
            nm = UpdateTableLock(ws)
            If Len(nm) > 0 Then ws.Cells(3, TC_FIRST).Value = nm
            Application.EnableEvents = True
        Else
            Notify "削除する列のセルを選んでから押してください。", vbExclamation
        End If
        Exit Sub
    End If
    DropColumnCore ws, nm
End Sub

' 選んだ列を左右に動かす（シートの上だけ。［定義を反映］で DB の列の順番も変わる）
Public Sub Excess_MoveColumnLeft()
    MoveSelectedColumn -1
End Sub

Public Sub Excess_MoveColumnRight()
    MoveSelectedColumn 1
End Sub

Private Sub MoveSelectedColumn(ByVal dirn As Long)
    Dim ws As Worksheet
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    MoveColumnCore ws, ActiveCell.Column, dirn
End Sub

' シートの c 列（定義とレコード）を、隣の列と入れ替える。動かした先の列を返す（動かせなければ 0）
Public Function MoveColumnCore(ByVal ws As Worksheet, ByVal c As Long, ByVal dirn As Long) As Long
    Dim target As Long, lastC As Long, a As Long, nm As String, ev As Boolean
    Dim lockMode As String, msg As String
    If Denied(CanCreateTables(), "列の順番の変更") Then Exit Function
    If RefuseLink(ws) Then Exit Function
    If TableDataDirty(ws) Then
        Notify "保存していないデータの変更があります（A 列に「変更」「追加」「削除」の印がある行）。" & vbCrLf & _
               "先に［データを保存］するか、［再読込］で元に戻してから、列を動かしてください。", vbExclamation
        Exit Function
    End If
    lastC = LastDefCol(ws)
    If c < TC_FIRST Or c > lastC Then
        Notify "動かす列のセルを選んでから押してください。", vbExclamation
        Exit Function
    End If
    target = c + dirn
    If target < TC_FIRST Or target > lastC Then
        Notify "これ以上" & IIf(dirn < 0, "左", "右") & "へは動かせません。", vbExclamation
        Exit Function
    End If
    nm = CStr(ws.Cells(TR_NAME, c).Value)
    ev = Application.EnableEvents
    Application.EnableEvents = False
    lockMode = TableLockMode(ws)
    If ws.ProtectContents Then ws.Unprotect
    ' 右側の列を列ごと切り取って左側の列の前に入れる（書式・入力規則・列幅も一緒に動く）。
    ' 4 行目から下だけを切り取ると 100 万行ぶんのセルを動かして遅いので、列ごと動かしてから
    ' 1～3 行目（テーブル名・案内）だけ入れ替えて元に戻す
    a = IIf(dirn < 0, target, c)
    ws.Columns(a + 1).Cut
    ws.Columns(a).Insert Shift:=xlToRight
    ws.Range(ws.Cells(1, a + 1), ws.Cells(TR_ORIG - 1, a + 1)).Cut
    ws.Cells(1, a).Insert Shift:=xlToRight
    Application.CutCopyMode = False
    If Len(lockMode) > 0 Then ProtectTableSheet ws
    PaintOrderMarks ws
    msg = UpdateTableLock(ws)
    With ws.Cells(3, TC_FIRST)
        .Value = "列「" & nm & "」を" & IIf(dirn < 0, "左", "右") & "へ動かしました。［定義を反映］を押すと DB の列の順番も変わります" & _
                 IIf(TableDefDirty(ws), "（それまでレコードは変えられません）。", "。")
        .Font.Color = RGB(192, 80, 0)
    End With
    ws.Activate
    ws.Cells(TR_NAME, target).Select
    Application.EnableEvents = ev
    MoveColumnCore = target
End Function

' DB での順番と違う位置にある列の見出し（列名）を橙にする（同じ位置に戻ったら橙を消す）
Private Sub PaintOrderMarks(ByVal ws As Worksheet)
    Dim defs As Object, k As Variant, dbSeq As New Collection, sheetCols As New Collection, c As Long, lastC As Long
    Dim present As Object, i As Long, orig As String, cell As Range
    Set defs = RememberedDef(ws)
    If defs Is Nothing Then Exit Sub
    Set present = NewDict()
    lastC = Application.WorksheetFunction.Max(LastDefCol(ws), LastDbCol(ws))
    For c = TC_FIRST To lastC
        orig = CStr(ws.Cells(TR_ORIG, c).Value)
        If Len(orig) > 0 Then
            If defs.Exists(orig) Then sheetCols.Add c: present(LCase$(orig)) = True
        End If
    Next
    For Each k In defs.Keys
        If present.Exists(LCase$(CStr(k))) Then dbSeq.Add CStr(k)
    Next
    For i = 1 To sheetCols.Count
        c = sheetCols(i)
        Set cell = ws.Cells(TR_NAME, c)
        orig = CStr(ws.Cells(TR_ORIG, c).Value)
        If StrComp(orig, dbSeq(i), vbTextCompare) <> 0 Then
            cell.Interior.Color = CLR_CHANGED
        ElseIf CStr(cell.Value) = DefCellText(defs(orig), TR_NAME) Then
            PaintDefBase cell, True
        End If
    Next
End Sub

Public Sub Excess_ToggleTableDef()
    Dim ws As Worksheet, folded As Boolean, shp As Shape
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    folded = Not (CStr(ws.Range("B2").Value) = "1")
    Application.EnableEvents = False
    ws.Range("B2").Value = IIf(folded, "1", "")
    ws.Range(ws.Rows(TR_TYPE), ws.Rows(TR_DESC)).Hidden = folded
    Application.EnableEvents = True
    For Each shp In ws.Shapes
        If InStr(ShapeAction(shp), "Excess_ToggleTableDef") > 0 Then shp.TextFrame2.TextRange.Text = IIf(folded, "定義をひらく", "定義をたたむ")
    Next
End Sub

Public Sub Excess_OpenFormFromTable()
    Dim ws As Worksheet, t As String, k As String
    Set ws = ActiveTableSheet()
    If ws Is Nothing Then Exit Sub
    t = SheetTableName(ws)
    If ActiveCell.Row >= TR_FIRST Then k = CStr(ws.Cells(ActiveCell.Row, TC_KEY).Value)
    If k = NO_KEY Or InStr(k, vbTab) > 0 Then k = ""
    If Len(k) > 0 Then
        OpenRecordForm t, k, Nothing
    Else
        OpenRecordForm t, Empty, Nothing, True
    End If
End Sub

'==============================================================================
' データを保存
'==============================================================================
Public Function SaveTableDataCore(ByVal ws As Worksheet) As Boolean
    Dim cn As Object, t As String, plan As Collection, errs As New Collection, defErrs As New Collection
    Dim dplan As Object, it As Variant, nIns As Long, nUpd As Long, nDel As Long, failRow As Long, emsg As String, msg As String
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    If RefuseOtherDb(ws) Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    t = SheetTableName(ws)

    ' 定義が変わっていたら、先に反映してもらう
    Set dplan = PlanDef(DbTableDef(cn, t), ReadSheetDef(ws, defErrs, False), defErrs)
    If defErrs.Count > 0 Or dplan("any") Then
        CloseConn cn
        EndBusy
        Notify "列の定義が変わっています（橙のセル）。" & vbCrLf & _
               "先に［定義を反映］で DB に入れるか、［再読込］で元に戻してから、データを保存してください。", vbExclamation
        Exit Function
    End If

    PaintAutoColumns ws, True
    Set plan = PlanData(cn, ws, t, errs, True)
    If errs.Count > 0 Then
        CloseConn cn
        EndBusy
        Notify "入力に問題があるので、DB には何も入れていません（赤いセル）。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Function
    End If
    If plan.Count = 0 Then
        CloseConn cn
        EndBusy
        Notify "保存する変更はありません。"
        Exit Function
    End If
    For Each it In plan
        Select Case it("kind")
            Case "insert": nIns = nIns + 1
            Case "update": nUpd = nUpd + 1
            Case "delete": nDel = nDel + 1
        End Select
    Next
    If nDel > 0 Then
        EndBusy
        If Ask(nDel & " 件のデータを DB から削除します。元に戻せません。よろしいですか？", _
               vbOKCancel Or vbDefaultButton2 Or vbExclamation, vbOK) <> vbOK Then CloseConn cn: Exit Function
        BeginBusy
    End If

    emsg = ExecDataPlan(cn, t, plan, failRow)
    If Len(emsg) > 0 Then
        CloseConn cn
        EndBusy
        WriteLog "エラー", "データ保存 " & t & " 行 " & failRow & ": " & emsg
        If failRow > 0 Then
            ws.Range(ws.Cells(failRow, TC_STATUS), ws.Cells(failRow, LastDbCol(ws))).Interior.Color = CLR_ERROR
            On Error Resume Next
            ws.Cells(failRow, TC_FIRST).Select
            On Error GoTo 0
            Notify failRow & " 行目で DB がエラーを返したので、今回の保存はすべて取り消しました。" & vbCrLf & vbCrLf & emsg, vbExclamation
        Else
            Notify "DB がエラーを返したので、今回の保存はすべて取り消しました。" & vbCrLf & vbCrLf & emsg, vbExclamation
        End If
        Exit Function
    End If

    RenderTableSheet cn, ws, t
    RefreshNavIfShown cn
    CloseConn cn
    EndBusy
    msg = "「" & t & "」に保存しました。" & vbCrLf & "追加: " & nIns & " 件 ／ 変更: " & nUpd & " 件 ／ 削除: " & nDel & " 件"
    WriteLog "データ保存", Replace(msg, vbCrLf, " ")
    Notify msg
    SaveTableDataCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    WriteLog "エラー", ehMsg
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Function

' 保存していない変更があるか（定義・データ）
Public Function HasUnsavedChanges(ByVal cn As Object, ByVal ws As Worksheet, ByVal t As String) As Boolean
    Dim errs As New Collection, plan As Object
    Set plan = PlanDef(DbTableDef(cn, t), ReadSheetDef(ws, errs, False), errs)
    If errs.Count > 0 Or plan("any") Then HasUnsavedChanges = True: Exit Function
    Set errs = New Collection
    If PlanData(cn, ws, t, errs, False).Count > 0 Or errs.Count > 0 Then HasUnsavedChanges = True
End Function

' シートと DB を比べて、追加・変更・削除の一覧を作る
'   各要素は Dictionary: kind（insert/update/delete）, row, key, vals（列番号 → 値）, cols（変える列番号）
Private Function PlanData(ByVal cn As Object, ByVal ws As Worksheet, ByVal t As String, ByRef errs As Collection, _
                          ByVal highlight As Boolean) As Collection
    Dim plan As New Collection, infos As Collection, info As Variant, byName As Object, idxOf As Object, j As Long
    Dim lastC As Long, lastR As Long, c As Long, colInfo() As Object, pkInfos As New Collection, vals As Variant
    Dim dbRows As Object, rs As Object, data As Variant, i As Long, k As String, kp As Variant, names As New Collection
    Dim r As Long, st As String, key As String, used As Boolean, conv As Object, emsg As String, it As Object
    Dim changed As Collection, dbRow As Variant, rowErr As Boolean

    Set PlanData = plan
    Set infos = GetColumnInfos(cn, t)
    Set byName = NewDict(): Set idxOf = NewDict()
    j = 0
    For Each info In infos
        Set byName(info("name")) = info
        idxOf(info("name")) = j
        j = j + 1
        names.Add Q(info("name"))
        If info("pk") Then pkInfos.Add info
    Next
    lastC = LastDbCol(ws)
    If lastC < TC_FIRST Then Exit Function
    ReDim colInfo(TC_FIRST To lastC)
    For c = TC_FIRST To lastC
        k = CStr(ws.Cells(TR_ORIG, c).Value)
        If byName.Exists(k) Then
            If Left$(TypeLabelFromInfo(byName(k)), 1) <> "(" Then Set colInfo(c) = byName(k)
        End If
    Next
    lastR = LastRecordRow(ws, lastC)
    If lastR < TR_FIRST Then Exit Function
    vals = ReadValues(ws.Range(ws.Cells(TR_FIRST, 1), ws.Cells(lastR, lastC)))

    ' DB の今の値（主キー → 行）
    Set dbRows = NewDict()
    dbRows.CompareMode = vbBinaryCompare
    If pkInfos.Count > 0 Then
        Set rs = CreateObject("ADODB.Recordset")
        rs.Open "SELECT " & JoinCollection(names, ", ") & " FROM " & Q(t), cn, adOpenForwardOnly, adLockReadOnly, adCmdText
        If Not rs.EOF Then data = rs.GetRows()
        rs.Close
        If IsArray(data) Then
            For i = 0 To UBound(data, 2)
                k = ""
                j = 0
                For Each kp In pkInfos
                    k = k & IIf(j > 0, vbTab, "") & KeyPart(data(idxOf(kp("name")), i))
                    j = j + 1
                Next
                dbRows(k) = i
            Next
        End If
    End If

    For i = 1 To UBound(vals, 1)
        r = TR_FIRST + i - 1
        st = CellStr(vals(i, TC_STATUS))
        key = CStr(vals(i, TC_KEY))
        If IsError(vals(i, TC_KEY)) Then key = ""
        If st = ST_DELETE Then
            If key = NO_KEY Then
                AddErr errs, ws, r, TC_STATUS, "主キーのないテーブルなので削除できません", highlight
            ElseIf Len(key) > 0 Then
                Set it = NewDict()
                it("kind") = "delete": it("row") = r: it("key") = key
                plan.Add it
            End If
            GoTo NextRow
        End If

        used = False
        For c = TC_FIRST To lastC
            If Not colInfo(c) Is Nothing Then
                If Not IsBlankValue(vals(i, c)) Then used = True
            End If
        Next
        If Len(key) = 0 And Not used Then GoTo NextRow

        ' 値を列の型に合わせる
        Set conv = NewDict()
        rowErr = False
        For c = TC_FIRST To lastC
            If Not colInfo(c) Is Nothing Then
                emsg = ""
                If IsBlankValue(vals(i, c)) Then
                    conv(c) = Null
                Else
                    conv(c) = ConvertValue(colInfo(c), vals(i, c), emsg)
                End If
                If Len(emsg) > 0 Then AddErr errs, ws, r, c, emsg, highlight: rowErr = True
            End If
        Next
        If rowErr Then GoTo NextRow

        If Len(key) = 0 Then
            For c = TC_FIRST To lastC
                If Not colInfo(c) Is Nothing Then
                    If IsNull(conv(c)) And IsRequiredInfo(colInfo(c)) Then AddErr errs, ws, r, c, "必須の列が空です", highlight: rowErr = True
                End If
            Next
            If Not rowErr Then
                Set it = NewDict()
                it("kind") = "insert": it("row") = r: it("key") = "": Set it("vals") = conv
                plan.Add it
            End If
        ElseIf key = NO_KEY Then
            If st = ST_CHANGED Then AddErr errs, ws, r, TC_STATUS, "主キーのないテーブルなので、読み込んだ行は変えられません（［再読込］してから、主キーにする列の「主キー」に○を付けて［定義を反映］すると、変えられるようになります）", highlight
        ElseIf Not dbRows.Exists(key) Then
            AddErr errs, ws, r, TC_STATUS, "DB にこのデータがありません（ほかで削除されたかもしれません。［再読込］してください）", highlight
        Else
            Set changed = New Collection
            For c = TC_FIRST To lastC
                If Not colInfo(c) Is Nothing Then
                    dbRow = data(idxOf(colInfo(c)("name")), dbRows(key))
                    If Not SameValue(dbRow, conv(c), colInfo(c)) Then
                        If colInfo(c)("autoinc") Then
                            AddErr errs, ws, r, c, "オートナンバーの列は変えられません", highlight: rowErr = True
                        ElseIf IsNull(conv(c)) And IsRequiredInfo(colInfo(c)) Then
                            AddErr errs, ws, r, c, "必須の列が空です", highlight: rowErr = True
                        Else
                            changed.Add c
                        End If
                    End If
                End If
            Next
            If changed.Count > 0 And Not rowErr Then
                Set it = NewDict()
                it("kind") = "update": it("row") = r: it("key") = key
                Set it("vals") = conv: Set it("cols") = changed
                plan.Add it
            End If
        End If
NextRow:
    Next
End Function

Private Function IsRequiredInfo(ByVal info As Object) As Boolean
    IsRequiredInfo = (Not info("nullable") And Not info("autoinc") And Not info("hasDefault") And info("adoType") <> adBoolean)
End Function

Private Sub AddErr(ByVal errs As Collection, ByVal ws As Worksheet, ByVal r As Long, ByVal c As Long, ByVal msg As String, ByVal highlight As Boolean)
    If errs.Count < MAX_ERRORS Then
        If c < TC_FIRST Then
            errs.Add r & " 行目: " & msg          ' 行そのものの問題（A 列の見出しは列名ではない）
        Else
            errs.Add ws.Cells(r, c).Address(False, False) & "（" & CStr(ws.Cells(TR_NAME, c).Value) & "）: " & msg
        End If
    End If
    If highlight Then ws.Cells(r, c).Interior.Color = CLR_ERROR
End Sub

' DB の値とシートの値が同じか
Private Function SameValue(ByVal dbv As Variant, ByVal sv As Variant, ByVal info As Object) As Boolean
    Dim aNull As Boolean, bNull As Boolean
    aNull = IsNull(dbv) Or IsEmpty(dbv)
    If Not aNull And VarType(dbv) = vbString Then aNull = (Len(dbv) = 0)
    bNull = IsNull(sv) Or IsEmpty(sv)
    If aNull Or bNull Then SameValue = (aNull And bNull): Exit Function
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar
            If Len(dbv) > 32767 And Len(sv) = 32767 Then
                SameValue = (StrComp(Left$(dbv, 32767), sv, vbBinaryCompare) = 0)   ' 途中まで表示していた値
            Else
                SameValue = (StrComp(dbv, sv, vbBinaryCompare) = 0)
            End If
        Case adDate
            SameValue = (Abs(CDbl(dbv) - CDbl(sv)) < 0.000005)
        Case adBoolean
            SameValue = (CBool(dbv) = CBool(sv))
        Case adGUID
            SameValue = (StrComp(dbv, sv, vbTextCompare) = 0)
        Case adSingle
            SameValue = (CSng(dbv) = CSng(sv))
        Case Else
            SameValue = (CDbl(dbv) = CDbl(sv))
    End Select
End Function

' 1 つのトランザクションで DB に入れる。エラーなら全部取り消して、理由を返す
Private Function ExecDataPlan(ByVal cn As Object, ByVal t As String, ByVal plan As Collection, ByRef failRow As Long) As String
    Dim infos As Collection, info As Variant, pkInfos As New Collection, byName As Object
    Dim cache As Object, it As Variant, kind As Variant, inTrans As Boolean, cmd As Object, sql As String
    Dim c As Variant, cols As Collection, sets As New Collection, conds As New Collection
    Dim names As New Collection, marks As New Collection, n As Long, affected As Long, emsg As String, wsT As Worksheet

    Set infos = GetColumnInfos(cn, t)
    Set byName = NewDict()
    For Each info In infos
        Set byName(info("name")) = info
        If info("pk") Then pkInfos.Add info
    Next
    For Each info In pkInfos
        conds.Add Q(info("name")) & " = ?"
    Next
    Set wsT = GetSheet(TableSheetName(t))
    Set cache = NewDict()

    On Error GoTo DbErr
    cn.BeginTrans
    inTrans = True
    For Each kind In Array("delete", "update", "insert")
        For Each it In plan
            If it("kind") = kind Then
                failRow = it("row")
                Select Case kind
                    Case "delete"
                        sql = "DELETE FROM " & Q(t) & " WHERE " & JoinCollection(conds, " AND ")
                        Set cmd = CachedCommand(cn, cache, sql, Nothing, wsT, pkInfos)
                        SetKeyParams cmd, 0, pkInfos, it("key")
                    Case "update"
                        Set cols = it("cols")
                        Set sets = New Collection
                        Set names = New Collection
                        For Each c In cols
                            sets.Add Q(OrigName(wsT, CLng(c))) & " = ?"
                            names.Add byName(OrigName(wsT, CLng(c)))
                        Next
                        sql = "UPDATE " & Q(t) & " SET " & JoinCollection(sets, ", ") & " WHERE " & JoinCollection(conds, " AND ")
                        Set cmd = CachedCommand(cn, cache, sql, names, wsT, pkInfos)
                        n = 0
                        For Each c In cols
                            SetParam cmd.Parameters(n), byName(OrigName(wsT, CLng(c))), it("vals")(c)
                            n = n + 1
                        Next
                        SetKeyParams cmd, n, pkInfos, it("key")
                    Case "insert"
                        Set sets = New Collection
                        Set names = New Collection
                        Set marks = New Collection
                        For Each c In it("vals").Keys
                            If Not IsNull(it("vals")(c)) Then
                                sets.Add Q(OrigName(wsT, CLng(c)))
                                names.Add byName(OrigName(wsT, CLng(c)))
                                marks.Add "?"
                            End If
                        Next
                        If sets.Count = 0 Then
                            sql = "INSERT INTO " & Q(t) & " DEFAULT VALUES"
                        Else
                            sql = "INSERT INTO " & Q(t) & " (" & JoinCollection(sets, ", ") & ") VALUES (" & JoinCollection(marks, ", ") & ")"
                        End If
                        Set cmd = CachedCommand(cn, cache, sql, names, wsT, Nothing)
                        n = 0
                        For Each c In it("vals").Keys
                            If Not IsNull(it("vals")(c)) Then
                                SetParam cmd.Parameters(n), byName(OrigName(wsT, CLng(c))), it("vals")(c)
                                n = n + 1
                            End If
                        Next
                End Select
                cmd.Execute affected, , adExecuteNoRecords
                If kind <> "insert" And affected = 0 Then
                    Err.Raise vbObjectError + 2101, "Excess", "DB にこのデータがありません（ほかで変わったかもしれません。［再読込］してください）"
                End If
            End If
        Next
    Next
    cn.CommitTrans
    inTrans = False
    failRow = 0
    Exit Function
DbErr:
    emsg = Err.Description
    If inTrans Then
        On Error Resume Next
        cn.RollbackTrans
        On Error GoTo 0
    End If
    ExecDataPlan = emsg
End Function

Private Function OrigName(ByVal ws As Worksheet, ByVal c As Long) As String
    OrigName = CStr(ws.Cells(TR_ORIG, c).Value)
End Function

' 同じ SQL のコマンドは使い回す（値の列 names のあとに主キーの列 pkInfos のパラメータ）
Private Function CachedCommand(ByVal cn As Object, ByVal cache As Object, ByVal sql As String, ByVal names As Collection, _
                               ByVal ws As Worksheet, ByVal pkInfos As Collection) As Object
    Dim cmd As Object, info As Variant
    If cache.Exists(sql) Then Set CachedCommand = cache(sql): Exit Function
    Set cmd = NewCommand(cn, sql)
    If Not names Is Nothing Then
        For Each info In names
            AddParam cmd, info
        Next
    End If
    If Not pkInfos Is Nothing Then
        For Each info In pkInfos
            AddParam cmd, info
        Next
    End If
    Set cache(sql) = cmd
    Set CachedCommand = cmd
End Function

Private Sub SetKeyParams(ByVal cmd As Object, ByVal startIdx As Long, ByVal pkInfos As Collection, ByVal key As String)
    Dim parts() As String, i As Long, emsg As String, v As Variant
    parts = Split(key, vbTab)
    For i = 1 To pkInfos.Count
        If i - 1 <= UBound(parts) Then
            v = ConvertValue(pkInfos(i), parts(i - 1), emsg)
        Else
            v = Null
        End If
        SetParam cmd.Parameters(startIdx + i - 1), pkInfos(i), v
    Next
End Sub

'==============================================================================
' 列の定義
'==============================================================================
' シートの定義を読む（highlight のときは問題のある列を赤くする）
Public Function ReadSheetDef(ByVal ws As Worksheet, ByRef errs As Collection, ByVal highlight As Boolean) As Collection
    Dim out As New Collection, last As Long, c As Long, col As Object, e As String, names As Object, orig As String
    Dim nm As String, r As Long, blank As Boolean, autoN As Long

    Set ReadSheetDef = out
    Set names = NewDict()
    last = LastDefCol(ws)
    For c = TC_FIRST To last
        blank = True
        For r = TR_ORIG To TR_NAME
            If Len(CellStr(ws.Cells(r, c).Value)) > 0 Then blank = False
        Next
        If blank Then GoTo NextCol
        orig = CellStr(ws.Cells(TR_ORIG, c).Value)
        nm = CellStr(ws.Cells(TR_NAME, c).Value)
        Set col = NewColDef(nm, CellStr(ws.Cells(TR_TYPE, c).Value), CellStr(ws.Cells(TR_SIZE, c).Value), _
                            IsFlag(ws.Cells(TR_PK, c).Value), IsFlag(ws.Cells(TR_REQ, c).Value), _
                            CellStr(ws.Cells(TR_IDX, c).Value), CellStr(ws.Cells(TR_DEFAULT, c).Value), _
                            CellStr(ws.Cells(TR_REF, c).Value), CellStr(ws.Cells(TR_DESC, c).Value))
        col("orig") = orig
        col("sheetCol") = c
        col("pos") = ColLetter(c) & " 列" & IIf(Len(nm) > 0, "（" & nm & "）", "")
        e = ""
        If Len(nm) = 0 And Len(orig) > 0 Then
            e = "列名が空です（列を消すときは［列を削除］）"
        ElseIf Len(nm) = 0 Then
            e = "列名がありません"
        ElseIf Left$(col("type"), 1) = "(" And Len(orig) > 0 Then
            col("unsupported") = True    ' 扱えない型の列はそのまま
        Else
            e = CheckColDef(col)
        End If
        If Len(e) = 0 And names.Exists(nm) Then e = "列名「" & nm & "」が重なっています"
        If Len(nm) > 0 Then names(nm) = True
        If Len(e) = 0 And col("type") = "オートナンバー" Then
            autoN = autoN + 1
            If autoN > 1 Then e = "オートナンバーは 1 テーブルに 1 つだけです"
        End If
        If Len(e) > 0 Then
            errs.Add col("pos") & ": " & e
            If highlight Then ws.Range(ws.Cells(TR_TYPE, c), ws.Cells(TR_NAME, c)).Interior.Color = CLR_ERROR
        End If
        out.Add col
NextCol:
    Next
End Function

' DB の定義とシートの定義を比べて、変えることをまとめる
Private Function PlanDef(ByVal dbCols As Collection, ByVal cols As Collection, ByRef errs As Collection) As Object
    Dim plan As Object, byOrig As Object, seen As Object, col As Variant, d As Object, dc As Variant
    Dim pkOld As String, pkNew As String, i As Long, addedSeen As Boolean

    Set plan = NewDict()
    plan.Add "added", New Collection
    plan.Add "renamed", New Collection
    plan.Add "typeChg", New Collection
    plan.Add "reqOn", New Collection
    plan.Add "reqOff", New Collection
    plan.Add "defChg", New Collection
    plan.Add "descChg", NewDict()
    plan("rebuild") = False
    plan("reorder") = False
    Set plan("order") = cols
    plan("any") = False
    Set PlanDef = plan

    Set byOrig = NewDict(): Set seen = NewDict()
    For Each dc In dbCols
        Set byOrig(dc("name")) = dc
        If dc("pk") Then pkOld = pkOld & "|" & LCase$(dc("name"))
    Next
    For Each col In cols
        If col("pk") Then pkNew = pkNew & "|" & LCase$(col("name"))
        If Len(col("orig")) = 0 Then
            plan("added").Add col
            If Len(col("desc")) > 0 Then plan("descChg")(col("name")) = True
        ElseIf Not byOrig.Exists(col("orig")) Then
            errs.Add col("pos") & ": 元の列「" & col("orig") & "」が DB にありません（［再読込］してください）"
        Else
            Set d = byOrig(col("orig"))
            seen(col("orig")) = True
            If d("unsupported") Or col("unsupported") Then
                If StrComp(col("name"), d("name"), vbBinaryCompare) <> 0 Or col("type") <> d("type") Then
                    errs.Add col("pos") & ": この列の型は Excess では扱えないので、変えられません"
                End If
            Else
                If StrComp(col("name"), d("name"), vbBinaryCompare) <> 0 Then plan("renamed").Add Array(d("name"), col("name"))
                If DefSig(col, "type") <> DefSig(d, "type") Then
                    If col("type") = "オートナンバー" Then
                        errs.Add col("pos") & ": 今ある列をオートナンバーには変えられません（新しい列として足してください）"
                    Else
                        plan("typeChg").Add col
                    End If
                End If
                If DefSig(col, "req") <> DefSig(d, "req") Or (DefSig(col, "type") <> DefSig(d, "type") And ReqOf(col)) Then
                    If ReqOf(col) Then plan("reqOn").Add col Else plan("reqOff").Add col
                End If
                If DefSig(col, "default") <> DefSig(d, "default") And col("type") <> "オートナンバー" Then plan("defChg").Add col
                If DefSig(col, "desc") <> DefSig(d, "desc") Then plan("descChg")(col("name")) = True
                If DefSig(col, "idx") <> DefSig(d, "idx") Or DefSig(col, "ref") <> DefSig(d, "ref") Then plan("rebuild") = True
            End If
        End If
    Next
    For Each dc In dbCols
        If Not seen.Exists(dc("name")) Then
            errs.Add "列「" & dc("name") & "」がシートにありません。列を消すときは［列を削除］を使ってください（［再読込］で元に戻せます）"
        End If
    Next
    ' 列の順番: 今ある列の並びが DB と違うか、足す列が今ある列より左にあれば、順番を変える
    i = 0: addedSeen = False
    For Each col In cols
        If Len(col("orig")) = 0 Then
            addedSeen = True
        ElseIf byOrig.Exists(col("orig")) Then
            i = i + 1
            If addedSeen Then plan("reorder") = True
            If i <= dbCols.Count Then
                If StrComp(dbCols(i)("name"), col("orig"), vbTextCompare) <> 0 Then plan("reorder") = True
            End If
        End If
    Next
    If pkOld <> pkNew Then plan("rebuild") = True
    If plan("renamed").Count > 0 Or plan("typeChg").Count > 0 Then plan("rebuild") = True
    plan("any") = plan("rebuild") Or plan("added").Count > 0 Or plan("reqOn").Count > 0 Or plan("reqOff").Count > 0 _
                  Or plan("defChg").Count > 0 Or plan("descChg").Count > 0 Or plan("reorder")
End Function

Public Function ApplyTableDefCore(ByVal ws As Worksheet) As Boolean
    Dim cn As Object, t As String, cols As Collection, errs As New Collection, plan As Object, warnings As New Collection
    Dim emsg As String, msg As String, n As Long
    On Error GoTo EH
    If Denied(CanCreateTables(), "列の定義の変更") Then Exit Function
    If Not RequireDb() Then Exit Function
    If RefuseOtherDb(ws) Then Exit Function
    If RefuseLink(ws) Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    t = SheetTableName(ws)
    Set cols = ReadSheetDef(ws, errs, True)
    If errs.Count = 0 Then Set plan = PlanDef(DbTableDef(cn, t), cols, errs)
    If errs.Count = 0 Then CheckRefTargets cn, ws, t, cols, errs
    If errs.Count > 0 Then
        CloseConn cn
        EndBusy
        Notify "列の定義に問題があります（赤い列）。直してからもう一度押してください。" & vbCrLf & vbCrLf & JoinCollection(errs, vbCrLf, 20), vbExclamation
        Exit Function
    End If
    If Not plan("any") Then
        CloseConn cn
        ' 書き方が違うだけで中身が同じなら、印とロックを外す
        Application.EnableEvents = False
        ClearDefMarks ws
        msg = UpdateTableLock(ws)
        If Len(msg) > 0 Then ws.Cells(3, TC_FIRST).Value = msg
        EndBusy
        Notify "列の定義は変わっていません。"
        Exit Function
    End If
    Set errs = New Collection
    If PlanData(cn, ws, t, errs, False).Count > 0 Or errs.Count > 0 Then
        EndBusy
        If Ask("保存していないデータの変更があります。定義を反映するとシートを DB から読み直すので、その変更は消えます。よろしいですか？", _
               vbOKCancel Or vbDefaultButton2 Or vbExclamation, vbOK) <> vbOK Then CloseConn cn: Exit Function
        BeginBusy
    End If
    If plan("typeChg").Count > 0 Then
        n = CountRows(cn, t)
        If n > 0 Then
            EndBusy
            If Ask("データ型を変える列があります（" & n & " 件のデータがあります）。" & vbCrLf & _
                   "新しい型にできない値は消えたり、エラーになったりします。よろしいですか？", _
                   vbOKCancel Or vbDefaultButton2 Or vbExclamation, vbOK) <> vbOK Then CloseConn cn: Exit Function
            BeginBusy
        End If
    End If

    emsg = ApplyDef(cn, t, cols, plan, warnings)
    On Error Resume Next
    SaveSoftRefs cn, t, cols
    If Err.Number <> 0 Then warnings.Add "リンクのテーブルへの参照を覚えておけませんでした: " & Err.Description
    On Error GoTo EH
    RenderTableSheet cn, ws, t
    RefreshNavIfShown cn
    CloseConn cn
    EndBusy

    If Len(emsg) > 0 Then
        msg = "途中でエラーになりました（できたところまでは DB に入っています。シートは DB の今の定義です）。" & vbCrLf & vbCrLf & emsg
    Else
        msg = "「" & t & "」の列の定義を DB に反映しました。"
        If plan("added").Count > 0 Then msg = msg & vbCrLf & "足した列: " & plan("added").Count
        If plan("renamed").Count > 0 Then msg = msg & vbCrLf & "名前を変えた列: " & plan("renamed").Count
        If plan("typeChg").Count > 0 Then msg = msg & vbCrLf & "型を変えた列: " & plan("typeChg").Count
        If plan("reorder") Then msg = msg & vbCrLf & "列の順番を変えました"
    End If
    If warnings.Count > 0 Then msg = msg & vbCrLf & vbCrLf & "注意:" & vbCrLf & JoinCollection(warnings, vbCrLf, 10)
    WriteLog "定義変更", t & ": " & Replace(msg, vbCrLf, " / ")
    Notify msg, IIf(Len(emsg) > 0 Or warnings.Count > 0, vbExclamation, vbInformation)
    ApplyTableDefCore = (Len(emsg) = 0)
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    WriteLog "エラー", ehMsg
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Function

' 参照先が、リレーションの「1 側」になれる列か（1 列だけの主キーか、一意のインデックスがある列）
'   なれない列は DB に送るとリレーションが作れないので、先にわかる言葉で止める
Private Sub CheckRefTargets(ByVal cn As Object, ByVal ws As Worksheet, ByVal t As String, ByVal cols As Collection, _
                            ByVal errs As Collection)
    Dim col As Variant, a() As String, rt As String, rc As String, e As String, d As Variant, ix As Variant
    Dim pkN As Long, found As Boolean, ok As Boolean, rType As String, want As String
    For Each col In cols
        If Not col("pk") Then GoTo NextPk
        pkN = pkN + 1
NextPk:
    Next
    For Each col In cols
        If Len(col("ref")) = 0 Or col("unsupported") Then GoTo NextCol
        a = Split(col("ref"), ".")
        rt = Trim$(a(0)): rc = Trim$(a(1))
        e = "": found = False: ok = False: rType = ""
        col("soft") = False
        If StrComp(rt, t, vbTextCompare) <> 0 Then
            If TableExists(cn, rt) Then col("soft") = IsLinkedTable(cn, rt)   ' リンクのテーブルへは制約なしの参照にする
        End If
        If StrComp(rt, t, vbTextCompare) = 0 Then
            ' 自分のテーブル: シートに書いた定義で調べる
            For Each d In cols
                If StrComp(d("name"), rc, vbTextCompare) = 0 Then
                    found = True
                    rType = d("type")
                    ok = (d("pk") And pkN = 1) Or d("unique")
                End If
            Next
        ElseIf Not TableExists(cn, rt) Then
            e = "参照先のテーブル「" & rt & "」がありません"
        Else
            For Each d In DbTableDef(cn, rt)
                If StrComp(d("name"), rc, vbTextCompare) = 0 Then found = True: rType = d("type")
            Next
            If found Then
                For Each ix In GetIndexes(cn, rt)
                    If (ix("primary") Or ix("unique")) And ix("cols").Count = 1 Then
                        If StrComp(ix("cols")(1), rc, vbTextCompare) = 0 Then ok = True
                    End If
                Next
            End If
        End If
        If Len(e) = 0 And Not found Then e = "参照先の列「" & rt & "." & rc & "」がありません"
        If Len(e) = 0 And Not ok Then
            e = "参照先の「" & rt & "." & rc & "」は、1 列だけの主キーでも一意のインデックスのある列でもないので、リレーションを作れません" & _
                "（参照される側は重複しない列である必要があります。複合主キーの 1 列だけも参照できません）"
        End If
        ' 型: 参照される列と同じ型にする（オートナンバーを参照するときは長整数）
        If Len(e) = 0 And Left$(rType, 1) <> "(" Then
            want = IIf(rType = "オートナンバー", "長整数", rType)
            If col("type") <> want Then
                If rType = "オートナンバー" Then
                    e = "参照先の「" & rt & "." & rc & "」はオートナンバーなので、この列のデータ型は「長整数」にしてください（いまは「" & col("type") & "」）"
                Else
                    e = "参照先の「" & rt & "." & rc & "」は「" & rType & "」なので、この列のデータ型も「" & want & "」にしてください（いまは「" & col("type") & "」）"
                End If
            End If
        End If
        If Len(e) > 0 Then
            errs.Add col("pos") & ": " & e
            ws.Cells(TR_REF, col("sheetCol")).Interior.Color = CLR_ERROR
        End If
NextCol:
    Next
End Sub

' 定義の変更を DB に入れる。エラーなら理由を返す（制約は作り直してから返す）
Private Function ApplyDef(ByVal cn As Object, ByVal t As String, ByVal cols As Collection, ByVal plan As Object, _
                          ByVal warnings As Collection) As String
    Dim incoming As New Collection, fk As Variant, one As New Collection, ix As Variant, renameMap As Object, r As Variant
    Dim emsg As String, col As Variant, s As String
    Set renameMap = NewDict()
    For Each r In plan("renamed")
        renameMap(r(0)) = r(1)
    Next

    If plan("rebuild") Then
        ' このテーブルに関わるリレーション・インデックス・主キーをいったん外す（あとで定義どおりに作り直す）
        For Each fk In GetForeignKeys(cn)
            If StrComp(fk("pkTable"), t, vbTextCompare) = 0 And StrComp(fk("fkTable"), t, vbTextCompare) <> 0 Then incoming.Add fk
        Next
        one.Add t
        DropForeignKeysAround cn, one
        For Each ix In GetIndexes(cn, t)
            DropIndex cn, t, ix
        Next
    End If

    emsg = ApplyColumnChanges(cn, t, plan)

    If plan("rebuild") Then
        RestoreConstraints cn, t, cols, incoming, renameMap, warnings
    Else
        For Each col In plan("added")
            On Error Resume Next
            s = IndexSql(t, col): If Len(s) > 0 Then ExecSql cn, s
            If Err.Number <> 0 Then warnings.Add "インデックスを作れませんでした（" & col("name") & "）: " & Err.Description
            Err.Clear
            s = FkSql(t, col): If Len(s) > 0 Then ExecSql cn, s
            If Err.Number <> 0 Then warnings.Add "リレーションを作れませんでした（" & col("name") & "）: " & Err.Description
            Err.Clear
            On Error GoTo 0
        Next
    End If
    If Len(emsg) = 0 And plan("descChg").Count > 0 Then ApplyDescriptions cn, t, cols, warnings, plan("descChg")
    ApplyDef = emsg
End Function

Private Sub DropIndex(ByVal cn As Object, ByVal t As String, ByVal ix As Object)
    On Error Resume Next
    If ix("primary") Then
        ExecSql cn, "ALTER TABLE " & Q(t) & " DROP CONSTRAINT " & Q(ix("name"))
    Else
        ExecSql cn, "DROP INDEX " & Q(ix("name")) & " ON " & Q(t)
        If Err.Number <> 0 Then
            Err.Clear
            ExecSql cn, "ALTER TABLE " & Q(t) & " DROP CONSTRAINT " & Q(ix("name"))
        End If
    End If
    Err.Clear
End Sub

' 列の名前・型・必須・既定値・追加。最初のエラーで止めて理由を返す
Private Function ApplyColumnChanges(ByVal cn As Object, ByVal t As String, ByVal plan As Object) As String
    Dim cat As Object, r As Variant, col As Variant, stepName As String, cs As String, dbe As Object, db As Object, i As Long
    On Error GoTo Fail
    If plan("renamed").Count > 0 Then
        Set cat = CreateObject("ADOX.Catalog")
        Set cat.ActiveConnection = cn
        For Each r In plan("renamed")
            stepName = "列名「" & r(0) & "」→「" & r(1) & "」"
            cat.Tables(t).Columns(r(0)).Name = r(1)
            WriteLog "列名変更", t & "." & r(0) & " → " & r(1)
        Next
        Set cat = Nothing
    End If
    For Each col In plan("typeChg")
        stepName = "列「" & col("name") & "」の型"
        ExecSql cn, "ALTER TABLE " & Q(t) & " ALTER COLUMN " & Q(col("name")) & " " & DdlType(col) & IIf(ReqOf(col), " NOT NULL", "")
    Next
    For Each col In plan("reqOn")
        stepName = "列「" & col("name") & "」の必須"
        ExecSql cn, "ALTER TABLE " & Q(t) & " ALTER COLUMN " & Q(col("name")) & " " & DdlType(col) & " NOT NULL"
    Next
    For Each col In plan("defChg")
        stepName = "列「" & col("name") & "」の既定値"
        If Len(col("default")) = 0 Then
            ExecSql cn, "ALTER TABLE " & Q(t) & " ALTER COLUMN " & Q(col("name")) & " DROP DEFAULT"
        Else
            ExecSql cn, "ALTER TABLE " & Q(t) & " ALTER COLUMN " & Q(col("name")) & " SET DEFAULT " & DefaultSql(col)
        End If
    Next
    For Each col In plan("added")
        stepName = "列「" & col("name") & "」の追加"
        ExecSql cn, "ALTER TABLE " & Q(t) & " ADD COLUMN " & ColumnDdl(col)
    Next
    ' 必須を外すのは SQL ではできないので DAO で（そのあと ADO はつなぎ直す）
    If plan("reqOff").Count > 0 Then
        stepName = "必須を外す"
        cs = cn.ConnectionString
        cn.Close
        Set dbe = CreateObject("DAO.DBEngine.120")
        Set db = dbe.OpenDatabase(GetDbPath())
        For Each col In plan("reqOff")
            stepName = "列「" & col("name") & "」の必須を外す"
            db.TableDefs(t).Fields(col("name")).Required = False
            WriteLog "必須解除", t & "." & col("name")
        Next
        db.Close
        Set db = Nothing: Set dbe = Nothing
        cn.Open cs
    End If
    ' 列の順番も SQL では変えられないので DAO で（シートの並びのとおりに 1, 2, 3 … を振る）
    If plan("reorder") Then
        stepName = "列の順番"
        cs = cn.ConnectionString
        cn.Close
        Set dbe = CreateObject("DAO.DBEngine.120")
        Set db = dbe.OpenDatabase(GetDbPath())
        i = 0
        For Each col In plan("order")
            i = i + 1
            stepName = "列「" & col("name") & "」の順番"
            db.TableDefs(t).Fields(col("name")).OrdinalPosition = i
        Next
        db.Close
        Set db = Nothing: Set dbe = Nothing
        cn.Open cs
        WriteLog "列の順番", t
    End If
    Exit Function
Fail:
    ApplyColumnChanges = stepName & ": " & Err.Description
    On Error Resume Next
    If Not db Is Nothing Then db.Close
    If cn.State <> adStateOpen Then cn.Open cs
End Function

Private Sub RestoreConstraints(ByVal cn As Object, ByVal t As String, ByVal cols As Collection, ByVal incoming As Collection, _
                               ByVal renameMap As Object, ByVal warnings As Collection)
    Dim s As String, col As Variant, fk As Variant, pkCol As String
    On Error Resume Next
    s = PkSql(t, cols)
    If Len(s) > 0 Then
        ExecSql cn, s
        If Err.Number <> 0 Then warnings.Add "主キーを作れませんでした: " & Err.Description
        Err.Clear
    End If
    For Each col In cols
        s = IndexSql(t, col)
        If Len(s) > 0 Then
            ExecSql cn, s
            If Err.Number <> 0 Then warnings.Add "インデックスを作れませんでした（" & col("name") & "）: " & Err.Description
            Err.Clear
        End If
    Next
    For Each col In cols
        s = FkSql(t, col)
        If Len(s) > 0 Then
            ExecSql cn, s
            If Err.Number <> 0 Then warnings.Add "リレーションを作れませんでした（" & col("name") & " → " & col("ref") & "）: " & Err.Description
            Err.Clear
        End If
    Next
    ' ほかのテーブルからこのテーブルへのリレーション
    For Each fk In incoming
        pkCol = fk("pkCol")
        If renameMap.Exists(pkCol) Then pkCol = renameMap(pkCol)
        ExecSql cn, "ALTER TABLE " & Q(fk("fkTable")) & " ADD CONSTRAINT " & Q(fk("name")) & _
                    " FOREIGN KEY (" & Q(fk("fkCol")) & ") REFERENCES " & Q(t) & " (" & Q(pkCol) & ")"
        If Err.Number <> 0 Then warnings.Add "リレーションを作り直せませんでした（" & fk("fkTable") & "." & fk("fkCol") & " → " & t & "." & pkCol & "）: " & Err.Description
        Err.Clear
    Next
End Sub

' 列を削除する（テストからも呼ぶ）
Public Function DropColumnCore(ByVal ws As Worksheet, ByVal colName As String) As Boolean
    Dim cn As Object, t As String, fk As Variant, ix As Variant, c As Variant, hit As Boolean, errs As New Collection
    On Error GoTo EH
    If Denied(CanDropTables(), "列の削除") Then Exit Function
    If Not RequireDb() Then Exit Function
    If RefuseOtherDb(ws) Then Exit Function
    If RefuseLink(ws) Then Exit Function
    t = SheetTableName(ws)
    BeginBusy
    Set cn = OpenConn()
    If PlanData(cn, ws, t, errs, False).Count > 0 Or errs.Count > 0 Then
        EndBusy
        If Ask("保存していないデータの変更があります。列を削除するとシートを DB から読み直すので、その変更は消えます。よろしいですか？", _
               vbOKCancel Or vbDefaultButton2 Or vbExclamation, vbOK) <> vbOK Then CloseConn cn: Exit Function
        BeginBusy
    End If
    EndBusy
    If Ask("列「" & colName & "」を「" & t & "」から削除します。この列のデータも消え、元に戻せません。" & vbCrLf & _
           "（この列に関わるリレーションとインデックスも削除します）" & vbCrLf & vbCrLf & "本当に削除しますか？", _
           vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then CloseConn cn: Exit Function
    BeginBusy
    For Each fk In GetForeignKeys(cn)
        If (StrComp(fk("fkTable"), t, vbTextCompare) = 0 And StrComp(fk("fkCol"), colName, vbTextCompare) = 0) Or _
           (StrComp(fk("pkTable"), t, vbTextCompare) = 0 And StrComp(fk("pkCol"), colName, vbTextCompare) = 0) Then
            ExecSql cn, "ALTER TABLE " & Q(fk("fkTable")) & " DROP CONSTRAINT " & Q(fk("name"))
        End If
    Next
    For Each ix In GetIndexes(cn, t)
        hit = False
        For Each c In ix("cols")
            If StrComp(c, colName, vbTextCompare) = 0 Then hit = True
        Next
        If hit Then DropIndex cn, t, ix
    Next
    ExecSql cn, "ALTER TABLE " & Q(t) & " DROP COLUMN " & Q(colName)
    DeleteSoftRefs cn, t, colName
    WriteLog "列削除", t & "." & colName
    RenderTableSheet cn, ws, t
    RefreshNavIfShown cn
    CloseConn cn
    EndBusy
    Notify "列「" & colName & "」を削除しました。"
    DropColumnCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "列を削除できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function
