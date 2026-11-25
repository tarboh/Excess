Attribute VB_Name = "modUI"
'==============================================================================
' Excess - メニューシートの操作と、各シートの組み立て
'==============================================================================
Option Explicit

Private Const MENU_LIST_HEAD As Long = 12
Private Const MENU_LIST_FIRST As Long = 13

'==============================================================================
' メニューのボタン
'==============================================================================
Public Sub Excess_NewDatabase()
    Dim p As Variant
    On Error GoTo EH
    If Denied(CanManageDb(), "DB の作成") Then Exit Sub
    p = Application.GetSaveAsFilename(InitialFileName:=ThisWorkbook.Path & "\NewDatabase.accdb", _
                                      FileFilter:="Access データベース (*.accdb),*.accdb", Title:="作る DB ファイルの場所と名前")
    If VarType(p) = vbBoolean Then Exit Sub
    If LCase$(Right$(p, 6)) <> ".accdb" Then p = p & ".accdb"
    CreateDatabaseAt CStr(p)
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

' DB ファイルを作って、メニューの DB パスに入れる（テストからも呼ぶ）
Public Function CreateDatabaseAt(ByVal p As String) As Boolean
    If Denied(CanManageDb(), "DB の作成") Then Exit Function
    If FileExists(p) Then
        If Ask("同じ名前のファイルがあります。消して作り直しますか？" & vbCrLf & p, vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then Exit Function
        Kill p
    End If
    CreateDatabaseFile p
    SetDbPath p
    Excess_RefreshTableList
    Notify "DB を作りました。" & vbCrLf & p & vbCrLf & vbCrLf & "次は「テーブル定義」シートでテーブルを定義して［テーブルを作成］を押してください。"
    CreateDatabaseAt = True
End Function

Public Sub Excess_SelectDatabase()
    Dim p As Variant
    p = Application.GetOpenFilename(FileFilter:="Access データベース (*.accdb;*.mdb),*.accdb;*.mdb", Title:="使う DB ファイルを選ぶ")
    If VarType(p) = vbBoolean Then Exit Sub
    SetDbPath CStr(p)
    Excess_RefreshTableList
End Sub

' DB ファイルを削除する（ツール1 だけ）
Public Sub Excess_DeleteDatabase()
    Dim p As String, lk As String
    On Error GoTo EH
    If Denied(CanManageDb(), "DB の削除") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    p = GetDbPath()
    lk = Left$(p, InStrRev(p, ".")) & IIf(LCase$(Right$(p, 4)) = ".mdb", "ldb", "laccdb")
    If FileExists(lk) Then
        Notify "DB が使用中です（Access などで開かれています）。閉じてからもう一度押してください。" & vbCrLf & p, vbExclamation
        Exit Sub
    End If
    If Ask("DB ファイルを削除します。中のテーブルとデータはすべて消え、元に戻せません（ごみ箱にも入りません）。" & vbCrLf & _
           p & vbCrLf & vbCrLf & "本当に削除しますか？", vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then Exit Sub
    Kill p
    SetDbPath ""
    ClearTableList
    GetSheet(SH_MENU).Range("C10").Value = ""
    WriteLog "DB削除", p
    Notify "DB ファイルを削除しました。" & vbCrLf & p & vbCrLf & vbCrLf & "（入力シートは残してあります）"
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Notify "DB ファイルを削除できませんでした。" & vbCrLf & ehMsg, vbCritical
End Sub

Public Sub Excess_OpenInAccess()
    If Denied(Edition() <> ED_USER, "Access で開く") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    ThisWorkbook.FollowHyperlink GetDbPath()
End Sub

Public Sub Excess_RefreshTableList()
    Dim cn As Object
    On Error GoTo EH
    If Len(GetDbPath()) = 0 Then Exit Sub
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    RefreshTableListCore cn
    CloseConn cn
    EndBusy
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Private Sub ClearTableList()
    Dim ws As Worksheet
    Set ws = GetSheet(SH_MENU)
    With ws.Range(ws.Cells(MENU_LIST_FIRST, 2), ws.Cells(ws.Rows.Count, 6))
        .ClearContents
        .Borders.LineStyle = xlNone
    End With
    ThisWorkbook.Names(NM_TABLELIST).RefersTo = "='" & SH_MENU & "'!$B$" & MENU_LIST_FIRST
End Sub

Public Sub RefreshTableListCore(ByVal cn As Object)
    Dim ws As Worksheet, t As Variant, r As Long, infos As Collection, info As Variant, cols As New Collection
    Set ws = GetSheet(SH_MENU)
    ClearTableList
    r = MENU_LIST_FIRST
    For Each t In GetTableNames(cn)
        Set infos = GetColumnInfos(cn, CStr(t))
        ws.Cells(r, 2).Value = "'" & t
        ws.Cells(r, 3).Value = infos.Count
        ws.Cells(r, 4).Value = CountRows(cn, CStr(t))
        If GetSheet(DataSheetName(CStr(t))) Is Nothing Then ws.Cells(r, 5).Value = "" Else ws.Cells(r, 5).Value = DataSheetName(CStr(t))
        If GetSheet(LayoutSheetName(CStr(t))) Is Nothing Then ws.Cells(r, 6).Value = "" Else ws.Cells(r, 6).Value = LayoutSheetName(CStr(t))
        cols.Add t & ".*"
        For Each info In infos
            cols.Add t & "." & info("name")
        Next
        r = r + 1
    Next
    UpdateColumnList cols
    If r > MENU_LIST_FIRST Then
        ws.Range(ws.Cells(MENU_LIST_FIRST, 2), ws.Cells(r - 1, 6)).Borders.LineStyle = xlContinuous
        ws.Range(ws.Cells(MENU_LIST_FIRST, 2), ws.Cells(r - 1, 6)).Borders.Color = RGB(200, 200, 200)
        ThisWorkbook.Names(NM_TABLELIST).RefersTo = "='" & SH_MENU & "'!$B$" & MENU_LIST_FIRST & ":$B$" & (r - 1)
    Else
        ThisWorkbook.Names(NM_TABLELIST).RefersTo = "='" & SH_MENU & "'!$B$" & MENU_LIST_FIRST
    End If
    ws.Range("C10").Value = (r - MENU_LIST_FIRST) & " テーブル（" & Format$(Now, "hh:nn:ss") & " 時点）"
End Sub

' 対象テーブル（メニューのプルダウン）。テーブル一覧のセルを選んでいればそれを使う
Private Function TargetTable() As String
    Dim ws As Worksheet, t As String
    Set ws = GetSheet(SH_MENU)
    If ActiveSheet Is ws Then
        If ActiveCell.Column = 2 And ActiveCell.Row >= MENU_LIST_FIRST Then t = Trim$(CStr(ActiveCell.Value))
    End If
    If Len(t) = 0 Then t = Trim$(CStr(ThisWorkbook.Names(NM_TARGET).RefersToRange.Value))
    If Len(t) = 0 Then Notify "対象テーブルを選んでください（プルダウンか、テーブル一覧のテーブル名のセル）。", vbExclamation
    TargetTable = t
End Function

Public Sub Excess_CreateDataSheetForTarget()
    Dim cn As Object, t As String
    On Error GoTo EH
    If Not RequireDb() Then Exit Sub
    t = TargetTable()
    If Len(t) = 0 Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    CreateDataSheetCore cn, t, False
    RefreshTableListCore cn
    CloseConn cn
    EndBusy
    GetSheet(DataSheetName(t)).Activate
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

' 対象テーブルの画面レイアウト（L_ シート）を作る
Public Sub Excess_CreateLayoutForTarget()
    Dim cn As Object, t As String
    On Error GoTo EH
    If Not RequireDb() Then Exit Sub
    t = TargetTable()
    If Len(t) = 0 Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    CreateLayoutSheet cn, t, False
    RefreshTableListCore cn
    CloseConn cn
    EndBusy
    GetSheet(LayoutSheetName(t)).Activate
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

' 対象テーブルの画面を開く（レイアウトがなければ既定の配置で作る）
Public Sub Excess_OpenFormForTarget()
    Dim t As String
    If Not RequireDb() Then Exit Sub
    t = TargetTable()
    If Len(t) = 0 Then Exit Sub
    OpenRecordForm t, Empty, Nothing, True
End Sub

Public Sub Excess_CreateAllDataSheets()
    Dim cn As Object, t As Variant, n As Long
    On Error GoTo EH
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    For Each t In GetTableNames(cn)
        If GetSheet(DataSheetName(CStr(t))) Is Nothing Then
            CreateDataSheetCore cn, CStr(t), True
            n = n + 1
        End If
    Next
    RefreshTableListCore cn
    CloseConn cn
    EndBusy
    GetSheet(SH_MENU).Activate
    Notify n & " 枚の入力シートを作りました（すでにあるシートはそのままです）。"
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Public Sub Excess_DropTargetTable()
    Dim cn As Object, t As String, one As New Collection, dropped As Collection, ws As Worksheet, msg As String
    On Error GoTo EH
    If Denied(CanDropTables(), "テーブルの削除") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    t = TargetTable()
    If Len(t) = 0 Then Exit Sub
    If Ask("テーブル「" & t & "」を DB から削除します。中のデータも消え、元に戻せません。" & vbCrLf & _
           "（このテーブルに関わるリレーションも削除します）" & vbCrLf & vbCrLf & "本当に削除しますか？", _
           vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    one.Add t
    Set dropped = DropForeignKeysAround(cn, one)
    ExecSql cn, "DROP TABLE " & Q(t)
    RefreshTableListCore cn
    CloseConn cn
    EndBusy
    msg = "テーブル「" & t & "」を削除しました。"
    If dropped.Count > 0 Then msg = msg & vbCrLf & "削除したリレーション: " & JoinCollection(dropped, "、")
    Set ws = GetSheet(DataSheetName(t))
    If Not ws Is Nothing Then msg = msg & vbCrLf & "（入力シート「" & ws.Name & "」は残してあります）"
    WriteLog "テーブル削除", t
    Notify msg
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Public Sub Excess_GoDef()
    If Denied(Not GetSheet(SH_DEF) Is Nothing, "テーブル定義") Then Exit Sub
    GetSheet(SH_DEF).Activate
End Sub

Public Sub Excess_GoSql()
    GetSheet(SH_SQL).Activate
End Sub

Public Sub Excess_ClearLog()
    Dim ws As Worksheet
    If Ask("ログを消します。よろしいですか？", vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then Exit Sub
    Set ws = GetSheet(SH_LOG)
    ws.Range(ws.Cells(2, 1), ws.Cells(ws.Rows.Count, 3)).ClearContents
End Sub

'==============================================================================
' シートの組み立て（ビルド時に 1 回だけ呼ぶ）
'==============================================================================
Public Sub Excess_BuildSheets()
    Dim ws As Worksheet, keep As Object, nm As Variant
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    SetFullEdition
    Set keep = NewDict()
    For Each nm In Array(SH_MENU, SH_DEF, SH_QDEF, SH_SQL, SH_LOG, SH_LIST)
        keep(nm) = True
        EnsureSheet CStr(nm)
    Next
    For Each ws In ThisWorkbook.Worksheets
        If Not keep.Exists(ws.Name) Then ws.Delete
    Next
    GetSheet(SH_MENU).Move Before:=ThisWorkbook.Worksheets(1)
    GetSheet(SH_DEF).Move After:=GetSheet(SH_MENU)
    GetSheet(SH_QDEF).Move After:=GetSheet(SH_DEF)
    GetSheet(SH_SQL).Move After:=GetSheet(SH_QDEF)
    GetSheet(SH_LOG).Move After:=GetSheet(SH_SQL)
    GetSheet(SH_LIST).Move After:=GetSheet(SH_LOG)
    GetSheet(SH_LIST).Cells.Clear
    UpdateColumnList New Collection
    GetSheet(SH_LIST).Visible = xlSheetVeryHidden

    BuildLogSheet GetSheet(SH_LOG)
    BuildMenuSheet GetSheet(SH_MENU)
    BuildDefSheet GetSheet(SH_DEF)
    BuildQueryDefSheet GetSheet(SH_QDEF)
    BuildSqlSheet GetSheet(SH_SQL)

    GetSheet(SH_MENU).Activate
    GetSheet(SH_MENU).Range("C4").Select
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

' 版を変えたあとにメニューと SQL シートを組み直す（Excess_ApplyEdition から呼ぶ）
Public Sub RebuildForEdition(ByVal dbPath As String)
    BuildMenuSheet GetSheet(SH_MENU)
    SetDbPath dbPath
    BuildSqlSheet GetSheet(SH_SQL)
End Sub

' 横に並べてボタンを置く。次のボタンの位置（offsetX）を返す
Private Function PlaceButton(ByVal ws As Worksheet, ByVal caption As String, ByVal macroName As String, _
                             ByVal anchor As Range, ByVal widthPt As Single, ByVal offsetX As Single, _
                             Optional ByVal color As Long = CLR_BUTTON) As Single
    AddButton ws, caption, macroName, anchor, widthPt, offsetX, color
    PlaceButton = offsetX + widthPt + 6
End Function

Private Sub PrepareSheet(ByVal ws As Worksheet)
    ws.Cells.Clear
    DeleteShapes ws
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Activate
    ActiveWindow.DisplayGridlines = False
End Sub

Private Sub Title(ByVal ws As Worksheet, ByVal text As String, ByVal subText As String)
    With ws.Range("A1")
        .Value = text
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = CLR_HEADER
    End With
    ws.Rows(1).RowHeight = 30
    ws.Range("A2").Value = subText
    ws.Range("A2").Font.Color = RGB(110, 110, 110)
End Sub

Private Sub SetName(ByVal nm As String, ByVal refersTo As String)
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nm, RefersTo:=refersTo
End Sub

Private Sub BuildMenuSheet(ByVal ws As Worksheet)
    Dim steps As Variant, i As Long, ed As Long, x As Single, subTitle As String
    ed = Edition()
    PrepareSheet ws
    ws.Tab.Color = CLR_HEADER
    ws.Columns(1).ColumnWidth = 2
    ws.Columns(2).ColumnWidth = 24
    ws.Columns(3).ColumnWidth = 12
    ws.Columns(4).ColumnWidth = 12
    ws.Columns(5).ColumnWidth = 24
    ws.Columns(6).ColumnWidth = 36
    ws.Columns(7).ColumnWidth = 3
    ws.Columns(8).ColumnWidth = 60
    ws.Columns(9).ColumnWidth = 10
    Select Case ed
        Case ED_FULL: subTitle = "Excel から Access データベース（.accdb）を作って育てるツール"
        Case ED_DB: subTitle = "既存の Access データベース（.accdb）のテーブルとデータを扱うツール（DB の作成・削除はできません）"
        Case Else: subTitle = "Access データベースの既存テーブルにデータを入れる・見るためのツール"
    End Select
    Title ws, "Excess  " & EditionName(ed), subTitle

    ws.Range("B4").Value = "DB ファイル"
    ws.Range("B4").Font.Bold = True
    With ws.Range("C4:F4")
        .Merge
        .Interior.Color = CLR_INPUT
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(200, 200, 200)
        .ShrinkToFit = True
    End With
    SetName NM_DBPATH, "='" & SH_MENU & "'!$C$4"
    ws.Range("C3").Value = "フルパスか、このブックからの相対パス"
    ws.Range("C3").Font.Size = 8
    ws.Range("C3").Font.Color = RGB(128, 128, 128)

    ws.Rows(5).RowHeight = 28
    x = 0
    If ed = ED_FULL Then x = PlaceButton(ws, "新規DB作成", "Excess_NewDatabase", ws.Range("C5"), 100, x)
    x = PlaceButton(ws, "既存DBを選択", "Excess_SelectDatabase", ws.Range("C5"), 100, x)
    If ed <> ED_USER Then x = PlaceButton(ws, "Accessで開く", "Excess_OpenInAccess", ws.Range("C5"), 100, x, RGB(110, 110, 110))
    If ed = ED_FULL Then x = PlaceButton(ws, "DBを削除", "Excess_DeleteDatabase", ws.Range("C5"), 90, x, CLR_BUTTON_DANGER)

    ws.Range("B7").Value = "対象テーブル"
    ws.Range("B7").Font.Bold = True
    SetName NM_TABLELIST, "='" & SH_MENU & "'!$B$" & MENU_LIST_FIRST
    With ws.Range("C7:D7")
        .Merge
        .Interior.Color = CLR_INPUT
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(200, 200, 200)
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & NM_TABLELIST
    End With
    SetName NM_TARGET, "='" & SH_MENU & "'!$C$7"

    ws.Rows(8).RowHeight = 28
    x = PlaceButton(ws, "入力シートを作成", "Excess_CreateDataSheetForTarget", ws.Range("C8"), 100, 0)
    x = PlaceButton(ws, "全テーブルの入力シート", "Excess_CreateAllDataSheets", ws.Range("C8"), 124, x)
    x = PlaceButton(ws, "画面を作成", "Excess_CreateLayoutForTarget", ws.Range("C8"), 80, x, RGB(191, 143, 0))
    x = PlaceButton(ws, "画面を開く", "Excess_OpenFormForTarget", ws.Range("C8"), 80, x, RGB(191, 143, 0))
    If CanDropTables() Then x = PlaceButton(ws, "テーブルを削除", "Excess_DropTargetTable", ws.Range("C8"), 90, x, CLR_BUTTON_DANGER)

    ws.Range("B10").Value = "テーブル一覧"
    ws.Range("B10").Font.Bold = True
    ws.Rows(10).RowHeight = 24
    AddButton ws, "一覧を更新", "Excess_RefreshTableList", ws.Range("E10"), 90, 0
    ws.Range("C10").Font.Color = RGB(128, 128, 128)
    ws.Range("C10").Font.Size = 8

    ws.Range("B12").Value = "テーブル名"
    ws.Range("C12").Value = "列数"
    ws.Range("D12").Value = "件数"
    ws.Range("E12").Value = "入力シート"
    ws.Range("F12").Value = "画面レイアウト"
    With ws.Range("B12:F12")
        .Interior.Color = CLR_HEADER
        .Font.Color = CLR_HEADER_FONT
        .Font.Bold = True
    End With

    ' 使い方
    ws.Range("H4").Value = "使い方"
    ws.Range("H4").Font.Bold = True
    ws.Range("H4").Font.Size = 12
    Select Case ed
        Case ED_FULL
            steps = Array( _
                "1. ［新規DB作成］で .accdb を作る（既にあるなら［既存DBを選択］）", _
                "2. 「テーブル定義」でテーブルと列を書いて［テーブルを作成］（参照先＝リレーション）", _
                "3. 対象テーブルを選んで［入力シートを作成］し、データを書いて［DBへ投入］", _
                "     ・入力ミスや DB エラーのときは、その回の投入をすべて取り消します", _
                "4. 「クエリ定義」で テーブル.列 を並べて［クエリを実行］→「Q_」シートに結果", _
                "     ・テーブルの結合は、リレーションをたどって自動で組み立てます", _
                "5. 対象テーブルを選んで［画面を作成］→「L_」シートの図形が画面の配置", _
                "     ・図形を動かして［画面を開く］。1 件ずつ表示・編集・追加・削除できます", _
                "     ・クエリ結果の行をダブルクリックしても、その行の画面が開きます", _
                "6. 「SQL」シートで好きな SQL を実行できます", _
                "", _
                "まず試すなら下の［案件管理サンプルを作る］。実行内容は「ログ」シートに残ります。")
        Case ED_DB
            steps = Array( _
                "1. ［既存DBを選択］で使う .accdb を選ぶ（この版では DB の作成・削除はできません）", _
                "2. 「テーブル定義」の［DBから定義を読込］で今の定義を見る。足すときは［テーブルを作成］", _
                "3. 対象テーブルを選んで［入力シートを作成］し、データを書いて［DBへ投入］", _
                "     ・入力ミスや DB エラーのときは、その回の投入をすべて取り消します", _
                "4. 「クエリ定義」で テーブル.列 を並べて［クエリを実行］→「Q_」シートに結果", _
                "     ・テーブルの結合は、リレーションをたどって自動で組み立てます", _
                "5. 対象テーブルを選んで［画面を作成］→「L_」シートの図形が画面の配置", _
                "     ・図形を動かして［画面を開く］。1 件ずつ表示・編集・追加・削除できます", _
                "     ・クエリ結果の行をダブルクリックしても、その行の画面が開きます", _
                "6. 「SQL」シートで好きな SQL を実行できます", _
                "", _
                "実行した SQL や結果は「ログ」シートに残ります。")
        Case Else
            steps = Array( _
                "1. DB ファイルが違うときは［既存DBを選択］で選び直す", _
                "2. 対象テーブルを選んで［画面を開く］→ 1 件ずつ表示・編集・追加・削除", _
                "     ・クエリ結果の行をダブルクリックしても、その行の画面が開きます", _
                "3. まとめて入れるときは［入力シートを作成］し、データを書いて［DBへ投入］", _
                "     ・入力ミスや DB エラーのときは、その回の投入をすべて取り消します", _
                "4. 「クエリ定義」の［クエリを実行］で一覧を見る（結果は「Q_」シート）", _
                "5. 「SQL」シートでは SELECT だけ実行できます", _
                IIf(CanCreateTables(), "6. テーブルを足すときは「テーブル定義」シートで［テーブルを作成］", ""), _
                "", _
                "この版の設定:  テーブル作成 " & IIf(CanCreateTables(), OPT_ON, OPT_OFF) & _
                    "  ／  テーブル削除 " & IIf(CanDropTables(), OPT_ON, OPT_OFF), _
                "実行した内容は「ログ」シートに残ります。")
    End Select
    For i = 0 To UBound(steps)
        ws.Cells(5 + i, 8).Value = steps(i)
        ws.Cells(5 + i, 8).Font.Color = RGB(64, 64, 64)
    Next

    ws.Rows(18).RowHeight = 26
    x = 0
    If Not GetSheet(SH_DEF) Is Nothing Then x = PlaceButton(ws, "テーブル定義へ", "Excess_GoDef", ws.Range("H18"), 100, x, RGB(110, 110, 110))
    x = PlaceButton(ws, "クエリ定義へ", "Excess_GoQueryDef", ws.Range("H18"), 100, x, RGB(110, 110, 110))
    x = PlaceButton(ws, "SQLへ", "Excess_GoSql", ws.Range("H18"), 70, x, RGB(110, 110, 110))
    If ed = ED_FULL Then x = PlaceButton(ws, "案件管理サンプルを作る", "Excess_BuildSample", ws.Range("H18"), 150, x, RGB(237, 125, 49))

    If ed = ED_FULL Then BuildToolSection ws
End Sub

' ツール1 だけ：ツール2・3 を作る欄
Private Sub BuildToolSection(ByVal ws As Worksheet)
    Dim r As Long
    ws.Range("H20").Value = "ツール2・ツール3 を作る"
    ws.Range("H20").Font.Bold = True
    ws.Range("H20").Font.Size = 12
    ws.Range("H21").Value = "ツール2（既存DB版）: DB の作成・削除ができない版。テーブルの作成・削除、データ、SQL は使える"
    ws.Range("H22").Value = "ツール3（配布版）: 既存テーブルのデータ入力・読込と SELECT だけの版。作成・削除は下で選ぶ"
    ws.Range("H21:H22").Font.Color = RGB(64, 64, 64)
    ws.Range("H23").Value = "ツール3 のテーブル作成"
    ws.Range("H24").Value = "ツール3 のテーブル削除"
    ws.Range("H23:H24").HorizontalAlignment = xlRight
    For r = 23 To 24
        With ws.Cells(r, 9)
            .Value = OPT_OFF
            .Interior.Color = CLR_INPUT
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(200, 200, 200)
            .HorizontalAlignment = xlCenter
            .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=OPT_ON & "," & OPT_OFF
        End With
    Next
    SetName NM_OPT_CREATE, "='" & SH_MENU & "'!$I$23"
    SetName NM_OPT_DROP, "='" & SH_MENU & "'!$I$24"
    ws.Range("H25").Value = "今の DB ファイルを引き継ぎます。入力シートは形だけ残し、入力データとログは消します。"
    ws.Range("H25").Font.Size = 8
    ws.Range("H25").Font.Color = RGB(128, 128, 128)
    ws.Rows(26).RowHeight = 28
    AddButton ws, "ツール2を作成", "Excess_MakeTool2", ws.Range("H26"), 110, 0
    AddButton ws, "ツール3を作成", "Excess_MakeTool3", ws.Range("H26"), 110, 116
End Sub

Private Sub BuildDefSheet(ByVal ws As Worksheet)
    Dim heads As Variant, widths As Variant, i As Long, sample As Variant, r As Long
    PrepareSheet ws
    ActiveWindow.DisplayGridlines = True
    ws.Tab.Color = RGB(237, 125, 49)
    Title ws, "テーブル定義", "1 行に 1 列ずつ書きます。テーブル名が空の行は、上のテーブルの続きです。データ型はプルダウンから。○ の欄は何か書けば ON。"

    heads = Array("テーブル名", "列名", "データ型", "サイズ/精度", "小数桁", "主キー", "必須", "一意", "インデックス", "既定値", "参照先(テーブル.列)", "説明")
    widths = Array(16, 18, 14, 10, 7, 7, 6, 6, 10, 14, 22, 30)
    For i = 0 To UBound(heads)
        ws.Cells(DEF_HEAD_ROW, i + 1).Value = heads(i)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next

    ' ボタンは列幅を決めた後に置く
    ws.Rows(3).RowHeight = 28
    AddButton ws, "テーブルを作成", "Excess_CreateTables", ws.Range("A3"), 110, 0
    AddButton ws, "DDLをプレビュー", "Excess_PreviewDdl", ws.Range("A3"), 110, 116
    AddButton ws, "DBから定義を読込", "Excess_LoadDefinitions", ws.Range("A3"), 120, 232
    AddButton ws, "全テーブルの入力シート", "Excess_CreateAllDataSheets", ws.Range("A3"), 140, 358
    AddButton ws, "定義をクリア", "Excess_ClearDefinitions", ws.Range("A3"), 90, 504, CLR_BUTTON_DANGER
    AddButton ws, "メニューへ", "Excess_GoMenu", ws.Range("A3"), 80, 600, RGB(110, 110, 110)
    ws.Range("A4").Value = "サイズ: テキストは文字数(1～255、空欄なら255)、10進数は精度(空欄なら18)。既定値: そのまま SQL に入ります（テキストは自動で ' で囲みます。Now() なども可）。"
    ws.Range("A4").Font.Size = 8
    ws.Range("A4").Font.Color = RGB(128, 128, 128)
    With ws.Range(ws.Cells(DEF_HEAD_ROW, 1), ws.Cells(DEF_HEAD_ROW, DC_LAST))
        .Interior.Color = CLR_HEADER
        .Font.Color = CLR_HEADER_FONT
        .Font.Bold = True
        .WrapText = True
    End With
    ws.Rows(DEF_HEAD_ROW).RowHeight = 30

    With ws.Range(ws.Cells(DEF_FIRST_ROW, DC_TYPE), ws.Cells(2000, DC_TYPE)).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=TYPE_LIST
    End With
    With ws.Range(ws.Cells(DEF_FIRST_ROW, DC_PK), ws.Cells(2000, DC_INDEX))
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:="○"
        .HorizontalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(DEF_FIRST_ROW, DC_DEFAULT), ws.Cells(2000, DC_DEFAULT)).NumberFormat = "@"
    ws.Range(ws.Cells(DEF_FIRST_ROW, DC_TABLE), ws.Cells(2000, DC_TABLE)).Font.Bold = True

    ' サンプル
    sample = Array( _
        Array("顧客", "顧客ID", "オートナンバー", "", "", "○", "", "", "", "", "", "顧客を表す番号"), _
        Array("", "顧客名", "テキスト", 100, "", "", "○", "", "", "", "", ""), _
        Array("", "フリガナ", "テキスト", 100, "", "", "", "", "○", "", "", ""), _
        Array("", "メール", "テキスト", 255, "", "", "", "○", "", "", "", "重複不可"), _
        Array("", "登録日時", "日付/時刻", "", "", "", "○", "", "", "Now()", "", ""), _
        Array("", "有効", "Yes/No", "", "", "", "", "", "", "True", "", ""), _
        Array("商品", "商品コード", "テキスト", 20, "", "○", "", "", "", "", "", ""), _
        Array("", "商品名", "テキスト", 100, "", "", "○", "", "", "", "", ""), _
        Array("", "単価", "通貨", "", "", "", "○", "", "", "0", "", "税抜"), _
        Array("", "在庫数", "長整数", "", "", "", "", "", "", "0", "", ""), _
        Array("", "備考", "長いテキスト", "", "", "", "", "", "", "", "", ""), _
        Array("注文", "注文ID", "オートナンバー", "", "", "○", "", "", "", "", "", ""), _
        Array("", "顧客ID", "長整数", "", "", "", "○", "", "", "", "顧客.顧客ID", ""), _
        Array("", "商品コード", "テキスト", 20, "", "", "○", "", "", "", "商品.商品コード", ""), _
        Array("", "数量", "整数", "", "", "", "○", "", "", "1", "", ""), _
        Array("", "割引率", "10進数", 5, 2, "", "", "", "", "0", "", "0.10 = 10%"), _
        Array("", "注文日時", "日付/時刻", "", "", "", "○", "", "", "Now()", "", ""))
    For r = 0 To UBound(sample)
        For i = 0 To DC_LAST - 1
            If Len(CStr(sample(r)(i))) > 0 Then ws.Cells(DEF_FIRST_ROW + r, i + 1).Value = sample(r)(i)
        Next
        If Len(CStr(sample(r)(0))) > 0 Then
            ws.Range(ws.Cells(DEF_FIRST_ROW + r, 1), ws.Cells(DEF_FIRST_ROW + r, DC_LAST)).Borders(8).Weight = xlThin
        End If
    Next

    ws.Range("A" & DEF_FIRST_ROW).Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
End Sub

Private Sub BuildQueryDefSheet(ByVal ws As Worksheet)
    Dim heads As Variant, widths As Variant, i As Long
    PrepareSheet ws
    ActiveWindow.DisplayGridlines = True
    ws.Tab.Color = RGB(91, 155, 213)
    Title ws, "クエリ定義", "1 行に 1 列。「テーブル.列」を並べると、リレーションをたどってテーブルを自動で結合します。クエリ名が空の行は、上のクエリの続きです。"
    heads = Array("クエリ名", "列（テーブル.列 か 式）", "表示名", "集計", "並べ替え", "並べ順", "条件", "非表示", "メモ")
    widths = Array(16, 28, 14, 10, 9, 7, 24, 7, 30)
    For i = 0 To UBound(heads)
        ws.Cells(QDEF_HEAD_ROW, i + 1).Value = heads(i)
        ws.Columns(i + 1).ColumnWidth = widths(i)
    Next
    ws.Rows(3).RowHeight = 28
    AddButton ws, "クエリを実行", "Excess_RunQuery", ws.Range("A3"), 100, 0
    AddButton ws, "SQLを見る", "Excess_PreviewQuerySql", ws.Range("A3"), 90, 106
    AddButton ws, "DBに保存", "Excess_SaveQueriesToDb", ws.Range("A3"), 90, 202
    AddButton ws, "定義をクリア", "Excess_ClearQueryDefs", ws.Range("A3"), 90, 298, CLR_BUTTON_DANGER
    AddButton ws, "メニューへ", "Excess_GoMenu", ws.Range("A3"), 80, 394, RGB(110, 110, 110)
    ws.Range("A4").Value = "［クエリを実行］はカーソルのある行のクエリ。列は プルダウンの候補か「テーブル.*」（全列）。条件の例: 対応中 ／ <> '完了' ／ >= 100 ／ Like '*株式会社*' ／ Between #2026/01/01# And #2026/03/31#"
    ws.Range("A4").Font.Size = 8
    ws.Range("A4").Font.Color = RGB(128, 128, 128)
    With ws.Range(ws.Cells(QDEF_HEAD_ROW, 1), ws.Cells(QDEF_HEAD_ROW, QC_LAST))
        .Interior.Color = CLR_HEADER
        .Font.Color = CLR_HEADER_FONT
        .Font.Bold = True
        .WrapText = True
    End With
    ws.Rows(QDEF_HEAD_ROW).RowHeight = 30
    With ws.Range(ws.Cells(QDEF_FIRST_ROW, QC_COL), ws.Cells(2000, QC_COL)).Validation
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertInformation, Formula1:="=" & NM_COLLIST
        .ShowError = False
    End With
    ws.Range(ws.Cells(QDEF_FIRST_ROW, QC_AGG), ws.Cells(2000, QC_AGG)).Validation.Add _
        Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=AGG_LIST
    ws.Range(ws.Cells(QDEF_FIRST_ROW, QC_SORT), ws.Cells(2000, QC_SORT)).Validation.Add _
        Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=SORT_ASC & "," & SORT_DESC
    With ws.Range(ws.Cells(QDEF_FIRST_ROW, QC_HIDE), ws.Cells(2000, QC_HIDE))
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertWarning, Formula1:="○"
        .HorizontalAlignment = xlCenter
    End With
    ws.Range(ws.Cells(QDEF_FIRST_ROW, QC_COND), ws.Cells(2000, QC_COND)).NumberFormat = "@"
    ws.Range(ws.Cells(QDEF_FIRST_ROW, QC_NAME), ws.Cells(2000, QC_NAME)).Font.Bold = True

    WriteQueryDefRows ws, Array( _
        Array("注文一覧", "注文.注文ID", "", "", "降順", "", "", "", "新しい注文から"), _
        Array("", "注文.注文日時", "", "", "", "", "", "", ""), _
        Array("", "顧客.顧客名", "", "", "", "", "", "", "注文から顧客へ自動で結合"), _
        Array("", "商品.商品名", "", "", "", "", "", "", ""), _
        Array("", "注文.数量", "", "", "", "", "", "", ""), _
        Array("", "商品.単価", "", "", "", "", "", "", ""), _
        Array("", "[商品].[単価]*[注文].[数量]", "金額", "", "", "", "", "", "式も書けます（表示名が必要）"), _
        Array("顧客別の数量", "顧客.顧客名", "", "グループ化", "昇順", "", "", "", ""), _
        Array("", "注文.注文ID", "注文数", "件数", "", "", "", "", ""), _
        Array("", "注文.数量", "", "合計", "", "", "", "", ""))
    ws.Range("A" & QDEF_FIRST_ROW).Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
End Sub

' クエリ定義シートに行を書く（クエリ名のある行の上に区切り線）
Public Sub WriteQueryDefRows(ByVal ws As Worksheet, ByVal rows As Variant)
    Dim r As Long, i As Long, base As Long
    base = QDefLastRow(ws) + 1
    If base < QDEF_FIRST_ROW Then base = QDEF_FIRST_ROW
    For r = 0 To UBound(rows)
        For i = 0 To QC_LAST - 1
            If Len(CStr(rows(r)(i))) > 0 Then ws.Cells(base + r, i + 1).Value = rows(r)(i)
        Next
        If Len(CStr(rows(r)(0))) > 0 Then
            ws.Range(ws.Cells(base + r, 1), ws.Cells(base + r, QC_LAST)).Borders(8).Weight = xlThin
        End If
    Next
End Sub

Private Sub BuildSqlSheet(ByVal ws As Worksheet)
    PrepareSheet ws
    ActiveWindow.DisplayGridlines = True
    ws.Tab.Color = RGB(165, 105, 189)
    If CanRunAnySql() Then
        Title ws, "SQL", "B4 に SQL を 1 文書いて［実行］。SELECT は下に結果が出ます。INSERT / UPDATE / DELETE / CREATE なども実行できます。"
    Else
        Title ws, "SQL", "B4 に SELECT 文を 1 つ書いて［実行］。下に結果が出ます（この版では SELECT だけ実行できます）。"
    End If
    ws.Columns(1).ColumnWidth = 14
    ws.Rows(3).RowHeight = 28
    AddButton ws, "実行", "Excess_RunSql", ws.Range("B3"), 90, 0
    AddButton ws, "結果をクリア", "Excess_ClearSql", ws.Range("B3"), 90, 96, RGB(110, 110, 110)
    AddButton ws, "メニューへ", "Excess_GoMenu", ws.Range("B3"), 80, 192, RGB(110, 110, 110)
    ws.Range("A4").Value = "SQL"
    ws.Range("A4").Font.Bold = True
    With ws.Range("B4:J11")
        .Merge
        .WrapText = True
        .VerticalAlignment = xlTop
        .Interior.Color = CLR_INPUT
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(200, 200, 200)
        .Font.Name = "Consolas"
        .NumberFormat = "@"
    End With
    ws.Range("B4").Value = "SELECT * FROM [顧客]"
    ws.Range("A13").Value = "結果"
    ws.Range("A13").Font.Bold = True
End Sub

Private Sub BuildLogSheet(ByVal ws As Worksheet)
    PrepareSheet ws
    ActiveWindow.DisplayGridlines = True
    ws.Tab.Color = RGB(128, 128, 128)
    ws.Range("A1").Value = "日時"
    ws.Range("B1").Value = "種別"
    ws.Range("C1").Value = "内容"
    With ws.Range("A1:C1")
        .Interior.Color = CLR_HEADER
        .Font.Color = CLR_HEADER_FONT
        .Font.Bold = True
    End With
    ws.Columns(1).ColumnWidth = 19
    ws.Columns(1).NumberFormat = "yyyy/mm/dd hh:mm:ss"
    ws.Columns(2).ColumnWidth = 12
    ws.Columns(3).ColumnWidth = 140
    ws.Range("A1").NumberFormat = "General"
    ws.Rows(1).RowHeight = 24
    AddButton ws, "ログをクリア", "Excess_ClearLog", ws.Range("C1"), 90, 60, RGB(110, 110, 110)
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
End Sub
