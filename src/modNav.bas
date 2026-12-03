Attribute VB_Name = "modNav"
'==============================================================================
' Excess - DB シート（開く・作る）、一覧シート（テーブルとクエリ）、ツール作成シート
'          と、ビルド時のシートの組み立て
'==============================================================================
Option Explicit

' 一覧シートの位置
Public Const NAV_HEAD As Long = 9
Public Const NAV_FIRST As Long = 10
Public Const NV_TABLE As Long = 2     ' B テーブル名
Public Const NV_ROWS As Long = 3      ' C 件数
Public Const NV_COLS As Long = 4      ' D 列数
Public Const NV_FORM As Long = 5      ' E 画面
Public Const NV_LINK As Long = 6      ' F リンク先（リンクのテーブルだけ）
Public Const NV_QUERY As Long = 8     ' H クエリ名
Public Const NV_QWHERE As Long = 9    ' I 保存先
Public Const NV_QLAST As Long = 10    ' J 前の結果

'==============================================================================
' DB シート
'==============================================================================
Public Sub Excess_OpenDatabase()
    Dim p As Variant, cur As String
    On Error Resume Next
    cur = GetDbPath()
    If Len(cur) > 0 And InStr(cur, "\") > 0 Then ChDrive Left$(cur, 1): ChDir Left$(cur, InStrRev(cur, "\") - 1)
    On Error GoTo 0
    p = Application.GetOpenFilename(FileFilter:="Access データベース (*.accdb;*.mdb),*.accdb;*.mdb", Title:="開く DB ファイルを選ぶ")
    If VarType(p) = vbBoolean Then Exit Sub
    OpenDatabaseAt CStr(p)
End Sub

' DB を開いて一覧へ移る（テストからも呼ぶ）
Public Function OpenDatabaseAt(ByVal p As String) As Boolean
    Dim cn As Object
    On Error GoTo EH
    If Not FileExists(p) Then Notify "DB ファイルが見つかりません。" & vbCrLf & p, vbExclamation: Exit Function
    BeginBusy
    Set cn = OpenConn(p)
    SetDbPath p
    RefreshNavCore cn
    CloseConn cn
    EndBusy
    WriteLog "DB を開く", p
    GetSheet(SH_NAV).Activate
    g_LastMessage = "DB を開きました: " & p
    OpenDatabaseAt = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "DB を開けませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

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

' DB ファイルを作って一覧へ移る（テストからも呼ぶ）
Public Function CreateDatabaseAt(ByVal p As String) As Boolean
    If Denied(CanManageDb(), "DB の作成") Then Exit Function
    If FileExists(p) Then
        If Ask("同じ名前のファイルがあります。消して作り直しますか？" & vbCrLf & p, vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then Exit Function
        Kill p
    End If
    CreateDatabaseFile p
    If Not OpenDatabaseAt(p) Then Exit Function
    Notify "DB を作りました。" & vbCrLf & p & vbCrLf & vbCrLf & "「一覧」の［テーブルを追加］でテーブルを作ってください。"
    CreateDatabaseAt = True
End Function

Public Sub Excess_GoDb()
    GetSheet(SH_DB).Activate
End Sub

'==============================================================================
' 一覧シート
'==============================================================================
Public Sub Excess_GoList()
    Dim cn As Object
    On Error GoTo EH
    If FileExists(GetDbPath()) Then
        BeginBusy
        Set cn = OpenConn()
        RefreshNavCore cn
        CloseConn cn
        EndBusy
    End If
    GetSheet(SH_NAV).Activate
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    GetSheet(SH_NAV).Activate
    Notify "一覧を更新できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Sub

Public Sub Excess_RefreshNav()
    If Not RequireDb() Then Exit Sub
    Excess_GoList
End Sub

Public Sub Excess_GoSql()
    GetSheet(SH_SQL).Activate
End Sub

Public Sub Excess_GoLog()
    GetSheet(SH_LOG).Activate
End Sub

Public Sub Excess_OpenInAccess()
    If Denied(Edition() <> ED_USER, "Access で開く") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    ThisWorkbook.FollowHyperlink GetDbPath()
End Sub

' 一覧を作り直す（DB の今のテーブルとクエリ）
Public Sub RefreshNavCore(ByVal cn As Object)
    Dim ws As Worksheet, t As Variant, r As Long, infos As Collection, info As Variant, cols As New Collection
    Dim qnames As Object, q As Variant, views As Collection, v As Variant, qs As Worksheet, st As String, nT As Long, nQ As Long
    Dim prevEvents As Boolean, links As Object
    Set ws = GetSheet(SH_NAV)
    If ws Is Nothing Then Exit Sub
    Set links = NewDict()
    For Each t In GetTableNames(cn)
        If IsLinkedTable(cn, CStr(t)) Then links(CStr(t)) = LinkSource(cn, CStr(t))
    Next
    prevEvents = Application.EnableEvents
    Application.EnableEvents = False
    ClearNavList ws

    ' テーブル
    r = NAV_FIRST
    For Each t In GetTableNames(cn)
        Set infos = GetColumnInfos(cn, CStr(t))
        ws.Cells(r, NV_TABLE).Value = "'" & t
        ws.Cells(r, NV_ROWS).Value = CountRows(cn, CStr(t))
        ws.Cells(r, NV_COLS).Value = infos.Count
        If Not GetSheet(LayoutSheetName(CStr(t))) Is Nothing Then ws.Cells(r, NV_FORM).Value = "あり"
        If links.Exists(CStr(t)) Then ws.Cells(r, NV_LINK).Value = "'" & FileNameOf(links(CStr(t)))
        cols.Add t & ".*"
        For Each info In infos
            cols.Add t & "." & info("name")
        Next
        r = r + 1
        nT = nT + 1
    Next
    If nT > 0 Then FormatNavRows ws, NV_TABLE, NV_LINK, nT

    ' クエリ（ブックのシートと、DB に保存したもの）
    Set qnames = NewDict()
    For Each q In GetQuerySheetNames()
        qnames(q) = "ブック"
    Next
    Set views = GetViewNames(cn)
    For Each v In views
        If qnames.Exists(v) Then qnames(v) = "ブック・DB" Else qnames(v) = "DB"
        ' DB のクエリの列も、クエリの［列］などの候補に入れる（テーブルと同じに使える）
        Set infos = Nothing
        On Error Resume Next
        Set infos = GetColumnInfos(cn, CStr(v))
        On Error GoTo 0
        If Not infos Is Nothing Then
            If infos.Count > 0 Then cols.Add v & ".*"
            For Each info In infos
                cols.Add v & "." & info("name")
            Next
        End If
    Next
    UpdateColumnList cols
    r = NAV_FIRST
    For Each q In qnames.Keys
        ws.Cells(r, NV_QUERY).Value = "'" & q
        ws.Cells(r, NV_QWHERE).Value = qnames(q)
        Set qs = FindQuerySheet(CStr(q))
        If Not qs Is Nothing Then
            st = CStr(qs.Range("A3").Value)
            If InStr(st, "　") > 0 Then st = Left$(st, InStr(st, "　") - 1)
            ws.Cells(r, NV_QLAST).Value = "'" & st
        End If
        r = r + 1
        nQ = nQ + 1
    Next
    If nQ > 0 Then FormatNavRows ws, NV_QUERY, NV_QLAST, nQ

    ws.Range("A2").Value = "DB: " & GetDbPath() & "　（" & nT & " テーブル・" & nQ & " クエリ、" & Format$(Now, "hh:nn:ss") & " 時点）"
    Application.EnableEvents = prevEvents
End Sub

Public Sub RefreshNavIfShown(ByVal cn As Object)
    On Error Resume Next
    RefreshNavCore cn
End Sub

Private Sub ClearNavList(ByVal ws As Worksheet)
    With ws.Range(ws.Cells(NAV_FIRST, NV_TABLE), ws.Cells(ws.Rows.Count, NV_QLAST))
        .ClearContents
        .Borders.LineStyle = xlNone
        .Interior.Pattern = xlNone
    End With
End Sub

Private Sub FormatNavRows(ByVal ws As Worksheet, ByVal c1 As Long, ByVal c2 As Long, ByVal n As Long)
    With ws.Range(ws.Cells(NAV_FIRST, c1), ws.Cells(NAV_FIRST + n - 1, c2))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(210, 210, 210)
    End With
    ws.Range(ws.Cells(NAV_FIRST, c1), ws.Cells(NAV_FIRST + n - 1, c1)).Font.Bold = True
    ws.Range(ws.Cells(NAV_FIRST, c1), ws.Cells(NAV_FIRST + n - 1, c1)).Font.Color = CLR_HEADER
End Sub

' 一覧で選んでいるテーブル（kind = "table"）かクエリ（"query"）
Private Function NavSelected(ByVal kind As String) As String
    Dim ws As Worksheet, c1 As Long, c2 As Long, s As String
    Set ws = GetSheet(SH_NAV)
    If kind = "table" Then c1 = NV_TABLE: c2 = NV_LINK Else c1 = NV_QUERY: c2 = NV_QLAST
    If ActiveSheet Is ws Then
        If ActiveCell.Row >= NAV_FIRST And ActiveCell.Column >= c1 And ActiveCell.Column <= c2 Then
            s = CellStr(ws.Cells(ActiveCell.Row, c1).Value)
        End If
    End If
    If Len(s) = 0 Then Notify "一覧で" & IIf(kind = "table", "テーブル", "クエリ") & "の名前のセルを選んでから押してください。", vbExclamation
    NavSelected = s
End Function

' 一覧のダブルクリック（テーブル・クエリを開く）
Public Function NavOnDoubleClick(ByVal ws As Worksheet, ByVal Target As Range) As Boolean
    Dim s As String
    If Target.Row < NAV_FIRST Then Exit Function
    If Target.Column >= NV_TABLE And Target.Column <= NV_LINK Then
        s = CellStr(ws.Cells(Target.Row, NV_TABLE).Value)
        If Len(s) > 0 Then OpenTableNamed s: NavOnDoubleClick = True
    ElseIf Target.Column >= NV_QUERY And Target.Column <= NV_QLAST Then
        s = CellStr(ws.Cells(Target.Row, NV_QUERY).Value)
        If Len(s) > 0 Then OpenQueryNamed s: NavOnDoubleClick = True
    End If
End Function

'--- テーブル -----------------------------------------------------------------
Public Sub Excess_NavOpenTable()
    Dim t As String
    t = NavSelected("table")
    If Len(t) > 0 Then OpenTableNamed t
End Sub

Public Function OpenTableNamed(ByVal t As String) As Boolean
    Dim cn As Object
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    OpenTableSheet cn, t
    CloseConn cn
    EndBusy
    OpenTableNamed = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "テーブルを開けませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Public Sub Excess_NavOpenForm()
    Dim t As String
    t = NavSelected("table")
    If Len(t) = 0 Then Exit Sub
    If Not RequireDb() Then Exit Sub
    OpenRecordForm t, Empty, Nothing, True
End Sub

Public Sub Excess_NavLayout()
    Dim cn As Object, t As String
    On Error GoTo EH
    t = NavSelected("table")
    If Len(t) = 0 Then Exit Sub
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    CreateLayoutSheet cn, t, False
    RefreshNavCore cn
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

Public Sub Excess_NavAddTable()
    Dim t As String
    If Denied(CanCreateTables(), "テーブルの追加") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    t = AskName("新しいテーブルの名前を入れてください。" & vbCrLf & "（ID というオートナンバーの主キーだけのテーブルができます。列はテーブルのシートで足します）")
    If Len(t) > 0 Then AddTableCore t
End Sub

Public Function AddTableCore(ByVal t As String) As Boolean
    Dim cn As Object, p As String, ws As Worksheet
    On Error GoTo EH
    If Denied(CanCreateTables(), "テーブルの追加") Then Exit Function
    If Not RequireDb() Then Exit Function
    p = NameProblem(t)
    If Len(p) > 0 Then Notify "テーブル名: " & p, vbExclamation: Exit Function
    BeginBusy
    Set cn = OpenConn()
    If NameTaken(cn, t) Then
        CloseConn cn
        EndBusy
        Notify "「" & t & "」という名前のテーブルかクエリが DB にもうあります。", vbExclamation
        Exit Function
    End If
    CreateEmptyTable cn, t
    WriteLog "テーブル追加", t
    RefreshNavCore cn
    Set ws = OpenTableSheet(cn, t)
    CloseConn cn
    EndBusy
    ws.Cells(3, TC_FIRST).Value = "テーブルを作りました（ID だけ）。右の列に列名と型を書くか［列を追加］を押して、［定義を反映］で DB に入れます。"
    g_LastMessage = "テーブル「" & t & "」を作りました"
    AddTableCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "テーブルを作れませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'--- リンクのテーブル ---------------------------------------------------------
Private Function FileNameOf(ByVal p As String) As String
    FileNameOf = Mid$(p, InStrRev(p, "\") + 1)
End Function

Private Function PickAccessFile(ByVal title As String) As String
    Dim p As Variant
    p = Application.GetOpenFilename(FileFilter:="Access データベース (*.accdb;*.mdb),*.accdb;*.mdb", Title:=title)
    If VarType(p) <> vbBoolean Then PickAccessFile = CStr(p)
End Function

' 別の DB ファイルにあるテーブルの名前（リンクは除く）
Public Function SourceTableNames(ByVal src As String) As Collection
    Dim cn As Object
    Set cn = OpenConn(src)
    Set SourceTableNames = GetTableNames(cn, False)
    CloseConn cn
End Function

Public Sub Excess_NavAddLink()
    Dim src As String, names As Collection, remote As String, nm As String, v As Variant, ok As Boolean
    If Denied(CanCreateTables(), "リンクの追加") Then Exit Sub
    If Not RequireDb() Then Exit Sub
    src = PickAccessFile("リンクするテーブルのある DB ファイルを選ぶ")
    If Len(src) = 0 Then Exit Sub
    On Error GoTo EH
    Set names = SourceTableNames(src)
    On Error GoTo 0
    If names.Count = 0 Then Notify "その DB にはテーブルがありません。" & vbCrLf & src, vbExclamation: Exit Sub
    remote = AskName("リンクするテーブルの名前を入れてください。" & vbCrLf & vbCrLf & "（" & JoinCollection(names, "、", 30) & "）", names(1))
    If Len(remote) = 0 Then Exit Sub
    For Each v In names
        If StrComp(v, remote, vbTextCompare) = 0 Then remote = v: ok = True
    Next
    If Not ok Then Notify "「" & remote & "」というテーブルは、その DB にありません。", vbExclamation: Exit Sub
    nm = AskName("この DB での名前を入れてください（リンク先と同じでもかまいません）。", remote)
    If Len(nm) = 0 Then Exit Sub
    AddLinkCore src, remote, nm
    Exit Sub
EH:
    Notify "その DB を開けませんでした。" & vbCrLf & Err.Description, vbExclamation
End Sub

' リンクを作ってテーブルのシートを開く（テストからも呼ぶ）
Public Function AddLinkCore(ByVal src As String, ByVal remote As String, ByVal nm As String) As Boolean
    Dim cn As Object, p As String
    On Error GoTo EH
    If Denied(CanCreateTables(), "リンクの追加") Then Exit Function
    If Not RequireDb() Then Exit Function
    If Not FileExists(src) Then Notify "DB ファイルが見つかりません。" & vbCrLf & src, vbExclamation: Exit Function
    If StrComp(src, GetDbPath(), vbTextCompare) = 0 Then Notify "今開いている DB と同じファイルにはリンクできません。", vbExclamation: Exit Function
    p = NameProblem(nm)
    If Len(p) > 0 Then Notify "テーブル名: " & p, vbExclamation: Exit Function
    BeginBusy
    Set cn = OpenConn()
    If NameTaken(cn, nm) Then
        CloseConn cn
        EndBusy
        Notify "「" & nm & "」という名前のテーブルかクエリが DB にもうあります。別の名前にしてください。", vbExclamation
        Exit Function
    End If
    CreateLinkedTable cn, nm, src, remote
    RefreshNavCore cn
    OpenTableSheet cn, nm
    CloseConn cn
    EndBusy
    g_LastMessage = "「" & nm & "」を " & FileNameOf(src) & " の「" & remote & "」にリンクしました"
    AddLinkCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "リンクを作れませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Public Sub Excess_NavRelink()
    Dim t As String, src As String
    If Denied(CanCreateTables(), "リンク先の変更") Then Exit Sub
    t = NavSelected("table")
    If Len(t) = 0 Then Exit Sub
    src = PickAccessFile("「" & t & "」の新しいリンク先の DB ファイルを選ぶ")
    If Len(src) > 0 Then RelinkCore t, src
End Sub

' リンク先のファイルを変える（ファイルを移したときなど。テストからも呼ぶ）
Public Function RelinkCore(ByVal t As String, ByVal src As String) As Boolean
    Dim cn As Object, remote As String, ws As Worksheet, v As Variant, ok As Boolean
    On Error GoTo EH
    If Denied(CanCreateTables(), "リンク先の変更") Then Exit Function
    If Not RequireDb() Then Exit Function
    If Not FileExists(src) Then Notify "DB ファイルが見つかりません。" & vbCrLf & src, vbExclamation: Exit Function
    BeginBusy
    Set cn = OpenConn()
    If Not IsLinkedTable(cn, t) Then
        CloseConn cn
        EndBusy
        Notify "「" & t & "」はリンクのテーブルではありません。", vbExclamation
        Exit Function
    End If
    remote = LinkRemoteName(cn, t)
    For Each v In SourceTableNames(src)
        If StrComp(v, remote, vbTextCompare) = 0 Then ok = True
    Next
    If Not ok Then
        CloseConn cn
        EndBusy
        Notify "その DB には「" & remote & "」というテーブルがありません。" & vbCrLf & src, vbExclamation
        Exit Function
    End If
    RelinkTable cn, t, src
    Set ws = GetSheet(TableSheetName(t))
    If Not ws Is Nothing Then If IsTableSheet(ws) Then RenderTableSheet cn, ws, t
    RefreshNavCore cn
    CloseConn cn
    EndBusy
    GetSheet(SH_NAV).Activate
    Notify "「" & t & "」のリンク先を変えました。" & vbCrLf & src
    RelinkCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "リンク先を変えられませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Public Function NameTaken(ByVal cn As Object, ByVal nm As String) As Boolean
    Dim v As Variant
    If TableExists(cn, nm) Then NameTaken = True: Exit Function
    For Each v In GetViewNames(cn)
        If StrComp(v, nm, vbTextCompare) = 0 Then NameTaken = True: Exit Function
    Next
End Function

Public Sub Excess_NavRenameTable()
    Dim t As String, nm As String
    t = NavSelected("table")
    If Len(t) = 0 Then Exit Sub
    If Denied(CanCreateTables(), "テーブルの名前の変更") Then Exit Sub
    nm = AskName("「" & t & "」の新しい名前を入れてください。", t)
    If Len(nm) > 0 And nm <> t Then RenameTableCore t, nm
End Sub

Public Function RenameTableCore(ByVal t As String, ByVal nm As String) As Boolean
    Dim cn As Object, cat As Object, p As String, ws As Worksheet
    On Error GoTo EH
    If Denied(CanCreateTables(), "テーブルの名前の変更") Then Exit Function
    If Not RequireDb() Then Exit Function
    p = NameProblem(nm)
    If Len(p) > 0 Then Notify "テーブル名: " & p, vbExclamation: Exit Function
    BeginBusy
    Set cn = OpenConn()
    If StrComp(t, nm, vbTextCompare) <> 0 And NameTaken(cn, nm) Then
        CloseConn cn
        EndBusy
        Notify "「" & nm & "」という名前のテーブルかクエリが DB にもうあります。", vbExclamation
        Exit Function
    End If
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    cat.Tables(t).Name = nm
    Set cat = Nothing
    RenameSoftRefTable cn, t, nm
    WriteLog "テーブル名変更", t & " → " & nm
    ' シートもつけ替える
    Application.DisplayAlerts = False
    Set ws = GetSheet(TableSheetName(t))
    If Not ws Is Nothing Then
        If IsTableSheet(ws) Then
            If GetSheet(TableSheetName(nm)) Is Nothing Or StrComp(TableSheetName(t), TableSheetName(nm), vbTextCompare) = 0 Then ws.Name = TableSheetName(nm)
            RenderTableSheet cn, ws, nm
        End If
    End If
    Set ws = GetSheet(LayoutSheetName(t))
    If Not ws Is Nothing Then
        If IsLayoutSheet(ws) Then
            If GetSheet(LayoutSheetName(nm)) Is Nothing Or StrComp(LayoutSheetName(t), LayoutSheetName(nm), vbTextCompare) = 0 Then ws.Name = LayoutSheetName(nm)
            ws.Range("B1").Value = nm
            ws.Range("H1").Value = nm
        End If
    End If
    Application.DisplayAlerts = True
    RefreshNavCore cn
    CloseConn cn
    EndBusy
    GetSheet(SH_NAV).Activate
    Notify "テーブル「" & t & "」の名前を「" & nm & "」に変えました。" & vbCrLf & _
           "（クエリのデザインに書いた「" & t & ".列」は、書き直してください）"
    RenameTableCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Application.DisplayAlerts = True
    EndBusy
    Set cat = Nothing
    CloseConn cn
    Notify "名前を変えられませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Public Sub Excess_NavDropTable()
    Dim t As String
    If Denied(CanDropTables(), "テーブルの削除") Then Exit Sub
    t = NavSelected("table")
    If Len(t) > 0 Then DropTableCore t
End Sub

Public Function DropTableCore(ByVal t As String) As Boolean
    Dim cn As Object, one As New Collection, dropped As Collection, ws As Worksheet, msg As String, src As String
    On Error GoTo EH
    If Denied(CanDropTables(), "テーブルの削除") Then Exit Function
    If Not RequireDb() Then Exit Function
    Set cn = OpenConn()
    If TableExists(cn, t) Then src = LinkSource(cn, t)
    CloseConn cn
    If Len(src) > 0 Then
        If Ask("リンク「" & t & "」を外します。" & vbCrLf & "リンク先のテーブルとデータはそのまま残ります。" & vbCrLf & src & vbCrLf & vbCrLf & _
               "（このテーブルのシートと画面レイアウトのシート、このテーブルへの参照も消します）" & vbCrLf & vbCrLf & "外しますか？", _
               vbYesNo Or vbDefaultButton2 Or vbQuestion, vbYes) <> vbYes Then Exit Function
    ElseIf Ask("テーブル「" & t & "」を DB から削除します。中のデータも消え、元に戻せません。" & vbCrLf & _
           "（このテーブルに関わるリレーションと、テーブル・画面レイアウトのシートも削除します）" & vbCrLf & vbCrLf & "本当に削除しますか？", _
           vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then
        Exit Function
    End If
    BeginBusy
    Set cn = OpenConn()
    one.Add t
    Set dropped = DropForeignKeysAround(cn, one)
    ExecSql cn, "DROP TABLE " & Q(t)
    DeleteSoftRefs cn, t
    Application.DisplayAlerts = False
    Set ws = GetSheet(TableSheetName(t))
    If Not ws Is Nothing Then If IsTableSheet(ws) Then ws.Delete
    Set ws = GetSheet(LayoutSheetName(t))
    If Not ws Is Nothing Then If IsLayoutSheet(ws) Then ws.Delete
    Application.DisplayAlerts = True
    RefreshNavCore cn
    CloseConn cn
    EndBusy
    GetSheet(SH_NAV).Activate
    If Len(src) > 0 Then
        msg = "リンク「" & t & "」を外しました（リンク先のテーブルはそのままです）。"
    Else
        msg = "テーブル「" & t & "」を削除しました。"
    End If
    If dropped.Count > 0 Then msg = msg & vbCrLf & "削除したリレーション: " & JoinCollection(dropped, "、")
    WriteLog IIf(Len(src) > 0, "リンク削除", "テーブル削除"), t
    Notify msg
    DropTableCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Application.DisplayAlerts = True
    EndBusy
    CloseConn cn
    Notify "テーブルを削除できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'--- クエリ -------------------------------------------------------------------
Public Sub Excess_NavOpenQuery()
    Dim qn As String
    qn = NavSelected("query")
    If Len(qn) > 0 Then OpenQueryNamed qn
End Sub

' クエリのシートを開く（結果がまだなければ実行する）
Public Function OpenQueryNamed(ByVal qn As String) As Boolean
    Dim ws As Worksheet
    Set ws = FindQuerySheet(qn)
    If Not ws Is Nothing Then UpgradeQuerySheet ws
    If ws Is Nothing Then
        OpenQueryNamed = RunQueryNamed(qn)
    ElseIf Len(CStr(ws.Cells(QR_HEAD_ROW, QR_COL0).Value)) = 0 And HasQueryColumns(ws) Then
        OpenQueryNamed = RunQueryNamed(qn)
        If Not OpenQueryNamed Then ws.Activate
    Else
        ws.Activate
        OpenQueryNamed = True
    End If
End Function

Public Sub Excess_NavAddQuery()
    Dim qn As String
    qn = AskName("新しいクエリの名前を入れてください。")
    If Len(qn) > 0 Then AddQueryCore qn
End Sub

Public Function AddQueryCore(ByVal qn As String) As Boolean
    Dim p As String, ws As Worksheet, cn As Object
    On Error GoTo EH
    p = NameProblem(qn)
    If Len(p) > 0 Then Notify "クエリ名: " & p, vbExclamation: Exit Function
    If Not FindQuerySheet(qn) Is Nothing Or Not GetSheet(QuerySheetName(qn)) Is Nothing Then
        Notify "「" & qn & "」という名前のクエリ（シート）がもうあります。", vbExclamation: Exit Function
    End If
    Set ws = CreateQuerySheet(qn, Nothing)
    ws.Activate
    ws.Cells(QL_TOP + 2, 2).Select
    ws.Range("A3").Value = "［列］の表の「列」に テーブル.列 を並べて［実行］を押してください（プルダウンに候補が出ます）。"
    If FileExists(GetDbPath()) Then
        Set cn = OpenConn()
        RefreshNavCore cn
        CloseConn cn
    End If
    g_LastMessage = "クエリ「" & qn & "」を作りました"
    AddQueryCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    CloseConn cn
    Notify "クエリを作れませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Public Sub Excess_NavRenameQuery()
    Dim qn As String, nm As String
    qn = NavSelected("query")
    If Len(qn) = 0 Then Exit Sub
    nm = AskName("「" & qn & "」の新しい名前を入れてください。", qn)
    If Len(nm) > 0 And nm <> qn Then RenameQueryCore qn, nm
End Sub

Public Function RenameQueryCore(ByVal qn As String, ByVal nm As String) As Boolean
    Dim ws As Worksheet, p As String, cn As Object
    On Error GoTo EH
    p = NameProblem(nm)
    If Len(p) > 0 Then Notify "クエリ名: " & p, vbExclamation: Exit Function
    Set ws = FindQuerySheet(qn)
    If ws Is Nothing Then Notify "クエリ「" & qn & "」はブックにありません（DB だけのクエリの名前は変えられません）。", vbExclamation: Exit Function
    If StrComp(QuerySheetName(qn), QuerySheetName(nm), vbTextCompare) <> 0 And Not GetSheet(QuerySheetName(nm)) Is Nothing Then
        Notify "「" & QuerySheetName(nm) & "」というシートがもうあります。", vbExclamation: Exit Function
    End If
    ws.Name = QuerySheetName(nm)
    ws.Range("B1").Value = "'" & nm
    RenameQueryInfo "Q", qn, nm             ' しまってある SQL と列の元も
    RenameResultSheet qn, nm                ' 結果の別シート（R_）も
    If FileExists(GetDbPath()) Then
        Set cn = OpenConn()
        RefreshNavCore cn
        CloseConn cn
    End If
    g_LastMessage = "クエリの名前を「" & nm & "」に変えました"
    RenameQueryCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    CloseConn cn
    Notify "名前を変えられませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Public Sub Excess_NavDeleteQuery()
    Dim qn As String
    qn = NavSelected("query")
    If Len(qn) > 0 Then DeleteQueryCore qn
End Sub

Public Function DeleteQueryCore(ByVal qn As String) As Boolean
    Dim ws As Worksheet, cn As Object, cat As Object, inDb As Boolean, v As Variant, msg As String
    On Error GoTo EH
    Set ws = FindQuerySheet(qn)
    If FileExists(GetDbPath()) Then
        Set cn = OpenConn()
        For Each v In GetViewNames(cn)
            If StrComp(v, qn, vbTextCompare) = 0 Then inDb = True
        Next
    End If
    If Not ws Is Nothing Then
        If Ask("クエリ「" & qn & "」のシートを削除します。よろしいですか？", vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then CloseConn cn: Exit Function
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
        DeleteQueryInfo "Q", qn
        msg = "クエリ「" & qn & "」を削除しました。"
    End If
    If inDb And CanDropTables() Then
        If Ask("DB に保存したクエリ「" & qn & "」も削除しますか？", vbYesNo Or vbDefaultButton2, IIf(ws Is Nothing, vbYes, vbNo)) = vbYes Then
            Set cat = CreateObject("ADOX.Catalog")
            Set cat.ActiveConnection = cn
            cat.Views.Delete qn
            Set cat = Nothing
            DeleteQueryDesign cn, qn
            WriteLog "クエリ削除", qn & "（DB）"
            msg = "クエリ「" & qn & "」を" & IIf(Len(msg) > 0, "シートと DB から", " DB から") & "削除しました。"
        End If
    ElseIf inDb And ws Is Nothing Then
        msg = "DB のクエリは、この " & EditionName() & " では削除できません。"
    End If
    If Len(msg) > 0 And FindQuerySheet(qn) Is Nothing Then DeleteResultSheet qn   ' 結果の別シート（R_）も消す
    If Not cn Is Nothing Then RefreshNavCore cn
    CloseConn cn
    If Len(msg) > 0 Then Notify msg
    DeleteQueryCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Application.DisplayAlerts = True
    Set cat = Nothing
    CloseConn cn
    Notify "クエリを削除できませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'--- ログ ---------------------------------------------------------------------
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
    Dim ws As Worksheet, keep As Object, nm As Variant, prev As Worksheet
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    SetFullEdition
    Set keep = NewDict()
    For Each nm In Array(SH_DB, SH_NAV, SH_SQL, SH_LOG, SH_TOOL, SH_LIST)
        keep(nm) = True
        EnsureSheet CStr(nm)
    Next
    For Each ws In ThisWorkbook.Worksheets
        If Not keep.Exists(ws.Name) Then ws.Delete
    Next
    Set prev = Nothing
    For Each nm In Array(SH_DB, SH_NAV, SH_SQL, SH_LOG, SH_TOOL, SH_LIST)
        If prev Is Nothing Then
            GetSheet(CStr(nm)).Move Before:=ThisWorkbook.Worksheets(1)
        Else
            GetSheet(CStr(nm)).Move After:=prev
        End If
        Set prev = GetSheet(CStr(nm))
    Next
    GetSheet(SH_LIST).Cells.Clear
    UpdateColumnList New Collection
    GetSheet(SH_LIST).Visible = xlSheetVeryHidden

    BuildLogSheet GetSheet(SH_LOG)
    BuildDbSheet GetSheet(SH_DB)
    BuildNavSheet GetSheet(SH_NAV)
    BuildSqlSheet GetSheet(SH_SQL)
    BuildToolSheet GetSheet(SH_TOOL)

    GetSheet(SH_DB).Activate
    GetSheet(SH_DB).Range("C4").Select
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
End Sub

' 版を変えたあとにシートを組み直す（Excess_ApplyEdition から呼ぶ）
Public Sub RebuildForEdition(ByVal dbPath As String)
    Dim ws As Worksheet
    BuildDbSheet GetSheet(SH_DB)
    SetDbPath dbPath
    BuildNavSheet GetSheet(SH_NAV)
    BuildSqlSheet GetSheet(SH_SQL)
    Set ws = GetSheet(SH_TOOL)
    If Not ws Is Nothing And Not CanManageDb() Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
End Sub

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

Private Sub BuildDbSheet(ByVal ws As Worksheet)
    Dim steps As Variant, i As Long, ed As Long, x As Single, subTitle As String
    ed = Edition()
    PrepareSheet ws
    ws.Tab.Color = CLR_HEADER
    ws.Columns(1).ColumnWidth = 2
    ws.Columns(2).ColumnWidth = 14
    ws.Range(ws.Columns(3), ws.Columns(10)).ColumnWidth = 12
    Select Case ed
        Case ED_FULL: subTitle = "Excel から Access データベース（.accdb）を作って育てるツール"
        Case ED_DB: subTitle = "既存の Access データベース（.accdb）のテーブルとデータを扱うツール（DB の作成はできません）"
        Case Else: subTitle = "Access データベースの既存テーブルにデータを入れる・見るためのツール"
    End Select
    Title ws, "Excess  " & EditionName(ed), subTitle

    ws.Range("B4").Value = "DB ファイル"
    ws.Range("B4").Font.Bold = True
    With ws.Range("C4:J4")
        .Merge
        .Interior.Color = CLR_INPUT
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(200, 200, 200)
        .ShrinkToFit = True
    End With
    SetName NM_DBPATH, "='" & SH_DB & "'!$C$4"
    ws.Range("C3").Value = "フルパスか、このブックからの相対パス"
    ws.Range("C3").Font.Size = 8
    ws.Range("C3").Font.Color = RGB(128, 128, 128)

    ws.Rows(6).RowHeight = 32
    x = PlaceButton(ws, "既存DBを開く", "Excess_OpenDatabase", ws.Range("C6"), 120, 0)
    If ed = ED_FULL Then x = PlaceButton(ws, "新規DBを作成", "Excess_NewDatabase", ws.Range("C6"), 120, x)
    x = PlaceButton(ws, "一覧へ", "Excess_GoList", ws.Range("C6"), 80, x + 20, CLR_BUTTON_SUB)

    ws.Range("B9").Value = "使い方"
    ws.Range("B9").Font.Bold = True
    ws.Range("B9").Font.Size = 12
    Select Case ed
        Case ED_FULL
            steps = Array( _
                "1. ［既存DBを開く］か［新規DBを作成］で DB を決めると、「一覧」シートに移ります", _
                "2. 「一覧」でテーブルを追加・削除します。名前をダブルクリックすると、そのテーブルのシート（T_）が開きます", _
                "3. テーブルのシートは、上が列の定義、下がデータです", _
                "     ・定義を書き換えて［定義を反映］（右の空いた列に書けば列が増えます）", _
                "     ・データを書き換えて［データを保存］（下の空いた行に書けば追加、A 列で「削除」を選べば削除）", _
                "4. 「一覧」の［クエリを追加］で、テーブル.列 を並べたクエリを作れます（リレーションをたどって自動で結合）", _
                "5. ［画面を開く］で 1 件ずつのフォーム。配置は「L_」シートの図形を動かして変えられます", _
                "", _
                "まず試すなら下の［案件管理サンプルDBを作る］。実行した内容は「ログ」シートに残ります。")
        Case ED_DB
            steps = Array( _
                "1. ［既存DBを開く］で使う DB を選ぶと、「一覧」シートに移ります（この版では DB は作れません）", _
                "2. 「一覧」でテーブルを追加・削除します。名前をダブルクリックすると、そのテーブルのシート（T_）が開きます", _
                "3. テーブルのシートは、上が列の定義、下がデータです", _
                "     ・定義を書き換えて［定義を反映］、データを書き換えて［データを保存］", _
                "4. 「一覧」の［クエリを追加］で、テーブル.列 を並べたクエリを作れます", _
                "5. ［画面を開く］で 1 件ずつのフォーム。配置は「L_」シートの図形で変えられます", _
                "", _
                "実行した SQL や結果は「ログ」シートに残ります。")
        Case Else
            steps = Array( _
                "1. ［一覧へ］で使えるテーブルとクエリを見る（DB が違うときは［既存DBを開く］で選び直す）", _
                "2. テーブルの名前をダブルクリックすると、データを見る・直す・足すシート（T_）が開きます", _
                "     ・書き換えて［データを保存］。下の空いた行に書けば追加、A 列で「削除」を選べば削除", _
                "3. ［画面を開く］で 1 件ずつのフォーム。クエリの結果の行をダブルクリックしても開きます", _
                "4. 「SQL」シートでは SELECT だけ実行できます", _
                "", _
                "この版の設定:  テーブル作成・列の変更 " & IIf(CanCreateTables(), OPT_ON, OPT_OFF) & _
                    "  ／  テーブル・列の削除 " & IIf(CanDropTables(), OPT_ON, OPT_OFF))
    End Select
    For i = 0 To UBound(steps)
        ws.Cells(10 + i, 2).Value = steps(i)
        ws.Cells(10 + i, 2).Font.Color = RGB(64, 64, 64)
    Next

    If ed = ED_FULL Then
        ws.Rows(21).RowHeight = 30
        AddButton ws, "案件管理サンプルDBを作る", "Excess_BuildSample", ws.Range("B21"), 170, 0, RGB(237, 125, 49)
        ws.Range("E21").Value = "顧客・担当者・案件・対応履歴のテーブルとデータ、クエリ、画面を一度に作ります"
        ws.Range("E21").Font.Size = 9
        ws.Range("E21").Font.Color = RGB(110, 110, 110)
        ws.Range("E21").VerticalAlignment = xlCenter
    End If
End Sub

Private Sub BuildNavSheet(ByVal ws As Worksheet)
    Dim x As Single, canC As Boolean, canD As Boolean
    canC = CanCreateTables()
    canD = CanDropTables()
    PrepareSheet ws
    ws.Tab.Color = RGB(112, 173, 71)
    ws.Columns(1).ColumnWidth = 2
    ws.Columns(NV_TABLE).ColumnWidth = 26
    ws.Columns(NV_ROWS).ColumnWidth = 9
    ws.Columns(NV_COLS).ColumnWidth = 7
    ws.Columns(NV_FORM).ColumnWidth = 7
    ws.Columns(NV_LINK).ColumnWidth = 22
    ws.Columns(NV_LINK + 1).ColumnWidth = 3
    ws.Columns(NV_QUERY).ColumnWidth = 26
    ws.Columns(NV_QWHERE).ColumnWidth = 11
    ws.Columns(NV_QLAST).ColumnWidth = 26
    Title ws, "一覧", "DB:（まだ開いていません）"

    ws.Rows(3).RowHeight = 28
    x = PlaceButton(ws, "更新", "Excess_RefreshNav", ws.Range("B3"), 60, 0, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "DBを切り替える", "Excess_GoDb", ws.Range("B3"), 100, x, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "SQL", "Excess_GoSql", ws.Range("B3"), 60, x, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "ログ", "Excess_GoLog", ws.Range("B3"), 60, x, CLR_BUTTON_SUB)
    If Edition() <> ED_USER Then x = PlaceButton(ws, "Accessで開く", "Excess_OpenInAccess", ws.Range("B3"), 90, x, CLR_BUTTON_SUB)

    ws.Range("B5").Value = "テーブル"
    ws.Cells(5, NV_QUERY).Value = "クエリ"
    ws.Range(ws.Range("B5"), ws.Cells(5, NV_QUERY)).Font.Bold = True
    ws.Range(ws.Range("B5"), ws.Cells(5, NV_QUERY)).Font.Size = 12
    ws.Range("C5").Value = "名前をダブルクリックしても開きます"
    ws.Range("C5").Font.Bold = False
    ws.Range("C5").Font.Size = 8
    ws.Range("C5").Font.Color = RGB(128, 128, 128)
    ws.Range("C5").VerticalAlignment = xlBottom
    ws.Rows(6).RowHeight = 26
    ws.Rows(7).RowHeight = 26
    x = PlaceButton(ws, "開く", "Excess_NavOpenTable", ws.Range("B6"), 56, 0)
    x = PlaceButton(ws, "画面を開く", "Excess_NavOpenForm", ws.Range("B6"), 80, x, CLR_BUTTON_FORM)
    x = PlaceButton(ws, "画面レイアウト", "Excess_NavLayout", ws.Range("B6"), 96, x, CLR_BUTTON_FORM)
    x = 0
    If canC Then
        x = PlaceButton(ws, "テーブルを追加", "Excess_NavAddTable", ws.Range("B7"), 96, x, RGB(237, 125, 49))
        x = PlaceButton(ws, "名前を変更", "Excess_NavRenameTable", ws.Range("B7"), 76, x, CLR_BUTTON_SUB)
    End If
    If canD Then x = PlaceButton(ws, "削除", "Excess_NavDropTable", ws.Range("B7"), 56, x, CLR_BUTTON_DANGER)
    ws.Rows(8).RowHeight = 26
    x = 0
    If canC Then
        x = PlaceButton(ws, "リンクを追加", "Excess_NavAddLink", ws.Range("B8"), 90, x, RGB(91, 155, 213))
        x = PlaceButton(ws, "リンク先を変更", "Excess_NavRelink", ws.Range("B8"), 100, x, CLR_BUTTON_SUB)
    End If
    x = PlaceButton(ws, "CSVを取り込む", "Excess_NavImportCsv", ws.Range("B8"), 100, x + 10, RGB(112, 173, 71))

    x = PlaceButton(ws, "開く", "Excess_NavOpenQuery", ws.Cells(6, NV_QUERY), 56, 0)
    x = 0
    x = PlaceButton(ws, "クエリを追加", "Excess_NavAddQuery", ws.Cells(7, NV_QUERY), 90, x, RGB(237, 125, 49))
    x = PlaceButton(ws, "名前を変更", "Excess_NavRenameQuery", ws.Cells(7, NV_QUERY), 76, x, CLR_BUTTON_SUB)
    x = PlaceButton(ws, "削除", "Excess_NavDeleteQuery", ws.Cells(7, NV_QUERY), 56, x, CLR_BUTTON_DANGER)

    ws.Cells(NAV_HEAD, NV_TABLE).Value = "テーブル名"
    ws.Cells(NAV_HEAD, NV_ROWS).Value = "件数"
    ws.Cells(NAV_HEAD, NV_COLS).Value = "列数"
    ws.Cells(NAV_HEAD, NV_FORM).Value = "画面"
    ws.Cells(NAV_HEAD, NV_LINK).Value = "リンク先"
    ws.Cells(NAV_HEAD, NV_QUERY).Value = "クエリ名"
    ws.Cells(NAV_HEAD, NV_QWHERE).Value = "保存先"
    ws.Cells(NAV_HEAD, NV_QLAST).Value = "前の結果"
    With ws.Range(ws.Cells(NAV_HEAD, NV_TABLE), ws.Cells(NAV_HEAD, NV_LINK))
        .Interior.Color = CLR_HEADER
        .Font.Color = CLR_HEADER_FONT
        .Font.Bold = True
    End With
    With ws.Range(ws.Cells(NAV_HEAD, NV_QUERY), ws.Cells(NAV_HEAD, NV_QLAST))
        .Interior.Color = RGB(91, 155, 213)
        .Font.Color = CLR_HEADER_FONT
        .Font.Bold = True
    End With
    ws.Range(ws.Cells(NAV_FIRST, NV_ROWS), ws.Cells(ws.Rows.Count, NV_COLS)).HorizontalAlignment = xlRight
    ws.Range(ws.Cells(NAV_FIRST, NV_FORM), ws.Cells(ws.Rows.Count, NV_FORM)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(NAV_FIRST, NV_QWHERE), ws.Cells(ws.Rows.Count, NV_QWHERE)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(NAV_FIRST, NV_QLAST), ws.Cells(ws.Rows.Count, NV_QLAST)).Font.Color = RGB(110, 110, 110)
    ws.Range(ws.Cells(NAV_FIRST, NV_QLAST), ws.Cells(ws.Rows.Count, NV_QLAST)).Font.Size = 9
    ws.Range(ws.Cells(NAV_FIRST, NV_LINK), ws.Cells(ws.Rows.Count, NV_LINK)).Font.Color = RGB(46, 117, 182)
    ws.Range(ws.Cells(NAV_FIRST, NV_LINK), ws.Cells(ws.Rows.Count, NV_LINK)).Font.Size = 9
    ws.Range("B" & NAV_FIRST).Select
End Sub

' ツール1 だけ：ツール2・3 を作るシート
Private Sub BuildToolSheet(ByVal ws As Worksheet)
    Dim r As Long
    PrepareSheet ws
    ws.Tab.Color = RGB(128, 128, 128)
    ws.Columns(1).ColumnWidth = 2
    ws.Columns(2).ColumnWidth = 30
    ws.Columns(3).ColumnWidth = 10
    Title ws, "ツール2・ツール3 を作る", "このブックをコピーして、機能を絞った版を作ります（今の DB ファイルを引き継ぎます）。"
    ws.Range("B4").Value = "ツール2（既存DB版）: DB を作れない版。テーブルの追加・変更・削除、データ、SQL は使える"
    ws.Range("B5").Value = "ツール3（配布版）: 既存テーブルのデータを見る・直す・足すのと SELECT だけの版。下の設定で、テーブルの追加・変更・削除を使えるようにもできる"
    ws.Range("B4:B5").Font.Color = RGB(64, 64, 64)
    ws.Range("B7").Value = "ツール3 のテーブル作成・列の変更"
    ws.Range("B8").Value = "ツール3 のテーブル・列の削除"
    ws.Range("B7:B8").HorizontalAlignment = xlRight
    For r = 7 To 8
        With ws.Cells(r, 3)
            .Value = OPT_OFF
            .Interior.Color = CLR_INPUT
            .Borders.LineStyle = xlContinuous
            .Borders.Color = RGB(200, 200, 200)
            .HorizontalAlignment = xlCenter
            .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=OPT_ON & "," & OPT_OFF
        End With
    Next
    SetName NM_OPT_CREATE, "='" & SH_TOOL & "'!$C$7"
    SetName NM_OPT_DROP, "='" & SH_TOOL & "'!$C$8"
    ws.Range("B9").Value = "テーブルのシート（T_）とログ、クエリの結果は、コピーには入れません。"
    ws.Range("B9").Font.Size = 8
    ws.Range("B9").Font.Color = RGB(128, 128, 128)
    ws.Rows(11).RowHeight = 30
    AddButton ws, "ツール2を作成", "Excess_MakeTool2", ws.Range("B11"), 110, 0
    AddButton ws, "ツール3を作成", "Excess_MakeTool3", ws.Range("B11"), 110, 116
    AddButton ws, "一覧へ", "Excess_GoList", ws.Range("B11"), 64, 250, CLR_BUTTON_SUB
End Sub

Private Sub BuildSqlSheet(ByVal ws As Worksheet)
    PrepareSheet ws
    ActiveWindow.DisplayGridlines = True
    ws.Tab.Color = RGB(165, 105, 189)
    If CanRunAnySql() Then
        Title ws, "SQL", "B4 に SQL を 1 文書いて［実行］。SELECT は下に結果が出ます。INSERT / UPDATE / DELETE / CREATE なども実行できます。" & _
                         "［DBに保存］で SELECT 文を DB のクエリとして残せます。32,000 字を超える SQL は右の枠（L4・V4）に分けて入れます。"
    Else
        Title ws, "SQL", "B4 に SELECT 文を 1 つ書いて［実行］。下に結果が出ます（この版では SELECT だけ実行できます）。32,000 字を超える SQL は右の枠（L4・V4）に分けて入れます。"
    End If
    ws.Columns(1).ColumnWidth = 14
    ws.Rows(3).RowHeight = 28
    AddButton ws, "実行", "Excess_RunSql", ws.Range("B3"), 90, 0
    AddButton ws, "結果をクリア", "Excess_ClearSql", ws.Range("B3"), 90, 96, CLR_BUTTON_SUB
    If CanCreateTables() Then
        AddButton ws, "DBに保存", "Excess_SaveSqlToDb", ws.Range("B3"), 80, 192, CLR_BUTTON_SUB
        AddButton ws, "一覧へ", "Excess_GoList", ws.Range("B3"), 64, 288, CLR_BUTTON_SUB
    Else
        AddButton ws, "一覧へ", "Excess_GoList", ws.Range("B3"), 64, 192, CLR_BUTTON_SUB
    End If
    ws.Range("A4").Value = "SQL"
    ws.Range("A4").Font.Bold = True
    FormatSqlBox ws, 0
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
    AddButton ws, "ログをクリア", "Excess_ClearLog", ws.Range("C1"), 90, 60, CLR_BUTTON_SUB
    AddButton ws, "一覧へ", "Excess_GoList", ws.Range("C1"), 64, 156, CLR_BUTTON_SUB
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
End Sub
