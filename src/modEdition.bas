Attribute VB_Name = "modEdition"
'==============================================================================
' Excess - 版（ツール1 / 2 / 3）と、使える機能の判定・ツール2/3 の書き出し
'
'   ツール1（開発版）  : すべての機能。DB の作成・削除、ツール2/3 の書き出し
'   ツール2（既存DB版）: DB の作成・削除なし。既存 DB のテーブル作成・削除・データ・SQL
'   ツール3（配布版）  : 既存テーブルのデータを見る・直す・足すのと SELECT だけ。
'                        テーブル作成・列の変更と、テーブル・列の削除は、書き出すときの設定で有効にできる
'
'   版と設定はブックの非表示の名前に入れる。名前がない／読めないときは
'   いちばん制限の強い「配布版・作成も削除も無効」として扱う。
'==============================================================================
Option Explicit

Public Const ED_FULL As Long = 1
Public Const ED_DB As Long = 2
Public Const ED_USER As Long = 3

Public Const NM_EDITION As String = "Excess_Edition"
Public Const NM_ALLOW_CREATE As String = "Excess_AllowCreate"
Public Const NM_ALLOW_DROP As String = "Excess_AllowDrop"

' ツール1 のメニューで選ぶ、ツール3 の設定セル
Public Const NM_OPT_CREATE As String = "Excess_OptAllowCreate"
Public Const NM_OPT_DROP As String = "Excess_OptAllowDrop"
Public Const OPT_ON As String = "有効"
Public Const OPT_OFF As String = "無効"

'------------------------------------------------------------------------------
' 版と設定
'------------------------------------------------------------------------------
Private Function HiddenValue(ByVal nm As String) As String
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names(nm).RefersTo
    On Error GoTo 0
    If Left$(s, 1) = "=" Then s = Mid$(s, 2)
    HiddenValue = UCase$(Replace(s, """", ""))
End Function

Private Sub SetHiddenValue(ByVal nm As String, ByVal v As String)
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="=" & v, Visible:=False
End Sub

Public Function Edition() As Long
    Select Case HiddenValue(NM_EDITION)
        Case "1": Edition = ED_FULL
        Case "2": Edition = ED_DB
        Case Else: Edition = ED_USER
    End Select
End Function

Public Function EditionName(Optional ByVal ed As Long = 0) As String
    If ed = 0 Then ed = Edition()
    Select Case ed
        Case ED_FULL: EditionName = "ツール1（開発版）"
        Case ED_DB: EditionName = "ツール2（既存DB版）"
        Case Else: EditionName = "ツール3（配布版）"
    End Select
End Function

' ビルド直後のブックを「ツール1」にする
Public Sub SetFullEdition()
    SetHiddenValue NM_EDITION, "1"
    SetHiddenValue NM_ALLOW_CREATE, "TRUE"
    SetHiddenValue NM_ALLOW_DROP, "TRUE"
End Sub

Public Function CanManageDb() As Boolean
    CanManageDb = (Edition() = ED_FULL)
End Function

Public Function CanCreateTables() As Boolean
    If Edition() = ED_USER Then
        CanCreateTables = (HiddenValue(NM_ALLOW_CREATE) = "TRUE")
    Else
        CanCreateTables = True
    End If
End Function

Public Function CanDropTables() As Boolean
    If Edition() = ED_USER Then
        CanDropTables = (HiddenValue(NM_ALLOW_DROP) = "TRUE")
    Else
        CanDropTables = True
    End If
End Function

' SELECT 以外の SQL を実行できるか
Public Function CanRunAnySql() As Boolean
    CanRunAnySql = (Edition() <> ED_USER)
End Function

' 使えない機能なら知らせて True を返す
Public Function Denied(ByVal allowed As Boolean, ByVal feature As String) As Boolean
    If allowed Then Exit Function
    Notify "この " & EditionName() & " では「" & feature & "」は使えません。", vbExclamation
    Denied = True
End Function

' SELECT だけの SQL か（SELECT ... INTO でテーブルを作るものは除く）
Public Function IsReadOnlySql(ByVal sql As String) As Boolean
    Dim s As String, i As Long, inLit As Boolean, ch As String, head As String, kw As Variant
    ' 文字列リテラルを消してから調べる
    For i = 1 To Len(sql)
        ch = Mid$(sql, i, 1)
        If ch = "'" Then
            inLit = Not inLit
            s = s & " "
        ElseIf inLit Then
            s = s & " "
        Else
            s = s & ch
        End If
    Next
    s = " " & UCase$(Replace(Replace(Replace(s, vbCr, " "), vbLf, " "), vbTab, " ")) & " "
    head = LTrim$(s)
    Do While Left$(head, 1) = "("
        head = LTrim$(Mid$(head, 2))
    Loop
    If Not (Left$(head, 6) = "SELECT" Or Left$(head, 9) = "TRANSFORM") Then Exit Function
    For Each kw In Array(" INTO ", " INTO[", "]INTO ", ")INTO ")
        If InStr(s, kw) > 0 Then Exit Function
    Next
    If InStr(s, ";") > 0 Then Exit Function
    IsReadOnlySql = True
End Function

'==============================================================================
' ツール2 / ツール3 を書き出す（ツール1 のメニューのボタン）
'==============================================================================
Public Sub Excess_MakeTool2()
    MakeToolUI ED_DB
End Sub

Public Sub Excess_MakeTool3()
    MakeToolUI ED_USER
End Sub

Private Sub MakeToolUI(ByVal ed As Long)
    Dim p As Variant, defName As String
    On Error GoTo EH
    If Denied(CanManageDb(), "ツール2・3 の作成") Then Exit Sub
    If ed = ED_DB Then defName = "Excess_既存DB版.xlsm" Else defName = "Excess_配布版.xlsm"
    p = Application.GetSaveAsFilename(InitialFileName:=ThisWorkbook.Path & "\" & defName, _
                                      FileFilter:="Excel マクロ有効ブック (*.xlsm),*.xlsm", _
                                      Title:=EditionName(ed) & " の保存先")
    If VarType(p) = vbBoolean Then Exit Sub
    MakeToolAt CStr(p), ed, OptionOn(NM_OPT_CREATE), OptionOn(NM_OPT_DROP)
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Private Function OptionOn(ByVal nm As String) As Boolean
    On Error Resume Next
    OptionOn = (Trim$(CStr(ThisWorkbook.Names(nm).RefersToRange.Value)) = OPT_ON)
End Function

' 今のブックをコピーして、指定の版にする（テストからも呼ぶ）
'   allowCreate / allowDrop はツール3 のときだけ効く
Public Function MakeToolAt(ByVal p As String, ByVal ed As Long, _
                           Optional ByVal allowCreate As Boolean = False, _
                           Optional ByVal allowDrop As Boolean = False) As Boolean
    Dim wb As Workbook, nm As String, dbForCopy As String, msg As String

    If Denied(CanManageDb(), "ツール2・3 の作成") Then Exit Function
    If ed <> ED_DB And ed <> ED_USER Then Err.Raise vbObjectError + 1101, "Excess", "版の指定が正しくありません: " & ed
    If LCase$(Right$(p, 5)) <> ".xlsm" Then p = p & ".xlsm"
    If StrComp(p, ThisWorkbook.FullName, vbTextCompare) = 0 Then
        Notify "このブック自身には上書きできません。別の名前にしてください。", vbExclamation
        Exit Function
    End If
    nm = Mid$(p, InStrRev(p, "\") + 1)
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, nm, vbTextCompare) = 0 Then
            Notify "同じ名前のブック「" & nm & "」が開いています。閉じてからもう一度押してください。", vbExclamation
            Exit Function
        End If
    Next
    If FileExists(p) Then
        If Ask("同じ名前のファイルがあります。上書きしますか？" & vbCrLf & p, _
               vbYesNo Or vbDefaultButton2 Or vbExclamation, vbYes) <> vbYes Then Exit Function
        Kill p
    End If

    dbForCopy = PathFrom(GetDbPath(), Left$(p, InStrRev(p, "\") - 1))

    BeginBusy
    ThisWorkbook.SaveCopyAs p
    Set wb = Workbooks.Open(Filename:=p, UpdateLinks:=0, AddToMru:=False)
    Application.Run "'" & Replace(wb.Name, "'", "''") & "'!Excess_ApplyEdition", ed, allowCreate, allowDrop, dbForCopy
    wb.Close SaveChanges:=True
    ThisWorkbook.Activate
    EndBusy

    msg = EditionName(ed) & " を作りました。" & vbCrLf & p
    If ed = ED_USER Then
        msg = msg & vbCrLf & vbCrLf & "テーブル作成: " & IIf(allowCreate, OPT_ON, OPT_OFF) & _
                    vbCrLf & "テーブル削除: " & IIf(allowDrop, OPT_ON, OPT_OFF)
    End If
    If Len(dbForCopy) > 0 Then msg = msg & vbCrLf & "DB ファイル: " & dbForCopy
    WriteLog "ツール作成", Replace(msg, vbCrLf, " / ")
    Notify msg
    MakeToolAt = True
End Function

' DB の絶対パスを、新しいブックのフォルダから見たパスにする（その中なら相対、外なら絶対のまま）
Private Function PathFrom(ByVal dbAbs As String, ByVal baseDir As String) As String
    If Len(dbAbs) = 0 Then Exit Function
    If LCase$(Left$(dbAbs, Len(baseDir) + 1)) = LCase$(baseDir & "\") Then
        PathFrom = Mid$(dbAbs, Len(baseDir) + 2)
    Else
        PathFrom = dbAbs
    End If
End Function

'------------------------------------------------------------------------------
' コピーしたブックの中で呼ばれる：版を設定してシートを組み直す
'   上の版（制限の少ない版）には戻せない
'------------------------------------------------------------------------------
Public Sub Excess_ApplyEdition(ByVal ed As Long, ByVal allowCreate As Boolean, _
                               ByVal allowDrop As Boolean, ByVal dbPath As String)
    Dim ws As Worksheet, cn As Object, cur As Long, gone As Collection, x As Variant, i As Long
    cur = Edition()
    If ed < cur Or (cur = ED_USER And ed = ED_USER) Or ed < ED_DB Or ed > ED_USER Then
        Notify "この " & EditionName(cur) & " の版や設定は変えられません。", vbExclamation
        Exit Sub
    End If
    g_Silent = True
    Application.DisplayAlerts = False
    Application.ScreenUpdating = False

    SetHiddenValue NM_EDITION, CStr(ed)
    If ed = ED_USER Then
        SetHiddenValue NM_ALLOW_CREATE, IIf(allowCreate, "TRUE", "FALSE")
        SetHiddenValue NM_ALLOW_DROP, IIf(allowDrop, "TRUE", "FALSE")
    Else
        SetHiddenValue NM_ALLOW_CREATE, "TRUE"
        SetHiddenValue NM_ALLOW_DROP, "TRUE"
    End If
    On Error Resume Next
    ThisWorkbook.Names(NM_OPT_CREATE).Delete
    ThisWorkbook.Names(NM_OPT_DROP).Delete
    On Error GoTo 0

    ' テーブルのシート（DB のデータの写し）は消す。一覧から開けば作り直される
    Set gone = New Collection
    For Each ws In ThisWorkbook.Worksheets
        If IsTableSheet(ws) Then gone.Add ws
    Next
    For Each x In gone
        x.Delete
    Next
    Set ws = GetSheet(SH_LOOKUP)              ' 参照のプルダウンの候補（DB のデータの写し）も消す
    If Not ws Is Nothing Then
        ws.Visible = xlSheetVisible
        ws.Delete
    End If

    ' クエリの結果は消す（デザイン・条件・SQL は残す）。結果の別シート（R_）は消す
    Set gone = New Collection
    For Each ws In ThisWorkbook.Worksheets
        If IsResultSheet(ws) Then gone.Add ws
    Next
    For Each x In gone
        DeleteQueryInfo "R", CStr(x.Range("B1").Value)   ' しまってある SQL と列の元も
        x.Delete
    Next
    For Each ws In ThisWorkbook.Worksheets
        If IsQuerySheet(ws) Then
            UpgradeQuerySheet ws
            ClearQueryResult ws
            ws.Range("A3").Value = "［実行］で最新の結果を出します"
            If Not CanCreateTables() Then
                For i = ws.Shapes.Count To 1 Step -1
                    If InStr(ShapeAction(ws.Shapes(i)), "Excess_SaveQueryToDb") > 0 Or InStr(ShapeAction(ws.Shapes(i)), "Excess_QueryToTable") > 0 Then ws.Shapes(i).Delete
                Next
            End If
        End If
    Next

    ' ログを消す
    Set ws = GetSheet(SH_LOG)
    ws.Range(ws.Cells(2, 1), ws.Cells(ws.Rows.Count, 3)).ClearContents

    RebuildForEdition dbPath

    On Error Resume Next
    If FileExists(GetDbPath()) Then
        Set cn = OpenConn()
        RefreshNavCore cn
        CloseConn cn
    End If
    On Error GoTo 0

    GetSheet(SH_DB).Activate
    GetSheet(SH_DB).Range("C4").Select
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    g_Silent = False
End Sub
