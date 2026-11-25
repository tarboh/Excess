Attribute VB_Name = "modRecordForm"
'==============================================================================
' Excess - 画面（ユーザーフォーム）を開く・一覧のダブルクリックで開く
'==============================================================================
Option Explicit

' 開いているフォーム（子を開くと積み重なる）
Private m_Stack As Collection

'------------------------------------------------------------------------------
' テーブル t の画面を開く
'   key        : 表示するキー（値か「キー : 表示」の文字）。Empty なら新規
'   presets    : 新規のときに最初から入れておく値（列名 → 値）
'   openFirst  : key が Empty のとき、新規ではなく最初のデータを出す
'   g_Silent のときは表示せずに開いたままにする（自動テストで操作するため）
'------------------------------------------------------------------------------
Public Function OpenRecordForm(ByVal t As String, ByVal key As Variant, ByVal presets As Object, _
                               Optional ByVal openFirst As Boolean = False, _
                               Optional ByVal parentCtl As Object = Nothing) As Object
    Dim cn As Object, ws As Worksheet, ctl As clsRecordForm, errs As New Collection, k As Variant, emsg As String
    Dim prev As Object, fatal As String
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    BeginBusy
    Set cn = OpenConn()
    Set ws = GetSheet(LayoutSheetName(t))
    If ws Is Nothing Then
        Set prev = ActiveSheet
        Set ws = CreateLayoutSheet(cn, t, True)
        If Not prev Is Nothing Then prev.Activate
    End If
    Set ctl = New clsRecordForm
    If Not ctl.Build(cn, t, ws, errs, fatal) Then
        CloseConn cn
        EndBusy
        Notify "画面を組み立てられませんでした。" & vbCrLf & fatal, vbExclamation
        Exit Function
    End If
    If Not parentCtl Is Nothing Then Set ctl.Parent = parentCtl
    If VarType(key) = vbString Then
        k = ToKey(ctl.Meta, CStr(key), emsg)
        If Len(emsg) > 0 Then k = Empty
    Else
        k = key
    End If
    If IsEmpty(k) And openFirst Then k = NeighborKey(cn, ctl.Meta, Empty, True)
    CloseConn cn
    EndBusy

    If errs.Count > 0 Then
        Notify "画面レイアウトに使えない図形があります（その図形を除いて画面を開きます）。" & vbCrLf & vbCrLf & _
               JoinCollection(errs, vbCrLf, 10), vbExclamation
    End If
    If IsEmpty(k) Then
        ctl.NewRecord presets
    ElseIf Not ctl.LoadKey(k) Then
        ctl.NewRecord presets
    End If
    PushForm ctl
    Set OpenRecordForm = ctl
    If Not g_Silent Then
        ctl.ShowModal
        ctl.Dispose
    End If
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "画面を開けませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

Private Sub PushForm(ByVal ctl As Object)
    If m_Stack Is Nothing Then Set m_Stack = New Collection
    m_Stack.Add ctl
End Sub

Public Sub PopForm(ByVal ctl As Object)
    Dim i As Long
    If m_Stack Is Nothing Then Exit Sub
    For i = m_Stack.Count To 1 Step -1
        If m_Stack(i) Is ctl Then m_Stack.Remove i: Exit Sub
    Next
End Sub

'------------------------------------------------------------------------------
' 一覧（クエリの結果シート・入力シート）のダブルクリック
'   その行のデータの画面を開いたら True（ThisWorkbook のイベントから呼ぶ）
'   画面レイアウト（L_ シート）があるテーブルだけが対象
'------------------------------------------------------------------------------
Public Function Excess_OnDoubleClick(ByVal Sh As Object, ByVal Target As Range) As Boolean
    Dim ws As Worksheet, cn As Object, t As String, kt As String, c As Long, lastCol As Long
    Dim cands As New Collection, src As String, x As Variant, pk As String, pks As Collection, done As Object
    On Error GoTo EH
    If TypeName(Sh) <> "Worksheet" Then Exit Function
    If Target.Cells.Count <> 1 Then Exit Function
    Set ws = Sh

    If IsQuerySheet(ws) Then
        If Target.Row < QR_FIRST_ROW Then Exit Function
        lastCol = ws.Cells(QR_HEAD_ROW, ws.Columns.Count).End(xlToLeft).Column
        If Target.Column > lastCol Then Exit Function
        If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(Target.Row, 1), ws.Cells(Target.Row, lastCol))) = 0 Then Exit Function
        ' クリックした列のテーブルを優先し、なければ左の列から順に
        src = CStr(ws.Cells(QR_SRC_ROW, Target.Column).Value)
        If InStr(src, ".") > 0 Then cands.Add Left$(src, InStr(src, ".") - 1)
        For c = 1 To lastCol
            src = CStr(ws.Cells(QR_SRC_ROW, c).Value)
            If InStr(src, ".") > 0 Then cands.Add Left$(src, InStr(src, ".") - 1)
        Next
        Set done = NewDict()
        For Each x In cands
            If Not done.Exists(x) Then
                done(x) = True
                If Not GetSheet(LayoutSheetName(CStr(x))) Is Nothing Then
                    If cn Is Nothing Then
                        If Len(GetDbPath()) = 0 Or Not FileExists(GetDbPath()) Then Exit Function
                        Set cn = OpenConn()
                    End If
                    Set pks = GetPrimaryKeyCols(cn, CStr(x))
                    If pks.Count = 1 Then
                        For c = 1 To lastCol
                            If StrComp(CStr(ws.Cells(QR_SRC_ROW, c).Value), x & "." & pks(1), vbTextCompare) = 0 Then
                                kt = KeyText(ws.Cells(Target.Row, c).Value)
                                If Len(kt) > 0 Then t = CStr(x)
                                Exit For
                            End If
                        Next
                    End If
                    If Len(t) > 0 Then Exit For
                End If
            End If
        Next
    ElseIf IsDataSheet(ws) Then
        If Target.Row < DATA_FIRST_ROW Then Exit Function
        t = CStr(ws.Range("B1").Value)
        If GetSheet(LayoutSheetName(t)) Is Nothing Then Exit Function
        If Len(GetDbPath()) = 0 Or Not FileExists(GetDbPath()) Then Exit Function
        Set cn = OpenConn()
        Set pks = GetPrimaryKeyCols(cn, t)
        If pks.Count <> 1 Then t = ""
        ' 入力シートは編集もするので、主キーの列のダブルクリックだけ
        If Len(t) > 0 Then
            If StrComp(CStr(ws.Cells(DATA_HEAD_ROW, Target.Column).Value), pks(1), vbTextCompare) <> 0 Then t = ""
        End If
        If Len(t) > 0 Then kt = KeyText(Target.Value)
        If Len(kt) = 0 Then t = ""
    Else
        Exit Function
    End If
    CloseConn cn
    If Len(t) = 0 Then Exit Function
    OpenRecordForm t, kt, Nothing
    Excess_OnDoubleClick = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    CloseConn cn
    Notify "画面を開けませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'==============================================================================
' 自動テスト用（いちばん上に開いているフォームを操作する）
'==============================================================================
Private Function TopForm() As clsRecordForm
    If m_Stack Is Nothing Then Err.Raise vbObjectError + 4101, "Excess", "フォームが開いていません"
    If m_Stack.Count = 0 Then Err.Raise vbObjectError + 4101, "Excess", "フォームが開いていません"
    Set TopForm = m_Stack(m_Stack.Count)
End Function

Public Function FormTest_Depth() As Long
    On Error GoTo EH
    If Not m_Stack Is Nothing Then FormTest_Depth = m_Stack.Count
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_Table() As String
    On Error GoTo EH
    FormTest_Table = TopForm().Meta.Item("table")
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_Key() As String
    On Error GoTo EH
    FormTest_Key = KeyText(TopForm().Key)
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_Caption() As String
    On Error GoTo EH
    FormTest_Caption = TopForm().Form.Caption
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_Set(ByVal nm As String, ByVal v As Variant)
    On Error GoTo EH
    TopForm().TestSet nm, v
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

Public Function FormTest_Get(ByVal nm As String) As String
    On Error GoTo EH
    FormTest_Get = TopForm().TestGet(nm)
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_Do(ByVal cmd As String)
    On Error GoTo EH
    TopForm().OnCommand "cmd:" & cmd
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

Public Function FormTest_ListCount(ByVal spec As String) As Long
    On Error GoTo EH
    FormTest_ListCount = TopForm().TestList(spec).ListCount
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_ListText(ByVal spec As String, ByVal r As Long, ByVal c As Long) As String
    On Error GoTo EH
    FormTest_ListText = CStr(TopForm().TestList(spec).List(r, c))
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_OpenListRow(ByVal spec As String, ByVal r As Long)
    On Error GoTo EH
    TopForm().TestList(spec).ListIndex = r
    TopForm().OnListOpen spec
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

Public Sub FormTest_Search(ByVal text As String)
    On Error GoTo EH
    TopForm().TestCtl("検索").Text = text
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

' "left,top,width,height,種類" を返す
Public Function FormTest_CtlInfo(ByVal nm As String) As String
    On Error GoTo EH
    Dim c As Object
    Set c = TopForm().TestCtl(nm)
    FormTest_CtlInfo = Format$(c.Left, "0") & "," & Format$(c.Top, "0") & "," & Format$(c.Width, "0") & "," & _
                       Format$(c.Height, "0") & "," & TypeName(c)
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_ControlCount() As Long
    On Error GoTo EH
    FormTest_ControlCount = TopForm().Form.Controls.Count
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_Close()
    On Error GoTo EH
    Dim f As clsRecordForm
    Set f = TopForm()
    f.CloseForm
    f.Dispose
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

Public Sub FormTest_Open(ByVal t As String, ByVal k As String)
    On Error GoTo EH
    If Len(k) = 0 Then
        OpenRecordForm t, Empty, Nothing, True
    Else
        OpenRecordForm t, k, Nothing
    End If
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub
