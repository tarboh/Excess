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
' シートのダブルクリック（ThisWorkbook のイベントから呼ぶ）。処理したら True
'   一覧        : テーブル・クエリを開く
'   クエリの結果 : その行のデータの画面を開く（画面レイアウトのあるテーブルだけ）
'   テーブル     : 主キーの列なら、その行の画面を開く（画面レイアウトがあるときだけ）
'------------------------------------------------------------------------------
Public Function Excess_OnDoubleClick(ByVal Sh As Object, ByVal Target As Range) As Boolean
    Dim ws As Worksheet, cn As Object, t As String, kt As String, c As Long, lastCol As Long
    Dim cands As New Collection, src As String, x As Variant, pks As Collection, done As Object, headRow As Long, col0 As Long
    On Error GoTo EH
    If TypeName(Sh) <> "Worksheet" Then Exit Function
    If Target.Cells.Count <> 1 Then Exit Function
    Set ws = Sh

    If ws.Name = SH_NAV Then
        Excess_OnDoubleClick = NavOnDoubleClick(ws, Target)
        Exit Function
    ElseIf ResultLayout(ws, headRow, col0) Then
        ' クエリの結果（Q_ の右側、R_ のシート）
        If Target.Row <= headRow Then Exit Function
        lastCol = ws.Cells(headRow, ws.Columns.Count).End(xlToLeft).Column
        If Target.Column > lastCol Or Target.Column < col0 Then Exit Function
        If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(Target.Row, col0), ws.Cells(Target.Row, lastCol))) = 0 Then Exit Function
        ' クリックした列のテーブルを優先し、なければ左の列から順に
        src = ResultSourceAt(ws, Target.Column - col0 + 1)
        If InStr(src, ".") > 0 Then cands.Add Left$(src, InStr(src, ".") - 1)
        For c = col0 To lastCol
            src = ResultSourceAt(ws, c - col0 + 1)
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
                        For c = col0 To lastCol
                            If StrComp(ResultSourceAt(ws, c - col0 + 1), x & "." & pks(1), vbTextCompare) = 0 Then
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
    ElseIf IsTableSheet(ws) Then
        ' テーブルのシートは編集もするので、主キーの列のダブルクリックだけ
        If Target.Row < TR_FIRST Or Target.Column < TC_FIRST Then Exit Function
        t = SheetTableName(ws)
        If GetSheet(LayoutSheetName(t)) Is Nothing Then Exit Function
        If Not IsFlag(ws.Cells(TR_PK, Target.Column).Value) Then Exit Function
        kt = CStr(ws.Cells(Target.Row, TC_KEY).Value)
        If Len(kt) = 0 Or kt = "-" Or InStr(kt, vbTab) > 0 Then Exit Function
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
    Notify "開けませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'==============================================================================
' 自動テスト用（FormTest_* は modFormTest にある。テストは modRecordForm の手続きを
'   Application.Run で直接呼ばない: Excel の外から Run で modRecordForm に入ると、シートを足したり
'   消したりした後に Excel が落ちることがあるため。VBA の中からの呼び出しなら落ちない）
'==============================================================================
' いちばん上に開いているフォーム
Public Function TopRecordForm() As Object
    If m_Stack Is Nothing Then Err.Raise vbObjectError + 4101, "Excess", "フォームが開いていません"
    If m_Stack.Count = 0 Then Err.Raise vbObjectError + 4101, "Excess", "フォームが開いていません"
    Set TopRecordForm = m_Stack(m_Stack.Count)
End Function

' 開いているフォームの数（子を開くと増える）
Public Function RecordFormDepth() As Long
    If Not m_Stack Is Nothing Then RecordFormDepth = m_Stack.Count
End Function
