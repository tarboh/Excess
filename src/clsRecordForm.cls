VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsRecordForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' Excess - 画面レイアウト（L_ シートの図形）から組み立てたフォーム 1 枚ぶんの制御
'   表示・保存・新規・削除・前後の移動・子テーブルの一覧と追加
'==============================================================================
Option Explicit

Private m_Form As Object
Private m_Meta As Object
Private m_Key As Variant
Private m_Dirty As Boolean
Private m_Loading As Boolean
Private m_Fields As Object       ' 列名 → コントロール
Private m_BaseColor As Object    ' 列名 → 元の背景色
Private m_Lists As Object        ' 子の指定 → Array(リストボックス, 子テーブル, 参照列)
Private m_Search As Object
Private m_Handlers As Collection
Private m_Maps As Object         ' 参照先テーブル → (キー文字 → 候補の文字)
Private m_Presets As Object
Private m_Disposed As Boolean

Public Changed As Boolean        ' 保存・削除をしたか（親の一覧を更新するため）
Public Parent As Object          ' 子として開いたときの親（clsRecordForm）

Public Property Get Form() As Object
    Set Form = m_Form
End Property

Public Property Get Key() As Variant
    Key = m_Key
End Property

Public Property Get Meta() As Object
    Set Meta = m_Meta
End Property

'==============================================================================
' 組み立て
'==============================================================================
' 組み立てに失敗したら False（理由は fatal に入れる）。
' ※ クラスの中のエラーは VBE の設定によってはその場で止まるので、外へは出さない
Public Function Build(ByVal cn As Object, ByVal tableName As String, ByVal ws As Worksheet, ByVal errs As Collection, _
                      ByRef fatal As String) As Boolean
    Dim lay As Object, it As Variant, tok As String, info As Object
    On Error GoTo EH

    Set m_Meta = GetTableMeta(cn, tableName)
    Set m_Fields = NewDict(): Set m_BaseColor = NewDict(): Set m_Lists = NewDict(): Set m_Maps = NewDict()
    Set m_Handlers = New Collection
    m_Key = Empty
    Set lay = ReadLayout(ws)

    Set m_Form = VBA.UserForms.Add("frmRecord")
    Set m_Form.Controller = Me
    m_Form.Caption = m_Meta("table")
    m_Form.BackColor = RGB(250, 250, 250)

    For Each it In lay("items")
        Select Case it("kind")
            Case "label", "box"
                AddLabel it
            Case "token"
                tok = it("token")
                If m_Meta("byName").Exists(tok) Then
                    Set info = m_Meta("byName")(tok)
                    If m_Fields.Exists(info("name")) Then
                        errs.Add "［" & tok & "］が 2 つあります（2 つ目は使いません）"
                    Else
                        AddField cn, it, info
                    End If
                ElseIf tok = "検索" Then
                    AddSearch cn, it
                ElseIf Left$(tok, 3) = "一覧:" Then
                    AddList it, Mid$(tok, 4), errs
                ElseIf IsCommandToken(tok) Then
                    AddCommand it, tok, errs
                Else
                    errs.Add "図形［" & tok & "］: 「" & m_Meta("table") & "」にこの列はなく、ボタンの名前でもありません"
                End If
        End Select
    Next

    If lay("width") < 120 Then lay("width") = 120
    If lay("height") < 60 Then lay("height") = 60
    m_Form.Width = lay("width") + (m_Form.Width - m_Form.InsideWidth)
    m_Form.Height = lay("height") + (m_Form.Height - m_Form.InsideHeight)
    Build = True
    Exit Function
EH:
    fatal = Err.Description
End Function

Private Function NewCtl(ByVal progId As String, ByVal it As Object) As Object
    Dim c As Object
    Set c = m_Form.Controls.Add(progId, "c" & (m_Form.Controls.Count + 1), True)
    c.Left = it("x"): c.Top = it("y"): c.Width = it("w"): c.Height = it("h")
    On Error Resume Next
    c.Font.Name = "Meiryo UI"
    c.Font.Size = it("size")
    c.Font.Bold = it("bold")
    On Error GoTo 0
    Set NewCtl = c
End Function

Private Sub Hook(ByVal c As Object, ByVal tag As String)
    Dim h As clsCtl
    Set h = New clsCtl
    h.Init Me, c, tag
    m_Handlers.Add h
End Sub

Private Sub AddLabel(ByVal it As Object)
    Dim c As Object, lineH As Single, tx As Object
    ' 塗りつぶしは背景のラベル、文字は上下中央に置いたラベルで表す
    If it("fill") >= 0 Then
        Set c = NewCtl("Forms.Label.1", it)
        c.Caption = ""
        c.BackStyle = 1
        c.BackColor = it("fill")
    End If
    If it("kind") <> "label" Then Exit Sub
    Set tx = NewCtl("Forms.Label.1", it)
    tx.Caption = it("text")
    tx.BackStyle = 0
    tx.ForeColor = it("color")
    tx.WordWrap = True
    Select Case it("align")
        Case 2: tx.TextAlign = 2
        Case 3: tx.TextAlign = 3
        Case Else: tx.TextAlign = 1
    End Select
    lineH = it("size") * 1.7
    If InStr(it("text"), vbLf) = 0 And it("h") > lineH Then
        tx.Top = it("y") + (it("h") - lineH) / 2
        tx.Height = lineH
    End If
    tx.Left = it("x") + 3
    If it("w") > 6 Then tx.Width = it("w") - 6
End Sub

Private Sub AddField(ByVal cn As Object, ByVal it As Object, ByVal info As Object)
    Dim c As Object, nm As String
    nm = info("name")
    If m_Meta("parents").Exists(nm) Then
        Set c = NewCtl("Forms.ComboBox.1", it)
        c.Style = 0
        c.MatchEntry = 1
        c.ListRows = 15
        FillCombo cn, c, m_Meta("parents")(nm)("pkTable"), True
    ElseIf info("adoType") = adBoolean Then
        Set c = NewCtl("Forms.CheckBox.1", it)
        c.Caption = ""
        c.BackStyle = 0
    Else
        Set c = NewCtl("Forms.TextBox.1", it)
        If info("isLong") Then
            c.MultiLine = True
            c.ScrollBars = 2
            c.EnterKeyBehavior = True
            c.WordWrap = True
        End If
        Select Case info("adoType")
            Case adSmallInt, adInteger, adUnsignedTinyInt, adDouble, adSingle, adCurrency, adNumeric
                c.TextAlign = 3
        End Select
        If info("autoinc") Then
            c.Locked = True
            c.TabStop = False
            c.BackColor = RGB(235, 235, 235)
        End If
    End If
    If it("fill") >= 0 And TypeName(c) <> "CheckBox" And Not info("autoinc") Then c.BackColor = it("fill")
    If TypeName(c) <> "CheckBox" Then
        c.SpecialEffect = 0
        c.BorderStyle = 1
        c.BorderColor = RGB(166, 166, 166)
    End If
    If Len(info("desc")) > 0 Then c.ControlTipText = info("desc")
    Set m_Fields(nm) = c
    m_BaseColor(nm) = c.BackColor
    Hook c, "field:" & nm
End Sub

Private Sub AddSearch(ByVal cn As Object, ByVal it As Object)
    Set m_Search = NewCtl("Forms.ComboBox.1", it)
    m_Search.Style = 0
    m_Search.MatchEntry = 1
    m_Search.ListRows = 20
    m_Search.SpecialEffect = 0
    m_Search.BorderStyle = 1
    m_Search.BorderColor = RGB(166, 166, 166)
    If it("fill") >= 0 Then m_Search.BackColor = it("fill")
    m_Search.ControlTipText = "選ぶと、そのデータを表示します"
    FillCombo cn, m_Search, m_Meta("table"), False
    Hook m_Search, "search"
End Sub

Private Function FindChild(ByVal spec As String) As Variant
    Dim fk As Variant, t As String, col As String, p As Long
    p = InStr(spec, ":")
    If p > 0 Then t = Left$(spec, p - 1): col = Mid$(spec, p + 1) Else t = spec
    For Each fk In m_Meta("children")
        If StrComp(fk("fkTable"), t, vbTextCompare) = 0 Then
            If Len(col) = 0 Or StrComp(fk("fkCol"), col, vbTextCompare) = 0 Then
                FindChild = Array(fk("fkTable"), fk("fkCol"))
                Exit Function
            End If
        End If
    Next
End Function

Private Sub AddList(ByVal it As Object, ByVal spec As String, ByVal errs As Collection)
    Dim c As Object, ch As Variant
    ch = FindChild(spec)
    If IsEmpty(ch) Then
        errs.Add "図形［一覧:" & spec & "］: 「" & spec & "」は「" & m_Meta("table") & "」を参照していません"
        Exit Sub
    End If
    Set c = NewCtl("Forms.ListBox.1", it)
    c.SpecialEffect = 0
    c.BorderStyle = 1
    c.BorderColor = RGB(166, 166, 166)
    If it("fill") >= 0 Then c.BackColor = it("fill")
    c.ControlTipText = "行をダブルクリックすると、その " & ch(0) & " を開きます"
    m_Lists(spec) = Array(c, ch(0), ch(1))
    Hook c, "list:" & spec
End Sub

Private Sub AddCommand(ByVal it As Object, ByVal tok As String, ByVal errs As Collection)
    Dim c As Object, ch As Variant
    If Left$(tok, 3) = "追加:" Then
        ch = FindChild(Mid$(tok, 4))
        If IsEmpty(ch) Then
            errs.Add "図形［" & tok & "］: 「" & Mid$(tok, 4) & "」は「" & m_Meta("table") & "」を参照していません"
            Exit Sub
        End If
    End If
    Set c = NewCtl("Forms.CommandButton.1", it)
    If Left$(tok, 3) = "追加:" Then c.Caption = ch(0) & " を追加" Else c.Caption = tok
    If it("fill") >= 0 Then c.BackColor = it("fill")
    c.ForeColor = it("color")
    c.TakeFocusOnClick = False
    Hook c, "cmd:" & tok
End Sub

Private Sub FillCombo(ByVal cn As Object, ByVal c As Object, ByVal t As String, ByVal addBlank As Boolean)
    Dim items As Collection, map As Object, s As Variant
    Set items = LookupItems(cn, t, map)
    Set m_Maps(t) = map
    c.Clear
    If addBlank Then c.AddItem ""
    For Each s In items
        c.AddItem s
    Next
End Sub

'==============================================================================
' 表示
'==============================================================================
' クラスの中で起きたエラーを知らせる（外へは出さない）
Private Sub ClassError(ByVal where As String)
    Dim msg As String
    msg = Err.Description
    On Error Resume Next
    WriteLog "エラー", "画面（" & where & "）: " & msg
    Notify "画面でエラーが起きました。" & vbCrLf & msg, vbExclamation
End Sub

Public Sub ShowModal()
    On Error GoTo EH
    m_Form.Show 1
    Exit Sub
EH:
    ClassError "ShowModal"
End Sub

Public Function LoadKey(ByVal key As Variant) As Boolean
    Dim cn As Object, d As Object, nm As Variant
    On Error GoTo EH
    Set cn = OpenConn()
    Set d = LoadRecord(cn, m_Meta, key)
    CloseConn cn
    If d Is Nothing Then
        Notify "データが見つかりません。" & vbCrLf & m_Meta("table") & " の " & m_Meta("pk") & " = " & KeyText(key), vbExclamation
        Exit Function
    End If
    m_Loading = True
    For Each nm In m_Fields.Keys
        SetCtl m_Fields(nm), m_Meta("byName")(nm), d(nm)
    Next
    m_Key = d(m_Meta("pk"))
    If m_Fields.Exists(m_Meta("pk")) Then m_Fields(m_Meta("pk")).Locked = True
    SetSearchText
    m_Loading = False
    Set m_Presets = Nothing
    ResetColors
    RefreshLists
    m_Dirty = False
    UpdateCaption ""
    LoadKey = True
    Exit Function
EH:
    ClassError "LoadKey"
End Function

Public Sub NewRecord(ByVal presets As Object)
    Dim nm As Variant, k As Variant
    On Error GoTo EH
    m_Loading = True
    For Each nm In m_Fields.Keys
        SetCtl m_Fields(nm), m_Meta("byName")(nm), Null
    Next
    If Not presets Is Nothing Then
        For Each k In presets.Keys
            If m_Fields.Exists(k) Then SetCtl m_Fields(k), m_Meta("byName")(k), presets(k)
        Next
    End If
    If m_Fields.Exists(m_Meta("pk")) Then m_Fields(m_Meta("pk")).Locked = m_Meta("pkInfo")("autoinc")
    m_Key = Empty
    If Not m_Search Is Nothing Then m_Search.Text = ""
    m_Loading = False
    Set m_Presets = presets
    ResetColors
    RefreshLists
    m_Dirty = False
    UpdateCaption "新しいデータを入力して［保存］"
    Exit Sub
EH:
    ClassError "NewRecord"
End Sub

Private Sub SetCtl(ByVal c As Object, ByVal info As Object, ByVal v As Variant)
    Dim s As String, map As Object
    Select Case TypeName(c)
        Case "CheckBox"
            If IsNull(v) Or IsEmpty(v) Then c.Value = False Else c.Value = CBool(v)
        Case "ComboBox"
            s = KeyText(v)
            If m_Maps.Exists(m_Meta("parents")(info("name"))("pkTable")) Then
                Set map = m_Maps(m_Meta("parents")(info("name"))("pkTable"))
                If map.Exists(s) Then s = map(s)
            End If
            c.Text = s
        Case Else
            c.Text = ValueText(v, info)
    End Select
End Sub

Private Sub SetSearchText()
    Dim s As String
    If m_Search Is Nothing Then Exit Sub
    s = KeyText(m_Key)
    If m_Maps.Exists(m_Meta("table")) Then
        If m_Maps(m_Meta("table")).Exists(s) Then s = m_Maps(m_Meta("table"))(s)
    End If
    m_Search.Text = s
End Sub

Private Sub ResetColors()
    Dim nm As Variant
    For Each nm In m_Fields.Keys
        If TypeName(m_Fields(nm)) <> "CheckBox" Then m_Fields(nm).BackColor = m_BaseColor(nm)
    Next
End Sub

Public Sub RefreshLists()
    Dim k As Variant, a As Variant, cn As Object, arr As Variant, c As Object, n As Long, j As Long, w As String, cw As Single
    On Error GoTo EH
    If m_Lists.Count = 0 Then Exit Sub
    Set cn = OpenConn()
    For Each k In m_Lists.Keys
        a = m_Lists(k)
        Set c = a(0)
        arr = ChildRowsArray(cn, a(1), a(2), m_Key, 8, m_Maps)
        n = UBound(arr, 2)
        c.Clear
        c.ColumnCount = n + 1
        cw = (c.Width - 22) / IIf(n > 0, n, 1)
        If cw < 50 Then cw = 50
        w = "0 pt"
        For j = 1 To n
            w = w & ";" & Format$(cw, "0") & " pt"
        Next
        c.ColumnWidths = w
        c.List = arr
    Next
    CloseConn cn
    Exit Sub
EH:
    ClassError "RefreshLists"
End Sub

Private Sub UpdateCaption(ByVal note As String)
    Dim s As String
    s = m_Meta("table") & "  "
    If IsEmpty(m_Key) Then s = s & "（新規）" Else s = s & m_Meta("pk") & " = " & KeyText(m_Key)
    If m_Dirty Then s = s & "  ＊未保存"
    If Len(note) > 0 Then s = s & "  - " & note
    m_Form.Caption = s
End Sub

Public Sub MarkDirty()
    On Error GoTo EH
    If m_Loading Then Exit Sub
    If Not m_Dirty Then
        m_Dirty = True
        UpdateCaption ""
    End If
    Exit Sub
EH:
    ClassError "MarkDirty"
End Sub

'==============================================================================
' 操作
'==============================================================================
Public Sub OnCommand(ByVal tag As String)
    On Error GoTo EH
    Select Case tag
        Case "cmd:保存": Save
        Case "cmd:新規": If ConfirmLeave() Then NewRecord Nothing
        Case "cmd:削除": DeleteCurrent
        Case "cmd:前へ": MoveBy False
        Case "cmd:次へ": MoveBy True
        Case "cmd:閉じる": If ConfirmLeave() Then CloseForm
        Case Else
            If Left$(tag, 7) = "cmd:追加:" Then AddChild Mid$(tag, 8)
    End Select
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Public Function Save() As Boolean
    Dim cn As Object, errs As New Collection, bad As New Collection, k As Variant, b As Variant, msg As String
    On Error GoTo EH
    Set cn = OpenConn()
    k = SaveRecord(cn, m_Meta, m_Key, CollectValues(), errs, bad)
    ResetColors
    If errs.Count > 0 Then
        CloseConn cn
        For Each b In bad
            If m_Fields.Exists(b) Then
                If TypeName(m_Fields(b)) <> "CheckBox" Then m_Fields(b).BackColor = CLR_ERROR
            End If
        Next
        Notify "保存できません。赤い欄を直してからもう一度［保存］を押してください。" & vbCrLf & vbCrLf & _
               JoinCollection(errs, vbCrLf, 15), vbExclamation
        Exit Function
    End If
    If Not m_Search Is Nothing Then FillCombo cn, m_Search, m_Meta("table"), False
    CloseConn cn
    Changed = True
    WriteLog "画面で保存", m_Meta("table") & ": " & m_Meta("pk") & " = " & KeyText(k)
    LoadKey k
    UpdateCaption "保存しました（" & Format$(Now, "hh:nn:ss") & "）"
    g_LastMessage = "保存しました"
    Save = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    msg = ehMsg
    CloseConn cn
    WriteLog "エラー", m_Meta("table") & ": " & msg
    Notify "保存できませんでした（DB は変わっていません）。" & vbCrLf & msg, vbExclamation
End Function

Private Function CollectValues() As Object
    Dim d As Object, nm As Variant, c As Object, k As Variant
    Set d = NewDict()
    For Each nm In m_Fields.Keys
        Set c = m_Fields(nm)
        If TypeName(c) = "CheckBox" Then
            If IsNull(c.Value) Then d(nm) = False Else d(nm) = CBool(c.Value)
        Else
            d(nm) = c.Text
        End If
    Next
    If Not m_Presets Is Nothing Then
        For Each k In m_Presets.Keys
            If Not d.Exists(k) Then d(k) = m_Presets(k)
        Next
    End If
    Set CollectValues = d
End Function

Private Sub DeleteCurrent()
    Dim cn As Object, nk As Variant, msg As String
    If IsEmpty(m_Key) Then Notify "まだ保存していないデータです。", vbExclamation: Exit Sub
    If Ask("このデータ（" & m_Meta("pk") & " = " & KeyText(m_Key) & "）を DB から削除します。元に戻せません。よろしいですか？", _
           vbOKCancel Or vbDefaultButton2 Or vbExclamation, vbOK) <> vbOK Then Exit Sub
    On Error GoTo EH
    Set cn = OpenConn()
    DeleteRecord cn, m_Meta, m_Key
    WriteLog "画面で削除", m_Meta("table") & ": " & m_Meta("pk") & " = " & KeyText(m_Key)
    nk = NeighborKey(cn, m_Meta, m_Key, True)
    If IsEmpty(nk) Then nk = NeighborKey(cn, m_Meta, m_Key, False)
    If Not m_Search Is Nothing Then FillCombo cn, m_Search, m_Meta("table"), False
    CloseConn cn
    Changed = True
    m_Dirty = False
    If IsEmpty(nk) Then NewRecord Nothing Else LoadKey nk
    g_LastMessage = "削除しました"
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    msg = ehMsg
    CloseConn cn
    Notify "削除できませんでした。" & vbCrLf & "（ほかのテーブルから参照されているデータは、先にそちらを消す必要があります）" & _
           vbCrLf & vbCrLf & msg, vbExclamation
End Sub

Private Sub MoveBy(ByVal forward As Boolean)
    Dim cn As Object, nk As Variant
    On Error GoTo EH
    If Not ConfirmLeave() Then Exit Sub
    Set cn = OpenConn()
    nk = NeighborKey(cn, m_Meta, m_Key, forward)
    CloseConn cn
    If IsEmpty(nk) Then
        Beep
        g_LastMessage = IIf(forward, "最後のデータです", "最初のデータです")
        UpdateCaption g_LastMessage
    Else
        LoadKey nk
    End If
    Exit Sub
EH:
    ClassError "MoveBy"
End Sub

' 移る前に、保存していない変更をどうするか聞く。移ってよければ True
Public Function ConfirmLeave() As Boolean
    On Error GoTo EH
    If Not m_Dirty Then ConfirmLeave = True: Exit Function
    Select Case Ask("保存していない変更があります。保存しますか？", vbYesNoCancel Or vbExclamation, vbNo)
        Case vbYes: ConfirmLeave = Save()
        Case vbNo: m_Dirty = False: ConfirmLeave = True
        Case Else: ConfirmLeave = False
    End Select
    Exit Function
EH:
    ClassError "ConfirmLeave"
End Function

' フォームの × で閉じるとき（フォームのコードから呼ばれる）
Public Function CanClose() As Boolean
    On Error GoTo EH
    CanClose = ConfirmLeave()
    Exit Function
EH:
    ClassError "CanClose"
End Function

Private Sub AddChild(ByVal spec As String)
    Dim ch As Variant, presets As Object
    On Error GoTo EH
    ch = FindChild(spec)
    If IsEmpty(ch) Then Exit Sub
    If IsEmpty(m_Key) Or m_Dirty Then
        If Ask("先にこのデータを保存します。よろしいですか？", vbOKCancel, vbOK) <> vbOK Then Exit Sub
        If Not Save() Then Exit Sub
    End If
    Set presets = NewDict()
    presets(ch(1)) = m_Key
    OpenRecordForm ch(0), Empty, presets, False, Me
    Exit Sub
EH:
    ClassError "AddChild"
End Sub

Public Sub OnListOpen(ByVal spec As String)
    Dim a As Variant, c As Object, k As String
    On Error GoTo EH
    If Not m_Lists.Exists(spec) Then Exit Sub
    a = m_Lists(spec)
    Set c = a(0)
    If c.ListIndex < 1 Then Exit Sub
    k = CStr(c.List(c.ListIndex, 0))
    If Len(k) = 0 Then Notify "「" & a(1) & "」は主キーが 1 列でないため、画面で開けません。", vbExclamation: Exit Sub
    OpenRecordForm a(1), k, Nothing, False, Me
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub

Public Sub OnSearch()
    Dim emsg As String, k As Variant
    On Error GoTo EH
    If m_Loading Then Exit Sub
    If m_Search.ListIndex < 0 Then Exit Sub
    If Not ConfirmLeave() Then
        m_Loading = True
        SetSearchText
        m_Loading = False
        Exit Sub
    End If
    k = ToKey(m_Meta, m_Search.Text, emsg)
    If Len(emsg) = 0 Then LoadKey k
    Exit Sub
EH:
    ClassError "OnSearch"
End Sub

' 子のフォームで保存・削除があったとき
Public Sub ChildChanged()
    On Error GoTo EH
    RefreshLists
    Exit Sub
EH:
    ClassError "ChildChanged"
End Sub

Public Sub CloseForm()
    On Error Resume Next
    Unload m_Form
End Sub

Public Sub Dispose()
    Dim h As Variant
    On Error GoTo EH
    If m_Disposed Then Exit Sub
    m_Disposed = True
    For Each h In m_Handlers
        h.Unhook
    Next
    Set m_Handlers = New Collection
    Set m_Form = Nothing
    If Changed And Not Parent Is Nothing Then Parent.ChildChanged
    Set Parent = Nothing
    PopForm Me
    Exit Sub
EH:
    ClassError "Dispose"
End Sub

'==============================================================================
' 自動テスト用
'==============================================================================
Public Sub TestSet(ByVal nm As String, ByVal v As Variant)
    On Error GoTo EH
    If TypeName(m_Fields(nm)) = "CheckBox" Then m_Fields(nm).Value = CBool(v) Else m_Fields(nm).Text = CStr(v)
    Exit Sub
EH:
    ClassError "TestSet"
End Sub

Public Function TestGet(ByVal nm As String) As String
    On Error GoTo EH
    If TypeName(m_Fields(nm)) = "CheckBox" Then TestGet = CStr(m_Fields(nm).Value) Else TestGet = m_Fields(nm).Text
    Exit Function
EH:
    ClassError "TestGet"
End Function

Public Function TestCtl(ByVal nm As String) As Object
    On Error GoTo EH
    If nm = "検索" Then Set TestCtl = m_Search Else Set TestCtl = m_Fields(nm)
    Exit Function
EH:
    ClassError "TestCtl"
End Function

Public Function TestList(ByVal spec As String) As Object
    On Error GoTo EH
    Set TestList = m_Lists(spec)(0)
    Exit Function
EH:
    ClassError "TestList"
End Function

Public Property Get IsDirty() As Boolean
    IsDirty = m_Dirty
End Property
