Attribute VB_Name = "modCommon"
'==============================================================================
' Excess - 共通定義・ユーティリティ
'   ADO 定数（遅延バインディング用）、シート名、メッセージ、ログ、ボタン作成など
'==============================================================================
Option Explicit

'--- ADO / ADOX 定数（参照設定なしで動かすため自前で定義） ------------------
Public Const adOpenForwardOnly As Long = 0
Public Const adOpenKeyset As Long = 1
Public Const adOpenStatic As Long = 3
Public Const adLockReadOnly As Long = 1
Public Const adLockOptimistic As Long = 3
Public Const adCmdText As Long = 1
Public Const adExecuteNoRecords As Long = 128
Public Const adParamInput As Long = 1
Public Const adStateOpen As Long = 1

Public Const adSmallInt As Long = 2
Public Const adInteger As Long = 3
Public Const adSingle As Long = 4
Public Const adDouble As Long = 5
Public Const adCurrency As Long = 6
Public Const adDate As Long = 7
Public Const adBoolean As Long = 11
Public Const adUnsignedTinyInt As Long = 17
Public Const adGUID As Long = 72
Public Const adWChar As Long = 130
Public Const adNumeric As Long = 131
Public Const adVarWChar As Long = 202
Public Const adLongVarWChar As Long = 203

Public Const adSchemaColumns As Long = 4
Public Const adSchemaIndexes As Long = 12
Public Const adSchemaTables As Long = 20
Public Const adSchemaForeignKeys As Long = 27
Public Const adSchemaPrimaryKeys As Long = 28

Public Const DBCOLUMNFLAGS_ISLONG As Long = &H80

'--- シート名 -----------------------------------------------------------------
Public Const SH_DB As String = "DB"
Public Const SH_NAV As String = "一覧"
Public Const SH_SQL As String = "SQL"
Public Const SH_LOG As String = "ログ"
Public Const SH_TOOL As String = "ツール作成"
Public Const TABLE_PREFIX As String = "T_"
Public Const QUERY_PREFIX As String = "Q_"
Public Const SH_LIST As String = "_リスト"

'--- 名前付き範囲 -------------------------------------------------------------
Public Const NM_DBPATH As String = "Excess_DbPath"

'--- 色 -----------------------------------------------------------------------
Public Const CLR_HEADER As Long = &H7F3F1F      ' 濃い青 (BGR)
Public Const CLR_HEADER_FONT As Long = &HFFFFFF
Public Const CLR_HINT As Long = &HF2F2F2
Public Const CLR_ERROR As Long = &HC0C0FF       ' 薄い赤
Public Const CLR_INPUT As Long = &HE6FFFF       ' 薄い黄
Public Const CLR_CHANGED As Long = &H99E5FF     ' 薄い橙（変えたけれどまだ DB に入れていない）
Public Const CLR_LABEL As Long = &HF3EBDD       ' 見出しの列（薄い青）
Public Const CLR_AUTO As Long = &HE7E7E7        ' オートナンバーの列（灰）
Public Const CLR_BUTTON As Long = &HA0612E      ' ボタン（青）
Public Const CLR_BUTTON_DANGER As Long = &H3F3FC0
Public Const CLR_BUTTON_SUB As Long = &H6E6E6E  ' ボタン（灰）
Public Const CLR_BUTTON_FORM As Long = &H8FBF&  ' ボタン（画面）
Public Const CELL_TEXT_MAX As Long = 32000      ' 1 セルに入れる文字の上限（Excel は 32,767 字まで）

' True のとき MsgBox を出さない（自動テスト用）
Public g_Silent As Boolean
' 直近のメッセージ（自動テストで確認するため）
Public g_LastMessage As String

'------------------------------------------------------------------------------
' メッセージ
'------------------------------------------------------------------------------
Public Sub Notify(ByVal msg As String, Optional ByVal icon As VbMsgBoxStyle = vbInformation)
    g_LastMessage = msg
    If Not g_Silent Then MsgBox msg, icon, "Excess"
End Sub

Public Function Ask(ByVal msg As String, ByVal buttons As VbMsgBoxStyle, _
                    ByVal silentAnswer As VbMsgBoxResult) As VbMsgBoxResult
    g_LastMessage = msg
    If g_Silent Then
        Ask = silentAnswer
    Else
        Ask = MsgBox(msg, buttons Or vbQuestion, "Excess")
    End If
End Function

' 自動テスト用：ダイアログを出さないモードにする
Public Sub Excess_SetSilent(ByVal v As Boolean)
    g_Silent = v
End Sub

Public Function Excess_LastMessage() As String
    Excess_LastMessage = g_LastMessage
End Function

'------------------------------------------------------------------------------
' ログ
'------------------------------------------------------------------------------
Public Sub WriteLog(ByVal kind As String, ByVal text As String)
    Dim ws As Worksheet, r As Long
    Set ws = GetSheet(SH_LOG)
    If ws Is Nothing Then Exit Sub
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < 2 Then r = 2
    ws.Cells(r, 1).Value = Now
    ws.Cells(r, 2).Value = kind
    If Len(text) > CELL_TEXT_MAX Then text = Left$(text, CELL_TEXT_MAX) & " …（以下略。全 " & Format$(Len(text), "#,##0") & " 字）"
    ws.Cells(r, 3).Value = "'" & text
End Sub

'------------------------------------------------------------------------------
' シート
'------------------------------------------------------------------------------
Public Function GetSheet(ByVal name As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If StrComp(ws.Name, name, vbTextCompare) = 0 Then
            Set GetSheet = ws
            Exit Function
        End If
    Next
End Function

' 末尾に新しいシートを追加する（同名があればそれを返す）
Public Function EnsureSheet(ByVal name As String) As Worksheet
    Dim ws As Worksheet
    Set ws = GetSheet(name)
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = name
    End If
    Set EnsureSheet = ws
End Function

' シート名に使えない文字を置き換え、31 文字に収める
Public Function SafeSheetName(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array(":", "\", "/", "?", "*", "[", "]")
        s = Replace(s, ch, "_")
    Next
    SafeSheetName = Left$(s, 31)
End Function

' 図形（ボタン）をすべて削除
'   フォーム コントロール（Type 8）は残す。入力規則のセルを選ぶと Excel が▼のために
'   "Drop Down N" を作るが、これを消すとそのシートでは▼が出なくなるため。
Public Sub DeleteShapes(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If ws.Shapes(i).Type <> 8 Then ws.Shapes(i).Delete   ' 8 = msoFormControl
    Next
End Sub

' セル位置に合わせてボタン（角丸四角形）を置く
Public Function AddButton(ByVal ws As Worksheet, ByVal caption As String, ByVal macroName As String, _
                          ByVal anchor As Range, Optional ByVal widthPt As Single = 110, _
                          Optional ByVal offsetX As Single = 0, Optional ByVal color As Long = CLR_BUTTON) As Shape
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(5, anchor.Left + offsetX, anchor.Top + 2, widthPt, anchor.Height - 4) ' 5 = msoShapeRoundedRectangle
    With shp
        .Name = "btn_" & macroName & "_" & ws.Shapes.Count
        .Fill.ForeColor.RGB = color
        .Line.Visible = msoFalse
        .Placement = xlFreeFloating
        With .TextFrame2
            .TextRange.Text = caption
            .TextRange.Font.Size = 10
            .TextRange.Font.Bold = msoTrue
            .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
            .TextRange.ParagraphFormat.Alignment = 2  ' msoAlignCenter
            .VerticalAnchor = 3                        ' msoAnchorMiddle
            .MarginLeft = 2: .MarginRight = 2: .MarginTop = 0: .MarginBottom = 0
        End With
        .OnAction = macroName
    End With
    Set AddButton = shp
End Function

' 図形に登録したマクロ名。読めない図形（入力規則のプルダウン、コメントなど）は空文字
Public Function ShapeAction(ByVal shp As Shape) As String
    If Left$(shp.Name, 4) <> "btn_" Then Exit Function   ' Excess のボタンだけを見る
    On Error Resume Next
    ShapeAction = shp.OnAction
End Function

' 横に並べてボタンを置く。次のボタンの位置（offsetX）を返す
Public Function PlaceButton(ByVal ws As Worksheet, ByVal caption As String, ByVal macroName As String, _
                            ByVal anchor As Range, ByVal widthPt As Single, ByVal offsetX As Single, _
                            Optional ByVal color As Long = CLR_BUTTON) As Single
    AddButton ws, caption, macroName, anchor, widthPt, offsetX, color
    PlaceButton = offsetX + widthPt + 6
End Function

' 列番号 → 列の記号（3 → "C"）
Public Function ColLetter(ByVal c As Long) As String
    ColLetter = Split(ThisWorkbook.Worksheets(1).Cells(1, c).Address(True, False), "$")(0)
End Function

Public Function CellStr(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    CellStr = Trim$(CStr(v))
End Function

' 名前を聞く（キャンセルなら空文字）
Public Function AskName(ByVal prompt As String, Optional ByVal defaultText As String = "") As String
    Dim v As Variant
    v = Application.InputBox(prompt, "Excess", defaultText, Type:=2)
    If VarType(v) = vbBoolean Then Exit Function
    AskName = Trim$(CStr(v))
End Function

'------------------------------------------------------------------------------
' 値・名前
'------------------------------------------------------------------------------
Public Function Q(ByVal name As String) As String
    Q = "[" & name & "]"
End Function

Public Function SqlStr(ByVal s As String) As String
    SqlStr = "'" & Replace(s, "'", "''") & "'"
End Function

' Access のオブジェクト名として使えるか。使えなければ理由を返す（使えれば空文字）
Public Function NameProblem(ByVal name As String) As String
    Dim ch As Variant, i As Long
    If Len(name) = 0 Then NameProblem = "名前が空です": Exit Function
    If Len(name) > 64 Then NameProblem = "名前が 64 文字を超えています": Exit Function
    If Left$(name, 1) = " " Then NameProblem = "名前の先頭に空白があります": Exit Function
    For Each ch In Array(".", "!", "`", "[", "]", """")
        If InStr(name, ch) > 0 Then NameProblem = "名前に使えない文字 " & ch & " があります": Exit Function
    Next
    For i = 1 To Len(name)
        If AscW(Mid$(name, i, 1)) >= 0 And AscW(Mid$(name, i, 1)) < 32 Then
            NameProblem = "名前に制御文字があります": Exit Function
        End If
    Next
End Function

' 「○」などの印が付いているか
Public Function IsFlag(ByVal v As Variant) As Boolean
    Dim s As String
    If IsError(v) Then Exit Function
    s = LCase$(Trim$(CStr(v)))
    Select Case s
        Case "", "×", "x", "-", "いいえ", "false", "0", "n", "no", "off"
            IsFlag = False
        Case Else
            IsFlag = True
    End Select
End Function

Public Function IsBlankValue(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Or IsNull(v) Then IsBlankValue = True: Exit Function
    If VarType(v) = vbString Then IsBlankValue = (Len(Trim$(v)) = 0)
End Function

Public Function NewDict() As Object
    Set NewDict = CreateObject("Scripting.Dictionary")
    NewDict.CompareMode = vbTextCompare
End Function

Public Function JoinCollection(ByVal c As Collection, ByVal sep As String, Optional ByVal maxItems As Long = 0) As String
    Dim v As Variant, s As String, n As Long
    For Each v In c
        n = n + 1
        If maxItems > 0 And n > maxItems Then
            s = s & sep & "…ほか " & (c.Count - maxItems) & " 件"
            Exit For
        End If
        If n > 1 Then s = s & sep
        s = s & CStr(v)
    Next
    JoinCollection = s
End Function

'------------------------------------------------------------------------------
' 1 セルに入る文字数には上限（32,767 字）があるので、長い文字は何セルかに分けて入れる
'   SplitForCells: なるべく改行のところで切り分ける（そのままつなげば元に戻る）
'   PutTextInRow / GetTextFromRow: r 行の c0 列から右へ続けて入れる・つないで読む
'------------------------------------------------------------------------------
Public Function SplitForCells(ByVal s As String, Optional ByVal maxLen As Long = CELL_TEXT_MAX) As Collection
    Dim c As New Collection, cut As Long
    Do While Len(s) > maxLen
        cut = InStrRev(Left$(s, maxLen), vbLf)
        If cut < maxLen \ 2 Then cut = maxLen
        c.Add Left$(s, cut)
        s = Mid$(s, cut + 1)
    Loop
    If Len(s) > 0 Or c.Count = 0 Then c.Add s
    Set SplitForCells = c
End Function

Public Sub PutTextInRow(ByVal ws As Worksheet, ByVal r As Long, ByVal c0 As Long, ByVal s As String)
    Dim part As Variant, c As Long
    c = c0
    For Each part In SplitForCells(s)
        ws.Cells(r, c).Value = "'" & part
        c = c + 1
    Next
End Sub

Public Function GetTextFromRow(ByVal ws As Worksheet, ByVal r As Long, ByVal c0 As Long) As String
    Dim c As Long, s As String
    c = c0
    Do While Len(CStr(ws.Cells(r, c).Value)) > 0
        s = s & CStr(ws.Cells(r, c).Value)
        c = c + 1
    Loop
    GetTextFromRow = s
End Function

Public Sub BeginBusy()
    Application.EnableEvents = False   ' シートの変更の印（Workbook_SheetChange）を付けない
    Application.ScreenUpdating = False
    Application.Cursor = xlWait
    Application.StatusBar = "Excess: 処理中…"
End Sub

Public Sub EndBusy()
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.Cursor = xlDefault
    Application.StatusBar = False
End Sub
