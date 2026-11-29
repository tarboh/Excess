Attribute VB_Name = "modLayout"
'==============================================================================
' Excess - 画面レイアウトシート（L_テーブル名）
'
'   シートに並べた図形の位置・大きさ・色・文字の大きさのとおりに、
'   ユーザーフォームを組み立てる。図形の文字で何になるかが決まる:
'     [列名]            入力欄（テキスト／チェック／参照先はプルダウン）
'     [検索]            このテーブルのデータを選んで表示するプルダウン
'     [一覧:子テーブル] このデータを参照している子テーブルの一覧
'     [追加:子テーブル] 子テーブルに 1 件追加するボタン
'     [保存] [新規] [削除] [前へ] [次へ] [閉じる]  ボタン
'     それ以外の文字    ラベル（文字のない塗りつぶしの図形は背景の飾り）
'==============================================================================
Option Explicit

Public Const LAYOUT_PREFIX As String = "L_"
Public Const LY_CANVAS_ROW As Long = 5
Private Const LY_WIDTH As Single = 540

Public Function LayoutSheetName(ByVal t As String) As String
    LayoutSheetName = SafeSheetName(LAYOUT_PREFIX & t)
End Function

Public Function IsLayoutSheet(ByVal ws As Worksheet) As Boolean
    IsLayoutSheet = (CStr(ws.Range("A1").Value) = "画面レイアウト" And Left$(ws.Name, Len(LAYOUT_PREFIX)) = LAYOUT_PREFIX)
End Function

Public Function IsCommandToken(ByVal token As String) As Boolean
    Select Case token
        Case "保存", "新規", "削除", "前へ", "次へ", "閉じる": IsCommandToken = True
        Case Else: IsCommandToken = (Left$(token, 3) = "追加:")
    End Select
End Function

'==============================================================================
' レイアウトシートを作る（既定の配置）
'==============================================================================
Public Function CreateLayoutSheet(ByVal cn As Object, ByVal t As String, ByVal overwrite As Boolean) As Worksheet
    Dim meta As Object, ws As Worksheet, nm As String
    Set meta = GetTableMeta(cn, t)
    t = meta("table")
    nm = LayoutSheetName(t)
    Set ws = GetSheet(nm)
    If Not ws Is Nothing And Not overwrite Then
        If Ask("「" & nm & "」シートはもうあります。図形の配置を既定に戻しますか？" & vbCrLf & _
               "（［いいえ］ならそのシートを開きます）", vbYesNo Or vbDefaultButton2, vbNo) = vbNo Then
            ws.Activate
            Set CreateLayoutSheet = ws
            Exit Function
        End If
    End If
    If ws Is Nothing Then Set ws = EnsureSheet(nm)
    PrepareLayoutSheet ws, t
    DrawDefaultLayout ws, meta
    ws.Activate
    ws.Range("A1").Select
    WriteLog "画面レイアウト作成", nm
    Set CreateLayoutSheet = ws
End Function

Private Sub PrepareLayoutSheet(ByVal ws As Worksheet, ByVal t As String)
    ws.Cells.Clear
    DeleteShapes ws
    ws.Cells.Font.Name = "Meiryo UI"
    ws.Cells.Font.Size = 10
    ws.Tab.Color = RGB(255, 192, 0)
    ws.Columns.ColumnWidth = 2.5
    ws.Activate
    ActiveWindow.DisplayGridlines = True

    ws.Range("A1").Value = "画面レイアウト"
    ws.Range("A1").Font.Color = RGB(128, 128, 128)
    ws.Range("A1").Font.Size = 8
    ws.Range("H1").Value = t
    ws.Range("H1").Font.Bold = True
    ws.Range("H1").Font.Size = 14
    ws.Rows(1).RowHeight = 24
    ws.Rows(2).RowHeight = 28
    AddButton ws, "画面を開く", "Excess_OpenFormFromLayout", ws.Range("A2"), 100, 0
    AddButton ws, "配置を既定に戻す", "Excess_ResetLayout", ws.Range("A2"), 120, 106, RGB(110, 110, 110)
    AddButton ws, "一覧へ", "Excess_GoList", ws.Range("A2"), 64, 232, CLR_BUTTON_SUB
    ws.Range("A3").Value = "図形を動かす・大きさや色を変えると、画面（フォーム）もそのとおりになります。図形はコピーして増やせます。"
    ws.Range("A4").Value = "［列名］＝入力欄　［検索］＝データを選ぶ　［一覧:子テーブル］＝関連データの一覧　［追加:子テーブル］［保存］［新規］［削除］［前へ］［次へ］［閉じる］＝ボタン　ほかの文字＝ラベル"
    ws.Range("A3:A4").Font.Size = 9
    ws.Range("A3:A4").Font.Color = RGB(110, 110, 110)
    ' B1 はほかのシートと同じく、テーブル名を入れておく場所（見た目は H1）
    ws.Range("B1").Value = t
    ws.Range("B1").Font.Color = RGB(255, 255, 255)
End Sub

Private Sub DrawDefaultLayout(ByVal ws As Worksheet, ByVal meta As Object)
    Dim y As Single, info As Variant, twoCol As Boolean, colW As Single, labW As Single, fw As Single
    Dim col As Long, x As Single, fk As Variant, token As String, cnt As Object, cmd As Variant, nFields As Long

    y = 0
    LyShape ws, "title", meta("table"), 0, y, LY_WIDTH, 28
    y = 38
    LyShape ws, "label", "検索", 0, y, 70, 20
    LyShape ws, "field", "[検索]", 76, y, 280, 20
    y = y + 32

    nFields = meta("infos").Count
    twoCol = (nFields > 8)
    labW = 90
    If twoCol Then colW = (LY_WIDTH - 12) / 2 Else colW = LY_WIDTH
    col = 0
    For Each info In meta("infos")
        If info("isLong") Then
            If col = 1 Then y = y + 26: col = 0
            LyShape ws, "label", FieldLabel(info), 0, y, labW, 20
            LyShape ws, "field", "[" & info("name") & "]", labW + 6, y, LY_WIDTH - labW - 6, 56
            y = y + 64
        Else
            x = col * (colW + 12)
            fw = colW - labW - 6
            If info("adoType") = adBoolean Then fw = 30
            If info("adoType") = adDate And fw > 140 Then fw = 140
            LyShape ws, "label", FieldLabel(info), x, y, labW, 20
            LyShape ws, "field", "[" & info("name") & "]", x + labW + 6, y, fw, 20
            If twoCol Then
                col = 1 - col
                If col = 0 Then y = y + 26
            Else
                y = y + 26
            End If
        End If
    Next
    If col = 1 Then y = y + 26
    y = y + 8

    ' 子テーブルの一覧（同じ子テーブルから 2 本以上の参照があるときは「子:列」で区別）
    Set cnt = NewDict()
    For Each fk In meta("children")
        cnt(fk("fkTable")) = cnt(fk("fkTable")) + 1
    Next
    For Each fk In meta("children")
        token = fk("fkTable")
        If cnt(fk("fkTable")) > 1 Then token = token & ":" & fk("fkCol")
        LyShape ws, "label", "■ " & token, 0, y, 260, 20
        ws.Shapes(ws.Shapes.Count).TextFrame2.TextRange.Font.Bold = msoTrue
        LyShape ws, "button", "[追加:" & token & "]", LY_WIDTH - 110, y, 110, 20
        y = y + 24
        LyShape ws, "list", "[一覧:" & token & "]", 0, y, LY_WIDTH, 110
        y = y + 120
    Next

    x = 0
    For Each cmd In Array("前へ", "次へ", "新規", "保存", "削除", "閉じる")
        LyShape ws, "button", "[" & cmd & "]", x, y, 82, 26
        If cmd = "削除" Then ws.Shapes(ws.Shapes.Count).Fill.ForeColor.RGB = CLR_BUTTON_DANGER
        If cmd = "閉じる" Or cmd = "前へ" Or cmd = "次へ" Then ws.Shapes(ws.Shapes.Count).Fill.ForeColor.RGB = RGB(110, 110, 110)
        x = x + 91
    Next
End Sub

Private Function FieldLabel(ByVal info As Object) As String
    FieldLabel = info("name")
    If Not info("nullable") And Not info("hasDefault") And Not info("autoinc") And info("adoType") <> adBoolean Then
        FieldLabel = FieldLabel & " *"
    End If
End Function

' レイアウト用の図形を置く（x, y はキャンバスの左上からの位置）
Private Function LyShape(ByVal ws As Worksheet, ByVal kind As String, ByVal text As String, _
                         ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single) As Shape
    Dim shp As Shape, ox As Single, oy As Single
    ox = ws.Cells(LY_CANVAS_ROW, 2).Left
    oy = ws.Cells(LY_CANVAS_ROW, 2).Top + 6
    Set shp = ws.Shapes.AddShape(IIf(kind = "button", 5, 1), ox + x, oy + y, w, h)
    shp.Name = "ly_" & ws.Shapes.Count
    shp.Placement = xlFreeFloating
    With shp.TextFrame2
        .MarginLeft = 3: .MarginRight = 3: .MarginTop = 1: .MarginBottom = 1
        .WordWrap = msoTrue
        .VerticalAnchor = IIf(kind = "list", 1, 3)   ' 1 = 上, 3 = 中央
        .TextRange.Text = text
        .TextRange.Font.Size = 9
        .TextRange.Font.NameFarEast = "Meiryo UI"
        .TextRange.Font.Name = "Meiryo UI"
        .TextRange.ParagraphFormat.Alignment = IIf(kind = "button", 2, 1)  ' 2 = 中央, 1 = 左
    End With
    Select Case kind
        Case "title"
            shp.Fill.ForeColor.RGB = CLR_HEADER
            shp.Line.Visible = msoFalse
            shp.TextFrame2.TextRange.Font.Size = 13
            shp.TextFrame2.TextRange.Font.Bold = msoTrue
            shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        Case "label"
            shp.Fill.Visible = msoFalse
            shp.Line.Visible = msoFalse
            shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(64, 64, 64)
        Case "field"
            shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
            shp.Line.ForeColor.RGB = RGB(166, 166, 166)
            shp.Line.Weight = 0.75
            shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
        Case "list"
            shp.Fill.ForeColor.RGB = RGB(255, 255, 255)
            shp.Line.ForeColor.RGB = RGB(166, 166, 166)
            shp.Line.Weight = 0.75
            shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(0, 0, 0)
        Case "button"
            shp.Fill.ForeColor.RGB = CLR_BUTTON
            shp.Line.Visible = msoFalse
            shp.TextFrame2.TextRange.Font.Bold = msoTrue
            shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    End Select
    Set LyShape = shp
End Function

'==============================================================================
' レイアウトを読む
'   戻り値 Dictionary: items(Collection), width, height
'   item: kind(token/label/box), token, text, x, y, w, h, size, bold, color, fill(-1=なし), align, name
'==============================================================================
Public Function ReadLayout(ByVal ws As Worksheet) As Object
    Dim lay As Object, items As New Collection, i As Long, it As Variant, top0 As Single
    Dim minX As Single, minY As Single, maxR As Single, maxB As Single

    top0 = ws.Rows(LY_CANVAS_ROW).Top - 1
    For i = 1 To ws.Shapes.Count
        CollectShape ws.Shapes(i), items, top0
    Next
    minX = 1E+30: minY = 1E+30
    For Each it In items
        If it("x") < minX Then minX = it("x")
        If it("y") < minY Then minY = it("y")
    Next
    For Each it In items
        it("x") = it("x") - minX + 8
        it("y") = it("y") - minY + 8
        If it("x") + it("w") > maxR Then maxR = it("x") + it("w")
        If it("y") + it("h") > maxB Then maxB = it("y") + it("h")
    Next
    Set lay = NewDict()
    Set lay("items") = items
    lay("width") = maxR + 8
    lay("height") = maxB + 8
    Set ReadLayout = lay
End Function

Private Sub CollectShape(ByVal shp As Shape, ByVal items As Collection, ByVal top0 As Single)
    Dim it As Object, g As Shape, text As String, t As String, hasText As Boolean
    If shp.Name Like "btn_*" Then Exit Sub
    If shp.Type = 4 Then Exit Sub                 ' コメント
    If shp.Type = 8 Then Exit Sub                 ' フォームコントロール（入力規則のプルダウンなど）
    If shp.Type = 6 Then                          ' グループ
        For Each g In shp.GroupItems
            CollectShape g, items, top0
        Next
        Exit Sub
    End If
    If shp.Top < top0 Then Exit Sub

    Set it = NewDict()
    it("name") = shp.Name
    it("x") = shp.Left: it("y") = shp.Top: it("w") = shp.Width: it("h") = shp.Height
    it("size") = 9: it("bold") = False: it("color") = 0: it("align") = 1: it("fill") = -1
    On Error Resume Next
    hasText = shp.TextFrame2.HasText
    If hasText Then
        text = shp.TextFrame2.TextRange.Text
        it("size") = shp.TextFrame2.TextRange.Font.Size
        it("bold") = (shp.TextFrame2.TextRange.Font.Bold = msoTrue)
        it("color") = shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB
        it("align") = shp.TextFrame2.TextRange.ParagraphFormat.Alignment
    End If
    If shp.Fill.Visible = msoTrue Then it("fill") = shp.Fill.ForeColor.RGB
    On Error GoTo 0
    If it("size") <= 0 Or it("size") > 72 Then it("size") = 9

    text = Replace(Replace(text, Chr$(11), vbCr), vbCrLf, vbCr)
    t = Trim$(text)
    If Left$(t, 1) = "[" And Right$(t, 1) = "]" And InStr(t, vbCr) = 0 And Len(t) > 2 Then
        it("kind") = "token"
        it("token") = Trim$(Mid$(t, 2, Len(t) - 2))
    ElseIf Len(t) > 0 Then
        it("kind") = "label"
        it("text") = Replace(text, vbCr, vbCrLf)
    ElseIf it("fill") >= 0 Then
        it("kind") = "box"
    Else
        Exit Sub
    End If
    items.Add it
End Sub

'==============================================================================
' ボタン
'==============================================================================
Public Sub Excess_OpenFormFromLayout()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If Not IsLayoutSheet(ws) Then Notify "画面レイアウトのシート（L_ で始まるシート）で押してください。", vbExclamation: Exit Sub
    OpenRecordForm CStr(ws.Range("B1").Value), Empty, Nothing, True
End Sub

Public Sub Excess_ResetLayout()
    Dim ws As Worksheet, cn As Object
    On Error GoTo EH
    Set ws = ActiveSheet
    If Not IsLayoutSheet(ws) Then Notify "画面レイアウトのシート（L_ で始まるシート）で押してください。", vbExclamation: Exit Sub
    If Ask("図形の配置を既定に戻します。動かした図形や足した図形はなくなります。よろしいですか？", _
           vbOKCancel Or vbDefaultButton2, vbOK) <> vbOK Then Exit Sub
    If Not RequireDb() Then Exit Sub
    BeginBusy
    Set cn = OpenConn()
    CreateLayoutSheet cn, CStr(ws.Range("B1").Value), True
    CloseConn cn
    EndBusy
    Exit Sub
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    CloseConn cn
    Notify "エラーが起きました。" & vbCrLf & ehMsg, vbCritical
End Sub
