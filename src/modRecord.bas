Attribute VB_Name = "modRecord"
'==============================================================================
' Excess - 1 件ずつのデータの読み書き（フォーム画面から使う）
'   主キーが 1 列のテーブルだけを扱う
'==============================================================================
Option Explicit

Public Const LIST_SEP As String = " : "
Private Const LOOKUP_MAX As Long = 5000
Private Const CHILD_MAX As Long = 500

'------------------------------------------------------------------------------
' テーブルの情報（Dictionary）
'   table, pk, pkInfo, infos(Collection), byName(Dictionary),
'   parents(列名 → 外部キー), children(Collection of 外部キー), display
'------------------------------------------------------------------------------
Public Function GetTableMeta(ByVal cn As Object, ByVal t As String) As Object
    Dim m As Object, pks As Collection, fk As Variant, info As Variant, byName As Object
    Dim parents As Object, children As New Collection, x As Variant, found As Boolean

    For Each x In GetTableNames(cn)
        If StrComp(x, t, vbTextCompare) = 0 Then t = x: found = True
    Next
    If Not found Then Err.Raise vbObjectError + 4001, "Excess", "テーブル「" & t & "」が DB にありません。"
    Set pks = GetPrimaryKeyCols(cn, t)
    If pks.Count <> 1 Then Err.Raise vbObjectError + 4002, "Excess", _
        "画面を作れるのは、主キーが 1 列のテーブルだけです（「" & t & "」の主キーは " & pks.Count & " 列）。"

    Set m = NewDict()
    m("table") = t
    m("pk") = pks(1)
    Set m("infos") = GetColumnInfos(cn, t)
    Set byName = NewDict()
    For Each info In m("infos")
        Set byName(info("name")) = info
    Next
    Set m("byName") = byName
    Set m("pkInfo") = byName(m("pk"))
    Set parents = NewDict()
    For Each fk In GetRelations(cn)
        If StrComp(fk("fkTable"), t, vbTextCompare) = 0 Then Set parents(fk("fkCol")) = fk
        If StrComp(fk("pkTable"), t, vbTextCompare) = 0 Then children.Add fk
    Next
    Set m("parents") = parents
    Set m("children") = children
    m("display") = DisplayColumn(m("infos"), m("pk"))
    Set GetTableMeta = m
End Function

' 一覧で「キー : 表示」の表示に使う列（主キー以外で最初の短いテキスト列）
Public Function DisplayColumn(ByVal infos As Collection, ByVal pk As String) As String
    Dim info As Variant
    For Each info In infos
        If Not info("pk") And Not info("isLong") Then
            If info("adoType") = adVarWChar Or info("adoType") = adWChar Then DisplayColumn = info("name"): Exit Function
        End If
    Next
    DisplayColumn = pk
End Function

Private Function OrderColumn(ByVal infos As Collection, ByVal pk As String) As String
    Dim info As Variant, nm As Variant
    For Each nm In Array("並び順", "表示順", "順番")
        For Each info In infos
            If StrComp(info("name"), nm, vbTextCompare) = 0 Then OrderColumn = info("name"): Exit Function
        Next
    Next
    OrderColumn = pk
End Function

'------------------------------------------------------------------------------
' 参照先の候補（「キー : 表示」の Collection）。map にはキー文字 → 候補の文字を入れる
'------------------------------------------------------------------------------
Public Function LookupItems(ByVal cn As Object, ByVal t As String, ByRef map As Object) As Collection
    Dim pks As Collection
    Set pks = GetPrimaryKeyCols(cn, t)
    If pks.Count <> 1 Then
        Set map = NewDict()
        Set LookupItems = New Collection
        Exit Function
    End If
    Set LookupItems = LookupItemsBy(cn, t, pks(1), map)
End Function

' 列 keyCol の値を「キー : 表示」にした候補（主キーでない、一意のインデックスの列でもよい）
Public Function LookupItemsBy(ByVal cn As Object, ByVal t As String, ByVal keyCol As String, ByRef map As Object) As Collection
    Dim c As New Collection, infos As Collection, info As Variant, disp As String, ord As String
    Dim rs As Object, s As String, sql As String
    Set map = NewDict()
    Set LookupItemsBy = c
    Set infos = GetColumnInfos(cn, t)
    For Each info In infos
        If StrComp(info("name"), keyCol, vbTextCompare) = 0 Then keyCol = info("name")
    Next
    disp = DisplayColumn(infos, keyCol)
    If StrComp(disp, keyCol, vbTextCompare) = 0 Then disp = keyCol
    ord = OrderColumn(infos, keyCol)
    sql = "SELECT TOP " & LOOKUP_MAX & " " & Q(keyCol)
    If disp <> keyCol Then sql = sql & ", " & Q(disp)
    sql = sql & " FROM " & Q(t) & " WHERE " & Q(keyCol) & " IS NOT NULL ORDER BY " & Q(ord)
    If ord <> keyCol Then sql = sql & ", " & Q(keyCol)
    Set rs = cn.Execute(sql)
    Do Until rs.EOF
        s = KeyText(rs.Fields(0).Value)
        If disp <> keyCol Then
            If Not IsNull(rs.Fields(1).Value) Then s = s & LIST_SEP & rs.Fields(1).Value
        End If
        c.Add s
        map(KeyText(rs.Fields(0).Value)) = s
        rs.MoveNext
    Loop
    rs.Close
End Function

Public Function KeyText(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        KeyText = Format$(v, "yyyy/mm/dd hh:nn:ss")
    Else
        KeyText = CStr(v)
    End If
End Function

' 「キー : 表示」からキーの部分を取り出す
Public Function ParseKeyText(ByVal s As String) As String
    Dim p As Long
    p = InStr(s, LIST_SEP)
    If p > 0 Then s = Left$(s, p - 1)
    ParseKeyText = Trim$(s)
End Function

' キーの文字を主キーの型の値にする
Public Function ToKey(ByVal meta As Object, ByVal kt As String, ByRef emsg As String) As Variant
    kt = ParseKeyText(kt)
    If Len(kt) = 0 Then emsg = "キーが空です": Exit Function
    ToKey = ConvertValue(meta("pkInfo"), kt, emsg)
End Function

'------------------------------------------------------------------------------
' パラメータ付きで実行する
'------------------------------------------------------------------------------
Public Function OpenWithParam(ByVal cn As Object, ByVal sql As String, ByVal info As Object, ByVal v As Variant) As Object
    Dim cmd As Object
    Set cmd = NewCommand(cn, sql)
    AddParam cmd, info
    SetParam cmd.Parameters(0), info, v
    Set OpenWithParam = cmd.Execute
End Function

Public Sub ExecParams(ByVal cn As Object, ByVal sql As String, ByVal infs As Collection, ByVal vals As Collection)
    Dim cmd As Object, i As Long
    Set cmd = NewCommand(cn, sql)
    For i = 1 To infs.Count
        AddParam cmd, infs(i)
    Next
    For i = 1 To infs.Count
        SetParam cmd.Parameters(i - 1), infs(i), vals(i)
    Next
    cmd.Execute , , adExecuteNoRecords
    WriteLog "SQL", sql
End Sub

'------------------------------------------------------------------------------
' 読む・動く
'------------------------------------------------------------------------------
' 1 件読む。列名 → 値 の Dictionary（なければ Nothing）
Public Function LoadRecord(ByVal cn As Object, ByVal meta As Object, ByVal key As Variant) As Object
    Dim rs As Object, d As Object, info As Variant
    Set rs = OpenWithParam(cn, "SELECT * FROM " & Q(meta("table")) & " WHERE " & Q(meta("pk")) & " = ?", meta("pkInfo"), key)
    If Not rs.EOF Then
        Set d = NewDict()
        For Each info In meta("infos")
            d(info("name")) = rs.Fields(info("name")).Value
        Next
        Set LoadRecord = d
    End If
    rs.Close
End Function

' 主キーの順で次（forward）／前のキー。key が Empty なら最初／最後。なければ Empty
Public Function NeighborKey(ByVal cn As Object, ByVal meta As Object, ByVal key As Variant, ByVal forward As Boolean) As Variant
    Dim rs As Object, pk As String, t As String
    pk = Q(meta("pk")): t = Q(meta("table"))
    If IsEmpty(key) Then
        Set rs = cn.Execute("SELECT TOP 1 " & pk & " FROM " & t & " ORDER BY " & pk & IIf(forward, "", " DESC"))
    ElseIf forward Then
        Set rs = OpenWithParam(cn, "SELECT TOP 1 " & pk & " FROM " & t & " WHERE " & pk & " > ? ORDER BY " & pk, meta("pkInfo"), key)
    Else
        Set rs = OpenWithParam(cn, "SELECT TOP 1 " & pk & " FROM " & t & " WHERE " & pk & " < ? ORDER BY " & pk & " DESC", meta("pkInfo"), key)
    End If
    If Not rs.EOF Then NeighborKey = rs.Fields(0).Value
    rs.Close
End Function

'------------------------------------------------------------------------------
' 保存。values: 列名 → 入力値（文字・数値・True/False・Null・Empty）
'   origKey が Empty なら新しく追加して、そのキーを返す。だめなら errs と badCols に入れて Empty
'------------------------------------------------------------------------------
Public Function SaveRecord(ByVal cn As Object, ByVal meta As Object, ByVal origKey As Variant, ByVal values As Object, _
                           ByRef errs As Collection, ByRef badCols As Collection) As Variant
    Dim isNew As Boolean, info As Variant, nm As String, raw As Variant, cv As Variant, emsg As String
    Dim cols As New Collection, infs As New Collection, vals As New Collection, sets As New Collection
    Dim i As Long, sql As String, newKey As Variant, rs As Object, marks As New Collection

    isNew = IsEmpty(origKey)
    For Each info In meta("infos")
        nm = info("name")
        If Not values.Exists(nm) Then
            If isNew And Not info("nullable") And Not info("hasDefault") And Not info("autoinc") And info("adoType") <> adBoolean Then
                errs.Add nm & ": 必須の列ですが、画面に入力欄がありません"
                badCols.Add nm
            End If
            GoTo NextCol
        End If
        If info("autoinc") Then GoTo NextCol
        If info("pk") And Not isNew Then GoTo NextCol
        raw = values(nm)
        If IsBlankValue(raw) Then
            If isNew Then
                If Not info("nullable") And Not info("hasDefault") And info("adoType") <> adBoolean Then
                    errs.Add nm & ": 必須です"
                    badCols.Add nm
                End If
            ElseIf Not info("nullable") Then
                errs.Add nm & ": 必須です"
                badCols.Add nm
            Else
                cols.Add nm: infs.Add info: vals.Add Null
            End If
        Else
            If meta("parents").Exists(nm) And VarType(raw) = vbString Then raw = ParseKeyText(raw)
            emsg = ""
            cv = ConvertValue(info, raw, emsg)
            If Len(emsg) > 0 Then
                errs.Add nm & ": " & emsg
                badCols.Add nm
            Else
                cols.Add nm: infs.Add info: vals.Add cv
                If info("pk") Then newKey = cv
            End If
        End If
NextCol:
    Next
    If errs.Count > 0 Then Exit Function

    If isNew Then
        If cols.Count = 0 Then errs.Add "入力がありません": Exit Function
        For i = 1 To cols.Count
            sets.Add Q(cols(i))
            marks.Add "?"
        Next
        sql = "INSERT INTO " & Q(meta("table")) & " (" & JoinCollection(sets, ", ") & ") VALUES (" & JoinCollection(marks, ", ") & ")"
        ExecParams cn, sql, infs, vals
        If meta("pkInfo")("autoinc") Then
            Set rs = cn.Execute("SELECT @@IDENTITY")
            newKey = rs.Fields(0).Value
            rs.Close
        End If
        SaveRecord = newKey
    Else
        If cols.Count > 0 Then
            For i = 1 To cols.Count
                sets.Add Q(cols(i)) & " = ?"
            Next
            infs.Add meta("pkInfo"): vals.Add origKey
            sql = "UPDATE " & Q(meta("table")) & " SET " & JoinCollection(sets, ", ") & " WHERE " & Q(meta("pk")) & " = ?"
            ExecParams cn, sql, infs, vals
        End If
        SaveRecord = origKey
    End If
End Function

Public Sub DeleteRecord(ByVal cn As Object, ByVal meta As Object, ByVal key As Variant)
    Dim infs As New Collection, vals As New Collection
    infs.Add meta("pkInfo"): vals.Add key
    ExecParams cn, "DELETE FROM " & Q(meta("table")) & " WHERE " & Q(meta("pk")) & " = ?", infs, vals
End Sub

'------------------------------------------------------------------------------
' 子の一覧（リストボックス用の 2 次元配列）
'   列 0 = 子の主キー（見えない列）、行 0 = 見出し
'------------------------------------------------------------------------------
Public Function ChildRowsArray(ByVal cn As Object, ByVal childTable As String, ByVal fkCol As String, _
                               ByVal key As Variant, ByVal maxCols As Long, ByVal maps As Object) As Variant
    Dim infos As Collection, info As Variant, pks As Collection, cpk As String, shown As New Collection
    Dim fkInfo As Object, rs As Object, arr() As Variant, n As Long, i As Long, j As Long, rows As New Collection
    Dim parents As Object, fk As Variant, m As Object, v As Variant, row() As Variant

    Set infos = GetColumnInfos(cn, childTable)
    Set pks = GetPrimaryKeyCols(cn, childTable)
    If pks.Count = 1 Then cpk = pks(1)
    Set parents = NewDict()
    For Each fk In GetRelations(cn)
        If StrComp(fk("fkTable"), childTable, vbTextCompare) = 0 And StrComp(fk("fkCol"), fkCol, vbTextCompare) <> 0 Then
            parents(fk("fkCol")) = fk("pkTable")
        End If
    Next
    For Each info In infos
        If StrComp(info("name"), fkCol, vbTextCompare) = 0 Then
            Set fkInfo = info
        ElseIf shown.Count < maxCols Then
            shown.Add info
        End If
    Next

    If Not IsEmpty(key) And Not fkInfo Is Nothing Then
        Set rs = OpenWithParam(cn, "SELECT TOP " & CHILD_MAX & " * FROM " & Q(childTable) & " WHERE " & Q(fkCol) & " = ? ORDER BY " & _
                               Q(IIf(Len(cpk) > 0, cpk, shown(1)("name"))), fkInfo, key)
        Do Until rs.EOF
            ReDim row(0 To shown.Count)
            If Len(cpk) > 0 Then row(0) = KeyText(rs.Fields(cpk).Value)
            For j = 1 To shown.Count
                v = rs.Fields(shown(j)("name")).Value
                If parents.Exists(shown(j)("name")) And Not IsNull(v) Then
                    If Not maps.Exists(parents(shown(j)("name"))) Then
                        Call LookupItems(cn, parents(shown(j)("name")), m)
                        Set maps(parents(shown(j)("name"))) = m
                    End If
                    Set m = maps(parents(shown(j)("name")))
                    If m.Exists(KeyText(v)) Then row(j) = m(KeyText(v)) Else row(j) = KeyText(v)
                Else
                    row(j) = ListText(v, shown(j))
                End If
            Next
            rows.Add row
            rs.MoveNext
        Loop
        rs.Close
    End If

    n = rows.Count
    ReDim arr(0 To n, 0 To shown.Count)
    arr(0, 0) = ""
    For j = 1 To shown.Count
        arr(0, j) = shown(j)("name")
    Next
    For i = 1 To n
        For j = 0 To shown.Count
            arr(i, j) = rows(i)(j)
        Next
    Next
    ChildRowsArray = arr
End Function

' 画面に出す文字
Public Function ValueText(ByVal v As Variant, ByVal info As Object) As String
    If IsNull(v) Or IsEmpty(v) Then Exit Function
    Select Case info("adoType")
        Case adDate
            If CDbl(v) = Int(CDbl(v)) Then ValueText = Format$(v, "yyyy/mm/dd") Else ValueText = Format$(v, "yyyy/mm/dd hh:nn")
        Case adBoolean
            ValueText = IIf(CBool(v), "○", "×")
        Case Else
            ValueText = CStr(v)
    End Select
End Function

Private Function ListText(ByVal v As Variant, ByVal info As Object) As String
    Dim s As String
    s = ValueText(v, info)
    If info("adoType") = adCurrency And Len(s) > 0 Then s = Format$(v, "#,##0")
    s = Replace(Replace(s, vbCr, ""), vbLf, " ")
    If Len(s) > 60 Then s = Left$(s, 60) & "…"
    ListText = s
End Function
