Attribute VB_Name = "modSchema"
'==============================================================================
' Excess - 列の定義（型・サイズ・主キー・必須・インデックス・既定値・参照先・説明）
'
'   列の定義は Dictionary で表す:
'     orig      DB での今の列名（新しく足す列は空）
'     name      列名
'     type      データ型（TYPE_LIST の日本語）
'     sizeText  サイズの書き方（テキスト=文字数、10進数=「精度,小数桁」）
'     size, scale, pk, req, unique, index, default, ref, desc
'     pos       メッセージに出す場所（「C 列」など）
'==============================================================================
Option Explicit

Public Const TYPE_LIST As String = "テキスト,長いテキスト,長整数,整数,バイト,倍精度,単精度,通貨,10進数,日付/時刻,Yes/No,オートナンバー,GUID"
Public Const IDX_ON As String = "あり"
Public Const IDX_UNIQUE As String = "一意"
Public Const IDX_LIST As String = "あり,一意"

'==============================================================================
' 列の定義を作る・確かめる
'==============================================================================
Public Function NewColDef(ByVal name As String, ByVal typ As String, ByVal sizeText As String, _
                          ByVal pk As Boolean, ByVal req As Boolean, ByVal idxText As String, _
                          ByVal dflt As String, ByVal ref As String, ByVal desc As String) As Object
    Dim col As Object
    Set col = NewDict()
    col("orig") = ""
    col("name") = Trim$(name)
    col("type") = Trim$(typ)
    col("sizeText") = Trim$(sizeText)
    col("size") = 0
    col("scale") = 0
    col("pk") = pk
    col("req") = req
    idxText = Trim$(idxText)
    col("unique") = (idxText = IDX_UNIQUE)
    col("index") = (idxText = IDX_ON Or idxText = "○")
    col("idxText") = idxText
    col("default") = Trim$(dflt)
    col("ref") = Trim$(ref)
    col("soft") = False               ' 参照先がリンクのテーブル（制約なしの参照）
    col("desc") = Trim$(desc)
    col("pos") = ""
    col("unsupported") = False
    Set NewColDef = col
End Function

' 1 列ぶんを確かめて size / scale を決める。問題があれば理由を返す（なければ空文字）
Public Function CheckColDef(ByVal col As Object) As String
    Dim p As String, typ As String, st As String, a() As String
    p = NameProblem(col("name"))
    If Len(p) > 0 Then CheckColDef = "列名: " & p: Exit Function
    typ = col("type")
    If InStr("," & TYPE_LIST & ",", "," & typ & ",") = 0 Or Len(typ) = 0 Then
        CheckColDef = "データ型「" & typ & "」は使えません（一覧から選んでください）": Exit Function
    End If
    If Len(col("idxText")) > 0 And Not col("unique") And Not col("index") Then
        CheckColDef = "インデックスは「" & IDX_ON & "」か「" & IDX_UNIQUE & "」です": Exit Function
    End If
    st = Replace(Replace(col("sizeText"), "，", ","), " ", "")
    Select Case typ
        Case "テキスト"
            If Len(st) = 0 Then
                col("size") = 255
            ElseIf Not IsWholeNumber(st, 1, 255) Then
                CheckColDef = "テキストのサイズは 1～255 で指定してください": Exit Function
            Else
                col("size") = CLng(st)
            End If
        Case "10進数"
            col("size") = 18
            If Len(st) > 0 Then
                a = Split(st, ",")
                If UBound(a) > 1 Then CheckColDef = "10進数のサイズは「精度,小数桁」で書いてください（例: 18,2）": Exit Function
                If Not IsWholeNumber(a(0), 1, 28) Then CheckColDef = "10進数の精度は 1～28 で指定してください": Exit Function
                col("size") = CLng(a(0))
                If UBound(a) = 1 Then
                    If Not IsWholeNumber(a(1), 0, col("size")) Then CheckColDef = "10進数の小数桁は 0～精度 で指定してください": Exit Function
                    col("scale") = CLng(a(1))
                End If
            End If
        Case "長いテキスト"
            If col("pk") Or col("unique") Or col("index") Then CheckColDef = "長いテキストは主キー・インデックスにできません": Exit Function
    End Select
    If Len(col("ref")) > 0 Then
        If UBound(Split(col("ref"), ".")) <> 1 Then CheckColDef = "参照先は「テーブル名.列名」の形で書いてください": Exit Function
    End If
End Function

Private Function IsWholeNumber(ByVal v As Variant, ByVal lo As Long, ByVal hi As Long) As Boolean
    If Not IsNumeric(v) Then Exit Function
    If CDbl(v) <> Int(CDbl(v)) Then Exit Function
    IsWholeNumber = (CDbl(v) >= lo And CDbl(v) <= hi)
End Function

' シートに出すサイズの書き方
Public Function SizeTextOf(ByVal col As Object) As String
    Select Case col("type")
        Case "テキスト": SizeTextOf = CStr(col("size"))
        Case "10進数": SizeTextOf = col("size") & "," & col("scale")
    End Select
End Function

Public Function IdxTextOf(ByVal col As Object) As String
    If col("pk") Then Exit Function
    If col("unique") Then
        IdxTextOf = IDX_UNIQUE
    ElseIf col("index") Then
        IdxTextOf = IDX_ON
    End If
End Function

' 必須かどうか（主キー・オートナンバー・Yes/No は「必須」と書かなくてよい）
Public Function ReqOf(ByVal col As Object) As Boolean
    If col("pk") Then Exit Function
    If col("type") = "オートナンバー" Or col("type") = "Yes/No" Then Exit Function
    ReqOf = col("req")
End Function

' 変わったかどうかを比べるための文字列
Public Function DefSig(ByVal col As Object, ByVal part As String) As String
    Select Case part
        Case "type": DefSig = col("type") & "(" & SizeTextOf(col) & ")"
        Case "req": DefSig = CStr(ReqOf(col))
        Case "idx": DefSig = IdxTextOf(col)
        Case "default": DefSig = col("default")
        Case "ref": DefSig = LCase$(Replace(col("ref"), " ", ""))
        Case "desc": DefSig = col("desc")
    End Select
End Function

'==============================================================================
' DB から 1 テーブルぶんの列の定義を読む
'==============================================================================
Public Function DbTableDef(ByVal cn As Object, ByVal t As String) As Collection
    Dim c As New Collection, infos As Collection, info As Variant, col As Object, typ As String
    Dim idx As Object, fkMap As Object, fkNames As Object, fk As Variant, ix As Variant, softSet As Object

    Set fkMap = NewDict(): Set fkNames = NewDict(): Set softSet = NewDict()
    For Each fk In GetForeignKeys(cn)
        If StrComp(fk("fkTable"), t, vbTextCompare) = 0 Then
            fkMap(fk("fkCol")) = fk("pkTable") & "." & fk("pkCol")
            fkNames(fk("name")) = True
        End If
    Next
    For Each fk In GetSoftRefs(cn)
        If StrComp(fk("fkTable"), t, vbTextCompare) = 0 Then
            fkMap(fk("fkCol")) = fk("pkTable") & "." & fk("pkCol")
            softSet(fk("fkCol")) = True
        End If
    Next
    ' 1 列だけのインデックス（主キーとリレーション用のものは除く）
    Set idx = NewDict()
    For Each ix In GetIndexes(cn, t)
        If Not ix("primary") And Not fkNames.Exists(ix("name")) And ix("cols").Count = 1 Then
            If ix("unique") Then
                idx(ix("cols")(1)) = IDX_UNIQUE
            ElseIf Not idx.Exists(ix("cols")(1)) Then
                idx(ix("cols")(1)) = IDX_ON
            End If
        End If
    Next

    Set infos = GetColumnInfos(cn, t)
    For Each info In infos
        typ = TypeLabelFromInfo(info)
        Set col = NewColDef(info("name"), typ, "", info("pk"), _
                            Not info("nullable") And Not info("pk") And typ <> "Yes/No" And typ <> "オートナンバー", _
                            "", IIf(info("hasDefault"), info("default"), ""), "", info("desc"))
        col("orig") = info("name")
        If Left$(typ, 1) = "(" Then col("unsupported") = True
        Select Case typ
            Case "テキスト": col("size") = info("size")
            Case "10進数": col("size") = info("precision"): col("scale") = info("scale")
        End Select
        If idx.Exists(info("name")) Then
            col("unique") = (idx(info("name")) = IDX_UNIQUE)
            col("index") = (idx(info("name")) = IDX_ON)
        End If
        If fkMap.Exists(info("name")) Then col("ref") = fkMap(info("name"))
        col("soft") = softSet.Exists(info("name"))
        c.Add col
    Next
    Set DbTableDef = c
End Function

'==============================================================================
' まとめてテーブルを作る（サンプルから使う）
'   rows: Array(テーブル名, 列名, データ型, サイズ, 主キー, 必須, インデックス, 既定値, 参照先, 説明)
'         テーブル名が空の行は上のテーブルの続き
'==============================================================================
Public Function ParseTableRows(ByVal rows As Collection, ByRef errs As Collection) As Object
    Dim defs As Object, r As Variant, cur As String, col As Object, e As String, i As Long
    Set defs = NewDict()
    For Each r In rows
        i = i + 1
        If Len(CStr(r(0))) > 0 Then cur = CStr(r(0))
        Set col = NewColDef(CStr(r(1)), CStr(r(2)), CStr(r(3)), IsFlag(r(4)), IsFlag(r(5)), CStr(r(6)), CStr(r(7)), CStr(r(8)), CStr(r(9)))
        e = CheckColDef(col)
        If Len(e) > 0 Then
            errs.Add cur & "." & col("name") & ": " & e
        Else
            If Not defs.Exists(cur) Then defs.Add cur, New Collection
            defs(cur).Add col
        End If
    Next
    Set ParseTableRows = defs
End Function

' テーブル → 列の定義 の Dictionary からテーブルを作る。失敗したらエラーにする
Public Sub CreateTablesCore(ByVal cn As Object, ByVal defs As Object)
    Dim t As Variant, s As Variant, warnings As New Collection
    For Each t In defs.Keys
        ExecSql cn, BuildCreateSql(CStr(t), defs(t))
        For Each s In BuildIndexSqls(CStr(t), defs(t))
            ExecSql cn, s
        Next
    Next
    For Each t In defs.Keys
        For Each s In BuildFkSqls(CStr(t), defs(t))
            ExecSql cn, s
        Next
    Next
    For Each t In defs.Keys
        ApplyDescriptions cn, CStr(t), defs(t), warnings
    Next
End Sub

' ID（オートナンバーの主キー）だけの新しいテーブルを作る
Public Sub CreateEmptyTable(ByVal cn As Object, ByVal t As String)
    ExecSql cn, "CREATE TABLE " & Q(t) & " ([ID] COUNTER NOT NULL, CONSTRAINT " & Q(Left$("PK_" & t, 64)) & " PRIMARY KEY ([ID]))"
End Sub

'==============================================================================
' SQL を組み立てる
'==============================================================================
Public Function BuildCreateSql(ByVal t As String, ByVal cols As Collection) As String
    Dim col As Variant, parts As New Collection, pkCols As New Collection
    For Each col In cols
        parts.Add ColumnDdl(col)
        If col("pk") Then pkCols.Add Q(col("name"))
    Next
    If pkCols.Count > 0 Then parts.Add "CONSTRAINT " & Q(Left$("PK_" & t, 64)) & " PRIMARY KEY (" & JoinCollection(pkCols, ", ") & ")"
    BuildCreateSql = "CREATE TABLE " & Q(t) & " (" & JoinCollection(parts, ", ") & ")"
End Function

' 「[列名] 型 NOT NULL DEFAULT 値」
Public Function ColumnDdl(ByVal col As Object) As String
    Dim s As String
    s = Q(col("name")) & " " & DdlType(col)
    If col("req") Or col("pk") Or col("type") = "オートナンバー" Then s = s & " NOT NULL"
    If Len(col("default")) > 0 And col("type") <> "オートナンバー" Then s = s & " DEFAULT " & DefaultSql(col)
    ColumnDdl = s
End Function

Public Function PkSql(ByVal t As String, ByVal cols As Collection) As String
    Dim col As Variant, pkCols As New Collection
    For Each col In cols
        If col("pk") Then pkCols.Add Q(col("name"))
    Next
    If pkCols.Count > 0 Then PkSql = "ALTER TABLE " & Q(t) & " ADD CONSTRAINT " & Q(Left$("PK_" & t, 64)) & " PRIMARY KEY (" & JoinCollection(pkCols, ", ") & ")"
End Function

Public Function IndexSql(ByVal t As String, ByVal col As Object) As String
    If col("unique") And Not col("pk") Then
        IndexSql = "CREATE UNIQUE INDEX " & Q(Left$("UQ_" & t & "_" & col("name"), 64)) & " ON " & Q(t) & " (" & Q(col("name")) & ")"
    ElseIf col("index") And Not col("pk") Then
        IndexSql = "CREATE INDEX " & Q(Left$("IX_" & t & "_" & col("name"), 64)) & " ON " & Q(t) & " (" & Q(col("name")) & ")"
    End If
End Function

Public Function FkSql(ByVal t As String, ByVal col As Object) As String
    Dim a() As String
    If Len(col("ref")) = 0 Or col("soft") Then Exit Function   ' リンクのテーブルへの参照は制約にしない
    a = Split(col("ref"), ".")
    FkSql = "ALTER TABLE " & Q(t) & " ADD CONSTRAINT " & Q(Left$("FK_" & t & "_" & col("name"), 64)) & _
            " FOREIGN KEY (" & Q(col("name")) & ") REFERENCES " & Q(Trim$(a(0))) & " (" & Q(Trim$(a(1))) & ")"
End Function

Public Function BuildIndexSqls(ByVal t As String, ByVal cols As Collection) As Collection
    Dim col As Variant, c As New Collection, s As String
    For Each col In cols
        s = IndexSql(t, col)
        If Len(s) > 0 Then c.Add s
    Next
    Set BuildIndexSqls = c
End Function

Public Function BuildFkSqls(ByVal t As String, ByVal cols As Collection) As Collection
    Dim col As Variant, c As New Collection, s As String
    For Each col In cols
        s = FkSql(t, col)
        If Len(s) > 0 Then c.Add s
    Next
    Set BuildFkSqls = c
End Function

Public Function DdlType(ByVal col As Object) As String
    Select Case col("type")
        Case "テキスト": DdlType = "TEXT(" & col("size") & ")"
        Case "長いテキスト": DdlType = "LONGTEXT"
        Case "長整数": DdlType = "LONG"
        Case "整数": DdlType = "SHORT"
        Case "バイト": DdlType = "BYTE"
        Case "倍精度": DdlType = "DOUBLE"
        Case "単精度": DdlType = "SINGLE"
        Case "通貨": DdlType = "CURRENCY"
        Case "10進数": DdlType = "DECIMAL(" & col("size") & "," & col("scale") & ")"
        Case "日付/時刻": DdlType = "DATETIME"
        Case "Yes/No": DdlType = "YESNO"
        Case "オートナンバー": DdlType = "COUNTER"
        Case "GUID": DdlType = "GUID"
    End Select
End Function

' 既定値を SQL に書ける形にする
Public Function DefaultSql(ByVal col As Object) As String
    Dim d As String, f As String
    d = col("default")
    f = Left$(d, 1)
    Select Case col("type")
        Case "テキスト", "長いテキスト", "GUID"
            If f = "'" Or f = """" Or f = "=" Then
                DefaultSql = d
            Else
                DefaultSql = SqlStr(d)
            End If
        Case "Yes/No"
            If IsFlag(d) And LCase$(d) <> "true" Then d = "True"
            If Not IsFlag(d) Then d = "False"
            DefaultSql = d
        Case "日付/時刻"
            If f <> "#" And InStr(d, "(") = 0 And IsDate(d) Then
                DefaultSql = "#" & Format$(CDate(d), "yyyy/mm/dd hh:nn:ss") & "#"
            Else
                DefaultSql = d
            End If
        Case Else
            DefaultSql = d
    End Select
    If Left$(DefaultSql, 1) = "=" Then DefaultSql = Mid$(DefaultSql, 2)
End Function

' フィールドの説明を ADOX で入れる（onlyNames を渡したらその列だけ）
Public Sub ApplyDescriptions(ByVal cn As Object, ByVal t As String, ByVal cols As Collection, _
                             ByVal warnings As Collection, Optional ByVal onlyNames As Object = Nothing)
    Dim cat As Object, col As Variant, doIt As Boolean
    For Each col In cols
        If onlyNames Is Nothing Then
            doIt = (Len(col("desc")) > 0)
        Else
            doIt = onlyNames.Exists(col("name"))
        End If
        If doIt Then
            If cat Is Nothing Then
                Set cat = CreateObject("ADOX.Catalog")
                Set cat.ActiveConnection = cn
            End If
            On Error Resume Next
            cat.Tables(t).Columns(col("name")).Properties("Description").Value = col("desc")
            If Err.Number <> 0 Then warnings.Add "説明を入れられませんでした（" & t & "." & col("name") & "）: " & Err.Description
            Err.Clear
            On Error GoTo 0
        End If
    Next
End Sub
