Attribute VB_Name = "modCsv"
'==============================================================================
' Excess - CSV の取り込み
'   新しいテーブルの名前を指定したとき: ID（オートナンバーの主キー）と、CSV の見出しの列でテーブルを作る。
'                                       列の型は値から推定する（長整数・倍精度・日付/時刻・テキスト・長いテキスト）
'   今あるテーブルの名前を指定したとき: 見出しの名前で列を合わせて、行を追加する
'   どちらも 1 つのトランザクションで入れ、だめな値が 1 つでもあれば何も入れない。
'   列の並びや形を整えたいときは、クエリで組んで［結果をテーブルに］で別のテーブルに保存しなおす
'==============================================================================
Option Explicit

Private Const CSV_SHOW_ERRS As Long = 10

Public Sub Excess_NavImportCsv()
    Dim p As Variant, t As String, base As String
    If Not RequireDb() Then Exit Sub
    p = Application.GetOpenFilename(FileFilter:="CSV ファイル (*.csv;*.tsv;*.txt),*.csv;*.tsv;*.txt", Title:="取り込む CSV ファイルを選ぶ")
    If VarType(p) = vbBoolean Then Exit Sub
    base = Mid$(CStr(p), InStrRev(CStr(p), "\") + 1)
    If InStrRev(base, ".") > 1 Then base = Left$(base, InStrRev(base, ".") - 1)
    t = AskName("取り込み先のテーブルの名前を入れてください。" & vbCrLf & vbCrLf & _
                "・新しい名前なら、CSV の見出しを列にしたテーブルを作ります（型は値から推定します）" & vbCrLf & _
                "・今あるテーブルの名前なら、見出しの名前で列を合わせて行を追加します", SafeColName(base))
    If Len(t) = 0 Then Exit Sub
    ImportCsvCore CStr(p), t
End Sub

' CSV を取り込む（テストからも呼ぶ）
Public Function ImportCsvCore(ByVal path As String, ByVal t As String) As Boolean
    Dim cn As Object, rows As Collection, enc As String, p As String, existing As String, v As Variant
    Dim n As Long, created As Boolean, ws As Worksheet, msg As String
    On Error GoTo EH
    If Not RequireDb() Then Exit Function
    If Not FileExists(path) Then Notify "ファイルが見つかりません。" & vbCrLf & path, vbExclamation: Exit Function
    p = NameProblem(t)
    If Len(p) > 0 Then Notify "テーブル名: " & p, vbExclamation: Exit Function
    BeginBusy
    Set rows = ReadCsvFile(path, enc)
    If rows.Count = 0 Then EndBusy: Notify "CSV が空です。" & vbCrLf & path, vbExclamation: Exit Function
    Set cn = OpenConn()
    For Each v In GetTableNames(cn)
        If StrComp(v, t, vbTextCompare) = 0 Then existing = CStr(v)
    Next
    If Len(existing) = 0 Then
        For Each v In GetViewNames(cn)
            If StrComp(v, t, vbTextCompare) = 0 Then Err.Raise vbObjectError + 4001, "Excess", "「" & t & "」は DB のクエリの名前です。別の名前にしてください。"
        Next
        If Not CanCreateTables() Then
            CloseConn cn
            EndBusy
            Denied False, "テーブルの追加（CSV から新しいテーブルを作ること）"
            Exit Function
        End If
        n = CsvToNewTable(cn, t, rows, created)
    Else
        t = existing
        n = CsvAppend(cn, t, rows)
    End If
    If n < 0 Then CloseConn cn: EndBusy: Exit Function     ' 取り消した・だめな値があった（メッセージは出してある）

    WriteLog "CSV取り込み", t & ": " & n & " 件（" & path & "、" & enc & "）"
    RefreshNavCore cn
    Set ws = GetSheet(TableSheetName(t))
    If ws Is Nothing Then OpenTableSheet cn, t
    CloseConn cn
    EndBusy
    If Not ws Is Nothing Then
        ' 開いていたシートは読み直す（データを足したので。保存していない変更があれば聞く）
        ws.Activate
        ReloadTableCore ws
    End If
    If created Then
        msg = "CSV から「" & t & "」を作り、" & n & " 件を取り込みました（文字コード: " & enc & "）。" & vbCrLf & _
              "列の並びや形を整えるときは、クエリで組んで［結果をテーブルに］で別のテーブルに保存しなおせます。"
    Else
        msg = "「" & t & "」に CSV の " & n & " 件を追加しました（文字コード: " & enc & "）。"
    End If
    Notify msg
    ImportCsvCore = True
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    EndBusy
    If created Then
        On Error GoTo -1
        On Error Resume Next
        ExecSql cn, "DROP TABLE " & Q(t)       ' 作りかけのテーブルは消す
        On Error GoTo 0
    End If
    CloseConn cn
    Notify "CSV を取り込めませんでした。" & vbCrLf & ehMsg, vbExclamation
End Function

'------------------------------------------------------------------------------
' 新しいテーブルを作って入れる。入れた件数を返す（やめたら -1）
'------------------------------------------------------------------------------
Private Function CsvToNewTable(ByVal cn As Object, ByVal t As String, ByVal rows As Collection, ByRef created As Boolean) As Long
    Dim head As Variant, names() As String, types() As String, nC As Long, i As Long, cols As New Collection, col As Object
    Dim used As Object, pkName As String, e As String, show As New Collection, infos As Collection, map() As Long, info As Variant

    head = rows(1)
    nC = UBound(head) + 1
    ReDim names(0 To nC - 1): ReDim types(0 To nC - 1)
    Set used = NewDict()
    For i = 0 To nC - 1
        names(i) = UniqueName(SafeColName(CStr(head(i))), "列" & (i + 1), used)
    Next
    ' 主キー（ID。CSV に ID があれば 取込ID）
    pkName = "ID"
    If used.Exists(LCase$(pkName)) Then pkName = UniqueName("取込ID", "取込ID", used)
    Set col = NewColDef(pkName, "オートナンバー", "", True, False, "", "", "", "CSV の取り込みで付けた番号")
    e = CheckColDef(col)
    cols.Add col
    For i = 0 To nC - 1
        types(i) = GuessType(rows, i)
        Set col = NewColDef(names(i), types(i), "", False, False, "", "", "", "")
        e = CheckColDef(col)
        If Len(e) > 0 Then Err.Raise vbObjectError + 4002, "Excess", "列「" & names(i) & "」: " & e
        cols.Add col
        show.Add names(i) & "（" & types(i) & "）"
    Next

    EndBusy
    If Ask("テーブル「" & t & "」を作り、CSV の " & (rows.Count - 1) & " 件を取り込みます。" & vbCrLf & vbCrLf & _
           "列: " & pkName & "（オートナンバー・主キー）、" & JoinCollection(show, "、", 40) & vbCrLf & vbCrLf & _
           "よろしいですか？（型は値から推定しました。あとでテーブルのシートで変えられます）", vbOKCancel, vbOK) <> vbOK Then
        CsvToNewTable = -1
        Exit Function
    End If
    BeginBusy
    ExecSql cn, BuildCreateSql(t, cols)
    created = True
    ApplyDescriptions cn, t, cols, New Collection
    WriteLog "テーブル追加", t & "（CSV から）"

    Set infos = GetColumnInfos(cn, t)
    ReDim map(0 To nC - 1)
    For i = 0 To nC - 1
        map(i) = -1
        Set info = FindInfo(infos, names(i))
        If Not info Is Nothing Then map(i) = InfoIndex(infos, info)
    Next
    CsvToNewTable = InsertCsvRows(cn, t, rows, infos, map)
    If CsvToNewTable < 0 Then
        ExecSql cn, "DROP TABLE " & Q(t)
        created = False
    End If
End Function

'------------------------------------------------------------------------------
' 今あるテーブルに足す。見出しの名前で列を合わせる。入れた件数を返す（やめたら -1）
'------------------------------------------------------------------------------
Private Function CsvAppend(ByVal cn As Object, ByVal t As String, ByVal rows As Collection) As Long
    Dim head As Variant, nC As Long, i As Long, infos As Collection, info As Object, map() As Long
    Dim missing As New Collection, show As New Collection, seen As Object
    head = rows(1)
    nC = UBound(head) + 1
    Set infos = GetColumnInfos(cn, t)
    ReDim map(0 To nC - 1)
    Set seen = NewDict()
    For i = 0 To nC - 1
        map(i) = -1
        Set info = FindInfo(infos, Trim$(CStr(head(i))))
        If info Is Nothing Then
            If Len(Trim$(CStr(head(i)))) > 0 Or ColumnHasValue(rows, i) Then missing.Add "「" & Trim$(CStr(head(i))) & "」（" & (i + 1) & " 列目）"
        ElseIf seen.Exists(LCase$(info("name"))) Then
            missing.Add "「" & info("name") & "」が 2 回あります"
        Else
            seen(LCase$(info("name"))) = True
            map(i) = InfoIndex(infos, info)
            show.Add info("name")
        End If
    Next
    If missing.Count > 0 Then
        EndBusy
        Notify "CSV の見出しに、テーブル「" & t & "」にない列があります。見出しを列名に合わせてください（何も入れていません）。" & vbCrLf & vbCrLf & _
               JoinCollection(missing, vbCrLf, CSV_SHOW_ERRS), vbExclamation
        CsvAppend = -1
        Exit Function
    End If
    EndBusy
    If Ask("テーブル「" & t & "」に CSV の " & (rows.Count - 1) & " 件を追加します。" & vbCrLf & vbCrLf & _
           "入れる列: " & JoinCollection(show, "、", 40) & vbCrLf & _
           "（CSV にない列は、空か既定値になります）" & vbCrLf & vbCrLf & "よろしいですか？", vbOKCancel, vbOK) <> vbOK Then
        CsvAppend = -1
        Exit Function
    End If
    BeginBusy
    CsvAppend = InsertCsvRows(cn, t, rows, infos, map)
End Function

' 値を確かめてから、1 つのトランザクションで INSERT する。だめな値があれば何も入れずに -1
Private Function InsertCsvRows(ByVal cn As Object, ByVal t As String, ByVal rows As Collection, ByVal infos As Collection, map() As Long) As Long
    Dim nC As Long, i As Long, r As Long, k As Long, cmd As Object, colSql As New Collection, qs As New Collection
    Dim vals() As Variant, row As Variant, s As String, emsg As String, errs As New Collection, nUse As Long, use() As Long
    Dim inTrans As Boolean
    nC = UBound(map) + 1
    ReDim use(0 To nC - 1)
    For i = 0 To nC - 1
        If map(i) >= 0 Then
            use(nUse) = i
            nUse = nUse + 1
            colSql.Add Q(infos(map(i) + 1)("name"))
            qs.Add "?"
        End If
    Next
    If nUse = 0 Then Err.Raise vbObjectError + 4003, "Excess", "取り込める列がありません"

    ' 先にすべての値を型に合わせる
    ReDim vals(1 To rows.Count - 1, 0 To nUse - 1)
    For r = 2 To rows.Count
        row = rows(r)
        If UBound(row) >= nC Then
            For i = nC To UBound(row)
                If Len(row(i)) > 0 Then errs.Add (r) & " 行目: 見出しより列が多くあります": Exit For
            Next
        End If
        For k = 0 To nUse - 1
            i = use(k)
            If i <= UBound(row) Then s = row(i) Else s = ""
            If Len(Trim$(s)) = 0 Then
                vals(r - 1, k) = Null
            Else
                emsg = ""
                vals(r - 1, k) = ConvertValue(infos(map(i) + 1), CsvValue(infos(map(i) + 1), s), emsg)
                If Len(emsg) > 0 Then errs.Add r & " 行目の「" & infos(map(i) + 1)("name") & "」（" & s & "）: " & emsg
            End If
        Next
        If errs.Count > CSV_SHOW_ERRS Then Exit For
    Next
    If errs.Count > 0 Then
        EndBusy
        Notify "CSV に入れられない値があるので、何も入れていません（行は CSV の行、1 行目が見出し）。" & vbCrLf & vbCrLf & _
               JoinCollection(errs, vbCrLf, CSV_SHOW_ERRS), vbExclamation
        InsertCsvRows = -1
        Exit Function
    End If

    Set cmd = NewCommand(cn, "INSERT INTO " & Q(t) & " (" & JoinCollection(colSql, ", ") & ") VALUES (" & JoinCollection(qs, ", ") & ")")
    For k = 0 To nUse - 1
        AddParam cmd, infos(map(use(k)) + 1)
    Next
    On Error GoTo EH
    cn.BeginTrans
    inTrans = True
    For r = 1 To rows.Count - 1
        For k = 0 To nUse - 1
            SetParam cmd.Parameters(k), infos(map(use(k)) + 1), vals(r, k)
        Next
        cmd.Execute , , adExecuteNoRecords
    Next
    cn.CommitTrans
    inTrans = False
    InsertCsvRows = rows.Count - 1
    Exit Function
EH:
    Dim ehMsg As String: ehMsg = Err.Description
    If inTrans Then cn.RollbackTrans
    Err.Raise vbObjectError + 4004, "Excess", "CSV の " & (r + 1) & " 行目を入れるところで DB がエラーを返したので、すべて取り消しました。" & vbCrLf & ehMsg
End Function

' CSV の文字を、列の型に合わせる前に整える（数値の桁区切りなど）
Private Function CsvValue(ByVal info As Object, ByVal s As String) As Variant
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar
            CsvValue = s                                   ' 文字の列は前後の空白も残す
        Case adSmallInt, adInteger, adUnsignedTinyInt, adDouble, adSingle, adCurrency, adNumeric
            CsvValue = Replace(Replace(Trim$(s), ",", ""), "\", "")
        Case Else
            CsvValue = Trim$(s)
    End Select
End Function

Private Function InfoIndex(ByVal infos As Collection, ByVal info As Object) As Long
    Dim i As Long
    For i = 1 To infos.Count
        If infos(i) Is info Then InfoIndex = i - 1: Exit Function
    Next
    InfoIndex = -1
End Function

Private Function ColumnHasValue(ByVal rows As Collection, ByVal i As Long) As Boolean
    Dim r As Long, row As Variant
    For r = 2 To rows.Count
        row = rows(r)
        If i <= UBound(row) Then
            If Len(Trim$(row(i))) > 0 Then ColumnHasValue = True: Exit Function
        End If
    Next
End Function

'==============================================================================
' 列名と型
'==============================================================================
' Access の列名に使えない文字を _ に、長すぎる名前を 64 文字に
Public Function SafeColName(ByVal s As String) As String
    Dim ch As Variant, i As Long, out As String, c As String
    s = Trim$(s)
    For Each ch In Array(".", "!", "`", "[", "]", """")
        s = Replace(s, ch, "_")
    Next
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If AscW(c) >= 0 And AscW(c) < 32 Then c = "_"
        out = out & c
    Next
    SafeColName = Left$(out, 64)
End Function

Private Function UniqueName(ByVal s As String, ByVal fallback As String, ByVal used As Object) As String
    Dim k As Long, cand As String
    If Len(s) = 0 Then s = fallback
    cand = s
    k = 1
    Do While used.Exists(LCase$(cand))
        k = k + 1
        cand = Left$(s, 60) & "_" & k
    Loop
    used(LCase$(cand)) = True
    UniqueName = cand
End Function

' 列の値から型を推定する（空の値は数えない）
Private Function GuessType(ByVal rows As Collection, ByVal i As Long) As String
    Dim r As Long, row As Variant, s As String, n As Long, allLong As Boolean, allNum As Boolean, allDate As Boolean, maxLen As Long
    allLong = True: allNum = True: allDate = True
    For r = 2 To rows.Count
        row = rows(r)
        If i <= UBound(row) Then
            s = row(i)
            If Len(s) > maxLen Then maxLen = Len(s)
            s = Trim$(s)
            If Len(s) > 0 Then
                n = n + 1
                If allNum Then
                    If Not IsPlainNumber(s, True) Then allNum = False: allLong = False
                End If
                If allLong Then
                    If Not IsPlainNumber(s, False) Then
                        allLong = False
                    ElseIf Len(s) > 11 Then
                        allLong = False
                    ElseIf CDbl(s) < -2147483648# Or CDbl(s) > 2147483647# Then
                        allLong = False
                    End If
                End If
                If allDate Then allDate = IsCsvDate(s)
            End If
        End If
    Next
    If n = 0 Then
        GuessType = "テキスト"
    ElseIf allLong Then
        GuessType = "長整数"
    ElseIf allNum Then
        GuessType = "倍精度"
    ElseIf allDate Then
        GuessType = "日付/時刻"
    ElseIf maxLen > 255 Then
        GuessType = "長いテキスト"
    Else
        GuessType = "テキスト"
    End If
End Function

' 「-12」「3.5」のような数（先頭の 0 が付いたもの（コード・電話番号など）は文字として扱う）
Private Function IsPlainNumber(ByVal s As String, ByVal allowFrac As Boolean) As Boolean
    Dim i As Long, c As String, digits As Long, dot As Boolean, intDigits As Long, first As String
    If Left$(s, 1) = "-" Then s = Mid$(s, 2)
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c >= "0" And c <= "9" Then
            digits = digits + 1
            If Not dot Then
                intDigits = intDigits + 1
                If intDigits = 1 Then first = c
            End If
        ElseIf c = "." And allowFrac And Not dot Then
            dot = True
        Else
            Exit Function
        End If
    Next
    If intDigits = 0 Or (dot And digits = intDigits) Then Exit Function     ' 「.5」「5.」
    If intDigits > 1 And first = "0" Then Exit Function                     ' 「007」
    If digits > 15 Then Exit Function
    IsPlainNumber = True
End Function

' 「2026/04/01」「2026-04-01 9:30」のような日付（年から書いたものだけ）
Private Function IsCsvDate(ByVal s As String) As Boolean
    If Not (s Like "####/*" Or s Like "####-*") Then Exit Function
    IsCsvDate = IsDate(s)
End Function

'==============================================================================
' CSV を読む。1 行 = 文字列の配列（0 から）。空の行は飛ばす
'   文字コード: BOM があればそれ、なければ UTF-8 として正しく読めれば UTF-8、だめなら Shift_JIS
'   区切り: .tsv か、1 行目にタブがあってカンマがなければタブ。ほかはカンマ
'   " で囲んだ値（中のカンマ・改行・"" を含む）にも対応する
'==============================================================================
Public Function ReadCsvFile(ByVal path As String, ByRef enc As String) As Collection
    Dim b() As Byte, s As String, delim As String, firstLine As String, p As Long
    b = ReadFileBytes(path)
    s = DecodeBytes(b, enc)
    If Left$(s, 1) = ChrW(&HFEFF) Then s = Mid$(s, 2)
    p = InStr(s, vbLf)
    If p > 0 Then firstLine = Left$(s, p - 1) Else firstLine = s
    If LCase$(Right$(path, 4)) = ".tsv" Or (InStr(firstLine, vbTab) > 0 And InStr(firstLine, ",") = 0) Then delim = vbTab Else delim = ","
    Set ReadCsvFile = ParseCsv(s, delim)
End Function

Private Function ReadFileBytes(ByVal path As String) As Byte()
    Dim st As Object, b() As Byte
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1          ' adTypeBinary
    st.Open
    st.LoadFromFile path
    If st.Size > 0 Then b = st.Read Else b = vbNullString
    st.Close
    ReadFileBytes = b
End Function

Private Function DecodeBytes(b() As Byte, ByRef enc As String) As String
    Dim st As Object, n As Long, cs As String, skip As Long
    n = ByteCount(b)
    If n = 0 Then enc = "（空）": Exit Function
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then cs = "utf-8": enc = "UTF-8（BOM 付き）"
    End If
    If Len(cs) = 0 And n >= 2 Then
        If b(0) = &HFF And b(1) = &HFE Then cs = "unicode": enc = "UTF-16"
    End If
    If Len(cs) = 0 Then
        If IsValidUtf8(b, n) Then cs = "utf-8": enc = "UTF-8" Else cs = "shift_jis": enc = "Shift_JIS"
    End If
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.Write b
    st.Position = 0
    st.Type = 2          ' adTypeText
    st.Charset = cs
    DecodeBytes = st.ReadText
    st.Close
End Function

Private Function ByteCount(b() As Byte) As Long
    On Error Resume Next
    ByteCount = UBound(b) - LBound(b) + 1
    If Err.Number <> 0 Then ByteCount = 0
End Function

' UTF-8 として正しい並びか（ASCII だけのときも True）
Private Function IsValidUtf8(b() As Byte, ByVal n As Long) As Boolean
    Dim i As Long, c As Long, need As Long, k As Long
    i = 0
    Do While i < n
        c = b(i)
        If c < &H80 Then
            need = 0
        ElseIf c >= &HC2 And c <= &HDF Then
            need = 1
        ElseIf c >= &HE0 And c <= &HEF Then
            need = 2
        ElseIf c >= &HF0 And c <= &HF4 Then
            need = 3
        Else
            Exit Function
        End If
        If i + need >= n And need > 0 Then Exit Function
        For k = 1 To need
            If (b(i + k) And &HC0) <> &H80 Then Exit Function
        Next
        i = i + need + 1
    Loop
    IsValidUtf8 = True
End Function

Public Function ParseCsv(ByVal s As String, ByVal delim As String) As Collection
    Dim rows As New Collection, fields As Collection, L As Long, pos As Long, k As Long, j As Long, e As Long
    Dim nD As Long, nR As Long, nN As Long, ch As String, f As String
    L = Len(s)
    pos = 1
    Set fields = New Collection
    Do While pos <= L
        ' 1 つの値
        If Mid$(s, pos, 1) = """" Then
            j = pos + 1
            Do
                k = InStr(j, s, """")
                If k = 0 Then
                    f = Replace(Mid$(s, pos + 1), """""", """")
                    pos = L + 1
                    Exit Do
                ElseIf Mid$(s, k + 1, 1) = """" Then
                    j = k + 2
                Else
                    f = Replace(Mid$(s, pos + 1, k - pos - 1), """""", """")
                    pos = k + 1
                    Exit Do
                End If
            Loop
            ' 閉じた " の後ろに続く文字は、区切りか改行まで読み足す
            e = NextStop(s, pos, delim, nD, nR, nN)
            If e > pos Then f = f & Mid$(s, pos, e - pos)
            pos = e
        Else
            e = NextStop(s, pos, delim, nD, nR, nN)
            f = Mid$(s, pos, e - pos)
            pos = e
        End If
        fields.Add f
        ' 区切りか改行
        If pos > L Then Exit Do
        ch = Mid$(s, pos, 1)
        If ch = delim Then
            pos = pos + 1
            If pos > L Then fields.Add ""
        Else
            If ch = vbCr Then
                pos = pos + 1
                If Mid$(s, pos, 1) = vbLf Then pos = pos + 1
            Else
                pos = pos + 1
            End If
            AddCsvRow rows, fields
            Set fields = New Collection
        End If
    Loop
    If fields.Count > 0 Then AddCsvRow rows, fields
    Set ParseCsv = rows
End Function

' pos から先で、いちばん近い 区切り・CR・LF の位置（なければ末尾の次）。見つけた位置は覚えておいて使い回す
Private Function NextStop(ByVal s As String, ByVal pos As Long, ByVal delim As String, _
                          ByRef nD As Long, ByRef nR As Long, ByRef nN As Long) As Long
    Dim L As Long, m As Long
    L = Len(s)
    If nD <> -1 And nD < pos Then nD = InStr(pos, s, delim): If nD = 0 Then nD = -1
    If nR <> -1 And nR < pos Then nR = InStr(pos, s, vbCr): If nR = 0 Then nR = -1
    If nN <> -1 And nN < pos Then nN = InStr(pos, s, vbLf): If nN = 0 Then nN = -1
    m = L + 1
    If nD > 0 And nD < m Then m = nD
    If nR > 0 And nR < m Then m = nR
    If nN > 0 And nN < m Then m = nN
    NextStop = m
End Function

Private Sub AddCsvRow(ByVal rows As Collection, ByVal fields As Collection)
    Dim a() As String, i As Long
    If fields.Count = 1 Then
        If Len(fields(1)) = 0 Then Exit Sub         ' 空の行
    End If
    ReDim a(0 To fields.Count - 1)
    For i = 1 To fields.Count
        a(i - 1) = fields(i)
    Next
    rows.Add a
End Sub
