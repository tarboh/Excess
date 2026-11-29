Attribute VB_Name = "modDb"
'==============================================================================
' Excess - データベース接続・スキーマ取得
'==============================================================================
Option Explicit

Private Const PROVIDERS As String = "Microsoft.ACE.OLEDB.12.0,Microsoft.ACE.OLEDB.16.0"
Public Const SOFTREF_TABLE As String = "USysExcessRefs"   ' 制約なしの参照（リンクのテーブルへの参照）を覚えておくテーブル

'------------------------------------------------------------------------------
' DB ファイルのパス（メニューシートのセル）
'------------------------------------------------------------------------------
Public Function GetDbPath() As String
    Dim p As String
    On Error Resume Next
    p = Trim$(CStr(ThisWorkbook.Names(NM_DBPATH).RefersToRange.Value))
    On Error GoTo 0
    If Len(p) = 0 Then Exit Function
    ' 相対パスはこのブックのフォルダから見る
    If Not (p Like "?:\*" Or Left$(p, 2) = "\\") Then
        p = ThisWorkbook.Path & "\" & p
    End If
    GetDbPath = p
End Function

Public Sub SetDbPath(ByVal p As String)
    ThisWorkbook.Names(NM_DBPATH).RefersToRange.Value = p
End Sub

Public Function FileExists(ByVal p As String) As Boolean
    If Len(p) = 0 Then Exit Function
    FileExists = (Len(Dir$(p, vbNormal Or vbHidden Or vbReadOnly)) > 0)
End Function

' DB パスが設定されていてファイルがあるか確かめる。なければメッセージを出して False
Public Function RequireDb() As Boolean
    Dim p As String
    p = GetDbPath()
    If Len(p) = 0 Then
        Notify "DB ファイルが選ばれていません。" & vbCrLf & _
               "「DB」シートで［既存DBを開く］か［新規DBを作成］をしてください。", vbExclamation
        Exit Function
    End If
    If Not FileExists(p) Then
        Notify "DB ファイルが見つかりません。" & vbCrLf & p, vbExclamation
        Exit Function
    End If
    RequireDb = True
End Function

'------------------------------------------------------------------------------
' 接続
'------------------------------------------------------------------------------
Private Function ConnString(ByVal provider As String, ByVal p As String) As String
    ConnString = "Provider=" & provider & ";Data Source=" & p & ";"
End Function

Public Function OpenConn(Optional ByVal p As String = "") As Object
    Dim cn As Object, prov As Variant, lastErr As String
    If Len(p) = 0 Then p = GetDbPath()
    For Each prov In Split(PROVIDERS, ",")
        Set cn = CreateObject("ADODB.Connection")
        On Error Resume Next
        cn.Open ConnString(CStr(prov), p)
        If Err.Number = 0 Then
            On Error GoTo 0
            Set OpenConn = cn
            Exit Function
        End If
        lastErr = Err.Description
        Err.Clear
        On Error GoTo 0
    Next
    Err.Raise vbObjectError + 1001, "Excess", "DB に接続できませんでした。" & vbCrLf & p & vbCrLf & lastErr & vbCrLf & _
        "（Microsoft Access データベース エンジンが必要です。Office と同じビット数のものを入れてください）"
End Function

Public Sub CloseConn(ByRef cn As Object)
    On Error Resume Next
    If Not cn Is Nothing Then
        If cn.State = adStateOpen Then cn.Close
    End If
    Set cn = Nothing
End Sub

' 新しい .accdb を作る
Public Sub CreateDatabaseFile(ByVal p As String)
    Dim cat As Object, prov As Variant, ok As Boolean, lastErr As String
    For Each prov In Split(PROVIDERS, ",")
        Set cat = CreateObject("ADOX.Catalog")
        On Error Resume Next
        cat.Create ConnString(CStr(prov), p)
        If Err.Number = 0 Then ok = True
        lastErr = Err.Description
        Err.Clear
        On Error GoTo 0
        If ok Then
            cat.ActiveConnection.Close
            Exit For
        End If
    Next
    If Not ok Then Err.Raise vbObjectError + 1002, "Excess", "DB ファイルを作れませんでした。" & vbCrLf & p & vbCrLf & lastErr
    WriteLog "DB作成", p
End Sub

Public Sub ExecSql(ByVal cn As Object, ByVal sql As String, Optional ByRef affected As Long)
    cn.Execute sql, affected, adCmdText Or adExecuteNoRecords
    WriteLog "SQL", sql
End Sub

'------------------------------------------------------------------------------
' スキーマ
'------------------------------------------------------------------------------
' テーブルの名前（名前順）。includeLinks のときはリンクのテーブルも入れる
'   MSys（Access のシステム用）と USys（Excess の覚え書き用）は除く
Public Function GetTableNames(ByVal cn As Object, Optional ByVal includeLinks As Boolean = True) As Collection
    Dim rs As Object, c As New Collection, names() As String, n As Long, i As Long, j As Long, t As String, kind As Variant
    ReDim names(0 To 0)
    For Each kind In IIf(includeLinks, Array("TABLE", "LINK"), Array("TABLE"))
        Set rs = cn.OpenSchema(adSchemaTables, Array(Empty, Empty, Empty, kind))
        Do Until rs.EOF
            t = rs.Fields("TABLE_NAME").Value
            If Left$(t, 4) <> "MSys" And Left$(t, 4) <> "USys" And Left$(t, 1) <> "~" Then
                ReDim Preserve names(0 To n)
                names(n) = t
                n = n + 1
            End If
            rs.MoveNext
        Loop
        rs.Close
    Next
    ' 名前順に並べる
    For i = 0 To n - 2
        For j = i + 1 To n - 1
            If StrComp(names(i), names(j), vbTextCompare) > 0 Then
                t = names(i): names(i) = names(j): names(j) = t
            End If
        Next
    Next
    For i = 0 To n - 1
        c.Add names(i)
    Next
    Set GetTableNames = c
End Function

' DB に保存されたクエリ（ビュー）の名前
Public Function GetViewNames(ByVal cn As Object) As Collection
    Dim rs As Object, c As New Collection, t As String
    Set rs = cn.OpenSchema(adSchemaTables, Array(Empty, Empty, Empty, "VIEW"))
    Do Until rs.EOF
        t = rs.Fields("TABLE_NAME").Value
        If Left$(t, 4) <> "MSys" And Left$(t, 1) <> "~" Then c.Add t
        rs.MoveNext
    Loop
    rs.Close
    Set GetViewNames = c
End Function

' DB に保存されたクエリの SQL（読めなければ空）
Public Function ViewSqlText(ByVal cn As Object, ByVal qn As String) As String
    Dim cat As Object
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    On Error Resume Next
    ViewSqlText = CStr(cat.Views(qn).Command.CommandText)
    If Err.Number <> 0 Then
        Err.Clear
        ViewSqlText = CStr(cat.Procedures(qn).Command.CommandText)
    End If
    On Error GoTo 0
End Function

' テーブルのインデックス。各要素は Dictionary: name, primary, unique, cols（列名の Collection）
Public Function GetIndexes(ByVal cn As Object, ByVal tableName As String) As Collection
    Dim rs As Object, byName As Object, d As Object, c As New Collection, k As Variant
    Set byName = NewDict()
    Set rs = cn.OpenSchema(adSchemaIndexes, Array(Empty, Empty, Empty, Empty, tableName))
    Do Until rs.EOF
        k = CStr(rs.Fields("INDEX_NAME").Value)
        If Not byName.Exists(k) Then
            Set d = NewDict()
            d("name") = k
            d("primary") = CBool(rs.Fields("PRIMARY_KEY").Value)
            d("unique") = CBool(rs.Fields("UNIQUE").Value)
            Set d("cols") = New Collection
            Set byName(k) = d
            c.Add d
        End If
        byName(k)("cols").Add CStr(rs.Fields("COLUMN_NAME").Value)
        rs.MoveNext
    Loop
    rs.Close
    Set GetIndexes = c
End Function

Public Function TableExists(ByVal cn As Object, ByVal tableName As String) As Boolean
    Dim t As Variant
    For Each t In GetTableNames(cn)
        If StrComp(t, tableName, vbTextCompare) = 0 Then TableExists = True: Exit Function
    Next
End Function

' 主キーの列名（順番どおり）
Public Function GetPrimaryKeyCols(ByVal cn As Object, ByVal tableName As String) As Collection
    Dim rs As Object, c As New Collection, d As Object, i As Long, k As Variant
    Set d = NewDict()
    Set rs = cn.OpenSchema(adSchemaPrimaryKeys, Array(Empty, Empty, tableName))
    Do Until rs.EOF
        d(CLng(rs.Fields("ORDINAL").Value)) = CStr(rs.Fields("COLUMN_NAME").Value)
        rs.MoveNext
    Loop
    rs.Close
    For i = 1 To 64
        If d.Exists(i) Then c.Add d(i)
    Next
    Set GetPrimaryKeyCols = c
End Function

' 列の情報を順番どおりに返す。各要素は Dictionary:
'   name, ord, adoType, size, isLong, precision, scale, nullable, hasDefault,
'   default, desc, autoinc, pk
Public Function GetColumnInfos(ByVal cn As Object, ByVal tableName As String) As Collection
    Dim rs As Object, byOrd As Object, info As Object, c As New Collection
    Dim pkCols As Collection, pk As Variant, cat As Object, maxOrd As Long, i As Long

    Set byOrd = NewDict()
    Set rs = cn.OpenSchema(adSchemaColumns, Array(Empty, Empty, tableName))
    Do Until rs.EOF
        Set info = NewDict()
        info("name") = CStr(rs.Fields("COLUMN_NAME").Value)
        info("ord") = CLng(rs.Fields("ORDINAL_POSITION").Value)
        info("adoType") = CLng(rs.Fields("DATA_TYPE").Value)
        info("size") = NzLong(rs.Fields("CHARACTER_MAXIMUM_LENGTH").Value)
        info("isLong") = ((NzLong(rs.Fields("COLUMN_FLAGS").Value) And DBCOLUMNFLAGS_ISLONG) <> 0)
        info("precision") = NzLong(rs.Fields("NUMERIC_PRECISION").Value)
        info("scale") = NzLong(rs.Fields("NUMERIC_SCALE").Value)
        info("nullable") = CBool(rs.Fields("IS_NULLABLE").Value)
        info("hasDefault") = CBool(rs.Fields("COLUMN_HASDEFAULT").Value)
        info("default") = NzStr(rs.Fields("COLUMN_DEFAULT").Value)
        info("desc") = NzStr(rs.Fields("DESCRIPTION").Value)
        info("autoinc") = False
        info("pk") = False
        Set byOrd(info("ord")) = info
        If info("ord") > maxOrd Then maxOrd = info("ord")
        rs.MoveNext
    Loop
    rs.Close

    ' オートナンバーは ADOX で調べる
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    For i = 1 To maxOrd
        If byOrd.Exists(i) Then
            Set info = byOrd(i)
            If info("adoType") = adInteger Then
                On Error Resume Next
                info("autoinc") = CBool(cat.Tables(tableName).Columns(info("name")).Properties("Autoincrement").Value)
                On Error GoTo 0
            End If
        End If
    Next
    Set cat = Nothing

    Set pkCols = GetPrimaryKeyCols(cn, tableName)
    For i = 1 To maxOrd
        If byOrd.Exists(i) Then
            Set info = byOrd(i)
            For Each pk In pkCols
                If StrComp(pk, info("name"), vbTextCompare) = 0 Then info("pk") = True
            Next
            c.Add info
        End If
    Next
    Set GetColumnInfos = c
End Function

' 外部キー（単一列）の一覧。各要素は Dictionary: name, fkTable, fkCol, pkTable, pkCol
Public Function GetForeignKeys(ByVal cn As Object) As Collection
    Dim rs As Object, c As New Collection, d As Object
    Set rs = cn.OpenSchema(adSchemaForeignKeys)
    Do Until rs.EOF
        Set d = NewDict()
        d("name") = NzStr(rs.Fields("FK_NAME").Value)
        d("fkTable") = NzStr(rs.Fields("FK_TABLE_NAME").Value)
        d("fkCol") = NzStr(rs.Fields("FK_COLUMN_NAME").Value)
        d("pkTable") = NzStr(rs.Fields("PK_TABLE_NAME").Value)
        d("pkCol") = NzStr(rs.Fields("PK_COLUMN_NAME").Value)
        c.Add d
        rs.MoveNext
    Loop
    rs.Close
    Set GetForeignKeys = c
End Function

'------------------------------------------------------------------------------
' リンクのテーブル（別の accdb / mdb のテーブルへのリンク）
'   データはリンク先にあり、読み書きはできるが、列の定義は変えられない（リンク先で変える）
'------------------------------------------------------------------------------
Public Function IsLinkedTable(ByVal cn As Object, ByVal t As String) As Boolean
    Dim rs As Object
    Set rs = cn.OpenSchema(adSchemaTables, Array(Empty, Empty, t, "LINK"))
    IsLinkedTable = Not rs.EOF
    rs.Close
End Function

' リンク先のファイル（リンクでなければ空）
Public Function LinkSource(ByVal cn As Object, ByVal t As String) As String
    Dim cat As Object
    If Not IsLinkedTable(cn, t) Then Exit Function
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    LinkSource = CStr(cat.Tables(t).Properties("Jet OLEDB:Link Datasource").Value)
End Function

' リンク先のテーブル名
Public Function LinkRemoteName(ByVal cn As Object, ByVal t As String) As String
    Dim cat As Object
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    LinkRemoteName = CStr(cat.Tables(t).Properties("Jet OLEDB:Remote Table Name").Value)
End Function

Public Sub CreateLinkedTable(ByVal cn As Object, ByVal nm As String, ByVal src As String, ByVal remote As String)
    Dim cat As Object, tbl As Object
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    Set tbl = CreateObject("ADOX.Table")
    tbl.Name = nm
    Set tbl.ParentCatalog = cat
    tbl.Properties("Jet OLEDB:Link Datasource").Value = src
    tbl.Properties("Jet OLEDB:Remote Table Name").Value = remote
    tbl.Properties("Jet OLEDB:Create Link").Value = True
    cat.Tables.Append tbl
    WriteLog "リンク追加", nm & " → " & src & " の " & remote
End Sub

' リンク先のファイルを変える（同じ名前のテーブルがなければエラー）
Public Sub RelinkTable(ByVal cn As Object, ByVal nm As String, ByVal src As String)
    Dim cat As Object
    Set cat = CreateObject("ADOX.Catalog")
    Set cat.ActiveConnection = cn
    cat.Tables(nm).Properties("Jet OLEDB:Link Datasource").Value = src
    WriteLog "リンク先変更", nm & " → " & src
End Sub

'------------------------------------------------------------------------------
' 制約なしの参照（リンクのテーブルへの参照）
'   DB をまたぐリレーションは作れないので、USysExcessRefs に覚えておく。
'   テーブルのシートの「参照先」とプルダウン、画面、クエリの結合に使う（値のチェックはしない）
'------------------------------------------------------------------------------
Private Function SoftRefTableExists(ByVal cn As Object) As Boolean
    Dim rs As Object
    Set rs = cn.OpenSchema(adSchemaTables, Array(Empty, Empty, SOFTREF_TABLE, "TABLE"))
    SoftRefTableExists = Not rs.EOF
    rs.Close
End Function

Public Function SqlText(ByVal s As String) As String
    SqlText = "'" & Replace(s, "'", "''") & "'"
End Function

' 外部キーと同じ形（name, fkTable, fkCol, pkTable, pkCol）に soft = True を足したもの
Public Function GetSoftRefs(ByVal cn As Object) As Collection
    Dim c As New Collection, rs As Object, d As Object
    Set GetSoftRefs = c
    If Not SoftRefTableExists(cn) Then Exit Function
    Set rs = cn.Execute("SELECT [表], [列], [参照表], [参照列] FROM " & Q(SOFTREF_TABLE))
    Do Until rs.EOF
        Set d = NewDict()
        d("name") = ""
        d("fkTable") = NzStr(rs.Fields(0).Value)
        d("fkCol") = NzStr(rs.Fields(1).Value)
        d("pkTable") = NzStr(rs.Fields(2).Value)
        d("pkCol") = NzStr(rs.Fields(3).Value)
        d("soft") = True
        c.Add d
        rs.MoveNext
    Loop
    rs.Close
End Function

' リレーション（外部キー）と制約なしの参照を合わせたもの
Public Function GetRelations(ByVal cn As Object) As Collection
    Dim c As Collection, d As Variant
    Set c = GetForeignKeys(cn)
    For Each d In GetSoftRefs(cn)
        c.Add d
    Next
    Set GetRelations = c
End Function

' テーブル t の制約なしの参照を、cols（col("soft") の列）で置き換える
Public Sub SaveSoftRefs(ByVal cn As Object, ByVal t As String, ByVal cols As Collection)
    Dim col As Variant, a() As String, hasAny As Boolean
    For Each col In cols
        If col("soft") And Len(col("ref")) > 0 Then hasAny = True
    Next
    If Not SoftRefTableExists(cn) Then
        If Not hasAny Then Exit Sub
        ExecSql cn, "CREATE TABLE " & Q(SOFTREF_TABLE) & " ([表] TEXT(64) NOT NULL, [列] TEXT(64) NOT NULL, " & _
                    "[参照表] TEXT(64) NOT NULL, [参照列] TEXT(64) NOT NULL)"
    End If
    ExecSql cn, "DELETE FROM " & Q(SOFTREF_TABLE) & " WHERE [表] = " & SqlText(t)
    For Each col In cols
        If col("soft") And Len(col("ref")) > 0 Then
            a = Split(col("ref"), ".")
            ExecSql cn, "INSERT INTO " & Q(SOFTREF_TABLE) & " ([表], [列], [参照表], [参照列]) VALUES (" & _
                        SqlText(t) & ", " & SqlText(col("name")) & ", " & SqlText(Trim$(a(0))) & ", " & SqlText(Trim$(a(1))) & ")"
        End If
    Next
End Sub

' テーブル（col を渡せばその列）に関わる制約なしの参照を消す
Public Sub DeleteSoftRefs(ByVal cn As Object, ByVal t As String, Optional ByVal col As String = "")
    If Not SoftRefTableExists(cn) Then Exit Sub
    If Len(col) > 0 Then
        ExecSql cn, "DELETE FROM " & Q(SOFTREF_TABLE) & " WHERE ([表] = " & SqlText(t) & " AND [列] = " & SqlText(col) & ")" & _
                    " OR ([参照表] = " & SqlText(t) & " AND [参照列] = " & SqlText(col) & ")"
    Else
        ExecSql cn, "DELETE FROM " & Q(SOFTREF_TABLE) & " WHERE [表] = " & SqlText(t) & " OR [参照表] = " & SqlText(t)
    End If
End Sub

Public Sub RenameSoftRefTable(ByVal cn As Object, ByVal oldName As String, ByVal newName As String)
    If Not SoftRefTableExists(cn) Then Exit Sub
    ExecSql cn, "UPDATE " & Q(SOFTREF_TABLE) & " SET [表] = " & SqlText(newName) & " WHERE [表] = " & SqlText(oldName)
    ExecSql cn, "UPDATE " & Q(SOFTREF_TABLE) & " SET [参照表] = " & SqlText(newName) & " WHERE [参照表] = " & SqlText(oldName)
End Sub

' 指定したテーブルが「参照する／参照される」外部キーを削除する。削除したものを返す
Public Function DropForeignKeysAround(ByVal cn As Object, ByVal tables As Collection) As Collection
    Dim fks As Collection, fk As Variant, t As Variant, hit As Boolean, done As Object, dropped As New Collection
    Set done = NewDict()
    Set fks = GetForeignKeys(cn)
    For Each fk In fks
        hit = False
        For Each t In tables
            If StrComp(fk("fkTable"), t, vbTextCompare) = 0 Or StrComp(fk("pkTable"), t, vbTextCompare) = 0 Then hit = True
        Next
        If hit And Not done.Exists(fk("fkTable") & "|" & fk("name")) Then
            done(fk("fkTable") & "|" & fk("name")) = True
            ExecSql cn, "ALTER TABLE " & Q(fk("fkTable")) & " DROP CONSTRAINT " & Q(fk("name"))
            dropped.Add fk("fkTable") & "." & fk("fkCol") & " → " & fk("pkTable") & "." & fk("pkCol")
        End If
    Next
    Set DropForeignKeysAround = dropped
End Function

Public Function CountRows(ByVal cn As Object, ByVal tableName As String) As Long
    Dim rs As Object
    Set rs = cn.Execute("SELECT COUNT(*) FROM " & Q(tableName))
    CountRows = CLng(rs.Fields(0).Value)
    rs.Close
End Function

'------------------------------------------------------------------------------
' 型の名前（日本語ラベル）
'------------------------------------------------------------------------------
Public Function TypeLabelFromInfo(ByVal info As Object) As String
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar
            If info("isLong") Then TypeLabelFromInfo = "長いテキスト" Else TypeLabelFromInfo = "テキスト"
        Case adInteger
            If info("autoinc") Then TypeLabelFromInfo = "オートナンバー" Else TypeLabelFromInfo = "長整数"
        Case adSmallInt: TypeLabelFromInfo = "整数"
        Case adUnsignedTinyInt: TypeLabelFromInfo = "バイト"
        Case adDouble: TypeLabelFromInfo = "倍精度"
        Case adSingle: TypeLabelFromInfo = "単精度"
        Case adCurrency: TypeLabelFromInfo = "通貨"
        Case adNumeric: TypeLabelFromInfo = "10進数"
        Case adDate: TypeLabelFromInfo = "日付/時刻"
        Case adBoolean: TypeLabelFromInfo = "Yes/No"
        Case adGUID: TypeLabelFromInfo = "GUID"
        Case Else: TypeLabelFromInfo = "(未対応の型 " & info("adoType") & ")"
    End Select
End Function

Public Function NzLong(ByVal v As Variant) As Long
    If IsNull(v) Or IsEmpty(v) Then NzLong = 0 Else NzLong = CLng(v)
End Function

Public Function NzStr(ByVal v As Variant) As String
    If IsNull(v) Or IsEmpty(v) Then NzStr = "" Else NzStr = CStr(v)
End Function
