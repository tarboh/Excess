Attribute VB_Name = "modDb"
'==============================================================================
' Excess - データベース接続・スキーマ取得
'==============================================================================
Option Explicit

Private Const PROVIDERS As String = "Microsoft.ACE.OLEDB.12.0,Microsoft.ACE.OLEDB.16.0"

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
               "「メニュー」シートで［新規DB作成］か［既存DBを選択］をしてください。", vbExclamation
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
Public Function GetTableNames(ByVal cn As Object) As Collection
    Dim rs As Object, c As New Collection, names() As String, n As Long, i As Long, j As Long, t As String
    Set rs = cn.OpenSchema(adSchemaTables, Array(Empty, Empty, Empty, "TABLE"))
    ReDim names(0 To 0)
    Do Until rs.EOF
        t = rs.Fields("TABLE_NAME").Value
        If Left$(t, 4) <> "MSys" And Left$(t, 1) <> "~" Then
            ReDim Preserve names(0 To n)
            names(n) = t
            n = n + 1
        End If
        rs.MoveNext
    Loop
    rs.Close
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
