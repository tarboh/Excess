Attribute VB_Name = "modFormTest"
'==============================================================================
' Excess - 自動テスト用（いちばん上に開いているフォームを操作する）
'
'   テスト（tests/test.ps1）は画面の操作もダブルクリックも、このモジュールの手続きを
'   Application.Run で呼ぶ。modRecordForm の手続きを Excel の外から Run で直接呼ぶと、
'   シートを足したり消したりした後に、VBA が手続きの入口の古い番地へ飛んで Excel が落ちることがある
'   （ここから VBA の中で呼べば落ちない）
'==============================================================================
Option Explicit

' シートのダブルクリックと同じ処理（ThisWorkbook のイベントの代わり）
Public Function FormTest_DoubleClick(ByVal Sh As Object, ByVal Target As Range) As Boolean
    FormTest_DoubleClick = Excess_OnDoubleClick(Sh, Target)
End Function

Public Function FormTest_Depth() As Long
    On Error GoTo EH
    FormTest_Depth = RecordFormDepth()
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_Table() As String
    On Error GoTo EH
    FormTest_Table = TopRecordForm().Meta.Item("table")
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_Key() As String
    On Error GoTo EH
    FormTest_Key = KeyText(TopRecordForm().Key)
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_Caption() As String
    On Error GoTo EH
    FormTest_Caption = TopRecordForm().Form.Caption
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_Set(ByVal nm As String, ByVal v As Variant)
    On Error GoTo EH
    TopRecordForm().TestSet nm, v
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

Public Function FormTest_Get(ByVal nm As String) As String
    On Error GoTo EH
    FormTest_Get = TopRecordForm().TestGet(nm)
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_Do(ByVal cmd As String)
    On Error GoTo EH
    TopRecordForm().OnCommand "cmd:" & cmd
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

Public Function FormTest_ListCount(ByVal spec As String) As Long
    On Error GoTo EH
    FormTest_ListCount = TopRecordForm().TestList(spec).ListCount
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_ListText(ByVal spec As String, ByVal r As Long, ByVal c As Long) As String
    On Error GoTo EH
    FormTest_ListText = CStr(TopRecordForm().TestList(spec).List(r, c))
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_OpenListRow(ByVal spec As String, ByVal r As Long)
    On Error GoTo EH
    TopRecordForm().TestList(spec).ListIndex = r
    TopRecordForm().OnListOpen spec
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

Public Sub FormTest_Search(ByVal text As String)
    On Error GoTo EH
    TopRecordForm().TestCtl("検索").Text = text
    Exit Sub
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Sub

' "left,top,width,height,種類" を返す
Public Function FormTest_CtlInfo(ByVal nm As String) As String
    On Error GoTo EH
    Dim c As Object
    Set c = TopRecordForm().TestCtl(nm)
    FormTest_CtlInfo = Format$(c.Left, "0") & "," & Format$(c.Top, "0") & "," & Format$(c.Width, "0") & "," & _
                       Format$(c.Height, "0") & "," & TypeName(c)
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Function FormTest_ControlCount() As Long
    On Error GoTo EH
    FormTest_ControlCount = TopRecordForm().Form.Controls.Count
    Exit Function
EH:
    g_LastMessage = "テストエラー: " & Err.Description
End Function

Public Sub FormTest_Close()
    On Error GoTo EH
    Dim f As Object
    Set f = TopRecordForm()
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

' DB に保存されたクエリの SQL を、Excel の側の接続で読む（ないときは空）。
' テストが別のプロセスから作ったクエリは、すぐには Excel の側から見えないことがあるので、見えるまで待つのに使う
Public Function FormTest_ViewSql(ByVal qn As String) As String
    Dim cn As Object
    On Error GoTo EH
    Set cn = OpenConn()
    FormTest_ViewSql = ViewSqlText(cn, qn)
EH:
    CloseConn cn
End Function
