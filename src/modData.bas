Attribute VB_Name = "modData"
'==============================================================================
' Excess - パラメータ付きの SQL と、セルの値を列の型に合わせる処理
'==============================================================================
Option Explicit

Public Function NewCommand(ByVal cn As Object, ByVal sql As String) As Object
    Dim cmd As Object
    Set cmd = CreateObject("ADODB.Command")
    Set cmd.ActiveConnection = cn
    cmd.CommandText = sql
    cmd.CommandType = adCmdText
    Set NewCommand = cmd
End Function

Public Sub AddParam(ByVal cmd As Object, ByVal info As Object)
    Dim p As Object
    Set p = cmd.CreateParameter("p" & cmd.Parameters.Count, ParamType(info), adParamInput)
    Select Case ParamType(info)
        Case adVarWChar
            p.Size = IIf(info("size") > 0, info("size"), 255)
        Case adLongVarWChar
            p.Size = 1073741823   ' 途中でサイズを変えると ACE がエラーにするので最初から最大にする
        Case adNumeric
            p.Precision = IIf(info("precision") > 0, info("precision"), 18)
            p.NumericScale = info("scale")
        Case adGUID
            p.Size = 38
    End Select
    cmd.Parameters.Append p
End Sub

Public Sub SetParam(ByVal p As Object, ByVal info As Object, ByVal v As Variant)
    ' 一度実行すると ADO が長いテキストのパラメータを普通のテキスト（255 文字）に
    ' 書き換えてしまうので、毎回型とサイズを付け直す
    If ParamType(info) = adLongVarWChar Then
        p.Type = adLongVarWChar
        p.Size = 1073741823
    End If
    p.Value = v
End Sub

Public Function ParamType(ByVal info As Object) As Long
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar
            If info("isLong") Then ParamType = adLongVarWChar Else ParamType = adVarWChar
        Case Else
            ParamType = info("adoType")
    End Select
End Function

'==============================================================================
' セルの値を列の型に合わせる。だめなら emsg に理由を入れる
'==============================================================================
Public Function ConvertValue(ByVal info As Object, ByVal v As Variant, ByRef emsg As String) As Variant
    Dim s As String, d As Double
    If IsError(v) Then emsg = "セルがエラー値です": Exit Function
    Select Case info("adoType")
        Case adWChar, adVarWChar, adLongVarWChar
            If VarType(v) = vbDate Then s = Format$(v, "yyyy/mm/dd hh:nn:ss") Else s = CStr(v)
            If Not info("isLong") And info("size") > 0 And Len(s) > info("size") Then
                emsg = "文字数 " & Len(s) & " が上限 " & info("size") & " を超えています"
            End If
            ConvertValue = s
        Case adSmallInt, adInteger, adUnsignedTinyInt
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "整数を入れてください": Exit Function
            d = CDbl(v)
            If d <> Int(d) Then emsg = "整数を入れてください": Exit Function
            Select Case info("adoType")
                Case adSmallInt
                    If d < -32768# Or d > 32767# Then emsg = "-32768～32767 の範囲で入れてください": Exit Function
                    ConvertValue = CInt(d)
                Case adUnsignedTinyInt
                    If d < 0 Or d > 255 Then emsg = "0～255 の範囲で入れてください": Exit Function
                    ConvertValue = CByte(d)
                Case Else
                    If d < -2147483648# Or d > 2147483647# Then emsg = "長整数の範囲を超えています": Exit Function
                    ConvertValue = CLng(d)
            End Select
        Case adDouble, adSingle
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "数値を入れてください": Exit Function
            If info("adoType") = adSingle Then ConvertValue = CSng(v) Else ConvertValue = CDbl(v)
        Case adCurrency
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "数値を入れてください": Exit Function
            ConvertValue = CCur(v)
        Case adNumeric
            If Not IsNumeric(v) Or VarType(v) = vbBoolean Then emsg = "数値を入れてください": Exit Function
            ConvertValue = CDec(v)
        Case adDate
            If VarType(v) = vbDate Then
                ConvertValue = v
            ElseIf IsDate(v) Then
                ConvertValue = CDate(v)
            ElseIf IsNumeric(v) And VarType(v) <> vbString Then
                ConvertValue = CDate(CDbl(v))
            Else
                emsg = "日付として読めません"
            End If
        Case adBoolean
            If VarType(v) = vbBoolean Then
                ConvertValue = v
            Else
                Select Case LCase$(Trim$(CStr(v)))
                    Case "○", "〇", "true", "yes", "y", "はい", "1", "-1", "on": ConvertValue = True
                    Case "×", "false", "no", "n", "いいえ", "0", "off": ConvertValue = False
                    Case Else: emsg = "○／×、TRUE／FALSE、1／0 のどれかで入れてください"
                End Select
            End If
        Case adGUID
            s = Trim$(CStr(v))
            If Left$(s, 1) <> "{" Then s = "{" & s & "}"
            If Not (s Like "{????????-????-????-????-????????????}") Then
                emsg = "GUID の形ではありません"
            Else
                ConvertValue = UCase$(s)
            End If
        Case Else
            emsg = "この型（" & info("adoType") & "）の列には入れられません"
    End Select
End Function

' 1 セルでも必ず 2 次元配列で返す
Public Function ReadValues(ByVal rng As Range) As Variant
    Dim a() As Variant
    If rng.Cells.Count = 1 Then
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = rng.Value
        ReadValues = a
    Else
        ReadValues = rng.Value
    End If
End Function
