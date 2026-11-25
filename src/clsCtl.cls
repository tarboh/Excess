VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsCtl"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' Excess - フォームに後から足したコントロールのイベントを受けて、フォームの制御に渡す
'==============================================================================
Option Explicit

Private WithEvents m_Btn As MSForms.CommandButton
Attribute m_Btn.VB_VarHelpID = -1
Private WithEvents m_Txt As MSForms.TextBox
Attribute m_Txt.VB_VarHelpID = -1
Private WithEvents m_Cmb As MSForms.ComboBox
Attribute m_Cmb.VB_VarHelpID = -1
Private WithEvents m_Chk As MSForms.CheckBox
Attribute m_Chk.VB_VarHelpID = -1
Private WithEvents m_Lst As MSForms.ListBox
Attribute m_Lst.VB_VarHelpID = -1
Private m_Owner As clsRecordForm
Private m_Tag As String

Public Sub Init(ByVal owner As clsRecordForm, ByVal ctl As Object, ByVal tag As String)
    Set m_Owner = owner
    m_Tag = tag
    Select Case TypeName(ctl)
        Case "CommandButton": Set m_Btn = ctl
        Case "TextBox": Set m_Txt = ctl
        Case "ComboBox": Set m_Cmb = ctl
        Case "CheckBox": Set m_Chk = ctl
        Case "ListBox": Set m_Lst = ctl
    End Select
End Sub

Public Sub Unhook()
    Set m_Btn = Nothing
    Set m_Txt = Nothing
    Set m_Cmb = Nothing
    Set m_Chk = Nothing
    Set m_Lst = Nothing
    Set m_Owner = Nothing
End Sub

Private Sub m_Btn_Click()
    If Not m_Owner Is Nothing Then m_Owner.OnCommand m_Tag
End Sub

Private Sub m_Txt_Change()
    If Not m_Owner Is Nothing Then m_Owner.MarkDirty
End Sub

Private Sub m_Cmb_Change()
    If m_Owner Is Nothing Then Exit Sub
    If m_Tag = "search" Then m_Owner.OnSearch Else m_Owner.MarkDirty
End Sub

Private Sub m_Chk_Click()
    If Not m_Owner Is Nothing Then m_Owner.MarkDirty
End Sub

Private Sub m_Lst_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Not m_Owner Is Nothing Then m_Owner.OnListOpen Mid$(m_Tag, 6)
End Sub
