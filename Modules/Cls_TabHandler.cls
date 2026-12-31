Option Explicit
'==========================================================================
' Cls_TabHandler.cls  -- 手风琴分组标题点击代理
'==========================================================================

Public WithEvents LblHeader As MSForms.Label
Public GroupName As String
Public OnGroupSelect As Object

Private Const mdlname As String = "Cls_TabHandler"
Private Sub LblHeader_Click()
    On Error Resume Next
    If Not OnGroupSelect Is Nothing Then
        OnGroupSelect.ToggleAccordionGroup GroupName
    End If
    On Error GoTo 0
End Sub
