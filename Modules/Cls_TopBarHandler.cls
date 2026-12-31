Option Explicit
'==========================================================================
' Cls_TopBarHandler.cls  -- 顶部交互代理（水印占位提示 + 搜索实时过滤 + 双模单选）
'==========================================================================
Public WithEvents txtSearch As MSForms.TextBox
Public WithEvents optAccMode As MSForms.OptionButton
Public WithEvents optFlowMode As MSForms.OptionButton
Public OnSearchChange As Object
Public OnSearchSubmit As Object
Public OnViewModeSelect As Object
Public OnSearchFocus As Object
Public IsPlaceholderActive As Boolean

Private Const mdlname As String = "Cls_TopBarHandler"
Private Sub txtSearch_Enter()
    On Error Resume Next
    If Not OnSearchFocus Is Nothing Then
        OnSearchFocus.HandleSearchEnter
    End If
    On Error GoTo 0
End Sub

Private Sub txtSearch_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    On Error Resume Next
    If Not OnSearchFocus Is Nothing Then
        OnSearchFocus.HandleSearchExit
    End If
    On Error GoTo 0
End Sub

Private Sub txtSearch_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    On Error Resume Next
    If Not OnSearchFocus Is Nothing Then
        OnSearchFocus.HandleSearchEnter
    End If
    On Error GoTo 0
End Sub

Private Sub txtSearch_Change()
    On Error Resume Next
    If IsPlaceholderActive Then Exit Sub
    If Not OnSearchChange Is Nothing Then
        OnSearchChange.ApplySearch Trim$(txtSearch.text)
    End If
    On Error GoTo 0
End Sub

Private Sub txtSearch_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    On Error Resume Next
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        If Not OnSearchSubmit Is Nothing Then
            OnSearchSubmit.ExecuteFirstMatchedMacro
        End If
    ElseIf KeyCode = vbKeyEscape Then
        KeyCode = 0
        txtSearch.text = ""
    End If
    On Error GoTo 0
End Sub

Private Sub optAccMode_Click()
    On Error Resume Next
    If optAccMode.Value = True And Not OnViewModeSelect Is Nothing Then
        OnViewModeSelect.SetViewMode True
    End If
    On Error GoTo 0
End Sub

Private Sub optFlowMode_Click()
    On Error Resume Next
    If optFlowMode.Value = True And Not OnViewModeSelect Is Nothing Then
        OnViewModeSelect.SetViewMode False
    End If
    On Error GoTo 0
End Sub
