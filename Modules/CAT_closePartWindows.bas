' Part窗口一次性全关闭
'{GP:7}
'{EP:CLSpart}
'{Caption:关闭零件窗}
'{ControlTipText: 点击后一次性全关闭所有零件窗口}
'{背景颜色: 12648447}

Option Explicit

Private Const mdlname As String = "CAT_closePartWindows"

Sub CLSpart()
    Dim wds As Windows
    Set wds = CATIA.Windows
    If wds.count < 1 Then
        MsgBox "没有打开的窗口。", vbInformation, "提示"
        Exit Sub
    End If

    Dim i As Long
    Dim wd As Window
    Dim doc As Document
    Dim closedCnt As Long: closedCnt = 0
    Dim unsavedList As String: unsavedList = ""

    For i = wds.count To 1 Step -1
        Set wd = wds.item(i)
        Set doc = Nothing
        On Error Resume Next
        Set doc = wd.Parent
        On Error GoTo 0

        If Not doc Is Nothing Then
            If KCL.IsObj_T(doc, "PartDocument") Then
                If Not doc.Saved Then
                    unsavedList = unsavedList & "  - " & doc.Name & vbCrLf
                Else
                    On Error Resume Next
                    wd.Close
                    If Err.Number = 0 Then closedCnt = closedCnt + 1
                    Err.Clear
                    On Error GoTo 0
                End If
            End If
        End If
    Next i

    If unsavedList <> "" Then
        Dim ans As VbMsgBoxResult
        ans = MsgBox("以下零件窗口存在未保存的修改，已跳过关闭：" & vbCrLf & unsavedList & vbCrLf & _
                     "是否强制不保存并关闭这些零件窗口？", vbYesNo + vbExclamation, "未保存提醒")
        If ans = vbYes Then
            For i = wds.count To 1 Step -1
                Set wd = wds.item(i)
                Set doc = Nothing
                On Error Resume Next
                Set doc = wd.Parent
                On Error GoTo 0
                If Not doc Is Nothing Then
                    If KCL.IsObj_T(doc, "PartDocument") Then
                        On Error Resume Next
                        wd.Close
                        If Err.Number = 0 Then closedCnt = closedCnt + 1
                        Err.Clear
                        On Error GoTo 0
                    End If
                End If
            Next i
        End If
    End If

    If closedCnt = 0 And unsavedList = "" Then
        MsgBox "没有打开的零件窗口。", vbInformation, "提示"
    ElseIf closedCnt > 0 Then
        CATIA.StatusBar = "已关闭 " & closedCnt & " 个零件窗口。"
    End If
End Sub
