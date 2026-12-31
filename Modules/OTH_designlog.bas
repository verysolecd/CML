'{GP:6}
'{Ep:designlog}
'{Caption:设计日志更新}
'{ControlTipText:写入或追加产品的DescriptionRef设计记录（支持预选单个产品或交互点选）}
'{BackColor:16744703}

Option Explicit
Private Const mdlname As String = "OTH_designlog"

Sub designlog()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    
    Dim oprd As Object
    Set oprd = ResolveTargetProduct()
    If oprd Is Nothing Then Exit Sub

    ' 1. 读取当前已有日志（从 ReferenceProduct 读取，确保子实例与原件同步落盘）
    Dim refPrd As Object
    On Error Resume Next
    Set refPrd = oprd.ReferenceProduct
    If refPrd Is Nothing Then Set refPrd = oprd
    On Error GoTo 0

    Dim oldLog As String
    oldLog = Trim$(refPrd.DescriptionRef)

    ' 构造 5 行占位字符串，触发 Frm_DynaWD 多行模式（5行高度 + 垂直滚动条）
    Dim pad5Lines As String
    pad5Lines = vbLf & vbLf & vbLf & vbLf

    Dim dispOldLog As String
    If oldLog = "" Then
        dispOldLog = "[暂无历史记录]" & pad5Lines
    Else
        dispOldLog = EnsureMin5Lines(oldLog)
    End If

    Dim oWD As Cls_DynaWD
    Set oWD = KCL.new_spWD()
    oWD.Title = "设计日志更新 - " & refPrd.partNumber
    oWD.AddUIElement "Label", "lbl_old", "已有设计日志:"
    oWD.AddUIElement "TextBox", "txt_old", "", "#F0F0F0", dispOldLog, "V", "当前产品的 DescriptionRef 历史记录"
    oWD.AddUIElement "Label", "lbl_new", "本次更新描述:"
    oWD.AddUIElement "TextBox", "txt_new", "", "", pad5Lines, "V", "请简短描述本次更新的设计内容（支持回车换行）"
    oWD.AddUIElement "CheckBox", "chk_tm", "自动附加时间戳", "", True, "V"
    oWD.AddUIElement "Button", "btncancel", "取消", "", Empty, "V"
    oWD.AddUIElement "Button", "btnOK", "确认更新", "", Empty, "H"

    ' 2. 弹出模态窗口并回收结果
    Dim res As Object
    Set res = oWD.Results
    If res("btn_clicked") <> "btnOK" Then GoTo Cleanup

    ' 3. 校验输入并写入 DescriptionRef（去除初始占位的空行）
    Dim newEntry As String
    newEntry = TrimMultiLine(CStr(res("txt_new")))
    If newEntry = "" Then
        oWD.Alert "未输入任何更新内容，设计日志未修改！", "提示"
        GoTo Cleanup
    End If

    If res("chk_tm") Then
        newEntry = "[" & KCL.timestamp("i") & "] " & newEntry
    End If

    On Error GoTo WriteErr
    If oldLog = "" Then
        refPrd.DescriptionRef = newEntry
    Else
        refPrd.DescriptionRef = oldLog & vbCrLf & newEntry
    End If
    CATIA.StatusBar = "已更新 [" & refPrd.partNumber & "] 的设计日志。"

Cleanup:
    Set res = Nothing
    Set oWD = Nothing
    Set refPrd = Nothing
    Set oprd = Nothing
    Exit Sub

WriteErr:
    oWD.Alert "写入设计日志失败（请检查零件是否处于只读状态）：" & vbCrLf & Err.Description, "写入异常"
    Resume Cleanup
End Sub

' --- 补足至少 5 行换行符，使 Frm_DynaWD 自动渲染为 5 行高度多行文本框 ---
Private Function EnsureMin5Lines(ByVal s As String) As String
    Dim norm As String
    norm = Replace(s, vbCrLf, vbLf)
    Dim cnt As Long
    cnt = UBound(Split(norm, vbLf)) + 1
    If cnt < 5 Then
        EnsureMin5Lines = s & String$(5 - cnt, vbLf)
    Else
        EnsureMin5Lines = s
    End If
End Function

' --- 清理多行输入首尾的空行与空白字符 ---
Private Function TrimMultiLine(ByVal s As String) As String
    Dim res As String
    res = Replace(s, vbCrLf, vbLf)
    res = Replace(res, vbCr, vbLf)
    Do While Len(res) > 0 And (Left$(res, 1) = vbLf Or Left$(res, 1) = " " Or Left$(res, 1) = vbTab)
        res = Mid$(res, 2)
    Loop
    Do While Len(res) > 0 And (Right$(res, 1) = vbLf Or Right$(res, 1) = " " Or Right$(res, 1) = vbTab)
        res = Left$(res, Len(res) - 1)
    Loop
    TrimMultiLine = Replace(res, vbLf, vbCrLf)
End Function

' --- 目标产品解析器：单零件直取 -> 预选单个有效Product -> 交互点选 ---
Private Function ResolveTargetProduct() As Object
    Set ResolveTargetProduct = Nothing

    ' 1. 单零件文档直接返回其 Product
    If KCL.checkDocType("PartDocument") Then
        Set ResolveTargetProduct = CATIA.ActiveDocument.Product
        Exit Function
    End If

    ' 2. 检查预选区：仅当用户预选了单个对象且能解析为 Product 时直接使用
    Dim sel As Object
    Set sel = CATIA.ActiveDocument.Selection
    If sel.Count2 = 1 Then
        Dim picked As Object: Set picked = Nothing
        On Error Resume Next
        Set picked = sel.Item2(1).LeafProduct
        If picked Is Nothing Then
            If TypeName(sel.Item2(1).Value) = "Product" Then
                Set picked = sel.Item2(1).Value
            End If
        End If
        Err.Clear
        On Error GoTo 0

        If Not picked Is Nothing Then
            sel.Clear
            Set ResolveTargetProduct = picked
            Exit Function
        End If
    ElseIf sel.Count2 > 1 Then
        sel.Clear
        MsgBox "检测到选中了多个对象，请仅预选单个产品或直接在下一步点选目标产品。", vbInformation, "提示"
    End If

    ' 3. 无有效预选时，提示用户在结构树或3D中点选目标产品
    Set ResolveTargetProduct = KCL.selPrd("请选择要写入设计记录的产品或零件")
End Function
