'{GP:1}
'{Ep:nosamebdy}
'{Caption:计重实体去重}
'{ControlTipText:将零件计算重量的实体清单中重复的实体删除（支持预选、状态栏锁定或交互点选）}
'{BackColor:1229803}

Option Explicit

Private Const mdlname As String = "RW_6nosamebdy"

Public Sub nosamebdy()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM

    Dim iprd As Object: Set iprd = KCL.ResolvePrd("请选择要进行计重实体去重的产品或零件")
    If iprd Is Nothing Then Exit Sub

    Set g_allPN = KCL.InitDic(vbTextCompare)
    g_allPN.RemoveAll

    On Error GoTo ErrHandler
    Call nosamebdy_prds(iprd)
    g_allPN.RemoveAll
    MsgBox "已删除重复实体。", vbInformation, "完成"
    Exit Sub

ErrHandler:
    If Not g_allPN Is Nothing Then g_allPN.RemoveAll
    MsgBox "去重过程中发生错误：" & Err.Description, vbExclamation, "提示"
End Sub

Private Sub nosamebdy_prds(ByVal oprd As Object)
    Dim pn As String
    On Error Resume Next
    pn = oprd.ReferenceProduct.partNumber
    If pn = "" Then pn = oprd.partNumber
    On Error GoTo 0

    If pn <> "" Then
        If Not g_allPN.Exists(pn) Then
            g_allPN(pn) = 1
            Dim oprt As Object
            On Error Resume Next
            Set oprt = oprd.ReferenceProduct.Parent.part
            Err.Clear
            On Error GoTo 0
            If Not oprt Is Nothing Then
                PDM.nosamebdy_bdylst oprt
            End If
        End If
    End If

    If oprd.Products.count > 0 Then
        Dim childPrd As Object
        For Each childPrd In oprd.Products
            Call nosamebdy_prds(childPrd)
        Next childPrd
    End If
End Sub
