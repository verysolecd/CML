'{GP:1}
'{Ep:nosamebdy}
'{Caption:计重实体去重}
'{ControlTipText:将零件计算重量的实体清单中重复的实体删除}
'{BackColor:1229803}

Option Explicit

Private Const mdlname As String = "RW_6nosamebdy"

Public Sub nosamebdy()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM

    If KCL.checkDocType("PartDocument") Then
        Dim oprt As Object: Set oprt = CATIA.ActiveDocument.part
        On Error GoTo ErrHandler
        PDM.nosamebdy_bdylst oprt
        MsgBox "已删除重复实体。", vbInformation, "完成"
        Exit Sub
    End If

    Set g_allPN = KCL.InitDic(vbTextCompare)
    g_allPN.RemoveAll

    If PDM.CurrentProduct Is Nothing Then Set PDM.CurrentProduct = KCL.defPrd
    Dim iprd As Object: Set iprd = PDM.CurrentProduct
    If Not iprd Is Nothing Then
        On Error GoTo ErrHandler
        Call nosamebdy_prds(iprd)
        g_allPN.RemoveAll
        MsgBox "已删除重复实体。", vbInformation, "完成"
    Else
        MsgBox "没有产品或零件，将退出。", vbInformation, "提示"
    End If
    g_allPN.RemoveAll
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
