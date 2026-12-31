'{GP:3}
'{Ep:reorderPrds}
'{Caption:产品排序}
'{ControlTipText:按零件号升序排列子产品（支持预选、状态栏锁定或交互点选）}
'{BackColor: }
Option Explicit
Private Const mdlname As String = "ASM_reorderPrd"

Sub reorderPrds()
    If Not KCL.CanExecute("ProductDocument") Then Exit Sub
    If PDM Is Nothing Then Set PDM = New Cls_PDM

    Dim mPrd As Product
    Set mPrd = KCL.ResolvePrd("请选择要对其子件进行排序的父产品")
    If KCL.IsNothing(mPrd) Then Exit Sub

    Dim Pros As Products
    Set Pros = mPrd.Products
    If Pros.count < 2 Then
        MsgBox "产品 [" & mPrd.partNumber & "] 下子件不足 2 个，无需排序。", vbInformation, "提示"
        Exit Sub
    End If
    
    Dim names As Object
    Set names = Get_SortedNamesByPartNumber(Pros)
    If IsAlreadySorted(Pros, names) Then
        CATIA.StatusBar = "产品 [" & mPrd.partNumber & "] 结构树已按零件号有序排列。"
        Exit Sub
    End If
    
    Dim AssyMode As AsmConstraintSettingAtt
    Set AssyMode = CATIA.SettingControllers.item("CATAsmConstraintSettingCtrl")
    Dim OriginalMode As CatAsmPasteComponentMode
    OriginalMode = AssyMode.PasteComponentMode
    
    On Error GoTo ErrHandler
    KCL.CatiaFreeze True
    AssyMode.PasteComponentMode = catPasteWithCstOnCopyAndCut
    
    Dim sel As Object
    Set sel = CATIA.ActiveDocument.Selection
    sel.Clear
    
    Dim i As Long
    For i = 0 To names.count - 1
        sel.Add Pros.item(CStr(names(i)))
    Next
    
    sel.Cut
    With sel
        .Clear
        .Add mPrd
        .Paste
        .Clear
    End With
    
    mPrd.Update

Cleanup:
    AssyMode.PasteComponentMode = OriginalMode
    KCL.CatiaFreeze False
    CATIA.StatusBar = "已完成 [" & mPrd.partNumber & "] 的子产品按零件号排序。"
    Exit Sub

ErrHandler:
    MsgBox "产品排序时发生错误: " & Err.Description, vbExclamation, mdlname
    Resume Cleanup
End Sub

Private Function Get_SortedNamesByPartNumber(ByVal Pros As Products) As Object
    Dim sortLst As Object: Set sortLst = KCL.Initlst()
    Dim Pro As Product
    For Each Pro In Pros
        sortLst.Add Pro.partNumber & vbTab & Pro.Name
    Next
    sortLst.Sort
    
    Dim resLst As Object: Set resLst = KCL.Initlst()
    Dim i As Long, parts() As String
    For i = 0 To sortLst.count - 1
        parts = Split(CStr(sortLst(i)), vbTab)
        resLst.Add parts(1)
    Next
    Set Get_SortedNamesByPartNumber = resLst
End Function

Private Function IsAlreadySorted(ByVal Pros As Products, ByVal sortedNames As Object) As Boolean
    Dim i As Long
    For i = 1 To Pros.count
        If Pros.item(i).Name <> CStr(sortedNames(i - 1)) Then
            IsAlreadySorted = False
            Exit Function
        End If
    Next
    IsAlreadySorted = True
End Function
