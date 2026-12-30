
'{GP:3}
'{Ep:Upall}
'{Caption:更新零件}
'{ControlTipText:遍历结构树并更新}
'{BackColor:}

Option Explicit

Private Const mdlname As String = "ASM_Updateme"

Sub Upall()
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    If CATIA.Documents.count = 0 Then Exit Sub

    KCL.CatiaFreeze True
    On Error GoTo ErrHandler

    Dim doc As Document
    Dim docType As String
    Dim updatedCnt As Long: updatedCnt = 0
    Dim failCnt As Long: failCnt = 0

    For Each doc In CATIA.Documents
        docType = TypeName(doc)
        On Error Resume Next
        Err.Clear
        Select Case docType
            Case "PartDocument"
                If Not doc.part.IsUpToDate(doc.part) Then
                    doc.part.Update
                    If Err.Number = 0 Then updatedCnt = updatedCnt + 1 Else failCnt = failCnt + 1
                End If
            Case "ProductDocument"
                doc.Product.Update
                If Err.Number = 0 Then updatedCnt = updatedCnt + 1 Else failCnt = failCnt + 1
        End Select
        Err.Clear
        On Error GoTo ErrHandler
    Next doc

    KCL.CatiaFreeze False
    If failCnt > 0 Then
        MsgBox "更新完成！成功更新 " & updatedCnt & " 个文档，有 " & failCnt & " 个文档更新失败（可能存在断链或特征错误）。", vbExclamation, "更新结果"
    Else
        CATIA.StatusBar = "全部文档已更新完成（共更新 " & updatedCnt & " 个）。"
    End If
    Exit Sub

ErrHandler:
    KCL.CatiaFreeze False
    MsgBox "更新过程发生异常：" & Err.Description, vbCritical, "错误"
End Sub
