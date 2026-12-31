'{GP:3}
'{EP:LocalBackupSave}
'{Caption:备份/保存本地}
'{ControlTipText:自定义或使用默认父级时间戳目录执行SendTo备份或按件号批量保存本地}
'{BackColor:}
'%Title 备份与本地保存配置
' %UI @H Option   opt_sendto    备份到(SendTo) [True] // 保留关联结构完整打包备份（需文档已保存）
' %UI @v Option   opt_localsave 按件号保存本地 [False] // 自底向上按零件号重新保存全部零件与装配
' %UI @V Label    lbl_path      目标保存路径:
' %UI @v TextBox  txt_path      2
' %UI @v Button   btn_browse    选择... // 浏览选择文件夹（默认定位到原文档父路径）
' %UI @V Button   btncancel     取消
' %UI @H Button   btnOK         确认执行 #D9EAD3

Option Explicit

Private mWD As Cls_DynaWD
Private mParentDir As String
Private mDefFolder As String
Private Const mdlname As String = "ASM_LocalBCK"

Public Sub LocalBackupSave()
    If Not KCL.CanExecute("ProductDocument,DrawingDocument,PartDocument") Then Exit Sub
    
    Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
    Dim fso As Object: Set fso = KCL.GetFso()
    Dim ts As String: ts = KCL.timestamp("min")
    
    Dim pn As String
    On Error Resume Next
    pn = IIf(KCL.IsObj_T(oDoc, "DrawingDocument"), fso.GetBaseName(oDoc.Name), oDoc.Product.partNumber)
    On Error GoTo 0
    pn = Trim$(KCL.ReplaceBadChar(pn))
    If pn = "" Then pn = "Backup"
    
    Dim docDir As String: docDir = Trim$(oDoc.path)
    If docDir <> "" And KCL.isExists(docDir) Then
        mParentDir = KCL.ofParentPath(docDir)
        mDefFolder = IIf(fso.GetFileName(docDir) <> "", fso.GetFileName(docDir), pn) & "_" & ts
    Else
        mParentDir = CreateObject("WScript.Shell").SpecialFolders("Desktop")
        mDefFolder = pn & "_" & ts
    End If
    
    Set mWD = KCL.new_spWD(mdlname)
    mWD.ShowToolbar mdlname
    mWD.GetCtrlbyname("opt_sendto").Value = True
    mWD.GetCtrlbyname("opt_localsave").Value = False
    mWD.GetCtrlbyname("txt_path").text = fso.BuildPath(mParentDir, mDefFolder)
End Sub

Public Sub btn_browse_click()
    If mWD Is Nothing Then Exit Sub
    Dim picked As String: picked = KCL.selFdl(mParentDir, "请选择目标文件夹")
    If picked = "" Then Exit Sub
    
    Dim fso As Object: Set fso = KCL.GetFso()
    If StrComp(fso.BuildPath(picked, ""), fso.BuildPath(mParentDir, ""), vbTextCompare) = 0 Then
        mWD.GetCtrlbyname("txt_path").text = fso.BuildPath(picked, mDefFolder)
    Else
        mWD.GetCtrlbyname("txt_path").text = picked
    End If
End Sub

Public Sub btncancel_click()
    Set mWD = Nothing
End Sub

Public Sub btnOK_click()
    If mWD Is Nothing Then Exit Sub
    Dim isSendTo As Boolean: isSendTo = CBool(mWD.GetCtrlbyname("opt_sendto").Value)
    Dim targetPath As String
    targetPath = Trim$(Replace(Replace(CStr(mWD.GetCtrlbyname("txt_path").text), vbCr, ""), vbLf, ""))
    If targetPath = "" Then MsgBox "请输入有效路径！", vbExclamation: Exit Sub
    
    Set mWD = Nothing
    If isSendTo Then
        RunSendTo targetPath
    Else
        RunLocalSave targetPath
    End If
End Sub

Private Sub RunSendTo(ByVal bckpath As String)
    Dim origAlert As Boolean: origAlert = CATIA.DisplayFileAlerts
    CATIA.DisplayFileAlerts = True
    
    Dim oDoc As Object: Set oDoc = CATIA.ActiveDocument
    If oDoc.path = "" Or Not KCL.isExists(oDoc.path) Then
        MsgBox "当前文档尚未保存到本地，无法执行 SendTo 备份！", vbExclamation
        CATIA.DisplayFileAlerts = origAlert
        Exit Sub
    End If
    
    On Error GoTo ErrH
    If Not KCL.isExists(bckpath) Then KCL.GetPath bckpath
    Dim oSend As Object: Set oSend = CATIA.CreateSendTo()
    oSend.KeepDirectory 1
    oSend.SetInitialFile KCL.GetFso().BuildPath(oDoc.path, oDoc.Name)
    oSend.SetDirectoryFile bckpath
    oSend.Run
    
    MsgBox "已经备份到：" & vbCrLf & bckpath, vbInformation
    KCL.SmartOPenPath bckpath
Cleanup:
    CATIA.DisplayFileAlerts = origAlert
    Exit Sub
ErrH:
    MsgBox "备份失败：" & Err.Description, vbCritical
    Resume Cleanup
End Sub

Private Sub RunLocalSave(ByVal savePath As String)
    If Not KCL.CanExecute("ProductDocument,PartDocument") Then Exit Sub
    Dim origAlert As Boolean: origAlert = CATIA.DisplayFileAlerts
    CATIA.DisplayFileAlerts = False
    
    On Error GoTo ErrH
    If Not KCL.isExists(savePath) Then KCL.GetPath savePath
    Dim rootProd As Product: Set rootProd = CATIA.ActiveDocument.Product
    On Error Resume Next
    rootProd.ApplyWorkMode 3
    On Error GoTo ErrH
    
    Dim docs As Object: Set docs = KCL.InitDic(vbTextCompare)
    Dim maxLvl As Integer: maxLvl = 0
    RecurTreeLV 1, rootProd, docs, maxLvl
    SaveByLV docs, maxLvl, savePath, rootProd
    
    MsgBox "批量保存完成！" & vbCrLf & "保存路径：" & savePath, vbInformation
    KCL.SmartOPenPath savePath
Cleanup:
    CATIA.DisplayFileAlerts = origAlert
    Exit Sub
ErrH:
    MsgBox "保存失败：" & Err.Description, vbCritical
    Resume Cleanup
End Sub

Private Sub RecurTreeLV(ByVal lvl As Integer, ByRef aProd As Product, ByRef dict As Object, ByRef maxLvl As Integer)
    If lvl > maxLvl Then maxLvl = lvl
    Dim refPrd As Object, refParent As Object
    On Error Resume Next
    Set refPrd = aProd.ReferenceProduct
    If Err.Number <> 0 Or refPrd Is Nothing Then Err.Clear: On Error GoTo 0: Exit Sub
    Set refParent = refPrd.Parent
    On Error GoTo 0
    
    Dim isDoc As Boolean
    isDoc = (TypeName(refParent) = "PartDocument") Or _
            (TypeName(refParent) = "ProductDocument" And (refParent.Product Is refPrd))
    
    If isDoc And lvl > 1 Then
        Dim pn As String: pn = Trim$(refPrd.partNumber)
        If pn = "" Then pn = "Unnamed_" & Format$(Timer * 100, "000000") & "_" & Int(Rnd * 900 + 100)
        If Not dict.Exists(pn) Then
            dict.Add pn, Array(lvl, aProd)
        ElseIf lvl > dict(pn)(0) Then
            dict(pn) = Array(lvl, aProd)
        End If
    End If
    
    Dim i As Integer
    For i = 1 To aProd.Products.count
        RecurTreeLV lvl + 1, aProd.Products.item(i), dict, maxLvl
    Next i
End Sub

Private Sub SaveByLV(ByRef dict As Object, ByVal maxLvl As Integer, ByVal folder As String, ByRef rootProd As Product)
    Dim fso As Object: Set fso = KCL.GetFso()
    Dim lvl As Integer, key As Variant, info As Variant
    
    For lvl = maxLvl To 2 Step -1
        For Each key In dict.keys
            info = dict(key)
            If info(0) = lvl Then
                Dim doc As Document: Set doc = info(1).ReferenceProduct.Parent
                Dim ext As String: ext = IIf(TypeName(doc) = "PartDocument", ".CATPart", IIf(TypeName(doc) = "ProductDocument", ".CATProduct", ""))
                If ext <> "" Then
                    Dim fName As String: fName = KCL.ReplaceBadChar(CStr(key))
                    Dim fullP As String: fullP = fso.BuildPath(folder, IIf(fName <> "", fName, "Unnamed_Part") & ext)
                    If StrComp(doc.FullName, fullP, vbTextCompare) <> 0 Then doc.SaveAs fullP Else doc.Save
                End If
                dict.Remove key
            End If
        Next key
    Next lvl
    
    Dim rDoc As Document: Set rDoc = rootProd.ReferenceProduct.Parent
    Dim rExt As String: rExt = IIf(TypeName(rDoc) = "PartDocument", ".CATPart", ".CATProduct")
    Dim rName As String: rName = KCL.ReplaceBadChar(Trim$(rootProd.ReferenceProduct.partNumber))
    Dim rPath As String: rPath = fso.BuildPath(folder, IIf(rName <> "", rName, "RootProduct") & rExt)
    
    On Error Resume Next
    rootProd.Update
    On Error GoTo 0
    If StrComp(rDoc.FullName, rPath, vbTextCompare) <> 0 Then rDoc.SaveAs rPath Else rDoc.Save
End Sub
