Option Explicit
'==========================================================================
' A00_Menu.bas  -- 单 .catvba 工程内部扫描启动入口（纯净无热加载版）
'==========================================================================

' --- Configuration ---
Private Const formTitle As String = "键盘造车手"
Private Const MENU_HIDE_TYPE As Boolean = True
Private Const Menu_Modeless As Boolean = True

' --- Group Definitions ---
Private Const GroupName As String = _
            "{1 : R&W }" & _
            "{3 : ASM }" & _
            "{4 : MDL }" & _
            "{5 : DRW }" & _
            "{6 : OTRS}" & _
            "{7 : CATIA }"

Private PageMap As Object
Private Const mdlname As String = "A00_Menu"


Sub CATmain()
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set PageMap = get_Tagcfg(GroupName, True)

    Dim MenuItems As Collection
    Set MenuItems = GetMenuItems()
    If MenuItems Is Nothing Then
        MsgBox "未找到可用的宏信息", vbExclamation, formTitle
        Exit Sub
    End If

    Dim SoLst As Object
    Set SoLst = OrganizeForView(MenuItems)
    If SoLst Is Nothing Then Exit Sub

    Dim Menu
    Set Menu = New Frm_Menu
    Call Menu.Set_FormInfo(SoLst, PageMap, formTitle, MENU_HIDE_TYPE)

    If Menu_Modeless Then
        Menu.Show vbModeless
    Else
        Menu.Show vbModal
    End If
End Sub


' --- Core Logic: Scanning Current .catvba Project Only ---
Private Function GetMenuItems() As Collection
    Dim Apc As Object: Set Apc = KCL.GetApc()
    If Apc Is Nothing Then Exit Function

    Dim ExecPjt As Object: Set ExecPjt = Apc.ExecutingProject
    Dim pjtPath As String: pjtPath = ExecPjt.DisplayName

    Dim comps As Object: Set comps = ExecPjt.VBProject.VBComponents
    Dim comp As Object
    Dim result As New Collection

    For Each comp In comps
        If comp.Type = 1 Then ' vbext_ct_StdModule
            ProcessModule comp, pjtPath, result
        End If
    Next

    If result.count > 0 Then
        Set GetMenuItems = result
    Else
        Set GetMenuItems = Nothing
    End If
End Function


Private Sub ProcessModule(ByVal comp As Object, ByVal pjtPath As String, ByRef colls As Collection)
    Dim mdl As Object: Set mdl = comp.CodeModule
    If mdl.CountOfDeclarationLines < 1 Then Exit Sub

    Dim decCode As String
    decCode = mdl.lines(1, mdl.CountOfDeclarationLines)

    Dim menuItem As New cls_MnUI
    If Not menuItem.InitFromCode(decCode, mdl.Name, pjtPath) Then Exit Sub

    Dim grpKey As Variant
    If IsNumeric(menuItem.GroupName) Then
        grpKey = CLng(menuItem.GroupName)
    Else
        grpKey = menuItem.GroupName
    End If

    If Not PageMap.Exists(grpKey) Then Exit Sub

    If Not MethodExists(mdl, menuItem.EntryPoint) Then
        If MethodExists(mdl, "CATMain") Then
            menuItem.EntryPoint = "CATMain"
        Else
            Exit Sub
        End If
    End If

    colls.Add menuItem
End Sub


Private Function MethodExists(ByVal mdl As Object, ByVal procName As String) As Boolean
    On Error Resume Next
    Dim lineNum As Long
    lineNum = mdl.ProcBodyLine(procName, 0)
    MethodExists = (lineNum > 0)
    On Error GoTo 0
End Function


' --- Adapter Logic: Collection -> Sorted Dictionary + Enrich Metadata ---
Private Function OrganizeForView(ByVal colls As Collection) As Object
    Dim SoLst As Object
    Set SoLst = CreateObject("System.Collections.SortedList")

    Dim item As cls_MnUI
    Dim grpKey As Variant
    Dim grpTitle As String
    Dim subList As Object

    For Each item In colls
        If IsNumeric(item.GroupName) Then
            grpKey = CLng(item.GroupName)
        Else
            grpKey = item.GroupName
        End If
        grpTitle = CStr(PageMap(grpKey))

        Dim itemDict As Object
        Set itemDict = item.ToDictionary()

        ' 兼容原有标签与 CATEM 扩展元数据字段（按钮显示文字/提示/分组名称）
        Dim dispCap As String
        dispCap = ""
        If itemDict.Exists("Caption") Then dispCap = Trim$(CStr(itemDict("Caption")))
        If dispCap = "" And itemDict.Exists("cap") Then dispCap = Trim$(CStr(itemDict("cap")))
        If dispCap = "" Then dispCap = CStr(itemDict("mdl_name"))
        itemDict("Caption") = dispCap

        Dim tipStr As String
        tipStr = ""
        If itemDict.Exists("ControlTipText") Then tipStr = Trim$(CStr(itemDict("ControlTipText")))
        If tipStr = "" And itemDict.Exists("tip") Then tipStr = Trim$(CStr(itemDict("tip")))
        If tipStr = "" Then tipStr = CStr(itemDict("mdl_name")) & "." & CStr(itemDict("ep"))
        itemDict("ControlTipText") = tipStr
        itemDict("_GroupTitle") = grpTitle

        If SoLst.ContainsKey(grpKey) Then
            SoLst(grpKey).Add itemDict
        Else
            Set subList = KCL.Initlst()
            subList.Add itemDict
            SoLst.Add grpKey, subList
        End If
    Next

    Dim finalDic As Object: Set finalDic = KCL.InitDic(vbTextCompare)
    Dim i As Long
    Dim key As Variant
    Dim rawList As Object
    For i = 0 To SoLst.count - 1
        key = SoLst.GetKey(i)
        Set rawList = SoLst.GetByIndex(i)
        finalDic.Add key, SortDictList(rawList)
    Next

    Set OrganizeForView = finalDic
End Function


Private Function SortDictList(ByVal lst As Object) As Object
    Dim i As Long, j As Long
    Dim temp As Object

    For i = 0 To lst.count - 1
        For j = i + 1 To lst.count - 1
            If StrComp(CStr(lst(i)("mdl_name")), CStr(lst(j)("mdl_name")), vbTextCompare) > 0 Then
                Set temp = lst(i)
                Set lst(i) = lst(j)
                Set lst(j) = temp
            End If
        Next j
    Next i

    Set SortDictList = lst
End Function


Private Function get_Tagcfg(ByVal txt As String, Optional ByVal KeyToLong As Boolean = False) As Object
    Dim dic As Object: Set dic = KCL.InitDic(vbTextCompare)
    Dim Reg As Object: Set Reg = CreateObject("VBScript.RegExp")

    With Reg
        .Pattern = "\{(.*?)\:(.*?)\}"
        .Global = True
    End With

    Dim matches As Object: Set matches = Reg.Execute(txt)
    Dim match As Object
    Dim key As Variant, val As Variant
    For Each match In matches
        If match.SubMatches.count >= 2 Then
            key = Trim$(match.SubMatches(0))
            val = Trim$(match.SubMatches(1))
            If KeyToLong And IsNumeric(key) Then key = CLng(key)
            If dic.Exists(key) Then dic(key) = val Else dic.Add key, val
        End If
    Next

    Set get_Tagcfg = dic
End Function
