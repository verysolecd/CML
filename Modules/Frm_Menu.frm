Option Explicit
'==========================================================================
' Frm_Menu.frm  -- Apple 极简风双模工具箱（极窄折叠手风琴 + 流式卡片全览）
'--------------------------------------------------------------------------
' 说明：
'   所有字号、尺寸及配色常量均已集中提取至模块头部常量区，
'   修改分组标题背景色只需调整 CLR_GRP_BG_EXPANDED / CLR_GRP_BG_COLLAPSED。
'==========================================================================

' --- 默认首选展开分组 ---
Private Const DEFAULT_EXPANDED_GROUP As String = "MDL"



' --- 【统一尺寸与间距常量区】 ---
Private Const SEARCH_PLACEHOLDER As String = "输入以筛选命令"
Private Const TOP_BAR_H As Single = 56
Private Const BTN_H As Single = 20                 ' 按钮高度
Private Const HDR_H As Single = 15                 ' 分组标题高度
Private Const AUTHOR_H As Single = 14
Private Const MARGIN_X As Single = 2
Private Const GAP_X As Single = 3
Private Const GAP_Y As Single = 2
Private Const SCROLLBAR_W As Single = 12
Private Const MIN_FRAME_H As Single = 96
Private Const MAX_FRAME_H As Single = 540
Private Const MIN_COLS As Long = 1
Private Const MAX_COLS As Long = 3

' --- 【Apple 极简风配色常量区】（VBA 颜色值为 BGR 十进制或 RGB(r,g,b) 转换值） ---
Private Const CLR_BG_MAIN As Long = 16250613          ' #F5F6F8 浅冷灰窗体基底
Private Const CLR_BTN_BG As Long = 16777215           ' #FFFFFF 纯白卡片按钮（默认背景色）
Private Const CLR_GRP_BG_EXPANDED As Long = &HFAA560    ' #DEE9FC 柔和浅天蓝（分组行展开/全览背景色）
Private Const CLR_GRP_BG_COLLAPSED As Long = 16250613 ' #E6E9ED 柔和浅石板灰（分组行折叠收起背景色）15591398
Private Const CLR_TEXT_PRIMARY As Long = 2039325      ' #1D1D1F 深炭黑主文字
Private Const CLR_TEXT_MUTED As Long = 8418923        ' #6B7280 石板灰次级文字
Private Const CLR_TEXT_PLACEHOLDER As Long = 10395294 ' #9E9E9E 搜索占位水印灰
Private Const CLR_ACCENT_BLUE As Long = 16742912      ' #007AFF Apple 系统蓝
Private Const CLR_LINE_GRAY As Long = 14802397        ' #DDDDE1 极细分割线
Private Const CLR_STATUS_WARN As Long = 14277119      ' #FFE0D9 柔和浅珊瑚红（待选提醒）
Private Const CLR_STATUS_OK As Long = 14415316        ' #D6F5DB 柔和浅薄荷绿（已选就绪）

Private Const itl As String = "公众号:键盘造车手"
Private Const mdlname As String = "Frm_Menu"
' --- 【统一字号常量区】（修改此处即可全局调整对应区域字体大小） ---
Private Const FONT_SIZE_SEARCH As Single = 9       ' 搜索框字号
Private Const FONT_SIZE_MODE As Single = 8         ' 顶部"折叠/全览"单选字号
Private Const FONT_SIZE_STATUS As Single = 8       ' 顶部选件状态条字号
Private Const FONT_SIZE_GROUP As Single = 11      ' 分组标题名称字号（同步留意下方 HDR_H 行高）
Private Const FONT_SIZE_BTN As Single = 8.5        ' 宏命令按钮字号
Private Const FONT_SIZE_EMPTY As Single = 8.5      ' 无匹配提示字号
Private Const FONT_SIZE_AUTHOR As Single = 8       ' 底部公众号署名及签名字号
' --- 模块级数据状态 ---
Private mInfoLst As Object                 ' Dictionary(GroupKey -> ArrayList of Dict)
Private mPageMap As Object                 ' Dictionary(GroupKey -> GroupDisplayName)
Private mCloseType As Boolean              ' 点击按钮后是否保持窗体打开
Private mBtnHandlers As Collection         ' Cls_allBTNEVT 事件代理集合
Private mTabHandlers As Collection         ' Cls_TabHandler 手风琴点击代理集合
Private mTopBarHandler As Cls_TopBarHandler

Private mIsAccordionMode As Boolean        ' True = 极窄手风琴折叠模式；False = 多列流式全览模式
Private mExpandedGroup As String           ' 手风琴当前展开的分组名
Private mSuppressSearchEvent As Boolean    ' 切换占位符时抑制触发搜索重绘

' --- 动态创建的顶/底固定控件 ---
Private mTopBar As MSForms.Frame
Private mTxtSearch As MSForms.TextBox
Private mOptAcc As MSForms.OptionButton
Private mOptFlow As MSForms.OptionButton
Private mTopDivider As MSForms.Label

Private mFraMain As MSForms.Frame
Private WithEvents prdObserver As Cls_PDM
Private WithEvents lblProductInfo As MSForms.Label
Private WithEvents lblAuthor As MSForms.Label



'==========================================================================
' 外部初始化入口（与 A00_Menu.bas 调用签名保持一致）
'==========================================================================
Public Sub Set_FormInfo(ByVal InfoLst As Object, _
                        ByVal PageMap As Object, _
                        ByVal formTitle As String, _
                        ByVal CloseType As Boolean)
    Set mInfoLst = InfoLst
    Set mPageMap = PageMap
    mCloseType = CloseType
    Set prdObserver = PDM

    Me.Caption = formTitle
    Me.BackColor = CLR_BG_MAIN

    ' 默认启动极窄手风琴折叠模式
    mIsAccordionMode = True
    mExpandedGroup = ""

    BuildFixedChrome

    ' 优先展开 "MDL" 分组，若不存在则自动回退到首个可用分组
    Dim initGroups As Collection
    Set initGroups = CollectFilteredGroups("")
    If initGroups.count > 0 Then
        Dim g As Variant
        For Each g In initGroups
            If StrComp(CStr(g), DEFAULT_EXPANDED_GROUP, vbTextCompare) = 0 Then
                mExpandedGroup = CStr(g)
                Exit For
            End If
        Next g
        If Len(mExpandedGroup) = 0 Then
            mExpandedGroup = CStr(initGroups(1))
        End If
    End If

    RenderMacroUI ""
    On Error Resume Next
    mOptAcc.SetFocus
    On Error GoTo 0
End Sub


'==========================================================================
' 构建顶部搜索/双模切换栏、状态栏、主容器与底部署名
'==========================================================================
Private Sub BuildFixedChrome()
    Set mTopBar = Me.Controls.Add("Forms.Frame.1", "fraTopBar", True)
    With mTopBar
        .Left = 0
        .Top = 0
        .Height = TOP_BAR_H
        .BorderStyle = fmBorderStyleNone
        .BackColor = CLR_BG_MAIN
    End With

    ' 第 1 行：全宽搜索框（带灰色水印占位提示）
    Set mTxtSearch = mTopBar.Controls.Add("Forms.TextBox.1", "txtSearch", True)
    With mTxtSearch
        .Left = MARGIN_X
        .Top = 3
        .Height = 18
        .BackColor = CLR_BTN_BG
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_LINE_GRAY
        .Font.Size = FONT_SIZE_SEARCH
        .ControlTipText = "输入关键字定位模块（回车运行首个匹配，Esc清空）"
    End With

    ' 第 2 行：双模 Option 单选组（折叠 / 全览）
    Set mOptAcc = mTopBar.Controls.Add("Forms.OptionButton.1", "optAccMode", True)
    With mOptAcc
        .Top = 22
        .Height = 16
        .Width = 42
        .Caption = "折叠"
        .GroupName = "grpViewMode"
        .BackColor = CLR_BG_MAIN
        .ForeColor = CLR_ACCENT_BLUE
        .Font.Size = FONT_SIZE_MODE
        .Font.Bold = True
        .Value = True
        .ControlTipText = "极窄单列手风琴折叠模式（贴边零遮挡）"
    End With

    Set mOptFlow = mTopBar.Controls.Add("Forms.OptionButton.1", "optFlowMode", True)
    With mOptFlow
        .Top = 22
        .Height = 15
        .Width = 42
        .Caption = "全览"
        .GroupName = "grpViewMode"
        .BackColor = CLR_BG_MAIN
        .ForeColor = CLR_TEXT_PRIMARY
        .Font.Size = FONT_SIZE_MODE
        .Value = False
        .ControlTipText = "多列流式卡片全览模式（一屏尽览全部命令）"
    End With

    ' 第 3 行：PDM 当前选中产品状态指示条
    Set lblProductInfo = mTopBar.Controls.Add("Forms.Label.1", "lblProductInfo", True)
    With lblProductInfo
        .Left = MARGIN_X
        .Top = 38
        .Height = 15
        .Font.Size = FONT_SIZE_STATUS
        .TextAlign = fmTextAlignCenter
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_LINE_GRAY
        .WordWrap = False
        .AutoSize = False
    End With
    UpdateProductInfo

    Set mTopDivider = mTopBar.Controls.Add("Forms.Label.1", "lblTopDiv", True)
    With mTopDivider
        .Left = MARGIN_X
        .Top = TOP_BAR_H - 1
        .Height = 1
        .Caption = ""
        .BackColor = CLR_LINE_GRAY
    End With

    ' 中部主内容容器
    Set mFraMain = Me.Controls.Add("Forms.Frame.1", "fraMain", True)
    With mFraMain
        .Left = 0
        .Top = TOP_BAR_H
        .BorderStyle = fmBorderStyleNone
        .BackColor = CLR_BG_MAIN
    End With

    ' 底部品牌署名标签
    Set lblAuthor = Me.Controls.Add("Forms.Label.1", "lblAuthor", True)
    With lblAuthor
        .Caption = itl
        .Height = AUTHOR_H
        .Font.Size = FONT_SIZE_AUTHOR
        .Font.Underline = True
        .ForeColor = CLR_ACCENT_BLUE
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .AutoSize = False
    End With

    ' 绑定顶部搜索框与 Option 单选事件代理
    Set mTopBarHandler = New Cls_TopBarHandler
    Set mTopBarHandler.txtSearch = mTxtSearch
    Set mTopBarHandler.optAccMode = mOptAcc
    Set mTopBarHandler.optFlowMode = mOptFlow
    Set mTopBarHandler.OnSearchChange = Me
    Set mTopBarHandler.OnSearchSubmit = Me
    Set mTopBarHandler.OnViewModeSelect = Me
    Set mTopBarHandler.OnSearchFocus = Me

    ShowSearchPlaceholder
End Sub


'==========================================================================
' 搜索框水印占位控制（进入清空、空值离开恢复）
'==========================================================================
Private Sub ShowSearchPlaceholder()
    If mTxtSearch Is Nothing Or mTopBarHandler Is Nothing Then Exit Sub
    mSuppressSearchEvent = True
    mTopBarHandler.IsPlaceholderActive = True
    mTxtSearch.ForeColor = CLR_TEXT_PLACEHOLDER
    mTxtSearch.text = SEARCH_PLACEHOLDER
    mSuppressSearchEvent = False
End Sub

Public Sub HandleSearchEnter()
    If mTxtSearch Is Nothing Or mTopBarHandler Is Nothing Then Exit Sub
    If mTopBarHandler.IsPlaceholderActive Then
        mSuppressSearchEvent = True
        mTopBarHandler.IsPlaceholderActive = False
        mTxtSearch.text = ""
        mTxtSearch.ForeColor = CLR_TEXT_PRIMARY
        mSuppressSearchEvent = False
    End If
End Sub

Public Sub HandleSearchExit()
    If mTxtSearch Is Nothing Or mTopBarHandler Is Nothing Then Exit Sub
    If Not mTopBarHandler.IsPlaceholderActive Then
        If Len(Trim$(mTxtSearch.text)) = 0 Then
            ShowSearchPlaceholder
        End If
    End If
End Sub

Private Function GetEffectiveSearchKeyword() As String
    If mTxtSearch Is Nothing Or mTopBarHandler Is Nothing Then
        GetEffectiveSearchKeyword = ""
    ElseIf mTopBarHandler.IsPlaceholderActive Then
        GetEffectiveSearchKeyword = ""
    Else
        GetEffectiveSearchKeyword = Trim$(mTxtSearch.text)
    End If
End Function


'==========================================================================
' 外部事件回调接口
'==========================================================================
Public Sub ApplySearch(ByVal keyword As String)
    If mSuppressSearchEvent Then Exit Sub
    RenderMacroUI keyword
End Sub

Public Sub SetViewMode(ByVal isAccordion As Boolean)
    If mIsAccordionMode = isAccordion Then Exit Sub
    mIsAccordionMode = isAccordion
    UpdateOptionStyles
    RenderMacroUI GetEffectiveSearchKeyword()
End Sub

Public Sub ToggleAccordionGroup(ByVal grpName As String)
    If StrComp(mExpandedGroup, grpName, vbTextCompare) = 0 Then
        mExpandedGroup = ""
    Else
        mExpandedGroup = grpName
    End If
    RenderMacroUI GetEffectiveSearchKeyword()
End Sub

Public Sub ExecuteFirstMatchedMacro()
    If mBtnHandlers Is Nothing Then Exit Sub
    If mBtnHandlers.count = 0 Then Exit Sub
    On Error Resume Next
    mBtnHandlers(1).btn.SetFocus
    SendKeys "{ENTER}", True
    On Error GoTo 0
End Sub

Private Sub UpdateOptionStyles()
    If mOptAcc Is Nothing Then Exit Sub
    mOptAcc.ForeColor = IIf(mIsAccordionMode, CLR_ACCENT_BLUE, CLR_TEXT_PRIMARY)
    mOptAcc.Font.Bold = mIsAccordionMode

    mOptFlow.ForeColor = IIf(Not mIsAccordionMode, CLR_ACCENT_BLUE, CLR_TEXT_PRIMARY)
    mOptFlow.Font.Bold = (Not mIsAccordionMode)
End Sub


'==========================================================================
' 统一单按钮标准宽度测算（折叠与全览共用同一基准，文字自然居中）
'==========================================================================
Private Function MeasureTextWidthPt(ByVal txt As String, Optional ByVal fontSize As Single = 8.5) As Single
    Dim scaleRatio As Single
    scaleRatio = fontSize / 8.5

    Dim i As Long
    Dim chCode As Long
    Dim totalW As Single
    totalW = 0
    For i = 1 To Len(txt)
        chCode = AscW(Mid$(txt, i, 1))
        If chCode < 0 Or chCode > 255 Then
            totalW = totalW + 9# * scaleRatio
        Else
            totalW = totalW + 5# * scaleRatio
        End If
    Next i
    MeasureTextWidthPt = totalW
End Function

Private Function CalcUnifiedButtonWidth(ByVal groups As Collection, ByVal kw As String) As Single
    Dim maxTextW As Single
    maxTextW = 54

    Dim grpKey As Variant, btnInfos As Object, info As Variant
    For Each grpKey In mInfoLst.keys
        If mPageMap.Exists(grpKey) Then
            Set btnInfos = mInfoLst(grpKey)
            For Each info In btnInfos
                If IsMatchKeyword(info, kw) Then
                    Dim w As Single
                    w = MeasureTextWidthPt(Trim$(CStr(info("Caption"))), FONT_SIZE_BTN)
                    If w > maxTextW Then maxTextW = w
                End If
            Next info
        End If
    Next grpKey

    Dim grpName As Variant
    For Each grpName In groups
        Dim gw As Single
        gw = MeasureTextWidthPt("+ " & Trim$(CStr(grpName)) & " +", FONT_SIZE_GROUP)
        If gw > maxTextW Then maxTextW = gw
    Next grpName

    CalcUnifiedButtonWidth = maxTextW + 10
End Function


'==========================================================================
' 核心双模流式渲染引擎（折叠手风琴 / 多列卡片全览）
'==========================================================================
Private Sub RenderMacroUI(ByVal keyword As String)
    Set mBtnHandlers = New Collection
    Set mTabHandlers = New Collection

    On Error Resume Next
    Dim c As Control
    For Each c In mFraMain.Controls
        mFraMain.Controls.Remove c.Name
    Next c
    On Error GoTo 0

    Dim kwTrim As String
    kwTrim = Trim$(keyword)
    Dim isSearching As Boolean
    isSearching = (Len(kwTrim) > 0)

    Dim groups As Collection
    Set groups = CollectFilteredGroups(kwTrim)

    If groups.count = 0 Then
        RenderEmptyResult kwTrim
        Exit Sub
    End If

    Dim unifiedBtnW As Single
    unifiedBtnW = CalcUnifiedButtonWidth(groups, kwTrim)

    Dim activeCols As Long
    If mIsAccordionMode Then
        activeCols = 1
    Else
        activeCols = CalcOptimalColCount(groups, kwTrim)
    End If

    Dim estTotalH As Single
    estTotalH = EstimateTotalContentHeight(groups, kwTrim, activeCols, mIsAccordionMode, isSearching)
    Dim needScroll As Boolean
    needScroll = ((estTotalH + 4) > MAX_FRAME_H)
    Dim sbWidth As Single
    sbWidth = IIf(needScroll, SCROLLBAR_W, 0)

    Dim minTopW As Single
    minTopW = MARGIN_X * 2 + 94

    Dim contentW As Single
    If mIsAccordionMode Then
        contentW = MARGIN_X * 2 + unifiedBtnW + sbWidth
    Else
        contentW = MARGIN_X * 2 + activeCols * unifiedBtnW + (activeCols - 1) * GAP_X + sbWidth
    End If
    If contentW < minTopW Then contentW = minTopW

    ApplyResponsiveWidth contentW

    Dim innerW As Single
    innerW = mFraMain.InsideWidth - sbWidth
    Dim actualBtnW As Single
    actualBtnW = (innerW - MARGIN_X * 2 - (activeCols - 1) * GAP_X) / activeCols

    Dim curY As Single
    curY = 2
    Dim ctrlIdx As Long
    ctrlIdx = 0

    Dim grpName As Variant
    For Each grpName In groups
        Dim gStr As String
        gStr = CStr(grpName)

        Dim isExpanded As Boolean
        If Not mIsAccordionMode Or isSearching Then
            isExpanded = True
        Else
            isExpanded = (StrComp(gStr, mExpandedGroup, vbTextCompare) = 0)
        End If

        ctrlIdx = ctrlIdx + 1
        If mIsAccordionMode Then
            RenderCenteredAccordionHeader gStr, isExpanded, curY, innerW, ctrlIdx
        Else
            RenderCenteredFlowHeader gStr, curY, innerW, ctrlIdx
        End If

        If isExpanded Then
            Dim colIdx As Long
            colIdx = 0

            Dim grpKey As Variant, btnInfos As Object, info As Variant
            For Each grpKey In mInfoLst.keys
                If mPageMap.Exists(grpKey) Then
                    If StrComp(CStr(mPageMap(grpKey)), gStr, vbTextCompare) = 0 Then
                        Set btnInfos = mInfoLst(grpKey)
                        For Each info In btnInfos
                            If IsMatchKeyword(info, kwTrim) Then
                                ctrlIdx = ctrlIdx + 1

                                Dim cmdBtn As MSForms.CommandButton
                                Set cmdBtn = mFraMain.Controls.Add("Forms.CommandButton.1", "cmdCard_" & ctrlIdx, True)

                                ' 1. 先应用默认卡片样式
                                With cmdBtn
                                    .BackColor = CLR_BTN_BG
                                    .ForeColor = CLR_TEXT_PRIMARY
                                    .Font.Size = FONT_SIZE_BTN
                                End With

                                ' 2. 再应用模块顶部标签中声明的自定义属性（如 {BackColor:...}、{ForeColor:...} 等）
                                Dim pty As Variant
                                For Each pty In info.keys
                                    Try_SetProperty cmdBtn, CStr(pty), info.item(pty)
                                Next pty

                                ' 3. 最后锁定排版坐标、尺寸与干净文本
                                With cmdBtn
                                    .Left = MARGIN_X + colIdx * (actualBtnW + GAP_X)
                                    .Top = curY
                                    .Width = actualBtnW
                                    .Height = BTN_H
                                    .Caption = Trim$(CStr(info("Caption")))
                                    If info.Exists("ControlTipText") Then
                                        .ControlTipText = CStr(info("ControlTipText"))
                                    End If
                                End With

                                Dim btnEvt As Cls_allBTNEVT
                                Set btnEvt = New Cls_allBTNEVT
                                btnEvt.set_ButtonEvent cmdBtn, info, Me, mCloseType
                                mBtnHandlers.Add btnEvt

                                colIdx = colIdx + 1
                                If colIdx >= activeCols Then
                                    colIdx = 0
                                    curY = curY + BTN_H + GAP_Y
                                End If
                            End If
                        Next info
                    End If
                End If
            Next grpKey

            If colIdx > 0 Then
                curY = curY + BTN_H + GAP_Y
            End If
            curY = curY + 2
        End If
    Next grpName

    Dim targetFrameH As Single
    targetFrameH = curY + 2
    If targetFrameH < MIN_FRAME_H Then targetFrameH = MIN_FRAME_H
    If targetFrameH > MAX_FRAME_H Then targetFrameH = MAX_FRAME_H

    If (curY + 2) > targetFrameH Then
        mFraMain.ScrollBars = fmScrollBarsVertical
        mFraMain.ScrollWidth = mFraMain.InsideWidth - SCROLLBAR_W
        mFraMain.ScrollHeight = curY + 4
    Else
        mFraMain.ScrollBars = fmScrollBarsNone
        mFraMain.ScrollWidth = mFraMain.InsideWidth
        mFraMain.ScrollHeight = targetFrameH
    End If

    FinalizeChromeHeight targetFrameH
End Sub


'==========================================================================
' 通用属性反射赋值器（支持 {BackColor:...} / {ForeColor:...} 等自定义标签）
'==========================================================================
Private Sub Try_SetProperty(ByVal ctrl As Object, _
                            ByVal PptyName As String, _
                            ByVal Value As Variant)
    Select Case LCase$(PptyName)
        Case "gp", "ep", "mdl_name", "pjt_path", "springwdbtn", "_grouptitle", _
             "left", "top", "width", "height", "name"
            Exit Sub
    End Select

    On Error Resume Next
    Err.Number = 0
    Dim tmp As Variant
    tmp = CallByName(ctrl, PptyName, VbGet)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If

    Select Case TypeName(tmp)
        Case "Empty"
            On Error GoTo 0
            Exit Sub
        Case "Long"
            Dim sVal As String
            sVal = Trim$(CStr(Value))
            If Left$(sVal, 1) = "#" Then
                Dim parsedCol As Variant
                parsedCol = KCL.ParseHex(sVal)
                If Not IsEmpty(parsedCol) Then
                    Value = CLng(parsedCol)
                Else
                    On Error GoTo 0
                    Exit Sub
                End If
            Else
                Value = CLng(Value)
            End If
        Case "Boolean"
            Value = CBool(Value)
        Case "Currency"
            Value = CCur(Value)
    End Select

    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Sub
    End If

    CallByName ctrl, PptyName, VbLet, Value
    Err.Clear
    On Error GoTo 0
End Sub


Private Sub RenderEmptyResult(ByVal kwTrim As String)
    Dim minTopW As Single
    minTopW = MARGIN_X * 2 + 94
    ApplyResponsiveWidth minTopW

    Dim innerW As Single
    innerW = mFraMain.InsideWidth

    Dim lblEmpty As MSForms.Label
    Set lblEmpty = mFraMain.Controls.Add("Forms.Label.1", "lblEmpty", True)
    With lblEmpty
        .Caption = "无匹配宏 [" & kwTrim & "]"
        .Left = MARGIN_X
        .Top = 18
        .Width = innerW - MARGIN_X * 2
        .Height = 18
        .TextAlign = fmTextAlignCenter
        .BackColor = CLR_BG_MAIN
        .ForeColor = CLR_TEXT_MUTED
        .Font.Size = FONT_SIZE_EMPTY
    End With

    mFraMain.ScrollBars = fmScrollBarsNone
    mFraMain.ScrollWidth = innerW
    mFraMain.ScrollHeight = MIN_FRAME_H
    FinalizeChromeHeight MIN_FRAME_H
End Sub


'==========================================================================
' 布局定位与响应式尺寸调节
'==========================================================================
Private Sub ApplyResponsiveWidth(ByVal targetInsideW As Single)
    Dim borderW As Single
    borderW = Me.Width - Me.InsideWidth
    Me.Width = targetInsideW + borderW

    Dim realInsideW As Single
    realInsideW = Me.InsideWidth

    mTopBar.Width = realInsideW

    ' 第 1 行：全宽搜索框
    mTxtSearch.Left = MARGIN_X
    mTxtSearch.Width = realInsideW - MARGIN_X * 2

    ' 第 2 行：双模 Option 居中并排分布
    Dim availW As Single
    availW = realInsideW - MARGIN_X * 2
    Dim optW As Single
    optW = (availW - 4) / 2
    mOptAcc.Left = MARGIN_X
    mOptAcc.Width = optW
    mOptFlow.Left = MARGIN_X + optW + 4
    mOptFlow.Width = optW

    ' 第 3 行：状态提示条与底线
    lblProductInfo.Left = MARGIN_X
    lblProductInfo.Width = realInsideW - MARGIN_X * 2
    mTopDivider.Left = MARGIN_X
    mTopDivider.Width = realInsideW - MARGIN_X * 2

    mFraMain.Width = realInsideW
    lblAuthor.Left = MARGIN_X
    lblAuthor.Width = realInsideW - MARGIN_X * 2
End Sub


Private Sub FinalizeChromeHeight(ByVal targetFrameH As Single)
    mFraMain.Height = targetFrameH
    lblAuthor.Top = TOP_BAR_H + targetFrameH + 2

    Dim borderH As Single
    borderH = Me.Height - Me.InsideHeight
    Me.Height = TOP_BAR_H + targetFrameH + AUTHOR_H + 4 + borderH
End Sub


'==========================================================================
' 分组标题行渲染（带自定义可调行背景色）
'==========================================================================
Private Sub RenderCenteredAccordionHeader(ByVal grpName As String, ByVal isExpanded As Boolean, ByRef curY As Single, ByVal innerW As Single, ByVal idx As Long)
    Dim dispText As String
    If isExpanded Then
        dispText = "△△" & grpName & "△△"
    Else
        dispText = "▼▼" & grpName & "▼▼"
    End If

    Dim accentColor As Long
    Dim rowBgColor As Long
    If isExpanded Then
        accentColor = CLR_ACCENT_BLUE
        rowBgColor = CLR_GRP_BG_EXPANDED
    Else
        accentColor = CLR_TEXT_MUTED
        rowBgColor = CLR_GRP_BG_COLLAPSED
    End If

    Dim lblHdr As MSForms.Label
    Set lblHdr = mFraMain.Controls.Add("Forms.Label.1", "lblAccHdr_" & idx, True)
    With lblHdr
        .Caption = dispText
        .Left = MARGIN_X
        .Top = curY + 1
        .Width = innerW - MARGIN_X * 2
        .Height = HDR_H
        .TextAlign = fmTextAlignCenter
        .BackStyle = fmBackStyleOpaque
        .BackColor = rowBgColor
        .ForeColor = accentColor
        .Font.Size = FONT_SIZE_GROUP
        .Font.Bold = isExpanded
        .ControlTipText = "点击" & IIf(isExpanded, "收起", "展开") & " [" & grpName & "]"
    End With

    Dim tabH As Cls_TabHandler
    Set tabH = New Cls_TabHandler
    Set tabH.LblHeader = lblHdr
    tabH.GroupName = grpName
    Set tabH.OnGroupSelect = Me
    mTabHandlers.Add tabH

    curY = curY + HDR_H + 2
End Sub


Private Sub RenderCenteredFlowHeader(ByVal grpName As String, ByRef curY As Single, ByVal innerW As Single, ByVal idx As Long)
    Dim lblGrp As MSForms.Label
    Set lblGrp = mFraMain.Controls.Add("Forms.Label.1", "lblFlowHdr_" & idx, True)
    With lblGrp
        .Caption = "- " & grpName & " -"
        .Left = MARGIN_X
        .Top = curY + 1
        .Width = innerW - MARGIN_X * 2
        .Height = HDR_H
        .TextAlign = fmTextAlignCenter
        .BackStyle = fmBackStyleOpaque
        .BackColor = CLR_GRP_BG_EXPANDED
        .ForeColor = CLR_ACCENT_BLUE
        .Font.Bold = True
        .Font.Size = FONT_SIZE_GROUP
    End With

    curY = curY + HDR_H + 2
End Sub


Private Function EstimateTotalContentHeight(ByVal groups As Collection, _
                                            ByVal kw As String, _
                                            ByVal cols As Long, _
                                            ByVal isAccordion As Boolean, _
                                            ByVal isSearching As Boolean) As Single
    Dim y As Single
    y = 2
    Dim grpName As Variant
    For Each grpName In groups
        Dim gStr As String
        gStr = CStr(grpName)
        Dim isExp As Boolean
        If Not isAccordion Or isSearching Then
            isExp = True
        Else
            isExp = (StrComp(gStr, mExpandedGroup, vbTextCompare) = 0)
        End If

        y = y + HDR_H + 2
        If isExp Then
            Dim cnt As Long: cnt = 0
            Dim grpKey As Variant, btnInfos As Object, info As Variant
            For Each grpKey In mInfoLst.keys
                If mPageMap.Exists(grpKey) Then
                    If StrComp(CStr(mPageMap(grpKey)), gStr, vbTextCompare) = 0 Then
                        Set btnInfos = mInfoLst(grpKey)
                        For Each info In btnInfos
                            If IsMatchKeyword(info, kw) Then cnt = cnt + 1
                        Next info
                    End If
                End If
            Next grpKey
            Dim rows As Long
            rows = (cnt + cols - 1) \ cols
            y = y + rows * (BTN_H + GAP_Y) + 2
        End If
    Next grpName
    EstimateTotalContentHeight = y
End Function


Private Function CalcOptimalColCount(ByVal groups As Collection, ByVal kw As String) As Long
    If groups Is Nothing Or groups.count = 0 Then
        CalcOptimalColCount = 2
        Exit Function
    End If

    Dim maxInGroup As Long: maxInGroup = 0
    Dim grpName As Variant
    For Each grpName In groups
        Dim cnt As Long: cnt = 0
        Dim grpKey As Variant, btnInfos As Object, info As Variant
        For Each grpKey In mInfoLst.keys
            If mPageMap.Exists(grpKey) Then
                If StrComp(CStr(mPageMap(grpKey)), CStr(grpName), vbTextCompare) = 0 Then
                    Set btnInfos = mInfoLst(grpKey)
                    For Each info In btnInfos
                        If IsMatchKeyword(info, kw) Then cnt = cnt + 1
                    Next info
                End If
            End If
        Next grpKey
        If cnt > maxInGroup Then maxInGroup = cnt
    Next grpName

    If maxInGroup < MIN_COLS Then maxInGroup = MIN_COLS
    If maxInGroup > MAX_COLS Then maxInGroup = MAX_COLS
    CalcOptimalColCount = maxInGroup
End Function


Private Function IsMatchKeyword(ByVal info As Object, ByVal kw As String) As Boolean
    If Len(kw) = 0 Then
        IsMatchKeyword = True
        Exit Function
    End If
    Dim target As String
    target = LCase$(CStr(info("Caption")) & "|" & CStr(info("mdl_name")) & "|" & CStr(info("_GroupTitle")) & "|" & CStr(info("ControlTipText")))
    IsMatchKeyword = (InStr(target, LCase$(kw)) > 0)
End Function


Private Function CollectFilteredGroups(ByVal kw As String) As Collection
    Dim res As Collection
    Set res = New Collection
    If mInfoLst Is Nothing Or mPageMap Is Nothing Then
        Set CollectFilteredGroups = res
        Exit Function
    End If

    Dim grpKey As Variant, keyLong As Long, grpTitle As String
    Dim btnInfos As Object, info As Variant
    For Each grpKey In mInfoLst.keys
        keyLong = CLng(grpKey)
        If mPageMap.Exists(keyLong) Then
            grpTitle = CStr(mPageMap(keyLong))
            Set btnInfos = mInfoLst(grpKey)
            For Each info In btnInfos
                If IsMatchKeyword(info, kw) Then
                    On Error Resume Next
                    res.Add grpTitle, grpTitle
                    Err.Clear
                    On Error GoTo 0
                    Exit For
                End If
            Next info
        End If
    Next grpKey

    Set CollectFilteredGroups = res
End Function


'==========================================================================
' PDM 选中产品状态实时联动 & 署名点击事件
'==========================================================================
Private Sub prdObserver_ProductChanged()
    UpdateProductInfo
End Sub

Private Sub UpdateProductInfo()
    If lblProductInfo Is Nothing Then Exit Sub
    Dim msg As String, bgCol As Long, fgCol As Long
    bgCol = CLR_STATUS_WARN
    fgCol = CLR_TEXT_PRIMARY
    msg = "操作产品待选择"

    If Not prdObserver Is Nothing Then
        If Not prdObserver.CurrentProduct Is Nothing Then
            On Error Resume Next
            msg = prdObserver.CurrentProduct.partNumber & " 待修改"
            bgCol = CLR_STATUS_OK
            On Error GoTo 0
        End If
    End If

    lblProductInfo.Caption = msg
    lblProductInfo.BackColor = bgCol
    lblProductInfo.ForeColor = fgCol
End Sub

Private Sub UserForm_Click()
    toMP
End Sub

Private Sub lblAuthor_Click()
    toMP
End Sub

Private Sub lblProductInfo_Click()
    toMP
End Sub
