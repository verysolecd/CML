
Option Explicit
'==========================================================================
' Frm_Menu.frm  -- Apple 极简风双模工具箱（极窄折叠手风琴 + 流式卡片全览）
'--------------------------------------------------------------------------
' 说明：
'   1. 配色常量直接采用标准网页十六进制字符串（"#RRGGBB"），复用 KCL.ParseHex 自动转换。
'   2. 展开分组采用“实心浅天蓝标题色块 + 整组统一淡蓝实线外框”卡片包裹设计；
'      收起分组保持清爽无边框折叠条。
'   3. 顶部第 2 行集成 [折叠/全览] 与 [快捷] CheckBox 开关（数字防抖直达）。
'   4. 顶部第 3 行状态栏支持左键选件 / 右键清空（无参调用 KCL.SetTargetPrd/FreeTargetPrd）。
'==========================================================================

' --- Win32 高精度计时与短防抖安全等待 ---
#If VBA7 Then
    Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#Else
    Private Declare Function GetTickCount Lib "kernel32" () As Long
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
#End If

' --- 默认首选展开分组 & 防抖时长 ---
Private Const DEFAULT_EXPANDED_GROUP As String = "MDL"
Private Const DEBOUNCE_MS As Long = 450            ' 输入数字后的防抖等待时长（毫秒，支持连输两位数如 12）

' --- 【Apple 极简风配色常量区】（直接使用标准 #RRGGBB 十六进制色值，由 KCL.ParseHex 自动解析） ---
Private Const CLR_BG_MAIN As String = "#F5F6F8"          ' 浅冷灰窗体基底
Private Const CLR_BTN_BG As String = "#FFFFFF"           ' 纯白卡片按钮 / 输入框 / 计数角标
Private Const CLR_GRP_BG_EXPANDED As String = "#DEE9FC"  ' 柔和浅天蓝（分组行展开/全览标题色块）
Private Const CLR_GRP_BG_COLLAPSED As String = "#E6E9ED" ' 柔和浅石板灰（分组行折叠收起背景色）
Private Const CLR_HDR_BORDER As String = "#DFE3EA"       ' 分组标题与计数角标极细边框
Private Const CLR_CARD_BORDER As String = "#DFE3EA"      ' 柔和浅石板灰（展开分组整体卡片极细外框）
Private Const CLR_CARD_BG As String = "#FAFBFD"          ' 极浅冰白（展开分组卡片内部底色）
Private Const CLR_TEXT_PRIMARY As String = "#1D1D1F"     ' 深炭黑主文字
Private Const CLR_TEXT_MUTED As String = "#6B7280"       ' 石板灰次级文字
Private Const CLR_BADGE_TEXT As String = "#374151"       ' 分组计数角标深灰文字
Private Const CLR_TEXT_PLACEHOLDER As String = "#9E9E9E" ' 搜索占位水印灰
Private Const CLR_ACCENT_BLUE As String = "#007AFF"      ' Apple 系统蓝
Private Const CLR_LINE_GRAY As String = "#DDDDE1"        ' 极细分割线
Private Const CLR_STATUS_WARN As String = "#FFE0D9"      ' 柔和浅珊瑚红（待选提醒）
Private Const CLR_STATUS_WARN_BRD As String = "#F6C2B6"  ' 待选提醒配套边框
Private Const CLR_STATUS_OK As String = "#D6F5DB"        ' 柔和浅薄荷绿（已选就绪）
Private Const CLR_STATUS_OK_BRD As String = "#B3E8BC"    ' 已选就绪配套边框

Private Const CLR_AUTHOR_FG As String = "#6B7280"        ' 底部石板灰次级署名文字

' --- 【统一尺寸与间距常量区】 ---
Private Const SEARCH_PLACEHOLDER As String = "输入以筛选命令"
Private Const QUICK_PLACEHOLDER As String = "搜索+数字后直接执行"


Private Const STATUS_TOP As Single = 38            ' 状态条 Y 坐标



Private Const MARGIN_X As Single = 2
Private Const CARD_PAD_X As Single = 1             ' 展开卡片外框内部左右留白
Private Const GAP_X As Single = 2
Private Const GAP_Y As Single = 2
Private Const BADGE_W As Single = 14               ' 分组右侧纯白计数角标宽度
Private Const SCROLLBAR_W As Single = 5

Private Const MIN_FRAME_H As Single = 96
Private Const MAX_FRAME_H As Single = 540
Private Const MIN_COLS As Long = 1
Private Const MAX_COLS As Long = 4

Private Const BTN_H As Single = 20                 ' 按钮高度
Private Const TOP_BAR_H As Single = 3 * BTN_H
Private Const STATUS_H_1 As Single = 15            ' 状态条单行高度
Private Const STATUS_H_2 As Single = 26            ' 状态条双行高度（件号过长时自动扩展）

Private Const HDR_H As Single = 15                 ' 分组标题高度


Private Const AUTHOR_H As Single = 15
Private Const itl As String = "公众号:键盘造车手"
Private Const mdlname As String = "Frm_Menu"

' --- 【统一字号常量区】（修改此处即可全局调整对应区域字体大小） ---
Private Const FONT_SIZE_SEARCH As Single = 8.5     ' 搜索框字号
Private Const FONT_SIZE_MODE As Single = 7.5       ' 顶部"折叠/全览/快捷"字号（适配更窄窗体）


Private Const FONT_SIZE_STATUS As Single = 9     ' 顶部选件状态条字号
Private Const FONT_SIZE_GROUP As Single = 9        ' 分组标题名称字号（适配 HDR_H = 15 不裁切）
Private Const FONT_SIZE_BTN As Single = 8.5        ' 宏命令按钮字号


Private Const FONT_SIZE_BADGE As Single = 7        ' 分组右侧计数角标字号
Private Const FONT_SIZE_EMPTY As Single = 8.5      ' 无匹配提示字号
Private Const FONT_SIZE_AUTHOR As Single = 10     ' 底部公众号署名及签名字号

' --- 模块级数据状态 ---
Private mInfoLst As Object                 ' Dictionary(GroupKey -> ArrayList of Dict)
Private mPageMap As Object                 ' Dictionary(GroupKey -> GroupDisplayName)
Private mCloseType As Boolean              ' 点击按钮后是否保持窗体打开
Private mBtnHandlers As Collection         ' Cls_allBTNEVT 事件代理集合
Private mTabHandlers As Collection         ' Cls_TabHandler 手风琴点击代理集合
Private mTopBarHandler As Cls_TopBarHandler

Private mIsAccordionMode As Boolean        ' True = 极窄手风琴折叠模式；False = 多列流式全览模式
Private mIsQuickRunMode As Boolean         ' False = 普通点击模式；True = 勾选[快捷]数字防抖直达模式
Private mExpandedGroup As String           ' 手风琴当前展开的分组名
Private mSuppressSearchEvent As Boolean    ' 切换占位符时抑制触发搜索重绘
Private mLastRenderedKw As String          ' 记录当前屏幕上已编号渲染的筛选词
Private mInputSeq As Long                  ' 递增输入版本号（用于防抖期间取消过期触发）
Private mPendingQuickIndex As Long         ' 当前防抖待执行的排序序号（供回车立即触发）
Private mPinyinCache As Object             ' 拼音首字母缓存 Dictionary(cacheKey -> pinyinInitials)
Private mCurTopBarH As Single              ' 当前顶部区域实际高度（状态条 1 行 / 2 行自适应）

' --- 动态创建的顶/底固定控件 ---
Private mTopBar As MSForms.Frame
Private mTxtSearch As MSForms.TextBox
Private mOptAcc As MSForms.OptionButton
Private mOptFlow As MSForms.OptionButton
Private WithEvents mChkQuick As MSForms.CheckBox
Private mTopDivider As MSForms.Label

Private mFraMain As MSForms.Frame
Private mFooterDivider As MSForms.Label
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
    If PDM Is Nothing Then Set PDM = New Cls_PDM
    Set prdObserver = PDM

    Me.Caption = formTitle
    Me.BackColor = KCL.ParseHex(CLR_BG_MAIN)

    ' 默认启动极窄手风琴折叠模式 + 读取[快捷]复选框记忆偏好
    mIsAccordionMode = True
    mIsQuickRunMode = False
    On Error Resume Next
    mIsQuickRunMode = (GetSetting("CATIA_Menu", "Prefs", "QuickRunMode", "0") = "1")
    On Error GoTo 0
    mExpandedGroup = ""
    mLastRenderedKw = ""
    mInputSeq = 0
    mPendingQuickIndex = 0
    mCurTopBarH = TOP_BAR_H
    BuildPinyinCache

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
' 构建顶部搜索/双模切换栏、快捷复选框、状态栏、主容器与底部署名
'==========================================================================
Private Sub BuildFixedChrome()
    Dim clrBgMain As Long: clrBgMain = KCL.ParseHex(CLR_BG_MAIN)
    Dim clrBtnBg As Long: clrBtnBg = KCL.ParseHex(CLR_BTN_BG)
    Dim clrLineGray As Long: clrLineGray = KCL.ParseHex(CLR_LINE_GRAY)
    Dim clrAccentBlue As Long: clrAccentBlue = KCL.ParseHex(CLR_ACCENT_BLUE)
    Dim clrTextPrimary As Long: clrTextPrimary = KCL.ParseHex(CLR_TEXT_PRIMARY)

    Set mTopBar = Me.Controls.Add("Forms.Frame.1", "fraTopBar", True)
    With mTopBar
        .Left = 0
        .Top = 0
        .Height = TOP_BAR_H
        .BorderStyle = fmBorderStyleNone
        .BackColor = clrBgMain
    End With

    ' 第 1 行：全宽搜索框（带灰色水印占位提示）
    Set mTxtSearch = mTopBar.Controls.Add("Forms.TextBox.1", "txtSearch", True)
    With mTxtSearch
        .Left = MARGIN_X
        .Top = 3
        .Height = 18
        .BackColor = clrBtnBg
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = clrLineGray
        .Font.Size = FONT_SIZE_SEARCH
        .ControlTipText = "支持关键字或拼音首字母筛选（如 dc、ysss）；回车运行，Esc清空"
    End With

    ' 第 2 行：双模 Option 单选组（折叠 / 全览） + [快捷] CheckBox
    Set mOptAcc = mTopBar.Controls.Add("Forms.OptionButton.1", "optAccMode", True)
    With mOptAcc
        .Top = 22
        .Height = 15
        .Width = 36
        .Caption = "折叠"
        .GroupName = "grpViewMode"
        .BackColor = clrBgMain
        .ForeColor = clrAccentBlue
        .Font.Size = FONT_SIZE_MODE
        .Font.Bold = True
        .Value = True
        .ControlTipText = "极窄单列手风琴折叠模式（贴边零遮挡）"
    End With

    Set mOptFlow = mTopBar.Controls.Add("Forms.OptionButton.1", "optFlowMode", True)
    With mOptFlow
        .Top = 22
        .Height = 15
        .Width = 36
        .Caption = "全览"
        .GroupName = "grpViewMode"
        .BackColor = clrBgMain
        .ForeColor = clrTextPrimary
        .Font.Size = FONT_SIZE_MODE
        .Value = False
        .ControlTipText = "多列流式卡片全览模式（一屏尽览全部命令）"
    End With

    Set mChkQuick = mTopBar.Controls.Add("Forms.CheckBox.1", "chkQuickMode", True)
    With mChkQuick
        .Top = 22
        .Height = 15
        .Width = 38
        .Caption = "快捷"
        .BackColor = clrBgMain
        .Font.Size = FONT_SIZE_MODE
        .Value = mIsQuickRunMode
        .ControlTipText = "勾选启用序号直达：支持 拼音/关键字+序号（如 dc 1、dc1）或直接输入数字，停顿 " & DEBOUNCE_MS & "ms 或回车立即运行"
    End With
    UpdateQuickCheckStyle

    ' 第 3 行：PDM 当前选中产品状态指示条（左键选件 / 右键清空，件号过长自动扩展为 2 行）
    Set lblProductInfo = mTopBar.Controls.Add("Forms.Label.1", "lblProductInfo", True)
    With lblProductInfo
        .Left = MARGIN_X
        .Top = STATUS_TOP
        .Height = STATUS_H_1
        .Font.Size = FONT_SIZE_STATUS
        .TextAlign = fmTextAlignLeft
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = KCL.ParseHex(CLR_STATUS_WARN_BRD)
        .WordWrap = True
        .AutoSize = False
        .ControlTipText = "左键点击：选择/切换目标产品 | 右键点击：清空当前产品选择"
    End With
    UpdateProductInfo

    Set mTopDivider = mTopBar.Controls.Add("Forms.Label.1", "lblTopDiv", True)
    With mTopDivider
        .Left = MARGIN_X
        .Top = mCurTopBarH - 1
        .Height = 1
        .Caption = ""
        .BackColor = clrLineGray
    End With

    ' 中部主内容容器
    Set mFraMain = Me.Controls.Add("Forms.Frame.1", "fraMain", True)
    With mFraMain
        .Left = 0
        .Top = mCurTopBarH
        .BorderStyle = fmBorderStyleNone
        .BackColor = clrBgMain
    End With

    ' 底部分割线与品牌署名栏
    Set mFooterDivider = Me.Controls.Add("Forms.Label.1", "lblFooterDiv", True)
    With mFooterDivider
        .Left = 0
        .Height = 1
        .Caption = ""
        .BackColor = clrLineGray
    End With

    Set lblAuthor = Me.Controls.Add("Forms.Label.1", "lblAuthor", True)
    With lblAuthor
        .Caption = itl
        .Height = AUTHOR_H
        .Font.Name = "Microsoft YaHei UI"
        .Font.Size = FONT_SIZE_AUTHOR
        .Font.Bold = False
        .Font.Underline = False
        .BackStyle = fmBackStyleOpaque
        .BackColor = clrBtnBg
        .ForeColor = KCL.ParseHex(CLR_AUTHOR_FG)
        .BorderStyle = fmBorderStyleNone
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .AutoSize = False
        .ControlTipText = "点击关注公众号获取更多 CATIA 自动化工具"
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
Private Function GetActivePlaceholder() As String
    If mIsQuickRunMode Then
        GetActivePlaceholder = QUICK_PLACEHOLDER
    Else
        GetActivePlaceholder = SEARCH_PLACEHOLDER
    End If
End Function

Private Sub ShowSearchPlaceholder()
    If mTxtSearch Is Nothing Or mTopBarHandler Is Nothing Then Exit Sub
    mSuppressSearchEvent = True
    mTopBarHandler.IsPlaceholderActive = True
    mTxtSearch.ForeColor = KCL.ParseHex(CLR_TEXT_PLACEHOLDER)
    mTxtSearch.text = GetActivePlaceholder()
    mSuppressSearchEvent = False
End Sub

Public Sub HandleSearchEnter()
    If mTxtSearch Is Nothing Or mTopBarHandler Is Nothing Then Exit Sub
    If mTopBarHandler.IsPlaceholderActive Then
        mSuppressSearchEvent = True
        mTopBarHandler.IsPlaceholderActive = False
        mTxtSearch.text = ""
        mTxtSearch.ForeColor = KCL.ParseHex(CLR_TEXT_PRIMARY)
        mSuppressSearchEvent = False
    End If
End Sub

Public Sub HandleSearchExit()
    If mTxtSearch Is Nothing Or mTopBarHandler Is Nothing Then Exit Sub
    If Not mTopBarHandler.IsPlaceholderActive Then
        If Len(Trim$(mTxtSearch.text)) = 0 Then
            mInputSeq = mInputSeq + 1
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
' [快捷] CheckBox 切换逻辑（状态记忆 + 实时刷新）
'==========================================================================
Private Sub mChkQuick_Click()
    SetQuickMode CBool(mChkQuick.Value)
End Sub

Public Sub SetQuickMode(ByVal isQuick As Boolean)
    If mIsQuickRunMode = isQuick Then Exit Sub
    mIsQuickRunMode = isQuick
    mInputSeq = mInputSeq + 1
    On Error Resume Next
    SaveSetting "CATIA_Menu", "Prefs", "QuickRunMode", IIf(isQuick, "1", "0")
    On Error GoTo 0
    UpdateQuickCheckStyle

    If Not mTopBarHandler Is Nothing Then
        If mTopBarHandler.IsPlaceholderActive Then
            ShowSearchPlaceholder
        Else
            RenderMacroUI GetEffectiveSearchKeyword()
        End If
    End If
End Sub

Private Sub UpdateQuickCheckStyle()
    If mChkQuick Is Nothing Then Exit Sub
    mChkQuick.ForeColor = KCL.ParseHex(IIf(mIsQuickRunMode, CLR_ACCENT_BLUE, CLR_TEXT_PRIMARY))
    mChkQuick.Font.Bold = mIsQuickRunMode
End Sub


'==========================================================================
' 外部事件回调接口（含勾选[快捷]后的输入数字防抖触发引擎）
'==========================================================================
Public Sub ApplySearch(ByVal keyword As String)
    If mSuppressSearchEvent Then Exit Sub

    ' 每次输入变化递增版本号，立即作废上一次未到期的防抖计时
    mInputSeq = mInputSeq + 1
    mPendingQuickIndex = 0
    Dim mySeq As Long
    mySeq = mInputSeq

    Dim kwTrim As String
    kwTrim = Trim$(keyword)

    If Len(kwTrim) = 0 Then
        RenderMacroUI ""
        Exit Sub
    End If

    ' 未勾选[快捷]：保持纯文本/拼音首字母过滤行为
    If Not mIsQuickRunMode Then
        RenderMacroUI kwTrim
        Exit Sub
    End If

    ' 勾选[快捷]：解析 "筛选前缀 + 尾部序号"（支持 "dc 1"、"stp 3"、"dc1" 或纯数字 "3"）
    Dim rawText As String
    rawText = mTxtSearch.text
    Dim baseKw As String
    Dim targetIdx As Long
    Dim hasQuickTarget As Boolean
    hasQuickTarget = TryParseQuickInput(rawText, kwTrim, baseKw, targetIdx)

    If hasQuickTarget Then
        ' 先确保界面展示的是目标筛选词对应的编号列表（1. 2. 3...），方便用户确认
        If StrComp(mLastRenderedKw, baseKw, vbTextCompare) <> 0 Then
            RenderMacroUI baseKw
        End If

        mPendingQuickIndex = targetIdx

        ' 启动防抖等待（DEBOUNCE_MS）：若期间用户继续敲键（如从 1 敲到 12，或退格），mInputSeq 变化会自动取消本次触发
        If WaitDebounce(mySeq, DEBOUNCE_MS) Then
            mPendingQuickIndex = 0
            If targetIdx >= 1 And Not mBtnHandlers Is Nothing Then
                If targetIdx <= mBtnHandlers.count Then
                    Dim targetHandler As Cls_allBTNEVT
                    Set targetHandler = mBtnHandlers(targetIdx)

                    ' 复位搜索框与列表后再执行命令
                    ShowSearchPlaceholder
                    RenderMacroUI ""

                    On Error Resume Next
                    targetHandler.TriggerClick
                    On Error GoTo 0
                End If
            End If
        End If
    Else
        RenderMacroUI kwTrim
    End If
End Sub

' 解析输入文本是否构成“筛选前缀 + 目标序号”
Private Function TryParseQuickInput(ByVal rawText As String, _
                                    ByVal kwTrim As String, _
                                    ByRef outBaseKw As String, _
                                    ByRef outIndex As Long) As Boolean
    TryParseQuickInput = False
    outBaseKw = ""
    outIndex = 0

    ' 情况 A：带空格显式分隔，如 "stp 3" 或 "焊点 12"
    Dim spPos As Long
    spPos = InStrRev(rawText, " ")
    If spPos > 1 And spPos < Len(rawText) Then
        Dim numPart As String
        numPart = Trim$(Mid$(rawText, spPos + 1))
        If IsAllDigits(numPart) Then
            Dim prefixPart As String
            prefixPart = Trim$(Left$(rawText, spPos - 1))
            If Len(prefixPart) > 0 Then
                outBaseKw = prefixPart
                outIndex = CLng(numPart)
                TryParseQuickInput = (outIndex > 0)
                Exit Function
            End If
        End If
    End If

    ' 情况 B：无空格连打（如 "23" -> 搜 "2" 执行第 3 个；或 "stp2" -> 搜 "stp" 执行第 2 个）
    ' 仅当完整字符串本身匹配不到任何命令，且拆出尾部数字后的前缀有匹配结果时才触发（保护搜 "2层"、"8101" 等真实含数字名称）
    If Len(kwTrim) >= 2 Then
        Dim digitStart As Long
        digitStart = Len(kwTrim) + 1
        Dim p As Long, ch As String
        For p = Len(kwTrim) To 2 Step -1
            ch = Mid$(kwTrim, p, 1)
            If ch >= "0" And ch <= "9" Then
                digitStart = p
            Else
                Exit For
            End If
        Next p

        If digitStart <= Len(kwTrim) Then
            ' 如果完整关键字（如 "8101"）能直接搜到结果，优先当普通关键字过滤，不抢占
            If CountMatchedMacros(kwTrim) > 0 Then Exit Function

            Dim candPrefix As String
            Dim candNum As String
            candPrefix = Left$(kwTrim, digitStart - 1)
            candNum = Mid$(kwTrim, digitStart)

            If Len(candPrefix) > 0 And IsAllDigits(candNum) Then
                Dim idxVal As Long
                idxVal = CLng(candNum)
                If idxVal > 0 And CountMatchedMacros(candPrefix) >= idxVal Then
                    outBaseKw = candPrefix
                    outIndex = idxVal
                    TryParseQuickInput = True
                    Exit Function
                End If
            End If
        End If
    End If

    ' 情况 C：纯数字直达（如直接输入 "1"、"3"、"12"，针对当前已渲染的编号列表触发）
    If IsAllDigits(kwTrim) Then
        If CountMatchedMacros(kwTrim) = 0 Then
            Dim directIdx As Long
            directIdx = CLng(kwTrim)
            If directIdx > 0 And Not mBtnHandlers Is Nothing Then
                If directIdx <= mBtnHandlers.count Then
                    outBaseKw = mLastRenderedKw
                    outIndex = directIdx
                    TryParseQuickInput = True
                End If
            End If
        End If
    End If
End Function

' 非阻塞防抖等待：期间允许继续输入（例如连输两位数字 1 -> 12）或按 Esc 取消
Private Function WaitDebounce(ByVal expectedSeq As Long, ByVal delayMs As Long) As Boolean
    WaitDebounce = False
    Dim t0 As Long
    t0 = GetTickCount()

    Do
        DoEvents
        If Not Me.Visible Then Exit Function
        If mInputSeq <> expectedSeq Then Exit Function
        If Not mIsQuickRunMode Then Exit Function
        If (GetTickCount() - t0) >= delayMs Then Exit Do
        Sleep 25
    Loop

    WaitDebounce = (mInputSeq = expectedSeq And Me.Visible And mIsQuickRunMode)
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    IsAllDigits = False
    If Len(s) = 0 Or Len(s) > 4 Then Exit Function
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch < "0" Or ch > "9" Then Exit Function
    Next i
    IsAllDigits = True
End Function

Private Function CountMatchedMacros(ByVal kw As String) As Long
    Dim cnt As Long: cnt = 0
    If mInfoLst Is Nothing Or mPageMap Is Nothing Then
        CountMatchedMacros = 0
        Exit Function
    End If
    Dim grpKey As Variant, btnInfos As Object, info As Variant
    For Each grpKey In mInfoLst.keys
        If mPageMap.Exists(grpKey) Then
            Set btnInfos = mInfoLst(grpKey)
            For Each info In btnInfos
                If IsMatchKeyword(info, kw) Then cnt = cnt + 1
            Next info
        End If
    Next grpKey
    CountMatchedMacros = cnt
End Function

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
    mInputSeq = mInputSeq + 1
    If mBtnHandlers Is Nothing Then Exit Sub
    If mBtnHandlers.count = 0 Then Exit Sub

    Dim runIdx As Long
    runIdx = 1
    If mPendingQuickIndex >= 1 And mPendingQuickIndex <= mBtnHandlers.count Then
        runIdx = mPendingQuickIndex
    End If
    mPendingQuickIndex = 0

    Dim targetHandler As Cls_allBTNEVT
    Set targetHandler = mBtnHandlers(runIdx)

    If mIsQuickRunMode And Len(GetEffectiveSearchKeyword()) > 0 Then
        ShowSearchPlaceholder
        RenderMacroUI ""
    End If

    On Error Resume Next
    targetHandler.TriggerClick
    On Error GoTo 0
End Sub

Private Sub UpdateOptionStyles()
    If mOptAcc Is Nothing Then Exit Sub
    Dim clrAccent As Long: clrAccent = KCL.ParseHex(CLR_ACCENT_BLUE)
    Dim clrPrimary As Long: clrPrimary = KCL.ParseHex(CLR_TEXT_PRIMARY)

    mOptAcc.ForeColor = IIf(mIsAccordionMode, clrAccent, clrPrimary)
    mOptAcc.Font.Bold = mIsAccordionMode

    mOptFlow.ForeColor = IIf(Not mIsAccordionMode, clrAccent, clrPrimary)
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
            totalW = totalW + 8.2 * scaleRatio
        Else
            totalW = totalW + 4.4 * scaleRatio
        End If
    Next i
    MeasureTextWidthPt = totalW
End Function

Private Function CalcUnifiedButtonWidth(ByVal groups As Collection, ByVal kw As String) As Single
    Dim maxTextW As Single
    maxTextW = 44

    Dim showNum As Boolean
    showNum = mIsQuickRunMode

    Dim seqNo As Long: seqNo = 0
    Dim grpKey As Variant, btnInfos As Object, info As Variant
    For Each grpKey In mInfoLst.keys
        If mPageMap.Exists(grpKey) Then
            Set btnInfos = mInfoLst(grpKey)
            For Each info In btnInfos
                If IsMatchKeyword(info, kw) Then
                    seqNo = seqNo + 1
                    Dim dispCap As String
                    dispCap = Trim$(CStr(info("Caption")))
                    If showNum Then dispCap = seqNo & "." & dispCap

                    Dim w As Single
                    w = MeasureTextWidthPt(dispCap, FONT_SIZE_BTN)
                    If w > maxTextW Then maxTextW = w
                End If
            Next info
        End If
    Next grpKey

    Dim grpName As Variant
    For Each grpName In groups
        Dim gw As Single
        gw = MeasureTextWidthPt(" " & Trim$(CStr(grpName)), FONT_SIZE_GROUP) + BADGE_W + 6
        If gw > maxTextW Then maxTextW = gw
    Next grpName

    CalcUnifiedButtonWidth = maxTextW + 6
End Function


'==========================================================================
' 核心双模流式渲染引擎（折叠手风琴 / 多列卡片全览 + 整组统一淡蓝卡片框）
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
    mLastRenderedKw = kwTrim
    Dim isSearching As Boolean
    isSearching = (Len(kwTrim) > 0)
    Dim showQuickNum As Boolean
    showQuickNum = mIsQuickRunMode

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
    minTopW = MARGIN_X * 2 + 98

    Dim contentW As Single
    If mIsAccordionMode Then
        contentW = MARGIN_X * 2 + CARD_PAD_X * 2 + unifiedBtnW + sbWidth
    Else
        contentW = MARGIN_X * 2 + CARD_PAD_X * 2 + activeCols * unifiedBtnW + (activeCols - 1) * GAP_X + sbWidth
    End If
    If contentW < minTopW Then contentW = minTopW

    ApplyResponsiveWidth contentW

    Dim innerW As Single
    innerW = mFraMain.InsideWidth - sbWidth
    Dim cardLeft As Single
    cardLeft = MARGIN_X
    Dim cardWidth As Single
    cardWidth = innerW - MARGIN_X * 2
    Dim btnStartX As Single
    btnStartX = cardLeft + CARD_PAD_X
    Dim actualBtnW As Single
    actualBtnW = (cardWidth - CARD_PAD_X * 2 - (activeCols - 1) * GAP_X) / activeCols

    Dim clrBtnBg As Long: clrBtnBg = KCL.ParseHex(CLR_BTN_BG)
    Dim clrTextPrimary As Long: clrTextPrimary = KCL.ParseHex(CLR_TEXT_PRIMARY)

    Dim curY As Single
    curY = 2
    Dim ctrlIdx As Long
    ctrlIdx = 0
    Dim seqNo As Long
    seqNo = 0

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

        Dim grpItemCount As Long
        grpItemCount = CountGroupMatchedItems(gStr, kwTrim)

        ' 记录当前分组卡片起始 Y 坐标
        Dim cardStartY As Single
        cardStartY = curY + 1

        ctrlIdx = ctrlIdx + 1
        If mIsAccordionMode Then
            RenderCenteredAccordionHeader gStr, grpItemCount, isExpanded, curY, innerW, ctrlIdx
        Else
            RenderCenteredFlowHeader gStr, grpItemCount, curY, innerW, ctrlIdx
        End If

        If isExpanded Then
            curY = curY + 1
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
                                seqNo = seqNo + 1

                                Dim cmdBtn As MSForms.CommandButton
                                Set cmdBtn = mFraMain.Controls.Add("Forms.CommandButton.1", "cmdCard_" & ctrlIdx, True)

                                ' 1. 先应用默认卡片样式
                                With cmdBtn
                                    .BackColor = clrBtnBg
                                    .ForeColor = clrTextPrimary
                                    .Font.Size = FONT_SIZE_BTN
                                End With

                                ' 2. 再应用模块顶部标签中声明的自定义属性（如 {BackColor:...}、{ForeColor:...} 等）
                                Dim pty As Variant
                                For Each pty In info.keys
                                    Try_SetProperty cmdBtn, CStr(pty), info.item(pty)
                                Next pty

                                ' 3. 最后锁定排版坐标、尺寸与干净文本（勾选[快捷]搜索时自动前置 1. 2. 序号）
                                Dim capText As String
                                capText = Trim$(CStr(info("Caption")))
                                If showQuickNum Then
                                    capText = seqNo & "." & capText
                                End If

                                With cmdBtn
                                    .Left = btnStartX + colIdx * (actualBtnW + GAP_X)
                                    .Top = curY
                                    .Width = actualBtnW
                                    .Height = BTN_H
                                    .Caption = capText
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

            ' 展开分组：渲染整组统一淡蓝实线外框卡片（置于底层包裹标题色块与所有按钮）
            Dim cardEndY As Single
            cardEndY = curY + 1
            ctrlIdx = ctrlIdx + 1
            RenderExpandedGroupCardBox cardLeft, cardStartY, cardWidth, (cardEndY - cardStartY), ctrlIdx

            curY = cardEndY + 3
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
    minTopW = MARGIN_X * 2 + 98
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
        .BackColor = KCL.ParseHex(CLR_BG_MAIN)
        .ForeColor = KCL.ParseHex(CLR_TEXT_MUTED)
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

    ' 第 2 行：折叠 / 全览 单选 + [快捷] CheckBox 三等分并排
    Dim availW As Single
    availW = realInsideW - MARGIN_X * 2
    Dim itemW As Single
    itemW = (availW - 4) / 3
    mOptAcc.Left = MARGIN_X
    mOptAcc.Width = itemW
    mOptFlow.Left = MARGIN_X + itemW + 2
    mOptFlow.Width = itemW
    mChkQuick.Left = MARGIN_X + (itemW + 2) * 2
    mChkQuick.Width = itemW

    ' 第 3 行：状态提示条与底线（根据当前宽度自动 1 行 / 2 行）
    lblProductInfo.Left = MARGIN_X
    lblProductInfo.Width = realInsideW - MARGIN_X * 2
    SyncStatusBarHeight
    mTopDivider.Left = MARGIN_X
    mTopDivider.Width = realInsideW - MARGIN_X * 2

    mFraMain.Width = realInsideW
    If Not mFooterDivider Is Nothing Then
        mFooterDivider.Left = 0
        mFooterDivider.Width = realInsideW
    End If
    lblAuthor.Left = 0
    lblAuthor.Width = realInsideW
End Sub


Private Sub SyncStatusBarHeight()
    If lblProductInfo Is Nothing Then Exit Sub

    Dim availW As Single
    availW = lblProductInfo.Width - 6
    If availW < 20 Then availW = 20

    Dim needTwoLines As Boolean
    needTwoLines = (MeasureTextWidthPt(Trim$(lblProductInfo.Caption), FONT_SIZE_STATUS) > availW)

    Dim targetStatusH As Single
    If needTwoLines Then
        targetStatusH = STATUS_H_2
        lblProductInfo.Caption = Trim$(lblProductInfo.Caption)
    Else
        targetStatusH = STATUS_H_1
    End If

    Dim targetTopBarH As Single
    targetTopBarH = TOP_BAR_H + (targetStatusH - STATUS_H_1)
    mCurTopBarH = targetTopBarH

    lblProductInfo.Height = targetStatusH
    If Not mTopBar Is Nothing Then mTopBar.Height = targetTopBarH
    If Not mTopDivider Is Nothing Then mTopDivider.Top = targetTopBarH - 1
    If Not mFraMain Is Nothing Then mFraMain.Top = targetTopBarH
End Sub


Private Sub FinalizeChromeHeight(ByVal targetFrameH As Single)
    mFraMain.Height = targetFrameH
    If Not mFooterDivider Is Nothing Then
        mFooterDivider.Top = mCurTopBarH + targetFrameH + 1
    End If
    lblAuthor.Top = mCurTopBarH + targetFrameH + 2

    Dim borderH As Single
    borderH = Me.Height - Me.InsideHeight
    Me.Height = mCurTopBarH + targetFrameH + AUTHOR_H + 4 + borderH
End Sub


'==========================================================================
' 分组标题行与整组统一浅灰卡片框渲染（左对齐箭头 + 标题 + 右侧纯白计数角标）
'==========================================================================
Private Sub RenderCenteredAccordionHeader(ByVal grpName As String, ByVal itemCount As Long, ByVal isExpanded As Boolean, ByRef curY As Single, ByVal innerW As Single, ByVal idx As Long)
    Dim arrowGlyph As String
    Dim rowBgColor As Long
    Dim titleColor As Long
    titleColor = KCL.ParseHex(CLR_TEXT_PRIMARY)

    If isExpanded Then
        arrowGlyph = ChrW(&H25BE)
        rowBgColor = KCL.ParseHex(CLR_GRP_BG_EXPANDED)
    Else
        arrowGlyph = ChrW(&H203A)
        rowBgColor = KCL.ParseHex(CLR_GRP_BG_COLLAPSED)
    End If

    Dim dispText As String
    dispText = " " & arrowGlyph & " " & grpName

    Dim hdrLeft As Single
    Dim hdrTop As Single
    Dim hdrW As Single
    If isExpanded Then
        hdrLeft = MARGIN_X + 1
        hdrTop = curY + 2
        hdrW = innerW - MARGIN_X * 2 - 2
    Else
        hdrLeft = MARGIN_X
        hdrTop = curY + 1
        hdrW = innerW - MARGIN_X * 2
    End If

    Dim clrHdrBrd As Long: clrHdrBrd = KCL.ParseHex(CLR_HDR_BORDER)

    Dim lblHdr As MSForms.Label
    Set lblHdr = mFraMain.Controls.Add("Forms.Label.1", "lblAccHdr_" & idx, True)
    With lblHdr
        .Caption = dispText
        .Left = hdrLeft
        .Top = hdrTop
        .Width = hdrW
        .Height = HDR_H
        .TextAlign = fmTextAlignLeft
        .BackStyle = fmBackStyleOpaque
        .BackColor = rowBgColor
        .ForeColor = titleColor
        If isExpanded Then
            .BorderStyle = fmBorderStyleNone
        Else
            .BorderStyle = fmBorderStyleSingle
            .BorderColor = clrHdrBrd
        End If
        .Font.Size = FONT_SIZE_GROUP
        .Font.Bold = True
        .WordWrap = False
        .AutoSize = False
        .ControlTipText = "点击" & IIf(isExpanded, "收起", "展开") & " [" & grpName & "]"
    End With

    Dim lblCnt As MSForms.Label
    Set lblCnt = mFraMain.Controls.Add("Forms.Label.1", "lblAccCnt_" & idx, True)
    With lblCnt
        .Caption = CStr(itemCount)
        .Left = hdrLeft + hdrW - BADGE_W - 2
        .Top = hdrTop + 2
        .Width = BADGE_W
        .Height = HDR_H - 4
        .TextAlign = fmTextAlignCenter
        .BackStyle = fmBackStyleOpaque
        .BackColor = KCL.ParseHex(CLR_BTN_BG)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = clrHdrBrd
        .ForeColor = KCL.ParseHex(CLR_BADGE_TEXT)
        .Font.Size = FONT_SIZE_BADGE
        .Font.Bold = False
        .WordWrap = False
        .AutoSize = False
        .ControlTipText = lblHdr.ControlTipText
    End With

    Dim tabH As Cls_TabHandler
    Set tabH = New Cls_TabHandler
    Set tabH.LblHeader = lblHdr
    tabH.GroupName = grpName
    Set tabH.OnGroupSelect = Me
    mTabHandlers.Add tabH

    Dim tabCntH As Cls_TabHandler
    Set tabCntH = New Cls_TabHandler
    Set tabCntH.LblHeader = lblCnt
    tabCntH.GroupName = grpName
    Set tabCntH.OnGroupSelect = Me
    mTabHandlers.Add tabCntH

    curY = curY + HDR_H + 2
End Sub


Private Sub RenderCenteredFlowHeader(ByVal grpName As String, ByVal itemCount As Long, ByRef curY As Single, ByVal innerW As Single, ByVal idx As Long)
    Dim hdrLeft As Single: hdrLeft = MARGIN_X + 1
    Dim hdrTop As Single: hdrTop = curY + 2
    Dim hdrW As Single: hdrW = innerW - MARGIN_X * 2 - 2
    Dim clrHdrBrd As Long: clrHdrBrd = KCL.ParseHex(CLR_HDR_BORDER)

    Dim lblGrp As MSForms.Label
    Set lblGrp = mFraMain.Controls.Add("Forms.Label.1", "lblFlowHdr_" & idx, True)
    With lblGrp
        .Caption = " " & ChrW(&H25BE) & " " & grpName
        .Left = hdrLeft
        .Top = hdrTop
        .Width = hdrW
        .Height = HDR_H
        .TextAlign = fmTextAlignLeft
        .BackStyle = fmBackStyleOpaque
        .BackColor = KCL.ParseHex(CLR_GRP_BG_EXPANDED)
        .ForeColor = KCL.ParseHex(CLR_TEXT_PRIMARY)
        .BorderStyle = fmBorderStyleNone
        .Font.Bold = True
        .Font.Size = FONT_SIZE_GROUP
        .WordWrap = False
        .AutoSize = False
    End With

    Dim lblCnt As MSForms.Label
    Set lblCnt = mFraMain.Controls.Add("Forms.Label.1", "lblFlowCnt_" & idx, True)
    With lblCnt
        .Caption = CStr(itemCount)
        .Left = hdrLeft + hdrW - BADGE_W - 2
        .Top = hdrTop + 2
        .Width = BADGE_W
        .Height = HDR_H - 4
        .TextAlign = fmTextAlignCenter
        .BackStyle = fmBackStyleOpaque
        .BackColor = KCL.ParseHex(CLR_BTN_BG)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = clrHdrBrd
        .ForeColor = KCL.ParseHex(CLR_BADGE_TEXT)
        .Font.Size = FONT_SIZE_BADGE
        .Font.Bold = False
        .WordWrap = False
        .AutoSize = False
    End With

    curY = curY + HDR_H + 2
End Sub


Private Function CountGroupMatchedItems(ByVal grpName As String, ByVal kw As String) As Long
    Dim cnt As Long: cnt = 0
    If mInfoLst Is Nothing Or mPageMap Is Nothing Then
        CountGroupMatchedItems = 0
        Exit Function
    End If

    Dim grpKey As Variant, btnInfos As Object, info As Variant
    For Each grpKey In mInfoLst.keys
        If mPageMap.Exists(grpKey) Then
            If StrComp(CStr(mPageMap(grpKey)), grpName, vbTextCompare) = 0 Then
                Set btnInfos = mInfoLst(grpKey)
                For Each info In btnInfos
                    If IsMatchKeyword(info, kw) Then cnt = cnt + 1
                Next info
            End If
        End If
    Next grpKey
    CountGroupMatchedItems = cnt
End Function


Private Sub RenderExpandedGroupCardBox(ByVal cardX As Single, _
                                       ByVal cardY As Single, _
                                       ByVal cardW As Single, _
                                       ByVal cardH As Single, _
                                       ByVal idx As Long)
    If cardH <= 0 Or cardW <= 0 Then Exit Sub
    Dim lblBox As MSForms.Label
    Set lblBox = mFraMain.Controls.Add("Forms.Label.1", "lblGrpCardBox_" & idx, True)
    With lblBox
        .Caption = ""
        .Left = cardX
        .Top = cardY
        .Width = cardW
        .Height = cardH
        .BackStyle = fmBackStyleOpaque
        .BackColor = KCL.ParseHex(CLR_CARD_BG)
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = KCL.ParseHex(CLR_CARD_BORDER)
        .ZOrder 1
    End With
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
            y = y + 1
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
            y = y + rows * (BTN_H + GAP_Y) + 4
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

    Dim kwLower As String
    kwLower = LCase$(kw)

    Dim target As String
    target = LCase$(CStr(info("Caption")) & "|" & CStr(info("mdl_name")) & "|" & CStr(info("_GroupTitle")) & "|" & CStr(info("ControlTipText")))
    If InStr(target, kwLower) > 0 Then
        IsMatchKeyword = True
        Exit Function
    End If

    ' 仅在纯英文/数字查询时启用拼音首字母匹配（忽略空格/斜杠等分隔符，例如 "jhm" 匹配 "件号/名批处理"）
    If IsPureAsciiPinyinQuery(kwLower) Then
        Dim pyStr As String
        pyStr = GetCachedPinyin(info)
        If InStr(pyStr, StripSearchPunctuation(kwLower)) > 0 Then
            IsMatchKeyword = True
            Exit Function
        End If
    End If

    IsMatchKeyword = False
End Function


Private Function IsPureAsciiPinyinQuery(ByVal s As String) As Boolean
    IsPureAsciiPinyinQuery = False
    Dim i As Long, chCode As Long, hasAlphaNum As Boolean
    hasAlphaNum = False
    For i = 1 To Len(s)
        chCode = AscW(Mid$(s, i, 1))
        If (chCode >= 97 And chCode <= 122) Or (chCode >= 48 And chCode <= 57) Then
            hasAlphaNum = True
        ElseIf chCode <> 32 And chCode <> 47 And chCode <> 45 And chCode <> 95 Then
            Exit Function
        End If
    Next i
    IsPureAsciiPinyinQuery = hasAlphaNum
End Function


'==========================================================================
' 纯 VBA GB2312 拼音首字母引擎（零外部依赖，结果缓存至 mPinyinCache）
'==========================================================================
Private Sub BuildPinyinCache()
    On Error Resume Next
    Set mPinyinCache = CreateObject("Scripting.Dictionary")
    mPinyinCache.compareMode = vbTextCompare
    On Error GoTo 0
    If mPinyinCache Is Nothing Or mInfoLst Is Nothing Or mPageMap Is Nothing Then Exit Sub

    Dim grpKey As Variant, btnInfos As Object, info As Variant
    For Each grpKey In mInfoLst.keys
        If mPageMap.Exists(grpKey) Then
            Set btnInfos = mInfoLst(grpKey)
            For Each info In btnInfos
                Call GetCachedPinyin(info)
            Next info
        End If
    Next grpKey
End Sub


Private Function GetCachedPinyin(ByVal info As Object) As String
    Dim cacheKey As String
    cacheKey = CStr(info("mdl_name")) & "|" & CStr(info("Caption"))

    If mPinyinCache Is Nothing Then
        On Error Resume Next
        Set mPinyinCache = CreateObject("Scripting.Dictionary")
        mPinyinCache.compareMode = vbTextCompare
        On Error GoTo 0
    End If

    If Not mPinyinCache Is Nothing Then
        If mPinyinCache.Exists(cacheKey) Then
            GetCachedPinyin = CStr(mPinyinCache(cacheKey))
            Exit Function
        End If
    End If

    Dim pyCap As String
    pyCap = ToPinyinInitials(CStr(info("Caption")))
    Dim pyGrp As String
    pyGrp = ToPinyinInitials(CStr(info("_GroupTitle")))
    Dim pyTip As String
    pyTip = ToPinyinInitials(CStr(info("ControlTipText")))
    Dim combined As String
    combined = pyCap & "|" & pyGrp & "|" & pyTip

    If Not mPinyinCache Is Nothing Then
        mPinyinCache.Add cacheKey, combined
    End If
    GetCachedPinyin = combined
End Function


Private Function StripSearchPunctuation(ByVal s As String) As String
    Dim i As Long, ch As String, res As String
    res = ""
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then
            res = res & ch
        End If
    Next i
    StripSearchPunctuation = res
End Function


Private Function ToPinyinInitials(ByVal txt As String) As String
    Dim i As Long, ch As String, chCode As Long, py As String, res As String
    res = ""
    For i = 1 To Len(txt)
        ch = Mid$(txt, i, 1)
        chCode = AscW(ch)
        If chCode >= 48 And chCode <= 57 Then
            res = res & ch
        ElseIf chCode >= 65 And chCode <= 90 Then
            res = res & Chr$(chCode + 32)
        ElseIf chCode >= 97 And chCode <= 122 Then
            res = res & ch
        ElseIf chCode < 0 Or chCode > 255 Then
            py = GetCharPinyinInitial(ch)
            If Len(py) > 0 Then res = res & py
        End If
    Next i
    ToPinyinInitials = res
End Function


Private Function GetCharPinyinInitial(ByVal ch As String) As String
    GetCharPinyinInitial = ""
    Dim code As Long
    On Error Resume Next
    code = CLng(Asc(ch))
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo 0
        Exit Function
    End If
    On Error GoTo 0

    If code < -20319 Or code > -10247 Then Exit Function

    If code <= -20284 Then
        GetCharPinyinInitial = "a"
    ElseIf code <= -19776 Then
        GetCharPinyinInitial = "b"
    ElseIf code <= -19219 Then
        GetCharPinyinInitial = "c"
    ElseIf code <= -18711 Then
        GetCharPinyinInitial = "d"
    ElseIf code <= -18527 Then
        GetCharPinyinInitial = "e"
    ElseIf code <= -18240 Then
        GetCharPinyinInitial = "f"
    ElseIf code <= -17923 Then
        GetCharPinyinInitial = "g"
    ElseIf code <= -17418 Then
        GetCharPinyinInitial = "h"
    ElseIf code <= -16475 Then
        GetCharPinyinInitial = "j"
    ElseIf code <= -16213 Then
        GetCharPinyinInitial = "k"
    ElseIf code <= -15641 Then
        GetCharPinyinInitial = "l"
    ElseIf code <= -15166 Then
        GetCharPinyinInitial = "m"
    ElseIf code <= -14923 Then
        GetCharPinyinInitial = "n"
    ElseIf code <= -14915 Then
        GetCharPinyinInitial = "o"
    ElseIf code <= -14631 Then
        GetCharPinyinInitial = "p"
    ElseIf code <= -14150 Then
        GetCharPinyinInitial = "q"
    ElseIf code <= -14091 Then
        GetCharPinyinInitial = "r"
    ElseIf code <= -13319 Then
        GetCharPinyinInitial = "s"
    ElseIf code <= -12839 Then
        GetCharPinyinInitial = "t"
    ElseIf code <= -12557 Then
        GetCharPinyinInitial = "w"
    ElseIf code <= -11848 Then
        GetCharPinyinInitial = "x"
    ElseIf code <= -11056 Then
        GetCharPinyinInitial = "y"
    Else
        GetCharPinyinInitial = "z"
    End If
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
' PDM 选中产品状态实时联动 & 顶部状态栏交互（左键选件 / 右键清空）
'==========================================================================
Private Sub prdObserver_ProductChanged()
    UpdateProductInfo
End Sub

Private Sub UpdateProductInfo()
    If lblProductInfo Is Nothing Then Exit Sub
    Dim msg As String, bgHex As String, brdHex As String, fgCol As Long
    Dim tipText As String
    bgHex = CLR_STATUS_WARN
    brdHex = CLR_STATUS_WARN_BRD
    fgCol = KCL.ParseHex(CLR_TEXT_PRIMARY)
    msg = " 单击选择被操作产品"
    tipText = "左键点击：选择/切换目标产品 | 右键点击：清空当前产品选择"

    If Not prdObserver Is Nothing Then
        If Not prdObserver.CurrentProduct Is Nothing Then
            On Error Resume Next
            Dim pn As String
            pn = CStr(prdObserver.CurrentProduct.partNumber)
            msg = " " & pn & " 待修改"
            tipText = pn & "（左键切换 | 右键清空）"
            bgHex = CLR_STATUS_OK
            brdHex = CLR_STATUS_OK_BRD
            On Error GoTo 0
        End If
    End If

    Dim prevTopBarH As Single
    prevTopBarH = mCurTopBarH

    lblProductInfo.Caption = msg
    lblProductInfo.BackColor = KCL.ParseHex(bgHex)
    lblProductInfo.BorderColor = KCL.ParseHex(brdHex)
    lblProductInfo.ForeColor = fgCol
    lblProductInfo.ControlTipText = tipText

    SyncStatusBarHeight
    If mCurTopBarH <> prevTopBarH And Not mFraMain Is Nothing Then
        If mFraMain.Height > 0 Then
            FinalizeChromeHeight mFraMain.Height
        End If
    End If
End Sub

Private Sub lblProductInfo_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    On Error GoTo ErrHandler
    If Button = 1 Then
        If KCL.SetTargetPrd() Then
            If Not prdObserver Is PDM Then Set prdObserver = PDM
            UpdateProductInfo
            CATIA.StatusBar = "当前操作产品已切换为：" & PDM.CurrentProduct.partNumber
        End If
    ElseIf Button = 2 Then
        KCL.FreeTargetPrd
        UpdateProductInfo
        CATIA.StatusBar = "已清空当前待操作产品。"
    End If
    Exit Sub

ErrHandler:
    CATIA.StatusBar = "操作产品状态更新异常：" & Err.Description
End Sub



Private Sub UserForm_Click()
    toMP
End Sub

Private Sub lblAuthor_Click()
    toMP
End Sub
