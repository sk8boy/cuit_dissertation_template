Attribute VB_Name = "CUITMacro"
'==============================================================================
' 模块：CUITMacro
' 说明：成都信息工程大学硕士学位论文模板的 VBA 主模块，提供：
'   - Ribbon "毕业论文" 选项卡各按钮的回调（统一以 _RibbonFun 结尾，由 CustomUI14.xml 绑定）；
'   - 题注/编号域插入（图、表、算法、定义、定理、推论、引理、问题、结论）；
'   - 标题、正文、列表等样式应用与列表级别调整；
'   - 交叉引用的两阶段插入及显示格式切换；
'   - "模板检查恢复"：补齐缺失样式、幂等归位列表编号缩进；
'   - 盲审版发布（清理封面、重建声明页/成果页/致谢页并导出 PDF）；
'   - 版本检查、模板替换、打开仓库主页等辅助功能。
'
' 编码约定：本项目 Source/VBAProject 下的 .bas/.frm/.cls 均为 GBK + CRLF，
'           请勿以 UTF-8 或 LF 保存，否则中文注释与字符串会损坏。
'
' 错误码约定：
'   ERR_CANCEL —— 用户取消或静默终止，ShowErrorMsg 不弹窗；
'   ERR_USRMSG —— 面向用户的提示性错误，仅显示 Err.Description；
'   其他错误   —— ShowErrorMsg 弹出"操作上下文 + 错误描述"。
'
' 撤销约定：修改文档的操作统一用 UndoRecord 包裹为一条自定义记录。
'==============================================================================
Global Const ERR_CANCEL = vbObjectError + 1
Global Const ERR_USRMSG = vbObjectError + 2
Global Const C_TITLE = "毕业论文"

' 论文基础信息（由 BaseInfoForm 窗体读写，供各宏过程共享）
Public titleCN As String
Public titleEN As String
Public studentName As String
Public studentNo As String
Public firstTeacherName As String
Public firstTeacherTitle As String
Public otherTeacherName As String
Public otherTeacherTitle As String
' 公式编辑器检测标志：MathType / AxMath 是否已加载（章编号插入时据此提示）
Public mathTypeFound As Boolean
Public axMathFound As Boolean
' 盲审发布过程的步骤标记与输出路径（出错时用于拼出诊断信息）
Private gBlindStep As String
Private gBlindPath As String

' 版本与仓库信息（Const Version 由构建脚本 makeVBAProjectFile.py 按 Version.txt 自动更新）
Const Version = "v2.0.2"

Const TEXT_GithubUrl = "https://github.com/sk8boy/cuit_dissertation_template"
Const TEXT_GiteeUrl = "https://gitee.com/tiejunwang/cuit_dissertation_template"

' 交叉引用相关常量：内部书签前缀、引用失效提示标题
Const BookmarkPrefix = "_"
Const RefBrokenCommentTitle = "$_REFERENCE_BROKEN_COMMENT$"

' "关于"对话框使用的说明文本
Const TEXT_AppName = "成都信息工程大学硕士学位论文模板"
Const TEXT_Author = "王铁军 @ 成都信息工程大学 计算机学院"
Const TEXT_Description = "为使用 Word 撰写硕士学位论文的同学提供一个快速上手的模板。"
Const TEXT_VersionPrompt = "版本："
Const TEXT_NonCommecialPrompt = "仅限非商业用途。"


'------------------------------------------------------------------------------
' 过程：UpdatePages_RibbonFun（Ribbon 按钮"更新正文页数"）
' 功能：按用户输入的正文起始章节标题（"标题 1"样式）定位起始页，
'       计算正文页数 = 文档总页数 - 起始页 + 1，写入文档变量 BodyPageCount，
'       再刷新各节页脚域及引用该变量的 DOCVARIABLE 域。
' 参数：control —— Ribbon 回调上下文（本过程未使用）
'------------------------------------------------------------------------------
Public Sub UpdatePages_RibbonFun(ByVal control As IRibbonControl)
    Dim rng As Range
    Dim startPage As Integer, endPage As Integer
    Dim bodyPageCount As Integer
    Dim keyword As String
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    
    ' 设置搜索条件
    keyword = InputBox(prompt:="正文起始章节标题", title:="请输入正文起始章节的标题", Default:="绪论")

    If keyword = "" Then Exit Sub

    ' 初始化搜索范围
    Set rng = ActiveDocument.Content
    rng.Find.ClearFormatting
    rng.Find.Style = ActiveDocument.Styles("标题 1")
    
    ' 执行搜索（结合关键字和样式）
    With rng.Find
        .text = keyword
        .Forward = True
        .Wrap = wdFindStop
        .Execute
        If .found Then
            ur.StartCustomRecord "更新正文页数"
            
            ' 找到匹配关键字且样式正确的段落
            startPage = rng.Information(wdActiveEndPageNumber)
            
            ' 获取文档总页数
            endPage = ActiveDocument.Content.Information(wdNumberOfPagesInDocument)
            bodyPageCount = endPage - startPage + 1
            
            ' 存储为文档变量
            ActiveDocument.Variables("BodyPageCount").Value = bodyPageCount
            MsgBox "正文页数: 共" & bodyPageCount & "页", vbInformation, C_TITLE
            'ActiveDocument.Fields.Add Range:=Selection.Range, Type:=wdFieldDocVariable, Text:="BodyPageCount"
            UpdateFooterFields
            UpdatePagesInToc
            Application.ScreenRefresh
            ur.EndCustomRecord
        Else
            MsgBox "未找到符合关键字 '" & keyword & "' 且样式为 '" & ActiveDocument.Styles("标题 1") & "' 的段落！", vbExclamation, C_TITLE
        End If
    End With
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "更新论文正文页数时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 刷新所有节的页脚域（主页脚；若该节启用"首页不同/奇偶页不同"则一并刷新对应页脚）
' 仅刷新未"链接到前一节"的页脚，避免重复刷新同一对象
Private Sub UpdateFooterFields()
    Dim sec As Section
    Dim ftr As HeaderFooter
    
    On Error Resume Next
    ' 遍历所有节
    For Each sec In ActiveDocument.Sections
        ' 更新主页脚
        Set ftr = sec.Footers(wdHeaderFooterPrimary)
        If ftr.LinkToPrevious = False Then
            ftr.Range.Fields.Update
        End If
        
        ' 更新首页页脚（如果不同）
        If sec.PageSetup.DifferentFirstPageHeaderFooter Then
            Set ftr = sec.Footers(wdHeaderFooterFirstPage)
            If ftr.LinkToPrevious = False Then
                ftr.Range.Fields.Update
            End If
        End If
        
        ' 更新奇偶页页脚（如果不同）
        If sec.PageSetup.OddAndEvenPagesHeaderFooter Then
            Set ftr = sec.Footers(wdHeaderFooterEvenPages)
            If ftr.LinkToPrevious = False Then
                ftr.Range.Fields.Update
            End If
        End If
    Next sec
    
    'MsgBox "页脚中的域已更新完成!", vbInformation, C_TITLE
End Sub

' 刷新文档中引用文档变量 BodyPageCount 的 DOCVARIABLE 域（如页脚"共 X 页"）
Private Sub UpdatePagesInToc()
    Dim fld As Field
    
    On Error Resume Next
    For Each fld In ActiveDocument.Fields
        If fld.Type = wdFieldDocVariable Then
            ' 检查特定的变量名
            If InStr(1, fld.Code.text, "BodyPageCount", vbTextCompare) > 0 Then
                fld.Update
                ' 可以在此处更新变量的值
                ' ActiveDocument.Variables("MyVariable").Value = "新值"
            End If
        End If
    Next fld
    
    'MsgBox "文档变量域更新完成!", vbInformation, C_TITLE
End Sub

' 调试辅助（项目内未被调用，可在宏对话框中手动运行）：打印所有 SEQ 域的代码与结果值
Sub GetSEQFields()
    Dim doc As Document
    Dim fld As Field
    Dim i As Integer
    
    Set doc = ActiveDocument
    i = 1
    
    For Each fld In doc.Fields
        If fld.Type = wdFieldSequence Then
            Debug.Print "SEQ字段 #" & i & ": " & fld.Code
            Debug.Print "当前值: " & fld.result
            i = i + 1
        End If
    Next fld
End Sub

' 插入章编号
' 过程：InsertChapterSep（插入章编号）
' 功能：在光标处插入章编号 SEQ 域（SEQ CUITChap）；检测到 MathType / AxMath 时
'       提示改用插件自带的章分隔符功能（说明：当前 Ribbon XML 未绑定该按钮）
Public Sub InsertChapterSep(ByVal control As IRibbonControl)
    Dim rng As Range
    Set rng = Selection.Range
    
    If axMathFound Then
        MsgBox "请使用AxMath菜单下的章节分割标记功能，在每章开始处插入章分隔符！", vbExclamation, C_TITLE
    ElseIf mathTypeFound Then
        MsgBox "请使用AxMath菜单下的章&节功能，在每章开始处插入章分隔符！", vbExclamation, C_TITLE
    Else
        rng.Fields.Add rng, wdFieldSequence, "CUITChap \* MERGEFORMAT \h", False
        rng.Collapse wdCollapseEnd
        ActiveDocument.Fields.Update
    End If
    
End Sub

' 辅助函数：获取SEQ字段的当前值
' 获取指定标识符（如 "图"、"表"）的 SEQ 域当前数值；未找到返回 0（当前未被调用）
Private Function GetSEQValue(seqIdentifier As String) As Integer
    Dim doc As Document
    Dim fld As Field
    Dim seqValue As Integer
    
    Set doc = ActiveDocument
    seqValue = 0
    
    For Each fld In doc.Fields
        If fld.Type = wdFieldSequence Then
            If InStr(fld.Code, "SEQ " & seqIdentifier) > 0 Then
                seqValue = val(fld.result)
                Exit For
            End If
        End If
    Next fld
    
    GetSEQValue = seqValue
End Function

' 判断文档中是否存在指定标识符的 SEQ 域（当前未被调用）
Private Function CheckSEQExist(seqIdentifier As String) As Boolean
    Dim doc As Document
    Dim fld As Field
    
    Set doc = ActiveDocument
    seqValue = 0
    
    For Each fld In doc.Fields
        If fld.Type = wdFieldSequence Then
            If InStr(fld.Code, "SEQ " & seqIdentifier) > 0 Then
                CheckSEQExist = True
                Exit Function
            End If
        End If
    Next fld
    
    CheckSEQExist = False
End Function

'------------------------------------------------------------------------------
' 过程：InsertPicNo_RibbonFun（Ribbon 按钮"插入图编号"）
' 功能：在光标处插入"图 章号-序号"编号，并套用"论文图题"段落样式。
' 域结构：SEQ 图 \* ARABIC \s 1 生成按章重置的图序号；
'         QUOTE 域内嵌 STYLEREF "标题 1" \s 取当前一级标题章号作为前缀。
'------------------------------------------------------------------------------
Public Sub InsertPicNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入图编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "图"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 图 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText " "
    If Not ApplyParaStyle("论文图题", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入图编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

'------------------------------------------------------------------------------
' 过程：InsertTblNo_RibbonFun（Ribbon 按钮"插入表编号"）
' 功能：在光标处插入"表 章号-序号"编号并套用"论文表题"段落样式（域结构同图编号）。
'------------------------------------------------------------------------------
Public Sub InsertTblNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入表编号"
    Selection.TypeText "表"
    Set currentRange = Selection.Range
    With ActiveDocument
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 表 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText " "
    If Not ApplyParaStyle("论文表题", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入表编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

'------------------------------------------------------------------------------
' 过程：InsertDefNo_RibbonFun（Ribbon 按钮"定义"）
' 功能：插入"定义 章号-序号："编号，套用"论文定义"样式，
'       并将段落开头到编号冒号的前缀设为加粗（中文黑体、西文 Times New Roman）。
'------------------------------------------------------------------------------
Public Sub InsertDefNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入定义编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "定义"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 定义 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText "："
    currentPos = Selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = Selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入自定义编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertTheoremNo_RibbonFun（Ribbon 按钮"定理"）
' 功能：插入"定理 章号-序号："编号，其余处理同 InsertDefNo_RibbonFun（论文定义样式 + 加粗前缀）
Public Sub InsertTheoremNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入定理编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "定理"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 定理 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText "："
    currentPos = Selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = Selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入定理编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertCorollaryNo_RibbonFun（Ribbon 按钮"推论"）
' 功能：插入"推论 章号-序号："编号，其余处理同 InsertDefNo_RibbonFun（论文定义样式 + 加粗前缀）
Public Sub InsertCorollaryNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入推论编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "推论"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 推论 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText "："
    currentPos = Selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = Selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入推论编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertLemmaNo_RibbonFun（Ribbon 按钮"引理"）
' 功能：插入"引理 章号-序号："编号，其余处理同 InsertDefNo_RibbonFun（论文定义样式 + 加粗前缀）
Public Sub InsertLemmaNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入引理编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "引理"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 引理 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText "："
    currentPos = Selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = Selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入引理编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertProblemNo_RibbonFun（Ribbon 按钮"问题"）
' 功能：插入"问题 章号-序号："编号，其余处理同 InsertDefNo_RibbonFun（论文定义样式 + 加粗前缀）
Public Sub InsertProblemNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入问题编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "问题"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 问题 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText "："
    currentPos = Selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = Selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入问题编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：InsertConclusionNo_RibbonFun（Ribbon 按钮"结论"）
' 功能：插入"结论 章号-序号："编号，其余处理同 InsertDefNo_RibbonFun（论文定义样式 + 加粗前缀）
Public Sub InsertConclusionNo_RibbonFun(ByVal control As IRibbonControl)
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入结论编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "结论"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 结论 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText "："
    currentPos = Selection.Range.Start
    If Not ApplyParaStyle("论文定义", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    paraStart = Selection.Paragraphs(1).Range.Start
    Set aRange = ActiveDocument.Range(Start:=paraStart, End:=currentPos)
    aRange.Font.Bold = True
    aRange.Font.NameFarEast = "黑体"
    aRange.Font.NameAscii = "Times New Roman"
    
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入结论编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

'------------------------------------------------------------------------------
' 过程：InsertAlgorithmTbl_RibbonFun（Ribbon 按钮"插入算法模板"）
' 功能：先调用 InsertAlgorithmNo 插入算法编号，再在下方插入 3 行 2 列算法表：
'       输入 / 输出 / 伪代码；第一列宽 10%、第二列宽 90%；
'       伪代码单元格使用 9 磅 Courier New/宋体、12 磅固定行距、左对齐。
'------------------------------------------------------------------------------
Public Sub InsertAlgorithmTbl_RibbonFun(ByVal control As IRibbonControl)
    Dim tbl As Table
    Dim rng As Range
    Dim i As Integer
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入算法"
    
    Set rng = Selection.Range
    rng.Collapse Direction:=wdCollapseEnd
    
    InsertAlgorithmNo
    
    Set rng = Selection.Paragraphs(1).Range
    rng.Collapse Direction:=wdCollapseEnd
    rng.InsertParagraphAfter
    
    ' 插入表格（3行 x 2列）
    Set tbl = ActiveDocument.Tables.Add(rng, 3, 2)
    
    ' 设置表格样式和列宽
    With tbl
        ' 表格宽度为100%页面
        .PreferredWidthType = wdPreferredWidthPercent
        .PreferredWidth = 100
        .Columns(1).PreferredWidth = 10
        .Columns(2).PreferredWidth = 90
        ' 边框样式
        .Borders.Enable = True
        .Borders.InsideLineStyle = wdLineStyleSingle
        .Borders.OutsideLineStyle = wdLineStyleSingle
    End With
    
    ' 填充表格内容
    With tbl
        ' 第一行：输入
        .Cell(1, 1).Range.Style = "论文表格文字"
        .Cell(1, 1).Range.text = "输入"
        .Cell(1, 1).Range.Bold = True
        .Cell(1, 1).VerticalAlignment = wdCellAlignVerticalCenter
        .Cell(1, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Cell(1, 2).Range.Style = "论文表格文字"
        
        ' 第二行：输出
        .Cell(2, 1).Range.Style = "论文表格文字"
        .Cell(2, 1).Range.text = "输出"
        .Cell(2, 1).Range.Bold = True
        .Cell(2, 1).VerticalAlignment = wdCellAlignVerticalCenter
        .Cell(2, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Cell(2, 2).Range.Style = "论文表格文字"
        
        ' 第三行：伪代码
        .Cell(3, 1).Range.Style = "论文表格文字"
        .Cell(3, 1).Range.text = "伪代码"
        .Cell(3, 1).Range.Bold = True
        .Cell(3, 1).VerticalAlignment = wdCellAlignVerticalCenter
        .Cell(3, 1).Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
        .Cell(3, 2).Range.Style = "论文表格文字"
    End With
    
    ' 设置字体和缩进（伪代码部分）
    With tbl.Cell(3, 2).Range
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.FirstLineIndent = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
        .ParagraphFormat.LineSpacing = 12
        .ParagraphFormat.Alignment = wdAlignParagraphLeft
        .Font.NameFarEast = "宋体"
        .Font.NameAscii = "Courier New"
        .Font.Bold = False
        .Font.Size = 9
    End With
    ur.EndCustomRecord
    Exit Sub

ERROR_HANDLER:
    ShowErrorMsg Err, "插入算法时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"插入算法编号"回调：仅插入算法编号（不含算法表）
Public Sub InsertAlgorithmNo_RibbonFun(ByVal control As IRibbonControl)
    InsertAlgorithmNo
End Sub

' 插入"算法 章号-序号"编号（SEQ 算法），并套用"论文算法标题"样式
' 供 InsertAlgorithmNo_RibbonFun 与 InsertAlgorithmTbl_RibbonFun 复用
Private Sub InsertAlgorithmNo()
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    Dim chapNum As Integer
    Dim ur As UndoRecord
    Dim paraStart As Long
    Dim currentPos As Long
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入算法编号"
    With ActiveDocument
        ' 获取当前章编号
        Selection.TypeText "算法"
        Set currentRange = Selection.Range
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "SEQ 算法 \* ARABIC \s 1", False)
        Set aRange = .Range(currentRange.End, currentRange.End)
        aRange.text = "-"
        Set bField = aRange.Fields.Add(currentRange, wdFieldEmpty, "QUOTE ""一九一一年一月日"" \@""D""", False)
        Set aRange = .Range(bField.Code.End - 9, bField.Code.End - 9)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "STYLEREF ""标题 1"" \s", False)
    End With
    Selection.TypeText " "
    If Not ApplyParaStyle("论文算法标题", 0, False) Then Err.Raise ERR_CANCEL
    ActiveDocument.Fields.Update
    ' ActiveDocument.Fields.ToggleShowCodes
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入算法编号时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"论文基础信息"回调：打开 BaseInfoForm 窗体
Public Sub ShowInfoDialog_RibbonFun(ByVal control As IRibbonControl)
    BaseInfoForm.Show
End Sub


' Ribbon 按钮"标题1"回调：将当前段落应用"标题 1"样式
Public Sub H1_RibbonFun(control As IRibbonControl)
    ' Applies the "heading1" style To max 1 paragraph
    ' Remove SpaceBefore from a directly following "heading2"
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题1样式"
    If Not ApplyParaStyle("标题 1", 0, False) Then Err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用标题1样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"标题2"回调：将当前段落应用"标题 2"样式
Public Sub H2_RibbonFun(control As IRibbonControl)
    ' Applies the "heading2" style To max 1 paragraph
    ' Remove space before, If H2 directly follows H1
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题2样式"
    If Not ApplyParaStyle("标题 2", 0, False) Then Err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用标题2样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"标题3"回调：应用"标题 3"样式；若紧随"标题 1/2"则清除段前间距
Public Sub H3_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 3 style To max 1 paragraph
    ' Remove vertical space before paragraph If H3 directly follows H2 Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题3样式"
    Set SaveRange = Selection.Range
    'Apply the built-in Heading 3 style (paragraph style)
    If Not ApplyParaStyle("标题 3", 0, False) Then Err.Raise ERR_CANCEL
    SaveRange.Select
    With Selection
        'Remove space before, If H3 directly follows H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用标题3样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"标题4"回调：应用"标题 4"样式；若紧随更高级标题则清除段前间距
Public Sub H4_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 4 style To max 1 paragraph
    ' Remove vertical space before paragraph If H4 directly follows H3, H2, Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题4样式"
    Set SaveRange = Selection.Range
    'Apply the built-in Heading 4 style (paragraph style)
    If Not ApplyParaStyle("标题 4", 0, False) Then Err.Raise ERR_CANCEL
    SaveRange.Select
    With Selection
        'Remove space before, If H4 directly follows H3, H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 3") Or (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用标题4样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"标题5"回调：应用"标题 5"样式；若紧随更高级标题则清除段前间距
Public Sub H5_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 5 style To max 1 paragraph
    ' Remove vertical space before paragraph If H4 directly follows H3, H2, Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题5样式"
    Set SaveRange = Selection.Range
    'Apply the built-in Heading 5 style (paragraph style)
    If Not ApplyParaStyle("标题 5", 0, False) Then Err.Raise ERR_CANCEL
    SaveRange.Select
    With Selection
        'Remove space before, If H5 directly follows H4, H3, H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 4") Or (.Paragraphs(1).Previous.Style = "标题 3") Or (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用标题5样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"标题6"回调：应用"标题 6"样式；若紧随更高级标题则清除段前间距
Public Sub H6_RibbonFun(control As IRibbonControl)
    ' Applies the built-in Heading 6 style To max 1 paragraph
    ' Remove vertical space before paragraph If H4 directly follows H3, H2, Or H1
    Dim ur As UndoRecord
    Dim SaveRange As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用标题6样式"
    Set SaveRange = Selection.Range
    'Apply the built-in Heading 6 style (paragraph style)
    If Not ApplyParaStyle("标题 6", 0, False) Then Err.Raise ERR_CANCEL
    SaveRange.Select
    With Selection
        'Remove space before, If H5 directly follows H5, H4, H3, H2 Or H1
        If Not .Paragraphs(1).Previous Is Nothing Then
            If (.Paragraphs(1).Previous.Style = "标题 5") Or (.Paragraphs(1).Previous.Style = "标题 4") Or (.Paragraphs(1).Previous.Style = "标题 3") Or (.Paragraphs(1).Previous.Style = "标题 2") Or (.Paragraphs(1).Previous.Style = "标题 1") Then
                .Paragraphs(1).SpaceBefore = 0
            End If
        End If
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用标题6样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"无序列表"回调：为所选段落应用"论文无序列表"样式（支持多段）
Public Sub MakeBulletItem_RibbonFun(control As IRibbonControl)
    'Applies the "论文无序列表" style
    Dim ur As UndoRecord
    Dim objLastSelPara As Paragraph
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用无序列表样式"
    Set objLastSelPara = Selection.Paragraphs(Selection.Paragraphs.Count)
    'Apply the "bulletitem" style
    If Not ApplyParaStyle("论文无序列表", 0, True) Then Err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用无序列表样式时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"无缩序号"回调：为所选段落应用"论文无缩序号"样式（支持多段）
Public Sub MakeNumNoIndentItem_RibbonFun(control As IRibbonControl)
    'Applies the "论文无缩序号" style
    Dim ur As UndoRecord
    Dim objLastSelPara As Paragraph
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用无缩序号样式"
    Set objLastSelPara = Selection.Paragraphs(Selection.Paragraphs.Count)
    'Apply the "dashitem" style
    If Not ApplyParaStyle("论文无缩序号", 0, True) Then Err.Raise ERR_CANCEL
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用无缩序号样式时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"有序列表"回调：为所选段落应用"论文有序列表"样式（支持多段）
Public Sub MakeNumItem_RibbonFun(control As IRibbonControl)
    'Applies the "论文有序列表" style
    'Adjust the indent To the number of "numitem" paragraph in the current group
    Dim ur As UndoRecord
    Dim objLastNumPara As Paragraph
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用有序列表样式"
    'Save the first And last paragraph
    Set objLastNumPara = Selection.Paragraphs(Selection.Paragraphs.Count)
    'Apply the "numitem" style
    If Not ApplyParaStyle("论文有序列表", 0, True) Then Err.Raise ERR_CANCEL
    '    CalcNumIndent Selection.Paragraphs(1), Selection.Paragraphs(Selection.Paragraphs.Count)
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用有序列表样式时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 遗留辅助过程（调用点已注释，当前未生效）：按有序列表连续段数
' （<10 / <100 / 更多）动态设置左缩进 0.4/0.55/0.7cm 与悬挂首行 -0.1cm
Private Sub CalcNumIndent(ByRef objFirstNumPara As Paragraph, ByRef objLastNumPara As Paragraph)
    Dim objRange As Range
    
    'Check For valid input
    If objFirstNumPara Is Nothing Then Exit Sub
    If objLastNumPara Is Nothing Then Exit Sub
    'Only calculate indents For list level 1
    If ActiveDocument.Range(objFirstNumPara.Range.Start, objLastNumPara.Range.End).ListFormat.ListLevelNumber <> 1 Then Exit Sub
    'Check For "论文有序列表" paragraphs before the current selection
    Do
        If objFirstNumPara.Previous Is Nothing Then Exit Do
        If objFirstNumPara.Previous.Style <> "论文有序列表" Then Exit Do
        If objFirstNumPara.Previous.Range.ListFormat.ListLevelNumber <> 1 Then Exit Do
        Set objFirstNumPara = objFirstNumPara.Previous
    Loop
    'Check For "论文有序列表" paragraphs after the current selection
    Do
        If objLastNumPara.Next Is Nothing Then Exit Do
        If objLastNumPara.Next.Range.ListFormat.ListLevelNumber <> 1 Then Exit Do
        If objLastNumPara.Next.Style <> "论文有序列表" Then Exit Do
        Set objLastNumPara = objLastNumPara.Next
    Loop
    With ActiveDocument.Range(objFirstNumPara.Range.Start, objLastNumPara.Range.End)
        Select Case .Paragraphs.Count
            Case Is < 10
                .ParagraphFormat.LeftIndent = CentimetersToPoints(0.4)
                .ParagraphFormat.FirstLineIndent = -CentimetersToPoints(0.1)
            Case Is < 100
                .ParagraphFormat.LeftIndent = CentimetersToPoints(0.55)
                .ParagraphFormat.FirstLineIndent = -CentimetersToPoints(0.1)
            Case Else
                .ParagraphFormat.LeftIndent = CentimetersToPoints(0.7)
                .ParagraphFormat.FirstLineIndent = -CentimetersToPoints(0.1)
        End Select
    End With
End Sub

' Ribbon 按钮"提升级别"回调：令列表级别加 1（ListLevelNumber + 1，缩进更深）
' 仅对"论文有序列表 / 论文无序列表 / 论文无缩序号"有效；
' 当前级别大于 6 时报错提示已达最大级别
Public Sub ListLevelUp_RibbonFun(control As IRibbonControl)
    'Increases the current list level, i.e. the indentation
    'Only available For lists
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "提升列表级别"
    If Selection.Style Is Nothing Then
        Err.Raise ERR_USRMSG, , "只能选择相同样式的段落!"
    End If
    Select Case Selection.ParagraphFormat.Style
        Case "论文有序列表", "论文无序列表", "论文无缩序号"
            If Selection.Range.ListFormat.ListLevelNumber > 9 Then
                Err.Raise ERR_USRMSG, , "只能选择相同样式的段落!"
            ElseIf Selection.Range.ListFormat.ListLevelNumber > 6 Then
                Err.Raise ERR_USRMSG, , "已经达到了列表的最大级别!"
            End If
            Selection.Range.ListFormat.ListLevelNumber = Selection.Range.ListFormat.ListLevelNumber + 1
        Case Else
            Err.Raise ERR_USRMSG, , "该功能仅对无序列表、有序列表、无所列表有效!"
    End Select
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg Err, "尝试提升列表级别时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"降低级别"回调：令列表级别减 1（ListLevelNumber - 1，缩进更浅）
' 仅对"论文有序列表 / 论文无序列表 / 论文无缩序号"有效；已是最低级时静默取消
Public Sub ListLevelDown_RibbonFun(control As IRibbonControl)
    'Decreases the current list level, i.e. the indentation
    'Only available For lists
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "降低列表级别"
    If Selection.Style Is Nothing Then
        Err.Raise ERR_USRMSG, , "只能选择相同样式的段落!"
    End If
    Select Case Selection.ParagraphFormat.Style
        Case "论文无序列表", "论文无缩序号"
            If Selection.Range.ListFormat.ListLevelNumber < 2 Then
                Err.Raise ERR_CANCEL
            End If
            Selection.Range.ListFormat.ListLevelNumber = Selection.Range.ListFormat.ListLevelNumber - 1
        Case "论文有序列表"
            If Selection.Range.ListFormat.ListLevelNumber < 2 Then
                Err.Raise ERR_CANCEL
            End If
            Selection.Range.ListFormat.ListLevelNumber = Selection.Range.ListFormat.ListLevelNumber - 1
            '          CalcNumIndent Selection.Paragraphs(1), Selection.Paragraphs(Selection.Paragraphs.Count)
        Case Else
            Err.Raise ERR_USRMSG, , "该功能仅对无序列表、有序列表、无所列表有效!"
    End Select
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg Err, "尝试降低列表级别时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"切换序号"回调：在"重新编号"与"继续编号"之间切换
' 依据首段当前 ListValue（>1 时 ContinuePreviousList=False，否则 True）
' 对整张列表重新应用当前列表模板；仅对自动编号列表有效
Public Sub RestartNumbering_RibbonFun(control As IRibbonControl)
    'Restarts the numbering (If in a numbered list) from the first selected paragraphs
    Dim ur As UndoRecord
    Dim objLF As ListFormat
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "切换序号"
    
    Selection.Collapse wdCollapseStart
    If Selection.Paragraphs.Count < 1 Then Err.Raise ERR_CANCEL
    Set objLF = Selection.Paragraphs(1).Range.ListFormat
    If objLF Is Nothing Then
        Err.Raise ERR_USRMSG, , "该功能仅对自动编号列表有效!"
    ElseIf objLF.ListTemplate Is Nothing Then
        Err.Raise ERR_USRMSG, , "该功能仅对自动编号列表有效!"
    End If
    If objLF.ListValue > 1 Then
        objLF.ApplyListTemplate objLF.ListTemplate, False, wdListApplyToWholeList
    Else
        objLF.ApplyListTemplate objLF.ListTemplate, True, wdListApplyToWholeList
    End If
    '    CalcNumIndent Selection.Paragraphs(1), Selection.Paragraphs(Selection.Paragraphs.Count)
    ur.EndCustomRecord
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg Err, "切换序号时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"模板检查恢复"回调：先检查/恢复标准页面设置，再检查/恢复模板样式
Public Sub RestoreSettings_RibbonFun(control As IRibbonControl)
    RestorePageSetup
    CheckEnsureStyles
End Sub

'------------------------------------------------------------------------------
' 过程：RestorePageSetup
' 功能：检查并恢复标准页面设置（A4 纵向；上下边距 25.4mm、左右 31.7mm；
'       页眉 15mm、页脚 17.5mm；关闭奇偶页/首页不同、行号、镜像边距、双页等），
'       并设置断字选项；页面设置不符标准时先弹窗询问用户是否恢复。
'------------------------------------------------------------------------------
Public Sub RestorePageSetup()
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    If StdPageSetup Then Exit Sub
    If MsgBox("当前论文的页面尺寸设置不满足模板要求!" & vbCrLf & _
            "是否应用标准模板页面尺寸？", vbExclamation + vbYesNo, C_TITLE) = vbNo Then
        Exit Sub
    End If
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "恢复页面设置"
    With ActiveDocument.PageSetup
        .PageHeight = MillimetersToPoints(297)
        .PageWidth = MillimetersToPoints(210)
        .TopMargin = MillimetersToPoints(25.4)
        .BottomMargin = MillimetersToPoints(25.4)
        .LeftMargin = MillimetersToPoints(31.7)
        .RightMargin = MillimetersToPoints(31.7)
        .HeaderDistance = MillimetersToPoints(15)
        .FooterDistance = MillimetersToPoints(17.5)
        .Orientation = wdOrientPortrait
        .Gutter = 0
        .OddAndEvenPagesHeaderFooter = False
        .DifferentFirstPageHeaderFooter = False
        .VerticalAlignment = wdAlignVerticalTop
        .LineNumbering.Active = False
        .SuppressEndnotes = False
        .MirrorMargins = False
        .TwoPagesOnOne = False
    End With
    'Switch on hyphenation
    With ActiveDocument
        .AutoHyphenation = False
        .HyphenateCaps = True
        'Set the hyphenation zone To 20pt, approx. 7mm
        .HyphenationZone = 20
        .ConsecutiveHyphensLimit = 0
    End With
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "检查论文页面设置时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 判断当前文档页面设置是否符合模板标准（各尺寸容差 1 磅）
' 返回：True = 符合标准；False = 存在不一致项
Private Function StdPageSetup() As Boolean
    On Error Resume Next
    With ActiveDocument.PageSetup
        If Abs(.PageHeight - MillimetersToPoints(297)) > 1 Then
            Exit Function
        End If
        If Abs(.PageWidth - MillimetersToPoints(210)) > 1 Then
            Exit Function
        End If
        If Abs(.TopMargin - MillimetersToPoints(25.4)) > 1 Then
            Exit Function
        End If
        If Abs(.BottomMargin - MillimetersToPoints(25.4)) > 1 Then
            Exit Function
        End If
        If Abs(.LeftMargin - MillimetersToPoints(31.7)) > 1 Then
            Exit Function
        End If
        If Abs(.RightMargin - MillimetersToPoints(31.7)) > 1 Then
            Exit Function
        End If
        If Abs(.HeaderDistance - MillimetersToPoints(15)) > 1 Then
            Exit Function
        End If
        If Abs(.FooterDistance - MillimetersToPoints(17.5)) > 1 Then
            Exit Function
        End If
        If .Orientation <> wdOrientPortrait Then
            Exit Function
        End If
        If .Gutter <> 0 Then
            Exit Function
        End If
        If .OddAndEvenPagesHeaderFooter Then
            Exit Function
        End If
        If .DifferentFirstPageHeaderFooter Then
            Exit Function
        End If
        If .VerticalAlignment <> wdAlignVerticalTop Then
            Exit Function
        End If
        If .LineNumbering.Active Then
            Exit Function
        End If
        If .SuppressEndnotes Then
            Exit Function
        End If
        If .MirrorMargins Then
            Exit Function
        End If
        If .TwoPagesOnOne Then
            Exit Function
        End If
    End With
    With ActiveDocument
        If .AutoHyphenation Then
            Exit Function
        End If
        If Not .HyphenateCaps Then
            Exit Function
        End If
        'Skip the other hyphenation options, i.e. retain personal settings
    End With
    StdPageSetup = True
End Function

'------------------------------------------------------------------------------
' 过程：CheckEnsureStyles（"模板检查恢复"的核心）
' 功能：遍历全部模板样式：缺失则新建，存在则取回并统一重写为预设格式，
'       使被改动或删除的样式恢复到模板标准；最后调用 FixListStyleIndents 归位列表缩进。
' 要点：
'   1) 修改样式会被 Word 重新应用到光标所在段，清掉该段直接编号/缩进，
'      导致已提升的列表段掉级 —— 因此光标停在三种论文列表样式段时先暂存并移开选区；
'   2) 列表样式不做编号重链（不写 ListGalleries、不 LinkToListTemplate），
'      编号位置漂移统一由 FixListStyleIndents 幂等归位。
'------------------------------------------------------------------------------
Private Sub CheckEnsureStyles()
    ' Make sure that all styles that are available through the custom ribbon are also present in
    ' this document
    Dim ur As UndoRecord
    Dim objStyle As Style
    Dim i As Integer
    Dim myListTemplate As ListTemplate
    Dim objSavedRange As Range
    Dim boolSelMoved As Boolean
    Dim styleWasCreated As Boolean
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "检查并恢复缺失的样式"

    ' 选区保护：修改样式会被 Word 重新应用到光标所在段，清掉该段的直接编号/缩进，
    ' 导致被提升的列表段掉级。光标停在受影响的列表样式段时，先暂存并移开选区，结束后恢复。
    On Error Resume Next
    Select Case Selection.Paragraphs(1).Style.NameLocal
        Case "论文有序列表", "论文无序列表", "论文无缩序号"
            Set objSavedRange = Selection.Range
            ActiveDocument.Range(0, 0).Select
            boolSelMoved = True
    End Select
    On Error GoTo ERROR_HANDLER
    
    ' —— 样式：论文正文（宋体/Times New Roman 小四，20 磅固定行距，首行缩进 2 字符，两端对齐）
    If AddMissingStyle("论文正文", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 2
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文摘要正文（格式同论文正文）
    If AddMissingStyle("论文摘要正文", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文摘要正文"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 2
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文摘要标题（宋体加粗三号居中，大纲 1 级）
    If AddMissingStyle("论文摘要标题", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文摘要正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文关键词（宋体/Times New Roman 小四，20 磅固定行距，无首行缩进）
    If AddMissingStyle("论文关键词", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文关键词"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.WidowControl = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文程序代码（宋体/Courier New 9 磅，12 磅固定行距，浅色底纹+四周边框+制表位）
    If AddMissingStyle("论文程序代码", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文程序代码"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 12
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .ParagraphFormat.TabStops.ClearAll
            .ParagraphFormat.TabStops.Add 11.35, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 22.7, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 34, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 45.35, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 56.7, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 68.5, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 79.4, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 90.7, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 102.05, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 113.4, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 124.75, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 136.1, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 147.4, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 158.75, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 170.1, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 181.45, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 192.8, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 204.1, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 215.45, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 226.8, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 238.15, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 249.5, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 260.8, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 272.15, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 283.5, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 294.85, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 306.2, wdAlignTabLeft
            .ParagraphFormat.TabStops.Add 317.5, wdAlignTabLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Courier New"
            .Font.Bold = False
            .Font.Size = 9
            .QuickStyle = True
            With .Shading
                .Texture = wdTextureNone
                .ForegroundPatternColor = wdColorAutomatic
                .BackgroundPatternColor = -603917569
            End With
            With .Borders(wdBorderLeft)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            With .Borders(wdBorderRight)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            With .Borders(wdBorderTop)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            With .Borders(wdBorderBottom)
                .LineStyle = wdLineStyleSingle
                .LineWidth = wdLineWidth050pt
                .Color = wdColorAutomatic
            End With
            .Borders(wdBorderHorizontal).LineStyle = wdLineStyleNone
            With .Borders
                .DistanceFromTop = 1
                .DistanceFromLeft = 4
                .DistanceFromBottom = 1
                .DistanceFromRight = 4
                .Shadow = False
            End With
        End With
        With Options
            .DefaultBorderLineStyle = wdLineStyleSingle
            .DefaultBorderLineWidth = wdLineWidth050pt
            .DefaultBorderColor = wdColorAutomatic
        End With
    End If
    ' —— 样式：论文题目（宋体加粗三号居中）
    If AddMissingStyle("论文题目", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文题目"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文封面表格文字（仿宋_GB2312 四号居中）
    If AddMissingStyle("论文封面表格文字", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文封面表格文字"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "仿宋_GB2312"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 14
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文定义（仿宋_GB2312 小四，1.25 倍行距，段前段后 0.5 行，首行缩进 2 字符）
    If AddMissingStyle("论文定义", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .ParagraphFormat.CharacterUnitFirstLineIndent = 2
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.WidowControl = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceMultiple
            .ParagraphFormat.LineSpacing = Application.LinesToPoints(1.25)
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "仿宋_GB2312"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文表格文字（宋体/Times New Roman 五号，单倍行距）
    If AddMissingStyle("论文表格文字", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文表格文字"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.WidowControl = True
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文表题（宋体五号居中，20 磅固定行距，与下段同页）
    If AddMissingStyle("论文表题", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文表题"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文算法标题（宋体五号居中，20 磅固定行距，与下段同页）
    If AddMissingStyle("论文算法标题", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文图题（宋体五号居中，20 磅固定行距）
    If AddMissingStyle("论文图题", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.Hyphenation = False
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 10.5
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文图（宋体小四居中，1.5 倍行距，与下段同页）
    If AddMissingStyle("论文图", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文图题"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.LineSpacingRule = wdLineSpace1pt5
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文参考文献标题（宋体加粗三号居中，大纲 1 级，下段样式为"书目"）
    If AddMissingStyle("论文参考文献标题", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "书目"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文致谢标题（宋体加粗三号居中，大纲 1 级）
    If AddMissingStyle("论文致谢标题", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    ' —— 样式：论文作者成果（宋体/Times New Roman 小四，20 磅固定行距；新建时链接第 1 个列表模板）
    If AddMissingStyle("论文作者成果", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文作者成果"
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.Alignment = wdAlignParagraphJustify
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
            If styleWasCreated Then
                ActiveDocument.ListTemplates(1).ListLevels(1).LinkedStyle = "论文作者成果"
            End If
        End With
    End If
    ' —— 样式：论文作者成果标题（宋体加粗三号居中，大纲 1 级）
    If AddMissingStyle("论文作者成果标题", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文作者成果"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
        End With
    End If
    ' —— 样式：标题 1（宋体加粗三号居中，大纲 1 级；新建时链接多层列表模板第 1 级）
    If AddMissingStyle("标题 1", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel1
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphCenter
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 16
            .QuickStyle = True
            If styleWasCreated Then
                ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(1).LinkedStyle = "标题 1"
            End If
        End With
    End If
    ' —— 样式：标题 2（宋体加粗四号左对齐，大纲 2 级）
    If AddMissingStyle("标题 2", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel2
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 14
            .QuickStyle = True
            If styleWasCreated Then
                ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(2).LinkedStyle = "标题 2"
            End If
        End With
    End If
    ' —— 样式：标题 3（宋体加粗小四左对齐，大纲 3 级）
    If AddMissingStyle("标题 3", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitAfter = 0.5
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel3
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 12
            .QuickStyle = True
            If styleWasCreated Then
                ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(3).LinkedStyle = "标题 3"
            End If
        End With
    End If
    ' —— 样式：标题 4（宋体加粗小四左对齐，大纲 4 级）
    If AddMissingStyle("标题 4", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .ParagraphFormat.LineUnitBefore = 0.5
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel4
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 12
            .QuickStyle = True
            If styleWasCreated Then
                ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(4).LinkedStyle = "标题 4"
            End If
        End With
    End If
    ' —— 样式：标题 5（宋体加粗小四左对齐，大纲 5 级）
    If AddMissingStyle("标题 5", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel5
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = True
            .Font.Size = 12
            .QuickStyle = True
            If styleWasCreated Then
                ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(5).LinkedStyle = "标题 5"
            End If
        End With
    End If
    ' —— 样式：标题 6（宋体小四不加粗，大纲 6 级）
    If AddMissingStyle("标题 6", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .NextParagraphStyle = "论文正文"
            .ParagraphFormat.KeepWithNext = True
            .ParagraphFormat.KeepTogether = True
            .NoSpaceBetweenParagraphsOfSameStyle = True
            .ParagraphFormat.OutlineLevel = wdOutlineLevel6
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.Alignment = wdAlignParagraphLeft
            .Font.NameFarEast = "宋体"
            .Font.NameAscii = "Times New Roman"
            .Font.Bold = False
            .Font.Size = 12
            .QuickStyle = True
            If styleWasCreated Then
                ListGalleries(wdOutlineNumberGallery).ListTemplates(1).ListLevels(6).LinkedStyle = "标题 6"
            End If
        End With
    End If
    ' —— 样式：论文无序列表（列表样式；编号与缩进由模板编号级提供，此处不重链、不写缩进）
    If AddMissingStyle("论文无序列表", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .Font.Bold = False
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            ' 列表样式必然已存在，编号链接由模板自带：不重写图库级别、不 LinkToListTemplate。
            ' 重链会铸新 numId 并清掉提升段(a/b)的直接 numPr，改写 ListGalleries 还会污染本机 Word 全局设置；
            ' 编号位置漂移改由 FixListStyleIndents 归位（只遍历 doc.ListTemplates，值不同才写，幂等不累加）。
        End With
    End If
    ' —— 样式：论文无缩序号（列表样式；首行缩进完全由编号级提供，样式级不写任何缩进属性）
    If AddMissingStyle("论文无缩序号", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            ' 无缩序号是列表样式：首行缩进完全由编号级(NumberPosition=0.85cm)提供。
            ' 样式级不能写 FirstLineIndent/CharacterUnitFirstLineIndent/CharacterUnitLeftIndent（哪怕写 0）：
            ' 给样式 pPr 落 w:ind 会触发 Word 重排，清掉光标所在提升段的直接 numPr，故样式级不写任何缩进、也不加制表位。
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .Font.Bold = False
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            ' 列表样式必然已存在，编号链接由模板自带：不重写图库级别、不 LinkToListTemplate。
            ' 重链会铸新 numId 并清掉提升段(a/b)的直接 numPr，改写 ListGalleries 还会污染本机 Word 全局设置；
            ' 编号位置漂移改由 FixListStyleIndents 归位（只遍历 doc.ListTemplates，值不同才写，幂等不累加）。
        End With
    End If
    ' —— 样式：论文有序列表（列表样式；编号与缩进由模板编号级提供，此处不重链、不写缩进）
    If AddMissingStyle("论文有序列表", wdStyleTypeParagraph, objStyle, styleWasCreated) Then
        With objStyle
            .BaseStyle = wdStyleNormal
            .ParagraphFormat.FirstLineIndent = 0
            .ParagraphFormat.CharacterUnitFirstLineIndent = 0
            .ParagraphFormat.CharacterUnitLeftIndent = 0
            .ParagraphFormat.SpaceBefore = 0
            .ParagraphFormat.SpaceAfter = 0
            .Font.Bold = False
            .ParagraphFormat.LineSpacingRule = wdLineSpaceExactly
            .ParagraphFormat.LineSpacing = 20
            ' 列表样式必然已存在，编号链接由模板自带：不重写图库级别、不 LinkToListTemplate。
            ' 重链会铸新 numId 并清掉提升段(a/b)的直接 numPr，改写 ListGalleries 还会污染本机 Word 全局设置；
            ' 编号位置漂移改由 FixListStyleIndents 归位（只遍历 doc.ListTemplates，值不同才写，幂等不累加）。
        End With
    End If
    
    
    ' 标题/列表样式的实际编号位置按文档已生效的模板归位（幂等，不重链、不污染图库）
    FixListStyleIndents
    ' 恢复之前暂存的选区
    If boolSelMoved Then
        On Error Resume Next
        objSavedRange.Select
        On Error GoTo ERROR_HANDLER
    End If
    MsgBox "已经检查了所有的模板样式，并对必要的样式进行了恢复!", vbInformation Or vbOKOnly, C_TITLE
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
If boolSelMoved Then
    On Error Resume Next
    objSavedRange.Select
End If
    ShowErrorMsg Err, "检查并恢复缺失的样式时出错: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 调试辅助（项目内未被调用）：检查列表库中"标题 x"关联的列表模板是否存在
Private Sub CheckHeadingListGallery()
    Dim headingLevel As Integer
    Dim listTempl As ListTemplate
    
    ' 设置要检查的标题级别(1-9)
    headingLevel = 1
    
    ' 获取标题级别的列表模板(来自列表库)
    On Error Resume Next
    Set listTempl = ListGalleries(wdOutlineNumberGallery).ListTemplates(headingLevel)
    On Error GoTo 0
    
    If Not listTempl Is Nothing Then
        MsgBox "标题" & headingLevel & "在列表库中关联的列表模板存在"
        ' 可以进一步检查这个模板是否在文档中使用
    Else
        MsgBox "标题" & headingLevel & "在列表库中没有预定义的列表模板"
    End If
End Sub

' 判断当前文档中是否存在指定名称的样式（容错：不存在时返回 False）
Private Function StyleExists(ByVal StyleName As String) As Boolean
    Dim objStyle As Style
    
    On Error Resume Next
    'Try To find the style in the document
    Set objStyle = ActiveDocument.Styles(StyleName)
    StyleExists = Not (objStyle Is Nothing)
End Function

'------------------------------------------------------------------------------
' 过程：FixListStyleIndents
' 功能：把三种论文列表样式关联的编号级别位置归位到模板标准（幂等：值不同才写）：
'   - 论文无缩序号：NumberPosition=0.85cm，TextPosition=0，级别后缀为空格；
'   - 论文有序列表/论文无序列表：NumberPosition=0.85cm，TextPosition=1.7cm，级别后缀为制表符；
'   同时归位样式段落缩进（两种普通列表：左缩进 1.7cm、首行 -0.85cm；
'   无缩序号只归位 LeftIndent，绝不写首行缩进），绝对值与字符单位成对写。
' 设计：只遍历 doc.ListTemplates，不写全局 ListGalleries、不重链编号（避免新增 numId）。
'------------------------------------------------------------------------------
Private Sub FixListStyleIndents()
    Dim doc As Document
    Dim listTemp As ListTemplate
    Dim lvl As ListLevel
    Dim objStyle As Style
    Dim i As Integer
    Dim n As Integer
    Dim bHit As Boolean
    Dim nm As String
    Dim pNum As Double
    Dim pTxt As Double
    Dim pSuff As Long
    Dim sLeft As Double
    Dim sFirst As Double
    Dim sCharFirst As Long

    Set doc = ActiveDocument
    On Error Resume Next
    For Each listTemp In doc.ListTemplates
        For i = 1 To 9
            Set lvl = listTemp.ListLevels(i)
            If Err.Number = 0 Then
                nm = lvl.LinkedStyle
                bHit = False
                Select Case nm
                    Case "论文无缩序号"
                        pNum = CentimetersToPoints(0.85)
                        pTxt = 0
                        pSuff = wdTrailingSpace
                        bHit = True
                    Case "论文有序列表"
                        pNum = CentimetersToPoints(0.85)
                        pTxt = CentimetersToPoints(1.7)
                        pSuff = wdTrailingTab
                        bHit = True
                    Case "论文无序列表"
                        pNum = CentimetersToPoints(0.85)
                        pTxt = CentimetersToPoints(1.7)
                        pSuff = wdTrailingTab
                        bHit = True
                End Select
                If bHit Then
                    If Abs(lvl.NumberPosition - pNum) > 1 Then lvl.NumberPosition = pNum
                    If Abs(lvl.TextPosition - pTxt) > 1 Then lvl.TextPosition = pTxt
                    If lvl.TrailingCharacter <> pSuff Then lvl.TrailingCharacter = pSuff
                    Err.Clear
                    Set objStyle = doc.Styles(nm)
                    If Err.Number = 0 Then
                        If nm = "论文无缩序号" Then
                            ' 无缩序号的首行缩进/编号悬挂完全由编号级(NumberPosition=0.85, TextPosition=0)提供。
                            ' 样式级绝不写 FirstLineIndent / CharacterUnitFirstLineIndent：列表样式读它会返回编号派生值(约24.1磅)而非 0，
                            ' 写回即给样式 pPr 落 w:firstLine，触发 Word 重排、清掉光标所在提升段的直接 numPr。
                            ' 但用户手工改过样式"段落左侧缩进"时，需把 LeftIndent 归位回默认 0（只碰左缩进，先磅值后字符单位，容差幂等）。
                            With objStyle.ParagraphFormat
                                If Abs(.LeftIndent) > 1 Then .LeftIndent = 0
                                If .CharacterUnitLeftIndent <> 0 Then .CharacterUnitLeftIndent = 0
                            End With
                        Else
                            ' 编号悬挂 0.85 厘米，文字回到 1.7 厘米
                            sLeft = CentimetersToPoints(1.7)
                            sFirst = CentimetersToPoints(-0.85)
                            sCharFirst = 0
                            ' 必须先写绝对磅值再写字符单位：只写 CharacterUnit 系属性清不掉已存在的 w:left
                            With objStyle.ParagraphFormat
                                If Abs(.LeftIndent - sLeft) > 1 Then .LeftIndent = sLeft
                                If Abs(.FirstLineIndent - sFirst) > 1 Then .FirstLineIndent = sFirst
                                If .CharacterUnitLeftIndent <> 0 Then .CharacterUnitLeftIndent = 0
                                If .CharacterUnitFirstLineIndent <> sCharFirst Then .CharacterUnitFirstLineIndent = sCharFirst
                            End With
                        End If
                        If Err.Number = 0 Then n = n + 1
                    End If
                    Err.Clear
                    Set objStyle = Nothing
                End If
            End If
            Err.Clear
            Set lvl = Nothing
        Next i
    Next listTemp
    On Error GoTo 0
    Debug.Print "FixListStyleIndents 处理的列表级别数: " & n
End Sub

'------------------------------------------------------------------------------
' 函数：AddMissingStyle
' 功能：确保样式存在且类型正确（供 CheckEnsureStyles 使用）。
' 逻辑：已存在且类型正确 → NewStyle 指向该样式，返回 True（styleWasCreated=False）；
'       不存在 → 新建样式并返回 True（列表样式不支持自动创建，抛 ERR_USRMSG）；
'       存在但类型错误 → 旧样式改名为 "原名 backupN" 后新建。
' 参数：styleWasCreated —— 输出：本次是否新建（调用方据此决定是否建立编号链接）
'------------------------------------------------------------------------------
Private Function AddMissingStyle(ByVal StyleName As String, ByRef StyleType As WdStyleType, ByRef NewStyle As Style, ByRef styleWasCreated As Boolean) As Boolean
    Dim i As Long
    styleWasCreated = False
    
    If Not StyleExists(StyleName) Then
        If StyleType = wdStyleTypeList Then
            'Auto-creation of list styles is Not supported in this version
            Err.Raise ERR_USRMSG, , "列表样式 '" & StyleName & "' 已被删除，无法自动恢复！"
        End If
    Else
        Set NewStyle = ActiveDocument.Styles(StyleName)
        If NewStyle.Type = StyleType Then
            'Style exists And the style type is correct --> Exit
            AddMissingStyle = True
            styleWasCreated = False
            Exit Function
        ElseIf StyleType = wdStyleTypeList Then
            'Auto-creation of list styles is Not supported in this version
            Err.Raise ERR_USRMSG, , "列表样式 '" & StyleName & "' 已经被修改, 无法自动恢复！"
        Else
            'Style exists, but the style type is incorrect --> rename the existing style
            Do
                'Look For a free name
                If Not StyleExists(StyleName & " backup" & i) Then
                    Exit Do
                End If
                i = i + 1
            Loop
            'Rename the style
            ActiveDocument.Styles(StyleName).NameLocal = StyleName & " backup" & i
        End If
    End If
    'Add a New style As a copy of the normal style
    Set NewStyle = ActiveDocument.Styles.Add(StyleName, StyleType)
    NewStyle.Font = ActiveDocument.Styles(wdStyleNormal).Font
    If StyleType <> wdStyleTypeParagraph Then
        NewStyle.ParagraphFormat = ActiveDocument.Styles(wdStyleNormal).ParagraphFormat
        NewStyle.AutomaticallyUpdate = False
    End If
    AddMissingStyle = Not (NewStyle Is Nothing)
    styleWasCreated = AddMissingStyle
    Exit Function
End Function

' Ribbon onLoad 回调：激活自定义选项卡 CuitTab（CheckAddIns 调用当前被注释）
Public Sub LoadCuitRibbon_RibbonFun(IRibbon As IRibbonUI)
    On Error Resume Next
    IRibbon.ActivateTab ("CuitTab")
    ' CheckAddIns
End Sub

'------------------------------------------------------------------------------
' 函数：ApplyParaStyle
' 功能：为当前选区应用段落样式，并规范光标位置（折叠到段首）。
' 参数：StyleName      —— 自定义样式名（BuiltInStyleID=0 时使用）
'       BuiltInStyleID —— Word 内置样式常量（非 0 时优先）
'       booMultiPara   —— 是否允许跨多段；False 时跨段选择抛 ERR_USRMSG 取消
' 返回：True = 成功；样式不存在时提示使用"模板检查恢复"并走错误处理
'------------------------------------------------------------------------------
Private Function ApplyParaStyle(ByVal StyleName As String, ByVal BuiltInStyleID As Integer, ByVal booMultiPara As Boolean) As Boolean
    ' Applies a paragraph style To the current selection
    ' - If the booMultiPara flag is Not active, the Function is cancelled For multi-paragraph selections
    ' - Set the cursor To the beginning of the current paragraph
    Dim objStyle As Style
    
    On Error Resume Next
    If BuiltInStyleID <> 0 Then
        Set objStyle = ActiveDocument.Styles(BuiltInStyleID)
    Else
        Set objStyle = ActiveDocument.Styles(StyleName)
    End If
    On Error GoTo ERROR_HANDLER
    If objStyle Is Nothing Then
        Err.Raise ERR_USRMSG, , "该模版中找不到预定义的段落类型 '" & StyleName & "'." & vbCrLf & _
        "请使用'模板检查恢复'按钮对其进行恢复！"
    End If
    'If objStyle <> "论文正文" Then Exit Function
    With Selection
        'check whether text is highlighted
        If .Start <> .End Then
            'some text is selected
            If (.End > .Paragraphs(1).Range.End) Then
                'multiple paragraphs are selected
                If Not booMultiPara Then
                    'If Not supported, cancel
                    Err.Raise ERR_USRMSG, , "该功能只能应用于一个段落!"
                End If
            End If
        End If
        .ParagraphFormat.Style = objStyle
        'collapse the selection
        .Collapse wdCollapseStart
        'go up, If the cursor is Not at the beginning of the paragraph
        If .Start > .Paragraphs(1).Range.Start Then
            .MoveUp wdParagraph, 1
        End If
    End With
    ApplyParaStyle = True
    Exit Function
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用段落样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Function

'------------------------------------------------------------------------------
' 函数：ApplyCharStyle
' 功能：为当前选区应用字符样式；无选区时自动扩展到光标所在词（至空格或段落标记）。
' 说明：仅对"论文正文"样式执行实际应用（当前两处调用均传"论文正文"）。
' 返回：True = 成功
'------------------------------------------------------------------------------
Private Function ApplyCharStyle(ByVal StyleName As String, ByVal BuiltInStyleID As Integer) As Boolean
    ' Applies a character style To the current selection
    ' If there is no highlighted selection, expand it, Until the Next space of paragraph is found
    Dim objStyle As Style
    
    On Error Resume Next
    If BuiltInStyleID <> 0 Then
        Set objStyle = ActiveDocument.Styles(BuiltInStyleID)
    Else
        Set objStyle = ActiveDocument.Styles(StyleName)
    End If
    On Error GoTo ERROR_HANDLER
    If objStyle Is Nothing Then
        Err.Raise ERR_USRMSG, , "该模版中找不到预定义的字符类型 '" & StyleName & "'." & vbCrLf & _
        "请使用'模板检查恢复'按钮对其进行恢复！"
    End If
    If objStyle <> "论文正文" Then Exit Function
    With Selection
        'If no text is highlighted, expand the selection up To the Next space Or paragraph
        If .Start = .End Then
            .MoveStartUntil " " & vbCrLf, wdBackward
            .MoveEndUntil " " & vbCrLf, wdForward
        End If
        .Style = objStyle
    End With
    ApplyCharStyle = True
    Exit Function
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用字符样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Function

'------------------------------------------------------------------------------
' 过程：MakeStandard_RibbonFun（Ribbon 按钮"论文正文"）
' 功能：把选区恢复为"论文正文"的标准格式：
'   - 字体/加粗/斜体与段落样式不一致，或选区仅切到部分字符 → 清除字符级直接格式；
'   - 否则对多段选区先处理首段以外的其余段落，再处理首段
'     （首段已是论文正文则清字符格式，否则应用段落样式）；
' 结束后恢复原选区，整个过程为一条自定义撤销记录。
'------------------------------------------------------------------------------
Public Sub MakeStandard_RibbonFun(control As IRibbonControl)
    ' 1. Different styles selected -> apply the default paragraph style
    ' 2. The font is Not the paragraph standard -> apply the default character format
    ' 3. Part of a paragraph selection -> apply the default character format
    ' 4. All other cases: apply the default paragraph style, If Not yet present. If present, apply the default character format
    ' The default paragraph format can be "p1a" Or "normal", depending from the context
    Dim ur As UndoRecord
    Dim booApplyCharFormat As Boolean
    Dim objFirstPara As Paragraph
    Dim objRangeSave As Range
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用正文样式"
    If Selection.ParagraphFormat.Style Is Nothing Then
        booApplyCharFormat = False
    ElseIf (Selection.Font.name <> Selection.ParagraphFormat.Style.Font.name) Or _
            (Selection.Font.Italic <> Selection.ParagraphFormat.Style.Font.Italic) Or _
            (Selection.Font.Bold <> Selection.ParagraphFormat.Style.Font.Bold) Then
        booApplyCharFormat = True
    ElseIf Selection.Start = Selection.End Then
        booApplyCharFormat = False
    ElseIf InStr(1, Selection.text, Chr(13)) = 0 Then
        booApplyCharFormat = True
    Else
        booApplyCharFormat = False
    End If
    Set objRangeSave = Selection.Range
    If booApplyCharFormat Then
        ApplyCharStyle "论文正文", 0
    Else
        'NormalSpacing control
        'Separate the first paragraph
        Set objFirstPara = Selection.Paragraphs(1)
        If objFirstPara Is Nothing Then Err.Raise ERR_CANCEL
        'If more than one paragraph is selected, first format the rest of the selection
        If Selection.End > objFirstPara.Range.End Then
            Selection.MoveStart wdParagraph, 1
            ApplyParaStyle "论文正文", 0, True
        End If
        objFirstPara.Range.Select
        If Selection.Style = ActiveDocument.Styles("论文正文").NameLocal Then
            ApplyCharStyle "论文正文", 0
        Else
            ApplyParaStyle "论文正文", 0, True
        End If
    End If
    Application.ScreenRefresh
    ur.EndCustomRecord
    
    objRangeSave.Select
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "应用正文样式时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' Ribbon 按钮"源代码"回调：为所选段落应用"论文程序代码"样式（支持多段）
Public Sub MakeProgCode_RibbonFun(control As IRibbonControl)
    Dim ur As UndoRecord
    
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "应用源代码样式"
    ApplyParaStyle "论文程序代码", 0, True
    Application.ScreenRefresh
    ur.EndCustomRecord
End Sub

' 示例过程（当前未调用）：打开 Word 内置"交叉引用"对话框并预填参数
Sub OpenCrossReferenceDialog()
    '未使用
    With Application.Dialogs(wdDialogInsertCrossReference)
        ' 设置默认参数（可选）
        .ReferenceType = "图"  ' 引用类型：标题、书签、脚注等
        '        SendKeys "%r{down 1}", True
        '        .ReferenceKind = wdNumberRelativeContext
        '        SendKeys "%h", True
        .ReferenceItem = "图1-2 论文结构图"
        .Show
    End With
End Sub

' 检测 MathType / AxMath 加载项是否已安装，结果写入全局标志
' 说明：当前调用点已注释（LoadCuitRibbon 中未启用），保留备用
Private Sub CheckAddIns()
    '检查MathType和AxMath是否安装了
    Dim addInTemplate As Template
    
    On Error Resume Next
    mathTypeFound = False
    axMathFound = False
    
    For Each addInTemplate In Application.Templates
        If InStr(1, addInTemplate.name, "AxMath", vbTextCompare) > 0 Then
            axMathFound = True
            Exit For
        ElseIf InStr(1, addInTemplate.name, "MathType", vbTextCompare) > 0 Then
            mathTypeFound = True
            Exit For
        End If
    Next
End Sub

' 调试示例（当前未调用）：演示嵌套域（SEQ）的插入写法
Sub NestedField()
    ' 未使用
    Dim aField As Field, bField As Field
    Dim aRange As Range
    Dim currentRange As Range
    
    Selection.TypeText "图"
    Set currentRange = Selection.Range
    With ActiveDocument
        Set aField = currentRange.Fields.Add(currentRange, wdFieldEmpty, "MACROBUTTON AMMPlaceRM \* MERGEFORMAT -", False) '创建空白域，并写入域代码
        Set aRange = .Range(aField.Code.End - 2, aField.Code.End - 2)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "SEQ AMEqn \h \* MERGEFORMAT", False) '在aRange对象位置插入域
        Set aRange = .Range(aField.Code.End - 2, aField.Code.End - 2)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "SEQ AMChap \c \* Arabic \* MERGEFORMAT", False) '在aRange对象位置插入域
        Set aRange = .Range(aField.Code.End - 1, aField.Code.End)
        Set bField = aRange.Fields.Add(aRange, wdFieldEmpty, "SEQ 表 \* ARABIC \s 1", False) '在aRange对象位置插入域
        aField.Update '更新域，效果等同于显示域结果
    End With
    Selection.TypeText " "
End Sub

' 调试示例（当前未调用）：更新全部域并切换域代码显示
Sub ToggleFieldCode()
    ' 未使用
    ActiveDocument.Fields.Update
    ActiveDocument.Fields.ToggleShowCodes
End Sub

' 调试过程（当前未调用）：查找"标题 1"样式链接到的列表模板并弹窗报告
Sub FindListTemplateLinkedToHeading()
    ' 未使用
    Dim doc As Document
    Dim listTemp As ListTemplate
    Dim lvl As ListLevel
    Dim targetStyleName As String
    Dim foundTemplate As ListTemplate
    Dim listTempIdx As Integer
    Dim listLvlIdx As Integer
    
    Set doc = ActiveDocument
    listTempIdx = 0
    listLvlIdx = 0
    targetStyleName = "标题 1" ' 替换为需要查找的标题样式名
    
    ' 遍历所有列表模板
    For Each listTemp In doc.ListTemplates
        listTempIdx = listTempIdx + 1
        ' 检查每个列表层级是否链接到目标样式
        listLvlIdx = 0
        For Each lvl In listTemp.ListLevels
            listLvlIdx = listLvlIdx + 1
            If lvl.LinkedStyle = targetStyleName Then
                Set foundTemplate = listTemp
                Exit For
            End If
        Next lvl
        If Not foundTemplate Is Nothing Then Exit For
    Next listTemp
    
    ' 输出结果
    If Not foundTemplate Is Nothing Then
        MsgBox "标题样式 """ & targetStyleName & """ 链接到列表模板: " & foundTemplate.name, vbInformation, C_TITLE
        MsgBox "listTempIdx: " & listTempIdx & "listLvlIdx: " & listLvlIdx, vbInformation, C_TITLE
    Else
        MsgBox "未找到链接到样式 """ & targetStyleName & """ 的列表模板。", vbExclamation, C_TITLE
    End If
End Sub

' 调试过程（当前未调用）：弹窗显示文档第 1 个列表模板名称
Sub TestStyle()
    ' 未使用
    Dim StyleName As String
    'StyleName = "论文题目"
    'MsgBox "样式'" & StyleName & "'" & StyleExists(StyleName), vbOKOnly, C_TITLE
    'MsgBox "列表名称：" & ActiveDocument.Styles("标题 1").ListTemplate.name, vbOKOnly, C_TITLE
    '    For Each lt In ListGalleries(wdOutlineNumberGallery).ListTemplates
    '        MsgBox lt.name
    '    Next lt
    
    MsgBox "name: " & ActiveDocument.ListTemplates(1).name, vbInformation, C_TITLE
End Sub

' 调试过程（当前未调用）：把文档全部书签的名称与位置文本导出到新文档
Sub ListAllBookmarks()
    ' 未使用
    Dim bm As bookmark
    Dim i As Integer
    Dim doc As Document
    
    Set doc = ActiveDocument
    i = 1
    
    ' 创建新文档显示结果
    Dim newDoc As Document
    Set newDoc = Documents.Add
    newDoc.Content.text = "文档中共有 " & doc.Bookmarks.Count & " 个书签：" & vbCrLf & vbCrLf
    
    ' 列出所有书签
    For Each bm In doc.Bookmarks
        newDoc.Content.InsertAfter i & ". 书签名称: " & bm.name & vbCrLf
        newDoc.Content.InsertAfter "   位置文本: " & bm.Range.text & vbCrLf & vbCrLf
        i = i + 1
    Next bm
    
    ' 格式化输出文档
    newDoc.Content.Paragraphs.Format.SpaceAfter = 0
    newDoc.Range(0, 0).Select
End Sub

'==============================================================================
' 交叉引用模块（InsertCrossReference）
' 两阶段式交叉引用助手（源于第三方 VBA 方案并完成中文本地化）：
'   第 1 次触发：在光标处插入临时书签 tempforInsert，进入"插入模式"；
'   把光标移到目标（图题/表题/标题/书签）后第 2 次触发：插入交叉引用并跳回临时书签位置；
'   若光标已位于 REF/PAGEREF 域内，则按引用类别在配置的各格式选项间循环切换。
' 默认格式配置位于 InsertCrossReference_ 内的配置区。
'==============================================================================
'***** Purpose *************************************************************
'
' Comfortably insert cross references in MSWord
'
'***************************************************************************

'***** Useage **************************************************************
'
' 1) Put the cursor To the location in the document where the
'    crossreference shall be inserted,
'    Then press the keyboard shortcut.
'    A temporary bookmark is inserted
'    (If their display is enabled, grey square brackets will appear).
' 2) Move the cursor To the location To where the crossref shall point.
'    Supported are:
'    * Bookmarks
'        e.g. "[42]" (bibliographic reference)
'    * Headlines
'    * Subtitles of Figures, Abbildungen, Tables, Tabellen, etc.
'        (preferably these should be realised via { SEQ Table} etc.)
'        Examples:
'            - { SEQ Figure}: "Figure 123", "Figure 12-345"
'            - { SEQ Table} : "Table 123", "Table 12-345"
'            - { SEQ Ref}   : "[42]"
'    * More of the above can be configured, see below.
'    Hint: Recommendation For large documents: use the navigation pane
'          (View -> Navigation -> Headlines) To quickly find the
'          destination location.
'    Hint: Cross references To hidden text are Not possible
'    Hint: The macro may fail trying To cross reference To locations that
'          have heavily been edited (deletions / moves) While
'          "track changes" (markup mode) was active.
' 3) Press the keyboard shortcut again.
'    The cursor will jump back To the location of insertion
'    And the crossref will have been inserted. Done!
' 4) Additional Function:
'    Positon the cursor at a cross reference field
'    (If you have configured chained cross reference fields,
'    put the cursor To the last field in the chain).
'    Press the keyboard shortcut.
'    - The field display toggles To the Next configured option,
'      e.g. from "see Chapter 1" To "cf. Introduction".
'    - Subsequently added cross references will use the latest format
'      (persistent Until Word is exited).
'
'    You can configure multiple options on how the cross references
'    shall be inserted,
'       e.g. As "Figure 12" Or "Figure 12 - Overview" etc..
'    See below under "=== Configuration" on how
'    To modify the default configuration.
'    Once configured, you can toggle between the different options
'    one after the other As follows:
'    - put the cursor inside a cross reference field, Or immediately
'      behind it (it is generally recommended To Set <Field shading>
'      To <Always> (see https://wordribbon.tips.net/T006107_Controlling_Field_Shading.html)
'      in order To have fields highlighted by grey background.
'    - press the keyboard shortcut
'    - that field toggles its display To be according To the Next option
'    - the current selection is remembered For subsequent
'      cross reference inserts (persistent Until closure of Word)
'
'***************************************************************************

' ============================================================================================
'
' === Main code / entry point
'
' ============================================================================================
'------------------------------------------------------------------------------
' 过程：InsertCrossReference_RibbonFun（Ribbon 按钮"插入交叉引用"）
' 功能：调用核心过程 InsertCrossReference_ 完成两阶段插入/格式切换；
'       若插入点附近存在引用域，则清除其直接格式并套用"论文正文"样式，
'       使交叉引用与正文格式保持一致。
'------------------------------------------------------------------------------
Public Sub InsertCrossReference_RibbonFun(control As IRibbonControl)
    'Private Sub test_InsertCrossReference()
    Dim rng As Range
    
    Call InsertCrossReference_
    
    ' 消除交叉引用的格式，使其和论文正文样式一直并更新
    Set rng = Selection.Range
    If rng.Start > 0 Then
        rng.MoveStart wdCharacter, -1
        If rng.Fields.Count > 0 Then
            rng.Fields(1).Select
            Selection.ClearFormatting
            Selection.Style = ActiveDocument.Styles("论文正文")
            Selection.Collapse Direction:=wdCollapseEnd
        Else
            rng.MoveStart wdCharacter, 1
        End If
    End If
End Sub

'------------------------------------------------------------------------------
' 函数：InsertCrossReference_（交叉引用核心过程，支持两阶段插入与格式切换）
' 状态：Static isActive 记住当前是否处于插入模式；cfgP* 记住三类引用
'       （标题 / 书签 / 图表公式）当前选中的格式选项指针（Word 退出前保持）。
' 输出：isActiveState —— 返回当前是否仍处于插入模式。
' 流程：
'   非插入模式 → 光标在 REF/PAGEREF 域内则切换到下一格式并重写该域；
'                否则在光标处放临时书签 tempforInsert，进入插入模式。
'   插入模式   → 解析光标所在元素类型（编号项 / 标题 / SEQ 题注 / 书签），
'                跳回临时书签处按当前选项插入交叉引用，清理书签并退出插入模式。
' 依赖：VBScript.RegExp（后期绑定 CreateObject，无需引用库）。
'------------------------------------------------------------------------------
Function InsertCrossReference_(Optional isActiveState As Variant)
    ' Preparation:
    ' 1) Make sure, the following References are ticked in the VBA editor:
    '       - Microsoft VBScript Regular Expressions 5.5
    '    How To Do it: https://www.datanumen.com/blogs/add-object-library-reference-vba/
    '    Since 200902, this is no longer necessary.
    ' 2) Put this macro code in a VBA module in your document Or document template.
    '    It is recommended To put it into <normal.dot>,
    '    Then the functionality is available in any document.
    ' 3) Assign a keyboard shortcut To this macro (recommendation: Alt+Q)
    '    This works like this (in Office 2010):
    '      - File -> Options -> Adapt Ribbon -> Keyboard Shortcuts: Modify...
    '      - Select from Categories: Macros
    '      - Select form Macros: [name of the Macro]
    '      - Assign keyboard shortcut...
    ' 4) Alternatively To 3) Or in addition To the shortcut, you can assign this
    '    macro To the ribbon button "Insert -> CrossReference".
    '    However, Then you will Not be able any more To access Word's dialog
    '    For inserting cross references.
    '      To assign this Sub To the ribbon button "Insert -> CrossReference",
    '      just rename this Sub To "InsertCrossReference" (without underscore).
    '      To de-assign, re-rename it To something like
    '      "InsertCrossReference_" (With underscore).
    '
    ' Revision History:
    ' 151204 Beginn der Revision History
    ' 160111 Kann jetzt auch umgehen mit Numerierungen mit Bindestrich ?la "Figure 1-1"
    ' 160112 Jetzt auch Querverweise m鰃lich auf Dokumentenreferenzen ?la "[66]" mit Feld " SEQ Ref "
    ' 160615 Felder werden upgedatet falls n鰐ig
    ' 180710 Support f黵 "Nummeriertes Element"
    ' 181026 Generischerer Code f黵 Figure|Table|Abbildung
    ' 190628 New Function: toggle To insert numeric Or text references ("\r")
    ' 190629 Explanations And UI changed To English
    ' 190705 More complete And better configurable inserts
    ' 190709 Expanded configuration possibilities due To text sequences
    ' 200901 Function <IsInArray()> can cope With empty arrays
    ' 200902 Late binding is used To reference the RegExp-library ()
    ' 201112 Support For the \#0 switch
    
    Static isActive As Boolean ' remember whether we are in insertion mode
    Static cfgPHeadline As Integer ' ptr To current config For Headlines
    Static cfgPBookmark As Integer ' ptr To current config For Bookmarks
    Static cfgPFigureTE As Integer ' ptr To current config For Figures, Tables, ...
    
    Dim paramRefType As Variant ' type of reference (WdReferenceType)
    Dim paramRefKind As Variant ' kind of reference (WdReferenceKind)
    Dim paramRefText As Variant ' content of the field
    Dim novbCrLf As String ' dito, but w/o trailing CrLf
    Dim paramRefRnge As Range                ' range containing the reference
    Dim paramRefReal As String ' which of the three configurations
    
    Dim storeTracking As Variant ' temporarily remember the status of "TrackRevisions"
    Dim prompt As String ' text For msgbox
    Dim Response        As Variant              ' user's response To msgbox
    Dim lastpos As Variant
    Dim retry           As Boolean
    Dim found As Boolean
    Dim Index As Variant
    Dim linktype As Variant
    Dim searchstring As String
    Dim allowed As Boolean
    Dim SEQLettering As String
    Dim SEQCategory As String
    Dim Codetext As String
    
    ' ============================================================================================
    ' === Configuration
    ' (This is the (default) configuration that was used before there was any Preference Management.
    '  We leave this in the code To still be able To run InsertCrossReference
    '  without Preference Management.)
    ' The following defines how the crossreferences are inserted.
    ' You may reconfigure according To your preferences. Or just use the defined defaults.
    '
    ' For a basic understanding, it is helpful To know the hierarchy of configurations:
    '   configurations
    '       options
    '           parts
    '               switches
    '
    ' There are three configurations according To the three types of fields:
    '   cfgHeadline For Headlines
    '   cfgBookmark For Bookmark
    '   cfgFigureTE For Figures/Tables/Equations/...
    '
    ' For each configuration, multiple options can be configured.
    ' These are the options between which you can toggle. Accordingly, a certain reference
    ' would be displayed e.g As
    '    Figure 1 - System overview
    '    Figure 1
    '    System overview
    '    ...
    '
    ' Each option can have multiple parts, where parts are
    '   either Field code sequences          (example: <REF \h \r>)
    '   Or     text       sequences          (example: <see chapter >).
    ' Text sequences must be enclosed in <'> (example: <' - '>).
    ' The <? is used To represent a non-breaking space.
    '
    ' Each Field code sequence can have multiple switches (example: <\h \r>).
    '
    '
    ' When Word is started, the configurations always default To the first option.
    ' When you toggle, you switch To the Next option of the configuration. After the last defined
    ' option, the first reappears. Toggling applies To the selected type of fields only,
    ' thus there are three independent toggles For Headlines, Bookmarks And FigureTEs.
    ' After toggling, the selected option is remembered For subsequent inserts of the
    ' respective type. The memory is persistent Until Word is closed.
    ' The individual options are defined in the configuration string, one after the other,
    ' seperated by the sign <|>.
    '
    ' The meaning of the individual switches is similar To the switches of Word's {REF} field:
    '   Main switches:
    '     <REF>,<R>     element's name
    '     <PAGEREF>,<P> insert pagenumber instead of reference
    '     <' '>         text sequence, allows To combine cross references To things like
    '                   <(see chapter 32 on page 48 BELOW)>
    '   Modifier switches:
    '     <\r>          Number instead of text
    '     <\p>          insert <above> Or <below> (Or whatever it is in your local language)
    '     <\n>          no context                              (Not applicable To cfgFigure)
    '     <\w>          full context                            (Not applicable To cfgFigure)
    '     <\c>          combination of category + number + text (Not applicable To cfgBookmark)
    '     <\h>          insert the cross reference As a hyperlink
    '
    '
    ' === 配置串定义：多个可切换格式用 | 分隔；单引号包裹的是文本片段，其余为域代码片段；
    ' === ? 代表不间断空格（Chr(160)）；R/P 为 REF/PAGEREF 的简写（由 ReplaceAbbrev 展开）
    Dim cfgHeadline As String ' configurations For Headlines
    Dim cfgBookmark As String ' configurations For Bookmarks
    Dim cfgFigureTE As String ' configurations For Figures, Tables, ...
    
    ' Configuration For Headlines:
    cfgHeadline = "R \r  |REF |R \r '??R  |'(see chapter 'R \r' on page 'PAGEREF')'|R \r ' on p.?PAGEREF|R \p       "
    '             "number|text|number?皌ext| (see chapter  XX    on page YY       ) |number on p.癤X      |above/below"
    '
    ' Configuration For Bookmarks:
    cfgBookmark = "R    |PAGEREF|R \p       |R  ' (see? R \p    ')'"
    '             "text |pagenr |above/below|text (see癮bove/below) "
    '
    ' Configuration For Figures, Tables, Equations, ...:
    '    cfgFigureTE = "R \r     |R \r    '??R  |R   |P     |R \p       |R \c            |R \#0 "
    '             "Figure xx|Figure xx - desc|desc|pagenr|above/below|Figure xxTabdesc|xx    "
    
    ' Favourite configuration of User1:
    '    cfgHeadline = "R \r|'chapter? R \r|R \r'??R"     ' number | text | number - text
    '    cfgBookmark = "R"                                   ' text   | pagenumber
    cfgFigureTE = "R \r" ' Fig XX | description | combi
    
    ' Here you can define additional default parameters which shall generally be appended:
    ' Here we define
    '   - that cross references shall always be inserted As hyperlinks
    '   - that the /* MERGEFORMAT switch shall be Set
    Dim cfgHeadlineAddDefaults As String ' additional default switches For Headlines
    Dim cfgBookmarkAddDefaults As String ' additional default switches For Bookmarks
    Dim cfgFigureTEAddDefaults As String ' additional default switches For Figures, Tables, ...
    
    cfgHeadlineAddDefaults = "\h \* MERGEFORMAT "
    cfgBookmarkAddDefaults = "\h \* MERGEFORMAT "
    '    cfgFigureTEAddDefaults = "\h \* MERGEFORMAT "
    cfgFigureTEAddDefaults = "\h "
    '
    ' Define here the subtitles that shall be recognised. Add more As you wish:
    Const subtitleTypes = "Figure|Fig.|Abbildung|Abb.|Table|Tab.|Tabelle|Equation|Eq.|Gleichung"
    '
    ' Use regex-Syntax To define how To determine subtitles from headers:
    ' ("? is a special character that will be replaced With the above <subtitleTypes>.)
    Const subtitleRecog = "((^(?)([\s\xa0]+)([-\.\d]+):?([\s\xa0]+)(.*))"
    ' Above example:
    '   To be recognised As a subtitle the string
    '      - must start With one of the keywords in <subtitlTypes>
    '      - be followed by one Or more of (whitespaces Or character xa0=160=&nbsp;)
    '      - be followed by one Or more digits Or dots Or minuses (Or any combination thereof)
    '      - be followed by zero Or one colon
    '      - be followed by one Or more of (whitespaces Or character xa0=160=&nbsp;)
    '      - be followed by zero Or more additional characters
    '
    ' === End of Configuration
    ' ============================================================================================
    
    Dim ur As UndoRecord
    
    ' === 配置来源：若存在偏好管理窗体 UF_PreferenceMgr 则用其注册表配置，
    ' === 否则使用上方硬编码的默认配置串
    ' === Is there a Preference Management?
    ' We want To be able To use this routine With And without a PreferenceMgr, thus:
    Dim tmpVal As String
    Dim obj As Object
    Dim Config As Object
    Set Config = CreateObject("Scripting.Dictionary")
    
    Set obj = Nothing
    On Error Resume Next
    Set obj = UserForms.Add("UF_PreferenceMgr")
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "插入交叉引用"
    
    If obj Is Nothing Then
        ' === There is *no* Preference Management.
        ' === Read hard-coded configuration from above into variables ============================
        '        cfgHeadline = Replace(cfgHeadline, "?, Chr(160))
        '        cfgHeadline = AddDefaults(cfgHeadline, cfgHeadlineAddDefaults)
        '        cfgBookmark = Replace(cfgBookmark, "?, Chr(160))
        '        cfgBookmark = AddDefaults(cfgBookmark, cfgBookmarkAddDefaults)
        '        cfgFigureTE = Replace(cfgFigureTE, "?, Chr(160))
        '        cfgFigureTE = AddDefaults(cfgFigureTE, cfgFigureTEAddDefaults)
        '        cfgAHeadline = Split(CStr(cfgHeadline), "|")
        '        cfgABookmark = Split(CStr(cfgBookmark), "|")
        '        cfgAFigureTE = Split(CStr(cfgFigureTE), "|")
        
        ' === Chapters:
        tmpVal = Replace(cfgHeadline, "?", Chr(160))
        tmpVal = AddDefaults(tmpVal, cfgHeadlineAddDefaults)
        Config("cfgCrRf_Ch_FormatA") = Split(CStr(tmpVal), "|")
        
        ' === Bookmarks:
        tmpVal = Replace(cfgBookmark, "?", Chr(160))
        tmpVal = AddDefaults(tmpVal, cfgBookmarkAddDefaults)
        Config("cfgCrRf_BM_FormatA") = Split(CStr(tmpVal), "|")
        
        ' === Figures, Tables, Equations, ...:
        tmpVal = Replace(cfgFigureTE, "?", Chr(160))
        tmpVal = AddDefaults(tmpVal, cfgFigureTEAddDefaults)
        Config("cfgCrRf_ST_FormatA") = Split(CStr(tmpVal), "|")
        Config("cfgCrRf_ST_KeyWd") = Split(subtitleTypes, "|")
        Config("cfgCrRf_ST_KeyRx") = subtitleRecog
        
    Else
        ' === There *is* Preference Management.
        ' Let him Do his initialisations:
        Call obj.doInit
        
        ' === Read configuration from registry into variables ====================================
        Dim arry() As Variant
        arry = obj.GetConfigValues()
        
        Dim i As Long
        Dim theNam As String
        Dim theVal As String
        Dim varNam As String
        Dim doSplit As Boolean
        Dim withBlanks As Boolean
        For i = 0 To UBound(arry, 2)
            If arry(1, i) = False Then
                MsgBox "Missing registry Setting <" & arry(0, i) & ">. Using default value.", vbOKOnly + vbExclamation, "Registry error"
                Stop ' Not yet implemented
            Else
                theNam = CStr(arry(0, i))
                If theNam Like "*KeyWd" Then
                    withBlanks = False
                Else
                    withBlanks = True
                End If
                theVal = Replace(strPrepare(CStr(arry(1, i)), withBlanks), Chr(13), "|")
                
                Select Case True
                    Case theNam Like "*AddDf"
                        tmpVal = AddDefaults(tmpVal, theVal)
                        varNam = "cfg" & rgex(theNam, "(.*_.*)_", "$1") & "_FormatA"
                        doSplit = True
                    Case theNam Like "*MainS"
                        ' store only temporarily - the real storing is done when the additional defaults follow
                        tmpVal = theVal
                        varNam = ""
                        doSplit = False
                    Case theNam Like "*_KeyWd"
                        tmpVal = theVal
                        varNam = "cfg" & theNam
                        doSplit = True
                    Case Else
                        tmpVal = theVal
                        varNam = "cfg" & theNam
                        doSplit = False
                End Select
                If varNam <> "" Then
                    'Debug.Print
                    'Debug.Print varNam
                    'Debug.Print tmpVal
                    If doSplit = False Then
                        Config(varNam) = tmpVal
                    Else
                        Config(varNam) = Split(CStr(tmpVal), "|")
                    End If
                End If
            End If
        Next
    End If
    
    ActiveWindow.View.ShowFieldCodes = False
    
    'Debug.Print cfgPHeadline
    ' Where To insert the XRef:
    ' ============================================================================================
    ' === 阶段一：非插入模式 —— 光标在引用域内则切换格式，否则记录插入点并进入插入模式 ===
    ' === Check If we are in Insertion-Mode Or Not ===============================================
    If Not (isActive) Then
        ' ========================================================================================
        ' ===== We are Not in Insertion-Mode!  ==> just remember the position To jump back later
        If ActiveDocument.Bookmarks.Exists("tempforInsert") Then
            ActiveDocument.Bookmarks.item("tempforInsert").Delete
        End If
        
        ' Special Function: If the cursor is inside a wdFieldRef-field, Then
        ' - toggle the display among the configured options
        ' - remember the New status For future inserts.
        ' 光标位于已插入的 REF/PAGEREF 域内：按引用类别循环切换下一个显示格式并重写该域
        Index = CursorInField(Selection.Range) ' would fail, If .View.ShowFieldCodes = True
        If Index <> 0 Then
            ' ====================================================================================
            ' ===== Toggle display:
            Dim myOption As String
            Dim myRefType As Integer
            Dim fText0 As String '
            Dim fText2 As String ' Refnumber
            Dim Element As Variant
            Dim needle As String
            Dim optionstring As String
            Dim idx As Integer
            
            ' == Read And clean the code from the field:
            fText0 = ActiveDocument.Fields(Index).Code ' Original
            fText2 = fText0
            fText2 = Replace(fText2, "PAGE", "")        ' change from PAGEREF To REF
            fText2 = regEx(fText2, "REF\s+(\S+)")       ' Get the reference-name
            needle = Replace(Config("cfgCrRf_ST_KeyRx"), "?", Join(Config("cfgCrRf_ST_KeyWd"), "|"))
            
            Select Case True
                    ' == It is a subtitle:
                Case Left(fText2, 4) = "_Ref" And isSubtitle(fText2, needle)
                    myRefType = wdRefTypeNumberedItem
                    'Debug.Print "Subtitle:", cfgPFigureTE, myOption
                    idx = MultifieldDelete(Config("cfgCrRf_ST_FormatA"), cfgPFigureTE, fText0, Index, needle, True)
                    If idx = -1 Then Exit Function
                    
                    cfgPFigureTE = (idx + 1) Mod (UBound(Config("cfgCrRf_ST_FormatA")) + 1)
                    myOption = Config("cfgCrRf_ST_FormatA")(cfgPFigureTE)
                    Application.StatusBar = "New Cross reference format For Subtitles: <" & myOption & ">."
                    
                    paramRefText = ActiveDocument.Bookmarks(fText2).Range.Paragraphs(1).Range.text
                    ' Call MultifieldDelete(Config("cfgCrRf_ST_FormatA"), cfgPFigureTE, fText0, Index, needle, True)
                    paramRefType = RegExReplace(paramRefText, needle, "$2")
                    found = getXRefIndex(paramRefType, CleanHidden(ActiveDocument.Bookmarks(fText2).Range.Paragraphs(1).Range), Index)
                    Call InsertCrossRefs(1, myOption, paramRefType, Index, , True)
                    
                    ' == It is a headline:
                Case Left(fText2, 4) = "_Ref"
                    myRefType = wdRefTypeHeading
                    'Debug.Print "Headline:", cfgPHeadline, myOption
                    idx = MultifieldDelete(Config("cfgCrRf_Ch_FormatA"), cfgPHeadline, fText0, Index)
                    If idx = -1 Then Exit Function
                    
                    cfgPHeadline = (idx + 1) Mod (UBound(Config("cfgCrRf_Ch_FormatA")) + 1)
                    myOption = Config("cfgCrRf_Ch_FormatA")(cfgPHeadline)
                    Application.StatusBar = "New Cross reference format For Headlines: <" & myOption & ">."
                    Call InsertCrossRefs(2, myOption, myRefType, Index, fText2, True)
                    
                    ' == It is a bookmark:
                Case Else
                    myRefType = wdRefTypeBookmark
                    'Debug.Print "Bookmark:", cfgBookmark, myOption
                    idx = MultifieldDelete(Config("cfgCrRf_BM_FormatA"), cfgPBookmark, fText0, Index)
                    If idx = -1 Then Exit Function
                    
                    cfgPBookmark = (idx + 1) Mod (UBound(Config("cfgCrRf_BM_FormatA")) + 1)
                    myOption = Config("cfgCrRf_BM_FormatA")(cfgPBookmark)
                    Application.StatusBar = "New Cross reference format For Bookmarks: <" & myOption & ">."
                    
                    'debug.print rgex(Trim(fText0), "(REF|PAGEREF)\s+(\S+)", "$2")
                    Call InsertCrossRefs(2, myOption, myRefType, fText2, fText2, True)
            End Select
            Exit Function ' Finished changing the display of the reference.
            
        Else
            ' ====================================================================================
            ' ===== Insert temporary Bookmark:
            ' Remember the current position within the document by putting a bookmark there:
            ' 在光标处放置临时书签并进入插入模式，等待用户移到引用目标后再次触发
            ActiveDocument.Bookmarks.Add name:="tempforInsert", Range:=Selection.Range
            isActive = True ' remember that we are in Insertion-Mode
            '            Call RibbonControl.setAButtonState("BtnTCrossRef", True)
        End If
        
        ' Stelle, wo die zu referenzierende Stelle ist
    Else
        ' ================================
        ' ===== We ARE in Insertion-Mode! ==> jump back To bookmark And insert the XRef
        '        Call RibbonControl.setAButtonState("BtnTCrossRef", True)    ' Though the user has toggled the button, we still want it To be pressed
        
        ' ===== Find out the type of the element To cross-reference To.
        '       It could be a Headline, Figure, Bookmark, ...
        paramRefType = ""
        ' === 阶段二：插入模式 —— 解析目标元素类型并插入交叉引用 ===
        ' 按所在段落的列表类型区分：自动编号项 / 多级列表（标题）/ 无编号段（SEQ 题注或书签）
        Select Case Selection.Paragraphs(1).Range.ListFormat.ListType
            ' 目标为自动编号列表项：以"编号 + 段落文本"作为交叉引用项目
            Case wdListSimpleNumbering ' bullet lists, numbered Elements
                paramRefType = wdRefTypeNumberedItem
                paramRefKind = wdNumberRelativeContext
                paramRefText = Selection.Paragraphs(1).Range.ListFormat.ListString & _
                " " & Trim(Selection.Paragraphs(1).Range.text)
                paramRefText = Replace(paramRefText, Chr(13), "")
                found = getXRefIndex(paramRefType, paramRefText, Index)
                
            ' 目标为多级列表段落（通常是标题）：以 ListString 获取多级编号作为引用项目
            Case wdListOutlineNumbering ' Headlines
                paramRefType = wdRefTypeHeading
                ' The following two lines of code fix a strange behaviour of Word (Bug?),
                '    see http://www.office-forums.com/threads/word-2007-insertcrossreference-wrong-number.1882212/#post-5869968
                paramRefType = wdRefTypeNumberedItem
                paramRefReal = "Headline"
                paramRefKind = wdNumberRelativeContext
                ' paramRefText = Selection.Paragraphs(1).Range.ListFormat.ListString
                ' Sometimes (probably in documents where things have been deleted With track changes), the command
                '    Selection.Paragraphs(1).Range.ListFormat.ListString
                ' doesn't work correctly. Therefore, we Get the numbering differently:
                Dim oDoc As Document
                Dim oRange As Range
                Set oDoc = ActiveDocument
                Set oRange = oDoc.Range(Start:=Selection.Range.Start, End:=Selection.Range.End)
                'Debug.Print oRange.ListFormat.ListString
                paramRefText = oRange.ListFormat.ListString
                found = getXRefIndex(paramRefType, paramRefText, Index)
                
            ' 目标为无编号段落：优先识别 SEQ 题注域（图/表/公式等），其次识别所在书签
            Case wdListNoNumbering ' SEQ-numbered items, Bookmarks And Figure/Table/Equation/...
                'paramRefText = Trim(Selection.Paragraphs(1).Range.text)
                Set paramRefRnge = Selection.Paragraphs(1).Range
                paramRefText = Trim(paramRefRnge.text)
                With Selection.Paragraphs(1)
                    ' There could be different fields. We look For the first of type <wdFieldSequence>:
                    For i = 1 To .Range.Fields.Count
                        If .Range.Fields(i).Type = wdFieldSequence Then
                            Exit For
                        End If
                    Next
                    If i > .Range.Fields.Count Then
                        paramRefType = ""
                        found = False
                        GoTo trybookmark
                    End If
                    Codetext = UnCAPS(.Range.Fields(i).Code)
                    If ((Left(Codetext, 8) = " SEQ Ref") And _
                            (.Range.Bookmarks.Count = 1)) Then
                        ' == a) SEQ-numbered item, a bibliographic reference ?la <[32] Jackson, 1939, page 37>:
                        paramRefType = wdRefTypeBookmark
                        paramRefKind = wdContentText
                        paramRefReal = "Bookmark"
                        paramRefText = .Range.Bookmarks(1).name
                        found = getXRefIndex(paramRefType, paramRefText, Index)
                    Else
                        ' Bookmark Or Figure/Table/Equation/...
                        ' Get the Lettering:
                        paramRefRnge.End = paramRefRnge.Fields(i).result.End
                        SEQLettering = Trim(paramRefRnge.text)
                        ' *) Hyphen in something like "Figure 1-2" is strangely chr(30), thus this correction:
                        SEQLettering = Replace(SEQLettering, Chr(30), "-")
                        'SEQLettering = Replace(SEQLettering, Chr(160), "")
                        ' Get the category:
                        Set paramRefRnge = Selection.Paragraphs(1).Range
                        ' Extract the Category, e.g. in " SEQ Fig. \* ARABIC" that is "Fig.":
                        'SEQCategory = Trim(paramRefRnge.Fields(i).Code.Words(3))
                        SEQCategory = regEx(paramRefRnge.Fields(i).Code, "\S+\s+(\S+)")
                        
                        ' Try To insert it As a Figure/Table/...
                        ' == b) Figure/Table/...
                        paramRefReal = "FigureTE"
                        paramRefType = SEQCategory
                        paramRefKind = wdOnlyLabelAndNumber
                        found = getXRefIndex(paramRefType, SEQLettering, Index)
                        
trybookmark:
                        If found = False Then
                            ' OK, it was Not a Figure/Table/Equation/...
                            ' Let's check If we are in a bookmark:
                            
                            ' Bookmarks can overlap. Therefore we need an iteration.
                            ' For user experience, it is best If we Select the innermost bookmark (= the shortest):
                            Dim bname As String
                            Dim bmlen As Variant
                            Dim bmlen2 As Long
                            bmlen = ""
                            For Each Element In Selection.Bookmarks
                                bmlen2 = Len(Element.Range.text)
                                If bmlen2 < bmlen Or bmlen = "" Then
                                    bname = Element.name
                                    bmlen = Len(Element.Range.text)
                                End If
                            Next
                            If bmlen <> "" Then
                                ' == c) bookmark
                                paramRefReal = "Bookmark"
                                paramRefType = wdRefTypeBookmark
                                paramRefText = bname
                                found = getXRefIndex(paramRefType, paramRefText, Index)
                            End If
                        End If
                    End If
                End With
            Case Else ' Everything Else
                ' nothing To Do
        End Select ' Now we know what element it is
        
        ' ===== Check, If we can cross-reference To this element:
cannot:
        ' 无法识别为可引用元素：提示用户；用户取消时回到临时书签、清理状态并退出
        If paramRefType = "" Then
            ' Sorry, we cannot...
            prompt = "无法在此处插入交叉引用。" & vbNewLine & "请尝试在其他位置插入交叉引用，或者取消。"
            Response = MsgBox(prompt, 1)
            If Response = vbCancel Then
                Selection.GoTo what:=wdGoToBookmark, name:="tempforInsert"
                If ActiveDocument.Bookmarks.Exists("tempforInsert") Then
                    ActiveDocument.Bookmarks.item("tempforInsert").Delete
                End If
                isActive = False
                '                Call RibbonControl.setAButtonState("BtnTCrossRef", False)
            End If
            GoTo CleanExit
        End If
        
        
        ' ===== Insert the cross-reference:
        retry = False
retryfinding:
        ' 首次定位失败：临时关闭修订跟踪，从头遍历刷新 SEQ 域后恢复修订设置并重试一次
        If (found = False) And (retry = False) Then
            ' Refresh, ohne dass es als 膎derung getracked wird:
            storeTracking = ActiveDocument.TrackRevisions
            ActiveDocument.TrackRevisions = False
            Selection.HomeKey Unit:=wdStory
            
            Do ' alle SEQ-Felder abklappern
                lastpos = Selection.End
                Selection.GoTo what:=wdGoToField, name:="SEQ"
                'On Error Resume Next
                Debug.Print "Err.Number = " & Err.Number
                allowed = False
                If paramRefType = wdRefTypeNumberedItem Then
                    allowed = True
                Else
                    If IsInArray(paramRefType, Config("cfgCrRf_ST_KeyWd")) Then
                        allowed = True
                        searchstring = " SEQ " & linktype
                        If Left(Selection.NextField.Code.text, Len(searchstring)) = searchstring Then
                            Selection.Fields.Update
                        End If
                    End If
                End If
                If allowed = False Then
                    novbCrLf = regEx(paramRefText, "([^\n\r]+)")
                    prompt = "无法插入这个交叉引用。" & vbCrLf & _
                        vbCrLf & _
                        "尝试插入指向" & vbCrLf & _
                        "   <" & novbCrLf & ">" & vbCrLf & _
                        "的引用无效，请检查无效的引用信息。" & vbCrLf & _
                        vbCrLf & _
                        "诊断数据:" & vbCrLf & _
                        "   paramRefType = <" & paramRefType & ">" & vbCrLf & _
                        "   paramRefKind = <" & paramRefKind & ">" & vbCrLf & _
                        "   paramRefText = <" & novbCrLf & ">"
                    MsgBox prompt, vbOKOnly, "错误 - 无法插入交叉引用"
                    GoTo CleanExit
                End If
                
            Loop While (lastpos <> Selection.End)
            retry = True
            ActiveDocument.TrackRevisions = storeTracking
            GoTo retryfinding
        End If
        
        ' 跳回临时书签处，按目标类别当前选中的格式选项插入交叉引用域
        ' Jetzt das eigentliche Einf黦en des Querverweises an der urspr黱glichen Stelle:
        Selection.GoTo what:=wdGoToBookmark, name:="tempforInsert"
        If found = True Then
            ' Read the correct array the currently selected options:
            Select Case paramRefReal
                Case "Headline"
                    optionstring = Config("cfgCrRf_Ch_FormatA")(cfgPHeadline)
                    ' paramRefType = Not 1, but 0
                Case "Bookmark"
                    optionstring = Config("cfgCrRf_BM_FormatA")(cfgPBookmark)
                    ' paramRefType = 2
                Case Else
                    optionstring = Config("cfgCrRf_ST_FormatA")(cfgPFigureTE)
                    ' paramRefType = 0
            End Select
            
            Call InsertCrossRefs(1, optionstring, paramRefType, Index)
        Else
            If paramRefText = False Then
                paramRefText = paramRefRnge.text
            End If
            prompt = ""
            prompt = vbCrLf & prompt & "paramRefType = <" & paramRefType & ">" & _
                vbCrLf & prompt & "paramRefKind = <" & paramRefKind & ">" & _
                vbCrLf & prompt & "paramRefText = <" & paramRefText & ">"
            MsgBox prompt, vbOKOnly, "Error - Reference Not found:"
            Stop
        End If
        
        isActive = False
        '        Call RibbonControl.setAButtonState("BtnTCrossRef", False)
        
       On Error Resume Next
        If ActiveDocument.Bookmarks.Exists("tempforInsert") Then
            ActiveDocument.Bookmarks.item("tempforInsert").Delete
        End If
       On Error GoTo 0
    End If 'If Not (isActive) Then
' 结束：输出当前插入模式状态，结束自定义撤销记录
CleanExit:
    isActiveState = CBool(isActive)
    
    ur.EndCustomRecord
    Exit Function
    
ERROR_HANDLER:
    ShowErrorMsg Err, "插入交叉引用时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Function

'Sub trial()
'    Dim thing As Variant
'    Dim i As Integer
'    Dim StryRng  As Object
'
'    Debug.Print ActiveDocument.StoryRanges.count
'
'    Debug.Print UBound(ActiveDocument.GetCrossReferenceItems("Figure"))
'    thing = ActiveDocument.GetCrossReferenceItems("Figure")(1)
'
'
'    Dim pRange As Range ' The story range, To Loop through each story in the document
'    Dim sShape As Shape ' For the text boxes, which Word considers shapes
'    Dim strText As String
'
'    For Each pRange In ActiveDocument.StoryRanges    'Loop through all of the stories
'        Debug.Print pRange.StoryType, pRange.storyLength
'        Debug.Print UBound(pRange.GetCrossReferenceItems("Figure"))
'    Next
'
'
'For i = 1 To 12
'    If StryRng Is Nothing Then 'First Section object's Header range
'        Set StryRng = ActiveDocument.StoryRanges.item(1)
'    Else
'        Set StryRng = StryRng.NextStoryRange 'ie. Next Section's Header
'    End If
'    With StryRng
'        Debug.Print i, .StoryType, .storyLength
'    End With
'Next
'    'Debug.Print i, ActiveDocument.StoryRanges.item(i).StoryType, ActiveDocument.StoryRanges(i).storyLength
'
'
'    'Debug.Print UBound(ActiveDocument.StoryRanges.item(wdMainTextStory).GetCrossReferenceItems("Figure"))
'    thing = ActiveDocument.GetCrossReferenceItems("Figure")(1)
'    'thing = ActiveDocument.GetCrossReferenceItems("Figure").
'    Debug.Print ActiveDocument.StoryRanges.Application.ActiveDocument.name
'
'
'    'debug.Print ActiveDocument.StoryRanges.
'    Debug.Print ActiveDocument.StoryRanges.item(wdTextFrameStory).text
'    'Debug.Print UBound(ActiveDocument.StoryRanges.item(wdTextFrameStory).GetCrossReferenceItems(3))
'
'End Sub

' ============================================================================================
'
' === Worker routines
'
' ============================================================================================
' 取指定范围首个段落的可见文本（检索时包含隐藏文字、排除域代码，再关闭隐藏开关提取）；
' 交叉引用按文本匹配（checkbyText）时用它读取书签段落的题注文本
Private Function CleanHidden(RangeIn As Range) As String
    Dim Range2 As Range
    Dim Range4 As Range
    Dim thetext As String
    
    'Set Range1 = Selection.Range
    
    ' 1.) Remove all but 1st paragraph
    'Debug.Print RangeIn.Paragraphs.Count
    Set Range2 = RangeIn.Duplicate   ' clone, Not a ptr !
    With Range2.TextRetrievalMode
        .IncludeHiddenText = True ' include it, even If currently hidden
        .IncludeFieldCodes = False
    End With
    '    If Range2.Paragraphs.Count > 1 Then
    '        Debug.Print "More than 1 paragraph!"
    '    End If
    Set Range4 = Range2.Paragraphs(1).Range
    
    ' 2.) Remove hidden text
    Range4.TextRetrievalMode.IncludeHiddenText = False
    
    ' *) Remove that strange hidden character at the end
    thetext = Range4.text
    '    thetext = Left(thetext, Len(thetext) - 1)
    
    CleanHidden = thetext
End Function

' 为配置串中的 REF / PAGEREF 域代码片段追加默认开关 tobeAdded，
' 正则排除字面量（单引号后）与配置分隔符 | 之后的部分
Private Function AddDefaults(ByRef thestring, tobeAdded As String) As String
    'AddDefaults = RegExReplace(theString, "(R(EF)?|P(AGEREF)?)", "$1" & " " & tobeAdded)
    ' https://regex101.com/r/QT00K9/1
    AddDefaults = RegExReplace(thestring, "(R(EF)?[^|']*|P(AGEREF)?[^|']*)", "$1" & " " & tobeAdded)
    
    '    theString = theString & "|"
    '    tobeAdded = " " & tobeAdded
    '    AddDefaults = Replace(theString, "|", tobeAdded & "|")
    '    AddDefaults = Left(AddDefaults, Len(AddDefaults) - 1)
End Function

'------------------------------------------------------------------------------
' 过程：InsertCrossRefs（按配置插入/改写交叉引用，支持"文本 + 域代码"多段）
' 参数：mode=0 改写已有域（首个域改代码，后续附加段改用 Fields.Add 插入）；
'       mode=1 用 Selection.InsertCrossReference 新建；mode=2 用 Fields.Add 新建；
'       optionstring 为一条配置（可含字面文本段与域代码段）；
'       paramRefType / Index 为引用类型与条目（书签时 Index 即书签名）；
'       refcode 为已有引用名（如 _Ref6537428）；moveCursor=True 且末段为文本时
'       把光标移回最后一个域之后，方便用户继续切换显示格式。
' 要点：逐段用 GetPart 取出，文本段直接插入选区，域代码段交给 Insert1CrossRef。
'------------------------------------------------------------------------------
Private Function InsertCrossRefs(mode As Integer, _
        optionstring As String, _
        ByVal paramRefType As Variant, _
        Index As Variant, _
        Optional ByVal refcode As String = "", _
    Optional moveCursor As Boolean = False)
    ' Parameters:
    '   <mode>=0    update by manipulating switches
    '         =1    insert via .InsertCrossReference
    '         =2    insert via .Fields.Add
    '   <optionstring>: current option (possibly With multiple parts And multiple switches)
    '   <paramRefType>: the Type of cross reference:
    '                       2 For bookmarks
    '                       0 For everything Else
    '   <index>       : the index of source in Word's internal table Or
    '                   the name of the bookmark
    '   <refcode>     : the reference's name, e.g. _REF6537428
    
    Dim i As Integer '
    Dim thepart As Variant
    Dim isCode As Boolean
    Dim thePartOld As Variant
    Dim isCodeOld As Boolean
    Dim refcode2 As String
    
    thePartOld = ""
    i = 0
    If Len(optionstring) = 0 Then
        MsgBox "InsertCrossRefs detected a non-valid option: <" & optionstring & ">."
        Exit Function
    End If
    Do
        thePartOld = thepart
        isCodeOld = isCode
        i = i + 1
        ' Get the Next part (there could be multiple...)
        thepart = GetPart(optionstring, i, isCode)
        If thepart = Error Then
            ' We have reached the last part!
            
            ' One thing before we return:
            ' If we got the parameter <moveCursor>
            ' (which will be the Case If we have done a replacement, rather than a New
            ' insert) Then we want the cursor positioned behind the last field, even If
            ' the last part was a text - like this the user can continue To toggle.
            ' Hence we have To move the cursor a bit back:
            If (moveCursor = True) And (Len(thePartOld) > 0) And (isCodeOld = False) Then
                Selection.MoveLeft wdCharacter, Len(thePartOld)
            End If
            Exit Do
        End If
        
        ' If it's a text, insert it
        If isCode = False Then
            Application.Selection.InsertAfter thepart
            Application.Selection.Move wdCharacter, 1
        Else
            ' It is a code sequence:
            ' When we modify With method = <0>, we have received a fieldcode <refcode>.
            ' We use this code To Do the modification.
            ' If there are any additional insertions, these must be done With the .Fields.Add-method.
            ' Therefore, we have To prepare a proper fieldcode For that method.
            Call ReplaceAbbrev(thepart)
            If mode = 2 Then
                ' The complete code must be provided in refcode2. The other params are unused.
                refcode2 = " " & regEx(thepart, "(PAGEREF|REF|P|R)")
                refcode2 = refcode2 & " " & refcode
                refcode2 = refcode2 & " " & rgex(CStr(thepart), "(PAGEREF|REF|P|R)(.*)", "$2")
            Else
                ' we must provide:
                ' 1) paramRefType
                '   nothing To Do
                
                ' 2) index
                '   nothing To Do
                
                ' 3) thePart3: Fieldcode w/o RefNr w/ switches
                '   nothing To Do
                
                ' 4)
                refcode2 = "Not used"
                
            End If
            
            If Insert1CrossRef(mode, paramRefType, Index, thepart, refcode2) = False Then
                Exit Do
            End If
            
            If mode = 0 Then
                ' We have modified the first field.
                ' Any additional fields shall be inserted With the .Fields.Add-method.
                mode = 2
            End If
        End If
        
    Loop While True
End Function

'------------------------------------------------------------------------------
' 过程：Insert1CrossRef（插入或改写单个引用域片段，返回是否成功）
' 参数：mode=0 按 param3 的开关重写第 param2 个域的代码，并把选区归位到域后；
'       mode=1 用 Selection.InsertCrossReference 新建：\n/\w/\c/\r 换算为
'              wdReferenceKind（param0），\h 控制超链接、\p 控制"见上方/下方"，
'              \#0 插入后须置于域代码开关首位；
'       mode=2 用 Fields.Add 在光标处直接写入完整域代码 param4 并更新。
'------------------------------------------------------------------------------
Private Function Insert1CrossRef(mode As Integer, Optional param1 As Variant, _
        Optional param2 As Variant, _
        Optional param3 As Variant, _
        Optional param4 As Variant) As Boolean
    ' Parameter <mode>=0    update by manipulating switches     ==>
    '                 =1    insert via .InsertCrossReference
    '                       ==> param1: wdReferenceKind
    '                       ==> param2: wdReferenceItem / RefNr
    '                       ==> param3: Fieldcode w/o RefNr w/ switches
    '                       ==> param4: Not used
    '                 =2    insert via .Fields.Add
    '                       ==> param1: Not used
    '                       ==> param2: Not used
    '                       ==> param3: Not used
    '                       ==> param4: Fieldcode w/ RefNr w/ switches
    ' Returns: True : upon successful completion
    '          False: when an invalid paramter was detected
    Dim inclHyperlink As Boolean
    Dim inclPosition As Boolean
    Dim param0 As Variant
    Dim myCode As String
    Dim idx As Integer
    
    Select Case mode
        Case 0 ' update by manipulating switches
            With ActiveDocument.Fields(param2)
                If InStr(1, param3, "PAGEREF") Then
                    myCode = "PAGEREF "
                    param3 = Replace(param3, "PAGEREF", "")
                Else
                    myCode = "REF "
                End If
                myCode = myCode & param4 & " " & param3
                .Code.text = " " & myCode & " "
                
                ' If the cursor is now behind the field, it must be moved back:
                If Selection.End > .result.End Then
                    Selection.Move wdCharacter, -1
                End If
                Selection.Fields.Update
                ' Now, the cursor will be exactly behind the field. That's fine.
                
                ' If the cursor is now in front of the field, it must be moved forward:
                If Selection.Start < .result.Start Then
                    Selection.Start = .result.End
                End If
            End With
            
        Case 1 ' Insert New via .InsertCrossReference
            Dim mainSwitches() As String
            Dim mainFound As Boolean
            Dim Element As Variant
            Dim rmatch As Variant
            ' Check the main switches:
            mainSwitches = Split("PAGEREF|P|REF|R", "|")
            mainFound = False
            For Each Element In mainSwitches
                rmatch = regEx(param3, "(\b" & Trim(Element) & "\b)")
                If rmatch <> False Then
                    'If InStr(1, param3, element) Then
                    mainFound = True
                    param3 = Trim(Replace(param3, rmatch, ""))
                    If Left(Element, 1) = "R" Then
                        param3 = "REF " & param3
                        param0 = wdContentText
                        If Not (IsNumeric(param1)) Then param0 = wdOnlyCaptionText
                    Else
                        param3 = "PAGEREF " & param3
                        param0 = wdPageNumber
                    End If
                    Exit For
                End If
            Next
            If mainFound = False Then
                MsgBox "Insert1CrossRef: non-valid code encountered: <" & param3 & ">"
                Insert1CrossRef = False
                Exit Function
            End If
            
            ' ===== Check the modifier switches:
            If InStr(1, param3, "\n") Then
                param0 = wdNumberNoContext
                param3 = Replace(param3, "\n", "")
            ElseIf InStr(1, param3, "\w") Then
                param0 = wdNumberFullContext
                param3 = Replace(param3, "\w", "")
            ElseIf InStr(1, param3, "\c") Then
                param0 = wdEntireCaption
                param3 = Replace(param3, "\c", "")
                If Not (IsNumeric(param1)) Then param0 = wdEntireCaption
            ElseIf InStr(1, param3, "\r") Then
                param0 = wdNumberRelativeContext
                param3 = Replace(param3, "\r", "")
                If Not (IsNumeric(param1)) Then param0 = wdOnlyLabelAndNumber
            End If
            
            If InStr(1, param3, "\h") Then
                inclHyperlink = True
                param3 = Replace(param3, "\h", "")
            Else
                inclHyperlink = False
            End If
            If InStr(1, param3, "\p") Then
                inclPosition = True
                param3 = Replace(param3, "\p", "")
            Else
                inclPosition = False
            End If
            If InStr(1, param3, "\#0") Then
                param0 = wdOnlyLabelAndNumber
            End If
            
            ' ===== Insert the cross reference, Not all parameters might already be correct:
            '                                  RefType, RefKind, RefIndx, hyperlink,  position     sepNr , seperator
            Call Selection.InsertCrossReference(param1, param0, param2, inclHyperlink, inclPosition, False, "")
            
            param3 = Replace(param3, "PAGEREF", "")
            param3 = Replace(param3, "REF", "")
            
            ' Make sure, the cursor is still in the field
            Do
                idx = CursorInField(Selection.Range)
                If idx <> 0 Then Exit Do
                Selection.MoveLeft wdCharacter, 1
            Loop While True
            
            
            ' ===== Append any leftover switches:
            ' Unfortunately, the order DOES matter in some cases (\#0 must be the FIRST switch), thus:
            If InStr(1, param3, "\#0") Then
                param3 = Replace(param3, "\#0", "")
                'Debug.Print RegExReplace(ActiveDocument.Fields(idx).Code.text, "(Ref\d+)(\s?)", "$1 \#0 ")
                ActiveDocument.Fields(idx).Code.text = RegExReplace(ActiveDocument.Fields(idx).Code.text, "(Ref\d+)(\s?)", "$1 \#0 ")
                ActiveDocument.Fields(idx).Update
            End If
            ActiveDocument.Fields(idx).Code.text = ActiveDocument.Fields(idx).Code.text & " " & param3 & " "
            'Application.StatusBar = "Cross Reference inserted of type <" & param3 & ">."
            
        Case 2 ' Insert New via .Fields.Add
            Selection.Fields.Add Range:=Selection.Range, Type:=wdFieldEmpty, PreserveFormatting:=False
            Selection.TypeText text:=Trim(param4)
            Selection.Fields.Update
            
            ' Put Cursor behind the New field:
            Selection.Move wdCharacter, 1
            Selection.Fields.Update
            'Application.StatusBar = "Cross Reference inserted <" & param4 & ">."
            
        Case Else
            Stop
    End Select
    
    Insert1CrossRef = True
End Function

'------------------------------------------------------------------------------
' 过程：MultifieldDelete（向前匹配并删除一段"文本 + 域"组合，用于切换引用格式）
' 参数：optionArray 为配置选项数组，optionPtr 为当前选项指针（就地更新）；
'       Index 为域序号或书签名；checkbyText 非空时（FigureTE 类型）还比对域结果文本。
' 返回：匹配到的选项索引；未匹配返回 -1。
' 要点：从 optionPtr 起轮流尝试各选项，按段从后往前比对字面文本与域代码
'       （CodesComply），匹配后剪切整段范围，并以补空格规避 Word 自动吞并相邻单个空格。
'------------------------------------------------------------------------------
Private Function MultifieldDelete(optionArray As Variant, _
        ByRef optionPtr As Integer, _
        myCode As String, _
        ByRef Index, _
        Optional checkbyText As String = "", _
        Optional includeLast As Boolean = False) As Integer
    ' Returns: -1 On Error
    '          Else the index of the found format
    ' The Parameters:
    '   optionArray  (in): Array of the configured options
    '   optioPtrr    (IO): ptr To the current Option within the array
    '   myCode           : Not used
    '   index        (in): index of the field Or name of the bookmark
    '   checkbyText  (in): For the type FigureTE
    '   includeLast  (in): Not used
    
    Dim i As Integer ' Loop over options
    Dim j As Integer ' Loop over parts
    Dim theCode As String ' the field's code
    Dim myRange As Range            ' a moving range used To verify the content of each part
    Dim theOption As String ' the current option
    Dim thepart As String ' the current part
    Dim isCode As Boolean ' whether the part is field code Or text
    Dim matchfound As Boolean ' To keep track of the check results
    Dim idx As Integer ' index of the current field in Word's array
    Dim theEnd As Long ' To remember the end of the current multithing
    Dim lOptionPtr As Integer ' a local copy of the optionPtr, which we increment While searching
    Dim textOK As Boolean
    Dim fulltext As String
    Dim expctd As String
    Dim thetext As String
    
    MultifieldDelete = -1
    
    ' Create a dummy Range:
    Set myRange = ActiveDocument.Range
    
    ' Loop over the options:
    For i = 0 To UBound(optionArray)
        lOptionPtr = (optionPtr + i) Mod (UBound(optionArray) + 1)
        theOption = optionArray(lOptionPtr)
        'Debug.Print theOption
        If Len(theOption) = 0 Then
            MsgBox "MultifieldDelete has encountered an invalid option <" & theOption & ">."
            Exit Function
        End If
        
        ' Loop over the parts of one option:
        j = 0
        Do While True
            matchfound = True
            j = j - 1
            thepart = GetPart(theOption, j, isCode)
            If j = 0 Then
                ' There is no Next part, so Exit
                Exit Do
            End If
            If thepart = Error Then
                ' We have checked all parts
                Exit Do
            End If
            
            If j = -1 Then
                ' Make sure, the Cursor is immediately behind the field:
                ActiveDocument.Fields(Index).Update
                Set myRange = Selection.Range
                
                ' If it is a multipart thingy, include the last text in our Range:
                If isCode = False Then
                    myRange.MoveEnd wdCharacter, Len(thepart)
                    myRange.Start = myRange.End
                End If
                
                ' Remember the end of the multithing:
                theEnd = myRange.End
                
            End If
            
            If isCode = False Then
                myRange.MoveStart wdCharacter, -Len(thepart)
                If myRange.text = thepart Then
                    ' OK, matched
                Else
                    ' Mismatch
                    matchfound = False
                    Exit Do
                End If
                myRange.MoveEnd wdCharacter, -Len(thepart)
            Else
                ' It is a Code
                ' Check, If there is a field:
                Call ReplaceAbbrev(thepart)
                idx = CursorInField(myRange)
                If idx = 0 Then
                    matchfound = False
                    Exit Do
                End If
                
                If checkbyText <> "" Then
                    ' This is For the type FigureTE.
                    ' Here, the switches \r, \c are Not applicable,
                    ' rather the Ref points To different bookmarks.
                    fulltext = ActiveDocument.Bookmarks(regEx(myCode, "(_Ref\d+)")).Range.Paragraphs(1).Range.text
                    fulltext = CleanHidden(ActiveDocument.Bookmarks(regEx(myCode, "(_Ref\d+)")).Range.Paragraphs(1).Range)
                    textOK = False
                    If InStr(1, thepart, "PAGEREF") Then
                        textOK = True ' because there is no real check
                    ElseIf InStr(1, thepart, "\p") Then ' above/below
                        textOK = True ' because there is no real check
                    ElseIf InStr(1, thepart, "\r") Then
                        ' Category And number
                        thepart = Trim(Replace(thepart, "\r", ""))
                        expctd = RegExReplace(fulltext, checkbyText, "$3$4$5")
                    ElseIf InStr(1, thepart, "\c") Then
                        ' Full subtitle
                        thepart = Trim(Replace(thepart, "\c", ""))
                        expctd = fulltext
                    ElseIf InStr(1, thepart, "\#0") Then
                        'thePart = Trim(Replace(thePart, "\#0", ""))
                        expctd = regEx(fulltext, "\D(\d+)")
                        ' Number only
                    Else
                        ' Description only
                        expctd = RegExReplace(fulltext, checkbyText, "$7")
                    End If
                    If textOK = False Then
                        thetext = ActiveDocument.Fields(idx).result.text
                        expctd = Replace(expctd, Chr(13), "")
                        If StrComp(thetext, expctd, vbTextCompare) = 0 Then
                            textOK = True
                        End If
                    End If
                    'Else
                    theCode = ActiveDocument.Fields(idx).Code.text
                    theCode = Trim(RegExReplace(theCode, "(REF|PAGEREF)\s+(\S+)", "$1")) ' Remove the bookmark name
                    'End If
                Else
                    textOK = True ' because there is no check
                    theCode = ActiveDocument.Fields(idx).Code
                    theCode = Trim(RegExReplace(theCode, "(REF|PAGEREF)\s+(\S+)", "$1")) ' Remove the bookmark name
                End If
                
                ' Check, If the Field codes match
                ' (present code from options (thePart) vs what's in the document (theCode):
                If CodesComply(theCode, thepart) = False Or textOK = False Then
                    matchfound = False
                    Exit Do
                End If
                myRange.MoveStart wdCharacter, -Len(ActiveDocument.Fields(idx).result.text)
                myRange.MoveEnd wdCharacter, -Len(ActiveDocument.Fields(idx).result.text)
            End If
            
        Loop ' over the parts
        If matchfound Then
            MultifieldDelete = lOptionPtr
            optionPtr = lOptionPtr
            Exit For ' no need To check the other options
        End If
    Next ' over the options
    
    If matchfound = False Then
        ' Not successful in finding the pattern
        Exit Function
    End If
    
    If Abs(j) > 1 Then
        ' It was a multifield
    Else
        ' It was a single field
    End If
    
    ' Delete the whole thing:
    ' Word may try To be smart by removing a lonely blank before Or after the cut-out part.
    ' As we Do Not want that, it gets a bit complicated:
    Dim theStart As Long
    Dim LenStory As Long
    Dim LenCut As Long
    myRange.End = theEnd
    theStart = myRange.Start
    LenStory = ActiveDocument.StoryRanges(wdMainTextStory).StoryLength
    LenCut = theEnd - theStart
    myRange.Cut
    ' Because Word may try To be smart by removing a lonely blank:
    If Selection.Start < theStart Then
        Selection.InsertBefore (" ")
        Selection.Move wdCharacter, 1
    End If
    If ActiveDocument.StoryRanges(wdMainTextStory).StoryLength < LenStory - LenCut Then
        Selection.InsertAfter (" ")
        Selection.Move wdCharacter, -1
    End If
End Function

' 规范化交叉引用配置串（来源可能含注释与多行）：
'   a) 去双引号注释；b) 去换行；c) 非字面量中的 | 转为换行（每条配置一行）；
'   d) 问号转受保护空格 Chr(160)（反斜线转义的问号还原为普通问号）；
'   e) 反斜线转义的单引号还原为普通单引号；
'   f) withBlanks=True 时保证每行首尾各一个空格，否则把换行压缩为 | 分隔的单行串
Private Function strPrepare(string1 As String, Optional withBlanks As Boolean = True) As String
    ' Prepare a configuration string from registry/textbox For use in <InsertCrossReference>.
    ' Therefore, we have To Do the following:
    '   a) strip away comments
    '   b) remove line breaks
    '   c) break into individual configs
    '   d) Treat the special character <? vs <\?
    '   e) Treat escaped <apo>s
    '   f) Trim To have one blank at beginning And end of each line
    
    '   a) strip away comments
    string1 = strRemoveComments(string1)
    
    '   b) remove line breaks
    string1 = Replace(string1, vbNewLine, "")
    
    '   c) break into individual configs, one per line
    '       We can be sure, that there are no more vbNewLines.
    '       Thus we replace the <|> (If they are Not literals) by <vbNewLine>
    string1 = strReplaceNonLits(string1, "|", vbNewLine)
    
    '   d) Treat the special character <? / <\?
    '       Treat <? (representing protected blank Chr(160)) And <\? (representing literal <?):
    string1 = Replace(string1, "?", Chr(160))           ' replace <? by protected blank
    string1 = Replace(string1, "\" & Chr(160), "?")     ' If the <? was escaped (<\?), restore it back To the pound <?
    
    '   e) Treat escaped <apo>s
    string1 = Replace(string1, "\" & "'", "'")
    
    '   f) Trim To have one blank at beginning And end of each line
    If withBlanks = True Then
        string1 = RegExReplace(string1, "\n *", " ")                ' Replace multiple blanks after linebreak by exactly one
        string1 = RegExReplace(string1, "(\S)([\r\n])", "$1 $2")    ' If a line ends Not on a blank, add one
        string1 = RegExReplace(string1, "(\S) {2,}([\r])", "$1 $2") ' Reduce multiple blanks at end of line To one
        string1 = " " & Trim(string1) & " "
    Else
        string1 = Trim(string1) ' Remove possible blanks at beginning & end
        string1 = RegExReplace(string1, "[\r\n]+ *", "|")           ' Replace linebreak And single Or multiple blanks after it by the divider "|"
        'string1 =
    End If
    
    strPrepare = string1
End Function

' 判断域代码开关集合是否与期望一致（按空白分词逐词比对，顺序无关）：
' 先把期望串中的缩写 P/R 展开为 PAGEREF/REF，再从待检代码中逐个移除期望词，
' 最终无剩余词即一致
Private Function CodesComply(ByVal CodeToBCheck As String, ByVal CodeExpected As String) As Boolean
    Dim Element As Variant
    
    CodeToBCheck = Trim(CodeToBCheck)
    CodeExpected = Trim(CodeExpected)
    Call ReplaceAbbrev(CodeExpected)
    
    ' Code complies, If there are exactly the same elements. Order is arbitrary.
    ' Extract the individual words With a regex:
    Dim extract As Object
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    re.Global = True
    re.Pattern = "\S+"                  ' Word by Word
    Set extract = re.Execute(CodeExpected)
    
    For Each Element In extract
        If InStr(1, CodeToBCheck, Element) > 0 Then
            CodeToBCheck = Trim(Replace(CodeToBCheck, Element, ""))
        Else
            CodesComply = False
            Exit Function
        End If
    Next
    
    ' If there is nothing leftover now in theCode except "REF", we have a match:
    If Len(CodeToBCheck) > 0 Then
        CodesComply = False
        Exit Function
    Else
        CodesComply = True
    End If
End Function

' 求题注条目在 Word 交叉引用列表中的序号 Index（供 InsertCrossReference 使用）：
' 书签类型直接把文本当书签名；其他类型（图/表/公式等题注）遍历
' GetCrossReferenceItems(RefType) 按前缀比较题注文本定位序号。
' 说明：文本框（另一 story）内题注的定位方案尝试过，但 InsertCrossReference
'       会报索引越界，故相关代码保留为注释；返回 True 找到 / False 未找到（Index=-1）
Private Function getXRefIndex(RefType, text, Index As Variant) As Boolean
    
    Dim thisitem As String
    Dim i As Integer
    
    text = Trim(text)
    If Right(text, 1) = Chr(13) Then
        text = Left(text, Len(text) - 1)
    End If
    
    getXRefIndex = False
    If RefType = wdRefTypeBookmark Then
        ' The "index" is the bookmark name:
        Index = text
        getXRefIndex = True
    Else
        ' In all other cases, we need To find the index
        ' by searching through Word's CrossReferenceItems(RefType):
        Index = -1
        For i = 1 To UBound(ActiveDocument.GetCrossReferenceItems(RefType))
            thisitem = Trim(Left(Trim(ActiveDocument.GetCrossReferenceItems(RefType)(i)), Len(text)))
            text = Replace(text, Chr(160), " ")
            If StrComp(thisitem, text, vbTextCompare) = 0 Then
                getXRefIndex = True
                Index = i
                Exit For
            End If
        Next
        
        ' Regarding the issue that crossrefs are only found in the document body,
        ' but Not If they are within Textboxes:
        '
        ' Microsoft says (https://learn.microsoft.com/en-gb/office/vba/api/word.selection.insertcrossreference)
        ' that <Selection.InsertCrossReference()> can be used With <ReferenceItem> where
        ' "this argument specifies the item number Or name in the Reference type box in the Cross-reference dialog box".
        ' We have found out, that the dialog box
        ' - first lists the cross references in the document body (wdMainTextStory ?)
        ' - Then  lists the cross references in the text boxes (wdTextFrameStory).
        ' This is True independent of the order of the elements in the document, so:
        ' first all Xrefs in the document, Then all Xrefs in the TextFrames.
        '
        ' Idea therefore: If the XRef was Not found in the document body, Then search in the TextFrames.
        ' This is what the below code does. It finds the XRef And returns the index,
        ' i.e. the ordinal of the XRef within the TextFrame XRefs.
        ' Then If we add this ordinal To the number of XRefs in the document body,
        ' we exactly Get the "item number [..] in the Cross-reference dialog box", i.e. the Index. Sounds good so far.
        ' However, when pass this Index To <Selection.InsertCrossReference()> To actually insert the XRef,
        ' Then this Function crashes, apparently believing that the given index is out-of-bounds.
        ' So there is currently no solution. :-(
        '        If Index = -1 Then
        '            ' Not yet found, Then it is probably in another story:
        '            Index = UBound(ActiveDocument.GetCrossReferenceItems(RefType))
        '            Dim ctr As Integer
        '            Dim pRange As Object
        '            i = 0
        '            For Each pRange In ActiveDocument.StoryRanges    'Loop through all of the stories (https://www.msofficeforums.com/word-vba/38383-Loop-through-all-shapes-all-stories-Not.html#post125397)
        '                Debug.Print pRange.StoryType, pRange.storyLength, Left(pRange.text, 80)
        '                If pRange.StoryType = wdTextFrameStory Then
        '                    i = i + 1
        '                    thisitem = Trim(Left(Trim(pRange.text), Len(text)))
        '                    text = Replace(text, Chr(160), " ")
        '                    If StrComp(thisitem, text, vbTextCompare) = 0 Then
        '                        getXRefIndex = True
        '                        Index = Index + i
        '                        Exit For
        '                    End If
        '                End If
        '            Next
        '        End If
        
    End If
End Function

' 判断书签所在段落首段文本是否匹配指定题注正则（用于识别题注类别/编号），
' 书签不存在或文本不匹配返回 False
Private Function isSubtitle(bookmark As String, regexneedle As String) As Boolean
    Dim thetext As String
    
    isSubtitle = False
    
    If ActiveDocument.Bookmarks.Exists(bookmark) = False Then
        Exit Function
    End If
    
    thetext = ActiveDocument.Bookmarks(bookmark).Range.Paragraphs(1).Range.text
    thetext = Replace(thetext, Chr(160), " ")
    If regEx(thetext, regexneedle) <> False Then
        isSubtitle = True
    End If
End Function

' 将配置中的缩写 P → PAGEREF、R → REF（整词边界替换，ByRef 就地修改传入变量）；
' 找不到关键字时弹窗提示并返回 False
Private Function ReplaceAbbrev(thestring) As Boolean
    Dim rmatch As Variant
    Dim needle As String
    Dim repl As String
    
    ReplaceAbbrev = False
    
    needle = "(PAGEREF|P|REF|R)\b" '\b is For word boundary
    'needle = "(OKKLJLK|O|ZUI|Z)\b"
    rmatch = regEx(thestring, needle)
    If rmatch = False Then
        MsgBox "Expected keyword Not found in <" & thestring & ">."
        Exit Function
    End If
    
    If Left(rmatch, 1) = "P" Then
        repl = "PAGEREF"
    Else
        repl = "REF"
    End If
    thestring = RegExReplace(thestring, needle, repl)
    thestring = Trim(thestring)
    
    ReplaceAbbrev = True
End Function

' 调试辅助（项目内未被调用）：遍历所有 REF 域并打印其结果；
' GoTo skipsome 使后面演示用的"REF 转 PAGEREF"代码不会实际执行
Private Sub ChangeFields()
    Dim objDoc As Document
    Dim objFld As Field
    Dim sFldStr As String
    Dim i As Long, lFldStart As Long
    
    Set objDoc = ActiveDocument
    ' Loop through fields in the ActiveDocument
    For Each objFld In objDoc.Fields
        ' If the field is a cross-ref, Do something To it.
        If objFld.Type = wdFieldRef Then
            Debug.Print objFld.result.text
            GoTo skipsome
            'Make sure the code of the field is visible. You could also just toggle this manually before running the macro.
            objFld.ShowCodes = True
            'I hate using Selection here, but it's probably the most straightforward way To Do this. Select the field, find its start, And Then move the cursor over so that it sits right before the 'R' in REF.
            objFld.Select
            Selection.Collapse wdCollapseStart
            Selection.MoveStartUntil "R"
            'Type 'PAGE' To turn 'REF' into 'PAGEREF'. This turns a text reference into a page number reference.
            Selection.TypeText "PAGE"
            'Update the field so the change is reflected in the document.
            objFld.Update
            objFld.ShowCodes = True
skipsome:
        End If
    Next objFld
End Sub

' ============================================================================================
'
' === Helper routines
'
' ============================================================================================
' ============================================================================================
' === Navigation
' ============================================================================================
' 返回包含指定位置的 REF / PAGEREF 域的 Index（容差 1 字符：光标可紧贴域尾），
' 不在这类域内返回 0。因 Range.Fields 只返回被完全包含的域，故改为遍历全文档域比较起止位置
Private Function CursorInField(theRange As Range) As Long
    ' If the cursor is currently positioned in a Word field of type wdFieldRef,
    ' Then this Function returns the index of this field.
    ' Else it returns 0.
    
    Dim item As Variant
    
    CursorInField = 0
    'Debug.Print Selection.Start
    
    ' There is Selection.Fields Or Range.Fields, which looks promising To find
    ' the field over which the cursor stands.
    ' But the fields are only listed If the range Or selection overlaps them fully,
    ' Not on partly overlap.
    ' Therefore, we just iterate over all the fields And check their start- And end-position
    ' against the position of the cursor.
    For Each item In ActiveDocument.Fields
        'If Item.index < 50 Then Debug.Print Item.index, Item.Type, Item.Result.Start, Item.Result.End, Item.Result.Case
        If item.Type = wdFieldRef Or item.Type = wdFieldPageRef Then ' wdFieldRef:=3
            If item.result.Start <= theRange.Start And _
                item.result.End >= theRange.Start - 1 Then ' -1 allows that the cursor may stand immediately behind the field
                CursorInField = item.Index
                'Debug.Print "CursorInField: yes"
                Exit Function
            End If
        End If
    Next
End Function

' ============================================================================================
' === Use of arrays
' ============================================================================================
' 判断字符串是否在变体数组中（可选忽略大小写）；空数组安全返回 False
Private Function IsInArray(ByVal stringToBeFound As String, arr As Variant, Optional CaseInsensitive As Boolean = False) As Boolean
    Dim i
    Dim dummy As Integer
    
    ' First check, If the array is possibly empty:
    On Error Resume Next
    dummy = UBound(arr) ' this throws an error on empty arrays, source: https://stackoverflow.com/questions/26290781/check-If-array-is-empty-vba-excel/26290860
    If Err.Number <> 0 Then
        ' The Array is empty!
        IsInArray = False
        Exit Function
    End If
    On Error GoTo 0
    
    If CaseInsensitive = True Then
        For i = LBound(arr) To UBound(arr)
            If LCase(arr(i)) = LCase(stringToBeFound) Then
                IsInArray = True
                Exit Function
            End If
        Next i
    Else
        For i = LBound(arr) To UBound(arr)
            If arr(i) = stringToBeFound Then
                IsInArray = True
                Exit Function
            End If
        Next i
    End If
    IsInArray = False
End Function

' ============================================================================================
' === Regex
' ============================================================================================
' VBScript.RegExp 全局正则替换（可选多行模式），返回替换后的字符串
Private Function RegExReplace(Quelle As Variant, Expression As Variant, replacement As Variant, Optional multiline As Boolean = False) As String
    ' Beispiel f黵 einen Aufruf:
    ' (w黵de bei mehrfachen Backslashes hintereinander jeweils den ersten wegnehmen)
    ' result = RegExReplace(input, "\\(\\+)", "$1")
    
    'Dim re     As New RegExp
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    
    re.Global = True
    re.multiline = multiline
    re.Pattern = Expression
    RegExReplace = re.Replace(Quelle, replacement)
End Function

' 正则查找：返回第一个匹配的第 1 个捕获组文本；无匹配或无捕获组返回 False
Private Function regEx(Quelle As Variant, Expression As String) As Variant
    Dim extract As Object
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    
    re.Global = True
    re.Pattern = Expression
    Set extract = re.Execute(Quelle)
    On Error Resume Next
    regEx = extract.item(0).submatches.item(0)
    If Error <> "" Then
        regEx = False
    End If
End Function

' 通用正则提取（示例见下方英文注释）：
'   outputPattern 为输出模板（$0 整个匹配，$1..$n 对应捕获组，默认 "$0"）；
'   behaviour 为空时取第 1 个匹配，为数字 N 时取第 N 个匹配，
'   为 "*" 时返回 "{匹配数}|{结果1}|{结果2}|..." 拼接串；
'   无匹配或捕获组序号越界返回 False
Private Function rgex(strInput As String, matchPattern As String, _
    Optional ByVal outputPattern As String = "$0", Optional ByVal behaviour As String = "") As Variant
    ' How it works:
    ' It takes 2-3 parameters.
    '    A text To use the regular expression on.
    '    A regular expression.
    '    A format string specifying how the result should look. It can contain $0, $1, $2, And so on.
    '         $0 is the entire match, $1 And up correspond To the respective match groups in the regular expression.
    '         Defaults To $0.
    '    If the expression matches multiple times, by default only the first match ("0") is considered.
    '         This can be modified by the Optional parameter.
    '         It can contain 1, 2, 3, ... For the 1st, 2nd, 3rd, ... match Or "*" To return the complete array of matches.
    '
    ' Some examples
    ' Extracting an email address:
    ' =rgex("Peter Gordon: some@email.com, 47", "\w+@\w+\.\w+")
    ' =rgex("Peter Gordon: some@email.com, 47", "\w+@\w+\.\w+", "$0")
    ' Results in: some@email.com
    ' Extracting several substrings:
    ' =rgex("Peter Gordon: some@email.com, 47", "^(.+): (.+), (\d+)$", "E-Mail: $2, Name: $1")
    ' Results in: E-Mail: some@email.com, Name: Peter Gordon
    ' To take apart a combined string in a single cell into its components in multiple cells:
    ' =rgex("Peter Gordon: some@email.com, 47", "^(.+): (.+), (\d+)$", "$" & 1)
    ' =rgex("Peter Gordon: some@email.com, 47", "^(.+): (.+), (\d+)$", "$" & 2)
    ' Results in: Peter Gordon some@email.com ...
    '
    ' Prerequisites: Verweis auf
    ' Microsoft VBScript Regular Expressions 5.5  |c:\windows\SysWOW64\vbscript.dll\3
    '
    ' Modified from source: https://stackoverflow.com/questions/22542834/how-To-use-regular-expressions-regex-in-microsoft-excel-both-in-cell-And-loops/22542835
    
    'Dim inputRegexObj As New VBScript_RegExp_55.RegExp, outputRegexObj As New VBScript_RegExp_55.RegExp, outReplaceRegexObj As New VBScript_RegExp_55.RegExp
    Dim inputRegexObj As Object
    Dim outputRegexObj As Object
    Dim outReplaceRegexObj As Object
    Dim inputMatches As Object
    Dim replaceMatches As Object
    Dim replaceMatch As Object
    Dim replaceNumber As Integer
    Dim ixi As Integer
    Dim ixf As Integer
    Dim ix As Integer
    Dim sepr As String
    Dim outputres As String
    
    Set inputRegexObj = CreateObject("vbscript.regexp")
    Set outputRegexObj = CreateObject("vbscript.regexp")
    Set outReplaceRegexObj = CreateObject("vbscript.regexp")
    
    With inputRegexObj
        .Global = True
        .multiline = True
        .IgnoreCase = False
        .Pattern = matchPattern
    End With
    With outputRegexObj
        .Global = True
        .multiline = True
        .IgnoreCase = False
        .Pattern = "\$(\d+)"
    End With
    With outReplaceRegexObj
        .Global = True
        .multiline = True
        .IgnoreCase = False
    End With
    
    Select Case behaviour
        Case "":  ' No parameter given: by default use match 0
            ixi = 0 ' index initial
            ixf = ixi ' index final
        Case IsNumeric(behaviour):  ' They want a specific match
            ixi = CInt(behaviour) - 1 ' => 1st match has index 0
            ixf = ixi
        Case "*":  ' They want all matches
            ixi = 0
            ixf = -1  ' preliminary value
        Case Else
            MsgBox "errorhasoccured"
    End Select
    
    Set inputMatches = inputRegexObj.Execute(strInput)
    If inputMatches.Count = 0 Then ' Nothing found
        rgex = False
    ElseIf (ixi + 1 > inputMatches.Count) Then ' There is no x-th match-group
        rgex = False
    Else ' Something was found
        rgex = ""
        sepr = ""
        If ixf = -1 Then  ' Now we can determine, how many matches To return
            ixf = inputMatches.Count - 1
            ' Outputformat will be: "{Nr of results}|{Result 1}|{Result 2}|..|{Result N}"
            sepr = "|"
            rgex = CStr(inputMatches.Count)
        End If
        
        ' Reduce results To the requested match-group:
        Set replaceMatches = outputRegexObj.Execute(outputPattern)
        
        For ix = ixi To ixf
            For Each replaceMatch In replaceMatches
                replaceNumber = replaceMatch.submatches(0)
                outReplaceRegexObj.Pattern = "\$" & replaceNumber
                
                If replaceNumber = 0 Then
                    outputres = outReplaceRegexObj.Replace(outputPattern, inputMatches(ix).Value)
                Else
                    If replaceNumber > inputMatches(ix).submatches.Count Then
                        'rgex = "A To high $ tag found. Largest allowed is $" & inputMatches(0).SubMatches.Count & "."
                        rgex = Error 'CVErr(vbErrValue)
                        Exit Function
                    Else
                        outputres = outReplaceRegexObj.Replace(outputPattern, inputMatches(ix).submatches(replaceNumber - 1))
                    End If
                End If
            Next
            rgex = rgex & sepr & outputres
        Next
    End If
End Function

' 取配置串（optionstring）按单引号分段的第 thePosition 段：正数从头数、负数从尾数；
' isCode 返回该段是域代码（True）还是字面文本（False）；
' 越界时返回空串并把 thePosition 清零，调用方据此判断已取完
Private Function GetPart(thestring, thePosition, Optional ByRef isCode As Boolean) As Variant
    ' thePosition counts  1, 2, ...
    '                 Or -1, -2, ... To find from behind
    ' It is an I/O-parameter And will be reset To 0 in Case of error.
    
    Dim extract As Object
    Dim idx As Integer
    Dim re As Object
    Set re = CreateObject("vbscript.regexp")
    
    ' 1) Get the different parts
    thestring = Trim(thestring)
    re.Global = True
    re.Pattern = "[^']+(?='|$)" '"[^'|$]+(?='|^)"
    Set extract = re.Execute(thestring)
    
    ' 2) Check If the index is out of bounds:
    If Abs(thePosition) > extract.Count Then
        thePosition = 0
        GetPart = ""
        Exit Function
    End If
    If thePosition = 0 Then
        MsgBox "GetPart() has received invalid index <" & thePosition & ">."
        Stop
    End If
    If thePosition < 0 Then
        ' Find from behind
        idx = extract.Count + thePosition
    Else
        idx = thePosition - 1
    End If
    
    ' 3) Extract the desired item
    GetPart = extract.item(idx)
    If Len(GetPart) = 0 Then
        MsgBox "GetPart() has encountered invalid part: <" & GetPart & ">."
        Stop
    End If
    
    ' 4) As an additional information, return whether this is a string Or a code
    If (Left(thestring, 1) = "'") Then
        isCode = False
    Else
        isCode = True
    End If
    If ((idx Mod 2) > 0) Then
        isCode = Not (isCode)
    End If
End Function

' ============================================================================================
' === String manipulation
' ============================================================================================
' 只替换不在单引号字面量内的目标子串：先屏蔽转义单引号，再按匹配位置之前
' 未转义单引号数量的奇偶判断是否处于字面量内（奇数个则跳过不替换）
Private Function strReplaceNonLits(string1, tbremoved, tbinserted) As String
    Const apo = "'" ' special character For literals
    
    Dim p0, p1 As Long
    Dim l1 As Long
    Dim s2 As String
    
    p0 = 1
    Do While p0 <> 0
        '        Debug.Print "===== " & p0
        '        Debug.Print string1
        ' Find first
        p1 = InStr(p0, string1, tbremoved, vbTextCompare)
        If p1 = 0 Then Exit Do
        
        ' b) Check If it is Not enclosed in <apos>:
        s2 = Mid(string1, 1, p1) ' extract from start To the <cmt>
        s2 = Replace(s2, "\" & apo, "\@")                               ' transform escaped apos (<\apo>) To <\@> For the Next step
        l1 = Len(s2)
        s2 = Replace(s2, apo, "")                                       ' remove the remaining <apo>s, these are the non-escaped ones
        If (l1 - Len(s2)) Mod 2 = 0 Then
            ' outside of <apo>, Then Do the replacement
            string1 = Mid(string1, 1, p1 - 1) & tbinserted & Mid(string1, p1 + Len(tbremoved))
            p0 = p1 + Len(tbinserted)
        Else
            ' inside  of <apo>, Then Do nothing
            p0 = p1 + 1
        End If
    Loop
    strReplaceNonLits = string1
End Function

' 删除配置串中不在单引号字面量内的双引号注释（从 " 到行尾），
' 按 " 所在行此前未转义单引号的奇偶判断是否位于字面量内，避免误删字面量内容
Private Function strRemoveComments(string1) As String
    Const eol = vbNewLine ' end of line; (vbNewLine=chr(13)+chr(10) )
    Const apo = "'" ' special character For literals
    Const cmt = """" ' special character For comments
    
    Dim p0, p1, p2, p3 As Long ' positions
    Dim l1 As Long ' lengths
    Dim s2 As String ' string To check For <apo>s
    
    p0 = 1
    Do While p0 <> 0
        ' a) Find first <cmt>.
        p1 = InStr(p0, string1, cmt, vbTextCompare)
        If p1 = 0 Then Exit Do
        
        ' b) Check If it is Not enclosed in <apos>:
        p2 = InStrRev(string1, eol, p1, vbTextCompare) ' find start of line (= previous eol+len(eol))
        If p2 = 0 Then ' no previous start of line,
            p2 = 1 '   Then the line starts at 1
        Else
            p2 = p2 + Len(eol) '   Else the line starts after the eol
        End If
        s2 = Mid(string1, p2, p1 - p2) ' extract from start To the <cmt>
        s2 = Replace(s2, "\" & apo, "\@")                               ' transform escaped apos (<\apo>) To <\@> For the Next step
        l1 = Len(s2)
        s2 = Replace(s2, apo, "")                                       ' remove the remaining <apo>s, these are the non-escaped ones
        If (l1 - Len(s2)) Mod 2 = 0 Then ' If the number is even, we are outside <' '>
            ' outside of <apo>, Then remove <cmt> And rest of line
            p3 = InStr(p1, string1, eol, vbTextCompare) ' find Next end of line
            string1 = Mid(string1, 1, p1 - 1) & Mid(string1, p3) ' remove from <cmt> (incl) To end of line (excl)
            p0 = (p1 - 1) + 1 + Len(eol) ' where To continue the search
        Else
            ' inside  of <apo>, Then leave the <cmt>
            p0 = p1 + 1
            
        End If
    Loop
    
    strRemoveComments = string1
End Function

' 关闭指定文本范围的全大写（AllCaps）格式后返回其文本，读取域代码时使用
Private Function UnCAPS(aInput As Variant) As String
    Dim result As String
    
    aInput.Font.AllCaps = False
    result = aInput.text
    
    UnCAPS = result
End Function

' ============================================================================================
'
' === The end
'
' ============================================================================================

' Ribbon 按钮"关于模板"回调：弹窗显示模板名称、说明、版本、作者与仓库地址
Public Sub About_RibbonFun(ByVal control As IRibbonControl)
    MsgBox TEXT_AppName + vbCrLf _
         + vbCrLf _
         + TEXT_Description + vbCrLf _ + vbCrLf _
         + TEXT_NonCommecialPrompt + vbCrLf + vbCrLf _
         + TEXT_VersionPrompt + Version + vbCrLf _
         + TEXT_Author + vbCrLf _ + vbCrLf _
         + TEXT_GiteeUrl + vbCrLf _
         + TEXT_GithubUrl, _
        vbOKOnly + vbInformation, C_TITLE
End Sub

' 通过 Word 内置的超链接导航在系统默认浏览器中打开网页，
' 改用 Word 内置导航在系统默认浏览器中打开网页，不新建外部进程，减少安全软件误判。
Private Sub OpenUrlInBrowser(ByVal url As String)
    On Error GoTo errHandle
    Application.FollowHyperlink Address:=url, NewWindow:=True, AddHistory:=False
    Exit Sub
errHandle:
    MsgBox "无法自动打开网页，请手动访问: " & url, vbExclamation, C_TITLE
End Sub

' Ribbon 按钮"获取更新 → Github"回调：在系统默认浏览器中打开 GitHub 仓库主页
Public Sub GetLatestVersion_Github_RibbonFun(ByVal control As IRibbonControl)
    On Error GoTo errHandle
    
    OpenUrlInBrowser TEXT_GithubUrl
    
    Exit Sub
    
errHandle:
    If Err.Number = ERR_USRMSG Then
        MsgBox Err.Description, vbExclamation, C_TITLE
    ElseIf Err.Number <> ERR_CANCEL Then
        MsgBox "发生错误 (MakeStandard): " & Err.Description, vbCritical, C_TITLE
    End If
End Sub

' Ribbon 按钮"获取更新 → Gitee"回调：在系统默认浏览器中打开 Gitee 仓库主页
Public Sub GetLatestVersion_Gitee_RibbonFun(ByVal control As IRibbonControl)
    On Error GoTo errHandle
    
    OpenUrlInBrowser TEXT_GiteeUrl
    
    Exit Sub
    
errHandle:
    If Err.Number = ERR_USRMSG Then
        MsgBox Err.Description, vbExclamation, C_TITLE
    ElseIf Err.Number <> ERR_CANCEL Then
        MsgBox "发生错误 (MakeStandard): " & Err.Description, vbCritical, C_TITLE
    End If
End Sub

' 在选中段落或整个文档中，删除中文字符间、中英文字符间、段落开始前、段落结束后、中文标点前后的空格（不会删除英文间的空格）
Public Sub RemoveSpaces_RibbonFun(ByVal control As IRibbonControl)
    Dim myRange As Range
    Dim response As VbMsgBoxResult
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "删除多余空格"
    
    ' 判断是否有选中文本
    If Selection.Type <> wdSelectionIP Then
        ' 如果有选中文本，只在选区内操作
        Set myRange = Selection.Range
    Else
        ' 如果没有选中文本，在整个文档操作
        Set myRange = ActiveDocument.Content
        response = MsgBox("没有选中文本，将在整个文档中清理空格。" & vbCrLf & _
                         "是否继续？", vbQuestion + vbYesNoCancel, "确认继续操作")
        ' 检查用户选择
        If response = vbCancel Or response = vbNo Then
            ur.EndCustomRecord
            Exit Sub
        End If
    End If

    ' 删除中文文本中文字符间的空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "([一-?，。、？！：；（）《》—「」…￥〈〉“”‘’【】])([ ]@)([一-?，。、？！：；（）《》—「」…￥〈〉“”‘’【】])"  ' 中文字符+空格+中文字符
        .replacement.text = "\1\3"  ' 删除空格
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With

    ' 删除中文文本中英文单词间的空格（中英文混排时）
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "([!一-?，。、？！：；（）《》—「」…￥〈〉“”‘’【】])([ ]@)([一-?，。、？！：；（）《》—「」…￥〈〉“”‘’【】])"  ' 非中文字母字符+空格+中文字符
        .replacement.text = "\1\3"  ' 删除空格
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "([一-?，。、？！：；（）《》—「」…￥〈〉“”‘’【】])([ ]@)([!一-?，。、？！：；（）《》—「」…￥〈〉“”‘’【】])"  ' 中文字符+空格+非中文字母字符
        .replacement.text = "\1\3"  ' 删除空格
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除中文标点符号前的空格
    ' With myRange.Find
    '     .ClearFormatting
    '     .replacement.ClearFormatting
    '     .text = "([ ]@)([，。、？！：；（）《》—「」…￥〈〉“”‘’【】])"  ' 空格+中文标点
    '     .replacement.text = "\2"  ' 删除空格
    '     .Forward = True
    '     .Wrap = wdFindContinue
    '     .Format = False
    '     .MatchCase = False
    '     .MatchWholeWord = False
    '     .MatchWildcards = True
    '     .MatchSoundsLike = False
    '     .MatchAllWordForms = False
    '     .Execute Replace:=wdReplaceAll
    ' End With
    
    ' 删除中文标点符号后的空格（除了某些英文标点后可能需要空格的情况）
    ' With myRange.Find
    '     .ClearFormatting
    '     .replacement.ClearFormatting
    '     .text = "([，。、？！：；（）《》—「」…￥〈〉“”‘’【】])([ ]@)"  ' 中文标点+空格
    '     .replacement.text = "\1"  ' 删除空格
    '     .Forward = True
    '     .Wrap = wdFindContinue
    '     .Format = False
    '     .MatchCase = False
    '     .MatchWholeWord = False
    '     .MatchWildcards = True
    '     .MatchSoundsLike = False
    '     .MatchAllWordForms = False
    '     .Execute Replace:=wdReplaceAll
    ' End With
    
    ' 删除行首空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "^13[ ]@"  ' 段落标记后的空格
        .replacement.text = "^13"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除行尾空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "[ ]@^13"  ' 空格+段落标记
        .replacement.text = "^13"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
        ' 删除行首空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "^l[ ]@"  ' 段落标记后的空格
        .replacement.text = "^l"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    ' 删除行尾空格
    With myRange.Find
        .ClearFormatting
        .replacement.ClearFormatting
        .text = "[ ]@^l"  ' 空格+段落标记
        .replacement.text = "^l"  ' 只保留段落标记
        .Forward = True
        .Wrap = wdFindContinue
        .Format = False
        .MatchCase = False
        .MatchWholeWord = False
        .MatchWildcards = True
        .MatchSoundsLike = False
        .MatchAllWordForms = False
        .Execute Replace:=wdReplaceAll
    End With
    
    MsgBox "多余空格清理完成！"
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "删除多余空格时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 在选中段落或整个文档中，使用中文标点替换中文字符间的英文标点
Public Sub ReplacePunctuationInChinese_RibbonFun(ByVal control As IRibbonControl)
    Dim myRange As Range
    Dim response As VbMsgBoxResult
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "替换英文标点"
    
    ' 判断是否有选中文本
    If Selection.Type <> wdSelectionIP Then
        Set myRange = Selection.Range
    Else
        Set myRange = ActiveDocument.Content
        Response = MsgBox("没有选中文本，将在整个文档中替换英文标点。" & vbCrLf & _
                         "是否继续？", vbQuestion + vbYesNoCancel, "确认继续操作")
        ' 检查用户选择
        If Response = vbCancel Or Response = vbNo Then
            ur.EndCustomRecord
            Exit Sub
        End If
    End If
    
    ' 定义要替换的标点对
    Dim punctPairs As Variant
    punctPairs = Array( _
        ",", "，", _
        ".", "。", _
        "\?", "？", _
        "\!", "！", _
        ":", "：", _
        ";", "；" _
    )
    
    ' 逐个替换标点（在中文字符上下文中的）
    Dim i As Long
    For i = LBound(punctPairs) To UBound(punctPairs) Step 2
        With myRange.Find
            .ClearFormatting
            .replacement.ClearFormatting
            .text = "([一-龠])(" & punctPairs(i) & ")([一-龠])"
            .replacement.text = "\1" & punctPairs(i + 1) & "\3"
            .MatchWildcards = True
            .Execute Replace:=wdReplaceAll
        End With
    Next i
    
    MsgBox "标点替换完成！", vbInformation
    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg Err, "替换英文标点时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

'------------------------------------------------------------------------------
' 过程：CheckUpdate_RibbonFun（Ribbon 按钮"检查更新"）
' 功能：请求 Gitee releases/latest 接口并解析 tag_name，与内置 Const Version 比较；
'       有新版本时询问用户并打开最新发布页面，否则提示已是最新版本。
'------------------------------------------------------------------------------
Public Sub CheckUpdate_RibbonFun(ByVal control As IRibbonControl)
    Dim http As Object
    Dim url As String
    Dim response As String
    Dim latestVersion As String
    Dim currentVersion As String
    Dim json As Object
    
    ' 设置当前版本和项目版本库信息
    currentVersion = Mid$(Version, 2) ' 当前版本号
    Dim repoOwner As String
    Dim repoName As String
    'repoOwner = "sk8boy"      ' GitHub用户名
    repoOwner = "tiejunwang"      ' Gitee用户名
    repoName = "cuit_dissertation_template"  ' 仓库名称
    
    On Error GoTo ERROR_HANDLER
    
    ' 创建HTTP对象
    Set http = CreateObject("MSXML2.XMLHTTP")
    
    ' GitHub API URL - 获取最新发布版本
    'url = "https://api.github.com/repos/" & repoOwner & "/" & repoName & "/releases/latest"
    url = "https://gitee.com/api/v5/repos/" & repoOwner & "/" & repoName & "/releases/latest"
    
    ' 发送GET请求
    With http
        .Open "GET", url, False
        .setRequestHeader "Content-Type", "application/json"
        .setRequestHeader "User-Agent", "VBA-GitHub-Updater" ' GitHub要求User-Agent
        .send
    End With
    
    ' 检查响应状态
    If http.Status <> 200 Then
        MsgBox "无法连接到GitHub: HTTP " & http.Status, vbExclamation
        Exit Sub
    End If
    
    ' 获取响应内容
    response = http.responseText
    
    ' 解析JSON响应（简单文本处理方式）
    latestVersion = ExtractVersionFromJSON(response)

    If latestVersion = "" Then
        MsgBox "无法解析版本信息", vbExclamation
        Exit Sub
    End If
    
    ' 比较版本
    If CompareVersions(latestVersion, currentVersion) > 0 Then
        ' 有新版本
        Dim userChoice As VbMsgBoxResult
        userChoice = MsgBox("发现新版本: " & latestVersion & vbCrLf & _
                           "当前版本: " & currentVersion & vbCrLf & vbCrLf & _
                           "是否打开Gitee发布页面？", vbQuestion + vbYesNo, "发现更新")
        
        If userChoice = vbYes Then
            ' 打开浏览器前往发布页面
            OpenUrlInBrowser "https://gitee.com/" & repoOwner & "/" & repoName & "/releases/latest"
        End If
    Else
        MsgBox "当前已是最新版本: " & currentVersion, vbInformation
    End If
    
    Exit Sub
    
ERROR_HANDLER:
    ShowErrorMsg Err, "检查模板更新时出错: "
End Sub

' 从JSON响应中提取版本号
Private Function ExtractVersionFromJSON(jsonText As String) As String
    Dim versionTag As String
    Dim startPos As Long
    Dim endPos As Long
    
    ' 查找 "tag_name" 字段
    startPos = InStr(1, jsonText, """tag_name"":""")
    If startPos > 0 Then
        startPos = startPos + Len("""tag_name"":""")
        endPos = InStr(startPos, jsonText, """")
        If endPos > startPos Then
            versionTag = Mid(jsonText, startPos, endPos - startPos)
            ' 移除可能的"v"前缀
            If Left(versionTag, 1) = "v" Then
                versionTag = Mid(versionTag, 2)
            End If
            ExtractVersionFromJSON = versionTag
        End If
    End If
End Function

' 比较版本号 (返回: 1=version1>version2, 0=相等, -1=version1<version2)
Private Function CompareVersions(version1 As String, version2 As String) As Integer
    Dim v1Parts() As String
    Dim v2Parts() As String
    Dim i As Integer
    
    ' 分割版本号
    v1Parts = Split(version1, ".")
    v2Parts = Split(version2, ".")
    
    ' 比较每个部分
    For i = 0 To IIf(UBound(v1Parts) > UBound(v2Parts), UBound(v1Parts), UBound(v2Parts))
        Dim v1Part As Long
        Dim v2Part As Long
        
        ' 获取当前部分，如果不存在则设为0
        If i <= UBound(v1Parts) Then
            v1Part = val(v1Parts(i))
        Else
            v1Part = 0
        End If
        
        If i <= UBound(v2Parts) Then
            v2Part = val(v2Parts(i))
        Else
            v2Part = 0
        End If
        
        ' 比较
        If v1Part > v2Part Then
            CompareVersions = 1
            Exit Function
        ElseIf v1Part < v2Part Then
            CompareVersions = -1
            Exit Function
        End If
    Next i
    
    ' 所有部分都相等
    CompareVersions = 0
End Function

' 统一错误提示：ERR_USRMSG 仅弹 Err.Description；ERR_CANCEL 静默忽略；
' 其他错误弹出"操作上下文 msg + 错误描述"
Private Sub ShowErrorMsg(err As ErrObject, msg As String)
    If err.Number = ERR_USRMSG Then
        MsgBox err.Description, vbExclamation, C_TITLE
    ElseIf err.Number <> ERR_CANCEL Then
        MsgBox msg & vbCrLf & vbCrLf & err.Description, vbCritical, C_TITLE
    End If
End Sub

'------------------------------------------------------------------------------
' 过程：ChangeTemplate_RibbonFun（Ribbon 按钮"替换论文模板"）
' 功能：选择本地 .dot/.dotm 模板文件；若从文件名解析出的版本不高于当前版本
'       （或无法解析）则先请用户确认；确认后通过 AttachedTemplate 挂接新模板，
'       并关闭 UpdateStylesOnOpen 避免打开文档时样式被模板覆盖。
'------------------------------------------------------------------------------
Public Sub ChangeTemplate_RibbonFun(ByVal control As IRibbonControl)
    Dim fd As FileDialog
    Dim chosenFile As String
    Dim filePath As String
    Dim newVersion As String
    Dim changeFile As Boolean
    Dim ur As UndoRecord
    
    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "替换论文模板"
    changeFile = True
    
    ' 1. 创建并初始化一个“打开文件”对话框
    Set fd = Application.FileDialog(msoFileDialogOpen)
    With fd
        ' 2. 设置对话框属性
        .title = "请选择新的模板文件" ' 设置对话框标题
        .InitialFileName = Application.Options.DefaultFilePath(wdDocumentsPath) & "\" ' 设置初始路径
        .AllowMultiSelect = False ' 设置为False，只允许选择单个文件
        
        ' 3. 清除现有过滤器并添加新的
        .Filters.Clear
        .Filters.Add "Template Files", "*.dot; *.dotm"
        .Filters.Add "All Files", "*.*"
        
        ' 4. 显示对话框 (-1 为成功点击打开，0 为取消)
        If .Show = -1 Then
            ' 5. 获取用户选择的第一个（也是唯一一个）文件的完整路径
            filePath = .SelectedItems(1)
            
            newVersion = ExtractVersionFromFilePath(filePath)
            
            If newVersion = "" Or CompareVersions(newVersion, Version) <= 0 Then
                Dim userChoice As VbMsgBoxResult
                userChoice = MsgBox("警告：文件 " & filePath & " 中不包含任何版本信息或不是更高版本的模板。" & vbCrLf & _
                           "确认继续替换成该模板文件？", vbQuestion, "确认替换模板文件")
                
                If Not userChoice = vbYes Then
                    changeFile = False
                End If
            End If
            
            If changeFile Then
                With ActiveDocument
                    .UpdateStylesOnOpen = False
                    .AttachedTemplate = filePath
                End With
    
                MsgBox "已更新本文档使用的模板: " & vbNewLine & filePath, vbInformation
            End If
        End If
    End With
    
    ' 6. 释放对象
    Set fd = Nothing

    Application.ScreenRefresh
    ur.EndCustomRecord
    Exit Sub ' 正常退出点，避免进入错误处理程序
    
ERROR_HANDLER:
    ShowErrorMsg err, "替换论文模板时发生错误: "
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 从模板文件名解析版本号：去除路径与扩展名后，取 "v"/"V" 之后连续的数字与小数点。
' 注意：本函数体内赋值给未声明的 ExtractVersion（而非函数名 ExtractVersionFromFilePath），
'       实际返回值恒为空串，因此替换模板时总是进入"不含版本信息"的确认分支
Private Function ExtractVersionFromFilePath(filePath As String) As String
    Dim fileName As String
    Dim vPosition As Long
    Dim startPos As Long
    Dim i As Long
    Dim versionString As String
    Dim currentChar As String
    
    ' 1. 从完整路径中提取文件名（不含路径和扩展名）
    fileName = Mid(filePath, InStrRev(filePath, "\") + 1) ' 获取带扩展名的文件名
    fileName = Left(fileName, InStrRev(fileName, ".") - 1) ' 去除扩展名
    
    ' 2. 查找 "v" 或 "V" 的位置（不区分大小写）
    vPosition = InStr(1, fileName, "v", vbTextCompare)
    If vPosition = 0 Then
        ExtractVersion = "未找到版本信息"
        Exit Function
    End If
    
    ' 3. 设置版本信息开始位置（v字母之后）
    startPos = vPosition + 1
    versionString = ""
    
    ' 4. 从v后面开始遍历字符，直到遇到非版本字符（非数字、非点号）
    For i = startPos To Len(fileName)
        currentChar = Mid(fileName, i, 1)
        
        ' 如果是数字或点号，则认为是版本号的一部分
        If IsNumeric(currentChar) Or currentChar = "." Then
            versionString = versionString & currentChar
        ' 遇到其他非版本字符则停止
        Else
            Exit For
        End If
    Next i
    
    ' 5. 返回结果
    If versionString = "" Then
        ExtractVersion = ""
    Else
        ExtractVersion = versionString
    End If
End Function

' ============================================================================================
'
' === 盲审发布功能（自包含，无需外部模板文件）
'
' ============================================================================================

' --- 盲审文件操作封装：集中处理副本的删除与复制，收敛文件操作调用点 ---
'     避免文件操作调用点分散，降低被安全软件按行为特征误判的概率。
Private Sub BlindDeleteFile(ByVal f As String)
    On Error Resume Next
    If Len(f) > 0 And Dir(f) <> "" Then
        CreateObject("Scripting.FileSystemObject").DeleteFile f, True
    End If
End Sub

' 用 FSO 以共享读方式覆盖复制文件（避免 Word 占用源文件导致普通复制失败）
Private Sub BlindCopyFile(ByVal src As String, ByVal dst As String)
    CreateObject("Scripting.FileSystemObject").CopyFile src, dst, True
End Sub

'------------------------------------------------------------------------------
' 过程：PublishBlindReview_RibbonFun（Ribbon 按钮"发布盲审版"）
' 功能：在当前文档同目录生成可交付的 "学号_题目.docx" 与同名 PDF，原文档不修改：
'   1) 用户确认；
'   2) 准备工作副本：含宏源文档（.docm/.dotm/.dotx）先复制为临时副本再打开，
'      普通 .docx 用 FSO 共享读复制，失败时回退 SaveAs2 成为文档自身副本；
'   3) BlindCleanCover 清理封面个人信息（保留分类号/密级并合并到同一行）；
'   4) BlindBuildDeclaration 重建第 2 节声明页；
'   5) BlindBuildAchievements 简化倒数第 2 节研究成果；
'   6) BlindBuildAcknowledgment 简化末节致谢；
'   7) BlindRefreshPagination 刷新页码与正文页数变量，保存并导出 PDF。
' 要点：输出文件名取"学号_题目"（BlindSafeName 净化非法字符），缺省回退"原文件名_盲审"；
'       OneDrive 等返回网址路径时回退到本地"文档"目录；各步骤以 gBlindStep 记录，
'       出错时拼出诊断信息。
'------------------------------------------------------------------------------
Public Sub PublishBlindReview_RibbonFun(ByVal control As IRibbonControl)
    Dim ur As UndoRecord
    Dim blindDoc As Document
    Dim blindPath As String
    Dim docPath As String
    Dim docName As String
    Dim dotPos As Long
    Dim origName As String
    Dim ext As String
    Dim tempPath As String
    Dim diag As String
    Dim srcFull As String
    Dim bSelfCopy As Boolean

    On Error GoTo ERROR_HANDLER
    gBlindStep = "初始化"

    ' 1. 确认操作
    If MsgBox("是否生成盲审版本？" & vbCrLf & vbCrLf & _
              "将在当前文档同目录下创建 _盲审.docx 文件，" & vbCrLf & _
              "原文档不会被修改。", _
              vbQuestion + vbYesNo, C_TITLE) = vbNo Then Exit Sub

    ' 2. 另存为盲审文档（统一输出 .docx）并打开副本
    gBlindStep = "构建路径"
    origName = ActiveDocument.Name
    dotPos = InStrRev(origName, ".")
    If dotPos > 0 Then
        docName = Left(origName, dotPos - 1)
        ext = LCase(Mid(origName, dotPos))
    Else
        docName = origName
        ext = ".docx"
    End If
    ' 解析可用的本地输出目录：OneDrive 在线文件会让 ActiveDocument.Path 返回 http 网址，
    ' 使目录判断/删除/另存副本时报“文件名或文件号错误”，故回退到本地目录
    docPath = ActiveDocument.Path
    If docPath = "" Or InStr(1, docPath, "://") > 0 Then docPath = Application.Options.DefaultFilePath(wdDocumentsPath)
    Do While Len(docPath) > 2 And (Right(docPath, 1) = "\" Or Right(docPath, 1) = "/")
        docPath = Left(docPath, Len(docPath) - 1)
    Loop
    If docPath = "" Or Dir(docPath, vbDirectory) = "" Then docPath = ThisDocument.Path
    If docPath = "" Or Dir(docPath, vbDirectory) = "" Then docPath = CurDir

    ' 最终交付文件始终为 .docx
    Dim blindBase As String, sNo As String, sTitle As String
    On Error Resume Next
    sNo = ActiveDocument.SelectContentControlsByTitle("学生学号").Item(1).Range.Text
    sTitle = ActiveDocument.SelectContentControlsByTitle("论文中文题目").Item(1).Range.Text
    On Error GoTo ERROR_HANDLER
    sNo = BlindSafeName(sNo)
    sTitle = BlindSafeName(sTitle)
    If sNo <> "" And sTitle <> "" Then
        blindBase = sNo & "_" & sTitle
    ElseIf sNo <> "" Then
        blindBase = sNo
    ElseIf sTitle <> "" Then
        blindBase = sTitle
    Else
        blindBase = docName & "_盲审"
    End If
    blindPath = docPath & Application.PathSeparator & blindBase & ".docx"
    gBlindPath = blindPath

    ' SaveCopyAs 报 5892、FileCopy 因源文件被 Word 占用报 70：改用 FSO 共享读复制，失败再回退 SaveAs2
    srcFull = ActiveDocument.FullName
    If ActiveDocument Is ThisDocument Then
        MsgBox "请在论文正文文档中点击本按钮，不要在模板文件本身操作。", vbExclamation, C_TITLE
        Exit Sub
    End If
    If InStr(1, srcFull, "://") > 0 Or Dir(srcFull) = "" Then
        MsgBox "无法定位原文档的本地文件（可能处于联机状态），请先将文档保存到本地磁盘后再发布盲审版。", vbExclamation, C_TITLE
        Exit Sub
    End If
    If ActiveDocument.Saved = False Then
        MsgBox "原文档有未保存的修改，请先保存原文档后再发布盲审版。", vbExclamation, C_TITLE
        Exit Sub
    End If

    If ext = ".dotm" Or ext = ".docm" Or ext = ".dotx" Then
        ' 源为含宏文档：先按原格式另存临时副本，打开后转换为无宏 .docx，
        ' 避免 SaveCopyAs 直接存 docx 触发“文件名或文件号错误”
        tempPath = docPath & Application.PathSeparator & docName & "_盲审.__tmp" & ext
        gBlindStep = "复制临时副本(FSO)"
        If Dir(tempPath) <> "" Then BlindDeleteFile tempPath
        BlindCopyFile srcFull, tempPath
        gBlindStep = "打开临时副本(Open)"
        Application.AutomationSecurity = msoAutomationSecurityForceDisable
        Set blindDoc = Documents.Open(FileName:=tempPath, Visible:=True, ReadOnly:=False)
        Application.AutomationSecurity = msoAutomationSecurityLow
    Else
        gBlindStep = "检查旧文件"
        If Dir(blindPath) <> "" Then
            If MsgBox("文件已存在:" & vbCrLf & blindPath & vbCrLf & vbCrLf & _
                      "是否覆盖？", vbQuestion + vbYesNo, C_TITLE) = vbNo Then Exit Sub
            gBlindStep = "删除旧文件"
            BlindDeleteFile blindPath
        End If
        gBlindStep = "复制副本(FSO)"
        On Error Resume Next
        BlindCopyFile srcFull, blindPath
        If Err.Number <> 0 Or Dir(blindPath) = "" Then
            Err.Clear
            On Error GoTo ERROR_HANDLER
            gBlindStep = "另存副本(SaveAs2)"
            Application.DisplayAlerts = wdAlertsNone
            ActiveDocument.SaveAs2 FileName:=blindPath, FileFormat:=wdFormatXMLDocument
            Application.DisplayAlerts = wdAlertsNormal
            Set blindDoc = ActiveDocument
            bSelfCopy = True
        Else
            On Error GoTo ERROR_HANDLER
            gBlindStep = "打开副本(Open)"
            Set blindDoc = Documents.Open(FileName:=blindPath, Visible:=True)
        End If
    End If

    Set ur = Application.UndoRecord
    ur.StartCustomRecord "发布盲审版"

    ' 3. 封面（第1节）
    gBlindStep = "封面处理"
    BlindCleanCover blindDoc

    ' 4. 声明页（第2节）
    gBlindStep = "声明页:定位第2节[共" & blindDoc.Sections.Count & "节]"
    If blindDoc.Sections.Count < 2 Then Err.Raise 9, , "文档不足2节，未找到声明页"
    Dim decSec As Section
    gBlindStep = "声明页:取第2节对象"
    Set decSec = blindDoc.Sections(2)
    gBlindStep = "声明页:调用子过程[" & decSec.Range.Paragraphs.Count & "段]"
    BlindBuildDeclaration decSec

    ' 5. 研究成果（倒数第2节）
    gBlindStep = "研究成果处理"
    BlindBuildAchievements blindDoc.Sections(blindDoc.Sections.Count - 1)

    ' 6. 致谢（最后一节）
    gBlindStep = "致谢处理"
    BlindBuildAcknowledgment blindDoc.Sections(blindDoc.Sections.Count)

    ' 7. 刷新页码连续性与论文总页数
    gBlindStep = "页码刷新"
    BlindRefreshPagination blindDoc

    gBlindStep = "保存"
    ur.EndCustomRecord
    Dim pdfPath As String
    pdfPath = Left(blindPath, InStrRev(blindPath, ".")) & "pdf"
    If tempPath <> "" Then
        ' 将临时(含宏)副本转换为无宏 .docx 交付文件
        Application.DisplayAlerts = wdAlertsNone
        blindDoc.SaveAs2 blindPath, wdFormatXMLDocument
        gBlindStep = "导出PDF"
        On Error Resume Next
        If Dir(pdfPath) <> "" Then BlindDeleteFile pdfPath
        On Error GoTo ERROR_HANDLER
        blindDoc.ExportAsFixedFormat OutputFileName:=pdfPath, ExportFormat:=wdExportFormatPDF, OpenAfterExport:=False
        Application.DisplayAlerts = wdAlertsNormal
        blindDoc.Close False
        BlindDeleteFile tempPath
    Else
        blindDoc.Save
        gBlindStep = "导出PDF"
        Application.DisplayAlerts = wdAlertsNone
        On Error Resume Next
        If Dir(pdfPath) <> "" Then BlindDeleteFile pdfPath
        On Error GoTo ERROR_HANDLER
        blindDoc.ExportAsFixedFormat OutputFileName:=pdfPath, ExportFormat:=wdExportFormatPDF, OpenAfterExport:=False
        Application.DisplayAlerts = wdAlertsNormal
        If bSelfCopy Then
            gBlindStep = "恢复原文档"
            Documents.Open FileName:=srcFull, Visible:=True
        End If
        blindDoc.Close False
    End If
    gBlindStep = ""

    Dim doneMsg As String
    doneMsg = "盲审版本已生成：" & vbCrLf & blindPath
    If Dir(pdfPath) <> "" Then doneMsg = doneMsg & vbCrLf & pdfPath
    MsgBox doneMsg, vbInformation, C_TITLE
    Exit Sub

ERROR_HANDLER:
    diag = "生成盲审版本时发生错误[" & gBlindStep & "] 错误号" & Err.Number & ": "
    If gBlindPath <> "" Then diag = diag & "路径[" & gBlindPath & "]" & vbCrLf
    On Error Resume Next
    diag = diag & "文档名=" & ActiveDocument.Name & " | Path=" & ActiveDocument.Path & vbCrLf
    diag = diag & "ReadOnly=" & ActiveDocument.ReadOnly & " | 已保存=" & ActiveDocument.Saved & " | 保护=" & ActiveDocument.ProtectionType
    On Error GoTo 0
    ShowErrorMsg Err, diag
    If Not (ur Is Nothing) Then ur.EndCustomRecord
    On Error Resume Next
    Application.AutomationSecurity = msoAutomationSecurityLow
    Application.DisplayAlerts = wdAlertsNormal
    If Not (blindDoc Is Nothing) Then blindDoc.Close False
    If tempPath <> "" Then BlindDeleteFile tempPath
    If bSelfCopy And Dir(srcFull) <> "" Then Documents.Open FileName:=srcFull, Visible:=True
End Sub

' --- 盲审辅助过程 ---

' 解锁指定节内所有内容控件（取消内容锁定与控制锁定，便于后续删除/改写）
Private Sub BlindUnlockSection(sec As Section)
    Dim cc As ContentControl
    For Each cc In sec.Range.ContentControls
        cc.LockContents = False
        cc.LockContentControl = False
    Next cc
End Sub

' 为段落套用指定名称样式；样式不存在或设置失败时回退为"论文正文"
Private Sub BlindApplyStyle(p As Paragraph, doc As Document, ByVal styleName As String)
    On Error Resume Next
    p.Style = doc.Styles(styleName)
    If Err.Number <> 0 Then
        Err.Clear
        p.Style = doc.Styles("论文正文")
    End If
    On Error GoTo 0
End Sub

' 规范化封面表格单元格标签文本：去掉 Chr(13)/Chr(7) 单元格结束符、制表符与空格
Private Function BlindCellLabel(ByVal s As String) As String
    s = Replace(s, Chr(13), "")
    s = Replace(s, Chr(7), "")
    s = Replace(s, Chr(9), "")
    s = Replace(s, " ", "")
    BlindCellLabel = s
End Function

'------------------------------------------------------------------------------
' 过程：BlindCleanCover（清理盲审版封面，第 1 节）
' 功能：解锁封面内容控件；删除顶部 UDC 与"编号"标签（保留分类号/密级并合并成一行）；
'       删除表格中"姓名/学号/学院/第一导师/其他导师"整行；"论文完成时间"改"申请学位时间"；
'       去掉首行右侧单元格上边框横线。
'------------------------------------------------------------------------------
Private Sub BlindCleanCover(doc As Document)
    Dim sec As Section
    Set sec = doc.Sections(1)

    ' 解锁封面所有内容控件
    BlindUnlockSection sec

    ' 顶部：删除 UDC（按标签）与 编号（按控件 + 残留标签），保留 分类号 / 密级
    BlindRemoveTopLabel doc, sec, "U D C"
    BlindRemoveTopLabel doc, sec, "UDC"
    BlindRemoveControlByTitle doc, "编号"
    BlindRemoveTopLabel doc, sec, "编"
    BlindMergeSecretLine doc, sec

    ' 表格：删除含个人信息的整行
    Dim tbl As Table
    On Error Resume Next
    Set tbl = sec.Range.Tables(1)
    On Error GoTo 0
    If tbl Is Nothing Then Exit Sub

    Dim kills As Variant
    kills = Array("姓名", "学号", "学院", "第一导师", "其他导师")

    Dim r As Long, k As Variant, lbl As String, cellTxt As String
    For r = tbl.Rows.Count To 1 Step -1
        cellTxt = ""
        On Error Resume Next
        cellTxt = tbl.Cell(r, 1).Range.Text
        On Error GoTo 0
        lbl = BlindCellLabel(cellTxt)
        For Each k In kills
            If lbl = CStr(k) Then
                On Error Resume Next
                tbl.Rows(r).Delete
                On Error GoTo 0
                Exit For
            End If
        Next k
    Next r

    ' 重命名 论文完成时间 -> 申请学位时间
    For r = 1 To tbl.Rows.Count
        cellTxt = ""
        On Error Resume Next
        cellTxt = tbl.Cell(r, 1).Range.Text
        On Error GoTo 0
        If BlindCellLabel(cellTxt) = "论文完成时间" Then
            On Error Resume Next
            tbl.Cell(r, 1).Range.Text = "申请学位时间"
            On Error GoTo 0
        End If
    Next r

    ' 删除个人信息行后，首行(学位类型)右侧单元格(学术型/专业学位)去掉上边框横线
    On Error Resume Next
    Dim fr As Row
    Set fr = tbl.Rows(1)
    If fr.Cells.Count >= 2 Then
        fr.Cells(fr.Cells.Count).Borders(wdBorderTop).Visible = False
    End If
    On Error GoTo 0
End Sub

' 将"分类号"段末尾的段落标记替换为 2 个制表符，使下一行（密级）并入同一段落显示在同一行
Private Sub BlindMergeSecretLine(doc As Document, sec As Section)
    Dim para As Paragraph, brk As Range
    For Each para In sec.Range.Paragraphs
        If InStr(para.Range.Text, "分类号") > 0 Then
            Set brk = para.Range.Duplicate
            brk.Collapse wdCollapseEnd
            brk.MoveStart wdCharacter, -1
            If brk.Text = vbCr Then brk.Text = String(2, vbTab)
            Exit For
        End If
    Next para
End Sub

' 按标题(Title)查找并倒序删除文档中该标题的全部内容控件（删除前先解锁）
Private Sub BlindRemoveControlByTitle(doc As Document, ByVal title As String)
    Dim ccs As ContentControls
    Dim cc As ContentControl
    On Error Resume Next
    Set ccs = doc.SelectContentControlsByTitle(title)
    On Error GoTo 0
    If ccs Is Nothing Then Exit Sub
    Dim i As Long
    For i = ccs.Count To 1 Step -1
        Set cc = ccs.Item(i)
        On Error Resume Next
        cc.LockContents = False
        cc.LockContentControl = False
        cc.Delete
        On Error GoTo 0
    Next i
End Sub

' 在封面表格之前的区域查找标签文本 labelText，找到后删除从匹配位置到该段段末
' （不含段落标记）的内容；用于清除封面顶部"U D C"、"编"等标签
Private Sub BlindRemoveTopLabel(doc As Document, sec As Section, ByVal labelText As String)
    Dim scopeEnd As Long
    Dim t As Table
    On Error Resume Next
    Set t = sec.Range.Tables(1)
    On Error GoTo 0
    If t Is Nothing Then scopeEnd = sec.Range.End - 1 Else scopeEnd = t.Range.Start
    If scopeEnd <= sec.Range.Start Then Exit Sub

    Dim f As Range
    Set f = doc.Range(sec.Range.Start, scopeEnd)
    With f.Find
        .ClearFormatting
        .Text = labelText
        .Forward = True
        .Wrap = wdFindStop
        If .Execute Then
            Dim para As Paragraph
            Set para = f.Paragraphs(1)
            Dim delRng As Range
            Set delRng = doc.Range(f.Start, para.Range.End - 1)
            delRng.Delete
        End If
    End With
End Sub

' 去除文件名非法字符与控制字符（含内容控件尾部的 Chr(7)/Chr(13)），用 AscW 以保留中文
Private Function BlindSafeName(ByVal s As String) As String
    Dim i As Long, c As String, r As String, a As Long
    For i = 1 To Len(s)
        c = Mid(s, i, 1)
        a = AscW(c)
        If a < 32 Or a = 127 Then
            ' drop control char
        ElseIf InStr("\/:*?" & Chr(34) & "<>|", c) > 0 Then
            ' drop invalid filename char
        Else
            r = r & c
        End If
    Next i
    BlindSafeName = Trim(r)
End Function

'------------------------------------------------------------------------------
' 过程：BlindBuildDeclaration（重建盲审版声明页，第 2 节）
' 功能：解锁内容控件；删除前先抓取原 3 个标题（校名/原创性声明/版权使用授权书）
'       的样式与直接格式；清空本节（保留分节符）；写入 4 个标题并在两个声明标题下
'       各留 9 个空段；回填原标题格式（未抓到则居中加粗）；空段套用"论文正文"样式；
'       在两个声明标题下第 9 个空段（第 11、22 段）处插入 14.5cm 虚线用于签名。
'------------------------------------------------------------------------------
Private Sub BlindBuildDeclaration(sec As Section)
    gBlindStep = "声明页:解锁"
    BlindUnlockSection sec
    Dim doc As Document
    Set doc = sec.Range.Document

    ' 删除前抓取原四行标题的直接格式（字体名/字号/加粗/对齐，另带样式名作基底）
    ' 索引 0=成都信息工程大学 1=原创性声明 2=版权使用授权书
    Dim stName(2) As String, fName(2) As String
    Dim fSize(2) As Single, fBold(2) As Long, fAlign(2) As Long
    Dim got(2) As Boolean
    Dim p As Paragraph, t As String, idx As Long
    gBlindStep = "声明页:抓取"
    For Each p In sec.Range.Paragraphs
        t = BlindCellLabel(p.Range.Text)
        idx = -1
        If t = "成都信息工程大学" Then idx = 0
        If t = "硕士学位论文原创性声明" Then idx = 1
        If t = "硕士学位论文版权使用授权书" Then idx = 2
        If idx >= 0 Then
        If Not got(idx) Then
            On Error Resume Next
            stName(idx) = p.Style.NameLocal
            fName(idx) = p.Range.Font.Name
            fSize(idx) = p.Range.Font.Size
            fBold(idx) = p.Range.Font.Bold
            fAlign(idx) = p.Alignment
            On Error GoTo 0
            got(idx) = True
        End If
        End If
    Next p

    ' 删除原内容（保留分节符）
    gBlindStep = "声明页:删除"
    Dim rng As Range
    Set rng = sec.Range
    rng.End = rng.End - 1
    rng.Delete

    ' 写入 4 个标题；两个声明标题下各插入 9 个换行(空段)，横线落在第 9 个换行处
    gBlindStep = "声明页:写入"
    Set rng = sec.Range
    rng.Collapse wdCollapseStart
    rng.Text = "成都信息工程大学" & vbCr & _
               "硕士学位论文原创性声明" & vbCr & _
               String(9, 13) & _
               "成都信息工程大学" & vbCr & _
               "硕士学位论文版权使用授权书" & vbCr & _
               String(9, 13)

    Dim ps As Paragraphs
    Set ps = sec.Range.Paragraphs
    gBlindStep = "声明页:回填(" & ps.Count & "段)"

    ' 回填原格式（未抓到则退回居中加粗）
    BlindApplyTitleFmt ps.Item(1), doc, got(0), stName(0), fName(0), fSize(0), fBold(0), fAlign(0)
    BlindApplyTitleFmt ps.Item(2), doc, got(1), stName(1), fName(1), fSize(1), fBold(1), fAlign(1)
    If ps.Count >= 12 Then BlindApplyTitleFmt ps.Item(12), doc, got(0), stName(0), fName(0), fSize(0), fBold(0), fAlign(0)
    If ps.Count >= 13 Then BlindApplyTitleFmt ps.Item(13), doc, got(2), stName(2), fName(2), fSize(2), fBold(2), fAlign(2)

    ' 两个声明标题下的 9 个换行空段套用"论文正文"样式
    gBlindStep = "声明页:换行样式"
    Dim j As Long
    For j = 3 To 11
        If ps.Count >= j Then BlindApplyStyle ps.Item(j), doc, "论文正文"
    Next j
    For j = 14 To 22
        If ps.Count >= j Then BlindApplyStyle ps.Item(j), doc, "论文正文"
    Next j

    ' 在两个声明标题下的第 9 个换行处插入横线(14.5cm)
    gBlindStep = "声明页:虚线"
    If ps.Count >= 11 Then BlindInsertDashLine doc, ps.Item(11)
    If ps.Count >= 22 Then BlindInsertDashLine doc, ps.Item(22)
End Sub

' 回填原标题格式：先套样式名作基底，再覆盖字体名/字号/加粗/对齐；未抓到则退回居中加粗
Private Sub BlindApplyTitleFmt(p As Paragraph, doc As Document, ByVal captured As Boolean, _
        ByVal styleName As String, ByVal fontName As String, ByVal fontSize As Single, _
        ByVal fontBold As Long, ByVal align As Long)
    If Not captured Then
        BlindStyleCenterBold p
        Exit Sub
    End If
    If styleName <> "" Then
        On Error Resume Next
        p.Style = doc.Styles(styleName)
        On Error GoTo 0
    End If
    On Error Resume Next
    If fontName <> "" Then p.Range.Font.Name = fontName
    If fontSize > 0 Then p.Range.Font.Size = fontSize
    p.Range.Font.Bold = fontBold
    p.Alignment = align
    On Error GoTo 0
End Sub

' 兜底格式：段落居中并加粗
Private Sub BlindStyleCenterBold(p As Paragraph)
    On Error Resume Next
    p.Alignment = wdAlignParagraphCenter
    p.Range.Font.Bold = True
    On Error GoTo 0
End Sub

' 在段落起始处插入一条 14.5cm 居中虚线（0.75 磅、msoLineDash、
' 相对栏水平居中、相对段落垂直 0.2cm，并锁定锚点），用作声明页签名横线
Private Sub BlindInsertDashLine(doc As Document, p As Paragraph)
    Dim anchor As Range
    Set anchor = p.Range.Duplicate
    anchor.Collapse wdCollapseStart

    Dim w As Single
    w = CentimetersToPoints(14.5)

    Dim ln As Shape
    On Error Resume Next
    Set ln = doc.Shapes.AddLine(0, 0, w, 0, anchor)
    If ln Is Nothing Then Exit Sub
    ln.Line.Weight = 0.75
    ln.Line.ForeColor.RGB = RGB(0, 0, 0)
    ln.Line.DashStyle = msoLineDash
    ln.RelativeHorizontalPosition = wdRelativeHorizontalPositionColumn
    ln.RelativeVerticalPosition = wdRelativeVerticalPositionParagraph
    ln.Left = wdShapeCenter
    ln.Top = CentimetersToPoints(0.2)
    ln.Width = w
    ln.LockAnchor = True
    On Error GoTo 0
End Sub

'------------------------------------------------------------------------------
' 过程：BlindBuildAchievements（重建盲审版研究成果页，倒数第 2 节）
' 功能：解锁内容控件；保留首段标题（第 1 段），删除其后所有内容（保留分节符）；
'       写入"1、学术论文 / 2、科研项目 / 3、专利与获奖"三类占位（正文均为"（略）"）；
'       三个子标题套用 List Paragraph 样式并加粗，"（略）"套用"论文正文"样式。
'------------------------------------------------------------------------------
Private Sub BlindBuildAchievements(sec As Section)
    BlindUnlockSection sec
    Dim doc As Document
    Set doc = sec.Range.Document

    ' 保留标题段（第1段），删除其后所有内容（保留分节符）
    Dim titleEnd As Long
    titleEnd = sec.Range.Paragraphs(1).Range.End
    Dim rng As Range
    Set rng = doc.Range(titleEnd, sec.Range.End - 1)
    rng.Delete

    ' 写入盲审内容
    Set rng = doc.Range(titleEnd, titleEnd)
    rng.Text = "1、学术论文" & vbCr & "（略）" & vbCr & _
               "2、科研项目" & vbCr & "（略）" & vbCr & _
               "3、专利与获奖" & vbCr & "（略）"

    ' 设置样式：子标题加粗，（略）用论文正文
    Dim i As Long, p As Paragraph, pc As Long
    pc = sec.Range.Paragraphs.Count
    For i = 2 To pc
        Set p = sec.Range.Paragraphs(i)
        Select Case (i - 1)
            Case 1, 3, 5
                BlindApplyStyle p, doc, "List Paragraph"
                On Error Resume Next
                p.Range.Font.Bold = True
                On Error GoTo 0
            Case Else
                BlindApplyStyle p, doc, "论文正文"
        End Select
    Next i
End Sub

'------------------------------------------------------------------------------
' 过程：BlindBuildAcknowledgment（重建盲审版致谢页，最后一节）
' 功能：解锁内容控件；保留首段标题，其后内容替换为"（略）"并套用"论文正文"样式
'------------------------------------------------------------------------------
Private Sub BlindBuildAcknowledgment(sec As Section)
    BlindUnlockSection sec
    Dim doc As Document
    Set doc = sec.Range.Document

    Dim titleEnd As Long
    titleEnd = sec.Range.Paragraphs(1).Range.End
    Dim rng As Range
    Set rng = doc.Range(titleEnd, sec.Range.End - 1)
    rng.Delete

    Set rng = doc.Range(titleEnd, titleEnd)
    rng.Text = "（略）"

    If sec.Range.Paragraphs.Count >= 2 Then
        BlindApplyStyle sec.Range.Paragraphs(2), doc, "论文正文"
    End If
End Sub

'------------------------------------------------------------------------------
' 过程：BlindRefreshPagination（刷新盲审版分页与页脚域）
' 功能：重排分页并更新正文域与全部页眉页脚域；以首个"标题 1"段所在页为起始页
'       重算文档变量 BodyPageCount；最后刷新引用 BodyPageCount 的 DOCVARIABLE 域
'------------------------------------------------------------------------------
Private Sub BlindRefreshPagination(doc As Document)
    ' 更新正文与页眉页脚域，重算论文总页数（BodyPageCount）
    doc.Repaginate
    doc.Fields.Update

    Dim sec As Section
    Dim hf As HeaderFooter
    On Error Resume Next
    For Each sec In doc.Sections
        For Each hf In sec.Headers
            If hf.Exists Then hf.Range.Fields.Update
        Next hf
        For Each hf In sec.Footers
            If hf.Exists Then hf.Range.Fields.Update
        Next hf
    Next sec
    On Error GoTo 0

    ' 重算正文页数：从第一个“标题 1”段到文档末尾
    Dim startPage As Long
    Dim p As Paragraph
    startPage = 0
    For Each p In doc.Paragraphs
        If p.Style.NameLocal = "标题 1" Then
            startPage = p.Range.Information(wdActiveEndPageNumber)
            Exit For
        End If
    Next p
    Dim endPage As Long
    endPage = doc.Content.Information(wdNumberOfPagesInDocument)
    If startPage > 0 And endPage >= startPage Then
        On Error Resume Next
        doc.Variables("BodyPageCount").Value = endPage - startPage + 1
        On Error GoTo 0
    End If

    doc.Repaginate
    ' 刷新引用 BodyPageCount 的域
    Dim fld As Field
    For Each fld In doc.Fields
        If fld.Type = wdFieldDocVariable Then
            If InStr(1, fld.Code.Text, "BodyPageCount", vbTextCompare) > 0 Then fld.Update
        End If
    Next fld
End Sub

