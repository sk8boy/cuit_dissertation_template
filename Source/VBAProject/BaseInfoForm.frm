VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} BaseInfoForm 
   Caption         =   "论文基础信息"
   ClientHeight    =   6570
   ClientLeft      =   105
   ClientTop       =   450
   ClientWidth     =   8010
   OleObjectBlob   =   "BaseInfoForm.frx":0000
   StartUpPosition =   1  '所有者中心
End
Attribute VB_Name = "BaseInfoForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'==============================================================================
' 模块：BaseInfoForm（"论文基础信息" 输入窗体）
' 说明：由 Ribbon 按钮"论文基础信息"（CUITMacro.ShowInfoDialog_RibbonFun）打开。
'       窗体按内容控件的 Title 定位，读取并批量写入封面/摘要各处的基础信息
'       （中文题目、英文题目、姓名、学号、导师姓名/职称、其他导师等）；
'       盲审版文档没有个人信息控件，由 IsBlindVersion 识别后跳过相关字段。
'==============================================================================
'------------------------------------------------------------------------------
' 过程：OkBtn_Click（"确定"按钮）
' 功能：把各文本框内容 Trim 后写入对应标题的内容控件：
'   中文题目 → 论文中文题目 / 论文题目 / 摘要论文中文题目；
'   英文题目 → 论文英文题目 / 摘要论文英文题目；
'   姓名 → 学生姓名；学号 → 学生学号 / 编号；
'   第一导师姓名 → 第一导师姓名 / 指导老师；
'   第一导师职称、其他导师姓名、其他导师职称 → 同名控件。
'   全部写入包在一条自定义撤销记录"更新基础信息"中；完成后关闭窗体。
'------------------------------------------------------------------------------
Private Sub OkBtn_Click() ' 确定按钮
    Dim ur  As UndoRecord

    On Error GoTo ERROR_HANDLER
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "更新基础信息"

    titleCN = tbTitleCN.Value
    titleEN = tbTitleEN.Value
    studentName = tbName.Value
    studentNo = tbStudentNo.Value
    firstTeacherName = tbFirstTeacherName.Value
    firstTeacherTitle = tbFirstTeacherTitle.Value
    otherTeacherName = tbOtherTeacherName.Value
    otherTeacherTitle = tbOtherTeacherTitle.Value

    ' 中文题目同步写入封面"论文中文题目"、"论文题目"与摘要的"摘要论文中文题目"
    UpdateContentControl "论文中文题目", Trim(titleCN)
    UpdateContentControl "论文题目", Trim(titleCN)
    UpdateContentControl "摘要论文中文题目", Trim(titleCN)

    ' 英文题目同步写入封面与摘要的英文题目控件
    UpdateContentControl "论文英文题目", Trim(titleEN)
    UpdateContentControl "摘要论文英文题目", Trim(titleEN)


    ' 个人信息：按标题写入对应内容控件（盲审版缺少的控件在 UpdateContentControl 中静默跳过）
    UpdateContentControl "学生姓名", Trim(studentName)

    ' 学号同时写入"学生学号"与封面顶部"编号"控件
    UpdateContentControl "学生学号", Trim(studentNo)
    UpdateContentControl "编号", Trim(studentNo)

    ' 第一导师姓名同时写入"第一导师姓名"与"指导老师"控件
    UpdateContentControl "第一导师姓名", Trim(firstTeacherName)
    UpdateContentControl "指导老师", Trim(firstTeacherName)

    UpdateContentControl "第一导师职称", Trim(firstTeacherTitle)

    ' 其他导师姓名与职称写入对应控件
    UpdateContentControl "其他导师姓名", Trim(otherTeacherName)

    UpdateContentControl "其他导师职称", Trim(otherTeacherTitle)

    Unload Me ' 关闭窗体

    ur.EndCustomRecord
    Exit Sub

ERROR_HANDLER:
    If Err.Number = ERR_USRMSG Then
        MsgBox Err.Description, vbExclamation, C_TITLE
    ElseIf Err.Number <> ERR_CANCEL Then
        MsgBox "更新基础信息时发生错误: " & Err.Description, vbCritical, C_TITLE
    End If
    If Not (ur Is Nothing) Then ur.EndCustomRecord
End Sub

' 过程：CancelBtn_Click（"取消"按钮）——不写回任何内容，直接关闭窗体
Private Sub CancelBtn_Click() ' 取消按钮
    Unload Me
End Sub

' 按内容控件标题(Title)读取其文本，找不到控件时返回空串
Private Function GetContentControl(title As String) As String
    Dim cc As ContentControl
    
    ' 通过标题(Title)查找并更新内容控件
    On Error Resume Next
    Set cc = ActiveDocument.SelectContentControlsByTitle(title).item(1)
    If Not cc Is Nothing Then
        GetContentControl = cc.Range.text
    End If
    On Error GoTo 0
End Function

' 判断文档中是否存在指定标题(Title)的内容控件
Private Function ContentControlExists(title As String) As Boolean
    Dim ccs As ContentControls
    
    On Error Resume Next
    Set ccs = ActiveDocument.SelectContentControlsByTitle(title)
    If Not ccs Is Nothing Then
        ContentControlExists = (ccs.Count > 0)
    End If
    On Error GoTo 0
End Function

Private Function IsBlindVersion() As Boolean
    ' 封面没有"学生姓名"控件即为盲审版本
    IsBlindVersion = Not ContentControlExists("学生姓名")
End Function

' 按标题(Title)定位首个内容控件并写入 val：
' 写入前解锁 LockContents、写入后重新锁定；控件不存在时，
' 非盲审版弹窗提示，盲审版静默忽略（盲审版封面无个人信息控件）
Private Sub UpdateContentControl(title As String, val As String)
    Dim cc As ContentControl
    
    ' 通过标题(Title)查找并更新内容控件
    On Error Resume Next
    Set cc = ActiveDocument.SelectContentControlsByTitle(title).item(1)
    On Error GoTo 0
    
    If Not cc Is Nothing Then
        ' 或者使用以下方式设置纯文本内容控件的值
        cc.LockContents = False ' 先解锁(如果需要)
        cc.Range.text = val
        cc.LockContents = True ' 重新锁定(如果需要)
        
        'MsgBox "内容控件已更新!", vbInformation, C_TITLE
    ElseIf Not IsBlindVersion() Then
        ' 盲审版本中不存在的字段直接忽略，非盲审版本仍提示
        MsgBox "未找到指定标题的内容控件!", vbExclamation, C_TITLE
    End If
End Sub


' 遍历窗体上全部 TextBox：通过收紧控件高度使文字视觉上垂直居中，
' 同时保持文本框垂直中心不变（中心仍与左侧标签对齐）
Private Sub CenterTextBoxText()
    ' MSForms 文本框不支持内容垂直居中，通过收紧控件高度使文字在视觉上上下居中
    Dim ctrl As Object
    Const TEXTBOX_HEIGHT As Single = 15  ' 宋体 9pt 下文字上下居中时的文本框高度（磅）

    For Each ctrl In Me.Controls
        If TypeName(ctrl) = "TextBox" Then
            ' 保持文本框垂直中心不变，使文本框中心仍与左侧标签对齐
            ctrl.Top = ctrl.Top + (ctrl.Height - TEXTBOX_HEIGHT) / 2
            ctrl.Height = TEXTBOX_HEIGHT
        End If
    Next
End Sub


'------------------------------------------------------------------------------
' 过程：UserForm_Initialize（窗体初始化）
' 功能：从文档内容控件读取当前基础信息回填各文本框；读取值等于控件占位
'       标题文本时不回填；盲审版跳过个人信息字段；最后调用 CenterTextBoxText
'       调整文本框高度使文字垂直居中。
'------------------------------------------------------------------------------
Private Sub UserForm_Initialize()
    Dim isBlind As Boolean
    isBlind = IsBlindVersion()

    ' 题目在盲审版中也存在，始终读取回填
    titleCN = GetContentControl("论文中文题目")
    titleEN = GetContentControl("论文英文题目")

    If Not isBlind Then
        ' 仅非盲审版读取个人信息控件（盲审版封面已删除这些控件）
        studentName = GetContentControl("学生姓名")
        studentNo = GetContentControl("学生学号")
        firstTeacherName = GetContentControl("第一导师姓名")
        firstTeacherTitle = GetContentControl("第一导师职称")
        otherTeacherName = GetContentControl("其他导师姓名")
        otherTeacherTitle = GetContentControl("其他导师职称")
    End If
    
    ' 控件内容等于占位标题文本时不回填（视为未填写）
    If titleCN <> "论文中文题目" Then
        tbTitleCN.Value = titleCN
    End If
    
    ' 英文题目同样排除占位标题文本
    If titleEN <> "论文英文题目" Then
        tbTitleEN.Value = titleEN
    End If
    
    ' 盲审版本封面没有个人信息控件，跳过对应字段的初始化
    If Not isBlind Then
        If studentName <> "学生姓名" Then
            tbName.Value = studentName
        End If
        
        If studentNo <> "学号" Then
            tbStudentNo.Value = studentNo
        End If
        
        If firstTeacherName <> "导师姓名" Then
            tbFirstTeacherName.Value = firstTeacherName
        End If
        
        If firstTeacherTitle <> "职称" Then
            tbFirstTeacherTitle.Value = firstTeacherTitle
        End If
        
        If otherTeacherName <> "导师姓名" Then
            tbOtherTeacherName.Value = otherTeacherName
        End If
        
        If otherTeacherTitle <> "职称" Then
            tbOtherTeacherTitle.Value = otherTeacherTitle
        End If
    End If

    CenterTextBoxText
End Sub
