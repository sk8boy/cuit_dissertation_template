VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Option Explicit

'==============================================================================
' 模块：ThisDocument（论文模板文档模块）
' 说明：makeVBAProjectFile.py 构建时从本文件 Option Explicit 行起截取内容，
'       因此模块头注释放在 Option Explicit 之后；文件保持 GBK + CRLF 编码。
'==============================================================================
'------------------------------------------------------------------------------
' 过程：Document_Open（文档打开事件）
' 功能：文档打开时自动：1) 在自定义撤销记录中刷新全部 SEQ 域（图/表等序号）；
'       2) 标记文档为已保存，避免仅因更新域而在关闭时弹出保存提示；
'       3) 调用 RestorePageSetup 检查页面设置是否符合模板标准。
'------------------------------------------------------------------------------
Private Sub Document_Open()
    Dim ur  As UndoRecord
    Dim objField  As Field

    ' 容错：打开事件中的任何异常都不阻断文档打开
    On Error Resume Next
    Set ur = Application.UndoRecord
    ur.StartCustomRecord "更新所有序号"
    'Update fields
    ' 仅刷新 SEQ 域（题注序号），避免全量更新域拖慢打开速度
    For Each objField In ActiveDocument.Fields
       If objField.Type = wdFieldSequence Then
          objField.Update
       End If
    Next
    ur.EndCustomRecord
    'If no other change is made (except for updating the fields), allow closing without saving
    ' 仅因更新域产生的修改不算用户修改，关闭时不提示保存
    ActiveDocument.Saved = True
    'Check for standard page setup
    ' 检查页面设置（不符合模板标准时会询问是否恢复）
    RestorePageSetup
End Sub
