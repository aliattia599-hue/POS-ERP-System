' ================================================================================
' frmReturns - المرتجعات
' ================================================================================
' الوصف: واجهة إدارة المرتجعات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "المرتجعات"
End Sub

'''
' cmdNewReturn_Click
'''
Private Sub cmdNewReturn_Click()
    If Not HasPermission("Returns", "Create") Then
        MsgBox "ليس لديك صلاحية لإنشاء مرتجعات", vbCritical
        Exit Sub
    End If
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
