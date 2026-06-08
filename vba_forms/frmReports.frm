' ================================================================================
' frmReports - التقارير
' ================================================================================
' الوصف: واجهة إدارة التقارير
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "التقارير"
End Sub

'''
' cmdSalesReport_Click
'''
Private Sub cmdSalesReport_Click()
    If Not HasPermission("Reports", "Read") Then
        MsgBox "ليس لديك صلاحية لعرض التقارير", vbCritical
        Exit Sub
    End If
    
    ' عرض تقرير المبيعات
End Sub

'''
' cmdInventoryReport_Click
'''
Private Sub cmdInventoryReport_Click()
    ' عرض تقرير المخزون
End Sub

'''
' cmdProfitReport_Click
'''
Private Sub cmdProfitReport_Click()
    ' عرض تقرير الأرباح
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
