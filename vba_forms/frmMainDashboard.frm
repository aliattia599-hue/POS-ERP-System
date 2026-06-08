' ================================================================================
' frmMainDashboard - لوحة التحكم الرئيسية
' ================================================================================
' الوصف: الشاشة الرئيسية التي تعرض الإحصائيات والخيارات الرئيسية
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
' الوصف: تحميل البيانات عند فتح الشاشة
'''
Private Sub UserForm_Load()
    Me.Caption = "لوحة التحكم - " & GetCurrentUser()
    Call RefreshDashboard
End Sub

'''
' RefreshDashboard
' الوصف: تحديث بيانات لوحة التحكم
'''
Private Sub RefreshDashboard()
    Dim ws As Worksheet
    Dim dblDailySales As Double
    Dim dblTodayProfit As Double
    
    On Error Resume Next
    
    Set ws = ThisWorkbook.Sheets("Sales")
    
    ' حساب المبيعات اليومية
    dblDailySales = Application.WorksheetFunction.SumIf(ws.Range("B:B"), Int(Now()), ws.Range("G:G"))
    
    ' عرض البيانات في التسميات
    lblDailySales.Caption = Format(dblDailySales, "#,##0.00") & " ج.م"
    lblTotalProfit.Caption = Format(dblTodayProfit, "#,##0.00") & " ج.م"
    lblCurrentTime.Caption = Format(Now(), "DD/MM/YYYY HH:MM:SS")
End Sub

'''
' cmdPOS_Click
' الوصف: فتح نقطة البيع
'''
Private Sub cmdPOS_Click()
    If HasPermission("Sales", "Create") Then
        frmPOS.Show
    Else
        MsgBox "ليس لديك صلاحية للدخول إلى نقطة البيع", vbCritical
    End If
End Sub

'''
' cmdProducts_Click
' الوصف: فتح إدارة الأصناف
'''
Private Sub cmdProducts_Click()
    If HasPermission("Products", "Edit") Then
        frmProducts.Show
    Else
        MsgBox "ليس لديك صلاحية لإدارة الأصناف", vbCritical
    End If
End Sub

'''
' cmdCustomers_Click
' الوصف: فتح إدارة العملاء
'''
Private Sub cmdCustomers_Click()
    frmCustomers.Show
End Sub

'''
' cmdReports_Click
' الوصف: فتح التقارير
'''
Private Sub cmdReports_Click()
    If HasPermission("Reports", "Read") Then
        frmReports.Show
    Else
        MsgBox "ليس لديك صلاحية لعرض التقارير", vbCritical
    End If
End Sub

'''
' cmdSettings_Click
' الوصف: فتح الإعدادات
'''
Private Sub cmdSettings_Click()
    If IsAdmin() Then
        frmSettings.Show
    Else
        MsgBox "الإعدادات متاحة فقط للمديرين", vbCritical
    End If
End Sub

'''
' cmdLogout_Click
' الوصف: تسجيل الخروج
'''
Private Sub cmdLogout_Click()
    If MsgBox("هل تريد تسجيل الخروج؟", vbQuestion + vbYesNo) = vbYes Then
        Call EndSession
        Unload Me
        frmLogin.Show
    End If
End Sub
