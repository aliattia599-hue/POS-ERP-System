' ================================================================================
' frmCustomers - إدارة العملاء
' ================================================================================
' الوصف: واجهة إدارة العملاء
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
' الوصف: تحميل نموذج إدارة العملاء
'''
Private Sub UserForm_Load()
    Me.Caption = "إدارة العملاء"
    Call RefreshCustomerList
End Sub

'''
' RefreshCustomerList
' الوصف: تحديث قائمة العملاء
'''
Private Sub RefreshCustomerList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    Set ws = ThisWorkbook.Sheets("Customers")
    lstCustomers.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstCustomers.AddItem ws.Cells(lng, 1).Value & vbTab & ws.Cells(lng, 2).Value & vbTab & ws.Cells(lng, 3).Value
    Next lng
End Sub

'''
' cmdAddCustomer_Click
' الوصف: إضافة عميل جديد
'''
Private Sub cmdAddCustomer_Click()
    Dim strError As String
    Dim ws As Worksheet
    Dim lngNewRow As Long
    
    ' التحقق من المدخلات
    strError = ValidateCustomer(txtCustomerName.Text, txtPhone.Text, txtEmail.Text)
    
    If strError <> "OK" Then
        MsgBox strError, vbExclamation
        Exit Sub
    End If
    
    Set ws = ThisWorkbook.Sheets("Customers")
    lngNewRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ' إضافة العميل
    With ws
        .Cells(lngNewRow, 1).Value = lngNewRow - 1
        .Cells(lngNewRow, 2).Value = txtCustomerName.Text
        .Cells(lngNewRow, 3).Value = txtPhone.Text
        .Cells(lngNewRow, 4).Value = txtEmail.Text
        .Cells(lngNewRow, 5).Value = txtAddress.Text
        .Cells(lngNewRow, 6).Value = txtCity.Text
        .Cells(lngNewRow, 8).Value = Val(txtCreditLimit.Text)
        .Cells(lngNewRow, 10).Value = Now()
    End With
    
    MsgBox "تم إضافة العميل بنجاح", vbInformation
    Call ClearForm
    Call RefreshCustomerList
End Sub

'''
' ClearForm
' الوصف: تنظيف الحقول
'''
Private Sub ClearForm()
    txtCustomerName.Text = ""
    txtPhone.Text = ""
    txtEmail.Text = ""
    txtAddress.Text = ""
    txtCity.Text = ""
    txtCreditLimit.Text = "0"
End Sub

'''
' cmdClose_Click
' الوصف: إغلاق النموذج
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
