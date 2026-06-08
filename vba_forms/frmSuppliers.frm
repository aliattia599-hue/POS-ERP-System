' ================================================================================
' frmSuppliers - إدارة الموردين
' ================================================================================
' الوصف: واجهة إدارة الموردين
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "إدارة الموردين"
    Call RefreshSupplierList
End Sub

'''
' RefreshSupplierList
'''
Private Sub RefreshSupplierList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    Set ws = ThisWorkbook.Sheets("Suppliers")
    lstSuppliers.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstSuppliers.AddItem ws.Cells(lng, 1).Value & vbTab & ws.Cells(lng, 2).Value
    Next lng
End Sub

'''
' cmdAddSupplier_Click
'''
Private Sub cmdAddSupplier_Click()
    Dim ws As Worksheet
    Dim lngNewRow As Long
    
    If Trim(txtSupplierName.Text) = "" Then
        MsgBox "يرجى إدخال اسم المورد", vbExclamation
        Exit Sub
    End If
    
    Set ws = ThisWorkbook.Sheets("Suppliers")
    lngNewRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(lngNewRow, 1).Value = lngNewRow - 1
        .Cells(lngNewRow, 2).Value = txtSupplierName.Text
        .Cells(lngNewRow, 3).Value = txtSupplierPhone.Text
        .Cells(lngNewRow, 4).Value = txtSupplierEmail.Text
    End With
    
    MsgBox "تم إضافة المورد بنجاح", vbInformation
    Call ClearForm
    Call RefreshSupplierList
End Sub

'''
' ClearForm
'''
Private Sub ClearForm()
    txtSupplierName.Text = ""
    txtSupplierPhone.Text = ""
    txtSupplierEmail.Text = ""
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
