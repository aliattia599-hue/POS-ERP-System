' ================================================================================
' frmExpenses - المصروفات
' ================================================================================
' الوصف: واجهة إدارة المصروفات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "المصروفات"
    Call RefreshExpensesList
End Sub

'''
' RefreshExpensesList
'''
Private Sub RefreshExpensesList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    Set ws = ThisWorkbook.Sheets("Expenses")
    lstExpenses.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstExpenses.AddItem ws.Cells(lng, 2).Value & vbTab & ws.Cells(lng, 3).Value & vbTab & ws.Cells(lng, 4).Value
    Next lng
End Sub

'''
' cmdAddExpense_Click
'''
Private Sub cmdAddExpense_Click()
    Dim ws As Worksheet
    Dim lngNewRow As Long
    
    If Not HasPermission("Expenses", "Create") Then
        MsgBox "ليس لديك صلاحية لإضافة مصروفات", vbCritical
        Exit Sub
    End If
    
    Set ws = ThisWorkbook.Sheets("Expenses")
    lngNewRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(lngNewRow, 1).Value = lngNewRow - 1
        .Cells(lngNewRow, 2).Value = Now()
        .Cells(lngNewRow, 3).Value = cmbCategory.Value
        .Cells(lngNewRow, 4).Value = txtDescription.Text
        .Cells(lngNewRow, 5).Value = Val(txtAmount.Text)
    End With
    
    MsgBox "تم إضافة المصروف بنجاح", vbInformation
    Call RefreshExpensesList
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
