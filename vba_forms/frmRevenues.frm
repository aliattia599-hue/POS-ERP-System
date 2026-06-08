' ================================================================================
' frmRevenues - الإيرادات
' ================================================================================
' الوصف: واجهة إدارة الإيرادات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "الإيرادات"
    Call RefreshRevenuesList
End Sub

'''
' RefreshRevenuesList
'''
Private Sub RefreshRevenuesList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    Set ws = ThisWorkbook.Sheets("Revenues")
    lstRevenues.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstRevenues.AddItem ws.Cells(lng, 2).Value & vbTab & ws.Cells(lng, 3).Value & vbTab & ws.Cells(lng, 4).Value
    Next lng
End Sub

'''
' cmdAddRevenue_Click
'''
Private Sub cmdAddRevenue_Click()
    Dim ws As Worksheet
    Dim lngNewRow As Long
    
    Set ws = ThisWorkbook.Sheets("Revenues")
    lngNewRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(lngNewRow, 1).Value = lngNewRow - 1
        .Cells(lngNewRow, 2).Value = Now()
        .Cells(lngNewRow, 3).Value = cmbCategory.Value
        .Cells(lngNewRow, 4).Value = txtDescription.Text
        .Cells(lngNewRow, 5).Value = Val(txtAmount.Text)
    End With
    
    MsgBox "تم إضافة الإيراد بنجاح", vbInformation
    Call RefreshRevenuesList
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
