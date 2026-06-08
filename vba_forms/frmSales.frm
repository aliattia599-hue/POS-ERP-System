' ================================================================================
' frmSales - المبيعات
' ================================================================================
' الوصف: واجهة إدارة المبيعات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "المبيعات"
    Call RefreshSalesList
End Sub

'''
' RefreshSalesList
'''
Private Sub RefreshSalesList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    Set ws = ThisWorkbook.Sheets("Sales")
    lstSales.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstSales.AddItem ws.Cells(lng, 2).Value & vbTab & ws.Cells(lng, 3).Value & vbTab & ws.Cells(lng, 7).Value
    Next lng
End Sub

'''
' cmdViewDetails_Click
'''
Private Sub cmdViewDetails_Click()
    If lstSales.ListIndex < 0 Then
        MsgBox "يرجى اختيار عملية بيع", vbExclamation
        Exit Sub
    End If
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
