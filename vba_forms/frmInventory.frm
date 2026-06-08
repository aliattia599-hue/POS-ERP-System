' ================================================================================
' frmInventory - الجرد
' ================================================================================
' الوصف: واجهة إدارة الجرد والمخزون
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "الجرد والمخزون"
    Call RefreshInventoryList
End Sub

'''
' RefreshInventoryList
'''
Private Sub RefreshInventoryList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    Set ws = ThisWorkbook.Sheets("Products")
    lstInventory.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstInventory.AddItem ws.Cells(lng, 3).Value & vbTab & ws.Cells(lng, 9).Value & vbTab & ws.Cells(lng, 8).Value
    Next lng
End Sub

'''
' cmdUpdateQuantity_Click
'''
Private Sub cmdUpdateQuantity_Click()
    If lstInventory.ListIndex < 0 Then
        MsgBox "يرجى اختيار صنف", vbExclamation
        Exit Sub
    End If
    
    ' منطق تحديث الكمية
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
