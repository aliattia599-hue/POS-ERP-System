' ================================================================================
' frmPurchases - المشتريات
' ================================================================================
' الوصف: واجهة إدارة المشتريات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "المشتريات"
    Call RefreshPurchaseList
End Sub

'''
' RefreshPurchaseList
'''
Private Sub RefreshPurchaseList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    Set ws = ThisWorkbook.Sheets("Purchases")
    lstPurchases.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstPurchases.AddItem ws.Cells(lng, 2).Value & vbTab & ws.Cells(lng, 3).Value & vbTab & ws.Cells(lng, 7).Value
    Next lng
End Sub

'''
' cmdNewPurchase_Click
'''
Private Sub cmdNewPurchase_Click()
    If Not HasPermission("Purchases", "Create") Then
        MsgBox "ليس لديك صلاحية لإنشاء مشتريات", vbCritical
        Exit Sub
    End If
    
    ' إضافة منطق إنشاء مشتراة جديدة
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
