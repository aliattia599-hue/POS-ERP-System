' ================================================================================
' frmProducts - إدارة الأصناف
' ================================================================================
' الوصف: واجهة إدارة الأصناف والمنتجات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

Private objCurrentProduct As clsProduct
Private blnEditMode As Boolean

'''
' UserForm_Load
' الوصف: تحميل نموذج إدارة الأصناف
'''
Private Sub UserForm_Load()
    Me.Caption = "إدارة الأصناف"
    Call RefreshProductList
End Sub

'''
' RefreshProductList
' الوصف: تحديث قائمة الأصناف
'''
Private Sub RefreshProductList()
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    On Error Resume Next
    
    Set ws = ThisWorkbook.Sheets("Products")
    lstProducts.Clear
    
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        lstProducts.AddItem ws.Cells(lng, 1).Value & vbTab & ws.Cells(lng, 3).Value & vbTab & ws.Cells(lng, 7).Value & vbTab & ws.Cells(lng, 9).Value
    Next lng
End Sub

'''
' cmdAddProduct_Click
' الوصف: إضافة صنف جديد
'''
Private Sub cmdAddProduct_Click()
    Dim strError As String
    
    ' التحقق من المدخلات
    strError = ValidateProduct(txtProductName.Text, Val(txtBuyCost.Text), _
                               Val(txtSellPrice.Text), Val(txtMinStock.Text))
    
    If strError <> "OK" Then
        MsgBox strError, vbExclamation
        Exit Sub
    End If
    
    ' إنشاء كائن جديد
    Set objCurrentProduct = New clsProduct
    With objCurrentProduct
        .ProductID = GetLastProductID()
        .Barcode = txtBarcode.Text
        .ProductName = txtProductName.Text
        .Category = cmbCategory.Value
        .Unit = cmbUnit.Value
        .BuyCost = Val(txtBuyCost.Text)
        .SellPrice = Val(txtSellPrice.Text)
        .MinStock = Val(txtMinStock.Text)
        .CurrentStock = Val(txtCurrentStock.Text)
        .SupplierID = Val(cmbSupplier.Value)
    End With
    
    ' حفظ المنتج
    If AddProduct(objCurrentProduct) Then
        MsgBox "تم إضافة الصنف بنجاح", vbInformation
        Call ClearForm
        Call RefreshProductList
    Else
        MsgBox "حدث خطأ في إضافة الصنف", vbCritical
    End If
End Sub

'''
' cmdEditProduct_Click
' الوصف: تعديل الصنف المختار
'''
Private Sub cmdEditProduct_Click()
    If lstProducts.ListIndex < 0 Then
        MsgBox "يرجى اختيار صنف", vbExclamation
        Exit Sub
    End If
    
    ' التحقق من الصلاحيات
    If Not HasPermission("Products", "Edit") Then
        MsgBox "ليس لديك صلاحية لتعديل الأصناف", vbCritical
        Exit Sub
    End If
    
    blnEditMode = True
    ' يمكن إضافة منطق التعديل هنا
End Sub

'''
' ClearForm
' الوصف: تنظيف الحقول
'''
Private Sub ClearForm()
    txtProductName.Text = ""
    txtBarcode.Text = ""
    txtBuyCost.Text = ""
    txtSellPrice.Text = ""
    txtMinStock.Text = ""
    txtCurrentStock.Text = "0"
    cmbCategory.ListIndex = 0
    cmbUnit.ListIndex = 0
End Sub

'''
' cmdClose_Click
' الوصف: إغلاق النموذج
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
