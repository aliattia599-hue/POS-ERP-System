' ================================================================================
' frmPOS - نقطة البيع
' ================================================================================
' الوصف: واجهة نقطة البيع الرئيسية لإنشاء الفواتير
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

Private objCurrentInvoice As clsInvoice

'''
' UserForm_Load
' الوصف: تحميل نموذج نقطة البيع
'''
Private Sub UserForm_Load()
    Me.Caption = "نقطة البيع"
    Set objCurrentInvoice = New clsInvoice
    objCurrentInvoice.InvoiceNumber = GenerateInvoiceNumber()
    objCurrentInvoice.SaleDate = Now()
    
    ' تحميل البيانات
    Call RefreshInvoice
End Sub

'''
' GenerateInvoiceNumber
' الوصف: توليد رقم فاتورة جديد
'''
Private Function GenerateInvoiceNumber() As String
    Dim ws As Worksheet
    Dim lngLastRow As Long
    Dim lngLastInvoiceNum As Long
    
    Set ws = ThisWorkbook.Sheets("Sales")
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    If lngLastRow > 1 Then
        lngLastInvoiceNum = Val(Right(ws.Cells(lngLastRow, 2).Value, 6))
    Else
        lngLastInvoiceNum = 0
    End If
    
    GenerateInvoiceNumber = "INV-" & Format(Now(), "YYYYMMDD") & "-" & Format(lngLastInvoiceNum + 1, "000000")
End Function

'''
' cmdAddProduct_Click
' الوصف: إضافة منتج إلى السلة
'''
Private Sub cmdAddProduct_Click()
    Dim strSearchTerm As String
    Dim lngProductID As Long
    Dim objProduct As clsProduct
    Dim intQuantity As Integer
    
    On Error GoTo ErrorHandler
    
    strSearchTerm = Trim(txtSearch.Text)
    
    If strSearchTerm = "" Then
        MsgBox "يرجى إدخال اسم أو باركود الصنف", vbExclamation
        Exit Sub
    End If
    
    ' البحث عن المنتج
    lngProductID = GetProductByBarcode(strSearchTerm)
    
    If lngProductID = 0 Then
        MsgBox "لم يتم العثور على الصنف", vbCritical
        Exit Sub
    End If
    
    Set objProduct = GetProductByID(lngProductID)
    
    If objProduct Is Nothing Then
        MsgBox "خطأ في تحميل بيانات الصنف", vbCritical
        Exit Sub
    End If
    
    ' الحصول على الكمية
    intQuantity = Val(txtQuantity.Text)
    
    If intQuantity <= 0 Then
        intQuantity = 1
    End If
    
    ' إضافة إلى الفاتورة
    With objCurrentInvoice
        .TotalAmount = .TotalAmount + (objProduct.SellPrice * intQuantity)
    End With
    
    ' إضافة إلى الجدول
    Dim lngLastRow As Long
    lngLastRow = lstLineItems.ListCount
    lstLineItems.AddItem objProduct.ProductName & vbTab & intQuantity & vbTab & objProduct.SellPrice & vbTab & (objProduct.SellPrice * intQuantity)
    
    ' تحديث واجهة المستخدم
    txtSearch.Text = ""
    txtQuantity.Text = "1"
    Call RefreshInvoice
    
    Exit Sub
    
ErrorHandler:
    MsgBox "خطأ في إضافة الصنف: " & Err.Description, vbCritical
End Sub

'''
' RefreshInvoice
' الوصف: تحديث بيانات الفاتورة
'''
Private Sub RefreshInvoice()
    With objCurrentInvoice
        lblInvoiceNumber.Caption = .InvoiceNumber
        lblInvoiceDate.Caption = Format(.SaleDate, "DD/MM/YYYY HH:MM:SS")
        lblTotalAmount.Caption = Format(.TotalAmount, "#,##0.00")
        lblNetAmount.Caption = Format(.NetAmount, "#,##0.00")
    End With
End Sub

'''
' cmdSaveInvoice_Click
' الوصف: حفظ الفاتورة
'''
Private Sub cmdSaveInvoice_Click()
    If objCurrentInvoice.TotalAmount <= 0 Then
        MsgBox "الفاتورة فارغة", vbExclamation
        Exit Sub
    End If
    
    objCurrentInvoice.UserID = 1 ' يجب الحصول على معرف المستخدم الحالي
    objCurrentInvoice.Status = "Completed"
    
    ' حفظ الفاتورة
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Sheets("Sales")
    Dim lngNewRow As Long
    lngNewRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    With ws
        .Cells(lngNewRow, 1).Value = objCurrentInvoice.SaleID
        .Cells(lngNewRow, 2).Value = objCurrentInvoice.InvoiceNumber
        .Cells(lngNewRow, 3).Value = objCurrentInvoice.SaleDate
        .Cells(lngNewRow, 7).Value = objCurrentInvoice.NetAmount
        .Cells(lngNewRow, 10).Value = objCurrentInvoice.PaymentMethod
    End With
    
    MsgBox "تم حفظ الفاتورة بنجاح", vbInformation
    Call cmdClearInvoice_Click
End Sub

'''
' cmdClearInvoice_Click
' الوصف: حذف محتويات الفاتورة
'''
Private Sub cmdClearInvoice_Click()
    lstLineItems.Clear
    txtSearch.Text = ""
    txtQuantity.Text = "1"
    Set objCurrentInvoice = New clsInvoice
    objCurrentInvoice.InvoiceNumber = GenerateInvoiceNumber()
    Call RefreshInvoice
End Sub

'''
' cmdClose_Click
' الوصف: إغلاق النموذج
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
