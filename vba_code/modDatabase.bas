' ================================================================================
' modDatabase - إدارة قاعدة البيانات
' ================================================================================
' الوصف: وحدة شاملة لإدارة جميع عمليات قاعدة البيانات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-07
' ================================================================================

Option Explicit

' ثوابت الجداول
Private Const SHEET_PRODUCTS As String = "Products"
Private Const SHEET_CUSTOMERS As String = "Customers"
Private Const SHEET_SUPPLIERS As String = "Suppliers"
Private Const SHEET_USERS As String = "Users"
Private Const SHEET_SALES As String = "Sales"
Private Const SHEET_SALES_DETAILS As String = "Sales_Details"
Private Const SHEET_PURCHASES As String = "Purchases"
Private Const SHEET_PURCHASES_DETAILS As String = "Purchases_Details"
Private Const SHEET_LOGS As String = "Logs"

' ================================================================================
' دوال إدارة المنتجات
' ================================================================================

'''
' GetProductByID
' الوصف: الحصول على بيانات المنتج من خلال معرفه
' المعاملات:
'   lngProductID - معرف المنتج
' القيمة المرجعة: كائن clsProduct أو Nothing
'''
Public Function GetProductByID(lngProductID As Long) As clsProduct
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    Dim objProduct As clsProduct
    
    On Error GoTo ErrorHandler
    
    ' اختيار جدول الأصناف
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' البحث عن المنتج
    For lng = 2 To lngLastRow
        If ws.Cells(lng, 1).Value = lngProductID Then
            ' إنشاء كائن جديد وملء البيانات
            Set objProduct = New clsProduct
            With objProduct
                .ProductID = ws.Cells(lng, 1).Value
                .Barcode = ws.Cells(lng, 2).Value
                .ProductName = ws.Cells(lng, 3).Value
                .Category = ws.Cells(lng, 4).Value
                .Unit = ws.Cells(lng, 5).Value
                .BuyCost = ws.Cells(lng, 6).Value
                .SellPrice = ws.Cells(lng, 7).Value
                .MinStock = ws.Cells(lng, 8).Value
                .CurrentStock = ws.Cells(lng, 9).Value
                .SupplierID = ws.Cells(lng, 10).Value
            End With
            Set GetProductByID = objProduct
            Exit Function
        End If
    Next lng
    
    ' لم يتم العثور على المنتج
    Set GetProductByID = Nothing
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في الحصول على بيانات المنتج: " & Err.Description, vbCritical
    Set GetProductByID = Nothing
End Function

'''
' GetProductByBarcode
' الوصف: الحصول على بيانات المنتج من خلال الباركود
' المعاملات:
'   strBarcode - رمز الباركود
' القيمة المرجعة: معرف المنتج أو 0
'''
Public Function GetProductByBarcode(strBarcode As String) As Long
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        If CStr(ws.Cells(lng, 2).Value) = strBarcode Then
            GetProductByBarcode = ws.Cells(lng, 1).Value
            Exit Function
        End If
    Next lng
    
    GetProductByBarcode = 0
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في البحث عن الباركود: " & Err.Description, vbCritical
    GetProductByBarcode = 0
End Function

'''
' AddProduct
' الوصف: إضافة منتج جديد إلى قاعدة البيانات
' المعاملات:
'   objProduct - كائن clsProduct يحتوي على بيانات المنتج
' القيمة المرجعة: True إذا نجحت العملية، False وإلا
'''
Public Function AddProduct(objProduct As clsProduct) As Boolean
    Dim ws As Worksheet
    Dim lngNewRow As Long
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    
    ' الصف الجديد
    lngNewRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ' إدراج البيانات
    With ws
        .Cells(lngNewRow, 1).Value = objProduct.ProductID
        .Cells(lngNewRow, 2).Value = objProduct.Barcode
        .Cells(lngNewRow, 3).Value = objProduct.ProductName
        .Cells(lngNewRow, 4).Value = objProduct.Category
        .Cells(lngNewRow, 5).Value = objProduct.Unit
        .Cells(lngNewRow, 6).Value = objProduct.BuyCost
        .Cells(lngNewRow, 7).Value = objProduct.SellPrice
        .Cells(lngNewRow, 8).Value = objProduct.MinStock
        .Cells(lngNewRow, 9).Value = objProduct.CurrentStock
        .Cells(lngNewRow, 10).Value = objProduct.SupplierID
    End With
    
    ' تسجيل العملية
    LogOperation "AddProduct", SHEET_PRODUCTS, objProduct.ProductID, "", objProduct.ProductName
    
    AddProduct = True
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في إضافة المنتج: " & Err.Description, vbCritical
    AddProduct = False
End Function

'''
' UpdateProduct
' الوصف: تحديث بيانات منتج موجود
' المعاملات:
'   objProduct - كائن clsProduct يحتوي على البيانات الجديدة
' القيمة المرجعة: True إذا نجحت العملية، False وإلا
'''
Public Function UpdateProduct(objProduct As clsProduct) As Boolean
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' البحث عن المنتج وتحديثه
    For lng = 2 To lngLastRow
        If ws.Cells(lng, 1).Value = objProduct.ProductID Then
            With ws
                .Cells(lng, 2).Value = objProduct.Barcode
                .Cells(lng, 3).Value = objProduct.ProductName
                .Cells(lng, 4).Value = objProduct.Category
                .Cells(lng, 5).Value = objProduct.Unit
                .Cells(lng, 6).Value = objProduct.BuyCost
                .Cells(lng, 7).Value = objProduct.SellPrice
                .Cells(lng, 8).Value = objProduct.MinStock
                .Cells(lng, 9).Value = objProduct.CurrentStock
                .Cells(lng, 10).Value = objProduct.SupplierID
            End With
            
            ' تسجيل العملية
            LogOperation "UpdateProduct", SHEET_PRODUCTS, objProduct.ProductID, "", objProduct.ProductName
            
            UpdateProduct = True
            Exit Function
        End If
    Next lng
    
    UpdateProduct = False
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في تحديث المنتج: " & Err.Description, vbCritical
    UpdateProduct = False
End Function

'''
' UpdateProductStock
' الوصف: تحديث كمية المنتج في المخزون
' المعاملات:
'   lngProductID - معرف المنتج
'   intNewQuantity - الكمية الجديدة
' القيمة المرجعة: True إذا نجحت العملية
'''
Public Function UpdateProductStock(lngProductID As Long, intNewQuantity As Integer) As Boolean
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    Dim intOldQuantity As Integer
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        If ws.Cells(lng, 1).Value = lngProductID Then
            intOldQuantity = ws.Cells(lng, 9).Value
            ws.Cells(lng, 9).Value = intNewQuantity
            
            ' تسجيل العملية
            LogOperation "UpdateStock", SHEET_PRODUCTS, lngProductID, intOldQuantity, intNewQuantity
            
            UpdateProductStock = True
            Exit Function
        End If
    Next lng
    
    UpdateProductStock = False
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في تحديث المخزون: " & Err.Description, vbCritical
    UpdateProductStock = False
End Function

' ================================================================================
' دوال إدارة العملاء
' ================================================================================

'''
' GetCustomerByID
' الوصف: الحصول على بيانات العميل
' المعاملات:
'   lngCustomerID - معرف العميل
' القيمة المرجعة: كائن clsCustomer أو Nothing
'''
Public Function GetCustomerByID(lngCustomerID As Long) As Object
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_CUSTOMERS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    For lng = 2 To lngLastRow
        If ws.Cells(lng, 1).Value = lngCustomerID Then
            ' إنشاء كائن جديد وملء البيانات
            Dim objCustomer As Object
            Set objCustomer = CreateObject("Scripting.Dictionary")
            objCustomer("CustomerID") = ws.Cells(lng, 1).Value
            objCustomer("CustomerName") = ws.Cells(lng, 2).Value
            objCustomer("Phone") = ws.Cells(lng, 3).Value
            objCustomer("Email") = ws.Cells(lng, 4).Value
            objCustomer("Address") = ws.Cells(lng, 5).Value
            objCustomer("CreditLimit") = ws.Cells(lng, 8).Value
            objCustomer("BalanceDue") = ws.Cells(lng, 9).Value
            Set GetCustomerByID = objCustomer
            Exit Function
        End If
    Next lng
    
    Set GetCustomerByID = Nothing
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في الحصول على بيانات العميل: " & Err.Description, vbCritical
    Set GetCustomerByID = Nothing
End Function

'''
' GetLastProductID
' الوصف: الحصول على آخر معرف منتج
' القيمة المرجعة: آخر معرف + 1
'''
Public Function GetLastProductID() As Long
    Dim ws As Worksheet
    Dim lngLastRow As Long
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    If lngLastRow > 1 Then
        GetLastProductID = ws.Cells(lngLastRow, 1).Value + 1
    Else
        GetLastProductID = 1
    End If
    
    Exit Function
    
ErrorHandler:
    GetLastProductID = 1
End Function

' ================================================================================
' دوال السجلات
' ================================================================================

'''
' LogOperation
' الوصف: تسجيل العمليات المختلفة في سجل النظام
' المعاملات:
'   strAction - اسم العملية
'   strModule - الوحدة/الجدول
'   lngTargetID - معرف الهدف
'   varOldValue - القيمة القديمة
'   varNewValue - القيمة الجديدة
'''
Public Sub LogOperation(strAction As String, strModule As String, lngTargetID As Long, _
                        varOldValue As Variant, varNewValue As Variant)
    Dim ws As Worksheet
    Dim lngNewRow As Long
    Dim objUser As clsUser
    
    On Error Resume Next
    
    Set ws = ThisWorkbook.Sheets(SHEET_LOGS)
    lngNewRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    
    ' إدراج السجل
    With ws
        .Cells(lngNewRow, 1).Value = Now() ' التاريخ والوقت
        .Cells(lngNewRow, 2).Value = ThisWorkbook.ActiveSheet.Name ' المستخدم الحالي (يمكن تحسينه)
        .Cells(lngNewRow, 3).Value = strAction
        .Cells(lngNewRow, 4).Value = strModule
        .Cells(lngNewRow, 5).Value = lngTargetID
        .Cells(lngNewRow, 6).Value = varOldValue
        .Cells(lngNewRow, 7).Value = varNewValue
        .Cells(lngNewRow, 8).Value = "Success"
    End With
End Sub

'''
' GetProductCount
' الوصف: الحصول على عدد المنتجات
' القيمة المرجعة: عدد المنتجات
'''
Public Function GetProductCount() As Long
    Dim ws As Worksheet
    Dim lngLastRow As Long
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    GetProductCount = lngLastRow - 1 ' طرح صف الرأس
    
    Exit Function
    
ErrorHandler:
    GetProductCount = 0
End Function

'''
' SearchProducts
' الوصف: البحث عن المنتجات حسب المعيار
' المعاملات:
'   strSearchTerm - مصطلح البحث
'   strFieldType - نوع الحقل (Name, Barcode, Category)
' القيمة المرجعة: مصفوفة بنتائج البحث
'''
Public Function SearchProducts(strSearchTerm As String, strFieldType As String) As Variant
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    Dim arrResults() As Variant
    Dim lngCount As Long
    Dim intFieldIndex As Integer
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets(SHEET_PRODUCTS)
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    
    ' تحديد رقم العمود حسب نوع الحقل
    Select Case strFieldType
        Case "Name": intFieldIndex = 3
        Case "Barcode": intFieldIndex = 2
        Case "Category": intFieldIndex = 4
        Case Else: intFieldIndex = 3
    End Select
    
    ReDim arrResults(0)
    lngCount = 0
    
    ' البحث
    For lng = 2 To lngLastRow
        If InStr(1, CStr(ws.Cells(lng, intFieldIndex).Value), strSearchTerm, vbTextCompare) > 0 Then
            If lngCount = 0 Then
                ReDim arrResults(0)
            Else
                ReDim Preserve arrResults(lngCount)
            End If
            arrResults(lngCount) = ws.Cells(lng, 1).Value
            lngCount = lngCount + 1
        End If
    Next lng
    
    SearchProducts = arrResults
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في البحث: " & Err.Description, vbCritical
    SearchProducts = Array()
End Function
End Module
