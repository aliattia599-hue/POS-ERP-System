' ================================================================================
' clsProduct - فئة الصنف/المنتج
' ================================================================================
' الوصف: كلاس يمثل المنتج ويحتوي على جميع بياناته والعمليات عليه
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-07
' ================================================================================

Option Explicit

' الخصائص الخاصة
Private m_lngProductID As Long
Private m_strBarcode As String
Private m_strProductName As String
Private m_strCategory As String
Private m_strUnit As String
Private m_dblBuyCost As Double
Private m_dblSellPrice As Double
Private m_intMinStock As Integer
Private m_intCurrentStock As Integer
Private m_lngSupplierID As Long

' ================================================================================
' الخصائص (Properties)
' ================================================================================

Public Property Get ProductID() As Long
    ProductID = m_lngProductID
End Property

Public Property Let ProductID(lngValue As Long)
    m_lngProductID = lngValue
End Property

Public Property Get Barcode() As String
    Barcode = m_strBarcode
End Property

Public Property Let Barcode(strValue As String)
    m_strBarcode = strValue
End Property

Public Property Get ProductName() As String
    ProductName = m_strProductName
End Property

Public Property Let ProductName(strValue As String)
    m_strProductName = strValue
End Property

Public Property Get Category() As String
    Category = m_strCategory
End Property

Public Property Let Category(strValue As String)
    m_strCategory = strValue
End Property

Public Property Get Unit() As String
    Unit = m_strUnit
End Property

Public Property Let Unit(strValue As String)
    m_strUnit = strValue
End Property

Public Property Get BuyCost() As Double
    BuyCost = m_dblBuyCost
End Property

Public Property Let BuyCost(dblValue As Double)
    m_dblBuyCost = dblValue
End Property

Public Property Get SellPrice() As Double
    SellPrice = m_dblSellPrice
End Property

Public Property Let SellPrice(dblValue As Double)
    m_dblSellPrice = dblValue
End Property

Public Property Get MinStock() As Integer
    MinStock = m_intMinStock
End Property

Public Property Let MinStock(intValue As Integer)
    m_intMinStock = intValue
End Property

Public Property Get CurrentStock() As Integer
    CurrentStock = m_intCurrentStock
End Property

Public Property Let CurrentStock(intValue As Integer)
    m_intCurrentStock = intValue
End Property

Public Property Get SupplierID() As Long
    SupplierID = m_lngSupplierID
End Property

Public Property Let SupplierID(lngValue As Long)
    m_lngSupplierID = lngValue
End Property

' ================================================================================
' الدوال العامة
' ================================================================================

'''
' GetProfit
' الوصف: حساب الربح لكل وحدة
' القيمة المرجعة: قيمة الربح
'''
Public Function GetProfit() As Double
    GetProfit = m_dblSellPrice - m_dblBuyCost
End Function

'''
' GetProfitMargin
' الوصف: حساب نسبة الربح
' القيمة المرجعة: نسبة الربح كنسبة مئوية
'''
Public Function GetProfitMargin() As Double
    If m_dblBuyCost = 0 Then
        GetProfitMargin = 0
    Else
        GetProfitMargin = (GetProfit() / m_dblBuyCost) * 100
    End If
End Function

'''
' IsLowStock
' الوصف: التحقق من أن المخزون منخفض
' القيمة المرجعة: True إذا كان المخزون أقل من الحد الأدنى
'''
Public Function IsLowStock() As Boolean
    IsLowStock = (m_intCurrentStock < m_intMinStock)
End Function

'''
' GetTotalValue
' الوصف: حساب القيمة الإجمالية للمخزون بسعر البيع
' القيمة المرجعة: القيمة الإجمالية
'''
Public Function GetTotalValue() As Double
    GetTotalValue = m_dblSellPrice * m_intCurrentStock
End Function

'''
' GetTotalCost
' الوصف: حساب تكلفة المخزون بسعر الشراء
' القيمة المرجعة: التكلفة الإجمالية
'''
Public Function GetTotalCost() As Double
    GetTotalCost = m_dblBuyCost * m_intCurrentStock
End Function

'''
' ValidateProduct
' الوصف: التحقق من صحة بيانات المنتج
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidateProduct() As String
    Dim strError As String
    
    strError = ""
    
    If Trim(m_strProductName) = "" Then
        strError = strError & "- يجب إدخال اسم الصنف" & vbCrLf
    End If
    
    If m_dblBuyCost < 0 Then
        strError = strError & "- سعر الشراء يجب أن يكون موجب" & vbCrLf
    End If
    
    If m_dblSellPrice < 0 Then
        strError = strError & "- سعر البيع يجب أن يكون موجب" & vbCrLf
    End If
    
    If m_dblSellPrice < m_dblBuyCost Then
        strError = strError & "- سعر البيع يجب أن يكون أكبر من أو يساوي سعر الشراء" & vbCrLf
    End If
    
    If strError = "" Then
        ValidateProduct = "OK"
    Else
        ValidateProduct = strError
    End If
End Function
End Module
