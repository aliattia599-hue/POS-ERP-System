' ================================================================================
' clsInvoice - فئة الفاتورة
' ================================================================================
' الوصف: كلاس يمثل الفاتورة ويحتوي على جميع بياناتها والعمليات عليها
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-07
' ================================================================================

Option Explicit

' الخصائص الخاصة
Private m_lngSaleID As Long
Private m_strInvoiceNumber As String
Private m_dtSaleDate As Date
Private m_lngCustomerID As Long
Private m_lngUserID As Long
Private m_dblTotalAmount As Double
Private m_dblDiscount As Double
Private m_dblDiscountPercent As Double
Private m_dblTax As Double
Private m_dblTaxPercent As Double
Private m_dblNetAmount As Double
Private m_dblPaidAmount As Double
Private m_dblRemainingAmount As Double
Private m_strPaymentMethod As String
Private m_strNotes As String
Private m_strStatus As String
Private m_colLineItems As Collection

' ================================================================================
' الخصائص (Properties)
' ================================================================================

Public Property Get SaleID() As Long
    SaleID = m_lngSaleID
End Property

Public Property Let SaleID(lngValue As Long)
    m_lngSaleID = lngValue
End Property

Public Property Get InvoiceNumber() As String
    InvoiceNumber = m_strInvoiceNumber
End Property

Public Property Let InvoiceNumber(strValue As String)
    m_strInvoiceNumber = strValue
End Property

Public Property Get SaleDate() As Date
    SaleDate = m_dtSaleDate
End Property

Public Property Let SaleDate(dtValue As Date)
    m_dtSaleDate = dtValue
End Property

Public Property Get CustomerID() As Long
    CustomerID = m_lngCustomerID
End Property

Public Property Let CustomerID(lngValue As Long)
    m_lngCustomerID = lngValue
End Property

Public Property Get UserID() As Long
    UserID = m_lngUserID
End Property

Public Property Let UserID(lngValue As Long)
    m_lngUserID = lngValue
End Property

Public Property Get TotalAmount() As Double
    TotalAmount = m_dblTotalAmount
End Property

Public Property Let TotalAmount(dblValue As Double)
    m_dblTotalAmount = dblValue
End Property

Public Property Get Discount() As Double
    Discount = m_dblDiscount
End Property

Public Property Let Discount(dblValue As Double)
    m_dblDiscount = dblValue
End Property

Public Property Get DiscountPercent() As Double
    DiscountPercent = m_dblDiscountPercent
End Property

Public Property Let DiscountPercent(dblValue As Double)
    m_dblDiscountPercent = dblValue
End Property

Public Property Get Tax() As Double
    Tax = m_dblTax
End Property

Public Property Let Tax(dblValue As Double)
    m_dblTax = dblValue
End Property

Public Property Get TaxPercent() As Double
    TaxPercent = m_dblTaxPercent
End Property

Public Property Let TaxPercent(dblValue As Double)
    m_dblTaxPercent = dblValue
End Property

Public Property Get NetAmount() As Double
    NetAmount = m_dblNetAmount
End Property

Public Property Let NetAmount(dblValue As Double)
    m_dblNetAmount = dblValue
End Property

Public Property Get PaidAmount() As Double
    PaidAmount = m_dblPaidAmount
End Property

Public Property Let PaidAmount(dblValue As Double)
    m_dblPaidAmount = dblValue
End Property

Public Property Get RemainingAmount() As Double
    RemainingAmount = m_dblRemainingAmount
End Property

Public Property Let RemainingAmount(dblValue As Double)
    m_dblRemainingAmount = dblValue
End Property

Public Property Get PaymentMethod() As String
    PaymentMethod = m_strPaymentMethod
End Property

Public Property Let PaymentMethod(strValue As String)
    m_strPaymentMethod = strValue
End Property

Public Property Get Notes() As String
    Notes = m_strNotes
End Property

Public Property Let Notes(strValue As String)
    m_strNotes = strValue
End Property

Public Property Get Status() As String
    Status = m_strStatus
End Property

Public Property Let Status(strValue As String)
    m_strStatus = strValue
End Property

' ================================================================================
' الدوال العامة
' ================================================================================

'''
' Class_Initialize
' الوصف: تهيئة الكلاس عند الإنشاء
'''
Private Sub Class_Initialize()
    Set m_colLineItems = New Collection
    m_dtSaleDate = Now()
    m_strStatus = "Completed"
    m_dblTotalAmount = 0
    m_dblDiscount = 0
    m_dblTax = 0
    m_dblNetAmount = 0
    m_dblPaidAmount = 0
    m_dblRemainingAmount = 0
End Sub

'''
' CalculateAmounts
' الوصف: حساب جميع المبالغ في الفاتورة
'''
Public Sub CalculateAmounts()
    ' حساب الإجمالي بعد الخصم
    Dim dblAfterDiscount As Double
    dblAfterDiscount = m_dblTotalAmount - m_dblDiscount
    
    ' حساب الضريبة على المبلغ بعد الخصم
    m_dblTax = dblAfterDiscount * (m_dblTaxPercent / 100)
    
    ' حساب الصافي
    m_dblNetAmount = dblAfterDiscount + m_dblTax
    
    ' حساب المتبقي
    m_dblRemainingAmount = m_dblNetAmount - m_dblPaidAmount
End Sub

'''
' ApplyDiscountPercent
' الوصف: تطبيق خصم بنسبة مئوية
' المعاملات:
'   dblPercent - النسبة
'''
Public Sub ApplyDiscountPercent(dblPercent As Double)
    If dblPercent >= 0 And dblPercent <= 100 Then
        m_dblDiscountPercent = dblPercent
        m_dblDiscount = m_dblTotalAmount * (dblPercent / 100)
    End If
End Sub

'''
' ApplyDiscountAmount
' الوصف: تطبيق خصم بقيمة محددة
' المعاملات:
'   dblAmount - المبلغ
'''
Public Sub ApplyDiscountAmount(dblAmount As Double)
    If dblAmount >= 0 And dblAmount <= m_dblTotalAmount Then
        m_dblDiscount = dblAmount
        m_dblDiscountPercent = (dblAmount / m_dblTotalAmount) * 100
    End If
End Sub

'''
' ApplyTaxPercent
' الوصف: تطبيق ضريبة
' المعاملات:
'   dblPercent - النسبة
'''
Public Sub ApplyTaxPercent(dblPercent As Double)
    If dblPercent >= 0 Then
        m_dblTaxPercent = dblPercent
    End If
End Sub

'''
' IsPaid
' الوصف: التحقق من أن الفاتورة مدفوعة بالكامل
' القيمة المرجعة: True إذا كانت الفاتورة مدفوعة
'''
Public Function IsPaid() As Boolean
    IsPaid = (m_dblRemainingAmount <= 0)
End Function

'''
' GetPaymentStatus
' الوصف: الحصول على حالة الدفع
' القيمة المرجعة: حالة الدفع (مدفوعة، جزئية، قيد الانتظار)
'''
Public Function GetPaymentStatus() As String
    If IsPaid() Then
        GetPaymentStatus = "مدفوعة بالكامل"
    ElseIf m_dblPaidAmount = 0 Then
        GetPaymentStatus = "قيد الانتظار"
    Else
        GetPaymentStatus = "مدفوعة جزئياً"
    End If
End Function

'''
' ValidateInvoice
' الوصف: التحقق من صحة الفاتورة
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidateInvoice() As String
    Dim strError As String
    
    strError = ""
    
    If m_dblTotalAmount <= 0 Then
        strError = strError & "- الإجمالي يجب أن يكون أكبر من صفر" & vbCrLf
    End If
    
    If m_dblPaidAmount < 0 Then
        strError = strError & "- المبلغ المدفوع يجب أن يكون موجب" & vbCrLf
    End If
    
    If m_dblPaidAmount > m_dblNetAmount Then
        strError = strError & "- المبلغ المدفوع لا يمكن أن يكون أكبر من الإجمالي" & vbCrLf
    End If
    
    If strError = "" Then
        ValidateInvoice = "OK"
    Else
        ValidateInvoice = strError
    End If
End Function
End Module
