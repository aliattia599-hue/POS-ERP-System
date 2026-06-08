' ================================================================================
' modValidation - التحقق من البيانات
' ================================================================================
' الوصف: وحدة التحقق من صحة البيانات المدخلة
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-07
' ================================================================================

Option Explicit

' ================================================================================
' دوال التحقق من الأصناف
' ================================================================================

'''
' ValidateProduct
' الوصف: التحقق الشامل من صحة بيانات الصنف
' المعاملات:
'   strProductName - اسم الصنف
'   dblBuyCost - سعر الشراء
'   dblSellPrice - سعر البيع
'   intMinStock - الحد الأدنى
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidateProduct(strProductName As String, dblBuyCost As Double, _
                                dblSellPrice As Double, intMinStock As Integer) As String
    Dim strError As String
    
    strError = ""
    
    ' التحقق من اسم الصنف
    If Trim(strProductName) = "" Then
        strError = strError & "- يجب إدخال اسم الصنف" & vbCrLf
    End If
    
    ' التحقق من سعر الشراء
    If Not IsValidNumber(dblBuyCost) Or dblBuyCost < 0 Then
        strError = strError & "- يجب إدخال سعر شراء صحيح" & vbCrLf
    End If
    
    ' التحقق من سعر البيع
    If Not IsValidNumber(dblSellPrice) Or dblSellPrice < 0 Then
        strError = strError & "- يجب إدخال سعر بيع صحيح" & vbCrLf
    End If
    
    ' التحقق من أن سعر البيع أكبر من سعر الشراء
    If dblSellPrice < dblBuyCost Then
        strError = strError & "- سعر البيع يجب أن يكون أكبر من سعر الشراء" & vbCrLf
    End If
    
    ' التحقق من الحد الأدنى
    If intMinStock < 0 Then
        strError = strError & "- الحد الأدنى يجب أن يكون صفر أو أكثر" & vbCrLf
    End If
    
    If strError = "" Then
        ValidateProduct = "OK"
    Else
        ValidateProduct = strError
    End If
End Function

'''
' IsValidBarcode
' الوصف: التحقق من صحة الباركود
' المعاملات:
'   strBarcode - رمز الباركود
' القيمة المرجعة: True إذا كان صحيح
'''
Public Function IsValidBarcode(strBarcode As String) As Boolean
    ' التحقق من عدم ترك الحقل فارغ
    If Trim(strBarcode) = "" Then
        IsValidBarcode = True ' اختياري
        Exit Function
    End If
    
    ' التحقق من أن الباركود يحتوي على أرقام فقط
    If Not RegExpTest(strBarcode, "^[0-9]+$") Then
        IsValidBarcode = False
        Exit Function
    End If
    
    ' التحقق من الطول (عادة 12 أو 13 رقم)
    If Len(strBarcode) < 8 Or Len(strBarcode) > 14 Then
        IsValidBarcode = False
        Exit Function
    End If
    
    IsValidBarcode = True
End Function

' ================================================================================
' دوال التحقق من العملاء
' ================================================================================

'''
' ValidateCustomer
' الوصف: التحقق من صحة بيانات العميل
' المعاملات:
'   strCustomerName - اسم العميل
'   strPhone - رقم الهاتف
'   strEmail - البريد الإلكتروني
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidateCustomer(strCustomerName As String, strPhone As String, _
                                 strEmail As String) As String
    Dim strError As String
    
    strError = ""
    
    ' التحقق من اسم العميل
    If Trim(strCustomerName) = "" Then
        strError = strError & "- يجب إدخال اسم العميل" & vbCrLf
    End If
    
    ' التحقق من الهاتف
    If Trim(strPhone) <> "" Then
        If Not IsValidPhoneNumber(strPhone) Then
            strError = strError & "- رقم الهاتف غير صحيح" & vbCrLf
        End If
    End If
    
    ' التحقق من البريد
    If Trim(strEmail) <> "" Then
        If Not IsValidEmail(strEmail) Then
            strError = strError & "- البريد الإلكتروني غير صحيح" & vbCrLf
        End If
    End If
    
    If strError = "" Then
        ValidateCustomer = "OK"
    Else
        ValidateCustomer = strError
    End If
End Function

' ================================================================================
' دوال التحقق من الفواتير
' ================================================================================

'''
' ValidateInvoice
' الوصف: التحقق من صحة بيانات الفاتورة
' المعاملات:
'   dblTotalAmount - الإجمالي
'   dblPaidAmount - المبلغ المدفوع
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidateInvoice(dblTotalAmount As Double, dblPaidAmount As Double) As String
    Dim strError As String
    
    strError = ""
    
    ' التحقق من الإجمالي
    If dblTotalAmount <= 0 Then
        strError = strError & "- يجب أن يكون الإجمالي أكبر من صفر" & vbCrLf
    End If
    
    ' التحقق من المبلغ المدفوع
    If dblPaidAmount < 0 Then
        strError = strError & "- المبلغ المدفوع يجب أن يكون موجب" & vbCrLf
    End If
    
    If strError = "" Then
        ValidateInvoice = "OK"
    Else
        ValidateInvoice = strError
    End If
End Function

' ================================================================================
' دوال التحقق من المستخدمين
' ================================================================================

'''
' ValidateUser
' الوصف: التحقق من صحة بيانات المستخدم
' المعاملات:
'   strUsername - اسم المستخدم
'   strFullName - الاسم الكامل
'   strPassword - كلمة المرور
'   strRole - الدور
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidateUser(strUsername As String, strFullName As String, _
                             strPassword As String, strRole As String) As String
    Dim strError As String
    
    strError = ""
    
    ' التحقق من اسم المستخدم
    If Trim(strUsername) = "" Then
        strError = strError & "- يجب إدخال اسم المستخدم" & vbCrLf
    ElseIf Len(strUsername) < 3 Then
        strError = strError & "- اسم المستخدم يجب أن يكون 3 أحرف على الأقل" & vbCrLf
    End If
    
    ' التحقق من الاسم الكامل
    If Trim(strFullName) = "" Then
        strError = strError & "- يجب إدخال الاسم الكامل" & vbCrLf
    End If
    
    ' التحقق من كلمة المرور
    If Trim(strPassword) = "" Then
        strError = strError & "- يجب إدخال كلمة المرور" & vbCrLf
    Else
        Dim strPasswordValidation As String
        strPasswordValidation = ValidatePassword(strPassword)
        If strPasswordValidation <> "OK" Then
            strError = strError & strPasswordValidation & vbCrLf
        End If
    End If
    
    ' التحقق من الدور
    If Trim(strRole) = "" Then
        strError = strError & "- يجب اختيار دور للمستخدم" & vbCrLf
    End If
    
    If strError = "" Then
        ValidateUser = "OK"
    Else
        ValidateUser = strError
    End If
End Function

'''
' ValidatePassword
' الوصف: التحقق من قوة كلمة المرور
' المعاملات:
'   strPassword - كلمة المرور
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidatePassword(strPassword As String) As String
    Dim strError As String
    
    strError = ""
    
    ' التحقق من الطول
    If Len(strPassword) < 6 Then
        strError = strError & "- كلمة المرور يجب أن تكون 6 أحرف على الأقل" & vbCrLf
    End If
    
    If strError = "" Then
        ValidatePassword = "OK"
    Else
        ValidatePassword = strError
    End If
End Function

' ================================================================================
' دوال مساعدة خاصة
' ================================================================================

'''
' RegExpTest
' الوصف: اختبار نمط Regex
' المعاملات:
'   strText - النص
'   strPattern - النمط
' القيمة المرجعة: True إذا تطابق
'''
Private Function RegExpTest(strText As String, strPattern As String) As Boolean
    Dim objRegExp As Object
    
    On Error GoTo ErrorHandler
    
    Set objRegExp = CreateObject("VBScript.RegExp")
    objRegExp.Pattern = strPattern
    objRegExp.Global = False
    
    RegExpTest = objRegExp.Test(strText)
    
    Set objRegExp = Nothing
    Exit Function
    
ErrorHandler:
    RegExpTest = False
End Function

'''
' IsValidEmail
' الوصف: التحقق من صحة البريد
' المعاملات:
'   strEmail - البريد
' القيمة المرجعة: True إذا كان صحيح
'''
Private Function IsValidEmail(strEmail As String) As Boolean
    IsValidEmail = RegExpTest(strEmail, "^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$")
End Function

'''
' IsValidPhoneNumber
' الوصف: التحقق من صحة الهاتف
' المعاملات:
'   strPhone - الهاتف
' القيمة المرجعة: True إذا كان صحيح
'''
Private Function IsValidPhoneNumber(strPhone As String) As Boolean
    IsValidPhoneNumber = RegExpTest(strPhone, "^[0-9]{10,15}$")
End Function

'''
' IsValidNumber
' الوصف: التحقق من أن القيمة رقمية
' المعاملات:
'   varValue - القيمة
' القيمة المرجعة: True إذا كانت رقمية
'''
Private Function IsValidNumber(varValue As Variant) As Boolean
    On Error Resume Next
    IsValidNumber = Not IsNull(varValue) And varValue <> "" And CDbl(varValue) = CDbl(varValue)
    On Error GoTo 0
End Function
End Module
