' ================================================================================
' modUtility - دوال مساعدة عامة
' ================================================================================
' الوصف: مجموعة من الدوال المساعدة المستخدمة في جميع أنحاء النظام
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-07
' ================================================================================

Option Explicit

' ================================================================================
' دوال معالجة النصوص
' ================================================================================

'''
' TrimAndClean
' الوصف: تنظيف النص من المسافات الزائدة
' المعاملات:
'   strText - النص المراد تنظيفه
' القيمة المرجعة: النص المنظف
'''
Public Function TrimAndClean(strText As String) As String
    TrimAndClean = Trim(UCase(strText))
End Function

'''
' IsValidEmail
' الوصف: التحقق من صحة البريد الإلكتروني
' المعاملات:
'   strEmail - البريد الإلكتروني
' القيمة المرجعة: True إذا كان البريد صحيح
'''
Public Function IsValidEmail(strEmail As String) As Boolean
    Dim objRegExp As Object
    Dim strPattern As String
    
    On Error GoTo ErrorHandler
    
    strPattern = "^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$"
    
    Set objRegExp = CreateObject("VBScript.RegExp")
    objRegExp.Pattern = strPattern
    objRegExp.Global = False
    objRegExp.IgnoreCase = True
    
    IsValidEmail = objRegExp.Test(strEmail)
    
    Set objRegExp = Nothing
    Exit Function
    
ErrorHandler:
    IsValidEmail = False
End Function

'''
' IsValidPhoneNumber
' الوصف: التحقق من صحة رقم الهاتف
' المعاملات:
'   strPhone - رقم الهاتف
' القيمة المرجعة: True إذا كان الرقم صحيح
'''
Public Function IsValidPhoneNumber(strPhone As String) As Boolean
    Dim objRegExp As Object
    
    On Error GoTo ErrorHandler
    
    Set objRegExp = CreateObject("VBScript.RegExp")
    objRegExp.Pattern = "^[0-9]{10,15}$"
    objRegExp.Global = False
    
    IsValidPhoneNumber = objRegExp.Test(strPhone)
    
    Set objRegExp = Nothing
    Exit Function
    
ErrorHandler:
    IsValidPhoneNumber = False
End Function

'''
' FormatCurrency
' الوصف: تنسيق الأرقام كعملة
' المعاملات:
'   dblAmount - المبلغ
'   strCurrency - رمز العملة (افتراضي: EGP)
' القيمة المرجعة: النص المنسق
'''
Public Function FormatCurrency(dblAmount As Double, Optional strCurrency As String = "EGP") As String
    Dim strFormatted As String
    
    Select Case strCurrency
        Case "EGP"
            strFormatted = Format(dblAmount, "0.00") & " ج.م"
        Case "SAR"
            strFormatted = Format(dblAmount, "0.00") & " ر.س"
        Case "AED"
            strFormatted = Format(dblAmount, "0.00") & " د.إ"
        Case Else
            strFormatted = Format(dblAmount, "#,##0.00")
    End Select
    
    FormatCurrency = strFormatted
End Function

'''
' FormatDate
' الوصف: تنسيق التاريخ
' المعاملات:
'   dtDate - التاريخ
'   strFormat - صيغة التنسيق
' القيمة المرجعة: التاريخ المنسق
'''
Public Function FormatDate(dtDate As Date, Optional strFormat As String = "DD/MM/YYYY") As String
    Select Case strFormat
        Case "DD/MM/YYYY"
            FormatDate = Format(dtDate, "DD/MM/YYYY")
        Case "MM/DD/YYYY"
            FormatDate = Format(dtDate, "MM/DD/YYYY")
        Case "YYYY-MM-DD"
            FormatDate = Format(dtDate, "YYYY-MM-DD")
        Case Else
            FormatDate = Format(dtDate, "DD/MM/YYYY")
    End Select
End Function

' ================================================================================
' دوال معالجة الأرقام
' ================================================================================

'''
' CalculateDiscount
' الوصف: حساب قيمة الخصم
' المعاملات:
'   dblOriginalPrice - السعر الأصلي
'   dblDiscountPercent - نسبة الخصم
' القيمة المرجعة: قيمة الخصم
'''
Public Function CalculateDiscount(dblOriginalPrice As Double, dblDiscountPercent As Double) As Double
    If dblDiscountPercent < 0 Or dblDiscountPercent > 100 Then
        CalculateDiscount = 0
    Else
        CalculateDiscount = dblOriginalPrice * (dblDiscountPercent / 100)
    End If
End Function

'''
' CalculateTax
' الوصف: حساب قيمة الضريبة
' المعاملات:
'   dblAmount - المبلغ
'   dblTaxPercent - نسبة الضريبة
' القيمة المرجعة: قيمة الضريبة
'''
Public Function CalculateTax(dblAmount As Double, dblTaxPercent As Double) As Double
    If dblTaxPercent < 0 Then
        CalculateTax = 0
    Else
        CalculateTax = dblAmount * (dblTaxPercent / 100)
    End If
End Function

'''
' CalculateProfit
' الوصف: حساب الربح
' المعاملات:
'   dblSellingPrice - سعر البيع
'   dblCostPrice - سعر التكلفة
'   intQuantity - الكمية
' القيمة المرجعة: قيمة الربح الإجمالية
'''
Public Function CalculateProfit(dblSellingPrice As Double, dblCostPrice As Double, intQuantity As Integer) As Double
    Dim dblProfitPerUnit As Double
    
    dblProfitPerUnit = dblSellingPrice - dblCostPrice
    CalculateProfit = dblProfitPerUnit * intQuantity
End Function

' ================================================================================
' دوال التحقق من الصحة
' ================================================================================

'''
' IsValidNumber
' الوصف: التحقق من أن النص عبارة عن رقم صحيح
' المعاملات:
'   varValue - القيمة للتحقق
' القيمة المرجعة: True إذا كانت قيمة رقمية صحيحة
'''
Public Function IsValidNumber(varValue As Variant) As Boolean
    On Error GoTo ErrorHandler
    
    If IsNumeric(varValue) Then
        IsValidNumber = True
    Else
        IsValidNumber = False
    End If
    
    Exit Function
    
ErrorHandler:
    IsValidNumber = False
End Function

'''
' IsNumeric
' الوصف: التحقق من أن القيمة رقمية
' المعاملات:
'   varValue - القيمة للتحقق
' القيمة المرجعة: True إذا كانت رقمية
'''
Public Function IsNumeric(varValue As Variant) As Boolean
    On Error Resume Next
    IsNumeric = Not IsNull(varValue) And varValue <> "" And CDbl(varValue) = CDbl(varValue)
    On Error GoTo 0
End Function

'''
' GetNumericalValue
' الوصف: الحصول على القيمة الرقمية من نص
' المعاملات:
'   strValue - النص
'   dblDefault - القيمة الافتراضية إذا فشل التحويل
' القيمة المرجعة: القيمة الرقمية
'''
Public Function GetNumericalValue(strValue As String, Optional dblDefault As Double = 0) As Double
    On Error GoTo ErrorHandler
    
    If strValue = "" Then
        GetNumericalValue = dblDefault
    Else
        GetNumericalValue = CDbl(strValue)
    End If
    
    Exit Function
    
ErrorHandler:
    GetNumericalValue = dblDefault
End Function

' ================================================================================
' دوال معالجة التواريخ
' ================================================================================

'''
' GetDayName
' الوصف: الحصول على اسم اليوم
' المعاملات:
'   dtDate - التاريخ
' القيمة المرجعة: اسم اليوم بالعربية
'''
Public Function GetDayName(dtDate As Date) As String
    Dim intDayOfWeek As Integer
    Dim arrDays() As String
    
    arrDays = Array("الأحد", "الاثنين", "الثلاثاء", "الأربعاء", "الخميس", "الجمعة", "السبت")
    intDayOfWeek = Weekday(dtDate, 1) - 1
    
    GetDayName = arrDays(intDayOfWeek)
End Function

'''
' GetMonthName
' الوصف: الحصول على اسم الشهر
' المعاملات:
'   intMonth - رقم الشهر
' القيمة المرجعة: اسم الشهر بالعربية
'''
Public Function GetMonthName(intMonth As Integer) As String
    Dim arrMonths() As String
    
    arrMonths = Array("يناير", "فبراير", "مارس", "أبريل", "مايو", "يونيو", _
                      "يوليو", "أغسطس", "سبتمبر", "أكتوبر", "نوفمبر", "ديسمبر")
    
    If intMonth >= 1 And intMonth <= 12 Then
        GetMonthName = arrMonths(intMonth - 1)
    Else
        GetMonthName = "شهر غير صحيح"
    End If
End Function

'''
' IsWeekend
' الوصف: التحقق من أن التاريخ يقع في نهاية الأسبوع
' المعاملات:
'   dtDate - التاريخ
' القيمة المرجعة: True إذا كان يوم جمعة أو سبت
'''
Public Function IsWeekend(dtDate As Date) As Boolean
    Dim intDay As Integer
    
    intDay = Weekday(dtDate, 1) ' 1 = الأحد، 7 = السبت
    IsWeekend = (intDay = 6 Or intDay = 7) ' جمعة أو سبت
End Function

' ================================================================================
' دوال الرسائل والإشعارات
' ================================================================================

'''
' ShowInfoMessage
' الوصف: عرض رسالة معلومات
' المعاملات:
'   strMessage - نص الرسالة
'''
Public Sub ShowInfoMessage(strMessage As String)
    MsgBox strMessage, vbInformation, "معلومة"
End Sub

'''
' ShowWarningMessage
' الوصف: عرض رسالة تحذير
' المعاملات:
'   strMessage - نص الرسالة
'''
Public Sub ShowWarningMessage(strMessage As String)
    MsgBox strMessage, vbExclamation, "تحذير"
End Sub

'''
' ShowErrorMessage
' الوصف: عرض رسالة خطأ
' المعاملات:
'   strMessage - نص الرسالة
'''
Public Sub ShowErrorMessage(strMessage As String)
    MsgBox strMessage, vbCritical, "خطأ"
End Sub

'''
' ConfirmAction
' الوصف: طلب تأكيد المستخدم
' المعاملات:
'   strMessage - نص السؤال
' القيمة المرجعة: True إذا وافق المستخدم
'''
Public Function ConfirmAction(strMessage As String) As Boolean
    Dim intResult As Integer
    
    intResult = MsgBox(strMessage, vbQuestion + vbYesNo, "تأكيد")
    ConfirmAction = (intResult = vbYes)
End Function
End Module
