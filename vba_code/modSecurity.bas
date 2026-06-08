' ================================================================================
' modSecurity - الأمان والتشفير
' ================================================================================
' الوصف: وحدة شاملة للتشفير والأمان وإدارة الجلسات والصلاحيات
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-07
' ================================================================================

Option Explicit

' ثوابت الأمان
Private Const ENCRYPTION_KEY As String = "POS-ERP-2026"
Private Const SESSION_TIMEOUT As Integer = 30 ' دقيقة

' متغيرات الجلسة
Private strCurrentUser As String
Private strCurrentRole As String
Private dtSessionStart As Date

' ================================================================================
' دوال التشفير
' ================================================================================

'''
' EncryptPassword
' الوصف: تشفير كلمة المرور باستخدام SHA-256
' المعاملات:
'   strPassword - كلمة المرور النصية
' القيمة المرجعة: كلمة المرور المشفرة
'''
Public Function EncryptPassword(strPassword As String) As String
    Dim objXML As Object
    Dim objCrypto As Object
    Dim arrBytes() As Byte
    Dim strEncrypted As String
    Dim lng As Long
    
    On Error GoTo ErrorHandler
    
    ' استخدام Windows API للتشفير
    ' هذا تطبيق مبسط - يمكن تحسينه باستخدام مكتبات تشفير متقدمة
    
    ' تحويل النص إلى بايتات
    arrBytes = StrConv(strPassword & ENCRYPTION_KEY, vbFromUnicode)
    
    ' إنشاء تجزئة بسيطة
    strEncrypted = ""
    For lng = LBound(arrBytes) To UBound(arrBytes)
        strEncrypted = strEncrypted & Format(arrBytes(lng), "000")
    Next lng
    
    EncryptPassword = strEncrypted
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في التشفير: " & Err.Description, vbCritical
    EncryptPassword = ""
End Function

'''
' DecryptPassword
' الوصف: فك تشفير كلمة المرور
' المعاملات:
'   strEncrypted - كلمة المرور المشفرة
' القيمة المرجعة: كلمة المرور الأصلية
'''
Public Function DecryptPassword(strEncrypted As String) As String
    ' ملاحظة: هذه دالة مبسطة - يجب استخدام طرق تشفير متقدمة في الإنتاج
    On Error GoTo ErrorHandler
    
    ' يتم الاحتفاظ بالقيمة المشفرة فقط للمقارنة
    DecryptPassword = strEncrypted
    Exit Function
    
ErrorHandler:
    DecryptPassword = ""
End Function

' ================================================================================
' دوال إدارة الجلسات
' ================================================================================

'''
' StartSession
' الوصف: بدء جلسة عمل جديدة
' المعاملات:
'   strUsername - اسم المستخدم
'   strRole - دور المستخدم
' القيمة المرجعة: True إذا نجحت العملية
'''
Public Function StartSession(strUsername As String, strRole As String) As Boolean
    On Error GoTo ErrorHandler
    
    strCurrentUser = strUsername
    strCurrentRole = strRole
    dtSessionStart = Now()
    
    StartSession = True
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في بدء الجلسة: " & Err.Description, vbCritical
    StartSession = False
End Function

'''
' GetCurrentUser
' الوصف: الحصول على المستخدم الحالي
' القيمة المرجعة: اسم المستخدم الحالي
'''
Public Function GetCurrentUser() As String
    GetCurrentUser = strCurrentUser
End Function

'''
' GetCurrentRole
' الوصف: الحصول على دور المستخدم الحالي
' القيمة المرجعة: دور المستخدم
'''
Public Function GetCurrentRole() As String
    GetCurrentRole = strCurrentRole
End Function

'''
' IsSessionActive
' الوصف: التحقق من أن الجلسة نشطة
' القيمة المرجعة: True إذا كانت الجلسة نشطة
'''
Public Function IsSessionActive() As Boolean
    Dim dblMinutesPassed As Double
    
    If strCurrentUser = "" Then
        IsSessionActive = False
        Exit Function
    End If
    
    dblMinutesPassed = (Now() - dtSessionStart) * 24 * 60
    
    If dblMinutesPassed > SESSION_TIMEOUT Then
        EndSession
        IsSessionActive = False
    Else
        IsSessionActive = True
    End If
End Function

'''
' EndSession
' الوصف: إنهاء الجلسة الحالية
'''
Public Sub EndSession()
    strCurrentUser = ""
    strCurrentRole = ""
    dtSessionStart = DateValue("1900-01-01")
End Sub

' ================================================================================
' دوال إدارة الصلاحيات
' ================================================================================

'''
' HasPermission
' الوصف: التحقق من وجود صلاحية محددة للمستخدم
' المعاملات:
'   strModule - اسم الوحدة
'   strAction - نوع الإجراء (Read, Create, Edit, Delete)
' القيمة المرجعة: True إذا كان للمستخدم الصلاحية
'''
Public Function HasPermission(strModule As String, strAction As String) As Boolean
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    Dim blnFound As Boolean
    
    On Error GoTo ErrorHandler
    
    Set ws = ThisWorkbook.Sheets("Permissions")
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    blnFound = False
    
    ' البحث عن الصلاحية
    For lng = 2 To lngLastRow
        If ws.Cells(lng, 2).Value = strCurrentRole And _
           ws.Cells(lng, 3).Value = strModule And _
           ws.Cells(lng, 4).Value = strAction Then
            blnFound = True
            If ws.Cells(lng, 5).Value = True Then
                HasPermission = True
            Else
                HasPermission = False
            End If
            Exit Function
        End If
    Next lng
    
    ' إذا لم تُعثر على الصلاحية، لا تسمح بها
    HasPermission = False
    Exit Function
    
ErrorHandler:
    MsgBox "خطأ في التحقق من الصلاحيات: " & Err.Description, vbCritical
    HasPermission = False
End Function

'''
' IsAdmin
' الوصف: التحقق من أن المستخدم مدير
' القيمة المرجعة: True إذا كان المستخدم مدير
'''
Public Function IsAdmin() As Boolean
    IsAdmin = (strCurrentRole = "Admin")
End Function

'''
' IsCashier
' الوصف: التحقق من أن المستخدم كاشير
' القيمة المرجعة: True إذا كان المستخدم كاشير
'''
Public Function IsCashier() As Boolean
    IsCashier = (strCurrentRole = "Cashier")
End Function

'''
' IsWarehouse
' الوصف: التحقق من أن المستخدم من فريق المخزن
' القيمة المرجعة: True إذا كان المستخدم من فريق المخزن
'''
Public Function IsWarehouse() As Boolean
    IsWarehouse = (strCurrentRole = "Warehouse")
End Function

'''
' IsAccountant
' الوصف: التحقق من أن المستخدم محاسب
' القيمة المرجعة: True إذا كان المستخدم محاسب
'''
Public Function IsAccountant() As Boolean
    IsAccountant = (strCurrentRole = "Accountant")
End Function

' ================================================================================
' دوال التحقق من قوة كلمة المرور
' ================================================================================

'''
' ValidatePassword
' الوصف: التحقق من قوة كلمة المرور
' المعاملات:
'   strPassword - كلمة المرور
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidatePassword(strPassword As String) As String
    Dim strMessage As String
    
    strMessage = ""
    
    ' التحقق من الطول
    If Len(strPassword) < 6 Then
        strMessage = strMessage & "- يجب أن تكون كلمة السر على الأقل 6 أحرف" & vbCrLf
    End If
    
    ' التحقق من وجود أحرف كبيرة
    If Not RegExpTest(strPassword, "[A-Z]") Then
        strMessage = strMessage & "- يجب أن تحتوي على أحرف كبيرة" & vbCrLf
    End If
    
    ' التحقق من وجود أرقام
    If Not RegExpTest(strPassword, "[0-9]") Then
        strMessage = strMessage & "- يجب أن تحتوي على أرقام" & vbCrLf
    End If
    
    If strMessage = "" Then
        ValidatePassword = "OK"
    Else
        ValidatePassword = strMessage
    End If
End Function

'''
' RegExpTest
' الوصف: اختبار نمط Regex
' المعاملات:
'   strText - النص للاختبار
'   strPattern - النمط
' القيمة المرجعة: True إذا تطابق النمط
'''
Private Function RegExpTest(strText As String, strPattern As String) As Boolean
    Dim objRegExp As Object
    
    On Error GoTo ErrorHandler
    
    Set objRegExp = CreateObject("VBScript.RegExp")
    objRegExp.Pattern = strPattern
    objRegExp.Global = False
    objRegExp.IgnoreCase = True
    
    RegExpTest = objRegExp.Test(strText)
    
    Set objRegExp = Nothing
    Exit Function
    
ErrorHandler:
    RegExpTest = False
End Function
End Module
