' ================================================================================
' clsUser - فئة المستخدم
' ================================================================================
' الوصف: كلاس يمثل المستخدم ويحتوي على بياناته والعمليات عليه
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-07
' ================================================================================

Option Explicit

' الخصائص الخاصة
Private m_lngUserID As Long
Private m_strUsername As String
Private m_strPasswordHash As String
Private m_strFullName As String
Private m_strEmail As String
Private m_strPhone As String
Private m_strRole As String
Private m_strDepartment As String
Private m_blnIsActive As Boolean
Private m_dtCreatedDate As Date
Private m_dtLastLogin As Date

' ================================================================================
' الخصائص (Properties)
' ================================================================================

Public Property Get UserID() As Long
    UserID = m_lngUserID
End Property

Public Property Let UserID(lngValue As Long)
    m_lngUserID = lngValue
End Property

Public Property Get Username() As String
    Username = m_strUsername
End Property

Public Property Let Username(strValue As String)
    m_strUsername = strValue
End Property

Public Property Get PasswordHash() As String
    PasswordHash = m_strPasswordHash
End Property

Public Property Let PasswordHash(strValue As String)
    m_strPasswordHash = strValue
End Property

Public Property Get FullName() As String
    FullName = m_strFullName
End Property

Public Property Let FullName(strValue As String)
    m_strFullName = strValue
End Property

Public Property Get Email() As String
    Email = m_strEmail
End Property

Public Property Let Email(strValue As String)
    m_strEmail = strValue
End Property

Public Property Get Phone() As String
    Phone = m_strPhone
End Property

Public Property Let Phone(strValue As String)
    m_strPhone = strValue
End Property

Public Property Get Role() As String
    Role = m_strRole
End Property

Public Property Let Role(strValue As String)
    m_strRole = strValue
End Property

Public Property Get Department() As String
    Department = m_strDepartment
End Property

Public Property Let Department(strValue As String)
    m_strDepartment = strValue
End Property

Public Property Get IsActive() As Boolean
    IsActive = m_blnIsActive
End Property

Public Property Let IsActive(blnValue As Boolean)
    m_blnIsActive = blnValue
End Property

Public Property Get CreatedDate() As Date
    CreatedDate = m_dtCreatedDate
End Property

Public Property Let CreatedDate(dtValue As Date)
    m_dtCreatedDate = dtValue
End Property

Public Property Get LastLogin() As Date
    LastLogin = m_dtLastLogin
End Property

Public Property Let LastLogin(dtValue As Date)
    m_dtLastLogin = dtValue
End Property

' ================================================================================
' الدوال العامة
' ================================================================================

'''
' IsAdmin
' الوصف: التحقق من أن المستخدم مدير
' القيمة المرجعة: True إذا كان الدور Admin
'''
Public Function IsAdmin() As Boolean
    IsAdmin = (m_strRole = "Admin")
End Function

'''
' IsCashier
' الوصف: التحقق من أن المستخدم كاشير
' القيمة المرجعة: True إذا كان الدور Cashier
'''
Public Function IsCashier() As Boolean
    IsCashier = (m_strRole = "Cashier")
End Function

'''
' IsWarehouse
' الوصف: التحقق من أن المستخدم من فريق المخزن
' القيمة المرجعة: True إذا كان الدور Warehouse
'''
Public Function IsWarehouse() As Boolean
    IsWarehouse = (m_strRole = "Warehouse")
End Function

'''
' IsAccountant
' الوصف: التحقق من أن المستخدم محاسب
' القيمة المرجعة: True إذا كان الدور Accountant
'''
Public Function IsAccountant() As Boolean
    IsAccountant = (m_strRole = "Accountant")
End Function

'''
' ValidateUser
' الوصف: التحقق من صحة بيانات المستخدم
' القيمة المرجعة: رسالة الخطأ أو "OK"
'''
Public Function ValidateUser() As String
    Dim strError As String
    
    strError = ""
    
    If Trim(m_strUsername) = "" Then
        strError = strError & "- يجب إدخال اسم المستخدم" & vbCrLf
    End If
    
    If Trim(m_strFullName) = "" Then
        strError = strError & "- يجب إدخال الاسم الكامل" & vbCrLf
    End If
    
    If Trim(m_strRole) = "" Then
        strError = strError & "- يجب اختيار دور للمستخدم" & vbCrLf
    End If
    
    If strError = "" Then
        ValidateUser = "OK"
    Else
        ValidateUser = strError
    End If
End Function

'''
' GetDisplayName
' الوصف: الحصول على اسم العرض للمستخدم
' القيمة المرجعة: اسم المستخدم (الاسم الكامل إن أمكن)
'''
Public Function GetDisplayName() As String
    If Trim(m_strFullName) <> "" Then
        GetDisplayName = m_strFullName
    Else
        GetDisplayName = m_strUsername
    End If
End Function

'''
' GetRoleDisplayName
' الوصف: الحصول على اسم الدور بالعربية
' القيمة المرجعة: اسم الدور
'''
Public Function GetRoleDisplayName() As String
    Select Case m_strRole
        Case "Admin": GetRoleDisplayName = "مدير النظام"
        Case "Cashier": GetRoleDisplayName = "كاشير"
        Case "Warehouse": GetRoleDisplayName = "أمين المخزن"
        Case "Accountant": GetRoleDisplayName = "محاسب"
        Case Else: GetRoleDisplayName = m_strRole
    End Select
End Function
End Module
