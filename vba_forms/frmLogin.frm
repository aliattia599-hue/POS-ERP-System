' ================================================================================
' frmLogin - شاشة تسجيل الدخول
' ================================================================================
' الوصف: نموذج تسجيل الدخول الأساسي للنظام
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' cmdLogin_Click
' الوصف: معالج زر تسجيل الدخول
'''
Private Sub cmdLogin_Click()
    Dim strUsername As String
    Dim strPassword As String
    Dim strPasswordHash As String
    Dim ws As Worksheet
    Dim lng As Long
    Dim lngLastRow As Long
    Dim blnFound As Boolean
    
    On Error GoTo ErrorHandler
    
    ' التحقق من المدخلات
    strUsername = Trim(txtUsername.Text)
    strPassword = Trim(txtPassword.Text)
    
    If strUsername = "" Then
        MsgBox "يرجى إدخال اسم المستخدم", vbExclamation, "تحذير"
        txtUsername.SetFocus
        Exit Sub
    End If
    
    If strPassword = "" Then
        MsgBox "يرجى إدخال كلمة المرور", vbExclamation, "تحذير"
        txtPassword.SetFocus
        Exit Sub
    End If
    
    ' البحث عن المستخدم
    Set ws = ThisWorkbook.Sheets("Users")
    lngLastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    blnFound = False
    
    For lng = 2 To lngLastRow
        If ws.Cells(lng, 2).Value = strUsername Then
            ' التحقق من كلمة المرور
            strPasswordHash = EncryptPassword(strPassword)
            If ws.Cells(lng, 3).Value = strPasswordHash Then
                blnFound = True
                
                ' بدء الجلسة
                Call StartSession(strUsername, ws.Cells(lng, 6).Value)
                
                ' تحديث آخر دخول
                ws.Cells(lng, 11).Value = Now()
                
                ' إغلاق النموذج وفتح الرئيسية
                Unload Me
                frmMainDashboard.Show
                Exit Sub
            End If
        End If
    Next lng
    
    ' إذا لم يتم العثور على المستخدم
    If Not blnFound Then
        MsgBox "اسم المستخدم أو كلمة المرور غير صحيحة", vbCritical, "خطأ في الدخول"
        txtPassword.Text = ""
        txtUsername.SetFocus
    End If
    
    Exit Sub
    
ErrorHandler:
    MsgBox "خطأ في عملية تسجيل الدخول: " & Err.Description, vbCritical
End Sub

'''
' cmdExit_Click
' الوصف: إغلاق النموذج
'''
Private Sub cmdExit_Click()
    Unload Me
End Sub

'''
' UserForm_Load
' الوصف: تحميل النموذج
'''
Private Sub UserForm_Load()
    Me.Caption = "تسجيل الدخول - نظام POS والمحاسبة"
    txtUsername.SetFocus
End Sub

'''
' txtPassword_KeyPress
' الوصف: معالج مفتاح Enter
'''
Private Sub txtPassword_KeyPress(ByVal KeyAscii As MSForms.ReturnType)
    If KeyAscii = 13 Then ' Enter key
        Call cmdLogin_Click
    End If
End Sub
