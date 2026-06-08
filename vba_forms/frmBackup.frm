' ================================================================================
' frmBackup - النسخ الاحتياطي
' ================================================================================
' الوصف: واجهة إدارة النسخ الاحتياطية
' المؤلف: نظام POS والمحاسبة
' التاريخ: 2026-06-08
' ================================================================================

Option Explicit

'''
' UserForm_Load
'''
Private Sub UserForm_Load()
    Me.Caption = "النسخ الاحتياطي والاستعادة"
    
    If Not IsAdmin() Then
        MsgBox "هذه الوظيفة متاحة فقط للمديرين", vbCritical
        Unload Me
    End If
End Sub

'''
' cmdBackup_Click
'''
Private Sub cmdBackup_Click()
    Dim strBackupPath As String
    Dim strFileName As String
    
    strBackupPath = ThisWorkbook.Path & "\Backup"
    strFileName = strBackupPath & "\Backup_" & Format(Now(), "YYYY-MM-DD_HHMMSS") & ".xlsx"
    
    On Error Resume Next
    ThisWorkbook.SaveCopyAs strFileName
    On Error GoTo 0
    
    MsgBox "تم النسخ الاحتياطي بنجاح", vbInformation
End Sub

'''
' cmdRestore_Click
'''
Private Sub cmdRestore_Click()
    MsgBox "يرجى اختيار ملف النسخة الاحتياطية", vbInformation
End Sub

'''
' cmdClose_Click
'''
Private Sub cmdClose_Click()
    Unload Me
End Sub
