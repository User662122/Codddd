VERSION 5.00
Begin VB.Form frmAbout
   Caption         =   "frmAbout"
   Begin VB.TextBox txt_310
   End
End
Attribute VB_Name = "frmAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmAbout (Forms/System_Admin_And_Company/frmAbout.frm)
' SQL/ADO Procs : 0 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_54 As Variant
Private mField_60 As Variant
Private mField_b8 As Variant
Private mField_c0 As Variant
Private mField_c8 As Variant

Private Sub Proc_00908bb0()
    MsgBox gDataPath, 64, 0x18930a4
End Sub

Private Sub Proc_00908ca0()
    Call Proc_00703b80()
    txt_310.Text = "Version " & CStr(0) & 0x4f1c0c & CStr(0) & 0x4f1c0c & CStr(0)
End Sub

Private Sub Proc_00909090()
    Dim sVar_28 As String
    Dim sVar_2c As String
    On Error GoTo ErrHandler
    sVar_2c = "PATH"
    sVar_28 = "SOFTWARE\Microsoft\Shared Tools\MSINFO"
    sVar_2c = "MSINFO"
    sVar_28 = "SOFTWARE\Microsoft\Shared Tools Location"
    If "\MSINFO32.EXE" <> "" Then
    Else
        MsgBox "System Information Is Unavailable At This Time", 0
    End If
    Exit Sub
ErrHandler:
    Call Error_Log("frmAbout", "Proc_00909090", Err.Number, Err.Description)
End Sub
