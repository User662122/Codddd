VERSION 5.00
Begin VB.Form frmBackUp
   Caption         =   "frmBackUp"
   Begin VB.ComboBox cbo_2fc
   End
   Begin VB.ComboBox cbo_30c
   End
End
Attribute VB_Name = "frmBackUp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmBackUp (Forms/System_Admin_And_Company/frmBackUp.frm)
' SQL/ADO Procs : 1 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_204 As Variant
Private mField_94 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub Proc_0159adc0()
    Dim vVar_6c As Variant
    Dim vVar_8c As Variant
    Call Proc_010357b0()
    MsgBox "Place C:\RAR.exe From WINRAR Directory", 64, "Message"
    Call Proc_010357b0()
    If cbo_30c <> 10 Then
        MsgBox cbo_30c.Text & "Place C:\RAR.exe From WINRAR Directory" & "File Already Exist... " & vVar_8c & _
            "Please Select Different File Name", 64, "Message"
    Else
        Call Proc_010357b0()
        MsgBox Left(cbo_30c, cbo_30c) & cbo_30c.Text & "Place C:\RAR.exe From WINRAR Directory" & _
            "NOT FOUND...FIRST  CREATE IT", 64, "BACK-UP DIR NOT FOUND"
        cbo_30c.AddItem vVar_6c
    End If
End Sub

Private Sub Proc_0159b8f0()
    cbo_30c.Text = "'" & Format(Date, "yyyymmdd")
End Sub

Private Sub Proc_0159baf0()
    cbo_30c.Text = "'" & Format(Date, "yyyymmdd")
    cbo_30c.AddItem cbo_2fc
End Sub

Private Sub Proc_0159be40()
    cbo_30c.Text = "D:\BACKUP\ACCOUNT\" & Format(Date, "yyyymmdd")
End Sub
