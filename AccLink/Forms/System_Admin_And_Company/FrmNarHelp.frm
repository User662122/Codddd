VERSION 5.00
Begin VB.Form FrmNarHelp
   Caption         =   "FrmNarHelp"
   Begin VB.Label lbl_2fc
   End
   Begin MSComCtl2.DTPicker dtp_304
   End
   Begin VB.ComboBox cbo_30c
   End
   Begin VB.ComboBox cbo_310
   End
End
Attribute VB_Name = "FrmNarHelp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : FrmNarHelp (Forms/System_Admin_And_Company/FrmNarHelp.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 6)
' =============================================================================

Private mField_150 As Variant
Private mField_154 As Variant
Private mField_204 As Variant
Private mField_3e As Variant
Private mField_68 As Variant
Private mField_8c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_a8 As Variant
Private mField_ac As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset

Private Sub DeleteRecord_126ef60()
    Dim vVar_18 As Variant
    gCon.Execute "delete from HelpNar where id = " & CStr(Val(0))
    cbo_310.Text = ""
    cbo_30c.Text = ""
    dtp_304.Value = vVar_18
    mRsAux.Requery
End Sub

Private Sub QueryData_126f430()
    Dim sSqlQuery As String
    If cbo_310.Text <> "" Then
        MsgBox "Blank Data Not allowed . . . Enter short key", 0
        cbo_310.AddItem Me
        cbo_30c.Text = ""
    Else
        mRs = "Select * from HelpNar where shortkey = '" & cbo_310.Text & "'"
        gRs.Open "Select * from HelpNar where shortkey = '" & cbo_310.Text & _
            "'", gCon, adOpenDynamic, adLockOptimistic
        If Not (gRs.RecordCount) Then
            MsgBox "Record Already Exist", 0
            cbo_310.AddItem 0
        Else
            If cbo_310.Text <> "" Then
                mRs = "insert into HelpNar(shortkey,Description,Fkey) "
                mRs = dtp_304.Value
            Else
                mRs = cbo_30c.Text
            End If
            gCon.Execute cbo_30c.Text
            cbo_310.Text = ""
            cbo_30c.Text = ""
            dtp_304.Value = dtp_304.Value
            mRsAux.Requery
        End If
    End If
    sSqlQuery = "update HelpNar set shortkey = '"
    sSqlQuery = "' where id = "
End Sub

Private Sub QueryData_12700d0()
    Dim rs_18 As ADODB.Recordset
    Call Proc_00703b80()
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "Select * from HelpNar", gCon, adOpenDynamic, adLockOptimistic
    ctl_320.Value = 4000
End Sub

Private Sub Proc_012703a0()
    If cbo_310.Text <> "" Then
        MsgBox " . . .", 0
    Else
    End If
    mRsCheck = Me
    If Not ("" = Trim(ctl_320.Value)) Then
        cbo_310.Text = ctl_320.Value
        cbo_30c.Text = ctl_320.Value
        Do
            mRsTemp = -312
        Loop
        cbo_310.AddItem lbl_2fc
    End If
End Sub
