VERSION 5.00
Begin VB.Form frmADS
   Caption         =   "frmADS"
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_304
   End
   Begin MSComctlLib.ListView lvw_308
   End
   Begin VB.CheckBox chk_31c
   End
End
Attribute VB_Name = "frmADS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmADS (Forms/Transactions_Sales_Purchase_Orders/frmADS.frm)
' SQL/ADO Procs : 2 (Total Procedures in Binary: 5)
' =============================================================================

Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_54 As Variant
Private mField_60 As Variant
Private mField_90 As Variant
Private mField_98 As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mSql As String

Private Sub PrintReport_11f9900(ByRef pArg1 As Variant)
    Dim sVar_2c As String
    If pArg1 = 3 Then
    Else
        mRsAux = ""
        Do
            mRs.MoveFirst
            If -1 <> 0 Then
                mRsAux = " ( {AccMst.Acc_Type} = " & "'" & chk_31c!acc_type & " "
            Else
                mRsAux = " ( {AccMst.Acc_Type} = " & "'" & chk_31c!acc_type & " " & _
                    " or ( {AccMst.Acc_Type} = " & "'" & chk_31c!acc_type & " "
            End If
        Loop
        ctl_318.SelectionFormula = "{inf.VchDate} in date(" & Format(ctl_300.Text, "yyyy,m,d") & _
            ") to date(" & Format(CrystalReport1.Text, "yyyy,m,d") & ") and (" & " ( {AccMst.Acc_Type} = " & _
            "'" & chk_31c!acc_type & " " & " or ( {AccMst.Acc_Type} = " & "'" & chk_31c!acc_type & " " & ")"
        ctl_318.DataFiles(0) = gDataPath & "Accurate.mdb"
        ctl_318.ReportFileName = App.Path & "\Reports\TranListAcSum.rpt"
        ctl_318.Value = gConStr
        ctl_318.UserName = "admin"
        ctl_318.Password = App.Path & "\Reports\TranListAcSum.rpt" & gDbPassword
        ctl_318.Value = "mCompName =  '" & gCompName & "'"
        ctl_318.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
        ctl_318.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
        ctl_318.Value = "mDbDisp = " & CStr(0)
        ctl_318.Value = "mCrDisp = " & CStr(0)
        sVar_2c = &H5586EC
        Call Proc_007171b0()
        ctl_318.Action = 1
        MsgBox "Pending", 0
    End If
End Sub

Private Sub QueryData_11fae50()
    Dim rs_18 As ADODB.Recordset
    Dim vVar_48 As Variant
    Call Proc_00703b80()
    mRsAux = "select * from  Acc_Type Order By Name"
    Set rs_18 = New ADODB.Recordset
    rs_18.Open "select * from  Acc_Type Order By Name", gCon, adOpenDynamic, adLockOptimistic
    Do
        If Not rs_18.EOF Then
            rs_18.MoveNext
        End If
    Loop
    CrystalReport1.Text = vVar_48
End Sub
