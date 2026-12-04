VERSION 5.00
Begin VB.Form frmPenReceipt
   Caption         =   "frmPenReceipt"
   Begin MSComctlLib.ProgressBar prg_300
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin MSComctlLib.ProgressBar prg_318
   End
   Begin Crystal.CrystalReport CrystalReport_338
   End
   Begin Crystal.CrystalReport CrystalReport_340
   End
End
Attribute VB_Name = "frmPenReceipt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmPenReceipt (Forms/Transactions_Textile_Mill_JobWork/frmPenReceipt.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 13)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_58 As Variant
Private mField_5a As Variant
Private mField_60 As Variant
Private mField_62 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_91f590()
    Dim sVar_28 As String
    Dim vVar_fc As Variant
    gCon.Execute "delete from ldr1"
    mField_4c = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mField_4c = "select * from ldr1"
    Call OpenRecordset(mRsTemp, "select * from ldr1")
    Do
        If gVar_1893458 <= gVar_1893458 Then
            If ctl_330.Value <> "Y" Then
                mField_4c = "select count(*) from issuemst " & "where millcode = '" & ctl_330.Value & "' " & _
                    "  and receiptfin = 'N' and recmtr < totmtr"
                Call OpenRecordset(mRs, "select count(*) from issuemst " & "where millcode = '" & _
                    ctl_330.Value & "' " & "  and receiptfin = 'N' and recmtr < totmtr")
                mRsTemp.AddNew
                mRsTemp!acc_code = ctl_330.Value
                If 0 > mRs.Fields(0) Then
                    mRsTemp!sr_no = 1
                End If
                mRsTemp.Update
            End If
            mField_62 = -564
        End If
    Loop
    mField_4c = "delete from ldr2"
    gCon.Execute "delete from ldr2"
    mField_4c = "select * from ldr2"
    Call OpenRecordset(mField_44, "select * from ldr2")
    Do
        If 2 <= 2 Then
            If ctl_334.Value <> "Y" Then
                mField_44.AddNew
                mField_44!itemcode = ctl_334.Value
                mField_44.Update
            End If
            mField_62 = -560
        End If
    Loop
    mRsTemp.Requery
    mField_44.Requery
    CrystalReport_340.DataFiles(0) = gDataPath & "Accurate.mdb"
    mField_4c = " and {issueMst.tran_type} = '01' and {receiptdet.tran_type} = '" & mField_68 & "' "
    mField_4c = " and {issueMst.tran_type} = '02' and {receiptdet.tran_type} = '" & mField_6c & "' "
    mField_64 = "   (EMBRODARY)"
    CrystalReport_340.ReportFileName = App.Path & "\Reports\MILLWISEPENDINGRECEIPT.rpt"
    CrystalReport_340.ReportFileName = App.Path & "\Reports\MillwiseItemwisePendingReceipt.rpt"
    CrystalReport_340.Value = vVar_fc
    CrystalReport_340.Value = gConStr
    CrystalReport_340.UserName = "admin"
    CrystalReport_340.Password = ctl_33c.Text & gDbPassword
    CrystalReport_340.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_340.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_340.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport_340.Value = "pndall = " & CStr(0)
    CrystalReport_340.SelectionFormula = "{issueMst.IssuedocDate} in date(" & _
        Format(ctl_33c.Text, "yyyy,mm,dd") & ") to date(" & Format(CrystalReport_338.Text, "yyyy,mm,dd") & _
        ")" & " and {issueMst.tran_type} = '02' and {receiptdet.tran_type} = '" & mField_6c & "' "
    sVar_28 = 0x50f640
    Call Proc_007171b0()
    CrystalReport_340.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_921850()
    Dim vVar_60 As Variant
    Call Proc_00703b80()
    mField_4c = "select * from control"
    Call OpenRecordset(mField_48, "select * from control")
    mField_68 = ""
    mField_6c = ""
    mField_48.MoveFirst
    mField_48.Find "prog_name = 'RECTRNEMB'"
    If Not mField_48.EOF Then
        mField_6c = Trim(mField_48!Series)
    Else
    End If
    mField_48.MoveFirst
    mField_48.Find "prog_name = 'RECTRNTYPE'"
    If Not mField_48.EOF Then
        mField_68 = Trim(mField_48!Series)
    Else
    End If
    CrystalReport_338.Text = vVar_60
    If gVar_18931cc = 0 Then
        mField_4c = "select * from AccMst " & "where (Acc_type = '02' " & "   or Acc_type = '52') " & _
            "  and grp_flag = 'N' " & "order by name"
    Else
        mField_4c = 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' " & "order by name"
    End If
    Call OpenRecordsetCon(mRsAux, 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' " & "order by name", gCon)
    mField_4c = "select * from Item order by name"
    Call OpenRecordsetCon(mRsCheck, "select * from Item order by name", gCon)
End Sub

Private Sub Proc_00921ea0()
    Dim sVar_20 As String
    sVar_20 = 0x50f680
    Call GetPrintSetup()
    mSql = Me
    MsgBox "NOT DEVELOP...", 0
End Sub

Private Sub Proc_00922d30()
    ctl_334.WindowTitle = 0
    ctl_334.Value = 0
    ctl_334.Value = 3200
    ctl_334.Value = 0
    Do
        If Not mRsCheck.EOF Then
            ctl_334.WindowTitle = ctl_334.WindowTitle
            ctl_334.Value = mRsCheck!itemcode
            ctl_334.Value = mRsCheck!Name
            ctl_334.Value = ""
            mRsCheck.MoveNext
        End If
    Loop
    ctl_330.WindowTitle = 0
    ctl_330.Value = 0
    ctl_330.Value = 3200
    ctl_330.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_330.WindowTitle = ctl_330.WindowTitle
            ctl_330.Value = mRsAux!acc_code
            ctl_330.Value = mRsAux!Name
            ctl_330.Value = ""
            mRsAux.MoveNext
        End If
    Loop
End Sub
