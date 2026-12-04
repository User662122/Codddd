VERSION 5.00
Begin VB.Form frmcrddeb
   Caption         =   "frmcrddeb"
   Begin VB.CommandButton cmd_2fc
   End
   Begin VB.CheckBox chk_300
   End
   Begin MSComctlLib.ListView lvw_310
   End
   Begin MSFlexGridLib.MSFlexGrid msf_314
   End
   Begin VB.ComboBox cbo_318
   End
   Begin VB.CheckBox chk_340
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSFlexGridLib.MSFlexGrid msf_778
   End
End
Attribute VB_Name = "frmcrddeb"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmcrddeb (Forms/Transactions_Sales_Purchase_Orders/frmcrddeb.frm)
' SQL/ADO Procs : 3 (Total Procedures in Binary: 14)
' =============================================================================

Private mField_100 As Variant
Private mField_10c As Variant
Private mField_138 As Variant
Private mField_13c As Variant
Private mField_1ec As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_5c As Variant
Private mField_60 As Variant
Private mField_64 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_78 As Variant
Private mField_7c As Variant
Private mField_90 As Variant
Private mField_94 As Variant
Private mField_98 As Variant
Private mField_9c As Variant
Private mField_a0 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_b4 As Variant
Private mField_c8 As Variant
Private mField_d8 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e8 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_1837bf0()
    Dim rs_40 As ADODB.Recordset
    Dim sVar_1c As String
    Dim sVar_24 As String
    Dim sVar_30 As String
    Dim vVar_130 As Variant
    Dim vVar_1c As Variant
    mRs = "delete from ldr1"
    mRs = "select * from ldr1"
    Set rs_40 = New ADODB.Recordset
    Do
        If ctl_33c.Value <> "Y" Then
            mRs = "select * from accmst " & "where grp_code = '" & ctl_33c.Value & "'"
            Set rs_40 = New ADODB.Recordset
        End If
    Loop
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = "select * from accmst " & "where grp_code = '" & "\Reports\" & "tbr_comm.rpt"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = "select * from accmst " & "where grp_code = '" & "\Reports\" & "tbr_comm.rpt" & _
        gDbPassword
    CrystalReport1.Value = vVar_130
    sVar_24 = 0x5710dc
    Call Proc_007171b0()
    CrystalReport1.Action = 1
    CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport1.ReportFileName = App.Path & "\Reports\" & "tbr_comm_new.rpt"
    CrystalReport1.Value = gConStr
    CrystalReport1.UserName = "admin"
    CrystalReport1.Password = App.Path & "\Reports\" & "tbr_comm_new.rpt" & gDbPassword
    CrystalReport1.Value = vVar_130
    sVar_24 = 0x5710dc
    Call Proc_007171b0()
    CrystalReport1.Action = 1
    mRs = "delete from ldr1"
    mRs = "select * from ldr1"
    Set rs_40 = New ADODB.Recordset
    mRs = "select a.* from accmst a,ldr1 b " & "where a.acc_code = b.acc_code " & "  and cl_bal <> 0 " & _
        "  and grp_flag <> 'Y' "
    mRs = "select a.* from accmst a,ldr1 b " & "where a.acc_code = b.acc_code " & "  and cl_bal <> 0 " & _
        "  and grp_flag <> 'Y' " & "  and a.cl_dbcr = 'D' "
    mRs = "select a.* from accmst a,ldr1 b " & "where a.acc_code = b.acc_code " & "  and cl_bal <> 0 " & _
        "  and grp_flag <> 'Y' " & "  and a.cl_dbcr = 'D' " & "  and a.cl_dbcr = 'C' "
    mRs = "select a.* from accmst a,ldr1 b " & "where a.acc_code = b.acc_code " & "  and cl_bal <> 0 " & _
        "  and grp_flag <> 'Y' " & "  and a.cl_dbcr = 'D' " & "  and a.cl_dbcr = 'C' " & "order by a.name"
    Set rs_40 = New ADODB.Recordset
    sVar_1c = 0x5711e4
    Call GetPrintSetup()
    mField_44 = vVar_1c
    Do
        If "C" = "" Then
            sVar_1c = "########0"
            Call Proc_00705fd0()
        End If
        If "D" = "" Then
            sVar_1c = "########0"
            Call Proc_00705fd0()
        End If
    Loop
    sVar_24 = "########0"
    Call Proc_00705fd0()
    sVar_30 = "########0"
    Call Proc_00705fd0()
End Sub

Private Sub QueryData_183afe0()
    Dim rs_20 As ADODB.Recordset
    Dim sVar_18 As String
    Dim sVar_1c As String
    Call Proc_00703b80()
    Call Proc_00706a40()
    sVar_1c = 0
    sVar_18 = 0
    Call UpdateBOMLevel_Master()
    mRs = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_20 = New ADODB.Recordset
    Do
        msf_314.MoveNext
    Loop
    mRs = "select * from accmst"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "select * from accmst", gCon, adOpenDynamic, adLockOptimistic
    mRs = "Select * from accgrp " & "order by name"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from accgrp " & "order by name", gCon, adOpenDynamic, adLockOptimistic
    ctl_33c.WindowTitle = 0
    ctl_33c.Value = 0
    ctl_33c.Value = 3200
    ctl_33c.Value = 0
    Do
        If rs_20.EOF Then
            ctl_33c.WindowTitle = ctl_33c.WindowTitle
            ctl_33c.Value = rs_20!grp_code
            ctl_33c.Value = rs_20!Name
            ctl_33c.Value = ""
            rs_20.MoveNext
        End If
    Loop
End Sub

Private Sub DeleteRecord_183dcd0()
    Dim rs_28 As ADODB.Recordset
    Dim rs_3c As ADODB.Recordset
    Dim vVar_110 As Variant
    Dim vVar_c0 As Variant
    mRs = "delete from comcredeb"
    mRs = "select * from comcredeb"
    Set rs_3c = New ADODB.Recordset
    mRs = "select * from company " & "where common_master = True " & "order by companyno"
    Set rs_3c = New ADODB.Recordset
    Do
        mRs = "select * from comploc " & "where format(firstdate,'yyyymmdd') = '" & _
            Format(gSeries, "yyyymmdd") & "' " & "  and format(lastdate,'yyyymmdd') = '" & _
            Format(vVar_c0, "yyyymmdd") & "' " & "  and companyno = " & vVar_110
        Set rs_3c = New ADODB.Recordset
        Do
            Do
                Call OpenConnection()
                mRs = "select * from accmst " & "  order by name"
                Set rs_3c = New ADODB.Recordset
                mRs = "select * from accbom "
                Set rs_3c = New ADODB.Recordset
                mRs = "select * from accmst " & "where grp_flag <> 'Y' " & "  order by name"
                Set rs_3c = New ADODB.Recordset
                mRs = "SELECT eff.Acc_Code,Sum(IIf(dbcr='D',tran_amt,0)) AS DBAMT, " & _
                    "       Sum(IIf(dbcr='D',0,tran_amt)) AS CRAMT " & "From eff " & _
                    "where format(vchdate,'yyyymmdd') between '" & Format(ctl_348.Value, "yyyymmdd") & _
                    "' and '" & Format(ctl_344.Value, "yyyymmdd") & "' " & "GROUP BY eff.Acc_Code "
                Set rs_28 = New ADODB.Recordset
                Do
                    Do
                        Call Proc_00707580()
                    Loop
                Loop
            Loop
        Loop
        Call Proc_00707580()
    Loop
    mRs = Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)
    mField_6c = Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)
    mField_70 = Left(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255)))
    mField_74 = ""
    mField_78 = ""
    mField_7c = ""
    mField_6c = Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255)), 255)
    If Not (InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255))) Then
        mField_74 = Left(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255)), 255)))
        mField_6c = Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
            chk_340.Value), 255)), 255)), 255)
        If Not (InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255))) Then
            mField_78 = Left(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & _
                chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & _
                chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255)), 255)), 255)))
            mField_6c = Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & _
                chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & _
                chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255)
            If Not (InStr(1, "'", Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255))) Then
                mField_7c = Left(Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                    chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                    chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255)))
            Else
                mField_74 = Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                    chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
                    chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & _
                    chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & _
                    "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255)
            End If
        End If
    End If
    If Left(Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255))) = Left(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255))) Then
        mField_70 = ""
    End If
    If Left(Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255))) = Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255) Then
        mField_74 = ""
    End If
    If Left(Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255))) = Left(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255))) Then
        mField_78 = ""
    End If
    If Left(Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255))) = Left(Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255), InStr(1, "'", Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)), 255)), 255)), 255))) Then
        mField_7c = ""
    End If
    mField_6c = Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & chk_340.Value), 255)
    mField_6c = Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255)), 255)
    mField_6c = Mid(Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255)), 255), InStr(1, "'", Mid(Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255), InStr(1, "'", Mid(0, InStr(1, "'", "name  = '" & "acc_code = '" & _
        chk_340.Value), 255)), 255)), 255)
    mRs = "select acc_code,sum(balance) as BAL " & "from comcredeb " & "group by acc_code "
    mRs = "select acc_code,sum(balance) as BAL " & "from comcredeb " & "group by acc_code " & _
        "having sum(balance) < 0 "
    mRs = "select acc_code,sum(balance) as BAL " & "from comcredeb " & "group by acc_code " & _
        "having sum(balance) < 0 " & "having sum(balance) > 0 "
    Set rs_3c = New ADODB.Recordset
    Do
        Do
            mRs = "delete from comcredeb " & "where acc_code = '" & 255 & "'"
        Loop
    Loop
End Sub
