VERSION 5.00
Begin VB.Form frmReceiptVoucher
   Caption         =   "frmReceiptVoucher"
   Begin MSComctlLib.ProgressBar prg_308
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
End
Attribute VB_Name = "frmReceiptVoucher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmReceiptVoucher (Forms/Transactions_Banking_JV_Cash/frmReceiptVoucher.frm)
' SQL/ADO Procs : 7 (Total Procedures in Binary: 14)
' =============================================================================

Private mField_54 As Variant
Private mField_68 As Variant
Private mField_6c As Variant
Private mField_70 As Variant
Private mField_74 As Variant
Private mField_7c As Variant
Private mField_80 As Variant
Private mField_90 As Variant
Private mField_9c As Variant
Private mField_9e As Variant
Private mField_a0 As Variant
Private mField_ac As Variant
Private mField_b0 As Variant
Private mField_b4 As Variant
Private mField_dc As Variant
Private mField_e0 As Variant
Private mField_e4 As Variant
Private mField_f0 As Variant
Private mRs As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub QueryData_1179ad0()
    Dim rs_2c As ADODB.Recordset
    Dim vVar_18 As Variant
    mField_74 = "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & _
        "order by vchno"
    mField_74 = vVar_18 & "where bt = 'PA' and tran_type = '" & ctl_318.Value & "' " & "order by vchno"
    Set rs_2c = New ADODB.Recordset
    If rs_2c.State = 1 Then
        rs_2c.Close
    End If
    rs_2c.Open vVar_18 & "where bt = 'PA' and tran_type = '" & ctl_318.Value & "' " & _
        "order by vchno", gCon, adOpenDynamic, adLockOptimistic
End Sub

Private Sub PrintReport_117a090(ByRef pArg1 As Variant)
    Dim sVar_28 As String
    If pArg1 = 3 Then
    Else
        Call Proc_00999cc0()
        CrystalReport1.DataFiles(0) = gDataPath & "Accurate.mdb"
        CrystalReport1.ReportFileName = Right(0, 11) & "\Reports\VoucherPA.rpt"
        CrystalReport1.Value = gConStr
        CrystalReport1.UserName = "admin"
        CrystalReport1.Password = Right(0, 11) & "\Reports\VoucherPA.rpt" & gDbPassword
        sVar_28 = 0x554d04
        Call Proc_007171b0()
        CrystalReport1.Action = 1
    End If
End Sub

Private Sub QueryData_117aa80()
    Dim rs_54 As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_2c As String
    Dim sVar_34 As String
    Dim vVar_120 As Variant
    Dim vVar_160 As Variant
    Dim vVar_24 As Variant
    Dim vVar_2b0 As Variant
    Dim vVar_e0 As Variant
    mField_74 = "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & _
        "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & _
        "order by bt,id_no,vchno"
    Set rs_54 = New ADODB.Recordset
    sVar_24 = 0x5067c0
    Call GetPrintSetup()
    Me = vVar_24
    Do
        Me = "Select * from EFF " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & vVar_e0 & _
            "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and DbCr = 'C' "
        Set rs_54 = New ADODB.Recordset
        mField_74 = "Select * from EFFLine " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & _
            vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and acc_code = '" & vVar_160 & "'"
        Set rs_54 = New ADODB.Recordset
        mField_ac = ""
        Me = ""
        mField_ac = ctl_318.Value
        mField_b0 = ctl_318.Value
        Me = "select * from accmst " & "where acc_code = '" & ctl_318.Value & "'"
        Call OpenRecordset("select * from accmst " & "where acc_code = '" & ctl_318.Value & _
            "'", "Select * from EFFLine " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & _
            vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and acc_code = '" & vVar_160 & _
            "'")
        mField_74 = "select * from addr " & "where acc_code = '" & ctl_318.Value & "'"
        Call OpenRecordset(mField_54, "select * from addr " & "where acc_code = '" & ctl_318.Value & "'")
        mField_74 = "select * from payhist " & "where bt = '" & ctl_318.Value & "' " & "  and our_vchno = '" & _
            vVar_e0 & "' " & "  and our_tran_type = '" & vVar_120 & "'"
        Call OpenRecordset("select * from accmst " & "where acc_code = '" & ctl_318.Value & _
            "'", "select * from payhist " & "where bt = '" & ctl_318.Value & "' " & "  and our_vchno = '" & _
            vVar_e0 & "' " & "  and our_tran_type = '" & vVar_120 & "'")
        Do
            sVar_24 = "######0.00"
            Call Proc_00705fd0()
            sVar_2c = "######0.00"
            Call Proc_00705fd0()
            sVar_34 = "######0.00"
            Call Proc_00705fd0()
            mField_74 = "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & _
                "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & _
                vVar_e0 & "' " & "  and a.tran_type = '" & vVar_120 & "' " & _
                "  and a.acc_code = b.acc_code2 " & "  and a.bt = b.bt " & _
                "  and a.our_tran_type = b.tran_type " & "  and a.our_vchno = b.vchno " & " " & _
                "  and b.acc_code = c.acc_code " & "order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno"
            Call OpenRecordset(mField_70, "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & _
                "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & _
                vVar_e0 & "' " & "  and a.tran_type = '" & vVar_120 & "' " & _
                "  and a.acc_code = b.acc_code2 " & "  and a.bt = b.bt " & _
                "  and a.our_tran_type = b.tran_type " & "  and a.our_vchno = b.vchno " & " " & _
                "  and b.acc_code = c.acc_code " & "order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno")
            Do
                If "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & vVar_e0 & "' " = "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & vVar_e0 & "' " & "  and a.tran_type = '" Then
                    sVar_24 = "######0.00"
                    Call Proc_00705fd0()
                End If
            Loop
        Loop
    Loop
    sVar_24 = "######0.00"
    Call Proc_00705fd0()
    sVar_2c = "######0.00"
    Call Proc_00705fd0()
    Call Proc_00711b20()
    mField_74 = vVar_2b0 & "-" & " Only"
End Sub

Private Sub Proc_0117e1f0()
    mField_9e = gCompAdr1
    mField_9e = gCompAdr2
    mField_9e = gCompAdr3
    mField_9e = gCompAdr2
    mField_9e = mRs!Naration
End Sub

Private Sub DeleteRecord_117f650()
    Dim rs_14 As ADODB.Recordset
    Dim rs_18 As ADODB.Recordset
    Dim rs_4c As ADODB.Recordset
    Dim sSqlQuery As String
    Dim vVar_100 As Variant
    Dim vVar_130 As Variant
    Dim vVar_160 As Variant
    Dim vVar_1e0 As Variant
    Dim vVar_d0 As Variant
    mField_74 = "Delete From TEMPCHALLAN1"
    mField_74 = "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & _
        "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & "order by vchno"
    Set rs_4c = New ADODB.Recordset
    Do
        mField_74 = "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & _
            "('" & ctl_318.Value & "','" & vVar_d0 & "','" & vVar_100 & "','" & vVar_130 & "','" & vVar_160 & _
            "',#" & Format(0, "dd-MM-yyyy") & "#,'" & Replace(Trim(vVar_1e0), "'", " ") & "')"
        mField_74 = "Select * from EFF Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and DbCr='C' "
        Set rs_18 = New ADODB.Recordset
        mField_74 = "update  TEMPCHALLAN1 set Rate=" & " ,Acc_Code1='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' ,naration = naration+'" & _
            Replace(Trim("insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & _
            "('" & ctl_318.Value & "','" & vVar_d0 & "','"), "'", " ") & "' WHERE VchNo='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & vVar_d0 & "','" & vVar_100 & "','" & vVar_130 & "','" & "'"
        Set rs_18 = New ADODB.Recordset
        mField_74 = "Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and acc_code='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & vVar_d0 & "','" & "'"
        Set rs_14 = New ADODB.Recordset
        mField_74 = "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & _
            Val(Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & _
            "# WHERE VchNo='" & "'"
    Loop
    mField_74 = ctl_314.Value & "' " & "order by vchno"
    Do
        mField_74 = "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & _
            "('" & ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & _
            "','" & Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and acc_code='") & "','" & "','" & _
            "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & _
            Val(Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & "',#" & _
            Format(0, "dd-MM-yyyy") & "#,'" & Replace(Trim(vVar_1e0), "'", " ") & "')"
        mField_74 = "Select * from EFF Where  bt = 'PA' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and DbCr='D' "
        Set rs_18 = New ADODB.Recordset
        mField_74 = "update  TEMPCHALLAN1 set Rate=" & " ,Acc_Code1='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' ,naration = naration+'" & _
            Replace(Trim("insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & _
            "('" & ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & _
            "','"), "'", " ") & "' WHERE VchNo='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & "','" & _
            Trim("Select * from EFFLine Where  bt = 'RE' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and acc_code='") & "','" & "','" & "'"
        Set rs_18 = New ADODB.Recordset
        mField_74 = "Select * from EFFLine Where  bt = 'PA' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and acc_code='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & "','" & _
            "'"
        Set rs_14 = New ADODB.Recordset
        mField_74 = "update  TEMPCHALLAN1 set ItemName='" & Trim(0) & "',ChequeNo=" & _
            Val(Trim("Select * from EFFLine Where  bt = 'PA' and Vchno='" & "' and Tran_Type='" & _
            "insert into TEMPCHALLAN1 (BT,VchNo,ID_NO,Tran_Type,Acc_Code,VchDate,naration) values " & "('" & _
            ctl_318.Value & "','" & "' and acc_code='")) & ",ChequeDate=#" & Format(0, "dd-MM-yyyy") & _
            "# WHERE VchNo='" & "'"
    Loop
    sSqlQuery = "where bt = 'PA' and tran_type = '"
End Sub

Public Sub ProFillTranType()
    Dim rs_20 As ADODB.Recordset
    Dim sSqlQuery As String
    mField_74 = "Select * from TranType " & "where bt = 'PA' " & "order by Tran_type"
    Set rs_20 = New ADODB.Recordset
    rs_20.Open "Select * from TranType " & "where bt = 'PA' " & _
        "order by Tran_type", gCon, adOpenDynamic, adLockOptimistic
    ctl_318.ReportFileName = "Tran_type"
    sSqlQuery = "where bt = 'RE' "
End Sub

Private Sub QueryData_11840e0()
    Dim rs_54 As ADODB.Recordset
    Dim sVar_24 As String
    Dim sVar_2c As String
    Dim sVar_34 As String
    Dim vVar_120 As Variant
    Dim vVar_160 As Variant
    Dim vVar_24 As Variant
    Dim vVar_2b0 As Variant
    Dim vVar_e0 As Variant
    mField_74 = "select * from payhist " & "where "
    mField_74 = "Select * from inf " & "where bt = 'RE' and tran_type = '" & ctl_318.Value & "' " & _
        "  and vchno between '" & ctl_310.Value & "' and '" & ctl_314.Value & "' " & _
        "order by bt,id_no,vchno"
    Set rs_54 = New ADODB.Recordset
    sVar_24 = 0x5067c0
    Call GetPrintSetup()
    Me = vVar_24
    Do
        Me = "Select * from EFF " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & vVar_e0 & _
            "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and DbCr = 'C' "
        Set rs_54 = New ADODB.Recordset
        mField_74 = "Select * from EFFLine " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & _
            vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and acc_code = '" & vVar_160 & "'"
        Set rs_54 = New ADODB.Recordset
        mField_ac = ""
        Me = ""
        mField_ac = ctl_318.Value
        mField_b0 = ctl_318.Value
        Me = "select * from accmst " & "where acc_code = '" & ctl_318.Value & "'"
        Call OpenRecordset("select * from accmst " & "where acc_code = '" & ctl_318.Value & _
            "'", "Select * from EFFLine " & "Where bt = '" & ctl_318.Value & "' " & "  and Vchno = '" & _
            vVar_e0 & "' " & "  and Tran_Type = '" & vVar_120 & "' " & "  and acc_code = '" & vVar_160 & _
            "'")
        mField_74 = "select * from addr " & "where acc_code = '" & ctl_318.Value & "'"
        Call OpenRecordset(mField_54, "select * from addr " & "where acc_code = '" & ctl_318.Value & "'")
        mField_74 = "select * from payhist " & "where bt = '" & ctl_318.Value & "' " & "  and our_vchno = '" & _
            vVar_e0 & "' " & "  and our_tran_type = '" & vVar_120 & "'"
        Call OpenRecordset("select * from accmst " & "where acc_code = '" & ctl_318.Value & _
            "'", "select * from payhist " & "where bt = '" & ctl_318.Value & "' " & "  and our_vchno = '" & _
            vVar_e0 & "' " & "  and our_tran_type = '" & vVar_120 & "'")
        Do
            sVar_24 = "######0.00"
            Call Proc_00705fd0()
            sVar_2c = "######0.00"
            Call Proc_00705fd0()
            sVar_34 = "######0.00"
            Call Proc_00705fd0()
            mField_74 = "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & _
                "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & _
                vVar_e0 & "' " & "  and a.tran_type = '" & vVar_120 & "' " & _
                "  and a.acc_code = b.acc_code2 " & "  and a.bt = b.bt " & _
                "  and a.our_tran_type = b.tran_type " & "  and a.our_vchno = b.vchno " & " " & _
                "  and b.acc_code = c.acc_code " & "order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno"
            Call OpenRecordset(mField_70, "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & _
                "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & _
                vVar_e0 & "' " & "  and a.tran_type = '" & vVar_120 & "' " & _
                "  and a.acc_code = b.acc_code2 " & "  and a.bt = b.bt " & _
                "  and a.our_tran_type = b.tran_type " & "  and a.our_vchno = b.vchno " & " " & _
                "  and b.acc_code = c.acc_code " & "order by format(b.vchdate,'yyyymmdd'),b.bt,b.vchno")
            Do
                If "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & vVar_e0 & "' " = "select a.bt,a.our_tran_type,a.our_vchno,b.vchdate,a.adj_amt,c.name " & "from payhist a, eff b, accmst c " & "where a.bt2 = '" & "' " & "  and a.vchno = '" & vVar_e0 & "' " & "  and a.tran_type = '" Then
                    sVar_24 = "######0.00"
                    Call Proc_00705fd0()
                End If
            Loop
        Loop
    Loop
    sVar_24 = "######0.00"
    Call Proc_00705fd0()
    sVar_2c = "######0.00"
    Call Proc_00705fd0()
    Call Proc_00711b20()
    mField_74 = vVar_2b0 & "-" & " Only"
End Sub
