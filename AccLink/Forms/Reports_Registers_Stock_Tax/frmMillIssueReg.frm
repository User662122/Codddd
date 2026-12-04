VERSION 5.00
Begin VB.Form frmMillIssueReg
   Caption         =   "frmMillIssueReg"
   Begin MSComctlLib.ProgressBar prg_2fc
   End
   Begin Crystal.CrystalReport CrystalReport1
   End
   Begin MSComctlLib.ListView lvw_314
   End
   Begin Crystal.CrystalReport CrystalReport_32c
   End
   Begin Crystal.CrystalReport CrystalReport_334
   End
End
Attribute VB_Name = "frmMillIssueReg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' =============================================================================
' Module/Object : frmMillIssueReg (Forms/Reports_Registers_Stock_Tax/frmMillIssueReg.frm)
' SQL/ADO Procs : 4 (Total Procedures in Binary: 12)
' =============================================================================

Private mField_100 As Variant
Private mField_2b0 As Variant
Private mField_44 As Variant
Private mField_48 As Variant
Private mField_4c As Variant
Private mField_54 As Variant
Private mField_56 As Variant
Private mField_5c As Variant
Private mField_78 As Variant
Private mField_90 As Variant
Private mField_a4 As Variant
Private mField_ac As Variant
Private mField_e0 As Variant
Private mRs As ADODB.Recordset
Private mRsAux As ADODB.Recordset
Private mRsCheck As ADODB.Recordset
Private mRsTemp As ADODB.Recordset
Private mSql As String

Private Sub DeleteRecord_b12300()
    Dim sVar_2c As String
    Dim sVar_64 As String
    Dim vVar_e8 As Variant
    Dim vVar_f8 As Variant
    gCon.Execute "delete from ldr1"
    mField_48 = "delete from ldr1"
    gCon.Execute "delete from ldr1"
    mField_48 = "select * from ldr1"
    Call OpenRecordset(mRsTemp, "select * from ldr1")
    Do
        If gVar_1893458 <= gVar_1893458 Then
            If ctl_328.Value <> "Y" Then
                mRsTemp.AddNew
                mRsTemp!acc_code = ctl_328.Value
                mRsTemp.Update
            End If
        End If
    Loop
    mField_48 = "delete from ldr2"
    gCon.Execute "delete from ldr2"
    mField_48 = "select * from ldr2"
    Call OpenRecordset(mField_44, "select * from ldr2")
    Do
        If ctl_324.Value <> "Y" Then
            mField_44.AddNew
            mField_44!itemcode = ctl_324.Value
            mField_44.Update
        End If
    Loop
    mRsTemp.Requery
    mField_44.Requery
    CrystalReport_334.DataFiles(0) = gDataPath & "Accurate.mdb"
    CrystalReport_334.ReportFileName = App.Path & "\Reports\ITEMWISEISSUE.rpt"
    CrystalReport_334.Value = gConStr
    CrystalReport_334.UserName = "admin"
    CrystalReport_334.Password = App.Path & "\Reports\ITEMWISEISSUE.rpt" & gDbPassword
    CrystalReport_334.Value = "mCompName =  '" & gCompName & "'"
    CrystalReport_334.Value = "mCompAdr1 =  '" & gCompAdr1 & "'" & gCompAdr2 & "'"
    CrystalReport_334.Value = "mCompAdr2 =  '" & gCompAdr3 & "'" & gCompCity & "'"
    CrystalReport_334.Value = "mdet = '" & Format(8, "N") & "'"
    mField_48 = " and {issueMst.tran_type} = '01' "
    CrystalReport_334.Value = vVar_e8
    sVar_64 = " and {issueMst.tran_type} = '02' "
    CrystalReport_334.Value = vVar_f8
    CrystalReport_334.SelectionFormula = "{issueMst.IssuedocDate} in date(" & _
        Format(ctl_330.Text, "yyyy,mm,dd") & ") to date(" & Format(CrystalReport_32c.Text, "yyyy,mm,dd") & _
        ") " & " and {issueMst.tran_type} = '01' "
    sVar_2c = &H50F680
    Call Proc_007171b0()
    CrystalReport_334.Action = 1
    Call Proc_00999cc0()
End Sub

Private Sub QueryData_b142a0()
    Dim sSql_18 As String
    Dim sSql_1c As String
    Dim sSql_20 As String
    Dim vVar_3c As Variant
    Call Proc_00703b80()
    CrystalReport_32c.Text = vVar_3c
    If gVar_18931cc = 0 Then
        mField_48 = "select * from AccMst " & "where (Acc_type = '52' " & "   or acc_type = '02') " & _
            "  and grp_flag = 'N' " & "order by name"
    Else
        sSql_18 = 10 & "where Acc_type = '52' "
        sSql_1c = 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' "
        sSql_20 = 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' " & "order by name"
        mField_48 = 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' " & "order by name"
    End If
    Call OpenRecordsetCon(mRsAux, 10 & "where Acc_type = '52' " & "  and grp_flag = 'N' " & "order by name", gCon)
    mField_48 = "select * from Item order by name"
    Call OpenRecordsetCon(mRsCheck, "select * from Item order by name", gCon)
End Sub

Private Sub QueryData_b14560()
    Dim sVar_20 As String
    Dim vVar_20 As Variant
    Dim vVar_2bc As Variant
    Dim vVar_2c As Variant
    Dim vVar_30 As Variant
    Me = "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & _
        "from issuemst a, item b, accmst c,issuedet d " & _
        "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Text, "yyyymmdd") & "' and '" & _
        Format(CrystalReport_32c.Text, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
        "  and a.millcode = c.acc_code " & "  and a.issuedocno = d.issuedocno " & "  and a.bt = d.bt " & _
        "  and a.tran_type = d.tran_type " & "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & _
        "order by a.issuedocno,d.srno"
    mField_48 = "select a.*,b.name as itemname,c.name as millname " & "from issuemst a, item b, accmst c " & _
        "where format(a.issuedocdate,'yyyymmdd') between '" & Format(vVar_2c.Value, "yyyymmdd") & "' and '" & _
        Format(vVar_30.Value, "yyyymmdd") & "' " & "  and a.itemcode = b.itemcode " & _
        "  and a.millcode = c.acc_code " & "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & _
        "order by a.issuedocno"
    Call OpenRecordset(mRs, "select a.*,b.name as itemname,c.name as millname " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(vVar_2c.Value, "yyyymmdd") & "' and '" & Format(vVar_30.Value, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.tran_type = '" & _
        IIf(8, "02", "01") & "' " & "order by a.issuedocno")
    sVar_20 = &H50F680
    Call GetPrintSetup()
    mField_4c = vVar_20
    Do
        If Not mRs.EOF Then
            mSql = Format(mRs!issuedocno, "######0")
            Call Proc_00705520()
            mSql = vVar_20
            Call Proc_00705520()
            mSql = vVar_20
            Call Proc_00705520()
            mSql = Format(mRs!ChlnDate, "dd/mm/yy")
            Call Proc_00705520()
            mSql = vVar_2bc
            Call Proc_00705520()
            mSql = mRs!millname
            Call Proc_00705520()
            mSql = vVar_20
            sVar_20 = "####0"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mSql = vVar_2bc
            sVar_20 = "#######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mSql = vVar_2bc
            If 118 <> 1 Then
                Do
                    If mRs!issuedocno = mRs!issuedocno Then
                        mSql = ""
                        sVar_20 = "####0"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mSql = vVar_2bc
                        sVar_20 = "#######0.000"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mSql = vVar_2bc
                        mRs.MoveNext
                    End If
                Loop
            End If
        End If
    Loop
    mRs.MoveNext
    If mRs.EOF <> 1 Then
        mField_48 = "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & _
            "from issuemst a, item b, accmst c,issuedet d " & _
            "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & _
            "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & _
            "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
            "  and a.issuedocno = d.issuedocno " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & _
            "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & "order by c.name,a.issuedocno,d.srno"
    Else
        mField_48 = "select a.*,b.name as itemname,c.name as millname " & _
            "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
            Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & _
            "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
            "  and a.tran_type = '" & IIf("02", "02", "01") & "' " & "order by c.name,a.issuedocno"
    End If
    Call OpenRecordset(mRs, "select a.*,b.name as itemname,c.name as millname " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.tran_type = '" & _
        IIf("02", "02", "01") & "' " & "order by c.name,a.issuedocno")
    sVar_20 = &H50F680
    Call GetPrintSetup()
    mField_4c = &H50F680
    Do
        mSql = Format(mRs!issuedocno, "######0")
        Call Proc_00705520()
        mSql = vVar_20
        Call Proc_00705520()
        mSql = vVar_20
        Call Proc_00705520()
        mSql = Format(mRs!ChlnDate, "dd/mm/yy")
        Call Proc_00705520()
        mSql = vVar_2bc
        Call Proc_00705520()
        mSql = mRs!ItemName
        sVar_20 = "####0"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mSql = vVar_2bc
        sVar_20 = "#######0.000"
        Call Proc_00705fd0()
        Call Proc_00705520()
        mSql = vVar_2bc
        If 87 <> 1 Then
            Do
                If mRs!issuedocno = mRs!issuedocno Then
                    mSql = ""
                    sVar_20 = "####0"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mSql = vVar_2bc
                    sVar_20 = "#######0.000"
                    Call Proc_00705fd0()
                    Call Proc_00705520()
                    mSql = vVar_2bc
                    mRs.MoveNext
                End If
            Loop
        End If
        If mRs.EOF <> 1 Then
            mRs.MoveNext
        End If
    Loop
    If mRs.EOF <> 1 Then
        mField_48 = "select a.*,b.name as itemname,c.name as millname, d.srno, d.mtr " & _
            "from issuemst a, item b, accmst c,issuedet d " & _
            "where format(a.issuedocdate,'yyyymmdd') between '" & Format(ctl_330.Value, "yyyymmdd") & _
            "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & _
            "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
            "  and a.issuedocno = d.issuedocno " & "  and a.bt = d.bt " & "  and a.tran_type = d.tran_type " & _
            "  and a.tran_type = '" & IIf(8, "02", "01") & "' " & "order by b.name,a.issuedocno,d.srno"
    Else
        mField_48 = "select a.*,b.name as itemname,c.name as millname " & _
            "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
            Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & _
            "' " & "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & _
            "  and a.tran_type = '" & IIf("02", "02", "01") & "' " & "order by b.name,a.issuedocno"
    End If
    Call OpenRecordset(mRs, "select a.*,b.name as itemname,c.name as millname " & _
        "from issuemst a, item b, accmst c " & "where format(a.issuedocdate,'yyyymmdd') between '" & _
        Format(ctl_330.Value, "yyyymmdd") & "' and '" & Format(CrystalReport_32c.Value, "yyyymmdd") & "' " & _
        "  and a.itemcode = b.itemcode " & "  and a.millcode = c.acc_code " & "  and a.tran_type = '" & _
        IIf("02", "02", "01") & "' " & "order by b.name,a.issuedocno")
    sVar_20 = &H50F680
    Call GetPrintSetup()
    mField_4c = &H50F680
    Do
        If Not mRs.EOF Then
            mSql = Format(mRs!issuedocno, "######0")
            Call Proc_00705520()
            mSql = vVar_20
            Call Proc_00705520()
            mSql = vVar_20
            Call Proc_00705520()
            mSql = Format(mRs!ChlnDate, "dd/mm/yy")
            Call Proc_00705520()
            mSql = vVar_2bc
            Call Proc_00705520()
            mSql = mRs!millname
            sVar_20 = "####0"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mSql = vVar_2bc
            sVar_20 = "#######0.000"
            Call Proc_00705fd0()
            Call Proc_00705520()
            mSql = vVar_2bc
            If 87 <> 1 Then
                Do
                    If mRs!issuedocno = mRs!issuedocno Then
                        mSql = ""
                        sVar_20 = "####0"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mSql = vVar_2bc
                        sVar_20 = "#######0.000"
                        Call Proc_00705fd0()
                        Call Proc_00705520()
                        mSql = vVar_2bc
                        mRs.MoveNext
                    End If
                Loop
            End If
        End If
        If mRs.EOF <> 1 Then
            mRs.MoveNext
        End If
    Loop
End Sub

Private Sub Proc_00b1b010()
    ctl_324.WindowTitle = 0
    ctl_324.Value = 0
    ctl_324.Value = 3200
    ctl_324.Value = 0
    Do
        If Not mRsCheck.EOF Then
            ctl_324.WindowTitle = ctl_324.WindowTitle
            ctl_324.Value = mRsCheck!itemcode
            ctl_324.Value = mRsCheck!Name
            ctl_324.Value = ""
            mRsCheck.MoveNext
        End If
    Loop
    ctl_328.WindowTitle = 0
    ctl_328.Value = 0
    ctl_328.Value = 3200
    ctl_328.Value = 0
    Do
        If Not mRsAux.EOF Then
            ctl_328.WindowTitle = ctl_328.WindowTitle
            ctl_328.Value = mRsAux!acc_code
            ctl_328.Value = mRsAux!Name
            ctl_328.Value = ""
            mRsAux.MoveNext
        End If
    Loop
End Sub
